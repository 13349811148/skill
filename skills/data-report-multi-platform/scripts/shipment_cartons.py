"""Apply the product cost table to accepted outbound quantities and shared cartons."""
from collections import Counter, defaultdict
from decimal import Decimal
from functools import lru_cache
import re

from data_quality_protection import normalize_match_code
from packing_policy import applies, specification_parcels

ZERO = Decimal(0)
FIELDS = ('单件不含发货纸箱(元)', '单件整包装数', '单件散件数', '单袋箱价(元)', '双袋箱价(元)')


def read_headers(row):
    values = [row.get(k) for k in FIELDS]
    if all(v in ('', None) for v in values):
        return None
    if any(v in ('', None) for v in values):
        raise ValueError('纸箱成本分项不完整')
    base, whole, loose, single, double = map(lambda v: Decimal(str(v)), values)
    if min(base, whole, loose, single, double) < 0 or whole != int(whole) or loose != int(loose):
        raise ValueError('产品或纸箱价格、包装数量不正确')
    return base, int(whole), int(loose), single, double


def manual_cost_codes(sheets):
    codes=set()
    for sheet in sheets:
        if getattr(sheet,'sheet_name','') != '产品成本补充':
            continue
        for row in sheet.rows[1:]:
            if len(row)>=2 and row[0] and row[1] not in (None,''):
                codes.add(normalize_match_code(row[0]))
    return codes


def prepare_costs(groups, catalog, packing_rules=()):
    if not catalog or not getattr(catalog, 'carton_enabled', False):
        return
    configured = {(str(rule.get('order_id')), rule.get('date'), rule.get('shop')):rule for rule in packing_rules}
    group_counts = Counter((key[0], oid) for key, entries in groups.items()
                           for oid in {str(e['订单号']) for e in entries if e.get('订单号')})
    @lru_cache(maxsize=None)
    def composition(code):
        try:
            return tuple((k, int(q)) for k, q in catalog.expand(code).items())
        except ValueError:
            return ((code, 1),)

    for group_key, entries in groups.items():
        history=getattr(catalog,'item_history',None)
        overrides=getattr(catalog,'manual_carton_overrides',set())
        policies=[]
        for e in entries:
            c=normalize_match_code(e['编码'])
            manual=c in overrides or (history and history.at(c,'cost',e.get('日期')))
            policies.append(None if manual else catalog.records.get(c,{}).get('carton'))
        if not any(policies):
            continue
        counts, accumulated, items = [], defaultdict(lambda: ZERO), []
        for idx, (ent, policy) in enumerate(zip(entries, policies)):
            raw = Decimal(str(ent['数量']))
            if raw <= 0 or raw != int(raw):
                raise ValueError('计纸箱的发货件数须为正整数')
            qty = int(raw)
            code = normalize_match_code(ent['编码'])
            counts.append(qty)
            parts = composition(code)
            facts = []
            for child, count in parts:
                child_policy = catalog.records.get(child, {}).get('carton')
                w,l = child_policy[1:3] if child_policy else (1,0)
                facts.extend([(idx, child, w, l)] * (qty*count))
            if policy and (sum(i[2] for i in facts),sum(i[3] for i in facts)) != (policy[1]*qty,policy[2]*qty):
                # A priced reference may use a retail unit different from its ERP display unit.
                facts=[(idx,code,policy[1],policy[2])]*qty
            items.extend(facts)

        order_keys={(str(e.get('订单号')), str(e.get('日期')), e.get('店铺') or group_key[0]) for e in entries}
        orders = {k[0] for k in order_keys}
        actual = group_key[1] == '运单' and (len(orders) > 1 or all(e.get('_按实际运单') for e in entries))
        layout = None
        rule = configured.get(next(iter(order_keys))) if len(order_keys) == 1 else None
        if rule and group_counts[group_key[0], next(iter(orders))] == 1 and (not actual or rule.get('actual')):
            known = [[normalize_match_code(c) for c in box] for box in rule.get('parcels',[])]
            if known and Counter(c for b in known for c in b)==Counter(f[1] for f in items):
                by_code=defaultdict(list)
                for fact in items:by_code[fact[1]].append(fact)
                layout = [[by_code[c].pop(0) for c in box] for box in known]
        if layout is None:
            fixed, remaining = ([], items) if actual else specification_parcels(
                catalog, items, lambda f: f[1], pair_other_sizes=applies(group_key[0]) and group_key[1] == '订单')
            layout = fixed + ([remaining] if remaining else [])
        for pack in layout:
            n=sum(f[2] for f in pack)
            if not n:continue
            charges = {(n//2)*policies[idx][4]+(n%2)*policies[idx][3]
                       for idx, _, whole, _ in pack if whole and policies[idx] and policies[idx][1]}
            if len(charges) > 1:
                raise ValueError('同箱货品的纸箱报价不同，请核对适用箱价')
            amount = next(iter(charges), ZERO)
            contributions=Counter()
            for idx,_,w,l in pack:
                contributions[idx]+=w
            total=sum(contributions.values())
            left=amount
            active=[i for i in contributions if contributions[i]>0]
            for idx in active[:-1]:
                share=amount*contributions[idx]/total
                accumulated[idx]+=share;left-=share
            accumulated[active[-1]]+=left
        for i, (ent, p) in enumerate(zip(entries, policies)):
            if p:
                ent['_产品成本含实际纸箱']=p[0]*counts[i]+accumulated[i]
                ent['_发货纸箱分摊']=accumulated[i]


def groups_for(entries):
    groups=defaultdict(list)
    for i,e in enumerate(entries):
        shop=e.get('店铺','')
        tracking=e.get('运单号')
        if tracking and (re.search(r'X{3,}|\*|[,，;；/|\n]',str(tracking),re.I) or not re.search(r'[0-9]',str(tracking))):
            tracking=None
        order=e.get('订单号')
        key=(shop,'运单',tracking) if tracking else (shop,'订单',order) if order else (shop,'原单行',e.get('来源示例') or str(i))
        groups[key].append(e)
    return groups


def row_unit(aggregate, quantity):
    entries=list(aggregate.get('_运费订单',{}).values())
    if not entries or any('_产品成本含实际纸箱' not in e for e in entries):
        return None
    n=Decimal(str(quantity))
    if not n or sum((Decimal(str(e['数量'])) for e in entries), ZERO) != n:
        return None
    return sum((e['_产品成本含实际纸箱'] for e in entries),ZERO)/n
