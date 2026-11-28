"""Parcel freight from the maintained tariff, allocated once to accepted lines.

The caller supplies only orders that survived its refund, exclusion, anomaly and
duplicate checks. No raw order is restored here. Monetary allocation retains
precision; the public freight column remains a cost per effective sale unit.
"""
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_CEILING, ROUND_HALF_UP
from itertools import chain
from functools import lru_cache
from pathlib import Path
import json
import os
import re

from data_quality_protection import normalize_match_code, optional_number, text

CENT = Decimal('0.01')
ORDER_HEADERS = ('主订单编号', '主订单号', '订单号', '订单编号', '订单ID')
TRACK_HEADERS = ('快递单号', '物流单号', '运单号', '快递运单号', '发货快递单号')
CARRIER_HEADERS = ('快递公司', '物流公司', '承运商')
INVALID = {'', '-', '--', '无', '暂无', '未发货', 'null', 'none', 'nan', '0'}


@lru_cache(maxsize=256)
def _identity_headers(headers):
    fields = {normalize_match_code(k): k for k in headers}
    return tuple(tuple(fields[normalize_match_code(h)] for h in group if normalize_match_code(h) in fields)
                 for group in (ORDER_HEADERS, TRACK_HEADERS, CARRIER_HEADERS))


def identity(row):
    def first(headers):
        for header in headers:
            value = text(row.get(header))
            if normalize_match_code(value) not in INVALID:
                return value
        return ''
    return tuple(first(headers) for headers in _identity_headers(tuple(row)))


def tmall_child_shipment(row, child_col, main_col):
    """单个已发货子单的单一有效运单可证明实际包裹；主单物流串不证明逐件装箱。"""
    if not text(row.get(child_col)) or not text(row.get(main_col)):
        return row, False
    _, raw, _ = identity(row)
    if not raw:
        return row, False
    state = text(row.get('订单状态'))
    shipped = bool(re.match(r'^\d{4}[-/]\d{1,2}[-/]\d{1,2}', text(row.get('发货时间') or row.get('订单发货时间'))))
    shipped = shipped or any(label in state for label in ('卖家已发货', '交易成功', '已签收', '交易完成'))
    partial = any(label in state for label in ('部分发货', '未发货', '待发货', '等待卖家发货'))
    tracks = [v.strip() for v in re.split(r'[,，;；/|\n]+', raw) if v.strip()]
    usable = all(re.fullmatch(r'[A-Za-z0-9-]+', v) and re.search(r'[0-9]', v)
                 and not re.search(r'X{3,}', v, re.I) and not re.fullmatch(r'0+', v)
                 for v in tracks)
    if not usable or not tracks or not shipped or partial:
        # 重复出现的脱敏值不能把不同订单合成同一个包裹。
        fields = _identity_headers(tuple(row))[1]
        return {k:v for k,v in row.items() if k not in fields}, False
    unique = list(dict.fromkeys(tracks))
    if len(unique) != 1:
        return row, False
    if raw != unique[0]:
        fields = _identity_headers(tuple(row))[1]
        row = {**{k:v for k,v in row.items() if k not in fields}, '运单号':unique[0]}
    return row, True


def number(value):
    result = optional_number(value)
    return Decimal(str(result)) if result is not None else None


def configure(table, path, measurements):
    """Read business parameters, never hardcode a carrier's currency rates."""
    from openpyxl import load_workbook
    from goods_catalog import GoodsCatalog
    from portable_reports import read_workbook_sheets
    table.measurements = measurements
    packing_path = path.parent / '包裹装包规则.json'
    table.packing_rules = json.loads(packing_path.read_text(encoding='utf-8')).get('rules', []) if packing_path.is_file() else []
    table.parcel_audit = []
    table.tariffs, table.freight_settings = {}, {}
    table.goods_catalog = GoodsCatalog()
    costs = Path(os.environ.get('MZY_ITEM_COST_TABLE') or path.parent / '产品成本.xlsx')
    if costs.is_file():
        table.goods_catalog = GoodsCatalog.from_sheets(read_workbook_sheets(costs))
    if not path.is_file():
        return
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if '运费规则' not in workbook.sheetnames:
            return
        sheet = workbook['运费规则']
        headers = None
        for rn, values in enumerate(sheet.iter_rows(values_only=True), 1):
            if values and values[0] == '地区' and '圆通≤500g' in values:
                headers = [text(v) for v in values]
                continue
            if headers is None:
                if len(values) > 1 and values[0]:
                    table.freight_settings[text(values[0])] = values[1]
            elif values and values[0] in {'深圳', *(__import__('shipping_costs').PROVINCES)}:
                record = dict(zip(headers, values))
                record['_source'] = f'运费表:{path.name}/运费规则/行{rn}'
                region = text(values[0])
                if region in table.tariffs and table.tariffs[region] != record:
                    raise ValueError(f'运费规则地区报价冲突：{region}')
                table.tariffs[region] = record
    finally:
        workbook.close()


def parcel_quote(table, weight, volume, province, city=''):
    cache = getattr(table, '_parcel_quote_cache', None)
    if cache is None:
        table._parcel_quote_cache = cache = {}
    key = (weight, volume, province, city)
    if key not in cache:
        cache[key] = _parcel_quote(table, weight, volume, province, city)
    return cache[key]


def _parcel_quote(table, weight, volume, province, city=''):
    """Use each parcel's weight/volume with the workbook's existing brackets."""
    from shipping_costs import ShippingQuote, destination_region, normalize_province, NORTHEAST
    if normalize_match_code(city).removesuffix('市') == '深圳' and normalize_province(province) not in ('', '广东'):
        return ShippingQuote(None, '', '收货省份与深圳市冲突')
    region = destination_region(province, city)
    if not region:
        valid = [(r, parcel_quote(table, weight, volume, '广东' if r == '深圳' else r, '深圳' if r == '深圳' else '广州' if r == '广东' else ''))
                 for r in table.tariffs]
        valid = [(r, q) for r, q in valid if q.amount is not None]
        if not valid:
            return ShippingQuote(None, '', '缺地区且无可用包裹运费规则')
        from collections import Counter
        frequencies = Counter(q.amount for _, q in valid)
        selected = max(frequencies, key=lambda p: (frequencies[p], p))
        refs = [(r, q) for r, q in valid if q.amount == selected]
        label = '包裹缺收货省市，按适用地区最多的报价估算'
        return ShippingQuote(selected, f'{label}={selected:g}元/包（{len(refs)}/{len(valid)}地区）；{refs[0][1].source}', estimate=label)
    tariff = table.tariffs.get(region)
    if not tariff or weight is None or weight <= 0:
        return ShippingQuote(None, '', '缺少包裹重量或地区计价规则')
    weight = Decimal(str(weight)) / 1000
    volume = Decimal(str(volume)) if volume is not None else Decimal(0)
    settings = table.freight_settings
    def setting(label):
        value = number(settings.get(label))
        if value is None or value <= 0:
            raise ValueError('运费规则参数缺失：' + label)
        return value
    def carrier_price(carrier):
        try:
            low = setting('圆通3kg及以下除数') if carrier == '圆通' else setting('邮政体积除数')
            divisor = low
            if carrier == '圆通':
                mode = settings.get('圆通3kg分界口径')
                if mode not in ('按实重', '按初算计费重'):
                    raise ValueError('圆通3kg分界口径未识别')
                boundary = weight if mode == '按实重' else max(weight, volume / low)
                if boundary > setting('圆通分界重量(kg)'):
                    divisor = setting('圆通3kg以上除数')
            billed = max(weight, volume / divisor)
            limits = ('500g', '1000g', '2000g', '3000g') if carrier == '圆通' else ('300g', '500g', '1000g', '2000g', '3000g')
            price = None
            for limit in limits:
                if billed <= Decimal(limit[:-1]) / 1000:
                    price = number(tariff.get(carrier + '≤' + limit))
                    break
            else:
                step = setting('续重进位(kg，暂定)')
                rounded = (billed / step).to_integral_value(rounding=ROUND_CEILING) * step
                if carrier == '圆通' and tariff.get('圆通>3kg模式') == '全重单价':
                    price = rounded * setting('圆通新藏全重单价(元/kg)')
                else:
                    if carrier == '圆通' and tariff.get('圆通>3kg模式') != '首续重':
                        raise ValueError('圆通>3kg计价模式未识别')
                    first, extra = number(tariff.get(carrier + '首重(元)')), number(tariff.get(carrier + '续重(元/kg)'))
                    if first is not None and extra is not None:
                        base = setting('圆通首重(kg)' if carrier == '圆通' else '邮政首重(kg，暂定)')
                        price = first + max(Decimal(0), rounded - base) * extra
            packing = number(settings.get('打包费(元/件)'))
            if price is None or price <= 0 or packing is None or packing < 0:
                raise ValueError('缺有效价格或打包费')
            amount = (price + packing).quantize(CENT, ROUND_HALF_UP)
            note = '缺体积，按包裹实际重量估算' if not volume else ''
            return ShippingQuote(float(amount), f'{tariff["_source"]}/{region}/{carrier}；实重={weight:g}kg，计费重={billed:g}kg，已含打包费{packing:g}元/包', estimate=note)
        except ValueError as error:
            return ShippingQuote(None, tariff['_source'], str(error))
    yto = carrier_price('圆通')
    if region in NORTHEAST:
        return yto
    postal = carrier_price('邮政')
    valid = [q for q in (yto, postal) if q.amount is not None]
    return min(valid, key=lambda q: q.amount) if valid else ShippingQuote(None, tariff['_source'], f'圆通：{yto.reason}；邮政：{postal.reason}')


def contents(table, context):
    """Expand physical retail packs, rather than treating a two-pack as one bag."""
    catalog = table.goods_catalog
    code = normalize_match_code(context['编码'])
    count = number(context['数量'])
    if count is None or count <= 0 or count != count.to_integral_value():
        raise ValueError('包裹商品数量须为正整数')
    if catalog is not None and code in catalog.records:
        parts = catalog.expand(code)
    else:
        parts = {code: Decimal(1)}
    bags = []
    for child, factor in parts.items():
        quantity = factor * count
        if quantity != quantity.to_integral_value() or quantity > 10000:
            raise ValueError('包裹子货品数量无效')
        item = table.measurements.get(child, {})
        weight, volume = number(item.get('重量(g)')), number(item.get('体积(cm³)'))
        source = item.get('_重量来源') or f'编码匹配/编码={child}'
        supplemented=bool(item.get('_重量补充'))
        estimate = ''
        if (weight is None or weight <= 0) and len(parts) == 1:
            whole = table.measurements.get(code, {})
            whole_weight = number(whole.get('重量(g)'))
            if whole_weight is not None and whole_weight > 0:
                weight = whole_weight / factor
                whole_volume = number(whole.get('体积(cm³)'))
                volume = whole_volume / factor if whole_volume and whole_volume > 0 else None
                source = f'编码匹配/同货品组合装={code}的整套实测重量÷{factor:g}（单包装平均重量）'
                supplemented=bool(whole.get('_重量补充'))
                if supplemented:source=whole.get('_重量来源','实测重量补充')+'；'+source
        if weight is None or weight <= 0:
            weight = None
        if volume is None or volume <= 0:
            volume = None
        bags.extend({'code': child, 'weight': weight, 'volume': volume, 'source': source, 'estimate': estimate,'supplemented':supplemented,
                     'boxed':number(item.get('单袋单发含箱参考重(g)'))}
                    for _ in range(int(quantity)))
    if not bags:
        raise ValueError('未识别包裹内货品')
    return bags


def pack_signature(bag):
    return bag['weight'], bag['volume'], bag.get('boxed')


def pack_quote(table, bags, province, city):
    retail = sum((b['weight'] for b in bags), Decimal(0))
    volume = sum((b['volume'] for b in bags), Decimal(0)) if all(b['volume'] for b in bags) else None
    if len(bags) == 1 and bags[0].get('boxed') is not None:
        weight = bags[0]['boxed']
        return weight, volume, parcel_quote(table,weight,volume,province,city)
    quote = parcel_quote(table,retail,volume,province,city)
    # A single-box reference is not per-item tare. If the outer box can change
    # the tariff of a mixed parcel, its packed weight is needed for that parcel.
    allowance = max((b['boxed']-b['weight'] for b in bags if b.get('boxed') is not None),default=Decimal(0))
    if allowance > 0 and len(bags)>1:
        with_box = parcel_quote(table,retail+allowance,volume,province,city)
        if with_box.amount != quote.amount:
            raise ValueError('合包加外箱后可能跨运费档位，需核实该包含外箱总重')
    return retail, volume, quote


def _packings(bags):
    """Enumerate distinct 2+...+1 layouts for small mixed orders.

    Without packing detail we may use a result only when every possible layout
    has the same price; otherwise the affected line stays visibly unresolved.
    """
    if not bags:
        yield []
        return
    first, rest = bags[0], bags[1:]
    if len(bags) % 2:
        for tail in _packings(rest):
            yield [[first], *tail]
    seen = set()
    for i, other in enumerate(rest):
        signature = pack_signature(other)
        if signature in seen:
            continue
        seen.add(signature)
        for tail in _packings(rest[:i] + rest[i + 1:]):
            yield [[first, other], *tail]


def invariant_packing(table,bags,province,city):
    """Accept a large mixed order only if every legal 2+...+1 layout costs the same."""
    signatures=sorted({pack_signature(b) for b in bags},key=lambda v:(v[0],v[1] or 0,v[2] or 0))
    pools=[[b for b in bags if pack_signature(b)==sig] for sig in signatures]
    initial=tuple(map(len,pools));states=1
    if len(bags)>512:raise ValueError(f'混合货品共{len(bags)}袋，需补每包装袋明细以核实大批量装包')
    for count in initial:states*=count+1
    if states>50000:raise ValueError(f'混合货品共{len(bags)}袋，装包组合过多，需补每包装袋明细')
    quotes={}
    def price(indices):
        if indices not in quotes:
            weights=[signatures[i] for i in indices]
            _,_,q=pack_quote(table,[dict(weight=w,volume=v,boxed=b) for w,v,b in weights],province,city)
            if q.amount is None:raise ValueError(q.reason)
            quotes[indices]=Decimal(str(q.amount))
        return quotes[indices]
    @lru_cache(maxsize=50000)
    def bounds(state):
        count=sum(state)
        if not count:return Decimal(0),Decimal(0),()
        first=next(i for i,n in enumerate(state) if n);rest=list(state);rest[first]-=1
        candidates=[]
        if count%2:
            low,high,layout=bounds(tuple(rest));p=price((first,))
            candidates.append((low+p,high+p,((first,),*layout)))
        for other,n in enumerate(rest):
            if not n:continue
            next_state=rest.copy();next_state[other]-=1
            low,high,layout=bounds(tuple(next_state));p=price((first,other))
            candidates.append((low+p,high+p,((first,other),*layout)))
        return min(v[0] for v in candidates),max(v[1] for v in candidates),candidates[0][2]
    low,high,layout=bounds(initial)
    if low!=high:raise ValueError(f'混合货品共{len(bags)}袋，不同装袋方式总运费为{low}至{high}元，需补每包装袋明细')
    return [[pools[index].pop() for index in pack] for pack in layout]


def estimated_layouts(fixed, remaining, table, destination):
    """Only enumerate the part of the order not determined by the retail specifications."""
    if not remaining:
        yield fixed
    elif len({pack_signature(b) for b in remaining}) == 1:
        yield fixed + [remaining[i:i+2] for i in range(0, len(remaining), 2)]
    elif len(remaining) <= 8:
        for tail in _packings(remaining):
            yield fixed + tail
    else:
        yield fixed + invariant_packing(table, remaining, destination['省'], destination['市'])


def configured_packing(table, contexts, bags, audit=None, *, actual_only=False):
    """Apply an explicitly approved layout to one exact order and date only."""
    shops = {c.get('店铺') for c in contexts}
    orders = {str(c.get('订单号') or '') for c in contexts}
    dates = {str(c.get('日期') or '') for c in contexts}
    matches = [rule for rule in getattr(table,'packing_rules',[]) if
               shops=={rule.get('shop')} and orders=={str(rule.get('order_id'))}
               and dates=={rule.get('date')}]
    if actual_only:
        matches = [rule for rule in matches if rule.get('actual') is True]
    matches = [r for r in matches if r.get('parcels') or not r.get('retail_size_parcels_g')]
    if not matches:return None
    if len(matches)!=1:raise ValueError('同订单装包规则重复，请核对包裹装包规则.json')
    rule=matches[0]
    packs=rule.get('parcels')
    if not isinstance(packs,list) or not packs or any(not isinstance(pack,list) or not pack for pack in packs):
        raise ValueError('订单装包规则缺少每包货品明细')
    actual=rule.get('actual') is True
    if not actual and any(len(pack)>2 for pack in packs):
        raise ValueError('临时估算装包规则必须每包1至2个零售包装')
    labels=[[normalize_match_code(code) for code in pack] for pack in packs]
    if Counter(chain.from_iterable(labels))!=Counter(b['code'] for b in bags):
        raise ValueError('订单装包规则与本次有效货品/袋数不符，请重新核实')
    if audit is not None:
        audit['装包依据']=rule.get('source') or ('用户确认的本订单实际装包' if actual else '用户确认的本订单装包临时估算，待实际装包核对')
    remaining=list(bags);layout=[]
    for pack in labels:
        selected=[]
        for code in pack:
            index=next(i for i,b in enumerate(remaining) if b['code']==code)
            selected.append(remaining.pop(index))
        layout.append(selected)
    return layout


def prepare(aggregates, table):
    """Resolve all accepted lines together so a shared tracking is charged once."""
    from shipping_costs import ShippingQuote, destination_region
    from packing_policy import applies, specification_parcels
    table.parcel_audit = []
    if not getattr(table, 'goods_catalog', None) or not table.goods_catalog.records:
        return
    groups = defaultdict(list)
    for aggregate in aggregates:
        for context in aggregate.get('_运费订单', {}).values():
            context.pop('_包裹报价', None)
            shop = context.get('店铺') or aggregate.get('店铺名称') or ''
            order = context.get('订单号')
            tracking = context.get('运单号')
            if tracking:
                key = shop, '运单', tracking
            elif order:
                key = shop, '订单', order
            else:
                key = shop, '缺订单号', context['来源示例']
            groups[key].append(context)
    table.parcel_audit = []
    from shipment_cartons import prepare_costs, groups_for
    carton_catalog = getattr(table, "goods_catalog", None)
    if getattr(carton_catalog, "carton_enabled", False):
        carton_catalog.item_history = getattr(table, "item_history", None)
        prepare_costs(groups_for(c for group in groups.values() for c in group), carton_catalog, getattr(table, "packing_rules", ()))
    order_groups = Counter()
    for group_key, entries in groups.items():
        for order_id in {c.get('订单号') for c in entries if c.get('订单号')}:
            order_groups[group_key[0], order_id] += 1
    for key, contexts in groups.items():
        orders = {c.get('订单号') or c['来源示例'] for c in contexts}
        whole_order = len(orders) == 1 and order_groups[key[0], next(iter(orders))] == 1
        multiple_tracks = key[1] == '运单' and re.search(r'[,，;；\n/|]', key[2])
        actual_tracking = key[1]=='运单' and not multiple_tracks and all(c.get('_按实际运单') for c in contexts)
        audit = {'店铺': key[0], '分组类型': key[1], '分组编号': key[2], '订单数': len(orders),
                 '日期': sorted({str(c.get('日期') or '') for c in contexts}), '包裹': [], '分摊': [],
                 '商品明细': [{'编码':c['编码'],'数量':c['数量']} for c in contexts]}
        try:
            expanded = [contents(table, c) for c in contexts]
            bags = list(chain.from_iterable(expanded))
            audit['零售包装总数']=len(bags)
            for item,context,content in zip(audit['商品明细'],contexts,expanded):
                item['每件袋数']=float(Decimal(len(content))/number(context['数量']))
                item['袋数']=len(content)
            approved = configured_packing(table,contexts,bags,audit,actual_only=bool(actual_tracking)) if whole_order else None
            merged = len(orders) > 1 and key[1] == '运单'
            fixed, remaining = [], bags
            if approved is None and not (merged or actual_tracking):
                fixed, remaining = specification_parcels(carton_catalog, bags, lambda b: b['code'],
                    pair_other_sizes=applies(key[0]) and key[1] == '订单')
            if not fixed and approved is None and not (merged or actual_tracking):
                continue
            # The saved SKU quote applies only if that sale unit still ships as one parcel.
            if fixed and not remaining:
                audit['按规格预计装箱'] = [[b['code'] for b in pack] for pack in fixed]
                audit['按规格预计箱数'] = len(fixed)
            if (not multiple_tracks and approved is None and len(contexts) == 1 and contexts[0]['数量'] == 1
                    and len(bags) <= 2 and len(fixed) + bool(remaining) <= 1
                    and not any(b.get('estimate') or b.get('supplemented') for b in bags)):
                if fixed and not remaining and len(bags) > 1:
                    table.parcel_audit.append(audit)
                continue
            if any(b['weight'] is None for b in bags):
                missing = '、'.join(sorted({b['code'].upper() for b in bags if b['weight'] is None}))
                raise ValueError(f'合并/拆单包裹缺实测重量（{missing}），不能按商品净克重或价格比例补造')
            if key[1] == '缺订单号' and len(bags) > 1:
                raise ValueError('缺订单号，无法核实同单装袋数量')
            if multiple_tracks and approved is None:
                tracks = {v.strip() for v in re.split(r'[,，;；\n/|]', key[2]) if v.strip()}
                if not (whole_order and fixed and len(remaining) <= 1 and len(fixed) + len(remaining) == len(tracks)):
                    raise ValueError('运单字段包含多个单号，需补每包装袋明细')
            carriers = {normalize_match_code(c.get('快递公司')) for c in contexts if c.get('快递公司')}
            if len(carriers) > 1:
                raise ValueError('相同运单号的快递公司冲突')
            regions = {destination_region(c['省'], c['市']) for c in contexts if destination_region(c['省'], c['市'])}
            if len(regions) > 1:
                raise ValueError('相同订单/运单的收货地区冲突')
            cities = {normalize_match_code(c['市']).removesuffix('市') for c in contexts if c['市']}
            if len(cities) > 1:
                raise ValueError('相同订单/运单的收货城市冲突')
            for c in contexts:
                if normalize_match_code(c['市']).removesuffix('市') == '深圳' and c['省'] and destination_region(c['省'], c['市']) == '':
                    raise ValueError('收货省份与深圳市冲突')
            destination = next((c for c in contexts if destination_region(c['省'], c['市'])), contexts[0])
            invariant=False
            if approved is not None:
                layouts = [approved]
            elif merged or actual_tracking:
                layouts = [[bags]]
            else:
                layouts = estimated_layouts(fixed, remaining, table, destination)
                if fixed:
                    audit['按规格分包'] = True
                invariant = len(remaining) > 8 and len({pack_signature(b) for b in remaining}) > 1
            total = None
            chosen = None
            for layout in layouts:
                quotes = []
                for pack in layout:
                    weight,volume,quote = pack_quote(table,pack,destination['省'],destination['市'])
                    if quote.amount is None:
                        raise ValueError(quote.reason)
                    quotes.append((pack, weight, volume, quote))
                price = sum((Decimal(str(q.amount)) for _, _, _, q in quotes), Decimal(0))
                if total is not None and price != total:
                    raise ValueError('混合货品不同装袋方式的运费不同，需补每包装袋明细')
                total, chosen = price, quotes
            if chosen is None:
                raise ValueError('无可用包裹装袋方案')
            total_weight = sum((b['weight'] for b in bags), Decimal(0))
            label = '同运单合并发货，一包计费后按重量分摊' if merged else '同订单每2个零售包装一包，按各包重量计费'
            if actual_tracking and not merged:label='同一实际发货运单，一包计费后按货品重量分摊'
            if approved is not None:label=audit['装包依据']+'；按各包重量计费'
            if audit.get('按规格分包'):label='按零售货品规格自动测算装箱，按各箱重量计费'
            if invariant:label+='；所有合法装包方案总费用一致，所列装包仅为核价示例'
            for pack, weight, volume, quote in chosen:
                audit['包裹'].append({'袋数': len(pack), '实重g': float(weight),
                    '体积cm3': float(volume) if volume else None, '费用': quote.amount,
                    '货品': [b['code'] for b in pack], '报价来源': quote.source,
                    '重量来源': sorted({b['source'] for b in pack} | ({'单袋单发按含箱参考重'} if len(pack)==1 and pack[0].get('boxed') else set()))})
            audit.update({'口径': label, '包裹数': len(chosen), '总费用': float(total), '总重量g': float(total_weight)})
            sources = '；'.join(q.source for _, _, _, q in chosen)
            estimates = '；'.join(dict.fromkeys([q.estimate for _, _, _, q in chosen if q.estimate]
                + [b['estimate'] for b in bags if b.get('estimate')]
                + ([audit['装包依据']] if approved is not None and '估算' in audit['装包依据'] else [])))
            for context, content in zip(contexts, expanded):
                weight = sum((b['weight'] for b in content), Decimal(0))
                share = total * weight / total_weight
                unit = share / Decimal(str(context['数量']))
                weights = '+'.join(f'{w:g}g/{len(pack)}袋' for pack, w, _, _ in chosen)
                detail = f'{label}；{key[1]}={key[2]}；{len(bags)}个包装→{len(chosen)}包（{weights}），共{total:g}元；该明细重量{weight:g}/{total_weight:g}g，分摊{share:g}元，单件{unit:g}元；{sources}'
                context['_包裹报价'] = ShippingQuote(float(unit), detail, estimate=estimates)
                audit['分摊'].append({'订单号': context.get('订单号'), '编码': context['编码'],
                    '数量': context['数量'], '重量g': float(weight), '分摊费用': float(share),
                    '每件快递成本': float(unit), '重量来源': sorted({b['source'] for b in content})})
        except ValueError as error:
            audit['待补原因'] = str(error)
            for context in contexts:
                context['_包裹报价'] = ShippingQuote(None, '', str(error))
        table.parcel_audit.append(audit)
    from pathlib import Path
    if os.environ.get('DAILY_REPORT_ARCHIVE_DIR'):
        import hashlib
        archive = Path(os.environ['DAILY_REPORT_ARCHIVE_DIR'])
        if archive.is_dir():
            scope = '|'.join(sorted({str(c.get('店铺') or '') for cs in groups.values() for c in cs}))
            suffix = hashlib.sha256(scope.encode('utf-8')).hexdigest()[:12]
            write_audit(table, archive / f'商品日报_运费核对_{suffix}.xlsx')


def write_audit(table, output):
    from pathlib import Path
    path = Path(output).with_name(Path(output).stem + '_包裹运费核对.json')
    payload = {'规则版本': '2026-11-28', '包裹分组': getattr(table, 'parcel_audit', [])}
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
    return path
