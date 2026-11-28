"""按货品目录中的零售规格测算装箱，称重资料单独用于运费。"""
import re
from collections import Counter, defaultdict
from decimal import Decimal
from functools import lru_cache

from data_quality_protection import normalize_match_code


def applies(shop):
    return '抖店' in str(shop) or '抖音' in str(shop)


@lru_cache(maxsize=4096)
def spec(name, unit):
    if not unit or unit in ('片', '个', '块'):
        return None
    masses = set()
    for value, measure in re.findall(r'(\d+(?:\.\d+)?)(千克|公斤|kg|克|g)(?![a-z])', normalize_match_code(name)):
        masses.add(Decimal(value) * (1000 if measure in ('千克', '公斤', 'kg') else 1))
    if len(masses) == 1:
        return next(iter(masses)), unit
    return None


@lru_cache(maxsize=4096)
def retail_unit(name, unit):
    if unit in ('袋', '盒', '包'):
        return unit
    if unit in ('', '件', '份', '箱'):
        if re.search(r'盒装|[1１]\s*盒', name):
            return '盒'
        if re.search(r'袋装|八边封袋|[1１]\s*袋', name):
            return '袋'
    return unit


@lru_cache(maxsize=4096)
def size_group(name, unit, pair_other_sizes):
    unit = retail_unit(name, unit)
    if unit == '盒':
        return '盒装', 1
    labelled = spec(name, unit)
    if labelled:
        grams, _ = labelled
        if unit in ('袋', '包'):
            if grams in (408, 420, 658):
                return '408/420/658g袋', 2
            if grams in (200, 206):
                return '200g袋', 2
            if grams == 300:
                return f'{int(grams)}g袋', 2
        if pair_other_sizes:
            return f'{grams:g}g{unit}', 2
    return None


def specification_parcels(catalog, pieces, code_of, *, pair_other_sizes=False):
    """Return determined cartons and the pieces still subject to the legacy freight rules."""
    records = getattr(catalog, 'records', {})
    groups = defaultdict(lambda: defaultdict(list))
    other, loose = [], []
    for piece in pieces:
        code = normalize_match_code(code_of(piece))
        item = records.get(code, {})
        carton = item.get('carton')
        if carton and carton[1] == 0 and carton[2] > 0:
            loose.append(piece)
            continue
        group = size_group(item.get('name') or '', item.get('unit') or '', pair_other_sizes)
        if group is None or carton and (carton[1] != 1 or carton[2]):
            other.append(piece)
        else:
            groups[group][code].append(piece)
    if not groups:
        return [], pieces
    boxes = []
    for group, by_code in sorted(groups.items()):
        capacity = group[1]
        remainder = []
        for code in sorted(by_code):
            batch = by_code[code]
            full = len(batch) - len(batch) % capacity
            boxes.extend(batch[i:i+capacity] for i in range(0, full, capacity))
            remainder.extend(batch[full:])
        boxes.extend(remainder[i:i+capacity] for i in range(0, len(remainder), capacity))
    if loose:
        # A known loose gift travels inside a carton already needed for retail goods.
        min(boxes, key=len).extend(loose)
    return boxes, other


def same_size_parcels(catalog, pieces, code_of):
    boxes, remaining = specification_parcels(catalog, pieces, code_of, pair_other_sizes=True)
    return boxes if not remaining else None


def match_size_layout(catalog, layout, fact=None):
    """Evaluate waybill sale units after BOM expansion; never infer child counts from SKU presence."""
    per_track = defaultdict(list)
    masses = defaultdict(list)
    sale_counts = Counter()
    for code, count, tracking, _ in layout:
        sale_counts[normalize_match_code(code)] += count
        if normalize_match_code(code) not in getattr(catalog, 'records', {}):
            return None
        try:
            components = catalog.expand(code)
        except ValueError:
            return None
        for child, multiplier in components.items():
            n = Decimal(str(multiplier)) * count
            if n <= 0 or n != int(n):
                return None
            item = catalog.records.get(child, {})
            name, unit = item.get('name') or '', item.get('unit') or ''
            carton = item.get('carton')
            if not (fact and fact.get('retail_size_parcels_g')) and carton and (carton[1] != 1 or carton[2]):
                return None
            if fact and fact.get('retail_size_parcels_g'):
                labelled = spec(name, retail_unit(name, unit))
                if labelled is None:
                    return None
                masses[tracking].extend([labelled[0]] * int(n))
            else:
                group = size_group(name, unit, True)
                if group is None:
                    return None
                per_track[tracking].extend([group] * int(n))
    if fact and any(sale_counts[normalize_match_code(code)] != n for code, n in fact.get('sale_counts', {}).items()):
        return False
    if masses:
        recorded = sorted(tuple(sorted(map(Decimal, box))) for box in fact['retail_size_parcels_g'])
        return recorded == sorted(tuple(sorted(box)) for box in masses.values())
    if any(len(set(box)) != 1 or len(box) > box[0][1] for box in per_track.values()):
        return False
    totals = Counter(group for box in per_track.values() for group in box)
    return len(per_track) == sum((n + capacity - 1)//capacity for (_, capacity), n in totals.items())
