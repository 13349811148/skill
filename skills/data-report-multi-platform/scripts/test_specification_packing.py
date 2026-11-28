"""Verify the same retail packing rule drives freight and carton costs."""
import unittest
from decimal import Decimal
from unittest.mock import patch

from goods_catalog import GoodsCatalog
from packing_policy import match_size_layout
from parcel_shipping import prepare
from shipping_costs import ShippingQuote, ShippingTable, capture_shipping_order


class SpecificationPackingTests(unittest.TestCase):
    def setUp(self):
        records = {}
        for code, grams, unit in (('small', 200, '袋'), ('near', 206, '袋'),
                                  ('medium', 300, '袋'), ('wide1', 408, '袋'),
                                  ('wide2', 420, '袋'), ('wide3', 658, '袋'),
                                  ('box', 420, '盒')):
            records[code] = {'code': code, 'name': f'产品{grams}g', 'unit': unit,
                             'kind': '货品', 'carton': (Decimal(5), 1, 0, Decimal(1), Decimal('1.50'))}
        records['bundle'] = {'code': 'bundle', 'name': '双规格组合', 'unit': '套',
                             'kind': '组合装', 'bom': 'small×1；near×1',
                             'carton': (Decimal(10), 2, 0, Decimal(1), Decimal('1.50'))}
        self.table = ShippingTable()
        self.table.goods_catalog = GoodsCatalog(records)
        self.table.goods_catalog.carton_enabled = True
        self.table.packing_rules = []
        self.table.measurements = {code: {'重量(g)': 500} for code in records}

    def ship(self, lines, tracking=''):
        groups = []
        for code, quantity in lines:
            group = {'日期': '2026-11-28', '店铺名称': '测试店'}
            order = {'订单号': 'order01', '省': '安徽', '运单号': tracking}
            capture_shipping_order(group, order, quantity, code, 'fixture', confirmed_parcel=bool(tracking))
            groups.append(group)
        with patch('parcel_shipping.parcel_quote', return_value=ShippingQuote(2, '测试报价')):
            prepare(groups, self.table)
        audit, = self.table.parcel_audit
        entries = [next(iter(group['_运费订单'].values())) for group in groups]
        return audit, entries

    def test_mixed_specs_after_bundle_expansion(self):
        audit, entries = self.ship([('bundle', 1), ('medium', 3), ('wide1', 1),
                                    ('wide2', 1), ('wide3', 1), ('box', 2)])
        layout = sorted(tuple(sorted(box['货品'])) for box in audit['包裹'])
        self.assertEqual(layout, [('box',), ('box',), ('medium',), ('medium','medium'),
                                  ('near','small'), ('wide1','wide2'), ('wide3',)])
        self.assertTrue(audit['按规格分包'])
        self.assertEqual(audit['总费用'], 14)
        self.assertEqual(sum(e['_发货纸箱分摊'] for e in entries), Decimal('8.50'))

    def test_confirmed_waybill_and_exact_weight_evidence(self):
        audit, _ = self.ship([('box', 2)], tracking='YT123')
        self.assertEqual(audit['包裹数'], 1)
        layout = [('bundle', 1, 'YT1', '')]
        catalog = self.table.goods_catalog
        self.assertTrue(match_size_layout(catalog, layout))
        self.assertTrue(match_size_layout(catalog, layout, {'retail_size_parcels_g': [[200, 206]]}))
        self.assertFalse(match_size_layout(catalog, layout, {'retail_size_parcels_g': [[200, 200]]}))

    def test_box_count_is_known_even_with_missing_freight_weight(self):
        self.table.measurements.pop('near')
        audit, entries = self.ship([('small', 1), ('near', 1)])
        self.assertEqual(audit['按规格预计箱数'], 1)
        self.assertEqual(audit['按规格预计装箱'], [['near', 'small']])
        self.assertTrue(all(e['_包裹报价'].amount is None for e in entries))
