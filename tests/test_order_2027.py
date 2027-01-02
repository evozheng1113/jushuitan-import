"""事项 340：只用虚构工作簿与模拟飞书，不加载凭据或发请求。"""
import ast
from datetime import date, datetime
from io import BytesIO
import os
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
import unittest
from unittest.mock import Mock, patch

from openpyxl import Workbook

import buxin_sync
import factories
import finished_products as fp
import jushuitan_import as jst
import natural
from order_numbers import BARE_ORDER, restore_order_date
import zhencheng_bitable as zc


def book(rows, title="测试"):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    for row, cells in rows.items():
        for col, value in cells.items():
            ws.cell(row, col, value)
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    buf.seek(0)
    return buf


def parse(code, value):
    cells = {
        'A': {1: 1, 3: value, 6: '戒指', 7: 'PT950', 13: 1},
        'B': {1: 1, 2: '戒指', 3: value, 5: '18K', 6: 1, 28: 100},
        'D': {1: 1, 3: value, 7: '戒指', 8: '18K', 15: 1, 38: 100},
        'E': {1: 1, 2: value, 3: '戒指', 4: '18K', 6: 1, 7: 1, 10: 1, 32: 100},
    }[code]
    src = book({9 if code == 'B' else 6: cells})
    with NamedTemporaryFile(suffix='.xlsx') as temp:
        temp.write(src.getvalue())
        temp.flush()
        items = factories.get_parser(code)(temp.name, pt_price=350, au_price=720)
    item, = items
    return item


class Orders(unittest.TestCase):
    def setUp(self):
        deny = patch('requests.Session.request', side_effect=AssertionError('offline only'))
        deny.start()
        self.addCleanup(deny.stop)

    def test_new_and_old_customer_keys(self):
        for code in 'ABDE':
            for number in ('12-31-1', '12-31-2', '1-1-1', '01-01-1', '2701-01-1', '2701-1-1', '2712-31-99'):
                for prefix in ('', code + '-', code.lower() + '-'):
                    with self.subTest(code=code, number=number, prefix=prefix):
                        item = parse(code, prefix + number)
                        self.assertEqual(item['类别'], '客户单')
                        self.assertEqual(item['飞书匹配键'], code + '-' + number)

    def test_no_double_factory_in_jst(self):
        for code in 'ABE':
            for order in ('2701-01-1', '12-31-1', 'XH-2701-01-1'):
                for prefix in ('', code + '-', code.lower() + '-'):
                    item = {'单号': prefix + order, '类别': '客户单'}
                    row = jst.build_row_from_item(item, code, None)
                    self.assertEqual(row['商品编码'], code + '-' + order)
        self.assertIsNone(jst.build_row_from_item({'单号': 'D-12-31-2'}, 'D', None)['商品编码'])

    def test_legacy_non_date_factory_numbers(self):
        for code in 'BDE':
            self.assertEqual(parse(code, '123-456-7')['飞书匹配键'], code + '-123-456-7')
        row = jst.build_row_from_item({'单号': 'ZC-E-2701-01-1'}, 'E', None)
        self.assertEqual(row['商品编码'], 'ZC-E-2701-01-1')

    def test_stock_routes(self):
        for code in 'ABDE':
            for number in ('12-31-1', '2701-01-1'):
                key = f'{code}-XH-{number}'
                item = parse(code, key)
                self.assertEqual(item['类别'], '现货')
                sync, = fp.build_sync_items_from_factory_items([item])
                self.assertEqual(sync['match_key'], key)
        for number in ('12-31-1', '2701-01-1'):
            item = parse('E', 'E-ZC-' + number)
            self.assertEqual(item['类别'], '部门-真诚-现货')
            self.assertEqual(fp.build_sync_items_from_factory_items([item]), [])

    def test_stock_range(self):
        for sep in (' 至 ', '\n至\n', '至'):
            order = 'A-XH-2701-01-1' + sep + 'A-XH-2701-01-5'
            rows = fp.build_sync_items_from_factory_items([parse('A', order)])
            self.assertEqual([r['match_key'] for r in rows], [f'A-XH-2701-01-{i}' for i in range(1, 6)])
        bounds = ['A-XH-12-31-1', '至', 'A-XH-2701-01-5']
        self.assertEqual(fp._expand_xh_range(bounds), bounds[::2])

    def test_stock_no_cross_year_write(self):
        client = Mock()
        client.load_all_rows.return_value = [['表头'], ['B-XH-1-1-1'], ['B-XH-01-01-1'],
                                             ['B-XH-2701-01-1'] + [''] * 6 + ['二厂待出货'] + [''] * 4 + [10]]
        client.batch_write.return_value = {'code': 0}
        fp.sync_costs(client, [{'match_key': 'B-XH-2701-01-1', 'cost': 5}])
        client.batch_write.assert_called_once_with([(4, 'M', 15), (4, 'H', '二厂')])

    def test_guangzhou_stock_year_not_yymm(self):
        for year in (2026, 2027, 2028):
            self.assertEqual(parse('A', f'{year}-01-1')['类别'], '现货')
        for value in ('2701-01-1', 'A-2701-01-1', 'a-2701-01-1'):
            self.assertEqual(parse('A', value)['飞书匹配键'], 'A-2701-01-1')

    def test_excel_order_dates(self):
        for code in 'ABDE':
            self.assertEqual(parse(code, datetime(2701, 1, 1))['飞书匹配键'], code + '-2701-01-1')
        self.assertEqual(restore_order_date(date(2912, 12, 31)), '2912-12-31')
        self.assertEqual(factories._unwrap_datetime_order(date(2012, 3, 4)), '12-3-4')
        for year in (2026, 2027, 2600, 2713, 2913, 3012):
            d = date(year, 1, 1)
            self.assertEqual(restore_order_date(d), d)

    def test_mengge_orders(self):
        for number in ('12-31-1', '2701-01-1', '2701-1-1'):
            self.assertEqual(zc._mengge_order_variants(number), [number, 'ZC-E-' + number])
            self.assertTrue(zc._looks_like_order(number))
            for prefix in ('E-', 'ZC-E-'):
                self.assertTrue(zc._looks_like_order(prefix + number))
                self.assertEqual(zc._mengge_order_variants(prefix + number), [prefix + number])
        for stock in ('E-ZC-2701-01-1', 'E-XH-2701-01-1'):
            self.assertEqual(zc._mengge_order_variants(stock), [])
        self.assertEqual(parse('E', '2701--01-1')['飞书匹配键'], 'E-2701-01-1')
        self.assertEqual(parse('E', '6--5-2')['飞书匹配键'], 'E-6-5-2')

    def test_daibao_number(self):
        for number in ('12-31-2', '2701-01-1', '2701-1-1'):
            for prefix in ('D-', '真诚D-', ''):
                self.assertEqual(zc._daibao_order_number(prefix + number), 'D-' + number)
        self.assertIsNone(zc._daibao_order_number('D-XH-2701-01-1'))

    def test_buxin_parse_and_route(self):
        for raw, expected in [('F-12-31-8', 'F-12-31-8'), (' f--2701-01-1 ', 'F-2701-01-1'),
                              ('F-2701-1-1', 'F-2701-1-1'), (datetime(2701, 1, 1), '2701-01-1')]:
            src = book({1: {2: '2027年1月2日'}, 2: {1: '订单号', 2: '客户'},
                        4: {1: raw, 6: '戒指', 7: 1, 12: 1}, 5: {2: '合计'}}, 'PT出货单')
            item, = natural.parse_buxin(src, 720, 350)
            self.assertEqual(item['下单单号'], expected)
            self.assertEqual(item['_布心批次'], '2027-01-02')
            full = expected if expected.startswith('F-') else None
            self.assertEqual(natural._is_buxin_order(expected), bool(full))
            self.assertEqual(zc._buxin_order_number(item), full)
            self.assertEqual(natural._jst_code(item), full)

    def test_buxin_bare_requires_factory(self):
        for key in ('2701-01-1', '12-31-8', 'F-2701-01-1', 'F-12-31-8'):
            item = {'_工厂': '布心', '下单单号': key}
            fields = [{'field_name': '下单单号'}, {'field_name': '下单工厂'}]
            with patch.object(buxin_sync, '_search', return_value=({'record_id': 'fake'}, key)) as find:
                rec, _, error = buxin_sync.prepare_matches(None, [item], fields, 'fake', 'fake')[id(item)]
                self.assertIsNone(error)
                self.assertEqual(rec['record_id'], 'fake')
                self.assertEqual(find.call_args.args[-2:], ([key], None if key.startswith('F-') else '下单工厂'))

    def test_mengge_natural_and_no_name_fallback(self):
        for number in ('ZC-E-2701-01-1', '2701-01-1', 'E-2701-01-1', 'ZC-E-12-31-1'):
            with self.subTest(number=number):
                src = book({6: {1: '19楼', 2: number, 4: '戒指', 5: '18K', 6: 1, 12: 1, 32: 100}})
                item, = natural.parse_menggou(src, 720, 350)
                self.assertEqual(item['款号'], number)
                self.assertEqual(item['类别'], '部门-真诚-客户单')
                item.update({'_工厂': '猛哥', '镶嵌成本': 100, '飞书客户名': '测试'})
                client = Mock()
                client.list_fields.return_value = [{'field_name': name, 'type': typ} for name, typ in
                                                   [('下单单号', 1), ('客户名称', 1), ('镶嵌成本', 2)]]
                with patch.object(zc, '_find_unique_order', return_value=(None, None)) as lookup:
                    result = zc.sync_zhencheng_costs(client, [item])
                self.assertTrue(result['not_found'])
                self.assertEqual(lookup.call_args.args[-1], zc._mengge_order_variants(number))
                client.find_by_field.assert_not_called()
                client.update_record.assert_not_called()

    def test_sales_tables_new_order_or_conflict(self):
        for factory, key in [('布心', 'F-2701-01-1'), ('黛宝', 'D-2701-01-1')]:
            client = Mock()
            client.list_fields.return_value = [{'field_name': '下单单号', 'type': 1},
                                               {'field_name': '镶嵌成本', 'type': 2}]
            item = {'no': 1, '_工厂': factory, '下单单号': key, '款号': key, '镶嵌成本': 15}
            rec = {'record_id': 'new', 'fields': {}}
            for conflict in (False, True):
                hits = [{'new': rec}, {}, {'other': rec} if conflict else {}]
                with patch.object(zc, '_daibao_find_exact', side_effect=hits) as find:
                    res = zc.sync_zhencheng_costs(client, [item], dry_run=True)
                self.assertEqual([c.args[-1] for c in find.call_args_list], [[key], [key], [key]])
                self.assertEqual(bool(res['errors']), conflict)
                self.assertEqual(res['matched'], 0 if conflict else 1)
                client.update_record.assert_not_called()

    def test_invalid_yymm(self):
        for bad in ('2700-01-1', '2713-01-1', '2701-1 2-1', '27-1-1-1', '2027-01-01-1'):
            self.assertFalse(BARE_ORDER.fullmatch(bad))
            self.assertFalse(natural._is_buxin_order('F-' + bad))
            self.assertIsNone(zc._daibao_order_number('D-' + bad))

    def test_factory_hint_order_and_version(self):
        # 仅执行页面的工厂判定，避免导入 Streamlit 入口触发页面动作。
        src = (Path(__file__).resolve().parents[1] / 'app.py').read_text()
        self.assertIn('版本：2027.01.01.1 · 兼容27年新收支表与旧收支表双表精准回填', src)
        nodes = [node for node in ast.parse(src).body
                 if (isinstance(node, ast.Assign) and getattr(node.targets[0], 'id', '') == 'FACTORY_HINTS')
                 or (isinstance(node, ast.FunctionDef) and node.name == 'auto_detect_factory')]
        env = {'os': os, 're': re}
        exec(compile(ast.Module(body=nodes, type_ignores=[]), 'app.py', 'exec'), env)
        detect = env['auto_detect_factory']
        for year in ('2026', '2027', '2028'):
            self.assertEqual(detect('SG' + year + '.xlsx'), 'D')
        for other, code in [('广州SG2027', 'A'), ('JCSG2027', 'B'), ('天然钻石SG2027', 'E'),
                            ('SG2027ZC', 'D'), ('ZC27', 'BUXIN'), ('008-SG27', 'D')]:
            self.assertEqual(detect(other), code)
