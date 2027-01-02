"""合成记录测试。执行页面真实客户单循环，网络层全部替换。"""
import ast
import math
from pathlib import Path
import unittest
from unittest.mock import Mock, patch

import requests

import feishu_client as fc
import zhencheng_bitable as zc


NEW, OLD, ZC = 'tblfappbvSg9Kqv6', 'tbl2GcSHhDqgQzv7', zc.ZHENCHENG_TABLE_ID
ORDER, CERT = '下单单号', '证书编码'


def page_code():
    tree = ast.parse((Path(__file__).resolve().parents[1] / 'app.py').read_text())
    fetch, = [n for n in tree.body if getattr(n, 'name', '') == '_fetch_after_update']
    loop, = [n for n in ast.walk(tree) if isinstance(n, ast.For)
             and ast.unparse(n.iter) == 'enumerate(clients)']
    return compile(ast.Module(body=[fetch, loop], type_ignores=[]), 'app.py', 'exec')


CUSTOMERS = page_code()


def reply(body):
    return Mock(status_code=200, json=Mock(return_value=body))


def record(rid='rec1', **fields):
    return dict(record_id=rid, fields=fields)


class Sales(unittest.TestCase):
    def setUp(self):
        # 禁止任何未替换的 HTTP 请求和认证。
        self.enterContext(patch.object(requests.Session, 'request', side_effect=AssertionError('offline')))
        self.client = fc.FeishuClient('offline', 'offline')
        self.client._headers = Mock(return_value={})
        self.client.list_fields = Mock(return_value=[
            {'field_name': k, 'type': v} for k, v in
            [(ORDER, 1), (CERT, 1), ('镶嵌成本', 2), ('利润', 20), ('利润率', 20)]])
        self.pages, self.searches, self.writes, self.reads = {}, [], [], []
        self.enterContext(patch.object(requests, 'post', self.search))
        self.enterContext(patch.object(requests, 'put', self.write))
        self.enterContext(patch.object(requests, 'get', self.read))

    def add(self, table, value, *records, field=ORDER):
        self.pages[table, field, value] = dict(code=0, data=dict(items=list(records)))

    def search(self, url, *, json, **kwargs):
        table = url.split('/tables/')[1].split('/')[0]
        cond, = json['filter']['conditions']
        self.assertEqual(cond['operator'], 'is')
        value, = cond['value']
        key = table, cond['field_name'], value
        self.searches.append(key)
        return reply(self.pages.get(key, dict(code=0, data=dict(items=[]))))

    def write(self, url, *, json, **kwargs):
        self.writes.append((url.split('/tables/')[1], json['fields']))
        return reply(dict(code=0))

    def read(self, url, **kwargs):
        target = url.split('/tables/')[1]
        self.reads.append(target)
        cost = self.writes[-1][1]['镶嵌成本']
        rec = record(target.split('/')[-1], 镶嵌成本=cost, 利润=13, 利润率=0.25)
        return reply(dict(code=0, data=dict(record=rec)))

    def customer(self, order, cert=None, overwrite=False, sync=True):
        item = dict(no=1, 飞书匹配键=order, 证书编号=cert, 镶嵌成本=7)
        log = []
        env = dict(clients=[item], _client=self.client, APP_TOKEN=fc.APP_TOKEN,
                   SALES_TABLES=fc.SALES_TABLES, sync_feishu=sync, overwrite=overwrite,
                   debug_mode=False, progress=Mock(), feishu_hit=0, feishu_miss=[],
                   refunded=0, accumulated=0, write_ok=0, write_fails=[],
                   append=log.append, math=math, time=Mock(time=Mock(return_value=0)))
        # 只让成功读回的轮询进入第二次读取，异常时也有确定的超时。
        env['time'].time.side_effect = [0, 1, 5]
        exec(CUSTOMERS, env)
        self.log = '\n'.join(log)
        return item

    def natural(self, key, cert=None, count=1):
        items = [dict(no=i, _工厂='布心' if key.startswith('F') else '黛宝',
                      下单单号=key, 款号=key, 证书号=cert, 镶嵌成本=7) for i in range(count)]
        return zc.sync_zhencheng_costs(self.client, items)

    def test_cultured_years_and_readback(self):
        for key, table in [('A-2701-01-1', NEW), ('B-2701-01-1', NEW),
                           ('A-12-31-1', OLD), ('B-12-31-2', OLD),
                           ('A-12-01-3', NEW), ('B-2701-02-2', OLD)]:
            with self.subTest(key=key):
                self.add(table, key, record('rec2'))
                item = self.customer(key)
                self.assertEqual(self.searches[-2:], [(NEW, ORDER, key), (OLD, ORDER, key)])
                self.assertEqual((item['_table_id'], item['_record_id']), (table, 'rec2'))
                target = table + '/records/rec2'
                self.assertEqual(self.writes[-1], (target, {'镶嵌成本': 7, '裸钻成本': 0}))
                self.assertEqual(self.reads[-2:], [target, target])
                self.assertEqual((item['飞书利润'], item['飞书利润率']), (13, .25))
                self.assertIn('已写入 ' + fc.SALES_TABLES[table], self.log)

    def test_cert_fallback_and_cert_only(self):
        for key, table in [('A-2701-01-1', OLD), (None, NEW)]:
            cert = 'test-' + table
            self.add(table, cert, record('certRec'), field=CERT)
            self.customer(key, cert)
            self.assertEqual(self.searches[-2:], [(NEW, CERT, cert), (OLD, CERT, cert)])
            self.assertEqual(self.writes[-1][0], table + '/records/certRec')
            self.assertEqual(self.reads[-1], self.writes[-1][0])

    def test_cross_table_same_record_id(self):
        for field in (ORDER, CERT):
            for table in (NEW, OLD):
                self.add(table, 'key', record(), field=field)
            self.customer('key' if field == ORDER else 'missing', 'key')
            self.assertIn('请核对', self.log)
        self.assertFalse(self.writes)

    def test_same_target_two_keys_or_conflicting_certificate(self):
        self.add(OLD, 'A-12-31-1', record())
        self.add(OLD, 'C1', record(), field=CERT)
        self.customer('A-12-31-1', 'C1')
        self.assertEqual(len(self.writes), 1)
        self.add(NEW, 'C2', record('other'), field=CERT)
        self.customer('A-12-31-1', 'C2')
        self.add(OLD, 'C3', record('other'), field=CERT)
        self.customer('A-12-31-1', 'C3')
        self.add(NEW, 'C4', record(), record('other'), field=CERT)
        self.customer('A-12-31-1', 'C4')
        self.assertEqual(len(self.writes), 1)

    def test_query_failures_never_fall_through(self):
        self.add(NEW, 'key', record())
        for page in [dict(code=99), dict(code=0), dict(code=0, data={}),
                     dict(code=0, data=dict(items=[record(None)])),
                     dict(code=0, data=dict(items=[record(), record('r2')])),
                     dict(code=0, data=dict(items=[], total=2)),
                     dict(code=0, data=dict(items=[], has_more=True))]:
            self.pages[OLD, ORDER, 'key'] = page
            self.customer('key', 'cert')
            self.assertIn('收支表2026', self.log)
        self.assertFalse(self.writes)
        self.assertFalse(any(k[1] == CERT for k in self.searches))

    def test_zero_total_without_items_is_a_miss(self):
        self.pages[NEW, ORDER, 'old'] = dict(code=0, data=dict(total=0, has_more=False))
        self.add(OLD, 'old', record())
        self.customer('old')
        self.assertEqual(self.writes[0][0], OLD + '/records/rec1')

    def test_df_wrong_readback_no_second_write(self):
        key = 'D-2701-01-1'
        self.add(NEW, key, record())
        with patch.object(requests, 'get', return_value=reply(
                dict(code=0, data=dict(record=record('wrong', 利润=77))))):
            detail, = self.natural(key)['details']
        self.assertNotIn('profit', detail)
        self.assertIn('待刷新', detail['note'])
        self.assertEqual(len(self.writes), 1)

    def test_cert_partial_failure(self):
        self.add(NEW, 'c', record(), field=CERT)
        self.pages[OLD, CERT, 'c'] = dict(code=12)
        self.customer('missing', 'c')
        self.assertFalse(self.writes)

    def test_no_hit_or_read_only(self):
        self.customer('missing', 'c')
        self.assertIn('找不到', self.log)
        self.add(NEW, 'key', record())
        self.customer('key', sync=False)
        self.assertIn('命中 收支表2027', self.log)
        self.assertFalse(self.writes or self.reads)

    def test_refund_zero(self):
        self.add(OLD, 'a', record(货物状态='退货中', 镶嵌成本=12))
        self.customer('a')
        self.assertEqual(self.writes, [(OLD + '/records/rec1', {'镶嵌成本': 0})])
        self.assertFalse(self.reads)

    def test_accumulate_or_overwrite(self):
        self.add(NEW, 'a', record(裸钻成本=1, 镶嵌成本=2.1))
        self.customer('a')
        self.customer('a', overwrite=True)
        self.assertEqual([w[1] for w in self.writes], [{'镶嵌成本': 10}, {'镶嵌成本': 7}])

    def test_wrong_readback_never_used(self):
        self.add(NEW, 'a', record())
        with patch.object(requests, 'get', return_value=reply(
                dict(code=0, data=dict(record=record('wrong', 利润=77, 镶嵌成本=7))))):
            item = self.customer('a')
        self.assertIsNone(item['飞书利润'])
        self.assertIn('公式刷新慢', self.log)
        self.assertEqual(len(self.writes), 1)

    def test_df_all_three_tables(self):
        for key, table in [('D-2701-01-1', NEW), ('F-2701-01-1', NEW),
                           ('D-12-31-2', OLD), ('F-12-31-8', OLD),
                           ('D-2701-02-2', ZC), ('F-12-31-2', ZC)]:
            self.add(table, key, record())
            result = self.natural(key, '备注' if key.startswith('F') else None)
            self.assertEqual(result['updated'], 1, result['errors'])
            self.assertEqual(self.searches[-3:], [(t, ORDER, key) for t in (NEW, OLD, ZC)])
            self.assertEqual(self.writes[-1], (table + '/records/rec1', {'镶嵌成本': 7}))
            self.assertEqual(self.reads[-1], self.writes[-1][0])
            detail, = result['details']
            self.assertEqual((detail['table_id'], detail['profit'], detail['rate']), (table, 13, .25))

    def test_df_cross_table_and_same_table(self):
        for key in ('D-2701-01-1', 'F-12-31-8'):
            for a, b in [(OLD, NEW), (NEW, ZC), (OLD, ZC)]:
                self.pages.clear()
                for table in (a, b):
                    self.add(table, key, record())
                self.assertTrue(self.natural(key)['errors'])
            self.pages.clear()
            self.add(NEW, key, record(), record('rec2'))
            self.assertTrue(self.natural(key)['errors'])
        self.assertFalse(self.writes)

    def test_df_duplicate_batch_and_existing_f_cost(self):
        key = 'F-2701-01-1'
        self.add(NEW, key, record())
        self.assertEqual(len(self.natural(key, count=2)['errors']), 2)
        self.add(NEW, key, record(镶嵌成本=10))
        self.assertIn('已有镶嵌成本', self.natural(key)['errors'][0])
        self.assertFalse(self.writes)

    def test_daibao_cert_conflict(self):
        for table in (NEW, OLD):
            self.add(table, 'LG000000', record(), field=CERT)
        self.assertTrue(self.natural('D-2701-01-1', 'LG000000')['errors'])
        self.assertFalse(self.writes)

    def test_df_incomplete_search(self):
        key = 'D-2701-01-1'
        self.add(NEW, key, record())
        self.pages[ZC, ORDER, key] = dict(code=0, data=dict(items=[], has_more=True))
        self.assertTrue(self.natural(key)['errors'])
        self.assertFalse(self.writes)
