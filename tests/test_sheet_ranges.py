"""全内存飞书。运行 python3 -B -m unittest discover -s tests -v，不访问配置和业务样本。"""
from concurrent.futures import ThreadPoolExecutor
from contextlib import ExitStack
from io import BytesIO
import json
from pathlib import Path
import unittest
from unittest.mock import patch
from urllib.parse import unquote

import openpyxl
from openpyxl.utils import range_boundaries
import requests

import factory_archive as fa
import finished_products as fp
import natural
import upload_registry as reg
from sheet_ranges import SheetError


def book(key=1):
    wb = openpyxl.Workbook()
    ws = wb.active
    for c, label in {1:'序号', 2:'品名', 3:'单号', 5:'成色', 6:'件数', 7:'出货重', 12:'主石', 28:'合计'}.items():
        ws.cell(4, c, label)
    for c, value in {1:1, 2:'模拟', 3:f'B-XH-1-2-{key}', 5:'PT950', 6:1, 7:2, 28:11}.items():
        ws.cell(9, c, value)
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


class Reply:
    def __init__(self, data, code=0):
        self.data, self.code = data, code

    def raise_for_status(self):
        if self.code:
            raise requests.HTTPError("private URL")

    def json(self):
        return {"code": self.code, "msg": "PRIVATE_message.xlsx", "data": self.data}


class Grid:
    """行和列均以 1 起算。只存有内容的行，模拟服务端省略分页尾部的空行。"""
    def __init__(self, count, width=5, title=reg.TITLE):
        self.count, self.width, self.title = count, width, title
        self.sid = 's'
        self.rows = {1: list(reg.HEADER)} if title == reg.TITLE else {}
        self.reads, self.writes, self.batches, self.added = [], [], [], []
        self.read_error = self.fail_stage = self.fault = None
        self.omit_read = self.bad_add = False

    def meta(self):
        return dict(sheet_id=self.sid, title=self.title,
                    grid_properties=dict(row_count=self.count, column_count=self.width))

    def bounds(self, area):
        sid, coords = area.split("!")
        x, y, right, end = range_boundaries(coords)
        assert sid == self.sid
        assert 1 <= y <= end <= self.count and end - y + 1 <= 5000, area
        assert 1 <= x <= right <= self.width and right - x + 1 <= 100, area
        return x, y, right, end

    def get(self, url, **kwargs):
        if url.endswith('/sheets/query'):
            return Reply({'sheets': [self.meta()]})
        assert '/values/' in url
        area = unquote(url.split('/values/')[1])
        self.reads.append(area)
        x, y, right, end = self.bounds(area)
        if self.read_error == y:
            return Reply({}, 90202)
        if self.omit_read:
            return Reply({})
        rows = [self.rows.get(n, [])[x-1:right] for n in range(y, end+1)]
        while rows and not any(v not in (None, '') for v in rows[-1]):
            rows.pop()
        return Reply({'valueRange': {'range': area, 'values': rows}})

    def post(self, url, json, **kwargs):
        if url.endswith('/values_batch_update'):
            assert 0 < len(json["valueRanges"]) <= 100
            for item in json["valueRanges"]:
                x, y, right, end = self.bounds(item['range'])
                assert (x, y) == (right, end)
            self.batches.append(json["valueRanges"])
            return Reply({})
        assert url.endswith('/dimension_range'), '禁止整表追加、插入和重试'
        dim = json["dimension"]
        n = dim["length"]
        assert dim["sheetId"] == self.sid and 0 < n <= 5000
        self.added.append((dim['majorDimension'], n))
        if dim["majorDimension"] == "ROWS":
            self.count += n
        else:
            self.width += n
        return Reply({'addCount': 0 if self.bad_add else n})

    def put(self, url, **kwargs):
        assert url.endswith('/values')
        block = kwargs['json']['valueRange']
        area, values = block['range'], block['values']
        x, y, right, end = self.bounds(area)
        assert len(values) == end-y+1 and all(len(r) == right-x+1 for r in values)
        self.writes.append(area)
        stage = 'flow'
        if self.title == reg.TITLE:
            status = values[-1][3]
            if status.startswith(reg.ACTION_PREFIX):
                event = json.loads(status[len(reg.ACTION_PREFIX):])
                stage = event.get('state', event['kind'])
            else:
                stage = status
        fault = self.fault if self.fail_stage == stage else None
        if fault:
            self.fail_stage = None
        if fault == '90202':
            return Reply({}, 90202)
        for n, row in enumerate(values, y):
            prev = self.rows.get(n, [])
            assert not any(prev[x-1:right]), "覆盖已有单元格"
            self.rows[n] = prev[:x-1] + [None]*max(0, x-1-len(prev)) + row + prev[right:]
        if fault == 'timeout':
            raise requests.Timeout("PRIVATE_url")
        data = dict(updatedRange=area, updatedRows=len(values), updatedColumns=right-x+1,
                    updatedCells=len(values)*(right-x+1))
        if fault == 'empty':
            data = {}
        elif fault == 'range':
            data['updatedRange'] = 'other!A1:E1'
        elif fault == 'rows':
            data['updatedRows'] = 0
        elif fault == 'cells':
            data['updatedCells'] = 1
        return Reply(data)


class Offline(unittest.TestCase):
    def setUp(self):
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        self.replace(requests.Session, 'request', side_effect=AssertionError("未模拟的网络请求"))
        self.replace(fp.FinishedProductsClient, '_headers', return_value={})
        self.replace(natural.FeishuSheetClient, '_headers', return_value={})
        self.client = fp.FinishedProductsClient('offline', 'test', spreadsheet_token='fake', sheet_id='s')
        self.content = book()

    def replace(self, obj, name, *args, **kw):
        return self.stack.enter_context(patch.object(obj, name, *args, **kw))

    def grid(self, *args, **kw):
        grid = Grid(*args, **kw)
        for method in ('get', 'post', 'put'):
            self.replace(requests, method, getattr(grid, method))
        return grid


class Registry(Offline):
    def test_lifecycle_and_stale_cache(self):
        for count, used in [(5008, 5008), (10000, 9998), (10005, 10004),
                            (50023, 50023), (50023, 5003)]:
            with self.subTest(count=count, used=used):
                g = self.grid(count)
                g.rows[used] = [None, None, None, None, '尾列独有']
                info = reg.check_and_record(self.client, self.content, 'first.xlsx')
                self.assertFalse(info['seen'])
                self.assertNotIn('record_error', info)
                self.assertEqual(g.rows[used+1][3], '已加载')
                # 另一页面在生成前扩行、写入，中间留空。旧缓存既可能过小，也可能过大。
                g.count += 3
                other = g.count
                g.rows[other] = ['other']
                info['sheet']['grid_properties']['row_count'] = 1
                reg.record_generated(self.client, info, 'first.xlsx')
                self.assertEqual(g.rows[other+1][3], '已生成结果')
                info['sheet']['grid_properties']['row_count'] = 200000
                reg.record_action(self.client, info, 'first.xlsx', {'kind':'jst_generated', 'scope':'模拟'})
                for state in ('started', 'written'):
                    reg.record_action(self.client, info, 'first.xlsx',
                                      dict(kind='archive', factory='广州', batch='batch', state=state))
                    self.assertEqual(reg.archive_state(self.client, '广州', 'batch'), state)
                duplicate = reg.check_and_record(self.client, self.content, 'renamed.xlsx')
                self.assertTrue(duplicate['seen'] and duplicate['generated'] and duplicate['jst_generated'])
                self.assertEqual(duplicate['archives'], {'广州':'written'})
                self.assertEqual(g.rows[other], ['other'])
                self.assertEqual(g.writes, [f's!A{i}:E{i}' for i in (used+1, *range(other+1, other+5))])
                self.assertIn('s!A1:E5000', g.reads)
                self.assertNotIn('s!A1:E5008', g.reads)
                self.assertEqual(g.rows[used][-1], '尾列独有')

    def test_header_once_and_raw_only_match(self):
        g = self.grid(1)
        g.rows.clear()
        info = reg.check_and_record(self.client, self.content, 'file.xlsx')
        self.assertEqual(g.writes, ['s!A1:E2'])
        self.assertEqual(g.added, [('ROWS', 1)])
        self.assertEqual(g.rows[1], reg.HEADER)
        g.rows[2][0] = 'another'
        self.assertTrue(reg.check_and_record(self.client, self.content, 'again.xlsx')['seen'])
        self.assertEqual(len(g.writes), 1)
        g.rows[1] = ['invalid']
        with self.assertRaises(RuntimeError):
            reg.record_generated(self.client, info, 'file.xlsx')
        self.assertFalse(info['generated'])

    def test_100k_guard_and_early_warning(self):
        g = self.grid(100000)
        g.rows[99999] = ['old']
        with self.assertLogs('factory.sheets', 'WARNING') as log:
            reg._append(self.client, g.meta(), [['test']*5])
        self.assertIn('near_limit', str(log.output))
        self.assertEqual(len(reg._read(self.client, g.meta())), 100000)
        with self.assertRaises(SheetError):
            reg._append(self.client, g.meta(), [['test']*5])
        self.assertFalse(g.added)
        g.count += 1
        with self.assertRaises(SheetError):
            reg._read(self.client, g.meta())
        self.assertEqual(g.writes, ['s!A100000:E100000'])

    def test_invalid_read_or_grid_and_ambiguous_growth(self):
        for fault in ('missing', 'growth', 'renamed', 'grid', 'header'):
            with self.subTest(fault=fault):
                g = self.grid(5008)
                g.rows[5008] = ['old']
                saved = g.meta()
                if fault == 'missing': g.omit_read = True
                if fault == 'growth': g.bad_add = True
                if fault == 'renamed': g.sid = 'changed'
                if fault == 'grid': g.count = None
                if fault == 'header': g.rows.pop(1)
                with self.assertRaises(RuntimeError):
                    reg._append(self.client, saved, [['test']*5])
                self.assertFalse(g.writes)

    def test_uncertain_registry_never_replays(self):
        for fault in ('90202', 'range', 'rows', 'cells', 'empty', 'timeout'):
            with self.subTest(fault=fault):
                g = self.grid(5008)
                g.fail_stage, g.fault = '已加载', fault
                with self.assertLogs('factory.sheets') as logs:
                    info = reg.check_and_record(self.client, self.content, 'PRIVATE.xlsx')
                self.assertIn('record_error', info)
                self.assertNotIn('PRIVATE', str(logs.output))
                self.assertIn('stage=registry.loaded', str(logs.output))
                if fault == '90202':
                    self.assertIn('code=90202', str(logs.output))
                self.assertEqual(len(g.writes), 1)

    def test_parallel_writers_get_distinct_rows(self):
        g = self.grid(5008)
        g.rows[5008] = ['old']
        with ThreadPoolExecutor(4) as pool:
            list(pool.map(lambda i: reg._append(self.client, g.meta(), [[str(i)]*5]), range(8)))
        self.assertEqual(len(set(g.writes)), 8)
        self.assertEqual({g.rows[n][0] for n in range(5009,5017)}, set(map(str,range(8))))

    def test_same_workbook_concurrent_upload_is_registered_once(self):
        g = self.grid(5008)
        with ThreadPoolExecutor(3) as pool:
            infos = list(pool.map(lambda n: reg.check_and_record(self.client, self.content, str(n)), range(3)))
        self.assertEqual(sum(info['seen'] for info in infos), 2)
        self.assertEqual(len(g.writes), 1)

    def test_started_needs_space_for_result(self):
        g = self.grid(100000)
        g.rows[99999] = ['old']
        with self.assertRaises(SheetError):
            reg.record_action(self.client, dict(content='x', raw='y', sheet=g.meta()),
                              'x', dict(kind='archive', state='started', factory='二厂', batch='b'))
        self.assertFalse(g.writes or g.added)

    def test_preflight_detects_another_writer(self):
        g = self.grid(5008)
        original = g.get
        def intercept(url, **kwargs):
            if url.endswith('s!A2:E2'):
                g.rows[2] = ['occupied']
            return original(url, **kwargs)
        self.replace(requests, 'get', intercept)
        with self.assertRaises(SheetError):
            reg._append(self.client, g.meta(), [['test']*5])
        self.assertFalse(g.writes)


class FlowAndCost(Offline):
    def test_five_sheet_tails_and_sparse_columns(self):
        self.client.spreadsheet_token = fa.TOKEN
        class Rows(list):
            pass
        for code, name in fa.NAMES.items():
            for used in (4996, 5008, 10005, 50100):
                with self.subTest(factory=code, used=used):
                    g = self.grid(used+1, 208, '广州' if code == 'A' else name)
                    g.rows[used] = [None]*207 + ['最后一列']
                    rows = Rows([['data']*105 for _ in range(6)])
                    self.assertEqual(fa.append_archive(self.client, rows, code), g.title)
                    self.assertEqual(rows.first_row, used+3)
                    self.assertEqual(g.added, [('ROWS', 7)])
                    self.assertEqual(len(g.writes), 2)
                    self.assertEqual(g.rows[used+8], rows[-1])
                    self.assertEqual(g.rows[used][-1], '最后一列')

    def test_flow_rejected_or_unconfirmed(self):
        self.client.spreadsheet_token = fa.TOKEN
        for fault in ('90202', 'range', 'empty', 'timeout', 'rows'):
            g = self.grid(10005, 10, '二厂')
            g.fail_stage, g.fault = 'flow', fault
            with self.assertRaises(fa.ArchiveAPIError if fault == '90202' else fa.ArchiveUncertain):
                fa.append_archive(self.client, [['data']], 'B')
            self.assertEqual(len(g.writes), 1)

    def test_wide_archive_expands_and_splits_both_axes(self):
        g = self.grid(5000, 5, '二厂')
        self.client.spreadsheet_token = fa.TOKEN
        class Rows(list):
            pass
        rows = Rows([['x']*207] * 4)
        fa.append_archive(self.client, rows, 'B')
        self.assertEqual(g.added, [('COLUMNS', 100), ('COLUMNS', 100), ('COLUMNS', 2)])
        self.assertEqual(g.rows[4], rows[-1])
        # 单个快照仍受原有 5000 行保护，底层分块器也不能发出超限范围。
        g = self.grid(5001, 5, '二厂')
        fa.append_archive(self.client, Rows([['x']] * 5001), 'B')
        self.assertEqual(g.writes, ['s!A1:A5000', 's!A5001:A5001'])

    def test_partial_archive_is_never_reported_as_definite_failure(self):
        g = self.grid(5008, 101, '二厂')
        self.client.spreadsheet_token = fa.TOKEN
        def reject_second(url, **kwargs):
            if g.writes:
                return Reply({}, 90202)
            return g.put(url, **kwargs)
        self.replace(requests, 'put', reject_second)
        with self.assertRaises(fa.ArchiveUncertain):
            fa.append_archive(self.client, [['x']*101], 'B')
        self.assertEqual(len(g.writes), 1)

    def test_both_finished_sheets_preserve_absolute_row_and_cost_column(self):
        for title in ('成品新单', '真诚成品新单'):
            g = self.grid(10005, 60, title)
            g.rows[1] = ['表头']
            g.rows[10003] = ['B-XH-1-2-3'] + [None]*6 + ['二厂待出货'] + [None]*4 + [10]
            item = {'match_key': 'B-XH-1-2-3', 'cost': 8}
            result = fp.sync_costs(self.client, [item])
            self.assertTrue(reg.sheet_confirmed(result))
            self.assertEqual(g.batches, [[{'range':'s!M10003:M10003', 'values': [[18]]},
                                        {'range':'s!H10003:H10003', 'values': [['二厂']]}]])
            self.assertEqual(g.reads, ['s!A1:AZ5000', 's!A5001:AZ10000', 's!A10001:AZ10005'])
            self.assertEqual(len(self.client.load_all_rows(max_row=2000)), 1)
            g.read_error = 5001
            with self.assertRaises(SheetError):
                fp.sync_costs(self.client, [item])
            self.assertEqual(len(g.batches), 1)

    def test_many_cost_updates_are_chunked(self):
        g = self.grid(10500, 52, '成品新单')
        self.client.batch_write([(10000+n, 'M', 1) for n in range(201)])
        self.assertEqual([len(batch) for batch in g.batches], [100,100,1])

    def test_gia_refresh_and_later_pages(self):
        g = self.grid(5008, 32, '订货')
        g.rows[1] = ['商品名称', '证书编号', '成本']
        g.rows[5007] = ['模拟', '123456', 57]
        client = natural.FeishuSheetClient('offline', 'test')
        sheets = client.list_sheets(natural.GIA_TOKEN)
        self.assertEqual(natural.search_gia(client, sheets, '', '123456')['cost1'], 57)
        g.count = 10005
        g.rows[10005] = ['模拟', '987654', 72]
        sheets = client.list_sheets(natural.GIA_TOKEN)
        self.assertEqual(natural.search_gia(client, sheets, '', '987654')['cost1'], 72)
        self.assertIn('s!A10001:AF10005', g.reads)
        g.read_error = 5001
        client.list_sheets(natural.GIA_TOKEN)
        with self.assertRaises(SheetError):
            natural._load_gia_sheet(client, 's')
        self.assertNotIn('s', client.gia_cache)


class ArchivePage(Offline):
    """跑真实 Streamlit 脚本与登记逻辑。两份合成工厂单，仅第一份注入故障。"""
    def setUp(self):
        super().setUp()
        import streamlit as st
        import feishu_client
        self.replace(feishu_client, 'load_credentials', return_value=('offline', 'test'))
        self.replace(feishu_client.FeishuClient, '_get_token', return_value='offline')
        self.g = self.grid(5008)
        self.g.rows[5008] = ['old']
        files = [self.content, book(2)]

        def upload(*args, **kwargs):
            if not kwargs.get('accept_multiple_files'):
                return None
            result = []
            for i, data in enumerate(files):
                uploaded = BytesIO(data)
                uploaded.name, uploaded.size = f'倾诚-PRIVATE_{i}.xlsx', len(data)
                result.append(uploaded)
            return result

        self.replace(st, 'file_uploader', upload)
        self.write = self.replace(fa, 'append_archive', return_value='二厂')

    def page(self):
        from streamlit.testing.v1 import AppTest
        app = Path(__file__).resolve().parents[1] / 'app.py'
        view = AppTest.from_file(str(app), default_timeout=90).run()
        self.assertFalse(view.exception)
        next(b for b in view.button if '开始' in b.label).click().run()
        self.assertFalse(view.exception)
        done = [h for h in view.session_state['history'] if h['类型'] == '工厂单完成']
        self.assertEqual(len(done), 2)
        return view

    def verify_failure(self, stage, code, calls):
        with self.assertLogs("factory.sheets", "ERROR") as messages:
            view = self.page()
        self.assertEqual(self.write.call_count, calls)
        self.assertIn(f'stage={stage} code={code}', str(messages.output))
        self.assertNotIn('PRIVATE', str(messages.output))
        self.assertNotIn('xlsx', str(messages.output))
        self.assertFalse(any('全部处理完' in s.value for s in view.success))
        self.assertTrue(any('1 份工厂流水需要核对' in s.value for s in view.warning))
        self.assertEqual(sum('已写入工厂流水' in s.value for s in view.success), 1)

    def test_upload_failure_stops_only_affected_file(self):
        self.g.fail_stage, self.g.fault = '已加载', '90202'
        self.verify_failure('registry.loaded', '90202', 1)

    def test_generated_receipt_missing(self):
        self.g.fail_stage, self.g.fault = 'jst_generated', 'empty'
        self.verify_failure('registry.generated', 'receipt', 1)

    def test_started_rejected(self):
        self.g.fail_stage, self.g.fault = 'started', '90202'
        self.verify_failure('registry.archive_started', '90202', 1)

    def test_started_uncertain_does_not_record_failed(self):
        self.g.fail_stage, self.g.fault = 'started', 'range'
        self.verify_failure('registry.archive_started', 'receipt', 1)
        events = [json.loads(r[3][len(reg.ACTION_PREFIX):]) for r in self.g.rows.values()
                  if len(r) > 3 and r[3].startswith(reg.ACTION_PREFIX)]
        self.assertEqual([e['state'] for e in events if e['kind'] == 'archive'],
                         ['started', 'started', 'written'])

    def test_archive_result_missing(self):
        self.g.fail_stage, self.g.fault = 'written', 'empty'
        self.verify_failure('registry.archive_result', 'receipt', 2)

    def test_data_write_rejected(self):
        self.write.side_effect = [fa.ArchiveAPIError(90202, 'PRIVATE_name.xlsx'), '二厂']
        self.verify_failure('archive.write', '90202', 2)

    def test_success(self):
        view = self.page()
        self.assertEqual(self.write.call_count, 2)
        self.assertTrue(any('2 份全部处理完' in s.value for s in view.success))
        self.assertEqual(sum('已写入工厂流水' in s.value for s in view.success), 2)


if __name__ == '__main__':
    unittest.main()
