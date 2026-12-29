"""共享文件历史。只记录上传/生成结果，不把这些状态当作成本同步成功。"""
import hashlib
import io
import json
from threading import RLock
from datetime import datetime, timezone, timedelta
from urllib.parse import quote
import openpyxl
import requests
from sheet_ranges import LOG, MAX_ROWS, SheetError, checked_data, confirm_write, log_failure, read_rows, row_count

TITLE = '网站文件记录'
BASE = 'https://open.feishu.cn/open-apis'
HEADER = ['内容指纹', '文件名', '时间', '状态', '文件指纹']
MAX_REGISTRY_ROWS = 100_000
WARN_REGISTRY_ROWS = 80_000
# Streamlit 的多个页面线程共用本模块。在同一进程内串行完成查重、占位和表尾写入。
REGISTRY_LOCK = RLock()


def fingerprint(data):
    raw = hashlib.sha256(data).hexdigest()
    digest = hashlib.sha256(b'xlsx-content-v1\n')
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=False)
    try:
        for ws in wb.worksheets:
            digest.update(json.dumps(['sheet', ws.title], ensure_ascii=False).encode())
            for row_index, row in enumerate(ws.iter_rows(values_only=True), 1):
                values = list(row)
                while values and values[-1] is None: values.pop()
                if not values: continue
                digest.update(json.dumps([row_index, values], ensure_ascii=False,
                                         default=str, separators=(',', ':')).encode())
                digest.update(b'\n')
    finally:
        wb.close()
    return digest.hexdigest(), raw


def _request(client, method, suffix, **kwargs):
    response = getattr(requests, method)(BASE + suffix, headers=client._headers(json_body=True), timeout=30, **kwargs)
    return checked_data(response)


def _sheet(client, *, create=True):
    token = client.spreadsheet_token
    def lookup():
        data = _request(client, 'get', f'/sheets/v3/spreadsheets/{token}/sheets/query')
        if not isinstance(data.get('sheets'), list):
            raise SheetError('未读到工作表清单', 'invalid_read')
        matches = [s for s in data['sheets'] if s.get('title') == TITLE]
        if len(matches) > 1: raise RuntimeError('文件记录工作表重名，请核对')
        return matches[0] if matches else None
    sheet = lookup()
    if not sheet:
        if not create:
            raise SheetError('文件记录工作表已变动，请重查', 'grid')
        try:
            _request(client, 'post', f'/sheets/v2/spreadsheets/{token}/sheets_batch_update',
                     json={'requests': [{'addSheet': {'properties': {'title': TITLE}}}]})
        except Exception:
            # Another user may have created the same sheet concurrently.
            sheet = lookup()
            if not sheet: raise
        sheet = sheet or lookup()
        if not sheet: raise RuntimeError('未能创建文件记录工作表')
    return sheet


def _count(sheet):
    count = row_count(sheet)
    width = sheet['grid_properties'].get('column_count', len(HEADER))
    if type(width) is not int or width < len(HEADER):
        raise SheetError('网站文件记录的列数不完整，请先核对表头', 'grid')
    if count > MAX_REGISTRY_ROWS:
        raise SheetError('文件记录过多，需归档后再核对', 'capacity')
    return count


def _rows(client, sheet, first, last):
    def fetch(area):
        return _request(client, 'get', f'/sheets/v2/spreadsheets/{client.spreadsheet_token}/values/{quote(area, safe="!:")}')

    def cell_text(value):
        if value is None: return ''
        if isinstance(value, list):
            return ''.join(str(v.get('text', '')) if isinstance(v, dict) else str(v) for v in value)
        return str(value)

    rows = read_rows(fetch, sheet['sheet_id'], first, last, len(HEADER))
    rows = [[cell_text(v) for v in row] for row in rows]
    # 空表可能返回 []、[[]] 或多行 [null, ...]；这些都不是错误表头。
    while rows and not any(v.strip() for v in rows[-1]): rows.pop()
    return rows


def _verify_header(rows):
    if rows:
        header = [v.strip() for v in rows[0]]
        while header and not header[-1]: header.pop()
        if header != HEADER:
            raise RuntimeError('网站文件记录表头不符，请核对；不会覆盖原内容')


def _read(client, sheet):
    rows = _rows(client, sheet, 1, _count(sheet))
    _verify_header(rows)
    return rows


def _last_row(client, sheet, count):
    # 每次都重新核对表头、表尾。通常只需读末尾一小段，不能把中间空行当成追加点。
    if count <= 256:
        return len(_read(client, sheet))
    header = _rows(client, sheet, 1, 1)
    _verify_header(header)
    end = count
    size = 256
    while end > 1:
        start = max(2, end - size + 1)
        rows = _rows(client, sheet, start, end)
        if rows:
            if not header:
                raise SheetError('文件记录表缺少表头，已有内容不会被覆盖', 'invalid_read')
            return start + len(rows) - 1
        end, size = start - 1, MAX_ROWS
    return len(header)


def _append(client, sheet, values, *, reserve_result=False):
    with REGISTRY_LOCK:
        # 缓存里的 row_count 只代表上传当时。精确写入前重新取网格，禁用整表追加。
        current = _sheet(client, create=False)
        sid = current['sheet_id']
        if not sid or sheet['sheet_id'] != sid:
            raise SheetError('文件记录工作表已更换，请重查', 'grid')
        count = _count(current)
        last = _last_row(client, current, count)
        rows = values if last else [HEADER, *values]
        if not values or len(rows) > MAX_ROWS or any(len(r) != len(HEADER) for r in rows):
            raise ValueError('登记行范围无效')
        need = last + len(rows)
        # 不在明知没有结果登记空间时启动一批真实流水。
        if need + int(reserve_result) > MAX_REGISTRY_ROWS:
            raise SheetError('网站文件记录已满，请先归档核对', 'capacity')
        if need >= WARN_REGISTRY_ROWS:
            LOG.warning("sheets stage=registry.capacity code=near_limit")
        base = f'/sheets/v2/spreadsheets/{client.spreadsheet_token}'
        if need > count:
            extra = need - count
            reply = _request(client, 'post', base + '/dimension_range',
                             json={'dimension': {'sheetId': sid, 'majorDimension': 'ROWS', 'length': extra}})
            if type(reply.get('addCount')) is not int or reply['addCount'] != extra:
                raise SheetError('文件记录扩行未确认，已停止写入', 'receipt')
        # 预防取表尾、扩行期间目标被其他人占用。写请求只发一次，任何异常都不自动重放。
        if _rows(client, current, last + 1, need):
            raise SheetError('文件记录表尾已变化，请重查', 'grid')
        target = f'{sid}!A{last+1}:E{need}'
        result = _request(client, 'put', base + '/values',
                          json={'valueRange': {'range': target, 'values': rows}})
        confirm_write(result, target, len(rows), len(HEADER), all_cells=True)
        return need


def _row(content, raw, filename, status):
    now = datetime.now(timezone(timedelta(hours=8))).isoformat(timespec='seconds')
    return [content, str(filename), now, status, raw]


def check_and_record(client, data, filename):
    try:
        content, raw = fingerprint(data)
    except Exception as exc:
        raise RuntimeError(f'读取出货文件失败：{type(exc).__name__}：{exc}') from exc
    with REGISTRY_LOCK:
        return _record_loaded(client, content, raw, filename)


def _record_loaded(client, content, raw, filename):
    try:
        sheet = _sheet(client)
    except Exception as exc:
        raise RuntimeError(f'访问文件记录工作表失败：{exc}') from exc
    try:
        rows = _read(client, sheet)
    except Exception as exc:
        raise RuntimeError(f'读取上传记录失败：{exc}') from exc
    matches = [r for r in rows[1:] if r and (r[0] == content or (len(r) > 4 and r[4] == raw))]
    info = {'seen': bool(matches), 'generated': any(len(r) > 3 and r[3] == '已生成结果' for r in matches),
            'content': content, 'raw': raw, 'sheet': sheet}
    info.update(action_summary(matches))
    info['near_capacity'] = len(rows) >= WARN_REGISTRY_ROWS
    if not matches:
        try:
            last = _append(client, sheet, [_row(content, raw, filename, '已加载')])
            info['near_capacity'] = last >= WARN_REGISTRY_ROWS
        except Exception as exc:
            # 查询成功和写入历史失败是两种状态，不要把前者也标成未知。
            log_failure("registry.loaded", exc)
            info['record_error'] = '保存上传记录未获确认，请先重查。'
    return info


def record_generated(client, info, filename):
    if info.get('unknown') or info.get('generated'):
        return
    sheet = info.get('sheet') or _sheet(client)
    try:
        _append(client, sheet, [_row(info['content'], info['raw'], filename, '已生成结果')])
    except Exception as exc:
        log_failure("registry.generated", exc)
        raise
    info.pop('record_error', None)
    info['generated'] = True


ACTION_PREFIX = '操作v2:'


def action_summary(matches):
    summary = {'jst_generated': False, 'jst_scopes': [], 'cost_action': None, 'archives': {},
               'legacy_result': any(len(r)>3 and r[3]=='已生成结果' for r in matches)}
    for row in matches:
        if len(row)<4 or not row[3].startswith(ACTION_PREFIX):
            continue
        try:
            event = json.loads(row[3][len(ACTION_PREFIX):])
        except (ValueError, TypeError):
            continue
        if not isinstance(event, dict):
            continue
        if event.get('kind') == 'jst_generated':
            summary['jst_generated'] = True
            scope = event.get('scope', '')
            if scope and scope not in summary['jst_scopes']:
                summary['jst_scopes'].append(scope)
        if event.get('kind') == 'cost_sync':
            summary['cost_action'] = event
        if event.get('kind') == 'archive' and event.get('factory'):
            summary['archives'][event['factory']] = event.get('state')
        if event.get('kind') == 'spot_sync':
            summary['spot_sync'] = True
    return summary


# 这些状态表示流水已写入或可能已写入；started 表示上次开始写入后没有结果。
ARCHIVE_BLOCKING = {'started', 'written', 'uncertain', 'layout_incomplete'}
ARCHIVE_LABELS = {'started': '结果未确认', 'uncertain': '结果未确认', 'written': '已写入',
                  'layout_incomplete': '已写入，格式未完成', 'failed': '写入失败，未写入'}


def archive_state(client, factory, batch):
    """每次写流水前重新读记录表，不用页面缓存；读不到就报错，由调用方放弃写入。
    按工厂+本批内容判断：文件改名、或老sheet有变动，只要这批没变就算同一批。"""
    if not batch:
        raise RuntimeError('本批内容指纹缺失，无法确认是否写过流水')
    state = None
    for row in _read(client, _sheet(client))[1:]:
        if len(row) < 4 or not row[3].startswith(ACTION_PREFIX):
            continue
        try:
            event = json.loads(row[3][len(ACTION_PREFIX):])
        except (ValueError, TypeError):
            continue
        if isinstance(event, dict) and event.get('kind') == 'archive' \
                and event.get('factory') == factory and event.get('batch') == batch:
            state = event.get('state')
    return state


def status_lines(info):
    legacy = info.get('legacy_result', False)
    if info.get('jst_generated'):
        jst = '已生成' + ('（'+'、'.join(info.get('jst_scopes', []))+'）' if info.get('jst_scopes') else '')
    else:
        jst = '旧记录未区分' if legacy else '无生成记录'
    event = info.get('cost_action')
    if not event:
        cost = '旧记录未区分' if legacy else '无同步记录'
    else:
        written, already, failed = (event.get(k, 0) for k in ('written', 'already', 'failed'))
        if not event.get('complete'):
            cost = '结果未确认（处理中或中断）'
        elif failed:
            cost = '部分成功' if written or already else '未获成功确认'
        elif written:
            cost = '全部成功'
        elif already:
            cost = '已同步，本次跳过'
        else:
            cost = '本次无可同步项'
        if written or already or failed:
            cost += f'（写入{written} · 已同步跳过{already} · 待核对{failed}）'
    archives = info.get('archives') or {}
    archive = '、'.join(f"{name}{ARCHIVE_LABELS.get(state, '状态未知')}" for name, state in archives.items())
    return [f'聚水潭入库 Excel：{jst}', f'飞书成本同步：{cost}', f"工厂流水：{archive or '无写入记录'}"]


def record_action(client, info, filename, event):
    if info.get('unknown') or not info.get('content'):
        raise RuntimeError('文件记录不可用，无法保存分项操作状态')
    status = ACTION_PREFIX + json.dumps(event, ensure_ascii=False, separators=(',', ':'))
    sheet = info.get('sheet') or _sheet(client)
    _append(client, sheet, [_row(info['content'], info['raw'], filename, status)],
            reserve_result=event.get('kind') == 'archive' and event.get('state') == 'started')
    info['sheet'] = sheet
    info.pop('record_error', None)
    if event['kind'] == 'jst_generated':
        info['jst_generated'] = True
        scope = event.get('scope', '')
        if scope and scope not in info.setdefault('jst_scopes', []):
            info['jst_scopes'].append(scope)
    elif event['kind'] == 'cost_sync':
        info['cost_action'] = dict(event)
    elif event['kind'] == 'spot_sync':
        info['spot_sync'] = True
    elif event['kind'] == 'archive':
        info.setdefault('archives', {})[event['factory']] = event['state']
        info['archive_count'] = info.get('archive_count', 0) + 1


class CostProgress:
    def __init__(self, run_id):
        self.run_id = run_id
        self.written = self.already = self.failed = 0

    def add(self, total, written=0, already=0):
        written = max(0, min(int(written), int(total)))
        already = max(0, min(int(already), int(total)-written))
        self.written += written
        self.already += already
        self.failed += max(0, int(total)-written-already)

    def event(self, complete=False):
        return {'kind':'cost_sync', 'run_id':self.run_id, 'written':self.written,
                'already':self.already, 'failed':self.failed, 'complete':bool(complete)}


def sheet_confirmed(result):
    """匹配日志不等于写入确认；检查真实API回执，而不是包装层的code。"""
    response = result.get('response') or {}
    replies = response.get('responses') or []
    return bool(replies) and response.get('code') == 0 and all(r.get('code') == 0 for r in replies)


def already_synced(result):
    return sum(d.get('status') == 'skip' and '已同步' in str(d.get('reason', ''))
               for d in result.get('details', []))
