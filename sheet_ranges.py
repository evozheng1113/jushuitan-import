"""飞书 Sheets 的范围、回执和脱敏日志。行号为表内实际位置，从 1 开始。"""
import logging
import re

from openpyxl.utils import get_column_letter


MAX_ROWS = 5000
MAX_COLS = 100
LOG = logging.getLogger("factory.sheets")


class SheetError(RuntimeError):
    def __init__(self, message, code="unconfirmed"):
        self.code = code
        super().__init__(message)


def error_code(exc):
    """只取已知的错误码，不能把异常正文、URL、文件名或请求体打进日志。"""
    while exc is not None:
        code = str(getattr(exc, "code", ""))
        if re.fullmatch(r"-?[0-9]{1,9}", code) or code in (
                "receipt", "grid", "capacity", "invalid_read", "unconfirmed"):
            return code
        status = getattr(getattr(exc, "response", None), "status_code", None)
        if type(status) is int and 100 <= status <= 599:
            return f"http_{status}"
        exc = exc.__cause__
    return "unconfirmed"


def log_failure(stage, exc):
    # stage 仅由调用处的固定字符串指定。禁止传入动态表名、文件名和业务数据。
    LOG.error("sheets stage=%s code=%s", stage, error_code(exc))


def checked_data(response):
    """业务错误即使包在 HTTP 400 中也保留错误码。不要把缺失的响应当成空表。"""
    payload = response.json()
    code = payload.get("code") if isinstance(payload, dict) else None
    if type(code) is not int or code != 0:
        if re.fullmatch(r"-?[0-9]{1,9}", str(code)):
            raise SheetError(f"飞书错误 {code}，请核对后再操作", code)
        raise SheetError("飞书返回状态不完整")
    response.raise_for_status()
    data = payload.get("data")
    if not isinstance(data, dict):
        raise SheetError("飞书返回数据不完整")
    return data


def row_count(sheet):
    n = (sheet.get("grid_properties") or {}).get("row_count")
    if isinstance(n, str) and n.isascii() and n.isdigit():
        n = int(n)
    if type(n) is not int or n < 1:
        raise SheetError("未能确认工作表行数，已停止读写", "grid")
    return n


def sheet_bounds(sheets, sid, max_col):
    matches = [s for s in sheets if s.get("sheet_id") == sid]
    if not sid or len(matches) != 1:
        raise SheetError("无法唯一确定目标工作表", "grid")
    n = row_count(matches[0])
    width = matches[0]["grid_properties"].get("column_count", max_col)
    if type(width) is not int or width < 1:
        raise SheetError("未能确认工作表列数", "grid")
    return n, width if max_col is None else min(max_col, width)


def read_rows(fetch, sid, first, last, right, left=1):
    """读取矩形区域。飞书可省略每页尾部的空行和空列，拼接时必须保留其位置。"""
    if not sid or first < 1 or left < 1 or last < first or right < left:
        raise ValueError("表格读取范围无效")
    rows = []
    for top in range(first, last + 1, MAX_ROWS):
        bottom = min(top + MAX_ROWS - 1, last)
        block = []
        for col in range(left, right + 1, MAX_COLS):
            end = min(col + MAX_COLS - 1, right)
            area = f"{sid}!{get_column_letter(col)}{top}:{get_column_letter(end)}{bottom}"
            data = fetch(area)
            result = data.get("valueRange") or {}
            values = result.get("values")
            if result.get("range") and result["range"].split(":")[0] != area.split(":")[0]:
                raise SheetError("返回的数据起点与请求不符", "invalid_read")
            if not isinstance(values, list) or len(values) > bottom - top + 1:
                raise SheetError("读取结果不完整，无法确认数据位置", "invalid_read")
            for i, row in enumerate(values):
                if row is None:
                    row = []
                if not isinstance(row, list) or len(row) > end - col + 1:
                    raise SheetError("读取结果列数异常，无法确认数据位置", "invalid_read")
                if not any(v is not None and v != '' for v in row):
                    continue
                if i >= len(block):
                    block.extend([] for _ in range(i + 1 - len(block)))
                block[i].extend([None] * (col - left - len(block[i])))
                block[i].extend(row)
        if block:
            # 不要把上一页被省略的尾空行从后续行号中扣除。
            rows.extend([] for _ in range(top - first - len(rows)))
            rows.extend(block)
    return rows


def confirm_write(data, target, height, width, *, all_cells=False):
    """仅认可指定位置的完整 PUT 回执。更新结果不明确时不得重发。"""
    if (not isinstance(data, dict) or data.get("updatedRange") != target
            or type(data.get("updatedRows")) is not int or data["updatedRows"] != height
            or ("updatedColumns" in data and data["updatedColumns"] != width)
            or (all_cells and "updatedCells" in data and data["updatedCells"] != height * width)):
        raise SheetError("写入回执缺失或位置、数量不符，请先核对，勿重复操作", "receipt")
