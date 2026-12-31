"""工厂单号规则。YYMM 是单号的一部分，不截年、不改日和尾号的原始写法。"""
from datetime import date
import re


ORDER_BODY = r'(?:\d{1,2}|2\d(?:0[1-9]|1[0-2]))-\d{1,2}-\d+'
BARE_ORDER = re.compile(ORDER_BODY)
F_ORDER = re.compile(r'F-' + ORDER_BODY, re.I)
MENGGE_ORDER = re.compile(r'(?:(?:ZC-)?E-)?' + ORDER_BODY, re.I)


def with_factory(code, order):
    """仅补缺失的本厂前缀，保留 XH、ZC 等业务标识。"""
    if code == 'E' and order.upper().startswith('ZC-E-'):
        return 'ZC-E-' + order[5:]
    prefix = code + '-'
    if order[:len(prefix)].upper() == prefix:
        return prefix + order[len(prefix):]
    return prefix + order


def restore_order_date(value):
    """只用于单号列。Excel 将 2701-01-1 按 年-月-日 存储。"""
    if isinstance(value, date) and 2601 <= value.year <= 2912 and 1 <= value.year % 100 <= 12:
        return f'{value.year}-{value.month:02d}-{value.day}'
    return value
