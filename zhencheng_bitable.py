"""真诚部门 - 天然钻工厂单 → 飞书多维表 镶嵌成本同步 (v24.1)

匹配逻辑 = 真诚聚水潭 build_jst_row 的对齐版本:
  聚水潭里 `商品编码 = natural._norm_code(证书号)` (去多杠, 补 -1 后缀).
  真诚多维表就是聚水潭上游的数据表, 记录的证书 & 客户名 = 同一批客户.

猛哥客户单先按完整“下单单号”精确匹配，数字简写允许补 ZC-E-；
命中多条时停止该条写入。姓名日期/数字单号不拆成客户名模糊兜底。
黛宝 D-日期-尾号去除“真诚”标签后优先精确匹配下单单号。
其余匹配优先级 (证书优先, 每件唯一; 款号=客户名会重复所以兜底):
  1. 证书号 → 生成 4 种 variants 依次试 (原样 / -1 后缀 / 去 IGI-GIA-LG 前缀 / 去前缀+-1)
  2. 找不到 → 用款号 (客户名) 兜底
  3. 都失败 → 记 not_found

写入: 覆盖 (直接把该记录的 镶嵌成本 字段设为 item['镶嵌成本']).

同 4 家 parser (黛宝 / 布心 / 猛哥 / 二厂) 都用这套. 每件工厂单一 item = 一次写入;
猛哥同款号多行 (一对耳钉两只) 会写 2 次覆盖 → 需要多维表侧本身也是每只一条记录, 否则丢第一只.
后者是多维表设计问题, 不在同步侧解决 (跟聚水潭输出策略一致).
"""
import re, time
from feishu_client import FeishuClient, load_credentials, APP_TOKEN, SALES_TABLES, unique_sales_hit
from natural import _norm_code
from order_numbers import BARE_ORDER, F_ORDER, MENGGE_ORDER, ORDER_BODY, with_factory

# 一张正经证书（与 natural._SINGLE_CERT 一致）；布心证书栏偶尔写「中号镭射」或两张证书
_SINGLE_CERT = re.compile(r'^(?:GIA|IGI|LG)?[\s_-]*\d{6,}(?:\.0)?(?:-\d{1,2})?$', re.IGNORECASE)


# ============ 真诚部门多维表定位 ============
ZHENCHENG_APP_TOKEN = 'FNtHbYiW3a4dJasJJbucWlwMnlc'
ZHENCHENG_TABLE_ID  = 'tblzKxchN598phDb'


# ============ 字段名候选 (运行时自适应, 命中第一个就用) ============
CERT_FIELD_CANDIDATES = ['证书编码', '证书编号', '证书号', '商品编码']
NAME_FIELD_CANDIDATES = ['客户名称', '客户名', '客户', '下单单号', '款号']  # v24.2 客户名称优先
ORDER_FIELD_CANDIDATES = ['下单单号']
COST_FIELD_CANDIDATES = ['镶嵌成本', '成本3', '镶嵌费', '加工费', '镶工费', '工费']  # v27: 镶嵌 = 聚水潭成本3
# v24.1: 回读用 (公式字段, 只读)
PROFIT_FIELD_CANDIDATES = ['利润', '利润额', '毛利']
RATE_FIELD_CANDIDATES   = ['利润率', '毛利率']
# v27: 反向补空 (聚水潭 → 飞书, 只在飞书该字段空时才写)
# v27.3: 候选支持 tuple (关键字组, 全含即命中) 应对 "裸钻成本 副本 2" 这种全角/多空格变体
#       str 精确匹配 优先; tuple 模糊匹配 兜底; 全部跟 exclude_readonly 组合排除公式
BARE_COST_CANDIDATES    = [
    ('裸钻', '副本'),          # 模糊: 裸钻成本 副本 / 裸钻成本 副本2 / 裸钻成本副本 都命中
    '裸钻成本 副本', '裸钻成本 副本2',
    '裸钻成本',
    '成本1', '裸石成本', '裸钻',
]
SIDE_COST_CANDIDATES    = [
    ('配石', '副本'),          # 模糊: 配石成本 副本 等
    '配石成本 副本', '配石成本 副本2',
    '配石成本',
    '成本2', '散货成本', '副石成本',
]

# 飞书字段 type: 1=文本 2=数字 3=单选 4=多选 5=日期 7=复选框 11=人员
# 15=超链 17=附件 18=单向关联 19=Lookup 20=公式 21=双向关联 22=地理位置 23=群组
# 24=创建人 1005=创建时间 1006=修改时间 1004=修改人
_READONLY_FIELD_TYPES = {19, 20}   # Lookup 和 Formula 都不能写


# ============ 利润率阈值 (触发警示) ============
PROFIT_RATE_LOW  = 0.15
PROFIT_RATE_HIGH = 0.70


_STRIP_CERT_RE = re.compile(r'^\s*(IGI|GIA|LG)\s*(.+)$', re.IGNORECASE)


def _strip_cert_prefix(s):
    """去 IGI/GIA/LG 前缀 (跟 finished_products._strip_cert_prefix 同逻辑)."""
    if not s:
        return s
    m = _STRIP_CERT_RE.match(str(s))
    return m.group(2).strip() if m else str(s).strip()


def _cert_variants(cert):
    """生成一个证书号的所有可能存法 (按优先级):
       - _norm_code(原样): 跟聚水潭商品编码完全一致 (IGI... → IGI...-1)
       - 原样: 有些老数据可能没 -1 后缀
       - _norm_code(去前缀): 去 IGI/GIA/LG + -1 (807626332-1)
       - 去前缀原样: 807626332
    """
    if not cert:
        return []
    s = str(cert).strip()
    if not s:
        return []
    stripped = _strip_cert_prefix(s)
    seen, out = set(), []
    for v in (_norm_code(s), s, _norm_code(stripped), stripped):
        if v and v not in seen:
            seen.add(v)
            out.append(v)
    return out


def _pick_field(fields_meta, candidates, exclude_readonly=False):
    """按候选顺序找命中的字段名.
    v27.1: exclude_readonly=True 时跳过公式/Lookup 字段 (写入类字段用).
    v27.3: candidate 可以是 str (精确匹配) 或 tuple/list (关键字组, 名字含所有关键字即命中).
    """
    lookup = {f.get('field_name', '').strip(): f for f in fields_meta}
    for c in candidates:
        if isinstance(c, str):
            f = lookup.get(c)
            if not f:
                continue
            if exclude_readonly and f.get('type') in _READONLY_FIELD_TYPES:
                continue
            return c
        elif isinstance(c, (tuple, list)):
            # 模糊: 字段名含所有关键字即命中 (按 fields_meta 顺序取第一个)
            for f in fields_meta:
                name = f.get('field_name', '').strip()
                if not name or not all(kw in name for kw in c):
                    continue
                if exclude_readonly and f.get('type') in _READONLY_FIELD_TYPES:
                    continue
                return name
    return None


_CN_PREFIX_RE = re.compile(r'^[一-龥]+')


def _name_variants(name):
    """v26.1 + v29.3: 生成客户名候选 (多维表通常存纯客户名):
       - 原样 (万一存全名)
       - 拆 '-' 每一段
       - 每段的"中文前缀" (去日期 8.22 / 尾数字 之类)
       例:
         '曾开心8.22--肖金林' → ['曾开心8.22--肖金林', '曾开心8.22', '曾开心', '肖金林']
         '罗燕婷8.26-2--张晓婷' → ['罗燕婷8.26-2--张晓婷', '罗燕婷8.26', '罗燕婷', '张晓婷']
         '谢小姐' → ['谢小姐']
    """
    if not name:
        return []
    s = str(name).strip()
    if not s:
        return []
    out = [s]

    def _push(p):
        p = (p or '').strip()
        if p and p not in out and len(p) >= 2:
            out.append(p)

    # 先按 - 拆
    parts = s.split('-') if '-' in s else [s]
    for part in parts:
        _push(part)
        # v29.3: 提取中文前缀 (去日期/数字尾巴, 保留纯中文名)
        m = _CN_PREFIX_RE.match(part.strip())
        if m:
            _push(m.group(0))
    return out


def _mengge_order_variants(order):
    """保留完整下单单号；数字简写仅补 ZC-E-，不改日期/尾号。"""
    s = str(order or '').strip()
    if not s or re.match(r'^[A-Za-z]-(?:ZC|XH)-', s, re.I):
        return []  # 现货编号不当成客户单
    variants = [s]
    if BARE_ORDER.fullmatch(s):
        variants.append('ZC-E-' + s)
    return variants


def _daibao_order_number(order):
    """只清理黛宝订单中的部门标签，完整保留 D 前缀、日期与尾号。"""
    value = str(order or '').replace('真诚', '').strip()
    return with_factory('D', value) if re.fullmatch(r'(?:D-)?' + ORDER_BODY, value, re.I) else None


def _buxin_order_number(item):
    """布心工厂单 A 列的 F 订单号（完整保留 F 前缀、日期、尾号）；不是布心或没有就返回 None。"""
    if item.get('_工厂') != '布心':
        return None
    value = str(item.get('下单单号') or '').strip()
    return value.upper() if F_ORDER.fullmatch(value) else None


def _looks_like_order(order):
    s = str(order or '').strip()
    return bool(MENGGE_ORDER.fullmatch(s)
                or re.search(r'\d{1,2}[./月]\d{1,2}', s))


def _find_unique_order(client, field, variants):
    """独立查询下单单号，多个候选必须共同指向唯一记录。"""
    import requests
    records = {}
    for value in variants:
        url = (f'https://open.feishu.cn/open-apis/bitable/v1/apps/{ZHENCHENG_APP_TOKEN}'
               f'/tables/{ZHENCHENG_TABLE_ID}/records/search')
        response = requests.post(url, headers=client._headers(), json={
            'filter': {'conjunction': 'and', 'conditions': [{
                'field_name': field, 'operator': 'is', 'value': [value],
            }]},
        }, timeout=10)
        data = response.json()
        if data.get('code') != 0:
            raise RuntimeError(f"下单单号查询失败: {data.get('code')} {data.get('msg')}")
        page = data.get('data') or {}
        found = page.get('items') or []
        if page.get('has_more') or len(found) > 1:
            raise RuntimeError(f'下单单号 {value!r} 命中多条记录，需人工核对')
        for record in found:
            rid = record.get('record_id')
            if not rid:
                raise RuntimeError('下单单号查询结果缺少 record_id')
            records[rid] = (record, f'{field}={value}')
    if len(records) > 1:
        raise RuntimeError('原单号与补前缀单号命中不同记录，需人工核对')
    return next(iter(records.values()), (None, None))


def _get_record_by_id(client, app_token, table_id, record_id):
    """GET 单条记录 (用于轮询公式刷新)."""
    import requests
    url = (f'https://open.feishu.cn/open-apis/bitable/v1/apps/{app_token}'
           f'/tables/{table_id}/records/{record_id}')
    r = requests.get(url, headers=client._headers(), timeout=10)
    return r.json().get('data', {}).get('record', {})


def _wait_formula_refresh(client, record_id, cost_field, target_cost,
                           profit_field, rate_field, max_wait=6):
    """v24.1: 写完镶嵌成本后轮询等公式刷新, 返回 (profit, rate).
       判断: 记录里 cost_field 已刷新到 target_cost, 再等 0.4s 让下游公式算完.
    """
    deadline = time.time() + max_wait
    last_rec = None
    while time.time() < deadline:
        try:
            rec = _get_record_by_id(client, ZHENCHENG_APP_TOKEN,
                                     ZHENCHENG_TABLE_ID, record_id)
        except Exception:
            rec = None
        if rec:
            last_rec = rec
            fields = rec.get('fields', {})
            cur_cost = FeishuClient.get_number(fields.get(cost_field))
            if cur_cost is not None and abs(cur_cost - target_cost) < 0.5:
                time.sleep(0.4)
                try:
                    rec2 = _get_record_by_id(client, ZHENCHENG_APP_TOKEN,
                                              ZHENCHENG_TABLE_ID, record_id)
                    if rec2:
                        fields = rec2.get('fields', {})
                except Exception:
                    pass
                profit = FeishuClient.get_number(fields.get(profit_field)) if profit_field else None
                rate   = FeishuClient.get_number(fields.get(rate_field)) if rate_field else None
                return profit, rate, True
        time.sleep(0.5)
    # 超时: 兜底读一次现有值 (可能公式还没刷新)
    if last_rec:
        fields = last_rec.get('fields', {})
        profit = FeishuClient.get_number(fields.get(profit_field)) if profit_field else None
        rate   = FeishuClient.get_number(fields.get(rate_field)) if rate_field else None
        return profit, rate, False
    return None, None, False


def sync_zhencheng_costs(client, items, dry_run=False):
    """把 items 里每件的 镶嵌成本 写到真诚多维表对应记录.

    Args:
        client  : FeishuClient 实例
        items   : natural.py 输出的 items, 每条至少含 {款号, 证书号, 镶嵌成本}
        dry_run : True = 只查不写

    Returns:
        dict: matched/updated/not_found/errors/details + 命中的三个字段名
    """
    result = {
        'matched': 0, 'updated': 0,
        'not_found': [], 'errors': [],
        'cert_field': None, 'name_field': None, 'cost_field': None,
        'profit_field': None, 'rate_field': None,   # v24.1
        'bare_cost_field': None, 'side_cost_field': None,   # v27
        'details': [], 'dry_run': dry_run,
    }

    # 黛宝模板同时含天然/培育，模板名称不决定业务表。
    # 布心带 F 订单号的单子（2026-11 下旬起）也和别的工厂一样记在销售表，按下单单号在三张表里找唯一一条。
    daibao_items = [it for it in items if it.get('_工厂') == '黛宝' or _buxin_order_number(it)]
    if daibao_items:
        routed = _sync_daibao_sales(client, daibao_items, dry_run)
        other_items = [it for it in items if not (it.get('_工厂') == '黛宝' or _buxin_order_number(it))]
        if other_items:
            other = sync_zhencheng_costs(client, other_items, dry_run=dry_run)
            for key in ('matched', 'updated'): routed[key] += other[key]
            for key in ('details', 'errors', 'not_found'): routed[key].extend(other[key])
        return routed

    # ---- 探测字段 ----
    fields_meta = client.list_fields(ZHENCHENG_APP_TOKEN, ZHENCHENG_TABLE_ID)
    if not fields_meta:
        raise RuntimeError("真诚多维表 list_fields 返回空, 检查 app_token/table_id/权限")

    # cert / name 用于查询 (匹配), 可以是公式字段 (公式返回值也能作为 filter 依据)
    cert_field = _pick_field(fields_meta, CERT_FIELD_CANDIDATES)
    name_field = _pick_field(fields_meta, NAME_FIELD_CANDIDATES)
    order_field = _pick_field(fields_meta, ORDER_FIELD_CANDIDATES)
    # cost 是写入类, 必须非只读
    cost_field = _pick_field(fields_meta, COST_FIELD_CANDIDATES, exclude_readonly=True)

    all_names = [f.get('field_name', '') for f in fields_meta]

    if not cost_field:
        raise RuntimeError(
            f"没找到镶嵌成本字段. 候选: {COST_FIELD_CANDIDATES}\n"
            f"表实际字段: {all_names}\n"
            f"→ 请把真实字段名加进 zhencheng_bitable.COST_FIELD_CANDIDATES"
        )
    if not (cert_field or name_field or order_field):
        raise RuntimeError(
            f"没找到匹配字段 (证书 or 款号).\n"
            f"证书候选: {CERT_FIELD_CANDIDATES}\n"
            f"款号候选: {NAME_FIELD_CANDIDATES}\n"
            f"表实际字段: {all_names}\n"
            f"→ 请加进 CERT_FIELD_CANDIDATES 或 NAME_FIELD_CANDIDATES"
        )

    # v24.1: 回读用 (公式字段, 找不到不算错)
    profit_field = _pick_field(fields_meta, PROFIT_FIELD_CANDIDATES)
    rate_field   = _pick_field(fields_meta, RATE_FIELD_CANDIDATES)
    # v27: 反向补空用 (写入类, 排除公式/Lookup)
    bare_cost_field = _pick_field(fields_meta, BARE_COST_CANDIDATES, exclude_readonly=True)
    side_cost_field = _pick_field(fields_meta, SIDE_COST_CANDIDATES, exclude_readonly=True)

    result['cert_field'] = cert_field
    result['name_field'] = name_field
    result['order_field'] = order_field
    result['cost_field'] = cost_field
    result['profit_field'] = profit_field
    result['rate_field']   = rate_field
    result['bare_cost_field'] = bare_cost_field
    result['side_cost_field'] = side_cost_field

    # 布心先检查全批匹配；多件命中同一记录时整组留待核对。
    from buxin_sync import prepare_matches, prepare_ledger, MARKER_FIELD
    buxin_matches = prepare_matches(client, items, fields_meta,
                                   ZHENCHENG_APP_TOKEN, ZHENCHENG_TABLE_ID)
    # ---- 逐条同步 ----
    for it in items:
        cost = it.get('镶嵌成本')
        # v25: 字段名兼容两套 —— 天然钻(natural.py) '证书号/款号', 培育钻(factories.py) '证书编号/下单编号'
        cert = str(it.get('证书号') or it.get('证书编号') or '').strip()
        # 客户名优先用 GIA/飞书查到的 (培育钻已经预填过 飞书客户名), 兜底用款号/下单编号
        gia_cust = str(it.get('飞书客户名') or '').strip()
        kh = str(it.get('款号') or it.get('下单编号') or it.get('单号') or '').strip()
        no  = it.get('no')

        if not cost:
            result['details'].append({'no': no, 'cert': cert, 'name': gia_cust or kh,
                                       'status': 'skip', 'reason': '成本为空'})
            continue
        if not (cert or gia_cust or kh):
            result['details'].append({'no': no, 'cert': cert, 'name': '',
                                       'status': 'skip', 'reason': '证书 & 客户名 & 款号都空'})
            continue
        # v29.1: 占位符件 (款号='真诚'/[待填]/占位符 且 无证书 无 GIA 客户名) → skip 不报警
        PLACEHOLDER = ('真诚', '[待填]', '待填', '占位', 'X', 'x', '-', '—')
        if not cert and not gia_cust and kh in PLACEHOLDER:
            result['details'].append({'no': no, 'cert': cert, 'name': kh,
                                       'status': 'skip', 'reason': f'占位符件({kh}) - 无证书 无 GIA 客户名'})
            continue

        rec = None
        matched_by = None
        is_buxin = it.get('_工厂') == '布心'
        if is_buxin:
            rec, matched_by, problem = buxin_matches[id(it)]
            if problem:
                result['errors'].append(f'#{no} {kh}: {problem}')
                result['details'].append({'no': no, 'name': kh, 'status': 'error', 'reason': problem})
                continue
        is_mengge = it.get('_工厂') == '猛哥'
        daibao_order = (_daibao_order_number(kh)
                         if it.get('_工厂') == '黛宝' else None)
        explicit_order = bool(daibao_order) or (is_mengge and _looks_like_order(kh))
        order_variants = ([daibao_order] if daibao_order else
                          _mengge_order_variants(kh) if is_mengge else [])
        if order_variants and order_field:
            try:
                rec, matched_by = _find_unique_order(
                    client, order_field, order_variants)
            except Exception as e:
                result['errors'].append(f'#{no} {kh}: {e}')
                result['details'].append({'no': no, 'cert': cert, 'name': kh,
                                           'status': 'error', 'reason': str(e)})
                continue

        # 1. 证书号 (猛哥先查下单单号，其他工厂保持证书优先)
        if not is_buxin and not rec and cert_field and cert:
            for cv in _cert_variants(cert):
                try:
                    r = client.find_by_field(ZHENCHENG_APP_TOKEN, ZHENCHENG_TABLE_ID,
                                              cert_field, cv)
                except Exception as e:
                    result['errors'].append(f"#{no} 证书查询 '{cv}' 失败: {e}")
                    continue
                if r:
                    rec, matched_by = r, f'{cert_field}={cv}'
                    break

        # 2. GIA 客户名 (从飞书 GIA 表锁定到的真实客户名)
        # v26.1: 复合名 "销售-客户" 场景 → 用 variants 拆 - 每段都试
        if not is_buxin and not rec and not explicit_order and name_field and gia_cust:
            for nv in _name_variants(gia_cust):
                try:
                    r = client.find_by_field(ZHENCHENG_APP_TOKEN, ZHENCHENG_TABLE_ID,
                                              name_field, nv)
                except Exception as e:
                    result['errors'].append(f"#{no} GIA客户名 '{nv}' 查询失败: {e}")
                    continue
                if r:
                    rec, matched_by = r, f'{name_field}(GIA)={nv}'
                    break

        # 3. 兜底: 工厂单款号 (猛哥 B 列本身就是客户名; 布心 B 列也可能是"销售-客户")
        if not is_buxin and not rec and not explicit_order and name_field and kh and kh != gia_cust:
            for nv in _name_variants(kh):
                try:
                    r = client.find_by_field(ZHENCHENG_APP_TOKEN, ZHENCHENG_TABLE_ID,
                                              name_field, nv)
                except Exception as e:
                    result['errors'].append(f"#{no} 款号 '{nv}' 查询失败: {e}")
                    continue
                if r:
                    rec, matched_by = r, f'{name_field}(款号)={nv}'
                    break

        display_name = gia_cust or kh
        if not rec:
            desc = f"cert={cert or '空'} GIA客户={gia_cust or '空'} 款号={kh or '空'}"
            result['not_found'].append(desc)
            result['details'].append({'no': no, 'cert': cert, 'name': display_name,
                                       'status': 'not_found',
                                       'reason': (f'下单单号={kh} 未匹配（含允许的前缀候选），证书也未命中'
                                                  if explicit_order else
                                                  f'GIA客户名={gia_cust or "无"} 款号={kh or "无"} 都没查到')})
            continue

        result['matched'] += 1
        rec_id = rec.get('record_id')

        ledger_payload = None
        if is_buxin:
            try:
                ledger_payload, duplicate = prepare_ledger(it, rec, fields_meta, cost_field)
                if duplicate:
                    result['details'].append({'no': no, 'name': display_name,
                                              'status': 'skip', 'reason': '已同步，跳过重复出货'})
                    continue
            except Exception as e:
                result['errors'].append(f'#{no} {kh}: {e}')
                result['details'].append({'no': no, 'name': display_name,
                                          'status': 'error', 'reason': str(e)})
                continue

        if dry_run:
            result['details'].append({'no': no, 'cert': cert, 'name': display_name,
                                       'status': 'would_update',
                                       'matched_by': matched_by,
                                       'record_id': rec_id, 'cost': cost})
            continue

        try:
            # v27: 反向补空 — 聚水潭有值 + 飞书该字段空 → 补写 (证书号/裸钻/配石)
            # 先取匹配到的 rec 里现有 fields, 判断哪些空
            existing = rec.get('fields', {}) or {}
            payload = {cost_field: cost}   # 镶嵌成本永远覆盖
            if ledger_payload is not None:
                payload[MARKER_FIELD] = ledger_payload
            filled_extras = []

            # 证书号: it['证书号'] → 用 _norm_code 归一化 (跟聚水潭商品编码同格式)
            # 布心证书栏可能写「中号镭射」或两张证书，不是一张正经证书就不往飞书补
            if cert_field and cert and not (is_buxin and not _SINGLE_CERT.match(cert)):
                cur_cert = FeishuClient.get_text(existing.get(cert_field))
                if not cur_cert or not str(cur_cert).strip():
                    payload[cert_field] = _norm_code(cert) or cert
                    filled_extras.append(f'证书={payload[cert_field]}')

            # 裸钻成本 (聚水潭 成本1) = gia['cost1']
            gia_info = {} if is_buxin else (it.get('_gia') or {})
            bare = gia_info.get('cost1')
            if not bare_cost_field:
                if isinstance(bare, (int, float)) and bare > 0:
                    filled_extras.append(f'裸钻(无字段,聚水潭={round(bare,2)})')
            elif isinstance(bare, (int, float)) and bare > 0:
                cur_bare = FeishuClient.get_number(existing.get(bare_cost_field))
                if cur_bare is None or abs(cur_bare) < 0.01:
                    payload[bare_cost_field] = round(bare, 2)
                    filled_extras.append(f'裸钻={payload[bare_cost_field]}')
                else:
                    filled_extras.append(f'裸钻跳过(飞书已有={cur_bare})')

            # 配石成本 (聚水潭 成本2) = gia['cost2']
            side = gia_info.get('cost2')
            if not side_cost_field:
                if isinstance(side, (int, float)) and side > 0:
                    filled_extras.append(f'配石(无字段,聚水潭={round(side,2)})')
            elif isinstance(side, (int, float)) and side > 0:
                cur_side = FeishuClient.get_number(existing.get(side_cost_field))
                if cur_side is None or abs(cur_side) < 0.01:
                    payload[side_cost_field] = round(side, 2)
                    filled_extras.append(f'配石={payload[side_cost_field]}')
                else:
                    filled_extras.append(f'配石跳过(飞书已有={cur_side})')

            response = client.update_record(ZHENCHENG_APP_TOKEN, ZHENCHENG_TABLE_ID,
                                            rec_id, payload)
            if not isinstance(response, dict) or response.get('code') != 0:
                raise RuntimeError(f'飞书未确认写入成功: {response}')
            result['updated'] += 1

            # v24.1: 轮询等公式刷新, 回读利润/利润率写回 item
            profit, rate, refreshed = _wait_formula_refresh(
                client, rec_id, cost_field, cost, profit_field, rate_field)
            it['飞书利润']   = profit
            it['飞书利润率'] = rate
            note = ' [⚠️公式刷新慢]' if not refreshed else ''

            # 阈值警示
            warn = ''
            if rate is not None:
                if rate < PROFIT_RATE_LOW:
                    warn = f' 🔴利润率低({rate*100:.1f}%)'
                elif rate > PROFIT_RATE_HIGH:
                    warn = f' 🟡利润率异常高({rate*100:.1f}%)'

            extras_str = (' 补:' + '/'.join(filled_extras)) if filled_extras else ''
            result['details'].append({'no': no, 'cert': cert, 'name': display_name,
                                       'status': 'updated',
                                       'matched_by': matched_by, 'cost': cost,
                                       'profit': profit, 'rate': rate,
                                       'note': note + warn + extras_str})
        except Exception as e:
            result['errors'].append(f"#{no} 写入失败: {e}")
            result['details'].append({'no': no, 'cert': cert, 'name': display_name,
                                       'status': 'error', 'reason': str(e)})

    return result


# ============ v24.4 网页诊断: 拉字段 + 前 3 条样本 ============
def probe_zhencheng_table(client, sample_size=3):
    """返回 dict: fields=[{name,type,ui_type}], samples=[{fields: {...}}]
    UI 可以调用这个然后展示, 帮用户看清楚字段名和类型.
    """
    import requests
    fields = client.list_fields(ZHENCHENG_APP_TOKEN, ZHENCHENG_TABLE_ID)
    field_summary = [
        {'name': f.get('field_name'), 'type': f.get('type'),
         'ui_type': f.get('ui_type')}
        for f in fields
    ]
    # 拉 sample_size 条最近记录看数据形状
    url = (f'https://open.feishu.cn/open-apis/bitable/v1/apps/{ZHENCHENG_APP_TOKEN}'
           f'/tables/{ZHENCHENG_TABLE_ID}/records?page_size={sample_size}')
    r = requests.get(url, headers=client._headers(), timeout=10)
    data = r.json()
    samples = data.get('data', {}).get('items', []) if data.get('code') == 0 else []
    return {'fields': field_summary, 'samples': samples,
            'list_code': data.get('code'), 'list_msg': data.get('msg')}




# 黛宝的准确单号/证书可能位于三张销售表，先查完再决定唯一写入位置。
_DAIBAO_SALES_TABLES = (
    *((title, APP_TOKEN, table_id) for table_id, title in SALES_TABLES.items()),
    ('真诚多维表', ZHENCHENG_APP_TOKEN, ZHENCHENG_TABLE_ID),
)


def _daibao_cert_variants(cert):
    raw = str(cert or '').strip()
    if not raw:
        return []
    # zc 是部门标签，主体和尾号保持不变；不把 -2 等尾号改成 -1。
    base = re.sub(r'\s*zc$', '', raw, flags=re.I).strip()
    roots = _cert_variants(base)
    return list(dict.fromkeys([raw] + roots + [v + suffix for v in roots
                                             for suffix in (' zc', 'zc', ' ZC', 'ZC')]))


def _daibao_find_exact(client, app, table, field, values):
    import requests
    found = {}
    for value in values:
        response = requests.post(
            f'https://open.feishu.cn/open-apis/bitable/v1/apps/{app}/tables/{table}/records/search',
            headers=client._headers(),
            json={'filter': {'conjunction': 'and', 'conditions': [
                {'field_name': field, 'operator': 'is', 'value': [value]}]}}, timeout=15)
        data = response.json()
        if data.get('code') != 0:
            raise RuntimeError(f'查询 {field} 失败：{data.get("code")} {data.get("msg")}')
        record = unique_sales_hit(data, field)
        if record:
            found[record['record_id']] = record
    return found


def _sync_daibao_sales(client, items, dry_run=False):
    result = dict(matched=0, updated=0, not_found=[], errors=[], details=[], dry_run=dry_run,
                  cert_field=None, name_field=None, order_field=None, cost_field='镶嵌成本',
                  profit_field=None, rate_field=None, bare_cost_field=None, side_cost_field=None)
    tables = []
    try:
        for title, app, table in _DAIBAO_SALES_TABLES:
            meta = client.list_fields(app, table)
            if not meta: raise RuntimeError(f'{title} 无法读取字段，暂不写入')
            tables.append((title, app, table, meta))
    except Exception as exc:
        result['errors'].append(str(exc))
        return result
    pending = []
    for item in items:
        no = item.get('no')
        buxin_order = _buxin_order_number(item)
        order = buxin_order or _daibao_order_number(item.get('款号') or item.get('下单编号') or item.get('单号'))
        # 布心有 F 订单号就只按下单单号匹配（用户 2026-12-02 定），不再拿证书去三张表各查十来种写法（太慢）
        certs = [] if buxin_order else _daibao_cert_variants(item.get('证书号') or item.get('证书编号'))
        label = (f"{order} {item.get('款号') or ''}".strip() if buxin_order else
                 order or str(item.get('款号') or ''))
        detail = dict(no=no, name=label, cert=item.get('证书号') or '', status='error')
        try:
            if item.get('镶嵌成本') is None: raise ValueError('缺少镶嵌成本')
            if not order and not certs: raise ValueError('没有准确单号或证书，暂不按客户姓名猜测')
            matches = []
            for title, app, table, meta in tables:
                of = _pick_field(meta, ['下单单号', '下单编号', '订单编号'])
                cf = _pick_field(meta, CERT_FIELD_CANDIDATES)
                if (order and not of) or (certs and not cf):
                    raise ValueError(f'{title} 缺少查重字段，暂不写入')
                by_order = _daibao_find_exact(client, app, table, of, [order]) if of and order else {}
                by_cert = _daibao_find_exact(client, app, table, cf, certs) if cf and certs else {}
                combined = dict(by_order, **by_cert)
                if len(combined) > 1: raise ValueError(f'{title} 单号和证书对应不同记录，暂不写入')
                for rid, rec in combined.items():
                    existing_cert = FeishuClient.get_text((rec.get('fields') or {}).get(cf)) if cf else ''
                    if rid in by_order and existing_cert and certs and not set(_daibao_cert_variants(existing_cert)).intersection(certs):
                        raise ValueError(f'{title} 单号命中但证书不一致，暂不写入')
                    cost_field = _pick_field(meta, COST_FIELD_CANDIDATES, exclude_readonly=True)
                    if not cost_field: raise ValueError(f'{title} 没有可写的镶嵌成本字段')
                    if buxin_order:
                        current = FeishuClient.get_number((rec.get('fields') or {}).get(cost_field))
                        if current not in (None, 0):
                            raise ValueError(f'{title} 这单已有镶嵌成本 {current:g}，没有覆盖，请人工核对')
                    via = f'{title}：' + ('下单单号=' + order if rid in by_order else '证书=' + str(item.get('证书号') or ''))
                    matches.append((app, table, rid, cost_field, meta, via))
            if len(matches) > 1: raise ValueError('多张销售表同时命中，请核对归属，暂不写入')
            if not matches:
                detail.update(status='not_found', reason='三张销售表均未找到准确单号或证书（已兼容 zc 标签、LG 前缀）')
                result['not_found'].append(label)
                result['details'].append(detail)
                continue
            pending.append((item, detail, matches[0]))
        except Exception as exc:
            detail['reason'] = str(exc)
            result['errors'].append(f'#{no} {label}: {exc}')
            result['details'].append(detail)
    from collections import Counter
    counts = Counter(tuple(match[:3]) for _, _, match in pending)
    for item, detail, match in pending:
        app, table, rid, cost_field, meta, via = match
        if counts[(app, table, rid)] > 1:
            detail['reason'] = '本次多件命中同一记录，请核对后再写入'
            result['errors'].append(f"#{item.get('no')}: {detail['reason']}")
            result['details'].append(detail)
            continue
        result['matched'] += 1
        cost = item['镶嵌成本']
        detail.update(matched_by=via, table_id=table, record_id=rid, cost=cost)
        if dry_run:
            detail['status'] = 'would_update'
        else:
            try:
                response = client.update_record(app, table, rid, {cost_field: cost})
                if not isinstance(response, dict) or response.get('code') != 0:
                    raise RuntimeError('飞书未确认写入成功')
                result['updated'] += 1
                detail['status'] = 'updated'
                # 写入成功与利润回读分开；回读失败不误报成本写入失败。
                try:
                    refreshed = _get_record_by_id(client, app, table, rid) or {}
                    if refreshed.get('record_id') != rid:
                        raise ValueError('未读回指定销售记录')
                    fields = refreshed.get('fields') or {}
                    for key, candidates, item_key in [('profit', PROFIT_FIELD_CANDIDATES, '飞书利润'),
                                                       ('rate', RATE_FIELD_CANDIDATES, '飞书利润率')]:
                        field = _pick_field(meta, candidates)
                        value = FeishuClient.get_number(fields.get(field)) if field else None
                        detail[key] = value
                        item[item_key] = value
                except Exception:
                    detail['note'] = '成本已写入，利润待刷新'
            except Exception as exc:
                detail.update(status='error', reason=str(exc))
                result['errors'].append(f"#{item.get('no')}: {exc}")
        result['details'].append(detail)
    return result


# ============ CLI 探测 (调试用: 打印字段结构) ============
if __name__ == '__main__':
    import sys, json
    app_id, app_secret = load_credentials()
    client = FeishuClient(app_id, app_secret)
    fields = client.list_fields(ZHENCHENG_APP_TOKEN, ZHENCHENG_TABLE_ID)
    print(f"真诚多维表共 {len(fields)} 个字段:")
    for f in fields:
        print(f"  {f.get('field_name'):20s}  type={f.get('type')}  ui={f.get('ui_type')}")
    if '--json' in sys.argv:
        print(json.dumps(fields, ensure_ascii=False, indent=2))
