"""飞书 API 客户端 — 网站版
凭证来源 (优先级):
1. Streamlit Cloud Secrets (生产环境, 推荐)
2. 环境变量 FEISHU_APP_ID / FEISHU_APP_SECRET
3. 本地 feishu_secret.docx (开发机)

⚠️ 安全提醒
- 永远不要把 APP_ID / APP_SECRET 写在代码里 / push 到 GitHub
- Streamlit Cloud 后台 Secrets 是加密存的, 仓库 public 也安全
- 你的 Streamlit 账号必须开两步验证
"""
import os
import time
import requests


# 飞书 Base 表定位 (这两个 ID 不算敏感, 单独看没用)
APP_TOKEN = 'LvnrbfG64areQPsccHYcXmf7njd'   # 珠宝销售副本
TABLE_ID = 'tbl2GcSHhDqgQzv7'               # 2026 及以前
SALES_TABLES = {
    'tblfappbvSg9Kqv6': '收支表2027',
    TABLE_ID: '收支表2026',
}


def unique_sales_hit(data, field):
    """只有完整、唯一的查询结果可以决定写入位置。"""
    page = data.get('data')
    if (isinstance(page, dict) and page.get('total') == 0
            and page.get('has_more') is False and page.get('items') is None):
        return None
    if not isinstance(page, dict) or not isinstance(page.get('items'), list):
        raise ValueError(f'{field} 查询结果不完整，暂不写入')
    items = page['items']
    if page.get('has_more') or len(items) > 1 or page.get('total', len(items)) > 1:
        raise ValueError(f'{field} 命中多条，请核对，暂不写入')
    if page.get('total', len(items)) != len(items):
        raise ValueError(f'{field} 查询数量不符，暂不写入')
    if not items:
        return None
    record = items[0]
    if (not isinstance(record, dict) or not isinstance(record.get('record_id'), str)
            or not record['record_id'].strip() or not isinstance(record.get('fields'), dict)):
        raise ValueError(f'{field} 返回的记录不完整，暂不写入')
    return record


def load_credentials():
    """按优先级读凭证, 找不到时抛清晰的错误"""
    # 1. Streamlit Cloud Secrets
    try:
        import streamlit as st
        if hasattr(st, 'secrets'):
            try:
                app_id = st.secrets.get('FEISHU_APP_ID') or st.secrets.get('APP_ID')
                app_secret = st.secrets.get('FEISHU_APP_SECRET') or st.secrets.get('APP_SECRET')
                if app_id and app_secret:
                    return str(app_id), str(app_secret)
            except (FileNotFoundError, KeyError):
                pass
    except ImportError:
        pass

    # 2. 环境变量
    if os.environ.get('FEISHU_APP_ID') and os.environ.get('FEISHU_APP_SECRET'):
        return os.environ['FEISHU_APP_ID'], os.environ['FEISHU_APP_SECRET']

    # 3. 本地 docx 兜底
    secret_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                               'feishu_secret.docx')
    if os.path.exists(secret_path):
        from docx import Document
        doc = Document(secret_path)
        app_id = app_secret = ''
        for p in doc.paragraphs:
            t = p.text.strip()
            if t.startswith('APP_ID='):
                app_id = t.split('=', 1)[1].strip()
            elif t.startswith('APP_SECRET='):
                app_secret = t.split('=', 1)[1].strip()
        if app_id and app_secret:
            return app_id, app_secret

    raise RuntimeError(
        "飞书凭证未配置。\n"
        "1) Streamlit Cloud: 在 App 的 Settings → Secrets 里加 "
        "FEISHU_APP_ID='cli_xxx' / FEISHU_APP_SECRET='xxx'\n"
        "2) 本地开发: 设置环境变量 FEISHU_APP_ID / FEISHU_APP_SECRET, "
        "或者在脚本同目录放 feishu_secret.docx"
    )


class QueryTransportError(RuntimeError):
    """查询未获得有效响应，不应当作订单不存在。"""


class FeishuClient:
    def __init__(self, app_id, app_secret):
        self.app_id = app_id
        self.app_secret = app_secret
        self._token = None
        self._token_expire = 0

    def _get_token(self):
        if self._token and time.time() < self._token_expire:
            return self._token
        r = requests.post(
            'https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal',
            json={'app_id': self.app_id, 'app_secret': self.app_secret},
            timeout=10,
        )
        data = r.json()
        if data.get('code') != 0:
            raise RuntimeError(f"飞书 token 获取失败: {data}")
        self._token = data['tenant_access_token']
        self._token_expire = time.time() + data['expire'] - 60
        return self._token

    def _headers(self):
        return {'Authorization': f'Bearer {self._get_token()}',
                'Content-Type': 'application/json'}

    def _read_json(self, send, label):
        """仅用于只读查询。最多尝试3次；业务写入不经过这里。"""
        reason = ""
        for attempt in range(3):
            retryable = True
            try:
                response = send()
                status = response.status_code
                if not 200 <= status < 300:
                    reason = f"HTTP {status}"
                    retryable = status in (408, 429) or status >= 500
                else:
                    try:
                        data = response.json()
                    except ValueError:
                        data = None
                    if isinstance(data, dict):
                        return data
                    content_type = response.headers.get("Content-Type", "未知类型")
                    reason = f"HTTP {status}，返回内容不是有效JSON（{content_type}）"
            except requests.exceptions.RequestException as exc:
                reason = type(exc).__name__
            if not retryable or attempt == 2:
                raise QueryTransportError(f"{label}失败：{reason}；已尝试{attempt+1}次")
            time.sleep(0.5 * (attempt+1))

    # ============ 通用工具 ============
    @staticmethod
    def get_text(v):
        """从飞书字段值里提取纯文本"""
        if v is None:
            return None
        if isinstance(v, list) and v:
            first = v[0]
            if isinstance(first, dict):
                return first.get('text', '') or first.get('name', '') or ''
            return str(first)
        if isinstance(v, dict):
            return v.get('text', '') or v.get('name', '') or str(v)
        return str(v)

    @staticmethod
    def get_number(v):
        """从飞书字段值里提取数字, 失败返回 None
        v14.4: 支持嵌套 list / dict (公式字段返回 [{type:'number', text:'1393', value:1393}])
        """
        if v is None or isinstance(v, bool):
            return None
        if isinstance(v, (int, float)):
            return v
        if isinstance(v, str):
            try:
                return float(v.replace(',', '').replace('¥', '').strip())
            except ValueError:
                return None
        if isinstance(v, list) and v:
            return FeishuClient.get_number(v[0])
        if isinstance(v, dict):
            # 飞书公式字段常见结构: {value: [...], type: 'Formula'}
            #                   或 {value: 1393, type: 'Number'}
            #                   或 {text: '1393', value: 1393}
            for key in ('value', 'number', 'text', 'name'):
                if key in v:
                    n = FeishuClient.get_number(v[key])
                    if n is not None:
                        return n
        return None

    # ============ 元数据 ============
    def list_fields(self, app_token, table_id):
        """列出表的所有字段. 返回 [{field_name, type, ...}, ...]
        v24.6: 加 code!=0 raise, 避免权限/错 token 被静默当"表空".
        """
        url = (f'https://open.feishu.cn/open-apis/bitable/v1/apps/{app_token}'
               f'/tables/{table_id}/fields?page_size=100')
        headers = self._headers()
        data = self._read_json(lambda: requests.get(url, headers=headers, timeout=10), "读取飞书字段")
        code = data.get('code')
        if code != 0:
            raise RuntimeError(
                f"list_fields 失败 app_token={app_token[:10]}... "
                f"table_id={table_id[:10]}... code={code} msg={data.get('msg')!r}\n"
                f"→ 常见原因: (1) 飞书 app 未被授权访问这张 base "
                f"(去多维表右上「...」→「设置」→「协作与分享」→ 添加机器人); "
                f"(2) app_token 或 table_id 错; (3) 权限范围没勾 bitable:app"
            )
        return data.get('data', {}).get('items', []) or []

    # ============ 查询 ============
    def find_by_field(self, app_token, table_id, field_name, value):
        """v24.4: 加 code check + 出错抛异常 (避免 code!=0 被静默当成 not_found).
        另: 飞书 records/search 支持 operator=is (文本/单选/数字), 但只对
        文本/单选返回真值; 关联字段需要 record_id.
        """
        url = (f'https://open.feishu.cn/open-apis/bitable/v1/apps/{app_token}'
               f'/tables/{table_id}/records/search')
        body = {
            "filter": {
                "conjunction": "and",
                "conditions": [{
                    "field_name": field_name,
                    "operator": "is",
                    "value": [str(value)],   # 强制字符串
                }],
            }
        }
        headers = self._headers()
        data = self._read_json(lambda: requests.post(url, headers=headers, json=body, timeout=10), "查询飞书订单")
        code = data.get('code')
        if code != 0:
            raise RuntimeError(
                f"飞书 records/search 失败 field={field_name!r} value={value!r} "
                f"code={code} msg={data.get('msg')!r}"
            )
        if app_token == APP_TOKEN and table_id in SALES_TABLES:
            return unique_sales_hit(data, field_name)
        items = data.get('data', {}).get('items', []) or []
        return items[0] if items else None

    def find_by_order_number(self, app_token, table_id, order_number):
        return self.find_by_field(app_token, table_id, '下单单号', order_number)

    def find_by_cert(self, app_token, table_id, cert):
        # 两张收支表均只有证书编码。查询失败不能当作无命中。
        if app_token == APP_TOKEN and table_id in SALES_TABLES:
            return self.find_by_field(app_token, table_id, '证书编码', cert)
        # 其他文档保留原有候选字段。
        for fname in ('证书编码', '证书编号'):
            try:
                rec = self.find_by_field(app_token, table_id, fname, cert)
                if rec:
                    return rec
            except QueryTransportError:
                raise
            except Exception:
                continue
        return None

    def find_sales_record(self, order_number, cert=None):
        """优先单号，证书兜底。两种键都有时也要排除指向其他记录的情况。"""
        hits = {}
        for value, search in ((order_number, self.find_by_order_number),
                              (cert, self.find_by_cert)):
            key = str(value or '').strip()
            if not key:
                continue
            for table_id, title in SALES_TABLES.items():
                try:
                    rec = search(APP_TOKEN, table_id, key)
                except Exception as exc:
                    raise RuntimeError(f'{title}：{exc}') from exc
                if rec:
                    hits.setdefault((table_id, rec['record_id']), rec)
            if len(hits) > 1:
                names = '、'.join(dict.fromkeys(SALES_TABLES[t] for t, _ in hits))
                raise ValueError(f'{names} 单号或证书命中多条，请核对，暂不写入')
        if not hits:
            return None
        (table_id, _), rec = next(iter(hits.items()))
        return dict(rec, table_id=table_id)

    def get_sales_record(self, table_id, record_id):
        if table_id not in SALES_TABLES or not record_id:
            raise ValueError('收支表或记录编号无效')
        url = (f'https://open.feishu.cn/open-apis/bitable/v1/apps/{APP_TOKEN}'
               f'/tables/{table_id}/records/{record_id}')
        headers = self._headers()
        data = self._read_json(lambda: requests.get(url, headers=headers, timeout=10),
                               '读回收支表记录')
        rec = (data.get('data') or {}).get('record') or {}
        if (data.get('code') != 0 or rec.get('record_id') != record_id
                or not isinstance(rec.get('fields'), dict)):
            raise RuntimeError('未读回指定收支表记录')
        return rec

    # ============ 写入 ============
    def update_record(self, app_token, table_id, record_id, fields):
        url = (f'https://open.feishu.cn/open-apis/bitable/v1/apps/{app_token}'
               f'/tables/{table_id}/records/{record_id}')
        r = requests.put(url, headers=self._headers(),
                         json={"fields": fields}, timeout=10)
        return r.json()
