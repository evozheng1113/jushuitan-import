"""把工厂单完成文件发到飞书群（机器人就是网站的飞书应用「工厂出货镶嵌成本自动化」，用户 2026-11-17 定）。

- 用网站同一个飞书应用发，应用要开机器人能力和发消息、上传文件权限，机器人要先拉进群。
- 只发到群「工厂单汇总 查询」（用户 2026-11-17 建），比较群名时忽略空格；
  secrets 里填 FEISHU_GROUP_NAME 可以换群。机器人被拉进别的群也不会发过去。
- 只发文件，不写飞书表格；发送失败只提示，不影响成本、完成单和流水。
"""
import hashlib
import io
import json
import os
import zipfile

import requests

BASE = "https://open.feishu.cn/open-apis"
MAX_BYTES = 30 * 1024 * 1024  # 飞书文件消息上限
MAX_PAGES = 50  # 查群最多翻 50 页（5000 个群），防止飞书分页出错时一直翻


class GroupError(RuntimeError):
    pass


def _checked(response):
    try:
        payload = response.json()
    except ValueError:
        raise GroupError(f"飞书返回异常（HTTP {getattr(response, 'status_code', '?')}）")
    if payload.get("code") != 0:
        raise GroupError(f"{payload.get('code')} {payload.get('msg', '')}".strip())
    return payload.get("data") or {}


def _secret(key):
    value = os.environ.get(key)
    try:
        import streamlit as st
        value = st.secrets.get(key) or value
    except Exception:
        pass
    return str(value).strip() if value else None


def bot_credentials():
    """机器人如果是另建的飞书应用，在网站后台填 FEISHU_BOT_APP_ID / FEISHU_BOT_APP_SECRET；没填就用网站的应用。"""
    app_id, secret = _secret("FEISHU_BOT_APP_ID"), _secret("FEISHU_BOT_APP_SECRET")
    return (app_id, secret) if app_id and secret else None


DEFAULT_GROUP = "工厂单汇总 查询"


def _group_name():
    return _secret("FEISHU_GROUP_NAME") or DEFAULT_GROUP


def _plain(name):
    return "".join(str(name or "").split())


def content_key(data):
    """完成单每次重新生成，压缩包里记的时间都不同，但表格内容一样；按里面各部分的内容算，认出是同一份。"""
    digest = hashlib.sha256()
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for name in sorted(z.namelist()):
                digest.update(name.encode() + b"\0" + z.read(name) + b"\0")
    except (zipfile.BadZipFile, OSError, ValueError):
        digest = hashlib.sha256(data)
    return digest.hexdigest()


def find_chat(headers, name=None):
    """返回 (chat_id, 群名)。只在机器人所在的群里找。"""
    # 群列表没读全就不发：只看到一部分群时，可能找不到目标群，或把同名群当成唯一的（Codex 2026-11-27 审查）
    chats, token, used = [], None, set()
    for _ in range(MAX_PAGES):
        params = {"page_size": 100}
        if token:
            params["page_token"] = token
        data = _checked(requests.get(f"{BASE}/im/v1/chats", headers=headers, params=params, timeout=20))
        chats += [(c.get("chat_id"), c.get("name") or "") for c in data.get("items") or []]
        if not data.get("has_more"):
            break
        token = data.get("page_token")
        if not token or token in used:
            raise GroupError("飞书群列表分页异常，没读全，这次不发")
        used.add(token)
    else:
        raise GroupError("机器人所在的群太多，群列表没读全，这次不发")
    if name:
        hits = [c for c in chats if _plain(c[1]) == _plain(name)]
        if len(hits) != 1:
            raise GroupError(f"机器人{'还没被拉进' if not hits else '在多个叫'}「{name}」{'群' if not hits else '的群里'}")
        return hits[0]
    if not chats:
        raise GroupError("机器人还没被拉进任何群")
    if len(chats) > 1:
        raise GroupError("机器人在多个群里，请在网站后台设置 FEISHU_GROUP_NAME 指定发到哪个群")
    return chats[0]


def send_file(headers, data, filename, chat=None):
    """上传文件并发到群，返回群名。headers 只需带 Authorization。"""
    if len(data) > MAX_BYTES:
        raise GroupError("文件超过 30MB，飞书不让发")
    auth = {"Authorization": headers["Authorization"]}
    chat_id, chat_name = chat or find_chat(auth, _group_name())
    up = _checked(requests.post(f"{BASE}/im/v1/files", headers=auth, timeout=60,
                                data={"file_type": "xls", "file_name": filename},
                                files={"file": (filename, data)}))
    if not up.get("file_key"):
        raise GroupError("上传文件没有拿到 file_key")
    # 同一个群、同名且表格内容相同的完成单用同一个 uuid：飞书 1 小时内同 uuid 只发一条。
    # 发送超时（飞书可能已经收到）时重试一次不会重复；1 小时内重新生成同一份单子再发，也不会重复。
    # 文件名或表格内容变了（比如改了金价重跑）就是新的一条。
    uuid = hashlib.sha256(f"{chat_id}|{filename}|{content_key(data)}".encode()).hexdigest()[:40]
    body = {"receive_id": chat_id, "msg_type": "file",
            "content": json.dumps({"file_key": up["file_key"]}), "uuid": uuid}

    def post():
        return requests.post(f"{BASE}/im/v1/messages", params={"receive_id_type": "chat_id"},
                             headers={**auth, "Content-Type": "application/json"}, timeout=30, json=body)
    try:
        response = post()
    except requests.exceptions.RequestException:
        response = post()  # 同 uuid 重试，飞书已收到的不会再发一遍
    _checked(response)
    return chat_name
