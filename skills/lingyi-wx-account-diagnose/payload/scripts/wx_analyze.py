#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""公众号内容分析 —— 远端服务瘦客户端（5 条链路共用同一份脚本）

本脚本只负责 HTTP：鉴权、建任务、轮询、取结果、落地报告。
评分、统计、归纳、提炼、报告渲染全部在服务端完成，本地不持有任何算法与评分规则。

用法（两级子命令）：
    python3 scripts/wx_analyze.py score submit --text-file 正文.md [--title T]
    python3 scripts/wx_analyze.py score submit --file 草稿.docx
    python3 scripts/wx_analyze.py score submit --url https://mp.weixin.qq.com/s/xxxx
    python3 scripts/wx_analyze.py score status --task-id <id>
    python3 scripts/wx_analyze.py score report --task-id <id> [--out PATH] [--no-html]

    python3 scripts/wx_analyze.py search --keyword "深圳卫健委" [--page 1]

    python3 scripts/wx_analyze.py batch submit --files a.md b.md ... | --urls U1 U2 ...
                                               | --account-ghid G [--account-name N] [--count 10] [--label L]
                                               | --account-url https://mp.weixin.qq.com/s/xxxx [--count 10]
    python3 scripts/wx_analyze.py batch status  --task-id <id>
    python3 scripts/wx_analyze.py batch article --task-id <id> --seq 3
    python3 scripts/wx_analyze.py batch report  --task-id <id> [--out PATH]

    python3 scripts/wx_analyze.py data-review submit    --files 导出.xlsx [更多.csv ...]
    python3 scripts/wx_analyze.py data-review groupings --task-id <id> [--adjust 调整.json]
    python3 scripts/wx_analyze.py data-review insights  --task-id <id>
    python3 scripts/wx_analyze.py data-review report    --task-id <id> [--out PATH]

    python3 scripts/wx_analyze.py account submit --label 我的号 [--tables T.xlsx ...] [--files A.md ...] [--positioning "..."]
    python3 scripts/wx_analyze.py account submit --account-ghid G [--account-name N] [--count 10] [--tables T.xlsx ...]
    python3 scripts/wx_analyze.py account submit --account-url https://mp.weixin.qq.com/s/xxxx [--count 10]
    python3 scripts/wx_analyze.py account status|groupings|insights|report --task-id <id> ...

    python3 scripts/wx_analyze.py competitor submit --label 对标号 (--files ... | --urls ... | --paste-file F)
    python3 scripts/wx_analyze.py competitor submit --account-ghid G [--account-name N] [--count 5]
    python3 scripts/wx_analyze.py competitor submit --account-url https://mp.weixin.qq.com/s/xxxx [--count 5]
    python3 scripts/wx_analyze.py competitor status|report --task-id <id> ...

账号直连有两个等价入口：`--account-ghid`（`search` 出候选、用户确认后拿到）与
`--account-url`（该号**任意一篇**文章链接，服务端据此反查账号再拉历史）。
两者二选一，同时给出直接退 2 —— 服务端虽然会以 ghid 为准，但那多半不是用户的本意。

API Key 解析顺序：--api-key > 环境变量 LY_API_KEY > <skill>/config.json 的 LY_API_KEY。
服务端地址解析顺序：--base-url > 环境变量 WX_ANALYZE_BASE_URL > config.json 的 BASE_URL；
缺失时不内置默认地址，直接退出码 2（部署说明会给出地址）。
请求头用 `Authorization: <裸 key>`，不带 Bearer。

表格文件（`data-review submit --files` / `account submit --tables`）走「票据 → 直传 → 确认」三步：
先向 `/upload-tickets` 申请预签名票据，再把原始字节按票据直传对象存储（**该步不带 Authorization**），
然后调 `/upload-tickets/{upload_id}/confirm` 让服务端落库确认，
最后只把 `upload_id` 随 JSON body 提交给任务接口——任务接口本身不再有 multipart。
"""
from __future__ import annotations

import argparse
import json
import os
import ssl
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

SKILL_DIR = Path(__file__).resolve().parent.parent
API_PREFIX = "/api/v1/wechatmp-ops"
SERVICE_CODE = 52  # biz_code `1 SS DDD EEE` 中的 SS 段
USER_AGENT = "wx-analyze-client/1.0"

# 五条链路的资源名（与服务端路由一一对应）
RES_SCORE = "article-scorings"
RES_BATCH = "batch-analyses"
RES_DATA = "data-reviews"
RES_ACCOUNT = "account-diagnoses"
RES_COMPETITOR = "competitor-teardowns"

# 退出码（与 SKILL.md 的「退出码处理」表一一对应）
EXIT_OK = 0
EXIT_INPUT = 2            # 输入/配置错误：文件缺失/参数非法/未配置 BASE_URL。任务未发起，不扣点
EXIT_AUTH = 3             # 缺 key 或鉴权失败。任务未发起，不扣点
EXIT_CREATE = 4           # 发起失败，含点数不足。任务未成功发起，不扣点
EXIT_TASK_FAILED = 5      # 服务端把任务判为失败
EXIT_NETWORK = 6          # 网络 / 限流 / 服务不可用
EXIT_EMPTY = 7            # 完成但结果为空
EXIT_TIMEOUT = 124        # 轮询超时

# 服务端 biz_code 的业务大类（1 SS DDD EEE 里的 DDD 段）
BIZ_CATEGORY_VALIDATION = 1
BIZ_CATEGORY_AUTH = 2
BIZ_CATEGORY_QUOTA = 5

# 轮询终态：analyzed（评分类）/ parsed（数据复盘解析完成）/ completed（洞察已产出）
TERMINAL_OK_STATUSES = ("analyzed", "parsed", "completed")

ARTICLE_EXTS = (".md", ".txt", ".docx")
TABLE_EXTS = (".xlsx", ".csv")

# 申请上传票据时给服务端的 Content-Type 提示（可省；最终以票据返回值为准）
TABLE_CONTENT_TYPES = {
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".csv": "text/csv",
}

REPORT_PREFIX = {
    RES_SCORE: "单篇评分报告",
    RES_BATCH: "批量分析报告",
    RES_DATA: "数据复盘报告",
    RES_ACCOUNT: "账号诊断报告",
    RES_COMPETITOR: "竞品拆解报告",
}


class ApiError(Exception):
    def __init__(self, status: int, code: int, biz_code: int, message: str):
        self.status, self.code, self.biz_code, self.message = status, code, biz_code, message
        super().__init__(message)

    @property
    def category(self) -> int:
        """从 biz_code 反解业务大类（DDD 段）"""
        return (self.biz_code - 10_000_000) // 1_000 % 1_000 if self.biz_code > 10_000_000 else 0


# ---------------------------------------------------------------- 基础设施
def log(msg: str) -> None:
    """进度写 stderr，结果写 stdout —— 两者不能混"""
    print(msg, file=sys.stderr, flush=True)


def ssl_context() -> ssl.SSLContext:
    """macOS 上 python.org 版 Python 常缺 CA 根证书，按 certifi → 系统 bundle → 默认 依次回退。

    LY_SKIP_SSL_VERIFY=1 可关闭校验（仅限排障，会明文信任任意证书，别在生产用）。
    """
    if os.environ.get("LY_SKIP_SSL_VERIFY") == "1":
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        log("  ! 已关闭 TLS 证书校验（LY_SKIP_SSL_VERIFY=1）")
        return ctx
    candidates = []
    if os.environ.get("SSL_CERT_FILE"):
        candidates.append(os.environ["SSL_CERT_FILE"])
    try:
        import certifi
        candidates.append(certifi.where())
    except Exception:
        pass
    for path in ("/etc/ssl/cert.pem", "/usr/local/etc/openssl/cert.pem",
                 "/etc/pki/tls/certs/ca-bundle.crt", "/etc/ssl/certs/ca-certificates.crt"):
        if Path(path).exists():
            candidates.append(path)
    candidates.append(None)
    for cafile in candidates:
        try:
            return ssl.create_default_context(cafile=cafile)
        except Exception:
            continue
    return ssl.create_default_context()


def read_config() -> dict:
    cfg = SKILL_DIR / "config.json"
    if not cfg.exists():
        return {}
    try:
        return json.loads(cfg.read_text(encoding="utf-8"))
    except Exception:
        return {}


def resolve_api_key(explicit) -> str:
    if explicit:
        return explicit.strip()
    env = os.environ.get("LY_API_KEY")
    if env:
        return env.strip()
    key = read_config().get("LY_API_KEY")
    if key:
        return str(key).strip()
    log("未找到 API Key。请在技能目录 config.json 写入 {\"LY_API_KEY\": \"...\"}，或设置环境变量 LY_API_KEY。")
    sys.exit(EXIT_AUTH)


def resolve_base_url(explicit) -> str:
    url = explicit or os.environ.get("WX_ANALYZE_BASE_URL") or read_config().get("BASE_URL")
    if not url or not str(url).strip():
        log("未配置服务端地址。请用 --base-url 参数、环境变量 WX_ANALYZE_BASE_URL，"
            "或在技能目录 config.json 写入 {\"BASE_URL\": \"https://...\"}（具体地址见部署说明）。")
        sys.exit(EXIT_INPUT)
    return str(url).strip().rstrip("/")


def request(base_url: str, api_key: str, method: str, path: str,
            body=None, timeout: int = 120) -> dict:
    """调一次服务端接口，返回信封里的 data 段。全部接口都是 JSON，文件走两步上传不经这里。

    path 里的动态段（task_id）必须已 quote —— 用户手抖粘进中文或空格时，
    未转义的 URL 会在 urllib 里抛 UnicodeEncodeError，把一次普通的输入错误变成崩溃。
    """
    url = f"{base_url}{API_PREFIX}{path}"
    if body is not None:
        payload = json.dumps(body, ensure_ascii=False).encode("utf-8")
        content_type = "application/json"
    else:
        payload, content_type = None, None
    req = urllib.request.Request(url, data=payload, method=method)
    req.add_header("Authorization", api_key)          # 裸 key，不带 Bearer
    if content_type:
        req.add_header("Content-Type", content_type)
    req.add_header("User-Agent", USER_AGENT)
    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ssl_context()) as resp:
            parsed = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        raw = e.read().decode("utf-8", "replace")
        try:
            parsed = json.loads(raw)
        except ValueError:
            raise ApiError(e.code, e.code, 0, f"HTTP {e.code}: {raw[:200]}") from e
        raise ApiError(e.code, int(parsed.get("code") or e.code),
                       int(parsed.get("biz_code") or 0),
                       str(parsed.get("message") or f"HTTP {e.code}")) from e
    except urllib.error.URLError as e:
        raise ApiError(0, 0, 0, f"网络不可达: {e.reason}") from e
    except TimeoutError as e:
        raise ApiError(0, 0, 0, "请求超时") from e

    if int(parsed.get("code") or 0) != 200:
        raise ApiError(200, int(parsed.get("code") or 0), int(parsed.get("biz_code") or 0),
                       str(parsed.get("message") or "服务端返回业务失败"))
    return parsed.get("data") or {}


def task_path(resource: str, task_id: str, suffix: str = "") -> str:
    """拼任务相关路径，动态段做 URL 转义"""
    return f"/{resource}/{urllib.parse.quote(task_id, safe='')}{suffix}"


def emit(data: Any) -> None:
    """把结构化结果写到 stdout 的分隔符之间"""
    print("=== WX_ANALYZE_RESULT_START ===")
    print(json.dumps(data, ensure_ascii=False, indent=2))
    print("=== WX_ANALYZE_RESULT_END ===")


def strip_report_html(data: dict) -> dict:
    """emit 前剥掉 report_html（体积大且不该进对话上下文）"""
    if isinstance(data, dict):
        return {k: v for k, v in data.items() if k != "report_html"}
    return data


def fail_from_api(e: ApiError, default_code: int) -> None:
    """把服务端错误按 biz_code 大类翻译成退出码"""
    log(f"  ! 服务端返回：{e.message}（code={e.code} biz_code={e.biz_code}）")
    if e.status in (401, 403) or e.category == BIZ_CATEGORY_AUTH:
        sys.exit(EXIT_AUTH)
    if e.category == BIZ_CATEGORY_QUOTA:
        sys.exit(EXIT_CREATE)
    if e.category == BIZ_CATEGORY_VALIDATION:
        # 参数校验类一律算输入错误：任务没跑起来，不扣点，改正后重试即可
        sys.exit(EXIT_INPUT)
    if e.status == 0 or e.status >= 500:
        sys.exit(EXIT_NETWORK)
    sys.exit(default_code)


def load_json_file(path: str, label: str) -> dict:
    p = Path(path).expanduser()
    if not p.is_file():
        log(f"{label} 文件不存在: {path}")
        sys.exit(EXIT_INPUT)
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception as e:
        log(f"{label} 文件不是合法 JSON: {e}")
        sys.exit(EXIT_INPUT)


# ---------------------------------------------------------------- 输入文件处理
def ensure_file(path_str: str) -> Path:
    p = Path(path_str).expanduser()
    if not p.is_file():
        log(f"文件不存在: {path_str}")
        sys.exit(EXIT_INPUT)
    return p


def read_text_file(p: Path) -> str:
    """md/txt/粘贴文本：优先 utf-8（含 BOM），失败退 gbk（国内 Office 环境常见）"""
    data = p.read_bytes()
    for enc in ("utf-8-sig", "gbk"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    log(f"无法识别文件编码（utf-8 / gbk 均失败）: {p}")
    sys.exit(EXIT_INPUT)


def docx_to_text(p: Path) -> str:
    """stdlib 抽 docx 文本：解包 word/document.xml，按段落拼接全部 w:t 文本"""
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    try:
        with zipfile.ZipFile(p) as zf:
            xml_bytes = zf.read("word/document.xml")
    except Exception as e:
        log(f"无法读取 docx 文件 {p}: {e}")
        sys.exit(EXIT_INPUT)
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError as e:
        log(f"docx 内部 XML 解析失败 {p}: {e}")
        sys.exit(EXIT_INPUT)
    paragraphs = []
    for para in root.iter(w_ns + "p"):
        text = "".join(t.text or "" for t in para.iter(w_ns + "t"))
        if text.strip():
            paragraphs.append(text.strip())
    return "\n\n".join(paragraphs)


def read_article_file(path_str: str):
    """读一篇文章文件（md/txt/docx），返回 (标题=文件名主干, 正文)。空文件退出码 2。"""
    p = ensure_file(path_str)
    ext = p.suffix.lower()
    if ext not in ARTICLE_EXTS:
        log(f"不支持的文件类型 {ext}（支持 {'/'.join(ARTICLE_EXTS)}）: {path_str}")
        sys.exit(EXIT_INPUT)
    text = docx_to_text(p) if ext == ".docx" else read_text_file(p)
    if not text.strip():
        log(f"文件内容为空: {path_str}")
        sys.exit(EXIT_INPUT)
    return p.stem, text


def read_table_file(path_str: str):
    """读一份表格文件（xlsx/csv），返回 (文件名, 原始字节)。任何不合格都在发请求之前退 2。"""
    p = ensure_file(path_str)
    if p.suffix.lower() not in TABLE_EXTS:
        log(f"不支持的表格类型 {p.suffix}（支持 {'/'.join(TABLE_EXTS)}）: {path_str}")
        sys.exit(EXIT_INPUT)
    try:
        content = p.read_bytes()
    except OSError as e:
        log(f"无法读取文件 {path_str}: {e}")
        sys.exit(EXIT_INPUT)
    if not content:
        log(f"文件内容为空: {path_str}")
        sys.exit(EXIT_INPUT)
    return p.name, content


# ---------------------------------------------------------------- 表格上传（票据 → 直传 → 确认）
def put_object(url: str, method: str, content: bytes, content_type: str,
               filename: str, timeout: int = 300) -> None:
    """按票据把原始字节直传对象存储。

    这一步的对端是对象存储、不是本服务：**绝对不能带 Authorization 头**——
    预签名 URL 自带签名，多一个 Authorization 会被 OSS 判为签名冲突直接拒绝。
    Content-Type 必须与签名时用的值逐字一致，所以只认票据返回的 content_type。
    非 2xx 一律按「网络 / 服务不可用」处理（退出码 6）：任务还没建起来，不涉及扣点。
    """
    req = urllib.request.Request(url, data=content, method=method)
    req.add_header("Content-Type", content_type)
    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ssl_context()) as resp:
            status = int(getattr(resp, "status", 0) or resp.getcode())
    except urllib.error.HTTPError as e:
        detail = e.read().decode("utf-8", "replace").strip()[:200]
        log(f"  ! 直传对象存储失败（{filename}）：HTTP {e.code} {detail}")
        log("    上传票据可能已过期或被拒签，请重试本次提交；任务未发起，不扣点")
        sys.exit(EXIT_NETWORK)
    except urllib.error.URLError as e:
        log(f"  ! 直传对象存储失败（{filename}）：网络不可达 {e.reason}")
        sys.exit(EXIT_NETWORK)
    except TimeoutError:
        log(f"  ! 直传对象存储超时（{filename}）")
        sys.exit(EXIT_NETWORK)
    if not 200 <= status < 300:
        log(f"  ! 直传对象存储失败（{filename}）：HTTP {status}")
        sys.exit(EXIT_NETWORK)


def confirm_upload(base_url: str, api_key: str, upload_id: str, filename: str) -> dict:
    """让服务端确认这份直传已落库。确认不过就别提交任务——服务端只认自己库里的记录。"""
    try:
        return request(base_url, api_key, "POST",
                       f"/upload-tickets/{urllib.parse.quote(upload_id, safe='')}/confirm",
                       body={}, timeout=60)
    except ApiError as e:
        log(f"  ! 上传确认失败（{filename}）：文件已直传但服务端未确认，任务不再提交")
        fail_from_api(e, EXIT_CREATE)


def upload_tables(base_url: str, api_key: str, paths) -> list:
    """把本地表格逐个「票据 → 直传 → 确认」上传，返回 [{"upload_id": ...}, ...]。

    先把所有本地文件读完再发第一个请求 —— 路径写错时保持「一个请求都不发」的老行为。
    任一文件在任一步失败都当场退出：不吞错、不跳过、不带着半截上传去建任务。
    """
    pending = [read_table_file(p) for p in paths]      # 本地预检全部前置
    uploads = []
    for filename, content in pending:
        hint = TABLE_CONTENT_TYPES.get(Path(filename).suffix.lower())
        ticket_body = {"filename": filename}
        if hint:
            ticket_body["content_type"] = hint
        try:
            ticket = request(base_url, api_key, "POST", "/upload-tickets",
                             body=ticket_body, timeout=60)
        except ApiError as e:
            log(f"  ! 申请上传票据失败（{filename}）")
            fail_from_api(e, EXIT_CREATE)
        upload_id = ticket.get("upload_id")
        upload_url = ticket.get("upload_url")
        if not upload_id or not upload_url:
            log(f"  ! 服务端未返回完整上传票据（{filename}）：缺 upload_id 或 upload_url")
            sys.exit(EXIT_CREATE)
        put_object(upload_url,
                   str(ticket.get("method") or "PUT").upper(),
                   content,
                   str(ticket.get("content_type") or hint or "application/octet-stream"),
                   filename)
        confirm_upload(base_url, api_key, str(upload_id), filename)
        log(f"  · 上传 {filename} ({max(1, round(len(content) / 1024))} KB) → 已确认")
        uploads.append({"upload_id": str(upload_id)})
    return uploads


# ---------------------------------------------------------------- 轮询与交付
def progress_line(data: dict) -> str:
    status = data.get("status") or "unknown"
    prog = data.get("progress") if isinstance(data.get("progress"), dict) else data
    done, total = prog.get("done"), prog.get("total")
    if done is not None and total is not None:
        return f"状态：{status}（{done}/{total}）"
    return f"状态：{status}"


def warn_blocked(data: dict) -> None:
    """batch / competitor 结果里存在被反爬拦截的链接时，引导改用粘贴正文"""
    blocked = []
    fetch = data.get("fetch")
    if isinstance(fetch, dict):
        blocked.extend(fetch.get("blocked") or [])
    blocked.extend(data.get("blocked_urls") or [])
    if blocked:
        log("  ! 以下链接被拦截，建议改用粘贴正文重新提交该篇：")
        for item in blocked:
            log(f"    - {item}")


def print_points(data: dict, always: bool = True) -> None:
    if always or "points_charged" in data:
        print(f"WX_ANALYZE_POINTS_USED={data.get('points_charged', '')}")


def poll_task(base_url: str, api_key: str, resource: str, task_id: str,
              interval: int, max_wait: int, chain: str) -> int:
    """轮询到终态：状态变化才打 stderr；failed 退 5；终态 emit 结果并打点数标记"""
    deadline = time.time() + max_wait
    last_line = None
    while time.time() < deadline:
        try:
            data = request(base_url, api_key, "GET", task_path(resource, task_id))
        except ApiError as e:
            fail_from_api(e, EXIT_NETWORK)
        line = progress_line(data)
        if line != last_line:
            log(f"  · {line}")
            last_line = line
        status = data.get("status")
        if status == "failed":
            log(f"  ! 任务失败：{data.get('error_message')}")
            emit(strip_report_html(data))
            return EXIT_TASK_FAILED
        if status in TERMINAL_OK_STATUSES:
            warn_blocked(data)
            print_points(data)
            emit(strip_report_html(data))
            return EXIT_OK
        time.sleep(interval)

    log(f"  ! 轮询超过 {max_wait} 秒仍未完成，任务可能仍在进行")
    log(f"    可用 `{chain} status --task-id {task_id}` 重新轮询恢复，不重复扣点")
    return EXIT_TIMEOUT


def create_task(base_url: str, api_key: str, resource: str,
                body=None, timeout: int = 180):
    """建任务：打印 WX_ANALYZE_TASK_ID 标记，返回 (task_id, data)"""
    try:
        data = request(base_url, api_key, "POST", f"/{resource}",
                       body=body, timeout=timeout)
    except ApiError as e:
        fail_from_api(e, EXIT_CREATE)
    task_id = data.get("task_id")
    if not task_id:
        log("  ! 服务端未返回 task_id")
        emit(data)
        sys.exit(EXIT_CREATE)
    print(f"WX_ANALYZE_TASK_ID={task_id}")
    cost = data.get("points_cost")
    if cost is not None:
        log(f"  · 已提交任务 {task_id}（预计扣点 {cost}，实际以服务端为准）")
    else:
        log(f"  · 已提交任务 {task_id}")
    return task_id, data


# ---------------------------------------------------------------- 通用子命令工厂
def make_status_cmd(resource: str, chain: str):
    def cmd(args) -> int:
        base_url, api_key = resolve_base_url(args.base_url), resolve_api_key(args.api_key)
        log(f"  · 轮询任务 {args.task_id}")
        return poll_task(base_url, api_key, resource, args.task_id,
                         args.interval, args.max_wait, chain)
    return cmd


def make_report_cmd(resource: str):
    def cmd(args) -> int:
        base_url, api_key = resolve_base_url(args.base_url), resolve_api_key(args.api_key)
        include_html = not getattr(args, "no_html", False)
        try:
            data = request(base_url, api_key, "POST",
                           task_path(resource, args.task_id, "/reports"),
                           body={"include_html": include_html}, timeout=180)
        except ApiError as e:
            fail_from_api(e, EXIT_TASK_FAILED)
        print_points(data)
        if not include_html:
            log("  · 已按 --no-html 跳过本地落盘，报告仅保留在服务端")
            emit(strip_report_html(data))
            return EXIT_OK
        html = data.get("report_html") or ""
        if not html:
            log("  ! 报告正文为空")
            emit(strip_report_html(data))
            return EXIT_EMPTY
        filename = data.get("filename") or f"{REPORT_PREFIX[resource]}-{args.task_id[:8]}.html"
        out = Path(args.out).expanduser() if args.out else Path.cwd() / filename
        if out.is_dir():
            out = out / filename
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(html, encoding="utf-8")
        print(f"WX_ANALYZE_REPORT_FILE={out.resolve()}")
        log(f"  · 报告已写入 {out}（{len(html.encode('utf-8')) / 1024:.0f} KB）")
        emit(strip_report_html(data))
        return EXIT_OK
    return cmd


def make_groupings_cmd(resource: str):
    def cmd(args) -> int:
        base_url, api_key = resolve_base_url(args.base_url), resolve_api_key(args.api_key)
        if args.adjust:
            payload = load_json_file(args.adjust, "归类调整")
            method = "PUT"
            log("  · 以调整文件覆盖选题归类")
        else:
            payload = {}
            method = "POST"
            log("  · 请求服务端归纳选题类型")
        try:
            data = request(base_url, api_key, method,
                           task_path(resource, args.task_id, "/topic-groupings"),
                           body=payload, timeout=300)
        except ApiError as e:
            fail_from_api(e, EXIT_TASK_FAILED)
        if not data:
            log("  ! 归类结果为空")
            return EXIT_EMPTY
        print_points(data, always=False)
        emit(strip_report_html(data))
        return EXIT_OK
    return cmd


def make_insights_cmd(resource: str):
    def cmd(args) -> int:
        base_url, api_key = resolve_base_url(args.base_url), resolve_api_key(args.api_key)
        log("  · 请求服务端生成洞察结论（可能需要 1-2 分钟）")
        try:
            data = request(base_url, api_key, "POST",
                           task_path(resource, args.task_id, "/insights"),
                           body={}, timeout=300)
        except ApiError as e:
            fail_from_api(e, EXIT_TASK_FAILED)
        if not data:
            log("  ! 洞察结果为空")
            return EXIT_EMPTY
        print_points(data)
        emit(strip_report_html(data))
        return EXIT_OK
    return cmd


# ---------------------------------------------------------------- 账号搜索（账号直连模式的前置步骤）
def fmt_loose(value) -> str:
    """展示松散标量：None/空串给 —；能转数值的做万位缩写；其余原样透出"""
    if value is None or value == "":
        return "—"
    try:
        num = float(value)
    except (TypeError, ValueError):
        return str(value)
    if num >= 10000:
        return f"{num / 10000:.1f}万"
    return str(int(num)) if num == int(num) else str(num)


def fmt_direct(value) -> str:
    """候选能否直接用 ghid 发起分析。

    判据**只有** `direct_available` 这一个字段：ghid 形如 `wxid_...` 而非 `gh_...` 同样正常可用，
    客户端不得因为前缀不对就自行判为不可用。
    """
    return "✓" if value else "✗"


def resolve_account_count(args, default: int, minimum: int):
    """账号直连模式的 --count 校验：返回 count，非法时返回 None（调用方退 2）"""
    count = args.count if args.count is not None else default
    if not minimum <= count <= 20:
        log(f"--count 取值范围 {minimum}-20，当前为 {count}")
        return None
    return count


def account_ref_fields(args):
    """账号直连的两个等价入口，解析成要发给服务端的字段。

    - `--account-ghid`：`search` 出候选、用户确认后拿到（候选的 `direct_available` 为 true 才有）
    - `--account-url`：该号任意一篇文章链接，服务端据此反查账号再拉历史——候选没有 ghid 时的兜底

    返回值三态：`None` = 参数非法（调用方退 2）；`{}` = 未启用账号直连；非空 dict = 已启用。
    """
    if args.account_ghid and args.account_url:
        log("--account-ghid 与 --account-url 二选一，请只给其一"
            "（同时给出时服务端以 ghid 为准，多半不是你的本意）")
        return None
    if args.account_ghid:
        return {"account_ghid": args.account_ghid}
    if args.account_url:
        url = args.account_url.strip()
        if "mp.weixin.qq.com" not in url:
            log(f"--account-url 必须是 mp.weixin.qq.com 的文章链接，当前为：{url}")
            return None
        return {"account_url": url}
    return {}


def account_ref_label(ref: dict) -> str:
    return "ghid" if "account_ghid" in ref else "文章链接反查"


def check_account_flags(args) -> bool:
    """--account-name / --count 只在账号直连（ghid 或 url）模式下有意义"""
    if not (args.account_ghid or args.account_url) and (args.account_name or args.count is not None):
        log("--account-name / --count 仅在 --account-ghid / --account-url 账号直连模式下有效")
        return False
    return True


def cmd_search(args) -> int:
    base_url, api_key = resolve_base_url(args.base_url), resolve_api_key(args.api_key)
    keyword = (args.keyword or "").strip()
    if not keyword:
        log("--keyword 不能为空")
        return EXIT_INPUT
    query = urllib.parse.urlencode({"keyword": keyword, "page": args.page})
    log(f"  · 搜索公众号「{keyword}」（第 {args.page} 页）")
    try:
        data = request(base_url, api_key, "GET", f"/account-search?{query}")
    except ApiError as e:
        fail_from_api(e, EXIT_NETWORK)
    accounts = data.get("accounts") or []
    if not accounts:
        log(f"  ! 未搜索到与「{keyword}」匹配的公众号，请换关键词重试")
        emit(data)
        return EXIT_EMPTY
    log(f"  · 共 {len(accounts)} 个候选账号：")
    rows = [("序号", "名称", "主体", "类型", "粉丝", "周更", "均阅", "可直连", "ghid")]
    for i, acc in enumerate(accounts, 1):
        rows.append((str(i),
                     str(acc.get("name") or "—"),
                     str(acc.get("owner_name") or "—"),
                     str(acc.get("customer_type") or "—"),
                     fmt_loose(acc.get("fans")),
                     fmt_loose(acc.get("week_articles")),
                     fmt_loose(acc.get("avg_top_read")),
                     fmt_direct(acc.get("direct_available")),
                     str(acc.get("ghid") or "—")))
    for row in rows:
        log("  " + " | ".join(row))
    if not any(acc.get("direct_available") for acc in accounts):
        # 上游账号记录残缺（ghid 为空）时整页候选都不可直连——这不是死路，有两条等价出路
        log("  ! 本页候选全部不可直连（上游账号记录缺 ghid）。以下两条出路效果等价，请二选一：")
        log("    1) 换更具体的关键词重搜（如「深圳地铁」→「深圳地铁运营」），换到可直连的候选")
        log("    2) 请用户发来该号任意一篇文章的链接，改用 --account-url 直接发起分析")
    emit(data)
    return EXIT_OK


# ---------------------------------------------------------------- 链路 1 · 单篇评分
def cmd_score_submit(args) -> int:
    base_url, api_key = resolve_base_url(args.base_url), resolve_api_key(args.api_key)
    if args.task_id:
        log(f"  · 恢复轮询任务 {args.task_id}")
        return poll_task(base_url, api_key, RES_SCORE, args.task_id,
                         args.interval, args.max_wait, "score")
    given = [x for x in (args.text_file, args.file, args.url) if x]
    if len(given) != 1:
        log("--text-file / --file / --url 必须且只能提供其一")
        return EXIT_INPUT
    if args.url:
        body = {"url": args.url}
        if args.title:
            body["title"] = args.title
        log("  · 公众号链接将由服务端数据源抓取正文")
        task_id, _ = create_task(base_url, api_key, RES_SCORE, body=body)
        return poll_task(base_url, api_key, RES_SCORE, task_id,
                         args.interval, args.max_wait, "score")
    if args.text_file:
        p = ensure_file(args.text_file)
        text = read_text_file(p)
        if not text.strip():
            log(f"文件内容为空: {args.text_file}")
            return EXIT_INPUT
        title = args.title
        source = args.source or "pasted_text"
        filename = p.name
    else:
        stem, text = read_article_file(args.file)
        title = args.title or stem
        source = args.source or "local_file"
        filename = Path(args.file).name
    body = {"text": text, "source_type": source, "filename": filename}
    if title:
        body["title"] = title
    task_id, _ = create_task(base_url, api_key, RES_SCORE, body=body)
    return poll_task(base_url, api_key, RES_SCORE, task_id,
                     args.interval, args.max_wait, "score")


# ---------------------------------------------------------------- 链路 2 · 批量评分
def cmd_batch_submit(args) -> int:
    base_url, api_key = resolve_base_url(args.base_url), resolve_api_key(args.api_key)
    if args.task_id:
        log(f"  · 恢复轮询任务 {args.task_id}")
        return poll_task(base_url, api_key, RES_BATCH, args.task_id,
                         args.interval, args.max_wait, "batch")
    files, urls = args.files or [], args.urls or []
    account_ref = account_ref_fields(args)
    if account_ref is None:
        return EXIT_INPUT
    if sum([bool(files), bool(urls), bool(account_ref)]) != 1:
        log("--files / --urls / --account-ghid|--account-url 必须且只能提供其一")
        return EXIT_INPUT
    if not check_account_flags(args):
        return EXIT_INPUT
    body = {}
    if args.label:
        body["label"] = args.label
    if account_ref:
        count = resolve_account_count(args, default=10, minimum=2)
        if count is None:
            return EXIT_INPUT
        body.update(account_ref)
        if args.account_name:
            body["account_name"] = args.account_name
        body["count"] = count
        log(f"  · 账号直连模式（{account_ref_label(account_ref)}）：由服务端拉取该公众号最近 {count} 篇文章")
    elif urls:
        if len(urls) > 10:
            log(f"一次最多支持 10 个链接，检测到 {len(urls)} 个，请分批提交")
            return EXIT_INPUT
        if len(urls) < 2:
            log("批量链路至少需要 2 个链接；单篇请粘贴正文改用单篇评分链路（score submit）")
            return EXIT_INPUT
        body["urls"] = urls
    else:
        if len(files) < 2:
            log("批量链路至少需要 2 篇文章；单篇请改用单篇评分链路（score submit）")
            return EXIT_INPUT
        if len(files) > 20:
            log(f"单次批量任务最多 20 篇，检测到 {len(files)} 篇，请分批提交")
            return EXIT_INPUT
        articles = []
        for f in files:
            stem, text = read_article_file(f)
            articles.append({"title": stem, "text": text})
        body["articles"] = articles
    task_id, _ = create_task(base_url, api_key, RES_BATCH, body=body)
    return poll_task(base_url, api_key, RES_BATCH, task_id,
                     args.interval, args.max_wait, "batch")


def cmd_batch_article(args) -> int:
    base_url, api_key = resolve_base_url(args.base_url), resolve_api_key(args.api_key)
    if args.seq < 1:
        log("--seq 为 1-based 序号，最小值 1")
        return EXIT_INPUT
    try:
        data = request(base_url, api_key, "GET",
                       task_path(RES_BATCH, args.task_id, f"/articles/{args.seq}"))
    except ApiError as e:
        fail_from_api(e, EXIT_TASK_FAILED)
    if not data:
        log("  ! 下钻结果为空")
        return EXIT_EMPTY
    print_points(data, always=False)
    emit(strip_report_html(data))
    return EXIT_OK


# ---------------------------------------------------------------- 链路 3 · 数据复盘
def cmd_data_submit(args) -> int:
    base_url, api_key = resolve_base_url(args.base_url), resolve_api_key(args.api_key)
    uploads = upload_tables(base_url, api_key, args.files)
    log(f"  · {len(uploads)} 份表格已上传，等待服务端解析（同步）")
    task_id, data = create_task(base_url, api_key, RES_DATA,
                                body={"uploads": uploads}, timeout=180)
    print_points(data, always=False)
    emit(strip_report_html(data))
    return EXIT_OK


# ---------------------------------------------------------------- 链路 4 · 账号诊断
def cmd_account_submit(args) -> int:
    base_url, api_key = resolve_base_url(args.base_url), resolve_api_key(args.api_key)
    if args.task_id:
        log(f"  · 恢复轮询任务 {args.task_id}")
        return poll_task(base_url, api_key, RES_ACCOUNT, args.task_id,
                         args.interval, args.max_wait, "account")
    tables, article_files = args.tables or [], args.files or []
    account_ref = account_ref_fields(args)
    if account_ref is None:
        return EXIT_INPUT
    if account_ref and article_files:
        log("--account-ghid/--account-url（账号直连）与 --files（本地文章）互斥，深度层来源二选一")
        return EXIT_INPUT
    if not check_account_flags(args):
        return EXIT_INPUT
    if not tables and not article_files and not account_ref:
        log("全量层表格（--tables）、深度层文章（--files）或账号直连"
            "（--account-ghid / --account-url）至少提供一项")
        return EXIT_INPUT
    label = args.label or args.account_name
    if not label:
        log("--label 必填（账号直连模式下可用 --account-name 代替）")
        return EXIT_INPUT
    body = {"account_label": label}
    if args.positioning:
        body["stated_positioning"] = args.positioning
    count = None
    if account_ref:
        count = resolve_account_count(args, default=10, minimum=1)
        if count is None:
            return EXIT_INPUT
    # 本地文章先读完，再动网络：任一路径写错时保持「一个请求都不发」
    if article_files:
        articles = []
        for f in article_files:
            stem, text = read_article_file(f)
            articles.append({"title": stem, "text": text})
        body["articles"] = articles
    if account_ref:
        body.update(account_ref)
        body["count"] = count
        log(f"  · 账号直连模式（{account_ref_label(account_ref)}）："
            f"深度层由服务端拉取该公众号最近 {count} 篇文章")
    if tables:
        body["table_uploads"] = upload_tables(base_url, api_key, tables)
    task_id, _ = create_task(base_url, api_key, RES_ACCOUNT, body=body, timeout=300)
    return poll_task(base_url, api_key, RES_ACCOUNT, task_id,
                     args.interval, args.max_wait, "account")


# ---------------------------------------------------------------- 链路 5 · 竞品拆解
def cmd_competitor_submit(args) -> int:
    base_url, api_key = resolve_base_url(args.base_url), resolve_api_key(args.api_key)
    if args.task_id:
        log(f"  · 恢复轮询任务 {args.task_id}")
        return poll_task(base_url, api_key, RES_COMPETITOR, args.task_id,
                         args.interval, args.max_wait, "competitor")
    account_ref = account_ref_fields(args)
    if account_ref is None:
        return EXIT_INPUT
    provided = [bool(args.files), bool(args.urls), bool(args.paste_file), bool(account_ref)]
    if sum(provided) != 1:
        log("--files / --urls / --paste-file / --account-ghid|--account-url 必须且只能提供其一")
        return EXIT_INPUT
    if not check_account_flags(args):
        return EXIT_INPUT
    if not args.label and not account_ref:
        log("--label 必填（账号直连模式可省略，服务端用公众号名称）")
        return EXIT_INPUT
    body = {}
    if args.label:
        body["label"] = args.label
    if account_ref:
        count = resolve_account_count(args, default=5, minimum=1)
        if count is None:
            return EXIT_INPUT
        body.update(account_ref)
        if args.account_name:
            body["account_name"] = args.account_name
        body["count"] = count
        log(f"  · 账号直连模式（{account_ref_label(account_ref)}）：由服务端拉取该公众号最近 {count} 篇文章")
    elif args.urls:
        if len(args.urls) > 10:
            log(f"一次最多支持 10 个链接，检测到 {len(args.urls)} 个，请分批提交")
            return EXIT_INPUT
        body["urls"] = args.urls
    elif args.files:
        articles = []
        for f in args.files:
            stem, text = read_article_file(f)
            articles.append({"title": stem, "text": text})
        body["articles"] = articles
    else:
        p = ensure_file(args.paste_file)
        text = read_text_file(p)
        if not text.strip():
            log(f"文件内容为空: {args.paste_file}")
            return EXIT_INPUT
        body["articles"] = [{"title": p.stem, "text": text}]
    task_id, _ = create_task(base_url, api_key, RES_COMPETITOR, body=body)
    return poll_task(base_url, api_key, RES_COMPETITOR, task_id,
                     args.interval, args.max_wait, "competitor")


# ---------------------------------------------------------------- 入口
def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="wx_analyze.py", description="公众号内容分析 —— 远端服务瘦客户端（5 条链路共用）")
    ap.add_argument("--base-url", help="服务端地址，缺省依次读环境变量 WX_ANALYZE_BASE_URL、config.json 的 BASE_URL")
    ap.add_argument("--api-key", help="用户 API Key，缺省依次读环境变量 LY_API_KEY、config.json")
    top = ap.add_subparsers(dest="chain", required=True)

    def add_common(parser):
        """--base-url / --api-key 在子命令后给出也能生效，避免参数顺序敏感"""
        parser.add_argument("--base-url", dest="base_url")
        parser.add_argument("--api-key", dest="api_key")

    def add_poll(parser):
        parser.add_argument("--interval", type=int, default=5, help="轮询间隔秒（默认 5）")
        parser.add_argument("--max-wait", type=int, default=1200,
                            help="轮询等待上限秒（默认 1200，批量评分较慢）")

    def add_task_id(parser, required=True):
        parser.add_argument("--task-id", required=required,
                            help="任务 ID" if required else "已有任务 ID，跳过创建直接轮询（超时恢复用，不重复扣点）")

    def add_report(sub, resource):
        p = sub.add_parser("report", help="生成 HTML 报告（服务端渲染，写本地文件）")
        add_task_id(p)
        p.add_argument("--out", help="报告输出路径，目录或文件均可（默认 ./{服务端文件名}）")
        if resource == RES_SCORE:
            p.add_argument("--no-html", action="store_true", help="不落地本地文件，报告仅保留在服务端")
        add_common(p)
        p.set_defaults(func=make_report_cmd(resource))

    def add_status(sub, resource, chain):
        p = sub.add_parser("status", help="轮询任务到终态并输出结论")
        add_task_id(p)
        add_poll(p)
        add_common(p)
        p.set_defaults(func=make_status_cmd(resource, chain))

    # ---- score：单篇评分
    score = top.add_parser("score", help="单篇文章爆款评分")
    ssub = score.add_subparsers(dest="action", required=True)
    p = ssub.add_parser("submit", help="提交单篇评分并轮询到终态")
    p.add_argument("--text-file", help="粘贴文本落盘后的文件路径")
    p.add_argument("--file", help="本地 .md/.txt/.docx 文件路径")
    p.add_argument("--url", help="公众号文章链接（服务端经数据源抓取正文，与 --text-file/--file 互斥）")
    p.add_argument("--title", help="文章标题（--file 场景缺省取文件名主干）")
    p.add_argument("--source", choices=["pasted_text", "local_file"],
                   help="输入形态（缺省按 --text-file/--file 自动判定）")
    add_task_id(p, required=False)
    add_poll(p)
    add_common(p)
    p.set_defaults(func=cmd_score_submit)
    add_status(ssub, RES_SCORE, "score")
    add_report(ssub, RES_SCORE)

    # ---- batch：批量评分排行
    batch = top.add_parser("batch", help="批量文章评分与排行")
    bsub = batch.add_subparsers(dest="action", required=True)
    p = bsub.add_parser("submit", help="提交批量评分（2-20 篇文件 / 2-10 个链接 / 账号直连）并轮询到终态")
    p.add_argument("--files", nargs="*", help="本地 .md/.txt/.docx 文件路径列表")
    p.add_argument("--urls", nargs="*", help="mp.weixin.qq.com 文章链接列表（最多 10 个）")
    p.add_argument("--account-ghid", help="账号直连：公众号 ghid（经 search 确认后使用，与 --files/--urls 互斥）")
    p.add_argument("--account-url",
                   help="账号直连兜底：该号任意一篇 mp.weixin.qq.com 文章链接，服务端据此反查账号"
                        "（与 --account-ghid 二选一，候选不可直连时用）")
    p.add_argument("--account-name", help="账号直连：公众号名称（随 --account-ghid/--account-url 一并提交）")
    p.add_argument("--count", type=int, help="账号直连：拉取最近 N 篇（2-20，默认 10）")
    p.add_argument("--label", help="批次标识（可选）")
    add_task_id(p, required=False)
    add_poll(p)
    add_common(p)
    p.set_defaults(func=cmd_batch_submit)
    add_status(bsub, RES_BATCH, "batch")
    p = bsub.add_parser("article", help="下钻查看某一篇的七维明细与诊断")
    add_task_id(p)
    p.add_argument("--seq", type=int, required=True, help="排行表中的序号（1-based）")
    add_common(p)
    p.set_defaults(func=cmd_batch_article)
    add_report(bsub, RES_BATCH)

    # ---- data-review：数据复盘
    data = top.add_parser("data-review", help="后台导出表格的数据复盘")
    dsub = data.add_subparsers(dest="action", required=True)
    p = dsub.add_parser("submit", help="上传表格并同步解析，返回确认预览")
    p.add_argument("--files", nargs="+", required=True, help="后台导出 .xlsx/.csv 文件路径列表")
    add_common(p)
    p.set_defaults(func=cmd_data_submit)
    p = dsub.add_parser("groupings", help="选题归纳（无 --adjust 时 POST 归纳；有则 PUT 覆盖）")
    add_task_id(p)
    p.add_argument("--adjust", help="用户调整后的归类 JSON 文件（topics + article_tags）")
    add_common(p)
    p.set_defaults(func=make_groupings_cmd(RES_DATA))
    p = dsub.add_parser("insights", help="生成五区块复盘结论（此步扣洞察点数）")
    add_task_id(p)
    add_common(p)
    p.set_defaults(func=make_insights_cmd(RES_DATA))
    add_report(dsub, RES_DATA)

    # ---- account：账号诊断
    account = top.add_parser("account", help="自己账号的内容体系诊断")
    asub = account.add_subparsers(dest="action", required=True)
    p = asub.add_parser("submit", help="提交账号诊断（全量层表格 / 深度层文章 / 账号直连至少一项）并轮询")
    p.add_argument("--label", help="账号标识（区分多账号；账号直连模式缺省用 --account-name）")
    p.add_argument("--tables", nargs="*", help="全量层后台导出 .xlsx/.csv 文件路径列表")
    p.add_argument("--files", nargs="*", help="深度层历史文章 .md/.txt/.docx 文件路径列表")
    p.add_argument("--account-ghid", help="账号直连：公众号 ghid（深度层第三来源，与 --files 互斥，可与 --tables 并存）")
    p.add_argument("--account-url",
                   help="账号直连兜底：该号任意一篇 mp.weixin.qq.com 文章链接，服务端据此反查账号"
                        "（与 --account-ghid 二选一，候选不可直连时用）")
    p.add_argument("--account-name", help="账号直连：公众号名称（未给 --label 时兼作账号标识）")
    p.add_argument("--count", type=int, help="账号直连：拉取最近 N 篇（1-20，默认 10）")
    p.add_argument("--positioning", help="账号定位自述（可选，未提供时服务端降级为纯反推）")
    add_task_id(p, required=False)
    add_poll(p)
    add_common(p)
    p.set_defaults(func=cmd_account_submit)
    add_status(asub, RES_ACCOUNT, "account")
    p = asub.add_parser("groupings", help="选题归纳（无 --adjust 时 POST 归纳；有则 PUT 覆盖）")
    add_task_id(p)
    p.add_argument("--adjust", help="用户调整后的归类 JSON 文件（topics + article_tags）")
    add_common(p)
    p.set_defaults(func=make_groupings_cmd(RES_ACCOUNT))
    p = asub.add_parser("insights", help="生成七区块诊断结论（此步扣洞察点数）")
    add_task_id(p)
    add_common(p)
    p.set_defaults(func=make_insights_cmd(RES_ACCOUNT))
    add_report(asub, RES_ACCOUNT)

    # ---- competitor：竞品拆解
    comp = top.add_parser("competitor", help="对标/竞品文章拆解")
    csub = comp.add_subparsers(dest="action", required=True)
    p = csub.add_parser("submit", help="提交竞品拆解（文件 / 链接 / 粘贴文本 / 账号直连四选一）并轮询")
    p.add_argument("--label", help="对标分组标识（账号直连模式可省略，服务端用公众号名称）")
    p.add_argument("--files", nargs="*", help="本地 .md/.txt/.docx 文件路径列表")
    p.add_argument("--urls", nargs="*", help="mp.weixin.qq.com 文章链接列表（最多 10 个）")
    p.add_argument("--paste-file", help="粘贴文本落盘后的单篇文件路径")
    p.add_argument("--account-ghid", help="账号直连：公众号 ghid（经 search 确认后使用，与其余三种输入互斥）")
    p.add_argument("--account-url",
                   help="账号直连兜底：该号任意一篇 mp.weixin.qq.com 文章链接，服务端据此反查账号"
                        "（与 --account-ghid 二选一，候选不可直连时用）")
    p.add_argument("--account-name", help="账号直连：公众号名称（随 --account-ghid/--account-url 一并提交）")
    p.add_argument("--count", type=int, help="账号直连：拉取最近 N 篇（1-20，默认 5）")
    add_task_id(p, required=False)
    add_poll(p)
    add_common(p)
    p.set_defaults(func=cmd_competitor_submit)
    add_status(csub, RES_COMPETITOR, "competitor")
    add_report(csub, RES_COMPETITOR)

    # ---- search：公众号账号搜索（账号直连模式的前置确认步骤）
    p = top.add_parser("search",
                       help="按关键词搜索公众号账号（候选表打 stderr，含「可直连」列；"
                            "须经用户确认后再用 ghid 发起分析，全部不可直连时改用 --account-url）")
    p.add_argument("--keyword", required=True, help="公众号名称关键词")
    p.add_argument("--page", type=int, default=1, help="结果页码（默认 1）")
    add_common(p)
    p.set_defaults(func=cmd_search)

    return ap


def main() -> int:
    args = build_parser().parse_args()
    try:
        return args.func(args)
    except KeyboardInterrupt:
        log("已中断")
        return EXIT_NETWORK
    except SystemExit:
        raise
    except Exception as e:
        # 兜底：任何未预期异常都归到"网络/服务不可用"，不要把栈丢给用户
        log(f"  ! 未预期错误：{type(e).__name__}: {e}")
        return EXIT_NETWORK


if __name__ == "__main__":
    raise SystemExit(main())
