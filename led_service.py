"""The local web page, the HTTP interface and the folder watcher of led_compare.

Start them with `led_compare.py serve` or `led_compare.py watch`. The interface description for
other software is at http://127.0.0.1:8765/api while the service runs.
"""

import csv
import html
import io
import ipaddress
import json
import logging
import mimetypes
import shutil
import threading
import time
import uuid
import webbrowser
import zipfile
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

import led_compare as lc

log = logging.getLogger("led_service")
# Windows reads file types from its registry, which may not know .xlsx.
mimetypes.add_type("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx")

HERE = Path(__file__).resolve().parent
PAGE = HERE / "page.html" if (HERE / "page.html").exists() else HERE / "显示板比对工具.html"  # page.html in the Windows package
VIDEO_TYPES = {".mp4", ".mov", ".m4v", ".avi", ".mkv", ".webm", ".3gp"}
MAX_UPLOAD = 4 << 30
RUN_LOCK = threading.Lock()  # one comparison at a time keeps memory use predictable


# ---------------------------------------------------------------- requests

def template_file(templates, name):
    name = str(name).strip()
    if not name or any(c in name for c in '/\\:*?"<>|') or name.startswith("."):
        raise lc.CompareError(f"模板名不能用: {name!r}")
    return templates / f"{name}.json"


def mark_frame(video, mark):
    """The frame index of a mark given as {"frame": n} or {"time": seconds}."""
    if "frame" in mark:
        return int(mark["frame"])
    return max(0, int(float(mark["time"]) * lc.video_fps(video)))


def has_board(spec):
    return str(spec).rpartition("#")[2].isdigit()


def every_board(spec):
    """'D:/a.mp4#all' -> Path('D:/a.mp4'); None when the spec names one board."""
    path, _, which = str(spec).rpartition("#")
    return Path(path) if path and which.lower() == "all" else None


def compare_request(body, ctx):
    for key in ("ref", "test"):
        if not body.get(key):
            raise lc.CompareError(f"缺少 {key}：视频路径#板号，或 视频路径#all")
    batch = every_board(body["test"])
    ref = lc.parse_spec(body["ref"])
    test = (batch, 0) if batch else lc.parse_spec(body["test"])
    ref_mark, test_mark = body.get("ref_mark"), body.get("test_mark")
    if body.get("panel"):
        panel = lc.Panel.load(body["panel"])
    elif body.get("template") or not ref_mark:
        panel = lc.Panel.load(template_file(ctx.templates, body.get("template", "默认")))
    else:
        panel = lc.Panel(lc.read_frame(ref[0], mark_frame(ref[0], ref_mark)), ref_mark["quad"])

    def board(spec, source, mark):
        """The page marks a board by its corners. A caller names it by number after the '#'."""
        if not mark or has_board(spec):
            return source
        return source[0], lc.board_near(panel, source[0], mark_frame(source[0], mark), mark["quad"])

    ref = board(body["ref"], ref, ref_mark)
    if not batch:
        test = board(body["test"], test, test_mark)
    if body.get("out"):
        out = Path(body["out"])
        if not ctx.local and not out.resolve().is_relative_to(ctx.results):
            raise lc.CompareError("局域网调用时，out 只能在结果文件夹里")
    else:
        out = ctx.results / (datetime.now().strftime("%Y%m%d_%H%M%S_") + uuid.uuid4().hex[:4])
    opts = lc.settings(**body.get("settings", {}))
    with RUN_LOCK:
        if batch:
            result = lc.run_batch(panel, ref, batch, out, opts, body.get("boards"))
        else:
            result = lc.run_compare(panel, ref, test, out, opts)
    if out.resolve().is_relative_to(ctx.results):
        base = "/results/" + quote(out.resolve().relative_to(ctx.results).as_posix())
        result["report_url"], result["zip_url"] = f"{base}/report.html", f"{base}.zip"
        result["excel_url"] = f"{base}/{quote('结果.xlsx')}"
        if batch:
            result["text_url"], result["picture_url"] = f"{base}/{quote('结果.txt')}", f"{base}/{quote('编号.png')}"
            for b in result["boards"]:
                if b.get("report"):
                    b["report_url"] = f"{base}/{quote(str(b['n']) + '号')}/report.html"
    return result


def template_request(body, ctx):
    for key in ("name", "video", "quad"):
        if not body.get(key):
            raise lc.CompareError(f"缺少 {key}")
    video, mark = Path(body["video"]), {k: body[k] for k in ("frame", "time") if k in body} or {"frame": 0}
    with RUN_LOCK:
        result = lc.make_template(video, mark_frame(video, mark), body["quad"], template_file(ctx.templates, body["name"]))
        result["name"] = str(body["name"]).strip()
        result["preview_url"] = "/templates/" + quote(f"{result['name']}.preview.png")
    return result


def list_templates(ctx):
    return sorted(p.stem for p in ctx.templates.glob("*.json"))


def zip_folder(folder):
    data = io.BytesIO()
    with zipfile.ZipFile(data, "w", zipfile.ZIP_DEFLATED) as z:
        for path in sorted(folder.rglob("*")):
            if path.is_file():
                z.write(path, path.relative_to(folder).as_posix())
    return data.getvalue()


# ---------------------------------------------------------------- HTTP

class Context:
    def __init__(self, templates, results, local):
        self.templates, self.results, self.local = templates, results, local
        self.uploads = results / "_uploads"


class Handler(BaseHTTPRequestHandler):
    server_version = f"LedCompare/{lc.VERSION}"

    def log_message(self, fmt, *args):
        log.debug(fmt, *args)

    @property
    def ctx(self):
        return self.server.ctx

    def send(self, status, data, kind):
        self.send_response(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def send_json(self, value, status=200):
        self.send(status, json.dumps(value, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def send_path(self, path):
        if not path.is_file():
            return self.send_json({"ok": False, "error": "没有这个文件"}, 404)
        kind = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        if kind.startswith("text/"):
            kind += "; charset=utf-8"
        return self.send(200, path.read_bytes(), kind)

    def trusted(self):
        """Refuse requests that a web site in the browser could forge against this computer."""
        host = (self.headers.get("Host") or "").rsplit(":", 1)[0].strip("[]")
        if self.ctx.local and host not in ("127.0.0.1", "localhost", "::1"):
            self.send_json({"ok": False, "error": "只接受本机地址 127.0.0.1"}, 403)
            return False
        return True

    def path_parts(self):
        url = urlparse(self.path)
        return unquote(url.path), parse_qs(url.query)

    def do_GET(self):
        if not self.trusted():
            return
        path, _ = self.path_parts()
        if path in ("/", "/index.html"):
            return self.send_path(PAGE)
        if path == "/api":
            return self.send(200, api_page().encode("utf-8"), "text/html; charset=utf-8")
        if path == "/api/health":
            return self.send_json({"ok": True, "version": lc.VERSION})
        if path == "/api/templates":
            return self.send_json({"ok": True, "templates": list_templates(self.ctx)})
        if path.startswith("/templates/") and path.endswith(".preview.png"):
            target = (self.ctx.templates / path[len("/templates/"):]).resolve()
            if target.parent != self.ctx.templates.resolve():
                return self.send_json({"ok": False, "error": "没有这个文件"}, 404)
            return self.send_path(target)
        if path.startswith("/results/"):
            target = (self.ctx.results / path[len("/results/"):]).resolve()
            if not target.is_relative_to(self.ctx.results) or target == self.ctx.results:
                return self.send_json({"ok": False, "error": "没有这个文件"}, 404)
            if target.suffix == ".zip" and target.with_suffix("").is_dir():
                return self.send(200, zip_folder(target.with_suffix("")), "application/zip")
            return self.send_path(target)
        return self.send_json({"ok": False, "error": "没有这个地址，接口说明见 /api"}, 404)

    def do_POST(self):
        if not self.trusted():
            return
        path, _ = self.path_parts()
        handlers = {"/api/compare": compare_request, "/api/templates": template_request}
        if path not in handlers:
            return self.send_json({"ok": False, "error": "没有这个地址，接口说明见 /api"}, 404)
        # A web page can only send JSON to another site after asking first, and this server never says yes.
        if not (self.headers.get("Content-Type") or "").startswith("application/json"):
            return self.send_json({"ok": False, "error": "请用 Content-Type: application/json"}, 415)
        try:
            length = int(self.headers.get("Content-Length") or 0)
            body = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
            if not isinstance(body, dict):
                raise lc.CompareError("请求内容要是一个 JSON 对象")
            result = handlers[path](body, self.ctx)
        except lc.CompareError as error:
            log.warning("出错：%s", error)
            return self.send_json({"ok": False, "error": str(error)}, 400)
        except (ValueError, KeyError, TypeError) as error:
            return self.send_json({"ok": False, "error": f"请求格式不对：{error}"}, 400)
        except Exception as error:  # the service keeps running for the next request
            log.exception("内部错误")
            return self.send_json({"ok": False, "error": f"内部错误：{error}"}, 500)
        return self.send_json(result)

    def do_PUT(self):
        """The page uploads a chosen video here, because a browser does not tell the file's path."""
        if not self.trusted():
            return
        path, query = self.path_parts()
        if path != "/api/uploads":
            return self.send_json({"ok": False, "error": "没有这个地址"}, 404)
        length = int(self.headers.get("Content-Length") or 0)
        if not 0 < length <= MAX_UPLOAD:
            return self.send_json({"ok": False, "error": "视频太大或是空的"}, 413)
        name = Path(query.get("name", ["video.mp4"])[0].replace("\\", "/")).name
        if Path(name).suffix.lower() not in VIDEO_TYPES:
            name += ".mp4"
        folder = self.ctx.uploads / uuid.uuid4().hex  # keeps the real name, so the report shows it
        folder.mkdir(parents=True)
        target = folder / name
        with open(target, "wb") as f:
            left = length
            while left:
                chunk = self.rfile.read(min(left, 1 << 20))
                if not chunk:
                    break
                f.write(chunk)
                left -= len(chunk)
        return self.send_json({"ok": True, "path": str(target)})


def remove_old_uploads(folder, days=1):
    cutoff = time.time() - days * 86400
    for path in folder.glob("*") if folder.is_dir() else []:
        if path.stat().st_mtime < cutoff:
            shutil.rmtree(path) if path.is_dir() else path.unlink(missing_ok=True)


def serve(args):
    templates, results = Path(args.templates).resolve(), Path(args.results).resolve()
    templates.mkdir(parents=True, exist_ok=True)
    results.mkdir(parents=True, exist_ok=True)
    try:
        local = args.host == "localhost" or ipaddress.ip_address(args.host).is_loopback
    except ValueError:
        local = False
    ctx = Context(templates, results, local)
    remove_old_uploads(ctx.uploads)
    try:
        server = ThreadingHTTPServer((args.host, args.port), Handler)
    except OSError as error:
        raise lc.CompareError(f"端口 {args.port} 用不了，可能已经启动过一次了（{error}）") from error
    server.ctx = ctx
    url = f"http://127.0.0.1:{args.port}/"
    log.info("已启动。网页 %s，接口说明 %sapi。模板 %s，结果 %s。关掉这个窗口就停止。", url, url, templates, results)
    if args.open:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    return 0


# ---------------------------------------------------------------- folder watcher

def append_summary(outbox, video, result):
    """One row per board in 汇总.csv, so a spreadsheet can filter by board or result."""
    sheet = outbox / "汇总.csv"
    new = not sheet.exists()
    when = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if not result.get("ok"):
        rows = [["", "error", result.get("error"), ""]]
    elif "boards" in result:
        rows = [[f"{b['n']}号", b["verdict"], "；".join(b["reasons"]), b.get("report", "")]
                for b in result["boards"] if b["verdict"] != "standard"]
        if result.get("error"):
            rows.insert(0, ["", "error", result["error"], result["report"]])
    else:
        rows = [[result["test"].rpartition("#")[2] + "号", result["verdict"], "；".join(result["problems"]),
                 result["report"]]]
    with open(sheet, "a", newline="", encoding="utf-8-sig" if new else "utf-8") as f:
        writer = csv.writer(f)
        if new:
            writer.writerow(["时间", "视频", "板", "结果", "原因", "报告"])
        writer.writerows([when, video.name, *row] for row in rows)


def watch(args):
    panel = lc.Panel.load(args.panel)
    opts = lc.settings(**{k: getattr(args, k) for k in lc.DEFAULTS})
    inbox, outbox = Path(args.inbox), Path(args.out)
    inbox.mkdir(parents=True, exist_ok=True)
    outbox.mkdir(parents=True, exist_ok=True)
    fixed_ref = lc.parse_spec(args.ref) if args.ref else None
    every = str(args.test_board).lower() == "all"
    sizes = {}
    log.info("正在监视 %s。新视频放进去就会比对，结果在 %s。关掉这个窗口就停止。", inbox, outbox)
    try:
        while True:
            for video in sorted(inbox.iterdir()):
                target = outbox / video.stem
                if (video.suffix.lower() not in VIDEO_TYPES or not video.is_file()
                        or (target / "result.json").exists() or (target / "error.json").exists()):
                    continue
                size = video.stat().st_size
                if sizes.get(video) != size:  # still being copied: look again next round
                    sizes[video] = size
                    continue
                log.info("比对 %s", video.name)
                ref = fixed_ref or lc.parse_spec(f"{video}#{args.ref_board}")
                try:
                    if every:
                        result = lc.run_batch(panel, ref, video, target, opts, args.boards)
                    else:
                        result = lc.run_compare(panel, ref, lc.parse_spec(f"{video}#{args.test_board}"), target, opts)
                except Exception as error:  # one bad video must not stop the watcher
                    if not isinstance(error, lc.CompareError):
                        log.exception("内部错误")
                    result = {"ok": False, "error": str(error)}
                    target.mkdir(parents=True, exist_ok=True)
                    (target / "error.json").write_text(json.dumps(result, ensure_ascii=False), encoding="utf-8")
                append_summary(outbox, video, result)
            time.sleep(args.interval)
    except KeyboardInterrupt:
        return 0


# ---------------------------------------------------------------- interface description

def api_page():
    rows = "".join(f"<tr><td><code>{html.escape(k)}</code></td><td>{v}</td></tr>" for k, v in (
        ("verdict", "总结果：pass、warn、fail、error"), ("counts", "各种结果的板数"),
        ("boards", "每块板一项：n 板号，verdict 结果（标准板是 standard），reasons 中文原因，report 这块板的报告"),
        ("found / expected", "画面里找到的板数、应有的板数"), ("error", "板数不对等整体问题，没有时为 null"),
        ("text", "结果.txt 的内容"), ("excel", "结果.xlsx 的路径"), ("report / picture", "总报告和 编号.png 的路径")))
    return f"""<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1"><title>显示板比对接口</title>
<style>{lc.REPORT_CSS}
pre {{ background: var(--card); border: 1px solid var(--line); border-radius: 8px; padding: 10px 14px;
      overflow-x: auto; font: 13px/1.5 Consolas, "Courier New", monospace; }}
h2 {{ font-size: 16px; margin: 24px 0 8px; }} table {{ border-collapse: collapse; background: var(--card); }}
td {{ border: 1px solid var(--line); padding: 6px 10px; vertical-align: top; }}</style></head><body><main>
<h1>显示板比对接口</h1>
<p>本机地址 <code>http://127.0.0.1:8765</code>，只有这台电脑能调用。要让局域网里其他电脑调用，
用 <code>--host 0.0.0.0</code> 启动，并在防火墙里放行 8765 端口。所有请求和返回都是 UTF-8 的 JSON。</p>

<h2>比对画面里的每一块板：POST /api/compare</h2>
<p>板号从 1 开始，按看书的顺序数：从上到下一行一行，每行从左到右。结果文件夹里的 编号.png 把号码画在每块板上。</p>
<pre>{{
  "template": "默认",               模板名，就是 templates 文件夹里的 默认.json
  "ref":  "D:/录像/标准.mp4#1",      标准板：视频路径#板号
  "test": "D:/录像/被测.mp4#all",    #all：比对这个视频里的每一块板
  "boards": 10,                    可选：画面里应有几块板（含标准板）。数目不对时 verdict 是 error
  "out":  "D:/结果/0001",           可选：结果放在哪里。不写时放在 results 文件夹
  "settings": {{"de_limit": 6}}       可选：阈值，名字同命令行参数（de_limit dl_limit spot_limit …）
                                   相机不固定、画面在晃时可加 "track_every_frame": true，每一帧都重新找板
}}</pre>
<p>标准板也在被测视频里时，ref 和 test 写同一个视频，例如 <code>"ref": "D:/录像/1.mp4#1"</code>、
<code>"test": "D:/录像/1.mp4#all"</code>。标准板不参加判断，文本里写成“1号 标准”。</p>
<p>返回里的 <code>text</code> 就是 结果.txt 的内容，一块板一行：</p>
<pre>1号 标准
2号 pass
3号 fail 段 26 该亮没亮
4号 warn 段 1 颜色或亮度偏差
合计 3 块：1 pass，1 warn，1 fail</pre>
<p>每行是 板号、结果、原因，用空格隔开。结果是 pass 合格、warn 需复核、fail 不合格、error 这块板出错。
总结果 <code>verdict</code>：板数不对时是 error，有一块 fail 或 error 就是 fail，否则有 warn 就是 warn，否则是 pass。</p>
<table>{rows}</table>
<p>只比一块板时，test 写 <code>视频路径#板号</code>，返回里没有 boards 和 text，而是这块板的每个状态
（<code>states</code>）。出错时返回 <code>{{"ok": false, "error": "原因"}}</code> 和 HTTP 400。同一时间只做一个比对，后来的请求排队。</p>
<p>结果文件夹里有 结果.xlsx、结果.txt（UTF-8）、编号.png、report.html、result.json（同上面的返回），每块板还有自己的文件夹（如 3号），
里面是这块板的报告、states.csv、segments.csv 和每个状态的图片。</p>
<p>结果.xlsx 用 Excel 或 WPS 打开，有四页：汇总（每块板一行，可以筛选，“打开”链到这块板的报告）、编号图、
状态明细（每块板的每个状态）、段明细（每个状态每一段的颜色 Lab 和亮度差）。只比一块板时也有 结果.xlsx，只是没有编号图。</p>

<h2>模板</h2>
<p>在 <a href="/">网页</a> 里标好标准板的四个角、点“开始比对”时，会自动存成模板，名字在“模板名”里改。也可以调用
<code>POST /api/templates</code>：<code>{{"name": "默认", "video": "D:/录像/标准.mp4", "frame": 60,
"quad": [[x,y],[x,y],[x,y],[x,y]]}}</code>，四个角的顺序是左上、右上、右下、左下。返回 <code>boards</code>
（画面里找到几块板）和 <code>ref_board</code>（标出的是几号板）。
<code>GET /api/templates</code> 列出已有模板，<code>GET /api/health</code> 检查服务是否在运行。</p>

<h2>调用例子</h2>
<pre>Windows 命令行（request.json 里放上面的 JSON，存成 UTF-8）：
curl -H "Content-Type: application/json" -d @request.json http://127.0.0.1:8765/api/compare

Python：
import json, urllib.request
body = json.dumps({{"template": "默认", "ref": "D:/录像/1.mp4#1", "test": "D:/录像/1.mp4#all"}}).encode()
req = urllib.request.Request("http://127.0.0.1:8765/api/compare", body, {{"Content-Type": "application/json"}})
result = json.load(urllib.request.urlopen(req, timeout=600))
print(result["text"])

C#：
var http = new HttpClient {{ Timeout = TimeSpan.FromMinutes(10) }};
var body = new StringContent(json, Encoding.UTF8, "application/json");
var reply = await http.PostAsync("http://127.0.0.1:8765/api/compare", body);
string result = await reply.Content.ReadAsStringAsync();</pre>

<h2>不开服务也能用</h2>
<pre>命令行，打印 结果.txt 的内容（系统编码，中文 Windows 是 GBK）：
compare.bat --panel templates\\默认.json --ref D:\\录像\\1.mp4#1 --test D:\\录像\\1.mp4#all --boards 10 --out D:\\结果\\0001
加 --json 时改为打印 JSON（中文写成 \\uXXXX，任何编码下都不会乱码）。
退出码：0 合格，1 不合格，3 需复核，2 出错

监视文件夹：把新视频放进“待测”文件夹就自动比对每一块板，每个视频一个结果文件夹，每块板记一行到 汇总.csv。
默认标准板是每个新视频里的 1号；标准板在单独的视频里时，加 --ref D:\\录像\\标准.mp4#1：
watch.bat --boards 10</pre>
</main></body></html>"""
