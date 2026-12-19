"""The local web page, the HTTP interface and the production watcher of led_compare.

Start them with `led_compare.py serve`, or only the watcher with `led_compare.py watch`. The interface
description for other software is at http://127.0.0.1:8765/api while the service runs.
"""

import base64
import contextlib
import html
import io
import ipaddress
import json
import logging
import logging.handlers
import mimetypes
import os
import shutil
import subprocess
import sys
import threading
import time
import urllib.request
import uuid
import webbrowser
import zipfile
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

import cv2

import led_compare as lc
import led_excel

log = logging.getLogger("led_service")
# Windows reads file types from its registry, which may not know .xlsx.
mimetypes.add_type("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx")

HERE = Path(__file__).resolve().parent
PAGE = HERE / "page.html" if (HERE / "page.html").exists() else HERE / "显示板比对工具.html"  # page.html in the Windows package
VIDEO_TYPES = {".mp4", ".mov", ".m4v", ".avi", ".mkv", ".webm", ".3gp"}
MAX_UPLOAD = 4 << 30
RUN_LOCK = threading.Lock()  # one comparison at a time keeps memory use predictable
DONE, FAILED = "已比对", "出错"  # where the watcher moves a video after its comparison
SUMMARY = "当日汇总.xlsx"
OPENABLE = VIDEO_TYPES | {".xlsx", ".html", ".png", ".txt", ".csv", ".json"}  # never a program or a script
CREATE_NO_WINDOW = 0x08000000  # subprocess.CREATE_NO_WINDOW, which exists only on Windows
PICK_SECONDS = 600


# ---------------------------------------------------------------- requests

def template_file(templates, name):
    name = str(name).strip()
    if not name or any(c in name for c in '/\\:*?"<>|') or name.startswith("."):
        raise lc.CompareError(f"模板名不能用: {name!r}")
    return templates / f"{name}.json"


def list_templates(templates):
    return sorted(p.stem for p in templates.glob("*.json"))


def default_template(templates):
    names = list_templates(templates)
    return "默认" if "默认" in names else (names[0] if names else None)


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
    if not body.get("test"):
        raise lc.CompareError("缺少 test：视频路径#板号，或 视频路径#all")
    if not body.get("ref"):
        body = {**body, "ref": saved_standard(ctx.templates, body.get("template", "默认"))}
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
    out = Path(body["out"]) if body.get("out") else None
    if out and not ctx.local and not out.resolve().is_relative_to(ctx.results):
        raise lc.CompareError("局域网调用时，out 只能在结果文件夹里")
    opts = lc.settings(**body.get("settings", {}))
    with RUN_LOCK:
        results = ctx.results
        folder = out or new_run_folder(results, batch or test[0])
        try:
            if batch:
                result = lc.run_batch(panel, ref, batch, folder, opts, body.get("boards"))
            else:
                result = lc.run_compare(panel, ref, test, folder, opts)
        except Exception:
            if not out:  # the page shows the error, so a half-written folder would only confuse the day's list
                shutil.rmtree(folder, ignore_errors=True)
            raise
    if not out:
        ctx.watcher.add(folder, results, result)
    if folder.resolve().is_relative_to(results):
        base = results_url(folder.resolve().relative_to(results).as_posix())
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


def chosen_video(value):
    """The video path that a request names. Explorer's 'copy as path' adds quotes."""
    if not value:
        raise lc.CompareError("缺少 video")
    video = Path(str(value).strip().strip('"'))
    if video.suffix.lower() not in VIDEO_TYPES:
        raise lc.CompareError(f"{video.name} 不是视频。请选择一段视频。")
    if not video.is_file():
        raise lc.CompareError(f"找不到视频：{video}")
    return video


def image_url(image, kind=".jpg"):
    return f"data:image/{kind[1:].replace('jpg', 'jpeg')};base64," + base64.b64encode(cv2.imencode(kind, image)[1]).decode("ascii")


def frame_request(body, ctx):
    """One frame of a video, for marking the corners of the standard board's display on it. Without a frame
    number, a frame near the middle of the first 10 seconds."""
    video = chosen_video(body.get("video"))
    frames = lc.video_frames(video)
    last = max(frames - 1, 0)
    index = body["frame"] if "frame" in body else min(frames // 2, int(lc.video_fps(video) * 5))
    if isinstance(index, bool) or not str(index).strip().isdigit():
        raise lc.CompareError("frame 要是帧号，从 0 开始")
    index = min(int(index), last)
    frame = lc.read_frame(video, index)
    return {"ok": True, "image": image_url(frame), "width": frame.shape[1], "height": frame.shape[0],
            "frame": index, "frames": frames}


def boards_request(body, ctx):
    """The boards of a video, numbered as a comparison numbers them, so a person can say which one is the standard."""
    name = str(body.get("template") or "").strip()
    if not name:
        raise lc.CompareError("缺少 template")
    video, path = chosen_video(body.get("video")), template_file(ctx.templates, name)
    if not path.is_file():
        raise lc.CompareError(f"找不到模板“{name}”")
    panel = lc.Panel.load(path)
    frame, boards = standard_boards(panel, video)
    if not boards:
        raise lc.CompareError(f"{video.name} 里没有找到“{name}”这种板。请确认视频和模板选对了。")
    return {"ok": True, "boards": len(boards), "quads": board_quads(frame, panel, boards),
            "picture": image_url(lc.number_picture(frame, panel, dict(enumerate(boards))))}


def watch_request(body, ctx):
    ctx.watcher.update(body)
    return ctx.watcher.status()


def pick_request(body, ctx):
    return {"ok": True, "path": pick_folder(body.get("title") or "选择文件夹", body.get("start") or "")}


def pick_file_request(body, ctx):
    return {"ok": True, "path": pick_video(body.get("title") or "选择视频", body.get("start") or "")}


def standard_request(body, ctx):
    """Sets the standard of a template: a new standard video, or which of its boards is the standard."""
    name = str(body.get("template") or ctx.watcher.template_name() or "").strip()
    if not name:
        raise lc.CompareError("还没有模板。请先在“设置”里点“新建模板”。")
    if body.get("video"):
        save_standard_video(ctx.templates, name, body["video"])
    elif "board" in body:
        choose_standard_board(ctx.templates, name, body["board"])
    else:
        raise lc.CompareError("缺少 video 或 board")
    ctx.watcher.wake.set()
    return ctx.watcher.status()


def open_request(body, ctx):
    """Opens a file or folder of the results folder or the video folder on this computer."""
    text = str(body.get("path") or "").strip()
    if not text:
        raise lc.CompareError("缺少 path")
    path = Path(text)
    path = (path if path.is_absolute() else ctx.results / path).resolve()
    inbox = Path(ctx.watcher.settings["inbox"])
    if not any(path.is_relative_to(root) for root in (ctx.results, inbox)):
        raise lc.CompareError("只能打开结果文件夹和视频文件夹里的东西")
    if path in (ctx.results, inbox):
        path.mkdir(parents=True, exist_ok=True)
    if not path.exists():
        raise lc.CompareError(f"找不到 {path}")
    if path.is_file() and path.suffix.lower() not in OPENABLE:
        raise lc.CompareError(f"不能从网页打开 {path.name}")
    try:
        open_on_this_pc(path)
    except (OSError, subprocess.SubprocessError) as error:
        log.warning("打不开 %s：%s", path, error)
        raise lc.CompareError(f"打不开 {path.name}。这台电脑上可能没有能打开它的软件。") from error
    return {"ok": True}


def zip_folder(folder):
    data = io.BytesIO()
    with zipfile.ZipFile(data, "w", zipfile.ZIP_DEFLATED) as z:
        for path in sorted(folder.rglob("*")):
            if path.is_file():
                z.write(path, path.relative_to(folder).as_posix())
    return data.getvalue()


# ---------------------------------------------------------------- result folders and the day summary

def new_run_folder(results, video):
    """<results>/<YYYY-MM-DD>/<HHMMSS>_<video name>, made now. A second run in the same second gets _2."""
    now = datetime.now()
    stem = Path(video).stem[:60].rstrip(". ") or "video"  # Windows refuses a folder name ending in a dot
    base = results / f"{now:%Y-%m-%d}" / f"{now:%H%M%S}_{stem}"
    folder, n = base, 1
    while True:
        try:
            folder.mkdir(parents=True)
            return folder
        except FileExistsError:
            n += 1
            folder = base.with_name(f"{base.name}_{n}")


def results_url(*parts):
    return "/results/" + quote("/".join(parts))


def run_record(folder, results, result):
    """One run as the page and the day summary show it, from what run_batch, run_compare or the watcher wrote."""
    rel = folder.relative_to(results).as_posix()
    name = folder.name
    record = {"id": rel, "folder": rel, "time": f"{name[:2]}:{name[2:4]}:{name[4:6]}" if name[:6].isdigit() else "",
              "video": result.get("video", ""), "verdict": "error", "verdict_text": lc.BOARD_TEXT["error"],
              "counts": dict.fromkeys(("pass", "warn", "fail", "error"), 0), "found": None, "expected": None,
              "ref": result.get("ref"), "seconds": result.get("seconds"), "error": result.get("error"), "boards": [],
              "report_url": None,
              "excel_url": None, "picture_url": None, "zip_url": None, "text_url": None, "text": "", "frame_size": None}
    if not result.get("ok"):
        return record
    if "boards" in result:
        boards = [{"n": b["n"], "verdict": b["verdict"], "verdict_text": b["verdict_text"], "reasons": b["reasons"],
                   "report_url": results_url(rel, f"{b['n']}号", "report.html") if b.get("report") else None,
                   **({"quad": b["quad"]} if b.get("quad") else {})}
                  for b in result["boards"]]
        record.update(video=result["test"], counts=result["counts"], found=result["found"],
                      expected=result["expected"], text=result["text"], picture_url=results_url(rel, "编号.png"),
                      text_url=results_url(rel, "结果.txt"), frame_size=result.get("frame_size"))
    else:  # run_compare: one board, whose report is the run's own
        video, _, n = result["test"].rpartition("#")
        boards = [{"n": int(n), "verdict": result["verdict"], "verdict_text": lc.BOARD_TEXT[result["verdict"]],
                   "reasons": result["problems"], "report_url": results_url(rel, "report.html")}]
        record["counts"][result["verdict"]] = 1
        record.update(video=video, text=" ".join([f"{n}号", result["verdict"], "；".join(result["problems"])]).rstrip())
    record.update(verdict=result["verdict"], verdict_text=lc.BOARD_TEXT[result["verdict"]], boards=boards,
                  report_url=results_url(rel, "report.html"), excel_url=results_url(rel, "结果.xlsx"),
                  zip_url=results_url(rel) + ".zip")
    return record


def load_runs(day, results):
    """The runs kept in one day folder, oldest first. A folder without result.json or error.json is still running."""
    runs = []
    for folder in sorted(p for p in day.iterdir() if p.is_dir()) if day.is_dir() else []:
        for file in (folder / "result.json", folder / "error.json"):
            if file.is_file():
                try:
                    runs.append(run_record(folder, results, json.loads(file.read_text(encoding="utf-8"))))
                except (OSError, ValueError, KeyError, TypeError, AttributeError) as error:
                    log.warning("读不了 %s：%s", file, error)
                break
    return runs


def day_link(url):
    """'/results/2026-12-10/093015_a/3号/report.html' -> '093015_a/3号/report.html', relative to the day folder."""
    return unquote(url).split("/", 3)[3]


def write_day_summary(day, runs):
    """当日汇总.xlsx: one row per video, and one row per board on the second sheet. Raises PermissionError
    while Excel has the workbook open on Windows."""
    tested = [(r, b) for r in runs for b in r["boards"] if b["verdict"] != "standard"]
    counts = {k: sum(b["verdict"] == k for _, b in tested) for k in ("pass", "warn", "fail", "error")}
    total = f"{len(tested)} 块：{counts['pass']} 合格，{counts['warn']} 需复核，{counts['fail']} 不合格"
    total += f"，{counts['error']} 出错" if counts["error"] else ""
    failed = sum(not r["boards"] for r in runs)

    videos = led_excel.Sheet("汇总", widths=(10, 32, 10, 8, 8, 8, 8, 8, 48, 8, 8))
    videos.add(["显示板比对当日汇总"], "title")
    videos.add(["日期", day.name], styles={0: "label"})
    videos.add(["视频", f"{len(runs)} 段" + (f"，{failed} 段出错" if failed else "")], styles={0: "label"})
    videos.add(["被测板", total], styles={0: "label"})
    videos.add([])
    head = videos.add(["时间", "视频", "总结果", "板数", "合格", "需复核", "不合格", "出错", "说明", "结果表", "报告"], "head")
    for r in runs:
        c = r["counts"]
        row = videos.add([r["time"], r["video"], r["verdict_text"], r["found"], c["pass"], c["warn"], c["fail"],
                          c["error"], r["error"], "打开" if r["excel_url"] else None, "打开" if r["report_url"] else None],
                         styles={2: lc.BOARD_STYLE[r["verdict"]], 8: "wrap", 9: "link", 10: "link"})
        for col, url in ((9, r["excel_url"]), (10, r["report_url"])):
            if url:
                videos.link(row, col, day_link(url))
    videos.freeze = head
    videos.table(head, head + len(runs), 11)

    boards = led_excel.Sheet("每块板", widths=(10, 32, 8, 10, 64, 8), freeze=1)
    boards.add(["时间", "视频", "板号", "结果", "原因", "报告"], "head")
    for r in runs:
        if not r["boards"]:
            boards.add([r["time"], r["video"], None, r["verdict_text"], r["error"]],
                       styles={3: lc.BOARD_STYLE[r["verdict"]], 4: "wrap"})
        for b in r["boards"]:
            if b["verdict"] == "standard":
                continue
            row = boards.add([r["time"], r["video"], f"{b['n']}号", b["verdict_text"], "；".join(b["reasons"]),
                              "打开" if b["report_url"] else None],
                             styles={3: lc.BOARD_STYLE[b["verdict"]], 4: "wrap", 5: "link"})
            if b["report_url"]:
                boards.link(row, 5, day_link(b["report_url"]))
    boards.table(1, len(boards.rows), 6)
    led_excel.write(day / SUMMARY, [videos, boards])


# ---------------------------------------------------------------- standard videos

STANDARD_KEYS = ("folder", "video", "boards", "board", "source")


def standard_folder(templates, name):
    """Where the standard video of a template is kept: next to the templates, never in the video folder,
    whose videos the watcher moves away."""
    return templates.parent / "standards" / template_file(templates, name).stem


def load_standard(templates, name):
    """The standard of the template `name`, or None when it has none. `board` counts from 1, and is None
    until the person chooses one of several boards."""
    try:
        saved = json.loads((standard_folder(templates, name) / "standard.json").read_text(encoding="utf-8"))
        standard = {**{k: saved[k] for k in STANDARD_KEYS}, "quads": saved.get("quads")}
        kept = standard_folder(templates, name) / standard["folder"]
        standard.update(path=kept / standard["video"], picture=kept / "编号.png", boards=int(standard["boards"]),
                        board=int(standard["board"]) if standard["board"] else None)
    except (lc.CompareError, OSError, ValueError, KeyError, TypeError):
        return None
    return standard if standard["path"].is_file() else None


def write_standard(templates, name, standard):
    lc.write_whole(standard_folder(templates, name) / "standard.json",
                   json.dumps({k: standard[k] for k in (*STANDARD_KEYS, "quads")}, ensure_ascii=False, indent=2))


def standard_boards(panel, video):
    """The first frame of a standard video and its boards, numbered as run_batch numbers them."""
    frame = lc.read_frame(video, 0)
    return frame, lc.find_boards(panel, *lc.frame_features(cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)))


def board_quads(frame, panel, boards):
    """The outline of each board on the standard's 编号.png, board 1 first."""
    outlines = lc.board_outlines(frame, panel, dict(enumerate(boards)))
    return [outlines[b] for b in range(len(boards))]


def save_standard_video(templates, name, source):
    """Copies the chosen video next to the templates, so the person may delete the original, and numbers its
    boards on 编号.png. With one board, that board is the standard. With more, the person chooses one next."""
    source = chosen_video(source)
    panel = lc.Panel.load(template_file(templates, name))
    folder = standard_folder(templates, name)
    kept = folder / uuid.uuid4().hex[:12]
    try:
        kept.mkdir(parents=True)
        shutil.copyfile(source, kept / source.name)
    except OSError as error:
        shutil.rmtree(kept, ignore_errors=True)
        raise lc.CompareError(f"标准视频存不进去：{error}") from error
    try:
        frame, boards = standard_boards(panel, kept / source.name)
        if not boards:
            raise lc.CompareError(f"{source.name} 里没有找到“{name}”这种板。请确认视频和模板选对了。")
        board = 1 if len(boards) == 1 else None
        lc.write_image(kept / "编号.png", lc.number_picture(frame, panel, dict(enumerate(boards)), 0 if board else None))
    except Exception:
        shutil.rmtree(kept, ignore_errors=True)
        raise
    write_standard(templates, name, {"folder": kept.name, "video": source.name, "boards": len(boards),
                                     "board": board, "source": str(source), "quads": board_quads(frame, panel, boards)})
    log.info("模板“%s”的标准视频：%s，找到 %d 块板", name, source, len(boards))
    remove_old_standards(folder, kept.name)


def choose_standard_board(templates, name, board):
    standard = load_standard(templates, name)
    if standard is None:
        raise lc.CompareError(f"“{name}”还没有标准视频")
    if isinstance(board, bool) or not str(board).strip().isdigit() or not 1 <= int(board) <= standard["boards"]:
        raise lc.CompareError(f"标准板要是 1 到 {standard['boards']} 号")
    panel = lc.Panel.load(template_file(templates, name))
    frame, boards = standard_boards(panel, standard["path"])
    standard.update(board=int(board), quads=board_quads(frame, panel, boards))
    lc.write_image(standard["picture"], lc.number_picture(frame, panel, dict(enumerate(boards)), standard["board"] - 1))
    write_standard(templates, name, standard)
    log.info("模板“%s”的标准板：%d 号", name, standard["board"])


def remove_old_standards(folder, keep):
    """Deletes the copies of earlier standard videos. While a comparison runs, they stay until the next change."""
    if not RUN_LOCK.acquire(blocking=False):
        return
    try:
        for path in folder.iterdir():
            if path.is_dir() and path.name != keep:
                shutil.rmtree(path, ignore_errors=True)
    finally:
        RUN_LOCK.release()


def saved_standard(templates, name):
    """'video path#board' of the standard saved for the template `name`."""
    standard = load_standard(templates, name)
    if standard is None:
        raise lc.CompareError(f"“{name}”还没有标准视频。请在“设置”里选一段。")
    if not standard["board"]:
        raise lc.CompareError(f"“{name}”的标准视频里有几块板。请在“设置”里选哪块是标准板。")
    return f"{standard['path']}#{standard['board']}"


def templates_view(ctx):
    """The templates, the one 设置 uses, and the standard video of each: its name, its boards and its standard board."""
    names = list_templates(ctx.templates)
    standards = {name: load_standard(ctx.templates, name) for name in names}
    return {"ok": True, "templates": names, "current": ctx.watcher.template_name(),
            "standards": {name: s and {k: s[k] for k in ("video", "boards", "board")} for name, s in standards.items()}}


def standard_view(templates, name):
    """The standard as the page shows it, or None."""
    standard = load_standard(templates, name) if name else None
    if standard is None:
        return None
    stamp = standard["picture"].stat().st_mtime_ns if standard["picture"].is_file() else 0
    url = "/standards/" + quote(f"{standard_folder(templates, name).name}/{standard['folder']}/编号.png")
    return {"video": standard["video"], "board": standard["board"], "boards": standard["boards"],
            "picture_url": f"{url}?v={stamp}", "quads": standard["quads"]}


# ---------------------------------------------------------------- production watcher

SETTING_KEYS = ("inbox", "outbox", "template", "running")  # an older settings.json also has ref_board and boards


def usable_folder(value, what):
    """A full folder path from the page, made when it is missing. Explorer's 'copy as path' adds quotes."""
    text = str(value or "").strip().strip('"').strip()
    if not text:
        raise lc.CompareError(f"请填写{what}")
    path = Path(text).expanduser()
    if not path.is_absolute():
        raise lc.CompareError(f"{what}要写完整的路径，例如 D:\\{what}")
    try:
        path.mkdir(parents=True, exist_ok=True)
    except OSError as error:
        raise lc.CompareError(f"{what}建不了：{path}。请检查路径。") from error
    if not path.is_dir():
        raise lc.CompareError(f"{what}不是一个文件夹：{path}")
    return str(path.resolve())


def whole_number(value, low, what):
    if isinstance(value, bool) or not str(value).strip().isdigit() or not low <= int(value) <= lc.MAX_BOARDS:
        raise lc.CompareError(f"{what}要是 {low} 到 {lc.MAX_BOARDS} 的整数")
    return int(value)


def checked_settings(settings, changes, templates):
    """`settings` with `changes`, each checked. Raises CompareError with a message for the page."""
    settings = dict(settings)
    for key, value in changes.items():
        if key not in SETTING_KEYS:
            raise lc.CompareError(f"不认识的设置：{key}")
        if key == "inbox":
            settings[key] = usable_folder(value, "视频文件夹")
        elif key == "outbox":
            settings[key] = usable_folder(value, "结果文件夹")
        elif key == "template":
            if not template_file(templates, value).is_file():
                raise lc.CompareError(f"找不到模板“{value}”")
            settings[key] = str(value).strip()
        elif not isinstance(value, bool):
            raise lc.CompareError("running 要是 true 或 false")
        else:
            settings[key] = value
    if Path(settings["inbox"]) == Path(settings["outbox"]):
        raise lc.CompareError("视频文件夹和结果文件夹不能是同一个文件夹")
    return settings


def load_settings(path, defaults):
    """The saved settings, with the defaults for anything missing or unreadable."""
    settings = dict(defaults)
    try:
        saved = json.loads(path.read_text(encoding="utf-8")) if path.is_file() else {}
        settings.update({k: saved[k] for k in SETTING_KEYS if k in saved})
        settings["running"] = settings["running"] is True
    except (OSError, ValueError, TypeError, AttributeError) as error:
        log.warning("设置文件 %s 读不了，改用默认设置：%s", path, error)
        settings = dict(defaults)
    return settings


def videos_in(folder):
    """The videos directly in `folder`. Its subfolders, such as 已比对 and 出错, are not looked at."""
    try:
        return [p for p in folder.iterdir()
                if p.suffix.lower() in VIDEO_TYPES and not p.name.startswith(".") and p.is_file()]
    except OSError:
        return []


def readable(path):
    """False while another program still writes the file: on Windows it cannot be opened then."""
    try:
        with open(path, "rb") as f:
            f.read(1)
        return True
    except OSError:
        return False


class Watcher:
    """Compares each new video in the video folder, one at a time, and keeps the runs of the day.

    The service runs it in a thread and the CLI `watch` in its main thread. A change of the settings
    applies from the next video on. The standard is the standard video saved for the template, so every
    board of a new video is judged. The CLI can fix it instead: `fixed_ref` (video, board from 0), or
    `ref_board`, the number of the standard board in each new video. `expected` is the CLI's --boards.
    """

    def __init__(self, settings, templates, save_to=None, opts=None, fixed_ref=None, ref_board=None, test_board="all",
                 expected=None, interval=2.0):
        self.settings, self.templates, self.save_to = settings, templates, save_to
        self.opts = opts or lc.settings()
        self.fixed_ref, self.ref_board, self.expected = fixed_ref, ref_board, expected
        self.test_board, self.interval = str(test_board).lower(), interval
        self.lock = threading.RLock()
        self.summary_lock = threading.Lock()  # two threads must not write one workbook at once
        self.wake = threading.Event()
        self.seen = {}  # video -> (size, time) at the last look
        self.unmoved = {}  # compared video -> the folder it could not be moved to yet
        self.pending = set()  # (day folder, results folder) whose summary could not be written
        self.current = None  # the video being compared
        self.progress = None  # how much of the current video is compared, from 0 to 1, when the comparison tells
        self.problem = None  # why the watcher cannot work now
        self.panel, self.panel_key = None, None
        self.day, self.runs = None, []
        self.refresh_day()

    @property
    def results(self):
        return Path(self.settings["outbox"])

    def template_name(self):
        return self.settings.get("template") or default_template(self.templates)

    def reference(self, video):
        """The standard for `video`: (video path, board from 0), or None while the template has no standard."""
        if self.fixed_ref:
            return self.fixed_ref
        if self.ref_board:
            return video, self.ref_board - 1
        standard = load_standard(self.templates, self.template_name()) if self.template_name() else None
        return (standard["path"], standard["board"] - 1) if standard and standard["board"] else None

    def refresh_day(self):
        """Starts a new list of runs at midnight, and when the results folder changes."""
        with self.lock:
            day = self.results / datetime.now().strftime("%Y-%m-%d")
            if day != self.day:
                self.day, self.runs = day, load_runs(day, self.results)

    def update(self, changes):
        with self.lock:
            self.settings = checked_settings(self.settings, changes, self.templates)
            self.problem = None
            self.refresh_day()
            self.pin_template()
            self.save()
        if changes:
            log.info("设置已改：%s", json.dumps(changes, ensure_ascii=False))
        self.wake.set()

    def pin_template(self):
        """Keeps the template in use by name, so a template made later, such as a new 默认, never takes its place unseen.

        True when it set the name now.
        """
        with self.lock:
            if self.settings.get("template") or not self.template_name():
                return False
            self.settings["template"] = self.template_name()
            return True

    def save(self):
        if self.save_to:
            self.save_to.parent.mkdir(parents=True, exist_ok=True)
            lc.write_whole(self.save_to, json.dumps(self.settings, ensure_ascii=False, indent=2))

    def status(self, after=None):
        """What the page shows. With `after` (a run id), only the runs newer than that run, and partial is true."""
        with self.lock:
            self.refresh_day()
            settings = {**self.settings, "template": self.template_name()}
            current, problem, runs, pending = self.current, self.problem, list(self.runs), bool(self.pending)
            progress = self.progress
            skip = set(self.unmoved) | {current}
        waiting = sum(p not in skip for p in videos_in(Path(settings["inbox"])))
        standard = standard_view(self.templates, settings["template"])
        if current:
            state, message = "working", f"正在比对 {current.name}"
            if not settings["running"]:
                message += "，比完这一段就停止"
            elif waiting:
                message += f"（还有 {waiting} 段在排队）"
        elif settings["template"] and not self.fixed_ref and not self.ref_board and not (standard and standard["board"]):
            # the videos wait in the video folder until the template has its standard
            state = "setup"
            message = f"先给“{settings['template']}”选一段标准视频" if not standard else "先选标准视频里哪块是标准板"
        elif not settings["running"]:
            state, message = "stopped", "已停止"
        elif problem:
            state, message = "error", problem
        elif waiting:  # a video counts as ready only after two looks show the same size and time
            state, message = "waiting", f"有 {waiting} 段视频正在拷进来，拷完就比对"
        else:
            state, message = "waiting", "正在等待新视频"
        tested = [b for r in runs for b in r["boards"] if b["verdict"] != "standard"]
        today = {"date": self.day.name, "videos": len(runs), "boards": len(tested),
                 **{k: sum(b["verdict"] == k for b in tested) for k in ("pass", "warn", "fail", "error")},
                 "videos_failed": sum(not r["boards"] for r in runs)}  # videos that could not be compared at all
        today["error"] += today["videos_failed"]
        ids = [r["id"] for r in runs]
        partial = after in ids
        if partial:
            runs = runs[ids.index(after) + 1:]
        return {"ok": True, "settings": settings, "standard": standard, "state": state, "message": message,
                "current": current.name if current else None, "waiting": waiting, "summary_pending": pending,
                "progress": None if current is None or progress is None else round(progress, 3),
                "today": today, "runs": runs[::-1], "partial": partial}

    def start(self):
        threading.Thread(target=self.loop, name="watcher", daemon=True).start()

    def loop(self):
        while True:
            try:
                worked = self.tick()
            except Exception:  # the watcher keeps going whatever one look meets
                log.exception("自动比对内部错误")
                worked = False
            if not worked:
                self.wake.wait(self.interval)
            self.wake.clear()

    def tick(self):
        """One look at the video folder. True after a comparison, so the next look comes at once."""
        self.retry_moves()
        self.retry_summaries()
        with self.lock:
            self.refresh_day()
            settings = dict(self.settings)
        inbox, outbox = Path(settings["inbox"]), Path(settings["outbox"])
        ready = self.scan(inbox)
        if not settings["running"]:
            return False
        if self.pin_template():
            self.save()
        try:
            for folder, what in ((inbox, "视频文件夹"), (outbox, "结果文件夹")):
                try:
                    folder.mkdir(parents=True, exist_ok=True)
                except OSError as error:
                    raise lc.CompareError(f"{what}用不了：{folder}。请检查路径，或重新选择{what}。") from error
            panel = self.load_panel()
        except lc.CompareError as error:
            self.set_problem(str(error))
            return False
        ref = self.reference(ready[0]) if ready else None
        if ref is None:  # nothing new, or no standard yet: the videos wait
            self.set_problem(None)
            return False
        return self.compare(ready[0], panel, ref, settings)

    def set_progress(self, share):
        with self.lock:
            self.progress = share

    def set_problem(self, message):
        with self.lock:
            if message and message != self.problem:
                log.warning("自动比对停住了：%s", message)
            self.problem = message

    def load_panel(self):
        name = self.template_name()
        if not name:
            raise lc.CompareError("还没有模板。请先在“设置”里点“新建模板”。")
        path = template_file(self.templates, name)
        if not path.is_file():
            raise lc.CompareError(f"找不到模板“{name}”。请在设置里另选一个模板。")
        key = (path, path.stat().st_mtime_ns)
        if key != self.panel_key:
            try:
                self.panel = lc.Panel.load(path)
            except (OSError, ValueError, KeyError, TypeError) as error:
                raise lc.CompareError(f"模板“{name}”打不开：{error}") from error
            self.panel_key = key
        return self.panel

    def scan(self, inbox):
        """The videos ready to compare, oldest first: same size and time as at the last look, and readable."""
        with self.lock:
            skip = set(self.unmoved)
        now = {}
        for path in videos_in(inbox):
            try:
                info = path.stat()
            except OSError:
                continue
            if path not in skip:
                now[path] = (info.st_size, info.st_mtime_ns)
        ready = [p for p, mark in now.items() if mark[0] and self.seen.get(p) == mark and readable(p)]
        self.seen = now
        return sorted(ready, key=lambda p: (now[p][1], p.name))

    def compare(self, video, panel, ref, settings):
        """Compares one video with the standard `ref`, keeps its run and moves the video away.

        False when the results folder cannot be written.
        """
        results = Path(settings["outbox"])
        with RUN_LOCK:
            with self.lock:
                self.current, self.progress = video, None
            log.info("比对 %s", video.name)
            try:
                folder = new_run_folder(results, video)
                try:
                    if self.test_board == "all":
                        result = lc.run_batch(panel, ref, video, folder, self.opts, self.expected,
                                              progress=self.set_progress)
                    else:
                        test = lc.parse_spec(f"{video}#{self.test_board}")
                        result = lc.run_compare(panel, ref, test, folder, self.opts)
                except Exception as error:  # one bad video must never stop the watcher
                    if isinstance(error, lc.CompareError):
                        log.warning("%s 出错：%s", video.name, error)
                        result = {"ok": False, "error": str(error)}
                    else:
                        log.exception("比对 %s 时内部错误", video.name)
                        result = {"ok": False, "error": "比对时出了内部错误，详细原因记在运行记录里", "detail": repr(error)}
                    result["video"] = video.name
                    lc.write_whole(folder / "error.json", json.dumps(result, ensure_ascii=False, indent=2))
            except OSError as error:
                self.set_problem(f"结果文件夹写不进去：{results}。请检查路径，或重新选择结果文件夹。")
                log.warning("结果文件夹写不进去：%s", error)
                return False
            finally:
                with self.lock:
                    self.current, self.progress = None, None
        self.set_problem(None)
        self.add(folder, results, result)
        self.move(video, DONE if result.get("ok") else FAILED)
        return True

    def add(self, folder, results, result):
        """Keeps a finished run and rewrites the summary of its day."""
        record = run_record(folder, results, result)
        with self.lock:
            self.refresh_day()
            if folder.parent == self.day:
                self.runs.append(record)
        self.write_summary(folder.parent, results)

    def write_summary(self, day, results):
        """Rewrites 当日汇总.xlsx of `day`. While Excel holds it open, it stays pending and is tried again later."""
        with self.summary_lock:
            with self.lock:
                runs = list(self.runs) if day == self.day else None
            try:
                if day.is_dir():
                    write_day_summary(day, load_runs(day, results) if runs is None else runs)
            except OSError as error:
                with self.lock:
                    if (day, results) not in self.pending:
                        log.warning("当日汇总表 %s 写不了：%s", day / SUMMARY, error)
                    self.pending.add((day, results))
                return
            with self.lock:
                self.pending.discard((day, results))

    def retry_summaries(self):
        with self.lock:
            pending = list(self.pending)
        for day, results in pending:
            self.write_summary(day, results)

    def move(self, video, kind):
        """Moves a compared video to <video folder>/<kind>/<date>/. A locked file is moved at a later look."""
        target = video.parent / kind / datetime.now().strftime("%Y-%m-%d") / video.name
        try:
            target.parent.mkdir(parents=True, exist_ok=True)
            n = 1
            while target.exists():
                n += 1
                target = target.with_name(f"{video.stem}_{n}{video.suffix}")
            video.rename(target)
        except OSError as error:
            with self.lock:
                if video not in self.unmoved:
                    log.warning("%s 移不到 %s（%s），稍后再试", video.name, kind, error)
                self.unmoved[video] = kind
            return
        with self.lock:
            self.unmoved.pop(video, None)
        log.info("%s 已移到 %s", video.name, target.parent)

    def retry_moves(self):
        with self.lock:
            unmoved = list(self.unmoved.items())
        for video, kind in unmoved:
            if video.exists():
                self.move(video, kind)
            else:
                with self.lock:
                    self.unmoved.pop(video, None)


# ---------------------------------------------------------------- this computer: folder dialog, opening files

def powershell_text(text):
    """A PowerShell string in single quotes. PowerShell also ends such a string at a curly single quote."""
    for mark in "'\u2018\u2019\u201a\u201b":
        text = text.replace(mark, mark * 2)
    return f"'{text}'"


def applescript_text(text):
    return '"' + text.replace("\\", "\\\\").replace('"', '\\"') + '"'


# The service runs in the background, so Windows does not let a window of it take the front from the browser.
# Joining the input of the front window's thread for a moment is the usual way to be allowed to.
BRING_TO_FRONT = """Add-Type -Namespace LedCompare -Name Front -MemberDefinition @'
[DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
[DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, IntPtr process);
[DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
[DllImport("user32.dll")] static extern bool AttachThreadInput(uint thread, uint to, bool attach);
[DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr window);
[DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr window);
public static void Bring(IntPtr window) {
    uint front = GetWindowThreadProcessId(GetForegroundWindow(), IntPtr.Zero), me = GetCurrentThreadId();
    bool joined = front != me && AttachThreadInput(me, front, true);
    BringWindowToTop(window);
    SetForegroundWindow(window);
    if (joined) AttachThreadInput(me, front, false);
}
'@"""


def windows_dialog_script(dialog, title, settings, result):
    """PowerShell that shows a Windows Forms dialog in front of the browser and writes the property `result` when
    the person presses OK.

    The dialog belongs to an invisible owner window that is shown, kept on top and brought to the front. A dialog
    takes the place of its owner, so it opens on top too, and the owner's taskbar button finds it if it is covered.
    """
    return "\n".join(["[Console]::OutputEncoding = [Text.Encoding]::UTF8",
                      "Add-Type -AssemblyName System.Windows.Forms",
                      BRING_TO_FRONT,
                      "[System.Windows.Forms.Application]::EnableVisualStyles()",
                      "$owner = New-Object System.Windows.Forms.Form -Property @{TopMost = $true; ShowInTaskbar = $true; "
                      f"Text = {title}; FormBorderStyle = 'None'; Opacity = 0; "
                      "StartPosition = 'CenterScreen'; Size = New-Object System.Drawing.Size(1, 1)}",
                      "$owner.Show()",
                      "[LedCompare.Front]::Bring($owner.Handle)",
                      f"$dialog = New-Object System.Windows.Forms.{dialog}",
                      *(f"$dialog.{key} = {value}" for key, value in settings),
                      "if ($dialog.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) "
                      f"{{ [Console]::Out.Write($dialog.{result}) }}",
                      "$owner.Dispose()"])


def ask_this_pc(windows_script, mac_script, cannot):
    """Shows a dialog of this computer. The chosen path, or None when the person cancels."""
    if sys.platform == "win32":
        # Base64 of UTF-16 keeps Chinese names intact whatever the code page of the console is.
        script = base64.b64encode(windows_script.encode("utf-16-le")).decode("ascii")
        command = ["powershell.exe", "-NoProfile", "-STA", "-EncodedCommand", script]
        try:
            done = subprocess.run(command, capture_output=True, timeout=PICK_SECONDS, creationflags=CREATE_NO_WINDOW)
        except subprocess.TimeoutExpired:
            return None
        except OSError as error:
            raise lc.CompareError(cannot) from error
        path = done.stdout.decode("utf-8", "replace").lstrip("\ufeff").strip()
        if done.returncode and not path:
            log.warning("选择窗口出错：%s", done.stderr.decode("mbcs" if os.name == "nt" else "utf-8", "replace"))
            raise lc.CompareError(cannot)
        return path or None
    if sys.platform == "darwin":
        try:
            done = subprocess.run(["osascript", "-e", mac_script], capture_output=True, timeout=PICK_SECONDS)
        except subprocess.TimeoutExpired:
            return None
        except OSError as error:
            raise lc.CompareError(cannot) from error
        if done.returncode:
            if b"-128" in done.stderr:  # the person pressed Cancel
                return None
            raise lc.CompareError(cannot)
        return done.stdout.decode("utf-8").strip() or None
    raise lc.CompareError(cannot)


def pick_folder(title, start):
    """Shows the folder dialog of this computer. The chosen folder, or None when the person cancels."""
    title, start = str(title)[:200], str(start)
    start = start if start and Path(start).is_dir() else ""
    settings = [("Description", powershell_text(title)), ("ShowNewFolderButton", "$true")]
    mac = f"POSIX path of (choose folder with prompt {applescript_text(title)}"
    if start:
        settings.append(("SelectedPath", powershell_text(start)))
        mac += f" default location (POSIX file {applescript_text(start)})"
    path = ask_this_pc(windows_dialog_script("FolderBrowserDialog", powershell_text(title), settings, "SelectedPath"), mac + ")",
                       "这台电脑弹不出选择文件夹的窗口。请把文件夹的路径复制下来，粘贴到输入框里。")
    return path.rstrip("/") or "/" if path and sys.platform == "darwin" else path


def pick_video(title, start):
    """Shows the open-file dialog of this computer for one video. The chosen file, or None when the person cancels."""
    title, start = str(title)[:200], str(start)
    start = start if start and Path(start).is_dir() else ""
    patterns = ";".join(f"*{suffix}" for suffix in sorted(VIDEO_TYPES))
    settings = [("Title", powershell_text(title)), ("Filter", powershell_text(f"视频|{patterns}"))]
    kinds = ", ".join(applescript_text(kind) for kind in ["public.movie", *sorted(s[1:] for s in VIDEO_TYPES)])
    mac = f"POSIX path of (choose file with prompt {applescript_text(title)} of type {{{kinds}}}"
    if start:
        settings.append(("InitialDirectory", powershell_text(start)))
        mac += f" default location (POSIX file {applescript_text(start)})"
    return ask_this_pc(windows_dialog_script("OpenFileDialog", powershell_text(title), settings, "FileName"), mac + ")",
                       "这台电脑弹不出选择文件的窗口。请重新启动显示板比对工具后再试。")


def open_on_this_pc(path):
    """Opens a file in its usual program, or a folder in the file manager."""
    if sys.platform == "win32":
        os.startfile(path)
    else:
        command = "open" if sys.platform == "darwin" else "xdg-open"
        subprocess.run([command, str(path)], check=True, capture_output=True, timeout=30)


# ---------------------------------------------------------------- HTTP

class Context:
    def __init__(self, templates, uploads, local, watcher):
        self.templates, self.uploads, self.local, self.watcher = templates, uploads, local, watcher

    @property
    def results(self):
        """The results folder of the settings: page runs and watcher runs go to the same place."""
        return self.watcher.results


class Handler(BaseHTTPRequestHandler):
    server_version = f"LedCompare/{lc.VERSION}"
    posts = {"/api/compare": compare_request, "/api/templates": template_request, "/api/watch": watch_request,
             "/api/pick-folder": pick_request, "/api/pick-file": pick_file_request, "/api/standard": standard_request,
             "/api/open": open_request, "/api/frame": frame_request, "/api/boards": boards_request}
    this_pc_only = {"/api/watch", "/api/pick-folder", "/api/pick-file", "/api/standard", "/api/open", "/api/frame"}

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

    def from_this_pc(self):
        """The watcher, the folder dialog and opening files act on this computer: only its own browser may use them."""
        try:
            address = ipaddress.ip_address(self.client_address[0])
            mapped = getattr(address, "ipv4_mapped", None)
            ok = address.is_loopback or bool(mapped and mapped.is_loopback)
        except ValueError:
            ok = False
        if not ok:
            self.send_json({"ok": False, "error": "只有这台电脑上的浏览器能用这个功能"}, 403)
        return ok

    def path_parts(self):
        url = urlparse(self.path)
        return unquote(url.path), parse_qs(url.query)

    def do_GET(self):
        if not self.trusted():
            return
        path, query = self.path_parts()
        if path in ("/", "/index.html"):
            return self.send_path(PAGE)
        if path == "/api":
            return self.send(200, api_page().encode("utf-8"), "text/html; charset=utf-8")
        if path == "/api/health":
            return self.send_json({"ok": True, "version": lc.VERSION})
        if path == "/api/templates":
            return self.send_json(templates_view(self.ctx))
        if path == "/api/watch":
            if self.from_this_pc():
                self.send_json(self.ctx.watcher.status(query.get("after", [None])[0]))
            return
        if path.startswith("/templates/") and path.endswith(".preview.png"):
            target = (self.ctx.templates / path[len("/templates/"):]).resolve()
            if target.parent != self.ctx.templates.resolve():
                return self.send_json({"ok": False, "error": "没有这个文件"}, 404)
            return self.send_path(target)
        if path.startswith("/standards/") and path.endswith(".png"):
            if not self.from_this_pc():
                return
            standards = (self.ctx.templates.parent / "standards").resolve()
            target = (standards / path[len("/standards/"):]).resolve()
            if not target.is_relative_to(standards):
                return self.send_json({"ok": False, "error": "没有这个文件"}, 404)
            return self.send_path(target)
        if path.startswith("/results/"):
            results = self.ctx.results
            target = (results / path[len("/results/"):]).resolve()
            if not target.is_relative_to(results) or target == results:
                return self.send_json({"ok": False, "error": "没有这个文件"}, 404)
            if target.suffix == ".zip" and target.with_suffix("").is_dir():
                return self.send(200, zip_folder(target.with_suffix("")), "application/zip")
            return self.send_path(target)
        return self.send_json({"ok": False, "error": "没有这个地址，接口说明见 /api"}, 404)

    def do_POST(self):
        if not self.trusted():
            return
        path, _ = self.path_parts()
        if path not in self.posts:
            return self.send_json({"ok": False, "error": "没有这个地址，接口说明见 /api"}, 404)
        if path in self.this_pc_only and not self.from_this_pc():
            return
        # A web page can only send JSON to another site after asking first, and this server never says yes.
        if not (self.headers.get("Content-Type") or "").startswith("application/json"):
            return self.send_json({"ok": False, "error": "请用 Content-Type: application/json"}, 415)
        try:
            length = int(self.headers.get("Content-Length") or 0)
            body = json.loads(self.rfile.read(length).decode("utf-8") or "{}")
            if not isinstance(body, dict):
                raise lc.CompareError("请求内容要是一个 JSON 对象")
            result = self.posts[path](body, self.ctx)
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


class Server(ThreadingHTTPServer):
    allow_reuse_address = sys.platform != "win32"  # on Windows the option lets a second copy share the port


def remove_old_uploads(folder, days=1):
    cutoff = time.time() - days * 86400
    for path in folder.glob("*") if folder.is_dir() else []:
        if path.stat().st_mtime < cutoff:
            shutil.rmtree(path) if path.is_dir() else path.unlink(missing_ok=True)


def already_running(port):
    """True when this tool answers on the port."""
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        with opener.open(f"http://127.0.0.1:{port}/api/health", timeout=3) as reply:
            return json.load(reply).get("ok") is True
    except (OSError, ValueError):
        return False


def log_to_file(folder):
    """运行记录.txt, at most 1 MB and three older ones, so a support person can read what happened."""
    try:
        folder.mkdir(parents=True, exist_ok=True)
        handler = logging.handlers.RotatingFileHandler(folder / "运行记录.txt", maxBytes=1 << 20, backupCount=3,
                                                       encoding="utf-8")
    except OSError as error:
        log.warning("运行记录写不了：%s", error)
        return
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s", "%Y-%m-%d %H:%M:%S"))
    logging.getLogger().addHandler(handler)


def serve(args):
    templates = Path(args.templates).resolve()
    base = templates.parent  # settings.json, uploads and logs sit next to the templates folder
    home = Path(args.home).resolve() if args.home else None
    url = f"http://127.0.0.1:{args.port}/"
    if sys.platform == "win32":
        import ctypes
        ctypes.windll.kernel32.SetConsoleTitleW("显示板比对工具（不要关闭这个窗口）")
    try:
        local = args.host == "localhost" or ipaddress.ip_address(args.host).is_loopback
    except ValueError:
        local = False
    try:
        server = Server((args.host, args.port), Handler)
    except OSError as error:
        if already_running(args.port):  # started twice, for example by a second double-click
            log.info("显示板比对工具已经在运行：%s", url)
            if args.open:
                webbrowser.open(url)
            return 0
        raise lc.CompareError(f"端口 {args.port} 被别的程序占用了（{error}）") from error
    log_to_file(base / "logs")
    templates.mkdir(parents=True, exist_ok=True)
    results = Path(args.results) if args.results else (home / "结果" if home else Path("results"))
    inbox = home / "待测视频" if home else Path("待测")
    defaults = {"inbox": str(inbox.resolve()), "outbox": str(results.resolve()), "template": default_template(templates),
                "running": False}
    watcher = Watcher(load_settings(base / "settings.json", defaults), templates, save_to=base / "settings.json")
    for folder in (watcher.settings["inbox"], watcher.settings["outbox"]):
        with contextlib.suppress(OSError):  # the watcher reports a folder it cannot use once it runs
            Path(folder).mkdir(parents=True, exist_ok=True)
    ctx = Context(templates, base / "uploads", local, watcher)
    remove_old_uploads(ctx.uploads)
    server.ctx = ctx
    log.info("已启动。网页 %s，接口说明 %sapi。视频文件夹 %s，结果文件夹 %s，模板 %s。关掉这个窗口就停止。",
             url, url, watcher.settings["inbox"], watcher.settings["outbox"], templates)
    if watcher.settings["running"]:
        log.info("自动比对上次没有停止，现在接着比对")
    watcher.start()
    if args.open:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    server.server_close()
    return 0


# ---------------------------------------------------------------- CLI watcher

def watch(args):
    home = Path(args.home).resolve() if args.home else None
    inbox = Path(args.inbox) if args.inbox else (home / "待测视频" if home else Path("待测"))
    outbox = Path(args.out) if args.out else (home / "结果" if home else Path("结果"))
    panel = Path(args.panel).resolve()
    lc.Panel.load(panel)  # a wrong template stops here, before any video waits for it
    if str(args.test_board).lower() != "all" and not str(args.test_board).isdigit():
        raise lc.CompareError("--test-board 要写 all 或板号")
    inbox.mkdir(parents=True, exist_ok=True)
    outbox.mkdir(parents=True, exist_ok=True)
    ref_board = whole_number(args.ref_board, 1, "标准板的号码")
    boards = None if args.boards is None else whole_number(args.boards, 2, "板数")
    if boards and ref_board > boards:
        raise lc.CompareError(f"标准板是 {ref_board} 号，板数至少要有 {ref_board} 块")
    settings = checked_settings({"inbox": str(inbox.resolve()), "outbox": str(outbox.resolve()), "template": panel.stem,
                                 "running": True}, {}, panel.parent)
    watcher = Watcher(settings, panel.parent, opts=lc.settings(**{k: getattr(args, k) for k in lc.DEFAULTS}),
                      fixed_ref=lc.parse_spec(args.ref) if args.ref else None, ref_board=None if args.ref else ref_board,
                      test_board=args.test_board, expected=boards, interval=args.interval)
    log.info("正在监视 %s。新视频放进去就会比对，结果在 %s。关掉这个窗口就停止。", inbox, outbox)
    try:
        watcher.loop()
    except KeyboardInterrupt:
        return 0


# ---------------------------------------------------------------- interface description

def api_page():
    rows = "".join(f"<tr><td><code>{html.escape(k)}</code></td><td>{v}</td></tr>" for k, v in (
        ("verdict", "总结果：pass、warn、fail、error"), ("counts", "各种结果的板数"),
        ("boards", "每块板一项：n 板号，verdict 结果（标准板是 standard），reasons 中文原因，report 这块板的报告"),
        ("found / expected", "画面里找到的板数、应有的板数"), ("error", "板数不对等整体问题，没有时为 null"),
        ("text", "结果.txt 的内容"), ("excel", "结果.xlsx 的路径"), ("report / picture", "总报告和 编号.png 的路径")))
    watch_rows = "".join(f"<tr><td><code>{html.escape(k)}</code></td><td>{v}</td></tr>" for k, v in (
        ("settings", "inbox 视频文件夹，outbox 结果文件夹，template 模板名，running 是否在自动比对"),
        ("standard", "这个模板的标准视频：video 视频名，boards 里面有几块板，board 标准板的号码（还没选时为 null），"
                     "picture_url 编号图；还没有标准视频时为 null"),
        ("state / message", "stopped 已停止，waiting 正在等待新视频，working 正在比对，setup 模板还没有标准视频或还没选标准板"
                            "（视频先等着），error 设置有问题；message 是给人看的中文"),
        ("current / waiting", "正在比对的视频名；视频文件夹里还没比对的视频段数"),
        ("progress", "正在比对的视频比完了多少，0 到 1；没有在比对时为 null"),
        ("summary_pending", "true：当日汇总.xlsx 正被 Excel 打开，关掉后自动更新"),
        ("today", "date 日期，videos 视频段数，boards 被测板块数，pass / warn / fail / error 各种结果的板数"
                  "（error 也算上整段比对不了的视频），videos_failed 整段比对不了的视频段数"),
        ("runs", "今天的每段视频，新的在前：id、time 时间、video 视频名、folder 结果文件夹里的位置、verdict、counts、"
                 "found、expected、ref 标准、seconds、error、boards（n、verdict、verdict_text、reasons、report_url）、"
                 "report_url、excel_url、picture_url、zip_url、text"),
        ("partial", "加 ?after=上次最新一段的 id 时只返回更新的视频，这时为 true")))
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
  "ref":  "D:/录像/标准.mp4#1",      可选，标准板：视频路径#板号。不写时用这个模板在“设置”里的标准视频
  "test": "D:/录像/被测.mp4#all",    #all：比对这个视频里的每一块板
  "boards": 10,                    可选：画面里应有几块板（含标准板）。数目不对时 verdict 是 error
  "out":  "D:/结果/0001",           可选：结果放在哪里。不写时放在 结果文件夹\\日期\\时间_视频名，并记进当日汇总表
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

<h2>结果放在哪里</h2>
<p>不写 out 时，每次比对的结果放在 <code>结果文件夹\\日期\\时间_视频名</code>，例如 <code>D:\\结果\\2026-12-10\\093015_1号线\\</code>。
里面有 结果.xlsx、结果.txt（UTF-8）、编号.png、report.html、result.json（同上面的返回，最后写，看到它就说明其他文件都写好了），
每块板还有自己的文件夹（如 3号），里面是这块板的报告、states.csv、segments.csv 和每个状态的图片。</p>
<p>结果.xlsx 用 Excel 或 WPS 打开，有四页：汇总（每块板一行，可以筛选，“打开”链到这块板的报告）、编号图、
状态明细（每块板的每个状态）、段明细（每个状态每一段的颜色 Lab 和亮度差）。只比一块板时也有 结果.xlsx，只是没有编号图。</p>
<p>每个日期文件夹里还有 当日汇总.xlsx，每比完一段视频就更新：“汇总”页每段视频一行，“每块板”页每块板一行，
“打开”链到这段视频的 结果.xlsx 和报告。链接是相对路径，所以要在结果文件夹里打开，或者把整个日期文件夹一起拷走。
Excel 开着这个表时更新不了，关掉后会自动补上。</p>

<h2>自动比对：/api/watch</h2>
<p>把视频放进视频文件夹，就会按放进去的先后一段一段比对。比完的视频移到 <code>视频文件夹\\已比对\\日期</code>，
比对不了的移到 <code>视频文件夹\\出错\\日期</code>，它的结果文件夹里有 error.json 写着原因。
每段视频里的每一块板都和模板的标准视频里的标准板比。模板还没有标准视频时，视频在视频文件夹里等着。
标准视频要和被测视频用同一台相机、同样的灯光和位置录。
设置存在 templates 旁边的 settings.json，改了以后从下一段视频开始用。自动比对开着时关掉程序，下次启动会接着比对。</p>
<p><code>GET /api/watch</code> 返回状态：</p>
<table>{watch_rows}</table>
<p><code>POST /api/watch</code> 改设置，只写要改的项，例如 <code>{{"template": "默认"}}</code>，开始和停止用
<code>{{"running": true}}</code>、<code>{{"running": false}}</code>。返回和 GET 一样；设置不对时返回
<code>{{"ok": false, "error": "原因"}}</code>。</p>
<p><code>POST /api/pick-folder</code> <code>{{"title": "选择视频文件夹", "start": "D:\\\\待测视频"}}</code>：在这台电脑上弹出选择文件夹的窗口，
返回 <code>{{"ok": true, "path": "D:\\\\待测视频"}}</code>，取消时 path 是 null。
<code>POST /api/pick-file</code> <code>{{"title": "选择标准视频"}}</code> 一样，弹出的是选择视频的窗口。</p>
<p><code>POST /api/standard</code> <code>{{"video": "D:\\\\录像\\\\标准.mp4"}}</code>：把这段视频存成当前模板的标准视频
（拷到 templates 旁边的 standards 文件夹，原来的视频可以删掉），找出里面的板并画出编号图。只有一块板时它就是标准板；
有几块板时再用 <code>{{"board": 3}}</code> 选标准板。可以加 <code>"template"</code> 给别的模板设。返回和 GET /api/watch 一样。</p>
<p><code>POST /api/open</code> <code>{{"path": "2026-12-10/当日汇总.xlsx"}}</code>：在这台电脑上打开结果文件夹或视频文件夹里的文件或文件夹，
不是完整路径时从结果文件夹算起。</p>
<p>这几个接口只有这台电脑上的程序能调用，局域网里的其他电脑不行。</p>

<h2>模板</h2>
<p>在 <a href="/">网页</a> 的“设置”里点“新建模板”，在标准视频的画面上点标准板显示屏的四个角，再点“保存模板”。也可以调用
<code>POST /api/templates</code>：<code>{{"name": "默认", "video": "D:/录像/标准.mp4", "frame": 60,
"quad": [[x,y],[x,y],[x,y],[x,y]]}}</code>，四个角的顺序是左上、右上、右下、左下。返回 <code>boards</code>
（画面里找到几块板）和 <code>ref_board</code>（标出的是几号板）。
同名的模板会被替换。</p>
<p><code>GET /api/templates</code> 列出已有模板：<code>templates</code> 模板名，<code>current</code> “设置”里选的模板，
<code>standards</code> 每个模板的标准视频（video 视频名，boards 板数，board 标准板的号码；没有标准视频时为 null）。
<code>GET /api/health</code> 检查服务是否在运行。</p>
<p><code>POST /api/boards</code> <code>{{"template": "默认", "video": "D:/录像/1.mp4"}}</code>：找出视频第一帧里的板，
返回 <code>boards</code> 板数、<code>quads</code> 每块板的四个角（占画面宽和高的比例，1 号在前）和 <code>picture</code>
（编号图，data:image/jpeg 地址）。号码和比对时一样，可以用来选 <code>"ref": "D:/录像/1.mp4#3"</code>。</p>
<p><code>POST /api/frame</code> <code>{{"video": "D:/录像/标准.mp4", "frame": 60}}</code>：视频的一帧，用来标四个角。
返回 <code>image</code>（data:image/jpeg 地址）、<code>width</code>、<code>height</code>、<code>frame</code> 帧号和 <code>frames</code> 总帧数。
不写 frame 时取前 10 秒中间的一帧。只有这台电脑上的程序能调用。</p>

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

只开自动比对、不开网页：把新视频放进“待测”文件夹就自动比对每一块板，结果和 当日汇总.xlsx 在“结果”文件夹，
比完的视频移到 待测\\已比对。默认标准板是每个新视频里的 1号；标准板在单独的视频里时，加 --ref D:\\录像\\标准.mp4#1：
watch.bat --boards 10</pre>
</main></body></html>"""
