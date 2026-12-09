#!/usr/bin/env python3
"""LED 显示板视频比对工具。

把被测板的录像和标准录像（或同一画面里的标准板）逐个状态比对：
  1. 亮段是否正确：自动找出显示屏上的每一段，逐段判断亮灭，
     列出该亮没亮和不该亮却亮了的段号。
  2. 亮度和颜色：每个亮段算 Lab 均值，给出亮度差 ΔL、色差 ΔE2000，并检查段内局部偏暗。
  3. 导出每个状态的校正图片、差异图、段编号图、CSV、result.json 和一页 HTML 报告。

第一步，做一次模板：给出标准录像某一帧上显示屏的四个角（左上 右上 右下 左下）。
也可以在 serve 打开的网页里点四个角保存模板。
  python led_compare.py setup 标准.mp4 --frame 60 --quad "142,197 560,262 528,491 103,423" --out templates/默认.json

第二步，比对。视频名后面的 #N 表示画面里第几块板（从上到下，从 0 开始）：
  python led_compare.py compare --panel templates/默认.json --ref 标准.mp4#0 --test 被测.mp4#0 --out 结果 --json
  同一画面里上面是标准板、下面是被测板：
  python led_compare.py compare --panel templates/默认.json --ref 视频.mp4#0 --test 视频.mp4#1 --out 结果

给其他软件自动调用：
  python led_compare.py serve     本机网页（自动比对、单次比对）和 HTTP 接口，接口说明见 http://127.0.0.1:8765/api
  python led_compare.py watch --panel templates/默认.json --in 待测 --out 结果
                                  监视文件夹：新视频一放进来就自动比对

compare 的退出码：0 合格，1 不合格，3 需复核，2 出错。加 --json 时把结果以 JSON 打印到标准输出。

手持拍摄也可以用：工具会逐帧跟踪电路板，把显示屏校正成同一个正视图。
要比较亮度和颜色，请固定相机、锁定曝光和白平衡，并让白色段不过曝。
"""

import argparse
import base64
import contextlib
import csv
import ctypes
import functools
import html
import json
import logging
import math
import os
import queue
import shutil
import sys
import tempfile
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

os.environ.setdefault("OPENCV_LOG_LEVEL", "ERROR")  # OpenCV and FFmpeg notes in English only confuse the reader
os.environ.setdefault("OPENCV_FFMPEG_LOGLEVEL", "-8")
import cv2  # noqa: E402  (reads the two settings above when it loads)
import numpy as np  # noqa: E402

import led_excel  # noqa: E402

log = logging.getLogger("led_compare")

VERSION = "1.1"
LIT, DARK, HIDDEN = 1, 0, -1  # HIDDEN: lamp glare covers a colour segment, so lit or dark cannot be told

SIFT = cv2.SIFT_create(nfeatures=6000)
MATCHER = cv2.BFMatcher(cv2.NORM_L2)
MAX_BOARDS = 40  # the most boards looked for in one picture

DEFAULTS = {"lit_threshold": 240, "min_gap": 10.0, "min_segment_area": 30, "min_frames": 3,
            "min_state_seconds": 0.2, "de_limit": 6.0, "dl_limit": 8.0, "spot_limit": 15.0,
            "track_every_frame": False}
EXIT_CODES = {"pass": 0, "fail": 1, "error": 2, "warn": 3}


class CompareError(Exception):
    """A problem the person can fix, such as a wrong path. The message is shown as it is."""


def settings(**changes):
    unknown = sorted(set(changes) - set(DEFAULTS))
    if unknown:
        raise CompareError(f"不认识的设置: {', '.join(unknown)}")
    return argparse.Namespace(**{**DEFAULTS, **changes})


# ---------------------------------------------------------------- files

def capture(name):
    cap = cv2.VideoCapture(name, cv2.CAP_FFMPEG)  # FFmpeg also reads the H.265 videos of most phones
    return cap if cap.isOpened() else cv2.VideoCapture(name)


def plain_copy(path):
    """A copy of the video at a path without Chinese characters."""
    for folder in (tempfile.gettempdir(), os.environ.get("PUBLIC", "")):
        if folder and folder.isascii() and os.access(folder, os.W_OK):
            handle, name = tempfile.mkstemp(suffix=path.suffix if path.suffix.isascii() else ".mp4", dir=folder)
            os.close(handle)
            shutil.copyfile(path, name)
            return Path(name)
    raise CompareError(f"无法打开视频: {path}。请把视频放到只有英文和数字的文件夹里再试。")


def short_name(path):
    """The old 8.3 form of `path` on Windows, such as C:\\VIDEOS~1\\A~1.MP4. None when it is not plain ASCII."""
    if os.name != "nt":
        return None
    buffer = ctypes.create_unicode_buffer(32768)
    size = ctypes.windll.kernel32.GetShortPathNameW(str(path), buffer, len(buffer))
    return buffer.value if 0 < size < len(buffer) and buffer.value.isascii() else None


@contextlib.contextmanager
def open_video(path):
    """OpenCV on Windows can fail on a path with Chinese characters. Then it reads the video by its short
    name, and when the drive keeps no short names, a copy with a plain name."""
    path = Path(path)
    if not path.is_file():
        raise CompareError(f"找不到视频: {path}")
    cap, copy = capture(str(path)), None
    if not cap.isOpened() and not str(path).isascii():
        short = short_name(path)
        if short:
            cap = capture(short)
        if not cap.isOpened():
            copy = plain_copy(path)
            cap = capture(str(copy))
    try:
        if not cap.isOpened():
            raise CompareError(f"无法打开视频: {path}")
        yield cap
    finally:
        cap.release()
        if copy is not None:
            copy.unlink(missing_ok=True)


def iter_frames(path):
    with open_video(path) as cap:
        while True:
            ok, frame = cap.read()
            if not ok:
                return
            yield frame


@contextlib.contextmanager
def frames_ahead(path, depth=4):
    """The frames of a video, decoded on another thread while the caller works on the current frame."""
    ready, stop, end = queue.Queue(depth), threading.Event(), object()

    def offer(item):
        """Hands an item to the caller. False when the caller stopped reading."""
        while not stop.is_set():
            try:
                ready.put(item, timeout=0.1)
                return True
            except queue.Full:
                pass
        return False

    def decode():
        try:
            for frame in iter_frames(path):
                if not offer(frame):
                    return
        except Exception as error:  # noqa: BLE001  (handed to the caller, who raises it)
            offer(error)
        else:
            offer(end)

    def frames():
        while (item := ready.get()) is not end:
            if isinstance(item, Exception):
                raise item
            yield item

    worker = threading.Thread(target=decode, daemon=True)
    worker.start()
    try:
        yield frames()
    finally:
        stop.set()
        worker.join()


def video_fps(path):
    with open_video(path) as cap:
        return cap.get(cv2.CAP_PROP_FPS) or 30.0


def read_frame(path, index):
    for i, frame in enumerate(iter_frames(path)):
        if i == index:
            return frame
    raise CompareError(f"{Path(path).name} 没有第 {index} 帧")


def read_image(path):
    """cv2.imread cannot open a path with Chinese characters on Windows, so decode the bytes."""
    path = Path(path)
    if not path.is_file():
        raise CompareError(f"找不到图片: {path}")
    return cv2.imdecode(np.frombuffer(path.read_bytes(), np.uint8), cv2.IMREAD_COLOR)


def write_image(path, image):
    """cv2.imwrite cannot write to a path with Chinese characters on Windows, so encode the bytes."""
    Path(path).write_bytes(cv2.imencode(".png", image)[1].tobytes())


def write_whole(path, text):
    """Writes `text` through a temporary file, so a program that waits for `path` never reads half of it."""
    path = Path(path)
    temporary = path.with_name(f".{path.name}.tmp")
    temporary.write_text(text, encoding="utf-8")
    os.replace(temporary, path)


def write_kept_image(path, holder):
    """Writes holder["image"] and keeps its PNG bytes: a picture of the standard is encoded once for all boards."""
    if "png" not in holder:
        holder["png"] = cv2.imencode(".png", holder["image"])[1].tobytes()
    Path(path).write_bytes(holder["png"])


def parse_spec(spec):
    """'video.mp4#2' -> (Path('video.mp4'), 1). People count boards from 1 (1号), the code from 0.

    No number means board 1.
    """
    path, _, board = str(spec).rpartition("#")
    if not path or not board.isdigit():
        return Path(spec), 0
    if int(board) < 1:
        raise CompareError(f"板号从 1 开始: {spec}")
    return Path(path), int(board) - 1


def parse_quad(text):
    """'x,y x,y x,y x,y' -> four [x, y] corners."""
    try:
        quad = [[float(v) for v in point.split(",")] for point in text.split()]
    except ValueError:
        quad = []
    if len(quad) != 4 or any(len(p) != 2 for p in quad):
        raise CompareError("四个角的格式是 'x,y x,y x,y x,y'，顺序为左上 右上 右下 左下")
    return quad


# ---------------------------------------------------------------- panel template

class Panel:
    """The display quad marked on the reference anchor frame, plus the features used to find it."""

    def __init__(self, anchor, quad):
        if len(quad) != 4:
            raise CompareError("需要 4 个角：左上 右上 右下 左下")
        self.anchor = anchor
        self.quad = np.float32(quad)
        tl, tr, br, bl = self.quad
        width = round((np.linalg.norm(tr - tl) + np.linalg.norm(br - bl)) / 2)
        height = round((np.linalg.norm(bl - tl) + np.linalg.norm(br - tr)) / 2)
        self.size = (int(width), int(height))
        canon = np.float32([[0, 0], [width, 0], [width, height], [0, height]])
        self.to_canon = cv2.getPerspectiveTransform(self.quad, canon)

        # Track on the display plus the circuit board around it: the board does not change between states.
        w, h = self.size
        grown = np.float32([[-0.10 * w, -0.12 * h], [1.35 * w, -0.12 * h],
                            [1.35 * w, 1.12 * h], [-0.10 * w, 1.12 * h]])
        self.region = cv2.perspectiveTransform(grown[None], np.linalg.inv(self.to_canon))[0]
        mask = np.zeros(anchor.shape[:2], np.uint8)
        cv2.fillPoly(mask, [self.region.astype(np.int32)], 255)
        kps, self.des = SIFT.detectAndCompute(cv2.cvtColor(anchor, cv2.COLOR_BGR2GRAY), mask)
        self.pts = np.float32([k.pt for k in kps])
        self.kp_size = np.float32([k.size for k in kps])
        self.kp_angle = np.float32([k.angle for k in kps])
        if len(self.pts) < 30:
            raise CompareError("显示屏周围特征太少，请把四个角标在电路板清晰的位置。")
        self.patches = BoardPatches(cv2.cvtColor(anchor, cv2.COLOR_BGR2GRAY), self.region)

    @classmethod
    def load(cls, json_path):
        """A template from setup: the anchor frame is inside the file, or next to it in older templates."""
        json_path = Path(json_path)
        if not json_path.is_file():
            raise CompareError(f"找不到模板: {json_path}")
        cfg = json.loads(json_path.read_text(encoding="utf-8"))
        if "anchor_png" in cfg:
            anchor = cv2.imdecode(np.frombuffer(base64.b64decode(cfg["anchor_png"]), np.uint8), cv2.IMREAD_COLOR)
        else:
            anchor = read_image(json_path.parent / cfg["anchor_image"])
        if anchor is None:
            raise CompareError(f"模板 {json_path.name} 里的标定画面打不开")
        return cls(anchor, cfg["quad"])

    def project(self, H):
        """Region outline in a frame, for a homography from anchor coordinates to that frame."""
        return cv2.perspectiveTransform(self.region[None], H)[0]


# ---------------------------------------------------------------- finding and following the board

def frame_features(gray):
    """SIFT points of a whole frame: place, descriptor, size and turn. A big frame gets more points."""
    sift = SIFT if gray.size <= 1_800_000 else cv2.SIFT_create(nfeatures=gray.size // 300)
    kps, des = sift.detectAndCompute(gray, None)
    return (np.float32([k.pt for k in kps]).reshape(-1, 2), des,
            np.float32([k.size for k in kps]), np.float32([k.angle for k in kps]))


def plausible(panel, H):
    if H is None:
        return False
    outline = panel.project(H)
    area = cv2.contourArea(outline)
    ref_area = cv2.contourArea(panel.region)
    return cv2.isContourConvex(outline.astype(np.int32)) and 0.3 < area / ref_area < 3.0


def densest(points, reach):
    """The middle of the thickest heap of points, counted in cells of size `reach`."""
    cells, counts = np.unique(np.floor(points / reach).astype(int), axis=0, return_counts=True)
    table = {tuple(c): n for c, n in zip(cells.tolist(), counts)}
    best = max(table, key=lambda c: sum(table.get((c[0] + dx, c[1] + dy), 0) for dx in (-1, 0, 1) for dy in (-1, 0, 1)))
    centre = (np.array(best) + 0.5) * reach
    return np.median(points[np.linalg.norm(points - centre, axis=1) < 1.5 * reach], axis=0)


def find_boards(panel, pts, des, size, angle):
    """Find every copy of the board in a frame, in reading order (by rows, then left to right).

    Each point that matches the template votes for where its board's centre is, from its place, size
    and turn. The votes of one board fall in one heap, so each heap is one board, however many there are.
    """
    if des is None or len(pts) < 10:
        return []
    good = [knn[0] for knn in MATCHER.knnMatch(des, panel.des, k=2)
            if len(knn) == 2 and knn[0].distance < 0.8 * knn[1].distance]
    if len(good) < 30:
        return []
    q, t = np.array([m.queryIdx for m in good]), np.array([m.trainIdx for m in good])
    src, dst = panel.pts[t], pts[q]
    scale = float(np.median(size[q] / panel.kp_size[t]))
    turn = np.radians(np.median((angle[q] - panel.kp_angle[t] + 180) % 360 - 180))
    rotate = np.array([[np.cos(turn), -np.sin(turn)], [np.sin(turn), np.cos(turn)]])
    votes = dst + scale * (panel.region.mean(axis=0) - src) @ rotate.T
    reach = 0.25 * scale * np.ptp(panel.region, axis=0).min()
    mask = np.zeros((int(dst[:, 1].max()) + 2, int(dst[:, 0].max()) + 2), np.uint8)
    xs, ys = dst.astype(int).T
    alive, explained, found = np.ones(len(good), bool), np.zeros(len(good), bool), []
    for _ in range(2):
        while alive.sum() >= 25 and len(found) < MAX_BOARDS:
            heap = alive & (np.linalg.norm(votes - densest(votes[alive], reach), axis=1) < 2 * reach)
            if heap.sum() < 25:
                break
            alive &= ~heap
            H, inliers = cv2.findHomography(src[heap], dst[heap], cv2.RANSAC, 4.0, maxIters=2000)
            if H is None or inliers.sum() < 25 or not plausible(panel, H):
                continue
            found.append(H)
            explained[np.flatnonzero(heap)[inliers.ravel() > 0]] = True
            mask[:] = 0
            cv2.fillPoly(mask, [panel.project(H).astype(np.int32)], 1)
            on_board = mask[ys, xs] == 1
            alive &= ~on_board
            explained |= on_board
        # A heap between two near boards also takes votes of the other board, which is then missed.
        # So a second pass looks again at the votes that no found board explains.
        alive = ~explained
    centers = [panel.project(H).mean(axis=0) for H in found]
    rows = max(panel.size[1] * scale * 0.5, 1)
    order = sorted(range(len(found)), key=lambda i: (round(centers[i][1] / rows), centers[i][0]))
    return [found[i] for i in order]


# A hand-held camera moves the board up to about 12 pixels between two frames.
PATCH, SEARCH, WIDE_SEARCH = 5, 14, 30
STILL = 0.1  # pixels: a fixed camera measures about 0.02, a hand-held phone almost always more


def peak_offset(left, centre, right):
    """Sub-pixel position of a peak, from the scores on each side of it."""
    bend = left - 2 * centre + right
    return 0.0 if bend >= 0 else 0.5 * (left - right) / bend


class BoardPatches:
    """Small patches of the board around the display, cut from the template frame.

    Matching them in a frame places the board exactly where the template's corners say. Each frame
    is matched with the template, so errors do not add up. This is about ten times faster than
    finding the board again with SIFT in each frame.
    """

    def __init__(self, gray, outline):
        mask = np.zeros(gray.shape, np.uint8)
        cv2.fillPoly(mask, [outline.astype(np.int32)], 255)
        corners = cv2.goodFeaturesToTrack(gray, 220, 0.01, 10, mask=mask)
        h, w = gray.shape
        points = [] if corners is None else [(int(round(x)), int(round(y))) for x, y in corners.reshape(-1, 2)]
        self.points = [(x, y) for x, y in points if PATCH <= x < w - PATCH and PATCH <= y < h - PATCH]
        self.patches = [gray[y - PATCH:y + PATCH + 1, x - PATCH:x + PATCH + 1].copy() for x, y in self.points]
        if len(self.points) < 30:
            raise CompareError("显示屏周围特征太少，请把四个角标在电路板清晰的位置。")
        xs, ys = zip(*self.points)
        margin = PATCH + WIDE_SEARCH + 1
        self.box = (min(xs) - margin, min(ys) - margin, max(xs) + margin + 1, max(ys) + margin + 1)

    def locate(self, gray, guess, search, count=None):
        """Template-to-frame homography, searching `search` pixels around the guess."""
        x0, y0, x1, y1 = self.box
        to_frame = guess @ np.array([[1, 0, x0], [0, 1, y0], [0, 0, 1]], np.float64)
        crop = cv2.warpPerspective(gray, to_frame, (x1 - x0, y1 - y0), flags=cv2.INTER_LINEAR | cv2.WARP_INVERSE_MAP)
        src, dst, reach = [], [], PATCH + search
        for (x, y), patch in zip(self.points[:count], self.patches[:count]):
            cx, cy = x - x0, y - y0
            score = cv2.matchTemplate(crop[cy - reach:cy + reach + 1, cx - reach:cx + reach + 1], patch,
                                      cv2.TM_CCOEFF_NORMED)
            _, best, _, (bx, by) = cv2.minMaxLoc(score)
            if best < 0.8:
                continue
            dx = bx + (peak_offset(score[by, bx - 1], best, score[by, bx + 1]) if 0 < bx < 2 * search else 0)
            dy = by + (peak_offset(score[by - 1, bx], best, score[by + 1, bx]) if 0 < by < 2 * search else 0)
            src.append((x, y))
            dst.append((x + dx - search, y + dy - search))
        if len(src) < 15:
            return None
        dst = cv2.perspectiveTransform(np.float32(dst)[None], guess)[0]
        H, inliers = cv2.findHomography(np.float32(src), dst, cv2.RANSAC, 2.5)
        return H if H is not None and inliers.sum() >= 15 else None

    def follow(self, gray, guess):
        """Template-to-frame homography near the guess, or None when the board is not there."""
        near = self.locate(gray, guess, SEARCH)
        if near is None:
            near = self.locate(gray, guess, WIDE_SEARCH, 60)  # the strongest corners first
        if near is None:
            return None
        fine = self.locate(gray, near, 2)
        return near if fine is None else fine


def nearest_board(panel, found, near):
    """The found board at the place of `near` (a homography), or None when no board is that close."""
    if near is None or not found:
        return None
    centre = panel.project(near).mean(axis=0)
    gaps = [np.linalg.norm(panel.project(H).mean(axis=0) - centre) for H in found]
    k = int(np.argmin(gaps))
    return found[k] if gaps[k] < 0.5 * np.ptp(panel.region, axis=0).max() else None


def even_dft_size(n):
    """The largest size up to n that phaseCorrelate does not pad. Padded to an odd size, it reports half a pixel."""
    while n > 32 and (n % 2 or cv2.getOptimalDFTSize(n) != n):
        n -= 1
    return n


class Stillness:
    """Tells if the camera moved since the frame where every board was last placed.

    A fixed camera, as in a test box, then needs no search for each board in each frame. The check
    compares the circuit board around the first and the last board with that frame. All displays are
    covered first, because their segments turn on and off.
    """

    def __init__(self, panel, frame, places):
        self.areas = []
        for b in {min(places), max(places)}:
            outline = panel.project(places[b])
            x0, y0 = np.maximum(np.floor(outline.min(axis=0)).astype(int), 0)
            x1, y1 = np.minimum(np.ceil(outline.max(axis=0)).astype(int), frame.shape[1::-1])
            x1, y1 = x0 + even_dft_size(x1 - x0), y0 + even_dft_size(y1 - y0)
            if x1 - x0 < 32 or y1 - y0 < 32:
                continue
            cover = np.zeros((y1 - y0, x1 - x0), np.uint8)
            for H in places.values():
                cv2.fillPoly(cover, [(cv2.perspectiveTransform(panel.quad[None], H)[0] - (x0, y0)).astype(np.int32)], 1)
            cover = cv2.dilate(cover, ellipse(13)) > 0
            if cover.mean() > 0.9:
                continue
            box = (slice(y0, y1), slice(x0, x1))
            window = cv2.createHanningWindow((x1 - x0, y1 - y0), cv2.CV_32F)
            # phaseCorrelate applies a window in place to its inputs, so each picture gets the window here.
            self.areas.append((box, cover, window, self.covered(frame[box], cover) * window))

    @staticmethod
    def covered(crop, cover):
        crop = np.float32(cv2.cvtColor(crop, cv2.COLOR_BGR2GRAY))
        crop[cover] = crop[~cover].mean()
        return crop

    def start(self, frame, pool):
        """Checks each area on `pool`. Returns a function that tells if the camera stayed still."""
        moved = [pool.submit(self.moved, frame, area) for area in self.areas]
        return lambda: not any(m.result() for m in moved)

    @classmethod
    def moved(cls, frame, area):
        """True when the area shifted more than STILL pixels or no longer looks like the base."""
        box, cover, window, base = area
        (dx, dy), response = cv2.phaseCorrelate(base, cls.covered(frame[box], cover) * window)
        return response < 0.5 or math.hypot(dx, dy) > STILL


def rectify_video(panel, path, boards=None, strict=True, homes=None, steady=True):
    """Front views of the display for each board, one per frame (None where it was not found).

    Boards are numbered in reading order on the first frame, and boards=None follows all of them.
    The video is read once for all boards. `homes`, when given, gets each board's place in the
    first frame where it was found. With `steady`, frames where the camera did not move reuse the
    last places instead of a new search.
    """
    views, last, known, warps, still, kept = None, {}, {}, {}, None, 0
    with frames_ahead(path) as frames, ThreadPoolExecutor(min(os.cpu_count() or 4, 8)) as pool:
        for frame in frames:
            if still is not None:
                # Cut the boards out while the camera check runs. A moved frame drops these cuts.
                is_still = still.start(frame, pool)
                cut = [pool.submit(cv2.warpPerspective, frame, warps[b], panel.size, flags=cv2.INTER_LINEAR)
                       for b in boards]
                if is_still():
                    kept += 1
                    for b, view in zip(boards, cut):
                        views[b].append(view.result())
                    continue
                for view in cut:
                    view.cancel()
            gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
            found = None
            if views is None:
                found = find_boards(panel, *frame_features(gray))
                if boards is None:
                    if not found:
                        raise CompareError(f"{Path(path).name} 第一帧里没有找到电路板")
                    boards = list(range(len(found)))
                views, last = {b: [] for b in boards}, dict.fromkeys(boards)
                known = {b: found[b] for b in boards if b < len(found)}

            def follow(b):
                H = panel.patches.follow(gray, last[b]) if last[b] is not None else None
                return H if plausible(panel, H) else None

            def find_again(b):
                # Lost or first frame: find the boards roughly with SIFT, then place this one exactly.
                rough = (nearest_board(panel, found, known[b]) if b in known
                         else found[b] if len(found) > b else None)
                H = None if rough is None else panel.patches.follow(gray, rough)
                return rough if H is None or not plausible(panel, H) else H

            # Each board is placed on its own, so the boards are placed side by side.
            where = dict(zip(boards, pool.map(follow, boards)))
            lost = [b for b in boards if where[b] is None]
            if lost:
                if found is None:
                    found = find_boards(panel, *frame_features(gray))
                where.update(zip(lost, pool.map(find_again, lost)))
            for b in boards:
                H = last[b] = where[b]
                if H is not None:
                    known[b] = H
                    if homes is not None:
                        homes.setdefault(b, H)
                    warps[b] = panel.to_canon @ np.linalg.inv(H)
            cut = {b: pool.submit(cv2.warpPerspective, frame, warps[b], panel.size, flags=cv2.INTER_LINEAR)
                   for b in boards if last[b] is not None}
            for b in boards:
                views[b].append(cut[b].result() if b in cut else None)
            placed = all(last[b] is not None for b in boards)
            still = Stillness(panel, frame, last) if placed and steady else None
            if still is not None and not still.areas:  # nothing to compare: search every frame
                still = None
    if views is None:
        raise CompareError(f"{Path(path).name} 里没有画面")
    log.info("%s: %d 帧画面没有动，沿用上一帧的位置", Path(path).name, kept)
    for b in boards:
        seen = sum(v is not None for v in views[b])
        log.info("%s#%d: 跟踪到 %d/%d 帧", Path(path).name, b + 1, seen, len(views[b]))
        if seen == 0 and strict:
            raise CompareError(f"{Path(path).name} 里没有找到 {b + 1} 号板")
    return views


# ---------------------------------------------------------------- segments

def ellipse(size):
    return cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (size, size))


def fill_holes(mask):
    contours, _ = cv2.findContours(mask.astype(np.uint8), cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    filled = np.zeros(mask.shape, np.uint8)
    cv2.drawContours(filled, contours, -1, 1, -1)
    return filled > 0


def find_segments(views, args):
    """Find each segment on the reference panel.

    An unlit segment still shows as a grey shape on the black panel, so the darkest look of each
    pixel over the whole video draws the segment layout. Gaps between segments are thin dark lines.
    """
    darkest = np.percentile(np.stack([v.max(axis=2) for v in views if v is not None]), 10, axis=0)
    darkest = darkest.astype(np.uint8)
    raised = cv2.subtract(darkest, cv2.morphologyEx(darkest, cv2.MORPH_OPEN, ellipse(41)))
    gaps = cv2.subtract(cv2.morphologyEx(darkest, cv2.MORPH_CLOSE, ellipse(7)), darkest)
    mask = cv2.morphologyEx(((raised > 30) & (gaps < 20)).astype(np.uint8), cv2.MORPH_OPEN, ellipse(3))

    count, labels, stats, _ = cv2.connectedComponentsWithStats(mask, connectivity=4)
    h, w = mask.shape
    parts = []
    for k in range(1, count):
        x, y, bw, bh, area = stats[k]
        touches_edge = x == 0 or y == 0 or x + bw >= w or y + bh >= h
        if area >= args.min_segment_area and not touches_edge:
            parts.append(labels == k)

    # Letters inside an icon outline (STOP, the phone) light with the icon: keep them as one segment.
    filled = [fill_holes(p) for p in parts]
    owner = list(range(len(parts)))
    for i, part in enumerate(parts):
        for j, outline in enumerate(filled):
            if i != j and part.sum() < parts[j].sum() and (outline & part).sum() >= 0.9 * part.sum():
                owner[i] = j
                break
    groups = {}
    for i in range(len(parts)):
        root = i
        while owner[root] != root:
            root = owner[root]
        groups.setdefault(root, []).append(parts[i])
    return [np.logical_or.reduce(members) for members in groups.values()], darkest


def merge_together(segments, bits, valid):
    """Join a small piece to the segment next to it when both always light together, such as letters in an icon."""
    seen = bits[valid]
    toggles = [0.02 < (seen[:, s] == LIT).mean() < 0.98 for s in range(len(segments))]
    grown = [cv2.dilate(seg.astype(np.uint8), ellipse(9)) > 0 for seg in segments]
    area = [int(seg.sum()) for seg in segments]
    parent = list(range(len(segments)))

    def root(i):
        while parent[i] != i:
            i = parent[i]
        return i

    for i in range(len(segments)):
        for j in range(i + 1, len(segments)):
            small_inside = min(area[i], area[j]) <= 0.2 * max(area[i], area[j])
            if (small_inside and toggles[i] and toggles[j] and (grown[i] & segments[j]).any()
                    and agreement(seen[:, i], seen[:, j]) >= 0.98):
                parent[root(j)] = root(i)
    groups = {}
    for i, seg in enumerate(segments):
        groups.setdefault(root(i), []).append(seg)
    merged = [np.logical_or.reduce(members) for members in groups.values()]

    def reading_order(seg):
        ys, xs = np.nonzero(seg)
        return (round(xs.mean() / 60), ys.mean())

    return sorted(merged, key=reading_order)


def segment_cores(segments):
    """Segment pixels away from the edges, where a small alignment error does not matter."""
    cores = []
    for seg in segments:
        core = cv2.erode(seg.astype(np.uint8), ellipse(3)) > 0
        cores.append(core if core.sum() >= 10 else seg)
    return cores


def measure(views, cores):
    """Median brightness (brightest channel) and median saturation of each segment in each frame."""
    value = np.full((len(views), len(cores)), np.nan)
    saturation = np.full((len(views), len(cores)), np.nan)
    seen = [t for t, view in enumerate(views) if view is not None]
    pixels = [np.flatnonzero(core) for core in cores]
    for first in range(0, len(seen), 64):  # 64 frames at a time keeps memory small
        frames = seen[first:first + 64]
        hsv = np.stack([cv2.cvtColor(views[t], cv2.COLOR_BGR2HSV).reshape(-1, 3) for t in frames])
        for s, index in enumerate(pixels):
            core = hsv[:, index]
            value[frames, s] = np.median(core[..., 2], axis=1)
            saturation[frames, s] = np.median(core[..., 1], axis=1)
    return value, saturation


def brightness_cuts(value, fallback, args):
    """Per segment, cut between the dark and the lit values at the widest empty gap.

    The camera exposure moves both levels, so each video gets its own cut. A segment that never
    changes has no gap: it keeps the fallback cut (a dead segment stays dark this way).
    """
    cuts = []
    for s in range(value.shape[1]):
        v = np.sort(value[:, s][~np.isnan(value[:, s])])
        cut = fallback[s]
        if len(v) > 1:
            gaps, mids = np.diff(v), (v[1:] + v[:-1]) / 2
            gaps = np.where((mids >= 180) & (mids <= 250), gaps, -1)
            best = int(np.argmax(gaps))
            if gaps[best] >= args.min_gap:
                cut = mids[best]
        cuts.append(cut)
    return np.array(cuts)


def colour_cuts(value, saturation, cuts):
    """A segment that lights in colour must also be saturated: lamp glare on it is white."""
    out = np.zeros(value.shape[1])
    for s in range(value.shape[1]):
        bright = value[:, s] >= cuts[s]
        if bright.sum() >= 3:
            lit_saturation = np.percentile(saturation[bright, s], 75)
            if lit_saturation >= 80:
                out[s] = 0.3 * lit_saturation
    return out


def lit_bits(value, saturation, cuts, colour):
    """LIT, DARK or HIDDEN for each frame and segment, with one-frame flicker removed.

    A colour segment that is bright but white is under lamp glare: its state is HIDDEN.
    """
    bright = value >= cuts
    bits = np.where(bright & (saturation >= colour), LIT, DARK).astype(np.int8)
    bits[bright & (colour > 0) & (saturation < colour)] = HIDDEN
    valid = ~np.isnan(value[:, 0])
    smooth = bits.copy()
    for t in range(1, len(bits) - 1):
        if valid[t - 1] and valid[t + 1]:
            around = bits[t - 1]
            flicker = (around == bits[t + 1]) & (around != HIDDEN) & (bits[t] != HIDDEN)
            smooth[t][flicker] = around[flicker]
    return smooth, valid


def agreement(a, b):
    known = (a != HIDDEN) & (b != HIDDEN)
    return float((a[known] == b[known]).mean()) if known.any() else 1.0


def same_pattern(a, b):
    known = (a != HIDDEN) & (b != HIDDEN)
    return bool((a[known] == b[known]).all())


def summary(lit, dark):
    """Majority state per segment over a group of frames; HIDDEN when glare covered it in every frame."""
    return np.where(lit + dark == 0, HIDDEN, np.where(lit > dark, LIT, DARK)).astype(np.int8)


# ---------------------------------------------------------------- states

@functools.cache
def sort_network(n):
    """Pairs to compare and swap that sort n values (Batcher's odd-even merge sort)."""
    size = 1 << max(n - 1, 0).bit_length()
    pairs, p = [], 1
    while p < size:
        k = p
        while k >= 1:
            for j in range(k % p, size - k, 2 * k):
                for i in range(min(k, size - j - k)):
                    if (i + j) // (2 * p) == (i + j + k) // (2 * p) and i + j + k < n:
                        pairs.append((i + j, i + j + k))
            k //= 2
        p *= 2
    return tuple(pairs)


def median_image(images):
    """np.median(np.stack(images), axis=0).astype(np.uint8), about ten times faster for the few frames of a state."""
    rows = list(images)
    for a, b in sort_network(len(rows)):
        rows[a], rows[b] = np.minimum(rows[a], rows[b]), np.maximum(rows[a], rows[b])
    k = len(rows) // 2
    if len(rows) % 2:
        return rows[k].copy()
    return ((rows[k - 1].astype(np.uint16) + rows[k]) // 2).astype(np.uint8)


def split_states(views, bits, valid, fps, args):
    """Group frames that light the same segments. Short groups are the moments between two states."""
    def add(group, t):
        group["frames"].append(t)
        group["lit"] += bits[t] == LIT
        group["dark"] += bits[t] == DARK
        group["bits"] = summary(group["lit"], group["dark"])

    def new_group():
        k = bits.shape[1]
        return {"frames": [], "lit": np.zeros(k, int), "dark": np.zeros(k, int)}

    groups, current = [], None
    for t in range(len(views)):
        if not valid[t]:
            current = None
            continue
        if current is None or not same_pattern(bits[t], current["bits"]):
            current = new_group()
            groups.append(current)
        add(current, t)
    groups = [g for g in groups if len(g["frames"]) >= args.min_frames]

    merged = []
    for g in groups:
        prev = merged[-1] if merged else None
        if (prev is not None and same_pattern(g["bits"], prev["bits"])
                and g["frames"][0] - prev["frames"][-1] <= args.min_frames):
            for t in g["frames"]:
                add(prev, t)
        else:
            merged.append(g)

    states = []
    for g in merged:
        frames = g["frames"][1:-1] if len(g["frames"]) >= 5 else g["frames"]
        clear = [t for t in frames if not (bits[t] == HIDDEN).any()]
        frames = clear if len(clear) >= 3 else frames
        mid = len(frames) // 2
        frames = frames[max(0, mid - 7): mid + 8]
        image = median_image(views[t] for t in frames)
        states.append({"bits": g["bits"], "image": image,
                       "start": g["frames"][0] / fps, "end": (g["frames"][-1] + 1) / fps})
    return states


def mean_view(views):
    stack = [cv2.cvtColor(v, cv2.COLOR_BGR2GRAY).astype(np.float32) for v in views if v is not None]
    return np.mean(stack, axis=0).astype(np.float32)


def fine_align(ref_mean, test_views):
    """Small affine correction from the test front view to the reference front view (`ref_mean`, see mean_view)."""
    warp = np.eye(2, 3, dtype=np.float32)
    try:
        criteria = (cv2.TERM_CRITERIA_EPS | cv2.TERM_CRITERIA_COUNT, 200, 1e-5)
        _, warp = cv2.findTransformECC(ref_mean, mean_view(test_views), warp,
                                       cv2.MOTION_AFFINE, criteria, None, 5)
    except cv2.error:
        log.warning("精细对齐失败，使用跟踪结果")
    return warp


def overlap(a, b):
    """Share of lit segments in common, counting only segments that both sides can see."""
    known = (a != HIDDEN) & (b != HIDDEN)
    a, b = (a == LIT) & known, (b == LIT) & known
    union = (a | b).sum()
    return 1.0 if union == 0 else float((a & b).sum() / union)


def align_sequences(ref, test, offset=None, gap=-0.5):
    """Match reference states to test states in order. Gaps at either end cost nothing.

    With a known time offset between the videos, two states that do not overlap in time match badly.
    """
    n, m = len(ref), len(test)
    sim = np.array([[2 * overlap(r["bits"], t["bits"]) - 1 for t in test] for r in ref]).reshape(n, m)
    if offset is not None:
        for i, r in enumerate(ref):
            for j, t in enumerate(test):
                if min(r["end"] + offset, t["end"]) - max(r["start"] + offset, t["start"]) <= 0.02:
                    sim[i, j] -= 1.0
    score = np.zeros((n + 1, m + 1))
    for i in range(1, n + 1):
        for j in range(1, m + 1):
            score[i, j] = max(score[i - 1, j - 1] + sim[i - 1, j - 1],
                              score[i - 1, j] + gap, score[i, j - 1] + gap)
    ends = [(n, jj) for jj in range(m + 1)] + [(ii, m) for ii in range(n + 1)]
    i, j = max(ends, key=lambda c: score[c])
    pairs = [(ii, None) for ii in range(n - 1, i - 1, -1)] + [(None, jj) for jj in range(m - 1, j - 1, -1)]
    while i > 0 and j > 0:
        if score[i, j] == score[i - 1, j - 1] + sim[i - 1, j - 1]:
            pairs.append((i - 1, j - 1))
            i, j = i - 1, j - 1
        elif score[i, j] == score[i - 1, j] + gap:
            pairs.append((i - 1, None))
            i -= 1
        else:
            pairs.append((None, j - 1))
            j -= 1
    pairs += [(ii, None) for ii in range(i - 1, -1, -1)] + [(None, jj) for jj in range(j - 1, -1, -1)]
    return pairs[::-1]


# ---------------------------------------------------------------- colour

def delta_e2000(lab1, lab2):
    L1, a1, b1 = lab1
    L2, a2, b2 = lab2
    c_bar = (math.hypot(a1, b1) + math.hypot(a2, b2)) / 2
    g = 0.5 * (1 - math.sqrt(c_bar ** 7 / (c_bar ** 7 + 25 ** 7)))
    a1p, a2p = (1 + g) * a1, (1 + g) * a2
    c1p, c2p = math.hypot(a1p, b1), math.hypot(a2p, b2)
    h1p = math.degrees(math.atan2(b1, a1p)) % 360
    h2p = math.degrees(math.atan2(b2, a2p)) % 360
    dl, dc = L2 - L1, c2p - c1p
    dh = 0.0
    if c1p * c2p:
        dh = h2p - h1p
        dh = dh - 360 if dh > 180 else dh + 360 if dh < -180 else dh
    dH = 2 * math.sqrt(c1p * c2p) * math.sin(math.radians(dh / 2))
    l_bar, cp_bar = (L1 + L2) / 2, (c1p + c2p) / 2
    if not c1p * c2p:
        h_bar = h1p + h2p
    elif abs(h1p - h2p) <= 180:
        h_bar = (h1p + h2p) / 2
    else:
        h_bar = (h1p + h2p + 360) / 2 if h1p + h2p < 360 else (h1p + h2p - 360) / 2
    t = (1 - 0.17 * math.cos(math.radians(h_bar - 30)) + 0.24 * math.cos(math.radians(2 * h_bar))
         + 0.32 * math.cos(math.radians(3 * h_bar + 6)) - 0.20 * math.cos(math.radians(4 * h_bar - 63)))
    theta = 30 * math.exp(-(((h_bar - 275) / 25) ** 2))
    rc = 2 * math.sqrt(cp_bar ** 7 / (cp_bar ** 7 + 25 ** 7))
    sl = 1 + 0.015 * (l_bar - 50) ** 2 / math.sqrt(20 + (l_bar - 50) ** 2)
    sc, sh = 1 + 0.045 * cp_bar, 1 + 0.015 * cp_bar * t
    rt = -math.sin(math.radians(2 * theta)) * rc
    return math.sqrt((dl / sl) ** 2 + (dc / sc) ** 2 + (dH / sh) ** 2 + rt * (dc / sc) * (dH / sh))


def to_lab(img):
    return cv2.cvtColor(img.astype(np.float32) / 255.0, cv2.COLOR_BGR2Lab)


# ---------------------------------------------------------------- compare one state

def compare_state(ref, test, cores, args):
    """Compare one state of the standard with the same state of the test board.

    `cores` holds each segment's pixel numbers in the flattened view (np.flatnonzero of its mask).
    """
    r, t = ref["bits"], test["bits"]
    missing = [s for s in range(len(cores)) if r[s] == LIT and t[s] == DARK]
    extra = [s for s in range(len(cores)) if r[s] == DARK and t[s] == LIT]
    hidden = [s for s in range(len(cores)) if HIDDEN in (r[s], t[s]) and LIT in (r[s], t[s])]
    ref_lab, test_lab = to_lab(ref["image"]).reshape(-1, 3), to_lab(test["image"]).reshape(-1, 3)
    ref_bgr, test_bgr = ref["image"].reshape(-1, 3), test["image"].reshape(-1, 3)
    segments = []
    for s in range(len(cores)):
        if not (r[s] == LIT and t[s] == LIT):
            continue
        core = cores[s]
        core_r, core_t = ref_lab[core], test_lab[core]
        lab_r, lab_t = core_r.mean(axis=0), core_t.mean(axis=0)
        # White light above the camera limit reads as 255 everywhere: its brightness cannot be compared.
        saturated = float(((ref_bgr[core].min(axis=1) >= 250) | (test_bgr[core].min(axis=1) >= 250)).mean())
        # A dark spot inside a lit segment pulls its darkest tenth down, also when the rest is saturated.
        dark_spot = float(np.percentile(core_t[:, 0], 10) - np.percentile(core_r[:, 0], 10))
        entry = {"segment": s, "ref_lab": lab_r.round(1).tolist(), "test_lab": lab_t.round(1).tolist(),
                 "dL": float(lab_t[0] - lab_r[0]), "dE": delta_e2000(lab_r, lab_t),
                 "saturated": saturated, "dark_spot": dark_spot}
        entry["colour_flag"] = saturated < 0.5 and (entry["dE"] > args.de_limit or abs(entry["dL"]) > args.dl_limit)
        entry["spot_flag"] = dark_spot < -args.spot_limit
        segments.append(entry)

    measurable = [e for e in segments if e["saturated"] < 0.5]
    if missing or extra:
        verdict = "fail"
    elif hidden or any(e["colour_flag"] or e["spot_flag"] for e in segments):
        verdict = "warn"
    else:
        verdict = "pass"
    return {"verdict": verdict, "missing": missing, "extra": extra, "hidden": hidden, "segments": segments,
            "max_dE": max((e["dE"] for e in measurable), default=None),
            "mean_dL": float(np.mean([e["dL"] for e in measurable])) if measurable else None}


def draw_label(img, text, center, colour):
    x, y = int(center[0]), int(center[1])
    cv2.putText(img, text, (x - 7 * len(text), y + 7), cv2.FONT_HERSHEY_SIMPLEX, 0.6, (0, 0, 0), 4)
    cv2.putText(img, text, (x - 7 * len(text), y + 7), cv2.FONT_HERSHEY_SIMPLEX, 0.6, colour, 2)


def centre(segment):
    ys, xs = np.nonzero(segment)
    return xs.mean(), ys.mean()


def segment_outlines(segments, scale=2):
    """Each segment's outline in the enlarged difference picture. The same for every state of every board."""
    found = []
    for seg in segments:
        big = cv2.resize(seg.astype(np.uint8), None, fx=scale, fy=scale, interpolation=cv2.INTER_NEAREST)
        found.append(cv2.findContours(big, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)[0])
    return found


def diff_image(test, result, segments, outlines, scale=2):
    base = (test["image"].astype(np.float32) * 0.45).astype(np.uint8)
    for s in result["missing"]:
        base[segments[s]] = (40, 40, 230)
    for s in result["extra"]:
        base[segments[s]] = (230, 160, 40)
    base = cv2.resize(base, None, fx=scale, fy=scale, interpolation=cv2.INTER_NEAREST)
    for contours in outlines:
        cv2.drawContours(base, contours, -1, (90, 90, 90), 1)
    flagged = {e["segment"] for e in result["segments"] if e["colour_flag"] or e["spot_flag"]}
    for marked, colour in ((flagged, (0, 220, 255)), (result["hidden"], (200, 80, 200))):
        for s in marked:
            cv2.drawContours(base, outlines[s], -1, colour, 3)
    for s in sorted(set(result["missing"]) | set(result["extra"]) | flagged | set(result["hidden"])):
        x, y = centre(segments[s])
        draw_label(base, str(s + 1), (x * scale, y * scale), (255, 255, 255))
    return base


def segment_map(darkest, segments, scale=2):
    img = cv2.cvtColor(cv2.resize(darkest, None, fx=scale, fy=scale), cv2.COLOR_GRAY2BGR)
    img = (img.astype(np.float32) * 0.6).astype(np.uint8)
    for s, seg in enumerate(segments):
        big = cv2.resize(seg.astype(np.uint8), None, fx=scale, fy=scale, interpolation=cv2.INTER_NEAREST)
        contours, _ = cv2.findContours(big, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        cv2.drawContours(img, contours, -1, (120, 200, 120), 1)
        x, y = centre(seg)
        draw_label(img, str(s + 1), (x * scale, y * scale), (255, 255, 255))
    return img


# ---------------------------------------------------------------- report

VERDICT_TEXT = {"pass": "合格", "warn": "需复核", "fail": "不合格", "outside": "录像未覆盖"}

REPORT_CSS = """
:root { --ink:#1d2327; --muted:#5d6970; --line:#dde3e6; --bg:#f6f7f7; --card:#fff;
        --pass:#1f7a4d; --warn:#9a6700; --fail:#b42318; }
* { box-sizing: border-box; }
body { margin: 0; background: var(--bg); color: var(--ink);
       font: 14px/1.5 "Source Han Sans SC", "Noto Sans SC", "PingFang SC", "Microsoft YaHei", sans-serif; }
main { max-width: 1180px; margin: 0 auto; padding: 24px 16px 48px; }
h1 { font-size: 20px; margin: 0 0 12px; }
.facts { display: flex; flex-wrap: wrap; gap: 8px 24px; margin: 0 0 16px; color: var(--muted); }
.facts b { color: var(--ink); font-weight: 600; font-variant-numeric: tabular-nums; }
.note { background: var(--card); border: 1px solid var(--line); border-radius: 8px; padding: 10px 14px;
        margin: 0 0 16px; }
.map { display: grid; grid-template-columns: minmax(0, 420px) 1fr; gap: 16px; align-items: start;
       background: var(--card); border: 1px solid var(--line); border-radius: 8px; padding: 12px 14px;
       margin: 0 0 16px; }
.map img { width: 100%; display: block; border-radius: 4px; }
.map p { margin: 0 0 8px; }
.legend { display: flex; flex-wrap: wrap; gap: 6px 16px; color: var(--muted); }
.sw { display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin-right: 6px; }
.state { background: var(--card); border: 1px solid var(--line); border-radius: 8px; padding: 12px 14px;
         margin: 0 0 12px; }
.head { display: flex; align-items: baseline; gap: 16px; flex-wrap: wrap; margin: 0 0 10px; }
.head h2 { font-size: 15px; margin: 0; min-width: 4.5em; font-variant-numeric: tabular-nums; }
.head .tag { min-width: 5em; }
.jump a { min-width: 4.5em; }
.head span { color: var(--muted); font-variant-numeric: tabular-nums; }
.tag { font-weight: 600; }
.tag.pass { color: var(--pass); } .tag.warn { color: var(--warn); } .tag.fail { color: var(--fail); }
.tag.outside { color: var(--muted); }
.jump { display: flex; flex-wrap: wrap; gap: 6px 14px; margin: 0 0 16px; }
.jump a { text-decoration: none; font-variant-numeric: tabular-nums; }
.jump a:hover { text-decoration: underline; }
.imgs { display: grid; grid-template-columns: repeat(3, 1fr); gap: 10px; }
.imgs figure { margin: 0; }
.imgs img { width: 100%; display: block; border-radius: 4px; background: #000; }
.imgs figcaption { color: var(--muted); font-size: 12px; margin-top: 4px; }
.why { margin: 8px 0 0; padding-left: 18px; }
@media (max-width: 720px) { .imgs, .map { grid-template-columns: 1fr; } }
"""


def fmt(value, digits=1):
    return "—" if value is None else f"{value:.{digits}f}"


def numbers(indices):
    return "、".join(str(s + 1) for s in indices)


def state_reasons(row):
    result = row.get("result")
    if result is None:
        only = row["ref"] if row["ref"] is not None else row["test"]
        side = "标准" if row["test"] is None else "被测"
        if row["verdict"] == "outside":
            return [f"只在{side}录像里，另一段录像开始前或结束后才出现"]
        if row["verdict"] == "warn":
            return [f"只在{side}录像出现 {only['end'] - only['start']:.2f} 秒，多半是切换瞬间拍到的过渡画面"]
        return ["标准录像有这个状态，被测录像没有" if row["test"] is None else "被测录像多出这个状态"]
    reasons = []
    if result["missing"]:
        reasons.append(f"段 {numbers(result['missing'])} 该亮没亮")
    if result["extra"]:
        reasons.append(f"段 {numbers(result['extra'])} 不该亮却亮了")
    if result["hidden"]:
        reasons.append(f"段 {numbers(result['hidden'])} 被灯光反射遮住，无法判断亮灭")
    for e in result["segments"]:
        issues = []
        if e["colour_flag"]:
            issues.append(f"颜色或亮度偏差 ΔE {e['dE']:.1f}，ΔL {e['dL']:+.1f}")
        if e["spot_flag"]:
            issues.append(f"局部偏暗，最暗处 ΔL {e['dark_spot']:+.1f}")
        if issues:
            reasons.append(f"段 {e['segment'] + 1} " + "；".join(issues))
    return reasons


def write_report(out, rows, meta):
    counts = {k: sum(r["verdict"] == k for r in rows) for k in VERDICT_TEXT}
    parts = [f"<!DOCTYPE html><html lang='zh-CN'><head><meta charset='utf-8'>"
             f"<meta name='viewport' content='width=device-width, initial-scale=1'>"
             f"<title>显示板比对报告</title><style>{REPORT_CSS}</style></head><body><main>",
             "<h1>显示板比对报告</h1>",
             "<div class='facts'>"
             f"<span>标准 <b>{html.escape(Path(meta['ref']).name)}</b></span>"
             f"<span>被测 <b>{html.escape(Path(meta['test']).name)}</b></span>"
             f"<span>状态 <b>{len(rows)}</b></span>"
             f"<span class='tag pass'>合格 {counts['pass']}</span>"
             f"<span class='tag warn'>需复核 {counts['warn']}</span>"
             f"<span class='tag fail'>不合格 {counts['fail']}</span>"
             + (f"<span class='tag outside'>录像未覆盖 {counts['outside']}</span>" if counts["outside"] else "")
             + "</div>"]
    problems = [r for r in rows if r["verdict"] in ("fail", "warn")]
    if problems:
        parts.append("<nav class='jump'>" + "".join(
            f"<a class='tag {r['verdict']}' href='#s{r['n']:02d}'>状态 {r['n']:02d}</a>" for r in problems) + "</nav>")
    if meta["saturated"] > 0.3:
        parts.append(f"<p class='note'>白色亮段有 {meta['saturated']:.0%} 的像素已过曝（读数 255），"
                     "这些段只能判断亮灭和局部偏暗，不能比较亮度。要比亮度，请调低相机曝光后重新录制。</p>")
    parts.append("<div class='map'><a href='segments.png'><img src='segments.png' alt='段编号'></a><div>"
                 f"<p>共 {meta['segments']} 段。下面的原因按这些编号写。</p><div class='legend'>"
                 "<span><i class='sw' style='background:#e62828'></i>该亮没亮</span>"
                 "<span><i class='sw' style='background:#28a0e6'></i>不该亮却亮了</span>"
                 "<span><i class='sw' style='background:#ffdc00'></i>颜色、亮度或局部偏暗</span>"
                 "<span><i class='sw' style='background:#c850c8'></i>被反光遮住</span>"
                 "</div></div></div>")
    for row in rows:
        n = row["n"]
        times = []
        if row["ref"] is not None:
            times.append(f"标准 {row['ref']['start']:.2f}–{row['ref']['end']:.2f}s")
        if row["test"] is not None:
            times.append(f"被测 {row['test']['start']:.2f}–{row['test']['end']:.2f}s")
        result = row.get("result")
        stats = ""
        if result:
            stats = f"<span>最大 ΔE {fmt(result['max_dE'])}</span><span>平均 ΔL {fmt(result['mean_dL'])}</span>"
        parts.append(f"<section class='state' id='s{n:02d}'><div class='head'><h2>状态 {n:02d}</h2>"
                     f"<span class='tag {row['verdict']}'>{VERDICT_TEXT[row['verdict']]}</span>"
                     f"<span>{' · '.join(times)}</span>{stats}</div><div class='imgs'>")
        for key, label in (("ref", "标准"), ("test", "被测"), ("diff", "差异")):
            name = row["files"].get(key)
            if name:
                parts.append(f"<figure><a href='{name}'><img src='{name}' alt='状态 {n:02d} {label}' "
                             f"loading='lazy'></a><figcaption>{label}</figcaption></figure>")
            else:
                parts.append(f"<figure><figcaption>{label}：无</figcaption></figure>")
        parts.append("</div>")
        reasons = state_reasons(row)
        if reasons:
            parts.append("<ul class='why'>" + "".join(f"<li>{html.escape(r)}</li>" for r in reasons) + "</ul>")
        parts.append("</section>")
    parts.append("</main></body></html>")
    (out / "report.html").write_text("".join(parts), encoding="utf-8")


# ---------------------------------------------------------------- commands

def nearest_to_mark(panel, boards, quad):
    """Which of the boards (homographies) sits at the corners marked on the same frame."""
    if not boards:
        return None
    mark = np.float32(quad).mean(axis=0)
    return int(np.argmin([np.linalg.norm(cv2.perspectiveTransform(panel.quad[None], H)[0].mean(axis=0) - mark)
                          for H in boards]))


def make_template(video, frame_index, quad, out):
    """Save a template: the display corners on one frame of the standard video, with that frame inside it."""
    frame = read_frame(video, frame_index)
    panel = Panel(frame, quad)
    boards = find_boards(panel, *frame_features(cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)))
    marked = nearest_to_mark(panel, boards, quad)
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps({"video": Path(video).name, "frame": frame_index, "quad": quad,
                               "anchor_png": base64.b64encode(cv2.imencode(".png", frame)[1]).decode("ascii")},
                              ensure_ascii=False), encoding="utf-8")
    preview = out.with_suffix(".preview.png")
    write_image(preview, number_picture(frame, panel, dict(enumerate(boards)), marked))
    log.info("已保存模板 %s，画面里找到 %d 块板，检查 %s", out, len(boards), preview)
    return {"ok": True, "template": str(out), "preview": str(preview), "boards": len(boards),
            "ref_board": None if marked is None else marked + 1, "front_size": list(panel.size)}


def board_near(panel, video, frame_index, quad):
    """Which board of the video (counted from 0) sits at the corners marked on one of its frames."""
    gray = cv2.cvtColor(read_frame(video, frame_index), cv2.COLOR_BGR2GRAY)
    boards = find_boards(panel, *frame_features(gray))
    if not boards:
        raise CompareError(f"{Path(video).name} 第 {frame_index} 帧里没有找到电路板")
    return nearest_to_mark(panel, boards, quad)


def read_bits(views, cores, fallback, colour, args):
    """Lit or dark per frame and segment. The reference learns the colour rule, the test reuses it."""
    value, saturation = measure(views, cores)
    cuts = brightness_cuts(value, fallback, args)
    if colour is None:
        colour = colour_cuts(value, saturation, cuts)
    bits, valid = lit_bits(value, saturation, cuts, colour)
    return bits, valid, cuts, colour


def rounded(value, digits=2):
    return None if value is None else round(float(value), digits)


def summarise(rows, out):
    """The result for other software: one verdict for the whole recording, then each state."""
    counts = {k: sum(r["verdict"] == k for r in rows) for k in VERDICT_TEXT}
    if counts["fail"] or not any("result" in r for r in rows):
        verdict = "fail"
    else:
        verdict = "warn" if counts["warn"] else "pass"
    states = []
    for row in rows:
        result = row.get("result") or {}
        states.append({
            "n": row["n"], "verdict": row["verdict"], "verdict_text": VERDICT_TEXT[row["verdict"]],
            **{f"{side}_seconds": None if row[side] is None else [rounded(row[side]["start"]), rounded(row[side]["end"])]
               for side in ("ref", "test")},
            **{key: [int(s) + 1 for s in result.get(key, [])] for key in ("missing", "extra", "hidden")},
            "max_dE": rounded(result.get("max_dE")), "mean_dL": rounded(result.get("mean_dL")),
            "reasons": state_reasons(row),
            "images": {key: str(out / name) for key, name in row["files"].items()},
        })
    return {"ok": True, "verdict": verdict, "verdict_text": VERDICT_TEXT[verdict], "counts": counts,
            "states": states, "report": str(out / "report.html"), "out": str(out)}


def learn_reference(views, fps, opts):
    """Everything the test boards are judged against: segments, lit rule, states. Done once per standard."""
    parts, darkest = find_segments(views, opts)
    if not parts:
        raise CompareError("没有找到段。请检查模板的四个角是否框住了显示屏。")
    bits, valid, _, _ = read_bits(views, segment_cores(parts), np.full(len(parts), float(opts.lit_threshold)),
                                  None, opts)
    segments = merge_together(parts, bits, valid)
    cores = segment_cores(segments)
    log.info("找到 %d 段", len(segments))
    bits, valid, cuts, colour = read_bits(views, cores, np.full(len(segments), float(opts.lit_threshold)),
                                          None, opts)
    states = split_states(views, bits, valid, fps, opts)
    lit_pixels = [s["image"][cores[k]] for s in states for k in np.nonzero(s["bits"] == LIT)[0]]
    lit_pixels = np.concatenate(lit_pixels) if lit_pixels else np.zeros((0, 3), np.uint8)
    saturated = float((lit_pixels.min(axis=1) >= 250).mean()) if len(lit_pixels) else 0.0
    return {"views": views, "segments": segments, "cores": cores, "cuts": cuts, "colour": colour,
            "states": states, "map": {"image": segment_map(darkest, segments)}, "mean": mean_view(views),
            "outlines": segment_outlines(segments), "saturated": saturated}


def board_problems(rows):
    """What is wrong with one board, in a few words: which segments and what kind of fault."""
    found = {key: set() for key in ("missing", "extra", "colour", "spot", "hidden")}
    lost = more = 0
    for row in rows:
        result = row.get("result")
        if result is None:
            if row["verdict"] == "fail":
                lost += row["test"] is None
                more += row["ref"] is None
            continue
        for key in ("missing", "extra", "hidden"):
            found[key].update(result[key])
        for e in result["segments"]:
            if e["colour_flag"]:
                found["colour"].add(e["segment"])
            if e["spot_flag"]:
                found["spot"].add(e["segment"])
    words = [f"段 {numbers(sorted(found[key]))} {text}" for key, text in
             (("missing", "该亮没亮"), ("extra", "不该亮却亮了"), ("colour", "颜色或亮度偏差"),
              ("spot", "局部偏暗"), ("hidden", "被反光遮住")) if found[key]]
    if lost:
        words.append(f"少了 {lost} 个状态")
    if more:
        words.append(f"多了 {more} 个状态")
    return words


def judge_board(ref, test_views, test_fps, out, names, opts, started):
    """Compare one board's front views with the learned standard. Writes the report into `out`."""
    out = Path(out)
    (out / "states").mkdir(parents=True, exist_ok=True)
    segments, cores = ref["segments"], ref["cores"]
    write_kept_image(out / "segments.png", ref["map"])
    warp = fine_align(ref["mean"], test_views)
    h, w = next(v for v in ref["views"] if v is not None).shape[:2]
    test_views = [None if v is None else
                  cv2.warpAffine(v, warp, (w, h), flags=cv2.INTER_LINEAR | cv2.WARP_INVERSE_MAP)
                  for v in test_views]
    ref_states = ref["states"]
    bits, valid, _, _ = read_bits(test_views, cores, ref["cuts"], ref["colour"], opts)
    test_states = split_states(test_views, bits, valid, test_fps, opts)
    log.info("状态数：标准 %d，被测 %d", len(ref_states), len(test_states))

    pairs = align_sequences(ref_states, test_states)
    same = [test_states[j]["start"] - ref_states[i]["start"] for i, j in pairs
            if i is not None and j is not None and same_pattern(ref_states[i]["bits"], test_states[j]["bits"])]
    if same:
        pairs = align_sequences(ref_states, test_states, offset=float(np.median(same)))

    rows, segment_rows, core_pixels = [], [], [np.flatnonzero(core) for core in cores]
    for n, (i, j) in enumerate(pairs, start=1):
        ref_state = ref_states[i] if i is not None else None
        test_state = test_states[j] if j is not None else None
        row = {"n": n, "ref": ref_state, "test": test_state, "files": {}, "verdict": "fail"}
        stem = f"state_{n:02d}"
        for key, state in (("ref", ref_state), ("test", test_state)):
            if state is not None:
                row["files"][key] = f"states/{stem}_{key}.png"
                write_kept_image(out / row["files"][key], state)
        if ref_state is not None and test_state is not None:
            result = compare_state(ref_state, test_state, core_pixels, opts)
            row["result"], row["verdict"] = result, result["verdict"]
            row["files"]["diff"] = f"states/{stem}_diff.png"
            write_image(out / row["files"]["diff"], diff_image(test_state, result, segments, ref["outlines"]))
            for e in result["segments"]:
                segment_rows.append([n, e["segment"] + 1, *e["ref_lab"], *e["test_lab"],
                                     round(e["dL"], 2), round(e["dE"], 2), round(e["dark_spot"], 2),
                                     round(e["saturated"], 2),
                                     "；".join(t for t, f in (("颜色/亮度", e["colour_flag"]),
                                                             ("局部偏暗", e["spot_flag"])) if f)])
        else:
            only = ref_state if ref_state is not None else test_state
            if only["end"] - only["start"] < opts.min_state_seconds:
                row["verdict"] = "warn"
        rows.append(row)

    # States before the first match or after the last one fall outside the other recording.
    matched = [k for k, row in enumerate(rows) if "result" in row]
    for k, row in enumerate(rows):
        if "result" not in row and matched and (k < matched[0] or k > matched[-1]):
            row["verdict"] = "outside"

    with open(out / "states.csv", "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["状态", "结果", "标准开始s", "标准结束s", "被测开始s", "被测结束s",
                         "标准亮段", "被测亮段", "该亮没亮", "不该亮", "最大ΔE", "平均ΔL", "原因"])
        for row in rows:
            result = row.get("result") or {}
            lit = [numbers(np.nonzero(s["bits"] == LIT)[0]) if s else "" for s in (row["ref"], row["test"])]
            writer.writerow([row["n"], VERDICT_TEXT[row["verdict"]],
                             *(f"{row['ref'][k]:.2f}" if row["ref"] else "" for k in ("start", "end")),
                             *(f"{row['test'][k]:.2f}" if row["test"] else "" for k in ("start", "end")),
                             *lit, numbers(result.get("missing", [])), numbers(result.get("extra", [])),
                             fmt(result.get("max_dE"), 2) if result else "",
                             fmt(result.get("mean_dL"), 2) if result else "",
                             "；".join(state_reasons(row))])
    with open(out / "segments.csv", "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["状态", "段", "标准L", "标准a", "标准b", "被测L", "被测a", "被测b",
                         "ΔL", "ΔE2000", "最暗处ΔL", "过曝比例", "标记"])
        writer.writerows(segment_rows)

    saturated = ref["saturated"]
    write_report(out, rows, {**names, "saturated": saturated, "segments": len(segments)})

    summary = {**summarise(rows, out), **names, "problems": board_problems(rows), "segments": len(segments),
               "saturated": round(saturated, 3), "seconds": round(time.monotonic() - started, 1), "version": VERSION}
    (out / "result.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    log.info("完成：%s，%d 个状态，%d 个不合格，用时 %.1f 秒。报告 %s", summary["verdict_text"], len(rows),
             summary["counts"]["fail"], summary["seconds"], out / "report.html")
    return summary




def run_compare(panel, ref, test, out, opts):
    """Compare board `ref` with board `test`, each a (video path, board number). Writes the report into `out`."""
    started = time.monotonic()
    (ref_path, ref_board), (test_path, test_board) = ref, test
    steady = not opts.track_every_frame
    if Path(ref_path).resolve() == Path(test_path).resolve():
        views = rectify_video(panel, ref_path, sorted({ref_board, test_board}), steady=steady)
        ref_views, test_views = views[ref_board], views[test_board]
    else:
        ref_views = rectify_video(panel, ref_path, [ref_board], steady=steady)[ref_board]
        test_views = rectify_video(panel, test_path, [test_board], steady=steady)[test_board]
    reference = learn_reference(ref_views, video_fps(ref_path), opts)
    names = {"ref": f"{Path(ref_path).name}#{ref_board + 1}", "test": f"{Path(test_path).name}#{test_board + 1}"}
    out = Path(out)
    summary = judge_board(reference, test_views, video_fps(test_path), out, names, opts, started)
    board = {"n": test_board + 1, "verdict": summary["verdict"], "verdict_text": summary["verdict_text"],
             "reasons": summary["problems"], "counts": summary["counts"], "report": summary["report"]}
    write_workbook(out / "结果.xlsx", names["test"], names["ref"], summary["verdict"], [board], folder=lambda b: out)
    summary["excel"] = str(out / "结果.xlsx")
    write_whole(out / "result.json", json.dumps(summary, ensure_ascii=False, indent=2))
    return summary


BOARD_TEXT = {"pass": "合格", "warn": "需复核", "fail": "不合格", "error": "出错", "standard": "标准板"}
BOARD_STYLE = {"pass": "pass", "warn": "warn", "fail": "fail", "error": "fail", "standard": "text",
               "合格": "pass", "需复核": "warn", "不合格": "fail"}


def board_rows(path, n):
    """One board's CSV file: its header, and its rows with the board in front and numbers as numbers."""
    if not path.is_file():
        return None, []
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    return rows[0], [[n, *map(led_excel.number, row)] for row in rows[1:]]


def detail_sheet(name, file, boards, folder, widths):
    """Every board's rows of `file` in one sheet, with filter buttons on the header."""
    sheet = led_excel.Sheet(name, widths, freeze=1)
    head, verdict = None, None
    for b in boards:
        board_head, rows = board_rows(folder(b) / file, f"{b['n']}号")
        if board_head and head is None:
            head = ["板号", *board_head]
            verdict = head.index("结果") if "结果" in head else None
            sheet.add(head, "head")
        for row in rows:
            sheet.add(row, styles={verdict: BOARD_STYLE.get(row[verdict], "text")} if verdict else None)
    if head:
        sheet.table(1, len(sheet.rows), len(head))
    return sheet


def write_workbook(path, test, ref, verdict, boards, error=None, picture=None, folder=None):
    """结果.xlsx: one row per board on the first sheet, then every state and every segment of every board.

    `folder(board)` is the folder of a board's report; the links in the workbook are relative to it.
    """
    path = Path(path)
    tested = [b for b in boards if b["verdict"] != "standard"]
    counts = {k: sum(b["verdict"] == k for b in tested) for k in ("pass", "warn", "fail", "error")}
    total = f"{len(tested)} 块：{counts['pass']} 合格，{counts['warn']} 需复核，{counts['fail']} 不合格"
    total += f"，{counts['error']} 出错" if counts["error"] else ""

    summary = led_excel.Sheet("汇总", widths=(10, 10, 64, 11, 11, 11, 8))
    summary.add(["显示板比对结果"], "title")
    summary.add(["时间", time.strftime("%Y-%m-%d %H:%M")], styles={0: "label"})
    summary.add(["被测视频", test], styles={0: "label"})
    summary.add(["标准", ref], styles={0: "label"})
    summary.add(["总结果", BOARD_TEXT[verdict]], styles={0: "label", 1: BOARD_STYLE[verdict]})
    summary.add(["合计", total], styles={0: "label"})
    if error:
        summary.add(["说明", error], styles={0: "label", 1: "fail"})
    summary.add([])
    head = summary.add(["板号", "结果", "原因", "合格状态", "需复核状态", "不合格状态", "报告"], "head")
    for b in boards:
        c, report = b.get("counts") or {}, b.get("report")
        row = summary.add([f"{b['n']}号", b["verdict_text"], "；".join(b["reasons"]), c.get("pass"), c.get("warn"),
                           c.get("fail"), "打开" if report else None],
                          styles={1: BOARD_STYLE[b["verdict"]], 2: "wrap", 6: "link" if report else "text"})
        if report:
            summary.link(row, 6, Path(os.path.relpath(report, path.parent)).as_posix())
    summary.freeze = head
    summary.table(head, head + len(boards), 7)
    sheets = [summary]
    if picture is not None:
        numbered, image = led_excel.Sheet("编号图"), cv2.imdecode(np.frombuffer(picture, np.uint8), cv2.IMREAD_COLOR)
        width = min(900, image.shape[1])
        numbered.place(picture, width, round(image.shape[0] * width / image.shape[1]), 0, 0)
        sheets.append(numbered)

    folder = folder or (lambda b: path.parent / f"{b['n']}号")
    shown = [b for b in tested if b.get("report")]
    sheets += [
              detail_sheet("状态明细", "states.csv", shown, folder, (8, 6, 8, 10, 10, 10, 10, 30, 30, 12, 12, 9, 9, 40)),
              detail_sheet("段明细", "segments.csv", shown, folder, (8, 6, 6, 8, 8, 8, 8, 8, 8, 8, 9, 10, 9, 12))]
    led_excel.write(path, sheets)


def number_picture(frame, panel, homes, standard=None, width=1600):
    """The first frame with each board's number on it, so people can see which board is which."""
    scale = min(1.0, width / frame.shape[1])
    img = cv2.resize(frame, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA) if scale < 1 else frame.copy()
    size = max(1.0, img.shape[1] / 900)
    for b, H in sorted(homes.items()):
        quad = cv2.perspectiveTransform(panel.quad[None], H)[0] * scale
        colour = (0, 190, 255) if b == standard else (255, 210, 0)  # BGR: amber standard, cyan test boards
        cv2.polylines(img, [quad.astype(np.int32)], True, colour, round(2 * size))
        text, font, thick = str(b + 1), cv2.FONT_HERSHEY_SIMPLEX, round(3 * size)
        (tw, th), _ = cv2.getTextSize(text, font, 1.6 * size, thick)
        cx, cy = quad.mean(axis=0)
        org = (int(cx - tw / 2), int(cy + th / 2))
        cv2.putText(img, text, org, font, 1.6 * size, (0, 0, 0), thick * 3)
        cv2.putText(img, text, org, font, 1.6 * size, colour, thick)
    return img


def batch_text(result):
    """The plain text result: one line per board, like '1号 pass' or '2号 fail 段 26 该亮没亮'."""
    lines = [f"error {result['error']}"] if result.get("error") else []
    for b in result["boards"]:
        if b["verdict"] == "standard":
            lines.append(f"{b['n']}号 标准")
        else:
            lines.append(" ".join([f"{b['n']}号", b["verdict"], "；".join(b["reasons"])]).rstrip())
    c = result["counts"]
    lines.append(f"合计 {sum(c.values())} 块：{c['pass']} pass，{c['warn']} warn，{c['fail']} fail"
                 + (f"，{c['error']} error" if c["error"] else ""))
    return "\n".join(lines) + "\n"


def write_batch_report(out, result):
    rows = []
    for b in result["boards"]:
        name = f"{b['n']}号"
        link = f"<a href='{name}/report.html'>{name}</a>" if b.get("report") else name
        css = {"error": "fail", "standard": "outside"}.get(b["verdict"], b["verdict"])
        rows.append(f"<tr><td>{link}</td><td class='tag {css}'>{BOARD_TEXT[b['verdict']]}</td>"
                    f"<td>{html.escape('；'.join(b['reasons']))}</td></tr>")
    c = result["counts"]
    note = f"<p class='note'>{html.escape(result['error'])}</p>" if result.get("error") else ""
    page = (f"<!DOCTYPE html><html lang='zh-CN'><head><meta charset='utf-8'>"
            f"<meta name='viewport' content='width=device-width, initial-scale=1'><title>多块板比对结果</title>"
            f"<style>{REPORT_CSS}{BATCH_CSS}</style></head><body><main><h1>多块板比对结果</h1>"
            "<div class='facts'>"
            f"<span>标准 <b>{html.escape(result['ref'])}</b></span>"
            f"<span>被测 <b>{html.escape(result['test'])}</b></span>"
            f"<span class='tag pass'>合格 {c['pass']}</span><span class='tag warn'>需复核 {c['warn']}</span>"
            f"<span class='tag fail'>不合格 {c['fail'] + c['error']}</span></div>{note}"
            "<div class='boards'><a href='编号.png'><img src='编号.png' alt='每块板的编号'></a>"
            "<table><thead><tr><th>板</th><th>结果</th><th>原因</th></tr></thead><tbody>"
            + "".join(rows) + "</tbody></table></div></main></body></html>")
    (out / "report.html").write_text(page, encoding="utf-8")


BATCH_CSS = """
.boards { display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr); gap: 16px; align-items: start; }
.boards img { width: 100%; display: block; border-radius: 4px; background: #000; }
table { width: 100%; border-collapse: collapse; background: var(--card); border: 1px solid var(--line);
        border-radius: 8px; }
th, td { padding: 8px 12px; text-align: left; vertical-align: top; border-bottom: 1px solid var(--line); }
th { color: var(--muted); font-weight: 600; }
td:first-child { white-space: nowrap; font-variant-numeric: tabular-nums; }
tr:last-child td { border-bottom: 0; }
@media (max-width: 720px) { .boards { grid-template-columns: 1fr; } }
"""


def run_batch(panel, ref, test_path, out, opts, expected=None):
    """Compare every board in `test_path` with the standard board `ref` (video path, board number).

    When the standard board is in the same video, it is numbered too but not judged. Writes a folder
    per board, 结果.txt (one line per board), 编号.png and an overview report.html into `out`.
    """
    started = time.monotonic()
    (ref_path, ref_board), test_path, out = ref, Path(test_path), Path(out)
    out.mkdir(parents=True, exist_ok=True)
    same = Path(ref_path).resolve() == test_path.resolve()
    homes = {}
    steady = not opts.track_every_frame
    views = rectify_video(panel, test_path, None, strict=False, homes=homes, steady=steady)
    if same:
        if ref_board not in views:
            raise CompareError(f"画面里没有 {ref_board + 1} 号板，不能用它做标准")
        ref_views = views[ref_board]
    else:
        ref_views = rectify_video(panel, ref_path, [ref_board], steady=steady)[ref_board]
    reference = learn_reference(ref_views, video_fps(ref_path), opts)
    write_image(out / "编号.png", number_picture(read_frame(test_path, 0), panel, homes, ref_board if same else None))

    ref_name, fps = f"{Path(ref_path).name}#{ref_board + 1}", video_fps(test_path)

    def judge(b):
        entry = {"n": b + 1, "board": b}
        if same and b == ref_board:
            return {**entry, "verdict": "standard", "verdict_text": BOARD_TEXT["standard"], "reasons": []}
        try:
            if not any(v is not None for v in views[b]):
                raise CompareError("这块板没有跟踪到")
            names = {"ref": ref_name, "test": f"{test_path.name}#{b + 1}"}
            one = judge_board(reference, views[b], fps, out / f"{b + 1}号", names, opts, started)
        except CompareError as error:
            return {**entry, "verdict": "error", "verdict_text": BOARD_TEXT["error"], "reasons": [str(error)]}
        verdict, reasons = one["verdict"], one["problems"]
        if verdict == "fail" and not reasons:
            reasons = ["没有和标准对上的状态"]
        return {**entry, "verdict": verdict, "verdict_text": BOARD_TEXT[verdict], "reasons": reasons,
                "counts": one["counts"], "report": one["report"]}

    log.info("比对 %d 块板", len(views) - same)
    with ThreadPoolExecutor(min(len(views), os.cpu_count() or 4, 8)) as pool:
        boards = list(pool.map(judge, sorted(views)))

    tested = [b for b in boards if b["verdict"] != "standard"]
    counts = {k: sum(b["verdict"] == k for b in tested) for k in ("pass", "warn", "fail", "error")}
    error = None
    if expected and len(views) != expected:
        error = f"画面里找到 {len(views)} 块板，应为 {expected} 块。请检查有没有拍全、有没有反光。"
    elif not tested:
        error = "画面里只有标准板，没有被测板"
    if error:
        verdict = "error"
    elif counts["fail"] or counts["error"]:
        verdict = "fail"
    else:
        verdict = "warn" if counts["warn"] else "pass"
    result = {"ok": True, "mode": "batch", "verdict": verdict, "verdict_text": BOARD_TEXT[verdict],
              "counts": counts, "boards": boards, "found": len(views), "expected": expected, "error": error,
              "ref": ref_name, "test": test_path.name, "report": str(out / "report.html"),
              "picture": str(out / "编号.png"), "out": str(out)}
    result["text"] = batch_text(result)
    write_batch_report(out, result)
    write_workbook(out / "结果.xlsx", test_path.name, ref_name, verdict, boards, error,
                   (out / "编号.png").read_bytes())
    result.update(excel=str(out / "结果.xlsx"), seconds=round(time.monotonic() - started, 1), version=VERSION)
    # 结果.txt and then result.json come last: a program that waits for either one finds every other file complete.
    write_whole(out / "结果.txt", result["text"])
    write_whole(out / "result.json", json.dumps(result, ensure_ascii=False, indent=2))
    log.info("完成：%d 块板，%d 合格，%d 需复核，%d 不合格，用时 %.1f 秒。结果 %s", len(tested), counts["pass"],
             counts["warn"], counts["fail"] + counts["error"], result["seconds"], out / "结果.txt")
    return result


def add_thresholds(parser):
    parser.add_argument("--lit-threshold", type=int, default=DEFAULTS["lit_threshold"],
                        help="一段在整段视频里没有亮灭变化时，用这个亮度判断亮灭")
    parser.add_argument("--min-gap", type=float, default=DEFAULTS["min_gap"], help="亮和灭两组亮度之间至少要差多少")
    parser.add_argument("--min-segment-area", type=int, default=DEFAULTS["min_segment_area"],
                        help="小于此面积（像素）的不算一段")
    parser.add_argument("--min-frames", type=int, default=DEFAULTS["min_frames"], help="一个状态至少持续的帧数")
    parser.add_argument("--min-state-seconds", type=float, default=DEFAULTS["min_state_seconds"],
                        help="只在一边出现、又短于此时长的画面算过渡画面，标为需复核")
    parser.add_argument("--de-limit", type=float, default=DEFAULTS["de_limit"], help="色差 ΔE2000 上限")
    parser.add_argument("--dl-limit", type=float, default=DEFAULTS["dl_limit"], help="亮度差 ΔL 上限")
    parser.add_argument("--spot-limit", type=float, default=DEFAULTS["spot_limit"],
                        help="段内最暗处比标准暗多少算局部偏暗")
    parser.add_argument("--track-every-frame", action="store_true",
                        help="每一帧都重新找板。默认在画面不动时（固定机位）沿用上一帧的位置，快很多")


def main(argv=None):
    sys.stderr.reconfigure(errors="backslashreplace")  # a console without Chinese fonts must not crash the log
    sys.stdout.reconfigure(errors="replace")
    logging.basicConfig(level=logging.INFO, format="%(message)s")
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="command", required=True)

    setup = sub.add_parser("setup", help="做模板：给出标准录像一帧上显示屏的四个角")
    setup.add_argument("video")
    setup.add_argument("--frame", type=int, default=0, help="用第几帧标定（选一帧画面清楚的）")
    setup.add_argument("--quad", required=True, help="四个角 'x,y x,y x,y x,y'（左上 右上 右下 左下）")
    setup.add_argument("--out", default="templates/默认.json")

    compare = sub.add_parser("compare", help="比对标准和被测")
    compare.add_argument("--panel", required=True, help="setup 生成的模板文件")
    compare.add_argument("--ref", required=True, help="标准：视频路径#板号。板号从 1 开始，和 1号 2号 一样")
    compare.add_argument("--test", required=True,
                         help="被测：视频路径#板号。写 视频路径#all 时比对画面里的每一块板，按 1号 2号… 输出")
    compare.add_argument("--boards", type=int, help="和 #all 一起用：画面里应有几块板（含标准板），数目不对就报错")
    compare.add_argument("--out", required=True, help="报告输出目录")
    compare.add_argument("--json", action="store_true", help="把结果以 JSON 打印到标准输出")
    add_thresholds(compare)

    serve = sub.add_parser("serve", help="打开本机网页和 HTTP 接口")
    serve.add_argument("--host", default="127.0.0.1", help="0.0.0.0 表示允许局域网里的其他电脑调用")
    serve.add_argument("--port", type=int, default=8765)
    serve.add_argument("--templates", default="templates",
                       help="模板文件夹。settings.json、uploads 和 logs 放在它旁边")
    serve.add_argument("--results", help="没有 settings.json 时用的结果文件夹，默认 results，给了 --home 时是 HOME/结果")
    serve.add_argument("--home", help="软件包的文件夹：视频文件夹默认是 HOME/待测视频，结果文件夹默认是 HOME/结果")
    serve.add_argument("--open", action="store_true", help="启动后打开浏览器")

    watch = sub.add_parser("watch", help="监视文件夹，新视频自动比对")
    watch.add_argument("--panel", default="templates/默认.json", help="模板文件")
    watch.add_argument("--in", dest="inbox", help="放新视频的文件夹，默认 待测，给了 --home 时是 HOME/待测视频")
    watch.add_argument("--out", help="结果文件夹，默认 结果，给了 --home 时是 HOME/结果。里面按日期放，每天一个 当日汇总.xlsx")
    watch.add_argument("--home", help="软件包的文件夹")
    watch.add_argument("--ref", help="固定的标准视频#板号。不给时，标准板在每个新视频里")
    watch.add_argument("--ref-board", type=int, default=1, help="标准板在新视频里时，它是几号板")
    watch.add_argument("--test-board", default="all", help="比对哪块板：all 是除标准板外的每一块，也可以写板号")
    watch.add_argument("--boards", type=int, help="画面里应有几块板（含标准板），数目不对就报错")
    watch.add_argument("--interval", type=float, default=2.0, help="多少秒看一次文件夹")
    add_thresholds(watch)

    args = parser.parse_args(argv)
    try:
        if args.command == "setup":
            make_template(args.video, args.frame, parse_quad(args.quad), args.out)
            return 0
        if args.command == "compare":
            opts = settings(**{k: getattr(args, k) for k in DEFAULTS})
            panel, (test_path, _, which) = Panel.load(args.panel), args.test.rpartition("#")
            if which == "all":
                result = run_batch(panel, parse_spec(args.ref), test_path, args.out, opts, args.boards)
            else:
                result = run_compare(panel, parse_spec(args.ref), parse_spec(args.test), args.out, opts)
            if args.json:
                sys.stdout.write(json.dumps(result, ensure_ascii=True) + "\n")  # ASCII reads right in any code page
            elif "text" in result:
                sys.stdout.write(result["text"])  # in the system code page, which other Windows programs expect
            return EXIT_CODES[result["verdict"]]
        import led_service
        return led_service.serve(args) if args.command == "serve" else led_service.watch(args)
    except CompareError as error:
        log.error("出错：%s", error)
        if getattr(args, "json", False):
            sys.stdout.write(json.dumps({"ok": False, "error": str(error)}, ensure_ascii=True) + "\n")
        return EXIT_CODES["error"]


if __name__ == "__main__":
    # led_service imports this file as led_compare. Without this it would load a second copy, whose
    # CompareError main() could not catch.
    sys.modules.setdefault("led_compare", sys.modules[__name__])
    raise SystemExit(main())
