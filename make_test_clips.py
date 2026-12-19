"""Make the test clips in test_videos from known_faults_12_boards.mp4.

Each board of the source clip is cut out and laid on a new scene, so a clip can hold any number of
boards. Some boards get a planted fault. The answer for each clip is in test_videos/expected.json.

  python make_test_clips.py
"""

import json
import math
import shutil
import subprocess
from pathlib import Path

import cv2
import numpy as np

import led_compare as lc

HERE = Path(__file__).resolve().parent
VIDEOS = HERE / "test_videos"
SOURCE = VIDEOS / "known_faults_12_boards.mp4"
TEMPLATE = HERE / "templates" / "sample_board.json"

# Boards of the source clip, numbered as the tool numbers them. Board 1 is the standard.
# Good copies: 2, 5, 7, 8, 9, 10 and 12.
# Boards 4 and 6 of the source also differ a little in colour. That is too close to call, so no clip uses them.
SOURCE_FAULTS = {3: "fail", 11: "fail"}

# A planted fault: (source board, kind, segment). Segments are the tool's numbers on the standard board.
#   dead   the segment never lights              -> fail
#   stuck  the segment is always lit             -> fail
#   dim    the segment is darker when lit        -> warn
#   tint   the segment is lit in a wrong colour  -> warn
PLANTED = {"dead": "fail", "stuck": "fail", "dim": "warn", "tint": "warn"}

# Each clip: its boards in reading order, as a source board number or a planted fault.
CLIPS = {
    "standard_1_board.mp4": {"boards": [1], "cols": 1, "still": True},
    "test_1_board_fail.mp4": {"boards": [(2, "dead", 12)], "cols": 1, "still": True},
    "test_4_boards_all_pass.mp4": {"boards": [2, 5, 7, 8], "cols": 2, "still": True},
    "test_6_boards_handheld.mp4": {"boards": [9, 3, 10, (12, "dim", 29), 5, 11], "cols": 3, "still": False},
    "test_10_boards.mp4": {"boards": [2, 5, (7, "stuck", 17), 8, 10, 9, 12, (5, "dead", 29), 7, 2],
                           "cols": 2, "still": True, "late": 20},
    "test_15_boards.mp4": {"boards": [5, 7, 8, (9, "tint", 12), 10, 12, 2, 3, 5, 7, (8, "dead", 12), 9,
                                      10, 11, 12], "cols": 3, "still": False},
}

CARD_SCALE = 0.85
PAD = 40


def track_source(panel):
    """The exact place of every board in every frame of the source clip: {board: [H per frame]}.

    SIFT finds the boards roughly. The tool's patch follower then places each one to a fraction of a
    pixel, so the cut-out boards do not shake from frame to frame.
    """
    places = {b: [] for b in range(1, 13)}
    for frame in lc.iter_frames(SOURCE):
        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
        found = lc.find_boards(panel, *lc.frame_features(gray))
        if len(found) != 12:
            raise SystemExit(f"expected 12 boards in a source frame, found {len(found)}")
        for b, rough in enumerate(found, 1):
            H = panel.patches.follow(gray, rough)
            places[b].append(H if lc.plausible(panel, H) else rough)
    return places


class Cutter:
    """Cuts one board out of a source frame into card space: the template's board region, upright."""

    def __init__(self, panel):
        x, y, w, h = cv2.boundingRect(panel.region.astype(np.int32))
        self.shift = np.float64([[1, 0, 16 - x], [0, 1, 16 - y], [0, 0, 1]])
        self.size = (w + 32, h + 32)
        mask = np.zeros(self.size[::-1], np.uint8)
        outline = cv2.perspectiveTransform(panel.region[None].astype(np.float64), self.shift)[0]
        cv2.fillPoly(mask, [outline.astype(np.int32)], 255)
        self.mask = cv2.GaussianBlur(mask, (9, 9), 0).astype(np.float32) / 255
        self.card_from_canon = self.shift @ np.linalg.inv(panel.to_canon)

    def cut(self, frame, H):
        return cv2.warpPerspective(frame, self.shift @ np.linalg.inv(H), self.size, flags=cv2.INTER_LINEAR)


def segment_masks(panel, cutter, fps):
    """The segments the tool finds in the standard clip, as soft masks in card space, in the tool's numbers."""
    views = lc.rectify_video(panel, VIDEOS / "standard_1_board.mp4")[0]
    segments = lc.learn_reference(views, fps, lc.settings())["segments"]
    masks = []
    for seg in segments:
        m = cv2.warpPerspective(seg.astype(np.uint8) * 255, cutter.card_from_canon, cutter.size)
        masks.append(cv2.GaussianBlur(cv2.dilate(m, lc.ellipse(3)), (5, 5), 0).astype(np.float32)[..., None] / 255)
    return masks


def plant(cards, kind, mask):
    """Paint one fault on every frame of a board's cards."""
    stack = np.stack(cards).astype(np.float32)
    lit_look = np.percentile(stack, 95, axis=0)
    dark_look = np.percentile(stack, 10, axis=0)
    weight = mask[..., 0] > 0.5
    lit = [frame[weight].max(axis=1).mean() > 150 for frame in stack]
    out = []
    for frame, on in zip(stack, lit):
        if kind == "dead":
            new = dark_look
        elif kind == "stuck":
            new = lit_look
        elif kind == "dim":
            new = frame * 0.82 if on else frame
        elif kind == "tint":
            new = frame * np.float32([1.0, 0.82, 0.55]) if on else frame  # BGR: pulls the white to blue
        out.append(np.clip(frame * (1 - mask) + new * mask, 0, 255).astype(np.uint8))
    return out


def background(width, height, rng):
    """A dark, soft scene with no sharp detail, so it gives no false board features."""
    low = rng.normal(0, 1, (height // 64 + 2, width // 64 + 2, 3)).astype(np.float32)
    low = cv2.resize(low, (width, height), interpolation=cv2.INTER_CUBIC)
    base = np.float32([46, 40, 52]) + 14 * low
    return np.clip(base, 0, 255)


def card_spot(index, cols, card_size, rng):
    """Where a card sits on the scene, slightly turned and scaled, as a 2x3 matrix."""
    w, h = card_size
    cw, ch = w * CARD_SCALE, h * CARD_SCALE
    row, col = divmod(index, cols)
    cx = PAD + col * (cw + PAD) + cw / 2 + rng.uniform(-8, 8)
    cy = PAD + row * (ch + PAD) + ch / 2 + rng.uniform(-8, 8)
    M = cv2.getRotationMatrix2D((w / 2, h / 2), rng.uniform(-4, 4), CARD_SCALE * rng.uniform(0.95, 1.05))
    M[:, 2] += (cx - w / 2, cy - h / 2)
    return M


def write_video(path, frames, size, fps):
    ffmpeg = shutil.which("ffmpeg")
    if ffmpeg is None:
        import imageio_ffmpeg
        ffmpeg = imageio_ffmpeg.get_ffmpeg_exe()
    cmd = [ffmpeg, "-y", "-loglevel", "error", "-f", "rawvideo", "-pix_fmt", "bgr24", "-s", f"{size[0]}x{size[1]}",
           "-r", f"{fps}", "-i", "-", "-c:v", "libx264", "-crf", "20", "-pix_fmt", "yuv420p", str(path)]
    with subprocess.Popen(cmd, stdin=subprocess.PIPE) as proc:
        for frame in frames:
            proc.stdin.write(frame.tobytes())
        proc.stdin.close()
    if proc.returncode:
        raise SystemExit(f"ffmpeg failed on {path.name}")


def make_clip(name, spec, cards, masks, cutter, fps, seed):
    rng = np.random.default_rng(seed)
    boards, cols = spec["boards"], spec["cols"]
    rows = math.ceil(len(boards) / cols)
    w, h = cutter.size
    width = int(PAD + cols * (w * CARD_SCALE + PAD)) // 2 * 2
    height = int(PAD + rows * (h * CARD_SCALE + PAD)) // 2 * 2
    scene = background(width, height, rng)
    spots = [card_spot(i, cols, cutter.size, rng) for i in range(len(boards))]

    sources = []
    for board in boards:
        if isinstance(board, tuple):
            src, kind, seg = board
            sources.append(plant(cards[src], kind, masks[seg - 1]))
        else:
            sources.append(cards[board])

    frames = []
    for t in range(len(sources[0])):
        canvas = scene.copy()
        for frame_cards, M in zip(sources, spots):
            card = cv2.warpAffine(frame_cards[t], M, (width, height), flags=cv2.INTER_LINEAR).astype(np.float32)
            alpha = cv2.warpAffine(cutter.mask, M, (width, height))[..., None]
            canvas = canvas * (1 - alpha) + card * alpha
        if not spec["still"]:  # a slow hand-held drift of the whole picture
            shake = cv2.getRotationMatrix2D((width / 2, height / 2), 0.6 * math.sin(t / 23), 1.0)
            shake[:, 2] += (6 * math.sin(t / 17), 5 * math.cos(t / 29))
            canvas = cv2.warpAffine(canvas, shake, (width, height), borderMode=cv2.BORDER_REFLECT)
        canvas += rng.normal(0, 2.0, canvas.shape).astype(np.float32)
        frames.append(np.clip(canvas, 0, 255).astype(np.uint8))
    frames = [frames[0]] * spec.get("late", 0) + frames  # the test starts later than the standard
    write_video(VIDEOS / name, frames, (width, height), fps)


def expected_results():
    """The verdict each clip should get against standard_1_board.mp4#1."""
    answer = {}
    for name, spec in CLIPS.items():
        if name.startswith("standard"):
            continue
        verdicts = {}
        for n, board in enumerate(spec["boards"], 1):
            if isinstance(board, tuple):
                verdicts[n] = {"verdict": PLANTED[board[1]], "fault": f"{board[1]} segment {board[2]}"}
            else:
                verdicts[n] = {"verdict": SOURCE_FAULTS.get(board, "pass"), "source_board": board}
        answer[name] = {"ref": "standard_1_board.mp4#1", "test": f"{name}#all", "boards": verdicts}
    return answer


def main():
    panel = lc.Panel.load(TEMPLATE)
    cutter = Cutter(panel)
    places = track_source(panel)
    frames = list(lc.iter_frames(SOURCE))
    cards = {b: [cutter.cut(f, H) for f, H in zip(frames, places[b])] for b in places}
    fps = round(lc.video_fps(SOURCE))
    masks = None
    for seed, (name, spec) in enumerate(CLIPS.items()):
        make_clip(name, spec, cards, masks, cutter, fps, seed)
        print("made", name)
        if masks is None:  # the standard clip comes first: plant faults on the segments the tool sees in it
            masks = segment_masks(panel, cutter, fps)
    (VIDEOS / "expected.json").write_text(json.dumps(expected_results(), ensure_ascii=False, indent=2) + "\n",
                                          encoding="utf-8")


if __name__ == "__main__":
    main()
