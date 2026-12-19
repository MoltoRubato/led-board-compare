#!/usr/bin/env python3
"""Build the offline Windows package: Python, OpenCV, numpy and the tool in one folder, zipped.

The person who gets the zip needs no internet and installs nothing. Run this once on a computer
with internet access:
  python3 build_windows.py
It writes dist/LED_compare_win64.zip, and dist/LED_compare_win64_test.zip with the test videos too.

The operator sees a Chinese folder with one launcher and the instructions. Everything the tool runs
from sits in the folder `program` under plain ASCII names, so it works even if an unzip program
garbles the Chinese names.
"""

import argparse
import logging
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
PYTHON = "3.12.10"
WHEELS = ["numpy==2.4.4", "opencv-python-headless==4.13.0.92"]  # the versions the tool was checked with
log = logging.getLogger("build_windows")
ROOT = "显示板比对工具"
APP_FILES = {"led_compare.py": "led_compare.py", "led_service.py": "led_service.py", "led_excel.py": "led_excel.py",
             "显示板比对工具.html": "page.html"}
TEST_FILES = {"test_videos/known_faults_12_boards.mp4": "测试视频/已知故障_12块板.mp4",
              "test_videos/where_to_click.png": "测试视频/标哪四个角.png",
              "test_videos/standard_1_board.mp4": "测试视频/多种板数/标准_1块板.mp4",
              "test_videos/test_1_board_fail.mp4": "测试视频/多种板数/被测_1块板.mp4",
              "test_videos/test_4_boards_all_pass.mp4": "测试视频/多种板数/被测_4块板.mp4",
              "test_videos/test_6_boards_handheld.mp4": "测试视频/多种板数/被测_6块板_手持.mp4",
              "test_videos/test_10_boards.mp4": "测试视频/多种板数/被测_10块板.mp4",
              "test_videos/test_15_boards.mp4": "测试视频/多种板数/被测_15块板.mp4",
              "templates/sample_board.json": "program/templates/示例板.json"}

# Batch files must be plain ASCII with CRLF line ends: cmd.exe reads them in the local code page.
# "%~dp0." and not "%~dp0": a backslash right before the closing quote would escape the quote.
LAUNCHER = ["@echo off", 'cd /d "%~dp0program"',
            r'start "" /min python\python.exe app\led_compare.py serve --open --home "%~dp0."']
PROGRAM_BATCH_FILES = {
    "watch.bat": ["@echo off", 'cd /d "%~dp0"', r'python\python.exe app\led_compare.py watch --home "%~dp0.." %*',
                  "if errorlevel 1 pause"],
    "compare.bat": [r'@"%~dp0python\python.exe" "%~dp0app\led_compare.py" compare %*'],
}

GUIDE = """显示板比对工具 使用说明

这个工具把摄像头拍的视频里每一块被测板和标准板比对，判断合格、需复核还是不合格。
电脑要求：64 位 Windows 10 或 Windows 11。不用联网，不用安装。

一、打开工具
1. 右键点压缩包，选“全部解压缩”。不要在压缩包里面直接打开。
2. 打开解压出来的“显示板比对工具”文件夹，双击“启动比对工具”。
   如果出现“Windows 已保护你的电脑”，点“更多信息”，再点“仍要运行”。只有第一次会出现。
3. 浏览器会打开比对页面。任务栏里会多一个黑色窗口，那是比对程序，不要关闭它。
   页面关掉了也没关系，再双击“启动比对工具”就会重新打开。

二、做模板（每种板只做一次）
1. 在页面上点“设置”，再点“新建模板”。
2. 在“模板名”里填板子的型号。
3. 点“标准视频”旁边的框，选一段拍标准板的视频。也可以把视频拖到这个框里。
4. 在画面上点标准板显示屏的四个角。点错了就点“撤销”或“重标”。画面不清楚时，拖“换一帧”换一个画面。
5. 点“保存模板”。这段视频就是这个模板的标准视频。画面里有几块板时，在图上点哪一块是标准板。
   标准视频和被测视频要用同一台相机、同样的灯光和位置录。

三、自动比对（生产时用）
1. 在页面上点“设置”。
2. 视频文件夹：点“选择”，选摄像头保存视频的文件夹。
3. 结果文件夹：点“选择”，选放结果的文件夹。
4. 选模板。要换标准视频时，点“标准视频”旁边的框，选另一段视频，也可以把视频拖到这个框里。
   画面里有几块板时，在图上点哪一块是标准板。
5. 点“自动比对”，再点“开始”。之后每放进视频文件夹一段新视频，工具就自动比对，页面上马上显示结果。
   视频里的每一块板都和标准板比，板数由工具自己数。
6. 比对完的视频会移到视频文件夹里的“已比对”文件夹。打不开的视频会移到“出错”文件夹。
下次双击“启动比对工具”，会接着自动比对，不用再设置。

四、单次比对（只比手上的一段视频）
1. 在页面上点“单次比对”，选模板。
2. 用“设置里的标准”时，直接选被测视频，也可以把视频拖到框里。
   标准板也在这段视频里时，点“标准板在这段视频里”，选视频后在编号图上点哪一块是标准板。
3. 点“开始比对”。比完后可以把下一段视频拖到结果上面的框里，用同样的标准接着比。

五、结果在哪里
页面上点一段视频，可以看到每块坏板的原因和它在画面里的位置，还有“打开报告”“Excel”“文件夹”。
结果文件夹里每天有一个文件夹，名字是日期，例如 2026-12-10。里面有：
- 当日汇总.xlsx：当天每段视频、每块板的结果。页面上点“汇总表”打开。表里的链接可以打开详细报告。
- 每段视频一个文件夹，里面有 结果.xlsx、结果.txt（每块板一行，例如“2号 pass”“3号 fail”）、
  report.html（详细报告）和 编号.png（哪块板是几号）。
Excel 里的链接指向旁边的文件夹，所以不要只把 Excel 文件单独拷走。
要发给别人时，在页面上点“文件夹”，把这一整个文件夹拷走。

六、常见问题
- 少了板：检查摄像头有没有把所有板都拍全，板上有没有反光。
- 很多板需复核：标准视频和被测视频的灯光或相机位置可能不一样。用同样的条件重新录标准视频，在“设置”里重新选。
- 当日汇总表没有更新：Excel 正开着这个表时不能更新。关掉 Excel，下一段视频比对完就会更新。
- 其他软件要调用比对：打开 http://127.0.0.1:8765/api 看接口说明。
"""

TEST_GUIDE = """
七、测试（只有测试包有这一节）
“测试视频”文件夹里的“已知故障_12块板.mp4”有 12 块板，结果是已知的。
用它自己的 1 号板做标准时，正确结果是：
  3 号 不合格（段 11 该亮没亮）
  6 号 需复核（段 1、2 颜色或亮度偏差）
  11 号 不合格（段 17 不该亮却亮了）
  其他板都合格，1 号也合格。9 号板有一个白色段的颜色故障，摄像头看不出来，所以 9 号合格是对的。

测试自动比对：
1. 双击“启动比对工具”，在页面上点“设置”。
2. 模板选“示例板”。点“标准视频”旁边的框，选“测试视频”文件夹里的“已知故障_12块板.mp4”，再在图上点 1 号板。
3. 点“自动比对”，再点“开始”。
4. 把“已知故障_12块板.mp4”复制到视频文件夹。“设置”里视频文件夹旁边的“打开”可以打开这个文件夹。
5. 几秒后页面上会出现结果：3 号、11 号 不合格，4 号、6 号 需复核，其他板合格。
   “示例板”不是用这段视频做的，所以 4 号也是需复核，段的编号也和上面不一样。点这一行，看每块坏板的原因和位置。

测试新建模板和单次比对：
1. 在“设置”里点“新建模板”，模板名填“测试”。点“标准视频”旁边的框，选“已知故障_12块板.mp4”。
2. 照“标哪四个角.png”点左上角那块板显示屏的四个角，点“保存模板”。再在图上点 1 号板。
3. 点“单次比对”，模板选“测试”，点“标准板在这段视频里”，选“已知故障_12块板.mp4”。
4. 编号图上 1 号板已选好。点“开始比对”。
5. 结果应和上面一样，1 号是标准板，不判断。段的编号可能差一点，因为每次点的位置不完全一样。

测试不同板数：
“测试视频\多种板数”文件夹里有一段标准视频“标准_1块板.mp4”（只有 1 块标准板），
和 5 段被测视频，每段的板数不同。用“标准_1块板.mp4”做标准时，正确结果是：
  被测_1块板.mp4：1 号 不合格（段 12 该亮没亮）
  被测_4块板.mp4：4 块都合格
  被测_6块板_手持.mp4：2 号、6 号 不合格，4 号 需复核（段 29 偏暗）。相机在晃。
  被测_10块板.mp4：3 号 不合格（段 17 不该亮却亮了），8 号 不合格（段 29 该亮没亮）
  被测_15块板.mp4：8 号、11 号、14 号 不合格，4 号 需复核（段 12 颜色偏差）
  没写到的板都合格。
1. 在“设置”里模板选“示例板”。点“标准视频”旁边的框，选“标准_1块板.mp4”。
2. 点“自动比对”，再点“开始”。
3. 把 5 段被测视频复制到视频文件夹。页面上的结果应和上面一样。
"""


def download(url, target):
    """curl uses the system certificates, which some Python installs on macOS do not have."""
    if not target.exists():
        log.info("下载 %s", url)
        part = target.with_suffix(".part")
        subprocess.run(["curl", "--fail", "--location", "--silent", "--show-error", "--output", str(part), url], check=True)
        part.rename(target)
    return target


def fetch(cache):
    """The embeddable Python and the wheels, downloaded once into `cache`."""
    cache.mkdir(parents=True, exist_ok=True)
    embed = download(f"https://www.python.org/ftp/python/{PYTHON}/python-{PYTHON}-embed-amd64.zip",
                     cache / f"python-{PYTHON}-embed-amd64.zip")
    wheels = cache / "wheels"
    names = [spec.split("==")[0].replace("-", "_") + "-" + spec.split("==")[1] for spec in WHEELS]
    if not all(any(wheels.glob(f"{name}-*.whl")) for name in names):
        subprocess.run([sys.executable, "-m", "pip", "download", "--quiet", "--only-binary=:all:", "--no-deps",
                        "--platform", "win_amd64", "--python-version", PYTHON.rsplit(".", 1)[0],
                        "--implementation", "cp", "--dest", str(wheels), *WHEELS], check=True)
    return embed, wheels


def assemble(stage, embed, wheels):
    """The package folder, without test files."""
    program = stage / ROOT / "program"
    python = program / "python"
    site = python / "Lib" / "site-packages"
    site.mkdir(parents=True)
    with zipfile.ZipFile(embed) as z:
        z.extractall(python)
    for wheel in sorted(wheels.glob("*.whl")):
        with zipfile.ZipFile(wheel) as z:
            z.extractall(site)

    # Embedded Python reads its import path from the ._pth file only.
    (pth,) = python.glob("python3*._pth")
    stdlib = next(python.glob("python3*.zip")).name
    pth.write_text("\n".join([stdlib, ".", r"Lib\site-packages", r"..\app", ""]), encoding="ascii")

    app = program / "app"
    app.mkdir()
    for source, name in APP_FILES.items():
        shutil.copyfile(HERE / source, app / name)
    (program / "templates").mkdir()
    for name, lines in PROGRAM_BATCH_FILES.items():
        write_batch(program / name, lines)
    write_batch(stage / ROOT / "启动比对工具.bat", LAUNCHER)


def write_batch(path, lines):
    path.write_bytes("\r\n".join(lines + [""]).encode("ascii"))


def write_guide(path, text):
    """UTF-8 with a byte order mark and CRLF line ends: Notepad on every Windows version shows it right."""
    path.write_bytes(text.replace("\n", "\r\n").encode("utf-8-sig"))


def pack(stage, archive):
    part = archive.with_suffix(".part")
    with zipfile.ZipFile(part, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for path in sorted(stage.rglob("*")):
            name = path.relative_to(stage).as_posix()
            inside = name.removeprefix(f"{ROOT}/")
            if inside.startswith("program/") and not inside.startswith("program/templates/") and not inside.isascii():
                raise SystemExit(f"program 文件夹里的文件名必须是英文: {name}")
            z.write(path, name)  # zipfile marks non-ASCII names as UTF-8, which Windows 8 and later reads
    part.replace(archive)
    log.info("完成：%s（%.0f MB）", archive, archive.stat().st_size / 1e6)
    return archive


def build(cache, dist):
    embed, wheels = fetch(cache)
    stage = dist / "stage"
    if stage.exists():
        shutil.rmtree(stage)
    try:
        assemble(stage, embed, wheels)
        root = stage / ROOT
        write_guide(root / "使用说明.txt", GUIDE)
        product = pack(stage, dist / "LED_compare_win64.zip")
        for source, target in TEST_FILES.items():
            (root / target).parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(HERE / source, root / target)
        write_guide(root / "使用说明.txt", GUIDE + TEST_GUIDE)
        test = pack(stage, dist / "LED_compare_win64_test.zip")
    finally:
        shutil.rmtree(stage, ignore_errors=True)
    return product, test


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--cache", type=Path, default=HERE / "build", help="下载的文件放在这里，下次不用再下")
    parser.add_argument("--dist", type=Path, default=HERE / "dist")
    args = parser.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(message)s")
    build(args.cache, args.dist)


if __name__ == "__main__":
    main()
