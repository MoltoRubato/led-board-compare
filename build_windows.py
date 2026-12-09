#!/usr/bin/env python3
"""Build the offline Windows package: Python, OpenCV, numpy and the tool in one folder, zipped.

The person who gets the zip needs no internet and installs nothing. Run this once on a computer
with internet access:
  python3 build_windows.py
It writes dist/led_compare_win64.zip. Every file name in the zip is plain ASCII, because some unzip
programs on Chinese Windows garble Chinese file names.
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
APP_FILES = {"led_compare.py": "led_compare.py", "led_service.py": "led_service.py", "led_excel.py": "led_excel.py",
             "显示板比对工具.html": "page.html"}

# Batch files must be plain ASCII with CRLF line ends: cmd.exe reads them in the local code page.
BATCH_FILES = {
    "start.bat": ["@echo off", 'cd /d "%~dp0"', r"python\python.exe app\led_compare.py serve --open %*",
                  "if errorlevel 1 pause"],
    "watch.bat": ["@echo off", 'cd /d "%~dp0"', r"python\python.exe app\led_compare.py watch %*",
                  "if errorlevel 1 pause"],
    "compare.bat": [r'@"%~dp0python\python.exe" "%~dp0app\led_compare.py" compare %*'],
}


def download(url, target):
    """curl uses the system certificates, which some Python installs on macOS do not have."""
    if not target.exists():
        log.info("下载 %s", url)
        part = target.with_suffix(".part")
        subprocess.run(["curl", "--fail", "--location", "--silent", "--show-error", "--output", str(part), url], check=True)
        part.rename(target)
    return target


def build(cache, dist):
    cache.mkdir(parents=True, exist_ok=True)
    embed = download(f"https://www.python.org/ftp/python/{PYTHON}/python-{PYTHON}-embed-amd64.zip",
                     cache / f"python-{PYTHON}-embed-amd64.zip")
    wheels = cache / "wheels"
    subprocess.run([sys.executable, "-m", "pip", "download", "--quiet", "--only-binary=:all:", "--no-deps",
                    "--platform", "win_amd64", "--python-version", PYTHON.rsplit(".", 1)[0],
                    "--implementation", "cp", "--dest", str(wheels), *WHEELS], check=True)

    root = dist / "led_compare_win64"
    if root.exists():
        shutil.rmtree(root)
    python = root / "python"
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

    app = root / "app"
    app.mkdir()
    for source, name in APP_FILES.items():
        shutil.copyfile(HERE / source, app / name)
    (root / "templates").mkdir()
    for name, lines in BATCH_FILES.items():
        (root / name).write_bytes("\r\n".join(lines + [""]).encode("ascii"))

    archive = dist / "led_compare_win64.zip"
    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for path in sorted(root.rglob("*")):
            name = path.relative_to(dist).as_posix()
            if not name.isascii():
                raise SystemExit(f"文件名必须是英文: {name}")
            z.write(path, name)
    shutil.rmtree(root)
    log.info("完成：%s（%.0f MB）", archive, archive.stat().st_size / 1e6)
    return archive


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--cache", type=Path, default=HERE / "build", help="下载的文件放在这里，下次不用再下")
    parser.add_argument("--dist", type=Path, default=HERE / "dist")
    args = parser.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(message)s")
    build(args.cache, args.dist)


if __name__ == "__main__":
    main()
