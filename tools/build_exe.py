# -*- coding: utf-8 -*-
"""构建最终版单文件 EXE，并执行冻结包自检与 SHA-256 清单生成。"""
from __future__ import annotations

import argparse
import os
from pathlib import Path
import shutil
import subprocess
import sys

from write_checksums import write_checksums

ROOT = Path(__file__).resolve().parent.parent
DIST = ROOT / "dist"
EXE = DIST / "PDFDuplexPrint.exe"


def build(python: Path) -> Path:
    if not python.is_file():
        raise RuntimeError(f"Python 解释器不存在：{python}")

    subprocess.run(
        [str(python), "-c", "import PyInstaller, fitz, webview, pywinauto"],
        cwd=ROOT,
        check=True,
    )

    DIST.mkdir(exist_ok=True)
    if EXE.exists():
        EXE.unlink()
    legacy_dir = DIST / "PDFDuplexPrint"
    if legacy_dir.exists():
        shutil.rmtree(legacy_dir)
    checksums = DIST / "SHA256SUMS.txt"
    if checksums.exists():
        checksums.unlink()

    command = [
        str(python), "-m", "PyInstaller",
        "--noconfirm", "--clean", "--windowed", "--onefile",
        "--name", "PDFDuplexPrint",
        "--icon", "app_icon.ico",
        "--version-file", "tools/version_info.txt",
        "--collect-all", "webview",
        "--collect-all", "pywinauto",
        "--collect-all", "comtypes",
        "--hidden-import", "webview.platforms.winforms",
        "--add-data", "app_icon.ico;.",
        "--add-data", "webapp/static;webapp/static",
        "pdf_duplex_print.py",
    ]
    subprocess.run(command, cwd=ROOT, check=True)
    if not EXE.is_file():
        raise RuntimeError(f"构建结束但未找到 EXE：{EXE}")

    result_file = ROOT / "build" / "frozen-self-check.txt"
    result_file.parent.mkdir(exist_ok=True)
    if result_file.exists():
        result_file.unlink()
    env = os.environ.copy()
    env["PDF_DUPLEX_SELF_CHECK_FILE"] = str(result_file)
    completed = subprocess.run(
        [str(EXE), "--self-check"], cwd=ROOT, env=env, timeout=120, check=False,
    )
    if not result_file.is_file():
        raise RuntimeError("冻结包自检没有生成结果文件")
    result = result_file.read_text(encoding="utf-8")
    print(result, end="")
    if completed.returncode != 0 or not result.startswith("ok=True\n"):
        raise RuntimeError(f"冻结包自检失败，退出码：{completed.returncode}")

    write_checksums(str(DIST))
    print(f"[OK] 单文件 EXE、自检和 SHA-256 清单已完成：{EXE}")
    return EXE


def main() -> int:
    # GitHub Windows Runner 的 stdout/stderr 可能是 cp1252；中文成功信息或
    # 异常路径若直接打印，会在构建和自检已经成功后仍抛出 UnicodeEncodeError。
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")
        except (AttributeError, OSError, ValueError):
            pass
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--python", type=Path, default=Path(sys.executable),
        help="用于构建的 Python 解释器（默认：当前解释器）",
    )
    args = parser.parse_args()
    try:
        build(args.python.resolve())
    except (OSError, RuntimeError, subprocess.CalledProcessError) as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
