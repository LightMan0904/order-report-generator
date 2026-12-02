from __future__ import annotations

import os
import shutil
import subprocess
from pathlib import Path


SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent

APP_NAME = "订单报告快速生成工具"
TEMPLATE_NAME = "测试报告模板.xlsx"

DIST_DIR = PROJECT_ROOT / "release"
WORK_DIR = PROJECT_ROOT / "_build_work"
SPEC_DIR = PROJECT_ROOT / "_build_spec"


def _sep() -> str:
    return ";" if os.name == "nt" else ":"


def _require_pyinstaller() -> str:
    exe = shutil.which("pyinstaller")
    if exe:
        return exe
    raise SystemExit(
        "未找到 pyinstaller。请先执行：pip install pyinstaller"
    )


def main() -> int:
    pyinstaller = _require_pyinstaller()

    icon_ico = PROJECT_ROOT / "resources" / "icons" / "icon.ico"
    icon_png = PROJECT_ROOT / "resources" / "icons" / "icon.png"
    template = PROJECT_ROOT / TEMPLATE_NAME

    if not template.exists():
        raise SystemExit(f"模板文件不存在: {template}")
    if not icon_ico.exists():
        raise SystemExit(f"图标文件不存在: {icon_ico}")
    if not icon_png.exists():
        raise SystemExit(f"图标文件不存在: {icon_png}")

    DIST_DIR.mkdir(parents=True, exist_ok=True)
    WORK_DIR.mkdir(parents=True, exist_ok=True)
    SPEC_DIR.mkdir(parents=True, exist_ok=True)

    cmd = [
        pyinstaller,
        "--onedir",
        "--windowed",
        "--clean",
        "--noconfirm",
        "--name", APP_NAME,
        "--distpath", str(DIST_DIR),
        "--workpath", str(WORK_DIR),
        "--specpath", str(SPEC_DIR),
        "--icon", str(icon_ico),
        "--add-data", f"{icon_ico}{_sep()}resources/icons",
        "--add-data", f"{icon_png}{_sep()}resources/icons",
        "--add-data", f"{template}{_sep()}.",
        "--hidden-import", "app.ui.main_window",
        "--hidden-import", "app.core.models",
        "--hidden-import", "app.core.validator",
        "--hidden-import", "app.core.workflow",
        "--hidden-import", "app.core.filename",
        "--hidden-import", "app.excel.writer",
        "--hidden-import", "app.excel.style_utils",
        "--hidden-import", "app.excel.template_handler",
        "--hidden-import", "app.parser.text_parser",
        "--hidden-import", "app.parser.rule_registry",
        "--hidden-import", "app.parser.rule_sets_default",
        "--hidden-import", "app.utils.logger",
        "--hidden-import", "app.utils.file_utils",
        "main.py",
    ]

    print("执行命令：")
    print(" ".join(cmd))
    return subprocess.run(cmd, cwd=PROJECT_ROOT).returncode


if __name__ == "__main__":
    raise SystemExit(main())
