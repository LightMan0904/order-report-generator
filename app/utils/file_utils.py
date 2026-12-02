import os
import subprocess
import sys
from pathlib import Path


def open_file_with_default_app(filepath: str):
    """用系统默认程序打开文件"""
    path = Path(filepath)
    if not path.exists():
        raise FileNotFoundError(f"文件不存在: {filepath}")
    if sys.platform == "win32":
        os.startfile(str(path))
    else:
        subprocess.run(["xdg-open", str(path)])


def open_folder(filepath: str):
    """在资源管理器中打开文件夹并选中文件"""
    path = Path(filepath)
    if sys.platform == "win32":
        subprocess.run(["explorer", "/select,", str(path)])
    else:
        subprocess.run(["xdg-open", str(path.parent)])