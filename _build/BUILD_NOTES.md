# 打包说明

本项目已整理为可直接运行的源码版，并补充了 Windows 下的一键打包脚本：

- `build.py`：使用 PyInstaller 打包为可执行程序
- `build.bat`：Windows 下直接双击执行

打包前请先安装依赖：

```bash
pip install -r requirements.txt
pip install pyinstaller
```

然后在 Windows 上运行：

```bat
build.bat
```

打包输出位于 `release/订单报告快速生成工具/` 目录。
