@echo off
setlocal
cd /d "%~dp0"

echo ============================================
echo 订单报告快速生成工具 - PyInstaller 打包
echo ============================================

python build.py

echo.
echo ============================================
echo 打包完成！
echo 输出位置: release\订单报告快速生成工具\
echo 构建目录: _build_work\
echo Spec目录: _build_spec\
echo ============================================
pause
