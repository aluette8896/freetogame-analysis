@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo FreeToGame 数据更新：采集全量详情 -> 清洗 -> 分析 -> 导出
echo 预计约 5-8 分钟，期间请保持网络连接。
echo ============================================================
python main.py update
if errorlevel 1 (
  echo.
  echo [错误] 更新未完成，请查看上方输出；已有原始数据与上次成果不会被删除。
  pause
  exit /b 1
)
echo.
echo 更新完成。请打开 output\freetogame_research.xlsx 查看最新结果。
pause
