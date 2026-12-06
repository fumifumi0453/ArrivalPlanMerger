@echo off
rem ダブルクリックやタスクスケジューラから実行するためのランチャー
rem 終了コード（スクリプトの終了コードをそのまま返す）: 0 = 成功 / 1 = 一部失敗 / 2 = 設定エラーなど / 3 = 別の実行中
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0ArrivalPlanMerger.ps1"
set RC=%ERRORLEVEL%
if not "%~1"=="/nopause" pause
exit /b %RC%
