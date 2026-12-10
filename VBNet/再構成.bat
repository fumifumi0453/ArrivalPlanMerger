@echo off
rem 入荷予定ファイルの再構成
rem 各オーダーフォルダの old にある分割CSVを、古い順に今の仕様で取り込み直して、入荷予定ファイルを作り直します。
rem オーダー番号を付けて実行すると、そのオーダーだけ作り直します（例: 再構成.bat A1 B2）
rem settings.json の相対パスは、このバッチを実行したときのカレントフォルダが基準です（通常の実行と同じ）

echo 入荷予定ファイルを、old フォルダの分割CSVから作り直します。
if not "%~1"=="" echo 対象のオーダー: %*
echo 今の入荷予定ファイルは backup フォルダに保存されます。
echo 手で入力した値（メモの列など）は引き継がれません。
set ANSWER=
set /p ANSWER=続けますか？ (Y/N): 
if /i not "%ANSWER%"=="Y" (
    echo 中止しました。
    pause
    exit /b 0
)

"%~dp0ArrivalPlanMerger.exe" --rebuild %*
echo.
echo 終了コード: %ERRORLEVEL%（0 = 成功 / 1 = 作り直せなかったフォルダあり / 2 = 設定エラー / 3 = 別の実行中）
pause
