@echo off
rem 強制実行: 受信 Excel に出力列（OutputColumns）が無くても取り込みます（ArrivalPlanMerger.exe --allow-missing-columns）
rem 無い列は分割CSVに入れず、入荷予定ファイルではその列を前の値のままにします（新しく追加した行は空）
rem オーダー番号・キー（品番など）・オーダー名・抽出条件の列が無いときは、このバッチでもエラーになります
rem settings.json を指定するときは、引数に付けて実行します（例: 強制実行.bat D:\設定\settings.json）
rem settings.json の相対パスは、このバッチを実行したときのカレントフォルダが基準です（通常の実行と同じ）

echo 受信 Excel に出力列が無くても取り込みます。
echo 無い列は、入荷予定ファイルの値をそのままにします（新しく追加した行は空になります）。
echo オーダー番号・キー・オーダー名・抽出条件の列が無いときは、今までどおりエラーになります。
set ANSWER=
set /p ANSWER=続けますか？ (Y/N): 
if /i not "%ANSWER%"=="Y" (
    echo 中止しました。
    pause
    exit /b 0
)

"%~dp0ArrivalPlanMerger.exe" --allow-missing-columns %*
echo.
echo 終了コード: %ERRORLEVEL%（0 = 成功 / 1 = 一部失敗 / 2 = 設定エラー / 3 = 別の実行中）
echo ログは exe と同じフォルダの logs にあります。
pause
