@echo off
rem 強制実行（手配情報モード）: 受信フォルダの Excel を手配情報として読み、仮の入荷予定ファイルを作ります
rem   ArrivalPlanMerger.exe --tehai を実行します
rem   受信ファイルを長い間受け取れず、入荷予定ファイルの更新が空いてしまったときに使います
rem   今の入荷予定ファイルの値を優先し、手配情報は「無い行の追加」と「空のセルを埋める」のにだけ使います
rem   状態の列: 増えた行は「新規」、手配情報に有る行は空、無い行は「完納」。フォルダ名は変えません
rem settings.json を指定するときは、引数に付けて実行します（例: 強制実行.bat D:\設定\settings.json）
rem settings.json の相対パスは、このバッチを実行したときのカレントフォルダが基準です（通常の実行と同じ）

echo 受信フォルダの Excel を「手配情報」として読み、仮の入荷予定ファイルを作ります。
echo  ・今の入荷予定ファイルの値を優先し、手配情報は無い行の追加と空のセルを埋めるのにだけ使います。
echo  ・手配情報に無い行は「完納」になります。フォルダ名（【完納】の印）は変えません。
echo 受信フォルダに手配情報の Excel だけが入っていることを確認してください。
set ANSWER=
set /p ANSWER=続けますか？ (Y/N): 
if /i not "%ANSWER%"=="Y" (
    echo 中止しました。
    pause
    exit /b 0
)

"%~dp0ArrivalPlanMerger.exe" --tehai %*
echo.
echo 終了コード: %ERRORLEVEL%（0 = 成功 / 1 = 一部失敗 / 2 = 設定エラー / 3 = 別の実行中）
echo ログは exe と同じフォルダの logs にあります。
pause
