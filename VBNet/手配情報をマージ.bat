@echo off
rem 手配情報をマージ: 受信フォルダの Excel を手配情報として読み、入荷予定ファイルにマージします（仮の入荷予定ファイルを作ります）
rem   ArrivalPlanMerger.exe --tehai を実行します
rem   受信ファイルを長い間受け取れず、入荷予定ファイルの更新が空いてしまったときに使います
rem   入荷予定ファイルに無い行を追加するだけで、既にある行は値も状態も変えません（手配の後で分納になることがあるため）
rem   settings.json の TehaiColumnMap で列の値を写し（例: 手配個数 → 納品個数）、TehaiRowFilters があれば抽出条件はそれを使います
rem   状態の列: 追加した行（入荷済みの行）は「完納」。ほかの行は変えません。フォルダ名も変えません
rem settings.json を指定するときは、引数に付けて実行します（例: 手配情報をマージ.bat D:\設定\settings.json）
rem settings.json の相対パスは、このバッチを実行したときのカレントフォルダが基準です（通常の実行と同じ）

echo 【手配情報をマージ】受信フォルダの Excel を「手配情報」として読み、入荷予定ファイルにマージします。
echo  ・入荷予定ファイルに無い行を追加するだけです。既にある行は、値も状態も変えません。
echo  ・手配情報で追加した行（入荷済みの行）は「完納」になります。
echo  ・フォルダ名（【完納】の印）は変えません。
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
