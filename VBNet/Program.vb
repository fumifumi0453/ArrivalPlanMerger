Imports System.IO
Imports System.Text

''' <summary>
''' 入荷予定ファイル自動更新ツールの入口（Main）。引数と設定を読み、処理を選んで呼び出す。
''' </summary>
''' <remarks>
''' <para>処理の中身はそれぞれのモジュールにある。</para>
''' <list type="bullet">
'''   <item>通常の処理・手配情報をマージ（--tehai）: <see cref="InputImporter"/>（受信フォルダの Excel を取り込む）</item>
'''   <item>再構成（--rebuild）: <see cref="PlanRebuilder"/>（old フォルダの分割CSV から入荷予定ファイルを作り直す）</item>
''' </list>
''' <para>終了コード（タスクスケジューラーやバッチファイルから結果を判定するのに使う）</para>
''' <list type="bullet">
'''   <item>0 = 成功（処理対象の Excel が無かったときも 0）</item>
'''   <item>1 = 一部失敗（失敗した受信 Excel は受信フォルダに残るので、次の実行で取り込み直す。再構成では、作り直せなかったフォルダがあった）</item>
'''   <item>2 = 設定エラー・知らない引数など、処理を始められなかった</item>
'''   <item>3 = 別の ArrivalPlanMerger が実行中だったので、何もしなかった</item>
''' </list>
''' </remarks>
Friend Module Program
    ''' <summary>入口。</summary>
    ''' <param name="args">
    ''' <list type="bullet">
    '''   <item>引数なし: 通常の処理。設定は exe と同じフォルダの settings.json</item>
    '''   <item><c>ArrivalPlanMerger.exe D:\設定\settings.json</c>: 通常の処理。設定ファイルを指定する（<c>--settings パス</c> でもよい）</item>
    '''   <item><c>ArrivalPlanMerger.exe --tehai</c>: 受信フォルダの Excel を手配情報として読み、仮の入荷予定ファイルを作る（<see cref="RunContext.TehaiMode"/>）</item>
    '''   <item><c>ArrivalPlanMerger.exe --rebuild</c>: 全オーダーの入荷予定ファイルを、old フォルダの分割CSV から作り直す</item>
    '''   <item><c>ArrivalPlanMerger.exe --rebuild A1 B2</c>: 指定したオーダーだけ作り直す</item>
    '''   <item><c>ArrivalPlanMerger.exe --rebuild --settings D:\設定\settings.json A1</c>: 再構成で設定ファイルを指定する</item>
    ''' </list>
    ''' 引数の読み方は <see cref="CommandLine"/> を参照。
    ''' </param>
    ''' <returns>終了コード（モジュールの説明を参照）</returns>
    Function Main(args As String()) As Integer
        ' Shift_JIS など、.NET の標準では使えない文字コードを使えるようにする（CSV の読み書き用）
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)

        Dim cl As CommandLine = CommandLine.Parse(args)

        ' settings.json の場所。指定が無ければ exe と同じフォルダ
        ' （カレントフォルダではなく exe の場所にするのは、ショートカットやタスクスケジューラーから起動しても同じ設定を読むため）
        Dim settingsPath As String = If(cl.SettingsPath, Path.Combine(AppContext.BaseDirectory, "settings.json"))
        Dim lockFile As FileStream = Nothing

        Try
            Dim appSettings As Settings = LoadSettingsAndOpenLog(settingsPath)
            ' 引数の誤りは、ログを開いてからエラーにする（打ち間違いを黙って無視しない）
            If cl.ErrorMessage IsNot Nothing Then
                Throw New InvalidOperationException(cl.ErrorMessage)
            End If

            ' 二重起動の防止。ログを開いた後に行うので、「別の実行中」もログに残る
            lockFile = RunLock.TryAcquire()
            If lockFile Is Nothing Then
                Log("[エラー] 別の ArrivalPlanMerger が実行中のため、何もせずに終了します。")
                Return 3
            End If

            If cl.Rebuild Then
                ' 再構成（受信フォルダは見ない。ロックは通常の処理と同じものを使い、同時に動かないようにする）
                ' 再構成は old の分割CSV だけを読むので、--tehai は関係ない
                If cl.Tehai Then Log("再構成では --tehai は使いません（old の分割CSV から作り直します。old\手配 は読みません）")
                Dim failed As Integer = PlanRebuilder.Run(appSettings, SettingsLoader.GetEncoding(appSettings.CsvEncoding), cl.RebuildOrders)
                Return If(failed = 0, 0, 1)
            End If

            ' 通常の処理・手配情報をマージ（--tehai）
            Return InputImporter.Run(appSettings, cl.Tehai)
        Catch ex As Exception
            ' 設定の誤りなど（InvalidOperationException）は原因のメッセージだけ、
            ' それ以外の想定外のエラーは、調査できるようスタックトレースなどの詳細も出す
            Log(If(TypeOf ex Is InvalidOperationException, $"[致命的エラー] {ex.Message}", $"[致命的エラー] {ex}"))
            Return 2
        Finally
            ' ロックとログは、どの終わり方でも必ず閉じる（ロックは閉じた時点で次の実行が取れるようになる）
            lockFile?.Dispose()
            Logger.Close()
        End Try
    End Function

    ''' <summary>
    ''' 設定を読み、ログを開く。
    ''' </summary>
    ''' <remarks>
    ''' <para>ログの保存日数・上限サイズは設定から読むので、設定を読んでからログを開きたい。
    ''' しかし設定の誤りもログに残したいので、設定の確認（Load）が失敗しても Finally でログは開く。</para>
    ''' <para>そのとき、項目の値の確認（Validate）を通らない設定でも、JSON として読めれば
    ''' ログの設定だけはそこから使う（LoadRaw）。JSON として読めなければ既定値でログを開く。</para>
    ''' <para>Load の中で出したログ（カレントフォルダなど）は、ログを開く前なので Logger がためておき、開いたときにまとめて書く。
    ''' 設定の誤りは例外のまま呼び出し元へ伝わり、ログを開いた後に Main の Catch でログに書く。</para>
    ''' </remarks>
    ''' <param name="settingsPath">settings.json のパス</param>
    ''' <returns>確認済みで、相対パスを絶対パスに変換した設定</returns>
    ''' <exception cref="InvalidOperationException">設定に誤りがあるとき（呼び出し元で終了コード 2 にする）</exception>
    Private Function LoadSettingsAndOpenLog(settingsPath As String) As Settings
        Try
            Return SettingsLoader.Load(settingsPath)
        Finally
            Dim logSettings As New Settings()
            Try
                logSettings = SettingsLoader.LoadRaw(settingsPath)
            Catch
                ' 読めなければ既定値のまま
            End Try
            Logger.Open(logSettings.LogRetentionDays, logSettings.LogMaxSizeKB)
        End Try
    End Function
End Module
