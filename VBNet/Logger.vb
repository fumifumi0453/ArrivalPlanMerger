Imports System.IO
Imports System.Text

''' <summary>
''' ログ。画面（コンソール）と、exe と同じフォルダの logs\yyyyMMdd.log の両方に書く。
''' </summary>
''' <remarks>
''' <para>exe の場所に logs フォルダを作れない・書き込めないとき（Program Files に置いた場合など）は、
''' %LOCALAPPDATA%\ArrivalPlanMerger\logs に書く。どちらにも書けなければ画面にだけ出す。
''' 二重起動を防ぐロックファイルは、ログの場所によらず exe と同じフォルダの logs に置く（Program.TryLockRun）。</para>
''' <para>VB のモジュール（Module）なので、ほかのクラスからは <c>Log("…")</c> だけで呼べる（C# 版の using static と同じ）。</para>
''' <para>ログの保存日数・上限サイズは設定から読むので、設定を読む前はファイルを開けない。
''' そのため <see cref="Open"/> より前に出したメッセージはためておき、開いたときにまとめて書く。</para>
''' <para>ログファイルは UTF-8（BOM なし）、改行は CRLF。1行ずつすぐ書き込む（途中で落ちても、そこまでのログは残る）。</para>
''' </remarks>
Friend Module Logger
    ' 開いているログファイル。Open する前と Close した後は Nothing
    Private _log As StreamWriter

    ' ログを開く前に出したメッセージ（開いたときにまとめて書く）
    Private ReadOnly _pendingLog As New List(Of String)()

    ''' <summary>
    ''' ログを1行出す。先頭に日時（yyyy/MM/dd HH:mm:ss）を付ける。
    ''' </summary>
    ''' <param name="message">メッセージ。エラーは "[エラー]"、警告は "[警告]" で始める決まりにしている（ログを検索しやすくするため）</param>
    Friend Sub Log(message As String)
        Dim line As String = $"{DateTime.Now:yyyy/MM/dd HH:mm:ss} {message}"
        Console.WriteLine(line)
        If _log IsNot Nothing Then
            _log.WriteLine(line)
        Else
            _pendingLog.Add(line)   ' まだログファイルを開いていない
        End If
    End Sub

    ''' <summary>
    ''' ログファイルを開く。
    ''' ・保存日数より古いログは削除する
    ''' ・その日のログが上限サイズを超えていたら yyyyMMdd_1.log, _2.log … に切り替える
    ''' </summary>
    ''' <remarks>
    ''' <para>ログファイルは日付ごと（実行した日の yyyyMMdd.log）。同じ日に何回実行しても、同じファイルに追記する。</para>
    ''' <para>上限サイズを超えたファイルには追記しないので、1つのファイルは上限サイズを大きく超えない
    ''' （1回の実行で出す分だけ超えることはある）。</para>
    ''' </remarks>
    ''' <param name="retentionDays">
    ''' 保存日数。最終更新日時がこの日数より前のログ（*.log）を削除する。0 以下なら削除しない。
    ''' 例: 30 なら、今日の30日前の0時より前に最後に書かれたログを削除する
    ''' </param>
    ''' <param name="maxSizeKB">1ファイルの上限サイズ（KB）。0 以下なら上限なし</param>
    Friend Sub Open(retentionDays As Integer, maxSizeKB As Integer)
        ' logs フォルダは exe と同じ場所（カレントフォルダではない。どこから実行しても同じ場所にログが残るように）。
        ' 書けなければ %LOCALAPPDATA%\ArrivalPlanMerger\logs
        ' （%LOCALAPPDATA% のフォルダが無いアカウントでは GetFolderPath が空文字を返す。
        '   そのまま使うとカレントフォルダの下に作ってしまうので、候補にしない）
        Dim failures As New List(Of String)()
        Dim dirs As New List(Of String) From {Path.Combine(AppContext.BaseDirectory, "logs")}
        Dim localAppData As String = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)
        If localAppData.Length > 0 Then dirs.Add(Path.Combine(localAppData, "ArrivalPlanMerger", "logs"))
        For Each dir As String In dirs
            Try
                OpenIn(dir, retentionDays, maxSizeKB)
                Exit For
            Catch ex As Exception When TypeOf ex Is IOException OrElse TypeOf ex Is UnauthorizedAccessException
                failures.Add($"{dir} ({ex.Message})")
            End Try
        Next
        For Each f In failures
            Log($"[警告] ログフォルダに書き込めません: {f}")
        Next
        If _log Is Nothing Then Log("[警告] ログファイルに書き込めないため、画面にだけ出力します。")
    End Sub

    ''' <summary>指定したフォルダでログファイルを開く（<see cref="Open"/> の本体）。開けなければ例外</summary>
    Private Sub OpenIn(dir As String, retentionDays As Integer, maxSizeKB As Integer)
        Directory.CreateDirectory(dir)

        ' 古いログを削除する（削除したファイル名は、ログを開いた後に書く）
        Dim deleted As New List(Of String)()
        If retentionDays > 0 Then
            Dim limit As DateTime = DateTime.Now.Date.AddDays(-retentionDays)
            For Each f In Directory.GetFiles(dir, "*.log")
                Try
                    If File.GetLastWriteTime(f) < limit Then
                        File.Delete(f)
                        deleted.Add(Path.GetFileName(f))
                    End If
                Catch
                    ' 消せないログは次回に回す
                End Try
            Next
        End If

        ' 書き込むファイルを決める。yyyyMMdd.log が上限サイズ以上なら yyyyMMdd_1.log、それも上限以上なら _2.log … と、
        ' 上限に達していない（または、まだ無い）ファイルが見つかるまで番号を進める
        Dim baseName As String = DateTime.Now.ToString("yyyyMMdd")
        Dim logPath As String = Path.Combine(dir, baseName & ".log")
        Dim maxBytes As Long = If(maxSizeKB > 0, CLng(maxSizeKB) * 1024L, Long.MaxValue)
        Dim n As Integer = 1
        While File.Exists(logPath) AndAlso New FileInfo(logPath).Length >= maxBytes
            logPath = Path.Combine(dir, $"{baseName}_{n}.log")
            n += 1
        End While

        ' 削除したログの名前は、開く前のメッセージとして一緒に書く
        If deleted.Count > 0 Then Log($"古いログを削除: {String.Join(", ", deleted)}")

        ' ほかのプロセス（同時に起動されたもう1つ）も同じログに書けるよう、共有モードで開く
        ' （書けないと「別の実行中」をログに残せず、ロックの確認より前に失敗してしまう）
        Dim logStream As New FileStream(logPath, FileMode.Append, FileAccess.Write, FileShare.ReadWrite)
        Dim writer As New StreamWriter(logStream, New UTF8Encoding(False)) With {.AutoFlush = True, .NewLine = vbCrLf}

        ' 開く前にためておいたメッセージを書く。書けなければ閉じてから例外を投げ、次の候補のフォルダを試してもらう
        ' （_log に入れるのは書けた後。途中で失敗したファイルを開いたままにしない）
        Try
            For Each line In _pendingLog
                writer.WriteLine(line)
            Next
        Catch
            Try
                writer.Dispose()
            Catch
                ' 閉じるときの書き込みも失敗することがある（ファイルは閉じられる）
            End Try
            Throw
        End Try
        _log = writer
        _pendingLog.Clear()
    End Sub

    ''' <summary>ログを閉じる。開いていなければ何もしない（何度呼んでもよい）</summary>
    Friend Sub Close()
        _log?.Dispose()
        _log = Nothing
    End Sub
End Module
