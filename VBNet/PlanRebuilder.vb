Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions

''' <summary>
''' 入荷予定ファイルの再構成。各オーダーフォルダの old にある分割CSV（今までに取り込んだもの）を、
''' 古い順に今の仕様で取り込み直して、入荷予定ファイルを作り直す。
''' </summary>
''' <remarks>
''' <para>起動のしかた: <c>ArrivalPlanMerger.exe --rebuild</c>（全オーダー）、<c>ArrivalPlanMerger.exe --rebuild A1 B2</c>（指定したオーダーだけ）。
''' 受信フォルダは見ない（受信ファイルの取り込みと完納処理は行わない）。</para>
''' <para>使いどころ: 以前の版で取り込んだせいで、入荷予定ファイルに重複した行や古い形の値（「1.」、米国形式の日付など）が
''' 残ってしまったとき、今の仕様で取り込み直した状態にそろえる。</para>
''' <para>オーダーフォルダ1つずつの流れ</para>
''' <list type="number">
'''   <item>old の分割CSV を、ファイル名の日時（{order}_yyyyMMdd_HHmmss.csv）の古い順に並べる</item>
'''   <item>空の入荷予定ファイルから始めて、分割CSV を1つずつマージする（<see cref="PlanMerger.Merge"/>。受信ファイル1つずつ取り込んだのと同じ）。
'''         作業は一時フォルダで行うので、途中で失敗しても今の入荷予定ファイルは変わらない</item>
'''   <item>全部できたら、今の入荷予定ファイルを backup に保存してから、作り直したファイルで置き換える</item>
''' </list>
''' <para>今の仕様に合わせるところ</para>
''' <list type="bullet">
'''   <item>入荷予定ファイルの列は今の OutputColumns になる。OutputColumns に無い列は取り込まない。
'''         分割CSV に無い列は、その分割CSV では前の値のまま（新しい行は空。手配情報 --tehai で Excel に無い列を飛ばしたときと同じ）。
'''         例: 分納回数の列が無かったころの分割CSV は、分納回数が空白 = KeyBlankValues の「1」として照合される</item>
'''   <item>値全体が「1.」のような最後に小数点だけが付いた整数は「1」に、米国形式の日付（12/4/2026）は今の形式（2026/12/4）にする
'''         （以前の版が分割CSV に書いた値。今の版で受信 Excel を読んだときと同じ値になる）</item>
'''   <item>状態の列（新規・空・完納）は、最後の分割CSV で決まる（受信ファイルごとの判定）</item>
'''   <item>最終更新日は、その行を最後に取り込んだ分割CSV の日時（ファイル名の日時。無ければファイルの更新日時）</item>
''' </list>
''' <para>できないこと</para>
''' <list type="bullet">
'''   <item>手で入力した値（メモの列、受信ファイルから取り込まない列）は引き継がない。今のファイルは backup に残るので、必要ならそこから写す</item>
'''   <item>抽出条件（RowFilters）は掛け直さない（分割CSV には、条件に使った列が入っていないことがあるため）</item>
'''   <item>old に無い取り込み（old フォルダを作る前、手で消した分割CSV）は戻らない</item>
''' </list>
''' <para>フォルダ名（オーダー名・【完納】の印）は変えない。</para>
''' </remarks>
Friend Module PlanRebuilder
    ''' <summary>
    ''' 再構成を行う。
    ''' </summary>
    ''' <param name="s">設定</param>
    ''' <param name="enc">分割CSV の文字コード（CsvEncoding）</param>
    ''' <param name="orders">作り直すオーダー番号。空なら全オーダー（old に分割CSV があるオーダーフォルダすべて）</param>
    ''' <returns>作り直せなかったフォルダの数（指定したのに見つからなかったオーダーも数える）</returns>
    Friend Function Run(s As Settings, enc As Encoding, orders As IReadOnlyCollection(Of String)) As Integer
        Log(If(orders.Count = 0,
            "--- 入荷予定ファイルの再構成（全オーダー） ---",
            $"--- 入荷予定ファイルの再構成（{String.Join(", ", orders)}） ---"))
        If Not Directory.Exists(s.OrderRootFolder) Then
            Log($"[エラー] オーダーフォルダの親フォルダがありません: {s.OrderRootFolder}")
            Return 1
        End If

        ' 指定されたオーダー番号のうち、見つかったもの（最後に、見つからなかったものを知らせる）
        Dim found As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim rebuilt As Integer = 0, failed As Integer = 0

        ' ログが毎回同じ順番になるよう、フォルダ名の順（数字は数値として比べる）に処理する
        For Each folder In Directory.GetDirectories(s.OrderRootFolder) _
                .OrderBy(Function(d) FileUtil.NaturalSortKey(Path.GetFileName(d)), StringComparer.OrdinalIgnoreCase)
            Dim folderName As String = Path.GetFileName(folder)

            ' old に分割CSV があるフォルダだけが対象（作業用のフォルダなど、オーダー以外のフォルダは分割CSV が無いので対象外になる）
            Dim csvs = ListSplitFiles(folder, s)
            If csvs.Count = 0 Then Continue For

            Try
                ' オーダー番号は分割CSV のオーダー番号の列から取る（フォルダ名は使えない文字を _ にしているので、元の番号と違うことがある）
                ' 列が無い古い分割CSV だけのときは、フォルダ名で代わりにする（マージの中では、別のオーダーの行の確認にだけ使う）
                Dim order As String = If(OrderOf(csvs, s, enc), folderName)

                ' オーダー番号を指定したときは、そのオーダーのフォルダだけ
                ' （"A/1" を指定しても、フォルダ名の "A_1：…" で見つかるよう、フォルダ名とも比べる）
                If orders.Count > 0 Then
                    Dim hit As String = orders.FirstOrDefault(
                        Function(o) String.Equals(o, order, StringComparison.OrdinalIgnoreCase) OrElse OrderFolders.NameMatches(s, folderName, o))
                    If hit Is Nothing Then Continue For
                    found.Add(hit)
                End If

                Log($"オーダー {order}（{folderName}）: 分割CSV {csvs.Count} 件から作り直します")
                RebuildFolder(folder, order, csvs, s, enc)
                rebuilt += 1
            Catch ex As Exception
                ' このフォルダの入荷予定ファイルは変わっていない（置き換えは最後にだけ行う）
                failed += 1
                Log($"[エラー] {folderName}: 作り直せませんでした。入荷予定ファイルはそのままです ({ex.Message})")
            End Try
        Next

        ' 指定したのに見つからなかったオーダー
        Dim missing As List(Of String) = orders.Where(Function(o) Not found.Contains(o)).ToList()
        If missing.Count > 0 Then
            failed += missing.Count
            Log($"[エラー] old に分割CSV があるオーダーフォルダが見つかりません: {String.Join(", ", missing)}")
        End If

        Log($"再構成の完了: {rebuilt} 件作り直し / {failed} 件失敗")
        Return failed
    End Function

    ''' <summary>
    ''' オーダーフォルダの old にある分割CSV を、古い順に並べて返す（パスと、その分割CSV を作った日時）。
    ''' </summary>
    ''' <remarks>
    ''' <para>old の場所は通常の処理（⑦）と同じ: OldFolder がフォルダ名だけなら「オーダーフォルダ\OldFolder」、
    ''' 絶対パスなら「OldFolder\オーダーフォルダ名」。絶対パスのときは、完納の印を外した名前のフォルダも見る
    ''' （完納になる前に移した分割CSV は、印の無い名前のフォルダにあるため）。</para>
    ''' <para>日時はファイル名の yyyyMMdd_HHmmss（SplitFileNameFormat の {timestamp}）。名前に無ければファイルの更新日時。
    ''' 同じ日時のものはファイル名の順（同じ秒に作った2つ目には _2 が付くので、元の順番になる）。</para>
    ''' <para>OldFolder が空でオーダーフォルダの直下を見るときに、以前の CSV 版の入荷予定ファイル（入荷予定.csv）を取り込まないよう除く。</para>
    ''' <para>old の直下だけを見る。手配情報（--tehai）の分割CSV は old\手配 に置いているので、再構成では取り込まない
    ''' （手配情報は仮の情報なので、受信ファイルとして取り込み直すと、受信ファイルの値を上書きしてしまう）。</para>
    ''' </remarks>
    Private Function ListSplitFiles(folder As String, s As Settings) As List(Of (Path As String, Time As Date))
        Dim dirs As New List(Of String)()
        If Path.IsPathRooted(s.OldFolder) Then
            Dim name As String = Path.GetFileName(folder)
            dirs.Add(Path.Combine(s.OldFolder, name))
            If Not String.IsNullOrEmpty(s.CompletedFolderPrefix) AndAlso name.StartsWith(s.CompletedFolderPrefix, StringComparison.OrdinalIgnoreCase) Then
                dirs.Add(Path.Combine(s.OldFolder, name.Substring(s.CompletedFolderPrefix.Length)))
            End If
        Else
            dirs.Add(Path.Combine(folder, s.OldFolder))
        End If

        Dim legacyPlan As String = Path.ChangeExtension(s.PlanFileName, ".csv")
        Return dirs.Where(Function(d) Directory.Exists(d)) _
            .SelectMany(Function(d) Directory.GetFiles(d, "*.csv")) _
            .Where(Function(f) Not String.Equals(Path.GetFileName(f), legacyPlan, StringComparison.OrdinalIgnoreCase)) _
            .Select(Function(f) (Path:=f, Time:=TimeOf(f))) _
            .OrderBy(Function(x) x.Time) _
            .ThenBy(Function(x) FileUtil.NaturalSortKey(Path.GetFileName(x.Path)), StringComparer.OrdinalIgnoreCase) _
            .ToList()
    End Function

    ' ファイル名の中の yyyyMMdd_HHmmss（前後が数字でないもの）
    Private ReadOnly Timestamp As New Regex("(?<![0-9])([0-9]{8})_([0-9]{6})(?![0-9])", RegexOptions.CultureInvariant)

    ''' <summary>分割CSV を作った日時。ファイル名の yyyyMMdd_HHmmss、無ければ（日時として読めなければ）ファイルの更新日時。</summary>
    ''' <remarks>オーダー番号に同じ形の数字が入っていても取り違えないよう、ファイル名の一番後ろにあるものを使う。</remarks>
    Private Function TimeOf(filePath As String) As Date
        Dim m As Match = Timestamp.Matches(Path.GetFileNameWithoutExtension(filePath)).LastOrDefault()
        Dim t As Date
        If m IsNot Nothing AndAlso Date.TryParseExact(m.Groups(1).Value & m.Groups(2).Value, "yyyyMMddHHmmss",
                CultureInfo.InvariantCulture, DateTimeStyles.None, t) Then
            Return t
        End If
        Return File.GetLastWriteTime(filePath)
    End Function

    ''' <summary>
    ''' 分割CSV のオーダー番号の列（OrderNoColumn）にある、最初の空でない値。どの分割CSV にも無ければ Nothing。
    ''' </summary>
    Private Function OrderOf(csvs As List(Of (Path As String, Time As Date)), s As Settings, enc As Encoding) As String
        For Each item In csvs
            Dim t As Table = CsvFile.Read(item.Path, enc)
            Dim idx As Integer = t.IndexOf(s.OrderNoColumn)
            If idx < 0 Then Continue For
            Dim v As String = t.Rows.Select(Function(r) If(idx < r.Count, r(idx).Trim(), "")).FirstOrDefault(Function(x) x.Length > 0)
            If v IsNot Nothing Then Return v
        Next
        Return Nothing
    End Function

    ''' <summary>
    ''' オーダーフォルダ1つの入荷予定ファイルを作り直す。
    ''' </summary>
    ''' <remarks>
    ''' <para>一時フォルダ（%TEMP%\ArrivalPlanMerger_rebuild_…\オーダーフォルダ名\）で、空の入荷予定ファイルから分割CSV を順にマージする。
    ''' 一時フォルダの名前をオーダーフォルダと同じにしているのは、マージの中で「別のオーダーの行が無いか」をフォルダ名で確かめるため。</para>
    ''' <para>作業用のファイルにはバックアップを取らない（分割CSV ごとにバックアップができてしまうため）。
    ''' バックアップを取るのは、最後に置き換える今の入荷予定ファイルだけ。</para>
    ''' <para>途中で失敗したら例外のまま呼び出し元へ伝える。そのときは今の入荷予定ファイルを変えていない
    ''' （置き換えに失敗したときは、そのために取ったバックアップと一時ファイルも消す）。</para>
    ''' </remarks>
    ''' <param name="folder">オーダーフォルダ</param>
    ''' <param name="order">オーダー番号</param>
    ''' <param name="csvs">古い順に並べた分割CSV</param>
    ''' <param name="s">設定</param>
    ''' <param name="enc">分割CSV の文字コード</param>
    Private Sub RebuildFolder(folder As String, order As String, csvs As List(Of (Path As String, Time As Date)), s As Settings, enc As Encoding)
        Dim planPath As String = Path.Combine(folder, s.PlanFileName)
        Dim workRoot As String = Path.Combine(Path.GetTempPath(), "ArrivalPlanMerger_rebuild_" & Guid.NewGuid().ToString("N"))
        Dim work As String = Path.Combine(workRoot, Path.GetFileName(folder))
        Directory.CreateDirectory(work)
        Try
            ' 作業用のファイルにはバックアップを取らない設定（ほかの項目は同じ）
            Dim workSettings As Settings = s.Clone()
            workSettings.BackupGenerations = 0
            Dim workPlan As String = Path.Combine(work, s.PlanFileName)
            Log($"  作業用フォルダ: {work}")

            ' 分割CSV に無かった列（列名 → その列が無かった分割CSV の数）。最後にまとめて知らせる
            Dim missingColumns As New Dictionary(Of String, Integer)()
            For Each item In csvs
                Dim csv As String = item.Path
                Dim source As Table = CsvFile.Read(csv, enc)
                For Each col In s.OutputColumns.Where(Function(c) source.IndexOf(c) < 0)
                    Dim n As Integer
                    missingColumns(col) = If(missingColumns.TryGetValue(col, n), n + 1, 1)
                Next

                Dim part As Table = ToCurrentColumns(source, s)
                Dim result = PlanMerger.Merge(workPlan, order, part, workSettings, enc, New FileChanges(), item.Time)
                Log($"  {Path.GetFileName(csv)}: 追加 {result.added} 行 / 上書き {result.updated} 行")
            Next
            For Each kv In missingColumns
                Log($"  分割CSV {kv.Value} 件に列「{kv.Key}」が無いため、その分割CSV ではこの列を前の値のままにしました（新しい行は空）")
            Next

            ' 今の入荷予定ファイルを backup に保存してから、作り直したファイルで置き換える
            ' （一時ファイルに写してから置き換えるので、途中で落ちても入荷予定ファイルが壊れない）
            Dim backup As String = Nothing
            If File.Exists(planPath) Then
                backup = PlanBackup.Create(planPath, s)
                Log(If(backup IsNot Nothing,
                    $"  今の入荷予定ファイルを保存: {backup}",
                    "  [警告] BackupGenerations が 0 のため、今の入荷予定ファイルはバックアップせずに置き換えます"))
            End If
            Dim tmp As String = planPath & ".tmp.xlsx"
            Try
                File.Copy(workPlan, tmp, overwrite:=True)
                File.Move(tmp, planPath, overwrite:=True)
            Catch
                ' 置き換えられなかったとき（入荷予定ファイルを Excel で開いているなど）は、今のファイルのままなので、
                ' そのために取ったバックアップと一時ファイルは要らない
                Try
                    If File.Exists(tmp) Then File.Delete(tmp)
                Catch
                End Try
                Try
                    If backup IsNot Nothing Then File.Delete(backup)
                Catch
                End Try
                Throw
            End Try
            Log($"  作り直しました: {planPath}")

            ' 置き換えられたので、バックアップの古い世代を整理する（通常の処理と同じく、成功したときだけ）
            If backup IsNot Nothing Then PlanBackup.Prune({backup}, s)
        Finally
            Try
                Directory.Delete(workRoot, recursive:=True)
            Catch
                ' 一時フォルダが残っても処理には影響しない
            End Try
        End Try
    End Sub

    ''' <summary>
    ''' 分割CSV の表を、今の OutputColumns の列（この順番）の表にする。値は今の仕様の形にそろえる（<see cref="ToCurrentValue"/>）。
    ''' </summary>
    ''' <remarks>
    ''' <para>OutputColumns に無い列は捨てる。すべての値が空の行は取り込まない。</para>
    ''' <para>分割CSV に無い列は表に入れない。マージは分割した表に無い列を変えないので、その列は前の値のままになる
    ''' （新しい行は空。入荷予定ファイルには、OutputColumns の列がすべて作られる）。</para>
    ''' </remarks>
    Private Function ToCurrentColumns(src As Table, s As Settings) As Table
        Dim columns As List(Of String) = s.OutputColumns.Where(Function(c) src.IndexOf(c) >= 0).ToList()
        Dim idx As Integer() = columns.Select(Function(c) src.IndexOf(c)).ToArray()
        Dim dst As New Table()
        dst.Header.AddRange(columns)
        For Each row In src.Rows
            Dim srcRow = row
            Dim r As List(Of String) = idx.Select(Function(i) If(i < srcRow.Count, ToCurrentValue(srcRow(i)), "")).ToList()
            If r.All(Function(x) String.IsNullOrWhiteSpace(x)) Then Continue For
            dst.Rows.Add(r)
        Next
        Return dst
    End Function

    ''' <summary>
    ''' 以前の版が分割CSV に書いた値を、今の版で受信 Excel を読んだときと同じ形にする。
    ''' 「1.」→「1」、「12/4/2026」→「2026/12/4」（キーを比べるときの読み替え <see cref="PlanMerger.KeyValue"/> と同じ）。
    ''' 読み替えるものが無い値は、前後の空白も含めてそのまま。
    ''' </summary>
    Private Function ToCurrentValue(value As String) As String
        Dim normalized As String = PlanMerger.KeyValue(value)
        Return If(String.Equals(normalized, value.Trim(), StringComparison.Ordinal), value, normalized)
    End Function
End Module
