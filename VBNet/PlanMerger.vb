Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions

''' <summary>
''' ⑥ 入荷予定ファイルへのマージ（同じキーの行は上書き、無ければ追加）。
''' </summary>
''' <remarks>
''' <para>入荷予定ファイルの列の構成（既定の設定のとき）</para>
''' <code>
'''   状態 | オーダー番号 | 品番 | 品名 | 数量 | 入荷予定日 | 最終更新日 | （手で追加した列など）
''' </code>
''' <list type="bullet">
'''   <item>状態: 先頭の列。追加した行は「新規」、上書きした行は空、今回の受信ファイルに無かった行は「完納」（手配情報 --tehai で追加した行は、入荷済みの行なので「完納」。手配情報では、既存の行は状態も含めて変えない）</item>
'''   <item>最終更新日: 行を追加・上書きした日時（内容が同じでも上書きしたら更新する）</item>
'''   <item>受信ファイルに無い列（手で追加した列、手配情報 --tehai で飛ばした列など）は、上書きしても元の値を残す</item>
''' </list>
''' <para>行の照合は「キー列」（設定の KeyColumns。既定はオーダー番号と品番）の値で行う。
''' 大文字・小文字と、値の前後の空白は区別しない。
''' 以前の版が書いた米国形式の日付（12/4/2026）と今の形式（2026/12/4）も、同じ値として照合する（<see cref="KeyValue"/>）。</para>
''' <para>設定の KeyBlankValues に書いたキー列は、空白を決めた値として照合する
''' （例: <c>{ "分納回数": "1" }</c> なら、分納回数が空白の行と「1」の行は同じ行）。</para>
''' </remarks>
Friend Module PlanMerger
    ' 行のキーをつなぐ区切り文字（\u001F = 制御文字 US。値に出てこない文字）
    Private ReadOnly KeySeparator As String = ChrW(&H1F).ToString()

    ''' <summary>
    ''' 分割した表（incoming）を入荷予定ファイルにマージして保存する。
    ''' </summary>
    ''' <remarks>
    ''' <para>処理の流れ</para>
    ''' <list type="number">
    '''   <item>入荷予定ファイルを読む（無ければ、以前の CSV 版から引き継ぐか、新しく作る）。既存ファイルならバックアップを取る</item>
    '''   <item>状態の列・最終更新日の列・キー列（KeyBlankValues の列）が無ければ足す</item>
    '''   <item>キーで照合して、同じキーの行は上書き、無ければ最後に追加</item>
    '''   <item>全行の状態の列を、今回の受信ファイルの内容だけで決め直す</item>
    '''   <item>Excel に書き込む（書式・色は <see cref="PlanFile.Write"/> で付ける）</item>
    ''' </list>
    ''' </remarks>
    ''' <param name="planPath">入荷予定ファイル（.xlsx）のパス</param>
    ''' <param name="order">オーダー番号（入荷予定ファイルに別のオーダーの行が無いか確かめるのに使う）</param>
    ''' <param name="incoming">このオーダーの分割した表（列は OutputColumns）</param>
    ''' <param name="s">設定</param>
    ''' <param name="enc">以前の CSV 版の入荷予定ファイルを読むときの文字コード</param>
    ''' <param name="changes">この受信ファイルで行った変更の記録（作ったバックアップを書き足す）</param>
    ''' <param name="updatedAt">
    ''' 追加・上書きした行の最終更新日に入れる日時。省略したら今の日時。
    ''' 再構成（<see cref="PlanRebuilder"/>）で、分割CSV を作った日時を入れるのに使う
    ''' </param>
    ''' <param name="addOnly">
    ''' True なら、入荷予定ファイルに無い行を追加するだけ（手配情報 --tehai）。入荷予定ファイルに既にある行は、値・状態・最終更新日とも変えない
    ''' （手配の後で分納になることがあり、手配情報の値や分納回数が今の行と合わないことがあるため）。
    ''' 追加した行の状態は「完納」（手配情報にしか無い行は、もう入荷して受信ファイルから消えた行のため）。
    ''' 手配情報の中に同じキーの行が複数あるときは、先の行だけを追加する
    ''' </param>
    ''' <returns>追加した行数と、上書きした行数（上書きは受信ファイルの行数で数える。addOnly のときは常に 0）</returns>
    ''' <exception cref="InvalidOperationException">キー列が入荷予定ファイルに無いとき、別のオーダーの行があるときなど</exception>
    Friend Function Merge(planPath As String, order As String, incoming As Table, s As Settings, enc As Encoding,
                          changes As FileChanges, Optional updatedAt As Date? = Nothing, Optional addOnly As Boolean = False) _
                          As (added As Integer, updated As Integer)
        ' 1. 入荷予定ファイルを読む（別のオーダーの行が入っていないかも確かめる）
        Dim plan As Table = ReadOrCreatePlan(planPath, incoming, s, enc, changes)
        CheckNoOtherOrder(plan, s, order, planPath)

        ' 2. 状態の列・最終更新日の列・キー列（KeyBlankValues の列）が無ければ足す
        Dim insertedCols As List(Of String) = AddMissingColumns(plan, s, planPath)

        ' 列を足し終わってから位置を調べる（足した列の分、位置がずれるため）
        Dim statusIdx As Integer = plan.IndexOf(s.StatusColumn)
        Dim lastUpdatedIdx As Integer = plan.IndexOf(s.LastUpdatedColumn)

        ' どの行も見出しと同じ列数にそろえる（足りない分は空文字）。以降は row(列番号) を範囲外を気にせず使える
        For Each r In plan.Rows
            While r.Count < plan.Header.Count
                r.Add("")
            End While
        Next

        ' 入荷予定ファイルの列順に合わせるための対応表（最終更新日・状態は取り込み対象外）
        '   map(入荷予定ファイルの列番号) = 分割した表の列番号（分割した表に無い列は -1）
        '   例: 入荷予定ファイルが「状態, オーダー番号, 品番, メモ, 最終更新日」、分割した表が「オーダー番号, 品番」なら
        '       map = [-1, 0, 1, -1, -1]
        Dim map As Integer() = plan.Header.Select(
            Function(h, i) If(i = lastUpdatedIdx OrElse i = statusIdx, -1, incoming.IndexOf(h))).ToArray()
        ' 分割した表にあって入荷予定ファイルに無い列（OutputColumns に後から列を足したときなど）は取り込めないので、知らせる
        Dim missing As List(Of String) = incoming.Header.Where(Function(h) plan.IndexOf(h) < 0).ToList()
        If missing.Count > 0 Then
            Log($"[警告] 入荷予定ファイルに無い列は取り込みません: {String.Join(", ", missing)}")
        End If

        ' 行のキーの作り方と、既存行のキー → 行番号の索引
        ' 手配情報（--tehai）では、手配情報に無いキー列（例: 分納回数）は照合に使わない。
        ' 手配情報は分納を知らないので、分納回数を「1」とみなして照合すると、入荷予定ファイルに分納回数 2 以降の行しか無い品番が
        ' 別の行として追加されてしまう。オーダー番号・品番などが同じ行が入荷予定ファイルに1行でもあれば、追加しない
        Dim ignored As List(Of String) = If(addOnly, KeyColumnsMissingIn(plan, map, s), New List(Of String)())
        If ignored.Count > 0 Then
            Log($"手配情報に無いキー列は照合に使いません: {String.Join(", ", ignored)}（ほかのキー列が同じ行が入荷予定ファイルにあれば追加しません）")
        End If
        Dim keys As New RowKeys(plan, map, s, planPath, ignored)
        Dim index As Dictionary(Of String, List(Of Integer)) = IndexRows(plan, keys, planPath)

        ' 3. キーで照合して、上書きまたは追加する
        '    最終更新日は、このマージで追加・上書きした行すべてに同じ日時を入れる
        Dim now As String = If(updatedAt, DateTime.Now).ToString(s.LastUpdatedFormat)
        Dim result As MergeResult = ApplyRows(plan, incoming, map, keys, index, lastUpdatedIdx, now, addOnly)

        ' 4. 状態の列を、今回の受信ファイルの内容だけで決め直す
        SetStatus(plan, keys, result, statusIdx, s, addOnly)

        ' 5. Excel に書き込む（今回足した列は位置を渡して、シートにも列ごと挿入してもらう）
        PlanFile.Write(planPath, plan, s, statusIdx, insertedCols.Select(Function(c) plan.IndexOf(c)).ToList())
        Return (result.Added, result.Updated)
    End Function

    ''' <summary>
    ''' 入荷予定ファイルを読む。無ければ、以前の CSV 版から引き継ぐか、OutputColumns の列で新しく作る。
    ''' </summary>
    ''' <remarks>既存の入荷予定ファイルを読んだときは、変更する前にバックアップを取る。</remarks>
    ''' <param name="planPath">入荷予定ファイル（.xlsx）のパス</param>
    ''' <param name="incoming">このオーダーの分割した表（新しく作るときの列に使う）</param>
    ''' <param name="s">設定</param>
    ''' <param name="enc">以前の CSV 版の入荷予定ファイルを読むときの文字コード</param>
    ''' <param name="changes">この受信ファイルで行った変更の記録（作ったバックアップを書き足す）</param>
    Private Function ReadOrCreatePlan(planPath As String, incoming As Table, s As Settings, enc As Encoding, changes As FileChanges) As Table
        Dim plan As Table
        Dim csvPath As String = Path.ChangeExtension(planPath, ".csv")
        If File.Exists(planPath) Then
            plan = PlanFile.Read(planPath, s)
            ' 変更する前にバックアップを取る（失敗したら元に戻すときに消せるよう、作ったファイルを記録する）
            Dim backup As String = PlanBackup.Create(planPath, s)
            If backup IsNot Nothing Then changes.CreatedBackups.Add(backup)
        ElseIf File.Exists(csvPath) Then
            ' 以前の CSV 版の入荷予定ファイルがあれば、その内容を引き継いで Excel にする
            ' （CSV のファイルはそのまま残す。次回からは Excel の方があるので、CSV は読まない）
            plan = CsvFile.Read(csvPath, enc)
            Log($"CSV の入荷予定ファイルを Excel に移行: {csvPath} → {planPath}")
        Else
            ' 入荷予定ファイルが無ければ、OutputColumns の列で新しく作る（NewPlanHeader）
            plan = New Table()
            plan.Header.AddRange(NewPlanHeader(incoming, s))
            Log($"入荷予定ファイルが無いため新規作成: {planPath}")
        End If

        ' 空のファイルなら OutputColumns の列で作る
        If plan.Header.Count = 0 Then
            plan.Header.AddRange(NewPlanHeader(incoming, s))
        End If
        Return plan
    End Function

    ''' <summary>
    ''' 入荷予定ファイルに別のオーダーの行が入っていないか確かめる。
    ''' </summary>
    ''' <remarks>
    ''' オーダー番号のフォルダ名に使えない文字は _ に置き換えるので、"A/1" と "A_1" は同じフォルダになる。
    ''' そのまま進むと、2つのオーダーの行が1つの入荷予定ファイルに混ざり、一方が来なかった回に「完納」になってしまう。
    ''' </remarks>
    ''' <exception cref="InvalidOperationException">別のオーダーの行があるとき</exception>
    Private Sub CheckNoOtherOrder(plan As Table, s As Settings, order As String, planPath As String)
        Dim other As String = OtherOrder(plan, s, order, Path.GetFileName(Path.GetDirectoryName(Path.GetFullPath(planPath))))
        If other IsNot Nothing Then
            Throw New InvalidOperationException(
                $"入荷予定ファイルに別のオーダー番号「{other}」の行があります（今回のオーダー番号は「{order}」）。" _
                & $"フォルダ名にすると同じ名前になるオーダー番号がないか確認してください: {planPath}")
        End If
    End Sub

    ''' <summary>
    ''' 状態の列・最終更新日の列・KeyBlankValues を決めたキー列が入荷予定ファイルに無ければ足す。
    ''' </summary>
    ''' <param name="plan">入荷予定ファイルの表（列を足す）</param>
    ''' <param name="s">設定</param>
    ''' <param name="planPath">入荷予定ファイルのパス（ログ用）</param>
    ''' <returns>
    ''' 今回足した列の名前。Excel のシートにも列ごと挿入するよう、PlanFile.Write に伝える
    ''' （シートの列ごと挿入するので、手で足したメモ列や列幅もずれない）
    ''' </returns>
    Private Function AddMissingColumns(plan As Table, s As Settings, planPath As String) As List(Of String)
        Dim insertedCols As New List(Of String)()

        ' 状態の列（今回更新しなかった行に「完納」を入れる）が無ければ先頭の列に追加する
        ' 既にあれば、その位置のまま使う（ユーザーが列を動かしていても、列名で探す）
        Dim statusCol As String = s.StatusColumn
        If plan.IndexOf(statusCol) < 0 Then
            plan.Header.Insert(0, statusCol)
            For Each r In plan.Rows
                r.Insert(0, "")
            Next
            insertedCols.Add(statusCol)
        End If

        ' 最終更新日の列が無ければ最後の列に追加する
        ' （既存の行の値は、Merge の「列数をそろえる」で空になる。上書きした行だけ日時が入る）
        Dim lastUpdatedCol As String = s.LastUpdatedColumn
        If plan.IndexOf(lastUpdatedCol) < 0 Then
            plan.Header.Add(lastUpdatedCol)
            insertedCols.Add(lastUpdatedCol)
        End If

        ' KeyBlankValues を決めたキー列（例: 分納回数）が無ければ、最終更新日の列の前に追加する
        ' （KeyColumns に後から足したとき、既存の入荷予定ファイルが「キー列がありません」のエラーにならないように）
        ' 既存の行のこの列は空白になり、空白は KeyBlankValues の値（例: 1）として照合されるので、今までの行は「1」の行として上書きされる
        For Each k In s.KeyColumns.Where(Function(x) s.KeyBlankValues.ContainsKey(x) AndAlso plan.IndexOf(x) < 0).ToList()
            Dim at As Integer = plan.IndexOf(lastUpdatedCol)
            plan.Header.Insert(at, k)
            ' 列数が at より少ない行は、その先がすべて空なので、Merge の「列数をそろえる」で空が入る
            For Each r In plan.Rows
                If r.Count >= at Then r.Insert(at, "")
            Next
            insertedCols.Add(k)
            Log($"入荷予定ファイルにキー列「{k}」を追加: {planPath}")
        Next
        Return insertedCols
    End Function

    ''' <summary>
    ''' KeyColumns のうち、分割した表に無い列（入荷予定ファイルにはある列）。手配情報（--tehai）で照合に使わない列。
    ''' </summary>
    ''' <param name="plan">入荷予定ファイルの表</param>
    ''' <param name="map">入荷予定ファイルの列番号 → 分割した表の列番号（無い列は -1）</param>
    ''' <param name="s">設定</param>
    Private Function KeyColumnsMissingIn(plan As Table, map As Integer(), s As Settings) As List(Of String)
        Return s.KeyColumns.Where(
            Function(k)
                Dim i As Integer = plan.IndexOf(k)
                Return i >= 0 AndAlso map(i) < 0
            End Function).ToList()
    End Function

    ''' <summary>
    ''' 既存行のキー → 行番号の索引を作る（同じキーの行が複数あれば全部。大文字・小文字は区別しない）。
    ''' </summary>
    ''' <remarks>
    ''' キーが空の行は索引に入れない（照合に使わない）。
    ''' 同じキーの行やキーが空の行は、手で編集したときなどにできることがある。処理は続けるが、気づけるよう警告を出す。
    ''' </remarks>
    Private Function IndexRows(plan As Table, keys As RowKeys, planPath As String) As Dictionary(Of String, List(Of Integer))
        Dim index As New Dictionary(Of String, List(Of Integer))(StringComparer.OrdinalIgnoreCase)
        Dim emptyKeyRows As Integer = 0
        For i As Integer = 0 To plan.Rows.Count - 1
            If keys.IsEmpty(plan.Rows(i)) Then
                emptyKeyRows += 1
                Continue For
            End If
            Dim k As String = keys.KeyOf(plan.Rows(i))
            Dim list As List(Of Integer) = Nothing
            If Not index.TryGetValue(k, list) Then
                list = New List(Of Integer)()
                index(k) = list
            End If
            list.Add(i)
        Next
        Dim dupKeys As Integer = Enumerable.Count(index.Values, Function(v) v.Count > 1)
        If dupKeys > 0 Then
            Log($"[警告] 入荷予定ファイルに同じキーの行があります（{dupKeys} 件）。同じキーの行はすべて上書きします: {planPath}")
        End If
        If emptyKeyRows > 0 Then
            Log($"[警告] 入荷予定ファイルにキー列（{String.Join("・", keys.Columns)}）が空の行があります（{emptyKeyRows} 行）。" _
                & $"これらの行は上書きしません: {planPath}")
        End If
        Return index
    End Function

    ''' <summary><see cref="ApplyRows"/> の結果。</summary>
    Private NotInheritable Class MergeResult
        ''' <summary>追加した行数。</summary>
        Public Property Added As Integer

        ''' <summary>上書きした行数（受信ファイルの行数で数える）。</summary>
        Public Property Updated As Integer

        ''' <summary>今回追加した行のキー。</summary>
        Public ReadOnly Property AddedKeys As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

        ''' <summary>今回上書きした行のキー（同じ表の中で先に追加した行は入れない）。</summary>
        Public ReadOnly Property UpdatedKeys As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
    End Class

    ''' <summary>
    ''' 分割した表の行を、キーで照合して入荷予定ファイルの表に上書きまたは追加する。
    ''' </summary>
    ''' <param name="plan">入荷予定ファイルの表（行を上書き・追加する）</param>
    ''' <param name="incoming">このオーダーの分割した表</param>
    ''' <param name="map">入荷予定ファイルの列番号 → 分割した表の列番号（無い列は -1）</param>
    ''' <param name="keys">行のキーの作り方</param>
    ''' <param name="index">既存行のキー → 行番号（追加した行も書き足す）</param>
    ''' <param name="lastUpdatedIdx">最終更新日の列番号</param>
    ''' <param name="now">最終更新日に入れる文字列</param>
    ''' <param name="addOnly">無い行を追加するだけか（手配情報 --tehai）</param>
    Private Function ApplyRows(plan As Table, incoming As Table, map As Integer(), keys As RowKeys,
                               index As Dictionary(Of String, List(Of Integer)), lastUpdatedIdx As Integer, now As String,
                               addOnly As Boolean) As MergeResult
        Dim result As New MergeResult()
        Dim skippedEmptyKey As Integer = 0

        ' 今回の分割した表で先に出てきた行（キー → 行の内容）。同じキーで内容が違う行を見つけて警告するため
        Dim seen As New Dictionary(Of String, List(Of String))(StringComparer.OrdinalIgnoreCase)
        Dim conflicts As Integer = 0
        Dim firstConflict As String = Nothing
        For Each inRow In incoming.Rows
            ' 分割した表の行を、入荷予定ファイルの列の並びに並べ替える（入荷予定ファイルにしか無い列は空）
            Dim src = inRow
            Dim row As List(Of String) = map.Select(Function(m) If(m >= 0, src(m), "")).ToList()
            If keys.IsEmpty(row) Then
                skippedEmptyKey += 1
                Continue For
            End If
            Dim key As String = keys.KeyOf(row)

            ' 同じキーの行が受信ファイルに複数あると、後の行で上書きされて先の行は残らない（分納の行など）。
            ' 内容が違うときは気づけるよう、警告を出す（全く同じ行が重なっているだけなら何もしない）
            Dim prev As List(Of String) = Nothing
            If seen.TryGetValue(key, prev) Then
                If Not prev.SequenceEqual(row) Then
                    conflicts += 1
                    If firstConflict Is Nothing Then
                        Dim r0 = row
                        firstConflict = String.Join("・", keys.Indexes.Select(Function(i) $"{plan.Header(i)}={r0(i).Trim()}"))
                    End If
                End If
            Else
                seen(key) = New List(Of String)(row)
            End If

            Dim targets As List(Of Integer) = Nothing
            If index.TryGetValue(key, targets) Then
                ' 手配情報（--tehai）: 既にある行は何も変えない（同じ手配情報の中で先に追加した行も、先の行のまま残す）
                If addOnly Then Continue For

                ' 内容が同じでも上書きし、最終更新日を更新する
                ' 新しいファイルに無い列（状態・最終更新日・手で追加した列）は元の値を残す
                For Each t As Integer In targets
                    Dim old = plan.Rows(t)
                    Dim newRow As New List(Of String)(row)
                    For c As Integer = 0 To newRow.Count - 1
                        If map(c) < 0 Then newRow(c) = old(c)
                    Next
                    newRow(lastUpdatedIdx) = now
                    plan.Rows(t) = newRow
                Next
                result.Updated += 1

                ' 同じ表の中で先に追加した行は「追加」のまま（「新規」を消さない）
                ' （例: 受信ファイルに同じキーの行が2つあると、1つ目で追加、2つ目で上書きになるが、今回初めて来た行なので「新規」のまま）
                ' 前の受信ファイルで追加した行は、今回の受信ファイルにとっては既にある行なので「上書き」（「新規」を消す）
                If Not result.AddedKeys.Contains(key) Then result.UpdatedKeys.Add(key)
            Else
                ' 新しい行は最後に追加する。同じ表の中に同じキーの行が後から出てきたら、この行を上書きするよう索引にも入れる
                row(lastUpdatedIdx) = now
                plan.Rows.Add(row)
                index(key) = New List(Of Integer) From {plan.Rows.Count - 1}
                result.AddedKeys.Add(key)
                result.Added += 1
            End If
        Next
        If skippedEmptyKey > 0 Then
            Log($"[警告] キー列（{String.Join("・", keys.Columns)}）が空の行は取り込みません: {skippedEmptyKey} 行")
        End If
        If conflicts > 0 Then
            Log($"[警告] 受信ファイルに、キー列が同じで内容が違う行があります（{conflicts} 行。例: {firstConflict}）。" _
                & If(addOnly,
                    "先の行だけを追加しました。",
                    "後の行の内容で上書きしたので、先の行は入荷予定ファイルに残りません。") _
                & "分納などで同じキーの行がある場合は、KeyColumns に列を追加してください。")
        End If
        Return result
    End Function

    ''' <summary>
    ''' 状態の列を、今回の受信ファイルの内容だけで決める。
    ''' </summary>
    ''' <remarks>
    ''' <list type="bullet">
    '''   <item>追加した行 → 「新規」</item>
    '''   <item>上書きした行 → 空（「新規」も消す）</item>
    '''   <item>更新しなかった行 → 「完納」（キーが空の行は照合できないので「完納」）</item>
    ''' </list>
    ''' <para>前回の実行や、同じ実行の中の前の受信ファイルで付いた「新規」「完納」も、ここで全行決め直す
    ''' （受信ファイルが複数あるとき、状態はこのオーダーが載っていた最後の受信ファイルで決まる。
    ''' 1つずつ別々に実行したのと同じ結果になる）。</para>
    ''' <para>手配情報（addOnly）のときは、追加した行だけ「完納」にし、ほかの行の状態は変えない
    ''' （手配情報にしか無い行は、もう入荷して受信ファイルから消えた行。既にある行は、受信ファイルで決まった状態のまま）。</para>
    ''' </remarks>
    Private Sub SetStatus(plan As Table, keys As RowKeys, result As MergeResult, statusIdx As Integer, s As Settings, addOnly As Boolean)
        For i As Integer = 0 To plan.Rows.Count - 1
            Dim k As String = If(keys.IsEmpty(plan.Rows(i)), "", keys.KeyOf(plan.Rows(i)))
            If addOnly Then
                If k.Length > 0 AndAlso result.AddedKeys.Contains(k) Then plan.Rows(i)(statusIdx) = s.CompletedText
                Continue For
            End If
            If k.Length > 0 AndAlso result.AddedKeys.Contains(k) Then
                plan.Rows(i)(statusIdx) = s.NewText
            ElseIf k.Length > 0 AndAlso result.UpdatedKeys.Contains(k) Then
                plan.Rows(i)(statusIdx) = ""
            Else
                plan.Rows(i)(statusIdx) = s.CompletedText
            End If
        Next
    End Sub

    ''' <summary>
    ''' 行のキー（照合に使う値）の作り方。
    ''' </summary>
    ''' <remarks>
    ''' <para>キー列は設定の KeyColumns。空なら、入荷予定ファイルと分割した表の両方にある列すべて。</para>
    ''' <para>行のキーは、キー列の値（<see cref="KeyValue"/> で整えた値）を、値に出てこない区切り文字（\u001F = 制御文字 US）でつないだ文字列
    ''' （例えば "," でつなぐと、品番に "," が入っているときに別の行と同じキーになってしまうことがある）。</para>
    ''' <para>KeyBlankValues を決めたキー列は、空白をその値として照合する
    ''' （例: <c>{ "分納回数": "1" }</c> なら、分納回数が空白の行は "1" として照合する。空白の行と 1 の行が同じキーになる）。</para>
    ''' </remarks>
    Private NotInheritable Class RowKeys
        ' キー列の、入荷予定ファイルでの列番号
        Private ReadOnly _idx As Integer()
        ' キー列が空白のときに照合で使う値（KeyBlankValues）。_idx と同じ並びで、決めていない列は Nothing
        Private ReadOnly _blankAs As String()
        ' KeyColumns を指定したか（「キーが空」の判定が変わる）
        Private ReadOnly _columnsGiven As Boolean

        ''' <summary>キー列の名前。</summary>
        Public ReadOnly Property Columns As List(Of String)

        ''' <summary>キー列の、入荷予定ファイルでの列番号。</summary>
        Public ReadOnly Property Indexes As IReadOnlyList(Of Integer)
            Get
                Return _idx
            End Get
        End Property

        ''' <param name="plan">入荷予定ファイルの表</param>
        ''' <param name="map">入荷予定ファイルの列番号 → 分割した表の列番号（無い列は -1）</param>
        ''' <param name="s">設定</param>
        ''' <param name="planPath">入荷予定ファイルのパス（エラーのメッセージ用）</param>
        ''' <param name="ignored">照合に使わないキー列（手配情報 --tehai で、手配情報に無いキー列）。Nothing なら全部使う</param>
        ''' <exception cref="InvalidOperationException">キー列が無いとき</exception>
        Public Sub New(plan As Table, map As Integer(), s As Settings, planPath As String, Optional ignored As IReadOnlyCollection(Of String) = Nothing)
            Columns = If(s.KeyColumns.Count > 0,
                s.KeyColumns.Where(Function(k) ignored Is Nothing OrElse Not ignored.Contains(k)).ToList(),
                plan.Header.Where(Function(h, i) map(i) >= 0).ToList())
            If Columns.Count = 0 Then
                Throw New InvalidOperationException($"入荷予定ファイルと新しいファイルに共通の列がありません: {planPath}")
            End If
            _idx = Columns.Select(
                Function(k)
                    Dim i As Integer = plan.IndexOf(k)
                    If i < 0 Then Throw New InvalidOperationException($"入荷予定ファイルにキー列「{k}」がありません: {planPath}")
                    Return i
                End Function).ToArray()
            _blankAs = Columns.Select(
                Function(k)
                    Dim v As String = Nothing
                    Return If(s.KeyBlankValues.TryGetValue(k, v), KeyValue(v), Nothing)
                End Function).ToArray()
            _columnsGiven = s.KeyColumns.Count > 0
        End Sub

        ''' <summary>行のキー。</summary>
        Public Function KeyOf(row As List(Of String)) As String
            Return String.Join(KeySeparator, Enumerable.Range(0, _idx.Length).Select(Function(j) Cell(row, j)))
        End Function

        ''' <summary>
        ''' キーが空の行か。キーが空の行（例: 品番が空）は、どれも同じキーになって1行にまとめられてしまうので、照合に使わない。
        ''' </summary>
        ''' <remarks>
        ''' <list type="bullet">
        '''   <item>KeyColumns を指定したとき: キー列のどれか1つでも空なら「キーが空」</item>
        '''   <item>KeyColumns が空のとき: 共通の列がすべて空なら「キーが空」</item>
        ''' </list>
        ''' KeyBlankValues を決めた列は、空白でも値があるとみなすので「キーが空」の理由にならない。
        ''' </remarks>
        Public Function IsEmpty(row As List(Of String)) As Boolean
            If _columnsGiven Then
                Return Enumerable.Range(0, _idx.Length).Any(Function(j) Cell(row, j).Length = 0)
            End If
            Return Enumerable.Range(0, _idx.Length).All(Function(j) Cell(row, j).Length = 0)
        End Function

        ' j 番目のキー列の、キーにするときの値（KeyValue で整えた値。空白で KeyBlankValues があれば、その値）
        Private Function Cell(row As List(Of String), j As Integer) As String
            Dim v As String = If(_idx(j) < row.Count, KeyValue(row(_idx(j))), "")
            Return If(v.Length = 0 AndAlso _blankAs(j) IsNot Nothing, _blankAs(j), v)
        End Function
    End Class

    ''' <summary>
    ''' キーにするときのセルの値。前後の空白を除き、米国形式の日付（M/d/yyyy）で始まる値は、今の形式（yyyy/M/d）にする。
    ''' 最後に小数点だけが付いた整数（「1.」）は、小数点を外す。
    ''' </summary>
    ''' <remarks>
    ''' <para>以前の版は、日付のセル（Excel の「短い日付形式」など）を 12/4/2026 のような米国形式で入荷予定ファイルに書いていた。
    ''' 今の版は日本の Excel と同じ 2026/12/4 で書くので、そのまま比べると、日付の列がキーに入っているとき
    ''' （KeyColumns が空のときも含む）に、更新後の最初の実行で既存の行がすべて「完納」になり、同じ行が「新規」で追加されてしまう。</para>
    ''' <para>キーを作るときだけ変える。セルの値は変えない（上書きした行は今の形式になり、上書きしなかった行は元の形式のまま残る）。</para>
    ''' <para>例: "12/4/2026" → "2026/12/4"、"12/4/2026 9:05" → "2026/12/4 9:05"、"2026/12/4" や "A-12/4/2026" はそのまま。
    ''' 月が 13 以上、日が 32 以上のときは日付ではないので変えない。</para>
    ''' <para>以前の版は、表示形式が「0.##」などの数値のセルを「1.」のまま入荷予定ファイルに書いていた
    ''' （今の版は読み込むときに外す。<see cref="InputExcel.TrimTrailingDecimalPoint"/>）。
    ''' そのまま比べると「1.」と「1」（空白を KeyBlankValues で 1 とみなしたものを含む）が別の行になるので、キーを作るときは外す。
    ''' 外すのは値全体が数字（と桁区切りのカンマ、先頭の符号）で、最後が小数点のときだけ（例: "1." → "1"、"1,234." → "1,234"。"A1." はそのまま）。</para>
    ''' </remarks>
    Friend Function KeyValue(value As String) As String
        Dim v As String = value.Trim()
        If IntegerWithPoint.IsMatch(v) Then v = v.Substring(0, v.Length - 1)
        Dim m As Match = UsDate.Match(v)
        If Not m.Success Then Return v
        Dim month As Integer = Integer.Parse(m.Groups(1).Value), day As Integer = Integer.Parse(m.Groups(2).Value)
        If month < 1 OrElse month > 12 OrElse day < 1 OrElse day > 31 Then Return v
        Return $"{Integer.Parse(m.Groups(3).Value)}/{month}/{day}" & v.Substring(m.Length)
    End Function

    ' 最後に小数点だけが付いた整数（"1."、"-1,234."）
    Private ReadOnly IntegerWithPoint As New Regex("^[+-]?[0-9][0-9,]*\.$", RegexOptions.CultureInvariant)

    ' 米国形式の日付（M/d/yyyy）。後ろに時刻が続いてもよい（"12/4/2026 9:05"）
    Private ReadOnly UsDate As New Regex("^([0-9]{1,2})/([0-9]{1,2})/([0-9]{4})(?=$|\s)", RegexOptions.CultureInvariant)

    ''' <summary>
    ''' 新しく作る入荷予定ファイルの列（状態・最終更新日の列は、この後で足す）。
    ''' OutputColumns の列（この順番）と、分割した表にあって OutputColumns に無い列。
    ''' </summary>
    ''' <remarks>
    ''' 分割した表の列ではなく OutputColumns で作るのは、手配情報（--tehai）で Excel に無い列を飛ばしたときや、
    ''' その列が無い古い分割CSV から再構成したときにも、入荷予定ファイルにその列を作っておくため。
    ''' 作っておかないと、後の受信ファイルにその列があっても「入荷予定ファイルに無い列」として取り込めない。
    ''' </remarks>
    Private Function NewPlanHeader(incoming As Table, s As Settings) As List(Of String)
        Return s.OutputColumns.Concat(incoming.Header.Where(Function(h) Not s.OutputColumns.Contains(h))).ToList()
    End Function

    ''' <summary>
    ''' 入荷予定ファイルにある、別のオーダー番号の行のオーダー番号（最初の1つ）。無ければ Nothing。
    ''' </summary>
    ''' <remarks>
    ''' <para>オーダー番号の列の値が order と違い、しかもフォルダ名がその番号のフォルダにも見える（<see cref="OrderFolders.NameMatches"/>）
    ''' ときだけ「別のオーダー」とする。"A/1" のフォルダ「A_1：東京」に来た "A_1" や、「A1-2-東京」に来た "A1" が対象。</para>
    ''' <para>手で書いたメモ（「合計」など）や全角で打ち直した番号のように、このフォルダを指さない値は、別のオーダーとはしない
    ''' （その行は今までどおり「完納」になるだけ）。</para>
    ''' <para>大文字・小文字は区別しない（受信ファイルをオーダー番号で分けるときと同じ）。空の値と、オーダー番号の列が無いファイルは対象外。</para>
    ''' </remarks>
    ''' <param name="plan">入荷予定ファイルの表</param>
    ''' <param name="s">設定</param>
    ''' <param name="order">今回のオーダー番号</param>
    ''' <param name="folderName">入荷予定ファイルがあるフォルダの名前（パスではなく名前だけ）</param>
    Friend Function OtherOrder(plan As Table, s As Settings, order As String, folderName As String) As String
        Dim idx As Integer = plan.IndexOf(s.OrderNoColumn)
        If idx < 0 Then Return Nothing
        Return plan.Rows _
            .Select(Function(r) If(idx < r.Count, r(idx).Trim(), "")) _
            .Where(Function(v) v.Length > 0 AndAlso Not String.Equals(v, order, StringComparison.OrdinalIgnoreCase)) _
            .Distinct(StringComparer.OrdinalIgnoreCase) _
            .FirstOrDefault(Function(v) OrderFolders.NameMatches(s, folderName, v))
    End Function
End Module
