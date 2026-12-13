Imports System.IO
Imports System.Text
Imports System.Text.Json
Imports System.Text.Json.Serialization
Imports System.Text.RegularExpressions

''' <summary>
''' settings.json の読み込みと、設定の確認。
''' </summary>
''' <remarks>
''' <para>読み込みは2段階に分けている。</para>
''' <list type="bullet">
'''   <item><see cref="LoadRaw"/>: JSON として読むだけ（値の確認もパスの変換もしない）。ログの設定を取り出すのにも使う</item>
'''   <item><see cref="Load"/>: LoadRaw で読んだ後、値を確認し、相対パスを絶対パスに変換する。本番の処理はこちらを使う</item>
''' </list>
''' </remarks>
Friend Module SettingsLoader
    ''' <summary>
    ''' settings.json を JSON として読む。値の確認や相対パスの変換はしない。
    ''' </summary>
    ''' <remarks>
    ''' <para>settings.json には // のコメントや、最後の項目の後ろのカンマを書いてもよい（手で編集しやすくするため）。</para>
    ''' <para>項目名は大文字・小文字も含めて正確に書く必要がある。知らない項目名があるとエラーにする。</para>
    ''' </remarks>
    ''' <param name="path">settings.json のパス</param>
    ''' <returns>読み込んだ設定（settings.json に書いていない項目は既定値）</returns>
    ''' <exception cref="InvalidOperationException">JSON として読めないとき、知らない項目名があるとき</exception>
    Friend Function LoadRaw(path As String) As Settings
        Dim json As String = File.ReadAllText(path, Encoding.UTF8)
        Dim opt As New JsonSerializerOptions With {
            .ReadCommentHandling = JsonCommentHandling.Skip,   ' // や /* */ のコメントを読み飛ばす
            .AllowTrailingCommas = True,                       ' [ "A", "B", ] のような最後のカンマを許す
            .UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow   ' 知らない項目名はエラーにする（打ち間違いが黙って無視され、既定値で動いてしまうのを防ぐ）
        }
        Dim result As Settings
        Try
            result = JsonSerializer.Deserialize(Of Settings)(json, opt)
        Catch ex As JsonException
            ' JsonException のメッセージは英語で分かりにくいので、よくある原因を日本語で添える
            ' （元のメッセージには行番号・位置が入っているので、それも残す）
            Throw New InvalidOperationException(
                "settings.json を読めません。項目名の打ち間違いや、カンマ・括弧・"" の過不足がないか確認してください。" _
                & Environment.NewLine & "  " & ex.Message, ex)
        End Try
        ' ファイルの中身が "null" だけのときは Nothing が返るので、それもエラーにする
        If result Is Nothing Then Throw New InvalidOperationException("settings.json が読めません。")
        Return result
    End Function

    ''' <summary>
    ''' settings.json を読み、値を確認して、相対パスを絶対パスに変換する。
    ''' </summary>
    ''' <remarks>
    ''' <para>相対パスは exe の場所ではなく、exe を実行したときのカレントフォルダを基準にする。
    ''' （例: バッチファイルで <c>cd /d D:\入荷</c> してから実行すると、"受信" は D:\入荷\受信 になる）</para>
    ''' <para>OldFolder だけは特別で、フォルダ名だけ（"old" など、\ や / を含まない）なら
    ''' 各オーダーフォルダの中のフォルダとして扱うため、ここでは変換しない。</para>
    ''' </remarks>
    ''' <param name="path">settings.json のパス</param>
    ''' <returns>確認済みで、パスを絶対パスに変換した設定</returns>
    ''' <exception cref="InvalidOperationException">設定に誤りがあるとき（誤りはすべてまとめてメッセージに入る）</exception>
    Friend Function Load(path As String) As Settings
        Dim s As Settings = LoadRaw(path)
        Validate(s)

        ' 相対パスは exe を実行したときのカレントフォルダを基準に絶対パスへ変換する
        ' （どのフォルダを基準にしたかが後から分かるよう、ログに残す）
        Dim baseDir As String = Environment.CurrentDirectory
        Log($"カレントフォルダ: {baseDir}")
        s.InputFolder = ToFullPath(s.InputFolder, baseDir)
        s.ProcessedFolder = ToFullPath(s.ProcessedFolder, baseDir)
        s.OrderRootFolder = ToFullPath(s.OrderRootFolder, baseDir)
        ' OldFolder は「フォルダ名だけ」なら各オーダーフォルダの中、
        ' それ以外の相対パス（.\old や ..\old など）はカレントフォルダ基準
        ' （絶対パスのときは Path.GetFullPath で変換しても同じパスのまま）
        If Not String.IsNullOrWhiteSpace(s.OldFolder) AndAlso s.OldFolder.IndexOfAny({"\"c, "/"c}) >= 0 Then
            s.OldFolder = ToFullPath(s.OldFolder, baseDir)
        End If

        ' 受信フォルダと処理済フォルダが同じだと、毎回同じファイルを取り込み直してしまう
        ' （絶対パスに変換した後で、末尾の \ の有無や大文字・小文字の違いを無視して比べる）
        If String.Equals(s.InputFolder.TrimEnd("\"c, "/"c), s.ProcessedFolder.TrimEnd("\"c, "/"c), StringComparison.OrdinalIgnoreCase) Then
            Throw New InvalidOperationException("settings.json の誤り: ProcessedFolder が InputFolder と同じです。別のフォルダを指定してください。")
        End If
        Return s
    End Function

    ''' <summary>
    ''' 設定の誤りを起動時にまとめて確認する。
    ''' 誤ったまま動かすと、フォルダの取り違えや「新規」の消失など、後から気づきにくい問題になるため止める
    ''' </summary>
    ''' <remarks>
    ''' 誤りを1つ見つけるたびに止めるのではなく、全部確認してからまとめて例外にする。
    ''' 1つ直して実行したら次の誤りが出る、を繰り返さずに済むようにするため。
    ''' </remarks>
    ''' <exception cref="InvalidOperationException">誤りが1つ以上あったとき（全部の誤りを箇条書きでメッセージに入れる）</exception>
    Private Sub Validate(s As Settings)
        Dim errors As New List(Of String)()
        ' ok が False なら message を誤りとして記録する
        Dim require As Action(Of Boolean, String) =
            Sub(ok, message)
                If Not ok Then errors.Add(message)
            End Sub

        ' フォルダ・見出し行
        require(Not String.IsNullOrWhiteSpace(s.InputFolder), "InputFolder が空です。")
        require(Not String.IsNullOrWhiteSpace(s.ProcessedFolder),
            "ProcessedFolder が空です。受信ファイルを処理済フォルダへ移動しないと、次の実行で同じファイルを取り込み直して「新規」が消えるため、必ず指定してください。")
        require(Not String.IsNullOrWhiteSpace(s.OrderRootFolder), "OrderRootFolder が空です。")
        require(s.HeaderRow >= 1, "HeaderRow は 1 以上にしてください。")

        ' 列
        require(s.OutputColumns.Count > 0, "OutputColumns が空です。")
        require(Not String.IsNullOrWhiteSpace(s.OrderNoColumn), "OrderNoColumn が空です。")
        ' オーダー番号の列が入荷予定ファイルに無いと、フォルダ名にすると同じになる別のオーダー（"A/1" と "A_1" など）の行が
        ' 混ざっても見分けられず、一方の行を上書きしたり「完納」にしたりしてしまう
        require(String.IsNullOrWhiteSpace(s.OrderNoColumn) OrElse s.OutputColumns.Contains(s.OrderNoColumn),
            $"OrderNoColumn の列「{s.OrderNoColumn}」が OutputColumns にありません。入荷予定ファイルで別のオーダーの行と見分けるために必要です。")
        ' キー列が新しいファイルに無いと、全行が同じキーになって1行にまとまってしまう
        ' （分割CSV は OutputColumns の列だけになるので、キー列は OutputColumns に入っている必要がある）
        Dim notInOutput = s.KeyColumns.Where(Function(k) Not s.OutputColumns.Contains(k)).ToList()
        require(notInOutput.Count = 0, $"KeyColumns の列が OutputColumns にありません: {String.Join(", ", notInOutput)}")
        ' キー列が空白のときの値。KeyColumns に無い列に書いても使われないので、打ち間違いとみなしてエラーにする
        Dim blankNotKey = s.KeyBlankValues.Keys.Where(Function(k) Not s.KeyColumns.Contains(k)).ToList()
        require(blankNotKey.Count = 0, $"KeyBlankValues の列が KeyColumns にありません: {String.Join(", ", blankNotKey)}")
        ' 値が空白だと「空白は空白として照合」になり、書いた意味が無い（空白の行は今までどおり取り込まれない）
        Dim blankEmpty = s.KeyBlankValues.Where(Function(kv) String.IsNullOrWhiteSpace(kv.Value)).Select(Function(kv) kv.Key).ToList()
        require(blankEmpty.Count = 0, $"KeyBlankValues の値が空です: {String.Join(", ", blankEmpty)}")
        ' 手配情報の列の写し方（--tehai）。列名が空だと写せず、写し先が重なるとどちらの値が入るか分からない
        require(s.TehaiColumnMap.All(Function(kv) Not String.IsNullOrWhiteSpace(kv.Key) AndAlso Not String.IsNullOrWhiteSpace(kv.Value)),
            "TehaiColumnMap に空の列名があります。")
        Dim mapDupTargets = s.TehaiColumnMap.Values.Where(Function(v) Not String.IsNullOrWhiteSpace(v)) _
            .GroupBy(Function(v) v).Where(Function(g) g.Count() > 1).Select(Function(g) g.Key).ToList()
        require(mapDupTargets.Count = 0, $"TehaiColumnMap の写し先が重なっています: {String.Join(", ", mapDupTargets)}")
        ' 写し先は、入荷予定ファイルに取り込む列（OutputColumns）か、手配情報の抽出条件・オーダー名に使う列でないと、写しても何も変わらない
        ' （列名の打ち間違いに気づけるよう、エラーにする）
        Dim tehaiFilterCols = If(If(s.TehaiRowFilters, s.RowFilters), New List(Of RowFilter)()) _
            .Where(Function(f) f IsNot Nothing).Select(Function(f) f.Column).ToList()
        Dim mapUnused = s.TehaiColumnMap.Values _
            .Where(Function(v) Not String.IsNullOrWhiteSpace(v) AndAlso Not s.OutputColumns.Contains(v) AndAlso Not tehaiFilterCols.Contains(v) AndAlso v <> s.OrderNameColumn) _
            .ToList()
        require(mapUnused.Count = 0,
            $"TehaiColumnMap の写し先の列が OutputColumns にありません: {String.Join(", ", mapUnused)}（抽出条件・オーダー名にも使っていないので、写しても何も変わりません）")

        ' 行の抽出条件。Operator の打ち間違いや正しくない正規表現は、行を判定するときに初めてエラーになるので、ここで確かめる
        require(s.RowFilters IsNot Nothing, "RowFilters が null です。条件が無いときは [] にしてください。")
        ValidateFilters("RowFilters", s.RowFilters, errors)
        ValidateFilters("TehaiRowFilters", s.TehaiRowFilters, errors)

        ' フォルダ名の形式。{order} が無い、または {name} より後ろにあると、オーダーフォルダの照合ができない
        ' （既存フォルダは「フォルダ名の先頭がオーダー番号で決まる部分と一致するか」で探すため）
        Dim fmt As String = If(s.OrderFolderNameFormat, "")
        Dim orderAt As Integer = fmt.IndexOf("{order}", StringComparison.Ordinal)
        Dim nameAt As Integer = fmt.IndexOf("{name}", StringComparison.Ordinal)
        require(orderAt >= 0, "OrderFolderNameFormat に {order} がありません。")
        require(orderAt < 0 OrElse nameAt < 0 OrElse orderAt < nameAt, "OrderFolderNameFormat の {order} は {name} より前に置いてください。")
        ' 完納の印が空だと、フォルダ名が変わらず「完納にしたかどうか」が区別できない
        require(Not s.CompleteMissingOrders OrElse Not String.IsNullOrWhiteSpace(s.CompletedFolderPrefix),
            "CompleteMissingOrders が true のときは CompletedFolderPrefix を空にできません。")
        ' 例えば形式が "【完納】{order}" だと、作ったばかりのフォルダも完納済みに見えてしまう
        require(String.IsNullOrEmpty(s.CompletedFolderPrefix) OrElse Not fmt.StartsWith(s.CompletedFolderPrefix, StringComparison.OrdinalIgnoreCase),
            "OrderFolderNameFormat が CompletedFolderPrefix で始まっています。すべてのフォルダが完納扱いになります。")

        ' 状態の列・最終更新日の列
        ' これらはツールが値を入れる列なので、受信ファイルから取り込む列（OutputColumns）と重なってはいけない
        ' また「新規」と「完納」が同じ文字だと、行の色や上書きの判定が区別できない
        require(Not String.IsNullOrWhiteSpace(s.StatusColumn), "StatusColumn が空です。")
        require(Not String.IsNullOrWhiteSpace(s.LastUpdatedColumn), "LastUpdatedColumn が空です。")
        require(Not String.Equals(s.StatusColumn, s.LastUpdatedColumn, StringComparison.Ordinal), "StatusColumn と LastUpdatedColumn が同じです。")
        require(Not s.OutputColumns.Contains(s.StatusColumn), "StatusColumn が OutputColumns に含まれています。")
        require(Not s.OutputColumns.Contains(s.LastUpdatedColumn), "LastUpdatedColumn が OutputColumns に含まれています。")
        require(Not String.IsNullOrWhiteSpace(s.NewText), "NewText が空です。")
        require(Not String.IsNullOrWhiteSpace(s.CompletedText), "CompletedText が空です。")
        require(Not String.Equals(s.NewText, s.CompletedText, StringComparison.Ordinal), "NewText と CompletedText が同じです。")
        ' 日時の書式は、実際に今の日時を書式に当てはめてみて確認する（マージの途中で失敗しないよう、ここで確かめる）
        Try
            DateTime.Now.ToString(s.LastUpdatedFormat)
        Catch ex As FormatException
            errors.Add($"LastUpdatedFormat「{s.LastUpdatedFormat}」が日時の書式として正しくありません。")
        End Try

        ' 色（"#RRGGBB" の16進数6桁。空なら色を付けない）
        For Each item In {("AddedRowColor", s.AddedRowColor), ("UntouchedRowColor", s.UntouchedRowColor)}
            Dim key As String = item.Item1
            Dim value As String = item.Item2
            require(String.IsNullOrWhiteSpace(value) OrElse Regex.IsMatch(value.Trim(), "^#[0-9A-Fa-f]{6}$"),
                $"{key}「{value}」は ""#RRGGBB"" の形式で書いてください。")
        Next

        ' バックアップ・ファイル名
        ' BackupFolder が空だと、バックアップがオーダーフォルダの直下に作られて散らかるので、世代を残すときは必須
        require(s.BackupGenerations <= 0 OrElse Not String.IsNullOrWhiteSpace(s.BackupFolder),
            "BackupGenerations が 1 以上のときは BackupFolder を空にできません。")
        require(Not String.IsNullOrWhiteSpace(s.SplitFileNameFormat), "SplitFileNameFormat が空です。")
        require(Not String.IsNullOrWhiteSpace(s.PlanFileName), "PlanFileName が空です。")

        ' 誤りがあれば、1行に1つずつ「・」を付けてまとめて出す
        If errors.Count > 0 Then
            Throw New InvalidOperationException("settings.json の誤り:" & Environment.NewLine _
                & String.Join(Environment.NewLine, errors.Select(Function(e) "  ・" & e)))
        End If
    End Sub

    ''' <summary>抽出条件（RowFilters・TehaiRowFilters）の書き方を確かめ、誤りを errors に書き足す。</summary>
    ''' <param name="name">設定の項目名（エラーのメッセージに使う）</param>
    ''' <param name="filters">抽出条件。Nothing なら確かめない</param>
    ''' <param name="errors">誤りを書き足すリスト</param>
    Private Sub ValidateFilters(name As String, filters As List(Of RowFilter), errors As List(Of String))
        If filters Is Nothing Then Return
        For i As Integer = 0 To filters.Count - 1
            Dim f = filters(i)
            Dim at As String = $"{name} の {i + 1} 件目"
            If f Is Nothing Then
                errors.Add($"{at}が空（null）です。")
                Continue For
            End If
            If String.IsNullOrWhiteSpace(f.Column) Then errors.Add($"{at}: Column が空です。")
            Dim op As String = If(f.[Operator], "").ToLowerInvariant()
            If Not RowFilter.Operators.Contains(op) Then
                errors.Add($"{at}: Operator「{f.[Operator]}」は使えません（使えるのは {String.Join(" / ", RowFilter.OperatorNames)}）。")
                Continue For
            End If
            Select Case op
                Case "in", "notin"
                    If f.Values Is Nothing OrElse f.Values.Count = 0 OrElse f.Values.Any(Function(v) v Is Nothing) Then
                        errors.Add($"{at}: Operator が {f.[Operator]} のときは、Values に値を1つ以上書いてください（null は書けません）。")
                    End If
                Case "equals", "notequals", "contains", "notcontains", "regex"
                    If f.Value Is Nothing Then
                        errors.Add($"{at}: Value が null です。")
                    ElseIf op = "regex" Then
                        Try
                            Dim unused As New Regex(f.Value, RegexOptions.IgnoreCase)
                        Catch ex As ArgumentException
                            errors.Add($"{at}: Value「{f.Value}」は正規表現として正しくありません（{ex.Message}）。")
                        End Try
                    End If
            End Select
        Next
    End Sub

    ''' <summary>
    ''' 相対パスを baseDir 基準の絶対パスにする。絶対パスならそのまま（"." や ".." は整理される）。
    ''' 空のときは空のまま返す（空かどうかの確認は <see cref="Validate"/> で行うため、ここではエラーにしない）。
    ''' </summary>
    Private Function ToFullPath(path As String, baseDir As String) As String
        Return If(String.IsNullOrWhiteSpace(path), path, IO.Path.GetFullPath(path, baseDir))
    End Function

    ''' <summary>
    ''' 設定の CsvEncoding の名前から文字コードを返す。
    ''' </summary>
    ''' <remarks>
    ''' <list type="bullet">
    '''   <item>"utf-8" / "utf8" → UTF-8（BOM なし）</item>
    '''   <item>"utf-8-bom" / "utf8bom" → UTF-8（BOM あり。Excel で CSV をダブルクリックして開くと文字化けしない）</item>
    '''   <item>それ以外 → .NET の名前で探す（"shift_jis" など）。Shift_JIS を使うには、
    '''         Main で CodePagesEncodingProvider を登録しておく必要がある</item>
    ''' </list>
    ''' <para>大文字・小文字は区別しない。</para>
    ''' </remarks>
    ''' <exception cref="ArgumentException">知らない文字コード名のとき</exception>
    Friend Function GetEncoding(name As String) As Encoding
        Select Case name.ToLowerInvariant()
            Case "utf-8", "utf8" : Return New UTF8Encoding(False)
            Case "utf-8-bom", "utf8bom" : Return New UTF8Encoding(True)
            Case Else : Return Encoding.GetEncoding(name)
        End Select
    End Function
End Module
