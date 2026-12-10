Imports System.IO
Imports System.Text.RegularExpressions

''' <summary>
''' オーダー別フォルダ（検索・作成・名前の付け直し・完納の印）。
''' </summary>
''' <remarks>
''' <para>オーダー別フォルダは OrderRootFolder の直下にあり、名前は OrderFolderNameFormat（既定は「{order}：{name}」）で決まる。
''' 例: オーダー番号 A1_2、オーダー名 東京工場 → 「A1_2：東京工場」</para>
''' <para>フォルダの名前は、次のように変わっていく。</para>
''' <code>
'''   （以前の形式）A1_2 / A1_2__東京工場 / [A1_2]東京工場
'''        ↓ そのオーダーが来たときに付け直す
'''   A1_2：東京工場
'''        ↓ 来なかった回の最後に、完納の印を付ける
'''   【完納】A1_2：東京工場
'''        ↓ また来たら、印を外す
'''   A1_2：東京工場
''' </code>
''' <para>フォルダ名に使えない文字（\ / : * ? " &lt; &gt; | など）は _ に置き換える。
''' 末尾の「.」と空白や、CON などの予約名も _ で直す（<see cref="FileUtil.SafeFileName"/>）。</para>
''' </remarks>
Friend Module OrderFolders
    ''' <summary>
    ''' オーダー別フォルダを探す。無ければ作る。
    ''' ・「オーダー番号：オーダー名」のフォルダがあればそれを使う
    ''' ・オーダー名が違うフォルダや、以前の形式（「番号」だけ、「番号__名前」、「[番号]名前」）のフォルダがあれば、名前を付け直して使う
    ''' </summary>
    ''' <param name="s">設定</param>
    ''' <param name="order">オーダー番号</param>
    ''' <param name="name">オーダー名（無ければ空文字）</param>
    ''' <param name="ctx">実行全体で共有する情報（この実行で使ったフォルダを覚えておく）</param>
    ''' <param name="changes">この受信ファイルで行った変更の記録（新しく作ったフォルダを書き足す）</param>
    ''' <returns>オーダー別フォルダのパス。フォルダが無く、作らない設定のときは Nothing</returns>
    ''' <exception cref="InvalidOperationException">この実行で先に処理した別のオーダー番号と、同じフォルダになるとき</exception>
    Friend Function [Get](s As Settings, order As String, name As String, ctx As RunContext, changes As FileChanges) As String
        Dim desiredName As String = OrderFolderName(s, order, name)

        ' 別のオーダー番号が同じフォルダにならないか確かめる
        ' （フォルダ名に使えない文字は _ に置き換えるので、"A/1" と "A_1" は同じフォルダになる。
        '   そのまま進むと、先のオーダーのフォルダの名前を付け直して、2つのオーダーの行を1つの入荷予定ファイルに混ぜてしまう）
        ' 前回までの実行で作ったフォルダとの重なりは、フォルダを探すとき（FindOrCreate）とマージのとき（PlanMerger.Merge）に、
        ' 入荷予定ファイルのオーダー番号で確かめる
        ' 既にこの実行で使ったオーダーは、使い始めたときに確かめているので、もう一度は確かめない
        ' （比べる先頭部分は、どちらのオーダーもオーダー名を空にして作る。オーダー名で結果が変わらないように）
        If Not ctx.OrderFolders.ContainsKey(order) Then
            Dim prefix As String = OrderPrefix(s, order, OrderFolderName(s, order, ""))
            Dim other As String = ctx.OrderFolders.Keys.FirstOrDefault(
                Function(o) String.Equals(OrderPrefix(s, o, OrderFolderName(s, o, "")), prefix, StringComparison.OrdinalIgnoreCase))
            If other IsNot Nothing Then
                Throw New InvalidOperationException(
                    $"オーダー番号「{other}」と「{order}」は、フォルダ名にすると同じ「{prefix}」になるため、別のフォルダに分けられません。オーダー番号を確認してください。")
            End If
        End If

        ' 同じ実行の中で既に使ったフォルダがあれば、そのまま使う
        ' （受信ファイルごとにオーダー名が違っても、実行の途中でフォルダ名を変えない。1回の実行の中でフォルダ名が何度も変わらないように）
        Dim used As String = Nothing
        If ctx.OrderFolders.TryGetValue(order, used) AndAlso Directory.Exists(used) Then
            If Not String.Equals(Path.GetFileName(used), desiredName, StringComparison.OrdinalIgnoreCase) Then
                Log($"  [警告] オーダー {order} のオーダー名が、先に取り込んだ受信ファイルと違います。" _
                    & $"この実行の間は {Path.GetFileName(used)} のまま使います（{desiredName}）")
            End If
            Return used
        End If

        Dim folder As String = FindOrCreate(s, order, desiredName, changes, rename:=Not ctx.TehaiMode)
        If folder IsNot Nothing Then ctx.OrderFolders(order) = folder
        Return folder
    End Function

    ''' <summary>
    ''' 形式（OrderFolderNameFormat）にオーダー番号・オーダー名を入れたフォルダ名。
    ''' 前後の空白を除き、フォルダ名に使えない文字・名前を直す（オーダー名が空のとき「A1_2：」のように末尾が区切りになることはある）。
    ''' </summary>
    Private Function OrderFolderName(s As Settings, order As String, name As String) As String
        Return FileUtil.SafeFileName(s.OrderFolderNameFormat.Replace("{order}", order).Replace("{name}", name).Trim())
    End Function

    ''' <summary>
    ''' フォルダ名のうち、オーダー番号で決まる先頭部分（既定の形式なら「A1_2：」）。
    ''' 形式に {name} が無ければ、フォルダ名全体（desiredName）。
    ''' </summary>
    ''' <remarks>
    ''' <para>区切りの「：」まで含めて比べるので、「A1：」と「A1_2：」を取り違えることはない。
    ''' 区切りが「-」のように番号にも出てくる文字だと、「A1-」は「A1-2-東京」の先頭にも一致する。
    ''' そのようなフォルダは、中の入荷予定ファイルのオーダー番号で見分ける（<see cref="FindOrCreate"/>）。</para>
    ''' <para>予約名のために前に _ が付いたフォルダ名（"_CON.1：東京"）は、_ を外してから比べる（<see cref="FileUtil.StripReservedMark"/>）。</para>
    ''' </remarks>
    Private Function OrderPrefix(s As Settings, order As String, desiredName As String) As String
        Dim nameAt As Integer = s.OrderFolderNameFormat.IndexOf("{name}", StringComparison.Ordinal)
        Dim prefix As String = If(nameAt >= 0,
            FileUtil.SanitizeFileName(s.OrderFolderNameFormat.Substring(0, nameAt).Replace("{order}", order)),
            desiredName)
        Return If(prefix.Length = 0, desiredName, prefix)   ' 形式が {name} で始まるとき、全フォルダに一致しないように
    End Function

    ''' <summary>完納の印（CompletedFolderPrefix）を外したフォルダ名</summary>
    Private Function StripCompleted(s As Settings, folderName As String) As String
        Return If(folderName.StartsWith(s.CompletedFolderPrefix, StringComparison.OrdinalIgnoreCase),
            folderName.Substring(s.CompletedFolderPrefix.Length), folderName)
    End Function

    ''' <summary>完納の印と、予約名のために付けた _ を外したフォルダ名（オーダー番号と比べる部分）</summary>
    Private Function Bare(s As Settings, folderName As String) As String
        Return FileUtil.StripReservedMark(StripCompleted(s, folderName))
    End Function

    ''' <summary>
    ''' フォルダ名が、そのオーダー番号のフォルダの名前に見えるか（完納の印が付いていてもよい）。
    ''' </summary>
    ''' <remarks>
    ''' <list type="bullet">
    '''   <item>今の形式    : 「番号：…」（オーダー番号で決まる先頭部分 <see cref="OrderPrefix"/> で始まる）</item>
    '''   <item>以前の形式  : 「番号」だけ、「番号__…」、「[番号]…」</item>
    ''' </list>
    ''' 名前だけで比べるので、区切りが番号にも出てくる形式（「A1-」と「A1-2-東京」）や、フォルダ名にすると同じになる番号
    ''' （"A/1" と "A_1"）は見分けられない。それは入荷予定ファイルの中のオーダー番号で見分ける（<see cref="PlanMerger.OtherOrder"/>）。
    ''' </remarks>
    ''' <param name="s">設定</param>
    ''' <param name="folderName">フォルダ名（パスではなく名前だけ）</param>
    ''' <param name="order">オーダー番号</param>
    Friend Function NameMatches(s As Settings, folderName As String, order As String) As Boolean
        Dim n As String = Bare(s, folderName)
        Dim orderPart As String = FileUtil.SanitizeFileName(order)   ' 以前の形式のフォルダ名に入っているオーダー番号
        Return n.StartsWith(OrderPrefix(s, order, OrderFolderName(s, order, "")), StringComparison.OrdinalIgnoreCase) _
            OrElse n.Equals(orderPart, StringComparison.OrdinalIgnoreCase) _
            OrElse n.StartsWith(orderPart & "__", StringComparison.OrdinalIgnoreCase) _
            OrElse n.StartsWith("[" & orderPart & "]", StringComparison.OrdinalIgnoreCase)
    End Function

    ''' <summary>
    ''' オーダー別フォルダを OrderRootFolder の中から探す。見つかれば名前を付け直し、無ければ作る。
    ''' </summary>
    ''' <remarks>
    ''' <para>探す順番</para>
    ''' <list type="number">
    '''   <item>付けたい名前（desiredName）のフォルダがあれば、それを使う</item>
    '''   <item>同じオーダー番号のフォルダ（オーダー名が違う、以前の形式、完納の印が付いている）があれば、desiredName に付け直して使う。
    '''         付け直せなければ（中のファイルを開いているなど）、元の名前のまま使う。
    '''         ただし、中の入荷予定ファイルに別のオーダー番号の行があるフォルダは使わない（名前も変えない）</item>
    '''   <item>どれも無ければ、CreateOrderFolderIfMissing が True なら作る。False なら Nothing（このオーダーは飛ばす）</item>
    ''' </list>
    ''' </remarks>
    ''' <param name="s">設定</param>
    ''' <param name="order">オーダー番号</param>
    ''' <param name="desiredName">付けたいフォルダ名（<see cref="OrderFolderName"/> で作ったもの）</param>
    ''' <param name="changes">この受信ファイルで行った変更の記録（新しく作ったフォルダを書き足す）</param>
    ''' <param name="rename">
    ''' False なら、見つかったフォルダの名前を付け直さずにそのまま使う（手配情報 --tehai。【完納】の印もオーダー名も変えない）
    ''' </param>
    ''' <returns>オーダー別フォルダのパス。フォルダが無く、作らない設定のときは Nothing</returns>
    Private Function FindOrCreate(s As Settings, order As String, desiredName As String, changes As FileChanges,
                                  Optional rename As Boolean = True) As String
        Dim desired As String = Path.Combine(s.OrderRootFolder, desiredName)
        If Directory.Exists(desired) Then Return desired   ' Windows のフォルダ名は大文字・小文字を区別しないので、"a1：…" も見つかる

        ' フォルダ名のうち、オーダー番号で決まる先頭部分（既定の形式なら「A1_2：」）
        Dim orderPrefixText As String = OrderPrefix(s, order, desiredName)

        ' フォルダの入荷予定ファイルにある、別のオーダー番号（無ければ Nothing）
        ' 読めないとき（開いている・壊れているなど）は、ここでは判断しない（マージのときにもう一度確かめて、エラーにする）
        Dim otherOrderIn As Func(Of String, String) =
            Function(dir)
                Dim planPath As String = Path.Combine(dir, s.PlanFileName)
                If Not File.Exists(planPath) Then Return Nothing
                Try
                    Return PlanMerger.OtherOrder(PlanFile.Read(planPath, s), s, order, Path.GetFileName(dir))
                Catch ex As Exception
                    Return Nothing
                End Try
            End Function

        ' 同じオーダー番号の既存フォルダ（完納になったフォルダも含む）
        ' 完納になったオーダーがまた来たら、完納の印を外して使う
        Dim existing As List(Of String)
        If Directory.Exists(s.OrderRootFolder) Then
            existing = Directory.GetDirectories(s.OrderRootFolder) _
                .Where(Function(d) NameMatches(s, Path.GetFileName(d), order)) _
                .OrderBy(Function(d) If(String.Equals(Path.GetFileName(d), StripCompleted(s, Path.GetFileName(d)), StringComparison.Ordinal), 0, 1)) _
                .ThenBy(Function(d) If(Bare(s, Path.GetFileName(d)).StartsWith(orderPrefixText, StringComparison.OrdinalIgnoreCase), 0, 1)) _
                .ToList()
            ' ↑ 完納でないフォルダ、今の形式のフォルダを優先する
        Else
            existing = New List(Of String)()
        End If

        ' 別のオーダーの入荷予定ファイルが入っているフォルダは使わない（名前も変えない）
        ' （"A/1" と "A_1" のようにフォルダ名にすると同じになるオーダー番号や、区切りが「-」の形式での「A1-2-…」と「A1」など。
        '   名前を付け直してしまうと、別のオーダーのフォルダから完納の印が外れたり、名前が変わったりする）
        existing = existing.Where(
            Function(d)
                Dim other As String = otherOrderIn(d)
                If other IsNot Nothing Then
                    Log($"[警告] フォルダ {Path.GetFileName(d)} には別のオーダー番号「{other}」の入荷予定ファイルがあるため、" _
                        & $"オーダー {order} のフォルダとして使いません。")
                End If
                Return other Is Nothing
            End Function).ToList()

        ' 同じオーダー番号のフォルダが複数あるときは、優先順の先頭だけを使う（ほかのフォルダはそのまま残す）
        If existing.Count > 1 Then
            Log($"[警告] オーダー {order} のフォルダが複数あります。{Path.GetFileName(existing(0))} を使います: " _
                & String.Join(", ", existing.Select(Function(d) Path.GetFileName(d))))
        End If

        If existing.Count > 0 Then
            ' 見つかったフォルダを、今の形式の名前に付け直す（完納の印もここで外れる）
            ' 付け直しは、エラーで元に戻すときも戻さない（次の実行でも同じ名前に付け直すだけなので）
            Dim found As String = existing(0)

            ' 手配情報（--tehai）のときは付け直さない。仮の情報なので、【完納】の印もオーダー名もそのまま
            If Not rename Then Return found
            Try
                Directory.Move(found, desired)
                Log($"フォルダ名を変更: {Path.GetFileName(found)} → {desiredName}")
                Return desired
            Catch ex As Exception
                ' 中のファイルを開いているなどで変更できないときは、元のフォルダをそのまま使う
                Log($"[警告] フォルダ名を変更できないため元の名前のまま使います: {Path.GetFileName(found)} ({ex.Message})")
                Return found
            End Try
        End If

        If Not s.CreateOrderFolderIfMissing Then
            Log($"[警告] フォルダが無いためスキップ: {desired}")
            Return Nothing
        End If
        Directory.CreateDirectory(desired)
        changes.CreatedFolders.Add(desired)   ' エラーで元に戻すときに、空なら消せるよう記録する
        Log($"フォルダ作成: {desired}")
        Return desired
    End Function

    ''' <summary>
    ''' ⑧ 今回分割ファイルを作らなかったオーダー別フォルダの名前の前に、完納の印（CompletedFolderPrefix）を付ける。
    ''' </summary>
    ''' <remarks>
    ''' <para>フォルダの名前を変えるだけで、中のファイルは操作しない。</para>
    ''' <para>次のフォルダは対象にしない</para>
    ''' <list type="bullet">
    '''   <item>今回分割ファイルを作ったフォルダ（processedFolders にあるもの）</item>
    '''   <item>既に完納の印が付いているフォルダ</item>
    '''   <item>オーダーフォルダの形式（既定なら「番号：名前」）に合わないフォルダ（作業用のフォルダや、以前の形式のフォルダなど）</item>
    ''' </list>
    ''' </remarks>
    ''' <param name="s">設定</param>
    ''' <param name="processedFolders">今回分割ファイルを作ったフォルダ（絶対パス、末尾の \ なし）</param>
    ''' <returns>フォルダ名を変更できなかった件数</returns>
    Friend Function CompleteMissing(s As Settings, processedFolders As HashSet(Of String)) As Integer
        If Not Directory.Exists(s.OrderRootFolder) Then Return 0

        ' オーダーフォルダの形式（既定なら「番号：名前」）に合うフォルダだけを対象にする
        ' 作業用など、オーダー以外のフォルダには完納の印を付けない
        Dim pattern As Regex = FolderNamePattern(s.OrderFolderNameFormat)

        Dim count As Integer = 0, failed As Integer = 0
        ' ログが毎回同じ順番になるよう、名前順に処理する
        For Each folder In Directory.GetDirectories(s.OrderRootFolder).OrderBy(Function(d) d)
            ' processedFolders と同じ形（絶対パス、末尾の \ なし）にそろえて比べる
            If processedFolders.Contains(Path.GetFullPath(folder).TrimEnd("\"c, "/"c)) Then Continue For

            Dim name As String = Path.GetFileName(folder)
            If name.StartsWith(s.CompletedFolderPrefix, StringComparison.OrdinalIgnoreCase) Then Continue For ' 完納済み
            If Not pattern.IsMatch(name) Then Continue For                                                  ' オーダーフォルダではない

            ' 同じ名前の完納フォルダが既にあると名前を変えられない
            ' （例: 以前完納にした「【完納】A1：東京工場」が残っているところに、「A1：東京工場」を手で作った）
            Dim dest As String = Path.Combine(s.OrderRootFolder, s.CompletedFolderPrefix & name)
            If Directory.Exists(dest) Then
                failed += 1
                Log($"[エラー] 同じ名前のフォルダがあるため完納にできません: {Path.GetFileName(dest)}")
                Continue For
            End If
            Try
                Directory.Move(folder, dest)
                count += 1
                Log($"完納: {name} → {Path.GetFileName(dest)}")
            Catch ex As Exception
                ' 中のファイルを開いているなどでフォルダ名を変えられないとき
                failed += 1
                Log($"[エラー] フォルダ名を変更できないため完納にできません: {name} ({ex.Message})")
            End Try
        Next
        Log($"分割ファイルが無かったオーダーの完納処理: {count} 件" & If(failed > 0, $"（失敗 {failed} 件）", ""))
        Return failed
    End Function

    ''' <summary>フォルダ名の形式（例: "{order}：{name}"）から、フォルダ名に一致する正規表現を作る</summary>
    ''' <remarks>
    ''' <para>形式の文字はそのまま一致させ、{order} は1文字以上、{name} は0文字以上の任意の文字にする。
    ''' 例: "{order}：{name}" → <c>^(.+)：(.*)$</c>（「A1：東京工場」や「A1：」に一致し、「A1」や「作業用」には一致しない）</para>
    ''' <para>大文字・小文字は区別しない。</para>
    ''' </remarks>
    Private Function FolderNamePattern(format As String) As Regex
        ' Regex.Escape は { を \{ にするが } はそのままにするので、置き換える文字列は "\{order}" になる
        Dim p As String = Regex.Escape(format) _
            .Replace("\{order}", "(.+)") _
            .Replace("\{name}", "(.*)")
        Return New Regex("^" & p & "$", RegexOptions.IgnoreCase)
    End Function
End Module
