Imports System.IO
Imports System.Text

''' <summary>
''' CSV の読み書き（ダブルクォート・改行入りセル対応）。
''' </summary>
''' <remarks>
''' <para>書くとき: 分割CSV（⑤）。区切りはカンマ、改行は CRLF。</para>
''' <para>読むとき: 以前の CSV 版の入荷予定ファイルを Excel に移行するとき。</para>
''' <para>カンマ・ダブルクォート・改行を含むセルは "…" で囲み、中の " は "" にする（Excel と同じ書き方）。</para>
''' </remarks>
Friend Module CsvFile
    ''' <summary>
    ''' CSV ファイルを表として読む。1行目を見出しとする。
    ''' </summary>
    ''' <remarks>
    ''' <para>ファイルの先頭に BOM があれば、その文字コードで読む（enc より優先）。</para>
    ''' <para>読めないバイトがあればエラーにする（文字化けしたまま入荷予定ファイルに引き継がないため）。BOM があるときも同じ。</para>
    ''' <para>見出しは前後の空白を除く。すべてのセルが空の行は読み飛ばす。
    ''' 見出しより列が少ない行は、足りない分を空文字で埋める。</para>
    ''' </remarks>
    ''' <param name="path">CSV ファイルのパス</param>
    ''' <param name="enc">文字コード（BOM が無いときに使う）</param>
    ''' <returns>読み込んだ表。ファイルが空なら、見出しも行も無い表</returns>
    ''' <exception cref="InvalidOperationException">文字コードが合わないとき、CSV の形式が正しくないとき</exception>
    Friend Function Read(path As String, enc As Encoding) As Table
        Dim table As New Table()
        ' Excel で開いたままでも読めるように共有モードで読む
        Dim bytes As Byte() = FileUtil.ReadAllBytesShared(path)

        ' 読めないバイトを「?」や「�」に置き換えず、例外にする文字コードで読む。
        ' BOM があればその文字コード（BOM の後ろも、読めないバイトはエラーにする）、無ければ enc
        Dim strict As Encoding = DirectCast(enc.Clone(), Encoding)
        strict.DecoderFallback = DecoderFallback.ExceptionFallback
        Dim fileEnc As Encoding
        Dim bomLength As Integer
        If StartsWith(bytes, &HEF, &HBB, &HBF) Then
            fileEnc = New UTF8Encoding(False, True) : bomLength = 3
        ElseIf StartsWith(bytes, &HFF, &HFE, &H0, &H0) Then
            fileEnc = New UTF32Encoding(False, False, True) : bomLength = 4
        ElseIf StartsWith(bytes, &H0, &H0, &HFE, &HFF) Then
            fileEnc = New UTF32Encoding(True, False, True) : bomLength = 4
        ElseIf StartsWith(bytes, &HFF, &HFE) Then
            fileEnc = New UnicodeEncoding(False, False, True) : bomLength = 2
        ElseIf StartsWith(bytes, &HFE, &HFF) Then
            fileEnc = New UnicodeEncoding(True, False, True) : bomLength = 2
        Else
            fileEnc = strict : bomLength = 0
        End If
        Dim text As String
        Try
            text = fileEnc.GetString(bytes, bomLength, bytes.Length - bomLength)
        Catch ex As DecoderFallbackException
            Throw New InvalidOperationException(
                $"{path} を文字コード {fileEnc.WebName} として読めません。CsvEncoding の設定とファイルの文字コードを確認してください。")
        End Try

        Dim records = Parse(text, path)
        If records.Count = 0 Then Return table

        table.Header.AddRange(records(0).Select(Function(h) h.Trim()))
        For Each rec In records.Skip(1)
            If rec.All(Function(x) String.IsNullOrWhiteSpace(x)) Then Continue For
            While rec.Count < table.Header.Count
                rec.Add("")
            End While
            table.Rows.Add(rec)
        Next
        Return table
    End Function

    ''' <summary>bytes が head で始まるか（BOM の判定用。C# 版のリストパターン [0xEF, 0xBB, 0xBF, ..] に当たる）</summary>
    Private Function StartsWith(bytes As Byte(), ParamArray head As Integer()) As Boolean
        If bytes.Length < head.Length Then Return False
        For i As Integer = 0 To head.Length - 1
            If bytes(i) <> head(i) Then Return False
        Next
        Return True
    End Function

    ''' <summary>
    ''' CSV の文字列を、レコード（行）ごとのセルのリストに分ける。
    ''' </summary>
    ''' <remarks>
    ''' <para>1文字ずつ読み、"…" の中にいるか（inQuotes）で動きを変える。</para>
    ''' <list type="bullet">
    '''   <item>"…" の中: "" は " 1文字、" だけなら囲みの終わり。カンマや改行もセルの文字として扱う</item>
    '''   <item>"…" の外: セルの先頭の " で囲みの始まり、カンマでセルの区切り、LF で行の区切り。CR は読み捨てる（CRLF でも LF でも読める）</item>
    '''   <item>"…" の前後の空白・タブは読み捨てる（例: <c>A1, "B,C" ,X</c> → [A1] [B,C] [X]。手で編集した CSV のため）</item>
    '''   <item>セルの途中の " （例: <c>3"ボルト</c>）は、囲みではなくそのままの文字として扱う
    '''         （囲みの始まりとみなすと、次の " までの改行やカンマを全部1つのセルに入れてしまい、以降の行がずれる）</item>
    ''' </list>
    ''' <para>例: <c>A,"B,C","D""E",F"G</c> → [A] [B,C] [D"E] [F"G]</para>
    ''' <para>最後の行に改行が無くても、その行も読む。</para>
    ''' <para>形式が壊れているとき（" が閉じていない、<c>"abc"x</c> のように囲みの後ろに空白以外の文字がある）はエラーにする。
    ''' そのまま読むと、行や列がずれた内容を入荷予定ファイルに引き継いでしまうため。</para>
    ''' </remarks>
    ''' <param name="text">CSV ファイルの中身</param>
    ''' <param name="path">CSV ファイルのパス（エラーのメッセージ用）</param>
    ''' <returns>行ごとのセルのリスト（行によって列数が違うことがある）</returns>
    ''' <exception cref="InvalidOperationException">CSV の形式が正しくないとき</exception>
    Private Function Parse(text As String, path As String) As List(Of List(Of String))
        Dim result As New List(Of List(Of String))()
        Dim row As New List(Of String)()         ' 読んでいる途中の行
        Dim field As New StringBuilder()         ' 読んでいる途中のセル
        Dim inQuotes As Boolean = False          ' "…" の中にいるか
        Dim quoted As Boolean = False            ' 今のセルが "…" で囲まれていたか（囲みが終わった後も True）
        Dim line As Integer = 1                  ' 今読んでいるファイルの行番号（エラーのメッセージ用）
        Dim quoteLine As Integer = 1             ' 今の "…" が始まった行番号

        Dim i As Integer = 0
        While i < text.Length
            Dim ch As Char = text(i)
            If ch = ControlChars.Lf Then line += 1
            If inQuotes Then
                If ch = """"c Then
                    ' "" は " 1文字。" が1つだけなら囲みの終わり
                    If i + 1 < text.Length AndAlso text(i + 1) = """"c Then
                        field.Append(""""c)
                        i += 1
                    Else
                        inQuotes = False
                    End If
                Else
                    field.Append(ch)   ' カンマ・改行も含めてセルの文字
                End If
            ElseIf ch = """"c AndAlso Not quoted AndAlso IsBlank(field) Then
                ' セルの先頭の " は囲みの始まり（前の空白は捨てる）
                field.Clear()
                inQuotes = True
                quoted = True
                quoteLine = line
            ElseIf ch = ","c Then
                ' セルの区切り
                row.Add(field.ToString()) : field.Clear() : quoted = False
            ElseIf ch = ControlChars.Cr Then
                ' CRLF の CR は読み捨てる
            ElseIf ch = ControlChars.Lf Then
                ' 行の区切り
                row.Add(field.ToString()) : field.Clear() : quoted = False
                result.Add(row) : row = New List(Of String)()
            ElseIf quoted Then
                ' "…" の後ろの空白は捨てる
                If ch <> " "c AndAlso ch <> ControlChars.Tab Then
                    ' "…" で囲んだセルの後ろに文字がある（"abc"x など）
                    Throw New InvalidOperationException(
                        $"{path} の {line} 行目の形式が正しくありません（""…"" で囲んだ値の後ろに文字があります）。")
                End If
            Else
                field.Append(ch)   ' セルの途中の " も、そのままの文字
            End If
            i += 1
        End While
        If inQuotes Then
            Throw New InvalidOperationException($"{path} の {quoteLine} 行目の形式が正しくありません（"" が閉じていません）。")
        End If

        ' 最後の行（ファイルの最後に改行が無いとき）
        If field.Length > 0 OrElse quoted OrElse row.Count > 0 Then
            row.Add(field.ToString())
            result.Add(row)
        End If
        Return result
    End Function

    ''' <summary>セルの読みかけの文字が、空か空白・タブだけか</summary>
    Private Function IsBlank(field As StringBuilder) As Boolean
        For i As Integer = 0 To field.Length - 1
            If field(i) <> " "c AndAlso field(i) <> ControlChars.Tab Then Return False
        Next
        Return True
    End Function

    ''' <summary>
    ''' 表を CSV ファイルに書く（1行目に見出し、改行は CRLF）。
    ''' </summary>
    ''' <remarks>
    ''' <para>文字コードは enc のまま（Shift_JIS なら BOM なし。UTF-8 の BOM の有無は enc で決まる）。
    ''' 同じ名前のファイルがあれば上書きする。</para>
    ''' <para>enc で表せない文字（Shift_JIS の「𠮷」など）は「?」になる。分割CSV は記録用で、
    ''' 入荷予定ファイルには元の文字のまま入るので、エラーにはせず警告をログに出す。
    ''' （「¥」→「\」のように、似た文字に置き換えて書かれる文字は警告しない）</para>
    ''' </remarks>
    ''' <param name="path">書き込む CSV ファイルのパス</param>
    ''' <param name="table">書き込む表</param>
    ''' <param name="enc">文字コード</param>
    Friend Sub Write(path As String, table As Table, enc As Encoding)
        Dim sb As New StringBuilder()
        sb.Append(String.Join(",", table.Header.Select(AddressOf Escape))).Append(vbCrLf)
        For Each row In table.Rows
            sb.Append(String.Join(",", row.Select(AddressOf Escape))).Append(vbCrLf)
        Next
        Dim text As String = sb.ToString()

        ' 「?」になってしまう文字があるか確かめる（あれば、どの文字かをログに出す）
        Dim lost As String = FirstLostChar(text, enc)
        If lost IsNot Nothing Then
            Log($"[警告] 文字「{lost}」などは文字コード {enc.WebName} で表せないため、分割CSV では「?」になります" _
                & $"（入荷予定ファイルには正しく入ります）: {IO.Path.GetFileName(path)}")
        End If

        ' 一時ファイルに書いてから置き換える（途中で落ちても元ファイルが壊れない）
        Dim tmp As String = path & ".tmp"
        Using sw As New StreamWriter(tmp, False, enc)
            sw.Write(text)
        End Using
        File.Move(tmp, path, True)
    End Sub

    ''' <summary>
    ''' enc で書くと「?」になってしまう最初の文字（サロゲートペアは2文字で1つ）。無ければ Nothing。
    ''' </summary>
    ''' <remarks>
    ''' 1文字ずつ enc で書いて読み戻し、「?」になるかで調べる。enc の普段の置き換え方（Shift_JIS なら「¥」→「\」などの似た文字）で
    ''' 書けるものは「?」にならないので、警告しない。同じ文字は1回だけ調べる。
    ''' </remarks>
    Private Function FirstLostChar(text As String, enc As Encoding) As String
        Dim done As New HashSet(Of String)()
        Dim i As Integer = 0
        While i < text.Length
            If AscW(text(i)) >= &H80 Then   ' ASCII はどの文字コードでも書ける
                Dim ch As String
                If Char.IsHighSurrogate(text(i)) AndAlso i + 1 < text.Length AndAlso Char.IsLowSurrogate(text(i + 1)) Then
                    ch = text.Substring(i, 2)
                    i += 1
                Else
                    ch = text(i).ToString()
                End If
                If done.Add(ch) AndAlso enc.GetString(enc.GetBytes(ch)).Contains("?"c) Then Return ch
            End If
            i += 1
        End While
        Return Nothing
    End Function

    ''' <summary>
    ''' CSV のセルとして書けるようにする。
    ''' カンマ・ダブルクォート・改行を含むときだけ "…" で囲み、中の " を "" にする。それ以外はそのまま。
    ''' </summary>
    ''' <remarks>例: <c>B,C</c> → <c>"B,C"</c>、<c>D"E</c> → <c>"D""E"</c>、<c>ABC</c> → <c>ABC</c></remarks>
    Private Function Escape(v As String) As String
        If v.IndexOfAny({","c, """"c, ControlChars.Cr, ControlChars.Lf}) < 0 Then Return v
        Return """" & v.Replace("""", """""") & """"
    End Function
End Module
