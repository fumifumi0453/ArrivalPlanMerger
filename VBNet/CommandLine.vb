''' <summary>
''' 起動時の引数を読んだ結果。
''' </summary>
''' <remarks>
''' <para>-- で始まるものは切り替え（順番は自由。大文字・小文字は区別しない）、それ以外は位置の引数。</para>
''' <list type="bullet">
'''   <item><c>--rebuild</c>: 再構成（位置の引数は、作り直すオーダー番号）</item>
'''   <item><c>--tehai</c>: 手配情報をマージ。受信フォルダの Excel を手配情報として読む（通常の処理だけ）</item>
'''   <item><c>--settings パス</c>: settings.json のパス</item>
''' </list>
''' <para>通常の処理では、位置の引数の1つ目が settings.json のパス（今までどおり）。</para>
''' <para>引数の誤りは、ここでは例外にせず <see cref="ErrorMessage"/> に入れておく。
''' 打ち間違いを黙って無視しないよう、呼び出し元でログを開いてからエラーにするため。</para>
''' </remarks>
Friend NotInheritable Class CommandLine
    ''' <summary>再構成（--rebuild）か。</summary>
    Public Property Rebuild As Boolean

    ''' <summary>手配情報をマージ（--tehai）か。</summary>
    Public Property Tehai As Boolean

    ''' <summary>引数で指定した settings.json のパス。指定が無ければ Nothing。</summary>
    Public Property SettingsPath As String

    ''' <summary>再構成で作り直すオーダー番号。空なら全オーダー（再構成でないときも空）。</summary>
    Public ReadOnly Property RebuildOrders As New List(Of String)()

    ''' <summary>引数の誤り（最初の1つ）。誤りが無ければ Nothing。</summary>
    Public Property ErrorMessage As String

    ''' <summary>引数を読む。</summary>
    ''' <param name="args">Main の引数</param>
    Friend Shared Function Parse(args As String()) As CommandLine
        Dim cl As New CommandLine()
        Dim positional As New List(Of String)()
        Dim i As Integer = 0
        While i < args.Length
            Dim a As String = args(i).Trim()
            If a.Length = 0 Then
                ' 空の引数は無視する
            ElseIf String.Equals(a, "--rebuild", StringComparison.OrdinalIgnoreCase) Then
                cl.Rebuild = True
            ElseIf String.Equals(a, "--tehai", StringComparison.OrdinalIgnoreCase) Then
                cl.Tehai = True
            ElseIf String.Equals(a, "--settings", StringComparison.OrdinalIgnoreCase) Then
                If i + 1 >= args.Length OrElse args(i + 1).Trim().Length = 0 Then
                    cl.SetError("--settings の後に settings.json のパスがありません。")
                ElseIf cl.SettingsPath IsNot Nothing Then
                    cl.SetError("--settings が2回あります。")
                Else
                    cl.SettingsPath = args(i + 1)
                End If
                i += 1   ' パスを読み飛ばす
            ElseIf a.StartsWith("--") Then
                cl.SetError($"知らない引数です: {a}（使えるのは --rebuild、--tehai、--settings パス）")
            Else
                positional.Add(a)
            End If
            i += 1
        End While

        If cl.Rebuild Then
            cl.RebuildOrders.AddRange(positional)
        ElseIf positional.Count > 0 Then
            ' 通常の処理で書ける位置の引数は、settings.json のパス1つだけ
            If cl.SettingsPath IsNot Nothing Then
                cl.SetError($"settings.json のパスが2つあります（--settings と {positional(0)}）。")
            Else
                cl.SettingsPath = positional(0)
            End If
            If positional.Count > 1 Then
                cl.SetError($"余分な引数です: {String.Join(" ", positional.Skip(1))}（通常の処理で書ける位置の引数は、settings.json のパス1つだけです）")
            End If
        End If
        Return cl
    End Function

    ''' <summary>引数の誤りを記録する。最初の1つだけを残す。</summary>
    Private Sub SetError(message As String)
        If ErrorMessage Is Nothing Then ErrorMessage = message
    End Sub
End Class
