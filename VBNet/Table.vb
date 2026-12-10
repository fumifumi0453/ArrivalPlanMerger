''' <summary>
''' 見出し付きの表データ。受信 Excel・分割CSV・入荷予定ファイルの中身を、すべてこの形で扱う。
''' </summary>
''' <remarks>
''' セルの値はすべて文字列で持つ（数値や日付も、画面に表示されている文字列のまま）。
''' 行（<see cref="Rows"/>）の各要素は、<see cref="Header"/> と同じ順番の列の値の並び。
''' 行によっては見出しより列が少ないことがあるので、値を取り出すときは行の長さを確かめること。
''' </remarks>
Public NotInheritable Class Table
    ''' <summary>見出し（列名）の並び。</summary>
    Public ReadOnly Property Header As New List(Of String)()

    ''' <summary>データ行。見出し行は含まない。空行は読み込むときに飛ばしてある。</summary>
    Public ReadOnly Property Rows As New List(Of List(Of String))()

    ''' <summary>
    ''' 読み込むときに飛ばした空行の、シート上の行番号（1始まり）。入荷予定ファイルを読んだときだけ入る。
    ''' 書き戻すときにシートからもこの行を削除して、見出しより右に手で書いたメモ列などとデータの行がずれないようにする。
    ''' </summary>
    Public ReadOnly Property BlankSheetRows As New List(Of Integer)()

    ''' <summary>列名の位置（0始まり）。見つからなければ -1。大文字・小文字も含めて完全に一致する列名を探す。</summary>
    Public Function IndexOf(column As String) As Integer
        Return Header.FindIndex(Function(h) String.Equals(h, column, StringComparison.Ordinal))
    End Function
End Class
