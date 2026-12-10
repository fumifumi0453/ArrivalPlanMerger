Imports System.IO
Imports ClosedXML.Excel

''' <summary>
''' 入荷予定ファイル（Excel）の読み書き。
''' </summary>
''' <remarks>
''' <para>表は1行目が見出し、2行目からがデータ（A 列から始まる）という決まり。</para>
''' <para>既存のファイルに書くときは、ファイルを開いて値だけを書き換える。
''' 列幅・フォントなど、ユーザーが Excel で付けた書式や、表のシート以外のシートはそのまま残る。
''' ただし行の背景色は、毎回「状態」の列から付け直す。</para>
''' </remarks>
Friend Module PlanFile
    ''' <summary>
    ''' 入荷予定ファイルの表のシートを読む。
    ''' </summary>
    ''' <remarks>
    ''' <para>列の数は、1行目（見出し行）の最後の値の入ったセルまで。見出しより右にある列（手で書いたメモなど）は読まない。</para>
    ''' <para>行の数は、シートの中で最後に値が入っているセルの行まで。</para>
    ''' <para>すべてのセルが空の行は表に入れず、その行番号を <see cref="Table.BlankSheetRows"/> に記録する
    ''' （書き込むときに、シートからも行ごと削除するため）。</para>
    ''' </remarks>
    ''' <param name="path">入荷予定ファイルのパス</param>
    ''' <param name="s">設定（表のシートの名前 PlanSheetName を使う）</param>
    ''' <returns>読み込んだ表。シートが空なら、見出しも行も無い表</returns>
    ''' <exception cref="InvalidOperationException">データがあるのに1行目（見出し行）が空のとき</exception>
    Friend Function Read(path As String, s As Settings) As Table
        Dim table As New Table()
        ' Excel で開いたままでも読めるように共有モードで開く
        Using fs As New FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
            Using wb As New XLWorkbook(fs)
                Dim ws As IXLWorksheet = GetPlanSheet(wb, s)

                Dim lastCell = ws.LastCellUsed()
                If lastCell Is Nothing Then Return table   ' シートが空
                Dim lastHeaderCell = ws.Row(1).LastCellUsed()
                Dim lastCol As Integer = If(lastHeaderCell Is Nothing, 0, lastHeaderCell.Address.ColumnNumber)   ' 見出し行の最後の列
                Dim lastRow As Integer = lastCell.Address.RowNumber

                ' 1行目が空なのにデータがあるときは止める
                ' （そのまま進むと、全行を空行とみなして削除してしまう）
                If lastCol = 0 Then
                    Throw New InvalidOperationException(
                        $"入荷予定ファイルのシート「{ws.Name}」の1行目（見出し行）が空です。1行目に見出しを入れてください: {path}")
                End If

                ' 見出しは前後の空白を除く（列名で探すときに、空白の違いで見つからなくならないように）
                For c As Integer = 1 To lastCol
                    table.Header.Add(InputExcel.CellText(ws.Cell(1, c)).Trim())
                Next

                ' データ。値は画面に見えている表示形式のままの文字列で読む（手で入力した日付なども、日本語版 Excel の見え方にする）
                For r As Integer = 2 To lastRow
                    Dim row As New List(Of String)(lastCol)
                    For c As Integer = 1 To lastCol
                        row.Add(InputExcel.CellText(ws.Cell(r, c)))
                    Next
                    If row.All(Function(x) String.IsNullOrWhiteSpace(x)) Then
                        table.BlankSheetRows.Add(r)
                        Continue For
                    End If
                    table.Rows.Add(row)
                Next
                Return table
            End Using
        End Using
    End Function

    ''' <summary>
    ''' 表を入荷予定ファイルに書き込む。ファイルが無ければ新しく作る。
    ''' </summary>
    ''' <remarks>
    ''' <para>処理の流れ（既存ファイルのとき）</para>
    ''' <list type="number">
    '''   <item>読み込むときに飛ばした空行を、シートから行ごと削除する</item>
    '''   <item>状態の列・最終更新日の列・キー列（KeyBlankValues の列）を今回足したときは、シートにも列を挿入する</item>
    '''   <item>見出しとデータを、すべて文字列として書き込む</item>
    '''   <item>前より行が減ったら、残った古い行を削除する</item>
    '''   <item>状態の列の値で、行の背景色を付け直す</item>
    '''   <item>一時ファイルに保存してから、元のファイルと置き換える</item>
    ''' </list>
    ''' <para>新しく作るときは、PlanSheetName のシートを作り、見出しを太字にして1行目を固定し、列幅を内容に合わせる。</para>
    ''' <para>行を削除・挿入するときは「行ごと」「列ごと」動かすので、見出しより右に手で書いたメモも一緒に動き、データとずれない。</para>
    ''' </remarks>
    ''' <param name="path">入荷予定ファイルのパス</param>
    ''' <param name="table">書き込む表（<see cref="Read"/> で読んだ表をマージしたもの）</param>
    ''' <param name="s">設定（シート名、状態の文字、色）</param>
    ''' <param name="statusIdx">状態の列の位置（0始まり）。行の色を決めるのに使う</param>
    ''' <param name="insertedColumns">
    ''' 今回 table に足した列の、table での位置（0始まり。状態・最終更新日・キー列）。
    ''' 既存ファイルなら、シートのこの位置に列ごと挿入して、列幅などの書式や見出しの右のメモもずらす。足していなければ空
    ''' </param>
    Friend Sub Write(path As String, table As Table, s As Settings, statusIdx As Integer,
                     insertedColumns As IReadOnlyCollection(Of Integer))
        Dim sheetName As String = s.PlanSheetName
        ' 既存ファイルがあれば開いて値だけ書き換える（列幅や色などの書式は残る）
        Dim isNew As Boolean = Not File.Exists(path)
        Using wb As XLWorkbook = If(isNew, New XLWorkbook(), OpenWorkbook(path))
            Dim ws As IXLWorksheet = If(isNew, wb.Worksheets.Add(sheetName), GetPlanSheet(wb, s))

            Dim cols As Integer = table.Header.Count
            Dim rows As Integer = table.Rows.Count + 1   ' 見出しの1行を含めたシートの行数

            If Not isNew Then
                ' 読み込むときに飛ばした空行を、シートからも行ごと削除する
                ' （詰めて書くだけだと、見出しより右の列に手で書いたメモがデータとずれるため）
                ' 下の行から消す（上の行から消すと、それより下の行番号がずれてしまう）
                For Each r As Integer In table.BlankSheetRows.OrderByDescending(Function(x) x)
                    ws.Row(r).Delete()
                Next

                ' 今回足した列（状態・最終更新日・キー列）は、シートにも列ごと挿入する
                ' （列幅などの書式もデータと一緒にずらし、見出しのすぐ右に手で書いたメモの列を上書きしないため）
                ' 位置は「足し終わった後の表」での位置なので、左（小さい位置）から順に挿入する。
                ' 左から挿入すれば、挿入する時点でそれより左の列はもう表と同じ並びになっている
                '   例: 「品番, 最終更新日」に状態（0）と分納回数（2）を足すと、表は「状態, 品番, 分納回数, 最終更新日」。
                '       シートの1列目に挿入 →「_, 品番, 最終更新日」、3列目に挿入 →「_, 品番, _, 最終更新日」
                For Each c As Integer In insertedColumns.OrderBy(Function(x) x)
                    ws.Column(c + 1).InsertColumnsBefore(1)
                Next
            End If

            ' 書き込む前の最終行（元の最終行より下に古い行が残らないよう後で消す）
            Dim oldLastRow As Integer = 0
            If Not isNew Then
                Dim lastUsedRow = ws.LastRowUsed()
                oldLastRow = If(lastUsedRow Is Nothing, 0, lastUsedRow.RowNumber())
            End If

            ' 先頭の 0 が消えたり日付に化けたりしないよう、すべて文字列で書く
            ' （セルの表示形式を「文字列」にしてから、値を String で入れる）
            ws.Range(1, 1, rows, cols).Style.NumberFormat.Format = "@"

            For c As Integer = 0 To cols - 1
                ws.Cell(1, c + 1).Value = table.Header(c)
            Next
            For r As Integer = 0 To table.Rows.Count - 1
                Dim row = table.Rows(r)
                For c As Integer = 0 To cols - 1
                    ws.Cell(r + 2, c + 1).Value = If(c < row.Count, row(c), "")   ' 表の r 行目はシートの r + 2 行目
                Next
            Next

            ' 書き込んだ範囲より下に残っている古い行を削除する
            ' （普通は行が減ることはないが、空行を詰めたときや、ユーザーが下の方に何か書いていたときのため）
            If oldLastRow > rows Then
                ws.Rows(rows + 1, oldLastRow).Delete()
            End If

            ' 行の背景色は状態の列で決める: 「新規」= 黄色 / 「完納」= グレー / それ以外 = 色なし
            ' （色の設定が空なら色なし。表の列の範囲だけに付け、見出しより右のメモの列には付けない）
            Dim toColor As Func(Of String, XLColor) =
                Function(html) If(String.IsNullOrWhiteSpace(html), XLColor.NoColor, XLColor.FromHtml(html))
            Dim newColor As XLColor = toColor(s.AddedRowColor)
            Dim completedColor As XLColor = toColor(s.UntouchedRowColor)
            For r As Integer = 0 To table.Rows.Count - 1
                Dim status As String = If(statusIdx < table.Rows(r).Count, table.Rows(r)(statusIdx), "")
                Dim color As XLColor
                If String.Equals(status, s.NewText, StringComparison.Ordinal) Then
                    color = newColor
                ElseIf String.Equals(status, s.CompletedText, StringComparison.Ordinal) Then
                    color = completedColor
                Else
                    color = XLColor.NoColor
                End If
                ws.Range(r + 2, 1, r + 2, cols).Style.Fill.BackgroundColor = color
            Next

            ' 新しく作ったファイルだけ、見やすい書式を付ける（既存ファイルはユーザーの書式を崩さないよう、触らない）
            If isNew Then
                ws.Row(1).Style.Font.Bold = True          ' 見出しを太字
                ws.SheetView.FreezeRows(1)                 ' 1行目（見出し）を固定して、スクロールしても見えるように
                ws.Columns(1, cols).AdjustToContents()     ' 列幅を内容に合わせる
            End If

            ' 一時ファイルに保存してから置き換える（途中で落ちても元ファイルが壊れない）
            ' 一時ファイルの拡張子を .xlsx にしておくのは、ClosedXML が保存先の拡張子でファイルの形式を決めるため
            ' （.tmp などの拡張子だと「対応していない拡張子」として保存できない）
            Dim tmp As String = path & ".tmp.xlsx"
            wb.SaveAs(tmp)
            File.Move(tmp, path, overwrite:=True)
        End Using
    End Sub

    ''' <summary>
    ''' 入荷予定の表のシート。PlanSheetName と同じ名前のシートがあればそれ、無ければ先頭のシート。
    ''' （Excel で「シートの挿入」をすると新しいシートは左側に入るので、先頭のシートとは限らない）
    ''' </summary>
    ''' <remarks>
    ''' 以前のバージョンで作ったファイルなど、PlanSheetName のシートが無いファイルもあるので、
    ''' 無いときはエラーにせず先頭のシートを使う。
    ''' </remarks>
    Private Function GetPlanSheet(wb As XLWorkbook, s As Settings) As IXLWorksheet
        Dim named As IXLWorksheet = Nothing
        If Not String.IsNullOrWhiteSpace(s.PlanSheetName) AndAlso wb.Worksheets.TryGetWorksheet(s.PlanSheetName, named) Then
            Return named
        End If
        Return wb.Worksheet(1)
    End Function

    ''' <summary>既存の入荷予定ファイルを、書き換えて保存するために開く。</summary>
    Private Function OpenWorkbook(path As String) As XLWorkbook
        ' Using で FileStream を閉じると保存できなくなるため、メモリに読み込んでから開く
        ' （ファイルを開いたままにもしないので、最後に元のファイルを置き換えられる）
        Dim ms As New MemoryStream(File.ReadAllBytes(path))
        Return New XLWorkbook(ms)
    End Function
End Module
