using ClosedXML.Excel;

namespace ArrivalPlanMerger;

/// <summary>入荷予定ファイル（Excel）の読み書き</summary>
internal static class PlanFile
{
    internal static Table Read(string path, Settings s)
    {
        var table = new Table();
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var wb = new XLWorkbook(fs);
        var ws = GetPlanSheet(wb, s);

        var lastCell = ws.LastCellUsed();
        if (lastCell == null) return table;
        int lastCol = ws.Row(1).LastCellUsed()?.Address.ColumnNumber ?? 0;
        int lastRow = lastCell.Address.RowNumber;

        // 1行目が空なのにデータがあるときは止める
        // （そのまま進むと、全行を空行とみなして削除してしまう）
        if (lastCol == 0)
            throw new InvalidOperationException(
                $"入荷予定ファイルのシート「{ws.Name}」の1行目（見出し行）が空です。1行目に見出しを入れてください: {path}");

        for (int c = 1; c <= lastCol; c++)
            table.Header.Add(ws.Cell(1, c).GetFormattedString().Trim());

        for (int r = 2; r <= lastRow; r++)
        {
            var row = new List<string>(lastCol);
            for (int c = 1; c <= lastCol; c++)
                row.Add(ws.Cell(r, c).GetFormattedString());
            if (row.All(string.IsNullOrWhiteSpace)) { table.BlankSheetRows.Add(r); continue; }
            table.Rows.Add(row);
        }
        return table;
    }

    /// <param name="statusInserted">状態の列を今回先頭に追加したか（既存ファイルなら列ごと挿入して書式もずらす）</param>
    /// <param name="insertedLastUpdatedIdx">最終更新日の列を今回追加したときはその位置（0始まり）、追加していなければ -1</param>
    internal static void Write(string path, Table table, Settings s, int statusIdx, bool statusInserted,
                                      int insertedLastUpdatedIdx)
    {
        string sheetName = s.PlanSheetName;
        // 既存ファイルがあれば開いて値だけ書き換える（列幅や色などの書式は残る）
        bool isNew = !File.Exists(path);
        using var wb = isNew ? new XLWorkbook() : OpenWorkbook(path);
        var ws = isNew ? wb.Worksheets.Add(sheetName) : GetPlanSheet(wb, s);

        int cols = table.Header.Count;
        int rows = table.Rows.Count + 1;

        if (!isNew)
        {
            // 読み込むときに飛ばした空行を、シートからも行ごと削除する
            // （詰めて書くだけだと、見出しより右の列に手で書いたメモがデータとずれるため）
            foreach (int r in table.BlankSheetRows.OrderByDescending(r => r))
                ws.Row(r).Delete();

            // 状態の列を今回追加したときは、シートにも列ごと挿入する（列幅などの書式もデータと一緒にずらす）
            if (statusInserted && statusIdx == 0)
                ws.Column(1).InsertColumnsBefore(1);

            // 最終更新日の列を今回追加したときも、列ごと挿入する（見出しのすぐ右に手で書いたメモの列を上書きしないため）
            if (insertedLastUpdatedIdx >= 0)
                ws.Column(insertedLastUpdatedIdx + 1).InsertColumnsBefore(1);
        }

        // 書き込む前の最終行（元の最終行より下に古い行が残らないよう後で消す）
        int oldLastRow = isNew ? 0 : (ws.LastRowUsed()?.RowNumber() ?? 0);

        // 先頭の 0 が消えたり日付に化けたりしないよう、すべて文字列で書く
        ws.Range(1, 1, rows, cols).Style.NumberFormat.Format = "@";

        for (int c = 0; c < cols; c++)
            ws.Cell(1, c + 1).Value = table.Header[c];
        for (int r = 0; r < table.Rows.Count; r++)
        {
            var row = table.Rows[r];
            for (int c = 0; c < cols; c++)
                ws.Cell(r + 2, c + 1).Value = c < row.Count ? row[c] : "";
        }

        // 書き込んだ範囲より下に残っている古い行を削除する
        if (oldLastRow > rows)
            ws.Rows(rows + 1, oldLastRow).Delete();

        // 行の背景色は状態の列で決める: 「新規」= 黄色 / 「完納」= グレー / それ以外 = 色なし
        XLColor ToColor(string html) =>
            string.IsNullOrWhiteSpace(html) ? XLColor.NoColor : XLColor.FromHtml(html);
        var newColor = ToColor(s.AddedRowColor);
        var completedColor = ToColor(s.UntouchedRowColor);
        for (int r = 0; r < table.Rows.Count; r++)
        {
            string status = statusIdx < table.Rows[r].Count ? table.Rows[r][statusIdx] : "";
            ws.Range(r + 2, 1, r + 2, cols).Style.Fill.BackgroundColor =
                status == s.NewText ? newColor
                : status == s.CompletedText ? completedColor
                : XLColor.NoColor;
        }

        if (isNew)
        {
            ws.Row(1).Style.Font.Bold = true;
            ws.SheetView.FreezeRows(1);
            ws.Columns(1, cols).AdjustToContents();
        }

        // 一時ファイルに保存してから置き換える（途中で落ちても元ファイルが壊れない）
        string tmp = path + ".tmp.xlsx";
        wb.SaveAs(tmp);
        File.Move(tmp, path, overwrite: true);
    }

    /// <summary>
    /// 入荷予定の表のシート。PlanSheetName と同じ名前のシートがあればそれ、無ければ先頭のシート。
    /// （Excel で「シートの挿入」をすると新しいシートは左側に入るので、先頭のシートとは限らない）
    /// </summary>
    private static IXLWorksheet GetPlanSheet(XLWorkbook wb, Settings s) =>
        !string.IsNullOrWhiteSpace(s.PlanSheetName) && wb.Worksheets.TryGetWorksheet(s.PlanSheetName, out var named)
            ? named
            : wb.Worksheet(1);

    private static XLWorkbook OpenWorkbook(string path)
    {
        // using で FileStream を閉じると保存できなくなるため、メモリに読み込んでから開く
        var ms = new MemoryStream(File.ReadAllBytes(path));
        return new XLWorkbook(ms);
    }
}
