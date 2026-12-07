using ClosedXML.Excel;

namespace ArrivalPlanMerger;

/// <summary>
/// 入荷予定ファイル（Excel）の読み書き。
/// </summary>
/// <remarks>
/// <para>表は1行目が見出し、2行目からがデータ（A 列から始まる）という決まり。</para>
/// <para>既存のファイルに書くときは、ファイルを開いて値だけを書き換える。
/// 列幅・フォントなど、ユーザーが Excel で付けた書式や、表のシート以外のシートはそのまま残る。
/// ただし行の背景色は、毎回「状態」の列から付け直す。</para>
/// </remarks>
internal static class PlanFile
{
    /// <summary>
    /// 入荷予定ファイルの表のシートを読む。
    /// </summary>
    /// <remarks>
    /// <para>列の数は、1行目（見出し行）の最後の値の入ったセルまで。見出しより右にある列（手で書いたメモなど）は読まない。</para>
    /// <para>行の数は、シートの中で最後に値が入っているセルの行まで。</para>
    /// <para>すべてのセルが空の行は表に入れず、その行番号を <see cref="Table.BlankSheetRows"/> に記録する
    /// （書き込むときに、シートからも行ごと削除するため）。</para>
    /// </remarks>
    /// <param name="path">入荷予定ファイルのパス</param>
    /// <param name="s">設定（表のシートの名前 PlanSheetName を使う）</param>
    /// <returns>読み込んだ表。シートが空なら、見出しも行も無い表</returns>
    /// <exception cref="InvalidOperationException">データがあるのに1行目（見出し行）が空のとき</exception>
    internal static Table Read(string path, Settings s)
    {
        var table = new Table();
        // Excel で開いたままでも読めるように共有モードで開く
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var wb = new XLWorkbook(fs);
        var ws = GetPlanSheet(wb, s);

        var lastCell = ws.LastCellUsed();
        if (lastCell == null) return table;   // シートが空
        int lastCol = ws.Row(1).LastCellUsed()?.Address.ColumnNumber ?? 0;   // 見出し行の最後の列
        int lastRow = lastCell.Address.RowNumber;

        // 1行目が空なのにデータがあるときは止める
        // （そのまま進むと、全行を空行とみなして削除してしまう）
        if (lastCol == 0)
            throw new InvalidOperationException(
                $"入荷予定ファイルのシート「{ws.Name}」の1行目（見出し行）が空です。1行目に見出しを入れてください: {path}");

        // 見出しは前後の空白を除く（列名で探すときに、空白の違いで見つからなくならないように）
        for (int c = 1; c <= lastCol; c++)
            table.Header.Add(InputExcel.CellText(ws.Cell(1, c)).Trim());

        // データ。値は画面に見えている表示形式のままの文字列で読む（手で入力した日付なども、日本語版 Excel の見え方にする）
        for (int r = 2; r <= lastRow; r++)
        {
            var row = new List<string>(lastCol);
            for (int c = 1; c <= lastCol; c++)
                row.Add(InputExcel.CellText(ws.Cell(r, c)));
            if (row.All(string.IsNullOrWhiteSpace)) { table.BlankSheetRows.Add(r); continue; }
            table.Rows.Add(row);
        }
        return table;
    }

    /// <summary>
    /// 表を入荷予定ファイルに書き込む。ファイルが無ければ新しく作る。
    /// </summary>
    /// <remarks>
    /// <para>処理の流れ（既存ファイルのとき）</para>
    /// <list type="number">
    ///   <item>読み込むときに飛ばした空行を、シートから行ごと削除する</item>
    ///   <item>状態の列・最終更新日の列・キー列（KeyBlankValues の列）を今回足したときは、シートにも列を挿入する</item>
    ///   <item>見出しとデータを、すべて文字列として書き込む</item>
    ///   <item>前より行が減ったら、残った古い行を削除する</item>
    ///   <item>状態の列の値で、行の背景色を付け直す</item>
    ///   <item>一時ファイルに保存してから、元のファイルと置き換える</item>
    /// </list>
    /// <para>新しく作るときは、PlanSheetName のシートを作り、見出しを太字にして1行目を固定し、列幅を内容に合わせる。</para>
    /// <para>行を削除・挿入するときは「行ごと」「列ごと」動かすので、見出しより右に手で書いたメモも一緒に動き、データとずれない。</para>
    /// </remarks>
    /// <param name="path">入荷予定ファイルのパス</param>
    /// <param name="table">書き込む表（<see cref="Read"/> で読んだ表をマージしたもの）</param>
    /// <param name="s">設定（シート名、状態の文字、色）</param>
    /// <param name="statusIdx">状態の列の位置（0始まり）。行の色を決めるのに使う</param>
    /// <param name="insertedColumns">
    /// 今回 table に足した列の、table での位置（0始まり。状態・最終更新日・キー列）。
    /// 既存ファイルなら、シートのこの位置に列ごと挿入して、列幅などの書式や見出しの右のメモもずらす。足していなければ空
    /// </param>
    internal static void Write(string path, Table table, Settings s, int statusIdx,
                                      IReadOnlyCollection<int> insertedColumns)
    {
        string sheetName = s.PlanSheetName;
        // 既存ファイルがあれば開いて値だけ書き換える（列幅や色などの書式は残る）
        bool isNew = !File.Exists(path);
        using var wb = isNew ? new XLWorkbook() : OpenWorkbook(path);
        var ws = isNew ? wb.Worksheets.Add(sheetName) : GetPlanSheet(wb, s);

        int cols = table.Header.Count;
        int rows = table.Rows.Count + 1;   // 見出しの1行を含めたシートの行数

        if (!isNew)
        {
            // 読み込むときに飛ばした空行を、シートからも行ごと削除する
            // （詰めて書くだけだと、見出しより右の列に手で書いたメモがデータとずれるため）
            // 下の行から消す（上の行から消すと、それより下の行番号がずれてしまう）
            foreach (int r in table.BlankSheetRows.OrderByDescending(r => r))
                ws.Row(r).Delete();

            // 今回足した列（状態・最終更新日・キー列）は、シートにも列ごと挿入する
            // （列幅などの書式もデータと一緒にずらし、見出しのすぐ右に手で書いたメモの列を上書きしないため）
            // 位置は「足し終わった後の表」での位置なので、左（小さい位置）から順に挿入する。
            // 左から挿入すれば、挿入する時点でそれより左の列はもう表と同じ並びになっている
            //   例: 「品番, 最終更新日」に状態（0）と分納回数（2）を足すと、表は「状態, 品番, 分納回数, 最終更新日」。
            //       シートの1列目に挿入 →「_, 品番, 最終更新日」、3列目に挿入 →「_, 品番, _, 最終更新日」
            foreach (int c in insertedColumns.OrderBy(c => c))
                ws.Column(c + 1).InsertColumnsBefore(1);
        }

        // 書き込む前の最終行（元の最終行より下に古い行が残らないよう後で消す）
        int oldLastRow = isNew ? 0 : (ws.LastRowUsed()?.RowNumber() ?? 0);

        // 先頭の 0 が消えたり日付に化けたりしないよう、すべて文字列で書く
        // （セルの表示形式を「文字列」にしてから、値を string で入れる）
        ws.Range(1, 1, rows, cols).Style.NumberFormat.Format = "@";

        for (int c = 0; c < cols; c++)
            ws.Cell(1, c + 1).Value = table.Header[c];
        for (int r = 0; r < table.Rows.Count; r++)
        {
            var row = table.Rows[r];
            for (int c = 0; c < cols; c++)
                ws.Cell(r + 2, c + 1).Value = c < row.Count ? row[c] : "";   // 表の r 行目はシートの r + 2 行目
        }

        // 書き込んだ範囲より下に残っている古い行を削除する
        // （普通は行が減ることはないが、空行を詰めたときや、ユーザーが下の方に何か書いていたときのため）
        if (oldLastRow > rows)
            ws.Rows(rows + 1, oldLastRow).Delete();

        // 行の背景色は状態の列で決める: 「新規」= 黄色 / 「完納」= グレー / それ以外 = 色なし
        // （色の設定が空なら色なし。表の列の範囲だけに付け、見出しより右のメモの列には付けない）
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

        // 新しく作ったファイルだけ、見やすい書式を付ける（既存ファイルはユーザーの書式を崩さないよう、触らない）
        if (isNew)
        {
            ws.Row(1).Style.Font.Bold = true;          // 見出しを太字
            ws.SheetView.FreezeRows(1);                 // 1行目（見出し）を固定して、スクロールしても見えるように
            ws.Columns(1, cols).AdjustToContents();     // 列幅を内容に合わせる
        }

        // 一時ファイルに保存してから置き換える（途中で落ちても元ファイルが壊れない）
        // 一時ファイルの拡張子を .xlsx にしておくのは、ClosedXML が保存先の拡張子でファイルの形式を決めるため
        // （.tmp などの拡張子だと「対応していない拡張子」として保存できない）
        string tmp = path + ".tmp.xlsx";
        wb.SaveAs(tmp);
        File.Move(tmp, path, overwrite: true);
    }

    /// <summary>
    /// 入荷予定の表のシート。PlanSheetName と同じ名前のシートがあればそれ、無ければ先頭のシート。
    /// （Excel で「シートの挿入」をすると新しいシートは左側に入るので、先頭のシートとは限らない）
    /// </summary>
    /// <remarks>
    /// 以前のバージョンで作ったファイルなど、PlanSheetName のシートが無いファイルもあるので、
    /// 無いときはエラーにせず先頭のシートを使う。
    /// </remarks>
    private static IXLWorksheet GetPlanSheet(XLWorkbook wb, Settings s) =>
        !string.IsNullOrWhiteSpace(s.PlanSheetName) && wb.Worksheets.TryGetWorksheet(s.PlanSheetName, out var named)
            ? named
            : wb.Worksheet(1);

    /// <summary>既存の入荷予定ファイルを、書き換えて保存するために開く。</summary>
    private static XLWorkbook OpenWorkbook(string path)
    {
        // using で FileStream を閉じると保存できなくなるため、メモリに読み込んでから開く
        // （ファイルを開いたままにもしないので、最後に元のファイルを置き換えられる）
        var ms = new MemoryStream(File.ReadAllBytes(path));
        return new XLWorkbook(ms);
    }
}
