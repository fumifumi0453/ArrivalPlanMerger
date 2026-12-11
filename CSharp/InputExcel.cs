using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace ArrivalPlanMerger;

/// <summary>
/// 受信 Excel の読み込み（①）と、行の抽出（③）・列の選択（②）。
/// </summary>
/// <remarks>
/// どのメソッドも元の表は変更せず、新しい <see cref="Table"/> を返す（行の中身の List は共有することがある）。
/// </remarks>
internal static class InputExcel
{
    /// <summary>
    /// 受信 Excel の1つのシートを表として読む。
    /// </summary>
    /// <remarks>
    /// <para>読む範囲は、A 列・見出し行から、シートの中で値が入っている範囲（RangeUsed）の最後の列・最後の行まで。</para>
    /// <para>セルの値は、Excel の画面に見えている表示形式のままの文字列で読む（<see cref="CellText"/>）
    /// （例: 日付は「2026/12/04」、先頭に 0 がある品番は「00123」のまま。数値として読むと、日付がシリアル値になったり 0 が消えたりする）。</para>
    /// <para>見出しは前後の空白を除く（列名で探すときに、空白の違いで見つからなくならないように）。データの値はそのまま。</para>
    /// <para>すべてのセルが空（空白だけを含む）の行は読み飛ばす。</para>
    /// </remarks>
    /// <param name="path">受信 Excel のパス</param>
    /// <param name="sheetName">読むシートの名前。空なら先頭のシート</param>
    /// <param name="headerRow">見出しの行番号（1始まり）。この行より上は読まず、この行の次の行からをデータとする</param>
    /// <returns>読み込んだ表。シートが空なら、見出しも行も無い表</returns>
    internal static Table Read(string path, string sheetName, int headerRow)
    {
        // Excelで開いたままでも読めるように共有モードで開く
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var wb = new XLWorkbook(fs);
        // シート名を指定したのに無いときは、ClosedXML が例外を出す（そのファイルはエラーになる）
        var ws = string.IsNullOrWhiteSpace(sheetName) ? wb.Worksheet(1) : wb.Worksheet(sheetName);

        var table = new Table();
        var used = ws.RangeUsed();
        if (used == null) return table;   // シートが空

        int lastCol = used.LastColumn().ColumnNumber();
        int lastRow = used.LastRow().RowNumber();

        // 見出し（headerRow 行目）。A 列から最後の列まで。空のセルは空文字の列名になる
        for (int c = 1; c <= lastCol; c++)
            table.Header.Add(CellText(ws.Cell(headerRow, c)).Trim());

        // データ（見出しの次の行から最後の行まで）。どの行も見出しと同じ列数になる
        for (int r = headerRow + 1; r <= lastRow; r++)
        {
            var row = new List<string>(lastCol);
            for (int c = 1; c <= lastCol; c++)
                row.Add(CellText(ws.Cell(r, c))); // 画面に見えている表示形式のまま取得
            if (row.All(string.IsNullOrWhiteSpace)) continue; // 空行は無視
            table.Rows.Add(row);
        }
        return table;
    }

    /// <summary>
    /// セルの値を、日本語版 Excel の画面に見えている文字列にする。
    /// </summary>
    /// <remarks>
    /// <para>基本は ClosedXML の GetFormattedString（セルの表示形式どおりの文字列）。</para>
    /// <para>ただし日付・時刻の表示形式のうち、ClosedXML では日本語版 Excel と同じに表示できないもの
    /// （14番「2026/12/4」が「12/4/2026」になる、31番「2026年12月4日」がシリアル値になる、和暦・曜日の aaa が形式の文字列のまま出る など）は、
    /// <see cref="ExcelDateText"/> で日本語版 Excel の見え方にする。</para>
    /// <para>入荷予定ファイルを読むとき（<see cref="PlanFile.Read"/>）も、手で入力した日付のためにこれを使う。</para>
    /// <para>数値のセルで、整数の最後に小数点だけが付いた文字列（「1.」）になったときは、小数点を外す（<see cref="TrimTrailingDecimalPoint"/>）。</para>
    /// </remarks>
    /// <param name="cell">セル</param>
    /// <returns>画面に見えている文字列</returns>
    internal static string CellText(IXLCell cell)
    {
        if (cell.DataType is XLDataType.DateTime or XLDataType.Number or XLDataType.TimeSpan)
        {
            string? text = ExcelDateText.Format(cell);
            if (text != null) return text;
        }
        string formatted = cell.GetFormattedString();
        // 文字列のセルに入力した「1.」は、入力したとおりに残す（外すのは、表示形式で付いた小数点だけ）
        return cell.DataType == XLDataType.Number ? TrimTrailingDecimalPoint(formatted) : formatted;
    }

    /// <summary>
    /// 数字の後ろの、最後の小数点を外す（例: "1." → "1"、"1,234." → "1,234"）。
    /// </summary>
    /// <remarks>
    /// <para>表示形式が「0.##」「#,##0.###」のように小数部が省略できる形式だと、整数は Excel でも ClosedXML でも「1.」と表示される。
    /// そのまま分割CSV・入荷予定ファイルに入れると、手で入力した「1」や KeyBlankValues の「1」と別の値になり、同じ行として照合できない。</para>
    /// <para>小数点の後ろに空白だけがあるとき（「#,##0._)」などで付く右側の余白）も外す。空白は残す。</para>
    /// <para>"1.5"、"1.0"、"(1.)" などは変えない。</para>
    /// </remarks>
    internal static string TrimTrailingDecimalPoint(string text) => TrailingDecimalPoint.Replace(text, "");

    // 数字のすぐ後ろにあって、その後ろに空白しかない小数点
    private static readonly Regex TrailingDecimalPoint = new(@"(?<=[0-9])\.(?=\s*$)", RegexOptions.CultureInvariant);

    /// <summary>
    /// 列の値を別の列に写す（手配情報をマージ --tehai の TehaiColumnMap。例: 手配個数 → 納品個数）。
    /// </summary>
    /// <remarks>
    /// <para>写し先の列があればその列の値を上書きし、無ければ最後に列を足す。写し元の列はそのまま残す。</para>
    /// <para>どの写し先にも、写す前の値を写す（<c>{ "A": "B", "B": "A" }</c> なら A と B の値が入れ替わる）。</para>
    /// <para>行の列数が足りない（写し元のセルが無い）ときは、空文字を写す。</para>
    /// </remarks>
    /// <param name="src">元の表</param>
    /// <param name="map">写し元の列名 → 写し先の列名</param>
    /// <returns>値を写した新しい表。写すものが無ければ元の表をそのまま返す</returns>
    /// <exception cref="InvalidOperationException">写し元の列が表に無いとき</exception>
    internal static Table CopyColumns(Table src, IReadOnlyDictionary<string, string> map)
    {
        if (map.Count == 0) return src;
        var missing = map.Keys.Where(c => src.IndexOf(c) < 0).ToList();
        if (missing.Count > 0)
            throw new InvalidOperationException($"Excelに列がありません: {string.Join(", ", missing)}（TehaiColumnMap の写し元の列）");

        var dst = new Table();
        dst.Header.AddRange(src.Header);
        // （写し元の位置, 写し先の位置）。写し先の列が無ければ最後に足す
        var pairs = new List<(int From, int To)>();
        foreach (var (from, to) in map)
        {
            int toIdx = dst.IndexOf(to);
            if (toIdx < 0)
            {
                dst.Header.Add(to);
                toIdx = dst.Header.Count - 1;
            }
            pairs.Add((src.IndexOf(from), toIdx));
        }

        foreach (var row in src.Rows)
        {
            var r = new List<string>(row);
            while (r.Count < dst.Header.Count) r.Add("");
            foreach (var (from, to) in pairs)
                r[to] = from < row.Count ? row[from] : "";   // 写す前の行（row）から写す
            dst.Rows.Add(r);
        }
        return dst;
    }

    /// <summary>
    /// ③ 抽出条件（RowFilters）をすべて満たす行だけを残す。
    /// </summary>
    /// <remarks>
    /// <para>条件は AND（全部満たす行だけ残す）。OR にしたいときは、1つの条件で In（値のどれかに一致）を使う。</para>
    /// <para>条件が1つも無ければ、元の表をそのまま返す（コピーしない）。</para>
    /// <para>行の列数が足りない（その列のセルが無い）ときは、空文字として判定する。</para>
    /// </remarks>
    /// <param name="src">元の表（全列）</param>
    /// <param name="filters">抽出条件</param>
    /// <returns>条件を満たす行だけの表（列は元と同じ）</returns>
    /// <exception cref="InvalidOperationException">条件の列が表に無いとき</exception>
    internal static Table FilterRows(Table src, List<RowFilter> filters)
    {
        if (filters.Count == 0) return src;

        // 条件ごとに、判定に使う列の位置を先に調べておく（行ごとに列名で探さないため）
        var idx = filters.Select(f =>
        {
            int i = src.IndexOf(f.Column);
            if (i < 0) throw new InvalidOperationException($"抽出条件の列「{f.Column}」がExcelに見つかりません。");
            return i;
        }).ToArray();

        var dst = new Table();
        dst.Header.AddRange(src.Header);
        foreach (var row in src.Rows)
        {
            // 1つでも満たさない条件があれば、そこで判定をやめる
            bool ok = true;
            for (int k = 0; k < filters.Count && ok; k++)
                ok = filters[k].IsMatch(idx[k] < row.Count ? row[idx[k]] : "");
            if (ok) dst.Rows.Add(row);
        }
        return dst;
    }

    /// <summary>
    /// ② 指定した列だけを、指定した順番に並べた表を作る。
    /// </summary>
    /// <remarks>
    /// 例: columns が ["品番", "数量"] なら、元の表の列の順番に関係なく「品番, 数量」の2列の表になる。
    /// 行の列数が足りない（その列のセルが無い）ときは、空文字にする。
    /// </remarks>
    /// <param name="src">元の表</param>
    /// <param name="columns">残す列の名前（この順番に並べる）</param>
    /// <returns>指定した列だけの新しい表</returns>
    /// <exception cref="InvalidOperationException">指定した列が表に無いとき</exception>
    internal static Table SelectColumns(Table src, List<string> columns)
    {
        // 残す列の、元の表での位置
        var indexes = new List<int>();
        foreach (var col in columns)
        {
            int idx = src.IndexOf(col);
            if (idx < 0) throw new InvalidOperationException($"Excelに列「{col}」が見つかりません。");
            indexes.Add(idx);
        }

        var dst = new Table();
        dst.Header.AddRange(columns);
        foreach (var row in src.Rows)
            dst.Rows.Add(indexes.Select(i => i < row.Count ? row[i] : "").ToList());
        return dst;
    }
}
