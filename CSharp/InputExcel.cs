using System.Globalization;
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
    /// <para>ただし Excel の「組み込みの表示形式」のうち、言語によって見え方が変わる日付・時刻の形式は、
    /// ClosedXML だと英語版の見え方になったり（14番「2026/12/4」→「12/4/2026」）、
    /// 形式を知らずにシリアル値になったりする（31番「2026年12月4日」→「46360」）。
    /// そこで、これらは日本語版 Excel の見え方に直す（Excel 本体で読む PowerShell 版と同じ結果になる）。</para>
    /// <para>入荷予定ファイルを読むとき（<see cref="PlanFile.Read"/>）も、手で入力した日付のためにこれを使う。</para>
    /// </remarks>
    /// <param name="cell">セル</param>
    /// <returns>画面に見えている文字列</returns>
    internal static string CellText(IXLCell cell)
    {
        if (cell.DataType is XLDataType.DateTime or XLDataType.Number)
        {
            int id = cell.Style.NumberFormat.NumberFormatId;
            DateTime? date = cell.DataType == XLDataType.DateTime ? cell.GetDateTime()
                : IsOADate(cell.GetDouble()) ? DateTime.FromOADate(cell.GetDouble()) : null;
            if (date != null)
            {
                string? text = JapaneseBuiltInFormat(id, RoundToSecond(date.Value));
                if (text != null) return text;
            }
        }
        return cell.GetFormattedString();
    }

    /// <summary>
    /// 日本語版 Excel の、組み込みの日付・時刻の表示形式（番号）で日時を文字列にする。
    /// 日付・時刻の形式でない番号なら null（そのときは ClosedXML の表示に任せる）。
    /// </summary>
    /// <remarks>
    /// 番号と形式の対応は、日本語版 Excel の組み込みの表示形式（Office Open XML の仕様の ja-JP の表）に合わせている。
    /// 例: 2026/12/4 は 14番「2026/12/4」、27番「R8.12.4」、28番「令和8年12月4日」、31番「2026年12月4日」、35番「12月4日」
    /// </remarks>
    private static string? JapaneseBuiltInFormat(int id, DateTime d)
    {
        var inv = CultureInfo.InvariantCulture;
        return id switch
        {
            14 => d.ToString("yyyy/M/d", inv),                                  // yyyy/m/d（「短い日付形式」）
            22 => d.ToString("yyyy/M/d H:mm", inv),                             // yyyy/m/d h:mm
            27 or 36 or 50 or 57 => $"{Era(d).Letter}{EraYear(d)}.{d.Month}.{d.Day}",          // ge.m.d（和暦）
            28 or 29 or 51 or 54 or 58 => $"{Era(d).Name}{EraYear(d)}年{d.Month}月{d.Day}日",  // ggge"年"m"月"d"日"
            30 => d.ToString("M/d/yy", inv),                                    // m/d/yy
            31 => $"{d.Year}年{d.Month}月{d.Day}日",                            // yyyy"年"m"月"d"日"
            32 => $"{d.Hour}時{d.Minute:00}分",                                 // h"時"mm"分"
            33 => $"{d.Hour}時{d.Minute:00}分{d.Second:00}秒",                  // h"時"mm"分"ss"秒"
            34 or 52 or 55 => $"{d.Year}年{d.Month}月",                         // yyyy"年"m"月"
            35 or 53 or 56 => $"{d.Month}月{d.Day}日",                          // m"月"d"日"
            _ => null,
        };
    }

    /// <summary>和暦の元号（開始日の新しい順）。Excel の日付は 1900年からなので明治まであればよい</summary>
    private static readonly (DateTime Start, char Letter, string Name)[] Eras =
    {
        (new DateTime(2019, 5, 1), 'R', "令和"),
        (new DateTime(1989, 1, 8), 'H', "平成"),
        (new DateTime(1926, 12, 25), 'S', "昭和"),
        (new DateTime(1912, 7, 30), 'T', "大正"),
        (new DateTime(1868, 1, 1), 'M', "明治"),
    };

    /// <summary>日付の元号</summary>
    private static (DateTime Start, char Letter, string Name) Era(DateTime d) =>
        Eras.FirstOrDefault(e => d >= e.Start, Eras[^1]);

    /// <summary>和暦の年（元年は 1）</summary>
    private static int EraYear(DateTime d) => d.Year - Era(d).Start.Year + 1;

    /// <summary>Excel のシリアル値として日付にできる範囲か（DateTime.FromOADate が例外にならない範囲）</summary>
    private static bool IsOADate(double value) => value > -657435.0 && value < 2958466.0;

    /// <summary>
    /// 秒の単位に丸める。シリアル値は小数なので、9:30:15 が 9:30:14.999… になって表示がずれないようにする
    /// </summary>
    private static DateTime RoundToSecond(DateTime d) =>
        new((d.Ticks + TimeSpan.TicksPerSecond / 2) / TimeSpan.TicksPerSecond * TimeSpan.TicksPerSecond, d.Kind);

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
