using System.Text;

namespace ArrivalPlanMerger;

/// <summary>
/// CSV の読み書き（ダブルクォート・改行入りセル対応）。
/// </summary>
/// <remarks>
/// <para>書くとき: 分割CSV（⑤）。区切りはカンマ、改行は CRLF。</para>
/// <para>読むとき: 以前の CSV 版の入荷予定ファイルを Excel に移行するとき。</para>
/// <para>カンマ・ダブルクォート・改行を含むセルは "…" で囲み、中の " は "" にする（Excel と同じ書き方）。</para>
/// </remarks>
internal static class CsvFile
{
    /// <summary>
    /// CSV ファイルを表として読む。1行目を見出しとする。
    /// </summary>
    /// <remarks>
    /// <para>ファイルの先頭に BOM があれば、その文字コードで読む（enc より優先）。</para>
    /// <para>見出しは前後の空白を除く。すべてのセルが空の行は読み飛ばす。
    /// 見出しより列が少ない行は、足りない分を空文字で埋める。</para>
    /// </remarks>
    /// <param name="path">CSV ファイルのパス</param>
    /// <param name="enc">文字コード（BOM が無いときに使う）</param>
    /// <returns>読み込んだ表。ファイルが空なら、見出しも行も無い表</returns>
    internal static Table Read(string path, Encoding enc)
    {
        var table = new Table();
        string text;
        // Excel で開いたままでも読めるように共有モードで開く
        using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var sr = new StreamReader(fs, enc, detectEncodingFromByteOrderMarks: true))
            text = sr.ReadToEnd();

        var records = Parse(text);
        if (records.Count == 0) return table;

        table.Header.AddRange(records[0].Select(h => h.Trim()));
        foreach (var rec in records.Skip(1))
        {
            if (rec.All(string.IsNullOrWhiteSpace)) continue;
            while (rec.Count < table.Header.Count) rec.Add("");
            table.Rows.Add(rec);
        }
        return table;
    }

    /// <summary>
    /// CSV の文字列を、レコード（行）ごとのセルのリストに分ける。
    /// </summary>
    /// <remarks>
    /// <para>1文字ずつ読み、"…" の中にいるか（inQuotes）で動きを変える。</para>
    /// <list type="bullet">
    ///   <item>"…" の中: "" は " 1文字、" だけなら囲みの終わり。カンマや改行もセルの文字として扱う</item>
    ///   <item>"…" の外: " で囲みの始まり、カンマでセルの区切り、LF で行の区切り。CR は読み捨てる（CRLF でも LF でも読める）</item>
    /// </list>
    /// <para>例: <c>A,"B,C","D""E"</c> → [A] [B,C] [D"E]</para>
    /// <para>最後の行に改行が無くても、その行も読む。</para>
    /// </remarks>
    /// <param name="text">CSV ファイルの中身</param>
    /// <returns>行ごとのセルのリスト（行によって列数が違うことがある）</returns>
    private static List<List<string>> Parse(string text)
    {
        var result = new List<List<string>>();
        var row = new List<string>();        // 読んでいる途中の行
        var field = new StringBuilder();     // 読んでいる途中のセル
        bool inQuotes = false;               // "…" の中にいるか

        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    // "" は " 1文字。" が1つだけなら囲みの終わり
                    if (i + 1 < text.Length && text[i + 1] == '"') { field.Append('"'); i++; }
                    else inQuotes = false;
                }
                else field.Append(ch);   // カンマ・改行も含めてセルの文字
            }
            else
            {
                switch (ch)
                {
                    case '"': inQuotes = true; break;
                    case ',': row.Add(field.ToString()); field.Clear(); break;   // セルの区切り
                    case '\r': break;                                            // CRLF の CR は読み捨てる
                    case '\n':                                                   // 行の区切り
                        row.Add(field.ToString()); field.Clear();
                        result.Add(row); row = new List<string>();
                        break;
                    default: field.Append(ch); break;
                }
            }
        }
        // 最後の行（ファイルの最後に改行が無いとき）
        if (field.Length > 0 || row.Count > 0)
        {
            row.Add(field.ToString());
            result.Add(row);
        }
        return result;
    }

    /// <summary>
    /// 表を CSV ファイルに書く（1行目に見出し、改行は CRLF）。
    /// </summary>
    /// <remarks>
    /// 文字コードは enc のまま（Shift_JIS なら BOM なし。UTF-8 の BOM の有無は enc で決まる）。
    /// 同じ名前のファイルがあれば上書きする。
    /// </remarks>
    /// <param name="path">書き込む CSV ファイルのパス</param>
    /// <param name="table">書き込む表</param>
    /// <param name="enc">文字コード</param>
    internal static void Write(string path, Table table, Encoding enc)
    {
        // 一時ファイルに書いてから置き換える（途中で落ちても元ファイルが壊れない）
        string tmp = path + ".tmp";
        using (var sw = new StreamWriter(tmp, false, enc) { NewLine = "\r\n" })
        {
            sw.WriteLine(string.Join(",", table.Header.Select(Escape)));
            foreach (var row in table.Rows)
                sw.WriteLine(string.Join(",", row.Select(Escape)));
        }
        File.Move(tmp, path, overwrite: true);
    }

    /// <summary>
    /// CSV のセルとして書けるようにする。
    /// カンマ・ダブルクォート・改行を含むときだけ "…" で囲み、中の " を "" にする。それ以外はそのまま。
    /// </summary>
    /// <remarks>例: <c>B,C</c> → <c>"B,C"</c>、<c>D"E</c> → <c>"D""E"</c>、<c>ABC</c> → <c>ABC</c></remarks>
    private static string Escape(string v)
    {
        if (v.IndexOfAny(new[] { ',', '"', '\r', '\n' }) < 0) return v;
        return "\"" + v.Replace("\"", "\"\"") + "\"";
    }
}
