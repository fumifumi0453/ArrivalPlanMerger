using System.Text;
using static ArrivalPlanMerger.Logger;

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
    /// <para>enc で読めないバイトがあればエラーにする（文字化けしたまま入荷予定ファイルに引き継がないため）。</para>
    /// <para>見出しは前後の空白を除く。すべてのセルが空の行は読み飛ばす。
    /// 見出しより列が少ない行は、足りない分を空文字で埋める。</para>
    /// </remarks>
    /// <param name="path">CSV ファイルのパス</param>
    /// <param name="enc">文字コード（BOM が無いときに使う）</param>
    /// <returns>読み込んだ表。ファイルが空なら、見出しも行も無い表</returns>
    /// <exception cref="InvalidOperationException">文字コードが合わないとき、CSV の形式が正しくないとき</exception>
    internal static Table Read(string path, Encoding enc)
    {
        var table = new Table();
        string text;
        // 読めないバイトを「?」などに置き換えず、例外にする文字コード
        var strict = (Encoding)enc.Clone();
        strict.DecoderFallback = DecoderFallback.ExceptionFallback;
        try
        {
            // Excel で開いたままでも読めるように共有モードで開く
            using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var sr = new StreamReader(fs, strict, detectEncodingFromByteOrderMarks: true);
            text = sr.ReadToEnd();
        }
        catch (DecoderFallbackException)
        {
            throw new InvalidOperationException(
                $"{path} を文字コード {enc.WebName} として読めません。CsvEncoding の設定とファイルの文字コードを確認してください。");
        }

        var records = Parse(text, path);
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
    ///   <item>"…" の外: セルの先頭の " で囲みの始まり、カンマでセルの区切り、LF で行の区切り。CR は読み捨てる（CRLF でも LF でも読める）</item>
    ///   <item>セルの途中の " （例: <c>3"ボルト</c>）は、囲みではなくそのままの文字として扱う
    ///         （囲みの始まりとみなすと、次の " までの改行やカンマを全部1つのセルに入れてしまい、以降の行がずれる）</item>
    /// </list>
    /// <para>例: <c>A,"B,C","D""E",F"G</c> → [A] [B,C] [D"E] [F"G]</para>
    /// <para>最後の行に改行が無くても、その行も読む。</para>
    /// <para>形式が壊れているとき（" が閉じていない、<c>"abc"x</c> のように囲みの後ろに文字がある）はエラーにする。
    /// そのまま読むと、行や列がずれた内容を入荷予定ファイルに引き継いでしまうため。</para>
    /// </remarks>
    /// <param name="text">CSV ファイルの中身</param>
    /// <param name="path">CSV ファイルのパス（エラーのメッセージ用）</param>
    /// <returns>行ごとのセルのリスト（行によって列数が違うことがある）</returns>
    /// <exception cref="InvalidOperationException">CSV の形式が正しくないとき</exception>
    private static List<List<string>> Parse(string text, string path)
    {
        var result = new List<List<string>>();
        var row = new List<string>();        // 読んでいる途中の行
        var field = new StringBuilder();     // 読んでいる途中のセル
        bool inQuotes = false;               // "…" の中にいるか
        bool quoted = false;                 // 今のセルが "…" で囲まれていたか（囲みが終わった後も true）
        int line = 1;                        // 今読んでいるファイルの行番号（エラーのメッセージ用）
        int quoteLine = 1;                   // 今の "…" が始まった行番号

        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (ch == '\n') line++;
            if (inQuotes)
            {
                if (ch == '"')
                {
                    // "" は " 1文字。" が1つだけなら囲みの終わり
                    if (i + 1 < text.Length && text[i + 1] == '"') { field.Append('"'); i++; }
                    else inQuotes = false;
                }
                else field.Append(ch);   // カンマ・改行も含めてセルの文字
                continue;
            }

            switch (ch)
            {
                case '"' when field.Length == 0 && !quoted:                  // セルの先頭の " は囲みの始まり
                    inQuotes = quoted = true;
                    quoteLine = line;
                    break;
                case ',':                                                    // セルの区切り
                    row.Add(field.ToString()); field.Clear(); quoted = false;
                    break;
                case '\r': break;                                            // CRLF の CR は読み捨てる
                case '\n':                                                   // 行の区切り
                    row.Add(field.ToString()); field.Clear(); quoted = false;
                    result.Add(row); row = new List<string>();
                    break;
                default:
                    // "…" で囲んだセルの後ろに文字がある（"abc"x など）
                    if (quoted)
                        throw new InvalidOperationException(
                            $"{path} の {line} 行目の形式が正しくありません（\"…\" で囲んだ値の後ろに文字があります）。");
                    field.Append(ch);   // セルの途中の " も、そのままの文字
                    break;
            }
        }
        if (inQuotes)
            throw new InvalidOperationException($"{path} の {quoteLine} 行目の形式が正しくありません（\" が閉じていません）。");

        // 最後の行（ファイルの最後に改行が無いとき）
        if (field.Length > 0 || quoted || row.Count > 0)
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
    /// <para>文字コードは enc のまま（Shift_JIS なら BOM なし。UTF-8 の BOM の有無は enc で決まる）。
    /// 同じ名前のファイルがあれば上書きする。</para>
    /// <para>enc で表せない文字（Shift_JIS の「𠮷」など）は「?」になる。分割CSV は記録用で、
    /// 入荷予定ファイルには元の文字のまま入るので、エラーにはせず警告をログに出す。</para>
    /// </remarks>
    /// <param name="path">書き込む CSV ファイルのパス</param>
    /// <param name="table">書き込む表</param>
    /// <param name="enc">文字コード</param>
    internal static void Write(string path, Table table, Encoding enc)
    {
        var sb = new StringBuilder();
        sb.Append(string.Join(",", table.Header.Select(Escape))).Append("\r\n");
        foreach (var row in table.Rows)
            sb.Append(string.Join(",", row.Select(Escape))).Append("\r\n");
        string text = sb.ToString();

        // 表せない文字があるか確かめる（あれば、どの文字かをログに出す）
        var strict = (Encoding)enc.Clone();
        strict.EncoderFallback = EncoderFallback.ExceptionFallback;
        try { strict.GetByteCount(text); }
        catch (EncoderFallbackException ex)
        {
            string ch = ex.CharUnknownHigh != '\0' ? $"{ex.CharUnknownHigh}{ex.CharUnknownLow}" : ex.CharUnknown.ToString();
            Log($"[警告] 文字「{ch}」などは文字コード {enc.WebName} で表せないため、分割CSV では「?」になります"
                + $"（入荷予定ファイルには正しく入ります。CsvEncoding を utf-8-bom にすると分割CSV にも残せます）: {Path.GetFileName(path)}");
        }

        // 一時ファイルに書いてから置き換える（途中で落ちても元ファイルが壊れない）
        string tmp = path + ".tmp";
        using (var sw = new StreamWriter(tmp, false, enc))
            sw.Write(text);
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
