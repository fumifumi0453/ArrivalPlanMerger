using System.Text;

namespace ArrivalPlanMerger;

/// <summary>CSV の読み書き（ダブルクォート・改行入りセル対応）</summary>
internal static class CsvFile
{
    internal static Table Read(string path, Encoding enc)
    {
        var table = new Table();
        string text;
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

    private static List<List<string>> Parse(string text)
    {
        var result = new List<List<string>>();
        var row = new List<string>();
        var field = new StringBuilder();
        bool inQuotes = false;

        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    if (i + 1 < text.Length && text[i + 1] == '"') { field.Append('"'); i++; }
                    else inQuotes = false;
                }
                else field.Append(ch);
            }
            else
            {
                switch (ch)
                {
                    case '"': inQuotes = true; break;
                    case ',': row.Add(field.ToString()); field.Clear(); break;
                    case '\r': break;
                    case '\n':
                        row.Add(field.ToString()); field.Clear();
                        result.Add(row); row = new List<string>();
                        break;
                    default: field.Append(ch); break;
                }
            }
        }
        if (field.Length > 0 || row.Count > 0)
        {
            row.Add(field.ToString());
            result.Add(row);
        }
        return result;
    }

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

    private static string Escape(string v)
    {
        if (v.IndexOfAny(new[] { ',', '"', '\r', '\n' }) < 0) return v;
        return "\"" + v.Replace("\"", "\"\"") + "\"";
    }
}
