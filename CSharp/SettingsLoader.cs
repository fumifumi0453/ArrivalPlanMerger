using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>settings.json の読み込みと確認</summary>
internal static class SettingsLoader
{
    internal static Settings LoadRaw(string path)
    {
        var json = File.ReadAllText(path, Encoding.UTF8);
        var opt = new JsonSerializerOptions
        {
            ReadCommentHandling = JsonCommentHandling.Skip,
            AllowTrailingCommas = true,
            // 知らない項目名はエラーにする（打ち間違いが黙って無視され、既定値で動いてしまうのを防ぐ）
            UnmappedMemberHandling = System.Text.Json.Serialization.JsonUnmappedMemberHandling.Disallow,
        };
        try
        {
            return JsonSerializer.Deserialize<Settings>(json, opt) ?? throw new InvalidOperationException("settings.json が読めません。");
        }
        catch (JsonException ex)
        {
            throw new InvalidOperationException(
                "settings.json を読めません。項目名の打ち間違いや、カンマ・括弧・\" の過不足がないか確認してください。"
                + Environment.NewLine + "  " + ex.Message, ex);
        }
    }

    internal static Settings Load(string path)
    {
        var s = LoadRaw(path);
        Validate(s);

        // 相対パスは exe を実行したときのカレントフォルダを基準に絶対パスへ変換する
        string baseDir = Environment.CurrentDirectory;
        Log($"カレントフォルダ: {baseDir}");
        s.InputFolder     = ToFullPath(s.InputFolder, baseDir);
        s.ProcessedFolder = ToFullPath(s.ProcessedFolder, baseDir);
        s.OrderRootFolder = ToFullPath(s.OrderRootFolder, baseDir);
        // OldFolder は「フォルダ名だけ」なら各オーダーフォルダの中、
        // それ以外の相対パス（.\old や ..\old など）はカレントフォルダ基準
        if (!string.IsNullOrWhiteSpace(s.OldFolder) && s.OldFolder.IndexOfAny(new[] { '\\', '/' }) >= 0)
            s.OldFolder = ToFullPath(s.OldFolder, baseDir);

        // 受信フォルダと処理済フォルダが同じだと、毎回同じファイルを取り込み直してしまう
        if (string.Equals(s.InputFolder.TrimEnd('\\', '/'), s.ProcessedFolder.TrimEnd('\\', '/'), StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("settings.json の誤り: ProcessedFolder が InputFolder と同じです。別のフォルダを指定してください。");
        return s;
    }

    /// <summary>
    /// 設定の誤りを起動時にまとめて確認する。
    /// 誤ったまま動かすと、フォルダの取り違えや「新規」の消失など、後から気づきにくい問題になるため止める
    /// </summary>
    private static void Validate(Settings s)
    {
        var errors = new List<string>();
        void Require(bool ok, string message) { if (!ok) errors.Add(message); }

        Require(!string.IsNullOrWhiteSpace(s.InputFolder), "InputFolder が空です。");
        Require(!string.IsNullOrWhiteSpace(s.ProcessedFolder),
            "ProcessedFolder が空です。受信ファイルを処理済フォルダへ移動しないと、次の実行で同じファイルを取り込み直して「新規」が消えるため、必ず指定してください。");
        Require(!string.IsNullOrWhiteSpace(s.OrderRootFolder), "OrderRootFolder が空です。");
        Require(s.HeaderRow >= 1, "HeaderRow は 1 以上にしてください。");

        Require(s.OutputColumns.Count > 0, "OutputColumns が空です。");
        Require(!string.IsNullOrWhiteSpace(s.OrderNoColumn), "OrderNoColumn が空です。");
        // キー列が新しいファイルに無いと、全行が同じキーになって1行にまとまってしまう
        var notInOutput = s.KeyColumns.Where(k => !s.OutputColumns.Contains(k)).ToList();
        Require(notInOutput.Count == 0, $"KeyColumns の列が OutputColumns にありません: {string.Join(", ", notInOutput)}");

        // フォルダ名の形式。{order} が無い、または {name} より後ろにあると、オーダーフォルダの照合ができない
        string fmt = s.OrderFolderNameFormat ?? "";
        int orderAt = fmt.IndexOf("{order}", StringComparison.Ordinal);
        int nameAt = fmt.IndexOf("{name}", StringComparison.Ordinal);
        Require(orderAt >= 0, "OrderFolderNameFormat に {order} がありません。");
        Require(orderAt < 0 || nameAt < 0 || orderAt < nameAt, "OrderFolderNameFormat の {order} は {name} より前に置いてください。");
        Require(!s.CompleteMissingOrders || !string.IsNullOrWhiteSpace(s.CompletedFolderPrefix),
            "CompleteMissingOrders が true のときは CompletedFolderPrefix を空にできません。");
        Require(string.IsNullOrEmpty(s.CompletedFolderPrefix) || !fmt.StartsWith(s.CompletedFolderPrefix, StringComparison.OrdinalIgnoreCase),
            "OrderFolderNameFormat が CompletedFolderPrefix で始まっています。すべてのフォルダが完納扱いになります。");

        // 状態の列・最終更新日の列
        Require(!string.IsNullOrWhiteSpace(s.StatusColumn), "StatusColumn が空です。");
        Require(!string.IsNullOrWhiteSpace(s.LastUpdatedColumn), "LastUpdatedColumn が空です。");
        Require(s.StatusColumn != s.LastUpdatedColumn, "StatusColumn と LastUpdatedColumn が同じです。");
        Require(!s.OutputColumns.Contains(s.StatusColumn), "StatusColumn が OutputColumns に含まれています。");
        Require(!s.OutputColumns.Contains(s.LastUpdatedColumn), "LastUpdatedColumn が OutputColumns に含まれています。");
        Require(!string.IsNullOrWhiteSpace(s.NewText), "NewText が空です。");
        Require(!string.IsNullOrWhiteSpace(s.CompletedText), "CompletedText が空です。");
        Require(s.NewText != s.CompletedText, "NewText と CompletedText が同じです。");
        try { _ = DateTime.Now.ToString(s.LastUpdatedFormat); }
        catch (FormatException) { errors.Add($"LastUpdatedFormat「{s.LastUpdatedFormat}」が日時の書式として正しくありません。"); }

        // 色
        foreach (var (key, value) in new[] { ("AddedRowColor", s.AddedRowColor), ("UntouchedRowColor", s.UntouchedRowColor) })
            Require(string.IsNullOrWhiteSpace(value) || Regex.IsMatch(value.Trim(), "^#[0-9A-Fa-f]{6}$"),
                $"{key}「{value}」は \"#RRGGBB\" の形式で書いてください。");

        Require(s.BackupGenerations <= 0 || !string.IsNullOrWhiteSpace(s.BackupFolder),
            "BackupGenerations が 1 以上のときは BackupFolder を空にできません。");
        Require(!string.IsNullOrWhiteSpace(s.SplitFileNameFormat), "SplitFileNameFormat が空です。");
        Require(!string.IsNullOrWhiteSpace(s.PlanFileName), "PlanFileName が空です。");

        if (errors.Count > 0)
            throw new InvalidOperationException("settings.json の誤り:" + Environment.NewLine
                + string.Join(Environment.NewLine, errors.Select(e => "  ・" + e)));
    }

    private static string ToFullPath(string path, string baseDir) =>
        string.IsNullOrWhiteSpace(path) ? path : Path.GetFullPath(path, baseDir);

    internal static Encoding GetEncoding(string name) => name.ToLowerInvariant() switch
    {
        "utf-8" or "utf8" => new UTF8Encoding(false),
        "utf-8-bom" or "utf8bom" => new UTF8Encoding(true),
        _ => Encoding.GetEncoding(name),
    };
}
