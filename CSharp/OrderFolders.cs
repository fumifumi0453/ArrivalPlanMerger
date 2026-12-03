using System.Text.RegularExpressions;
using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>オーダー別フォルダ（検索・作成・名前の付け直し・完納の印）</summary>
internal static class OrderFolders
{
    /// <summary>
    /// オーダー別フォルダを探す。無ければ作る。
    /// ・「オーダー番号：オーダー名」のフォルダがあればそれを使う
    /// ・オーダー名が違うフォルダや、以前の形式（「番号」だけ、「番号__名前」、「[番号]名前」）のフォルダがあれば、名前を付け直して使う
    /// </summary>
    internal static string? Get(Settings s, string order, string name, RunContext ctx, FileChanges changes)
    {
        string desiredName = OrderFolderName(s, order, name);

        // 同じ実行の中で既に使ったフォルダがあれば、そのまま使う
        // （受信ファイルごとにオーダー名が違っても、実行の途中でフォルダ名を変えない。変えると先に取り込んだ行が「完納」になる）
        if (ctx.OrderFolders.TryGetValue(order, out var used) && Directory.Exists(used))
        {
            if (!string.Equals(Path.GetFileName(used), desiredName, StringComparison.OrdinalIgnoreCase))
                Log($"  [警告] オーダー {order} のオーダー名が、先に取り込んだ受信ファイルと違います。"
                    + $"この実行の間は {Path.GetFileName(used)} のまま使います（{desiredName}）");
            return used;
        }

        var folder = FindOrCreate(s, order, desiredName, changes);
        if (folder != null) ctx.OrderFolders[order] = folder;
        return folder;
    }

    private static string OrderFolderName(Settings s, string order, string name) =>
        FileUtil.SanitizeFileName(s.OrderFolderNameFormat.Replace("{order}", order).Replace("{name}", name)).Trim();

    private static string? FindOrCreate(Settings s, string order, string desiredName, FileChanges changes)
    {
        string orderPart = FileUtil.SanitizeFileName(order);
        string desired = Path.Combine(s.OrderRootFolder, desiredName);
        if (Directory.Exists(desired)) return desired;

        // フォルダ名のうち、オーダー番号で決まる先頭部分（既定の形式なら「A1_2：」）
        // 区切りの「：」まで含めて比べるので、「A1：」と「A1_2：」を取り違えることはない
        int nameAt = s.OrderFolderNameFormat.IndexOf("{name}", StringComparison.Ordinal);
        string orderPrefix = nameAt >= 0
            ? FileUtil.SanitizeFileName(s.OrderFolderNameFormat.Substring(0, nameAt).Replace("{order}", order))
            : desiredName;
        if (orderPrefix.Length == 0) orderPrefix = desiredName;   // 形式が {name} で始まるとき、全フォルダに一致しないように

        // 完納の印を外したフォルダ名
        string StripCompleted(string n) =>
            n.StartsWith(s.CompletedFolderPrefix, StringComparison.OrdinalIgnoreCase)
                ? n.Substring(s.CompletedFolderPrefix.Length) : n;

        // 同じオーダー番号の既存フォルダ（完納になったフォルダも含む）
        //   ・今の形式    : 「番号：…」
        //   ・以前の形式  : 「番号」だけ、「番号__…」、「[番号]…」
        // 完納になったオーダーがまた来たら、完納の印を外して使う
        var existing = Directory.Exists(s.OrderRootFolder)
            ? Directory.GetDirectories(s.OrderRootFolder)
                .Where(d =>
                {
                    string n = StripCompleted(Path.GetFileName(d));
                    return n.StartsWith(orderPrefix, StringComparison.OrdinalIgnoreCase)
                        || n.Equals(orderPart, StringComparison.OrdinalIgnoreCase)
                        || n.StartsWith(orderPart + "__", StringComparison.OrdinalIgnoreCase)
                        || n.StartsWith("[" + orderPart + "]", StringComparison.OrdinalIgnoreCase);
                })
                // 完納でないフォルダ、今の形式のフォルダを優先する
                .OrderBy(d => Path.GetFileName(d) == StripCompleted(Path.GetFileName(d)) ? 0 : 1)
                .ThenBy(d => StripCompleted(Path.GetFileName(d)).StartsWith(orderPrefix, StringComparison.OrdinalIgnoreCase) ? 0 : 1)
                .ToList()
            : new List<string>();

        if (existing.Count > 1)
            Log($"[警告] オーダー {order} のフォルダが複数あります。{Path.GetFileName(existing[0])} を使います: "
                + string.Join(", ", existing.Select(Path.GetFileName)));

        if (existing.Count > 0)
        {
            string found = existing[0];
            try
            {
                Directory.Move(found, desired);
                Log($"フォルダ名を変更: {Path.GetFileName(found)} → {desiredName}");
                return desired;
            }
            catch (Exception ex)
            {
                // 中のファイルを開いているなどで変更できないときは、元のフォルダをそのまま使う
                Log($"[警告] フォルダ名を変更できないため元の名前のまま使います: {Path.GetFileName(found)} ({ex.Message})");
                return found;
            }
        }

        if (!s.CreateOrderFolderIfMissing)
        {
            Log($"[警告] フォルダが無いためスキップ: {desired}");
            return null;
        }
        Directory.CreateDirectory(desired);
        changes.CreatedFolders.Add(desired);
        Log($"フォルダ作成: {desired}");
        return desired;
    }

    /// <returns>フォルダ名を変更できなかった件数</returns>
    internal static int CompleteMissing(Settings s, HashSet<string> processedFolders)
    {
        if (!Directory.Exists(s.OrderRootFolder)) return 0;

        // オーダーフォルダの形式（既定なら「番号：名前」）に合うフォルダだけを対象にする
        // 作業用など、オーダー以外のフォルダには完納の印を付けない
        var pattern = FolderNamePattern(s.OrderFolderNameFormat);

        int count = 0, failed = 0;
        foreach (var folder in Directory.GetDirectories(s.OrderRootFolder).OrderBy(d => d))
        {
            if (processedFolders.Contains(Path.GetFullPath(folder).TrimEnd('\\', '/'))) continue;

            string name = Path.GetFileName(folder);
            if (name.StartsWith(s.CompletedFolderPrefix, StringComparison.OrdinalIgnoreCase)) continue; // 完納済み
            if (!pattern.IsMatch(name)) continue;                                                     // オーダーフォルダではない

            string dest = Path.Combine(s.OrderRootFolder, s.CompletedFolderPrefix + name);
            if (Directory.Exists(dest))
            {
                failed++;
                Log($"[エラー] 同じ名前のフォルダがあるため完納にできません: {Path.GetFileName(dest)}");
                continue;
            }
            try
            {
                Directory.Move(folder, dest);
                count++;
                Log($"完納: {name} → {Path.GetFileName(dest)}");
            }
            catch (Exception ex)
            {
                // 中のファイルを開いているなどでフォルダ名を変えられないとき
                failed++;
                Log($"[エラー] フォルダ名を変更できないため完納にできません: {name} ({ex.Message})");
            }
        }
        Log($"分割ファイルが無かったオーダーの完納処理: {count} 件" + (failed > 0 ? $"（失敗 {failed} 件）" : ""));
        return failed;
    }

    /// <summary>フォルダ名の形式（例: "{order}：{name}"）から、フォルダ名に一致する正規表現を作る</summary>
    private static Regex FolderNamePattern(string format)
    {
        string p = Regex.Escape(format)
            .Replace(@"\{order}", "(.+)")
            .Replace(@"\{name}", "(.*)");
        return new Regex("^" + p + "$", RegexOptions.IgnoreCase);
    }
}
