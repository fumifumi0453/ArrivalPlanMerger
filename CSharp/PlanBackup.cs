namespace ArrivalPlanMerger;

/// <summary>
/// 入荷予定ファイルのバックアップ。
/// </summary>
/// <remarks>
/// <para>保存先は、各オーダーフォルダの中の BackupFolder（既定は backup）。
/// ファイル名は「入荷予定_yyyyMMdd_HHmmss.xlsx」のように、変更する前のファイルに日時を付けたもの。</para>
/// <para>作る（<see cref="Create"/>）と、古い世代を消す（<see cref="Prune"/>）を分けているのは、
/// 受信ファイルの処理が失敗したとき、その回のバックアップは元に戻すときに消すので、
/// 世代の整理は成功したときだけ行いたいため。</para>
/// </remarks>
internal static class PlanBackup
{
    /// <summary>
    /// 入荷予定ファイルを日時付きでバックアップする。作ったファイルのパスを返す（バックアップしないときは null）。
    /// 古い世代の整理は、受信ファイルの処理が成功したときに Prune で行う
    /// </summary>
    /// <param name="planPath">入荷予定ファイルのパス（変更する前に呼ぶ）</param>
    /// <param name="s">設定（BackupGenerations が 0 以下ならバックアップしない）</param>
    /// <returns>作ったバックアップのパス。バックアップしないときは null</returns>
    internal static string? Create(string planPath, Settings s)
    {
        if (s.BackupGenerations <= 0) return null;

        string dir = Path.Combine(Path.GetDirectoryName(planPath)!, s.BackupFolder);
        Directory.CreateDirectory(dir);
        string baseName = Path.GetFileNameWithoutExtension(planPath);
        string ext = Path.GetExtension(planPath);
        // 同じ秒に2回バックアップしたとき（1回の実行で同じオーダーが複数の受信ファイルに載っていたときなど）は _2, _3 … を付ける
        string dest = FileUtil.UniquePath(Path.Combine(dir, $"{baseName}_{DateTime.Now:yyyyMMdd_HHmmss}{ext}"));
        File.Copy(planPath, dest);
        return dest;
    }

    /// <summary>バックアップの古い世代を整理する。ファイル名の日時順で新しいものから世代数だけ残す</summary>
    /// <remarks>
    /// <para>ファイルの更新日時ではなくファイル名の日時で並べる。
    /// File.Copy はコピー元の更新日時を引き継ぐので、バックアップの更新日時は「バックアップした日時」にならないため。
    /// 日時は yyyyMMdd_HHmmss なので、ファイル名を文字コード順に並べれば日時順になる。</para>
    /// <para>整理するのは、今回バックアップを作ったフォルダだけ（バックアップが増えるのはそのフォルダだけなので）。</para>
    /// <para>消せないファイルがあっても、エラーにはしない（次の整理で消す）。</para>
    /// </remarks>
    /// <param name="createdBackups">今回作ったバックアップのパス。これらのフォルダで整理する</param>
    /// <param name="s">設定（BackupGenerations = 残す世代数）</param>
    internal static void Prune(IEnumerable<string> createdBackups, Settings s)
    {
        if (s.BackupGenerations <= 0) return;
        string planBase = Path.GetFileNameWithoutExtension(s.PlanFileName);
        string ext = Path.GetExtension(s.PlanFileName);
        foreach (var dir in createdBackups.Select(b => Path.GetDirectoryName(b)!).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            try
            {
                // 「入荷予定_*.xlsx」を新しい順に並べ、BackupGenerations 個より後ろ（古いもの）を消す
                foreach (var old in Directory.GetFiles(dir, $"{planBase}_*{ext}")
                             .OrderByDescending(f => Path.GetFileName(f), StringComparer.Ordinal)
                             .Skip(s.BackupGenerations))
                {
                    try { File.Delete(old); } catch { /* 消せないものは次回に回す */ }
                }
            }
            catch { /* 整理できなくても処理には影響しない */ }
        }
    }
}
