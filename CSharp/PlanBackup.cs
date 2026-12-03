namespace ArrivalPlanMerger;

/// <summary>入荷予定ファイルのバックアップ</summary>
internal static class PlanBackup
{
    /// <summary>
    /// 入荷予定ファイルを日時付きでバックアップする。作ったファイルのパスを返す（バックアップしないときは null）。
    /// 古い世代の整理は、受信ファイルの処理が成功したときに Prune で行う
    /// </summary>
    internal static string? Create(string planPath, Settings s)
    {
        if (s.BackupGenerations <= 0) return null;

        string dir = Path.Combine(Path.GetDirectoryName(planPath)!, s.BackupFolder);
        Directory.CreateDirectory(dir);
        string baseName = Path.GetFileNameWithoutExtension(planPath);
        string ext = Path.GetExtension(planPath);
        string dest = FileUtil.UniquePath(Path.Combine(dir, $"{baseName}_{DateTime.Now:yyyyMMdd_HHmmss}{ext}"));
        File.Copy(planPath, dest);
        return dest;
    }

    /// <summary>バックアップの古い世代を整理する。ファイル名の日時順で新しいものから世代数だけ残す</summary>
    internal static void Prune(IEnumerable<string> createdBackups, Settings s)
    {
        if (s.BackupGenerations <= 0) return;
        string planBase = Path.GetFileNameWithoutExtension(s.PlanFileName);
        string ext = Path.GetExtension(s.PlanFileName);
        foreach (var dir in createdBackups.Select(b => Path.GetDirectoryName(b)!).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            try
            {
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
