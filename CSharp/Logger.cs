using System.Text;

namespace ArrivalPlanMerger;

/// <summary>ログ（logs\yyyyMMdd.log）</summary>
internal static class Logger
{
    private static StreamWriter? _log;

    // ログを開く前に出したメッセージ（開いたときにまとめて書く）
    private static readonly List<string> _pendingLog = new();

    internal static void Log(string message)
    {
        string line = $"{DateTime.Now:yyyy/MM/dd HH:mm:ss} {message}";
        Console.WriteLine(line);
        if (_log != null) _log.WriteLine(line);
        else _pendingLog.Add(line);
    }

    /// <summary>
    /// ログファイルを開く。
    /// ・保存日数より古いログは削除する
    /// ・その日のログが上限サイズを超えていたら yyyyMMdd_1.log, _2.log … に切り替える
    /// </summary>
    internal static void Open(int retentionDays, int maxSizeKB)
    {
        string dir = Path.Combine(AppContext.BaseDirectory, "logs");
        Directory.CreateDirectory(dir);

        var deleted = new List<string>();
        if (retentionDays > 0)
        {
            var limit = DateTime.Now.Date.AddDays(-retentionDays);
            foreach (var f in Directory.GetFiles(dir, "*.log"))
            {
                try
                {
                    if (File.GetLastWriteTime(f) < limit) { File.Delete(f); deleted.Add(Path.GetFileName(f)); }
                }
                catch { /* 消せないログは次回に回す */ }
            }
        }

        string baseName = DateTime.Now.ToString("yyyyMMdd");
        string path = Path.Combine(dir, baseName + ".log");
        long maxBytes = maxSizeKB > 0 ? maxSizeKB * 1024L : long.MaxValue;
        for (int n = 1; File.Exists(path) && new FileInfo(path).Length >= maxBytes; n++)
            path = Path.Combine(dir, $"{baseName}_{n}.log");

        // ほかのプロセス（同時に起動されたもう1つ）も同じログに書けるよう、共有モードで開く
        // （書けないと「別の実行中」をログに残せず、ロックの確認より前に失敗してしまう）
        var logStream = new FileStream(path, FileMode.Append, FileAccess.Write, FileShare.ReadWrite);
        _log = new StreamWriter(logStream, new UTF8Encoding(false)) { AutoFlush = true, NewLine = "\r\n" };
        foreach (var line in _pendingLog) _log.WriteLine(line);
        _pendingLog.Clear();
        if (deleted.Count > 0)
            Log($"古いログを削除: {string.Join(", ", deleted)}");
    }

    /// <summary>ログを閉じる</summary>
    internal static void Close()
    {
        _log?.Dispose();
        _log = null;
    }
}
