using System.Text;

namespace ArrivalPlanMerger;

/// <summary>
/// ログ。画面（コンソール）と、exe と同じフォルダの logs\yyyyMMdd.log の両方に書く。
/// </summary>
/// <remarks>
/// <para>exe の場所に logs フォルダを作れない・書き込めないとき（Program Files に置いた場合など）は、
/// %LOCALAPPDATA%\ArrivalPlanMerger\logs に書く。どちらにも書けなければ画面にだけ出す。
/// 二重起動を防ぐロックファイルは、ログの場所によらず exe と同じフォルダの logs に置く（Program.TryLockRun）。</para>
/// <para>ほかのクラスからは <c>using static ArrivalPlanMerger.Logger;</c> を書いて、<c>Log("…")</c> だけで呼べるようにしている。</para>
/// <para>ログの保存日数・上限サイズは設定から読むので、設定を読む前はファイルを開けない。
/// そのため <see cref="Open"/> より前に出したメッセージはためておき、開いたときにまとめて書く。</para>
/// <para>ログファイルは UTF-8（BOM なし）、改行は CRLF。1行ずつすぐ書き込む（途中で落ちても、そこまでのログは残る）。</para>
/// </remarks>
internal static class Logger
{
    // 開いているログファイル。Open する前と Close した後は null
    private static StreamWriter? _log;

    // ログを開く前に出したメッセージ（開いたときにまとめて書く）
    private static readonly List<string> _pendingLog = new();

    /// <summary>
    /// ログを1行出す。先頭に日時（yyyy/MM/dd HH:mm:ss）を付ける。
    /// </summary>
    /// <param name="message">メッセージ。エラーは "[エラー]"、警告は "[警告]" で始める決まりにしている（ログを検索しやすくするため）</param>
    internal static void Log(string message)
    {
        string line = $"{DateTime.Now:yyyy/MM/dd HH:mm:ss} {message}";
        Console.WriteLine(line);
        if (_log != null) _log.WriteLine(line);
        else _pendingLog.Add(line);   // まだログファイルを開いていない
    }

    /// <summary>
    /// ログファイルを開く。
    /// ・保存日数より古いログは削除する
    /// ・その日のログが上限サイズを超えていたら yyyyMMdd_1.log, _2.log … に切り替える
    /// </summary>
    /// <remarks>
    /// <para>ログファイルは日付ごと（実行した日の yyyyMMdd.log）。同じ日に何回実行しても、同じファイルに追記する。</para>
    /// <para>上限サイズを超えたファイルには追記しないので、1つのファイルは上限サイズを大きく超えない
    /// （1回の実行で出す分だけ超えることはある）。</para>
    /// </remarks>
    /// <param name="retentionDays">
    /// 保存日数。最終更新日時がこの日数より前のログ（*.log）を削除する。0 以下なら削除しない。
    /// 例: 30 なら、今日の30日前の0時より前に最後に書かれたログを削除する
    /// </param>
    /// <param name="maxSizeKB">1ファイルの上限サイズ（KB）。0 以下なら上限なし</param>
    internal static void Open(int retentionDays, int maxSizeKB)
    {
        // logs フォルダは exe と同じ場所（カレントフォルダではない。どこから実行しても同じ場所にログが残るように）。
        // 書けなければ %LOCALAPPDATA%\ArrivalPlanMerger\logs
        // （%LOCALAPPDATA% のフォルダが無いアカウントでは GetFolderPath が空文字を返す。
        //   そのまま使うとカレントフォルダの下に作ってしまうので、候補にしない）
        var failures = new List<string>();
        var dirs = new List<string> { Path.Combine(AppContext.BaseDirectory, "logs") };
        string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        if (localAppData.Length > 0) dirs.Add(Path.Combine(localAppData, "ArrivalPlanMerger", "logs"));
        foreach (var dir in dirs)
        {
            try
            {
                OpenIn(dir, retentionDays, maxSizeKB);
                break;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                failures.Add($"{dir} ({ex.Message})");
            }
        }
        foreach (var f in failures) Log($"[警告] ログフォルダに書き込めません: {f}");
        if (_log == null) Log("[警告] ログファイルに書き込めないため、画面にだけ出力します。");
    }

    /// <summary>指定したフォルダでログファイルを開く（<see cref="Open"/> の本体）。開けなければ例外</summary>
    private static void OpenIn(string dir, int retentionDays, int maxSizeKB)
    {
        Directory.CreateDirectory(dir);

        // 古いログを削除する（削除したファイル名は、ログを開いた後に書く）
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

        // 書き込むファイルを決める。yyyyMMdd.log が上限サイズ以上なら yyyyMMdd_1.log、それも上限以上なら _2.log … と、
        // 上限に達していない（または、まだ無い）ファイルが見つかるまで番号を進める
        string baseName = DateTime.Now.ToString("yyyyMMdd");
        string path = Path.Combine(dir, baseName + ".log");
        long maxBytes = maxSizeKB > 0 ? maxSizeKB * 1024L : long.MaxValue;
        for (int n = 1; File.Exists(path) && new FileInfo(path).Length >= maxBytes; n++)
            path = Path.Combine(dir, $"{baseName}_{n}.log");

        // 削除したログの名前は、開く前のメッセージとして一緒に書く
        if (deleted.Count > 0)
            Log($"古いログを削除: {string.Join(", ", deleted)}");

        // ほかのプロセス（同時に起動されたもう1つ）も同じログに書けるよう、共有モードで開く
        // （書けないと「別の実行中」をログに残せず、ロックの確認より前に失敗してしまう）
        var logStream = new FileStream(path, FileMode.Append, FileAccess.Write, FileShare.ReadWrite);
        var writer = new StreamWriter(logStream, new UTF8Encoding(false)) { AutoFlush = true, NewLine = "\r\n" };

        // 開く前にためておいたメッセージを書く。書けなければ閉じてから例外を投げ、次の候補のフォルダを試してもらう
        // （_log に入れるのは書けた後。途中で失敗したファイルを開いたままにしない）
        try
        {
            foreach (var line in _pendingLog) writer.WriteLine(line);
        }
        catch
        {
            try { writer.Dispose(); } catch { /* 閉じるときの書き込みも失敗することがある（ファイルは閉じられる） */ }
            throw;
        }
        _log = writer;
        _pendingLog.Clear();
    }

    /// <summary>ログを閉じる。開いていなければ何もしない（何度呼んでもよい）</summary>
    internal static void Close()
    {
        _log?.Dispose();
        _log = null;
    }
}
