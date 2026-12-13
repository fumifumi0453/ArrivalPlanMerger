namespace ArrivalPlanMerger;

/// <summary>
/// 二重起動を防ぐロック（logs\ArrivalPlanMerger.lock）。通常の処理・手配情報をマージ・再構成で同じロックを使う。
/// </summary>
/// <remarks>
/// <para>同時に2つ動くと、同じ入荷予定ファイルを同時に書き換えて壊したり、
/// 同じ受信ファイルを2回取り込んで「新規」が消えたりするおそれがある。</para>
/// <para>logs\ArrivalPlanMerger.lock を FileShare.None（ほかのプロセスは開けない）で開いておき、
/// 開いている間をロック中とする。ファイルがあるかどうかではなく「開いているか」で判定するので、
/// プロセスが異常終了しても OS がファイルを閉じてロックが外れる（ロックファイルを手で消す必要はない）。</para>
/// <para>ロックファイルは、ログを %LOCALAPPDATA% に書いているときも、必ず exe と同じフォルダの logs に置く
/// （ユーザーごとのフォルダに置くと、別のユーザーやタスクスケジューラーの実行と、互いにロックが見えなくなる）。</para>
/// <para>exe のフォルダに書き込めない（Program Files に置いた場合など）ときは、既にあるロックファイルを読み取り用に開いてロックする
/// （FileShare.None なので、読み取り用でもほかのプロセスは開けない）。ロックファイルも無ければ、処理を始めない。</para>
/// </remarks>
internal static class RunLock
{
    /// <summary>
    /// ロックを取る。取れなければ null。
    /// </summary>
    /// <returns>ロックしたファイル（終了するまで閉じない。閉じた時点で次の実行が取れるようになる）。別の実行がロック中なら null</returns>
    /// <exception cref="InvalidOperationException">ロックファイルを作れず、開けもしないとき</exception>
    internal static FileStream? TryAcquire()
    {
        string dir = Path.Combine(AppContext.BaseDirectory, "logs");
        string path = Path.Combine(dir, "ArrivalPlanMerger.lock");
        try { Directory.CreateDirectory(dir); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { /* 作れなくても、既にあれば下で開ける */ }
        try
        {
            try
            {
                return new FileStream(path, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
            }
            catch (UnauthorizedAccessException)
            {
                // 書き込めないフォルダ・ファイル。ロックファイルが既にあれば、読み取り用に開いてロックする
                return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None);
            }
        }
        catch (Exception ex) when (ex is UnauthorizedAccessException or FileNotFoundException
                                       or DirectoryNotFoundException or PathTooLongException)
        {
            throw new InvalidOperationException(
                $"二重起動を防ぐロックファイル {path} を作れません。exe と同じフォルダの logs フォルダに書き込めるようにするか、"
                + $"書き込める権限で一度実行してロックファイルを作ってください。({ex.Message})");
        }
        catch (IOException)
        {
            // 別のプロセスが開いている（＝実行中）
            return null;
        }
    }
}
