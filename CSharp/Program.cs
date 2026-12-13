using System.Text;
using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>
/// 入荷予定ファイル自動更新ツールの入口（Main）。引数と設定を読み、処理を選んで呼び出す。
/// </summary>
/// <remarks>
/// <para>処理の中身はそれぞれのクラスにある。</para>
/// <list type="bullet">
///   <item>通常の処理・手配情報をマージ（--tehai）: <see cref="InputImporter"/>（受信フォルダの Excel を取り込む）</item>
///   <item>再構成（--rebuild）: <see cref="PlanRebuilder"/>（old フォルダの分割CSV から入荷予定ファイルを作り直す）</item>
/// </list>
/// <para>終了コード（タスクスケジューラーやバッチファイルから結果を判定するのに使う）</para>
/// <list type="bullet">
///   <item>0 = 成功（処理対象の Excel が無かったときも 0）</item>
///   <item>1 = 一部失敗（失敗した受信 Excel は受信フォルダに残るので、次の実行で取り込み直す。再構成では、作り直せなかったフォルダがあった）</item>
///   <item>2 = 設定エラー・知らない引数など、処理を始められなかった</item>
///   <item>3 = 別の ArrivalPlanMerger が実行中だったので、何もしなかった</item>
/// </list>
/// </remarks>
internal static class Program
{
    /// <summary>入口。</summary>
    /// <param name="args">
    /// <list type="bullet">
    ///   <item>引数なし: 通常の処理。設定は exe と同じフォルダの settings.json</item>
    ///   <item><c>ArrivalPlanMerger.exe D:\設定\settings.json</c>: 通常の処理。設定ファイルを指定する（<c>--settings パス</c> でもよい）</item>
    ///   <item><c>ArrivalPlanMerger.exe --tehai</c>: 受信フォルダの Excel を手配情報として読み、仮の入荷予定ファイルを作る（<see cref="RunContext.TehaiMode"/>）</item>
    ///   <item><c>ArrivalPlanMerger.exe --rebuild</c>: 全オーダーの入荷予定ファイルを、old フォルダの分割CSV から作り直す</item>
    ///   <item><c>ArrivalPlanMerger.exe --rebuild A1 B2</c>: 指定したオーダーだけ作り直す</item>
    ///   <item><c>ArrivalPlanMerger.exe --rebuild --settings D:\設定\settings.json A1</c>: 再構成で設定ファイルを指定する</item>
    /// </list>
    /// 引数の読み方は <see cref="CommandLine"/> を参照。
    /// </param>
    /// <returns>終了コード（クラスの説明を参照）</returns>
    private static int Main(string[] args)
    {
        // Shift_JIS など、.NET の標準では使えない文字コードを使えるようにする（CSV の読み書き用）
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        var cl = CommandLine.Parse(args);

        // settings.json の場所。指定が無ければ exe と同じフォルダ
        // （カレントフォルダではなく exe の場所にするのは、ショートカットやタスクスケジューラーから起動しても同じ設定を読むため）
        string settingsPath = cl.SettingsPath ?? Path.Combine(AppContext.BaseDirectory, "settings.json");
        FileStream? lockFile = null;

        try
        {
            var settings = LoadSettingsAndOpenLog(settingsPath);
            // 引数の誤りは、ログを開いてからエラーにする（打ち間違いを黙って無視しない）
            if (cl.ErrorMessage != null)
                throw new InvalidOperationException(cl.ErrorMessage);

            // 二重起動の防止。ログを開いた後に行うので、「別の実行中」もログに残る
            lockFile = RunLock.TryAcquire();
            if (lockFile == null)
            {
                Log("[エラー] 別の ArrivalPlanMerger が実行中のため、何もせずに終了します。");
                return 3;
            }

            if (cl.Rebuild)
            {
                // 再構成（受信フォルダは見ない。ロックは通常の処理と同じものを使い、同時に動かないようにする）
                // 再構成は old の分割CSV だけを読むので、--tehai は関係ない
                if (cl.Tehai) Log("再構成では --tehai は使いません（old の分割CSV から作り直します。old\\手配 は読みません）");
                int failed = PlanRebuilder.Run(settings, SettingsLoader.GetEncoding(settings.CsvEncoding), cl.RebuildOrders);
                return failed == 0 ? 0 : 1;
            }

            // 通常の処理・手配情報をマージ（--tehai）
            return InputImporter.Run(settings, cl.Tehai);
        }
        catch (Exception ex)
        {
            // 設定の誤りなど（InvalidOperationException）は原因のメッセージだけ、
            // それ以外の想定外のエラーは、調査できるようスタックトレースなどの詳細も出す
            Log(ex is InvalidOperationException ? $"[致命的エラー] {ex.Message}" : $"[致命的エラー] {ex}");
            return 2;
        }
        finally
        {
            // ロックとログは、どの終わり方でも必ず閉じる（ロックは閉じた時点で次の実行が取れるようになる）
            lockFile?.Dispose();
            Logger.Close();
        }
    }

    /// <summary>
    /// 設定を読み、ログを開く。
    /// </summary>
    /// <remarks>
    /// <para>ログの保存日数・上限サイズは設定から読むので、設定を読んでからログを開きたい。
    /// しかし設定の誤りもログに残したいので、設定の確認（Load）が失敗しても finally でログは開く。</para>
    /// <para>そのとき、項目の値の確認（Validate）を通らない設定でも、JSON として読めれば
    /// ログの設定だけはそこから使う（LoadRaw）。JSON として読めなければ既定値でログを開く。</para>
    /// <para>Load の中で出したログ（カレントフォルダなど）は、ログを開く前なので Logger がためておき、開いたときにまとめて書く。
    /// 設定の誤りは例外のまま呼び出し元へ伝わり、ログを開いた後に Main の catch でログに書く。</para>
    /// </remarks>
    /// <param name="settingsPath">settings.json のパス</param>
    /// <returns>確認済みで、相対パスを絶対パスに変換した設定</returns>
    /// <exception cref="InvalidOperationException">設定に誤りがあるとき（呼び出し元で終了コード 2 にする）</exception>
    private static Settings LoadSettingsAndOpenLog(string settingsPath)
    {
        try
        {
            return SettingsLoader.Load(settingsPath);
        }
        finally
        {
            var logSettings = new Settings();
            try { logSettings = SettingsLoader.LoadRaw(settingsPath); } catch { }   // 読めなければ既定値のまま
            Logger.Open(logSettings.LogRetentionDays, logSettings.LogMaxSizeKB);
        }
    }
}
