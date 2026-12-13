using System.Text;
using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>
/// 入荷予定ファイル自動更新ツールの入口（Main）と、処理全体の流れ。
/// </summary>
/// <remarks>
/// <para>全体の流れ</para>
/// <code>
///   ① 受信 Excel を読む → ② 必要な列 → ③ 必要な行 → ④ オーダー番号で分ける
///   → ⑤ オーダー別フォルダへ → ⑥ 入荷予定ファイルにマージ → ⑦ 分割CSVを old へ
///   → ⑧ 来なかったオーダーのフォルダに【完納】
/// </code>
/// <para>①〜⑦ は受信 Excel 1つずつ（<see cref="ProcessFile"/>）、⑧ は全部の受信 Excel が終わった後に1回だけ行う。</para>
/// <para>引数に <c>--rebuild</c> を付けると、受信 Excel は読まずに、old フォルダの分割CSV から入荷予定ファイルを作り直す
/// （<see cref="PlanRebuilder"/>）。</para>
/// <para>終了コード（タスクスケジューラーやバッチファイルから結果を判定するのに使う）</para>
/// <list type="bullet">
///   <item>0 = 成功（処理対象の Excel が無かったときも 0）</item>
///   <item>1 = 一部失敗（失敗した受信 Excel は受信フォルダに残るので、次の実行で取り込み直す。再構成では、作り直せなかったフォルダがあった）</item>
///   <item>2 = 設定エラーなど、処理を始められなかった</item>
///   <item>3 = 別の ArrivalPlanMerger が実行中だったので、何もしなかった</item>
/// </list>
/// </remarks>
internal static class Program
{
    /// <summary>手配情報（--tehai）の分割CSV を置く、old の中のフォルダ名。</summary>
    internal const string TehaiOldFolderName = "手配";

    /// <summary>入口。設定を読み、受信 Excel を順に処理して、最後に完納処理を行う。</summary>
    /// <param name="args">
    /// <list type="bullet">
    ///   <item>引数なし: 通常の処理。設定は exe と同じフォルダの settings.json</item>
    ///   <item><c>ArrivalPlanMerger.exe D:\設定\settings.json</c>: 通常の処理。設定ファイルを指定する（<c>--settings パス</c> でもよい）</item>
    ///   <item><c>ArrivalPlanMerger.exe --tehai</c>: 受信フォルダの Excel を手配情報として読み、仮の入荷予定ファイルを作る（<see cref="RunContext.TehaiMode"/>）</item>
    ///   <item><c>ArrivalPlanMerger.exe --rebuild</c>: 全オーダーの入荷予定ファイルを、old フォルダの分割CSV から作り直す</item>
    ///   <item><c>ArrivalPlanMerger.exe --rebuild A1 B2</c>: 指定したオーダーだけ作り直す</item>
    ///   <item><c>ArrivalPlanMerger.exe --rebuild --settings D:\設定\settings.json A1</c>: 再構成で設定ファイルを指定する</item>
    /// </list>
    /// </param>
    /// <returns>終了コード（クラスの説明を参照）</returns>
    private static int Main(string[] args)
    {
        // Shift_JIS など、.NET の標準では使えない文字コードを使えるようにする（CSV の読み書き用）
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        // 引数を読む。-- で始まるものは切り替え（順番は自由。大文字・小文字は区別しない）、それ以外は位置の引数
        //   --rebuild                再構成（位置の引数は、作り直すオーダー番号）
        //   --tehai                  手配情報をマージ。受信フォルダの Excel を手配情報として読む（通常の処理だけ）
        //   --settings パス          settings.json のパス
        // 通常の処理では、位置の引数の1つ目が settings.json のパス（今までどおり）
        bool rebuild = false, tehai = false;
        // 引数の誤り（最初の1つ）。打ち間違いを黙って無視しないよう、ログを開いてからエラーにする
        string? settingsArg = null, argError = null;
        var positional = new List<string>();
        for (int i = 0; i < args.Length; i++)
        {
            string a = args[i].Trim();
            if (a.Length == 0) continue;
            if (string.Equals(a, "--rebuild", StringComparison.OrdinalIgnoreCase)) rebuild = true;
            else if (string.Equals(a, "--tehai", StringComparison.OrdinalIgnoreCase)) tehai = true;
            else if (string.Equals(a, "--settings", StringComparison.OrdinalIgnoreCase))
            {
                if (i + 1 >= args.Length || args[i + 1].Trim().Length == 0)
                    argError ??= "--settings の後に settings.json のパスがありません。";
                else if (settingsArg != null)
                    argError ??= "--settings が2回あります。";
                else
                    settingsArg = args[i + 1];
                i++;   // パスを読み飛ばす
            }
            else if (a.StartsWith("--")) argError ??= $"知らない引数です: {a}（使えるのは --rebuild、--tehai、--settings パス）";
            else positional.Add(a);
        }
        var rebuildOrders = rebuild ? positional : new List<string>();
        if (!rebuild && positional.Count > 0)
        {
            // 通常の処理で書ける位置の引数は、settings.json のパス1つだけ
            if (settingsArg != null)
                argError ??= $"settings.json のパスが2つあります（--settings と {positional[0]}）。";
            else
                settingsArg = positional[0];
            if (positional.Count > 1)
                argError ??= $"余分な引数です: {string.Join(" ", positional.Skip(1))}（通常の処理で書ける位置の引数は、settings.json のパス1つだけです）";
        }

        // settings.json の場所。指定が無ければ exe と同じフォルダ
        // （カレントフォルダではなく exe の場所にするのは、ショートカットやタスクスケジューラーから起動しても同じ設定を読むため）
        string settingsPath = settingsArg ?? Path.Combine(AppContext.BaseDirectory, "settings.json");
        FileStream? runLock = null;

        try
        {
            var settings = LoadSettingsAndOpenLog(settingsPath);
            if (argError != null)
                throw new InvalidOperationException(argError);

            // 二重起動の防止。ログを開いた後に行うので、「別の実行中」もログに残る
            runLock = TryLockRun();
            if (runLock == null)
            {
                Log("[エラー] 別の ArrivalPlanMerger が実行中のため、何もせずに終了します。");
                return 3;
            }

            // 再構成（受信フォルダは見ない。ロックは通常の処理と同じものを使い、同時に動かないようにする）
            if (rebuild)
            {
                // 再構成は old の分割CSV だけを読むので、--tehai は関係ない
                if (tehai) Log("再構成では --tehai は使いません（old の分割CSV から作り直します。old\\手配 は読みません）");
                int failed = PlanRebuilder.Run(settings, SettingsLoader.GetEncoding(settings.CsvEncoding), rebuildOrders);
                return failed == 0 ? 0 : 1;
            }

            // 受信フォルダの Excel を名前順に並べる（取り込む順番で「新規」「上書き」の結果が変わるため、順番を決めておく）
            var excelFiles = ListInputFiles(settings);
            if (excelFiles.Count == 0)
            {
                Log("処理対象のExcelがありません。");
                return 0;
            }
            Log($"読み込む順番: {string.Join(" → ", excelFiles.Select(Path.GetFileName))}");

            var encoding = SettingsLoader.GetEncoding(settings.CsvEncoding);

            // 受信 Excel をまたいで覚えておく情報（今回分割ファイルを作ったフォルダ、使ったオーダー別フォルダ）
            var ctx = new RunContext { TehaiMode = tehai };
            if (tehai)
            {
                Log("手配情報をマージ（--tehai）: 受信フォルダの Excel を手配情報として読みます（入荷予定ファイルに無い行を追加するだけで、既にある行は値も状態も変えません。追加した行は入荷済みとして「完納」にします。フォルダ名は変えません）");
                if (settings.TehaiColumnMap.Count > 0)
                    Log($"手配情報の列の値を写します: {string.Join(", ", settings.TehaiColumnMap.Select(kv => $"{kv.Key} → {kv.Value}"))}");
                if (settings.TehaiRowFilters != null)
                    Log($"抽出条件は TehaiRowFilters を使います（{settings.TehaiRowFilters.Count} 件）");
            }
            int errorCount = 0;
            foreach (var file in excelFiles)
            {
                // 1つ失敗しても残りは続ける（失敗したファイルの変更は ProcessFile の中で元に戻している）
                if (!ProcessFile(file, settings, encoding, ctx)) errorCount++;
            }

            // ⑧ 今回来なかったオーダーのフォルダに【完納】を付ける（エラーがあったときは行わない）
            int completeErrors = CompleteMissingOrders(settings, ctx, errorCount);

            Log($"完了: {excelFiles.Count - errorCount} 件成功 / {errorCount} 件失敗"
                + (completeErrors > 0 ? $" / 完納処理の失敗 {completeErrors} 件" : ""));
            return errorCount == 0 && completeErrors == 0 ? 0 : 1;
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
            runLock?.Dispose();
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

    /// <summary>
    /// 二重起動を防ぐロックを取る。取れなければ null。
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
    /// <returns>ロックしたファイル（終了するまで閉じない）。別の実行がロック中なら null</returns>
    /// <exception cref="InvalidOperationException">ロックファイルを作れず、開けもしないとき</exception>
    private static FileStream? TryLockRun()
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

    /// <summary>
    /// 受信フォルダにある Excel（*.xlsx）の一覧を、ファイル名の順に並べて返す。
    /// </summary>
    /// <remarks>
    /// <para>数字は数値として比べる（入荷2.xlsx → 入荷10.xlsx の順。エクスプローラーの「名前」順に近い並び）。
    /// 大文字・小文字は区別しない。</para>
    /// <para>同じ行が複数の Excel に載っているときは、後に取り込んだ方の値が残るので、並び順は結果に影響する。</para>
    /// </remarks>
    private static List<string> ListInputFiles(Settings s) =>
        Directory.GetFiles(s.InputFolder, "*.xlsx")
            .Where(f => !Path.GetFileName(f).StartsWith("~$")) // Excel でファイルを開いているときにできる一時ファイル（~$入荷.xlsx）を除外
            .OrderBy(f => FileUtil.NaturalSortKey(Path.GetFileName(f)), StringComparer.OrdinalIgnoreCase)
            .ToList();

    /// <summary>
    /// 受信ファイル1つを処理する（①〜⑦ と、処理済フォルダへの移動）。
    /// </summary>
    /// <remarks>
    /// <para>成功したら、受信ファイルを処理済フォルダへ移動し、バックアップの古い世代を整理する。</para>
    /// <para>失敗したら、このファイルで行った変更（入荷予定ファイル、old へ移した分割CSV、バックアップ、新しく作ったフォルダ）を
    /// 元に戻し、受信ファイルは受信フォルダに残す。次の実行で最初から取り込み直すため。</para>
    /// </remarks>
    /// <param name="file">受信 Excel のパス</param>
    /// <param name="s">設定</param>
    /// <param name="enc">分割CSV の文字コード</param>
    /// <param name="ctx">実行全体で共有する情報</param>
    /// <returns>成功したら true、エラーがあったら false（エラーはログに出してあるので、呼び出し元では件数を数えるだけ）</returns>
    private static bool ProcessFile(string file, Settings s, Encoding enc, RunContext ctx)
    {
        // このファイルで行った変更の記録（失敗したときに元に戻すため）
        var changes = new FileChanges();
        try
        {
            ProcessExcel(file, s, enc, ctx, changes);
            MoveToProcessed(file, s);
            // 成功したので、バックアップの古い世代を整理する
            // （失敗した回のバックアップで世代が埋まり、古い世代が消えないよう、整理は成功したときだけ行う）
            PlanBackup.Prune(changes.CreatedBackups, s);
            return true;
        }
        catch (Exception ex)
        {
            Log($"[エラー] {Path.GetFileName(file)}: {ex.Message}");
            // このファイルは処理済フォルダへ移動しないので、次の実行で取り込み直す。
            // 途中までマージしていると、そのとき今回追加した行が「上書き」と判定されて「新規」が消えるので、元に戻す
            if (!changes.IsEmpty && !changes.Rollback(ctx))
                Log($"[警告] {Path.GetFileName(file)} の変更を一部元に戻せませんでした。"
                    + "次の実行で取り込み直すと、上のオーダーで今回追加した行の「新規」が消えることがあります。");
            return false;
        }
    }

    /// <summary>
    /// 受信 Excel 1つ分の ①〜⑦。オーダーごとの ⑤〜⑦ は <see cref="MergeOrder"/> で行う。
    /// </summary>
    /// <remarks>
    /// <para>処理の順番は「列を選ぶ（②）→ 行を絞る（③）」ではなく「行を絞る（③）→ オーダーで分ける（④）→ 列を選ぶ（②）」。
    /// 絞り込みの条件やオーダー名には、出力しない列も使えるようにするため。</para>
    /// </remarks>
    /// <param name="excelPath">受信 Excel のパス</param>
    /// <param name="s">設定</param>
    /// <param name="enc">分割CSV の文字コード</param>
    /// <param name="ctx">実行全体で共有する情報</param>
    /// <param name="changes">このファイルで行った変更の記録（ここで行った変更を書き足していく）</param>
    /// <exception cref="InvalidOperationException">必要な列が Excel に無いときなど</exception>
    private static void ProcessExcel(string excelPath, Settings s, Encoding enc, RunContext ctx, FileChanges changes)
    {
        Log($"--- {Path.GetFileName(excelPath)} ---");

        // ① Excel を読み込む（すべてのセルを画面に見えている文字列のまま読む）
        var source = InputExcel.Read(excelPath, s.SheetName, s.HeaderRow);
        if (source.Header.Count == 0 && source.Rows.Count == 0)
        {
            // シートが空。エラーにはせず、受信ファイルは処理済として移動する
            Log("データがありません。");
            return;
        }

        // 手配情報をマージ（--tehai）のときは、TehaiColumnMap の列の値を写してから扱う（例: 手配個数 → 納品個数）
        // 写し元の列が無ければ、この手配情報はエラー（写し先の列が空のまま取り込まれないように）
        if (ctx.TehaiMode && s.TehaiColumnMap.Count > 0)
        {
            var mapMissing = s.TehaiColumnMap.Keys.Where(c => source.IndexOf(c) < 0).ToList();
            if (mapMissing.Count > 0)
                throw new InvalidOperationException(
                    $"Excelに列がありません: {string.Join(", ", mapMissing)}（TehaiColumnMap の写し元の列。見出し行は {s.HeaderRow} 行目として読んでいます）");
            source = InputExcel.CopyColumns(source, s.TehaiColumnMap);
        }

        // 抽出条件。手配情報をマージ（--tehai）で TehaiRowFilters があれば、RowFilters の代わりにそれを使う
        var filters = s.ActiveRowFilters(ctx.TehaiMode);

        // 必要な列がそろっているか、フォルダを作ったり名前を変えたりする前に確認する
        // （途中で列が足りないと分かると、それまでに作ったフォルダなどを元に戻す手間が増えるため、最初にまとめて確認する）
        //   必要な列 = 出力する列 + オーダー番号の列 + オーダー名の列（指定があれば）+ 抽出条件に使う列
        var needed = new List<string>(s.OutputColumns) { s.OrderNoColumn };
        if (!string.IsNullOrWhiteSpace(s.OrderNameColumn)) needed.Add(s.OrderNameColumn);
        needed.AddRange(filters.Select(f => f.Column));
        var missingCols = needed.Distinct().Where(c => source.IndexOf(c) < 0).ToList();

        // 手配情報をマージ（--tehai）のときは、出力する列のうち無くても取り込める列（CanBeMissing）は飛ばして続ける
        // 飛ばした列は分割CSV に入れず、入荷予定ファイルではその列を前の値のままにする（PlanMerger.Merge は、分割した表に無い列を変えない）
        var skipped = ctx.TehaiMode ? missingCols.Where(c => CanBeMissing(c, s, filters)).ToList() : new List<string>();
        var stillMissing = missingCols.Except(skipped).ToList();
        if (stillMissing.Count > 0)
            throw new InvalidOperationException(
                $"Excelに列がありません: {string.Join(", ", stillMissing)}（見出し行は {s.HeaderRow} 行目として読んでいます）"
                + (ctx.TehaiMode ? "。オーダー番号・キー・オーダー名・抽出条件の列は、手配情報（--tehai）でも必要です" : ""));
        if (skipped.Count > 0)
            Log($"[警告] Excelに列がありません: {string.Join(", ", skipped)}。この列は取り込まず、入荷予定ファイルの値をそのままにします（新しい行は空）");
        var outputColumns = s.OutputColumns.Where(c => !skipped.Contains(c)).ToList();

        // ③ 必要な行だけ抜き出す（条件は元の全列で判定するので、残さない列でも絞り込める）
        var filtered = InputExcel.FilterRows(source, filters);
        Log($"行の抽出: {source.Rows.Count} 行 → {filtered.Rows.Count} 行");

        // ④ オーダー番号でファイルを分ける（オーダー名は残さない列でも使えるよう、元の全列で分ける）
        //    Windows のフォルダ名と同じく、大文字・小文字は区別しない（"a1" と "A1" は同じオーダー）
        //    オーダー番号が空の行は、どのオーダーにも入れない
        int orderIdx = filtered.IndexOf(s.OrderNoColumn);
        int nameIdx = string.IsNullOrWhiteSpace(s.OrderNameColumn) ? -1 : filtered.IndexOf(s.OrderNameColumn);
        var groups = filtered.Rows
            .Where(r => !string.IsNullOrWhiteSpace(r[orderIdx]))
            .GroupBy(r => r[orderIdx].Trim(), StringComparer.OrdinalIgnoreCase);

        // 分割CSV のファイル名に付ける日時。1つの受信ファイルの中では同じ日時にそろえる
        string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
        foreach (var g in groups)
        {
            // オーダー名は、そのオーダーの行のうち最初に空でない値を使う（行によって空のことがあるため）
            string name = nameIdx < 0 ? ""
                : g.Select(r => r[nameIdx].Trim()).FirstOrDefault(v => v.Length > 0) ?? "";

            // このオーダーの行だけの表（列はまだ全列）
            var groupTable = new Table();
            groupTable.Header.AddRange(filtered.Header);
            groupTable.Rows.AddRange(g);

            // ② 必要な列だけに加工する（列の並びは OutputColumns の順になる。無くて飛ばした列は入れない）
            var part = InputExcel.SelectColumns(groupTable, outputColumns);

            MergeOrder(g.Key, name, part, timestamp, s, enc, ctx, changes);
        }
    }

    /// <summary>
    /// 受信 Excel に無くても取り込める列か（手配情報をマージ --tehai のとき）。
    /// </summary>
    /// <remarks>
    /// 出力する列（OutputColumns）のうち、オーダー番号の列・オーダー名の列・抽出条件の列でなく、
    /// キー列なら KeyBlankValues を決めてある列（空白を決めた値として照合できる列）だけ。
    /// キー列が無いとどの行も照合できず、入荷予定ファイルの全行が「完納」になってしまう。
    /// </remarks>
    /// <param name="column">Excel に無かった列</param>
    /// <param name="s">設定</param>
    /// <param name="filters">使う抽出条件（TehaiRowFilters があればそれ）</param>
    private static bool CanBeMissing(string column, Settings s, List<RowFilter> filters) =>
        s.OutputColumns.Contains(column)
        && column != s.OrderNoColumn
        && column != s.OrderNameColumn
        && !filters.Any(f => f.Column == column)
        && (!s.KeyColumns.Contains(column) || s.KeyBlankValues.ContainsKey(column));

    /// <summary>
    /// オーダー1つ分の ⑤〜⑦。
    /// 分割CSV をオーダー別フォルダに作り、入荷予定ファイルにマージして、分割CSV を old フォルダへ移す。
    /// </summary>
    /// <param name="order">オーダー番号（前後の空白を除いたもの）</param>
    /// <param name="name">オーダー名（無ければ空文字）</param>
    /// <param name="part">このオーダーの行だけ、必要な列だけにした表</param>
    /// <param name="timestamp">分割CSV のファイル名に付ける日時</param>
    /// <param name="s">設定</param>
    /// <param name="enc">分割CSV の文字コード</param>
    /// <param name="ctx">実行全体で共有する情報</param>
    /// <param name="changes">この受信ファイルで行った変更の記録</param>
    private static void MergeOrder(string order, string name, Table part, string timestamp,
                                   Settings s, Encoding enc, RunContext ctx, FileChanges changes)
    {
        // ⑤ オーダー別フォルダ（オーダー番号：オーダー名）に移動する
        //    フォルダが無く、作らない設定（CreateOrderFolderIfMissing = false）のときは null なので、このオーダーは飛ばす
        string? folder = OrderFolders.Get(s, order, name, ctx, changes);
        if (folder == null) return;

        // 「今回分割ファイルを作ったフォルダ」として覚える（⑧ の完納処理で、ここに無いフォルダを完納にする）
        // 比べやすいよう絶対パス・末尾の \ なしにそろえる。この受信ファイルで初めて加えたものは、失敗したとき外せるよう記録する
        string fullFolder = Path.GetFullPath(folder).TrimEnd('\\', '/');
        if (ctx.ProcessedFolders.Add(fullFolder)) changes.AddedFolders.Add(fullFolder);

        // 分割CSV のファイル名（既定なら「{order}_{timestamp}.csv」）。
        // オーダー番号にファイル名に使えない文字があれば _ に置き換え、同じ名前のファイルがあれば _2, _3 … を付ける
        string splitName = FileUtil.SafeFileName(s.SplitFileNameFormat
            .Replace("{order}", FileUtil.SanitizeFileName(order))
            .Replace("{timestamp}", timestamp));
        string splitPath = FileUtil.UniquePath(Path.Combine(folder, splitName));
        CsvFile.Write(splitPath, part, enc);
        try
        {
            // ⑥ 入荷予定ファイルにマージする
            string planPath = Path.Combine(folder, s.PlanFileName);

            // エラーのときに元に戻せるよう、この受信ファイルで初めて触る入荷予定ファイルは変更前の中身を覚えておく
            // （無ければ null = この回で新しく作る）
            // 同じ受信ファイルで2回目に触るときは、1回目の前の状態を残したいので上書きしない
            if (!changes.PlanOriginals.ContainsKey(planPath))
                changes.PlanOriginals[planPath] = File.Exists(planPath) ? FileUtil.ReadAllBytesShared(planPath) : null;

            // 状態の列（新規・空・完納）は、この受信ファイルの内容だけで決める（受信ファイルが複数あっても、1つずつ判定する）
            // 手配情報（--tehai）のときは、入荷予定ファイルに無い行を追加するだけ（既にある行は変えない。手配の後で分納になることがあるため）
            var (added, updated) = PlanMerger.Merge(planPath, order, part, s, enc, changes, addOnly: ctx.TehaiMode);
            Log(ctx.TehaiMode
                ? $"オーダー {order}（手配情報）: 追加 {added} 行（完納）"
                : $"オーダー {order}: 追加 {added} 行 / 上書き {updated} 行");

            // ⑦ マージに使った新しいファイルをオールドフォルダに移動する
            //    （同じ名前のファイルがあれば _2, _3 … を付けて、上書きしない）
            //    OldFolder が絶対パスなら「OldFolder\オーダーフォルダ名\」、フォルダ名だけなら「オーダーフォルダ\OldFolder\」
            string oldFolder = Path.IsPathRooted(s.OldFolder)
                ? Path.Combine(s.OldFolder, Path.GetFileName(folder))
                : Path.Combine(folder, s.OldFolder);
            // 手配情報（--tehai）の分割CSV は old\手配 に分けて置く（再構成は old の直下だけを読むので、手配情報は取り込まない）
            if (ctx.TehaiMode) oldFolder = Path.Combine(oldFolder, TehaiOldFolderName);
            Directory.CreateDirectory(oldFolder);
            string movedTo = FileUtil.UniquePath(Path.Combine(oldFolder, Path.GetFileName(splitPath)));
            File.Move(splitPath, movedTo);
            changes.MovedSplitFiles.Add(movedTo);   // 失敗したときに消せるよう、移動先を記録する
        }
        catch
        {
            // 途中で失敗したら、オーダーフォルダに分割ファイルを残さない
            // （残すと、次の実行で取り込み直したときに同じ内容の分割ファイルが2つになる）
            try { if (File.Exists(splitPath)) File.Delete(splitPath); } catch { }
            throw;
        }
    }

    /// <summary>
    /// ⑧ 今回分割ファイルが作られなかったオーダーは、フォルダ名の前に完納の印（既定は【完納】）を付ける。
    /// </summary>
    /// <remarks>
    /// <para>次のときは、本当は来ているオーダーを完納にしてしまうおそれがあるので行わない</para>
    /// <list type="bullet">
    ///   <item>エラーがあった（失敗した受信ファイルに載っていたオーダーが、来なかったように見える）</item>
    ///   <item>分割ファイルが1件も作られなかった（受信ファイルが空、抽出条件に合う行が無い など。全オーダーが完納になってしまう）</item>
    /// </list>
    /// <para>設定の CompleteMissingOrders が false のとき、手配情報をマージ（--tehai）のときは何もしない。</para>
    /// </remarks>
    /// <param name="s">設定</param>
    /// <param name="ctx">実行全体で共有する情報（今回分割ファイルを作ったフォルダ）</param>
    /// <param name="errorCount">失敗した受信ファイルの数</param>
    /// <returns>フォルダ名を変更できなかった件数（行わなかったときは 0）</returns>
    private static int CompleteMissingOrders(Settings s, RunContext ctx, int errorCount)
    {
        if (!s.CompleteMissingOrders) return 0;
        if (ctx.TehaiMode)
        {
            // 手配情報は仮の入荷予定なので、フォルダの【完納】の付け外しは行わない
            Log("手配情報（--tehai）を読んだ回は、フォルダの【完納】の付け外しは行いません。");
            return 0;
        }
        if (errorCount > 0)
        {
            Log("[警告] エラーがあったため、分割ファイルが無かったオーダーの完納処理は行いません。");
            return 0;
        }
        if (ctx.ProcessedFolders.Count == 0)
        {
            Log("[警告] 分割ファイルが1件も作られなかったため、完納処理は行いません。受信ファイルの中身と抽出条件を確認してください。");
            return 0;
        }
        return OrderFolders.CompleteMissing(s, ctx.ProcessedFolders);
    }

    /// <summary>
    /// 処理が終わった受信ファイルを処理済フォルダへ移動する。
    /// </summary>
    /// <remarks>
    /// ファイル名に日時を付ける（例: 入荷.xlsx → 入荷_20261204_093000.xlsx）。
    /// 毎回同じ名前で届く受信ファイルでも、処理済フォルダで上書きせずに残すため。
    /// </remarks>
    private static void MoveToProcessed(string file, Settings s)
    {
        Directory.CreateDirectory(s.ProcessedFolder);
        string dest = Path.Combine(s.ProcessedFolder,
            $"{Path.GetFileNameWithoutExtension(file)}_{DateTime.Now:yyyyMMdd_HHmmss}{Path.GetExtension(file)}");
        File.Move(file, dest);
    }
}
