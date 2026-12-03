using System.Text;
using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>
/// 入荷予定ファイル自動更新ツール。全体の流れ
///   ① 受信 Excel を読む → ② 必要な列 → ③ 必要な行 → ④ オーダー番号で分ける
///   → ⑤ オーダー別フォルダへ → ⑥ 入荷予定ファイルにマージ → ⑦ 分割CSVを old へ
///   → ⑧ 来なかったオーダーのフォルダに【完納】
/// 終了コード: 0 = 成功 / 1 = 一部失敗 / 2 = 設定エラーなど / 3 = 別の実行中
/// </summary>
internal static class Program
{
    private static int Main(string[] args)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        string settingsPath = args.Length > 0 ? args[0] : Path.Combine(AppContext.BaseDirectory, "settings.json");
        FileStream? runLock = null;

        try
        {
            var settings = LoadSettingsAndOpenLog(settingsPath);

            runLock = TryLockRun();
            if (runLock == null)
            {
                Log("[エラー] 別の ArrivalPlanMerger が実行中のため、何もせずに終了します。");
                return 3;
            }

            var excelFiles = ListInputFiles(settings);
            if (excelFiles.Count == 0)
            {
                Log("処理対象のExcelがありません。");
                return 0;
            }
            Log($"読み込む順番: {string.Join(" → ", excelFiles.Select(Path.GetFileName))}");

            var encoding = SettingsLoader.GetEncoding(settings.CsvEncoding);
            var ctx = new RunContext();
            int errorCount = 0;
            foreach (var file in excelFiles)
            {
                if (!ProcessFile(file, settings, encoding, ctx)) errorCount++;
            }

            int completeErrors = CompleteMissingOrders(settings, ctx, errorCount);

            Log($"完了: {excelFiles.Count - errorCount} 件成功 / {errorCount} 件失敗"
                + (completeErrors > 0 ? $" / 完納処理の失敗 {completeErrors} 件" : ""));
            return errorCount == 0 && completeErrors == 0 ? 0 : 1;
        }
        catch (Exception ex)
        {
            // 設定の誤りなどは原因だけ、それ以外は調査できるよう詳細も出す
            Log(ex is InvalidOperationException ? $"[致命的エラー] {ex.Message}" : $"[致命的エラー] {ex}");
            return 2;
        }
        finally
        {
            runLock?.Dispose();
            Logger.Close();
        }
    }

    /// <summary>設定を読み、ログを開く。設定が読めなかったときも既定値でログを開いてエラーを残す</summary>
    private static Settings LoadSettingsAndOpenLog(string settingsPath)
    {
        try
        {
            return SettingsLoader.Load(settingsPath);
        }
        finally
        {
            var logSettings = new Settings();
            try { logSettings = SettingsLoader.LoadRaw(settingsPath); } catch { }
            Logger.Open(logSettings.LogRetentionDays, logSettings.LogMaxSizeKB);
        }
    }

    /// <summary>
    /// 同時に2つ動くと、同じ入荷予定ファイルを同時に書き換えて壊すおそれがあるので、ロックを取る。
    /// 取れなければ null（ロックファイルは開いている間だけ有効。プロセスが落ちても OS が解放する）
    /// </summary>
    private static FileStream? TryLockRun()
    {
        try
        {
            return new FileStream(Path.Combine(AppContext.BaseDirectory, "logs", "ArrivalPlanMerger.lock"),
                FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
        }
        catch (IOException)
        {
            return null;
        }
    }

    /// <summary>
    /// 受信ファイルの一覧。ファイル名の順に並べる
    /// （数字は数値として比べる: 入荷2.xlsx → 入荷10.xlsx の順。エクスプローラーの「名前」順に近い並び）
    /// </summary>
    private static List<string> ListInputFiles(Settings s) =>
        Directory.GetFiles(s.InputFolder, "*.xlsx")
            .Where(f => !Path.GetFileName(f).StartsWith("~$")) // Excelが開いているときのロックファイルを除外
            .OrderBy(f => FileUtil.NaturalSortKey(Path.GetFileName(f)), StringComparer.OrdinalIgnoreCase)
            .ToList();

    /// <summary>
    /// 受信ファイル1つを処理する。成功したら true。
    /// 失敗したら、このファイルで行った変更を元に戻す（次の実行で取り込み直すため）
    /// </summary>
    private static bool ProcessFile(string file, Settings s, Encoding enc, RunContext ctx)
    {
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

    /// <summary>受信 Excel 1つ分の ①〜⑦</summary>
    private static void ProcessExcel(string excelPath, Settings s, Encoding enc, RunContext ctx, FileChanges changes)
    {
        Log($"--- {Path.GetFileName(excelPath)} ---");

        // ① Excel を読み込む
        var source = InputExcel.Read(excelPath, s.SheetName, s.HeaderRow);
        if (source.Header.Count == 0 && source.Rows.Count == 0)
        {
            Log("データがありません。");
            return;
        }

        // 必要な列がそろっているか、フォルダを作ったり名前を変えたりする前に確認する
        var needed = new List<string>(s.OutputColumns) { s.OrderNoColumn };
        if (!string.IsNullOrWhiteSpace(s.OrderNameColumn)) needed.Add(s.OrderNameColumn);
        needed.AddRange(s.RowFilters.Select(f => f.Column));
        var missingCols = needed.Distinct().Where(c => source.IndexOf(c) < 0).ToList();
        if (missingCols.Count > 0)
            throw new InvalidOperationException(
                $"Excelに列がありません: {string.Join(", ", missingCols)}（見出し行は {s.HeaderRow} 行目として読んでいます）");

        // ③ 必要な行だけ抜き出す（条件は元の全列で判定するので、残さない列でも絞り込める）
        var filtered = InputExcel.FilterRows(source, s.RowFilters);
        Log($"行の抽出: {source.Rows.Count} 行 → {filtered.Rows.Count} 行");

        // ④ オーダー番号でファイルを分ける（オーダー名は残さない列でも使えるよう、元の全列で分ける）
        //    Windows のフォルダ名と同じく、大文字・小文字は区別しない
        int orderIdx = filtered.IndexOf(s.OrderNoColumn);
        int nameIdx = string.IsNullOrWhiteSpace(s.OrderNameColumn) ? -1 : filtered.IndexOf(s.OrderNameColumn);
        var groups = filtered.Rows
            .Where(r => !string.IsNullOrWhiteSpace(r[orderIdx]))
            .GroupBy(r => r[orderIdx].Trim(), StringComparer.OrdinalIgnoreCase);

        string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
        foreach (var g in groups)
        {
            string name = nameIdx < 0 ? ""
                : g.Select(r => r[nameIdx].Trim()).FirstOrDefault(v => v.Length > 0) ?? "";

            var groupTable = new Table();
            groupTable.Header.AddRange(filtered.Header);
            groupTable.Rows.AddRange(g);

            // ② 必要な列だけに加工する
            var part = InputExcel.SelectColumns(groupTable, s.OutputColumns);

            MergeOrder(g.Key, name, part, timestamp, s, enc, ctx, changes);
        }
    }

    /// <summary>オーダー1つ分の ⑤〜⑦</summary>
    private static void MergeOrder(string order, string name, Table part, string timestamp,
                                   Settings s, Encoding enc, RunContext ctx, FileChanges changes)
    {
        // ⑤ オーダー別フォルダ（オーダー番号：オーダー名）に移動する
        string? folder = OrderFolders.Get(s, order, name, ctx, changes);
        if (folder == null) return;
        string fullFolder = Path.GetFullPath(folder).TrimEnd('\\', '/');
        if (ctx.ProcessedFolders.Add(fullFolder)) changes.AddedFolders.Add(fullFolder);

        string splitName = s.SplitFileNameFormat
            .Replace("{order}", FileUtil.SanitizeFileName(order))
            .Replace("{timestamp}", timestamp);
        string splitPath = FileUtil.UniquePath(Path.Combine(folder, splitName));
        CsvFile.Write(splitPath, part, enc);
        try
        {
            // ⑥ 入荷予定ファイルにマージする
            string planPath = Path.Combine(folder, s.PlanFileName);

            // エラーのときに元に戻せるよう、この受信ファイルで初めて触る入荷予定ファイルは変更前を覚えておく
            if (!changes.PlanOriginals.ContainsKey(planPath))
            {
                changes.PlanOriginals[planPath] = File.Exists(planPath) ? FileUtil.ReadAllBytesShared(planPath) : null;
                changes.RunStateSnapshots[planPath] = ctx.RunStates.TryGetValue(planPath, out var before) ? before.Clone() : null;
            }

            if (!ctx.RunStates.TryGetValue(planPath, out var run))
                ctx.RunStates[planPath] = run = new PlanRunState();
            var (added, updated) = PlanMerger.Merge(planPath, part, s, enc, run, changes);
            Log($"オーダー {order}: 追加 {added} 行 / 上書き {updated} 行");

            // ⑦ マージに使った新しいファイルをオールドフォルダに移動する
            //    （同じ名前のファイルがあれば _2, _3 … を付けて、上書きしない）
            string oldFolder = Path.IsPathRooted(s.OldFolder)
                ? Path.Combine(s.OldFolder, Path.GetFileName(folder))
                : Path.Combine(folder, s.OldFolder);
            Directory.CreateDirectory(oldFolder);
            string movedTo = FileUtil.UniquePath(Path.Combine(oldFolder, Path.GetFileName(splitPath)));
            File.Move(splitPath, movedTo);
            changes.MovedSplitFiles.Add(movedTo);
        }
        catch
        {
            // 途中で失敗したら、オーダーフォルダに分割ファイルを残さない
            try { if (File.Exists(splitPath)) File.Delete(splitPath); } catch { }
            throw;
        }
    }

    /// <summary>
    /// ⑧ 分割ファイルが作られなかったオーダーは、フォルダ名の前に完納の印を付ける。失敗した件数を返す。
    /// 次のときは、本当は来ているオーダーを完納にしてしまうおそれがあるので行わない
    ///   ・エラーがあった
    ///   ・分割ファイルが1件も作られなかった（受信ファイルが空、抽出条件に合う行が無い など）
    /// </summary>
    private static int CompleteMissingOrders(Settings s, RunContext ctx, int errorCount)
    {
        if (!s.CompleteMissingOrders) return 0;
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

    /// <summary>処理が終わった受信ファイルを処理済フォルダへ移動する（ファイル名に日時を付ける）</summary>
    private static void MoveToProcessed(string file, Settings s)
    {
        Directory.CreateDirectory(s.ProcessedFolder);
        string dest = Path.Combine(s.ProcessedFolder,
            $"{Path.GetFileNameWithoutExtension(file)}_{DateTime.Now:yyyyMMdd_HHmmss}{Path.GetExtension(file)}");
        File.Move(file, dest);
    }
}
