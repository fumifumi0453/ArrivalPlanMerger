using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace ArrivalPlanMerger;

/// <summary>設定ファイル(settings.json)の内容</summary>
public sealed class Settings
{
    /// <summary>処理対象のExcelを置くフォルダ</summary>
    public string InputFolder { get; set; } = "";
    /// <summary>処理が終わったExcelの移動先（必須。移動しないと次の実行で同じファイルを取り込み直してしまう）</summary>
    public string ProcessedFolder { get; set; } = "";
    /// <summary>読み込むシート名（空なら先頭シート）</summary>
    public string SheetName { get; set; } = "";
    /// <summary>見出し行の行番号（1始まり）</summary>
    public int HeaderRow { get; set; } = 1;

    /// <summary>CSVに残す列（この順番で出力）</summary>
    public List<string> OutputColumns { get; set; } = new();
    /// <summary>ファイル分割に使うオーダー番号の列名</summary>
    public string OrderNoColumn { get; set; } = "";
    /// <summary>オーダー名の列名（フォルダ名に使う。OutputColumns に無くてもよい。空ならオーダー番号だけ）</summary>
    public string OrderNameColumn { get; set; } = "";

    /// <summary>残す行の条件（すべて満たす行だけ残す。空なら全行）</summary>
    public List<RowFilter> RowFilters { get; set; } = new();

    /// <summary>オーダー別フォルダの親フォルダ</summary>
    public string OrderRootFolder { get; set; } = "";
    /// <summary>オーダー別フォルダが無いとき作るか（falseならスキップして警告）</summary>
    public bool CreateOrderFolderIfMissing { get; set; } = true;
    /// <summary>オーダー別フォルダ名の形式。{order} と {name} が使える</summary>
    public string OrderFolderNameFormat { get; set; } = "{order}：{name}";
    /// <summary>今回の実行で分割ファイルが作られなかったオーダーのフォルダ名の前に、完納の印を付けるか</summary>
    public bool CompleteMissingOrders { get; set; } = true;
    /// <summary>完納にしたフォルダ名の前に付ける文字</summary>
    public string CompletedFolderPrefix { get; set; } = "【完納】";
    /// <summary>分割CSVのファイル名。{order} と {timestamp} が使える</summary>
    public string SplitFileNameFormat { get; set; } = "{order}_{timestamp}.csv";
    /// <summary>マージに使った分割CSVの移動先。フォルダ名だけなら各オーダーフォルダの中、パス指定ならカレントフォルダ基準</summary>
    public string OldFolder { get; set; } = "old";

    /// <summary>各オーダーフォルダ内の入荷予定ファイル名（Excel）</summary>
    public string PlanFileName { get; set; } = "入荷予定.xlsx";
    /// <summary>入荷予定ファイルを新規作成するときのシート名</summary>
    public string PlanSheetName { get; set; } = "入荷予定";
    /// <summary>最終更新日の列名（無ければ最後の列に追加）</summary>
    public string LastUpdatedColumn { get; set; } = "最終更新日";
    /// <summary>最終更新日の書式</summary>
    public string LastUpdatedFormat { get; set; } = "yyyy/MM/dd HH:mm:ss";
    /// <summary>状態の列名（無ければ先頭の列に追加）</summary>
    public string StatusColumn { get; set; } = "状態";
    /// <summary>今回のマージで更新しなかった行の状態の列に入れる文字</summary>
    public string CompletedText { get; set; } = "完納";
    /// <summary>今回のマージで新しく追加した行の状態の列に入れる文字（後で上書きされたら消す）</summary>
    public string NewText { get; set; } = "新規";
    /// <summary>状態が「完納」の行の背景色（"#RRGGBB"。空なら色を付けない）</summary>
    public string UntouchedRowColor { get; set; } = "#D9D9D9";
    /// <summary>状態が「新規」の行の背景色（"#RRGGBB"。空なら色を付けない）</summary>
    public string AddedRowColor { get; set; } = "#FFFF00";
    /// <summary>同じ行とみなす列。空なら、入荷予定ファイルと新しいファイルの両方にある列すべてで判定</summary>
    public List<string> KeyColumns { get; set; } = new();

    /// <summary>CSVの文字コード（shift_jis / utf-8 / utf-8-bom）</summary>
    public string CsvEncoding { get; set; } = "shift_jis";
    /// <summary>ログの保存日数（これより古いログは削除。0 なら削除しない）</summary>
    public int LogRetentionDays { get; set; } = 30;
    /// <summary>1ファイルあたりのログの上限サイズ(KB)。超えたら _1, _2 … に切り替える（0 なら無制限）</summary>
    public int LogMaxSizeKB { get; set; } = 1024;

    /// <summary>入荷予定ファイルのバックアップを残す世代数（0 ならバックアップしない）</summary>
    public int BackupGenerations { get; set; } = 10;
    /// <summary>バックアップの保存先（各オーダーフォルダの中のフォルダ名）</summary>
    public string BackupFolder { get; set; } = "backup";
}

/// <summary>行の抽出条件</summary>
public sealed class RowFilter
{
    /// <summary>判定する列名（OutputColumns に無い列も指定可）</summary>
    public string Column { get; set; } = "";
    /// <summary>Equals / NotEquals / Contains / NotContains / In / NotIn / Empty / NotEmpty / Regex</summary>
    public string Operator { get; set; } = "Equals";
    /// <summary>比較する値（In / NotIn は Values を使う）</summary>
    public string Value { get; set; } = "";
    public List<string> Values { get; set; } = new();

    private const StringComparison IgnoreCase = StringComparison.OrdinalIgnoreCase;

    public bool IsMatch(string cell)
    {
        cell = (cell ?? "").Trim();
        return Operator.ToLowerInvariant() switch
        {
            // 大文字・小文字は区別しない
            "equals"      => string.Equals(cell, Value, IgnoreCase),
            "notequals"   => !string.Equals(cell, Value, IgnoreCase),
            "contains"    => cell.Contains(Value, IgnoreCase),
            "notcontains" => !cell.Contains(Value, IgnoreCase),
            "in"          => Values.Any(v => string.Equals(cell, v.Trim(), IgnoreCase)),
            "notin"       => !Values.Any(v => string.Equals(cell, v.Trim(), IgnoreCase)),
            "empty"       => cell.Length == 0,
            "notempty"    => cell.Length > 0,
            "regex"       => System.Text.RegularExpressions.Regex.IsMatch(cell, Value,
                                 System.Text.RegularExpressions.RegexOptions.IgnoreCase),
            _ => throw new InvalidOperationException($"RowFilters の Operator「{Operator}」は使えません。"),
        };
    }
}

/// <summary>1回の実行の中で、入荷予定ファイルごとに追加・上書きした行のキー</summary>
public sealed class PlanRunState
{
    public HashSet<string> Added { get; } = new(StringComparer.OrdinalIgnoreCase);
    public HashSet<string> Updated { get; } = new(StringComparer.OrdinalIgnoreCase);

    public PlanRunState Clone()
    {
        var c = new PlanRunState();
        c.Added.UnionWith(Added);
        c.Updated.UnionWith(Updated);
        return c;
    }
}

/// <summary>
/// 1つの受信ファイルで行った変更。途中でエラーになったら、これを使って元に戻す。
/// （元に戻さないと、次の実行で取り込み直したときに、今回追加した行が「上書き」と判定されて「新規」が消える）
/// </summary>
public sealed class FileChanges
{
    /// <summary>入荷予定ファイル → 変更前の中身（ファイルが無かったときは null）</summary>
    public Dictionary<string, byte[]?> PlanOriginals { get; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>入荷予定ファイル → この受信ファイルを処理する前の PlanRunState（無かったときは null）</summary>
    public Dictionary<string, PlanRunState?> RunStateSnapshots { get; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>この受信ファイルで初めて「今回分割ファイルを作った」に加えたオーダーフォルダ</summary>
    public List<string> AddedFolders { get; } = new();
    /// <summary>oldフォルダへ移動した分割CSV</summary>
    public List<string> MovedSplitFiles { get; } = new();
    /// <summary>この受信ファイルで作った入荷予定ファイルのバックアップ（元に戻すときは消す。成功したら古い世代を整理する）</summary>
    public List<string> CreatedBackups { get; } = new();
    /// <summary>この受信ファイルで新しく作ったオーダー別フォルダ（元に戻すとき、中にファイルが無ければ消す）</summary>
    public List<string> CreatedFolders { get; } = new();

    public bool IsEmpty => PlanOriginals.Count == 0 && AddedFolders.Count == 0 && MovedSplitFiles.Count == 0
                           && CreatedBackups.Count == 0 && CreatedFolders.Count == 0;
}

/// <summary>1回の実行全体で使う情報</summary>
public sealed class RunContext
{
    /// <summary>今回分割ファイルを作ったオーダー別フォルダ（完納処理の対象外にする）</summary>
    public HashSet<string> ProcessedFolders { get; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>入荷予定ファイルごとの、今回の実行で追加・上書きした行
    /// （同じオーダーが複数のExcelに載っていても、先に取り込んだ行を完納にしないため）</summary>
    public Dictionary<string, PlanRunState> RunStates { get; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>オーダー番号 → 今回の実行で使ったオーダー別フォルダ
    /// （受信ファイルごとにオーダー名が違っても、実行の途中でフォルダ名を変えないため）</summary>
    public Dictionary<string, string> OrderFolders { get; } = new(StringComparer.OrdinalIgnoreCase);
}

/// <summary>見出し付きの表データ</summary>
public sealed class Table
{
    public List<string> Header { get; } = new();
    public List<List<string>> Rows { get; } = new();
    /// <summary>読み込むときに飛ばした空行のシート上の行番号（入荷予定ファイルを読んだときだけ）</summary>
    public List<int> BlankSheetRows { get; } = new();

    public int IndexOf(string column) => Header.FindIndex(h => h == column);
}

internal static class Program
{
    private static StreamWriter? _log;

    private static int Main(string[] args)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        string settingsPath = args.Length > 0 ? args[0] : Path.Combine(AppContext.BaseDirectory, "settings.json");
        FileStream? runLock = null;

        try
        {
            Settings settings;
            try
            {
                settings = LoadSettings(settingsPath);
            }
            finally
            {
                // 設定が読めなかったときも既定値でログを開いてエラーを残す
                var logSettings = new Settings();
                try { logSettings = LoadSettingsRaw(settingsPath); } catch { }
                OpenLog(logSettings.LogRetentionDays, logSettings.LogMaxSizeKB);
            }
            var encoding = GetEncoding(settings.CsvEncoding);

            // 同時に2つ動くと、同じ入荷予定ファイルを同時に書き換えて壊すおそれがあるので、ロックを取る
            // （ロックファイルは開いている間だけ有効。プロセスが落ちても OS が解放する）
            try
            {
                runLock = new FileStream(Path.Combine(AppContext.BaseDirectory, "logs", "ArrivalPlanMerger.lock"),
                    FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
            }
            catch (IOException)
            {
                Log("[エラー] 別の ArrivalPlanMerger が実行中のため、何もせずに終了します。");
                return 3;
            }

            // 受信ファイルはファイル名の順に読み込む
            // 数字は数値として比べる（入荷2.xlsx → 入荷10.xlsx の順。エクスプローラーの「名前」順に近い並び）
            var excelFiles = Directory.GetFiles(settings.InputFolder, "*.xlsx")
                .Where(f => !Path.GetFileName(f).StartsWith("~$")) // Excelが開いているときのロックファイルを除外
                .OrderBy(f => NaturalSortKey(Path.GetFileName(f)), StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (excelFiles.Count == 0)
            {
                Log("処理対象のExcelがありません。");
                return 0;
            }
            Log($"読み込む順番: {string.Join(" → ", excelFiles.Select(Path.GetFileName))}");

            int errorCount = 0;
            var ctx = new RunContext();
            foreach (var file in excelFiles)
            {
                var changes = new FileChanges();
                try
                {
                    ProcessExcel(file, settings, encoding, ctx, changes);
                    MoveToProcessed(file, settings);
                    // 成功したので、バックアップの古い世代を整理する
                    // （失敗した回のバックアップで世代が埋まり、古い世代が消えないよう、整理は成功したときだけ行う）
                    PruneBackups(changes.CreatedBackups, settings);
                }
                catch (Exception ex)
                {
                    errorCount++;
                    Log($"[エラー] {Path.GetFileName(file)}: {ex.Message}");
                    // このファイルは処理済フォルダへ移動しないので、次の実行で取り込み直す。
                    // 途中までマージしていると、そのとき今回追加した行が「上書き」と判定されて「新規」が消えるので、元に戻す
                    if (!changes.IsEmpty && !Rollback(changes, ctx))
                        Log($"[警告] {Path.GetFileName(file)} の変更を一部元に戻せませんでした。"
                            + "次の実行で取り込み直すと、上のオーダーで今回追加した行の「新規」が消えることがあります。");
                }
            }

            // ⑧ 分割ファイルが作られなかったオーダーは、フォルダ名の前に完納の印を付ける
            //    次のときは、本当は来ているオーダーを完納にしてしまうおそれがあるので行わない
            //    ・エラーがあった
            //    ・分割ファイルが1件も作られなかった（受信ファイルが空、抽出条件に合う行が無い など）
            int completeErrors = 0;
            if (settings.CompleteMissingOrders)
            {
                if (errorCount > 0)
                    Log("[警告] エラーがあったため、分割ファイルが無かったオーダーの完納処理は行いません。");
                else if (ctx.ProcessedFolders.Count == 0)
                    Log("[警告] 分割ファイルが1件も作られなかったため、完納処理は行いません。受信ファイルの中身と抽出条件を確認してください。");
                else
                    completeErrors = CompleteMissingOrders(settings, ctx.ProcessedFolders);
            }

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
            _log?.Dispose();
        }
    }

    /// <summary>1つの受信ファイルで行った変更を元に戻す。全部戻せたら true</summary>
    private static bool Rollback(FileChanges ch, RunContext ctx)
    {
        bool ok = true;
        foreach (var (plan, original) in ch.PlanOriginals)
        {
            try
            {
                if (original != null)
                {
                    string tmp = plan + ".rollback.tmp";
                    File.WriteAllBytes(tmp, original);
                    File.Move(tmp, plan, overwrite: true);
                }
                else if (File.Exists(plan))
                {
                    File.Delete(plan);   // この受信ファイルで新しく作った入荷予定ファイル
                }
            }
            catch (Exception ex)
            {
                ok = false;
                Log($"[エラー] 入荷予定ファイルを元に戻せませんでした: {plan} ({ex.Message})");
            }
        }
        foreach (var (plan, snapshot) in ch.RunStateSnapshots)
        {
            if (snapshot == null) ctx.RunStates.Remove(plan);
            else ctx.RunStates[plan] = snapshot;
        }
        foreach (var folder in ch.AddedFolders)
            ctx.ProcessedFolders.Remove(folder);
        foreach (var moved in ch.MovedSplitFiles)
        {
            try { File.Delete(moved); } catch { /* 残っても取り込み直したときに _2 が付くだけ */ }
        }
        // この回のバックアップは、変更前と同じ内容なので消す（世代を無駄に使わないため）
        foreach (var backup in ch.CreatedBackups)
        {
            try { File.Delete(backup); } catch { }
        }
        // この回で新しく作ったオーダー別フォルダは、中にファイルが残っていなければ消す
        // （残しておくと、次の実行でそのオーダーが来なかったときに【完納】が付いてしまう）
        foreach (var folder in ch.CreatedFolders)
        {
            try
            {
                if (Directory.Exists(folder) && !Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories).Any())
                {
                    Directory.Delete(folder, recursive: true);
                    foreach (var key in ctx.OrderFolders
                                 .Where(kv => string.Equals(kv.Value, folder, StringComparison.OrdinalIgnoreCase))
                                 .Select(kv => kv.Key).ToList())
                        ctx.OrderFolders.Remove(key);
                }
            }
            catch { /* 消せなくても次の実行には影響しない */ }
        }

        if (ok && ch.PlanOriginals.Count > 0)
            Log($"このファイルで変更した入荷予定ファイル {ch.PlanOriginals.Count} 件を元に戻しました。次の実行で取り込み直します。");
        return ok;
    }

    // ---------------------------------------------------------------
    // 1ファイル分の処理
    // ---------------------------------------------------------------
    private static void ProcessExcel(string excelPath, Settings s, Encoding enc, RunContext ctx, FileChanges changes)
    {
        Log($"--- {Path.GetFileName(excelPath)} ---");

        // ① Excel を読み込む（CSV化）
        var source = ReadExcel(excelPath, s.SheetName, s.HeaderRow);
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

        // ② 必要な列だけに加工する
        // ③ 必要な行だけ抜き出す（条件は元の全列で判定するので、残さない列でも絞り込める）
        var filtered = FilterRows(source, s.RowFilters);
        Log($"行の抽出: {source.Rows.Count} 行 → {filtered.Rows.Count} 行");

        // ④ オーダー番号でファイルを分ける（オーダー名は残さない列でも使えるよう、元の全列で分ける）
        int orderIdx = filtered.IndexOf(s.OrderNoColumn);
        if (orderIdx < 0)
            throw new InvalidOperationException($"オーダー番号列「{s.OrderNoColumn}」がExcelに見つかりません。");
        int nameIdx = -1;
        if (!string.IsNullOrWhiteSpace(s.OrderNameColumn))
        {
            nameIdx = filtered.IndexOf(s.OrderNameColumn);
            if (nameIdx < 0)
                throw new InvalidOperationException($"オーダー名列「{s.OrderNameColumn}」がExcelに見つかりません。");
        }

        var groups = filtered.Rows
            .Where(r => !string.IsNullOrWhiteSpace(r[orderIdx]))
            .GroupBy(r => r[orderIdx].Trim(), StringComparer.OrdinalIgnoreCase); // Windowsのフォルダ名と同じく大文字・小文字を区別しない

        string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");

        foreach (var g in groups)
        {
            string order = g.Key;
            string name = nameIdx < 0 ? ""
                : g.Select(r => r[nameIdx].Trim()).FirstOrDefault(v => v.Length > 0) ?? "";

            // ⑤ オーダー別フォルダ（オーダー番号：オーダー名）に移動する
            string? folder = GetOrderFolder(s, order, name, ctx, changes);
            if (folder == null) continue;
            string fullFolder = Path.GetFullPath(folder).TrimEnd('\\', '/');
            if (ctx.ProcessedFolders.Add(fullFolder)) changes.AddedFolders.Add(fullFolder);

            var groupTable = new Table();
            groupTable.Header.AddRange(filtered.Header);
            groupTable.Rows.AddRange(g);
            var part = SelectColumns(groupTable, s.OutputColumns);

            string splitName = s.SplitFileNameFormat
                .Replace("{order}", SanitizeFileName(order))
                .Replace("{timestamp}", timestamp);
            string splitPath = UniquePath(Path.Combine(folder, splitName));
            WriteCsv(splitPath, part, enc);
            try
            {
                // ⑥ 入荷予定ファイルにマージする
                string planPath = Path.Combine(folder, s.PlanFileName);

                // エラーのときに元に戻せるよう、この受信ファイルで初めて触る入荷予定ファイルは変更前を覚えておく
                if (!changes.PlanOriginals.ContainsKey(planPath))
                {
                    changes.PlanOriginals[planPath] = File.Exists(planPath) ? ReadAllBytesShared(planPath) : null;
                    changes.RunStateSnapshots[planPath] = ctx.RunStates.TryGetValue(planPath, out var before) ? before.Clone() : null;
                }

                if (!ctx.RunStates.TryGetValue(planPath, out var run))
                    ctx.RunStates[planPath] = run = new PlanRunState();
                var (added, updated) = MergeIntoPlan(planPath, part, s, enc, run, changes);
                Log($"オーダー {order}: 追加 {added} 行 / 上書き {updated} 行");

                // ⑦ マージに使った新しいファイルをオールドフォルダに移動する
                //    （同じ名前のファイルがあれば _2, _3 … を付けて、上書きしない）
                string oldFolder = Path.IsPathRooted(s.OldFolder)
                    ? Path.Combine(s.OldFolder, Path.GetFileName(folder))
                    : Path.Combine(folder, s.OldFolder);
                Directory.CreateDirectory(oldFolder);
                string movedTo = UniquePath(Path.Combine(oldFolder, Path.GetFileName(splitPath)));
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
    }

    /// <summary>
    /// オーダー別フォルダを探す。無ければ作る。
    /// ・「オーダー番号：オーダー名」のフォルダがあればそれを使う
    /// ・オーダー名が違うフォルダや、以前の形式（「番号」だけ、「番号__名前」、「[番号]名前」）のフォルダがあれば、名前を付け直して使う
    /// </summary>
    private static string? GetOrderFolder(Settings s, string order, string name, RunContext ctx, FileChanges changes)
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

        var folder = FindOrCreateOrderFolder(s, order, desiredName, changes);
        if (folder != null) ctx.OrderFolders[order] = folder;
        return folder;
    }

    private static string OrderFolderName(Settings s, string order, string name) =>
        SanitizeFileName(s.OrderFolderNameFormat.Replace("{order}", order).Replace("{name}", name)).Trim();

    private static string? FindOrCreateOrderFolder(Settings s, string order, string desiredName, FileChanges changes)
    {
        string orderPart = SanitizeFileName(order);
        string desired = Path.Combine(s.OrderRootFolder, desiredName);
        if (Directory.Exists(desired)) return desired;

        // フォルダ名のうち、オーダー番号で決まる先頭部分（既定の形式なら「A1_2：」）
        // 区切りの「：」まで含めて比べるので、「A1：」と「A1_2：」を取り違えることはない
        int nameAt = s.OrderFolderNameFormat.IndexOf("{name}", StringComparison.Ordinal);
        string orderPrefix = nameAt >= 0
            ? SanitizeFileName(s.OrderFolderNameFormat.Substring(0, nameAt).Replace("{order}", order))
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

    // ---------------------------------------------------------------
    // ⑧ 分割ファイルが作られなかったオーダーは、フォルダ名の前に「完納」を付ける
    //    （フォルダの中のファイルは操作しない）
    // ---------------------------------------------------------------
    /// <returns>フォルダ名を変更できなかった件数</returns>
    private static int CompleteMissingOrders(Settings s, HashSet<string> processedFolders)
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

    // ---------------------------------------------------------------
    // Excel 読み込み
    // ---------------------------------------------------------------
    private static Table ReadExcel(string path, string sheetName, int headerRow)
    {
        // Excelで開いたままでも読めるように共有モードで開く
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var wb = new XLWorkbook(fs);
        var ws = string.IsNullOrWhiteSpace(sheetName) ? wb.Worksheet(1) : wb.Worksheet(sheetName);

        var table = new Table();
        var used = ws.RangeUsed();
        if (used == null) return table;

        int lastCol = used.LastColumn().ColumnNumber();
        int lastRow = used.LastRow().RowNumber();

        for (int c = 1; c <= lastCol; c++)
            table.Header.Add(ws.Cell(headerRow, c).GetFormattedString().Trim());

        for (int r = headerRow + 1; r <= lastRow; r++)
        {
            var row = new List<string>(lastCol);
            for (int c = 1; c <= lastCol; c++)
                row.Add(ws.Cell(r, c).GetFormattedString()); // 画面に見えている表示形式のまま取得
            if (row.All(string.IsNullOrWhiteSpace)) continue; // 空行は無視
            table.Rows.Add(row);
        }
        return table;
    }

    private static Table FilterRows(Table src, List<RowFilter> filters)
    {
        if (filters.Count == 0) return src;

        var idx = filters.Select(f =>
        {
            int i = src.IndexOf(f.Column);
            if (i < 0) throw new InvalidOperationException($"抽出条件の列「{f.Column}」がExcelに見つかりません。");
            return i;
        }).ToArray();

        var dst = new Table();
        dst.Header.AddRange(src.Header);
        foreach (var row in src.Rows)
        {
            bool ok = true;
            for (int k = 0; k < filters.Count && ok; k++)
                ok = filters[k].IsMatch(idx[k] < row.Count ? row[idx[k]] : "");
            if (ok) dst.Rows.Add(row);
        }
        return dst;
    }

    private static Table SelectColumns(Table src, List<string> columns)
    {
        var indexes = new List<int>();
        foreach (var col in columns)
        {
            int idx = src.IndexOf(col);
            if (idx < 0) throw new InvalidOperationException($"Excelに列「{col}」が見つかりません。");
            indexes.Add(idx);
        }

        var dst = new Table();
        dst.Header.AddRange(columns);
        foreach (var row in src.Rows)
            dst.Rows.Add(indexes.Select(i => i < row.Count ? row[i] : "").ToList());
        return dst;
    }

    // ---------------------------------------------------------------
    // マージ: 同じキーの行は上書き、無ければ末尾に追加
    // ---------------------------------------------------------------
    private static (int added, int updated) MergeIntoPlan(string planPath, Table incoming, Settings s, Encoding enc,
                                                          PlanRunState run, FileChanges changes)
    {
        Table plan;
        string csvPath = Path.ChangeExtension(planPath, ".csv");
        if (File.Exists(planPath))
        {
            plan = ReadPlanXlsx(planPath, s);
            string? backup = BackupPlan(planPath, s);
            if (backup != null) changes.CreatedBackups.Add(backup);
        }
        else if (File.Exists(csvPath))
        {
            // 以前の CSV 版の入荷予定ファイルがあれば、その内容を引き継いで Excel にする
            plan = ReadCsv(csvPath, enc);
            Log($"CSV の入荷予定ファイルを Excel に移行: {csvPath} → {planPath}");
        }
        else
        {
            plan = new Table();
            plan.Header.AddRange(incoming.Header);
            Log($"入荷予定ファイルが無いため新規作成: {planPath}");
        }

        // 空のファイルなら新しいファイルの列で作る
        if (plan.Header.Count == 0)
            plan.Header.AddRange(incoming.Header);

        // 状態の列（今回更新しなかった行に「完納」を入れる）が無ければ先頭の列に追加する
        string statusCol = s.StatusColumn;
        bool statusInserted = false;
        if (plan.IndexOf(statusCol) < 0)
        {
            plan.Header.Insert(0, statusCol);
            foreach (var r in plan.Rows) r.Insert(0, "");
            statusInserted = true;
        }
        int statusIdx = plan.IndexOf(statusCol);

        // 最終更新日の列が無ければ最後の列に追加する
        string lastUpdatedCol = s.LastUpdatedColumn;
        bool lastUpdatedInserted = false;
        if (plan.IndexOf(lastUpdatedCol) < 0)
        {
            plan.Header.Add(lastUpdatedCol);
            lastUpdatedInserted = true;
        }
        int lastUpdatedIdx = plan.IndexOf(lastUpdatedCol);

        foreach (var r in plan.Rows)
            while (r.Count < plan.Header.Count) r.Add("");

        // 入荷予定ファイルの列順に合わせるための対応表（最終更新日・状態は取り込み対象外）
        var map = plan.Header.Select((h, i) =>
            i == lastUpdatedIdx || i == statusIdx ? -1 : incoming.IndexOf(h)).ToArray();
        var missing = incoming.Header.Where(h => plan.IndexOf(h) < 0).ToList();
        if (missing.Count > 0)
            Log($"[警告] 入荷予定ファイルに無い列は取り込みません: {string.Join(", ", missing)}");

        // キー列。KeyColumns が空なら、入荷予定ファイルと新しいファイルの両方にある列すべて
        var keyCols = s.KeyColumns.Count > 0
            ? s.KeyColumns
            : plan.Header.Where((h, i) => map[i] >= 0).ToList();
        if (keyCols.Count == 0)
            throw new InvalidOperationException($"入荷予定ファイルと新しいファイルに共通の列がありません: {planPath}");
        var keyIdx = keyCols.Select(k =>
        {
            int i = plan.IndexOf(k);
            if (i < 0) throw new InvalidOperationException($"入荷予定ファイルにキー列「{k}」がありません: {planPath}");
            return i;
        }).ToArray();

        string KeyOf(List<string> row) =>
            string.Join("\u001F", keyIdx.Select(i => i < row.Count ? row[i].Trim() : ""));

        // キーが空の行（例: 品番が空）は、どれも同じキーになって1行にまとめられてしまうので、照合に使わない
        //   KeyColumns を指定したとき : キー列のどれか1つでも空なら「キーが空」
        //   KeyColumns が空のとき     : 共通の列がすべて空なら「キーが空」
        bool keyColumnsGiven = s.KeyColumns.Count > 0;
        bool IsKeyEmpty(List<string> row) => keyColumnsGiven
            ? keyIdx.Any(i => i >= row.Count || string.IsNullOrWhiteSpace(row[i]))
            : keyIdx.All(i => i >= row.Count || string.IsNullOrWhiteSpace(row[i]));

        // 既存行のキー → 行番号（同じキーの行が複数あれば全部。大文字・小文字は区別しない）
        var index = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
        int emptyKeyRows = 0;
        for (int i = 0; i < plan.Rows.Count; i++)
        {
            if (IsKeyEmpty(plan.Rows[i])) { emptyKeyRows++; continue; }
            string k = KeyOf(plan.Rows[i]);
            if (!index.TryGetValue(k, out var list)) index[k] = list = new List<int>();
            list.Add(i);
        }
        int dupKeys = index.Values.Count(v => v.Count > 1);
        if (dupKeys > 0)
            Log($"[警告] 入荷予定ファイルに同じキーの行があります（{dupKeys} 件）。同じキーの行はすべて上書きします: {planPath}");
        if (emptyKeyRows > 0)
            Log($"[警告] 入荷予定ファイルにキー列（{string.Join("・", keyCols)}）が空の行があります（{emptyKeyRows} 行）。"
                + $"これらの行は上書きしません: {planPath}");

        string now = DateTime.Now.ToString(s.LastUpdatedFormat);
        int added = 0, updated = 0, skippedEmptyKey = 0;
        foreach (var inRow in incoming.Rows)
        {
            var row = map.Select(m => m >= 0 ? inRow[m] : "").ToList();
            if (IsKeyEmpty(row)) { skippedEmptyKey++; continue; }
            string key = KeyOf(row);

            if (index.TryGetValue(key, out var targets))
            {
                // 内容が同じでも上書きし、最終更新日を更新する
                // 新しいファイルに無い列（状態・最終更新日・手で追加した列）は元の値を残す
                foreach (int t in targets)
                {
                    var old = plan.Rows[t];
                    var newRow = new List<string>(row);
                    for (int c = 0; c < newRow.Count; c++)
                        if (map[c] < 0) newRow[c] = old[c];
                    newRow[lastUpdatedIdx] = now;
                    plan.Rows[t] = newRow;
                }
                // 同じ実行の中で先に追加した行は「追加」のまま（黄色を消さない）
                if (!run.Added.Contains(key)) run.Updated.Add(key);
                updated++;
            }
            else
            {
                row[lastUpdatedIdx] = now;
                plan.Rows.Add(row);
                index[key] = new List<int> { plan.Rows.Count - 1 };
                run.Added.Add(key);
                added++;
            }
        }
        if (skippedEmptyKey > 0)
            Log($"[警告] キー列（{string.Join("・", keyCols)}）が空の行は取り込みません: {skippedEmptyKey} 行");

        // 状態の列（この実行の中で先に取り込んだ別のExcelの分も含めて判定する）
        //   追加した行       → 「新規」
        //   上書きした行     → 空（「新規」も消す）
        //   更新しなかった行 → 「完納」
        for (int i = 0; i < plan.Rows.Count; i++)
        {
            string k = IsKeyEmpty(plan.Rows[i]) ? "" : KeyOf(plan.Rows[i]);
            plan.Rows[i][statusIdx] =
                k.Length > 0 && run.Added.Contains(k) ? s.NewText
                : k.Length > 0 && run.Updated.Contains(k) ? ""
                : s.CompletedText;
        }


        WritePlanXlsx(planPath, plan, s, statusIdx, statusInserted, lastUpdatedInserted ? lastUpdatedIdx : -1);
        return (added, updated);
    }

    /// <summary>
    /// 入荷予定ファイルを日時付きでバックアップする。作ったファイルのパスを返す（バックアップしないときは null）。
    /// 古い世代の整理は、受信ファイルの処理が成功したときに PruneBackups で行う
    /// </summary>
    private static string? BackupPlan(string planPath, Settings s)
    {
        if (s.BackupGenerations <= 0) return null;

        string dir = Path.Combine(Path.GetDirectoryName(planPath)!, s.BackupFolder);
        Directory.CreateDirectory(dir);
        string baseName = Path.GetFileNameWithoutExtension(planPath);
        string ext = Path.GetExtension(planPath);
        string dest = UniquePath(Path.Combine(dir, $"{baseName}_{DateTime.Now:yyyyMMdd_HHmmss}{ext}"));
        File.Copy(planPath, dest);
        return dest;
    }

    /// <summary>バックアップの古い世代を整理する。ファイル名の日時順で新しいものから世代数だけ残す</summary>
    private static void PruneBackups(IEnumerable<string> createdBackups, Settings s)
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

    /// <summary>同じ名前のファイルがあれば _2, _3 … を付けた名前を返す</summary>
    private static string UniquePath(string path)
    {
        if (!File.Exists(path)) return path;
        string dir = Path.GetDirectoryName(path)!;
        string name = Path.GetFileNameWithoutExtension(path);
        string ext = Path.GetExtension(path);
        for (int n = 2; ; n++)
        {
            string p = Path.Combine(dir, $"{name}_{n}{ext}");
            if (!File.Exists(p)) return p;
        }
    }

    // ---------------------------------------------------------------
    // 入荷予定ファイル（Excel）の読み書き
    // ---------------------------------------------------------------
    private static Table ReadPlanXlsx(string path, Settings s)
    {
        var table = new Table();
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var wb = new XLWorkbook(fs);
        var ws = GetPlanSheet(wb, s);

        var lastCell = ws.LastCellUsed();
        if (lastCell == null) return table;
        int lastCol = ws.Row(1).LastCellUsed()?.Address.ColumnNumber ?? 0;
        int lastRow = lastCell.Address.RowNumber;

        // 1行目が空なのにデータがあるときは止める
        // （そのまま進むと、全行を空行とみなして削除してしまう）
        if (lastCol == 0)
            throw new InvalidOperationException(
                $"入荷予定ファイルのシート「{ws.Name}」の1行目（見出し行）が空です。1行目に見出しを入れてください: {path}");

        for (int c = 1; c <= lastCol; c++)
            table.Header.Add(ws.Cell(1, c).GetFormattedString().Trim());

        for (int r = 2; r <= lastRow; r++)
        {
            var row = new List<string>(lastCol);
            for (int c = 1; c <= lastCol; c++)
                row.Add(ws.Cell(r, c).GetFormattedString());
            if (row.All(string.IsNullOrWhiteSpace)) { table.BlankSheetRows.Add(r); continue; }
            table.Rows.Add(row);
        }
        return table;
    }

    /// <param name="statusInserted">状態の列を今回先頭に追加したか（既存ファイルなら列ごと挿入して書式もずらす）</param>
    /// <param name="insertedLastUpdatedIdx">最終更新日の列を今回追加したときはその位置（0始まり）、追加していなければ -1</param>
    private static void WritePlanXlsx(string path, Table table, Settings s, int statusIdx, bool statusInserted,
                                      int insertedLastUpdatedIdx)
    {
        string sheetName = s.PlanSheetName;
        // 既存ファイルがあれば開いて値だけ書き換える（列幅や色などの書式は残る）
        bool isNew = !File.Exists(path);
        using var wb = isNew ? new XLWorkbook() : OpenWorkbook(path);
        var ws = isNew ? wb.Worksheets.Add(sheetName) : GetPlanSheet(wb, s);

        int cols = table.Header.Count;
        int rows = table.Rows.Count + 1;

        if (!isNew)
        {
            // 読み込むときに飛ばした空行を、シートからも行ごと削除する
            // （詰めて書くだけだと、見出しより右の列に手で書いたメモがデータとずれるため）
            foreach (int r in table.BlankSheetRows.OrderByDescending(r => r))
                ws.Row(r).Delete();

            // 状態の列を今回追加したときは、シートにも列ごと挿入する（列幅などの書式もデータと一緒にずらす）
            if (statusInserted && statusIdx == 0)
                ws.Column(1).InsertColumnsBefore(1);

            // 最終更新日の列を今回追加したときも、列ごと挿入する（見出しのすぐ右に手で書いたメモの列を上書きしないため）
            if (insertedLastUpdatedIdx >= 0)
                ws.Column(insertedLastUpdatedIdx + 1).InsertColumnsBefore(1);
        }

        // 書き込む前の最終行（元の最終行より下に古い行が残らないよう後で消す）
        int oldLastRow = isNew ? 0 : (ws.LastRowUsed()?.RowNumber() ?? 0);

        // 先頭の 0 が消えたり日付に化けたりしないよう、すべて文字列で書く
        ws.Range(1, 1, rows, cols).Style.NumberFormat.Format = "@";

        for (int c = 0; c < cols; c++)
            ws.Cell(1, c + 1).Value = table.Header[c];
        for (int r = 0; r < table.Rows.Count; r++)
        {
            var row = table.Rows[r];
            for (int c = 0; c < cols; c++)
                ws.Cell(r + 2, c + 1).Value = c < row.Count ? row[c] : "";
        }

        // 書き込んだ範囲より下に残っている古い行を削除する
        if (oldLastRow > rows)
            ws.Rows(rows + 1, oldLastRow).Delete();

        // 行の背景色は状態の列で決める: 「新規」= 黄色 / 「完納」= グレー / それ以外 = 色なし
        XLColor ToColor(string html) =>
            string.IsNullOrWhiteSpace(html) ? XLColor.NoColor : XLColor.FromHtml(html);
        var newColor = ToColor(s.AddedRowColor);
        var completedColor = ToColor(s.UntouchedRowColor);
        for (int r = 0; r < table.Rows.Count; r++)
        {
            string status = statusIdx < table.Rows[r].Count ? table.Rows[r][statusIdx] : "";
            ws.Range(r + 2, 1, r + 2, cols).Style.Fill.BackgroundColor =
                status == s.NewText ? newColor
                : status == s.CompletedText ? completedColor
                : XLColor.NoColor;
        }

        if (isNew)
        {
            ws.Row(1).Style.Font.Bold = true;
            ws.SheetView.FreezeRows(1);
            ws.Columns(1, cols).AdjustToContents();
        }

        // 一時ファイルに保存してから置き換える（途中で落ちても元ファイルが壊れない）
        string tmp = path + ".tmp.xlsx";
        wb.SaveAs(tmp);
        File.Move(tmp, path, overwrite: true);
    }

    /// <summary>
    /// 入荷予定の表のシート。PlanSheetName と同じ名前のシートがあればそれ、無ければ先頭のシート。
    /// （Excel で「シートの挿入」をすると新しいシートは左側に入るので、先頭のシートとは限らない）
    /// </summary>
    private static IXLWorksheet GetPlanSheet(XLWorkbook wb, Settings s) =>
        !string.IsNullOrWhiteSpace(s.PlanSheetName) && wb.Worksheets.TryGetWorksheet(s.PlanSheetName, out var named)
            ? named
            : wb.Worksheet(1);

    /// <summary>Excel で開いていても読めるように共有モードで全体を読む</summary>
    private static byte[] ReadAllBytesShared(string path)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var ms = new MemoryStream();
        fs.CopyTo(ms);
        return ms.ToArray();
    }

    private static XLWorkbook OpenWorkbook(string path)
    {
        // using で FileStream を閉じると保存できなくなるため、メモリに読み込んでから開く
        var ms = new MemoryStream(File.ReadAllBytes(path));
        return new XLWorkbook(ms);
    }

    // ---------------------------------------------------------------
    // CSV 読み書き（ダブルクォート・改行入りセル対応）
    // ---------------------------------------------------------------
    private static Table ReadCsv(string path, Encoding enc)
    {
        var table = new Table();
        string text;
        using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var sr = new StreamReader(fs, enc, detectEncodingFromByteOrderMarks: true))
            text = sr.ReadToEnd();

        var records = ParseCsv(text);
        if (records.Count == 0) return table;

        table.Header.AddRange(records[0].Select(h => h.Trim()));
        foreach (var rec in records.Skip(1))
        {
            if (rec.All(string.IsNullOrWhiteSpace)) continue;
            while (rec.Count < table.Header.Count) rec.Add("");
            table.Rows.Add(rec);
        }
        return table;
    }

    private static List<List<string>> ParseCsv(string text)
    {
        var result = new List<List<string>>();
        var row = new List<string>();
        var field = new StringBuilder();
        bool inQuotes = false;

        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    if (i + 1 < text.Length && text[i + 1] == '"') { field.Append('"'); i++; }
                    else inQuotes = false;
                }
                else field.Append(ch);
            }
            else
            {
                switch (ch)
                {
                    case '"': inQuotes = true; break;
                    case ',': row.Add(field.ToString()); field.Clear(); break;
                    case '\r': break;
                    case '\n':
                        row.Add(field.ToString()); field.Clear();
                        result.Add(row); row = new List<string>();
                        break;
                    default: field.Append(ch); break;
                }
            }
        }
        if (field.Length > 0 || row.Count > 0)
        {
            row.Add(field.ToString());
            result.Add(row);
        }
        return result;
    }

    private static void WriteCsv(string path, Table table, Encoding enc)
    {
        // 一時ファイルに書いてから置き換える（途中で落ちても元ファイルが壊れない）
        string tmp = path + ".tmp";
        using (var sw = new StreamWriter(tmp, false, enc) { NewLine = "\r\n" })
        {
            sw.WriteLine(string.Join(",", table.Header.Select(Escape)));
            foreach (var row in table.Rows)
                sw.WriteLine(string.Join(",", row.Select(Escape)));
        }
        File.Move(tmp, path, overwrite: true);
    }

    private static string Escape(string v)
    {
        if (v.IndexOfAny(new[] { ',', '"', '\r', '\n' }) < 0) return v;
        return "\"" + v.Replace("\"", "\"\"") + "\"";
    }

    // ---------------------------------------------------------------
    // その他
    // ---------------------------------------------------------------
    private static void MoveToProcessed(string file, Settings s)
    {
        Directory.CreateDirectory(s.ProcessedFolder);
        string dest = Path.Combine(s.ProcessedFolder,
            $"{Path.GetFileNameWithoutExtension(file)}_{DateTime.Now:yyyyMMdd_HHmmss}{Path.GetExtension(file)}");
        File.Move(file, dest);
    }

    private static Settings LoadSettingsRaw(string path)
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

    private static Settings LoadSettings(string path)
    {
        var s = LoadSettingsRaw(path);
        ValidateSettings(s);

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
    private static void ValidateSettings(Settings s)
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

    private static Encoding GetEncoding(string name) => name.ToLowerInvariant() switch
    {
        "utf-8" or "utf8" => new UTF8Encoding(false),
        "utf-8-bom" or "utf8bom" => new UTF8Encoding(true),
        _ => Encoding.GetEncoding(name),
    };

    /// <summary>
    /// 名前順に並べるためのキー。半角数字の並びを20桁にそろえて、数値として比べられるようにする
    /// （例: "入荷2" → "入荷00000000000000000002"、"入荷10" → "入荷00000000000000000010"）
    /// 大文字・小文字を区別しない文字コード順（PowerShell版と同じ並び）
    /// </summary>
    private static string NaturalSortKey(string name) =>
        Regex.Replace(name, "[0-9]+", m => m.Value.PadLeft(20, '0'));

    private static string SanitizeFileName(string name)
    {
        foreach (var c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
        return name;
    }

    // ログを開く前に出したメッセージ（開いたときにまとめて書く）
    private static readonly List<string> _pendingLog = new();

    private static void Log(string message)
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
    private static void OpenLog(int retentionDays, int maxSizeKB)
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
}
