using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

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

    /// <summary>この受信ファイルで行った変更を元に戻す。全部戻せたら true</summary>
    public bool Rollback(RunContext ctx)
    {
        bool ok = true;
        foreach (var (plan, original) in PlanOriginals)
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
        foreach (var (plan, snapshot) in RunStateSnapshots)
        {
            if (snapshot == null) ctx.RunStates.Remove(plan);
            else ctx.RunStates[plan] = snapshot;
        }
        foreach (var folder in AddedFolders)
            ctx.ProcessedFolders.Remove(folder);
        foreach (var moved in MovedSplitFiles)
        {
            try { File.Delete(moved); } catch { /* 残っても取り込み直したときに _2 が付くだけ */ }
        }
        // この回のバックアップは、変更前と同じ内容なので消す（世代を無駄に使わないため）
        foreach (var backup in CreatedBackups)
        {
            try { File.Delete(backup); } catch { }
        }
        // この回で新しく作ったオーダー別フォルダは、中にファイルが残っていなければ消す
        // （残しておくと、次の実行でそのオーダーが来なかったときに【完納】が付いてしまう）
        foreach (var folder in CreatedFolders)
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

        if (ok && PlanOriginals.Count > 0)
            Log($"このファイルで変更した入荷予定ファイル {PlanOriginals.Count} 件を元に戻しました。次の実行で取り込み直します。");
        return ok;
    }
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
