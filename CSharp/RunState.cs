using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>
/// 1つの受信ファイルを処理する間に行った変更の記録。途中でエラーになったら、これを使って元に戻す。
/// </summary>
/// <remarks>
/// <para>エラーになった受信ファイルは処理済フォルダへ移動しないので、次の実行でもう一度取り込む。
/// このとき、途中までマージした入荷予定ファイルをそのままにしておくと、
/// 今回追加した行がもう入荷予定ファイルにあるので、次の実行では「上書き」と判定されて「新規」が消えてしまう。
/// そのため、受信ファイル単位で「全部できたか、何もしなかったか」のどちらかにそろえる。</para>
/// <para>元に戻さないもの: オーダーフォルダの名前の付け直し（次の実行でも同じ名前になるので影響がない）。</para>
/// </remarks>
public sealed class FileChanges
{
    /// <summary>
    /// 入荷予定ファイルのパス → 変更する前のファイルの中身（バイト列）。
    /// この受信ファイルで初めて触る前に記録する。ファイルが無かったとき（この回で新しく作るとき）は null。
    /// </summary>
    public Dictionary<string, byte[]?> PlanOriginals { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// この受信ファイルで初めて <see cref="RunContext.ProcessedFolders"/>（今回分割ファイルを作ったフォルダ）に加えたフォルダ。
    /// 元に戻すときは、そこから外す。
    /// </summary>
    public List<string> AddedFolders { get; } = new();

    /// <summary>old フォルダへ移動した分割CSV（移動先のパス）。元に戻すときは消す。</summary>
    public List<string> MovedSplitFiles { get; } = new();

    /// <summary>
    /// この受信ファイルで作った入荷予定ファイルのバックアップ。
    /// 元に戻すときは消す（変更前と同じ内容なので、残すと世代を無駄に使う）。
    /// 成功したときは、これらのバックアップのフォルダで古い世代を整理する。
    /// </summary>
    public List<string> CreatedBackups { get; } = new();

    /// <summary>この受信ファイルで新しく作ったオーダー別フォルダ。元に戻すとき、中にファイルが1つも無ければ消す。</summary>
    public List<string> CreatedFolders { get; } = new();

    /// <summary>まだ何も変更していないか（元に戻す必要が無いか）。</summary>
    public bool IsEmpty => PlanOriginals.Count == 0 && AddedFolders.Count == 0 && MovedSplitFiles.Count == 0
                           && CreatedBackups.Count == 0 && CreatedFolders.Count == 0;

    /// <summary>この受信ファイルで行った変更を元に戻す。</summary>
    /// <param name="ctx">実行全体の情報。今回分割ファイルを作ったフォルダを、この受信ファイルの前の状態に戻す。</param>
    /// <returns>
    /// 入荷予定ファイルを全部元に戻せたら true。
    /// 1つでも戻せなかったら false（例: 入荷予定ファイルを Excel で開いたままで、上書きできなかった）。
    /// </returns>
    public bool Rollback(RunContext ctx)
    {
        bool ok = true;

        // 入荷予定ファイルを変更前の中身に戻す
        // 一時ファイルに書いてから置き換えるので、途中で失敗しても入荷予定ファイルが壊れない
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

        // 「今回分割ファイルを作ったフォルダ」から外す（エラーがあった回は完納処理をしないが、念のため正しい状態にしておく）
        foreach (var folder in AddedFolders)
            ctx.ProcessedFolders.Remove(folder);

        // old フォルダへ移した分割CSVは消す（次の実行で取り込み直すときに、また作られる）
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
        // old・backup などの空のサブフォルダは残っていてもよいので、ファイルがあるかだけを見る
        foreach (var folder in CreatedFolders)
        {
            try
            {
                if (Directory.Exists(folder) && !Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories).Any())
                {
                    Directory.Delete(folder, recursive: true);
                    // 消したフォルダを「このオーダーのフォルダ」として覚えていたら忘れる（同じ実行の後のファイルで作り直せるように）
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

/// <summary>
/// 1回の実行全体（受信ファイルすべて）で共有する情報。受信ファイルをまたいで覚えておく必要があるものをまとめる。
/// </summary>
public sealed class RunContext
{
    /// <summary>
    /// 受信 Excel に出力列（OutputColumns）が無くても取り込むか（引数 --allow-missing-columns）。
    /// </summary>
    /// <remarks>
    /// <para>true のとき、受信 Excel に無い列は分割CSV に入れず、入荷予定ファイルではその列を前の値のままにする
    /// （上書きした行も、その列は変えない。新しく追加した行は空。新しく作る入荷予定ファイルには、OutputColumns の列をすべて作る）。
    /// 空で上書きすると、入荷予定ファイルの値が消えてしまうため。</para>
    /// <para>例: 分納回数の列が無い受信ファイルは、分納回数が空白（KeyBlankValues の「1」）として照合する。</para>
    /// <para>次の列は true でも必要（無ければ今までどおりエラー）。</para>
    /// <list type="bullet">
    ///   <item>オーダー番号の列（OrderNoColumn）: ファイルを分けられないため</item>
    ///   <item>KeyBlankValues を決めていないキー列（例: 品番）: どの行も照合できず、入荷予定ファイルの全行が「完納」になってしまうため</item>
    ///   <item>オーダー名の列（OrderNameColumn）: フォルダ名からオーダー名が消えてしまうため</item>
    ///   <item>抽出条件（RowFilters）の列: 取り込まないはずの行まで取り込んでしまうため</item>
    /// </list>
    /// <para>settings.json ではなく引数にしているのは、列が足りない受信ファイルが来たときだけ、その回に限って使うため。</para>
    /// </remarks>
    public bool AllowMissingColumns { get; init; }

    /// <summary>
    /// 今回の実行で分割ファイルを作ったオーダー別フォルダ（絶対パス、末尾の \ なし）。
    /// 最後の完納処理で、ここに無いフォルダに完納の印を付ける。
    /// </summary>
    public HashSet<string> ProcessedFolders { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// オーダー番号 → 今回の実行で使ったオーダー別フォルダ。
    /// 受信 Excel ごとにオーダー名が違っても、実行の途中でフォルダ名を変えないために使う
    /// （1回の実行の中でフォルダ名が何度も変わらないように。名前は次の実行で、そのときのオーダー名に付け直す）。
    /// </summary>
    public Dictionary<string, string> OrderFolders { get; } = new(StringComparer.OrdinalIgnoreCase);
}
