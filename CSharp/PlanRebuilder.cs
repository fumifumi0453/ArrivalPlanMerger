using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>
/// 入荷予定ファイルの再構成。各オーダーフォルダの old にある分割CSV（今までに取り込んだもの）を、
/// 古い順に今の仕様で取り込み直して、入荷予定ファイルを作り直す。
/// </summary>
/// <remarks>
/// <para>起動のしかた: <c>ArrivalPlanMerger.exe --rebuild</c>（全オーダー）、<c>ArrivalPlanMerger.exe --rebuild A1 B2</c>（指定したオーダーだけ）。
/// 受信フォルダは見ない（受信ファイルの取り込みと完納処理は行わない）。</para>
/// <para>使いどころ: 以前の版で取り込んだせいで、入荷予定ファイルに重複した行や古い形の値（「1.」、米国形式の日付など）が
/// 残ってしまったとき、今の仕様で取り込み直した状態にそろえる。</para>
/// <para>オーダーフォルダ1つずつの流れ</para>
/// <list type="number">
///   <item>old の分割CSV を、ファイル名の日時（{order}_yyyyMMdd_HHmmss.csv）の古い順に並べる</item>
///   <item>空の入荷予定ファイルから始めて、分割CSV を1つずつマージする（<see cref="PlanMerger.Merge"/>。受信ファイル1つずつ取り込んだのと同じ）。
///         作業は一時フォルダで行うので、途中で失敗しても今の入荷予定ファイルは変わらない</item>
///   <item>全部できたら、今の入荷予定ファイルを backup に保存してから、作り直したファイルで置き換える</item>
/// </list>
/// <para>今の仕様に合わせるところ</para>
/// <list type="bullet">
///   <item>入荷予定ファイルの列は今の OutputColumns になる。OutputColumns に無い列は取り込まない。
///         分割CSV に無い列は、その分割CSV では前の値のまま（新しい行は空。手配情報 --tehai で Excel に無い列を飛ばしたときと同じ）。
///         例: 分納回数の列が無かったころの分割CSV は、分納回数が空白 = KeyBlankValues の「1」として照合される</item>
///   <item>値全体が「1.」のような最後に小数点だけが付いた整数は「1」に、米国形式の日付（12/4/2026）は今の形式（2026/12/4）にする
///         （以前の版が分割CSV に書いた値。今の版で受信 Excel を読んだときと同じ値になる）</item>
///   <item>状態の列（新規・空・完納）は、最後の分割CSV で決まる（受信ファイルごとの判定）</item>
///   <item>最終更新日は、その行を最後に取り込んだ分割CSV の日時（ファイル名の日時。無ければファイルの更新日時）</item>
/// </list>
/// <para>できないこと</para>
/// <list type="bullet">
///   <item>手で入力した値（メモの列、受信ファイルから取り込まない列）は引き継がない。今のファイルは backup に残るので、必要ならそこから写す</item>
///   <item>抽出条件（RowFilters）は掛け直さない（分割CSV には、条件に使った列が入っていないことがあるため）</item>
///   <item>old に無い取り込み（old フォルダを作る前、手で消した分割CSV）は戻らない</item>
/// </list>
/// <para>フォルダ名（オーダー名・【完納】の印）は変えない。</para>
/// </remarks>
internal static class PlanRebuilder
{
    /// <summary>
    /// 再構成を行う。
    /// </summary>
    /// <param name="s">設定</param>
    /// <param name="enc">分割CSV の文字コード（CsvEncoding）</param>
    /// <param name="orders">作り直すオーダー番号。空なら全オーダー（old に分割CSV があるオーダーフォルダすべて）</param>
    /// <returns>作り直せなかったフォルダの数（指定したのに見つからなかったオーダーも数える）</returns>
    internal static int Run(Settings s, Encoding enc, IReadOnlyCollection<string> orders)
    {
        Log(orders.Count == 0
            ? "--- 入荷予定ファイルの再構成（全オーダー） ---"
            : $"--- 入荷予定ファイルの再構成（{string.Join(", ", orders)}） ---");
        if (!Directory.Exists(s.OrderRootFolder))
        {
            Log($"[エラー] オーダーフォルダの親フォルダがありません: {s.OrderRootFolder}");
            return 1;
        }

        // 指定されたオーダー番号のうち、見つかったもの（最後に、見つからなかったものを知らせる）
        var found = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int rebuilt = 0, failed = 0;

        // ログが毎回同じ順番になるよう、フォルダ名の順（数字は数値として比べる）に処理する
        foreach (var folder in Directory.GetDirectories(s.OrderRootFolder)
                     .OrderBy(d => FileUtil.NaturalSortKey(Path.GetFileName(d)), StringComparer.OrdinalIgnoreCase))
        {
            string folderName = Path.GetFileName(folder);

            // old に分割CSV があるフォルダだけが対象（作業用のフォルダなど、オーダー以外のフォルダは分割CSV が無いので対象外になる）
            var csvs = ListSplitFiles(folder, s);
            if (csvs.Count == 0) continue;

            try
            {
                // オーダー番号は分割CSV のオーダー番号の列から取る（フォルダ名は使えない文字を _ にしているので、元の番号と違うことがある）
                // 列が無い古い分割CSV だけのときは、フォルダ名で代わりにする（マージの中では、別のオーダーの行の確認にだけ使う）
                string order = OrderOf(csvs, s, enc) ?? folderName;

                // オーダー番号を指定したときは、そのオーダーのフォルダだけ
                // （"A/1" を指定しても、フォルダ名の "A_1：…" で見つかるよう、フォルダ名とも比べる）
                if (orders.Count > 0)
                {
                    string? hit = orders.FirstOrDefault(o =>
                        string.Equals(o, order, StringComparison.OrdinalIgnoreCase) || OrderFolders.NameMatches(s, folderName, o));
                    if (hit == null) continue;
                    found.Add(hit);
                }

                Log($"オーダー {order}（{folderName}）: 分割CSV {csvs.Count} 件から作り直します");
                RebuildFolder(folder, order, csvs, s, enc);
                rebuilt++;
            }
            catch (Exception ex)
            {
                // このフォルダの入荷予定ファイルは変わっていない（置き換えは最後にだけ行う）
                failed++;
                Log($"[エラー] {folderName}: 作り直せませんでした。入荷予定ファイルはそのままです ({ex.Message})");
            }
        }

        // 指定したのに見つからなかったオーダー
        var missing = orders.Where(o => !found.Contains(o)).ToList();
        if (missing.Count > 0)
        {
            failed += missing.Count;
            Log($"[エラー] old に分割CSV があるオーダーフォルダが見つかりません: {string.Join(", ", missing)}");
        }

        Log($"再構成の完了: {rebuilt} 件作り直し / {failed} 件失敗");
        return failed;
    }

    /// <summary>
    /// オーダーフォルダの old にある分割CSV を、古い順に並べて返す（パスと、その分割CSV を作った日時）。
    /// </summary>
    /// <remarks>
    /// <para>old の場所は通常の処理（⑦）と同じ: OldFolder がフォルダ名だけなら「オーダーフォルダ\OldFolder」、
    /// 絶対パスなら「OldFolder\オーダーフォルダ名」。絶対パスのときは、完納の印を外した名前のフォルダも見る
    /// （完納になる前に移した分割CSV は、印の無い名前のフォルダにあるため）。</para>
    /// <para>日時はファイル名の yyyyMMdd_HHmmss（SplitFileNameFormat の {timestamp}）。名前に無ければファイルの更新日時。
    /// 同じ日時のものはファイル名の順（同じ秒に作った2つ目には _2 が付くので、元の順番になる）。</para>
    /// <para>OldFolder が空でオーダーフォルダの直下を見るときに、以前の CSV 版の入荷予定ファイル（入荷予定.csv）を取り込まないよう除く。</para>
    /// <para>old の直下だけを見る。手配情報（--tehai）の分割CSV は old\手配 に置いているので、再構成では取り込まない
    /// （手配情報は仮の情報なので、受信ファイルとして取り込み直すと、受信ファイルの値を上書きしてしまう）。</para>
    /// </remarks>
    private static List<(string Path, DateTime Time)> ListSplitFiles(string folder, Settings s)
    {
        var dirs = new List<string>();
        if (Path.IsPathRooted(s.OldFolder))
        {
            string name = Path.GetFileName(folder);
            dirs.Add(Path.Combine(s.OldFolder, name));
            if (!string.IsNullOrEmpty(s.CompletedFolderPrefix) && name.StartsWith(s.CompletedFolderPrefix, StringComparison.OrdinalIgnoreCase))
                dirs.Add(Path.Combine(s.OldFolder, name.Substring(s.CompletedFolderPrefix.Length)));
        }
        else
        {
            dirs.Add(Path.Combine(folder, s.OldFolder));
        }

        string legacyPlan = Path.ChangeExtension(s.PlanFileName, ".csv");
        return dirs.Where(Directory.Exists)
            .SelectMany(d => Directory.GetFiles(d, "*.csv"))
            .Where(f => !string.Equals(Path.GetFileName(f), legacyPlan, StringComparison.OrdinalIgnoreCase))
            .Select(f => (Path: f, Time: TimeOf(f)))
            .OrderBy(x => x.Time)
            .ThenBy(x => FileUtil.NaturalSortKey(Path.GetFileName(x.Path)), StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    // ファイル名の中の yyyyMMdd_HHmmss（前後が数字でないもの）
    private static readonly Regex Timestamp = new(@"(?<![0-9])([0-9]{8})_([0-9]{6})(?![0-9])", RegexOptions.CultureInvariant);

    /// <summary>分割CSV を作った日時。ファイル名の yyyyMMdd_HHmmss、無ければ（日時として読めなければ）ファイルの更新日時。</summary>
    /// <remarks>オーダー番号に同じ形の数字が入っていても取り違えないよう、ファイル名の一番後ろにあるものを使う。</remarks>
    private static DateTime TimeOf(string path)
    {
        var m = Timestamp.Matches(Path.GetFileNameWithoutExtension(path)).LastOrDefault();
        return m != null && DateTime.TryParseExact(m.Groups[1].Value + m.Groups[2].Value, "yyyyMMddHHmmss",
                   CultureInfo.InvariantCulture, DateTimeStyles.None, out var t)
            ? t
            : File.GetLastWriteTime(path);
    }

    /// <summary>
    /// 分割CSV のオーダー番号の列（OrderNoColumn）にある、最初の空でない値。どの分割CSV にも無ければ null。
    /// </summary>
    private static string? OrderOf(List<(string Path, DateTime Time)> csvs, Settings s, Encoding enc)
    {
        foreach (var (path, _) in csvs)
        {
            var t = CsvFile.Read(path, enc);
            int idx = t.IndexOf(s.OrderNoColumn);
            if (idx < 0) continue;
            string? v = t.Rows.Select(r => idx < r.Count ? r[idx].Trim() : "").FirstOrDefault(x => x.Length > 0);
            if (v != null) return v;
        }
        return null;
    }

    /// <summary>
    /// オーダーフォルダ1つの入荷予定ファイルを作り直す。
    /// </summary>
    /// <remarks>
    /// <para>一時フォルダ（%TEMP%\ArrivalPlanMerger_rebuild_…\オーダーフォルダ名\）で、空の入荷予定ファイルから分割CSV を順にマージする。
    /// 一時フォルダの名前をオーダーフォルダと同じにしているのは、マージの中で「別のオーダーの行が無いか」をフォルダ名で確かめるため。</para>
    /// <para>作業用のファイルにはバックアップを取らない（分割CSV ごとにバックアップができてしまうため）。
    /// バックアップを取るのは、最後に置き換える今の入荷予定ファイルだけ。</para>
    /// <para>途中で失敗したら例外のまま呼び出し元へ伝える。そのときは今の入荷予定ファイルを変えていない
    /// （置き換えに失敗したときは、そのために取ったバックアップと一時ファイルも消す）。</para>
    /// </remarks>
    /// <param name="folder">オーダーフォルダ</param>
    /// <param name="order">オーダー番号</param>
    /// <param name="csvs">古い順に並べた分割CSV</param>
    /// <param name="s">設定</param>
    /// <param name="enc">分割CSV の文字コード</param>
    private static void RebuildFolder(string folder, string order, List<(string Path, DateTime Time)> csvs, Settings s, Encoding enc)
    {
        string planPath = Path.Combine(folder, s.PlanFileName);
        string workRoot = Path.Combine(Path.GetTempPath(), "ArrivalPlanMerger_rebuild_" + Guid.NewGuid().ToString("N"));
        string work = Path.Combine(workRoot, Path.GetFileName(folder));
        Directory.CreateDirectory(work);
        try
        {
            // 作業用のファイルにはバックアップを取らない設定（ほかの項目は同じ）
            var workSettings = s.Clone();
            workSettings.BackupGenerations = 0;
            string workPlan = Path.Combine(work, s.PlanFileName);
            Log($"  作業用フォルダ: {work}");

            // 分割CSV に無かった列（列名 → その列が無かった分割CSV の数）。最後にまとめて知らせる
            var missingColumns = new Dictionary<string, int>();
            foreach (var (csv, time) in csvs)
            {
                var source = CsvFile.Read(csv, enc);
                foreach (var col in s.OutputColumns.Where(c => source.IndexOf(c) < 0))
                    missingColumns[col] = missingColumns.TryGetValue(col, out var n) ? n + 1 : 1;

                var part = ToCurrentColumns(source, s);
                var (added, updated) = PlanMerger.Merge(workPlan, order, part, workSettings, enc, new FileChanges(), time);
                Log($"  {Path.GetFileName(csv)}: 追加 {added} 行 / 上書き {updated} 行");
            }
            foreach (var (col, n) in missingColumns)
                Log($"  分割CSV {n} 件に列「{col}」が無いため、その分割CSV ではこの列を前の値のままにしました（新しい行は空）");

            // 今の入荷予定ファイルを backup に保存してから、作り直したファイルで置き換える
            // （一時ファイルに写してから置き換えるので、途中で落ちても入荷予定ファイルが壊れない）
            string? backup = null;
            if (File.Exists(planPath))
            {
                backup = PlanBackup.Create(planPath, s);
                Log(backup != null
                    ? $"  今の入荷予定ファイルを保存: {backup}"
                    : "  [警告] BackupGenerations が 0 のため、今の入荷予定ファイルはバックアップせずに置き換えます");
            }
            string tmp = planPath + ".tmp.xlsx";
            try
            {
                File.Copy(workPlan, tmp, overwrite: true);
                File.Move(tmp, planPath, overwrite: true);
            }
            catch
            {
                // 置き換えられなかったとき（入荷予定ファイルを Excel で開いているなど）は、今のファイルのままなので、
                // そのために取ったバックアップと一時ファイルは要らない
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                try { if (backup != null) File.Delete(backup); } catch { }
                throw;
            }
            Log($"  作り直しました: {planPath}");

            // 置き換えられたので、バックアップの古い世代を整理する（通常の処理と同じく、成功したときだけ）
            if (backup != null) PlanBackup.Prune(new[] { backup }, s);
        }
        finally
        {
            try { Directory.Delete(workRoot, recursive: true); } catch { /* 一時フォルダが残っても処理には影響しない */ }
        }
    }

    /// <summary>
    /// 分割CSV の表を、今の OutputColumns の列（この順番）の表にする。値は今の仕様の形にそろえる（<see cref="ToCurrentValue"/>）。
    /// </summary>
    /// <remarks>
    /// <para>OutputColumns に無い列は捨てる。すべての値が空の行は取り込まない。</para>
    /// <para>分割CSV に無い列は表に入れない。マージは分割した表に無い列を変えないので、その列は前の値のままになる
    /// （新しい行は空。入荷予定ファイルには、OutputColumns の列がすべて作られる）。</para>
    /// </remarks>
    private static Table ToCurrentColumns(Table src, Settings s)
    {
        var columns = s.OutputColumns.Where(c => src.IndexOf(c) >= 0).ToList();
        var idx = columns.Select(c => src.IndexOf(c)).ToArray();
        var dst = new Table();
        dst.Header.AddRange(columns);
        foreach (var row in src.Rows)
        {
            var r = idx.Select(i => i < row.Count ? ToCurrentValue(row[i]) : "").ToList();
            if (r.All(string.IsNullOrWhiteSpace)) continue;
            dst.Rows.Add(r);
        }
        return dst;
    }

    /// <summary>
    /// 以前の版が分割CSV に書いた値を、今の版で受信 Excel を読んだときと同じ形にする。
    /// 「1.」→「1」、「12/4/2026」→「2026/12/4」（キーを比べるときの読み替え <see cref="PlanMerger.KeyValue"/> と同じ）。
    /// 読み替えるものが無い値は、前後の空白も含めてそのまま。
    /// </summary>
    private static string ToCurrentValue(string value)
    {
        string normalized = PlanMerger.KeyValue(value);
        return normalized == value.Trim() ? value : normalized;
    }
}
