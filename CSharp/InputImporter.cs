using System.Text;
using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>
/// 受信フォルダの Excel の取り込み（通常の処理と、手配情報をマージ --tehai）。
/// </summary>
/// <remarks>
/// <para>全体の流れ</para>
/// <code>
///   ① 受信 Excel を読む → ② 必要な列 → ③ 必要な行 → ④ オーダー番号で分ける
///   → ⑤ オーダー別フォルダへ → ⑥ 入荷予定ファイルにマージ → ⑦ 分割CSVを old へ
///   → ⑧ 来なかったオーダーのフォルダに【完納】
/// </code>
/// <para>①〜⑦ は受信 Excel 1つずつ（<see cref="ProcessFile"/>）、⑧ は全部の受信 Excel が終わった後に1回だけ行う。</para>
/// </remarks>
internal static class InputImporter
{
    /// <summary>手配情報（--tehai）の分割CSV を置く、old の中のフォルダ名。</summary>
    internal const string TehaiOldFolderName = "手配";

    /// <summary>
    /// 受信フォルダの Excel を順に取り込み、最後に完納処理を行う。
    /// </summary>
    /// <param name="settings">設定</param>
    /// <param name="tehai">手配情報をマージ（--tehai）か</param>
    /// <returns>終了コード（0 = 成功。処理対象の Excel が無かったときも 0 / 1 = 一部失敗）</returns>
    internal static int Run(Settings settings, bool tehai)
    {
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
        if (tehai) LogTehaiSettings(settings);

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

    /// <summary>手配情報をマージ（--tehai）で使う設定を、始める前にログに出す。</summary>
    private static void LogTehaiSettings(Settings s)
    {
        Log("手配情報をマージ（--tehai）: 受信フォルダの Excel を手配情報として読みます（入荷予定ファイルに無い行を追加するだけで、既にある行は値も状態も変えません。追加した行は入荷済みとして「完納」にします。フォルダ名は変えません）");
        if (s.TehaiColumnMap.Count > 0)
            Log($"手配情報の列の値を写します: {string.Join(", ", s.TehaiColumnMap.Select(kv => $"{kv.Key} → {kv.Value}"))}");
        if (s.TehaiRowFilters != null)
            Log($"抽出条件は TehaiRowFilters を使います（{s.TehaiRowFilters.Count} 件）");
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
        if (ctx.TehaiMode && s.TehaiColumnMap.Count > 0)
            source = ApplyTehaiColumnMap(source, s);

        // 抽出条件。手配情報をマージ（--tehai）で TehaiRowFilters があれば、RowFilters の代わりにそれを使う
        var filters = s.ActiveRowFilters(ctx.TehaiMode);

        // 必要な列がそろっているか、フォルダを作ったり名前を変えたりする前に確認する
        var outputColumns = CheckColumns(source, s, filters, ctx.TehaiMode);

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
    /// 手配情報をマージ（--tehai）で、TehaiColumnMap の列の値を写した表を返す（例: 手配個数 → 納品個数）。
    /// </summary>
    /// <exception cref="InvalidOperationException">写し元の列が無いとき（写し先の列が空のまま取り込まれないように）</exception>
    private static Table ApplyTehaiColumnMap(Table source, Settings s)
    {
        var mapMissing = s.TehaiColumnMap.Keys.Where(c => source.IndexOf(c) < 0).ToList();
        if (mapMissing.Count > 0)
            throw new InvalidOperationException(
                $"Excelに列がありません: {string.Join(", ", mapMissing)}（TehaiColumnMap の写し元の列。見出し行は {s.HeaderRow} 行目として読んでいます）");
        return InputExcel.CopyColumns(source, s.TehaiColumnMap);
    }

    /// <summary>
    /// 必要な列が受信 Excel にそろっているか確かめ、分割CSV に入れる列を返す。
    /// </summary>
    /// <remarks>
    /// <para>必要な列 = 出力する列 + オーダー番号の列 + オーダー名の列（指定があれば）+ 抽出条件に使う列。</para>
    /// <para>フォルダを作ったり名前を変えたりする前に確認する
    /// （途中で列が足りないと分かると、それまでに作ったフォルダなどを元に戻す手間が増えるため、最初にまとめて確認する）。</para>
    /// <para>手配情報をマージ（--tehai）のときは、出力する列のうち無くても取り込める列（<see cref="CanBeMissing"/>）は飛ばして続ける。
    /// 飛ばした列は分割CSV に入れず、入荷予定ファイルではその列を前の値のままにする（PlanMerger.Merge は、分割した表に無い列を変えない）。</para>
    /// </remarks>
    /// <param name="source">受信 Excel の表</param>
    /// <param name="s">設定</param>
    /// <param name="filters">使う抽出条件</param>
    /// <param name="tehaiMode">手配情報をマージ（--tehai）か</param>
    /// <returns>分割CSV に入れる列（OutputColumns から、飛ばした列を除いたもの）</returns>
    /// <exception cref="InvalidOperationException">必要な列が無いとき</exception>
    private static List<string> CheckColumns(Table source, Settings s, List<RowFilter> filters, bool tehaiMode)
    {
        var needed = new List<string>(s.OutputColumns) { s.OrderNoColumn };
        if (!string.IsNullOrWhiteSpace(s.OrderNameColumn)) needed.Add(s.OrderNameColumn);
        needed.AddRange(filters.Select(f => f.Column));
        var missingCols = needed.Distinct().Where(c => source.IndexOf(c) < 0).ToList();

        var skipped = tehaiMode ? missingCols.Where(c => CanBeMissing(c, s, filters)).ToList() : new List<string>();
        var stillMissing = missingCols.Except(skipped).ToList();
        if (stillMissing.Count > 0)
            throw new InvalidOperationException(
                $"Excelに列がありません: {string.Join(", ", stillMissing)}（見出し行は {s.HeaderRow} 行目として読んでいます）"
                + (tehaiMode ? "。オーダー番号・キー・オーダー名・抽出条件の列は、手配情報（--tehai）でも必要です" : ""));
        if (skipped.Count > 0)
            Log($"[警告] Excelに列がありません: {string.Join(", ", skipped)}。この列は取り込まず、入荷予定ファイルの値をそのままにします（新しい行は空）");
        return s.OutputColumns.Where(c => !skipped.Contains(c)).ToList();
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
            string oldFolder = OldFolderOf(folder, s, ctx.TehaiMode);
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
    /// マージに使った分割CSV の移動先（オールドフォルダ）。
    /// </summary>
    /// <remarks>
    /// <para>OldFolder が絶対パスなら「OldFolder\オーダーフォルダ名」、フォルダ名だけなら「オーダーフォルダ\OldFolder」。</para>
    /// <para>手配情報（--tehai）の分割CSV は、その中の「手配」に分けて置く（再構成は old の直下だけを読むので、手配情報は取り込まない）。</para>
    /// </remarks>
    /// <param name="folder">オーダー別フォルダ</param>
    /// <param name="s">設定</param>
    /// <param name="tehaiMode">手配情報をマージ（--tehai）か</param>
    private static string OldFolderOf(string folder, Settings s, bool tehaiMode)
    {
        string oldFolder = Path.IsPathRooted(s.OldFolder)
            ? Path.Combine(s.OldFolder, Path.GetFileName(folder))
            : Path.Combine(folder, s.OldFolder);
        return tehaiMode ? Path.Combine(oldFolder, TehaiOldFolderName) : oldFolder;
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
