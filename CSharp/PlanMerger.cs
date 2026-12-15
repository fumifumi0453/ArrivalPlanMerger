using System.Text;
using System.Text.RegularExpressions;
using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>
/// ⑥ 入荷予定ファイルへのマージ（同じキーの行は上書き、無ければ追加）。
/// </summary>
/// <remarks>
/// <para>入荷予定ファイルの列の構成（既定の設定のとき）</para>
/// <code>
///   状態 | オーダー番号 | 品番 | 品名 | 数量 | 入荷予定日 | 最終更新日 | （手で追加した列など）
/// </code>
/// <list type="bullet">
///   <item>状態: 先頭の列。追加した行は「新規」、上書きした行は空、今回の受信ファイルに無かった行は「完納」（手配情報 --tehai で追加した行は、入荷済みの行なので「完納」。手配情報では、既存の行は状態も含めて変えない）</item>
///   <item>最終更新日: 行を追加・上書きした日時（内容が同じでも上書きしたら更新する）</item>
///   <item>受信ファイルに無い列（手で追加した列、手配情報 --tehai で飛ばした列など）は、上書きしても元の値を残す</item>
/// </list>
/// <para>行の照合は「キー列」（設定の KeyColumns。既定はオーダー番号と品番）の値で行う。
/// 大文字・小文字と、値の前後の空白は区別しない。
/// 以前の版が書いた米国形式の日付（12/4/2026）と今の形式（2026/12/4）も、同じ値として照合する（<see cref="KeyValue"/>）。</para>
/// <para>設定の KeyBlankValues に書いたキー列は、空白を決めた値として照合する
/// （例: <c>{ "分納回数": "1" }</c> なら、分納回数が空白の行と「1」の行は同じ行）。</para>
/// </remarks>
internal static class PlanMerger
{
    /// <summary>
    /// 分割した表（incoming）を入荷予定ファイルにマージして保存する。
    /// </summary>
    /// <remarks>
    /// <para>処理の流れ</para>
    /// <list type="number">
    ///   <item>入荷予定ファイルを読む（無ければ、以前の CSV 版から引き継ぐか、新しく作る）。既存ファイルならバックアップを取る</item>
    ///   <item>状態の列・最終更新日の列・キー列（KeyBlankValues の列）が無ければ足す</item>
    ///   <item>キーで照合して、同じキーの行は上書き、無ければ最後に追加</item>
    ///   <item>全行の状態の列を、今回の受信ファイルの内容だけで決め直す</item>
    ///   <item>Excel に書き込む（書式・色は <see cref="PlanFile.Write"/> で付ける）</item>
    /// </list>
    /// </remarks>
    /// <param name="planPath">入荷予定ファイル（.xlsx）のパス</param>
    /// <param name="order">オーダー番号（入荷予定ファイルに別のオーダーの行が無いか確かめるのに使う）</param>
    /// <param name="incoming">このオーダーの分割した表（列は OutputColumns）</param>
    /// <param name="s">設定</param>
    /// <param name="enc">以前の CSV 版の入荷予定ファイルを読むときの文字コード</param>
    /// <param name="changes">この受信ファイルで行った変更の記録（作ったバックアップを書き足す）</param>
    /// <param name="updatedAt">
    /// 追加・上書きした行の最終更新日に入れる日時。省略したら今の日時。
    /// 再構成（<see cref="PlanRebuilder"/>）で、分割CSV を作った日時を入れるのに使う
    /// </param>
    /// <param name="addOnly">
    /// true なら、入荷予定ファイルに無い行を追加するだけ（手配情報 --tehai）。入荷予定ファイルに既にある行は、値・状態・最終更新日とも変えない
    /// （手配の後で分納になることがあり、手配情報の値や分納回数が今の行と合わないことがあるため）。
    /// 追加した行の状態は「完納」（手配情報にしか無い行は、もう入荷して受信ファイルから消えた行のため）。
    /// 手配情報の中に同じキーの行が複数あるときは、先の行だけを追加する
    /// </param>
    /// <returns>追加した行数と、上書きした行数（上書きは受信ファイルの行数で数える。addOnly のときは常に 0）</returns>
    /// <exception cref="InvalidOperationException">キー列が入荷予定ファイルに無いとき、別のオーダーの行があるときなど</exception>
    internal static (int added, int updated) Merge(string planPath, string order, Table incoming, Settings s, Encoding enc,
                                                          FileChanges changes, DateTime? updatedAt = null, bool addOnly = false)
    {
        // 1. 入荷予定ファイルを読む（別のオーダーの行が入っていないかも確かめる）
        var plan = ReadOrCreatePlan(planPath, incoming, s, enc, changes);
        CheckNoOtherOrder(plan, s, order, planPath);

        // 2. 状態の列・最終更新日の列・キー列（KeyBlankValues の列）が無ければ足す
        var insertedCols = AddMissingColumns(plan, s, planPath);

        // 列を足し終わってから位置を調べる（足した列の分、位置がずれるため）
        int statusIdx = plan.IndexOf(s.StatusColumn);
        int lastUpdatedIdx = plan.IndexOf(s.LastUpdatedColumn);

        // どの行も見出しと同じ列数にそろえる（足りない分は空文字）。以降は row[列番号] を範囲外を気にせず使える
        foreach (var r in plan.Rows)
            while (r.Count < plan.Header.Count) r.Add("");

        // 入荷予定ファイルの列順に合わせるための対応表（最終更新日・状態は取り込み対象外）
        //   map[入荷予定ファイルの列番号] = 分割した表の列番号（分割した表に無い列は -1）
        //   例: 入荷予定ファイルが「状態, オーダー番号, 品番, メモ, 最終更新日」、分割した表が「オーダー番号, 品番」なら
        //       map = [-1, 0, 1, -1, -1]
        var map = plan.Header.Select((h, i) =>
            i == lastUpdatedIdx || i == statusIdx ? -1 : incoming.IndexOf(h)).ToArray();
        // 分割した表にあって入荷予定ファイルに無い列（OutputColumns に後から列を足したときなど）は取り込めないので、知らせる
        var missing = incoming.Header.Where(h => plan.IndexOf(h) < 0).ToList();
        if (missing.Count > 0)
            Log($"[警告] 入荷予定ファイルに無い列は取り込みません: {string.Join(", ", missing)}");

        // 行のキーの作り方と、既存行のキー → 行番号の索引
        // 手配情報（--tehai）では、手配情報に無いキー列（例: 分納回数）は照合に使わない。
        // 手配情報は分納を知らないので、分納回数を「1」とみなして照合すると、入荷予定ファイルに分納回数 2 以降の行しか無い品番が
        // 別の行として追加されてしまう。オーダー番号・品番などが同じ行が入荷予定ファイルに1行でもあれば、追加しない
        var ignored = addOnly ? KeyColumnsMissingIn(plan, map, s) : new List<string>();
        if (ignored.Count > 0)
            Log($"手配情報に無いキー列は照合に使いません: {string.Join(", ", ignored)}（ほかのキー列が同じ行が入荷予定ファイルにあれば追加しません）");
        var keys = new RowKeys(plan, map, s, planPath, ignored);
        var index = IndexRows(plan, keys, planPath);

        // 3. キーで照合して、上書きまたは追加する
        //    最終更新日は、このマージで追加・上書きした行すべてに同じ日時を入れる
        string now = (updatedAt ?? DateTime.Now).ToString(s.LastUpdatedFormat);
        var result = ApplyRows(plan, incoming, map, keys, index, lastUpdatedIdx, now, addOnly);

        // 4. 状態の列を、今回の受信ファイルの内容だけで決め直す
        SetStatus(plan, keys, result, statusIdx, s, addOnly);

        // 5. Excel に書き込む（今回足した列は位置を渡して、シートにも列ごと挿入してもらう）
        PlanFile.Write(planPath, plan, s, statusIdx, insertedCols.Select(plan.IndexOf).ToList());
        return (result.Added, result.Updated);
    }

    /// <summary>
    /// 入荷予定ファイルを読む。無ければ、以前の CSV 版から引き継ぐか、OutputColumns の列で新しく作る。
    /// </summary>
    /// <remarks>既存の入荷予定ファイルを読んだときは、変更する前にバックアップを取る。</remarks>
    /// <param name="planPath">入荷予定ファイル（.xlsx）のパス</param>
    /// <param name="incoming">このオーダーの分割した表（新しく作るときの列に使う）</param>
    /// <param name="s">設定</param>
    /// <param name="enc">以前の CSV 版の入荷予定ファイルを読むときの文字コード</param>
    /// <param name="changes">この受信ファイルで行った変更の記録（作ったバックアップを書き足す）</param>
    private static Table ReadOrCreatePlan(string planPath, Table incoming, Settings s, Encoding enc, FileChanges changes)
    {
        Table plan;
        string csvPath = Path.ChangeExtension(planPath, ".csv");
        if (File.Exists(planPath))
        {
            plan = PlanFile.Read(planPath, s);
            // 変更する前にバックアップを取る（失敗したら元に戻すときに消せるよう、作ったファイルを記録する）
            string? backup = PlanBackup.Create(planPath, s);
            if (backup != null) changes.CreatedBackups.Add(backup);
        }
        else if (File.Exists(csvPath))
        {
            // 以前の CSV 版の入荷予定ファイルがあれば、その内容を引き継いで Excel にする
            // （CSV のファイルはそのまま残す。次回からは Excel の方があるので、CSV は読まない）
            plan = CsvFile.Read(csvPath, enc);
            Log($"CSV の入荷予定ファイルを Excel に移行: {csvPath} → {planPath}");
        }
        else
        {
            // 入荷予定ファイルが無ければ、OutputColumns の列で新しく作る（NewPlanHeader）
            plan = new Table();
            plan.Header.AddRange(NewPlanHeader(incoming, s));
            Log($"入荷予定ファイルが無いため新規作成: {planPath}");
        }

        // 空のファイルなら OutputColumns の列で作る
        if (plan.Header.Count == 0)
            plan.Header.AddRange(NewPlanHeader(incoming, s));
        return plan;
    }

    /// <summary>
    /// 入荷予定ファイルに別のオーダーの行が入っていないか確かめる。
    /// </summary>
    /// <remarks>
    /// オーダー番号のフォルダ名に使えない文字は _ に置き換えるので、"A/1" と "A_1" は同じフォルダになる。
    /// そのまま進むと、2つのオーダーの行が1つの入荷予定ファイルに混ざり、一方が来なかった回に「完納」になってしまう。
    /// </remarks>
    /// <exception cref="InvalidOperationException">別のオーダーの行があるとき</exception>
    private static void CheckNoOtherOrder(Table plan, Settings s, string order, string planPath)
    {
        string? other = OtherOrder(plan, s, order, Path.GetFileName(Path.GetDirectoryName(Path.GetFullPath(planPath)))!);
        if (other != null)
            throw new InvalidOperationException(
                $"入荷予定ファイルに別のオーダー番号「{other}」の行があります（今回のオーダー番号は「{order}」）。"
                + $"フォルダ名にすると同じ名前になるオーダー番号がないか確認してください: {planPath}");
    }

    /// <summary>
    /// 状態の列・最終更新日の列・KeyBlankValues を決めたキー列が入荷予定ファイルに無ければ足す。
    /// </summary>
    /// <param name="plan">入荷予定ファイルの表（列を足す）</param>
    /// <param name="s">設定</param>
    /// <param name="planPath">入荷予定ファイルのパス（ログ用）</param>
    /// <returns>
    /// 今回足した列の名前。Excel のシートにも列ごと挿入するよう、PlanFile.Write に伝える
    /// （シートの列ごと挿入するので、手で足したメモ列や列幅もずれない）
    /// </returns>
    private static List<string> AddMissingColumns(Table plan, Settings s, string planPath)
    {
        var insertedCols = new List<string>();

        // 状態の列（今回更新しなかった行に「完納」を入れる）が無ければ先頭の列に追加する
        // 既にあれば、その位置のまま使う（ユーザーが列を動かしていても、列名で探す）
        string statusCol = s.StatusColumn;
        if (plan.IndexOf(statusCol) < 0)
        {
            plan.Header.Insert(0, statusCol);
            foreach (var r in plan.Rows) r.Insert(0, "");
            insertedCols.Add(statusCol);
        }

        // 最終更新日の列が無ければ最後の列に追加する
        // （既存の行の値は、Merge の「列数をそろえる」で空になる。上書きした行だけ日時が入る）
        string lastUpdatedCol = s.LastUpdatedColumn;
        if (plan.IndexOf(lastUpdatedCol) < 0)
        {
            plan.Header.Add(lastUpdatedCol);
            insertedCols.Add(lastUpdatedCol);
        }

        // KeyBlankValues を決めたキー列（例: 分納回数）が無ければ、最終更新日の列の前に追加する
        // （KeyColumns に後から足したとき、既存の入荷予定ファイルが「キー列がありません」のエラーにならないように）
        // 既存の行のこの列は空白になり、空白は KeyBlankValues の値（例: 1）として照合されるので、今までの行は「1」の行として上書きされる
        foreach (var k in s.KeyColumns.Where(k => s.KeyBlankValues.ContainsKey(k) && plan.IndexOf(k) < 0))
        {
            int at = plan.IndexOf(lastUpdatedCol);
            plan.Header.Insert(at, k);
            // 列数が at より少ない行は、その先がすべて空なので、Merge の「列数をそろえる」で空が入る
            foreach (var r in plan.Rows) if (r.Count >= at) r.Insert(at, "");
            insertedCols.Add(k);
            Log($"入荷予定ファイルにキー列「{k}」を追加: {planPath}");
        }
        return insertedCols;
    }

    /// <summary>
    /// KeyColumns のうち、分割した表に無い列（入荷予定ファイルにはある列）。手配情報（--tehai）で照合に使わない列。
    /// </summary>
    /// <param name="plan">入荷予定ファイルの表</param>
    /// <param name="map">入荷予定ファイルの列番号 → 分割した表の列番号（無い列は -1）</param>
    /// <param name="s">設定</param>
    private static List<string> KeyColumnsMissingIn(Table plan, int[] map, Settings s) =>
        s.KeyColumns.Where(k => plan.IndexOf(k) is int i && i >= 0 && map[i] < 0).ToList();

    /// <summary>
    /// 既存行のキー → 行番号の索引を作る（同じキーの行が複数あれば全部。大文字・小文字は区別しない）。
    /// </summary>
    /// <remarks>
    /// キーが空の行は索引に入れない（照合に使わない）。
    /// 同じキーの行やキーが空の行は、手で編集したときなどにできることがある。処理は続けるが、気づけるよう警告を出す。
    /// </remarks>
    private static Dictionary<string, List<int>> IndexRows(Table plan, RowKeys keys, string planPath)
    {
        var index = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
        int emptyKeyRows = 0;
        for (int i = 0; i < plan.Rows.Count; i++)
        {
            if (keys.IsEmpty(plan.Rows[i])) { emptyKeyRows++; continue; }
            string k = keys.KeyOf(plan.Rows[i]);
            if (!index.TryGetValue(k, out var list)) index[k] = list = new List<int>();
            list.Add(i);
        }
        int dupKeys = index.Values.Count(v => v.Count > 1);
        if (dupKeys > 0)
            Log($"[警告] 入荷予定ファイルに同じキーの行があります（{dupKeys} 件）。同じキーの行はすべて上書きします: {planPath}");
        if (emptyKeyRows > 0)
            Log($"[警告] 入荷予定ファイルにキー列（{string.Join("・", keys.Columns)}）が空の行があります（{emptyKeyRows} 行）。"
                + $"これらの行は上書きしません: {planPath}");
        return index;
    }

    /// <summary><see cref="ApplyRows"/> の結果。</summary>
    private sealed class MergeResult
    {
        /// <summary>追加した行数。</summary>
        public int Added { get; set; }

        /// <summary>上書きした行数（受信ファイルの行数で数える）。</summary>
        public int Updated { get; set; }

        /// <summary>今回追加した行のキー。</summary>
        public HashSet<string> AddedKeys { get; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>今回上書きした行のキー（同じ表の中で先に追加した行は入れない）。</summary>
        public HashSet<string> UpdatedKeys { get; } = new(StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>
    /// 分割した表の行を、キーで照合して入荷予定ファイルの表に上書きまたは追加する。
    /// </summary>
    /// <param name="plan">入荷予定ファイルの表（行を上書き・追加する）</param>
    /// <param name="incoming">このオーダーの分割した表</param>
    /// <param name="map">入荷予定ファイルの列番号 → 分割した表の列番号（無い列は -1）</param>
    /// <param name="keys">行のキーの作り方</param>
    /// <param name="index">既存行のキー → 行番号（追加した行も書き足す）</param>
    /// <param name="lastUpdatedIdx">最終更新日の列番号</param>
    /// <param name="now">最終更新日に入れる文字列</param>
    /// <param name="addOnly">無い行を追加するだけか（手配情報 --tehai）</param>
    private static MergeResult ApplyRows(Table plan, Table incoming, int[] map, RowKeys keys,
                                         Dictionary<string, List<int>> index, int lastUpdatedIdx, string now, bool addOnly)
    {
        var result = new MergeResult();
        int skippedEmptyKey = 0;

        // 今回の分割した表で先に出てきた行（キー → 行の内容）。同じキーで内容が違う行を見つけて警告するため
        var seen = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
        int conflicts = 0;
        string? firstConflict = null;
        foreach (var inRow in incoming.Rows)
        {
            // 分割した表の行を、入荷予定ファイルの列の並びに並べ替える（入荷予定ファイルにしか無い列は空）
            var row = map.Select(m => m >= 0 ? inRow[m] : "").ToList();
            if (keys.IsEmpty(row)) { skippedEmptyKey++; continue; }
            string key = keys.KeyOf(row);

            // 同じキーの行が受信ファイルに複数あると、後の行で上書きされて先の行は残らない（分納の行など）。
            // 内容が違うときは気づけるよう、警告を出す（全く同じ行が重なっているだけなら何もしない）
            if (seen.TryGetValue(key, out var prev))
            {
                if (!prev.SequenceEqual(row))
                {
                    conflicts++;
                    firstConflict ??= string.Join("・", keys.Indexes.Select(i => $"{plan.Header[i]}={row[i].Trim()}"));
                }
            }
            else seen[key] = new List<string>(row);

            if (index.TryGetValue(key, out var targets))
            {
                // 手配情報（--tehai）: 既にある行は何も変えない（同じ手配情報の中で先に追加した行も、先の行のまま残す）
                if (addOnly) continue;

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
                result.Updated++;

                // 同じ表の中で先に追加した行は「追加」のまま（「新規」を消さない）
                // （例: 受信ファイルに同じキーの行が2つあると、1つ目で追加、2つ目で上書きになるが、今回初めて来た行なので「新規」のまま）
                // 前の受信ファイルで追加した行は、今回の受信ファイルにとっては既にある行なので「上書き」（「新規」を消す）
                if (!result.AddedKeys.Contains(key)) result.UpdatedKeys.Add(key);
            }
            else
            {
                // 新しい行は最後に追加する。同じ表の中に同じキーの行が後から出てきたら、この行を上書きするよう索引にも入れる
                row[lastUpdatedIdx] = now;
                plan.Rows.Add(row);
                index[key] = new List<int> { plan.Rows.Count - 1 };
                result.AddedKeys.Add(key);
                result.Added++;
            }
        }
        if (skippedEmptyKey > 0)
            Log($"[警告] キー列（{string.Join("・", keys.Columns)}）が空の行は取り込みません: {skippedEmptyKey} 行");
        if (conflicts > 0)
            Log($"[警告] 受信ファイルに、キー列が同じで内容が違う行があります（{conflicts} 行。例: {firstConflict}）。"
                + (addOnly
                    ? "先の行だけを追加しました。"
                    : "後の行の内容で上書きしたので、先の行は入荷予定ファイルに残りません。")
                + "分納などで同じキーの行がある場合は、KeyColumns に列を追加してください。");
        return result;
    }

    /// <summary>
    /// 状態の列を、今回の受信ファイルの内容だけで決める。
    /// </summary>
    /// <remarks>
    /// <list type="bullet">
    ///   <item>追加した行 → 「新規」</item>
    ///   <item>上書きした行 → 空（「新規」も消す）</item>
    ///   <item>更新しなかった行 → 「完納」（キーが空の行は照合できないので「完納」）</item>
    /// </list>
    /// <para>前回の実行や、同じ実行の中の前の受信ファイルで付いた「新規」「完納」も、ここで全行決め直す
    /// （受信ファイルが複数あるとき、状態はこのオーダーが載っていた最後の受信ファイルで決まる。
    /// 1つずつ別々に実行したのと同じ結果になる）。</para>
    /// <para>手配情報（addOnly）のときは、追加した行だけ「完納」にし、ほかの行の状態は変えない
    /// （手配情報にしか無い行は、もう入荷して受信ファイルから消えた行。既にある行は、受信ファイルで決まった状態のまま）。</para>
    /// </remarks>
    private static void SetStatus(Table plan, RowKeys keys, MergeResult result, int statusIdx, Settings s, bool addOnly)
    {
        for (int i = 0; i < plan.Rows.Count; i++)
        {
            string k = keys.IsEmpty(plan.Rows[i]) ? "" : keys.KeyOf(plan.Rows[i]);
            if (addOnly)
            {
                if (k.Length > 0 && result.AddedKeys.Contains(k)) plan.Rows[i][statusIdx] = s.CompletedText;
                continue;
            }
            plan.Rows[i][statusIdx] =
                k.Length > 0 && result.AddedKeys.Contains(k) ? s.NewText
                : k.Length > 0 && result.UpdatedKeys.Contains(k) ? ""
                : s.CompletedText;
        }
    }

    /// <summary>
    /// 行のキー（照合に使う値）の作り方。
    /// </summary>
    /// <remarks>
    /// <para>キー列は設定の KeyColumns。空なら、入荷予定ファイルと分割した表の両方にある列すべて。</para>
    /// <para>行のキーは、キー列の値（<see cref="KeyValue"/> で整えた値）を、値に出てこない区切り文字（\u001F = 制御文字 US）でつないだ文字列
    /// （例えば "," でつなぐと、品番に "," が入っているときに別の行と同じキーになってしまうことがある）。</para>
    /// <para>KeyBlankValues を決めたキー列は、空白をその値として照合する
    /// （例: <c>{ "分納回数": "1" }</c> なら、分納回数が空白の行は "1" として照合する。空白の行と 1 の行が同じキーになる）。</para>
    /// </remarks>
    private sealed class RowKeys
    {
        // キー列の、入荷予定ファイルでの列番号
        private readonly int[] _idx;
        // キー列が空白のときに照合で使う値（KeyBlankValues）。_idx と同じ並びで、決めていない列は null
        private readonly string?[] _blankAs;
        // KeyColumns を指定したか（「キーが空」の判定が変わる）
        private readonly bool _columnsGiven;

        /// <summary>キー列の名前。</summary>
        public List<string> Columns { get; }

        /// <summary>キー列の、入荷予定ファイルでの列番号。</summary>
        public IReadOnlyList<int> Indexes => _idx;

        /// <param name="plan">入荷予定ファイルの表</param>
        /// <param name="map">入荷予定ファイルの列番号 → 分割した表の列番号（無い列は -1）</param>
        /// <param name="s">設定</param>
        /// <param name="planPath">入荷予定ファイルのパス（エラーのメッセージ用）</param>
        /// <param name="ignored">照合に使わないキー列（手配情報 --tehai で、手配情報に無いキー列）。省略したら全部使う</param>
        /// <exception cref="InvalidOperationException">キー列が無いとき</exception>
        public RowKeys(Table plan, int[] map, Settings s, string planPath, IReadOnlyCollection<string>? ignored = null)
        {
            Columns = s.KeyColumns.Count > 0
                ? s.KeyColumns.Where(k => ignored == null || !ignored.Contains(k)).ToList()
                : plan.Header.Where((h, i) => map[i] >= 0).ToList();
            if (Columns.Count == 0)
                throw new InvalidOperationException($"入荷予定ファイルと新しいファイルに共通の列がありません: {planPath}");
            _idx = Columns.Select(k =>
            {
                int i = plan.IndexOf(k);
                if (i < 0) throw new InvalidOperationException($"入荷予定ファイルにキー列「{k}」がありません: {planPath}");
                return i;
            }).ToArray();
            _blankAs = Columns.Select(k => s.KeyBlankValues.TryGetValue(k, out var v) ? KeyValue(v) : null).ToArray();
            _columnsGiven = s.KeyColumns.Count > 0;
        }

        /// <summary>行のキー。</summary>
        public string KeyOf(List<string> row) =>
            string.Join("\u001F", Enumerable.Range(0, _idx.Length).Select(j => Cell(row, j)));

        /// <summary>
        /// キーが空の行か。キーが空の行（例: 品番が空）は、どれも同じキーになって1行にまとめられてしまうので、照合に使わない。
        /// </summary>
        /// <remarks>
        /// <list type="bullet">
        ///   <item>KeyColumns を指定したとき: キー列のどれか1つでも空なら「キーが空」</item>
        ///   <item>KeyColumns が空のとき: 共通の列がすべて空なら「キーが空」</item>
        /// </list>
        /// KeyBlankValues を決めた列は、空白でも値があるとみなすので「キーが空」の理由にならない。
        /// </remarks>
        public bool IsEmpty(List<string> row) => _columnsGiven
            ? Enumerable.Range(0, _idx.Length).Any(j => Cell(row, j).Length == 0)
            : Enumerable.Range(0, _idx.Length).All(j => Cell(row, j).Length == 0);

        // j 番目のキー列の、キーにするときの値（KeyValue で整えた値。空白で KeyBlankValues があれば、その値）
        private string Cell(List<string> row, int j)
        {
            string v = _idx[j] < row.Count ? KeyValue(row[_idx[j]]) : "";
            return v.Length == 0 && _blankAs[j] != null ? _blankAs[j]! : v;
        }
    }

    /// <summary>
    /// キーにするときのセルの値。前後の空白を除き、米国形式の日付（M/d/yyyy）で始まる値は、今の形式（yyyy/M/d）にする。
    /// 最後に小数点だけが付いた整数（「1.」）は、小数点を外す。
    /// </summary>
    /// <remarks>
    /// <para>以前の版は、日付のセル（Excel の「短い日付形式」など）を 12/4/2026 のような米国形式で入荷予定ファイルに書いていた。
    /// 今の版は日本の Excel と同じ 2026/12/4 で書くので、そのまま比べると、日付の列がキーに入っているとき
    /// （KeyColumns が空のときも含む）に、更新後の最初の実行で既存の行がすべて「完納」になり、同じ行が「新規」で追加されてしまう。</para>
    /// <para>キーを作るときだけ変える。セルの値は変えない（上書きした行は今の形式になり、上書きしなかった行は元の形式のまま残る）。</para>
    /// <para>例: "12/4/2026" → "2026/12/4"、"12/4/2026 9:05" → "2026/12/4 9:05"、"2026/12/4" や "A-12/4/2026" はそのまま。
    /// 月が 13 以上、日が 32 以上のときは日付ではないので変えない。</para>
    /// <para>以前の版は、表示形式が「0.##」などの数値のセルを「1.」のまま入荷予定ファイルに書いていた
    /// （今の版は読み込むときに外す。<see cref="InputExcel.TrimTrailingDecimalPoint"/>）。
    /// そのまま比べると「1.」と「1」（空白を KeyBlankValues で 1 とみなしたものを含む）が別の行になるので、キーを作るときは外す。
    /// 外すのは値全体が数字（と桁区切りのカンマ、先頭の符号）で、最後が小数点のときだけ（例: "1." → "1"、"1,234." → "1,234"。"A1." はそのまま）。</para>
    /// </remarks>
    internal static string KeyValue(string value)
    {
        string v = value.Trim();
        if (IntegerWithPoint.IsMatch(v)) v = v[..^1];
        var m = UsDate.Match(v);
        if (!m.Success) return v;
        int month = int.Parse(m.Groups[1].Value), day = int.Parse(m.Groups[2].Value);
        if (month < 1 || month > 12 || day < 1 || day > 31) return v;
        return $"{int.Parse(m.Groups[3].Value)}/{month}/{day}" + v.Substring(m.Length);
    }

    // 最後に小数点だけが付いた整数（"1."、"-1,234."）
    private static readonly Regex IntegerWithPoint = new(@"^[+-]?[0-9][0-9,]*\.$", RegexOptions.CultureInvariant);

    // 米国形式の日付（M/d/yyyy）。後ろに時刻が続いてもよい（"12/4/2026 9:05"）
    private static readonly Regex UsDate = new(@"^([0-9]{1,2})/([0-9]{1,2})/([0-9]{4})(?=$|\s)", RegexOptions.CultureInvariant);

    /// <summary>
    /// 新しく作る入荷予定ファイルの列（状態・最終更新日の列は、この後で足す）。
    /// OutputColumns の列（この順番）と、分割した表にあって OutputColumns に無い列。
    /// </summary>
    /// <remarks>
    /// 分割した表の列ではなく OutputColumns で作るのは、手配情報（--tehai）で Excel に無い列を飛ばしたときや、
    /// その列が無い古い分割CSV から再構成したときにも、入荷予定ファイルにその列を作っておくため。
    /// 作っておかないと、後の受信ファイルにその列があっても「入荷予定ファイルに無い列」として取り込めない。
    /// </remarks>
    private static List<string> NewPlanHeader(Table incoming, Settings s) =>
        s.OutputColumns.Concat(incoming.Header.Where(h => !s.OutputColumns.Contains(h))).ToList();

    /// <summary>
    /// 入荷予定ファイルにある、別のオーダー番号の行のオーダー番号（最初の1つ）。無ければ null。
    /// </summary>
    /// <remarks>
    /// <para>オーダー番号の列の値が order と違い、しかもフォルダ名がその番号のフォルダにも見える（<see cref="OrderFolders.NameMatches"/>）
    /// ときだけ「別のオーダー」とする。"A/1" のフォルダ「A_1：東京」に来た "A_1" や、「A1-2-東京」に来た "A1" が対象。</para>
    /// <para>手で書いたメモ（「合計」など）や全角で打ち直した番号のように、このフォルダを指さない値は、別のオーダーとはしない
    /// （その行は今までどおり「完納」になるだけ）。</para>
    /// <para>大文字・小文字は区別しない（受信ファイルをオーダー番号で分けるときと同じ）。空の値と、オーダー番号の列が無いファイルは対象外。</para>
    /// </remarks>
    /// <param name="plan">入荷予定ファイルの表</param>
    /// <param name="s">設定</param>
    /// <param name="order">今回のオーダー番号</param>
    /// <param name="folderName">入荷予定ファイルがあるフォルダの名前（パスではなく名前だけ）</param>
    internal static string? OtherOrder(Table plan, Settings s, string order, string folderName)
    {
        int idx = plan.IndexOf(s.OrderNoColumn);
        if (idx < 0) return null;
        return plan.Rows
            .Select(r => idx < r.Count ? r[idx].Trim() : "")
            .Where(v => v.Length > 0 && !string.Equals(v, order, StringComparison.OrdinalIgnoreCase))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .FirstOrDefault(v => OrderFolders.NameMatches(s, folderName, v));
    }
}
