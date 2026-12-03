using System.Text;
using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>入荷予定ファイルへのマージ（同じキーの行は上書き、無ければ追加）</summary>
internal static class PlanMerger
{
    internal static (int added, int updated) Merge(string planPath, Table incoming, Settings s, Encoding enc,
                                                          PlanRunState run, FileChanges changes)
    {
        Table plan;
        string csvPath = Path.ChangeExtension(planPath, ".csv");
        if (File.Exists(planPath))
        {
            plan = PlanFile.Read(planPath, s);
            string? backup = PlanBackup.Create(planPath, s);
            if (backup != null) changes.CreatedBackups.Add(backup);
        }
        else if (File.Exists(csvPath))
        {
            // 以前の CSV 版の入荷予定ファイルがあれば、その内容を引き継いで Excel にする
            plan = CsvFile.Read(csvPath, enc);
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


        PlanFile.Write(planPath, plan, s, statusIdx, statusInserted, lastUpdatedInserted ? lastUpdatedIdx : -1);
        return (added, updated);
    }
}
