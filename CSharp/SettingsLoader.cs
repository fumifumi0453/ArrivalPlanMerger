using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>
/// settings.json の読み込みと、設定の確認。
/// </summary>
/// <remarks>
/// <para>読み込みは2段階に分けている。</para>
/// <list type="bullet">
///   <item><see cref="LoadRaw"/>: JSON として読むだけ（値の確認もパスの変換もしない）。ログの設定を取り出すのにも使う</item>
///   <item><see cref="Load"/>: LoadRaw で読んだ後、値を確認し、相対パスを絶対パスに変換する。本番の処理はこちらを使う</item>
/// </list>
/// </remarks>
internal static class SettingsLoader
{
    /// <summary>
    /// settings.json を JSON として読む。値の確認や相対パスの変換はしない。
    /// </summary>
    /// <remarks>
    /// <para>settings.json には // のコメントや、最後の項目の後ろのカンマを書いてもよい（手で編集しやすくするため）。</para>
    /// <para>項目名は大文字・小文字も含めて正確に書く必要がある。知らない項目名があるとエラーにする。</para>
    /// </remarks>
    /// <param name="path">settings.json のパス</param>
    /// <returns>読み込んだ設定（settings.json に書いていない項目は既定値）</returns>
    /// <exception cref="InvalidOperationException">JSON として読めないとき、知らない項目名があるとき</exception>
    internal static Settings LoadRaw(string path)
    {
        var json = File.ReadAllText(path, Encoding.UTF8);
        var opt = new JsonSerializerOptions
        {
            ReadCommentHandling = JsonCommentHandling.Skip,   // // や /* */ のコメントを読み飛ばす
            AllowTrailingCommas = true,                        // [ "A", "B", ] のような最後のカンマを許す
            // 知らない項目名はエラーにする（打ち間違いが黙って無視され、既定値で動いてしまうのを防ぐ）
            UnmappedMemberHandling = System.Text.Json.Serialization.JsonUnmappedMemberHandling.Disallow,
        };
        try
        {
            // ファイルの中身が "null" だけのときは null が返るので、それもエラーにする
            return JsonSerializer.Deserialize<Settings>(json, opt) ?? throw new InvalidOperationException("settings.json が読めません。");
        }
        catch (JsonException ex)
        {
            // JsonException のメッセージは英語で分かりにくいので、よくある原因を日本語で添える
            // （元のメッセージには行番号・位置が入っているので、それも残す）
            throw new InvalidOperationException(
                "settings.json を読めません。項目名の打ち間違いや、カンマ・括弧・\" の過不足がないか確認してください。"
                + Environment.NewLine + "  " + ex.Message, ex);
        }
    }

    /// <summary>
    /// settings.json を読み、値を確認して、相対パスを絶対パスに変換する。
    /// </summary>
    /// <remarks>
    /// <para>相対パスは exe の場所ではなく、exe を実行したときのカレントフォルダを基準にする。
    /// （例: バッチファイルで <c>cd /d D:\入荷</c> してから実行すると、"受信" は D:\入荷\受信 になる）</para>
    /// <para>OldFolder だけは特別で、フォルダ名だけ（"old" など、\ や / を含まない）なら
    /// 各オーダーフォルダの中のフォルダとして扱うため、ここでは変換しない。</para>
    /// </remarks>
    /// <param name="path">settings.json のパス</param>
    /// <returns>確認済みで、パスを絶対パスに変換した設定</returns>
    /// <exception cref="InvalidOperationException">設定に誤りがあるとき（誤りはすべてまとめてメッセージに入る）</exception>
    internal static Settings Load(string path)
    {
        var s = LoadRaw(path);
        Validate(s);

        // 相対パスは exe を実行したときのカレントフォルダを基準に絶対パスへ変換する
        // （どのフォルダを基準にしたかが後から分かるよう、ログに残す）
        string baseDir = Environment.CurrentDirectory;
        Log($"カレントフォルダ: {baseDir}");
        s.InputFolder     = ToFullPath(s.InputFolder, baseDir);
        s.ProcessedFolder = ToFullPath(s.ProcessedFolder, baseDir);
        s.OrderRootFolder = ToFullPath(s.OrderRootFolder, baseDir);
        // OldFolder は「フォルダ名だけ」なら各オーダーフォルダの中、
        // それ以外の相対パス（.\old や ..\old など）はカレントフォルダ基準
        // （絶対パスのときは Path.GetFullPath で変換しても同じパスのまま）
        if (!string.IsNullOrWhiteSpace(s.OldFolder) && s.OldFolder.IndexOfAny(new[] { '\\', '/' }) >= 0)
            s.OldFolder = ToFullPath(s.OldFolder, baseDir);

        // 受信フォルダと処理済フォルダが同じだと、毎回同じファイルを取り込み直してしまう
        // （絶対パスに変換した後で、末尾の \ の有無や大文字・小文字の違いを無視して比べる）
        if (string.Equals(s.InputFolder.TrimEnd('\\', '/'), s.ProcessedFolder.TrimEnd('\\', '/'), StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("settings.json の誤り: ProcessedFolder が InputFolder と同じです。別のフォルダを指定してください。");
        return s;
    }

    /// <summary>
    /// 設定の誤りを起動時にまとめて確認する。
    /// 誤ったまま動かすと、フォルダの取り違えや「新規」の消失など、後から気づきにくい問題になるため止める
    /// </summary>
    /// <remarks>
    /// 誤りを1つ見つけるたびに止めるのではなく、全部確認してからまとめて例外にする。
    /// 1つ直して実行したら次の誤りが出る、を繰り返さずに済むようにするため。
    /// </remarks>
    /// <exception cref="InvalidOperationException">誤りが1つ以上あったとき（全部の誤りを箇条書きでメッセージに入れる）</exception>
    private static void Validate(Settings s)
    {
        var errors = new List<string>();
        // ok が false なら message を誤りとして記録する
        void Require(bool ok, string message) { if (!ok) errors.Add(message); }

        // フォルダ・見出し行
        Require(!string.IsNullOrWhiteSpace(s.InputFolder), "InputFolder が空です。");
        Require(!string.IsNullOrWhiteSpace(s.ProcessedFolder),
            "ProcessedFolder が空です。受信ファイルを処理済フォルダへ移動しないと、次の実行で同じファイルを取り込み直して「新規」が消えるため、必ず指定してください。");
        Require(!string.IsNullOrWhiteSpace(s.OrderRootFolder), "OrderRootFolder が空です。");
        Require(s.HeaderRow >= 1, "HeaderRow は 1 以上にしてください。");

        // 列
        Require(s.OutputColumns.Count > 0, "OutputColumns が空です。");
        Require(!string.IsNullOrWhiteSpace(s.OrderNoColumn), "OrderNoColumn が空です。");
        // オーダー番号の列が入荷予定ファイルに無いと、フォルダ名にすると同じになる別のオーダー（"A/1" と "A_1" など）の行が
        // 混ざっても見分けられず、一方の行を上書きしたり「完納」にしたりしてしまう
        Require(string.IsNullOrWhiteSpace(s.OrderNoColumn) || s.OutputColumns.Contains(s.OrderNoColumn),
            $"OrderNoColumn の列「{s.OrderNoColumn}」が OutputColumns にありません。入荷予定ファイルで別のオーダーの行と見分けるために必要です。");
        // キー列が新しいファイルに無いと、全行が同じキーになって1行にまとまってしまう
        // （分割CSV は OutputColumns の列だけになるので、キー列は OutputColumns に入っている必要がある）
        var notInOutput = s.KeyColumns.Where(k => !s.OutputColumns.Contains(k)).ToList();
        Require(notInOutput.Count == 0, $"KeyColumns の列が OutputColumns にありません: {string.Join(", ", notInOutput)}");
        // キー列が空白のときの値。KeyColumns に無い列に書いても使われないので、打ち間違いとみなしてエラーにする
        var blankNotKey = s.KeyBlankValues.Keys.Where(k => !s.KeyColumns.Contains(k)).ToList();
        Require(blankNotKey.Count == 0, $"KeyBlankValues の列が KeyColumns にありません: {string.Join(", ", blankNotKey)}");
        // 値が空白だと「空白は空白として照合」になり、書いた意味が無い（空白の行は今までどおり取り込まれない）
        var blankEmpty = s.KeyBlankValues.Where(kv => string.IsNullOrWhiteSpace(kv.Value)).Select(kv => kv.Key).ToList();
        Require(blankEmpty.Count == 0, $"KeyBlankValues の値が空です: {string.Join(", ", blankEmpty)}");
        // 手配情報の列の写し方（--tehai）。列名が空だと写せず、写し先が重なるとどちらの値が入るか分からない
        Require(s.TehaiColumnMap.All(kv => !string.IsNullOrWhiteSpace(kv.Key) && !string.IsNullOrWhiteSpace(kv.Value)),
            "TehaiColumnMap に空の列名があります。");
        var mapDupTargets = s.TehaiColumnMap.Values.Where(v => !string.IsNullOrWhiteSpace(v))
            .GroupBy(v => v).Where(g => g.Count() > 1).Select(g => g.Key).ToList();
        Require(mapDupTargets.Count == 0, $"TehaiColumnMap の写し先が重なっています: {string.Join(", ", mapDupTargets)}");
        // 写し先は、入荷予定ファイルに取り込む列（OutputColumns）か、手配情報の抽出条件・オーダー名に使う列でないと、写しても何も変わらない
        // （列名の打ち間違いに気づけるよう、エラーにする）
        var tehaiFilterCols = (s.TehaiRowFilters ?? s.RowFilters ?? new List<RowFilter>())
            .Where(f => f != null).Select(f => f.Column).ToList();
        var mapUnused = s.TehaiColumnMap.Values
            .Where(v => !string.IsNullOrWhiteSpace(v) && !s.OutputColumns.Contains(v) && !tehaiFilterCols.Contains(v) && v != s.OrderNameColumn)
            .ToList();
        Require(mapUnused.Count == 0,
            $"TehaiColumnMap の写し先の列が OutputColumns にありません: {string.Join(", ", mapUnused)}（抽出条件・オーダー名にも使っていないので、写しても何も変わりません）");

        // 行の抽出条件。Operator の打ち間違いや正しくない正規表現は、行を判定するときに初めてエラーになるので、ここで確かめる
        Require(s.RowFilters != null, "RowFilters が null です。条件が無いときは [] にしてください。");
        ValidateFilters("RowFilters", s.RowFilters, errors);
        ValidateFilters("TehaiRowFilters", s.TehaiRowFilters, errors);

        // フォルダ名の形式。{order} が無い、または {name} より後ろにあると、オーダーフォルダの照合ができない
        // （既存フォルダは「フォルダ名の先頭がオーダー番号で決まる部分と一致するか」で探すため）
        string fmt = s.OrderFolderNameFormat ?? "";
        int orderAt = fmt.IndexOf("{order}", StringComparison.Ordinal);
        int nameAt = fmt.IndexOf("{name}", StringComparison.Ordinal);
        Require(orderAt >= 0, "OrderFolderNameFormat に {order} がありません。");
        Require(orderAt < 0 || nameAt < 0 || orderAt < nameAt, "OrderFolderNameFormat の {order} は {name} より前に置いてください。");
        // 完納の印が空だと、フォルダ名が変わらず「完納にしたかどうか」が区別できない
        Require(!s.CompleteMissingOrders || !string.IsNullOrWhiteSpace(s.CompletedFolderPrefix),
            "CompleteMissingOrders が true のときは CompletedFolderPrefix を空にできません。");
        // 例えば形式が "【完納】{order}" だと、作ったばかりのフォルダも完納済みに見えてしまう
        Require(string.IsNullOrEmpty(s.CompletedFolderPrefix) || !fmt.StartsWith(s.CompletedFolderPrefix, StringComparison.OrdinalIgnoreCase),
            "OrderFolderNameFormat が CompletedFolderPrefix で始まっています。すべてのフォルダが完納扱いになります。");

        // 状態の列・最終更新日の列
        // これらはツールが値を入れる列なので、受信ファイルから取り込む列（OutputColumns）と重なってはいけない
        // また「新規」と「完納」が同じ文字だと、行の色や上書きの判定が区別できない
        Require(!string.IsNullOrWhiteSpace(s.StatusColumn), "StatusColumn が空です。");
        Require(!string.IsNullOrWhiteSpace(s.LastUpdatedColumn), "LastUpdatedColumn が空です。");
        Require(s.StatusColumn != s.LastUpdatedColumn, "StatusColumn と LastUpdatedColumn が同じです。");
        Require(!s.OutputColumns.Contains(s.StatusColumn), "StatusColumn が OutputColumns に含まれています。");
        Require(!s.OutputColumns.Contains(s.LastUpdatedColumn), "LastUpdatedColumn が OutputColumns に含まれています。");
        Require(!string.IsNullOrWhiteSpace(s.NewText), "NewText が空です。");
        Require(!string.IsNullOrWhiteSpace(s.CompletedText), "CompletedText が空です。");
        Require(s.NewText != s.CompletedText, "NewText と CompletedText が同じです。");
        // 日時の書式は、実際に今の日時を書式に当てはめてみて確認する（マージの途中で失敗しないよう、ここで確かめる）
        try { _ = DateTime.Now.ToString(s.LastUpdatedFormat); }
        catch (FormatException) { errors.Add($"LastUpdatedFormat「{s.LastUpdatedFormat}」が日時の書式として正しくありません。"); }

        // 色（"#RRGGBB" の16進数6桁。空なら色を付けない）
        foreach (var (key, value) in new[] { ("AddedRowColor", s.AddedRowColor), ("UntouchedRowColor", s.UntouchedRowColor) })
            Require(string.IsNullOrWhiteSpace(value) || Regex.IsMatch(value.Trim(), "^#[0-9A-Fa-f]{6}$"),
                $"{key}「{value}」は \"#RRGGBB\" の形式で書いてください。");

        // バックアップ・ファイル名
        // BackupFolder が空だと、バックアップがオーダーフォルダの直下に作られて散らかるので、世代を残すときは必須
        Require(s.BackupGenerations <= 0 || !string.IsNullOrWhiteSpace(s.BackupFolder),
            "BackupGenerations が 1 以上のときは BackupFolder を空にできません。");
        Require(!string.IsNullOrWhiteSpace(s.SplitFileNameFormat), "SplitFileNameFormat が空です。");
        Require(!string.IsNullOrWhiteSpace(s.PlanFileName), "PlanFileName が空です。");

        // 誤りがあれば、1行に1つずつ「・」を付けてまとめて出す
        if (errors.Count > 0)
            throw new InvalidOperationException("settings.json の誤り:" + Environment.NewLine
                + string.Join(Environment.NewLine, errors.Select(e => "  ・" + e)));
    }

    /// <summary>
    /// 相対パスを baseDir 基準の絶対パスにする。絶対パスならそのまま（"." や ".." は整理される）。
    /// 空のときは空のまま返す（空かどうかの確認は <see cref="Validate"/> で行うため、ここではエラーにしない）。
    /// </summary>
    /// <summary>抽出条件（RowFilters・TehaiRowFilters）の書き方を確かめ、誤りを errors に書き足す。</summary>
    /// <param name="name">設定の項目名（エラーのメッセージに使う）</param>
    /// <param name="filters">抽出条件。null なら確かめない</param>
    /// <param name="errors">誤りを書き足すリスト</param>
    private static void ValidateFilters(string name, List<RowFilter>? filters, List<string> errors)
    {
        if (filters == null) return;
        for (int i = 0; i < filters.Count; i++)
        {
            var f = filters[i];
            string at = $"{name} の {i + 1} 件目";
            if (f == null) { errors.Add($"{at}が空（null）です。"); continue; }
            if (string.IsNullOrWhiteSpace(f.Column)) errors.Add($"{at}: Column が空です。");
            string op = (f.Operator ?? "").ToLowerInvariant();
            if (!RowFilter.Operators.Contains(op))
            {
                errors.Add($"{at}: Operator「{f.Operator}」は使えません（使えるのは {string.Join(" / ", RowFilter.OperatorNames)}）。");
                continue;
            }
            if (op is "in" or "notin")
            {
                if (f.Values == null || f.Values.Count == 0 || f.Values.Any(v => v == null))
                    errors.Add($"{at}: Operator が {f.Operator} のときは、Values に値を1つ以上書いてください（null は書けません）。");
            }
            else if (op is "equals" or "notequals" or "contains" or "notcontains" or "regex")
            {
                if (f.Value == null) errors.Add($"{at}: Value が null です。");
                else if (op == "regex")
                {
                    try { _ = new Regex(f.Value, RegexOptions.IgnoreCase); }
                    catch (ArgumentException ex) { errors.Add($"{at}: Value「{f.Value}」は正規表現として正しくありません（{ex.Message}）。"); }
                }
            }
        }
    }

    private static string ToFullPath(string path, string baseDir) =>
        string.IsNullOrWhiteSpace(path) ? path : Path.GetFullPath(path, baseDir);

    /// <summary>
    /// 設定の CsvEncoding の名前から文字コードを返す。
    /// </summary>
    /// <remarks>
    /// <list type="bullet">
    ///   <item>"utf-8" / "utf8" → UTF-8（BOM なし）</item>
    ///   <item>"utf-8-bom" / "utf8bom" → UTF-8（BOM あり。Excel で CSV をダブルクリックして開くと文字化けしない）</item>
    ///   <item>それ以外 → .NET の名前で探す（"shift_jis" など）。Shift_JIS を使うには、
    ///         Main で CodePagesEncodingProvider を登録しておく必要がある</item>
    /// </list>
    /// <para>大文字・小文字は区別しない。</para>
    /// </remarks>
    /// <exception cref="ArgumentException">知らない文字コード名のとき</exception>
    internal static Encoding GetEncoding(string name) => name.ToLowerInvariant() switch
    {
        "utf-8" or "utf8" => new UTF8Encoding(false),
        "utf-8-bom" or "utf8bom" => new UTF8Encoding(true),
        _ => Encoding.GetEncoding(name),
    };
}
