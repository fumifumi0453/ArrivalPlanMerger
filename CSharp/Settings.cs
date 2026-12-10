namespace ArrivalPlanMerger;

/// <summary>
/// 設定ファイル（settings.json）の内容。
/// </summary>
/// <remarks>
/// <para>settings.json の項目名とこのクラスのプロパティ名は同じです。
/// settings.json に無い項目は、ここに書いた初期値になります。
/// 逆に、ここに無い項目名が settings.json にあると、打ち間違いとみなして起動時にエラーにします
/// （<see cref="SettingsLoader.LoadRaw"/> を参照）。</para>
/// <para>フォルダのパスは、絶対パスでも、exe を実行したときのカレントフォルダからの相対パスでも書けます。
/// 相対パスは <see cref="SettingsLoader.Load"/> で絶対パスに直します。</para>
/// <para>値の組み合わせが正しいか（必須の項目が空でないか、など）は <c>SettingsLoader.Validate</c> で確認します。</para>
/// </remarks>
public sealed class Settings
{
    /// <summary>
    /// 設定を複製する（項目の値だけを写す浅い複製。リストは元と同じものを指すので、変更しないこと）。
    /// 再構成（<see cref="PlanRebuilder"/>）で、作業用のファイルにはバックアップを取らない設定を作るのに使う。
    /// </summary>
    internal Settings Clone() => (Settings)MemberwiseClone();

    // ----------------------------------------------------------------
    // 受信ファイル（取り込む Excel）
    // ----------------------------------------------------------------

    /// <summary>処理対象の Excel（*.xlsx）を置くフォルダ。この直下のファイルだけを読む（サブフォルダは見ない）。</summary>
    public string InputFolder { get; set; } = "";

    /// <summary>
    /// 処理が終わった Excel の移動先。必須。
    /// 移動しないと次の実行で同じファイルを取り込み直してしまい、追加した行の「新規」が消えるため、空にはできない。
    /// InputFolder と同じフォルダも不可（サブフォルダならよい）。
    /// </summary>
    public string ProcessedFolder { get; set; } = "";

    /// <summary>受信 Excel の読み込むシート名。空なら先頭のシート。</summary>
    public string SheetName { get; set; } = "";

    /// <summary>
    /// 受信 Excel の見出し行の行番号（1始まり）。
    /// 例えば 3 にすると、1〜2行目（表題など）は読まずに、3行目を見出し、4行目以降をデータとして読む。
    /// </summary>
    public int HeaderRow { get; set; } = 1;

    // ----------------------------------------------------------------
    // 列・行の選び方とオーダー番号
    // ----------------------------------------------------------------

    /// <summary>
    /// 分割CSVと入荷予定ファイルに残す列の名前（受信 Excel の見出しと同じ名前）。この順番で出力する。
    /// OrderNoColumn の列と KeyColumns に書いた列は、必ずここにも入れること（無いと起動時にエラー）。
    /// </summary>
    public List<string> OutputColumns { get; set; } = new();

    /// <summary>
    /// 受信 Excel に OutputColumns の列が無くても取り込むか。false（既定）なら、列が足りない受信ファイルはエラーにする。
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
    /// </remarks>
    public bool AllowMissingColumns { get; set; }

    /// <summary>
    /// オーダー番号の列名。この列の値ごとに分割CSVとオーダー別フォルダを分ける。値が空の行は読み飛ばす。
    /// OutputColumns にも入れること（入荷予定ファイルで別のオーダーの行と見分けるため。無いと起動時にエラー）。
    /// </summary>
    public string OrderNoColumn { get; set; } = "";

    /// <summary>
    /// オーダー名の列名。オーダー別フォルダの名前に使う（OrderFolderNameFormat の {name}）。
    /// OutputColumns に入っていない列でもよい。空ならオーダー名を使わない。
    /// 同じオーダー番号の行でオーダー名が違うときは、最初に見つかった空でない値を使う。
    /// </summary>
    public string OrderNameColumn { get; set; } = "";

    /// <summary>
    /// 残す行の条件。すべての条件を満たす行だけを残す（AND）。空なら全行を残す。
    /// 条件の列は OutputColumns に無い列でもよい（受信 Excel の全列で判定する）。
    /// </summary>
    public List<RowFilter> RowFilters { get; set; } = new();

    // ----------------------------------------------------------------
    // オーダー別フォルダ
    // ----------------------------------------------------------------

    /// <summary>オーダー別フォルダの親フォルダ。この直下に「オーダー番号：オーダー名」のフォルダを置く。</summary>
    public string OrderRootFolder { get; set; } = "";

    /// <summary>オーダー別フォルダが無いときに作るか。false なら、そのオーダーは取り込まずにログに警告を出す。</summary>
    public bool CreateOrderFolderIfMissing { get; set; } = true;

    /// <summary>
    /// オーダー別フォルダ名の形式。{order} がオーダー番号、{name} がオーダー名に置き換わる。
    /// 区切りの「：」は全角（Windows のフォルダ名に半角の「:」は使えない）。
    /// {order} は必須で、{name} より前に置くこと（フォルダの照合を「番号＋区切り」で始まるかで行うため）。
    /// </summary>
    public string OrderFolderNameFormat { get; set; } = "{order}：{name}";

    /// <summary>
    /// 今回の実行で分割ファイルが1つも作られなかったオーダー（受信 Excel に載っていなかったオーダー）の
    /// フォルダ名の前に、完納の印（CompletedFolderPrefix）を付けるか。フォルダの中のファイルは触らない。
    /// </summary>
    public bool CompleteMissingOrders { get; set; } = true;

    /// <summary>完納にしたフォルダ名の前に付ける文字。完納になったオーダーがまた来たら、この文字を外して使う。</summary>
    public string CompletedFolderPrefix { get; set; } = "【完納】";

    /// <summary>
    /// 分割CSVのファイル名。{order} がオーダー番号、{timestamp} が処理した日時（yyyyMMdd_HHmmss）に置き換わる。
    /// 同じ名前のファイルがあるときは _2, _3 … を付ける。
    /// </summary>
    public string SplitFileNameFormat { get; set; } = "{order}_{timestamp}.csv";

    /// <summary>
    /// マージに使い終わった分割CSVの移動先。
    /// 「old」のようにフォルダ名だけなら、各オーダーフォルダの中のそのフォルダ。
    /// 「.\old」のように \ を含めて書くと、カレントフォルダ基準のフォルダの中に、オーダーフォルダ名のフォルダを作って移動する。
    /// </summary>
    public string OldFolder { get; set; } = "old";

    // ----------------------------------------------------------------
    // 入荷予定ファイル
    // ----------------------------------------------------------------

    /// <summary>
    /// 各オーダーフォルダの中の入荷予定ファイル名（Excel）。
    /// 無いときは、同じ名前の .csv（以前の版の入荷予定ファイル）があればその内容を引き継いで作る。
    /// </summary>
    public string PlanFileName { get; set; } = "入荷予定.xlsx";

    /// <summary>
    /// 入荷予定の表のシート名。新しく作るときはこの名前にし、読み書きするときはこの名前のシートを使う
    /// （無ければ先頭のシート）。Excel で「シートの挿入」をすると新しいシートは左側に入るので、
    /// 先頭のシートを決め打ちせずに名前で探す。
    /// </summary>
    public string PlanSheetName { get; set; } = "入荷予定";

    /// <summary>最終更新日の列名。入荷予定ファイルに無ければ、最後の列に追加する。</summary>
    public string LastUpdatedColumn { get; set; } = "最終更新日";

    /// <summary>最終更新日の書式（.NET の日時書式）。行を追加・上書きしたときに、この書式で現在時刻を入れる。</summary>
    public string LastUpdatedFormat { get; set; } = "yyyy/MM/dd HH:mm:ss";

    /// <summary>
    /// 状態の列名。入荷予定ファイルに無ければ、先頭の列に追加する。
    /// 追加した行 = NewText、上書きした行 = 空、今回更新しなかった行 = CompletedText を入れる。
    /// </summary>
    public string StatusColumn { get; set; } = "状態";

    /// <summary>今回のマージで更新しなかった行（受信 Excel に載っていなかった行）の状態の列に入れる文字。</summary>
    public string CompletedText { get; set; } = "完納";

    /// <summary>
    /// 今回のマージで新しく追加した行の状態の列に入れる文字。
    /// 後の受信ファイルでその行が上書きされたら消す（同じ実行の中の、次の受信ファイルでの上書きでも消す）。
    /// </summary>
    public string NewText { get; set; } = "新規";

    /// <summary>状態が CompletedText（完納）の行の背景色。"#RRGGBB" の形式。空なら色を付けない。</summary>
    public string UntouchedRowColor { get; set; } = "#D9D9D9";

    /// <summary>状態が NewText（新規）の行の背景色。"#RRGGBB" の形式。空なら色を付けない。</summary>
    public string AddedRowColor { get; set; } = "#FFFF00";

    /// <summary>
    /// 入荷予定ファイルの行と受信 Excel の行を「同じ行」とみなすための列（例: オーダー番号と品番）。
    /// 値が同じ行は上書き、無い行は追加する。比較では前後の空白を無視し、大文字・小文字を区別しない。
    /// 空なら、入荷予定ファイルと受信 Excel の両方にある列すべてで判定する。
    /// どれか1つでも値が空の行（例: 品番が空）は、照合にも取り込みにも使わない（<see cref="KeyBlankValues"/> に書いた列は除く）。
    /// </summary>
    public List<string> KeyColumns { get; set; } = new();

    /// <summary>
    /// キー列が空白のときに、照合で使う値（列名 → 値）。
    /// </summary>
    /// <remarks>
    /// <para>例: <c>{ "分納回数": "1" }</c> なら、分納回数が空白の行は「1」として照合する。
    /// 空白の行と「1」の行は同じ行として上書きされる（「2」の行は別の行）。</para>
    /// <para>ここに書いた列は、空白でも「キーが空」にならないので、行は取り込まれる。</para>
    /// <para>読み替えるのは比べるときだけ。セルには受信ファイルの値がそのまま入る（空白なら空白のまま）。</para>
    /// <para>列は <see cref="KeyColumns"/> にも入れておくこと（無いと起動時にエラー）。値を空にするのもエラー。</para>
    /// <para>既存の入荷予定ファイルにこの列が無いときは、最終更新日の列の前に足す。
    /// 足した列は空白なので、今までの行は「1」として照合される（KeyColumns に後から足しても、既存のファイルがエラーにならない）。</para>
    /// </remarks>
    public Dictionary<string, string> KeyBlankValues { get; set; } = new();

    // ----------------------------------------------------------------
    // 文字コード・ログ・バックアップ
    // ----------------------------------------------------------------

    /// <summary>分割CSVと、以前の版の入荷予定ファイル（CSV）の文字コード。shift_jis / utf-8 / utf-8-bom。</summary>
    public string CsvEncoding { get; set; } = "shift_jis";

    /// <summary>ログの保存日数。起動するたびに、最終更新がこれより前のログファイルを削除する。0 なら削除しない。</summary>
    public int LogRetentionDays { get; set; } = 30;

    /// <summary>
    /// 1ファイルあたりのログの上限サイズ（KB）。起動したときにその日のログがこれを超えていたら、
    /// yyyyMMdd_1.log, _2.log … と新しいファイルに切り替える。0 なら上限なし。
    /// </summary>
    public int LogMaxSizeKB { get; set; } = 1024;

    /// <summary>
    /// 入荷予定ファイルのバックアップを残す世代数。マージする前に日時付きでコピーし、
    /// 受信ファイルの処理が成功したら、新しいものからこの数だけ残して古いものを消す。0 ならバックアップしない。
    /// </summary>
    public int BackupGenerations { get; set; } = 10;

    /// <summary>バックアップの保存先。各オーダーフォルダの中のフォルダ名。</summary>
    public string BackupFolder { get; set; } = "backup";
}

/// <summary>
/// 行の抽出条件（settings.json の RowFilters の1件分）。
/// </summary>
/// <example>
/// settings.json の書き方の例:
/// <code>
/// { "Column": "数量", "Operator": "NotEmpty" }
/// { "Column": "区分", "Operator": "In", "Values": [ "入荷", "追加" ] }
/// { "Column": "品番", "Operator": "Regex", "Value": "^A-" }
/// </code>
/// </example>
public sealed class RowFilter
{
    /// <summary>判定する列名（受信 Excel の見出し）。OutputColumns に無い列も指定できる。</summary>
    public string Column { get; set; } = "";

    /// <summary>
    /// 比べ方。
    /// Equals（一致）/ NotEquals（不一致）/ Contains（含む）/ NotContains（含まない）/
    /// In（Values のどれかと一致）/ NotIn（Values のどれとも不一致）/ Empty（空）/ NotEmpty（空でない）/
    /// Regex（Value の正規表現に一致）。大文字・小文字は区別しない。
    /// </summary>
    public string Operator { get; set; } = "Equals";

    /// <summary>比較する値（Equals / NotEquals / Contains / NotContains / Regex で使う）。</summary>
    public string Value { get; set; } = "";

    /// <summary>比較する値の一覧（In / NotIn で使う）。</summary>
    public List<string> Values { get; set; } = new();

    private const StringComparison IgnoreCase = StringComparison.OrdinalIgnoreCase;

    /// <summary>セルの値がこの条件を満たすか。</summary>
    /// <param name="cell">判定するセルの値。前後の空白は無視する（null は空として扱う）。</param>
    /// <exception cref="InvalidOperationException">Operator が上のどれでもないとき。</exception>
    public bool IsMatch(string cell)
    {
        cell = (cell ?? "").Trim();
        return Operator.ToLowerInvariant() switch
        {
            // 大文字・小文字は区別しない（例: "abc" と "ABC" は一致とみなす）
            "equals"      => string.Equals(cell, Value, IgnoreCase),
            "notequals"   => !string.Equals(cell, Value, IgnoreCase),
            "contains"    => cell.Contains(Value, IgnoreCase),
            "notcontains" => !cell.Contains(Value, IgnoreCase),
            // Values の各値も前後の空白を無視して比べる
            "in"          => Values.Any(v => string.Equals(cell, v.Trim(), IgnoreCase)),
            "notin"       => !Values.Any(v => string.Equals(cell, v.Trim(), IgnoreCase)),
            "empty"       => cell.Length == 0,
            "notempty"    => cell.Length > 0,
            // 正規表現は部分一致（全体と一致させたいときは ^ と $ を付ける）
            "regex"       => System.Text.RegularExpressions.Regex.IsMatch(cell, Value,
                                 System.Text.RegularExpressions.RegexOptions.IgnoreCase),
            _ => throw new InvalidOperationException($"RowFilters の Operator「{Operator}」は使えません。"),
        };
    }
}
