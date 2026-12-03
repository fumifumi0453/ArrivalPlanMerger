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
