namespace ArrivalPlanMerger;

/// <summary>見出し付きの表データ</summary>
public sealed class Table
{
    public List<string> Header { get; } = new();
    public List<List<string>> Rows { get; } = new();
    /// <summary>読み込むときに飛ばした空行のシート上の行番号（入荷予定ファイルを読んだときだけ）</summary>
    public List<int> BlankSheetRows { get; } = new();

    public int IndexOf(string column) => Header.FindIndex(h => h == column);
}
