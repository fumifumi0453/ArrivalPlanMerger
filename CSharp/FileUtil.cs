using System.Text.RegularExpressions;

namespace ArrivalPlanMerger;

/// <summary>ファイル名などの小さな部品</summary>
internal static class FileUtil
{
    /// <summary>同じ名前のファイルがあれば _2, _3 … を付けた名前を返す</summary>
    /// <remarks>
    /// 例: old\A1_20261204_093000.csv があれば old\A1_20261204_093000_2.csv、それもあれば _3 …。
    /// ファイルを上書きして、前のファイルを消してしまわないために使う。
    /// （名前を決めてからファイルを作るまでの間に、ほかのプロセスが同じ名前で作ることは考えていない。二重起動はロックで防いでいる）
    /// </remarks>
    /// <param name="path">使いたいファイルのパス</param>
    /// <returns>まだ無いファイルのパス（path が無ければ path のまま）</returns>
    internal static string UniquePath(string path)
    {
        if (!File.Exists(path)) return path;
        string dir = Path.GetDirectoryName(path)!;
        string name = Path.GetFileNameWithoutExtension(path);
        string ext = Path.GetExtension(path);
        for (int n = 2; ; n++)
        {
            string p = Path.Combine(dir, $"{name}_{n}{ext}");
            if (!File.Exists(p)) return p;
        }
    }

    /// <summary>
    /// ファイル名・フォルダ名に使えない文字を _ に置き換える。
    /// </summary>
    /// <remarks>
    /// Windows で使えない文字（\ / : * ? " &lt; &gt; | と制御文字）が対象。
    /// 例: オーダー番号 "A1/2" → "A1_2"。
    /// 全角の「：」は使える文字なので、そのまま残る（オーダーフォルダ名の区切りに全角を使っているのはこのため）。
    /// </remarks>
    internal static string SanitizeFileName(string name)
    {
        foreach (var c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
        return name;
    }

    /// <summary>
    /// ファイル・フォルダを作るときの名前にする。<see cref="SanitizeFileName"/> に加えて、Windows で困る名前も直す。
    /// </summary>
    /// <remarks>
    /// <list type="bullet">
    ///   <item>末尾の「.」と空白は _ にする。Windows は末尾の「.」と空白を無視するので、
    ///         "A1." が "A1" と同じフォルダになったり、".." が親フォルダになったりするため</item>
    ///   <item>予約名（CON・PRN・AUX・NUL・COM1〜9・LPT1〜9。"CON.csv" のような拡張子付きも）は前に _ を付ける。
    ///         Windows ではファイル名・フォルダ名に使えないため</item>
    ///   <item>空なら "_"</item>
    /// </list>
    /// <para>例: "A1." → "A1_"、".." → "__"、"CON" → "_CON"</para>
    /// <para>名前の先頭部分だけを比べるとき（既存フォルダの照合）は、末尾が変わると比べられないので <see cref="SanitizeFileName"/> を使う。</para>
    /// </remarks>
    internal static string SafeFileName(string name)
    {
        var chars = SanitizeFileName(name).ToCharArray();
        for (int i = chars.Length - 1; i >= 0 && (chars[i] == '.' || chars[i] == ' '); i--)
            chars[i] = '_';
        string safe = chars.Length == 0 ? "_" : new string(chars);
        if (ReservedNames.Contains(safe.Split('.')[0].TrimEnd()))
            safe = "_" + safe;
        return safe;
    }

    /// <summary>
    /// <see cref="SafeFileName"/> が予約名のために前に付けた _ を外した名前（付いていなければそのまま）。
    /// </summary>
    /// <remarks>
    /// 既存フォルダの名前を、オーダー番号で決まる先頭部分（<see cref="SanitizeFileName"/> で作る）と比べるときに使う。
    /// 例: "_CON.1：東京" → "CON.1：東京"、"_A1：東京" → "_A1：東京"（A1 は予約名ではないので、そのまま）
    /// </remarks>
    internal static string StripReservedMark(string name) =>
        name.Length > 1 && name[0] == '_' && ReservedNames.Contains(name.Substring(1).Split('.')[0].TrimEnd())
            ? name.Substring(1) : name;

    /// <summary>Windows の予約名（ファイル名・フォルダ名に使えない名前）。大文字・小文字は区別しない</summary>
    private static readonly HashSet<string> ReservedNames = new(
        new[] { "CON", "PRN", "AUX", "NUL" }
            .Concat(Enumerable.Range(1, 9).Select(i => $"COM{i}"))
            .Concat(Enumerable.Range(1, 9).Select(i => $"LPT{i}")),
        StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// 名前順に並べるためのキー。半角数字の並びを20桁にそろえて、数値として比べられるようにする
    /// （例: "入荷2" → "入荷00000000000000000002"、"入荷10" → "入荷00000000000000000010"）
    /// 大文字・小文字を区別しない文字コード順（PowerShell版と同じ並び）
    /// </summary>
    /// <remarks>
    /// そのまま文字列として比べると "入荷10" が "入荷2" より前になる（"1" &lt; "2" のため）。
    /// 0 で桁をそろえると、文字列として比べても数値の大きさの順になる。
    /// 20桁を超える数字の並びは、そろえずにそのまま（そこまで長い番号は想定していない）。
    /// </remarks>
    internal static string NaturalSortKey(string name) =>
        Regex.Replace(name, "[0-9]+", m => m.Value.PadLeft(20, '0'));

    /// <summary>Excel で開いていても読めるように共有モードで全体を読む</summary>
    /// <remarks>
    /// File.ReadAllBytes は、ほかのプログラムが書き込み用に開いているファイルを読めないことがあるので、
    /// FileShare.ReadWrite を指定して開く。エラーで元に戻すための、入荷予定ファイルの変更前の中身を取っておくのに使う。
    /// </remarks>
    internal static byte[] ReadAllBytesShared(string path)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var ms = new MemoryStream();
        fs.CopyTo(ms);
        return ms.ToArray();
    }
}
