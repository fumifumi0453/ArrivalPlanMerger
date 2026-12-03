using System.Text.RegularExpressions;

namespace ArrivalPlanMerger;

/// <summary>ファイル名などの小さな部品</summary>
internal static class FileUtil
{
    /// <summary>同じ名前のファイルがあれば _2, _3 … を付けた名前を返す</summary>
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

    internal static string SanitizeFileName(string name)
    {
        foreach (var c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
        return name;
    }

    /// <summary>
    /// 名前順に並べるためのキー。半角数字の並びを20桁にそろえて、数値として比べられるようにする
    /// （例: "入荷2" → "入荷00000000000000000002"、"入荷10" → "入荷00000000000000000010"）
    /// 大文字・小文字を区別しない文字コード順（PowerShell版と同じ並び）
    /// </summary>
    internal static string NaturalSortKey(string name) =>
        Regex.Replace(name, "[0-9]+", m => m.Value.PadLeft(20, '0'));

    /// <summary>Excel で開いていても読めるように共有モードで全体を読む</summary>
    internal static byte[] ReadAllBytesShared(string path)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var ms = new MemoryStream();
        fs.CopyTo(ms);
        return ms.ToArray();
    }
}
