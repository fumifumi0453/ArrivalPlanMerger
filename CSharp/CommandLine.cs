namespace ArrivalPlanMerger;

/// <summary>
/// 起動時の引数を読んだ結果。
/// </summary>
/// <remarks>
/// <para>-- で始まるものは切り替え（順番は自由。大文字・小文字は区別しない）、それ以外は位置の引数。</para>
/// <list type="bullet">
///   <item><c>--rebuild</c>: 再構成（位置の引数は、作り直すオーダー番号）</item>
///   <item><c>--tehai</c>: 手配情報をマージ。受信フォルダの Excel を手配情報として読む（通常の処理だけ）</item>
///   <item><c>--settings パス</c>: settings.json のパス</item>
/// </list>
/// <para>通常の処理では、位置の引数の1つ目が settings.json のパス（今までどおり）。</para>
/// <para>引数の誤りは、ここでは例外にせず <see cref="ErrorMessage"/> に入れておく。
/// 打ち間違いを黙って無視しないよう、呼び出し元でログを開いてからエラーにするため。</para>
/// </remarks>
internal sealed class CommandLine
{
    /// <summary>再構成（--rebuild）か。</summary>
    public bool Rebuild { get; private set; }

    /// <summary>手配情報をマージ（--tehai）か。</summary>
    public bool Tehai { get; private set; }

    /// <summary>引数で指定した settings.json のパス。指定が無ければ null。</summary>
    public string? SettingsPath { get; private set; }

    /// <summary>再構成で作り直すオーダー番号。空なら全オーダー（再構成でないときも空）。</summary>
    public List<string> RebuildOrders { get; } = new();

    /// <summary>引数の誤り（最初の1つ）。誤りが無ければ null。</summary>
    public string? ErrorMessage { get; private set; }

    /// <summary>引数を読む。</summary>
    /// <param name="args">Main の引数</param>
    internal static CommandLine Parse(string[] args)
    {
        var cl = new CommandLine();
        var positional = new List<string>();
        for (int i = 0; i < args.Length; i++)
        {
            string a = args[i].Trim();
            if (a.Length == 0) continue;
            if (string.Equals(a, "--rebuild", StringComparison.OrdinalIgnoreCase)) cl.Rebuild = true;
            else if (string.Equals(a, "--tehai", StringComparison.OrdinalIgnoreCase)) cl.Tehai = true;
            else if (string.Equals(a, "--settings", StringComparison.OrdinalIgnoreCase))
            {
                if (i + 1 >= args.Length || args[i + 1].Trim().Length == 0)
                    cl.ErrorMessage ??= "--settings の後に settings.json のパスがありません。";
                else if (cl.SettingsPath != null)
                    cl.ErrorMessage ??= "--settings が2回あります。";
                else
                    cl.SettingsPath = args[i + 1];
                i++;   // パスを読み飛ばす
            }
            else if (a.StartsWith("--")) cl.ErrorMessage ??= $"知らない引数です: {a}（使えるのは --rebuild、--tehai、--settings パス）";
            else positional.Add(a);
        }

        if (cl.Rebuild)
        {
            cl.RebuildOrders.AddRange(positional);
        }
        else if (positional.Count > 0)
        {
            // 通常の処理で書ける位置の引数は、settings.json のパス1つだけ
            if (cl.SettingsPath != null)
                cl.ErrorMessage ??= $"settings.json のパスが2つあります（--settings と {positional[0]}）。";
            else
                cl.SettingsPath = positional[0];
            if (positional.Count > 1)
                cl.ErrorMessage ??= $"余分な引数です: {string.Join(" ", positional.Skip(1))}（通常の処理で書ける位置の引数は、settings.json のパス1つだけです）";
        }
        return cl;
    }
}
