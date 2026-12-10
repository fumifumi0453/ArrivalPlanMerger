using System.Text.RegularExpressions;
using static ArrivalPlanMerger.Logger;

namespace ArrivalPlanMerger;

/// <summary>
/// オーダー別フォルダ（検索・作成・名前の付け直し・完納の印）。
/// </summary>
/// <remarks>
/// <para>オーダー別フォルダは OrderRootFolder の直下にあり、名前は OrderFolderNameFormat（既定は「{order}：{name}」）で決まる。
/// 例: オーダー番号 A1_2、オーダー名 東京工場 → 「A1_2：東京工場」</para>
/// <para>フォルダの名前は、次のように変わっていく。</para>
/// <code>
///   （以前の形式）A1_2 / A1_2__東京工場 / [A1_2]東京工場
///        ↓ そのオーダーが来たときに付け直す
///   A1_2：東京工場
///        ↓ 来なかった回の最後に、完納の印を付ける
///   【完納】A1_2：東京工場
///        ↓ また来たら、印を外す
///   A1_2：東京工場
/// </code>
/// <para>フォルダ名に使えない文字（\ / : * ? " &lt; &gt; | など）は _ に置き換える。
/// 末尾の「.」と空白や、CON などの予約名も _ で直す（<see cref="FileUtil.SafeFileName"/>）。</para>
/// </remarks>
internal static class OrderFolders
{
    /// <summary>
    /// オーダー別フォルダを探す。無ければ作る。
    /// ・「オーダー番号：オーダー名」のフォルダがあればそれを使う
    /// ・オーダー名が違うフォルダや、以前の形式（「番号」だけ、「番号__名前」、「[番号]名前」）のフォルダがあれば、名前を付け直して使う
    /// </summary>
    /// <param name="s">設定</param>
    /// <param name="order">オーダー番号</param>
    /// <param name="name">オーダー名（無ければ空文字）</param>
    /// <param name="ctx">実行全体で共有する情報（この実行で使ったフォルダを覚えておく）</param>
    /// <param name="changes">この受信ファイルで行った変更の記録（新しく作ったフォルダを書き足す）</param>
    /// <returns>オーダー別フォルダのパス。フォルダが無く、作らない設定のときは null</returns>
    /// <exception cref="InvalidOperationException">この実行で先に処理した別のオーダー番号と、同じフォルダになるとき</exception>
    internal static string? Get(Settings s, string order, string name, RunContext ctx, FileChanges changes)
    {
        string desiredName = OrderFolderName(s, order, name);

        // 別のオーダー番号が同じフォルダにならないか確かめる
        // （フォルダ名に使えない文字は _ に置き換えるので、"A/1" と "A_1" は同じフォルダになる。
        //   そのまま進むと、先のオーダーのフォルダの名前を付け直して、2つのオーダーの行を1つの入荷予定ファイルに混ぜてしまう）
        // 前回までの実行で作ったフォルダとの重なりは、フォルダを探すとき（FindOrCreate）とマージのとき（PlanMerger.Merge）に、
        // 入荷予定ファイルのオーダー番号で確かめる
        // 既にこの実行で使ったオーダーは、使い始めたときに確かめているので、もう一度は確かめない
        // （比べる先頭部分は、どちらのオーダーもオーダー名を空にして作る。オーダー名で結果が変わらないように）
        if (!ctx.OrderFolders.ContainsKey(order))
        {
            string prefix = OrderPrefix(s, order, OrderFolderName(s, order, ""));
            string? other = ctx.OrderFolders.Keys.FirstOrDefault(o =>
                string.Equals(OrderPrefix(s, o, OrderFolderName(s, o, "")), prefix, StringComparison.OrdinalIgnoreCase));
            if (other != null)
                throw new InvalidOperationException(
                    $"オーダー番号「{other}」と「{order}」は、フォルダ名にすると同じ「{prefix}」になるため、別のフォルダに分けられません。オーダー番号を確認してください。");
        }

        // 同じ実行の中で既に使ったフォルダがあれば、そのまま使う
        // （受信ファイルごとにオーダー名が違っても、実行の途中でフォルダ名を変えない。1回の実行の中でフォルダ名が何度も変わらないように）
        if (ctx.OrderFolders.TryGetValue(order, out var used) && Directory.Exists(used))
        {
            if (!string.Equals(Path.GetFileName(used), desiredName, StringComparison.OrdinalIgnoreCase))
                Log($"  [警告] オーダー {order} のオーダー名が、先に取り込んだ受信ファイルと違います。"
                    + $"この実行の間は {Path.GetFileName(used)} のまま使います（{desiredName}）");
            return used;
        }

        var folder = FindOrCreate(s, order, desiredName, changes, rename: !ctx.TehaiMode);
        if (folder != null) ctx.OrderFolders[order] = folder;
        return folder;
    }

    /// <summary>
    /// 形式（OrderFolderNameFormat）にオーダー番号・オーダー名を入れたフォルダ名。
    /// 前後の空白を除き、フォルダ名に使えない文字・名前を直す（オーダー名が空のとき「A1_2：」のように末尾が区切りになることはある）。
    /// </summary>
    private static string OrderFolderName(Settings s, string order, string name) =>
        FileUtil.SafeFileName(s.OrderFolderNameFormat.Replace("{order}", order).Replace("{name}", name).Trim());

    /// <summary>
    /// フォルダ名のうち、オーダー番号で決まる先頭部分（既定の形式なら「A1_2：」）。
    /// 形式に {name} が無ければ、フォルダ名全体（desiredName）。
    /// </summary>
    /// <remarks>
    /// <para>区切りの「：」まで含めて比べるので、「A1：」と「A1_2：」を取り違えることはない。
    /// 区切りが「-」のように番号にも出てくる文字だと、「A1-」は「A1-2-東京」の先頭にも一致する。
    /// そのようなフォルダは、中の入荷予定ファイルのオーダー番号で見分ける（<see cref="FindOrCreate"/>）。</para>
    /// <para>予約名のために前に _ が付いたフォルダ名（"_CON.1：東京"）は、_ を外してから比べる（<see cref="FileUtil.StripReservedMark"/>）。</para>
    /// </remarks>
    private static string OrderPrefix(Settings s, string order, string desiredName)
    {
        int nameAt = s.OrderFolderNameFormat.IndexOf("{name}", StringComparison.Ordinal);
        string prefix = nameAt >= 0
            ? FileUtil.SanitizeFileName(s.OrderFolderNameFormat.Substring(0, nameAt).Replace("{order}", order))
            : desiredName;
        return prefix.Length == 0 ? desiredName : prefix;   // 形式が {name} で始まるとき、全フォルダに一致しないように
    }

    /// <summary>完納の印（CompletedFolderPrefix）を外したフォルダ名</summary>
    private static string StripCompleted(Settings s, string folderName) =>
        folderName.StartsWith(s.CompletedFolderPrefix, StringComparison.OrdinalIgnoreCase)
            ? folderName.Substring(s.CompletedFolderPrefix.Length) : folderName;

    /// <summary>完納の印と、予約名のために付けた _ を外したフォルダ名（オーダー番号と比べる部分）</summary>
    private static string Bare(Settings s, string folderName) =>
        FileUtil.StripReservedMark(StripCompleted(s, folderName));

    /// <summary>
    /// フォルダ名が、そのオーダー番号のフォルダの名前に見えるか（完納の印が付いていてもよい）。
    /// </summary>
    /// <remarks>
    /// <list type="bullet">
    ///   <item>今の形式    : 「番号：…」（オーダー番号で決まる先頭部分 <see cref="OrderPrefix"/> で始まる）</item>
    ///   <item>以前の形式  : 「番号」だけ、「番号__…」、「[番号]…」</item>
    /// </list>
    /// 名前だけで比べるので、区切りが番号にも出てくる形式（「A1-」と「A1-2-東京」）や、フォルダ名にすると同じになる番号
    /// （"A/1" と "A_1"）は見分けられない。それは入荷予定ファイルの中のオーダー番号で見分ける（<see cref="PlanMerger.OtherOrder"/>）。
    /// </remarks>
    /// <param name="s">設定</param>
    /// <param name="folderName">フォルダ名（パスではなく名前だけ）</param>
    /// <param name="order">オーダー番号</param>
    internal static bool NameMatches(Settings s, string folderName, string order)
    {
        string n = Bare(s, folderName);
        string orderPart = FileUtil.SanitizeFileName(order);   // 以前の形式のフォルダ名に入っているオーダー番号
        return n.StartsWith(OrderPrefix(s, order, OrderFolderName(s, order, "")), StringComparison.OrdinalIgnoreCase)
            || n.Equals(orderPart, StringComparison.OrdinalIgnoreCase)
            || n.StartsWith(orderPart + "__", StringComparison.OrdinalIgnoreCase)
            || n.StartsWith("[" + orderPart + "]", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// オーダー別フォルダを OrderRootFolder の中から探す。見つかれば名前を付け直し、無ければ作る。
    /// </summary>
    /// <remarks>
    /// <para>探す順番</para>
    /// <list type="number">
    ///   <item>付けたい名前（desiredName）のフォルダがあれば、それを使う</item>
    ///   <item>同じオーダー番号のフォルダ（オーダー名が違う、以前の形式、完納の印が付いている）があれば、desiredName に付け直して使う。
    ///         付け直せなければ（中のファイルを開いているなど）、元の名前のまま使う。
    ///         ただし、中の入荷予定ファイルに別のオーダー番号の行があるフォルダは使わない（名前も変えない）</item>
    ///   <item>どれも無ければ、CreateOrderFolderIfMissing が true なら作る。false なら null（このオーダーは飛ばす）</item>
    /// </list>
    /// </remarks>
    /// <param name="s">設定</param>
    /// <param name="order">オーダー番号</param>
    /// <param name="desiredName">付けたいフォルダ名（<see cref="OrderFolderName"/> で作ったもの）</param>
    /// <param name="changes">この受信ファイルで行った変更の記録（新しく作ったフォルダを書き足す）</param>
    /// <param name="rename">
    /// false なら、見つかったフォルダの名前を付け直さずにそのまま使う（手配情報 --tehai。【完納】の印もオーダー名も変えない）
    /// </param>
    /// <returns>オーダー別フォルダのパス。フォルダが無く、作らない設定のときは null</returns>
    private static string? FindOrCreate(Settings s, string order, string desiredName, FileChanges changes, bool rename = true)
    {
        string desired = Path.Combine(s.OrderRootFolder, desiredName);
        if (Directory.Exists(desired)) return desired;   // Windows のフォルダ名は大文字・小文字を区別しないので、"a1：…" も見つかる

        // フォルダ名のうち、オーダー番号で決まる先頭部分（既定の形式なら「A1_2：」）
        string orderPrefix = OrderPrefix(s, order, desiredName);

        // フォルダの入荷予定ファイルにある、別のオーダー番号（無ければ null）
        // 読めないとき（開いている・壊れているなど）は、ここでは判断しない（マージのときにもう一度確かめて、エラーにする）
        string? OtherOrderIn(string dir)
        {
            string planPath = Path.Combine(dir, s.PlanFileName);
            if (!File.Exists(planPath)) return null;
            try { return PlanMerger.OtherOrder(PlanFile.Read(planPath, s), s, order, Path.GetFileName(dir)); }
            catch (Exception) { return null; }
        }

        // 同じオーダー番号の既存フォルダ（完納になったフォルダも含む）
        // 完納になったオーダーがまた来たら、完納の印を外して使う
        var existing = Directory.Exists(s.OrderRootFolder)
            ? Directory.GetDirectories(s.OrderRootFolder)
                .Where(d => NameMatches(s, Path.GetFileName(d), order))
                // 完納でないフォルダ、今の形式のフォルダを優先する
                .OrderBy(d => Path.GetFileName(d) == StripCompleted(s, Path.GetFileName(d)) ? 0 : 1)
                .ThenBy(d => Bare(s, Path.GetFileName(d)).StartsWith(orderPrefix, StringComparison.OrdinalIgnoreCase) ? 0 : 1)
                .ToList()
            : new List<string>();

        // 別のオーダーの入荷予定ファイルが入っているフォルダは使わない（名前も変えない）
        // （"A/1" と "A_1" のようにフォルダ名にすると同じになるオーダー番号や、区切りが「-」の形式での「A1-2-…」と「A1」など。
        //   名前を付け直してしまうと、別のオーダーのフォルダから完納の印が外れたり、名前が変わったりする）
        existing = existing.Where(d =>
        {
            string? other = OtherOrderIn(d);
            if (other != null)
                Log($"[警告] フォルダ {Path.GetFileName(d)} には別のオーダー番号「{other}」の入荷予定ファイルがあるため、"
                    + $"オーダー {order} のフォルダとして使いません。");
            return other == null;
        }).ToList();

        // 同じオーダー番号のフォルダが複数あるときは、優先順の先頭だけを使う（ほかのフォルダはそのまま残す）
        if (existing.Count > 1)
            Log($"[警告] オーダー {order} のフォルダが複数あります。{Path.GetFileName(existing[0])} を使います: "
                + string.Join(", ", existing.Select(Path.GetFileName)));

        if (existing.Count > 0)
        {
            // 見つかったフォルダを、今の形式の名前に付け直す（完納の印もここで外れる）
            // 付け直しは、エラーで元に戻すときも戻さない（次の実行でも同じ名前に付け直すだけなので）
            string found = existing[0];

            // 手配情報（--tehai）のときは付け直さない。仮の情報なので、【完納】の印もオーダー名もそのまま
            if (!rename) return found;
            try
            {
                Directory.Move(found, desired);
                Log($"フォルダ名を変更: {Path.GetFileName(found)} → {desiredName}");
                return desired;
            }
            catch (Exception ex)
            {
                // 中のファイルを開いているなどで変更できないときは、元のフォルダをそのまま使う
                Log($"[警告] フォルダ名を変更できないため元の名前のまま使います: {Path.GetFileName(found)} ({ex.Message})");
                return found;
            }
        }

        if (!s.CreateOrderFolderIfMissing)
        {
            Log($"[警告] フォルダが無いためスキップ: {desired}");
            return null;
        }
        Directory.CreateDirectory(desired);
        changes.CreatedFolders.Add(desired);   // エラーで元に戻すときに、空なら消せるよう記録する
        Log($"フォルダ作成: {desired}");
        return desired;
    }

    /// <summary>
    /// ⑧ 今回分割ファイルを作らなかったオーダー別フォルダの名前の前に、完納の印（CompletedFolderPrefix）を付ける。
    /// </summary>
    /// <remarks>
    /// <para>フォルダの名前を変えるだけで、中のファイルは操作しない。</para>
    /// <para>次のフォルダは対象にしない</para>
    /// <list type="bullet">
    ///   <item>今回分割ファイルを作ったフォルダ（processedFolders にあるもの）</item>
    ///   <item>既に完納の印が付いているフォルダ</item>
    ///   <item>オーダーフォルダの形式（既定なら「番号：名前」）に合わないフォルダ（作業用のフォルダや、以前の形式のフォルダなど）</item>
    /// </list>
    /// </remarks>
    /// <param name="s">設定</param>
    /// <param name="processedFolders">今回分割ファイルを作ったフォルダ（絶対パス、末尾の \ なし）</param>
    /// <returns>フォルダ名を変更できなかった件数</returns>
    internal static int CompleteMissing(Settings s, HashSet<string> processedFolders)
    {
        if (!Directory.Exists(s.OrderRootFolder)) return 0;

        // オーダーフォルダの形式（既定なら「番号：名前」）に合うフォルダだけを対象にする
        // 作業用など、オーダー以外のフォルダには完納の印を付けない
        var pattern = FolderNamePattern(s.OrderFolderNameFormat);

        int count = 0, failed = 0;
        // ログが毎回同じ順番になるよう、名前順に処理する
        foreach (var folder in Directory.GetDirectories(s.OrderRootFolder).OrderBy(d => d))
        {
            // processedFolders と同じ形（絶対パス、末尾の \ なし）にそろえて比べる
            if (processedFolders.Contains(Path.GetFullPath(folder).TrimEnd('\\', '/'))) continue;

            string name = Path.GetFileName(folder);
            if (name.StartsWith(s.CompletedFolderPrefix, StringComparison.OrdinalIgnoreCase)) continue; // 完納済み
            if (!pattern.IsMatch(name)) continue;                                                     // オーダーフォルダではない

            // 同じ名前の完納フォルダが既にあると名前を変えられない
            // （例: 以前完納にした「【完納】A1：東京工場」が残っているところに、「A1：東京工場」を手で作った）
            string dest = Path.Combine(s.OrderRootFolder, s.CompletedFolderPrefix + name);
            if (Directory.Exists(dest))
            {
                failed++;
                Log($"[エラー] 同じ名前のフォルダがあるため完納にできません: {Path.GetFileName(dest)}");
                continue;
            }
            try
            {
                Directory.Move(folder, dest);
                count++;
                Log($"完納: {name} → {Path.GetFileName(dest)}");
            }
            catch (Exception ex)
            {
                // 中のファイルを開いているなどでフォルダ名を変えられないとき
                failed++;
                Log($"[エラー] フォルダ名を変更できないため完納にできません: {name} ({ex.Message})");
            }
        }
        Log($"分割ファイルが無かったオーダーの完納処理: {count} 件" + (failed > 0 ? $"（失敗 {failed} 件）" : ""));
        return failed;
    }

    /// <summary>フォルダ名の形式（例: "{order}：{name}"）から、フォルダ名に一致する正規表現を作る</summary>
    /// <remarks>
    /// <para>形式の文字はそのまま一致させ、{order} は1文字以上、{name} は0文字以上の任意の文字にする。
    /// 例: "{order}：{name}" → <c>^(.+)：(.*)$</c>（「A1：東京工場」や「A1：」に一致し、「A1」や「作業用」には一致しない）</para>
    /// <para>大文字・小文字は区別しない。</para>
    /// </remarks>
    private static Regex FolderNamePattern(string format)
    {
        // Regex.Escape は { を \{ にするが } はそのままにするので、置き換える文字列は "\{order}" になる
        string p = Regex.Escape(format)
            .Replace(@"\{order}", "(.+)")
            .Replace(@"\{name}", "(.*)");
        return new Regex("^" + p + "$", RegexOptions.IgnoreCase);
    }
}
