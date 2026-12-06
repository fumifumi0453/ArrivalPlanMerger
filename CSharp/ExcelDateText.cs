using System.Text;
using ClosedXML.Excel;

namespace ArrivalPlanMerger;

/// <summary>
/// 日付・時刻のセルを、日本語版 Excel の画面と同じ文字列にする（<see cref="InputExcel.CellText"/> から使う）。
/// </summary>
/// <remarks>
/// <para>ClosedXML の GetFormattedString は、次のような日付・時刻の表示形式を日本語版 Excel と同じには表示できない。</para>
/// <list type="bullet">
///   <item>言語で見え方が変わる組み込みの形式。14番（短い日付形式）が「12/4/2026」になる、
///         31番（yyyy年m月d日）などの日本語の組み込みの形式を知らずにシリアル値（46360）になる</item>
///   <item>和暦（ggge・ge）・曜日（aaa）・ロケール（[$-411] など）を含むユーザー定義の形式。形式の文字列（「m/d(aaa)」など）がそのまま出る</item>
///   <item>月・曜日の名前（mmm・ddd）。PC の言語で変わる（日本語の PC だと「12月」。日本語版 Excel は「Dec」）</item>
/// </list>
/// <para>そこで、これらの形式だけは、ここで形式を読み取って文字列にする。それ以外（yyyy/mm/dd など）は ClosedXML に任せる（null を返す）。</para>
/// </remarks>
internal static class ExcelDateText
{
    /// <summary>
    /// セルが、ここで文字列にする日付・時刻の形式なら、日本語版 Excel の画面と同じ文字列を返す。そうでなければ null。
    /// </summary>
    /// <param name="cell">セル（値が日付・数値・時間のもの）</param>
    /// <returns>画面に見えている文字列。ClosedXML に任せるときは null</returns>
    internal static string? Format(IXLCell cell)
    {
        var nf = cell.Style.NumberFormat;
        int id = nf.NumberFormatId;
        string? code = id >= 0 ? BuiltInCode(id) : nf.Format;
        if (string.IsNullOrEmpty(code)) return null;

        var parsed = Parse(code);
        if (parsed == null) return null;   // 日付・時刻の形式でない、または読み取れない形式
        // ユーザー定義の形式は、ClosedXML では正しく表示できないものだけを扱う（ほかは今までどおり ClosedXML に任せる）
        if (id < 0 && !parsed.NeedsOwnRendering) return null;

        DateTime? value = cell.DataType switch
        {
            XLDataType.DateTime => cell.GetDateTime(),   // 1904年基準・1900年のうるう年の扱いは ClosedXML が直している
            XLDataType.Number => FromSerial(cell.GetDouble(), cell.Worksheet.Workbook.Use1904DateSystem, parsed.HasDate),
            XLDataType.TimeSpan => FromSerial(cell.GetTimeSpan().TotalDays, cell.Worksheet.Workbook.Use1904DateSystem, parsed.HasDate),
            _ => null,
        };
        return value == null ? null : Render(parsed, RoundToSecond(value.Value));
    }

    /// <summary>
    /// 組み込みの表示形式（番号）のうち、ここで文字列にするものの形式。日本語版 Excel の見え方に合わせている。
    /// </summary>
    /// <remarks>
    /// <para>番号と形式の対応は、Office Open XML の仕様の組み込みの表示形式の表（ja-JP）による。</para>
    /// <para>20・21・45番（h:mm など）は ClosedXML でも正しく表示できるので任せる。46・47番（[h]:mm:ss・mmss.0）も任せる。</para>
    /// </remarks>
    private static string? BuiltInCode(int id) => id switch
    {
        14 => "yyyy/m/d",                                      // 短い日付形式
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        22 => "yyyy/m/d h:mm",
        27 or 36 or 50 or 57 => "[$-411]ge.m.d",               // 和暦（R8.12.4）
        28 or 29 or 51 or 54 or 58 => "[$-411]ggge\"年\"m\"月\"d\"日\"",   // 和暦（令和8年12月4日）
        30 => "m/d/yy",
        31 => "yyyy\"年\"m\"月\"d\"日\"",
        32 => "h\"時\"mm\"分\"",
        33 => "h\"時\"mm\"分\"ss\"秒\"",
        34 or 52 or 55 => "yyyy\"年\"m\"月\"",
        35 or 53 or 56 => "m\"月\"d\"日\"",
        _ => null,
    };

    /// <summary>
    /// Excel のシリアル値を日時にする。日付にできない値なら null。
    /// </summary>
    /// <remarks>
    /// <para>1900年基準（普通のファイル）では 1 = 1900/1/1。Excel は実在しない 1900/2/29 を 60 として数えるので、
    /// 61 以上は DateTime.FromOADate と同じ、60 未満は1日ずらす。60（1900/2/29）は日付にできないので null。</para>
    /// <para>1904年基準（Mac で作ったファイルなど）では 0 = 1904/1/1。</para>
    /// <para>1 未満（時刻だけの値）は、日付を表示しない形式（h"時"mm"分" など）のときだけ使う。</para>
    /// </remarks>
    /// <param name="value">シリアル値</param>
    /// <param name="date1904">1904年基準のブックか</param>
    /// <param name="hasDate">表示形式に日付（年・月・日・曜日・元号）が含まれるか</param>
    private static DateTime? FromSerial(double value, bool date1904, bool hasDate)
    {
        if (double.IsNaN(value) || value < 0) return null;   // Excel は負の日付を表示できない（#### になる）
        if (hasDate && value < 1 && !date1904) return null; // 1900/1/0 は日付にできない
        if (date1904)
            return value < 2957003 ? new DateTime(1904, 1, 1).AddTicks((long)Math.Round(value * TimeSpan.TicksPerDay)) : null;
        if (value >= 2958466) return null;                   // 9999/12/31 より後
        if (value >= 61) return DateTime.FromOADate(value);
        if (value >= 60) return hasDate ? null : new DateTime(1899, 12, 31).AddTicks((long)Math.Round((value - 60) * TimeSpan.TicksPerDay));
        return new DateTime(1899, 12, 31).AddTicks((long)Math.Round(value * TimeSpan.TicksPerDay));
    }

    /// <summary>
    /// 秒の単位に丸める。シリアル値は小数なので、9:30:15 が 9:30:14.999… になって表示がずれないようにする。
    /// 丸めると 9999/12/31 を超えるときは丸めない
    /// </summary>
    private static DateTime RoundToSecond(DateTime d)
    {
        long ticks = d.Ticks + TimeSpan.TicksPerSecond / 2;
        if (ticks > DateTime.MaxValue.Ticks) return d;
        return new DateTime(ticks / TimeSpan.TicksPerSecond * TimeSpan.TicksPerSecond, d.Kind);
    }

    // ------------------------------------------------------------------
    // 表示形式の読み取り
    // ------------------------------------------------------------------

    /// <summary>表示形式の部品の種類</summary>
    private enum Part { Literal, Year, Month, Minute, Day, Hour, Second, EraName, EraYear, WeekdayJa, AmPm }

    /// <summary>表示形式の部品（Text は Literal なら文字、AmPm なら「AM/PM」などの形式の文字。Count は y や m の数）</summary>
    private readonly record struct Token(Part Kind, int Count, string Text);

    /// <summary>読み取った表示形式</summary>
    private sealed class ParsedFormat
    {
        public List<Token> Tokens { get; } = new();
        /// <summary>[$-ja-JP-x-gannen]（和暦の1年を「元年」と表示する）</summary>
        public bool Gannen { get; set; }
        /// <summary>[$-F800]（Windows の「長い日付形式」で表示する。形式の残りは使わない）</summary>
        public bool SystemLongDate { get; set; }
        /// <summary>[$-F400]（Windows の時刻の形式で表示する。形式の残りは使わない）</summary>
        public bool SystemTime { get; set; }
        /// <summary>ClosedXML では正しく表示できない部品（和暦・曜日・月や曜日の名前・AM/PM・ロケール）があるか</summary>
        public bool NeedsOwnRendering { get; set; }
        /// <summary>日付（年・月・日・曜日・元号）を表示するか</summary>
        public bool HasDate { get; set; }
    }

    /// <summary>
    /// 表示形式を部品に分ける。日付・時刻の形式でないとき（数値の形式、文字列の形式など）や、扱えない書き方があるときは null。
    /// </summary>
    /// <remarks>
    /// <para>「;」で区切られた形式は、最初の区切り（正の数のときの形式）だけを使う。日付は正の数なので。</para>
    /// <para>扱えない書き方: 0 # ? などの数値の桁、@、[h] などの経過時間、[DBNum1] などの漢数字、[&gt;=100] などの条件、b（仏暦）。
    /// これらは ClosedXML に任せる。</para>
    /// </remarks>
    private static ParsedFormat? Parse(string code)
    {
        var p = new ParsedFormat();
        var tokens = p.Tokens;
        var literal = new StringBuilder();
        void FlushLiteral()
        {
            if (literal.Length == 0) return;
            tokens.Add(new Token(Part.Literal, 0, literal.ToString()));
            literal.Clear();
        }
        void Add(Part kind, int count, string text = "")
        {
            FlushLiteral();
            tokens.Add(new Token(kind, count, text));
        }

        for (int i = 0; i < code.Length; i++)
        {
            char ch = code[i];
            char lower = char.ToLowerInvariant(ch);
            switch (ch)
            {
                case ';':
                    i = code.Length;   // 最初の区切りだけを使う
                    continue;
                case '"':              // "…" はそのままの文字
                {
                    int end = code.IndexOf('"', i + 1);
                    if (end < 0) return null;
                    literal.Append(code, i + 1, end - i - 1);
                    i = end;
                    continue;
                }
                case '\\':             // \x は x という文字
                    if (i + 1 < code.Length) literal.Append(code[++i]);
                    continue;
                case '_':              // _x は x の幅の空白
                    literal.Append(' ');
                    i++;
                    continue;
                case '*':              // *x は列幅いっぱいまで x を繰り返す（文字列にするときは何も出さない）
                    i++;
                    continue;
                case '[':
                {
                    int end = code.IndexOf(']', i + 1);
                    if (end < 0) return null;
                    string inner = code.Substring(i + 1, end - i - 1);
                    i = end;
                    if (inner.StartsWith('$'))
                    {
                        // [$記号-ロケール]。記号は文字として出す。ロケールは見て、和暦の元年・Windows の形式を判断する
                        p.NeedsOwnRendering = true;
                        int dash = inner.IndexOf('-');
                        string symbol = dash < 0 ? inner.Substring(1) : inner.Substring(1, dash - 1);
                        string locale = dash < 0 ? "" : inner.Substring(dash + 1).ToLowerInvariant();
                        literal.Append(symbol);
                        if (locale.Contains("gannen")) p.Gannen = true;
                        if (locale is "f800" or "x-sysdate") p.SystemLongDate = true;
                        if (locale is "f400" or "x-systime") p.SystemTime = true;
                        continue;
                    }
                    if (IsColor(inner)) continue;   // [赤] [Red] [色10] などの色は、文字列には関係ない
                    return null;   // [h] などの経過時間、[DBNum1]、[>=100] などの条件は扱わない
                }
                case '0': case '#': case '?': case '@': case '%':
                    return null;   // 数値・文字列の形式
            }

            if (lower is 'a' && string.Compare(code, i, "AM/PM", 0, 5, StringComparison.OrdinalIgnoreCase) == 0)
            {
                Add(Part.AmPm, 0, code.Substring(i, 5));
                p.NeedsOwnRendering = true;
                i += 4;
                continue;
            }
            if (lower is 'a' && string.Compare(code, i, "A/P", 0, 3, StringComparison.OrdinalIgnoreCase) == 0)
            {
                Add(Part.AmPm, 0, code.Substring(i, 3));
                p.NeedsOwnRendering = true;
                i += 2;
                continue;
            }
            if (lower is 'y' or 'm' or 'd' or 'h' or 's' or 'g' or 'e' or 'a' or 'b')
            {
                // 同じ文字が続く数を数える（yyyy なら 4）
                int n = 1;
                while (i + n < code.Length && char.ToLowerInvariant(code[i + n]) == lower) n++;
                if (lower == 'e' && i + n < code.Length && code[i + n] is '+' or '-') return null;   // 0.0E+00（指数）
                switch (lower)
                {
                    case 'y': Add(Part.Year, n); p.HasDate = true; break;
                    case 'm': Add(Part.Month, n); if (n >= 3) p.NeedsOwnRendering = true; break;   // 月か分かは後で決める
                    case 'd': Add(Part.Day, n); p.HasDate = true; if (n >= 3) p.NeedsOwnRendering = true; break;
                    case 'h': Add(Part.Hour, n); break;
                    case 's': Add(Part.Second, n); break;
                    case 'g': Add(Part.EraName, n); p.HasDate = true; p.NeedsOwnRendering = true; break;
                    case 'e': Add(Part.EraYear, n); p.HasDate = true; p.NeedsOwnRendering = true; break;
                    case 'a':
                        if (n < 3) return null;   // aaa（曜日）・aaaa（曜日の名前）だけ
                        Add(Part.WeekdayJa, n); p.HasDate = true; p.NeedsOwnRendering = true;
                        break;
                    default: return null;   // b（仏暦）は扱わない
                }
                i += n - 1;
                continue;
            }
            if (char.IsAsciiLetter(ch)) return null;   // General など、日付・時刻でない文字
            literal.Append(ch);   // / - : . , 空白 ( ) 年 など、そのまま出す文字
        }
        FlushLiteral();

        // m は、直前の部品が時（h）か、直後の部品が秒（s）なら「分」、それ以外は「月」（Excel の決まり）
        for (int t = 0; t < tokens.Count; t++)
        {
            if (tokens[t].Kind != Part.Month || tokens[t].Count > 2) continue;
            Part prev = tokens.Take(t).LastOrDefault(x => x.Kind != Part.Literal).Kind;
            Part next = tokens.Skip(t + 1).FirstOrDefault(x => x.Kind != Part.Literal).Kind;
            if (prev == Part.Hour || next == Part.Second) tokens[t] = tokens[t] with { Kind = Part.Minute };
            else p.HasDate = true;
        }

        bool hasDateTime = p.SystemLongDate || p.SystemTime || tokens.Any(x => x.Kind != Part.Literal);
        return hasDateTime ? p : null;
    }

    /// <summary>[ ] の中が色の指定か（[Red]・[赤]・[Color10]・[色10] など）</summary>
    private static bool IsColor(string inner)
    {
        string s = inner.ToLowerInvariant();
        return s is "black" or "blue" or "cyan" or "green" or "magenta" or "red" or "white" or "yellow"
                 or "黒" or "青" or "水" or "緑" or "紫" or "赤" or "白" or "黄"
            || (s.StartsWith("color") && s.Length > 5 && s.Substring(5).All(char.IsAsciiDigit))
            || (s.StartsWith("色") && s.Length > 1 && s.Substring(1).All(char.IsAsciiDigit));
    }

    // ------------------------------------------------------------------
    // 文字列にする
    // ------------------------------------------------------------------

    private static readonly string[] MonthNames =
        { "January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December" };
    private static readonly string[] DayNames = { "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday" };
    private const string WeekdaysJa = "日月火水木金土";

    /// <summary>
    /// 読み取った形式で日時を文字列にする。和暦にできない日付（明治より前）なら null。
    /// </summary>
    /// <remarks>
    /// 月・曜日の名前（mmm・ddd）は、日本語版 Excel と同じく英語（Dec・Fri）。曜日の aaa は日本語（金）。
    /// </remarks>
    private static string? Render(ParsedFormat p, DateTime d)
    {
        // Windows の形式（日本語の既定の形式）
        if (p.SystemLongDate) return $"{d.Year}年{d.Month}月{d.Day}日";
        if (p.SystemTime) return $"{d.Hour}:{d.Minute:00}:{d.Second:00}";

        bool twelveHour = p.Tokens.Any(t => t.Kind == Part.AmPm);
        var era = Eras.FirstOrDefault(e => d >= e.Start);
        var sb = new StringBuilder();
        foreach (var t in p.Tokens)
        {
            switch (t.Kind)
            {
                case Part.Literal: sb.Append(t.Text); break;
                case Part.Year: sb.Append(t.Count <= 2 ? (d.Year % 100).ToString("00") : d.Year.ToString("0000")); break;
                case Part.Month:
                    sb.Append(t.Count switch
                    {
                        1 => d.Month.ToString(),
                        2 => d.Month.ToString("00"),
                        3 => MonthNames[d.Month - 1].Substring(0, 3),
                        4 => MonthNames[d.Month - 1],
                        _ => MonthNames[d.Month - 1].Substring(0, 1),
                    });
                    break;
                case Part.Minute: sb.Append(t.Count == 1 ? d.Minute.ToString() : d.Minute.ToString("00")); break;
                case Part.Day:
                    sb.Append(t.Count switch
                    {
                        1 => d.Day.ToString(),
                        2 => d.Day.ToString("00"),
                        3 => DayNames[(int)d.DayOfWeek].Substring(0, 3),
                        _ => DayNames[(int)d.DayOfWeek],
                    });
                    break;
                case Part.Hour:
                {
                    int h = twelveHour ? (d.Hour % 12 == 0 ? 12 : d.Hour % 12) : d.Hour;
                    sb.Append(t.Count == 1 ? h.ToString() : h.ToString("00"));
                    break;
                }
                case Part.Second: sb.Append(t.Count == 1 ? d.Second.ToString() : d.Second.ToString("00")); break;
                case Part.EraName:
                    if (era.Name == null) return null;
                    sb.Append(t.Count switch { 1 => era.Letter.ToString(), 2 => era.Name.Substring(0, 1), _ => era.Name });
                    break;
                case Part.EraYear:
                {
                    if (era.Name == null) return null;
                    int y = d.Year - era.Start.Year + 1;
                    sb.Append(p.Gannen && y == 1 ? "元" : t.Count == 1 ? y.ToString() : y.ToString("00"));
                    break;
                }
                case Part.WeekdayJa:
                    sb.Append(WeekdaysJa[(int)d.DayOfWeek]);
                    if (t.Count >= 4) sb.Append("曜日");
                    break;
                case Part.AmPm:
                {
                    // 「AM/PM」なら AM か PM、「a/p」なら a か p（形式に書かれた大文字・小文字のまま）
                    string[] options = t.Text.Split('/');
                    sb.Append(d.Hour < 12 ? options[0] : options[1]);
                    break;
                }
            }
        }
        return sb.ToString();
    }

    /// <summary>和暦の元号（開始日の新しい順）。Excel の日付は 1900年からなので明治まであればよい</summary>
    private static readonly (DateTime Start, char Letter, string? Name)[] Eras =
    {
        (new DateTime(2019, 5, 1), 'R', "令和"),
        (new DateTime(1989, 1, 8), 'H', "平成"),
        (new DateTime(1926, 12, 25), 'S', "昭和"),
        (new DateTime(1912, 7, 30), 'T', "大正"),
        (new DateTime(1868, 1, 1), 'M', "明治"),
    };
}
