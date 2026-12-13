Imports System.Text
Imports ClosedXML.Excel

''' <summary>
''' 日付・時刻のセルを、日本語版 Excel の画面と同じ文字列にする（<see cref="InputExcel.CellText"/> から使う）。
''' </summary>
''' <remarks>
''' <para>ClosedXML の GetFormattedString は、次のような日付・時刻の表示形式を日本語版 Excel と同じには表示できない。</para>
''' <list type="bullet">
'''   <item>言語で見え方が変わる組み込みの形式。14番（短い日付形式）が「12/4/2026」になる、
'''         31番（yyyy年m月d日）などの日本語の組み込みの形式を知らずにシリアル値（46360）になる</item>
'''   <item>和暦（ggge・ge）・曜日（aaa）・ロケール（[$-411] など）を含むユーザー定義の形式。形式の文字列（「m/d(aaa)」など）がそのまま出る</item>
'''   <item>月・曜日の名前（mmm・ddd）。PC の言語で変わる（日本語の PC だと「12月」。日本語版 Excel は「Dec」）</item>
''' </list>
''' <para>そこで、これらの形式だけは、ここで形式を読み取って文字列にする。それ以外（yyyy/mm/dd など）は ClosedXML に任せる（Nothing を返す）。</para>
''' </remarks>
Friend Module ExcelDateText
    ''' <summary>
    ''' セルが、ここで文字列にする日付・時刻の形式なら、日本語版 Excel の画面と同じ文字列を返す。そうでなければ Nothing。
    ''' </summary>
    ''' <param name="cell">セル（値が日付・数値・時間のもの）</param>
    ''' <returns>画面に見えている文字列。ClosedXML に任せるときは Nothing</returns>
    Friend Function Format(cell As IXLCell) As String
        Dim nf = cell.Style.NumberFormat
        Dim id As Integer = nf.NumberFormatId
        Dim code As String = If(id >= 0, BuiltInCode(id), nf.Format)
        If String.IsNullOrEmpty(code) Then Return Nothing

        Dim parsed As ParsedFormat = Parse(code)
        If parsed Is Nothing Then Return Nothing   ' 日付・時刻の形式でない、または読み取れない形式
        ' ユーザー定義の形式は、ClosedXML では正しく表示できないものだけを扱う（ほかは今までどおり ClosedXML に任せる）
        If id < 0 AndAlso Not parsed.NeedsOwnRendering Then Return Nothing

        Dim value As Date? = Nothing
        Select Case cell.DataType
            Case XLDataType.DateTime
                value = cell.GetDateTime()   ' 1904年基準・1900年のうるう年の扱いは ClosedXML が直している
            Case XLDataType.Number
                value = FromSerial(cell.GetDouble(), cell.Worksheet.Workbook.Use1904DateSystem, parsed.HasDate)
            Case XLDataType.TimeSpan
                value = FromSerial(cell.GetTimeSpan().TotalDays, cell.Worksheet.Workbook.Use1904DateSystem, parsed.HasDate)
        End Select
        If Not value.HasValue Then Return Nothing
        Return Render(parsed, RoundToSecond(value.Value))
    End Function

    ''' <summary>
    ''' 組み込みの表示形式（番号）のうち、ここで文字列にするものの形式。日本語版 Excel の見え方に合わせている。
    ''' </summary>
    ''' <remarks>
    ''' <para>番号と形式の対応は、Office Open XML の仕様の組み込みの表示形式の表（ja-JP）による。</para>
    ''' <para>20・21・45番（h:mm など）は ClosedXML でも正しく表示できるので任せる。46・47番（[h]:mm:ss・mmss.0）も任せる。</para>
    ''' </remarks>
    Private Function BuiltInCode(id As Integer) As String
        Select Case id
            Case 14 : Return "yyyy/m/d"                                         ' 短い日付形式
            Case 15 : Return "d-mmm-yy"
            Case 16 : Return "d-mmm"
            Case 17 : Return "mmm-yy"
            Case 18 : Return "h:mm AM/PM"
            Case 19 : Return "h:mm:ss AM/PM"
            Case 22 : Return "yyyy/m/d h:mm"
            Case 27, 36, 50, 57 : Return "[$-411]ge.m.d"                          ' 和暦（R8.12.4）
            Case 28, 29, 51, 54, 58 : Return "[$-411]ggge""年""m""月""d""日"""   ' 和暦（令和8年12月4日）
            Case 30 : Return "m/d/yy"
            Case 31 : Return "yyyy""年""m""月""d""日"""
            Case 32 : Return "h""時""mm""分"""
            Case 33 : Return "h""時""mm""分""ss""秒"""
            Case 34, 52, 55 : Return "yyyy""年""m""月"""
            Case 35, 53, 56 : Return "m""月""d""日"""
            Case Else : Return Nothing
        End Select
    End Function

    ''' <summary>
    ''' Excel のシリアル値を日時にする。日付にできない値なら Nothing。
    ''' </summary>
    ''' <remarks>
    ''' <para>1900年基準（普通のファイル）では 1 = 1900/1/1。Excel は実在しない 1900/2/29 を 60 として数えるので、
    ''' 61 以上は DateTime.FromOADate と同じ、60 未満は1日ずらす。60（1900/2/29）は日付にできないので Nothing。</para>
    ''' <para>1904年基準（Mac で作ったファイルなど）では 0 = 1904/1/1。</para>
    ''' <para>1 未満（時刻だけの値）は、日付を表示しない形式（h"時"mm"分" など）のときだけ使う。</para>
    ''' </remarks>
    ''' <param name="value">シリアル値</param>
    ''' <param name="date1904">1904年基準のブックか</param>
    ''' <param name="hasDate">表示形式に日付（年・月・日・曜日・元号）が含まれるか</param>
    Private Function FromSerial(value As Double, date1904 As Boolean, hasDate As Boolean) As Date?
        If Double.IsNaN(value) OrElse value < 0 Then Return Nothing   ' Excel は負の日付を表示できない（#### になる）
        If hasDate AndAlso value < 1 AndAlso Not date1904 Then Return Nothing   ' 1900/1/0 は日付にできない
        If date1904 Then
            If value < 2957003 Then Return New DateTime(1904, 1, 1).AddTicks(CLng(Math.Round(value * TimeSpan.TicksPerDay)))
            Return Nothing
        End If
        If value >= 2958466 Then Return Nothing                       ' 9999/12/31 より後
        If value >= 61 Then Return DateTime.FromOADate(value)
        If value >= 60 Then
            If hasDate Then Return Nothing
            Return New DateTime(1899, 12, 31).AddTicks(CLng(Math.Round((value - 60) * TimeSpan.TicksPerDay)))
        End If
        Return New DateTime(1899, 12, 31).AddTicks(CLng(Math.Round(value * TimeSpan.TicksPerDay)))
    End Function

    ''' <summary>
    ''' 秒の単位に丸める。シリアル値は小数なので、9:30:15 が 9:30:14.999… になって表示がずれないようにする。
    ''' 丸めると 9999/12/31 を超えるときは丸めない
    ''' </summary>
    Private Function RoundToSecond(d As Date) As Date
        Dim ticks As Long = d.Ticks + TimeSpan.TicksPerSecond \ 2
        If ticks > DateTime.MaxValue.Ticks Then Return d
        Return New DateTime((ticks \ TimeSpan.TicksPerSecond) * TimeSpan.TicksPerSecond, d.Kind)   ' VB の \ は * より後に計算されるので括弧が必要
    End Function

    ' ------------------------------------------------------------------
    ' 表示形式の読み取り
    ' ------------------------------------------------------------------

    ''' <summary>表示形式の部品の種類</summary>
    Private Enum Part
        Literal
        Year
        Month
        Minute
        Day
        Hour
        Second
        EraName
        EraYear
        WeekdayJa
        AmPm
    End Enum

    ''' <summary>表示形式の部品（Text は Literal なら文字、AmPm なら「AM/PM」などの形式の文字。Count は y や m の数）</summary>
    Private Structure Token
        Public ReadOnly Kind As Part
        Public ReadOnly Count As Integer
        Public ReadOnly Text As String

        Public Sub New(kind As Part, count As Integer, text As String)
            Me.Kind = kind
            Me.Count = count
            Me.Text = text
        End Sub
    End Structure

    ''' <summary>読み取った表示形式</summary>
    Private NotInheritable Class ParsedFormat
        Public ReadOnly Property Tokens As New List(Of Token)()
        ''' <summary>[$-ja-JP-x-gannen]（和暦の1年を「元年」と表示する）</summary>
        Public Property Gannen As Boolean
        ''' <summary>[$-F800]（Windows の「長い日付形式」で表示する。形式の残りは使わない）</summary>
        Public Property SystemLongDate As Boolean
        ''' <summary>[$-F400]（Windows の時刻の形式で表示する。形式の残りは使わない）</summary>
        Public Property SystemTime As Boolean
        ''' <summary>ClosedXML では正しく表示できない部品（和暦・曜日・月や曜日の名前・AM/PM・ロケール）があるか</summary>
        Public Property NeedsOwnRendering As Boolean
        ''' <summary>日付（年・月・日・曜日・元号）を表示するか</summary>
        Public Property HasDate As Boolean
    End Class

    ''' <summary>
    ''' 表示形式を部品に分ける。日付・時刻の形式でないとき（数値の形式、文字列の形式など）や、扱えない書き方があるときは Nothing。
    ''' </summary>
    ''' <remarks>
    ''' <para>「;」で区切られた形式は、最初の区切り（正の数のときの形式）だけを使う。日付は正の数なので。</para>
    ''' <para>扱えない書き方: 0 # ? などの数値の桁、@、[h] などの経過時間、[DBNum1] などの漢数字、[&gt;=100] などの条件、b（仏暦）。
    ''' これらは ClosedXML に任せる。</para>
    ''' </remarks>
    Private Function Parse(code As String) As ParsedFormat
        Dim p As New ParsedFormat()
        Dim tokens As List(Of Token) = p.Tokens
        Dim literal As New StringBuilder()
        Dim flushLiteral As Action =
            Sub()
                If literal.Length = 0 Then Return
                tokens.Add(New Token(Part.Literal, 0, literal.ToString()))
                literal.Clear()
            End Sub
        Dim add As Action(Of Part, Integer, String) =
            Sub(kind, count, text)
                flushLiteral()
                tokens.Add(New Token(kind, count, text))
            End Sub

        For i As Integer = 0 To code.Length - 1
            Dim ch As Char = code(i)
            Dim lower As Char = Char.ToLowerInvariant(ch)
            Select Case ch
                Case ";"c
                    i = code.Length   ' 最初の区切りだけを使う
                    Continue For
                Case """"c            ' "…" はそのままの文字
                    Dim endQuote As Integer = code.IndexOf(""""c, i + 1)
                    If endQuote < 0 Then Return Nothing
                    literal.Append(code, i + 1, endQuote - i - 1)
                    i = endQuote
                    Continue For
                Case "\"c             ' \x は x という文字
                    If i + 1 < code.Length Then
                        i += 1
                        literal.Append(code(i))
                    End If
                    Continue For
                Case "_"c             ' _x は x の幅の空白
                    literal.Append(" "c)
                    i += 1
                    Continue For
                Case "*"c             ' *x は列幅いっぱいまで x を繰り返す（文字列にするときは何も出さない）
                    i += 1
                    Continue For
                Case "["c
                    Dim endBracket As Integer = code.IndexOf("]"c, i + 1)
                    If endBracket < 0 Then Return Nothing
                    Dim inner As String = code.Substring(i + 1, endBracket - i - 1)
                    i = endBracket
                    If inner.StartsWith("$"c) Then
                        ' [$記号-ロケール]。記号は文字として出す。ロケールは見て、和暦の元年・Windows の形式を判断する
                        p.NeedsOwnRendering = True
                        Dim dash As Integer = inner.IndexOf("-"c)
                        Dim symbol As String = If(dash < 0, inner.Substring(1), inner.Substring(1, dash - 1))
                        Dim locale As String = If(dash < 0, "", inner.Substring(dash + 1).ToLowerInvariant())
                        literal.Append(symbol)
                        If locale.Contains("gannen") Then p.Gannen = True
                        If locale = "f800" OrElse locale = "x-sysdate" Then p.SystemLongDate = True
                        If locale = "f400" OrElse locale = "x-systime" Then p.SystemTime = True
                        Continue For
                    End If
                    If IsColor(inner) Then Continue For   ' [赤] [Red] [色10] などの色は、文字列には関係ない
                    Return Nothing   ' [h] などの経過時間、[DBNum1]、[>=100] などの条件は扱わない
                Case "0"c, "#"c, "?"c, "@"c, "%"c
                    Return Nothing   ' 数値・文字列の形式
            End Select

            If lower = "a"c AndAlso String.Compare(code, i, "AM/PM", 0, 5, StringComparison.OrdinalIgnoreCase) = 0 Then
                add(Part.AmPm, 0, code.Substring(i, 5))
                p.NeedsOwnRendering = True
                i += 4
                Continue For
            End If
            If lower = "a"c AndAlso String.Compare(code, i, "A/P", 0, 3, StringComparison.OrdinalIgnoreCase) = 0 Then
                add(Part.AmPm, 0, code.Substring(i, 3))
                p.NeedsOwnRendering = True
                i += 2
                Continue For
            End If
            If "ymdhsgeab".IndexOf(lower) >= 0 Then
                ' 同じ文字が続く数を数える（yyyy なら 4）
                Dim n As Integer = 1
                While i + n < code.Length AndAlso Char.ToLowerInvariant(code(i + n)) = lower
                    n += 1
                End While
                If lower = "e"c AndAlso i + n < code.Length AndAlso (code(i + n) = "+"c OrElse code(i + n) = "-"c) Then Return Nothing   ' 0.0E+00（指数）
                Select Case lower
                    Case "y"c : add(Part.Year, n, "") : p.HasDate = True
                    Case "m"c : add(Part.Month, n, "") : If n >= 3 Then p.NeedsOwnRendering = True   ' 月か分かは後で決める
                    Case "d"c
                        add(Part.Day, n, "") : p.HasDate = True
                        If n >= 3 Then p.NeedsOwnRendering = True
                    Case "h"c : add(Part.Hour, n, "")
                    Case "s"c : add(Part.Second, n, "")
                    Case "g"c : add(Part.EraName, n, "") : p.HasDate = True : p.NeedsOwnRendering = True
                    Case "e"c : add(Part.EraYear, n, "") : p.HasDate = True : p.NeedsOwnRendering = True
                    Case "a"c
                        If n < 3 Then Return Nothing   ' aaa（曜日）・aaaa（曜日の名前）だけ
                        add(Part.WeekdayJa, n, "") : p.HasDate = True : p.NeedsOwnRendering = True
                    Case Else : Return Nothing   ' b（仏暦）は扱わない
                End Select
                i += n - 1
                Continue For
            End If
            If Char.IsAsciiLetter(ch) Then Return Nothing   ' General など、日付・時刻でない文字
            literal.Append(ch)   ' / - : . , 空白 ( ) 年 など、そのまま出す文字
        Next
        flushLiteral()

        ' m は、直前の部品が時（h）か、直後の部品が秒（s）なら「分」、それ以外は「月」（Excel の決まり）
        For t As Integer = 0 To tokens.Count - 1
            If tokens(t).Kind <> Part.Month OrElse tokens(t).Count > 2 Then Continue For
            Dim prevKind As Part = tokens.Take(t).LastOrDefault(Function(x) x.Kind <> Part.Literal).Kind
            Dim nextKind As Part = tokens.Skip(t + 1).FirstOrDefault(Function(x) x.Kind <> Part.Literal).Kind
            If prevKind = Part.Hour OrElse nextKind = Part.Second Then
                tokens(t) = New Token(Part.Minute, tokens(t).Count, tokens(t).Text)
            Else
                p.HasDate = True
            End If
        Next

        Dim hasDateTime As Boolean = p.SystemLongDate OrElse p.SystemTime OrElse tokens.Any(Function(x) x.Kind <> Part.Literal)
        Return If(hasDateTime, p, Nothing)
    End Function

    ''' <summary>[ ] の中が色の指定か（[Red]・[赤]・[Color10]・[色10] など）</summary>
    Private Function IsColor(inner As String) As Boolean
        Dim s As String = inner.ToLowerInvariant()
        Select Case s
            Case "black", "blue", "cyan", "green", "magenta", "red", "white", "yellow",
                 "黒", "青", "水", "緑", "紫", "赤", "白", "黄"
                Return True
        End Select
        Return (s.StartsWith("color") AndAlso s.Length > 5 AndAlso s.Substring(5).All(Function(c) Char.IsAsciiDigit(c))) _
            OrElse (s.StartsWith("色") AndAlso s.Length > 1 AndAlso s.Substring(1).All(Function(c) Char.IsAsciiDigit(c)))
    End Function

    ' ------------------------------------------------------------------
    ' 文字列にする
    ' ------------------------------------------------------------------

    Private ReadOnly MonthNames As String() =
        {"January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"}
    Private ReadOnly DayNames As String() = {"Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"}
    Private Const WeekdaysJa As String = "日月火水木金土"

    ''' <summary>
    ''' 読み取った形式で日時を文字列にする。和暦にできない日付（明治より前）なら Nothing。
    ''' </summary>
    ''' <remarks>
    ''' 月・曜日の名前（mmm・ddd）は、日本語版 Excel と同じく英語（Dec・Fri）。曜日の aaa は日本語（金）。
    ''' </remarks>
    Private Function Render(p As ParsedFormat, d As Date) As String
        ' Windows の形式（日本語の既定の形式）
        If p.SystemLongDate Then Return $"{d.Year}年{d.Month}月{d.Day}日"
        If p.SystemTime Then Return $"{d.Hour}:{d.Minute:00}:{d.Second:00}"

        Dim twelveHour As Boolean = p.Tokens.Any(Function(x) x.Kind = Part.AmPm)
        Dim era = Eras.FirstOrDefault(Function(e) d >= e.Start)
        Dim sb As New StringBuilder()
        For Each t In p.Tokens
            Select Case t.Kind
                Case Part.Literal
                    sb.Append(t.Text)
                Case Part.Year
                    sb.Append(If(t.Count <= 2, (d.Year Mod 100).ToString("00"), d.Year.ToString("0000")))
                Case Part.Month
                    Select Case t.Count
                        Case 1 : sb.Append(d.Month.ToString())
                        Case 2 : sb.Append(d.Month.ToString("00"))
                        Case 3 : sb.Append(MonthNames(d.Month - 1).Substring(0, 3))
                        Case 4 : sb.Append(MonthNames(d.Month - 1))
                        Case Else : sb.Append(MonthNames(d.Month - 1).Substring(0, 1))
                    End Select
                Case Part.Minute
                    sb.Append(If(t.Count = 1, d.Minute.ToString(), d.Minute.ToString("00")))
                Case Part.Day
                    Select Case t.Count
                        Case 1 : sb.Append(d.Day.ToString())
                        Case 2 : sb.Append(d.Day.ToString("00"))
                        Case 3 : sb.Append(DayNames(CInt(d.DayOfWeek)).Substring(0, 3))
                        Case Else : sb.Append(DayNames(CInt(d.DayOfWeek)))
                    End Select
                Case Part.Hour
                    Dim h As Integer = If(twelveHour, If(d.Hour Mod 12 = 0, 12, d.Hour Mod 12), d.Hour)
                    sb.Append(If(t.Count = 1, h.ToString(), h.ToString("00")))
                Case Part.Second
                    sb.Append(If(t.Count = 1, d.Second.ToString(), d.Second.ToString("00")))
                Case Part.EraName
                    If era.Name Is Nothing Then Return Nothing
                    Select Case t.Count
                        Case 1 : sb.Append(era.Letter)
                        Case 2 : sb.Append(era.Name.Substring(0, 1))
                        Case Else : sb.Append(era.Name)
                    End Select
                Case Part.EraYear
                    If era.Name Is Nothing Then Return Nothing
                    Dim y As Integer = d.Year - era.Start.Year + 1
                    sb.Append(If(p.Gannen AndAlso y = 1, "元", If(t.Count = 1, y.ToString(), y.ToString("00"))))
                Case Part.WeekdayJa
                    sb.Append(WeekdaysJa(CInt(d.DayOfWeek)))
                    If t.Count >= 4 Then sb.Append("曜日")
                Case Part.AmPm
                    ' 「AM/PM」なら AM か PM、「a/p」なら a か p（形式に書かれた大文字・小文字のまま）
                    Dim options As String() = t.Text.Split("/"c)
                    sb.Append(If(d.Hour < 12, options(0), options(1)))
            End Select
        Next
        Return sb.ToString()
    End Function

    ''' <summary>和暦の元号（開始日の新しい順）。Excel の日付は 1900年からなので明治まであればよい</summary>
    Private ReadOnly Eras As (Start As Date, Letter As Char, Name As String)() = {
        (New DateTime(2019, 5, 1), "R"c, "令和"),
        (New DateTime(1989, 1, 8), "H"c, "平成"),
        (New DateTime(1926, 12, 25), "S"c, "昭和"),
        (New DateTime(1912, 7, 30), "T"c, "大正"),
        (New DateTime(1868, 1, 1), "M"c, "明治")
    }
End Module
