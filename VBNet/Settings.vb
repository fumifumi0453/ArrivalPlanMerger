Imports System.Text.RegularExpressions

''' <summary>
''' 設定ファイル（settings.json）の内容。
''' </summary>
''' <remarks>
''' <para>settings.json の項目名とこのクラスのプロパティ名は同じです。
''' settings.json に無い項目は、ここに書いた初期値になります。
''' 逆に、ここに無い項目名が settings.json にあると、打ち間違いとみなして起動時にエラーにします
''' （<see cref="SettingsLoader.LoadRaw"/> を参照）。</para>
''' <para>フォルダのパスは、絶対パスでも、exe を実行したときのカレントフォルダからの相対パスでも書けます。
''' 相対パスは <see cref="SettingsLoader.Load"/> で絶対パスに直します。</para>
''' <para>値の組み合わせが正しいか（必須の項目が空でないか、など）は <c>SettingsLoader.Validate</c> で確認します。</para>
''' </remarks>
Public NotInheritable Class Settings
    ''' <summary>
    ''' 設定を複製する（項目の値だけを写す浅い複製。リストは元と同じものを指すので、変更しないこと）。
    ''' 再構成（<see cref="PlanRebuilder"/>）で、作業用のファイルにはバックアップを取らない設定を作るのに使う。
    ''' </summary>
    Friend Function Clone() As Settings
        Return DirectCast(MemberwiseClone(), Settings)
    End Function

    ' ----------------------------------------------------------------
    ' 受信ファイル（取り込む Excel）
    ' ----------------------------------------------------------------

    ''' <summary>処理対象の Excel（*.xlsx）を置くフォルダ。この直下のファイルだけを読む（サブフォルダは見ない）。</summary>
    Public Property InputFolder As String = ""

    ''' <summary>
    ''' 処理が終わった Excel の移動先。必須。
    ''' 移動しないと次の実行で同じファイルを取り込み直してしまい、追加した行の「新規」が消えるため、空にはできない。
    ''' InputFolder と同じフォルダも不可（サブフォルダならよい）。
    ''' </summary>
    Public Property ProcessedFolder As String = ""

    ''' <summary>受信 Excel の読み込むシート名。空なら先頭のシート。</summary>
    Public Property SheetName As String = ""

    ''' <summary>
    ''' 受信 Excel の見出し行の行番号（1始まり）。
    ''' 例えば 3 にすると、1〜2行目（表題など）は読まずに、3行目を見出し、4行目以降をデータとして読む。
    ''' </summary>
    Public Property HeaderRow As Integer = 1

    ' ----------------------------------------------------------------
    ' 列・行の選び方とオーダー番号
    ' ----------------------------------------------------------------

    ''' <summary>
    ''' 分割CSVと入荷予定ファイルに残す列の名前（受信 Excel の見出しと同じ名前）。この順番で出力する。
    ''' OrderNoColumn の列と KeyColumns に書いた列は、必ずここにも入れること（無いと起動時にエラー）。
    ''' </summary>
    Public Property OutputColumns As List(Of String) = New List(Of String)()

    ''' <summary>
    ''' オーダー番号の列名。この列の値ごとに分割CSVとオーダー別フォルダを分ける。値が空の行は読み飛ばす。
    ''' OutputColumns にも入れること（入荷予定ファイルで別のオーダーの行と見分けるため。無いと起動時にエラー）。
    ''' </summary>
    Public Property OrderNoColumn As String = ""

    ''' <summary>
    ''' オーダー名の列名。オーダー別フォルダの名前に使う（OrderFolderNameFormat の {name}）。
    ''' OutputColumns に入っていない列でもよい。空ならオーダー名を使わない。
    ''' 同じオーダー番号の行でオーダー名が違うときは、最初に見つかった空でない値を使う。
    ''' </summary>
    Public Property OrderNameColumn As String = ""

    ''' <summary>
    ''' 残す行の条件。すべての条件を満たす行だけを残す（AND）。空なら全行を残す。
    ''' 条件の列は OutputColumns に無い列でもよい（受信 Excel の全列で判定する）。
    ''' </summary>
    Public Property RowFilters As List(Of RowFilter) = New List(Of RowFilter)()

    ' ----------------------------------------------------------------
    ' 手配情報をマージ（--tehai）のときだけ使う設定
    ' ----------------------------------------------------------------

    ''' <summary>
    ''' 手配情報をマージ（--tehai）のとき、手配情報の列の値を別の列に写してから取り込む（手配情報の列名 → 写し先の列名）。
    ''' </summary>
    ''' <remarks>
    ''' <para>例: <c>{ "手配個数": "納品個数" }</c> なら、手配情報の手配個数の値を納品個数の列に入れて取り込む
    ''' （手配情報には納品個数の列が無い、または空のため）。</para>
    ''' <para>写し先の列が手配情報にあれば、その列の値を上書きする（写し元が空のセルは空になる）。無ければ列を足す。
    ''' 写し元の列も残るので、<see cref="TehaiRowFilters"/> にはどちらの列名も書ける。</para>
    ''' <para>写すのは手配情報の値だけ。入荷予定ファイルへのマージは今までどおり
    ''' （入荷予定ファイルに無い行を追加するだけで、既にある行は変えない）。</para>
    ''' <para>写し元の列が手配情報に無ければ、その手配情報はエラー。写し先が重なるのは起動時にエラー。</para>
    ''' <para>通常の処理と再構成（--rebuild）では使わない。</para>
    ''' </remarks>
    Public Property TehaiColumnMap As Dictionary(Of String, String) = New Dictionary(Of String, String)()

    ''' <summary>
    ''' 手配情報をマージ（--tehai）のときに残す行の条件。書き方は <see cref="RowFilters"/> と同じ。
    ''' Nothing（settings.json に書かない、または null）なら RowFilters を使う。[] なら全行を残す。
    ''' </summary>
    ''' <remarks>
    ''' <para>手配情報は受信ファイルと列が違うので、別の列で絞り込めるようにする
    ''' （例: 受信ファイルは「納品個数が空でない行」、手配情報は「手配個数が空でない行」）。</para>
    ''' <para><see cref="TehaiColumnMap"/> で値を写した後の表で判定する。</para>
    ''' </remarks>
    Public Property TehaiRowFilters As List(Of RowFilter) = Nothing

    ''' <summary>
    ''' 使う抽出条件。手配情報をマージ（--tehai）で <see cref="TehaiRowFilters"/> があればそれ、それ以外は <see cref="RowFilters"/>。
    ''' </summary>
    ''' <param name="tehaiMode">手配情報をマージ（--tehai）のとき True</param>
    Friend Function ActiveRowFilters(tehaiMode As Boolean) As List(Of RowFilter)
        Return If(tehaiMode AndAlso TehaiRowFilters IsNot Nothing, TehaiRowFilters, RowFilters)
    End Function

    ' ----------------------------------------------------------------
    ' オーダー別フォルダ
    ' ----------------------------------------------------------------

    ''' <summary>オーダー別フォルダの親フォルダ。この直下に「オーダー番号：オーダー名」のフォルダを置く。</summary>
    Public Property OrderRootFolder As String = ""

    ''' <summary>オーダー別フォルダが無いときに作るか。False なら、そのオーダーは取り込まずにログに警告を出す。</summary>
    Public Property CreateOrderFolderIfMissing As Boolean = True

    ''' <summary>
    ''' オーダー別フォルダ名の形式。{order} がオーダー番号、{name} がオーダー名に置き換わる。
    ''' 区切りの「：」は全角（Windows のフォルダ名に半角の「:」は使えない）。
    ''' {order} は必須で、{name} より前に置くこと（フォルダの照合を「番号＋区切り」で始まるかで行うため）。
    ''' </summary>
    Public Property OrderFolderNameFormat As String = "{order}：{name}"

    ''' <summary>
    ''' 今回の実行で分割ファイルが1つも作られなかったオーダー（受信 Excel に載っていなかったオーダー）の
    ''' フォルダ名の前に、完納の印（CompletedFolderPrefix）を付けるか。フォルダの中のファイルは触らない。
    ''' </summary>
    Public Property CompleteMissingOrders As Boolean = True

    ''' <summary>完納にしたフォルダ名の前に付ける文字。完納になったオーダーがまた来たら、この文字を外して使う。</summary>
    Public Property CompletedFolderPrefix As String = "【完納】"

    ''' <summary>
    ''' 分割CSVのファイル名。{order} がオーダー番号、{timestamp} が処理した日時（yyyyMMdd_HHmmss）に置き換わる。
    ''' 同じ名前のファイルがあるときは _2, _3 … を付ける。
    ''' </summary>
    Public Property SplitFileNameFormat As String = "{order}_{timestamp}.csv"

    ''' <summary>
    ''' マージに使い終わった分割CSVの移動先。
    ''' 「old」のようにフォルダ名だけなら、各オーダーフォルダの中のそのフォルダ。
    ''' 「.\old」のように \ を含めて書くと、カレントフォルダ基準のフォルダの中に、オーダーフォルダ名のフォルダを作って移動する。
    ''' </summary>
    Public Property OldFolder As String = "old"

    ' ----------------------------------------------------------------
    ' 入荷予定ファイル
    ' ----------------------------------------------------------------

    ''' <summary>
    ''' 各オーダーフォルダの中の入荷予定ファイル名（Excel）。
    ''' 無いときは、同じ名前の .csv（以前の版の入荷予定ファイル）があればその内容を引き継いで作る。
    ''' </summary>
    Public Property PlanFileName As String = "入荷予定.xlsx"

    ''' <summary>
    ''' 入荷予定の表のシート名。新しく作るときはこの名前にし、読み書きするときはこの名前のシートを使う
    ''' （無ければ先頭のシート）。Excel で「シートの挿入」をすると新しいシートは左側に入るので、
    ''' 先頭のシートを決め打ちせずに名前で探す。
    ''' </summary>
    Public Property PlanSheetName As String = "入荷予定"

    ''' <summary>最終更新日の列名。入荷予定ファイルに無ければ、最後の列に追加する。</summary>
    Public Property LastUpdatedColumn As String = "最終更新日"

    ''' <summary>最終更新日の書式（.NET の日時書式）。行を追加・上書きしたときに、この書式で現在時刻を入れる。</summary>
    Public Property LastUpdatedFormat As String = "yyyy/MM/dd HH:mm:ss"

    ''' <summary>
    ''' 状態の列名。入荷予定ファイルに無ければ、先頭の列に追加する。
    ''' 追加した行 = NewText、上書きした行 = 空、今回更新しなかった行 = CompletedText を入れる。
    ''' </summary>
    Public Property StatusColumn As String = "状態"

    ''' <summary>今回のマージで更新しなかった行（受信 Excel に載っていなかった行）の状態の列に入れる文字。</summary>
    Public Property CompletedText As String = "完納"

    ''' <summary>
    ''' 今回のマージで新しく追加した行の状態の列に入れる文字。
    ''' 後の受信ファイルでその行が上書きされたら消す（同じ実行の中の、次の受信ファイルでの上書きでも消す）。
    ''' </summary>
    Public Property NewText As String = "新規"

    ''' <summary>状態が CompletedText（完納）の行の背景色。"#RRGGBB" の形式。空なら色を付けない。</summary>
    Public Property UntouchedRowColor As String = "#D9D9D9"

    ''' <summary>状態が NewText（新規）の行の背景色。"#RRGGBB" の形式。空なら色を付けない。</summary>
    Public Property AddedRowColor As String = "#FFFF00"

    ''' <summary>
    ''' 入荷予定ファイルの行と受信 Excel の行を「同じ行」とみなすための列（例: オーダー番号と品番）。
    ''' 値が同じ行は上書き、無い行は追加する。比較では前後の空白を無視し、大文字・小文字を区別しない。
    ''' 空なら、入荷予定ファイルと受信 Excel の両方にある列すべてで判定する。
    ''' どれか1つでも値が空の行（例: 品番が空）は、照合にも取り込みにも使わない（<see cref="KeyBlankValues"/> に書いた列は除く）。
    ''' </summary>
    Public Property KeyColumns As List(Of String) = New List(Of String)()

    ''' <summary>
    ''' キー列が空白のときに、照合で使う値（列名 → 値）。
    ''' </summary>
    ''' <remarks>
    ''' <para>例: <c>{ "分納回数": "1" }</c> なら、分納回数が空白の行は「1」として照合する。
    ''' 空白の行と「1」の行は同じ行として上書きされる（「2」の行は別の行）。</para>
    ''' <para>ここに書いた列は、空白でも「キーが空」にならないので、行は取り込まれる。</para>
    ''' <para>読み替えるのは比べるときだけ。セルには受信ファイルの値がそのまま入る（空白なら空白のまま）。</para>
    ''' <para>列は <see cref="KeyColumns"/> にも入れておくこと（無いと起動時にエラー）。値を空にするのもエラー。</para>
    ''' <para>既存の入荷予定ファイルにこの列が無いときは、最終更新日の列の前に足す。
    ''' 足した列は空白なので、今までの行は「1」として照合される（KeyColumns に後から足しても、既存のファイルがエラーにならない）。</para>
    ''' </remarks>
    Public Property KeyBlankValues As Dictionary(Of String, String) = New Dictionary(Of String, String)()

    ' ----------------------------------------------------------------
    ' 文字コード・ログ・バックアップ
    ' ----------------------------------------------------------------

    ''' <summary>分割CSVと、以前の版の入荷予定ファイル（CSV）の文字コード。shift_jis / utf-8 / utf-8-bom。</summary>
    Public Property CsvEncoding As String = "shift_jis"

    ''' <summary>ログの保存日数。起動するたびに、最終更新がこれより前のログファイルを削除する。0 なら削除しない。</summary>
    Public Property LogRetentionDays As Integer = 30

    ''' <summary>
    ''' 1ファイルあたりのログの上限サイズ（KB）。起動したときにその日のログがこれを超えていたら、
    ''' yyyyMMdd_1.log, _2.log … と新しいファイルに切り替える。0 なら上限なし。
    ''' </summary>
    Public Property LogMaxSizeKB As Integer = 1024

    ''' <summary>
    ''' 入荷予定ファイルのバックアップを残す世代数。マージする前に日時付きでコピーし、
    ''' 受信ファイルの処理が成功したら、新しいものからこの数だけ残して古いものを消す。0 ならバックアップしない。
    ''' </summary>
    Public Property BackupGenerations As Integer = 10

    ''' <summary>バックアップの保存先。各オーダーフォルダの中のフォルダ名。</summary>
    Public Property BackupFolder As String = "backup"
End Class

''' <summary>
''' 行の抽出条件（settings.json の RowFilters の1件分）。
''' </summary>
''' <example>
''' settings.json の書き方の例:
''' <code>
''' { "Column": "数量", "Operator": "NotEmpty" }
''' { "Column": "区分", "Operator": "In", "Values": [ "入荷", "追加" ] }
''' { "Column": "品番", "Operator": "Regex", "Value": "^A-" }
''' </code>
''' </example>
Public NotInheritable Class RowFilter
    ''' <summary>判定する列名（受信 Excel の見出し）。OutputColumns に無い列も指定できる。</summary>
    Public Property Column As String = ""

    ''' <summary>
    ''' 比べ方。
    ''' Equals（一致）/ NotEquals（不一致）/ Contains（含む）/ NotContains（含まない）/
    ''' In（Values のどれかと一致）/ NotIn（Values のどれとも不一致）/ Empty（空）/ NotEmpty（空でない）/
    ''' Regex（Value の正規表現に一致）。大文字・小文字は区別しない。
    ''' </summary>
    ''' <remarks>Operator は VB の予約語なので、[Operator] と書く（settings.json の項目名は Operator のまま）。</remarks>
    Public Property [Operator] As String = "Equals"

    ''' <summary>比較する値（Equals / NotEquals / Contains / NotContains / Regex で使う）。</summary>
    Public Property Value As String = ""

    ''' <summary>比較する値の一覧（In / NotIn で使う）。</summary>
    Public Property Values As List(Of String) = New List(Of String)()

    Private Const IgnoreCase As StringComparison = StringComparison.OrdinalIgnoreCase

    ''' <summary>使える Operator の名前（settings.json に書く形。エラーのメッセージに使う）。</summary>
    Friend Shared ReadOnly OperatorNames As String() =
        {"Equals", "NotEquals", "Contains", "NotContains", "In", "NotIn", "Empty", "NotEmpty", "Regex"}

    ''' <summary>使える Operator（小文字。起動時の確認に使う）。</summary>
    Friend Shared ReadOnly Operators As New HashSet(Of String)(OperatorNames.Select(Function(n) n.ToLowerInvariant()))

    ''' <summary>セルの値がこの条件を満たすか。</summary>
    ''' <param name="cell">判定するセルの値。前後の空白は無視する（Nothing は空として扱う）。</param>
    ''' <exception cref="InvalidOperationException">Operator が上のどれでもないとき。</exception>
    Public Function IsMatch(cell As String) As Boolean
        Dim v As String = If(cell, "").Trim()
        Select Case [Operator].ToLowerInvariant()
            ' 大文字・小文字は区別しない（例: "abc" と "ABC" は一致とみなす）
            Case "equals" : Return String.Equals(v, Value, IgnoreCase)
            Case "notequals" : Return Not String.Equals(v, Value, IgnoreCase)
            Case "contains" : Return v.Contains(Value, IgnoreCase)
            Case "notcontains" : Return Not v.Contains(Value, IgnoreCase)
            ' Values の各値も前後の空白を無視して比べる
            Case "in" : Return Values.Any(Function(x) String.Equals(v, x.Trim(), IgnoreCase))
            Case "notin" : Return Not Values.Any(Function(x) String.Equals(v, x.Trim(), IgnoreCase))
            Case "empty" : Return v.Length = 0
            Case "notempty" : Return v.Length > 0
            ' 正規表現は部分一致（全体と一致させたいときは ^ と $ を付ける）
            Case "regex" : Return Regex.IsMatch(v, Value, RegexOptions.IgnoreCase)
            Case Else : Throw New InvalidOperationException($"RowFilters の Operator「{[Operator]}」は使えません。")
        End Select
    End Function
End Class
