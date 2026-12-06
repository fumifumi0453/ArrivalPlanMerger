<#
.SYNOPSIS
  入荷予定ファイル自動更新スクリプト

  1. Excel を CSV にする
  2. 必要な列だけに加工する
  3. 必要な行だけ抜き出す
  4. オーダー番号でファイルを分ける
  5. オーダー別フォルダに移動する
  6. 各フォルダの入荷予定ファイル（Excel）に新しい内容をマージする
     （キー列が同じ行があれば上書き、無ければ追加。追加・上書きした行は最終更新日を現在時刻にする）
  7. マージに使った新しいファイルをオールドフォルダに移動する

  動作環境: Windows PowerShell 5.1 / Excel がインストールされていること
#>

# =====================================================================
# 設定（ここを実際の環境に合わせて書き換えてください）
# =====================================================================
$Config = @{
    # 処理対象の Excel を置くフォルダ
    InputFolder      = 'C:\Work\入荷\受信'
    # 処理が終わった Excel の移動先（必須。InputFolder とは別のフォルダにする）
    # 移動しないと、次の実行で同じファイルを取り込み直して「新規」が消えてしまう
    ProcessedFolder  = 'C:\Work\入荷\受信\処理済'
    # 読み込むシート名（'' なら先頭シート）
    SheetName        = ''
    # 見出し行の行番号（1始まり。見出しより上の行は捨てる）
    HeaderRow        = 1

    # CSV と入荷予定ファイルに残す列（この順番で出力。OrderNoColumn と KeyColumns の列は必ず入れる）
    OutputColumns    = @('オーダー番号', '品番', '品名', '数量', '入荷予定日')
    # ファイル分割に使う列
    OrderNoColumn    = 'オーダー番号'
    # オーダー名の列（フォルダ名に使う。OutputColumns に無くてもよい。'' ならオーダー番号だけ）
    OrderNameColumn  = 'オーダー名'

    # 残す行の条件（すべて満たす行だけ残す。@() なら全行）
    # Operator: Equals / NotEquals / Contains / NotContains / In / NotIn / Empty / NotEmpty / Regex
    # 判定は元の全列で行うので、OutputColumns に無い列でも絞り込める
    RowFilters       = @(
        @{ Column = '数量'; Operator = 'NotEmpty' }
        @{ Column = '区分'; Operator = 'In'; Values = @('入荷', '追加') }
    )

    # オーダー別フォルダの親フォルダ（この下に「オーダー番号：オーダー名」のフォルダを作る）
    OrderRootFolder  = 'C:\Work\入荷\オーダー'
    # オーダー別フォルダが無いとき作るか（$false ならスキップして警告）
    CreateOrderFolderIfMissing = $true
    # オーダー別フォルダ名。{order} = オーダー番号, {name} = オーダー名
    # 区切りは全角の「：」（半角の : はフォルダ名に使えない）
    # 同じオーダー番号の既存フォルダ（オーダー名が違う、以前の形式「番号」「番号__名前」「[番号]名前」など）は自動でこの名前に付け直す
    OrderFolderNameFormat = '{order}：{name}'
    # 今回分割ファイルが作られなかったオーダーは、フォルダ名の前に CompletedFolderPrefix を付ける（中のファイルは操作しない）
    # 完納になったオーダーがまた来たら、印を外して使う
    CompleteMissingOrders = $true
    CompletedFolderPrefix = '【完納】'
    # マージに使った分割CSVの移動先（相対パスなら各オーダーフォルダの中）
    OldFolder        = 'old'

    # 各オーダーフォルダ内の入荷予定ファイル名（Excel）
    # 同じ名前の .csv が既にあれば、初回にその内容を引き継ぐ
    PlanFileName     = '入荷予定.xlsx'
    # 入荷予定ファイルを新規作成するときのシート名
    PlanSheetName    = '入荷予定'
    # 最後の列に追加する最終更新日（行を追加・上書きしたときに現在時刻を入れる）
    LastUpdatedColumn = '最終更新日'
    LastUpdatedFormat = 'yyyy/MM/dd HH:mm:ss'
    # 先頭の列に追加する状態の列
    #   新しく追加した行     → NewText（後で上書きされたら消す）
    #   上書きした行         → 空
    #   今回更新しなかった行 → CompletedText
    StatusColumn     = '状態'
    NewText          = '新規'
    CompletedText    = '完納'
    # 状態が「完納」の行の背景色（'#RRGGBB'。'' なら色を付けない）
    UntouchedRowColor = '#D9D9D9'
    # 状態が「新規」の行の背景色（'#RRGGBB'。'' なら色を付けない）
    AddedRowColor     = '#FFFF00'
    # 同じ行とみなす列（@() なら、入荷予定ファイルと新しいファイルの両方にある列すべてで判定）
    KeyColumns       = @('オーダー番号', '品番')

    # 入荷予定ファイルのバックアップ。各オーダーフォルダの backup に日時付きで保存し、
    # 新しい方から BackupGenerations 世代だけ残す（0 ならバックアップしない）
    BackupGenerations = 10
    BackupFolder      = 'backup'

    # ログの保存日数（これより古いログは削除。0 なら削除しない）
    LogRetentionDays = 30
    # 1ファイルあたりのログの上限サイズ(KB)。超えたら _1, _2 … に切り替える（0 なら無制限）
    LogMaxSizeKB     = 1024
}
# =====================================================================

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

# CSV の文字コード（Shift_JIS）。Windows PowerShell 5.1 の 'Default' は日本語環境で Shift_JIS
$CsvEncoding = 'Default'

# ログフォルダはスクリプトと同じ場所の logs。作れない・書き込めないときは %LOCALAPPDATA%\ArrivalPlanMerger\logs
# （どちらにも書けなければ画面にだけ出す。二重起動を防ぐロックファイルは、ログの場所によらずスクリプトと同じ場所の logs に作る）
$LogFile = $null
$deletedLogs = @()
$logFailures = @()
$logCandidates = @(Join-Path $PSScriptRoot 'logs')
if ($env:LOCALAPPDATA) { $logCandidates += [IO.Path]::Combine($env:LOCALAPPDATA, 'ArrivalPlanMerger', 'logs') }
$logBase = Get-Date -Format 'yyyyMMdd'
foreach ($dir in $logCandidates) {
    try {
        [void][IO.Directory]::CreateDirectory($dir)

        # 保存日数より古いログを削除する
        $deleted = @()
        if ($Config.LogRetentionDays -gt 0) {
            $limit = (Get-Date).Date.AddDays(-$Config.LogRetentionDays)
            foreach ($oldLog in @(Get-ChildItem -LiteralPath $dir -Filter '*.log' -File | Where-Object { $_.LastWriteTime -lt $limit })) {
                try { Remove-Item -LiteralPath $oldLog.FullName -Force; $deleted += $oldLog.Name } catch { }   # 消せないログは次回に回す
            }
        }

        # その日のログが上限サイズを超えていたら yyyyMMdd_1.log, _2.log … に切り替える
        $file = Join-Path $dir "$logBase.log"
        if ($Config.LogMaxSizeKB -gt 0) {
            $n = 1
            while ((Test-Path -LiteralPath $file) -and (Get-Item -LiteralPath $file).Length -ge ($Config.LogMaxSizeKB * 1KB)) {
                $file = Join-Path $dir ("{0}_{1}.log" -f $logBase, $n)
                $n++
            }
        }

        # 実際に書くログファイルに追記できるか確かめる（読み取り専用・Excel で開いている などは、ここで分かる。C#版と同じ開き方）
        $fs = [IO.File]::Open($file, [IO.FileMode]::Append, [IO.FileAccess]::Write, [IO.FileShare]::ReadWrite)
        $fs.Dispose()

        $LogFile = $file
        $deletedLogs = $deleted
        break
    }
    catch { $logFailures += ('{0} ({1})' -f $dir, $_.Exception.Message) }
}

$script:LogWriteFailed = $false
function Write-Log([string]$Message) {
    $line = '{0} {1}' -f (Get-Date -Format 'yyyy/MM/dd HH:mm:ss'), $Message
    Write-Host $line
    if ($script:LogFile) {
        # ログに書けなくても（ほかのプログラムが一瞬開いていた など）処理は止めない。
        # 書けなかったことは、最初の1回だけ画面に出す（気づけるように）
        try { Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 }
        catch {
            if (-not $script:LogWriteFailed) {
                $script:LogWriteFailed = $true
                $now = Get-Date -Format 'yyyy/MM/dd HH:mm:ss'
                Write-Host "$now [警告] ログファイルに書けない行があります（以降は知らせません）: $($script:LogFile) ($($_.Exception.Message))"
            }
        }
    }
}

foreach ($lf in $logFailures) { Write-Log "[警告] ログフォルダに書き込めません: $lf" }
if (-not $LogFile) { Write-Log '[警告] ログファイルに書き込めないため、画面にだけ出力します。' }
if ($deletedLogs.Count -gt 0) { Write-Log ('古いログを削除: ' + ($deletedLogs -join ', ')) }

# ファイル名・フォルダ名に使えない文字（\ / : * ? " < > | と制御文字）を _ に置き換える
function Get-SafeName([string]$Name) {
    foreach ($c in [IO.Path]::GetInvalidFileNameChars()) { $Name = $Name.Replace($c, '_') }
    return $Name
}

# Windows の予約名（ファイル名・フォルダ名に使えない名前。大文字・小文字は区別しない）
$ReservedNames = @('CON', 'PRN', 'AUX', 'NUL') + @(1..9 | ForEach-Object { "COM$_"; "LPT$_" })

# ファイル・フォルダを作るときの名前にする。Get-SafeName に加えて、Windows で困る名前も直す
#   ・末尾の「.」と空白は _ にする（Windows は末尾の「.」と空白を無視するので、"A1." が "A1" と同じフォルダになったり、".." が親フォルダになったりする）
#   ・予約名（CON・PRN・AUX・NUL・COM1〜9・LPT1〜9。"CON.csv" のような拡張子付きも）は前に _ を付ける
#   ・空なら "_"
# 例: "A1." → "A1_"、".." → "__"、"CON" → "_CON"
# 名前の先頭部分だけを比べるとき（既存フォルダの照合）は、末尾が変わると比べられないので Get-SafeName を使う
function Get-SafeFileName([string]$Name) {
    $chars = (Get-SafeName $Name).ToCharArray()
    for ($i = $chars.Length - 1; $i -ge 0; $i--) {
        if ($chars[$i] -ne [char]'.' -and $chars[$i] -ne [char]' ') { break }
        $chars[$i] = [char]'_'
    }
    $safe = -join $chars
    if ($safe.Length -eq 0) { $safe = '_' }
    if ($ReservedNames -contains $safe.Split('.')[0].TrimEnd()) { $safe = '_' + $safe }
    return $safe
}

# Get-SafeFileName が予約名のために前に付けた _ を外した名前（付いていなければそのまま）
# 既存フォルダの名前を、オーダー番号で決まる先頭部分（Get-SafeName で作る）と比べるときに使う
# 例: "_CON.1：東京" → "CON.1：東京"、"_A1：東京" → "_A1：東京"（A1 は予約名ではないので、そのまま）
function Remove-ReservedMark([string]$Name) {
    if ($Name.Length -gt 1 -and $Name[0] -eq [char]'_' -and $ReservedNames -contains $Name.Substring(1).Split('.')[0].TrimEnd()) {
        return $Name.Substring(1)
    }
    return $Name
}

# ---------------------------------------------------------------------
# Excel 本体（起動は最初の1回だけ。全ファイルで使い回す）
# ---------------------------------------------------------------------
$script:Excel = $null

function Release-Com($o) {
    if ($o) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) }
}

# CSV の区切り文字（Excel の設定の「リストの区切り文字」。日本語環境では ,）
$script:CsvDelimiter = ','

function Start-Excel {
    $script:Excel = New-Object -ComObject Excel.Application
    $script:Excel.Visible = $false
    $script:Excel.DisplayAlerts = $false
    # CSV をこの PC の設定で保存する（Convert-ExcelToCsv）ので、読むときの区切り文字も合わせる（5 = xlListSeparator）
    try {
        $sep = [string]$script:Excel.International(5)
        if ($sep.Length -eq 1) { $script:CsvDelimiter = $sep }
    }
    catch { }
}

function Stop-Excel {
    if ($script:Excel) {
        $script:Excel.Quit()
        Release-Com $script:Excel
        $script:Excel = $null
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# ---------------------------------------------------------------------
# ① Excel → CSV（Excel 本体で「名前を付けて保存」する）
#    保存した CSV の文字コード（Import-Csv の -Encoding に渡す名前）を $script:TempCsvEncoding に入れる
# ---------------------------------------------------------------------
$script:TempCsvEncoding = 'UTF8'
function Convert-ExcelToCsv([string]$ExcelPath, [string]$CsvPath) {
    $wb = $null; $ws = $null
    try {
        # 読み取り専用で開く（元ファイルは変更しない）
        $wb = $script:Excel.Workbooks.Open($ExcelPath, 0, $true)
        if ($Config.SheetName) { $ws = $wb.Worksheets.Item($Config.SheetName) }
        else                   { $ws = $wb.Worksheets.Item(1) }
        $ws.Activate()

        # 見出しより上の行を削除（メモリ上だけ）
        if ($Config.HeaderRow -gt 1) {
            [void]$ws.Range("1:$($Config.HeaderRow - 1)").EntireRow.Delete()
        }

        # 12桁以上の整数は「標準」書式だと指数表記（例: 4.90123E+12）で表示され、CSV にもそのまま出てしまう。
        # JAN コードなどが壊れないよう、そのセルだけ書式を「0」にしてから保存する
        # （読み取り専用で開いていて上書き保存しないので、元のファイルは変わらない）
        $ur = $ws.UsedRange
        $vals = $ur.Value2
        if ($vals -is [Array]) {
            $r0 = $ur.Row; $c0 = $ur.Column
            for ($r = 1; $r -le $vals.GetLength(0); $r++) {
                for ($c = 1; $c -le $vals.GetLength(1); $c++) {
                    $x = $vals[$r, $c]
                    if ($x -is [double] -and [Math]::Abs($x) -ge 1e11 -and $x -eq [Math]::Floor($x)) {
                        $cell = $ws.Cells.Item($r0 + $r - 1, $c0 + $c - 1)
                        if ($cell.NumberFormat -eq 'General') { $cell.NumberFormat = '0' }
                        Release-Com $cell
                    }
                }
            }
        }
        Release-Com $ur

        # CSV は画面に表示されている文字のまま保存されるので、列幅が狭くて「####」と表示されている日付などは「####」のまま保存されてしまう。
        # 非表示の列も表示し、列幅を内容に合わせてから保存する（メモリ上だけ。元のファイルは変わらない）
        try {
            $cols = $ws.UsedRange.EntireColumn
            $cols.Hidden = $false
            [void]$cols.AutoFit()
            Release-Com $cols
        }
        catch { }   # シートが保護されているなどで変えられなくても続ける

        # 62 = xlCSVUTF8（UTF-8 の CSV。表示されている書式のまま出力される）
        # 6 = xlCSV だと日本語環境では Shift_JIS になり、Shift_JIS で表せない文字（「𠮷」など）が「?」に化けて入荷予定ファイルに入ってしまう。
        # CSV UTF-8 で保存できないとき（2013 以前などの古い Excel）だけ、この受信ファイルは xlCSV で保存する
        # （失敗の理由は形式とは限らない（一時的なエラーなど）ので、覚えておかずに受信ファイルごとに CSV UTF-8 から試す）
        # SaveAs の12番目の引数 Local を $true にして、日付などをこの PC の Excel の画面と同じ形式で保存する。
        # 省略すると英語（米国）の形式で保存され、「短い日付形式」の日付が 2026/12/4 ではなく 12/4/2026 になる
        $m = [Type]::Missing
        try {
            $wb.SaveAs($CsvPath, 62, $m, $m, $m, $m, $m, $m, $m, $m, $m, $true)
            $script:TempCsvEncoding = 'UTF8'
            return
        }
        catch {
            $e = $_.Exception
            while ($null -ne $e.InnerException) { $e = $e.InnerException }
            Write-Log "  [警告] CSV UTF-8 で保存できないため、Shift_JIS の CSV で読み込みます（Shift_JIS で表せない文字は「?」になります）: $($e.Message)"
        }
        $wb.SaveAs($CsvPath, 6, $m, $m, $m, $m, $m, $m, $m, $m, $m, $true)
        $script:TempCsvEncoding = $CsvEncoding
    }
    finally {
        if ($wb) { $wb.Close($false) }
        Release-Com $ws; Release-Com $wb
    }
}

# ---------------------------------------------------------------------
# 入荷予定ファイル（Excel）の読み書き
# ---------------------------------------------------------------------
# 入荷予定の表のシート。PlanSheetName と同じ名前のシートがあればそれ、無ければ先頭のシート
# （Excel で「シートの挿入」をすると新しいシートは左側に入るので、先頭のシートとは限らない）
function Get-PlanSheet($Workbook) {
    if ($Config.PlanSheetName) {
        try { return $Workbook.Worksheets.Item($Config.PlanSheetName) } catch { }
    }
    return $Workbook.Worksheets.Item(1)
}

# 入荷予定ファイルの、文字列でないセル（手で入力した数値や日付）を、画面の表示に近い文字列にする
#   「標準」書式の整数 → 全桁（12桁以上でも指数表記にしない）
#   それ以外の書式     → セルの表示（日付なら 2026/12/01 など）
function Format-PlanCell($Sheet, [int]$Row, [int]$Col, [double]$Value) {
    $cell = $Sheet.Cells.Item($Row, $Col)
    try {
        if ($cell.NumberFormat -eq 'General') {
            if ($Value -eq [Math]::Floor($Value) -and [Math]::Abs($Value) -lt 1e15) { return ([decimal]$Value).ToString() }
            return $Value.ToString()
        }
        if (-not $script:PlanColumnsFitted) {
            # 列幅が狭いと表示が #### になるので、読む前に列幅を合わせる（読み取り専用なので保存はしない）
            [void]$Sheet.UsedRange.Columns.AutoFit()
            $script:PlanColumnsFitted = $true
        }
        return [string]$cell.Text
    }
    finally { Release-Com $cell }
}

function Read-PlanXlsx([string]$Path) {
    $wb = $null; $ws = $null; $range = $null
    $script:PlanColumnsFitted = $false
    try {
        $wb = $script:Excel.Workbooks.Open($Path, 0, $true)
        $ws = Get-PlanSheet $wb
        $ur = $ws.UsedRange
        $lastRow = $ur.Row + $ur.Rows.Count - 1
        $lastCol = $ur.Column + $ur.Columns.Count - 1
        Release-Com $ur

        $range = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($lastRow, $lastCol))
        $v = $range.Value2
        if ($v -isnot [Array]) {
            # セルが1つしか無いとき
            $one = New-Object 'object[,]' 1, 1
            $one[0, 0] = $v
            $v = $one
            $base = 0
        } else {
            $base = 1   # Excel から返る配列は 1 始まり
        }
        $nRows = $v.GetLength(0); $nCols = $v.GetLength(1)

        $cols = @()
        for ($c = 0; $c -lt $nCols; $c++) {
            $cols += ([string]$v[$base, ($c + $base)]).Trim()
        }
        # 末尾の空の見出しは捨てる
        while ($cols.Count -gt 0 -and $cols[-1] -eq '') { $cols = @($cols[0..($cols.Count - 2)]) }

        # 1行目が空なのにデータがあるときは止める（そのまま進むと、既存の行を消してしまう）
        if ($cols.Count -eq 0) {
            foreach ($x in $v) {
                if ($null -ne $x -and ([string]$x).Trim() -ne '') {
                    throw "入荷予定ファイルのシート「$($ws.Name)」の1行目（見出し行）が空です。1行目に見出しを入れてください: $Path"
                }
            }
        }

        $rows = New-Object System.Collections.ArrayList
        $blankRows = New-Object System.Collections.Generic.List[int]   # 飛ばした空行のシート上の行番号
        $lastDataRow = 1
        for ($r = 1; $r -lt $nRows; $r++) {
            $obj = [ordered]@{}
            $empty = $true
            for ($c = 0; $c -lt $cols.Count; $c++) {
                $x = $v[($r + $base), ($c + $base)]
                # 手で入力した数値・日付は Value2 だと数値（日付はシリアル値）なので、表示に近い文字列にする
                if ($x -is [double]) { $s = Format-PlanCell $ws ($r + 1) ($c + 1) $x }
                else                 { $s = [string]$x }
                if ($s.Trim() -ne '') { $empty = $false }
                $obj[$cols[$c]] = $s
            }
            if ($empty) { $blankRows.Add($r + 1) }
            else        { [void]$rows.Add([pscustomobject]$obj); $lastDataRow = $r + 1 }
        }
        # 最後のデータ行より下の空行（色だけ付いた行など）は、書き込み後の「古い行の削除」で消えるので除く
        $blankRows = @($blankRows | Where-Object { $_ -lt $lastDataRow })
        return @{ Cols = $cols; Rows = $rows; BlankRows = $blankRows }
    }
    finally {
        if ($wb) { $wb.Close($false) }
        Release-Com $range; Release-Com $ws; Release-Com $wb
    }
}

# '#RRGGBB' → Excel の色（BGR の整数）。空なら $null
function ConvertTo-ExcelColor([string]$Html) {
    if ([string]::IsNullOrWhiteSpace($Html)) { return $null }
    $hex = $Html.Trim().TrimStart('#')
    return [Convert]::ToInt32($hex.Substring(0, 2), 16) +
           [Convert]::ToInt32($hex.Substring(2, 2), 16) * 256 +
           [Convert]::ToInt32($hex.Substring(4, 2), 16) * 65536
}

# $StatusCol     : 状態の列名。行の背景色はこの列の値で決める
# $BlankRows     : 読み込むときに飛ばした空行のシート上の行番号
# $StatusInserted: 状態の列を今回先頭に追加したか（既存ファイルなら列ごと挿入して書式もずらす）
# $InsertedLastUpdatedIdx: 最終更新日の列を今回追加したときはその位置（0始まり）、追加していなければ -1
function Save-PlanXlsx([string]$Path, [string[]]$Cols, $Rows, [string]$StatusCol, [int[]]$BlankRows, [bool]$StatusInserted,
                       [int]$InsertedLastUpdatedIdx) {
    $wb = $null; $ws = $null; $range = $null
    $isNew = -not (Test-Path -LiteralPath $Path)
    try {
        if ($isNew) {
            $wb = $script:Excel.Workbooks.Add()
            $ws = $wb.Worksheets.Item(1)
            $ws.Name = $Config.PlanSheetName
        } else {
            # 既存ファイルは値だけ書き換える（列幅や色などの書式は残る）
            $wb = $script:Excel.Workbooks.Open($Path)
            $ws = Get-PlanSheet $wb
        }

        if (-not $isNew) {
            # 読み込むときに飛ばした空行を、シートからも行ごと削除する
            # （詰めて書くだけだと、見出しより右の列に手で書いたメモがデータとずれるため）
            # COM の呼び出し回数を減らすため、続いている行はまとめて、下から削除する
            $sorted = @($BlankRows | Sort-Object -Descending)
            $i = 0
            while ($i -lt $sorted.Count) {
                $bottom = $sorted[$i]; $top = $bottom
                while ($i + 1 -lt $sorted.Count -and $sorted[$i + 1] -eq $top - 1) { $i++; $top = $sorted[$i] }
                [void]$ws.Range("${top}:${bottom}").EntireRow.Delete()
                $i++
            }

            # 状態の列を今回追加したときは、シートにも列ごと挿入する（列幅などの書式もデータと一緒にずらす）
            if ($StatusInserted -and $Cols[0] -eq $StatusCol) {
                [void]$ws.Range('A:A').EntireColumn.Insert()
            }

            # 最終更新日の列を今回追加したときも、列ごと挿入する（見出しのすぐ右に手で書いたメモの列を上書きしないため）
            if ($InsertedLastUpdatedIdx -ge 0) {
                $luCell = $ws.Cells.Item(1, $InsertedLastUpdatedIdx + 1)
                [void]$luCell.EntireColumn.Insert()
                Release-Com $luCell
            }
        }

        # 書き込む前の最終行（元の最終行より下に古い行が残らないよう後で消す）
        $oldLastRow = 0
        if (-not $isNew) {
            $ur = $ws.UsedRange
            $oldLastRow = $ur.Row + $ur.Rows.Count - 1
            Release-Com $ur
        }

        $rowList = @($Rows)
        $n = $rowList.Count + 1
        $arr = New-Object 'object[,]' $n, $Cols.Count
        for ($c = 0; $c -lt $Cols.Count; $c++) { $arr[0, $c] = $Cols[$c] }
        for ($r = 0; $r -lt $rowList.Count; $r++) {
            for ($c = 0; $c -lt $Cols.Count; $c++) { $arr[($r + 1), $c] = [string]$rowList[$r].($Cols[$c]) }
        }

        $range = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($n, $Cols.Count))
        # 先頭の 0 が消えたり日付に化けたりしないよう、すべて文字列で書く
        $range.NumberFormat = '@'
        $range.Value2 = $arr

        # 書き込んだ範囲より下に残っている古い行を削除する
        if ($oldLastRow -gt $n) {
            [void]$ws.Range("$($n + 1):$oldLastRow").EntireRow.Delete()
        }

        # 行の背景色は状態の列で決める: 「新規」= 黄色 / 「完納」= グレー / それ以外 = 色なし
        # COM の呼び出し回数を減らすため、同じ状態が続く行はまとめて塗る
        $colors = @{
            added     = ConvertTo-ExcelColor $Config.AddedRowColor
            updated   = $null
            untouched = ConvertTo-ExcelColor $Config.UntouchedRowColor
        }
        $stateOf = {
            param($i)
            $v = [string]$rowList[$i].$StatusCol
            if ($v -ceq $Config.NewText) { 'added' } elseif ($v -ceq $Config.CompletedText) { 'untouched' } else { 'updated' }
        }
        $start = 0
        for ($r = 1; $r -le $rowList.Count; $r++) {
            if ($r -lt $rowList.Count -and (& $stateOf $r) -eq (& $stateOf $start)) { continue }
            # $start ～ $r-1 行目（データ行。シート上は +2 行目）が同じ状態
            $band = $ws.Range($ws.Cells.Item($start + 2, 1), $ws.Cells.Item($r + 1, $Cols.Count))
            $color = $colors[(& $stateOf $start)]
            if ($null -eq $color) { $band.Interior.ColorIndex = -4142 }   # xlNone（色なし）
            else                  { $band.Interior.Color = $color }
            Release-Com $band
            $start = $r
        }

        if ($isNew) {
            $ws.Rows.Item(1).Font.Bold = $true
            [void]$range.Columns.AutoFit()
        }

        # 一時ファイルに保存してから置き換える（途中で落ちても元ファイルが壊れない）
        $tmp = "$Path.tmp.xlsx"
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force }
        $wb.SaveAs($tmp, 51)   # 51 = xlOpenXMLWorkbook (.xlsx)
        $wb.Close($false); $wb = $null
        Move-Item -LiteralPath $tmp -Destination $Path -Force
    }
    finally {
        if ($wb) { $wb.Close($false) }
        Release-Com $range; Release-Com $ws; Release-Com $wb
    }
}

# ---------------------------------------------------------------------
# CSV の書き込み（一時ファイル経由で置き換えるので途中で落ちても元が壊れない）
# ---------------------------------------------------------------------
function Save-Csv($Rows, [string[]]$Columns, [string]$Path) {
    # Shift_JIS で表せない文字（「𠮷」「〜」など）は「?」になる。分割CSV は記録用で、入荷予定ファイルには元の文字のまま入るので、
    # エラーにはせず警告を出す（C#版と同じく、見出しも調べる）
    # 1文字ずつ書いて読み戻し、「?」になるかで調べる。Shift_JIS の普段の置き換え方（「¥」→「\」など似た文字）で書けるものは警告しない
    $enc = [Text.Encoding]::Default
    $checked = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)   # 調べた文字（同じ文字は1回だけ）
    $bad = $null
    $values = @($Columns) + @(foreach ($r in @($Rows)) { foreach ($c in $Columns) { [string]$r.$c } })
    foreach ($v in $values) {
        for ($i = 0; $i -lt $v.Length; $i++) {
            if ([int]$v[$i] -lt 0x80) { continue }   # ASCII はどの文字コードでも書ける
            if ([char]::IsHighSurrogate($v[$i]) -and $i + 1 -lt $v.Length -and [char]::IsLowSurrogate($v[$i + 1])) {
                $ch = $v.Substring($i, 2); $i++
            }
            else { $ch = [string]$v[$i] }
            if (-not $checked.Add($ch)) { continue }
            if ($enc.GetString($enc.GetBytes($ch)).Contains('?')) { $bad = $ch; break }
        }
        if ($null -ne $bad) { break }
    }
    if ($null -ne $bad) {
        Write-Log "  [警告] 文字「$bad」などは Shift_JIS で表せないため、分割CSV では「?」になります（入荷予定ファイルには正しく入ります）: $([IO.Path]::GetFileName($Path))"
    }

    $tmp = "$Path.tmp"
    if (@($Rows).Count -eq 0) {
        # 行が無いときも見出しだけは書く
        ($Columns | ForEach-Object { '"' + $_.Replace('"', '""') + '"' }) -join ',' |
            Set-Content -LiteralPath $tmp -Encoding $CsvEncoding
    }
    else {
        $Rows | Select-Object -Property $Columns |
            Export-Csv -LiteralPath $tmp -NoTypeInformation -Encoding $CsvEncoding
    }
    Move-Item -LiteralPath $tmp -Destination $Path -Force
}

# 同じ名前のファイルがあれば _2, _3 … を付けた名前を返す
function Get-UniquePath([string]$Path) {
    if (-not [IO.File]::Exists($Path)) { return $Path }
    $dir  = [IO.Path]::GetDirectoryName($Path)
    $name = [IO.Path]::GetFileNameWithoutExtension($Path)
    $ext  = [IO.Path]::GetExtension($Path)
    for ($i = 2; ; $i++) {
        $p = Join-Path $dir ("{0}_{1}{2}" -f $name, $i, $ext)
        if (-not [IO.File]::Exists($p)) { return $p }
    }
}

# 入荷予定ファイルを日時付きでバックアップする。作ったファイルのパスを返す（バックアップしないときは $null）
# 古い世代の整理は、受信ファイルの処理が成功したときに Remove-OldBackups で行う
# （失敗した回のバックアップで世代が埋まり、古い世代が消えないようにするため）
function Backup-Plan([string]$PlanPath) {
    if ($Config.BackupGenerations -le 0) { return $null }

    $dir = Join-Path ([IO.Path]::GetDirectoryName($PlanPath)) $Config.BackupFolder
    [void][IO.Directory]::CreateDirectory($dir)
    $base = [IO.Path]::GetFileNameWithoutExtension($PlanPath)
    $ext  = [IO.Path]::GetExtension($PlanPath)
    $dest = Get-UniquePath (Join-Path $dir ("{0}_{1}{2}" -f $base, (Get-Date -Format 'yyyyMMdd_HHmmss'), $ext))
    [IO.File]::Copy($PlanPath, $dest)
    return $dest
}

# バックアップの古い世代を整理する。ファイル名の日時順で新しいものから世代数だけ残す
function Remove-OldBackups($CreatedBackups) {
    if ($Config.BackupGenerations -le 0) { return }
    $base = [IO.Path]::GetFileNameWithoutExtension($Config.PlanFileName)
    $ext  = [IO.Path]::GetExtension($Config.PlanFileName)
    $dirs = @($CreatedBackups | ForEach-Object { [IO.Path]::GetDirectoryName($_) } | Sort-Object -Unique)
    foreach ($dir in $dirs) {
        try {
            $olds = @([IO.Directory]::GetFiles($dir, "${base}_*$ext") |
                      Sort-Object { [IO.Path]::GetFileName($_) } -Descending -CaseSensitive |
                      Select-Object -Skip $Config.BackupGenerations)
            foreach ($o in $olds) {
                try { [IO.File]::Delete($o) } catch { }   # 消せないものは次回に回す
            }
        }
        catch { }   # 整理できなくても処理には影響しない
    }
}

# Excel で開いていても読めるように共有モードで全体を読む
function Read-AllBytesShared([string]$Path) {
    $fs = New-Object IO.FileStream($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    try {
        $ms = New-Object IO.MemoryStream
        $fs.CopyTo($ms)
        return ,$ms.ToArray()
    }
    finally { $fs.Dispose() }
}

# 実行中の状態（@{ Added; Updated }）の複製。$null なら $null
function Copy-RunState($State) {
    if ($null -eq $State) { return $null }
    $a = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $u = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $a.UnionWith($State.Added); $u.UnionWith($State.Updated)
    return @{ Added = $a; Updated = $u }
}

# 1つの受信ファイルで行った変更（$script:Changes）を元に戻す。全部戻せたら $true
# 元に戻さないと、次の実行で取り込み直したときに、今回追加した行が「上書き」と判定されて「新規」が消える
function Undo-FileChanges {
    $ch = $script:Changes
    $ok = $true
    foreach ($plan in @($ch.Plans.Keys)) {
        $original = $ch.Plans[$plan]
        try {
            if ($null -ne $original) {
                $tmp = "$plan.rollback.tmp"
                [IO.File]::WriteAllBytes($tmp, $original)
                if ([IO.File]::Exists($plan)) { [IO.File]::Delete($plan) }
                [IO.File]::Move($tmp, $plan)
            }
            elseif ([IO.File]::Exists($plan)) {
                [IO.File]::Delete($plan)   # この受信ファイルで新しく作った入荷予定ファイル
            }
        }
        catch {
            $ok = $false
            Write-Log "[エラー] 入荷予定ファイルを元に戻せませんでした: $plan ($($_.Exception.Message))"
        }
    }
    foreach ($plan in @($ch.Snaps.Keys)) {
        if ($null -eq $ch.Snaps[$plan]) { $script:RunStates.Remove($plan) }
        else                            { $script:RunStates[$plan] = $ch.Snaps[$plan] }
    }
    foreach ($folder in $ch.Folders) { [void]$script:ProcessedFolders.Remove($folder) }
    foreach ($moved in $ch.Moved) {
        try { [IO.File]::Delete($moved) } catch { }   # 残っても取り込み直したときに _2 が付くだけ
    }
    # この回のバックアップは、変更前と同じ内容なので消す（世代を無駄に使わないため）
    foreach ($backup in $ch.Backups) {
        try { [IO.File]::Delete($backup) } catch { }
    }
    # この回で新しく作ったオーダー別フォルダは、中にファイルが残っていなければ消す
    # （残しておくと、次の実行でそのオーダーが来なかったときに【完納】が付いてしまう）
    foreach ($folder in $ch.CreatedFolders) {
        try {
            if ([IO.Directory]::Exists($folder) -and
                @([IO.Directory]::GetFiles($folder, '*', [IO.SearchOption]::AllDirectories)).Count -eq 0) {
                [IO.Directory]::Delete($folder, $true)
                foreach ($key in @($script:OrderFolders.Keys)) {
                    if ($script:OrderFolders[$key] -eq $folder) { $script:OrderFolders.Remove($key) }
                }
            }
        }
        catch { }   # 消せなくても次の実行には影響しない
    }
    if ($ok -and $ch.Plans.Count -gt 0) {
        Write-Log "このファイルで変更した入荷予定ファイル $($ch.Plans.Count) 件を元に戻しました。次の実行で取り込み直します。"
    }
    return $ok
}

# フォルダ名の形式（例: '{order}：{name}'）から、フォルダ名に一致する正規表現を作る
function Get-FolderNamePattern([string]$Format) {
    $p = [regex]::Escape($Format).Replace('\{order}', '(.+)').Replace('\{name}', '(.*)')
    return New-Object regex ('^' + $p + '$'), ([Text.RegularExpressions.RegexOptions]::IgnoreCase)
}

# 入荷予定ファイルの見出し（行が0件でも取れるように1行目から読む）
function Get-CsvHeader([string]$Path) {
    $first = Get-Content -LiteralPath $Path -Encoding $CsvEncoding -TotalCount 1
    if (-not $first) { return @() }
    return @($first -split ',' | ForEach-Object { $_.Trim().Trim('"') })
}

function Test-RowFilter($Row, $Filter) {
    $cell = ([string]$Row.($Filter.Column)).Trim()
    $value = if ($Filter.ContainsKey('Value')) { [string]$Filter.Value } else { '' }
    $values = if ($Filter.ContainsKey('Values')) { @($Filter.Values) } else { @() }
    switch ($Filter.Operator) {
        # 大文字・小文字は区別しない（-eq / -contains / -match は既定で区別しない）
        'Equals'      { return $cell -eq $value }
        'NotEquals'   { return $cell -ne $value }
        'Contains'    { return $cell.IndexOf($value, [StringComparison]::OrdinalIgnoreCase) -ge 0 }
        'NotContains' { return $cell.IndexOf($value, [StringComparison]::OrdinalIgnoreCase) -lt 0 }
        'In'          { return $values -contains $cell }
        'NotIn'       { return $values -notcontains $cell }
        'Empty'       { return $cell.Length -eq 0 }
        'NotEmpty'    { return $cell.Length -gt 0 }
        'Regex'       { return $cell -match $value }
        default       { throw "RowFilters の Operator「$($Filter.Operator)」は使えません。" }
    }
}

# キーにするときのセルの値。前後の空白を除き、米国形式の日付（M/d/yyyy）で始まる値は、今の形式（yyyy/M/d）にする
# 以前の版は日付のセルを 12/4/2026 のような米国形式で入荷予定ファイルに書いていた。今の版は 2026/12/4 で書くので、
# そのまま比べると、日付の列がキーに入っているとき（KeyColumns が空のときも含む）に、更新後の最初の実行で
# 既存の行がすべて「完納」になり、同じ行が「新規」で追加されてしまう。キーを作るときだけ変え、セルの値は変えない（C#版と同じ）
# 例: "12/4/2026" → "2026/12/4"、"12/4/2026 9:05" → "2026/12/4 9:05"。月が 13 以上、日が 32 以上なら変えない
function Get-KeyValue([string]$Value) {
    $v = $Value.Trim()
    $m = [regex]::Match($v, '^([0-9]{1,2})/([0-9]{1,2})/([0-9]{4})(?=$|\s)', [Text.RegularExpressions.RegexOptions]::CultureInvariant)
    if (-not $m.Success) { return $v }
    $month = [int]$m.Groups[1].Value; $day = [int]$m.Groups[2].Value
    if ($month -lt 1 -or $month -gt 12 -or $day -lt 1 -or $day -gt 31) { return $v }
    return ('{0}/{1}/{2}' -f [int]$m.Groups[3].Value, $month, $day) + $v.Substring($m.Length)
}

function Get-RowKey($Row, [string[]]$KeyCols) {
    return ($KeyCols | ForEach-Object { Get-KeyValue ([string]$Row.$_) }) -join [char]0x1F
}

# 入荷予定ファイルにある、別のオーダー番号の行のオーダー番号（最初の1つ。無ければ $null）
# オーダー番号の列の値が $Order と違い、しかもフォルダ名がその番号のフォルダにも見える（Test-OrderFolderName）ときだけ「別のオーダー」とする
# （"A/1" のフォルダ「A_1：東京」に来た "A_1" や、「A1-2-東京」に来た "A1" が対象）
# 手で書いたメモ（「合計」など）や全角で打ち直した番号のように、このフォルダを指さない値は、別のオーダーとはしない（その行は「完納」になるだけ）
# 大文字・小文字は区別しない（オーダー番号の分け方と同じ）。空の値と、オーダー番号の列が無いファイルは対象外（C#版と同じ）
function Get-OtherPlanOrder($Cols, $Rows, [string]$Order, [string]$FolderName) {
    $orderCol = $Config.OrderNoColumn
    if (@($Cols) -notcontains $orderCol) { return $null }
    $checked = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($r in @($Rows)) {
        $v = ([string]$r.$orderCol).Trim()
        if ($v -eq '' -or $v -eq $Order -or -not $checked.Add($v)) { continue }
        if (Test-OrderFolderName $FolderName $v) { return $v }
    }
    return $null
}

# ---------------------------------------------------------------------
# ⑥ マージ
# ---------------------------------------------------------------------
# $Run: この実行の中で、この入荷予定ファイルに追加・上書きした行のキー（@{ Added = HashSet; Updated = HashSet }）
#       同じオーダーが複数のExcelに載っていても、先に取り込んだ行を完納にしないために使う
# $Order: オーダー番号（入荷予定ファイルに別のオーダーの行が無いか確かめるのに使う）
function Merge-Plan([string]$PlanPath, [string]$Order, $NewRows, $Run) {
    $csvPath = [IO.Path]::ChangeExtension($PlanPath, '.csv')
    $planRows = New-Object System.Collections.ArrayList

    $blankRows = @()
    if (Test-Path -LiteralPath $PlanPath) {
        $plan = Read-PlanXlsx $PlanPath
        $planCols = @($plan.Cols)
        $blankRows = @($plan.BlankRows)
        foreach ($r in $plan.Rows) { [void]$planRows.Add($r) }
        $backup = Backup-Plan $PlanPath
        if ($backup) { $script:Changes.Backups.Add($backup) }
    }
    elseif (Test-Path -LiteralPath $csvPath) {
        # 以前の CSV 版の入荷予定ファイルがあれば、その内容を引き継いで Excel にする
        $planCols = @(Get-CsvHeader $csvPath)
        foreach ($r in @(Import-Csv -LiteralPath $csvPath -Encoding $CsvEncoding)) { [void]$planRows.Add($r) }
        Write-Log "  CSV の入荷予定ファイルを Excel に移行: $csvPath → $PlanPath"
    }
    else {
        $planCols = @($Config.OutputColumns)
        Write-Log "  入荷予定ファイルが無いため新規作成: $PlanPath"
    }

    # 空のファイルなら新しいファイルの列で作る
    if ($planCols.Count -eq 0) { $planCols = @($Config.OutputColumns) }

    # 別のオーダーの行が入っていないか確かめる
    # オーダー番号のフォルダ名に使えない文字は _ に置き換えるので、"A/1" と "A_1" は同じフォルダになる。
    # そのまま進むと、2つのオーダーの行が1つの入荷予定ファイルに混ざり、一方が来なかった回に「完納」になってしまう
    $other = Get-OtherPlanOrder $planCols $planRows $Order ([IO.Path]::GetFileName([IO.Path]::GetDirectoryName($PlanPath)))
    if ($null -ne $other) {
        throw "入荷予定ファイルに別のオーダー番号「$other」の行があります（今回のオーダー番号は「$Order」）。フォルダ名にすると同じ名前になるオーダー番号がないか確認してください: $PlanPath"
    }

    # 最終更新日の列が無ければ最後の列に追加する
    $lastCol = $Config.LastUpdatedColumn
    $lastUpdatedInserted = $false
    if ($planCols -notcontains $lastCol) {
        $lastUpdatedInserted = $true
        $planCols += $lastCol
        foreach ($r in $planRows) { $r | Add-Member -NotePropertyName $lastCol -NotePropertyValue '' -Force }
    }

    # 状態の列が無ければ先頭の列に追加する
    $statusCol = $Config.StatusColumn
    $statusInserted = $false
    if ($planCols -notcontains $statusCol) {
        $statusInserted = $true
        $planCols = @($statusCol) + $planCols
        foreach ($r in $planRows) { $r | Add-Member -NotePropertyName $statusCol -NotePropertyValue '' -Force }
    }

    $missing = @($Config.OutputColumns | Where-Object { $planCols -notcontains $_ })
    if ($missing.Count -gt 0) {
        Write-Log ('  [警告] 入荷予定ファイルに無い列は取り込みません: ' + ($missing -join ', '))
    }

    # 取り込む列（入荷予定ファイルにあって、新しいファイルにもある列。最終更新日・状態は除く）
    $copyCols = @($planCols | Where-Object { $_ -ne $lastCol -and $_ -ne $statusCol -and $Config.OutputColumns -contains $_ })

    # キー列。KeyColumns が空なら、入荷予定ファイルと新しいファイルの両方にある列すべて
    $keyCols = @(if (@($Config.KeyColumns).Count -gt 0) { $Config.KeyColumns } else { $copyCols })
    if ($keyCols.Count -eq 0) { throw "入荷予定ファイルと新しいファイルに共通の列がありません: $PlanPath" }
    foreach ($k in $keyCols) {
        if ($planCols -notcontains $k) { throw "入荷予定ファイルにキー列「$k」がありません: $PlanPath" }
    }

    # キーが空の行（例: 品番が空）は、どれも同じキーになって1行にまとめられてしまうので、照合に使わない
    #   KeyColumns を指定したとき : キー列のどれか1つでも空なら「キーが空」
    #   KeyColumns が空のとき     : 共通の列がすべて空なら「キーが空」
    $keyColumnsGiven = @($Config.KeyColumns).Count -gt 0
    $isKeyEmpty = {
        param($Row)
        $empties = @($keyCols | Where-Object { [string]::IsNullOrWhiteSpace([string]$Row.$_) }).Count
        if ($keyColumnsGiven) { $empties -gt 0 } else { $empties -eq $keyCols.Count }
    }

    # 既存行のキー → 行番号の一覧（同じキーの行が複数あれば全部。ハッシュテーブルは大文字・小文字を区別しない）
    $index = @{}
    $emptyKeyRows = 0
    for ($i = 0; $i -lt $planRows.Count; $i++) {
        if (& $isKeyEmpty $planRows[$i]) { $emptyKeyRows++; continue }
        $k = Get-RowKey $planRows[$i] $keyCols
        if (-not $index.ContainsKey($k)) { $index[$k] = New-Object System.Collections.Generic.List[int] }
        $index[$k].Add($i)
    }
    $dupKeys = @($index.Values | Where-Object { $_.Count -gt 1 }).Count
    if ($dupKeys -gt 0) {
        Write-Log "  [警告] 入荷予定ファイルに同じキーの行があります（$dupKeys 件）。同じキーの行はすべて上書きします: $PlanPath"
    }
    if ($emptyKeyRows -gt 0) {
        Write-Log "  [警告] 入荷予定ファイルにキー列（$($keyCols -join '・')）が空の行があります（$emptyKeyRows 行）。これらの行は上書きしません: $PlanPath"
    }

    $now = Get-Date -Format $Config.LastUpdatedFormat
    $added = 0; $updated = 0; $skippedEmptyKey = 0
    # 今回の分割した表で先に出てきた行（キー → 行の内容）。同じキーで内容が違う行を見つけて警告するため
    $seen = @{}
    $conflicts = 0; $firstConflict = $null
    foreach ($n in $NewRows) {
        if (& $isKeyEmpty $n) { $skippedEmptyKey++; continue }
        $key = Get-RowKey $n $keyCols

        # 同じキーの行が受信ファイルに複数あると、後の行で上書きされて先の行は残らない（分納の行など）。
        # 内容が違うときは気づけるよう、警告を出す（全く同じ行が重なっているだけなら何もしない）
        $content = ($copyCols | ForEach-Object { [string]$n.$_ }) -join [char]0x1F
        if ($seen.ContainsKey($key)) {
            if ($seen[$key] -cne $content) {
                $conflicts++
                if ($null -eq $firstConflict) {
                    $firstConflict = ($keyCols | ForEach-Object { '{0}={1}' -f $_, ([string]$n.$_).Trim() }) -join '・'
                }
            }
        }
        else { $seen[$key] = $content }

        if ($index.ContainsKey($key)) {
            # 内容が同じでも上書きし、最終更新日を更新する（新しいファイルに無い列は元の値を残す）
            foreach ($t in $index[$key]) {
                $old = $planRows[$t]
                foreach ($c in $copyCols) { $old.$c = $n.$c }
                $old.$lastCol = $now
            }
            # 同じ実行の中で先に追加した行は「追加」のまま（黄色を消さない）
            if (-not $Run.Added.Contains($key)) { [void]$Run.Updated.Add($key) }
            $updated++
        }
        else {
            # 追加（入荷予定ファイルの列順に合わせる）
            $obj = [ordered]@{}
            foreach ($c in $planCols) {
                $obj[$c] = if ($copyCols -contains $c) { $n.$c } else { '' }
            }
            $obj[$lastCol] = $now
            $pos = $planRows.Add([pscustomobject]$obj)
            $index[$key] = New-Object System.Collections.Generic.List[int]
            $index[$key].Add($pos)
            [void]$Run.Added.Add($key)
            $added++
        }
    }
    if ($skippedEmptyKey -gt 0) {
        Write-Log "  [警告] キー列（$($keyCols -join '・')）が空の行は取り込みません: $skippedEmptyKey 行"
    }
    if ($conflicts -gt 0) {
        Write-Log (("  [警告] 受信ファイルに、キー列が同じで内容が違う行があります（{0} 行。例: {1}）。" -f $conflicts, $firstConflict) +
            '後の行の内容で上書きしたので、先の行は入荷予定ファイルに残りません。分納などで同じキーの行がある場合は、KeyColumns に列を追加してください。')
    }

    # 状態の列（この実行の中で先に取り込んだ別のExcelの分も含めて判定する）
    #   追加した行       → 「新規」
    #   上書きした行     → 空（「新規」も消す）
    #   更新しなかった行 → 「完納」
    for ($i = 0; $i -lt $planRows.Count; $i++) {
        $k = if (& $isKeyEmpty $planRows[$i]) { '' } else { Get-RowKey $planRows[$i] $keyCols }
        if ($k -ne '' -and $Run.Added.Contains($k))       { $planRows[$i].$statusCol = $Config.NewText }
        elseif ($k -ne '' -and $Run.Updated.Contains($k)) { $planRows[$i].$statusCol = '' }
        else                                              { $planRows[$i].$statusCol = $Config.CompletedText }
    }

    # 最終更新日の列を今回追加したときは、その位置（状態の列を追加した後の並びで数える）
    $luIdx = if ($lastUpdatedInserted) { [Array]::IndexOf([string[]]$planCols, [string]$lastCol) } else { -1 }
    Save-PlanXlsx $PlanPath $planCols $planRows $statusCol $blankRows $statusInserted $luIdx
    return @($added, $updated)
}

# ---------------------------------------------------------------------
# 1ファイル分の処理
# ---------------------------------------------------------------------
function Invoke-OneExcel([string]$ExcelPath) {
    Write-Log "--- $(Split-Path $ExcelPath -Leaf) ---"

    # ① Excel → CSV
    $tmpCsv = Join-Path $env:TEMP ('arrival_' + [guid]::NewGuid().ToString('N') + '.csv')
    try {
        Convert-ExcelToCsv $ExcelPath $tmpCsv
        $rows = @(Import-Csv -LiteralPath $tmpCsv -Encoding $script:TempCsvEncoding -Delimiter $script:CsvDelimiter)
    }
    finally {
        if (Test-Path -LiteralPath $tmpCsv) { Remove-Item -LiteralPath $tmpCsv -Force }
    }

    if ($rows.Count -eq 0) { Write-Log '  データ行がありません。'; return }

    $srcCols = @($rows[0].PSObject.Properties.Name)
    foreach ($c in $Config.OutputColumns) {
        if ($srcCols -notcontains $c) { throw "Excel に列「$c」が見つかりません。" }
    }
    if ($srcCols -notcontains $Config.OrderNoColumn) {
        throw "オーダー番号列「$($Config.OrderNoColumn)」が Excel に見つかりません。"
    }
    $nameCol = $Config.OrderNameColumn
    if ($nameCol -and $srcCols -notcontains $nameCol) {
        throw "オーダー名列「$nameCol」が Excel に見つかりません。"
    }

    # ③ 必要な行だけ抜き出す（元の全列で判定）
    foreach ($f in @($Config.RowFilters)) {
        if ($srcCols -notcontains $f.Column) { throw "抽出条件の列「$($f.Column)」が Excel に見つかりません。" }
    }
    $before = $rows.Count
    foreach ($f in @($Config.RowFilters)) {
        $rows = @($rows | Where-Object { Test-RowFilter $_ $f })
    }
    Write-Log "  行の抽出: $before 行 → $($rows.Count) 行"
    $rows = @($rows | Where-Object { -not [string]::IsNullOrWhiteSpace($_.($Config.OrderNoColumn)) })
    if ($rows.Count -eq 0) { return }

    # ④ オーダー番号でファイルを分ける（オーダー名は残さない列でも使えるよう、元の全列で分ける）
    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $groups = $rows | Group-Object -Property { ([string]$_.($Config.OrderNoColumn)).Trim() }

    foreach ($g in $groups) {
        $order = $g.Name
        $name  = ''
        if ($nameCol) {
            $name = @($g.Group | ForEach-Object { ([string]$_.$nameCol).Trim() } | Where-Object { $_ -ne '' }) |
                    Select-Object -First 1
            if ($null -eq $name) { $name = '' }
        }

        # ⑤ オーダー別フォルダ（オーダー番号：オーダー名）に移動する
        $folder = Get-OrderFolder $order $name
        if (-not $folder) { continue }
        $fullFolder = [IO.Path]::GetFullPath($folder).TrimEnd('\', '/')
        if ($script:ProcessedFolders.Add($fullFolder)) { $script:Changes.Folders.Add($fullFolder) }

        # ② 必要な列だけに加工する
        $part = @($g.Group | Select-Object -Property $Config.OutputColumns)

        $splitName = Get-SafeFileName ("{0}_{1}.csv" -f (Get-SafeName $order), $timestamp)
        $splitPath = Get-UniquePath (Join-Path $folder $splitName)
        Save-Csv $part $Config.OutputColumns $splitPath
        try {
            # ⑥ マージ
            $planPath = Join-Path $folder $Config.PlanFileName

            # エラーのときに元に戻せるよう、この受信ファイルで初めて触る入荷予定ファイルは変更前を覚えておく
            if (-not $script:Changes.Plans.ContainsKey($planPath)) {
                $script:Changes.Plans[$planPath] = if ([IO.File]::Exists($planPath)) { ,(Read-AllBytesShared $planPath) } else { $null }
                $before = if ($script:RunStates.ContainsKey($planPath)) { $script:RunStates[$planPath] } else { $null }
                $script:Changes.Snaps[$planPath] = Copy-RunState $before
            }

            if (-not $script:RunStates.ContainsKey($planPath)) {
                $script:RunStates[$planPath] = @{
                    Added   = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
                    Updated = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
                }
            }
            $result = Merge-Plan $planPath $order $part $script:RunStates[$planPath]
            Write-Log ("  オーダー {0}: 追加 {1} 行 / 上書き {2} 行" -f $order, $result[0], $result[1])

            # ⑦ マージに使った新しいファイルをオールドフォルダに移動する
            #    （同じ名前のファイルがあれば _2, _3 … を付けて、上書きしない）
            if ([IO.Path]::IsPathRooted($Config.OldFolder)) {
                $oldFolder = Join-Path $Config.OldFolder ([IO.Path]::GetFileName($folder))
            } else {
                $oldFolder = Join-Path $folder $Config.OldFolder
            }
            [void][IO.Directory]::CreateDirectory($oldFolder)
            $movedTo = Get-UniquePath (Join-Path $oldFolder ([IO.Path]::GetFileName($splitPath)))
            [IO.File]::Move($splitPath, $movedTo)
            $script:Changes.Moved.Add($movedTo)
        }
        catch {
            # 途中で失敗したら、オーダーフォルダに分割ファイルを残さない
            try { if ([IO.File]::Exists($splitPath)) { [IO.File]::Delete($splitPath) } } catch { }
            throw
        }
    }
}

# ---------------------------------------------------------------------
# オーダー別フォルダを探す。無ければ作る。
#  ・「オーダー番号：オーダー名」のフォルダがあればそれを使う
#  ・オーダー名が違うフォルダや、以前の形式（「番号」だけ、「番号__名前」、「[番号]名前」）のフォルダがあれば、名前を付け直して使う
# ---------------------------------------------------------------------
# 形式（OrderFolderNameFormat）にオーダー番号・オーダー名を入れたフォルダ名
# 前後の空白を除き、フォルダ名に使えない文字・名前を直す
function Get-OrderFolderName([string]$Order, [string]$Name) {
    return Get-SafeFileName ($Config.OrderFolderNameFormat.Replace('{order}', $Order).Replace('{name}', $Name).Trim())
}

# フォルダ名のうち、オーダー番号で決まる先頭部分（既定の形式なら「A1_2：」）。形式に {name} が無ければフォルダ名全体
# 区切りの「：」まで含めて比べるので、「A1：」と「A1_2：」を取り違えることはない
# 区切りが「-」のように番号にも出てくる文字だと、「A1-」は「A1-2-東京」の先頭にも一致する。
# そのようなフォルダは、中の入荷予定ファイルのオーダー番号で見分ける（Find-OrderFolder）
# 予約名のために前に _ が付いたフォルダ名（"_CON.1：東京"）は、_ を外してから比べる（Remove-ReservedMark）
# 設定は実行中に変わらないので、オーダー番号ごとに1回だけ計算して覚えておく
$script:OrderPrefixCache = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::Ordinal)
function Get-OrderPrefix([string]$Order) {
    $cached = $null
    if ($script:OrderPrefixCache.TryGetValue($Order, [ref]$cached)) { return $cached }
    $fmt = $Config.OrderFolderNameFormat
    $nameAt = $fmt.IndexOf('{name}')
    $desiredName = Get-OrderFolderName $Order ''
    $orderPrefix = if ($nameAt -ge 0) { Get-SafeName ($fmt.Substring(0, $nameAt).Replace('{order}', $Order)) } else { $desiredName }
    if ($orderPrefix.Length -eq 0) { $orderPrefix = $desiredName }   # 形式が {name} で始まるとき、全フォルダに一致しないように
    $script:OrderPrefixCache[$Order] = $orderPrefix
    return $orderPrefix
}

function Get-OrderFolder([string]$Order, [string]$Name) {
    $desiredName = Get-OrderFolderName $Order $Name

    # 別のオーダー番号が同じフォルダにならないか確かめる
    # （フォルダ名に使えない文字は _ に置き換えるので、"A/1" と "A_1" は同じフォルダになる。
    #   そのまま進むと、先のオーダーのフォルダの名前を付け直して、2つのオーダーの行を1つの入荷予定ファイルに混ぜてしまう）
    # 前回までの実行で作ったフォルダとの重なりは、フォルダを探すとき（Find-OrderFolder）とマージのとき（Merge-Plan）に、
    # 入荷予定ファイルのオーダー番号で確かめる
    # 既にこの実行で使ったオーダーは、使い始めたときに確かめているので、もう一度は確かめない（オーダーが多いと時間がかかるため）
    if (-not $script:OrderFolders.ContainsKey($Order)) {
        $prefix = Get-OrderPrefix $Order
        foreach ($other in @($script:OrderFolders.Keys)) {
            if ((Get-OrderPrefix $other) -eq $prefix) {
                throw "オーダー番号「$other」と「$Order」は、フォルダ名にすると同じ「$prefix」になるため、別のフォルダに分けられません。オーダー番号を確認してください。"
            }
        }
    }

    # 同じ実行の中で既に使ったフォルダがあれば、そのまま使う
    # （受信ファイルごとにオーダー名が違っても、実行の途中でフォルダ名を変えない。変えると先に取り込んだ行が「完納」になる）
    if ($script:OrderFolders.ContainsKey($Order) -and [IO.Directory]::Exists($script:OrderFolders[$Order])) {
        $used = $script:OrderFolders[$Order]
        if ([IO.Path]::GetFileName($used) -ne $desiredName) {
            Write-Log "  [警告] オーダー $Order のオーダー名が、先に取り込んだ受信ファイルと違います。この実行の間は $([IO.Path]::GetFileName($used)) のまま使います（$desiredName）"
        }
        return $used
    }

    $folder = Find-OrderFolder $Order $desiredName
    if ($folder) { $script:OrderFolders[$Order] = $folder }
    return $folder
}

# 完納の印（CompletedFolderPrefix）を外したフォルダ名
function Remove-CompletedMark([string]$FolderName) {
    $p = $Config.CompletedFolderPrefix
    if ($FolderName.StartsWith($p, [StringComparison]::OrdinalIgnoreCase)) { return $FolderName.Substring($p.Length) }
    return $FolderName
}

# 完納の印と、予約名のために付けた _ を外したフォルダ名（オーダー番号と比べる部分）
function Get-BareFolderName([string]$FolderName) { return Remove-ReservedMark (Remove-CompletedMark $FolderName) }

# フォルダ名が、そのオーダー番号のフォルダの名前に見えるか（完納の印が付いていてもよい）
#   ・今の形式    : 「番号：…」（オーダー番号で決まる先頭部分 Get-OrderPrefix で始まる）
#   ・以前の形式  : 「番号」だけ、「番号__…」、「[番号]…」
# 名前だけで比べるので、区切りが番号にも出てくる形式（「A1-」と「A1-2-東京」）や、フォルダ名にすると同じになる番号
# （"A/1" と "A_1"）は見分けられない。それは入荷予定ファイルの中のオーダー番号で見分ける（Get-OtherPlanOrder）
function Test-OrderFolderName([string]$FolderName, [string]$Order) {
    $n = Get-BareFolderName $FolderName
    $orderPart = Get-SafeName $Order   # 以前の形式のフォルダ名に入っているオーダー番号
    return $n.StartsWith((Get-OrderPrefix $Order), [StringComparison]::OrdinalIgnoreCase) -or
        $n.Equals($orderPart, [StringComparison]::OrdinalIgnoreCase) -or
        $n.StartsWith($orderPart + '__', [StringComparison]::OrdinalIgnoreCase) -or
        $n.StartsWith('[' + $orderPart + ']', [StringComparison]::OrdinalIgnoreCase)
}

# フォルダの入荷予定ファイルにある、別のオーダー番号（無ければ $null）
# 読めないとき（開いている・壊れているなど）は、ここでは判断しない（マージのときにもう一度確かめて、エラーにする）
function Get-FolderOtherOrder([string]$Folder, [string]$Order) {
    $planPath = Join-Path $Folder $Config.PlanFileName
    if (-not (Test-Path -LiteralPath $planPath)) { return $null }
    try {
        $plan = Read-PlanXlsx $planPath
        return Get-OtherPlanOrder $plan.Cols $plan.Rows $Order ([IO.Path]::GetFileName($Folder))
    }
    catch { return $null }
}

function Find-OrderFolder([string]$Order, [string]$DesiredName) {
    $desiredName = $DesiredName
    $desired = Join-Path $Config.OrderRootFolder $desiredName
    if ([IO.Directory]::Exists($desired)) { return $desired }

    # フォルダ名のうち、オーダー番号で決まる先頭部分（既定の形式なら「A1_2：」）
    $orderPrefix = Get-OrderPrefix $Order

    # 同じオーダー番号の既存フォルダ（完納になったフォルダも含む）
    # 完納になったオーダーがまた来たら、完納の印を外して使う
    # 並び順: 完納でないフォルダ → 今の形式のフォルダ を優先
    $existing = @()
    if ([IO.Directory]::Exists($Config.OrderRootFolder)) {
        $existing = @([IO.Directory]::GetDirectories($Config.OrderRootFolder) |
            Where-Object { Test-OrderFolderName ([IO.Path]::GetFileName($_)) $Order } |
            Sort-Object @{ Expression = { $f = [IO.Path]::GetFileName($_); if ($f -eq (Remove-CompletedMark $f)) { 0 } else { 1 } } },
                        @{ Expression = { if ((Get-BareFolderName ([IO.Path]::GetFileName($_))).StartsWith($orderPrefix, [StringComparison]::OrdinalIgnoreCase)) { 0 } else { 1 } } })
    }

    # 別のオーダーの入荷予定ファイルが入っているフォルダは使わない（名前も変えない）
    # （"A/1" と "A_1" のようにフォルダ名にすると同じになるオーダー番号や、区切りが「-」の形式での「A1-2-…」と「A1」など。
    #   名前を付け直してしまうと、別のオーダーのフォルダから完納の印が外れたり、名前が変わったりする）
    $existing = @($existing | Where-Object {
            $other = Get-FolderOtherOrder $_ $Order
            if ($null -ne $other) {
                Write-Log "  [警告] フォルダ $([IO.Path]::GetFileName($_)) には別のオーダー番号「$other」の入荷予定ファイルがあるため、オーダー $Order のフォルダとして使いません。"
            }
            $null -eq $other
        })

    if ($existing.Count -gt 1) {
        Write-Log ("  [警告] オーダー {0} のフォルダが複数あります。{1} を使います: {2}" -f $Order,
            [IO.Path]::GetFileName($existing[0]), (($existing | ForEach-Object { [IO.Path]::GetFileName($_) }) -join ', '))
    }

    if ($existing.Count -gt 0) {
        $found = $existing[0]
        try {
            [IO.Directory]::Move($found, $desired)
            Write-Log "  フォルダ名を変更: $([IO.Path]::GetFileName($found)) → $desiredName"
            return $desired
        }
        catch {
            # 中のファイルを開いているなどで変更できないときは、元のフォルダをそのまま使う
            Write-Log "  [警告] フォルダ名を変更できないため元の名前のまま使います: $([IO.Path]::GetFileName($found)) ($($_.Exception.Message))"
            return $found
        }
    }

    if (-not $Config.CreateOrderFolderIfMissing) {
        Write-Log "  [警告] フォルダが無いためスキップ: $desired"
        return $null
    }
    [void][IO.Directory]::CreateDirectory($desired)
    $script:Changes.CreatedFolders.Add($desired)
    Write-Log "  フォルダ作成: $desired"
    return $desired
}

# ---------------------------------------------------------------------
# ⑧ 分割ファイルが作られなかったオーダーは、フォルダ名の前に「完納」を付ける
#    （フォルダの中のファイルは操作しない）
# ---------------------------------------------------------------------
# 戻り値: フォルダ名を変更できなかった件数
function Complete-MissingOrders {
    if (-not [IO.Directory]::Exists($Config.OrderRootFolder)) { return 0 }

    # オーダーフォルダの形式（既定なら「番号：名前」）に合うフォルダだけを対象にする
    # 作業用など、オーダー以外のフォルダには完納の印を付けない
    $pattern = Get-FolderNamePattern $Config.OrderFolderNameFormat

    $prefix = $Config.CompletedFolderPrefix
    $count = 0; $failed = 0
    foreach ($folder in @([IO.Directory]::GetDirectories($Config.OrderRootFolder) | Sort-Object)) {
        if ($script:ProcessedFolders.Contains([IO.Path]::GetFullPath($folder).TrimEnd('\', '/'))) { continue }

        $name = [IO.Path]::GetFileName($folder)
        if ($name.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { continue }   # 完納済み
        if (-not $pattern.IsMatch($name)) { continue }                                     # オーダーフォルダではない

        $dest = Join-Path $Config.OrderRootFolder ($prefix + $name)
        if ([IO.Directory]::Exists($dest)) {
            $failed++
            Write-Log "[エラー] 同じ名前のフォルダがあるため完納にできません: $([IO.Path]::GetFileName($dest))"
            continue
        }
        try {
            [IO.Directory]::Move($folder, $dest)
            $count++
            Write-Log "完納: $name → $([IO.Path]::GetFileName($dest))"
        }
        catch {
            # 中のファイルを開いているなどでフォルダ名を変えられないとき
            $failed++
            Write-Log "[エラー] フォルダ名を変更できないため完納にできません: $name ($($_.Exception.Message))"
        }
    }
    $msg = "分割ファイルが無かったオーダーの完納処理: $count 件"
    if ($failed -gt 0) { $msg += "（失敗 $failed 件）" }
    Write-Log $msg
    return $failed
}

# =====================================================================
# メイン
# =====================================================================
# ---------------------------------------------------------------------
# 設定の誤りを起動時にまとめて確認する
# 誤ったまま動かすと、フォルダの取り違えや「新規」の消失など、後から気づきにくい問題になるため止める
# ---------------------------------------------------------------------
$configErrors = New-Object System.Collections.Generic.List[string]
function Assert-Config([bool]$Ok, [string]$Message) { if (-not $Ok) { $configErrors.Add($Message) } }

# 知らない項目名（打ち間違い）は止める。黙って無視すると既定値（空）のまま動いてしまう
$knownKeys = @('InputFolder', 'ProcessedFolder', 'SheetName', 'HeaderRow', 'OutputColumns', 'OrderNoColumn',
    'OrderNameColumn', 'RowFilters', 'OrderRootFolder', 'CreateOrderFolderIfMissing', 'OrderFolderNameFormat',
    'CompleteMissingOrders', 'CompletedFolderPrefix', 'OldFolder', 'PlanFileName', 'PlanSheetName',
    'LastUpdatedColumn', 'LastUpdatedFormat', 'StatusColumn', 'NewText', 'CompletedText', 'UntouchedRowColor',
    'AddedRowColor', 'KeyColumns', 'BackupGenerations', 'BackupFolder', 'LogRetentionDays', 'LogMaxSizeKB')
foreach ($k in $Config.Keys) {
    Assert-Config ($knownKeys -contains $k) "知らない項目「$k」があります。項目名の打ち間違いではありませんか。"
}
foreach ($k in $knownKeys) {
    Assert-Config ($Config.ContainsKey($k)) "項目「$k」がありません。"
}
$operators = @('Equals', 'NotEquals', 'Contains', 'NotContains', 'In', 'NotIn', 'Empty', 'NotEmpty', 'Regex')
foreach ($rf in @($Config.RowFilters)) {
    foreach ($k in $rf.Keys) {
        Assert-Config (@('Column', 'Operator', 'Value', 'Values') -contains $k) "RowFilters に知らない項目「$k」があります。"
    }
    Assert-Config ($operators -contains $rf.Operator) "RowFilters の Operator「$($rf.Operator)」は使えません。使えるのは $($operators -join ' / ') です。"
}

Assert-Config (-not [string]::IsNullOrWhiteSpace($Config.InputFolder)) 'InputFolder が空です。'
Assert-Config (-not [string]::IsNullOrWhiteSpace($Config.ProcessedFolder)) 'ProcessedFolder が空です。受信ファイルを処理済フォルダへ移動しないと、次の実行で同じファイルを取り込み直して「新規」が消えるため、必ず指定してください。'
if ($Config.InputFolder -and $Config.ProcessedFolder) {
    Assert-Config ($Config.InputFolder.TrimEnd('\', '/') -ne $Config.ProcessedFolder.TrimEnd('\', '/')) 'ProcessedFolder が InputFolder と同じです。別のフォルダを指定してください。'
}
Assert-Config (-not [string]::IsNullOrWhiteSpace($Config.OrderRootFolder)) 'OrderRootFolder が空です。'
Assert-Config ($Config.HeaderRow -ge 1) 'HeaderRow は 1 以上にしてください。'

Assert-Config (@($Config.OutputColumns).Count -gt 0) 'OutputColumns が空です。'
Assert-Config (-not [string]::IsNullOrWhiteSpace($Config.OrderNoColumn)) 'OrderNoColumn が空です。'
# オーダー番号の列が入荷予定ファイルに無いと、フォルダ名にすると同じになる別のオーダー（'A/1' と 'A_1' など）の行が
# 混ざっても見分けられず、一方の行を上書きしたり「完納」にしたりしてしまう
Assert-Config ([string]::IsNullOrWhiteSpace($Config.OrderNoColumn) -or $Config.OutputColumns -contains $Config.OrderNoColumn) ("OrderNoColumn の列「$($Config.OrderNoColumn)」が OutputColumns にありません。入荷予定ファイルで別のオーダーの行と見分けるために必要です。")
# キー列が新しいファイルに無いと、全行が同じキーになって1行にまとまってしまう
$notInOutput = @($Config.KeyColumns | Where-Object { $Config.OutputColumns -notcontains $_ })
Assert-Config ($notInOutput.Count -eq 0) ('KeyColumns の列が OutputColumns にありません: ' + ($notInOutput -join ', '))

# フォルダ名の形式。{order} が無い、または {name} より後ろにあると、オーダーフォルダの照合ができない
$fmtCheck = [string]$Config.OrderFolderNameFormat
$orderAt = $fmtCheck.IndexOf('{order}'); $nameAt = $fmtCheck.IndexOf('{name}')
Assert-Config ($orderAt -ge 0) 'OrderFolderNameFormat に {order} がありません。'
Assert-Config ($orderAt -lt 0 -or $nameAt -lt 0 -or $orderAt -lt $nameAt) 'OrderFolderNameFormat の {order} は {name} より前に置いてください。'
Assert-Config (-not $Config.CompleteMissingOrders -or -not [string]::IsNullOrWhiteSpace($Config.CompletedFolderPrefix)) 'CompleteMissingOrders が $true のときは CompletedFolderPrefix を空にできません。'
Assert-Config ([string]::IsNullOrEmpty($Config.CompletedFolderPrefix) -or -not $fmtCheck.StartsWith($Config.CompletedFolderPrefix, [StringComparison]::OrdinalIgnoreCase)) 'OrderFolderNameFormat が CompletedFolderPrefix で始まっています。すべてのフォルダが完納扱いになります。'

# 状態の列・最終更新日の列
Assert-Config (-not [string]::IsNullOrWhiteSpace($Config.StatusColumn)) 'StatusColumn が空です。'
Assert-Config (-not [string]::IsNullOrWhiteSpace($Config.LastUpdatedColumn)) 'LastUpdatedColumn が空です。'
Assert-Config ($Config.StatusColumn -ne $Config.LastUpdatedColumn) 'StatusColumn と LastUpdatedColumn が同じです。'
Assert-Config ($Config.OutputColumns -notcontains $Config.StatusColumn) 'StatusColumn が OutputColumns に含まれています。'
Assert-Config ($Config.OutputColumns -notcontains $Config.LastUpdatedColumn) 'LastUpdatedColumn が OutputColumns に含まれています。'
Assert-Config (-not [string]::IsNullOrWhiteSpace($Config.NewText)) 'NewText が空です。'
Assert-Config (-not [string]::IsNullOrWhiteSpace($Config.CompletedText)) 'CompletedText が空です。'
Assert-Config ($Config.NewText -ne $Config.CompletedText) 'NewText と CompletedText が同じです。'
try { [void](Get-Date -Format $Config.LastUpdatedFormat) }
catch { $configErrors.Add("LastUpdatedFormat「$($Config.LastUpdatedFormat)」が日時の書式として正しくありません。") }

# 色
foreach ($ck in @('AddedRowColor', 'UntouchedRowColor')) {
    $cv = [string]$Config[$ck]
    Assert-Config ([string]::IsNullOrWhiteSpace($cv) -or $cv.Trim() -match '^#[0-9A-Fa-f]{6}$') "$ck「$cv」は '#RRGGBB' の形式で書いてください。"
}

Assert-Config ($Config.BackupGenerations -le 0 -or -not [string]::IsNullOrWhiteSpace($Config.BackupFolder)) 'BackupGenerations が 1 以上のときは BackupFolder を空にできません。'
Assert-Config (-not [string]::IsNullOrWhiteSpace($Config.PlanFileName)) 'PlanFileName が空です。'

if ($configErrors.Count -gt 0) {
    Write-Log '[致命的エラー] 設定（$Config）の誤り:'
    foreach ($e in $configErrors) { Write-Log "  ・$e" }
    exit 2
}

# ---------------------------------------------------------------------
# 同時に2つ動くと、同じ入荷予定ファイルを同時に書き換えて壊すおそれがあるので、ロックを取る
# （ロックファイルは開いている間だけ有効。プロセスが落ちても OS が解放する）
# ---------------------------------------------------------------------
# ロックファイルは、ログを %LOCALAPPDATA% に書いているときも、必ずスクリプトと同じ場所の logs に置く
# （ユーザーごとのフォルダに置くと、別のユーザーやタスクスケジューラーの実行と、互いにロックが見えなくなる）
# 書き込めないフォルダ（Program Files など）では、既にあるロックファイルを読み取り用に開いてロックする
# （FileShare.None なので、読み取り用でもほかのプロセスは開けない）。ロックファイルも無ければ、処理を始めない
$lockDir = Join-Path $PSScriptRoot 'logs'
$lockPath = Join-Path $lockDir 'ArrivalPlanMerger.lock'
try { [void][IO.Directory]::CreateDirectory($lockDir) } catch { }   # 作れなくても、既にあれば下で開ける
try {
    try {
        $script:RunLock = [IO.File]::Open($lockPath, [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    }
    catch [UnauthorizedAccessException] {
        $script:RunLock = [IO.File]::Open($lockPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::None)
    }
}
catch [UnauthorizedAccessException], [IO.FileNotFoundException], [IO.DirectoryNotFoundException], [IO.PathTooLongException] {
    $e = $_.Exception
    while ($null -ne $e.InnerException) { $e = $e.InnerException }
    Write-Log ("[致命的エラー] 二重起動を防ぐロックファイル $lockPath を作れません。スクリプトと同じフォルダの logs フォルダに書き込めるようにするか、" +
        "書き込める権限で一度実行してロックファイルを作ってください。($($e.Message))")
    exit 2
}
catch {
    Write-Log '[エラー] 別の ArrivalPlanMerger が実行中のため、何もせずに終了します。'
    exit 3
}

# ---------------------------------------------------------------------
# 受信ファイルの一覧（フォルダ名・ファイル名に [ ] があってもよいよう -LiteralPath を使う）
# ---------------------------------------------------------------------
# 受信ファイルはファイル名の順に読み込む
# 数字は数値として比べる（入荷2.xlsx → 入荷10.xlsx の順。エクスプローラーの「名前」順に近い並び）
# 半角数字の並びを20桁にそろえたキーを、大文字・小文字を区別しない文字コード順で並べる（C#版と同じ並び）
function Get-NaturalSortKey([string]$Name) { [regex]::Replace($Name, '[0-9]+', { param($m) $m.Value.PadLeft(20, '0') }) }
# 想定外のエラー（受信フォルダが無い、Excel を起動できない など）も、ログに残して終了コード 2 で終わる
# （捕まえないと、画面にだけ赤い文字で出てログに残らず、終了コードも 1 になって「一部失敗」と区別できない）
$fatal = $false
$files = @()
$errors = 0
$completeErrors = 0
try {
    $fileList = New-Object 'System.Collections.Generic.List[object]'
    foreach ($fi in @(Get-ChildItem -LiteralPath $Config.InputFolder -Filter '*.xlsx' -File |
                      Where-Object { -not $_.Name.StartsWith('~$') })) {   # Excel のロックファイルを除外
        $fileList.Add($fi)
    }
    $fileList.Sort([Comparison[object]] {
        param($a, $b)
        [StringComparer]::OrdinalIgnoreCase.Compare((Get-NaturalSortKey $a.Name), (Get-NaturalSortKey $b.Name))
    })
    $files = @($fileList)

    if ($files.Count -eq 0) {
        Write-Log '処理対象の Excel がありません。'
    }
    else {
        Write-Log ('読み込む順番: ' + (($files | ForEach-Object { $_.Name }) -join ' → '))

        # 今回分割ファイルを作ったオーダー別フォルダ
        $script:ProcessedFolders = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
        # 入荷予定ファイルごとの、今回の実行で追加・上書きした行
        $script:RunStates = @{}
        # オーダー番号 → 今回の実行で使ったオーダー別フォルダ（実行の途中でフォルダ名を変えないため）
        $script:OrderFolders = @{}
        Start-Excel
        foreach ($f in $files) {
            # この受信ファイルで行った変更（途中でエラーになったら元に戻す）
            $script:Changes = @{
                Plans   = @{}   # 入荷予定ファイル → 変更前の中身（無かったときは $null）
                Snaps   = @{}   # 入荷予定ファイル → 処理前の実行中の状態（無かったときは $null）
                Folders = New-Object System.Collections.Generic.List[string]   # 今回分割ファイルを作ったフォルダに加えたもの
                Moved   = New-Object System.Collections.Generic.List[string]   # old フォルダへ移動した分割CSV
                Backups = New-Object System.Collections.Generic.List[string]   # 作ったバックアップ（元に戻すときは消す）
                CreatedFolders = New-Object System.Collections.Generic.List[string]   # 新しく作ったオーダー別フォルダ
            }
            try {
                Invoke-OneExcel $f.FullName

                # 処理済フォルダへ移動する（ファイル名に [ ] があってもよいよう -LiteralPath / .NET を使う）
                [void][IO.Directory]::CreateDirectory($Config.ProcessedFolder)
                $dest = Join-Path $Config.ProcessedFolder ('{0}_{1}{2}' -f $f.BaseName, (Get-Date -Format 'yyyyMMdd_HHmmss'), $f.Extension)
                Move-Item -LiteralPath $f.FullName -Destination (Get-UniquePath $dest)

                # 成功したので、バックアップの古い世代を整理する
                Remove-OldBackups $script:Changes.Backups
            }
            catch {
                $errors++
                Write-Log "[エラー] $($f.Name): $($_.Exception.Message)"
                # このファイルは処理済フォルダへ移動しないので、次の実行で取り込み直す。
                # 途中までマージしていると、そのとき今回追加した行が「上書き」と判定されて「新規」が消えるので、元に戻す
                $ch = $script:Changes
                if ($ch.Plans.Count -gt 0 -or $ch.Folders.Count -gt 0 -or $ch.Moved.Count -gt 0 -or
                    $ch.Backups.Count -gt 0 -or $ch.CreatedFolders.Count -gt 0) {
                    if (-not (Undo-FileChanges)) {
                        Write-Log "[警告] $($f.Name) の変更を一部元に戻せませんでした。次の実行で取り込み直すと、上のオーダーで今回追加した行の「新規」が消えることがあります。"
                    }
                }
            }
        }

        # ⑧ 分割ファイルが作られなかったオーダーは、フォルダ名の前に完納の印を付ける
        #    次のときは、本当は来ているオーダーを完納にしてしまうおそれがあるので行わない
        #    ・エラーがあった
        #    ・分割ファイルが1件も作られなかった（受信ファイルが空、抽出条件に合う行が無い など）
        if ($Config.CompleteMissingOrders) {
            if ($errors -gt 0) {
                Write-Log '[警告] エラーがあったため、分割ファイルが無かったオーダーの完納処理は行いません。'
            }
            elseif ($script:ProcessedFolders.Count -eq 0) {
                Write-Log '[警告] 分割ファイルが1件も作られなかったため、完納処理は行いません。受信ファイルの中身と抽出条件を確認してください。'
            }
            else {
                $completeErrors = Complete-MissingOrders
            }
        }
    }
}
catch {
    Write-Log "[致命的エラー] $($_.Exception.Message)"
    Write-Log "  $($_.InvocationInfo.PositionMessage)"
    $fatal = $true
}
finally {
    # ロックと Excel は、どの終わり方でも必ず閉じる
    try { Stop-Excel } catch { }
    $script:RunLock.Dispose()
}

if ($fatal) { exit 2 }
if ($files.Count -eq 0) { exit 0 }
$summary = "完了: {0} 件成功 / {1} 件失敗" -f ($files.Count - $errors), $errors
if ($completeErrors -gt 0) { $summary += " / 完納処理の失敗 $completeErrors 件" }
Write-Log $summary
if ($errors -gt 0 -or $completeErrors -gt 0) { exit 1 } else { exit 0 }
