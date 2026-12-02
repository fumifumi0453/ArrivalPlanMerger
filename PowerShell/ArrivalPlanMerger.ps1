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
    # 処理が終わった Excel の移動先（'' なら移動しない）
    ProcessedFolder  = 'C:\Work\入荷\受信\処理済'
    # 読み込むシート名（'' なら先頭シート）
    SheetName        = ''
    # 見出し行の行番号（1始まり。見出しより上の行は捨てる）
    HeaderRow        = 1

    # CSV に残す列（この順番で出力）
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

    # オーダー別フォルダの親フォルダ（この下に「オーダー番号」名のフォルダ）
    OrderRootFolder  = 'C:\Work\入荷\オーダー'
    # オーダー別フォルダが無いとき作るか（$false ならスキップして警告）
    CreateOrderFolderIfMissing = $true
    # オーダー別フォルダ名。{order} = オーダー番号, {name} = オーダー名
    # 同じオーダー番号の既存フォルダ（オーダー名が違う、以前の形式「番号」「番号__名前」など）は自動でこの名前に付け直す
    OrderFolderNameFormat = '[{order}]{name}'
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
    # 先頭の列に追加する状態の列。今回のマージで更新しなかった行に CompletedText を入れ、更新した行は空にする
    StatusColumn     = '状態'
    CompletedText    = '完納'
    # 今回のマージで更新しなかった行の背景色（'#RRGGBB'。'' なら色を付けない）
    UntouchedRowColor = '#D9D9D9'
    # 今回のマージで新しく追加した行の背景色（'#RRGGBB'。'' なら色を付けない）
    AddedRowColor     = '#FFFF00'
    # 同じ行とみなす列（@() なら全列一致で判定）
    KeyColumns       = @('オーダー番号', '品番')

    # マージ前に入荷予定ファイルの .bak を作るか
    BackupPlanFile   = $true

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

$LogFolder = Join-Path $PSScriptRoot 'logs'
New-Item -ItemType Directory -Path $LogFolder -Force | Out-Null

# 保存日数より古いログを削除する
$deletedLogs = @()
if ($Config.LogRetentionDays -gt 0) {
    $limit = (Get-Date).Date.AddDays(-$Config.LogRetentionDays)
    foreach ($oldLog in @(Get-ChildItem -Path $LogFolder -Filter '*.log' -File | Where-Object { $_.LastWriteTime -lt $limit })) {
        try { Remove-Item $oldLog.FullName -Force; $deletedLogs += $oldLog.Name } catch { }   # 消せないログは次回に回す
    }
}

# その日のログが上限サイズを超えていたら yyyyMMdd_1.log, _2.log … に切り替える
$logBase = Get-Date -Format 'yyyyMMdd'
$LogFile = Join-Path $LogFolder "$logBase.log"
if ($Config.LogMaxSizeKB -gt 0) {
    $n = 1
    while ((Test-Path $LogFile) -and (Get-Item $LogFile).Length -ge ($Config.LogMaxSizeKB * 1KB)) {
        $LogFile = Join-Path $LogFolder ("{0}_{1}.log" -f $logBase, $n)
        $n++
    }
}

function Write-Log([string]$Message) {
    $line = '{0} {1}' -f (Get-Date -Format 'yyyy/MM/dd HH:mm:ss'), $Message
    Write-Host $line
    Add-Content -Path $LogFile -Value $line -Encoding UTF8
}

if ($deletedLogs.Count -gt 0) { Write-Log ('古いログを削除: ' + ($deletedLogs -join ', ')) }

function Get-SafeName([string]$Name) {
    foreach ($c in [IO.Path]::GetInvalidFileNameChars()) { $Name = $Name.Replace($c, '_') }
    return $Name
}

# ---------------------------------------------------------------------
# Excel 本体（起動は最初の1回だけ。全ファイルで使い回す）
# ---------------------------------------------------------------------
$script:Excel = $null

function Release-Com($o) {
    if ($o) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) }
}

function Start-Excel {
    $script:Excel = New-Object -ComObject Excel.Application
    $script:Excel.Visible = $false
    $script:Excel.DisplayAlerts = $false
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
# ---------------------------------------------------------------------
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
            $ws.Rows("1:$($Config.HeaderRow - 1)").Delete() | Out-Null
        }

        # 6 = xlCSV（日本語環境では Shift_JIS、表示されている書式のまま出力される）
        $wb.SaveAs($CsvPath, 6)
    }
    finally {
        if ($wb) { $wb.Close($false) }
        Release-Com $ws; Release-Com $wb
    }
}

# ---------------------------------------------------------------------
# 入荷予定ファイル（Excel）の読み書き
# ---------------------------------------------------------------------
function Read-PlanXlsx([string]$Path) {
    $wb = $null; $ws = $null; $range = $null
    try {
        $wb = $script:Excel.Workbooks.Open($Path, 0, $true)
        $ws = $wb.Worksheets.Item(1)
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

        $rows = New-Object System.Collections.ArrayList
        for ($r = 1; $r -lt $nRows; $r++) {
            $obj = [ordered]@{}
            $empty = $true
            for ($c = 0; $c -lt $cols.Count; $c++) {
                $s = [string]$v[($r + $base), ($c + $base)]
                if ($s.Trim() -ne '') { $empty = $false }
                $obj[$cols[$c]] = $s
            }
            if (-not $empty) { [void]$rows.Add([pscustomobject]$obj) }
        }
        return @{ Cols = $cols; Rows = $rows }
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

# $RowState: 行番号 → 'added'（追加）/ 'updated'（上書き）。無い行は「今回更新しなかった行」
function Save-PlanXlsx([string]$Path, [string[]]$Cols, $Rows, [hashtable]$RowState) {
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
            $ws = $wb.Worksheets.Item(1)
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

        # 行の背景色: 追加した行 = 黄色 / 上書きした行 = 色なし / 更新しなかった行 = グレー
        # COM の呼び出し回数を減らすため、同じ状態が続く行はまとめて塗る
        $colors = @{
            added     = ConvertTo-ExcelColor $Config.AddedRowColor
            updated   = $null
            untouched = ConvertTo-ExcelColor $Config.UntouchedRowColor
        }
        $stateOf = { param($i) if ($RowState.ContainsKey($i)) { $RowState[$i] } else { 'untouched' } }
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

function Get-RowKey($Row, [string[]]$KeyCols) {
    return ($KeyCols | ForEach-Object { ([string]$Row.$_).Trim() }) -join [char]0x1F
}

# ---------------------------------------------------------------------
# ⑥ マージ
# ---------------------------------------------------------------------
function Merge-Plan([string]$PlanPath, $NewRows) {
    $csvPath = [IO.Path]::ChangeExtension($PlanPath, '.csv')
    $planRows = New-Object System.Collections.ArrayList

    if (Test-Path -LiteralPath $PlanPath) {
        $plan = Read-PlanXlsx $PlanPath
        $planCols = @($plan.Cols)
        foreach ($r in $plan.Rows) { [void]$planRows.Add($r) }
        if ($Config.BackupPlanFile) { Copy-Item -LiteralPath $PlanPath -Destination "$PlanPath.bak" -Force }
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

    # 最終更新日の列が無ければ最後の列に追加する
    $lastCol = $Config.LastUpdatedColumn
    if ($planCols -notcontains $lastCol) {
        $planCols += $lastCol
        foreach ($r in $planRows) { $r | Add-Member -NotePropertyName $lastCol -NotePropertyValue '' -Force }
    }

    # 状態の列が無ければ先頭の列に追加する
    $statusCol = $Config.StatusColumn
    if ($planCols -notcontains $statusCol) {
        $planCols = @($statusCol) + $planCols
        foreach ($r in $planRows) { $r | Add-Member -NotePropertyName $statusCol -NotePropertyValue '' -Force }
    }

    $missing = @($Config.OutputColumns | Where-Object { $planCols -notcontains $_ })
    if ($missing.Count -gt 0) {
        Write-Log ('  [警告] 入荷予定ファイルに無い列は取り込みません: ' + ($missing -join ', '))
    }

    # 取り込む列（入荷予定ファイルにあって、新しいファイルにもある列。最終更新日・状態は除く）
    $copyCols = @($planCols | Where-Object { $_ -ne $lastCol -and $_ -ne $statusCol -and $Config.OutputColumns -contains $_ })

    $keyCols = if (@($Config.KeyColumns).Count -gt 0) { $Config.KeyColumns }
               else { @($planCols | Where-Object { $_ -ne $lastCol -and $_ -ne $statusCol }) }
    foreach ($k in $keyCols) {
        if ($planCols -notcontains $k) { throw "入荷予定ファイルにキー列「$k」がありません: $PlanPath" }
    }

    # 既存行のキー → 行番号（PowerShell のハッシュテーブルは大文字・小文字を区別しない）
    $index = @{}
    for ($i = 0; $i -lt $planRows.Count; $i++) { $index[(Get-RowKey $planRows[$i] $keyCols)] = $i }

    $now = Get-Date -Format $Config.LastUpdatedFormat
    $rowState = @{}   # 行番号 → 'added' / 'updated'
    $added = 0; $updated = 0
    foreach ($n in $NewRows) {
        $key = Get-RowKey $n $keyCols

        if ($index.ContainsKey($key)) {
            # 内容が同じでも上書きし、最終更新日を更新する（新しいファイルに無い列は元の値を残す）
            $old = $planRows[$index[$key]]
            foreach ($c in $copyCols) { $old.$c = $n.$c }
            $old.$lastCol = $now
            $rowState[$index[$key]] = 'updated'
            $updated++
        }
        else {
            # 追加（入荷予定ファイルの列順に合わせる）
            $obj = [ordered]@{}
            foreach ($c in $planCols) {
                $obj[$c] = if ($copyCols -contains $c) { $n.$c } else { '' }
            }
            $obj[$lastCol] = $now
            $index[$key] = $planRows.Add([pscustomobject]$obj)
            $rowState[$index[$key]] = 'added'
            $added++
        }
    }

    # 今回更新しなかった行は「完納」、更新した行は空にする
    for ($i = 0; $i -lt $planRows.Count; $i++) {
        $planRows[$i].$statusCol = if ($rowState.ContainsKey($i)) { '' } else { $Config.CompletedText }
    }

    Save-PlanXlsx $PlanPath $planCols $planRows $rowState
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
        $rows = @(Import-Csv -LiteralPath $tmpCsv -Encoding $CsvEncoding)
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

        # ⑤ オーダー別フォルダ（[オーダー番号]オーダー名）に移動する
        $folder = Get-OrderFolder $order $name
        if (-not $folder) { continue }
        [void]$script:ProcessedFolders.Add([IO.Path]::GetFullPath($folder).TrimEnd('\', '/'))

        # ② 必要な列だけに加工する
        $part = @($g.Group | Select-Object -Property $Config.OutputColumns)

        $splitName = "{0}_{1}.csv" -f (Get-SafeName $order), $timestamp
        $splitPath = Join-Path $folder $splitName
        Save-Csv $part $Config.OutputColumns $splitPath

        # ⑥ マージ
        $planPath = Join-Path $folder $Config.PlanFileName
        $result = Merge-Plan $planPath $part
        Write-Log ("  オーダー {0}: 追加 {1} 行 / 上書き {2} 行" -f $order, $result[0], $result[1])

        # ⑦ マージに使った新しいファイルをオールドフォルダに移動する
        if ([IO.Path]::IsPathRooted($Config.OldFolder)) {
            $oldFolder = Join-Path $Config.OldFolder (Split-Path $folder -Leaf)
        } else {
            $oldFolder = Join-Path $folder $Config.OldFolder
        }
        [void][IO.Directory]::CreateDirectory($oldFolder)
        Move-Item -LiteralPath $splitPath -Destination (Join-Path $oldFolder $splitName) -Force
    }
}

# ---------------------------------------------------------------------
# オーダー別フォルダを探す。無ければ作る。
#  ・「[オーダー番号]オーダー名」のフォルダがあればそれを使う
#  ・オーダー名が違うフォルダや、以前の形式（「番号」だけ、「番号__名前」）のフォルダがあれば、名前を付け直して使う
# ---------------------------------------------------------------------
function Get-OrderFolder([string]$Order, [string]$Name) {
    $orderPart = Get-SafeName $Order
    $fmt = $Config.OrderFolderNameFormat
    $desiredName = (Get-SafeName ($fmt.Replace('{order}', $Order).Replace('{name}', $Name))).Trim()
    $desired = Join-Path $Config.OrderRootFolder $desiredName
    if ([IO.Directory]::Exists($desired)) { return $desired }

    # フォルダ名のうち、オーダー番号で決まる先頭部分（既定の形式なら「[A1_2]」）
    # [ ] で囲まれているので、「[A1]」と「[A1_2]」を取り違えることはない
    $nameAt = $fmt.IndexOf('{name}')
    $orderPrefix = if ($nameAt -ge 0) { Get-SafeName ($fmt.Substring(0, $nameAt).Replace('{order}', $Order)) } else { $desiredName }
    if ($orderPrefix.Length -eq 0) { $orderPrefix = $desiredName }   # 形式が {name} で始まるとき、全フォルダに一致しないように

    # 完納の印を外したフォルダ名
    $prefix = $Config.CompletedFolderPrefix
    $strip = {
        param($n)
        if ($n.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { $n.Substring($prefix.Length) } else { $n }
    }

    # 同じオーダー番号の既存フォルダ（完納になったフォルダも含む）
    #   ・今の形式    : 「[番号]…」
    #   ・以前の形式  : 「番号」だけ、「番号__…」
    # 完納になったオーダーがまた来たら、完納の印を外して使う
    # 並び順: 完納でないフォルダ → 今の形式のフォルダ を優先
    $existing = @()
    if ([IO.Directory]::Exists($Config.OrderRootFolder)) {
        $existing = @([IO.Directory]::GetDirectories($Config.OrderRootFolder) | Where-Object {
                $n = & $strip ([IO.Path]::GetFileName($_))
                $n.StartsWith($orderPrefix, [StringComparison]::OrdinalIgnoreCase) -or
                $n.Equals($orderPart, [StringComparison]::OrdinalIgnoreCase) -or
                $n.StartsWith($orderPart + '__', [StringComparison]::OrdinalIgnoreCase)
            } | Sort-Object @{ Expression = { $f = [IO.Path]::GetFileName($_); if ($f -eq (& $strip $f)) { 0 } else { 1 } } },
                            @{ Expression = { if ((& $strip ([IO.Path]::GetFileName($_))).StartsWith($orderPrefix, [StringComparison]::OrdinalIgnoreCase)) { 0 } else { 1 } } })
    }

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
    Write-Log "  フォルダ作成: $desired"
    return $desired
}

# ---------------------------------------------------------------------
# ⑧ 分割ファイルが作られなかったオーダーは、フォルダ名の前に「完納」を付ける
#    （フォルダの中のファイルは操作しない）
# ---------------------------------------------------------------------
function Complete-MissingOrders {
    if (-not [IO.Directory]::Exists($Config.OrderRootFolder)) { return }

    $prefix = $Config.CompletedFolderPrefix
    $count = 0
    foreach ($folder in @([IO.Directory]::GetDirectories($Config.OrderRootFolder) | Sort-Object)) {
        if ($script:ProcessedFolders.Contains([IO.Path]::GetFullPath($folder).TrimEnd('\', '/'))) { continue }

        $name = [IO.Path]::GetFileName($folder)
        if ($name.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { continue }   # 完納済み

        $dest = Join-Path $Config.OrderRootFolder ($prefix + $name)
        if ([IO.Directory]::Exists($dest)) {
            Write-Log "[警告] 同じ名前のフォルダがあるため完納にできません: $([IO.Path]::GetFileName($dest))"
            continue
        }
        try {
            [IO.Directory]::Move($folder, $dest)
            $count++
            Write-Log "完納: $name → $([IO.Path]::GetFileName($dest))"
        }
        catch {
            # 中のファイルを開いているなどでフォルダ名を変えられないとき
            Write-Log "[エラー] フォルダ名を変更できないため完納にできません: $name ($($_.Exception.Message))"
        }
    }
    Write-Log "分割ファイルが無かったオーダーの完納処理: $count 件"
}

# =====================================================================
# メイン
# =====================================================================
$files = @(Get-ChildItem -Path $Config.InputFolder -Filter '*.xlsx' -File |
           Where-Object { -not $_.Name.StartsWith('~$') } |   # Excel のロックファイルを除外
           Sort-Object Name)

if ($files.Count -eq 0) {
    Write-Log '処理対象の Excel がありません。'
    exit 0
}

$errors = 0
# 今回分割ファイルを作ったオーダー別フォルダ
$script:ProcessedFolders = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
Start-Excel
try {
foreach ($f in $files) {
    try {
        Invoke-OneExcel $f.FullName

        if ($Config.ProcessedFolder) {
            New-Item -ItemType Directory -Path $Config.ProcessedFolder -Force | Out-Null
            $dest = Join-Path $Config.ProcessedFolder ('{0}_{1}{2}' -f $f.BaseName, (Get-Date -Format 'yyyyMMdd_HHmmss'), $f.Extension)
            Move-Item -Path $f.FullName -Destination $dest
        }
    }
    catch {
        $errors++
        Write-Log "[エラー] $($f.Name): $($_.Exception.Message)"
    }
}

# ⑧ 分割ファイルが作られなかったオーダーは、入荷予定ファイルをすべて完納にする
#    （エラーがあったときは、本当は来ているオーダーを完納にしてしまうおそれがあるので行わない）
if ($Config.CompleteMissingOrders) {
    if ($errors -gt 0) { Write-Log '[警告] エラーがあったため、分割ファイルが無かったオーダーの完納処理は行いません。' }
    else               { Complete-MissingOrders }
}
}
finally {
    Stop-Excel
}

Write-Log ("完了: {0} 件成功 / {1} 件失敗" -f ($files.Count - $errors), $errors)
if ($errors -gt 0) { exit 1 } else { exit 0 }
