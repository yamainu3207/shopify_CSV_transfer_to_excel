# Shopify カートCSV → Excel注文書テンプレート 転記ツール
# 使い方: powershell -ExecutionPolicy Bypass -File transfer_to_order.ps1 [-Date 260709]
#   -Date 省略時: $fromDownloads=$true なら既定DLフォルダの $csvName を、$false なら最新日付フォルダの $csvName を使用します。
# 動作: 既存明細を全クリア → CSVの品目を1枚目から記入(必要個数を自動計算)。書込前にバックアップ作成。
#
# ※これはサンプルです。下の「設定」を自分の環境・テンプレートに合わせて変更してください。
param([string]$Date = "")

$ErrorActionPreference = 'Stop'  # COM書込失敗を確実にエラーとして止める(偽装成功防止)

# ============================ 設定 ============================
# 日付フォルダ(YYMMDD)と xlsx を置くフォルダ
$base      = "C:\path\to\orders"
# 転記先の Excel ファイル名 / シート名 / ブックマークレットが保存するCSVのファイル名
$xlsxName  = "order.xlsx"
$sheetName = "注文書"
$csvName   = "cart.csv"

# CSVの取得元:
#   $true  = 既定のダウンロードフォルダから取り込む(ブックマークレットがDLフォルダに保存する場合)。
#            実行時に「ダウンロード\$csvName」を今日の日付フォルダへ移動してから転記し、DL原本は削除します
#            (再ダウンロード時に「cart (1).csv」が増えるのを防ぐため)。
#   $false = $base の最新日付フォルダにある $csvName を直接使う(ブックマークレットが日付フォルダへ直接保存する場合)。
$fromDownloads = $true

# ---- テンプレートの明細セル配置(自分の注文書に合わせて調整) ----
# 列番号: A=1, B=2, ... (Excelの列)
$colName   = 2    # 商品名
$colSize   = 8    # サイズ
$colColor  = 10   # カラー
$colQty    = 15   # 数量
$colUnit   = 17   # 単位
$colRemark = 24   # 備考
$page1Rows = @(24..41)   # 1枚目の明細行(この例では18行)
# 2枚目以降は「A列が数字の行」を明細行として自動検出します(下の検出ロジック参照)。
# ============================================================

$xlsx = Join-Path $base $xlsxName

# --- 既定のダウンロードフォルダの正規パス解決(別ドライブに移動している環境=例: E:\Downloads にも対応) ---
function Get-DownloadsPath {
    $guid = '{374DE290-123F-4565-9164-39C4925E467B}'
    try {
        $raw = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders' -Name $guid -ErrorAction Stop).$guid
        if ($raw) { return [Environment]::ExpandEnvironmentVariables($raw) }
    } catch {}
    return (Join-Path $env:USERPROFILE 'Downloads')
}

# --- CSV特定 ---
# $fromDownloads の場合: 既定DLフォルダの $csvName を今日の日付フォルダへ「移動」して使う(移動によりDL原本は消える)。
$dl = if ($fromDownloads) { Join-Path (Get-DownloadsPath) $csvName } else { $null }
if ($Date -eq "" -and $dl -and (Test-Path $dl)) {
    $Date = Get-Date -Format "yyMMdd"
    $todayDir = Join-Path $base $Date
    New-Item -ItemType Directory -Force $todayDir | Out-Null
    $csvPath = Join-Path $todayDir $csvName
    Move-Item $dl $csvPath -Force
    Write-Output "DL原本を移動(元ファイル削除): $dl -> $csvPath"
} else {
    if ($Date -eq "") {
        $folders = Get-ChildItem $base -Directory | Where-Object { $_.Name -match '^\d{6}$' } | Sort-Object Name -Descending
        if (-not $folders) { throw "日付フォルダ(YYMMDD)が見つかりません" }
        $Date = $folders[0].Name
    }
    $csvPath = Join-Path $base "$Date\$csvName"
}
if (-not (Test-Path $csvPath)) { throw "CSVが見つかりません: $csvPath" }
Write-Output "CSV: $csvPath"

# --- CSV読込(合計行除外) ---
$rows = (Get-Content $csvPath -Raw -Encoding UTF8 | ConvertFrom-Csv) | Where-Object { $_.'商品名' -ne '合計' -and $_.'商品名' }
Write-Output ("品目数: " + $rows.Count)

# --- 変換 ---
$FS = [char]0x3000  # 全角スペース
$items = foreach ($r in $rows) {
    $name = $r.'商品名'.Trim($FS).Trim()
    $color = ""
    $i = $name.LastIndexOf($FS)
    if ($i -ge 0) { $color = $name.Substring($i+1).Trim(); $name = $name.Substring(0,$i).Trim($FS).Trim() }

    $variant = $r.'バリエーション'
    $parts = $variant -split ' / ', 2
    $size = $parts[0].Trim()
    $pack = if ($parts.Count -gt 1) { $parts[1].Trim() } else { "" }

    $qty = [int]$r.'数量'
    # 必要個数の自動計算(梱包表記のパターンから換算)
    $need = $null; $unit = ""; $note = ""
    if ($pack -match '(\d+)本[\s　]*約(\d+)cm') {          # 連売り: 1本 約76cm → cm換算
        $need = $qty * [int]$Matches[1] * [int]$Matches[2]; $unit = "cm"
    } elseif ($pack -match '約?(\d+)本') {                  # g売り: 2g(約40本) → 本
        $need = $qty * [int]$Matches[1]; $unit = "本"
    } elseif ($pack -match '(\d+)[ヶ個]') {                 # 個数売り: 2ヶ → ヶ
        $need = $qty * [int]$Matches[1]; $unit = "ヶ"
    } else {
        $note = "数量要確認"; $need = $qty; $unit = ""
    }
    $remark = if ($pack) { $pack + "×" + $qty } else { "" }
    if ($note) { $remark = ($remark + " " + $note).Trim() }

    [pscustomobject]@{ Name=$name; Size=$size; Color=$color; Qty=$need; Unit=$unit; Remark=$remark }
}
$items | Format-Table -AutoSize | Out-String | Write-Output

# --- バックアップ ---
$stamp = Get-Date -Format "yyMMdd_HHmm"
$bak = Join-Path $base "backup\$([IO.Path]::GetFileNameWithoutExtension($xlsxName))_$stamp.xlsx"
New-Item -ItemType Directory -Force (Join-Path $base "backup") | Out-Null
Copy-Item $xlsx $bak -Force
Write-Output "バックアップ: $bak"

# --- Excel転記 ---
$x = New-Object -ComObject Excel.Application
$x.Visible = $false; $x.DisplayAlerts = $false
try {
    $wb = $x.Workbooks.Open($xlsx)
    $ws = $wb.Worksheets.Item($sheetName)
    # シートはパスワード保護されている前提。ロックされていない記入セルのみ書き込む。

    # 明細行リスト(1枚目 + 2枚目以降: A列が数字の行)
    $dataRows = @() + $page1Rows
    for ($r2 = ($page1Rows[-1] + 17); $r2 -le 130; $r2++) {
        $t = $ws.Cells.Item($r2,1).Text
        if ($t -match '^\d+$') { $dataRows += $r2 } elseif ($dataRows.Count -gt $page1Rows.Count -and $t -eq '') { break }
    }

    # 書き込む列のリスト
    $cols = @($colName,$colSize,$colColor,$colQty,$colUnit,$colRemark)

    # 全クリア(単価/金額列などロックされたセルは触らない)
    foreach ($r in $dataRows) { foreach ($c in $cols) { $ws.Cells.Item($r,$c).Value2 = $null } }

    if ($items.Count -gt $dataRows.Count) { throw ("品目数が記入欄を超過: " + $items.Count + " > " + $dataRows.Count) }
    # 注意: PSCustomObjectのプロパティを直接COMへ渡すと空になる環境があるため必ず[string]キャスト
    for ($k = 0; $k -lt $items.Count; $k++) {
        $r = $dataRows[$k]; $it = $items[$k]
        $ws.Cells.Item($r,$colName).Value2   = [string]$it.Name
        $ws.Cells.Item($r,$colSize).Value2   = [string]$it.Size
        $ws.Cells.Item($r,$colColor).Value2  = [string]$it.Color
        $ws.Cells.Item($r,$colQty).Value2    = [string]$it.Qty
        $ws.Cells.Item($r,$colUnit).Value2   = [string]$it.Unit
        $ws.Cells.Item($r,$colRemark).Value2 = [string]$it.Remark
    }
    $wb.Save()
    # --- 保存後セルフチェック(書込消失の検知) ---
    $chk = $ws.Cells.Item($dataRows[0],$colName).Text
    if ($chk -ne [string]$items[0].Name) { throw ("自己検証NG: 先頭セル='" + $chk + "' 期待='" + $items[0].Name + "'") }
    Write-Output ("転記完了(検証OK): " + $items.Count + "品 → " + $xlsx)
    $wb.Close($false)
} finally {
    $x.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($x) | Out-Null
}

# --- DL原本の残存チェック(移動漏れ/コピー運用の保険。転記成功時のみ到達) ---
if ($dl -and (Test-Path $dl)) { Remove-Item $dl -Force; Write-Output "DL残存ファイルを削除: $dl" }
