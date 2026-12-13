#Requires -Version 5.1
<#
.SYNOPSIS
    AWS CloudWatch コンソールからダウンロードしたメトリクス CSV を、コンソールのグラフに近い見た目で
    Excel ブックに再現します。

.DESCRIPTION
    CloudWatch コンソールの [アクション] → [.csv 形式でダウンロード] で保存した CSV ファイル
    (1 ファイル = 1 グラフ) をフォルダーにまとめておき、このスクリプトに渡すと次のシートを持つ
    Excel ブック (.xlsx) を作成します。

      ダッシュボード     : すべてのグラフを CloudWatch ダッシュボード風に並べたシート
      一覧               : グラフ / 系列ごとの統計 (最小・最大・平均など) と各シートへのリンク
      (グラフごとのシート): 時系列データの表 + 拡大グラフ + 系列ごとの統計
      グラフ用データ     : グラフが参照するデータ (非表示シート)

    ・AWS CLI / AWS SDK は使用しません。AWS への接続も一切行いません (ローカルの CSV と Excel のみ)。
    ・CSV のレイアウト (時刻が縦方向 / 横方向 / 縦持ち形式)、文字コード (UTF-8 / UTF-8 BOM /
      Shift_JIS / UTF-16)、区切り文字 (カンマ / タブ / セミコロン)、時刻の書式 (ISO 8601 /
      yyyy/MM/dd HH:mm / M/d/yyyy h:mm AM / エポック秒・ミリ秒 など) は自動判定します。
    ・CloudWatch と同様に、データ欠損 (期間の抜け) は線を途切れさせ、孤立したデータ点は点で表示します。
    ・系列の色は CloudWatch の既定の配色 (#1f77b4, #ff7f0e, #2ca02c ...) を使用します。

.PARAMETER InputPath
    CSV を保存したフォルダー、または CSV ファイルのパス (複数指定可)。
    省略するとフォルダー選択ダイアログを表示します。

.PARAMETER OutputPath
    出力する .xlsx のパス。省略時は入力フォルダー内に
    「CloudWatchMetrics_<フォルダー名>_yyyyMMdd_HHmmss.xlsx」を作成します。
    同名のファイルが既にある場合は末尾に連番を追加し、元のファイルを残します。

.PARAMETER Recurse
    サブフォルダー内の CSV も対象にします。

.PARAMETER TimeZone
    グラフと表に使う時刻のタイムゾーン。
      Local (既定) : タイムゾーン情報付きの時刻 (例: 2026-12-01T00:00:00Z) を PC のローカル時刻 (日本なら JST) に変換
      UTC          : タイムゾーン情報付きの時刻を UTC に変換
      AsIs         : 変換せず CSV に書かれた時刻のまま使用
    タイムゾーン情報の無い時刻 (例: 2026/12/01 09:00) は、-AssumeUtc を指定しない限り変換しません。

.PARAMETER AssumeUtc
    タイムゾーン情報の無い時刻を UTC とみなし、-TimeZone の指定に従って変換します。
    (コンソールを UTC 表示にしてダウンロードした CSV を日本時間で表示したい場合など)

.PARAMETER ChartsPerRow
    ダッシュボードシートで 1 行に並べるグラフの数 (1～6、既定 2)。

.PARAMETER ChartWidth
    ダッシュボードのグラフ 1 個の幅 (ポイント、既定 540)。

.PARAMETER ChartHeight
    ダッシュボードのグラフ 1 個の高さ (ポイント、既定 280)。

.PARAMETER YAxisMin
    すべてのグラフの Y 軸の最小値を固定します (例: 0)。省略時は CloudWatch と同様にデータに合わせて自動調整します。

.PARAMETER YAxisMax
    すべてのグラフの Y 軸の最大値を固定します (例: 100)。

.PARAMETER ReportTitle
    ダッシュボードシートの見出し (既定「CloudWatch メトリクス」)。

.PARAMETER FontName
    グラフと表に使うフォント (既定「Meiryo UI」)。

.PARAMETER NoOpen
    作成後に Excel でブックを開きません。

.PARAMETER CheckOnly
    CSV の読み込みと集計までを実行します。Excel の起動とファイルの保存は行いません。

.EXAMPLE
    .\CloudWatchCsvToExcel.ps1
    フォルダー選択ダイアログで CSV フォルダーを選び、Excel ブックを作成して開きます。

.EXAMPLE
    .\CloudWatchCsvToExcel.ps1 -InputPath 'C:\work\cloudwatch_csv'
    指定フォルダー内のすべての CSV から Excel ブックを作成します。

.EXAMPLE
    .\CloudWatchCsvToExcel.ps1 'C:\work\cloudwatch_csv' -TimeZone UTC -ChartsPerRow 3 -YAxisMin 0
    UTC 表示、1 行に 3 グラフ、Y 軸を 0 から開始して作成します。

.NOTES
    動作環境 : Windows 11 / Windows PowerShell 5.1 / Microsoft Excel (デスクトップ版 2016 以降、Microsoft 365)
    終了コード: 0 = 正常終了、1 = エラー、2 = 警告あり
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)]
    [string[]]$InputPath,

    [string]$OutputPath,

    [switch]$Recurse,

    [ValidateSet('Local', 'UTC', 'AsIs')]
    [string]$TimeZone = 'Local',

    [switch]$AssumeUtc,

    [ValidateRange(1, 6)]
    [int]$ChartsPerRow = 2,

    [ValidateRange(240, 2000)]
    [double]$ChartWidth = 540,

    [ValidateRange(150, 1200)]
    [double]$ChartHeight = 280,

    [Nullable[double]]$YAxisMin,

    [Nullable[double]]$YAxisMax,

    [string]$ReportTitle = 'CloudWatch メトリクス',

    [string]$FontName = 'Meiryo UI',

    [switch]$NoOpen,

    [switch]$CheckOnly
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

# =====================================================================================
#  定数・共通設定
# =====================================================================================

$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture
$script:Warnings = New-Object 'System.Collections.Generic.List[string]'
$script:YAxisSwapped = $false

# CloudWatch の既定の系列色 (D3 category10 → category20 の淡色)
$script:CwPalette = @(
    '#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', '#8c564b', '#e377c2', '#7f7f7f', '#bcbd22', '#17becf',
    '#aec7e8', '#ffbb78', '#98df8a', '#ff9896', '#c5b0d5', '#c49c94', '#f7b6d2', '#c7c7c7', '#dbdb8d', '#9edae5'
)

# コンソール (Cloudscape) 風の配色
$script:ColorTitle     = '#16191f'   # 見出し文字
$script:ColorText      = '#5f6b7a'   # 軸ラベル・凡例
$script:ColorGrid      = '#e9ebed'   # 目盛線
$script:ColorBorder    = '#d1d5db'   # ウィジェット枠
$script:ColorDashBack  = '#f2f3f3'   # ダッシュボード背景
$script:ColorHeadBack  = '#232f3e'   # 表の見出し背景
$script:ColorHeadText  = '#ffffff'
$script:ColorLink      = '#0972d3'

# グラフ用データ (非表示シート) の名前
$script:ChartDataSheetBase = 'グラフ用データ'

# Excel 定数
$xl = @{
    XYScatterLinesNoMarkers = 75
    Category                = 1
    Value                   = 2
    LegendBottom            = -4107
    NotPlotted              = 1
    MarkerNone              = -4142
    MarkerCircle            = 8
    TickNone                = -4142
    TickOutside             = 3
    TickLabelLow            = -4134
    AxisCrossesMinimum      = 4
    Horizontal              = -4128
    OpenXmlWorkbook         = 51
    SheetHidden             = 0
    Landscape               = 2
    PaperA4                 = 9
    HAlignLeft              = -4131
    HAlignCenter            = -4108
    VAlignCenter            = -4108
    VAlignTop               = -4160
    EdgeBottom              = 9
    Continuous              = 1
    Thin                    = 2
}

# =====================================================================================
#  ログ出力
# =====================================================================================

function Write-Step {
    param([string]$Message)
    Write-Host ('[{0}] {1}' -f (Get-Date).ToString('HH:mm:ss'), $Message) -ForegroundColor Cyan
}

function Write-Info {
    param([string]$Message)
    Write-Host ('           ' + $Message)
}

function Write-Warn {
    param([string]$Message)
    $script:Warnings.Add($Message)
    Write-Host ('           [警告] ' + $Message) -ForegroundColor Yellow
}

# =====================================================================================
#  汎用ユーティリティ
# =====================================================================================

# '#rrggbb' → Excel の色値 (BGR 整数)
function ConvertTo-ExcelColor {
    param([string]$Hex)
    $h = $Hex.TrimStart('#')
    $r = [Convert]::ToInt32($h.Substring(0, 2), 16)
    $g = [Convert]::ToInt32($h.Substring(2, 2), 16)
    $b = [Convert]::ToInt32($h.Substring(4, 2), 16)
    return [int]($r + ($g * 256) + ($b * 65536))
}

# ファイル名の自然順ソート用キー ("2_a" < "10_a")
function Get-NaturalSortKey {
    param([string]$Name)
    return [regex]::Replace($Name.ToLowerInvariant(), '\d+', { param($m) $m.Value.PadLeft(12, '0') })
}

# 秒数 → 「5 分」「1 時間」などの表記
function Format-Duration {
    param([double]$Seconds)
    if ($Seconds -le 0) { return '不明' }
    if ($Seconds % 86400 -eq 0) { return ('{0} 日' -f ($Seconds / 86400)) }
    if ($Seconds % 3600 -eq 0) { return ('{0} 時間' -f ($Seconds / 3600)) }
    if ($Seconds % 60 -eq 0) { return ('{0} 分' -f ($Seconds / 60)) }
    return ('{0} 秒' -f $Seconds)
}

# Excel のシート名として使える文字列に変換 (31 文字以内・禁止文字除去・重複回避)
function Get-UniqueSheetName {
    param(
        [string]$Name,
        [System.Collections.Generic.HashSet[string]]$Used
    )
    # Excel の数式ではシート名の ! が参照の区切りになるため、禁止文字と同じく置換する
    $n = ($Name -replace '[\\/\?\*\[\]:！!]', '_').Trim().Trim("'")
    if ([string]::IsNullOrWhiteSpace($n)) { $n = 'グラフ' }
    if ($n -ieq 'History') { $n = 'History_' }
    if ($n.Length -gt 31) { $n = $n.Substring(0, 31) }
    $candidate = $n
    $i = 2
    while ($Used.Contains($candidate)) {
        $suffix = '(' + $i + ')'
        $base = $n
        if ($base.Length + $suffix.Length -gt 31) { $base = $base.Substring(0, 31 - $suffix.Length) }
        $candidate = $base + $suffix
        $i++
    }
    [void]$Used.Add($candidate)
    return $candidate
}

# 列番号 → 列文字 (1 → A, 28 → AB)
function Get-ColumnLetter {
    param([int]$Column)
    $s = ''
    while ($Column -gt 0) {
        $m = ($Column - 1) % 26
        $s = [string][char](65 + $m) + $s
        $Column = [int][Math]::Floor(($Column - 1) / 26)
    }
    return $s
}

# 数式参照用にシート名をクォート
function Get-SheetRef {
    param([string]$SheetName)
    return "'" + $SheetName.Replace("'", "''") + "'"
}

# =====================================================================================
#  ファイル読み込み (文字コード自動判定)
# =====================================================================================

function Read-TextFileAutoEncoding {
    param([string]$Path)
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return @{ Text = [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3); Encoding = 'UTF-8 (BOM 付き)' }
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        return @{ Text = [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2); Encoding = 'UTF-16 LE' }
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
        return @{ Text = [System.Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2); Encoding = 'UTF-16 BE' }
    }
    # BOM なし: まず厳密な UTF-8 として解釈し、失敗したら Shift_JIS (CP932)
    $strictUtf8 = New-Object System.Text.UTF8Encoding($false, $true)
    try {
        return @{ Text = $strictUtf8.GetString($bytes); Encoding = 'UTF-8' }
    }
    catch {
        return @{ Text = [System.Text.Encoding]::GetEncoding(932).GetString($bytes); Encoding = 'Shift_JIS' }
    }
}

$rxOpt = [System.Text.RegularExpressions.RegexOptions]'Compiled, IgnoreCase, CultureInvariant'
$script:RxDelimNum = [regex]::new('^[+-]?(?:\d+|\d{1,3}(?:[.,]\d{3})+)(?:[.,]\d+)?%?$|^[+-]?\d+(?:[.,]\d+)?[eE][+-]?\d+%?$', $rxOpt)

# 引用符を考慮して 1 行を分割する
function Split-DelimitedLine {
    param([string]$Line, [string]$Delimiter)
    if (-not $Line.Contains('"')) { return , $Line.Split([char]$Delimiter) }
    $fields = New-Object 'System.Collections.Generic.List[string]'
    $cur = New-Object System.Text.StringBuilder
    $inQuote = $false
    $delim = [char]$Delimiter
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $ch = $Line[$i]
        if ($ch -eq [char]'"') {
            if ($inQuote -and ($i + 1) -lt $Line.Length -and $Line[$i + 1] -eq [char]'"') {
                [void]$cur.Append('"')
                $i++
                continue
            }
            $inQuote = -not $inQuote
            continue
        }
        if (-not $inQuote -and $ch -eq $delim) {
            $fields.Add($cur.ToString())
            [void]$cur.Clear()
            continue
        }
        [void]$cur.Append($ch)
    }
    $fields.Add($cur.ToString())
    return , $fields.ToArray()
}

# 区切り文字の推定 (カンマ / タブ / セミコロン)。
# 文字数や「列が多い方」では、系列名のセミコロンや小数点のカンマを区切りと誤る。
# 時刻らしい列と数値らしい列に分かれ、列数が揃う方を採用する
function Get-CsvDelimiter {
    param([string]$Text)
    $head = $Text.Substring(0, [Math]::Min($Text.Length, 65536))
    $lines = @($head -split "`r?`n" | Where-Object { $_.Trim().Length -gt 0 } | Select-Object -First 12)
    if ($lines.Count -eq 0) { return ',' }
    $best = ','
    $bestRank = -1L
    foreach ($d in @(',', "`t", ';')) {
        # 時刻を横に並べた長い見出しを、含まれていない区切り文字で再走査しない。
        if ($head.IndexOf([char]$d) -lt 0) { continue }
        $counts = @{}
        $timeLines = 0
        $numLines = 0
        foreach ($line in $lines) {
            $fields = Split-DelimitedLine -Line $line -Delimiter $d
            $c = $fields.Length
            if ($counts.ContainsKey($c)) { $counts[$c]++ } else { $counts[$c] = 1 }
            $hasTime = $false
            $hasNum = $false
            foreach ($f in $fields) {
                $u = $f.Trim()
                # 英語の月名や GMT を含め、読み込み時と同じ時刻書式を使う。
                if (-not $hasTime -and $u.Length -ge 8 -and $u.Length -le 80) {
                    if ($script:RxEpoch.IsMatch($u)) { $hasTime = $true }
                    else {
                        foreach ($rx in $script:RxTimePatterns) {
                            if ($rx.IsMatch($u)) { $hasTime = $true; break }
                        }
                    }
                }
                if (-not $hasNum -and $script:RxDelimNum.IsMatch($u)) { $hasNum = $true }
            }
            if ($hasTime) { $timeLines++ }
            if ($hasNum) { $numLines++ }
        }
        $modeCount = 0
        $modeFreq = 0
        foreach ($k in @($counts.Keys)) {
            $freq = [int]$counts[$k]
            if ($freq -gt $modeFreq -or ($freq -eq $modeFreq -and [int]$k -gt $modeCount)) {
                $modeFreq = $freq
                $modeCount = [int]$k
            }
        }
        if ($modeCount -lt 2) { continue }
        if ($timeLines -lt 1) { continue }
        # 時刻行を最優先し、過分割 (小数点やラベル内の記号) は列数が増えるので後回しにする
        $rank = ([long]$timeLines * 1000000L) + ([long]$numLines * 1000L) - [long]$modeCount
        if ($rank -gt $bestRank) { $bestRank = $rank; $best = $d }
    }
    return $best
}

# 小数点の判定。区切りがセミコロンだからといってドイツ語書式にはしない。
# de-DE は "13.916" を 13916 と読むため、ピリオド小数のメトリクスが桁違いになる
function Get-CwNumberCulture {
    param($Rows)
    $dotDec = 0
    $commaDec = 0
    # 先頭が整数や欠損だけなら、後続の小数も探す。英数字を含むラベルは判定に使わない。
    $decimal = [regex]::new('^[+-]?\d+(?:[.,]\d+)+(?:[eE][+-]?\d+)?\s*%?$', $rxOpt)
    for ($r = 0; $r -lt $Rows.Count; $r++) {
        foreach ($t in $Rows[$r]) {
            if ($t.Length -lt 2 -or (-not $t.Contains('.') -and -not $t.Contains(','))) { continue }
            if (-not $decimal.IsMatch($t) -or $t -match '^\d{4}\.\d{1,2}\.\d{1,2}$') { continue }
            $dot = $t.LastIndexOf('.')
            $comma = $t.LastIndexOf(',')
            if ($comma -lt 0 -and $dot -ne $t.IndexOf('.')) { $commaDec++ }
            elseif ($dot -lt 0 -and $comma -ne $t.IndexOf(',')) { $dotDec++ }
            elseif ($comma -gt $dot) { $commaDec++ }
            else { $dotDec++ }
            if (($dotDec + $commaDec) -ge 300) { break }
        }
        if (($dotDec + $commaDec) -ge 300 -or ($r -ge 299 -and ($dotDec + $commaDec) -gt 0)) { break }
    }
    if ($commaDec -gt $dotDec) { return [System.Globalization.CultureInfo]::GetCultureInfo('de-DE') }
    return $script:Inv
}

# CSV テキスト → 行 (string[]) のリスト。引用符・改行入りフィールドにも対応
function ConvertFrom-CsvTextRows {
    param([string]$Text, [string]$Delimiter)
    Add-Type -AssemblyName Microsoft.VisualBasic
    $rows = New-Object 'System.Collections.Generic.List[string[]]'
    $reader = New-Object System.IO.StringReader($Text)
    $parser = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser($reader)
    try {
        $parser.TextFieldType = [Microsoft.VisualBasic.FileIO.FieldType]::Delimited
        $parser.SetDelimiters([string[]]@($Delimiter))
        $parser.HasFieldsEnclosedInQuotes = $true
        $parser.TrimWhiteSpace = $true
        $bad = 0
        while (-not $parser.EndOfData) {
            try {
                $fields = $parser.ReadFields()
                if ($null -ne $fields) {
                    $nonEmpty = $false
                    foreach ($f in $fields) { if ($f.Length -gt 0) { $nonEmpty = $true; break } }
                    if ($nonEmpty) { $rows.Add([string[]]$fields) }
                }
            }
            catch [Microsoft.VisualBasic.FileIO.MalformedLineException] {
                $bad++
            }
        }
        if ($bad -gt 0) { Write-Warn ('{0}: CSV として解析できない行を {1} 行スキップしました。' -f $script:CurrentFileName, $bad) }
    }
    finally {
        $parser.Close()
        $reader.Dispose()
    }
    return , $rows
}

# =====================================================================================
#  時刻・数値の解析
# =====================================================================================

$script:MonthMap = @{
    jan = 1; feb = 2; mar = 3; apr = 4; may = 5; jun = 6; jul = 7; aug = 8; sep = 9; oct = 10; nov = 11; dec = 12
}

$zone = '(?:\s*(?<z>Z|(?:UTC|GMT)?\s*[+-]\d{1,2}(?::?\d{2})?|UTC|GMT))?'
$hms = '(?<h>\d{1,2}):(?<mi>\d{2})(?::(?<s>\d{2})(?:[.,](?<f>\d{1,7}))?)?'
$script:RxTimePatterns = @(
    # 2026-12-01T09:00:00.000Z / 2026/12/01 09:00 / 2026.12.01 9:00:00+09:00 / 2026-12-01
    [regex]::new('^(?<y>\d{4})[-/.](?<mo>\d{1,2})[-/.](?<d>\d{1,2})(?:(?:T|\s+)' + $hms + ')?' + $zone + '$', $rxOpt),
    # 12/1/2026 9:00:00 PM (米国式。月が 12 を超える場合は日/月/年とみなす)
    [regex]::new('^(?<mo>\d{1,2})/(?<d>\d{1,2})/(?<y>\d{4})(?:,?\s+' + $hms + '(?:\s*(?<ap>[AP]M))?)?' + $zone + '$', $rxOpt),
    # Tue Dec 01 2026 09:00:00 GMT+0900 (日本標準時) / Dec 1, 2026, 9:00:00 AM
    [regex]::new('^(?:[A-Za-z]{3,9},?\s+)?(?<mon>[A-Za-z]{3,9})\.?\s+(?<d>\d{1,2}),?\s+(?<y>\d{4}),?\s+' + $hms + '(?:\s*(?<ap>[AP]M))?' + $zone + '(?:\s*\(.*\))?$', $rxOpt),
    # Tue, 01 Dec 2026 00:00:00 GMT / 01-Dec-2026 09:00
    [regex]::new('^(?:[A-Za-z]{3,9},?\s+)?(?<d>\d{1,2})[\s-](?<mon>[A-Za-z]{3,9})[\s-](?<y>\d{4}),?\s+' + $hms + $zone + '(?:\s*\(.*\))?$', $rxOpt),
    # 2026年12月1日 9:00 / 2026年12月1日 9時00分
    [regex]::new('^(?<y>\d{4})年\s*(?<mo>\d{1,2})月\s*(?<d>\d{1,2})日\s*(?:\([^)]*\)\s*)?(?:(?<h>\d{1,2})(?::|時)\s*(?<mi>\d{1,2})分?(?:(?::)?(?<s>\d{1,2})秒?)?)?' + $zone + '$', $rxOpt)
)
$script:RxOffset = [regex]::new('(?<sign>[+-])(?<oh>\d{1,2})(?::?(?<om>\d{2}))?$', $rxOpt)
$script:RxEpoch = [regex]::new('^(?<sec>\d{10})(?:\.\d+)?$|^(?<ms>\d{13})$', $rxOpt)

# 解析状況 (ファイルごとにリセット)
$script:SeenZoned = $false
$script:SeenNaive = $false
# TryParse 単体では時刻だけの文字列に実行日を補う。年から始まる完全な日時に限定する。
$script:RxFastTime = [regex]::new('^\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[T ]\d{1,2}:\d{2}(?::\d{2}(?:\.\d{1,7})?)?)?(?<zone>Z|[+-]\d{2}:?\d{2})?$', $rxOpt)

# 時刻を表示用タイムゾーンに変換
function Convert-ToDisplayTime {
    param([datetime]$ClockTime, [bool]$HasZone, [int]$OffsetMinutes)
    if ($HasZone) {
        $script:SeenZoned = $true
        if ($TimeZone -eq 'AsIs') { return $ClockTime }
        $utc = [datetime]::SpecifyKind($ClockTime.AddMinutes(-$OffsetMinutes), [System.DateTimeKind]::Utc)
        if ($TimeZone -eq 'UTC') { return [datetime]::SpecifyKind($utc, [System.DateTimeKind]::Unspecified) }
        return [datetime]::SpecifyKind([System.TimeZoneInfo]::ConvertTimeFromUtc($utc, [System.TimeZoneInfo]::Local), [System.DateTimeKind]::Unspecified)
    }
    $script:SeenNaive = $true
    if ($AssumeUtc -and $TimeZone -eq 'Local') {
        $utc = [datetime]::SpecifyKind($ClockTime, [System.DateTimeKind]::Utc)
        return [datetime]::SpecifyKind([System.TimeZoneInfo]::ConvertTimeFromUtc($utc, [System.TimeZoneInfo]::Local), [System.DateTimeKind]::Unspecified)
    }
    return $ClockTime
}

# 文字列 → 時刻 (解析できなければ $null)
function ConvertTo-CwDateTime {
    param([string]$Text)
    if ($null -eq $Text) { return $null }
    $t = $Text.Trim()
    if ($t.Length -lt 8 -or $t.Length -gt 80) { return $null }
    foreach ($rx in $script:RxTimePatterns) {
        $m = $rx.Match($t)
        if (-not $m.Success) { continue }
        $g = $m.Groups
        try {
            $y = [int]$g['y'].Value
            if ($g['mon'].Success) {
                $key = $g['mon'].Value.Substring(0, 3).ToLowerInvariant()
                if (-not $script:MonthMap.ContainsKey($key)) { return $null }
                $mo = [int]$script:MonthMap[$key]
            }
            else {
                $mo = [int]$g['mo'].Value
            }
            $d = [int]$g['d'].Value
            # 年が先頭の書式 (2026-13-02) まで日と月を入れ替えると、別の日付になる
            if ($mo -gt 12 -and $d -le 12 -and $t -notmatch '^\d{4}[^\d]') { $tmp = $mo; $mo = $d; $d = $tmp }
            $h = 0; $mi = 0; $s = 0
            if ($g['h'].Success) { $h = [int]$g['h'].Value; $mi = [int]$g['mi'].Value }
            if ($g['s'].Success) { $s = [int]$g['s'].Value }
            if ($g['ap'].Success) {
                if ($h -lt 1 -or $h -gt 12) { return $null }
                if ($h -eq 12) { $h = 0 }
                if ($g['ap'].Value.ToUpperInvariant() -eq 'PM') { $h += 12 }
            }
            if ($y -lt 1971 -or $y -gt 2200) { return $null }
            if ($h -eq 24 -and $mi -eq 0 -and $s -eq 0) {
                $dt = [datetime]::new($y, $mo, $d).AddDays(1)
            }
            else {
                $dt = [datetime]::new($y, $mo, $d, $h, $mi, $s)
            }
            if ($g['f'].Success) {
                # 0.1234567 秒を double 経由で ticks にすると 1 tick ずれることがある
                $frac = $g['f'].Value
                if ($frac.Length -gt 7) { $frac = $frac.Substring(0, 7) }
                $dt = $dt.AddTicks([long]$frac.PadRight(7, '0'))
            }
        }
        catch {
            continue
        }
        $hasZone = $false
        $offset = 0
        if ($g['z'].Success) {
            $hasZone = $true
            $om = $script:RxOffset.Match($g['z'].Value)
            if ($om.Success) {
                $offset = [int]$om.Groups['oh'].Value * 60
                $minutes = [int]$om.Groups['om'].Value
                $offset += $minutes
                if ($minutes -ge 60 -or $offset -gt 840) { return $null }
                if ($om.Groups['sign'].Value -eq '-') { $offset = -$offset }
            }
        }
        return (Convert-ToDisplayTime -ClockTime $dt -HasZone $hasZone -OffsetMinutes $offset)
    }
    return $null
}

# ISO 形式などは一括で高速解析し、それ以外は個別の書式に従う。
function ConvertTo-CwDateTimeBulk {
    param([System.Collections.Generic.List[string]]$Texts, [bool]$Epoch)
    $result = [object[]]::new($Texts.Count)
    $inv = $script:Inv
    $styles = [System.Globalization.DateTimeStyles]::AllowWhiteSpaces
    $local = [System.TimeZoneInfo]::Local
    $unspec = [System.DateTimeKind]::Unspecified
    for ($i = 0; $i -lt $Texts.Count; $i++) {
        $s = $Texts[$i]
        if ([string]::IsNullOrWhiteSpace($s)) { continue }
        if ($Epoch) { $result[$i] = ConvertFrom-CwEpoch $s; continue }
        $m = $script:RxFastTime.Match($s)
        if ($m.Success) {
            if ($m.Groups['zone'].Success) {
                $dto = [System.DateTimeOffset]::MinValue
                if ([System.DateTimeOffset]::TryParse($s, $inv, $styles, [ref]$dto) -and $dto.Year -ge 1971 -and $dto.Year -le 2200) {
                    $script:SeenZoned = $true
                    if ($TimeZone -eq 'Local') { $result[$i] = [datetime]::SpecifyKind([System.TimeZoneInfo]::ConvertTimeFromUtc($dto.UtcDateTime, $local), $unspec) }
                    elseif ($TimeZone -eq 'UTC') { $result[$i] = [datetime]::SpecifyKind($dto.UtcDateTime, $unspec) }
                    else { $result[$i] = $dto.DateTime }
                    continue
                }
            }
            else {
                $dt = [datetime]::MinValue
                if ([datetime]::TryParse($s, $inv, $styles, [ref]$dt) -and $dt.Year -ge 1971 -and $dt.Year -le 2200) {
                    $script:SeenNaive = $true
                    if ($AssumeUtc -and $TimeZone -eq 'Local') {
                        $dt = [datetime]::SpecifyKind([System.TimeZoneInfo]::ConvertTimeFromUtc([datetime]::SpecifyKind($dt, [System.DateTimeKind]::Utc), $local), $unspec)
                    }
                    $result[$i] = $dt
                    continue
                }
            }
        }
        $result[$i] = ConvertTo-CwDateTime $s
    }
    return , $result
}

# エポック秒 / ミリ秒 (UTC) → 時刻 (解析できなければ $null)
function ConvertFrom-CwEpoch {
    param([string]$Text)
    if ($null -eq $Text) { return $null }
    $m = $script:RxEpoch.Match($Text.Trim())
    if (-not $m.Success) { return $null }
    try {
        $epoch = [datetime]::new(1970, 1, 1, 0, 0, 0)
        if ($m.Groups['ms'].Success) { $dt = $epoch.AddMilliseconds([double]$m.Groups['ms'].Value) }
        else { $dt = $epoch.AddSeconds([double]::Parse($Text.Trim(), $script:Inv)) }
        if ($dt.Year -lt 2000 -or $dt.Year -gt 2100) { return $null }
        return (Convert-ToDisplayTime -ClockTime $dt -HasZone $true -OffsetMinutes 0)
    }
    catch {
        return $null
    }
}

# =====================================================================================
#  CSV → データセット (系列の集合) への変換
# =====================================================================================

$script:RxMissingValue = [regex]::new('^(?:-|N/?A|NaN|null|#N/A)$', $rxOpt)
$script:RxUnitHeader = [regex]::new('^(unit|units|単位)$', $rxOpt)
$script:RxUnitValue = [regex]::new('^(seconds|microseconds|milliseconds|bytes|kilobytes|megabytes|gigabytes|terabytes|bits|kilobits|megabits|gigabits|terabits|percent|count|none|(bytes|kilobytes|megabytes|gigabytes|terabytes|bits|kilobits|megabits|gigabits|terabits|count)/second)$', $rxOpt)

function Get-Cell {
    param([string[]]$Row, [int]$Index)
    if ($Index -lt $Row.Length) { return $Row[$Index] }
    return ''
}

function New-SeriesBuilder {
    param([string]$Label, [string]$Unit)
    return [pscustomobject]@{
        Label  = $Label
        Unit   = $Unit
        Times  = New-Object 'System.Collections.Generic.List[datetime]'
        Values = New-Object 'System.Collections.Generic.List[double]'
    }
}

# 系列の時刻を昇順に整列し、重複時刻を除去して統計値を計算
function Complete-Series {
    param($Builder, [ref]$DuplicateCount)
    $times = $Builder.Times.ToArray()
    $values = $Builder.Values.ToArray()
    $unique = New-Object 'System.Collections.Generic.HashSet[datetime]' -ArgumentList (, $times)
    if ($unique.Count -ne $times.Length) {
        # 同じ時刻が複数ある場合は後の値を採用。キー配列と値配列を別々に
        # コピーすると対応が崩れる実装があるため、組のまま取り出す
        $map = New-Object 'System.Collections.Generic.Dictionary[datetime,double]'
        for ($i = 0; $i -lt $times.Length; $i++) {
            if ($map.ContainsKey($times[$i])) { $DuplicateCount.Value++ }
            $map[$times[$i]] = $values[$i]
        }
        $times = New-Object 'datetime[]' $map.Count
        $values = New-Object 'double[]' $map.Count
        $i = 0
        foreach ($key in $map.Keys) {
            $times[$i] = $key
            $values[$i] = $map[$key]
            $i++
        }
    }
    [Array]::Sort($times, $values)

    $n = $values.Length
    $min = $null; $max = $null; $sum = $null; $avg = $null; $last = $null; $first = $null; $lastT = $null
    $isInt = $true
    $maxAbs = 0.0
    if ($n -gt 0) {
        $min = [System.Linq.Enumerable]::Min($values)
        $max = [System.Linq.Enumerable]::Max($values)
        $sum = [System.Linq.Enumerable]::Sum($values)
        $avg = $sum / $n
        $last = $values[$n - 1]
        $first = $times[0]
        $lastT = $times[$n - 1]
        $maxAbs = [Math]::Max([Math]::Abs($min), [Math]::Abs($max))
        if ($maxAbs -gt 1e15) { $isInt = $false }
        else {
            foreach ($v in $values) { if ($v -ne [Math]::Truncate($v)) { $isInt = $false; break } }
        }
    }
    $period = Get-CwPeriodSeconds -Times $times
    $hasSec = ($period -gt 0 -and $period % 60 -ne 0)
    if (-not $hasSec) {
        foreach ($t in $times) {
            if ($t.Second -ne 0 -or $t.Millisecond -ne 0) { $hasSec = $true; break }
        }
    }
    return [pscustomobject]@{
        Label      = $Builder.Label
        Unit       = $Builder.Unit
        Times      = $times
        Values     = $values
        Count      = $n
        Min        = $min
        Max        = $max
        Sum        = $sum
        Avg        = $avg
        Last       = $last
        FirstTime  = $first
        LastTime   = $lastT
        Period     = $period
        IsInteger  = ($n -gt 0 -and $isInt)
        MaxAbs     = $maxAbs
        HasSeconds = $hasSec
    }
}

# データ点の間隔 (秒) を推定する。
# 最大公約数は、観測された間隔のどれとも一致しない小さい値 (900 秒と 1500 秒から 300 秒) に
# なり、すべての点を孤立点にしてしまう。2 回以上現れる最小の間隔を期間とし、
# それが中央値の 1/10 未満ならノイズとみなして中央値を使う
function Get-CwPeriodSeconds {
    param([datetime[]]$Times)
    if ($null -eq $Times -or $Times.Length -lt 2) { return 0.0 }
    $freq = New-Object 'System.Collections.Generic.Dictionary[long,int]'
    $cnt = 0
    for ($i = 1; $i -lt $Times.Length; $i++) {
        $d = [long][Math]::Round(($Times[$i] - $Times[$i - 1]).TotalSeconds)
        if ($d -le 0) { continue }
        $cnt++
        if ($freq.ContainsKey($d)) { $freq[$d]++ } else { $freq[$d] = 1 }
    }
    if ($cnt -eq 0) { return 0.0 }
    # 間隔の種類だけを並べ、累積件数で下側の中央値を求める。
    if ($freq.Count -eq 1) { return [double]@($freq.Keys)[0] }
    $keys = [long[]]@($freq.Keys)
    [Array]::Sort($keys)
    $repeatedMin = [long]0
    $median = [long]0
    $total = 0
    foreach ($key in $keys) {
        if ($freq[$key] -ge 2 -and $repeatedMin -eq 0) { $repeatedMin = $key }
        $total += $freq[$key]
        if ($median -eq 0 -and $total * 2 -ge $cnt) { $median = $key }
    }
    if ($repeatedMin -eq 0 -or ($repeatedMin * 10) -lt $median) { return [double]$median }
    return [double]$repeatedMin
}

function Get-LocalOffsetText {
    $off = [System.TimeZoneInfo]::Local.GetUtcOffset([datetime]::Now)
    $sign = '+'
    if ($off.Ticks -lt 0) { $sign = '-'; $off = $off.Negate() }
    return ('UTC{0}{1:00}:{2:00}' -f $sign, [int][Math]::Floor($off.TotalHours), $off.Minutes)
}

function Get-TimeZoneLabel {
    if ($script:SeenZoned -and $script:SeenNaive -and -not $AssumeUtc -and $TimeZone -ne 'AsIs') {
        Write-Warn ('{0}: タイムゾーンの有無が混在しています。情報のない時刻は変換していません。' -f $script:CurrentFileName)
        return ($TimeZone + ' (タイムゾーン情報なしの行は変換なし)')
    }
    if ($script:SeenZoned -or ($AssumeUtc -and $script:SeenNaive)) {
        switch ($TimeZone) {
            'Local' { return ((Get-LocalOffsetText) + ' (PC のローカル時刻)') }
            'UTC'   { return 'UTC' }
            default { return 'CSV に記載の時刻のまま' }
        }
    }
    return 'CSV に記載の時刻のまま (タイムゾーン情報なし)'
}

function Read-CwCsv {
    param([System.IO.FileInfo]$File)

    $content = Read-TextFileAutoEncoding -Path $File.FullName
    $text = $content.Text
    if ([string]::IsNullOrWhiteSpace($text)) { throw 'ファイルが空です。' }
    $delim = Get-CsvDelimiter -Text $text
    $rows = ConvertFrom-CsvTextRows -Text $text -Delimiter $delim
    $cult = Get-CwNumberCulture -Rows $rows
    $style = [System.Globalization.NumberStyles]'Float, AllowThousands'
    if ($rows.Count -lt 2) { throw 'データ行がありません (2 行未満)。' }

    $maxCols = 0
    foreach ($r in $rows) { if ($r.Length -gt $maxCols) { $maxCols = $r.Length } }

    # ---- 時刻軸の検出: 時刻が縦 (列) に並ぶか、横 (見出し行) に並ぶかを先頭部分から判定 ----
    $sampleRows = [Math]::Min($rows.Count, 60)
    $scanCols = [Math]::Min($maxCols, 12)
    $vScore = New-Object 'int[]' $scanCols
    for ($r = 0; $r -lt $sampleRows; $r++) {
        $row = $rows[$r]
        $lim = [Math]::Min($row.Length, $scanCols)
        for ($c = 0; $c -lt $lim; $c++) {
            if ($null -ne (ConvertTo-CwDateTime $row[$c])) { $vScore[$c]++ }
        }
    }
    $hRows = [Math]::Min($rows.Count, 15)
    $hScore = New-Object 'int[]' $hRows
    for ($r = 0; $r -lt $hRows; $r++) {
        $row = $rows[$r]
        $lim = [Math]::Min($row.Length, 200)
        for ($c = 1; $c -lt $lim; $c++) {
            if ($null -ne (ConvertTo-CwDateTime $row[$c])) { $hScore[$r]++ }
        }
    }
    $bestCol = -1; $vBest = 0
    for ($c = 0; $c -lt $scanCols; $c++) { if ($vScore[$c] -gt $vBest) { $vBest = $vScore[$c]; $bestCol = $c } }
    $bestRow = -1; $hBest = 0
    for ($r = 0; $r -lt $hRows; $r++) { if ($hScore[$r] -gt $hBest) { $hBest = $hScore[$r]; $bestRow = $r } }

    $useEpoch = $false
    $labelHeader = '^(?:label|ラベル|系列名?|metric(?:name)?|メトリクス名?|id|name|名前)$'
    $timeHeader = '^(?:timestamp|time|datetime|epoch|日時|時刻)(?:\s*\(.*\))?$'
    # 横方向の時刻が 1 件だけなら、先頭列の見出しでも向きを確認する。
    $singleHeader = ($hBest -eq 1 -and $vBest -eq 1 -and $bestRow -lt $rows.Count - 1 -and
        ($rows[$bestRow][0] -match $labelHeader -or $rows[$bestRow][0] -eq ''))
    if (($hBest -ge 2 -and $hBest -gt $vBest) -or $singleHeader) {
        $orientation = 'Horizontal'
    }
    elseif ($vBest -ge 1) {
        $orientation = 'Vertical'
    }
    else {
        # 大きなメトリクス値もエポック秒に見えるため、明示された時刻列を優先する。
        $useEpoch = $true
        $epochHeader = $false
        $eBest = 0
        for ($c = 0; $c -lt $scanCols; $c++) {
            $cnt = 0
            $named = $false
            for ($r = 0; $r -lt $sampleRows; $r++) {
                if ($c -ge $rows[$r].Length) { continue }
                $cell = $rows[$r][$c]
                if ($cnt -eq 0 -and $cell -match $timeHeader) { $named = $true }
                if ($script:RxEpoch.IsMatch($cell) -and $null -ne (ConvertFrom-CwEpoch $cell)) { $cnt++ }
            }
            if ($named -and $cnt -gt 0) { $epochHeader = $true; $bestCol = $c; break }
            if ($cnt -gt $eBest) { $eBest = $cnt; $bestCol = $c }
        }
        if (-not $epochHeader) {
            for ($r = 0; $r -lt $hRows -and $r -lt $rows.Count - 1; $r++) {
                $row = $rows[$r]
                if ($row[0] -notmatch $labelHeader -and $row[0] -ne '') { continue }
                for ($c = 1; $c -lt $row.Length; $c++) {
                    if ($script:RxEpoch.IsMatch($row[$c]) -and $null -ne (ConvertFrom-CwEpoch $row[$c])) {
                        $bestRow = $r
                        break
                    }
                }
                if ($bestRow -ge 0) { break }
            }
        }
        if ($bestRow -ge 0) { $orientation = 'Horizontal' }
        elseif ($epochHeader -or ($eBest -ge 2 -and $eBest -ge [Math]::Floor(($sampleRows - 1) * 0.5))) {
            $orientation = 'Vertical'
        }
        else {
            throw '時刻の列 (または見出し行) を検出できませんでした。CloudWatch からダウンロードした CSV か確認してください。'
        }
    }
    # 判定用の解析で立ったフラグをリセット
    $script:SeenZoned = $false
    $script:SeenNaive = $false

    $meta = New-Object 'System.Collections.Generic.List[string]'
    $builders = New-Object 'System.Collections.Generic.List[object]'
    $unit = $null
    $skippedRows = 0
    $invalidValues = 0
    $axisTimes = $null
    $layoutText = ''

    if ($orientation -eq 'Vertical') {
        # ---------- 時刻が縦方向 (1 行 = 1 時刻) ----------
        $tc = $bestCol
        $dataIdx = New-Object 'System.Collections.Generic.List[int]'
        $dataTimes = New-Object 'System.Collections.Generic.List[datetime]'
        $firstData = -1
        $cells = New-Object 'System.Collections.Generic.List[string]' ($rows.Count)
        foreach ($row in $rows) { if ($tc -lt $row.Length) { $cells.Add($row[$tc]) } else { $cells.Add('') } }
        $parsedTimes = ConvertTo-CwDateTimeBulk -Texts $cells -Epoch $useEpoch
        for ($r = 0; $r -lt $rows.Count; $r++) {
            $t = $parsedTimes[$r]
            if ($null -eq $t) {
                if ($firstData -ge 0) { $skippedRows++ }
                continue
            }
            if ($firstData -lt 0) { $firstData = $r }
            $dataIdx.Add($r)
            $dataTimes.Add($t)
        }
        if ($firstData -lt 0) { throw '有効な時刻の行がありません。' }
        $headerIdx = $firstData - 1
        # 見出し直後の不正な日時を、その次のデータ行の見出しにしない。
        for ($r = $headerIdx; $r -ge 0; $r--) {
            if ($cells[$r] -match $timeHeader) {
                $skippedRows += $headerIdx - $r
                $headerIdx = $r
                break
            }
        }
        if ($headerIdx -ge 0) { $header = $rows[$headerIdx] } else { $header = [string[]]@() }
        for ($r = 0; $r -lt $headerIdx; $r++) { $meta.Add((($rows[$r] | Where-Object { $_ -ne '' }) -join ' ')) }

        # 列の種類を判定 (数値列 / ラベル列 / 単位列)
        $numCount = New-Object 'int[]' $maxCols
        $txtCount = New-Object 'int[]' $maxCols
        $seenZoned = $script:SeenZoned
        $seenNaive = $script:SeenNaive
        $timeCount = New-Object 'int[]' $maxCols
        $distinct = @{}
        $sampleN = [Math]::Min($dataIdx.Count, 500)
        for ($i = 0; $i -lt $sampleN; $i++) {
            $row = $rows[$dataIdx[$i]]
            for ($c = 0; $c -lt $row.Length; $c++) {
                if ($c -eq $tc) { continue }
                $s = $row[$c]
                if ($s.Length -eq 0 -or $script:RxMissingValue.IsMatch($s)) { continue }
                # 多系列ではここだけで数万回に達するため、数値の判定はループ内で行う。
                $number = $s
                if ($s.EndsWith('%')) { $number = $s.Substring(0, $s.Length - 1).TrimEnd() }
                $v = 0.0
                if ([double]::TryParse($number, $style, $cult, [ref]$v) -and -not [double]::IsNaN($v) -and -not [double]::IsInfinity($v)) {
                    $numCount[$c]++
                    continue
                }
                $txtCount[$c]++
                if ($null -ne (ConvertTo-CwDateTime $s)) { $timeCount[$c]++ }
                if (-not $distinct.ContainsKey($c)) { $distinct[$c] = New-Object 'System.Collections.Generic.HashSet[string]' }
                [void]$distinct[$c].Add($s)
            }
        }
        # 判定用の他の列が時刻の表示に影響しないよう、時刻列全体の状態を復元する。
        $script:SeenZoned = $seenZoned
        $script:SeenNaive = $seenNaive

        $unitCol = -1
        $numCols = New-Object 'System.Collections.Generic.List[int]'
        $labelCols = New-Object 'System.Collections.Generic.List[int]'
        for ($c = 0; $c -lt $maxCols; $c++) {
            if ($c -eq $tc) { continue }
            $hName = (Get-Cell $header $c).Trim()
            $n = $numCount[$c]; $x = $txtCount[$c]
            if ($script:RxUnitHeader.IsMatch($hName)) {
                $unitCol = $c
                continue
            }
            # Label が数値や単位名の場合も、値の列とは区別する。
            if ($hName -match $labelHeader -and ($x -gt 0 -or ($maxCols -ge 3 -and $header -match '^(?:value|値)$'))) {
                $labelCols.Add($c)
                continue
            }
            if ($n -eq 0 -and $x -eq 0) {
                # 全て空欄の列: 見出しがあればデータ無しの系列として扱う
                if ($hName.Length -gt 0) { $numCols.Add($c) }
                continue
            }
            if ($n -ge $x -or ($n -gt 0 -and $hName -match '^(?:value|値)$')) { $numCols.Add($c); continue }
            if ($timeCount[$c] -ge $x * 0.8) { continue }   # 2 つ目の時刻列 (終了時刻など) は無視
            if ($distinct[$c].Count -eq 1 -and $script:RxUnitValue.IsMatch(@($distinct[$c])[0])) {
                $unitCol = $c
                continue
            }
            $labelCols.Add($c)
        }
        if ($numCols.Count -eq 0) { throw '数値の列が見つかりませんでした。' }

        $mixedUnits = $false
        if ($unitCol -ge 0) {
            foreach ($index in $dataIdx) {
                $row = $rows[$index]
                if ($unitCol -ge $row.Length -or $row[$unitCol].Length -eq 0) { continue }
                if ($null -eq $unit) { $unit = $row[$unitCol] }
                elseif ($unit -cne $row[$unitCol]) { $mixedUnits = $true; $unit = $null; break }
            }
        }

        if ($labelCols.Count -gt 0 -or $mixedUnits) {
            # ---- 縦持ち形式 (時刻, ラベル, 値) ----
            $layoutText = '縦持ち形式 (時刻・ラベル・値)'
            # 先頭 500 行で同じ値でも、後半に別のディメンションが現れる場合がある。
            $keyCols = [System.Collections.Generic.List[int]]::new()
            foreach ($c in $labelCols) {
                $first = Get-Cell $rows[$dataIdx[0]] $c
                foreach ($index in $dataIdx) {
                    $row = $rows[$index]
                    if ($c -ge $row.Length) { $candidate = '' } else { $candidate = $row[$c] }
                    if ($candidate -cne $first) { $keyCols.Add($c); break }
                }
            }
            if ($keyCols.Count -eq 0) { $keyCols.AddRange($labelCols) }
            if ($mixedUnits) { $keyCols.Add($unitCol) }

            # キーと表示名を分離する。大文字小文字や空欄の位置、同名の値列も区別する。
            $map = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
            $parts = [string[]]::new($keyCols.Count)
            for ($i = 0; $i -lt $dataIdx.Count; $i++) {
                $row = $rows[$dataIdx[$i]]
                for ($k = 0; $k -lt $keyCols.Count; $k++) {
                    $c = $keyCols[$k]
                    if ($c -lt $row.Length) { $parts[$k] = $row[$c] } else { $parts[$k] = '' }
                }
                $key = $parts -join [char]0
                foreach ($nc in $numCols) {
                    if ($nc -ge $row.Length) { continue }
                    $s = $row[$nc]
                    if ($s.Length -eq 0) { continue }
                    if ($s.EndsWith('%')) { $s = $s.Substring(0, $s.Length - 1).TrimEnd() }
                    $v = 0.0
                    if (-not [double]::TryParse($s, $style, $cult, [ref]$v) -or [double]::IsNaN($v) -or [double]::IsInfinity($v)) {
                        if (-not $script:RxMissingValue.IsMatch($s)) { $invalidValues++ }
                        continue
                    }
                    $id = [string]$nc + ':' + $key
                    $b = $null
                    if (-not $map.TryGetValue($id, [ref]$b)) {
                        $label = ($parts -join ' ').Trim()
                        if ($numCols.Count -gt 1 -or $labelCols.Count -eq 0) {
                            $hn = (Get-Cell $header $nc).Trim()
                            if ($hn.Length -eq 0) { $hn = '値' + ($numCols.IndexOf($nc) + 1) }
                            $label = ($label + ' ' + $hn).Trim()
                        }
                        if ($label.Length -eq 0) { $label = '値' }
                        $seriesUnit = $unit
                        if ($mixedUnits) { $seriesUnit = $parts[-1] }
                        $b = New-SeriesBuilder -Label $label -Unit $seriesUnit
                        $map.Add($id, $b)
                        $builders.Add($b)
                    }
                    $b.Times.Add($dataTimes[$i])
                    $b.Values.Add($v)
                }
            }
        }
        else {
            # ---- 時刻 + 系列ごとの列 (横持ち) ----
            $layoutText = '時刻が縦方向 (1 行 = 1 時刻、1 列 = 1 系列)'
            $axisTimes = $dataTimes
            $no = 0
            foreach ($nc in $numCols) {
                $no++
                $label = (Get-Cell $header $nc).Trim()
                if ($label.Length -eq 0) { $label = '系列' + $no }
                $b = New-SeriesBuilder -Label $label -Unit $unit
                for ($i = 0; $i -lt $dataIdx.Count; $i++) {
                    $row = $rows[$dataIdx[$i]]
                    if ($nc -ge $row.Length) { continue }
                    $s = $row[$nc]
                    if ($s.Length -eq 0) { continue }
                    $v = 0.0
                    if ($s.EndsWith('%')) { $s = $s.Substring(0, $s.Length - 1).TrimEnd() }
                    if ([double]::TryParse($s, $style, $cult, [ref]$v) -and -not [double]::IsNaN($v) -and -not [double]::IsInfinity($v)) {
                        $b.Times.Add($dataTimes[$i])
                        $b.Values.Add($v)
                    }
                    elseif (-not $script:RxMissingValue.IsMatch($s)) { $invalidValues++ }
                }
                $builders.Add($b)
            }
        }
    }
    else {
        # ---------- 時刻が横方向 (見出し行に時刻、1 行 = 1 系列) ----------
        $layoutText = '時刻が横方向 (見出し行に時刻、1 行 = 1 系列)'
        $hr = $bestRow
        $hdr = $rows[$hr]
        $timeCols = New-Object 'System.Collections.Generic.List[int]'
        $colTimes = New-Object 'System.Collections.Generic.List[datetime]'
        $hdrCells = New-Object 'System.Collections.Generic.List[string]' ($hdr.Length)
        foreach ($h in $hdr) { $hdrCells.Add($h) }
        $parsedHdr = ConvertTo-CwDateTimeBulk -Texts $hdrCells -Epoch $useEpoch
        for ($c = 0; $c -lt $hdr.Length; $c++) {
            $t = $parsedHdr[$c]
            if ($null -ne $t) { $timeCols.Add($c); $colTimes.Add($t) }
        }
        $axisTimes = $colTimes
        $firstTimeCol = $timeCols[0]
        $labelIdx = New-Object 'System.Collections.Generic.List[int]'
        $unitIdx = -1
        for ($c = 0; $c -lt $firstTimeCol; $c++) {
            if ($script:RxUnitHeader.IsMatch($hdr[$c].Trim())) { $unitIdx = $c } else { $labelIdx.Add($c) }
        }
        for ($r = 0; $r -lt $hr; $r++) { $meta.Add((($rows[$r] | Where-Object { $_ -ne '' }) -join ' ')) }
        for ($r = $hr + 1; $r -lt $rows.Count; $r++) {
            $row = $rows[$r]
            $parts = New-Object 'System.Collections.Generic.List[string]'
            foreach ($c in $labelIdx) { $s = Get-Cell $row $c; if ($s.Length -gt 0) { $parts.Add($s) } }
            $label = ($parts -join ' ').Trim()
            $seriesUnit = ''
            if ($unitIdx -ge 0) { $seriesUnit = Get-Cell $row $unitIdx }
            if ($script:RxUnitHeader.IsMatch($label)) {
                # 単位だけの行
                if ($null -eq $unit) { $unit = Get-Cell $row $firstTimeCol }
                continue
            }
            $b = New-SeriesBuilder -Label $label -Unit $seriesUnit
            for ($k = 0; $k -lt $timeCols.Count; $k++) {
                $c = $timeCols[$k]
                if ($c -ge $row.Length) { continue }
                $s = $row[$c]
                if ($s.Length -eq 0) { continue }
                if ($s.EndsWith('%')) { $s = $s.Substring(0, $s.Length - 1).TrimEnd() }
                $v = 0.0
                if ([double]::TryParse($s, $style, $cult, [ref]$v) -and -not [double]::IsNaN($v) -and -not [double]::IsInfinity($v)) {
                    $b.Times.Add($colTimes[$k])
                    $b.Values.Add($v)
                }
                elseif (-not $script:RxMissingValue.IsMatch($s)) { $invalidValues++ }
            }
            if ($label.Length -eq 0) {
                if ($b.Times.Count -eq 0) { continue }
                $b.Label = '系列' + ($builders.Count + 1)
            }
            $builders.Add($b)
        }
    }

    # 複数単位のグラフに最初の系列の単位を付けると、他の系列の意味が変わってしまう。
    $units = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($b in $builders) {
        if (-not $b.Unit -and $unit) { $b.Unit = $unit }
        [void]$units.Add($b.Unit)
    }
    if ($units.Count -eq 1) { $unit = $builders[0].Unit }
    if ($units.Count -gt 1) {
        $unit = $null
        Write-Warn ('{0}: 単位が混在するため Y 軸の単位を省略しました。系列ごとの単位は一覧で確認できます。' -f $File.Name)
    }
    if ($builders.Count -eq 0) { throw '系列が見つかりませんでした。' }
    if ($invalidValues -gt 0) { Write-Warn ('{0}: 数値として解析できない値を {1} 件スキップしました。' -f $File.Name, $invalidValues) }
    if ($skippedRows -gt 0) { Write-Warn ('{0}: 時刻を解析できない行を {1} 行スキップしました。' -f $File.Name, $skippedRows) }

    # 系列の確定
    $series = New-Object 'System.Collections.Generic.List[object]'
    $dup = 0
    foreach ($b in $builders) { $series.Add((Complete-Series -Builder $b -DuplicateCount ([ref]$dup))) }
    if ($dup -gt 0) { Write-Warn ('{0}: 同じ時刻のデータが {1} 件重複していたため、後の値を採用しました。' -f $File.Name, $dup) }

    # 単一系列では、値が空欄の時刻も間隔の根拠になる。複数系列は期間が異なり得る。
    if ($series.Count -eq 1 -and $null -ne $axisTimes -and $axisTimes.Count -gt $series[0].Count) {
        $allTimes = $axisTimes.ToArray()
        [Array]::Sort($allTimes)
        $interval = Get-CwPeriodSeconds -Times $allTimes
        if ($interval -gt 0 -and ($series[0].Period -eq 0 -or $interval -lt $series[0].Period)) {
            $series[0].Period = $interval
        }
    }
    $withData = @($series | Where-Object { $_.Count -gt 0 })
    if ($withData.Count -eq 0) { throw '数値データがありません。' }
    foreach ($s in $series) { if ($s.Count -eq 0) { Write-Warn ('{0}: 系列「{1}」にはデータがありません。' -f $File.Name, $s.Label) } }

    $start = $withData[0].FirstTime
    $end = $withData[0].LastTime
    $period = 0.0
    $hasSeconds = $false
    foreach ($s in $withData) {
        if ($s.FirstTime -lt $start) { $start = $s.FirstTime }
        if ($s.LastTime -gt $end) { $end = $s.LastTime }
        if ($s.Period -gt 0 -and ($period -eq 0 -or $s.Period -lt $period)) { $period = $s.Period }
        if ($s.HasSeconds) { $hasSeconds = $true }
    }

    # 表題: ファイル名 (先頭の並び順用番号「01_」などは除く)
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($File.Name)
    $title = ($baseName -replace '^\d+[_\-\s\.]+', '').Trim()
    if ($title.Length -eq 0) { $title = $baseName }

    return [pscustomobject]@{
        File      = $File
        Title     = $title
        Layout    = $layoutText
        Encoding  = $content.Encoding
        Delimiter = $(switch ($delim) { "`t" { 'タブ' } ';' { 'セミコロン' } default { 'カンマ' } })
        Series    = $series
        Unit      = $unit
        Meta      = $meta
        TzLabel   = (Get-TimeZoneLabel)
        Period    = [double]$period
        Start     = [datetime]$start
        End       = [datetime]$end
        HasSeconds = $hasSeconds
    }
}

# =====================================================================================
#  軸の目盛計算 (CloudWatch のグラフと同様に「きりの良い」目盛にする)
# =====================================================================================

# D3.js の tickIncrement と同じ考え方で目盛間隔 (1, 2, 5 × 10^n) を求める
function Get-TickIncrement {
    param([double]$Start, [double]$Stop, [int]$Count)
    $span = $Stop - $Start
    if ($span -le 0 -or [double]::IsNaN($span) -or [double]::IsInfinity($span)) { return 1.0 }
    $step0 = $span / [Math]::Max(1, $Count)
    if ($step0 -le 0 -or [double]::IsNaN($step0) -or [double]::IsInfinity($step0)) { return 1.0 }
    $log = [Math]::Log10($step0)
    if ([double]::IsNaN($log) -or [double]::IsInfinity($log)) { return $step0 }
    # Log10(1000) が 2.999999999 になると間隔が 10 倍ずれる
    $power = [Math]::Floor($log + 1e-12)
    $base = [Math]::Pow(10, $power)
    if ($base -le 0 -or [double]::IsInfinity($base) -or [double]::IsNaN($base)) { return $step0 }
    $err = $step0 / $base
    if ($err -ge 10) { $err /= 10.0; $base *= 10.0 }
    $factor = 1.0
    if ($err -ge 7.0710678118654755) { $factor = 10 }
    elseif ($err -ge 3.1622776601683795) { $factor = 5 }
    elseif ($err -ge 1.4142135623730951) { $factor = 2 }
    $step = $factor * $base
    if ($step -le 0 -or [double]::IsNaN($step) -or [double]::IsInfinity($step)) { return $step0 }
    return $step
}

function Get-RoundedScaleValue {
    param([double]$Value, [double]$Step)
    if ($Step -le 0 -or [double]::IsNaN($Step) -or [double]::IsInfinity($Step)) { return $Value }
    $log = [Math]::Log10($Step)
    if ([double]::IsNaN($log) -or [double]::IsInfinity($log)) { return $Value }
    if ($log -lt -15) { return $Value }
    $dec = [int][Math]::Max(0.0, [Math]::Min(15.0, 3.0 - [Math]::Floor($log + 1e-12)))
    return [Math]::Round($Value, $dec, [System.MidpointRounding]::AwayFromZero)
}

# Y 軸: データの最小～最大を「きりの良い」範囲に広げる (D3 の scale.nice() 相当)。
# 自動の端はデータより内側に丸めない
function Get-ValueAxisSpec {
    param([double]$Min, [double]$Max, [int]$Ticks)
    $fixMin = $null -ne $YAxisMin
    $fixMax = $null -ne $YAxisMax
    if ($fixMin) { $Min = [double]$YAxisMin }
    if ($fixMax) { $Max = [double]$YAxisMax }
    if ($fixMin -and $fixMax -and $Min -gt $Max) {
        $swap = $Min
        $Min = $Max
        $Max = $swap
        if (-not $script:YAxisSwapped) {
            $script:YAxisSwapped = $true
            Write-Warn 'YAxisMin が YAxisMax より大きいため、入れ替えて使用します。'
        }
    }
    $dataMin = $Min
    $dataMax = $Max
    if ($Max -le $Min) {
        $basis = $(if ($fixMin) { $Min } else { $Max })
        $pad = [Math]::Abs($basis) * 0.1
        if ($pad -eq 0 -or [double]::IsNaN($pad)) { $pad = 1 }
        if ($fixMax -and -not $fixMin) { $Min = $Max - $pad }
        elseif ($fixMin -and -not $fixMax) { $Max = $Min + $pad }
        elseif (-not $fixMin -and -not $fixMax) {
            if ($Min -eq 0) { $Max = 1 } else { $Min -= $pad; $Max += $pad }
        }
        else { $Max = $Min + $pad }
    }
    if ($Ticks -lt 2) { $Ticks = 2 }
    $prestep = 0.0
    $step = 0.0
    for ($k = 0; $k -lt 10; $k++) {
        $step = Get-TickIncrement -Start $Min -Stop $Max -Count $Ticks
        if ($step -eq $prestep) { break }
        if (-not $fixMin) { $Min = [Math]::Floor($Min / $step + 1e-9) * $step }
        if (-not $fixMax) { $Max = [Math]::Ceiling($Max / $step - 1e-9) * $step }
        if ($Max -le $Min) { $Max = $Min + $step }
        $prestep = $step
    }
    if (-not $fixMin) { $Min = Get-RoundedScaleValue -Value $Min -Step $step }
    if (-not $fixMax) { $Max = Get-RoundedScaleValue -Value $Max -Step $step }
    $step = Get-RoundedScaleValue -Value $step -Step $step
    if ($step -le 0 -or [double]::IsNaN($step) -or [double]::IsInfinity($step)) {
        $step = [Math]::Max(1.0, [Math]::Abs($Max - $Min))
        if ($step -le 0) { $step = 1.0 }
    }
    if (-not $fixMin -and $Min -gt $dataMin) { $Min = Get-RoundedScaleValue -Value ($Min - $step) -Step $step }
    if (-not $fixMax -and $Max -lt $dataMax) { $Max = Get-RoundedScaleValue -Value ($Max + $step) -Step $step }
    if ($Max -le $Min) { $Max = $Min + $step }
    return @{ Min = $Min; Max = $Max; Step = $step }
}

# 軸の最小・最大を、現在の自動範囲と矛盾しない順で設定する
function Set-AxisMinMax {
    param($Axis, [double]$Min, [double]$Max)
    if ($Max -le $Min) { $Max = $Min + 1 }
    try { $Axis.MinimumScaleIsAuto = $true } catch { }
    try { $Axis.MaximumScaleIsAuto = $true } catch { }
    $applied = $false
    try {
        $Axis.MinimumScale = $Min
        $Axis.MaximumScale = $Max
        $applied = $true
    }
    catch { }
    if (-not $applied) {
        $Axis.MaximumScale = $Max
        $Axis.MinimumScale = $Min
    }
}

$script:TimeUnits = @(1, 2, 5, 10, 15, 30, 60, 120, 300, 600, 900, 1800, 3600, 7200, 10800, 21600, 43200,
    86400, 172800, 604800, 1209600, 2592000, 7776000, 15552000)

# X 軸 (時刻): 表示幅に収まる目盛間隔を選び、目盛が 00 分などの区切りに来るよう範囲を揃える
function Get-TimeAxisSpec {
    param([datetime]$Start, [datetime]$End, [double]$PlotWidth, [double]$Period)
    if (($End - $Start).TotalSeconds -lt 1) {
        $pad = [Math]::Max([double]$Period, 300.0)
        $Start = $Start.AddSeconds(-$pad)
        $End = $End.AddSeconds($pad)
    }
    $multiYear = $Start.Year -ne $End.Year
    $crossDay = $Start.Date -ne $End.Date
    foreach ($u in $script:TimeUnits) {
        if ($u -lt 60) {
            if ($crossDay) { $fmt = 'mm/dd hh:mm:ss'; $w = 108 } else { $fmt = 'hh:mm:ss'; $w = 58 }
        }
        elseif ($u -lt 86400) {
            # 日をまたぐと hh:mm だけでは 22:00 と翌日 02:00 が区別できない
            if ($crossDay) { $fmt = 'mm/dd hh:mm'; $w = 82 } else { $fmt = 'hh:mm'; $w = 46 }
        }
        elseif ($multiYear) { $fmt = 'yyyy/mm/dd'; $w = 72 }
        else { $fmt = 'mm/dd'; $w = 44 }

        if ($u -lt 86400) {
            $sod = [Math]::Floor($Start.TimeOfDay.TotalSeconds / $u) * $u
            $aMin = $Start.Date.AddSeconds($sod)
        }
        else {
            $aMin = $Start.Date
        }
        $n = [Math]::Ceiling(($End - $aMin).TotalSeconds / $u - 1e-9)
        if ($n -lt 1) { $n = 1 }
        $maxTicks = [Math]::Max(2.0, [Math]::Floor($PlotWidth / $w))
        if ($n -le $maxTicks -or $u -eq $script:TimeUnits[$script:TimeUnits.Count - 1]) {
            $aMax = $aMin.AddSeconds($n * $u)
            return @{ Min = $aMin.ToOADate(); Max = $aMax.ToOADate(); Unit = $u / 86400.0; Format = $fmt }
        }
    }
}

# 数値の表示形式 (統計表用)。日本語版 Excel はセルの NumberFormat に "General" を受け付けない
function Get-ValueNumberFormat {
    param($Series, [switch]$ForAverage)
    if ($Series.IsInteger) {
        # #,##0.0# は小数 2 桁で、227/8 = 28.375 が 28.38 と表示される
        if ($ForAverage) { return '#,##0.0###' } else { return '#,##0' }
    }
    $maxAbs = $Series.MaxAbs
    if ($maxAbs -ge 1000) { return '#,##0.0###' }
    if ($maxAbs -ge 1) { return '#,##0.0####' }
    if ($maxAbs -ge 0.001) { return '0.0#######' }
    return '0.00E+00'
}

# Y 軸は正負とも同じ単位 (k / M / G / T) にそろえる。条件付き書式は負の目盛に効かない
function Get-AxisNumberFormat {
    param([double]$Min, [double]$Max, [double]$Step)
    $maxAbs = [Math]::Max([Math]::Abs($Min), [Math]::Abs($Max))
    $commas = $null
    $suffix = $null
    if ($maxAbs -ge 1e15) { $commas = ',,,,,'; $suffix = 'P' }
    elseif ($maxAbs -ge 1e12) { $commas = ',,,,'; $suffix = 'T' }
    elseif ($maxAbs -ge 1e9) { $commas = ',,,'; $suffix = 'G' }
    elseif ($maxAbs -ge 1e6) { $commas = ',,'; $suffix = 'M' }
    elseif ($maxAbs -ge 1e3) { $commas = ','; $suffix = 'k' }
    # 値が大きく変動幅が小さいときも、隣り合う目盛が同じ表示にならない桁数を確保する。
    $scale = 1.0
    if ($commas) { $scale = [Math]::Pow(1000, $commas.Length) }
    $digits = 2
    if ($Step -gt 0) {
        $digits = [int][Math]::Min(14.0, [Math]::Max(2.0, [Math]::Ceiling([Math]::Log10($scale) - [Math]::Log10($Step) - 1e-12)))
    }
    if ($commas) {
        $fmt = '0.0' + ('#' * ($digits - 1)) + $commas + '"' + $suffix + '"'
        return ($fmt + ';-' + $fmt + ';0')
    }
    if ($maxAbs -ge 1) { return ('0.' + ('#' * $digits)) }
    if ($maxAbs -ge 0.01) { return ('0.0' + ('#' * [Math]::Max(3, $digits - 1))) }
    if ($maxAbs -gt 0) {
        if ($Step -gt 0) {
            $digits = [int][Math]::Min(14.0, [Math]::Max(2.0, [Math]::Ceiling([Math]::Log10($maxAbs) - [Math]::Log10($Step))))
        }
        return ('0.' + ('0' * $digits) + 'E+00')
    }
    return '0'
}

# 利用者由来の文字列をセルに書く際、数式・日付として解釈されないよう先頭に ' を付ける
function ConvertTo-CellText {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    return "'" + $Text
}

# =====================================================================================
#  Excel: グラフ用データ (非表示シート)
# =====================================================================================

$script:ChartDataSheets = New-Object 'System.Collections.Generic.List[object]'
$script:ChartDataSheet = $null
$script:ChartDataNextCol = 1

function Get-ChartDataSheet {
    param($Workbook, [int]$ColumnsNeeded)
    if ($null -eq $script:ChartDataSheet -or ($script:ChartDataNextCol + $ColumnsNeeded - 1) -gt 16384) {
        $last = $Workbook.Worksheets.Item($Workbook.Worksheets.Count)
        $ws = $Workbook.Worksheets.Add([System.Reflection.Missing]::Value, $last)
        $name = $script:ChartDataSheetBase
        if ($script:ChartDataSheets.Count -gt 0) { $name += ($script:ChartDataSheets.Count + 1) }
        $ws.Name = Get-UniqueSheetName -Name $name -Used $script:UsedSheetNames
        $script:ChartDataSheets.Add($ws)
        $script:ChartDataSheet = $ws
        $script:ChartDataNextCol = 1
    }
    return $script:ChartDataSheet
}

# 系列 1 本分の X (時刻) / Y (値) を書き込む。
# CloudWatch と同様に、期間が抜けている箇所には空行を挟んで線を途切れさせ、孤立点を記録する
function Write-ChartSeriesData {
    param($Workbook, $Series, [double]$DatasetPeriod)
    $times = $Series.Times
    $values = $Series.Values
    $n = $times.Length
    if ($n -eq 0) { return $null }
    # 線を途切れさせる判定は系列自身の間隔で行う。
    # グラフ全体の最小間隔を使うと、1 分間隔の系列があるだけで 5 分間隔の系列がすべて孤立点になる
    $p = $Series.Period
    if ($p -le 0) { $p = $DatasetPeriod }

    # 1 回目: 期間の抜け (線を途切れさせる箇所) を数える
    $gapAfter = New-Object 'bool[]' $n
    $gaps = 0
    if ($p -gt 0) {
        $limit = $p * 1.5
        for ($i = 0; $i -lt $n - 1; $i++) {
            if (($times[$i + 1] - $times[$i]).TotalSeconds -gt $limit) { $gapAfter[$i] = $true; $gaps++ }
        }
    }
    # 2 回目: 抜けの位置に空行を挟みながら X / Y を配列へ書き込み、孤立点 (前後とも抜け) を記録
    $rowsN = $n + $gaps
    if ($rowsN -gt 1048575) { throw ('系列「{0}」のグラフ用データが欠損行を含めて Excel の行数上限を超えています。' -f $Series.Label) }
    $arr = New-Object 'object[,]' ($rowsN + 1), 2
    $arr[0, 0] = '日時'
    $arr[0, 1] = ConvertTo-CellText $Series.Label
    $isolated = New-Object 'System.Collections.Generic.List[int]'
    $r = 1
    for ($i = 0; $i -lt $n; $i++) {
        $gapBefore = ($i -gt 0) -and $gapAfter[$i - 1]
        if ($gapBefore) {
            $arr[$r, 0] = $times[$i - 1].AddSeconds($p).ToOADate()
            $r++
        }
        $arr[$r, 0] = $times[$i].ToOADate()
        $arr[$r, 1] = $values[$i]
        if (($i -eq 0 -or $gapBefore) -and ($i -eq $n - 1 -or $gapAfter[$i])) { $isolated.Add($r) }
        $r++
    }

    # 一部だけが孤立点の系列は、孤立点だけを描く補助系列 (点のみ・凡例なし) 用の列も書き出す。
    # (点ごとの書式設定は、系列が 1 本のグラフで凡例が X 値の一覧に変わってしまうため使わない)
    $allIsolated = ($isolated.Count -eq $n)
    $needMarks = ($isolated.Count -gt 0 -and -not $allIsolated)
    $need = 2
    if ($needMarks) { $need = 4 }
    $ws = Get-ChartDataSheet -Workbook $Workbook -ColumnsNeeded $need
    $col = $script:ChartDataNextCol
    $ws.Range($ws.Cells(1, $col), $ws.Cells($rowsN + 1, $col + 1)).Value2 = [object[,]]$arr
    $ws.Range($ws.Cells(2, $col), $ws.Cells($rowsN + 1, $col)).NumberFormat = 'yyyy/mm/dd hh:mm:ss'
    $script:ChartDataNextCol += 2

    $sheetRef = (Get-SheetRef $ws.Name) + '!'
    $xCol = Get-ColumnLetter $col
    $yCol = Get-ColumnLetter ($col + 1)
    $info = @{
        NameAddr    = $sheetRef + '$' + $yCol + '$1'
        FirstXAddr  = $sheetRef + '$' + $xCol + '$2'
        FirstYAddr  = $sheetRef + '$' + $yCol + '$2'
        XAddr       = $sheetRef + '$' + $xCol + '$2:$' + $xCol + '$' + ($rowsN + 1)
        YAddr       = $sheetRef + '$' + $yCol + '$2:$' + $yCol + '$' + ($rowsN + 1)
        AllIsolated = $allIsolated
        MarkXAddr   = $null
        MarkYAddr   = $null
        MarkName    = $null
    }
    if ($needMarks) {
        $m = $isolated.Count
        $marks = New-Object 'object[,]' ($m + 1), 2
        $marks[0, 0] = '日時'
        $marks[0, 1] = ConvertTo-CellText ($Series.Label + ' (孤立点)')
        for ($k = 0; $k -lt $m; $k++) {
            $marks[($k + 1), 0] = $arr[$isolated[$k], 0]
            $marks[($k + 1), 1] = $arr[$isolated[$k], 1]
        }
        $mc = $script:ChartDataNextCol
        $ws.Range($ws.Cells(1, $mc), $ws.Cells($m + 1, $mc + 1)).Value2 = [object[,]]$marks
        $ws.Range($ws.Cells(2, $mc), $ws.Cells($m + 1, $mc)).NumberFormat = 'yyyy/mm/dd hh:mm:ss'
        $script:ChartDataNextCol += 2
        $mx = Get-ColumnLetter $mc
        $my = Get-ColumnLetter ($mc + 1)
        $info.MarkName = $sheetRef + '$' + $my + '$1'
        $info.MarkXAddr = $sheetRef + '$' + $mx + '$2:$' + $mx + '$' + ($m + 1)
        $info.MarkYAddr = $sheetRef + '$' + $my + '$2:$' + $my + '$' + ($m + 1)
    }
    return $info
}

# =====================================================================================
#  Excel: CloudWatch 風の折れ線グラフ
# =====================================================================================

function Set-FontStyle {
    param($Font, [double]$Size, [string]$HexColor, [bool]$Bold = $false)
    $Font.Name = $FontName
    $Font.Size = [double]$Size
    $Font.Color = [int](ConvertTo-ExcelColor $HexColor)
    $Font.Bold = $Bold
}

function Add-CwChart {
    param($Sheet, [double]$Left, [double]$Top, [double]$Width, [double]$Height, $Dataset, $SeriesData)

    $co = $Sheet.ChartObjects().Add($Left, $Top, $Width, $Height)
    $co.Placement = 2   # xlMove: セルの幅・高さを変えてもグラフの大きさを保つ
    $ch = $co.Chart
    $ch.ChartType = $xl.XYScatterLinesNoMarkers
    while ($ch.SeriesCollection().Count -gt 0) { $ch.SeriesCollection(1).Delete() }
    $ch.DisplayBlanksAs = $xl.NotPlotted
    $ch.PlotVisibleOnly = $false

    # ウィジェット (グラフ全体) の見た目
    $ca = $ch.ChartArea
    $ca.Format.Fill.Visible = -1
    $ca.Format.Fill.Solid()
    $ca.Format.Fill.ForeColor.RGB = [int](ConvertTo-ExcelColor '#ffffff')
    $ca.Format.Line.Visible = -1
    $ca.Format.Line.ForeColor.RGB = [int](ConvertTo-ExcelColor $script:ColorBorder)
    $ca.Format.Line.Weight = 0.75
    $ca.RoundedCorners = $true
    Set-FontStyle -Font $ca.Font -Size 9 -HexColor $script:ColorText
    $ch.PlotArea.Format.Fill.Visible = 0
    $ch.PlotArea.Format.Line.Visible = 0

    # 系列 (データ点が多いと書式変更のたびに再描画されて遅くなるため、まず 1 点だけの仮データで
    #       作成して書式を整え、最後に全データを割り当てる)
    # 孤立点の補助系列も 255 本の上限に含まれる
    $pending = New-Object 'System.Collections.Generic.List[object]'
    for ($j = 0; $j -lt $Dataset.Series.Count; $j++) {
        $info = $SeriesData[$j]
        if ($null -eq $info) { continue }
        $pending.Add(@{ SeriesObj = $Dataset.Series[$j]; Info = $info; Index = $j })
    }
    $markWanted = 0
    foreach ($p in $pending) { if ($null -ne $p.Info.MarkXAddr) { $markWanted++ } }
    $mainLimit = [Math]::Min($pending.Count, 255)
    $markLimit = [Math]::Min($markWanted, 255 - $mainLimit)
    if (($pending.Count + $markWanted) -gt 255) {
        Write-Warn ('{0}: Excel のグラフは 255 系列までです。超えた系列、または孤立点のマーカーは表示しません。' -f $Dataset.File.Name)
    }
    $minV = $null; $maxV = $null
    $added = New-Object 'System.Collections.Generic.List[object]'
    $usedMarks = 0
    for ($i = 0; $i -lt $mainLimit; $i++) {
        $p = $pending[$i]
        $s = $p.SeriesObj
        $info = $p.Info
        $useMark = $false
        if ($null -ne $info.MarkXAddr -and $usedMarks -lt $markLimit) { $useMark = $true; $usedMarks++ }
        $color = [int](ConvertTo-ExcelColor $script:CwPalette[$p.Index % $script:CwPalette.Count])
        $ser = $ch.SeriesCollection().NewSeries()
        $ser.Formula = [string]('=SERIES(' + $info.NameAddr + ',' + $info.FirstXAddr + ',' + $info.FirstYAddr + ',' + ($added.Count + 1) + ')')
        $ser.MarkerStyle = $xl.MarkerNone
        $ser.Smooth = $false
        $ln = $ser.Format.Line
        $ln.Visible = -1
        $ln.ForeColor.RGB = [int]$color
        $ln.Weight = 1.5
        $added.Add(@{ Series = $ser; Info = $info; Color = $color; Order = ($added.Count + 1); UseMark = $useMark })
        if ($null -eq $minV -or $s.Min -lt $minV) { $minV = $s.Min }
        if ($null -eq $maxV -or $s.Max -gt $maxV) { $maxV = $s.Max }
    }

    # X 軸 (時刻)
    $plotWidth = [Math]::Max(120.0, $Width - 80.0)
    $ts = Get-TimeAxisSpec -Start $Dataset.Start -End $Dataset.End -PlotWidth $plotWidth -Period $Dataset.Period
    $ax = $ch.Axes($xl.Category)
    Set-AxisMinMax -Axis $ax -Min ([double]$ts.Min) -Max ([double]$ts.Max)
    $ax.MajorUnit = [double]$ts.Unit
    $ax.HasMajorGridlines = $false
    $ax.HasMinorGridlines = $false
    $ax.MajorTickMark = $xl.TickOutside
    $ax.TickLabelPosition = $xl.TickLabelLow
    $ax.TickLabels.NumberFormat = $ts.Format
    $ax.TickLabels.Orientation = $xl.Horizontal
    Set-FontStyle -Font $ax.TickLabels.Font -Size 9 -HexColor $script:ColorText
    $ax.Format.Line.Visible = -1
    $ax.Format.Line.ForeColor.RGB = [int](ConvertTo-ExcelColor '#b6bec9')
    $ax.Format.Line.Weight = 0.75
    $ax.Crosses = $xl.AxisCrossesMinimum

    # Y 軸 (値)
    if ($null -eq $minV) { $minV = 0.0; $maxV = 1.0 }
    $ticks = [int][Math]::Max(3.0, [Math]::Min(8.0, [Math]::Floor(($Height - 90.0) / 38.0)))
    $vs = Get-ValueAxisSpec -Min ([double]$minV) -Max ([double]$maxV) -Ticks $ticks
    $ay = $ch.Axes($xl.Value)
    Set-AxisMinMax -Axis $ay -Min ([double]$vs.Min) -Max ([double]$vs.Max)
    try { $ay.MajorUnit = [double]$vs.Step }
    catch { Write-Warn ('{0}: Y 軸の目盛間隔を設定できませんでした。{1}' -f $Dataset.File.Name, $_.Exception.Message) }
    $ay.HasMajorGridlines = $true
    $ay.MajorGridlines.Format.Line.Visible = -1
    $ay.MajorGridlines.Format.Line.ForeColor.RGB = [int](ConvertTo-ExcelColor $script:ColorGrid)
    $ay.MajorGridlines.Format.Line.Weight = 0.75
    $ay.HasMinorGridlines = $false
    $ay.MajorTickMark = $xl.TickNone
    $ay.Format.Line.Visible = 0
    try { $ay.TickLabels.NumberFormat = Get-AxisNumberFormat -Min $vs.Min -Max $vs.Max -Step $vs.Step }
    catch { Write-Warn ('{0}: Y 軸の数値書式を設定できませんでした。{1}' -f $Dataset.File.Name, $_.Exception.Message) }
    Set-FontStyle -Font $ay.TickLabels.Font -Size 9 -HexColor $script:ColorText
    $ay.Crosses = $xl.AxisCrossesMinimum
    if ($Dataset.Unit) {
        $ay.HasTitle = $true
        $ay.AxisTitle.Text = [string]$Dataset.Unit
        Set-FontStyle -Font $ay.AxisTitle.Font -Size 9 -HexColor $script:ColorText
    }

    # 凡例 (下)
    $ch.HasLegend = $true
    $lg = $ch.Legend
    $lg.Position = $xl.LegendBottom
    $lg.IncludeInLayout = $true
    Set-FontStyle -Font $lg.Font -Size 9 -HexColor $script:ColorTitle

    # タイトル (左上)
    $ch.HasTitle = $true
    $ch.ChartTitle.Text = $Dataset.Title
    Set-FontStyle -Font $ch.ChartTitle.Font -Size 11 -HexColor $script:ColorTitle -Bold $true
    try {
        $ch.ChartTitle.Left = 8
        $ch.ChartTitle.Top = 4
    }
    catch { }

    # 全データを割り当てる (SERIES 式で X / Y を同時に設定し、再計算を 1 系列 1 回にする)
    $co.Visible = $false
    foreach ($a in $added) {
        $info = $a.Info
        $ser = $a.Series
        $ser.Formula = [string]('=SERIES(' + $info.NameAddr + ',' + $info.XAddr + ',' + $info.YAddr + ',' + $a.Order + ')')
        if ($info.AllIsolated) {
            # すべてのデータ点が孤立している系列 (まばらなメトリクス) は系列全体を点で表示
            $ser.MarkerStyle = $xl.MarkerCircle
            $ser.MarkerSize = 4
            $ser.MarkerBackgroundColor = [int]$a.Color
            $ser.MarkerForegroundColor = [int]$a.Color
        }
    }
    # 孤立点を点で描く補助系列 (線なし・凡例から除外)
    $mainCount = $added.Count
    $order = $mainCount
    foreach ($a in $added) {
        $info = $a.Info
        if (-not $a.UseMark) { continue }
        $order++
        $ms = $ch.SeriesCollection().NewSeries()
        $ms.Formula = [string]('=SERIES(' + $info.MarkName + ',' + $info.MarkXAddr + ',' + $info.MarkYAddr + ',' + $order + ')')
        $ms.Format.Line.Visible = 0
        $ms.MarkerStyle = $xl.MarkerCircle
        $ms.MarkerSize = 4
        $ms.MarkerBackgroundColor = [int]$a.Color
        $ms.MarkerForegroundColor = [int]$a.Color
    }
    if ($order -gt $mainCount) {
        try {
            for ($i = $ch.Legend.LegendEntries().Count; $i -gt $mainCount; $i--) { $ch.Legend.LegendEntries($i).Delete() }
        }
        catch { }
    }
    $co.Visible = $true
}

# =====================================================================================
#  Excel: シート作成
# =====================================================================================

function Set-HeaderStyle {
    param($Range)
    $Range.Interior.Color = [int](ConvertTo-ExcelColor $script:ColorHeadBack)
    $Range.Font.Color = [int](ConvertTo-ExcelColor $script:ColorHeadText)
    $Range.Font.Bold = $true
    $Range.WrapText = $true
    $Range.VerticalAlignment = $xl.VAlignCenter
    $Range.HorizontalAlignment = $xl.HAlignCenter
}

function Set-TableBorder {
    param($Range)
    $b = $Range.Borders
    foreach ($idx in 7, 8, 9, 10, 11, 12) {   # 左・上・下・右・内側縦・内側横
        try {
            $edge = $b.Item($idx)
            $edge.LineStyle = $xl.Continuous
            $edge.Weight = [int]$xl.Thin
            $edge.Color = [int](ConvertTo-ExcelColor '#d5dbdb')
        }
        catch { }
    }
}

function Format-DateText {
    param([datetime]$Value, [bool]$WithSeconds)
    if ($WithSeconds) { return $Value.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) }
    return $Value.ToString('yyyy/MM/dd HH:mm', $script:Inv)
}

function Set-SheetName {
    param($Sheet, [string]$Name)
    try { $Sheet.Name = $Name; return $Name }
    catch {
        $alt = Get-UniqueSheetName -Name ($Name.Substring(0, [Math]::Min(25, $Name.Length)) + '_') -Used $script:UsedSheetNames
        $Sheet.Name = $alt
        return $alt
    }
}

# グラフ 1 個分のシート: 時系列データの表 + 拡大グラフ + 系列ごとの統計
function Add-DataSheet {
    param($Workbook, $After, $Dataset, [string]$SheetName, $SeriesData, [string]$DashboardName)

    $ws = $Workbook.Worksheets.Add([System.Reflection.Missing]::Value, $After)
    $SheetName = Set-SheetName -Sheet $ws -Name $SheetName
    $nS = $Dataset.Series.Count
    $headTop = 4

    # ---- 見出し ----
    $ws.Cells(1, 1).Value2 = [string](ConvertTo-CellText $Dataset.Title)
    Set-FontStyle -Font $ws.Cells(1, 1).Font -Size 14 -HexColor $script:ColorTitle -Bold $true
    $periodLabel = Format-Duration $Dataset.Period
    $seenPeriod = New-Object 'System.Collections.Generic.HashSet[double]'
    foreach ($s in $Dataset.Series) { if ($s.Period -gt 0) { [void]$seenPeriod.Add([double]$s.Period) } }
    if ($seenPeriod.Count -gt 1) { $periodLabel = '系列ごと' }
    $info = 'ファイル: {0}　／　期間: {1} ～ {2}　／　推定間隔: {3}　／　系列数: {4}　／　タイムゾーン: {5}' -f `
        $Dataset.File.Name, (Format-DateText $Dataset.Start $Dataset.HasSeconds), (Format-DateText $Dataset.End $Dataset.HasSeconds),
        $periodLabel, $nS, $Dataset.TzLabel
    $ws.Cells(2, 1).Value2 = [string](ConvertTo-CellText $info)
    Set-FontStyle -Font $ws.Cells(2, 1).Font -Size 9 -HexColor $script:ColorText
    [void]$ws.Hyperlinks.Add($ws.Cells(3, 1), '', ((Get-SheetRef $DashboardName) + '!A1'), 'ダッシュボードへ移動', '« ダッシュボード')
    $ws.Cells(3, 2).Value2 = [string](ConvertTo-CellText ('CSV の形式: {0}　／　文字コード: {1}　／　区切り文字: {2}' -f $Dataset.Layout, $Dataset.Encoding, $Dataset.Delimiter))
    Set-FontStyle -Font $ws.Cells(3, 2).Font -Size 9 -HexColor $script:ColorText

    # ---- 時系列データの表 (全系列の時刻を合わせた表。値が無い時刻は空欄) ----
    # 系列ごとに同じ日時が並ぶことが多いため、全データ点を連結する前に重複を除く。
    $set = [System.Collections.Generic.HashSet[datetime]]::new()
    foreach ($s in $Dataset.Series) { $set.UnionWith($s.Times) }
    $times = [datetime[]]::new($set.Count)
    $set.CopyTo($times)
    [Array]::Sort($times)
    if ($nS + 10 -gt 16384) { throw '系列と統計表の列数が Excel の上限を超えています。' }
    if ($times.Length + $headTop -gt 1048576) { throw 'データ行数が Excel の上限を超えています。' }
    $arr = New-Object 'object[,]' ($times.Length + 1), ($nS + 1)
    $arr[0, 0] = '日時'
    for ($j = 0; $j -lt $nS; $j++) { $arr[0, ($j + 1)] = ConvertTo-CellText $Dataset.Series[$j].Label }
    for ($i = 0; $i -lt $times.Length; $i++) { $arr[($i + 1), 0] = $times[$i].ToOADate() }
    $pos = $null
    for ($j = 0; $j -lt $nS; $j++) {
        $s = $Dataset.Series[$j]
        $col = $j + 1
        $vals = $s.Values
        if ($s.Count -eq $times.Length) {
            # 全時刻にデータがある系列 (多くの CSV はこれ) は位置の照合を省略
            for ($k = 0; $k -lt $s.Count; $k++) { $arr[($k + 1), $col] = $vals[$k] }
            continue
        }
        if ($null -eq $pos) {
            $pos = New-Object 'System.Collections.Generic.Dictionary[datetime,int]'
            for ($i = 0; $i -lt $times.Length; $i++) { $pos[$times[$i]] = $i + 1 }
        }
        $st = $s.Times
        for ($k = 0; $k -lt $s.Count; $k++) { $arr[$pos[$st[$k]], $col] = $vals[$k] }
    }
    $lastRow = $headTop + $times.Length
    $ws.Range($ws.Cells($headTop, 1), $ws.Cells($lastRow, $nS + 1)).Value2 = [object[,]]$arr
    $timeFmt = 'yyyy/mm/dd hh:mm'
    if ($Dataset.HasSeconds) { $timeFmt = 'yyyy/mm/dd hh:mm:ss' }
    $ws.Range($ws.Cells($headTop + 1, 1), $ws.Cells($lastRow, 1)).NumberFormat = $timeFmt
    for ($j = 0; $j -lt $nS; $j++) {
        if ($Dataset.Series[$j].IsInteger) {
            $ws.Range($ws.Cells($headTop + 1, $j + 2), $ws.Cells($lastRow, $j + 2)).NumberFormat = '#,##0'
        }
    }
    $hdr = $ws.Range($ws.Cells($headTop, 1), $ws.Cells($headTop, $nS + 1))
    Set-HeaderStyle $hdr
    $ws.Columns(1).ColumnWidth = [double]$(if ($Dataset.HasSeconds) { 20 } else { 17 })
    $ws.Range($ws.Cells(1, 2), $ws.Cells(1, $nS + 1)).EntireColumn.ColumnWidth = 16
    $ws.Columns($nS + 2).ColumnWidth = 3
    [void]$ws.Range($ws.Cells($headTop, 1), $ws.Cells($lastRow, $nS + 1)).AutoFilter()

    # ---- 統計表の列幅 (グラフ作成前に設定してグラフの大きさを保つ) ----
    $sc = $nS + 3
    $widths = @(30, 10, 12, 12, 12, 14, 12, 10)
    for ($k = 0; $k -lt $widths.Count; $k++) { $ws.Columns($sc + $k).ColumnWidth = [double]$widths[$k] }

    # ---- 拡大グラフ (表の右側) ----
    $chartTop = $ws.Cells($headTop + 1, 1).Top
    $chartH = 360.0
    $chartW = 0.0
    for ($k = 0; $k -lt $widths.Count; $k++) { $chartW += $ws.Columns($sc + $k).Width }
    $chartW = [Math]::Max(560.0, $chartW)
    [void](Add-CwChart -Sheet $ws -Left $ws.Cells(1, $sc).Left -Top $chartTop -Width $chartW -Height $chartH -Dataset $Dataset -SeriesData $SeriesData)

    # ---- 系列ごとの統計 (グラフの下) ----
    $r = $headTop + 1
    while ($ws.Cells($r, 1).Top -lt ($chartTop + $chartH + 12)) { $r++ }
    $st = New-Object 'object[,]' ($nS + 1), 8
    $heads = @('系列', 'データ点数', '最小', '最大', '平均', '合計', '最新値', '推定間隔')
    for ($k = 0; $k -lt 8; $k++) { $st[0, $k] = $heads[$k] }
    for ($j = 0; $j -lt $nS; $j++) {
        $s = $Dataset.Series[$j]
        $st[($j + 1), 0] = '■ ' + $s.Label
        $st[($j + 1), 1] = $s.Count
        $st[($j + 1), 2] = $s.Min
        $st[($j + 1), 3] = $s.Max
        $st[($j + 1), 4] = $s.Avg
        $st[($j + 1), 5] = $s.Sum
        $st[($j + 1), 6] = $s.Last
        $st[($j + 1), 7] = Format-Duration $s.Period
    }
    $stRange = $ws.Range($ws.Cells($r, $sc), $ws.Cells($r + $nS, $sc + 7))
    $ws.Range($ws.Cells($r + 1, $sc), $ws.Cells($r + $nS, $sc)).NumberFormat = '@'
    $stRange.Value2 = [object[,]]$st
    Set-HeaderStyle $ws.Range($ws.Cells($r, $sc), $ws.Cells($r, $sc + 7))
    Set-TableBorder $stRange
    $ws.Range($ws.Cells($r + 1, $sc + 1), $ws.Cells($r + $nS, $sc + 1)).NumberFormat = '#,##0'
    for ($j = 0; $j -lt $nS; $j++) {
        $s = $Dataset.Series[$j]
        if ($s.Count -eq 0) { continue }
        $row = $r + 1 + $j
        $fmt = Get-ValueNumberFormat -Series $s
        $ws.Range($ws.Cells($row, $sc + 2), $ws.Cells($row, $sc + 6)).NumberFormat = $fmt
        $ws.Cells($row, $sc + 4).NumberFormat = (Get-ValueNumberFormat -Series $s -ForAverage)
        $ws.Cells($row, $sc).Characters(1, 1).Font.Color = [int](ConvertTo-ExcelColor $script:CwPalette[$j % $script:CwPalette.Count])
    }
    $ws.Range($ws.Cells($r + 1, $sc), $ws.Cells($r + $nS, $sc)).WrapText = $true
    $note = $r + $nS + 1
    $ws.Cells($note, $sc).Value2 = '※ 統計はグラフ上のデータ点 (CSV の値) から計算しています。'
    Set-FontStyle -Font $ws.Cells($note, $sc).Font -Size 9 -HexColor $script:ColorText

    # ---- CSV 先頭のメタ情報 ----
    if ($Dataset.Meta.Count -gt 0) {
        $m = $note + 2
        $ws.Cells($m, $sc).Value2 = 'CSV 先頭のメタ情報'
        $ws.Cells($m, $sc).Font.Bold = $true
        foreach ($line in $Dataset.Meta) {
            $m++
            $ws.Cells($m, $sc).Value2 = [string](ConvertTo-CellText $line)
        }
    }

    # ---- 見出し行と日時列の固定 ----
    try {
        $ws.Activate()
        $win = $Workbook.Application.ActiveWindow
        $win.FreezePanes = $false
        $win.SplitColumn = 1
        $win.SplitRow = $headTop
        $win.FreezePanes = $true
        $win.ScrollRow = 1
        $win.ScrollColumn = 1
    }
    catch { }

    return $SheetName
}

# 一覧シート: グラフ / 系列ごとの統計とリンク
function Write-SummarySheet {
    param($Sheet, $Rows, $Links)
    $Sheet.Cells(1, 1).Value2 = '一覧'
    Set-FontStyle -Font $Sheet.Cells(1, 1).Font -Size 14 -HexColor $script:ColorTitle -Bold $true
    $Sheet.Cells(2, 1).Value2 = 'グラフ名をクリックすると各グラフのシートへ移動します。統計は CSV の値 (グラフ上のデータ点) から計算しています。'
    Set-FontStyle -Font $Sheet.Cells(2, 1).Font -Size 9 -HexColor $script:ColorText

    $heads = @('No', 'グラフ', '系列', 'データ点数', '最小', '最大', '平均', '合計', '最新値', '開始日時', '終了日時', '推定間隔', '単位', 'CSV ファイル', 'CSV の形式')
    $nC = $heads.Count
    $top = 4
    $arr = New-Object 'object[,]' ($Rows.Count + 1), $nC
    for ($k = 0; $k -lt $nC; $k++) { $arr[0, $k] = $heads[$k] }
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $row = $Rows[$i]
        for ($k = 0; $k -lt $nC; $k++) { $arr[($i + 1), $k] = $row.Cells[$k] }
    }
    $last = $top + $Rows.Count
    $rng = $Sheet.Range($Sheet.Cells($top, 1), $Sheet.Cells($last, $nC))
    $rng.Value2 = [object[,]]$arr
    Set-HeaderStyle $Sheet.Range($Sheet.Cells($top, 1), $Sheet.Cells($top, $nC))
    Set-TableBorder $rng
    $Sheet.Range($Sheet.Cells($top + 1, 4), $Sheet.Cells($last, 4)).NumberFormat = '#,##0'
    $anySec = $false
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $row = $Rows[$i]
        $r = $top + 1 + $i
        if ($null -ne $row.Format) {
            $Sheet.Range($Sheet.Cells($r, 5), $Sheet.Cells($r, 9)).NumberFormat = $row.Format
            $Sheet.Cells($r, 7).NumberFormat = $row.AvgFormat
        }
        $dateFmt = 'yyyy/mm/dd hh:mm'
        if ($row.WithSeconds) { $dateFmt = 'yyyy/mm/dd hh:mm:ss'; $anySec = $true }
        $Sheet.Range($Sheet.Cells($r, 10), $Sheet.Cells($r, 11)).NumberFormat = $dateFmt
        $Sheet.Cells($r, 3).Characters(1, 1).Font.Color = [int]$row.Color
    }
    foreach ($lnk in $Links) {
        $cell = $Sheet.Cells($top + 1 + $lnk.RowIndex, 2)
        [void]$Sheet.Hyperlinks.Add($cell, '', ((Get-SheetRef $lnk.SheetName) + '!A1'), 'シートへ移動', [System.Reflection.Missing]::Value)
    }
    $dateWidth = $(if ($anySec) { 20 } else { 17 })
    $widths = @(7, 30, 34, 11, 12, 12, 12, 14, 12, $dateWidth, $dateWidth, 10, 10, 34, 26)
    for ($k = 0; $k -lt $nC; $k++) { $Sheet.Columns($k + 1).ColumnWidth = [double]$widths[$k] }
    $Sheet.Range($Sheet.Cells($top + 1, 2), $Sheet.Cells($last, 3)).WrapText = $true
    [void]$rng.AutoFilter()
}

# =====================================================================================
#  入力の解決
# =====================================================================================

function Select-InputFolder {
    $desc = 'CloudWatch からダウンロードした CSV ファイルを保存したフォルダーを選択してください。'
    $initial = Join-Path $env:USERPROFILE 'Downloads'
    if (-not (Test-Path -LiteralPath $initial)) { $initial = [Environment]::GetFolderPath('MyDocuments') }
    if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -eq [System.Threading.ApartmentState]::STA) {
        Add-Type -AssemblyName System.Windows.Forms
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = $desc
        $dlg.ShowNewFolderButton = $false
        $dlg.SelectedPath = $initial
        $owner = New-Object System.Windows.Forms.Form
        $owner.TopMost = $true
        try {
            if ($dlg.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) { return $dlg.SelectedPath }
            return $null
        }
        finally {
            $owner.Dispose()
            $dlg.Dispose()
        }
    }
    $shell = New-Object -ComObject Shell.Application
    $folder = $shell.BrowseForFolder(0, $desc, 0x0241, 0)
    if ($null -ne $folder) { return $folder.Self.Path }
    return $null
}

function Resolve-InputCsvFiles {
    param([string[]]$Paths)
    $files = New-Object 'System.Collections.Generic.List[System.IO.FileInfo]'
    $loose = New-Object 'System.Collections.Generic.List[System.IO.FileInfo]'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $baseFolder = $null
    foreach ($raw in $Paths) {
        if ([string]::IsNullOrWhiteSpace($raw)) { continue }
        $p = $raw.Trim().Trim('"')
        if (-not (Test-Path -LiteralPath $p)) { Write-Warn ('見つかりません: {0}' -f $p); continue }
        $item = Get-Item -LiteralPath $p
        if ($item.PSIsContainer) {
            if ($null -eq $baseFolder) { $baseFolder = $item.FullName }
            $root = $item.FullName.TrimEnd('\')
            $found = @(Get-ChildItem -LiteralPath $item.FullName -Filter '*.csv' -File -Recurse:$Recurse |
                Where-Object { $_.Extension -ieq '.csv' } |
                Sort-Object { Get-NaturalSortKey $_.FullName.Substring($root.Length) })
            foreach ($f in $found) { if ($seen.Add($f.FullName)) { $files.Add($f) } }
        }
        elseif ($item.Extension -ieq '.csv') {
            if ($null -eq $baseFolder) { $baseFolder = $item.DirectoryName }
            if ($seen.Add($item.FullName)) { $loose.Add($item) }
        }
        else {
            Write-Warn ('CSV ファイルではないためスキップします: {0}' -f $p)
        }
    }
    foreach ($f in @($loose | Sort-Object { Get-NaturalSortKey $_.Name })) { $files.Add($f) }
    return @{ Files = $files; BaseFolder = $baseFolder }
}

function Get-DefaultOutputPath {
    param([string]$Folder)
    $leaf = Split-Path -Path $Folder -Leaf
    $leaf = ($leaf -replace '[\\/:\*\?"<>\|]', '').Trim()
    if ($leaf.Length -gt 0) { $leaf = '_' + $leaf }
    return (Join-Path $Folder ('CloudWatchMetrics{0}_{1}.xlsx' -f $leaf, (Get-Date).ToString('yyyyMMdd_HHmmss')))
}

# =====================================================================================
#  Excel の起動と後始末
# =====================================================================================

function Start-ExcelApplication {
    try {
        return (New-Object -ComObject Excel.Application)
    }
    catch {
        $cause = $_.Exception.GetBaseException()
        $message = 'Excel を起動できませんでした。デスクトップ版 Excel を単独で起動できるか確認してください。 (0x{0:X8}) {1}' -f $cause.HResult, $cause.Message
        throw [System.ApplicationException]::new($message, $cause)
    }
}

function Stop-ExcelApplication {
    param($App, $Workbook)
    if ($null -ne $Workbook) {
        try { $Workbook.Close($false) }
        catch { Write-Warn ('ブックを閉じられませんでした。{0}' -f $_.Exception.Message) }
    }
    # プロセスの増減から PID を推測すると、同時に起動された別の Excel を終了する恐れがある。
    if ($null -ne $App) {
        try { $App.Quit() }
        catch { Write-Warn ('Excel を終了できませんでした。{0}' -f $_.Exception.Message) }
    }
    foreach ($o in @($Workbook, $App)) {
        if ($null -ne $o) {
            try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($o) }
            catch { Write-Warn ('Excel の参照を解放できませんでした。{0}' -f $_.Exception.Message) }
        }
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# DisplayAlerts が無効の状態で既存のブックを上書きしないよう、保存後に同じフォルダー内で名前を確定する。
function Publish-ExcelFile {
    param([string]$SavedPath, [string]$OutputFile)
    $folder = [IO.Path]::GetDirectoryName($OutputFile)
    $base = [IO.Path]::GetFileNameWithoutExtension($OutputFile)
    $target = $OutputFile
    for ($i = 1; $i -le 1000; $i++) {
        try {
            # File.Move は同時に別の変換が完了した場合も、先に作られたファイルを上書きしない。
            [IO.File]::Move($SavedPath, $target)
            if ($target -ne $OutputFile) { Write-Warn ('同名のファイルを残し、連番を付けて保存しました: {0}' -f $target) }
            return $target
        }
        catch [System.IO.IOException] {
            if (-not [IO.File]::Exists($target)) { throw }
            $target = Join-Path $folder ('{0} ({1}).xlsx' -f $base, $i)
        }
    }
    throw '同名の出力ファイルが多すぎます。別の出力名を指定してください。'
}

# =====================================================================================
#  メイン処理
# =====================================================================================

$script:UsedSheetNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$script:CurrentFileName = ''
$script:ExitCode = 1
$script:OutputFile = $null

function Invoke-Main {
    $excel = $null
    $wb = $null
    try {
        # ---------- 1. 入力ファイル ----------
        $paths = @($InputPath | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        if ($paths.Count -eq 0) {
            Write-Step 'CSV を保存したフォルダーを選択してください (選択ダイアログを表示します)。'
            $sel = Select-InputFolder
            if ([string]::IsNullOrEmpty($sel)) {
                Write-Host 'フォルダーが選択されなかったため終了します。' -ForegroundColor Yellow
                $script:ExitCode = 1
                return
            }
            $paths = @($sel)
        }
        $resolved = Resolve-InputCsvFiles -Paths $paths
        $files = $resolved.Files
        if ($files.Count -eq 0) { throw (New-Object System.ApplicationException ('CSV ファイルが見つかりません: {0}' -f ($paths -join ', '))) }
        Write-Step ('CSV ファイル {0} 件を読み込みます。' -f $files.Count)

        # ---------- 2. CSV の解析 ----------
        $datasets = New-Object 'System.Collections.Generic.List[object]'
        $skipped = 0
        foreach ($f in $files) {
            $script:CurrentFileName = $f.Name
            try {
                $ds = Read-CwCsv -File $f
                $datasets.Add($ds)
                $pts = 0
                foreach ($s in $ds.Series) { $pts += $s.Count }
                Write-Info ('OK  {0}  (系列 {1} / データ点 {2} / {3} ～ {4} / 間隔 {5})' -f $f.Name, $ds.Series.Count, $pts,
                    (Format-DateText $ds.Start $ds.HasSeconds), (Format-DateText $ds.End $ds.HasSeconds), (Format-Duration $ds.Period))
            }
            catch {
                $skipped++
                Write-Warn ('{0}: 読み込めないためスキップしました。理由: {1}' -f $f.Name, $_.Exception.Message)
            }
        }
        if ($datasets.Count -eq 0) { throw (New-Object System.ApplicationException 'グラフにできる CSV がありませんでした。') }

        if ($CheckOnly) {
            Write-Step ('CSV の確認が完了しました。成功 {0} 件、スキップ {1} 件、警告 {2} 件。Excel ブックは作成していません。' -f $datasets.Count, $skipped, $script:Warnings.Count)
            $script:ExitCode = $(if ($script:Warnings.Count -gt 0) { 2 } else { 0 })
            return
        }

        # ---------- 3. 出力先 ----------
        if ([string]::IsNullOrWhiteSpace($OutputPath)) {
            $out = Get-DefaultOutputPath -Folder $resolved.BaseFolder
        }
        else {
            $out = $OutputPath.Trim().Trim('"')
            if (-not [System.IO.Path]::IsPathRooted($out)) { $out = Join-Path (Get-Location).ProviderPath $out }
            $out = [System.IO.Path]::GetFullPath($out)
            if ([System.IO.Path]::GetExtension($out) -ine '.xlsx') { $out += '.xlsx' }
            $dir = Split-Path -Path $out -Parent
            if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        }

        # ---------- 4. Excel ブックの準備 ----------
        Write-Step 'Excel を起動しています...'
        $excel = Start-ExcelApplication
        $script:ExcelApp = $excel
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.ScreenUpdating = $false
        try { $excel.EnableEvents = $false } catch { }
        $wb = $excel.Workbooks.Add()
        $script:ExcelBook = $wb
        while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
        try {
            $normal = $wb.Styles.Item('Normal')
            $normal.Font.Name = $FontName
            $normal.Font.Size = 10
        }
        catch { }

        $dash = $wb.Worksheets.Item(1)
        $dashName = Get-UniqueSheetName -Name 'ダッシュボード' -Used $script:UsedSheetNames
        $dashName = Set-SheetName -Sheet $dash -Name $dashName
        $summary = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $dash)
        $summaryName = Get-UniqueSheetName -Name '一覧' -Used $script:UsedSheetNames
        $summaryName = Set-SheetName -Sheet $summary -Name $summaryName

        # ダッシュボードの見出し
        $allStart = $datasets[0].Start; $allEnd = $datasets[0].End
        $anySec = $false
        $tzSet = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($ds in $datasets) {
            if ($ds.Start -lt $allStart) { $allStart = $ds.Start }
            if ($ds.End -gt $allEnd) { $allEnd = $ds.End }
            if ($ds.HasSeconds) { $anySec = $true }
            [void]$tzSet.Add($ds.TzLabel)
        }
        $tzText = @($tzSet)[0]
        if ($tzSet.Count -gt 1) { $tzText = 'CSV ごとに異なる (各シートを参照)' }
        $dash.Cells(1, 1).Value2 = [string](ConvertTo-CellText $ReportTitle)
        Set-FontStyle -Font $dash.Cells(1, 1).Font -Size 16 -HexColor $script:ColorTitle -Bold $true
        $headText = '期間: {0} ～ {1}　／　タイムゾーン: {2}　／　グラフ数: {3}　／　作成日時: {4}' -f `
            (Format-DateText $allStart $anySec), (Format-DateText $allEnd $anySec), $tzText, $datasets.Count, (Get-Date).ToString('yyyy/MM/dd HH:mm')
        $dash.Cells(2, 1).Value2 = [string](ConvertTo-CellText $headText)
        Set-FontStyle -Font $dash.Cells(2, 1).Font -Size 9 -HexColor $script:ColorText
        $dash.Cells(3, 1).Value2 = [string](ConvertTo-CellText ('元データ: {0}' -f $resolved.BaseFolder))
        Set-FontStyle -Font $dash.Cells(3, 1).Font -Size 9 -HexColor $script:ColorText
        [void]$dash.Hyperlinks.Add($dash.Cells(4, 1), '', ((Get-SheetRef $summaryName) + '!A1'), 'グラフと系列の一覧へ移動', '一覧へ »')
        [void]$summary.Hyperlinks.Add($summary.Cells(3, 1), '', ((Get-SheetRef $dashName) + '!A1'), 'ダッシュボードへ移動', '« 戻る')
        $dashTop = $dash.Cells(5, 1).Top
        $margin = 10.0
        $gap = 12.0

        # ---------- 5. CSV ごとにシートとグラフを作成 ----------
        $summaryRows = New-Object 'System.Collections.Generic.List[object]'
        $links = New-Object 'System.Collections.Generic.List[object]'
        $lastSheet = $summary
        $n = 0
        foreach ($ds in $datasets) {
            $n++
            $script:CurrentFileName = $ds.File.Name
            Write-Progress -Activity 'Excel ブックを作成中' -Status ('{0} / {1} : {2}' -f $n, $datasets.Count, $ds.Title) -PercentComplete ([int](100 * ($n - 1) / $datasets.Count))
            Write-Step ('グラフを作成中 ({0}/{1}): {2}' -f $n, $datasets.Count, $ds.Title)

            $seriesData = New-Object 'System.Collections.Generic.List[object]'
            foreach ($s in $ds.Series) { $seriesData.Add((Write-ChartSeriesData -Workbook $wb -Series $s -DatasetPeriod $ds.Period)) }

            $sheetName = Get-UniqueSheetName -Name $ds.Title -Used $script:UsedSheetNames
            $sheetName = Add-DataSheet -Workbook $wb -After $lastSheet -Dataset $ds -SheetName $sheetName -SeriesData $seriesData -DashboardName $dashName
            $lastSheet = $wb.Worksheets.Item($sheetName)

            $k = $n - 1
            $left = $margin + ($k % $ChartsPerRow) * ($ChartWidth + $gap)
            $top = $dashTop + [Math]::Floor($k / $ChartsPerRow) * ($ChartHeight + $gap)
            [void](Add-CwChart -Sheet $dash -Left $left -Top $top -Width $ChartWidth -Height $ChartHeight -Dataset $ds -SeriesData $seriesData)

            $links.Add([pscustomobject]@{ RowIndex = $summaryRows.Count; SheetName = $sheetName; Text = $ds.Title })
            for ($j = 0; $j -lt $ds.Series.Count; $j++) {
                $s = $ds.Series[$j]
                $first = $null; $lastT = $null; $fmt = $null; $avgFmt = $null
                if ($s.Count -gt 0) {
                    $first = $s.FirstTime.ToOADate()
                    $lastT = $s.LastTime.ToOADate()
                    $fmt = Get-ValueNumberFormat -Series $s
                    $avgFmt = Get-ValueNumberFormat -Series $s -ForAverage
                }
                $unitText = ''
                if ($s.Unit) { $unitText = ConvertTo-CellText ([string]$s.Unit) }
                $cells = @(
                    ($summaryRows.Count + 1), (ConvertTo-CellText $ds.Title), ('■ ' + $s.Label), $s.Count,
                    $s.Min, $s.Max, $s.Avg, $s.Sum, $s.Last, $first, $lastT, (Format-Duration $s.Period),
                    $unitText, (ConvertTo-CellText $ds.File.Name), $ds.Layout
                )
                $summaryRows.Add([pscustomobject]@{
                        Cells        = $cells
                        Format       = $fmt
                        AvgFormat    = $avgFmt
                        Color        = [int](ConvertTo-ExcelColor $script:CwPalette[$j % $script:CwPalette.Count])
                        WithSeconds  = [bool]($s.Count -gt 0 -and $s.HasSeconds)
                    })
            }
            $seriesData = $null
        }
        Write-Progress -Activity 'Excel ブックを作成中' -Completed

        # ---------- 6. 一覧シート ----------
        Write-Step '一覧シートとダッシュボードを仕上げています...'
        Write-SummarySheet -Sheet $summary -Rows $summaryRows -Links $links
        try {
            $summary.Activate()
            $win = $excel.ActiveWindow
            $win.FreezePanes = $false
            $win.SplitColumn = 0
            $win.SplitRow = 4
            $win.FreezePanes = $true
        }
        catch { }

        # ---------- 7. ダッシュボードの仕上げ (背景・枠線・印刷設定) ----------
        $chartRows = [Math]::Ceiling($datasets.Count / $ChartsPerRow)
        $bottomPt = $dashTop + $chartRows * ($ChartHeight + $gap) + 6
        $rightPt = $margin + $ChartsPerRow * ($ChartWidth + $gap) + 6
        $rowH = [double]$dash.StandardHeight
        $lastRow = 5 + [int][Math]::Ceiling(($bottomPt - $dashTop) / $rowH)
        $colW = [double]$dash.Columns(1).Width
        $lastCol = [int][Math]::Ceiling($rightPt / $colW)
        $bg = $dash.Range($dash.Cells(1, 1), $dash.Cells($lastRow, $lastCol))
        $bg.Interior.Color = [int](ConvertTo-ExcelColor $script:ColorDashBack)
        try {
            $excel.PrintCommunication = $false
            $ps = $dash.PageSetup
            $ps.PrintArea = $bg.Address()
            $ps.Orientation = $xl.Landscape
            $ps.Zoom = $false
            $ps.FitToPagesWide = 1
            $ps.FitToPagesTall = $false
            $ps.CenterHorizontally = $true
            $excel.PrintCommunication = $true
        }
        catch {
            try { $excel.PrintCommunication = $true } catch { }
        }

        # グラフ用データは非表示にする
        foreach ($cds in $script:ChartDataSheets) { $cds.Visible = $xl.SheetHidden }

        $dash.Activate()
        try {
            $excel.ActiveWindow.DisplayGridlines = $false
            $excel.ActiveWindow.ScrollRow = 1
            $excel.ActiveWindow.ScrollColumn = 1
        }
        catch { }
        [void]$dash.Range('A1').Select()

        # ---------- 8. 保存 ----------
        Write-Step '保存しています...'
        $tempName = 'cw-' + [guid]::NewGuid().ToString('N') + '.xlsx'
        $savedPath = Join-Path ([IO.Path]::GetDirectoryName($out)) $tempName
        try {
            $wb.SaveAs($savedPath, $xl.OpenXmlWorkbook)
        }
        catch {
            $documents = [Environment]::GetFolderPath('MyDocuments')
            if (-not $documents -or $documents -eq [IO.Path]::GetDirectoryName($out)) { throw }
            $fallback = Join-Path $documents ([IO.Path]::GetFileName($out))
            Write-Warn ('{0} に保存できなかったため、{1} に保存します。({2})' -f $out, $fallback, $_.Exception.Message)
            $savedPath = Join-Path $documents $tempName
            $wb.SaveAs($savedPath, $xl.OpenXmlWorkbook)
            $out = $fallback
        }
        try {
            $wb.Close($false)
            $script:ExcelBook = $null
            $out = Publish-ExcelFile -SavedPath $savedPath -OutputFile $out
        }
        catch {
            throw [System.ApplicationException]::new(('保存したブックの名前を確定できませんでした。保存先: {0} ({1})' -f $savedPath, $_.Exception.Message), $_.Exception)
        }
        $script:OutputFile = $out

        Write-Host ''
        Write-Host ('完了しました: {0}' -f $out) -ForegroundColor Green
        Write-Info ('グラフ {0} 個を作成しました (スキップ {1} 件)。処理時間 {2:N1} 秒' -f $datasets.Count, $skipped, $script:Stopwatch.Elapsed.TotalSeconds)
        if ($script:Warnings.Count -gt 0) {
            Write-Host ('警告が {0} 件あります。上のメッセージを確認してください。' -f $script:Warnings.Count) -ForegroundColor Yellow
            $script:ExitCode = 2
        }
        else {
            $script:ExitCode = 0
        }
    }
    catch {
        Write-Host ''
        Write-Host ('[エラー] {0}' -f $_.Exception.Message) -ForegroundColor Red
        if ($_.Exception -isnot [System.ApplicationException] -and $null -ne $_.InvocationInfo -and $_.InvocationInfo.ScriptLineNumber -gt 0) {
            Write-Host ('         (スクリプト {0} 行目)' -f $_.InvocationInfo.ScriptLineNumber) -ForegroundColor DarkGray
        }
        if ($_.Exception -isnot [System.ApplicationException] -and $_.ScriptStackTrace) { Write-Host ($_.ScriptStackTrace -replace '(?m)^', '         ') -ForegroundColor DarkGray }
        $script:ExitCode = 1
    }
    finally {
        Write-Progress -Activity 'Excel ブックを作成中' -Completed
    }
}

# ドットソースで読み込む場合は、テストから関数を Excel の起動なしで利用できるようにする。
if ($MyInvocation.InvocationName -eq '.') { return }

$script:ExcelApp = $null
$script:ExcelBook = $null
$script:Stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
Write-Host ''
Write-Host '==============================================================' -ForegroundColor DarkCyan
Write-Host '  CloudWatch メトリクス CSV → Excel グラフ変換' -ForegroundColor White
Write-Host '==============================================================' -ForegroundColor DarkCyan

try {
    $null = Invoke-Main
}
finally {
    # Invoke-Main 内の COM 参照 (シート・セル範囲など) がスコープを抜けてから Excel を終了する
    $script:ChartDataSheets.Clear()
    $script:ChartDataSheet = $null
    if ($null -ne $script:ExcelApp) {
        Write-Step 'Excel を終了しています...'
        Stop-ExcelApplication -App $script:ExcelApp -Workbook $script:ExcelBook
        $script:ExcelApp = $null
        $script:ExcelBook = $null
    }
}

if ($script:ExitCode -ne 1 -and $null -ne $script:OutputFile -and -not $NoOpen) {
    try { Invoke-Item -LiteralPath $script:OutputFile }
    catch { Write-Warn ('作成したブックを開けませんでした: {0}' -f $_.Exception.Message) }
}
if ($script:ExitCode -eq 0 -and $script:Warnings.Count -gt 0) { $script:ExitCode = 2 }
exit $script:ExitCode
