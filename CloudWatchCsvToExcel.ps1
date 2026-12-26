#Requires -Version 5.1
<#
.SYNOPSIS
    AWS CloudWatch コンソールからダウンロードしたメトリクス CSV を、コンソールのグラフに近い見た目で
    Excel ブックに再現します。

.DESCRIPTION
    CloudWatch コンソールの [アクション] → [.csv 形式でダウンロード] で保存した CSV ファイル
    (1 ファイル = 1 グラフ) をフォルダーにまとめておき、このスクリプトに渡すと次のシートを持つ
    Excel ブック (.xlsx) を作成します。

      ダッシュボード     : すべてのグラフを CloudWatch ダッシュボード風に並べたシート (A4 横で印刷できる)
      一覧               : グラフ / 系列ごとの統計 (最小・最大・平均など) と各シートへのリンク
      (グラフごとのシート): 時系列データの表 + 拡大グラフ + 系列ごとの統計
      グラフ用データ     : グラフが参照するデータ (非表示シート)

    ・AWS CLI / AWS SDK は使用しません。AWS への接続も一切行いません (ローカルの CSV と Excel のみ)。
    ・Excel などで開いたままの CSV も読み込めます。
    ・CSV のレイアウト (時刻が縦方向 / 横方向 / 縦持ち形式)、文字コード (UTF-8 / UTF-8 BOM /
      Shift_JIS / UTF-16)、区切り文字 (カンマ / タブ / セミコロン)、時刻の書式 (ISO 8601 /
      yyyy/MM/dd HH:mm / M/d/yyyy h:mm AM / エポック秒・ミリ秒 など) は自動判定します。
    ・CloudWatch と同様に、データ欠損 (期間の抜け) は線を途切れさせ、孤立したデータ点は点で表示します。
    ・系列の色は CloudWatch の既定の配色 (#1f77b4, #ff7f0e, #2ca02c ...) を使用します。

.PARAMETER InputPath
    CSV を保存したフォルダー、または CSV ファイルのパス (複数指定可)。
    省略すると、フォルダー / CSV ファイル選択および主要オプションを設定できるダイアログを表示します。

.PARAMETER OutputPath
    出力する .xlsx のパス、または出力先フォルダー (まだ無いフォルダーは、末尾に \ を付けると作成します)。
    省略時は入力フォルダー内に「CloudWatchMetrics_<フォルダー名>_yyyyMMdd_HHmmss.xlsx」を作成します。
    同名のファイルが既にある場合は末尾に連番を追加し、元のファイルを残します。

.PARAMETER Recurse
    サブフォルダー内の CSV も対象にします。

.PARAMETER TimeZone
    グラフと表に使う時刻のタイムゾーン。
      Local (既定) : タイムゾーン情報付きの時刻 (例: 2026-12-01T00:00:00Z) を PC のローカル時刻 (日本なら JST) に変換
      UTC          : タイムゾーン情報付きの時刻を UTC に変換
      AsIs         : 変換せず CSV に書かれた時刻のまま使用
    タイムゾーン情報の無い時刻 (例: 2026/12/01 09:00) は、時刻列の見出しに "(UTC)" や "(JST)" 等が
    ある場合はそれを解釈し、見出しにも無い場合は -AssumeUtc を指定しない限り変換しません。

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
    設定ダイアログで CSV フォルダー (または複数の CSV ファイル) とオプションを選び、Excel ブックを作成して開きます。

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
$script:VisualBasicLoaded = $false
$script:FastCoreState = 0   # 0=未試行, 1=利用可能, -1=利用不可 (AppLocker 等)
# この文字数以上の CSV は、解析・列判定・縦持ち/横方向の集計に C# の高速経路を使う。
# 小さな CSV ではコンパイル時間の方が長いため、従来どおり PowerShell だけで処理する。
$script:FastCoreMinChars = 100000
$script:ColorCache = @{}

# CloudWatch の既定の系列色 (D3 category10 → category20 の淡色)
$script:CwPalette = @(
    '#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', '#8c564b', '#e377c2', '#7f7f7f', '#bcbd22', '#17becf',
    '#aec7e8', '#ffbb78', '#98df8a', '#ff9896', '#c5b0d5', '#c49c94', '#f7b6d2', '#c7c7c7', '#dbdb8d', '#9edae5'
)

# コンソール (Cloudscape) 風の配色
$script:ColorTitle     = '#16191f'   # 見出し文字
$script:ColorText      = '#5f6b7a'   # 軸ラベル・凡例
$script:ColorGrid      = '#e9ebed'   # 目盛線
$script:ColorAxis      = '#b6bec9'   # X 軸の線
$script:ColorBorder    = '#d1d5db'   # ウィジェット枠
$script:ColorDashBack  = '#f2f3f3'   # ダッシュボード背景
$script:ColorHeadBack  = '#232f3e'   # 表の見出し背景
$script:ColorHeadText  = '#ffffff'
$script:ColorLink      = '#0972d3'

# グラフ用データ (非表示シート) の名前
$script:ChartDataSheetBase = 'グラフ用データ'
# Excel の 1 つのグラフに表示できる系列数の上限 (孤立点用の補助系列も含む)
$script:MaxChartSeries = 255

# Excel 定数
$xl = @{
    XYScatterLinesNoMarkers = 75
    ScatterChartStyle       = 240      # 散布図の標準スタイル (線幅 1.5pt・マーカーなし・枠線 0.75pt)
    Columns                 = 2        # xlColumns: 1 列 = 1 系列
    Category                = 1
    Value                   = 2
    LegendBottom            = -4107
    NotPlotted              = 1
    MarkerCircle            = 8
    LineStyleNone           = -4142
    TickNone                = -4142
    TickOutside             = 3
    TickLabelLow            = -4134
    AxisCrossesMinimum      = 4
    Horizontal              = -4128
    SingleSheetWorkbook     = -4167    # xlWBATWorksheet: シート 1 枚のブック
    OpenXmlWorkbook         = 51
    SheetHidden             = 0
    Landscape               = 2
    PaperA4                 = 9
    HAlignCenter            = -4108
    VAlignCenter            = -4108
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
    $cached = $script:ColorCache[$Hex]
    if ($null -ne $cached) { return [int]$cached }
    $h = $Hex.TrimStart('#')
    $r = [Convert]::ToInt32($h.Substring(0, 2), 16)
    $g = [Convert]::ToInt32($h.Substring(2, 2), 16)
    $b = [Convert]::ToInt32($h.Substring(4, 2), 16)
    $bgr = [int]($r + ($g * 256) + ($b * 65536))
    $script:ColorCache[$Hex] = $bgr
    return $bgr
}

# ファイル名の自然順ソート用キー ("2_a" < "10_a")
function Get-NaturalSortKey {
    param([string]$Name)
    return [regex]::Replace($Name.ToLowerInvariant(), '\d+', { param($m) $m.Value.PadLeft(20, '0') })
}

# 秒数 → 「5 分」「1 時間 30 分」などの表記
function Format-Duration {
    param([double]$Seconds)
    if ($Seconds -le 0 -or [double]::IsNaN($Seconds) -or [double]::IsInfinity($Seconds)) { return '不明' }
    if ($Seconds -ne [Math]::Floor($Seconds) -or $Seconds -gt 9e15) { return ('{0} 秒' -f $Seconds.ToString('0.###', $script:Inv)) }
    $rest = [long]$Seconds
    $parts = New-Object 'System.Collections.Generic.List[string]'
    foreach ($unit in @(@(86400, '日'), @(3600, '時間'), @(60, '分'), @(1, '秒'))) {
        $q = [long][Math]::Floor($rest / [long]$unit[0])
        if ($q -gt 0) { $parts.Add(('{0} {1}' -f $q, $unit[1])) }
        $rest -= $q * [long]$unit[0]
    }
    return ($parts -join ' ')
}

# シート名の先頭・末尾に使えない文字。PowerShell は曲線の引用符も文字列の区切りとみなすため、文字コードで書く
$script:SheetNameEdgeChars = [char[]]@(0x20, 0x27, 0x2018, 0x2019, 0x3000, 0xFF07)

# UTF-16 サロゲートペア (絵文字など) を分断せずに、先頭から指定の文字数までを取り出す
function Get-SafeSheetSlice {
    param([string]$Text, [int]$MaxLen)
    if ($Text.Length -le $MaxLen) { return $Text }
    $len = $MaxLen
    if ($len -gt 0 -and [char]::IsHighSurrogate($Text[$len - 1])) { $len-- }
    return $Text.Substring(0, $len)
}

# Excel は「ABC」と「ＡＢＣ」、「ガ」と「ｶﾞ」のような全角・半角の違いを同じシート名とみなすため、そろえて比べる
function Get-SheetNameKey {
    param([string]$Name)
    try { $Name = $Name.Normalize([System.Text.NormalizationForm]::FormKC) } catch { }   # 不正な文字列は正規化できない
    return $Name.ToUpperInvariant()
}

# Excel のシート名として使える文字列に変換 (31 文字以内・禁止文字の置換・重複回避)
function Get-UniqueSheetName {
    param(
        [string]$Name,
        [System.Collections.Generic.HashSet[string]]$Used
    )
    # 制御文字と Excel の禁止文字を置換する (! は数式の参照区切り)。
    # 日本語版 Excel は全角の「：／？＊［］＼￥」も拒否する。ファイル名には使えるため、そのまま渡すと変換全体が失敗する
    $n = (($Name -replace '[\x00-\x1F\x7F]', ' ') -replace '[\\/\?\*\[\]:！!：／？＊［］＼￥]', '_').Trim($script:SheetNameEdgeChars)
    $n = (Get-SafeSheetSlice -Text $n -MaxLen 31).Trim($script:SheetNameEdgeChars)
    if ([string]::IsNullOrWhiteSpace($n)) { $n = 'グラフ' }
    # 変更履歴用に予約されている名前 (日本語版は「履歴」)
    if ($n -ieq 'History' -or $n -eq '履歴') { $n += '_' }
    $candidate = $n
    $i = 2
    while (-not $Used.Add((Get-SheetNameKey $candidate))) {
        $suffix = '(' + $i + ')'
        $base = (Get-SafeSheetSlice -Text $n -MaxLen (31 - $suffix.Length)).TrimStart($script:SheetNameEdgeChars)
        if ([string]::IsNullOrWhiteSpace($base)) { $base = 'グラフ' }
        $candidate = $base + $suffix
        $i++
    }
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

# 行・列の番号からセル範囲のアドレス ("B5:D20") を作る。Range(Cells, Cells) より Excel の呼び出しが 2 回少なくて済む
function Get-RangeAddress {
    param([int]$Row1, [int]$Col1, [int]$Row2, [int]$Col2)
    return ('{0}{1}:{2}{3}' -f (Get-ColumnLetter $Col1), $Row1, (Get-ColumnLetter $Col2), $Row2)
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
    # Excel などで開いたままの CSV も読めるよう、共有モードで開く (File.ReadAllBytes は「使用中」で失敗する)
    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    $stream = [System.IO.FileStream]::new($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share, 65536)
    try {
        $buffer = [System.IO.MemoryStream]::new([int]$stream.Length)
        $stream.CopyTo($buffer)
        $bytes = $buffer.ToArray()
    }
    finally { $stream.Dispose() }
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
$script:RxCultureDecimal = [regex]::new('^[+-]?\d+(?:[.,]\d+)+(?:[eE][+-]?\d+)?\s*%?$', $rxOpt)
$script:RxIsoDotDate = [regex]::new('^\d{4}\.\d{1,2}\.\d{1,2}$', $rxOpt)
$script:RxDeThousands = [regex]::new('^[+-]?\d{1,3}(?:\.\d{3}){2,}(?:,\d+)?\s*%?$', $rxOpt)
$script:RxEnThousands = [regex]::new('^[+-]?\d{1,3}(?:,\d{3}){2,}(?:\.\d+)?\s*%?$', $rxOpt)
$script:RxSingleCommaThousands = [regex]::new('^[+-]?[1-9]\d{0,2},\d{3}\s*%?$', $rxOpt)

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
    param([string]$Text, [bool]$UseFast = $false)
    # 横方向の長い見出し (64KB 超) やメタ情報行が多い CSV でも複数行を取得する
    $lines = New-Object 'System.Collections.Generic.List[string]'
    $pos = 0
    $len = $Text.Length
    $maxScanChars = [Math]::Min($len, 524288)
    while ($pos -lt $maxScanChars -and $lines.Count -lt 40) {
        $nl = $Text.IndexOfAny([char[]]@("`r", "`n"), $pos)
        if ($nl -lt 0) {
            $seg = $Text.Substring($pos)
            $pos = $len
        }
        else {
            $seg = $Text.Substring($pos, $nl - $pos)
            if ($Text[$nl] -eq "`r" -and ($nl + 1) -lt $len -and $Text[$nl + 1] -eq "`n") { $pos = $nl + 2 }
            else { $pos = $nl + 1 }
        }
        if ($seg.Trim().Length -gt 0) { $lines.Add($seg) }
    }
    if ($lines.Count -eq 0) { return ',' }
    # 候補の文字が 1 種類しか現れない CSV (通常の CloudWatch の CSV) は、行ごとの採点をせずに決まる
    $headJoined = ($lines -join "`n")
    $present = @(@(',', "`t", ';') | Where-Object { $headJoined.IndexOf([char]$_) -ge 0 })
    if ($present.Count -eq 0) { return ',' }
    if ($present.Count -eq 1) { return $present[0] }
    $best = ','
    $bestTime = -1
    $bestNum = -1
    $bestFreq = -1
    $bestCols = [int]::MaxValue
    foreach ($d in $present) {
        $counts = @{}
        $timeLines = 0
        $numLines = 0
        foreach ($line in $lines) {
            if ($UseFast) { $fields = [CwFastCore]::SplitLine($line, [char]$d) }
            else { $fields = Split-DelimitedLine -Line $line -Delimiter $d }
            $c = $fields.Length
            # 1 列のみのメタ情報行が多数あっても、複数列のデータ行の列数一致を優先して評価する
            if ($c -ge 2) {
                if ($counts.ContainsKey($c)) { $counts[$c]++ } else { $counts[$c] = 1 }
            }
            $hasTime = $false
            $hasNum = $false
            $fieldLim = [Math]::Min($c, 60)
            for ($fi = 0; $fi -lt $fieldLim; $fi++) {
                $u = $fields[$fi].Trim()
                if ($u.Length -eq 0) { continue }
                # 英語の月名や GMT を含め、読み込み時と同じ時刻書式を使う。
                if (-not $hasTime -and $u.Length -ge 8 -and $u.Length -le 80) {
                    if ($script:RxFastTime.IsMatch($u) -or $script:RxEpoch.IsMatch($u)) { $hasTime = $true }
                    else {
                        foreach ($rx in $script:RxTimePatterns) {
                            if ($rx.IsMatch($u)) { $hasTime = $true; break }
                        }
                    }
                }
                if (-not $hasNum -and $script:RxDelimNum.IsMatch($u)) { $hasNum = $true }
                if ($hasTime -and $hasNum) { break }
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
        # 時刻行 → 数値行 → 列数の一致回数 → 過分割回避 (列数が少ない方) の順で比較
        $better = $false
        if ($timeLines -gt $bestTime) { $better = $true }
        elseif ($timeLines -eq $bestTime) {
            if ($numLines -gt $bestNum) { $better = $true }
            elseif ($numLines -eq $bestNum) {
                if ($modeFreq -gt $bestFreq) { $better = $true }
                elseif ($modeFreq -eq $bestFreq -and $modeCount -lt $bestCols) { $better = $true }
            }
        }
        if ($better) {
            $bestTime = $timeLines; $bestNum = $numLines; $bestFreq = $modeFreq; $bestCols = $modeCount
            $best = $d
        }
    }
    return $best
}

# 小数点の判定。区切りがセミコロンだからといってドイツ語書式にはしない。
# de-DE は "13.916" を 13916 と読むため、ピリオド小数のメトリクスが桁違いになる。
# IP アドレス (10.0.1.5) やカンマ区切り CSV 内の桁区切り整数 ("1,234") も誤判定しない。
function Get-CwNumberCulture {
    param($Rows, [string]$Delimiter = ',', [bool]$UseFast = $false)
    if ($UseFast) {
        if ([CwFastCore]::PreferCommaDecimal($Rows, ($Delimiter -eq ','))) { return [System.Globalization.CultureInfo]::GetCultureInfo('de-DE') }
        return $script:Inv
    }
    $dotDec = 0
    $commaDec = 0
    for ($r = 0; $r -lt $Rows.Count; $r++) {
        foreach ($t in $Rows[$r]) {
            if ($t.Length -lt 2 -or (-not $t.Contains('.') -and -not $t.Contains(','))) { continue }
            if (-not $script:RxCultureDecimal.IsMatch($t) -or $script:RxIsoDotDate.IsMatch($t)) { continue }
            $dot = $t.LastIndexOf('.')
            $comma = $t.LastIndexOf(',')
            if ($comma -lt 0 -and $dot -ne $t.IndexOf('.')) {
                # 複数のピリオド: 3 桁ずつの千区切り (1.234.567) のみドイツ式とみなす (10.0.1.5 等を除外)
                if ($script:RxDeThousands.IsMatch($t)) { $commaDec++ }
            }
            elseif ($dot -lt 0 -and $comma -ne $t.IndexOf(',')) {
                # 複数のカンマ: 3 桁ずつの千区切り (1,234,567) のみ英語式とみなす
                if ($script:RxEnThousands.IsMatch($t)) { $dotDec++ }
            }
            elseif ($comma -ge 0 -and $dot -ge 0) {
                if ($comma -gt $dot) { $commaDec++ } else { $dotDec++ }
            }
            elseif ($comma -ge 0) {
                # カンマ区切り CSV 内の "1,234" は Excel の千区切り整数の可能性が高いため中立扱い
                if ($Delimiter -eq ',' -and $script:RxSingleCommaThousands.IsMatch($t)) { continue }
                $commaDec++
            }
            else {
                $dotDec++
            }
            if (($dotDec + $commaDec) -ge 300) { break }
        }
        if (($dotDec + $commaDec) -ge 300 -or ($r -ge 299 -and ($dotDec + $commaDec) -gt 0)) { break }
    }
    if ($commaDec -gt $dotDec) { return [System.Globalization.CultureInfo]::GetCultureInfo('de-DE') }
    return $script:Inv
}

# CSV テキスト → 行 (string[]) のリスト。引用符・改行入りフィールドにも対応
function ConvertFrom-CsvTextRows {
    param([string]$Text, [string]$Delimiter, [bool]$UseFast = $false)
    if ($UseFast) {
        # 引用符の異常などが無い通常の CSV は C# で一括解析する (TextFieldParser と同じ結果)。
        $fastRows = $null
        if ([CwFastCore]::TryParseCsvSimple($Text, [char]$Delimiter, [ref]$fastRows)) { return , $fastRows }
    }
    if (-not $script:VisualBasicLoaded) {
        Add-Type -AssemblyName Microsoft.VisualBasic
        $script:VisualBasicLoaded = $true
    }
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
        if ($bad -gt 0) { Write-Warn ('{0}: CSV の形式として読み取れない行 (引用符の対応が取れていない など) が {1} 行あったため、読み飛ばしました。' -f $script:CurrentFileName, $bad) }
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

# Z / +09:00 / UTC+9 / GMT+0900 / UTC / JST。カッコ付き (UTC+09:00) も可
$zoneName = 'Z|(?:UTC|GMT)?\s*[+-]\d{1,2}(?::?\d{2})?|UTC|GMT|JST'
$zone = '(?:\s*(?:(?<z>' + $zoneName + ')|[(（]\s*(?<z>' + $zoneName + ')\s*[)）]))?'
$hms = '(?<h>\d{1,2}):(?<mi>\d{2})(?::(?<s>\d{2})(?:[.,](?<f>\d{1,9}))?)?'
$script:RxTimePatterns = @(
    # 2026-12-01T09:00:00.000Z / 2026/12/01 09:00 / 2026/12/1 9:00 AM / 2026/12/1 午前 9:00 / 2026.12.01 9:00:00+09:00 / 2026-12-01
    [regex]::new('^(?<y>\d{4})[-/.](?<mo>\d{1,2})[-/.](?<d>\d{1,2})(?:(?:T|\s+)(?:(?<jp>午前|午後)\s*)?' + $hms + '(?:\s*(?<ap>[AP]M))?)?' + $zone + '$', $rxOpt),
    # 12/1/2026 9:00:00 PM (米国式 / 欧州式 dd/MM/yyyy)
    [regex]::new('^(?<mo>\d{1,2})/(?<d>\d{1,2})/(?<y>\d{4})(?:,?\s+' + $hms + '(?:\s*(?<ap>[AP]M))?)?' + $zone + '$', $rxOpt),
    # Tue Dec 01 2026 09:00:00 GMT+0900 (日本標準時) / Dec 1, 2026, 9:00:00 AM / Dec 1, 2026
    [regex]::new('^(?:[A-Za-z]{3,9},?\s+)?(?<mon>[A-Za-z]{3,9})\.?\s+(?<d>\d{1,2}),?\s+(?<y>\d{4})(?:,?\s+' + $hms + '(?:\s*(?<ap>[AP]M))?)?' + $zone + '(?:\s*\(.*\))?$', $rxOpt),
    # Tue, 01 Dec 2026 00:00:00 GMT / 01-Dec-2026 09:00 AM / 01-Dec-2026
    [regex]::new('^(?:[A-Za-z]{3,9},?\s+)?(?<d>\d{1,2})[\s-](?<mon>[A-Za-z]{3,9})[\s-](?<y>\d{4})(?:,?\s+' + $hms + '(?:\s*(?<ap>[AP]M))?)?' + $zone + '(?:\s*\(.*\))?$', $rxOpt),
    # 2026年12月1日 9:00 / 2026年12月1日 午前9時00分30秒
    [regex]::new('^(?<y>\d{4})年\s*(?<mo>\d{1,2})月\s*(?<d>\d{1,2})日\s*(?:\([^)]*\)\s*)?(?:(?:(?<jp>午前|午後)\s*)?(?<h>\d{1,2})(?::|時)\s*(?<mi>\d{1,2})分?(?:\s*(?::)?(?<s>\d{1,2})(?:[.,](?<f>\d{1,9}))?秒?)?)?' + $zone + '$', $rxOpt)
)
$script:RxOffset = [regex]::new('(?<sign>[+-])(?<oh>\d{1,2})(?::?(?<om>\d{2}))?$', $rxOpt)
$script:RxEpoch = [regex]::new('^(?<sec>\d{10})(?:\.\d+)?$|^(?<ms>\d{13})$', $rxOpt)
$script:RxSlashDate = [regex]::new('^(?<a1>\d{1,2})/(?<a2>\d{1,2})/(?<y>\d{4})\b', $rxOpt)
$script:RxHeaderTz = [regex]::new('[(（](?<tz>[^()（）]+)[)）]\s*$', $rxOpt)
$script:TzAbbrevMap = @{
    utc = 0; gmt = 0; jst = 540; kst = 540; cst = -360; cdt = -300; est = -300; edt = -240; mst = -420; mdt = -360; pst = -480; pdt = -420; cet = 60; cest = 120; ist = 330; sgt = 480; aest = 600; aedt = 660
    '日本時間' = 540; '日本標準時' = 540; '協定世界時' = 0
}

# 解析状況 (ファイルごとにリセット)
$script:SeenZoned = $false
$script:SeenNaive = $false
$script:HeaderOffsetMinutes = $null
# TryParse 単体では時刻だけの文字列に実行日を補う。年から始まる完全な日時に限定する。
$script:RxFastTime = [regex]::new('^\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[T ]\d{1,2}:\d{2}(?::\d{2}(?:\.(?<frac>\d{1,9}))?)?)?(?<zone>Z|[+-]\d{2}:?\d{2})?$', $rxOpt)

# 見出しのカッコ内 (例: "Timestamp (UTC)", "日時 (JST)", "Time (UTC+09:00)") からオフセット (分) を取得
function Get-HeaderTimeZoneOffset {
    param([string]$HeaderText)
    if ([string]::IsNullOrWhiteSpace($HeaderText)) { return $null }
    $m = $script:RxHeaderTz.Match($HeaderText.Trim())
    if (-not $m.Success) { return $null }
    $tz = $m.Groups['tz'].Value.Trim()
    $lower = $tz.ToLowerInvariant()
    if ($script:TzAbbrevMap.ContainsKey($lower)) { return [int]$script:TzAbbrevMap[$lower] }
    if ($tz -match '^(?:(?:UTC|GMT)\s*)?(?<sign>[+-])(?<oh>\d{1,2})(?::?(?<om>\d{2}))?$') {
        $oh = [int]$Matches['oh']
        $om = if ($Matches['om']) { [int]$Matches['om'] } else { 0 }
        $off = $oh * 60 + $om
        if ($om -ge 60 -or $off -gt 840) { return $null }
        if ($Matches['sign'] -eq '-') { $off = -$off }
        return [int]$off
    }
    return $null
}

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
    if (-not $AssumeUtc -and $null -ne $script:HeaderOffsetMinutes) {
        $script:SeenZoned = $true
        if ($TimeZone -eq 'AsIs') { return $ClockTime }
        $utc = [datetime]::SpecifyKind($ClockTime.AddMinutes(-[int]$script:HeaderOffsetMinutes), [System.DateTimeKind]::Utc)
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
    param([string]$Text, [bool]$DayFirst = $false)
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
            $isYearFirst = ($t.Length -ge 5 -and $t[0] -ge '0' -and $t[0] -le '9' -and $t[1] -ge '0' -and $t[1] -le '9' -and $t[2] -ge '0' -and $t[2] -le '9' -and $t[3] -ge '0' -and $t[3] -le '9' -and ($t[4] -lt '0' -or $t[4] -gt '9'))
            if (-not $isYearFirst -and -not $g['mon'].Success -and ($DayFirst -or ($mo -gt 12 -and $d -le 12))) {
                $tmp = $mo; $mo = $d; $d = $tmp
            }
            $h = 0; $mi = 0; $s = 0
            if ($g['h'].Success) { $h = [int]$g['h'].Value; $mi = [int]$g['mi'].Value }
            if ($g['s'].Success) { $s = [int]$g['s'].Value }
            if ($g['jp'].Success -and $g['ap'].Success) { return $null }
            if ($g['ap'].Success) {
                if ($h -lt 1 -or $h -gt 12) { return $null }
                if ($h -eq 12) { $h = 0 }
                if ($g['ap'].Value.ToUpperInvariant() -eq 'PM') { $h += 12 }
            }
            elseif ($g['jp'].Success) {
                if ($h -lt 0 -or $h -gt 12) { return $null }
                if ($h -eq 12) { $h = 0 }
                if ($g['jp'].Value -eq '午後') { $h += 12 }
            }
            if ($y -lt 1971 -or $y -gt 2200) { return $null }
            if ($h -eq 24 -and $mi -eq 0 -and $s -eq 0 -and (-not $g['f'].Success -or $g['f'].Value -match '^0+$')) {
                $dt = [datetime]::new($y, $mo, $d).AddDays(1)
            }
            else {
                $dt = [datetime]::new($y, $mo, $d, $h, $mi, $s)
                if ($g['f'].Success) {
                    # 0.1234567 秒を double 経由で ticks にすると 1 tick ずれることがある
                    $frac = $g['f'].Value
                    if ($frac.Length -gt 7) { $frac = $frac.Substring(0, 7) }
                    $dt = $dt.AddTicks([long]$frac.PadRight(7, '0'))
                }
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
                $minutes = if ($om.Groups['om'].Success) { [int]$om.Groups['om'].Value } else { 0 }
                $offset += $minutes
                if ($minutes -ge 60 -or $offset -gt 840) { return $null }
                if ($om.Groups['sign'].Value -eq '-') { $offset = -$offset }
            }
            elseif ($script:TzAbbrevMap.ContainsKey($g['z'].Value)) { $offset = [int]$script:TzAbbrevMap[$g['z'].Value] }
        }
        return (Convert-ToDisplayTime -ClockTime $dt -HasZone $hasZone -OffsetMinutes $offset)
    }
    return $null
}

# 「数字/数字/年」が 日/月/年 (true) か 月/日/年 (false) かを、列全体の日付から判定する。
# 13 以上の数字があれば確定する。どちらとも読める日付だけの場合は、全体の期間が短くなる読み方を採用する
# (12 月 1～3 日の dd/MM を 1 月 12 日・2 月 12 日・3 月 12 日と読むと、連続したデータが月単位に散らばるため)
function Test-CwDayFirst {
    param([System.Collections.Generic.List[string]]$Texts)
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    $mdMin = [datetime]::MaxValue; $mdMax = [datetime]::MinValue
    $dmMin = [datetime]::MaxValue; $dmMax = [datetime]::MinValue
    foreach ($text in $Texts) {
        if ([string]::IsNullOrEmpty($text) -or $text.IndexOf('/') -lt 0) { continue }
        $m = $script:RxSlashDate.Match($text.Trim())
        if (-not $m.Success -or -not $seen.Add($m.Value)) { continue }
        $a1 = [int]$m.Groups['a1'].Value
        $a2 = [int]$m.Groups['a2'].Value
        $y = [int]$m.Groups['y'].Value
        if ($a1 -gt 12 -and $a2 -le 12) { return $true }
        if ($a2 -gt 12 -and $a1 -le 12) { return $false }
        if ($a1 -lt 1 -or $a2 -lt 1 -or $a1 -gt 12 -or $y -lt 1) { continue }
        $md = [datetime]::new($y, $a1, $a2)
        $dm = [datetime]::new($y, $a2, $a1)
        if ($md -lt $mdMin) { $mdMin = $md }
        if ($md -gt $mdMax) { $mdMax = $md }
        if ($dm -lt $dmMin) { $dmMin = $dm }
        if ($dm -gt $dmMax) { $dmMax = $dm }
    }
    return ($mdMax -ge $mdMin -and ($dmMax - $dmMin) -lt ($mdMax - $mdMin))
}

# ISO 形式などは一括で高速解析し、それ以外は個別の書式に従う。
function ConvertTo-CwDateTimeBulk {
    param([System.Collections.Generic.List[string]]$Texts, [bool]$Epoch)
    $result = [object[]]::new($Texts.Count)
    $inv = $script:Inv
    $styles = [System.Globalization.DateTimeStyles]::AllowWhiteSpaces
    $local = [System.TimeZoneInfo]::Local
    $unspec = [System.DateTimeKind]::Unspecified
    $hdrOff = $script:HeaderOffsetMinutes
    if (-not $Epoch -and (Test-CwFastCore $Texts.Count 2000)) {
        $fastRes = $null
        $sz = $false
        $sn = $false
        $dayFirst = [CwFastCore]::DetectDayFirst($Texts, $script:RxSlashDate)
        [CwFastCore]::ParseDates($Texts, [regex[]]$script:RxTimePatterns, $script:RxOffset, $script:MonthMap, $script:TzAbbrevMap, $dayFirst,
            $TimeZone, [bool]$AssumeUtc, ($null -ne $hdrOff), $(if ($null -ne $hdrOff) { [int]$hdrOff } else { 0 }), [ref]$fastRes, [ref]$sz, [ref]$sn)
        if ($sz) { $script:SeenZoned = $true }
        if ($sn) { $script:SeenNaive = $true }
        return , $fastRes
    }
    $dayFirst = (-not $Epoch) -and (Test-CwDayFirst -Texts $Texts)
    for ($i = 0; $i -lt $Texts.Count; $i++) {
        $raw = $Texts[$i]
        if ([string]::IsNullOrWhiteSpace($raw)) { continue }
        $s = $raw.Trim()
        if ($Epoch) { $result[$i] = ConvertFrom-CwEpoch $s; continue }
        $m = $script:RxFastTime.Match($s)
        if ($m.Success) {
            $parseStr = $s
            $fg = $m.Groups['frac']
            if ($fg.Success -and $fg.Length -gt 7) {
                $parseStr = $s.Substring(0, $fg.Index + 7) + $s.Substring($fg.Index + $fg.Length)
            }
            if ($m.Groups['zone'].Success) {
                $dto = [System.DateTimeOffset]::MinValue
                if ([System.DateTimeOffset]::TryParse($parseStr, $inv, $styles, [ref]$dto) -and $dto.Year -ge 1971 -and $dto.Year -le 2200) {
                    $script:SeenZoned = $true
                    if ($TimeZone -eq 'Local') { $result[$i] = [datetime]::SpecifyKind([System.TimeZoneInfo]::ConvertTimeFromUtc($dto.UtcDateTime, $local), $unspec) }
                    elseif ($TimeZone -eq 'UTC') { $result[$i] = [datetime]::SpecifyKind($dto.UtcDateTime, $unspec) }
                    else { $result[$i] = $dto.DateTime }
                    continue
                }
            }
            else {
                $dt = [datetime]::MinValue
                if ([datetime]::TryParse($parseStr, $inv, $styles, [ref]$dt) -and $dt.Year -ge 1971 -and $dt.Year -le 2200) {
                    if (-not $AssumeUtc -and $null -ne $hdrOff) {
                        $script:SeenZoned = $true
                        if ($TimeZone -ne 'AsIs') {
                            $utc = [datetime]::SpecifyKind($dt.AddMinutes(-[int]$hdrOff), [System.DateTimeKind]::Utc)
                            if ($TimeZone -eq 'UTC') { $dt = [datetime]::SpecifyKind($utc, $unspec) }
                            else { $dt = [datetime]::SpecifyKind([System.TimeZoneInfo]::ConvertTimeFromUtc($utc, $local), $unspec) }
                        }
                    }
                    else {
                        $script:SeenNaive = $true
                        if ($AssumeUtc -and $TimeZone -eq 'Local') {
                            $dt = [datetime]::SpecifyKind([System.TimeZoneInfo]::ConvertTimeFromUtc([datetime]::SpecifyKind($dt, [System.DateTimeKind]::Utc), $local), $unspec)
                        }
                    }
                    $result[$i] = $dt
                    continue
                }
            }
        }
        $result[$i] = ConvertTo-CwDateTime -Text $s -DayFirst $dayFirst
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

function Get-CwDeclaredPeriod {
    param($Row, [int]$Column)
    if ($null -eq $Row) { return 0.0 }
    $raw = (Get-Cell $Row $Column).Trim()
    $seconds = 0L
    if ([long]::TryParse($raw, [Globalization.NumberStyles]::None, $script:Inv, [ref]$seconds) -and $seconds -gt 0 -and $seconds -le 31536000) {
        return [double]$seconds
    }
    return 0.0
}

function New-SeriesBuilder {
    param([string]$Label, [string]$Unit, [double]$DeclaredPeriod = 0)
    return [pscustomobject]@{
        Label  = $Label
        Unit   = $Unit
        DeclaredPeriod = $DeclaredPeriod
        Times  = New-Object 'System.Collections.Generic.List[datetime]'
        Values = New-Object 'System.Collections.Generic.List[double]'
    }
}

# 縦持ち形式の 1 系列分。表示名はラベル列の値 (値の列が複数あれば列名も付ける)
function New-CwLongSeriesBuilder {
    param([string[]]$Parts, [int]$NumCol, $NumCols, [int]$LabelColCount, [string[]]$Header, $Unit, [bool]$MixedUnits, [double]$DeclaredPeriod)
    $label = ($Parts -join ' ').Trim()
    if ($NumCols.Count -gt 1 -or $LabelColCount -eq 0) {
        $hn = (Get-Cell $Header $NumCol).Trim()
        if ($hn.Length -eq 0) { $hn = '値' + ($NumCols.IndexOf($NumCol) + 1) }
        $label = ($label + ' ' + $hn).Trim()
    }
    if ($label.Length -eq 0) { $label = '値' }
    $seriesUnit = $Unit
    if ($MixedUnits) { $seriesUnit = $Parts[-1] }
    return (New-SeriesBuilder -Label $label -Unit $seriesUnit -DeclaredPeriod $DeclaredPeriod)
}

# 大容量 CSV / 多系列向けに C# の高速ループを遅延コンパイルする。
# AppLocker 等で csc.exe が使えない環境では PowerShell 実装へ自動でフォールバックする。
function Initialize-CwFastCore {
    if ($script:FastCoreState -eq 1) { return $true }
    if ($script:FastCoreState -eq -1) { return $false }
    if ([System.Type]::GetType('CwFastCore', $false) -ne $null) {
        $script:FastCoreState = 1
        return $true
    }
    try {
        Add-Type -Language CSharp -TypeDefinition @'
using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

public static class CwFastCore {
    private static readonly Regex RxFast = new Regex(
        @"^\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[T ]\d{1,2}:\d{2}(?::\d{2}(?:\.(?<frac>\d{1,9}))?)?)?(?<zone>Z|[+-]\d{2}:?\d{2})?$",
        RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    private static bool ToInt(Group g, out int value) {
        return int.TryParse(g.Value, NumberStyles.None, Inv, out value);
    }

    private static bool IsAsciiDigit(char c) { return c >= '0' && c <= '9'; }

    // 「数字/数字/年」が日/月/年かどうかを列全体から判定する (Test-CwDayFirst と同じ規則)
    public static bool DetectDayFirst(List<string> texts, Regex slashDate) {
        var seen = new Dictionary<string, bool>();
        DateTime mdMin = DateTime.MaxValue, mdMax = DateTime.MinValue, dmMin = DateTime.MaxValue, dmMax = DateTime.MinValue;
        for (int i = 0; i < texts.Count; i++) {
            string text = texts[i];
            if (string.IsNullOrEmpty(text) || text.IndexOf('/') < 0) continue;
            Match m = slashDate.Match(text.Trim());
            if (!m.Success || seen.ContainsKey(m.Value)) continue;
            seen[m.Value] = true;
            int a1, a2, y;
            if (!ToInt(m.Groups["a1"], out a1) || !ToInt(m.Groups["a2"], out a2) || !ToInt(m.Groups["y"], out y)) continue;
            if (a1 > 12 && a2 <= 12) return true;
            if (a2 > 12 && a1 <= 12) return false;
            if (a1 < 1 || a2 < 1 || a1 > 12 || y < 1) continue;
            DateTime md = new DateTime(y, a1, a2), dm = new DateTime(y, a2, a1);
            if (md < mdMin) mdMin = md;
            if (md > mdMax) mdMax = md;
            if (dm < dmMin) dmMin = dm;
            if (dm > dmMax) dmMax = dm;
        }
        return mdMax >= mdMin && (dmMax - dmMin) < (mdMax - mdMin);
    }

    // ISO 形式の日時。オフセットの単位は分
    private static bool TryParseIsoDate(string s, out DateTime clock, out bool zoned, out int offset) {
        clock = DateTime.MinValue;
        zoned = false;
        offset = 0;
        Match m = RxFast.Match(s);
        if (!m.Success) return false;
        Group fg = m.Groups["frac"];
        if (fg.Success && fg.Length > 7) s = s.Substring(0, fg.Index + 7) + s.Substring(fg.Index + fg.Length);
        if (m.Groups["zone"].Success) {
            DateTimeOffset dto;
            if (!DateTimeOffset.TryParse(s, Inv, DateTimeStyles.AllowWhiteSpaces, out dto)) return false;
            clock = dto.DateTime;
            zoned = true;
            offset = (int)dto.Offset.TotalMinutes;
        } else if (!DateTime.TryParse(s, Inv, DateTimeStyles.AllowWhiteSpaces, out clock)) {
            return false;
        }
        return clock.Year >= 1971 && clock.Year <= 2200;
    }

    // ISO 以外の書式の日時 (ConvertTo-CwDateTime と同じ規則)
    private static bool TryParseOtherDate(string t, Regex[] patterns, Regex offsetRx, IDictionary months, IDictionary zones,
        bool dayFirst, out DateTime clock, out bool zoned, out int offset)
    {
        clock = DateTime.MinValue;
        zoned = false;
        offset = 0;
        if (t.Length < 8 || t.Length > 80) return false;
        for (int p = 0; p < patterns.Length; p++) {
            Match m = patterns[p].Match(t);
            if (!m.Success) continue;
            GroupCollection g = m.Groups;
            int y, mo, d, h = 0, mi = 0, s = 0;
            if (!ToInt(g["y"], out y)) continue;
            bool named = g["mon"].Success;
            if (named) {
                string key = g["mon"].Value.Substring(0, 3);
                if (!months.Contains(key)) return false;
                mo = (int)months[key];
            } else if (!ToInt(g["mo"], out mo)) continue;
            if (!ToInt(g["d"], out d)) continue;
            // 年が先頭の書式 (2026-13-02) まで日と月を入れ替えると、別の日付になる
            bool yearFirst = IsAsciiDigit(t[0]) && IsAsciiDigit(t[1]) && IsAsciiDigit(t[2]) && IsAsciiDigit(t[3]) && !IsAsciiDigit(t[4]);
            if (!yearFirst && !named && (dayFirst || (mo > 12 && d <= 12))) { int swap = mo; mo = d; d = swap; }
            if (g["h"].Success && (!ToInt(g["h"], out h) || !ToInt(g["mi"], out mi))) continue;
            if (g["s"].Success && !ToInt(g["s"], out s)) continue;
            bool ap = g["ap"].Success, jp = g["jp"].Success;
            if (ap && jp) return false;
            if (ap || jp) {
                if (h > 12 || (ap && h < 1)) return false;
                if (h == 12) h = 0;
                if (ap ? g["ap"].Value.ToUpperInvariant() == "PM" : g["jp"].Value == "午後") h += 12;
            }
            if (y < 1971 || y > 2200) return false;
            if (mo < 1 || mo > 12 || d < 1 || d > DateTime.DaysInMonth(y, mo)) continue;
            string frac = g["f"].Success ? g["f"].Value : "";
            if (h == 24 && mi == 0 && s == 0 && frac.Trim('0').Length == 0) {
                clock = new DateTime(y, mo, d).AddDays(1);
            } else {
                if (h > 23 || mi > 59 || s > 59) continue;
                long ticks = 0;
                if (frac.Length > 7) frac = frac.Substring(0, 7);
                if (frac.Length > 0 && !long.TryParse(frac.PadRight(7, '0'), NumberStyles.None, Inv, out ticks)) continue;
                clock = new DateTime(y, mo, d, h, mi, s).AddTicks(ticks);
            }
            Group z = g["z"];
            if (z.Success) {
                zoned = true;
                Match om = offsetRx.Match(z.Value);
                if (om.Success) {
                    int oh, minutes = 0;
                    if (!ToInt(om.Groups["oh"], out oh) || (om.Groups["om"].Success && !ToInt(om.Groups["om"], out minutes))) return false;
                    offset = oh * 60 + minutes;
                    if (minutes >= 60 || offset > 840) return false;
                    if (om.Groups["sign"].Value == "-") offset = -offset;
                } else if (zones.Contains(z.Value)) {
                    offset = (int)zones[z.Value];
                }
            }
            return true;
        }
        return false;
    }

    // 日時の列を一括で読み、表示用のタイムゾーンに変換する (解析できない行は null のまま)
    public static void ParseDates(List<string> texts, Regex[] patterns, Regex offsetRx, IDictionary months, IDictionary zones, bool dayFirst,
        string timeZone, bool assumeUtc, bool hasHeaderOff, int headerOff, out object[] results, out bool seenZoned, out bool seenNaive)
    {
        int n = texts.Count;
        results = new object[n];
        seenZoned = false;
        seenNaive = false;
        TimeZoneInfo local = TimeZoneInfo.Local;
        bool toUtc = string.Equals(timeZone, "UTC", StringComparison.OrdinalIgnoreCase);
        bool asIs = string.Equals(timeZone, "AsIs", StringComparison.OrdinalIgnoreCase);
        for (int i = 0; i < n; i++) {
            if (string.IsNullOrWhiteSpace(texts[i])) continue;
            string s = texts[i].Trim();
            DateTime clock;
            bool zoned;
            int offset;
            if (!TryParseIsoDate(s, out clock, out zoned, out offset) &&
                !TryParseOtherDate(s, patterns, offsetRx, months, zones, dayFirst, out clock, out zoned, out offset)) continue;
            if (!zoned && !assumeUtc && hasHeaderOff) { zoned = true; offset = headerOff; }
            if (zoned) seenZoned = true; else seenNaive = true;
            if (!asIs && (zoned || (assumeUtc && !toUtc))) {
                clock = DateTime.SpecifyKind(clock.AddMinutes(-offset), DateTimeKind.Utc);
                if (!toUtc) clock = TimeZoneInfo.ConvertTimeFromUtc(clock, local);
            }
            results[i] = DateTime.SpecifyKind(clock, DateTimeKind.Unspecified);
        }
    }

    // Split-DelimitedLine と同じ規則で、引用符を考慮して 1 行を分割する
    public static string[] SplitLine(string line, char delim) {
        if (line.IndexOf('"') < 0) return line.Split(delim);
        var fields = new List<string>();
        var cur = new System.Text.StringBuilder();
        bool quoted = false;
        for (int i = 0; i < line.Length; i++) {
            char ch = line[i];
            if (ch == '"') {
                if (quoted && i + 1 < line.Length && line[i + 1] == '"') { cur.Append('"'); i++; continue; }
                quoted = !quoted;
            } else if (!quoted && ch == delim) {
                fields.Add(cur.ToString());
                cur.Length = 0;
            } else {
                cur.Append(ch);
            }
        }
        fields.Add(cur.ToString());
        return fields.ToArray();
    }

    public static bool HasSubMinuteTime(DateTime[] times) {
        for (int i = 0; i < times.Length; i++) {
            if (times[i].Second != 0 || times[i].Millisecond != 0) return true;
        }
        return false;
    }

    public static double GetPeriodSeconds(DateTime[] times, out bool isRepeated) {
        isRepeated = false;
        if (times == null || times.Length < 2) return 0.0;
        var freq = new Dictionary<long, int>();
        int cnt = 0;
        for (int i = 1; i < times.Length; i++) {
            long d = (long)Math.Round((times[i] - times[i - 1]).TotalSeconds);
            if (d <= 0) continue;
            cnt++;
            int cur;
            if (freq.TryGetValue(d, out cur)) freq[d] = cur + 1;
            else freq[d] = 1;
        }
        if (cnt == 0) return 0.0;
        if (freq.Count == 1) {
            foreach (var kv in freq) {
                if (kv.Value >= 2) isRepeated = true;
                return (double)kv.Key;
            }
        }
        long[] keys = new long[freq.Count];
        freq.Keys.CopyTo(keys, 0);
        Array.Sort(keys);
        long repeatedMin = 0;
        long median = 0;
        int total = 0;
        for (int i = 0; i < keys.Length; i++) {
            long key = keys[i];
            int f = freq[key];
            if (f >= 2 && repeatedMin == 0) repeatedMin = key;
            total += f;
            if (median == 0 && total * 2 >= cnt) median = key;
        }
        if (repeatedMin == 0 || (repeatedMin * 10) < median) return (double)median;
        isRepeated = true;
        return (double)repeatedMin;
    }

    private static bool IsMissing(string s) {
        if (s.Length == 1 && s[0] == '-') return true;
        if (s.Equals("N/A", StringComparison.OrdinalIgnoreCase)) return true;
        if (s.Equals("NA", StringComparison.OrdinalIgnoreCase)) return true;
        if (s.Equals("NaN", StringComparison.OrdinalIgnoreCase)) return true;
        if (s.Equals("null", StringComparison.OrdinalIgnoreCase)) return true;
        if (s.Equals("#N/A", StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    public static int ParseVerticalColumn(
        List<string[]> rows,
        List<int> dataIdx,
        List<DateTime> dataTimes,
        int col,
        CultureInfo cult,
        List<DateTime> outTimes,
        List<double> outValues)
    {
        int n = dataIdx.Count;
        int invalid = 0;
        const NumberStyles style = NumberStyles.Float | NumberStyles.AllowThousands;
        for (int i = 0; i < n; i++) {
            string[] row = rows[dataIdx[i]];
            if (col >= row.Length) continue;
            string s = row[col];
            if (s.Length == 0) continue;
            if (s[s.Length - 1] == '%') s = s.Substring(0, s.Length - 1).TrimEnd();
            double v;
            if (double.TryParse(s, style, cult, out v) && !double.IsNaN(v) && !double.IsInfinity(v)) {
                outTimes.Add(dataTimes[i]);
                outValues.Add(v);
            } else if (!IsMissing(s)) {
                invalid++;
            }
        }
        return invalid;
    }

    public static bool AllIntegers(double[] values) {
        for (int i = 0; i < values.Length; i++) {
            if (values[i] != Math.Truncate(values[i])) return false;
        }
        return true;
    }

    public static bool BuildChartArrays(
        DateTime[] times,
        double[] values,
        double period,
        string labelCellText,
        string markLabelCellText,
        out object[,] mainArr,
        out object[,] markArr,
        out bool allIsolated,
        out int rowsN)
    {
        int n = times.Length;
        bool[] gapAfter = new bool[n];
        int gaps = 0;
        if (period > 0) {
            double limit = period * 1.5;
            for (int i = 0; i < n - 1; i++) {
                if ((times[i + 1] - times[i]).TotalSeconds > limit) {
                    gapAfter[i] = true;
                    gaps++;
                }
            }
        }
        rowsN = n + gaps;
        if (rowsN > 1048575) {
            mainArr = null;
            markArr = null;
            allIsolated = false;
            return false;
        }
        mainArr = new object[rowsN + 1, 2];
        mainArr[0, 0] = "日時";
        mainArr[0, 1] = labelCellText;
        var isolated = new List<int>();
        int r = 1;
        for (int i = 0; i < n; i++) {
            bool gapBefore = (i > 0) && gapAfter[i - 1];
            if (gapBefore) {
                mainArr[r, 0] = times[i - 1].AddSeconds(period).ToOADate();
                r++;
            }
            mainArr[r, 0] = times[i].ToOADate();
            mainArr[r, 1] = values[i];
            if ((i == 0 || gapBefore) && (i == n - 1 || gapAfter[i])) isolated.Add(r);
            r++;
        }
        allIsolated = (isolated.Count == n);
        if (isolated.Count > 0 && !allIsolated) {
            int m = isolated.Count;
            markArr = new object[m + 1, 2];
            markArr[0, 0] = "日時";
            markArr[0, 1] = markLabelCellText;
            for (int k = 0; k < m; k++) {
                int idx = isolated[k];
                markArr[k + 1, 0] = mainArr[idx, 0];
                markArr[k + 1, 1] = mainArr[idx, 1];
            }
        } else {
            markArr = null;
        }
        return true;
    }

    // すべての時刻が、先頭の時刻から一定間隔 (ticks) の位置に並んでいるか
    public static bool IsOnTimeGrid(DateTime[] times, long step) {
        long origin = times[0].Ticks;
        for (int i = 1; i < times.Length; i++) { if ((times[i].Ticks - origin) % step != 0) return false; }
        return true;
    }

    // 抜け (間隔の 1.5 倍を超える空き) の位置に、線を途切れさせる空行用の時刻を加える
    public static DateTime[] AddGapTimes(DateTime[] times, double period) {
        double limit = period * 1.5;
        var grid = new List<DateTime>(times.Length + 16);
        for (int i = 0; i < times.Length; i++) {
            grid.Add(times[i]);
            if (i + 1 < times.Length && (times[i + 1] - times[i]).TotalSeconds > limit) grid.Add(times[i].AddSeconds(period));
        }
        return grid.ToArray();
    }

    // 前後のどちらの点ともつながらない点 (孤立点) の位置
    public static int[] GetIsolatedPoints(DateTime[] times, double period) {
        double limit = period > 0 ? period * 1.5 : double.MaxValue;
        var found = new List<int>();
        bool gapBefore = true;
        for (int i = 0; i < times.Length; i++) {
            bool gapAfter = i == times.Length - 1 || (times[i + 1] - times[i]).TotalSeconds > limit;
            if (gapBefore && gapAfter) found.Add(i);
            gapBefore = gapAfter;
        }
        return found.ToArray();
    }

    public static object[,] BuildDataSheetBlock(DateTime[] allTimes, string[] headerCells,
        DateTime[][] seriesTimes, double[][] seriesValues, int[] next, int start, int length)
    {
        int nS = headerCells.Length, lead = start == 0 ? 1 : 0;
        var arr = new object[length + lead, nS + 1];
        if (lead != 0) {
            arr[0, 0] = "日時";
            for (int j = 0; j < nS; j++) arr[0, j + 1] = headerCells[j];
        }
        for (int i = 0; i < length; i++) arr[i + lead, 0] = allTimes[start + i].ToOADate();
        for (int j = 0; j < nS; j++) {
            DateTime[] times = seriesTimes[j];
            double[] vals = seriesValues[j];
            if (times.Length == allTimes.Length) {
                for (int i = 0; i < length; i++) arr[i + lead, j + 1] = vals[start + i];
                continue;
            }
            int k = next[j];
            DateTime end = allTimes[start + length - 1];
            while (k < times.Length && times[k] <= end) {
                int r = Array.BinarySearch(allTimes, start, length, times[k]);
                if (r >= 0) arr[r - start + lead, j + 1] = vals[k];
                k++;
            }
            next[j] = k;
        }
        return arr;
    }

    // ---- 大きな CSV 向けの高速経路 (PowerShell 実装と同じ判定・同じ結果を返す) ----

    // TextFieldParser (Delimited, HasFieldsEnclosedInQuotes, TrimWhiteSpace) と同じ結果になる
    // 単純な行だけを高速に解析する。引用符の異常・改行を含むフィールドなど判断の分かれる入力では
    // false を返し、呼び出し側が TextFieldParser で全体を解析し直す。
    public static bool TryParseCsvSimple(string text, char delim, out List<string[]> rows) {
        rows = new List<string[]>();
        int len = text.Length;
        int pos = 0;
        var fields = new List<string>();
        var sb = new System.Text.StringBuilder();
        while (pos < len) {
            int eol = pos;
            while (eol < len && text[eol] != '\r' && text[eol] != '\n') eol++;
            int next = eol;
            if (next < len) {
                if (text[next] == '\r' && next + 1 < len && text[next + 1] == '\n') next += 2; else next += 1;
            }
            int lineStart = pos;
            pos = next;
            // 空白だけの行は TextFieldParser も読み飛ばす
            bool blank = true;
            for (int i = lineStart; i < eol; i++) { if (!char.IsWhiteSpace(text[i])) { blank = false; break; } }
            if (blank) continue;
            fields.Clear();
            int p = lineStart;
            while (true) {
                int q = p;
                while (q < eol && (text[q] == ' ' || (text[q] == '\t' && delim != '\t'))) q++;
                if (q < eol && text[q] == '"') {
                    sb.Length = 0;
                    int k = q + 1;
                    bool closed = false;
                    while (k < eol) {
                        char ch = text[k];
                        if (ch == '"') {
                            if (k + 1 < eol && text[k + 1] == '"') { sb.Append('"'); k += 2; continue; }
                            closed = true;
                            k++;
                            break;
                        }
                        sb.Append(ch);
                        k++;
                    }
                    if (!closed) { rows = null; return false; }
                    int afterQuote = k;
                    while (k < eol && (text[k] == ' ' || (text[k] == '\t' && delim != '\t'))) k++;
                    if (k >= eol) {
                        // 閉じ引用符の後に空白だけがある行末では TextFieldParser が空の列を追加するため任せる
                        if (afterQuote != eol) { rows = null; return false; }
                        fields.Add(sb.ToString().Trim());
                        break;
                    }
                    if (text[k] != delim) { rows = null; return false; }
                    fields.Add(sb.ToString().Trim());
                    p = k + 1;
                    continue;
                }
                int d = p;
                while (d < eol && text[d] != delim) {
                    if (text[d] == '"') { rows = null; return false; }
                    d++;
                }
                fields.Add(text.Substring(p, d - p).Trim());
                if (d >= eol) break;
                p = d + 1;
            }
            bool nonEmpty = false;
            for (int i = 0; i < fields.Count; i++) { if (fields[i].Length > 0) { nonEmpty = true; break; } }
            if (nonEmpty) rows.Add(fields.ToArray());
        }
        return true;
    }

    private static readonly RegexOptions RxOpts = RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;
    private static readonly Regex RxCultureDecimal = new Regex(@"^[+-]?\d+(?:[.,]\d+)+(?:[eE][+-]?\d+)?\s*%?$", RxOpts);
    private static readonly Regex RxIsoDotDate = new Regex(@"^\d{4}\.\d{1,2}\.\d{1,2}$", RxOpts);
    private static readonly Regex RxDeThousands = new Regex(@"^[+-]?\d{1,3}(?:\.\d{3}){2,}(?:,\d+)?\s*%?$", RxOpts);
    private static readonly Regex RxEnThousands = new Regex(@"^[+-]?\d{1,3}(?:,\d{3}){2,}(?:\.\d+)?\s*%?$", RxOpts);
    private static readonly Regex RxSingleCommaThousands = new Regex(@"^[+-]?[1-9]\d{0,2},\d{3}\s*%?$", RxOpts);

    // Get-CwNumberCulture と同じ規則で、小数点がピリオド / カンマの値を数える
    public static bool PreferCommaDecimal(List<string[]> rows, bool commaDelimited) {
        int dotDec = 0, commaDec = 0;
        for (int r = 0; r < rows.Count; r++) {
            string[] row = rows[r];
            for (int c = 0; c < row.Length; c++) {
                string t = row[c];
                if (t.Length < 2 || (t.IndexOf('.') < 0 && t.IndexOf(',') < 0)) continue;
                if (!RxCultureDecimal.IsMatch(t) || RxIsoDotDate.IsMatch(t)) continue;
                int dot = t.LastIndexOf('.');
                int comma = t.LastIndexOf(',');
                if (comma < 0 && dot != t.IndexOf('.')) {
                    if (RxDeThousands.IsMatch(t)) commaDec++;
                } else if (dot < 0 && comma != t.IndexOf(',')) {
                    if (RxEnThousands.IsMatch(t)) dotDec++;
                } else if (comma >= 0 && dot >= 0) {
                    if (comma > dot) commaDec++; else dotDec++;
                } else if (comma >= 0) {
                    if (commaDelimited && RxSingleCommaThousands.IsMatch(t)) continue;
                    commaDec++;
                } else {
                    dotDec++;
                }
                if (dotDec + commaDec >= 300) break;
            }
            if (dotDec + commaDec >= 300 || (r >= 299 && dotDec + commaDec > 0)) break;
        }
        return commaDec > dotDec;
    }

    private static bool TryParseMetric(string s, CultureInfo cult, out double v) {
        if (s.Length > 0 && s[s.Length - 1] == '%') s = s.Substring(0, s.Length - 1).TrimEnd();
        return double.TryParse(s, NumberStyles.Float | NumberStyles.AllowThousands, cult, out v) && !double.IsNaN(v) && !double.IsInfinity(v);
    }

    // 縦方向の CSV で列の種類を判定する。数値は件数だけ数え、文字列は PowerShell 側の追加判定に渡す
    public static void ClassifyColumns(List<string[]> rows, List<int> dataIdx, int sampleN, int tc, CultureInfo cult,
        int[] numCount, List<int> textCols, List<string> textValues)
    {
        for (int i = 0; i < sampleN; i++) {
            string[] row = rows[dataIdx[i]];
            for (int c = 0; c < row.Length; c++) {
                if (c == tc) continue;
                string s = row[c];
                if (s.Length == 0 || IsMissing(s)) continue;
                double v;
                if (TryParseMetric(s, cult, out v)) { numCount[c]++; continue; }
                textCols.Add(c);
                textValues.Add(s);
            }
        }
    }

    // 縦持ち形式 (時刻・ラベル・値) を系列ごとに振り分ける。系列は最初に現れた順
    public static int ParseLongFormat(List<string[]> rows, List<int> dataIdx, List<DateTime> dataTimes,
        int[] keyCols, int[] numCols, CultureInfo cult,
        List<string[]> partsOut, List<int> numColOut, List<List<DateTime>> timesOut, List<List<double>> valuesOut)
    {
        var map = new Dictionary<string, int>(StringComparer.Ordinal);
        var parts = new string[keyCols.Length];
        int invalid = 0;
        for (int i = 0; i < dataIdx.Count; i++) {
            string[] row = rows[dataIdx[i]];
            for (int k = 0; k < keyCols.Length; k++) {
                int c = keyCols[k];
                parts[k] = c < row.Length ? row[c] : "";
            }
            string key = string.Join("\0", parts);
            for (int n = 0; n < numCols.Length; n++) {
                int nc = numCols[n];
                if (nc >= row.Length) continue;
                string s = row[nc];
                if (s.Length == 0) continue;
                double v;
                if (!TryParseMetric(s, cult, out v)) {
                    string m = s[s.Length - 1] == '%' ? s.Substring(0, s.Length - 1).TrimEnd() : s;
                    if (!IsMissing(m)) invalid++;
                    continue;
                }
                string id = nc.ToString(CultureInfo.InvariantCulture) + ":" + key;
                int idx;
                if (!map.TryGetValue(id, out idx)) {
                    idx = partsOut.Count;
                    map.Add(id, idx);
                    partsOut.Add((string[])parts.Clone());
                    numColOut.Add(nc);
                    timesOut.Add(new List<DateTime>());
                    valuesOut.Add(new List<double>());
                }
                timesOut[idx].Add(dataTimes[i]);
                valuesOut[idx].Add(v);
            }
        }
        return invalid;
    }

    // 時刻が横方向の CSV で 1 行 (1 系列) 分の値を読む
    public static int ParseRowValues(string[] row, List<int> timeCols, List<DateTime> colTimes, CultureInfo cult,
        List<DateTime> outTimes, List<double> outValues)
    {
        int invalid = 0;
        for (int k = 0; k < timeCols.Count; k++) {
            int c = timeCols[k];
            if (c >= row.Length) continue;
            string s = row[c];
            if (s.Length == 0) continue;
            double v;
            if (TryParseMetric(s, cult, out v)) {
                outTimes.Add(colTimes[k]);
                outValues.Add(v);
            } else {
                string m = s[s.Length - 1] == '%' ? s.Substring(0, s.Length - 1).TrimEnd() : s;
                if (!IsMissing(m)) invalid++;
            }
        }
        return invalid;
    }

    public static int MaxColumns(List<string[]> rows) {
        int max = 0;
        for (int i = 0; i < rows.Count; i++) { if (rows[i].Length > max) max = rows[i].Length; }
        return max;
    }

    public static List<string> GetColumn(List<string[]> rows, int col) {
        var cells = new List<string>(rows.Count);
        for (int i = 0; i < rows.Count; i++) { string[] row = rows[i]; cells.Add(col < row.Length ? row[col] : ""); }
        return cells;
    }

    // 解析できた時刻の行を集める。最初の時刻より後で時刻を解析できなかった行数を返す
    public static int CollectTimedRows(object[] parsed, List<int> dataIdx, List<DateTime> dataTimes, out int firstData) {
        firstData = -1;
        int skipped = 0;
        for (int r = 0; r < parsed.Length; r++) {
            object t = parsed[r];
            if (t == null) { if (firstData >= 0) skipped++; continue; }
            if (firstData < 0) firstData = r;
            dataIdx.Add(r);
            dataTimes.Add((DateTime)t);
        }
        return skipped;
    }

    // 変換後のローカル時刻に、夏時間による重複 (あいまいな時刻) や UTC オフセットの変化があるか
    public static bool HasLocalOffsetChange(List<DateTime> times) {
        TimeZoneInfo zone = TimeZoneInfo.Local;
        bool has = false;
        TimeSpan offset = TimeSpan.Zero;
        for (int i = 0; i < times.Count; i++) {
            DateTime t = times[i];
            if (zone.IsAmbiguousTime(t)) return true;
            TimeSpan o = zone.GetUtcOffset(t);
            if (has && o != offset) return true;
            offset = o;
            has = true;
        }
        return false;
    }
}
'@
        $script:FastCoreState = 1
        return $true
    }
    catch {
        $script:FastCoreState = -1
        return $false
    }
}

# C# の高速処理を使うかどうか。準備に 0.3 秒ほどかかるため、準備済みの場合か、件数が十分に多い場合だけ使う
function Test-CwFastCore {
    param([long]$Count, [long]$Threshold)
    return (($script:FastCoreState -eq 1 -or $Count -ge $Threshold) -and (Initialize-CwFastCore))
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
    $min = $null; $max = $null; $maxTime = $null; $sum = $null; $avg = $null; $last = $null; $first = $null; $lastT = $null
    $isInt = $true
    $maxAbs = 0.0
    if ($n -gt 0) {
        $min = [System.Linq.Enumerable]::Min($values)
        $max = [System.Linq.Enumerable]::Max($values)
        $maxIdx = [Array]::IndexOf($values, $max)
        if ($maxIdx -ge 0) { $maxTime = $times[$maxIdx] }
        $sum = [System.Linq.Enumerable]::Sum($values)
        $avg = $sum / $n
        $last = $values[$n - 1]
        $first = $times[0]
        $lastT = $times[$n - 1]
        $maxAbs = [Math]::Max([Math]::Abs($min), [Math]::Abs($max))
        if ($maxAbs -gt 1e15) { $isInt = $false }
        elseif ($script:FastCoreState -eq 1) { $isInt = [CwFastCore]::AllIntegers($values) }
        else {
            foreach ($v in $values) { if ($v -ne [Math]::Truncate($v)) { $isInt = $false; break } }
        }
    }
    $hasRepeated = $false
    $period = $Builder.DeclaredPeriod
    if ($period -le 0) { $period = Get-CwPeriodSeconds -Times $times -IsRepeated ([ref]$hasRepeated) }
    $hasSec = ($period -gt 0 -and $period % 60 -ne 0)
    if (-not $hasSec) {
        if ($script:FastCoreState -eq 1) { $hasSec = [CwFastCore]::HasSubMinuteTime($times) }
        else {
            foreach ($t in $times) {
                if ($t.Second -ne 0 -or $t.Millisecond -ne 0) { $hasSec = $true; break }
            }
        }
    }
    return [pscustomobject]@{
        Label             = $Builder.Label
        Unit              = $Builder.Unit
        Times             = $times
        Values            = $values
        Count             = $n
        Min               = $min
        Max               = $max
        MaxTime           = $maxTime
        Sum               = $sum
        Avg               = $avg
        Last              = $last
        FirstTime         = $first
        LastTime          = $lastT
        Period            = $period
        PeriodFromCsv     = ($Builder.DeclaredPeriod -gt 0)
        HasRepeatedPeriod = $hasRepeated
        IsInteger         = ($n -gt 0 -and $isInt)
        MaxAbs            = $maxAbs
        HasSeconds        = $hasSec
    }
}

# データ点の間隔 (秒) を推定する。
# 最大公約数は、観測された間隔のどれとも一致しない小さい値 (900 秒と 1500 秒から 300 秒) に
# なり、すべての点を孤立点にしてしまう。2 回以上現れる最小の間隔を期間とし、
# それが中央値の 1/10 未満ならノイズとみなして中央値を使う
function Get-CwPeriodSeconds {
    param([datetime[]]$Times, [ref]$IsRepeated = $null)
    if ($null -ne $IsRepeated) { $IsRepeated.Value = $false }
    if ($null -eq $Times -or $Times.Length -lt 2) { return 0.0 }
    if (Test-CwFastCore $Times.Length 2000) {
        $rep = $false
        $p = [CwFastCore]::GetPeriodSeconds($Times, [ref]$rep)
        if ($null -ne $IsRepeated) { $IsRepeated.Value = $rep }
        return $p
    }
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
    if ($freq.Count -eq 1) {
        $onlyKey = [long]@($freq.Keys)[0]
        if ($null -ne $IsRepeated -and $freq[$onlyKey] -ge 2) { $IsRepeated.Value = $true }
        return [double]$onlyKey
    }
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
    if ($null -ne $IsRepeated) { $IsRepeated.Value = $true }
    return [double]$repeatedMin
}

# ファイル名からグラフのタイトルを作る。先頭の並び順用番号 (01_ など) は除くが、次のものは番号とみなさず残す。
#   ・2026-12-01 や 12-01-2026 のような日付
#   ・「500 エラー数」のように、0 で始まらない 3 桁以上の数字の後が空白だけのもの (HTTP のステータスコードなど)
function Get-CwTitleFromFileName {
    param([string]$FileName)
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($FileName)
    $title = $baseName
    if ($baseName -notmatch '^(?:\d{4}[-_./]\d{1,2}(?:[-_./]\d{1,2})?|\d{1,2}[-./]\d{1,2}[-./]\d{2,4})(?!\d)' -and
        $baseName -notmatch '^[1-9]\d{2,}\s+[^\s_.\-]') {
        $title = ($baseName -replace '^\d+[_\-\s\.]+', '').Trim()
    }
    if ($title.Length -eq 0) { $title = $baseName }
    return $title
}

# PC のローカル時刻の呼び名。UTC からのずれは、夏時間を考慮して指定時刻 (省略時は現在) のものを示す
function Get-LocalZoneText {
    param([Nullable[datetime]]$At)
    $zone = [System.TimeZoneInfo]::Local
    $when = if ($null -ne $At) { [datetime]$At } else { [datetime]::Now }
    $off = $zone.GetUtcOffset($when)
    $sign = '+'
    if ($off.Ticks -lt 0) { $sign = '-'; $off = $off.Negate() }
    $text = 'UTC{0}{1:00}:{2:00}' -f $sign, [int][Math]::Floor($off.TotalHours), $off.Minutes
    # 報告書を受け取る人には「PC のローカル時刻」では伝わらないため、日本では「日本時間」と書く
    if ($zone.Id -eq 'Tokyo Standard Time' -or $zone.Id -eq 'Asia/Tokyo' -or $zone.Id -eq 'Japan') { return ('日本時間 ({0})' -f $text) }
    return ('{0} (PC のローカル時刻)' -f $text)
}

function Get-TimeZoneLabel {
    param([Nullable[datetime]]$SampleTime)
    if ($script:SeenZoned -and $script:SeenNaive -and -not $AssumeUtc -and $TimeZone -ne 'AsIs') {
        Write-Warn ('{0}: タイムゾーン付きの時刻と付いていない時刻が混在しています。タイムゾーンの付いていない時刻は変換せず、CSV の表記のまま使いました。' -f $script:CurrentFileName)
        $zone = $(if ($TimeZone -eq 'Local') { Get-LocalZoneText $SampleTime } else { 'UTC' })
        return ($zone + ' ※タイムゾーンの付いていない時刻は CSV の表記のまま')
    }
    if ($script:SeenZoned -or ($AssumeUtc -and $script:SeenNaive)) {
        switch ($TimeZone) {
            'Local' { return (Get-LocalZoneText $SampleTime) }
            'UTC'   { return 'UTC' }
            default { return 'CSV の表記のまま' }
        }
    }
    return 'CSV の表記のまま (CSV にタイムゾーンの記載なし)'
}

function Read-CwCsv {
    # $Preparsed: 夏時間のため UTC で集計し直すときに、読み込み・解析済みの内容を再利用する (内部用)
    param([System.IO.FileInfo]$File, $Preparsed = $null)

    $script:HeaderOffsetMinutes = $null
    $incomplete = 0
    $fileLabel = $(if ($script:CurrentFileName) { $script:CurrentFileName } else { $File.Name })
    try {
        if ($null -ne $Preparsed) {
            $content = $Preparsed.Content
            $delim = $Preparsed.Delimiter
            $rows = $Preparsed.Rows
            $cult = $Preparsed.Culture
            $useFast = $Preparsed.UseFast
        }
        else {
            $content = Read-TextFileAutoEncoding -Path $File.FullName
            $text = $content.Text
            if ([string]::IsNullOrWhiteSpace($text)) { throw 'ファイルが空です。' }
            $useFast = ($text.Length -ge $script:FastCoreMinChars) -and (Initialize-CwFastCore)
            $delim = Get-CsvDelimiter -Text $text -UseFast $useFast
            $rows = ConvertFrom-CsvTextRows -Text $text -Delimiter $delim -UseFast $useFast
            $cult = Get-CwNumberCulture -Rows $rows -Delimiter $delim -UseFast $useFast
            $text = $null
        }
        $style = [System.Globalization.NumberStyles]'Float, AllowThousands'
        if ($rows.Count -lt 2) { throw 'データ行がありません (見出しを含めて 2 行未満です)。' }

        $maxCols = 0
        if ($useFast) { $maxCols = [CwFastCore]::MaxColumns($rows) }
        else { foreach ($r in $rows) { if ($r.Length -gt $maxCols) { $maxCols = $r.Length } } }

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
        # 最下行は下位にデータ行が無いため横見出しの候補に含めない
        $hRows = [Math]::Min($rows.Count - 1, 15)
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
        $timeHeader = '^(?:timestamps?|time|date\s*[/_-]?\s*time|epoch|日時|時刻|日付\s*[/・]?\s*時刻|タイムスタンプ)(?:\s*[(（].*[)）])?$'
        # Date / 日付 だけの見出しは日付のみの列かもしれないため、時刻の列を探すときの優先対象にはしない
        $timeColumnHeader = '^(?:timestamps?|time|date|date\s*[/_-]?\s*time|epoch|日時|時刻|日付|日付\s*[/・]?\s*時刻|タイムスタンプ)(?:\s*[(（].*[)）])?$'
        $valueHeader = '^(?:value|値|average|avg|sum|minimum|min|maximum|max|samplecount|count|p\d+(?:\.\d+)?)$'
        $metaRowKey = '^(?:unit|units|単位|period|期間|stat|statistic|統計|statuscode|status)$'
        $namedCol = -1
        $namedEpoch = $false
        for ($r = 0; $r -lt [Math]::Min($sampleRows - 1, 15) -and $namedCol -lt 0; $r++) {
            if ($hBest -ge 2 -and $r -ge $bestRow) { break }
            for ($c = 0; $c -lt [Math]::Min($rows[$r].Length, $scanCols) -and $namedCol -lt 0; $c++) {
                if ($rows[$r][$c] -notmatch $timeHeader) { continue }
                for ($i = $r + 1; $i -lt $sampleRows; $i++) {
                    $cell = Get-Cell $rows[$i] $c
                    if ($null -ne (ConvertFrom-CwEpoch $cell)) {
                        $namedCol = $c; $namedEpoch = $true; break
                    }
                    if ($null -ne (ConvertTo-CwDateTime $cell)) {
                        $namedCol = $c; break
                    }
                }
            }
        }
        # 横方向の時刻が 1 件だけなら、先頭列の見出しでも向きを確認する。
        $singleHeader = ($hBest -eq 1 -and $vBest -eq 1 -and $bestRow -ge 0 -and $bestRow -lt $rows.Count - 1 -and
            ($rows[$bestRow][0] -match $labelHeader -or $rows[$bestRow][0] -eq ''))
        if ($namedCol -ge 0) {
            $bestCol = $namedCol
            $useEpoch = $namedEpoch
            $orientation = 'Vertical'
        }
        elseif (($hBest -ge 2 -and $hBest -gt $vBest) -or $singleHeader) {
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
                for ($r = 0; $r -lt $hRows; $r++) {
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
            if ($useFast) { $cells = [CwFastCore]::GetColumn($rows, $tc) }
            else {
                $cells = New-Object 'System.Collections.Generic.List[string]' ($rows.Count)
                foreach ($row in $rows) { if ($tc -lt $row.Length) { $cells.Add($row[$tc]) } else { $cells.Add('') } }
            }
            # 見出しに "(UTC)" 等が含まれる場合、タイムゾーン表記なしの時刻に自動適用する
            $hdrScanLim = [Math]::Min($cells.Count, 15)
            for ($r = 0; $r -lt $hdrScanLim; $r++) {
                if ($cells[$r] -match $timeColumnHeader) {
                    $hdrOff = Get-HeaderTimeZoneOffset -HeaderText $cells[$r]
                    if ($null -ne $hdrOff) { $script:HeaderOffsetMinutes = $hdrOff }
                    break
                }
            }
            $parsedTimes = ConvertTo-CwDateTimeBulk -Texts $cells -Epoch $useEpoch
            if ($useFast) {
                $skippedRows += [CwFastCore]::CollectTimedRows($parsedTimes, $dataIdx, $dataTimes, [ref]$firstData)
            }
            for ($r = 0; -not $useFast -and $r -lt $rows.Count; $r++) {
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
                if ($cells[$r] -match $timeColumnHeader) {
                    $skippedRows += $headerIdx - $r
                    $headerIdx = $r
                    break
                }
            }

            # CloudWatch 形式の複数メタ情報行 (Id / Label / Unit / Period / Timestamp) に対応
            $metaUnitRow = $null
            $metaPeriodRow = $null
            $metaStatusRow = $null
            $effectiveHeaderIdx = $headerIdx
            if ($headerIdx -gt 0) {
                $candKey = (Get-Cell $rows[$headerIdx] $tc).Trim()
                $candNonEmpty = $false
                for ($c = 0; $c -lt $rows[$headerIdx].Length; $c++) {
                    if ($c -ne $tc -and $rows[$headerIdx][$c].Trim().Length -gt 0) { $candNonEmpty = $true; break }
                }
                if ($candKey -match $metaRowKey -or -not $candNonEmpty -or $candKey -match $timeColumnHeader) {
                    $wantLabelRx = if ($candKey -match $timeColumnHeader -and $candNonEmpty) { '^(?:label|ラベル)$' } else { $labelHeader }
                    for ($r = $headerIdx; $r -ge 0; $r--) {
                        $rk = (Get-Cell $rows[$r] $tc).Trim()
                        if ($null -eq $metaUnitRow -and $script:RxUnitHeader.IsMatch($rk)) { $metaUnitRow = $rows[$r] }
                        if ($rk -match $wantLabelRx -and $r -lt $headerIdx) {
                            $effectiveHeaderIdx = $r
                            break
                        }
                    }
                }
                if ($null -eq $metaUnitRow) {
                    for ($r = 0; $r -lt $firstData; $r++) {
                        if ($r -eq $effectiveHeaderIdx) { continue }
                        $rk = (Get-Cell $rows[$r] $tc).Trim()
                        if ($script:RxUnitHeader.IsMatch($rk)) { $metaUnitRow = $rows[$r]; break }
                    }
                }
            }
            if ($effectiveHeaderIdx -ge 0) { $header = $rows[$effectiveHeaderIdx] } else { $header = [string[]]@() }
            for ($r = 0; $r -le $headerIdx; $r++) {
                if ($r -eq $effectiveHeaderIdx) { continue }
                $name = (Get-Cell $rows[$r] $tc).Trim()
                if ($name -match '^(?:period|期間)$') { $metaPeriodRow = $rows[$r] }
                if ($name -ieq 'StatusCode') { $metaStatusRow = $rows[$r] }
                $meta.Add((($rows[$r] | Where-Object { $_ -ne '' }) -join ' '))
            }

            # 列の種類を判定 (数値列 / ラベル列 / 単位列)
            $numCount = New-Object 'int[]' $maxCols
            $txtCount = New-Object 'int[]' $maxCols
            $seenZoned = $script:SeenZoned
            $seenNaive = $script:SeenNaive
            $timeCount = New-Object 'int[]' $maxCols
            $distinct = @{}
            $sampleN = [Math]::Min($dataIdx.Count, 500)
            if ($useFast) {
                # 数値の判定は C# で行い、文字列のセルだけを下の追加判定 (時刻・単位名) に回す。
                $textCols = [System.Collections.Generic.List[int]]::new()
                $textValues = [System.Collections.Generic.List[string]]::new()
                [CwFastCore]::ClassifyColumns($rows, $dataIdx, $sampleN, $tc, $cult, $numCount, $textCols, $textValues)
                for ($i = 0; $i -lt $textCols.Count; $i++) {
                    $c = $textCols[$i]
                    $s = $textValues[$i]
                    $txtCount[$c]++
                    if ($null -ne (ConvertTo-CwDateTime $s)) { $timeCount[$c]++ }
                    if (-not $distinct.ContainsKey($c)) { $distinct[$c] = New-Object 'System.Collections.Generic.HashSet[string]' }
                    [void]$distinct[$c].Add($s)
                }
            }
            else {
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
            }
            # 判定用の他の列が時刻の表示に影響しないよう、時刻列全体の状態を復元する。
            $script:SeenZoned = $seenZoned
            $script:SeenNaive = $seenNaive

            $hasValueHeader = [bool]($header -match $valueHeader)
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
                if ($hName -match $labelHeader -and ($x -gt 0 -or ($maxCols -ge 3 -and $hasValueHeader))) {
                    $labelCols.Add($c)
                    continue
                }
                if ($n -eq 0 -and $x -eq 0) {
                    # 全て空欄の列: 見出しがあればデータ無しの系列として扱う
                    if ($hName.Length -gt 0) { $numCols.Add($c) }
                    continue
                }
                if ($n -ge $x -or ($n -gt 0 -and $hName -match $valueHeader)) { $numCols.Add($c); continue }
                if ($timeCount[$c] -ge $x * 0.8) { continue }   # 2 つ目の時刻列 (終了時刻など) は無視
                if ($distinct[$c].Count -eq 1 -and $script:RxUnitValue.IsMatch(@($distinct[$c])[0])) {
                    $unitCol = $c
                    continue
                }
                $labelCols.Add($c)
            }
            if ($numCols.Count -eq 0) { throw '数値の列が見つかりませんでした。' }
            $declared = @{}
            $incomplete = 0
            foreach ($nc in $numCols) {
                $declared[$nc] = Get-CwDeclaredPeriod $metaPeriodRow $nc
                if ($null -ne $metaStatusRow) {
                    $status = (Get-Cell $metaStatusRow $nc).Trim()
                    if ($status -ne '' -and $status -ine 'Complete') { $incomplete++ }
                }
            }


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
                $layoutText = '縦持ち (時刻・ラベル・値)'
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
                if ($useFast) {
                    $fParts = [System.Collections.Generic.List[string[]]]::new()
                    $fCols = [System.Collections.Generic.List[int]]::new()
                    $fTimes = [System.Collections.Generic.List[System.Collections.Generic.List[datetime]]]::new()
                    $fValues = [System.Collections.Generic.List[System.Collections.Generic.List[double]]]::new()
                    $invalidValues += [CwFastCore]::ParseLongFormat($rows, $dataIdx, $dataTimes, [int[]]$keyCols.ToArray(), [int[]]$numCols.ToArray(), $cult, $fParts, $fCols, $fTimes, $fValues)
                    for ($x = 0; $x -lt $fParts.Count; $x++) {
                        $parts = $fParts[$x]
                        $nc = $fCols[$x]
                        $b = New-CwLongSeriesBuilder -Parts $parts -NumCol $nc -NumCols $numCols -LabelColCount $labelCols.Count -Header $header -Unit $unit -MixedUnits $mixedUnits -DeclaredPeriod $declared[$nc]
                        $b.Times = $fTimes[$x]
                        $b.Values = $fValues[$x]
                        $builders.Add($b)
                    }
                }
                $map = [System.Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
                $parts = [string[]]::new($keyCols.Count)
                for ($i = 0; -not $useFast -and $i -lt $dataIdx.Count; $i++) {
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
                            $b = New-CwLongSeriesBuilder -Parts $parts -NumCol $nc -NumCols $numCols -LabelColCount $labelCols.Count -Header $header -Unit $unit -MixedUnits $mixedUnits -DeclaredPeriod $declared[$nc]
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
                $layoutText = '縦が時刻、横が系列'
                $axisTimes = $dataTimes
                $useFast = Test-CwFastCore ($dataIdx.Count * $numCols.Count) 8000
                $no = 0
                foreach ($nc in $numCols) {
                    $no++
                    $label = (Get-Cell $header $nc).Trim()
                    if ($label.Length -eq 0) { $label = '系列' + $no }
                    $colUnit = $unit
                    if (-not $colUnit -and $null -ne $metaUnitRow) { $colUnit = (Get-Cell $metaUnitRow $nc).Trim() }
                    $b = New-SeriesBuilder -Label $label -Unit $colUnit -DeclaredPeriod $declared[$nc]
                    if ($useFast) {
                        $invalidValues += [CwFastCore]::ParseVerticalColumn($rows, $dataIdx, $dataTimes, $nc, $cult, $b.Times, $b.Values)
                    }
                    else {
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
                    }
                    $builders.Add($b)
                }
            }
        }
        else {
            # ---------- 時刻が横方向 (見出し行に時刻、1 行 = 1 系列) ----------
            $layoutText = '横が時刻、縦が系列'
            $hr = $bestRow
            $hdr = $rows[$hr]
            $hdrOff = Get-HeaderTimeZoneOffset -HeaderText (Get-Cell $hdr 0)
            if ($null -ne $hdrOff) { $script:HeaderOffsetMinutes = $hdrOff }
            $timeCols = New-Object 'System.Collections.Generic.List[int]'
            $colTimes = New-Object 'System.Collections.Generic.List[datetime]'
            $hdrCells = New-Object 'System.Collections.Generic.List[string]' ($hdr.Length)
            foreach ($h in $hdr) { $hdrCells.Add($h) }
            $parsedHdr = ConvertTo-CwDateTimeBulk -Texts $hdrCells -Epoch $useEpoch
            $isTimeCol = New-Object 'bool[]' $hdr.Length
            for ($c = 0; $c -lt $hdr.Length; $c++) {
                $t = $parsedHdr[$c]
                if ($null -ne $t) { $timeCols.Add($c); $colTimes.Add($t); $isTimeCol[$c] = $true }
            }
            if ($timeCols.Count -eq 0) { throw '有効な時刻の見出し列がありません。' }
            $axisTimes = $colTimes
            $firstTimeCol = $timeCols[0]
            $labelIdx = New-Object 'System.Collections.Generic.List[int]'
            $unitIdx = -1
            for ($c = 0; $c -lt $firstTimeCol; $c++) {
                if ($script:RxUnitHeader.IsMatch($hdr[$c].Trim())) { $unitIdx = $c } else { $labelIdx.Add($c) }
            }
            if ($unitIdx -lt 0) {
                for ($c = $firstTimeCol + 1; $c -lt $hdr.Length; $c++) {
                    if (-not $isTimeCol[$c] -and $script:RxUnitHeader.IsMatch($hdr[$c].Trim())) { $unitIdx = $c; break }
                }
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
                    if ($null -eq $unit) {
                        foreach ($tcIdx in $timeCols) {
                            $uVal = (Get-Cell $row $tcIdx).Trim()
                            if ($uVal.Length -gt 0) { $unit = $uVal; break }
                        }
                    }
                    continue
                }
                $b = New-SeriesBuilder -Label $label -Unit $seriesUnit
                if ($useFast) {
                    $invalidValues += [CwFastCore]::ParseRowValues($row, $timeCols, $colTimes, $cult, $b.Times, $b.Values)
                }
                for ($k = 0; -not $useFast -and $k -lt $timeCols.Count; $k++) {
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

        # すべての時刻の基準 (UTC からのずれ) が分かる場合だけ、夏時間をまたぐ CSV を UTC で集計し直す。
        # -AssumeUtc 指定時はタイムゾーン表記のない時刻も UTC として変換しているため対象に含める。
        $allZoneKnown = ($script:SeenZoned -and -not $script:SeenNaive) -or ($AssumeUtc -and ($script:SeenZoned -or $script:SeenNaive))
        if ($TimeZone -eq 'Local' -and $allZoneKnown) {
            $localZone = [System.TimeZoneInfo]::Local
            if ($localZone.SupportsDaylightSavingTime) {
                $changes = $false
                $timePoints = if ($orientation -eq 'Vertical') { $dataTimes } else { $colTimes }
                if (Test-CwFastCore $timePoints.Count 2000) {
                    $changes = [CwFastCore]::HasLocalOffsetChange($timePoints)
                }
                else {
                    $offset = $null
                    foreach ($t in $timePoints) {
                        if ($localZone.IsAmbiguousTime($t)) { $changes = $true; break }
                        $nextOffset = $localZone.GetUtcOffset($t)
                        if ($null -ne $offset -and $offset -ne $nextOffset) { $changes = $true; break }
                        $offset = $nextOffset
                    }
                }
                if ($changes) {
                    Write-Warn ('{0}: 夏時間の切り替えで時刻が重複したり間隔がずれたりしないよう、この CSV は UTC で集計・表示します。' -f $fileLabel)
                    $TimeZone = 'UTC'
                    # 解析済みの行を再利用し、読み込み時の警告を重複して出さない
                    $again = @{ Content = $content; Delimiter = $delim; Rows = $rows; Culture = $cult; UseFast = $useFast }
                    return Read-CwCsv -File $File -Preparsed $again
                }
            }
        }

        if ($incomplete -gt 0) {
            Write-Warn ('{0}: 取得が完了していない (StatusCode が Complete 以外の) 系列が {1} 個あります。統計は取得できた点だけで計算しており、時間範囲全体の値ではありません。' -f $fileLabel, $incomplete)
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
            Write-Warn ('{0}: 単位が系列ごとに異なるため、Y 軸に単位を表示していません。系列ごとの単位は一覧シートで確認できます。' -f $fileLabel)
        }
        if ($builders.Count -eq 0) { throw '系列が見つかりませんでした。' }
        if ($invalidValues -gt 0) { Write-Warn ('{0}: 数値として読み取れない値が {1} 件あったため、集計から除外しました。' -f $fileLabel, $invalidValues) }
        if ($skippedRows -gt 0) { Write-Warn ('{0}: 時刻を読み取れない行が {1} 行あったため、読み飛ばしました。' -f $fileLabel, $skippedRows) }

        # 系列の確定
        $series = New-Object 'System.Collections.Generic.List[object]'
        $dup = 0
        foreach ($b in $builders) { $series.Add((Complete-Series -Builder $b -DuplicateCount ([ref]$dup))) }
        if ($dup -gt 0) { Write-Warn ('{0}: 同じ系列で時刻が重複するデータが {1} 件あったため、CSV で後にある値を採用しました。' -f $fileLabel, $dup) }

        # 単一系列では、値が空欄の時刻も間隔の根拠になる。
        # 複数系列でも、エラー数のように極端にまばら (繰り返し間隔なし) な系列は、
        # 空欄の行をまたいで長い直線を引かないよう表全体の基本間隔を基準にする。
        if ($null -ne $axisTimes -and $axisTimes.Count -ge 2) {
            $allTimes = $axisTimes.ToArray()
            [Array]::Sort($allTimes)
            $axisRepeated = $false
            $axisInterval = Get-CwPeriodSeconds -Times $allTimes -IsRepeated ([ref]$axisRepeated)
            if ($series.Count -eq 1 -and -not $series[0].PeriodFromCsv -and $axisTimes.Count -gt $series[0].Count) {
                if ($axisInterval -gt 0 -and ($series[0].Period -eq 0 -or $axisInterval -lt $series[0].Period)) {
                    $series[0].Period = $axisInterval
                    if ($axisInterval % 60 -ne 0) { $series[0].HasSeconds = $true }
                }
            }
            elseif ($series.Count -gt 1 -and $axisInterval -gt 0 -and $axisRepeated -and $allTimes.Length -ge 4) {
                foreach ($s in $series) {
                    if ($s.Count -ge 2 -and -not $s.PeriodFromCsv -and -not $s.HasRepeatedPeriod -and $s.Period -gt ($axisInterval * 1.5) -and $s.Count -lt ($allTimes.Length * 0.5)) {
                        $s.Period = $axisInterval
                        if ($axisInterval % 60 -ne 0) { $s.HasSeconds = $true }
                    }
                }
            }
        }
        $withData = @($series | Where-Object { $_.Count -gt 0 })
        if ($withData.Count -eq 0) { throw '数値データがありません。' }
        foreach ($s in $series) { if ($s.Count -eq 0) { Write-Warn ('{0}: 系列「{1}」には数値データが 1 件もありません。' -f $fileLabel, $s.Label) } }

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
        $title = Get-CwTitleFromFileName -FileName $File.Name

        return [pscustomobject]@{
            File       = $File
            DisplayName = $fileLabel
            Title      = $title
            Layout     = $layoutText
            Encoding   = $content.Encoding
            Delimiter  = $(switch ($delim) { "`t" { 'タブ' } ';' { 'セミコロン' } default { 'カンマ' } })
            Series     = $series
            Unit       = $unit
            Meta       = $meta
            IncompleteColumns = $incomplete
            TzLabel    = (Get-TimeZoneLabel -SampleTime $start)
            Period     = [double]$period
            Start      = [datetime]$start
            End        = [datetime]$end
            HasSeconds = $hasSeconds
        }
    }
    finally {
        $script:HeaderOffsetMinutes = $null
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
    $fixMin = ($null -ne $YAxisMin) -and (-not [double]::IsNaN([double]$YAxisMin)) -and (-not [double]::IsInfinity([double]$YAxisMin))
    $fixMax = ($null -ne $YAxisMax) -and (-not [double]::IsNaN([double]$YAxisMax)) -and (-not [double]::IsInfinity([double]$YAxisMax))
    # 固定値を適用する前のデータ範囲を保持する (固定軸がデータを範囲外にする検出に使う)
    $dataMin = $Min
    $dataMax = $Max
    if ($fixMin) { $Min = [double]$YAxisMin }
    if ($fixMax) { $Max = [double]$YAxisMax }
    if ($fixMin -and $fixMax -and $Min -gt $Max) {
        $swap = $Min
        $Min = $Max
        $Max = $swap
        if (-not $script:YAxisSwapped) {
            $script:YAxisSwapped = $true
            Write-Warn '-YAxisMin が -YAxisMax より大きいため、入れ替えて使用します。'
        }
    }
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
    # 全体だけでなく一部が切れる場合も警告する (ピークの見落としを防ぐ)。
    $dataOutside = ($fixMin -and $dataMin -lt $Min) -or ($fixMax -and $dataMax -gt $Max)
    return @{ Min = $Min; Max = $Max; Step = $step; DataOutside = [bool]$dataOutside }
}

# 軸の最小・最大を、現在の自動範囲と矛盾しない順で設定する
function Set-AxisMinMax {
    param($Axis, [double]$Min, [double]$Max)
    if ($Max -le $Min) { $Max = $Min + 1 }
    $applied = $false
    try {
        $Axis.MinimumScale = $Min
        $Axis.MaximumScale = $Max
        $applied = $true
    }
    catch { }
    if (-not $applied) {
        try {
            $Axis.MaximumScale = $Max
            $Axis.MinimumScale = $Min
            $applied = $true
        }
        catch { }
    }
    if (-not $applied) {
        try { $Axis.MinimumScaleIsAuto = $true } catch { }
        try { $Axis.MaximumScaleIsAuto = $true } catch { }
        $Axis.MaximumScale = $Max
        $Axis.MinimumScale = $Min
    }
}

$script:TimeUnits = @(1, 2, 5, 10, 15, 30, 60, 120, 300, 600, 900, 1800, 3600, 7200, 10800, 21600, 43200,
    86400, 172800, 604800, 1209600, 2592000, 7776000, 15552000, 31536000)

# X 軸 (時刻): 表示幅に収まる目盛間隔を選び、目盛が 00 分などの区切りに来るよう開始側を揃える。
# 終了側は、次の目盛までの余白が大きいときはデータの終わりで止める (CloudWatch と同じく右端まで線を描く)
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
            if (($aMax - $End).TotalSeconds -gt [Math]::Max($u * 0.25, $Period)) { $aMax = $End }
            # 右端の目盛が計算誤差で表示されなくならないよう、最大値をごくわずかに (目盛の 100 万分の 1) 広げる
            $unit = $u / 86400.0
            return @{ Min = $aMin.ToOADate(); Max = $aMax.ToOADate() + $unit * 1e-6; Unit = $unit; Format = $fmt }
        }
    }
}

# 数値の表示形式 (統計表用)。日本語版 Excel はセルの NumberFormat に "General" を受け付けない。
# 最小・最大などは CSV の値をそのまま示す。平均は計算値のため、値の大きさに合わせて小数の桁数を抑える
function Get-ValueNumberFormat {
    param($Series, [switch]$ForAverage)
    if ($ForAverage) {
        $abs = [Math]::Abs([double]$Series.Avg)
        if ($abs -ge 1e15) { return '0.00E+00' }
        if ($abs -ge 1000) { return '#,##0.0' }
        if ($abs -ge 1 -or $abs -eq 0) { return '#,##0.0##' }
        if ($abs -ge 0.001) { return '0.0#####' }
        return '0.00E+00'
    }
    if ($Series.IsInteger) { return '#,##0' }
    $maxAbs = $Series.MaxAbs
    if ($maxAbs -ge 1e15) { return '0.00E+00' }
    if ($maxAbs -ge 1000) { return '#,##0.0###' }
    if ($maxAbs -ge 1) { return '#,##0.0####' }
    if ($maxAbs -ge 0.001) { return '0.0#######' }
    return '0.00E+00'
}

# 数値の列に必要な幅 (文字数)。桁の多い値が「#####」と表示されないよう、表示形式どおりの文字数から求める
function Get-NumberColumnWidth {
    param([double]$Minimum, [object[]]$Values, [string[]]$Formats)
    $width = $Minimum
    for ($i = 0; $i -lt $Values.Length; $i++) {
        if ($null -eq $Values[$i] -or -not $Formats[$i]) { continue }
        $width = [Math]::Max($width, ([double]$Values[$i]).ToString($Formats[$i], $script:Inv).Length + 2.0)
    }
    return [Math]::Min($width, 60.0)
}

function Get-DecimalPlaces {
    param([double]$Value)
    $s = $Value.ToString('0.##############', $script:Inv)
    $dot = $s.IndexOf('.')
    if ($dot -lt 0) { return 0 }
    return ($s.Length - $dot - 1)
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
    if ($maxAbs -ge 1) {
        # Excel は "0.##" で整数に末尾の小数点 ("50.") を表示してしまうため、
        # 整数目盛は "#,##0"、小数目盛は必要な固定小数桁で表示する
        $stepIsInt = ($Step -ge 1) -and ([Math]::Abs($Step - [Math]::Round($Step)) -lt 1e-9)
        $endsAreInt = ([Math]::Abs($Min - [Math]::Round($Min)) -lt 1e-9) -and ([Math]::Abs($Max - [Math]::Round($Max)) -lt 1e-9)
        if ($stepIsInt -and $endsAreInt) { return '#,##0' }
        $stepDec = if ($Step -gt 0) { Get-DecimalPlaces $Step } else { 1 }
        $endDec = [Math]::Max((Get-DecimalPlaces $Min), (Get-DecimalPlaces $Max))
        $fixed = [int][Math]::Min(14, [Math]::Max(1, $stepDec))
        $extra = [int][Math]::Min(14 - $fixed, [Math]::Max(0, $endDec - $fixed))
        return ('0.' + ('0' * $fixed) + ('#' * $extra))
    }
    if ($maxAbs -ge 0.01) { return ('0.0' + ('#' * [Math]::Max(3, $digits - 1))) }
    if ($maxAbs -gt 0) {
        if ($Step -gt 0) {
            $digits = [int][Math]::Min(14.0, [Math]::Max(2.0, [Math]::Ceiling([Math]::Log10($maxAbs) - [Math]::Log10($Step))))
        }
        $fmt = '0.' + ('0' * $digits) + 'E+00'
        return ($fmt + ';-' + $fmt + ';0')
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

    $labelCell = ConvertTo-CellText $Series.Label
    $markLabelCell = ConvertTo-CellText ($Series.Label + ' (孤立点)')
    $arr = $null
    $marks = $null
    $allIsolated = $false
    $rowsN = 0

    if (Test-CwFastCore $n 4000) {
        $ok = [CwFastCore]::BuildChartArrays($times, $values, [double]$p, $labelCell, $markLabelCell, [ref]$arr, [ref]$marks, [ref]$allIsolated, [ref]$rowsN)
        if (-not $ok) { throw ('系列「{0}」のグラフ用データが欠損行を含めて Excel の行数上限を超えています。' -f $Series.Label) }
        $needMarks = ($null -ne $marks)
    }
    else {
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
        $arr[0, 1] = $labelCell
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
        if ($needMarks) {
            $m = $isolated.Count
            $marks = New-Object 'object[,]' ($m + 1), 2
            $marks[0, 0] = '日時'
            $marks[0, 1] = $markLabelCell
            for ($k = 0; $k -lt $m; $k++) {
                $marks[($k + 1), 0] = $arr[$isolated[$k], 0]
                $marks[($k + 1), 1] = $arr[$isolated[$k], 1]
            }
        }
    }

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
        $m = $marks.GetLength(0) - 1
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

# 前後のどちらの点ともつながらない点 (孤立点) の位置。線だけでは表示されないため、点で描く
function Get-IsolatedPoint {
    param([datetime[]]$Times, [double]$Period)
    if (Test-CwFastCore $Times.Length 4000) { return , [CwFastCore]::GetIsolatedPoints($Times, $Period) }
    $found = New-Object 'System.Collections.Generic.List[int]'
    $limit = if ($Period -gt 0) { $Period * 1.5 } else { [double]::MaxValue }
    $gapBefore = $true
    for ($i = 0; $i -lt $Times.Length; $i++) {
        $gapAfter = ($i -eq $Times.Length - 1) -or (($Times[$i + 1] - $Times[$i]).TotalSeconds -gt $limit)
        if ($gapBefore -and $gapAfter) { $found.Add($i) }
        $gapBefore = $gapAfter
    }
    return , $found.ToArray()
}

# 時刻 (X) の列を共有できる系列を選び、共有する時刻の並びを作る。
# 間隔と位相が同じ系列 (例: どちらも毎時 0, 5, 10 分…) は、値の無い時刻を空欄にするだけで線の途切れを再現でき、
# 互いの線を分断することもないため、時刻の列を 1 本にまとめられる。抜けの位置に行が無い場合は空行用の時刻を加える
function Get-ChartTimeGrid {
    param($Items)
    $n = $Items.Count
    $shared = [bool[]]::new($n)
    $keys = [string[]]::new($n)
    $counts = @{}
    for ($j = 0; $j -lt $n; $j++) {
        $times = [datetime[]]$Items[$j].Times
        $step = [long]($Items[$j].Period * 10000000)
        if ($times.Length -lt 2 -or $step -le 0) { continue }
        if (Test-CwFastCore $times.Length 4000) { $regular = [CwFastCore]::IsOnTimeGrid($times, $step) }
        else {
            $regular = $true
            $origin = $times[0].Ticks
            foreach ($t in $times) { if (($t.Ticks - $origin) % $step -ne 0) { $regular = $false; break } }
        }
        if (-not $regular) { continue }
        $keys[$j] = '{0}|{1}' -f $step, ($times[0].Ticks % $step)
        $counts[$keys[$j]] = 1 + [int]$counts[$keys[$j]]
    }
    # 系列数が最も多い組を選ぶ (同数なら先に現れた組)
    $best = $null
    foreach ($key in $keys) { if ($key -and ($null -eq $best -or $counts[$key] -gt $counts[$best])) { $best = $key } }

    $period = 0.0
    if ($null -ne $best) {
        $step, $phase = [long[]]$best.Split('|')
        $period = $step / 10000000.0
        for ($j = 0; $j -lt $n; $j++) {
            $shared[$j] = ($keys[$j] -eq $best) -or ($Items[$j].Times.Length -eq 1 -and $Items[$j].Times[0].Ticks % $step -eq $phase)
        }
    }
    else {
        # 1 点だけの系列どうしは線を引かないため、時刻が違っていても共有できる
        for ($j = 0; $j -lt $n; $j++) { $shared[$j] = ($Items[$j].Times.Length -eq 1) }
        if (-not ($shared -contains $true)) { $shared[0] = $true; $period = $Items[0].Period }
    }

    $set = [System.Collections.Generic.HashSet[datetime]]::new()
    for ($j = 0; $j -lt $n; $j++) { if ($shared[$j]) { $set.UnionWith([datetime[]]$Items[$j].Times) } }
    $times = [datetime[]]::new($set.Count)
    $set.CopyTo($times)
    [Array]::Sort($times)
    if ($period -gt 0) {
        if (Test-CwFastCore $times.Length 4000) { $times = [CwFastCore]::AddGapTimes($times, $period) }
        else {
            $limit = $period * 1.5
            $grid = New-Object 'System.Collections.Generic.List[datetime]'
            for ($i = 0; $i -lt $times.Length; $i++) {
                $grid.Add($times[$i])
                if ($i + 1 -lt $times.Length -and ($times[$i + 1] - $times[$i]).TotalSeconds -gt $limit) { $grid.Add($times[$i].AddSeconds($period)) }
            }
            $times = $grid.ToArray()
        }
    }
    return @{ Times = $times; Shared = $shared }
}

# グラフ 1 個分の系列を書き込み、グラフの元になる範囲と、個別に追加する系列の参照先を返す。
# 時刻の列を共有できる系列は「日時, 系列 1, 系列 2, …, 孤立点」の 1 つの表にまとめる。
# この形なら Excel は 1 回の呼び出しで全系列を作れるため、系列が多いグラフの作成時間とブックのサイズが小さくなる
function Write-ChartSource {
    param($Workbook, $Dataset)
    $items = New-Object 'System.Collections.Generic.List[object]'
    for ($j = 0; $j -lt $Dataset.Series.Count; $j++) {
        $s = $Dataset.Series[$j]
        if ($s.Count -eq 0) { continue }
        # 線を途切れさせる判定は系列自身の間隔で行う。
        # グラフ全体の最小間隔を使うと、1 分間隔の系列があるだけで 5 分間隔の系列がすべて孤立点になる
        $p = $s.Period
        if ($p -le 0) { $p = $Dataset.Period }
        $items.Add([pscustomobject]@{ Series = $s; Label = $s.Label; Times = $s.Times; Values = $s.Values; Period = [double]$p; Color = $j; Mark = $null; Info = $null })
    }
    if ($items.Count -eq 0) { return $null }
    # 1 系列は短くても、系列が多ければ合計の件数は多くなる
    $points = 0
    foreach ($item in $items) { $points += $item.Times.Length }
    [void](Test-CwFastCore $points 8000)
    $total = $items.Count
    if ($total -gt $script:MaxChartSeries) { $items.RemoveRange($script:MaxChartSeries, $total - $script:MaxChartSeries) }

    $grid = Get-ChartTimeGrid -Items $items
    if ($grid.Times.Length -gt 1048575) { throw 'グラフ用データが欠損行を含めて Excel の行数上限を超えています。' }

    # 一部だけが孤立点の系列は、孤立点だけを描く補助系列 (点のみ・凡例なし) を加える。
    # (点ごとの書式設定は、系列が 1 本のグラフで凡例が X 値の一覧に変わってしまうため使わない)
    $room = $script:MaxChartSeries - $items.Count
    $dropped = $total - $items.Count
    $plotted = New-Object 'System.Collections.Generic.List[object]'
    $marks = New-Object 'System.Collections.Generic.List[object]'
    for ($j = 0; $j -lt $items.Count; $j++) {
        $item = $items[$j]
        if (-not $grid.Shared[$j]) {
            $item.Info = Write-ChartSeriesData -Workbook $Workbook -Series $item.Series -DatasetPeriod $Dataset.Period
            if ($null -ne $item.Info.MarkXAddr) { if ($room -gt 0) { $room-- } else { $item.Info.MarkXAddr = $null; $dropped++ } }
            continue
        }
        $plotted.Add($item)
        $isolated = Get-IsolatedPoint -Times $item.Times -Period $item.Period
        if ($isolated.Length -eq 0) { continue }
        if ($isolated.Length -eq $item.Times.Length) { $item.Mark = 'All'; continue }
        if ($room -le 0) { $dropped++; continue }
        $room--
        $mt = [datetime[]]::new($isolated.Length)
        $mv = [double[]]::new($isolated.Length)
        for ($k = 0; $k -lt $isolated.Length; $k++) { $mt[$k] = $item.Times[$isolated[$k]]; $mv[$k] = $item.Values[$isolated[$k]] }
        $marks.Add([pscustomobject]@{ Label = ($item.Label + ' (孤立点)'); Times = $mt; Values = $mv; Color = $item.Color })
    }

    $columns = $plotted.ToArray() + $marks.ToArray()
    $ws = Get-ChartDataSheet -Workbook $Workbook -ColumnsNeeded ($columns.Count + 1)
    $left = $script:ChartDataNextCol
    $right = $left + $columns.Count
    $bottom = $grid.Times.Length + 1
    Write-DataSheetValues -Sheet $ws -Top 1 -Left $left -Times $grid.Times -Series $columns
    $ws.Range($ws.Cells(2, $left), $ws.Cells($bottom, $left)).NumberFormat = 'yyyy/mm/dd hh:mm:ss'
    $script:ChartDataNextCol = $right + 1
    return @{
        Range   = $ws.Range($ws.Cells(1, $left), $ws.Cells($bottom, $right))
        ColumnCount = $columns.Count   # 範囲に含まれる系列の列数 (孤立点用を含む)
        Items   = $items       # 表示する全系列 (CSV の順)。Info があるものは個別の時刻列を持つ
        Marks   = $marks       # 範囲の末尾に続く孤立点用の列
        Dropped = $dropped     # 系列数の上限のため表示できない系列と孤立点の数
    }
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

# グラフを 1 つ作成する。$Source は Write-ChartSource の戻り値。
# 系列は SetSourceData で一括作成し、書式は Border などの従来のプロパティで設定する。
# (系列ごとの SERIES 式の代入や Format.Line は 1 回ごとにグラフ全体が再計算され、系列が多いと数十倍遅くなる)
function Add-CwChart {
    param($Sheet, [double]$Left, [double]$Top, [double]$Width, [double]$Height, $Dataset, $Source, [switch]$SuppressWarnings)

    $ch = $Sheet.Shapes.AddChart2($xl.ScatterChartStyle, $xl.XYScatterLinesNoMarkers, $Left, $Top, $Width, $Height).Chart
    $co = $ch.Parent
    try {
        # 書式設定中の再描画を抑え、最後に表示へ戻す
        $co.Visible = $false
        $co.Placement = 2   # xlMove: セルの幅・高さを変えてもグラフの大きさを保つ
        $co.RoundedCorners = $true
        $ch.DisplayBlanksAs = $xl.NotPlotted
        $ch.PlotVisibleOnly = $false
        $ca = $ch.ChartArea
        $ca.Interior.Color = [int](ConvertTo-ExcelColor '#ffffff')
        $ca.Border.Color = [int](ConvertTo-ExcelColor $script:ColorBorder)

        # タイトル (左上)。位置の設定はグラフ全体の配置計算を伴うため、データを割り当てる前に済ませる
        $ch.HasTitle = $true
        $title = $ch.ChartTitle
        $title.Text = 'title'
        try {
            $title.Left = 8
            $title.Top = 4
        }
        catch { }
        # Text に「=」で始まる文字列を渡すと数式とみなされて空になる
        if ($Dataset.Title.StartsWith('=')) { $title.Characters().Text = $Dataset.Title } else { $title.Text = $Dataset.Title }

        # ---- 系列 ----
        $ch.SetSourceData($Source.Range, $xl.Columns)
        $items = $Source.Items
        $markCount = $Source.Marks.Count
        $sc = $ch.SeriesCollection()
        # 表の見出しや時刻の列を Excel が取り違えた場合に、誤ったグラフを黙って出力しない
        if ($sc.Count -ne $Source.ColumnCount) { throw ('グラフの系列を正しく作成できませんでした (予定 {0} 系列、結果 {1} 系列)。' -f $Source.ColumnCount, $sc.Count) }
        $order = 0
        $minV = $null; $maxV = $null
        foreach ($item in $items) {
            $order++
            if ($null -ne $item.Info) {
                # 時刻の列を共有できない系列は、CSV と同じ順番になる位置へ追加する
                $ser = $sc.NewSeries()
                $ser.Formula = [string]('=SERIES(' + $item.Info.NameAddr + ',' + $item.Info.XAddr + ',' + $item.Info.YAddr + ',' + $order + ')')
            }
            if ($null -eq $minV -or $item.Series.Min -lt $minV) { $minV = $item.Series.Min }
            if ($null -eq $maxV -or $item.Series.Max -gt $maxV) { $maxV = $item.Series.Max }
        }
        $order = 0
        foreach ($item in $items) {
            $order++
            $ser = $sc.Item($order)
            $color = [int](ConvertTo-ExcelColor $script:CwPalette[$item.Color % $script:CwPalette.Count])
            $ser.Border.Color = $color
            # すべてのデータ点が孤立している系列 (まばらなメトリクス) は系列全体を点で表示
            if ($item.Mark -eq 'All' -or ($null -ne $item.Info -and $item.Info.AllIsolated)) { Set-SeriesMarker -Series $ser -Color $color }
        }
        $lastSeries = $items.Count
        for ($k = 0; $k -lt $markCount; $k++) {
            $lastSeries++
            Set-SeriesMarker -Series $sc.Item($lastSeries) -Color ([int](ConvertTo-ExcelColor $script:CwPalette[$Source.Marks[$k].Color % $script:CwPalette.Count])) -NoLine
        }
        foreach ($item in $items) {
            if ($null -eq $item.Info -or $null -eq $item.Info.MarkXAddr) { continue }
            $lastSeries++
            $ser = $sc.NewSeries()
            $ser.Formula = [string]('=SERIES(' + $item.Info.MarkName + ',' + $item.Info.MarkXAddr + ',' + $item.Info.MarkYAddr + ',' + $lastSeries + ')')
            Set-SeriesMarker -Series $ser -Color ([int](ConvertTo-ExcelColor $script:CwPalette[$item.Color % $script:CwPalette.Count])) -NoLine
        }
        if ($Source.Dropped -gt 0 -and -not $SuppressWarnings) {
            Write-Warn ('{0}: Excel の 1 つのグラフに表示できるのは {1} 系列までのため、上限を超えた系列と孤立点はグラフに表示していません。値は表と統計で確認できます。' -f $Dataset.DisplayName, $script:MaxChartSeries)
        }

        # ---- X 軸 (時刻) ----
        $ts = Get-TimeAxisSpec -Start $Dataset.Start -End $Dataset.End -PlotWidth ([Math]::Max(120.0, $Width - 80.0)) -Period $Dataset.Period
        $ax = $ch.Axes($xl.Category)
        Set-AxisMinMax -Axis $ax -Min ([double]$ts.Min) -Max ([double]$ts.Max)
        $ax.MajorUnit = [double]$ts.Unit
        $ax.HasMajorGridlines = $false
        $ax.MajorTickMark = $xl.TickOutside
        $ax.TickLabelPosition = $xl.TickLabelLow
        $ax.Crosses = $xl.AxisCrossesMinimum
        $ax.Border.Color = [int](ConvertTo-ExcelColor $script:ColorAxis)
        $labels = $ax.TickLabels
        $labels.NumberFormat = $ts.Format
        $labels.Orientation = $xl.Horizontal

        # ---- Y 軸 (値) ----
        $ticks = [int][Math]::Max(3.0, [Math]::Min(8.0, [Math]::Floor(($Height - 90.0) / 38.0)))
        $vs = Get-ValueAxisSpec -Min ([double]$minV) -Max ([double]$maxV) -Ticks $ticks
        if ($vs.DataOutside -and -not $SuppressWarnings) {
            Write-Warn ('{0}: データの一部が、固定した Y 軸の範囲 ({1} ～ {2}) の外にあるため表示されません。-YAxisMin / -YAxisMax の指定を確認してください。' -f $Dataset.DisplayName, $vs.Min, $vs.Max)
        }
        $ay = $ch.Axes($xl.Value)
        Set-AxisMinMax -Axis $ay -Min ([double]$vs.Min) -Max ([double]$vs.Max)
        try { $ay.MajorUnit = [double]$vs.Step }
        catch { if (-not $SuppressWarnings) { Write-Warn ('{0}: Y 軸の目盛間隔を設定できませんでした。{1}' -f $Dataset.DisplayName, $_.Exception.Message) } }
        $ay.HasMajorGridlines = $true
        $ay.MajorGridlines.Border.Color = [int](ConvertTo-ExcelColor $script:ColorGrid)
        $ay.MajorTickMark = $xl.TickNone
        $ay.Border.LineStyle = $xl.LineStyleNone
        $ay.Crosses = $xl.AxisCrossesMinimum
        try { $ay.TickLabels.NumberFormat = Get-AxisNumberFormat -Min $vs.Min -Max $vs.Max -Step $vs.Step }
        catch { if (-not $SuppressWarnings) { Write-Warn ('{0}: Y 軸の数値書式を設定できませんでした。{1}' -f $Dataset.DisplayName, $_.Exception.Message) } }
        # CloudWatch の単位 None は「単位なし」を表すため、軸には表示しない
        if ($Dataset.Unit -and $Dataset.Unit -ine 'None') {
            $ay.HasTitle = $true
            $ay.AxisTitle.Text = [string]$Dataset.Unit
        }

        # ---- 凡例 (下)。孤立点用の補助系列は凡例から除く ----
        $ch.HasLegend = $true
        $lg = $ch.Legend
        $lg.Position = $xl.LegendBottom
        if ($lastSeries -gt $items.Count) {
            try { for ($i = $lastSeries; $i -gt $items.Count; $i--) { [void]$lg.LegendEntries($i).Delete() } } catch { }
        }

        # ---- 文字。グラフ全体のフォントを設定すると、軸・凡例・タイトルにもまとめて反映される ----
        Set-FontStyle -Font $ca.Font -Size 9 -HexColor $script:ColorText
        $lg.Font.Color = [int](ConvertTo-ExcelColor $script:ColorTitle)
        $font = $title.Font
        $font.Size = 11
        $font.Bold = $true
        $font.Color = [int](ConvertTo-ExcelColor $script:ColorTitle)
        $co.Visible = $true
    }
    catch {
        # 作りかけのグラフを残さない
        try { [void]$co.Delete() } catch { }
        throw
    }
}

# 系列のデータ点を丸で表示する。-NoLine は孤立点用の補助系列 (線なし)
function Set-SeriesMarker {
    param($Series, [int]$Color, [switch]$NoLine)
    $Series.MarkerStyle = $xl.MarkerCircle
    $Series.MarkerSize = 4
    $Series.MarkerBackgroundColor = $Color
    $Series.MarkerForegroundColor = $Color
    if ($NoLine) { $Series.Border.LineStyle = $xl.LineStyleNone }
}

# ダッシュボードの各グラフの右上に、詳細シートへのリンク (印刷しない) を置く。
# 書式を整えたひな形を 1 つ作って複製し、Excel の呼び出し回数を減らす (ひな形は Complete-Dashboard で削除する)
function Add-DashboardJumpLink {
    param($Layout, $Position, [string]$TargetSheetName)
    $sheet = $Layout.Sheet
    $w = 54.0
    try {
        if ($null -eq $Layout.Link) {
            $shp = $sheet.Shapes.AddTextbox(1, 0, 0, $w, 16)
            $shp.Placement = 2
            $shp.Fill.Visible = 0
            $shp.Line.Visible = 0
            # テキストボックスの「オブジェクトを印刷する」は DrawingObject 側の設定。
            # ControlFormat はフォーム コントロール用で、テキストボックスでは失敗することがある。
            $printOff = $false
            try { $shp.DrawingObject.PrintObject = $false; $printOff = $true } catch { }
            if (-not $printOff) { try { $shp.ControlFormat.PrintObject = $false } catch { } }
            $tf = $shp.TextFrame2
            $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 0; $tf.MarginBottom = 0
            $text = $tf.TextRange
            $text.Text = '詳細 ↗'
            $text.ParagraphFormat.Alignment = 3   # msoAlignRight
            $font = $text.Font
            $font.Name = $FontName
            $font.Size = 8.5
            $font.Fill.ForeColor.RGB = [int](ConvertTo-ExcelColor $script:ColorLink)
            $Layout.Link = $shp
        }
        $link = $Layout.Link.Duplicate()
        $link.Left = $Position.Left + $Layout.ChartWidth - $w - 8.0
        $link.Top = $Position.Top + 5.0
        [void]$sheet.Hyperlinks.Add($link, '', ((Get-SheetRef $TargetSheetName) + '!A1'), 'このグラフの表と統計を開く')
    }
    catch { }
}

# ダッシュボードの配置。改ページは行の境界にしか入れられないため、グラフの各段をセルの行にそろえる。
# 1 段 = グラフの高さ + すき間。行の高さで割り切れない分は、段の最後の行の高さで調整する。
# 標準の行の高さは、保存して開き直すと変わることがあり (14.55pt → 14.4pt など)、段が増えるほど位置がずれるため、
# どの表示倍率でも整数ピクセルになる 15pt を明示的に設定する
function New-DashboardLayout {
    param($Sheet, [int]$TopRow, [int]$ChartCount, [int]$ChartsPerRow, [double]$ChartWidth, [double]$ChartHeight)
    $gap = 12.0
    $rowH = 15.0
    $pitch = $ChartHeight + $gap
    $rows = [int][Math]::Floor($pitch / $rowH)
    $rest = $pitch - $rows * $rowH
    if ($rest -ge 1.0) { $rows++ } else { $rest = 0.0 }
    $lines = [int][Math]::Ceiling($ChartCount / $ChartsPerRow)
    $Sheet.Range(('{0}:{1}' -f $TopRow, ($TopRow + $lines * $rows - 1))).RowHeight = $rowH
    return @{
        Sheet = $Sheet; TopRow = $TopRow; PerRow = $ChartsPerRow; Margin = 10.0; Gap = $gap; Pitch = $pitch
        BlockRows = $rows; RestHeight = $rest; ChartWidth = $ChartWidth; Tops = @{}; Link = $null
    }
}

# 0 から始まる番号のグラフを置く位置
function Get-DashboardPosition {
    param($Layout, [int]$Index)
    $line = [int][Math]::Floor($Index / $Layout.PerRow)
    if (-not $Layout.Tops.ContainsKey($line)) {
        $first = $Layout.TopRow + $line * $Layout.BlockRows
        if ($Layout.RestHeight -gt 0) { $Layout.Sheet.Rows($first + $Layout.BlockRows - 1).RowHeight = $Layout.RestHeight }
        # 行の先頭から少し下げ、わずかな丸めの差があってもグラフが前の段の行にはみ出さないようにする
        $Layout.Tops[$line] = [double]$Layout.Sheet.Cells($first, 1).Top + 3.0
    }
    return @{ Left = $Layout.Margin + ($Index % $Layout.PerRow) * ($Layout.ChartWidth + $Layout.Gap); Top = $Layout.Tops[$line] }
}

# 印刷時に 2 ページ目以降の先頭に来るグラフの段 (0 から始まる番号) を求める。
# 幅を 1 ページに合わせる縮小率から 1 ページに入る高さを計算し、段の途中で切れないようにする
function Get-DashboardPageBreak {
    param([int]$Lines, [double]$HeaderHeight, [double]$Pitch, [double]$Gap, [double]$ContentWidth, [double]$PageWidth, [double]$PageHeight)
    $breaks = New-Object 'System.Collections.Generic.List[int]'
    $scale = [Math]::Max(0.1, [Math]::Min(1.0, [Math]::Floor(100.0 * $PageWidth / $ContentWidth) / 100.0))
    # 印刷時の列幅はプリンターの文字幅で決まり、実際の縮小率は画面の寸法から求めた値より数 % 大きくなるため、余裕を見込む
    $room = $PageHeight / $scale * 0.9
    $line = [int][Math]::Max(1.0, [Math]::Floor(($room - $HeaderHeight + $Gap) / $Pitch))
    $perPage = [int][Math]::Max(1.0, [Math]::Floor(($room + $Gap) / $Pitch))
    while ($line -lt $Lines) {
        $breaks.Add($line)
        $line += $perPage
    }
    return , $breaks.ToArray()
}

# ダッシュボードの背景と印刷設定
function Complete-Dashboard {
    param($Excel, $Sheet, $Layout, [int]$ChartCount)
    if ($null -ne $Layout.Link) { try { [void]$Layout.Link.Delete() } catch { } }
    $lines = [int][Math]::Ceiling($ChartCount / $Layout.PerRow)
    $usedCols = [Math]::Min($ChartCount, $Layout.PerRow)
    $lastRow = $Layout.TopRow + $lines * $Layout.BlockRows - 1
    $width = $Layout.Margin * 2 + $usedCols * ($Layout.ChartWidth + $Layout.Gap) - $Layout.Gap
    # 右端の列の幅を調整して左右の余白をそろえる
    $stdW = [double]$Sheet.Columns(1).Width
    $stdChars = [double]$Sheet.Columns(1).ColumnWidth
    $lastCol = [int][Math]::Ceiling($width / $stdW)
    $edge = $width - ($lastCol - 1) * $stdW
    try { $Sheet.Columns($lastCol).ColumnWidth = [Math]::Max(0.3, $stdChars * $edge / $stdW) } catch { }
    $area = $Sheet.Range((Get-RangeAddress 1 1 $lastRow $lastCol))
    $area.Interior.Color = [int](ConvertTo-ExcelColor $script:ColorDashBack)
    # A4 横・余白 0.5 インチ (36pt)。用紙と余白もここで決めておけば、改ページの計算のために読み直さずに済む
    # (印刷設定は 1 項目ごとにプリンターへの問い合わせが入り、特に時間がかかる)
    $edgePt = 36.0
    # 既定のプリンターが A4 に対応しない場合 (ラベルプリンターなど) は、用紙の指定だけを外してやり直す
    foreach ($usePaper in $true, $false) {
        try {
            $Excel.PrintCommunication = $false
            $ps = $Sheet.PageSetup
            $ps.PrintArea = $area.Address()
            $ps.Orientation = $xl.Landscape
            if ($usePaper) { $ps.PaperSize = $xl.PaperA4 }
            $ps.LeftMargin = $edgePt
            $ps.RightMargin = $edgePt
            $ps.TopMargin = $edgePt
            $ps.BottomMargin = $edgePt
            $ps.CenterHorizontally = $true
            $ps.CenterFooter = '&P / &N'
            $ps.Zoom = $false
            $ps.FitToPagesWide = 1
            $ps.FitToPagesTall = $false
            $Excel.PrintCommunication = $true
            break
        }
        catch {
            # プリンターが 1 台も無い環境などでは、印刷設定を省略してブックの作成を続ける
            try { $Excel.PrintCommunication = $true } catch { }
        }
    }
    try {
        $breaks = Get-DashboardPageBreak -Lines $lines -HeaderHeight $Layout.Tops[0] -Pitch $Layout.Pitch -Gap $Layout.Gap -ContentWidth $width `
            -PageWidth (841.9 - 2 * $edgePt) -PageHeight (595.3 - 2 * $edgePt)
        foreach ($line in $breaks) { [void]$Sheet.HPageBreaks.Add($Sheet.Cells($Layout.TopRow + $line * $Layout.BlockRows, 1)) }
    }
    catch { }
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
    $color = [int](ConvertTo-ExcelColor '#d5dbdb')
    try {
        # 一括設定は外枠 4 辺 + 内側 2 辺を一気に設定し、斜め罫線は触らない (3 COM 呼び出し)
        $b.LineStyle = $xl.Continuous
        $b.Weight = [int]$xl.Thin
        $b.Color = $color
    }
    catch {
        foreach ($idx in 7, 8, 9, 10, 11, 12) {   # 左・上・下・右・内側縦・内側横
            try {
                $edge = $b.Item($idx)
                $edge.LineStyle = $xl.Continuous
                $edge.Weight = [int]$xl.Thin
                $edge.Color = $color
            }
            catch { }
        }
    }
}

function Format-DateText {
    param([datetime]$Value, [bool]$WithSeconds)
    if ($WithSeconds) { return $Value.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) }
    return $Value.ToString('yyyy/MM/dd HH:mm', $script:Inv)
}

# シート名を設定し、実際に付いた名前を返す。想定外の理由で拒否されても、別名にして変換を続ける
function Set-SheetName {
    param($Sheet, [string]$Name)
    try { $Sheet.Name = $Name; return $Name } catch { }
    # 文字・数字以外が原因とみて置き換えた名前 → 固定の名前 の順に試す
    foreach ($base in @(($Name -replace '[^\p{L}\p{Nd}_\-\(\) ]', '_'), 'グラフ')) {
        $alt = Get-UniqueSheetName -Name $base -Used $script:UsedSheetNames
        try { $Sheet.Name = $alt; return $alt } catch { }
    }
    return [string]$Sheet.Name
}

# 値が続けて同じになる範囲をまとめる。同じ書式の行・列を一度に設定し、Excel の呼び出し回数を減らすために使う
function Get-ValueRun {
    param([object[]]$Values)
    $runs = New-Object 'System.Collections.Generic.List[object]'
    $i = 0
    while ($i -lt $Values.Length) {
        $last = $i
        while ($last + 1 -lt $Values.Length -and $Values[$last + 1] -ceq $Values[$i]) { $last++ }
        $runs.Add([pscustomobject]@{ First = $i; Last = $last; Value = $Values[$i] })
        $i = $last + 1
    }
    return , $runs.ToArray()
}

# 時刻を縦、系列を横に並べた表を書き込む。値の無い時刻は空欄にする。
# 列が多く値がまばらな CSV では表全体の配列が元の CSV よりはるかに大きくなるため、行のまとまりごとに分けて渡す
function Write-DataSheetValues {
    param($Sheet, [int]$Top, [datetime[]]$Times, $Series, [int]$CellBudget = 250000, [int]$Left = 1)
    $n = $Series.Count
    $cols = $n + 1
    $headers = [string[]]::new($n)
    $sTimes = [datetime[][]]::new($n)
    $sValues = [double[][]]::new($n)
    $next = [int[]]::new($n)
    for ($j = 0; $j -lt $n; $j++) {
        $headers[$j] = ConvertTo-CellText $Series[$j].Label
        $sTimes[$j] = $Series[$j].Times
        $sValues[$j] = $Series[$j].Values
    }
    $fast = Test-CwFastCore ([long]$Times.Length * $cols) 10000
    $blockRows = [Math]::Max(1, [int][Math]::Floor($CellBudget / [double]$cols) - 1)
    for ($start = 0; $start -lt $Times.Length; $start += $blockRows) {
        $len = [Math]::Min($blockRows, $Times.Length - $start)
        $lead = if ($start -eq 0) { 1 } else { 0 }
        if ($fast) {
            $arr = [CwFastCore]::BuildDataSheetBlock($Times,$headers,$sTimes,$sValues,$next,$start,$len)
        } else {
            $arr = New-Object 'object[,]' ($len + $lead),$cols
            if ($lead) {
                $arr[0,0] = '日時'
                for ($j = 0; $j -lt $n; $j++) { $arr[0,($j+1)] = $headers[$j] }
            }
            for ($i = 0; $i -lt $len; $i++) {
                $time = $Times[$start+$i]
                $arr[($i+$lead),0] = $time.ToOADate()
                for ($j = 0; $j -lt $n; $j++) {
                    $k = $next[$j]
                    if ($k -lt $sTimes[$j].Length -and $sTimes[$j][$k] -eq $time) {
                        $arr[($i+$lead),($j+1)] = $sValues[$j][$k]
                        $next[$j]++
                    }
                }
            }
        }
        $first = $Top + $start + 1 - $lead
        $Sheet.Range($Sheet.Cells($first,$Left),$Sheet.Cells(($first+$len+$lead-1),($Left+$cols-1))).Value2 = [object[,]]$arr
    }
}

# グラフ 1 個分のシートを追加し、付いたシート名を返す
function Add-DataSheet {
    param($Workbook, $After, $Dataset, [string]$SheetName, $Source, [string]$DashboardName, [string]$SummaryName = '')
    $ws = $Workbook.Worksheets.Add([System.Reflection.Missing]::Value, $After)
    try {
        $SheetName = Set-SheetName -Sheet $ws -Name $SheetName
        $null = Write-DataSheet -Workbook $Workbook -Sheet $ws -Dataset $Dataset -Source $Source -DashboardName $DashboardName -SummaryName $SummaryName
        return $SheetName
    }
    catch {
        # 作りかけのシートを残さない
        try { [void]$ws.Delete() } catch { }
        throw
    }
}

# グラフ 1 個分のシート: 時系列データの表 + 拡大グラフ + 系列ごとの統計
function Write-DataSheet {
    param($Workbook, $Sheet, $Dataset, $Source, [string]$DashboardName, [string]$SummaryName = '')
    $ws = $Sheet
    $nS = $Dataset.Series.Count
    $headTop = 4

    # ---- 見出し ----
    $cell = $ws.Cells(1, 1)
    $cell.Value2 = [string](ConvertTo-CellText $Dataset.Title)
    Set-FontStyle -Font $cell.Font -Size 14 -HexColor $script:ColorTitle -Bold $true
    $periodLabel = Format-Duration $Dataset.Period
    $seenPeriod = New-Object 'System.Collections.Generic.HashSet[double]'
    $fromCsv = 0
    foreach ($s in $Dataset.Series) {
        if ($s.Period -gt 0) {
            [void]$seenPeriod.Add([double]$s.Period)
            if ($s.PeriodFromCsv) { $fromCsv++ }
        }
    }
    if ($seenPeriod.Count -gt 1) { $periodLabel = '系列ごとに異なる (グラフの下の統計表を参照)' }
    elseif ($seenPeriod.Count -eq 1 -and $fromCsv -eq 0) { $periodLabel += ' (時刻から推定)' }
    elseif ($seenPeriod.Count -eq 1) { $periodLabel += ' (CSV の Period)' }
    $info = 'ファイル: {0}　／　時間範囲: {1} ～ {2}　／　データ間隔: {3}　／　系列数: {4}　／　タイムゾーン: {5}' -f `
        $Dataset.DisplayName, (Format-DateText $Dataset.Start $Dataset.HasSeconds), (Format-DateText $Dataset.End $Dataset.HasSeconds),
        $periodLabel, $nS, $Dataset.TzLabel
    if ($Dataset.IncompleteColumns -gt 0) { $info += '　／　注意: 取得が完了していない系列を含みます (統計は取得できた点だけで計算)' }
    $cell = $ws.Cells(2, 1)
    $cell.Value2 = [string](ConvertTo-CellText $info)
    Set-FontStyle -Font $cell.Font -Size 9 -HexColor $script:ColorText
    [void]$ws.Hyperlinks.Add($ws.Cells(3, 1), '', ((Get-SheetRef $DashboardName) + '!A1'), 'ダッシュボードへ移動', '« ダッシュボード')
    $infoCol = 2
    if (-not [string]::IsNullOrWhiteSpace($SummaryName)) {
        [void]$ws.Hyperlinks.Add($ws.Cells(3, 2), '', ((Get-SheetRef $SummaryName) + '!A1'), 'グラフと系列の一覧へ移動', '一覧へ »')
        $infoCol = 3
    }
    $cell = $ws.Cells(3, $infoCol)
    $cell.Value2 = [string](ConvertTo-CellText ('CSV の形式: {0}　／　文字コード: {1}　／　区切り文字: {2}' -f $Dataset.Layout, $Dataset.Encoding, $Dataset.Delimiter))
    Set-FontStyle -Font $cell.Font -Size 9 -HexColor $script:ColorText

    # ---- 時系列データの表 (全系列の時刻を合わせた表。値が無い時刻は空欄) ----
    # 系列ごとに同じ日時が並ぶことが多いため、全データ点を連結する前に重複を除く。
    $set = [System.Collections.Generic.HashSet[datetime]]::new()
    foreach ($s in $Dataset.Series) { $set.UnionWith($s.Times) }
    $times = [datetime[]]::new($set.Count)
    $set.CopyTo($times)
    [Array]::Sort($times)
    if ($nS + 12 -gt 16384) { throw '系列と統計表の列数が Excel の上限を超えています。' }
    if ($times.Length + $headTop -gt 1048576) { throw 'データ行数が Excel の上限を超えています。' }
    Write-DataSheetValues -Sheet $ws -Top $headTop -Times $times -Series $Dataset.Series
    $lastRow = $headTop + $times.Length
    $timeFmt = 'yyyy/mm/dd hh:mm'
    if ($Dataset.HasSeconds) { $timeFmt = 'yyyy/mm/dd hh:mm:ss' }
    $ws.Range((Get-RangeAddress ($headTop + 1) 1 $lastRow 1)).NumberFormat = $timeFmt
    foreach ($run in (Get-ValueRun -Values @($Dataset.Series | ForEach-Object { $_.IsInteger }))) {
        if ($run.Value) { $ws.Range((Get-RangeAddress ($headTop + 1) ($run.First + 2) $lastRow ($run.Last + 2))).NumberFormat = '#,##0' }
    }
    $hdr = $ws.Range((Get-RangeAddress $headTop 1 $headTop ($nS + 1)))
    Set-HeaderStyle $hdr
    $ws.Columns(1).ColumnWidth = [double]$(if ($Dataset.HasSeconds) { 20 } else { 17 })
    $ws.Range((Get-RangeAddress 1 2 1 ($nS + 1))).EntireColumn.ColumnWidth = 16
    for ($j = 0; $j -lt $nS; $j++) {
        # 桁区切り付きで 16 文字に収まらない列だけ広げる
        $s = $Dataset.Series[$j]
        if (-not $s.IsInteger -or $s.MaxAbs -lt 1e10) { continue }
        $ws.Columns($j + 2).ColumnWidth = Get-NumberColumnWidth -Minimum 16 -Values @($s.Min, $s.Max) -Formats @('#,##0', '#,##0')
    }
    $ws.Columns($nS + 2).ColumnWidth = 3
    try { [void]$ws.Rows($headTop).AutoFit() } catch { }
    [void]$ws.Range((Get-RangeAddress $headTop 1 $lastRow ($nS + 1))).AutoFilter()

    # ---- 統計表の列幅 (グラフ作成前に設定してグラフの大きさを保つ) ----
    $sc = $nS + 3
    $peakW = [double]$(if ($Dataset.HasSeconds) { 20 } else { 17 })
    $all = $Dataset.Series
    $formats = [string[]]@($all | ForEach-Object { if ($_.Count -gt 0) { Get-ValueNumberFormat -Series $_ } else { '' } })
    $avgFormats = [string[]]@($all | ForEach-Object { if ($_.Count -gt 0) { Get-ValueNumberFormat -Series $_ -ForAverage } else { '' } })
    $widths = @(30, 11,
        (Get-NumberColumnWidth -Minimum 12 -Values @($all | ForEach-Object { $_.Min }) -Formats $formats),
        (Get-NumberColumnWidth -Minimum 12 -Values @($all | ForEach-Object { $_.Max }) -Formats $formats),
        $peakW,
        (Get-NumberColumnWidth -Minimum 12 -Values @($all | ForEach-Object { $_.Avg }) -Formats $avgFormats),
        (Get-NumberColumnWidth -Minimum 14 -Values @($all | ForEach-Object { $_.Sum }) -Formats $formats),
        (Get-NumberColumnWidth -Minimum 12 -Values @($all | ForEach-Object { $_.Last }) -Formats $formats),
        12)
    for ($k = 0; $k -lt $widths.Count; $k++) { $ws.Columns($sc + $k).ColumnWidth = [double]$widths[$k] }

    # ---- 拡大グラフ (表の右側) ----
    $chartTop = $ws.Cells($headTop + 1, 1).Top
    $chartH = 360.0
    $statCols = $ws.Range((Get-RangeAddress 1 $sc 1 ($sc + $widths.Count - 1)))
    $chartW = [Math]::Max(560.0, [double]$statCols.Width)
    # 選択セルの周囲に表があると、Excel はその表を元データとしてグラフを作り始める。離れた空白セルを選んで避ける
    [void]$ws.Cells(1, $sc).Select()
    $null = Add-CwChart -Sheet $ws -Left $statCols.Left -Top $chartTop -Width $chartW -Height $chartH -Dataset $Dataset -Source $Source

    # ---- 系列ごとの統計 (グラフの下) ----
    $stdH = [Math]::Max(1.0, [double]$ws.StandardHeight)
    $r = $headTop + 1 + [int][Math]::Floor(($chartH + 12.0) / $stdH)
    while ($r -gt ($headTop + 1) -and $ws.Cells($r - 1, 1).Top -ge ($chartTop + $chartH + 12)) { $r-- }
    while ($ws.Cells($r, 1).Top -lt ($chartTop + $chartH + 12)) { $r++ }
    $st = New-Object 'object[,]' ($nS + 1), 9
    $heads = @('系列', 'データ点数', '最小', '最大', '最大値の日時', '平均', '合計', '最新値', 'データ間隔')
    for ($k = 0; $k -lt 9; $k++) { $st[0, $k] = $heads[$k] }
    for ($j = 0; $j -lt $nS; $j++) {
        $s = $Dataset.Series[$j]
        $maxT = if ($null -ne $s.MaxTime) { $s.MaxTime.ToOADate() } else { $null }
        $st[($j + 1), 0] = '■ ' + $s.Label
        $st[($j + 1), 1] = $s.Count
        $st[($j + 1), 2] = $s.Min
        $st[($j + 1), 3] = $s.Max
        $st[($j + 1), 4] = $maxT
        $st[($j + 1), 5] = $s.Avg
        $st[($j + 1), 6] = $s.Sum
        $st[($j + 1), 7] = $s.Last
        $st[($j + 1), 8] = Format-Duration $s.Period
    }
    $stRange = $ws.Range((Get-RangeAddress $r $sc ($r + $nS) ($sc + 8)))
    $ws.Range((Get-RangeAddress ($r + 1) $sc ($r + $nS) $sc)).NumberFormat = '@'
    $stRange.Value2 = [object[,]]$st
    Set-HeaderStyle $ws.Range((Get-RangeAddress $r $sc $r ($sc + 8)))
    Set-TableBorder $stRange
    $ws.Range((Get-RangeAddress ($r + 1) ($sc + 1) ($r + $nS) ($sc + 1))).NumberFormat = '#,##0'
    $ws.Range((Get-RangeAddress ($r + 1) ($sc + 4) ($r + $nS) ($sc + 4))).NumberFormat = $timeFmt
    for ($j = 0; $j -lt $nS; $j++) {
        $ws.Cells($r + 1 + $j, $sc).Characters(1, 1).Font.Color = [int](ConvertTo-ExcelColor $script:CwPalette[$j % $script:CwPalette.Count])
    }
    # 値の大きさが近い系列は書式も同じになるため、続く行をまとめて設定する
    foreach ($run in (Get-ValueRun -Values $formats)) {
        if ($run.Value -eq '') { continue }
        $r1 = $r + 1 + $run.First
        $r2 = $r + 1 + $run.Last
        $ws.Range((Get-RangeAddress $r1 ($sc + 2) $r2 ($sc + 3))).NumberFormat = $run.Value   # 最小・最大
        $ws.Range((Get-RangeAddress $r1 ($sc + 6) $r2 ($sc + 7))).NumberFormat = $run.Value   # 合計・最新値
    }
    foreach ($run in (Get-ValueRun -Values $avgFormats)) {
        if ($run.Value -ne '') { $ws.Range((Get-RangeAddress ($r + 1 + $run.First) ($sc + 5) ($r + 1 + $run.Last) ($sc + 5))).NumberFormat = $run.Value }
    }
    $ws.Range((Get-RangeAddress ($r + 1) ($sc + 8) ($r + $nS) ($sc + 8))).HorizontalAlignment = $xl.HAlignCenter
    $ws.Range((Get-RangeAddress ($r + 1) $sc ($r + $nS) $sc)).WrapText = $true
    $note = $r + $nS + 1
    $ws.Cells($note, $sc).Value2 = '※ 最小・最大・平均・合計は、グラフのデータ点 (CSV の値) から計算した参考値です。CloudWatch の統計 (Average・Sum など) とは一致しないことがあります。'
    Set-FontStyle -Font $ws.Cells($note, $sc).Font -Size 9 -HexColor $script:ColorText

    # ---- CSV の見出しより前の行 (Id・Unit・Period など) ----
    if ($Dataset.Meta.Count -gt 0) {
        $m = $note + 2
        $ws.Cells($m, $sc).Value2 = 'CSV の見出しより前に書かれていた情報'
        $ws.Cells($m, $sc).Font.Bold = $true
        foreach ($line in $Dataset.Meta) {
            $m++
            # 系列が数百本あると 1 行が非常に長くなり、セルの上限 (32,767 文字) を超えると書き込みに失敗する
            if ($line.Length -gt 1000) { $line = (Get-SafeSheetSlice -Text $line -MaxLen 1000) + ' …(以下省略)' }
            $ws.Cells($m, $sc).Value2 = [string](ConvertTo-CellText $line)
        }
    }

    # ---- 見出し行と日時列の固定 ----
    # グラフ作成直後は FreezePanes の直接操作が失敗する場合があるため、固定基準セル (B5) を選択してから固定する
    Set-FrozenPane -Workbook $Workbook -Sheet $ws -Row ($headTop + 1) -Column 2
}

# 指定したセルの上と左を固定する。スクロールした状態で固定すると隠れた行・列が表示できなくなるため、先頭に戻してから行う
function Set-FrozenPane {
    param($Workbook, $Sheet, [int]$Row, [int]$Column)
    try {
        $Sheet.Activate()
        $win = $Workbook.Windows.Item(1)
        $win.ScrollRow = 1
        $win.ScrollColumn = 1
        [void]$Sheet.Cells($Row, $Column).Select()
        $win.FreezePanes = $true
    }
    catch { }
}

# 一覧シート: グラフ / 系列ごとの統計とリンク
function Write-SummarySheet {
    param($Sheet, $Rows, $Links)
    $Sheet.Cells(1, 1).Value2 = '一覧'
    Set-FontStyle -Font $Sheet.Cells(1, 1).Font -Size 14 -HexColor $script:ColorTitle -Bold $true
    $Sheet.Cells(2, 1).Value2 = 'グラフ名をクリックすると、そのグラフのシートを開きます。最小・最大・平均・合計は、グラフのデータ点 (CSV の値) から計算した参考値です。'
    Set-FontStyle -Font $Sheet.Cells(2, 1).Font -Size 9 -HexColor $script:ColorText

    $heads = @('No.', 'グラフ', '系列', 'データ点数', '最小', '最大', '最大値の日時', '平均', '合計', '最新値', '開始日時', '終了日時', 'データ間隔', '単位', 'CSV ファイル', 'CSV の形式')
    $nC = $heads.Count
    $top = 4
    $arr = New-Object 'object[,]' ($Rows.Count + 1), $nC
    for ($k = 0; $k -lt $nC; $k++) { $arr[0, $k] = $heads[$k] }
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $row = $Rows[$i]
        for ($k = 0; $k -lt $nC; $k++) { $arr[($i + 1), $k] = $row.Cells[$k] }
    }
    $last = $top + $Rows.Count
    $rng = $Sheet.Range((Get-RangeAddress $top 1 $last $nC))
    $rng.Value2 = [object[,]]$arr
    Set-HeaderStyle $Sheet.Range((Get-RangeAddress $top 1 $top $nC))
    Set-TableBorder $rng
    $Sheet.Range((Get-RangeAddress ($top + 1) 4 $last 4)).NumberFormat = '#,##0'
    $Sheet.Range((Get-RangeAddress ($top + 1) 7 $last 7)).NumberFormat = 'yyyy/mm/dd hh:mm'
    $Sheet.Range((Get-RangeAddress ($top + 1) 11 $last 12)).NumberFormat = 'yyyy/mm/dd hh:mm'
    $anySec = $false
    $formats = [string[]]@($Rows | ForEach-Object { [string]$_.Format })
    $avgFormats = [string[]]@($Rows | ForEach-Object { [string]$_.AvgFormat })
    foreach ($run in (Get-ValueRun -Values $formats)) {
        if ($run.Value -eq '') { continue }
        $r1 = $top + 1 + $run.First
        $r2 = $top + 1 + $run.Last
        $Sheet.Range((Get-RangeAddress $r1 5 $r2 6)).NumberFormat = $run.Value    # 最小・最大
        $Sheet.Range((Get-RangeAddress $r1 9 $r2 10)).NumberFormat = $run.Value   # 合計・最新値
    }
    foreach ($run in (Get-ValueRun -Values $avgFormats)) {
        if ($run.Value -ne '') { $Sheet.Range((Get-RangeAddress ($top + 1 + $run.First) 8 ($top + 1 + $run.Last) 8)).NumberFormat = $run.Value }
    }
    foreach ($run in (Get-ValueRun -Values @($Rows | ForEach-Object { $_.WithSeconds }))) {
        if (-not $run.Value) { continue }
        $anySec = $true
        $r1 = $top + 1 + $run.First
        $r2 = $top + 1 + $run.Last
        $Sheet.Range((Get-RangeAddress $r1 7 $r2 7)).NumberFormat = 'yyyy/mm/dd hh:mm:ss'
        $Sheet.Range((Get-RangeAddress $r1 11 $r2 12)).NumberFormat = 'yyyy/mm/dd hh:mm:ss'
    }
    for ($i = 0; $i -lt $Rows.Count; $i++) { $Sheet.Cells($top + 1 + $i, 3).Characters(1, 1).Font.Color = [int]$Rows[$i].Color }
    foreach ($lnk in $Links) {
        $cell = $Sheet.Cells($top + 1 + $lnk.RowIndex, 2)
        [void]$Sheet.Hyperlinks.Add($cell, '', ((Get-SheetRef $lnk.SheetName) + '!A1'), 'このグラフのシートを開く', [System.Reflection.Missing]::Value)
    }
    $dateWidth = $(if ($anySec) { 20 } else { 17 })
    $widths = @(7, 30, 34, 11, 12, 12, $dateWidth, 12, 14, 12, $dateWidth, $dateWidth, 12, 13, 34, 26)
    foreach ($k in 4, 5, 7, 8, 9) {   # 最小・最大・平均・合計・最新値
        $widths[$k] = Get-NumberColumnWidth -Minimum $widths[$k] -Values @($Rows | ForEach-Object { $_.Cells[$k] }) -Formats $(if ($k -eq 7) { $avgFormats } else { $formats })
    }
    $Sheet.Range((Get-RangeAddress ($top + 1) 13 $last 14)).HorizontalAlignment = $xl.HAlignCenter   # データ間隔・単位
    for ($k = 0; $k -lt $nC; $k++) { $Sheet.Columns($k + 1).ColumnWidth = [double]$widths[$k] }
    $Sheet.Range((Get-RangeAddress ($top + 1) 2 $last 3)).WrapText = $true
    [void]$rng.AutoFilter()
}

# =====================================================================================
#  入力の解決
# =====================================================================================

function Select-ModernFolder {
    param([string]$InitialDir, [System.Windows.Forms.IWin32Window]$Owner = $null)
    $ofd = New-Object System.Windows.Forms.OpenFileDialog
    try {
        $ofd.Title = 'CloudWatch の CSV ファイルが入ったフォルダーを選択してください'
        $ofd.InitialDirectory = $InitialDir
        $ofd.ValidateNames = $false
        $ofd.CheckFileExists = $false
        $ofd.CheckPathExists = $true
        $ofd.FileName = 'このフォルダーを選択'
        $res = if ($null -ne $Owner) { $ofd.ShowDialog($Owner) } else { $ofd.ShowDialog() }
        if ($res -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
        if (Test-Path -LiteralPath $ofd.FileName -PathType Container) { return $ofd.FileName }
        return (Split-Path -Path $ofd.FileName -Parent)
    }
    finally {
        $ofd.Dispose()
    }
}

function Select-CsvFiles {
    param([string]$InitialDir, [System.Windows.Forms.IWin32Window]$Owner = $null)
    $ofd = New-Object System.Windows.Forms.OpenFileDialog
    try {
        $ofd.Title = '変換する CloudWatch CSV ファイルを選択してください (複数選択可)'
        $ofd.InitialDirectory = $InitialDir
        $ofd.Filter = 'CSV ファイル (*.csv)|*.csv|すべてのファイル (*.*)|*.*'
        $ofd.Multiselect = $true
        $ofd.CheckFileExists = $true
        $res = if ($null -ne $Owner) { $ofd.ShowDialog($Owner) } else { $ofd.ShowDialog() }
        if ($res -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
        return , [string[]]$ofd.FileNames
    }
    finally {
        $ofd.Dispose()
    }
}

# 引数なし (ダブルクリック起動時) の設定・入力選択ダイアログ
function Show-InputDialog {
    $initial = Join-Path $env:USERPROFILE 'Downloads'
    if (-not (Test-Path -LiteralPath $initial)) { $initial = [Environment]::GetFolderPath('MyDocuments') }
    if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) {
        $folder = Select-InputFolder
        if ([string]::IsNullOrEmpty($folder)) { return $null }
        return @{ Paths = @($folder) }
    }

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'CloudWatch メトリクス CSV → Excel グラフ変換'
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.TopMost = $true
    $form.Font = New-Object System.Drawing.Font('Meiryo UI', 9)
    $form.ClientSize = New-Object System.Drawing.Size(560, 356)

    $lblSrc = New-Object System.Windows.Forms.Label
    $lblSrc.Text = '対象の CSV フォルダー、または CSV ファイル (複数選択可):'
    $lblSrc.Location = New-Object System.Drawing.Point(16, 14)
    $lblSrc.AutoSize = $true

    $txtPath = New-Object System.Windows.Forms.TextBox
    $txtPath.Location = New-Object System.Drawing.Point(16, 36)
    $txtPath.Size = New-Object System.Drawing.Size(528, 24)
    $txtPath.Text = $initial

    $btnFolder = New-Object System.Windows.Forms.Button
    $btnFolder.Text = 'フォルダーを選択...'
    $btnFolder.Location = New-Object System.Drawing.Point(16, 66)
    $btnFolder.Size = New-Object System.Drawing.Size(150, 28)

    $btnFiles = New-Object System.Windows.Forms.Button
    $btnFiles.Text = 'CSV ファイルを選択...'
    $btnFiles.Location = New-Object System.Drawing.Point(174, 66)
    $btnFiles.Size = New-Object System.Drawing.Size(160, 28)

    $lblHint = New-Object System.Windows.Forms.Label
    $lblHint.Text = '※ ダウンロードフォルダーから特定の CSV だけを選ぶこともできます'
    $lblHint.Location = New-Object System.Drawing.Point(16, 100)
    $lblHint.AutoSize = $true
    $lblHint.ForeColor = [System.Drawing.Color]::DimGray

    $grp = New-Object System.Windows.Forms.GroupBox
    $grp.Text = '変換オプション'
    $grp.Location = New-Object System.Drawing.Point(16, 126)
    $grp.Size = New-Object System.Drawing.Size(528, 170)

    $lblTz = New-Object System.Windows.Forms.Label
    $lblTz.Text = 'タイムゾーン:'
    $lblTz.Location = New-Object System.Drawing.Point(14, 26)
    $lblTz.AutoSize = $true

    $cmbTz = New-Object System.Windows.Forms.ComboBox
    $cmbTz.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbTz.Location = New-Object System.Drawing.Point(110, 22)
    $cmbTz.Size = New-Object System.Drawing.Size(185, 24)
    [void]$cmbTz.Items.Add('ローカル時刻 (PC)')
    [void]$cmbTz.Items.Add('UTC')
    [void]$cmbTz.Items.Add('CSV の表記のまま')
    $cmbTz.SelectedIndex = switch ($TimeZone) { 'UTC' { 1 } 'AsIs' { 2 } default { 0 } }

    $lblCpr = New-Object System.Windows.Forms.Label
    $lblCpr.Text = '1 行のグラフ数:'
    $lblCpr.Location = New-Object System.Drawing.Point(320, 26)
    $lblCpr.AutoSize = $true

    $numCpr = New-Object System.Windows.Forms.NumericUpDown
    $numCpr.Minimum = 1
    $numCpr.Maximum = 6
    $numCpr.Value = [decimal]$ChartsPerRow
    $numCpr.Location = New-Object System.Drawing.Point(420, 22)
    $numCpr.Size = New-Object System.Drawing.Size(60, 24)

    $chkAssumeUtc = New-Object System.Windows.Forms.CheckBox
    $chkAssumeUtc.Text = 'タイムゾーン表記のない時刻を UTC とみなす (-AssumeUtc)'
    $chkAssumeUtc.Location = New-Object System.Drawing.Point(14, 54)
    $chkAssumeUtc.AutoSize = $true
    $chkAssumeUtc.Checked = [bool]$AssumeUtc

    $chkRecurse = New-Object System.Windows.Forms.CheckBox
    $chkRecurse.Text = 'サブフォルダー内の CSV も含める (-Recurse)'
    $chkRecurse.Location = New-Object System.Drawing.Point(14, 78)
    $chkRecurse.AutoSize = $true
    $chkRecurse.Checked = [bool]$Recurse

    $lblY = New-Object System.Windows.Forms.Label
    $lblY.Text = 'Y 軸 (空欄=自動):'
    $lblY.Location = New-Object System.Drawing.Point(14, 106)
    $lblY.AutoSize = $true

    $lblYMin = New-Object System.Windows.Forms.Label
    $lblYMin.Text = '最小'
    $lblYMin.Location = New-Object System.Drawing.Point(130, 106)
    $lblYMin.AutoSize = $true

    $txtYMin = New-Object System.Windows.Forms.TextBox
    $txtYMin.Location = New-Object System.Drawing.Point(165, 102)
    $txtYMin.Size = New-Object System.Drawing.Size(80, 24)
    if ($null -ne $YAxisMin) { $txtYMin.Text = ([double]$YAxisMin).ToString($script:Inv) }

    $lblYMax = New-Object System.Windows.Forms.Label
    $lblYMax.Text = '最大'
    $lblYMax.Location = New-Object System.Drawing.Point(260, 106)
    $lblYMax.AutoSize = $true

    $txtYMax = New-Object System.Windows.Forms.TextBox
    $txtYMax.Location = New-Object System.Drawing.Point(295, 102)
    $txtYMax.Size = New-Object System.Drawing.Size(80, 24)
    if ($null -ne $YAxisMax) { $txtYMax.Text = ([double]$YAxisMax).ToString($script:Inv) }

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = '見出し:'
    $lblTitle.Location = New-Object System.Drawing.Point(14, 134)
    $lblTitle.AutoSize = $true

    $txtTitle = New-Object System.Windows.Forms.TextBox
    $txtTitle.Location = New-Object System.Drawing.Point(110, 130)
    $txtTitle.Size = New-Object System.Drawing.Size(404, 24)
    $txtTitle.Text = $ReportTitle

    $grp.Controls.AddRange(@($lblTz, $cmbTz, $lblCpr, $numCpr, $chkAssumeUtc, $chkRecurse, $lblY, $lblYMin, $txtYMin, $lblYMax, $txtYMax, $lblTitle, $txtTitle))

    $btnCheck = New-Object System.Windows.Forms.Button
    $btnCheck.Text = 'CSV の内容だけ確認'
    $btnCheck.Location = New-Object System.Drawing.Point(16, 310)
    $btnCheck.Size = New-Object System.Drawing.Size(145, 30)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = 'Excel を作成'
    $btnOk.Location = New-Object System.Drawing.Point(344, 310)
    $btnOk.Size = New-Object System.Drawing.Size(110, 30)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'キャンセル'
    $btnCancel.Location = New-Object System.Drawing.Point(460, 310)
    $btnCancel.Size = New-Object System.Drawing.Size(84, 30)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel

    $form.Controls.AddRange(@($lblSrc, $txtPath, $btnFolder, $btnFiles, $lblHint, $grp, $btnCheck, $btnOk, $btnCancel))
    if ($CheckOnly) { $btnOk.Enabled = $false; $form.AcceptButton = $btnCheck }
    else { $form.AcceptButton = $btnOk }
    $form.CancelButton = $btnCancel

    $btnFolder.Add_Click({
        $base = $initial
        if ($txtPath.Text -and (Test-Path -LiteralPath $txtPath.Text -PathType Container)) { $base = $txtPath.Text }
        $picked = Select-ModernFolder -InitialDir $base -Owner $form
        if ($picked) {
            $script:DialogSelectedFiles = $null
            $txtPath.ReadOnly = $false
            $txtPath.Text = $picked
        }
    })
    $btnFiles.Add_Click({
        $base = $initial
        if ($txtPath.Text -and (Test-Path -LiteralPath $txtPath.Text -PathType Container)) { $base = $txtPath.Text }
        $picked = Select-CsvFiles -InitialDir $base -Owner $form
        if ($null -ne $picked -and $picked.Length -gt 0) {
            $script:DialogSelectedFiles = $picked
            $dir = Split-Path -Path $picked[0] -Parent
            $txtPath.Text = ('({0} 件の CSV ファイルを選択中) {1}' -f $picked.Length, $dir)
            $txtPath.ReadOnly = $true
        }
    })
    $validateAndClose = {
        param([bool]$IsCheck)
        $pathsOut = $script:DialogSelectedFiles
        if ($null -eq $pathsOut) {
            $pText = $txtPath.Text.Trim().Trim('"')
            if ([string]::IsNullOrWhiteSpace($pText) -or
                (-not (Test-Path -LiteralPath $pText -PathType Container) -and
                    (([IO.Path]::GetExtension($pText) -ine '.csv') -or -not (Test-Path -LiteralPath $pText -PathType Leaf)))) {
                [System.Windows.Forms.MessageBox]::Show($form, '有効なフォルダーまたは CSV ファイルを選択してください。', '入力の確認', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                return
            }
            $pathsOut = @($pText)
        }
        $yMinVal = $null
        if (-not [string]::IsNullOrWhiteSpace($txtYMin.Text)) {
            $v = 0.0
            if (-not [double]::TryParse($txtYMin.Text.Trim(), [System.Globalization.NumberStyles]::Float, $script:Inv, [ref]$v) -or [double]::IsNaN($v) -or [double]::IsInfinity($v)) {
                [System.Windows.Forms.MessageBox]::Show($form, 'Y 軸の最小値には数値を入力してください。', '入力の確認', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                return
            }
            $yMinVal = $v
        }
        $yMaxVal = $null
        if (-not [string]::IsNullOrWhiteSpace($txtYMax.Text)) {
            $v = 0.0
            if (-not [double]::TryParse($txtYMax.Text.Trim(), [System.Globalization.NumberStyles]::Float, $script:Inv, [ref]$v) -or [double]::IsNaN($v) -or [double]::IsInfinity($v)) {
                [System.Windows.Forms.MessageBox]::Show($form, 'Y 軸の最大値には数値を入力してください。', '入力の確認', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                return
            }
            $yMaxVal = $v
        }
        if ($null -ne $yMinVal -and $null -ne $yMaxVal -and $yMinVal -ge $yMaxVal) {
            [System.Windows.Forms.MessageBox]::Show($form, 'Y 軸の最大値は最小値より大きくしてください。', '入力の確認',
                [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            return
        }
        $script:DialogResultData = @{
            Paths        = $pathsOut
            TimeZone     = switch ($cmbTz.SelectedIndex) { 1 { 'UTC' } 2 { 'AsIs' } default { 'Local' } }
            AssumeUtc    = [bool]$chkAssumeUtc.Checked
            Recurse      = [bool]$chkRecurse.Checked
            ChartsPerRow = [int]$numCpr.Value
            YAxisMin     = $yMinVal
            YAxisMax     = $yMaxVal
            ReportTitle  = if ([string]::IsNullOrWhiteSpace($txtTitle.Text)) { 'CloudWatch メトリクス' } else { $txtTitle.Text.Trim() }
            CheckOnly    = $IsCheck
        }
        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
    }
    $btnOk.Add_Click({ & $validateAndClose $false })
    $btnCheck.Add_Click({ & $validateAndClose $true })

    $script:DialogSelectedFiles = $null
    $script:DialogResultData = $null
    try {
        if ($form.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $script:DialogResultData }
        return $null
    }
    finally {
        $script:DialogSelectedFiles = $null
        $script:DialogResultData = $null
        $form.Dispose()
    }
}

function Select-InputFolder {
    $desc = 'CloudWatch からダウンロードした CSV ファイルを保存したフォルダーを選択してください。'
    $initial = Join-Path $env:USERPROFILE 'Downloads'
    if (-not (Test-Path -LiteralPath $initial)) { $initial = [Environment]::GetFolderPath('MyDocuments') }
    if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -eq [System.Threading.ApartmentState]::STA) {
        Add-Type -AssemblyName System.Windows.Forms
        return (Select-ModernFolder -InitialDir $initial)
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
    $sources = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $baseFolder = $null
    foreach ($raw in $Paths) {
        if ([string]::IsNullOrWhiteSpace($raw)) { continue }
        $p = $raw.Trim().Trim('"')
        if (-not (Test-Path -LiteralPath $p)) { Write-Warn ('ファイルまたはフォルダーが見つかりません: {0}' -f $p); continue }
        $item = Get-Item -LiteralPath $p
        if ($item.PSIsContainer) {
            if ($null -eq $baseFolder) { $baseFolder = $item.FullName }
            [void]$sources.Add($item.FullName.TrimEnd('\'))
            $root = $item.FullName.TrimEnd('\')
            $found = @(Get-ChildItem -LiteralPath $item.FullName -Filter '*.csv' -File -Recurse:$Recurse |
                Where-Object { $_.Extension -ieq '.csv' } |
                Sort-Object { Get-NaturalSortKey $_.FullName.Substring($root.Length) })
            foreach ($f in $found) { if ($seen.Add($f.FullName)) { $files.Add($f) } }
        }
        elseif ($item.Extension -ieq '.csv') {
            if ($null -eq $baseFolder) { $baseFolder = $item.DirectoryName }
            [void]$sources.Add($item.DirectoryName.TrimEnd('\'))
            if ($seen.Add($item.FullName)) { $loose.Add($item) }
        }
        else {
            Write-Warn ('CSV ファイルではないためスキップします: {0}' -f $p)
        }
    }
    foreach ($f in @($loose | Sort-Object { Get-NaturalSortKey $_.Name }, { $_.FullName.ToLowerInvariant() })) { $files.Add($f) }
    return @{ Files = $files; BaseFolder = $baseFolder; FolderCount = $sources.Count }
}

# 表示用のファイル名。サブフォルダー内の CSV は、同名のファイルを見分けられるよう基準フォルダーからの相対パスにする
function Get-DisplayFileName {
    param([System.IO.FileInfo]$File, [string]$BaseFolder)
    if ($BaseFolder) {
        $root = $BaseFolder.TrimEnd('\', '/') + [System.IO.Path]::DirectorySeparatorChar
        if ($File.FullName.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) { return $File.FullName.Substring($root.Length) }
    }
    return $File.Name
}

# タイトルが同じグラフを見分けられるようにする。
# フォルダーが違う場合はフォルダー名を添え、同じフォルダー内の場合は並び順用の番号 (01_ など) を残す
function Resolve-DuplicateTitle {
    param($Datasets)
    foreach ($group in @($Datasets | Group-Object -Property Title | Where-Object { $_.Count -gt 1 })) {
        $members = @($group.Group)
        $places = @{}
        foreach ($ds in $members) {
            $place = Split-Path -Path $ds.DisplayName -Parent
            if (-not $place) { $place = $ds.File.Directory.Name }
            $places[$ds.File.DirectoryName] = $place
        }
        $distinct = (@($places.Values | Sort-Object -Unique).Count -eq $places.Count)
        foreach ($ds in $members) {
            $folder = $ds.File.DirectoryName
            $title = $ds.Title
            if (@($members | Where-Object { $_.File.DirectoryName -eq $folder }).Count -gt 1) {
                $title = [System.IO.Path]::GetFileNameWithoutExtension($ds.File.Name)
            }
            if ($places.Count -gt 1) { $title = '{0} ({1})' -f $title, $(if ($distinct) { $places[$folder] } else { $folder }) }
            $ds.Title = $title
        }
    }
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
    $stage = $null
    $source = $SavedPath
    try {
        # For a cross-directory fallback, copy privately into the destination
        # directory before publishing. Never copy directly to the final name.
        if (-not [string]::Equals([IO.Path]::GetDirectoryName($SavedPath), $folder, [StringComparison]::OrdinalIgnoreCase)) {
            $stage = Join-Path $folder ('~cw-publish-' + [guid]::NewGuid().ToString('N') + '.tmp')
            [IO.File]::Copy($SavedPath, $stage, $false)
            $source = $stage
        }
        $target = $OutputFile
        for ($i = 0; $i -lt 1000; $i++) {
            try { [IO.File]::Move($source, $target) }
            catch [IO.IOException] {
                if (-not [IO.File]::Exists($target) -and -not [IO.Directory]::Exists($target)) { throw }
                $target = Join-Path $folder ('{0} ({1}).xlsx' -f $base, ($i + 1))
                continue
            }
            if ($null -ne $stage) {
                try { [IO.File]::Delete($SavedPath) }
                catch { Write-Warn ('保存は完了しましたが、一時ファイルを削除できません: {0}' -f $SavedPath) }
            }
            if ($target -ne $OutputFile) { Write-Warn ('同じ名前のファイルがあるため、既存のファイルは残して連番を付けた名前で保存しました: {0}' -f $target) }
            return $target
        }
        throw '同名の出力ファイルが多すぎます。別の出力名を指定してください。'
    } finally {
        if ($null -ne $stage -and [IO.File]::Exists($stage)) {
            try { [IO.File]::Delete($stage) }
            catch { Write-Warn ('保存用の一時ファイルを削除できません: {0}' -f $stage) }
        }
    }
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
    # 同一セッション内での再実行 (テスト等) に備え、実行単位の状態を初期化
    $script:Warnings.Clear()
    $script:UsedSheetNames.Clear()
    $script:ChartDataSheets.Clear()
    $script:ChartDataSheet = $null
    $script:ChartDataNextCol = 1
    $script:YAxisSwapped = $false
    $script:OutputFile = $null
    $script:Stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    if ([string]::IsNullOrWhiteSpace($FontName)) { $FontName = 'Meiryo UI' }
    if ([string]::IsNullOrWhiteSpace($ReportTitle)) { $ReportTitle = 'CloudWatch メトリクス' }
    try {
        # ---------- 1. 入力ファイル ----------
        $paths = @($InputPath | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        if ($paths.Count -eq 0) {
            Write-Step '入力対象とオプションを選択してください (設定ダイアログを表示します)。'
            $dlgRes = Show-InputDialog
            if ($null -eq $dlgRes -or $null -eq $dlgRes.Paths -or $dlgRes.Paths.Count -eq 0) {
                Write-Host '入力が選択されなかったため終了します。' -ForegroundColor Yellow
                $script:ExitCode = 1
                return
            }
            $paths = @($dlgRes.Paths)
            if ($dlgRes.ContainsKey('TimeZone')) { $TimeZone = $dlgRes.TimeZone }
            if ($dlgRes.ContainsKey('AssumeUtc')) { $AssumeUtc = [bool]$dlgRes.AssumeUtc }
            if ($dlgRes.ContainsKey('Recurse')) { $Recurse = [bool]$dlgRes.Recurse }
            if ($dlgRes.ContainsKey('ChartsPerRow')) { $ChartsPerRow = [int]$dlgRes.ChartsPerRow }
            if ($dlgRes.ContainsKey('YAxisMin')) { $YAxisMin = $dlgRes.YAxisMin }
            if ($dlgRes.ContainsKey('YAxisMax')) { $YAxisMax = $dlgRes.YAxisMax }
            if ($dlgRes.ContainsKey('ReportTitle')) { $ReportTitle = $dlgRes.ReportTitle }
            if ($dlgRes.ContainsKey('CheckOnly')) { $CheckOnly = [bool]$CheckOnly -or [bool]$dlgRes.CheckOnly }
        }
        $resolved = Resolve-InputCsvFiles -Paths $paths
        $files = $resolved.Files
        if ($files.Count -eq 0) { throw (New-Object System.ApplicationException ('CSV ファイルが見つかりません: {0}' -f ($paths -join ', '))) }
        Write-Step ('CSV ファイル {0} 件を読み込みます。' -f $files.Count)

        # ---------- 2. CSV の解析 ----------
        $datasets = New-Object 'System.Collections.Generic.List[object]'
        $skipped = 0
        foreach ($f in $files) {
            $script:CurrentFileName = Get-DisplayFileName -File $f -BaseFolder $resolved.BaseFolder
            try {
                $ds = Read-CwCsv -File $f
                $datasets.Add($ds)
                $pts = 0
                foreach ($s in $ds.Series) { $pts += $s.Count }
                Write-Info ('OK  {0}  (系列 {1}、データ点 {2}、{3} ～ {4}、データ間隔 {5})' -f $ds.DisplayName, $ds.Series.Count, $pts,
                    (Format-DateText $ds.Start $ds.HasSeconds), (Format-DateText $ds.End $ds.HasSeconds), (Format-Duration $ds.Period))
            }
            catch {
                $skipped++
                Write-Warn ('{0}: 読み込めないためスキップしました。理由: {1}' -f $script:CurrentFileName, $_.Exception.Message)
            }
        }
        Resolve-DuplicateTitle -Datasets $datasets
        if ($datasets.Count -eq 0) { throw (New-Object System.ApplicationException 'グラフにできる CSV がありませんでした。') }

        if ($CheckOnly) {
            Write-Step ('CSV の確認が完了しました。読み込めた CSV {0} 件、スキップ {1} 件、警告 {2} 件です。Excel ブックは作成していません。' -f $datasets.Count, $skipped, $script:Warnings.Count)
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
            # 末尾が \ なら、まだ無いフォルダーの指定とみなして作成する
            if ($out.EndsWith('\') -and -not (Test-Path -LiteralPath $out)) { [void](New-Item -ItemType Directory -Path $out -Force) }
            if (Test-Path -LiteralPath $out -PathType Container) {
                $out = Join-Path $out ([System.IO.Path]::GetFileName((Get-DefaultOutputPath -Folder $resolved.BaseFolder)))
            }
            else {
                if ([System.IO.Path]::GetExtension($out) -ine '.xlsx') { $out += '.xlsx' }
                $dir = Split-Path -Path $out -Parent
                if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
            }
        }

        # ---------- 4. Excel ブックの準備 ----------
        Write-Step 'Excel を起動しています...'
        $excel = Start-ExcelApplication
        $script:ExcelApp = $excel
        if ($excel.Visible) { $excel.Visible = $false }
        $excel.DisplayAlerts = $false
        $excel.ScreenUpdating = $false
        try { $excel.EnableEvents = $false } catch { }
        # 「新しいブックのシート数」の設定によらず、シート 1 枚のブックを作る
        $wb = $excel.Workbooks.Add($xl.SingleSheetWorkbook)
        $script:ExcelBook = $wb
        # 日時は 1900 年起点の数値で書き込む。利用者のひな形が 1904 年起点だと、すべての日付がずれる
        if ($wb.Date1904) { $wb.Date1904 = $false }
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
        $spanText = '{0} ～ {1}' -f (Format-DateText $allStart $anySec), (Format-DateText $allEnd $anySec)
        if ($tzSet.Count -gt 1) {
            $tzText = 'CSV ごとに異なる (各グラフのシートを参照)'
            $spanText = '各グラフのシートを参照'
        }
        $dash.Cells(1, 1).Value2 = [string](ConvertTo-CellText $ReportTitle)
        Set-FontStyle -Font $dash.Cells(1, 1).Font -Size 16 -HexColor $script:ColorTitle -Bold $true
        Set-FontStyle -Font $dash.Cells(2, 1).Font -Size 9 -HexColor $script:ColorText
        $sourceText = '元データ: {0}' -f $resolved.BaseFolder
        if ($resolved.FolderCount -gt 1) { $sourceText += ' ほか {0} フォルダー' -f ($resolved.FolderCount - 1) }
        $dash.Cells(3, 1).Value2 = [string](ConvertTo-CellText $sourceText)
        Set-FontStyle -Font $dash.Cells(3, 1).Font -Size 9 -HexColor $script:ColorText
        [void]$dash.Hyperlinks.Add($dash.Cells(4, 1), '', ((Get-SheetRef $summaryName) + '!A1'), 'グラフと系列の一覧へ移動', '一覧へ »')
        [void]$summary.Hyperlinks.Add($summary.Cells(3, 1), '', ((Get-SheetRef $dashName) + '!A1'), 'ダッシュボードへ移動', '« ダッシュボード')
        $layout = New-DashboardLayout -Sheet $dash -TopRow 5 -ChartCount $datasets.Count -ChartsPerRow $ChartsPerRow -ChartWidth $ChartWidth -ChartHeight $ChartHeight

        # ---------- 5. CSV ごとにシートとグラフを作成 ----------
        $summaryRows = New-Object 'System.Collections.Generic.List[object]'
        $links = New-Object 'System.Collections.Generic.List[object]'
        $lastSheet = $summary
        $n = 0
        $made = 0
        foreach ($ds in $datasets) {
            $n++
            $script:CurrentFileName = $ds.DisplayName
            Write-Progress -Activity 'Excel ブックを作成中' -Status ('{0} / {1} : {2}' -f $n, $datasets.Count, $ds.Title) -PercentComplete ([int](100 * ($n - 1) / $datasets.Count))
            Write-Step ('グラフを作成中 ({0}/{1}): {2}' -f $n, $datasets.Count, $ds.Title)

            $sheetName = $null
            try {
                $source = Write-ChartSource -Workbook $wb -Dataset $ds
                $sheetName = Add-DataSheet -Workbook $wb -After $lastSheet -Dataset $ds -SheetName (Get-UniqueSheetName -Name $ds.Title -Used $script:UsedSheetNames) `
                    -Source $source -DashboardName $dashName -SummaryName $summaryName
                $pos = Get-DashboardPosition -Layout $layout -Index $made
                $null = Add-CwChart -Sheet $dash -Left $pos.Left -Top $pos.Top -Width $ChartWidth -Height $ChartHeight -Dataset $ds -Source $source -SuppressWarnings
            }
            catch {
                # 1 件の失敗で他のグラフまで失わないよう続ける。Excel 自体が応答しない場合は、続けても同じ失敗になるため中断する
                $failure = $_
                try { $null = $wb.Worksheets.Count } catch { throw $failure }
                if ($sheetName) { try { [void]$wb.Worksheets.Item($sheetName).Delete() } catch { } }
                $skipped++
                Write-Warn ('{0}: グラフを作成できないためスキップしました。理由: {1}' -f $ds.DisplayName, $failure.Exception.Message)
                continue
            }
            $made++
            $lastSheet = $wb.Worksheets.Item($sheetName)
            Add-DashboardJumpLink -Layout $layout -Position $pos -TargetSheetName $sheetName

            for ($j = 0; $j -lt $ds.Series.Count; $j++) {
                $s = $ds.Series[$j]
                $first = $null; $lastT = $null; $maxT = $null; $fmt = $null; $avgFmt = $null
                if ($s.Count -gt 0) {
                    $first = $s.FirstTime.ToOADate()
                    $lastT = $s.LastTime.ToOADate()
                    if ($null -ne $s.MaxTime) { $maxT = $s.MaxTime.ToOADate() }
                    $fmt = Get-ValueNumberFormat -Series $s
                    $avgFmt = Get-ValueNumberFormat -Series $s -ForAverage
                }
                $unitText = ''
                if ($s.Unit) { $unitText = ConvertTo-CellText ([string]$s.Unit) }
                # フィルター・並べ替え後もどの行からでも該当シートへ移動できるよう全行にリンクを付ける
                $links.Add([pscustomobject]@{ RowIndex = $summaryRows.Count; SheetName = $sheetName; Text = $ds.Title })
                $cells = @(
                    ($summaryRows.Count + 1), (ConvertTo-CellText $ds.Title), ('■ ' + $s.Label), $s.Count,
                    $s.Min, $s.Max, $maxT, $s.Avg, $s.Sum, $s.Last, $first, $lastT, (Format-Duration $s.Period),
                    $unitText, (ConvertTo-CellText $ds.DisplayName), $ds.Layout
                )
                $summaryRows.Add([pscustomobject]@{
                        Cells        = $cells
                        Format       = $fmt
                        AvgFormat    = $avgFmt
                        Color        = [int](ConvertTo-ExcelColor $script:CwPalette[$j % $script:CwPalette.Count])
                        WithSeconds  = [bool]($s.Count -gt 0 -and $s.HasSeconds)
                    })
            }
        }
        Write-Progress -Activity 'Excel ブックを作成中' -Completed
        if ($made -eq 0) { throw (New-Object System.ApplicationException 'グラフを 1 つも作成できませんでした。上の警告を確認してください。') }

        # ---------- 6. 一覧シート ----------
        Write-Step '一覧シートとダッシュボードを仕上げています...'
        Write-SummarySheet -Sheet $summary -Rows $summaryRows -Links $links
        Set-FrozenPane -Workbook $wb -Sheet $summary -Row 5 -Column 1

        # ---------- 7. ダッシュボードの仕上げ (背景・枠線・印刷設定) ----------
        $headText = '時間範囲: {0}　／　タイムゾーン: {1}　／　グラフ数: {2}　／　作成日時: {3}' -f `
            $spanText, $tzText, $made, (Get-Date).ToString('yyyy/MM/dd HH:mm')
        $dash.Cells(2, 1).Value2 = [string](ConvertTo-CellText $headText)
        Complete-Dashboard -Excel $excel -Sheet $dash -Layout $layout -ChartCount $made
        # グラフ用データは非表示にする
        foreach ($cds in $script:ChartDataSheets) { $cds.Visible = $xl.SheetHidden }

        $dash.Activate()
        try {
            $win = $wb.Windows.Item(1)
            $win.DisplayGridlines = $false
            $win.ScrollRow = 1
            $win.ScrollColumn = 1
        }
        catch { }
        [void]$dash.Range('A1').Select()

        # ---------- 8. 保存 ----------
        Write-Step '保存しています...'
        $tempName = '~cw' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.xlsx'
        $outDir = [IO.Path]::GetDirectoryName($out)
        $savedPath = Join-Path $outDir $tempName
        try {
            $wb.SaveAs($savedPath, $xl.OpenXmlWorkbook)
        }
        catch {
            if ([IO.File]::Exists($savedPath)) { try { [IO.File]::Delete($savedPath) } catch { } }
            # 長いパスや OneDrive 同期による SaveAs 失敗時は、まずローカルの一時フォルダーへ保存してから移動を試みる
            $localTemp = Join-Path ([IO.Path]::GetTempPath()) $tempName
            $savedPath = $localTemp
            $wb.SaveAs($savedPath, $xl.OpenXmlWorkbook)
        }
        try {
            $wb.Close($false)
            $script:ExcelBook = $null
            try {
                $out = Publish-ExcelFile -SavedPath $savedPath -OutputFile $out
            }
            catch {
                $documents = [Environment]::GetFolderPath('MyDocuments')
                if (-not [string]::IsNullOrWhiteSpace($OutputPath) -or -not $documents -or $documents -eq $outDir) { throw }
                $fallback = Join-Path $documents ([IO.Path]::GetFileName($out))
                Write-Warn ('{0} に保存できなかったため、{1} に保存します。({2})' -f $out, $fallback, $_.Exception.Message)
                $out = Publish-ExcelFile -SavedPath $savedPath -OutputFile $fallback
            }
        }
        catch {
            throw [System.ApplicationException]::new(('ブックは作成しましたが、指定の名前で保存できませんでした。作成したブックは次の場所に残しています: {0} ({1})' -f $savedPath, $_.Exception.Message), $_.Exception)
        }
        $script:OutputFile = $out

        Write-Host ''
        Write-Host ('完了しました: {0}' -f $out) -ForegroundColor Green
        Write-Info ('グラフ {0} 個を作成しました (スキップした CSV {1} 件)。処理時間 {2:N1} 秒' -f $made, $skipped, $script:Stopwatch.Elapsed.TotalSeconds)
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
