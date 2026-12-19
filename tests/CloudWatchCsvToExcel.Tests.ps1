#Requires -Version 5.1
# Windows PowerShell 標準機能だけで実行。-WithExcel は実際の Excel で保存したブックも検査する。
[CmdletBinding()]
param([switch]$WithExcel)

$root = Split-Path -Parent $PSScriptRoot
$converter = Join-Path $root 'CloudWatchCsvToExcel.ps1'
. $converter -TimeZone UTC
$script:Checks = 0

function Assert-Equal {
    param($Actual, $Expected, [string]$Description)
    if ($Actual -cne $Expected) {
        throw ('{0} (期待値 {1}, 実測値 {2})' -f $Description, $Expected, $Actual)
    }
    $script:Checks++
}

function Read-TestCsv {
    param([string]$Text, [Text.Encoding]$Encoding = [Text.UTF8Encoding]::new($false))
    [IO.File]::WriteAllText($testFile, $Text, $Encoding)
    $script:Warnings.Clear()
    $script:CurrentFileName = [IO.Path]::GetFileName($testFile)
    return Read-CwCsv -File (Get-Item -LiteralPath $testFile)
}

$work = Join-Path $PSScriptRoot ('run-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $work)
$testFile = Join-Path $work '01_検証用.csv'
$samples = Join-Path $root 'sample'
try {
    $inputFiles = Resolve-InputCsvFiles -Paths @($samples, $samples)
    Assert-Equal $inputFiles.Files.Count 4 '重複した入力パス'
    $datasets = foreach ($file in $inputFiles.Files) { Read-CwCsv -File $file }
    Assert-Equal ($datasets.Series.Count) 7 'サンプルの系列数'
    Assert-Equal ($datasets[0].Series[0].Values[0]) 13.916 'ピリオド小数'
    Assert-Equal $datasets[0].Series[0].Count 288 'CPU 点数'
    Assert-Equal $datasets[1].Series[0].Sum 6070636586 'ネットワーク合計'
    $errors = $datasets[2].Series[1]
    Assert-Equal $errors.Count 8 '欠損を除いた点数'
    Assert-Equal $errors.Avg 28.375 'エラー平均'
    Assert-Equal $errors.Period 300 'エラー推定間隔'
    Assert-Equal $datasets[3].Period 60 'RDS 推定間隔'
    Assert-Equal $script:Warnings.Count 0 'サンプルの警告数'

    # グラフの書き込み先だけを置き換え、Excel へ渡す二次元配列を検査する。
    $sheet = [pscustomobject]@{ Name = 'グラフ用データ'; Ranges = [Collections.Generic.List[object]]::new() }
    $sheet | Add-Member ScriptMethod Cells { param($Row, $Column) return "$Row,$Column" }
    $sheet | Add-Member ScriptMethod Range {
        param($Start, $End)
        $range = [pscustomobject]@{ Value2 = $null; NumberFormat = '' }
        $this.Ranges.Add($range)
        return $range
    }
    $script:ChartDataSheet = $sheet
    $info = Write-ChartSeriesData -Workbook $null -Series $errors -DatasetPeriod 300
    Assert-Equal $sheet.Ranges[0].Value2.GetLength(0) 12 '見出し、8 点、3 か所の線の切れ目'
    Assert-Equal ($null -eq $sheet.Ranges[0].Value2[5, 1]) $true '欠損位置は空欄'
    Assert-Equal $sheet.Ranges[2].Value2[1, 1] 16 '最初の孤立点'
    Assert-Equal $sheet.Ranges[2].Value2[2, 1] 29 '末尾の孤立点'
    Assert-Equal $info.MarkYAddr "'グラフ用データ'!`$D`$2:`$D`$3" 'マーカー系列の参照先'
    $script:ChartDataSheet = $null

    $ds = Read-TestCsv @'
Id,m1,m2
StatusCode,Complete,Complete
Label,"a,b",b
2026-01-01T09:01:00+09:00,0,4
2026-01-01T00:00:00Z,1,5
2026-01-01T00:00:00Z,2,6
'@
    Assert-Equal $ds.Title '検証用' '番号を除いたグラフ名'
    Assert-Equal $ds.Meta.Count 2 'メタ情報'
    Assert-Equal $ds.Series[0].Label 'a,b' '引用符付きラベル'
    Assert-Equal ($ds.Series[0].Values -join ',') '2,0' '時刻ソート、重複の後勝ち、ゼロの保持'
    Assert-Equal $ds.End ([datetime]'2026-01-01T00:01:00') 'タイムゾーンの変換'
    Assert-Equal $script:Warnings.Count 1 '重複時刻を警告'

    $ds = Read-TestCsv "Timestamp,Label,Value`n2026-01-01,app,1`n2026-01-01,App,2`n2026-01-01,01,3"
    Assert-Equal $ds.Series.Count 3 '大文字と小文字の区別'
    $ds = Read-TestCsv "Timestamp,Label,Value`n2026-01-01,01,1`n2026-01-01,02,2"
    Assert-Equal $ds.Series[0].Label '01' '数値のラベル'
    Assert-Equal $ds.Series[1].Sum 2 '同一時刻の異なる系列'

    $lines = for ($i = 0; $i -lt 500; $i++) { '{0:yyyy-MM-dd HH:mm},app{1},a,1' -f ([datetime]'2026-01-01').AddMinutes($i), ($i % 2) }
    $ds = Read-TestCsv ("Timestamp,Label,Zone,Value`n" + ($lines -join "`n") + "`n2026-01-01 00:00,app0,b,2")
    Assert-Equal $ds.Series.Count 3 '501 行目で変化したディメンション'
    Assert-Equal $ds.Series[0].Sum 250 '先頭行を上書きしない'

    $ds = Read-TestCsv "Timestamp,Label,Value,Unit`n2026-01-01,X,1,Count`n2026-01-01,X,2,Bytes"
    Assert-Equal $ds.Series.Count 2 '異なる単位を集計しない'
    Assert-Equal $ds.Series[1].Unit 'Bytes' '系列別の単位'
    Assert-Equal ($null -eq $ds.Unit) $true '混在する単位は共通軸から除外'
    Assert-Equal $script:Warnings.Count 1 '単位混在を警告'

    $ds = Read-TestCsv "Timestamp,A,B`n2026-01-01,-,1`n2026-01-02,N/A,2`n2026-01-03,4,3"
    Assert-Equal $ds.Series[0].Count 1 '欠損記号の多い列'
    Assert-Equal $ds.Series[1].Sum 6 '欠損記号を系列名にしない'
    $ds = Read-TestCsv "Timestamp,Value`n2026-01-01T00:02Z,3`n2026-01-01T00:01Z,`n2026-01-01T00:00Z,1"
    Assert-Equal $ds.Series[0].Period 60 '明示された空欄をまたいで線を引かない'
    Assert-Equal $script:Warnings.Count 0 '通常の欠損は警告しない'
    $ds = Read-TestCsv "Timestamp,Value`n2026-01-01,1`n2026-01-02,abc`n2026-01-03,2"
    Assert-Equal $ds.Series[0].Sum 3 '数値以外の値を除外'
    Assert-Equal $script:Warnings.Count 1 '数値以外の値を警告'
    $ds = Read-TestCsv "Label`tUnit`t2026-01-01`n値`tBytes`t3" ([Text.Encoding]::Unicode)
    Assert-Equal $ds.Unit 'Bytes' '横方向 1 点、UTF-16、タブ'
    Assert-Equal $ds.Series[0].Last 3 '横方向 1 点の値'
    $ds = Read-TestCsv "Label,Unit,2026-01-02,2026-01-01`n読込,Bytes,3,2`n書込,Bytes,4,1" ([Text.Encoding]::GetEncoding(932))
    Assert-Equal $ds.Series[0].Label '読込' 'Shift_JIS'
    Assert-Equal $ds.Series[1].Last 4 '横方向の降順時刻'
    $ds = Read-TestCsv "Timestamp;Value`nTue Dec 01 2026 09:00:00 GMT+0900;2,1`nTue Dec 01 2026 09:05:00 GMT+0900;2,5"
    Assert-Equal $ds.Series[0].Last 2.5 '英語の月名、セミコロン、カンマ小数'
    $ds = Read-TestCsv ("Timestamp;Value`n" + ("2026-01-01;1`n" * 301) + "2026-01-02;13,916")
    Assert-Equal $ds.Series[0].Last 13.916 '300 行より後の小数'
    $ds = Read-TestCsv "Timestamp,Value`n1767225600,1"
    Assert-Equal $ds.Start ([datetime]'2026-01-01') 'エポック秒が 1 件'
    $ds = Read-TestCsv "Timestamp,Value`n1767225600123,1"
    Assert-Equal $ds.Start.Millisecond 123 'エポックミリ秒が 1 件'
    $ds = Read-TestCsv "Value,Timestamp`n1767225602,1767225600`n1767225610,1767225660"
    Assert-Equal $ds.Period 60 '10 桁の値より時刻列の見出しを優先'
    Assert-Equal $ds.Series[0].Last 1767225610 '10 桁の値を保持'
    $ds = Read-TestCsv "Label,Unit,1767225600,1767225660`nA,Bytes,1,2"
    Assert-Equal $ds.Series[0].Sum 3 '横方向のエポック秒'
    $ds = Read-TestCsv "Timestamp,Value`n2026-01-01T00:00:00+0985,5`n2026-01-01,1`n2026-01-02,2`n2026-01-03,3`n10:00,4"
    Assert-Equal $ds.Series[0].Label 'Value' '先頭の日時が不正でも見出しを保持'
    Assert-Equal $ds.Series[0].Count 3 '不正なオフセットと時刻だけの行を除外'
    Assert-Equal $script:Warnings.Count 1 '不正時刻を警告'
    $ds = Read-TestCsv "Timestamp,Value`n2026-01-01,1`n2026-01-02T00:00:00Z,2"
    Assert-Equal $script:Warnings.Count 1 '時刻のタイムゾーン混在を警告'

    # IP アドレスやバージョン番号で de-DE と誤判定して小数が桁違いにならないこと
    $ds = Read-TestCsv "Timestamp,HostIP,Version,Value`n2026-01-01 00:00,10.0.1.5,1.2.3,13.916`n2026-01-01 00:05,10.0.1.5,1.2.3,13.5"
    Assert-Equal $ds.Series[0].Values[0] 13.916 'IPv4/バージョン混在でもピリオド小数を保持'
    Assert-Equal $ds.Series[0].Values[1] 13.5 'IPv4/バージョン混在でも 13.5 を 135 と誤読しない'

    # カンマ区切り CSV 内で Excel が保存した千区切り整数 ("1,234") を小数 1.234 と誤読しないこと
    $ds = Read-TestCsv "`"Timestamp`",`"Count`"`n`"2026-01-01 00:00`",`"1,234`"`n`"2026-01-01 00:05`",`"5,678`""
    Assert-Equal $ds.Series[0].Values[0] 1234 'カンマ区切り CSV の千区切り整数 1,234'
    Assert-Equal $ds.Series[0].Values[1] 5678 'カンマ区切り CSV の千区切り整数 5,678'

    # ナノ秒 ISO 時刻、AM/PM、日本語 午前/午後、一貫した dd/MM/yyyy、不正な 24:00:00.500
    $ds = Read-TestCsv "Timestamp,Value`n2026-12-01T09:00:00.123456789Z,10`n2026-12-01T24:00:00.500Z,99"
    Assert-Equal $ds.Series[0].Count 1 'ナノ秒は受理し 24:00:00.500 は除外'
    Assert-Equal ($ds.Start.Ticks % 10000000) 1234567 'ナノ秒を 7 桁ティックに丸めて保持'
    $ds = Read-TestCsv "Timestamp,Value`n2026/12/1 1:30:00 PM,1`n2026年12月1日 午後2時15分,2"
    Assert-Equal $ds.Series[0].Times[0] ([datetime]'2026-12-01T13:30:00') 'yyyy/MM/dd PM 表記'
    Assert-Equal $ds.Series[0].Times[1] ([datetime]'2026-12-01T14:15:00') '日本語 午後 表記'
    $ds = Read-TestCsv "Timestamp,Value`n01/12/2026 09:00,1`n13/12/2026 09:00,2"
    Assert-Equal $ds.Series[0].Times[0] ([datetime]'2026-12-01T09:00:00') 'dd/MM/yyyy 列で 1～12 日も日/月/年で一貫解釈'
    Assert-Equal $ds.Series[0].Times[1] ([datetime]'2026-12-13T09:00:00') 'dd/MM/yyyy 列の 13 日'

    $ds = Read-TestCsv "Epoch,annotation,value`n1797330000,2024-01-01T00:00:00Z,4`n1797330060,2024-01-01T00:00:00Z,6"
    Assert-Equal $ds.Series[0].Count 2 '日付形の補助列より明示的な Epoch 時刻列が優先'
    Assert-Equal $ds.Series[0].Sum 10 'Epoch を計測値として読まない'
    Assert-Equal $ds.Period 60 '明示的な Epoch 時刻の間隔'

    # America/New_York では両時刻が同じ 01:30 へ変換される。夏時間が
    # 無い環境ではこの例は再現しないため、UTC に切り替える回帰は該当環境でのみ実行。
    $dstLocal = [TimeZoneInfo]::ConvertTimeFromUtc(([datetime]'2024-11-03T05:30:00Z').ToUniversalTime(), [TimeZoneInfo]::Local)
    if ([TimeZoneInfo]::Local.IsAmbiguousTime($dstLocal)) {
        $savedZone = $TimeZone
        try {
            $TimeZone = 'Local'
            $ds = Read-TestCsv "Timestamp,Value`n2024-11-03T05:30:00Z,10`n2024-11-03T06:30:00Z,20"
            Assert-Equal $ds.Series[0].Count 2 '夏時間をまたぐ別時刻の値を失わない'
            Assert-Equal $ds.Series[0].Sum 30 '夏時間をまたぐ合計値'
            Assert-Equal $ds.Period 3600 '夏時間をまたぐ UTC 上の測定間隔'
            Assert-Equal $ds.TzLabel 'UTC' '夏時間で UTC に切り替えた事実を明示'
            Assert-Equal ($script:Warnings[0] -match '夏時間') $true '夏時間の時刻変換を警告'
        }
        finally { $TimeZone = $savedZone }
    }

    # 時刻見出しのタイムゾーン表記 (UTC / JST) を自動解釈すること
    $ds = Read-TestCsv "Timestamp (JST),CPU`n2026/12/01 09:00:00,10`n2026/12/01 09:05:00,25"
    Assert-Equal $ds.Start ([datetime]'2026-12-01T00:00:00') '見出し (JST) から UTC へ変換'
    Assert-Equal $ds.TzLabel 'UTC' '見出しタイムゾーンを認識したラベル'
    Assert-Equal $ds.Series[0].MaxTime ([datetime]'2026-12-01T00:05:00') '最大発生日時 (MaxTime) を記録'

    # CloudWatch の複数メタ情報行 (Id / Label / Unit / Timestamp) から系列名と単位を取得
    $ds = Read-TestCsv "Id,m1,m2`nLabel,web-1 CPU,web-2 CPU`nUnit,Percent,Percent`n2026-01-01T00:00:00Z,12.3,45.6"
    Assert-Equal $ds.Series[0].Label 'web-1 CPU' 'Unit 行が直前にあっても Label 行を系列名に使用'
    Assert-Equal $ds.Series[1].Label 'web-2 CPU' '2 系列目も Label 行を使用'
    Assert-Equal $ds.Unit 'Percent' 'Unit メタ情報行から単位を抽出'
    $ds = Read-TestCsv "Id,m1,m2`nLabel,CPU,Net`nTimestamp,,`n2026-01-01T00:00:00Z,12.3,456"
    Assert-Equal $ds.Series[0].Label 'CPU' 'Timestamp,, の上にある Label 行を系列名に使用'

    # 1 行のみの縦持ち CSV (複数時刻列あり) を横方向と誤判定しないこと
    $ds = Read-TestCsv "Timestamp,EndTime,Value`n2026-01-01T00:00:00Z,2026-01-01T00:05:00Z,42"
    Assert-Equal $ds.Series[0].Last 42 '1 行のみの縦方向複数時刻列 CSV'

    # 縦持ちで数値ラベル + CloudWatch 統計名 (Average) を正しく系列ラベルとみなすこと
    $ds = Read-TestCsv "Timestamp,Label,Average`n2026-01-01,200,10`n2026-01-01,500,2"
    Assert-Equal $ds.Series.Count 2 '数値ラベル + Average 列を縦持ち系列として分離'
    Assert-Equal $ds.Series[0].Label '200' 'HTTP ステータス等の数値ラベルを保持'

    # 多系列でエラー数のように 2 点しか無い極端にまばらな系列が、空欄をまたいで直線接続されないこと
    $sparseLines = for ($i = 0; $i -lt 20; $i++) {
        $ts = ([datetime]'2026-01-01T00:00:00Z').AddMinutes($i * 5).ToString('yyyy-MM-ddTHH:mm:ssZ')
        $err = if ($i -eq 2) { '5' } elseif ($i -eq 16) { '9' } else { '' }
        "$ts,100,$err"
    }
    $ds = Read-TestCsv ("Timestamp,Invocations,Errors`n" + ($sparseLines -join "`n"))
    Assert-Equal $ds.Series[1].Period 300 '2 点だけのまばらな系列は表全体の 5 分間隔を採用'

    # 規則的な遅い間隔 (15 分) と速い間隔 (5 分) の混在は、遅い系列の間隔を維持すること
    $mixedPeriodLines = for ($i = 0; $i -lt 12; $i++) {
        $ts = ([datetime]'2026-01-01T00:00:00Z').AddMinutes($i * 5).ToString('yyyy-MM-ddTHH:mm:ssZ')
        $slow = if ($i % 3 -eq 0) { [string]($i + 1) } else { '' }
        "$ts,100,$slow"
    }
    $ds = Read-TestCsv ("Timestamp,Fast5m,Slow15m`n" + ($mixedPeriodLines -join "`n"))
    Assert-Equal $ds.Series[1].Period 900 '繰り返しのある 15 分間隔系列は 900 秒を維持'

    # メタ情報行が 12 行を超えるセミコロン CSV でも区切り文字を正しく判定すること
    $manyMeta = (1..15 | ForEach-Object { "Meta$_" }) -join "`n"
    $ds = Read-TestCsv ($manyMeta + "`nTimestamp;Value`n2026-01-01;1,5`n2026-01-02;2,5")
    Assert-Equal $ds.Series[0].Last 2.5 '15 行メタ情報付きセミコロン CSV'

    # シート名の 31 文字切り詰めによる末尾アポストロフィと制御文字の除去
    $usedNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $sn1 = Get-UniqueSheetName -Name (('a' * 30) + "'bbb") -Used $usedNames
    Assert-Equal ($sn1.Length -le 31 -and -not $sn1.EndsWith("'")) $true '31 文字切り詰め後の末尾アポストロフィ除去'
    $sn2 = Get-UniqueSheetName -Name "abc`tdef`n" -Used $usedNames
    Assert-Equal ($sn2 -notmatch '[\x00-\x1F]') $true 'シート名から制御文字を除去'

    $YAxisMin = 1.23456789
    $YAxisMax = 10000
    $axis = Get-ValueAxisSpec -Min 1 -Max 10 -Ticks 5
    Assert-Equal $axis.Min $YAxisMin '固定した軸の端を丸めない'
    $YAxisMin = [double]::NaN; $YAxisMax = [double]::PositiveInfinity
    $axis = Get-ValueAxisSpec -Min 1 -Max 10 -Ticks 5
    Assert-Equal ($axis.Min -le 1 -and $axis.Max -ge 10) $true 'NaN/Infinity の軸固定指定を安全に無視'
    $YAxisMin = $null; $YAxisMax = $null
    $YAxisMin = 0; $YAxisMax = 100
    $axis = Get-ValueAxisSpec -Min 200 -Max 300 -Ticks 5
    Assert-Equal $axis.DataOutside $true '固定軸の範囲外にあるデータを検出'
    $axis = Get-ValueAxisSpec -Min 50 -Max 80 -Ticks 5
    Assert-Equal $axis.DataOutside $false '固定軸の範囲内のデータは検出しない'
    $YAxisMin = $null; $YAxisMax = $null
    $axis = Get-ValueAxisSpec -Min 1e-20 -Max 5e-20 -Ticks 4
    Assert-Equal ($axis.Step -lt 1e-19 -and $axis.Step -gt 0) $true '微小な目盛'
    Assert-Equal (Get-AxisNumberFormat 0 50 10) '#,##0' '整数目盛で末尾の小数点を表示しない'
    Assert-Equal (Get-AxisNumberFormat 0 1 0.25) '0.00' '0.25 刻みの小数書式'
    Assert-Equal (Get-AxisNumberFormat 0 10 2.5) '0.0' '2.5 刻みの小数書式'
    Assert-Equal (Get-AxisNumberFormat 1.25 10 2) '0.0#' '非整数端の小数書式'
    Assert-Equal (Get-AxisNumberFormat 1000000 1000005 1) '0.0#####,,"M";-0.0#####,,"M";0' '接近した目盛を区別する小数桁'
    Assert-Equal (ConvertTo-CellText '=1+1') "'=1+1" 'セルへの数式混入を防ぐ'

    # 高速 C# コア (CwFastCore) と PowerShell 実装の一致を検証
    if (Initialize-CwFastCore) {
        $repCs = $false
        $pCs = [CwFastCore]::GetPeriodSeconds($errors.Times, [ref]$repCs)
        Assert-Equal $pCs 300 'CwFastCore の期間推定'
        Assert-Equal $repCs $true 'CwFastCore の繰り返し判定'
        $mArr = $null; $mkArr = $null; $allIso = $false; $rN = 0
        $okArr = [CwFastCore]::BuildChartArrays($errors.Times, $errors.Values, 300.0, "'err", "'err (孤立点)", [ref]$mArr, [ref]$mkArr, [ref]$allIso, [ref]$rN)
        Assert-Equal $okArr $true 'CwFastCore のグラフ配列生成'
        Assert-Equal $mArr.GetLength(0) 12 'CwFastCore の欠損挿入行数'
        Assert-Equal $mkArr[1, 1] 16 'CwFastCore の先頭孤立点'
        Assert-Equal $mkArr[2, 1] 29 'CwFastCore の末尾孤立点'
    }

    $dest = Join-Path $work '出力.xlsx'
    $saved = Join-Path $work '一時.xlsx'
    [IO.File]::WriteAllText($dest, 'original')
    [IO.File]::WriteAllText($saved, 'new')
    $published = Publish-ExcelFile -SavedPath $saved -OutputFile $dest
    Assert-Equal ([IO.File]::ReadAllText($dest)) 'original' '既存ファイルを保護'
    Assert-Equal ([IO.File]::ReadAllText($published)) 'new' '連番のファイルを保存'

    $CheckOnly = $true
    $InputPath = @($samples)
    $OutputPath = Join-Path $work 'check.xlsx'
    $script:Warnings.Clear()
    Invoke-Main 6>$null
    Assert-Equal $script:ExitCode 0 '確認のみで成功'
    Assert-Equal (Test-Path -LiteralPath $OutputPath) $false '確認のみでファイルを作らない'
    [IO.File]::WriteAllText($testFile, 'invalid')
    $InputPath = @($samples, $testFile)
    Invoke-Main 6>$null
    Assert-Equal $script:ExitCode 2 '一部読み込み失敗'
    $InputPath = @($testFile)
    Invoke-Main 6>$null
    Assert-Equal $script:ExitCode 1 '全件読み込み失敗'
    $InputPath = @($samples)
    Invoke-Main 6>$null
    Assert-Equal $script:ExitCode 0 '連続実行時に前回の警告を持ち越さない'

    $ds = Read-TestCsv @'
Id,m1,m2
StatusCode,Complete,PartialData
Label,Complete metric,Partial metric
Period,300,60
Timestamp,,
2026-01-01T00:00:00Z,10,3
2026-01-01T00:10:00Z,20,5
'@
    Assert-Equal $ds.Series[0].Period 300 'エクスポートのPeriodを欠測の推定で上書きしない'
    Assert-Equal $ds.Series[1].Period 60 '系列ごとの明示Period'
    Assert-Equal $ds.Series[1].Sum 8 '部分取得は観測値だけを保持'
    Assert-Equal ($script:Warnings[0] -match 'StatusCode') $true '部分取得を確認モードでも警告'

    # Stub only Excel's narrow COM-facing surface, then force small matrix blocks.
    $wSheet = [pscustomobject]@{ Ranges = [Collections.Generic.List[object]]::new() }
    $wSheet | Add-Member ScriptMethod Cells { param($Row,$Col) "$Row,$Col" }
    $wSheet | Add-Member ScriptMethod Range { param($From,$To)
        $o = [pscustomobject]@{ From=$From; To=$To; Value2=$null }
        $this.Ranges.Add($o); return $o
    }
    $t = [datetime]'2026-01-01T00:00:00'
    $ticks = [datetime[]]@($t,$t.AddMinutes(1),$t.AddMinutes(2),$t.AddMinutes(3))
    $s = @(
        [pscustomobject]@{Label='A';Times=[datetime[]]@($ticks[0],$ticks[3]);Values=[double[]]@(1,4)}
        [pscustomobject]@{Label='B';Times=[datetime[]]@($ticks[2]);Values=[double[]]@(3)}
    )
    Write-DataSheetValues -Sheet $wSheet -Top 4 -Times $ticks -Series $s -CellBudget 9
    Assert-Equal $wSheet.Ranges.Count 2 '詳細表をブロック分割'
    Assert-Equal $wSheet.Ranges[0].From '4,1' '最初だけ見出し'
    Assert-Equal $wSheet.Ranges[1].From '7,1' '次ブロックはデータ行から'
    Assert-Equal $wSheet.Ranges[0].Value2[1,1] 1 '先頭の測定値'
    Assert-Equal ($null -eq $wSheet.Ranges[1].Value2[0,1]) $true '境界後の欠損は空欄'
    Assert-Equal $wSheet.Ranges[1].Value2[0,2] 3 '疎な系列を時刻に対応付ける'
    Assert-Equal $wSheet.Ranges[1].Value2[1,1] 4 '末尾の測定値'
    if (Initialize-CwFastCore) {
        $heads = [string[]]@('A','B')
        $tt = [datetime[][]]::new(2); $vv = [double[][]]::new(2); $cursor = [int[]]::new(2)
        for ($ii = 0; $ii -lt 2; $ii++) { $tt[$ii] = $s[$ii].Times; $vv[$ii] = $s[$ii].Values }
        $fastA = [CwFastCore]::BuildDataSheetBlock($ticks,$heads,$tt,$vv,$cursor,0,2)
        $fastB = [CwFastCore]::BuildDataSheetBlock($ticks,$heads,$tt,$vv,$cursor,2,2)
        Assert-Equal $fastA[1,1] 1 'C#ブロック先頭'
        Assert-Equal ($null -eq $fastB[0,1]) $true 'C#ブロック空欄'
        Assert-Equal $fastB[0,2] 3 'C#ブロック疎な系列'
        Assert-Equal $fastB[1,1] 4 'C#ブロック末尾'
    }

    $subOut = Join-Path $work 'publish-target'
    [void][IO.Directory]::CreateDirectory($subOut)
    try {
        $from = Join-Path $work 'local-stage.xlsx'
        $want = Join-Path $subOut 'report.xlsx'
        [IO.File]::WriteAllText($from,'new bytes')
        [IO.File]::WriteAllText($want,'keep')
        $pasted = Publish-ExcelFile $from $want
        Assert-Equal ([IO.File]::ReadAllText($want)) 'keep' '別フォルダーでも既存保存を保護'
        Assert-Equal ([IO.File]::ReadAllText($pasted)) 'new bytes' '移動先でステージして保存'
        Assert-Equal (Test-Path -LiteralPath $from) $false '公開後に元の一時ファイルを削除'
        Assert-Equal @(Get-ChildItem -LiteralPath $subOut -Filter '~cw-publish-*').Count 0 '移動先の一時ファイルを残さない'
    } finally { Remove-Item -LiteralPath $subOut -Recurse -Force }

    $dialogChecks = & {
        . $converter -CheckOnly
        $script:testDialogSource = $samples
        function Show-InputDialog { return @{ Paths = @($script:testDialogSource); CheckOnly = $false } }
        function Start-ExcelApplication { throw 'CheckOnly started Excel unexpectedly' }
        Invoke-Main 6>$null
        return $script:ExitCode
    }
    Assert-Equal $dialogChecks 0 '明示 -CheckOnly をダイアログが解除しない'

    # ---- 2026-12 見直しで追加した回帰テスト ----

    # 先頭の並び順用番号だけを除き、日付で始まるファイル名は日付を残す
    Assert-Equal (Get-CwTitleFromFileName '01_CPU.csv') 'CPU' '並び順用番号を除く'
    Assert-Equal (Get-CwTitleFromFileName '001 - 接続数.csv') '接続数' '番号と区切りを除く'
    Assert-Equal (Get-CwTitleFromFileName '2026-12-01 CPU.csv') '2026-12-01 CPU' '日付で始まる名前を欠けさせない'
    Assert-Equal (Get-CwTitleFromFileName '2026-12_月次.csv') '2026-12_月次' '年月で始まる名前を欠けさせない'
    Assert-Equal (Get-CwTitleFromFileName '12-01-2026 CPU.csv') '12-01-2026 CPU' '月日年で始まる名前を欠けさせない'
    Assert-Equal (Get-CwTitleFromFileName '5xx エラー.csv') '5xx エラー' '数字で始まる名前はそのまま'

    # 間隔の表記
    Assert-Equal (Format-Duration 300) '5 分' '5 分'
    Assert-Equal (Format-Duration 90) '1 分 30 秒' '90 秒を分と秒で表記'
    Assert-Equal (Format-Duration 5400) '1 時間 30 分' '90 分を時間と分で表記'
    Assert-Equal (Format-Duration 86400) '1 日' '1 日'
    Assert-Equal (Format-Duration 0.5) '0.5 秒' '小数の秒はカルチャによらずピリオド'
    Assert-Equal (Format-Duration 0) '不明' '間隔なし'

    # タイムゾーンの表示は実行した時点ではなく、データの時刻での UTC オフセットを使う
    $savedZone = $TimeZone
    try {
        $TimeZone = 'Local'
        $ds = Read-TestCsv "Timestamp,Value`n2026-07-01T00:00:00Z,1`n2026-07-01T00:05:00Z,2"
        $localStart = [TimeZoneInfo]::ConvertTimeFromUtc(([datetime]'2026-07-01T00:00:00'), [TimeZoneInfo]::Local)
        $off = [TimeZoneInfo]::Local.GetUtcOffset($localStart)
        $sign = if ($off.Ticks -lt 0) { '-' } else { '+' }
        $abs = $off.Duration()
        $expectLabel = 'UTC{0}{1:00}:{2:00} (PC のローカル時刻)' -f $sign, [int][Math]::Floor($abs.TotalHours), $abs.Minutes
        Assert-Equal $ds.TzLabel $expectLabel 'データ時刻の UTC オフセットを表示'
    }
    finally { $TimeZone = $savedZone }

    # 夏時間のある地域: -AssumeUtc でも値を失わず UTC で集計し、読み込み時の警告を重複させない
    if ([TimeZoneInfo]::Local.IsAmbiguousTime($dstLocal)) {
        $savedZone = $TimeZone
        $savedAssume = $AssumeUtc
        try {
            $TimeZone = 'Local'
            $AssumeUtc = $true
            $ds = Read-TestCsv "Timestamp,Value`n2024-11-03 05:30:00,10`n2024-11-03 06:30:00,20"
            Assert-Equal $ds.Series[0].Count 2 '-AssumeUtc でも夏時間をまたぐ値を失わない'
            Assert-Equal $ds.TzLabel 'UTC' '-AssumeUtc の夏時間で UTC に切り替え'
            $AssumeUtc = $false
            $ds = Read-TestCsv "Timestamp,Value`n2024-11-03T05:30:00Z,10`n`"broken`"x,1`n2024-11-03T06:30:00Z,20"
            Assert-Equal $script:Warnings.Count 2 'UTC で集計し直しても読み込み時の警告は 1 回'
            Assert-Equal $ds.Series[0].Sum 30 '集計し直した値'
        }
        finally { $TimeZone = $savedZone; $AssumeUtc = $savedAssume }
    }

    # 高速経路 (C#) と従来の PowerShell 経路が同じ結果になること
    if (Initialize-CwFastCore) {
        # TextFieldParser と高速 CSV 解析の一致 (高速解析が引き受けた入力だけを比較)
        $alpha = [char[]]@('a', 'b', ' ', "`t", ',', ';', '"', "`n", "`r", '1', '.', [char]0x3000, [char]0xA0)
        $rnd = [Random]::new(20261220)
        $compared = 0
        for ($n = 0; $n -lt 1500; $n++) {
            $len = $rnd.Next(0, 24)
            $sb = [Text.StringBuilder]::new()
            for ($i = 0; $i -lt $len; $i++) { [void]$sb.Append($alpha[$rnd.Next($alpha.Length)]) }
            $text = $sb.ToString()
            foreach ($d in ',', "`t", ';') {
                $fast = $null
                if (-not [CwFastCore]::TryParseCsvSimple($text, [char]$d, [ref]$fast)) { continue }
                $script:Warnings.Clear()
                $ref = ConvertFrom-CsvTextRows -Text $text -Delimiter $d 6>$null
                $same = ($script:Warnings.Count -eq 0 -and $ref.Count -eq $fast.Count)
                for ($r = 0; $same -and $r -lt $fast.Count; $r++) {
                    $same = ($ref[$r].Length -eq $fast[$r].Length) -and (($ref[$r] -join [char]1) -ceq ($fast[$r] -join [char]1))
                }
                if (-not $same) { throw ('高速 CSV 解析が TextFieldParser と異なります: [{0}]' -f ($text -replace "`r", '\r' -replace "`n", '\n')) }
                $compared++
            }
        }
        Assert-Equal ($compared -gt 1000) $true ('高速 CSV 解析と TextFieldParser の一致 ({0} 件)' -f $compared)

        function Get-DatasetFingerprint {
            param($Dataset)
            $sb = [Text.StringBuilder]::new()
            [void]$sb.AppendLine(('{0}|{1}|{2}|{3}|{4}|{5}|{6}' -f $Dataset.Layout, $Dataset.Unit, $Dataset.Period, $Dataset.Start.Ticks, $Dataset.End.Ticks, $Dataset.TzLabel, ($Dataset.Meta -join '/')))
            foreach ($s in $Dataset.Series) {
                [void]$sb.AppendLine(('{0}|{1}|{2}|{3}|{4}|{5}' -f $s.Label, $s.Unit, $s.Period, $s.Count, (($s.Times | ForEach-Object { $_.Ticks }) -join ','), (($s.Values | ForEach-Object { $_.ToString('R', [Globalization.CultureInfo]::InvariantCulture) }) -join ',')))
            }
            return $sb.ToString()
        }
        $t0 = [datetime]'2026-12-01T00:00:00'
        $cases = [Collections.Generic.List[string]]::new()
        $lines = for ($i = 0; $i -lt 300; $i++) { '"{0:yyyy-MM-ddTHH:mm:ss.fffZ}","{1}","{2}"' -f $t0.AddMinutes($i), (($i * 7) % 101), $(if ($i % 9 -eq 0) { '' } elseif ($i % 13 -eq 0) { 'N/A' } elseif ($i % 17 -eq 0) { 'x' } else { '{0}.5%' -f $i }) }
        $cases.Add("`"Timestamp`",`"a`",`"b`"`n" + ($lines -join "`n"))
        $lines = for ($i = 0; $i -lt 200; $i++) { '{0:yyyy/MM/dd HH:mm},{1},{2},{3}' -f $t0.AddMinutes($i), @('web', 'Web', '01')[$i % 3], ($i % 50), @('Count', 'Bytes')[$i % 2] }
        $cases.Add("Timestamp,Label,Value,Unit`n" + ($lines -join "`n"))
        $hdr = (0..99 | ForEach-Object { $t0.AddMinutes(5 * $_).ToString('yyyy-MM-ddTHH:mm:ssZ') }) -join ';'
        $cases.Add("Label;Unit;$hdr`nr1;Bytes;" + ((0..99 | ForEach-Object { '{0},25' -f $_ }) -join ';') + "`nUnit;;" + ((0..99 | ForEach-Object { 'Bytes' }) -join ';'))
        $cases.Add("Id,m1,m2`nStatusCode,Complete,PartialData`nLabel,x,y`nPeriod,300,60`nTimestamp,,`n" + ((0..50 | ForEach-Object { '{0:yyyy-MM-ddTHH:mm:ssZ},{1},' -f $t0.AddMinutes(5 * $_), $_ }) -join "`n") + "`n`"broken`"x,1`n`"multi`nline`",2")
        $saved = $script:FastCoreMinChars
        try {
            foreach ($csv in $cases) {
                $prints = foreach ($limit in 0, [int]::MaxValue) {
                    $script:FastCoreMinChars = $limit
                    $ds = Read-TestCsv $csv
                    (Get-DatasetFingerprint $ds) + '#' + ($script:Warnings -join '/')
                }
                Assert-Equal $prints[0] $prints[1] ('高速経路と従来経路の集計結果が一致 ({0})' -f $csv.Substring(0, 20))
            }
        }
        finally { $script:FastCoreMinChars = $saved }
    }

    if ($WithExcel) {
        $report = Join-Path $work 'sample.xlsx'
        powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File $converter $samples -OutputPath $report -NoOpen
        Assert-Equal $LASTEXITCODE 0 'Excel 変換の終了コード'
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $archive = [IO.Compression.ZipFile]::OpenRead($report)
        try {
            $chartEntries = @($archive.Entries | Where-Object FullName -Match '^xl/charts/chart\d+\.xml$')
            Assert-Equal $chartEntries.Count 8 'ダッシュボードと個別のグラフ数'
            $hasTrailingDotFmt = $false
            foreach ($ce in $chartEntries) {
                $sr = [IO.StreamReader]::new($ce.Open())
                try { $cx = $sr.ReadToEnd() } finally { $sr.Dispose() }
                if ($cx.Contains('formatCode="0.##"')) { $hasTrailingDotFmt = $true }
            }
            Assert-Equal $hasTrailingDotFmt $false 'Y 軸書式に 0.## (末尾小数点) が残らない'
            $reader = [IO.StreamReader]::new($archive.GetEntry('xl/workbook.xml').Open())
            try { $book = [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
            Assert-Equal $book.workbook.sheets.sheet.Count 7 'シート数'
            Assert-Equal $book.workbook.sheets.sheet[-1].state 'hidden' 'グラフ用データの非表示'
            # データシート (sheet3) の見出し行・日時列固定 (FreezePanes) が有効であること
            $s3r = [IO.StreamReader]::new($archive.GetEntry('xl/worksheets/sheet3.xml').Open())
            try { $s3Xml = $s3r.ReadToEnd() } finally { $s3r.Dispose() }
            Assert-Equal ($s3Xml -match 'state="frozen') $true 'データシートのウィンドウ枠固定が有効'
            # 一覧シート (sheet2) で全 7 系列行 + 戻るリンクの計 8 件のハイパーリンクがあること
            $s2r = [IO.StreamReader]::new($archive.GetEntry('xl/worksheets/sheet2.xml').Open())
            try { $s2Xml = $s2r.ReadToEnd() } finally { $s2r.Dispose() }
            Assert-Equal ([regex]::Matches($s2Xml, '<hyperlink ').Count) 8 '一覧シートの全行ハイパーリンク'
        }
        finally { $archive.Dispose() }
    }
    Write-Host ("成功 {0} 件" -f $script:Checks)
}
finally {
    # 今回のテスト専用に作成した一時ディレクトリ内のファイルのみを削除。
    Get-ChildItem -LiteralPath $work -File | Remove-Item
    [IO.Directory]::Delete($work)
}
