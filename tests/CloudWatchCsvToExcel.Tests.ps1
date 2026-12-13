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

    $YAxisMin = 1.23456789
    $YAxisMax = 10000
    $axis = Get-ValueAxisSpec -Min 1 -Max 10 -Ticks 5
    Assert-Equal $axis.Min $YAxisMin '固定した軸の端を丸めない'
    $YAxisMin = $null; $YAxisMax = $null
    $axis = Get-ValueAxisSpec -Min 1e-20 -Max 5e-20 -Ticks 4
    Assert-Equal ($axis.Step -lt 1e-19 -and $axis.Step -gt 0) $true '微小な目盛'
    Assert-Equal (Get-AxisNumberFormat 1000000 1000005 1) '0.0#####,,"M";-0.0#####,,"M";0' '接近した目盛を区別する小数桁'
    Assert-Equal (ConvertTo-CellText '=1+1') "'=1+1" 'セルへの数式混入を防ぐ'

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

    if ($WithExcel) {
        $report = Join-Path $work 'sample.xlsx'
        powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File $converter $samples -OutputPath $report -NoOpen
        Assert-Equal $LASTEXITCODE 0 'Excel 変換の終了コード'
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $archive = [IO.Compression.ZipFile]::OpenRead($report)
        try {
            Assert-Equal @($archive.Entries | Where-Object FullName -Match '^xl/charts/chart\d+\.xml$').Count 8 'ダッシュボードと個別のグラフ数'
            $reader = [IO.StreamReader]::new($archive.GetEntry('xl/workbook.xml').Open())
            try { $book = [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
            Assert-Equal $book.workbook.sheets.sheet.Count 7 'シート数'
            Assert-Equal $book.workbook.sheets.sheet[-1].state 'hidden' 'グラフ用データの非表示'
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
