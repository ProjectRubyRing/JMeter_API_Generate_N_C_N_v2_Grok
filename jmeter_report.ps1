<#
.SYNOPSIS
    jmeter_report.ps1 v1.0.0（Windows 11 / Windows PowerShell 5.1・PowerShell 7）
    JMeter の実行結果（JTL・CSV・ログ・HTML レポート）から、性能試験結果の Excel レポートを作成します。

.DESCRIPTION
    jmeter_api_tool で生成した JMX（standard 構成 / perf 構成）の実行結果フォルダを読み込み、次のシートを持つ
    Excel ブック（.xlsx）を出力します。Excel・追加モジュールは不要です（Meiryo UI・モノトーン）。
      サマリー（総合判定・主要指標・判定基準と結果・ポイント・問題点と推奨対応）／API別統計／時系列（グラフ）／
      周期・スパイク分析（1 秒単位の遅延の集中・周期・時刻・遅延の内訳・新規接続と JMeter の再接続・JMeter 側の一時停止の兆候）／
      応答時間分布／エラー分析／ログ分析／（perf 構成）送信量判定・ステージ別・1分値推移／試験情報
    レポートと同じフォルダに、そのレポートに実際に出力した表・グラフ・項目の一覧と説明（出力項目一覧: <レポート名>_Items.xlsx）も出力します。
    -Guide を指定すると、レポートの各数値項目の説明書（xlsx）と、その Base64 文字列（ファイル名_base64.txt）を出力します。

    入力（結果フォルダ内のファイルを自動で判別します）
      既定動作     : -i / -MergeZip を省略した場合、選択ダイアログを表示します。
                     通常出力（input フォルダ配下の結果フォルダ選択）と、複数 ZIP マージ出力（分散実行した
                     各サーバの ZIP を統合して 1 つのレポートを出力）を切り替えて実行できます。
                     選択したレポートは、既定で同階層の output フォルダに出力します。
      複数 ZIP 統合: -MergeZip（-z）で複数サーバの実行結果 ZIP を指定すると、JTL・ログ・error_detail.xml・
                     perf 構成の各種 CSV/計画ファイルを適切にマージし、通常と同じ形式のレポートを出力します。
      standard 構成: result.jtl（run コマンドの -l）/ result_all.jtl / api_result.log / error_detail.xml / jmeter.log /
                     report\statistics.json（HTML レポート）
      perf 構成    : result_<RUN_ID>.jtl / jmeter_<RUN_ID>.log / report_all\statistics.json / perf_summary_<RUN_ID>.csv /
                     perf_minutely_<RUN_ID>.csv / perf_windows_<RUN_ID>.csv / perf_plan_<RUN_ID>.txt /
                     perf_report_cmds_<RUN_ID>.txt / error_detail.xml

.EXAMPLE
    .\jmeter_report.bat
.EXAMPLE
    .\jmeter_report.bat -i result\api_test_20261108_170251
.EXAMPLE
    .\jmeter_report.bat -i results\P3_20261108_170305 -Percentile 95 -ResponseTimeLimit 2000
.EXAMPLE
    .\jmeter_report.bat -i results\P1_20261108_170305 -SlowThreshold 800
.EXAMPLE
    .\jmeter_report.bat -MergeZip srv1.zip,srv2.zip,srv3.zip -o output
.EXAMPLE
    .\jmeter_report.bat -Guide
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)][Alias('i')][string]$InputPath = '',
    [Alias('z')][string[]]$MergeZip = @(),
    [Alias('o')][string]$OutFile = '',
    [string]$Title = '',
    [ValidateScript({ $_ -ge 0 -and $_ -le 100 })][double]$ErrorRateLimit = 1.0,
    [ValidateSet(50, 90, 95, 99)][int]$Percentile = 90,
    [ValidateScript({ $_ -ge 0 -and $_ -le [double]::MaxValue })][double]$ResponseTimeLimit = 3000,
    [ValidateRange(0, 2147483647)][int]$ApdexSatisfied = 0,
    [ValidateRange(0, 2147483647)][int]$ApdexTolerated = 0,
    [ValidateRange(0, 2147483647)][int]$Interval = 0,
    [ValidateRange(0, 3600000)][int]$SlowThreshold = 0,
    [switch]$Base64,
    [switch]$Select,
    [switch]$Guide,
    [Alias('h')][switch]$Help
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$script:Version = '1.0.0'
$script:ToolName = 'jmeter_report.ps1'
$script:ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture
$script:Ord = [System.StringComparison]::Ordinal
$script:MaxEpochMs = [DateTimeOffset]::MaxValue.ToUnixTimeMilliseconds()
$script:GuideName = 'JMeter_Report_Metrics_Guide'
$script:InferredSuccessNote = 'CSV 形式の JTL に success 列がない場合は、応答コードが 2xx または 3xx のときだけ成功とみなします。検証の成否は分かりません。'

# ---- 配色（モノトーン基調）。文字色・アクセント・警告/注意の 3 色と、白・グレーの塗りだけを使う
$script:CText = '333333'      # 文字色（濃いグレー）
$script:CAccent = '1A2B4C'    # アクセント（ミッドナイトネイビー）
$script:CWarn = '800020'      # 警告・注意（バーガンディ）
$script:CWhite = 'FFFFFF'
$script:CFill = 'F2F2F2'      # 見出し・キーのセル
$script:CZebra = 'F7F7F7'     # 表の 1 行おきの塗り
$script:CSub = 'EBEBEB'       # 小計の行
$script:CLine = 'C8C8C8'      # 罫線
$script:FontName = 'Meiryo UI'

# ============================================================================= 共通: 文字列・数値
$script:BadXml = New-Object System.Text.RegularExpressions.Regex '[\x00-\x08\x0B\x0C\x0E-\x1F￾￿]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]'

# [INFO] の行を表示する
function Write-Info([string]$m) { Write-Host ('[INFO] ' + $m) }
# [WARN] の行を表示する
function Write-Warn([string]$m) { Write-Host ('[WARN] ' + $m) -ForegroundColor Yellow }
# 利用者に伝える入力・操作の誤り（[ERROR] として表示）の例外を作る
function New-ToolError([string]$m) { return (New-Object System.InvalidOperationException $m) }
# XML に書けるようにエスケープする（書けない制御文字・対になっていないサロゲートは除く）
function XEsc([string]$s) {
    if ($null -eq $s) { return '' }
    $t = $script:BadXml.Replace($s.Replace("`r`n", "`n").Replace("`r", "`n"), '')
    return $t.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;')
}
# 相対パス → 絶対パス（存在しないパスでもよい）
function FullPath([string]$p) { return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p) }
# 改行・連続する空白を 1 つの空白にして 1 行にする（$max 文字を超える分は … で省略）
function OneLine([string]$s, [int]$max = 300) {
    if ($null -eq $s) { return '' }
    $t = [regex]::Replace($s, '\s+', ' ').Trim()
    if ($max -gt 0 -and $t.Length -gt $max) { $t = $t.Substring(0, $max) + '…' }
    return $t
}
$script:NonZeroDigits = [char[]]'123456789'
# 数値 → 表示形式（$fmt）の文字列。表示の桁で 0 に丸まる負の値は「-0.0」ではなく「0.0」と書く
# （PowerShell 7 の .NET は -0.04 を '-0.0' と書き、Windows PowerShell 5.1 は '0.0' と書く。どちらでも同じ表示にする）
function Format-Num([double]$v, [string]$fmt) {
    $s = $v.ToString($fmt, $script:Inv)
    # 0 の数字だけの負の表示（-0・-0.0 など）だけを対象にする（-∞ などの符号は残す）
    if ($s.Length -gt 1 -and $s[0] -eq [char]'-' -and $s.IndexOf([char]'0') -gt 0 -and $s.IndexOfAny($script:NonZeroDigits) -lt 0) { $s = $s.Substring(1) }
    return $s
}
# 数値 → 整数の表示（3 桁区切り。$null は -）
function N0($v) { if ($null -eq $v) { return '-' }; return (Format-Num ([double]$v) '#,##0') }
# 判定基準は小数指定もそのまま表示する。小数は 15 桁（double の精度）で書く: 計算した値（基準の 80% など）の 2 進数の誤差を、
# PowerShell 7 の既定（往復できる最短の桁）のように「2000.2400000000002」と書かない
function Format-Limit([double]$v) {
    if ($v -eq [Math]::Truncate($v)) { return (N0 $v) }
    return $v.ToString('G15', $script:Inv)
}
# 実行環境によっては double を直接 decimal に変換すると 129.7 が 129.69999… になる。
# 判定基準の表示（Format-Limit）と同じ有効桁数で、入力した十進数を復元する。
function ConvertTo-ReportDecimal([double]$v) {
    return [decimal]::Parse($v.ToString('G15', $script:Inv), [Globalization.NumberStyles]::Float, $script:Inv)
}
function Get-ScaledLimit([double]$v, [decimal]$factor) {
    if ([Math]::Abs($v) -le 1e27) {
        $scaled = (ConvertTo-ReportDecimal $v) * (ConvertTo-ReportDecimal $factor)
        if ($scaled -ne 0) { return [double]$scaled }
    }
    return ($v * [double]$factor)
}
# 数値 → 小数 1 桁の表示（3 桁区切り。$null は -）
function N1($v) { if ($null -eq $v) { return '-' }; return (Format-Num ([double]$v) '#,##0.0') }
# 数値 → 小数 2 桁の表示（3 桁区切り。$null は -）
function N2($v) { if ($null -eq $v) { return '-' }; return (Format-Num ([double]$v) '#,##0.00') }
function Ms($v) {
    # 応答時間（ms）の表示: 100ms 以上は整数、未満は小数 1 桁
    if ($null -eq $v) { return '-' }
    $d = [double]$v
    if ([Math]::Abs($d) -ge 100) { return (Format-Num $d '#,##0') + ' ms' }
    return (Format-Num $d '#,##0.0') + ' ms'
}
function Pc($ratio, [int]$dec = 2) {
    # 比率（0.0123）→ 1.23%。小数 2 桁（既定）の表示では、0.01% 未満は小数 3 桁で書く。
    # 0 でない値は、指定の桁（$dec）で 0 に丸まる場合（0.000%・0.0%・0% になる場合）、0 でない桁が出るまで桁を増やす
    # （0.0001% のエラー率を 0.000% と書かない。大きい値ほど 0 と表示されることもない）
    if ($null -eq $ratio) { return '-' }
    $p = [double]$ratio * 100
    $d = $dec
    if ($p -gt 0 -and $p -lt 0.01 -and $d -eq 2) { $d = 3 }
    $s = Format-Num $p ('0.' + ('0' * $d))
    while ($p -ne 0 -and $d -lt 12 -and $s.IndexOfAny($script:NonZeroDigits) -lt 0) {
        $d++
        $s = Format-Num $p ('0.' + ('0' * $d))
    }
    return ($s + '%')
}
function SgnPc([double]$pct) {
    # 変化率（%）→ +12.3%。表示の桁で 0.0 に丸まる値は、符号を付けずに 0.0% と書く（+0.0%・-0.0% と書かない）
    $s = Format-Num $pct '0.0'
    if ($pct -gt 0 -and $s.IndexOfAny($script:NonZeroDigits) -ge 0) { $s = '+' + $s }
    return $s + '%'
}
# スループット（件/秒）の表示
function Tps($v) { if ($null -eq $v) { return '-' }; return (Format-Num ([double]$v) '#,##0.00') + ' 件/秒' }
# 1 秒未満の正の秒数 → ミリ秒（0 秒と件数/秒が矛盾して見えないようにする）
function Get-SubSecondMs([double]$sec) {
    $ms = [int](Round-HalfUp ($sec * 1000))
    if ($ms -lt 1) { $ms = 1 }
    return $ms
}
# 秒 → h:mm:ss（1 秒未満は 0:00:00.mmm。四捨五入で 1000 ms になる値は 1 秒）
function Hms([double]$sec) {
    if ($sec -lt 0) { $sec = 0 }
    if ($sec -gt 0 -and $sec -lt 1) {
        $ms = Get-SubSecondMs $sec
        if ($ms -lt 1000) { return ('0:00:00.' + $ms.ToString('000', $script:Inv)) }
        $sec = 1
    }
    $s = [long](Round-HalfUp $sec)
    return [string]::Format($script:Inv, '{0}:{1:00}:{2:00}', [long][Math]::Floor($s / 3600), [long][Math]::Floor(($s % 3600) / 60), $s % 60)
}
function DurJa([double]$sec) {
    # 3725 → 1 時間 2 分 5 秒。1 秒未満はミリ秒（0 秒へ丸めない。四捨五入で 1000 ms になる値は 1 秒）
    if ($sec -gt 0 -and $sec -lt 1) {
        $ms = Get-SubSecondMs $sec
        if ($ms -lt 1000) { return ($ms.ToString($script:Inv) + ' ミリ秒') }
        $sec = 1
    }
    # 0 を double にする。[Math]::Max(0, 2.5) は int 側に束縛され、2.5 が先に 2 へ丸まる
    $s = [long](Round-HalfUp ([Math]::Max(0.0, [double]$sec)))
    $h = [long][Math]::Floor($s / 3600); $m = [long][Math]::Floor(($s % 3600) / 60); $x = $s % 60
    if ($h -gt 0) { return ('{0} 時間 {1} 分 {2} 秒' -f $h, $m, $x) }
    if ($m -gt 0) { return ('{0} 分 {1} 秒' -f $m, $x) }
    return ('{0} 秒' -f $x)
}
# エポックミリ秒 → ローカル時刻の日時
function FromEpoch([long]$ms) { return [DateTimeOffset]::FromUnixTimeMilliseconds($ms).ToLocalTime().DateTime }
# ローカル時刻の日時 → エポックミリ秒
function ToEpoch([datetime]$dt) { return (New-Object DateTimeOffset($dt)).ToUnixTimeMilliseconds() }
# エポックミリ秒 → yyyy/MM/dd HH:mm:ss
function DtText([long]$ms) { return (FromEpoch $ms).ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) }
function ParseD([string]$s) {
    # 数値文字列 → double（空・不正は $null）
    if ($null -eq $s) { return $null }
    $t = $s.Trim()
    if ($t.Length -eq 0) { return $null }
    $d = 0.0
    if ([double]::TryParse($t, [System.Globalization.NumberStyles]::Float, $script:Inv, [ref]$d) -and
        -not [double]::IsNaN($d) -and -not [double]::IsInfinity($d)) { return $d }
    return $null
}
# 割り算（どちらかが $null、または 0 で割る場合は $null）
function Div($a, $b) { if ($null -eq $a -or $null -eq $b -or [double]$b -eq 0) { return $null }; return [double]$a / [double]$b }
# 2 つの値の大きい方（$null は無視する）
function MaxOf($a, $b) { if ($null -eq $a) { return $b }; if ($null -eq $b) { return $a }; if ([double]$a -ge [double]$b) { return $a }; return $b }
# 四捨五入（0.5 は 0 から遠い側。2.5 → 3、0.02625 を小数 4 桁で 0.0263）。
# [Math]::Round の既定は偶数側で、2.5 秒が 2 秒、0.02625 件/秒が 0.0262 件/秒になる。
# Z01 の String.format（%.4f / %.1f / %.0f）と実行計画の %.4f は、学校で習う四捨五入（Java の HALF_UP）なので、こちらに合わせる。
function Round-HalfUp($v, [int]$digits = 0) { return [Math]::Round([double]$v, $digits, [System.MidpointRounding]::AwayFromZero) }

# ---- 文字コードの判別（BOM → UTF-8 として正しいか → CP932）
function Get-Cp932 {
    # PowerShell 7（.NET）では、コードページの文字コードを登録してから使う
    try { return [System.Text.Encoding]::GetEncoding(932) } catch { }
    try {
        [System.Text.Encoding]::RegisterProvider([System.Text.CodePagesEncodingProvider]::Instance)
        return [System.Text.Encoding]::GetEncoding(932)
    } catch { }
    return (New-Object System.Text.UTF8Encoding($false))
}
# ファイルの文字コードを判別する（BOM → UTF-8 として正しいか → CP932）。$limit > 0 のときは先頭の $limit バイトだけ調べる
function Get-TextEncoding([string]$path, [long]$limit = 0) {
    $fs = [System.IO.File]::OpenRead($path)
    try {
        $head = New-Object byte[] 4
        $n = $fs.Read($head, 0, 4)
        if ($n -ge 3 -and $head[0] -eq 0xEF -and $head[1] -eq 0xBB -and $head[2] -eq 0xBF) { return (New-Object System.Text.UTF8Encoding($false)) }
        if ($n -ge 2 -and $head[0] -eq 0xFF -and $head[1] -eq 0xFE) { return [System.Text.Encoding]::Unicode }
        if ($n -ge 2 -and $head[0] -eq 0xFE -and $head[1] -eq 0xFF) { return [System.Text.Encoding]::BigEndianUnicode }
        $fs.Position = 0
        $dec = (New-Object System.Text.UTF8Encoding($false, $true)).GetDecoder()
        $bufLen = [int][Math]::Min(1048576L, [Math]::Max(4096L, $fs.Length))
        $buf = New-Object byte[] $bufLen
        $chars = New-Object char[] ($bufLen + 4)
        [long]$read = 0
        while (($n = $fs.Read($buf, 0, $buf.Length)) -gt 0) {
            try { [void]$dec.GetChars($buf, 0, $n, $chars, 0, $false) } catch { return (Get-Cp932) }
            $read += $n
            if ($limit -gt 0 -and $read -ge $limit) { break }
        }
        if ($limit -eq 0 -or $read -lt $limit) {
            try { [void]$dec.GetChars($buf, 0, 0, $chars, 0, $true) } catch { return (Get-Cp932) }
        }
        return (New-Object System.Text.UTF8Encoding($false))
    } finally {
        $fs.Dispose()
    }
}
# ファイル全体を、判別した文字コードで読む（先頭の BOM は除く）
function Read-AllText([string]$path) {
    $enc = Get-TextEncoding $path
    $t = [System.IO.File]::ReadAllText($path, $enc)
    if ($t.Length -gt 0 -and $t[0] -eq [char]0xFEFF) { $t = $t.Substring(1) }
    return $t
}

# ---- CSV の 1 行の分割（引用符付きのフィールド。引用符が閉じていなければ $null = 次の行と連結が必要）
function Split-CsvQuoted([string]$line, [char]$d) {
    $tok = $line.Split($d)
    $out = New-Object System.Collections.Generic.List[string]
    $i = 0
    $n = $tok.Length
    while ($i -lt $n) {
        $t = $tok[$i]
        if ($t.Length -gt 0 -and $t[0] -eq [char]'"') {
            $acc = $t
            $q = $acc.Length - $acc.Replace('"', '').Length
            while (($q % 2) -eq 1) {
                $i++
                if ($i -ge $n) { return $null }
                $acc = $acc + $d + $tok[$i]
                $q += $tok[$i].Length - $tok[$i].Replace('"', '').Length
            }
            $last = $acc.LastIndexOf('"')
            $val = ''
            if ($last -gt 0) { $val = $acc.Substring(1, $last - 1).Replace('""', '"') }
            if ($last -lt $acc.Length - 1) { $val += $acc.Substring($last + 1) }
            $out.Add($val)
        } else {
            $out.Add($t)
        }
        $i++
    }
    return , $out.ToArray()
}
# CSV ファイル全体（小さいファイル用: perf_*.csv・api_result.log）→ 行の配列（各行は string[]）
function Read-CsvRows([string]$path, [char]$d = ',') {
    $rows = New-Object System.Collections.Generic.List[object]
    $enc = Get-TextEncoding $path
    $sr = New-Object System.IO.StreamReader($path, $enc, $true)
    try {
        while ($null -ne ($line = $sr.ReadLine())) {
            if ($line.Length -gt 0 -and $line[0] -eq [char]0xFEFF) { $line = $line.Substring(1) }
            if ($line.Length -eq 0) { continue }
            if ($line.IndexOf('"') -ge 0) {
                $f = Split-CsvQuoted $line $d
                while ($null -eq $f) {
                    $next = $sr.ReadLine()
                    if ($null -eq $next) { break }
                    $line = $line + "`n" + $next
                    $f = Split-CsvQuoted $line $d
                }
                if ($null -eq $f) { continue }
            } else {
                $f = $line.Split($d)
            }
            $rows.Add($f)
        }
    } finally {
        $sr.Dispose()
    }
    return , $rows
}
# 見出し行 + データ行 → ハッシュテーブルの配列（列名で参照）
function ConvertTo-Records($rows) {
    $list = New-Object System.Collections.Generic.List[object]
    if ($rows.Count -lt 1) { return , $list }
    $head = $rows[0]
    for ($r = 1; $r -lt $rows.Count; $r++) {
        $f = $rows[$r]
        $h = @{}
        for ($k = 0; $k -lt $head.Length; $k++) {
            $v = ''
            if ($k -lt $f.Length) { $v = $f[$k] }
            $h[$head[$k].Trim()] = $v
        }
        $list.Add($h)
    }
    return , $list
}

# ---- 文字の幅（Excel の列幅の単位。Meiryo UI 10pt を Excel で実測した値）と折り返しの行数
$script:AsciiW = New-Object double[] 128
for ($i = 0; $i -lt 128; $i++) { $script:AsciiW[$i] = 0.72 }
for ($i = 48; $i -le 57; $i++) { $script:AsciiW[$i] = 1.054 }
for ($i = 65; $i -le 90; $i++) { $script:AsciiW[$i] = 1.1 }
for ($i = 97; $i -le 122; $i++) { $script:AsciiW[$i] = 0.97 }
foreach ($pair in @(@('MW', 1.45), @('I', 0.45), @('J', 0.8), @('mw', 1.5), @('ijl', 0.37), @('ftr', 0.62), @('scz', 0.8), @(' ', 0.564), @('.,!', 0.59), @("'", 0.37),
        @('/"', 0.76), @('?', 0.86), @('{}', 0.97), @('*$_\', 1.054), @('&', 1.15), @('=<>^#+~', 1.35), @('@', 1.64), @('%', 1.74), @('[]()-:;|', 0.72))) {
    foreach ($ch in ([string]$pair[0]).ToCharArray()) { $script:AsciiW[[int]$ch] = [double]$pair[1] }
}
# 1 文字の幅（Excel の列幅の単位。Meiryo UI 10pt の実測値）
function Get-CharWidth([int]$c) {
    if ($c -lt 0x80) { return $script:AsciiW[$c] }
    if ($c -ge 0xFF61 -and $c -le 0xFF9F) { return 0.86 }
    if ($c -ge 0x3040 -and $c -le 0x30FF) {
        if ($c -eq 0x30FB) { return 0.86 }
        return 1.3
    }
    if ($c -eq 0x3001 -or $c -eq 0x3002) { return 1.1 }
    if ($c -ge 0x300C -and $c -le 0x300F) { return 0.86 }
    if ($c -eq 0x2266 -or $c -eq 0x2267) { return 1.35 }
    if ($c -ge 0xDC00 -and $c -le 0xDFFF) { return 0.0 }
    return 1.64
}
# 文字列の幅（フォントサイズ $sz に比例）
function Get-TextWidth([string]$s, [double]$sz = 10) {
    if ([string]::IsNullOrEmpty($s)) { return 0.0 }
    $w = 0.0
    foreach ($ch in $s.ToCharArray()) { $w += Get-CharWidth ([int]$ch) }
    return $w * $sz / 10.0
}
# すべての文字（UTF-16 の 1 単位）の幅の表（Get-CharWidth と同じ値）。折り返しの計算で 1 文字ごとに関数を呼ぶと遅いため、最初に使うときに作る
$script:CharW = $null
function Initialize-CharWidths {
    $t = New-Object double[] 65536
    for ($i = 0; $i -lt 65536; $i++) { $t[$i] = 1.64 }
    for ($i = 0; $i -lt 128; $i++) { $t[$i] = $script:AsciiW[$i] }
    for ($i = 0xFF61; $i -le 0xFF9F; $i++) { $t[$i] = 0.86 }
    for ($i = 0x3040; $i -le 0x30FF; $i++) { $t[$i] = 1.3 }
    $t[0x30FB] = 0.86
    $t[0x3001] = 1.1; $t[0x3002] = 1.1
    for ($i = 0x300C; $i -le 0x300F; $i++) { $t[$i] = 0.86 }
    $t[0x2266] = 1.35; $t[0x2267] = 1.35
    for ($i = 0xDC00; $i -le 0xDFFF; $i++) { $t[$i] = 0.0 }
    $script:CharW = $t
    return , $t
}
function Get-WrapLines([string]$text, [double]$width, [double]$sz = 10) {
    # Excel の折り返しを再現して行数を求める: 英数字の語はまとめて次の行へ送り（行より長い語は途中で分割）、
    # 全角の文字は 1 文字ずつ折り返す。幅には 4% の余裕を見込む。
    if ([string]::IsNullOrEmpty($text)) { return 1 }
    $usable = [Math]::Max(1.0, $width - 0.35)
    $k = 1.04 * $sz / 10.0
    $cw = $script:CharW
    if ($null -eq $cw) { $cw = Initialize-CharWidths }
    $spW = $cw[32] * $k
    $n = 0
    foreach ($para in $text.Replace("`r", '').Split([char]10)) {
        $lines = 1
        $cur = 0.0
        $word = 0.0
        foreach ($ch in $para.ToCharArray()) {
            $c = [int]$ch
            if ($c -lt 0x80 -and $c -ne 0x20) { $word += $cw[$c] * $k; continue }
            if ($word -gt 0) {
                if ($cur + $word -le $usable) { $cur += $word }
                elseif ($word -le $usable) { $lines++; $cur = $word }
                else { $tot = $cur + $word; $lines += [int][Math]::Floor($tot / $usable); $cur = $tot % $usable }
                $word = 0.0
            }
            if ($c -eq 0x20) { $cur += $spW; continue }
            $w = $cw[$c] * $k
            if ($cur + $w -le $usable) { $cur += $w } else { $lines++; $cur = $w }
        }
        if ($word -gt 0) {
            if ($cur + $word -le $usable) { $cur += $word }
            elseif ($word -le $usable) { $lines++ }
            else { $tot = $cur + $word; $lines += [int][Math]::Floor($tot / $usable) }
        }
        $n += $lines
    }
    return $n
}
$script:LineH = @{ 8 = 11.4; 9 = 12.6; 10 = 14.4; 11 = 15.0; 12 = 16.2; 14 = 18.6; 16 = 22.8; 18 = 24.6; 20 = 27.0; 22 = 30.0; 24 = 31.8; 28 = 38.4 }
# フォントサイズ → 1 行の高さ（ポイント。Excel の実測値、無いサイズは 1.36 倍）
function Get-LineH([double]$sz) {
    $k = [int][Math]::Round($sz)
    if ($script:LineH.ContainsKey($k)) { return [double]$script:LineH[$k] }
    return [Math]::Round($sz * 1.36, 1)
}

# ============================================================================= xlsx: スタイル
$script:NumFmts = @{
    'int' = '#,##0'; 'd1' = '#,##0.0'; 'd2' = '#,##0.00'; 'd3' = '0.000'; 'd4' = '#,##0.0000';
    'pct' = '0.00%'; 'pct1' = '0.0%'; 'pct3' = '0.000%'; 'spct' = '+0.00%;-0.00%;0.00%';
    'dt' = 'yyyy/mm/dd hh:mm:ss'; 'tm' = 'hh:mm:ss'; 'dur' = '[h]:mm:ss'; 'sd2' = '+#,##0.00;-#,##0.00;0.00';
    'x2' = '0.00"倍"'; 'txt' = '@'
}
# 日時（表示形式 dt）の列の幅の最小値（結合した列の幅の合計。Excel の列幅の単位）。日時は数値のため、列の幅が
# 足りないと Excel は「########」と表示する。日時の文字列の幅（約 18.3。Meiryo UI 10pt の実測値）に、表示倍率
# （既定 90%）・画面の拡大率による文字の幅の違いを見込んだ余裕（約 2 割）を加える
$script:DtMinW = 22
$script:StyleCache = @{}
# スタイル名（'td.r.int' のように「基本.修飾.修飾」と書く）→ フォント・塗り・罫線・表示形式・配置の設定
function Resolve-Style([string]$name) {
    if ($script:StyleCache.ContainsKey($name)) { return $script:StyleCache[$name] }
    $t = $name.Split('.')
    $s = @{ sz = 10.0; b = $false; i = $false; u = $false; color = $script:CText; fill = $null; border = 'none'; nf = $null
        h = $null; v = 'center'; wrap = $false; indent = 0 }
    switch -CaseSensitive ($t[0]) {
        'td' { $s.border = 'thin' }
        'th' { $s.b = $true; $s.color = $script:CWhite; $s.fill = $script:CAccent; $s.border = 'th'; $s.h = 'center'; $s.wrap = $true }
        'tot' { $s.b = $true; $s.fill = $script:CFill; $s.border = 'tot' }
        'sub' { $s.b = $true; $s.fill = $script:CSub; $s.border = 'thin' }
        'kvk' { $s.b = $true; $s.fill = $script:CFill; $s.border = 'thin'; $s.wrap = $true }
        'kvv' { $s.border = 'thin'; $s.wrap = $true }
        'title' { $s.sz = 18; $s.b = $true; $s.color = $script:CAccent }
        'h2' { $s.sz = 12; $s.b = $true; $s.color = $script:CAccent; $s.border = 'h2' }
        'h3' { $s.b = $true; $s.color = $script:CAccent }
        'note' { $s.sz = 9; $s.wrap = $true; $s.v = 'top' }
        'kpil' { $s.sz = 9; $s.fill = $script:CFill; $s.border = 'kpiTop'; $s.h = 'center' }
        'kpiv' { $s.sz = 18; $s.b = $true; $s.color = $script:CAccent; $s.fill = $script:CFill; $s.border = 'kpiMid'; $s.h = 'center' }
        'kpiu' { $s.sz = 9; $s.fill = $script:CFill; $s.border = 'kpiBot'; $s.h = 'center'; $s.wrap = $true }
        'vok' { $s.sz = 24; $s.b = $true; $s.color = $script:CWhite; $s.fill = $script:CAccent; $s.border = 'vok'; $s.h = 'center' }
        'vng' { $s.sz = 24; $s.b = $true; $s.color = $script:CWarn; $s.fill = $script:CFill; $s.border = 'vng'; $s.h = 'center' }
        'vtx' { $s.wrap = $true; $s.border = 'thin' }
        'link' { $s.u = $true; $s.color = $script:CAccent }
        'cover' { $s.sz = 20; $s.b = $true; $s.color = $script:CAccent }
        default { }
    }
    for ($k = 1; $k -lt $t.Length; $k++) {
        $m = $t[$k]
        if ($script:NumFmts.ContainsKey($m)) { $s.nf = $script:NumFmts[$m]; continue }
        switch -CaseSensitive ($m) {
            'l' { $s.h = 'left' }
            'c' { $s.h = 'center' }
            'r' { $s.h = 'right' }
            'top' { $s.v = 'top' }
            'wrap' { $s.wrap = $true }
            'w' { $s.color = $script:CWarn }
            'wb' { $s.color = $script:CWarn; $s.b = $true }
            'b' { $s.b = $true }
            'nv' { $s.color = $script:CAccent }
            'nvb' { $s.color = $script:CAccent; $s.b = $true }
            'wh' { $s.color = $script:CWhite }
            'i' { $s.i = $true }
            'z' { if ($null -eq $s.fill) { $s.fill = $script:CZebra } }
            'g' { $s.fill = $script:CFill }
            'nf' { $s.fill = $null }
            's9' { $s.sz = 9 }
            's11' { $s.sz = 11 }
            's12' { $s.sz = 12 }
            's14' { $s.sz = 14 }
            's16' { $s.sz = 16 }
            's20' { $s.sz = 20 }
            'ind1' { $s.indent = 1 }
            'ind2' { $s.indent = 2 }
            'link' { $s.u = $true; $s.color = $script:CAccent }
            'nb' { $s.border = 'none' }
            'bb' { $s.border = 'bottom' }
            default { }
        }
    }
    if ($s.indent -gt 0 -and $null -eq $s.h) { $s.h = 'left' }
    $script:StyleCache[$name] = $s
    return $s
}
# 罫線の種類 → styles.xml の <border>
function Border-Xml([string]$kind) {
    $L = $script:CLine
    $sides = @{}
    switch ($kind) {
        'thin' { $sides = @{ left = @('thin', $L); right = @('thin', $L); top = @('thin', $L); bottom = @('thin', $L) } }
        'th' { $sides = @{ left = @('thin', '4A5A78'); right = @('thin', '4A5A78'); top = @('thin', $script:CAccent); bottom = @('thin', $script:CAccent) } }
        'tot' { $sides = @{ left = @('thin', $L); right = @('thin', $L); top = @('medium', $script:CAccent); bottom = @('thin', $L) } }
        'h2' { $sides = @{ bottom = @('medium', $script:CAccent) } }
        'bottom' { $sides = @{ bottom = @('thin', $L) } }
        'kpiTop' { $sides = @{ left = @('thin', $L); right = @('thin', $L); top = @('medium', $script:CAccent) } }
        'kpiMid' { $sides = @{ left = @('thin', $L); right = @('thin', $L) } }
        'kpiBot' { $sides = @{ left = @('thin', $L); right = @('thin', $L); bottom = @('thin', $L) } }
        'vok' { $sides = @{ left = @('medium', $script:CAccent); right = @('medium', $script:CAccent); top = @('medium', $script:CAccent); bottom = @('medium', $script:CAccent) } }
        'vng' { $sides = @{ left = @('medium', $script:CWarn); right = @('medium', $script:CWarn); top = @('medium', $script:CWarn); bottom = @('medium', $script:CWarn) } }
        default { }
    }
    $o = '<border>'
    foreach ($side in @('left', 'right', 'top', 'bottom')) {
        if ($sides.ContainsKey($side)) { $o += '<' + $side + ' style="' + $sides[$side][0] + '"><color rgb="FF' + $sides[$side][1] + '"/></' + $side + '>' }
        else { $o += '<' + $side + '/>' }
    }
    return $o + '<diagonal/></border>'
}
# ブックのスタイル表（フォント・塗り・罫線・表示形式・セルの書式の一覧）を作る
function New-StyleTable {
    $t = @{
        Fonts = New-Object System.Collections.Generic.List[string]; FontIx = @{}
        Fills = New-Object System.Collections.Generic.List[string]; FillIx = @{}
        Borders = New-Object System.Collections.Generic.List[string]; BorderIx = @{}
        NumFmts = New-Object System.Collections.Generic.List[string]; NumFmtIx = @{}
        Xfs = New-Object System.Collections.Generic.List[string]; XfIx = @{}
    }
    $t.Fills.Add('<fill><patternFill patternType="none"/></fill>')
    $t.Fills.Add('<fill><patternFill patternType="gray125"/></fill>')
    [void](Get-XfIndex $t 'n')
    return $t
}
# スタイル名 → セルの書式の番号（初めてのスタイルはスタイル表に追加する）
function Get-XfIndex($t, [string]$name) {
    if ($t.XfIx.ContainsKey($name)) { return $t.XfIx[$name] }
    $s = Resolve-Style $name
    $fk = [string]::Format($script:Inv, '{0}|{1}|{2}|{3}|{4}', $s.sz, $s.b, $s.i, $s.u, $s.color)
    if (-not $t.FontIx.ContainsKey($fk)) {
        $x = '<font>'
        if ($s.b) { $x += '<b/>' }
        if ($s.i) { $x += '<i/>' }
        if ($s.u) { $x += '<u/>' }
        $x += '<sz val="' + ([double]$s.sz).ToString($script:Inv) + '"/><color rgb="FF' + $s.color + '"/><name val="' + $script:FontName + '"/><family val="3"/><charset val="128"/></font>'
        $t.FontIx[$fk] = $t.Fonts.Count
        $t.Fonts.Add($x)
    }
    $fillId = 0
    if ($s.fill) {
        if (-not $t.FillIx.ContainsKey($s.fill)) {
            $t.FillIx[$s.fill] = $t.Fills.Count
            $t.Fills.Add('<fill><patternFill patternType="solid"><fgColor rgb="FF' + $s.fill + '"/><bgColor indexed="64"/></patternFill></fill>')
        }
        $fillId = $t.FillIx[$s.fill]
    }
    if (-not $t.BorderIx.ContainsKey($s.border)) {
        $t.BorderIx[$s.border] = $t.Borders.Count
        $t.Borders.Add((Border-Xml $s.border))
    }
    $numId = 0
    if ($s.nf) {
        if (-not $t.NumFmtIx.ContainsKey($s.nf)) {
            $t.NumFmtIx[$s.nf] = 164 + $t.NumFmts.Count
            $t.NumFmts.Add('<numFmt numFmtId="' + (164 + $t.NumFmts.Count) + '" formatCode="' + (XEsc $s.nf) + '"/>')
        }
        $numId = $t.NumFmtIx[$s.nf]
    }
    $a = New-Object System.Collections.Generic.List[string]
    if ($s.h) { $a.Add('horizontal="' + $s.h + '"') }
    if ($s.v) { $a.Add('vertical="' + $s.v + '"') }
    if ($s.wrap) { $a.Add('wrapText="1"') }
    if ($s.indent -gt 0) { $a.Add('indent="' + $s.indent + '"') }
    $x = '<xf numFmtId="' + $numId + '" fontId="' + $t.FontIx[$fk] + '" fillId="' + $fillId + '" borderId="' + $t.BorderIx[$s.border] + '" xfId="0"'
    if ($numId -ne 0) { $x += ' applyNumberFormat="1"' }
    $x += ' applyFont="1" applyFill="1" applyBorder="1"'
    if ($a.Count -gt 0) { $x += ' applyAlignment="1"><alignment ' + ($a -join ' ') + '/></xf>' } else { $x += '/>' }
    $t.XfIx[$name] = $t.Xfs.Count
    $t.Xfs.Add($x)
    return $t.XfIx[$name]
}
# styles.xml を作る
function Get-StylesXml($t) {
    $o = New-Object System.Text.StringBuilder
    [void]$o.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$o.Append('<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    if ($t.NumFmts.Count -gt 0) { [void]$o.Append('<numFmts count="' + $t.NumFmts.Count + '">' + ($t.NumFmts -join '') + '</numFmts>') }
    [void]$o.Append('<fonts count="' + $t.Fonts.Count + '">' + ($t.Fonts -join '') + '</fonts>')
    [void]$o.Append('<fills count="' + $t.Fills.Count + '">' + ($t.Fills -join '') + '</fills>')
    [void]$o.Append('<borders count="' + $t.Borders.Count + '">' + ($t.Borders -join '') + '</borders>')
    [void]$o.Append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
    [void]$o.Append('<cellXfs count="' + $t.Xfs.Count + '">' + ($t.Xfs -join '') + '</cellXfs>')
    [void]$o.Append('<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>')
    [void]$o.Append('<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>')
    [void]$o.Append('</styleSheet>')
    return $o.ToString()
}

# ============================================================================= xlsx: シート
function New-Book([string]$title) {
    return @{ Title = $title; Sheets = New-Object System.Collections.Generic.List[object] }
}
# ブックにシートを追加する（セル・列幅・行の高さ・結合・リンク・グラフ・固定行などの入れ物）
function New-Sheet($book, [string]$name) {
    $sh = @{
        Name = $name
        Cells = New-Object 'System.Collections.Generic.Dictionary[long,object]'
        ColW = New-Object 'System.Collections.Generic.Dictionary[int,double]'
        RowH = New-Object 'System.Collections.Generic.Dictionary[int,double]'
        Merges = New-Object System.Collections.Generic.List[object]
        MergeKeys = New-Object 'System.Collections.Generic.HashSet[string]'
        MergeW = New-Object 'System.Collections.Generic.Dictionary[long,int]'
        MergeSkip = New-Object 'System.Collections.Generic.HashSet[long]'
        Links = New-Object System.Collections.Generic.List[object]
        Charts = New-Object System.Collections.Generic.List[object]
        DataBars = New-Object System.Collections.Generic.List[object]
        Toc = New-Object System.Collections.Generic.List[string]
        # 出力した項目の記録（表の列・項目名・主要指標・グラフなど）。出力項目一覧（_Items.xlsx）はこの記録から作る
        Items = New-Object System.Collections.Generic.List[object]; Sec = ''; SecKey = ''
        FreezeRows = 0; FreezeCols = 0
        Filter = $null; PrintRows = $null; TabColor = $null; Zoom = 90
        MaxRow = 1; MaxCol = 1; Landscape = $true
    }
    $book.Sheets.Add($sh)
    return $sh
}
# セルのキー（行 × 16384 + 列）
function Key([int]$r, [int]$c) { return [long]$r * 16384 + $c }
# セルに値とスタイル名を設定する（値: 文字列・数値・真偽値・日時・$null）
function SetC($sh, [int]$r, [int]$c, $v, [string]$st = 'n') {
    $sh.Cells[[long]$r * 16384 + $c] = @($v, $st)
    if ($r -gt $sh.MaxRow) { $sh.MaxRow = $r }
    if ($c -gt $sh.MaxCol) { $sh.MaxCol = $c }
}
function SetM($sh, [int]$r1, [int]$c1, [int]$r2, [int]$c2, $v, [string]$st = 'n') {
    # 結合セル: 値は左上、スタイル（罫線・塗り）は範囲内のすべてのセルに設定
    for ($r = $r1; $r -le $r2; $r++) {
        for ($c = $c1; $c -le $c2; $c++) {
            if ($r -eq $r1 -and $c -eq $c1) { SetC $sh $r $c $v $st } else { SetC $sh $r $c $null $st }
        }
    }
    # 同じ範囲を 2 回結合すると Excel が開けないファイルになるため、登録は 1 回だけ
    if (($r2 -gt $r1 -or $c2 -gt $c1) -and $sh.MergeKeys.Add([string]::Format('{0},{1},{2},{3}', $r1, $c1, $r2, $c2))) {
        $sh.Merges.Add(@($r1, $c1, $r2, $c2))
        if ($r2 -eq $r1) { $sh.MergeW[(Key $r1 $c1)] = $c2 } else { [void]$sh.MergeSkip.Add((Key $r1 $c1)) }
    }
}
# 列幅を設定する
function SetW($sh, [int]$c, [double]$w) { $sh.ColW[$c] = $w }
# 列 $c1 から順に列幅を設定する
function SetWs($sh, [int]$c1, $widths) { $c = $c1; foreach ($w in $widths) { $sh.ColW[$c] = [double]$w; $c++ } }
# 行の高さを設定する（設定した行は自動計算しない）
function SetH($sh, [int]$r, [double]$h) { $sh.RowH[$r] = $h }
# 列番号（1 始まり）→ 列の文字（1 → A、27 → AA）
function ColName([int]$c) {
    $s = ''
    while ($c -gt 0) { $m = ($c - 1) % 26; $s = [char](65 + $m) + $s; $c = [int][Math]::Floor(($c - 1) / 26) }
    return $s
}
# 行・列 → セル番地（例: B3）
function CRef([int]$r, [int]$c) { return (ColName $c) + $r }
function ARef($sh, [int]$r1, [int]$c1, [int]$r2, [int]$c2) {
    # グラフの参照式: 'シート名'!$B$5:$B$20
    return "'" + $sh.Name.Replace("'", "''") + "'!`$" + (ColName $c1) + '$' + $r1 + ':$' + (ColName $c2) + '$' + $r2
}
# 列幅（設定していない列は Excel の既定値）
function Get-ColWidth($sh, [int]$c) { if ($sh.ColW.ContainsKey($c)) { return $sh.ColW[$c] }; return 8.09 }
# 列 $c1 ～ $c2（結合して 1 つの値を表示する列）の幅の合計が $min に満たない場合は、足りない分を各列に等分して広げる
function Set-MinWidth($sh, [int]$c1, [int]$c2, [double]$min) {
    $w = 0.0
    for ($c = $c1; $c -le $c2; $c++) { $w += Get-ColWidth $sh $c }
    if ($w -ge $min) { return }
    $add = ($min - $w) / ($c2 - $c1 + 1)
    for ($c = $c1; $c -le $c2; $c++) { SetW $sh $c ((Get-ColWidth $sh $c) + $add) }
}

# セルの値 → 折り返しの行数の計算に使う表示用の文字列
function Get-CellText($v, [string]$st) {
    if ($null -eq $v) { return '' }
    if ($v -is [string]) { return $v }
    if ($v -is [datetime]) { return '2026/01/01 00:00:00' }
    $s = Resolve-Style $st
    $d = [double]$v
    if ($s.nf -eq '0.00%') { return ($d * 100).ToString('0.00', $script:Inv) + '%' }
    if ($s.nf) { return $d.ToString('#,##0.00', $script:Inv) }
    return $d.ToString($script:Inv)
}
function Get-RowHeights($sh) {
    # 折り返し・大きい文字のセルがある行の高さを計算する（明示した行はそのまま）
    # スタイルごとの（折り返し・文字の大きさ・1 行の高さ）は表にして、セルごとに関数を呼ばない。折り返さない 10.5pt 以下のセルは
    # 行の高さに影響しないため、先に読み飛ばす（結果は 1 セルずつ計算する場合と同じ）
    $need = @{}
    $stc = @{}
    $cells = $sh.Cells
    foreach ($key in $cells.Keys) {
        $e = $cells[$key]
        $stn = [string]$e[1]
        $si = $stc[$stn]
        if ($null -eq $si) { $s = Resolve-Style $stn; $si = @([bool]$s.wrap, [double]$s.sz, (Get-LineH $s.sz)); $stc[$stn] = $si }
        $isWrap = ($si[0] -and $null -ne $e[0])
        if (-not $isWrap -and $si[1] -le 10.5) { continue }
        $r = [int][Math]::Floor($key / 16384)
        if ($sh.RowH.ContainsKey($r)) { continue }
        if ($sh.MergeSkip.Contains($key)) { continue }
        $lh = $si[2]
        if ($isWrap) {
            $c = [int]($key % 16384)
            $w = Get-ColWidth $sh $c
            if ($sh.MergeW.ContainsKey($key)) { $w = 0.0; for ($k = $c; $k -le $sh.MergeW[$key]; $k++) { $w += Get-ColWidth $sh $k } }
            $lines = Get-WrapLines (Get-CellText $e[0] $stn) $w $si[1]
            $h = $lines * $lh
            if ($lines -gt 1) { $h += 2.4 }
        } else {
            $h = $lh
        }
        if ($h -gt 14.41) {
            if (-not $need.ContainsKey($r) -or $need[$r] -lt $h) { $need[$r] = $h }
        }
    }
    foreach ($r in $sh.RowH.Keys) { $need[$r] = $sh.RowH[$r] }
    return $need
}
# 共有文字列（sst）の入れ物を作る
function New-Sst { return @{ Map = New-Object 'System.Collections.Generic.Dictionary[string,int]'; Items = New-Object System.Collections.Generic.List[string]; Refs = 0 } }
# 共有文字列の番号（同じ文字列は同じ番号）
function Get-SstIndex($sst, [string]$s) {
    $sst.Refs++
    $i = 0
    if ($sst.Map.TryGetValue($s, [ref]$i)) { return $i }
    $i = $sst.Items.Count
    $sst.Map[$s] = $i
    $sst.Items.Add($s)
    return $i
}
# シートの XML（表示設定・列幅・行とセル・フィルタ・結合・データバー・リンク・印刷設定・グラフへの参照）を作る
function Get-SheetXml($sh, $sst, $styles, [int]$sheetNo, [bool]$selected, [bool]$hasDrawing) {
    $o = New-Object System.Text.StringBuilder
    [void]$o.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$o.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$o.Append('<sheetPr>')
    if ($sh.TabColor) { [void]$o.Append('<tabColor rgb="FF' + $sh.TabColor + '"/>') }
    [void]$o.Append('<pageSetUpPr fitToPage="1"/></sheetPr>')
    [void]$o.Append('<dimension ref="A1:' + (CRef $sh.MaxRow $sh.MaxCol) + '"/>')
    $sel = ''
    if ($selected) { $sel = ' tabSelected="1"' }
    [void]$o.Append('<sheetViews><sheetView showGridLines="0"' + $sel + ' zoomScale="' + $sh.Zoom + '" zoomScaleNormal="' + $sh.Zoom + '" workbookViewId="0">')
    $fr = [int]$sh.FreezeRows
    $fc = [int]$sh.FreezeCols
    if ($fr -gt 0 -or $fc -gt 0) {
        $tl = CRef ($fr + 1) ($fc + 1)
        if ($fr -gt 0 -and $fc -gt 0) {
            [void]$o.Append('<pane xSplit="' + $fc + '" ySplit="' + $fr + '" topLeftCell="' + $tl + '" activePane="bottomRight" state="frozen"/>')
            [void]$o.Append('<selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="' + $tl + '" sqref="' + $tl + '"/>')
        } elseif ($fr -gt 0) {
            [void]$o.Append('<pane ySplit="' + $fr + '" topLeftCell="' + $tl + '" activePane="bottomLeft" state="frozen"/>')
            [void]$o.Append('<selection pane="bottomLeft" activeCell="' + $tl + '" sqref="' + $tl + '"/>')
        } else {
            [void]$o.Append('<pane xSplit="' + $fc + '" topLeftCell="' + $tl + '" activePane="topRight" state="frozen"/>')
            [void]$o.Append('<selection pane="topRight" activeCell="' + $tl + '" sqref="' + $tl + '"/>')
        }
    } else {
        [void]$o.Append('<selection activeCell="A1" sqref="A1"/>')
    }
    [void]$o.Append('</sheetView></sheetViews>')
    [void]$o.Append('<sheetFormatPr defaultRowHeight="14.4"/>')
    if ($sh.ColW.Count -gt 0) {
        [void]$o.Append('<cols>')
        $cols = New-Object System.Collections.Generic.List[int]
        foreach ($c in $sh.ColW.Keys) { $cols.Add($c) }
        $cols.Sort()
        foreach ($c in $cols) { [void]$o.Append('<col min="' + $c + '" max="' + $c + '" width="' + ([double]$sh.ColW[$c]).ToString('0.##', $script:Inv) + '" customWidth="1"/>') }
        [void]$o.Append('</cols>')
    }
    [void]$o.Append('<sheetData>')
    $keys = New-Object System.Collections.Generic.List[long]
    foreach ($k in $sh.Cells.Keys) { $keys.Add($k) }
    $keys.Sort()
    $heights = Get-RowHeights $sh
    $hrows = New-Object System.Collections.Generic.List[int]
    foreach ($r in $heights.Keys) { $hrows.Add([int]$r) }
    $hrows.Sort()
    $hi = 0
    $curRow = -1
    # セルごとに関数を呼ばないよう、スタイルの番号・列の文字・共有文字列の番号は表から引く（無いときだけ関数で登録する）
    $xfMap = $styles.XfIx
    $colNames = @{}
    $sstMap = $sst.Map
    $sstItems = $sst.Items
    $cells = $sh.Cells
    foreach ($k in $keys) {
        $r = [int][Math]::Floor($k / 16384)
        if ($r -ne $curRow) {
            if ($curRow -ge 0) { [void]$o.Append('</row>') }
            while ($hi -lt $hrows.Count -and $hrows[$hi] -lt $r) {
                $hr = $hrows[$hi]
                [void]$o.Append('<row r="' + $hr + '" ht="' + ([Math]::Min(409.0, [double]$heights[$hr])).ToString('0.0', $script:Inv) + '" customHeight="1"/>')
                $hi++
            }
            $attr = ' r="' + $r + '"'
            if ($hi -lt $hrows.Count -and $hrows[$hi] -eq $r) {
                $attr += ' ht="' + ([Math]::Min(409.0, [double]$heights[$r])).ToString('0.0', $script:Inv) + '" customHeight="1"'
                $hi++
            }
            [void]$o.Append('<row' + $attr + '>')
            $curRow = $r
        }
        $c = [int]($k % 16384)
        $e = $cells[$k]
        $v = $e[0]
        $stn = [string]$e[1]
        $s = $xfMap[$stn]
        if ($null -eq $s) { $s = Get-XfIndex $styles $stn }
        $cn = $colNames[$c]
        if ($null -eq $cn) { $cn = ColName $c; $colNames[$c] = $cn }
        $ref = $cn + $r
        if ($null -eq $v -or ($v -is [string] -and $v.Length -eq 0)) {
            [void]$o.Append('<c r="' + $ref + '" s="' + $s + '"/>')
        } elseif ($v -is [string]) {
            $txt = $v
            if ($txt.Length -gt 32000) { $txt = $txt.Substring(0, 32000) + '…' }
            # Get-SstIndex と同じ処理（参照の数を数え、初めての文字列は登録する）
            $sst.Refs++
            $si0 = 0
            if (-not $sstMap.TryGetValue($txt, [ref]$si0)) { $si0 = $sstItems.Count; $sstMap[$txt] = $si0; $sstItems.Add($txt) }
            [void]$o.Append('<c r="' + $ref + '" s="' + $s + '" t="s"><v>' + $si0 + '</v></c>')
        } elseif ($v -is [bool]) {
            $b = 0
            if ($v) { $b = 1 }
            [void]$o.Append('<c r="' + $ref + '" s="' + $s + '" t="b"><v>' + $b + '</v></c>')
        } else {
            if ($v -is [datetime]) { $d = $v.ToOADate() } else { $d = [double]$v }
            if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) {
                [void]$o.Append('<c r="' + $ref + '" s="' + $s + '"/>')
            } else {
                [void]$o.Append('<c r="' + $ref + '" s="' + $s + '"><v>' + $d.ToString('R', $script:Inv) + '</v></c>')
            }
        }
    }
    if ($curRow -ge 0) { [void]$o.Append('</row>') }
    while ($hi -lt $hrows.Count) {
        $hr = $hrows[$hi]
        [void]$o.Append('<row r="' + $hr + '" ht="' + ([Math]::Min(409.0, [double]$heights[$hr])).ToString('0.0', $script:Inv) + '" customHeight="1"/>')
        $hi++
    }
    [void]$o.Append('</sheetData>')
    if ($sh.Filter) { [void]$o.Append('<autoFilter ref="' + $sh.Filter + '"/>') }
    if ($sh.Merges.Count -gt 0) {
        # 重なる結合は Excel が修復の対象にするため、先に登録したものだけを残す（安全策）
        $covered = New-Object 'System.Collections.Generic.HashSet[long]'
        $okMerges = New-Object System.Collections.Generic.List[object]
        foreach ($m in $sh.Merges) {
            $hit = $false
            for ($mr = $m[0]; $mr -le $m[2] -and -not $hit; $mr++) { for ($mc = $m[1]; $mc -le $m[3]; $mc++) { if ($covered.Contains((Key $mr $mc))) { $hit = $true; break } } }
            if ($hit) { continue }
            for ($mr = $m[0]; $mr -le $m[2]; $mr++) { for ($mc = $m[1]; $mc -le $m[3]; $mc++) { [void]$covered.Add((Key $mr $mc)) } }
            $okMerges.Add($m)
        }
        [void]$o.Append('<mergeCells count="' + $okMerges.Count + '">')
        foreach ($m in $okMerges) { [void]$o.Append('<mergeCell ref="' + (CRef $m[0] $m[1]) + ':' + (CRef $m[2] $m[3]) + '"/>') }
        [void]$o.Append('</mergeCells>')
    }
    $prio = 1
    foreach ($db in $sh.DataBars) {
        [void]$o.Append('<conditionalFormatting sqref="' + $db[0] + '"><cfRule type="dataBar" priority="' + $prio + '"><dataBar><cfvo type="num" val="0"/><cfvo type="max"/><color rgb="FF' + $db[1] + '"/></dataBar></cfRule></conditionalFormatting>')
        $prio++
    }
    if ($sh.Links.Count -gt 0) {
        [void]$o.Append('<hyperlinks>')
        foreach ($l in $sh.Links) {
            # リンク先: @(セル, シート名) はそのシートの A1、@(セル, シート名, 番地) はそのシートの指定したセル
            # （@(セル, シート名, 番地, 表示する文字) は表示する文字も指定）
            $cell = 'A1'
            if ($l.Count -gt 2 -and $l[2]) { $cell = [string]$l[2] }
            $disp = [string]$l[1]
            if ($l.Count -gt 3 -and $l[3]) { $disp = [string]$l[3] }
            [void]$o.Append('<hyperlink ref="' + $l[0] + '" location="' + (XEsc ("'" + ([string]$l[1]).Replace("'", "''") + "'!" + $cell)) + '" display="' + (XEsc $disp) + '"/>')
        }
        [void]$o.Append('</hyperlinks>')
    }
    [void]$o.Append('<pageMargins left="0.4" right="0.4" top="0.55" bottom="0.55" header="0.25" footer="0.25"/>')
    $orient = 'landscape'
    if (-not $sh.Landscape) { $orient = 'portrait' }
    [void]$o.Append('<pageSetup paperSize="9" orientation="' + $orient + '" fitToWidth="1" fitToHeight="0"/>')
    # 文字の大きさの指定（&9）の直後に数字が続くと「&91」= 91pt になるため、空白で区切る
    [void]$o.Append('<headerFooter><oddFooter>&amp;L&amp;9 ' + (XEsc $sh.Name) + '&amp;R&amp;9 &amp;P / &amp;N</oddFooter></headerFooter>')
    if ($hasDrawing) { [void]$o.Append('<drawing r:id="rId1"/>') }
    [void]$o.Append('</worksheet>')
    return $o.ToString()
}

# ============================================================================= xlsx: グラフ（DrawingML）
function Chart-TextXml([int]$sz, [string]$color, [bool]$bold) {
    $b = ''
    if ($bold) { $b = ' b="1"' }
    return '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + $sz + '"' + $b + '><a:solidFill><a:srgbClr val="' + $color + '"/></a:solidFill>' +
        '<a:latin typeface="' + $script:FontName + '"/><a:ea typeface="' + $script:FontName + '"/><a:cs typeface="' + $script:FontName + '"/></a:defRPr></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr>'
}
# グラフ・軸のタイトルの XML
function Chart-TitleXml([string]$text, [int]$sz, [string]$color) {
    return '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + $sz + '" b="1"><a:solidFill><a:srgbClr val="' + $color + '"/></a:solidFill>' +
        '<a:latin typeface="' + $script:FontName + '"/><a:ea typeface="' + $script:FontName + '"/></a:defRPr></a:pPr><a:r><a:rPr lang="ja-JP" sz="' + $sz + '" b="1"><a:solidFill><a:srgbClr val="' + $color + '"/></a:solidFill>' +
        '<a:latin typeface="' + $script:FontName + '"/><a:ea typeface="' + $script:FontName + '"/></a:rPr><a:t>' + (XEsc $text) + '</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
}
# グラフの系列に埋め込む値のキャッシュ（Excel が再計算する前の表示用）の XML
function Chart-CacheXml($values, [bool]$isStr, [string]$fmt) {
    $o = New-Object System.Text.StringBuilder
    if ($isStr) { [void]$o.Append('<c:strCache>') } else { [void]$o.Append('<c:numCache><c:formatCode>' + (XEsc $fmt) + '</c:formatCode>') }
    [void]$o.Append('<c:ptCount val="' + @($values).Count + '"/>')
    $i = 0
    foreach ($v in $values) {
        if ($null -ne $v) {
            if ($isStr) { [void]$o.Append('<c:pt idx="' + $i + '"><c:v>' + (XEsc ([string]$v)) + '</c:v></c:pt>') }
            else {
                $d = [double]$v
                if (-not ([double]::IsNaN($d) -or [double]::IsInfinity($d))) { [void]$o.Append('<c:pt idx="' + $i + '"><c:v>' + $d.ToString('R', $script:Inv) + '</c:v></c:pt>') }
            }
        }
        $i++
    }
    if ($isStr) { [void]$o.Append('</c:strCache>') } else { [void]$o.Append('</c:numCache>') }
    return $o.ToString()
}
function Get-ChartXml($ch) {
    # $ch: Type（line / col / colStack / bar）, Title, CatRef, Cats（文字列の配列）, Series（Name, NameRef, Ref, Values, Color, Dash）, YTitle, YFmt, XTitle
    $o = New-Object System.Text.StringBuilder
    [void]$o.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$o.Append('<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$o.Append('<c:date1904 val="0"/><c:lang val="ja-JP"/><c:roundedCorners val="0"/>')
    [void]$o.Append('<c:chart>')
    [void]$o.Append((Chart-TitleXml $ch.Title 1100 $script:CAccent))
    [void]$o.Append('<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>')
    $type = [string]$ch.Type
    if ($type -eq 'line') {
        [void]$o.Append('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>')
    } else {
        $dir = 'col'
        if ($type -eq 'bar') { $dir = 'bar' }
        $grp = 'clustered'
        if ($type -eq 'colStack' -or $type -eq 'barStack') { $grp = 'stacked' }
        if ($type -eq 'barStack') { $dir = 'bar' }
        [void]$o.Append('<c:barChart><c:barDir val="' + $dir + '"/><c:grouping val="' + $grp + '"/><c:varyColors val="0"/>')
    }
    $i = 0
    foreach ($s in $ch.Series) {
        [void]$o.Append('<c:ser><c:idx val="' + $i + '"/><c:order val="' + $i + '"/>')
        if ($s.NameRef) {
            [void]$o.Append('<c:tx><c:strRef><c:f>' + (XEsc $s.NameRef) + '</c:f>' + (Chart-CacheXml @($s.Name) $true '') + '</c:strRef></c:tx>')
        } else {
            [void]$o.Append('<c:tx><c:v>' + (XEsc $s.Name) + '</c:v></c:tx>')
        }
        $color = [string]$s.Color
        if ($type -eq 'line') {
            $dash = 'solid'
            if ($s.Dash) { $dash = [string]$s.Dash }
            $wd = 19050
            if ($s.Width) { $wd = [int]$s.Width }
            [void]$o.Append('<c:spPr><a:ln w="' + $wd + '" cap="rnd"><a:solidFill><a:srgbClr val="' + $color + '"/></a:solidFill><a:prstDash val="' + $dash + '"/><a:round/></a:ln></c:spPr>')
            [void]$o.Append('<c:marker><c:symbol val="none"/></c:marker>')
        } else {
            [void]$o.Append('<c:spPr><a:solidFill><a:srgbClr val="' + $color + '"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/>')
        }
        [void]$o.Append('<c:cat><c:strRef><c:f>' + (XEsc $ch.CatRef) + '</c:f>' + (Chart-CacheXml $ch.Cats $true '') + '</c:strRef></c:cat>')
        [void]$o.Append('<c:val><c:numRef><c:f>' + (XEsc $s.Ref) + '</c:f>' + (Chart-CacheXml $s.Values $false 'General') + '</c:numRef></c:val>')
        if ($type -eq 'line') { [void]$o.Append('<c:smooth val="0"/>') }
        [void]$o.Append('</c:ser>')
        $i++
    }
    if ($type -eq 'line') {
        [void]$o.Append('<c:marker val="1"/><c:axId val="500000001"/><c:axId val="500000002"/></c:lineChart>')
    } else {
        $ov = ''
        if ($type -eq 'colStack' -or $type -eq 'barStack') { $ov = '<c:overlap val="100"/>' }
        [void]$o.Append('<c:gapWidth val="60"/>' + $ov + '<c:axId val="500000001"/><c:axId val="500000002"/></c:barChart>')
    }
    $catPos = 'b'
    $valPos = 'l'
    if ($type -eq 'bar' -or $type -eq 'barStack') { $catPos = 'l'; $valPos = 'b' }
    $axLine = '<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></c:spPr>'
    [void]$o.Append('<c:catAx><c:axId val="500000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="' + $catPos + '"/>')
    if ($ch.XTitle) { [void]$o.Append((Chart-TitleXml $ch.XTitle 900 $script:CText)) }
    [void]$o.Append('<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>' + $axLine)
    [void]$o.Append((Chart-TextXml 800 $script:CText $false))
    [void]$o.Append('<c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>')
    # 項目（時刻）のラベルが重ならないよう間引く（折れ線は 6 個程度、縦棒は 8 個程度）
    $n = @($ch.Cats).Count
    $skip = 1
    if ($type -eq 'line' -and $n -gt 8) { $skip = [int][Math]::Ceiling($n / 6.0) }
    elseif ($type -eq 'col' -and $n -gt 12) { $skip = [int][Math]::Ceiling($n / 8.0) }
    if ($skip -gt 1) { [void]$o.Append('<c:tickLblSkip val="' + $skip + '"/><c:tickMarkSkip val="' + $skip + '"/>') }
    [void]$o.Append('<c:noMultiLvlLbl val="0"/></c:catAx>')
    $yfmt = '#,##0'
    if ($ch.YFmt) { $yfmt = [string]$ch.YFmt }
    [void]$o.Append('<c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/>')
    if ($null -ne $ch.YMin) { [void]$o.Append('<c:min val="' + ([double]$ch.YMin).ToString('R', $script:Inv) + '"/>') }
    [void]$o.Append('</c:scaling><c:delete val="0"/><c:axPos val="' + $valPos + '"/>')
    [void]$o.Append('<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E3E3E3"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>')
    if ($ch.YTitle) { [void]$o.Append((Chart-TitleXml $ch.YTitle 900 $script:CText)) }
    [void]$o.Append('<c:numFmt formatCode="' + (XEsc $yfmt) + '" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>')
    [void]$o.Append('<c:spPr><a:ln w="9525"><a:noFill/></a:ln></c:spPr>')
    [void]$o.Append((Chart-TextXml 800 $script:CText $false))
    [void]$o.Append('<c:crossAx val="500000001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>')
    [void]$o.Append('<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>')
    if (@($ch.Series).Count -gt 1 -or $ch.Legend) {
        [void]$o.Append('<c:legend><c:legendPos val="b"/><c:overlay val="0"/>' + (Chart-TextXml 800 $script:CText $false) + '</c:legend>')
    }
    [void]$o.Append('<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>')
    [void]$o.Append('<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>')
    [void]$o.Append((Chart-TextXml 900 $script:CText $false))
    [void]$o.Append('</c:chartSpace>')
    return $o.ToString()
}
function Add-Chart($sh, [int]$col1, [int]$row1, [int]$col2, [int]$row2, $spec) {
    # 位置はセル（1 始まり）: 左上 (col1,row1) ～ 右下 (col2,row2) の手前まで
    $spec.Anchor = @(($col1 - 1), ($row1 - 1), ($col2 - 1), ($row2 - 1))
    $sh.Charts.Add($spec)
    # 出力項目一覧の記録（タイトルにパーセンタイルなどの値が入るグラフは、Key に一覧での項目名を指定する）
    $key = [string]$spec.Title
    if ($spec.Key) { $key = [string]$spec.Key }
    Add-Item $sh 'グラフ' $key ([string]$spec.Title) $row1 $col1
}
# シート上のグラフの配置（左上・右下のセル）の XML
function Get-DrawingXml($sh, [int]$firstChartNo) {
    $o = New-Object System.Text.StringBuilder
    [void]$o.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$o.Append('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">')
    $i = 1
    foreach ($ch in $sh.Charts) {
        $a = $ch.Anchor
        [void]$o.Append('<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>' + $a[0] + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + $a[1] + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>')
        [void]$o.Append('<xdr:to><xdr:col>' + $a[2] + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + $a[3] + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>')
        [void]$o.Append('<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' + ($i + 1) + '" name="' + (XEsc ('グラフ ' + $i)) + '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>')
        [void]$o.Append('<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">')
        [void]$o.Append('<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId' + $i + '"/>')
        [void]$o.Append('</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>')
        $i++
    }
    [void]$o.Append('</xdr:wsDr>')
    return $o.ToString()
}

# ============================================================================= xlsx: ブックの保存（ZIP）
function Save-Book($book, [string]$path) {
    $styles = New-StyleTable
    $sst = New-Sst
    $parts = New-Object System.Collections.Generic.List[object]
    $ct = New-Object System.Text.StringBuilder
    [void]$ct.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$ct.Append('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">')
    [void]$ct.Append('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>')
    [void]$ct.Append('<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>')
    $chartNo = 1
    $drawNo = 1
    $n = $book.Sheets.Count
    $defNames = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $n; $i++) {
        $sh = $book.Sheets[$i]
        $hasDrawing = ($sh.Charts.Count -gt 0)
        $parts.Add(@(('xl/worksheets/sheet' + ($i + 1) + '.xml'), (Get-SheetXml $sh $sst $styles ($i + 1) ($i -eq 0) $hasDrawing)))
        [void]$ct.Append('<Override PartName="/xl/worksheets/sheet' + ($i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        if ($hasDrawing) {
            $parts.Add(@(('xl/worksheets/_rels/sheet' + ($i + 1) + '.xml.rels'),
                ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing' + $drawNo + '.xml"/></Relationships>')))
            $parts.Add(@(('xl/drawings/drawing' + $drawNo + '.xml'), (Get-DrawingXml $sh $chartNo)))
            [void]$ct.Append('<Override PartName="/xl/drawings/drawing' + $drawNo + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
            $rel = New-Object System.Text.StringBuilder
            [void]$rel.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
            $k = 1
            foreach ($chs in $sh.Charts) {
                [void]$rel.Append('<Relationship Id="rId' + $k + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart' + $chartNo + '.xml"/>')
                $parts.Add(@(('xl/charts/chart' + $chartNo + '.xml'), (Get-ChartXml $chs)))
                [void]$ct.Append('<Override PartName="/xl/charts/chart' + $chartNo + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>')
                $chartNo++
                $k++
            }
            [void]$rel.Append('</Relationships>')
            $parts.Add(@(('xl/drawings/_rels/drawing' + $drawNo + '.xml.rels'), $rel.ToString()))
            $drawNo++
        }
        if ($sh.PrintRows) {
            $defNames.Add('<definedName name="_xlnm.Print_Titles" localSheetId="' + $i + '">' + (XEsc ("'" + $sh.Name.Replace("'", "''") + "'!" + $sh.PrintRows)) + '</definedName>')
        }
        if ($sh.Filter) {
            $fr = $sh.Filter.Split(':')
            $abs = '$' + ([regex]::Replace($fr[0], '([A-Z]+)([0-9]+)', '$1$$$2')) + ':$' + ([regex]::Replace($fr[1], '([A-Z]+)([0-9]+)', '$1$$$2'))
            $defNames.Add('<definedName name="_xlnm._FilterDatabase" localSheetId="' + $i + '" hidden="1">' + (XEsc ("'" + $sh.Name.Replace("'", "''") + "'!" + $abs)) + '</definedName>')
        }
    }
    [void]$ct.Append('<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
    [void]$ct.Append('<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')
    [void]$ct.Append('<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>')
    [void]$ct.Append('<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>')
    [void]$ct.Append('</Types>')
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' + $sst.Refs + '" uniqueCount="' + $sst.Items.Count + '">')
    foreach ($s in $sst.Items) {
        $x = XEsc $s
        if ($x.Length -gt 0 -and ([char]::IsWhiteSpace($x[0]) -or [char]::IsWhiteSpace($x[$x.Length - 1]) -or $x.IndexOf("`n") -ge 0)) {
            [void]$sb.Append('<si><t xml:space="preserve">' + $x + '</t></si>')
        } else {
            [void]$sb.Append('<si><t>' + $x + '</t></si>')
        }
    }
    [void]$sb.Append('</sst>')
    $wb = New-Object System.Text.StringBuilder
    [void]$wb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n")
    [void]$wb.Append('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    [void]$wb.Append('<workbookPr/><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15600" activeTab="0"/></bookViews><sheets>')
    for ($i = 0; $i -lt $n; $i++) { [void]$wb.Append('<sheet name="' + (XEsc $book.Sheets[$i].Name) + '" sheetId="' + ($i + 1) + '" r:id="rId' + ($i + 1) + '"/>') }
    [void]$wb.Append('</sheets>')
    if ($defNames.Count -gt 0) { [void]$wb.Append('<definedNames>' + ($defNames -join '') + '</definedNames>') }
    [void]$wb.Append('<calcPr calcId="191029"/></workbook>')
    $wr = New-Object System.Text.StringBuilder
    [void]$wr.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
    for ($i = 0; $i -lt $n; $i++) {
        [void]$wr.Append('<Relationship Id="rId' + ($i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + ($i + 1) + '.xml"/>')
    }
    [void]$wr.Append('<Relationship Id="rId' + ($n + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
    [void]$wr.Append('<Relationship Id="rId' + ($n + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>')
    [void]$wr.Append('</Relationships>')
    $now = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', $script:Inv)
    $core = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" +
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
        'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
        '<dc:title>' + (XEsc $book.Title) + '</dc:title><dc:creator>' + (XEsc ($script:ToolName + ' ' + $script:Version)) + '</dc:creator>' +
        '<dcterms:created xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + $now + '</dcterms:modified></cp:coreProperties>'
    $app = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" +
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
        '<Application>Microsoft Excel</Application></Properties>'
    $rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>'
    $all = New-Object System.Collections.Generic.List[object]
    $all.Add(@('[Content_Types].xml', $ct.ToString()))
    $all.Add(@('_rels/.rels', $rels))
    $all.Add(@('docProps/app.xml', $app))
    $all.Add(@('docProps/core.xml', $core))
    $all.Add(@('xl/workbook.xml', $wb.ToString()))
    $all.Add(@('xl/_rels/workbook.xml.rels', $wr.ToString()))
    foreach ($p in $parts) { $all.Add($p) }
    $all.Add(@('xl/styles.xml', (Get-StylesXml $styles)))
    $all.Add(@('xl/sharedStrings.xml', $sb.ToString()))
    $ms = New-Object System.IO.MemoryStream
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($ms, [System.IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            $enc = New-Object System.Text.UTF8Encoding($false)
            foreach ($p in $all) {
                $entry = $zip.CreateEntry([string]$p[0], [System.IO.Compression.CompressionLevel]::Optimal)
                $st = $entry.Open()
                try {
                    $bytes = $enc.GetBytes([string]$p[1])
                    $st.Write($bytes, 0, $bytes.Length)
                } finally {
                    $st.Dispose()
                }
            }
        } finally {
            $zip.Dispose()
        }
        $data = $ms.ToArray()
    } finally {
        $ms.Dispose()
    }
    Write-BytesSafe $path $data
    return $data
}
function Write-BytesSafe([string]$path, [byte[]]$data) {
    # 同一フォルダ内の一時ファイルに書いてから置換する（既存ファイルの途中消失を防ぎ、ロック時は分かるエラーにする）
    $full = FullPath $path
    $dir = [System.IO.Path]::GetDirectoryName($full)
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { [void][System.IO.Directory]::CreateDirectory($dir) }
    $tmpDir = if ($dir) { $dir } else { '.' }
    $tmp = [System.IO.Path]::Combine($tmpDir, '.' + [System.IO.Path]::GetFileName($full) + '.' + [Guid]::NewGuid().ToString('N') + '.tmp')
    try {
        $fs = New-Object System.IO.FileStream($tmp, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        try {
            $fs.Write($data, 0, $data.Length)
            $fs.Flush($true)
        } finally {
            $fs.Dispose()
        }
        if ([System.IO.File]::Exists($full)) {
            try {
                [System.IO.File]::Replace($tmp, $full, [NullString]::Value)
            } catch [System.UnauthorizedAccessException] {
                # Windows では通常の書き込みが可能でも、置換時の権限のコピーだけが拒否されることがある。
                # 所有者・グループ・アクセス規則が既に同じ通常ファイルに限り、メタデータの再適用を省いて再試行する。
                if ($env:OS -ne 'Windows_NT' -or ([IO.File]::GetAttributes($full) -band
                    ([IO.FileAttributes]::ReadOnly -bor [IO.FileAttributes]::ReparsePoint -bor [IO.FileAttributes]::Encrypted))) { throw }
                $getAcl = {
                    param([string]$file)
                    $acl = if ($PSVersionTable.PSEdition -eq 'Desktop') { [IO.File]::GetAccessControl($file) }
                           else { [IO.FileSystemAclExtensions]::GetAccessControl([IO.FileInfo]$file) }
                    return $acl.GetSecurityDescriptorSddlForm([System.Security.AccessControl.AccessControlSections]::All)
                }
                $destAcl = & $getAcl $full
                if (-not $destAcl -or $destAcl -cne (& $getAcl $tmp)) { throw }
                [System.IO.File]::Replace($tmp, $full, [NullString]::Value, $true)
            } catch [System.PlatformNotSupportedException] {
                $bak = $full + '.bak_' + [Guid]::NewGuid().ToString('N')
                [System.IO.File]::Move($full, $bak)
                try {
                    [System.IO.File]::Move($tmp, $full)
                    Remove-Item -LiteralPath $bak -Force -ErrorAction SilentlyContinue
                } catch {
                    if (-not [System.IO.File]::Exists($full) -and [System.IO.File]::Exists($bak)) {
                        try { [System.IO.File]::Move($bak, $full) } catch { }
                    }
                    throw
                }
            }
        } else {
            [System.IO.File]::Move($tmp, $full)
        }
    } catch {
        if ([System.IO.File]::Exists($tmp)) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
        throw (New-ToolError ('ファイルに書き込めません（Excel などで開いている場合は閉じてください）: ' + $full + ' / ' + $_.Exception.Message))
    }
}
function Write-Base64File([string]$xlsxPath, [byte[]]$data) {
    # GitHub のコピーボタンでコピー → 貼り付けた文字列から復元できるよう、改行なしの 1 行で出力する
    $dir = [System.IO.Path]::GetDirectoryName((FullPath $xlsxPath))
    $name = [System.IO.Path]::GetFileNameWithoutExtension($xlsxPath) + '_base64.txt'
    $out = Join-Path $dir $name
    $b64 = [Convert]::ToBase64String($data)
    Write-BytesSafe $out ([System.Text.Encoding]::ASCII.GetBytes($b64))
    return $out
}

# ============================================================================= 入力: 結果フォルダのファイルの判別
function New-FileEntry([string]$kind, [string]$path, [string]$use) {
    $fi = Get-Item -LiteralPath $path
    return @{ Kind = $kind; Path = $fi.FullName; Name = $fi.Name; Size = [long]$fi.Length; Time = $fi.LastWriteTime; Use = $use; Rows = $null }
}
# 候補の表示・ファイル形式の判別・実際の読み込みで同じ行を先頭として扱う。
function Read-FirstContentLine([System.IO.StreamReader]$reader) {
    while ($null -ne ($line = $reader.ReadLine())) {
        $line = $line.TrimStart([char]0xFEFF)
        if (-not [string]::IsNullOrWhiteSpace($line)) { return $line }
    }
    return $null
}
# 空行を除いた先頭行が JTL の見出し、または XML の宣言・ルート要素か
function Test-JtlHeader([string]$path) {
    try {
        $sr = New-Object System.IO.StreamReader($path, (New-Object System.Text.UTF8Encoding($false)), $true)
        try { $h = Read-FirstContentLine $sr } finally { $sr.Dispose() }
        if ($null -eq $h) { return $false }
        $t = $h.TrimStart()
        return ($t.IndexOf('elapsed') -ge 0 -and $t.IndexOf('timeStamp') -ge 0) -or $t.StartsWith('<?xml') -or $t.StartsWith('<testResults')
    } catch { return $false }
}
function Test-ResultSampleFile($file) {
    return ($file.Extension -eq '.jtl' -or $file.Name -eq 'api_result.log' -or
        ($file.Extension -eq '.csv' -and $file.Name -notlike 'perf_*' -and (Test-JtlHeader $file.FullName)))
}
# JTL 1 行目から区切り文字を引用符対応で判別する（引用フィールド内のカンマや数字での誤検出を防ぐ）
function Get-JtlDelimiter([string]$head) {
    $dlm = [char]','
    $best = 0
    foreach ($cand in @([char]',', [char]"`t", [char]';', [char]'|')) {
        $fields = Split-CsvQuoted $head $cand
        if ($null -eq $fields) { continue }
        $hasTs = $false; $hasEl = $false
        for ($fi = 0; $fi -lt $fields.Length; $fi++) {
            $nm = $fields[$fi].Trim().Trim('"')
            if ($nm -eq 'timeStamp') { $hasTs = $true }
            elseif ($nm -eq 'elapsed') { $hasEl = $true }
        }
        if ($hasTs -and $hasEl) { return $cand }
        if ($fields.Length -ge 3) {
            $f0 = $fields[0].Trim().Trim('"')
            $f1 = $fields[1].Trim().Trim('"')
            if ($f1 -match '^\d+$' -and ($f0 -match '^\d+$' -or $f0 -match '^\d{4}[-/]\d{1,2}[-/]\d{1,2}[ T]\d{2}:\d{2}')) {
                return $cand
            }
        }
        if ($fields.Length -gt $best) { $best = $fields.Length; $dlm = $cand }
    }
    return $dlm
}
# フォルダ指定・JTL の直接指定・選択ダイアログで、集計する実行と付随ファイルをそろえる。
function Select-ResultFiles($files, $inp, [string]$explicitJtl = '') {
    $byName = @{}
    foreach ($f in $files) {
        if (-not $byName.ContainsKey($f.Name)) { $byName[$f.Name] = $f.FullName }
    }
    $inp.JtlAll = $byName['result_all.jtl']
    $inp.Jtl = $explicitJtl
    if (-not $inp.Jtl -and -not $inp.ExplicitApiLog) {
        $inp.Jtl = $byName['result.jtl']
        if (-not $inp.Jtl) {
            foreach ($f in $files) {
                if ($f.Name -match '^perf_summary_(.+)\.csv$') {
                    $inp.Jtl = $byName[('result_' + $Matches[1] + '.jtl')]
                    if ($inp.Jtl) { break }
                }
            }
        }
        if (-not $inp.Jtl) {
            foreach ($f in $files) {
                if ($f.Extension -eq '.jtl' -and $f.Name -ne 'result_all.jtl') { $inp.Jtl = $f.FullName; break }
            }
        }
        if (-not $inp.Jtl) {
            foreach ($f in $files) {
                if ($f.Extension -eq '.csv' -and $f.Name -notlike 'perf_*' -and (Test-JtlHeader $f.FullName)) { $inp.Jtl = $f.FullName; break }
            }
        }
        if (-not $inp.Jtl) { $inp.Jtl = $inp.JtlAll }
    }

    $ambiguous = $false
    $jtlName = [System.IO.Path]::GetFileNameWithoutExtension([string]$inp.Jtl)
    if ($jtlName -ne 'result_all' -and $jtlName -match '^result_(.+)$') {
        $inp.RunId = $Matches[1]
    } elseif ($inp.Jtl) {
        # 旧来のファイル名に対しては、付随ファイルの RUN ID を一意に決められる場合に限って関連付ける。
        $namedJtls = @($files | Where-Object { $_.Name -match '^result_(?!all\.jtl$).+\.jtl$' })
        if ($namedJtls.Count -gt 0) {
            $ambiguous = $true
        } else {
            $ids = @{}
            foreach ($f in $files) {
                if ($f.Name -match '^perf_(?:summary|minutely|windows)_(.+)\.csv$' -or $f.Name -match '^perf_(?:plan|report_cmds)_(.+)\.txt$') { $ids[$Matches[1]] = $true }
            }
            if ($ids.Count -eq 1) { $inp.RunId = @($ids.Keys)[0] }
            elseif ($ids.Count -gt 1) { $ambiguous = $true }
        }
    }
    $rid = $inp.RunId
    if ($rid) {
        $inp.Summary = $byName[('perf_summary_' + $rid + '.csv')]
        $inp.Minutely = $byName[('perf_minutely_' + $rid + '.csv')]
        $inp.Windows = $byName[('perf_windows_' + $rid + '.csv')]
        $inp.Plan = $byName[('perf_plan_' + $rid + '.txt')]
        $inp.Cmds = $byName[('perf_report_cmds_' + $rid + '.txt')]
    } else {
        $leaf = [System.IO.Path]::GetFileName($inp.Dir)
        $inp.RunId = if ($leaf) { $leaf } else { 'root' }
    }
    $inp.Log = $byName[('jmeter_' + $inp.RunId + '.log')]
    if (-not $inp.Log) { $inp.Log = $byName['jmeter.log'] }
    if (-not $inp.Log -and -not $rid -and -not $ambiguous) {
        foreach ($f in $files) {
            if ($f.Name -like 'jmeter*.log') { $inp.Log = $f.FullName; break }
        }
    }
    $inp.ApiLog = if ($inp.ExplicitApiLog) { $inp.ExplicitApiLog } else { $byName['api_result.log'] }
    $inp.ErrXml = $byName['error_detail.xml']
}

# 結果フォルダの中のファイルを種類（JTL・ログ・perf の集計 CSV・HTML レポートの統計など）ごとに判別する
function Find-Inputs([string]$inputPath) {
    # フォルダ名の末尾の \ や /（Tab キーの補完で付く）は除く。付いたままだと RUN ID（フォルダ名）が空になり、
    # 既定のレポート名が JMeter_Report_.xlsx になる。"...\" と指定したときに .bat 経由で末尾に残る " も除く
    $unquoted = $inputPath.Trim().TrimEnd('"')
    $trimmed = $unquoted.TrimEnd('\', '/')
    if ($trimmed -match '^[A-Za-z]:$') { $inputPath = $trimmed + '\' }
    elseif ($trimmed) { $inputPath = $trimmed }
    else { $inputPath = $unquoted }
    $full = FullPath $inputPath
    if (-not (Test-Path -LiteralPath $full)) { throw (New-ToolError ('入力が見つかりません: ' + $inputPath)) }
    $inp = @{ Dir = $null; Jtl = $null; Log = $null; Stats = $null; ApiLog = $null; ErrXml = $null; Summary = $null; Minutely = $null
        Windows = $null; Plan = $null; Cmds = $null; RunId = ''; Files = New-Object System.Collections.Generic.List[object]; SubReports = New-Object System.Collections.Generic.List[string]
        JtlAll = $null; Notes = New-Object System.Collections.Generic.List[string] }
    $explicitJtl = $null
    if (Test-Path -LiteralPath $full -PathType Leaf) {
        $inp.Dir = [System.IO.Path]::GetDirectoryName($full)
        if ([System.IO.Path]::GetFileName($full) -ieq 'api_result.log') {
            $inp.ExplicitApiLog = $full
        } else {
            $explicitJtl = $full
        }
    } else {
        $inp.Dir = $full
        # 結果ファイルが無いフォルダ（results\ など）は、結果ファイルのある最も新しいサブフォルダを使う
        $has = Get-ChildItem -LiteralPath $full -File -ErrorAction SilentlyContinue |
            Where-Object { Test-ResultSampleFile $_ } | Select-Object -First 1
        if (-not $has) {
            $sub = @(Get-ChildItem -LiteralPath $full -Directory -ErrorAction SilentlyContinue | Where-Object {
                    $null -ne (Get-ChildItem -LiteralPath $_.FullName -File -ErrorAction SilentlyContinue |
                        Where-Object { Test-ResultSampleFile $_ } | Select-Object -First 1)
                } | Sort-Object LastWriteTime -Descending | Select-Object -First 1)
            if ($sub.Count -gt 0) {
                $inp.Dir = $sub[0].FullName
                Write-Info ('結果ファイルのある最も新しいフォルダを使います: ' + $inp.Dir)
            }
        }
    }
    $files = @(Get-ChildItem -LiteralPath $inp.Dir -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)
    Select-ResultFiles $files $inp $explicitJtl
    # HTML レポート（statistics.json）: report\ / report_all\ を優先。report_S1_EVAL_ALL などは区間別のレポート
    $dirs = @(Get-ChildItem -LiteralPath $inp.Dir -Directory -ErrorAction SilentlyContinue)
    foreach ($dn in @('report', 'report_all')) {
        $p = Join-Path (Join-Path $inp.Dir $dn) 'statistics.json'
        if (-not $inp.Stats -and (Test-Path -LiteralPath $p)) { $inp.Stats = $p }
    }
    foreach ($dd in $dirs) {
        $p = Join-Path $dd.FullName 'statistics.json'
        if ((Test-Path -LiteralPath $p) -and $p -ne $inp.Stats) {
            if (-not $inp.Stats -and $dd.Name -notlike 'report_S*') { $inp.Stats = $p } else { $inp.SubReports.Add($p) }
        }
    }
    # 入力ファイルの一覧（試験情報シート）
    foreach ($f in $files) {
        $kind = ''
        $use = '使用'
        $p = $f.FullName
        if ($p -eq $inp.Jtl) { $kind = 'JTL（全リクエストの結果）' }
        elseif ($f.Extension -eq '.jtl' -and $f.Name -eq 'result_all.jtl') { $kind = 'JTL（JTL出力 全件のリスナー）'; $use = '未使用（集計の重複を避けるため）' }
        elseif ($f.Extension -eq '.jtl') { $kind = 'JTL'; $use = '未使用（別の JTL を集計）' }
        elseif ($p -eq $inp.Log) { $kind = 'JMeter ログ' }
        elseif ($f.Name -like 'jmeter*.log') {
            $kind = 'JMeter ログ'
            $use = if ($inp.Log) { '未使用（別のログを使用）' } else { '未使用（別の RUN_ID）' }
        }
        elseif ($p -eq $inp.ApiLog) { $kind = '結果ログ（standard 構成）' }
        elseif ($p -eq $inp.ErrXml) { $kind = 'エラー詳細（XML）' }
        elseif ($p -eq $inp.Summary) { $kind = '集計 CSV（perf 構成）' }
        elseif ($p -eq $inp.Minutely) { $kind = '1 分値 CSV（perf 構成）' }
        elseif ($p -eq $inp.Windows) { $kind = '区間時刻表 CSV（perf 構成）' }
        elseif ($p -eq $inp.Plan) { $kind = '実行計画（perf 構成）' }
        elseif ($p -eq $inp.Cmds) { $kind = '区間別レポート作成コマンド（perf 構成）' }
        elseif ($f.Name -like 'perf_status_*' -or $f.Name -like 'perf_steady_*' -or $f.Name -like 'perf_stop_*') { $kind = '制御・状態ファイル（perf_manual 構成）'; $use = '未使用（参考）' }
        elseif ($f.Name -like 'perf_*') { $kind = 'perf 構成のファイル'; $use = '未使用（別の RUN_ID）' }
        elseif ($f.Name -like 'debug_requests_*.txt') { $kind = 'デバッグログ（perf 構成）'; $use = '未使用（参考）' }
        elseif ($f.Name -like 'run_summary_*.txt') { $kind = '実行サマリー（perf 構成）'; $use = '未使用（参考）' }
        elseif ($f.Extension -eq '.xlsx' -or $f.Name -like '*_base64.txt' -or $f.Name -like '*.tmp*') { continue }
        else { $kind = 'その他'; $use = '未使用' }
        $inp.Files.Add((New-FileEntry $kind $p $use))
    }
    if ($explicitJtl -and -not ($inp.Files | Where-Object { $_.Path -eq $explicitJtl })) { $inp.Files.Insert(0, (New-FileEntry 'JTL（全リクエストの結果）' $explicitJtl '使用')) }
    if ($inp.Stats) { $inp.Files.Add((New-FileEntry 'HTML レポートの統計（statistics.json）' $inp.Stats '使用（件数・エラー件数の照合）')) }
    foreach ($p in $inp.SubReports) { $inp.Files.Add((New-FileEntry '区間別 HTML レポートの統計' $p '参考（一覧のみ）')) }
    return $inp
}

# ============================================================================= 入力: jmeter.log
function Get-LogAdvice([string]$level, [string]$msg) {
    # よく出るメッセージの意味と影響（ログ分析シートの「説明・影響」）
    if ($msg -match 'OutOfMemoryError') { return @('重大', 'JMeter（負荷をかける側）のメモリ不足です。結果が欠けている可能性があります。ヒープ（HEAP）を増やすか、リスナーを減らして再実行してください。') }
    if ($msg -match 'PERF \[入力エラー\]') { return @('重大', 'perf 構成の入力値（プロパティ）に誤りがあり、API を送信せずに停止しました。メッセージの項目を修正してください。') }
    if ($msg -match 'Uncaught exception') { return @('重大', 'JMeter 内部で予期しない例外が発生しました。直後の行のスタックトレースを確認してください。') }
    if ($msg -match 'BindException|Address already in use|Too many open files') { return @('重大', '負荷をかける側のポート・ファイルの上限に達しています（接続を使い切っている）。KeepAlive の設定や OS の上限を確認してください。') }
    if ($msg -match 'PERF \[警告\]') { return @('警告', 'perf 構成の入力値に関する警告です。意図した設定か確認してください。') }
    if ($msg -match '^\[API NG\]') { return @('情報', '失敗したリクエストを結果ログ出力が記録したものです（詳細はエラー分析シート）。') }
    if ($msg -match 'Existing CookieManager .* superseded') { return @('情報', 'JMX にクッキー管理が複数あり、内側の要素が優先されています。通常は結果に影響しません。') }
    if ($msg -match 'Existing HeaderManager|merged with') { return @('情報', 'ヘッダ管理が複数あり、結合して使われています。通常は結果に影響しません。') }
    if ($msg -match 'Problem in JSR223 script|ScriptException|groovy\.lang\.') { return @('警告', 'JSR223（Groovy）スクリプトでエラーが発生しました。スクリプトの処理（変数の設定など）が行われていない可能性があります。') }
    if ($msg -match 'Error generating the report|ReportGenerator') { return @('警告', 'HTML レポートの作成でエラーが発生しました。JTL から jmeter -g で作り直せます。') }
    if ($msg -match 'Stopping the test|stopTest|Shutdown|Interrupting') { return @('警告', 'テストが停止操作または停止条件により終了しています。予定どおりの終了か確認してください。') }
    if ($msg -match 'Could not find|FileNotFound|No such file') { return @('警告', 'ファイルが見つかりません（データファイル・トークンのファイルなど）。パスと配置を確認してください。') }
    if ($msg -match 'ログイン応答の解析に失敗|解析に失敗') { return @('注意', 'スクリプトで応答の解析に失敗しています（エラー応答を受け取った場合など）。') }
    if ($level -eq 'ERROR' -or $level -eq 'FATAL') { return @('警告', 'JMeter がエラーを記録しています。メッセージの内容を確認してください。') }
    return @('注意', 'JMeter が警告を記録しています。必要に応じて内容を確認してください。')
}
# jmeter.log を読み、実行環境・WARN / ERROR（同じ内容はまとめる）・summariser の行・PERF の行を取り出す
function Read-JMeterLog([string]$path) {
    $text = Read-AllText $path
    $log = @{ Path = $path; Version = ''; Java = ''; Os = ''; MaxMem = $null; Cpu = ''; Encoding = ''; Jmx = ''; Host = ''
        Props = New-Object System.Collections.Specialized.OrderedDictionary; PropFiles = New-Object System.Collections.Generic.List[string]
        Levels = [ordered]@{ ERROR = 0; WARN = 0; INFO = 0; DEBUG = 0 }; Groups = New-Object System.Collections.Generic.List[object]
        Summ = New-Object System.Collections.Generic.List[object]; SummTotal = $null; Perf = New-Object System.Collections.Generic.List[string]
        ThreadGroups = New-Object System.Collections.Generic.List[object]; First = $null; Last = $null; Started = $null; EndOfTest = $null
        ApiNg = 0; TestEnd = ''; Fatal = New-Object System.Collections.Generic.List[string]; Lines = 0; Stopped = $false }
    $gmap = @{}
    # ロガー名は空白を含むことがある（JSR223 要素: o.a.j.e.J.[任意] API03 後処理 (JSR223 PostProcessor)）
    $rx = New-Object System.Text.RegularExpressions.Regex '^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}),(\d{3}) (TRACE|DEBUG|INFO|WARN|ERROR|FATAL) (.+?): (.*)$'
    $rxSum = New-Object System.Text.RegularExpressions.Regex '^\S+ ([+=])\s+(\d+) in (\d+):(\d+):(\d+) =\s*([\d.]+)/s Avg:\s*(\d+) Min:\s*(\d+) Max:\s*(\d+) Err:\s*(\d+) \(([\d.]+)%\)(?: Active: (\d+) Started: (\d+) Finished: (\d+))?'
    $cur = $null
    $curIsPerf = $false
    $cont = 0
    foreach ($raw in $text.Split([char]10)) {
        $line = $raw.TrimEnd([char]13)
        $log.Lines++
        $m = $rx.Match($line)
        if (-not $m.Success) {
            if ($line.Length -eq 0) { continue }
            if ($curIsPerf) { $log.Perf.Add($line.TrimEnd()) }
            if ($null -ne $cur) {
                if ($cont -lt 3) {
                    if (-not $cur.Detail) { $cur.Detail = OneLine $line 300 }
                    $cont++
                }
                if ($line -match 'OutOfMemoryError') { $log.Fatal.Add('OutOfMemoryError（JMeter のメモリ不足）') }
            }
            continue
        }
        $cur = $null
        $curIsPerf = $false
        $cont = 0
        $t = [datetime]::ParseExact($m.Groups[1].Value + '.' + $m.Groups[2].Value, 'yyyy-MM-dd HH:mm:ss.fff', $script:Inv)
        if ($null -eq $log.First) { $log.First = $t }
        $log.Last = $t
        $lvl = $m.Groups[3].Value
        $lg = $m.Groups[4].Value
        $msg = $m.Groups[5].Value
        if ($log.Levels.Contains($lvl)) { $log.Levels[$lvl] = [int]$log.Levels[$lvl] + 1 } else { $log.Levels[$lvl] = 1 }
        if ($lg -eq 'o.a.j.JMeter') {
            if ($msg -match '^Version (\S+)') { $log.Version = $Matches[1] }
            elseif ($msg -match '^java\.version=(.*)$') { $log.Java = $Matches[1] }
            elseif ($msg -match '^os\.name=(.*)$') { $log.Os = $Matches[1] }
            elseif ($msg -match '^Max memory\s*=\s*(\d+)') { $log.MaxMem = [double]$Matches[1] }
            elseif ($msg -match '^Available Processors\s*=\s*(\d+)') { $log.Cpu = $Matches[1] }
            elseif ($msg -match '^file\.encoding=(.*)$') { $log.Encoding = $Matches[1] }
            elseif ($msg -match '^IP: (\S+) Name: (\S+)') { $log.Host = $Matches[2] }
            elseif ($msg -match '^Setting (?:JMeter|Global) property: ([^=]+)=(.*)$') { $log.Props[$Matches[1]] = $Matches[2] }
            elseif ($msg -match '^Loading additional properties from: (.*)$') { $log.PropFiles.Add($Matches[1].Trim()) }
        }
        if ($msg.StartsWith('Loading file: ')) { $log.Jmx = $msg.Substring(14).Trim() }
        elseif ($msg -match '^Starting (\d+) threads for group (.*)\.$') { $log.ThreadGroups.Add(@{ Name = $Matches[2]; Threads = [int]$Matches[1]; Ramp = $null; Time = $t }) }
        elseif ($msg -match '^Starting thread group\.\.\. number=\d+ threads=\d+ ramp-up=(\d+)') { if ($log.ThreadGroups.Count -gt 0) { $log.ThreadGroups[$log.ThreadGroups.Count - 1].Ramp = [int]$Matches[1] } }
        elseif ($msg.StartsWith('All thread groups have been started')) { $log.Started = $t }
        elseif ($msg.StartsWith('Notifying test listeners of end of test')) { $log.EndOfTest = $t }
        # 停止操作・停止条件による終了。JMeter 5.6.3 のログ: shutdown.sh / shutdown.cmd =「Command: Shutdown received from …」、
        # stoptest.sh / stoptest.cmd =「Command: StopTestNow received from …」、エラー時の動作のテスト停止 =「Shutdown Test detected by thread」、
        # 即時停止 =「Stop Test Now detected by thread」。予定どおりの終了（持続時間の終わり）は「Stopping because end time detected by thread」のため含めない
        elseif ($msg -match '^Command: (Shutdown|StopTestNow) received|(Shutdown Test|Stop Test Now|Stop Test) detected by thread|Stopping the test|Shutdown hook|stopTest|Interrupting all threads') { $log.Stopped = $true }
        if ($lg -like '*Summariser') {
            $sm = $rxSum.Match($msg)
            if ($sm.Success) {
                $row = @{ Time = $t; Kind = $sm.Groups[1].Value; N = [long]$sm.Groups[2].Value
                    Sec = [int]$sm.Groups[3].Value * 3600 + [int]$sm.Groups[4].Value * 60 + [int]$sm.Groups[5].Value
                    Tps = [double]::Parse($sm.Groups[6].Value, $script:Inv); Avg = [double]$sm.Groups[7].Value; Min = [double]$sm.Groups[8].Value
                    Max = [double]$sm.Groups[9].Value; Err = [long]$sm.Groups[10].Value; ErrPct = [double]::Parse($sm.Groups[11].Value, $script:Inv)
                    Active = $null; Started = $null; Finished = $null }
                if ($sm.Groups[12].Success) { $row.Active = [int]$sm.Groups[12].Value; $row.Started = [int]$sm.Groups[13].Value; $row.Finished = [int]$sm.Groups[14].Value }
                if ($row.Kind -eq '+') { $log.Summ.Add($row) } else { $log.SummTotal = $row }
            }
        }
        if ($msg.IndexOf('PERF') -ge 0) {
            $log.Perf.Add(('[' + $t.ToString('HH:mm:ss', $script:Inv) + '] ' + $msg).TrimEnd())
            $curIsPerf = $true
        }
        if ($msg.StartsWith('==== テスト終了')) { $log.TestEnd = $msg }
        if ($lvl -eq 'WARN' -or $lvl -eq 'ERROR' -or $lvl -eq 'FATAL') {
            if ($msg.StartsWith('[API NG]')) { $log.ApiNg++ }
            $norm = [regex]::Replace((OneLine $msg 400), '\d+', '#')
            if ($norm.Length -gt 140) { $norm = $norm.Substring(0, 140) }
            $gk = $lvl + '|' + $lg + '|' + $norm
            if (-not $gmap.ContainsKey($gk)) {
                $adv = Get-LogAdvice $lvl $msg
                $g = @{ Level = $lvl; Logger = $lg; Msg = (OneLine $msg 300); Count = 0; First = $t; Last = $t; Detail = ''; Sev = $adv[0]; Advice = $adv[1] }
                $gmap[$gk] = $g
                $log.Groups.Add($g)
            }
            $g = $gmap[$gk]
            $g.Count++
            $g.Last = $t
            $cur = $g
            if ($msg -match 'OutOfMemoryError') { $log.Fatal.Add('OutOfMemoryError（JMeter のメモリ不足）') }
            if ($msg -match 'PERF \[入力エラー\]') { $log.Fatal.Add((OneLine $msg 200)) }
            if ($msg -match 'Uncaught exception') { $log.Fatal.Add('Uncaught exception（JMeter 内部の例外）') }
            if ($msg -match 'BindException|Address already in use|Too many open files') { $log.Fatal.Add((OneLine $msg 200)) }
        }
    }
    return $log
}

# ============================================================================= 入力: 集計データ（JTL などから作る共通の形式）
function New-Data {
    $D = @{
        Source = ''; Format = ''; N = 0; Bad = 0; SourceCount = 1; UsedApiLog = $false
        Ts = New-Object 'System.Collections.Generic.List[long]'; El = New-Object 'System.Collections.Generic.List[int]'
        Ok = New-Object 'System.Collections.Generic.List[bool]'; Li = New-Object 'System.Collections.Generic.List[int]'
        At = New-Object 'System.Collections.Generic.List[int]'; By = New-Object 'System.Collections.Generic.List[long]'
        Sb = New-Object 'System.Collections.Generic.List[long]'; Lt = New-Object 'System.Collections.Generic.List[int]'
        Cn = New-Object 'System.Collections.Generic.List[int]'; St = New-Object 'System.Collections.Generic.List[int]'
        Ph = New-Object 'System.Collections.Generic.List[int]'; Src = New-Object 'System.Collections.Generic.List[int]'
        Labels = New-Object System.Collections.Generic.List[string]; LabelIx = New-Object 'System.Collections.Generic.Dictionary[string,int]'
        LInfo = New-Object System.Collections.Generic.List[object]
        LN = New-Object 'System.Collections.Generic.List[long]'; LErr = New-Object 'System.Collections.Generic.List[long]'
        LSum = New-Object 'System.Collections.Generic.List[double]'
        LMin = New-Object 'System.Collections.Generic.List[int]'; LMax = New-Object 'System.Collections.Generic.List[int]'
        LBy = New-Object 'System.Collections.Generic.List[double]'; LSb = New-Object 'System.Collections.Generic.List[double]'
        LLt = New-Object 'System.Collections.Generic.List[double]'; LCn = New-Object 'System.Collections.Generic.List[double]'
        LCnPos = New-Object 'System.Collections.Generic.List[long]'; LFirst = New-Object 'System.Collections.Generic.List[long]'
        LLast = New-Object 'System.Collections.Generic.List[long]'; LApS = New-Object 'System.Collections.Generic.List[long]'
        LApT = New-Object 'System.Collections.Generic.List[long]'; LCodes = New-Object System.Collections.Generic.List[object]
        Has = @{ Latency = $false; Connect = $false; Threads = $false; GrpThreads = $false; Sent = $false; Bytes = $false; Url = $false; Perf = $false; Success = $true }
        Errors = New-Object 'System.Collections.Generic.Dictionary[string,object]'; ErrSamples = New-Object System.Collections.Generic.List[object]
        Codes = New-Object 'System.Collections.Generic.Dictionary[string,long]'
        TgIx = New-Object 'System.Collections.Generic.Dictionary[string,int]'; TgNames = New-Object System.Collections.Generic.List[string]
        TgMax = New-Object 'System.Collections.Generic.List[int]'; TgN = New-Object 'System.Collections.Generic.List[long]'
        TgSrcMax = @{}
        TnIx = New-Object 'System.Collections.Generic.Dictionary[string,int]'
        # スレッド（1 件ごとのスレッドの番号・スレッドの番号 → スレッドグループの番号・送信元（ZIP）ごとのスレッド名 → 番号）。
        # スレッドごとの再接続・遅延の間隔（周期・スパイク分析）に使う。複数 ZIP のマージでは、同じスレッド名でもサーバごとに別のスレッド
        Th = New-Object 'System.Collections.Generic.List[int]'; ThTg = New-Object 'System.Collections.Generic.List[int]'
        ThMaps = New-Object 'System.Collections.Generic.Dictionary[int,object]'
        ApdexT = 500; ApdexF = 1500; MaxErrSamples = 200
    }
    return $D
}
$script:PhaseNames = @('', 'RAMP', 'SETTLE', 'EVAL', 'TRANS', 'END', 'OTHER')
$script:PhaseJa = @{ 'RAMP' = '立ち上がり（RAMP）'; 'SETTLE' = '安定待ち（SETTLE）'; 'EVAL' = '評価区間（EVAL）'; 'TRANS' = '段階間の増加（TRANS）'; 'END' = '終了後（END）'; 'OTHER' = 'その他' }
# ラベル（API）を追加し、ラベルごとの集計値を 0 で初期化する。戻り値はラベルの番号
function Add-Label($D, [string]$lb) {
    $li = $D.Labels.Count
    $D.Labels.Add($lb)
    $D.LabelIx[$lb] = $li
    $D.LInfo.Add(@{ Url = ''; Thread = ''; Api = ''; Cont = ''; Cat = ''; NonHttp = $false })
    foreach ($k in @('LN', 'LErr', 'LCnPos', 'LApS', 'LApT', 'LLast')) { $D[$k].Add(0) }
    $D.LFirst.Add([long]::MaxValue)
    foreach ($k in @('LSum', 'LBy', 'LSb', 'LLt', 'LCn')) { $D[$k].Add(0.0) }
    $D.LMin.Add([int]::MaxValue)
    $D.LMax.Add(0)
    $D.LCodes.Add((New-Object 'System.Collections.Generic.Dictionary[string,long]'))
    return $li
}
# スレッド名（「スレッドグループ名 1-1」）→ スレッドグループの番号（初めての名前は追加する）
function Get-TgIndex($D, [string]$tn) {
    $g = $tn
    $m = [regex]::Match($tn, '^(.*) \d+-\d+$')
    if ($m.Success) { $g = $m.Groups[1].Value }
    $gi = 0
    if (-not $D.TgIx.TryGetValue($g, [ref]$gi)) {
        $gi = $D.TgNames.Count
        $D.TgIx[$g] = $gi
        $D.TgNames.Add($g)
        $D.TgMax.Add(0)
        $D.TgN.Add(0)
    }
    $D.TnIx[$tn] = $gi
    return $gi
}
# 送信元（複数 ZIP のマージでは ZIP ごと。通常は 0）のスレッド名 → スレッドの番号の表（大文字・小文字を区別する Hashtable。
# 添字で引くため、PowerShell 7 で遅いメソッドの呼び出し（TryGetValue）を 1 件ごとに行わない）
function Get-ThreadMap($D, [int]$srcId) {
    $m = $null
    if (-not $D.ThMaps.TryGetValue($srcId, [ref]$m)) {
        $m = [System.Collections.Hashtable]::new([System.StringComparer]::Ordinal)
        $D.ThMaps[$srcId] = $m
    }
    return , $m
}
# 配列にためた JTL の列の値（先頭の $n 件）を、集計データの列（List）にまとめて追加する。
# $bufs の順: Ts, El, Ok, Li, At, By, Sb, Lt, Cn, Src, St, Ph, Th
function Add-JtlChunk($D, $bufs, [int]$n) {
    $lists = @($D.Ts, $D.El, $D.Ok, $D.Li, $D.At, $D.By, $D.Sb, $D.Lt, $D.Cn, $D.Src, $D.St, $D.Ph, $D.Th)
    for ($k = 0; $k -lt $lists.Count; $k++) {
        $a = $bufs[$k]
        if ($n -lt $a.Length) {
            $t = [System.Array]::CreateInstance($a.GetType().GetElementType(), $n)
            [System.Array]::Copy($a, $t, $n)
            $a = $t
        }
        $lists[$k].AddRange($a)
    }
}
# 初めてのスレッド名を登録し、スレッドの番号を返す（スレッドグループの番号も登録する）
function Add-Thread($D, $map, [string]$tn) {
    $ti = $D.ThTg.Count
    $map[$tn] = $ti
    $D.ThTg.Add((Get-TgIndex $D $tn))
    return $ti
}
# エラーの分類（エラー分析シートの「分類」）
$script:ErrClasses = [ordered]@{
    'E5XX' = 'HTTP 5xx（サーバエラー）'; 'E4XX' = 'HTTP 4xx（リクエストエラー）'; 'E3XX' = 'HTTP 3xx（リダイレクト）'
    'EASR' = '検証エラー（応答内容）'; 'EDUR' = '応答時間超過（検証）'; 'ETMO' = 'タイムアウト'; 'ECON' = '接続エラー'
    'ENET' = '名前解決・TLS エラー'; 'EOTH' = 'その他'
}
# エラーを分類する（HTTP 5xx / 4xx / 3xx・検証エラー・応答時間超過・タイムアウト・接続エラー・名前解決 / TLS・その他）
function Get-ErrorClass([string]$code, [string]$msg, [string]$fm) {
    $all = $code + ' ' + $msg + ' ' + $fm
    if ($code -match '^[0-9]{3}$') {
        $c = [int]$code
        if ($c -ge 500) { return 'E5XX' }
        if ($c -ge 400) { return 'E4XX' }
        if ($c -ge 300 -and -not $fm) { return 'E3XX' }
        if ($fm -match 'lasted too long') { return 'EDUR' }
        if ($c -ge 300) { return 'E3XX' }
        if ($fm) { return 'EASR' }
        return 'EOTH'
    }
    if ($all -match 'SocketTimeoutException|timed out|ConnectTimeout|TimeoutException') { return 'ETMO' }
    if ($all -match 'ConnectException|Connection refused|NoHttpResponseException|failed to respond|Connection reset|SocketException|Broken pipe|BindException|NoRouteToHost|ConnectionClosed|Connection closed') { return 'ECON' }
    if ($all -match 'UnknownHostException|SSL|TLS|Certificate|handshake') { return 'ENET' }
    # 応答を受け取る前の例外（応答コード =「Non HTTP response code: 例外の名前」）は、検証の失敗メッセージがあっても応答内容の
    # 検証エラーではない（perf 構成の共通_応答コード検証は、応答の無い結果を含む 2xx 以外のすべてに失敗のメッセージを付ける）
    if ($code -match '^Non HTTP response code') { return 'EOTH' }
    if ($fm -match 'lasted too long') { return 'EDUR' }
    if ($fm) { return 'EASR' }
    return 'EOTH'
}
# エラー 1 件を種類ごと（分類 + 応答コード + メッセージ。数字は # に置き換えてまとめる）に集計し、例として先頭の数件を残す
function Add-ErrorSample($D, [int]$li, [long]$ts, [int]$el, [string]$code, [string]$msg, [string]$fm, [string]$tn, [string]$url) {
    $cls = Get-ErrorClass $code $msg $fm
    $fm1 = OneLine $fm 400
    $basis = $fm1
    if (-not $basis) { $basis = OneLine $msg 200 }
    $norm = [regex]::Replace($basis, '[0-9][0-9,.]*', '#')
    if ($norm.Length -gt 120) { $norm = $norm.Substring(0, 120) }
    $key = $cls + [char]1 + $code + [char]1 + $norm
    $g = $null
    if (-not $D.Errors.TryGetValue($key, [ref]$g)) {
        $g = @{ Cls = $cls; Code = $code; Msg = (OneLine $msg 200); Fm = $fm1; Count = 0; First = $ts; Last = $ts; ByLabel = New-Object 'System.Collections.Generic.Dictionary[int,long]' }
        $D.Errors[$key] = $g
    }
    $g.Count++
    if ($ts -lt $g.First) { $g.First = $ts }
    if ($ts -gt $g.Last) { $g.Last = $ts }
    $c = 0
    if ($g.ByLabel.TryGetValue($li, [ref]$c)) { $g.ByLabel[$li] = $c + 1 } else { $g.ByLabel[$li] = 1 }
    if ($D.ErrSamples.Count -lt $D.MaxErrSamples) {
        $D.ErrSamples.Add(@{ Ts = $ts; Li = $li; El = $el; Code = $code; Msg = (OneLine $msg 200); Fm = $fm1; Thread = $tn; Url = $url; Cls = $cls })
    }
}
# 1 件追加（XML の JTL・結果ログから読む場合。CSV の JTL は Read-JtlCsv の中で同じ処理を行う）
function Add-Sample($D, [long]$ts, [int]$el, [string]$lb, [bool]$ok, [string]$code, [string]$msg, [string]$fm, [string]$tn, [int]$gt, [int]$at,
    [long]$by, [long]$sb, [int]$lt, [int]$cn, [string]$url, $nonHttp = $null, [int]$srcId = 0) {
    $li = 0
    if (-not $D.LabelIx.TryGetValue($lb, [ref]$li)) {
        $li = Add-Label $D $lb
        $D.LInfo[$li].Url = $url
        $D.LInfo[$li].Thread = $tn
        if ($null -ne $nonHttp) { $D.LInfo[$li].NonHttp = [bool]$nonHttp } else { $D.LInfo[$li].NonHttp = (-not $url -or $url -eq 'null') }
    }
    $D.Ts.Add($ts); $D.El.Add($el); $D.Ok.Add($ok); $D.Li.Add($li); $D.At.Add($at); $D.By.Add($by); $D.Sb.Add($sb); $D.Lt.Add($lt); $D.Cn.Add($cn)
    $D.St.Add(0); $D.Ph.Add(0); $D.Src.Add($srcId)
    $D.LN[$li] += 1; $D.LSum[$li] += $el
    if ($el -lt $D.LMin[$li]) { $D.LMin[$li] = $el }
    if ($el -gt $D.LMax[$li]) { $D.LMax[$li] = $el }
    $D.LBy[$li] += $by; $D.LSb[$li] += $sb; $D.LLt[$li] += $lt; $D.LCn[$li] += $cn
    if ($cn -gt 0) { $D.LCnPos[$li] += 1 }
    if ($ts -lt $D.LFirst[$li]) { $D.LFirst[$li] = $ts }
    if (($ts + $el) -gt $D.LLast[$li]) { $D.LLast[$li] = $ts + $el }
    if (-not $ok) { $D.LErr[$li] += 1; Add-ErrorSample $D $li $ts $el $code $msg $fm $tn $url }
    elseif ($el -le $D.ApdexT) { $D.LApS[$li] += 1 }
    elseif ($el -le $D.ApdexF) { $D.LApT[$li] += 1 }
    $cd = $D.LCodes[$li]
    $c = 0
    if ($cd.TryGetValue($code, [ref]$c)) { $cd[$code] = $c + 1 } else { $cd[$code] = 1 }
    if ($D.Codes.TryGetValue($code, [ref]$c)) { $D.Codes[$code] = $c + 1 } else { $D.Codes[$code] = 1 }
    $ti = -1
    if ($tn) {
        $thMap = Get-ThreadMap $D $srcId
        $ti0 = $thMap[$tn]
        if ($null -eq $ti0) { $ti = Add-Thread $D $thMap $tn } else { $ti = [int]$ti0 }
        $gi = $D.ThTg[$ti]
        $D.TgN[$gi] += 1
        if ($gt -gt $D.TgMax[$gi]) { $D.TgMax[$gi] = $gt }
        $tgm = $D.TgSrcMax[$srcId]
        if ($null -eq $tgm) { $tgm = @{}; $D.TgSrcMax[$srcId] = $tgm }
        $prevM = $tgm[$gi]
        if ($null -eq $prevM -or $gt -gt [int]$prevM) { $tgm[$gi] = $gt }
    }
    $D.Th.Add($ti)
    $D.N++
}
# JTL の日時（timeStamp が数値でない形式）→ エポックミリ秒
function ParseJtlTime([string]$s) {
    $dt = [datetime]::MinValue
    foreach ($fmt in @('yyyy/MM/dd HH:mm:ss.fff', 'yyyy-MM-dd HH:mm:ss.fff', 'yyyy/MM/dd HH:mm:ss', 'yyyy-MM-dd HH:mm:ss', "yyyy-MM-dd'T'HH:mm:ss.fff", 'MM/dd/yyyy HH:mm:ss')) {
        if ([datetime]::TryParseExact($s, $fmt, $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) { return (ToEpoch $dt) }
    }
    if ([datetime]::TryParse($s, $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) { return (ToEpoch $dt) }
    throw 'timestamp'
}

# 取得していない測定値を 0 として平均・合計しない。空の入力は対象外とする。
function Update-SampleFields($D, [long]$previousCount, $fields) {
    if ($D.N -le $previousCount) { return }
    foreach ($name in @('Latency', 'Connect', 'Threads', 'GrpThreads', 'Bytes', 'Sent')) {
        $D.Has[$name] = ($previousCount -eq 0 -or $D.Has[$name]) -and [bool]$fields[$name]
    }
}

# ---- JTL（CSV）。100 万行で数十秒程度（引用符・改行を含むフィールドにも対応）
function Read-JtlCsv([string]$path, $D, [int]$srcId = 0) {
    $enc = Get-TextEncoding $path 4194304
    $sr = New-Object System.IO.StreamReader($path, $enc, $true, 1048576)
    try {
        $head = Read-FirstContentLine $sr
        if ($null -eq $head) { return }
        # ※ PowerShell の変数名は大文字・小文字を区別しないため、$D（集計データ）と別の名前を使う
        $dlm = Get-JtlDelimiter $head
        $cols = Split-CsvQuoted $head $dlm
        if ($null -eq $cols) { $cols = $head.Split($dlm) }
        $ix = @{}
        for ($k = 0; $k -lt $cols.Length; $k++) { $nm = $cols[$k].Trim().Trim('"'); if (-not $ix.ContainsKey($nm)) { $ix[$nm] = $k } }
        $pending = $null
        if (-not ($ix.ContainsKey('timeStamp') -and $ix.ContainsKey('elapsed'))) {
            # 見出し行が無い JTL（print_field_names=false）。JMeter の既定順。
            # 先頭 13 列（timeStamp ～ allThreads）は URL の有無で変わらない。
            # 14 列目は URL が無ければ Latency（非負整数）。非整数（URL・相対パス・null 等）なら URL あり。
            # 14 列目が空で曖昧な場合のみ、17 列以上かつ 15 列目が整数または空のとき URL ありとみなす。
            # 実在しない列にインデックスを振ると、短い行が「列不足」で全件除外される。
            $withUrl = @('timeStamp', 'elapsed', 'label', 'responseCode', 'responseMessage', 'threadName', 'dataType', 'success', 'failureMessage', 'bytes', 'sentBytes', 'grpThreads', 'allThreads', 'URL', 'Latency', 'IdleTime', 'Connect')
            $noUrl = @('timeStamp', 'elapsed', 'label', 'responseCode', 'responseMessage', 'threadName', 'dataType', 'success', 'failureMessage', 'bytes', 'sentBytes', 'grpThreads', 'allThreads', 'Latency', 'IdleTime', 'Connect')
            $c13 = if ($cols.Length -gt 13) { $cols[13].Trim() } else { '' }
            $c14 = if ($cols.Length -gt 14) { $cols[14].Trim() } else { '' }
            $hasUrl = $cols.Length -gt 13 -and (
                ($c13.Length -gt 0 -and $c13 -notmatch '^\d+$') -or
                ($cols.Length -ge 17 -and $c13 -eq '' -and ($c14 -eq '' -or $c14 -match '^\d+$'))
            )
            $def = if ($hasUrl) { $withUrl } else { $noUrl }
            $ix = @{}
            $nMap = [Math]::Min($def.Length, $cols.Length)
            for ($k = 0; $k -lt $nMap; $k++) { $ix[$def[$k]] = $k }
            $pending = $head
        }
        $gx = { param([string]$nm) if ($ix.ContainsKey($nm)) { return [int]$ix[$nm] }; return -1 }
        $iTs = & $gx 'timeStamp'; $iEl = & $gx 'elapsed'; $iLb = & $gx 'label'; $iRc = & $gx 'responseCode'; $iRm = & $gx 'responseMessage'
        $iTn = & $gx 'threadName'; $iOk = & $gx 'success'; $iFm = & $gx 'failureMessage'; $iBy = & $gx 'bytes'; $iSb = & $gx 'sentBytes'
        $iGt = & $gx 'grpThreads'; $iAt = & $gx 'allThreads'; $iUrl = & $gx 'URL'; $iLt = & $gx 'Latency'; $iCn = & $gx 'Connect'
        $iApi = & $gx 'API_ID'; $iCont = & $gx 'CONTAINER'; $iCat = & $gx 'CATEGORY'; $iStg = & $gx 'STAGE_NO'; $iPh = & $gx 'PHASE'
        if ($iLb -lt 0) { throw (New-ToolError ('JTL に label 列がありません: ' + $path)) }
        $D.Has.Url = $D.Has.Url -or ($iUrl -ge 0); $D.Has.Perf = $D.Has.Perf -or ($iStg -ge 0 -and $iPh -ge 0); $D.Has.Success = $D.Has.Success -and ($iOk -ge 0)
        # 途中で書き込みが止まった行（宣言された必須・数値列が足りない行）は読み込まない
        $minCols = 1
        foreach ($ix0 in @($iTs, $iEl, $iLb, $iOk, $iRc, $iBy, $iSb, $iAt, $iGt, $iLt, $iCn)) { if ($ix0 + 1 -gt $minCols) { $minCols = $ix0 + 1 } }
        $phMap = @{ 'RAMP' = 1; 'SETTLE' = 2; 'EVAL' = 3; 'TRANS' = 4; 'END' = 5 }
        $stgMap = @{}
        $LN = $D.LN; $LErr = $D.LErr; $LSum = $D.LSum; $LMin = $D.LMin; $LMax = $D.LMax; $LBy = $D.LBy; $LSb = $D.LSb
        $LLt = $D.LLt; $LCn = $D.LCn; $LCnPos = $D.LCnPos; $LFirst = $D.LFirst; $LLast = $D.LLast; $LApS = $D.LApS; $LApT = $D.LApT
        $LCodes = $D.LCodes; $Codes = $D.Codes; $TgN = $D.TgN; $TgMax = $D.TgMax
        $srcTgMax = $D.TgSrcMax[$srcId]
        if ($null -eq $srcTgMax) { $srcTgMax = @{}; $D.TgSrcMax[$srcId] = $srcTgMax }
        $ThTg = $D.ThTg
        $thMap = Get-ThreadMap $D $srcId
        $ti = -1
        # 1 件ごとの .NET のメソッドの呼び出し（List.Add・Dictionary.TryGetValue・IndexOf など）は、PowerShell 7 では 1 回に数～数十マイクロ秒
        # かかる（5.1 の 5～15 倍）。行ごとの処理は配列・ハッシュテーブルの添字だけで行う（結果は 1 件ずつ追加する場合と同じ）:
        #   列の値 → 65,536 件ずつ配列にためて List に AddRange ／ ラベル・スレッド → 名前の表（Hashtable・大文字小文字を区別）
        #   応答コードの件数 → ラベルごとの表に数え、最後に Dictionary へ（初めて出た順に）まとめる
        $chunkN = 65536
        $bTs = New-Object long[] $chunkN; $bEl = New-Object int[] $chunkN; $bOk = New-Object bool[] $chunkN; $bLi = New-Object int[] $chunkN; $bAt = New-Object int[] $chunkN
        $bBy = New-Object long[] $chunkN; $bSb = New-Object long[] $chunkN; $bLt = New-Object int[] $chunkN; $bCn = New-Object int[] $chunkN; $bSrc = New-Object int[] $chunkN
        $bSt = New-Object int[] $chunkN; $bPh = New-Object int[] $chunkN; $bTh = New-Object int[] $chunkN
        $bn = 0
        $lbH = [System.Collections.Hashtable]::new([System.StringComparer]::Ordinal)
        $cdH = New-Object System.Collections.Generic.List[object]
        $cdOrd = New-Object System.Collections.Generic.List[object]
        for ($k = 0; $k -lt $D.Labels.Count; $k++) {
            $lbH[$D.Labels[$k]] = $k
            $cdH.Add([System.Collections.Hashtable]::new([System.StringComparer]::Ordinal))
            $cdOrd.Add((New-Object System.Collections.Generic.List[string]))
        }
        $apT = [int]$D.ApdexT; $apF = [long]$D.ApdexF
        $ts = 0L
        $lastLb = $null
        $li = -1
        $rows = 0
        $bad = 0
        $gi = 0
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        while ($true) {
            if ($null -ne $pending) { $line = $pending; $pending = $null } else { $line = $sr.ReadLine() }
            if ($null -eq $line) { break }
            if ([string]::IsNullOrWhiteSpace($line)) { continue }
            if ($line -clike '*"*') {
                $f = Split-CsvQuoted $line $dlm
                $guard = 0
                while ($null -eq $f -and $guard -lt 5000) {
                    $next = $sr.ReadLine()
                    if ($null -eq $next) { break }
                    $line = $line + "`n" + $next
                    $f = Split-CsvQuoted $line $dlm
                    $guard++
                }
                if ($null -eq $f) { $bad++; continue }
            } else {
                $f = $line.Split($dlm)
            }
            if ($f.Length -lt $minCols) { $bad++; continue }
            try {
                # 連結した JTL ではエポックミリ秒と文字列形式の日時が混在することがある。
                if (-not [long]::TryParse($f[$iTs], [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$ts)) {
                    $ts = ParseJtlTime $f[$iTs]
                }
                $el = [int]::Parse($f[$iEl], $script:Inv)
                if ($ts -lt 0 -or $el -lt 0 -or $ts -gt ($script:MaxEpochMs - $el)) { $bad++; continue }
                # キャストだけでは空欄が 0、小数が丸めた整数になる。列がある場合は整数表記と範囲を検証する。
                if ($iBy -ge 0) { $by = [long]::Parse($f[$iBy], $script:Inv) } else { $by = 0L }
                if ($iSb -ge 0) { $sb = [long]::Parse($f[$iSb], $script:Inv) } else { $sb = 0L }
                if ($iAt -ge 0) { $at = [int]::Parse($f[$iAt], $script:Inv) } else { $at = 0 }
                if ($iGt -ge 0) { $gt = [int]::Parse($f[$iGt], $script:Inv) } else { $gt = 0 }
                if ($iLt -ge 0) { $lt = [int]::Parse($f[$iLt], $script:Inv) } else { $lt = 0 }
                if ($iCn -ge 0) { $cn = [int]::Parse($f[$iCn], $script:Inv) } else { $cn = 0 }
                if ($by -lt 0 -or $sb -lt 0 -or $at -lt 0 -or $gt -lt 0 -or $lt -lt 0 -or $cn -lt 0) { $bad++; continue }
            } catch {
                $bad++
                continue
            }
            $lb = $f[$iLb]
            if ($iRc -ge 0) { $rc = $f[$iRc] } else { $rc = '' }
            if ($iOk -ge 0) { $ok = ($f[$iOk] -eq 'true') } else { $ok = ($rc -cmatch '^[23][0-9][0-9]$') }
            if ($lb -cne $lastLb) {
                $li0 = $lbH[$lb]
                if ($null -eq $li0) {
                    $li = Add-Label $D $lb
                    $lbH[$lb] = $li
                    $cdH.Add([System.Collections.Hashtable]::new([System.StringComparer]::Ordinal))
                    $cdOrd.Add((New-Object System.Collections.Generic.List[string]))
                    $info = $D.LInfo[$li]
                    if ($iUrl -ge 0 -and $f.Length -gt $iUrl) { $info.Url = $f[$iUrl] }
                    if ($iTn -ge 0 -and $f.Length -gt $iTn) { $info.Thread = $f[$iTn] }
                    if ($iApi -ge 0 -and $f.Length -gt $iApi) { $info.Api = $f[$iApi] }
                    if ($iCont -ge 0 -and $f.Length -gt $iCont) { $info.Cont = $f[$iCont] }
                    if ($iCat -ge 0 -and $f.Length -gt $iCat) { $info.Cat = $f[$iCat] }
                    if ($iUrl -ge 0) { $info.NonHttp = (-not $info.Url -or $info.Url -eq 'null') }
                } else {
                    $li = [int]$li0
                }
                $lastLb = $lb
            }
            # ステージ・区間（perf 構成の列）。ステージの番号の文字列は種類が少ないため、変換した値を表で覚える
            $sv = 0; $pv = 0
            if ($iStg -ge 0 -and $iPh -ge 0 -and $f.Length -gt $iStg -and $f.Length -gt $iPh) {
                $sk0 = $f[$iStg]
                $sv0 = $stgMap[$sk0]
                if ($null -eq $sv0) {
                    $sv0 = 0
                    [void][int]::TryParse($sk0, [ref]$sv0)
                    if ($sv0 -lt 0 -or $sv0 -gt 10000) { $sv0 = 0 }
                    $stgMap[$sk0] = $sv0
                }
                $sv = [int]$sv0
                $pv = $phMap[$f[$iPh]]
                if ($null -eq $pv) { $pv = 6 }
            }
            # スレッド名（列が無い・行が短い場合は '' でスレッドは -1）。スレッドの集計とエラーの例の両方が、ここで読んだ値を使う。
            # 行の長さを確かめずに読むと、見出しで threadName を後ろの列に指定した JTL の短い行が、名前の無いスレッドグループ（空の行）として
            # 数えられる（.NET の string の引数に $null は '' で渡るため）
            $tn = ''
            $ti = -1
            if ($iTn -ge 0 -and $f.Length -gt $iTn) {
                $tn = $f[$iTn]
                if ($tn -ne '') {
                    $ti0 = $thMap[$tn]
                    if ($null -eq $ti0) { $ti = Add-Thread $D $thMap $tn } else { $ti = [int]$ti0 }
                    $gi = $ThTg[$ti]
                    $TgN[$gi] += 1
                    if ($gt -gt $TgMax[$gi]) { $TgMax[$gi] = $gt }
                    $pm0 = $srcTgMax[$gi]
                    if ($null -eq $pm0 -or $gt -gt [int]$pm0) { $srcTgMax[$gi] = $gt }
                }
            }
            $bTs[$bn] = $ts; $bEl[$bn] = $el; $bOk[$bn] = $ok; $bLi[$bn] = $li; $bAt[$bn] = $at; $bBy[$bn] = $by; $bSb[$bn] = $sb; $bLt[$bn] = $lt; $bCn[$bn] = $cn
            $bSrc[$bn] = $srcId; $bSt[$bn] = $sv; $bPh[$bn] = $pv; $bTh[$bn] = $ti
            $bn++
            if ($bn -eq $chunkN) {
                Add-JtlChunk $D @($bTs, $bEl, $bOk, $bLi, $bAt, $bBy, $bSb, $bLt, $bCn, $bSrc, $bSt, $bPh, $bTh) $bn
                $bn = 0
            }
            $LN[$li] += 1
            $LSum[$li] += $el
            if ($el -lt $LMin[$li]) { $LMin[$li] = $el }
            if ($el -gt $LMax[$li]) { $LMax[$li] = $el }
            $LBy[$li] += $by
            $LSb[$li] += $sb
            $LLt[$li] += $lt
            $LCn[$li] += $cn
            if ($cn -gt 0) { $LCnPos[$li] += 1 }
            if ($ts -lt $LFirst[$li]) { $LFirst[$li] = $ts }
            if (($ts + $el) -gt $LLast[$li]) { $LLast[$li] = $ts + $el }
            if (-not $ok) {
                $LErr[$li] += 1
                $fm = ''
                if ($iFm -ge 0 -and $f.Length -gt $iFm) { $fm = $f[$iFm] }
                $rm = ''
                if ($iRm -ge 0 -and $f.Length -gt $iRm) { $rm = $f[$iRm] }
                $url = ''
                if ($iUrl -ge 0 -and $f.Length -gt $iUrl) { $url = $f[$iUrl] }
                Add-ErrorSample $D $li $ts $el $rc $rm $fm $tn $url
            } elseif ($el -le $apT) {
                $LApS[$li] += 1
            } elseif ($el -le $apF) {
                $LApT[$li] += 1
            }
            # 応答コードの件数（ラベルごと。初めて出た応答コードは順番を覚える）
            $ch = $cdH[$li]
            $cv = $ch[$rc]
            if ($null -eq $cv) { $ch[$rc] = 1L; $cdOrd[$li].Add($rc) } else { $ch[$rc] = $cv + 1L }
            $rows++
            if (($rows % 250000) -eq 0) { Write-Info ([string]::Format($script:Inv, 'JTL 読み込み中: {0:N0} 件（{1:N0} 秒）', $rows, $sw.Elapsed.TotalSeconds)) }
        }
        if ($bn -gt 0) { Add-JtlChunk $D @($bTs, $bEl, $bOk, $bLi, $bAt, $bBy, $bSb, $bLt, $bCn, $bSrc, $bSt, $bPh, $bTh) $bn }
        # この JTL の応答コードの件数を、ラベルごとの Dictionary に（初めて出た順に）加える
        for ($k = 0; $k -lt $cdOrd.Count; $k++) {
            $ord = $cdOrd[$k]
            if ($ord.Count -eq 0) { continue }
            $cd = $LCodes[$k]
            $ch = $cdH[$k]
            foreach ($c in $ord) { $v = 0L; if ($cd.TryGetValue($c, [ref]$v)) { $cd[$c] = $v + [long]$ch[$c] } else { $cd[$c] = [long]$ch[$c] } }
        }
        $Codes.Clear()
        foreach ($k in $LCodes) { foreach ($c in $k.Keys) { $v = 0L; if ($Codes.TryGetValue($c, [ref]$v)) { $Codes[$c] = $v + $k[$c] } else { $Codes[$c] = $k[$c] } } }
        $previousCount = $D.N
        $D.N += $rows
        Update-SampleFields $D $previousCount @{
            Latency = ($iLt -ge 0); Connect = ($iCn -ge 0); Threads = ($iAt -ge 0)
            GrpThreads = ($iGt -ge 0); Sent = ($iSb -ge 0); Bytes = ($iBy -ge 0)
        }
        $D.Bad += $bad
        if (-not $D.Format) { $D.Format = 'CSV' } elseif ($D.Format -notlike '*CSV*') { $D.Format += ' / CSV' }
    } finally {
        $sr.Dispose()
    }
}

# ---- XML（JTL を XML で保存した場合・error_detail.xml）
function Read-SampleXml([string]$path, $D, [int]$maxDetail, [int]$srcId = 0) {
    $res = @{ Count = 0; Details = New-Object System.Collections.Generic.List[object]; Truncated = $false }
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.CheckCharacters = $false
    $settings.IgnoreWhitespace = $true
    $previousCount = $D.N
    $hasLt = $true; $hasCn = $true; $hasAt = $true; $hasGt = $true; $hasSb = $true; $hasBy = $true; $hasUrl = $false
    $xr = [System.Xml.XmlReader]::Create($path, $settings)
    try {
        $more = $xr.Read()
        while ($more) {
            if ($xr.NodeType -eq [System.Xml.XmlNodeType]::Element -and $xr.Depth -eq 1 -and ($xr.LocalName -eq 'httpSample' -or $xr.LocalName -eq 'sample')) {
                $isNonHttp = ($xr.LocalName -ne 'httpSample')
                $a = @{}
                foreach ($nm in @('t', 'lt', 'ct', 'ts', 's', 'lb', 'rc', 'rm', 'tn', 'by', 'sby', 'ng', 'na')) { $a[$nm] = $xr.GetAttribute($nm) }
                $ts = 0L
                if (-not [long]::TryParse([string]$a.ts, [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$ts)) {
                    try { $ts = ParseJtlTime ([string]$a.ts) } catch { $ts = -1L }
                }
                if ($null -eq $D -and ($ts -lt 0 -or $ts -gt $script:MaxEpochMs)) { $ts = -1L }
                $el = 0
                $hasElapsed = [int]::TryParse([string]$a.t, [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$el)
                if ($null -ne $D) {
                    # 属性の省略は認める。値がある場合の条件は CSV の数値列とそろえる。
                    $by = 0L; $sb = 0L; $lt = 0; $cn = 0; $ng = 0; $na = 0
                    $valid = ($hasElapsed -and $ts -ge 0 -and $el -ge 0 -and $ts -le ($script:MaxEpochMs - $el) -and
                        ($null -eq $a.by -or ([long]::TryParse($a.by, [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$by) -and $by -ge 0)) -and
                        ($null -eq $a.sby -or ([long]::TryParse($a.sby, [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$sb) -and $sb -ge 0)) -and
                        ($null -eq $a.lt -or ([int]::TryParse($a.lt, [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$lt) -and $lt -ge 0)) -and
                        ($null -eq $a.ct -or ([int]::TryParse($a.ct, [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$cn) -and $cn -ge 0)) -and
                        ($null -eq $a.ng -or ([int]::TryParse($a.ng, [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$ng) -and $ng -ge 0)) -and
                        ($null -eq $a.na -or ([int]::TryParse($a.na, [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$na) -and $na -ge 0)))
                }
                if ($null -ne $D -and -not $valid) {
                    $D.Bad++
                    $xr.Skip()
                    $more = -not $xr.EOF
                    continue
                }
                if ($null -eq $a.lt) { $hasLt = $false }
                if ($null -eq $a.ct) { $hasCn = $false }
                if ($null -eq $a.na) { $hasAt = $false }
                if ($null -eq $a.ng) { $hasGt = $false }
                if ($null -eq $a.sby) { $hasSb = $false }
                if ($null -eq $a.by) { $hasBy = $false }
                $res.Count++
                $ok = ([string]$a.s -eq 'true')
                $want = ($res.Details.Count -lt $maxDetail) -or ($null -ne $D -and -not $ok)
                if ($want) {
                    $doc = New-Object System.Xml.XmlDocument
                    $subXr = $xr.ReadSubtree()
                    try { $doc.Load($subXr) } finally { $subXr.Dispose() }
                    $root = $doc.DocumentElement
                    $fm = New-Object System.Collections.Generic.List[string]
                    foreach ($ar in $root.SelectNodes('assertionResult')) {
                        $isF = ($ar.SelectSingleNode('failure') -and $ar.SelectSingleNode('failure').InnerText -eq 'true') -or ($ar.SelectSingleNode('error') -and $ar.SelectSingleNode('error').InnerText -eq 'true')
                        if ($isF) {
                            $nmN = $ar.SelectSingleNode('name')
                            $fmN = $ar.SelectSingleNode('failureMessage')
                            $t1 = ''
                            if ($nmN) { $t1 = $nmN.InnerText }
                            $t2 = ''
                            if ($fmN) { $t2 = $fmN.InnerText }
                            $fm.Add((OneLine ($t1 + ': ' + $t2) 400))
                        }
                    }
                    $get = { param($n) $x = $root.SelectSingleNode($n); if ($x) { return $x.InnerText }; return '' }
                    $url = & $get 'java.net.URL'
                    if ($url) { $hasUrl = $true }
                    if ($res.Details.Count -lt $maxDetail) {
                        $res.Details.Add(@{ Ts = $ts; El = $el; Ok = $ok; Label = [string]$a.lb; Code = [string]$a.rc; Msg = [string]$a.rm; Thread = [string]$a.tn
                                Url = $url; Method = (& $get 'method'); Query = (OneLine (& $get 'queryString') 600); ReqHeader = (OneLine (& $get 'requestHeader') 600)
                                Sampler = (OneLine (& $get 'samplerData') 600); Response = (OneLine (& $get 'responseData') 600); RespHeader = (OneLine (& $get 'responseHeader') 300)
                                Assertions = ($fm -join ' / ') })
                    }
                    if ($null -ne $D) {
                        Add-Sample $D $ts $el ([string]$a.lb) $ok ([string]$a.rc) ([string]$a.rm) ($fm -join ' / ') ([string]$a.tn) $ng $na $by $sb $lt $cn $url $isNonHttp $srcId
                    }
                    $more = $xr.Read()
                } else {
                    if ($null -ne $D) {
                        Add-Sample $D $ts $el ([string]$a.lb) $ok ([string]$a.rc) ([string]$a.rm) '' ([string]$a.tn) $ng $na $by $sb $lt $cn '' $isNonHttp $srcId
                    }
                    $xr.Skip()
                    $more = -not $xr.EOF
                }
                continue
            }
            $more = $xr.Read()
        }
    } catch [System.Xml.XmlException] {
        # 強制終了などで </testResults> が無い場合は、読めたところまでを使う
        $res.Truncated = $true
    } finally {
        $xr.Dispose()
    }
    if ($null -ne $D) {
        if (-not $D.Format) { $D.Format = 'XML' } elseif ($D.Format -notlike '*XML*') { $D.Format += ' / XML' }
        Update-SampleFields $D $previousCount @{
            Latency = $hasLt; Connect = $hasCn; Threads = $hasAt; GrpThreads = $hasGt; Sent = $hasSb; Bytes = $hasBy
        }
        $D.Has.Url = $D.Has.Url -or $hasUrl
    }
    return $res
}

# ---- 結果ログ（api_result.log。standard 構成の「結果ログ出力」）
function Read-ApiResultLog([string]$path, $D, [int]$maxDetail, [int]$srcId = 0) {
    $res = @{ Total = 0; Ok = 0; Ng = 0; Details = New-Object System.Collections.Generic.List[object]; EndLine = '' }
    $previousCount = $D.N
    $enc = Get-TextEncoding $path
    $sr = New-Object System.IO.StreamReader($path, $enc, $true, 1048576)
    try {
        [void](Read-FirstContentLine $sr)
        $last = $null
        while ($null -ne ($line = $sr.ReadLine())) {
            if ($line.Length -eq 0) { continue }
            if ($line.StartsWith('# ')) { $last = $null; $res.EndLine = $line.Substring(2); continue }
            if ($line.StartsWith("`t[REQUEST] ")) { if ($last) { $last.Request = OneLine ($line.Substring(11).Replace('\n', ' ')) 600 }; continue }
            if ($line.StartsWith("`t[RESPONSE] ")) { if ($last) { $last.Response = OneLine ($line.Substring(12).Replace('\n', ' ')) 600 }; continue }
            # 途中で切れた行のリクエスト・応答を、直前のエラーに結び付けない。
            $last = $null
            $f = $line.Split([char]9)
            if ($f.Length -lt 8) {
                if ($null -ne $D) { $D.Bad++ }
                continue
            }
            $ok = ($f[1] -eq 'OK')
            if ($null -ne $D -or (-not $ok -and $res.Details.Count -lt $maxDetail)) {
                $dt = [DateTimeOffset]::MinValue
                $ts = -1L
                if ([DateTimeOffset]::TryParseExact($f[0], 'yyyy-MM-dd HH:mm:ss.fff', $script:Inv, [System.Globalization.DateTimeStyles]::AssumeLocal, [ref]$dt)) { $ts = $dt.ToUnixTimeMilliseconds() }
                $el = 0
                $hasElapsed = [int]::TryParse($f[3], [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$el)
                if ($null -ne $D -and (-not $hasElapsed -or $ts -lt 0 -or $el -lt 0 -or $ts -gt ($script:MaxEpochMs - $el))) { $D.Bad++; continue }
                $by = 0L
                if ($null -ne $D -and (-not [long]::TryParse($f[4], [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$by) -or $by -lt 0)) { $D.Bad++; continue }
                $msg = ''
                if ($f.Length -gt 8) { $msg = $f[8] }
                if (-not $ok -and $res.Details.Count -lt $maxDetail) {
                    $last = @{ Ts = $ts; El = $el; Ok = $false; Label = $f[5]; Code = $f[2]; Msg = $msg; Thread = $f[7]; Url = $f[6]; Method = ''; Query = ''
                        ReqHeader = ''; Sampler = ''; Request = ''; Response = ''; RespHeader = ''; Assertions = (OneLine $msg 400) }
                    $res.Details.Add($last)
                }
                if ($null -ne $D) {
                    # メッセージ = 応答メッセージ / 検証名: 検証メッセージ / …（結果ログ出力の形式）
                    $fm = ''
                    $rm = $msg
                    $p = $msg.IndexOf(' / ')
                    if ($p -ge 0) { $rm = $msg.Substring(0, $p); if (-not $ok) { $fm = $msg.Substring($p + 3) } }
                    $url = ''
                    $sp = $f[6].IndexOf(' ')
                    if ($sp -ge 0) { $url = $f[6].Substring($sp + 1) }
                    Add-Sample $D $ts $el $f[5] $ok $f[2] $rm $fm $f[7] 0 0 $by 0 0 0 $url $null $srcId
                }
            }
            $res.Total++
            if ($ok) { $res.Ok++ } else { $res.Ng++ }
        }
    } finally {
        $sr.Dispose()
    }
    if ($null -ne $D) {
        if (-not $D.Format) { $D.Format = '結果ログ' } elseif ($D.Format -notlike '*結果ログ*') { $D.Format += ' / 結果ログ' }
        Update-SampleFields $D $previousCount @{ Bytes = $true }
        $D.Has.Url = $true; $D.UsedApiLog = $true
    }
    return $res
}

# ---- HTML レポートの statistics.json
function Read-Statistics([string]$path) {
    $json = (Read-AllText $path) | ConvertFrom-Json
    $map = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    foreach ($p in $json.PSObject.Properties) {
        $v = $p.Value
        $map[$p.Name] = @{ N = [long]$v.sampleCount; Err = [long]$v.errorCount; Mean = [double]$v.meanResTime; Median = [double]$v.medianResTime
            P1 = [double]$v.pct1ResTime; P2 = [double]$v.pct2ResTime; P3 = [double]$v.pct3ResTime; Max = [double]$v.maxResTime; Tps = [double]$v.throughput }
    }
    return $map
}

# ---- perf 構成の実行計画（perf_plan_<RUN_ID>.txt）
function Read-PerfPlan([string]$path) {
    $text = Read-AllText $path
    $plan = @{ Lines = New-Object System.Collections.Generic.List[string]; Pattern = ''; Factors = ''; Ramp = $null; StepRamp = $null; Hold = $null; Settle = $null
        TotalSec = $null; MeasMode = ''; BgMode = ''; Manual = $false; Apis = New-Object System.Collections.Generic.List[object] }
    # API の行: ラベル [区分/集計グループ] 100%=… スレッド=…[算出] 1スレッドの送信間隔…。ラベル（HTTP リクエストの名前）は、
    # API名に空白があると空白を含むため、[計測] / [背景] の直前までをラベルとする
    $rxApi = New-Object System.Text.RegularExpressions.Regex '^\s*(\S.*?)\s+\[(計測|背景)(?:/([^\]]*))?\]\s+100%=\s*([\d.]+)件/s\(\s*([\d.]+)件/時\)\s+最大倍率時=\s*([\d.]+)件/s\s+スレッド=(.+?)\[([^\]]+)\]\s+1スレッドの送信間隔\(最大倍率時\)=([\d.]+)秒'
    foreach ($raw in $text.Split([char]10)) {
        $line = $raw.TrimEnd([char]13).TrimEnd()
        if ($line.Length -eq 0) { continue }
        $plan.Lines.Add($line)
        if ($line -match '^パターン\s*:\s*(.+?)\s+\(PATTERN=') { $plan.Pattern = $Matches[1] }
        elseif ($line -match '^負荷倍率（段階）\s*:\s*(.+)$') { $plan.Factors = $Matches[1].Trim() }
        elseif ($line -match '^Ramp-Up\s*:\s*(\d+) 秒 ／ 段階間Ramp-Up: (\d+) 秒 ／ 定常\(各段階\): (\d+) 秒（うち安定待ち (\d+) 秒）') {
            $plan.Ramp = [int]$Matches[1]; $plan.StepRamp = [int]$Matches[2]; $plan.Hold = [int]$Matches[3]; $plan.Settle = [int]$Matches[4]
        }
        elseif ($line -match '^総実行時間\s*:\s*(\d+) 秒') { $plan.TotalSec = [int]$Matches[1] }
        elseif ($line -match '^計測APIの呼出方式\s*:\s*(\S+) ／ 背景負荷の倍率: (\S+)') { $plan.MeasMode = $Matches[1]; $plan.BgMode = $Matches[2] }
        # perf_manual 構成（定常稼働への移行を人が判断する。総実行時間は定常稼働の指示を受け付けたときに追記される）
        elseif ($line -match '^定常稼働への移行\s*:\s*人が判断します（perf_manual）') { $plan.Manual = $true }
        else {
            $m = $rxApi.Match($line)
            if ($m.Success) {
                $th = $m.Groups[7].Value
                $thN = $null
                if ($th -match '^(\d+)$') { $thN = [int]$th }
                # 実行計画の件/秒は小数 4 桁、件/時は整数表示（どちらも 0.5 を 0 から遠い側へ四捨五入）。
                # 両方が整合する場合は件/時から精度を復元する。偶数への丸めだと、ちょうど 0.00005 の境界で表示と一致しない。
                $tps = [double]::Parse($m.Groups[4].Value, $script:Inv)
                $ratePh = [double]::Parse($m.Groups[5].Value, $script:Inv)
                if ((Round-HalfUp ($ratePh / 3600.0) 4) -eq $tps) { $tps = $ratePh / 3600.0 }
                $plan.Apis.Add(@{ Label = $m.Groups[1].Value; Cat = $m.Groups[2].Value; Cont = $m.Groups[3].Value; Tps = $tps
                        RatePh = $ratePh; MaxTps = [double]::Parse($m.Groups[6].Value, $script:Inv); Threads = $thN; ThreadText = $th
                        Mode = $m.Groups[8].Value; IntervalSec = [double]::Parse($m.Groups[9].Value, $script:Inv) })
            }
        }
    }
    return $plan
}
# SEND_ONLY 実行時の一時 JMX 名（.run_<RUN_ID>__<元のJMX名>.jmx）から元の JMX ファイル名を復元する
function Get-OriginalJmxFileName([string]$jmxPath) {
    if (-not $jmxPath) { return '' }
    $sep = [System.IO.Path]::DirectorySeparatorChar
    $nm = [System.IO.Path]::GetFileName($jmxPath.Replace('\', $sep).Replace('/', $sep))
    if ($nm -match '^\.run_.+?__(.+\.jmx)$') { return $Matches[1] }
    return $nm
}
function Read-JmxInfo([string]$jmxPath, [string]$resultDir) {
    # テストプラン名（JMX の TestPlan の testname）。JMX はログの Loading file のパス → 結果フォルダの 1～2 つ上を探す
    $cands = New-Object System.Collections.Generic.List[string]
    if ($jmxPath) {
        $sep = [System.IO.Path]::DirectorySeparatorChar
        $normJmx = $jmxPath.Replace('\', $sep).Replace('/', $sep)
        $cands.Add($jmxPath)
        $nmRaw = [System.IO.Path]::GetFileName($normJmx)
        $nmOrig = Get-OriginalJmxFileName $jmxPath
        $names = New-Object System.Collections.Generic.List[string]
        if ($nmOrig) { $names.Add($nmOrig) }
        if ($nmRaw -and $nmRaw -ne $nmOrig) { $names.Add($nmRaw) }
        $dirOf = [System.IO.Path]::GetDirectoryName($normJmx)
        if ($dirOf -and $nmOrig -and $nmOrig -ne $nmRaw) { $cands.Add((Join-Path $dirOf $nmOrig)) }
        foreach ($nm in $names) {
            foreach ($up in @('.', '..', (Join-Path '..' '..'))) { $cands.Add((Join-Path (Join-Path $resultDir $up) $nm)) }
        }
    }
    foreach ($p in $cands) {
        try {
            if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { continue }
            $fs = [System.IO.File]::OpenRead($p)
            try { $buf = New-Object byte[] 65536; $n = $fs.Read($buf, 0, $buf.Length) } finally { $fs.Dispose() }
            $head = [System.Text.Encoding]::UTF8.GetString($buf, 0, $n)
            $m = [regex]::Match($head, '<TestPlan [^>]*testname="([^"]*)"')
            if ($m.Success) { return @{ Name = [System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value); Path = (FullPath $p) } }
        } catch { }
    }
    return $null
}

# ============================================================================= 分析: 統計値
# 昇順の配列のパーセンタイル（JMeter の HTML レポートと同じ算出方法: 位置 = p × (件数 + 1) ÷ 100 で前後の値を直線補間）
function Get-LinearPct($a, [int]$start, [int]$len, [double]$p) {
    if ($len -le 0) { return $null }
    # 位置の整数部を引く際の桁落ちで、基準と同じ補間値を「超過」と判定しないようにする。
    $pos = (ConvertTo-ReportDecimal $p) * ($len + 1) / 100
    if ($pos -lt 1) { return [double]$a[$start] }
    if ($pos -ge $len) { return [double]$a[$start + $len - 1] }
    $ip = [int][decimal]::Floor($pos)
    $lo = [decimal]$a[$start + $ip - 1]
    $hi = [decimal]$a[$start + $ip]
    return [double]($lo + ($pos - $ip) * ($hi - $lo))
}
function PctOf([int[]]$a, [int]$start, [int]$len, [double]$p) {
    return (Get-LinearPct $a $start $len $p)
}
function UpperCount([int[]]$a, [int]$start, [int]$len, [double]$v) {
    # 昇順に並んだ区間で、v 以下の件数
    $lo = 0
    $hi = $len
    while ($lo -lt $hi) {
        $mid = [int][Math]::Floor(($lo + $hi) / 2)
        if ($a[$start + $mid] -le $v) { $lo = $mid + 1 } else { $hi = $mid }
    }
    return $lo
}
# Apdex の値 → 評価（非常に良い / 良い / 普通 / 悪い / 許容できない）
function Get-ApdexRating($v) {
    if ($null -eq $v) { return '-' }
    if ($v -ge 0.94) { return '非常に良い' }
    if ($v -ge 0.85) { return '良い' }
    if ($v -ge 0.70) { return '普通' }
    if ($v -ge 0.50) { return '悪い' }
    return '許容できない'
}
$script:DistBins = @(100, 200, 300, 500, 1000, 2000, 3000, 5000, 10000)
# 応答時間の度数分布の区間の名前。応答時間（elapsed）は 1 ms 単位の整数で、Get-Dist は「直前の境界を超え、境界以下」を数えるため、
# 最初の区間は「0 ～ 境界」、2 番目以降は「直前の境界 + 1 ～ 境界」と書く（同じ境界の値を、隣り合う 2 つの区間の名前に出さない）
function Get-DistLabels {
    $l = New-Object System.Collections.Generic.List[string]
    $prev = -1
    foreach ($b in $script:DistBins) { $l.Add((N0 ($prev + 1)) + ' ～ ' + (N0 $b) + ' ms'); $prev = $b }
    $l.Add((N0 $prev) + ' ms 超')
    return , $l.ToArray()
}
# 昇順に並んだ応答時間 → 区間ごとの件数
function Get-Dist([int[]]$a, [int]$start, [int]$len) {
    $r = New-Object long[] ($script:DistBins.Count + 1)
    $prev = 0
    for ($k = 0; $k -lt $script:DistBins.Count; $k++) {
        $c = UpperCount $a $start $len $script:DistBins[$k]
        $r[$k] = $c - $prev
        $prev = $c
    }
    $r[$script:DistBins.Count] = $len - $prev
    return , $r
}
# 統計値（件数・エラー・応答時間・スループットなど）の入れ物を作る
function New-Stat {
    return @{ N = 0L; Err = 0L; ErrRate = $null; ErrPct = $null; Avg = $null; Min = $null; Max = $null; Med = $null; P75 = $null; P90 = $null; P95 = $null; P99 = $null; P999 = $null
        Std = $null; Tps = $null; RxKBs = $null; TxKBs = $null; AvgBytes = $null; AvgLat = $null; AvgCon = $null; CnRatio = $null; Apdex = $null
        Within = $null; Tail = $null; Pct = $null; DurSec = $null; First = $null; LastEnd = $null; Dist = $null }
}
# 昇順に並んだ応答時間から、パーセンタイル・基準以内の割合・テール比（99%tile ÷ 中央値）・度数分布を求める
function Set-PctStats($s, [int[]]$vals, [int]$start, [int]$len, [double]$pct, [double]$limit) {
    if ($len -le 0) { return }
    $s.Med = PctOf $vals $start $len 50
    $s.P75 = PctOf $vals $start $len 75
    $s.P90 = PctOf $vals $start $len 90
    $s.P95 = PctOf $vals $start $len 95
    $s.P99 = PctOf $vals $start $len 99
    $s.P999 = PctOf $vals $start $len 99.9
    $s.Pct = PctOf $vals $start $len $pct
    $s.Within = (UpperCount $vals $start $len $limit) / [double]$len
    if ($s.Med -gt 0) { $s.Tail = $s.P99 / $s.Med }
    $s.Dist = Get-Dist $vals $start $len
}

# 集計データから、全体・API 別の統計値、時系列（一定間隔ごと）、定常状態の前半 / 後半の比較、エラーの集中、perf 構成のステージ別を求める
function Get-Analysis($D, $opt) {
    $A = @{ N = [int]$D.N; L = $D.Labels.Count; Empty = ($D.N -eq 0); Labels = New-Object System.Collections.Generic.List[object]
        Total = (New-Stat); Buckets = $null; Thirds = $null; Burst = $null; Stage = $null; Findings = New-Object System.Collections.Generic.List[object] }
    if ($A.Empty) { return $A }
    $n = $A.N
    $L = $A.L
    $tsA = $D.Ts.ToArray(); $elA = $D.El.ToArray(); $okA = $D.Ok.ToArray(); $liA = $D.Li.ToArray(); $atA = $D.At.ToArray()
    $byA = $D.By.ToArray(); $sbA = $D.Sb.ToArray(); $cnA = $D.Cn.ToArray(); $ltA = $D.Lt.ToArray()
    $pct = [double]$opt.Pct
    $limit = [double]$opt.RtLimit
    # ---- 全体
    $T = $A.Total
    $T.N = [long]$n
    $sum = 0.0; $bySum = 0.0; $sbSum = 0.0; $ltSum = 0.0; $cnSum = 0.0; $cnPos = 0L; $apS = 0L; $apT = 0L; $err = 0L
    $first = [long]::MaxValue; $lastEnd = 0L; $mn = [int]::MaxValue; $mx = 0
    for ($k = 0; $k -lt $L; $k++) {
        $err += $D.LErr[$k]; $sum += $D.LSum[$k]; $bySum += $D.LBy[$k]; $sbSum += $D.LSb[$k]; $ltSum += $D.LLt[$k]; $cnSum += $D.LCn[$k]
        $cnPos += $D.LCnPos[$k]; $apS += $D.LApS[$k]; $apT += $D.LApT[$k]
        if ($D.LFirst[$k] -lt $first) { $first = $D.LFirst[$k] }
        if ($D.LLast[$k] -gt $lastEnd) { $lastEnd = $D.LLast[$k] }
        if ($D.LMin[$k] -lt $mn) { $mn = $D.LMin[$k] }
        if ($D.LMax[$k] -gt $mx) { $mx = $D.LMax[$k] }
    }
    $A.MaxStart = [System.Linq.Enumerable]::Max([long[]]$tsA)
    $A.MaxThreads = 0
    if ($D.Has.Threads) { $A.MaxThreads = [System.Linq.Enumerable]::Max([int[]]$atA) }
    $dur = ($lastEnd - $first) / 1000.0
    # Excel の比率と判定用の百分率をそれぞれ件数から求める（7 / 100 × 100 は 7 をわずかに超える）。
    $T.Err = $err; $T.ErrRate = $err / [double]$n; $T.ErrPct = $err * 100.0 / $n
    $T.Avg = $sum / $n; $T.Min = $mn; $T.Max = $mx
    $T.First = $first; $T.LastEnd = $lastEnd; $T.DurSec = $dur
    if ($dur -gt 0) { $T.Tps = $n / $dur; $T.RxKBs = $bySum / 1024 / $dur; $T.TxKBs = $sbSum / 1024 / $dur }
    $T.AvgBytes = $bySum / $n; $T.AvgLat = $ltSum / $n; $T.AvgCon = $cnSum / $n; $T.CnRatio = $cnPos / [double]$n
    $T.Apdex = ($apS + $apT / 2.0) / $n
    $all = New-Object int[] $n
    [Array]::Copy($elA, $all, $n)
    [Array]::Sort($all)
    Set-PctStats $T $all 0 $n $pct $limit
    # ---- API（ラベル）ごと: ラベル番号で並べ替え → ラベルごとの区間を昇順に並べ替えてパーセンタイルを求める
    if ($L -eq 1) {
        $vals = $all
    } else {
        $keys = New-Object int[] $n
        [Array]::Copy($liA, $keys, $n)
        $vals = New-Object int[] $n
        [Array]::Copy($elA, $vals, $n)
        [Array]::Sort($keys, $vals)
        $keys = $null
    }
    $all = $null
    $pos = 0
    $plan = $opt.Plan
    $labelMeans = New-Object double[] $L
    $labelM2 = New-Object double[] $L
    for ($k = 0; $k -lt $L; $k++) {
        $c = [int]$D.LN[$k]
        if ($L -gt 1 -and $c -gt 1) { [Array]::Sort($vals, $pos, $c) }
        $s = New-Stat
        $info = $D.LInfo[$k]
        $s.Ix = $k; $s.Label = $D.Labels[$k]; $s.Info = $info; $s.Codes = $D.LCodes[$k]
        $s.N = [long]$c; $s.Err = [long]$D.LErr[$k]
        if ($c -gt 0) {
            $s.ErrRate = $s.Err / [double]$c; $s.ErrPct = $s.Err * 100.0 / $c
            $s.Avg = $D.LSum[$k] / $c; $s.Min = $D.LMin[$k]; $s.Max = $D.LMax[$k]
            $labelMeans[$k] = $s.Avg
            $s.First = $D.LFirst[$k]; $s.LastEnd = $D.LLast[$k]
            $dsec = ($s.LastEnd - $s.First) / 1000.0
            $s.DurSec = $dsec
            if ($dsec -gt 0) { $s.Tps = $c / $dsec; $s.RxKBs = $D.LBy[$k] / 1024 / $dsec; $s.TxKBs = $D.LSb[$k] / 1024 / $dsec }
            $s.AvgBytes = $D.LBy[$k] / $c; $s.AvgLat = $D.LLt[$k] / $c; $s.AvgCon = $D.LCn[$k] / $c; $s.CnRatio = $D.LCnPos[$k] / [double]$c
            $s.Apdex = ($D.LApS[$k] + $D.LApT[$k] / 2.0) / $c
            Set-PctStats $s $vals $pos $c $pct $limit
        }
        $s.Cat = [string]$info.Cat
        $s.Cont = [string]$info.Cont
        $s.Api = [string]$info.Api
        $s.Group = ''
        $tg = [regex]::Match([string]$info.Thread, '^(.*) \d+-\d+$')
        if ($tg.Success) { $s.Group = $tg.Groups[1].Value } else { $s.Group = [string]$info.Thread }
        $s.Kind = 'HTTP'
        if ($info.NonHttp) { $s.Kind = 'HTTP 以外' }
        if ($s.Cat) { $s.Kind = $s.Cat }
        $s.Interval = $null
        if ($plan) { foreach ($pa in $plan.Apis) { if ($pa.Label -eq $s.Label) { $s.Interval = $pa.IntervalSec; $s.PlanThreads = $pa.Threads } } }
        $A.Labels.Add($s)
        $pos += $c
    }
    $vals = $null
    # ---- 時系列（集計の間隔は 300 区間以内になるように自動で決める）
    $minTs = $first
    $spanSec = ($A.MaxStart - $minTs) / 1000.0
    $bs = 1
    if ($opt.Interval -gt 0) { $bs = [int]$opt.Interval }
    else { foreach ($c in @(1, 2, 5, 10, 15, 30, 60, 120, 300, 600, 900, 1800, 3600)) { $bs = $c; if ([Math]::Ceiling(($spanSec + 1) / $c) -le 300) { break } } }
    while ([Math]::Ceiling(($spanSec + 1) / $bs) -gt 5000) { $bs = $bs * 2 }
    $bms = [long]$bs * 1000
    $base = [long][Math]::Floor($minTs / $bms) * $bms
    $nb = [int][Math]::Floor(($A.MaxStart - $base) / $bms) + 1
    # ※ 変数名は大文字・小文字を区別しないため、$bs（間隔）と配列（$bSum など）は別の名前にする
    $bCnt = New-Object long[] $nb; $bErr = New-Object long[] $nb; $bSum = New-Object double[] $nb; $bMax = New-Object int[] $nb; $bThr = New-Object int[] $nb
    $bBy = New-Object double[] $nb; $bSb = New-Object double[] $nb; $bCn = New-Object double[] $nb; $bLt = New-Object double[] $nb
    $multiSrc = ($D.SourceCount -gt 1 -and $D.Src.Count -eq $n)
    $nSrc = [int]$D.SourceCount
    $srcA = $null; $srcThr = $null
    if ($multiSrc) { $srcA = $D.Src.ToArray(); $srcThr = New-Object int[] ($nb * $nSrc) }
    $perLabel = ([long]$nb * $L -le 3000000)
    if ($perLabel) { $lbN = New-Object long[] ($nb * $L); $lbSum = New-Object double[] ($nb * $L) }
    # ---- 1 秒単位の集計（周期・スパイク分析）。秒の区切りは時刻（壁時計）に合わせる。時系列の間隔（$bs）とは別に、同じ 1 回の走査で集める
    # ※ 変数名は大文字・小文字を区別しないため（$T = 全体の統計値・$sx・$s など）、ここで使う変数は z で始まる名前にする
    $zBase = [long][Math]::Floor($minTs / 1000) * 1000
    $zNSec = [long][Math]::Floor(($A.MaxStart - $zBase) / 1000) + 1
    # 7 日を超える範囲（別々の実行をつないだ JTL など）は、1 秒ごとの配列が大きくなるため分析しない
    $zDo = ($zNSec -le 604800)
    $zThr = Get-SlowThresholds $A $opt
    $zHasTh = ($D.Th.Count -eq $n -and $D.ThTg.Count -gt 0)
    $zSecLab = $false
    if ($zDo) {
        $zNSec = [int]$zNSec
        $zsecN = New-Object int[] $zNSec; $zsecSum = New-Object double[] $zNSec; $zsecMax = New-Object int[] $zNSec; $zsecNew = New-Object int[] $zNSec
        $zsecSlow = New-Object int[] $zNSec; $zsecSlowNew = New-Object int[] $zNSec; $zsecSlowMax = New-Object int[] $zNSec
        $zsecSlowEl = New-Object double[] $zNSec; $zsecSlowCn = New-Object double[] $zNSec; $zsecSlowLt = New-Object double[] $zNSec
        $zlabSlow = New-Object long[] ([Math]::Max(1, $L)); $zlabSlowNew = New-Object long[] ([Math]::Max(1, $L))
        $zlabSlowEl = New-Object double[] ([Math]::Max(1, $L)); $zlabSlowCn = New-Object double[] ([Math]::Max(1, $L)); $zlabSlowLt = New-Object double[] ([Math]::Max(1, $L))
        # 秒 × API の件数・遅延の件数（スパイク中の API 別の割合に使う。大きすぎる場合は省く）
        $zSecLab = ([long]$zNSec * $L -le 4000000)
        if ($zSecLab) { $zsecLabN = New-Object int[] ($zNSec * $L); $zsecLabSlow = New-Object int[] ($zNSec * $L) }
        # スレッドごとの直前の新規接続・遅延の時刻 → 間隔（ミリ秒）
        $zivNew = New-Object 'System.Collections.Generic.List[long]'
        $zivSlow = New-Object 'System.Collections.Generic.List[long]'
        $zNewUnsorted = $false; $zSlowUnsorted = $false
        if ($zHasTh) {
            $zthA = $D.Th.ToArray(); $zthNew = New-Object long[] $D.ThTg.Count; $zthSlow = New-Object long[] $D.ThTg.Count
            for ($k = 0; $k -lt $D.ThTg.Count; $k++) { $zthNew[$k] = -1L; $zthSlow[$k] = -1L }
        }
    }
    $bk = New-Object int[] $n
    # 区間の番号 = Floor((時刻 − 区切りの時刻) ÷ 間隔)。1 件ごとの [Math]::Floor（メソッドの呼び出し）は PowerShell 7 で遅いため、
    # 間隔の半分（から 0.5 ms 引いた値）をずらして四捨五入で求める（端数は ±0.5 未満になるため、Floor と同じ値）
    $bOff = $base + ($bms - 1) / 2.0
    $zOff = $zBase + 499.5
    for ($i = 0; $i -lt $n; $i++) {
        $zt = $tsA[$i]
        $b = [int](($zt - $bOff) / $bms)
        $bk[$i] = $b
        $e = $elA[$i]
        $bCnt[$b]++
        $bSum[$b] += $e
        if ($e -gt $bMax[$b]) { $bMax[$b] = $e }
        if (-not $okA[$i]) { $bErr[$b]++ }
        if ($multiSrc) {
            $sx = $b * $nSrc + $srcA[$i]
            if ($atA[$i] -gt $srcThr[$sx]) { $srcThr[$sx] = $atA[$i] }
        } else {
            if ($atA[$i] -gt $bThr[$b]) { $bThr[$b] = $atA[$i] }
        }
        $bBy[$b] += $byA[$i]
        $bSb[$b] += $sbA[$i]
        $zc = $cnA[$i]
        $bCn[$b] += $zc
        $zl = $ltA[$i]
        $bLt[$b] += $zl
        $zli = $liA[$i]
        # 平均からの差を二乗し、桁の大きい応答時間で小さなばらつきが相殺されるのを防ぐ。
        $diff = $e - $labelMeans[$zli]
        $labelM2[$zli] += $diff * $diff
        if ($perLabel) { $x = $b * $L + $zli; $lbN[$x]++; $lbSum[$x] += $e }
        if ($zDo) {
            $zs = [int](($zt - $zOff) / 1000)
            $zsecN[$zs]++
            $zsecSum[$zs] += $e
            if ($e -gt $zsecMax[$zs]) { $zsecMax[$zs] = $e }
            if ($zSecLab) { $zsecLabN[$zs * $L + $zli]++ }
            if ($zc -gt 0) {
                $zsecNew[$zs]++
                if ($zHasTh) {
                    $zi = $zthA[$i]
                    if ($zi -ge 0) {
                        $zp = $zthNew[$zi]
                        if ($zp -ge 0) {
                            if ($zt -gt $zp) { $zivNew.Add($zt - $zp) }
                            elseif ($zt -lt $zp) { $zNewUnsorted = $true }
                        }
                        $zthNew[$zi] = $zt
                    }
                }
            }
            if ($e -ge $zThr[$zli]) {
                $zsecSlow[$zs]++
                if ($e -gt $zsecSlowMax[$zs]) { $zsecSlowMax[$zs] = $e }
                $zsecSlowEl[$zs] += $e; $zsecSlowCn[$zs] += $zc; $zsecSlowLt[$zs] += $zl
                $zlabSlow[$zli]++; $zlabSlowEl[$zli] += $e; $zlabSlowCn[$zli] += $zc; $zlabSlowLt[$zli] += $zl
                if ($zc -gt 0) { $zsecSlowNew[$zs]++; $zlabSlowNew[$zli]++ }
                if ($zSecLab) { $zsecLabSlow[$zs * $L + $zli]++ }
                if ($zHasTh) {
                    $zi = $zthA[$i]
                    if ($zi -ge 0) {
                        $zp = $zthSlow[$zi]
                        if ($zp -ge 0) {
                            if ($zt -gt $zp) { $zivSlow.Add($zt - $zp) }
                            elseif ($zt -lt $zp) { $zSlowUnsorted = $true }
                        }
                        $zthSlow[$zi] = $zt
                    }
                }
            }
        }
    }
    # 同一スレッドの行が時系列順でない JTL（並べ替え済み・TransactionController の親子など）では、スレッド別に昇順ソートして間隔を求める
    if ($zDo -and $zHasTh -and ($zNewUnsorted -or $zSlowUnsorted)) {
        $rebuildIv = {
            param([bool]$isSlow)
            $perTh = New-Object 'System.Collections.Generic.Dictionary[int,object]'
            for ($i = 0; $i -lt $n; $i++) {
                $zi = $zthA[$i]
                if ($zi -lt 0) { continue }
                $hit = if ($isSlow) { $elA[$i] -ge $zThr[$liA[$i]] } else { $cnA[$i] -gt 0 }
                if (-not $hit) { continue }
                $lst = $null
                if (-not $perTh.TryGetValue($zi, [ref]$lst)) { $lst = New-Object 'System.Collections.Generic.List[long]'; $perTh[$zi] = $lst }
                $lst.Add($tsA[$i])
            }
            $resIv = New-Object 'System.Collections.Generic.List[long]'
            foreach ($lst in $perTh.Values) {
                if ($lst.Count -lt 2) { continue }
                $arr = $lst.ToArray()
                [Array]::Sort($arr)
                for ($j = 1; $j -lt $arr.Length; $j++) { if ($arr[$j] -gt $arr[$j - 1]) { $resIv.Add($arr[$j] - $arr[$j - 1]) } }
            }
            return , $resIv
        }
        if ($zNewUnsorted) { $zivNew = & $rebuildIv $false }
        if ($zSlowUnsorted) { $zivSlow = & $rebuildIv $true }
    }
    $totalM2 = 0.0
    for ($k = 0; $k -lt $L; $k++) {
        $s = $A.Labels[$k]
        if ($s.N -le 0) { continue }
        $s.Std = [Math]::Sqrt($labelM2[$k] / $s.N)
        $diff = $s.Avg - $T.Avg
        $totalM2 += $labelM2[$k] + $s.N * $diff * $diff
    }
    $T.Std = [Math]::Sqrt($totalM2 / $n)
    if ($zDo) {
        $A.Sec = @{ Base = $zBase; NSec = $zNSec; Thr = $zThr; HasTh = $zHasTh; SecLab = $zSecLab
            SecN = $zsecN; SecSum = $zsecSum; SecMax = $zsecMax; SecNew = $zsecNew; SecSlow = $zsecSlow; SecSlowNew = $zsecSlowNew; SecSlowMax = $zsecSlowMax
            SecSlowEl = $zsecSlowEl; SecSlowCn = $zsecSlowCn; SecSlowLt = $zsecSlowLt
            LabSlow = $zlabSlow; LabSlowNew = $zlabSlowNew; LabSlowEl = $zlabSlowEl; LabSlowCn = $zlabSlowCn; LabSlowLt = $zlabSlowLt
            SecLabN = $(if ($zSecLab) { $zsecLabN } else { $null }); SecLabSlow = $(if ($zSecLab) { $zsecLabSlow } else { $null })
            IvNew = $zivNew; IvSlow = $zivSlow; Ts = $tsA; Src = $srcA; MultiSrc = $multiSrc }
    } else {
        $A.Sec = $null
    }
    if ($multiSrc) {
        $maxThrSum = 0
        for ($b = 0; $b -lt $nb; $b++) {
            $sTot = 0
            for ($s0 = 0; $s0 -lt $nSrc; $s0++) { $sTot += $srcThr[$b * $nSrc + $s0] }
            $bThr[$b] = $sTot
            if ($sTot -gt $maxThrSum) { $maxThrSum = $sTot }
        }
        if ($D.Has.Threads) { $A.MaxThreads = $maxThrSum }
    }
    $bv = New-Object int[] $n
    [Array]::Copy($elA, $bv, $n)
    [Array]::Sort($bk, $bv)
    $bucketList = New-Object System.Collections.Generic.List[object]
    $pos = 0
    for ($b = 0; $b -lt $nb; $b++) {
        $c = [int]$bCnt[$b]
        if ($c -gt 1) { [Array]::Sort($bv, $pos, $c) }
        $start = $base + [long]$b * $bms
        $effFrom = [Math]::Max($start, $minTs)
        $effTo = $start + $bms
        # 最後の区間は最後の開始の 1 ms 後まで（開始が同じミリ秒だけだと幅が 0 になる。区間の途中で終わった空き時間は件/秒に含めない）
        if ($b -eq $nb - 1) { $effTo = [Math]::Min($effTo, $A.MaxStart + 1) }
        # 最初と最後は、リクエストがあった時間で割る。1 秒未満を 1 秒に切り上げると、端の区間の件/秒・KB/秒が小さくなる
        $effMs = [double]($effTo - $effFrom)
        if ($effMs -lt 1.0) { $effMs = 1.0 }
        $eff = $effMs / 1000.0
        $o = @{ Start = $start; N = $c; Err = $bErr[$b]; Avg = $null; P90 = $null; P95 = $null; Max = $null; Thr = $bThr[$b]; Tps = $c / $eff; Rx = $bBy[$b] / 1024 / $eff
            Tx = $bSb[$b] / 1024 / $eff; Con = $null; Lat = $null; ErrRate = $null; Eff = $eff; Phase = '' }
        if ($c -gt 0) {
            $o.Avg = $bSum[$b] / $c; $o.Max = $bMax[$b]; $o.P90 = PctOf $bv $pos $c 90; $o.P95 = PctOf $bv $pos $c 95; $o.Con = $bCn[$b] / $c; $o.Lat = $bLt[$b] / $c
            $o.ErrRate = $bErr[$b] / [double]$c
        }
        if ($perLabel) {
            $la = New-Object object[] $L
            for ($k = 0; $k -lt $L; $k++) { $x = $b * $L + $k; if ($lbN[$x] -gt 0) { $la[$k] = $lbSum[$x] / $lbN[$x] } }
            $o.LabelAvg = $la
            $lc = New-Object long[] $L
            for ($k = 0; $k -lt $L; $k++) { $lc[$k] = $lbN[$b * $L + $k] }
            $o.LabelN = $lc
        }
        $bucketList.Add($o)
        $pos += $c
    }
    $A.Buckets = $bucketList
    $A.BucketSec = $bs
    $A.PerLabelSeries = $perLabel
    # ---- 定常状態の前半と後半の比較（standard: スレッド数が最大の 90% 以上の区間 / perf: 評価区間）
    $A.Thirds = New-Object System.Collections.Generic.List[object]
    # 比較しなかった区間と、その理由（判定基準と結果の補足に書く）。Name = 区間の名前（無い場合は ''）、Why = 名前に続ける理由
    # （名前が無い場合は理由の文そのもの）、Hint = 時系列の集計の間隔（-Interval）を短くすると比較できる場合がある
    $A.ThirdsSkip = New-Object System.Collections.Generic.List[object]
    # Compare-Thirds が比較しなかった理由（コード）→ 区間の名前に続ける文
    $skipWhy = @{ 'short' = 'が 60 秒未満'; 'buckets' = 'の前半 1/3・後半 1/3 に、時系列の区間（' + $bs + ' 秒）が 2 つずつ入らない'; 'empty' = 'の前半 1/3 または後半 1/3 にリクエストが無い' }
    $addThird = {
        param($r, [string]$thName, $why)
        if ($r) {
            $r.Name = $thName
            $A.Thirds.Add($r)
            # 前半の平均が 0 ms の区間は変化率を求められない（問題点・判定基準と結果では比べない）
            if ($null -eq $r.RtRatio) { $A.ThirdsSkip.Add(@{ Name = $thName; Why = 'の前半 1/3 の平均応答時間が 0 ms'; Hint = $false }) }
        } else {
            $A.ThirdsSkip.Add(@{ Name = $thName; Why = $skipWhy[[string]$why.Code]; Hint = ($why.Code -eq 'buckets' -and $bs -gt 1) })
        }
    }
    if ($opt.EvalWindows -and $opt.EvalWindows.Count -gt 0) {
        foreach ($w in $opt.EvalWindows) {
            $thName = 'ステージ' + $w.Stage + ' 評価区間'
            if ($null -eq $w.StartMs -or $null -eq $w.EndMs) { $A.ThirdsSkip.Add(@{ Name = $thName; Why = 'の開始・終了の時刻（START_MS・END_MS）が無い'; Hint = $false }); continue }
            $why = @{ Code = '' }
            $r = Compare-Thirds $bucketList $w.StartMs $w.EndMs $bms $why
            & $addThird $r $thName $why
        }
    } elseif ($opt.IsPerf) {
        $A.ThirdsSkip.Add(@{ Name = ''; Why = '評価区間（perf_windows の EVAL）が無い'; Hint = $false })
    } elseif ($bucketList.Count -lt 8) {
        # 最初と最後の区間を除いた定常状態を 3 等分するため、時系列の区間が 8 未満の場合は比べない
        if ($T.DurSec -lt 60) {
            $A.ThirdsSkip.Add(@{ Name = ''; Why = '実行時間が 60 秒未満'; Hint = $false })
        } else {
            $A.ThirdsSkip.Add(@{ Name = ''; Why = ('時系列の区間が 8 未満（' + $bucketList.Count + ' 区間・集計の間隔 ' + $bs + ' 秒）'); Hint = ($bs -gt 1 -and $spanSec -ge 60) })
        }
    } else {
        $peak = 0
        foreach ($o in $bucketList) { if ($o.Thr -gt $peak) { $peak = $o.Thr } }
        $byThr = ($D.Has.Threads -and $peak -gt 2)
        $from = -1; $to = -1
        for ($bi = 1; $bi -lt $bucketList.Count - 1; $bi++) {
            $okb = ($bucketList[$bi].N -gt 0)
            if ($byThr) { $okb = $okb -and ($bucketList[$bi].Thr -ge [Math]::Ceiling($peak * 0.9)) }
            if ($okb) { if ($from -lt 0) { $from = $bi }; $to = $bi }
        }
        if ($from -ge 0) {
            $why = @{ Code = '' }
            $r = Compare-Thirds $bucketList ($bucketList[$from].Start) ($bucketList[$to].Start + $bms) $bms $why
            & $addThird $r '定常状態' $why
        } elseif ($byThr) {
            $A.ThirdsSkip.Add(@{ Name = ''; Why = '定常状態の区間（最初と最後を除く、リクエストがありスレッド数が最大の 90% 以上の区間）が無い'; Hint = $false })
        } else {
            $A.ThirdsSkip.Add(@{ Name = ''; Why = '定常状態の区間（最初と最後を除く、リクエストのある区間）が無い'; Hint = $false })
        }
    }
    # ---- エラーの集中（全体の 10% の時間に 50% 以上のエラー）
    if ($T.Err -ge 10 -and $bucketList.Count -ge 10) {
        $win = [Math]::Max(1, [int](Round-HalfUp ($bucketList.Count * 0.1)))
        $best = 0L; $bestAt = 0; $cur = 0L
        for ($bi = 0; $bi -lt $bucketList.Count; $bi++) {
            $cur += $bucketList[$bi].Err
            if ($bi -ge $win) { $cur -= $bucketList[$bi - $win].Err }
            if ($cur -gt $best) { $best = $cur; $bestAt = $bi }
        }
        if ($best -ge $T.Err * 0.5) {
            $A.Burst = @{ Count = $best; From = $bucketList[[Math]::Max(0, $bestAt - $win + 1)].Start; To = ($bucketList[$bestAt].Start + $bms) }
        }
    }
    # ---- perf 構成: ステージ × 区間（JTL の STAGE_NO / PHASE 列）
    if ($D.Has.Perf) { $A.Stage = Get-StageStats $D $A $tsA $elA $okA $liA $opt }
    # ---- 周期・スパイク（1 秒単位の遅延の集中・周期・原因の切り分け）
    if ($A.Sec) {
        $A.Spike = Get-SpikeAnalysis $A $D $opt $A.Sec
        # 開始時刻・送信元の配列（JTL の件数分）は分析だけに使うため、参照を外してメモリを解放できるようにする
        $A.Sec.Ts = $null; $A.Sec.Src = $null
    } else {
        $A.Spike = @{ Available = $false; Reason = '最初と最後のリクエストの間が 7 日を超えるため、1 秒単位の分析は行っていません' }
    }
    return $A
}
# 区間（定常状態・評価区間）の最初の 1/3 と最後の 1/3 で、平均応答時間とスループットを比べる（劣化の検出）
# 比べない場合は $null を返し、$why（ハッシュテーブル。省略可）の Code に理由を入れる:
#   short = 60 秒未満 / buckets = 前半・後半の 1/3 に時系列の区間が 2 つずつ入らない / empty = 前半または後半の 1/3 にリクエストが無い
function Compare-Thirds($bucketList, [long]$fromMs, [long]$toMs, [long]$bms, $why = $null) {
    $duration = $toMs - $fromMs
    if ($duration -lt 60000) { if ($why) { $why.Code = 'short' }; return $null }
    $firstEnd = $fromMs + $duration / 3.0
    $lastStart = $toMs - $duration / 3.0
    $firstIdx = New-Object System.Collections.Generic.List[int]
    $lastIdx = New-Object System.Collections.Generic.List[int]
    for ($bi = 0; $bi -lt $bucketList.Count; $bi++) {
        $start = $bucketList[$bi].Start
        $end = $start + $bms
        if ($start -ge $fromMs -and $end -le $firstEnd) { $firstIdx.Add($bi) }
        if ($start -ge $lastStart -and $end -le $toMs) { $lastIdx.Add($bi) }
    }
    if ($firstIdx.Count -lt 2 -or $lastIdx.Count -lt 2) { if ($why) { $why.Code = 'buckets' }; return $null }
    $calc = {
        param($list)
        $cnt = 0L; $sum = 0.0; $sec = 0.0
        foreach ($bi in $list) {
            $o = $bucketList[$bi]
            if ($o.N -gt 0) { $cnt += $o.N; $sum += $o.Avg * $o.N }
            $sec += $o.Eff
        }
        if ($cnt -eq 0) { return @($null, $null) }
        return @(($sum / $cnt), ($cnt / $sec))
    }
    $f = & $calc $firstIdx
    $l = & $calc $lastIdx
    if ($null -eq $f[0] -or $null -eq $l[0]) { if ($why) { $why.Code = 'empty' }; return $null }
    $r = @{ AvgFirst = $f[0]; AvgLast = $l[0]; TpsFirst = $f[1]; TpsLast = $l[1]; From = $fromMs; To = $toMs; RtRatio = $null; TpsRatio = $null
        Labels = New-Object System.Collections.Generic.List[object] }
    if ($f[0] -gt 0) { $r.RtRatio = $l[0] / $f[0] }
    if ($f[1] -gt 0) { $r.TpsRatio = $l[1] / $f[1] }
    # API 別の前半・後半（どの API が遅くなったか）
    $b0 = $bucketList[$firstIdx[0]]
    if ($b0.ContainsKey('LabelN')) {
        $nLab = $b0.LabelN.Length
        for ($k = 0; $k -lt $nLab; $k++) {
            $nf = 0L; $sf = 0.0; $nl = 0L; $sl = 0.0
            foreach ($bi in $firstIdx) { $bo = $bucketList[$bi]; $c = $bo.LabelN[$k]; if ($c -gt 0) { $nf += $c; $sf += $bo.LabelAvg[$k] * $c } }
            foreach ($bi in $lastIdx) { $bo = $bucketList[$bi]; $c = $bo.LabelN[$k]; if ($c -gt 0) { $nl += $c; $sl += $bo.LabelAvg[$k] * $c } }
            if ($nf -ge 10 -and $nl -ge 10) {
                $af = $sf / $nf
                $al = $sl / $nl
                $ratio = $null
                if ($af -gt 0) { $ratio = $al / $af }
                $r.Labels.Add(@{ Ix = $k; First = $af; Last = $al; Ratio = $ratio })
            }
        }
    }
    return $r
}
# perf 構成: ステージ × 区間、評価区間の API 別・負荷区分別の統計値を求める（JTL の STAGE_NO / PHASE 列）
function Get-StageStats($D, $A, $tsA, $elA, $okA, $liA, $opt) {
    $n = $A.N
    $L = $A.L
    $st = $D.St.ToArray()
    $ph = $D.Ph.ToArray()
    $maxS = [System.Linq.Enumerable]::Max([int[]]$st)
    if ($maxS -lt 1 -or $maxS -gt 10000) { return $null }
    # ※ 変数名は大文字・小文字を区別しないため、配列の大きさ（$Z1）・キーの配列（$KA1）と 1 件の値（$q1）は別の名前にする
    $Z1 = ($maxS + 1) * 8
    $Z2 = ($maxS + 1) * $L
    $Z3 = ($maxS + 1) * 2
    $catIx = New-Object int[] $L
    for ($k = 0; $k -lt $L; $k++) {
        $ct = [string]$D.LInfo[$k].Cat
        if ($ct -eq '計測') { $catIx[$k] = 0 } elseif ($ct -eq '背景') { $catIx[$k] = 1 } else { $catIx[$k] = -1 }
    }
    $c1 = New-Object long[] $Z1; $e1 = New-Object long[] $Z1; $s1 = New-Object double[] $Z1; $x1 = New-Object int[] $Z1; $f1 = New-Object long[] $Z1; $l1 = New-Object long[] $Z1
    for ($k = 0; $k -lt $Z1; $k++) { $f1[$k] = [long]::MaxValue }
    $c2 = New-Object long[] $Z2; $e2 = New-Object long[] $Z2; $s2 = New-Object double[] $Z2; $x2 = New-Object int[] $Z2
    $c3 = New-Object long[] $Z3; $e3 = New-Object long[] $Z3; $s3 = New-Object double[] $Z3; $x3 = New-Object int[] $Z3
    $KA1 = New-Object int[] $n; $KA2 = New-Object int[] $n; $KA3 = New-Object int[] $n
    for ($i = 0; $i -lt $n; $i++) {
        $sv = $st[$i]
        $pv = $ph[$i]
        $e = $elA[$i]
        $bad = -not $okA[$i]
        $q1 = $sv * 8 + $pv
        $KA1[$i] = $q1
        $c1[$q1]++; $s1[$q1] += $e
        if ($e -gt $x1[$q1]) { $x1[$q1] = $e }
        if ($bad) { $e1[$q1]++ }
        $tv = $tsA[$i]
        if ($tv -lt $f1[$q1]) { $f1[$q1] = $tv }
        # 区間の終了は最後のリクエストの終了時刻（開始時刻だけだと、同時刻に始まった区間の件/秒が計算できない）
        $endTs = $tv + [long]$e
        if ($endTs -gt $l1[$q1]) { $l1[$q1] = $endTs }
        if ($pv -eq 3) {
            $q2 = $sv * $L + $liA[$i]
            $KA2[$i] = $q2
            $c2[$q2]++; $s2[$q2] += $e
            if ($e -gt $x2[$q2]) { $x2[$q2] = $e }
            if ($bad) { $e2[$q2]++ }
            $ci3 = $catIx[$liA[$i]]
            if ($ci3 -ge 0) {
                $q3 = $sv * 2 + $ci3
                $KA3[$i] = $q3
                $c3[$q3]++; $s3[$q3] += $e
                if ($e -gt $x3[$q3]) { $x3[$q3] = $e }
                if ($bad) { $e3[$q3]++ }
            } else {
                $KA3[$i] = -1
            }
        } else {
            $KA2[$i] = -1
            $KA3[$i] = -1
        }
    }
    $pctv = [double]$opt.Pct
    # 集計後にキーの並びは使わない。キーはその場でソートし、応答時間の作業配列は 3 種類の集計で再利用する。
    $vals = New-Object int[] $n
    $mk = {
        param([int[]]$keys, [long[]]$cnt, [long[]]$errs, [double[]]$sums, [int[]]$mxs, [int]$size)
        [Array]::Copy($elA, $vals, $n)
        [Array]::Sort($keys, $vals)
        # ソートの先頭には、この集計の対象外（キー -1）のサンプルが並ぶ。
        $pos = $n - [int][System.Linq.Enumerable]::Sum($cnt)
        $res = @{}
        for ($k = 0; $k -lt $size; $k++) {
            $c = [int]$cnt[$k]
            if ($c -le 0) { continue }
            if ($c -gt 1) { [Array]::Sort($vals, $pos, $c) }
            $res[$k] = @{ N = [long]$c; Err = $errs[$k]; Avg = $sums[$k] / $c; Max = $mxs[$k]; P50 = (PctOf $vals $pos $c 50); P90 = (PctOf $vals $pos $c 90)
                P95 = (PctOf $vals $pos $c 95); P99 = (PctOf $vals $pos $c 99); Pct = (PctOf $vals $pos $c $pctv) }
            $pos += $c
        }
        return $res
    }
    $r1 = & $mk $KA1 $c1 $e1 $s1 $x1 $Z1
    $r2 = & $mk $KA2 $c2 $e2 $s2 $x2 $Z2
    $r3 = & $mk $KA3 $c3 $e3 $s3 $x3 $Z3
    foreach ($k in @($r1.Keys)) { $r1[$k].FirstTs = $f1[$k]; $r1[$k].LastEnd = $l1[$k] }
    return @{ MaxStage = $maxS; Phase = $r1; Label = $r2; Cat = $r3; L = $L }
}

# ============================================================================= 分析: 周期・スパイク（1 秒単位の遅延の集中・周期・原因の切り分け）
# 遅延サンプルの基準（API ごとの ms）: -SlowThreshold の指定、または「中央値の 2 倍以上 かつ 中央値 + 200 ms 以上」
function Get-SlowThresholds($A, $opt) {
    $thr = New-Object long[] ([Math]::Max(1, $A.L))
    $fixed = [int]$opt.SlowMs
    for ($k = 0; $k -lt $A.L; $k++) {
        $s = $A.Labels[$k]
        if ($fixed -gt 0) { $thr[$k] = $fixed }
        elseif ($s.N -gt 0 -and $null -ne $s.Med) { $thr[$k] = [long][Math]::Ceiling([Math]::Max(2.0 * [double]$s.Med, [double]$s.Med + 200.0)) }
        else { $thr[$k] = [long]::MaxValue }
    }
    return , $thr
}
# 値の一覧（List[long]）→ 件数・10%・中央値・90% と、並べ替えた配列。
# 10%・中央値・90% は応答時間と同じ位置 p × (件数 + 1) ÷ 100 の補間（floor((件数 - 1) × p) だと、2 件の 90% が最小値になる）
function Get-Quantiles($list) {
    $r = @{ N = 0; P10 = $null; P50 = $null; P90 = $null; Arr = $null }
    if ($null -eq $list -or $list.Count -eq 0) { return $r }
    $a = $list.ToArray()
    [Array]::Sort($a)
    $n = $a.Length
    $r.N = $n
    $r.P10 = Get-LinearPct $a 0 $n 10
    $r.P50 = Get-LinearPct $a 0 $n 50
    $r.P90 = Get-LinearPct $a 0 $n 90
    $r.Arr = $a
    return $r
}
# 昇順に並べた開始時刻（ミリ秒）で、[from, to] に重なるリクエストの開始の空白（連続する 2 つの開始の差）の最大（ミリ秒）
function Get-StartGapMs([long[]]$arr, [long]$from, [long]$to) {
    $n = $arr.Length
    if ($n -lt 2) { return $null }
    # 左端と同時刻の開始が複数あっても、そこに至る空白を数える。
    $lo = 0; $hi = $n
    while ($lo -lt $hi) {
        $mid = $lo + [int][Math]::Floor(($hi - $lo) / 2)
        if ($arr[$mid] -lt $from) { $lo = $mid + 1 } else { $hi = $mid }
    }
    $mx = $null
    for ($j = [Math]::Max(1, $lo); $j -lt $n -and $arr[$j - 1] -le $to; $j++) {
        $g = $arr[$j] - $arr[$j - 1]
        if ($null -eq $mx -or $g -gt $mx) { $mx = $g }
    }
    return $mx
}
# 1 秒ごとの集計（Get-Analysis の $A.Sec）から、遅延の集中（スパイク）・周期・原因の手掛かりを求める
#   遅延サンプル = 応答時間が API ごとの基準（Get-SlowThresholds）以上のリクエスト
#   スパイクの秒 = 遅延サンプルが 3 件以上・その秒に開始したリクエストの 10% 以上で、偶然では起きにくい件数（λ + 4√λ + 1 件以上。
#                  λ = スパイク以外の時間の遅延の割合 × その秒の件数）の秒
#   スパイク     = スパイクの秒の連なり（間の 1 秒の空きまでは同じスパイク）。山 = スパイクの中で遅延サンプルが最も多い秒
#   周期         = 山の間隔が、候補の周期の 1～4 倍 ± 5%（最小 1 秒）に入る数が最も多い候補（間隔の 6 割以上が当てはまる場合だけ）
#   開始の空白   = 開始時刻の連続する 2 件の差の最大。スパイク中だけ大きい場合は、JMeter（負荷をかける側）の一時停止の兆候
function Get-SpikeAnalysis($A, $D, $opt, $z) {
    $L = $A.L
    $nSec = [int]$z.NSec
    $baseSec = [long][Math]::Floor($z.Base / 1000)
    $R = @{ Available = $true; Reason = ''; Fixed = ([int]$opt.SlowMs -gt 0); SlowMs = [int]$opt.SlowMs; NSec = $nSec; Base = [long]$z.Base
        Events = (New-Object System.Collections.Generic.List[object]); HasLatency = [bool]$D.Has.Latency; HasConnect = [bool]$D.Has.Connect; HasTh = [bool]$z.HasTh
        Period = $null; PeriodShare = $null; PeriodMatched = 0; IntervalMedian = $null; IntervalTop = (New-Object System.Collections.Generic.List[object])
        PhaseSec = $null; PhaseShare = $null; PhaseCount = 0; SummSlot = $null; SummSlotShare = $null; StallEvents = 0; GapBase = $null; GapSpike = $null; Util = $null; Window = $null
        Ttl = [double]$opt.Ttl; TtlSrc = [string]$opt.TtlSrc; SummInt = [int]$opt.SummInt; Gran = [double]$opt.Gran; GranSrc = [string]$opt.GranSrc
        Labels = (New-Object System.Collections.Generic.List[object]); Groups = (New-Object System.Collections.Generic.List[object]) }
    $secN = $z.SecN; $secSlow = $z.SecSlow
    # ---- 遅延サンプル（全体）とスパイクの秒
    $slowTot = 0L; $slowNew = 0L; $slowEl = 0.0; $cnPos = 0.0; $sumEl = 0.0
    for ($k = 0; $k -lt $L; $k++) { $slowTot += $z.LabSlow[$k]; $slowNew += $z.LabSlowNew[$k]; $slowEl += $z.LabSlowEl[$k]; $cnPos += $D.LCnPos[$k]; $sumEl += $D.LSum[$k] }
    $R.SlowTotal = $slowTot
    $R.SlowRatio = $slowTot / [double]$A.N
    $R.SlowAvg = $(if ($slowTot -gt 0) { $slowEl / $slowTot } else { $null })
    $R.NewAll = $cnPos / [double]$A.N
    $R.NewSlow = $(if ($slowTot -gt 0) { $slowNew / [double]$slowTot } else { $null })
    # スパイクの秒: 遅延サンプルが 3 件以上・その秒の 10% 以上で、偶然では起きにくい件数（スパイク以外の時間の遅延の割合 × その秒の件数 = λ に
    # 対して λ + 4√λ + 1 件以上）の秒。ばらばらに起きる遅延（スレッドごとの再接続など）が、たまたま同じ秒に重なっただけの秒は数えない。
    # 1 回目は全体の遅延の割合で判定し、2 回目は 1 回目のスパイクの秒を除いた遅延の割合で判定し直す（スパイク自体で割合が上がるため）
    $isSp = New-Object bool[] $nSec
    $rBg = $R.SlowRatio
    $spSec = 0
    for ($pass = 0; $pass -lt 2; $pass++) {
        $spSec = 0
        for ($q = 0; $q -lt $nSec; $q++) {
            $isSp[$q] = $false
            $v = $secSlow[$q]
            if ($v -lt 3 -or ([long]$v * 10L) -lt [long]$secN[$q]) { continue }
            $lam = $secN[$q] * $rBg
            if ($v -ge $lam + 4.0 * [Math]::Sqrt($lam) + 1.0) { $isSp[$q] = $true; $spSec++ }
        }
        if ($pass -eq 0) {
            $nOut = 0L; $sOut = 0L
            for ($q = 0; $q -lt $nSec; $q++) { if (-not $isSp[$q]) { $nOut += $secN[$q]; $sOut += $secSlow[$q] } }
            if ($nOut -gt 0) { $rBg = $sOut / [double]$nOut }
        }
    }
    $R.BgRatio = $rBg
    $R.SpikeSeconds = $spSec
    $R.IsSpike = $isSp
    # ---- スパイク（間の 1 秒の空きまでは同じスパイク）
    $cur = $null
    for ($q = 0; $q -lt $nSec; $q++) {
        if (-not $isSp[$q]) { continue }
        if ($null -ne $cur -and ($q - $cur.E) -le 2) { $cur.E = $q } else { $cur = @{ S = $q; E = $q }; $R.Events.Add($cur) }
    }
    $nEv = $R.Events.Count
    # スパイクごとの集計と、スパイク中（各スパイクの最初～最後の秒）の API 別の件数・遅延の件数
    $labSpN = New-Object long[] ([Math]::Max(1, $L)); $labSpSlow = New-Object long[] ([Math]::Max(1, $L))
    $inSp = New-Object bool[] $nSec
    $slowInSp = 0L; $slowInSpEl = 0.0; $spMax = 0
    foreach ($ev in $R.Events) {
        $nn = 0L; $ns = 0L; $nsNew = 0L; $se = 0.0; $sc = 0.0; $sl = 0.0; $mx = 0; $smx = 0; $pk = $ev.S; $pkv = -1
        $labCnt = $null
        if ($z.SecLab) { $labCnt = New-Object long[] $L }
        for ($q = $ev.S; $q -le $ev.E; $q++) {
            $inSp[$q] = $true
            $nn += $secN[$q]; $ns += $secSlow[$q]; $nsNew += $z.SecSlowNew[$q]
            $se += $z.SecSlowEl[$q]; $sc += $z.SecSlowCn[$q]; $sl += $z.SecSlowLt[$q]
            if ($z.SecMax[$q] -gt $mx) { $mx = $z.SecMax[$q] }
            if ($z.SecSlowMax[$q] -gt $smx) { $smx = $z.SecSlowMax[$q] }
            if ($secSlow[$q] -gt $pkv) { $pkv = $secSlow[$q]; $pk = $q }
            if ($z.SecLab) {
                $o0 = $q * $L
                for ($k = 0; $k -lt $L; $k++) {
                    $labSpN[$k] += $z.SecLabN[$o0 + $k]
                    $v = $z.SecLabSlow[$o0 + $k]
                    if ($v -gt 0) { $labCnt[$k] += $v; $labSpSlow[$k] += $v }
                }
            }
        }
        $slowInSp += $ns; $slowInSpEl += $se
        # スパイク中の遅延サンプルの最大（API ごとの基準のため、最大のリクエストが遅延サンプルとは限らない）
        if ($smx -gt $spMax) { $spMax = $smx }
        $ev.N = $nn; $ev.Slow = $ns; $ev.SlowNew = $nsNew; $ev.Max = $mx; $ev.SlowMax = $smx; $ev.Peak = $pk
        $ev.PeakMs = [long]$z.Base + [long]$pk * 1000
        $ev.Som = [int](($baseSec + $pk) % 60)
        $ev.Dur = $ev.E - $ev.S + 1
        $ev.SlowAvg = $null; $ev.SlowCn = $null; $ev.SlowWait = $null; $ev.NewShare = $null
        if ($ns -gt 0) { $ev.SlowAvg = $se / $ns; $ev.SlowCn = $sc / $ns; $ev.SlowWait = [Math]::Max(0.0, ($sl - $sc) / $ns); $ev.NewShare = $nsNew / [double]$ns }
        $ev.Gap = $null; $ev.StartGap = $null; $ev.Stall = $false
        # 遅延の多い API（上位 3 つ）と、遅延のあった API・集計グループ
        $ev.Top = New-Object System.Collections.Generic.List[object]
        $ev.NLab = 0
        $ev.Groups = New-Object System.Collections.Generic.List[string]
        if ($labCnt) {
            $used = @{}
            for ($k = 0; $k -lt $L; $k++) {
                if ($labCnt[$k] -le 0) { continue }
                $ev.NLab++
                $g0 = [string]$D.LInfo[$k].Cont
                if ($g0 -and $g0 -ne '-' -and -not $ev.Groups.Contains($g0)) { $ev.Groups.Add($g0) }
            }
            for ($t3 = 0; $t3 -lt 3; $t3++) {
                $bestK = -1; $bestV = 0L
                for ($k = 0; $k -lt $L; $k++) { if ($labCnt[$k] -gt $bestV -and -not $used.ContainsKey($k)) { $bestV = $labCnt[$k]; $bestK = $k } }
                if ($bestK -lt 0) { break }
                $used[$bestK] = $true
                $ev.Top.Add(@($bestK, $bestV))
            }
        }
    }
    $R.InSpike = $inSp
    $R.SlowInSpike = $slowInSp
    $R.SpikeShare = $(if ($slowTot -gt 0) { $slowInSp / [double]$slowTot } else { $null })
    $R.SpikeSlowAvg = $(if ($slowInSp -gt 0) { $slowInSpEl / $slowInSp } else { $null })
    $R.SpikeMax = $spMax
    # ---- 間隔・周期（スパイクの山の時刻の間隔。秒）
    for ($k = 1; $k -lt $nEv; $k++) { $R.Events[$k].Gap = $R.Events[$k].Peak - $R.Events[$k - 1].Peak }
    if ($nEv -ge 3) {
        $ivs = New-Object 'System.Collections.Generic.List[long]'
        for ($k = 1; $k -lt $nEv; $k++) { $ivs.Add([long]$R.Events[$k].Gap) }
        $R.IntervalMedian = (Get-Quantiles $ivs).P50
        $cnt = @{}
        foreach ($d0 in $ivs) { if ($cnt.ContainsKey($d0)) { $cnt[$d0]++ } else { $cnt[$d0] = 1 } }
        foreach ($kv in (@($cnt.GetEnumerator()) | Sort-Object @{ Expression = { - $_.Value } }, @{ Expression = { $_.Key } } | Select-Object -First 10)) {
            $R.IntervalTop.Add(@([long]$kv.Key, [int]$kv.Value, ($kv.Value / [double]$ivs.Count)))
        }
        if ($nEv -ge 4) {
            # 候補の周期 c（3～1800 秒）ごとに、間隔が c の 1～4 倍 ± 5%（最小 1 秒）に入る数を数える。最大の数の 95% 以上の候補の
            # うち最も長いものを選び（c / 2・c / 3 など約数の候補ではなく）、当てはまった間隔 ÷ 倍数の平均で周期を求め直す
            $maxLag = 1800
            $hl = $maxLag * 5 + 2
            $hist = New-Object int[] $hl
            foreach ($d0 in $ivs) { if ($d0 -ge 0 -and $d0 -lt $hl) { $hist[[int]$d0]++ } }
            $pre = New-Object int[] ($hl + 1)
            for ($k = 0; $k -lt $hl; $k++) { $pre[$k + 1] = $pre[$k] + $hist[$k] }
            $scores = New-Object int[] ($maxLag + 1)
            $best = 0
            for ($c = 3; $c -le $maxLag; $c++) {
                $sc0 = 0
                for ($m = 1; $m -le 4; $m++) {
                    $ctr = $c * $m
                    # 間隔は整数秒。実数の ±5% に入る整数を、周期の再推定と同じ条件で数える。
                    $tol = [Math]::Max(1, [int][Math]::Floor($ctr * 0.05))
                    $lo = $ctr - $tol; $hi = $ctr + $tol
                    if ($hi -ge $hl) { $hi = $hl - 1 }
                    if ($lo -gt $hi) { continue }
                    $sc0 += $pre[$hi + 1] - $pre[$lo]
                }
                $scores[$c] = $sc0
                if ($sc0 -gt $best) { $best = $sc0 }
            }
            if ($best -gt 0) {
                $cBest = 0
                for ($c = $maxLag; $c -ge 3; $c--) { if ($scores[$c] -ge 0.95 * $best) { $cBest = $c; break } }
                $sumP = 0.0; $nm = 0
                foreach ($d0 in $ivs) {
                    $m = [int][Math]::Round($d0 / [double]$cBest)
                    if ($m -lt 1 -or $m -gt 4) { continue }
                    if ([Math]::Abs($d0 - $cBest * $m) -le [Math]::Max(1.0, $cBest * $m * 0.05)) { $sumP += $d0 / [double]$m; $nm++ }
                }
                if ($nm -gt 0) {
                    $per = $sumP / $nm
                    $hit = 0
                    foreach ($d0 in $ivs) {
                        $m = [int][Math]::Round($d0 / $per)
                        if ($m -lt 1 -or $m -gt 4) { continue }
                        if ([Math]::Abs($d0 - $per * $m) -le [Math]::Max(1.0, $per * $m * 0.05)) { $hit++ }
                    }
                    $R.PeriodMatched = $hit
                    $R.PeriodShare = $hit / [double]$ivs.Count
                    if ($R.PeriodShare -ge 0.6) { $R.Period = $per }
                }
            }
        }
    }
    # ---- 毎分の何秒目か（時刻の秒ごとの件数・遅延の件数・スパイクの山の数）
    $somN = New-Object long[] 60; $somSlow = New-Object long[] 60; $somEv = New-Object int[] 60
    for ($q = 0; $q -lt $nSec; $q++) { $so = [int](($baseSec + $q) % 60); $somN[$so] += $secN[$q]; $somSlow[$so] += $secSlow[$q] }
    foreach ($ev in $R.Events) { $somEv[$ev.Som]++ }
    $R.SomN = $somN; $R.SomSlow = $somSlow; $R.SomEv = $somEv
    if ($nEv -ge 3) {
        # 山が最も多く集まる 3 秒（前後 1 秒）の幅。同じ数なら、中心の秒の山が多い方（山の秒そのものを中心にする）
        $bw = 0; $bc = -1; $bcc = -1
        for ($w0 = 0; $w0 -lt 60; $w0++) {
            $c3 = $somEv[($w0 + 59) % 60] + $somEv[$w0] + $somEv[($w0 + 1) % 60]
            $cc0 = $somEv[$w0]
            if ($c3 -gt $bc -or ($c3 -eq $bc -and $cc0 -gt $bcc)) { $bc = $c3; $bcc = $cc0; $bw = $w0 }
        }
        $R.PhaseSec = $bw; $R.PhaseCount = $bc; $R.PhaseShare = $bc / [double]$nEv
        # summariser の区切り（時刻の summariser.interval 秒ごと）のどれに山が入るか
        $si0 = $R.SummInt
        if ($si0 -gt 0 -and $si0 -lt 60 -and (60 % $si0) -eq 0) {
            $slots = [int](60 / $si0)
            $scn = New-Object int[] $slots
            foreach ($ev in $R.Events) { $scn[[int][Math]::Floor($ev.Som / $si0)]++ }
            $bi = 0
            for ($k = 1; $k -lt $slots; $k++) { if ($scn[$k] -gt $scn[$bi]) { $bi = $k } }
            $R.SummSlot = $bi; $R.SummSlotShare = $scn[$bi] / [double]$nEv
        }
    }
    # ---- リクエストの開始の空白（JMeter 側の一時停止の兆候）。送信元（複数 ZIP のマージでは ZIP）ごとに開始時刻を並べて調べる
    $thrCount = [double]$A.MaxThreads
    if ($thrCount -le 0 -and $z.HasTh) { $thrCount = [double]$D.ThTg.Count }
    $spanMs = [double]($A.Total.LastEnd - $A.Total.First)
    if ($thrCount -gt 0 -and $spanMs -gt 0) { $R.Util = $sumEl / ($thrCount * $spanMs) }
    if ($nEv -gt 0 -and $null -ne $z.Ts) {
        $starts = New-Object System.Collections.Generic.List[object]
        $tsA = $z.Ts
        if ($z.MultiSrc -and $null -ne $z.Src) {
            $lists = @{}
            $srcA = $z.Src
            for ($k = 0; $k -lt $tsA.Length; $k++) {
                $s0 = [int]$srcA[$k]
                if (-not $lists.ContainsKey($s0)) { $lists[$s0] = New-Object 'System.Collections.Generic.List[long]' }
                $lists[$s0].Add($tsA[$k])
            }
            foreach ($s0 in @($lists.Keys | Sort-Object)) { $arr = $lists[$s0].ToArray(); [Array]::Sort($arr); $starts.Add($arr) }
        } else {
            $arr = New-Object long[] $tsA.Length
            [Array]::Copy($tsA, $arr, $tsA.Length)
            [Array]::Sort($arr)
            $starts.Add($arr)
        }
        # 基準: スパイクの前後 2 秒を除く、2 件以上の秒から最大 200 秒を等間隔に選び、その 1 秒間の開始の空白の最大の中央値（送信元ごと）
        $cand = New-Object 'System.Collections.Generic.List[int]'
        for ($q = 0; $q -lt $nSec; $q++) {
            if ($secN[$q] -lt 2) { continue }
            $near = $false
            for ($d0 = -2; $d0 -le 2; $d0++) { $q2 = $q + $d0; if ($q2 -ge 0 -and $q2 -lt $nSec -and $inSp[$q2]) { $near = $true; break } }
            if (-not $near) { $cand.Add($q) }
        }
        $step = [Math]::Max(1, [int][Math]::Ceiling($cand.Count / 200.0))
        $baseGaps = New-Object object[] $starts.Count
        $allBase = New-Object 'System.Collections.Generic.List[long]'
        for ($si = 0; $si -lt $starts.Count; $si++) {
            $gl = New-Object 'System.Collections.Generic.List[long]'
            for ($k = 0; $k -lt $cand.Count; $k += $step) {
                $f0 = [long]$z.Base + [long]$cand[$k] * 1000
                $g0 = Get-StartGapMs $starts[$si] $f0 ($f0 + 999)
                if ($null -ne $g0) { $gl.Add([long]$g0); $allBase.Add([long]$g0) }
            }
            $qq = Get-Quantiles $gl
            $baseGaps[$si] = $(if ($qq.N -gt 0) { [double]$qq.P50 } else { $null })
        }
        if ($allBase.Count -gt 0) { $R.GapBase = (Get-Quantiles $allBase).P50 }
        $evGaps = New-Object 'System.Collections.Generic.List[long]'
        $stall = 0
        foreach ($ev in $R.Events) {
            # スパイクの 1 秒前から 1 秒後まで
            $f0 = [long]$z.Base + [long]$ev.S * 1000 - 1000
            $t0 = [long]$z.Base + [long]($ev.E + 2) * 1000 - 1
            $gMax = $null; $flag = $false
            for ($si = 0; $si -lt $starts.Count; $si++) {
                $g0 = Get-StartGapMs $starts[$si] $f0 $t0
                if ($null -eq $g0) { continue }
                if ($null -eq $gMax -or $g0 -gt $gMax) { $gMax = $g0 }
                if ($null -ne $baseGaps[$si] -and $g0 -ge [Math]::Max(300.0, 4.0 * [double]$baseGaps[$si])) { $flag = $true }
            }
            $ev.StartGap = $gMax
            $ev.Stall = $flag
            if ($flag) { $stall++ }
            if ($null -ne $gMax) { $evGaps.Add([long]$gMax) }
        }
        $R.StallEvents = $stall
        if ($evGaps.Count -gt 0) { $R.GapSpike = (Get-Quantiles $evGaps).P50 }
    }
    # 一時停止の兆候: スパイクの半数以上（2 回以上）で開始が止まり、スレッドの多くが応答待ちではない（使用率 50% 以下）
    $R.StallSuspect = ($nEv -ge 2 -and $R.StallEvents -ge 2 -and $R.StallEvents -ge 0.5 * $nEv -and ($null -eq $R.Util -or $R.Util -le 0.5))
    # ---- スレッドごとの新規接続・遅延の間隔（ミリ秒）と、httpclient4.time_to_live との一致
    $R.IvNew = Get-Quantiles $z.IvNew
    $R.IvSlow = Get-Quantiles $z.IvSlow
    $R.TtlShare = $null; $R.TtlMatch = $false; $R.TtlLo = $null; $R.TtlHi = $null
    if ($R.IvNew.N -gt 0 -and $R.Ttl -gt 0) {
        # 接続は time_to_live を過ぎた後の最初の送信で作り直されるため、間隔は time_to_live ～ time_to_live + 送信の間隔になる
        $R.TtlLo = $R.Ttl * 0.95; $R.TtlHi = $R.Ttl * 1.25 + 5000
        $hit = 0
        foreach ($v in $R.IvNew.Arr) { if ($v -ge $R.TtlLo -and $v -le $R.TtlHi) { $hit++ } }
        $R.TtlShare = $hit / [double]$R.IvNew.N
        $R.TtlMatch = ($R.IvNew.N -ge 10 -and $R.IvNew.P50 -ge $R.TtlLo -and $R.IvNew.P50 -le $R.TtlHi)
    }
    $R.IvNew.Arr = $null; $R.IvSlow.Arr = $null
    # ---- API 別: 遅延の件数・割合、遅延と通常の平均の差（増分）の内訳（接続・処理待ち・受信）、新規接続の割合、スパイク中・外の遅延の割合
    $wN = 0.0; $wE = 0.0; $wC = 0.0; $wW = 0.0; $wR = 0.0
    for ($k = 0; $k -lt $L; $k++) {
        $nk = [double]$D.LN[$k]
        if ($nk -le 0) { continue }
        $sk = [double]$z.LabSlow[$k]
        $row = @{ Ix = $k; N = [long]$nk; Thr = $z.Thr[$k]; Slow = [long]$sk; SlowRate = $sk / $nk; SlowAvg = $null; NormAvg = $null; Inc = $null; IncCn = $null; IncWait = $null; IncRecv = $null
            NewSlow = $null; NewAll = $D.LCnPos[$k] / $nk; SpN = [long]$labSpN[$k]; SpSlow = [long]$labSpSlow[$k]; SpRate = $null; OutRate = $null; Part = $null }
        if ($sk -gt 0) { $row.NewSlow = $z.LabSlowNew[$k] / $sk; $row.SlowAvg = $z.LabSlowEl[$k] / $sk }
        $nn0 = $nk - $sk
        if ($nn0 -gt 0) { $row.NormAvg = ($D.LSum[$k] - $z.LabSlowEl[$k]) / $nn0 }
        if ($sk -gt 0 -and $nn0 -gt 0) {
            $mSlowCn = $z.LabSlowCn[$k] / $sk; $mSlowLt = $z.LabSlowLt[$k] / $sk; $mSlowEl = [double]$row.SlowAvg
            $mNormCn = ($D.LCn[$k] - $z.LabSlowCn[$k]) / $nn0; $mNormLt = ($D.LLt[$k] - $z.LabSlowLt[$k]) / $nn0; $mNormEl = [double]$row.NormAvg
            if (-not $R.HasConnect) { $mSlowCn = 0.0; $mNormCn = 0.0 }
            $row.Inc = $mSlowEl - $mNormEl
            $row.IncCn = $mSlowCn - $mNormCn
            $row.IncWait = ($mSlowLt - $mSlowCn) - ($mNormLt - $mNormCn)
            $row.IncRecv = ($mSlowEl - $mSlowLt) - ($mNormEl - $mNormLt)
            $wN += $sk; $wE += $row.Inc * $sk; $wC += $row.IncCn * $sk; $wW += $row.IncWait * $sk; $wR += $row.IncRecv * $sk
        }
        if ($z.SecLab) {
            if ($row.SpN -gt 0) { $row.SpRate = $row.SpSlow / [double]$row.SpN }
            $outN = [long]$row.N - [long]$row.SpN
            $outSlow = [long]$row.Slow - [long]$row.SpSlow
            if ($outN -gt 0) { $row.OutRate = $outSlow / [double]$outN }
            # スパイクで遅延した API: スパイク中の件数が 5 件以上で、スパイク中の遅延の割合が 10% 以上かつスパイク外の 3 倍以上
            # 3/5 (0.6) >= 3 * 1/5 (0.6000000000000001) が浮動小数点誤差で偽になるのを防ぐため、正確な積で比べる
            if ($nEv -gt 0 -and $row.SpN -ge 5) {
                $row.Part = (($row.SpSlow * 10L) -ge $row.SpN -and ($outN -le 0 -or ([decimal]$row.SpSlow * $outN) -ge ([decimal]3 * $outSlow * $row.SpN)))
            }
        }
        $R.Labels.Add($row)
    }
    $R.Inc = $null; $R.IncCn = $null; $R.IncWait = $null; $R.IncRecv = $null
    if ($wN -gt 0) { $R.Inc = $wE / $wN; $R.IncCn = $wC / $wN; $R.IncWait = $wW / $wN; $R.IncRecv = $wR / $wN }
    # 遅延の主な内訳: 増分（遅延と通常の平均の差）のうち最も大きいもの（Latency 列が無い JTL は判断しない。Connect 列が無い場合、処理待ちは接続を含む）
    $R.Cause = ''
    if ($null -ne $R.Inc -and $R.Inc -gt 0 -and $R.HasLatency) {
        $cConn = $(if ($R.HasConnect) { [double]$R.IncCn } else { 0.0 })
        $cWait = [double]$R.IncWait
        $cRecv = [double]$R.IncRecv
        if ($cConn -ge $cWait -and $cConn -ge $cRecv) { $R.Cause = 'connect' } elseif ($cWait -ge $cRecv) { $R.Cause = 'wait' } else { $R.Cause = 'recv' }
    }
    # 新規接続の遅延: 遅延サンプルの半数以上が新規接続で、全体の新規接続の割合の 2 倍以上
    $R.ConnSlow = ($R.HasConnect -and $slowTot -ge 20 -and ($slowNew * 2L) -ge $slowTot -and ([decimal]$slowNew * $A.N) -ge ([decimal]2 * [long]$cnPos * $slowTot))
    # ---- 集計グループ別（perf 構成の CONTAINER。2 つ以上ある場合）
    $grp = [ordered]@{}
    foreach ($row in $R.Labels) {
        $g0 = [string]$D.LInfo[$row.Ix].Cont
        if (-not $g0 -or $g0 -eq '-') { continue }
        if (-not $grp.Contains($g0)) { $grp[$g0] = @{ Name = $g0; N = 0L; Slow = 0L; SpN = 0L; SpSlow = 0L; Labels = (New-Object System.Collections.Generic.List[string]); SpRate = $null; OutRate = $null; Part = $null } }
        $gr = $grp[$g0]
        $gr.N += $row.N; $gr.Slow += $row.Slow; $gr.SpN += $row.SpN; $gr.SpSlow += $row.SpSlow
        $gr.Labels.Add([string]$D.Labels[$row.Ix])
    }
    if ($grp.Count -ge 2 -and $z.SecLab) {
        # 集計グループの名前の順（JTL の行の順に左右されない）
        foreach ($gr in @($grp.Values | Sort-Object -Property @{ Expression = { [string]$_.Name } })) {
            if ($gr.SpN -gt 0) { $gr.SpRate = $gr.SpSlow / [double]$gr.SpN }
            $outN = [long]$gr.N - [long]$gr.SpN
            $outSlow = [long]$gr.Slow - [long]$gr.SpSlow
            if ($outN -gt 0) { $gr.OutRate = $outSlow / [double]$outN }
            if ($nEv -gt 0 -and $gr.SpN -ge 5) {
                $gr.Part = (($gr.SpSlow * 10L) -ge $gr.SpN -and ($outN -le 0 -or ([decimal]$gr.SpSlow * $outN) -ge ([decimal]3 * $outSlow * $gr.SpN)))
            }
            $R.Groups.Add($gr)
        }
    }
    # ---- 1 秒ごとの推移を示す 10 分間（スパイクの山が最も多く入る 10 分間。全体が 10 分以内なら全体）
    $win = 600
    if ($nEv -gt 0) {
        if ($nSec -le $win) { $R.Window = @(0, ($nSec - 1)) }
        else {
            $bestCnt = -1; $bestStart = 0; $j = 0
            for ($k = 0; $k -lt $nEv; $k++) {
                $firstPeak = $R.Events[$k].Peak
                while ($j -lt $nEv -and $R.Events[$j].Peak -lt $firstPeak + $win) { $j++ }
                if (($j - $k) -gt $bestCnt) {
                    $bestCnt = $j - $k
                    # 最後の山が収まる範囲で、最初の山の前を最大 30 秒表示する。
                    $bestStart = [Math]::Max($firstPeak - 30, $R.Events[$j - 1].Peak - $win + 1)
                }
            }
            $st0 = [Math]::Max(0, [Math]::Min($bestStart, $nSec - $win))
            $R.Window = @($st0, ($st0 + $win - 1))
        }
    }
    return $R
}

# ============================================================================= 分析: perf 構成の集計 CSV
function Get-PerfRows($records, $plan = $null) {
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in $records) {
        $list.Add(@{ Stage = [int](ParseD $r['STAGE_NO']); Phase = [string]$r['PHASE']; WinStart = [string]$r['WINDOW_START']; WinEnd = [string]$r['WINDOW_END']
                WinSec = (ParseD $r['WINDOW_SEC']); RowType = [string]$r['ROW_TYPE']; ApiId = [string]$r['API_ID']; Cont = [string]$r['CONTAINER']; Cat = [string]$r['CATEGORY']
                Label = [string]$r['LABEL']; Factor = (ParseD $r['TARGET_FACTOR']); TargetTps = (ParseD $r['TARGET_TPS']); TargetCount = (ParseD $r['TARGET_COUNT'])
                ActualCount = (ParseD $r['ACTUAL_COUNT']); ActualTps = (ParseD $r['ACTUAL_TPS']); Dev = (ParseD $r['DEVIATION_PCT']); Judge = [string]$r['JUDGE']
                Err = (ParseD $r['ERROR_COUNT']); ErrPct = (ParseD $r['ERROR_PCT']); Avg = (ParseD $r['AVG_MS']); Min = (ParseD $r['MIN_MS']); P50 = (ParseD $r['P50_MS'])
                P90 = (ParseD $r['P90_MS']); P95 = (ParseD $r['P95_MS']); P99 = (ParseD $r['P99_MS']); Max = (ParseD $r['MAX_MS']); AvgLat = (ParseD $r['AVG_LATENCY_MS'])
                AvgCon = (ParseD $r['AVG_CONNECT_MS']); PmTarget = (ParseD $r['PER_MIN_TARGET']); PmMin = (ParseD $r['PER_MIN_MIN']); PmMax = (ParseD $r['PER_MIN_MAX'])
                PmDev = (ParseD $r['PER_MIN_MAX_DEV_PCT']); Source = 'perf_summary' })
    }
    if ($plan) {
        # Z01 は目標を件/秒で小数 4 桁、件数で小数 1 桁に丸める（String.format。0.5 は 0 から遠い側）。
        # 元の CSV 行はそのまま表示し、両方の値と整合するときだけ、同じ送信元の計画から合算用の値を復元する。
        # 偶数への丸めだと 0.02625 件/秒が 0.0262、0.05 件が 0.0 になり、表示（0.0263・0.1）と一致せず復元できない。
        $byLabel = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        foreach ($pa in $plan.Apis) { $byLabel[$pa.Label] = $pa }
        foreach ($row in $list) {
            if ($row.RowType -ne 'API' -or $null -eq $row.Factor -or $row.WinSec -le 0) { continue }
            $pa = $null
            if (-not $byLabel.TryGetValue($row.Label, [ref]$pa) -or $pa.Tps -ne ($pa.RatePh / 3600.0)) { continue }
            $target = $pa.Tps * $row.Factor
            if ((Round-HalfUp $target 4) -eq $row.TargetTps -and (Round-HalfUp ($target * $row.WinSec) 1) -eq $row.TargetCount) {
                $row.PlanTps = $target
            }
        }
    }
    return , $list
}
# perf_windows の行 → 区間（ステージ・種類・負荷倍率・開始 / 終了時刻）の一覧
# 区間の秒数（Sec）は START_MS / END_MS（ミリ秒）から求める。DURATION_SEC は C01 が切り捨てた整数秒のため、途中で締めた区間
# （perf_manual の中止の指示で区切った評価区間など。20.9 秒 → 20）では件/秒・目標件数がずれ、判定が変わることがある（Z01 の集計 CSV は
# 実際の秒数で計算する）。ミリ秒の列が無い・DURATION_SEC と合わない（切り捨てた値でない）場合は DURATION_SEC のまま
function Get-PerfWindows($records) {
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in $records) {
        $sec = ParseD $r['DURATION_SEC']
        $sMs = ParseD $r['START_MS']; $eMs = ParseD $r['END_MS']
        # ミリ秒が無い行を 0（1970-01-01）にすると、統合時に最も早い開始時刻として採用され、区間の開始が消える。
        $startMs = $null; $endMs = $null
        if ($null -ne $sMs -and $null -ne $eMs -and $sMs -gt 0 -and $eMs -ge $sMs) {
            $exact = ($eMs - $sMs) / 1000.0
            if ($null -eq $sec -or [Math]::Floor($exact) -eq $sec) { $sec = $exact }
            $startMs = [long]$sMs; $endMs = [long]$eMs
        }
        $list.Add(@{ Stage = [int](ParseD $r['STAGE_NO']); Phase = [string]$r['PHASE']; Fm0 = (ParseD $r['FACTOR_M_START']); Fm1 = (ParseD $r['FACTOR_M_END'])
                Fb0 = (ParseD $r['FACTOR_B_START']); Fb1 = (ParseD $r['FACTOR_B_END']); Start = [string]$r['START']; End = [string]$r['END']; Sec = $sec
                StartMs = $startMs; EndMs = $endMs })
    }
    return , $list
}
# 集計 CSV の行から、指定したパーセンタイルの値を取り出す
function Get-PercentileField($row, [int]$pct) {
    switch ($pct) { 50 { return $row.P50 } 95 { return $row.P95 } 99 { return $row.P99 } default { return $row.P90 } }
}
# 判定対象は評価区間だけ。件数や秒数の欠損は実績 0 件と区別する。
function Set-PerfJudge($row, [double]$tol) {
    $row.Dev = $null
    $row.Judge = if ($row.Phase -eq 'EVAL') { '-' } else { '参考（評価区間外）' }
    if ($null -eq $row.ActualTps -or $row.TargetTps -le 0) { return }
    # 1.05 件/秒と 1 件/秒の差が 5.000000000000004% などになる演算誤差を除く。
    # Excel の表示桁（小数 2 桁）では丸めず、許容範囲のすぐ外の値も判別する。
    $row.Dev = [Math]::Round(($row.ActualTps - $row.TargetTps) / $row.TargetTps * 100.0, 12)
    if ($row.Phase -ne 'EVAL' -or $null -eq $row.TargetCount) { return }
    if ([Math]::Round([double]$row.TargetCount, 12) -lt 20) { $row.Judge = '参考（目標件数20件未満）' }
    elseif ([Math]::Abs($row.Dev) -le $tol) { $row.Judge = 'OK' }
    else { $row.Judge = 'NG' }
}
# perf_summary の ACTUAL_TPS（小数 4 桁）を、実績件数 ÷ 区間長から復元する（端数のある区間などで 4 桁一致しない場合は ACTUAL_TPS のまま）
function Get-RestoredPerfTps($row) {
    $rate = $row.ActualTps
    if ($row.Source -ne 'perf_summary(merged)' -and $null -ne $row.WinSec) {
        $restored = if ($row.WinSec -gt 0) { Div $row.ActualCount $row.WinSec } else { $null }
        if ($null -eq $row.ActualTps -or ($null -ne $restored -and (Round-HalfUp $restored 4) -eq (Round-HalfUp $row.ActualTps 4))) {
            $rate = $restored
        }
    }
    return $rate
}
# API・ステージ・小計で同じ規則を使う。合算に必要な値が一部だけ欠ける場合も、0 で補わない。
function Get-PerfTotal($rows, [string]$phase, [double]$tol) {
    $total = @{ Phase = $phase; TargetTps = 0.0; TargetCount = 0.0; ActualTps = 0.0; ActualCount = 0.0; Err = 0.0
        ErrPct = $null; Avg = 0.0; AvgLat = 0.0; AvgCon = 0.0; Min = $null; Max = $null
        P50 = $null; P90 = $null; P95 = $null; P99 = $null }
    $missingMin = $false; $missingMax = $false
    $averages = @('Avg', 'AvgLat', 'AvgCon')
    foreach ($row in $rows) {
        foreach ($key in @('TargetTps', 'TargetCount', 'ActualCount', 'Err')) {
            $value = $row[$key]
            if ($null -ne $row.PlanTps) {
                if ($key -eq 'TargetTps') { $value = $row.PlanTps }
                elseif ($key -eq 'TargetCount') { $value = $row.PlanTps * $row.WinSec }
            }
            if ($null -eq $value) { $total[$key] = $null }
            elseif ($null -ne $total[$key]) { $total[$key] += $value }
        }
        # perf_summary の ACTUAL_TPS は小数 4 桁。各送信元の実績件数と区間長から復元して加算する。
        # 統合済みの行は、送信元ごとに区間長が違う場合があるため、そのまま用いる。
        $rate = Get-RestoredPerfTps $row
        if ($null -eq $rate) { $total.ActualTps = $null }
        elseif ($null -ne $total.ActualTps) { $total.ActualTps += $rate }
        if ($row.ActualCount -gt 0) {
            foreach ($key in $averages) {
                if ($null -eq $row[$key]) { $total[$key] = $null }
                elseif ($null -ne $total[$key]) { $total[$key] += $row[$key] * $row.ActualCount }
            }
            if ($null -eq $row.Min) { $missingMin = $true }
            elseif ($null -eq $total.Min -or $row.Min -lt $total.Min) { $total.Min = $row.Min }
            if ($null -eq $row.Max) { $missingMax = $true }
            else { $total.Max = MaxOf $total.Max $row.Max }
        }
    }
    if ($missingMin -or $null -eq $total.ActualCount) { $total.Min = $null }
    if ($missingMax -or $null -eq $total.ActualCount) { $total.Max = $null }
    foreach ($key in $averages) { $total[$key] = Div $total[$key] $total.ActualCount }
    if ($total.ActualCount -gt 0 -and $null -ne $total.Err) { $total.ErrPct = $total.Err * 100.0 / $total.ActualCount }
    Set-PerfJudge $total $tol
    return $total
}
function Get-PerfRowsFromJtl($A, $D, $windows, $plan, [double]$tol) {
    # perf_summary が無い場合: JTL の評価区間（EVAL）から API 別の件数・件/秒・応答時間を求め、実行計画の送信量と比べる（参考値）
    $list = New-Object System.Collections.Generic.List[object]
    if (-not $A.Stage -or -not $windows) { return , $list }
    # 実行計画には SEND_ONLY の対象だけが載る。JTL に 1 件もない予定 API も評価する。
    $labels = New-Object 'System.Collections.Generic.List[string]'
    $labels.AddRange($D.Labels)
    $planByLabel = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    if ($plan) {
        foreach ($pa in $plan.Apis) {
            if (-not $planByLabel.ContainsKey($pa.Label) -and -not $D.LabelIx.ContainsKey($pa.Label)) { $labels.Add($pa.Label) }
            $planByLabel[$pa.Label] = $pa
        }
    }
    foreach ($w in $windows) {
        if ($w.Phase -ne 'EVAL') { continue }
        foreach ($lbl in $labels) {
            $x = $null
            $apiId = ''; $cont = ''; $cat = ''
            if ($D.LabelIx.ContainsKey($lbl)) {
                $k = $D.LabelIx[$lbl]
                $x = $A.Stage.Label[($w.Stage * $A.Stage.L + $k)]
                $info = $D.LInfo[$k]
                $apiId = $info.Api; $cont = $info.Cont; $cat = $info.Cat
            }
            $pa = $null
            if ($planByLabel.TryGetValue($lbl, [ref]$pa)) {
                if ($pa.Cont) { $cont = $pa.Cont }
                if ($pa.Cat) { $cat = $pa.Cat }
                if (-not $apiId -and $lbl -match '^([A-Za-z0-9]+)_') { $apiId = $Matches[1] }
            }
            $fac = $w.Fm0; $facEnd = $w.Fm1
            if ($cat -eq '背景') { $fac = $w.Fb0; $facEnd = $w.Fb1 }
            if ($null -eq $fac) { $fac = $facEnd } elseif ($null -ne $facEnd) { $fac = ($fac + $facEnd) / 2.0 }
            $tgt = $null
            if ($pa -and $null -ne $fac) { $tgt = $pa.Tps * $fac }
            $cnt = 0L
            if ($x) { $cnt = $x.N }
            $act = $null
            if ($w.Sec -gt 0) { $act = $cnt / [double]$w.Sec }
            $row = @{ Stage = $w.Stage; Phase = 'EVAL'; WinStart = $w.Start; WinEnd = $w.End; WinSec = $w.Sec; RowType = 'API'; ApiId = $apiId
                Cont = $cont; Cat = $cat; Label = $lbl; Factor = $fac; TargetTps = $tgt; TargetCount = $null; ActualCount = $cnt
                ActualTps = $act; Err = 0L; ErrPct = $null; Avg = $null; Min = $null; P50 = $null; P90 = $null; P95 = $null; P99 = $null; Max = $null
                AvgLat = $null; AvgCon = $null; PmTarget = $null; PmMin = $null; PmMax = $null; PmDev = $null; Source = 'JTL' }
            if ($null -ne $tgt -and $w.Sec -gt 0) { $row.TargetCount = $tgt * $w.Sec }
            Set-PerfJudge $row $tol
            if ($x) { $row.Err = $x.Err; $row.ErrPct = $x.Err * 100.0 / $x.N; $row.Avg = $x.Avg; $row.P50 = $x.P50; $row.P90 = $x.P90; $row.P95 = $x.P95; $row.P99 = $x.P99; $row.Max = $x.Max }
            $list.Add($row)
        }
    }
    return , $list
}

# ============================================================================= 分析: 問題点・総合判定
function Add-Finding($A, [string]$sev, [string]$area, [string]$target, [string]$text, [string]$action) {
    $A.Findings.Add(@{ Sev = $sev; Area = $area; Target = $target; Text = $text; Action = $action })
}
$script:SevOrder = @{ '重大' = 0; '警告' = 1; '注意' = 2; '情報' = 3 }
$script:ClassAdvice = @{
    'E5XX' = 'サーバ内部のエラーです。同じ時刻のアプリケーション・Web/AP サーバ・DB のログで例外やリソース不足（接続プール・スレッド・メモリ）を確認してください。'
    'E4XX' = 'リクエストが受け付けられていません。401/403 は認証（トークンの期限切れ・権限）、404 は URL、400/422 は送信データ、429 は流量制限を確認してください。'
    'E3XX' = 'リダイレクトの応答です。URL の誤り（末尾の / や http/https）、またはログインページへの転送（認証切れ）を確認してください。'
    'EASR' = '応答は返っていますが、期待した内容（ステータス・文字列・JSON の値）と異なります。期待値・テストデータ、またはエラー時の応答内容を確認してください。'
    'EDUR' = '応答時間の上限（応答時間検証）を超えたため失敗として記録されています。遅い応答の原因（サーバの処理・待ち）を確認してください。'
    'ETMO' = '応答または接続がタイムアウトしました。サーバの過負荷・処理の停止、または RESPONSE_TIMEOUT / CONNECT_TIMEOUT の値を確認してください。'
    'ECON' = '接続が拒否・切断されました。サーバ・ロードバランサの停止や接続数の上限、KeepAlive のタイムアウトの不一致を確認してください。'
    'ENET' = '名前解決または TLS（証明書・プロトコル）のエラーです。HOST の設定・DNS・証明書を確認してください。'
    'EOTH' = 'エラーのメッセージ（エラー分析シート）を確認してください。応答コードが「Non HTTP response code: 例外の名前」の場合は、応答を受け取る前に失敗しています（URISyntaxException・IllegalArgumentException は、URL に置換されていない変数 ${…} や URL に使えない文字がある場合に発生します）。'
}
# その API で最も件数の多いエラーの種類
function Get-TopErrorOfLabel($D, [int]$li) {
    $best = $null
    $bc = 0L
    foreach ($g in $D.Errors.Values) {
        $c = 0L
        if ($g.ByLabel.TryGetValue($li, [ref]$c) -and $c -gt $bc) { $bc = $c; $best = $g }
    }
    return $best
}
# エラーの種類の表示用の名前（分類 + 応答コード + メッセージ）
function Get-ErrorTitle($g) {
    $t = $script:ErrClasses[$g.Cls]
    if ($g.Code) { $t += ' ' + $g.Code }
    if ($g.Msg -and $g.Msg -ne $g.Code) { $t += ' ' + $g.Msg }
    return (OneLine $t 120)
}
# 前半・後半の比較（Compare-Thirds の結果）が劣化（R10: 後半 ≧ 前半 × 1.2 かつ差 30 ms 以上）か。
# 問題点（警告）・判定基準と結果・ポイントで同じ条件を使う
function Test-RtDegraded($r) {
    if ($null -eq $r -or $null -eq $r.RtRatio) { return $false }
    return ([Math]::Round($r.RtRatio, 12) -ge 1.2 -and [Math]::Round(($r.AvgLast - $r.AvgFirst), 12) -ge 30)
}
# 前半・後半を比較しなかった区間と理由（Get-Analysis の ThirdsSkip）→「…のため評価していません」。無ければ ''
function Get-ThirdsSkipText($A) {
    $groups = New-Object System.Collections.Specialized.OrderedDictionary
    $hint = $false
    # ※ List[object] を @( ) で配列にすると「引数の型が一致しません」になる PowerShell があるため、そのまま列挙する（$null は 0 回）
    foreach ($s in $A.ThirdsSkip) {
        if ($null -eq $s -or -not $s.Why) { continue }
        $k = [string]$s.Why
        if (-not $groups.Contains($k)) { $groups.Add($k, (New-Object System.Collections.Generic.List[string])) }
        if ($s.Name) { $groups[$k].Add([string]$s.Name) }
        if ($s.Hint) { $hint = $true }
    }
    if ($groups.Count -eq 0) { return '' }
    # 同じ理由の区間はまとめる（例: ステージ1 評価区間・ステージ2 評価区間が 60 秒未満）
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($k in $groups.Keys) { $parts.Add((($groups[$k] -join '・') + $k)) }
    $txt = $parts -join '、'
    # 「無い」「入らない」で終わる理由は「ため」、「60 秒未満」「0 ms」「）」などで終わる理由は「のため」で続ける
    if ($txt.EndsWith('い')) { $txt += 'ため評価していません' } else { $txt += 'のため評価していません' }
    if ($hint) { $txt += '（-Interval で時系列の集計の間隔を短くすると、評価できる場合があります）' }
    return $txt
}
# 統計値から問題点・リスク（重大 / 警告 / 注意）と推奨される対応を洗い出す
function Get-Findings($A, $D, $ctx) {
    $opt = $ctx.Opt
    $P = [int]$opt.Pct
    $lim = [double]$opt.RtLimit
    $elim = [double]$opt.ErrLimit
    $T = $A.Total
    if ($A.Empty) {
        # 確認先は、このレポートに出力するものだけを案内する（jmeter.log が無ければログ分析シートに内容は無く、PERF のログは perf 構成だけ）
        $where = 'jmeter.log（JMeter の -j で出力したログ）の ERROR のメッセージ'
        if ($ctx.Log) {
            $where = 'ログ分析シートの ERROR のメッセージ'
            if ($ctx.Log.Perf.Count -gt 0) { $where = 'ログ分析シートの ERROR / PERF のメッセージ' }
        }
        if ($D.Bad -gt 0) {
            Add-Finding $A '重大' 'データ' '全体' ('結果ファイルから読み込めるリクエストがありません。形式が不正な ' + (N0 $D.Bad) + ' 行を集計から除外しました。') 'ファイルの末尾が途中で切れていないか、列の並びや日時・応答時間の形式が正しいかを確認してください。'
        } else {
            Add-Finding $A '重大' 'データ' '全体' '結果ファイルにリクエストの記録がありません。試験の実行状況と、結果の出力先を確認してください。' ($where + 'を確認し、原因を取り除いてから再実行してください。')
        }
    } else {
        # ---- エラー率
        if ($T.ErrPct -gt $elim) {
            Add-Finding $A '重大' 'エラー' '全体' ('全体のエラー率が ' + (Pc $T.ErrRate) + '（' + (N0 $T.Err) + ' 件 / ' + (N0 $T.N) + ' 件）で、基準（' + $elim + '% 以下）を超えています。') 'エラー分析シートで、エラーの種類・発生した API・時間帯を確認し、原因を取り除いてから再試験してください。'
        } elseif ($T.Err -gt 0) {
            Add-Finding $A '警告' 'エラー' '全体' ('エラーが ' + (N0 $T.Err) + ' 件（' + (Pc $T.ErrRate) + '）発生しています（基準の ' + $elim + '% 以下は満たしています）。') 'エラーの原因が試験データ・試験環境によるものか、システムの問題かを切り分けてください。'
        } else {
            Add-Finding $A '情報' 'エラー' '全体' ('エラーは 0 件でした（集計対象の ' + (N0 $T.N) + ' 件を成功と判定）。') '-'
        }
        # API ごとのエラー率の超過（R03）: 表示は 15 API まで。表示しなかった API は、最後に表示した行に件数と名前を書く
        # （判定基準と結果の「エラー率が基準を超えた API」の件数と総合判定は全件で決める）
        $cntApi = 0
        $errLast = $null
        $errOmit = New-Object System.Collections.Generic.List[string]
        foreach ($s in $A.Labels) {
            if ($s.N -gt 0 -and $s.ErrPct -gt $elim) {
                if ($cntApi -ge 15) { $errOmit.Add([string]$s.Label); continue }
                $g = Get-TopErrorOfLabel $D $s.Ix
                $txt = 'エラー率 ' + (Pc $s.ErrRate) + '（' + (N0 $s.Err) + ' / ' + (N0 $s.N) + ' 件）。'
                $act = '-'
                if ($g) { $txt += '主なエラー: ' + (Get-ErrorTitle $g); $act = $script:ClassAdvice[$g.Cls] }
                Add-Finding $A '重大' 'エラー' $s.Label $txt $act
                $errLast = $A.Findings[$A.Findings.Count - 1]
                $cntApi++
            }
        }
        if ($errOmit.Count -gt 0 -and $errLast) {
            $names = @($errOmit | Select-Object -First 10) -join '、'
            if ($errOmit.Count -gt 10) { $names += ' ほか ' + ($errOmit.Count - 10) + ' 件' }
            if (-not $errLast.Text.EndsWith('。')) { $errLast.Text += '。' }
            $errLast.Text += 'このほか ' + (N0 $errOmit.Count) + ' 件の API（' + $names + '）もエラー率が基準を超えています。全件は API別統計シートの判定・コメントで確認できます。'
        }
        # エラーの種類ごとの説明
        $byCls = [ordered]@{}
        foreach ($g in $D.Errors.Values) { if ($byCls.Contains($g.Cls)) { $byCls[$g.Cls] += $g.Count } else { $byCls[$g.Cls] = $g.Count } }
        foreach ($cls in $script:ErrClasses.Keys) {
            if (-not $byCls.Contains($cls)) { continue }
            $sev = '注意'
            if ($cls -eq 'E5XX' -or $cls -eq 'ETMO' -or $cls -eq 'ECON') { $sev = '警告' }
            Add-Finding $A $sev 'エラー' $script:ErrClasses[$cls] ($script:ErrClasses[$cls] + ' が ' + (N0 $byCls[$cls]) + ' 件（エラー全体の ' + (Pc ($byCls[$cls] / [double]$T.Err) 1) + '）発生しています。') $script:ClassAdvice[$cls]
        }
        if ($A.Burst) {
            Add-Finding $A '注意' 'エラー' '全体' ('エラー ' + (N0 $T.Err) + ' 件のうち ' + (N0 $A.Burst.Count) + ' 件が ' + (FromEpoch $A.Burst.From).ToString('HH:mm:ss', $script:Inv) + ' ～ ' + (FromEpoch $A.Burst.To).ToString('HH:mm:ss', $script:Inv) + ' に集中しています。') '同じ時刻のサーバ側の事象（再起動・GC・バッチ処理・スケールイン・ネットワークの切断）を確認してください。'
        }
        # ---- 応答時間
        $over = New-Object System.Collections.Generic.List[object]
        $worst = $null
        foreach ($s in $A.Labels) {
            if ($s.N -le 0) { continue }
            if ($null -eq $worst -or $s.Pct -gt $worst.Pct) { $worst = $s }
            if ($s.Pct -gt $lim) {
                $over.Add($s)
                $act = 'サーバ側の処理時間（AP・DB・外部連携）を確認してください。'
                if ($D.Has.Latency -and $s.AvgLat -gt 0 -and ($s.Avg -le 0 -or [Math]::Round($s.AvgLat / $s.Avg, 12) -ge 0.8)) { $act = '応答が届き始めるまでの時間（Latency）が長くなっています。接続時間と照らし合わせ、サーバやデータベース、外部サービスの処理時間を確認してください。' }
                if ($D.Has.Connect -and $s.AvgCon -gt 0 -and ($s.Avg -le 0 -or [Math]::Round($s.AvgCon / $s.Avg, 12) -ge 0.3)) { $act = '接続の確立（Connect）に時間がかかっています。KeepAlive・TLS・ロードバランサの設定を確認してください。' }
                Add-Finding $A '重大' '応答時間' $s.Label ($P.ToString() + '%tile が ' + (Ms $s.Pct) + ' で、基準（' + ((Format-Limit $lim) + ' ms') + ' 以下）を超えています（平均 ' + (Ms $s.Avg) + '・最大 ' + (Ms $s.Max) + '）。') $act
            } elseif ($s.Pct -gt (Get-ScaledLimit $lim 0.8)) {
                Add-Finding $A '注意' '応答時間' $s.Label ($P.ToString() + '%tile が ' + (Ms $s.Pct) + ' で、基準の ' + (Pc ($s.Pct / $lim) 0) + ' に達しており余裕が少ない状態です。') '負荷を増やした場合に基準を超える可能性があります。段階増加（perf 構成の P3）などで余裕を確認してください。'
            }
        }
        if ($over.Count -eq 0 -and $worst) {
            Add-Finding $A '情報' '応答時間' '全体' ('全 ' + $A.L + ' API の ' + $P + '%tile が基準（' + ((Format-Limit $lim) + ' ms') + ' 以下）を満たしています。最大値は ' + (Ms $worst.Pct) + ' です。') '-'
        }
        foreach ($s in $A.Labels) {
            if ($s.N -ge 30 -and $null -ne $s.Tail -and [Math]::Round($s.Tail, 12) -ge 5 -and $s.P99 -ge 500) {
                Add-Finding $A '注意' 'ばらつき' $s.Label ('応答時間のばらつきが大きく、中央値 ' + (Ms $s.Med) + ' に対して 99%tile が ' + (Ms $s.P99) + '（' + (N1 $s.Tail) + ' 倍）です。') '一部のリクエストだけが遅くなる要因（GC の停止・ロック待ち・DB の遅いクエリ・接続プールの待ち・外部 API の遅延）を確認してください。'
            } elseif ($s.N -ge 30 -and $s.Max -ge 3000 -and $s.P90 -gt 0 -and [Math]::Round($s.Max / $s.P90, 12) -ge 10) {
                Add-Finding $A '注意' '突出' $s.Label ('最大応答時間 ' + (Ms $s.Max) + ' が 90%tile（' + (Ms $s.P90) + '）の ' + (N1 ($s.Max / $s.P90)) + ' 倍と突出しています。') '突出した時刻（時系列シート）のサーバのログ・リソース（CPU・GC・ディスク）を確認してください。'
            }
        }
        # ---- 安定性（前半と後半）
        # API ごとの劣化（R10）の表示は、区間ごとに 5 件・合計 8 件まで。表示しなかった API は、最後に表示した行に件数と名前を書く
        $degCount = 0
        $degLast = $null
        $degOmit = New-Object System.Collections.Generic.List[string]
        $multiTh = (@($A.Thirds | Where-Object { $null -ne $_.RtRatio }).Count -gt 1)
        foreach ($r in $A.Thirds) {
            if ($null -eq $r.RtRatio) { continue }
            $periodL = '（' + $r.Name + ' ' + (FromEpoch $r.From).ToString('HH:mm:ss', $script:Inv) + ' ～ ' + (FromEpoch $r.To).ToString('HH:mm:ss', $script:Inv) + '）'
            $degK = 0
            foreach ($x in @($r.Labels | Where-Object { $null -ne $_.Ratio -and [Math]::Round($_.Ratio, 12) -ge 1.2 -and [Math]::Round(($_.Last - $_.First), 12) -ge 30 } | Sort-Object { - $_.Ratio })) {
                if ($degK -ge 5 -or $degCount -ge 8) {
                    $nm = [string]$D.Labels[$x.Ix]
                    if ($multiTh) { $nm += '（' + $r.Name + '）' }
                    $degOmit.Add($nm)
                    continue
                }
                Add-Finding $A '警告' '安定性' $D.Labels[$x.Ix] ('前半と後半で平均応答時間が ' + (Ms $x.First) + ' → ' + (Ms $x.Last) + '（' + (SgnPc (($x.Ratio - 1) * 100)) + '）に増えています' + $periodL + '。') 'この API が時間とともに遅くなっています。処理の内容（DB の検索・データ量の増加・接続プール・キャッシュ）を確認し、長時間の試験（ロングラン）で再確認してください。'
                $degLast = $A.Findings[$A.Findings.Count - 1]
                $degCount++
                $degK++
            }
            $chg = ($r.RtRatio - 1) * 100
            $period = '（' + $r.Name + ' ' + (FromEpoch $r.From).ToString('HH:mm:ss', $script:Inv) + ' ～ ' + (FromEpoch $r.To).ToString('HH:mm:ss', $script:Inv) + '）'
            if (Test-RtDegraded $r) {
                Add-Finding $A '警告' '安定性' $r.Name ('前半と後半で平均応答時間が ' + (Ms $r.AvgFirst) + ' → ' + (Ms $r.AvgLast) + '（' + (SgnPc $chg) + '）に増えています' + $period + '。') 'メモリリーク・接続プールの枯渇・キャッシュや DB の肥大化など、時間とともに悪化する要因を確認してください。長時間の試験（ロングラン）での再確認をお勧めします。'
            } elseif ([Math]::Round($r.RtRatio, 12) -le 0.8 -and [Math]::Round(($r.AvgFirst - $r.AvgLast), 12) -ge 30) {
                Add-Finding $A '情報' '安定性' $r.Name ('後半の平均応答時間が前半より ' + (SgnPc $chg) + '（' + (Ms $r.AvgFirst) + ' → ' + (Ms $r.AvgLast) + '）で、ウォームアップやキャッシュの効果と考えられます' + $period + '。') '-'
            } else {
                Add-Finding $A '情報' '安定性' $r.Name ('前半と後半の平均応答時間は ' + (Ms $r.AvgFirst) + ' → ' + (Ms $r.AvgLast) + '（' + (SgnPc $chg) + '）で安定しています' + $period + '。') '-'
            }
            if (-not $ctx.IsPerf -and $null -ne $r.TpsRatio -and [Math]::Round($r.TpsRatio, 12) -lt 0.8) {
                Add-Finding $A '注意' '安定性' $r.Name ('スループットが前半 ' + (Tps $r.TpsFirst) + ' → 後半 ' + (Tps $r.TpsLast) + '（' + (SgnPc (($r.TpsRatio - 1) * 100)) + '）に低下しています。') '同じスレッド数でスループットが下がる場合は、応答時間の増加（サーバの処理能力の低下）が原因です。時系列シートで変化した時刻を確認してください。'
            }
        }
        if ($degOmit.Count -gt 0 -and $degLast) {
            $names = @($degOmit | Select-Object -First 10) -join '、'
            if ($degOmit.Count -gt 10) { $names += ' ほか ' + ($degOmit.Count - 10) + ' 件' }
            $degLast.Text += 'このほか ' + (N0 $degOmit.Count) + ' 件の API（' + $names + '）も、前半と後半で平均応答時間が 20% 以上（30 ms 以上）増えています。'
        }
        # ---- 周期・スパイク（1 秒単位の遅延の集中。R28: スパイク・周期 / R29: 新規接続の遅延 / R30: JMeter 側の一時停止の兆候）
        $spk = $A.Spike
        if ($spk -and $spk.Available) {
            $nEv = $spk.Events.Count
            if ($nEv -ge 3) {
                $txt = 'スパイク（遅延の集中）が ' + (N0 $nEv) + ' 回'
                if ($null -ne $spk.Period) { $txt += '、' + (Get-SpikePeriodText $spk) + 'の周期で' }
                $txt += '発生しています（遅延サンプル ' + (N0 $spk.SlowTotal) + ' 件の ' + (Pc $spk.SpikeShare 0) + ' がスパイク中'
                if ($spk.PhaseShare -ge 0.6) { $txt += '・毎分 ' + (Sec2 $spk.PhaseSec) + ' 秒前後' }
                $txt += '。スパイク中の遅延サンプルの平均 ' + (Ms $spk.SpikeSlowAvg) + '・最大 ' + (Ms $spk.SpikeMax)
                $cn0 = Get-SpikeCauseName $spk
                if ($cn0) { $txt += '・主な内訳は' + $cn0 }
                $txt += '）。'
                if ($spk.StallSuspect) { $act = 'スパイク中にリクエストの開始が止まっているため、まず JMeter（負荷をかける側）の一時停止（GC の停止・CPU 不足）を確認してください（JMeter の GC ログ: 環境変数 JVM_ARGS に -Xlog:gc*:file=gc.log:time,uptime を指定）。' }
                elseif ($spk.Cause -eq 'connect') { $act = 'スパイク中の遅延の大半が接続の確立（Connect）です。JMeter の接続の作り直し（httpclient4.time_to_live）・TLS・名前解決・ロードバランサの接続処理を確認し、-Jhttpclient4.time_to_live で値を変えて再現するかを確かめてください。' }
                elseif ($spk.Cause -eq 'wait' -and -not $spk.HasConnect) { $act = '応答が届き始めるまでの時間が延びています。接続時間の記録がないため、接続とサーバの処理待ちを区別できません。スパイクの時刻に接続の遅れやサーバ側の定期処理がなかったか確認してください。' }
                elseif ($spk.Cause -eq 'wait') { $act = '接続後、応答が届き始めるまでの時間が延びています。周期・スパイク分析シートの発生時刻をサーバのログと照合し、サーバ側の定期処理、GC による停止、DB のロック待ちなどを確認してください。' }
                elseif ($spk.Cause -eq 'recv') { $act = '応答の受信の途中で遅れています。応答の大きさ・帯域・サーバが送信の途中で止まっていないかを確認してください。' }
                else { $act = '周期・スパイク分析シートの時刻と同じ時刻の、サーバ側のログ・メトリクスを確認してください。' }
                Add-Finding $A '注意' 'スパイク・周期' '全体' $txt $act
            }
            if ($spk.ConnSlow) {
                $txt = '遅延サンプルの ' + (Pc $spk.NewSlow 0) + ' が新規接続（Connect > 0）です（全体の新規接続は ' + (Pc $spk.NewAll 1) + '）'
                if ($spk.HasTh -and $spk.IvNew.N -ge 10) { $txt += '。スレッドごとの再接続の間隔は中央値 ' + (N1 ($spk.IvNew.P50 / 1000.0)) + ' 秒（httpclient4.time_to_live = ' + (N0 $spk.Ttl) + ' ms）' }
                $txt += '。'
                $act = '新規接続のリクエストが遅くなっています。接続の確立が遅い原因（TLS のハンドシェイク・名前解決・ロードバランサ・送信元のポート）を確認してください。'
                if ($spk.TtlMatch) { $act += '再接続の間隔が httpclient4.time_to_live と一致するため、JMeter の設定による定期的な接続の作り直しで起きています（-Jhttpclient4.time_to_live で値を変えると、遅延の間隔も変わるかを確認）。' }
                Add-Finding $A '注意' '接続' '全体' $txt $act
            }
            if ($spk.StallSuspect) {
                Add-Finding $A '注意' '実行環境' 'JMeter' ('スパイク ' + (N0 $nEv) + ' 回のうち ' + (N0 $spk.StallEvents) + ' 回で、リクエストの開始が止まっています（開始の最大の空白: スパイク中の中央値 ' + (N0 $spk.GapSpike) + ' ms・通常の 1 秒間 ' + (N0 $spk.GapBase) + ' ms）。') 'JMeter（負荷をかける側）の一時停止（GC の停止・CPU 不足・仮想マシンの一時停止）の可能性があります。JMeter の GC ログ（環境変数 JVM_ARGS に -Xlog:gc*:file=gc.log:time,uptime を指定）と CPU・メモリを確認し、応答時間が負荷をかける側の停止を含んでいないか確かめてください。'
            }
        }
        # ---- 接続・Apdex・件数
        if ($D.Has.Connect -and $T.AvgCon -ge 50 -and $T.Avg -gt 0 -and [Math]::Round($T.AvgCon / $T.Avg, 12) -ge 0.2) {
            Add-Finding $A '注意' '接続' '全体' ('接続の確立（Connect）に平均 ' + (Ms $T.AvgCon) + '（応答時間の ' + (Pc ($T.AvgCon / $T.Avg) 0) + '）かかっています。新規に接続したリクエストの割合は ' + (Pc $T.CnRatio 1) + ' です。') 'KeepAlive（接続の再利用）が無効になっていないか、TLS のハンドシェイク・ロードバランサ・プロキシの処理を確認してください。'
        }
        $rating = Get-ApdexRating $T.Apdex
        if ($T.Apdex -lt 0.7) {
            Add-Finding $A '警告' 'Apdex' '全体' ('Apdex（T=' + $D.ApdexT + ' ms・F=' + $D.ApdexF + ' ms）が ' + $T.Apdex.ToString('0.000', $script:Inv) + '（' + $rating + '）です。') '利用者の体感として不満の割合が大きい状態です。Apdex の低い API（API別統計シート）から改善してください。'
        } elseif ($T.Apdex -lt 0.85) {
            Add-Finding $A '注意' 'Apdex' '全体' ('Apdex（T=' + $D.ApdexT + ' ms・F=' + $D.ApdexF + ' ms）が ' + $T.Apdex.ToString('0.000', $script:Inv) + '（' + $rating + '）です。') '満足（T 以下）の割合を上げるには、Apdex の低い API（API別統計シート）から改善してください。'
        } else {
            Add-Finding $A '情報' 'Apdex' '全体' ('Apdex（T=' + $D.ApdexT + ' ms・F=' + $D.ApdexF + ' ms）は ' + $T.Apdex.ToString('0.000', $script:Inv) + '（' + $rating + '）です。') '-'
        }
        $low = @($A.Labels | Where-Object { $_.N -gt 0 -and $_.N -lt 30 } | ForEach-Object { $_.Label + '（' + $_.N + ' 件）' })
        if ($low.Count -gt 0) {
            $txt = ($low | Select-Object -First 8) -join '、'
            if ($low.Count -gt 8) { $txt += ' ほか ' + ($low.Count - 8) + ' 件' }
            Add-Finding $A '情報' 'データ量' '全体' ('件数が 30 件未満の API は、統計値（特にパーセンタイル）が参考値です: ' + $txt) '判定に使う場合は、実行時間を延ばすなどして件数を増やしてください。'
        }
        if ($D.Bad -gt 0) {
            $source = if ($D.UsedApiLog) { '結果ファイル' } else { 'JTL' }
            Add-Finding $A '注意' 'データ' $source ('読み込めない行が ' + (N0 $D.Bad) + ' 行あり、集計から除外しました。') '行の欠落や列の不足、日時や数値の形式を確認してください。末尾が途中で切れている場合は、JMeter の終了状況とディスクの空き容量も確認してください。'
        }
    }
    # ---- perf 構成: 送信量の判定
    if ($ctx.IsPerf) {
        $rows = $ctx.PerfRows
        if (-not $ctx.HasSummary) {
            Add-Finding $A '警告' 'データ' '集計 CSV' ('perf_summary_' + $ctx.RunId + '.csv が見つかりません（強制終了などで集計 CSV が作られていない可能性があります）。送信量の判定は JTL から再計算した参考値です。') 'JMeter を shutdown.sh / stoptest.sh で停止したか、Z00（後処理）のエラーがないかを確認してください。'
        }
        $evalApi = @($rows | Where-Object { $_.Phase -eq 'EVAL' -and $_.RowType -eq 'API' })
        $ng = @($evalApi | Where-Object { $_.Judge -eq 'NG' })
        $okc = @($evalApi | Where-Object { $_.Judge -eq 'OK' })
        $ref = @($evalApi | Where-Object { $_.Judge -like '参考*' })
        # 1 スレッドの送信間隔: perf_plan の値は最大の負荷倍率のときの値 → そのステージの負荷倍率で換算する
        $maxFm = $null; $maxFb = $null
        if ($ctx.Windows) {
            foreach ($w in $ctx.Windows) {
                if ($null -ne $w.Fm1 -and ($null -eq $maxFm -or $w.Fm1 -gt $maxFm)) { $maxFm = $w.Fm1 }
                if ($null -ne $w.Fb1 -and ($null -eq $maxFb -or $w.Fb1 -gt $maxFb)) { $maxFb = $w.Fb1 }
            }
        }
        if ($null -eq $maxFm -and $ctx.Plan -and $ctx.Plan.Factors) {
            $firstF = $null
            foreach ($tok in $ctx.Plan.Factors.Split(',')) {
                $fv = ParseD $tok
                if ($null -ne $fv) {
                    if ($null -eq $firstF) { $firstF = $fv }
                    if ($null -eq $maxFm -or $fv -gt $maxFm) { $maxFm = $fv }
                }
            }
            $maxFb = if ($ctx.Plan.BgMode -eq 'fixed' -and $null -ne $firstF) { $firstF } else { $maxFm }
        }
        # perf_plan の API の行（ラベルが同じ行。無い場合は $null）
        $planApi = {
            param($row)
            $hit = $null
            if ($ctx.Plan) { foreach ($pa in $ctx.Plan.Apis) { if ($pa.Label -eq $row.Label) { $hit = $pa } } }
            return $hit
        }
        $stageIv = {
            param($row)
            $hit = & $planApi $row
            # 間隔が 0 の API（連続実行モードで M00 が送信する API・送信しない API）は、その API のスレッドが無いため使わない
            if ($null -eq $hit -or $hit.IntervalSec -le 0) { return $null }
            if ($hit.Threads -gt 0 -and $hit.Tps -gt 0 -and $null -ne $row.Factor -and $row.Factor -gt 0) {
                return ([double]$hit.Threads / ([double]$hit.Tps * [double]$row.Factor))
            }
            $iv0 = $hit.IntervalSec
            $mf = $maxFm
            if ($row.Cat -eq '背景') { $mf = $maxFb }
            if ($null -ne $mf -and $null -ne $row.Factor -and $row.Factor -gt 0) { return ($iv0 * $mf / $row.Factor) }
            return $iv0
        }
        foreach ($r in $ng) {
            $act = 'JMeter（負荷をかける側）の CPU・メモリ・ネットワークと、エラーの発生状況を確認してください。'
            $iv = & $stageIv $r
            $pa = & $planApi $r
            if ($null -ne $r.ActualTps -and $null -ne $r.TargetTps -and $r.ActualTps -lt $r.TargetTps) {
                if ($null -ne $iv -and $iv -gt 0 -and $null -ne $r.Avg -and [Math]::Round([double]$r.Avg / ($iv * 1000.0), 12) -ge 0.9) {
                    $suffix = 'M'
                    if ($r.Cat -eq '背景') { $suffix = 'B' }
                    $act = '応答時間（平均 ' + (Ms $r.Avg) + '）が 1 スレッドの送信間隔（ステージ' + $r.Stage + ': ' + $iv.ToString('0.00', $script:Inv) + ' 秒）に近い・超えているため、スレッド数が足りず目標の件数を送れていません。' +
                        $r.ApiId + '_THREADS でスレッド数を増やすか、DESIGN_RT_SEC_' + $suffix + ' を実際の応答時間に合わせて見直してください。'
                } elseif ($null -ne $pa -and $pa.Mode -eq 'M00で実行') {
                    # 連続実行モード（MEAS_MODE=chain）: M00 の各スレッドが 1 反復で計測 API を順に送信する（APIxx_THREADS は使わない）
                    $act = '連続実行モード（MEAS_MODE=chain）で送信した API です（M00 の各スレッドが 1 反復で計測 API を順に送信）。計測 API の応答時間の合計が 1 反復の送信間隔に近い・超えていると目標の件数を送れないため、M00_THREADS でスレッド数を増やすか、DESIGN_RT_SEC_M を見直してください。JMeter（負荷をかける側）の CPU・メモリ・ネットワークと、エラーの発生状況も確認してください。'
                }
            } elseif ($null -ne $r.ActualTps -and $null -ne $r.TargetTps) {
                $act = '目標より多く送信しています。定スループットタイマーの設定・MEAS_MODE（連続実行モードとの重複）を確認してください。'
            }
            $devDisp = if ($null -ne $r.Dev) { SgnPc $r.Dev } else { '-' }
            Add-Finding $A '重大' '送信量' $r.Label ('ステージ' + $r.Stage + '（負荷倍率 ' + (N2 $r.Factor) + '）の評価区間で、送信量が目標から ' + $devDisp + ' ずれています（目標 ' + (Tps $r.TargetTps) + '・実績 ' + (Tps $r.ActualTps) + '・許容 ±' + $ctx.Tol + '%）。') $act
        }
        foreach ($r in @($rows | Where-Object { $_.Phase -eq 'EVAL' -and $_.RowType -eq 'SUBTOTAL' -and $_.Judge -eq 'NG' })) {
            $devDisp = if ($null -ne $r.Dev) { SgnPc $r.Dev } else { '-' }
            Add-Finding $A '警告' '送信量' $r.Label ('ステージ' + $r.Stage + ' の評価区間で、小計の送信量が目標から ' + $devDisp + ' ずれています（目標 ' + (Tps $r.TargetTps) + '・実績 ' + (Tps $r.ActualTps) + '）。') '小計に含まれる API のうち判定 NG の API を確認してください。'
        }
        if ($okc.Count -gt 0 -and $ng.Count -eq 0) {
            Add-Finding $A '情報' '送信量' '全体' ('評価区間の送信量は、判定対象の ' + $okc.Count + ' 件すべてが目標の ±' + $ctx.Tol + '% 以内です。') '-'
        }
        if ($ref.Count -gt 0) {
            $names = @($ref | ForEach-Object { 'ステージ' + $_.Stage + ' ' + $_.ApiId } | Select-Object -Unique)
            # 一覧は先頭の 12 件まで。省いた分は件数を示す（判定基準の「参考 n 件」と数が合わなく見えないようにする）
            $more = ''
            if ($names.Count -gt 12) { $more = ' ほか ' + ($names.Count - 12) + ' 件' }
            Add-Finding $A '情報' '送信量' '全体' ('目標件数が 20 件未満のため参考扱いの区間（' + $names.Count + ' 件）: ' + (($names | Select-Object -First 12) -join '、') + $more + '。') '送信量が少ない API は評価区間を長くする（HOLD_SEC）と判定できます。'
        }
        foreach ($r in $evalApi) {
            if ($null -ne $r.PmDev -and [Math]::Round([double]$r.PmDev, 12) -gt 20 -and $null -ne $r.TargetTps -and $r.TargetTps -ge 1 -and $r.Judge -ne 'NG') {
                Add-Finding $A '注意' '送信量の安定性' $r.Label ('ステージ' + $r.Stage + ' で 1 分ごとの送信件数が目標から最大 ' + (N1 $r.PmDev) + '% ずれています（1 分値 ' + (N0 $r.PmMin) + ' ～ ' + (N0 $r.PmMax) + ' 件・目標 ' + (N1 $r.PmTarget) + ' 件）。') '応答時間の一時的な増加やエラーで送信が滞っていないか、時系列シートで確認してください。'
            }
            $iv = & $stageIv $r
            if ($r.Judge -eq 'OK' -and $null -ne $iv -and $iv -gt 0 -and $null -ne $r.Avg -and [Math]::Round([double]$r.Avg / ($iv * 1000.0), 12) -ge 0.8) {
                Add-Finding $A '注意' 'スレッド数' $r.Label ('ステージ' + $r.Stage + ' の平均応答時間 ' + (Ms $r.Avg) + ' が、そのステージの 1 スレッドの送信間隔（' + $iv.ToString('0.00', $script:Inv) + ' 秒）の ' + (Pc ($r.Avg / 1000.0 / $iv) 0) + ' に達しています。これ以上遅くなると目標の件数を送れなくなります。') ($r.ApiId + '_THREADS でスレッド数に余裕を持たせてください。')
            }
        }
        # 段階増加（P3）: 負荷倍率と応答時間
        $stages = @($rows | Where-Object { $_.Phase -eq 'EVAL' -and ($_.ApiId -eq 'SUB_M' -or $_.ApiId -eq 'TOTAL') } | Sort-Object { $_.Stage })
        $subM = @($stages | Where-Object { $_.ApiId -eq 'SUB_M' })
        if ($subM.Count -lt 2) { $subM = @($stages | Where-Object { $_.ApiId -eq 'TOTAL' }) }
        if ($subM.Count -ge 2) {
            $a1 = $subM[0]; $a2 = $subM[$subM.Count - 1]
            $v1 = Get-PercentileField $a1 $P
            $v2 = Get-PercentileField $a2 $P
            $who = '計測 API'
            if ($a1.ApiId -eq 'TOTAL') { $who = '全 API' }
            $stageFac = {
                param($row)
                if ($null -ne $row.Factor) { return $row.Factor }
                $ar = @($rows | Where-Object { $_.Phase -eq 'EVAL' -and $_.Stage -eq $row.Stage -and $_.RowType -eq 'API' -and $null -ne $_.Factor })
                if ($ar.Count -gt 0) {
                    $mRow = @($ar | Where-Object { $_.Cat -ne '背景' })
                    if ($mRow.Count -gt 0) { return $mRow[0].Factor }
                    return $ar[0].Factor
                }
                if ($ctx.Windows) {
                    foreach ($w in $ctx.Windows) {
                        if ($w.Stage -eq $row.Stage -and $w.Phase -eq 'EVAL') {
                            if ($null -ne $w.Fm0) { return $w.Fm0 }
                            if ($null -ne $w.Fb0) { return $w.Fb0 }
                        }
                    }
                }
                return $null
            }
            if ($null -ne $v1 -and $null -ne $v2 -and $v1 -gt 0) {
                $ratio = $v2 / $v1
                $f1 = & $stageFac $a1
                $f2 = & $stageFac $a2
                $txt = '負荷倍率 ' + (N2 $f1) + ' → ' + (N2 $f2) + ' で、' + $who + ' の ' + $P + '%tile が ' + (Ms $v1) + ' → ' + (Ms $v2) + '（' + (SgnPc (($ratio - 1) * 100)) + '）に変化しました。'
                if ([Math]::Round($ratio, 12) -ge 1.5) {
                    Add-Finding $A '警告' 'キャパシティ' $who ($txt + '負荷の増加に対して応答時間が大きく伸びており、処理能力の上限に近づいている可能性があります。') 'ボトルネック（CPU・DB の接続数・スレッドプール・外部 API）を特定し、基準を満たす最大の負荷倍率を確認してください。'
                } else {
                    Add-Finding $A '情報' 'キャパシティ' $who $txt '-'
                }
            }
        }
        if ($ctx.Plan -and $ctx.Plan.TotalSec -and -not $A.Empty) {
            $act = $A.Total.DurSec
            if ($act -lt $ctx.Plan.TotalSec * 0.95 - 5) {
                Add-Finding $A '警告' '実行' '全体' ('計画の総実行時間 ' + (Hms $ctx.Plan.TotalSec) + ' に対し、実際の実行時間は ' + (Hms $act) + ' でした（途中で停止した可能性があります）。') 'jmeter.log で停止の理由（停止操作・エラーによる停止）を確認してください。'
            }
        }
        # perf_manual 構成: 定常稼働の指示を受け付けずに終了した（評価区間が無い）
        $hasJtlEval = ($null -ne $A.Stage) -and (@($A.Stage.Phase.Keys | Where-Object { ($_ % 8) -eq 3 }).Count -gt 0)
        if ($ctx.Plan -and $ctx.Plan.Manual -and -not $A.Empty -and -not $hasJtlEval -and @($rows | Where-Object { $_.Phase -eq 'EVAL' }).Count -eq 0) {
            Add-Finding $A '警告' '実行' '全体' '定常稼働の指示を受け付けずに試験が終了したため、評価区間（EVAL）がありません（perf_manual 構成。送信量の判定はしていません）。' 'jmeter.log の「PERF ■ 試験を終了します」の行で終了の理由（中止の指示・指示を待つ上限 STARTUP_WAIT_SEC の超過・停止操作）を確認し、立ち上がりを確認してから定常稼働の指示（run … steady）を出して、もう一度実行してください。'
        }
    }
    # ---- JMeter ログ
    $log = $ctx.Log
    if ($log) {
        foreach ($f in @($log.Fatal | Select-Object -Unique)) {
            Add-Finding $A '重大' '実行環境' 'JMeter' ('jmeter.log に重大なエラーがあります: ' + $f) '結果が欠けている可能性があります。原因を取り除いてから再実行してください。'
        }
        $fatN = if ($log.Levels.Contains('FATAL')) { [int]$log.Levels['FATAL'] } else { 0 }
        if ($fatN -gt 0) {
            $topF = @($log.Groups | Where-Object { $_.Level -eq 'FATAL' } | Sort-Object { - $_.Count } | Select-Object -First 1)
            $txtF = 'jmeter.log に FATAL が ' + (N0 $fatN) + ' 件あります'
            if ($topF.Count -gt 0) { $txtF += '（主なもの: ' + (OneLine $topF[0].Msg 120) + '）' }
            Add-Finding $A '重大' '実行環境' 'JMeter' ($txtF + '。') 'ログ分析シートでメッセージと説明を確認してください。'
        }
        $errN = [int]$log.Levels['ERROR']
        if ($errN -gt 0) {
            $top = @($log.Groups | Where-Object { $_.Level -eq 'ERROR' } | Sort-Object { - $_.Count } | Select-Object -First 1)
            $txt = 'jmeter.log に ERROR が ' + (N0 $errN) + ' 件あります'
            if ($top.Count -gt 0) { $txt += '（主なもの: ' + (OneLine $top[0].Msg 120) + '）' }
            Add-Finding $A '警告' '実行環境' 'JMeter' ($txt + '。') 'ログ分析シートでメッセージと説明を確認してください。'
        }
        foreach ($g in @($log.Groups | Where-Object { $_.Level -eq 'WARN' -and ($_.Sev -eq '警告' -or $_.Sev -eq '重大') })) {
            Add-Finding $A '注意' '実行環境' 'JMeter' ('jmeter.log の警告: ' + (OneLine $g.Msg 140) + '（' + (N0 $g.Count) + ' 件）') $g.Advice
        }
        if ($log.Stopped) {
            Add-Finding $A '注意' '実行' 'JMeter' 'テストが停止操作または停止条件で終了しています。' '予定どおりの終了か確認してください。途中で停止した場合は、停止後の区間の結果を判定に使わないでください。'
        }
    }
    # ---- データの照合
    foreach ($c in $ctx.Checks) {
        if ($c.Result -eq '差あり') { Add-Finding $A '注意' 'データ' $c.Item ($c.Item + 'が一致しません（' + $c.A + ' / ' + $c.B + '）。' + $c.Note) '集計に使ったファイル（試験情報シート）が同じ実行のものか確認してください。' }
    }
    # 並べ替え: 重要度 → 元の順
    $i = 0
    foreach ($f in $A.Findings) { $f.Seq = $i; $i++ }
    $sorted = @($A.Findings | Sort-Object @{ Expression = { $script:SevOrder[$_.Sev] } }, @{ Expression = { $_.Seq } })
    $A.Findings = New-Object System.Collections.Generic.List[object]
    foreach ($f in $sorted) { $A.Findings.Add($f) }
}
# 問題点の重さから総合判定（合格 / 要確認 / 不合格）を決める
function Get-Verdict($A) {
    $crit = @($A.Findings | Where-Object { $_.Sev -eq '重大' }).Count
    $warn = @($A.Findings | Where-Object { $_.Sev -eq '警告' }).Count
    $caut = @($A.Findings | Where-Object { $_.Sev -eq '注意' }).Count
    if ($crit -gt 0) { return @{ Level = '不合格'; Crit = $crit; Warn = $warn; Caut = $caut } }
    if ($warn -gt 0) { return @{ Level = '要確認'; Crit = $crit; Warn = $warn; Caut = $caut } }
    return @{ Level = '合格'; Crit = $crit; Warn = $warn; Caut = $caut }
}

# ============================================================================= レポート: 共通の部品
function Sheet-Header($sh, [string]$title, [string]$sub, [string]$desc, [int]$lastCol, [string]$key = '') {
    SetW $sh 1 1.6
    SetC $sh 1 2 $title 'title'
    SetH $sh 1 30
    SetM $sh 2 2 2 $lastCol $sub 'n.s9.wrap'
    if ($desc) { SetM $sh 3 2 3 $lastCol $desc 'note' }
    Set-Sec $sh $title $key
    return 5
}
# 中見出しを書く。戻り値は次の行番号
# $key: 出力項目一覧での表の名前（見出しに件数・秒数などの値が入る場合に、値を含まない名前を指定する）
function H2($sh, [int]$r, [string]$text, [int]$lastCol, [string]$key = '') {
    for ($c = 2; $c -le $lastCol; $c++) { SetC $sh $r $c $null 'h2' }
    SetC $sh $r 2 $text 'h2'
    SetH $sh $r 21
    Set-Sec $sh $text $key
    return $r + 1
}
# ---- 出力項目の記録（出力項目一覧 _Items.xlsx の元）
# これから書く表・グラフの見出し（$key は一覧での名前。省略時は見出しと同じ）
function Set-Sec($sh, [string]$text, [string]$key = '') {
    $sh.Sec = $text
    if ($key) { $sh.SecKey = $key } else { $sh.SecKey = $text }
}
# 出力した項目を 1 つ記録する
#   $kind : 列（表の列）/ 項目（項目名と値）/ 指標（主要指標のタイル）/ グラフ / 判定項目 / 行（合計の行など）/ 判定 / 文章
#   $key  : 一覧での項目名（説明を引く名前）。$label: レポートの表記（省略時は $key）。$r・$c: レポートでの位置
function Add-Item($sh, [string]$kind, [string]$key, [string]$label = '', [int]$r = 0, [int]$c = 0) {
    if (-not $label) { $label = $key }
    $ref = ''
    if ($r -gt 0 -and $c -gt 0) { $ref = CRef $r $c }
    $sh.Items.Add(@{ Sec = $sh.Sec; SecKey = $sh.SecKey; Kind = $kind; Key = $key; Label = $label; Ref = $ref; Row = $r; Col = $c; Seq = $sh.Items.Count })
}
# このシートに実際に出力した内容を記録する。サマリーの「シートの構成」はこの記録から作るため、
# 出力していない内容（perf 構成だけの表・入力ファイルが無い場合の表など）が目次に載ることはない
function Add-Toc($sh, [string]$text) { $sh.Toc.Add($text) }
# 注記（折り返す説明文）を書く。戻り値は次の行番号
function Note($sh, [int]$r, [string]$text, [int]$lastCol, [string]$st = 'note') {
    SetM $sh $r 2 $r $lastCol $text $st
    return $r + 1
}
# 表の列の定義（見出し・表示形式・配置・結合する列数・折り返し）を作る
# $item: 出力項目一覧での項目名（見出しが API 名・応答コード・パーセンタイルの値などで変わる列に指定する。省略時は見出し）
function Col([string]$h, [string]$f = '', [string]$a = '', [int]$span = 1, [bool]$wrap = $false, [string]$item = '') {
    return @{ H = $h; F = $f; A = $a; Span = $span; Wrap = $wrap; K = $item }
}
function Cv($v, [string]$flag) {
    # 表のセルの値 + 強調（w = 警告・注意の文字色 / wb = 太字 / nv = アクセント）
    $h = @{ V = $v }
    switch ($flag) { 'w' { $h.W = $true } 'wb' { $h.WB = $true } 'nv' { $h.NV = $true } 'b' { $h.B = $true } default { } }
    return $h
}
# 判定（OK / NG など）のセルの値と強調の指定を作る
function JudgeCv([string]$j) {
    if ($j -eq 'OK' -or $j -eq '合格') { return (Cv $j 'nv') }
    if ($j -eq 'NG' -or $j -eq '不合格' -or $j -eq '重大') { return (Cv $j 'wb') }
    if ($j -eq '注意' -or $j -eq '警告' -or $j -eq '要確認' -or $j -eq '差あり') { return (Cv $j 'w') }
    return (Cv $j '')
}
# 表（見出し行 + データ行）を書く。戻り値は次の行番号
function Write-Table($sh, [int]$r, [int]$c0, $cols, $rows) {
    $c = $c0
    foreach ($col in $cols) {
        $span = [int]$col.Span
        if ($span -gt 1) { SetM $sh $r $c $r ($c + $span - 1) $col.H 'th' } else { SetC $sh $r $c $col.H 'th' }
        # 日時の列は、日時が「########」と表示されない幅にする（列幅はシートで共通のため、同じ列を使うほかの表の列も広がる）
        if ($col.F -eq 'dt') { Set-MinWidth $sh $c ($c + $span - 1) $script:DtMinW }
        $ik = [string]$col.H
        if ($col.K) { $ik = [string]$col.K }
        Add-Item $sh '列' $ik ([string]$col.H) $r $c
        $c += $span
    }
    $hr = $r
    $r++
    $i = 0
    foreach ($row in $rows) {
        $z = ''
        if (($i % 2) -eq 1) { $z = '.z' }
        $base = 'td'
        $vals = $row
        if ($row -is [hashtable]) {
            $vals = $row.Values
            if ($row.Style) {
                $base = $row.Style; $z = ''
                # 合計・小計の行は、行の名前（最初の文字列の値）を、その値のある列の位置で出力項目として記録する
                $c1 = $c0
                for ($k = 0; $k -lt $cols.Count -and $k -lt $vals.Count; $k++) {
                    $v0 = $vals[$k]
                    if ($v0 -is [string] -and $v0.Length -gt 0) { Add-Item $sh '行' $v0 $v0 $r $c1; break }
                    $c1 += [int]$cols[$k].Span
                }
            }
        }
        $c = $c0
        for ($k = 0; $k -lt $cols.Count; $k++) {
            $col = $cols[$k]
            $v = $null
            if ($k -lt $vals.Count) { $v = $vals[$k] }
            $st = $base
            if ($col.F) { $st += '.' + $col.F }
            if ($col.A) { $st += '.' + $col.A }
            if ($col.Wrap) { $st += '.wrap' }
            if ($v -is [hashtable]) {
                if ($v.W) { $st += '.w' }
                if ($v.WB) { $st += '.wb' }
                if ($v.B) { $st += '.b' }
                if ($v.NV) { $st += '.nvb' }
                $v = $v.V
            }
            $st += $z
            $span = [int]$col.Span
            if ($span -gt 1) { SetM $sh $r $c $r ($c + $span - 1) $v $st } else { SetC $sh $r $c $v $st }
            $c += $span
        }
        $r++
        $i++
    }
    if ($i -eq 0) {
        $w = 0
        foreach ($col in $cols) { $w += [int]$col.Span }
        SetM $sh $r $c0 $r ($c0 + $w - 1) 'データがありません。' 'td.c'
        $r++
    }
    return @{ HeaderRow = $hr; FirstRow = $hr + 1; LastRow = $r - 1; NextRow = $r + 1; LastCol = $c - 1 }
}
# 「項目名 | 値」の 1 行を書く
function KV($sh, [int]$r, [int]$c1, [int]$c2, [int]$c3, [int]$c4, [string]$key, $val, [string]$vst = 'kvv') {
    SetM $sh $r $c1 $r $c2 $key 'kvk'
    SetM $sh $r $c3 $r $c4 $val $vst
    Add-Item $sh '項目' $key $key $r $c1
}
# 応答時間（ms）の表示形式（100 ms 未満は小数 1 桁、それ以外は整数）
function MsF($v) { if ($null -ne $v -and [Math]::Abs([double]$v) -lt 100) { return 'd1' }; return 'int' }
# API をラベル（HTTP リクエストの名前）の文字コード順に並べる
function Sort-Labels($A) {
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($s in $A.Labels) { $list.Add($s) }
    $list.Sort([System.Comparison[object]] { param($x, $y) [string]::CompareOrdinal([string]$x.Label, [string]$y.Label) })
    return , $list
}
# API 1 件の判定（OK / 注意 / NG）と理由（エラー率・応答時間の基準と比べる）
function Get-LabelJudge($s, $Rep) {
    $notes = New-Object System.Collections.Generic.List[string]
    $j = 'OK'
    $lim = [double]$Rep.Opt.RtLimit
    $P = [int]$Rep.Opt.Pct
    if ($s.N -le 0) { return @('－', 'データなし') }
    if ($s.ErrPct -gt [double]$Rep.Opt.ErrLimit) { $j = 'NG'; $notes.Add('エラー率が基準超過') }
    elseif ($s.Err -gt 0) { if ($j -eq 'OK') { $j = '注意' }; $notes.Add('エラーあり（' + (N0 $s.Err) + ' 件）') }
    if ($s.Pct -gt $lim) { $j = 'NG'; $notes.Add($P.ToString() + '%tile が基準超過') }
    elseif ($s.Pct -gt (Get-ScaledLimit $lim 0.8)) { if ($j -eq 'OK') { $j = '注意' }; $notes.Add($P.ToString() + '%tile が基準の 80% 超') }
    if ($Rep.PerfNg -and $Rep.PerfNg.ContainsKey($s.Label)) { $j = 'NG'; $notes.Add('送信量 NG（' + $Rep.PerfNg[$s.Label] + '）') }
    if ($s.N -ge 30 -and $null -ne $s.Tail -and [Math]::Round($s.Tail, 12) -ge 5 -and $s.P99 -ge 500) { if ($j -eq 'OK') { $j = '注意' }; $notes.Add('ばらつき大（99%tile÷中央値 ' + (N1 $s.Tail) + ' 倍）') }
    if ($null -ne $s.Apdex -and $s.Apdex -lt 0.85) { if ($j -eq 'OK') { $j = '注意' }; $notes.Add('Apdex ' + $s.Apdex.ToString('0.00', $script:Inv)) }
    if ($s.N -lt 30) { $notes.Add('件数が少なく参考値') }
    if ($s.Kind -eq 'HTTP 以外') { $notes.Add('HTTP 以外のサンプル') }
    if ($notes.Count -eq 0) { $notes.Add('基準を満たしています') }
    return @($j, ($notes -join '／'))
}

# ============================================================================= レポート: サマリー
function Get-Points($Rep) {
    $A = $Rep.A; $D = $Rep.D; $T = $A.Total; $P = [int]$Rep.Opt.Pct; $lim = [double]$Rep.Opt.RtLimit
    $pts = New-Object System.Collections.Generic.List[string]
    if ($A.Empty) {
        $where = 'jmeter.log'
        if ($Rep.Log) { $where = 'ログ分析シート' }
        if ($D.Bad -gt 0) {
            $pts.Add('集計できるリクエストがないため、統計値を算出できません。入力ファイルの形式と、読み込めなかった行を確認してください。')
        } else {
            $pts.Add('リクエストの記録がないため、統計値を算出できません。' + $where + 'で試験の実行状況を確認してください。')
        }
        return , $pts
    }
    $thr = ''
    if ($D.Has.Threads -and $A.MaxThreads -gt 0) {
        $thr = '最大 ' + (N0 $A.MaxThreads) + ' スレッド'
        if ($D.SourceCount -gt 1) { $thr += '（送信元別の区間最大を合算）' }
        $thr += '・'
    }
    $pts.Add((DtText $T.First) + ' ～ ' + (DtText $T.LastEnd) + '（' + (DurJa $T.DurSec) + '）に、' + $A.L + ' API・合計 ' + (N0 $T.N) + ' 件のリクエストを集計しました（' + $thr + '平均 ' + (Tps $T.Tps) + '）。')
    if ($T.Err -eq 0) {
        if ($D.Has.Success) { $pts.Add('集計対象のリクエストはすべて成功しました（エラー 0 件）。') }
        else { $pts.Add('エラーは 0 件です。success 列がないデータは応答コードから成否を推定しました。') }
    } else {
        $top = $null
        foreach ($g in $D.Errors.Values) { if ($null -eq $top -or $g.Count -gt $top.Count) { $top = $g } }
        $txt = 'エラーは ' + (N0 $T.Err) + ' 件（エラー率 ' + (Pc $T.ErrRate) + '）でした。'
        if ($top) {
            $bl = $null; $bc = 0L
            foreach ($k in $top.ByLabel.Keys) { if ($top.ByLabel[$k] -gt $bc) { $bc = $top.ByLabel[$k]; $bl = $D.Labels[$k] } }
            $txt += '最も多いエラーは「' + (Get-ErrorTitle $top) + '」（' + (N0 $top.Count) + ' 件・エラー全体の ' + (Pc ($top.Count / [double]$T.Err) 0) + '）です。このうち「' + $bl + '」で ' + (N0 $bc) + ' 件発生しました。'
        }
        $pts.Add($txt)
    }
    $stats = '全体の平均応答時間は ' + (Ms $T.Avg) + '、中央値は ' + (Ms $T.Med)
    if ($P -ne 50 -and $P -ne 99) { $stats += '、' + $P + '%tile は ' + (Ms $T.Pct) }
    $pts.Add($stats + '、99%tile は ' + (Ms $T.P99) + '、最大値は ' + (Ms $T.Max) + ' です。')
    $act = @($A.Labels | Where-Object { $_.N -gt 0 })
    if ($act.Count -ge 2) {
        $sorted = @($act | Sort-Object { $_.Pct })
        if ($sorted[0].Pct -eq $sorted[-1].Pct) {
            $pts.Add('応答時間の ' + $P + '%tile は、どの API も ' + (Ms $sorted[0].Pct) + ' です。')
        } else {
            $pts.Add('応答時間の ' + $P + '%tile は「' + $sorted[-1].Label + '」が最長（' + (Ms $sorted[-1].Pct) + '）、「' + $sorted[0].Label + '」が最短（' + (Ms $sorted[0].Pct) + '）です。')
        }
    }
    $over = @($act | Where-Object { $_.Pct -gt $lim })
    if ($over.Count -gt 0) {
        $names = @($over | Select-Object -First 5 | ForEach-Object { $_.Label })
        $more = ''
        if ($over.Count -gt 5) { $more = ' ほか ' + ($over.Count - 5) + ' 件' }
        $pts.Add($P.ToString() + '%tile の基準（' + ((Format-Limit $lim) + ' ms') + ' 以下）を超えた API は ' + $over.Count + ' 件です（' + ($names -join '、') + $more + '）。')
    } else {
        $pts.Add('集計対象のすべての API が ' + $P + '%tile の基準（' + ((Format-Limit $lim) + ' ms') + ' 以下）を満たしています。')
    }
    if ($D.Has.Latency -and $T.Avg -gt 0) {
        $recv = [Math]::Max(0.0, [double]$T.Avg - [double]$T.AvgLat)
        if ($D.Has.Connect) {
            $con = [double]$T.AvgCon
            $wait = [Math]::Max(0.0, [double]$T.AvgLat - $con)
            $pts.Add('平均応答時間の内訳は、接続 ' + (Ms $con) + '、接続後の処理待ち（最初の 1 バイトまで）' + (Ms $wait) + '、残りのデータの受信 ' + (Ms $recv) + ' です。')
        } else {
            $latM = [double]$T.AvgLat
            $pts.Add('応答が届き始めるまでに平均 ' + (Ms $latM) + '、残りのデータの受信に平均 ' + (Ms $recv) + ' かかりました。接続時間（Connect）の記録がないため、最初の値には接続時間も含まれます。')
        }
    }
    # 前半・後半の変化（評価区間ごと）: 4 区間までは区間ごとに 1 文。5 区間以上は 1 文にまとめ、8 区間を超える場合は、増加が最も大きい区間
    # （劣化（R10）の区間のうち差（後半 − 前半）が最大の区間、無ければ変化率が最大の区間）を必ず含めて 8 区間を書き、残りは区間の数を書く
    $evalTh = @($A.Thirds | Where-Object { $null -ne $_.RtRatio })
    $slowApi = {
        param($r, [string]$pre)
        $topL = @($r.Labels | Where-Object { $null -ne $_.Ratio } | Sort-Object { - $_.Ratio } | Select-Object -First 1)
        if ($topL.Count -gt 0 -and $topL[0].Ratio -ge 1.1) { return ($pre + '最も遅くなった API は「' + $D.Labels[$topL[0].Ix] + '」（' + (Ms $topL[0].First) + ' → ' + (Ms $topL[0].Last) + '、' + (SgnPc (($topL[0].Ratio - 1) * 100)) + '）です。') }
        return ''
    }
    if ($evalTh.Count -le 4) {
        foreach ($r in $evalTh) {
            $pts.Add($r.Name + 'の前半と後半で、平均応答時間は ' + (Ms $r.AvgFirst) + ' → ' + (Ms $r.AvgLast) + '（' + (SgnPc (($r.RtRatio - 1) * 100)) + '）、スループットは ' + (Tps $r.TpsFirst) + ' → ' + (Tps $r.TpsLast) + ' でした。' + (& $slowApi $r ''))
        }
    } else {
        $degTh = @($evalTh | Where-Object { Test-RtDegraded $_ })
        $focus = $null
        if ($degTh.Count -gt 0) { foreach ($x in $degTh) { if ($null -eq $focus -or ($x.AvgLast - $x.AvgFirst) -gt ($focus.AvgLast - $focus.AvgFirst)) { $focus = $x } } }
        else { foreach ($x in $evalTh) { if ($null -eq $focus -or $x.RtRatio -gt $focus.RtRatio) { $focus = $x } } }
        $fi = [Array]::IndexOf($evalTh, $focus)
        $idx = New-Object System.Collections.Generic.List[int]
        $keep = [Math]::Min(8, $evalTh.Count)
        if ($fi -ge $keep) { $keep-- }
        for ($k = 0; $k -lt $keep; $k++) { $idx.Add($k) }
        if ($fi -ge $keep) { $idx.Add($fi) }
        $parts = @($idx | ForEach-Object { $x = $evalTh[$_]; $x.Name + ' ' + (Ms $x.AvgFirst) + ' → ' + (Ms $x.AvgLast) + '（' + (SgnPc (($x.RtRatio - 1) * 100)) + '）' })
        $txt = '評価区間ごとの前半と後半の平均応答時間は、' + ($parts -join '、') + 'でした'
        if ($evalTh.Count -gt $idx.Count) { $txt += '（ほか ' + ($evalTh.Count - $idx.Count) + ' 区間）' }
        $txt += '。'
        if ($degTh.Count -gt 0) {
            $txt += '平均応答時間が 20% 以上（30 ms 以上）増えた区間は ' + $degTh.Count + ' 区間で、差が最も大きいのは' + $focus.Name + '（+' + (Ms ($focus.AvgLast - $focus.AvgFirst)) + '）です。'
        }
        $txt += (& $slowApi $focus ($focus.Name + 'で'))
        $pts.Add($txt)
    }
    # 周期・スパイク（1 秒単位の遅延の集中）: 3 回以上ある場合だけ
    $spk = $A.Spike
    if ($spk -and $spk.Available -and $spk.Events.Count -ge 3) {
        $t0 = 'スパイク（応答時間の遅いリクエストが 1 秒間に集中した時間）を ' + (N0 $spk.Events.Count) + ' 回検出しました'
        $par = New-Object System.Collections.Generic.List[string]
        if ($null -ne $spk.Period) { $par.Add((Get-SpikePeriodText $spk) + 'の周期') }
        if ($spk.PhaseShare -ge 0.6) { $par.Add('毎分 ' + (Sec2 $spk.PhaseSec) + ' 秒前後') }
        $cn0 = Get-SpikeCauseName $spk
        if ($cn0) { $par.Add('遅延の主な内訳: ' + $cn0) }
        if ($par.Count -gt 0) { $t0 += '（' + ($par -join '・') + '）' }
        $pts.Add($t0 + '。原因の手掛かりは周期・スパイク分析シートを参照してください。')
    }
    $pts.Add('Apdex（満足 ' + $D.ApdexT + ' ms 以下・許容 ' + $D.ApdexF + ' ms 以下）は ' + $T.Apdex.ToString('0.000', $script:Inv) + '（' + (Get-ApdexRating $T.Apdex) + '）です。')
    if ($Rep.IsPerf) {
        $ev = @($Rep.PerfRows | Where-Object { $_.Phase -eq 'EVAL' -and $_.RowType -eq 'API' })
        if ($ev.Count -gt 0) {
            $ng = @($ev | Where-Object { $_.Judge -eq 'NG' })
            $txt = '送信量の判定（評価区間・API 別）は OK ' + @($ev | Where-Object { $_.Judge -eq 'OK' }).Count + ' 件・NG ' + $ng.Count + ' 件・参考 ' + @($ev | Where-Object { $_.Judge -like '参考*' }).Count + ' 件です'
            if ($ng.Count -gt 0) { $txt += '（NG: ' + ((@($ng | ForEach-Object { 'ステージ' + $_.Stage + ' ' + $_.ApiId + ' ' + $(if ($null -ne $_.Dev) { SgnPc $_.Dev } else { '-' }) }) | Select-Object -First 6) -join '、') + '）' }
            $pts.Add($txt + '。')
        }
    }
    foreach ($f in $A.Findings) {
        if ($f.Sev -eq '情報' -and ($f.Area -eq 'キャパシティ' -or $f.Area -eq 'データ量' -or ($f.Area -eq '送信量' -and $f.Text -like '目標件数*'))) { $pts.Add($f.Text) }
    }
    $evalChecks = @($Rep.Checks | Where-Object { $_.Result -ne '参考' })
    $okChecks = @($evalChecks | Where-Object { $_.Result -eq '一致' })
    if ($evalChecks.Count -gt 0 -and $okChecks.Count -eq $evalChecks.Count) {
        $cntOthers = @($okChecks | Where-Object { $_.Other -ne 'result_all.jtl' } | ForEach-Object { $_.Other } | Select-Object -Unique)
        $hasSizeOk = (@($okChecks | Where-Object { $_.Other -eq 'result_all.jtl' }).Count -gt 0)
        if ($cntOthers.Count -gt 0 -and $hasSizeOk) {
            $pts.Add('集計に使った JTL の件数・エラー件数はほかの出力ファイル（' + ($cntOthers -join '・') + '）と一致し、result_all.jtl ともファイルサイズが一致しています。')
        } elseif ($cntOthers.Count -gt 0) {
            $pts.Add('集計に使った JTL の件数・エラー件数は、ほかの出力ファイル（' + ($cntOthers -join '・') + '）と一致しています。')
        } elseif ($hasSizeOk) {
            $pts.Add('集計に使った result.jtl は、result_all.jtl とファイルサイズが一致しています。')
        }
    }
    return , $pts
}
# 判定基準と結果（エラー率・応答時間・perf 構成の送信量）の一覧を作る
# 判定の語は、同じ条件の問題点の重要度（説明書の判定ロジック R01～R30）に揃える: 重大 → NG / 警告 → 警告 / 注意 → 注意
function Get-Criteria($Rep) {
    $A = $Rep.A; $T = $A.Total; $P = [int]$Rep.Opt.Pct; $lim = [double]$Rep.Opt.RtLimit; $elim = [double]$Rep.Opt.ErrLimit
    $list = New-Object System.Collections.Generic.List[object]
    if ($A.Empty) {
        $list.Add(@{ Item = 'リクエストの記録'; Std = '1 件以上'; Act = '0 件'; Judge = 'NG'; Note = '集計できるリクエストがありません。' })
    } else {
        $act = @($A.Labels | Where-Object { $_.N -gt 0 })
        # R01（基準超過 = 重大）/ R02（エラーあり = 警告）
        $j = 'OK'
        if ($T.ErrPct -gt $elim) { $j = 'NG' } elseif ($T.Err -gt 0) { $j = '警告' }
        $errNote = if ($Rep.D.Has.Success) { 'HTTP エラー、検証の失敗、タイムアウトなどを含みます。' } else { $script:InferredSuccessNote }
        $list.Add(@{ Item = 'エラー率（全体）'; Std = '≦ ' + $elim + '%'; Act = (Pc $T.ErrRate) + '（' + (N0 $T.Err) + ' 件）'; Judge = $j; Note = $errNote })
        # R03（API ごとの基準超過 = 重大）: 全体のエラー率が基準以内でも不合格になるため、件数を行にする。問題点の表示は 15 API までだが、件数は全件
        $overErr = @($act | Where-Object { $_.ErrPct -gt $elim }).Count
        $j = 'OK'
        if ($overErr -gt 0) { $j = 'NG' }
        $list.Add(@{ Item = 'エラー率が基準を超えた API'; Std = '0 件'; Act = [string]$overErr + ' 件 / ' + $act.Count + ' API'; Judge = $j; Note = 'エラー率が ' + $elim + '% を超えた API の数' })
        $worst = $null
        foreach ($s in $act) { if ($null -eq $worst -or $s.Pct -gt $worst.Pct) { $worst = $s } }
        $over = @($act | Where-Object { $_.Pct -gt $lim }).Count
        $j = 'OK'
        if ($worst.Pct -gt $lim) { $j = 'NG' } elseif ($worst.Pct -gt (Get-ScaledLimit $lim 0.8)) { $j = '注意' }
        $list.Add(@{ Item = '応答時間 ' + $P + '%tile（API 別の最大）'; Key = '応答時間のパーセンタイル（API 別の最大）'; Std = '≦ ' + (Format-Limit $lim) + ' ms'; Act = (Ms $worst.Pct); Judge = $j; Note = '最大値を記録した API は ' + $worst.Label })
        $j = 'OK'
        if ($over -gt 0) { $j = 'NG' }
        $list.Add(@{ Item = '応答時間の基準を超えた API'; Std = '0 件'; Act = [string]$over + ' 件 / ' + $act.Count + ' API'; Judge = $j; Note = $P.ToString() + '%tile が ' + (Format-Limit $lim) + ' ms を超えた API の数' })
    }
    if ($Rep.IsPerf) {
        $ev = @($Rep.PerfRows | Where-Object { $_.Phase -eq 'EVAL' -and $_.RowType -eq 'API' })
        $ng = @($ev | Where-Object { $_.Judge -eq 'NG' }).Count
        $ok = @($ev | Where-Object { $_.Judge -eq 'OK' }).Count
        $rf = @($ev | Where-Object { $_.Judge -like '参考*' }).Count
        $j = 'OK'
        if ($ng -gt 0) { $j = 'NG' } elseif ($ev.Count -eq 0 -or $ok -eq 0) { $j = '－' }
        $src = '集計 CSV（perf_summary）の判定'
        if (-not $Rep.HasSummary) { $src = 'JTL から再計算（参考値）' }
        $list.Add(@{ Item = '送信量（評価区間・API 別）'; Std = '目標 ±' + $Rep.Tol + '%'; Act = 'NG ' + $ng + ' / OK ' + $ok + ' / 参考 ' + $rf; Judge = $j; Note = $src + '。参考 = 目標件数 20 件未満' })
    }
    if ($Rep.Log) {
        $e = [int]$Rep.Log.Levels['ERROR']
        $fat = if ($Rep.Log.Levels.Contains('FATAL')) { [int]$Rep.Log.Levels['FATAL'] } else { 0 }
        # R21（FATAL・結果に影響する重大なエラー = 重大）/ R22（ERROR = 警告）
        $j = 'OK'
        if ($Rep.Log.Fatal.Count -gt 0 -or $fat -gt 0) { $j = 'NG' } elseif ($e -gt 0) { $j = '警告' }
        $actLog = 'ERROR ' + (N0 $e) + ' 件 / WARN ' + (N0 ([int]$Rep.Log.Levels['WARN'])) + ' 件'
        if ($fat -gt 0) { $actLog = 'FATAL ' + (N0 $fat) + ' 件 / ' + $actLog }
        $list.Add(@{ Item = 'JMeter ログのエラー'; Std = 'ERROR 0 件'; Act = $actLog; Judge = $j; Note = 'NG = メモリ不足・入力エラー・FATAL など結果に影響する重大なエラー、警告 = ERROR がある' })
    }
    if (-not $A.Empty) {
        # R10（劣化 = 警告）: 劣化の条件を満たす区間があれば、そのうち差（後半 − 前半）が最大の区間を表示する（問題点の警告と同じ区間）。
        # 無ければ変化率が最大の区間を OK として表示する
        $stItem = '応答時間の安定性（前半→後半）'; $stStd = '増加 20% 未満 または 30 ms 未満'
        $evalTh = @($A.Thirds | Where-Object { $null -ne $_.RtRatio })
        $degTh = @($evalTh | Where-Object { Test-RtDegraded $_ })
        $skipText = Get-ThirdsSkipText $A
        $r = $null
        $j = 'OK'
        if ($degTh.Count -gt 0) {
            foreach ($x in $degTh) { if ($null -eq $r -or ($x.AvgLast - $x.AvgFirst) -gt ($r.AvgLast - $r.AvgFirst)) { $r = $x } }
            $j = '警告'
        } else {
            foreach ($x in $evalTh) { if ($null -eq $r -or $x.RtRatio -gt $r.RtRatio) { $r = $x } }
        }
        if ($r) {
            $act2 = (SgnPc (($r.RtRatio - 1) * 100)) + '（' + (Ms $r.AvgFirst) + ' → ' + (Ms $r.AvgLast) + '）'
            $stNote = $r.Name + 'の前半 1/3 と後半 1/3 の平均応答時間の比較（全 API）'
            if ($degTh.Count -gt 1) {
                $others = @($degTh | Where-Object { -not [object]::ReferenceEquals($_, $r) } | ForEach-Object { [string]$_.Name })
                $stNote += '。基準を超えた区間は ' + $degTh.Count + ' 区間（表示していない区間: ' + ($others -join '・') + '）'
            }
            if ($skipText) { $stNote += '。' + $skipText }
            $list.Add(@{ Item = $stItem; Std = $stStd; Act = $act2; Judge = $j; Note = $stNote })
        } else {
            if (-not $skipText) { $skipText = '定常状態の前半と後半を比べられないため評価していません' }
            $list.Add(@{ Item = $stItem; Std = $stStd; Act = '－'; Judge = '－'; Note = $skipText })
        }
        # R13: 0.70 未満 = 警告 / 0.70 以上 0.85 未満 = 注意
        $j = 'OK'
        if ($A.Total.Apdex -lt 0.7) { $j = '警告' } elseif ($A.Total.Apdex -lt 0.85) { $j = '注意' }
        $list.Add(@{ Item = 'Apdex（T=' + $Rep.D.ApdexT + ' ms）'; Key = 'Apdex（全体）'; Std = '≧ 0.85（良い）'; Act = $A.Total.Apdex.ToString('0.000', $script:Inv) + '（' + (Get-ApdexRating $A.Total.Apdex) + '）'; Judge = $j; Note = '利用者の満足度の指標（1.00 が最高）。0.70 未満は警告、0.70 以上 0.85 未満は注意' })
    }
    return , $list
}
# 「サマリー」シート（総合判定・概要・主要指標・判定基準と結果・ポイント・問題点・API 別の結果）を作る
function Build-Summary($book, $Rep) {
    $sh = New-Sheet $book 'サマリー'
    $sh.TabColor = $script:CAccent
    $A = $Rep.A; $D = $Rep.D; $T = $A.Total; $P = [int]$Rep.Opt.Pct; $lim = [double]$Rep.Opt.RtLimit
    SetW $sh 1 1.6
    for ($c = 2; $c -le 13; $c++) { SetW $sh $c 11.6 }
    SetC $sh 1 2 'JMeter 性能試験結果レポート' 'title'
    SetH $sh 1 32
    SetM $sh 2 2 2 13 ($Rep.TitleLine) 'n.s9.wrap'
    $itemNote = ''
    if ($Rep.ItemsName) { $itemNote = '出力項目の説明は「' + $Rep.ItemsName + '」にあります。' }
    SetM $sh 3 2 3 13 ('総合判定と「判定基準と結果」を確認し、警告や NG があれば「問題点・リスクと推奨対応」を参照してください。' + $itemNote + '各指標の計算方法は「' + $script:GuideName + '.xlsx」で確認できます。') 'note'
    $r = H2 $sh 5 '総合判定' 13
    $v = $Rep.Verdict
    $vst = 'vng'
    if ($v.Level -eq '合格') { $vst = 'vok' }
    SetM $sh $r 2 ($r + 3) 4 $v.Level $vst
    Add-Item $sh '判定' '総合判定' '' $r 2
    Add-Item $sh '文章' '判定の理由' '' $r 5
    $reason = New-Object System.Collections.Generic.List[string]
    if ($v.Level -eq '合格') {
        $message = '集計結果に「重大」または「警告」に該当する問題はありません。'
        if (@($Rep.Criteria | Where-Object { $_.Judge -eq '－' }).Count -gt 0) {
            $message += '評価できなかった項目（－）は「判定基準と結果」の補足をご確認ください。'
        }
        $reason.Add($message)
    }
    elseif ($v.Level -eq '要確認') { $reason.Add('警告が ' + $v.Warn + ' 件あります。「問題点・リスクと推奨対応」で、試験結果への影響を確認してください。') }
    else {
        $ngItems = @($Rep.Criteria | Where-Object { $_.Judge -eq 'NG' } | ForEach-Object { $_.Item })
        $ngText = '基準を満たしていない項目があります'
        if ($ngItems.Count -gt 0) { $ngText += '（' + ($ngItems -join '・') + '）' }
        $reason.Add($ngText + '。')
    }
    $reason.Add('重大 ' + $v.Crit + ' 件・警告 ' + $v.Warn + ' 件・注意 ' + $v.Caut + ' 件')
    if (-not $A.Empty) {
        $reason.Add('総リクエスト ' + (N0 $T.N) + ' 件・エラー率 ' + (Pc $T.ErrRate) + '・' + $P + '%tile ' + (Ms $T.Pct) + '・スループット ' + (Tps $T.Tps) + '（' + (DurJa $T.DurSec) + '）')
    }
    $vtx = 'vtx'
    if ($v.Level -ne '合格') { $vtx = 'vtx.w' }
    SetM $sh $r 5 ($r + 3) 13 ($reason -join "`n") $vtx
    for ($k = 0; $k -lt 4; $k++) { SetH $sh ($r + $k) 19.5 }
    $r += 5
    # ---- 試験の概要
    $r = H2 $sh $r '試験の概要' 13
    $O = $Rep.Overview
    for ($k = 0; $k -lt $O.Count; $k += 2) {
        $kv1 = $O[$k]
        if ($k + 1 -lt $O.Count) {
            KV $sh $r 2 3 4 7 $kv1[0] $kv1[1]
            $kv2 = $O[$k + 1]
            KV $sh $r 8 9 10 13 $kv2[0] $kv2[1]
        } else {
            # 最後の 1 項目（結果フォルダなど長い値）は横幅いっぱいに表示する
            KV $sh $r 2 3 4 13 $kv1[0] $kv1[1]
        }
        $r++
    }
    $r++
    # ---- 主要指標
    $r = H2 $sh $r '主要指標' 13
    $tiles = New-Object System.Collections.Generic.List[object]
    # (名前, 値, 表示形式, 単位・補足, 警告色にするか, 出力項目一覧での項目名（省略時は名前）)
    if ($A.Empty) {
        $tiles.Add(@('総リクエスト数', 0, 'int', '件', $true, ''))
    } else {
        $errFlag = ($T.ErrPct -gt [double]$Rep.Opt.ErrLimit)
        $tiles.Add(@('総リクエスト数', $T.N, 'int', ('件（成功 ' + (N0 ($T.N - $T.Err)) + '・エラー ' + (N0 $T.Err) + '）'), $false, ''))
        $tiles.Add(@('エラー率', $T.ErrRate, 'pct', ('基準 ≦ ' + $Rep.Opt.ErrLimit + '%'), ($errFlag -or $T.Err -gt 0), ''))
        $tpsDisp = if ($null -eq $T.Tps) { '-' } else { $T.Tps }
        $tiles.Add(@('スループット（平均）', $tpsDisp, 'd2', '件/秒', $false, ''))
        $tiles.Add(@('Apdex', $T.Apdex, 'd3', ((Get-ApdexRating $T.Apdex) + '（T=' + $D.ApdexT + ' ms）'), ($T.Apdex -lt 0.85), ''))
        $tiles.Add(@('平均応答時間', $T.Avg, (MsF $T.Avg), 'ms', $false, ''))
        $tiles.Add(@(($P.ToString() + '%tile 応答時間'), $T.Pct, (MsF $T.Pct), ('ms（基準 ≦ ' + (Format-Limit $lim) + '）'), ($T.Pct -gt $lim), '判定のパーセンタイル応答時間'))
        $p2 = 99
        if ($P -eq 99) { $p2 = 95 }
        $v2 = $T.P99
        if ($p2 -eq 95) { $v2 = $T.P95 }
        $tiles.Add(@(($p2.ToString() + '%tile 応答時間'), $v2, (MsF $v2), 'ms', $false, '比較のパーセンタイル応答時間'))
        $tiles.Add(@('最大応答時間', $T.Max, 'int', 'ms', $false, ''))
    }
    $ti = 0
    foreach ($tile in $tiles) {
        $row = $r + [int][Math]::Floor($ti / 4) * 4
        $c1 = 2 + ($ti % 4) * 3
        $valStyle = 'kpiv.' + $tile[2]
        if ($tile[4]) { $valStyle = 'kpiv.wb.' + $tile[2] }
        SetM $sh $row $c1 $row ($c1 + 2) $tile[0] 'kpil'
        SetM $sh ($row + 1) $c1 ($row + 1) ($c1 + 2) $tile[1] $valStyle
        SetM $sh ($row + 2) $c1 ($row + 2) ($c1 + 2) $tile[3] 'kpiu'
        SetH $sh ($row + 1) 30
        $tk = [string]$tile[0]
        if ($tile[5]) { $tk = [string]$tile[5] }
        Add-Item $sh '指標' $tk ([string]$tile[0]) $row $c1
        $ti++
    }
    $r += [int][Math]::Ceiling($tiles.Count / 4.0) * 4
    # ---- 判定基準と結果
    $r = H2 $sh $r '判定基準と結果' 13
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($cr in $Rep.Criteria) { $rows.Add(@($cr.Item, $cr.Std, $cr.Act, (JudgeCv $cr.Judge), $cr.Note)) }
    $tb = Write-Table $sh $r 2 @((Col '判定項目' '' '' 3 $true), (Col '基準' '' 'c' 2), (Col '実績' '' 'c' 2), (Col '判定' '' 'c'), (Col '補足' '' '' 4 $true)) $rows
    # 判定項目（表の行）も出力項目として記録する（項目名に基準の値が入るものは、値を含まない名前で引く）
    $rr = $tb.FirstRow
    foreach ($cr in $Rep.Criteria) {
        $ck = [string]$cr.Item
        if ($cr.Key) { $ck = [string]$cr.Key }
        Add-Item $sh '判定項目' $ck ([string]$cr.Item) $rr 2
        $rr++
    }
    $r = $tb.NextRow
    $r = Note $sh ($r - 1) ('判定: NG = 基準を満たさない（不合格の要因）／ 警告 = 確認が必要（要確認の要因）／ 注意 = 確認を推奨（総合判定は変わりません）／ － = 評価なし（補足に理由）。判定の基準はパラメータで変更できます（-ErrorRateLimit / -Percentile / -ResponseTimeLimit。試験情報シートの「このレポートの判定基準」）。') 13
    $r++
    # ---- ポイント
    $r = H2 $sh $r 'ポイント（数値から読み取れること）' 13
    if ($Rep.Points.Count -gt 0) { Add-Item $sh '文章' 'ポイント（番号付きの文）' '' $r 2 }
    $k = 1
    foreach ($pt in $Rep.Points) {
        SetM $sh $r 2 $r 13 ([string]$k + '. ' + $pt) 'n.wrap.top'
        $r++
        $k++
    }
    $r++
    # ---- 問題点・リスクと推奨対応
    $r = H2 $sh $r '問題点・リスクと推奨対応' 13
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($f in $A.Findings) {
        if ($f.Sev -eq '情報') { continue }
        $rows.Add(@((JudgeCv $f.Sev), $f.Area, $f.Target, $f.Text, $f.Action))
    }
    if ($rows.Count -eq 0) { $rows.Add(@((Cv '－' 'nv'), '－', '－', '問題点は検出されませんでした。', '－')) }
    $tb = Write-Table $sh $r 2 @((Col '重要度' '' 'c'), (Col '観点' '' 'c' 1 $true), (Col '対象' '' '' 2 $true), (Col '内容（根拠の数値）' '' '' 4 $true), (Col '推奨される対応' '' '' 4 $true)) $rows
    $r = $tb.NextRow
    $r = Note $sh ($r - 1) '重要度: 重大 = 基準を満たしていない（不合格の要因）／ 警告 = 結果の妥当性や品質に影響する可能性がある（要確認の要因）／ 注意 = 傾向として確認を推奨（総合判定は変わりません）。' 13
    $r++
    # ---- API 別の結果（概要）
    $r = H2 $sh $r 'API 別の結果（概要）' 13
    $rows = New-Object System.Collections.Generic.List[object]
    $labels = Sort-Labels $A
    $shown = 0
    foreach ($s in $labels) {
        if ($shown -ge 40) { break }
        $jg = Get-LabelJudge $s $Rep
        $errV = $s.ErrRate
        if ($s.Err -gt 0) { $errV = Cv $s.ErrRate 'w' }
        $pV = $s.Pct
        if ($null -ne $s.Pct -and $s.Pct -gt $lim) { $pV = Cv $s.Pct 'wb' }
        $rows.Add(@($s.Label, $s.N, $errV, $s.Avg, $pV, $s.Max, $s.Tps, $s.Apdex, (JudgeCv $jg[0])))
        $shown++
    }
    $tb = Write-Table $sh $r 2 @((Col 'API（ラベル）' '' '' 4 $true), (Col '件数' 'int'), (Col 'エラー率' 'pct'), (Col '平均(ms)' 'd1'), (Col ($P.ToString() + '%tile(ms)') 'd1' '' 1 $false '判定のパーセンタイル(ms)'), (Col '最大(ms)' 'int'), (Col '件/秒' 'd2'), (Col 'Apdex' 'd3'), (Col '判定' '' 'c')) $rows
    $r = $tb.NextRow
    if ($labels.Count -gt 40) { $r = Note $sh ($r - 1) ('API が 40 件を超えるため、先頭の 40 件だけを表示しています（全件は「API別統計」シート）。') 13; $r++ }
    # ---- シートの構成
    $r = H2 $sh $r 'シートの構成' 13
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($e in $Rep.Toc) { $rows.Add(@($e[0], $e[1])) }
    $tb = Write-Table $sh $r 2 @((Col 'シート' '' '' 3), (Col '内容' '' '' 9 $true)) $rows
    $rr = $tb.FirstRow
    foreach ($e in $Rep.Toc) {
        SetM $sh $rr 2 $rr 4 $e[0] 'td.link'
        $sh.Links.Add(@((CRef $rr 2), $e[0]))
        $rr++
    }
}

# ============================================================================= レポート: API別統計
function Build-ApiSheet($book, $Rep) {
    $sh = New-Sheet $book 'API別統計'
    $A = $Rep.A; $D = $Rep.D; $P = [int]$Rep.Opt.Pct; $lim = [double]$Rep.Opt.RtLimit; $elim = [double]$Rep.Opt.ErrLimit
    $last = 25
    $r = Sheet-Header $sh 'API 別の統計' $Rep.TitleLine ('API（JMeter のラベル = HTTP リクエストの名前）ごとの件数・エラー・応答時間・スループットです。応答時間の単位は ms、パーセンタイルは全件から算出しています（HTML レポートとの違いは説明書を参照）。判定は エラー率 ≦ ' + $elim + '%・' + $P + '%tile ≦ ' + (Format-Limit $lim) + ' ms の基準によります。文字色が警告色の値は、基準を超えた値（エラー率・判定のパーセンタイル。太字）、エラーが 1 件以上ある値、Apdex が 0.85 未満の値、判定が OK 以外の判定・コメントです。') $last
    $grpName = 'スレッドグループ'
    if ($Rep.IsPerf) { $grpName = '集計グループ' }
    $cols = @((Col 'No' 'int' 'c'), (Col 'API（ラベル）' '' '' 1 $true), (Col '区分' '' 'c' 1 $true), (Col $grpName '' '' 1 $true), (Col '件数' 'int'), (Col 'エラー' 'int'), (Col 'エラー率' 'pct'),
        (Col '平均(ms)' 'd1'), (Col '最小(ms)' 'int'), (Col '中央値(ms)' 'd1'), (Col '90%tile(ms)' 'd1'), (Col '95%tile(ms)' 'd1'), (Col '99%tile(ms)' 'd1'), (Col '最大(ms)' 'int'),
        (Col '標準偏差(ms)' 'd1'), (Col 'スループット(件/秒)' 'd2'), (Col '受信(KB/秒)' 'd2'), (Col '送信(KB/秒)' 'd2'), (Col '平均受信サイズ(バイト)' 'int'), (Col '平均Latency(ms)' 'd1'),
        (Col '平均Connect(ms)' 'd1'), (Col 'Apdex' 'd3'), (Col '判定' '' 'c'), (Col 'コメント' '' '' 1 $true))
    SetWs $sh 2 @(5, 34, 8, 14, 9, 7.5, 8.5, 8.5, 7.5, 8.5, 8.5, 8.5, 8.5, 8.5, 8.5, 10, 8.5, 8.5, 10, 9, 9, 7, 7, 42)
    $rows = New-Object System.Collections.Generic.List[object]
    $labels = Sort-Labels $A
    $no = 1
    foreach ($s in $labels) {
        $jg = Get-LabelJudge $s $Rep
        $grp = $s.Group
        if ($Rep.IsPerf) { $grp = $s.Cont }
        $err = $s.Err; $errR = $s.ErrRate
        if ($s.Err -gt 0) { $err = Cv $s.Err 'w'; $errR = Cv $s.ErrRate 'w' }
        if ($null -ne $s.ErrPct -and $s.ErrPct -gt $elim) { $errR = Cv $s.ErrRate 'wb' }
        $pv = @($s.P90, $s.P95, $s.P99)
        $pIdx = @{ 90 = 0; 95 = 1; 99 = 2 }
        if ($pIdx.ContainsKey($P) -and $null -ne $s.Pct -and $s.Pct -gt $lim) { $pv[$pIdx[$P]] = Cv $s.Pct 'wb' }
        $med = $s.Med
        if ($P -eq 50 -and $null -ne $s.Pct -and $s.Pct -gt $lim) { $med = Cv $s.Med 'wb' }
        $lat = $s.AvgLat; $con = $s.AvgCon
        if (-not $D.Has.Latency) { $lat = '-' }
        if (-not $D.Has.Connect) { $con = '-' }
        $tx = $s.TxKBs; $rx = $s.RxKBs; $ab = $s.AvgBytes
        if (-not $D.Has.Sent) { $tx = '-' }
        if (-not $D.Has.Bytes) { $rx = '-'; $ab = '-' }
        $ap = $s.Apdex
        if ($null -ne $s.Apdex -and $s.Apdex -lt 0.85) { $ap = Cv $s.Apdex 'w' }
        $cm = $jg[1]
        if ($jg[0] -ne 'OK') { $cm = Cv $jg[1] 'w' }
        $rows.Add(@($no, $s.Label, $s.Kind, $grp, $s.N, $err, $errR, $s.Avg, $s.Min, $med, $pv[0], $pv[1], $pv[2], $s.Max, $s.Std, $s.Tps, $rx, $tx, $ab, $lat, $con, $ap, (JudgeCv $jg[0]), $cm))
        $no++
    }
    $T = $A.Total
    if (-not $A.Empty) {
        $lat = $T.AvgLat; $con = $T.AvgCon; $tx = $T.TxKBs; $rx = $T.RxKBs; $ab = $T.AvgBytes
        if (-not $D.Has.Latency) { $lat = '-' }
        if (-not $D.Has.Connect) { $con = '-' }
        if (-not $D.Has.Sent) { $tx = '-' }
        if (-not $D.Has.Bytes) { $rx = '-'; $ab = '-' }
        $rows.Add(@{ Style = 'tot'; Values = @('', '全体（合計）', '', '', $T.N, $T.Err, $T.ErrRate, $T.Avg, $T.Min, $T.Med, $T.P90, $T.P95, $T.P99, $T.Max, $T.Std, $T.Tps, $rx, $tx, $ab, $lat, $con, $T.Apdex, '', '') })
    }
    $tb = Write-Table $sh $r 2 $cols $rows
    if ($A.Empty) { Add-Toc $sh 'リクエストの記録が無いため、集計値はありません' } else { Add-Toc $sh 'API ごとの件数・エラー率・応答時間（平均・パーセンタイル）・スループット・Apdex・判定' }
    $sh.FreezeRows = $tb.HeaderRow
    $sh.FreezeCols = 3
    $sh.PrintRows = '$' + $tb.HeaderRow + ':$' + $tb.HeaderRow
    if ($labels.Count -gt 0) {
        $sh.Filter = (CRef $tb.HeaderRow 2) + ':' + (CRef ($tb.FirstRow + $labels.Count - 1) $last)
        $pc = @{ 50 = 11; 90 = 12; 95 = 13; 99 = 14 }
        $col = $pc[$P]
        $sh.DataBars.Add(@(((CRef $tb.FirstRow $col) + ':' + (CRef ($tb.FirstRow + $labels.Count - 1) $col)), '8D99AE'))
        $sh.DataBars.Add(@(((CRef $tb.FirstRow 8) + ':' + (CRef ($tb.FirstRow + $labels.Count - 1) 8)), 'B3868F'))
    }
    $r = $tb.NextRow
    # ---- 応答時間の内訳
    if ($D.Has.Latency -and -not $A.Empty) {
        $r = H2 $sh $r '応答時間の内訳（平均）' $last
        Add-Toc $sh '応答時間の内訳（接続・処理待ち・受信）'
        $bdNote = '応答時間（elapsed）= 接続（Connect）＋ サーバの処理待ち（Latency − Connect: 送信してから最初の 1 バイトを受け取るまで）＋ 受信（elapsed − Latency: 残りを受け取る時間）。待ちが大きい場合はサーバ側の処理、接続が大きい場合は接続の確立（KeepAlive・TLS）、受信が大きい場合は応答サイズ・帯域が主な要因です。'
        if (-not $D.Has.Connect) { $bdNote += '（この JTL に Connect 列は無いため、接続・新規接続は「-」とし、処理待ちには接続の確立を含みます。）' }
        $r = Note $sh $r $bdNote $last
        $rows = New-Object System.Collections.Generic.List[object]
        $no = 1
        foreach ($s in $labels) {
            if ($s.N -le 0) { continue }
            $conNum = if ($D.Has.Connect) { [double]$s.AvgCon } else { 0.0 }
            $wait = [Math]::Max(0.0, [double]$s.AvgLat - $conNum)
            $recv = [Math]::Max(0.0, [double]$s.Avg - [double]$s.AvgLat)
            $tot = [double]$s.Avg
            $conDisp = if ($D.Has.Connect) { $conNum } else { '-' }
            $conPct = if ($D.Has.Connect) { Div $conNum $tot } else { '-' }
            $cnRat = if ($D.Has.Connect) { $s.CnRatio } else { '-' }
            $rows.Add(@($no, $s.Label, $conDisp, $wait, $recv, $tot, $conPct, (Div $wait $tot), (Div $recv $tot), $cnRat))
            $no++
        }
        $t2 = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col 'API（ラベル）' '' '' 1 $true), (Col '接続(ms)' 'd1'), (Col '処理待ち(ms)' 'd1'), (Col '受信(ms)' 'd1'), (Col '平均応答時間(ms)' 'd1'),
            (Col '接続の割合' 'pct1'), (Col '処理待ちの割合' 'pct1'), (Col '受信の割合' 'pct1'), (Col '新規接続の割合' 'pct1')) $rows
        if ($rows.Count -gt 0) {
            $n = [Math]::Min($rows.Count, 30)
            $cats = New-Object System.Collections.Generic.List[string]
            $v1 = New-Object System.Collections.Generic.List[object]; $v2 = New-Object System.Collections.Generic.List[object]; $v3 = New-Object System.Collections.Generic.List[object]
            for ($k = 0; $k -lt $n; $k++) {
                $cats.Add([string]$rows[$k][1])
                if ($D.Has.Connect) { $v1.Add($rows[$k][2]) }
                $v2.Add($rows[$k][3]); $v3.Add($rows[$k][4])
            }
            $fr = $t2.FirstRow; $lr = $t2.FirstRow + $n - 1
            $h = [Math]::Max(14, $n + 6)
            $bdSeries = if ($D.Has.Connect) {
                @(@{ Name = '接続'; NameRef = (ARef $sh $t2.HeaderRow 4 $t2.HeaderRow 4); Ref = (ARef $sh $fr 4 $lr 4); Values = $v1.ToArray(); Color = $script:CAccent },
                  @{ Name = '処理待ち'; NameRef = (ARef $sh $t2.HeaderRow 5 $t2.HeaderRow 5); Ref = (ARef $sh $fr 5 $lr 5); Values = $v2.ToArray(); Color = '7D8AA3' },
                  @{ Name = '受信'; NameRef = (ARef $sh $t2.HeaderRow 6 $t2.HeaderRow 6); Ref = (ARef $sh $fr 6 $lr 6); Values = $v3.ToArray(); Color = 'BFBFBF' })
            } else {
                @(@{ Name = '処理待ち'; NameRef = (ARef $sh $t2.HeaderRow 5 $t2.HeaderRow 5); Ref = (ARef $sh $fr 5 $lr 5); Values = $v2.ToArray(); Color = '7D8AA3' },
                  @{ Name = '受信'; NameRef = (ARef $sh $t2.HeaderRow 6 $t2.HeaderRow 6); Ref = (ARef $sh $fr 6 $lr 6); Values = $v3.ToArray(); Color = 'BFBFBF' })
            }
            Add-Chart $sh 13 $t2.HeaderRow 25 ($t2.HeaderRow + $h) @{ Type = 'barStack'; Title = '応答時間の内訳（平均・ms）'; CatRef = (ARef $sh $fr 3 $lr 3); Cats = $cats.ToArray(); YFmt = '#,##0'; Series = $bdSeries }
            $r = [Math]::Max($t2.NextRow, $t2.HeaderRow + $h + 2)
        } else { $r = $t2.NextRow }
    }
    # ---- スレッドグループ
    if ($D.TgNames.Count -gt 0) {
        $r = H2 $sh $r 'スレッドグループ（JTL のスレッド名から集計）' $last
        Add-Toc $sh 'スレッドグループ別のスレッド数・件数'
        if ($D.SourceCount -gt 1) {
            $r = Note $sh $r 'マージ出力では、同じスレッドグループ名の「起動したスレッド数（ログ）」および「同時に動いた最大スレッド数」は送信元ごとの最大値を合算しています（送信元ごとに最大値の発生時刻が異なる場合があります）。' $last
        }
        $rows = New-Object System.Collections.Generic.List[object]
        $plan = @{}
        if ($Rep.Log) { foreach ($tg in $Rep.Log.ThreadGroups) { $plan[$tg.Name] = $tg } }
        for ($k = 0; $k -lt $D.TgNames.Count; $k++) {
            $nm = $D.TgNames[$k]
            $pl = '-'; $rp = '-'
            if ($plan.ContainsKey($nm)) { $pl = $plan[$nm].Threads; if ($null -ne $plan[$nm].Ramp) { $rp = $plan[$nm].Ramp } }
            $mx = '-'
            if ($D.Has.GrpThreads) {
                if ($D.SourceCount -gt 1 -and $D.TgSrcMax.Count -gt 0) {
                    $sumTg = 0
                    foreach ($tgm in $D.TgSrcMax.Values) {
                        $sv0 = $tgm[$k]
                        if ($null -ne $sv0) { $sumTg += [int]$sv0 }
                    }
                    $mx = $sumTg
                } else {
                    $mx = $D.TgMax[$k]
                }
            }
            $rows.Add(@($nm, $pl, $rp, $mx, $D.TgN[$k]))
        }
        $t3 = Write-Table $sh $r 2 @((Col 'スレッドグループ' '' '' 2 $true), (Col '起動したスレッド数（ログ）' 'int'), (Col 'Ramp-Up(秒)' 'int'), (Col '同時に動いた最大スレッド数' 'int'), (Col '件数' 'int')) $rows
        $r = $t3.NextRow
    }
}

# ============================================================================= レポート: 時系列
function Build-TimeSeries($book, $Rep) {
    $sh = New-Sheet $book '時系列'
    $A = $Rep.A; $D = $Rep.D
    $bl = $A.Buckets
    $cols = New-Object System.Collections.Generic.List[object]
    $cols.Add((Col '時刻' '' 'c')); $cols.Add((Col '経過' '' 'c'))
    # perf 構成の「区間」列は、区間時刻表（perf_windows）がある場合だけ出力する（無ければ全行が空欄になるため）
    $hasPhase = [bool]($Rep.IsPerf -and $Rep.Windows -and $Rep.Windows.Count -gt 0)
    if ($hasPhase) { $cols.Add((Col '区間' '' 'c')) }
    foreach ($x in @((Col '件数' 'int'), (Col 'スループット(件/秒)' 'd2'), (Col 'エラー' 'int'), (Col 'エラー率' 'pct'), (Col '平均(ms)' 'd1'), (Col '90%tile(ms)' 'd1'), (Col '95%tile(ms)' 'd1'), (Col '最大(ms)' 'int'))) { $cols.Add($x) }
    if ($D.Has.Threads) { $cols.Add((Col 'スレッド数' 'int')) }
    if ($D.Has.Bytes) { $cols.Add((Col '受信(KB/秒)' 'd2')) }
    if ($D.Has.Sent) { $cols.Add((Col '送信(KB/秒)' 'd2')) }
    if ($D.Has.Connect) { $cols.Add((Col '平均Connect(ms)' 'd1')) }
    $last = 1 + $cols.Count
    $last = [Math]::Max($last, 15)
    # 取得していない受信量は 0 と区別し、列とグラフを省く。
    $fourth = if ($D.Has.Threads) { '・スレッド数' } elseif ($D.Has.Bytes) { '・受信量' } else { '' }
    $desc = 'JTL を ' + $A.BucketSec + ' 秒ごとに集計した推移です（時刻は区間の開始。最初と最後の区間は、実行していた時間でスループットを計算）。グラフで、立ち上がり・定常・終了の様子や、応答時間の増加・エラーの集中・スループットの低下が起きた時刻を確認できます。'
    if ($D.Has.Threads -and $D.SourceCount -gt 1) {
        $desc += 'スレッド数は、送信元ごとの区間最大値の合計です。送信元ごとに最大値の発生時刻が異なる場合があります。'
    }
    # perf 構成の「区間」列の表記（S1 EVAL など）の読み方を示す
    if ($hasPhase) {
        # 区間の種類は、この試験の区間時刻表にあるものだけを挙げる
        $kinds = New-Object System.Collections.Generic.List[string]
        foreach ($pn in $script:PhaseNames) {
            if (-not $pn -or -not $script:PhaseJa.ContainsKey($pn)) { continue }
            foreach ($w in $Rep.Windows) { if ($w.Phase -eq $pn) { $kinds.Add($pn + ' = ' + ($script:PhaseJa[$pn] -replace '（.*$', '')); break } }
        }
        $desc += '「区間」の列は、S + ステージ（負荷倍率の段階）の番号と、区間の種類（' + ($kinds -join ' / ') + '）です。'
    }
    # 集計の間隔が長いと、短いスパイクは各区間の平均に埋もれる（1 秒単位の分析は別のシート）
    if (-not $A.Empty) {
        $desc += '1 秒単位の遅延の集中（スパイク）・周期は「周期・スパイク分析」シートで確認できます'
        if ($A.BucketSec -ge 30) { $desc += '（この ' + $A.BucketSec + ' 秒の間隔では、1 分程度の周期で起きる短いスパイクは平均に埋もれます）' }
        $desc += '。'
    }
    $shTitle = '時系列（スループット・応答時間・エラー' + $fourth + 'の推移）'
    $r = Sheet-Header $sh $shTitle $Rep.TitleLine $desc $last '推移のグラフ'
    $widths = New-Object System.Collections.Generic.List[double]
    foreach ($c in $cols) { $widths.Add(9.5) }
    SetWs $sh 2 $widths
    if ($A.Empty) { [void](Note $sh $r 'データがありません。' $last); Add-Toc $sh 'リクエストの記録が無いため、データはありません'; return }
    Add-Toc $sh ([string]$A.BucketSec + ' 秒ごとのスループット・応答時間・エラー' + $fourth + 'の推移（グラフ）と集計表')
    $chartTop = $r
    $tableTop = $chartTop + 34
    $isMulti = ((FromEpoch $bl[0].Start).Date -ne (FromEpoch $bl[$bl.Count - 1].Start).Date)
    $t0 = $A.Total.First
    $rows = New-Object System.Collections.Generic.List[object]
    $cats = New-Object System.Collections.Generic.List[string]
    foreach ($o in $bl) {
        $dt = FromEpoch $o.Start
        $tm = $dt.ToString('HH:mm:ss', $script:Inv)
        if ($isMulti) {
            $tmFmt = if ($A.BucketSec -lt 60) { 'MM/dd HH:mm:ss' } else { 'MM/dd HH:mm' }
            $tm = $dt.ToString($tmFmt, $script:Inv)
        }
        $cats.Add($tm)
        $vals = New-Object System.Collections.Generic.List[object]
        $vals.Add($tm); $vals.Add((Hms (($o.Start - $t0) / 1000.0)))
        if ($hasPhase) {
            $ph = ''
            $mid = $o.Start + [long]$A.BucketSec * 500L
            foreach ($w in $Rep.Windows) { if ($null -ne $w.StartMs -and $null -ne $w.EndMs -and $mid -ge $w.StartMs -and $mid -lt $w.EndMs) { $ph = 'S' + $w.Stage + ' ' + $w.Phase } }
            $vals.Add($ph)
        }
        $er = $o.Err
        if ($o.Err -gt 0) { $er = Cv $o.Err 'w' }
        $vals.Add($o.N); $vals.Add($o.Tps); $vals.Add($er); $vals.Add($o.ErrRate); $vals.Add($o.Avg); $vals.Add($o.P90); $vals.Add($o.P95); $vals.Add($o.Max)
        if ($D.Has.Threads) { $vals.Add($o.Thr) }
        if ($D.Has.Bytes) { $vals.Add($o.Rx) }
        if ($D.Has.Sent) { $vals.Add($o.Tx) }
        if ($D.Has.Connect) { $vals.Add($o.Con) }
        $rows.Add($vals.ToArray())
    }
    $r = H2 $sh ($tableTop - 1) ('集計表（' + $A.BucketSec + ' 秒ごと）') $last '集計表'
    $tb = Write-Table $sh $tableTop 2 $cols $rows
    # ウィンドウ枠は固定しない: グラフが表の上にあるため、表の見出し行で固定すると固定範囲がグラフ全体になり、
    # スクロールしても下の表だけが動いて、グラフ全体を確認できなくなる（印刷時の見出し行の繰り返しは設定する）
    $sh.PrintRows = '$' + $tb.HeaderRow + ':$' + $tb.HeaderRow
    $fr = $tb.FirstRow
    $lr = $tb.FirstRow + $rows.Count - 1
    # 列の位置
    $ci = @{}
    $c = 2
    foreach ($x in $cols) { $ci[$x.H] = $c; $c++ }
    $catRef = ARef $sh $fr 2 $lr 2
    $catArr = $cats.ToArray()
    $get = { param([string]$key) $list = New-Object System.Collections.Generic.List[object]; foreach ($o in $bl) { $list.Add($o[$key]) }; return , $list.ToArray() }
    # グラフは表より上（シートの見出しの下）にあるため、出力項目一覧ではシートの見出しの下のグラフとして記録する
    Set-Sec $sh $shTitle '推移のグラフ'
    $cA = $ci['スループット(件/秒)']
    Add-Chart $sh 2 $chartTop 9 ($chartTop + 16) @{ Type = 'line'; Title = 'スループット（件/秒）'; CatRef = $catRef; Cats = $catArr; YFmt = '#,##0.0'
        Series = @(@{ Name = 'スループット'; Ref = (ARef $sh $fr $cA $lr $cA); Values = (& $get 'Tps'); Color = $script:CAccent; Width = 22225 }) }
    $cB = $ci['平均(ms)']; $cC = $ci['90%tile(ms)']
    Add-Chart $sh 9 $chartTop 16 ($chartTop + 16) @{ Type = 'line'; Title = '応答時間（ms）'; CatRef = $catRef; Cats = $catArr; YFmt = '#,##0'
        Series = @(@{ Name = '平均'; Ref = (ARef $sh $fr $cB $lr $cB); Values = (& $get 'Avg'); Color = $script:CAccent; Width = 22225 },
            @{ Name = '90%tile'; Ref = (ARef $sh $fr $cC $lr $cC); Values = (& $get 'P90'); Color = '8C8C8C'; Dash = 'dash' }) }
    $cE = $ci['エラー']
    Add-Chart $sh 2 ($chartTop + 17) 9 ($chartTop + 33) @{ Type = 'col'; Title = 'エラー件数'; CatRef = $catRef; Cats = $catArr; YFmt = '#,##0'
        Series = @(@{ Name = 'エラー'; Ref = (ARef $sh $fr $cE $lr $cE); Values = (& $get 'Err'); Color = $script:CWarn }) }
    if ($D.Has.Threads) {
        $cT = $ci['スレッド数']
        Add-Chart $sh 9 ($chartTop + 17) 16 ($chartTop + 33) @{ Type = 'line'; Title = '同時に動いているスレッド数'; CatRef = $catRef; Cats = $catArr; YFmt = '#,##0'
            Series = @(@{ Name = 'スレッド数'; Ref = (ARef $sh $fr $cT $lr $cT); Values = (& $get 'Thr'); Color = '4A5A78'; Width = 22225 }) }
    } elseif ($D.Has.Bytes) {
        $cR = $ci['受信(KB/秒)']
        Add-Chart $sh 9 ($chartTop + 17) 16 ($chartTop + 33) @{ Type = 'line'; Title = '受信量（KB/秒）'; CatRef = $catRef; Cats = $catArr; YFmt = '#,##0.0'
            Series = @(@{ Name = '受信'; Ref = (ARef $sh $fr $cR $lr $cR); Values = (& $get 'Rx'); Color = '4A5A78'; Width = 22225 }) }
    }
    # ---- API 別の平均応答時間の推移（表の右側）
    if ($A.PerLabelSeries -and $A.L -gt 0) {
        $labels = Sort-Labels $A
        $max = [Math]::Min(20, $labels.Count)
        $c0 = $last + 2
        Add-Toc $sh 'API 別の平均応答時間の推移'
        SetM $sh ($tableTop - 1) $c0 ($tableTop - 1) ($c0 + $max) ('API 別の平均応答時間（ms）') 'h3'
        Set-Sec $sh 'API 別の平均応答時間（ms）'
        SetC $sh $tableTop $c0 '時刻' 'th'
        Add-Item $sh '列' '時刻' '' $tableTop $c0
        SetW $sh $c0 9.5
        for ($k = 0; $k -lt $max; $k++) { SetC $sh $tableTop ($c0 + 1 + $k) $labels[$k].Label 'th'; SetW $sh ($c0 + 1 + $k) 12; Add-Item $sh '列' 'API ごとの列' ([string]$labels[$k].Label) $tableTop ($c0 + 1 + $k) }
        $rr = $fr
        $i = 0
        foreach ($o in $bl) {
            $z = ''
            if (($i % 2) -eq 1) { $z = '.z' }
            SetC $sh $rr $c0 $cats[$i] ('td.c' + $z)
            for ($k = 0; $k -lt $max; $k++) { SetC $sh $rr ($c0 + 1 + $k) $o.LabelAvg[$labels[$k].Ix] ('td.d1' + $z) }
            $rr++
            $i++
        }
        if ($labels.Count -gt $max) { SetM $sh ($lr + 1) $c0 ($lr + 1) ($c0 + $max) ('※ API が多いため先頭の ' + $max + ' 件だけを表示しています。') 'note' }
    }
}

# ============================================================================= レポート: 周期・スパイク分析
# 遅延の主な内訳の表示名（Get-SpikeAnalysis の Cause）
function Get-SpikeCauseName($SP) {
    switch ($SP.Cause) {
        'connect' { return '接続の確立（Connect）' }
        'wait' { if ($SP.HasConnect) { return 'サーバの処理待ち（最初の 1 バイトまで）' } else { return '応答が届き始めるまでの時間（接続を含む）' } }
        'recv' { return '応答の受信' }
    }
    return ''
}
# スパイクの周期の表示（周期が無い場合は ''）
function Get-SpikePeriodText($SP) {
    if ($null -eq $SP.Period) { return '' }
    return ('約 ' + (N1 $SP.Period) + ' 秒')
}
# 秒（0～59）→「17 秒」のような 2 桁の表示
function Sec2([int]$s) { return $s.ToString('00', $script:Inv) }
# スパイクの周期が httpclient4.time_to_live に近いか（JMeter の再接続の間隔: time_to_live ～ time_to_live + 送信の間隔）
function Test-SpikeNearTtl($SP) {
    if ($null -eq $SP.Period -or $SP.Ttl -le 0) { return $false }
    $p = $SP.Period * 1000.0
    return ($p -ge $SP.Ttl * 0.95 -and $p -le $SP.Ttl * 1.25 + 5000)
}
# 周期・スパイク分析の「判定のまとめ」（項目名・値・警告色にするか）と「所見」（文）を作る
function Get-SpikeSummary($Rep) {
    $A = $Rep.A; $D = $Rep.D; $SP = $A.Spike
    $kv = New-Object System.Collections.Generic.List[object]
    $notes = New-Object System.Collections.Generic.List[string]
    $nEv = $SP.Events.Count
    $slow = [long]$SP.SlowTotal
    # ---- 遅延サンプルの基準・件数
    if ($SP.Fixed) {
        $kv.Add(@('遅延サンプルの基準', ('応答時間が ' + (N0 $SP.SlowMs) + ' ms 以上（-SlowThreshold で指定）'), $false))
        $defShort = '応答時間が ' + (N0 $SP.SlowMs) + ' ms 以上のリクエスト'
    } else {
        $kv.Add(@('遅延サンプルの基準', 'API ごとに、応答時間が中央値の 2 倍以上 かつ 中央値 + 200 ms 以上（各 API の基準は「API 別の遅延サンプル」の表。-SlowThreshold で ms を指定可）', $false))
        $defShort = 'API ごとに中央値の 2 倍以上かつ中央値 + 200 ms 以上のリクエスト'
    }
    $sv = (N0 $slow) + ' 件（全体の ' + (Pc $SP.SlowRatio) + '）'
    if ($slow -gt 0) { $sv += '・平均 ' + (Ms $SP.SlowAvg) }
    $kv.Add(@('遅延サンプル', $sv, $false))
    $notes.Add('遅延サンプル（' + $defShort + '）は ' + (N0 $slow) + ' 件（全体の ' + (Pc $SP.SlowRatio) + '）でした。')
    # ---- スパイク・周期・時刻
    if ($nEv -eq 0) {
        $kv.Add(@('スパイク', 'なし（遅延サンプルが 1 秒間に集中した時間はありません）', $false))
        if ($slow -gt 0) { $notes.Add('スパイク（遅延サンプルが 1 秒間に集中した時間）はありませんでした。遅延サンプルは時間的に分散しており、一定の間隔で全体が遅くなる現象は見られません。') }
        else { $notes.Add('遅延サンプルが無いため、スパイクはありません。') }
    } else {
        $kv.Add(@('スパイク', ((N0 $nEv) + ' 回（合計 ' + (N0 $SP.SpikeSeconds) + ' 秒。遅延サンプルの ' + (Pc $SP.SpikeShare 1) + ' がスパイク中。スパイク中の遅延サンプルの平均 ' + (Ms $SP.SpikeSlowAvg) + '・最大 ' + (Ms $SP.SpikeMax) + '）'), ($nEv -ge 3)))
        $t0 = 'スパイクを ' + (N0 $nEv) + ' 回検出しました（合計 ' + (N0 $SP.SpikeSeconds) + ' 秒・遅延サンプルの ' + (Pc $SP.SpikeShare 1) + ' がスパイク中。スパイク中の遅延サンプルの平均 ' + (Ms $SP.SpikeSlowAvg) + '・最大 ' + (Ms $SP.SpikeMax) + '）。'
        if ($null -ne $SP.Period) { $t0 += 'スパイクの間隔は' + (Get-SpikePeriodText $SP) + 'の周期です（間隔 ' + (N0 ($nEv - 1)) + ' 回のうち ' + (N0 $SP.PeriodMatched) + ' 回が周期の 1～4 倍に一致）。' }
        elseif ($nEv -ge 4) { $t0 += 'スパイクの間隔に明確な周期はありません（間隔の中央値 ' + (N1 $SP.IntervalMedian) + ' 秒）。' }
        elseif ($nEv -eq 3) { $t0 += 'スパイクが 4 回未満のため周期は判断しません（間隔の中央値 ' + (N1 $SP.IntervalMedian) + ' 秒）。' }
        if ($nEv -ge 3 -and $SP.PhaseShare -ge 0.6) {
            $t0 += 'スパイクは毎分 ' + (Sec2 $SP.PhaseSec) + ' 秒前後に起きており（' + (N0 $nEv) + ' 回中 ' + (N0 $SP.PhaseCount) + ' 回）、時刻に同期した定期処理の可能性があります。同じ時刻（毎分 ' + (Sec2 $SP.PhaseSec) + ' 秒前後）に動くサーバ側の処理と突き合わせてください。'
        }
        $notes.Add($t0)
    }
    if ($nEv -lt 4) {
        $pMsg = '－（スパイクが 4 回未満のため判断しません'
        if ($nEv -eq 3 -and $null -ne $SP.IntervalMedian) { $pMsg += '。間隔の中央値 ' + (N1 $SP.IntervalMedian) + ' 秒' }
        $kv.Add(@('スパイクの周期', ($pMsg + '）'), $false))
    } elseif ($null -ne $SP.Period) {
        $kv.Add(@('スパイクの周期', ((Get-SpikePeriodText $SP) + '（間隔 ' + (N0 ($nEv - 1)) + ' 回のうち ' + (N0 $SP.PeriodMatched) + ' 回が周期の 1～4 倍に一致。間隔の中央値 ' + (N1 $SP.IntervalMedian) + ' 秒）'), $true))
    } else {
        $pv = '明確な周期はありません（間隔の中央値 ' + (N1 $SP.IntervalMedian) + ' 秒'
        if ($null -ne $SP.PeriodShare) { $pv += '。最も当てはまる周期でも間隔の ' + (Pc $SP.PeriodShare 0) + ' の一致' }
        $kv.Add(@('スパイクの周期', ($pv + '）'), $false))
    }
    if ($nEv -lt 3) {
        $kv.Add(@('スパイクの時刻（毎分の何秒目か）', '－（スパイクが 3 回未満のため判断しません）', $false))
    } else {
        if ($SP.PhaseShare -ge 0.6) { $kv.Add(@('スパイクの時刻（毎分の何秒目か）', ('毎分 ' + (Sec2 $SP.PhaseSec) + ' 秒前後（±1 秒）に集中（' + (N0 $nEv) + ' 回中 ' + (N0 $SP.PhaseCount) + ' 回）'), $true)) }
        else { $kv.Add(@('スパイクの時刻（毎分の何秒目か）', ('特定の秒には集中していません（最も多い ' + (Sec2 $SP.PhaseSec) + ' 秒前後でも ' + (N0 $nEv) + ' 回中 ' + (N0 $SP.PhaseCount) + ' 回）'), $false)) }
    }
    # ---- 遅延の内訳（遅延サンプルと、同じ API の通常のリクエストの平均の差）
    if ($null -eq $SP.Inc) {
        $kv.Add(@('遅延の主な内訳（増分）', '－（遅延サンプル、または通常のリクエストがありません）', $false))
    } elseif (-not $SP.HasLatency) {
        $kv.Add(@('遅延の主な内訳（増分）', ('JTL に Latency 列が無いため、内訳は分かりません（遅延と通常の平均の差 ' + (Ms $SP.Inc) + '）'), $false))
        $notes.Add('JTL に Latency 列が無いため、遅延の内訳（接続・処理待ち・受信）は分かりません（遅延サンプルは同じ API の通常のリクエストより平均 ' + (Ms $SP.Inc) + ' 長い）。')
    } else {
        $inc = [double]$SP.Inc
        # 内訳の表示: ±0.05 ms 未満は 0（丸めの誤差で -0.0 と表示しない）。主な内訳の割合は、正の増分の合計に対する割合
        $msC = { param($v) $dv = [double]$v; if ([Math]::Abs($dv) -lt 0.05) { $dv = 0.0 }; return (Ms $dv) }
        $cPos = 0.0
        if ($SP.HasConnect) { $cPos = [Math]::Max(0.0, [double]$SP.IncCn) }
        $wPos = [Math]::Max(0.0, [double]$SP.IncWait); $rPos = [Math]::Max(0.0, [double]$SP.IncRecv)
        $tot = $cPos + $wPos + $rPos
        $dom = $(switch ($SP.Cause) { 'connect' { $cPos } 'wait' { $wPos } 'recv' { $rPos } default { 0.0 } })
        $parts = ''
        if ($SP.HasConnect) { $parts = '接続 ' + (& $msC $SP.IncCn) + ' ＋ ' }
        $parts += '処理待ち ' + (& $msC $SP.IncWait) + ' ＋ 受信 ' + (& $msC $SP.IncRecv)
        $kvv = Get-SpikeCauseName $SP
        if ($tot -gt 0) { $kvv += '（増分の ' + (Pc ($dom / $tot) 0) + '。遅延と通常の平均の差 ' + (Ms $inc) + ' = ' + $parts + '）' } else { $kvv += '（遅延と通常の平均の差 ' + (Ms $inc) + ' = ' + $parts + '）' }
        $kv.Add(@('遅延の主な内訳（増分）', $kvv, $false))
        $t1 = '遅延サンプルの応答時間は、同じ API の通常のリクエストより平均 ' + (Ms $inc) + ' 長く、その内訳は '
        if ($SP.HasConnect) { $t1 += '接続 ' + (& $msC $SP.IncCn) + '・' }
        $t1 += '処理待ち ' + (& $msC $SP.IncWait) + '・受信 ' + (& $msC $SP.IncRecv) + ' です。'
        switch ($SP.Cause) {
            'wait' {
                if ($SP.HasConnect) { $t1 += '接続後、応答が届き始めるまでの時間が最も延びています。サーバや DB の処理時間と通信経路の遅延を確認してください。' }
                else { $t1 += '接続を含め、応答が届き始めるまでの時間が最も延びています。' }
            }
            'connect' { $t1 += '接続の確立（Connect）にかかる時間が最も延びています。名前解決や TCP・TLS の接続処理を確認してください。' }
            'recv' { $t1 += '最初の 1 バイトを受け取った後の受信時間が最も延びています。応答サイズ、回線帯域、サーバ側での送信の中断を確認してください。' }
        }
        if (-not $SP.HasConnect) { $t1 += 'Connect 列がないため、接続時間とサーバの処理待ち時間は区別できません。' }
        $notes.Add($t1)
    }
    # ---- 新規接続・再接続の間隔（JMeter の httpclient4.time_to_live）
    $ttlText = $(if ($SP.Ttl -gt 0) { 'httpclient4.time_to_live = ' + (N0 $SP.Ttl) + ' ms（' + $SP.TtlSrc + '）' } else { 'httpclient4.time_to_live = 0（無期限）' })
    if (-not $SP.HasConnect) {
        $kv.Add(@('新規接続と遅延', 'JTL に Connect 列が無いため、分かりません', $false))
    } elseif ($slow -eq 0) {
        $kv.Add(@('新規接続と遅延', ('－（遅延サンプルがありません。全体の新規接続の割合 ' + (Pc $SP.NewAll 1) + '）'), $false))
    } else {
        $nv = '遅延サンプルの ' + (Pc $SP.NewSlow 1) + ' が新規接続（全体では ' + (Pc $SP.NewAll 1) + '）'
        if ($SP.ConnSlow) { $nv += '。新規接続のリクエストが遅延しやすい状態です' } else { $nv += '。新規接続と遅延の関係はありません' }
        $kv.Add(@('新規接続と遅延', $nv, [bool]$SP.ConnSlow))
    }
    if (-not $SP.HasTh) {
        $kv.Add(@('スレッドごとの再接続の間隔', 'JTL にスレッド名の列が無いため、分かりません', $false))
    } elseif ($SP.IvNew.N -eq 0) {
        $kv.Add(@('スレッドごとの再接続の間隔', ('再接続はありません（新規接続はスレッドごとに 1 回以下）／ ' + $ttlText), $false))
    } else {
        $rv = '中央値 ' + (N1 ($SP.IvNew.P50 / 1000.0)) + ' 秒（10%: ' + (N1 ($SP.IvNew.P10 / 1000.0)) + ' 秒・90%: ' + (N1 ($SP.IvNew.P90 / 1000.0)) + ' 秒。' + (N0 $SP.IvNew.N) + ' 回）／ ' + $ttlText
        if ($SP.Ttl -gt 0) { if ($SP.TtlMatch) { $rv += ' と一致' } else { $rv += ' とは一致しません' } }
        $kv.Add(@('スレッドごとの再接続の間隔', $rv, $false))
    }
    if ($SP.HasConnect -and $slow -gt 0) {
        $t2 = '遅延サンプルのうち新規接続（Connect > 0）は ' + (Pc $SP.NewSlow 1) + '（全体では ' + (Pc $SP.NewAll 1) + '）'
        if ($SP.ConnSlow) { $t2 += 'で、新規接続のリクエストが遅延しやすい状態です。' } else { $t2 += 'で、新規接続と遅延に関係はありません。' }
        if ($SP.HasTh -and $SP.IvNew.N -ge 10 -and $SP.Ttl -gt 0) {
            $t2 += 'スレッドごとの再接続の間隔は中央値 ' + (N1 ($SP.IvNew.P50 / 1000.0)) + ' 秒で、httpclient4.time_to_live（' + (N0 $SP.Ttl) + ' ms）'
            if ($SP.TtlMatch) { $t2 += 'による接続の作り直しと一致します。' } else { $t2 += 'とは一致しません。' }
            if ($SP.ConnSlow -and $SP.TtlMatch) {
                $t2 += 'time_to_live による定期的な再接続（スレッドごとに約 ' + (N0 ($SP.Ttl / 1000.0)) + ' 秒ごと）の接続の確立が遅いことが、遅延の原因の可能性があります。-Jhttpclient4.time_to_live で値を変えて、遅延の間隔が変わるかを確認してください。'
            } elseif (-not $SP.ConnSlow -and (Test-SpikeNearTtl $SP)) {
                $t2 += 'スパイクの周期（' + (Get-SpikePeriodText $SP) + '）は time_to_live に近いですが、遅延サンプルは新規接続に偏っていないため、JMeter の再接続はスパイクの原因ではありません（再接続の時刻はスレッドごとに異なり、スパイク中の遅延は接続の確立ではなく処理待ちなどで起きています）。'
            }
        }
        $notes.Add($t2)
    }
    # ---- JMeter（負荷をかける側）の一時停止の兆候（リクエストの開始の空白）
    if ($nEv -eq 0) {
        $kv.Add(@('JMeter 側の一時停止の兆候', '－（スパイクが無いため判断しません）', $false))
    } elseif ($null -ne $SP.Util -and $SP.Util -gt 0.5) {
        $kv.Add(@('JMeter 側の一時停止の兆候', ('判断できません（スレッドの使用率 ' + (Pc $SP.Util 0) + '。多くのスレッドが応答を待っているため、開始の空白はサーバの遅延でも起きます）'), $false))
        $notes.Add('スレッドの多くが応答を待っているため（スレッドの使用率 ' + (Pc $SP.Util 0) + '）、リクエストの開始の空白からは JMeter 側の一時停止を判断できません。')
    } elseif ($SP.StallSuspect) {
        $kv.Add(@('JMeter 側の一時停止の兆候', ('あり（スパイク ' + (N0 $nEv) + ' 回中 ' + (N0 $SP.StallEvents) + ' 回でリクエストの開始が止まっています。開始の最大の空白: スパイク中の中央値 ' + (N0 $SP.GapSpike) + ' ms・通常 ' + (N0 $SP.GapBase) + ' ms）'), $true))
        $notes.Add('スパイク ' + (N0 $nEv) + ' 回中 ' + (N0 $SP.StallEvents) + ' 回で、リクエストの開始が止まっています（開始の最大の空白: スパイク中の中央値 ' + (N0 $SP.GapSpike) + ' ms・通常の 1 秒間 ' + (N0 $SP.GapBase) + ' ms）。JMeter（負荷をかける側）の一時停止（GC の停止・CPU 不足・仮想マシンの一時停止）の可能性があります。JMeter の GC ログ（環境変数 JVM_ARGS に -Xlog:gc*:file=gc.log:time,uptime を指定）と、負荷をかけるマシンの CPU を確認してください。')
    } else {
        $gv = 'なし（開始の最大の空白: スパイク中の中央値 ' + (N0 $SP.GapSpike) + ' ms・通常 ' + (N0 $SP.GapBase) + ' ms'
        if ($SP.StallEvents -gt 0) { $gv += '。開始が止まったスパイク ' + (N0 $SP.StallEvents) + ' 回' }
        $kv.Add(@('JMeter 側の一時停止の兆候', ($gv + '）'), $false))
        $notes.Add('スパイク中もリクエストの開始は止まっておらず（開始の最大の空白: スパイク中の中央値 ' + (N0 $SP.GapSpike) + ' ms・通常の 1 秒間 ' + (N0 $SP.GapBase) + ' ms）、JMeter（負荷をかける側）の GC などによる一時停止の兆候はありません。')
    }
    # ---- スパイクで遅延した集計グループ・API
    if ($nEv -gt 0) {
        if ($SP.Groups.Count -ge 2) {
            $part = @($SP.Groups | Where-Object { $_.Part -eq $true } | ForEach-Object { $_.Name })
            $non = @($SP.Groups | Where-Object { $_.Part -eq $false } | ForEach-Object { $_.Name })
            # 判定していないグループ（スパイク中の件数が 5 件未満。表の「スパイクでの遅延」が －）。「すべてのグループで同時」とは、
            # 集計したすべてのグループを判定できた場合だけ書く（判定していないグループを、遅延した側にも遅延しなかった側にも数えない）
            $und = @($SP.Groups | Where-Object { $null -eq $_.Part })
            $undTxt = ''
            if ($und.Count -gt 0) {
                $undTxt = '集計グループ ' + ((@($und | ForEach-Object { $_.Name + '（スパイク中 ' + (N0 $_.SpN) + ' 件）' })) -join '・') + 'は、スパイク中の件数が少ない（5 件未満）ため、スパイクで遅延したかを判定していません。'
            }
            if ($part.Count -gt 0 -and $non.Count -gt 0) {
                $notes.Add('スパイクは集計グループ ' + ($part -join '・') + ' の API で起きており、' + ($non -join '・') + ' の API では起きていません。JMeter や共通の経路（ネットワークなど）の問題であれば、すべてのグループが同時に遅くなるため、' + ($part -join '・') + ' 側（接続先のサーバ・DB など）の処理が原因の可能性が高いです。' + $undTxt)
            } elseif ($part.Count -gt 0 -and $und.Count -eq 0) {
                $notes.Add('スパイクは、すべての集計グループ（' + ($part -join '・') + '）の API で同時に起きています。JMeter（負荷をかける側）・ネットワーク・共通の基盤（ロードバランサ・認証・共通の DB など）を確認してください。')
            } elseif ($part.Count -gt 0) {
                $notes.Add('スパイクは集計グループ ' + ($part -join '・') + ' の API で起きています。' + $undTxt + 'そのため、すべてのグループで同時に起きたか（JMeter・ネットワーク・共通の基盤の問題か）は、この結果からは判断できません。')
            }
        } else {
            $partL = @($SP.Labels | Where-Object { $_.Part -eq $true })
            $nonL = @($SP.Labels | Where-Object { $_.Part -eq $false })
            if ($partL.Count -gt 0) {
                $t3 = 'スパイクで遅延した API: ' + ((@($partL | Select-Object -First 5 | ForEach-Object { $D.Labels[$_.Ix] + '（スパイク中の遅延の割合 ' + (Pc $_.SpRate 0) + '）' })) -join '、')
                if ($partL.Count -gt 5) { $t3 += ' ほか ' + ($partL.Count - 5) + ' API' }
                $t3 += '。'
                if ($nonL.Count -gt 0) {
                    $t3 += 'スパイク中も遅延していない API: ' + ((@($nonL | Select-Object -First 5 | ForEach-Object { $D.Labels[$_.Ix] })) -join '、')
                    if ($nonL.Count -gt 5) { $t3 += ' ほか ' + ($nonL.Count - 5) + ' API' }
                    $t3 += '（遅延した API に共通の接続先・処理を確認してください）。'
                }
                $notes.Add($t3)
            }
        }
    }
    # ---- 集計の粒度による見え方（summariser・HTML レポート・1 分ごとの監視）
    if ($nEv -ge 3) {
        $t4 = ''
        if ($null -ne $SP.SummSlotShare -and $SP.SummSlotShare -ge 0.8) {
            $a0 = $SP.SummSlot * $SP.SummInt
            $t4 += 'summariser（' + $SP.SummInt + ' 秒ごと・時刻の区切りに合わせて出力）の行では、スパイクを含む毎分 ' + (Sec2 $a0) + '～' + (Sec2 ($a0 + $SP.SummInt)) + ' 秒の行だけ最大(ms)・平均(ms) が大きくなり、一定の間隔で悪化して見えます。summariser は集計して表示するだけで、遅延の原因ではありません。'
        }
        $t4 += 'JMeter の HTML レポートの時系列グラフ（jmeter.reportgenerator.overall_granularity = ' + (N0 $SP.Gran) + ' ms・' + $SP.GranSrc + '）や監視の 1 分ごとの集計では、短いスパイクは各区間の平均に均されて見えにくくなります（このシートは 1 秒単位で集計しています）。'
        $notes.Add($t4)
    }
    return @{ Kv = $kv; Notes = $notes }
}
# 「周期・スパイク分析」シート（遅延サンプルの集中（スパイク）・周期・時刻・原因の手掛かり）を作る
function Build-SpikeSheet($book, $Rep) {
    $sh = New-Sheet $book '周期・スパイク分析'
    $A = $Rep.A; $D = $Rep.D; $SP = $A.Spike
    $last = 18
    $desc = '応答時間の遅いリクエスト（遅延サンプル）が短い時間に集中する「スパイク」を 1 秒単位で検出し、その周期（間隔・毎分の何秒目か）と、遅延の内訳（接続・処理待ち・受信）・新規接続との関係・JMeter（負荷をかける側）の一時停止の兆候から、原因を切り分ける手掛かりを示します。'
    if (-not $A.Empty) { $desc += '時系列シート（' + $A.BucketSec + ' 秒ごと）・JMeter の HTML レポート・監視の 1 分ごとの集計では平均に埋もれる、短い遅延の繰り返しを確認できます。' }
    $r = Sheet-Header $sh '周期・スパイク分析（1 秒単位の遅延の集中・周期・原因の切り分け）' $Rep.TitleLine $desc $last
    SetWs $sh 2 @(10, 26, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 9.5, 10, 30)
    if ($A.Empty) { [void](Note $sh $r 'データがありません。' $last); Add-Toc $sh 'リクエストの記録が無いため、データはありません'; return }
    if (-not $SP -or -not $SP.Available) {
        $why = '1 秒単位の分析は行っていません。'
        if ($SP -and $SP.Reason) { $why = $SP.Reason + '。' }
        [void](Note $sh $r $why $last)
        Add-Toc $sh '1 秒単位の分析なし（期間が 7 日を超えるため）'
        return
    }
    $SUM = Get-SpikeSummary $Rep
    $nEv = $SP.Events.Count
    $lat = [bool]$D.Has.Latency; $con = [bool]$D.Has.Connect
    $isMulti = ((FromEpoch $A.Total.First).Date -ne (FromEpoch $A.MaxStart).Date)
    # ---- 判定のまとめ
    $r = H2 $sh $r '判定のまとめ' $last
    Add-Toc $sh '判定のまとめ（遅延サンプル・スパイク・周期・時刻・遅延の内訳・新規接続・JMeter 側の一時停止の兆候）と所見'
    foreach ($kv in $SUM.Kv) {
        $vst = 'kvv'
        if ($kv[2]) { $vst = 'kvv.w' }
        KV $sh $r 2 5 6 $last $kv[0] $kv[1] $vst
        $r++
    }
    $r++
    # ---- 所見
    $r = H2 $sh $r '所見（この結果から読み取れること）' $last
    Add-Item $sh '文章' '所見（番号付きの文）' '' $r 2
    $k = 1
    foreach ($t0 in $SUM.Notes) { SetM $sh $r 2 $r $last ([string]$k + '. ' + $t0) 'n.wrap.top'; $r++; $k++ }
    $r++
    # ---- API 別
    $r = H2 $sh $r 'API 別の遅延サンプル（遅延と通常の平均の差の内訳・新規接続・スパイク中とスパイク外の遅延の割合）' $last 'API 別の遅延サンプル'
    Add-Toc $sh 'API 別の遅延サンプル（基準・件数・遅延と通常の差の内訳・新規接続・スパイク中の割合）'
    $byIx = @{}
    foreach ($row in $SP.Labels) { $byIx[[int]$row.Ix] = $row }
    $rows = New-Object System.Collections.Generic.List[object]
    $no = 1
    foreach ($s in (Sort-Labels $A)) {
        if (-not $byIx.ContainsKey([int]$s.Ix)) { continue }
        $row = $byIx[[int]$s.Ix]
        $rate = $row.SlowRate
        if ($row.Slow -gt 0 -and $row.SlowRate -ge 0.01) { $rate = Cv $row.SlowRate 'w' }
        $spr = $row.SpRate
        if ($row.Part -eq $true) { $spr = Cv $row.SpRate 'wb' }
        $thrV = $null
        if ($row.Thr -ne [long]::MaxValue) { $thrV = $row.Thr }
        $incCn = '-'; $incW = '-'; $incR = '-'; $newS = '-'; $newA = '-'
        if ($con) { $incCn = $row.IncCn; $newS = $row.NewSlow; $newA = $row.NewAll }
        if ($lat) { $incW = $row.IncWait; $incR = $row.IncRecv }
        $rows.Add(@($no, $s.Label, $row.N, $thrV, $row.Slow, $rate, $spr, $row.OutRate, $row.SlowAvg, $row.NormAvg, $row.Inc, $incCn, $incW, $incR, $newS, $newA))
        $no++
    }
    $tb = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col 'API（ラベル）' '' '' 1 $true), (Col '件数' 'int'), (Col '遅延の基準(ms)' 'int'), (Col '遅延件数' 'int'), (Col '遅延の割合' 'pct'),
        (Col 'スパイク中の遅延の割合' 'pct' '' 1 $true), (Col 'スパイク外の遅延の割合' 'pct' '' 1 $true), (Col '遅延の平均(ms)' 'd1'), (Col '通常の平均(ms)' 'd1'), (Col '増分(ms)' 'd1'),
        (Col '増分のうち接続(ms)' 'd1' '' 1 $true), (Col '増分のうち処理待ち(ms)' 'd1' '' 1 $true), (Col '増分のうち受信(ms)' 'd1' '' 1 $true), (Col '新規接続の割合（遅延）' 'pct1' '' 1 $true),
        (Col '新規接続の割合（全体）' 'pct1' '' 1 $true)) $rows
    $r = $tb.NextRow
    $nt = '増分 = 遅延サンプルの平均 − 同じ API の通常（遅延サンプル以外）のリクエストの平均。接続 = Connect、処理待ち = Latency − Connect（送信してから最初の 1 バイトまで）、受信 = 応答時間 − Latency の増分です。スパイク中の遅延の割合が 10% 以上でスパイク外の 3 倍以上の API（太字の警告色）は、スパイクで遅延した API です。'
    if (-not $A.Sec.SecLab) { $nt += 'API と秒の組み合わせが多いため、スパイク中・スパイク外の割合は省略しています。' }
    $r = Note $sh ($r - 1) $nt $last
    $r++
    # ---- 集計グループ別（perf 構成で 2 つ以上ある場合）
    if ($SP.Groups.Count -ge 2) {
        $r = H2 $sh $r '集計グループ別の遅延（スパイク中とスパイク外）' $last
        Add-Toc $sh '集計グループ別の遅延（スパイク中とスパイク外）'
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($g in $SP.Groups) {
            $pt = '－（件数不足）'
            if ($g.Part -eq $true) { $pt = Cv 'あり' 'wb' } elseif ($g.Part -eq $false) { $pt = 'なし' }
            $rows.Add(@($g.Name, $g.Labels.Count, $g.N, $g.Slow, $g.SpN, $g.SpRate, $g.OutRate, $pt, ($g.Labels -join '、')))
        }
        $tb = Write-Table $sh $r 2 @((Col 'グループ' '' 'c'), (Col 'API の数' 'int'), (Col '件数' 'int'), (Col '遅延件数' 'int'), (Col 'スパイク中の件数' 'int' '' 1 $true), (Col 'スパイク中の遅延の割合' 'pct' '' 1 $true),
            (Col 'スパイク外の遅延の割合' 'pct' '' 1 $true), (Col 'スパイクでの遅延' '' 'c' 1 $true), (Col 'API（ラベル）' '' '' 9 $true)) $rows
        $r = $tb.NextRow
    }
    # ---- スパイクの一覧
    if ($nEv -gt 0) {
        $maxEv = 200
        $ttl = 'すべて'
        if ($nEv -gt $maxEv) { $ttl = '先頭の ' + $maxEv + ' 回' }
        $r = H2 $sh $r ('スパイクの一覧（発生順。' + $ttl + '）') $last 'スパイクの一覧'
        Add-Toc $sh 'スパイクの一覧（時刻・間隔・遅延・開始の空白・主な API）'
        $hasPh = [bool]($Rep.IsPerf -and $Rep.Windows -and $Rep.Windows.Count -gt 0)
        $rows = New-Object System.Collections.Generic.List[object]
        $no = 1
        foreach ($ev in $SP.Events) {
            if ($no -gt $maxEv) { break }
            $vals = New-Object System.Collections.Generic.List[object]
            $vals.Add($no); $vals.Add((FromEpoch $ev.PeakMs)); $vals.Add($ev.Dur); $vals.Add($ev.Gap); $vals.Add($ev.Som)
            if ($hasPh) {
                $ph = ''
                foreach ($w in $Rep.Windows) { if ($null -ne $w.StartMs -and $null -ne $w.EndMs -and $ev.PeakMs -ge $w.StartMs -and $ev.PeakMs -lt $w.EndMs) { $ph = 'S' + $w.Stage + ' ' + $w.Phase } }
                $vals.Add($ph)
            }
            $rt = $null
            if ($ev.N -gt 0) { $rt = $ev.Slow / [double]$ev.N }
            $vals.Add($ev.N); $vals.Add($ev.Slow); $vals.Add($rt); $vals.Add($ev.SlowAvg); $vals.Add($ev.Max)
            if ($con) { $vals.Add($ev.SlowCn) } else { $vals.Add('-') }
            if ($lat) { $vals.Add($ev.SlowWait) } else { $vals.Add('-') }
            if ($con) { $vals.Add($ev.NewShare) } else { $vals.Add('-') }
            $vals.Add($ev.StartGap)
            if ($ev.Stall) { $vals.Add((Cv '●' 'wb')) } else { $vals.Add('') }
            $tops = @($ev.Top | ForEach-Object { $D.Labels[$_[0]] + '（' + (N0 $_[1]) + '）' })
            $tx = $tops -join '、'
            if ($ev.NLab -gt $tops.Count) { $tx += ' ほか ' + ($ev.NLab - $tops.Count) + ' API' }
            $vals.Add($tx)
            $rows.Add($vals.ToArray())
            $no++
        }
        $cols = New-Object System.Collections.Generic.List[object]
        foreach ($x in @((Col 'No' 'int' 'c'), (Col '発生時刻' 'dt' 'c'), (Col '継続(秒)' 'int'), (Col '前回からの間隔(秒)' 'int' '' 1 $true), (Col '毎分の秒' 'int' 'c'))) { $cols.Add($x) }
        if ($hasPh) { $cols.Add((Col '区間' '' 'c')) }
        foreach ($x in @((Col '件数' 'int'), (Col '遅延件数' 'int'), (Col '遅延の割合' 'pct'), (Col '遅延の平均(ms)' 'd1'), (Col '最大(ms)' 'int'), (Col '平均Connect(ms)' 'd1' '' 1 $true),
                (Col '平均処理待ち(ms)' 'd1' '' 1 $true), (Col '新規接続の割合' 'pct1' '' 1 $true), (Col '開始の最大の空白(ms)' 'int' '' 1 $true), (Col '開始の停止' '' 'c'))) { $cols.Add($x) }
        $span = 1
        if (-not $hasPh) { $span = 2 }
        $cols.Add((Col '主な API（遅延件数）' '' '' $span $true))
        $tb = Write-Table $sh $r 2 $cols $rows
        $r = $tb.NextRow
        $r = Note $sh ($r - 1) ('発生時刻 = スパイクの山（遅延サンプルが最も多い 1 秒）の開始の時刻。件数・遅延件数・遅延の割合 = スパイクの最初～最後の秒に開始したリクエスト。遅延の平均・平均Connect・平均処理待ち・新規接続の割合 = そのうちの遅延サンプル。開始の最大の空白 = スパイクの 1 秒前～1 秒後に、連続して開始した 2 つのリクエストの間隔の最大（送信元ごと）。開始の停止 ● = 開始の最大の空白が 300 ms 以上かつ通常の秒の 4 倍以上（JMeter 側の一時停止の兆候）。') $last
        $r++
    }
    # ---- 毎分の何秒目か
    $r = H2 $sh $r '毎分の何秒目か（時刻の秒ごとの遅延の割合・スパイクの山の数）' $last '毎分の何秒目か'
    Add-Toc $sh '毎分の何秒目か（時刻の秒ごとの遅延の割合のグラフ・スパイクの山の数）'
    $r = Note $sh $r '試験全体を、時刻の秒（毎分 0～59 秒）ごとにまとめた件数・遅延件数です。特定の秒だけ遅延の割合が高い場合は、時刻に同期した定期処理（監視の収集・バッチ・DB のイベント・cron など）や、一定の間隔で動く処理（GC・接続プールの検査など）が疑われます。' $last
    $chartTop = $r
    $r = $chartTop + 17
    $rows = New-Object System.Collections.Generic.List[object]
    $cats = New-Object System.Collections.Generic.List[string]
    $vr = New-Object System.Collections.Generic.List[object]
    for ($q = 0; $q -lt 60; $q++) {
        $nq = [long]$SP.SomN[$q]; $sq0 = [long]$SP.SomSlow[$q]
        $rq = $null
        if ($nq -gt 0) { $rq = $sq0 / [double]$nq }
        $ev0 = [int]$SP.SomEv[$q]
        $evV = $ev0
        if ($ev0 -gt 0 -and $nEv -ge 3 -and ([long]$ev0 * 10L) -ge ([long]$nEv * 3L)) { $evV = Cv $ev0 'wb' }
        $nm = (Sec2 $q) + ' 秒'
        $cats.Add($nm); $vr.Add($rq)
        $rows.Add(@($nm, $nq, $sq0, $rq, $evV))
    }
    $tb = Write-Table $sh $r 2 @((Col '秒（毎分）' '' 'c'), (Col '件数' 'int'), (Col '遅延件数' 'int'), (Col '遅延の割合' 'pct'), (Col 'スパイクの山' 'int')) $rows
    Add-Chart $sh 2 $chartTop 12 ($chartTop + 16) @{ Type = 'col'; Title = '時刻の秒ごとの遅延の割合'; CatRef = (ARef $sh $tb.FirstRow 2 $tb.LastRow 2); Cats = $cats.ToArray(); YFmt = '0%'
        Series = @(@{ Name = '遅延の割合'; Ref = (ARef $sh $tb.FirstRow 5 $tb.LastRow 5); Values = $vr.ToArray(); Color = $script:CWarn }) }
    $r = $tb.NextRow
    # ---- スパイクの間隔
    if ($SP.IntervalTop.Count -gt 0) {
        $r = H2 $sh $r 'スパイクの間隔（スパイクの山の間隔。回数の多い順に 10 種類）' $last 'スパイクの間隔'
        Add-Toc $sh 'スパイクの間隔（回数の多い順）'
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($it in $SP.IntervalTop) { $rows.Add(@($it[0], $it[1], $it[2])) }
        $tb = Write-Table $sh $r 2 @((Col '間隔(秒)' 'int' 'c'), (Col '回数' 'int'), (Col '割合' 'pct')) $rows
        $r = $tb.NextRow
    }
    # ---- スレッドごとの再接続・遅延の間隔（JMeter の httpclient4.time_to_live との比較）
    $r = H2 $sh $r 'スレッドごとの再接続・遅延の間隔（JMeter の接続の作り直し）' $last 'スレッドごとの再接続・遅延の間隔'
    Add-Toc $sh 'スレッドごとの再接続・遅延の間隔（httpclient4.time_to_live との比較）'
    if (-not $SP.HasTh) {
        $r = Note $sh $r 'JTL にスレッド名（threadName）の列が無いため、スレッドごとの間隔は分かりません。' $last
    } else {
        $cnPos = 0.0
        for ($k = 0; $k -lt $A.L; $k++) { $cnPos += $D.LCnPos[$k] }
        $nv = '-'
        if ($con) { $nv = (N0 $cnPos) + ' 件（全体の ' + (Pc $SP.NewAll 1) + '）' }
        KV $sh $r 2 5 6 $last '新規接続の件数' $nv; $r++
        $iv = '－（再接続はありません）'
        if ($SP.IvNew.N -gt 0) { $iv = (N0 $SP.IvNew.N) + ' 回・中央値 ' + (N1 ($SP.IvNew.P50 / 1000.0)) + ' 秒（10%: ' + (N1 ($SP.IvNew.P10 / 1000.0)) + ' 秒・90%: ' + (N1 ($SP.IvNew.P90 / 1000.0)) + ' 秒）' }
        KV $sh $r 2 5 6 $last '再接続の間隔（スレッドごと）' $iv; $r++
        $tv = $(if ($SP.Ttl -gt 0) { (N0 $SP.Ttl) + ' ms（' + $SP.TtlSrc + '）' } else { '0（無期限。' + $SP.TtlSrc + '）' })
        KV $sh $r 2 5 6 $last 'httpclient4.time_to_live' $tv; $r++
        $ts0 = '－'
        if ($null -ne $SP.TtlShare) { $ts0 = (Pc $SP.TtlShare 0) + '（' + (N1 ($SP.TtlLo / 1000.0)) + '～' + (N1 ($SP.TtlHi / 1000.0)) + ' 秒の間隔）' }
        KV $sh $r 2 5 6 $last 'time_to_live と一致する間隔の割合' $ts0; $r++
        $sv0 = '－（同じスレッドで 2 回以上の遅延はありません）'
        if ($SP.IvSlow.N -gt 0) { $sv0 = (N0 $SP.IvSlow.N) + ' 回・中央値 ' + (N1 ($SP.IvSlow.P50 / 1000.0)) + ' 秒（10%: ' + (N1 ($SP.IvSlow.P10 / 1000.0)) + ' 秒・90%: ' + (N1 ($SP.IvSlow.P90 / 1000.0)) + ' 秒）' }
        KV $sh $r 2 5 6 $last '遅延の間隔（スレッドごと）' $sv0; $r++
        $r = Note $sh $r 'JMeter（HttpClient4）は、作ってから httpclient4.time_to_live（JMeter 5.6.3 の既定 60,000 ms）を過ぎた接続を使わずに作り直します（新規接続 = Connect > 0）。作り直しはスレッドごとに、その接続を作った時刻から数えるため、スレッドの開始が分散していれば（Ramp-Up）、全体が同時に遅くなるのではなく、各スレッドのリクエストの一部が新規接続になります。新規接続のリクエストだけが遅い場合は、接続の確立（TCP・TLS・名前解決・ロードバランサ）を確認し、-Jhttpclient4.time_to_live で値を変えて、遅延の間隔が変わるかを確かめます。' $last
    }
    $r++
    # ---- 1 秒ごとの推移（スパイクの山が最も多い 10 分間）
    if ($SP.Window) {
        $w0 = [int]$SP.Window[0]; $w1 = [int]$SP.Window[1]
        $fmt = 'HH:mm:ss'
        if ($isMulti) { $fmt = 'MM/dd HH:mm:ss' }
        $winFrom = (FromEpoch ($SP.Base + [long]$w0 * 1000)).ToString($fmt, $script:Inv)
        $winTo = (FromEpoch ($SP.Base + [long]$w1 * 1000)).ToString($fmt, $script:Inv)
        $r = H2 $sh $r ('1 秒ごとの推移（' + $winFrom + ' ～ ' + $winTo + '。スパイクの山が最も多い 10 分間）') $last '1 秒ごとの推移'
        Add-Toc $sh '1 秒ごとの推移（スパイクの多い 10 分間の応答時間・遅延件数のグラフと表）'
        $chartTop = $r
        $r = $chartTop + 17
        $z = $A.Sec
        $rows = New-Object System.Collections.Generic.List[object]
        $cats = New-Object System.Collections.Generic.List[string]
        $vAvg = New-Object System.Collections.Generic.List[object]; $vMax = New-Object System.Collections.Generic.List[object]; $vSlow = New-Object System.Collections.Generic.List[object]
        for ($q = $w0; $q -le $w1; $q++) {
            $tm = (FromEpoch ($SP.Base + [long]$q * 1000)).ToString($fmt, $script:Inv)
            $nq = [int]$z.SecN[$q]
            $avg = $null; $mx = $null
            if ($nq -gt 0) { $avg = $z.SecSum[$q] / $nq; $mx = $z.SecMax[$q] }
            $sp0 = ''
            if ($SP.IsSpike[$q]) { $sp0 = Cv '●' 'wb' }
            $slq = [int]$z.SecSlow[$q]
            $cats.Add($tm); $vAvg.Add($avg); $vMax.Add($mx); $vSlow.Add($slq)
            $nw = '-'
            if ($con) { $nw = [int]$z.SecNew[$q] }
            $rows.Add(@($tm, $nq, $avg, $mx, $slq, $nw, $sp0))
        }
        $tb = Write-Table $sh $r 2 @((Col '時刻' '' 'c'), (Col '件数' 'int'), (Col '平均(ms)' 'd1'), (Col '最大(ms)' 'int'), (Col '遅延件数' 'int'), (Col '新規接続' 'int'), (Col 'スパイク' '' 'c')) $rows
        $fr = $tb.FirstRow; $lr = $tb.LastRow
        $catRef = ARef $sh $fr 2 $lr 2
        Add-Chart $sh 2 $chartTop 10 ($chartTop + 16) @{ Type = 'line'; Title = '応答時間（1 秒ごと・ms）'; CatRef = $catRef; Cats = $cats.ToArray(); YFmt = '#,##0'
            Series = @(@{ Name = '平均'; Ref = (ARef $sh $fr 4 $lr 4); Values = $vAvg.ToArray(); Color = $script:CAccent; Width = 15875 },
                @{ Name = '最大'; Ref = (ARef $sh $fr 5 $lr 5); Values = $vMax.ToArray(); Color = $script:CWarn; Width = 12700 }) }
        Add-Chart $sh 10 $chartTop 18 ($chartTop + 16) @{ Type = 'col'; Title = '遅延件数（1 秒ごと）'; CatRef = $catRef; Cats = $cats.ToArray(); YFmt = '#,##0'
            Series = @(@{ Name = '遅延件数'; Ref = (ARef $sh $fr 6 $lr 6); Values = $vSlow.ToArray(); Color = $script:CWarn }) }
        $r = $tb.NextRow
    }
}

# ============================================================================= レポート: 応答時間分布
function Build-Distribution($book, $Rep) {
    $sh = New-Sheet $book '応答時間分布'
    $A = $Rep.A; $D = $Rep.D; $lim = [double]$Rep.Opt.RtLimit
    $last = 15
    $r = Sheet-Header $sh '応答時間の分布（パーセンタイル・度数分布・Apdex）' $Rep.TitleLine ('応答時間がどの範囲に、どれだけの割合で分布しているかを示します。平均だけでは分からない「一部の遅いリクエスト」を、パーセンタイル（X%tile = 全体の X% がこの値以下）と度数分布で確認してください。基準（' + (Format-Limit $lim) + ' ms）以内の割合は、基準を満たしたリクエストの割合です。') $last
    SetWs $sh 2 @(5, 34, 9, 8.5, 8.5, 8.5, 8.5, 8.5, 8.5, 8.5, 8.5, 9.5, 10, 9, 9)
    if ($A.Empty) { [void](Note $sh $r 'データがありません。' $last); Add-Toc $sh 'リクエストの記録が無いため、データはありません'; return }
    Add-Toc $sh 'API 別のパーセンタイル・ばらつき・基準以内の割合'
    Add-Toc $sh '応答時間の度数分布（グラフ）'
    Add-Toc $sh 'Apdex の内訳'
    $labels = Sort-Labels $A
    # ---- パーセンタイル
    $r = H2 $sh $r 'パーセンタイル（API 別）' $last
    $rows = New-Object System.Collections.Generic.List[object]
    $no = 1
    foreach ($s in $labels) {
        if ($s.N -le 0) { continue }
        $tail = $s.Tail
        if ($null -ne $s.Tail -and $s.Tail -ge 5 -and $s.N -ge 30) { $tail = Cv $s.Tail 'w' }
        $within = $s.Within
        if ($null -ne $s.Within -and $s.Within -lt 0.9) { $within = Cv $s.Within 'w' }
        $rows.Add(@($no, $s.Label, $s.N, $s.Min, $s.Med, $s.P75, $s.P90, $s.P95, $s.P99, $s.P999, $s.Max, $tail, $within))
        $no++
    }
    $T = $A.Total
    $rows.Add(@{ Style = 'tot'; Values = @('', '全体', $T.N, $T.Min, $T.Med, $T.P75, $T.P90, $T.P95, $T.P99, $T.P999, $T.Max, $T.Tail, $T.Within) })
    $tb = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col 'API（ラベル）' '' '' 1 $true), (Col '件数' 'int'), (Col '最小(ms)' 'int'), (Col '中央値(ms)' 'd1'), (Col '75%tile(ms)' 'd1'),
        (Col '90%tile(ms)' 'd1'), (Col '95%tile(ms)' 'd1'), (Col '99%tile(ms)' 'd1'), (Col '99.9%tile(ms)' 'd1'), (Col '最大(ms)' 'int'), (Col 'ばらつき(99%tile÷中央値)' 'x2'), (Col ('基準(' + (Format-Limit $lim) + 'ms)以内の割合') 'pct' '' 1 $false '基準以内の割合')) $rows
    $r = $tb.NextRow
    # ---- 度数分布（全体）
    $r = H2 $sh $r '度数分布（全体）' $last
    $names = Get-DistLabels
    $rows = New-Object System.Collections.Generic.List[object]
    $cum = 0L
    for ($k = 0; $k -lt $names.Length; $k++) {
        $c = $T.Dist[$k]
        $cum += $c
        $rows.Add(@($names[$k], $c, ($c / [double]$T.N), ($cum / [double]$T.N)))
    }
    $tb = Write-Table $sh $r 2 @((Col '応答時間の範囲' '' 'c' 2), (Col '件数' 'int'), (Col '割合' 'pct'), (Col '累積の割合' 'pct')) $rows
    $vals = New-Object System.Collections.Generic.List[object]
    foreach ($x in $T.Dist) { $vals.Add($x) }
    Add-Chart $sh 8 ($tb.HeaderRow) 16 ($tb.HeaderRow + 15) @{ Type = 'col'; Title = '応答時間の度数分布（件数）'; CatRef = (ARef $sh $tb.FirstRow 2 $tb.LastRow 2); Cats = $names; YFmt = '#,##0'
        Series = @(@{ Name = '件数'; Ref = (ARef $sh $tb.FirstRow 4 $tb.LastRow 4); Values = $vals.ToArray(); Color = $script:CAccent }) }
    $r = [Math]::Max($tb.NextRow, $tb.HeaderRow + 17)
    # ---- 度数分布（API 別・割合）
    $r = H2 $sh $r '度数分布（API 別・各 API の件数に対する割合）' $last
    $cols = New-Object System.Collections.Generic.List[object]
    $cols.Add((Col 'API（ラベル）' '' '' 2 $true))
    foreach ($nm in $names) { $cols.Add((Col $nm 'pct1' '' 1 $false '応答時間の範囲ごとの列')) }
    $cols.Add((Col '件数' 'int'))
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($s in $labels) {
        if ($s.N -le 0) { continue }
        $vals = New-Object System.Collections.Generic.List[object]
        $vals.Add($s.Label)
        foreach ($x in $s.Dist) { $vals.Add(($x / [double]$s.N)) }
        $vals.Add($s.N)
        $rows.Add($vals.ToArray())
    }
    $tb = Write-Table $sh $r 2 $cols $rows
    $r = $tb.NextRow
    # ---- Apdex
    $r = H2 $sh $r ('Apdex（API 別。満足 = ' + $D.ApdexT + ' ms 以下・許容 = ' + $D.ApdexF + ' ms 以下・不満 = それより遅い、またはエラー）') $last 'Apdex（API 別）'
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($s in $labels) {
        if ($s.N -le 0) { continue }
        $sat = [long]$D.LApS[$s.Ix]; $tol = [long]$D.LApT[$s.Ix]; $fru = $s.N - $sat - $tol
        $ap = $s.Apdex
        if ($s.Apdex -lt 0.85) { $ap = Cv $s.Apdex 'w' }
        $rows.Add(@($s.Label, $s.N, $sat, $tol, $fru, ($sat / [double]$s.N), $ap, (Get-ApdexRating $s.Apdex)))
    }
    $tb = Write-Table $sh $r 2 @((Col 'API（ラベル）' '' '' 2 $true), (Col '件数' 'int'), (Col '満足' 'int'), (Col '許容' 'int'), (Col '不満' 'int'), (Col '満足の割合' 'pct'), (Col 'Apdex' 'd3'), (Col '評価' '' 'c')) $rows
    $r = $tb.NextRow
    [void](Note $sh ($r - 1) 'Apdex = (満足の件数 + 許容の件数 ÷ 2) ÷ 件数。評価: 0.94 以上 = 非常に良い / 0.85 以上 = 良い / 0.70 以上 = 普通 / 0.50 以上 = 悪い / 0.50 未満 = 許容できない。' $last)
}

# ============================================================================= レポート: エラー分析
function Build-Errors($book, $Rep) {
    $sh = New-Sheet $book 'エラー分析'
    $A = $Rep.A; $D = $Rep.D; $T = $A.Total
    $last = 18
    # 説明文は、このシートに出力する内容に合わせる（エラーが無い場合は、種類別の表・エラーの例・問題点の参照先を案内しない）
    $desc = 'エラー（失敗したリクエスト）を、種類・API・応答コードで分類した結果と、エラーの例です。エラーの種類と推奨される対応は、サマリーの「問題点・リスクと推奨対応」と説明書の「よくある問題と対策」を参照してください。'
    if ($A.Empty) { $desc = 'エラー（失敗したリクエスト）を分析するシートです。' }
    elseif ($T.Err -eq 0) { $desc = 'エラー（失敗したリクエスト）の有無と、応答コード（HTTP ステータス）の内訳です。' }
    if (-not $A.Empty -and -not $D.Has.Success) { $desc += $script:InferredSuccessNote }
    $r = Sheet-Header $sh 'エラー分析' $Rep.TitleLine $desc $last
    for ($c = 2; $c -le $last; $c++) { SetW $sh $c 9 }
    if ($A.Empty) { [void](Note $sh $r 'データがありません。' $last); Add-Toc $sh 'リクエストの記録が無いため、データはありません'; return }
    if ($T.Err -eq 0) {
        $r = Note $sh $r ('エラーはありませんでした（集計対象の ' + (N0 $T.N) + ' 件を成功と判定）。') $last 'n.nvb'
        $r++
        Add-Toc $sh 'エラーの有無（0 件）'
    } else {
        $r = Note $sh $r ('エラーは ' + (N0 $T.Err) + ' 件（エラー率 ' + (Pc $T.ErrRate) + '）・' + $D.Errors.Count + ' 種類です。') $last 'n.wb'
        $r++
        Add-Toc $sh 'エラーの種類別・API 別の件数'
        # ---- 種類別
        $r = H2 $sh $r 'エラーの種類別（件数の多い順）' $last
        $groups = @($D.Errors.Values | Sort-Object { - $_.Count })
        $rows = New-Object System.Collections.Generic.List[object]
        $no = 1
        foreach ($g in ($groups | Select-Object -First 100)) {
            $by = New-Object System.Collections.Generic.List[string]
            foreach ($kv in (@($g.ByLabel.GetEnumerator()) | Sort-Object { - $_.Value } | Select-Object -First 3)) { $by.Add($D.Labels[$kv.Key] + '（' + (N0 $kv.Value) + '）') }
            if ($g.ByLabel.Count -gt 3) { $by.Add('ほか ' + ($g.ByLabel.Count - 3) + ' API') }
            $cm = $g.Code
            if ($g.Msg -and $g.Msg -ne $g.Code) { $cm = ($g.Code + ' ' + $g.Msg).Trim() }
            $rows.Add(@($no, $script:ErrClasses[$g.Cls], $cm, $g.Fm, (Cv $g.Count 'w'), ($g.Count / [double]$T.Err), ($by -join "`n"), (FromEpoch $g.First), (FromEpoch $g.Last)))
            $no++
        }
        $tb = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col '分類' '' '' 2 $true), (Col '応答コード・メッセージ' '' '' 2 $true), (Col '検証メッセージ・詳細' '' '' 4 $true), (Col '件数' 'int'),
            (Col 'エラー中の割合' 'pct'), (Col '発生した API（件数）' '' '' 2 $true), (Col '最初の発生' 'dt' 'c' 2), (Col '最後の発生' 'dt' 'c' 2)) $rows
        $r = $tb.NextRow
        # ---- API 別・分類別
        $r = H2 $sh $r 'API 別のエラー件数（分類別）' $last
        $present = New-Object System.Collections.Generic.List[string]
        foreach ($cls in $script:ErrClasses.Keys) { foreach ($g in $D.Errors.Values) { if ($g.Cls -eq $cls) { $present.Add($cls); break } } }
        $cols = New-Object System.Collections.Generic.List[object]
        $cols.Add((Col 'API（ラベル）' '' '' 4 $true)); $cols.Add((Col '件数' 'int')); $cols.Add((Col 'エラー' 'int')); $cols.Add((Col 'エラー率' 'pct'))
        foreach ($cls in $present) { $cols.Add((Col $script:ErrClasses[$cls] 'int' '' 1 $true '分類ごとの列')) }
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($s in (Sort-Labels $A)) {
            if ($s.Err -le 0) { continue }
            $vals = New-Object System.Collections.Generic.List[object]
            $vals.Add($s.Label); $vals.Add($s.N); $vals.Add((Cv $s.Err 'w')); $vals.Add((Cv $s.ErrRate 'w'))
            foreach ($cls in $present) {
                $c = 0L
                foreach ($g in $D.Errors.Values) { if ($g.Cls -eq $cls) { $x = 0L; if ($g.ByLabel.TryGetValue($s.Ix, [ref]$x)) { $c += $x } } }
                if ($c -gt 0) { $vals.Add($c) } else { $vals.Add($null) }
            }
            $rows.Add($vals.ToArray())
        }
        $tb = Write-Table $sh $r 2 $cols $rows
        $r = $tb.NextRow
    }
    # ---- 応答コードの内訳
    $r = H2 $sh $r '応答コード（HTTP ステータス）の内訳（API 別）' $last
    Add-Toc $sh '応答コードの内訳'
    $codes = @($D.Codes.GetEnumerator() | Sort-Object { - $_.Value } | Select-Object -First 10 | ForEach-Object { $_.Key })
    $cols = New-Object System.Collections.Generic.List[object]
    $cols.Add((Col 'API（ラベル）' '' '' 4 $true))
    foreach ($cd in $codes) {
        $nm = $cd
        if ($nm.Length -gt 40) { $nm = $nm.Substring(0, 40) + '…' }
        if (-not $nm) { $nm = '（なし）' }
        $cols.Add((Col $nm 'int' '' 1 $true '応答コードごとの列'))
    }
    $cols.Add((Col 'その他' 'int')); $cols.Add((Col '件数' 'int'))
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($s in (Sort-Labels $A)) {
        $vals = New-Object System.Collections.Generic.List[object]
        $vals.Add($s.Label)
        $other = $s.N
        foreach ($cd in $codes) {
            $x = 0L
            if ($s.Codes.TryGetValue($cd, [ref]$x)) {
                $other -= $x
                if ($cd -notmatch '^[23][0-9][0-9]$') { $vals.Add((Cv $x 'w')) } else { $vals.Add($x) }
            } else { $vals.Add($null) }
        }
        if ($other -gt 0) { $vals.Add($other) } else { $vals.Add($null) }
        $vals.Add($s.N)
        $rows.Add($vals.ToArray())
    }
    $tb = Write-Table $sh $r 2 $cols $rows
    $r = $tb.NextRow
    if ($T.Err -eq 0) { return }
    # ---- エラーの例（JTL）
    $r = H2 $sh $r ('エラーの例（JTL・発生順に先頭の ' + [Math]::Min(100, $D.ErrSamples.Count) + ' 件）') $last 'エラーの例（JTL）'
    Add-Toc $sh 'エラーの例'
    $rows = New-Object System.Collections.Generic.List[object]
    $samples = @($D.ErrSamples | Sort-Object { $_.Ts } | Select-Object -First 100)
    foreach ($e in $samples) {
        $msg = $e.Msg
        if ($e.Fm) { $msg = ($e.Msg + "`n" + $e.Fm).Trim() }
        $rows.Add(@((FromEpoch $e.Ts), $D.Labels[$e.Li], $script:ErrClasses[$e.Cls], $e.Code, $msg, $e.El, $e.Url))
    }
    $tb = Write-Table $sh $r 2 @((Col '発生日時' 'dt' 'c' 2), (Col 'API（ラベル）' '' '' 3 $true), (Col '分類' '' '' 2 $true), (Col '応答コード' '' 'c' 1 $true),
        (Col '応答メッセージ・検証メッセージ' '' '' 5 $true), (Col '応答時間(ms)' 'int'), (Col 'URL' '' '' 3 $true)) $rows
    $r = $tb.NextRow
    # ---- エラーの詳細（error_detail.xml / api_result.log）
    $det = $Rep.ErrDetails
    if ($det -and $det.Items.Count -gt 0) {
        $r = H2 $sh $r ('エラーの詳細（' + $det.Source + '・先頭の ' + $det.Items.Count + ' 件。リクエスト・レスポンスの内容）') $last 'エラーの詳細（リクエスト・レスポンスの内容）'
        Add-Toc $sh 'エラーの詳細（リクエスト・レスポンスの内容）'
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($e in $det.Items) {
            $req = (($e.Method + ' ' + $e.Url).Trim())
            if ($e.Request) { $req = $e.Request }
            $body = $e.Query
            if (-not $body) { $body = $e.Sampler }
            $dtVal = if ($null -ne $e.Ts -and [long]$e.Ts -ge 0 -and [long]$e.Ts -le $script:MaxEpochMs) { FromEpoch $e.Ts } else { $null }
            $rows.Add(@($dtVal, $e.Label, $e.Code, $req, $body, $e.Response, $e.Assertions))
        }
        $tb = Write-Table $sh $r 2 @((Col '発生日時' 'dt' 'c' 2), (Col 'API（ラベル）' '' '' 2 $true), (Col '応答コード' '' 'c'), (Col 'リクエスト' '' '' 3 $true), (Col '送信した内容（先頭）' '' '' 3 $true),
            (Col '応答本文（先頭）' '' '' 3 $true), (Col '検証の結果' '' '' 3 $true)) $rows
        $r = $tb.NextRow
        [void](Note $sh ($r - 1) ('リクエスト・レスポンスの全文は ' + $det.Source + ' を参照してください（error_detail.xml は JMeter の「結果ツリー」で読み込めます）。') $last)
    }
}

# ============================================================================= レポート: ログ分析
function Build-LogSheet($book, $Rep) {
    $sh = New-Sheet $book 'ログ分析'
    $log = $Rep.Log
    $last = 18
    # 説明文・目次には、このログから実際に抜き出した内容だけを挙げる（summariser・PERF ログは、ログにある場合だけ）
    $hasSumm = [bool]($log -and $log.Summ.Count -gt 0)
    $hasPerf = [bool]($log -and $log.Perf.Count -gt 0)
    $desc = 'JMeter の実行ログ（jmeter.log）を分析するシートです。'
    if ($log) {
        $desc = 'JMeter の実行ログから、実行環境・ログレベル別の件数・警告とエラー'
        if ($hasSumm) { $desc += '・定期集計（summariser）' }
        if ($hasPerf) { $desc += '・perf 構成の PERF ログ' }
        $desc += 'を抜き出したものです。WARN / ERROR は同じ種類のメッセージ（数字の違いは同じとみなす）をまとめ、件数・最初と最後の時刻・意味と影響を示します。'
    }
    $r = Sheet-Header $sh 'JMeter ログの分析（jmeter.log）' $Rep.TitleLine $desc $last
    for ($c = 2; $c -le $last; $c++) { SetW $sh $c 9 }
    if (-not $log) { [void](Note $sh $r 'jmeter.log が見つからないため、ログの分析は行っていません。' $last); Add-Toc $sh 'jmeter.log が無いため、分析していません'; return }
    Add-Toc $sh 'jmeter.log の実行環境・ログレベル別の件数・WARN / ERROR の内容と影響'
    $r = H2 $sh $r '実行環境' $last
    $mem = ''
    if ($log.MaxMem) {
        $mem = (N0 ($log.MaxMem / 1048576)) + ' MB'
        if ($Rep.MergedSources -and $Rep.MergedSources.Count -gt 1) { $mem += '（複数サーバ合算）' }
    }
    $period = ''
    if ($log.First) { $period = $log.First.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) + ' ～ ' + $log.Last.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) }
    $st = ''
    if ($log.Started) { $st = $log.Started.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) }
    $en = ''
    if ($log.EndOfTest) { $en = $log.EndOfTest.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv) }
    foreach ($it in @(@('ログのファイル', $log.Path), @('JMeter のバージョン', $log.Version), @('Java のバージョン', $log.Java), @('OS', $log.Os), @('実行したホスト', $log.Host),
            @('CPU 数（Available Processors）', $log.Cpu), @('最大ヒープ（Max memory）', $mem), @('ログの文字コード（file.encoding）', $log.Encoding), @('JMX（Loading file）', $log.Jmx),
            @('ログの期間', $period), @('全スレッドグループの起動', $st), @('テスト終了の通知', $en))) {
        KV $sh $r 2 5 6 $last $it[0] ([string]$it[1])
        $r++
    }
    $r++
    $r = H2 $sh $r 'ログレベル別の件数' $last
    $desc = @{ 'FATAL' = '致命的なエラー。試験の継続や結果に重大な影響があるため、必ず内容を確認します。'; 'ERROR' = 'エラー。結果に影響している可能性があるため、下の表で内容を確認します。'; 'WARN' = '警告。結果に影響しない種類も多いため、「説明・影響」を確認します。'
        'INFO' = '通常の情報（スレッドの起動・終了、summariser など）。'; 'DEBUG' = 'デバッグ用の詳細（通常は出力されません）。' }
    $lvList = New-Object System.Collections.Generic.List[string]
    if ($log.Levels.Contains('FATAL') -and [int]$log.Levels['FATAL'] -gt 0) { $lvList.Add('FATAL') }
    foreach ($lv0 in @('ERROR', 'WARN', 'INFO', 'DEBUG')) { $lvList.Add($lv0) }
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($lv in $lvList) {
        $n = 0
        if ($log.Levels.Contains($lv)) { $n = [int]$log.Levels[$lv] }
        $nv = $n
        if (($lv -eq 'FATAL' -or $lv -eq 'ERROR') -and $n -gt 0) { $nv = Cv $n 'wb' }
        $rows.Add(@($lv, $nv, $desc[$lv]))
    }
    $tb = Write-Table $sh $r 2 @((Col 'レベル' '' 'c' 2), (Col '件数' 'int' '' 2), (Col '説明' '' '' 13 $true)) $rows
    $r = $tb.NextRow
    $r = H2 $sh $r 'WARN / ERROR のメッセージ（種類別・件数の多い順）' $last
    $rows = New-Object System.Collections.Generic.List[object]
    $no = 1
    foreach ($g in @($log.Groups | Sort-Object @{ Expression = { if ($_.Level -eq 'WARN') { 1 } else { 0 } } }, @{ Expression = { - $_.Count } } | Select-Object -First 200)) {
        $msg = $g.Msg
        if ($g.Detail) { $msg += "`n" + $g.Detail }
        $sev = JudgeCv $g.Sev
        if ($g.Sev -eq '情報') { $sev = Cv $g.Sev '' }
        $rows.Add(@($no, $g.Level, $sev, $g.Logger, $msg, $g.Count, $g.First, $g.Last, $g.Advice))
        $no++
    }
    $tb = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col 'レベル' '' 'c'), (Col '重要度' '' 'c'), (Col 'ロガー' '' '' 2 $true), (Col 'メッセージ（例）' '' '' 5 $true), (Col '件数' 'int'),
        (Col '最初' 'tm' 'c'), (Col '最後' 'tm' 'c'), (Col '説明・影響' '' '' 4 $true)) $rows
    $r = $tb.NextRow
    if ($hasSumm) {
        $r = H2 $sh $r 'summariser（JMeter が一定間隔で出力する集計。JTL とは別に JMeter が数えた値）' $last
        Add-Toc $sh 'summariser（定期集計）'
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($x in $log.Summ) {
            $er = $x.Err
            if ($x.Err -gt 0) { $er = Cv $x.Err 'w' }
            $rows.Add(@($x.Time, $x.N, $x.Sec, $x.Tps, $x.Avg, $x.Min, $x.Max, $er, ($x.ErrPct / 100.0), $x.Active, $x.Started, $x.Finished))
        }
        if ($log.SummTotal) {
            $x = $log.SummTotal
            $rows.Add(@{ Style = 'tot'; Values = @('合計', $x.N, $x.Sec, $x.Tps, $x.Avg, $x.Min, $x.Max, $x.Err, ($x.ErrPct / 100.0), $null, $null, $null) })
        }
        $tb = Write-Table $sh $r 2 @((Col '時刻' 'tm' 'c'), (Col '件数' 'int'), (Col '区間(秒)' 'int'), (Col '件/秒' 'd1'), (Col '平均(ms)' 'int'), (Col '最小(ms)' 'int'), (Col '最大(ms)' 'int'),
            (Col 'エラー' 'int'), (Col 'エラー率' 'pct'), (Col '動作中' 'int'), (Col '開始済み' 'int'), (Col '終了済み' 'int')) $rows
        $r = $tb.NextRow
        [void](Note $sh ($r - 1) ('summariser の値は JMeter が区間ごとに数えた参考値です（応答時間は整数に丸められています）。動作中 = その時点で動いていたスレッド数、開始済み / 終了済み = 起動・終了したスレッドの累計。' +
                'summariser は時刻の区切り（summariser.interval の秒ごと。既定 30 秒 = 毎分 0 秒・30 秒）に合わせて出力するため、毎分同じ秒に起きる短い遅延は、1 行おきの最大(ms)・平均(ms) が大きくなる形で現れます（summariser は集計して表示するだけで、遅延の原因ではありません。1 秒単位の分析は「周期・スパイク分析」シート）。') $last)
        $r++
    }
    if ($hasPerf) {
        $r = H2 $sh $r 'PERF のログ（perf 構成: 区間の切り替え・評価区間の判定結果・入力の警告）' $last
        Add-Toc $sh 'PERF ログ'
        Add-Item $sh '文章' 'PERF のログの行' '' $r 2
        $k = 0
        foreach ($line in $log.Perf) {
            if ($k -ge 400) { SetM $sh $r 2 $r $last ('…ほか ' + ($log.Perf.Count - 400) + ' 行（jmeter.log を参照）') 'note'; $r++; break }
            $st2 = 'n.s9'
            if ($line -match '\[入力エラー\]|\bNG\b') { $st2 = 'n.s9.w' }
            SetM $sh $r 2 $r $last $line $st2
            $r++
            $k++
        }
        $r++
    }
    if ($log.TestEnd) { $r = H2 $sh $r 'テスト終了のログ（standard 構成の「テスト終了処理」）' $last; [void](Note $sh $r $log.TestEnd $last 'n'); Add-Toc $sh 'テスト終了のログ'; Add-Item $sh '文章' 'テスト終了のログの行' '' $r 2 }
}

# ============================================================================= レポート: 送信量判定（perf 構成）
function Build-PerfJudge($book, $Rep) {
    $sh = New-Sheet $book '送信量判定'
    $last = 24
    $src = 'perf_summary_' + $Rep.RunId + '.csv'
    $rtSource = '応答時間は集計 CSV に記録された値です。'
    $pctFormat = 'int'
    if ($Rep.MergedSources -and $Rep.MergedSources.Count -gt 0 -and $Rep.HasSummary) {
        $src = '複数 ZIP の perf_summary を統合（小計を再計算）'
        $rtSource = '単一送信元の API 行は集計 CSV の値を使います。複数送信元の API 行・小計・総合計行では、対応する区間の件数が集計 CSV と一致する場合に統合 JTL から応答時間を再計算し、それ以外はパーセンタイルを空欄にします。'
        $pctFormat = 'd1'
    } elseif (-not $Rep.HasSummary) {
        $src = 'JTL と実行計画から再計算した参考値（perf_summary が無いため）'
        if (-not $Rep.Plan) { $src = 'JTL と区間時刻表から再計算した参考値（目標と判定には実行計画が必要です）' }
        $rtSource = '応答時間は JTL の評価区間の全件から算出しています。'
        $pctFormat = 'd1'
    }
    $r = Sheet-Header $sh '送信量の判定（評価区間・API 別）' $Rep.TitleLine ('評価区間（EVAL）ごとに、API 別・小計の送信量（件/秒）が目標の ±' + $Rep.Tol + '% 以内かを判定した結果です（出典: ' + $src + '）。目標(件/秒) = 送信量(件/時) ÷ 3600 × 負荷倍率、差(%) = (実績 − 目標) ÷ 目標 × 100。目標件数が 20 件未満の区間は統計的に少ないため「参考」です。' + $rtSource) $last
    SetWs $sh 2 @(7, 10.5, 6, 7, 34, 7, 9, 9, 8, 13, 9, 9, 7, 8, 8.5, 8.5, 8.5, 8.5, 8.5, 9, 8, 8, 9)
    $rows0 = $Rep.PerfRows
    if (-not $rows0 -or $rows0.Count -eq 0) { [void](Note $sh $r '送信量の判定に使うデータ（perf_summary・perf_windows）がありません。' $last); Add-Toc $sh '送信量の判定に使うデータが無いため、判定していません'; return }
    $cols = @((Col '種別' '' 'c'), (Col 'API / 集計' '' 'c' 1 $true), (Col '区分' '' 'c'), (Col 'グループ' '' 'c'), (Col '名称' '' '' 1 $true), (Col '負荷倍率' 'd2'), (Col '目標(件/秒)' 'd2'),
        (Col '実績(件/秒)' 'd2'), (Col '差(%)' 'sd2'), (Col '判定' '' 'c' 1 $true), (Col '目標件数' 'd1'), (Col '実績件数' 'int'), (Col 'エラー' 'int'), (Col 'エラー率' 'pct'), (Col '平均(ms)' 'd1'),
        (Col '90%tile(ms)' $pctFormat), (Col '95%tile(ms)' $pctFormat), (Col '99%tile(ms)' $pctFormat), (Col '最大(ms)' 'int'), (Col '1分値 目標(件)' 'd1'), (Col '1分値 最小(件)' 'int'), (Col '1分値 最大(件)' 'int'),
        (Col '1分値 最大乖離(%)' 'd1'))
    $stages = @($rows0 | Where-Object { $_.Phase -eq 'EVAL' } | ForEach-Object { $_.Stage } | Sort-Object -Unique)
    if ($stages.Count -gt 0) { Add-Toc $sh '評価区間ごとの API 別・小計の送信量の判定（目標・実績・差・判定）と応答時間' }
    $first = $true
    foreach ($sg in $stages) {
        $ev = @($rows0 | Where-Object { $_.Phase -eq 'EVAL' -and $_.Stage -eq $sg })
        $w = $ev[0]
        $facRow = @($ev | Where-Object { $_.RowType -eq 'API' -and $_.Cat -eq '計測' -and $null -ne $_.Factor })
        if ($facRow.Count -eq 0) { $facRow = @($ev | Where-Object { $null -ne $_.Factor }) }
        $hdrFac = if ($facRow.Count -gt 0) { $facRow[0].Factor } else { $w.Factor }
        $r = H2 $sh $r ('ステージ ' + $sg + '（負荷倍率 ' + (N2 $hdrFac) + '）評価区間 ' + $w.WinStart + ' ～ ' + $w.WinEnd + '（' + (N0 $w.WinSec) + ' 秒）') $last '評価区間ごとの送信量（ステージ別の表）'
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($x in @($ev | Where-Object { $_.RowType -eq 'API' }) + @($ev | Where-Object { $_.RowType -ne 'API' })) {
            $isSub = ($x.RowType -ne 'API')
            $dev = $x.Dev
            $jd = JudgeCv $x.Judge
            if ($x.Judge -eq 'NG') { $dev = Cv $x.Dev 'wb' }
            $er = $x.Err
            if ($null -ne $x.Err -and $x.Err -gt 0) { $er = Cv $x.Err 'w' }
            $erp = $null
            if ($null -ne $x.ErrPct) { $erp = $x.ErrPct / 100.0 }
            $pmd = $x.PmDev
            if ($null -ne $x.PmDev -and $x.PmDev -gt 20 -and $null -ne $x.TargetTps -and $x.TargetTps -ge 1) { $pmd = Cv $x.PmDev 'w' }
            $kind = 'API'
            if ($isSub) { $kind = '小計' }
            $vals = @($kind, $x.ApiId, $x.Cat, $x.Cont, $x.Label, $x.Factor, $x.TargetTps, $x.ActualTps, $dev, $jd, $x.TargetCount, $x.ActualCount, $er, $erp, $x.Avg, $x.P90, $x.P95, $x.P99, $x.Max,
                $x.PmTarget, $x.PmMin, $x.PmMax, $pmd)
            if ($isSub) { $rows.Add(@{ Style = 'sub'; Values = $vals }) } else { $rows.Add($vals) }
        }
        $tb = Write-Table $sh $r 2 $cols $rows
        if ($first) { $sh.FreezeRows = $tb.HeaderRow; $sh.FreezeCols = 0; $first = $false }
        $r = $tb.NextRow
    }
    $other = @($rows0 | Where-Object { $_.Phase -ne 'EVAL' -and $_.ApiId -eq 'TOTAL' })
    if ($other.Count -gt 0) {
        $r = H2 $sh $r '評価区間以外の区間（参考: 総合計）' $last
        Add-Toc $sh '評価区間以外の区間（参考）'
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($x in ($other | Sort-Object { $_.Stage }, { $_.WinStart })) {
            $ph = [string]$x.Phase
            if ($script:PhaseJa.ContainsKey($ph)) { $ph = $script:PhaseJa[$ph] }
            $erp = $null
            if ($null -ne $x.ErrPct) { $erp = $x.ErrPct / 100.0 }
            $rows.Add(@($x.Stage, $ph, $x.WinStart, $x.WinEnd, $x.WinSec, $x.TargetTps, $x.ActualTps, $x.Dev, $x.Judge, $x.Err, $erp, $x.Avg, $x.P90))
        }
        $tb = Write-Table $sh $r 2 @((Col 'ステージ' 'int' 'c'), (Col '区間' '' 'c' 2 $true), (Col '開始' '' 'c' 2), (Col '終了' '' 'c' 2), (Col '秒' 'int'), (Col '目標(件/秒)' 'd2'), (Col '実績(件/秒)' 'd2'),
            (Col '差(%)' 'sd2'), (Col '判定' '' 'c' 2 $true), (Col 'エラー' 'int'), (Col 'エラー率' 'pct'), (Col '平均(ms)' 'd1'), (Col '90%tile(ms)' $pctFormat)) $rows
        $r = $tb.NextRow
        [void](Note $sh ($r - 1) 'RAMP（立ち上がり）・TRANS（段階間の増加）は負荷を変えている途中、SETTLE（安定待ち）は定常の先頭のため、送信量の判定の対象外です。目標は区間の平均の負荷倍率による目安です。' $last)
    }
}

# ============================================================================= レポート: ステージ別（perf 構成）
function Build-PerfStage($book, $Rep) {
    $sh = New-Sheet $book 'ステージ別'
    $A = $Rep.A; $D = $Rep.D; $P = [int]$Rep.Opt.Pct
    $last = 15
    $r = Sheet-Header $sh 'ステージ別の結果（負荷倍率と応答時間・スループット）' $Rep.TitleLine ('負荷倍率（ステージ）ごとの評価区間の結果です。段階増加（P3）では、負荷倍率を上げたときに応答時間がどれだけ伸びるか（処理能力の余裕）を確認します。応答時間は JTL の全件から算出し（' + $P + '%tile は判定に使うパーセンタイル）、目標・実績・判定は送信量判定シートと同じです。表とグラフの S1・S2… は、ステージ（負荷倍率の段階）の番号です。') $last
    SetWs $sh 2 @(12, 9, 10, 10, 8, 13, 9, 9, 10, 10, 10, 10, 9, 9)
    $st = $A.Stage
    if (-not $st) { [void](Note $sh $r 'JTL に STAGE_NO / PHASE 列が無いため、ステージ別の集計はできません（props の sample_variables を確認してください）。' $last); Add-Toc $sh 'JTL に STAGE_NO / PHASE 列が無いため、集計していません'; return }
    $evalRows = @($Rep.PerfRows | Where-Object { $_.Phase -eq 'EVAL' })
    $stages = New-Object System.Collections.Generic.List[int]
    for ($s = 1; $s -le $st.MaxStage; $s++) { if ($st.Phase.ContainsKey($s * 8 + 3)) { $stages.Add($s) } }
    $r = H2 $sh $r 'ステージ別の結果（評価区間）' $last
    $rows = New-Object System.Collections.Generic.List[object]
    $cats = New-Object System.Collections.Generic.List[string]
    $vTot = New-Object System.Collections.Generic.List[object]; $vM = New-Object System.Collections.Generic.List[object]; $vB = New-Object System.Collections.Generic.List[object]
    $vTg = New-Object System.Collections.Generic.List[object]; $vAc = New-Object System.Collections.Generic.List[object]
    foreach ($s in $stages) {
        $tot = $st.Phase[$s * 8 + 3]
        $m = $st.Cat[$s * 2]
        $b2 = $st.Cat[$s * 2 + 1]
        $tr = @($evalRows | Where-Object { $_.Stage -eq $s -and $_.ApiId -eq 'TOTAL' })
        $tgt = $null; $act = $null; $dev = $null; $jd = '-'; $fac = $null
        if ($tr.Count -gt 0) { $tgt = $tr[0].TargetTps; $act = $tr[0].ActualTps; $dev = $tr[0].Dev; $jd = $tr[0].Judge; $fac = $tr[0].Factor }
        else {
            $ar = @($evalRows | Where-Object { $_.Stage -eq $s -and $_.RowType -eq 'API' })
            if ($ar.Count -gt 0) {
                $stageTotal = Get-PerfTotal $ar 'EVAL' $Rep.Tol
                $tgt = $stageTotal.TargetTps; $act = $stageTotal.ActualTps; $dev = $stageTotal.Dev; $jd = $stageTotal.Judge
                $mRow = @($ar | Where-Object { $_.Cat -ne '背景' })
                $fac = if ($mRow.Count -gt 0) { $mRow[0].Factor } else { $ar[0].Factor }
            }
        }
        if ($null -eq $fac -and $Rep.Windows) { foreach ($w in $Rep.Windows) { if ($w.Stage -eq $s -and $w.Phase -eq 'EVAL') { $fac = $w.Fm0 } } }
        if ($null -eq $fac) {
            $arFac = @($evalRows | Where-Object { $_.Stage -eq $s -and $_.RowType -eq 'API' -and $null -ne $_.Factor })
            if ($arFac.Count -gt 0) {
                $mFac = @($arFac | Where-Object { $_.Cat -ne '背景' })
                $fac = if ($mFac.Count -gt 0) { $mFac[0].Factor } else { $arFac[0].Factor }
            } else {
                $subFac = @($evalRows | Where-Object { $_.Stage -eq $s -and $null -ne $_.Factor })
                if ($subFac.Count -gt 0) { $fac = $subFac[0].Factor }
            }
        }
        $cat = 'S' + $s
        if ($null -ne $fac) { $cat += '（×' + (N2 $fac) + '）' }
        $cats.Add($cat)
        $pm = $null; $pb = $null
        if ($m) { $pm = $m.Pct }
        if ($b2) { $pb = $b2.Pct }
        $erRate = $tot.Err / [double]$tot.N
        $erv = $erRate
        if ($tot.Err -gt 0) { $erv = Cv $erRate 'w' }
        $devv = $dev
        if ($jd -eq 'NG') { $devv = Cv $dev 'wb' }
        $rows.Add(@($cat, $fac, $tgt, $act, $devv, (JudgeCv $jd), $erv, $tot.Avg, $tot.Pct, $pm, $pb, $tot.P99, $tot.Max))
        $vTot.Add($tot.Pct); $vM.Add($pm); $vB.Add($pb); $vTg.Add($tgt); $vAc.Add($act)
    }
    $tb = Write-Table $sh $r 2 @((Col 'ステージ' '' 'c'), (Col '負荷倍率' 'd2'), (Col '目標(件/秒)' 'd2'), (Col '実績(件/秒)' 'd2'), (Col '差(%)' 'sd2'), (Col '判定' '' 'c' 1 $true), (Col 'エラー率' 'pct'),
        (Col '平均(ms)' 'd1'), (Col ($P.ToString() + '%tile 全体') 'd1' '' 1 $false '判定のパーセンタイル 全体'), (Col ($P.ToString() + '%tile 計測API') 'd1' '' 1 $false '判定のパーセンタイル 計測API'),
        (Col ($P.ToString() + '%tile 背景負荷') 'd1' '' 1 $false '判定のパーセンタイル 背景負荷'), (Col '99%tile 全体' 'd1'), (Col '最大(ms)' 'int')) $rows
    $fr = $tb.FirstRow
    $lr = $tb.FirstRow + $stages.Count - 1
    $r = $tb.NextRow
    if ($stages.Count -ge 1) { Add-Toc $sh 'ステージ（負荷倍率）ごとの目標・実績・判定・応答時間（グラフ）' } else { Add-Toc $sh 'ステージ（負荷倍率）ごとの結果（評価区間のデータなし）' }
    if ($stages.Count -ge 1) {
        $catRef = ARef $sh $fr 2 $lr 2
        Add-Chart $sh 2 $r 8 ($r + 16) @{ Type = 'col'; Title = ($P.ToString() + '%tile 応答時間（ステージ別・ms）'); Key = '判定のパーセンタイル応答時間（ステージ別）'; CatRef = $catRef; Cats = $cats.ToArray(); YFmt = '#,##0'
            Series = @(@{ Name = '全体'; NameRef = (ARef $sh $tb.HeaderRow 10 $tb.HeaderRow 10); Ref = (ARef $sh $fr 10 $lr 10); Values = $vTot.ToArray(); Color = $script:CAccent },
                @{ Name = '計測API'; NameRef = (ARef $sh $tb.HeaderRow 11 $tb.HeaderRow 11); Ref = (ARef $sh $fr 11 $lr 11); Values = $vM.ToArray(); Color = '7D8AA3' },
                @{ Name = '背景負荷'; NameRef = (ARef $sh $tb.HeaderRow 12 $tb.HeaderRow 12); Ref = (ARef $sh $fr 12 $lr 12); Values = $vB.ToArray(); Color = 'BFBFBF' }) }
        Add-Chart $sh 9 $r 16 ($r + 16) @{ Type = 'col'; Title = 'スループット（目標と実績・件/秒）'; CatRef = $catRef; Cats = $cats.ToArray(); YFmt = '#,##0.0'
            Series = @(@{ Name = '目標'; NameRef = (ARef $sh $tb.HeaderRow 4 $tb.HeaderRow 4); Ref = (ARef $sh $fr 4 $lr 4); Values = $vTg.ToArray(); Color = 'BFBFBF' },
                @{ Name = '実績'; NameRef = (ARef $sh $tb.HeaderRow 5 $tb.HeaderRow 5); Ref = (ARef $sh $fr 5 $lr 5); Values = $vAc.ToArray(); Color = $script:CAccent }) }
        $r += 18
    }
    # ---- API 別 × ステージ別
    if ($stages.Count -ge 1) {
        Add-Toc $sh 'API 別のステージ別の応答時間・スループット'
        $labels = Sort-Labels $A
        $evalApiMap = @{}
        foreach ($er0 in $evalRows) {
            if ($er0.RowType -eq 'API') {
                $ek = [string]$er0.Stage + '|' + [string]$er0.Label
                if (-not $evalApiMap.ContainsKey($ek)) { $evalApiMap[$ek] = $er0 }
            }
        }
        $evalWinSec = @{}
        if ($Rep.Windows) { foreach ($w in $Rep.Windows) { if ($w.Phase -eq 'EVAL') { $evalWinSec[[int]$w.Stage] = $w.Sec } } }
        foreach ($kind in @('pct', 'tps')) {
            if ($kind -eq 'pct') { $r = H2 $sh $r ('API 別の ' + $P + '%tile 応答時間（評価区間・ステージ別・ms）') $last 'API 別の判定のパーセンタイル応答時間（評価区間・ステージ別）' } else { $r = H2 $sh $r 'API 別のスループット（評価区間・ステージ別・実績 件/秒）' $last }
            $cols = New-Object System.Collections.Generic.List[object]
            $cols.Add((Col 'API（ラベル）' '' '' 3 $true))
            $colFmt = if ($kind -eq 'pct') { 'd1' } else { 'd2' }
            foreach ($s in $stages) { $cols.Add((Col ('S' + $s) $colFmt '' 1 $false 'ステージごとの列')) }
            if ($kind -eq 'pct') { $cols.Add((Col '変化率（値のある最後÷最初）' 'x2')) } else { $cols.Add((Col '目標に対する割合（最後）' 'pct1')) }
            $rows = New-Object System.Collections.Generic.List[object]
            $lastS = $stages[$stages.Count - 1]
            foreach ($sx in $labels) {
                $vals = New-Object System.Collections.Generic.List[object]
                $vals.Add($sx.Label)
                $firstV = $null; $lastV = $null; $finalV = $null; $nV = 0
                foreach ($s in $stages) {
                    $x = $st.Label[$s * $st.L + $sx.Ix]
                    $v = $null
                    if ($x) {
                        if ($kind -eq 'pct') { $v = $x.Pct } else {
                            $prS = $evalApiMap[([string]$s + '|' + $sx.Label)]
                            if ($D.SourceCount -gt 1 -and $prS -and $null -ne $prS.ActualCount -and [long]$prS.ActualCount -eq $x.N) {
                                $v = Get-RestoredPerfTps $prS
                            }
                            if ($null -eq $v) {
                                $win = $evalWinSec[$s]
                                if (-not $win -and $prS -and $null -ne $prS.WinSec -and $prS.WinSec -gt 0) { $win = $prS.WinSec }
                                if ($null -ne $win -and $win -gt 0) { $v = $x.N / [double]$win }
                            }
                        }
                    }
                    if ($null -eq $firstV) { $firstV = $v }
                    if ($null -ne $v) { $lastV = $v; $nV++ }
                    if ($s -eq $lastS) { $finalV = $v }
                    $vals.Add($v)
                }
                if ($kind -eq 'pct') {
                    # 変化率は、値のあるステージが 2 つ以上ある場合だけ（1 つだけでは比べられない）
                    $ch = $null
                    if ($nV -ge 2 -and $null -ne $firstV -and $firstV -gt 0 -and $null -ne $lastV) { $ch = $lastV / $firstV }
                    if ($null -ne $ch -and [Math]::Round($ch, 12) -ge 1.5) { $ch = Cv $ch 'w' }
                    $vals.Add($ch)
                } else {
                    $ratio = $null
                    $pr0 = $evalApiMap[([string]$lastS + '|' + $sx.Label)]
                    if ($pr0 -and $null -ne $pr0.TargetTps -and $pr0.TargetTps -gt 0) {
                        $useV = if ($null -ne $finalV) { $finalV } elseif ($null -ne $pr0.ActualTps) { [double]$pr0.ActualTps } else { $null }
                        if ($null -ne $useV) { $ratio = $useV / $pr0.TargetTps }
                    }
                    if ($null -ne $ratio -and [Math]::Round([Math]::Abs($ratio - 1) * 100.0, 12) -gt $Rep.Tol -and $pr0.Judge -eq 'NG') { $ratio = Cv $ratio 'wb' }
                    $vals.Add($ratio)
                }
                $rows.Add($vals.ToArray())
            }
            $tb = Write-Table $sh $r 2 $cols $rows
            $r = $tb.NextRow
        }
    }
    # ---- 区間別（JTL）
    $r = H2 $sh $r '区間別の結果（JTL の STAGE_NO・PHASE 列から集計）' $last
    Add-Toc $sh '区間別の集計'
    $rows = New-Object System.Collections.Generic.List[object]
    $keys = @($st.Phase.Keys | Sort-Object)
    foreach ($k in $keys) {
        $x = $st.Phase[$k]
        $s = [int][Math]::Floor($k / 8)
        $ph = $script:PhaseNames[$k % 8]
        $win = $null; $ws = ''; $we = ''
        if ($Rep.Windows) { foreach ($w in $Rep.Windows) { if ($w.Stage -eq $s -and $w.Phase -eq $ph) { $win = $w.Sec; $ws = $w.Start; $we = $w.End } } }
        $tps = $null
        # 区間時刻表が無いときは、全体のスループットと同じく「最後の終了 − 最初の開始」で割る
        if ($null -ne $win -and $win -gt 0) { $tps = $x.N / [double]$win } elseif ($x.LastEnd -gt $x.FirstTs) { $tps = $x.N / (($x.LastEnd - $x.FirstTs) / 1000.0) }
        $phJa = $ph
        if ($script:PhaseJa.ContainsKey($ph)) { $phJa = $script:PhaseJa[$ph] }
        if (-not $ph) { $phJa = '（区間なし）' }
        $er = $x.Err
        if ($x.Err -gt 0) { $er = Cv $x.Err 'w' }
        $rows.Add(@($s, $phJa, $ws, $we, $win, $x.N, $tps, $er, ($x.Err / [double]$x.N), $x.Avg, $x.P90, $x.P95, $x.P99, $x.Max))
    }
    $tb = Write-Table $sh $r 2 @((Col 'ステージ' 'int' 'c'), (Col '区間' '' 'c' 1 $true), (Col '開始' '' 'c' 1 $true), (Col '終了' '' 'c' 1 $true), (Col '秒' 'int'), (Col '件数' 'int'), (Col '件/秒' 'd2'),
        (Col 'エラー' 'int'), (Col 'エラー率' 'pct'), (Col '平均(ms)' 'd1'), (Col '90%tile(ms)' 'd1'), (Col '95%tile(ms)' 'd1'), (Col '99%tile(ms)' 'd1'), (Col '最大(ms)' 'int')) $rows
}

# ============================================================================= レポート: 1分値推移（perf 構成）
function Get-MinuteCount([string]$value) {
    $count = 0L
    if ([long]::TryParse($value, [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$count) -and $count -ge 0) { return $count }
    return $null
}
function Build-PerfMinutely($book, $Rep) {
    $sh = New-Sheet $book '1分値推移'
    $mm = $Rep.Minutely
    $head = @($mm.Header | ForEach-Object { $_.Trim() })
    $nCol = $head.Length
    $last = [Math]::Max(16, $nCol + 1)
    $r = Sheet-Header $sh '1 分ごとの送信件数（perf_minutely）' $Rep.TitleLine '試験の開始時刻（T0）から 1 分ごとの API 別の送信件数です（送信を始めた時刻で数えます）。評価区間の 1 分値が目標の件数に対して安定しているか、急な落ち込み（応答の停止・エラー）がないかを確認します。区間は各 1 分の中間の時刻が属する区間です。' $last
    $ja = @{ 'MINUTE_NO' = '分'; 'MINUTE_START' = '開始時刻'; 'STAGE_NO' = 'ステージ'; 'PHASE' = '区間'; 'SUB_M' = '計測 計'; 'SUB_B' = '背景 計'; 'TOTAL' = '総合計' }
    $colName = New-Object System.Collections.Generic.List[string]
    $cols = New-Object System.Collections.Generic.List[object]
    foreach ($hn in $head) {
        $nm = $hn
        # 出力項目一覧での項目名: API の番号の列（API01 など）・背景負荷のグループ別の計は、列名が試験で変わるためまとめて扱う
        $ik = ''
        if ($ja.ContainsKey($hn)) { $nm = $ja[$hn] } elseif ($hn.StartsWith('SUB_B_')) { $nm = '背景 ' + $hn.Substring(6); $ik = '背景負荷のグループ別の計の列' } else { $ik = 'API ごとの列' }
        $colName.Add($nm)
        if ($hn -eq 'MINUTE_START' -or $hn -eq 'PHASE') { $cols.Add((Col $nm '' 'c')) } else { $cols.Add((Col $nm 'int' '' 1 $false $ik)) }
    }
    $widths = New-Object System.Collections.Generic.List[double]
    foreach ($hn in $head) { if ($hn -eq 'MINUTE_START') { $widths.Add(10) } elseif ($hn -eq 'PHASE') { $widths.Add(19) } else { $widths.Add(8.5) } }
    SetWs $sh 2 $widths
    # 各 1 分の開始時刻（すべて同じ日なら 時:分:秒、日をまたぐ場合は 月/日 時:分）
    $times = New-Object System.Collections.Generic.List[object]
    foreach ($rec in $mm.Rows) {
        $dt = [datetime]::MinValue
        if ($rec.Length -gt 1 -and [datetime]::TryParseExact(([string]$rec[1]).Trim(), 'yyyy/MM/dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) { $times.Add($dt) } else { $times.Add($null) }
    }
    $multi = $false
    $d0 = $null
    foreach ($t2 in $times) { if ($null -ne $t2) { if ($null -eq $d0) { $d0 = $t2.Date } elseif ($t2.Date -ne $d0) { $multi = $true } } }
    $chartTop = $r
    $r = $chartTop + 18
    $r = H2 $sh $r '1 分ごとの送信件数（件/分）' $last
    $rows = New-Object System.Collections.Generic.List[object]
    $cats = New-Object System.Collections.Generic.List[string]
    $series = @{}
    foreach ($hn in $head) { $series[$hn] = New-Object System.Collections.Generic.List[object] }
    for ($i = 0; $i -lt $mm.Rows.Count; $i++) {
        $rec = $mm.Rows[$i]
        $vals = New-Object System.Collections.Generic.List[object]
        for ($k = 0; $k -lt $nCol; $k++) {
            $hn = $head[$k]
            $raw = ''
            if ($k -lt $rec.Length) { $raw = [string]$rec[$k] }
            if ($hn -eq 'MINUTE_START') {
                $tx = $raw
                if ($null -ne $times[$i]) { if ($multi) { $tx = $times[$i].ToString('MM/dd HH:mm', $script:Inv) } else { $tx = $times[$i].ToString('HH:mm:ss', $script:Inv) } }
                $vals.Add($tx)
                $cats.Add($tx)
            } elseif ($hn -eq 'PHASE') {
                # 区間は、ほかのシートと同じ表記（評価区間（EVAL）など）にそろえる
                $pj = $raw.Trim()
                if ($script:PhaseJa.ContainsKey($pj)) { $pj = $script:PhaseJa[$pj] }
                $vals.Add($pj)
            } elseif ($k -ge 4) { $vals.Add((Get-MinuteCount $raw)) }
            else { $vals.Add((ParseD $raw)) }
            $series[$hn].Add($vals[$vals.Count - 1])
        }
        $rows.Add($vals.ToArray())
    }
    $tb = Write-Table $sh $r 2 $cols $rows
    $fr = $tb.FirstRow
    $lr = $tb.FirstRow + $rows.Count - 1
    $ixStart = [Array]::IndexOf($head, 'MINUTE_START')
    if ($rows.Count -gt 0 -and $ixStart -ge 0) {
        $catRef = ARef $sh $fr (2 + $ixStart) $lr (2 + $ixStart)
        $ser = New-Object System.Collections.Generic.List[object]
        $colors = @{ 'TOTAL' = $script:CAccent; 'SUB_M' = '7D8AA3'; 'SUB_B' = 'A6A6A6' }
        foreach ($key in @('TOTAL', 'SUB_M', 'SUB_B')) {
            $ix = [Array]::IndexOf($head, $key)
            if ($ix -lt 0) { continue }
            $ser.Add(@{ Name = $colName[$ix]; NameRef = (ARef $sh $tb.HeaderRow (2 + $ix) $tb.HeaderRow (2 + $ix)); Ref = (ARef $sh $fr (2 + $ix) $lr (2 + $ix)); Values = $series[$key].ToArray(); Color = $colors[$key]; Width = 22225 })
        }
        if ($ser.Count -gt 0) {
            Add-Chart $sh 2 $chartTop ([Math]::Min($last, 14)) ($chartTop + 17) @{ Type = 'line'; Title = '1 分ごとの送信件数（件/分）'; CatRef = $catRef; Cats = $cats.ToArray(); YFmt = '#,##0'; Series = $ser.ToArray() }
        }
    }
    if ($sh.Charts.Count -gt 0) { Add-Toc $sh '1 分ごとの API 別の送信件数（グラフ）' } else { Add-Toc $sh '1 分ごとの API 別の送信件数' }
    $r = $tb.NextRow
    # ---- 評価区間の 1 分値の安定性（ステージごと。評価区間の内側に収まる 1 分だけ）
    $r = H2 $sh $r '評価区間の 1 分値の安定性（ステージ・API 別。評価区間の内側に収まる 1 分だけを対象）' $last
    $evalW = New-Object System.Collections.Generic.List[object]
    if ($Rep.Windows) { foreach ($w in $Rep.Windows) { if ($w.Phase -eq 'EVAL') { $evalW.Add($w) } } }
    if ($evalW.Count -eq 0) { [void](Note $sh $r '区間時刻表（perf_windows）が無いため、評価区間の 1 分値の安定性は計算していません。' $last); return }
    Add-Toc $sh '評価区間の 1 分値の安定性'
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($w in $evalW) {
        $full = New-Object System.Collections.Generic.List[int]
        # MINUTE_START と perf_windows の START / END はどちらも JMeter 実行ホストのローカル時刻で出力されるため、
        # タイムゾーンが異なる端末（UTC サーバ → JST Windows 等）でもずれないよう、同じ文字列時刻どうしで比較する
        $wsDt = [datetime]::MinValue; $weDt = [datetime]::MinValue
        $hasWinDt = ([datetime]::TryParseExact([string]$w.Start, 'yyyy/MM/dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$wsDt) -and
            [datetime]::TryParseExact([string]$w.End, 'yyyy/MM/dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$weDt))
        for ($i = 0; $i -lt $mm.Rows.Count; $i++) {
            if ($null -eq $times[$i]) { continue }
            if ($hasWinDt) {
                if ($times[$i] -ge $wsDt -and $times[$i].AddMinutes(1) -le $weDt) { $full.Add($i) }
            } elseif ($null -ne $w.StartMs -and $null -ne $w.EndMs) {
                $t1 = ToEpoch $times[$i]
                if ($t1 -ge $w.StartMs - 999 -and ($t1 + 60000) -le $w.EndMs + 999) { $full.Add($i) }
            }
        }
        for ($k = 4; $k -lt $nCol; $k++) {
            $hn = $head[$k]
            $vals = New-Object System.Collections.Generic.List[double]
            foreach ($i in $full) { if ($k -lt $mm.Rows[$i].Length) { $v = Get-MinuteCount ([string]$mm.Rows[$i][$k]); if ($null -ne $v) { $vals.Add([double]$v) } } }
            $tgt = $null
            foreach ($pr in $Rep.PerfRows) {
                if ($pr.Phase -eq 'EVAL' -and $pr.Stage -eq $w.Stage -and $pr.ApiId -eq $hn) {
                    $tgt = $pr.PmTarget
                    if ($null -eq $tgt -and $null -ne $pr.TargetTps) { $tgt = $pr.TargetTps * 60 }
                }
            }
            if ($vals.Count -eq 0) { $rows.Add(@(('S' + $w.Stage), $colName[$k], (Get-ApiLabel $Rep $hn), 0, $tgt, $null, $null, $null, $null, $null)); continue }
            $arr = $vals.ToArray()
            $avg = [System.Linq.Enumerable]::Average([double[]]$arr)
            $sq = 0.0
            foreach ($v in $arr) { $sq += ($v - $avg) * ($v - $avg) }
            $sd = [Math]::Sqrt($sq / $arr.Length)
            $cv = $null
            if ($avg -gt 0) { $cv = $sd / $avg }
            $cvv = $cv
            if ($null -ne $cv -and [Math]::Round($cv, 12) -gt 0.1 -and $avg -ge 60) { $cvv = Cv $cv 'w' }
            $rows.Add(@(('S' + $w.Stage), $colName[$k], (Get-ApiLabel $Rep $hn), $arr.Length, $tgt, $avg, [System.Linq.Enumerable]::Min([double[]]$arr), [System.Linq.Enumerable]::Max([double[]]$arr), $sd, $cvv))
        }
    }
    $tb = Write-Table $sh $r 2 @((Col 'ステージ' '' 'c'), (Col '列' '' 'c'), (Col 'API（ラベル）・集計' '' '' 5 $true), (Col '対象の分数' 'int'), (Col '目標(件/分)' 'd1'), (Col '平均(件/分)' 'd1'),
        (Col '最小(件/分)' 'int'), (Col '最大(件/分)' 'int'), (Col '標準偏差' 'd1'), (Col '変動係数' 'pct1')) $rows
    [void](Note $sh ($tb.NextRow - 1) '変動係数 = 標準偏差 ÷ 平均（1 分値のばらつきの大きさ）。送信量が一定に保たれていれば小さくなります（1 分 60 件以上で 10% を超えると警告色）。対象の分数が 0 の場合は、評価区間が短く 1 分の区切りが区間の内側に収まらなかったことを示します。ステージの S1・S2… は、ステージ（負荷倍率の段階）の番号です。' $last)
}
# API の番号（APIxx）・小計の ID（SUB_M・SUB_B・TOTAL など）→ 表示用の名前
function Get-ApiLabel($Rep, [string]$id) {
    switch -Regex ($id) {
        '^SUB_M$' { return '【小計】計測 API' }
        '^SUB_B$' { return '【小計】背景負荷 合計' }
        '^SUB_B_(.+)$' { return ('【小計】背景負荷 ' + $Matches[1]) }
        '^TOTAL$' { return '【総合計】全 API' }
    }
    foreach ($s in $Rep.A.Labels) { if ($s.Api -eq $id) { return $s.Label } }
    if ($Rep.Plan) { foreach ($pa in $Rep.Plan.Apis) { if ($pa.Label.StartsWith($id + '_')) { return $pa.Label } } }
    return $id
}

# ============================================================================= レポート: 試験情報
function Build-InfoSheet($book, $Rep) {
    $sh = New-Sheet $book '試験情報'
    $last = 17
    # 見出し・説明文・目次には、この結果フォルダにあって実際に出力する内容だけを挙げる
    # （実行時のプロパティは jmeter.log がある場合、実行計画・区間時刻表・区間別レポートのコマンドは perf 構成のファイルがある場合だけ）
    $hasMerged = [bool]($Rep.MergedSources -and $Rep.MergedSources.Count -gt 0)
    $hasProps = [bool]($Rep.Log -and $Rep.Log.Props.Count -gt 0)
    $hasPropFiles = [bool]($Rep.Log -and $Rep.Log.PropFiles.Count -gt 0)
    $hasWin = [bool]($Rep.Windows -and $Rep.Windows.Count -gt 0)
    $hasPlan = [bool]$Rep.Plan
    $cmdLines = New-Object System.Collections.Generic.List[string]
    if ($Rep.Cmds) { foreach ($line in $Rep.Cmds) { if ($line -and $line.Trim().Length -gt 0 -and $cmdLines.Count -lt 120) { $cmdLines.Add($line) } } }
    $title = '試験情報（入力ファイル・データの照合・判定基準'
    if ($hasProps -or $hasPropFiles -or $hasWin -or $hasPlan) { $title += '・実行条件' }
    $parts = New-Object System.Collections.Generic.List[string]
    if ($hasMerged) { $parts.Add('統合元の ZIP 一覧') }
    $parts.Add('このレポートの作成に使ったファイル'); $parts.Add('ファイル間の件数の照合結果'); $parts.Add('判定の基準')
    if ($hasProps) { $parts.Add('実行時のプロパティ') } elseif ($hasPropFiles) { $parts.Add('読み込んだプロパティファイル') }
    if ($hasPlan -and $hasWin) { $parts.Add('perf 構成の実行計画・区間時刻表') } elseif ($hasPlan) { $parts.Add('perf 構成の実行計画') } elseif ($hasWin) { $parts.Add('perf 構成の区間時刻表') }
    $r = Sheet-Header $sh ($title + '）') $Rep.TitleLine (($parts -join '、') + 'をまとめたものです。') $last
    for ($c = 2; $c -le $last; $c++) { SetW $sh $c 9.5 }
    if ($hasMerged) {
        $r = H2 $sh $r 'マージ元 ZIP 一覧' $last
        Add-Toc $sh 'マージ元 ZIP 一覧'
        $mRows = New-Object System.Collections.Generic.List[object]
        $mno = 1
        foreach ($ms in $Rep.MergedSources) {
            $erV = $ms.ErrCount
            if ($ms.ErrCount -gt 0) { $erV = Cv $ms.ErrCount 'w' }
            $mRows.Add(@($mno, $ms.FileName, $ms.RunId, $ms.TargetSummary, $ms.SampleCount, $erV, ($ms.ZipSize / 1024.0), $ms.ZipTime, $ms.ZipPath))
            $mno++
        }
        $tbM = Write-Table $sh $r 2 @((Col 'No' 'int' 'c'), (Col 'ZIP ファイル' '' '' 3 $true), (Col 'RUN ID' '' '' 2 $true), (Col '送信対象' '' '' 3 $true), (Col '件数' 'int'), (Col 'エラー' 'int'), (Col 'サイズ(KB)' 'd1'), (Col '更新日時' 'dt' 'c' 2), (Col 'ZIP パス' '' '' 2 $true)) $mRows
        $r = $tbM.NextRow
    }
    $r = H2 $sh $r '入力ファイル' $last
    Add-Toc $sh '入力ファイル'; Add-Toc $sh 'データの照合'; Add-Toc $sh 'このレポートの判定基準'
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($f in $Rep.Inp.Files) {
        $use = $f.Use
        if ($use -notlike '使用*' -and $use -notlike '参考*') { $use = Cv $use '' }
        $rows.Add(@($f.Kind, $f.Name, ($f.Size / 1024.0), $f.Time, $use, $f.Rows))
    }
    $tb = Write-Table $sh $r 2 @((Col '種類' '' '' 3 $true), (Col 'ファイル' '' '' 4 $true), (Col 'サイズ(KB)' 'd1'), (Col '更新日時' 'dt' 'c' 2), (Col '使い方' '' '' 4 $true), (Col '件数・行数' '' 'r' 2)) $rows
    $r = $tb.NextRow
    if ($hasMerged) {
        $r = Note $sh ($r - 1) ('マージ元 ZIP 数: ' + $Rep.MergedSources.Count + ' 件（各 ZIP 内の結果ファイルを統合して集計しています）') $last
    } else {
        $r = Note $sh ($r - 1) ('結果フォルダ: ' + $Rep.Inp.Dir) $last
    }
    $r++
    $r = H2 $sh $r 'データの照合（JTL とほかの出力ファイルの件数）' $last
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($c in $Rep.Checks) { $rows.Add(@($c.Item, $c.A, $c.B, (JudgeCv $c.Result), $c.Note)) }
    if ($rows.Count -eq 0) {
        # 照合に使えるファイルは構成で異なる（結果ログは standard 構成、集計 CSV は perf 構成）
        $hint = 'HTML レポートの statistics.json・結果ログ（api_result.log）があると件数を照合します。'
        if ($Rep.IsPerf) { $hint = 'HTML レポートの statistics.json・集計 CSV（perf_summary）があると件数を照合します。' }
        $rows.Add(@('照合できるファイルがありません', '-', '-', '－', $hint))
    }
    $tb = Write-Table $sh $r 2 @((Col '確認項目' '' '' 4 $true), (Col 'JTL' '' 'r' 2), (Col 'ほかのファイル' '' 'r' 2), (Col '結果' '' 'c'), (Col '説明' '' '' 7 $true)) $rows
    $r = $tb.NextRow
    $r = H2 $sh $r 'このレポートの判定基準' $last
    $o = $Rep.Opt
    $apSrc = $Rep.ApdexSource
    $rows = New-Object System.Collections.Generic.List[object]
    $rows.Add(@('エラー率の基準', ('≦ ' + $o.ErrLimit + '%（全体または API ごとに超えると不合格。0 件でなければ要確認）'), '-ErrorRateLimit 1.0'))
    $rows.Add(@('判定に使う応答時間のパーセンタイル', ([string]$o.Pct + '%tile'), '-Percentile 90（50 / 90 / 95 / 99）'))
    $rows.Add(@('応答時間の基準', ('≦ ' + (Format-Limit $o.RtLimit) + ' ms（API ごと。超えると不合格、基準の 80% を超えると注意）'), '-ResponseTimeLimit 3000'))
    $rows.Add(@('Apdex のしきい値', ('満足 ' + $Rep.D.ApdexT + ' ms 以下・許容 ' + $Rep.D.ApdexF + ' ms 以下（' + $apSrc + '）。全体の Apdex が 0.70 未満で警告、0.85 未満で注意'), '-ApdexSatisfied / -ApdexTolerated'))
    $isAuto = '（自動）'
    if ($o.Interval -gt 0) { $isAuto = '（指定）' }
    $rows.Add(@('時系列の集計の間隔', ([string]$Rep.A.BucketSec + ' 秒' + $isAuto), '-Interval 秒'))
    if ($Rep.IsPerf) { $rows.Add(@('送信量の許容誤差（perf 構成）', ('±' + $Rep.Tol + '%（perf_summary の判定。目標件数 20 件未満は参考）'), '実行時の -JTOLERANCE_PCT')) }
    $rows.Add(@('前半・後半の比較（安定性）', '平均応答時間が 20% 以上（かつ 30 ms 以上）増えると警告', '（固定）'))
    $rows.Add(@('ばらつき・突出', '99%tile ÷ 中央値 ≧ 5 倍、最大 ≧ 90%tile × 10 で注意（30 件以上の API）', '（固定）'))
    $slowRule = '自動: API ごとに、応答時間が中央値の 2 倍以上 かつ 中央値 + 200 ms 以上'
    if ([int]$o.SlowMs -gt 0) { $slowRule = '指定: 応答時間が ' + (N0 $o.SlowMs) + ' ms 以上（すべての API）' }
    $rows.Add(@('遅延サンプル（周期・スパイク分析）', $slowRule, '-SlowThreshold ms（0 = 自動）'))
    $rows.Add(@('スパイク（周期・スパイク分析）', '遅延サンプルが 3 件以上・その秒に開始したリクエストの 10% 以上で、偶然では起きにくい件数（λ + 4√λ + 1 件以上。λ = スパイク以外の時間の遅延の割合 × その秒の件数）の 1 秒の連なり（間の 1 秒の空きまでは同じスパイク）。3 回以上で注意', '（固定）'))
    $rows.Add(@('パーセンタイルの算出方法', '全件を小さい順に並べ、位置 = p ×（件数 + 1）÷ 100 の前後の値を直線補間（JMeter の HTML レポートと同じ方法・全件で計算）', '（固定）'))
    $tb = Write-Table $sh $r 2 @((Col '項目' '' '' 4 $true), (Col '値' '' '' 8 $true), (Col '変更方法' '' '' 4 $true)) $rows
    $r = $tb.NextRow
    if ($hasProps) {
        $r = H2 $sh $r '実行時のプロパティ（-J で指定した値。jmeter.log の Setting JMeter property）' $last
        Add-Toc $sh '実行時のプロパティ'
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($k in $Rep.Log.Props.Keys) { $rows.Add(@($k, [string]$Rep.Log.Props[$k])) }
        $tb = Write-Table $sh $r 2 @((Col '名前' '' '' 4 $true), (Col '値' '' '' 12 $true)) $rows
        $r = $tb.NextRow
    }
    if ($hasPropFiles) {
        $r = H2 $sh $r '読み込んだプロパティファイル（-q）' $last
        Add-Toc $sh '読み込んだプロパティファイル'
        Add-Item $sh '文章' 'プロパティファイルのパス' '' $r 2
        foreach ($p in $Rep.Log.PropFiles) { SetM $sh $r 2 $r $last $p 'td.wrap'; $r++ }
        $r++
    }
    if ($hasWin) {
        $r = H2 $sh $r '区間時刻表（perf_windows）' $last
        Add-Toc $sh '区間時刻表'
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($w in $Rep.Windows) {
            $ph = $w.Phase
            if ($script:PhaseJa.ContainsKey($ph)) { $ph = $script:PhaseJa[$ph] }
            $rows.Add(@($w.Stage, $ph, ((N2 $w.Fm0) + ' → ' + (N2 $w.Fm1)), ((N2 $w.Fb0) + ' → ' + (N2 $w.Fb1)), $w.Start, $w.End, $w.Sec))
        }
        $tb = Write-Table $sh $r 2 @((Col 'ステージ' 'int' 'c'), (Col '区間' '' 'c' 3), (Col '計測の負荷倍率' '' 'c' 2), (Col '背景の負荷倍率' '' 'c' 2), (Col '開始' '' 'c' 3), (Col '終了' '' 'c' 3), (Col '秒' 'int' '' 2)) $rows
        $r = $tb.NextRow
    }
    if ($hasPlan) {
        $pl = $Rep.Plan
        $r = H2 $sh $r '実行計画（perf_plan）' $last
        Add-Toc $sh '実行計画'
        KV $sh $r 2 5 6 $last 'パターン' ($pl.Pattern); $r++
        KV $sh $r 2 5 6 $last '負荷倍率（段階）' ($pl.Factors); $r++
        if ($null -ne $pl.Ramp) { KV $sh $r 2 5 6 $last '時間の設定' ('Ramp-Up ' + $pl.Ramp + ' 秒 ／ 段階間の Ramp-Up ' + $pl.StepRamp + ' 秒 ／ 各段階の定常 ' + $pl.Hold + ' 秒（うち安定待ち ' + $pl.Settle + ' 秒）'); $r++ }
        if ($null -ne $pl.TotalSec) { KV $sh $r 2 5 6 $last '総実行時間' ([string]$pl.TotalSec + ' 秒（' + (Hms $pl.TotalSec) + '）'); $r++ }
        KV $sh $r 2 5 6 $last '計測 API の呼び出し方 ／ 背景負荷の倍率' ($pl.MeasMode + ' ／ ' + $pl.BgMode); $r++
        $r++
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($pa in $pl.Apis) { $rows.Add(@($pa.Label, $pa.Cat, $pa.Cont, $pa.Tps, $pa.RatePh, $pa.MaxTps, $pa.ThreadText, $pa.Mode, $pa.IntervalSec)) }
        $tb = Write-Table $sh $r 2 @((Col 'API（ラベル）' '' '' 5 $true), (Col '区分' '' 'c'), (Col 'グループ' '' 'c'), (Col '100%時(件/秒)' 'd4'), (Col '100%時(件/時)' 'int'), (Col '最大倍率時(件/秒)' 'd4' '' 2),
            (Col 'スレッド数' '' 'c' 2 $true), (Col '算出' '' 'c'), (Col '1スレッドの送信間隔(秒)' 'd2' '' 2)) $rows
        $r = $tb.NextRow
        [void](Note $sh ($r - 1) 'スレッド数 = 件/秒 × 最大の負荷倍率 × 設計応答時間（DESIGN_RT_SEC_M / _B）× 安全係数（THREAD_SAFETY）。1 スレッドの送信間隔より応答時間が長くなると、目標の件数を送れなくなります。' $last)
        $r++
    }
    if ($cmdLines.Count -gt 0) {
        $r = H2 $sh $r '区間別の HTML レポートを作るコマンド（perf_report_cmds）' $last
        Add-Toc $sh '区間別の HTML レポートを作るコマンド'
        Add-Item $sh '文章' 'コマンドの行' '' $r 2
        foreach ($line in $cmdLines) {
            $st2 = 'n.s9.wrap'
            if ($line.StartsWith('#')) { $st2 = 'n.s9.nv.wrap' }
            SetM $sh $r 2 $r $last $line $st2
            $r++
        }
    }
}

# ============================================================================= レポートの作成（メイン）
function Test-XmlFile([string]$path) {
    $sr = New-Object System.IO.StreamReader($path)
    try { $h0 = Read-FirstContentLine $sr } finally { $sr.Dispose() }
    return [bool]($h0 -and $h0.TrimStart().StartsWith('<'))
}
# プロパティファイル（名前=値）を読む（# ! で始まる行は読み飛ばす）
function Read-PropFile([string]$path) {
    $h = @{}
    try {
        foreach ($line in (Read-AllText $path).Split([char]10)) {
            $t2 = $line.Trim()
            if ($t2.Length -eq 0 -or $t2.StartsWith('#') -or $t2.StartsWith('!')) { continue }
            $p = $t2.IndexOf('=')
            if ($p -gt 0) { $h[$t2.Substring(0, $p).Trim()] = $t2.Substring($p + 1).Trim() }
        }
    } catch { }
    return $h
}
# レポート作成の本体: 入力の判別 → 読み込み → 分析 → 各シートの作成 → xlsx（と Base64）の出力
function Invoke-Report([string]$TargetInput = $InputPath, [string]$TargetOut = $OutFile) {
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $inp = Find-Inputs $TargetInput
    Write-Info ('結果フォルダ: ' + $inp.Dir)
    # ---- jmeter.log（Apdex のしきい値などを先に読む）
    $log = $null
    if ($inp.Log) {
        try { $log = Read-JMeterLog $inp.Log; Write-Info ('JMeter ログ: ' + [System.IO.Path]::GetFileName($inp.Log) + '（' + (N0 $log.Lines) + ' 行）') }
        catch { Write-Warn ('jmeter.log を読み込めません: ' + $_.Exception.Message) }
    }
    $props = @{}
    if ($log) {
        $sep = [System.IO.Path]::DirectorySeparatorChar
        foreach ($pf in $log.PropFiles) {
            $pfLeaf = [System.IO.Path]::GetFileName($pf.Replace('\', $sep).Replace('/', $sep))
            $cands = @($pf, (Join-Path $inp.Dir $pfLeaf), (Join-Path (Join-Path $inp.Dir ('..' + $sep + '..' + $sep + 'props')) $pfLeaf))
            foreach ($cf in $cands) { if (Test-Path -LiteralPath $cf -PathType Leaf) { $h = Read-PropFile $cf; foreach ($k in $h.Keys) { $props[$k] = $h[$k] }; break } }
        }
        foreach ($k in $log.Props.Keys) { $props[[string]$k] = [string]$log.Props[$k] }
    }
    $apT = 500; $apF = 1500; $apSrc = 'JMeter の既定値'
    $x = 0
    if ($props.ContainsKey('jmeter.reportgenerator.apdex_satisfied_threshold') -and [int]::TryParse($props['jmeter.reportgenerator.apdex_satisfied_threshold'], [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$x) -and $x -gt 0) { $apT = $x; $apSrc = 'プロパティの値' }
    if ($props.ContainsKey('jmeter.reportgenerator.apdex_tolerated_threshold') -and [int]::TryParse($props['jmeter.reportgenerator.apdex_tolerated_threshold'], [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$x) -and $x -gt 0) { $apF = $x; $apSrc = 'プロパティの値' }
    if ($ApdexSatisfied -gt 0) { $apT = $ApdexSatisfied; $apSrc = 'パラメータで指定' }
    if ($ApdexTolerated -gt 0) { $apF = $ApdexTolerated; $apSrc = 'パラメータで指定' }
    if ($apF -lt $apT) { $apF = [long]$apT * 3 }
    # ---- perf 構成のファイル
    $plan = $null; $windows = $null; $summary = $null; $minutely = $null; $cmds = $null
    if ($inp.Plan) { try { $plan = Read-PerfPlan $inp.Plan } catch { Write-Warn ('perf_plan を読み込めません: ' + $_.Exception.Message) } }
    if ($inp.Windows) { try { $windows = Get-PerfWindows (ConvertTo-Records (Read-CsvRows $inp.Windows)) } catch { Write-Warn ('perf_windows を読み込めません: ' + $_.Exception.Message) } }
    if ($inp.Summary) { try { $summary = Get-PerfRows (ConvertTo-Records (Read-CsvRows $inp.Summary)) $plan } catch { Write-Warn ('perf_summary を読み込めません: ' + $_.Exception.Message) } }
    if ($inp.Minutely) {
        try { $mr = Read-CsvRows $inp.Minutely; if ($mr.Count -gt 0) { $minutely = @{ Header = $mr[0]; Rows = $mr.GetRange(1, $mr.Count - 1) } } }
        catch { Write-Warn ('perf_minutely を読み込めません: ' + $_.Exception.Message) }
    }
    if ($inp.Cmds) { try { $cmds = (Read-AllText $inp.Cmds).Replace("`r", '').Split([char]10) } catch { } }
    # ---- JTL（無い場合は結果ログ）
    $D = New-Data
    $D.ApdexT = $apT
    $D.ApdexF = $apF
    $apiLog = $null
    $errXml = $null
    $t1 = [System.Diagnostics.Stopwatch]::StartNew()
    if ($inp.Jtl) {
        $D.Source = [System.IO.Path]::GetFileName($inp.Jtl)
        Write-Info ('JTL を読み込みます: ' + $inp.Jtl + '（' + (N1 ((Get-Item -LiteralPath $inp.Jtl).Length / 1048576)) + ' MB）')
        if (Test-XmlFile $inp.Jtl) { [void](Read-SampleXml $inp.Jtl $D 0) } else { Read-JtlCsv $inp.Jtl $D }
    } elseif ($inp.ApiLog) {
        Write-Warn 'JTL が見つからないため、結果ログ（api_result.log）から集計します（Latency・Connect・スレッド数はありません）。'
        $D.Source = 'api_result.log'
        $apiLog = Read-ApiResultLog $inp.ApiLog $D 50
    } else {
        throw (New-ToolError ('JTL（*.jtl）が見つかりません: ' + $inp.Dir + '（JMeter の -l で出力した結果ファイルのあるフォルダ、または JTL ファイルを -i で指定してください）'))
    }
    foreach ($f in $inp.Files) { if ($f.Path -eq $inp.Jtl) { $f.Rows = (N0 $D.N) + ' 件' } }
    Write-Info ([string]::Format($script:Inv, '集計対象: {0:N0} 件・{1} API（読み込み {2:N1} 秒）', $D.N, $D.Labels.Count, $t1.Elapsed.TotalSeconds))
    if ($D.Bad -gt 0) { Write-Warn ('読み込めない行が ' + $D.Bad + ' 行ありました（集計から除外）') }
    # ---- エラーの詳細（error_detail.xml → 無ければ結果ログ）
    $errDetails = $null
    if ($inp.ErrXml) {
        try {
            $errXml = Read-SampleXml $inp.ErrXml $null 50
            $errDetails = @{ Source = 'error_detail.xml'; Items = $errXml.Details }
            foreach ($f in $inp.Files) { if ($f.Path -eq $inp.ErrXml) { $f.Rows = (N0 $errXml.Count) + ' 件' } }
        } catch { Write-Warn ('error_detail.xml を読み込めません: ' + $_.Exception.Message) }
    }
    if ($inp.ApiLog -and -not $apiLog) {
        try { $apiLog = Read-ApiResultLog $inp.ApiLog $null 50 } catch { Write-Warn ('api_result.log を読み込めません: ' + $_.Exception.Message) }
    }
    if ($apiLog) {
        foreach ($f in $inp.Files) { if ($f.Path -eq $inp.ApiLog) { $f.Rows = (N0 $apiLog.Total) + ' 件' } }
        if ((-not $errDetails -or $errDetails.Items.Count -eq 0) -and $apiLog.Details.Count -gt 0) { $errDetails = @{ Source = 'api_result.log'; Items = $apiLog.Details } }
    }
    $stats = $null
    if ($inp.Stats) { try { $stats = Read-Statistics $inp.Stats } catch { Write-Warn ('statistics.json を読み込めません: ' + $_.Exception.Message) } }
    $isPerf = [bool]($D.Has.Perf -or $inp.Summary -or $inp.Plan -or $inp.Windows -or $inp.Minutely)
    return (Complete-ReportBook @{
        Inp = $inp; D = $D; Log = $log; Props = $props; ApdexSource = $apSrc
        Plan = $plan; Windows = $windows; Summary = $summary; Minutely = $minutely; Cmds = $cmds
        ErrDetails = $errDetails; ApiLog = $apiLog; Stats = $stats; IsPerf = $isPerf
        TargetOut = $TargetOut; Stopwatch = $sw; MergedSources = $null; DefaultOutDir = $inp.Dir
        DefaultOutBase = ''
    })
}

# レポート分析・照合・シート作成・出力の共通本体（通常出力と複数 ZIP マージ出力で共通フォーマットを保証する）
function Complete-ReportBook($ctx) {
    $sw = $ctx.Stopwatch
    $inp = $ctx.Inp; $D = $ctx.D; $log = $ctx.Log; $props = $ctx.Props; $apSrc = $ctx.ApdexSource
    $plan = $ctx.Plan; $windows = $ctx.Windows; $summary = $ctx.Summary; $minutely = $ctx.Minutely; $cmds = $ctx.Cmds
    $errDetails = $ctx.ErrDetails; $apiLog = $ctx.ApiLog; $stats = $ctx.Stats; $isPerf = [bool]$ctx.IsPerf
    $mergedSources = $ctx.MergedSources
    $hasMerged = [bool]($mergedSources -and $mergedSources.Count -gt 0)
    $t1 = [System.Diagnostics.Stopwatch]::StartNew()
    # ---- 分析
    $evalWindows = New-Object System.Collections.Generic.List[object]
    if ($windows) { foreach ($w in $windows) { if ($w.Phase -eq 'EVAL') { $evalWindows.Add($w) } } }
    # JMeter 側の設定（周期・スパイク分析で、遅延の間隔・時刻と比べる）: 接続の最大再利用時間・summariser の間隔・HTML レポートの時系列の粒度。
    # -q のプロパティファイル（perf 構成は props\*_env.properties）・-J の値。無ければ JMeter 5.6.3 の既定値
    $ttl = 60000.0; $ttlSrc = 'JMeter の既定値'
    if ($props.ContainsKey('httpclient4.time_to_live')) { $pv0 = ParseD $props['httpclient4.time_to_live']; if ($null -ne $pv0) { $ttl = $pv0; $ttlSrc = 'プロパティの値' } }
    $summInt = Get-SummariserInterval $props
    $gran = 60000.0; $granSrc = 'JMeter の既定値'
    if ($props.ContainsKey('jmeter.reportgenerator.overall_granularity')) { $pv0 = ParseD $props['jmeter.reportgenerator.overall_granularity']; if ($null -ne $pv0 -and $pv0 -gt 0) { $gran = $pv0; $granSrc = 'プロパティの値' } }
    $opt = @{ Pct = $Percentile; RtLimit = $ResponseTimeLimit; ErrLimit = $ErrorRateLimit; Interval = $Interval; Plan = $plan; EvalWindows = $evalWindows; IsPerf = $isPerf
        SlowMs = $SlowThreshold; Ttl = $ttl; TtlSrc = $ttlSrc; SummInt = $summInt; Gran = $gran; GranSrc = $granSrc }
    $A = Get-Analysis $D $opt
    Write-Info ([string]::Format($script:Inv, '集計しました（{0:N1} 秒）', $t1.Elapsed.TotalSeconds))
    $tol = 5.0
    if ($props.ContainsKey('TOLERANCE_PCT')) { $tv = ParseD $props['TOLERANCE_PCT']; if ($null -ne $tv -and $tv -ge 0) { $tol = $tv } }
    if ($log) { foreach ($line in $log.Perf) { if ($line -match '許容 ±([0-9.]+)%') { $tv = ParseD $Matches[1]; if ($null -ne $tv -and $tv -ge 0) { $tol = $tv; break } } } }
    $perfRows = New-Object System.Collections.Generic.List[object]
    if ($summary) { $perfRows = $summary } elseif ($isPerf) { $perfRows = Get-PerfRowsFromJtl $A $D $windows $plan $tol }
    $perfNg = @{}
    foreach ($pr in $perfRows) { if ($pr.Phase -eq 'EVAL' -and $pr.RowType -eq 'API' -and $pr.Judge -eq 'NG') { if ($perfNg.ContainsKey($pr.Label)) { $perfNg[$pr.Label] += '・' + $pr.Stage } else { $perfNg[$pr.Label] = 'ステージ' + $pr.Stage } } }
    # ---- データの照合
    $checks = New-Object System.Collections.Generic.List[object]
    if ($stats -and $stats.ContainsKey('Total') -and -not $A.Empty) {
        $st = $stats['Total']
        $res = '一致'
        if ($st.N -ne $A.Total.N) { $res = '差あり' }
        $checks.Add(@{ Item = 'JTL と HTML レポート（statistics.json）の件数'; A = (N0 $A.Total.N); B = (N0 $st.N); Result = $res; Note = 'HTML レポートが同じ JTL から作られていれば一致します。'; Other = 'HTML レポート' })
        $res = '一致'
        if ($st.Err -ne $A.Total.Err) { $res = '差あり' }
        $checks.Add(@{ Item = 'JTL と HTML レポートのエラー件数'; A = (N0 $A.Total.Err); B = (N0 $st.Err); Result = $res; Note = ''; Other = 'HTML レポート' })
        $big = @($A.Labels | Where-Object { $_.N -gt 20000 }).Count
        if ($big -gt 0) { $checks.Add(@{ Item = 'HTML レポートのパーセンタイル'; A = '全件で算出'; B = '直近 20,000 件'; Result = '参考'; Note = ('件数が 20,000 件を超える API（' + $big + ' 件）は、HTML レポートのパーセンタイルが直近 20,000 件だけで計算されるため、本レポートの値と異なります。'); Other = 'HTML レポート' }) }
    }
    if ($apiLog -and -not $D.UsedApiLog -and -not $A.Empty) {
        $res = '一致'
        if ($apiLog.Total -ne $A.Total.N -or $apiLog.Ng -ne $A.Total.Err) { $res = '差あり' }
        $checks.Add(@{ Item = 'JTL と結果ログ（api_result.log）の件数・失敗件数'; A = ((N0 $A.Total.N) + ' / ' + (N0 $A.Total.Err)); B = ((N0 $apiLog.Total) + ' / ' + (N0 $apiLog.Ng)); Result = $res; Note = '結果ログ出力（JSR223 Listener）が記録した件数。'; Other = '結果ログ' })
    }
    if ($summary -and $A.Stage) {
        $evalRows = @($summary | Where-Object { $_.Phase -eq 'EVAL' })
        $totals = @($evalRows | Where-Object { $_.ApiId -eq 'TOTAL' -and $null -ne $_.ActualCount })
        $stages = @($evalRows | ForEach-Object { $_.Stage } | Sort-Object -Unique)
        $totalStages = @($totals | ForEach-Object { $_.Stage } | Sort-Object -Unique)
        # 総合計行の欠損や重複がある場合、欠損分を 0 件と見なすと誤った照合結果になる。
        if ($stages.Count -gt 0 -and $totals.Count -eq $stages.Count -and $totalStages.Count -eq $stages.Count) {
            $jtlEval = 0L
            foreach ($k in $A.Stage.Phase.Keys) { if (($k % 8) -eq 3) { $jtlEval += $A.Stage.Phase[$k].N } }
            $sumEval = 0.0
            foreach ($pr in $totals) { $sumEval += $pr.ActualCount }
            $res = '一致'
            if ($sumEval -ne [double]$jtlEval) { $res = '差あり' }
            $sumDisp = if ([Math]::Floor($sumEval) -ne $sumEval) { $sumEval.ToString('#,##0.###', $script:Inv) } else { N0 $sumEval }
            $checks.Add(@{ Item = 'JTL と集計 CSV（perf_summary）の評価区間の件数'; A = (N0 $jtlEval); B = $sumDisp; Result = $res; Note = 'perf 構成のリスナーが数えた評価区間（EVAL）の件数（総合計）。'; Other = '集計 CSV' })
        }
    }
    if (-not $hasMerged -and $inp.JtlAll -and [System.IO.Path]::GetFileName([string]$inp.Jtl) -eq 'result.jtl' -and
        ((Test-XmlFile $inp.Jtl) -eq (Test-XmlFile $inp.JtlAll))) {
        # 同じ形式（CSV 同士など）の場合だけ比べる（-l を XML にした場合は result_all.jtl だけ CSV になる）
        $s1 = (Get-Item -LiteralPath $inp.Jtl).Length
        $s2 = (Get-Item -LiteralPath $inp.JtlAll).Length
        $res = '一致'
        if ($s1 -ne $s2) { $res = '差あり' }
        $checks.Add(@{ Item = 'result.jtl と result_all.jtl の大きさ（バイト）'; A = (N0 $s1); B = (N0 $s2); Result = $res; Note = '比較対象はファイルサイズです。集計の重複を避けるため result_all.jtl は使用していません。'; Other = 'result_all.jtl' })
    }
    # ---- 問題点・総合判定
    $fctx = @{ Opt = $opt; IsPerf = $isPerf; PerfRows = $perfRows; HasSummary = [bool]$summary; RunId = $inp.RunId; Tol = $tol; Plan = $plan; Log = $log; Checks = $checks; Windows = $windows }
    Get-Findings $A $D $fctx
    $verdict = Get-Verdict $A
    # ---- テストプラン名・概要
    $jmxInfo = $null
    if ($log -and -not $hasMerged) { $jmxInfo = Read-JmxInfo $log.Jmx $inp.Dir }
    elseif ($ctx.JmxInfo) { $jmxInfo = $ctx.JmxInfo }
    $planName = ''
    if ($Title) { $planName = $Title }
    elseif ($jmxInfo) { $planName = $jmxInfo.Name }
    elseif ($log -and $log.Jmx) {
        $rawJmx = if ($hasMerged) { ($log.Jmx -split ' / ')[0].Trim() } else { $log.Jmx }
        $planName = Get-OriginalJmxFileName $rawJmx
    } else { $planName = $inp.RunId }
    if (-not $planName -and $log -and $log.Jmx) { $planName = Get-OriginalJmxFileName $log.Jmx }
    $struct = 'standard 構成（API テスト）'
    if ($isPerf) { $struct = 'perf 構成（性能・キャパシティ試験）' }
    $period = ''
    if (-not $A.Empty) {
        $startDate = FromEpoch $A.Total.First
        $endDate = FromEpoch $A.Total.LastEnd
        $endFormat = if ($startDate.Date -eq $endDate.Date) { 'HH:mm:ss' } else { 'yyyy/MM/dd HH:mm:ss' }
        $period = (DtText $A.Total.First) + ' ～ ' + $endDate.ToString($endFormat, $script:Inv)
    }
    $now = (Get-Date).ToString('yyyy/MM/dd HH:mm', $script:Inv)
    $titleLine = 'テストプラン: ' + $planName + ' ／ ' + $struct + ' ／ RUN ID: ' + $inp.RunId
    if ($period) { $titleLine += ' ／ 実行: ' + $period }
    $titleLine += ' ／ 作成: ' + $now + '（' + $script:ToolName + ' ' + $script:Version + '）'
    $load = '-'
    if ($isPerf -and $plan) { $load = $plan.Pattern + ' ／ 負荷倍率 ' + $plan.Factors }
    elseif ($log) {
        $parts = New-Object System.Collections.Generic.List[string]
        foreach ($pp in @(@('THREADS', 'スレッド ', ''), @('RAMP_UP', 'Ramp-Up ', ' 秒'), @('LOOPS', 'ループ ', ' 回'), @('DURATION', '実行時間 ', ' 秒'))) {
            if ($log.Props.Contains($pp[0])) { $parts.Add($pp[1] + [string]$log.Props[$pp[0]] + $pp[2]) }
        }
        if ($parts.Count -gt 0) { $load = ($parts -join '・') } elseif ($log.ThreadGroups.Count -gt 0) { $load = 'スレッド ' + (($log.ThreadGroups | ForEach-Object { $_.Threads }) -join ' / ') }
    }
    # 接続先: -J の値と -q のプロパティファイルの値（perf 構成は props\*_env.properties）の *HOST
    $target = '-'
    $hosts = New-Object System.Collections.Generic.List[string]
    $hk = New-Object System.Collections.Generic.List[string]
    foreach ($k in $props.Keys) { if ([string]$k -match 'HOST$') { $hk.Add([string]$k) } }
    $hk.Sort([System.StringComparer]::Ordinal)
    foreach ($k in $hk) { $hosts.Add($k + '=' + [string]$props[$k]) }
    if ($hosts.Count -gt 0) { $target = ($hosts | Select-Object -First 4) -join ' ／ ' }
    $ov = New-Object System.Collections.Generic.List[object]
    $ov.Add(@('テストプラン', $planName)); $ov.Add(@('構成', $struct))
    $ov.Add(@('RUN ID', $inp.RunId)); $ov.Add(@('負荷の条件', $load))
    if (-not $A.Empty) {
        $ov.Add(@('開始日時', (DtText $A.Total.First))); $ov.Add(@('終了日時', (DtText $A.Total.LastEnd)))
        $ov.Add(@('実行時間', ((DurJa $A.Total.DurSec) + '（' + (Hms $A.Total.DurSec) + '）')))
        $threadsText = '-'
        if ($D.Has.Threads) {
            $threadsText = N0 $A.MaxThreads
            if ($hasMerged) { $threadsText += '（送信元別の区間最大を合算）' }
        }
        $ov.Add(@('同時に動いた最大スレッド数', $threadsText))
        $ov.Add(@('総リクエスト数', ((N0 $A.Total.N) + ' 件'))); $ov.Add(@('API 数（ラベル数）', ([string]$A.L)))
    }
    if ($log) { $ov.Add(@('JMeter / Java', ($log.Version + ' / ' + $log.Java))); $ov.Add(@('実行したホスト', ($log.Host + '（' + $log.Os + '）'))) }
    $ov.Add(@('接続先', $target)); $ov.Add(@('集計データ', ($D.Source + '（' + $D.Format + '）')))
    if ($hasMerged) {
        $zipNames = @($mergedSources | ForEach-Object { $_.FileName })
        $zipDisp = [string]$mergedSources.Count + ' 件（' + (($zipNames | Select-Object -First 5) -join ', ')
        if ($zipNames.Count -gt 5) { $zipDisp += ' ほか ' + ($zipNames.Count - 5) + ' 件' }
        $zipDisp += '）'
        $ov.Add(@('マージ元 ZIP', $zipDisp))
    } else {
        $ov.Add(@('結果フォルダ', $inp.Dir))
    }
    $Rep = @{ A = $A; D = $D; Opt = $opt; Log = $log; Inp = $inp; Verdict = $verdict; IsPerf = $isPerf; PerfRows = $perfRows; HasSummary = [bool]$summary; Windows = $windows
        Plan = $plan; Minutely = $minutely; Cmds = $cmds; Checks = $checks; RunId = $inp.RunId; Tol = $tol; TitleLine = $titleLine; Overview = $ov; ErrDetails = $errDetails
        PerfNg = $perfNg; ApdexSource = $apSrc; MergedSources = $mergedSources; Toc = New-Object System.Collections.Generic.List[object] }
    $Rep.Criteria = Get-Criteria $Rep
    $Rep.Points = Get-Points $Rep
    # ---- 出力先（レポートと、同じフォルダの出力項目一覧 <レポート名>_Items.xlsx）
    $out = $ctx.TargetOut
    $defaultBase = if ($ctx.DefaultOutBase) { $ctx.DefaultOutBase } else { 'JMeter_Report_' + ([regex]::Replace($inp.RunId, '[\\/:*?"<>|\s]', '_')) }
    $defaultDir = if ($ctx.DefaultOutDir) { $ctx.DefaultOutDir } else { $inp.Dir }
    if (-not $out) {
        $out = Join-Path $defaultDir ($defaultBase + '.xlsx')
    } else {
        $outRaw = $out.Trim()
        $hadTrailingQuote = $outRaw.EndsWith('"')
        $outTrim = $outRaw.TrimEnd('"')
        $isDirOut = $hadTrailingQuote -or $outTrim.EndsWith('\') -or $outTrim.EndsWith('/') -or (Test-Path -LiteralPath (FullPath $outTrim) -PathType Container)
        if ($isDirOut) {
            $outDirClean = $outTrim.TrimEnd('\', '/')
            if (-not $outDirClean -or $outDirClean -match '^[A-Za-z]:$') { $outDirClean = $outTrim }
            $out = Join-Path $outDirClean ($defaultBase + '.xlsx')
        } else {
            $out = $outTrim
        }
    }
    if ([System.IO.Path]::GetExtension($out) -ne '.xlsx') { $out += '.xlsx' }
    $itemsOut = Join-Path ([System.IO.Path]::GetDirectoryName((FullPath $out))) ([System.IO.Path]::GetFileNameWithoutExtension($out) + '_Items.xlsx')
    $Rep.ItemsName = [System.IO.Path]::GetFileName($itemsOut)
    # ---- ブックの作成
    $book = New-Book ('JMeter 性能試験結果レポート ' + $planName)
    Build-ApiSheet $book $Rep
    Build-TimeSeries $book $Rep
    Build-SpikeSheet $book $Rep
    Build-Distribution $book $Rep
    Build-Errors $book $Rep
    if ($isPerf) {
        Build-PerfJudge $book $Rep
        Build-PerfStage $book $Rep
        if ($minutely) { Build-PerfMinutely $book $Rep }
    }
    Build-LogSheet $book $Rep
    Build-InfoSheet $book $Rep
    # サマリーの「シートの構成」は、各シートが実際に出力した内容（Add-Toc の記録）から作る。
    # 出力していない内容を目次に載せないため、サマリーはほかのシートの後に作り、ブックの先頭へ移す
    foreach ($s2 in $book.Sheets) { $Rep.Toc.Add(@($s2.Name, ($s2.Toc -join '、'))) }
    Build-Summary $book $Rep
    $sumSheet = $book.Sheets[$book.Sheets.Count - 1]
    $book.Sheets.RemoveAt($book.Sheets.Count - 1)
    $book.Sheets.Insert(0, $sumSheet)
    # ---- 出力項目一覧を先に組み立ててから、本体と項目一覧を順に保存する（片方の失敗時に状態を明示）
    $items = Build-ItemBook $book $Rep ([System.IO.Path]::GetFileName($out))
    $bytes = Save-Book $book $out
    try {
        $itemBytes = Save-Book $items.Book $itemsOut
    } catch {
        throw (New-ToolError ('出力項目一覧（_Items.xlsx）の保存に失敗しました（レポート本体は保存済みです: ' + (FullPath $out) + ' / 保存失敗: ' + (FullPath $itemsOut) + '）: ' + $_.Exception.Message))
    }
    if ($items.Missing.Count -gt 0) { Write-Warn ('出力項目一覧に説明が未登録の項目があります（' + $items.Missing.Count + ' 件）: ' + (($items.Missing | Select-Object -First 10) -join '、')) }
    Write-Host ''
    $color = 'Green'
    if ($verdict.Level -eq '要確認') { $color = 'Yellow' } elseif ($verdict.Level -eq '不合格') { $color = 'Red' }
    Write-Host ('==== 総合判定: ' + $verdict.Level + '（重大 ' + $verdict.Crit + '・警告 ' + $verdict.Warn + '・注意 ' + $verdict.Caut + '）====') -ForegroundColor $color
    if (-not $A.Empty) {
        Write-Host ('  総リクエスト ' + (N0 $A.Total.N) + ' 件 / エラー率 ' + (Pc $A.Total.ErrRate) + ' / ' + $Percentile + '%tile ' + (Ms $A.Total.Pct) + ' / スループット ' + (Tps $A.Total.Tps))
    }
    foreach ($f in @($A.Findings | Where-Object { $_.Sev -eq '重大' } | Select-Object -First 5)) { Write-Host ('  [重大] ' + $f.Target + ': ' + (OneLine $f.Text 110)) }
    Write-Host ('レポート : ' + (FullPath $out))
    Write-Host ('項目一覧 : ' + (FullPath $itemsOut) + '（' + $items.Count + ' 項目）')
    if ($Base64) {
        Write-Host ('Base64   : ' + (Write-Base64File $out $bytes))
        Write-Host ('Base64   : ' + (Write-Base64File $itemsOut $itemBytes))
    }
    Write-Host ([string]::Format($script:Inv, '（作成 {0:N1} 秒）', $sw.Elapsed.TotalSeconds))
    return @{ Dir = $inp.Dir; RunId = $inp.RunId; OutPath = (FullPath $out); ItemsPath = (FullPath $itemsOut); Verdict = $verdict; ItemCount = $items.Count }
}

# ============================================================================= 複数 ZIP マージ機能（分散実行結果の統合）
# 引数の ZIP パス配列を展開し、正規化した同一パスを先勝ちで重複除外する（カンマ / セミコロン区切りにも対応）
function Get-CanonicalPathKey([string]$p) {
    $full = [System.IO.Path]::GetFullPath((FullPath $p))
    $norm = $full.Replace('/', '\')
    if ($norm.Length -gt 3 -and -not ($norm.StartsWith('\\') -and $norm.TrimEnd('\').IndexOf('\', 2) -lt 0)) {
        $norm = $norm.TrimEnd('\')
    }
    return $norm.ToLowerInvariant()
}
function Resolve-UniqueZipPaths([string[]]$rawList) {
    $out = New-Object System.Collections.Generic.List[string]
    $dups = New-Object System.Collections.Generic.List[string]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    if ($null -eq $rawList) { return @{ Paths = $out; Duplicates = $dups } }
    $addCandidate = {
        param([string]$cand)
        if (-not $cand) { return }
        $fp = [System.IO.Path]::GetFullPath((FullPath $cand))
        $key = Get-CanonicalPathKey $fp
        if ($seen.Add($key)) { $out.Add($fp) }
        else { $dups.Add($fp) }
    }
    foreach ($item in $rawList) {
        if ([string]::IsNullOrWhiteSpace($item)) { continue }
        $clean = $item.Trim().Trim('"')
        if (-not $clean) { continue }
        if (Test-Path -LiteralPath $clean -PathType Leaf) {
            & $addCandidate $clean
            continue
        }
        if ($clean.IndexOf(';') -ge 0 -or $clean.IndexOf(',') -ge 0) {
            $sep = if ($clean.IndexOf(';') -ge 0) { ';' } else { ',' }
            foreach ($part in $clean.Split([char]$sep)) {
                $p2 = $part.Trim().Trim('"')
                if ($p2) { & $addCandidate $p2 }
            }
        } else {
            & $addCandidate $clean
        }
    }
    return @{ Paths = $out; Duplicates = $dups }
}
function Expand-ZipArgList([string[]]$rawList) {
    $r = Resolve-UniqueZipPaths $rawList
    return , $r.Paths
}
# 自然順ソート用のキー（API01, API02, ..., API10 を番号順に並べる）
function Get-NaturalSortKey([string]$text) {
    if ($null -eq $text) { return '' }
    return [regex]::Replace($text, '\d+', { param($m) $m.Value.PadLeft(10, '0') })
}
# ZIP を安全に展開し（Zip-Slip 防止）、内包する JMeter 結果ディレクトリを返す
function Expand-ResultZipSafe([string]$zipPath, [string]$destDir) {
    $fullZip = FullPath $zipPath
    if (-not (Test-Path -LiteralPath $fullZip -PathType Leaf)) {
        throw (New-ToolError ('ZIP ファイルが見つかりません: ' + $zipPath))
    }
    [void][System.IO.Directory]::CreateDirectory($destDir)
    $sep = [System.IO.Path]::DirectorySeparatorChar
    $destFull = [System.IO.Path]::GetFullPath($destDir)
    if (-not $destFull.EndsWith([string]$sep)) { $destFull += $sep }
    $archive = [System.IO.Compression.ZipFile]::OpenRead($fullZip)
    try {
        foreach ($entry in $archive.Entries) {
            $rawName = [string]$entry.FullName
            if (-not $rawName) { continue }
            $normRel = $rawName.Replace('\', $sep).Replace('/', $sep)
            if ($normRel.EndsWith([string]$sep)) { continue }
            $cleanRel = $normRel.TrimStart($sep)
            if (-not $cleanRel) { continue }
            if ($cleanRel.IndexOf(':') -ge 0) {
                throw (New-ToolError ('ZIP 内に不正なパス（ドライブ文字・代替ストリーム）が含まれています: ' + $rawName + ' (' + [System.IO.Path]::GetFileName($fullZip) + ')'))
            }
            $target = [System.IO.Path]::GetFullPath((Join-Path $destDir $cleanRel))
            if (-not $target.StartsWith($destFull, [System.StringComparison]::OrdinalIgnoreCase)) {
                throw (New-ToolError ('ZIP 内に不正なパス（ディレクトリトラバーサル）が含まれています: ' + $rawName + ' (' + [System.IO.Path]::GetFileName($fullZip) + ')'))
            }
            $parent = [System.IO.Path]::GetDirectoryName($target)
            if ($parent -and -not (Test-Path -LiteralPath $parent)) { [void][System.IO.Directory]::CreateDirectory($parent) }
            $inSt = $entry.Open()
            try {
                $outSt = [System.IO.File]::Create($target)
                try { $inSt.CopyTo($outSt) } finally { $outSt.Dispose() }
            } finally {
                $inSt.Dispose()
            }
            try {
                $dt = $entry.LastWriteTime.LocalDateTime
                if ($dt.Year -ge 1980 -and $dt.Year -le 2100) { [System.IO.File]::SetLastWriteTime($target, $dt) }
            } catch { }
        }
    } finally {
        $archive.Dispose()
    }
    # 展開したディレクトリの中から、JTL / api_result.log を持つ結果ディレクトリを特定する
    $queue = New-Object 'System.Collections.Generic.Queue[object]'
    $queue.Enqueue(@($destDir, 0))
    while ($queue.Count -gt 0) {
        $cur = $queue.Dequeue()
        $d = [string]$cur[0]; $depth = [int]$cur[1]
        $files = @(Get-ChildItem -LiteralPath $d -File -ErrorAction SilentlyContinue)
        $hasData = $files | Where-Object { Test-ResultSampleFile $_ } | Select-Object -First 1
        if ($hasData) { return $d }
        if ($depth -ge 8) { continue }
        $subs = @(Get-ChildItem -LiteralPath $d -Directory -ErrorAction SilentlyContinue | Sort-Object Name)
        foreach ($sd in $subs) {
            if ($sd.Name -ieq 'content' -or $sd.Name -like 'sbadmin2*') { continue }
            $queue.Enqueue(@($sd.FullName, ($depth + 1)))
        }
    }
    throw (New-ToolError ('ZIP 内に JMeter の結果ファイル（*.jtl / api_result.log）が見つかりません: ' + [System.IO.Path]::GetFileName($fullZip)))
}
# ZIP エントリからテキストを安全に読む（最大 maxBytes / maxLines）
function Read-ZipEntryText($entry, [int]$maxBytes = 262144, [int]$maxLines = 0) {
    $st = $entry.Open()
    try {
        $ms = New-Object System.IO.MemoryStream
        $buf = New-Object byte[] 8192
        $rem = $maxBytes
        while ($rem -gt 0) {
            $n = $st.Read($buf, 0, [Math]::Min($buf.Length, $rem))
            if ($n -le 0) { break }
            $ms.Write($buf, 0, $n)
            $rem -= $n
        }
        $bytes = $ms.ToArray()
        $ms.Dispose()
        $text = ''
        if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
            $text = [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
        } else {
            try {
                $utf8 = New-Object System.Text.UTF8Encoding($false, $true)
                $text = $utf8.GetString($bytes)
            } catch {
                $text = (Get-Cp932).GetString($bytes)
            }
        }
        if ($maxLines -gt 0) {
            $lines = $text.Replace("`r`n", "`n").Replace("`r", "`n").Split([char]10)
            if ($lines.Length -gt $maxLines) { return (($lines | Select-Object -First $maxLines) -join "`n") }
        }
        return $text
    } finally {
        $st.Dispose()
    }
}
# ZIP ファイルを展開せずにメタデータだけ高速に読み取る（ダイアログ一覧・詳細表示用）
function Inspect-ResultZip([string]$zipPath) {
    $fullZip = FullPath $zipPath
    $fi = $null
    if (Test-Path -LiteralPath $fullZip -PathType Leaf) { $fi = Get-Item -LiteralPath $fullZip }
    $baseObj = @{
        ZipPath = $fullZip; FileName = [System.IO.Path]::GetFileName($fullZip); ZipSize = if ($fi) { [long]$fi.Length } else { 0L }
        ZipTime = if ($fi) { $fi.LastWriteTime } else { (Get-Date) }
        RunId = [System.IO.Path]::GetFileNameWithoutExtension($fullZip); IsPerf = $false; IsManual = $false
        StructLabel = 'standard'; StructDetail = 'standard 構成（API テスト）'; PlanName = ''; Pattern = ''; Factors = ''
        SendOnly = ''; TargetSummary = ''; SampleCount = $null; ErrorCount = $null
        ExecTime = if ($fi) { $fi.LastWriteTime } else { (Get-Date) }; ExecTimeText = ''; DataSummary = ''; DetectedFiles = ''
        Valid = $false; Error = ''
    }
    if ($null -eq $fi) { $baseObj.Error = 'ファイルが見つかりません'; return $baseObj }
    try {
        $archive = [System.IO.Compression.ZipFile]::OpenRead($fullZip)
        try {
            $sep = [System.IO.Path]::DirectorySeparatorChar
            $entries = New-Object System.Collections.Generic.List[object]
            foreach ($e in $archive.Entries) {
                $fn = [string]$e.FullName
                if (-not $fn -or $fn.EndsWith('/') -or $fn.EndsWith('\')) { continue }
                $norm = $fn.Replace('/', '\').TrimStart('\')
                if ($norm -match '(^|\\)\.\.(\\|$)' -or $norm -match '^[A-Za-z]:') {
                    $baseObj.Error = '不正なパスを含む ZIP です'
                    return $baseObj
                }
                $normSys = $fn.Replace('\', $sep).Replace('/', $sep).TrimStart($sep)
                $leaf = [System.IO.Path]::GetFileName($normSys)
                $dirPart = [System.IO.Path]::GetDirectoryName($normSys)
                $entries.Add(@{ Entry = $e; Norm = $norm; Leaf = $leaf; Dir = $dirPart })
            }
            $jtlE = $null; $apiLogE = $null; $logE = $null; $errXmlE = $null; $statsE = $null
            $sumE = $null; $minE = $null; $winE = $null; $planE = $null; $cmdsE = $null
            $byLeaf = @{}
            foreach ($it in $entries) {
                $lf = $it.Leaf
                if (-not $byLeaf.ContainsKey($lf)) { $byLeaf[$lf] = $it }
                if ($lf -ieq 'api_result.log' -and -not $apiLogE) { $apiLogE = $it }
                elseif ($lf -ieq 'error_detail.xml' -and -not $errXmlE) { $errXmlE = $it }
                elseif ($lf -ieq 'statistics.json') {
                    $parentNm = [System.IO.Path]::GetFileName($it.Dir)
                    if ($parentNm -ieq 'report' -or $parentNm -ieq 'report_all') { $statsE = $it }
                    elseif (-not $statsE -and $parentNm -notlike 'report_S*') { $statsE = $it }
                }
            }
            # JTL 選択（Select-ResultFiles と同じ優先順位）
            $jtls = @($entries | Where-Object { [System.IO.Path]::GetExtension($_.Leaf) -ieq '.jtl' })
            if ($jtls.Count -gt 0) {
                $jtlE = $byLeaf['result.jtl']
                if (-not $jtlE) {
                    foreach ($it in $entries) {
                        if ($it.Leaf -match '^perf_summary_(.+)\.csv$') {
                            $jtlE = $byLeaf[('result_' + $Matches[1] + '.jtl')]
                            if ($jtlE) { break }
                        }
                    }
                }
                if (-not $jtlE) {
                    $m = @($jtls | Where-Object { $_.Leaf -ine 'result_all.jtl' })
                    $jtlE = if ($m.Count -gt 0) { $m[0] } else { $jtls[0] }
                }
            }
            if (-not $jtlE) {
                $csvJ = @($entries | Where-Object { [System.IO.Path]::GetExtension($_.Leaf) -ieq '.csv' -and $_.Leaf -notlike 'perf_*' })
                foreach ($cj in $csvJ) {
                    $h = (Read-ZipEntryText $cj.Entry 2048 1).Trim()
                    if (($h.IndexOf('elapsed') -ge 0 -and $h.IndexOf('timeStamp') -ge 0) -or $h.StartsWith('<?xml') -or $h.StartsWith('<testResults')) { $jtlE = $cj; break }
                }
            }
            if (-not $jtlE -and -not $apiLogE) {
                $baseObj.Error = 'JTL または api_result.log が含まれていません'
                return $baseObj
            }
            # RUN ID と付随 perf ファイルの対応付け（別 RUN_ID の混在を防ぐ）
            $runId = ''
            $ambigZip = $false
            if ($jtlE) {
                $st0 = [System.IO.Path]::GetFileNameWithoutExtension($jtlE.Leaf)
                if ($st0 -ine 'result_all' -and $st0 -match '^result_(.+)$') {
                    $runId = $Matches[1]
                } else {
                    $namedJ = @($jtls | Where-Object { $_.Leaf -match '^result_(?!all\.jtl$).+\.jtl$' })
                    if ($namedJ.Count -gt 0) {
                        $ambigZip = $true
                    } else {
                        $ids = @{}
                        foreach ($it in $entries) {
                            if ($it.Leaf -match '^perf_(?:summary|minutely|windows)_(.+)\.csv$' -or $it.Leaf -match '^perf_(?:plan|report_cmds)_(.+)\.txt$') { $ids[$Matches[1]] = $true }
                        }
                        if ($ids.Count -eq 1) { $runId = @($ids.Keys)[0] }
                        elseif ($ids.Count -gt 1) { $ambigZip = $true }
                    }
                }
            }
            $matchedRid = $runId
            if ($matchedRid) {
                $sumE = $byLeaf[('perf_summary_' + $matchedRid + '.csv')]
                $minE = $byLeaf[('perf_minutely_' + $matchedRid + '.csv')]
                $winE = $byLeaf[('perf_windows_' + $matchedRid + '.csv')]
                $planE = $byLeaf[('perf_plan_' + $matchedRid + '.txt')]
                $cmdsE = $byLeaf[('perf_report_cmds_' + $matchedRid + '.txt')]
            } else {
                if ($jtlE -and $jtlE.Dir) { $runId = [System.IO.Path]::GetFileName($jtlE.Dir) }
                if (-not $runId) { $runId = [System.IO.Path]::GetFileNameWithoutExtension($fullZip) }
            }
            $baseObj.RunId = $runId
            # jmeter*.log
            $logE = $byLeaf[('jmeter_' + $runId + '.log')]
            if (-not $logE) { $logE = $byLeaf['jmeter.log'] }
            if (-not $logE -and -not $matchedRid -and -not $ambigZip) {
                $logs = @($entries | Where-Object { $_.Leaf -like 'jmeter*.log' })
                if ($logs.Count -gt 0) { $logE = $logs[0] }
            }
            # メタデータ読み取り
            $hasPerfJtl = $false
            $execTime = $null
            if ($jtlE) {
                $jHead = Read-ZipEntryText $jtlE.Entry 4096 2
                $jLines = $jHead.Replace("`r", '').Split([char]10)
                if ($jLines.Length -gt 0) {
                    $h0 = $jLines[0].Trim()
                    if ($h0.IndexOf('STAGE_NO') -ge 0 -and $h0.IndexOf('PHASE') -ge 0) { $hasPerfJtl = $true }
                    if ($jLines.Length -gt 1 -and $jLines[1].Trim()) {
                        $f1 = $jLines[1].Split(',')
                        $ms = 0L
                        if ($f1.Length -gt 0 -and [long]::TryParse($f1[0].Trim().Trim('"'), [ref]$ms) -and $ms -ge 946684800000L) { $execTime = FromEpoch $ms }
                    }
                }
            }
            $apisInPlan = New-Object System.Collections.Generic.List[string]
            if ($planE) {
                $pText = Read-ZipEntryText $planE.Entry 131072 0
                $rxApi = New-Object System.Text.RegularExpressions.Regex '^\s*(\S.*?)\s+\[(計測|背景)(?:/([^\]]*))?\]\s+100%='
                foreach ($ln in $pText.Replace("`r", '').Split([char]10)) {
                    if ($ln -match '^パターン\s*:\s*(.+?)\s+\(PATTERN=') { $baseObj.Pattern = $Matches[1].Trim() }
                    elseif ($ln -match '^負荷倍率（段階）\s*:\s*(.+)$') { $baseObj.Factors = $Matches[1].Trim() }
                    elseif ($ln -match '^定常稼働への移行\s*:\s*人が判断します（perf_manual）') { $baseObj.IsManual = $true }
                    elseif ($ln -match '^送信対象\s*:\s*SEND_ONLY=([^（\s]+)') { $baseObj.SendOnly = $Matches[1].Trim() }
                    else {
                        $ma = $rxApi.Match($ln)
                        if ($ma.Success) { $apisInPlan.Add($ma.Groups[1].Value.Trim()) }
                    }
                }
            }
            if ($winE -and $null -eq $execTime) {
                $wLines = (Read-ZipEntryText $winE.Entry 4096 2).Replace("`r", '').Split([char]10)
                if ($wLines.Length -ge 2) {
                    $hc = $wLines[0].Split(','); $vc = $wLines[1].Split(',')
                    $ixMs = [Array]::IndexOf($hc, 'START_MS')
                    if ($ixMs -ge 0 -and $ixMs -lt $vc.Length) {
                        $ms = 0L
                        if ([long]::TryParse($vc[$ixMs].Trim(), [ref]$ms) -and $ms -ge 946684800000L) { $execTime = FromEpoch $ms }
                    }
                }
            }
            if ($logE) {
                $lText = Read-ZipEntryText $logE.Entry 65536 160
                $rxT = New-Object System.Text.RegularExpressions.Regex '^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})'
                foreach ($ln in $lText.Replace("`r", '').Split([char]10)) {
                    if ($null -eq $execTime) {
                        $mt = $rxT.Match($ln)
                        if ($mt.Success) {
                            $dt0 = [datetime]::MinValue
                            if ([datetime]::TryParseExact($mt.Groups[1].Value, 'yyyy-MM-dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$dt0)) { $execTime = $dt0 }
                        }
                    }
                    if (-not $baseObj.PlanName -and $ln -match 'Loading file:\s*(.+)$') {
                        $orig = Get-OriginalJmxFileName $Matches[1].Trim()
                        if ($orig) { $baseObj.PlanName = [System.IO.Path]::GetFileNameWithoutExtension($orig) }
                    }
                    if (-not $baseObj.SendOnly -and $ln -match 'Setting (?:JMeter|Global) property:\s*SEND_ONLY=(.+)$') {
                        $baseObj.SendOnly = $Matches[1].Trim()
                    }
                }
            }
            if ($statsE) {
                try {
                    $stJson = (Read-ZipEntryText $statsE.Entry 524288 0) | ConvertFrom-Json
                    if ($stJson.PSObject.Properties['Total']) {
                        $baseObj.SampleCount = [long]$stJson.Total.sampleCount
                        $baseObj.ErrorCount = [long]$stJson.Total.errorCount
                    }
                } catch { }
            }
            if ($null -eq $execTime) { $execTime = Try-ParseRunTimestamp $runId }
            if ($null -eq $execTime) { $execTime = $fi.LastWriteTime }
            $baseObj.ExecTime = $execTime
            $baseObj.ExecTimeText = $execTime.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv)
            $isPerf = [bool]($hasPerfJtl -or $sumE -or $planE -or $winE -or $minE)
            $baseObj.IsPerf = $isPerf
            if ($isPerf -and $baseObj.IsManual) { $baseObj.StructLabel = 'perf_manual'; $baseObj.StructDetail = 'perf_manual 構成（手動移行）' }
            elseif ($isPerf) { $baseObj.StructLabel = 'perf'; $baseObj.StructDetail = 'perf 構成（性能・キャパシティ試験）' }
            else { $baseObj.StructLabel = 'standard'; $baseObj.StructDetail = 'standard 構成（API テスト）' }
            # 送信対象の要約
            $tgtParts = New-Object System.Collections.Generic.List[string]
            if ($baseObj.SendOnly) { $tgtParts.Add('SEND_ONLY=' + $baseObj.SendOnly) }
            if ($apisInPlan.Count -eq 1) { $tgtParts.Add($apisInPlan[0]) }
            elseif ($apisInPlan.Count -gt 1) {
                $ids = @($apisInPlan | ForEach-Object { if ($_ -match '^([A-Za-z0-9]+)_') { $Matches[1] } else { $_ } })
                if ($ids.Count -le 4) { $tgtParts.Add(($ids -join ', ')) }
                else { $tgtParts.Add($ids[0] + '～' + $ids[$ids.Count - 1] + '（' + $ids.Count + ' API）') }
            }
            if ($tgtParts.Count -gt 0) { $baseObj.TargetSummary = ($tgtParts -join ' / ') }
            else { $baseObj.TargetSummary = $baseObj.RunId }
            # データ概要・検出ファイル
            $zSizeText = Format-ByteSize $baseObj.ZipSize
            if ($null -ne $baseObj.SampleCount) {
                $baseObj.DataSummary = $zSizeText + ' (' + (N0 $baseObj.SampleCount) + ' 件 / エラー ' + (N0 $baseObj.ErrorCount) + ')'
            } elseif ($jtlE) {
                $baseObj.DataSummary = $zSizeText + ' (JTL ' + (Format-ByteSize ([long]$jtlE.Entry.Length)) + ')'
            } else {
                $baseObj.DataSummary = $zSizeText + ' (結果ログのみ)'
            }
            $det = New-Object System.Collections.Generic.List[string]
            if ($jtlE) { $det.Add('JTL: ' + $jtlE.Leaf) }
            if ($apiLogE) { $det.Add('結果ログ: api_result.log') }
            if ($logE) { $det.Add('JMeterログ: ' + $logE.Leaf) }
            if ($errXmlE) { $det.Add('エラー詳細: error_detail.xml') }
            if ($statsE) { $det.Add('HTML統計') }
            if ($sumE) { $det.Add('集計CSV') }
            if ($winE) { $det.Add('区間時刻表') }
            if ($planE) { $det.Add('実行計画') }
            if ($minE) { $det.Add('1分値CSV') }
            if ($cmdsE) { $det.Add('区間別コマンド') }
            $baseObj.DetectedFiles = ($det -join ' / ')
            $baseObj.Valid = $true
        } finally {
            $archive.Dispose()
        }
    } catch {
        $baseObj.Error = 'ZIP 読み込みエラー: ' + $_.Exception.Message
    }
    return $baseObj
}
# 指定フォルダ配下の有効な結果 ZIP を走査して返す（新しい順）
function Get-ZipCandidates([string]$rootDir) {
    $list = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrWhiteSpace($rootDir)) { return , $list }
    $fullRoot = FullPath ($rootDir.Trim().TrimEnd('"'))
    if (-not (Test-Path -LiteralPath $fullRoot -PathType Container)) { return , $list }
    $queue = New-Object 'System.Collections.Generic.Queue[object]'
    $queue.Enqueue(@($fullRoot, 0))
    while ($queue.Count -gt 0) {
        $cur = $queue.Dequeue()
        $d = [string]$cur[0]; $depth = [int]$cur[1]
        $zips = @()
        try { $zips = [System.IO.Directory]::GetFiles($d, '*.zip') } catch { continue }
        foreach ($zf in $zips) {
            $info = Inspect-ResultZip $zf
            if ($info.Valid) { $list.Add($info) }
        }
        if ($depth -ge 10) { continue }
        $subs = @()
        try { $subs = [System.IO.Directory]::GetDirectories($d) } catch { continue }
        foreach ($sd in $subs) {
            $nm = [System.IO.Path]::GetFileName($sd)
            if ($nm -ieq '.git' -or $nm -ieq 'content' -or $nm -like 'sbadmin2*') { continue }
            $queue.Enqueue(@($sd, ($depth + 1)))
        }
    }
    $sorted = @($list | Sort-Object @{ Expression = { $_.ExecTime }; Descending = $true }, @{ Expression = { $_.FileName }; Descending = $false })
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($it in $sorted) { $out.Add($it) }
    return , $out
}

function Get-SummariserInterval($props) {
    $seconds = 0
    if ([int]::TryParse([string]$props['summariser.interval'], [ref]$seconds) -and $seconds -gt 0) { return $seconds }
    return 30
}
# 複数の jmeter.log 解析結果を 1 つに統合する
function Merge-JMeterLogs($logItems, [int]$summInt = 30) {
    if (-not $logItems -or $logItems.Count -eq 0) { return $null }
    $m = @{
        Path = ''; Version = ''; Java = ''; Os = ''; MaxMem = $null; Cpu = ''; Encoding = ''; Jmx = ''; Host = ''
        Props = New-Object System.Collections.Specialized.OrderedDictionary; PropFiles = New-Object System.Collections.Generic.List[string]
        Levels = [ordered]@{ ERROR = 0; WARN = 0; INFO = 0; DEBUG = 0 }; Groups = New-Object System.Collections.Generic.List[object]
        Summ = New-Object System.Collections.Generic.List[object]; SummTotal = $null; Perf = New-Object System.Collections.Generic.List[string]
        ThreadGroups = New-Object System.Collections.Generic.List[object]; First = $null; Last = $null; Started = $null; EndOfTest = $null
        ApiNg = 0; TestEnd = ''; Fatal = New-Object System.Collections.Generic.List[string]; Lines = 0; Stopped = $false
    }
    $paths = New-Object System.Collections.Generic.List[string]
    $vers = New-Object System.Collections.Generic.List[string]; $javas = New-Object System.Collections.Generic.List[string]
    $oss = New-Object System.Collections.Generic.List[string]; $encs = New-Object System.Collections.Generic.List[string]
    $hosts = New-Object System.Collections.Generic.List[string]; $jmxs = New-Object System.Collections.Generic.List[string]
    $cpus = New-Object System.Collections.Generic.List[string]; $testEnds = New-Object System.Collections.Generic.List[string]
    $memSum = 0.0; $hasMem = $false
    $gmap = @{}; $tgMap = [ordered]@{}; $propMap = [ordered]@{}; $pfSeen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $fatalSeen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    # 連続する summary + を同時刻の別サーバとして加算しないよう、実行時の間隔を使う。
    $slotWidth = [long]$summInt * 1000
    $summSlots = @{}
    $stN = 0L; $stErr = 0L; $stAvgSum = 0.0; $stMin = [double]::MaxValue; $stMax = 0.0; $stSec = 0; $stLastT = $null; $hasSt = $false

    $addUniq = { param($lst, [string]$v) if ($v -and -not $lst.Contains($v)) { $lst.Add($v) } }
    foreach ($item in $logItems) {
        $tag = [string]$item.Tag
        $lg = $item.Log
        $paths.Add('[' + $tag + '] ' + [System.IO.Path]::GetFileName($lg.Path))
        & $addUniq $vers $lg.Version
        & $addUniq $javas $lg.Java
        & $addUniq $oss $lg.Os
        & $addUniq $encs $lg.Encoding
        & $addUniq $hosts $lg.Host
        if ($lg.Jmx) { & $addUniq $jmxs (Get-OriginalJmxFileName $lg.Jmx) }
        if ($lg.Cpu) { $cpus.Add($tag + ':' + $lg.Cpu) }
        if ($null -ne $lg.MaxMem) { $memSum += [double]$lg.MaxMem; $hasMem = $true }
        $m.Lines += [int]$lg.Lines
        $m.ApiNg += [int]$lg.ApiNg
        if ($lg.Stopped) { $m.Stopped = $true }
        if ($lg.First -and ($null -eq $m.First -or $lg.First -lt $m.First)) { $m.First = $lg.First }
        if ($lg.Last -and ($null -eq $m.Last -or $lg.Last -gt $m.Last)) { $m.Last = $lg.Last }
        if ($lg.Started -and ($null -eq $m.Started -or $lg.Started -lt $m.Started)) { $m.Started = $lg.Started }
        if ($lg.EndOfTest -and ($null -eq $m.EndOfTest -or $lg.EndOfTest -gt $m.EndOfTest)) { $m.EndOfTest = $lg.EndOfTest }
        if ($lg.TestEnd) { $testEnds.Add('[' + $tag + '] ' + $lg.TestEnd) }
        foreach ($lv in $lg.Levels.Keys) {
            if ($m.Levels.Contains($lv)) { $m.Levels[$lv] = [int]$m.Levels[$lv] + [int]$lg.Levels[$lv] } else { $m.Levels[$lv] = [int]$lg.Levels[$lv] }
        }
        foreach ($fl in $lg.Fatal) {
            if ($fatalSeen.Add([string]$fl)) { $m.Fatal.Add([string]$fl) }
        }
        foreach ($g in $lg.Groups) {
            $norm = [regex]::Replace((OneLine $g.Msg 400), '\d+', '#')
            if ($norm.Length -gt 140) { $norm = $norm.Substring(0, 140) }
            $gk = $g.Level + '|' + $g.Logger + '|' + $norm
            if (-not $gmap.ContainsKey($gk)) {
                $ng = @{ Level = $g.Level; Logger = $g.Logger; Msg = $g.Msg; Count = 0; First = $g.First; Last = $g.Last; Detail = $g.Detail; Sev = $g.Sev; Advice = $g.Advice }
                $gmap[$gk] = $ng
                $m.Groups.Add($ng)
            }
            $mg = $gmap[$gk]
            $mg.Count += [int]$g.Count
            if ($g.First -and ($null -eq $mg.First -or $g.First -lt $mg.First)) { $mg.First = $g.First }
            if ($g.Last -and ($null -eq $mg.Last -or $g.Last -gt $mg.Last)) { $mg.Last = $g.Last }
            if (-not $mg.Detail -and $g.Detail) { $mg.Detail = $g.Detail }
        }
        foreach ($tg in $lg.ThreadGroups) {
            if ($tgMap.Contains($tg.Name)) {
                $tgMap[$tg.Name].Threads += [int]$tg.Threads
                if ($null -ne $tg.Ramp -and ($null -eq $tgMap[$tg.Name].Ramp -or $tg.Ramp -gt $tgMap[$tg.Name].Ramp)) { $tgMap[$tg.Name].Ramp = $tg.Ramp }
            } else {
                $copy = @{ Name = $tg.Name; Threads = [int]$tg.Threads; Ramp = $tg.Ramp; Time = $tg.Time }
                $tgMap[$tg.Name] = $copy
                $m.ThreadGroups.Add($copy)
            }
        }
        foreach ($pl in $lg.Perf) {
            $s0 = [string]$pl
            if ($s0 -match '^(\[\d{2}:\d{2}:\d{2}\])\s*(.*)$') { $m.Perf.Add($Matches[1] + ' [' + $tag + '] ' + $Matches[2]) }
            else { $m.Perf.Add('[' + $tag + '] ' + $s0) }
        }
        foreach ($pk in $lg.Props.Keys) {
            $kStr = [string]$pk; $vStr = [string]$lg.Props[$pk]
            if (-not $propMap.Contains($kStr)) { $propMap[$kStr] = New-Object System.Collections.Generic.List[object] }
            $propMap[$kStr].Add(@($tag, $vStr))
        }
        foreach ($pf in $lg.PropFiles) {
            $pfStr = [string]$pf
            if ($pfSeen.Add($pfStr)) { $m.PropFiles.Add($pfStr) }
        }
        $srcSlots = @{}
        foreach ($sr in $lg.Summ) {
            $slotMs = [long][Math]::Floor((ToEpoch $sr.Time) / $slotWidth) * $slotWidth
            if (-not $srcSlots.ContainsKey($slotMs)) {
                $srcSlots[$slotMs] = @{ Time = $sr.Time; LastThrTime = [datetime]::MinValue; N = 0L; Err = 0L; AvgSum = 0.0; Min = [double]::MaxValue; Max = 0.0; HasN = $false; Sec = 0; Active = 0; Started = 0; Finished = 0; HasThr = $false }
            }
            $ss = $srcSlots[$slotMs]
            if ($sr.Time -lt $ss.Time) { $ss.Time = $sr.Time }
            $ss.N += $sr.N; $ss.Err += $sr.Err; $ss.AvgSum += ($sr.Avg * $sr.N)
            if ($sr.N -gt 0) {
                $ss.HasN = $true
                if ($sr.Min -lt $ss.Min) { $ss.Min = $sr.Min }
                if ($sr.Max -gt $ss.Max) { $ss.Max = $sr.Max }
            }
            $ss.Sec += [int]$sr.Sec
            if ($null -ne $sr.Active -and (-not $ss.HasThr -or $sr.Time -ge $ss.LastThrTime)) {
                $ss.Active = [int]$sr.Active; $ss.Started = [int]$sr.Started; $ss.Finished = [int]$sr.Finished; $ss.HasThr = $true; $ss.LastThrTime = $sr.Time
            }
        }
        foreach ($slotMs in $srcSlots.Keys) {
            $ss = $srcSlots[$slotMs]
            if (-not $summSlots.ContainsKey($slotMs)) {
                $summSlots[$slotMs] = @{ Slot = $slotMs; Time = $ss.Time; N = 0L; Err = 0L; AvgSum = 0.0; Min = [double]::MaxValue; Max = 0.0; Sec = 0; Active = 0; Started = 0; Finished = 0; HasThr = $false }
            }
            $sl = $summSlots[$slotMs]
            if ($ss.Time -lt $sl.Time) { $sl.Time = $ss.Time }
            $sl.N += $ss.N; $sl.Err += $ss.Err; $sl.AvgSum += $ss.AvgSum
            if ($ss.HasN) {
                if ($ss.Min -lt $sl.Min) { $sl.Min = $ss.Min }
                if ($ss.Max -gt $sl.Max) { $sl.Max = $ss.Max }
            }
            if ($ss.Sec -gt $sl.Sec) { $sl.Sec = $ss.Sec }
            if ($ss.HasThr) { $sl.Active += $ss.Active; $sl.Started += $ss.Started; $sl.Finished += $ss.Finished; $sl.HasThr = $true }
        }
        if ($lg.SummTotal) {
            $st = $lg.SummTotal; $hasSt = $true
            $stN += $st.N; $stErr += $st.Err; $stAvgSum += ($st.Avg * $st.N)
            if ($st.N -gt 0) {
                if ($st.Min -lt $stMin) { $stMin = $st.Min }
                if ($st.Max -gt $stMax) { $stMax = $st.Max }
            }
            if ($st.Sec -gt $stSec) { $stSec = $st.Sec }
            if ($null -eq $stLastT -or $st.Time -gt $stLastT) { $stLastT = $st.Time }
        }
    }
    $m.Path = ($paths -join ' ／ ')
    $m.Version = ($vers -join ' / ')
    $m.Java = ($javas -join ' / ')
    $m.Os = ($oss -join ' / ')
    $m.Encoding = ($encs -join ' / ')
    $m.Host = ($hosts -join ', ')
    $m.Jmx = ($jmxs -join ' / ')
    $uniqCpus = @($cpus | ForEach-Object { ($_ -split ':', 2)[1] } | Select-Object -Unique)
    if ($cpus.Count -eq 1) { $m.Cpu = $uniqCpus[0] }
    elseif ($uniqCpus.Count -eq 1 -and $cpus.Count -gt 1) { $m.Cpu = $uniqCpus[0] + ' × ' + $cpus.Count + ' サーバ' }
    elseif ($cpus.Count -gt 1) { $m.Cpu = ($cpus -join ', ') }
    if ($hasMem) { $m.MaxMem = $memSum }
    if ($testEnds.Count -gt 0) { $m.TestEnd = ($testEnds -join ' ／ ') }
    foreach ($pk in $propMap.Keys) {
        $pairs = $propMap[$pk]
        $uVals = @($pairs | ForEach-Object { $_[1] } | Select-Object -Unique)
        if ($uVals.Count -eq 1) { $m.Props[$pk] = $uVals[0] }
        else { $m.Props[$pk] = ((@($pairs | ForEach-Object { '[' + $_[0] + ']=' + $_[1] })) -join ' ／ ') }
    }
    foreach ($slotMs in ($summSlots.Keys | Sort-Object)) {
        $sl = $summSlots[$slotMs]
        $avg = if ($sl.N -gt 0) { Round-HalfUp ($sl.AvgSum / $sl.N) } else { 0.0 }
        $tps = if ($sl.Sec -gt 0) { $sl.N / [double]$sl.Sec } else { 0.0 }
        $ep = if ($sl.N -gt 0) { $sl.Err * 100.0 / $sl.N } else { 0.0 }
        $mnV = if ($sl.Min -eq [double]::MaxValue) { 0.0 } else { $sl.Min }
        $m.Summ.Add(@{ Time = $sl.Time; Kind = '+'; N = $sl.N; Sec = $sl.Sec; Tps = $tps; Avg = $avg; Min = $mnV; Max = $sl.Max; Err = $sl.Err; ErrPct = $ep
            Active = if ($sl.HasThr) { $sl.Active } else { $null }; Started = if ($sl.HasThr) { $sl.Started } else { $null }; Finished = if ($sl.HasThr) { $sl.Finished } else { $null } })
    }
    if ($hasSt) {
        $avgT = if ($stN -gt 0) { Round-HalfUp ($stAvgSum / $stN) } else { 0.0 }
        $tpsT = if ($stSec -gt 0) { $stN / [double]$stSec } else { 0.0 }
        $epT = if ($stN -gt 0) { $stErr * 100.0 / $stN } else { 0.0 }
        $mnT = if ($stMin -eq [double]::MaxValue) { 0.0 } else { $stMin }
        $m.SummTotal = @{ Time = $stLastT; Kind = '='; N = $stN; Sec = $stSec; Tps = $tpsT; Avg = $avgT; Min = $mnT; Max = $stMax; Err = $stErr; ErrPct = $epT; Active = $null; Started = $null; Finished = $null }
    }
    return $m
}

# 複数の error_detail.xml / api_result.log エラー詳細を時系列で統合する
function Merge-ErrorDetails($errXmlItems, $apiLogItems, [int]$maxDetail = 50) {
    $all = New-Object System.Collections.Generic.List[object]
    $srcKind = ''; $srcCnt = 0
    if ($errXmlItems -and $errXmlItems.Count -gt 0) {
        $srcKind = 'error_detail.xml'
        foreach ($x in $errXmlItems) {
            if ($x.Details -and $x.Details.Count -gt 0) { $srcCnt++; foreach ($d in $x.Details) { $all.Add($d) } }
        }
    }
    if ($all.Count -eq 0 -and $apiLogItems -and $apiLogItems.Count -gt 0) {
        $srcKind = 'api_result.log'
        foreach ($x in $apiLogItems) {
            if ($x.Details -and $x.Details.Count -gt 0) { $srcCnt++; foreach ($d in $x.Details) { $all.Add($d) } }
        }
    }
    if ($all.Count -eq 0) { return $null }
    $sorted = @($all | Sort-Object { $_.Ts } | Select-Object -First $maxDetail)
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($it in $sorted) { $list.Add($it) }
    $srcLabel = if ($srcCnt -gt 1) { $srcKind + '（' + $srcCnt + ' 件の ZIP から統合）' } else { $srcKind }
    return @{ Source = $srcLabel; Items = $list }
}

# 複数の perf_plan を統合する
function Merge-PerfPlans($plans) {
    if (-not $plans -or $plans.Count -eq 0) { return $null }
    $mp = @{ Lines = New-Object System.Collections.Generic.List[string]; Pattern = ''; Factors = ''; Ramp = $null; StepRamp = $null; Hold = $null; Settle = $null
        TotalSec = $null; MeasMode = ''; BgMode = ''; Manual = $false; Apis = New-Object System.Collections.Generic.List[object] }
    $apiMap = @{}
    foreach ($pl in $plans) {
        if (-not $mp.Pattern -and $pl.Pattern) { $mp.Pattern = $pl.Pattern }
        if (-not $mp.Factors -and $pl.Factors) { $mp.Factors = $pl.Factors }
        if ($null -eq $mp.Ramp -and $null -ne $pl.Ramp) { $mp.Ramp = $pl.Ramp; $mp.StepRamp = $pl.StepRamp; $mp.Hold = $pl.Hold; $mp.Settle = $pl.Settle }
        if ($null -ne $pl.TotalSec -and ($null -eq $mp.TotalSec -or $pl.TotalSec -gt $mp.TotalSec)) { $mp.TotalSec = $pl.TotalSec }
        if (-not $mp.MeasMode -and $pl.MeasMode) { $mp.MeasMode = $pl.MeasMode }
        if (-not $mp.BgMode -and $pl.BgMode) { $mp.BgMode = $pl.BgMode }
        if ($pl.Manual) { $mp.Manual = $true }
        foreach ($pa in $pl.Apis) {
            $lb = [string]$pa.Label
            if (-not $apiMap.ContainsKey($lb)) {
                $apiMap[$lb] = @{ Label = $lb; Cat = $pa.Cat; Cont = $pa.Cont; Tps = [double]$pa.Tps; RatePh = [double]$pa.RatePh; MaxTps = [double]$pa.MaxTps
                    Threads = $pa.Threads; ThreadText = $pa.ThreadText; Mode = $pa.Mode; IntervalSec = [double]$pa.IntervalSec }
            } else {
                # 同一 API が複数サーバに分割されていた場合は合算する
                $ex = $apiMap[$lb]
                $ex.Tps += [double]$pa.Tps
                $ex.RatePh += [double]$pa.RatePh
                $ex.MaxTps += [double]$pa.MaxTps
                if ($null -ne $ex.Threads -and $null -ne $pa.Threads) {
                    $ex.Threads = [int]$ex.Threads + [int]$pa.Threads
                    $ex.ThreadText = [string]$ex.Threads
                    if ($ex.MaxTps -gt 0) { $ex.IntervalSec = $ex.Threads / $ex.MaxTps }
                }
            }
        }
    }
    foreach ($pa in ($apiMap.Values | Sort-Object { Get-NaturalSortKey $_.Label })) { $mp.Apis.Add($pa) }
    return $mp
}

# 複数の perf_windows をステージ × 区間で統合する
function Merge-PerfWindows($winLists) {
    if (-not $winLists -or $winLists.Count -eq 0) { return $null }
    $phOrd = @{ 'RAMP' = 1; 'SETTLE' = 2; 'EVAL' = 3; 'TRANS' = 4; 'END' = 5 }
    $map = @{}
    foreach ($wl in $winLists) {
        foreach ($w in $wl) {
            $k = [string]$w.Stage + '|' + [string]$w.Phase
            if (-not $map.ContainsKey($k)) {
                $map[$k] = @{ Stage = $w.Stage; Phase = $w.Phase; Fm0 = $w.Fm0; Fm1 = $w.Fm1; Fb0 = $w.Fb0; Fb1 = $w.Fb1
                    Start = $w.Start; End = $w.End; StartMs = $w.StartMs; EndMs = $w.EndMs; SecSum = 0.0; SecCnt = 0 }
            }
            $g = $map[$k]
            if ($null -eq $g.Fm0 -and $null -ne $w.Fm0) { $g.Fm0 = $w.Fm0; $g.Fm1 = $w.Fm1 }
            if ($null -eq $g.Fb0 -and $null -ne $w.Fb0) { $g.Fb0 = $w.Fb0; $g.Fb1 = $w.Fb1 }
            # 時刻の無い送信元（StartMs が $null）で、ある送信元の開始・終了を上書きしない
            if ($null -ne $w.StartMs -and ($null -eq $g.StartMs -or $w.StartMs -lt $g.StartMs)) { $g.StartMs = $w.StartMs; $g.Start = $w.Start }
            if ($null -ne $w.EndMs -and ($null -eq $g.EndMs -or $w.EndMs -gt $g.EndMs)) { $g.EndMs = $w.EndMs; $g.End = $w.End }
            if ($null -ne $w.Sec) { $g.SecSum += [double]$w.Sec; $g.SecCnt++ }
        }
    }
    $out = New-Object System.Collections.Generic.List[object]
    $sorted = @($map.Values | Sort-Object @{ Expression = { $_.Stage } }, @{ Expression = { if ($phOrd.ContainsKey($_.Phase)) { $phOrd[$_.Phase] } else { 9 } } }, @{ Expression = { $_.StartMs } })
    foreach ($g in $sorted) {
        # 区間の秒数は整数に丸めない（各送信元の秒数は START_MS / END_MS から求めた実際の秒数。Get-PerfWindows）
        $sec = if ($g.SecCnt -gt 0) { $g.SecSum / $g.SecCnt } elseif ($null -ne $g.EndMs -and $null -ne $g.StartMs) { ($g.EndMs - $g.StartMs) / 1000.0 } else { $null }
        $out.Add(@{ Stage = $g.Stage; Phase = $g.Phase; Fm0 = $g.Fm0; Fm1 = $g.Fm1; Fb0 = $g.Fb0; Fb1 = $g.Fb1
            Start = $g.Start; End = $g.End; Sec = $sec; StartMs = $g.StartMs; EndMs = $g.EndMs })
    }
    return , $out
}

# 複数の perf_minutely を時刻/分で揃え、API 列を統合して小計（SUB_M / SUB_B_* / SUB_B / TOTAL）を再計算する
function Merge-PerfMinutely($minutelyList, $mergedPlan, $D, $summaryRawList) {
    if (-not $minutelyList -or $minutelyList.Count -eq 0) { return $null }
    # API ごとの (Cat, Cont) 辞書を構築
    $apiMeta = @{}
    if ($D) {
        for ($k = 0; $k -lt $D.Labels.Count; $k++) {
            $inf = $D.LInfo[$k]
            if ($inf.Api) { $apiMeta[$inf.Api] = @{ Cat = [string]$inf.Cat; Cont = [string]$inf.Cont } }
        }
    }
    if ($summaryRawList) {
        foreach ($sl in $summaryRawList) {
            foreach ($r in $sl) {
                if ($r.RowType -eq 'API' -and $r.ApiId -and -not $apiMeta.ContainsKey($r.ApiId)) {
                    $apiMeta[$r.ApiId] = @{ Cat = [string]$r.Cat; Cont = [string]$r.Cont }
                }
            }
        }
    }
    if ($mergedPlan) {
        foreach ($pa in $mergedPlan.Apis) {
            if ($pa.Label -match '^([A-Za-z0-9]+)_') {
                $aid = $Matches[1]
                if (-not $apiMeta.ContainsKey($aid)) { $apiMeta[$aid] = @{ Cat = [string]$pa.Cat; Cont = [string]$pa.Cont } }
            }
        }
    }
    # API ごとに必要な送信元数を記録し、1 分値の欠損と実測 0 件を区別する。
    $apiSources = New-Object 'System.Collections.Generic.Dictionary[string,int]'
    $hasM = $false; $hasB = $false
    $bgContSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $firstTimes = New-Object System.Collections.Generic.List[datetime]
    foreach ($mm in $minutelyList) {
        $hd = @($mm.Header | ForEach-Object { $_.Trim() })
        for ($c = 4; $c -lt $hd.Length; $c++) {
            $cn = $hd[$c]
            if ($cn -eq 'SUB_M') { $hasM = $true }
            elseif ($cn -eq 'SUB_B') { $hasB = $true }
            elseif ($cn -like 'SUB_B_*') { $hasB = $true; if ($cn -ne 'SUB_B_-') { [void]$bgContSet.Add($cn.Substring(6)) } }
            elseif ($cn -eq 'TOTAL') { }
            elseif ($cn) {
                if ($apiSources.ContainsKey($cn)) { $apiSources[$cn]++ } else { $apiSources[$cn] = 1 }
                if ($apiMeta.ContainsKey($cn)) {
                    if ($apiMeta[$cn].Cat -eq '計測') { $hasM = $true }
                    elseif ($apiMeta[$cn].Cat -eq '背景') { $hasB = $true; if ($apiMeta[$cn].Cont -and $apiMeta[$cn].Cont -ne '-') { [void]$bgContSet.Add($apiMeta[$cn].Cont) } }
                }
            }
        }
        if ($mm.Rows.Count -gt 0 -and $mm.Rows[0].Length -gt 1) {
            $dt = [datetime]::MinValue
            if ([datetime]::TryParseExact([string]$mm.Rows[0][1].Trim(), 'yyyy/MM/dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) { $firstTimes.Add($dt) }
        }
    }
    $apiCols = @($apiSources.Keys | Sort-Object { Get-NaturalSortKey $_ })
    $bgConts = @($bgContSet | Sort-Object)
    # 開始時刻が 30 秒以内の同時実行なら MINUTE_NO で揃え、大きくずれている場合は分単位の実時刻（yyyy/MM/dd HH:mm）で揃える
    $alignByNo = $true
    if ($firstTimes.Count -ge 2) {
        $minT = $firstTimes[0]; $maxT = $firstTimes[0]
        foreach ($ft in $firstTimes) { if ($ft -lt $minT) { $minT = $ft }; if ($ft -gt $maxT) { $maxT = $ft } }
        if (($maxT - $minT).TotalSeconds -gt 30) { $alignByNo = $false }
    }
    $phPri = @{ 'EVAL' = 5; 'SETTLE' = 4; 'RAMP' = 3; 'TRANS' = 2; 'END' = 1 }
    $buckets = @{}
    foreach ($mm in $minutelyList) {
        $seenMinutes = @{}
        $hd = @($mm.Header | ForEach-Object { $_.Trim() })
        foreach ($row in $mm.Rows) {
            if ($row.Length -lt 4) { continue }
            $mNoStr = [string]$row[0].Trim()
            $mStartStr = [string]$row[1].Trim()
            $stgStr = [string]$row[2].Trim()
            $phStr = [string]$row[3].Trim()
            $dt = [datetime]::MinValue
            $hasDt = [datetime]::TryParseExact($mStartStr, 'yyyy/MM/dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$dt)
            $bKey = ''
            $sortKey = ''
            if ($alignByNo) {
                $mnInt = 0
                if (-not [int]::TryParse($mNoStr, [ref]$mnInt) -or $mnInt -lt 0) { continue }
                $bKey = 'NO:' + $mnInt
                $sortKey = $mnInt.ToString('00000000', $script:Inv)
            } elseif ($hasDt) {
                $bKey = 'DT:' + $dt.ToString('yyyy/MM/dd HH:mm', $script:Inv)
                $sortKey = $dt.ToString('yyyyMMddHHmm', $script:Inv)
            } else {
                $bKey = 'RAW:' + $mNoStr + '|' + $mStartStr
                $sortKey = $mNoStr.PadLeft(8, '0')
            }
            if ($seenMinutes.ContainsKey($bKey)) {
                Write-Warn '同じ送信元の perf_minutely に同一の分が重複しているため、1 分値は統合しません。'
                return $null
            }
            $seenMinutes[$bKey] = $true
            if (-not $buckets.ContainsKey($bKey)) {
                $buckets[$bKey] = @{ SortKey = $sortKey; StartStr = $mStartStr; StartDt = if ($hasDt) { $dt } else { $null }
                    Stage = $stgStr; Phase = $phStr; Counts = @{}; Valid = @{} }
            }
            $bk = $buckets[$bKey]
            if ($hasDt -and ($null -eq $bk.StartDt -or $dt -lt $bk.StartDt)) { $bk.StartDt = $dt; $bk.StartStr = $mStartStr }
            $pNew = if ($phPri.ContainsKey($phStr)) { $phPri[$phStr] } else { 0 }
            $pCur = if ($phPri.ContainsKey($bk.Phase)) { $phPri[$bk.Phase] } else { 0 }
            if ($pNew -gt $pCur) { $bk.Phase = $phStr; $bk.Stage = $stgStr }
            for ($c = 4; $c -lt $hd.Length -and $c -lt $row.Length; $c++) {
                $cn = $hd[$c]
                if (-not $apiSources.ContainsKey($cn)) { continue }
                $v = Get-MinuteCount $row[$c]
                if ($null -eq $v) { continue }
                if ($bk.Counts.ContainsKey($cn)) { $bk.Counts[$cn] += $v; $bk.Valid[$cn]++ }
                else { $bk.Counts[$cn] = $v; $bk.Valid[$cn] = 1 }
            }
        }
    }
    $header = New-Object System.Collections.Generic.List[string]
    foreach ($c in @('MINUTE_NO', 'MINUTE_START', 'STAGE_NO', 'PHASE')) { $header.Add($c) }
    foreach ($ac in $apiCols) { $header.Add($ac) }
    if ($hasM) { $header.Add('SUB_M') }
    foreach ($bc in $bgConts) { $header.Add('SUB_B_' + $bc) }
    if ($hasB) { $header.Add('SUB_B') }
    $header.Add('TOTAL')
    $rows = New-Object System.Collections.Generic.List[object]
    $seq = 1
    $missing = 0
    foreach ($bk in ($buckets.Values | Sort-Object { $_.SortKey })) {
        $rArr = New-Object System.Collections.Generic.List[string]
        $rArr.Add([string]$seq); $rArr.Add($bk.StartStr); $rArr.Add($bk.Stage); $rArr.Add($bk.Phase)
        $subM = 0L; $subB = 0L; $tot = 0L; $subBc = @{}
        foreach ($bc in $bgConts) { $subBc[$bc] = 0L }
        foreach ($ac in $apiCols) {
            $v = if ($bk.Valid[$ac] -eq $apiSources[$ac]) { $bk.Counts[$ac] } else { $null }
            $rArr.Add([string]$v)
            if ($null -eq $v) { $missing++; $tot = $null }
            elseif ($null -ne $tot) { $tot += $v }
            $cat = if ($apiMeta.ContainsKey($ac)) { $apiMeta[$ac].Cat } else { '' }
            $cont = if ($apiMeta.ContainsKey($ac)) { $apiMeta[$ac].Cont } else { '' }
            if ($cat -eq '計測') {
                if ($null -eq $v) { $subM = $null } elseif ($null -ne $subM) { $subM += $v }
            } elseif ($cat -eq '背景') {
                if ($null -eq $v) { $subB = $null } elseif ($null -ne $subB) { $subB += $v }
                if ($cont -and $subBc.ContainsKey($cont)) {
                    if ($null -eq $v) { $subBc[$cont] = $null } elseif ($null -ne $subBc[$cont]) { $subBc[$cont] += $v }
                }
            }
        }
        if ($hasM) { $rArr.Add([string]$subM) }
        foreach ($bc in $bgConts) { $rArr.Add([string]$subBc[$bc]) }
        if ($hasB) { $rArr.Add([string]$subB) }
        $rArr.Add([string]$tot)
        $rows.Add($rArr.ToArray())
        $seq++
    }
    if ($missing -gt 0) { Write-Warn ('perf_minutely の API 別の 1 分値に欠損または不正値が ' + $missing + ' 件あり、該当する値とその集計を空欄にしました。') }
    return @{ Header = $header.ToArray(); Rows = $rows }
}

# 複数の perf_summary から API 行を統合し、小計（SUB_M / SUB_B_* / SUB_B / CONT_* / TOTAL）と応答時間パーセンタイルを JTL から正確に再計算する
function Merge-PerfSummaries($summaryLists, $D, $mergedWindows, $mergedMinutely, [double]$tol) {
    if (-not $summaryLists -or $summaryLists.Count -eq 0) { return $null }
    $apiRowsRaw = New-Object System.Collections.Generic.List[object]
    foreach ($sl in $summaryLists) {
        foreach ($r in $sl) {
            if ($r.RowType -eq 'API') { $apiRowsRaw.Add($r) }
        }
    }
    if ($apiRowsRaw.Count -eq 0) { return $null }
    # JTL サンプルを整数キー配列 + Array.Sort で高速に集約し、正確なパーセンタイル・応答時間を算出する
    # （1 件ごとのスクリプトブロック呼び出し・文字列結合・List.Add を避ける）
    $jtlStats = @{}
    if ($D -and $D.Has.Perf -and $D.N -gt 0) {
        $phIxMap = @{ 'RAMP' = 1; 'SETTLE' = 2; 'EVAL' = 3; 'TRANS' = 4; 'END' = 5; 'OTHER' = 6 }
        $spKeyToIx = @{}
        $spKeysList = New-Object System.Collections.Generic.List[string]
        $spPairs = New-Object System.Collections.Generic.List[object]
        $apiOcc = @{}
        $maxValidSt = 0
        foreach ($r in $apiRowsRaw) {
            $stg0 = [int]$r.Stage; $ph0 = [string]$r.Phase
            $sp = [string]$stg0 + '|' + $ph0
            $phi = $phIxMap[$ph0]
            if ($stg0 -ge 1 -and $stg0 -le 10000 -and $null -ne $phi) {
                if (-not $spKeyToIx.ContainsKey($sp)) {
                    $spKeyToIx[$sp] = $spKeysList.Count
                    $spKeysList.Add($sp)
                    $spPairs.Add(@($stg0, [int]$phi))
                    if ($stg0 -gt $maxValidSt) { $maxValidSt = $stg0 }
                }
            }
            $ak0 = $sp + '|' + [string]$r.Label
            $prevOcc = $apiOcc[$ak0]
            $apiOcc[$ak0] = if ($null -eq $prevOcc) { 1 } else { [int]$prevOcc + 1 }
        }
        $S = $spKeysList.Count
        if ($S -gt 0) {
            $spLut = New-Object int[] (($maxValidSt + 1) * 8)
            for ($k = 0; $k -lt $spLut.Length; $k++) { $spLut[$k] = -1 }
            for ($si = 0; $si -lt $S; $si++) {
                $pr = $spPairs[$si]
                $spLut[($pr[0] * 8 + $pr[1])] = $si
            }
            $L = $D.Labels.Count
            $lbCat = New-Object int[] $L
            $lbCont = New-Object int[] $L
            $contMap = @{}
            $contNames = New-Object System.Collections.Generic.List[string]
            $rawMeta = @{}
            foreach ($r in $apiRowsRaw) {
                $rl = [string]$r.Label
                if ($rl -and -not $rawMeta.ContainsKey($rl)) { $rawMeta[$rl] = $r }
            }
            for ($li = 0; $li -lt $L; $li++) {
                $inf = $D.LInfo[$li]
                $ct = [string]$inf.Cat
                $cnm = [string]$inf.Cont
                if ((-not $ct -or -not $cnm) -and $rawMeta.ContainsKey($D.Labels[$li])) {
                    $rm0 = $rawMeta[$D.Labels[$li]]
                    if (-not $ct) { $ct = [string]$rm0.Cat }
                    if (-not $cnm) { $cnm = [string]$rm0.Cont }
                }
                $lbCat[$li] = if ($ct -eq '計測') { 0 } elseif ($ct -eq '背景') { 1 } else { -1 }
                if ($cnm -and $cnm -ne '-') {
                    $ci0 = $contMap[$cnm]
                    if ($null -eq $ci0) {
                        $ci0 = $contNames.Count
                        $contMap[$cnm] = $ci0
                        $contNames.Add($cnm)
                    }
                    $lbCont[$li] = [int]$ci0
                } else {
                    $lbCont[$li] = -1
                }
            }
            $C = $contNames.Count
            # 複数送信元にまたがる API 行だけ API 単位の JTL 再計算を行う
            $splitNames = New-Object System.Collections.Generic.List[string]
            $splitLut = $null
            foreach ($ak0 in $apiOcc.Keys) {
                if ([int]$apiOcc[$ak0] -gt 1) {
                    $p1 = $ak0.IndexOf('|'); $p2 = $ak0.IndexOf('|', $p1 + 1)
                    $sp0 = $ak0.Substring(0, $p2); $lb0 = $ak0.Substring($p2 + 1)
                    $si0 = $spKeyToIx[$sp0]
                    $li0 = 0
                    if ($null -ne $si0 -and $D.LabelIx.TryGetValue($lb0, [ref]$li0)) {
                        if ($null -eq $splitLut) {
                            $splitLut = New-Object int[] ($S * $L)
                            for ($k = 0; $k -lt $splitLut.Length; $k++) { $splitLut[$k] = -1 }
                        }
                        $splitLut[([int]$si0 * $L + $li0)] = $splitNames.Count
                        $splitNames.Add($sp0 + '|API|' + $lb0)
                    }
                }
            }
            $A_cnt = $splitNames.Count
            $zTot = $S; $zCat = $S * 2; $zCont = $S * $C
            $nTot = New-Object long[] $zTot; $sElT = New-Object double[] $zTot; $sLtT = New-Object double[] $zTot; $sCnT = New-Object double[] $zTot
            $mnT = New-Object int[] $zTot; $mxT = New-Object int[] $zTot
            for ($k = 0; $k -lt $zTot; $k++) { $mnT[$k] = [int]::MaxValue }
            $nCat = New-Object long[] $zCat; $sElC = New-Object double[] $zCat; $sLtC = New-Object double[] $zCat; $sCnC = New-Object double[] $zCat
            $mnC = New-Object int[] $zCat; $mxC = New-Object int[] $zCat
            for ($k = 0; $k -lt $zCat; $k++) { $mnC[$k] = [int]::MaxValue }
            $nSB = $null; $sElSB = $null; $sLtSB = $null; $sCnSB = $null; $mnSB = $null; $mxSB = $null
            $nCG = $null; $sElCG = $null; $sLtCG = $null; $sCnCG = $null; $mnCG = $null; $mxCG = $null
            if ($C -gt 0) {
                $nSB = New-Object long[] $zCont; $sElSB = New-Object double[] $zCont; $sLtSB = New-Object double[] $zCont; $sCnSB = New-Object double[] $zCont
                $mnSB = New-Object int[] $zCont; $mxSB = New-Object int[] $zCont
                $nCG = New-Object long[] $zCont; $sElCG = New-Object double[] $zCont; $sLtCG = New-Object double[] $zCont; $sCnCG = New-Object double[] $zCont
                $mnCG = New-Object int[] $zCont; $mxCG = New-Object int[] $zCont
                for ($k = 0; $k -lt $zCont; $k++) { $mnSB[$k] = [int]::MaxValue; $mnCG[$k] = [int]::MaxValue }
            }
            $nSp = $null; $sElS = $null; $sLtS = $null; $sCnS = $null; $mnS = $null; $mxS = $null
            if ($A_cnt -gt 0) {
                $nSp = New-Object long[] $A_cnt; $sElS = New-Object double[] $A_cnt; $sLtS = New-Object double[] $A_cnt; $sCnS = New-Object double[] $A_cnt
                $mnS = New-Object int[] $A_cnt; $mxS = New-Object int[] $A_cnt
                for ($k = 0; $k -lt $A_cnt; $k++) { $mnS[$k] = [int]::MaxValue }
            }
            $n = [int]$D.N
            $stA = $D.St.ToArray(); $phA = $D.Ph.ToArray(); $liA = $D.Li.ToArray()
            $elA = $D.El.ToArray(); $ltA = $D.Lt.ToArray(); $cnA = $D.Cn.ToArray()
            $kTot = New-Object int[] $n
            $kCat = New-Object int[] $n
            $kSB = if ($C -gt 0) { New-Object int[] $n } else { $null }
            $kCG = if ($C -gt 0) { New-Object int[] $n } else { $null }
            $kSp = if ($A_cnt -gt 0) { New-Object int[] $n } else { $null }
            $elF = New-Object int[] $n
            $m = 0
            for ($i = 0; $i -lt $n; $i++) {
                $sv = $stA[$i]; $pv = $phA[$i]
                if ($sv -lt 1 -or $sv -gt $maxValidSt -or $pv -lt 1 -or $pv -ge 7) { continue }
                $si = $spLut[($sv * 8 + $pv)]
                if ($si -lt 0) { continue }
                $li = $liA[$i]; $el = $elA[$i]; $lt = $ltA[$i]; $cn = $cnA[$i]
                $elF[$m] = $el
                $kTot[$m] = $si
                $nTot[$si]++; $sElT[$si] += $el; $sLtT[$si] += $lt; $sCnT[$si] += $cn
                if ($el -lt $mnT[$si]) { $mnT[$si] = $el }
                if ($el -gt $mxT[$si]) { $mxT[$si] = $el }
                $catI = $lbCat[$li]
                if ($catI -ge 0) {
                    $qi = $si * 2 + $catI
                    $kCat[$m] = $qi
                    $nCat[$qi]++; $sElC[$qi] += $el; $sLtC[$qi] += $lt; $sCnC[$qi] += $cn
                    if ($el -lt $mnC[$qi]) { $mnC[$qi] = $el }
                    if ($el -gt $mxC[$qi]) { $mxC[$qi] = $el }
                } else { $kCat[$m] = -1 }
                if ($C -gt 0) {
                    $ci = $lbCont[$li]
                    if ($ci -ge 0) {
                        $gi = $si * $C + $ci
                        $kCG[$m] = $gi
                        $nCG[$gi]++; $sElCG[$gi] += $el; $sLtCG[$gi] += $lt; $sCnCG[$gi] += $cn
                        if ($el -lt $mnCG[$gi]) { $mnCG[$gi] = $el }
                        if ($el -gt $mxCG[$gi]) { $mxCG[$gi] = $el }
                        if ($catI -eq 1) {
                            $kSB[$m] = $gi
                            $nSB[$gi]++; $sElSB[$gi] += $el; $sLtSB[$gi] += $lt; $sCnSB[$gi] += $cn
                            if ($el -lt $mnSB[$gi]) { $mnSB[$gi] = $el }
                            if ($el -gt $mxSB[$gi]) { $mxSB[$gi] = $el }
                        } else { $kSB[$m] = -1 }
                    } else { $kCG[$m] = -1; $kSB[$m] = -1 }
                }
                if ($A_cnt -gt 0) {
                    $ai = $splitLut[($si * $L + $li)]
                    $kSp[$m] = $ai
                    if ($ai -ge 0) {
                        $nSp[$ai]++; $sElS[$ai] += $el; $sLtS[$ai] += $lt; $sCnS[$ai] += $cn
                        if ($el -lt $mnS[$ai]) { $mnS[$ai] = $el }
                        if ($el -gt $mxS[$ai]) { $mxS[$ai] = $el }
                    }
                }
                $m++
            }
            $stA = $null; $phA = $null; $liA = $null; $elA = $null; $ltA = $null; $cnA = $null
            if ($m -gt 0) {
                $vals = New-Object int[] $m
                $fillStats = {
                    param([int[]]$keys, [long[]]$cnt, [double[]]$sumE, [double[]]$sumL, [double[]]$sumC, [int[]]$mn, [int[]]$mx, [string[]]$names)
                    [Array]::Copy($elF, 0, $vals, 0, $m)
                    [Array]::Sort($keys, $vals, 0, $m)
                    $pos = $m - [int][System.Linq.Enumerable]::Sum($cnt)
                    for ($k = 0; $k -lt $names.Length; $k++) {
                        $c = [int]$cnt[$k]
                        if ($c -le 0) { continue }
                        if ($c -gt 1) { [Array]::Sort($vals, $pos, $c) }
                        $jtlStats[$names[$k]] = @{
                            N = [long]$c; Avg = ($sumE[$k] / $c); Min = [double]$mn[$k]; Max = [double]$mx[$k]
                            P50 = (PctOf $vals $pos $c 50); P90 = (PctOf $vals $pos $c 90)
                            P95 = (PctOf $vals $pos $c 95); P99 = (PctOf $vals $pos $c 99)
                            AvgLat = ($sumL[$k] / $c); AvgCon = ($sumC[$k] / $c)
                        }
                        $pos += $c
                    }
                }
                $totNm = New-Object string[] $zTot
                $catNm = New-Object string[] $zCat
                for ($si = 0; $si -lt $S; $si++) {
                    $sp0 = $spKeysList[$si]
                    $totNm[$si] = $sp0 + '|TOTAL'
                    $catNm[$si * 2] = $sp0 + '|SUB_M'
                    $catNm[$si * 2 + 1] = $sp0 + '|SUB_B'
                }
                & $fillStats $kTot $nTot $sElT $sLtT $sCnT $mnT $mxT $totNm
                & $fillStats $kCat $nCat $sElC $sLtC $sCnC $mnC $mxC $catNm
                if ($C -gt 0) {
                    $sbNm = New-Object string[] $zCont
                    $cgNm = New-Object string[] $zCont
                    for ($si = 0; $si -lt $S; $si++) {
                        $sp0 = $spKeysList[$si]
                        for ($ci = 0; $ci -lt $C; $ci++) {
                            $cnm = $contNames[$ci]
                            $sbNm[$si * $C + $ci] = $sp0 + '|SUB_B_' + $cnm
                            $cgNm[$si * $C + $ci] = $sp0 + '|CONT_' + $cnm
                        }
                    }
                    & $fillStats $kSB $nSB $sElSB $sLtSB $sCnSB $mnSB $mxSB $sbNm
                    & $fillStats $kCG $nCG $sElCG $sLtCG $sCnCG $mnCG $mxCG $cgNm
                }
                if ($A_cnt -gt 0) {
                    & $fillStats $kSp $nSp $sElS $sLtS $sCnS $mnS $mxS ($splitNames.ToArray())
                }
            }
        }
    }
    # 1 分値（mergedMinutely）から評価区間の PER_MIN_* を算出する補助
    $calcPm = {
        param([int]$stage, [string]$winStart, [string]$winEnd, [string]$colKey, [string]$contFilter, $apiMetaMap, $pmTgt)
        if (-not $mergedMinutely -or $mergedMinutely.Rows.Count -eq 0) { return @($null, $null, $null, $null) }
        $wsDt = [datetime]::MinValue; $weDt = [datetime]::MinValue
        $hasW = ([datetime]::TryParseExact($winStart, 'yyyy/MM/dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$wsDt) -and
                 [datetime]::TryParseExact($winEnd, 'yyyy/MM/dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$weDt))
        $hd = @($mergedMinutely.Header | ForEach-Object { $_.Trim() })
        $ix = [Array]::IndexOf($hd, $colKey)
        $vals = New-Object System.Collections.Generic.List[double]
        foreach ($mr in $mergedMinutely.Rows) {
            if ($mr.Length -lt 4) { continue }
            $dt = [datetime]::MinValue
            $okDt = [datetime]::TryParseExact([string]$mr[1].Trim(), 'yyyy/MM/dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$dt)
            $inWin = $false
            if ($hasW -and $okDt) { $inWin = ($dt -ge $wsDt -and $dt.AddMinutes(1) -le $weDt) }
            elseif ([string]$mr[2].Trim() -eq [string]$stage -and [string]$mr[3].Trim() -eq 'EVAL') { $inWin = $true }
            if (-not $inWin) { continue }
            if ($ix -ge 0 -and $ix -lt $mr.Length) {
                $v = Get-MinuteCount ([string]$mr[$ix]); if ($null -ne $v) { $vals.Add([double]$v) }
            } elseif ($contFilter) {
                $s0 = 0.0; $any0 = $false
                for ($c = 4; $c -lt $hd.Length; $c++) {
                    $cn = $hd[$c]
                    if ($apiMetaMap.ContainsKey($cn) -and $apiMetaMap[$cn] -eq $contFilter) {
                        if ($c -ge $mr.Length) { $any0 = $false; break }
                        $v = Get-MinuteCount ([string]$mr[$c])
                        if ($null -eq $v) { $any0 = $false; break }
                        $s0 += [double]$v; $any0 = $true
                    }
                }
                if ($any0) { $vals.Add($s0) }
            }
        }
        if ($vals.Count -eq 0) { return @($null, $null, $null, $null) }
        $mnV = [System.Linq.Enumerable]::Min([double[]]$vals.ToArray())
        $mxV = [System.Linq.Enumerable]::Max([double[]]$vals.ToArray())
        $devV = $null
        if ($null -ne $pmTgt -and $pmTgt -gt 0) {
            $maxD = 0.0
            foreach ($v in $vals) { $d0 = [Math]::Round([Math]::Abs($v - $pmTgt) / $pmTgt * 100.0, 12); if ($d0 -gt $maxD) { $maxD = $d0 } }
            $devV = $maxD
        }
        return @($pmTgt, $mnV, $mxV, $devV)
    }
    # JTL と集計 CSV の件数が一致する区間だけ、JTL の全件で応答時間を計算し直す。
    $mergeRows = {
        param($members, [string]$statKey, [string]$id, [string]$contFilter)
        $result = Get-PerfTotal $members $ph $tol
        $stat = $jtlStats[$statKey]
        if ($null -ne $stat -and $stat.N -eq $result.ActualCount) {
            foreach ($key in @('Avg', 'Min', 'Max', 'P50', 'P90', 'P95', 'P99')) { $result[$key] = $stat[$key] }
            if ($D.Has.Latency) { $result.AvgLat = $stat.AvgLat }
            if ($D.Has.Connect) { $result.AvgCon = $stat.AvgCon }
        }
        $pmT = if ($result.TargetTps -gt 0) { $result.TargetTps * 60.0 } else { $null }
        if ($ph -eq 'EVAL') {
            $pm = & $calcPm $stg $winStart $winEnd $id $contFilter $apiContMap $pmT
            $result.PmTarget = $pm[0]; $result.PmMin = $pm[1]; $result.PmMax = $pm[2]; $result.PmDev = $pm[3]
        }
        $result.Stage = $stg; $result.WinStart = $winStart; $result.WinEnd = $winEnd; $result.WinSec = $winSec
        $result.ApiId = $id; $result.Source = 'perf_summary(merged)'
        return $result
    }
    $winMap = @{}
    if ($mergedWindows) { foreach ($w in $mergedWindows) { $winMap[([string]$w.Stage + '|' + [string]$w.Phase)] = $w } }
    $phOrd = @{ 'RAMP' = 1; 'SETTLE' = 2; 'EVAL' = 3; 'TRANS' = 4; 'END' = 5 }
    $bySp = @{}
    foreach ($r in $apiRowsRaw) {
        $sp = [string]$r.Stage + '|' + [string]$r.Phase
        if (-not $bySp.ContainsKey($sp)) { $bySp[$sp] = New-Object System.Collections.Generic.List[object] }
        $bySp[$sp].Add($r)
    }
    $spKeys = @($bySp.Keys | Sort-Object @{ Expression = { [int](($_ -split '\|')[0]) } }, @{ Expression = { $p = ($_ -split '\|')[1]; if ($phOrd.ContainsKey($p)) { $phOrd[$p] } else { 9 } } })
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($sp in $spKeys) {
        $parts = $sp -split '\|'; $stg = [int]$parts[0]; $ph = $parts[1]
        $list = $bySp[$sp]
        $mw = $winMap[$sp]
        $winStart = if ($mw) { $mw.Start } else { ($list | Sort-Object WinStart | Select-Object -First 1).WinStart }
        $winEnd = if ($mw) { $mw.End } else { ($list | Sort-Object WinEnd -Descending | Select-Object -First 1).WinEnd }
        $winSec = if ($mw -and $null -ne $mw.Sec) { [double]$mw.Sec } else {
            $wsArr = @($list | Where-Object { $null -ne $_.WinSec } | ForEach-Object { [double]$_.WinSec })
            if ($wsArr.Count -gt 0) { [System.Linq.Enumerable]::Average([double[]]$wsArr) } else { $null }
        }
        # API 行をラベル単位で統合（通常は 1 ZIP に 1 API だが、同一 API の複数サーバ分割にも対応）
        $byApi = @{}
        foreach ($r in $list) {
            $ak = if ($r.Label) { $r.Label } else { $r.ApiId }
            if (-not $byApi.ContainsKey($ak)) { $byApi[$ak] = New-Object System.Collections.Generic.List[object] }
            $byApi[$ak].Add($r)
        }
        $apiOut = New-Object System.Collections.Generic.List[object]
        $apiContMap = @{}
        foreach ($ak in ($byApi.Keys | Sort-Object { Get-NaturalSortKey $_ })) {
            $grp = $byApi[$ak]
            if ($grp.Count -eq 1) {
                $r0 = $grp[0]
                $clone = @{}
                foreach ($k0 in $r0.Keys) { $clone[$k0] = $r0[$k0] }
                $clone.WinStart = $winStart; $clone.WinEnd = $winEnd
                if ($null -eq $clone.WinSec) { $clone.WinSec = $winSec }
                $apiOut.Add($clone)
                if ($clone.ApiId -and $clone.Cont) { $apiContMap[$clone.ApiId] = $clone.Cont }
            } else {
                $r0 = $grp[0]
                $combined = & $mergeRows $grp ($sp + '|API|' + $r0.Label) $r0.ApiId ''
                $combined.RowType = 'API'; $combined.Cont = $r0.Cont; $combined.Cat = $r0.Cat
                $combined.Label = $r0.Label; $combined.Factor = $r0.Factor
                $apiOut.Add($combined)
                if ($r0.ApiId -and $r0.Cont) { $apiContMap[$r0.ApiId] = $r0.Cont }
            }
        }
        foreach ($ar in $apiOut) { $out.Add($ar) }
        # ---- 小計（Z01 と同じ構成: SUB_M / SUB_B_<cont> / SUB_B / CONT_<cont> / TOTAL）を再計算
        $mApis = @($apiOut | Where-Object { $_.Cat -eq '計測' })
        $bApis = @($apiOut | Where-Object { $_.Cat -eq '背景' })
        $bConts = @($bApis | Where-Object { $_.Cont -and $_.Cont -ne '-' } | ForEach-Object { $_.Cont } | Sort-Object -Unique)
        $allConts = @($apiOut | Where-Object { $_.Cont -and $_.Cont -ne '-' } | ForEach-Object { $_.Cont } | Sort-Object -Unique)
        $oneCont = { param($arr) $u = @($arr | Where-Object { $_.Cont -and $_.Cont -ne '-' } | ForEach-Object { $_.Cont } | Select-Object -Unique); if ($u.Count -eq 1) { return $u[0] }; return '-' }
        $fmVal = if ($mw -and $ph -eq 'RAMP' -and $null -ne $mw.Fm1) { $mw.Fm1 / 2.0 } elseif ($mw -and $null -ne $mw.Fm0 -and $null -ne $mw.Fm1) { ($mw.Fm0 + $mw.Fm1) / 2.0 } elseif ($mApis.Count -gt 0) { $mApis[0].Factor } else { $null }
        $fbVal = if ($mw -and $ph -eq 'RAMP' -and $null -ne $mw.Fb1) { $mw.Fb1 / 2.0 } elseif ($mw -and $null -ne $mw.Fb0 -and $null -ne $mw.Fb1) { ($mw.Fb0 + $mw.Fb1) / 2.0 } elseif ($bApis.Count -gt 0) { $bApis[0].Factor } else { $null }
        $subSpecs = New-Object System.Collections.Generic.List[object]
        if ($mApis.Count -gt 0) { $subSpecs.Add(@{ Key = 'SUB_M'; Cont = (& $oneCont $mApis); Cat = '計測'; Label = '【小計】計測API'; Factor = $fmVal; Rows = $mApis; ContFilter = '' }) }
        foreach ($bc in $bConts) { $subSpecs.Add(@{ Key = ('SUB_B_' + $bc); Cont = $bc; Cat = '背景'; Label = ('【小計】背景負荷 ' + $bc); Factor = $fbVal; Rows = @($bApis | Where-Object { $_.Cont -eq $bc }); ContFilter = '' }) }
        if ($bApis.Count -gt 0) { $subSpecs.Add(@{ Key = 'SUB_B'; Cont = (& $oneCont $bApis); Cat = '背景'; Label = '【小計】背景負荷 合計'; Factor = $fbVal; Rows = $bApis; ContFilter = '' }) }
        foreach ($ac in $allConts) { $subSpecs.Add(@{ Key = ('CONT_' + $ac); Cont = $ac; Cat = '-'; Label = ('【グループ計】' + $ac + '（計測+背景）'); Factor = $null; Rows = @($apiOut | Where-Object { $_.Cont -eq $ac }); ContFilter = $ac }) }
        $allRowsArr = $apiOut.ToArray()
        $subSpecs.Add(@{ Key = 'TOTAL'; Cont = '-'; Cat = '-'; Label = '【総合計】全API'; Factor = $null; Rows = $allRowsArr; ContFilter = '' })
        foreach ($ss in $subSpecs) {
            $mem = $ss.Rows
            if ($mem.Count -eq 0) { continue }
            $subtotal = & $mergeRows $mem ($sp + '|' + $ss.Key) $ss.Key $ss.ContFilter
            $subtotal.RowType = 'SUBTOTAL'; $subtotal.Cont = $ss.Cont; $subtotal.Cat = $ss.Cat
            $subtotal.Label = $ss.Label; $subtotal.Factor = $ss.Factor
            $out.Add($subtotal)
        }
    }
    return , $out
}

# 複数の HTML レポート statistics.json を統合する（全 ZIP に揃っている場合のみ照合用 Total を返す）
function Merge-Statistics($statsList, [int]$expectedCount) {
    if (-not $statsList -or $statsList.Count -ne $expectedCount) { return $null }
    $totN = 0L; $totErr = 0L
    foreach ($st in $statsList) {
        if (-not $st.ContainsKey('Total')) { return $null }
        $totN += [long]$st['Total'].N
        $totErr += [long]$st['Total'].Err
    }
    $map = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    $map['Total'] = @{ N = $totN; Err = $totErr }
    return $map
}

# マージレポートの既定ベース名（拡張子なし）を作る
function Get-MergedDefaultBaseName($zipInfos, [string]$customBaseName = '') {
    if (-not [string]::IsNullOrWhiteSpace($customBaseName)) {
        $stem = [System.IO.Path]::GetFileNameWithoutExtension($customBaseName.Trim())
        $safeC = [regex]::Replace($stem, '[\\/:*?"<>|\s]+', '_').Trim('_')
        if ($safeC) { return $safeC }
    }
    $pat = ''
    $minDt = $null
    $cnt = 0
    foreach ($z in $zipInfos) {
        $cnt++
        if (-not $pat -and $z.Pattern) {
            if ($z.Pattern -match '^([A-Za-z0-9_]+)') { $pat = $Matches[1] }
        }
        if ($z.ExecTime -and ($null -eq $minDt -or $z.ExecTime -lt $minDt)) { $minDt = $z.ExecTime }
    }
    $dtStr = if ($minDt) { $minDt.ToString('yyyyMMdd_HHmmss', $script:Inv) } else { (Get-Date).ToString('yyyyMMdd_HHmmss', $script:Inv) }
    $base = 'JMeter_Report_Merged_'
    if ($pat) { $base += $pat + '_' }
    $base += $dtStr + '_' + $cnt + 'zips'
    if ($base.Length -gt 120) { $base = $base.Substring(0, 120).TrimEnd('_') }
    return $base
}

# マージ出力先のファイルパスを決定する
function Resolve-MergedOutputPath($zipInfos, [string]$outputTarget, [string]$customBaseName = '') {
    $rawTarget = if ($outputTarget) { $outputTarget.Trim() } else { '' }
    $hadTrailingQuote = $rawTarget.EndsWith('"')
    $target = $rawTarget.TrimEnd('"')
    if (-not $target) { $target = Get-DefaultOutputDir }
    $fullTarget = FullPath $target
    $isExistingDir = Test-Path -LiteralPath $fullTarget -PathType Container
    $isExplicitXlsx = (-not $hadTrailingQuote) -and (-not $isExistingDir) -and (-not $target.EndsWith('\')) -and (-not $target.EndsWith('/')) -and
                      ([System.IO.Path]::GetExtension($target).Equals('.xlsx', [System.StringComparison]::OrdinalIgnoreCase))
    if ($isExplicitXlsx) {
        $outPath = $fullTarget
    } else {
        $outDir = $fullTarget.TrimEnd('\', '/')
        if (-not $outDir -or $outDir -match '^[A-Za-z]:$') { $outDir = $fullTarget }
        $base = Get-MergedDefaultBaseName $zipInfos $customBaseName
        $outPath = Join-Path $outDir ($base + '.xlsx')
    }
    $dirName = [System.IO.Path]::GetDirectoryName($outPath)
    $itemsPath = Join-Path $dirName ([System.IO.Path]::GetFileNameWithoutExtension($outPath) + '_Items.xlsx')
    return @{ OutPath = $outPath; ItemsPath = $itemsPath }
}

# 複数の結果 ZIP を展開・マージして、通常レポートと同じ形式の Excel レポートを作成する
function Invoke-MergedZipReport([string[]]$ZipPaths, [string]$TargetOut = $OutFile, [string]$CustomBaseName = '') {
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $resolvedZips = Resolve-UniqueZipPaths $ZipPaths
    $expanded = $resolvedZips.Paths
    if ($resolvedZips.Duplicates.Count -gt 0) {
        Write-Warn ('重複して指定された同一の ZIP パスを除外しました（' + $resolvedZips.Duplicates.Count + ' 件）: ' + (($resolvedZips.Duplicates | Select-Object -First 5) -join ', '))
    }
    if ($expanded.Count -lt 2) {
        if ($resolvedZips.Duplicates.Count -gt 0) {
            throw (New-ToolError '重複する同一の ZIP パスを除くとマージ対象が 2 つ未満です。異なる ZIP ファイルを 2 つ以上指定してください（-MergeZip zip1.zip,zip2.zip ...）。')
        }
        throw (New-ToolError 'マージ対象の ZIP ファイルを 2 つ以上指定してください（-MergeZip zip1.zip,zip2.zip ...）。')
    }
    $tmpRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('jmeter_report_merge_' + [Guid]::NewGuid().ToString('N').Substring(0, 12))
    [void][System.IO.Directory]::CreateDirectory($tmpRoot)
    try {
        Write-Info ('複数 ZIP のマージを開始します（' + $expanded.Count + ' 件）')
        $D = New-Data
        $D.SourceCount = $expanded.Count
        $D.MaxErrSamples = [Math]::Min(2000, 200 * $expanded.Count)
        $mergedFiles = New-Object System.Collections.Generic.List[object]
        $mergedSources = New-Object System.Collections.Generic.List[object]
        $logItems = New-Object System.Collections.Generic.List[object]
        $errXmlItems = New-Object System.Collections.Generic.List[object]
        $apiLogItems = New-Object System.Collections.Generic.List[object]
        $plans = New-Object System.Collections.Generic.List[object]
        $winLists = New-Object System.Collections.Generic.List[object]
        $summaryLists = New-Object System.Collections.Generic.List[object]
        $minutelyLists = New-Object System.Collections.Generic.List[object]
        $statsList = New-Object System.Collections.Generic.List[object]
        $cmdsMerged = New-Object System.Collections.Generic.List[string]
        $propsMerged = @{}
        $jtlNames = New-Object System.Collections.Generic.List[string]
        $runIds = New-Object System.Collections.Generic.List[string]
        $zipMetaInfos = New-Object System.Collections.Generic.List[object]
        $firstJmxInfo = $null
        $isPerf = $false
        $apT = 500; $apF = 1500; $apSrc = 'JMeter の既定値'
        $srcIdx = 0
        foreach ($zp in $expanded) {
            $fi = Get-Item -LiteralPath $zp -ErrorAction SilentlyContinue
            if ($null -eq $fi) { throw (New-ToolError ('ZIP ファイルが見つかりません: ' + $zp)) }
            $zMeta = Inspect-ResultZip $zp
            $zipMetaInfos.Add($zMeta)
            $subDir = Join-Path $tmpRoot ('zip_' + $srcIdx.ToString('000', $script:Inv))
            Write-Info ([string]::Format($script:Inv, '  [{0}/{1}] 展開: {2}', ($srcIdx + 1), $expanded.Count, $fi.Name))
            $resDir = Expand-ResultZipSafe $zp $subDir
            $inp = Find-Inputs $resDir
            $tag = [System.IO.Path]::GetFileNameWithoutExtension($fi.Name)
            if ($inp.RunId) { $runIds.Add($inp.RunId) }
            # jmeter.log
            $lg = $null
            if ($inp.Log) {
                try {
                    $lg = Read-JMeterLog $inp.Log
                    $logItems.Add(@{ Tag = $tag; Name = [System.IO.Path]::GetFileName($inp.Log); Log = $lg })
                    if (-not $firstJmxInfo -and $lg.Jmx) { $firstJmxInfo = Read-JmxInfo $lg.Jmx $inp.Dir }
                    $sep = [System.IO.Path]::DirectorySeparatorChar
                    foreach ($pf in $lg.PropFiles) {
                        $pfLeaf = [System.IO.Path]::GetFileName($pf.Replace('\', $sep).Replace('/', $sep))
                        $cands = @($pf, (Join-Path $inp.Dir $pfLeaf), (Join-Path (Join-Path $inp.Dir ('..' + $sep + '..' + $sep + 'props')) $pfLeaf))
                        foreach ($cf in $cands) { if (Test-Path -LiteralPath $cf -PathType Leaf) { $h = Read-PropFile $cf; foreach ($k in $h.Keys) { if (-not $propsMerged.ContainsKey($k)) { $propsMerged[$k] = $h[$k] } }; break } }
                    }
                    foreach ($k in $lg.Props.Keys) { $propsMerged[[string]$k] = [string]$lg.Props[$k] }
                } catch { Write-Warn ('[' + $tag + '] jmeter.log を読み込めません: ' + $_.Exception.Message) }
            }
            # Apdex（最初の ZIP の設定を採用）
            if ($srcIdx -eq 0) {
                $x = 0
                if ($propsMerged.ContainsKey('jmeter.reportgenerator.apdex_satisfied_threshold') -and [int]::TryParse($propsMerged['jmeter.reportgenerator.apdex_satisfied_threshold'], [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$x) -and $x -gt 0) { $apT = $x; $apSrc = 'プロパティの値' }
                if ($propsMerged.ContainsKey('jmeter.reportgenerator.apdex_tolerated_threshold') -and [int]::TryParse($propsMerged['jmeter.reportgenerator.apdex_tolerated_threshold'], [System.Globalization.NumberStyles]::Integer, $script:Inv, [ref]$x) -and $x -gt 0) { $apF = $x; $apSrc = 'プロパティの値' }
                if ($ApdexSatisfied -gt 0) { $apT = $ApdexSatisfied; $apSrc = 'パラメータで指定' }
                if ($ApdexTolerated -gt 0) { $apF = $ApdexTolerated; $apSrc = 'パラメータで指定' }
                if ($apF -lt $apT) { $apF = [long]$apT * 3 }
                $D.ApdexT = $apT; $D.ApdexF = $apF
            }
            # perf 構成ファイル
            $pl = $null
            if ($inp.Plan) { try { $pl = Read-PerfPlan $inp.Plan; $plans.Add($pl) } catch { Write-Warn ('[' + $tag + '] perf_plan を読み込めません: ' + $_.Exception.Message) } }
            if ($inp.Windows) { try { $winLists.Add((Get-PerfWindows (ConvertTo-Records (Read-CsvRows $inp.Windows)))) } catch { Write-Warn ('[' + $tag + '] perf_windows を読み込めません: ' + $_.Exception.Message) } }
            if ($inp.Summary) { try { $summaryLists.Add((Get-PerfRows (ConvertTo-Records (Read-CsvRows $inp.Summary)) $pl)) } catch { Write-Warn ('[' + $tag + '] perf_summary を読み込めません: ' + $_.Exception.Message) } }
            if ($inp.Minutely) {
                try { $mr = Read-CsvRows $inp.Minutely; if ($mr.Count -gt 1) { $minutelyLists.Add(@{ Header = $mr[0]; Rows = $mr.GetRange(1, $mr.Count - 1) }) } }
                catch { Write-Warn ('[' + $tag + '] perf_minutely を読み込めません: ' + $_.Exception.Message) }
            }
            if ($inp.Cmds) {
                try {
                    $cmdsMerged.Add('# ---- [' + $fi.Name + '] ----')
                    foreach ($cl in (Read-AllText $inp.Cmds).Replace("`r", '').Split([char]10)) { if ($cl.Trim()) { $cmdsMerged.Add($cl) } }
                } catch { }
            }
            # JTL / 結果ログ読み込み
            $nBefore = [long]$D.N
            $errBefore = 0L; for ($lk = 0; $lk -lt $D.LErr.Count; $lk++) { $errBefore += $D.LErr[$lk] }
            $apiLogObj = $null
            if ($inp.Jtl) {
                $jtlNames.Add('[' + $tag + '] ' + [System.IO.Path]::GetFileName($inp.Jtl))
                if (Test-XmlFile $inp.Jtl) { [void](Read-SampleXml $inp.Jtl $D 0 $srcIdx) } else { Read-JtlCsv $inp.Jtl $D $srcIdx }
            } elseif ($inp.ApiLog) {
                $jtlNames.Add('[' + $tag + '] api_result.log')
                $apiLogObj = Read-ApiResultLog $inp.ApiLog $D 50 $srcIdx
            } else {
                throw (New-ToolError ('ZIP 内に JTL / api_result.log がありません: ' + $fi.Name))
            }
            $nThis = [long]$D.N - $nBefore
            $errAfter = 0L; for ($lk = 0; $lk -lt $D.LErr.Count; $lk++) { $errAfter += $D.LErr[$lk] }
            $errThis = $errAfter - $errBefore
            # エラー詳細
            $exXml = $null
            if ($inp.ErrXml) {
                try {
                    $exXml = Read-SampleXml $inp.ErrXml $null 50
                    $errXmlItems.Add($exXml)
                } catch { Write-Warn ('[' + $tag + '] error_detail.xml を読み込めません: ' + $_.Exception.Message) }
            }
            if ($inp.ApiLog -and -not $apiLogObj) {
                try { $apiLogObj = Read-ApiResultLog $inp.ApiLog $null 50 } catch { Write-Warn ('[' + $tag + '] api_result.log を読み込めません: ' + $_.Exception.Message) }
            }
            if ($apiLogObj) { $apiLogItems.Add($apiLogObj) }
            if ($inp.Stats) { try { $statsList.Add((Read-Statistics $inp.Stats)) } catch { Write-Warn ('[' + $tag + '] statistics.json を読み込めません: ' + $_.Exception.Message) } }
            if ($D.Has.Perf -or $inp.Summary -or $inp.Plan -or $inp.Windows -or $inp.Minutely) { $isPerf = $true }
            # 入力ファイル一覧（ZIP タグ付きで記録）
            foreach ($f in $inp.Files) {
                $rowsTxt = $f.Rows
                if ($f.Path -eq $inp.Jtl) { $rowsTxt = (N0 $nThis) + ' 件' }
                elseif ($f.Path -eq $inp.ErrXml -and $exXml) { $rowsTxt = (N0 $exXml.Count) + ' 件' }
                elseif ($f.Path -eq $inp.ApiLog -and $apiLogObj) { $rowsTxt = (N0 $apiLogObj.Total) + ' 件' }
                $mergedFiles.Add(@{ Kind = $f.Kind; Path = $f.Path; Name = ('[' + $fi.Name + '] ' + $f.Name); Size = $f.Size; Time = $f.Time; Use = $f.Use; Rows = $rowsTxt })
            }
            $tgtSum = $zMeta.TargetSummary
            if (-not $tgtSum -and $lg -and $lg.Props.Contains('SEND_ONLY')) { $tgtSum = 'SEND_ONLY=' + [string]$lg.Props['SEND_ONLY'] }
            if (-not $tgtSum) { $tgtSum = $inp.RunId }
            $mergedSources.Add(@{
                FileName = $fi.Name; ZipPath = $fi.FullName; ZipSize = [long]$fi.Length; ZipTime = $fi.LastWriteTime
                RunId = $inp.RunId; TargetSummary = $tgtSum; SampleCount = $nThis; ErrCount = $errThis
            })
            $srcIdx++
        }
        $D.Source = ($expanded.Count.ToString() + ' 件の ZIP（' + (($jtlNames | Select-Object -First 4) -join ' / ') + $(if ($jtlNames.Count -gt 4) { ' ほか' } else { '' }) + '）')
        Write-Info ([string]::Format($script:Inv, 'マージ集計対象: {0:N0} 件・{1} API（{2} 件の ZIP から読み込み）', $D.N, $D.Labels.Count, $expanded.Count))
        if ($D.Bad -gt 0) { Write-Warn ('読み込めない行が ' + $D.Bad + ' 行ありました（集計から除外）') }

        $log = Merge-JMeterLogs $logItems (Get-SummariserInterval $propsMerged)
        $plan = Merge-PerfPlans $plans
        $windows = Merge-PerfWindows $winLists
        $tol = 5.0
        if ($propsMerged.ContainsKey('TOLERANCE_PCT')) { $tv = ParseD $propsMerged['TOLERANCE_PCT']; if ($null -ne $tv -and $tv -ge 0) { $tol = $tv } }
        if ($log) { foreach ($line in $log.Perf) { if ($line -match '許容 ±([0-9.]+)%') { $tv = ParseD $Matches[1]; if ($null -ne $tv -and $tv -ge 0) { $tol = $tv; break } } } }
        $minutely = $null
        if ($minutelyLists.Count -eq $expanded.Count) {
            $minutely = Merge-PerfMinutely $minutelyLists $plan $D $summaryLists
        } elseif ($minutelyLists.Count -gt 0) {
            Write-Warn ('1 分値を統合できません。有効な perf_minutely がある ZIP: ' + $minutelyLists.Count + ' / ' + $expanded.Count + ' 件')
        }
        $summary = $null
        if ($summaryLists.Count -eq $expanded.Count -and $summaryLists.Count -gt 0) {
            $summary = Merge-PerfSummaries $summaryLists $D $windows $minutely $tol
        } elseif ($summaryLists.Count -gt 0) {
            Write-Warn ('一部の ZIP（' + $summaryLists.Count + ' / ' + $expanded.Count + ' 件）にのみ perf_summary が含まれているため、件数不整合を防ぐため統合 JTL から再計算します。')
        }
        $errDetails = Merge-ErrorDetails $errXmlItems $apiLogItems 50
        $stats = Merge-Statistics $statsList $expanded.Count
        $mergedApiLog = $null
        if ($apiLogItems.Count -eq $expanded.Count -and $apiLogItems.Count -gt 0) {
            $alTot = 0L; $alOk = 0L; $alNg = 0L
            foreach ($al in $apiLogItems) { $alTot += $al.Total; $alOk += $al.Ok; $alNg += $al.Ng }
            $mergedApiLog = @{ Total = $alTot; Ok = $alOk; Ng = $alNg }
        }
        $cmds = if ($cmdsMerged.Count -gt 0) { $cmdsMerged.ToArray() } else { $null }
        $mergedRunId = 'MERGED_' + $expanded.Count + 'zips'
        $uniqRuns = @($runIds | Select-Object -Unique)
        if ($uniqRuns.Count -eq 1) { $mergedRunId = $uniqRuns[0] + '_MERGED' }
        elseif ($plan -and $plan.Pattern -and $plan.Pattern -match '^([A-Za-z0-9_]+)') { $mergedRunId = 'MERGED_' + $Matches[1] + '_' + $expanded.Count + 'zips' }

        $inpMerged = @{
            Dir = [System.IO.Path]::GetDirectoryName($expanded[0]); Jtl = $null; JtlAll = $null; Log = $null; Stats = $null
            ApiLog = $null; ErrXml = $null; Summary = $null; Minutely = $null; Windows = $null; Plan = $null; Cmds = $null
            RunId = $mergedRunId; Files = $mergedFiles; SubReports = (New-Object System.Collections.Generic.List[string])
            Notes = (New-Object System.Collections.Generic.List[string])
        }
        $defBase = Get-MergedDefaultBaseName $zipMetaInfos $CustomBaseName
        $defDir = [System.IO.Path]::GetDirectoryName($expanded[0])
        return (Complete-ReportBook @{
            Inp = $inpMerged; D = $D; Log = $log; Props = $propsMerged; ApdexSource = $apSrc; JmxInfo = $firstJmxInfo
            Plan = $plan; Windows = $windows; Summary = $summary; Minutely = $minutely; Cmds = $cmds
            ErrDetails = $errDetails; ApiLog = $mergedApiLog; Stats = $stats; IsPerf = $isPerf
            TargetOut = $TargetOut; Stopwatch = $sw; MergedSources = $mergedSources
            DefaultOutDir = $defDir; DefaultOutBase = $defBase
        })
    } finally {
        if (Test-Path -LiteralPath $tmpRoot) { Remove-Item -LiteralPath $tmpRoot -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

# ============================================================================= 出力項目一覧（レポートに実際に出力した項目の一覧と説明）
# レポートの作成時に、各シートが書き込んだ項目（Write-Table の列・KV の項目名・主要指標・グラフ・判定項目など。Add-Item の記録）
# から作る。この結果に無い表・列（perf 構成だけの表・エラーが無い場合の表など）は一覧に載らない。
# 項目の説明: @(シート, 表, 項目名（配列で複数可）, 単位, 説明（意味・算出方法）, 見方・目安, 注意点)
#   表は、出力項目一覧での表の名前（Set-Sec の $key。省略時は見出し）の先頭と一致するもの。* はすべての表
#   探す順: シート・表 → シート・* → *・表 → *・*。{P} などは、このレポートの作成に使った値に置き換える（Get-ItemVars）
$script:ItemDescs = @(
    # ---- 共通（どのシートでも同じ意味の列）
    @('*', '*', 'No', '－', '表の行の番号（並び順の番号）です。', '', ''),
    @('*', '*', 'API（ラベル）', '－', 'JMeter のラベル（HTTP リクエストなどのサンプラーの名前。JTL の label 列）です。API ごとの集計の単位です。', 'ラベルの文字コード順に並べています。', '同じ名前のサンプラーが複数あると、1 つの API としてまとめて集計します。'),
    @('*', '*', '件数', '件', 'その行の対象（API・区間など）のリクエストの件数（JTL の行数）です。', '件数が 30 件未満の統計値（特にパーセンタイル）は参考値として扱います。', ''),
    @('*', '*', 'エラー', '件', '失敗と判定したリクエストの件数です。CSV 形式の JTL に success 列がない場合は、応答コードが 2xx、3xx 以外の行をエラーとして集計します。', '1 件以上の値は警告色で表示します。種類と原因はエラー分析シートで確認します。', ''),
    @('*', '*', 'エラー率', '%', 'エラーの件数 ÷ 件数です。', 'このレポートの基準は {ERR}% 以下です（超えると不合格。エラーが 1 件でもあれば要確認）。', '件数が少ないと、1 件のエラーでも率が大きくなります。'),
    @('*', '*', '平均(ms)', 'ms', '応答時間（elapsed: リクエストを送り始めてから応答を最後まで受け取るまで。接続の確立を含む）の平均です。', '平均は一部の遅いリクエストに引っ張られるため、判定はパーセンタイルで行います。', 'JMeter のタイマー（待機）・前処理 / 後処理（JSR223）の時間は含みません。'),
    @('*', '*', '最小(ms)', 'ms', '応答時間の最小値です。', '', ''),
    @('*', '*', '最大(ms)', 'ms', '応答時間の最大値です。', '90%tile の 10 倍以上（かつ 3,000 ms 以上）の場合は「突出」として問題点（注意）に挙げます。', '1 件だけの突出（GC・初回の接続など）でも大きくなるため、単独では判定に使いません。'),
    @('*', '*', '中央値(ms)', 'ms', '応答時間を小さい順に並べたときの真ん中の値（50%tile）です。典型的な応答時間を表します。', '平均が中央値より大きく離れている場合は、一部に遅いリクエストがあります。', ''),
    @('*', '*', '標準偏差(ms)', 'ms', '応答時間のばらつきの大きさ（母標準偏差: √（応答時間の 2 乗の平均 − 平均の 2 乗））です。', '平均と同じ程度以上なら、ばらつきが大きい状態です。', '外れ値の影響を強く受けるため、応答時間分布シートの「ばらつき（99%tile ÷ 中央値）」と合わせて判断します。'),
    @('*', '*', 'スループット(件/秒)', '件/秒', '1 秒あたりに処理した件数です。件数 ÷（最後のリクエストの終了時刻 − 最初のリクエストの開始時刻）で、API ごとはその API の最初と最後の時刻で計算します（HTML レポートと同じ）。', '目標の処理量（件/秒）と比べます。', 'Ramp-Up・終了時の減少を含むため、定常状態のスループットより小さくなります。'),
    @('*', '*', '受信(KB/秒)', 'KB/秒', '受信したバイト数（JTL の bytes 列。ヘッダと本文）の合計 ÷ 1,024 ÷ 秒数です。', '回線・ロードバランサの帯域に近い場合は、ネットワークが制約になっている可能性があります。', ''),
    @('*', '*', '送信(KB/秒)', 'KB/秒', '送信したバイト数（JTL の sentBytes 列）の合計 ÷ 1,024 ÷ 秒数です。', '', 'JTL に sentBytes 列が無い場合は「-」です。'),
    @('*', '*', '平均受信サイズ(バイト)', 'バイト', '受信したバイト数の合計 ÷ 件数（1 回の応答の大きさ）です。', 'エラー時の応答（短いメッセージなど）では小さくなるなど、異常の手掛かりになります。', ''),
    @('*', '*', '平均Latency(ms)', 'ms', '送信を始めてから応答の最初の 1 バイトを受け取るまで（接続の確立を含む）の時間の平均です（JTL の Latency 列）。', '接続時間（Connect）と比較し、接続後の待ち時間が長ければサーバや DB の処理時間、通信経路の遅延を確認します。', 'JTL に Latency 列が無い場合は「-」です。'),
    @('*', '*', '平均Connect(ms)', 'ms', 'TCP の接続（https は TLS のハンドシェイクを含む）の確立にかかった時間の平均です（JTL の Connect 列）。接続を再利用（KeepAlive）したリクエストは 0 です。', '平均 50 ms 以上かつ応答時間の 20% 以上の場合は問題点（注意）に挙げます（KeepAlive・TLS・ロードバランサを確認）。', 'JTL に Connect 列が無い場合は「-」です。'),
    @('*', '*', 'Apdex', '0～1', '（満足の件数 + 許容の件数 ÷ 2）÷ 件数です。満足 = 成功かつ {T} ms 以下、許容 = 成功かつ {T} ms を超え {F} ms 以下、不満 = {F} ms を超える、またはエラー。', '0.94 以上 = 非常に良い / 0.85 以上 = 良い / 0.70 以上 = 普通 / 0.50 以上 = 悪い / 0.50 未満 = 許容できない。0.85 未満は警告色です。', 'しきい値は -ApdexSatisfied / -ApdexTolerated で変更できます。'),
    @('*', '*', '判定', 'OK / 注意 / NG', 'API ごとの判定です。NG = エラー率が基準（{ERR}%）を超える、または {P}%tile が基準（{RT} ms）を超える（perf 構成は送信量の NG を含む）。注意 = エラーあり・{P}%tile が基準の 80%（{RT80} ms）を超える・ばらつき大・Apdex 0.85 未満。', 'NG・注意の理由は、API別統計シートのコメントで確認します。', ''),
    @('*', '*', '区分', '－', 'API の区分です。perf 構成: 計測 / 背景（JTL の CATEGORY 列）。standard 構成: HTTP / HTTP 以外（URL が無いサンプル = JSR223 サンプラーなど）。', '', ''),
    @('*', '*', 'グループ', '－', 'perf 構成の集計グループ（IN・SF など。JTL の CONTAINER 列）です。', '', ''),
    @('*', '*', 'スレッドグループ', '－', 'JTL のスレッド名（threadName）からスレッド番号（末尾の「1-1」など）を除いた名前です。', '', ''),
    @('*', '*', 'ステージ', '－', 'ステージ（負荷倍率の段階）の番号です。S1・S2… の S はステージを表します。', '', ''),
    @('*', '*', '区間', '－', 'perf 構成の区間の種類です（立ち上がり（RAMP）・安定待ち（SETTLE）・評価区間（EVAL）・段階間の増加（TRANS）・終了後（END））。', '送信量の判定は評価区間（EVAL）だけで行います。', ''),
    @('*', '*', @('開始', '終了'), '時刻', '区間の開始・終了の時刻です（区間時刻表 perf_windows の値）。', '', ''),
    @('*', '*', '秒', '秒', '区間の長さです。', '', ''),
    @('*', '*', '負荷倍率', '倍', '100% の送信量（API 定義の件/時）に対する負荷の倍率です。', '', ''),
    @('*', '*', '目標(件/秒)', '件/秒', '送信量（件/時）÷ 3,600 × 負荷倍率です。', '', ''),
    @('*', '*', '実績(件/秒)', '件/秒', '区間に送信を開始した件数 ÷ 区間の秒数です。', '', ''),
    @('*', '*', '差(%)', '%', '（実績 − 目標）÷ 目標 × 100 です。', '±{TOL}% を超えると NG です。マイナスはスレッド数の不足・応答の遅れ、プラスは送信の重複を疑います。', ''),
    @('*', '*', '件/秒', '件/秒', '件数 ÷ 秒数（1 秒あたりの件数）です。', '', ''),
    @('*', '*', '時刻', '時刻', 'その行の時刻です。', '', ''),
    @('*', '*', '発生日時', '日時', 'エラーになったリクエストの開始日時です。', '', ''),
    @('*', '*', '応答コード', '－', 'HTTP ステータスコード（JTL の responseCode）です。応答を受け取る前に失敗した場合は「Non HTTP response code: 例外名」です。', '', ''),
    @('*', '*', '説明', '－', 'その行の意味・補足です。', '', ''),
    @('*', '*', '実行したホスト', '－', 'JMeter を実行したマシン（jmeter.log の IP / Name と os.name）です。', '', ''),
    @('*', '*', 'API ごとの列', '－', 'API ごとの値の列です（列名は API のラベル、または API の番号）。', '', ''),
    @('*', '*', 'ステージごとの列', '－', 'ステージごとの値の列です（S1・S2… はステージの番号）。', '', '空欄は、そのステージにその API のリクエストが無いことを示します。'),
    @('*', '*', '全体', '－', '全 API をまとめた値の行です。', '', ''),
    @('*', '*', '全体（合計）', '－', '全 API をまとめた値の行です（HTML レポートの Total と同じ考え方）。', '', ''),
    @('*', '*', '小計', '－', '計測 API・背景負荷・総合計の小計の行（塗りのある行）です。', '', ''),
    # ---- サマリー
    @('サマリー', '*', '総合判定', '合格 / 要確認 / 不合格', '問題点の重要度から決まる試験結果の結論です。重大が 1 件以上 → 不合格、警告が 1 件以上 → 要確認、それ以外 → 合格。', '不合格・要確認の場合は、「判定基準と結果」の NG と「問題点・リスクと推奨対応」の重大・警告を確認します。', '注意・情報の問題点は総合判定に影響しません。'),
    @('サマリー', '*', '判定の理由', '－', '総合判定の理由です。NG になった判定項目、問題点の件数（重大・警告・注意）、主要な数値（総リクエスト数・エラー率・{P}%tile・スループット・実行時間）を表示します。', '', ''),
    @('サマリー', '*', 'テストプラン', '－', 'テストプランの名前です。-Title の指定 → JMX の TestPlan の名前（jmeter.log の Loading file の JMX。一時 JMX 名 .run_<RUN_ID>__ は元の名前に復元、または結果フォルダの 1～2 つ上の JMX）→ JMX のファイル名 → RUN ID の順に決めます。', '', ''),
    @('サマリー', '*', '構成', '－', 'standard 構成（API テスト）/ perf 構成（性能・キャパシティ試験）です。JTL の perf 構成の列（STAGE_NO など）と、perf_summary・perf_minutely・perf_plan・perf_windows の有無で判別します。', '', ''),
    @('サマリー', '*', 'RUN ID', '－', '結果フォルダの名前（perf 構成は RUN_ID）です。レポートのファイル名にも使います。', '', ''),
    @('サマリー', '*', '負荷の条件', '－', 'standard 構成: -J で指定したスレッド数・Ramp-Up・ループ・実行時間（jmeter.log の Setting JMeter property）、無ければスレッドグループの起動数。perf 構成: 実行計画（perf_plan）のパターンと負荷倍率。', '', 'jmeter.log・perf_plan が無い場合は「-」です。'),
    @('サマリー', '*', '開始日時', '日時', '最初のリクエストの開始時刻（JTL の timeStamp の最小値）です。', '', ''),
    @('サマリー', '*', '終了日時', '日時', '最後のリクエストの終了時刻（timeStamp + elapsed の最大値）です。', '', ''),
    @('サマリー', '*', '実行時間', '時間', '終了日時 − 開始日時です。', '', ''),
    @('サマリー', '*', '同時に動いた最大スレッド数', 'スレッド', 'JTL の allThreads 列の最大値です。マージ出力では、送信元別の区間最大値を合算した値のうち、最大の区間の値です。', '計画したスレッド数に達しているかを確認します。', 'allThreads 列が無い場合は「-」です。マージ出力では送信元ごとに最大値の発生時刻が異なる場合があります。'),
    @('サマリー', '*', '総リクエスト数', '件', '集計したリクエストの件数（JTL の行数。1 行 = 1 リクエスト）です。主要指標では成功・エラーの内訳も表示します。', '', ''),
    @('サマリー', '*', 'API 数（ラベル数）', '個', 'JTL のラベル（label 列）の種類の数です。', '', ''),
    @('サマリー', '*', 'JMeter / Java', '－', 'jmeter.log の JMeter のバージョンと java.version です。', '', ''),
    @('サマリー', '*', '接続先', '－', '-J の値と -q のプロパティファイル（perf 構成は props の *_env.properties）の、名前が HOST で終わるプロパティの値（先頭の 4 つ）です。', '', 'プロパティで接続先を指定していない場合は「-」です。'),
    @('サマリー', '*', '集計データ', '－', '集計に使用したファイル名と形式です。JTL が無い場合は結果ログ（api_result.log）、マージ出力では ZIP とその中の集計ファイルを示します。', '', '結果ログから集計した場合は、Latency・Connect・スレッド数がありません。'),
    @('サマリー', '*', '結果フォルダ', '－', '読み込んだ結果フォルダのパスです。', '', ''),
    @('サマリー', '*', 'マージ元 ZIP', '－', 'このレポートの統合元となった実行結果 ZIP ファイルの数とファイル名です（各 ZIP の詳細は試験情報シートの「マージ元 ZIP 一覧」を参照）。', '', ''),
    @('サマリー', '*', 'スループット（平均）', '件/秒', '総リクエスト数 ÷ 実行時間（最初のリクエストの開始から最後のリクエストの終了まで）です。', '', 'Ramp-Up・終了時の減少を含む平均です。定常状態の値は時系列シートで確認します。'),
    @('サマリー', '*', '平均応答時間', 'ms', '全リクエストの応答時間の平均です。', '', ''),
    @('サマリー', '*', '判定のパーセンタイル応答時間', 'ms', '全リクエストの {P}%tile（判定に使うパーセンタイル）です。', '基準（{RT} ms）を超えると太字の警告色で表示します。', '判定（API 別の結果・判定基準と結果）は API ごとの {P}%tile で行います。このタイルは全 API をまとめた値です。'),
    @('サマリー', '*', '比較のパーセンタイル応答時間', 'ms', '全リクエストの {P2}%tile です。遅い側の傾向をつかむための参考値です。', '', ''),
    @('サマリー', '*', '最大応答時間', 'ms', '全リクエストの応答時間の最大値です。', '', '1 件だけの突出でも大きくなります。'),
    @('サマリー', '判定基準と結果', '判定項目', '－', '判定の対象です（判定項目の各行を参照）。', '', ''),
    @('サマリー', '判定基準と結果', '基準', '－', 'その判定項目の基準の値です（このレポートの作成時のパラメータ）。', '', ''),
    @('サマリー', '判定基準と結果', '実績', '－', 'この結果の値です。', '', ''),
    @('サマリー', '判定基準と結果', '判定', 'OK / 警告 / 注意 / NG / －', 'OK = 基準を満たす、NG = 基準を満たさない（不合格の要因）、警告 = 確認が必要（要確認の要因）、注意 = 傾向として確認を推奨（総合判定は変わりません）、－ = 評価なし（データ不足など。補足に理由を表示）。同じ条件の問題点の重要度（重大 = NG・警告・注意）と同じ語です。', 'NG・警告・注意の項目は、補足と「問題点・リスクと推奨対応」で内容を確認します。', ''),
    @('サマリー', '判定基準と結果', '補足', '－', '判定の根拠・算出の範囲（最も遅い API など）です。', '', ''),
    @('サマリー', '判定基準と結果', 'リクエストの記録', '件', '集計できたリクエストが 0 件の場合に表示します。', '', '試験の実行状況、結果の出力先、ファイルの形式を確認してください。'),
    @('サマリー', '判定基準と結果', 'エラー率（全体）', '%', '全リクエストのエラー率です。基準 ≦ {ERR}%。', '超えると NG（不合格の要因）、基準以内でもエラーが 1 件以上あれば警告（要確認の要因）です。', ''),
    @('サマリー', '判定基準と結果', 'エラー率が基準を超えた API', '件', 'エラー率が {ERR}% を超えた API の数です（実績は「超えた API の数 / API の数」）。', '1 件以上で NG です。全体のエラー率が基準以内でも、この行が NG なら不合格です。', '問題点・リスクと推奨対応に表示する API は 15 件までですが、この件数と総合判定には表示していない API も含めます。'),
    @('サマリー', '判定基準と結果', '応答時間のパーセンタイル（API 別の最大）', 'ms', 'API ごとの {P}%tile のうち最も大きい値です。基準 ≦ {RT} ms。', '超えると NG、基準の 80%（{RT80} ms）を超えると注意です。補足に最も遅い API を表示します。', ''),
    @('サマリー', '判定基準と結果', '応答時間の基準を超えた API', '件', '{P}%tile が {RT} ms を超えた API の数です。', '1 件以上で NG です。', ''),
    @('サマリー', '判定基準と結果', '送信量（評価区間・API 別）', '件', '評価区間ごと・API ごとの送信量の判定（目標 ±{TOL}%）の件数（NG / OK / 参考）です。', 'NG が 1 件以上で NG です。', 'perf_summary が無い場合は JTL から再計算した参考値です。目標件数が 20 件未満の区間は「参考」です。'),
    @('サマリー', '判定基準と結果', 'JMeter ログのエラー', '件', 'jmeter.log の FATAL・ERROR・WARN の行数です。', 'FATAL やメモリ不足・入力エラーなど結果に影響する重大なエラーがあると NG（不合格の要因）、ERROR があれば警告（要確認の要因）です。', ''),
    @('サマリー', '判定基準と結果', '応答時間の安定性（前半→後半）', '%', '定常状態（standard 構成: スレッド数が最大の 90% 以上の区間、perf 構成: 評価区間ごと）を時間で 3 等分し、最初の 1/3 と最後の 1/3 の平均応答時間を比べた変化率です。', '20% 以上（かつ 30 ms 以上）増えると警告（要確認の要因）です。perf 構成で基準を超えた評価区間が複数ある場合は、差（後半 − 前半）が最大の区間を表示し、補足に区間の数と表示していない区間の名前を書きます。基準を超えた区間が無い場合は、変化率が最大の区間を表示します。', '次の場合は評価しません（判定は －。補足に理由を表示）: 定常状態（perf 構成は評価区間）が 60 秒未満、前半 1/3・後半 1/3 のそれぞれに時系列の区間が 2 つずつ完全には入らない（集計の間隔が長い場合。-Interval で短くできます）、前半 1/3 または後半 1/3 にリクエストが無い、standard 構成で時系列の区間が 8 未満（最初と最後の区間は定常状態に含めないため。例: 90 秒の試験を -Interval 30 で集計）、perf 構成で評価区間（perf_windows の EVAL）が無い。'),
    @('サマリー', '判定基準と結果', 'Apdex（全体）', '0～1', '全リクエストの Apdex（満足 {T} ms 以下・許容 {F} ms 以下）です。', '0.70 未満は警告（要確認の要因）、0.70 以上 0.85（良い）未満は注意です。', ''),
    @('サマリー', '*', 'ポイント（番号付きの文）', '－', '数値から読み取れることを文章にしたものです。実行の概要、エラーの有無と主な種類、応答時間の要約、最も遅い・速い API、基準を超えた API、応答時間の内訳、前半・後半の変化（評価区間ごと。5 区間以上は 1 文にまとめ、8 区間を超える場合は増加が最も大きい区間を含む 8 区間と、残りの区間の数）、スパイク・周期（3 回以上）、Apdex、（perf 構成）送信量の判定・段階増加の結果、データの照合の結果のうち、この結果に当てはまるものを表示します。', '試験結果の要約として、報告書にそのまま使えます。', ''),
    @('サマリー', '*', '重要度', '重大 / 警告 / 注意', '重大 = 基準を満たしていない（不合格の要因）、警告 = 結果の妥当性や品質に影響する可能性がある（要確認の要因）、注意 = 傾向として確認を推奨（総合判定は変わりません）。', '重大・警告から順に対応します。', ''),
    @('サマリー', '*', '観点', '－', '問題点の分野（エラー・応答時間・ばらつき・突出・安定性・接続・Apdex・送信量・送信量の安定性・スレッド数・キャパシティ・スパイク・周期・実行・実行環境・データなど）です。', '', ''),
    @('サマリー', '*', '対象', '－', '問題点の対象（API のラベル・全体・ファイル名など）です。', '', ''),
    @('サマリー', '*', '内容（根拠の数値）', '－', '検出した問題点と、その根拠の数値です。', '', 'API ごとのエラー率の超過は 15 API まで、API ごとの安定性（前半→後半の増加）は区間ごとに 5 件・合計 8 件まで表示し、表示しなかった件数と API 名を、最後に表示した行に書きます。判定基準と結果の件数と総合判定は、表示しなかった分も含めた全件で決まります。'),
    @('サマリー', '*', '推奨される対応', '－', '原因を調べる手順・確認すること・対策です。', '', ''),
    @('サマリー', 'API 別の結果', 'API（ラベル）', '－', 'JMeter のラベル（サンプラーの名前）です。', 'ラベルの文字コード順に並べています。', 'API が 40 件を超える場合は、先頭の 40 件だけを表示します（全件は API別統計シート）。'),
    @('サマリー', 'API 別の結果', '判定のパーセンタイル(ms)', 'ms', 'API ごとの {P}%tile（判定に使うパーセンタイル）です。', '基準（{RT} ms）を超えた値は太字の警告色で表示します。', ''),
    @('サマリー', 'API 別の結果', '件/秒', '件/秒', 'API ごとのスループットです（その API の最初と最後の時刻で計算）。', '', ''),
    @('サマリー', 'シートの構成', 'シート', '－', 'レポートのシート名です（クリックするとそのシートへ移動します）。', '', ''),
    @('サマリー', 'シートの構成', '内容', '－', 'そのシートに実際に出力した表・グラフです。', '', ''),
    # ---- API別統計
    @('API別統計', '*', '集計グループ', '－', 'perf 構成の集計グループ（JTL の CONTAINER 列。IN・SF など）です。', '', ''),
    @('API別統計', '*', 'コメント', '－', '判定の理由です（エラー率・パーセンタイルの基準超過、エラーあり、基準の 80% 超、ばらつき大、Apdex、送信量 NG、件数が少なく参考値、HTTP 以外のサンプル など）。', '判定が OK 以外の行は警告色で表示します。', ''),
    @('API別統計', '*', '接続(ms)', 'ms', '平均 Connect（TCP・TLS の接続の確立にかかった時間）です。', '大きい場合は、接続の確立（KeepAlive・TLS・ロードバランサ）が要因です。', ''),
    @('API別統計', '*', '処理待ち(ms)', 'ms', '平均 Latency − 平均 Connect（送信してから応答の最初の 1 バイトを受け取るまで = サーバの処理待ち）です。', '大きい場合は、サーバ側の処理（AP・DB・外部連携）が要因です。', ''),
    @('API別統計', '*', '受信(ms)', 'ms', '平均応答時間 − 平均 Latency（応答の残りを受け取る時間）です。', '大きい場合は、応答サイズ・帯域が要因です。', ''),
    @('API別統計', '*', '平均応答時間(ms)', 'ms', 'その API の平均応答時間（= 接続 + 処理待ち + 受信）です。', '', ''),
    @('API別統計', '*', @('接続の割合', '処理待ちの割合', '受信の割合'), '%', 'それぞれの時間 ÷ 平均応答時間です。', '', ''),
    @('API別統計', '*', '新規接続の割合', '%', 'Connect > 0 のリクエストの件数 ÷ 件数（接続を新しく作ったリクエストの割合）です。', 'KeepAlive で接続を再利用する場合は小さいのが普通です。大きい場合は接続が再利用されていません。', ''),
    @('API別統計', '*', '応答時間の内訳（平均・ms）', 'ms', 'API ごとの接続・処理待ち・受信の積み上げ横棒グラフ（先頭の 30 API）です。', '遅い原因が接続・サーバの処理・受信のどれかを切り分けます。', ''),
    @('API別統計', '*', '起動したスレッド数（ログ）', 'スレッド', 'jmeter.log の「Starting N threads for group」の N です。', '', 'jmeter.log が無い場合は「-」です。'),
    @('API別統計', '*', 'Ramp-Up(秒)', '秒', 'jmeter.log に出力された、そのスレッドグループの Ramp-Up の秒数です。', '', 'jmeter.log が無い場合は「-」です。'),
    @('API別統計', '*', '同時に動いた最大スレッド数', 'スレッド', 'JTL の grpThreads 列（そのスレッドグループで動いていたスレッドの数）の最大値です。マージ出力では、同じスレッドグループ名の送信元ごとの最大値を合算します。', '起動したスレッド数に達しているかを確認します。', 'grpThreads 列が無い JTL では「-」です。マージ出力では送信元ごとに最大値の発生時刻が異なる場合があります。'),
    @('API別統計', 'スレッドグループ', '件数', '件', 'そのスレッドグループが送ったリクエストの件数です。', '', ''),
    # ---- 時系列
    @('時系列', '*', 'スループット（件/秒）', '件/秒', '集計表のスループットの折れ線グラフです。', '立ち上がり・定常・終了の形と、スループットが下がった時刻を確認します。', ''),
    @('時系列', '*', '応答時間（ms）', 'ms', '集計表の平均と 90%tile の折れ線グラフです。', '応答時間が増えた時刻を、同じ時刻のサーバ側のログ・リソースの監視結果と突き合わせます。', ''),
    @('時系列', '*', 'エラー件数', '件', '区間ごとのエラーの件数の縦棒グラフです。', 'エラーが特定の時刻に集中していないかを確認します。', ''),
    @('時系列', '*', '同時に動いているスレッド数', 'スレッド', '区間内の allThreads の最大値の折れ線グラフです。マージ出力では、送信元ごとの区間最大値の合計です。', '計画どおりにスレッド数が増減しているかを確認します。', 'マージ出力では送信元ごとに最大値の発生時刻が異なる場合があります。'),
    @('時系列', '*', '受信量（KB/秒）', 'KB/秒', '集計表の受信量の折れ線グラフです（JTL にスレッド数の列が無いため、スレッド数の代わりに表示）。', '', ''),
    @('時系列', '*', '時刻', '時刻', '区間の開始時刻です（時刻の区切りに合わせる。日をまたぐ場合は、60 秒未満の間隔は 月/日 時:分:秒、60 秒以上は 月/日 時:分）。', '', ''),
    @('時系列', '*', '経過', '時:分:秒', '最初のリクエストからの経過時間です。', '', ''),
    @('時系列', '*', '区間', '－', 'perf 構成の区間です（S + ステージの番号と区間の種類。例: S1 EVAL）。区間時刻表（perf_windows）で、時系列の区間の中間の時刻が属する区間を表示します。', '', ''),
    @('時系列', '*', '件数', '件', '区間内に送信を開始したリクエストの件数です。', '', ''),
    @('時系列', '*', 'スループット(件/秒)', '件/秒', '区間内の件数 ÷ 区間の秒数（{SEC} 秒。最初と最後の区間は、実行していた秒数）です。', '', ''),
    @('時系列', '*', '平均(ms)', 'ms', '区間内のリクエストの応答時間の平均です。', '', ''),
    @('時系列', '*', '90%tile(ms)', 'ms', '区間内のリクエストの 90%tile です。', '', '件数の少ない区間では、値が大きく振れます。'),
    @('時系列', '*', '95%tile(ms)', 'ms', '区間内のリクエストの 95%tile です。', '', '件数の少ない区間では、値が大きく振れます。'),
    @('時系列', '*', '最大(ms)', 'ms', '区間内のリクエストの応答時間の最大値です。', '', ''),
    @('時系列', '*', 'スレッド数', 'スレッド', '区間内の allThreads の最大値です。マージ出力では、送信元ごとの区間最大値の合計です。', '', 'マージ出力では送信元ごとに最大値の発生時刻が異なる場合があります。'),
    @('時系列', '*', '受信(KB/秒)', 'KB/秒', '区間内の受信バイト数 ÷ 1,024 ÷ 区間の秒数です。', '', ''),
    @('時系列', '*', '送信(KB/秒)', 'KB/秒', '区間内の送信バイト数 ÷ 1,024 ÷ 区間の秒数です。', '', ''),
    @('時系列', '*', '平均Connect(ms)', 'ms', '区間内のリクエストの Connect の平均です。', '', ''),
    @('時系列', '*', 'API ごとの列', 'ms', '区間ごとの API 別の平均応答時間です（API のラベルの順に先頭の 20 API）。', 'どの API が、いつ遅くなったかを確認します。', '空欄は、その区間にその API のリクエストが無いことを示します。'),
    # ---- 応答時間分布
    @('応答時間分布', '*', 'ばらつき(99%tile÷中央値)', '倍', '99%tile ÷ 中央値です（遅い側のリクエストが典型的な値の何倍か）。', '5 倍以上（かつ件数 30 件以上）は警告色です。さらに 99%tile が 500 ms 以上の API は、判定で「ばらつき大」（注意）になります。', 'GC の停止・ロック待ち・遅いクエリなど、一部だけが遅くなる要因で大きくなります。'),
    @('応答時間分布', '*', '基準以内の割合', '%', '応答時間が基準（{RT} ms）以下のリクエストの件数 ÷ 件数です。', '90% 未満は警告色です。', ''),
    @('応答時間分布', '*', '応答時間の範囲', 'ms', '応答時間の区分です（0～100・101～200・201～300・301～500・501～1,000・1,001～2,000・2,001～3,000・3,001～5,000・5,001～10,000・10,000 ms 超の 10 区分）。応答時間は 1 ms 単位の整数で、各区分は上限の値を含み、次の区分は上限 + 1 ms から始まります（例: 100 ms は「0 ～ 100 ms」、101 ms は「101 ～ 200 ms」）。', '', ''),
    @('応答時間分布', '度数分布（全体）', '件数', '件', 'その範囲に入るリクエストの件数です。', '', ''),
    @('応答時間分布', '*', '割合', '%', 'その範囲の件数 ÷ 全体の件数です。', '', ''),
    @('応答時間分布', '*', '累積の割合', '%', 'その範囲以下のリクエストの割合（上から足し上げた割合）です。', '基準の範囲までの累積の割合で、基準を満たした割合が分かります。', ''),
    @('応答時間分布', '*', '応答時間の度数分布（件数）', '件', '範囲ごとの件数の縦棒グラフです。', '山が 2 つある場合は、速い処理と遅い処理（キャッシュの有無・処理の分岐など）が混ざっています。', ''),
    @('応答時間分布', '*', '応答時間の範囲ごとの列', '%', '各 API の件数に対する、その範囲に入るリクエストの割合です。', '', ''),
    @('応答時間分布', '*', '満足', '件', '成功かつ応答時間が {T} ms 以下の件数です。', '', ''),
    @('応答時間分布', '*', '許容', '件', '成功かつ {T} ms を超え {F} ms 以下の件数です。', '', ''),
    @('応答時間分布', '*', '不満', '件', '{F} ms を超える、またはエラーの件数です。', '', ''),
    @('応答時間分布', '*', '満足の割合', '%', '満足 ÷ 件数です。', '', ''),
    @('応答時間分布', '*', '評価', '－', 'Apdex の評価です（0.94 以上 = 非常に良い / 0.85 以上 = 良い / 0.70 以上 = 普通 / 0.50 以上 = 悪い / 0.50 未満 = 許容できない）。', '', ''),
    # ---- エラー分析
    @('エラー分析', '*', '分類', '－', 'エラーの分類です: HTTP 5xx（サーバエラー）・HTTP 4xx（リクエストエラー）・HTTP 3xx（リダイレクト）・検証エラー（応答内容）・応答時間超過（検証）・タイムアウト・接続エラー・名前解決・TLS エラー・その他。応答コードとメッセージから判定します。', '5xx はサーバのログ・リソース、4xx は認証・URL・送信データ、検証エラーは期待値・試験データ、タイムアウト・接続エラーはサーバの負荷・ネットワークを確認します。', ''),
    @('エラー分析', '*', '応答コード・メッセージ', '－', 'JTL の responseCode と responseMessage です。数字だけが違うメッセージは同じ種類にまとめます。', '', ''),
    @('エラー分析', '*', '検証メッセージ・詳細', '－', '失敗した検証（アサーション）のメッセージ（JTL の failureMessage）です。', '', ''),
    @('エラー分析', 'エラーの種類別', '件数', '件', 'その種類のエラーの件数です。', '', ''),
    @('エラー分析', '*', 'エラー中の割合', '%', 'その種類の件数 ÷ 全エラーの件数です。', '', ''),
    @('エラー分析', '*', '発生した API（件数）', '－', 'その種類のエラーが多い API（上位 3 つ）と件数です。', '', ''),
    @('エラー分析', '*', '最初の発生', '日時', 'その種類のエラーが最初に起きた日時です。', '', ''),
    @('エラー分析', '*', '最後の発生', '日時', 'その種類のエラーが最後に起きた日時です。', '最初と最後が近い場合は、特定の時刻に集中して起きています。', ''),
    @('エラー分析', 'API 別のエラー件数', '件数', '件', 'その API の全リクエストの件数です（成功を含む）。', '', ''),
    @('エラー分析', '*', '分類ごとの列', '件', 'API ごと・分類ごとのエラーの件数です（この結果にある分類だけを列にします）。', '', ''),
    @('エラー分析', '*', '応答コードごとの列', '件', 'API ごとの応答コード（HTTP ステータス）の件数です（全体で件数の多い順に 10 種類）。', '2xx・3xx 以外の件数は警告色です。', ''),
    @('エラー分析', '*', 'その他', '件', '列にした応答コード以外の件数です。', '', ''),
    @('エラー分析', 'エラーの例', '発生日時', '日時', 'エラーになったリクエストの開始日時です。', '', 'JTL の発生順に、先頭の 100 件だけを表示します。'),
    @('エラー分析', '*', '応答メッセージ・検証メッセージ', '－', 'JTL の responseMessage と failureMessage です。', '', ''),
    @('エラー分析', '*', '応答時間(ms)', 'ms', 'そのリクエストの応答時間です。', 'タイムアウトのエラーは、タイムアウトの設定値に近い値になります。', ''),
    @('エラー分析', '*', 'URL', '－', 'リクエストの URL（JTL の URL 列）です。', '', ''),
    @('エラー分析', 'エラーの詳細', '発生日時', '日時', 'エラーになったリクエストの開始日時です。', '', '先頭の 50 件だけを表示します。全文は error_detail.xml（JMeter の「結果ツリー」で開けます）または api_result.log を参照します。'),
    @('エラー分析', '*', 'リクエスト', '－', '送信したリクエスト（メソッドと URL。error_detail.xml の method・URL、または結果ログの [REQUEST]）です。', '', ''),
    @('エラー分析', '*', '送信した内容（先頭）', '－', 'リクエストの本文・クエリの先頭の部分です。', '', ''),
    @('エラー分析', '*', '応答本文（先頭）', '－', 'レスポンスの本文の先頭の部分です。', 'エラー画面・エラーメッセージの内容から原因を調べます。', ''),
    @('エラー分析', '*', '検証の結果', '－', '失敗した検証（アサーション）の名前とメッセージです。', '', ''),
    # ---- ログ分析
    @('ログ分析', '*', 'ログのファイル', '－', '読み込んだ JMeter のログ（standard 構成: jmeter.log、perf 構成: jmeter_<RUN_ID>.log）のパスです。', '', ''),
    @('ログ分析', '*', 'JMeter のバージョン', '－', 'jmeter.log の Version です。', '', ''),
    @('ログ分析', '*', 'Java のバージョン', '－', 'jmeter.log の java.version です。', '', ''),
    @('ログ分析', '*', 'OS', '－', 'jmeter.log の os.name です。', '', ''),
    @('ログ分析', '*', 'CPU 数（Available Processors）', '個', 'JMeter を実行したマシンの CPU（論理プロセッサ）の数です。', '', ''),
    @('ログ分析', '*', '最大ヒープ（Max memory）', 'MB', 'JMeter（Java）が使える最大のメモリです。マージ出力では各サーバの値を合算して表示します。', '', '大量のスレッド・大きな応答で不足すると OutOfMemoryError になり、結果が不正確になります。'),
    @('ログ分析', '*', 'ログの文字コード（file.encoding）', '－', 'JMeter の既定の文字コードです（Windows の日本語環境は MS932）。', '', ''),
    @('ログ分析', '*', 'JMX（Loading file）', '－', '実行した JMX のパスです。', '', ''),
    @('ログ分析', '*', 'ログの期間', '日時', 'ログの最初の行と最後の行の時刻です。', '', ''),
    @('ログ分析', '*', '全スレッドグループの起動', '日時', 'すべてのスレッドグループを起動した時刻（All thread groups have been started）です。', '', ''),
    @('ログ分析', '*', 'テスト終了の通知', '日時', 'テストの終了をリスナーに通知した時刻（Notifying test listeners of end of test）です。', '', '空欄の場合は、テストが最後まで終わっていない可能性があります。'),
    @('ログ分析', '*', 'レベル', '－', 'ログのレベル（FATAL / ERROR / WARN / INFO / DEBUG。FATAL は 1 件以上ある場合に表示）です。', '', ''),
    @('ログ分析', 'ログレベル別', '件数', '行', 'そのレベルのログの行数です（スタックトレースなどの続きの行は数えません）。', 'FATAL・ERROR が 1 件以上あれば太字の警告色です。', ''),
    @('ログ分析', '*', '重要度', '重大 / 警告 / 注意 / 情報', 'よく出るメッセージの知識から付けた、結果への影響の大きさです（結果に影響しない WARN は「情報」）。', '「重大」「警告」のメッセージから確認します。', ''),
    @('ログ分析', '*', 'ロガー', '－', 'ログを出力した JMeter のクラス（o.a.j.〜 など）です。', '', ''),
    @('ログ分析', '*', 'メッセージ（例）', '－', '同じ種類のメッセージ（数字の違いは同じとみなす）の例です。', '', ''),
    @('ログ分析', 'WARN', '件数', '行', 'その種類のメッセージの件数です。', '', ''),
    @('ログ分析', '*', '最初', '時刻', 'その種類のメッセージが最初に出た時刻です。', '', ''),
    @('ログ分析', '*', '最後', '時刻', 'その種類のメッセージが最後に出た時刻です。', '', ''),
    @('ログ分析', '*', '説明・影響', '－', 'メッセージの意味と、結果への影響・対処です。', '', ''),
    @('ログ分析', 'summariser', '時刻', '時刻', 'summariser が集計を出力した時刻です。', '', 'JTL とは別に JMeter が数えた参考値です（応答時間は整数に丸めています）。'),
    @('ログ分析', 'summariser', '件数', '件', 'その区間に完了したリクエストの件数（summary +）です。', '', ''),
    @('ログ分析', '*', '区間(秒)', '秒', '集計した区間の長さです（既定 30 秒）。', '', ''),
    @('ログ分析', '*', '件/秒', '件/秒', '件数 ÷ 区間の秒数です。', '', ''),
    @('ログ分析', '*', @('平均(ms)', '最小(ms)', '最大(ms)'), 'ms', 'その区間の応答時間の平均・最小・最大です（JMeter が数えた値）。', '', ''),
    @('ログ分析', '*', '動作中', 'スレッド', 'その時点で動いていたスレッドの数（Active）です。', '', ''),
    @('ログ分析', '*', '開始済み', 'スレッド', '起動したスレッドの累計（Started）です。', '', ''),
    @('ログ分析', '*', '終了済み', 'スレッド', '終了したスレッドの累計（Finished）です。', '', ''),
    @('ログ分析', '*', '合計', '－', '試験全体の合計（summary =）の行です。', '', ''),
    @('ログ分析', '*', 'PERF のログの行', '－', 'perf 構成のスクリプトがログに出力した行（区間の切り替え・評価区間の判定結果・入力の警告とエラー）です。', '[入力エラー] と NG を含む行は警告色です。', '400 行を超える場合は、先頭の 400 行だけを表示します。'),
    @('ログ分析', '*', 'テスト終了のログの行', '－', 'standard 構成の「テスト終了処理」がログに出力した行（合計・成功・失敗の件数など）です。', '', ''),
    # ---- 送信量判定（perf 構成）
    @('送信量判定', '*', '種別', '－', 'API = API ごとの行、小計 = 計測 API・背景負荷・総合計の行（塗りのある行）です。', '', ''),
    @('送信量判定', '*', 'API / 集計', '－', 'API の番号（API01 など）、または小計の ID（SUB_M = 計測 API の計、SUB_B = 背景負荷の計、SUB_B_<グループ> = 背景負荷のグループ別の計、CONT_<グループ> = グループ計（計測+背景）、TOTAL = 総合計）です。', '', ''),
    @('送信量判定', '*', '区分', '－', '計測 / 背景です。', '', ''),
    @('送信量判定', '*', '名称', '－', 'API のラベル、または小計の名前です。', '', ''),
    @('送信量判定', '評価区間ごと', '判定', 'OK / NG / 参考', '差が ±{TOL}% 以内なら OK、超えると NG です。目標件数が 20 件未満の区間は統計的に少ないため「参考」です。', 'NG の API は、サマリーの問題点に推奨される対応（スレッド数・送信間隔の見直しなど）を表示します。', ''),
    @('送信量判定', '*', '目標件数', '件', '目標(件/秒) × 評価区間の秒数です。', '', ''),
    @('送信量判定', '*', '実績件数', '件', '評価区間に送信を開始した件数です。', '', ''),
    @('送信量判定', '*', @('平均(ms)', '90%tile(ms)', '95%tile(ms)', '99%tile(ms)', '最大(ms)'), 'ms', '区間の応答時間です。通常は perf_summary の値（1 ms 単位の度数分布・整数）、マージ出力では単一送信元 API は perf_summary・複数送信元 API と小計／総合計は件数が一致する場合に統合 JTL から再計算（小数第 1 位まで）、perf_summary が無い場合は JTL からの再計算値（小数第 1 位まで）です。', '', 'マージ出力で区間の件数が一致しない場合、パーセンタイルは空欄です。API別統計・ステージ別シートの値とは算出方法により異なることがあります。'),
    @('送信量判定', '*', '1分値 目標(件)', '件/分', '1 分あたりの目標件数（目標(件/秒) × 60）です。', '', ''),
    @('送信量判定', '*', '1分値 最小(件)', '件/分', '評価区間の 1 分ごとの送信件数の最小値です。', '', ''),
    @('送信量判定', '*', '1分値 最大(件)', '件/分', '評価区間の 1 分ごとの送信件数の最大値です。', '', ''),
    @('送信量判定', '*', '1分値 最大乖離(%)', '%', '1 分ごとの送信件数と 1 分の目標の差の最大です。', '20% を超えると警告色です（1 分の目標が 60 件以上の場合）。', ''),
    @('送信量判定', '評価区間以外', '判定', '－', '参考の判定です。', '', '負荷を変えている途中（RAMP・TRANS）・定常の先頭（SETTLE）の区間のため、送信量の判定の対象外です。目標は区間の平均の負荷倍率による目安です。'),
    # ---- ステージ別（perf 構成）
    @('ステージ別', 'ステージ別の結果', 'ステージ', '－', 'S + ステージの番号と、括弧内の負荷倍率です。', '', ''),
    @('ステージ別', 'ステージ別の結果', '目標(件/秒)', '件/秒', 'そのステージの評価区間の目標です（総合計 TOTAL の行の値。無い場合は API 別の目標の合計）。', '', ''),
    @('ステージ別', 'ステージ別の結果', '実績(件/秒)', '件/秒', 'そのステージの評価区間の実績です（総合計 TOTAL の行の値。無い場合は API 別の実績の合計）。', '', ''),
    @('ステージ別', 'ステージ別の結果', '判定', 'OK / NG / 参考 / －', 'そのステージの送信量（総合計）の判定です。差が ±{TOL}% 以内なら OK、目標件数が 20 件未満の場合は「参考（目標件数20件未満）」です。', '', ''),
    @('ステージ別', 'ステージ別の結果', 'エラー率', '%', 'そのステージの評価区間の全リクエストのエラー率です。', '', ''),
    @('ステージ別', 'ステージ別の結果', '平均(ms)', 'ms', 'そのステージの評価区間の全 API の平均応答時間です（JTL の全件から算出）。', '', ''),
    @('ステージ別', '*', '判定のパーセンタイル 全体', 'ms', 'そのステージの評価区間の全 API の {P}%tile です（JTL の全件から算出）。', '負荷倍率を上げたときの伸び方で、処理能力の余裕（キャパシティ）を判断します。', ''),
    @('ステージ別', '*', '判定のパーセンタイル 計測API', 'ms', 'そのステージの評価区間の計測 API（区分 = 計測）だけの {P}%tile です。', '', ''),
    @('ステージ別', '*', '判定のパーセンタイル 背景負荷', 'ms', 'そのステージの評価区間の背景負荷の API（区分 = 背景）だけの {P}%tile です。', '', ''),
    @('ステージ別', '*', '99%tile 全体', 'ms', 'そのステージの評価区間の全 API の 99%tile です。', '', ''),
    @('ステージ別', 'ステージ別の結果', '最大(ms)', 'ms', 'そのステージの評価区間の全 API の最大応答時間です。', '', ''),
    @('ステージ別', '*', '判定のパーセンタイル応答時間（ステージ別）', 'ms', 'ステージごとの {P}%tile（全体・計測 API・背景負荷）の縦棒グラフです。', '負荷を上げたときに応答時間が急に伸びるステージが、処理能力の限界の目安です。', ''),
    @('ステージ別', '*', 'スループット（目標と実績・件/秒）', '件/秒', 'ステージごとの目標と実績の件/秒の縦棒グラフです。', '実績が目標に届かなくなったステージは、負荷をかけきれていません。', ''),
    @('ステージ別', 'API 別の判定のパーセンタイル', 'ステージごとの列', 'ms', 'その API の、各ステージの評価区間の {P}%tile です。', '', '空欄は、そのステージにその API のリクエストが無いことを示します。'),
    @('ステージ別', '*', '変化率（値のある最後÷最初）', '倍', '値のある最後のステージ ÷ 最初のステージです（値のあるステージが 2 つ以上の場合）。', '1.5 倍以上は警告色です。', ''),
    @('ステージ別', 'API 別のスループット', 'ステージごとの列', '件/秒', 'その API の、各ステージの評価区間の件数 ÷ 評価区間の秒数です。', '', '空欄は、そのステージにその API のリクエストが無いことを示します。'),
    @('ステージ別', '*', '目標に対する割合（最後）', '%', '最後のステージの実績(件/秒) ÷ 目標(件/秒) です。', '送信量が NG で ±{TOL}% を超える場合は太字の警告色です。', ''),
    @('ステージ別', '区間別', '件数', '件', 'そのステージ・区間（JTL の STAGE_NO・PHASE 列）のリクエストの件数です。', '', ''),
    @('ステージ別', '区間別', '件/秒', '件/秒', '件数 ÷ 区間の秒数です（区間時刻表が無い場合は、最初と最後のリクエストの間の秒数）。', '', ''),
    # ---- 1分値推移（perf 構成）
    @('1分値推移', '*', '1 分ごとの送信件数（件/分）', '件/分', '総合計・計測 計・背景 計の 1 分ごとの送信件数の折れ線グラフです。', '評価区間で線が平らなら、送信量が一定に保たれています。', ''),
    @('1分値推移', '*', '分', '－', '試験の開始時刻（T0）からの分の番号（MINUTE_NO）です。', '', ''),
    @('1分値推移', '*', '開始時刻', '時刻', 'その 1 分の開始時刻です。', '', ''),
    @('1分値推移', '1 分ごと', 'ステージ', '－', 'その 1 分の中間の時刻が属するステージの番号です。', '', ''),
    @('1分値推移', '1 分ごと', '区間', '－', 'その 1 分の中間の時刻が属する区間です。', '', ''),
    @('1分値推移', '*', 'API ごとの列', '件/分', 'API ごとの、その 1 分に送信を始めた件数です（列名は API の番号）。', '急な落ち込みは、応答の停止・エラーの手掛かりです。', ''),
    @('1分値推移', '*', '計測 計', '件/分', '計測 API の合計（SUB_M）です。', '', ''),
    @('1分値推移', '*', '背景 計', '件/分', '背景負荷の API の合計（SUB_B）です。', '', ''),
    @('1分値推移', '*', '背景負荷のグループ別の計の列', '件/分', '背景負荷の集計グループごとの合計（SUB_B_<グループ>）です。', '', ''),
    @('1分値推移', '*', '総合計', '件/分', '全 API の合計（TOTAL）です。', '', ''),
    @('1分値推移', '評価区間の 1 分値', 'ステージ', '－', 'S + ステージの番号です。', '', ''),
    @('1分値推移', '*', '列', '－', '1 分ごとの送信件数の表の列名です。', '', ''),
    @('1分値推移', '*', 'API（ラベル）・集計', '－', 'その列の API のラベル、または小計の名前です。', '', ''),
    @('1分値推移', '*', '対象の分数', '分', '評価区間の内側に収まる 1 分の数です。', '', '0 の場合は、評価区間が短く、1 分の区切りが区間の内側に収まらなかったことを示します。'),
    @('1分値推移', '*', '目標(件/分)', '件/分', '1 分あたりの目標件数です。', '', ''),
    @('1分値推移', '*', '平均(件/分)', '件/分', '対象の 1 分値の平均です。', '', ''),
    @('1分値推移', '*', '最小(件/分)', '件/分', '対象の 1 分値の最小値です。', '', ''),
    @('1分値推移', '*', '最大(件/分)', '件/分', '対象の 1 分値の最大値です。', '', ''),
    @('1分値推移', '*', '標準偏差', '件/分', '対象の 1 分値の標準偏差です。', '', ''),
    @('1分値推移', '*', '変動係数', '%', '標準偏差 ÷ 平均（1 分値のばらつきの大きさ）です。', '送信量が一定に保たれていれば小さくなります。1 分 60 件以上で 10% を超えると警告色です。', ''),
    # ---- 試験情報
    @('試験情報', 'マージ元 ZIP 一覧', 'ZIP ファイル', '－', '統合した各実行サーバの ZIP ファイル名です。', '', ''),
    @('試験情報', 'マージ元 ZIP 一覧', 'RUN ID', '－', 'その ZIP 内の実行結果の RUN ID です。', '', ''),
    @('試験情報', 'マージ元 ZIP 一覧', '送信対象', '－', 'その実行サーバで指定されていた送信対象（SEND_ONLY）または実行 API の概要です。', '', ''),
    @('試験情報', 'マージ元 ZIP 一覧', 'ZIP パス', '－', '読み込んだ ZIP ファイルのフルパスです。', '', ''),
    @('試験情報', '*', '種類', '－', 'ファイルの種類（JTL・JMeter ログ・HTML レポート・集計 CSV・実行計画など）です。', '', ''),
    @('試験情報', '*', 'ファイル', '－', '結果フォルダのファイル名です。', '', ''),
    @('試験情報', '*', 'サイズ(KB)', 'KB', 'ファイルの大きさです。', '', ''),
    @('試験情報', '*', '更新日時', '日時', 'ファイルの更新日時です。', '', ''),
    @('試験情報', '*', '使い方', '－', 'このレポートでの使い方です（使用 / 参考 / 未使用とその理由）。', '未使用のファイルは、理由（別のファイルを使用など）を確認します。', ''),
    @('試験情報', '*', '件数・行数', '－', '読み込んだ件数・行数です。', '', ''),
    @('試験情報', '*', '確認項目', '－', '照合の内容（どのファイルの何を比べたか）です。', '', ''),
    @('試験情報', '*', 'JTL', '－', '集計に使った JTL の値です。', '', ''),
    @('試験情報', '*', 'ほかのファイル', '－', '比べたファイル（HTML レポートの statistics.json・結果ログ・perf_summary など）の値です。', '', ''),
    @('試験情報', '*', '結果', '一致 / 差あり / 参考', '照合の結果です。', '', '差ありの場合は、同じ実行の結果か・ファイルが途中で切れていないかを確認します。'),
    @('試験情報', '*', '項目', '－', '判定の基準・算出方法の項目です。', '', ''),
    @('試験情報', 'このレポートの判定基準', '値', '－', 'このレポートで使った値です。', '', ''),
    @('試験情報', '*', '変更方法', '－', '値を変更するパラメータ（jmeter_report.bat のオプション）です。（固定）は変更できません。', '', ''),
    @('試験情報', '*', '名前', '－', '-J で指定したプロパティの名前です（jmeter.log の Setting JMeter property）。', '', ''),
    @('試験情報', '実行時のプロパティ', '値', '－', 'そのプロパティの値です。', '', ''),
    @('試験情報', '*', 'プロパティファイルのパス', '－', '-q で読み込んだプロパティファイルのパスです（jmeter.log の Loading additional properties from）。', '', ''),
    @('試験情報', '*', '計測の負荷倍率', '倍', '区間の開始 → 終了の、計測 API の負荷倍率です。', '', ''),
    @('試験情報', '*', '背景の負荷倍率', '倍', '区間の開始 → 終了の、背景負荷の負荷倍率です。', '', ''),
    @('試験情報', '*', 'パターン', '－', '負荷パターン（P0 スモーク・P1 ピーク・P2 長時間・P3 段階増加）です。', '', ''),
    @('試験情報', '*', '負荷倍率（段階）', '倍', 'ステージごとの負荷倍率です。', '', ''),
    @('試験情報', '*', '時間の設定', '秒', 'Ramp-Up・段階間の Ramp-Up・各段階の定常・安定待ちの秒数です。', '', ''),
    @('試験情報', '*', '総実行時間', '秒', '試験全体の時間です。', '', ''),
    @('試験情報', '*', '計測 API の呼び出し方 ／ 背景負荷の倍率', '－', '計測 API の呼び出し方（independent = API ごとのスレッドで送信、chain = 連続実行モード（M00）のスレッドが順に送信）と、背景負荷の倍率（follow = 計測 API と同じ倍率、fixed = 1 段目の倍率で固定）です。', '', ''),
    @('試験情報', '*', '100%時(件/秒)', '件/秒', '負荷倍率 100% のときの目標の件/秒です。', '', ''),
    @('試験情報', '*', '100%時(件/時)', '件/時', '負荷倍率 100% のときの目標の件/時（API 定義の送信量）です。', '', ''),
    @('試験情報', '*', '最大倍率時(件/秒)', '件/秒', '最大の負荷倍率のときの目標の件/秒です。', '', ''),
    @('試験情報', '*', 'スレッド数', 'スレッド', 'その API のスレッド数です（M00で実行 の場合は、連続実行モードのスレッド数）。', '', ''),
    @('試験情報', '*', '算出', '－', 'スレッド数の決め方です（自動 = 件/秒 × 最大の負荷倍率 × 設計応答時間 × 安全係数、指定、M00で実行 = 連続実行モード）。', '', ''),
    @('試験情報', '*', '1スレッドの送信間隔(秒)', '秒', '最大の負荷倍率のときの、1 スレッドの送信間隔です。', '', '応答時間がこの間隔より長くなると、目標の件数を送れなくなります。'),
    @('試験情報', '*', 'コマンドの行', '－', '区間ごとに JMeter の HTML レポートを作るコマンド（perf_report_cmds の内容）です。', '# で始まる行は説明（アクセントの色）です。', ''),
    # ---- 周期・スパイク分析
    @('周期・スパイク分析', '判定のまとめ', '遅延サンプルの基準', '－', '遅延サンプル（応答時間の遅いリクエスト）とみなす応答時間の基準です。既定は API ごとに「中央値の 2 倍以上 かつ 中央値 + 200 ms 以上」、-SlowThreshold で ms を指定するとすべての API に同じ値を使います。', '各 API の基準の値は「API 別の遅延サンプル」の表の「遅延の基準(ms)」です。', '判定（合格 / 不合格）には使いません。遅延の集中・周期を調べるための区切りです。'),
    @('周期・スパイク分析', '判定のまとめ', '遅延サンプル', '件', '応答時間が遅延サンプルの基準以上のリクエストの件数と、全体に対する割合・平均応答時間です。', '', ''),
    @('周期・スパイク分析', '判定のまとめ', 'スパイク', '回', '遅延サンプルが短い時間に集中した「スパイク」の回数・合計の秒数・スパイク中の遅延サンプルの割合・平均・最大です。スパイクの秒 = 遅延サンプルが 3 件以上・その秒に開始したリクエストの 10% 以上で、偶然では起きにくい件数（λ + 4√λ + 1 件以上。λ = スパイク以外の時間の遅延の割合 × その秒の件数）の秒。間の 1 秒の空きまでは 1 回のスパイクとします。', '遅延サンプルの大半がスパイク中なら、一部のリクエストがばらばらに遅いのではなく、ある時刻に全体（または一部の API）がまとめて遅くなっています。3 回以上で問題点（注意）に挙げます。', '1 秒ごとに数えるため、時系列シートの間隔や 1 分ごとの集計では見えない短い遅延も検出します。'),
    @('周期・スパイク分析', '判定のまとめ', 'スパイクの周期', '秒', 'スパイクの山（遅延サンプルが最も多い 1 秒）の間隔から求めた周期です。候補の周期の 1～4 倍 ± 5%（最小 1 秒）に入る間隔が最も多い候補を選び、間隔の 6 割以上が当てはまる場合に周期とします。', '約 60 秒などの一定の周期は、定期的に動く処理（GC・接続プールの検査・監視の収集・バッチ・cron・DB のイベント）や、一定の時間で作り直す接続（JMeter の httpclient4.time_to_live など）の手掛かりです。', 'スパイクが 4 回未満の場合は判断しません。検出できなかったスパイクがあると間隔は周期の 2 倍・3 倍になるため、1～4 倍まで一致とみなします。'),
    @('周期・スパイク分析', '判定のまとめ', 'スパイクの時刻（毎分の何秒目か）', '秒', 'スパイクの山の時刻の秒（毎分 0～59 秒）が最も集まる 3 秒（前後 1 秒）と、その回数です。6 割以上が集まる場合に「集中」とします。', '毎分同じ秒に起きる場合は、時刻に同期した定期処理（監視の収集・cron・DB のイベント）や、正確に 60 秒ごとに動く処理が疑われます。同じ時刻のサーバ側のログ・メトリクスと突き合わせます。', '時刻は JTL の timeStamp（JMeter を実行したマシンの時計）です。サーバの時計とずれている場合は補正して比べます。'),
    @('周期・スパイク分析', '判定のまとめ', '遅延の主な内訳（増分）', 'ms・%', '遅延サンプルと、同じ API の通常のリクエスト（遅延サンプル以外）の平均応答時間の差（増分）と、その内訳（接続 = Connect・処理待ち = Latency − Connect・受信 = 応答時間 − Latency）です。API ごとの差を遅延サンプルの件数で平均します。', '処理待ちが大半 → サーバ側（AP・DB）の処理の停止・待ち、接続が大半 → 接続の確立（TCP・TLS・名前解決・ロードバランサ）、受信が大半 → 応答の大きさ・帯域・送信の途中の停止。', 'JTL に Latency 列が無い場合は内訳が分かりません。Connect 列が無い場合、処理待ちは接続の確立を含みます。'),
    @('周期・スパイク分析', '判定のまとめ', '新規接続と遅延', '%', '遅延サンプルのうち新規接続（Connect > 0）のリクエストの割合と、全体の新規接続の割合です。', '遅延サンプルの新規接続の割合が全体より大きく偏っている（50% 以上かつ全体の 2 倍以上）場合は、接続の確立が遅延の原因です（問題点（注意））。同じ程度なら、新規接続と遅延は関係ありません。', ''),
    @('周期・スパイク分析', '*', 'スレッドごとの再接続の間隔', '秒', '同じスレッドで新規接続（Connect > 0）が起きた間隔の中央値・10%・90% と、JMeter の httpclient4.time_to_live（接続の最大再利用時間）との比較です。10%・中央値・90% は応答時間と同じ算出（位置 = p × (件数 + 1) ÷ 100 の補間）です。', '中央値が time_to_live × 0.95 ～ time_to_live × 1.25 + 5 秒に入る場合は、JMeter が time_to_live を過ぎた接続を作り直していることを示します。', 'time_to_live は -q のプロパティファイル・-J の値（無ければ JMeter 5.6.3 の既定値 60,000 ms）です。'),
    @('周期・スパイク分析', '判定のまとめ', 'JMeter 側の一時停止の兆候', '－', 'スパイクの 1 秒前～1 秒後に、リクエストの開始が止まった時間（連続して開始した 2 つのリクエストの間隔の最大）を、通常の秒と比べた結果です。300 ms 以上かつ通常の秒の 4 倍以上をスパイクの半数以上（2 回以上）で認めた場合に「あり」とします（問題点（注意））。', '「あり」の場合、応答時間の遅れは JMeter（負荷をかける側）の一時停止（GC の停止・CPU 不足・仮想マシンの一時停止）で生じた可能性があります。JMeter の GC ログ（JVM_ARGS に -Xlog:gc*:file=gc.log:time,uptime）と CPU を確認します。', 'スレッドの使用率（応答を待っていた時間の割合）が 50% を超える場合は、サーバの遅延でも開始が止まるため判断しません。'),
    @('周期・スパイク分析', '*', '所見（番号付きの文）', '－', '判定のまとめの数値から読み取れること（スパイクの有無・周期・時刻、遅延の内訳、新規接続と JMeter の再接続、JMeter 側の一時停止の兆候、スパイクで遅延した集計グループ・API、summariser・HTML レポート・監視の集計の粒度による見え方）を文章にしたものです。', '原因の切り分けの順: JMeter 側の一時停止 → 接続の確立（新規接続） → サーバの処理待ち（同じ時刻のサーバ側の処理）。', 'JMeter の結果だけから分かる範囲の手掛かりです。原因の特定には、同じ時刻のサーバ側のログ・メトリクスが必要です。'),
    @('周期・スパイク分析', 'API 別の遅延サンプル', '件数', '件', 'その API の全リクエストの件数です。', '', ''),
    @('周期・スパイク分析', '*', '遅延の基準(ms)', 'ms', 'その API の遅延サンプルの基準（自動: 中央値の 2 倍と中央値 + 200 ms の大きい方。-SlowThreshold の指定時はその値）です。', '', ''),
    @('周期・スパイク分析', 'API 別の遅延サンプル', '遅延件数', '件', 'その API の遅延サンプルの件数です。', '', ''),
    @('周期・スパイク分析', 'API 別の遅延サンプル', '遅延の割合', '%', '遅延件数 ÷ 件数です。', '1% 以上は警告色です。', ''),
    @('周期・スパイク分析', '*', 'スパイク中の遅延の割合', '%', 'スパイクの最初～最後の秒に開始したリクエストのうち、遅延サンプルの割合です。', '10% 以上でスパイク外の 3 倍以上の API（太字の警告色）は、スパイクで遅延した API です。', 'API と秒の組み合わせが 400 万を超える場合は省略します。'),
    @('周期・スパイク分析', '*', 'スパイク外の遅延の割合', '%', 'スパイク以外の時間に開始したリクエストのうち、遅延サンプルの割合です。', '', ''),
    @('周期・スパイク分析', 'API 別の遅延サンプル', '遅延の平均(ms)', 'ms', 'その API の遅延サンプルの平均応答時間です。', '', ''),
    @('周期・スパイク分析', '*', '通常の平均(ms)', 'ms', '遅延サンプル以外のリクエストの平均応答時間です。', '', ''),
    @('周期・スパイク分析', '*', '増分(ms)', 'ms', '遅延の平均 − 通常の平均です（遅延サンプルがどれだけ遅くなったか）。', '', ''),
    @('周期・スパイク分析', '*', '増分のうち接続(ms)', 'ms', '遅延サンプルと通常のリクエストの平均 Connect（TCP・TLS の接続の確立）の差です。', '増分の大半なら、接続の確立が遅延の原因です。', 'JTL に Connect 列が無い場合は「-」です。'),
    @('周期・スパイク分析', '*', '増分のうち処理待ち(ms)', 'ms', '遅延サンプルと通常のリクエストの平均処理待ち（Latency − Connect: 送信してから最初の 1 バイトを受け取るまで）の差です。', '増分の大半なら、サーバ側の処理の停止・待ちが遅延の原因です。', 'JTL に Latency 列が無い場合は「-」です。'),
    @('周期・スパイク分析', '*', '増分のうち受信(ms)', 'ms', '遅延サンプルと通常のリクエストの平均受信時間（応答時間 − Latency）の差です。', '増分の大半なら、応答の受信（大きさ・帯域・送信の途中の停止）が遅延の原因です。', 'JTL に Latency 列が無い場合は「-」です。'),
    @('周期・スパイク分析', '*', '新規接続の割合（遅延）', '%', '遅延サンプルのうち新規接続（Connect > 0）のリクエストの割合です。', '新規接続の割合（全体）より大きく偏っている場合は、接続の確立が遅延の原因です。', 'JTL に Connect 列が無い場合は「-」です。'),
    @('周期・スパイク分析', '*', '新規接続の割合（全体）', '%', 'その API の全リクエストのうち新規接続（Connect > 0）のリクエストの割合です。', '', 'JTL に Connect 列が無い場合は「-」です。'),
    @('周期・スパイク分析', '集計グループ別', 'グループ', '－', 'perf 構成の集計グループ（JTL の CONTAINER 列）です。', '', ''),
    @('周期・スパイク分析', '*', 'API の数', '個', 'その集計グループの API の数です。', '', ''),
    @('周期・スパイク分析', '集計グループ別', '件数', '件', 'その集計グループの API の全リクエストの件数です。', '', ''),
    @('周期・スパイク分析', '集計グループ別', '遅延件数', '件', 'その集計グループの遅延サンプルの件数です。', '', ''),
    @('周期・スパイク分析', '*', 'スパイク中の件数', '件', 'スパイクの最初～最後の秒に開始した、その集計グループのリクエストの件数です。', '', ''),
    @('周期・スパイク分析', '*', 'スパイクでの遅延', 'あり / なし / －', 'スパイク中の件数が 5 件以上で、スパイク中の遅延の割合が 10% 以上かつスパイク外の 3 倍以上なら「あり」です。', '一部の集計グループだけ「あり」なら、そのグループの接続先（サーバ・DB など）の処理が原因の可能性が高く、すべて「あり」なら JMeter・ネットワーク・共通の基盤を疑います。', '「－」はスパイク中の件数が少なく判断できないことを示します。'),
    @('周期・スパイク分析', '集計グループ別', 'API（ラベル）', '－', 'その集計グループの API（ラベル）です。', '', ''),
    @('周期・スパイク分析', 'スパイクの一覧', 'No', '－', 'スパイクの番号（発生順）です。', '', '先頭の 200 回だけを表示します。'),
    @('周期・スパイク分析', '*', '発生時刻', '日時', 'スパイクの山（遅延サンプルが最も多い 1 秒）の開始の時刻です。', '同じ時刻のサーバ側のログ・メトリクスと突き合わせます。', ''),
    @('周期・スパイク分析', '*', '継続(秒)', '秒', 'スパイクの最初の秒から最後の秒までの秒数です。', '', ''),
    @('周期・スパイク分析', '*', '前回からの間隔(秒)', '秒', '前のスパイクの山からの秒数です。', '同じ値が続く場合は、周期的に起きています。', ''),
    @('周期・スパイク分析', '*', '毎分の秒', '秒', 'スパイクの山の時刻の秒（毎分 0～59 秒）です。', '', ''),
    @('周期・スパイク分析', 'スパイクの一覧', '区間', '－', 'perf 構成の区間（S + ステージの番号と区間の種類。例: S1 EVAL）です。', '', ''),
    @('周期・スパイク分析', 'スパイクの一覧', '件数', '件', 'スパイクの最初～最後の秒に開始したリクエストの件数です。', '', ''),
    @('周期・スパイク分析', 'スパイクの一覧', '遅延件数', '件', 'そのうち遅延サンプルの件数です。', '', ''),
    @('周期・スパイク分析', 'スパイクの一覧', '遅延の割合', '%', '遅延件数 ÷ 件数です。', '', ''),
    @('周期・スパイク分析', 'スパイクの一覧', '遅延の平均(ms)', 'ms', 'スパイク中の遅延サンプルの平均応答時間です。', '', ''),
    @('周期・スパイク分析', 'スパイクの一覧', '最大(ms)', 'ms', 'スパイク中に開始したリクエストの応答時間の最大値です。', '', ''),
    @('周期・スパイク分析', 'スパイクの一覧', '平均Connect(ms)', 'ms', 'スパイク中の遅延サンプルの平均 Connect（接続の確立）です。', '', 'JTL に Connect 列が無い場合は「-」です。'),
    @('周期・スパイク分析', '*', '平均処理待ち(ms)', 'ms', 'スパイク中の遅延サンプルの平均処理待ち（Latency − Connect）です。', '', 'JTL に Latency 列が無い場合は「-」です。'),
    @('周期・スパイク分析', 'スパイクの一覧', '新規接続の割合', '%', 'スパイク中の遅延サンプルのうち新規接続（Connect > 0）の割合です。', '', 'JTL に Connect 列が無い場合は「-」です。'),
    @('周期・スパイク分析', '*', '開始の最大の空白(ms)', 'ms', 'スパイクの 1 秒前～1 秒後に、連続して開始した 2 つのリクエストの間隔の最大（送信元ごと。複数 ZIP のマージでは ZIP ごと）です。', '通常の秒より大きく、300 ms 以上の場合は JMeter 側の一時停止の兆候です。', ''),
    @('周期・スパイク分析', '*', '開始の停止', '●', '開始の最大の空白が 300 ms 以上かつ通常の秒の 4 倍以上のスパイクです。', '', ''),
    @('周期・スパイク分析', '*', '主な API（遅延件数）', '－', 'そのスパイクで遅延サンプルが多い API（上位 3 つ）と件数です。', '', ''),
    @('周期・スパイク分析', '*', '時刻の秒ごとの遅延の割合', '%', '時刻の秒（毎分 0～59 秒）ごとの遅延の割合の縦棒グラフです。', '特定の秒だけ高い場合は、時刻に同期した定期処理が疑われます。', ''),
    @('周期・スパイク分析', '*', '秒（毎分）', '秒', '時刻の秒（毎分 0～59 秒）です。', '', ''),
    @('周期・スパイク分析', '毎分の何秒目か', '件数', '件', '試験全体で、その秒（毎分）に開始したリクエストの件数の合計です。', '', ''),
    @('周期・スパイク分析', '毎分の何秒目か', '遅延件数', '件', 'そのうち遅延サンプルの件数です。', '', ''),
    @('周期・スパイク分析', '毎分の何秒目か', '遅延の割合', '%', '遅延件数 ÷ 件数です。', '', ''),
    @('周期・スパイク分析', '*', 'スパイクの山', '回', 'その秒にスパイクの山があった回数です。', 'スパイクの 3 割以上が集まる秒は太字の警告色です。', ''),
    @('周期・スパイク分析', '*', '間隔(秒)', '秒', 'スパイクの山の間隔（秒）です。', '', ''),
    @('周期・スパイク分析', '*', '回数', '回', 'その間隔の回数です。', '', ''),
    @('周期・スパイク分析', 'スパイクの間隔', '割合', '%', 'その間隔の回数 ÷ 間隔の総数です。', '', ''),
    @('周期・スパイク分析', '*', '新規接続の件数', '件', '新規接続（Connect > 0: 接続を新しく作った）リクエストの件数と、全体に対する割合です。', '', 'JTL に Connect 列が無い場合は「-」です。'),
    @('周期・スパイク分析', '*', '再接続の間隔（スレッドごと）', '秒', '同じスレッドで新規接続が起きた間隔の回数・中央値・10%・90% です。10%・中央値・90% は応答時間と同じ算出（位置 = p × (件数 + 1) ÷ 100 の補間）です。', '', ''),
    @('周期・スパイク分析', '*', 'httpclient4.time_to_live', 'ms', 'JMeter（HttpClient4）の接続の最大再利用時間です。この時間を過ぎた接続は、次のリクエストの前に作り直します。', '', '-q のプロパティファイル・-J の値。無ければ JMeter 5.6.3 の既定値（60,000 ms）。'),
    @('周期・スパイク分析', '*', 'time_to_live と一致する間隔の割合', '%', '再接続の間隔のうち、time_to_live × 0.95 ～ time_to_live × 1.25 + 5 秒に入る割合です。', '高い場合は、新規接続のほとんどが time_to_live による作り直しです。', ''),
    @('周期・スパイク分析', '*', '遅延の間隔（スレッドごと）', '秒', '同じスレッドで遅延サンプルが起きた間隔の回数・中央値・10%・90% です。10%・中央値・90% は応答時間と同じ算出（位置 = p × (件数 + 1) ÷ 100 の補間）です。', '再接続の間隔と同じ程度なら、各スレッドの再接続のたびに遅延している可能性があります。', ''),
    @('周期・スパイク分析', '*', '応答時間（1 秒ごと・ms）', 'ms', '1 秒ごとの平均と最大の応答時間の折れ線グラフ（スパイクの山が最も多い 10 分間）です。', '最大の線が一定の間隔で跳ね上がる場合は、周期的なスパイクです。', ''),
    @('周期・スパイク分析', '*', '遅延件数（1 秒ごと）', '件', '1 秒ごとの遅延サンプルの件数の縦棒グラフです。', '', ''),
    @('周期・スパイク分析', '1 秒ごとの推移', '時刻', '時刻', 'その 1 秒の開始の時刻です。', '', ''),
    @('周期・スパイク分析', '1 秒ごとの推移', '件数', '件', 'その 1 秒に開始したリクエストの件数です。', '', ''),
    @('周期・スパイク分析', '1 秒ごとの推移', '平均(ms)', 'ms', 'その 1 秒に開始したリクエストの平均応答時間です。', '', ''),
    @('周期・スパイク分析', '1 秒ごとの推移', '最大(ms)', 'ms', 'その 1 秒に開始したリクエストの最大応答時間です。', '', ''),
    @('周期・スパイク分析', '1 秒ごとの推移', '遅延件数', '件', 'その 1 秒に開始した遅延サンプルの件数です。', '', ''),
    @('周期・スパイク分析', '*', '新規接続', '件', 'その 1 秒に開始した新規接続（Connect > 0）のリクエストの件数です。', '', 'JTL に Connect 列が無い場合は「-」です。'),
    @('周期・スパイク分析', '*', 'スパイク', '●', 'スパイクの秒です。', '', '')
)
# パーセンタイルの列（列名の数字ごとに説明を作る）
foreach ($x0 in @('75', '90', '95', '99', '99.9')) {
    $script:ItemDescs += , @('*', '*', ($x0 + '%tile(ms)'), 'ms', ('全体の ' + $x0 + '% のリクエストがこの値以下になる応答時間（パーセンタイル）です。全件を小さい順に並べ、位置 = ' + $x0 + ' ×（件数 + 1）÷ 100 の前後の値を直線で補間します（JMeter の HTML レポートと同じ算出方法）。'),
        '性能要件・SLA は 90%tile や 95%tile で決めることが多い指標です。', 'JMeter の HTML レポートは API ごとに直近の 20,000 件だけで計算するため、件数が 20,000 件を超える API は値が異なります。')
}
$script:ItemDescMap = $null
# 項目の説明の索引（"シート|項目名" → 説明の一覧）
function Get-ItemDescMap {
    if ($script:ItemDescMap) { return $script:ItemDescMap }
    $m = @{}
    foreach ($e in $script:ItemDescs) {
        foreach ($k in @($e[2])) {
            $mk = [string]$e[0] + '|' + [string]$k
            if (-not $m.ContainsKey($mk)) { $m[$mk] = New-Object System.Collections.Generic.List[object] }
            $m[$mk].Add($e)
        }
    }
    $script:ItemDescMap = $m
    return $m
}
# 項目の説明を探す（シート・表 → シート・* → *・表 → *・*）。見つからなければ $null
function Find-ItemDesc([string]$sheet, [string]$secKey, [string]$key) {
    $m = Get-ItemDescMap
    foreach ($s in @($sheet, '*')) {
        $mk = $s + '|' + $key
        if (-not $m.ContainsKey($mk)) { continue }
        $any = $null
        foreach ($e in $m[$mk]) {
            if ([string]$e[1] -eq '*') { if ($null -eq $any) { $any = $e } }
            elseif ($secKey.StartsWith([string]$e[1], $script:Ord)) { return $e }
        }
        if ($any) { return $any }
    }
    return $null
}
# 説明の中の {P} などを、このレポートの作成に使った値に置き換えるための表
function Get-ItemVars($Rep) {
    $P = [int]$Rep.Opt.Pct
    $p2 = 99
    if ($P -eq 99) { $p2 = 95 }
    return @{ '{P}' = [string]$P; '{P2}' = [string]$p2; '{RT}' = (Format-Limit $Rep.Opt.RtLimit); '{RT80}' = (Format-Limit (Get-ScaledLimit $Rep.Opt.RtLimit 0.8)); '{ERR}' = ([double]$Rep.Opt.ErrLimit).ToString($script:Inv)
        '{T}' = (N0 $Rep.D.ApdexT); '{F}' = (N0 $Rep.D.ApdexF); '{TOL}' = ([double]$Rep.Tol).ToString($script:Inv); '{SEC}' = [string]$Rep.A.BucketSec }
}
function Expand-ItemText([string]$s, $vars) {
    if (-not $s) { return '' }
    foreach ($k in $vars.Keys) { $s = $s.Replace([string]$k, [string]$vars[$k]) }
    return $s
}
# レポートの各シートの記録 → 出力項目一覧の行（シートの順・シートの上から順。同じ表の同じ項目は 1 行にまとめる）
function Get-ItemRows($book, $Rep) {
    $vars = Get-ItemVars $Rep
    $P = [int]$Rep.Opt.Pct
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($sh in $book.Sheets) {
        # 表の右・上に置いたもの（グラフ・API 別の推移など）もシートでの位置の順に並べる（同じ位置は記録した順）
        $items = @($sh.Items | Sort-Object @{ Expression = { $_.Row } }, @{ Expression = { $_.Col } }, @{ Expression = { $_.Seq } })
        $groups = New-Object System.Collections.Specialized.OrderedDictionary
        foreach ($it in $items) {
            $gk = [string]$it.SecKey + "`t" + [string]$it.Kind + "`t" + [string]$it.Key
            if (-not $groups.Contains($gk)) {
                $groups.Add($gk, @{ SecKey = [string]$it.SecKey; Secs = (New-Object System.Collections.Generic.List[string]); Kind = [string]$it.Kind; Key = [string]$it.Key
                        Labels = (New-Object System.Collections.Generic.List[string]); Ref = [string]$it.Ref })
            }
            $g = $groups[$gk]
            if (-not $g.Secs.Contains([string]$it.Sec)) { $g.Secs.Add([string]$it.Sec) }
            if (-not $g.Labels.Contains([string]$it.Label)) { $g.Labels.Add([string]$it.Label) }
        }
        $first = $true
        foreach ($g in $groups.Values) {
            # 表の名前: 見出しが 1 つならその見出し（レポートの表記）、ステージごとの表など複数なら一覧での名前
            $sec = $g.SecKey
            if ($g.Secs.Count -eq 1 -and $g.Secs[0]) { $sec = $g.Secs[0] }
            # 項目名: レポートの表記。列名が API 名・応答コードなどで変わる列は、一覧での名前と実際の列名（先頭の 6 つ）
            $name = $g.Labels[0]
            if ($g.Labels.Count -gt 1 -or $g.Key.EndsWith('の列', $script:Ord)) {
                $shown = @($g.Labels | Select-Object -First 6)
                $more = ''
                if ($g.Labels.Count -gt 6) { $more = ' ほか ' + ($g.Labels.Count - 6) + ' 列' }
                $name = $g.Key + "`n（" + ($shown -join '・') + $more + '）'
            }
            $e = Find-ItemDesc $sh.Name $g.SecKey $g.Key
            $unit = '－'; $desc = ''; $point = ''; $caut = ''; $missing = $false
            if ($e) { $unit = [string]$e[3]; $desc = Expand-ItemText ([string]$e[4]) $vars; $point = Expand-ItemText ([string]$e[5]) $vars; $caut = Expand-ItemText ([string]$e[6]) $vars }
            else { $missing = $true; $desc = '（説明が未登録です）' }
            # 判定に使うパーセンタイルの列（API別統計・応答時間分布）は、そのことを見方に加える
            if (($sh.Name -eq 'API別統計' -or $sh.Name -eq '応答時間分布') -and ($g.Key.StartsWith($P.ToString() + '%tile', $script:Ord) -or ($P -eq 50 -and $g.Key -eq '中央値(ms)'))) {
                $point = ('判定に使うパーセンタイルです（基準 ' + $vars['{RT}'] + ' ms 以下。超えた値は太字の警告色）。' + $point).Trim()
            }
            $rows.Add(@{ Sheet = $sh.Name; First = $first; Sec = $sec; Name = $name; Kind = $g.Kind; Unit = $unit; Desc = $desc; Point = $point; Caution = $caut; Ref = $g.Ref; Missing = $missing; Key = $g.Key })
            $first = $false
        }
        if ($groups.Count -eq 0) {
            # 項目を出力していないシート（jmeter.log が無いなど）は、その理由（目次の内容）を 1 行で示す
            $rows.Add(@{ Sheet = $sh.Name; First = $true; Sec = '－'; Name = '（項目なし）'; Kind = '－'; Unit = '－'; Desc = ($sh.Toc -join '、'); Point = ''; Caution = ''; Ref = ''; Missing = $false; Key = '' })
        }
    }
    return , $rows
}
# 出力項目一覧のブック（概要・項目一覧）を作る
function Build-ItemBook($book, $Rep, [string]$reportName) {
    $rows = Get-ItemRows $book $Rep
    $ib = New-Book ('JMeter 性能試験結果レポート 出力項目一覧 ' + $reportName)
    $sub = $Rep.TitleLine
    # ---------------------------------------------------------------- 概要
    $sh = New-Sheet $ib '概要'
    $sh.TabColor = $script:CAccent
    $sh.Landscape = $false
    SetW $sh 1 1.6
    SetWs $sh 2 @(18, 12, 10, 14, 58)
    $last = 6
    SetC $sh 1 2 'JMeter 性能試験結果レポート　出力項目一覧' 'cover'
    SetH $sh 1 36
    SetM $sh 2 2 2 $last $sub 'n.s9.wrap'
    $r = 4
    $r = H2 $sh $r 'この資料について' $last
    foreach ($t0 in @(
            ('レポート「' + $reportName + '」の各シートに実際に出力した表・グラフ・項目（表の列・項目名・主要指標・判定項目など）の一覧と、その意味・算出方法・見方です。'),
            'レポートの作成時に、レポートへ書き込んだ内容から作っています。この結果に無い表・列（perf 構成だけの表、エラーが無い場合の表、JTL に無い列など）は載りません。',
            '説明・見方の数値（判定の基準・パーセンタイル・Apdex のしきい値・送信量の許容誤差など）は、このレポートの作成に使った値です。',
            ('判定ロジック（問題点の判定条件）・用語・よくある問題と対策は、説明書「' + $script:GuideName + '.xlsx」（jmeter_report.bat -Guide で出力）を参照してください。'))) {
        SetM $sh $r 2 $r $last $t0 'n.wrap.top'
        $r++
    }
    $r++
    $r = H2 $sh $r '対象のレポート' $last
    $A = $Rep.A
    $kvs = New-Object System.Collections.Generic.List[object]
    $kvs.Add(@('レポートのファイル', $reportName))
    foreach ($ov in $Rep.Overview) { if ($ov[0] -eq 'テストプラン' -or $ov[0] -eq '構成' -or $ov[0] -eq 'RUN ID') { $kvs.Add(@($ov[0], [string]$ov[1])) } }
    $kvs.Add(@('作成日時', (Get-Date).ToString('yyyy/MM/dd HH:mm', $script:Inv)))
    $kvs.Add(@('判定の基準', ('エラー率 ≦ ' + (Expand-ItemText '{ERR}' (Get-ItemVars $Rep)) + '%・' + $Rep.Opt.Pct + '%tile ≦ ' + (Format-Limit $Rep.Opt.RtLimit) + ' ms・Apdex 満足 ' + (N0 $Rep.D.ApdexT) + ' ms / 許容 ' + (N0 $Rep.D.ApdexF) + ' ms')))
    foreach ($kv in $kvs) { KV $sh $r 2 3 4 $last $kv[0] $kv[1]; $r++ }
    $vst = 'kvv.wb'
    if ($Rep.Verdict.Level -eq '合格') { $vst = 'kvv.nvb' }
    KV $sh $r 2 3 4 $last '総合判定' $Rep.Verdict.Level $vst
    $r += 2
    # シート別の件数（項目一覧の各シートの先頭の行へのリンク）
    $r = H2 $sh $r 'シート別の出力項目' $last
    $sum = New-Object System.Collections.Generic.List[object]
    $no = 1
    foreach ($sh2 in $book.Sheets) {
        $sr = @($rows | Where-Object { $_.Sheet -eq $sh2.Name })
        $secs = @($sr | Where-Object { $_.Kind -ne '－' } | ForEach-Object { $_.Sec } | Select-Object -Unique)
        $cnt = @($sr | Where-Object { $_.Kind -ne '－' }).Count
        # 出力した内容: シートの目次の記録（サマリーは目次を持たないため、出力した表の見出し）
        $what = $sh2.Toc -join '、'
        if (-not $what) { $what = $secs -join '、' }
        $sum.Add(@($sh2.Name, $secs.Count, $cnt, ('No.' + $no + ' ～ ' + ($no + $sr.Count - 1)), $what))
        $no += $sr.Count
    }
    $tb = Write-Table $sh $r 2 @((Col 'シート'), (Col '表・グラフ' 'int' 'c'), (Col '項目' 'int' 'c'), (Col '項目一覧の行' '' 'c'), (Col '出力した内容' '' '' 1 $true)) $sum
    $sumTop = $tb.FirstRow
    $r = $tb.NextRow
    $r = Note $sh ($r - 1) 'シート名をクリックすると、項目一覧のそのシートの先頭の行へ移動します。表・グラフ・項目は、項目一覧の行の数です（同じ表に繰り返し出てくる項目は 1 行にまとめています）。' $last
    $r++
    $r = H2 $sh $r '項目一覧の列' $last
    $tb = Write-Table $sh $r 2 @((Col '列' '' '' 2), (Col '内容' '' '' 3 $true)) @(
        @('シート', 'レポートのシート名（シートの並び順）。'),
        @('表・グラフ', 'その項目がある表・グラフの見出し（レポートの表記）。ステージごとの表など、同じ形の表が複数ある場合はまとめた名前。'),
        @('項目（レポートの表記）', '表の列の見出し・項目名・主要指標の名前・グラフのタイトルなど、レポートに出力した文字。列名が API 名・応答コードなどで変わる列は、まとめた名前と実際の列名（先頭の 6 つ）。'),
        @('種類', '列 = 表の列 / 項目 = 項目名と値の行 / 指標 = 主要指標のタイル / グラフ / 判定項目 = 判定基準と結果の行 / 行 = 合計・小計の行 / 判定 = 総合判定 / 文章 = 文章・ログの行。'),
        @('単位', '値の単位（ms = ミリ秒、件/秒 = 1 秒あたりの件数、KB/秒 = 1 秒あたりのキロバイト）。－ は単位の無い文字の項目。'),
        @('説明（意味・算出方法）', '項目の意味と、値の算出方法・出典（JTL の列・ログなど）。'),
        @('見方・目安', '値の読み方・判定の基準・確認すること。'),
        @((Cv '注意点' 'wb'), (Cv '誤読しやすい点・値が無い場合の表示・表示の件数の上限など（バーガンディの文字）。' 'w')),
        @('位置', 'レポートのそのシートで、項目（列の見出し・項目名・グラフの左上）が最初に出てくるセル。'))
    $r = $tb.NextRow
    $r = H2 $sh $r '文字の色・表記' $last
    $tb = Write-Table $sh $r 2 @((Col '表記' '' '' 2 $true), (Col '意味' '' '' 3 $true)) @(
        @('濃いグレーの文字', '通常の値・説明。'),
        @((Cv 'ミッドナイトネイビーの文字・見出し' 'nv'), '見出し・アクセント・リンク。各シートの先頭の行のシート名もこの色です。'),
        @((Cv 'バーガンディの文字' 'wb'), '注意点・警告（説明が未登録の項目も太字のこの色）。'))
    $r = $tb.NextRow
    # ---------------------------------------------------------------- 項目一覧
    $sh2 = New-Sheet $ib '項目一覧'
    $last2 = 11
    $r2 = Sheet-Header $sh2 'レポートの出力項目一覧' $sub ('レポート「' + $reportName + '」の各シートに出力した表・グラフ・項目を、シートの上から順に並べたものです（同じ表に繰り返し出てくる項目は 1 行にまとめています）。位置は、レポートのそのシートで項目が最初に出てくるセルです。説明・見方の数値は、このレポートの作成に使った値です。注意点はバーガンディの文字で示します。') $last2
    SetWs $sh2 2 @(5, 11, 24, 24, 7.5, 12, 50, 40, 32, 7)
    $data = New-Object System.Collections.Generic.List[object]
    $no = 1
    $firstRow = @{}
    foreach ($x in $rows) {
        $shName = $x.Sheet
        if ($x.First) { $shName = Cv $x.Sheet 'nv' }
        $desc = $x.Desc
        if ($x.Missing) { $desc = Cv $x.Desc 'wb' }
        $caut = $x.Caution
        if ($caut) { $caut = Cv $caut 'w' }
        $data.Add(@($no, $shName, $x.Sec, $x.Name, $x.Kind, $x.Unit, $desc, $x.Point, $caut, $x.Ref))
        if ($x.First) { $firstRow[$x.Sheet] = $no }
        $no++
    }
    $tb = Write-Table $sh2 $r2 2 @((Col 'No' 'int' 'c'), (Col 'シート' '' '' 1 $true), (Col '表・グラフ' '' '' 1 $true), (Col '項目（レポートの表記）' '' '' 1 $true), (Col '種類' '' 'c'), (Col '単位' '' 'c' 1 $true),
        (Col '説明（意味・算出方法）' '' '' 1 $true), (Col '見方・目安' '' '' 1 $true), (Col '注意点' '' '' 1 $true), (Col '位置' '' 'c')) $data
    $sh2.FreezeRows = $tb.HeaderRow
    $sh2.PrintRows = '$' + $tb.HeaderRow + ':$' + $tb.HeaderRow
    if ($data.Count -gt 0) { $sh2.Filter = (CRef $tb.HeaderRow 2) + ':' + (CRef $tb.LastRow $last2) }
    # 概要のシート名 → 項目一覧のそのシートの先頭の行
    $rr = $sumTop
    foreach ($s0 in $book.Sheets) {
        SetC $sh $rr 2 $s0.Name 'td.link'
        if ($firstRow.ContainsKey($s0.Name)) { $sh.Links.Add(@((CRef $rr 2), '項目一覧', (CRef ($tb.HeaderRow + $firstRow[$s0.Name]) 2), $s0.Name)) }
        $rr++
    }
    $missing = @($rows | Where-Object { $_.Missing } | ForEach-Object { $_.Sheet + ' / ' + $_.Key })
    return @{ Book = $ib; Count = $rows.Count; Missing = $missing }
}

# ============================================================================= 説明書（レポートの各数値項目の説明）
function Guide-Table($sh, [int]$r, $cols, $data) {
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($d0 in $data) { $rows.Add($d0) }
    $tb = Write-Table $sh $r 2 $cols $rows
    return $tb
}
# 説明書（レポートの各数値項目の意味・算出方法・見方）のブックを作る
function Build-Guide {
    $book = New-Book 'JMeter 性能試験結果レポート 指標の説明書'
    $sub = 'jmeter_report.ps1 v' + $script:Version + ' が出力する Excel レポート（standard 構成・perf 構成）の説明書'
    # ---------------------------------------------------------------- 表紙
    $sh = New-Sheet $book '表紙'
    $sh.TabColor = $script:CAccent
    SetW $sh 1 1.6
    SetWs $sh 2 @(6, 24, 26, 26, 26, 26)
    $last = 7
    SetC $sh 2 2 'JMeter 性能試験結果レポート　指標の説明書' 'cover'
    SetH $sh 2 36
    SetM $sh 3 2 3 $last $sub 'n.s11'
    $r = 5
    $r = H2 $sh $r 'この説明書について' $last
    foreach ($t0 in @(
            'JMeter の実行結果（JTL・CSV・ログ・HTML レポート）から jmeter_report.ps1 で作成した「JMeter 性能試験結果レポート」の、各シート・各数値項目の意味、算出方法、判定の基準と見方を説明します。',
            'レポートは、jmeter_api_tool で生成した JMX（standard 構成 = API テスト / perf 構成 = 性能・キャパシティ試験）の結果フォルダを入力にします。どちらの構成も同じ指標（件数・エラー率・応答時間・スループット・Apdex）で評価し、perf 構成では評価区間の送信量の判定・ステージ別の結果も評価します。',
            'Excel・追加モジュールは不要です（Windows 11 の Windows PowerShell 5.1 / PowerShell 7 で動作）。')) {
        SetM $sh $r 2 $r $last $t0 'n.wrap.top'
        $r++
    }
    $r++
    $r = H2 $sh $r 'レポートの作り方' $last
    $tb = Guide-Table $sh $r @((Col '実行するコマンド（Windows 11）' '' '' 3 $true), (Col '内容' '' '' 3 $true)) @(
        @('.\jmeter_report.bat', '引数なしで起動すると、結果フォルダ選択（通常出力）と複数 ZIP マージ出力を切り替えられるダイアログを開きます（-Select でも選択ダイアログを起動可能）。'),
        @('.\jmeter_report.bat -i result\api_test_20261108_170251', 'standard 構成の結果フォルダ（run コマンドの result\JMX名_日時）からレポートを作成します。レポートは結果フォルダに JMeter_Report_<RUN ID>.xlsx として出力し、同じフォルダに、そのレポートに実際に出力した表・グラフ・項目の一覧と説明（出力項目一覧 JMeter_Report_<RUN ID>_Items.xlsx）も出力します。'),
        @('.\jmeter_report.bat -i results\P3_20261108_170305', 'perf 構成の結果フォルダ（実行スクリプトの results\<RUN_ID>）からレポートを作成します。'),
        @('.\jmeter_report.bat -i result', '結果ファイルの無いフォルダを指定すると、その中の最も新しい結果フォルダを使います。'),
        @('.\jmeter_report.bat -i result\...\result.jtl -o C:\work\report.xlsx', 'JTL ファイルを直接指定し、出力先を指定します（ほかのファイルは JTL と同じフォルダから探します）。'),
        @('.\jmeter_report.bat -MergeZip "srv1.zip,srv2.zip,srv3.zip" -o C:\reports', '分散実行サーバごとの結果 ZIP（2 件以上、同一 ZIP は重複排除）を統合し、単一サーバと同一構成の Excel レポートを出力します（短縮形: -z）。'),
        @('.\jmeter_report.bat -i <結果フォルダ> -Percentile 95 -ResponseTimeLimit 2000 -ErrorRateLimit 0.5', '判定の基準を変更します（既定: 90%tile ≦ 3,000 ms・エラー率 ≦ 1%）。-ApdexSatisfied / -ApdexTolerated（Apdex のしきい値）、-Interval（時系列の集計の間隔・秒）も指定できます。'),
        @('.\jmeter_report.bat -i <結果フォルダ> -Base64', 'レポート・出力項目一覧と一緒に、それぞれの Base64 文字列（<ファイル名>_base64.txt）も出力します。'),
        @('.\jmeter_report.bat -i <結果フォルダ> -SlowThreshold 800', '周期・スパイク分析の遅延サンプルの基準を ms で指定します（既定: API ごとに、応答時間が中央値の 2 倍以上かつ中央値 + 200 ms 以上）。'),
        @('.\jmeter_report.bat -Guide', ('この説明書（docs\' + $script:GuideName + '.xlsx）と、その Base64 文字列（docs\' + $script:GuideName + '_base64.txt）を出力します（-o で出力先を変更）。')))
    $r = $tb.NextRow
    $r = H2 $sh $r '読み方の要点' $last
    $k = 1
    foreach ($t0 in @(
            'まず「サマリー」シートの総合判定（合格 / 要確認 / 不合格）と「判定基準と結果」を確認します。総合判定は、問題点の重要度（重大 → 不合格、警告 → 要確認）から決まります。',
            '不合格・要確認の場合は「問題点・リスクと推奨対応」で、根拠の数値・対象の API・推奨される対応を確認します。',
            '応答時間は平均だけでなく、パーセンタイル（90%tile など）で判断します。平均は一部の遅いリクエストに引っ張られ、多くの利用者の体感とずれるためです。',
            '「時系列」シートで、問題が起きた時刻（応答時間の増加・エラーの集中・スループットの低下）を特定し、同じ時刻のサーバ側のログ・リソースの監視結果と突き合わせます。',
            'perf 構成では、最初に「送信量判定」シートで評価区間の送信量が目標どおりか確認します。目標の負荷をかけられていない区間は、応答時間の結果を性能の判断に使えません。',
            '件数が少ない API（30 件未満）の統計値、特にパーセンタイルは参考値です。',
            '応答時間が一定の間隔（約 1 分ごとなど）で悪化して見える場合は、「周期・スパイク分析」シートで、スパイクの周期・時刻（毎分の何秒目か）、遅延の内訳（接続・処理待ち・受信）、新規接続と JMeter の再接続の関係、JMeter 側の一時停止の兆候、遅延した API・集計グループを確認します。summariser（30 秒ごと）・HTML レポート（1 分ごと）・監視の 1 分値では、短いスパイクは平均に埋もれたり、1 行おきに悪化して見えたりします。')) {
        SetM $sh $r 2 $r $last ([string]$k + '. ' + $t0) 'n.wrap.top'
        $r++
        $k++
    }
    $r++
    $r = H2 $sh $r '文字の色・表記' $last
    $tb = Guide-Table $sh $r @((Col '表記' '' '' 2 $true), (Col '意味' '' '' 4 $true)) @(
        @('濃いグレーの文字', '通常の値・説明。'),
        @((Cv 'ミッドナイトネイビーの文字・見出し' 'nv'), '見出し・アクセント。判定の「OK」「合格」もこの色です。'),
        @((Cv 'バーガンディの文字' 'wb'), '警告・注意。基準を超えた値（太字）、エラーのある値・Apdex が 0.85 未満の値など確認を促す値、判定の「NG」「警告」「注意」「要確認」「不合格」、重要度の「重大」「警告」「注意」。'),
        @('ms / 件/秒 / KB/秒', '応答時間はミリ秒（1,000 ms = 1 秒）、スループットは 1 秒あたりの件数、通信量は 1 秒あたりのキロバイト（1 KB = 1,024 バイト）。'),
        @('X%tile（パーセンタイル）', '全体の X% のリクエストがこの値以下だったことを示す応答時間（例: 90%tile = 3,000 ms なら、90% のリクエストが 3 秒以内）。'))
    $r = $tb.NextRow
    $r = H2 $sh $r 'シートの一覧（この説明書）' $last
    $toc = @(
        @('レポートの構成', 'レポートの各シートの内容・入力・見るポイント'),
        @('基本指標', '件数・エラー率・応答時間・パーセンタイル・スループット・Latency・Connect・Apdex など、すべてのシートで使う指標の算出方法と見方'),
        @('判定ロジック', '総合判定・API 別の判定・問題点（重大 / 警告 / 注意）の判定条件と既定値、変更方法、推奨される対応'),
        @('perf構成の指標', 'perf 構成の負荷パターン・ステージ・区間・送信量の判定（perf_summary の各列）、1 分値、スレッド数の算出'),
        @('シート別の項目', 'レポートの各シート・各表の列ごとの説明'),
        @('入力ファイル', 'レポートが読み込むファイル（JTL・CSV・ログ・HTML レポート）と、その出力元・形式・使い方'),
        @('よくある問題と対策', '数値の傾向から考えられる原因と、確認すること・対策'),
        @('用語集', '性能試験・JMeter の用語'))
    $tb = Guide-Table $sh $r @((Col 'シート' '' '' 2), (Col '内容' '' '' 4 $true)) $toc
    $rr = $tb.FirstRow
    foreach ($e in $toc) { SetM $sh $rr 2 $rr 3 $e[0] 'td.link'; $sh.Links.Add(@((CRef $rr 2), $e[0])); $rr++ }
    $r = $tb.NextRow
    $r = H2 $sh $r 'Base64 文字列からの復元' $last
    $r = Note $sh $r ('この説明書は、GitHub のコピーボタン（Copy raw file）でコピーした文字列から復元できるよう、同じフォルダに ' + $script:GuideName + '_base64.txt（Base64・改行なしの 1 行）も出力しています。貼り付けた文字列から xlsx に戻すには、次のいずれかを実行します。') $last 'n.wrap'
    $tb = Guide-Table $sh $r @((Col '方法' '' '' 2 $true), (Col 'コマンド' '' '' 4 $true)) @(
        @('PowerShell（クリップボードから）', ('[IO.File]::WriteAllBytes("$PWD\' + $script:GuideName + '.xlsx", [Convert]::FromBase64String((Get-Clipboard -Raw).Trim()))')),
        @('PowerShell（貼り付けたファイルから）', ('[IO.File]::WriteAllBytes("$PWD\' + $script:GuideName + '.xlsx", [Convert]::FromBase64String((Get-Content .\' + $script:GuideName + '_base64.txt -Raw).Trim()))')),
        @('コマンドプロンプト', ('certutil -decode ' + $script:GuideName + '_base64.txt ' + $script:GuideName + '.xlsx')),
        @('Linux / macOS', ('base64 -d ' + $script:GuideName + '_base64.txt > ' + $script:GuideName + '.xlsx')))
    $r = $tb.NextRow
    # ---------------------------------------------------------------- レポートの構成
    $sh = New-Sheet $book 'レポートの構成'
    $last = 7
    $r = Sheet-Header $sh 'レポートの構成（シートごとの内容）' $sub 'レポートのシートは次の順に並びます。perf 構成の 3 シート（送信量判定・ステージ別・1分値推移）は perf 構成の結果だけに出力します（1分値推移は perf_minutely がある場合のみ）。各シートの表・グラフは、その結果にある内容だけを出力します（例: 応答時間の内訳は JTL に Latency 列がある場合、エラーの種類別・エラーの例はエラーがある場合、summariser・PERF ログは jmeter.log にある場合、実行計画・区間時刻表は perf 構成のファイルがある場合）。サマリーの「シートの構成」と各シートの説明文には、実際に出力した内容だけを表示します。' $last
    SetWs $sh 2 @(14, 12, 40, 30, 44, 8)
    $tb = Guide-Table $sh $r @((Col 'シート' '' '' 1 $true), (Col '対象の構成' '' 'c' 1 $true), (Col '内容' '' '' 1 $true), (Col '主な入力ファイル' '' '' 1 $true), (Col '見るポイント' '' '' 2 $true)) @(
        @('サマリー', '両方', '総合判定（合格 / 要確認 / 不合格）と判定の理由、試験の概要、主要指標（8 つのタイル）、判定基準と結果、ポイント（数値から読み取れること）、問題点・リスクと推奨対応、API 別の結果（概要）、シートの構成（リンク）。', 'すべて', '総合判定 → 判定基準と結果の NG・警告 → 問題点の「重大」「警告」の順に確認します。ポイントは試験の要約として報告書にそのまま使えます。'),
        @('API別統計', '両方', 'API（ラベル）ごとの件数・エラー・応答時間（平均・最小・中央値・90/95/99%tile・最大・標準偏差）・スループット・通信量・Latency・Connect・Apdex・判定・コメント。応答時間の内訳（接続・処理待ち・受信）のグラフ、スレッドグループ別の最大スレッド数。', 'JTL・jmeter.log', '判定が NG / 注意の API と、そのコメント（理由）を確認します。応答時間の内訳で、遅い原因がサーバ・接続・受信のどれかを切り分けます。'),
        @('時系列', '両方', '一定間隔（自動: 300 区間以内になる 1 秒～1 時間）ごとの件数・スループット・エラー・応答時間（平均・90/95%tile・最大）・スレッド数・通信量・Connect の表と、4 つのグラフ。API 別の平均応答時間の推移。', 'JTL・perf_windows', '立ち上がり・定常・終了の形、応答時間の増加・エラーの集中・スループットの低下が起きた時刻を確認します。'),
        @('周期・スパイク分析', '両方', '1 秒単位の遅延の集中（スパイク）の検出と、その周期・時刻（毎分の何秒目か）、遅延の内訳（接続・処理待ち・受信）、新規接続とスレッドごとの再接続の間隔（httpclient4.time_to_live との比較）、JMeter 側の一時停止の兆候（リクエストの開始の空白）、スパイクで遅延した API・集計グループ、スパイクの一覧、毎分の秒ごとの遅延の割合（グラフ）、スパイクの多い 10 分間の 1 秒ごとの推移（グラフ）。', 'JTL（timeStamp・elapsed・Latency・Connect・threadName）・jmeter.log（-q / -J のプロパティ）', '一定の間隔で悪化して見える場合に、集計の見え方なのか、JMeter（負荷をかける側）の接続・一時停止なのか、サーバ側の処理なのかを切り分けます。スパイクの時刻を、同じ時刻のサーバ側のログ・メトリクスと突き合わせます。'),
        @('応答時間分布', '両方', 'API 別のパーセンタイル（中央値～99.9%tile）・ばらつき（99%tile ÷ 中央値）・基準以内の割合、全体の度数分布（グラフ）、API 別の度数分布（割合）、Apdex の内訳。', 'JTL', '平均では分からない「一部の遅いリクエスト」の有無と割合を確認します。'),
        @('エラー分析', '両方', 'エラーの種類別（分類・応答コード・メッセージ・件数・発生 API・最初と最後の時刻）、API 別・分類別の件数、応答コードの内訳、エラーの例（JTL）、エラーの詳細（リクエスト・レスポンスの内容）。', 'JTL・error_detail.xml・api_result.log', 'どの API で、どの種類のエラーが、いつ起きたかを確認し、推奨される対応（判定ロジック）に沿って原因を調べます。'),
        @('送信量判定', 'perf', '評価区間（EVAL）ごとの API 別・小計の送信量（目標・実績・差・判定）・エラー・応答時間・1 分値。評価区間以外の区間（参考）。', 'perf_summary（無い場合は JTL・perf_plan・perf_windows から再計算）', '判定 NG の API と差（%）を確認します。マイナスはスレッド数の不足・応答の遅れ、プラスは送信の重複を疑います。'),
        @('ステージ別', 'perf', 'ステージ（負荷倍率）ごとの目標・実績・判定・応答時間（全体・計測 API・背景負荷）とグラフ、API 別のステージ別のパーセンタイル・スループット、区間別（RAMP / SETTLE / EVAL / TRANS / END）の集計。', 'JTL（STAGE_NO・PHASE 列）・perf_summary・perf_windows', '負荷倍率を上げたときの応答時間の伸び方で、処理能力の余裕（キャパシティ）を判断します。'),
        @('1分値推移', 'perf', '1 分ごとの API 別・小計の送信件数とグラフ、評価区間の 1 分値の安定性（平均・最小・最大・標準偏差・変動係数）。', 'perf_minutely・perf_windows', '1 分値が一定に保たれているか、急な落ち込みがないかを確認します。'),
        @('ログ分析', '両方', 'jmeter.log の実行環境、ログレベル別の件数、WARN / ERROR の種類別の件数と説明・影響、summariser（定期集計）、PERF ログ、テスト終了のログ。', 'jmeter.log', 'ERROR と「重大」「警告」の説明があるメッセージを確認します（結果に影響しない WARN も多いため「説明・影響」を参照）。'),
        @('試験情報', '両方', '入力ファイルの一覧、データの照合（JTL とほかのファイルの件数）、このレポートの判定基準、実行時のプロパティ、プロパティファイル、区間時刻表、実行計画、区間別 HTML レポートの作成コマンド。', 'すべて', '照合の「差あり」がないこと（同じ実行の結果か）、判定基準・実行条件が意図どおりかを確認します。'))
    # ---------------------------------------------------------------- 基本指標
    $sh = New-Sheet $book '基本指標'
    $last = 9
    $r = Sheet-Header $sh '基本指標（すべてのシートで使う数値項目）' $sub '各指標の算出方法は JTL（全リクエストの結果）の全件から計算した値です。JMeter での表記は、HTML レポート（statistics.json）・集計レポート（Aggregate Report）・JTL の列名です。' $last
    SetWs $sh 2 @(5, 18, 18, 8, 40, 36, 36, 36)
    $sh.FreezeRows = 5
    $tb = Guide-Table $sh $r @((Col 'No' 'int' 'c'), (Col '項目（レポートの表記）' '' '' 1 $true), (Col 'JMeter での表記' '' '' 1 $true), (Col '単位' '' 'c' 1 $true), (Col '算出方法' '' '' 1 $true),
        (Col '意味・見方' '' '' 1 $true), (Col '目安・判断のポイント' '' '' 1 $true), (Col '注意点' '' '' 1 $true)) @(
        @(1, '件数（総リクエスト数）', 'Samples / sampleCount / # Samples', '件', '結果ファイルから読み込めたリクエストの数。XML 形式の JTL は最上位の sample / httpSample 要素を数えます。読み込めない行は除きます。', '試験で送ったリクエストの数。スループット・統計値の信頼性の基礎です。', 'API ごとに 30 件以上（できれば数百件以上）あると、パーセンタイルが安定します。30 件未満は参考値として扱います。', 'setUp / tearDown の処理で記録しないもの（SampleResult.setIgnore()）やリダイレクト先のサブ結果は含みません（run コマンド・perf 構成は subresults=false）。'),
        @(2, '成功 / エラー（件数）', 'success 列（true / false）・errorCount', '件', ('success 列が true の件数 / false の件数。' + $script:InferredSuccessNote), 'エラー = 失敗したリクエスト。HTTP エラー（4xx・5xx。perf 構成は 2xx 以外すべて）、検証（アサーション）の失敗、タイムアウト・接続エラーを含みます。', 'エラーの分類（エラー分析シート）で、サーバ側の問題か、試験データ・検証条件の問題かを切り分けます。', 'エラーのリクエストも応答時間の統計に含まれます（JMeter の HTML レポートと同じ）。タイムアウトのエラーは応答時間を大きくします。'),
        @(3, 'エラー率', 'Error % / errorPct', '%', 'エラー件数 ÷ 件数。', 'リクエストが失敗した割合。', '既定の基準は 1% 以下（-ErrorRateLimit）。全体またはいずれかの API が基準を超えると不合格です。基準内でもエラーが 1 件以上あれば警告が出ます。', '件数が少ないと 1 件のエラーでも率が大きくなります。'),
        @(4, '平均（平均応答時間）', 'Average / meanResTime / elapsed の平均', 'ms', 'elapsed（応答時間）の合計 ÷ 件数。elapsed = リクエストを送り始めてから応答を最後まで受け取るまで（接続の確立を含む）。', '全体の傾向をつかむ値。', '平均は一部の遅いリクエストに引っ張られるため、基準の判定はパーセンタイルで行います。', 'JMeter の待機（タイマー）・前処理 / 後処理（JSR223）の時間は含みません。'),
        @(5, '最小 / 最大', 'Min / Max', 'ms', 'elapsed の最小値・最大値。', '最も速い・最も遅いリクエストの応答時間。', '最大が 90%tile の 10 倍以上（かつ 3,000 ms 以上）なら「突出」として注意。', '最大は 1 件だけの突出（GC・初回接続など）でも大きくなるため、単独では判定に使いません。'),
        @(6, '中央値', 'Median / medianResTime（50%tile）', 'ms', '応答時間を小さい順に並べたときの真ん中の値（50%tile。算出は No.7 と同じ）。', '典型的な（半数のリクエストが経験する）応答時間。', '平均が中央値より大きく離れている場合は、遅いリクエストが一部にある（分布の偏り）。', ''),
        @(7, '90%tile / 95%tile / 99%tile / 99.9%tile（パーセンタイル）', '90th / 95th / 99th pct・pct1ResTime（90）/ pct2ResTime（95）/ pct3ResTime（99）', 'ms', '全件を小さい順に並べ、位置 = X ×（件数 + 1）÷ 100 の前後の値を直線で補間した値（JMeter の HTML レポートと同じ算出方法）。位置が 1 未満なら最小、件数以上なら最大。', '全体の X% のリクエストがこの値以下になる応答時間。「ほとんどの利用者が経験する遅い側の応答時間」で、SLA・性能要件は 90%tile や 95%tile で決めることが多い指標です。', '既定の判定は 90%tile ≦ 3,000 ms（-Percentile 50 / 90 / 95 / 99、-ResponseTimeLimit で変更）。基準の 80% を超えたら「余裕が少ない」として注意。', 'JMeter の HTML レポートは、API ごとに直近の 20,000 件だけで計算します（jmeter.reportgenerator.statistic_window の既定値）。件数が 20,000 件を超える API は、全件で計算する本レポートと値が異なります。perf_summary の値は 1 ms 単位の度数分布から求めた値（最近順位法）で、わずかに異なることがあります。'),
        @(8, '75%tile', '-', 'ms', 'No.7 と同じ方法（X = 75）。', '分布の形をつかむ補助。中央値～90%tile の間の広がり。', '', ''),
        @(9, '標準偏差', 'Std. Dev.', 'ms', '√（応答時間の 2 乗の平均 − 平均の 2 乗）（母標準偏差）。', '応答時間のばらつきの大きさ。', '平均と同じ程度以上なら、ばらつきが大きい状態です。', '外れ値の影響を強く受けるため、ばらつきは No.10 と合わせて判断します。'),
        @(10, 'ばらつき（99%tile ÷ 中央値）', '-', '倍', '99%tile ÷ 中央値。', '遅い側のリクエストが典型的な値の何倍か（分布の裾の重さ）。', '5 倍以上（かつ 99%tile ≧ 500 ms・件数 30 件以上）で「ばらつき大」として注意。', 'GC の停止・ロック待ち・DB の遅いクエリ・外部 API の遅延など、一部だけが遅くなる要因で大きくなります。'),
        @(11, '基準以内の割合', '-', '%', '応答時間が基準（-ResponseTimeLimit）以下のリクエストの件数 ÷ 件数。', '基準を満たしたリクエストの割合。', '90%tile で判定する場合は 90% 以上が目安（90% 未満は警告色）。', ''),
        @(12, 'スループット', 'Throughput', '件/秒', '件数 ÷（最後のリクエストの終了時刻 − 最初のリクエストの開始時刻）。API ごとは、その API の最初と最後の時刻で計算（HTML レポートと同じ）。時系列は区間内の件数 ÷ 区間の秒数（最初と最後の区間は実行していた秒数）。', 'システムが 1 秒あたりに処理した件数。', '目標の処理量（件/秒・件/時）と比べます。perf 構成は送信量判定シートで目標と比べます。', 'Ramp-Up・終了時の減少を含むため、定常状態のスループットより小さくなります。定常状態の値は時系列シートで確認します。'),
        @(13, '受信 / 送信（KB/秒）', 'Received / Sent KB/sec（bytes / sentBytes 列）', 'KB/秒', 'bytes（受信）・sentBytes（送信）の合計 ÷ 1,024 ÷ 秒（No.12 と同じ秒数）。', 'ネットワークの使用量。', '回線・LB の帯域に近い場合は、ネットワークが制約になっている可能性があります。', '受信はヘッダと本文の合計です。'),
        @(14, '平均受信サイズ', 'Avg. Bytes', 'バイト', 'bytes の合計 ÷ 件数。', '1 回の応答の大きさ。', 'エラーの応答（エラー画面・短いメッセージ）では小さくなるなど、異常の手掛かりになります。', ''),
        @(15, '平均 Latency', 'Latency 列', 'ms', '送信を始めてから応答の最初の 1 バイトを受け取るまで（接続の確立を含む）の時間の平均。', '接続の確立や通信にかかる時間も含みます。', '接続時間（Connect）と比較し、接続後の待ち時間が長ければサーバや DB の処理時間、通信経路の遅延を確認します。', ''),
        @(16, '平均 Connect', 'Connect 列', 'ms', 'TCP の接続（https は TLS のハンドシェイクを含む）の確立にかかった時間の平均。接続を再利用（KeepAlive）したリクエストは 0。', '接続を作るコスト。', '平均 50 ms 以上かつ応答時間の 20% 以上で注意（KeepAlive・TLS・ロードバランサを確認）。', ''),
        @(17, '応答時間の内訳（接続・処理待ち・受信）', '-', 'ms・%', '接続 = Connect、処理待ち = Latency − Connect、受信 = elapsed − Latency（それぞれ平均）。割合は平均応答時間に対する比率。', 'どこで時間がかかっているか。', '処理待ちが大きい → サーバ、接続が大きい → 接続の確立、受信が大きい → 応答サイズ・帯域。', 'Latency 列が無い JTL（結果ログから集計した場合など）は表示しません。Connect 列が無い場合、接続は「-」となり処理待ちに接続を含みます。'),
        @(18, '新規接続の割合', '-', '%', 'Connect > 0 のリクエストの件数 ÷ 件数。', '接続を新しく作ったリクエストの割合。', 'KeepAlive で接続を再利用する場合は小さいのが普通です。大きい場合は接続が再利用されていません。', 'Connect 列が無い JTL では「-」です。'),
        @(19, 'スレッド数（同時に動いているスレッド数）', 'allThreads / grpThreads 列', 'スレッド', 'そのリクエストの時点で動いていた全スレッドの数（allThreads）。時系列は区間内の最大値、スレッドグループ別は grpThreads の最大値。マージ出力では送信元ごとの最大値を合算します。', '同時に負荷をかけていた仮想ユーザーの数。', '計画どおりのスレッド数に達しているか（API別統計の「スレッドグループ」）を確認します。', '該当列が無い JTL では「-」です。マージ出力では送信元ごとに最大値の発生時刻が異なる場合があります。'),
        @(20, 'Apdex', 'Apdex', '0～1', '（満足の件数 + 許容の件数 ÷ 2）÷ 件数。満足 = 成功かつ T 以下、許容 = 成功かつ T を超え F 以下、不満 = F を超える、またはエラー。T・F の既定は 500 / 1,500 ms（JMeter の既定値。perf 構成の props と同じ。jmeter.log のプロパティ・-q のファイルに値があればその値）。', '利用者の満足度を 1 つの数値にしたもの（1.00 が最高）。', '0.94 以上 = 非常に良い / 0.85 以上 = 良い / 0.70 以上 = 普通 / 0.50 以上 = 悪い / 0.50 未満 = 許容できない。0.85 未満で注意、0.70 未満で警告。', 'T・F は -ApdexSatisfied / -ApdexTolerated で変更できます。'),
        @(21, '前半・後半の変化率', '-', '%', '定常状態（standard: スレッド数が最大の 90% 以上の区間、perf: 評価区間ごと）を時間で 3 等分し、最初の 1/3 と最後の 1/3 の平均応答時間（件数で重み付け）・スループットを比べた変化率。', '時間とともに悪化していないか（劣化の兆候）。全体に加えて API ごとにも比べ、遅くなった API を特定します（サマリーのポイント・問題点）。', '平均応答時間が 20% 以上（かつ 30 ms 以上）増えたら警告。スループットが 20% 以上下がったら注意（standard）。perf 構成で複数の評価区間が警告になった場合、判定基準と結果には差（後半 − 前半）が最大の区間を表示します。', '次の場合は評価しません（判定基準と結果の判定は －、補足に理由を表示）: 定常状態・評価区間が 60 秒未満、前半 1/3 と後半 1/3 のそれぞれに時系列の区間が 2 つずつ完全には入らない（集計の間隔が長い場合。-Interval で短くできます）、前半または後半の 1/3 にリクエストが無い、standard 構成で時系列の区間が 8 未満（最初と最後の区間は定常状態に含めないため。例: 90 秒の試験を -Interval 30 で集計）、perf 構成で評価区間（EVAL）が無い。'),
        @(22, 'エラーの集中', '-', '件', '時系列の区間で、全体の 10% の時間（連続する区間）に入るエラーの件数の最大値。', '特定の時刻だけに起きた障害の検出。', 'エラーが 10 件以上あり、その 50% 以上が 10% の時間に集まっている場合に注意（時刻を表示）。', ''),
        @(23, '総合判定', '-', '-', '問題点の重要度から決定: 重大が 1 件以上 → 不合格、警告が 1 件以上 → 要確認、それ以外 → 合格。', '試験結果の結論。', '判定ロジックシートの各条件を参照。', '注意・情報は総合判定に影響しません。'),
        @(24, '判定（API 別）', '-', 'OK / 注意 / NG', 'NG: エラー率が基準超過、またはパーセンタイルが基準超過（perf 構成は送信量の NG を含む）。注意: エラーあり・基準の 80% 超・ばらつき大・Apdex 0.85 未満。OK: それ以外。', 'API ごとの結論。コメント列に理由を表示します。', '', '件数 30 件未満の API はコメントに「参考値」と表示します。'),
        @(25, '遅延サンプル', '-', '件・%', 'API ごとに、応答時間が「中央値の 2 倍以上 かつ 中央値 + 200 ms 以上」のリクエスト（-SlowThreshold で ms を指定するとすべての API に同じ値）。', '周期・スパイク分析で、遅延の集中・周期・内訳を調べる対象のリクエスト。', '判定（合格 / 不合格）には使いません。', '基準は API ごとの中央値から決めるため、もともと遅い API と速い API を同じように扱えます。'),
        @(26, 'スパイク', '-', '回・秒', '1 秒ごとに、その秒に開始したリクエストのうち遅延サンプルが 3 件以上・10% 以上で、偶然では起きにくい件数（λ + 4√λ + 1 件以上。λ = スパイク以外の時間の遅延の割合 × その秒の件数）の秒をスパイクの秒とし、間の 1 秒の空きまでをつないだもの。山 = スパイクの中で遅延サンプルが最も多い 1 秒。', '短い時間に、全体（または一部の API）がまとめて遅くなった時間。', '3 回以上で注意（R28）。遅延サンプルの大半がスパイク中なら、遅延は時刻に集中しています。', '1 秒単位で数えるため、時系列シートの間隔・HTML レポートの 1 分ごとの集計では見えない短い遅延も検出します。'),
        @(27, 'スパイクの周期・時刻（毎分の何秒目か）', '-', '秒', '周期 = スパイクの山の間隔が、候補の周期の 1～4 倍 ± 5%（最小 1 秒）に入る数が最も多い候補（スパイク 4 回以上、間隔の 6 割以上が当てはまる場合）。時刻 = 山の時刻の秒（毎分 0～59 秒）が最も集まる 3 秒（スパイク 3 回以上、6 割以上で集中）。', '定期的に動く処理（GC・接続プールの検査・監視の収集・バッチ・cron・DB のイベント）や、一定の時間で作り直す接続の手掛かり。', '同じ周期・時刻のサーバ側の処理を、ログ・メトリクスで探します。', '時刻は JMeter を実行したマシンの時計です。サーバの時計とずれている場合は補正して比べます。'),
        @(28, '遅延の内訳（増分）', '-', 'ms', '遅延サンプルと、同じ API の通常のリクエストの平均の差を、接続（Connect）・処理待ち（Latency − Connect）・受信（elapsed − Latency）に分けたもの（API ごとの差を遅延サンプルの件数で平均）。', '遅延がどこで起きたか。処理待ち → サーバ側、接続 → 接続の確立、受信 → 応答の受信。', '新規接続（Connect > 0）が遅延サンプルに偏っている場合は、接続の確立が原因です（R29）。', 'Latency 列が無い JTL では内訳が分かりません。Connect 列が無い場合、処理待ちは接続を含みます。'),
        @(29, 'リクエストの開始の空白', '-', 'ms', '連続して開始した 2 つのリクエストの間隔の最大（送信元ごと）。スパイクの 1 秒前～1 秒後と、通常の秒（最大 200 秒）の中央値を比べる。', 'JMeter（負荷をかける側）が一時停止すると、すべてのスレッドが新しいリクエストを開始できず、開始の空白が大きくなります。', '300 ms 以上かつ通常の 4 倍以上がスパイクの半数以上（2 回以上）で、JMeter 側の一時停止の兆候（R30）。', 'スレッドの使用率が 50% を超える（多くのスレッドが応答待ち）場合は、サーバの遅延でも開始が止まるため判断しません。'))
    $sh.PrintRows = '$5:$5'
    # ---------------------------------------------------------------- 判定ロジック
    $sh = New-Sheet $book '判定ロジック'
    $last = 8
    $r = Sheet-Header $sh '判定ロジック（総合判定・問題点の判定条件）' $sub 'レポートは数値から問題点を自動で判定し、重要度（重大 / 警告 / 注意 / 情報）を付けます。総合判定は重要度で決まります。既定値はパラメータで変更できる項目があります。' $last
    SetWs $sh 2 @(6, 14, 46, 9, 22, 46, 8)
    $r = H2 $sh $r '総合判定' $last
    $tb = Guide-Table $sh $r @((Col '総合判定' '' 'c' 2), (Col '条件' '' '' 1 $true), (Col '意味' '' '' 3 $true)) @(
        @((Cv '合格' 'nv'), '重大・警告の問題点が 0 件', '評価した範囲で、重大な問題や警告はありません。評価できなかった項目（－）と注意事項は別途確認してください。'),
        @((Cv '要確認' 'w'), '重大が 0 件で、警告が 1 件以上', 'エラーの発生や応答時間の増加など、警告の内容を確認し、試験結果への影響を判断してください。'),
        @((Cv '不合格' 'wb'), '重大が 1 件以上', '基準を満たしていない項目（エラー率・応答時間・送信量など）があります。原因を取り除いて再試験します。'))
    $r = $tb.NextRow
    $r = H2 $sh $r '問題点の判定条件' $last
    $sh.PrintRows = '$' + $r + ':$' + $r
    $tb = Guide-Table $sh $r @((Col 'ID' '' 'c'), (Col '観点' '' 'c' 1 $true), (Col '判定の内容（条件・既定値）' '' '' 1 $true), (Col '重要度' '' 'c' 1 $true), (Col '変更方法' '' '' 1 $true), (Col '推奨される対応' '' '' 2 $true)) @(
        @('R01', 'エラー', '全体のエラー率が基準を超える（既定 1%）', (Cv '重大' 'wb'), '-ErrorRateLimit', 'エラー分析シートで、エラーの種類・発生した API・時間帯を確認し、原因を取り除いてから再試験します。'),
        @('R02', 'エラー', 'エラーが 1 件以上あるが、エラー率は基準以内', (Cv '警告' 'w'), '-ErrorRateLimit', 'エラーの原因が試験データ・試験環境によるものか、システムの問題かを切り分けます。'),
        @('R03', 'エラー', 'API ごとのエラー率が基準を超える（表示は 15 API まで。表示しなかった API は件数と名前を最後の行に書き、判定基準と結果の「エラー率が基準を超えた API」の件数と総合判定には全件を含める）', (Cv '重大' 'wb'), '-ErrorRateLimit', '主なエラーの種類に応じた対応（R04）を行います。'),
        @('R04', 'エラー', 'エラーの種類（分類）ごとの件数。HTTP 5xx・タイムアウト・接続エラーは警告、それ以外の分類は注意', (Cv '警告 / 注意' 'w'), '-', '分類ごとの対応: 5xx = サーバのログ・リソース、4xx = 認証・URL・送信データ、検証エラー = 期待値・テストデータ、応答時間超過 = 遅い原因、タイムアウト = サーバの処理・タイムアウト値、接続エラー = サーバ・LB の状態・接続数の上限。'),
        @('R05', 'エラー', 'エラー 10 件以上のうち 50% 以上が、全体の 10% の時間に集中', (Cv '注意' 'w'), '-', '同じ時刻のサーバ側の事象（再起動・GC・バッチ・スケールイン・ネットワークの切断）を確認します。'),
        @('R06', '応答時間', 'API の X%tile が基準を超える（既定 90%tile ≦ 3,000 ms）', (Cv '重大' 'wb'), '-Percentile / -ResponseTimeLimit', '応答時間の内訳を比較し、接続、応答が届き始めるまでの待ち時間、受信のどこに時間がかかったかを調べます。'),
        @('R07', '応答時間', 'API の X%tile が基準の 80% を超える（基準以内）', (Cv '注意' 'w'), '-Percentile / -ResponseTimeLimit', '負荷を増やすと基準を超える可能性があります。段階増加（perf 構成の P3）で余裕を確認します。'),
        @('R08', 'ばらつき', '99%tile ÷ 中央値 ≧ 5 倍（99%tile ≧ 500 ms・件数 30 件以上）', (Cv '注意' 'w'), '（固定）', '一部だけ遅くなる要因（GC・ロック・遅いクエリ・接続プールの待ち・外部 API）を確認します。'),
        @('R09', '突出', '最大 ≧ 90%tile × 10（最大 ≧ 3,000 ms・件数 30 件以上。R08 に該当しない場合）', (Cv '注意' 'w'), '（固定）', '突出した時刻（時系列シート）のサーバのログ・リソースを確認します。'),
        @('R10', '安定性', '全体と API ごとに、定常状態の後半 1/3 の平均応答時間 ≧ 前半 1/3 × 1.2（差 30 ms 以上。API ごとは前半・後半とも 10 件以上。API ごとの表示は区間ごとに 5 件・合計 8 件までで、表示しなかった API は件数と名前を最後の行に書く）', (Cv '警告' 'w'), '（固定）', 'メモリリーク・接続プールの枯渇・データの肥大化など、時間とともに悪化する要因を確認し、ロングラン試験で再確認します。'),
        @('R11', '安定性', 'スループットが後半 < 前半 × 0.8（standard 構成）', (Cv '注意' 'w'), '（固定）', '同じスレッド数でスループットが下がる場合は応答時間の増加が原因です。変化した時刻を確認します。'),
        @('R12', '接続', '平均 Connect ≧ 50 ms かつ平均応答時間の 20% 以上', (Cv '注意' 'w'), '（固定）', 'KeepAlive の設定、TLS のハンドシェイク、ロードバランサ・プロキシを確認します。'),
        @('R13', 'Apdex', '全体の Apdex < 0.70 は警告、< 0.85 は注意', (Cv '警告 / 注意' 'w'), '-ApdexSatisfied / -ApdexTolerated', 'Apdex の低い API から改善します。'),
        @('R14', 'データ量', '件数 30 件未満の API がある', '情報', '-', '判定に使う場合は実行時間を延ばして件数を増やします。'),
        @('R15', '送信量（perf）', '評価区間の API 別の判定が NG（|実績 − 目標| ÷ 目標 > 許容誤差。既定 ±5%。目標件数 20 件未満は参考）', (Cv '重大' 'wb'), '実行時の -JTOLERANCE_PCT', '実績が少ない: 応答時間が 1 スレッドの送信間隔に近ければ APIxx_THREADS・DESIGN_RT_SEC_M / _B を見直し（連続実行モード（MEAS_MODE=chain）で送信した計測 API は M00_THREADS・DESIGN_RT_SEC_M）、そうでなければ JMeter 側の CPU・メモリ・ネットワークを確認。実績が多い: 定スループットタイマー・MEAS_MODE を確認。'),
        @('R16', '送信量（perf）', '評価区間の小計（SUB_M・SUB_B など）の判定が NG', (Cv '警告' 'w'), '実行時の -JTOLERANCE_PCT', '小計に含まれる API のうち NG の API を確認します。'),
        @('R17', '送信量の安定性（perf）', '1 分値の最大乖離 > 20%（目標 1 件/秒以上・判定が NG でない API）', (Cv '注意' 'w'), '（固定）', '応答時間の一時的な増加やエラーで送信が滞っていないか、時系列シートで確認します。'),
        @('R18', 'スレッド数（perf）', '判定 OK でも、平均応答時間 ≧ そのステージの 1 スレッドの送信間隔 × 80%（perf_plan の最大倍率時の間隔 × 最大の負荷倍率 ÷ そのステージの負荷倍率）', (Cv '注意' 'w'), '（固定）', 'これ以上遅くなると目標の件数を送れなくなります。APIxx_THREADS でスレッド数に余裕を持たせます。'),
        @('R19', 'キャパシティ（perf）', '段階増加で、最後のステージの X%tile ≧ 最初のステージ × 1.5（計測 API の小計。無い場合は総合計）', (Cv '警告' 'w'), '-Percentile', 'ボトルネック（CPU・DB の接続数・スレッドプール・外部 API）を特定し、基準を満たす最大の負荷倍率を確認します。'),
        @('R20', '実行（perf）', '実際の実行時間 < 計画の総実行時間（perf_plan）× 95% − 5 秒。perf_manual 構成では、定常稼働の指示を受け付けずに終了した（評価区間が無い）場合も', (Cv '警告' 'w'), '-', 'jmeter.log で停止の理由を確認します。停止後の区間の結果は判定に使いません。perf_manual 構成は、立ち上がりを確認してから定常稼働の指示（run … steady）を出して再実行します。'),
        @('R21', '実行環境', 'jmeter.log に FATAL ログ、または重大なエラー（OutOfMemoryError・PERF [入力エラー]・Uncaught exception・BindException / Address already in use / Too many open files）', (Cv '重大' 'wb'), '-', '結果が欠けている可能性があります。原因を取り除いてから再実行します。'),
        @('R22', '実行環境', 'jmeter.log に ERROR がある', (Cv '警告' 'w'), '-', 'ログ分析シートでメッセージと説明を確認します。'),
        @('R23', '実行環境', 'jmeter.log の WARN のうち、影響があり得る種類（スクリプトエラー・停止・ファイルなし・PERF [警告] など）', (Cv '注意' 'w'), '-', 'ログ分析シートの「説明・影響」を確認します。'),
        @('R24', 'データ', 'JTL と HTML レポート・結果ログ・perf_summary の件数、または result.jtl と result_all.jtl のファイルサイズが一致しない', (Cv '注意' 'w'), '-', '集計に使ったファイルが同じ実行のものか確認します。'),
        @('R25', 'データ', 'perf 構成で集計 CSV（perf_summary）が無い', (Cv '警告' 'w'), '-', '強制終了していないか確認します（送信量の判定は JTL から再計算した参考値になります）。'),
        @('R26', 'データ', '結果ファイルに読み込めない行がある', (Cv '注意' 'w'), '-', '列や数値の形式、ファイルの末尾に欠落がないかを確認します。'),
        @('R27', 'データ', 'リクエストの記録が 0 件', (Cv '重大' 'wb'), '-', '試験の実行状況、出力先、結果ファイルの形式を確認します。'),
        @('R28', 'スパイク・周期', 'スパイク（1 秒単位の遅延の集中。基本指標 No.26）が 3 回以上ある（周期・毎分の秒・遅延の主な内訳を表示）', (Cv '注意' 'w'), '-SlowThreshold', 'JMeter 側の一時停止の兆候がある → JMeter の GC・CPU を先に確認。内訳が接続 → JMeter の接続の作り直し（httpclient4.time_to_live）・TLS・名前解決・ロードバランサ。内訳が処理待ち → 同じ時刻のサーバ側の定期処理（AP サーバの GC・コネクションプールの検査や取得待ち・DB のイベントやロック待ち・オートスケール・監視の収集）。'),
        @('R29', '接続', '遅延サンプルの 50% 以上が新規接続（Connect > 0）で、全体の新規接続の割合の 2 倍以上（遅延サンプル 20 件以上）', (Cv '注意' 'w'), '-SlowThreshold', '接続の確立が遅い原因（TLS・名前解決・ロードバランサ・送信元のポート）を確認します。スレッドごとの再接続の間隔が httpclient4.time_to_live と一致する場合は、JMeter の設定による定期的な作り直しです（-Jhttpclient4.time_to_live で間隔が変わるか確認）。'),
        @('R30', '実行環境', 'スパイクの半数以上（2 回以上）で、リクエストの開始の空白（基本指標 No.29）が 300 ms 以上かつ通常の秒の 4 倍以上（スレッドの使用率 50% 以下の場合）', (Cv '注意' 'w'), '（固定）', 'JMeter（負荷をかける側）の一時停止（GC の停止・CPU 不足・仮想マシンの一時停止）を確認します（JVM_ARGS に -Xlog:gc*:file=gc.log:time,uptime を指定して GC ログを出力）。応答時間が負荷をかける側の停止を含んでいないか確かめます。'))
    # ---------------------------------------------------------------- perf 構成の指標
    $sh = New-Sheet $book 'perf構成の指標'
    $last = 7
    $r = Sheet-Header $sh 'perf 構成（性能・キャパシティ試験）の指標' $sub 'perf 構成の JMX は、API ごとのスレッドグループと定スループットタイマーで API 別の送信量を制御し、負荷パターン（P0～P3）の区間ごとに集計 CSV（perf_summary）を出力します。送信量判定・ステージ別・1分値推移シートの項目の意味です。' $last
    SetWs $sh 2 @(22, 26, 9, 50, 50, 8)
    $sh.FreezeRows = 5
    $tb = Guide-Table $sh $r @((Col '項目' '' '' 1 $true), (Col '列名・表記' '' '' 1 $true), (Col '単位' '' 'c' 1 $true), (Col '意味・算出方法' '' '' 1 $true), (Col '見方・注意点' '' '' 2 $true)) @(
        @('負荷パターン', 'PATTERN（P0 / P1 / P2 / P3）', '-', 'P0 = 疎通確認（10%・約 5 分）、P1 = ピーク負荷（100%・約 70 分）、P2 = ロングラン（100%・約 3 時間 10 分）、P3 = 高負荷・段階増加（100% → 125% → 150%・約 110 分）。props/JMX名_p0_smoke～p3_step.properties で切り替えます。', 'P0 で疎通を確認してから本番のパターンを実行します。P2 は長時間での劣化（R10）、P3 は負荷を上げたときの余裕（R19）を確認するパターンです。'),
        @('ステージ', 'STAGE_NO', '-', '負荷倍率の段階の番号（1, 2, 3 …）。P3 は 1 = 100%、2 = 125%、3 = 150%。', 'ステージ別シートで、段階ごとの応答時間・スループットを比べます。'),
        @('区間', 'PHASE（RAMP / SETTLE / EVAL / TRANS / END）', '-', 'RAMP = 立ち上がり（0 件/秒 → 1 段目まで直線的に増やす）、SETTLE = 安定待ち（定常の先頭 SETTLE_SEC 秒）、EVAL = 評価区間（定常の残り）、TRANS = 段階間の増加、END = 予定の終了時刻の後。JTL の PHASE 列と perf_windows に記録されます。', '送信量の判定は EVAL だけが対象です。RAMP・TRANS・SETTLE は負荷が変化中・安定待ちのため参考です。'),
        @('負荷倍率', 'TARGET_FACTOR / LOAD_FACTORS / 計測倍率・背景倍率', '倍', '100% 時の送信量に掛ける倍率。区間の平均（RAMP は 0 → 倍率の直線増加とみなして半分）。背景負荷の倍率は BG_SCALE_MODE（follow = 計測と同じ / fixed = 1 段目で固定）。', ''),
        @('評価区間の時刻・秒数', 'WINDOW_START / WINDOW_END / WINDOW_SEC', '秒', '区間の開始・終了時刻と長さ（perf_windows の START / END / DURATION_SEC と同じ）。', ''),
        @('種別・集計の単位', 'ROW_TYPE（API / SUBTOTAL）・API_ID', '-', 'API = API ごとの行（API01 …）。SUBTOTAL = 小計: SUB_M（計測 API の計）、SUB_B_<グループ>（背景負荷の集計グループ別）、SUB_B（背景負荷の計）、CONT_<グループ>（集計グループの計測 + 背景）、TOTAL（総合計）。', '小計の判定は、含まれる API の目標・実績の合計で判定します。'),
        @('区分・集計グループ', 'CATEGORY（計測 / 背景）・CONTAINER', '-', 'API一覧の「負荷区分」と「集計グループ」。計測 = 性能を評価する API、背景 = 本番に近い負荷をかけるために同時に送る API。', ''),
        @('目標（件/秒）', 'TARGET_TPS', '件/秒', '送信量（件/時）÷ 3,600 × 区間の平均の負荷倍率。', ''),
        @('目標件数', 'TARGET_COUNT', '件', '目標（件/秒）× 区間の秒数。', '20 件未満の区間は統計的に少ないため、判定は「参考（目標件数20件未満）」になります。'),
        @('実績件数・実績（件/秒）', 'ACTUAL_COUNT / ACTUAL_TPS', '件・件/秒', '区間内に送信を開始したリクエストの件数（perf 構成のリスナーが集計）と、件数 ÷ 区間の秒数。', 'JTL の同じ区間の件数と一致します（試験情報シートの照合）。'),
        @('差（%）', 'DEVIATION_PCT', '%', '（実績 − 目標）÷ 目標 × 100。', 'マイナス = 目標より少ない（スレッド数の不足・応答の遅れ・JMeter 側の性能不足）、プラス = 目標より多い。'),
        @('判定', 'JUDGE（OK / NG / 参考 / 対象外 / -）', '-', '評価区間（EVAL）で |差| ≦ 許容誤差（TOLERANCE_PCT、既定 5%）なら OK、超えれば NG。目標件数 20 件未満は「参考（目標件数20件未満）」、SETTLE は「参考（安定待ち）」、それ以外の区間は「対象外」、目標 0 は「-」。', 'NG は問題点 R15（API）・R16（小計）になります。'),
        @('エラー件数・エラー率', 'ERROR_COUNT / ERROR_PCT', '件・%', '区間内のエラーの件数と割合（perf_summary の ERROR_PCT は % の値）。', ''),
        @('応答時間（perf_summary）', 'AVG_MS / MIN_MS / P50_MS / P90_MS / P95_MS / P99_MS / MAX_MS', 'ms', '区間内の応答時間。パーセンタイルは 1 ms 単位の度数分布（10 秒以上は 10 ms 単位、60 秒以上は 1 区分）から最近順位法（件数 × X% 番目の値）で求めた値。', '本レポートの JTL からのパーセンタイル（補間）と、わずかに異なることがあります。'),
        @('平均 Latency・平均 Connect（perf_summary）', 'AVG_LATENCY_MS / AVG_CONNECT_MS', 'ms', '区間内の Latency・Connect の平均（基本指標 No.15・16 と同じ意味）。', ''),
        @('1 分値', 'PER_MIN_TARGET / PER_MIN_MIN / PER_MIN_MAX / PER_MIN_MAX_DEV_PCT', '件・%', '区間の内側に完全に含まれる 1 分ごとの送信件数の目標（目標 × 60）・最小・最大と、目標からの最大の乖離（%）。', '20% を超える場合は注意（R17）。送信が一時的に滞った（応答の停止・エラー）可能性があります。'),
        @('1 スレッドの送信間隔', 'perf_plan の「1スレッドの送信間隔(最大倍率時)」', '秒', 'スレッド数 ÷（件/秒 × 最大の負荷倍率）。1 つのスレッドが、この間隔に 1 件ずつ送ることで目標の件数になります。各ステージの間隔 = この値 × 最大の負荷倍率 ÷ そのステージの負荷倍率（負荷倍率が小さいステージほど間隔は長い）。連続実行モードで M00 が送信する API・送信しない API は 0（その API のスレッドが無いため、判定には使いません）。', '応答時間がこの間隔より長くなると目標の件数を送れません（R15・R18）。'),
        @('スレッド数の算出', 'APIxx_THREADS（0 = 自動）', 'スレッド', '件/秒 × 最大の負荷倍率 × 設計応答時間（DESIGN_RT_SEC_M / _B、既定 3 秒）× 安全係数（THREAD_SAFETY、既定 1.2）を切り上げ（最小 THREAD_MIN）。リトルの法則（同時に処理中の件数 = 到着率 × 処理時間）による算出です。', '実際の応答時間が設計応答時間 × 安全係数を超えると、スレッド数が足りなくなります。'),
        @('1 分ごとの送信件数', 'perf_minutely（MINUTE_NO / MINUTE_START / STAGE_NO / PHASE / API01… / SUB_M / SUB_B_xx / SUB_B / TOTAL）', '件/分', '基準時刻 T0 からの 1 分ごとの、API 別・小計の送信件数（送信を始めた時刻で数える）。区間は各 1 分の中間の時刻が属する区間。', '最後の 1 分は途中で終わるため件数が少なくなります（安定性の計算から除外）。'),
        @('1 分値の安定性', '平均・最小・最大・標準偏差・変動係数', '件/分・%', '評価区間の内側に完全に含まれる 1 分の送信件数の統計。変動係数 = 標準偏差 ÷ 平均。', '1 分 60 件以上で変動係数が 10% を超えると警告色です。'),
        @('計測 API の呼び出し方', 'MEAS_MODE（independent / chain）', '-', 'independent = API ごとに独立して送信、chain = 1 反復で計測 API を上から順に送信（TG_M00）。', 'chain では計測 API はすべて同じ件数で送信されます。'))
    # ---------------------------------------------------------------- シート別の項目
    $sh = New-Sheet $book 'シート別の項目'
    $last = 6
    $r = Sheet-Header $sh 'シート別の項目（列ごとの説明）' $sub 'レポートの各シート・各表の列の意味です。基本指標と同じ項目は「基本指標 No.X」で参照しています。' $last
    SetWs $sh 2 @(14, 30, 26, 80, 8)
    $sh.FreezeRows = 5
    $sh.PrintRows = '$5:$5'
    $tb = Guide-Table $sh $r @((Col 'シート' '' '' 1 $true), (Col '表' '' '' 1 $true), (Col '項目（列）' '' '' 1 $true), (Col '説明' '' '' 2 $true)) @(
        @('サマリー', '総合判定', '総合判定・判定の理由', '合格 / 要確認 / 不合格（判定ロジックシート）。理由には、NG の判定項目・問題点の件数（重大・警告・注意）・主要な数値を表示します。'),
        @('サマリー', '試験の概要', 'テストプラン・構成・RUN ID・負荷の条件', 'テストプラン名は JMX の TestPlan の名前（jmeter.log の Loading file のパス、または結果フォルダの 1～2 つ上の JMX から取得。-Title で指定可）。負荷の条件は -J のプロパティ（THREADS・RAMP_UP・LOOPS・DURATION）または perf_plan のパターン。'),
        @('サマリー', '試験の概要', '開始日時・終了日時・実行時間', '最初のリクエストの開始時刻・最後のリクエストの終了時刻と、その差。'),
        @('サマリー', '試験の概要', '同時に動いた最大スレッド数・総リクエスト数・API 数', '基本指標 No.19・No.1（allThreads 列が無い場合は「-」、マージ出力では送信元別の区間最大を合算）。API 数は JTL のラベルの種類の数。'),
        @('サマリー', '試験の概要', 'JMeter / Java・実行したホスト・接続先・集計データ・結果フォルダ・マージ元 ZIP', 'jmeter.log の Version・java.version・IP/Name・os.name、-J の *HOST プロパティ、集計に使用したファイルと形式（集計データ）、結果フォルダ、マージ出力時の元 ZIP 一覧。'),
        @('サマリー', '主要指標', '8 つのタイル', '総リクエスト数・エラー率・スループット（平均）・Apdex・平均応答時間・判定のパーセンタイル・99%tile（判定が 99%tile の場合は 95%tile）・最大応答時間。基準を超えた値はバーガンディで表示します。'),
        @('サマリー', '判定基準と結果', '判定項目・基準・実績・判定・補足', 'エラー率（全体）、エラー率が基準を超えた API の数、応答時間のパーセンタイル（API 別の最大）、応答時間の基準を超えた API の数、送信量（perf）、JMeter ログのエラー、応答時間の安定性、Apdex。判定は OK / 警告 / 注意 / NG / －（評価なし。補足に理由）で、同じ条件の問題点の重要度と同じ語です（重大 = NG）。NG は不合格、警告は要確認の要因で、注意は総合判定を変えません。'),
        @('サマリー', 'ポイント', '番号付きの文', '実行の概要、エラーの有無と主な種類、応答時間の要約、最も遅い・速い API、基準を超えた API、応答時間の内訳、前半・後半の変化（評価区間ごと。5 区間以上は 1 文にまとめ、8 区間を超える場合は増加が最も大きい区間を含む 8 区間と、残りの区間の数）、スパイク・周期（3 回以上）、Apdex、送信量の判定（perf）、段階増加の結果（perf）、データの照合の結果を、数値とともに文章にしたもの。'),
        @('サマリー', '問題点・リスクと推奨対応', '重要度・観点・対象・内容・推奨される対応', '判定ロジックの条件に該当した問題点（重大・警告・注意）。内容に根拠の数値を、推奨される対応に確認すべきこと・対策を示します。表示の件数に上限がある問題点（R03・R10）は、表示しなかった件数と API 名を最後に表示した行に書きます。'),
        @('サマリー', 'API 別の結果（概要）', 'API・件数・エラー率・平均・パーセンタイル・最大・件/秒・Apdex・判定', 'API別統計シートの要約（先頭の 40 API）。'),
        @('サマリー', 'シートの構成', 'シート・内容', 'このレポートに実際に出力したシートへのリンクと内容。'),
        @('API別統計', 'API 別の統計', 'No・API（ラベル）', 'JTL の label（HTTP リクエストの名前）。ラベルの名前順に並べています。'),
        @('API別統計', 'API 別の統計', '区分', 'perf 構成: 計測 / 背景（JTL の CATEGORY 列）。standard 構成: HTTP / HTTP 以外（URL が無いサンプル = JSR223 など）。'),
        @('API別統計', 'API 別の統計', 'スレッドグループ / 集計グループ', 'standard 構成: スレッド名からスレッド番号を除いた名前。perf 構成: 集計グループ（JTL の CONTAINER 列）。'),
        @('API別統計', 'API 別の統計', '件数・エラー・エラー率', '基本指標 No.1～3。'),
        @('API別統計', 'API 別の統計', '平均・最小・中央値・90/95/99%tile・最大・標準偏差', '基本指標 No.4～7・9（単位 ms）。判定に使うパーセンタイルの列にはデータバーを表示します。'),
        @('API別統計', 'API 別の統計', 'スループット・受信・送信・平均受信サイズ', '基本指標 No.12～14。'),
        @('API別統計', 'API 別の統計', '平均 Latency・平均 Connect', '基本指標 No.15・16。列が無い JTL は「-」。'),
        @('API別統計', 'API 別の統計', 'Apdex・判定・コメント', '基本指標 No.20・24。コメントは判定の理由（エラーあり・基準超過・ばらつき大・件数が少ないなど）。'),
        @('API別統計', 'API 別の統計', '全体（合計）', '全 API をまとめた値（HTML レポートの Total と同じ考え方）。'),
        @('API別統計', '応答時間の内訳（平均）', '接続・処理待ち・受信・平均応答時間・各割合・新規接続の割合', '基本指標 No.17・18。横棒グラフは先頭の 30 API。'),
        @('API別統計', 'スレッドグループ', '起動したスレッド数・Ramp-Up・同時に動いた最大スレッド数・件数', 'jmeter.log の「Starting N threads for group」と JTL の grpThreads の最大値。'),
        @('時系列', '集計表', '時刻・経過', '区間の開始時刻（時刻の区切りに合わせる）と、最初のリクエストからの経過時間。間隔は 300 区間以内になるよう自動で決定（-Interval で指定可）。'),
        @('時系列', '集計表', '区間（perf）', 'perf_windows による区間（S1 EVAL など。S + ステージの番号と区間の種類。区間の中間の時刻で判定）。perf_windows がある場合だけ出力します。'),
        @('時系列', '集計表', '件数・スループット・エラー・エラー率', '区間内に送信を開始したリクエストの件数・件/秒・エラー（基本指標 No.12 の注記参照）。'),
        @('時系列', '集計表', '平均・90%tile・95%tile・最大', '区間内のリクエストの応答時間。'),
        @('時系列', '集計表', 'スレッド数・受信・送信・平均 Connect', '区間内の allThreads の最大値、通信量（KB/秒）、Connect の平均。'),
        @('時系列', 'グラフ', 'スループット・応答時間・エラー件数・スレッド数', '集計表の値のグラフ。スレッド数の列が無い場合は受信量のグラフ。'),
        @('時系列', 'API 別の平均応答時間', 'API ごとの列', '区間ごとの API 別の平均応答時間（先頭の 20 API）。空欄はその区間にリクエストが無いこと。'),
        @('周期・スパイク分析', '判定のまとめ', '遅延サンプルの基準～JMeter 側の一時停止の兆候', '遅延サンプル（基本指標 No.25）・スパイク（No.26）・周期と時刻（No.27）・遅延の主な内訳（No.28）・新規接続と遅延・スレッドごとの再接続の間隔・JMeter 側の一時停止の兆候（No.29）の結果。'),
        @('周期・スパイク分析', '所見', '番号付きの文', 'スパイクの有無・周期・時刻、遅延の内訳、新規接続と JMeter の再接続、JMeter 側の一時停止の兆候、遅延した集計グループ・API、summariser・HTML レポートの集計の粒度による見え方を文章にしたもの。'),
        @('周期・スパイク分析', 'API 別の遅延サンプル', '遅延の基準・遅延件数・遅延の割合・スパイク中 / 外の遅延の割合・遅延 / 通常の平均・増分とその内訳・新規接続の割合', 'API ごとの遅延サンプル。スパイク中の遅延の割合が 10% 以上でスパイク外の 3 倍以上の API（太字の警告色）は、スパイクで遅延した API。'),
        @('周期・スパイク分析', '集計グループ別の遅延', 'API の数・件数・遅延件数・スパイク中の件数・スパイク中 / 外の遅延の割合・スパイクでの遅延', 'perf 構成で集計グループが 2 つ以上ある場合。一部のグループだけ「あり」なら、そのグループの接続先の処理が原因の可能性が高い。'),
        @('周期・スパイク分析', 'スパイクの一覧', '発生時刻・継続・前回からの間隔・毎分の秒・区間・件数・遅延件数・遅延の平均・最大・平均 Connect・平均処理待ち・新規接続の割合・開始の最大の空白・開始の停止・主な API', 'スパイクごとの結果（先頭の 200 回）。発生時刻はスパイクの山の時刻。'),
        @('周期・スパイク分析', '毎分の何秒目か', '秒（毎分）・件数・遅延件数・遅延の割合・スパイクの山', '試験全体を時刻の秒ごとにまとめた結果と、遅延の割合の縦棒グラフ。特定の秒だけ高い場合は、時刻に同期した定期処理を疑います。'),
        @('周期・スパイク分析', 'スパイクの間隔', '間隔・回数・割合', 'スパイクの山の間隔（多い順に 10 種類）。'),
        @('周期・スパイク分析', 'スレッドごとの再接続・遅延の間隔', '新規接続の件数・再接続の間隔・httpclient4.time_to_live・一致する割合・遅延の間隔', 'スレッドごとの新規接続（Connect > 0）・遅延サンプルの間隔と、JMeter の接続の最大再利用時間との比較。'),
        @('周期・スパイク分析', '1 秒ごとの推移', '時刻・件数・平均・最大・遅延件数・新規接続・スパイク', 'スパイクの山が最も多い 10 分間の 1 秒ごとの値と、応答時間・遅延件数のグラフ。'),
        @('応答時間分布', 'パーセンタイル', '最小・中央値・75/90/95/99/99.9%tile・最大', '基本指標 No.5～8。'),
        @('応答時間分布', 'パーセンタイル', 'ばらつき・基準以内の割合', '基本指標 No.10・11。'),
        @('応答時間分布', '度数分布（全体・API 別）', '応答時間の範囲・件数・割合・累積の割合', '0～100・101～200・201～300・301～500・501～1,000・1,001～2,000・2,001～3,000・3,001～5,000・5,001～10,000・10,000 ms 超の 10 区分（応答時間は 1 ms 単位。各区分は上限の値を含み、次の区分は上限 + 1 ms から）。API 別は各 API の件数に対する割合。'),
        @('応答時間分布', 'Apdex', '満足・許容・不満・満足の割合・Apdex・評価', '基本指標 No.20。'),
        @('エラー分析', 'エラーの種類別', '分類', 'HTTP 5xx（サーバエラー）・HTTP 4xx（リクエストエラー）・HTTP 3xx（リダイレクト）・検証エラー（応答内容）・応答時間超過（検証）・タイムアウト・接続エラー・名前解決・TLS エラー・その他。応答コードとメッセージから判定します。'),
        @('エラー分析', 'エラーの種類別', '応答コード・応答メッセージ・検証メッセージ', 'JTL の responseCode・responseMessage・failureMessage（失敗した最初の検証のメッセージ）。数字だけが違うメッセージは同じ種類にまとめます。'),
        @('エラー分析', 'エラーの種類別', '件数・エラー中の割合・発生した API・最初 / 最後の発生', 'その種類のエラーの件数、全エラーに対する割合、件数の多い API（上位 3 つ）、最初と最後の発生時刻。'),
        @('エラー分析', 'API 別のエラー件数', '分類ごとの列', 'API ごと・分類ごとのエラーの件数。'),
        @('エラー分析', '応答コードの内訳', '応答コードごとの列', 'API ごとの応答コード（HTTP ステータス）の件数（多い順に 10 種類 + その他）。2xx・3xx 以外は警告色。'),
        @('エラー分析', 'エラーの例・エラーの詳細', '発生日時・API・応答コード・リクエスト・送信した内容・応答本文・検証の結果', 'JTL の先頭 100 件と、error_detail.xml（無い場合は api_result.log）の先頭 50 件。本文は先頭の 600 文字。'),
        @('送信量判定', '評価区間ごとの表', '種別～1 分値 最大乖離', 'perf構成の指標シートを参照（通常は perf_summary の各列・パーセンタイルは整数。マージ出力や perf_summary 欠損時は JTL からの再計算を含み小数第 1 位まで表示）。'),
        @('送信量判定', '評価区間以外の区間', 'ステージ・区間・目標・実績・差・判定・エラー・平均・90%tile', 'RAMP・SETTLE・TRANS・END の総合計（参考）。'),
        @('ステージ別', 'ステージ別の結果', '負荷倍率・目標・実績・差・判定', '総合計（TOTAL）の行の値。perf_summary が無い場合は API 別の合計。'),
        @('ステージ別', 'ステージ別の結果', 'エラー率・平均・パーセンタイル（全体・計測 API・背景負荷）・99%tile・最大', '評価区間の JTL の全件から算出した値（基本指標の算出方法）。'),
        @('ステージ別', 'API 別（ステージ別）', 'S1・S2 …・変化率・目標に対する割合', 'API ごとのステージ別のパーセンタイル・実績の件/秒。S1・S2 … はステージの番号。変化率 = 値のある最後のステージ ÷ 最初のステージ（値のあるステージが 2 つ以上の場合。1.5 倍以上は警告色）。目標に対する割合 = 最後のステージの実績 ÷ 目標。'),
        @('ステージ別', '区間別の結果', 'ステージ・区間・開始・終了・秒・件数・件/秒・エラー・応答時間', 'JTL の STAGE_NO・PHASE 列ごとの集計。秒・開始・終了は perf_windows の値。'),
        @('1分値推移', '1 分ごとの送信件数', '分・開始時刻・ステージ・区間・API ごと・小計', 'perf構成の指標シートの「1 分ごとの送信件数」。'),
        @('1分値推移', '1 分値の安定性', '対象の分数・平均・最小・最大・標準偏差・変動係数', 'perf構成の指標シートの「1 分値の安定性」。'),
        @('ログ分析', '実行環境', 'JMeter・Java・OS・ホスト・CPU 数・最大ヒープ・文字コード・JMX・ログの期間', 'jmeter.log の起動時の情報。'),
        @('ログ分析', 'ログレベル別の件数', 'FATAL・ERROR・WARN・INFO・DEBUG', 'レベルごとの行数（FATAL は 1 件以上ある場合に表示。スタックトレースなどの続きの行は数えません）。'),
        @('ログ分析', 'WARN / ERROR', 'レベル・重要度・ロガー・メッセージ・件数・最初・最後・説明・影響', '同じ種類のメッセージ（数字の違いは同じとみなす）をまとめたもの。重要度と説明・影響は、よく出るメッセージの知識から付けています（結果に影響しない WARN は「情報」）。'),
        @('ログ分析', 'summariser', '時刻・件数・区間・件/秒・平均・最小・最大・エラー・エラー率・動作中・開始済み・終了済み', 'JMeter が一定間隔（既定 30 秒）でログに出力する集計（summary +）と合計（summary =）。'),
        @('ログ分析', 'PERF のログ', '-', 'perf 構成のスクリプトがログに出力した、区間の切り替え・評価区間の判定結果・入力の警告とエラー。'),
        @('試験情報', 'マージ元 ZIP 一覧', 'ZIP ファイル・RUN ID・送信対象・件数・エラー・サイズ・更新日時・ZIP パス', '複数 ZIP マージ出力（-MergeZip）時のみ表示。統合元サーバの追跡に使用します。'),
        @('試験情報', '入力ファイル', '種類・ファイル・サイズ・更新日時・使い方・件数', '結果フォルダのファイルと、レポートでの使い方（使用 / 未使用の理由）。'),
        @('試験情報', 'データの照合', 'JTL・ほかのファイル・結果・説明', 'JTL の件数・エラー件数と、HTML レポート（statistics.json）・結果ログ・perf_summary の件数の比較。差あり は問題点 R24。'),
        @('試験情報', 'このレポートの判定基準', '項目・値・変更方法', 'このレポートで使った基準の値と、変更するパラメータ。'),
        @('試験情報', '実行時のプロパティ・プロパティファイル', '名前・値', 'jmeter.log の「Setting JMeter property」（-J で指定した値）と「Loading additional properties from」（-q のファイル）。'),
        @('試験情報', '区間時刻表・実行計画・作成コマンド', '-', 'perf_windows・perf_plan・perf_report_cmds の内容。'))
    # ---------------------------------------------------------------- 入力ファイル
    $sh = New-Sheet $book '入力ファイル'
    $last = 7
    $r = Sheet-Header $sh '入力ファイル（レポートが読み込むファイル）' $sub '結果フォルダ（-i）のファイルを名前から自動で判別します。文字コードは自動で判別します（BOM → UTF-8 → Shift_JIS（CP932）の順）。' $last
    SetWs $sh 2 @(26, 30, 22, 40, 48, 8)
    $tb = Guide-Table $sh $r @((Col 'ファイル' '' '' 1 $true), (Col '出力する構成・要素' '' '' 1 $true), (Col '形式・文字コード' '' '' 1 $true), (Col 'このレポートでの使い方' '' '' 1 $true), (Col '主な内容' '' '' 2 $true)) @(
        @('result.jtl', 'standard 構成（run コマンドの -l）', 'CSV（UTF-8。1 行目は列名）', '集計の元データ（全リクエスト）。最優先で使います。', 'timeStamp, elapsed, label, responseCode, responseMessage, threadName, dataType, success, failureMessage, bytes, sentBytes, grpThreads, allThreads, URL, Latency, IdleTime, Connect。検証メッセージには改行を含む場合があります（引用符で囲まれた複数行のフィールドに対応）。'),
        @('result_all.jtl', 'standard 構成（[任意] JTL出力 全件。RESULT_DIR）', 'CSV（result.jtl と同じ）', 'result.jtl が無い場合に使います。集計の重複を避けるため、result.jtl がある場合は使用しません（同形式ならファイルサイズのみ照合）。', '同上。'),
        @('result_<RUN_ID>.jtl', 'perf 構成（実行スクリプトの -l）', 'CSV（UTF-8。props の設定で URL 列なし。見出し無し・タブ / ; / | 区切りにも対応）', '集計の元データ。同じ RUN ID の perf_* ファイル・jmeter_<RUN_ID>.log と組み合わせて集計します。', '上の列（URL を除く）+ "API_ID","CONTAINER","CATEGORY","STAGE_NO","PHASE","TARGET_FACTOR"（props の sample_variables）。'),
        @('*.jtl（XML 形式）・*.csv（JTL 形式）', 'jmeter.save.saveservice.output_format=xml にした場合・-l に .csv を指定した場合', 'XML / CSV', '集計の元データとして読み込みます。', 'XML: httpSample / sample 要素の属性（t, lt, ct, ts, s, lb, rc, rm, tn, by, sby, ng, na）。'),
        @('api_result.log', 'standard 構成（[任意] 結果ログ出力。RESULT_DIR）', 'タブ区切り（UTF-8）', '件数・失敗件数の照合、エラーのリクエスト・レスポンスの内容（error_detail.xml が無い場合）、JTL が無い場合の元データ（Latency・Connect・スレッド数なし）。', '日時・結果（OK / NG）・ステータス・応答時間ms・受信バイト・ラベル・リクエスト・スレッド・メッセージ。NG の行の後に [REQUEST] / [RESPONSE] の行。最後に「# ==== テスト終了: 合計= 成功= 失敗= 経過秒=」。'),
        @('error_detail.xml', 'standard / perf 構成（[任意] エラー詳細出力 XML。RESULT_DIR）', 'XML（UTF-8）', 'エラーの詳細（リクエスト・レスポンス・検証の結果）。強制終了で閉じタグが無い場合も、読めたところまで使います。', 'httpSample 要素（失敗したリクエストだけ）と、assertionResult・requestHeader・responseHeader・responseData・method・queryString・java.net.URL。'),
        @('jmeter.log / jmeter_<RUN_ID>.log', 'standard / perf 構成（-j）', 'テキスト（Windows の Java 17 は MS932、Linux は UTF-8 が多い）', '実行環境・実行時のプロパティ・WARN / ERROR・summariser・PERF ログ・スレッドグループの起動。Apdex のしきい値・許容誤差（TOLERANCE_PCT）、周期・スパイク分析で比べる httpclient4.time_to_live・summariser.interval・jmeter.reportgenerator.overall_granularity も、-J と -q のプロパティファイルから読み取ります。', '「日時 レベル ロガー: メッセージ」の行。Loading file（JMX）・Setting JMeter property（-J）・Loading additional properties from（-q）・Starting N threads for group など。'),
        @('report\statistics.json / report_all\statistics.json', 'standard / perf 構成（-e -o の HTML レポート）', 'JSON', '件数・エラー件数の照合。', 'ラベルごとの sampleCount, errorCount, meanResTime, medianResTime, pct1ResTime（90）, pct2ResTime（95）, pct3ResTime（99）, throughput など。パーセンタイルは直近 20,000 件で計算した値です。'),
        @('report_S*_EVAL_*\statistics.json', 'perf 構成（perf_report_cmds のコマンドで作成した区間別の HTML レポート）', 'JSON', '試験情報シートの入力ファイルの一覧に表示します（集計には使いません）。', ''),
        @('perf_summary_<RUN_ID>.csv', 'perf 構成（Z01 後処理）', 'CSV（UTF-8 BOM 付き）', '送信量判定・ステージ別シート、問題点 R15～R19。', 'perf構成の指標シートを参照。'),
        @('perf_minutely_<RUN_ID>.csv', 'perf 構成（Z01 後処理）', 'CSV（UTF-8 BOM 付き）', '1分値推移シート。', 'MINUTE_NO, MINUTE_START, STAGE_NO, PHASE, API01…, SUB_M, SUB_B_<グループ>, SUB_B, TOTAL。'),
        @('perf_windows_<RUN_ID>.csv', 'perf 構成（C01 負荷倍率コントローラ）', 'CSV（UTF-8 BOM 付き）', '区間の時刻（時系列の区間、前半・後半の比較、1 分値の安定性、perf_summary が無い場合の再計算）。', 'STAGE_NO, PHASE, FACTOR_M_START/END, FACTOR_B_START/END, START, END, DURATION_SEC, START_MS, END_MS, REPORT_START_DATE, REPORT_END_DATE。'),
        @('perf_plan_<RUN_ID>.txt', 'perf 構成（S01 準備）', 'テキスト（UTF-8）', '実行計画（パターン・時間の設定・総実行時間・API 別の送信量・スレッド数・1 スレッドの送信間隔）。問題点 R15・R18・R20。', '「性能試験 実行計画」の各行。'),
        @('perf_report_cmds_<RUN_ID>.txt', 'perf 構成（C01）', 'テキスト（UTF-8）', '試験情報シートに掲載します。', '評価区間・集計グループ別の HTML レポートを作り直す jmeter -g のコマンド。'),
        @('debug_requests_<RUN_ID>.txt', 'perf 構成（--debug・-JDEBUG_LOG 指定時）', 'テキスト（UTF-8）', '試験情報シートの入力ファイルの一覧に表示します（集計には使いません）。', '1 リクエスト 1 行のデバッグログ（送信時刻・OK / NG・HTTP ステータス・レスポンスメッセージ・応答時間・メソッド・送信先 URL・ラベル・リクエストボディ・リクエストヘッダ）。'),
        @('run_summary_<RUN_ID>.txt', 'perf 構成（実行スクリプト）', 'テキスト（UTF-8）', '試験情報シートの入力ファイルの一覧に表示します（集計には使いません）。', '実行スクリプトが表示した、開始前の実行計画と実行結果（所要時間・かけた負荷）の記録。'),
        @('JMX', 'jmeter_api_tool の generate', 'XML', 'テストプラン名（TestPlan の testname）。', 'jmeter.log の Loading file のパス、または結果フォルダ・その 1～2 つ上のフォルダの同じ名前の JMX。'))
    # ---------------------------------------------------------------- よくある問題と対策
    $sh = New-Sheet $book 'よくある問題と対策'
    $last = 7
    $r = Sheet-Header $sh 'よくある問題と対策（数値の傾向から考えられる原因）' $sub 'レポートの数値の傾向ごとに、考えられる原因と、確認すること・対策をまとめたものです。サマリーの「問題点・リスクと推奨対応」と合わせて使います。' $last
    SetWs $sh 2 @(5, 34, 16, 44, 52, 8)
    $sh.FreezeRows = 5
    $tb = Guide-Table $sh $r @((Col 'No' 'int' 'c'), (Col '症状（数値の傾向）' '' '' 1 $true), (Col '主なシート' '' '' 1 $true), (Col '考えられる原因' '' '' 1 $true), (Col '確認すること・対策' '' '' 2 $true)) @(
        @(1, 'エラー率が高く、HTTP 5xx（500・502・503・504）が多い', 'エラー分析・時系列', 'サーバ内部の例外、処理の過負荷、接続プール・スレッドの枯渇、依存先（DB・外部 API）の障害、ゲートウェイのタイムアウト（504）。', '同時刻のアプリケーション・AP サーバ・DB のログ、CPU・メモリ・接続数を確認します。負荷を下げて再現するかを確認し、負荷に依存するかを切り分けます。'),
        @(2, '401 / 403 が多い', 'エラー分析', '認証トークンの期限切れ・権限不足・ヘッダの誤り。', 'アクセストークンの有効期限と更新（TOKEN_DIR / access_token_dir）、Authorization ヘッダの値を確認します。'),
        @(3, '400 / 404 / 422 が多い', 'エラー分析', 'URL・パスパラメータ・送信データ（テストデータ）の誤り、データの重複。', 'エラーの詳細のリクエストの内容と API の仕様を比べます。テストデータ（CSV / TSV）の内容・件数を確認します。'),
        @(4, '429 が多い', 'エラー分析', '流量制限（API Gateway・WAF など）にかかっている。', '流量制限の上限値と送信量（件/秒）を確認します。'),
        @(5, 'HTTP は 200 だが検証エラー（応答内容）が多い', 'エラー分析', '期待値の誤り、テストデータの重複・不足、業務エラー（HTTP 200 でエラーを返す API）。', '応答本文と期待値（応答検証文字列・JSON 抽出）を比べます。業務結果コードの検証（perf 構成の任意_業務結果コード検証）を使う場合は仕様を確認します。'),
        @(6, 'タイムアウト（SocketTimeoutException・Read timed out）', 'エラー分析・時系列', 'サーバの処理の遅延・停止、または RESPONSE_TIMEOUT / CONNECT_TIMEOUT が短すぎる。', 'サーバの処理状況（スレッドダンプ・遅いクエリ）とタイムアウトの設定値を確認します。呼び出し元システムのタイムアウトに合わせた値で試験します。'),
        @(7, '接続エラー（Connection refused・reset・NoHttpResponse）', 'エラー分析・時系列', 'サーバ・ロードバランサの停止や再起動、接続数の上限、KeepAlive のタイムアウトの不一致（サーバが先に切断）。', 'サーバの起動状態・最大接続数を確認します。perf 構成は httpclient4.validate_after_inactivity / time_to_live（props）をサーバの KeepAlive より短くします。'),
        @(8, '応答時間が時間とともに増える（前半・後半の変化が大きい）', '時系列・サマリー', 'メモリリーク（GC の増加）、接続プール・スレッドの枯渇、キャッシュや DB のデータの肥大化、ログ・一時ファイルの増加。', 'ロングラン試験（P2）で再確認し、GC ログ・ヒープの推移・DB の実行計画・テーブルの件数を確認します。'),
        @(9, '99%tile だけが大きい（ばらつき大）・最大が突出', '応答時間分布・時系列', 'GC の停止、ロック待ち、一部のデータだけ遅い処理、外部 API の遅延、ウォームアップ（初回の接続・JIT）。', '遅いリクエストの時刻・データを特定し（エラー分析・時系列）、同じ時刻のサーバの状況を確認します。初回だけの場合は Ramp-Up・安定待ちを長くします。'),
        @(10, '段階増加で応答時間が急に伸びる（変化率が大きい）', 'ステージ別', '処理能力の上限（CPU・スレッドプール・DB の接続数・外部 API の上限）に近づいている。', 'ボトルネックを特定し、基準を満たす最大の負荷倍率を確認します（LOAD_FACTORS で倍率を細かく刻んで再試験）。'),
        @(11, '送信量が目標に届かない（差がマイナス・NG）', '送信量判定・ステージ別', 'スレッド数の不足（応答時間 > 1 スレッドの送信間隔）、JMeter（負荷をかける側）の CPU・メモリ不足、エラーの多発。', 'APIxx_THREADS でスレッド数を増やすか、DESIGN_RT_SEC_M / _B を実際の応答時間に合わせます。JMeter のサーバの CPU・ヒープ（HEAP）を確認します。'),
        @(12, '送信量が目標を超える（差がプラス・NG）', '送信量判定', '連続実行モード（MEAS_MODE=chain）との重複、定スループットタイマーの設定の変更。', 'MEAS_MODE とスレッドグループの有効 / 無効、タイマーの設定を確認します。'),
        @(13, '1 分値のばらつきが大きい（最大乖離・変動係数が大きい）', '1分値推移', '応答時間の一時的な増加やエラーで送信が滞った、JMeter の GC の停止。', '同じ時刻の応答時間・エラー（時系列）と、JMeter の GC・CPU を確認します。'),
        @(14, 'Connect（接続）が大きい・新規接続の割合が大きい', 'API別統計', 'KeepAlive が無効、TLS のハンドシェイクのコスト、ロードバランサ・プロキシの接続処理、名前解決の遅延。', 'keep_alive の設定（HTTP リクエスト）、サーバ・LB の KeepAlive、TLS のセッション再利用を確認します。'),
        @(15, 'スレッドを増やしてもスループットが伸びない', '時系列・API別統計', 'サーバの処理能力の上限（応答時間が増えて相殺）、または JMeter 側の上限。', '応答時間の推移と JMeter の CPU を確認します。JMeter 側が上限の場合は分散実行やサーバの増強を検討します。'),
        @(16, 'JTL と HTML レポートで件数が違う', '試験情報', '別の実行の JTL で作ったレポート、レポートのフィルタ（sample_filter・期間）。', '結果フォルダ・ファイルの更新日時を確認し、同じ実行のファイルでレポートを作ります。'),
        @(17, 'HTML レポートとパーセンタイルの値が違う', '試験情報', 'HTML レポートは API ごとに直近 20,000 件だけで計算します（本レポートは全件）。perf_summary は 1 ms 単位の度数分布から求めます。', '件数が 20,000 件を超える API は、本レポート（全件）の値を使って判断します。HTML レポートで全件を使う場合は jmeter.reportgenerator.statistic_window=-1 で作り直します。'),
        @(18, 'jmeter.log に OutOfMemoryError', 'ログ分析', 'JMeter（負荷をかける側）のヒープ不足（スレッド数・応答サイズ・リスナーが多い）。', 'HEAP を増やし、GUI 用のリスナー（結果ツリーなど）を無効にして CLI で実行します。結果が欠けているため再試験します。'),
        @(19, 'perf_summary が無い・集計 CSV の件数が少ない', '試験情報・送信量判定', '強制終了（kill -9・端末の切断）で後処理（Z00）が動いていない。', 'shutdown.sh / stoptest.sh で停止し、長時間の実行は nohup で行います。'),
        @(20, '件数が少なく統計値が参考値になる', 'API別統計', '実行時間・ループ回数が短い、送信量が少ない API。', '実行時間（HOLD_SEC・DURATION・LOOPS）を延ばして、API ごとに 30 件以上（できれば数百件以上）にします。'),
        @(21, '応答時間が一定の間隔（約 1 分ごとなど）で悪化する・summariser の行が 1 行おきに悪化する', '周期・スパイク分析・時系列・ログ分析', '時刻に同期した定期処理（監視の収集・バッチ・DB のイベント）、一定の間隔で動く処理（AP サーバの GC の停止・コネクションプールの検査やアイドル接続の整理・接続の取得待ち）、JMeter の接続の作り直し（httpclient4.time_to_live）、JMeter（負荷をかける側）の GC・CPU 不足。または、summariser（30 秒）・HTML レポート（1 分）・監視（1 分）の集計の区切りによる見え方。', '周期・スパイク分析シートで、JMeter 側の一時停止の兆候（開始の空白）→ 遅延サンプルと新規接続の関係・再接続の間隔 → 遅延の内訳（処理待ちならサーバ側）→ 遅延した集計グループ・API → 毎分の何秒目か、の順に確認し、同じ時刻のサーバ側のログ・メトリクス（GC ログ、コネクションプールの取得待ち、DB のイベント・ロック、オートスケール、監視の収集の時刻）と突き合わせます。'))
    # ---------------------------------------------------------------- 用語集
    $sh = New-Sheet $book '用語集'
    $last = 5
    $r = Sheet-Header $sh '用語集' $sub '性能試験と JMeter の用語です。' $last
    SetWs $sh 2 @(24, 26, 90, 8)
    $tb = Guide-Table $sh $r @((Col '用語' '' '' 1 $true), (Col '英語・JMeter での表記' '' '' 1 $true), (Col '説明' '' '' 2 $true)) @(
        @('応答時間', 'Response Time / elapsed', 'リクエストを送り始めてから応答を最後まで受け取るまでの時間（ms）。接続の確立を含み、JMeter の待機（タイマー）は含みません。'),
        @('スループット', 'Throughput', '単位時間あたりに処理した件数（件/秒）。性能試験では「どれだけの量をさばけるか」を表します。'),
        @('Latency（レイテンシ）', 'Latency', '送信を始めてから応答の最初の 1 バイトを受け取るまでの時間。サーバの処理時間の目安です。'),
        @('Connect', 'Connect Time', 'TCP（と TLS）の接続を確立するまでの時間。接続を再利用した場合は 0 です。'),
        @('パーセンタイル', 'Percentile（X%tile）', 'データを小さい順に並べたとき、全体の X% がその値以下になる値。90%tile は「10 件に 9 件はこの時間以内」を表します。'),
        @('中央値', 'Median', '50%tile。データのちょうど真ん中の値で、外れ値の影響を受けにくい代表値です。'),
        @('Apdex', 'Application Performance Index', '応答時間の満足度を 0～1 の 1 つの数値で表す業界標準の指標。満足（T 以下）・許容（T～F）・不満（F 超・エラー）の件数から計算します。'),
        @('スレッド（仮想ユーザー）', 'Thread / Virtual User', 'JMeter が同時に動かす利用者の数。1 スレッドが 1 人の利用者として順にリクエストを送ります。'),
        @('Ramp-Up（ランプアップ）', 'Ramp-Up Period', 'すべてのスレッドを起動し終わるまでの時間。負荷を急に上げず、徐々に増やすために使います。'),
        @('定常状態', 'Steady State', '負荷（スレッド数・送信量）が一定になっている区間。性能の評価はこの区間で行います。'),
        @('評価区間', 'EVAL', 'perf 構成で、定常状態のうち安定待ち（SETTLE）を除いた区間。送信量・応答時間の判定の対象です。'),
        @('負荷倍率', 'Load Factor', 'perf 構成で、100% 時の送信量に掛ける倍率（例: 1.5 = 150%）。段階増加（P3）は倍率を上げながら余裕を確認します。'),
        @('計測 API / 背景負荷 API', 'Measured / Background', '計測 API は性能を評価する対象の API、背景負荷 API は本番に近い状態にするため同時に送る API です。'),
        @('リトルの法則', 'Little''s Law', '同時に処理中の件数 = 到着率（件/秒）× 処理時間（秒）。perf 構成のスレッド数の算出に使っています。'),
        @('定スループットタイマー', 'Constant Throughput Timer', '1 分あたりの送信件数を一定に保つよう、JMeter が待ち時間を調整するタイマー。perf 構成の API 別の送信量の制御に使っています。'),
        @('JTL', 'JMeter Test Log', 'JMeter の結果ファイル（-l で出力）。1 行 = 1 リクエストの結果（CSV または XML）。'),
        @('サンプル / ラベル', 'Sample / Label', 'JMeter が記録する 1 回のリクエストの結果がサンプル、その名前（HTTP リクエストの名前）がラベルです。本レポートではラベルを API として集計します。'),
        @('アサーション（検証）', 'Assertion', '応答が期待どおりか（ステータス・本文・応答時間）を確認する JMeter の要素。失敗するとエラーとして記録されます。'),
        @('KeepAlive', 'HTTP Keep-Alive / Persistent Connection', '同じ接続を複数のリクエストで使い回すこと。接続の確立の時間（Connect）を省けます。'),
        @('SLA・性能要件', 'Service Level Agreement', '満たすべき性能の約束（例: 90%tile 3 秒以内・エラー率 1% 以下）。本レポートの判定基準はパラメータで SLA に合わせます。'),
        @('ボトルネック', 'Bottleneck', '全体の性能を制限している部分（CPU・メモリ・DB・ネットワーク・外部 API など）。'),
        @('ロングラン試験', 'Endurance / Soak Test', '長時間（数時間以上）負荷をかけ続け、劣化（メモリリークなど）がないかを確認する試験（perf 構成の P2）。'),
        @('キャパシティ試験', 'Capacity Test', '負荷を段階的に上げて、基準を満たす最大の処理量（余裕）を確認する試験（perf 構成の P3）。'),
        @('summariser', 'Summariser', 'JMeter が一定間隔（既定 30 秒）でログ・コンソールに出力する集計（summary + / summary =）。'),
        @('HTML レポート（ダッシュボード）', 'Dashboard Report', 'JMeter が -e -o（または -g）で JTL から作る HTML のレポート。statistics.json に統計値を出力します。時系列のグラフは jmeter.reportgenerator.overall_granularity（既定 60,000 ms）ごとの値です。'),
        @('スパイク', 'Spike', '短い時間に、全体（または一部の API）の応答時間がまとめて遅くなること。本レポートでは、遅延サンプルが 1 秒間に集中した時間（周期・スパイク分析シート）。'),
        @('遅延サンプル', 'Slow Sample', '本レポートで、応答時間が API ごとの基準（中央値の 2 倍以上かつ中央値 + 200 ms 以上。-SlowThreshold で指定可）以上のリクエスト。'),
        @('新規接続・接続の最大再利用時間', 'Connection Time To Live（httpclient4.time_to_live）', 'JMeter（HttpClient4）は接続を再利用し（KeepAlive）、作ってから time_to_live（JMeter 5.6.3 の既定 60,000 ms）を過ぎた接続は作り直します。作り直したリクエストは Connect > 0（新規接続）になります。'),
        @('GC の停止（STW）', 'Stop-The-World Pause', 'Java の GC（ガベージコレクション）で、すべてのスレッドが一時停止すること。サーバで起きると処理待ちが、JMeter で起きると応答時間とリクエストの開始の空白が大きくなります。'))
    return $book
}
# -Guide: 説明書（docs\JMeter_Report_Metrics_Guide.xlsx）と Base64 文字列を出力する
function Invoke-Guide {
    $out = $OutFile
    if (-not $out) {
        $out = Join-Path (Join-Path $PSScriptRoot 'docs') ($script:GuideName + '.xlsx')
    } else {
        $outRaw = $out.Trim()
        $hadTrailingQuote = $outRaw.EndsWith('"')
        $outTrim = $outRaw.TrimEnd('"')
        $isDirOut = $hadTrailingQuote -or $outTrim.EndsWith('\') -or $outTrim.EndsWith('/') -or (Test-Path -LiteralPath (FullPath $outTrim) -PathType Container)
        if ($isDirOut) {
            $outDirClean = $outTrim.TrimEnd('\', '/')
            if (-not $outDirClean -or $outDirClean -match '^[A-Za-z]:$') { $outDirClean = $outTrim.TrimEnd('\', '/') + '\' }
            $out = Join-Path $outDirClean ($script:GuideName + '.xlsx')
        } else {
            $out = $outTrim
        }
    }
    if ([System.IO.Path]::GetExtension($out) -ne '.xlsx') { $out += '.xlsx' }
    $book = Build-Guide
    $bytes = Save-Book $book $out
    $b64 = Write-Base64File $out $bytes
    Write-Host ('説明書 : ' + (FullPath $out))
    Write-Host ('Base64 : ' + $b64)
}

# ============================================================================= 入力フォルダ自動認識・選択ダイアログ
# 既定の入力ルート（jmeter_report.bat / jmeter_report.ps1 と同階層の input）
function Get-DefaultInputDir { return (Join-Path $script:ScriptDir 'input') }
# 既定の出力フォルダ（jmeter_report.bat / jmeter_report.ps1 と同階層の output）
function Get-DefaultOutputDir { return (Join-Path $script:ScriptDir 'output') }
# バイト数 → 見やすい単位（B / KB / MB / GB）
function Format-ByteSize([long]$bytes) {
    if ($bytes -ge 1073741824) { return (([double]$bytes / 1073741824.0).ToString('0.00', $script:Inv) + ' GB') }
    if ($bytes -ge 1048576) { return (([double]$bytes / 1048576.0).ToString('0.0', $script:Inv) + ' MB') }
    if ($bytes -ge 1024) { return (([double]$bytes / 1024.0).ToString('0.0', $script:Inv) + ' KB') }
    return ([string]$bytes + ' B')
}
# フォルダ名・RUN ID に含まれる日時（例: 20261108_170251）を解析する（無ければ $null）
function Try-ParseRunTimestamp([string]$text) {
    if ([string]::IsNullOrWhiteSpace($text)) { return $null }
    $m = [regex]::Match($text, '(?<!\d)(20\d{2})[-_/]?(\d{2})[-_/]?(\d{2})[-_ T]?(\d{2})[:_-]?(\d{2})[:_-]?(\d{2})(?!\d)')
    if ($m.Success) {
        try {
            return (New-Object DateTime([int]$m.Groups[1].Value, [int]$m.Groups[2].Value, [int]$m.Groups[3].Value,
                    [int]$m.Groups[4].Value, [int]$m.Groups[5].Value, [int]$m.Groups[6].Value))
        } catch { }
    }
    $m2 = [regex]::Match($text, '(?<!\d)(20\d{2})[-_/]?(\d{2})[-_/]?(\d{2})(?!\d)')
    if ($m2.Success) {
        try { return (New-Object DateTime([int]$m2.Groups[1].Value, [int]$m2.Groups[2].Value, [int]$m2.Groups[3].Value)) } catch { }
    }
    return $null
}
# JTL ファイルの先頭数行だけを高速に確認する（形式・perf 列の有無・先頭サンプルの時刻）
function Peek-JtlInfo([string]$path) {
    $info = @{ IsXml = $false; HasPerfCols = $false; StartTime = $null }
    if (-not $path) { return $info }
    try {
        $sr = New-Object System.IO.StreamReader($path, (New-Object System.Text.UTF8Encoding($false)), $true)
        try {
            $firstLine = Read-FirstContentLine $sr
            if ($null -eq $firstLine) { return $info }
            if ($firstLine.TrimStart().StartsWith('<')) {
                $info.IsXml = $true
                $checkLine = $firstLine
                for ($k = 0; $k -lt 25 -and $null -ne $checkLine; $k++) {
                    $xm = [regex]::Match($checkLine, '\bts="(\d{10,16})"')
                    if ($xm.Success) {
                        $ms = 0L
                        if ([long]::TryParse($xm.Groups[1].Value, [ref]$ms)) { $info.StartTime = FromEpoch $ms }
                        break
                    }
                    $checkLine = $sr.ReadLine()
                }
                return $info
            }
            $dlm = Get-JtlDelimiter $firstLine
            $cols = Split-CsvQuoted $firstLine $dlm
            if ($null -eq $cols) { $cols = $firstLine.Split($dlm) }
            $ix = @{}
            for ($k = 0; $k -lt $cols.Length; $k++) {
                $nm = $cols[$k].Trim().Trim('"')
                if (-not $ix.ContainsKey($nm)) { $ix[$nm] = $k }
            }
            $dataLine = $null
            $tsIdx = 0
            if ($ix.ContainsKey('timeStamp') -and $ix.ContainsKey('elapsed')) {
                $info.HasPerfCols = ($ix.ContainsKey('STAGE_NO') -and $ix.ContainsKey('PHASE'))
                $tsIdx = [int]$ix['timeStamp']
                while ($null -ne ($ln = $sr.ReadLine())) {
                    if ($ln.Trim().Length -gt 0) { $dataLine = $ln; break }
                }
            } else {
                $dataLine = $firstLine
                $tsIdx = 0
            }
            if ($dataLine) {
                $f = Split-CsvQuoted $dataLine $dlm
                if ($null -eq $f) { $f = $dataLine.Split($dlm) }
                if ($tsIdx -ge 0 -and $tsIdx -lt $f.Length) {
                    $tsRaw = $f[$tsIdx].Trim()
                    $ms = 0L
                    if ([long]::TryParse($tsRaw, [ref]$ms) -and $ms -ge 946684800000L) {
                        $info.StartTime = FromEpoch $ms
                    } elseif ($tsRaw.Length -gt 0) {
                        try { $info.StartTime = FromEpoch (ParseJtlTime $tsRaw) } catch { }
                    }
                }
            }
        } finally {
            $sr.Dispose()
        }
    } catch { }
    return $info
}
# jmeter.log の先頭部分（最大 120 行）だけを高速に読み、開始時刻・JMX・接続先・スレッド設定を取り出す
function Peek-JMeterLogHead([string]$path) {
    $info = @{ StartTime = $null; JmxPath = ''; Host = ''; Threads = ''; Version = '' }
    if (-not $path) { return $info }
    try {
        $enc = Get-TextEncoding $path 65536
        $sr = New-Object System.IO.StreamReader($path, $enc, $true)
        try {
            $rxTime = New-Object System.Text.RegularExpressions.Regex '^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})'
            for ($n = 0; $n -lt 120 -and $null -ne ($line = $sr.ReadLine()); $n++) {
                if ($n -eq 0 -and $line.Length -gt 0 -and $line[0] -eq [char]0xFEFF) { $line = $line.Substring(1) }
                if ($null -eq $info.StartTime) {
                    $tm = $rxTime.Match($line)
                    if ($tm.Success) {
                        $dt = [datetime]::MinValue
                        if ([datetime]::TryParseExact($tm.Groups[1].Value, 'yyyy-MM-dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) {
                            $info.StartTime = $dt
                        }
                    }
                }
                if (-not $info.JmxPath -and $line -match 'Loading file:\s*(.+)$') { $info.JmxPath = $Matches[1].Trim() }
                if (-not $info.Host -and $line -match 'Setting (?:JMeter|Global) property:\s*([^=]*HOST)=(.+)$') { $info.Host = $Matches[1].Trim() + '=' + $Matches[2].Trim() }
                if (-not $info.Threads -and $line -match 'Setting (?:JMeter|Global) property:\s*THREADS=(.+)$') { $info.Threads = $Matches[1].Trim() }
                if (-not $info.Version -and $line -match 'o\.a\.j\.JMeter:\s*Version (\S+)') { $info.Version = $Matches[1].Trim() }
            }
        } finally {
            $sr.Dispose()
        }
    } catch { }
    return $info
}
# perf_windows_*.csv の先頭行から開始時刻を取り出す
function Peek-PerfWindowsStart([string]$path) {
    if (-not $path) { return $null }
    try {
        $sr = New-Object System.IO.StreamReader($path, (New-Object System.Text.UTF8Encoding($false)), $true)
        try {
            $head = $sr.ReadLine()
            $row = $sr.ReadLine()
        } finally {
            $sr.Dispose()
        }
        if (-not $head -or -not $row) { return $null }
        $cols = $head.TrimStart([char]0xFEFF).Split(',')
        $vals = $row.Split(',')
        $ix = @{}
        for ($k = 0; $k -lt $cols.Length; $k++) { $ix[$cols[$k].Trim()] = $k }
        if ($ix.ContainsKey('START_MS') -and $ix['START_MS'] -lt $vals.Length) {
            $ms = 0L
            if ([long]::TryParse($vals[$ix['START_MS']].Trim(), [ref]$ms) -and $ms -ge 946684800000L) { return (FromEpoch $ms) }
        }
        if ($ix.ContainsKey('START') -and $ix['START'] -lt $vals.Length) {
            $dt = [datetime]::MinValue
            if ([datetime]::TryParseExact($vals[$ix['START']].Trim(), 'yyyy/MM/dd HH:mm:ss', $script:Inv, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) { return $dt }
        }
    } catch { }
    return $null
}
# スキャン時に UNC パスでネットワーク待機しないようにしつつ JMX の TestPlan 名を取得する
function Read-JmxInfoSafe([string]$jmxPath, [string]$resultDir) {
    if (-not $jmxPath) { return $null }
    $norm = $jmxPath.Replace('/', '\')
    if ($norm.StartsWith('\\')) {
        $nm = Get-OriginalJmxFileName $norm
        foreach ($up in @('.', '..', '..\..')) {
            $cand = Join-Path (Join-Path $resultDir $up) $nm
            if (Test-Path -LiteralPath $cand -PathType Leaf) { return (Read-JmxInfo $cand $resultDir) }
        }
        return $null
    }
    return (Read-JmxInfo $jmxPath $resultDir)
}
# 1 つのディレクトリがレポート出力可能かを判定し、出力可能な場合は選択ダイアログ用の情報を返す（不可なら $null）
function Inspect-CandidateDir([string]$dir, [string]$rootDir) {
    $files = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)
    if ($files.Count -eq 0) { return $null }
    $dirNorm = $dir.TrimEnd('\', '/')
    if (-not $dirNorm -or $dirNorm -match '^[A-Za-z]:$') { $dirNorm = $dir }
    $leafName = [System.IO.Path]::GetFileName($dirNorm)
    $inp = @{ Dir = $dirNorm; RunId = '' }
    Select-ResultFiles $files $inp
    if (-not $inp.Jtl -and -not $inp.ApiLog) { return $null }
    $fileByPath = @{}
    foreach ($fi0 in $files) { $fileByPath[$fi0.FullName] = $fi0 }
    $primaryJtl = if ($inp.Jtl) { $fileByPath[$inp.Jtl] } else { $null }
    $apiLog = if ($inp.ApiLog) { $fileByPath[$inp.ApiLog] } else { $null }
    $primarySource = if ($primaryJtl) { $primaryJtl } else { $apiLog }
    $runId = $inp.RunId
    $summary = $inp.Summary; $minutely = $inp.Minutely; $windows = $inp.Windows; $plan = $inp.Plan; $cmds = $inp.Cmds
    $logPath = $inp.Log; $errXml = $inp.ErrXml
    $statsPath = $null
    foreach ($dn in @('report', 'report_all')) {
        $sp = Join-Path (Join-Path $dirNorm $dn) 'statistics.json'
        if (-not $statsPath -and (Test-Path -LiteralPath $sp -PathType Leaf)) { $statsPath = $sp }
    }
    if (-not $statsPath) {
        foreach ($sd in @(Get-ChildItem -LiteralPath $dirNorm -Directory -ErrorAction SilentlyContinue)) {
            if ($sd.Name -like 'report_S*') { continue }
            $sp = Join-Path $sd.FullName 'statistics.json'
            if (Test-Path -LiteralPath $sp -PathType Leaf) { $statsPath = $sp; break }
        }
    }

    # 高速メタデータ読み取り（巨大 JTL / ログは先頭のみ読む）
    $jtlInfo = if ($primaryJtl) { Peek-JtlInfo $primaryJtl.FullName } else { $null }
    $isPerf = [bool](($jtlInfo -and $jtlInfo.HasPerfCols) -or $summary -or $plan -or $windows -or $minutely)
    $planInfo = $null
    if ($plan) { try { $planInfo = Read-PerfPlan $plan } catch { } }
    $logInfo = if ($logPath) { Peek-JMeterLogHead $logPath } else { $null }
    $jmxInfo = if ($logInfo -and $logInfo.JmxPath) { Read-JmxInfoSafe $logInfo.JmxPath $dirNorm } else { $null }
    $statsInfo = $null
    if ($statsPath) { try { $statsInfo = Read-Statistics $statsPath } catch { } }

    $planName = ''
    if ($jmxInfo -and $jmxInfo.Name) { $planName = $jmxInfo.Name.Trim() }
    elseif ($logInfo -and $logInfo.JmxPath) { $planName = [System.IO.Path]::GetFileNameWithoutExtension((Get-OriginalJmxFileName $logInfo.JmxPath)) }

    # 実行日時の推定（JTL 先頭 → perf_windows → jmeter.log → RUN ID/フォルダ名 → ファイル更新日時）
    $execTime = $null
    if ($jtlInfo -and $jtlInfo.StartTime) { $execTime = $jtlInfo.StartTime }
    if ($null -eq $execTime -and $windows) { $execTime = Peek-PerfWindowsStart $windows }
    if ($null -eq $execTime -and $logInfo -and $logInfo.StartTime) { $execTime = $logInfo.StartTime }
    if ($null -eq $execTime) { $execTime = Try-ParseRunTimestamp $runId }
    if ($null -eq $execTime) { $execTime = Try-ParseRunTimestamp $leafName }
    if ($null -eq $execTime) { $execTime = $primarySource.LastWriteTime }

    # ルートからの相対パスと親コンテキスト
    $rootNorm = $rootDir.TrimEnd('\', '/')
    if (-not $rootNorm -or $rootNorm -match '^[A-Za-z]:$') { $rootNorm = $rootDir }
    $rootLabel = [System.IO.Path]::GetFileName($rootNorm)
    if (-not $rootLabel) { $rootLabel = $rootNorm }
    $relPath = ''
    $relDisplay = '(' + $rootLabel + ' 直下)'
    $parentCtx = ''
    if (-not $dirNorm.Equals($rootNorm, [System.StringComparison]::OrdinalIgnoreCase)) {
        $sep = [System.IO.Path]::DirectorySeparatorChar
        if ($dirNorm.StartsWith($rootNorm + $sep, [System.StringComparison]::OrdinalIgnoreCase)) {
            $relPath = $dirNorm.Substring($rootNorm.Length + 1).Replace('/', '\')
        } else {
            $relPath = $leafName
        }
        $relDisplay = $relPath
        $segs = $relPath.Split('\')
        if ($segs.Length -ge 2) {
            $meaningful = New-Object System.Collections.Generic.List[string]
            for ($k = 0; $k -lt $segs.Length - 1; $k++) {
                $sg = $segs[$k]
                if ($sg -ieq 'results' -or $sg -ieq 'result') { continue }
                $meaningful.Add($sg)
            }
            if ($meaningful.Count -gt 0) { $parentCtx = ($meaningful -join ' / ') }
        }
    }

    # わかりやすい選択名の組み立て
    $structTag = if ($isPerf) { '[perf]' } else { '[standard]' }
    $nameParts = New-Object System.Collections.Generic.List[string]
    if (-not $relPath) {
        $nameParts.Add($relDisplay)
    } elseif ($parentCtx) {
        $nameParts.Add($parentCtx)
    }
    $patText = if ($planInfo -and $planInfo.Pattern) { $planInfo.Pattern.Trim() } else { '' }
    $testPart = ''
    if ($isPerf) {
        $core = New-Object System.Collections.Generic.List[string]
        if ($planName -and -not $runId.Equals($planName, [System.StringComparison]::OrdinalIgnoreCase) -and -not $runId.StartsWith($planName + '_', [System.StringComparison]::OrdinalIgnoreCase)) {
            $core.Add($planName)
        }
        if ($patText) { $core.Add($patText) }
        if ($core.Count -gt 0) {
            $testPart = ($core -join ' / ') + ' [' + $runId + ']'
        } else {
            $testPart = $runId
        }
    } else {
        if ($planName -and -not $runId.Equals($planName, [System.StringComparison]::OrdinalIgnoreCase) -and -not $runId.StartsWith($planName, [System.StringComparison]::OrdinalIgnoreCase)) {
            $testPart = $planName + ' [' + $runId + ']'
        } else {
            $testPart = $runId
        }
    }
    if (-not $primaryJtl -and $apiLog) { $testPart += ' (api_result.log のみ)' }
    if ($testPart) { $nameParts.Add($testPart) }
    $displayName = $structTag + ' ' + ($nameParts -join ' / ')

    # データ概要・検出ファイル一覧
    $sampleCount = $null
    $errorCount = $null
    $sizeText = Format-ByteSize ([long]$primarySource.Length)
    if ($statsInfo -and $statsInfo.ContainsKey('Total')) {
        $sampleCount = [long]$statsInfo['Total'].N
        $errorCount = [long]$statsInfo['Total'].Err
        $dataSummary = $sizeText + ' (' + (N0 $sampleCount) + ' 件 / エラー ' + (N0 $errorCount) + ')'
    } elseif (-not $primaryJtl) {
        $dataSummary = $sizeText + ' (結果ログのみ)'
    } else {
        $dataSummary = $sizeText + ' (JTL)'
    }
    $detected = New-Object System.Collections.Generic.List[string]
    if ($primaryJtl) { $detected.Add('JTL: ' + $primaryJtl.Name + ' (' + $sizeText + ')') }
    if ($apiLog) { $detected.Add('結果ログ: api_result.log') }
    if ($logPath) { $detected.Add('JMeterログ: ' + [System.IO.Path]::GetFileName($logPath)) }
    if ($statsPath) { $detected.Add('HTML統計: ' + [System.IO.Path]::GetFileName([System.IO.Path]::GetDirectoryName($statsPath)) + '\statistics.json') }
    if ($errXml) { $detected.Add('エラー詳細: error_detail.xml') }
    if ($summary) { $detected.Add('集計CSV') }
    if ($windows) { $detected.Add('区間時刻表') }
    if ($plan) { $detected.Add('実行計画') }
    if ($minutely) { $detected.Add('1分値CSV') }
    if ($cmds) { $detected.Add('区間別レポートコマンド') }

    return @{
        Dir               = $dirNorm
        RelPath           = $relPath
        RelDisplay        = $relDisplay
        RunId             = $runId
        IsPerf            = $isPerf
        StructLabel       = if ($isPerf) { 'perf' } else { 'standard' }
        StructDetail      = if ($isPerf) { 'perf 構成（性能・キャパシティ試験）' } else { 'standard 構成（API テスト）' }
        PlanName          = $planName
        Pattern           = $patText
        Factors           = if ($planInfo) { $planInfo.Factors } else { '' }
        TotalSec          = if ($planInfo) { $planInfo.TotalSec } else { $null }
        Host              = if ($logInfo) { $logInfo.Host } else { '' }
        SourcePath        = $primarySource.FullName
        SourceName        = $primarySource.Name
        SourceSize        = [long]$primarySource.Length
        IsApiLogOnly      = (-not [bool]$primaryJtl)
        SampleCount       = $sampleCount
        ErrorCount        = $errorCount
        ExecTime          = $execTime
        ExecTimeText      = $execTime.ToString('yyyy/MM/dd HH:mm:ss', $script:Inv)
        DataSummary       = $dataSummary
        DetectedFiles     = ($detected -join ' / ')
        DisplayName       = $displayName
        SuggestedBaseName = ''
    }
}
# 本体と出力項目一覧が互いを上書きしないように、拡張子を除いた名前を常にペアで確保する。
function Get-UniqueReportBaseName($used, [string]$base, [int]$maxLength = 0) {
    $name = $base
    $seq = 2
    while ($used.Contains($name) -or $used.Contains($name + '_Items')) {
        $suffix = '_' + $seq
        $head = $base
        if ($maxLength -gt 0 -and $head.Length + $suffix.Length -gt $maxLength) {
            $head = $head.Substring(0, $maxLength - $suffix.Length).TrimEnd('_')
        }
        $name = $head + $suffix
        $seq++
    }
    [void]$used.Add($name)
    [void]$used.Add($name + '_Items')
    return $name
}
# 指定フォルダ配下を再帰的に走査し、レポート出力可能なディレクトリの一覧を返す（新しい順）
function Get-ReportCandidates([string]$rootDir) {
    $list = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrWhiteSpace($rootDir)) { return , $list }
    $trimmed = $rootDir.Trim().TrimEnd('"')
    $fullRoot = FullPath $trimmed
    if (-not (Test-Path -LiteralPath $fullRoot -PathType Container)) { return , $list }
    $fullRoot = $fullRoot.TrimEnd('\', '/')
    if (-not $fullRoot -or $fullRoot -match '^[A-Za-z]:$') { $fullRoot = (FullPath $trimmed) }

    $queue = New-Object 'System.Collections.Generic.Queue[object]'
    $visited = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    [void]$visited.Add($fullRoot)
    $queue.Enqueue(@($fullRoot, 0))
    while ($queue.Count -gt 0) {
        $cur = $queue.Dequeue()
        $d = [string]$cur[0]
        $depth = [int]$cur[1]
        $cand = Inspect-CandidateDir $d $fullRoot
        if ($null -ne $cand) { $list.Add($cand) }
        if ($depth -ge 25) { continue }
        # JMeter の HTML ダッシュボードフォルダ内の静的アセット（content / sbadmin2*）は走査を省く
        $isHtmlReportDir = (Test-Path -LiteralPath (Join-Path $d 'statistics.json') -PathType Leaf) -and
                           (Test-Path -LiteralPath (Join-Path $d 'index.html') -PathType Leaf)
        $subDirs = @()
        try { $subDirs = [System.IO.Directory]::GetDirectories($d) } catch { continue }
        [Array]::Sort($subDirs, [System.StringComparer]::OrdinalIgnoreCase)
        foreach ($sd in $subDirs) {
            $name = [System.IO.Path]::GetFileName($sd)
            if ($name -ieq '.git') { continue }
            if ($isHtmlReportDir -and ($name -ieq 'content' -or $name -like 'sbadmin2*')) { continue }
            $sdNorm = $sd.TrimEnd('\', '/')
            if ($visited.Add($sdNorm)) { $queue.Enqueue(@($sdNorm, ($depth + 1))) }
        }
    }

    # 新しい実行日時を先頭に並べる（同時刻は相対パス昇順）
    $sorted = @($list | Sort-Object @{ Expression = { $_.ExecTime }; Descending = $true }, @{ Expression = { $_.RelPath }; Descending = $false })
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($item in $sorted) { $out.Add($item) }

    # 選択名の重複があれば相対パスを添えて一意にする
    $dispCounts = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($c in $out) {
        if ($dispCounts.ContainsKey($c.DisplayName)) { $dispCounts[$c.DisplayName]++ } else { $dispCounts[$c.DisplayName] = 1 }
    }
    foreach ($c in $out) {
        if ($dispCounts[$c.DisplayName] -gt 1) {
            $c.DisplayName = $c.DisplayName + ' (' + $c.RelDisplay + ')'
        }
    }

    # 出力先（output\）での衝突を防ぐため、候補全体で一意な既定ファイル名（拡張子なし）を決める
    $simpleNames = New-Object System.Collections.Generic.List[string]
    $simpleCounts = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($c in $out) {
        $safeRun = [regex]::Replace([string]$c.RunId, '[\\/:*?"<>|\s]+', '_').Trim('_')
        if (-not $safeRun) { $safeRun = 'report' }
        $sn = 'JMeter_Report_' + $safeRun
        $simpleNames.Add($sn)
        if ($simpleCounts.ContainsKey($sn)) { $simpleCounts[$sn]++ } else { $simpleCounts[$sn] = 1 }
    }
    $usedNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    for ($i = 0; $i -lt $out.Count; $i++) {
        $c = $out[$i]
        $base = $simpleNames[$i]
        if ($simpleCounts[$base] -gt 1) {
            $safeRun = [regex]::Replace([string]$c.RunId, '[\\/:*?"<>|\s]+', '_').Trim('_')
            if (-not $safeRun) { $safeRun = 'report' }
            if (-not $c.RelPath) {
                $base = 'JMeter_Report_root_' + $safeRun
            } else {
                $safeRel = [regex]::Replace($c.RelPath, '[\\/:*?"<>|\s]+', '_').Trim('_')
                if ($safeRel.Equals($safeRun, [System.StringComparison]::OrdinalIgnoreCase) -or $safeRel.EndsWith('_' + $safeRun, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $base = 'JMeter_Report_' + $safeRel
                } else {
                    $base = 'JMeter_Report_' + $safeRel + '_' + $safeRun
                }
            }
        }
        if ($base.Length -gt 120) { $base = $base.Substring(0, 120).TrimEnd('_') }
        $c.SuggestedBaseName = Get-UniqueReportBaseName $usedNames $base 120
    }
    return , $out
}
# 選択された候補と出力先（フォルダまたは .xlsx ファイル）から、各レポートの出力先パスを決定する
function Resolve-BatchOutputPaths($selectedCandidates, [string]$outputTarget) {
    $plan = New-Object System.Collections.Generic.List[object]
    $rawTarget = if ($outputTarget) { $outputTarget.Trim() } else { '' }
    $hadTrailingQuote = $rawTarget.EndsWith('"')
    $target = $rawTarget.TrimEnd('"')
    if (-not $target) { $target = Get-DefaultOutputDir }
    $fullTarget = FullPath $target
    $isExistingDir = Test-Path -LiteralPath $fullTarget -PathType Container
    $isExplicitXlsx = (-not $hadTrailingQuote) -and (-not $isExistingDir) -and (-not $target.EndsWith('\')) -and (-not $target.EndsWith('/')) -and
                      ([System.IO.Path]::GetExtension($target).Equals('.xlsx', [System.StringComparison]::OrdinalIgnoreCase))

    $used = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $items = New-Object System.Collections.Generic.List[object]
    if ($null -ne $selectedCandidates) {
        if ($selectedCandidates -is [System.Collections.IDictionary]) {
            $items.Add($selectedCandidates)
        } else {
            foreach ($sc in $selectedCandidates) { if ($null -ne $sc) { $items.Add($sc) } }
        }
    }
    for ($i = 0; $i -lt $items.Count; $i++) {
        $c = $items[$i]
        $base = if ($c.SuggestedBaseName) { $c.SuggestedBaseName } else { 'JMeter_Report_' + ([regex]::Replace([string]$c.RunId, '[\\/:*?"<>|\s]+', '_').Trim('_')) }
        if ($isExplicitXlsx) {
            if ($items.Count -eq 1) {
                $outPath = $fullTarget
            } else {
                $parent = [System.IO.Path]::GetDirectoryName($fullTarget)
                $stem = [System.IO.Path]::GetFileNameWithoutExtension($fullTarget)
                $part = $base -replace '^JMeter_Report_', ''
                if (-not $part) { $part = [string]($i + 1) }
                $outPath = Join-Path $parent ($stem + '_' + $part + '.xlsx')
            }
        } else {
            $outDir = $fullTarget.TrimEnd('\', '/')
            if (-not $outDir -or $outDir -match '^[A-Za-z]:$') { $outDir = $fullTarget }
            $outPath = Join-Path $outDir ($base + '.xlsx')
        }
        $dirName = [System.IO.Path]::GetDirectoryName($outPath)
        $fileStem = [System.IO.Path]::GetFileNameWithoutExtension($outPath)
        $uniqueStem = Get-UniqueReportBaseName $used $fileStem
        $uniquePath = Join-Path $dirName ($uniqueStem + [System.IO.Path]::GetExtension($outPath))
        $itemsPath = Join-Path $dirName ($uniqueStem + '_Items.xlsx')
        $plan.Add(@{ Candidate = $c; OutPath = $uniquePath; ItemsPath = $itemsPath })
    }
    return , $plan
}
# WinForms を遅延読み込みする（GUI 不要な CLI / -Guide / -Help では読み込まない）
function Initialize-WinForms {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    try { [System.Windows.Forms.Application]::EnableVisualStyles() } catch { }
}
# ダイアログ用の配色（レポートと同じ Meiryo UI・モノトーン基調）
function Get-DialogColors {
    return @{
        Text       = [System.Drawing.Color]::FromArgb(0x33, 0x33, 0x33)
        Muted      = [System.Drawing.Color]::FromArgb(0x66, 0x66, 0x66)
        Accent     = [System.Drawing.Color]::FromArgb(0x1A, 0x2B, 0x4C)
        AccentSoft = [System.Drawing.Color]::FromArgb(0xE6, 0xEC, 0xF5)
        Warn       = [System.Drawing.Color]::FromArgb(0x80, 0x00, 0x20)
        White      = [System.Drawing.Color]::White
        Panel      = [System.Drawing.Color]::FromArgb(0xF4, 0xF4, 0xF4)
        AltRow     = [System.Drawing.Color]::FromArgb(0xF8, 0xF8, 0xF8)
        Border     = [System.Drawing.Color]::FromArgb(0xD0, 0xD0, 0xD0)
        Disabled   = [System.Drawing.Color]::FromArgb(0xB8, 0xB8, 0xB8)
    }
}
# フォーカス中の ZIP の詳細プレビュー文字列を作る
function Format-ZipDetail($zipItem, $st) {
    if ($null -eq $zipItem) {
        return '「ZIP 追加...」で各実行サーバの結果 ZIP を 2 つ以上追加するか、「フォルダから読込」で入力フォルダ配下の ZIP を読み込んでください。'
    }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('ZIP ファイル : ' + $zipItem.FileName + '（' + (Format-ByteSize $zipItem.ZipSize) + '）')
    $lines.Add('ファイルパス : ' + $zipItem.ZipPath)
    $meta = New-Object System.Collections.Generic.List[string]
    $meta.Add($zipItem.StructDetail)
    if ($zipItem.Pattern) { $meta.Add('パターン: ' + $zipItem.Pattern) }
    if ($zipItem.Factors) { $meta.Add('負荷倍率: ' + $zipItem.Factors) }
    if ($zipItem.TargetSummary) { $meta.Add('対象: ' + $zipItem.TargetSummary) }
    $lines.Add('構成・内容   : ' + ($meta -join ' ／ '))
    $lines.Add('検出ファイル : ' + $zipItem.DetectedFiles)
    $checkedList = @($st.ZipCandidates | Where-Object { $st.CheckedZips.Contains($_.ZipPath) })
    if ($checkedList.Count -ge 2) {
        $outTarget = if ($st.FixedOutFile) { $st.FixedOutFile } else { $st.Controls.OutputBox.Text.Trim() }
        $customNm = if ($st.Controls.MergedNameBox) { $st.Controls.MergedNameBox.Text.Trim() } else { '' }
        try {
            $resolved = Resolve-MergedOutputPath $checkedList $outTarget $customNm
            $lines.Add('マージ出力予定: ' + $resolved.OutPath + '（＋ ' + [System.IO.Path]::GetFileName($resolved.ItemsPath) + '）')
        } catch { $lines.Add('マージ出力予定: (出力先パスを確認してください)') }
    } else {
        $lines.Add('マージ出力予定: マージ対象の ZIP を 2 つ以上チェックしてください')
    }
    return ($lines -join "`r`n")
}
function Update-ZipDetail($st) {
    $grid = $st.Controls.ZipGrid
    $z = $null
    if ($null -ne $grid.CurrentRow -and $null -ne $grid.CurrentRow.Tag) { $z = $grid.CurrentRow.Tag }
    elseif ($grid.Rows.Count -gt 0 -and $null -ne $grid.Rows[0].Tag) { $z = $grid.Rows[0].Tag }
    $st.Controls.DetailBox.Text = Format-ZipDetail $z $st
}
function Update-ZipSummary($st) {
    $total = $st.ZipCandidates.Count
    $visible = $st.Controls.ZipGrid.Rows.Count
    $checked = $st.CheckedZips.Count
    $txt = 'マージ対象: ' + $checked + ' 件 ／ 一覧: ' + $total + ' 件（2 つ以上選択）'
    if ($visible -ne $total) { $txt += '（表示: ' + $visible + ' 件）' }
    $st.Controls.CountLabel.Text = $txt
    $st.Controls.BadgeLabel.Text = 'ZIP: ' + $total + ' 件'
    $btnOk = $st.Controls.BtnOk
    $canRun = ($checked -ge 2)
    $btnOk.Enabled = $canRun
    $btnOk.BackColor = if ($canRun) { $st.Colors.Accent } else { $st.Colors.Disabled }
    $st.Controls.BtnSelectAll.Enabled = ($visible -gt 0)
    $st.Controls.BtnClearAll.Enabled = ($checked -gt 0)
    $st.Controls.BtnZipRemove.Enabled = ($visible -gt 0)
    $st.Controls.BtnZipClear.Enabled = ($total -gt 0)
}
function Update-ZipGrid($st) {
    $st.Updating = $true
    try {
        $grid = $st.Controls.ZipGrid
        $grid.Rows.Clear()
        $kw = $st.Controls.FilterBox.Text.Trim()
        foreach ($z in $st.ZipCandidates) {
            if ($kw.Length -gt 0) {
                $hay = $z.FileName + ' ' + $z.RunId + ' ' + $z.StructLabel + ' ' + $z.TargetSummary + ' ' + $z.Pattern + ' ' + $z.ExecTimeText + ' ' + $z.ZipPath
                if ($hay.IndexOf($kw, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
            }
            $isChecked = $st.CheckedZips.Contains($z.ZipPath)
            $idx = $grid.Rows.Add(@([bool]$isChecked, [string]$z.FileName, [string]$z.StructLabel, [string]$z.ExecTimeText, [string]$z.TargetSummary, [string]$z.DataSummary, [string]$z.ZipPath))
            $grid.Rows[$idx].Tag = $z
        }
        $emptyLbl = $st.Controls.ZipEmptyLabel
        if ($grid.Rows.Count -eq 0) {
            if ($st.ZipCandidates.Count -eq 0) {
                $emptyLbl.Text = "マージ対象の ZIP ファイルがまだ追加されていません。`r`n`r`n「ZIP 追加...」で各実行サーバの結果 ZIP（2 つ以上）を選択するか、`r`n「フォルダから読込」で入力フォルダ配下の ZIP を自動読み込みしてください。"
            } else {
                $emptyLbl.Text = '絞り込み条件に一致する ZIP ファイルがありません。'
            }
            $emptyLbl.Visible = $true
            $emptyLbl.BringToFront()
        } else {
            $emptyLbl.Visible = $false
            $grid.Rows[0].Selected = $true
            $grid.CurrentCell = $grid.Rows[0].Cells[1]
        }
    } finally {
        $st.Updating = $false
    }
    if ($st.Mode -eq 'MergeZip') { Update-ZipSummary $st; Update-ZipDetail $st }
}
function Add-ZipPathsToDialog($st, [string[]]$paths, [bool]$autoCheck = $true) {
    $existing = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($z in $st.ZipCandidates) { [void]$existing.Add($z.ZipPath) }
    $errors = New-Object System.Collections.Generic.List[string]
    $added = 0
    foreach ($p in $paths) {
        if ([string]::IsNullOrWhiteSpace($p)) { continue }
        $fp = FullPath ($p.Trim().Trim('"'))
        if ($existing.Contains($fp)) { if ($autoCheck) { [void]$st.CheckedZips.Add($fp) }; continue }
        $info = Inspect-ResultZip $fp
        if (-not $info.Valid) { $errors.Add($info.FileName + ': ' + $info.Error); continue }
        $st.ZipCandidates.Add($info)
        [void]$existing.Add($info.ZipPath)
        if ($autoCheck) { [void]$st.CheckedZips.Add($info.ZipPath) }
        $added++
    }
    Update-ZipGrid $st
    return @{ Added = $added; Errors = $errors }
}
function Scan-ZipCandidatesIntoDialog($st, [bool]$replace = $false) {
    $rawInput = $st.Controls.InputBox.Text.Trim().TrimEnd('"')
    if (-not $rawInput) { $rawInput = Get-DefaultInputDir }
    $found = Get-ZipCandidates $rawInput
    if ($replace) {
        $st.ZipCandidates.Clear()
        $st.CheckedZips.Clear()
    }
    $existing = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($z in $st.ZipCandidates) { [void]$existing.Add($z.ZipPath) }
    foreach ($z in $found) {
        if ($existing.Add($z.ZipPath)) {
            $st.ZipCandidates.Add($z)
            [void]$st.CheckedZips.Add($z.ZipPath)
        }
    }
    Update-ZipGrid $st
}
function Set-AllVisibleZipsChecked($st, [bool]$checked) {
    $grid = $st.Controls.ZipGrid
    $st.Updating = $true
    try {
        if ($grid.IsCurrentCellInEditMode) { [void]$grid.EndEdit() }
        foreach ($row in $grid.Rows) {
            $z = $row.Tag
            if ($null -eq $z) { continue }
            $row.Cells[0].Value = $checked
            if ($checked) { [void]$st.CheckedZips.Add($z.ZipPath) } else { [void]$st.CheckedZips.Remove($z.ZipPath) }
        }
        if (-not $checked) { $st.CheckedZips.Clear() }
    } finally {
        $st.Updating = $false
    }
    Update-ZipSummary $st; Update-ZipDetail $st
}
function Toggle-ZipGridRowCheck($st, [int]$rowIndex) {
    $grid = $st.Controls.ZipGrid
    if ($rowIndex -lt 0 -or $rowIndex -ge $grid.Rows.Count) { return }
    $row = $grid.Rows[$rowIndex]
    $z = $row.Tag
    if ($null -eq $z) { return }
    $st.Updating = $true
    try {
        if ($grid.IsCurrentCellInEditMode) { [void]$grid.EndEdit() }
        $next = -not ([bool]$row.Cells[0].Value)
        $row.Cells[0].Value = $next
        if ($next) { [void]$st.CheckedZips.Add($z.ZipPath) } else { [void]$st.CheckedZips.Remove($z.ZipPath) }
    } finally {
        $st.Updating = $false
    }
    Update-ZipSummary $st; Update-ZipDetail $st
}
function Show-ZipFilePicker($ownerForm, [string]$initialDir) {
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    try {
        $dlg.Title = 'マージする JMeter 結果 ZIP ファイルを選択してください（複数選択可）'
        $dlg.Filter = 'ZIP ファイル (*.zip)|*.zip|すべてのファイル (*.*)|*.*'
        $dlg.Multiselect = $true
        if ($initialDir -and (Test-Path -LiteralPath $initialDir -PathType Container)) { $dlg.InitialDirectory = $initialDir }
        elseif (Test-Path -LiteralPath $script:ScriptDir -PathType Container) { $dlg.InitialDirectory = $script:ScriptDir }
        if ($dlg.ShowDialog($ownerForm) -eq [System.Windows.Forms.DialogResult]::OK) { return , @($dlg.FileNames) }
        return , @()
    } catch {
        [void][System.Windows.Forms.MessageBox]::Show($ownerForm, ('ZIP 選択ダイアログを開けませんでした: ' + $_.Exception.Message), 'JMeter レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        return , @()
    } finally {
        $dlg.Dispose()
    }
}
function Set-DialogMode($st, [string]$mode) {
    $st.Mode = $mode
    $isMerge = ($mode -eq 'MergeZip')
    $st.Controls.ZipPanel.Visible = $isMerge
    $st.Controls.Grid.Visible = (-not $isMerge)
    if ($isMerge) {
        $st.Controls.EmptyLabel.Visible = $false
        $st.Controls.ZipPanel.BringToFront()
        $st.Controls.BtnOk.Text = 'マージして出力'
        $st.Controls.SubLabel.Text = '複数サーバの結果 ZIP（2 つ以上）を追加・選択して「マージして出力」を押すと、内容を統合した 1 つのレポートを作成します。'
        if ($st.ZipCandidates.Count -eq 0 -and -not $st.ZipAutoScanned) {
            $st.ZipAutoScanned = $true
            Scan-ZipCandidatesIntoDialog $st $false
        } else {
            Update-ZipGrid $st
        }
    } else {
        $st.Controls.BtnOk.Text = 'レポート出力'
        $st.Controls.SubLabel.Text = 'input フォルダ配下からレポート出力可能なディレクトリを自動認識しました。出力する対象にチェックを入れて「レポート出力」を押してください。'
        Update-CandidateGrid $st
    }
}
# フォーカス中の候補の詳細プレビュー文字列を作る
function Format-CandidateDetail($cand, [string]$outputTarget) {
    if ($null -eq $cand) {
        return '一覧からディレクトリを選択すると、検出したファイルと出力予定のパスが表示されます。'
    }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('選択名       : ' + $cand.DisplayName)
    $lines.Add('対象フォルダ : ' + $cand.Dir)
    $meta = New-Object System.Collections.Generic.List[string]
    $meta.Add($cand.StructDetail)
    if ($cand.Pattern) { $meta.Add('パターン: ' + $cand.Pattern) }
    if ($cand.Factors) { $meta.Add('負荷倍率: ' + $cand.Factors) }
    if ($null -ne $cand.TotalSec) { $meta.Add('総実行時間: ' + (DurJa $cand.TotalSec)) }
    if ($cand.Host) { $meta.Add('接続先: ' + $cand.Host) }
    $lines.Add('構成・内容   : ' + ($meta -join ' ／ '))
    $lines.Add('検出ファイル : ' + $cand.DetectedFiles)
    $outPreview = ''
    try {
        $resolved = Resolve-BatchOutputPaths @($cand) $outputTarget
        if ($resolved.Count -gt 0) { $outPreview = $resolved[0].OutPath + '（＋ ' + [System.IO.Path]::GetFileName($resolved[0].ItemsPath) + '）' }
    } catch { $outPreview = '(出力先パスを確認してください)' }
    $lines.Add('出力予定     : ' + $outPreview)
    return ($lines -join "`r`n")
}
# 詳細パネルを現在のフォーカス行・出力先に合わせて更新する
function Update-CandidateDetail($st) {
    $grid = $st.Controls.Grid
    $cand = $null
    if ($null -ne $grid.CurrentRow -and $null -ne $grid.CurrentRow.Tag) {
        $cand = $grid.CurrentRow.Tag
    } elseif ($grid.Rows.Count -gt 0 -and $null -ne $grid.Rows[0].Tag) {
        $cand = $grid.Rows[0].Tag
    }
    $outTarget = if ($st.FixedOutFile) { $st.FixedOutFile } else { $st.Controls.OutputBox.Text.Trim() }
    $st.Controls.DetailBox.Text = Format-CandidateDetail $cand $outTarget
}
# 選択件数・ボタン有効状態の更新
function Update-SelectionSummary($st) {
    $total = $st.Candidates.Count
    $visible = $st.Controls.Grid.Rows.Count
    $checked = $st.CheckedDirs.Count
    $txt = '選択中: ' + $checked + ' 件 ／ 検出: ' + $total + ' 件'
    if ($visible -ne $total) { $txt += '（表示: ' + $visible + ' 件）' }
    $st.Controls.CountLabel.Text = $txt
    $st.Controls.BadgeLabel.Text = '検出: ' + $total + ' 件'
    $btnOk = $st.Controls.BtnOk
    $canRun = ($checked -gt 0)
    $btnOk.Enabled = $canRun
    $btnOk.BackColor = if ($canRun) { $st.Colors.Accent } else { $st.Colors.Disabled }
    $hasVisible = ($visible -gt 0)
    $st.Controls.BtnSelectAll.Enabled = $hasVisible
    $st.Controls.BtnClearAll.Enabled = ($checked -gt 0)
}
# 絞り込み条件でグリッドを再描画する（チェック状態は $st.CheckedDirs で保持）
function Update-CandidateGrid($st) {
    $st.Updating = $true
    try {
        $grid = $st.Controls.Grid
        $grid.Rows.Clear()
        $kw = $st.Controls.FilterBox.Text.Trim()
        foreach ($c in $st.Candidates) {
            if ($kw.Length -gt 0) {
                $hay = $c.DisplayName + ' ' + $c.RelDisplay + ' ' + $c.RunId + ' ' + $c.StructLabel + ' ' + $c.Pattern + ' ' + $c.PlanName + ' ' + $c.ExecTimeText
                if ($hay.IndexOf($kw, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
            }
            $isChecked = $st.CheckedDirs.Contains($c.Dir)
            $idx = $grid.Rows.Add(@([bool]$isChecked, [string]$c.DisplayName, [string]$c.StructLabel, [string]$c.ExecTimeText, [string]$c.DataSummary, [string]$c.RelDisplay))
            $grid.Rows[$idx].Tag = $c
        }
        $emptyLbl = $st.Controls.EmptyLabel
        if ($grid.Rows.Count -eq 0) {
            $inDir = $st.InputDir
            if ($st.Candidates.Count -eq 0) {
                if (-not (Test-Path -LiteralPath $inDir -PathType Container)) {
                    $emptyLbl.Text = "入力フォルダが見つかりません:`r`n" + $inDir + "`r`n`r`ninput フォルダを作成して結果フォルダを配置後に「再読込」するか、「参照...」でフォルダを指定してください。"
                } else {
                    $emptyLbl.Text = "レポート出力可能なディレクトリが見つかりませんでした。`r`n対象フォルダ: " + $inDir + "`r`n`r`n（*.jtl / JTL 形式の *.csv / api_result.log を含むフォルダを自動認識します）`r`n結果フォルダを配置後に「再読込」するか、「参照...」で別のフォルダを選択してください。"
                }
            } else {
                $emptyLbl.Text = '絞り込み条件に一致するディレクトリがありません。'
            }
            $emptyLbl.Visible = $true
            $emptyLbl.BringToFront()
        } else {
            $emptyLbl.Visible = $false
            $grid.Rows[0].Selected = $true
            $grid.CurrentCell = $grid.Rows[0].Cells[1]
        }
    } finally {
        $st.Updating = $false
    }
    Update-SelectionSummary $st
    Update-CandidateDetail $st
}
# 入力フォルダを再スキャンして候補一覧を更新する
function Reload-CandidateDialog($st, [bool]$resetSelection = $false) {
    $rawInput = $st.Controls.InputBox.Text.Trim().TrimEnd('"')
    if (-not $rawInput) { $rawInput = Get-DefaultInputDir }
    try {
        $resolvedInput = FullPath $rawInput
    } catch {
        $st.InputDir = $rawInput
        $st.Candidates = New-Object System.Collections.Generic.List[object]
        $st.CheckedDirs.Clear()
        Update-CandidateGrid $st
        return
    }
    $dirChanged = (-not $resolvedInput.Equals([string]$st.InputDir, [System.StringComparison]::OrdinalIgnoreCase))
    $st.InputDir = $resolvedInput
    $st.Controls.InputBox.Text = $resolvedInput
    $rootDisp = [System.IO.Path]::GetFileName($resolvedInput.TrimEnd('\', '/'))
    if (-not $rootDisp) { $rootDisp = $resolvedInput }
    $st.Controls.Grid.Columns['ColRel'].HeaderText = 'フォルダ（' + $rootDisp + ' 配下）'
    $st.Candidates = Get-ReportCandidates $resolvedInput

    $validDirs = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($c in $st.Candidates) { [void]$validDirs.Add($c.Dir) }
    if ($resetSelection -or $dirChanged) {
        $st.CheckedDirs.Clear()
    } else {
        $keep = New-Object System.Collections.Generic.List[string]
        foreach ($d in $st.CheckedDirs) { if ($validDirs.Contains($d)) { $keep.Add($d) } }
        $st.CheckedDirs.Clear()
        foreach ($d in $keep) { [void]$st.CheckedDirs.Add($d) }
    }
    # 初期状態では最も新しい 1 件を自動選択しておく（すぐ Enter / 出力できる）
    if ($st.CheckedDirs.Count -eq 0 -and $st.Candidates.Count -gt 0) {
        [void]$st.CheckedDirs.Add($st.Candidates[0].Dir)
    }
    Update-CandidateGrid $st
}
# 表示中の行を一括で選択 / 解除する
function Set-AllVisibleChecked($st, [bool]$checked) {
    $grid = $st.Controls.Grid
    $st.Updating = $true
    try {
        if ($grid.IsCurrentCellInEditMode) { [void]$grid.EndEdit() }
        foreach ($row in $grid.Rows) {
            $c = $row.Tag
            if ($null -eq $c) { continue }
            $row.Cells[0].Value = $checked
            if ($checked) { [void]$st.CheckedDirs.Add($c.Dir) } else { [void]$st.CheckedDirs.Remove($c.Dir) }
        }
        if (-not $checked) { $st.CheckedDirs.Clear() }
    } finally {
        $st.Updating = $false
    }
    Update-SelectionSummary $st
}
# 指定行のチェック状態を反転する
function Toggle-GridRowCheck($st, [int]$rowIndex) {
    $grid = $st.Controls.Grid
    if ($rowIndex -lt 0 -or $rowIndex -ge $grid.Rows.Count) { return }
    $row = $grid.Rows[$rowIndex]
    $c = $row.Tag
    if ($null -eq $c) { return }
    $st.Updating = $true
    try {
        if ($grid.IsCurrentCellInEditMode) { [void]$grid.EndEdit() }
        $next = -not ([bool]$row.Cells[0].Value)
        $row.Cells[0].Value = $next
        if ($next) { [void]$st.CheckedDirs.Add($c.Dir) } else { [void]$st.CheckedDirs.Remove($c.Dir) }
    } finally {
        $st.Updating = $false
    }
    Update-SelectionSummary $st
}
# WinForms のフォルダ選択ダイアログを開く（STA 以外でも安全に例外処理）
function Show-FolderPicker($ownerForm, [string]$description, [string]$initialPath, [bool]$allowNew = $false) {
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    try {
        $dlg.Description = $description
        $dlg.ShowNewFolderButton = $allowNew
        if ($initialPath -and (Test-Path -LiteralPath $initialPath -PathType Container)) {
            $dlg.SelectedPath = $initialPath
        } elseif (Test-Path -LiteralPath $script:ScriptDir -PathType Container) {
            $dlg.SelectedPath = $script:ScriptDir
        }
        if ($dlg.ShowDialog($ownerForm) -eq [System.Windows.Forms.DialogResult]::OK) {
            return $dlg.SelectedPath
        }
        return $null
    } catch {
        [void][System.Windows.Forms.MessageBox]::Show($ownerForm, ('フォルダ選択ダイアログを開けませんでした: ' + $_.Exception.Message), 'JMeter レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        return $null
    } finally {
        $dlg.Dispose()
    }
}
# 選択ダイアログを構築する（純粋な PowerShell + WinForms。テストからも検証可能）
function New-CandidateDialog([string]$initialInputDir, [string]$initialOutputDir, [string]$fixedOutFile = '') {
    Initialize-WinForms
    $C = Get-DialogColors
    $fonts = @{
        Base   = New-Object System.Drawing.Font($script:FontName, 9.0)
        Bold   = New-Object System.Drawing.Font($script:FontName, 9.0, [System.Drawing.FontStyle]::Bold)
        Title  = New-Object System.Drawing.Font($script:FontName, 12.5, [System.Drawing.FontStyle]::Bold)
        Small  = New-Object System.Drawing.Font($script:FontName, 8.5)
        Empty  = New-Object System.Drawing.Font($script:FontName, 9.5)
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'JMeter レポート出力対象の選択'
    $form.Size = New-Object System.Drawing.Size(1060, 710)
    $form.MinimumSize = New-Object System.Drawing.Size(820, 560)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $form.Font = $fonts.Base
    $form.BackColor = $C.White
    $form.ForeColor = $C.Text

    # ---- ヘッダパネル
    $hdrPanel = New-Object System.Windows.Forms.Panel
    $hdrPanel.Dock = [System.Windows.Forms.DockStyle]::Top
    $hdrPanel.Height = 64
    $hdrPanel.BackColor = $C.Accent
    $hdrPanel.Padding = New-Object System.Windows.Forms.Padding(16, 10, 16, 8)

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = 'JMeter 性能試験レポート 出力対象の選択'
    $lblTitle.Font = $fonts.Title
    $lblTitle.ForeColor = $C.White
    $lblTitle.AutoSize = $true
    $lblTitle.Location = New-Object System.Drawing.Point(16, 10)
    [void]$hdrPanel.Controls.Add($lblTitle)

    $lblSub = New-Object System.Windows.Forms.Label
    $lblSub.Text = 'input フォルダ配下からレポート出力可能なディレクトリを自動認識しました。出力する対象にチェックを入れて「レポート出力」を押してください。'
    $lblSub.Font = $fonts.Small
    $lblSub.ForeColor = [System.Drawing.Color]::FromArgb(0xDC, 0xE3, 0xEE)
    $lblSub.AutoSize = $true
    $lblSub.Location = New-Object System.Drawing.Point(18, 38)
    [void]$hdrPanel.Controls.Add($lblSub)

    # ---- 出力モード切替バー（通常出力 ／ 複数 ZIP マージ出力）
    $modePanel = New-Object System.Windows.Forms.Panel
    $modePanel.Dock = [System.Windows.Forms.DockStyle]::Top
    $modePanel.Height = 36
    $modePanel.BackColor = $C.White
    $modePanel.Padding = New-Object System.Windows.Forms.Padding(14, 6, 14, 4)
    $modeFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $modeFlow.Dock = [System.Windows.Forms.DockStyle]::Fill
    $modeFlow.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $modeFlow.WrapContents = $false
    $lblMode = New-Object System.Windows.Forms.Label
    $lblMode.Text = '出力モード:'
    $lblMode.Font = $fonts.Bold
    $lblMode.AutoSize = $true
    $lblMode.Margin = New-Object System.Windows.Forms.Padding(0, 4, 12, 0)
    [void]$modeFlow.Controls.Add($lblMode)
    $rbNormal = New-Object System.Windows.Forms.RadioButton
    $rbNormal.Text = '通常出力（結果フォルダ）'
    $rbNormal.Font = $fonts.Bold
    $rbNormal.AutoSize = $true
    $rbNormal.Checked = $true
    $rbNormal.Margin = New-Object System.Windows.Forms.Padding(0, 2, 20, 0)
    [void]$modeFlow.Controls.Add($rbNormal)
    $rbMergeZip = New-Object System.Windows.Forms.RadioButton
    $rbMergeZip.Text = '複数 ZIP マージ出力（分散実行結果の統合）'
    $rbMergeZip.Font = $fonts.Bold
    $rbMergeZip.AutoSize = $true
    $rbMergeZip.Checked = $false
    $rbMergeZip.Margin = New-Object System.Windows.Forms.Padding(0, 2, 0, 0)
    [void]$modeFlow.Controls.Add($rbMergeZip)
    [void]$modePanel.Controls.Add($modeFlow)

    # ---- パス・絞り込みパネル
    $cfgPanel = New-Object System.Windows.Forms.TableLayoutPanel
    $cfgPanel.Dock = [System.Windows.Forms.DockStyle]::Top
    $cfgPanel.Height = 108
    $cfgPanel.BackColor = $C.Panel
    $cfgPanel.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 8)
    $cfgPanel.ColumnCount = 4
    $cfgPanel.RowCount = 3
    [void]$cfgPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 112)))
    [void]$cfgPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$cfgPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 86)))
    [void]$cfgPanel.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 96)))
    for ($r = 0; $r -lt 3; $r++) { [void]$cfgPanel.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 30))) }

    $lblIn = New-Object System.Windows.Forms.Label
    $lblIn.Text = '入力フォルダ:'
    $lblIn.Font = $fonts.Bold
    $lblIn.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblIn.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$cfgPanel.Controls.Add($lblIn, 0, 0)

    $txtIn = New-Object System.Windows.Forms.TextBox
    $txtIn.Dock = [System.Windows.Forms.DockStyle]::Fill
    $txtIn.Text = $initialInputDir
    $txtIn.Margin = New-Object System.Windows.Forms.Padding(2, 3, 4, 2)
    [void]$cfgPanel.Controls.Add($txtIn, 1, 0)

    $btnInBrowse = New-Object System.Windows.Forms.Button
    $btnInBrowse.Text = '参照...'
    $btnInBrowse.Dock = [System.Windows.Forms.DockStyle]::Fill
    $btnInBrowse.Margin = New-Object System.Windows.Forms.Padding(2, 2, 2, 2)
    $btnInBrowse.BackColor = $C.White
    $btnInBrowse.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$cfgPanel.Controls.Add($btnInBrowse, 2, 0)

    $btnReload = New-Object System.Windows.Forms.Button
    $btnReload.Text = '再読込'
    $btnReload.Dock = [System.Windows.Forms.DockStyle]::Fill
    $btnReload.Margin = New-Object System.Windows.Forms.Padding(2, 2, 2, 2)
    $btnReload.BackColor = $C.White
    $btnReload.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$cfgPanel.Controls.Add($btnReload, 3, 0)

    $lblOut = New-Object System.Windows.Forms.Label
    $lblOut.Text = if ($fixedOutFile) { '出力先ファイル:' } else { '出力フォルダ:' }
    $lblOut.Font = $fonts.Bold
    $lblOut.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblOut.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$cfgPanel.Controls.Add($lblOut, 0, 1)

    $txtOut = New-Object System.Windows.Forms.TextBox
    $txtOut.Dock = [System.Windows.Forms.DockStyle]::Fill
    $txtOut.Text = if ($fixedOutFile) { $fixedOutFile } else { $initialOutputDir }
    $txtOut.ReadOnly = [bool]$fixedOutFile
    $txtOut.Margin = New-Object System.Windows.Forms.Padding(2, 3, 4, 2)
    [void]$cfgPanel.Controls.Add($txtOut, 1, 1)

    $btnOutBrowse = New-Object System.Windows.Forms.Button
    $btnOutBrowse.Text = '参照...'
    $btnOutBrowse.Dock = [System.Windows.Forms.DockStyle]::Fill
    $btnOutBrowse.Margin = New-Object System.Windows.Forms.Padding(2, 2, 2, 2)
    $btnOutBrowse.Enabled = (-not [bool]$fixedOutFile)
    $btnOutBrowse.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$cfgPanel.Controls.Add($btnOutBrowse, 2, 1)

    $lblBadge = New-Object System.Windows.Forms.Label
    $lblBadge.Text = '検出: 0 件'
    $lblBadge.Font = $fonts.Bold
    $lblBadge.ForeColor = $C.Accent
    $lblBadge.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblBadge.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$cfgPanel.Controls.Add($lblBadge, 3, 1)

    $lblFilter = New-Object System.Windows.Forms.Label
    $lblFilter.Text = '絞り込み:'
    $lblFilter.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblFilter.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$cfgPanel.Controls.Add($lblFilter, 0, 2)

    $txtFilter = New-Object System.Windows.Forms.TextBox
    $txtFilter.Dock = [System.Windows.Forms.DockStyle]::Fill
    $txtFilter.Margin = New-Object System.Windows.Forms.Padding(2, 3, 4, 2)
    [void]$cfgPanel.Controls.Add($txtFilter, 1, 2)

    $btnFilterClear = New-Object System.Windows.Forms.Button
    $btnFilterClear.Text = 'クリア'
    $btnFilterClear.Dock = [System.Windows.Forms.DockStyle]::Fill
    $btnFilterClear.Margin = New-Object System.Windows.Forms.Padding(2, 2, 2, 2)
    $btnFilterClear.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$cfgPanel.Controls.Add($btnFilterClear, 2, 2)

    $lblHint = New-Object System.Windows.Forms.Label
    $lblHint.Text = 'Space: 切替'
    $lblHint.Font = $fonts.Small
    $lblHint.ForeColor = $C.Muted
    $lblHint.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblHint.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$cfgPanel.Controls.Add($lblHint, 3, 2)

    # ---- メイン一覧（DataGridView）
    $gridHost = New-Object System.Windows.Forms.Panel
    $gridHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $gridHost.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 6)
    $gridHost.BackColor = $C.White

    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Dock = [System.Windows.Forms.DockStyle]::Fill
    $grid.BackgroundColor = $C.White
    $grid.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $grid.GridColor = $C.Border
    $grid.AllowUserToAddRows = $false
    $grid.AllowUserToDeleteRows = $false
    $grid.AllowUserToResizeRows = $false
    $grid.AllowUserToOrderColumns = $false
    $grid.RowHeadersVisible = $false
    $grid.MultiSelect = $false
    $grid.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $grid.EditMode = [System.Windows.Forms.DataGridViewEditMode]::EditOnEnter
    $grid.EnableHeadersVisualStyles = $false
    $grid.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $grid.ColumnHeadersHeight = 30
    $grid.RowTemplate.Height = 28

    $grid.ColumnHeadersDefaultCellStyle.BackColor = $C.Accent
    $grid.ColumnHeadersDefaultCellStyle.ForeColor = $C.White
    $grid.ColumnHeadersDefaultCellStyle.Font = $fonts.Bold
    $grid.ColumnHeadersDefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleLeft
    $grid.DefaultCellStyle.BackColor = $C.White
    $grid.DefaultCellStyle.ForeColor = $C.Text
    $grid.DefaultCellStyle.SelectionBackColor = $C.AccentSoft
    $grid.DefaultCellStyle.SelectionForeColor = $C.Text
    $grid.AlternatingRowsDefaultCellStyle.BackColor = $C.AltRow

    $colChk = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
    $colChk.Name = 'ColCheck'
    $colChk.HeaderText = '選択'
    $colChk.Width = 48
    $colChk.MinimumWidth = 44
    $colChk.Resizable = [System.Windows.Forms.DataGridViewTriState]::False
    $colChk.ReadOnly = $false
    $colChk.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
    $colChk.HeaderCell.Style.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter
    [void]$grid.Columns.Add($colChk)

    $colName = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colName.Name = 'ColName'
    $colName.HeaderText = '選択名'
    $colName.ReadOnly = $true
    $colName.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
    $colName.FillWeight = 46
    $colName.MinimumWidth = 220
    [void]$grid.Columns.Add($colName)

    $colType = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colType.Name = 'ColType'
    $colType.HeaderText = '構成'
    $colType.ReadOnly = $true
    $colType.Width = 80
    $colType.MinimumWidth = 72
    $colType.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter
    $colType.HeaderCell.Style.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter
    [void]$grid.Columns.Add($colType)

    $colTime = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colTime.Name = 'ColTime'
    $colTime.HeaderText = '実行日時'
    $colTime.ReadOnly = $true
    $colTime.Width = 148
    $colTime.MinimumWidth = 136
    [void]$grid.Columns.Add($colTime)

    $colData = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colData.Name = 'ColData'
    $colData.HeaderText = 'データ概要'
    $colData.ReadOnly = $true
    $colData.Width = 180
    $colData.MinimumWidth = 140
    [void]$grid.Columns.Add($colData)

    $colRel = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colRel.Name = 'ColRel'
    $colRel.HeaderText = 'フォルダ（input 配下）'
    $colRel.ReadOnly = $true
    $colRel.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
    $colRel.FillWeight = 26
    $colRel.MinimumWidth = 140
    [void]$grid.Columns.Add($colRel)

    $lblEmpty = New-Object System.Windows.Forms.Label
    $lblEmpty.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblEmpty.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblEmpty.Font = $fonts.Empty
    $lblEmpty.ForeColor = $C.Muted
    $lblEmpty.BackColor = $C.White
    $lblEmpty.Visible = $false
    # ---- 複数 ZIP マージ用パネル（モード切替時に表示）
    $zipPanel = New-Object System.Windows.Forms.Panel
    $zipPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $zipPanel.BackColor = $C.White
    $zipPanel.Visible = $false
    $zipBar = New-Object System.Windows.Forms.FlowLayoutPanel
    $zipBar.Dock = [System.Windows.Forms.DockStyle]::Top
    $zipBar.Height = 36
    $zipBar.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $zipBar.WrapContents = $false
    $zipBar.Padding = New-Object System.Windows.Forms.Padding(0, 2, 0, 4)
    $btnZipAdd = New-Object System.Windows.Forms.Button
    $btnZipAdd.Text = 'ZIP 追加...'
    $btnZipAdd.Size = New-Object System.Drawing.Size(96, 28)
    $btnZipAdd.Margin = New-Object System.Windows.Forms.Padding(0, 0, 6, 0)
    $btnZipAdd.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$zipBar.Controls.Add($btnZipAdd)
    $btnZipScan = New-Object System.Windows.Forms.Button
    $btnZipScan.Text = 'フォルダから読込'
    $btnZipScan.Size = New-Object System.Drawing.Size(116, 28)
    $btnZipScan.Margin = New-Object System.Windows.Forms.Padding(0, 0, 6, 0)
    $btnZipScan.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$zipBar.Controls.Add($btnZipScan)
    $btnZipRemove = New-Object System.Windows.Forms.Button
    $btnZipRemove.Text = '選択行を削除'
    $btnZipRemove.Size = New-Object System.Drawing.Size(96, 28)
    $btnZipRemove.Margin = New-Object System.Windows.Forms.Padding(0, 0, 6, 0)
    $btnZipRemove.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$zipBar.Controls.Add($btnZipRemove)
    $btnZipClear = New-Object System.Windows.Forms.Button
    $btnZipClear.Text = '一覧クリア'
    $btnZipClear.Size = New-Object System.Drawing.Size(84, 28)
    $btnZipClear.Margin = New-Object System.Windows.Forms.Padding(0, 0, 14, 0)
    $btnZipClear.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$zipBar.Controls.Add($btnZipClear)
    $lblMergedName = New-Object System.Windows.Forms.Label
    $lblMergedName.Text = '出力ファイル名(空欄=自動):'
    $lblMergedName.AutoSize = $true
    $lblMergedName.Margin = New-Object System.Windows.Forms.Padding(0, 6, 4, 0)
    [void]$zipBar.Controls.Add($lblMergedName)
    $txtMergedName = New-Object System.Windows.Forms.TextBox
    $txtMergedName.Size = New-Object System.Drawing.Size(210, 24)
    $txtMergedName.Margin = New-Object System.Windows.Forms.Padding(0, 3, 0, 0)
    $txtMergedName.Enabled = (-not [bool]$fixedOutFile)
    [void]$zipBar.Controls.Add($txtMergedName)
    $zipGridHost = New-Object System.Windows.Forms.Panel
    $zipGridHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $zipGrid = New-Object System.Windows.Forms.DataGridView
    $zipGrid.Dock = [System.Windows.Forms.DockStyle]::Fill
    $zipGrid.BackgroundColor = $C.White
    $zipGrid.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $zipGrid.GridColor = $C.Border
    $zipGrid.AllowUserToAddRows = $false
    $zipGrid.AllowUserToDeleteRows = $false
    $zipGrid.AllowUserToResizeRows = $false
    $zipGrid.AllowUserToOrderColumns = $false
    $zipGrid.RowHeadersVisible = $false
    $zipGrid.MultiSelect = $false
    $zipGrid.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $zipGrid.EditMode = [System.Windows.Forms.DataGridViewEditMode]::EditOnEnter
    $zipGrid.EnableHeadersVisualStyles = $false
    $zipGrid.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $zipGrid.ColumnHeadersHeight = 30
    $zipGrid.RowTemplate.Height = 28
    $zipGrid.ColumnHeadersDefaultCellStyle.BackColor = $C.Accent
    $zipGrid.ColumnHeadersDefaultCellStyle.ForeColor = $C.White
    $zipGrid.ColumnHeadersDefaultCellStyle.Font = $fonts.Bold
    $zipGrid.ColumnHeadersDefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleLeft
    $zipGrid.DefaultCellStyle.BackColor = $C.White
    $zipGrid.DefaultCellStyle.ForeColor = $C.Text
    $zipGrid.DefaultCellStyle.SelectionBackColor = $C.AccentSoft
    $zipGrid.DefaultCellStyle.SelectionForeColor = $C.Text
    $zipGrid.AlternatingRowsDefaultCellStyle.BackColor = $C.AltRow
    $zChk = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn; $zChk.Name = 'ZColCheck'; $zChk.HeaderText = '選択'; $zChk.Width = 48; $zChk.MinimumWidth = 44; $zChk.Resizable = [System.Windows.Forms.DataGridViewTriState]::False; $zChk.ReadOnly = $false; $zChk.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable; $zChk.HeaderCell.Style.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter; [void]$zipGrid.Columns.Add($zChk)
    $zName = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $zName.Name = 'ZColName'; $zName.HeaderText = 'ZIP ファイル名'; $zName.ReadOnly = $true; $zName.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill; $zName.FillWeight = 30; $zName.MinimumWidth = 170; [void]$zipGrid.Columns.Add($zName)
    $zType = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $zType.Name = 'ZColType'; $zType.HeaderText = '構成'; $zType.ReadOnly = $true; $zType.Width = 88; $zType.MinimumWidth = 72; $zType.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter; $zType.HeaderCell.Style.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter; [void]$zipGrid.Columns.Add($zType)
    $zTime = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $zTime.Name = 'ZColTime'; $zTime.HeaderText = '実行日時'; $zTime.ReadOnly = $true; $zTime.Width = 142; $zTime.MinimumWidth = 130; [void]$zipGrid.Columns.Add($zTime)
    $zTgt = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $zTgt.Name = 'ZColTarget'; $zTgt.HeaderText = '送信対象 / 内容'; $zTgt.ReadOnly = $true; $zTgt.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill; $zTgt.FillWeight = 28; $zTgt.MinimumWidth = 140; [void]$zipGrid.Columns.Add($zTgt)
    $zData = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $zData.Name = 'ZColData'; $zData.HeaderText = 'データ概要'; $zData.ReadOnly = $true; $zData.Width = 155; $zData.MinimumWidth = 120; [void]$zipGrid.Columns.Add($zData)
    $zPath = New-Object System.Windows.Forms.DataGridViewTextBoxColumn; $zPath.Name = 'ZColPath'; $zPath.HeaderText = 'ファイルパス'; $zPath.ReadOnly = $true; $zPath.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill; $zPath.FillWeight = 24; $zPath.MinimumWidth = 120; [void]$zipGrid.Columns.Add($zPath)
    $lblZipEmpty = New-Object System.Windows.Forms.Label
    $lblZipEmpty.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblZipEmpty.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblZipEmpty.Font = $fonts.Empty
    $lblZipEmpty.ForeColor = $C.Muted
    $lblZipEmpty.BackColor = $C.White
    $lblZipEmpty.Visible = $false
    [void]$zipGridHost.Controls.Add($zipGrid)
    [void]$zipGridHost.Controls.Add($lblZipEmpty)
    [void]$zipPanel.Controls.Add($zipGridHost)
    [void]$zipPanel.Controls.Add($zipBar)

    [void]$gridHost.Controls.Add($grid)
    [void]$gridHost.Controls.Add($lblEmpty)
    [void]$gridHost.Controls.Add($zipPanel)

    # ---- 詳細プレビューパネル
    $detPanel = New-Object System.Windows.Forms.Panel
    $detPanel.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $detPanel.Height = 112
    $detPanel.BackColor = $C.Panel
    $detPanel.Padding = New-Object System.Windows.Forms.Padding(14, 8, 14, 6)

    $txtDetail = New-Object System.Windows.Forms.TextBox
    $txtDetail.Dock = [System.Windows.Forms.DockStyle]::Fill
    $txtDetail.Multiline = $true
    $txtDetail.ReadOnly = $true
    $txtDetail.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $txtDetail.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $txtDetail.BackColor = $C.Panel
    $txtDetail.ForeColor = $C.Text
    $txtDetail.Font = $fonts.Small
    $txtDetail.TabStop = $false
    [void]$detPanel.Controls.Add($txtDetail)

    # ---- 下部ボタンバー（DPI 変更・リサイズ時も右寄せが崩れないよう FlowLayoutPanel を使用）
    $btnPanel = New-Object System.Windows.Forms.Panel
    $btnPanel.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $btnPanel.Height = 54
    $btnPanel.BackColor = $C.White
    $btnPanel.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 8)

    $leftFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $leftFlow.Dock = [System.Windows.Forms.DockStyle]::Left
    $leftFlow.AutoSize = $true
    $leftFlow.WrapContents = $false
    $leftFlow.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight

    $btnSelAll = New-Object System.Windows.Forms.Button
    $btnSelAll.Text = 'すべて選択'
    $btnSelAll.Size = New-Object System.Drawing.Size(96, 34)
    $btnSelAll.Margin = New-Object System.Windows.Forms.Padding(0, 1, 8, 0)
    $btnSelAll.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$leftFlow.Controls.Add($btnSelAll)

    $btnClrAll = New-Object System.Windows.Forms.Button
    $btnClrAll.Text = 'すべて解除'
    $btnClrAll.Size = New-Object System.Drawing.Size(96, 34)
    $btnClrAll.Margin = New-Object System.Windows.Forms.Padding(0, 1, 14, 0)
    $btnClrAll.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$leftFlow.Controls.Add($btnClrAll)

    $lblCount = New-Object System.Windows.Forms.Label
    $lblCount.Text = '選択中: 0 件 ／ 検出: 0 件'
    $lblCount.Font = $fonts.Bold
    $lblCount.ForeColor = $C.Text
    $lblCount.AutoSize = $true
    $lblCount.Margin = New-Object System.Windows.Forms.Padding(0, 9, 0, 0)
    [void]$leftFlow.Controls.Add($lblCount)

    $rightFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $rightFlow.Dock = [System.Windows.Forms.DockStyle]::Right
    $rightFlow.AutoSize = $true
    $rightFlow.WrapContents = $false
    $rightFlow.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'キャンセル'
    $btnCancel.Size = New-Object System.Drawing.Size(104, 34)
    $btnCancel.Margin = New-Object System.Windows.Forms.Padding(8, 1, 0, 0)
    $btnCancel.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    [void]$rightFlow.Controls.Add($btnCancel)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = 'レポート出力'
    $btnOk.Font = $fonts.Bold
    $btnOk.ForeColor = $C.White
    $btnOk.BackColor = $C.Accent
    $btnOk.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOk.FlatAppearance.BorderSize = 0
    $btnOk.Size = New-Object System.Drawing.Size(136, 34)
    $btnOk.Margin = New-Object System.Windows.Forms.Padding(0, 1, 0, 0)
    [void]$rightFlow.Controls.Add($btnOk)

    [void]$btnPanel.Controls.Add($leftFlow)
    [void]$btnPanel.Controls.Add($rightFlow)

    # WinForms の Dock 順: Fill → Bottom → Top の順に追加すると期待どおりの領域分割になる
    [void]$form.Controls.Add($gridHost)
    [void]$form.Controls.Add($detPanel)
    [void]$form.Controls.Add($btnPanel)
    [void]$form.Controls.Add($cfgPanel)
    [void]$form.Controls.Add($modePanel)
    [void]$form.Controls.Add($hdrPanel)

    $form.CancelButton = $btnCancel

    $controls = @{
        InputBox       = $txtIn
        OutputBox      = $txtOut
        FilterBox      = $txtFilter
        Grid           = $grid
        EmptyLabel     = $lblEmpty
        DetailBox      = $txtDetail
        CountLabel     = $lblCount
        BadgeLabel     = $lblBadge
        BtnOk          = $btnOk
        BtnCancel      = $btnCancel
        BtnSelectAll   = $btnSelAll
        BtnClearAll    = $btnClrAll
        BtnReload      = $btnReload
        BtnInBrowse    = $btnInBrowse
        BtnOutBrowse   = $btnOutBrowse
        BtnFilterClear = $btnFilterClear
        SubLabel       = $lblSub
        RadioNormal    = $rbNormal
        RadioMergeZip  = $rbMergeZip
        ZipPanel       = $zipPanel
        ZipGrid        = $zipGrid
        ZipEmptyLabel  = $lblZipEmpty
        BtnZipAdd      = $btnZipAdd
        BtnZipScan     = $btnZipScan
        BtnZipRemove   = $btnZipRemove
        BtnZipClear    = $btnZipClear
        MergedNameBox  = $txtMergedName
    }
    $state = @{
        Mode           = 'Normal'
        InputDir       = ''
        OutputTarget   = if ($fixedOutFile) { $fixedOutFile } else { $initialOutputDir }
        FixedOutFile   = $fixedOutFile
        Candidates     = New-Object System.Collections.Generic.List[object]
        CheckedDirs    = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        ZipCandidates  = New-Object System.Collections.Generic.List[object]
        CheckedZips    = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        ZipAutoScanned = $false
        Confirmed      = $false
        Selected       = New-Object System.Collections.Generic.List[object]
        SelectedZips   = New-Object System.Collections.Generic.List[object]
        MergedFileName = ''
        Updating       = $false
        Colors         = $C
        Controls       = $controls
    }
    $form.Tag = $state

    # ---- イベント（すべての状態は Form.Tag 経由で参照し、PS 5.1 のクロージャ依存を避ける）
    $form.Add_Shown({
        $this.TopMost = $true
        $this.Activate()
        $this.TopMost = $false
    })
    $grid.Add_CurrentCellDirtyStateChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($this.IsCurrentCellDirty -and $null -ne $this.CurrentCell -and $this.CurrentCell.ColumnIndex -eq 0) {
            [void]$this.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
        }
    })
    $grid.Add_CellValueChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($_.RowIndex -lt 0 -or $_.ColumnIndex -ne 0) { return }
        $st = $f.Tag
        $row = $this.Rows[$_.RowIndex]
        $c = $row.Tag
        if ($null -eq $c) { return }
        if ([bool]$row.Cells[0].Value) { [void]$st.CheckedDirs.Add($c.Dir) } else { [void]$st.CheckedDirs.Remove($c.Dir) }
        Update-SelectionSummary $st
    })
    $grid.Add_SelectionChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        Update-CandidateDetail $f.Tag
    })
    $grid.Add_CellDoubleClick({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($_.RowIndex -ge 0 -and $_.ColumnIndex -gt 0) {
            Toggle-GridRowCheck $f.Tag $_.RowIndex
        }
    })
    $grid.Add_KeyDown({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Space -and $null -ne $this.CurrentRow) {
            Toggle-GridRowCheck $st $this.CurrentRow.Index
            $_.Handled = $true
            $_.SuppressKeyPress = $true
        } elseif ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter -and $st.Controls.BtnOk.Enabled) {
            $_.Handled = $true
            $_.SuppressKeyPress = $true
            $st.Controls.BtnOk.PerformClick()
        }
    })
    $rbNormal.Add_CheckedChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or -not $this.Checked) { return }
        Set-DialogMode $f.Tag 'Normal'
    })
    $rbMergeZip.Add_CheckedChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or -not $this.Checked) { return }
        Set-DialogMode $f.Tag 'MergeZip'
    })
    $zipGrid.Add_CurrentCellDirtyStateChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($this.IsCurrentCellDirty -and $null -ne $this.CurrentCell -and $this.CurrentCell.ColumnIndex -eq 0) {
            [void]$this.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
        }
    })
    $zipGrid.Add_CellValueChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($_.RowIndex -lt 0 -or $_.ColumnIndex -ne 0) { return }
        $st = $f.Tag
        $row = $this.Rows[$_.RowIndex]
        $z = $row.Tag
        if ($null -eq $z) { return }
        if ([bool]$row.Cells[0].Value) { [void]$st.CheckedZips.Add($z.ZipPath) } else { [void]$st.CheckedZips.Remove($z.ZipPath) }
        Update-ZipSummary $st; Update-ZipDetail $st
    })
    $zipGrid.Add_SelectionChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($f.Tag.Mode -eq 'MergeZip') { Update-ZipDetail $f.Tag }
    })
    $zipGrid.Add_CellDoubleClick({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($_.RowIndex -ge 0 -and $_.ColumnIndex -gt 0) { Toggle-ZipGridRowCheck $f.Tag $_.RowIndex }
    })
    $zipGrid.Add_KeyDown({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Space -and $null -ne $this.CurrentRow) {
            Toggle-ZipGridRowCheck $st $this.CurrentRow.Index
            $_.Handled = $true; $_.SuppressKeyPress = $true
        } elseif ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter -and $st.Controls.BtnOk.Enabled) {
            $_.Handled = $true; $_.SuppressKeyPress = $true
            $st.Controls.BtnOk.PerformClick()
        }
    })
    $btnZipAdd.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        $picked = Show-ZipFilePicker $f $st.Controls.InputBox.Text.Trim()
        if ($picked.Count -gt 0) {
            $res = Add-ZipPathsToDialog $st $picked $true
            if ($res.Errors.Count -gt 0) {
                [void][System.Windows.Forms.MessageBox]::Show($f, ("以下の ZIP は追加できませんでした:`r`n" + ($res.Errors -join "`r`n")), 'JMeter レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            }
        }
    })
    $btnZipScan.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        Scan-ZipCandidatesIntoDialog $f.Tag $false
    })
    $btnZipRemove.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        $zg = $st.Controls.ZipGrid
        if ($null -eq $zg.CurrentRow -or $null -eq $zg.CurrentRow.Tag) { return }
        $target = $zg.CurrentRow.Tag
        [void]$st.CheckedZips.Remove($target.ZipPath)
        for ($i = $st.ZipCandidates.Count - 1; $i -ge 0; $i--) {
            if ($st.ZipCandidates[$i].ZipPath -ieq $target.ZipPath) { $st.ZipCandidates.RemoveAt($i); break }
        }
        Update-ZipGrid $st
    })
    $btnZipClear.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        $st.ZipCandidates.Clear()
        $st.CheckedZips.Clear()
        Update-ZipGrid $st
    })
    $txtMergedName.Add_TextChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($f.Tag.Mode -eq 'MergeZip') { Update-ZipDetail $f.Tag }
    })
    $txtFilter.Add_TextChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($f.Tag.Mode -eq 'MergeZip') { Update-ZipGrid $f.Tag } else { Update-CandidateGrid $f.Tag }
    })
    $txtFilter.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
            $_.SuppressKeyPress = $true
            $f = $this.FindForm()
            if ($null -ne $f -and $null -ne $f.Tag) {
                $targetGrid = if ($f.Tag.Mode -eq 'MergeZip') { $f.Tag.Controls.ZipGrid } else { $f.Tag.Controls.Grid }
                if ($targetGrid.Rows.Count -gt 0) { [void]$targetGrid.Focus() }
            }
        }
    })
    $btnFilterClear.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $f.Tag.Controls.FilterBox.Text = ''
        [void]$f.Tag.Controls.FilterBox.Focus()
    })
    $txtIn.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
            $_.SuppressKeyPress = $true
            $f = $this.FindForm()
            if ($null -ne $f -and $null -ne $f.Tag) {
                if ($f.Tag.Mode -eq 'MergeZip') { Scan-ZipCandidatesIntoDialog $f.Tag $false } else { Reload-CandidateDialog $f.Tag $false }
            }
        }
    })
    $txtOut.Add_TextChanged({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag -or $f.Tag.Updating) { return }
        if ($f.Tag.Mode -eq 'MergeZip') { Update-ZipDetail $f.Tag } else { Update-CandidateDetail $f.Tag }
    })
    $btnReload.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        if ($f.Tag.Mode -eq 'MergeZip') { Scan-ZipCandidatesIntoDialog $f.Tag $false } else { Reload-CandidateDialog $f.Tag $false }
    })
    $btnInBrowse.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        $picked = Show-FolderPicker $f 'JMeter の実行結果が配置されている入力フォルダを選択してください' $st.Controls.InputBox.Text.Trim() $false
        if ($picked) {
            $st.Controls.InputBox.Text = $picked
            if ($st.Mode -eq 'MergeZip') { Scan-ZipCandidatesIntoDialog $st $false } else { Reload-CandidateDialog $st $true }
        }
    })
    $btnOutBrowse.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        $picked = Show-FolderPicker $f 'Excel レポートの出力先フォルダを選択してください' $st.Controls.OutputBox.Text.Trim() $true
        if ($picked) {
            $st.Controls.OutputBox.Text = $picked
            if ($st.Mode -eq 'MergeZip') { Update-ZipDetail $st } else { Update-CandidateDetail $st }
        }
    })
    $btnSelAll.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        if ($f.Tag.Mode -eq 'MergeZip') { Set-AllVisibleZipsChecked $f.Tag $true } else { Set-AllVisibleChecked $f.Tag $true }
    })
    $btnClrAll.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        if ($f.Tag.Mode -eq 'MergeZip') { Set-AllVisibleZipsChecked $f.Tag $false } else { Set-AllVisibleChecked $f.Tag $false }
    })
    $btnCancel.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f) { return }
        $f.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $f.Close()
    })
    $btnOk.Add_Click({
        $f = $this.FindForm()
        if ($null -eq $f -or $null -eq $f.Tag) { return }
        $st = $f.Tag
        $outVal = if ($st.FixedOutFile) { $st.FixedOutFile } else { $st.Controls.OutputBox.Text.Trim() }
        if (-not $outVal) { $outVal = Get-DefaultOutputDir }
        try {
            $fullCheck = FullPath ($outVal.TrimEnd('"'))
            [void][System.IO.Path]::GetFullPath($fullCheck)
        } catch {
            [void][System.Windows.Forms.MessageBox]::Show($f, ('出力先パスが不正です: ' + $outVal), 'JMeter レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }
        if ($st.Mode -eq 'MergeZip') {
            $chosenZ = New-Object System.Collections.Generic.List[object]
            foreach ($z in $st.ZipCandidates) {
                if ($st.CheckedZips.Contains($z.ZipPath)) { $chosenZ.Add($z) }
            }
            if ($chosenZ.Count -lt 2) {
                [void][System.Windows.Forms.MessageBox]::Show($f, 'マージする ZIP ファイルを 2 つ以上選択してください。', 'JMeter レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
                return
            }
            $st.OutputTarget = $outVal
            $st.SelectedZips = $chosenZ
            $st.MergedFileName = $st.Controls.MergedNameBox.Text.Trim()
            $st.Confirmed = $true
            $f.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $f.Close()
            return
        }
        $chosen = New-Object System.Collections.Generic.List[object]
        foreach ($c in $st.Candidates) {
            if ($st.CheckedDirs.Contains($c.Dir)) { $chosen.Add($c) }
        }
        if ($chosen.Count -eq 0) {
            [void][System.Windows.Forms.MessageBox]::Show($f, '出力するディレクトリを 1 つ以上選択してください。', 'JMeter レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
            return
        }
        $st.OutputTarget = $outVal
        $st.Selected = $chosen
        $st.Confirmed = $true
        $f.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $f.Close()
    })

    Reload-CandidateDialog $state $true
    return @{ Form = $form; State = $state; Controls = $controls; Fonts = $fonts }
}
# 選択ダイアログを表示し、選択結果（Cancelled / Selected / OutputTarget / InputDir）を返す
function Show-CandidateDialog([string]$initialInputDir, [string]$initialOutputDir, [string]$fixedOutFile = '') {
    $dlg = New-CandidateDialog $initialInputDir $initialOutputDir $fixedOutFile
    try {
        $dr = $dlg.Form.ShowDialog()
        $hasOk = ($dr -eq [System.Windows.Forms.DialogResult]::OK -and $dlg.State.Confirmed)
        if ($hasOk -and $dlg.State.Mode -eq 'MergeZip' -and $dlg.State.SelectedZips.Count -ge 2) {
            return @{ Cancelled = $false; Mode = 'MergeZip'; Selected = (New-Object System.Collections.Generic.List[object]); SelectedZips = $dlg.State.SelectedZips; MergedFileName = $dlg.State.MergedFileName; OutputTarget = $dlg.State.OutputTarget; InputDir = $dlg.State.InputDir }
        }
        if ($hasOk -and $dlg.State.Selected.Count -gt 0) {
            return @{ Cancelled = $false; Mode = 'Normal'; Selected = $dlg.State.Selected; SelectedZips = (New-Object System.Collections.Generic.List[object]); MergedFileName = ''; OutputTarget = $dlg.State.OutputTarget; InputDir = $dlg.State.InputDir }
        }
        return @{ Cancelled = $true; Mode = $dlg.State.Mode; Selected = (New-Object System.Collections.Generic.List[object]); SelectedZips = (New-Object System.Collections.Generic.List[object]); MergedFileName = ''; OutputTarget = $dlg.State.OutputTarget; InputDir = $dlg.State.InputDir }
    } finally {
        $dlg.Form.Dispose()
        foreach ($fk in $dlg.Fonts.Keys) { $dlg.Fonts[$fk].Dispose() }
    }
}
# 選択された 1 件以上の候補に対してレポートを作成し、結果一覧を返す
function Invoke-ReportBatch($selectedCandidates, [string]$outputTarget) {
    $plan = Resolve-BatchOutputPaths $selectedCandidates $outputTarget
    $okList = New-Object System.Collections.Generic.List[object]
    $ngList = New-Object System.Collections.Generic.List[object]
    $total = $plan.Count
    for ($i = 0; $i -lt $total; $i++) {
        $item = $plan[$i]
        if ($total -gt 1) {
            Write-Host ''
            Write-Info ([string]::Format($script:Inv, '[{0}/{1}] 対象: {2}', ($i + 1), $total, $item.Candidate.DisplayName))
        } else {
            Write-Info ('対象: ' + $item.Candidate.DisplayName)
        }
        try {
            $res = Invoke-Report -TargetInput $item.Candidate.Dir -TargetOut $item.OutPath
            $okList.Add(@{ Candidate = $item.Candidate; Result = $res })
        } catch {
            Write-Host ('[ERROR] ' + $item.Candidate.DisplayName + ': ' + $_.Exception.Message) -ForegroundColor Red
            $ngList.Add(@{ Candidate = $item.Candidate; Error = $_.Exception.Message })
        }
    }
    $outDir = if ($okList.Count -gt 0) { [System.IO.Path]::GetDirectoryName($okList[0].Result.OutPath) } elseif ($plan.Count -gt 0) { [System.IO.Path]::GetDirectoryName($plan[0].OutPath) } else { Get-DefaultOutputDir }
    if ($total -gt 1) {
        Write-Host ''
        Write-Info ('一括出力結果: 成功 ' + $okList.Count + ' 件 / 失敗 ' + $ngList.Count + ' 件（出力先: ' + $outDir + '）')
    }
    return @{ Succeeded = $okList; Failed = $ngList; OutputDir = $outDir }
}
# 対話モード完了後の案内ダイアログを表示する（出力フォルダを開くかも確認）
function Show-CompletionDialog($batch) {
    Initialize-WinForms
    $lines = New-Object System.Collections.Generic.List[string]
    if ($batch.Succeeded.Count -gt 0 -and $batch.Failed.Count -eq 0) {
        $lines.Add('レポートの出力が完了しました（' + $batch.Succeeded.Count + ' 件）。')
    } elseif ($batch.Succeeded.Count -gt 0) {
        $lines.Add('レポートの出力が完了しました（成功 ' + $batch.Succeeded.Count + ' 件 ／ 失敗 ' + $batch.Failed.Count + ' 件）。')
    } else {
        $lines.Add('レポートの出力に失敗しました（' + $batch.Failed.Count + ' 件）。')
    }
    $lines.Add('出力先: ' + $batch.OutputDir)
    $lines.Add('')
    $shown = 0
    foreach ($s in $batch.Succeeded) {
        if ($shown -ge 8) { $lines.Add('…ほか ' + ($batch.Succeeded.Count - $shown) + ' 件'); break }
        $lines.Add('・[' + $s.Result.Verdict.Level + '] ' + [System.IO.Path]::GetFileName($s.Result.OutPath))
        $shown++
    }
    foreach ($f in $batch.Failed) {
        $lines.Add('・[エラー] ' + $f.Candidate.DisplayName + ' : ' + (OneLine $f.Error 120))
    }
    if ($batch.Succeeded.Count -gt 0) {
        $lines.Add('')
        $lines.Add('出力フォルダを開きますか？')
        $icon = if ($batch.Failed.Count -eq 0) { [System.Windows.Forms.MessageBoxIcon]::Information } else { [System.Windows.Forms.MessageBoxIcon]::Warning }
        $ans = [System.Windows.Forms.MessageBox]::Show(($lines -join "`r`n"), 'JMeter レポート出力完了', [System.Windows.Forms.MessageBoxButtons]::YesNo, $icon)
        if ($ans -eq [System.Windows.Forms.DialogResult]::Yes -and (Test-Path -LiteralPath $batch.OutputDir -PathType Container)) {
            Start-Process -FilePath 'explorer.exe' -ArgumentList ('"' + $batch.OutputDir + '"')
        }
    } else {
        [void][System.Windows.Forms.MessageBox]::Show(($lines -join "`r`n"), 'JMeter レポート出力エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}
# 既定の対話モード: 同階層の input 配下を自動認識 → 選択ダイアログ → 同階層の output にレポート出力
function Invoke-InteractiveReport {
    $scanRoot = if ($InputPath) { FullPath ($InputPath.Trim().TrimEnd('"')) } else { Get-DefaultInputDir }
    $fixedFile = ''
    $initOutDir = Get-DefaultOutputDir
    if ($OutFile) {
        $oRaw = $OutFile.Trim()
        $oHadTrailingQuote = $oRaw.EndsWith('"')
        $oTrim = $oRaw.TrimEnd('"')
        $oFull = FullPath $oTrim
        if ((-not $oHadTrailingQuote) -and (-not (Test-Path -LiteralPath $oFull -PathType Container)) -and (-not $oTrim.EndsWith('\')) -and (-not $oTrim.EndsWith('/')) -and
            [System.IO.Path]::GetExtension($oTrim).Equals('.xlsx', [System.StringComparison]::OrdinalIgnoreCase)) {
            $fixedFile = $oFull
            $initOutDir = [System.IO.Path]::GetDirectoryName($oFull)
        } else {
            $initOutDir = $oFull
        }
    }
    $sel = Show-CandidateDialog $scanRoot $initOutDir $fixedFile
    if ($sel.Cancelled) {
        Write-Info 'キャンセルされました。'
        return $true
    }
    if ($sel.Mode -eq 'MergeZip') {
        if ($sel.SelectedZips.Count -lt 2) { Write-Info 'キャンセルされました。'; return $true }
        $resolved = Resolve-MergedOutputPath $sel.SelectedZips $sel.OutputTarget $sel.MergedFileName
        $okList = New-Object System.Collections.Generic.List[object]
        $ngList = New-Object System.Collections.Generic.List[object]
        $zipPaths = @($sel.SelectedZips | ForEach-Object { $_.ZipPath })
        try {
            $res = Invoke-MergedZipReport -ZipPaths $zipPaths -TargetOut $resolved.OutPath -CustomBaseName $sel.MergedFileName
            $okList.Add(@{ Candidate = @{ DisplayName = ('複数 ZIP マージ（' + $zipPaths.Count + ' 件）') }; Result = $res })
        } catch {
            Write-Host ('[ERROR] 複数 ZIP マージ: ' + $_.Exception.Message) -ForegroundColor Red
            $ngList.Add(@{ Candidate = @{ DisplayName = ('複数 ZIP マージ（' + $zipPaths.Count + ' 件）') }; Error = $_.Exception.Message })
        }
        $outDir = [System.IO.Path]::GetDirectoryName($resolved.OutPath)
        $batch = @{ Succeeded = $okList; Failed = $ngList; OutputDir = $outDir }
        Show-CompletionDialog $batch
        return ($batch.Failed.Count -eq 0)
    }
    if ($sel.Selected.Count -eq 0) {
        Write-Info 'キャンセルされました。'
        return $true
    }
    $batch = Invoke-ReportBatch $sel.Selected $sel.OutputTarget
    Show-CompletionDialog $batch
    return ($batch.Failed.Count -eq 0)
}

# ============================================================================= 使い方・起動
function Show-Usage {
    Write-Host @'
jmeter_report.ps1 - JMeter の実行結果から性能試験結果の Excel レポートを作成します（Excel・追加モジュール不要）
（.ps1 の実行が禁止されている環境では jmeter_report.bat から実行してください）

使い方:
  jmeter_report.bat [オプション]
  jmeter_report.bat -i <結果フォルダ または JTL> [オプション]
  jmeter_report.bat -MergeZip <ZIP1>,<ZIP2>[,...] [-o <出力先>] [オプション]
  jmeter_report.bat -Guide [-o <出力先.xlsx>]

既定の動作（-i / -MergeZip を省略した場合）:
  選択ダイアログを表示します。通常出力（同階層の input フォルダ配下の結果フォルダを選択）と、
  複数 ZIP マージ出力（分散実行した各サーバの ZIP ファイルを統合して 1 つのレポートを出力）を
  ダイアログ上で切り替えて実行できます。既定の出力先は同階層の output フォルダです。

オプション:
  -i, -InputPath <パス>      結果フォルダ（result\JMX名_日時 / results\<RUN_ID>）または JTL ファイル。
                             省略時は選択ダイアログを表示します。
                             結果ファイルの無いフォルダを指定すると、その中の最も新しい結果フォルダを使います。
  -z, -MergeZip <ZIP,...>    複数の実行結果 ZIP（カンマ/セミコロン区切り・2 つ以上）を統合して
                             1 つのレポートを作成します（分散サーバ実行結果のマージ用）。
  -o, -OutFile <パス>        出力先の xlsx またはフォルダ。
                             既定: ダイアログ選択時は同階層の output フォルダ、-i 直接指定時は結果フォルダ。
                             同じフォルダに出力項目一覧（<レポート名>_Items.xlsx: このレポートに出力した
                             表・グラフ・項目の一覧と説明）も出力します
  -Select                    -i で指定したフォルダ配下（省略時は input）をスキャンして選択ダイアログを表示します
  -Title <名前>              レポートに表示するテストプラン名（既定: JMX の TestPlan の名前）
  -ErrorRateLimit <%>        エラー率の基準（0～100、既定 1.0。超えると不合格）
  -Percentile <50|90|95|99>  判定に使う応答時間のパーセンタイル（既定 90）
  -ResponseTimeLimit <ms>    応答時間の基準（0 以上、既定 3000）
  -ApdexSatisfied <ms>       Apdex の満足のしきい値 T（既定: プロパティの値 または 500）
  -ApdexTolerated <ms>       Apdex の許容のしきい値 F（既定: プロパティの値 または 1500）
  -Interval <秒>             時系列の集計の間隔（既定: 自動）
  -SlowThreshold <ms>        周期・スパイク分析の遅延サンプルの基準（既定 0 = 自動: API ごとに、応答時間が
                             中央値の 2 倍以上 かつ 中央値 + 200 ms 以上）
  -Base64                   レポートと出力項目一覧の Base64 文字列（<ファイル名>_base64.txt）も出力します
  -Guide                     レポートの各数値項目の説明書（docs\JMeter_Report_Metrics_Guide.xlsx）と
                             その Base64 文字列（JMeter_Report_Metrics_Guide_base64.txt）を出力します
  -h, -Help                  この使い方を表示します

例:
  jmeter_report.bat
  jmeter_report.bat -i result\api_test_20261108_170251
  jmeter_report.bat -i results\P3_20261108_170305 -Percentile 95 -ResponseTimeLimit 2000
  jmeter_report.bat -MergeZip server1.zip,server2.zip,server3.zip -o output
  jmeter_report.bat -Select -i results -o output
  jmeter_report.bat -Guide
'@
}

if ($MyInvocation.InvocationName -ne '.') {
    if ($Help) { Show-Usage; exit 0 }
    try {
        if ($Guide) { Invoke-Guide; exit 0 }
        if ($MergeZip -and $MergeZip.Count -gt 0) {
            [void](Invoke-MergedZipReport -ZipPaths $MergeZip -TargetOut $OutFile)
            exit 0
        }
        if ($Select -or -not $InputPath) {
            if (-not (Invoke-InteractiveReport)) { exit 1 }
            exit 0
        }
        [void](Invoke-Report -TargetInput $InputPath -TargetOut $OutFile)
        exit 0
    } catch {
        Write-Host ('[ERROR] ' + $_.Exception.Message) -ForegroundColor Red
        if (-not ($_.Exception -is [System.InvalidOperationException])) { Write-Host $_.ScriptStackTrace -ForegroundColor DarkGray }
        exit 1
    }
}
