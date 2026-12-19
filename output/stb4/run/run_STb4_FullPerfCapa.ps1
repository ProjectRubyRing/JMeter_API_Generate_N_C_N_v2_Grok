# =====================================================================
# 性能試験 実行スクリプト（Windows / PowerShell 用。jmeter_api_tool 1.5.0 で生成）
#   JMX    : STb4_FullPerfCapa.jmx（テスト計画の名前・API・送信量は、実行時にこの JMX から読み取る）
#   使い方 : run\run_STb4_FullPerfCapa.bat p0|p1|p2|p3 [-y|--yes] [--plan] [--no-zip] [--debug] [--no-warmup] [--steady-summary-only] [追加のJMeterオプション ...]
#            （run_STb4_FullPerfCapa.bat は、この .ps1 を実行ポリシーに関係なく起動するための起動用ファイル）
#   例     : run\run_STb4_FullPerfCapa.bat p1
#            run\run_STb4_FullPerfCapa.bat p3 "-JLOAD_FACTORS=1.0,1.25,1.5,1.75"   # 段階を追加
#            run\run_STb4_FullPerfCapa.bat p1 "-JHOLD_SEC=1800"                    # 定常を30分に短縮
#            run\run_STb4_FullPerfCapa.bat p1 --plan                               # 実行計画の表示だけ（JMeter は起動しない）
#            run\run_STb4_FullPerfCapa.bat p0 --debug                              # デバッグモード（リクエストごとの URL・ステータス・レスポンス・ボディ・ヘッダを書き出す）
#            run\run_STb4_FullPerfCapa.bat p1 "-JSEND_ONLY=M"                      # 送信対象の絞り込み（計測 API だけを送信・集計する。下記）
#            run\run_STb4_FullPerfCapa.bat p1 --no-warmup                          # 開始前のウォームアップを実行しない（下記）
#            run\run_STb4_FullPerfCapa.bat p1 --steady-summary-only                # 定常状態移行後は JMeter CLI 標準のサマリー表示のみにする（画面描画負荷の軽減）
#   注意   : PowerShell のウインドウでは、「,」「.」を含むオプションは "-JLOAD_FACTORS=1.0,1.25" のように " で囲む
#            （囲まないと PowerShell が値を分割する。コマンドプロンプトでは囲まなくてもよい）
#   流れ   : (1) 実行計画（所要時間・負荷・送信する API・API 別のスレッド数とその決め方・接続先・ウォームアップ）を表示 → (2) y を入力すると開始
#            → (2b) ウォームアップ（設定した場合だけ。RESULT: OK の場合だけ次へ）→ (3) JMeter を実行
#            → (4) 実行結果（実際の所要時間・かけた負荷）を表示 → (5) 結果フォルダを zip にまとめてパスを表示
#            → (6) Excel レポートを作成して、レポートを出力したフォルダを開く（AUTO_REPORT=true の場合。下記「終了後の Excel レポート」）
#   実行中の表示: JMeter の summary の行（30 秒ごとの全体の集計）に続けて、JMX の C02（実行中の状況表示）が [監視] の行に、
#            API 別の Active スレッド数（動作中のスレッド数）・起動待ち・終了したスレッド数・動作中の API の数・送信量（目標との比）を MONITOR_SEC 秒ごと（既定 30 秒）に表示し、
#            試験の開始・全スレッドの起動（●）・定常状態への移行（★）・評価区間の開始（◆）・段階間 Ramp-Up の開始（▲）を起きたときに表示する。
#            間隔は "-JMONITOR_SEC=60" のように変更できる（0 = API 別の定期の表示をしない）。終了後の実行結果にも、定常状態への移行などの時刻を表示する
#   このスクリプトのオプション（JMeter には渡さない）:
#     -y, --yes : 開始前の確認（y/N）を省略する（環境変数 PERF_YES=1 でも同じ）
#     --plan    : 実行計画を表示して終了する
#     --no-zip  : 終了後に結果フォルダの zip を作らない（環境変数 PERF_NO_ZIP=1 でも同じ）
#     --debug   : デバッグモード（環境変数 PERF_DEBUG=1 でも同じ。指定しない場合は本番モードで、デバッグログは書き出さない）。
#                 全リクエストの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダ（エラーの場合はエラー詳細も）を、
#                 応答を受け取るたびに 1 リクエスト 1 行で results\<RUN_ID>\debug_requests_<RUN_ID>.txt に書き出す
#                 （実行中も Get-Content -Wait で確認できる。終了後の実行結果に、ファイルの場所・件数・API ごとの最初の行を表示する）
#     --no-warmup : 開始前のウォームアップを実行しない（環境変数 PERF_NO_WARMUP=1 でも同じ。下記のウォームアップを設定している場合に使う）
#     --steady-summary-only : 定常状態への移行後は JMeter CLI 標準のサマリー表示のみにする（環境変数 PERF_STEADY_SUMMARY_ONLY=1 / -JSTEADY_SUMMARY_ONLY=true でも同じ）
#   ウォームアップ（props\STb4_FullPerfCapa_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE。設定 warmup_target_file / warmup_request_file）:
#     どちらかを設定すると、開始の確認（y）の後、JMeter を起動する前に warmup\warmup.ps1 を（warmup.bat と同じく -ExecutionPolicy Bypass の
#     PowerShell で）実行し、RESULT: OK（終了コード 0）の場合だけ性能試験を開始する（失敗した場合は JMeter を起動せずに終了コード 1 で終わる）。
#     WARMUP_TARGET_FILE = 対象の一覧（-TargetFile。接続先の名前解決・TCP 接続を確認）／ WARMUP_REQUEST_FILE = HTTP チェックの
#     リクエストファイル（-RequestFile。各リクエストを 1 回ずつ送り、ステータス 200 を確認）。JMX のフォルダからの相対パス、または絶対パス。
#     両方とも未設定（# のまま）の場合は実行しない。設定していても --no-warmup を付けると実行しない。実行計画の「ウォームアップ」の行に表示する
#   送信対象の絞り込み（JMeter のプロパティ SEND_ONLY。"-JSEND_ONLY=条件" または props\ のファイルで指定する。未指定 = すべての API を送信）:
#     条件 = API番号（API01 等）／ APIラベル ／ 集計グループ（IN / SF など）／ 負荷区分（M = 計測 / B = 背景）／ 集計グループ:負荷区分（IN:M など）。カンマ区切りで並べられる。
#     条件のどれかに当てはまる API だけを送信し、ログ・JTL・監視・集計（perf_summary）の対象にする（送信量を 0 にしなくても、送信する API を選べる）。
#     例: "-JSEND_ONLY=API01"（API01 のみ）  "-JSEND_ONLY=API02"（API02 のみ）  "-JSEND_ONLY=B"（背景 API のみ）  "-JSEND_ONLY=IN:M"（IN の計測 API）
#     SEND_ONLY 指定時は、実行計画・ログ・JTL・監視・集計 CSV のすべてを対象 API のみで出力する
#   終了後の Excel レポート（props\STb4_FullPerfCapa_env.properties の AUTO_REPORT・AUTO_REPORT_TOOL。-JAUTO_REPORT=false のように -J でも指定できる）:
#     AUTO_REPORT=true（既定。未指定も同じ）の場合、結果フォルダの zip を作った後に jmeter_report.bat -i results\<RUN_ID> を続けて実行して
#     Excel レポート（results\<RUN_ID>\JMeter_Report_<RUN_ID>.xlsx と _Items.xlsx）を作成し、レポートを出力したフォルダをエクスプローラーで開く
#     （フォルダを開くのは対話型のコンソールで実行した場合だけ）。false = 作成しない。レポートの作成に失敗しても、終了コードは試験の結果のまま。
#     jmeter_report.bat は AUTO_REPORT_TOOL（JMX のフォルダからの相対パス、または絶対パス。フォルダでもよい）。未指定の場合は、JMX のフォルダから
#     上のフォルダへ順に、jmeter_report.bat と jmeter_report.ps1 があるフォルダを探す。作成するかは、実行計画の「終了後のレポート」の行に表示する
#   JMeter : 環境変数 JMETER_HOME（既定 C:\apache-jmeter-5.6.3）の bin\jmeter.bat を使う
#   結果   : results\<RUN_ID>\（JTL・jmeter.log・HTMLレポート・perf_summary_<RUN_ID>.csv など。--debug の場合は debug_requests_<RUN_ID>.txt も。
#            AUTO_REPORT=true の場合は Excel レポートも）と results\<RUN_ID>.zip（zip には Excel レポートは入らない）
#   終了コード: 0 = 正常 / 1 = エラー（引数・環境・入力値の誤り、ウォームアップの失敗、JMeter が実行できなかった）/ 2 = 確認で中止
#               / それ以外 = JMeter の終了コード
#   ※ このファイルは UTF-8（BOM 付き）。編集する場合も BOM 付き UTF-8 のまま保存する（Windows PowerShell 5.1 の文字化け防止）
# =====================================================================
$ErrorActionPreference = 'Stop'
$Inv = [System.Globalization.CultureInfo]::InvariantCulture
$Utf8 = New-Object System.Text.UTF8Encoding($false)
$Stem = 'STb4_FullPerfCapa'
$JmxName = 'STb4_FullPerfCapa.jmx'
$Summary = New-Object System.Text.StringBuilder
$WsChars = [char[]]@(32, 9, 13)           # 空白・タブ・CR
$RowEndChars = [char[]]@(32, 9, 13, 44)   # 空白・タブ・CR・カンマ
$SepChars = [char[]]@(92, 47)             # \ と /

# 画面に表示し、結果フォルダに残す記録（run_summary_<RUN_ID>.txt）にも加える
function Say([string]$s) {
    Write-Host $s
    [void]$Summary.Append($s).Append("`r`n")
}
function Show-Usage {
    Write-Host ('使い方: run\run_' + $Stem + '.bat p0|p1|p2|p3 [-y|--yes] [--plan] [--no-zip] [--debug] [--no-warmup] [--steady-summary-only] [追加のJMeterオプション ...]')
    Write-Host '  p0 = 疎通確認 / p1 = ピーク負荷 / p2 = ロングラン / p3 = 段階増加'
    Write-Host '  -y, --yes : 開始前の確認（y/N）を省略する    --plan : 実行計画の表示だけ    --no-zip : zip を作らない'
    Write-Host '  --debug   : デバッグモード（リクエストごとの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダを 1 行ずつテキストに書き出す）'
    Write-Host '  --no-warmup : 開始前のウォームアップ（props\ の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE を設定した場合に実行）を実行しない'
    Write-Host '  --steady-summary-only : 定常状態移行後は JMeter CLI 標準のサマリー表示のみにする（PERF_STEADY_SUMMARY_ONLY=1 / -JSTEADY_SUMMARY_ONLY=true でも同じ）'
    Write-Host '  -JSEND_ONLY=条件 : 送信対象の絞り込み（条件 = API番号 / 集計グループ / M = 計測 / B = 背景 / 集計グループ:負荷区分。カンマ区切り。未指定 = すべての API）'
    Write-Host ('  例: run\run_' + $Stem + '.bat p1    run\run_' + $Stem + '.bat p3 "-JLOAD_FACTORS=1.0,1.25,1.5,1.75"    run\run_' + $Stem + '.bat p1 --plan    run\run_' + $Stem + '.bat p0 --debug    run\run_' + $Stem + '.bat p1 "-JSEND_ONLY=IN:M"    run\run_' + $Stem + '.bat p1 --no-warmup')
}
function Format-Hms([double]$sec) {
    $s = [long][Math]::Floor($sec)
    $h = [long][Math]::Floor($s / 3600)
    $m = [long][Math]::Floor(($s - $h * 3600) / 60)
    return [string]::Format($Inv, '{0}:{1:00}:{2:00}', $h, $m, ($s - $h * 3600 - $m * 60))
}
function Format-Num([string]$fmt, $v) { return [string]::Format($Inv, $fmt, $v) }
function ConvertFrom-XmlText([string]$s) {
    return $s.Replace('&apos;', "'").Replace('&quot;', '"').Replace('&lt;', '<').Replace('&gt;', '>').Replace('&amp;', '&')
}
# プロパティファイル（名前=値）を読み、$dict に加える（後から読んだ値が優先）。$srcDict には値の指定元（$src）を記録する
function Read-PropFile([string]$path, $dict, $srcDict, [string]$src) {
    foreach ($line0 in [System.IO.File]::ReadAllLines($path, $Utf8)) {
        $line = $line0.TrimStart($WsChars)
        if ($line -eq '' -or $line.StartsWith('#') -or $line.StartsWith('!')) { continue }
        $m = [regex]::Match($line, '^([^=:\s]+)[ \t]*[=:][ \t]*(.*)$')
        if ($m.Success) { $dict[$m.Groups[1].Value] = $m.Groups[2].Value; $srcDict[$m.Groups[1].Value] = $src }
    }
}
function ConvertFrom-JavaPropText([string]$val) {
    if ([string]::IsNullOrEmpty($val) -or $val.IndexOf('\') -lt 0) { return $val }
    $sb = New-Object System.Text.StringBuilder($val.Length)
    for ($idx = 0; $idx -lt $val.Length; $idx++) {
        $ch = $val[$idx]
        if ($ch -ne '\' -or ($idx + 1) -ge $val.Length) { [void]$sb.Append($ch); continue }
        $idx++
        $nx = $val[$idx]
        if ($nx -eq 't') { [void]$sb.Append("`t") }
        elseif ($nx -eq 'r') { [void]$sb.Append("`r") }
        elseif ($nx -eq 'n') { [void]$sb.Append("`n") }
        elseif ($nx -eq 'f') { [void]$sb.Append([char]12) }
        elseif ($nx -eq 'u' -and ($idx + 4) -lt $val.Length) {
            $hex = $val.Substring($idx + 1, 4)
            $code = 0
            if ([int]::TryParse($hex, [System.Globalization.NumberStyles]::HexNumber, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$code)) {
                [void]$sb.Append([char]$code); $idx += 4
            } else { [void]$sb.Append('u') }
        } else { [void]$sb.Append($nx) }
    }
    return $sb.ToString()
}
function Test-SaveServiceFile([string]$path) {
    if ([string]::IsNullOrWhiteSpace($path) -or -not [System.IO.File]::Exists($path)) { return $false }
    try {
        foreach ($line0 in [System.IO.File]::ReadAllLines($path, $Utf8)) {
            $line = $line0.TrimStart($WsChars)
            if ($line -eq '' -or $line.StartsWith('#') -or $line.StartsWith('!')) { continue }
            if ($line -match '^jmeterTestPlan[ \t]*[=:]') { return $true }
        }
    } catch { return $false }
    return $false
}
function Resolve-JMeterPropFile([string]$rawVal, [string]$binDir, [bool]$binFirst) {
    if ([string]::IsNullOrWhiteSpace($rawVal)) { return '' }
    $pathVal = $rawVal.Trim()
    if ($pathVal -eq '') { return '' }
    if ([System.IO.Path]::IsPathRooted($pathVal)) {
        if ([System.IO.File]::Exists($pathVal)) { return $pathVal }
        return ''
    }
    $cwdDir = $ExecutionContext.SessionState.Path.CurrentFileSystemLocation.ProviderPath
    $cwdPath = [System.IO.Path]::Combine($cwdDir, $pathVal)
    $binPath = if ($binDir) { [System.IO.Path]::Combine($binDir, $pathVal) } else { '' }
    if ($binFirst) {
        if ($binPath -and [System.IO.File]::Exists($binPath)) { return $binPath }
        if ([System.IO.File]::Exists($cwdPath)) { return $cwdPath }
    } else {
        if ([System.IO.File]::Exists($cwdPath)) { return $cwdPath }
        if ($binPath -and [System.IO.File]::Exists($binPath)) { return $binPath }
    }
    return ''
}
function Get-JMeterAliasArgs($cliArgs, [string]$binDir, [string]$jmAliases, [string]$envPropPath, [string]$patPropPath) {
    $hasCliJ = $false
    $hasCliD = $false
    $cliPropFile = ''
    $extraPropFiles = New-Object System.Collections.Generic.List[string]
    for ($idx = 0; $idx -lt $cliArgs.Count; $idx++) {
        $arg = [string]$cliArgs[$idx]
        $propVal = ''
        $sysVal = ''
        if (($arg -ceq '-p' -or $arg -ceq '--propfile') -and ($idx + 1) -lt $cliArgs.Count) {
            $cliPropFile = [string]$cliArgs[$idx + 1]; $idx++; continue
        }
        if ($arg.StartsWith('--propfile=', [System.StringComparison]::Ordinal)) {
            $cliPropFile = $arg.Substring(11); continue
        }
        if ($arg.StartsWith('-p', [System.StringComparison]::Ordinal) -and $arg.Length -gt 2) {
            $cliPropFile = $arg.Substring(2); continue
        }
        if (($arg -ceq '-q' -or $arg -ceq '--addprop') -and ($idx + 1) -lt $cliArgs.Count) {
            $extraPropFiles.Add([string]$cliArgs[$idx + 1]); $idx++; continue
        }
        if ($arg.StartsWith('--addprop=', [System.StringComparison]::Ordinal)) {
            $extraPropFiles.Add($arg.Substring(10)); continue
        }
        if (($arg -ceq '-J' -or $arg -ceq '--jmeterproperty') -and ($idx + 1) -lt $cliArgs.Count) {
            $propVal = [string]$cliArgs[$idx + 1]; $idx++
        } elseif ($arg.StartsWith('--jmeterproperty=', [System.StringComparison]::Ordinal)) {
            $propVal = $arg.Substring(17)
        } elseif ($arg.StartsWith('-J', [System.StringComparison]::Ordinal) -and $arg.Length -gt 2) {
            $propVal = $arg.Substring(2)
        } elseif (($arg -ceq '-D' -or $arg -ceq '--systemproperty') -and ($idx + 1) -lt $cliArgs.Count) {
            $sysVal = [string]$cliArgs[$idx + 1]; $idx++
        } elseif ($arg.StartsWith('--systemproperty=', [System.StringComparison]::Ordinal)) {
            $sysVal = $arg.Substring(17)
        } elseif ($arg.StartsWith('-D', [System.StringComparison]::Ordinal) -and $arg.Length -gt 2) {
            $sysVal = $arg.Substring(2)
        }
        if ($propVal.StartsWith('saveservice_properties=', [System.StringComparison]::Ordinal)) { $hasCliJ = $true }
        if ($sysVal.StartsWith('saveservice_properties=', [System.StringComparison]::Ordinal)) { $hasCliD = $true }
    }
    if ($hasCliJ -or $hasCliD) { return @() }

    $cfg = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    $cfgSrc = New-Object 'System.Collections.Generic.Dictionary[string,string]'
    $mainSpec = if ($cliPropFile -ne '') { $cliPropFile } else { 'jmeter.properties' }
    $mainFile = Resolve-JMeterPropFile $mainSpec $binDir ($cliPropFile -eq '')
    if ($mainFile -ne '') { Read-PropFile $mainFile $cfg $cfgSrc 'jmeter' }

    $userSpec = if ($cfg.ContainsKey('user.properties')) { ConvertFrom-JavaPropText $cfg['user.properties'] } else { 'user.properties' }
    if ($userSpec.Trim() -ne '') {
        $userFile = Resolve-JMeterPropFile $userSpec $binDir $false
        if ($userFile -ne '') { Read-PropFile $userFile $cfg $cfgSrc 'user' }
    }
    $globalSpec = if ($cfg.ContainsKey('global.properties')) { ConvertFrom-JavaPropText $cfg['global.properties'] } else { 'global.properties' }
    if ($globalSpec.Trim() -ne '') {
        $globalFile = Resolve-JMeterPropFile $globalSpec $binDir $false
        if ($globalFile -ne '') { Read-PropFile $globalFile $cfg $cfgSrc 'global' }
    }
    foreach ($qp in @($envPropPath, $patPropPath)) {
        if ($qp -and [System.IO.File]::Exists($qp)) { Read-PropFile $qp $cfg $cfgSrc '-q' }
    }
    foreach ($qpRaw in $extraPropFiles) {
        $qpFile = Resolve-JMeterPropFile $qpRaw '' $false
        if ($qpFile -ne '') { Read-PropFile $qpFile $cfg $cfgSrc '-q' }
    }

    if ($cfg.ContainsKey('saveservice_properties')) {
        $aliasSpec = ConvertFrom-JavaPropText $cfg['saveservice_properties']
        $resolvedAlias = Resolve-JMeterPropFile $aliasSpec $binDir $false
        if (Test-SaveServiceFile $resolvedAlias) { return @() }
    }
    return @(('-Jsaveservice_properties=' + $jmAliases), ('-Dsaveservice_properties=' + $jmAliases))
}
function Quote-WinArg([string]$arg) {
    if ($null -eq $arg) { return '""' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('"')
    $bs = 0
    for ($idx = 0; $idx -lt $arg.Length; $idx++) {
        $ch = $arg[$idx]
        if ($ch -eq '\') { $bs++; continue }
        if ($ch -eq '"') {
            if ($bs -gt 0) { [void]$sb.Append(('\' * ($bs * 2))); $bs = 0 }
            [void]$sb.Append('\"')
            continue
        }
        if ($bs -gt 0) { [void]$sb.Append(('\' * $bs)); $bs = 0 }
        [void]$sb.Append($ch)
    }
    if ($bs -gt 0) { [void]$sb.Append(('\' * ($bs * 2))) }
    [void]$sb.Append('"')
    return $sb.ToString()
}
# CSV の 1 行を項目に分ける（"..." の中の , と "" に対応）
function Split-CsvLine([string]$s) {
    $f = New-Object System.Collections.Generic.List[string]
    $cur = New-Object System.Text.StringBuilder
    $inq = $false
    $i = 0
    while ($i -lt $s.Length) {
        $c = [string]$s[$i]
        if ($inq) {
            if ($c -ne '"') { [void]$cur.Append($c) }
            elseif ($i + 1 -lt $s.Length -and [string]$s[$i + 1] -eq '"') { [void]$cur.Append('"'); $i++ }
            else { $inq = $false }
        }
        elseif ($c -eq '"') { $inq = $true }
        elseif ($c -eq ',') { $f.Add($cur.ToString()); $cur.Length = 0 }
        else { [void]$cur.Append($c) }
        $i++
    }
    $f.Add($cur.ToString())
    return , $f.ToArray()
}
function ConvertTo-Number([string]$s) {
    $v = 0.0
    if ([double]::TryParse($s, [System.Globalization.NumberStyles]::Float, $Inv, [ref]$v)) { return $v }
    return 0.0
}
function Get-Dash([string]$s) { if ($s -eq '') { return '-' }; return $s }

# ---- 引数: 1 つ目のパターン（p0～p3）とこのスクリプトのオプション以外は、そのまま JMeter に渡す
$key = ''
$assumeYes = ($env:PERF_YES -eq '1')
$noZip = ($env:PERF_NO_ZIP -eq '1')
$debugMode = ($env:PERF_DEBUG -eq '1')
$noWarmup = ($env:PERF_NO_WARMUP -eq '1')
$steadySummaryOnlyOpt = ($env:PERF_STEADY_SUMMARY_ONLY -eq '1')
$planOnly = $false
$jargs = New-Object System.Collections.Generic.List[string]
# powershell.exe -File は「-J名前=IN:M」やドライブ文字のコロンで引数を分割する。
# このファイルがプロセスの起動スクリプトのときだけ、.bat から届いた元の引数を使う。
$scriptArgs = $args
$nativeArgs = [Environment]::GetCommandLineArgs()
for ($i = 1; $i -lt $nativeArgs.Length - 1; $i++) {
    if ($nativeArgs[$i] -in @('-Command', '-c', '-EncodedCommand', '-ec', '-CommandWithArgs')) { break }
    if ($nativeArgs[$i] -in @('-File', '-f')) {
        $entry = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($nativeArgs[$i + 1])
        if ($entry -eq $PSCommandPath) { $scriptArgs = @($nativeArgs | Select-Object -Skip ($i + 2)) }
        break
    }
}
foreach ($a0 in $scriptArgs) {
    $a = [string]$a0
    if ($a -ceq '-y' -or $a -ceq '--yes') { $assumeYes = $true }
    elseif ($a -ceq '--plan') { $planOnly = $true }
    elseif ($a -ceq '--no-zip') { $noZip = $true }
    elseif ($a -ceq '--debug') { $debugMode = $true }
    elseif ($a -ceq '--no-warmup') { $noWarmup = $true }
    elseif ($a -ceq '--steady-summary-only') { $steadySummaryOnlyOpt = $true }
    elseif ($a -ceq '-h' -or $a -ceq '--help' -or $a -ceq '/?') { Show-Usage; exit 0 }
    elseif ($key -eq '') { $key = $a }
    else { $jargs.Add($a) }
}
if ($key -eq '') { Show-Usage; exit 1 }
$patFiles = @{ 'P0' = '_p0_smoke.properties'; 'P1' = '_p1_peak.properties'; 'P2' = '_p2_longrun.properties'; 'P3' = '_p3_step.properties' }
$rp = $key.ToUpperInvariant()
if (-not $patFiles.ContainsKey($rp)) {
    Write-Host ('[ERROR] パターンは p0 / p1 / p2 / p3 で指定してください: ' + $key)
    Show-Usage
    exit 1
}
$pf = $Stem + [string]$patFiles[$rp]

# ---- フォルダ・ファイル
$baseDir = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($PSScriptRoot, '..'))
$jmxPath = [System.IO.Path]::Combine($baseDir, $JmxName)
$envProps = [System.IO.Path]::Combine($baseDir, 'props', ($Stem + '_env.properties'))
$patProps = [System.IO.Path]::Combine($baseDir, 'props', $pf)
foreach ($f in @($jmxPath, $envProps, $patProps)) {
    if (-not [System.IO.File]::Exists($f)) { Write-Host ('[ERROR] ファイルがありません: ' + $f); exit 1 }
}
function Trim-OuterQuotes([string]$s) {
    $t = if ($null -eq $s) { '' } else { $s.Trim() }
    if ($t.Length -ge 2 -and (($t.StartsWith('"') -and $t.EndsWith('"')) -or ($t.StartsWith("'") -and $t.EndsWith("'")))) {
        $t = $t.Substring(1, $t.Length - 2).Trim()
    }
    return $t
}
$previousHome = $env:JMETER_HOME
$previousBin = $env:JMETER_BIN
$previousJavaHome = $env:JAVA_HOME
$previousPath = $env:PATH
$previousHeap = $env:HEAP
try {
$envCfg = New-Object 'System.Collections.Generic.Dictionary[string,string]'
$envCfgSrc = New-Object 'System.Collections.Generic.Dictionary[string,string]'
Read-PropFile $envProps $envCfg $envCfgSrc 'env'
$cfgJHome = if ($envCfg.ContainsKey('JMETER_HOME')) { Trim-OuterQuotes (ConvertFrom-JavaPropText $envCfg['JMETER_HOME']) } else { '' }
$cfgJavaHome = if ($envCfg.ContainsKey('JAVA_HOME')) { Trim-OuterQuotes (ConvertFrom-JavaPropText $envCfg['JAVA_HOME']) } else { '' }
$cfgEnvPath = if ($envCfg.ContainsKey('ENV_PATH')) { (ConvertFrom-JavaPropText $envCfg['ENV_PATH']).Trim() } else { '' }
$cfgHeap = if ($envCfg.ContainsKey('HEAP')) { Trim-OuterQuotes (ConvertFrom-JavaPropText $envCfg['HEAP']) } else { '' }
# 開始前のウォームアップのファイル（WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE。下記「開始前のウォームアップ」）
$cfgWuTarget = if ($envCfg.ContainsKey('WARMUP_TARGET_FILE')) { Trim-OuterQuotes (ConvertFrom-JavaPropText $envCfg['WARMUP_TARGET_FILE']) } else { '' }
$cfgWuRequest = if ($envCfg.ContainsKey('WARMUP_REQUEST_FILE')) { Trim-OuterQuotes (ConvertFrom-JavaPropText $envCfg['WARMUP_REQUEST_FILE']) } else { '' }

if ($cfgEnvPath -ne '') {
    $pathSepRegex = if ([IO.Path]::DirectorySeparatorChar -eq [char]'\') { '[;\r\n]+' } else { '[:;\r\n]+' }
    $addEntries = New-Object System.Collections.Generic.List[string]
    foreach ($rawEntry in ($cfgEnvPath -split $pathSepRegex)) {
        $pe = Trim-OuterQuotes $rawEntry
        if ($pe -ne '') { $addEntries.Add($pe) }
    }
    if ($addEntries.Count -gt 0) {
        $sepStr = [string][IO.Path]::PathSeparator
        $env:PATH = ($addEntries -join $sepStr) + $(if ([string]::IsNullOrEmpty($env:PATH)) { '' } else { $sepStr + $env:PATH })
    }
}
if ($cfgJavaHome -ne '') {
    $jhNorm = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($cfgJavaHome)
    if ($jhNorm.Length -gt 1 -and $jhNorm -notmatch '^[A-Za-z]:[\\/]?$') {
        $jhNorm = $jhNorm.TrimEnd([IO.Path]::DirectorySeparatorChar, [IO.Path]::AltDirectorySeparatorChar)
    }
    $jhBin = [IO.Path]::Combine($jhNorm, 'bin')
    $hasJava = $false
    foreach ($jn in @('java.exe', 'java', 'java.bat', 'java.cmd')) {
        if ([IO.File]::Exists([IO.Path]::Combine($jhBin, $jn))) { $hasJava = $true; break }
    }
    if (-not $hasJava) {
        Write-Host ('[ERROR] JAVA_HOME に java が見つかりません: ' + $cfgJavaHome)
        exit 1
    }
    $env:JAVA_HOME = $jhNorm
    $sepStr = [string][IO.Path]::PathSeparator
    $env:PATH = $jhBin + $(if ([string]::IsNullOrEmpty($env:PATH)) { '' } else { $sepStr + $env:PATH })
}

$jmHome = if ($cfgJHome -ne '') { $cfgJHome } else { Trim-OuterQuotes ([string]$env:JMETER_HOME) }
if ($jmHome -eq '') { $jmHome = 'C:\apache-jmeter-5.6.3' }
$jmHome = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($jmHome)
if ($jmHome.Length -gt 1 -and $jmHome -notmatch '^[A-Za-z]:[\\/]?$') {
    $jmHome = $jmHome.TrimEnd([IO.Path]::DirectorySeparatorChar, [IO.Path]::AltDirectorySeparatorChar)
}
$jmBin = [IO.Path]::Combine($jmHome, 'bin')
$jmBat = [IO.Path]::Combine($jmBin, 'jmeter.bat')
$jmAliases = [IO.Path]::Combine($jmBin, 'saveservice.properties')
$useInstallHome = -not ($jargs -cmatch '^(?:-d|--homedir(?:=|$))')
if (-not [System.IO.File]::Exists($jmBat)) {
    Write-Host ('[ERROR] JMeter が見つかりません: "' + $jmBat + '"（環境変数 JMETER_HOME に JMeter のフォルダを設定してください。例: $env:JMETER_HOME = "C:\apache-jmeter-5.6.3"）')
    exit 1
}
$script:OrigConsoleMode = $null
function Get-SystemMemoryMB {
    $ov = [string]$env:PERF_TEST_MEM_MB
    if ($ov -match '^\s*(\d+)\s*,\s*(\d+)\s*$') {
        return @([long]$matches[1], [long]$matches[2])
    }
    try {
        Add-Type -AssemblyName Microsoft.VisualBasic -ErrorAction Stop
        $ci = New-Object Microsoft.VisualBasic.Devices.ComputerInfo
        $tot = [long][Math]::Floor($ci.TotalPhysicalMemory / 1048576)
        $avl = [long][Math]::Floor($ci.AvailablePhysicalMemory / 1048576)
        if ($tot -gt 0) { return @($tot, $avl) }
    } catch { }
    return @([long]0, [long]0)
}
function Get-AutoHeapSpec {
    $mem = Get-SystemMemoryMB
    $totMB = [long]$mem[0]
    $avlMB = [long]$mem[1]
    if ($totMB -le 0 -or ($totMB -ge 8192 -and $avlMB -ge 5120)) {
        return @('-Xms4g -Xmx4g -XX:MaxMetaspaceSize=512m', '')
    }
    $byTot = [long][Math]::Floor($totMB * 0.50)
    $byAvl1 = [long][Math]::Floor($avlMB * 0.70)
    $byAvl2 = $avlMB - 384
    $raw = [Math]::Min($byTot, [Math]::Min($byAvl1, $byAvl2))
    if ($raw -lt 256) { $raw = 256 }
    $xmx = [long][Math]::Floor($raw / 64.0) * 64
    if ($xmx -lt 256) { $xmx = 256 }
    if ($xmx -gt 4096) { $xmx = 4096 }
    $xms = if ($xmx -le 1024) { [Math]::Min([long]256, $xmx) } else { [long][Math]::Floor(($xmx / 2.0) / 64.0) * 64 }
    if ($xms -lt 128) { $xms = 128 }
    if ($xms -gt $xmx) { $xms = $xmx }
    $meta = if ($xmx -lt 2048) { 256 } else { 512 }
    $spec = '-Xms' + $xms + 'm -Xmx' + $xmx + 'm -XX:MaxMetaspaceSize=' + $meta + 'm'
    $note = '。空きメモリ ' + $avlMB + 'MB / 総メモリ ' + $totMB + 'MB に合わせて自動調整'
    return @($spec, $note)
}
function Disable-ConsoleQuickEdit {
    if ([System.IO.Path]::DirectorySeparatorChar -ne [char]'\') { return }
    try {
        if ([Console]::IsInputRedirected -or [Console]::IsOutputRedirected) { return }
    } catch { return }
    try {
        if (-not ('PerfWinConsole' -as [type])) {
            Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class PerfWinConsole {
    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern IntPtr GetStdHandle(int nStdHandle);
    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern bool GetConsoleMode(IntPtr hConsoleHandle, out uint lpMode);
    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern bool SetConsoleMode(IntPtr hConsoleHandle, uint dwMode);
}
"@ -ErrorAction Stop
        }
        $hIn = [PerfWinConsole]::GetStdHandle(-10)
        if ($hIn -eq [IntPtr]::Zero -or $hIn.ToInt64() -eq -1) { return }
        [uint32]$mode = 0
        if ([PerfWinConsole]::GetConsoleMode($hIn, [ref]$mode)) {
            if (($mode -band [uint32]0x0040) -ne 0) {
                $newMode = ($mode -band (-bnot [uint32]0x0040)) -bor [uint32]0x0080
                if ([PerfWinConsole]::SetConsoleMode($hIn, $newMode)) {
                    $script:OrigConsoleMode = $mode
                }
            }
        }
    } catch { }
}
function Restore-ConsoleQuickEdit {
    if ($null -ne $script:OrigConsoleMode) {
        try {
            $hIn = [PerfWinConsole]::GetStdHandle(-10)
            if ($hIn -ne [IntPtr]::Zero -and $hIn.ToInt64() -ne -1) {
                [void][PerfWinConsole]::SetConsoleMode($hIn, [uint32]$script:OrigConsoleMode)
            }
        } catch { }
        $script:OrigConsoleMode = $null
    }
}
function Set-ConsolePhaseTitle([string]$titleText) {
    if ([System.IO.Path]::DirectorySeparatorChar -ne [char]'\') { return }
    try {
        if (-not [Console]::IsOutputRedirected) { $Host.UI.RawUI.WindowTitle = $titleText }
    } catch { }
}
function Write-ProgressLine([string]$msg) {
    Write-Host ('[進捗] ' + (Get-Date).ToString('HH:mm:ss', $Inv) + ' ' + $msg)
    try { [Console]::Out.Flush() } catch { }
}
function Read-LogDelta([string]$path, [ref][long]$offset, [System.Text.Encoding]$strictUtf8, [System.Text.Encoding]$cp932Enc) {
    if (-not [System.IO.File]::Exists($path)) { return '' }
    try {
        $fs = New-Object System.IO.FileStream($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
        try {
            $len = $fs.Length
            if ($len -le $offset.Value) { return '' }
            $startPos = $offset.Value
            if (($len - $startPos) -gt 262144) { $startPos = $len - 262144 }
            $toRead = [int]($len - $startPos)
            [void]$fs.Seek($startPos, [System.IO.SeekOrigin]::Begin)
            $buf = New-Object byte[] $toRead
            $n = $fs.Read($buf, 0, $toRead)
            $offset.Value = $startPos + $n
            if ($n -le 0) { return '' }
            try { return $strictUtf8.GetString($buf, 0, $n) } catch {
                if ($null -ne $cp932Enc) { try { return $cp932Enc.GetString($buf, 0, $n) } catch { } }
                return $Utf8.GetString($buf, 0, $n)
            }
        } finally {
            $fs.Dispose()
        }
    } catch { return '' }
}

# JMeter のヒープ（設定ファイル / 環境変数 HEAP。未設定時は搭載・空きメモリに応じて自動調整、十分な空きがあれば 4GB）
$heapAutoNote = ''
$heapVal = if ($cfgHeap -ne '') { $cfgHeap } else { Trim-OuterQuotes ([string]$env:HEAP) }
if ($heapVal -eq '') {
    $autoHeap = Get-AutoHeapSpec
    $env:HEAP = [string]$autoHeap[0]
    $heapAutoNote = [string]$autoHeap[1]
} elseif ($heapVal -match '^[0-9]+[mMgG]$') {
    $env:HEAP = '-Xms' + $heapVal + ' -Xmx' + $heapVal + ' -XX:MaxMetaspaceSize=256m'
} elseif (-not $heapVal.Contains("`n") -and -not $heapVal.Contains("`r") -and [regex]::IsMatch($heapVal, '^-\S.*$')) {
    $env:HEAP = $heapVal
} else {
    Write-Host ('[ERROR] HEAP の形式が不正です: ' + $heapVal + '（例: 2g または -Xms4g -Xmx4g -XX:MaxMetaspaceSize=512m）')
    exit 1
}

# ---- 開始前のウォームアップ（props\STb4_FullPerfCapa_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE のどちらかを設定した場合に、
#      開始の確認の後、JMeter を起動する前に warmup\warmup.ps1 を実行する。--no-warmup / PERF_NO_WARMUP=1 の場合は実行しない）
#   warmup.bat と同じく、-ExecutionPolicy Bypass を付けた PowerShell（このスクリプトを動かしている PowerShell と同じ実行ファイル）で起動する。
#   設定していない方のファイルは、ウォームアップのスクリプトの既定に従う（warmup\targets.txt・warmup\requests.txt があれば読む）
function Resolve-WarmupPath([string]$p) {
    # props\ の値（JMX のフォルダからの相対パス、または絶対パス）→ フルパス（/ と \ はこの OS の区切りにそろえる）
    $sep = [string][IO.Path]::DirectorySeparatorChar
    $full = $p.Replace('/', $sep).Replace('\', $sep)
    if ($full -notmatch '^([A-Za-z]:|[\\/])') { $full = $baseDir.TrimEnd($SepChars) + $sep + $full }
    return $full
}
$wuDir = [IO.Path]::Combine($baseDir, 'warmup')
$wuSet = ($cfgWuTarget -ne '' -or $cfgWuRequest -ne '')
$wuOn = ($wuSet -and -not $noWarmup)
$wuErrs = New-Object System.Collections.Generic.List[string]
$wuScript = [IO.Path]::Combine($wuDir, 'warmup.ps1')
$wuTargetFull = ''
$wuRequestFull = ''
$wuPsExe = ''
if ($wuOn) {
    if ($cfgWuTarget -ne '') { $wuTargetFull = Resolve-WarmupPath $cfgWuTarget }
    if ($cfgWuRequest -ne '') { $wuRequestFull = Resolve-WarmupPath $cfgWuRequest }
    if (-not [IO.File]::Exists($wuScript)) { $wuErrs.Add('ウォームアップのスクリプトがありません: ' + $wuScript + '（generate が JMX のフォルダの warmup\ に出力します）') }
    if ($wuTargetFull -ne '' -and -not [IO.File]::Exists($wuTargetFull)) { $wuErrs.Add('ウォームアップの対象の一覧ファイルがありません: ' + $wuTargetFull + '（WARMUP_TARGET_FILE）') }
    if ($wuRequestFull -ne '' -and -not [IO.File]::Exists($wuRequestFull)) { $wuErrs.Add('ウォームアップのリクエストファイルがありません: ' + $wuRequestFull + '（WARMUP_REQUEST_FILE）') }
    foreach ($exeName in @('powershell.exe', 'pwsh.exe', 'pwsh')) {
        $exePath = [IO.Path]::Combine($PSHOME, $exeName)
        if ([IO.File]::Exists($exePath)) { $wuPsExe = $exePath; break }
    }
    if ($wuPsExe -eq '') { $wuErrs.Add('ウォームアップを起動する PowerShell（powershell.exe / pwsh）が見つかりません: ' + $PSHOME) }
}

# ---- プロパティ（優先順位: JMX の既定値 → -q（env → パターン → 追加）→ -J）
#   $PSrc: 値の指定元（env / p0～p3 = props\ のファイル、-q = 追加のファイル、-J = 実行時の指定、JMX = JMX の既定値）
$P = New-Object 'System.Collections.Generic.Dictionary[string,string]'
$PSrc = New-Object 'System.Collections.Generic.Dictionary[string,string]'
$patLabel = $rp.ToLowerInvariant()
Read-PropFile $envProps $P $PSrc 'env'
Read-PropFile $patProps $P $PSrc $patLabel
$i = 0
while ($i -lt $jargs.Count) {
    $a = $jargs[$i]
    if (($a -ceq '-q' -or $a -ceq '--addprop') -and $i + 1 -lt $jargs.Count) {
        if ([System.IO.File]::Exists($jargs[$i + 1])) { Read-PropFile ([System.IO.Path]::GetFullPath($jargs[$i + 1])) $P $PSrc '-q' }
        $i++
    }
    $i++
}
if ($steadySummaryOnlyOpt) { $P['STEADY_SUMMARY_ONLY'] = 'true'; $PSrc['STEADY_SUMMARY_ONLY'] = '--steady-summary-only' }
$i = 0
while ($i -lt $jargs.Count) {
    $a = $jargs[$i]
    $nv = ''
    if (($a -ceq '-J' -or $a -ceq '--jmeterproperty') -and $i + 1 -lt $jargs.Count) { $nv = $jargs[$i + 1]; $i++ }
    elseif ($a.StartsWith('-J', [System.StringComparison]::Ordinal) -and $a.Length -gt 2) { $nv = $a.Substring(2) }
    $eq = $nv.IndexOf('=')
    if ($eq -gt 0) { $P[$nv.Substring(0, $eq)] = $nv.Substring($eq + 1); $PSrc[$nv.Substring(0, $eq)] = '-J' }
    $i++
}
$jmxText = [System.IO.File]::ReadAllText($jmxPath, $Utf8)
$D = New-Object 'System.Collections.Generic.Dictionary[string,string]'
foreach ($m in [regex]::Matches($jmxText, '\$\{__P\(([A-Za-z0-9_.\-]+),([^(){}$]*)\)')) {
    $n = $m.Groups[1].Value
    if (-not $D.ContainsKey($n)) { $D[$n] = (ConvertFrom-XmlText $m.Groups[2].Value).Replace('\,', ',').Replace('\\', '\') }
}
foreach ($n in $D.Keys) { if (-not $P.ContainsKey($n)) { $P[$n] = $D[$n]; $PSrc[$n] = 'JMX' } }
$planName = ''
$pm = [regex]::Match($jmxText, '<TestPlan\b[^>]*?\btestname="([^"]*)"')
if ($pm.Success) { $planName = ConvertFrom-XmlText $pm.Groups[1].Value }
# デバッグモード（--debug）: JMX にデバッグログの出力処理（任意_デバッグログ・プロパティ DEBUG_LOG）があるかを確かめる
#   （jmeter_api_tool の前の版で生成した JMX には無い）
$debugOk = (-not $debugMode) -or $jmxText.Contains('DEBUG_LOG')

# ---- API の定義（JMX の S01 の API_TABLE: 番号・有効・区分・集計グループ・ラベル・100% 時の送信量）
#   （集計グループと区分は、送信対象の絞り込み（SEND_ONLY）と、実行計画の「送信対象の内訳」に使う）
$apis = New-Object System.Collections.Generic.List[object]
$tm = [regex]::Match($jmxText, 'def API_TABLE = \[\r?\n(.*?)\r?\n\]', [System.Text.RegularExpressions.RegexOptions]::Singleline)
if ($tm.Success) {
    foreach ($row0 in $tm.Groups[1].Value.Split([char]10)) {
        $row = $row0.Replace('&apos;', "'").TrimEnd($RowEndChars)
        $rm = [regex]::Match($row, '^\s*\[''([^'']*)'', (true|false), ''([^'']*)'', ''([^'']*)'', ''(.*)'', ([0-9.]+)d?\]$')
        if (-not $rm.Success) { continue }
        $cat = 'M'
        if ($rm.Groups[3].Value -ceq '背景') { $cat = 'B' }
        # Grp = 集計グループ（'' = なし）/ Sel = 送信対象（SEND_ONLY の条件に当てはまる API。未指定の場合はすべて $true）
        $apis.Add((New-Object psobject -Property @{ Id = $rm.Groups[1].Value; Enabled = ($rm.Groups[2].Value -ceq 'true'); Cat = $cat
                    Grp = $rm.Groups[4].Value; Sel = $true
                    Label = $rm.Groups[5].Value.Replace('\\', '\'); DefRate = (ConvertTo-Number $rm.Groups[6].Value)
                    Rate = 0.0; Threads = 0; Mode = ''; MaxF = 0.0; Rt = 0.0; Prod = 0.0; Auto = 0 }))
    }
}

# ---- 実行計画の計算（JMX の S01 と同じ計算）
$errs = New-Object System.Collections.Generic.List[string]
$warns = New-Object System.Collections.Generic.List[string]
$numRe = '^[+-]?([0-9]+\.?[0-9]*|\.[0-9]+)([eE][+-]?[0-9]+)?$'
function Get-PropText([string]$k) {
    if ($P.ContainsKey($k)) { return ([string]$P[$k]).Trim($WsChars) }
    return ''
}
function Get-PropNum([string]$k, [double]$d) {
    $x = Get-PropText $k
    if ($x -eq '') { return $d }
    if ($x -notmatch $numRe) { $errs.Add($k + '=' + $x + ' は数値ではありません'); return $d }
    return (ConvertTo-Number $x)
}
function Get-Threads([double]$rate, [double]$maxF, [double]$rt) {
    if ($rate -le 0) { return 0 }
    $c = [long][Math]::Ceiling($rate / 3600 * $maxF * $rt * $safety - 0.000000001)
    if ($c -lt $tmin) { $c = $tmin }
    return $c
}
# 値の表示: 「名前=値 [指定元]」（値が空・未指定の場合は「名前 未指定のため既定値」）
function Get-PropRef([string]$k) {
    $x = Get-PropText $k
    if ($x -eq '') { return ($k + ' 未指定のため既定値') }
    return ($k + '=' + $x + ' [' + [string]$PSrc[$k] + ']')
}
# 数値を小数 4 桁までで表示する（末尾の 0 と小数点は付けない。例: 3 / 1.2 / 1.25）
function Format-Short([double]$v) {
    $s = [string]::Format($Inv, '{0:F4}', $v)
    if ($s.Contains('.')) { $s = $s.TrimEnd([char]'0').TrimEnd([char]'.') }
    return $s
}
# リトルの法則による自動算出の式（送信量[件/s] × 最大負荷倍率 × 設計応答時間[秒] × 安全係数 = L → 切り上げ → 最小値）
function Get-CalcText([double]$rate, [double]$maxF, [string]$rtText, [double]$prod) {
    $c = [long][Math]::Ceiling($prod - 0.000000001)
    $s = [string]::Format($Inv, '{0:F4}件/s × {1} × {2} × {3} = {4:F4} → 切り上げ {5}', ($rate / 3600), (Format-Short $maxF), $rtText, (Format-Short $safety), $prod, $c)
    if ($c -lt $tmin) { $s += ' → 最小値 ' + $tmin + '（THREAD_MIN）' }
    return $s
}
# 手動のスレッド数（$th）で目標の送信量（λ = $lam 件/s）を送れる応答時間の上限（リトルの法則を逆に使う: W = L ÷ λ）
function Get-WmaxText([long]$th, [double]$lam, [string]$what) {
    if ($lam -le 0) { return '' }
    return (' ／ ' + $what + '応答時間が ' + $th + ' ÷ ' + [string]::Format($Inv, '{0:F4}件/s = {1:F2} 秒以内なら目標の送信量を送れる', $lam, ($th / $lam)))
}
# 送信量を props / -J で指定した場合は、その値と指定元（JMX の既定値 = API一覧の送信量 の場合は表示しない）
function Get-RateText([string]$k) {
    if ((Get-PropText $k) -eq '' -or [string]$PSrc[$k] -eq 'JMX') { return '' }
    return ('（送信量: ' + (Get-PropRef $k) + '）')
}
if ($apis.Count -eq 0) { $errs.Add('JMX から API の定義（API_TABLE）を読み取れません（perf 構成の JMX ではないか、S01 のスクリプトが変更されています）') }
$presets = @{
    'P0' = @('P0_SMOKE（疎通確認）', '0.1', 60, 240, 30, 60)
    'P1' = @('P1_PEAK（ピーク負荷）', '1.0', 600, 3600, 300, 300)
    'P2' = @('P2_LONGRUN（ロングラン）', '1.0', 600, 10800, 300, 300)
    'P3' = @('P3_STEP（高負荷・段階増加）', '1.0,1.25,1.5', 600, 1800, 300, 300)
}
$pattern = (Get-PropText 'PATTERN').ToUpperInvariant()
if ($pattern -eq '') { $pattern = 'P1' }
if (-not $presets.ContainsKey($pattern)) { $errs.Add('PATTERN=' + $pattern + ' は未定義です（P0/P1/P2/P3 のいずれかを指定）'); $pattern = 'P1' }
$pre = $presets[$pattern]
$fstr = Get-PropText 'LOAD_FACTORS'
if ($fstr -eq '') { $fstr = [string]$pre[1] }
$factors = New-Object System.Collections.Generic.List[double]
foreach ($tok in [regex]::Split($fstr, '[,;/ \t]+')) {
    if ($tok -eq '') { continue }
    if ($tok -notmatch $numRe) { $errs.Add("LOAD_FACTORS の要素 '" + $tok + "' は数値ではありません"); continue }
    $factors.Add((ConvertTo-Number $tok))
}
if ($factors.Count -eq 0) { $errs.Add('LOAD_FACTORS が空です'); $factors.Add(1.0) }
foreach ($fv in $factors) { if ($fv -le 0 -or $fv -gt 5) { $errs.Add('負荷倍率 ' + (Format-Num '{0}' $fv) + ' は範囲外です（0 < 倍率 ≦ 5）') } }
$rampup = [long][Math]::Truncate((Get-PropNum 'RAMPUP_SEC' ([double]$pre[2])))
$hold = [long][Math]::Truncate((Get-PropNum 'HOLD_SEC' ([double]$pre[3])))
$stepRamp = [long][Math]::Truncate((Get-PropNum 'STEP_RAMP_SEC' ([double]$pre[4])))
$settle = [long][Math]::Truncate((Get-PropNum 'SETTLE_SEC' ([double]$pre[5])))
if ($rampup -lt 0) { $errs.Add('RAMPUP_SEC=' + $rampup + ' は0以上を指定してください') }
if ($hold -le 0) { $errs.Add('HOLD_SEC=' + $hold + ' は1以上を指定してください') }
if ($stepRamp -lt 0) { $errs.Add('STEP_RAMP_SEC=' + $stepRamp + ' は0以上を指定してください') }
if ($settle -lt 0) { $errs.Add('SETTLE_SEC=' + $settle + ' は0以上を指定してください') }
if ($hold -gt 0 -and $settle -ge $hold) { $warns.Add('SETTLE_SEC(' + $settle + ') が HOLD_SEC(' + $hold + ') 以上のため 0 として扱います'); $settle = 0 }
if ($rampup -eq 0) { $warns.Add('RAMPUP_SEC=0 のため全スレッドが同時に起動します（立ち上がりスパイクに注意）') }
# 実行中の状況表示の間隔（秒。JMX の C02 がコンソールに表示する。0 = API 別の定期の表示をしない）
$monSec = [long][Math]::Truncate((Get-PropNum 'MONITOR_SEC' 30.0))
if ($monSec -lt 0) { $errs.Add('MONITOR_SEC=' + $monSec + ' は0以上を指定してください') }
$ssoRaw = Get-PropText 'STEADY_SUMMARY_ONLY'
$ssoLow = $ssoRaw.ToLowerInvariant()
$ssoOn = $false
if ($ssoLow -eq '' -or $ssoLow -ceq 'false' -or $ssoLow -ceq '0' -or $ssoLow -ceq 'off' -or $ssoLow -ceq 'no') { $ssoOn = $false }
elseif ($ssoLow -ceq 'true' -or $ssoLow -ceq '1' -or $ssoLow -ceq 'on' -or $ssoLow -ceq 'yes') { $ssoOn = $true }
else { $errs.Add('STEADY_SUMMARY_ONLY=' + $ssoRaw + ' は true / false のいずれかを指定してください') }
$ssoOk = (-not $ssoOn) -or $jmxText.Contains('STEADY_SUMMARY_ONLY')
$bgMode = (Get-PropText 'BG_SCALE_MODE').ToLowerInvariant()
if ($bgMode -eq '') { $bgMode = 'follow' }
if ($bgMode -ne 'follow' -and $bgMode -ne 'fixed') { $errs.Add('BG_SCALE_MODE=' + $bgMode + ' は follow / fixed のいずれかを指定してください'); $bgMode = 'follow' }
$measMode = (Get-PropText 'MEAS_MODE').ToLowerInvariant()
if ($measMode -eq '') { $measMode = 'independent' }
if ($measMode -ne 'independent' -and $measMode -ne 'chain') { $errs.Add('MEAS_MODE=' + $measMode + ' は independent / chain のいずれかを指定してください'); $measMode = 'independent' }

$maxFM = $factors[0]
foreach ($fv in $factors) { if ($fv -gt $maxFM) { $maxFM = $fv } }
$maxFB = $maxFM
if ($bgMode -eq 'fixed') { $maxFB = $factors[0] }
$rtM = Get-PropNum 'DESIGN_RT_SEC_M' 3.0
$rtB = Get-PropNum 'DESIGN_RT_SEC_B' 3.0
$safety = Get-PropNum 'THREAD_SAFETY' 1.2
$tmin = [long][Math]::Truncate((Get-PropNum 'THREAD_MIN' 2.0))
if ($rtM -le 0 -or $rtB -le 0 -or $safety -le 0) { $errs.Add('DESIGN_RT_SEC_M / DESIGN_RT_SEC_B / THREAD_SAFETY は正の数を指定してください') }
if ($tmin -lt 1) { $warns.Add('THREAD_MIN は1以上とします'); $tmin = 1 }
# 送信対象の絞り込み（SEND_ONLY。S01 と同じ判定。未指定 = すべての API が送信対象）
#   条件（カンマ区切り）のどれかに当てはまる API だけを送信・集計の対象にする（Sel = $true）。
#   条件 = 集計グループ（- = なし）／ 負荷区分（M = 計測 / B = 背景）／ 集計グループ:負荷区分。* または空 = すべて
#   ※ PowerShell の変数名は大文字・小文字を区別しない（$P・$D などを上書きしない）ため、send / sel を付けた名前にする
function Get-CatKey([string]$word) {
    # 負荷区分の語 → M（計測）/ B（背景）。それ以外は空文字
    $upper = $word.ToUpperInvariant()
    if ($upper -ceq 'M' -or $upper -ceq 'MEAS' -or $word -ceq '計測') { return 'M' }
    if ($upper -ceq 'B' -or $upper -ceq 'BG' -or $word -ceq '背景') { return 'B' }
    return ''
}
function Get-GroupName($api) { if ($api.Grp -eq '') { return '-' }; return [string]$api.Grp }
$sendToks = New-Object System.Collections.Generic.List[string]
foreach ($tok in [regex]::Split((Get-PropText 'SEND_ONLY'), '[,;/+ \t]+')) { if ($tok -ne '') { $sendToks.Add($tok) } }
$sendOn = ($sendToks.Count -gt 0)
$contNames = New-Object System.Collections.Generic.List[string]
$idHint = '-'
if ($apis.Count -gt 0) {
    if ($apis.Count -le 4) {
        $idTmp = New-Object System.Collections.Generic.List[string]
        foreach ($api in $apis) { $idTmp.Add([string]$api.Id) }
        $idHint = [string]::Join(' / ', $idTmp.ToArray())
    } else {
        $idHint = [string]$apis[0].Id + '～' + [string]$apis[$apis.Count - 1].Id
    }
}
foreach ($api in $apis) {
    $grpName = Get-GroupName $api
    if (-not $contNames.Contains($grpName)) { $contNames.Add($grpName) }
    $api.Sel = (-not $sendOn)
}
foreach ($tok in $sendToks) {
    $selPos = $tok.IndexOf(':')
    $selHit = 0
    if ($selPos -ge 0) {
        $selGrp = $tok.Substring(0, $selPos)
        $selCatText = $tok.Substring($selPos + 1)
        $anyGrp = ($selGrp -eq '' -or $selGrp -eq '*')
        $anyCat = ($selCatText -eq '' -or $selCatText -eq '*')
        $selCat = ''
        if (-not $anyCat) { $selCat = Get-CatKey $selCatText }
        if (-not $anyCat -and $selCat -eq '') {
            $errs.Add("SEND_ONLY の条件 '" + $tok + "' の負荷区分 '" + $selCatText + "' は M（計測）/ B（背景）のいずれかを指定してください（書き方: 集計グループ:負荷区分。例: IN:M）")
            continue
        }
        foreach ($api in $apis) {
            if (($anyGrp -or [string]::Equals((Get-GroupName $api), $selGrp, [System.StringComparison]::OrdinalIgnoreCase)) -and ($anyCat -or $api.Cat -ceq $selCat)) { $api.Sel = $true; $selHit++ }
        }
    } elseif ($tok -eq '*') {
        foreach ($api in $apis) { $api.Sel = $true; $selHit++ }
    } elseif ((Get-CatKey $tok) -ne '') {
        $selCat = Get-CatKey $tok
        foreach ($api in $apis) {
            if ($api.Cat -ceq $selCat) { $api.Sel = $true; $selHit++ }
        }
    } else {
        foreach ($api in $apis) {
            if ([string]::Equals([string]$api.Id, $tok, [System.StringComparison]::OrdinalIgnoreCase) -or
                [string]::Equals((Get-GroupName $api), $tok, [System.StringComparison]::OrdinalIgnoreCase) -or
                [string]::Equals([string]$api.Label, $tok, [System.StringComparison]::OrdinalIgnoreCase)) { $api.Sel = $true; $selHit++ }
        }
    }
    if ($selHit -eq 0) {
        $errs.Add("SEND_ONLY の条件 '" + $tok + "' に当てはまる API がありません（集計グループ: " + [string]::Join(' / ', $contNames.ToArray()) + ' ／ 負荷区分: M = 計測 / B = 背景 ／ 組み合わせ: 集計グループ:負荷区分 ／ API番号: ' + $idHint + '）')
    }
}
$nMeas = 0
$chain = New-Object System.Collections.Generic.List[object]
$chainSkip = New-Object System.Collections.Generic.List[string]    # 有効だが、送信対象外の計測 API の番号
foreach ($api in $apis) {
    $isM = ($api.Cat -eq 'M')
    if ($api.Enabled) { $api.Rate = Get-PropNum ($api.Id + '_RATE_PH') $api.DefRate } else { $api.Rate = 0.0 }
    if ($api.Rate -lt 0) { $errs.Add($api.Id + '_RATE_PH=' + (Format-Num '{0}' $api.Rate) + ' は0以上を指定してください') }
    $ov = [long][Math]::Truncate((Get-PropNum ($api.Id + '_THREADS') 0.0))
    # 送信対象外（SEND_ONLY の条件に当てはまらない）: 送信量 0 と同じ扱いにしてスレッドを起動しない
    if ($api.Enabled -and -not $api.Sel) { $api.Rate = 0.0 }
    # 算出の内訳（開始前の確認で表示）: 最大負荷倍率・設計応答時間・L（= 件/s × 倍率 × 応答時間 × 安全係数）・自動の値
    if ($isM) { $api.MaxF = $maxFM; $api.Rt = $rtM } else { $api.MaxF = $maxFB; $api.Rt = $rtB }
    if ($api.Enabled -and $api.Rate -gt 0) {
        $api.Prod = $api.Rate / 3600 * $api.MaxF * $api.Rt * $safety
        $api.Auto = Get-Threads $api.Rate $api.MaxF $api.Rt
    }
    if (-not $api.Enabled) { $api.Threads = 0; $api.Mode = '無効' }
    elseif (-not $api.Sel) { $api.Threads = 0; $api.Mode = '対象外' }
    elseif ($api.Rate -le 0) { $api.Threads = 0; $api.Mode = '送信しない' }
    elseif ($ov -gt 0) { $api.Threads = $ov; $api.Mode = '指定' }
    else { $api.Threads = $api.Auto; $api.Mode = '自動' }
    if ($isM) {
        $nMeas++
        if ($api.Enabled -and $api.Sel) { $chain.Add($api) } elseif ($api.Enabled) { $chainSkip.Add($api.Id) }
    }
}
$thChain = 0
$chainIds = ''
$chainOn = $false    # 連続実行モード（M00）で実行する場合 true
$chainRate = 0.0
$chainOv = 0
$chainAuto = 0
$chainProd = 0.0
if ($measMode -eq 'chain') {
    if ($nMeas -lt 2) { $errs.Add('MEAS_MODE=chain（連続実行）は計測 API が 2 件以上ある場合だけ指定できます') }
    elseif ($chain.Count -gt 0 -and $chainSkip.Count -gt 0) {
        $chainSel = New-Object System.Collections.Generic.List[string]
        foreach ($api in $chain) { $chainSel.Add($api.Id) }
        $errs.Add('MEAS_MODE=chain（連続実行）では計測 API を 1 反復で順に送信するため、計測 API の一部だけを送信対象にすることはできません（SEND_ONLY の対象: ' + [string]::Join(' ', $chainSel.ToArray()) + ' ／ 対象外: ' + [string]::Join(' ', $chainSkip.ToArray()) + '）。SEND_ONLY の条件を見直すか、MEAS_MODE=independent で実行してください')
    }
    elseif ($chain.Count -gt 0) {
        $chainRate = [double]$chain[0].Rate
        $diff = $false
        foreach ($api in $chain) { if ([Math]::Abs($api.Rate - $chainRate) -gt 0.000000001) { $diff = $true } }
        if ($diff) { $warns.Add('MEAS_MODE=chain では計測 API はすべて ' + $chain[0].Id + ' と同じ件数（1 反復 = ' + $chain.Count + ' API）で送信されます（' + $chain[0].Id + ' 以外の _RATE_PH は使用しません）') }
        $ov = [long][Math]::Truncate((Get-PropNum 'M00_THREADS' 0.0))
        $chainOn = $true
        $chainOv = $ov
        if ($chainRate -gt 0) {
            # 1 反復で計測 API を順に送るため、設計応答時間は API の数の分（3 秒 × 2 API = 6 秒）
            $chainProd = $chainRate / 3600 * $maxFM * ($rtM * $chain.Count) * $safety
            $chainAuto = Get-Threads $chainRate $maxFM ($rtM * $chain.Count)
        }
        if ($chainRate -le 0) { $thChain = 0 } elseif ($ov -gt 0) { $thChain = $ov } else { $thChain = $chainAuto }
        $ids = New-Object System.Collections.Generic.List[string]
        foreach ($api in $chain) { $api.Rate = $chainRate; $api.Threads = 0; $api.Mode = 'M00で実行'; $ids.Add($api.Id) }
        $chainIds = [string]::Join('→', $ids.ToArray())
    }
}
$total = [long]0
if ($rampup -gt 0) { $total += $rampup }
if ($hold -gt 0) { $total += $factors.Count * $hold }
if ($stepRamp -gt 0) { $total += ($factors.Count - 1) * $stepRamp }
$tpsM = 0.0
$tpsB = 0.0
$sumTh = [long]$thChain + 1
foreach ($api in $apis) {
    if ($api.Cat -eq 'M') { $tpsM += $api.Rate / 3600 } else { $tpsB += $api.Rate / 3600 }
    $sumTh += [long]$api.Threads
}

# ---- (1) 実行計画の表示
$fl = New-Object System.Collections.Generic.List[string]
foreach ($fv in $factors) { $fl.Add((Format-Num '{0:F4}' $fv)) }
Say '==================== 性能試験 実行計画（開始前の確認） ===================='
Say ('JMX               : ' + $jmxPath)
Say ('プロパティ        : props\' + $Stem + '_env.properties ＋ props\' + $pf)
if ($jargs.Count -gt 0) { Say ('追加のオプション  : ' + [string]::Join(' ', $jargs.ToArray())) }
Say ('JMeter            : ' + $jmHome + '（HEAP: ' + $env:HEAP + $heapAutoNote + '）')
if ($useInstallHome) { Say ('JMX 要素定義の既定値: ' + $jmAliases) }
Say ('テスト計画        : ' + $planName)
Say ('パターン          : ' + [string]$pre[0] + '  (PATTERN=' + $pattern + ')')
Say ('負荷倍率（段階）  : ' + [string]::Join(',', $fl.ToArray()))
Say ('Ramp-Up           : ' + $rampup + ' 秒 ／ 段階間Ramp-Up: ' + $stepRamp + ' 秒 ／ 定常(各段階): ' + $hold + ' 秒（うち安定待ち ' + $settle + ' 秒）')
Say ('所要時間（計画）  : ' + $total + ' 秒 (' + (Format-Hms $total) + ')  ※ このあとに HTML レポートの作成時間（数十秒～数分）が加わります')
Say ('計測APIの呼出方式 : ' + $measMode + ' ／ 背景負荷の倍率: ' + $bgMode)
# 送信対象: 送信する API と送信しない API を、集計グループ・負荷区分ごと（API一覧に出てくる順）に表示する
#   SEND_ONLY 指定時は、送信対象に選ばれた API だけを表示し、対象外の API は出力しない
$nSend = 0
$nNotSend = 0
$hasM = $false
$hasB = $false
$clsNames = New-Object System.Collections.Generic.List[string]
$clsSend = New-Object 'System.Collections.Generic.Dictionary[string,object]'
$clsNot = New-Object 'System.Collections.Generic.Dictionary[string,object]'
foreach ($api in $apis) {
    if ($sendOn -and -not $api.Sel) { continue }
    if ($api.Cat -eq 'M') { $hasM = $true } else { $hasB = $true }
    $clsKey = (Get-GroupName $api) + ' 計測'
    if ($api.Cat -ne 'M') { $clsKey = (Get-GroupName $api) + ' 背景' }
    if (-not $clsSend.ContainsKey($clsKey)) {
        $clsNames.Add($clsKey)
        $clsSend[$clsKey] = New-Object System.Collections.Generic.List[string]
        $clsNot[$clsKey] = New-Object System.Collections.Generic.List[string]
    }
    if ($api.Threads -gt 0 -or ($api.Mode -eq 'M00で実行' -and $thChain -gt 0)) { $nSend++; $clsSend[$clsKey].Add($api.Id) }
    else {
        $why = '送信量 0'
        if ($api.Mode -eq '無効') { $why = '無効' }
        $nNotSend++
        $clsNot[$clsKey].Add($api.Id + '[' + $why + ']')
    }
}
if (-not $hasM -and -not $hasB) { $hasM = $true; $hasB = $true }
if ($sendOn) {
    $sendNote = (Get-PropRef 'SEND_ONLY') + '（対象 API のみを送信・集計） → 送信する API ' + $nSend + ' 件'
    if ($nNotSend -gt 0) { $sendNote += ' ／ 送信しない対象 API ' + $nNotSend + ' 件' }
} else {
    $sendNote = 'すべての API（SEND_ONLY 未指定） → 送信する API ' + $nSend + ' 件 ／ 送信しない API ' + $nNotSend + ' 件'
}
Say ('送信対象          : ' + $sendNote)
if ($sendOn) {
    Say '--- 送信対象の内訳（対象 API のみ。集計グループ・負荷区分ごと） ---'
} else {
    Say '--- 送信対象の内訳（集計グループ・負荷区分ごと。[ ] は送信しない理由: 対象外 = SEND_ONLY の条件に当てはまらない ／ 送信量 0 ／ 無効 = API一覧で無効） ---'
}
foreach ($clsKey in $clsNames) {
    $line = '  ' + $clsKey + '  '
    if ($clsSend[$clsKey].Count -gt 0) { $line += '送信する ' + $clsSend[$clsKey].Count + ' 件（' + [string]::Join(' ', $clsSend[$clsKey].ToArray()) + '）' }
    if ($clsSend[$clsKey].Count -gt 0 -and $clsNot[$clsKey].Count -gt 0) { $line += ' ／ ' }
    if ($clsNot[$clsKey].Count -gt 0) { $line += '送信しない ' + $clsNot[$clsKey].Count + ' 件（' + [string]::Join(' ', $clsNot[$clsKey].ToArray()) + '）' }
    Say $line
}
if ($hasM -and $hasB) {
    Say '--- 段階ごとの負荷（定常時の目標送信量。合計 = 計測 + 背景） ---'
} elseif ($hasM) {
    Say '--- 段階ごとの負荷（定常時の目標送信量。計測 API のみ） ---'
} else {
    Say '--- 段階ごとの負荷（定常時の目標送信量。背景負荷 API のみ） ---'
}
$t = [long]0
if ($rampup -gt 0) { $t = $rampup }
$expect = ($tpsM * $factors[0] + $tpsB * $factors[0]) / 2 * $t
$prev = 0.0
for ($si = 0; $si -lt $factors.Count; $si++) {
    $fm = $factors[$si]
    $fb = $fm
    if ($bgMode -eq 'fixed') { $fb = $factors[0] }
    $cur = $tpsM * $fm + $tpsB * $fb
    if ($si -gt 0 -and $stepRamp -gt 0) { $expect += ($prev + $cur) / 2 * $stepRamp; $t += $stepRamp }
    $hd = [long]0
    if ($hold -gt 0) { $hd = $hold }
    if ($hasM -and $hasB) {
        Say ([string]::Format($Inv, '  ステージ{0}  倍率 {1:F3}（背景 {2:F3}）  定常 {3}～{4}  合計 {5,10:F4}件/s（{6:F0}件/時）  計測 {7,10:F4}件/s  背景 {8,10:F4}件/s',
                ($si + 1), $fm, $fb, (Format-Hms $t), (Format-Hms ($t + $hd)), $cur, ($cur * 3600), ($tpsM * $fm), ($tpsB * $fb)))
    } elseif ($hasM) {
        Say ([string]::Format($Inv, '  ステージ{0}  倍率 {1:F3}  定常 {2}～{3}  計測 {4,10:F4}件/s（{5:F0}件/時）',
                ($si + 1), $fm, (Format-Hms $t), (Format-Hms ($t + $hd)), ($tpsM * $fm), ($tpsM * $fm * 3600)))
    } else {
        Say ([string]::Format($Inv, '  ステージ{0}  背景倍率 {1:F3}  定常 {2}～{3}  背景 {4,10:F4}件/s（{5:F0}件/時）',
                ($si + 1), $fb, (Format-Hms $t), (Format-Hms ($t + $hd)), ($tpsB * $fb), ($tpsB * $fb * 3600)))
    }
    $expect += $cur * $hd
    $t += $hd
    $prev = $cur
}
Say ([string]::Format($Inv, '  想定送信件数（全区間の合計・概算）: 約 {0:F0} 件 ／ スレッド数の合計: {1}（負荷倍率コントローラの 1 スレッドを含む）', $expect, $sumTh))
function Get-UserIdBit([string]$path) {
    $full = $path
    if ($full -notmatch '^[A-Za-z]:|^/|^\\') {
        $full = [System.IO.Path]::Combine($baseDir, ($path -replace '/', '\'))
    } else {
        $full = $path -replace '/', '\'
    }
    if (-not [System.IO.File]::Exists($full)) { return '（ファイルがありません: ' + $path + '）' }
    $sr = $null
    try {
        $sr = New-Object System.IO.StreamReader($full, (New-Object System.Text.UTF8Encoding $false), $true)
        $hdr = $null
        $line = $null
        while ($null -eq $hdr -and -not $sr.EndOfStream) {
            $t = $sr.ReadLine()
            if ($t -ne '') { $hdr = $t }
        }
        while ($null -eq $line -and -not $sr.EndOfStream) {
            $t = $sr.ReadLine()
            if ($t -ne '') { $line = $t }
        }
    } catch {
        return '（読めません: ' + $path + '）'
    } finally {
        if ($null -ne $sr) { $sr.Close() }
    }
    if ($null -eq $hdr) { return '（ファイルがありません: ' + $path + '）' }
    if ($hdr.Length -gt 0 -and [int]$hdr[0] -eq 0xFEFF) { $hdr = $hdr.Substring(1) }
    $cols = Split-CsvLine $hdr
    $uid = -1
    for ($i = 0; $i -lt $cols.Length; $i++) {
        if ($cols[$i].Trim() -eq 'User-ID') { $uid = $i; break }
    }
    if ($null -eq $line) { return '（データ行がありません: ' + $path + '）' }
    $vals = Split-CsvLine $line
    if ($uid -ge 0) {
        $val = ''
        if ($uid -lt $vals.Length) { $val = $vals[$uid].Trim() }
        return $val + '（' + $path + '）'
    }
    $name = ''
    $val = ''
    if ($cols.Length -gt 0) { $name = $cols[0].Trim() }
    if ($vals.Length -gt 0) { $val = $vals[0].Trim() }
    return '（列なし ' + $name + '=' + $val + ': ' + $path + '）'
}
function Format-UserIdLine([string]$apiId) {
    $dir = ''
    if ($P.ContainsKey('HEADER_DATA_DIR')) { $dir = ([string]$P['HEADER_DATA_DIR']).Trim().Replace('\', '/') }
    $dir = $dir.TrimEnd('/')
    $zero = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($m in [regex]::Matches($jmxText, '(?m)^(API[A-Za-z0-9_]+_(?:DATA|HEADER)_FILE_[0-9]+)=.*?\} \(0\.0%\)')) {
        [void]$zero.Add($m.Groups[1].Value)
    }
    $keys = New-Object System.Collections.Generic.List[string]
    foreach ($k in @($P.Keys)) {
        if ($k -eq ($apiId + '_HEADER_FILE') -or $k -match ('^' + [regex]::Escape($apiId) + '_HEADER_FILE_[0-9]+$')) {
            $keys.Add($k)
        }
    }
    $keys.Sort({ param($x, $y)
        $nx = 0; $ny = 0
        if ($x -match '_HEADER_FILE_([0-9]+)$') { $nx = [int]$Matches[1] }
        if ($y -match '_HEADER_FILE_([0-9]+)$') { $ny = [int]$Matches[1] }
        return $nx.CompareTo($ny)
    })
    $bits = New-Object System.Collections.Generic.List[string]
    foreach ($k in $keys) {
        if ($zero.Contains($k)) { continue }
        $raw = ([string]$P[$k]).Trim()
        if ($raw -eq '') { continue }
        $hpath = $raw.Replace('\', '/')
        if ($dir -ne '' -and $k -match '_HEADER_FILE(_[0-9]+)?$') {
            $hname = ($hpath -split '/')[-1]
            if ($hname -ne '') { $hpath = $dir + '/' + $hname }
        }
        $bits.Add((Get-UserIdBit $hpath))
    }
    if ($bits.Count -eq 0) { return '         User-ID: （可変ヘッダ CSV なし）' }
    return '         User-ID: ' + [string]::Join(' / ', $bits.ToArray())
}
Say '--- API別 送信量とスレッド数 ---'
foreach ($api in $apis) {
    if ($sendOn -and -not $api.Sel) { continue }
    $r = $api.Rate / 3600
    $fmx = $maxFB
    if ($api.Cat -eq 'M') { $fmx = $maxFM }
    if ($api.Threads -gt 0) { $ths = [string]$api.Threads }
    elseif ($api.Mode -eq 'M00で実行') { $ths = 'M00で実行(' + $thChain + ')' }
    else { $ths = '0（' + $api.Mode + '）' }
    Say ([string]::Format($Inv, '  {0,-6} 100%={1,10:F4}件/s({2,9:F0}件/時)  最大倍率時={3,10:F4}件/s  スレッド={4}[{5}]  {6}',
            $api.Id, $r, $api.Rate, ($r * $fmx), $ths, $api.Mode, $api.Label))
    Say (Format-UserIdLine $api.Id)
}
if ($measMode -eq 'chain' -and $thChain -gt 0) { Say ('  M00（連続実行モード）スレッド=' + $thChain + '  1反復で ' + $chainIds + ' を順に送信') }
# API 別のスレッド数と、その決め方（自動 = リトルの法則による算出: 計算式と、使った設定値・指定元 / 手動 = APIxx_THREADS の値）
$nAuto = 0
$nMan = 0
$nOff = 0
$nM00 = 0
foreach ($api in $apis) {
    if ($sendOn -and -not $api.Sel) { continue }
    if ($api.Mode -eq '自動') { $nAuto++ } elseif ($api.Mode -eq '指定') { $nMan++ } elseif ($api.Mode -eq 'M00で実行') { $nM00++ } else { $nOff++ }
}
if ($chainOn) { if ($chainRate -le 0) { $nOff++ } elseif ($chainOv -gt 0) { $nMan++ } else { $nAuto++ } }
Say '--- API別 スレッド数（開始時に起動するスレッド数と、その決め方） ---'
$manKeys = 'APIxx_THREADS'
if ($chainOn) { $manKeys += '・M00_THREADS' }
$line = '  設定方法        : 自動（リトルの法則で算出）' + $nAuto + ' 件 ／ 手動（' + $manKeys + ' で指定）' + $nMan + ' 件 ／ 起動しない（送信量 0・無効）' + $nOff + ' 件'
if ($nM00 -gt 0) { $line += ' ／ M00 で実行 ' + $nM00 + ' 件' }
Say $line
Say '  リトルの法則    : 同時に処理中の件数 L = 到着率 λ[件/s] × 1 件の処理時間 W[秒]（1 スレッドは同時に 1 件を処理するため、L 本のスレッドが必要）'
Say '  自動の計算式    : スレッド数 = 切り上げ( 送信量[件/s] × 最大負荷倍率 × 設計応答時間[秒] × 安全係数 )。THREAD_MIN 未満の場合は THREAD_MIN'
Say '                    （λ = 送信量 × 最大負荷倍率 ／ W = 設計応答時間 × 安全係数 ／ 送信量[件/s] = APIxx_RATE_PH[件/時] ÷ 3600。APIxx_RATE_PH の既定は API一覧の送信量）'
if ((Get-PropText 'LOAD_FACTORS') -eq '') { $line = '  最大負荷倍率    : LOAD_FACTORS 未指定のため PATTERN=' + $pattern + ' の既定 ' + [string]$pre[1] + ' →' }
else { $line = '  最大負荷倍率    : ' + (Get-PropRef 'LOAD_FACTORS') + ' →' }
if ($hasM) { $line += ' 計測 ' + (Format-Short $maxFM) + '（最大値）' }
if ($hasM -and $hasB) { $line += ' ／' }
if ($hasB) {
    $line += ' 背景 ' + (Format-Short $maxFB) + '（' + (Get-PropRef 'BG_SCALE_MODE')
    if ($bgMode -eq 'fixed') { $line += ': 1 段目の値）' } else { $line += ': 最大値）' }
}
Say $line
$line = '  設計応答時間    :'
if ($hasM) { $line += ' 計測 ' + (Format-Short $rtM) + ' 秒（' + (Get-PropRef 'DESIGN_RT_SEC_M') + '）' }
if ($hasM -and $hasB) { $line += ' ／' }
if ($hasB) { $line += ' 背景 ' + (Format-Short $rtB) + ' 秒（' + (Get-PropRef 'DESIGN_RT_SEC_B') + '）' }
Say $line
Say ('  安全係数        : ' + (Format-Short $safety) + '（' + (Get-PropRef 'THREAD_SAFETY') + '）')
Say ('  最小スレッド数  : ' + $tmin + '（' + (Get-PropRef 'THREAD_MIN') + '）')
Say ('  （[ ] は値の指定元: env・' + $patLabel + ' = 上の「プロパティ」のファイル ／ -q = 追加のプロパティファイル ／ -J = 実行時の -J ／ JMX = JMX の既定値）')
foreach ($api in $apis) {
    if ($sendOn -and -not $api.Sel) { continue }
    $cn = '計測'
    if ($api.Cat -ne 'M') { $cn = '背景' }
    $th = [string]$api.Threads
    if ($api.Mode -eq '自動') { $how = '自動（リトルの法則）: ' + (Get-CalcText $api.Rate $api.MaxF ((Format-Short $api.Rt) + '秒') $api.Prod) + (Get-RateText ($api.Id + '_RATE_PH')) }
    elseif ($api.Mode -eq '指定') {
        $how = '手動: ' + (Get-PropRef ($api.Id + '_THREADS')) + '（参考: 自動の場合は ' + $api.Auto + ' スレッド' + (Get-WmaxText $api.Threads ($api.Rate / 3600 * $api.MaxF) '') + '）' + (Get-RateText ($api.Id + '_RATE_PH'))
    }
    elseif ($api.Mode -eq '送信しない') { $how = '起動しない: 送信量 0（' + (Get-PropRef ($api.Id + '_RATE_PH')) + '）' }
    elseif ($api.Mode -eq '無効') { $how = '起動しない: API一覧で無効' }
    else { $how = 'M00 で実行（連続実行モード。スレッド数は M00 の行）'; $th = '-' }
    Say ([string]::Format($Inv, '  {0,-6} {1}  {2,5} スレッド  {3}', $api.Id, $cn, $th, $how))
}
if ($chainOn) {
    if ($chainRate -le 0) { $how = '起動しない: 送信量 0（' + (Get-PropRef ($chain[0].Id + '_RATE_PH')) + '）' }
    elseif ($chainOv -gt 0) {
        $how = '手動: ' + (Get-PropRef 'M00_THREADS') + '（参考: 自動の場合は ' + $chainAuto + ' スレッド' + (Get-WmaxText $thChain ($chainRate / 3600 * $maxFM) '1 反復の') + '）' + (Get-RateText ($chain[0].Id + '_RATE_PH'))
    }
    else { $how = '自動（リトルの法則）: ' + (Get-CalcText $chainRate $maxFM ((Format-Short ($rtM * $chain.Count)) + '秒（' + (Format-Short $rtM) + '秒 × ' + $chain.Count + ' API）') $chainProd) + (Get-RateText ($chain[0].Id + '_RATE_PH')) }
    Say ([string]::Format($Inv, '  {0,-6} {1}  {2,5} スレッド  {3}', 'M00', '計測', $thChain, $how))
}
Say ([string]::Format($Inv, '  合計         {0,5} スレッド  （API のスレッドグループ {1} ＋ 負荷倍率コントローラ 1）', $sumTh, ($sumTh - 1)))
$hostKeys = New-Object System.Collections.Generic.List[string]
foreach ($k in $P.Keys) { if ($k -cmatch '^(.*_)?HOST(_[0-9]+)?$' -and -not $k.StartsWith('PERF_', [System.StringComparison]::Ordinal)) { $hostKeys.Add($k) } }
if ($hostKeys.Count -gt 0) {
    Say '--- 接続先（負荷をかける相手。実行する環境の値になっているか確認してください） ---'
    $hostKeys.Sort([System.StringComparer]::Ordinal)
    foreach ($k in $hostKeys) {
        $hp = $k.IndexOf('HOST', [System.StringComparison]::Ordinal)
        $pk = $k.Substring(0, $hp) + 'PROTOCOL' + $k.Substring($hp + 4)
        $ok = $k.Substring(0, $hp) + 'PORT' + $k.Substring($hp + 4)
        $line = '  ' + $k + ' = '
        if ($P.ContainsKey($pk) -and $P[$pk] -ne '') { $line += $P[$pk] + '://' }
        $line += $P[$k]
        if ($P.ContainsKey($ok) -and $P[$ok] -ne '') { $line += ':' + $P[$ok] }
        Say $line
    }
}
foreach ($w in $warns) { Say ('[警告] ' + $w) }
foreach ($e in $errs) { Say ('[入力エラー] ' + $e) }
$now = Get-Date
Say ('終了見込み        : ' + $now.AddSeconds($total).ToString('yyyy-MM-dd HH:mm:ss', $Inv) + ' ごろ（いま開始した場合。開始 ' + $now.ToString('yyyy-MM-dd HH:mm:ss', $Inv) + ' ＋ ' + (Format-Hms $total) + '）')
Say ('結果の出力先      : ' + [System.IO.Path]::Combine($baseDir, 'results') + '\' + $rp + '_<開始日時>\（終了後に zip にまとめます）')
# 実行モード: 本番（既定。デバッグログを書き出さない）/ デバッグ（--debug。1 リクエスト 1 行のデバッグログを書き出す）
if (-not $debugMode) {
    Say '実行モード        : 本番（デバッグログは書き出しません。リクエストごとの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダを確かめる場合は --debug を付けて実行）'
} elseif ($debugOk) {
    Say '実行モード        : デバッグ（--debug）。全リクエストの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダ（エラーの場合はエラー詳細も）を 1 リクエスト 1 行で書き出します'
    Say ([string]::Format($Inv, 'デバッグログ      : {0}\{1}_<開始日時>\debug_requests_{1}_<開始日時>.txt（想定 約 {2:F0} 行。実行中も追記されます）',
            [System.IO.Path]::Combine($baseDir, 'results'), $rp, $expect))
    if ($rp -ne 'P0') { Say '[注意] デバッグモードでは全リクエストを 1 行ずつ書き出すため、件数が多いとファイルが大きくなり、書き込みの負荷も試験の結果に影響します。入力データの確認は p0（疎通確認）で行うことをおすすめします' }
} else {
    Say '実行モード        : デバッグ（--debug）'
    Say '[エラー] この JMX にはデバッグログの出力処理（DEBUG_LOG）がありません（前の版の jmeter_api_tool で生成した JMX です）'
}
# 実行中の表示: JMX の C02 が、summary の行に続けて [監視] の行に API 別の Active スレッド数・送信量と定常状態への移行などを表示する
#   （jmeter_api_tool の前の版で生成した JMX には無い。プロパティ MONITOR_SEC があるかで確かめる）
if (-not $jmxText.Contains('MONITOR_SEC')) {
    Say '実行中の表示      : JMeter の summary の行（30 秒ごとの全体の集計）だけです（この JMX は前の版の jmeter_api_tool で生成したため、API 別の Active スレッド数・定常状態への移行は表示しません。generate で生成し直すと表示します）'
    if (-not $ssoOk) {
        Say '[エラー] この JMX には定常移行後の標準サマリー表示のみ（STEADY_SUMMARY_ONLY）の処理がありません（前の版の jmeter_api_tool で生成した JMX です）'
    }
} else {
    if ($monSec -gt 0) {
        Say ('実行中の表示      : JMeter の summary の行に続けて、[監視] の行に API 別の Active スレッド数（動作中のスレッド数）・送信量を ' + $monSec + ' 秒ごとに表示し、全スレッドの起動（●）・定常状態への移行（★）・評価区間の開始（◆）を表示します（' + (Get-PropRef 'MONITOR_SEC') + '）')
    } else {
        Say ('実行中の表示      : JMeter の summary の行と、[監視] の行に全スレッドの起動（●）・定常状態への移行（★）・評価区間の開始（◆）を表示します（API 別の定期の表示なし: ' + (Get-PropRef 'MONITOR_SEC') + '）')
    }
    if ($ssoOn) {
        if ($ssoOk) {
            Say ('定常移行後の表示  : JMeter CLI 標準の summary 表示のみ（画面描画負荷軽減のため、定常状態移行後の [監視] 拡張表示を省略します: ' + (Get-PropRef 'STEADY_SUMMARY_ONLY') + '）')
        } else {
            Say ('定常移行後の表示  : JMeter CLI 標準の summary 表示のみ（' + (Get-PropRef 'STEADY_SUMMARY_ONLY') + '）')
            Say '[エラー] この JMX には定常移行後の標準サマリー表示のみ（STEADY_SUMMARY_ONLY）の処理がありません（前の版の jmeter_api_tool で生成した JMX です）'
        }
    } else {
        Say '定常移行後の表示  : JMeter の summary 表示に続けて [監視] の拡張表示を行います（既定。定常状態移行後を標準サマリーのみにする場合は --steady-summary-only または -JSTEADY_SUMMARY_ONLY=true）'
    }
}
# ウォームアップ: 開始の確認の後、JMeter を起動する前に実行するか・使うファイル（props\ の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE）
if (-not $wuSet) {
    Say ('ウォームアップ    : 実行しません（props\' + $Stem + '_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE が未設定。設定すると、開始の確認の後、JMeter の前に warmup\ のスクリプトを実行します）')
} elseif (-not $wuOn) {
    $wuSetText = New-Object System.Collections.Generic.List[string]
    if ($cfgWuTarget -ne '') { $wuSetText.Add('WARMUP_TARGET_FILE=' + $cfgWuTarget) }
    if ($cfgWuRequest -ne '') { $wuSetText.Add('WARMUP_REQUEST_FILE=' + $cfgWuRequest) }
    Say ('ウォームアップ    : 実行しません（--no-warmup のため。props\' + $Stem + '_env.properties の設定: ' + [string]::Join(' ／ ', $wuSetText.ToArray()) + '）')
} else {
    Say 'ウォームアップ    : 実行します（開始の確認の後、JMeter を起動する前に warmup\warmup.ps1 を実行し、RESULT: OK の場合だけ性能試験を開始します。実行しない場合は --no-warmup を付けて実行）'
    if ($cfgWuTarget -ne '') {
        Say ('  対象の一覧      : ' + $cfgWuTarget + '（WARMUP_TARGET_FILE。接続先の名前解決・TCP 接続を、成功するまで繰り返して確認）')
    } elseif ([IO.File]::Exists([IO.Path]::Combine($wuDir, 'targets.txt'))) {
        Say '  対象の一覧      : warmup\targets.txt（WARMUP_TARGET_FILE は未設定のため、ウォームアップのスクリプトの既定のファイル）'
    } else {
        Say '  対象の一覧      : なし（WARMUP_TARGET_FILE は未設定。リクエストファイルの接続先だけを確認）'
    }
    if ($cfgWuRequest -ne '') {
        Say ('  リクエスト      : ' + $cfgWuRequest + '（WARMUP_REQUEST_FILE。HTTP リクエストを 1 回ずつ送り、ステータス 200 を確認）')
    } elseif ([IO.File]::Exists([IO.Path]::Combine($wuDir, 'requests.txt'))) {
        Say '  リクエスト      : warmup\requests.txt（WARMUP_REQUEST_FILE は未設定のため、ウォームアップのスクリプトの既定のファイル。HTTP リクエストを 1 回ずつ送り、ステータス 200 を確認）'
    } else {
        Say '  リクエスト      : なし（WARMUP_REQUEST_FILE は未設定。HTTP チェックはしません）'
    }
    foreach ($wuErr in $wuErrs) { Say ('[エラー] ' + $wuErr) }
}
# 終了後の Excel レポート（props\ の AUTO_REPORT・AUTO_REPORT_TOOL。-J でも指定できる）: 試験の終了後に jmeter_report.bat で作成するか・使う jmeter_report.bat
#   $arState: run = 作成する（jmeter_report.bat が見つかった）/ off = AUTO_REPORT=false / error = 設定の誤り（[警告]）/ notfound = 見つからない / nowin = Windows 以外
function Get-RunPropValue([string]$k) {
    # $P の値（props\・-q のファイルの値は \\ などの書き方を戻す。-J の値はそのまま）。未指定・空は ''
    if (-not $P.ContainsKey($k)) { return '' }
    $v = [string]$P[$k]
    if ([string]$PSrc[$k] -cne '-J') { $v = ConvertFrom-JavaPropText $v }
    return (Trim-OuterQuotes $v)
}
$arState = 'notfound'
$arTool = ''
$arWarn = ''
$arVal = (Get-RunPropValue 'AUTO_REPORT').ToLowerInvariant()
if ([System.IO.Path]::DirectorySeparatorChar -ne [char]'\') {
    $arState = 'nowin'
} elseif (@('false', '0', 'no', 'off') -contains $arVal) {
    $arState = 'off'
} elseif ($arVal -ne '' -and @('true', '1', 'yes', 'on') -notcontains $arVal) {
    $arState = 'error'
    $arWarn = (Get-PropRef 'AUTO_REPORT') + ' は true / false で指定してください（終了後の Excel レポートは作成しません）'
} else {
    $arToolCfg = Get-RunPropValue 'AUTO_REPORT_TOOL'
    if ($arToolCfg -ne '') {
        # JMX のフォルダからの相対パス、または絶対パス（ウォームアップのファイルと同じ規則）。フォルダを指定した場合は、その中の jmeter_report.bat
        $arCand = Resolve-WarmupPath $arToolCfg
        if ([System.IO.Directory]::Exists($arCand)) { $arCand = [System.IO.Path]::Combine($arCand, 'jmeter_report.bat') }
        if ([System.IO.File]::Exists($arCand)) {
            $arState = 'run'
            $arTool = [System.IO.Path]::GetFullPath($arCand)
        } else {
            $arState = 'error'
            $arWarn = 'AUTO_REPORT_TOOL の jmeter_report.bat がありません: ' + $arCand + '（' + (Get-PropRef 'AUTO_REPORT_TOOL') + '。終了後の Excel レポートは作成しません）'
        }
    } else {
        # 未指定: JMX のフォルダから上のフォルダへ順に、jmeter_report.bat と jmeter_report.ps1 があるフォルダを探す
        $arDir = $baseDir
        for ($arLv = 0; $arLv -lt 32 -and -not [string]::IsNullOrEmpty($arDir); $arLv++) {
            $arCand = [System.IO.Path]::Combine($arDir, 'jmeter_report.bat')
            if ([System.IO.File]::Exists($arCand) -and [System.IO.File]::Exists([System.IO.Path]::Combine($arDir, 'jmeter_report.ps1'))) {
                $arState = 'run'
                $arTool = $arCand
                break
            }
            $arDir = [System.IO.Path]::GetDirectoryName($arDir)
        }
    }
}
if ($arWarn -ne '') { Say ('[警告] ' + $arWarn) }
if ($arState -eq 'run') {
    Say ('終了後のレポート  : 作成します（試験の終了後に jmeter_report.bat で Excel レポートを結果フォルダに作成し、そのフォルダを開きます: ' + $arTool + '。作成しない場合は AUTO_REPORT=false）')
} elseif ($arState -eq 'off') {
    Say ('終了後のレポート  : 作成しません（' + (Get-PropRef 'AUTO_REPORT') + '。作成する場合は AUTO_REPORT=true）')
} elseif ($arState -eq 'error') {
    Say '終了後のレポート  : 作成しません（上の [警告] を確認してください）'
} elseif ($arState -eq 'nowin') {
    Say '終了後のレポート  : 作成しません（jmeter_report.bat は Windows でだけ実行できます）'
} else {
    Say ('終了後のレポート  : 作成しません（jmeter_report.bat が見つかりません。JMX のフォルダとその上のフォルダを探しました。作成する場合は props\' + $Stem + '_env.properties の AUTO_REPORT_TOOL に jmeter_report.bat の場所を書いてください）')
}
# 送信対象の絞り込み（SEND_ONLY を指定した場合）: JMX に絞り込みの処理（プロパティ SEND_ONLY）があるかを確かめる
#   （jmeter_api_tool の前の版で生成した JMX には無く、指定しても、すべての API を送信してしまうため）
$sendOk = (-not $sendOn) -or $jmxText.Contains('SEND_ONLY')
if (-not $sendOk) {
    Say '[エラー] この JMX には送信対象の絞り込み（SEND_ONLY）の処理がありません（前の版の jmeter_api_tool で生成した JMX です）'
}
# テストデータ（送信する API のデータファイル）があるかを確かめる
$headerDataDir = ''
if ($P.ContainsKey('HEADER_DATA_DIR')) { $headerDataDir = ([string]$P['HEADER_DATA_DIR']).Trim() }
if ($headerDataDir -ne '') {
    Say ('可変ヘッダのフォルダ: ' + $headerDataDir + '（User-ID などのヘッダ CSV は、定義のファイル名のままこのフォルダから読みます）')
}
$zeroPatterns = New-Object 'System.Collections.Generic.HashSet[string]'
foreach ($m in [regex]::Matches($jmxText, '(?m)^(API[A-Za-z0-9_]+_(?:DATA|HEADER)_FILE_[0-9]+)=.*?\} \(0\.0%\)')) {
    [void]$zeroPatterns.Add($m.Groups[1].Value)
}
foreach ($api in $apis) {
    if (-not $api.Enabled -or $api.Rate -le 0) { continue }
    $prefix = $api.Id + '_DATA_FILE'
    $keys = @(($api.Id + '_HEADER_FILE'), $prefix)
    for ($i = 1; $P.ContainsKey($prefix + '_' + $i); $i++) { $keys += ($prefix + '_' + $i); $keys += ($api.Id + '_HEADER_FILE_' + $i) }
    foreach ($k in $keys) {
        if (-not $P.ContainsKey($k) -or $zeroPatterns.Contains($k)) { continue }
        $dp = [string]$P[$k]
        if ($headerDataDir -ne '' -and $k -match '_HEADER_FILE(_[0-9]+)?$') {
            $hdrDir = ($headerDataDir -replace '\\', '/').Trim().TrimEnd('/')
            $hdrName = (($dp -replace '\\', '/') -split '/')[-1]
            if ($hdrDir -ne '' -and $hdrName -ne '') { $dp = $hdrDir + '/' + $hdrName }
        }
        if ($dp -eq '' -or $dp.Contains('${') -or $dp.Contains('\u') -or $dp.StartsWith('\\', [System.StringComparison]::Ordinal)) { continue }    # ${...} や \uXXXX（日本語のファイル名）を含むパスは確かめない
        try {
            $dfull = $dp.Replace('/', '\')
            if ($dfull -notmatch '^([A-Za-z]:|\\)') { $dfull = [System.IO.Path]::Combine($baseDir, $dfull) }
            if (-not [System.IO.File]::Exists($dfull)) { Say ('[警告] テストデータがありません: ' + $dfull + '（' + $k + '）') }
        } catch { }
    }
}
if ([string]$env:JAVA_HOME -eq '' -and [string]$env:JRE_HOME -eq '' -and $null -eq (Get-Command 'java.exe' -ErrorAction SilentlyContinue)) {
    Say '[警告] java が見つかりません（PATH または JAVA_HOME を設定してください）'
}
Say '=========================================================================='
if ($errs.Count -gt 0) {
    Write-Host '[ERROR] 入力値に誤りがあるため開始しません（上の [入力エラー] を確認し、props\ のファイルまたは -J の値を直してください）'
    exit 1
}
if (-not $debugOk) {
    Write-Host '[ERROR] --debug を指定しましたが、JMX にデバッグログの出力処理が無いため開始しません（generate で JMX を生成し直すか、--debug を付けずに実行してください）'
    exit 1
}
if (-not $sendOk) {
    Write-Host '[ERROR] SEND_ONLY を指定しましたが、JMX に送信対象の絞り込みの処理が無いため開始しません（generate で JMX を生成し直すか、SEND_ONLY を指定せずに実行してください）'
    exit 1
}
if (-not $ssoOk) {
    Write-Host '[ERROR] STEADY_SUMMARY_ONLY / --steady-summary-only を指定しましたが、JMX に定常移行後の標準サマリー表示のみの処理が無いため開始しません（generate で JMX を生成し直すか、指定を外して実行してください）'
    exit 1
}
if ($wuErrs.Count -gt 0) {
    Write-Host ('[ERROR] ウォームアップを実行できないため開始しません（上の [エラー] を確認し、ファイルを置くか props\' + $Stem + '_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE を直してください。ウォームアップを実行せずに開始する場合は --no-warmup）')
    exit 1
}
if ($planOnly) {
    Write-Host '（--plan のため、実行計画の表示だけで終了します。JMeter は起動していません）'
    exit 0
}

# ---- (2) 開始前の確認
if (-not $assumeYes) {
    $ans = ''
    # 質問は Write-Host で表示する（標準入力が閉じている場合、Read-Host -Prompt は質問を表示しない）
    Write-Host -NoNewline 'この内容で性能試験を開始しますか？ 開始する場合は y を入力して Enter [y/N]: '
    try { $ans = [string](Read-Host) } catch { $ans = '' }
    if ($null -eq $ans) { $ans = '' }    # 標準入力が閉じている（入力が無い）場合、Read-Host は null を返す
    $ans = $ans.Trim().ToLowerInvariant()
    if ($ans -ne 'y' -and $ans -ne 'yes') {
        Write-Host ''
        Write-Host '中止しました（JMeter は起動していません）。確認を省略して開始する場合は --yes を付けてください。'
        exit 2
    }
}

# ---- (2b) ウォームアップ（props\ の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE を設定した場合。RESULT: OK の場合だけ JMeter を起動する）
#   warmup.ps1 は別の PowerShell のプロセスで動かし、表示はこのウインドウにそのまま出す（終了コード: 0 = OK / 1 = RESULT: NG / 2 = 指定の誤り）
$wuResult = ''
if ($wuOn) {
    $wuArgs = New-Object System.Collections.Generic.List[string]
    foreach ($x in @('-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $wuScript)) { $wuArgs.Add($x) }
    if ($wuTargetFull -ne '') { $wuArgs.Add('-TargetFile'); $wuArgs.Add($wuTargetFull) }
    if ($wuRequestFull -ne '') { $wuArgs.Add('-RequestFile'); $wuArgs.Add($wuRequestFull) }
    Say ''
    Say ('ウォームアップ    : 開始 ' + (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $Inv) + '  ' + $wuPsExe + ' ' + [string]::Join(' ', $wuArgs.ToArray()))
    $wuStart = Get-Date
    $wuRc = -1
    $ErrorActionPreference = 'Continue'
    try {
        if ([System.IO.Path]::DirectorySeparatorChar -eq [char]'\') {
            $wuQuoted = New-Object System.Collections.Generic.List[string]
            foreach ($x in $wuArgs) { $wuQuoted.Add((Quote-WinArg $x)) }
            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = $wuPsExe
            $psi.Arguments = [string]::Join(' ', $wuQuoted.ToArray())
            $psi.WorkingDirectory = $ExecutionContext.SessionState.Path.CurrentFileSystemLocation.ProviderPath
            $psi.UseShellExecute = $false
            [Console]::Out.Flush()
            [Console]::Error.Flush()
            $proc = [System.Diagnostics.Process]::Start($psi)
            try {
                $proc.WaitForExit()
                $wuRc = [int]$proc.ExitCode
            } finally {
                $proc.Dispose()
            }
        } else {
            & $wuPsExe @wuArgs
            if ($null -ne $LASTEXITCODE) { $wuRc = [int]$LASTEXITCODE }
        }
    } catch {
        Write-Host ('[ERROR] ウォームアップを起動できません: ' + $_.Exception.Message)
    }
    $ErrorActionPreference = 'Stop'
    $wuSec = [long][Math]::Floor(((Get-Date) - $wuStart).TotalSeconds)
    if ($wuRc -ne 0) {
        if ($wuRc -eq 1) {
            Say ('ウォームアップ    : 失敗（RESULT: NG。確認に失敗した対象・リクエストがあります。終了コード 1・所要 ' + $wuSec + ' 秒）')
        } elseif ($wuRc -lt 0) {
            Say ('ウォームアップ    : 失敗（warmup.ps1 を起動できませんでした。所要 ' + $wuSec + ' 秒）')
        } else {
            Say ('ウォームアップ    : 失敗（終了コード ' + $wuRc + '。引数・対象の一覧ファイル・リクエストファイルの誤り、または必要なコマンドがありません。所要 ' + $wuSec + ' 秒）')
        }
        Write-Host '[ERROR] ウォームアップが成功しなかったため、性能試験を開始しません（JMeter は起動していません）。上のウォームアップの表示を確認してから、もう一度実行してください（ウォームアップを実行せずに開始する場合は --no-warmup）'
        exit 1
    }
    $wuResult = 'RESULT: OK（JMeter の前に実行。所要 ' + $wuSec + ' 秒）'
    Say ('ウォームアップ    : RESULT: OK（所要 ' + $wuSec + ' 秒）。性能試験を開始します')
}

# ---- (3) JMeter の実行
$startAt = Get-Date
$runBase = $rp + '_' + $startAt.ToString('yyyyMMdd_HHmmss', $Inv)
$runId = $runBase
$k = 2
$resultsDir = [IO.Path]::Combine($baseDir, 'results')
$pending = [IO.Path]::Combine($resultsDir, [IO.Path]::GetRandomFileName())
try {
    [void][IO.Directory]::CreateDirectory($pending)
    while ($true) {
        $out = [IO.Path]::Combine($resultsDir, $runId)
        if (-not [IO.File]::Exists($out + '.zip')) {
            try { [IO.Directory]::Move($pending, $out); break }
            catch [IO.IOException] { if (-not (Test-Path -LiteralPath $out)) { throw } }
        }
        $runId = $runBase + '_' + $k
        $k++
    }
} catch { Write-Host ('[ERROR] 結果フォルダを作成できません: ' + $resultsDir); exit 1 }
finally { if ([IO.Directory]::Exists($pending)) { [IO.Directory]::Delete($pending) } }
$jtl = [System.IO.Path]::Combine($out, ('result_' + $runId + '.jtl'))
$log = [System.IO.Path]::Combine($out, ('jmeter_' + $runId + '.log'))
$csv = [System.IO.Path]::Combine($out, ('perf_summary_' + $runId + '.csv'))
Say ''
Say ('開始: ' + $startAt.ToString('yyyy-MM-dd HH:mm:ss', $Inv) + '  RUN_ID=' + $runId + '  OUT=' + $out)
# デバッグモード: デバッグログの出力先を JMeter に渡す（-JDEBUG_LOG。本番モードは渡さない = 書き出さない）
$debugFile = ''
if ($debugMode) {
    $debugFile = [System.IO.Path]::Combine($out, ('debug_requests_' + $runId + '.txt'))
    Say ('デバッグログ      : ' + $debugFile)
    Write-Host ('  （1 リクエストごとに追記します。実行中は、別のウインドウで Get-Content -Path "' + $debugFile + '" -Wait -Tail 20 -Encoding UTF8 を実行すると確認できます）')
}
Write-Host ('  途中で止める場合は、別のウインドウで ' + $jmHome + '\bin\shutdown.cmd（実行中のリクエストの完了を待って停止。集計 CSV も出力）')
Write-Host '  を実行してください（Ctrl+C・ウインドウを閉じて止めると、集計 CSV・HTML レポート・zip は作られません）。'
Disable-ConsoleQuickEdit
if ($null -ne $script:OrigConsoleMode) {
    Write-Host '  （画面クリックによる描画停止を防ぐため、実行中はコンソールの簡易編集モードを一時無効化しています）'
}
Set-ConsolePhaseTitle ('[実行中] ' + $runId)
$runJmxPath = $jmxPath
$tmpJmxPath = ''
if ($sendOn) {
    $disTg = New-Object System.Collections.Generic.List[string]
    foreach ($api in $apis) {
        if (-not $api.Sel -or $api.Mode -eq 'M00で実行') { $disTg.Add('TG_' + $api.Id + '_') }
    }
    if ($thChain -le 0) { $disTg.Add('TG_M00_') }
    if ($disTg.Count -gt 0) {
        $tmpJmxPath = [System.IO.Path]::Combine($baseDir, ('.run_' + $runId + '__' + $JmxName))
        try {
            $jmxLines = $jmxText.Split([char]10)
            $sbJmx = New-Object System.Text.StringBuilder($jmxText.Length)
            for ($li = 0; $li -lt $jmxLines.Length; $li++) {
                $ln = $jmxLines[$li]
                if ($ln.IndexOf('<ThreadGroup ', [System.StringComparison]::Ordinal) -ge 0) {
                    foreach ($pfx in $disTg) {
                        if ($ln.IndexOf(('testname="' + $pfx), [System.StringComparison]::Ordinal) -ge 0) {
                            $ln = [regex]::Replace($ln, 'enabled="true"', 'enabled="false"', 1)
                            break
                        }
                    }
                }
                [void]$sbJmx.Append($ln)
                if ($li -lt $jmxLines.Length - 1) { [void]$sbJmx.Append([char]10) }
            }
            [System.IO.File]::WriteAllText($tmpJmxPath, $sbJmx.ToString(), $Utf8)
            $runJmxPath = $tmpJmxPath
        } catch {
            try { if ($tmpJmxPath -and [System.IO.File]::Exists($tmpJmxPath)) { [System.IO.File]::Delete($tmpJmxPath) } } catch { }
            $tmpJmxPath = ''
            $runJmxPath = $jmxPath
        }
    }
}
$cmd = New-Object System.Collections.Generic.List[string]
foreach ($x in @('-n', '-t', $runJmxPath, '-q', $envProps, '-q', $patProps, ('-JRUN_ID=' + $runId), ('-JRESULT_DIR=' + $out), ('-JJTL_FILE=' + $jtl))) { $cmd.Add($x) }
if ($debugMode) { $cmd.Add('-JDEBUG_LOG=' + $debugFile) }
$reportDir = [System.IO.Path]::Combine($out, 'report_all')
$htmlFile = [System.IO.Path]::Combine($reportDir, 'index.html')
foreach ($x in @('-l', $jtl, '-j', $log, '-e', '-o', $reportDir)) { $cmd.Add($x) }
# JMeter は相対指定の要素定義を起動フォルダから先に探す。未指定または無効なときだけ -J / -D で同梱定義を補う。
if ($useInstallHome) {
    $cmd.Add('-d'); $cmd.Add($jmHome)
    foreach ($x in (Get-JMeterAliasArgs $jargs $jmBin $jmAliases $envProps $patProps)) { $cmd.Add($x) }
}
if ($steadySummaryOnlyOpt) { $cmd.Add('-JSTEADY_SUMMARY_ONLY=true') }
foreach ($x in $jargs) { $cmd.Add($x) }
$cmdArr = $cmd.ToArray()
$rc = 1
$previousJvmArgs = $env:JVM_ARGS
$ErrorActionPreference = 'Continue'
try {
    # jmeter.bat は継承した JMETER_BIN から ApacheJMeter.jar を選ぶ。選択した配布物の bin を末尾区切り付きで渡す。
    $env:JMETER_HOME = $jmHome
    $env:JMETER_BIN = $jmBin + [IO.Path]::DirectorySeparatorChar
    # コンソール出力が UTF-8 (CP65001) の環境では、Java の標準出力・標準エラーも UTF-8 にそろえる（文字化け・混在を防ぐ）
    if ([Console]::OutputEncoding.CodePage -eq 65001) {
        $curJvm = [string]$env:JVM_ARGS
        if ($curJvm -cnotmatch 'stdout\.encoding=') {
            $encJvm = '-Dsun.stdout.encoding=UTF-8 -Dsun.stderr.encoding=UTF-8 -Dstdout.encoding=UTF-8 -Dstderr.encoding=UTF-8'
            $env:JVM_ARGS = if ($curJvm) { $curJvm + ' ' + $encJvm } else { $encJvm }
        }
    }
    if ([System.IO.Path]::DirectorySeparatorChar -eq [char]'\') {
        $batArgs = New-Object System.Collections.Generic.List[string]
        $batArgs.Add((Quote-WinArg $jmBat))
        foreach ($x in $cmdArr) { $batArgs.Add((Quote-WinArg ([string]$x))) }
        $cmdExe = if ($env:ComSpec) { $env:ComSpec } else { 'cmd.exe' }
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $cmdExe
        $psi.Arguments = '/d /s /c "' + ($batArgs -join ' ') + '"'
        $psi.WorkingDirectory = $ExecutionContext.SessionState.Path.CurrentFileSystemLocation.ProviderPath
        $psi.UseShellExecute = $false
        $psi.RedirectStandardInput = $true
        [Console]::Out.Flush()
        [Console]::Error.Flush()
        $proc = [System.Diagnostics.Process]::Start($psi)
        # jmeter.bat が異常終了時に pause で永久待機しないよう標準入力を閉じる（JMeter -n は標準入力を使わない）
        try { $proc.StandardInput.Close() } catch { }
        try {
            $progSec = 10
            $customProg = $false
            $progParsed = 0
            if ([int]::TryParse(([string]$env:PERF_PROGRESS_SEC).Trim(), [ref]$progParsed) -and $progParsed -ge 1 -and $progParsed -le 300) {
                $progSec = $progParsed
                $customProg = $true
            }
            $monBeatSec = if ($customProg) { $progSec } else { 20 }
            $strictUtf8 = New-Object System.Text.UTF8Encoding($false, $true)
            $cp932Enc = $null
            try { $cp932Enc = [System.Text.Encoding]::GetEncoding(932) } catch { }
            [long]$logOffset = 0
            [long]$lastJtlBytes = 0
            $wPhase = 0
            $phaseStartAt = $startAt
            $lastTickAt = $startAt
            $lastBeatAt = $startAt
            $lastDisplayAt = $startAt
            $steadyQuiet = $false
            while (-not $proc.WaitForExit(500)) {
                $tickNow = Get-Date
                if (($tickNow - $lastTickAt).TotalMilliseconds -lt 950) { continue }
                $lastTickAt = $tickNow
                $chunk = Read-LogDelta $log ([ref]$logOffset) $strictUtf8 $cp932Enc
                [long]$jtlBytes = 0
                try { if ([System.IO.File]::Exists($jtl)) { $jtlBytes = (New-Object System.IO.FileInfo($jtl)).Length } } catch { }
                $hasCsv = [System.IO.File]::Exists($csv)
                $hasHtml = [System.IO.File]::Exists($htmlFile)
                if ($chunk -ne '') {
                    if ($ssoOn -and -not $steadyQuiet -and $chunk.Contains('STEADY_SUMMARY_ONLY_ACTIVE')) {
                        $steadyQuiet = $true
                    }
                    if ($chunk.Contains('summary = ') -or $chunk.Contains('監視 ') -or $chunk.Contains('PERF 監視 ') -or $chunk.Contains('PERF [終了処理]')) {
                        $lastDisplayAt = $tickNow
                    }
                }
                $newPhase = $wPhase
                if ($newPhase -lt 1 -and ($jtlBytes -gt 0 -or ($chunk -ne '' -and ($chunk.Contains('Starting standalone test') -or $chunk.Contains('PERF 基準時刻T0=') -or $chunk.Contains('summary = '))))) {
                    $newPhase = 1
                }
                if ($newPhase -lt 2 -and $chunk -ne '' -and ($chunk.Contains('予定の全区間（') -or $chunk.Contains('試験を終了します:') -or $chunk.Contains('PERF [終了処理] スレッドの停止') -or $chunk.Contains('Asking threads to stop') -or $chunk.Contains('Stopping test'))) {
                    $newPhase = 2
                }
                if ($newPhase -lt 3 -and $chunk -ne '' -and ($chunk.Contains('Starting tearDown') -or $chunk.Contains('PERF [終了処理] 全スレッドが停止しました'))) {
                    $newPhase = 3
                }
                if ($newPhase -lt 4 -and ($hasCsv -or ($chunk -ne '' -and ($chunk.Contains('PERF [終了処理] 集計 CSV の出力が完了しました') -or $chunk.Contains('Start report generation') -or $chunk.Contains('Flushing result collector before report Generation') -or $chunk.Contains('Will generate dashboard in folder:') -or $chunk.Contains('Start data exporting'))))) {
                    $newPhase = 4
                }
                if ($newPhase -lt 5 -and (($chunk -ne '' -and ($chunk.Contains('End of report generation') -or $chunk.Contains('... end of run'))) -or ($hasHtml -and $newPhase -ge 4))) {
                    $newPhase = 5
                }
                if ($newPhase -ne $wPhase) {
                    $wPhase = $newPhase
                    $phaseStartAt = $tickNow
                    if ($wPhase -eq 2) {
                        Set-ConsolePhaseTitle ('[終了処理 1/4 スレッド停止待ち] ' + $runId)
                        Write-ProgressLine '[終了処理 1/4] スレッドの停止を待っています（実行中のリクエスト完了後に停止します）...'
                        $lastBeatAt = $tickNow; $lastDisplayAt = $tickNow
                    } elseif ($wPhase -eq 3) {
                        Set-ConsolePhaseTitle ('[終了処理 2/4 集計CSV出力] ' + $runId)
                        Write-ProgressLine '[終了処理 2/4] 全スレッドが停止しました。集計 CSV を出力しています...'
                        $lastBeatAt = $tickNow; $lastDisplayAt = $tickNow
                    } elseif ($wPhase -eq 4) {
                        Set-ConsolePhaseTitle ('[終了処理 3/4 HTMLレポート作成] ' + $runId)
                        Write-ProgressLine '[終了処理 3/4] HTML レポートを作成しています（JTL のサイズにより数十秒～数分かかります）...'
                        $lastBeatAt = $tickNow; $lastDisplayAt = $tickNow
                    } elseif ($wPhase -eq 5) {
                        Set-ConsolePhaseTitle ('[終了処理 4/4 JMeter終了待ち] ' + $runId)
                        Write-ProgressLine '[終了処理 4/4] HTML レポートの作成が完了しました。JMeter の終了を待っています...'
                        $lastBeatAt = $tickNow; $lastDisplayAt = $tickNow
                    }
                } else {
                    $elSec = [long][Math]::Floor(($tickNow - $startAt).TotalSeconds)
                    $pEl = [long][Math]::Floor(($tickNow - $phaseStartAt).TotalSeconds)
                    if ($wPhase -eq 0 -and ($tickNow - $lastBeatAt).TotalSeconds -ge $progSec) {
                        Write-ProgressLine ('起動中: JMeter の起動とテスト計画の読み込みを待っています（経過 ' + $elSec + ' 秒）...')
                        $lastBeatAt = $tickNow; $lastDisplayAt = $tickNow
                    } elseif ($wPhase -eq 1 -and -not $steadyQuiet -and ($tickNow - $lastDisplayAt).TotalSeconds -ge $monBeatSec -and ($tickNow - $lastBeatAt).TotalSeconds -ge $monBeatSec) {
                        $jtlKb = [long][Math]::Floor($jtlBytes / 1024)
                        $actTxt = if ($jtlBytes -gt $lastJtlBytes) { '送信継続中' } else { '実行中' }
                        Write-ProgressLine ('[実行中] 経過 ' + (Format-Hms $elSec) + ' ／ ' + $actTxt + '（JTL ' + $jtlKb + ' KB・JMeter 稼働中）')
                        $lastJtlBytes = $jtlBytes
                        $lastBeatAt = $tickNow; $lastDisplayAt = $tickNow
                    } elseif ($wPhase -ge 2 -and ($tickNow - $lastBeatAt).TotalSeconds -ge $progSec) {
                        if ($wPhase -eq 2) {
                            Write-ProgressLine ('[終了処理 1/4] スレッドの停止を待っています（経過 ' + $pEl + ' 秒・JMeter 稼働中）...')
                        } elseif ($wPhase -eq 3) {
                            Write-ProgressLine ('[終了処理 2/4] 集計 CSV を出力しています（経過 ' + $pEl + ' 秒・JMeter 稼働中）...')
                        } elseif ($wPhase -eq 4) {
                            $repCnt = 0
                            try { if ([System.IO.Directory]::Exists($reportDir)) { $repCnt = [System.IO.Directory]::GetFiles($reportDir, '*', [System.IO.SearchOption]::AllDirectories).Length } } catch { }
                            $repDetail = if ($repCnt -gt 0) { '出力済み ' + $repCnt + ' ファイル' } else { 'JTL 集計中' }
                            Write-ProgressLine ('[終了処理 3/4] HTML レポートを作成しています（経過 ' + $pEl + ' 秒・' + $repDetail + '）...')
                        } else {
                            Write-ProgressLine ('[終了処理 4/4] JMeter の終了を待っています（経過 ' + $pEl + ' 秒）...')
                        }
                        $lastBeatAt = $tickNow; $lastDisplayAt = $tickNow
                    }
                }
            }
            $rc = [int]$proc.ExitCode
        } finally {
            $proc.Dispose()
        }
    } else {
        & $jmBat @cmdArr
        if ($null -ne $LASTEXITCODE) { $rc = [int]$LASTEXITCODE }
    }
} catch {
    Write-Host ('[ERROR] JMeter を起動できません: ' + $_.Exception.Message)
} finally {
    if ($tmpJmxPath -ne '') { try { if ([System.IO.File]::Exists($tmpJmxPath)) { [System.IO.File]::Delete($tmpJmxPath) } } catch { } }
    $env:JMETER_BIN = $previousBin
    $env:JMETER_HOME = $previousHome
    $env:JVM_ARGS = $previousJvmArgs
}
$ErrorActionPreference = 'Stop'
$endAt = Get-Date
$elapsed = [long][Math]::Floor(($endAt - $startAt).TotalSeconds)
Write-ProgressLine ('JMeter が終了しました（終了コード ' + $rc + '・所要 ' + $elapsed + ' 秒）。実行結果を集計しています...')

# ---- (4) 実行結果の表示
Say ''
Say '==================== 性能試験 実行結果 ===================='
Say ('RUN_ID            : ' + $runId)
Say ('開始 ～ 終了      : ' + $startAt.ToString('yyyy-MM-dd HH:mm:ss', $Inv) + ' ～ ' + $endAt.ToString('yyyy-MM-dd HH:mm:ss', $Inv))
Say ('実行した所要時間  : ' + $elapsed + ' 秒 (' + (Format-Hms $elapsed) + ')  ※ 計画 ' + $total + ' 秒 (' + (Format-Hms $total) + ')。JMeter の起動・HTML レポートの作成時間を含みます')
Say ('JMeter の終了コード: ' + $rc)
if ($wuResult -ne '') { Say ('ウォームアップ    : ' + $wuResult) }
elseif ($wuSet -and -not $wuOn) { Say 'ウォームアップ    : 実行していません（--no-warmup）' }
if ($sendOn) { Say ('送信対象          : ' + $sendNote + '（集計 CSV・下の実績は、送信対象の API だけの集計です）') }
if ([System.IO.File]::Exists($csv)) {
    Say ('--- かけた負荷（実績。perf_summary_' + $runId + '.csv の【総合計】全API。EVAL = 評価区間） ---')
    $cnt = 0.0
    $err = 0.0
    $sec = 0.0
    $nOk = 0
    $nNg = 0
    $nOther = 0
    $ngList = New-Object System.Collections.Generic.List[string]
    $first = $true
    foreach ($line in [System.IO.File]::ReadAllLines($csv, $Utf8)) {
        if ($first) { $first = $false; continue }
        if ($line -eq '') { continue }
        $f = Split-CsvLine $line
        if ($f.Length -lt 25) { continue }
        if ($f[7] -ceq 'SUBTOTAL' -and $f[8] -ceq 'TOTAL') {
            Say ([string]::Format($Inv, '  ステージ{0} {1,-6} {2,6}秒  目標 {3,10}件/s  実績 {4,10}件/s  差 {5,7}%  件数 {6,9}  エラー {7,7} ({8}%)  平均 {9}ms  90%tile {10}ms  判定 {11}',
                    $f[2], $f[3], $f[6], $f[13], $f[16], (Get-Dash $f[17]), $f[15], $f[19], (Get-Dash $f[20]), (Get-Dash $f[21]), (Get-Dash $f[24]), $f[18]))
            $cnt += ConvertTo-Number $f[15]
            $err += ConvertTo-Number $f[19]
            $sec += ConvertTo-Number $f[6]
        } elseif ($f[7] -ceq 'API' -and $f[3] -ceq 'EVAL') {
            if ($f[18] -ceq 'OK') { $nOk++ }
            elseif ($f[18] -ceq 'NG') { $nNg++; $ngList.Add('ステージ' + $f[2] + ' ' + $f[8]) }
            else { $nOther++ }
        }
    }
    $errPct = 0.0
    if ($cnt -gt 0) { $errPct = $err * 100 / $cnt }
    $avgTps = 0.0
    if ($sec -gt 0) { $avgTps = $cnt / $sec }
    Say ([string]::Format($Inv, '  合計: 送信 {0:F0} 件 ／ エラー {1:F0} 件 ({2:F3}%) ／ 平均 {3:F4} 件/s（負荷をかけた時間 {4:F0} 秒 ({5})）', $cnt, $err, $errPct, $avgTps, $sec, (Format-Hms $sec)))
    $ngText = ''
    if ($nNg -gt 0) { $ngText = '（NG: ' + [string]::Join('、', $ngList.ToArray()) + '）' }
    Say ('  評価区間の送信量の判定（API 別）: OK ' + $nOk + ' 件 ／ NG ' + $nNg + ' 件 ／ 参考・対象外 ' + $nOther + ' 件' + $ngText)
} else {
    Say ('[警告] 集計 CSV（perf_summary_' + $runId + '.csv）がありません（開始前の停止・入力エラー・強制終了など）。' + $log + ' を確認してください')
}
$aliasError = $false
$oomError = $false
$reportError = $false
if ([System.IO.File]::Exists($log)) {
    $last = ''
    # 実行中の [監視] の出来事（JMX の C02 が jmeter.log に「PERF 監視 記号 内容」で残す: 試験の開始・全スレッドの起動・定常状態への移行 など）
    $monEvents = New-Object System.Collections.Generic.List[string]
    # jmeter.log の文字コードは Java の既定（日本語の Windows は MS932、Linux は多くが UTF-8）。UTF-8 として読めない場合は MS932 として読む
    $logEnc = $Utf8
    try { [void](New-Object System.Text.UTF8Encoding($false, $true)).GetString([System.IO.File]::ReadAllBytes($log)) } catch { try { $logEnc = [System.Text.Encoding]::GetEncoding(932) } catch { } }
    try {
        foreach ($line in [System.IO.File]::ReadLines($log, $logEnc)) {
            if ($line.Contains('CannotResolveClassException: jmeterTestPlan')) { $aliasError = $true }
            if ($line.Contains('OutOfMemoryError')) { $oomError = $true }
            if ($line.Contains('Error generating the report') -or $line.Contains('GenerationException')) { $reportError = $true }
            $sp = $line.IndexOf('summary = ', [System.StringComparison]::Ordinal)
            if ($sp -ge 0) { $last = $line.Substring($sp) }
            $mp = $line.IndexOf('PERF 監視 ', [System.StringComparison]::Ordinal)
            if ($mp -ge 0 -and $line.Length -ge 19 -and $monEvents.Count -lt 40) { $monEvents.Add('  ' + $line.Substring(0, 19) + '  ' + $line.Substring($mp + 8)) }
        }
    } catch { }
    if ($last -ne '') { Say ('JMeter の集計（全体）: ' + $last) }
    if ($monEvents.Count -gt 0) {
        Say '--- 立ち上がり・定常状態（jmeter.log の [監視] の出来事。● = 全スレッドが起動（Ramp-Up 完了） ／ ★ = 定常状態に移行 ／ ◆ = 評価区間の開始） ---'
        foreach ($ev in $monEvents) { Say $ev }
    }
}
# デバッグモード: デバッグログの場所・件数（OK / NG）と、API ごとの最初のリクエスト・NG の最初の 3 件を表示する
#   （リクエストの行 = 「送信時刻 | OK または NG | HTTP リクエストの名前 | …」。# で始まる行は説明・合計）
#   ※ PowerShell の変数名は大文字・小文字を区別しない（$P・$D などを上書きしない）ため、dbg を付けた名前にする
if ($debugMode) {
    if ([System.IO.File]::Exists($debugFile)) {
        Say '--- デバッグログ（--debug。1 リクエスト 1 行: 送信時刻 | 結果 | HTTP リクエストの名前 | メソッド URL | ステータス | レスポンスメッセージ | リクエストボディ | リクエストヘッダ | エラー） ---'
        Say ('  ファイル    : ' + $debugFile)
        $dbgRe = [regex]'^[0-9]{4}-[0-9]{2}-[0-9]{2} [0-9]{2}:[0-9]{2}:[0-9]{2}\.[0-9]{3} \| (OK|NG) \| '
        $dbgCount = 0
        $dbgNgCount = 0
        $dbgApiLines = New-Object System.Collections.Generic.List[string]
        $dbgNgLines = New-Object System.Collections.Generic.List[string]
        $dbgSeen = New-Object 'System.Collections.Generic.HashSet[string]'
        try {
            $dbgReader = New-Object System.IO.StreamReader($debugFile, $Utf8, $true)
            try {
                while ($null -ne ($dbgLine = $dbgReader.ReadLine())) {
                    if (-not $dbgRe.IsMatch($dbgLine)) { continue }
                    $dbgCount++
                    if ($dbgLine.Substring(23, 8) -ceq ' | NG | ') {
                        $dbgNgCount++
                        if ($dbgNgLines.Count -lt 3) { $dbgNgLines.Add($dbgLine) }
                    }
                    $dbgLabel = $dbgLine.Substring(31)
                    $dbgPos = $dbgLabel.IndexOf(' | ', [System.StringComparison]::Ordinal)
                    if ($dbgPos -ge 0) { $dbgLabel = $dbgLabel.Substring(0, $dbgPos) }
                    if ($dbgSeen.Add($dbgLabel) -and $dbgApiLines.Count -lt 20) { $dbgApiLines.Add($dbgLine) }
                }
            } finally {
                $dbgReader.Dispose()
            }
        } catch { }
        Say ('  件数        : ' + $dbgCount + ' 件（OK ' + ($dbgCount - $dbgNgCount) + ' 件 ／ NG ' + $dbgNgCount + ' 件）')
        if ($dbgSeen.Count -gt 0) {
            $dbgMore = ''
            if ($dbgSeen.Count -gt 20) { $dbgMore = '。先頭の 20 API を表示' }
            Say ('  API ごとの最初のリクエスト（' + $dbgSeen.Count + ' API' + $dbgMore + '）:')
            foreach ($dbgLine in $dbgApiLines) { Say ('    ' + $dbgLine) }
        }
        if ($dbgNgCount -gt 0) {
            Say ('  NG の最初の ' + $dbgNgLines.Count + ' 件（NG の行の一覧: Select-String -Path "' + $debugFile + '" -SimpleMatch '' | NG | '' -Encoding UTF8）:')
            foreach ($dbgLine in $dbgNgLines) { Say ('    ' + $dbgLine) }
        }
        Say ('  全件の確認  : notepad "' + $debugFile + '"')
    } else {
        Say ('[警告] デバッグログがありません: ' + $debugFile + '（HTTP リクエストを 1 件も送信していないか、JMX の「任意_デバッグログ」が無効になっています）')
    }
}
Say ('--- 結果ファイル（' + $out + '） ---')
if ([System.IO.File]::Exists($csv)) { Say ('  集計CSV     : ' + $csv) }
$html = [System.IO.Path]::Combine($out, 'report_all', 'index.html')
if ([System.IO.File]::Exists($html)) { Say ('  HTMLレポート: ' + $html) }
if ([System.IO.File]::Exists($jtl)) { Say ('  JTL         : ' + $jtl) }
if ([System.IO.File]::Exists($log)) { Say ('  JMeter ログ : ' + $log) }
if ($debugMode -and [System.IO.File]::Exists($debugFile)) { Say ('  デバッグログ: ' + $debugFile) }
$cmds = [System.IO.Path]::Combine($out, ('perf_report_cmds_' + $runId + '.txt'))
if ([System.IO.File]::Exists($cmds)) { Say ('  区間別レポート作成コマンド: ' + $cmds) }
$status = 0
if ($aliasError) {
    Say ('[ERROR] JMeter が jmeterTestPlan の定義を読み込めません。配布物の ' + $jmAliases + ' と、設定で指定した saveservice_properties を確認してください。')
    $status = 1
}
if (-not [System.IO.File]::Exists($jtl)) {
    Say ('[ERROR] 結果ファイル（JTL）がありません。JMeter がテストを実行していません。上のメッセージと ' + $log + ' を確認してください')
    $status = 1
} elseif ($rc -ne 0) {
    Say ('[ERROR] JMeter がエラーで終了しました（終了コード ' + $rc + '）。' + $log + ' を確認してください')
    $status = $rc
} elseif ([IO.File]::Exists($log) -and (Select-String -LiteralPath $log -SimpleMatch 'API CSV input failed:' -Quiet)) {
    Say ('[ERROR] API の CSV 読み込みに失敗したため試験を中止しました: ' + $log)
    $status = 1
}
if ($oomError) {
    Say ('[ERROR] JMeter でメモリ不足（OutOfMemoryError）が発生しました。props\' + $Stem + '_env.properties の HEAP 設定または空きメモリを確認してください: ' + $log)
    if ($status -eq 0) { $status = 1 }
}
if ($reportError -and -not [System.IO.File]::Exists($html)) {
    Say ('[警告] HTML レポートの作成でエラーが発生しました（' + $log + ' を確認してください。集計 CSV・JTL が出力されていれば結果の確認は可能です）')
}
Say '============================================================'
try {
    [System.IO.File]::WriteAllText([System.IO.Path]::Combine($out, ('run_summary_' + $runId + '.txt')), $Summary.ToString(), (New-Object System.Text.UTF8Encoding($true)))
} catch { }

# ---- (5) 結果フォルダの zip（results\<RUN_ID>.zip。中身は <RUN_ID>\ フォルダごと）
if (-not [System.IO.File]::Exists($jtl)) {
    Write-Host '（テストを実行していないため、結果フォルダの zip は作成していません）'
} elseif ($noZip) {
    Write-Host '（--no-zip のため、結果フォルダの zip は作成していません）'
} else {
    $zipPath = [System.IO.Path]::Combine($baseDir, 'results', ($runId + '.zip'))
    $zipFiles = [System.IO.Directory]::GetFiles($out, '*', [System.IO.SearchOption]::AllDirectories)
    Set-ConsolePhaseTitle ('[ZIP作成中] ' + $runId)
    Write-Host ('結果フォルダを zip にまとめています（全 ' + $zipFiles.Length + ' ファイル）...')
    try { [Console]::Out.Flush() } catch { }
    $zipOk = $false
    try {
        try { Add-Type -AssemblyName System.IO.Compression } catch { }
        try { Add-Type -AssemblyName System.IO.Compression.FileSystem } catch { }
        if ([System.IO.File]::Exists($zipPath)) { [System.IO.File]::Delete($zipPath) }
        $zip = [System.IO.Compression.ZipFile]::Open($zipPath, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            $zipIdx = 0
            $zipLastBeat = Get-Date
            foreach ($file in $zipFiles) {
                $zipIdx++
                $entry = $runId + '/' + $file.Substring($out.Length).TrimStart($SepChars).Replace('\', '/')
                [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $file, $entry, [System.IO.Compression.CompressionLevel]::Optimal)
                if (((Get-Date) - $zipLastBeat).TotalSeconds -ge 5) {
                    Write-ProgressLine ('zip 作成中（' + $zipIdx + ' / ' + $zipFiles.Length + ' ファイル）...')
                    $zipLastBeat = Get-Date
                }
            }
        } finally {
            $zip.Dispose()
        }
        $zipOk = $true
    } catch {
        Write-Host ('[警告] 結果フォルダの zip を作成できません（ディスクの空き容量・書き込み権限を確認してください）: ' + $zipPath + '（' + $_.Exception.Message + '）')
        try { if ([System.IO.File]::Exists($zipPath)) { [System.IO.File]::Delete($zipPath) } } catch { }
    }
    if ($zipOk) {
        $mb = (New-Object System.IO.FileInfo($zipPath)).Length / 1048576
        Write-Host ('結果のアーカイブ  : ' + $zipPath + '（' + (Format-Num '{0:F1}' $mb) + ' MB。中身は ' + $runId + '\ フォルダ）')
        if ($arState -eq 'off' -or $arState -eq 'nowin') { Write-Host ('  Excel レポート            : jmeter_report.bat -i "' + $out + '"') }
    }
}

# ---- (6) Excel レポート（AUTO_REPORT=true の場合。jmeter_report.bat -i <結果フォルダ> で結果フォルダに作成）と、レポートを出力したフォルダの表示
#   jmeter_report.bat は別のプロセスで動かし、表示はこのウインドウにそのまま出す（終了コード 0 = 作成した）。
#   フォルダは、対話型のコンソールで実行している場合だけエクスプローラーで開く（レポートのファイルを選んだ状態）。
#   環境変数 PERF_REPORT_OPEN_CMD を指定した場合は、エクスプローラーの代わりにそのコマンドを実行する（PERF_REPORT_DIR・PERF_REPORT_FILE を渡す）
function Invoke-ReportTool([string]$tool, [string[]]$toolArgs) {
    $rtParts = New-Object System.Collections.Generic.List[string]
    $rtParts.Add((Quote-WinArg $tool))
    foreach ($x in $toolArgs) { $rtParts.Add((Quote-WinArg $x)) }
    $rtPsi = New-Object System.Diagnostics.ProcessStartInfo
    $rtPsi.FileName = if ($env:ComSpec) { $env:ComSpec } else { 'cmd.exe' }
    $rtPsi.Arguments = '/d /s /c "' + ($rtParts -join ' ') + '"'
    $rtPsi.WorkingDirectory = $ExecutionContext.SessionState.Path.CurrentFileSystemLocation.ProviderPath
    $rtPsi.UseShellExecute = $false
    $rtPsi.RedirectStandardInput = $true
    try { [Console]::Out.Flush() } catch { }
    $rtProc = [System.Diagnostics.Process]::Start($rtPsi)
    # 入力を待つことがないよう標準入力を閉じる（-i を指定した jmeter_report.ps1 は入力を使わない）
    try { $rtProc.StandardInput.Close() } catch { }
    try {
        $rtProc.WaitForExit()
        return [int]$rtProc.ExitCode
    } finally {
        $rtProc.Dispose()
    }
}
function Open-ReportFolder([string]$dir, [string]$file) {
    $hook = [string]$env:PERF_REPORT_OPEN_CMD
    if ($hook -ne '') {
        $prevDir = $env:PERF_REPORT_DIR
        $prevFile = $env:PERF_REPORT_FILE
        try {
            $env:PERF_REPORT_DIR = $dir
            $env:PERF_REPORT_FILE = $file
            $hpsi = New-Object System.Diagnostics.ProcessStartInfo
            $hpsi.FileName = if ($env:ComSpec) { $env:ComSpec } else { 'cmd.exe' }
            $hpsi.Arguments = '/d /s /c "' + $hook + '"'
            $hpsi.WorkingDirectory = $baseDir
            $hpsi.UseShellExecute = $false
            $hp = [System.Diagnostics.Process]::Start($hpsi)
            try { [void]$hp.WaitForExit(10000) } finally { $hp.Dispose() }
            Write-Host ('レポートのフォルダ: ' + $dir + '（フォルダを開きました）')
        } catch {
            Write-Host ('[警告] レポートのフォルダを開けませんでした（' + $_.Exception.Message + '）: ' + $dir)
        } finally {
            $env:PERF_REPORT_DIR = $prevDir
            $env:PERF_REPORT_FILE = $prevFile
        }
        return
    }
    $canOpen = $false
    try { $canOpen = [Environment]::UserInteractive -and -not [Console]::IsInputRedirected } catch { $canOpen = $false }
    if (-not $canOpen) {
        Write-Host ('レポートのフォルダ: ' + $dir + '（対話型のコンソールではないため、フォルダは開いていません）')
        return
    }
    try {
        $epsi = New-Object System.Diagnostics.ProcessStartInfo
        $epsi.FileName = 'explorer.exe'
        if ($env:SystemRoot -and [System.IO.File]::Exists([System.IO.Path]::Combine($env:SystemRoot, 'explorer.exe'))) { $epsi.FileName = [System.IO.Path]::Combine($env:SystemRoot, 'explorer.exe') }
        $epsi.Arguments = '/select,"' + $file + '"'
        $epsi.UseShellExecute = $true
        $ep = [System.Diagnostics.Process]::Start($epsi)
        if ($null -ne $ep) { $ep.Dispose() }
        Write-Host ('レポートのフォルダ: ' + $dir + '（エクスプローラーで開きました）')
    } catch {
        Write-Host ('[警告] レポートのフォルダを開けませんでした（' + $_.Exception.Message + '）: ' + $dir)
    }
}
$arFailed = $false
if ($arState -eq 'run') {
    if (-not [System.IO.File]::Exists($jtl)) {
        Write-Host '（テストを実行していないため、Excel レポートは作成していません）'
    } else {
        $arFile = [System.IO.Path]::Combine($out, ('JMeter_Report_' + $runId + '.xlsx'))
        Set-ConsolePhaseTitle ('[レポート作成中] ' + $runId)
        Write-Host ''
        Write-Host ('Excel レポートを作成しています（AUTO_REPORT）: ' + $arTool + ' -i "' + $out + '"')
        $arRc = -1
        $ErrorActionPreference = 'Continue'
        try {
            $arRc = Invoke-ReportTool $arTool @('-i', $out, '-o', $arFile)
        } catch {
            Write-Host ('[ERROR] jmeter_report.bat を起動できません: ' + $_.Exception.Message)
        }
        $ErrorActionPreference = 'Stop'
        if ($arRc -eq 0 -and [System.IO.File]::Exists($arFile)) {
            Write-Host ('Excel レポート    : ' + $arFile)
            Open-ReportFolder $out $arFile
        } else {
            $arFailed = $true
            Write-Host ('[警告] Excel レポートを作成できませんでした（jmeter_report.bat の終了コード ' + $arRc + '）。上の表示を確認し、後から jmeter_report.bat -i "' + $out + '" を実行してください')
        }
    }
} elseif ([System.IO.File]::Exists($jtl)) {
    if ($arState -eq 'notfound') {
        Write-Host ('（jmeter_report.bat が見つからないため、Excel レポートは作成していません。作成する場合は jmeter_report.bat -i "' + $out + '" を実行してください）')
    } elseif ($arState -eq 'error') {
        Write-Host ('（AUTO_REPORT の設定に誤りがあるため、Excel レポートは作成していません（実行計画の [警告] を参照）。作成する場合は jmeter_report.bat -i "' + $out + '" を実行してください）')
    }
}
Write-Host ''
Write-Host '=========================================================================='
if ($status -eq 0) {
    Set-ConsolePhaseTitle ('[完了] ' + $runId)
    if ($arFailed) {
        Write-Host '[完了] 性能試験は正常に終了しました（終了コード 0）。ただし、Excel レポートは作成できませんでした（上の [警告] を確認してください）。'
    } else {
        Write-Host '[完了] すべての処理が正常に終了しました（終了コード 0）。'
    }
    Write-Host '       このコンソールは閉じて大丈夫です。'
} else {
    Set-ConsolePhaseTitle ('[エラー終了] ' + $runId)
    Write-Host ('[終了] 処理は終了しましたが、エラーが発生しています（終了コード ' + $status + '）。')
    Write-Host '       上のメッセージとログを確認のうえ、このコンソールを閉じてください。'
}
Write-Host '=========================================================================='
try { [Console]::Out.Flush() } catch { }
exit $status
} finally {
    Restore-ConsoleQuickEdit
    $env:HEAP = $previousHeap
    $env:PATH = $previousPath
    $env:JAVA_HOME = $previousJavaHome
    $env:JMETER_BIN = $previousBin
    $env:JMETER_HOME = $previousHome
}
