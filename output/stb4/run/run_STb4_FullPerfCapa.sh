#!/usr/bin/env bash
# =====================================================================
# 性能試験 実行スクリプト（Linux / Git Bash 用。jmeter_api_tool 1.5.0 で生成）
#   JMX    : STb4_FullPerfCapa.jmx（テスト計画の名前・API・送信量は、実行時にこの JMX から読み取る）
#   使い方 : ./run/run_STb4_FullPerfCapa.sh p0|p1|p2|p3 [-y|--yes] [--plan] [--no-zip] [--debug] [--no-warmup] [--steady-summary-only] [追加のJMeterオプション ...]
#   例     : ./run/run_STb4_FullPerfCapa.sh p1
#            ./run/run_STb4_FullPerfCapa.sh p3 -JLOAD_FACTORS=1.0,1.25,1.5,1.75     # 段階を追加
#            ./run/run_STb4_FullPerfCapa.sh p1 -JHOLD_SEC=1800                      # 定常を30分に短縮
#            ./run/run_STb4_FullPerfCapa.sh p1 --plan                               # 実行計画の表示だけ（JMeter は起動しない）
#            ./run/run_STb4_FullPerfCapa.sh p0 --debug                              # デバッグモード（リクエストごとの URL・ステータス・レスポンス・ボディ・ヘッダを書き出す）
#            ./run/run_STb4_FullPerfCapa.sh p1 -JSEND_ONLY=M                        # 送信対象の絞り込み（計測 API だけを送信・集計する。下記）
#            ./run/run_STb4_FullPerfCapa.sh p1 --no-warmup                          # 開始前のウォームアップを実行しない（下記）
#            ./run/run_STb4_FullPerfCapa.sh p1 --steady-summary-only                # 定常状態移行後は JMeter CLI 標準のサマリー表示のみにする（画面描画負荷の軽減）
#            nohup ./run/run_STb4_FullPerfCapa.sh p2 --yes > console.log 2>&1 &     # 確認を省略し、端末を閉じても続ける
#   流れ   : (1) 実行計画（所要時間・負荷・送信する API・API 別のスレッド数とその決め方・接続先・ウォームアップ）を表示 → (2) y を入力すると開始
#            → (2b) ウォームアップ（設定した場合だけ。RESULT: OK の場合だけ次へ）→ (3) JMeter を実行
#            → (4) 実行結果（実際の所要時間・かけた負荷）を表示 → (5) 結果フォルダを zip にまとめてパスを表示
#   実行中の表示: JMeter の summary の行（30 秒ごとの全体の集計）に続けて、JMX の C02（実行中の状況表示）が [監視] の行に、
#            API 別の Active スレッド数（動作中のスレッド数）・起動待ち・終了したスレッド数・動作中の API の数・送信量（目標との比）を MONITOR_SEC 秒ごと（既定 30 秒）に表示し、
#            試験の開始・全スレッドの起動（●）・定常状態への移行（★）・評価区間の開始（◆）・段階間 Ramp-Up の開始（▲）を起きたときに表示する。
#            間隔は -JMONITOR_SEC=60 のように変更できる（0 = API 別の定期の表示をしない）。終了後の実行結果にも、定常状態への移行などの時刻を表示する
#   このスクリプトのオプション（JMeter には渡さない）:
#     -y, --yes : 開始前の確認（y/N）を省略する（環境変数 PERF_YES=1 でも同じ）
#     --plan    : 実行計画を表示して終了する
#     --no-zip  : 終了後に結果フォルダの zip を作らない（環境変数 PERF_NO_ZIP=1 でも同じ）
#     --debug   : デバッグモード（環境変数 PERF_DEBUG=1 でも同じ。指定しない場合は本番モードで、デバッグログは書き出さない）。
#                 全リクエストの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダ（エラーの場合はエラー詳細も）を、
#                 応答を受け取るたびに 1 リクエスト 1 行で results/<RUN_ID>/debug_requests_<RUN_ID>.txt に書き出す
#                 （実行中も tail -f で確認できる。終了後の実行結果に、ファイルの場所・件数・API ごとの最初の行を表示する）
#     --no-warmup : 開始前のウォームアップを実行しない（環境変数 PERF_NO_WARMUP=1 でも同じ。下記のウォームアップを設定している場合に使う）
#     --steady-summary-only : 定常状態への移行後は JMeter CLI 標準のサマリー表示のみにする（環境変数 PERF_STEADY_SUMMARY_ONLY=1 / -JSTEADY_SUMMARY_ONLY=true でも同じ）
#   ウォームアップ（props/STb4_FullPerfCapa_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE。設定 warmup_target_file / warmup_request_file）:
#     どちらかを設定すると、開始の確認（y）の後、JMeter を起動する前に warmup/warmup.sh（Git Bash では Windows 用の warmup/warmup.ps1）を
#     実行し、RESULT: OK（終了コード 0）の場合だけ性能試験を開始する（失敗した場合は JMeter を起動せずに終了コード 1 で終わる）。
#     WARMUP_TARGET_FILE = 対象の一覧（warmup.sh -f。接続先の名前解決・TCP 接続を確認）／ WARMUP_REQUEST_FILE = HTTP チェックの
#     リクエストファイル（warmup.sh -r。各リクエストを 1 回ずつ送り、ステータス 200 を確認）。JMX のフォルダからの相対パス、または絶対パス。
#     両方とも未設定（# のまま）の場合は実行しない。設定していても --no-warmup を付けると実行しない。実行計画の「ウォームアップ」の行に表示する
#   送信対象の絞り込み（JMeter のプロパティ SEND_ONLY。-JSEND_ONLY=条件 または props/ のファイルで指定する。未指定 = すべての API を送信）:
#     条件 = API番号（API01 等）／ APIラベル ／ 集計グループ（IN / SF など）／ 負荷区分（M = 計測 / B = 背景）／ 集計グループ:負荷区分（IN:M など）。カンマ区切りで並べられる。
#     条件のどれかに当てはまる API だけを送信し、ログ・JTL・監視・集計（perf_summary）の対象にする（送信量を 0 にしなくても、送信する API を選べる）。
#     例: -JSEND_ONLY=API01（API01 のみ）  -JSEND_ONLY=API02（API02 のみ）  -JSEND_ONLY=B（背景 API のみ）  -JSEND_ONLY=IN:M（IN の計測 API）
#     SEND_ONLY 指定時は、実行計画・ログ・JTL・監視・集計 CSV のすべてを対象 API のみで出力する
#   JMeter : 環境変数 JMETER_HOME（既定 /opt/apache-jmeter-5.6.3）の bin/jmeter を使う
#            （Git Bash の例: export JMETER_HOME=/c/apache-jmeter-5.6.3）
#   結果   : results/<RUN_ID>/（JTL・jmeter.log・HTMLレポート・perf_summary_<RUN_ID>.csv など。--debug の場合は debug_requests_<RUN_ID>.txt も）
#            と results/<RUN_ID>.zip
#   終了コード: 0 = 正常 / 1 = エラー（引数・環境・入力値の誤り、ウォームアップの失敗、JMeter が実行できなかった）/ 2 = 確認で中止
#               / それ以外 = JMeter の終了コード
# =====================================================================
# sh run_STb4_FullPerfCapa.sh のように bash 以外のシェルで起動された場合は、bash で起動し直す（配列などの bash の機能を使うため）
if [ -z "${BASH_VERSION:-}" ]; then
  exec bash "$0" "$@"
fi
set -u
set -o pipefail

usage() {
  echo "使い方: $0 p0|p1|p2|p3 [-y|--yes] [--plan] [--no-zip] [--debug] [--no-warmup] [--steady-summary-only] [追加のJMeterオプション ...]"
  echo "  p0 = 疎通確認 / p1 = ピーク負荷 / p2 = ロングラン / p3 = 段階増加"
  echo "  -y, --yes : 開始前の確認（y/N）を省略する    --plan : 実行計画の表示だけ    --no-zip : zip を作らない"
  echo "  --debug   : デバッグモード（リクエストごとの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダを 1 行ずつテキストに書き出す）"
  echo "  --no-warmup : 開始前のウォームアップ（props/ の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE を設定した場合に実行）を実行しない"
  echo "  --steady-summary-only : 定常状態移行後は JMeter CLI 標準のサマリー表示のみにする（PERF_STEADY_SUMMARY_ONLY=1 / -JSTEADY_SUMMARY_ONLY=true でも同じ）"
  echo "  -JSEND_ONLY=条件 : 送信対象の絞り込み（条件 = API番号 / 集計グループ / M = 計測 / B = 背景 / 集計グループ:負荷区分。カンマ区切り。未指定 = すべての API）"
  echo "  -JHEADER_DATA_DIR=フォルダ : User-ID などの可変ヘッダ CSV を、定義のファイル名のままこのフォルダから一斉に読む"
  echo "  例: $0 p1    $0 p3 -JLOAD_FACTORS=1.0,1.25,1.5,1.75    $0 p1 --plan    $0 p0 --debug    $0 p1 -JSEND_ONLY=IN:M    $0 p1 --no-warmup"
}

# ---- 引数: 1 つ目のパターン（p0～p3）とこのスクリプトのオプション以外は、そのまま JMeter に渡す
KEY=""
ASSUME_YES="${PERF_YES:-0}"
NO_ZIP="${PERF_NO_ZIP:-0}"
DEBUG_MODE="${PERF_DEBUG:-0}"
NO_WARMUP="${PERF_NO_WARMUP:-0}"
STEADY_SUMMARY_ONLY_OPT="${PERF_STEADY_SUMMARY_ONLY:-0}"
PLAN_ONLY=0
JARGS=()
for a in "$@"; do
  case "$a" in
    -y|--yes)  ASSUME_YES=1 ;;
    --plan)    PLAN_ONLY=1 ;;
    --no-zip)  NO_ZIP=1 ;;
    --debug)   DEBUG_MODE=1 ;;
    --no-warmup) NO_WARMUP=1 ;;
    --steady-summary-only) STEADY_SUMMARY_ONLY_OPT=1 ;;
    -h|--help) usage; exit 0 ;;
    *) if [ -z "$KEY" ]; then KEY="$a"; else JARGS+=("$a"); fi ;;
  esac
done
if [ -z "$KEY" ]; then usage; exit 1; fi
case "$KEY" in
  p0|P0) PF=STb4_FullPerfCapa_p0_smoke.properties;   RP=P0 ;;
  p1|P1) PF=STb4_FullPerfCapa_p1_peak.properties;    RP=P1 ;;
  p2|P2) PF=STb4_FullPerfCapa_p2_longrun.properties; RP=P2 ;;
  p3|P3) PF=STb4_FullPerfCapa_p3_step.properties;    RP=P3 ;;
  *) echo "[ERROR] パターンは p0 / p1 / p2 / p3 で指定してください: $KEY"; usage; exit 1 ;;
esac

# ---- フォルダ・ファイル（Git Bash では、Java に渡せるように C:/... の形にそろえる）
BASE_DIR="$(cd "$(dirname "$0")/.." && pwd)"
IS_WIN=0
case "$(uname -s 2>/dev/null)" in
  MINGW*|MSYS*|CYGWIN*)
    IS_WIN=1
    if command -v cygpath >/dev/null 2>&1; then
      BASE_DIR="$(cygpath -m "$BASE_DIR")"
    fi ;;
esac
JMX="${BASE_DIR}/STb4_FullPerfCapa.jmx"
ENV_PROPS="${BASE_DIR}/props/STb4_FullPerfCapa_env.properties"
PAT_PROPS="${BASE_DIR}/props/${PF}"
for f in "$JMX" "$ENV_PROPS" "$PAT_PROPS"; do
  if [ ! -f "$f" ]; then echo "[ERROR] ファイルがありません: $f"; exit 1; fi
done
# props/STb4_FullPerfCapa_env.properties の環境変数設定（設定されている項目を起動時に適用。JAVA_HOME 未設定時は既存環境の JAVA_HOME を利用）
#   と、開始前のウォームアップのファイル（WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE）
_perf_env_lines=()
while IFS= read -r -d '' _pv; do
  _perf_env_lines+=("$_pv")
done < <(LC_ALL=C awk '
function hexval(s,   i, n, c, d) {
  n = 0
  for (i = 1; i <= length(s); i++) {
    c = tolower(substr(s, i, 1))
    d = index("0123456789abcdef", c) - 1
    if (d < 0) return -1
    n = n * 16 + d
  }
  return n
}
function utf8char(cp) {
  if (cp <= 0) return ""
  if (cp < 128) return sprintf("%c", cp)
  if (cp < 2048) return sprintf("%c%c", 192 + int(cp / 64), 128 + (cp % 64))
  if (cp < 65536) return sprintf("%c%c%c", 224 + int(cp / 4096), 128 + (int(cp / 64) % 64), 128 + (cp % 64))
  return sprintf("%c%c%c%c", 240 + int(cp / 262144), 128 + (int(cp / 4096) % 64), 128 + (int(cp / 64) % 64), 128 + (cp % 64))
}
function prop_unesc(s,   out, i, len, ch, nx, cp, lo) {
  out = ""; len = length(s); i = 1
  while (i <= len) {
    ch = substr(s, i, 1)
    if (ch != "\\" || i == len) { out = out ch; i++; continue }
    i++; nx = substr(s, i, 1)
    if (nx == "t") out = out "\t"
    else if (nx == "r") out = out "\r"
    else if (nx == "n") out = out "\n"
    else if (nx == "f") out = out "\f"
    else if (nx == "u" && i + 4 <= len) {
      cp = hexval(substr(s, i + 1, 4))
      if (cp >= 0) {
        i += 4
        if (cp >= 55296 && cp <= 56319 && i + 6 <= len && substr(s, i + 1, 2) == "\\u") {
          lo = hexval(substr(s, i + 3, 4))
          if (lo >= 56320 && lo <= 57343) {
            cp = 65536 + (cp - 55296) * 1024 + (lo - 56320)
            i += 6
          }
        }
        out = out utf8char(cp)
      } else out = out "u"
    } else out = out nx
    i++
  }
  return out
}
function trim_ws(s) { sub(/^[ \t\r]+/, "", s); sub(/[ \t\r]+$/, "", s); return s }
function strip_q(s) {
  s = trim_ws(s)
  if ((substr(s, 1, 1) == "\"" && substr(s, length(s), 1) == "\"") || (substr(s, 1, 1) == "\047" && substr(s, length(s), 1) == "\047")) {
    if (length(s) >= 2) s = substr(s, 2, length(s) - 2)
  }
  return trim_ws(s)
}
{
  line = $0; sub(/\r$/, "", line); sub(/^[ \t]+/, "", line)
  if (line == "" || line ~ /^[#!]/) next
  k = line; sub(/[ \t]*[=:].*$/, "", k)
  if (k == line || k == "") next
  v = substr(line, length(k) + 1); sub(/^[ \t]*[=:][ \t]*/, "", v)
  if (k == "JMETER_HOME" || k == "JAVA_HOME" || k == "ENV_PATH" || k == "HEAP" || k == "WARMUP_TARGET_FILE" || k == "WARMUP_REQUEST_FILE") E[k] = prop_unesc(v)
}
END {
  printf "%s%c%s%c%s%c%s%c", strip_q(E["JMETER_HOME"]), 0, strip_q(E["JAVA_HOME"]), 0, trim_ws(E["ENV_PATH"]), 0, strip_q(E["HEAP"]), 0
  printf "%s%c%s%c", strip_q(E["WARMUP_TARGET_FILE"]), 0, strip_q(E["WARMUP_REQUEST_FILE"]), 0
}
' "$ENV_PROPS")
_cfg_jhome="${_perf_env_lines[0]:-}"
_cfg_javahome="${_perf_env_lines[1]:-}"
_cfg_path="${_perf_env_lines[2]:-}"
_cfg_heap="${_perf_env_lines[3]:-}"
_cfg_wu_target="${_perf_env_lines[4]:-}"
_cfg_wu_request="${_perf_env_lines[5]:-}"
if [ -n "$_cfg_path" ]; then
  if [ "$IS_WIN" = "1" ]; then
    _cfg_path_norm="$(printf '%s\n' "$_cfg_path" | tr ';\r' '\n\n')"
  else
    _cfg_path_norm="$(printf '%s\n' "$_cfg_path" | tr ':;\r' '\n\n\n')"
  fi
  _path_prefix=""
  while IFS= read -r _pe; do
    _pe="${_pe#"${_pe%%[! 	]*}"}"
    _pe="${_pe%"${_pe##*[! 	]}"}"
    case "$_pe" in
      \"*\") [ "${#_pe}" -ge 2 ] && { _pe="${_pe#\"}"; _pe="${_pe%\"}"; } ;;
      \'*\') [ "${#_pe}" -ge 2 ] && { _pe="${_pe#\'}"; _pe="${_pe%\'}"; } ;;
    esac
    _pe="${_pe#"${_pe%%[! 	]*}"}"
    _pe="${_pe%"${_pe##*[! 	]}"}"
    [ -n "$_pe" ] || continue
    if [ "$IS_WIN" = "1" ] && command -v cygpath >/dev/null 2>&1; then
      _pe="$(cygpath -u "$_pe")"
    fi
    _path_prefix="${_path_prefix:+${_path_prefix}:}${_pe}"
  done <<EOF_ENVPATH
${_cfg_path_norm}
EOF_ENVPATH
  if [ -n "$_path_prefix" ]; then
    PATH="${_path_prefix}${PATH:+:${PATH}}"
    export PATH
  fi
fi
if [ -n "$_cfg_javahome" ]; then
  if [ "$IS_WIN" = "1" ] && command -v cygpath >/dev/null 2>&1; then
    _jh_clean="$(cygpath -m "$_cfg_javahome")"
  else
    _jh_clean="$_cfg_javahome"
  fi
  case "$_jh_clean" in
    /|?:|?:/) ;;
    *) _jh_clean="${_jh_clean%/}"; _jh_clean="${_jh_clean%\\}" ;;
  esac
  if [ "$IS_WIN" = "1" ] && command -v cygpath >/dev/null 2>&1; then
    _jh_bin_u="$(cygpath -u "${_jh_clean%/}/bin")"
  else
    _jh_bin_u="${_jh_clean%/}/bin"
  fi
  if [ ! -f "${_jh_clean%/}/bin/java" ] && [ ! -f "${_jh_clean%/}/bin/java.exe" ]; then
    echo "[ERROR] JAVA_HOME に java が見つかりません: $_cfg_javahome"
    exit 1
  fi
  export JAVA_HOME="$_jh_clean"
  PATH="${_jh_bin_u}${PATH:+:${PATH}}"
  export PATH
fi
if [ -n "$_cfg_jhome" ]; then
  JMETER_HOME="$_cfg_jhome"
fi
JMETER_HOME="${JMETER_HOME:-/opt/apache-jmeter-5.6.3}"
if [ "$IS_WIN" = "1" ] && command -v cygpath >/dev/null 2>&1; then
  JMETER_HOME="$(cygpath -m "$JMETER_HOME")"
fi
case "$JMETER_HOME" in
  /|?:|?:/) ;;
  *) JMETER_HOME="${JMETER_HOME%/}" ;;
esac
export JMETER_HOME
if [ ! -f "${JMETER_HOME}/bin/jmeter" ]; then
  echo "[ERROR] JMeter が見つかりません: ${JMETER_HOME}/bin/jmeter（環境変数 JMETER_HOME に JMeter のフォルダを設定してください。例: export JMETER_HOME=/opt/apache-jmeter-5.6.3）"
  exit 1
fi
LAUNCHER=("${JMETER_HOME}/bin/jmeter")
[ -x "${JMETER_HOME}/bin/jmeter" ] || LAUNCHER=(sh "${JMETER_HOME}/bin/jmeter")
get_system_mem_mb() {
  local ov="${PERF_TEST_MEM_MB:-}" k v _ t_kb=0 a_kb=0 f_kb=0
  if [[ "$ov" =~ ^[[:space:]]*([0-9]+)[[:space:]]*,[[:space:]]*([0-9]+)[[:space:]]*$ ]]; then
    printf '%s %s\n' "${BASH_REMATCH[1]}" "${BASH_REMATCH[2]}"
    return 0
  fi
  if [ -r /proc/meminfo ]; then
    while read -r k v _; do
      case "$k" in
        MemTotal:) t_kb="$v" ;;
        MemAvailable:) a_kb="$v" ;;
        MemFree:) f_kb="$v" ;;
      esac
    done < /proc/meminfo
    [ "$a_kb" -gt 0 ] 2>/dev/null || a_kb="$f_kb"
    printf '%d %d\n' "$((t_kb / 1024))" "$((a_kb / 1024))"
    return 0
  fi
  printf '0 0\n'
}
# JMeter のヒープ（設定ファイル / 環境変数 HEAP。未設定時は搭載・空きメモリに応じて自動調整、十分な空きがあれば 4GB）
HEAP_AUTO_NOTE=""
if [ -n "$_cfg_heap" ]; then
  HEAP="$_cfg_heap"
fi
if [ -z "${HEAP:-}" ]; then
  read -r _mem_tot _mem_avl < <(get_system_mem_mb)
  _mem_tot="${_mem_tot:-0}"; _mem_avl="${_mem_avl:-0}"
  if [ "$_mem_tot" -le 0 ] || { [ "$_mem_tot" -ge 8192 ] && [ "$_mem_avl" -ge 5120 ]; }; then
    HEAP='-Xms4g -Xmx4g -XX:MaxMetaspaceSize=512m'
  else
    _by_tot=$((_mem_tot * 50 / 100))
    _by_avl1=$((_mem_avl * 70 / 100))
    _by_avl2=$((_mem_avl - 384))
    _raw="$_by_tot"
    [ "$_by_avl1" -lt "$_raw" ] && _raw="$_by_avl1"
    [ "$_by_avl2" -lt "$_raw" ] && _raw="$_by_avl2"
    [ "$_raw" -lt 256 ] && _raw=256
    _xmx=$(( (_raw / 64) * 64 ))
    [ "$_xmx" -lt 256 ] && _xmx=256
    [ "$_xmx" -gt 4096 ] && _xmx=4096
    if [ "$_xmx" -le 1024 ]; then
      _xms=256
      [ "$_xms" -gt "$_xmx" ] && _xms="$_xmx"
    else
      _xms=$(( ((_xmx / 2) / 64) * 64 ))
      [ "$_xms" -lt 128 ] && _xms=128
    fi
    if [ "$_xmx" -lt 2048 ]; then _meta=256; else _meta=512; fi
    HEAP="-Xms${_xms}m -Xmx${_xmx}m -XX:MaxMetaspaceSize=${_meta}m"
    HEAP_AUTO_NOTE="。空きメモリ ${_mem_avl}MB / 総メモリ ${_mem_tot}MB に合わせて自動調整"
  fi
else
  case "$HEAP" in
    \"*\") [ "${#HEAP}" -ge 2 ] && { HEAP="${HEAP#\"}"; HEAP="${HEAP%\"}"; } ;;
    \'*\') [ "${#HEAP}" -ge 2 ] && { HEAP="${HEAP#\'}"; HEAP="${HEAP%\'}"; } ;;
  esac
  if [[ "$HEAP" =~ ^[0-9]+[mMgG]$ ]]; then
    HEAP="-Xms${HEAP} -Xmx${HEAP} -XX:MaxMetaspaceSize=256m"
  elif ! [[ "$HEAP" =~ ^-[^[:space:]].*$ ]] || [[ "$HEAP" == *$'\n'* ]] || [[ "$HEAP" == *$'\r'* ]]; then
    echo "[ERROR] HEAP の形式が不正です: $HEAP（例: 2g または -Xms4g -Xmx4g -XX:MaxMetaspaceSize=512m）"
    exit 1
  fi
fi
export HEAP

# ---- 開始前のウォームアップ（props/STb4_FullPerfCapa_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE のどちらかを設定した場合に、
#      開始の確認の後、JMeter を起動する前に warmup/ のスクリプトを実行する。--no-warmup / PERF_NO_WARMUP=1 の場合は実行しない）
#   Linux は warmup/warmup.sh（getent・timeout を使う）、Git Bash は getent が無いため Windows 用の warmup/warmup.ps1 を powershell.exe で実行する。
#   設定していない方のファイルは、ウォームアップのスクリプトの既定に従う（warmup/targets.txt・warmup/requests.txt があれば読む）
wu_full() {
  # $1 = props/ の値（JMX のフォルダからの相対パス、または絶対パス）→ フルパス（\ は / にそろえる）
  local p
  p="$(printf '%s' "$1" | tr '\\' '/')"
  case "$p" in /*|[A-Za-z]:*) ;; *) p="${BASE_DIR}/${p}" ;; esac
  printf '%s' "$p"
}
wu_win() {
  # Git Bash で powershell.exe に渡すパス（C:\... の形）
  if command -v cygpath >/dev/null 2>&1; then cygpath -w "$1"; else printf '%s' "$1"; fi
}
WU_DIR="${BASE_DIR}/warmup"
WU_SET=0
WU_ON=0
WU_ERRS=()
WU_SCRIPT=""
WU_TFULL=""
WU_RFULL=""
if [ -n "${_cfg_wu_target}${_cfg_wu_request}" ]; then WU_SET=1; fi
if [ "$WU_SET" = "1" ] && [ "$NO_WARMUP" != "1" ]; then
  WU_ON=1
  if [ "$IS_WIN" = "1" ]; then WU_SCRIPT="${WU_DIR}/warmup.ps1"; else WU_SCRIPT="${WU_DIR}/warmup.sh"; fi
  if [ -n "$_cfg_wu_target" ]; then WU_TFULL="$(wu_full "$_cfg_wu_target")"; fi
  if [ -n "$_cfg_wu_request" ]; then WU_RFULL="$(wu_full "$_cfg_wu_request")"; fi
  if [ ! -f "$WU_SCRIPT" ]; then WU_ERRS+=("ウォームアップのスクリプトがありません: ${WU_SCRIPT}（generate が JMX のフォルダの warmup/ に出力します）"); fi
  if [ -n "$WU_TFULL" ] && [ ! -f "$WU_TFULL" ]; then WU_ERRS+=("ウォームアップの対象の一覧ファイルがありません: ${WU_TFULL}（WARMUP_TARGET_FILE）"); fi
  if [ -n "$WU_RFULL" ] && [ ! -f "$WU_RFULL" ]; then WU_ERRS+=("ウォームアップのリクエストファイルがありません: ${WU_RFULL}（WARMUP_REQUEST_FILE）"); fi
  if [ "$IS_WIN" = "1" ] && ! command -v powershell.exe >/dev/null 2>&1; then
    WU_ERRS+=("powershell.exe が見つかりません（Git Bash では、ウォームアップに Windows 用の warmup/warmup.ps1 を使います）")
  fi
fi

# ---- 追加のJMeterオプションのうち、実行計画に関係するもの（-J名前=値 と -q ファイル）を読み取る
JOVR=""
QFILES=()
i=0
n=${#JARGS[@]}
while [ "$i" -lt "$n" ]; do
  a="${JARGS[$i]}"
  case "$a" in
    -J?*=*) JOVR="${JOVR}${a#-J}"$'\n' ;;
    -J|--jmeterproperty)
      if [ $((i + 1)) -lt "$n" ]; then JOVR="${JOVR}${JARGS[$((i + 1))]}"$'\n'; i=$((i + 1)); fi ;;
    -q|--addprop)
      if [ $((i + 1)) -lt "$n" ]; then
        if [ -f "${JARGS[$((i + 1))]}" ]; then QFILES+=("${JARGS[$((i + 1))]}"); fi
        i=$((i + 1))
      fi ;;
  esac
  i=$((i + 1))
done

hms() { printf '%d:%02d:%02d' $(($1 / 3600)) $((($1 % 3600) / 60)) $(($1 % 60)); }
SUMMARY=""
say() { printf '%s\n' "$*"; SUMMARY="${SUMMARY}$*"$'\n'; }

# ---- 実行計画の計算（JMX の S01 と同じ計算。優先順位: JMX の既定値 → -q（env → パターン → 追加）→ -J）
#   出力: 表示する行と、「#@名前=値」の行（TOTAL_SEC = 総実行秒数 / NERR = 入力エラーの件数 / EXPECT = 想定送信件数 /
#         SEND = 送信対象の絞り込み（SEND_ONLY）を指定した場合の説明 / DATA = 送信する API のデータファイル）
#   S[名前] = 値の指定元（env / p0～p3 = props/ のファイル（PERF_PL = パターンのファイルの p0～p3）、-q = 追加のファイル、
#             -J = 実行時の指定、JMX = JMX の既定値）
PLAN_OUT="$(PERF_JOVR="$JOVR" PERF_PL="p${RP#P}" PERF_SSO_OPT="$STEADY_SUMMARY_ONLY_OPT" PERF_BASE="$BASE_DIR" awk -v q="'" '
function trim(s) { sub(/^[ \t\r]+/, "", s); sub(/[ \t\r]+$/, "", s); return s }
function isnum(s) { return (s ~ /^[+-]?([0-9]+\.?[0-9]*|\.[0-9]+)([eE][+-]?[0-9]+)?$/) }
function numv(k, d,   x) {
  x = (k in P) ? trim(P[k]) : ""
  if (x == "") return d
  if (!isnum(x)) { ERR[++nerr] = k "=" x " は数値ではありません"; return d }
  return x + 0
}
function ceil9(x,   c) { x = x - 0.000000001; c = int(x); if (c < x) c++; return c }
function calcth(rate, maxf, rt,   c) {
  if (rate <= 0) return 0
  c = ceil9(rate / 3600 * maxf * rt * safety)
  return (c > tmin) ? c : tmin
}
# 値の表示:「名前=値 [指定元]」（値が空・未指定の場合は「名前 未指定のため既定値」）
function headerpath(k,   p, dir, name) {
  p = P[k]
  dir = rawv("HEADER_DATA_DIR")
  gsub(/\\/, "/", dir)
  sub(/[ \t\r]+$/, "", dir)
  sub(/^[ \t\r]+/, "", dir)
  sub(/\/+$/, "", dir)
  if (dir != "" && k ~ /_HEADER_FILE(_[0-9]+)?$/) {
    name = p
    gsub(/\\/, "/", name)
    sub(/^.*\//, "", name)
    if (name != "") p = dir "/" name
  }
  return p
}
function datafile(k) { if ((k in P) && P[k] != "" && !(k in ZERO)) print "#@DATA=" k "\t" headerpath(k) }

function csvat(line, idx,   i, n, c, fld, inq, col) {
  n = length(line); fld = ""; inq = 0; col = 1
  for (i = 1; i <= n; i++) {
    c = substr(line, i, 1)
    if (inq) {
      if (c == "\"") {
        if (substr(line, i + 1, 1) == "\"") { fld = fld "\""; i++ }
        else inq = 0
      } else fld = fld c
    } else if (c == "\"") inq = 1
    else if (c == ",") {
      if (col == idx) return fld
      col++; fld = ""
    } else fld = fld c
  }
  if (col == idx) return fld
  return ""
}
function csvtrim(s) { sub(/^[ \t\r]+/, "", s); sub(/[ \t\r]+$/, "", s); return s }
function useridbit(path,   full, base, hdr, line, i, n, name, col, val) {
  full = path
  gsub(/\\/, "/", full)
  if (full !~ /^\// && full !~ /^[A-Za-z]:/) {
    base = ENVIRON["PERF_BASE"]
    gsub(/\\/, "/", base)
    sub(/\/$/, "", base)
    if (base != "") full = base "/" full
  }
  if ((getline hdr < full) <= 0) { close(full); return "（ファイルがありません: " path "）" }
  sub(/^\xef\xbb\xbf/, "", hdr)
  sub(/\r$/, "", hdr)
  if ((getline line < full) <= 0) { close(full); return "（データ行がありません: " path "）" }
  close(full)
  sub(/\r$/, "", line)
  col = 0
  n = 0
  for (i = 1; i <= 40; i++) {
    name = csvtrim(csvat(hdr, i))
    if (name == "" && i > 1 && csvat(hdr, i) == "") break
    n = i
    if (name == "User-ID") { col = i; break }
  }
  if (col > 0) return csvtrim(csvat(line, col)) "（" path "）"
  name = csvtrim(csvat(hdr, 1))
  val = csvtrim(csvat(line, 1))
  if (name == "") return "（データ行がありません: " path "）"
  return "（列なし " name "=" val ": " path "）"
}
function useridline(id,   parts, hk, bit, n, a, b, list, tmp, na, nb) {
  parts = ""
  n = 0
  for (hk in P) if (hk == id "_HEADER_FILE" || hk ~ ("^" id "_HEADER_FILE_[0-9]+$")) list[++n] = hk
  for (a = 1; a <= n; a++) for (b = a + 1; b <= n; b++) {
    na = list[a]; sub(/^.*_HEADER_FILE_/, "", na); na = na + 0
    nb = list[b]; sub(/^.*_HEADER_FILE_/, "", nb); nb = nb + 0
    if (list[a] == id "_HEADER_FILE") na = 0
    if (list[b] == id "_HEADER_FILE") nb = 0
    if (nb < na) { tmp = list[a]; list[a] = list[b]; list[b] = tmp }
  }
  for (a = 1; a <= n; a++) {
    hk = list[a]
    if (P[hk] == "" || (hk in ZERO)) continue
    bit = useridbit(headerpath(hk))
    parts = (parts == "") ? bit : parts " / " bit
  }
  if (parts == "") return "         User-ID: （可変ヘッダ CSV なし）"
  return "         User-ID: " parts
}
function rawv(k) { return (k in P) ? trim(P[k]) : "" }
function pref(k) { return (rawv(k) == "") ? k " 未指定のため既定値" : k "=" rawv(k) " [" S[k] "]" }
# 数値を小数 4 桁までで表示する（末尾の 0 と小数点は付けない。例: 3 / 1.2 / 1.25）
function fnum(x,   s) { s = sprintf("%.4f", x); sub(/0+$/, "", s); sub(/\.$/, "", s); return s }
# リトルの法則による自動算出の式（送信量[件/s] × 最大負荷倍率 × 設計応答時間[秒] × 安全係数 = L → 切り上げ → 最小値）
function calctext(rate, maxf, rttext, prod,   c, s) {
  c = ceil9(prod)
  s = sprintf("%.4f件/s × %s × %s × %s = %.4f → 切り上げ %d", rate / 3600, fnum(maxf), rttext, fnum(safety), prod, c)
  if (c < tmin) s = s " → 最小値 " tmin "（THREAD_MIN）"
  return s
}
# 手動のスレッド数（th）で目標の送信量（λ = lam 件/s）を送れる応答時間の上限（リトルの法則を逆に使う: W = L ÷ λ）
function wmaxtext(th, lam, what) { return (lam > 0) ? " ／ " what "応答時間が " th " ÷ " sprintf("%.4f", lam) "件/s = " sprintf("%.2f", th / lam) " 秒以内なら目標の送信量を送れる" : "" }
# 送信量を props / -J で指定した場合は、その値と指定元（JMX の既定値 = API一覧の送信量 の場合は表示しない）
function ratetext(k) { return (rawv(k) != "" && S[k] != "JMX") ? "（送信量: " pref(k) "）" : "" }
function hms(sec) { return sprintf("%d:%02d:%02d", int(sec / 3600), int((sec % 3600) / 60), sec % 60) }
# 送信対象の絞り込み（SEND_ONLY）の負荷区分の語 → M（計測）/ B（背景）。それ以外は空文字
function catof(w,   u) {
  u = toupper(w)
  if (u == "M" || u == "MEAS" || w == "計測") return "M"
  if (u == "B" || u == "BG" || w == "背景") return "B"
  return ""
}
# 集計グループの表示名（なし = -）
function grpname(i) { return (AGRP[i] == "") ? "-" : AGRP[i] }
function xunesc(s) { gsub(/&apos;/, q, s); gsub(/&quot;/, "\"", s); gsub(/&lt;/, "<", s); gsub(/&gt;/, ">", s); gsub(/&amp;/, "\\&", s); return s }
mode == "jmx" {
  line = $0
  sub(/\r$/, "", line)
  if (plan == "" && (p = index(line, "<TestPlan ")) > 0) {
    rest = substr(line, p)
    p = index(rest, "testname=\"")
    if (p > 0) { rest = substr(rest, p + 10); e = index(rest, "\""); if (e > 0) plan = xunesc(substr(rest, 1, e - 1)) }
  }
  if (line ~ /^API[A-Za-z0-9_]+_(DATA|HEADER)_FILE_[0-9]+=.*\} \(0\.0%\)/) ZERO[substr(line, 1, index(line, "=") - 1)] = 1
  rest = line
  while ((p = index(rest, "${__P(")) > 0) {
    rest = substr(rest, p + 6)
    e = index(rest, ")")
    if (e == 0) break
    arg = substr(rest, 1, e - 1)
    c = index(arg, ",")
    if (c > 1) {
      name = substr(arg, 1, c - 1)
      val = substr(arg, c + 1)
      if (name ~ /^[A-Za-z0-9_.-]+$/ && !(name in D) && val !~ /[${(]/) {
        val = xunesc(val); gsub(/\\,/, ",", val); gsub(/\\\\/, "\\", val)
        D[name] = val
      }
    }
    rest = substr(rest, e + 1)
  }
  if (index(line, "def API_TABLE = [") > 0) { intab = 1; next }
  if (!intab) next
  t = line
  gsub(/&apos;/, q, t)
  if (t ~ /^[ \t]*\]/) { intab = 0; next }
  s = index(t, "[" q)
  if (s == 0) next
  t = substr(t, s + 2)
  e = index(t, q); if (e == 0) next
  id = substr(t, 1, e - 1); t = substr(t, e + 3)
  en = (substr(t, 1, 4) == "true") ? 1 : 0
  e = index(t, q); if (e == 0) next
  t = substr(t, e + 1)
  e = index(t, q); if (e == 0) next
  cat = substr(t, 1, e - 1); t = substr(t, e + 4)
  e = index(t, q); if (e == 0) next
  grp = substr(t, 1, e - 1); t = substr(t, e + 4)
  if (!match(t, /, [0-9.]+d?\],?[ \t]*$/)) next
  lab = substr(t, 1, RSTART - 2)
  rate = substr(t, RSTART + 2); sub(/d?\],?[ \t]*$/, "", rate)
  gsub(/\\\\/, "\\", lab)
  na++
  AID[na] = id; AEN[na] = en; ACAT[na] = (cat == "背景") ? "B" : "M"; ACATN[na] = cat; AGRP[na] = grp; ALAB[na] = lab; ADEF[na] = rate + 0
  next
}
mode == "props" {
  line = $0
  sub(/\r$/, "", line)
  sub(/^[ \t]+/, "", line)
  if (line == "" || line ~ /^[#!]/) next
  k = line
  sub(/[ \t]*[=:].*$/, "", k)
  if (k == line || k == "") next
  v = substr(line, length(k) + 1)
  sub(/^[ \t]*[=:][ \t]*/, "", v)
  P[k] = v
  S[k] = (src == "pat") ? ENVIRON["PERF_PL"] : src
  next
}
END {
  pl = ENVIRON["PERF_PL"]
  if (ENVIRON["PERF_SSO_OPT"] == "1") { P["STEADY_SUMMARY_ONLY"] = "true"; S["STEADY_SUMMARY_ONLY"] = "--steady-summary-only" }
  nj = split(ENVIRON["PERF_JOVR"], J, "\n")
  for (i = 1; i <= nj; i++) { e = index(J[i], "="); if (e > 1) { P[substr(J[i], 1, e - 1)] = substr(J[i], e + 1); S[substr(J[i], 1, e - 1)] = "-J" } }
  for (k in D) if (!(k in P)) { P[k] = D[k]; S[k] = "JMX" }
  nerr = nerr + 0; nwarn = 0
  if (na == 0) ERR[++nerr] = "JMX から API の定義（API_TABLE）を読み取れません（perf 構成の JMX ではないか、S01 のスクリプトが変更されています）"

  # 負荷パターンのプリセット（S01 と同じ値）
  PN["P0"] = "P0_SMOKE（疎通確認）";        PF_["P0"] = "0.1";          PR["P0"] = 60;  PH["P0"] = 240;   PS["P0"] = 30;  PT["P0"] = 60
  PN["P1"] = "P1_PEAK（ピーク負荷）";        PF_["P1"] = "1.0";          PR["P1"] = 600; PH["P1"] = 3600;  PS["P1"] = 300; PT["P1"] = 300
  PN["P2"] = "P2_LONGRUN（ロングラン）";     PF_["P2"] = "1.0";          PR["P2"] = 600; PH["P2"] = 10800; PS["P2"] = 300; PT["P2"] = 300
  PN["P3"] = "P3_STEP（高負荷・段階増加）";  PF_["P3"] = "1.0,1.25,1.5"; PR["P3"] = 600; PH["P3"] = 1800;  PS["P3"] = 300; PT["P3"] = 300
  pattern = toupper(trim(P["PATTERN"]))
  if (pattern == "") pattern = "P1"
  if (!(pattern in PN)) { ERR[++nerr] = "PATTERN=" pattern " は未定義です（P0/P1/P2/P3 のいずれかを指定）"; pattern = "P1" }

  fstr = trim(P["LOAD_FACTORS"])
  if (fstr == "") fstr = PF_[pattern]
  nt = split(fstr, T, /[,;\/ \t]+/)
  nf = 0
  for (i = 1; i <= nt; i++) {
    if (T[i] == "") continue
    if (!isnum(T[i])) { ERR[++nerr] = "LOAD_FACTORS の要素 " q T[i] q " は数値ではありません"; continue }
    F[++nf] = T[i] + 0
  }
  if (nf == 0) { ERR[++nerr] = "LOAD_FACTORS が空です"; nf = 1; F[1] = 1 }
  for (i = 1; i <= nf; i++) if (F[i] <= 0 || F[i] > 5) ERR[++nerr] = "負荷倍率 " F[i] " は範囲外です（0 < 倍率 ≦ 5）"
  rampup = int(numv("RAMPUP_SEC", PR[pattern]))
  hold = int(numv("HOLD_SEC", PH[pattern]))
  stepramp = int(numv("STEP_RAMP_SEC", PS[pattern]))
  settle = int(numv("SETTLE_SEC", PT[pattern]))
  if (rampup < 0) ERR[++nerr] = "RAMPUP_SEC=" rampup " は0以上を指定してください"
  if (hold <= 0) ERR[++nerr] = "HOLD_SEC=" hold " は1以上を指定してください"
  if (stepramp < 0) ERR[++nerr] = "STEP_RAMP_SEC=" stepramp " は0以上を指定してください"
  if (settle < 0) ERR[++nerr] = "SETTLE_SEC=" settle " は0以上を指定してください"
  if (hold > 0 && settle >= hold) { WARN[++nwarn] = "SETTLE_SEC(" settle ") が HOLD_SEC(" hold ") 以上のため 0 として扱います"; settle = 0 }
  if (rampup == 0) WARN[++nwarn] = "RAMPUP_SEC=0 のため全スレッドが同時に起動します（立ち上がりスパイクに注意）"
  # 実行中の状況表示の間隔（秒。JMX の C02 がコンソールに表示する。0 = API 別の定期の表示をしない）
  monsec = int(numv("MONITOR_SEC", 30))
  if (monsec < 0) ERR[++nerr] = "MONITOR_SEC=" monsec " は0以上を指定してください"
  ssoraw = trim(P["STEADY_SUMMARY_ONLY"]); ssolow = tolower(ssoraw); ssoon = 0
  if (ssolow == "" || ssolow == "false" || ssolow == "0" || ssolow == "off" || ssolow == "no") ssoon = 0
  else if (ssolow == "true" || ssolow == "1" || ssolow == "on" || ssolow == "yes") ssoon = 1
  else ERR[++nerr] = "STEADY_SUMMARY_ONLY=" ssoraw " は true / false のいずれかを指定してください"
  bgmode = tolower(trim(P["BG_SCALE_MODE"]))
  if (bgmode == "") bgmode = "follow"
  if (bgmode != "follow" && bgmode != "fixed") { ERR[++nerr] = "BG_SCALE_MODE=" bgmode " は follow / fixed のいずれかを指定してください"; bgmode = "follow" }
  measmode = tolower(trim(P["MEAS_MODE"]))
  if (measmode == "") measmode = "independent"
  if (measmode != "independent" && measmode != "chain") { ERR[++nerr] = "MEAS_MODE=" measmode " は independent / chain のいずれかを指定してください"; measmode = "independent" }

  maxfm = F[1]
  for (i = 2; i <= nf; i++) if (F[i] > maxfm) maxfm = F[i]
  maxfb = (bgmode == "fixed") ? F[1] : maxfm
  rtm = numv("DESIGN_RT_SEC_M", 3); rtb = numv("DESIGN_RT_SEC_B", 3); safety = numv("THREAD_SAFETY", 1.2); tmin = int(numv("THREAD_MIN", 2))
  if (rtm <= 0 || rtb <= 0 || safety <= 0) ERR[++nerr] = "DESIGN_RT_SEC_M / DESIGN_RT_SEC_B / THREAD_SAFETY は正の数を指定してください"
  if (tmin < 1) { WARN[++nwarn] = "THREAD_MIN は1以上とします"; tmin = 1 }
  # 送信対象の絞り込み（SEND_ONLY。S01 と同じ判定。未指定 = すべての API が送信対象）
  #   条件（カンマ区切り）のどれかに当てはまる API だけを送信・集計・出力の対象にする（ASEL[i] = 1）。
  #   条件 = API番号（API01 等）／ APIラベル ／ 集計グループ（- = なし）／ 負荷区分（M = 計測 / B = 背景）／ 集計グループ:負荷区分。* または空 = すべて
  nst = split(rawv("SEND_ONLY"), ST, /[,;\/+ \t]+/)
  nsel = 0
  for (i = 1; i <= nst; i++) if (ST[i] != "") SELT[++nsel] = ST[i]
  sendon = (nsel > 0) ? 1 : 0
  contlist = ""
  idhint = "-"
  if (na > 0) {
    if (na <= 4) {
      idhint = AID[1]
      for (i = 2; i <= na; i++) idhint = idhint " / " AID[i]
    } else {
      idhint = AID[1] "～" AID[na]
    }
  }
  for (i = 1; i <= na; i++) {
    gn = grpname(i)
    if (!(gn in GSEEN)) { GSEEN[gn] = 1; contlist = contlist ((contlist == "") ? "" : " / ") gn }
    ASEL[i] = sendon ? 0 : 1
  }
  for (si = 1; si <= nsel; si++) {
    tok = SELT[si]
    cpos = index(tok, ":")
    hit = 0
    if (cpos > 0) {
      sg = substr(tok, 1, cpos - 1); sc = substr(tok, cpos + 1)
      anyg = (sg == "" || sg == "*") ? 1 : 0
      anyc = (sc == "" || sc == "*") ? 1 : 0
      scat = anyc ? "" : catof(sc)
      if (!anyc && scat == "") { ERR[++nerr] = "SEND_ONLY の条件 " q tok q " の負荷区分 " q sc q " は M（計測）/ B（背景）のいずれかを指定してください（書き方: 集計グループ:負荷区分。例: IN:M）"; continue }
      for (i = 1; i <= na; i++) if ((anyg || toupper(grpname(i)) == toupper(sg)) && (anyc || ACAT[i] == scat)) { ASEL[i] = 1; hit++ }
    } else if (tok == "*") {
      for (i = 1; i <= na; i++) { ASEL[i] = 1; hit++ }
    } else if (catof(tok) != "") {
      scat = catof(tok)
      for (i = 1; i <= na; i++) if (ACAT[i] == scat) { ASEL[i] = 1; hit++ }
    } else {
      utok = toupper(tok)
      for (i = 1; i <= na; i++) {
        if (toupper(AID[i]) == utok || toupper(grpname(i)) == utok || toupper(ALAB[i]) == utok) { ASEL[i] = 1; hit++ }
      }
    }
    if (hit == 0) ERR[++nerr] = "SEND_ONLY の条件 " q tok q " に当てはまる API がありません（集計グループ: " contlist " ／ 負荷区分: M = 計測 / B = 背景 ／ 組み合わせ: 集計グループ:負荷区分 ／ API番号: " idhint "）"
  }
  nmeas = 0; nchain = 0; chainids = ""; chainlist = ""; nskip = 0; skiplist = ""
  for (i = 1; i <= na; i++) {
    ism = (ACAT[i] == "M")
    ART[i] = AEN[i] ? numv(AID[i] "_RATE_PH", ADEF[i]) : 0
    if (ART[i] < 0) ERR[++nerr] = AID[i] "_RATE_PH=" ART[i] " は0以上を指定してください"
    ov = int(numv(AID[i] "_THREADS", 0))
    # 送信対象外（SEND_ONLY の条件に当てはまらない）: 送信量 0 と同じ扱いにしてスレッドを起動しない
    if (AEN[i] && !ASEL[i]) ART[i] = 0
    # 算出の内訳（開始前の確認で表示）: 最大負荷倍率・設計応答時間・L（= 件/s × 倍率 × 応答時間 × 安全係数）・自動の値
    AMF[i] = ism ? maxfm : maxfb; ADRT[i] = ism ? rtm : rtb
    if (AEN[i] && ART[i] > 0) { APROD[i] = ART[i] / 3600 * AMF[i] * ADRT[i] * safety; AAUTO[i] = calcth(ART[i], AMF[i], ADRT[i]) }
    if (!AEN[i]) { ATH[i] = 0; AMODE[i] = "無効" }
    else if (!ASEL[i]) { ATH[i] = 0; AMODE[i] = "対象外" }
    else if (ART[i] <= 0) { ATH[i] = 0; AMODE[i] = "送信しない" }
    else if (ov > 0) { ATH[i] = ov; AMODE[i] = "指定" }
    else { ATH[i] = AAUTO[i]; AMODE[i] = "自動" }
    if (ism) {
      nmeas++
      if (AEN[i] && ASEL[i]) { nchain++; if (nchain == 1) { chainrate = ART[i]; chainfirst = AID[i] }; chainids = chainids ((nchain > 1) ? "→" : "") AID[i]; chainlist = chainlist ((nchain > 1) ? " " : "") AID[i] }
      else if (AEN[i]) { nskip++; skiplist = skiplist ((nskip > 1) ? " " : "") AID[i] }
    }
  }
  thchain = 0; chainon = 0
  if (measmode == "chain") {
    if (nmeas < 2) ERR[++nerr] = "MEAS_MODE=chain（連続実行）は計測 API が 2 件以上ある場合だけ指定できます"
    else if (nchain > 0 && nskip > 0) ERR[++nerr] = "MEAS_MODE=chain（連続実行）では計測 API を 1 反復で順に送信するため、計測 API の一部だけを送信対象にすることはできません（SEND_ONLY の対象: " chainlist " ／ 対象外: " skiplist "）。SEND_ONLY の条件を見直すか、MEAS_MODE=independent で実行してください"
    else if (nchain > 0) {
      diff = 0
      for (i = 1; i <= na; i++) if (ACAT[i] == "M" && AEN[i] && ASEL[i] && (ART[i] - chainrate > 0.000000001 || chainrate - ART[i] > 0.000000001)) diff = 1
      if (diff) WARN[++nwarn] = "MEAS_MODE=chain では計測 API はすべて " chainfirst " と同じ件数（1 反復 = " nchain " API）で送信されます（" chainfirst " 以外の _RATE_PH は使用しません）"
      ov = int(numv("M00_THREADS", 0))
      chainon = 1; chainov = ov
      # 1 反復で計測 API を順に送るため、設計応答時間は API の数の分（3 秒 × 2 API = 6 秒）
      if (chainrate > 0) { chainprod = chainrate / 3600 * maxfm * (rtm * nchain) * safety; chainauto = calcth(chainrate, maxfm, rtm * nchain) }
      thchain = (chainrate <= 0) ? 0 : ((ov > 0) ? ov : chainauto)
      for (i = 1; i <= na; i++) if (ACAT[i] == "M" && AEN[i] && ASEL[i]) { ART[i] = chainrate; ATH[i] = 0; AMODE[i] = "M00で実行" }
    }
  }
  total = ((rampup > 0) ? rampup : 0) + nf * ((hold > 0) ? hold : 0) + (nf - 1) * ((stepramp > 0) ? stepramp : 0)
  tpsm = 0; tpsb = 0; sumth = thchain + 1
  for (i = 1; i <= na; i++) { if (ACAT[i] == "M") tpsm += ART[i] / 3600; else tpsb += ART[i] / 3600; sumth += ATH[i] }

  fl = ""
  for (i = 1; i <= nf; i++) fl = fl ((i > 1) ? "," : "") sprintf("%.4f", F[i])
  printf "テスト計画        : %s\n", plan
  printf "パターン          : %s  (PATTERN=%s)\n", PN[pattern], pattern
  printf "負荷倍率（段階）  : %s\n", fl
  printf "Ramp-Up           : %d 秒 ／ 段階間Ramp-Up: %d 秒 ／ 定常(各段階): %d 秒（うち安定待ち %d 秒）\n", rampup, stepramp, hold, settle
  printf "所要時間（計画）  : %d 秒 (%s)  ※ このあとに HTML レポートの作成時間（数十秒～数分）が加わります\n", total, hms(total)
  printf "計測APIの呼出方式 : %s ／ 背景負荷の倍率: %s\n", measmode, bgmode
  # 送信対象: 送信する API と送信しない API を、集計グループ・負荷区分ごと（API一覧に出てくる順）に表示する
  #   SEND_ONLY 指定時は、送信対象に選ばれた API だけを表示し、対象外の API は出力しない
  nsend = 0; nnot = 0; ncl = 0; hasm = 0; hasb = 0
  for (i = 1; i <= na; i++) {
    if (sendon && !ASEL[i]) continue
    if (ACAT[i] == "M") hasm = 1; else hasb = 1
    ck = grpname(i) " " ((ACAT[i] == "M") ? "計測" : "背景")
    if (!(ck in CIDX)) { CIDX[ck] = ++ncl; CNAME[ncl] = ck; CSN[ncl] = 0; CNN[ncl] = 0; CSL[ncl] = ""; CNL[ncl] = "" }
    ci = CIDX[ck]
    if (ATH[i] > 0 || (AMODE[i] == "M00で実行" && thchain > 0)) { nsend++; CSN[ci]++; CSL[ci] = CSL[ci] ((CSL[ci] == "") ? "" : " ") AID[i] }
    else {
      why = (AMODE[i] == "無効") ? "無効" : "送信量 0"
      nnot++; CNN[ci]++; CNL[ci] = CNL[ci] ((CNL[ci] == "") ? "" : " ") AID[i] "[" why "]"
    }
  }
  if (!hasm && !hasb) { hasm = 1; hasb = 1 }
  if (sendon) {
    sendnote = pref("SEND_ONLY") "（対象 API のみを送信・集計） → 送信する API " nsend " 件" ((nnot > 0) ? " ／ 送信しない対象 API " nnot " 件" : "")
  } else {
    sendnote = "すべての API（SEND_ONLY 未指定） → 送信する API " nsend " 件 ／ 送信しない API " nnot " 件"
  }
  print "送信対象          : " sendnote
  if (sendon) {
    print "--- 送信対象の内訳（対象 API のみ。集計グループ・負荷区分ごと） ---"
  } else {
    print "--- 送信対象の内訳（集計グループ・負荷区分ごと。[ ] は送信しない理由: 対象外 = SEND_ONLY の条件に当てはまらない ／ 送信量 0 ／ 無効 = API一覧で無効） ---"
  }
  for (ci = 1; ci <= ncl; ci++) {
    line = "  " CNAME[ci] "  "
    if (CSN[ci] > 0) line = line "送信する " CSN[ci] " 件（" CSL[ci] "）"
    if (CSN[ci] > 0 && CNN[ci] > 0) line = line " ／ "
    if (CNN[ci] > 0) line = line "送信しない " CNN[ci] " 件（" CNL[ci] "）"
    print line
  }
  if (hasm && hasb) {
    print "--- 段階ごとの負荷（定常時の目標送信量。合計 = 計測 + 背景） ---"
  } else if (hasm) {
    print "--- 段階ごとの負荷（定常時の目標送信量。計測 API のみ） ---"
  } else {
    print "--- 段階ごとの負荷（定常時の目標送信量。背景負荷 API のみ） ---"
  }
  t = (rampup > 0) ? rampup : 0
  expect = (tpsm * F[1] + tpsb * F[1]) / 2 * t
  for (i = 1; i <= nf; i++) {
    fb = (bgmode == "fixed") ? F[1] : F[i]
    cur = tpsm * F[i] + tpsb * fb
    if (i > 1 && stepramp > 0) { expect += (prev + cur) / 2 * stepramp; t += stepramp }
    if (hasm && hasb) {
      printf "  ステージ%d  倍率 %.3f（背景 %.3f）  定常 %s～%s  合計 %10.4f件/s（%.0f件/時）  計測 %10.4f件/s  背景 %10.4f件/s\n", i, F[i], fb, hms(t), hms(t + hold), cur, cur * 3600, tpsm * F[i], tpsb * fb
    } else if (hasm) {
      printf "  ステージ%d  倍率 %.3f  定常 %s～%s  計測 %10.4f件/s（%.0f件/時）\n", i, F[i], hms(t), hms(t + hold), tpsm * F[i], tpsm * F[i] * 3600
    } else {
      printf "  ステージ%d  背景倍率 %.3f  定常 %s～%s  背景 %10.4f件/s（%.0f件/時）\n", i, fb, hms(t), hms(t + hold), tpsb * fb, tpsb * fb * 3600
    }
    if (hold > 0) { expect += cur * hold; t += hold }
    prev = cur
  }
  printf "  想定送信件数（全区間の合計・概算）: 約 %.0f 件 ／ スレッド数の合計: %d（負荷倍率コントローラの 1 スレッドを含む）\n", expect, sumth
  print "--- API別 送信量とスレッド数 ---"
  for (i = 1; i <= na; i++) {
    if (sendon && !ASEL[i]) continue
    r = ART[i] / 3600
    fmx = (ACAT[i] == "M") ? maxfm : maxfb
    ths = (ATH[i] > 0) ? ATH[i] "" : ((AMODE[i] == "M00で実行") ? "M00で実行(" thchain ")" : "0（" AMODE[i] "）")
    printf "  %-6s 100%%=%10.4f件/s(%9.0f件/時)  最大倍率時=%10.4f件/s  スレッド=%s[%s]  %s\n", AID[i], r, ART[i], r * fmx, ths, AMODE[i], ALAB[i]
    print useridline(AID[i])
  }
  if (measmode == "chain" && thchain > 0) printf "  M00（連続実行モード）スレッド=%d  1反復で %s を順に送信\n", thchain, chainids
  # API 別のスレッド数と、その決め方（自動 = リトルの法則による算出: 計算式と、使った設定値・指定元 / 手動 = APIxx_THREADS の値）
  nauto = 0; nman = 0; noff = 0; nm00 = 0
  for (i = 1; i <= na; i++) {
    if (sendon && !ASEL[i]) continue
    if (AMODE[i] == "自動") nauto++
    else if (AMODE[i] == "指定") nman++
    else if (AMODE[i] == "M00で実行") nm00++
    else noff++
  }
  if (chainon) { if (chainrate <= 0) noff++; else if (chainov > 0) nman++; else nauto++ }
  print "--- API別 スレッド数（開始時に起動するスレッド数と、その決め方） ---"
  printf "  設定方法        : 自動（リトルの法則で算出）%d 件 ／ 手動（APIxx_THREADS%s で指定）%d 件 ／ 起動しない（送信量 0・無効）%d 件%s\n", nauto, (chainon ? "・M00_THREADS" : ""), nman, noff, ((nm00 > 0) ? " ／ M00 で実行 " nm00 " 件" : "")
  print "  リトルの法則    : 同時に処理中の件数 L = 到着率 λ[件/s] × 1 件の処理時間 W[秒]（1 スレッドは同時に 1 件を処理するため、L 本のスレッドが必要）"
  print "  自動の計算式    : スレッド数 = 切り上げ( 送信量[件/s] × 最大負荷倍率 × 設計応答時間[秒] × 安全係数 )。THREAD_MIN 未満の場合は THREAD_MIN"
  print "                    （λ = 送信量 × 最大負荷倍率 ／ W = 設計応答時間 × 安全係数 ／ 送信量[件/s] = APIxx_RATE_PH[件/時] ÷ 3600。APIxx_RATE_PH の既定は API一覧の送信量）"
  line = "  最大負荷倍率    : " ((rawv("LOAD_FACTORS") == "") ? "LOAD_FACTORS 未指定のため PATTERN=" pattern " の既定 " PF_[pattern] : pref("LOAD_FACTORS")) " →"
  if (hasm) line = line " 計測 " fnum(maxfm) "（最大値）"
  if (hasm && hasb) line = line " ／"
  if (hasb) line = line " 背景 " fnum(maxfb) "（" pref("BG_SCALE_MODE") ((bgmode == "fixed") ? ": 1 段目の値）" : ": 最大値）")
  print line
  line = "  設計応答時間    :"
  if (hasm) line = line " 計測 " fnum(rtm) " 秒（" pref("DESIGN_RT_SEC_M") "）"
  if (hasm && hasb) line = line " ／"
  if (hasb) line = line " 背景 " fnum(rtb) " 秒（" pref("DESIGN_RT_SEC_B") "）"
  print line
  print "  安全係数        : " fnum(safety) "（" pref("THREAD_SAFETY") "）"
  print "  最小スレッド数  : " tmin "（" pref("THREAD_MIN") "）"
  print "  （[ ] は値の指定元: env・" pl " = 上の「プロパティ」のファイル ／ -q = 追加のプロパティファイル ／ -J = 実行時の -J ／ JMX = JMX の既定値）"
  for (i = 1; i <= na; i++) {
    if (sendon && !ASEL[i]) continue
    th = ATH[i] ""
    if (AMODE[i] == "自動") d = "自動（リトルの法則）: " calctext(ART[i], AMF[i], fnum(ADRT[i]) "秒", APROD[i]) ratetext(AID[i] "_RATE_PH")
    else if (AMODE[i] == "指定") d = "手動: " pref(AID[i] "_THREADS") "（参考: 自動の場合は " AAUTO[i] " スレッド" wmaxtext(ATH[i], ART[i] / 3600 * AMF[i], "") "）" ratetext(AID[i] "_RATE_PH")
    else if (AMODE[i] == "送信しない") d = "起動しない: 送信量 0（" pref(AID[i] "_RATE_PH") "）"
    else if (AMODE[i] == "無効") d = "起動しない: API一覧で無効"
    else { d = "M00 で実行（連続実行モード。スレッド数は M00 の行）"; th = "-" }
    printf "  %-6s %s  %5s スレッド  %s\n", AID[i], ((ACAT[i] == "M") ? "計測" : "背景"), th, d
  }
  if (chainon) {
    if (chainrate <= 0) d = "起動しない: 送信量 0（" pref(chainfirst "_RATE_PH") "）"
    else if (chainov > 0) d = "手動: " pref("M00_THREADS") "（参考: 自動の場合は " chainauto " スレッド" wmaxtext(thchain, chainrate / 3600 * maxfm, "1 反復の") "）" ratetext(chainfirst "_RATE_PH")
    else d = "自動（リトルの法則）: " calctext(chainrate, maxfm, fnum(rtm * nchain) "秒（" fnum(rtm) "秒 × " nchain " API）", chainprod) ratetext(chainfirst "_RATE_PH")
    printf "  %-6s %s  %5s スレッド  %s\n", "M00", "計測", thchain "", d
  }
  printf "  合計         %5d スレッド  （API のスレッドグループ %d ＋ 負荷倍率コントローラ 1）\n", sumth, sumth - 1
  nh = 0
  for (k in P) if (k ~ /^(.*_)?HOST(_[0-9]+)?$/ && k !~ /^PERF_/) HK[++nh] = k
  if (nh > 0) {
    print "--- 接続先（負荷をかける相手。実行する環境の値になっているか確認してください） ---"
    for (i = 1; i <= nh; i++) for (j = i + 1; j <= nh; j++) if (HK[j] < HK[i]) { x = HK[i]; HK[i] = HK[j]; HK[j] = x }
    for (i = 1; i <= nh; i++) {
      k = HK[i]; pk = k; sub(/HOST/, "PROTOCOL", pk); ok = k; sub(/HOST/, "PORT", ok)
      printf "  %s = %s%s%s\n", k, ((pk in P) && P[pk] != "") ? P[pk] "://" : "", P[k], ((ok in P) && P[ok] != "") ? ":" P[ok] : ""
    }
  }
  if (rawv("HEADER_DATA_DIR") != "") print "可変ヘッダのフォルダ: " rawv("HEADER_DATA_DIR") " [" S["HEADER_DATA_DIR"] "]（User-ID などのヘッダ CSV は、定義のファイル名のままこのフォルダから読みます）"
  for (i = 1; i <= na; i++) {
    if (!AEN[i] || ART[i] <= 0) continue
    datafile(AID[i] "_HEADER_FILE")
    k = AID[i] "_DATA_FILE"
    datafile(k)
    for (j = 1; (k "_" j) in P; j++) { datafile(k "_" j); datafile(AID[i] "_HEADER_FILE_" j) }
  }
  for (i = 1; i <= nwarn; i++) print "[警告] " WARN[i]
  for (i = 1; i <= nerr; i++) print "[入力エラー] " ERR[i]
  print "#@TOTAL_SEC=" total
  print "#@NERR=" nerr
  printf "#@EXPECT=%.0f\n", expect
  if (sendon) {
    print "#@SEND=" sendnote
    distg = ""
    for (i = 1; i <= na; i++) {
      if (!ASEL[i] || AMODE[i] == "M00で実行") distg = distg ((distg == "") ? "" : ",") "TG_" AID[i] "_"
    }
    if (thchain <= 0) distg = distg ((distg == "") ? "" : ",") "TG_M00_"
    if (distg != "") print "#@DISABLE_TG=" distg
  }
  print "#@MON=" monsec
  print "#@MONREF=" pref("MONITOR_SEC")
  print "#@SSO=" ssoon
  print "#@SSOREF=" pref("STEADY_SUMMARY_ONLY")
}' mode=jmx "$JMX" mode=props src=env "$ENV_PROPS" src=pat "$PAT_PROPS" src=-q ${QFILES[@]+"${QFILES[@]}"})"
if [ -z "$PLAN_OUT" ]; then echo "[ERROR] 実行計画を計算できません（awk を実行できません）"; exit 1; fi
TOTAL_SEC="$(printf '%s\n' "$PLAN_OUT" | sed -n 's/^#@TOTAL_SEC=//p')"
NERR="$(printf '%s\n' "$PLAN_OUT" | sed -n 's/^#@NERR=//p')"
EXPECT="$(printf '%s\n' "$PLAN_OUT" | sed -n 's/^#@EXPECT=//p')"
SEND_NOTE="$(printf '%s\n' "$PLAN_OUT" | sed -n 's/^#@SEND=//p')"
DISABLE_TG="$(printf '%s\n' "$PLAN_OUT" | sed -n 's/^#@DISABLE_TG=//p')"
MON_SEC="$(printf '%s\n' "$PLAN_OUT" | sed -n 's/^#@MON=//p')"
MON_REF="$(printf '%s\n' "$PLAN_OUT" | sed -n 's/^#@MONREF=//p')"
SSO_ON="$(printf '%s\n' "$PLAN_OUT" | sed -n 's/^#@SSO=//p')"
SSO_REF="$(printf '%s\n' "$PLAN_OUT" | sed -n 's/^#@SSOREF=//p')"
TOTAL_SEC="${TOTAL_SEC:-0}"
NERR="${NERR:-1}"
EXPECT="${EXPECT:-0}"
MON_SEC="${MON_SEC:-30}"
SSO_ON="${SSO_ON:-0}"
# 送信対象の絞り込み（SEND_ONLY を指定した場合）: JMX に絞り込みの処理（プロパティ SEND_ONLY）があるかを確かめる
#   （jmeter_api_tool の前の版で生成した JMX には無く、指定しても、すべての API を送信してしまうため）
SEND_OK=1
if [ -n "$SEND_NOTE" ] && ! grep -q 'SEND_ONLY' "$JMX"; then SEND_OK=0; fi
# デバッグモード（--debug）: JMX にデバッグログの出力処理（任意_デバッグログ・プロパティ DEBUG_LOG）があるかを確かめる
#   （jmeter_api_tool の前の版で生成した JMX には無い）
DEBUG_OK=1
if [ "$DEBUG_MODE" = "1" ] && ! grep -q 'DEBUG_LOG' "$JMX"; then DEBUG_OK=0; fi
SSO_OK=1
if [ "$SSO_ON" = "1" ] && ! grep -q 'STEADY_SUMMARY_ONLY' "$JMX"; then SSO_OK=0; fi

# ---- (1) 実行計画の表示
NOW_EPOCH="$(date +%s)"
END_AT="$(date -d "@$((NOW_EPOCH + TOTAL_SEC))" '+%Y-%m-%d %H:%M:%S' 2>/dev/null || date -r "$((NOW_EPOCH + TOTAL_SEC))" '+%Y-%m-%d %H:%M:%S' 2>/dev/null || echo '-')"
say "==================== 性能試験 実行計画（開始前の確認） ===================="
say "JMX               : ${JMX}"
say "プロパティ        : props/STb4_FullPerfCapa_env.properties ＋ props/${PF}"
[ "${#JARGS[@]}" -gt 0 ] && say "追加のオプション  : ${JARGS[*]}"
say "JMeter            : ${JMETER_HOME}（HEAP: ${HEAP}${HEAP_AUTO_NOTE}）"
say "$(printf '%s\n' "$PLAN_OUT" | grep -v '^#@')"
say "終了見込み        : ${END_AT} ごろ（いま開始した場合。開始 $(date '+%Y-%m-%d %H:%M:%S') ＋ $(hms "$TOTAL_SEC")）"
say "結果の出力先      : ${BASE_DIR}/results/${RP}_<開始日時>/（終了後に zip にまとめます）"
# 実行モード: 本番（既定。デバッグログを書き出さない）/ デバッグ（--debug。1 リクエスト 1 行のデバッグログを書き出す）
if [ "$DEBUG_MODE" != "1" ]; then
  say "実行モード        : 本番（デバッグログは書き出しません。リクエストごとの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダを確かめる場合は --debug を付けて実行）"
elif [ "$DEBUG_OK" = "1" ]; then
  say "実行モード        : デバッグ（--debug）。全リクエストの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダ（エラーの場合はエラー詳細も）を 1 リクエスト 1 行で書き出します"
  say "デバッグログ      : ${BASE_DIR}/results/${RP}_<開始日時>/debug_requests_${RP}_<開始日時>.txt（想定 約 ${EXPECT} 行。実行中も追記されます）"
  [ "$RP" = "P0" ] || say "[注意] デバッグモードでは全リクエストを 1 行ずつ書き出すため、件数が多いとファイルが大きくなり、書き込みの負荷も試験の結果に影響します。入力データの確認は p0（疎通確認）で行うことをおすすめします"
else
  say "実行モード        : デバッグ（--debug）"
  say "[エラー] この JMX にはデバッグログの出力処理（DEBUG_LOG）がありません（前の版の jmeter_api_tool で生成した JMX です）"
fi
# 実行中の表示: JMX の C02 が、summary の行に続けて [監視] の行に API 別の Active スレッド数・送信量と定常状態への移行などを表示する
#   （jmeter_api_tool の前の版で生成した JMX には無い。プロパティ MONITOR_SEC があるかで確かめる）
if ! grep -q 'MONITOR_SEC' "$JMX"; then
  say "実行中の表示      : JMeter の summary の行（30 秒ごとの全体の集計）だけです（この JMX は前の版の jmeter_api_tool で生成したため、API 別の Active スレッド数・定常状態への移行は表示しません。generate で生成し直すと表示します）"
  if [ "$SSO_OK" != "1" ]; then
    say "[エラー] この JMX には定常移行後の標準サマリー表示のみ（STEADY_SUMMARY_ONLY）の処理がありません（前の版の jmeter_api_tool で生成した JMX です）"
  fi
else
  if [ "$MON_SEC" -gt 0 ] 2>/dev/null; then
    say "実行中の表示      : JMeter の summary の行に続けて、[監視] の行に API 別の Active スレッド数（動作中のスレッド数）・送信量を ${MON_SEC} 秒ごとに表示し、全スレッドの起動（●）・定常状態への移行（★）・評価区間の開始（◆）を表示します（${MON_REF}）"
  else
    say "実行中の表示      : JMeter の summary の行と、[監視] の行に全スレッドの起動（●）・定常状態への移行（★）・評価区間の開始（◆）を表示します（API 別の定期の表示なし: ${MON_REF}）"
  fi
  if [ "$SSO_ON" = "1" ]; then
    if [ "$SSO_OK" = "1" ]; then
      say "定常移行後の表示  : JMeter CLI 標準の summary 表示のみ（画面描画負荷軽減のため、定常状態移行後の [監視] 拡張表示を省略します: ${SSO_REF}）"
    else
      say "定常移行後の表示  : JMeter CLI 標準の summary 表示のみ（${SSO_REF}）"
      say "[エラー] この JMX には定常移行後の標準サマリー表示のみ（STEADY_SUMMARY_ONLY）の処理がありません（前の版の jmeter_api_tool で生成した JMX です）"
    fi
  else
    say "定常移行後の表示  : JMeter の summary 表示に続けて [監視] の拡張表示を行います（既定。定常状態移行後を標準サマリーのみにする場合は --steady-summary-only または -JSTEADY_SUMMARY_ONLY=true）"
  fi
fi
# ウォームアップ: 開始の確認の後、JMeter を起動する前に実行するか・使うファイル（props/ の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE）
if [ "$WU_SET" != "1" ]; then
  say "ウォームアップ    : 実行しません（props/STb4_FullPerfCapa_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE が未設定。設定すると、開始の確認の後、JMeter の前に warmup/ のスクリプトを実行します）"
elif [ "$WU_ON" != "1" ]; then
  wu_set=""
  [ -n "$_cfg_wu_target" ] && wu_set="WARMUP_TARGET_FILE=${_cfg_wu_target}"
  [ -n "$_cfg_wu_request" ] && wu_set="${wu_set:+${wu_set} ／ }WARMUP_REQUEST_FILE=${_cfg_wu_request}"
  say "ウォームアップ    : 実行しません（--no-warmup のため。props/STb4_FullPerfCapa_env.properties の設定: ${wu_set}）"
else
  say "ウォームアップ    : 実行します（開始の確認の後、JMeter を起動する前に warmup/${WU_SCRIPT##*/} を実行し、RESULT: OK の場合だけ性能試験を開始します。実行しない場合は --no-warmup を付けて実行）"
  if [ -n "$_cfg_wu_target" ]; then
    say "  対象の一覧      : ${_cfg_wu_target}（WARMUP_TARGET_FILE。接続先の名前解決・TCP 接続を、成功するまで繰り返して確認）"
  elif [ -f "${WU_DIR}/targets.txt" ]; then
    say "  対象の一覧      : warmup/targets.txt（WARMUP_TARGET_FILE は未設定のため、ウォームアップのスクリプトの既定のファイル）"
  else
    say "  対象の一覧      : なし（WARMUP_TARGET_FILE は未設定。リクエストファイルの接続先だけを確認）"
  fi
  if [ -n "$_cfg_wu_request" ]; then
    say "  リクエスト      : ${_cfg_wu_request}（WARMUP_REQUEST_FILE。HTTP リクエストを 1 回ずつ送り、ステータス 200 を確認）"
  elif [ -f "${WU_DIR}/requests.txt" ]; then
    say "  リクエスト      : warmup/requests.txt（WARMUP_REQUEST_FILE は未設定のため、ウォームアップのスクリプトの既定のファイル。HTTP リクエストを 1 回ずつ送り、ステータス 200 を確認）"
  else
    say "  リクエスト      : なし（WARMUP_REQUEST_FILE は未設定。HTTP チェックはしません）"
  fi
  for e in ${WU_ERRS[@]+"${WU_ERRS[@]}"}; do say "[エラー] $e"; done
fi
if [ "$SEND_OK" != "1" ]; then
  say "[エラー] この JMX には送信対象の絞り込み（SEND_ONLY）の処理がありません（前の版の jmeter_api_tool で生成した JMX です）"
fi
# テストデータ（送信する API のデータファイル）があるかを確かめる
while IFS="$(printf '\t')" read -r dkey dpath; do
  [ -n "$dpath" ] || continue
  case "$dpath" in *'${'*|*'\u'*) continue ;; esac    # ${...} や \uXXXX（日本語のファイル名）を含むパスは確かめない
  dfull="$(printf '%s' "$dpath" | tr '\\' '/')"
  case "$dfull" in /*|[A-Za-z]:*) ;; *) dfull="${BASE_DIR}/${dfull}" ;; esac
  [ -f "$dfull" ] || say "[警告] テストデータがありません: ${dfull}（${dkey}）"
done <<EOF_DATA
$(printf '%s\n' "$PLAN_OUT" | sed -n 's/^#@DATA=//p')
EOF_DATA
if [ -z "${JAVA_HOME:-}" ] && [ -z "${JRE_HOME:-}" ] && ! command -v java >/dev/null 2>&1; then
  say "[警告] java が見つかりません（PATH または JAVA_HOME を設定してください）"
fi
say "=========================================================================="
if [ "$NERR" != "0" ]; then
  echo "[ERROR] 入力値に誤りがあるため開始しません（上の [入力エラー] を確認し、props/ のファイルまたは -J の値を直してください）"
  exit 1
fi
if [ "$DEBUG_OK" != "1" ]; then
  echo "[ERROR] --debug を指定しましたが、JMX にデバッグログの出力処理が無いため開始しません（generate で JMX を生成し直すか、--debug を付けずに実行してください）"
  exit 1
fi
if [ "$SEND_OK" != "1" ]; then
  echo "[ERROR] SEND_ONLY を指定しましたが、JMX に送信対象の絞り込みの処理が無いため開始しません（generate で JMX を生成し直すか、SEND_ONLY を指定せずに実行してください）"
  exit 1
fi
if [ "$SSO_OK" != "1" ]; then
  echo "[ERROR] STEADY_SUMMARY_ONLY / --steady-summary-only を指定しましたが、JMX に定常移行後の標準サマリー表示のみの処理が無いため開始しません（generate で JMX を生成し直すか、指定を外して実行してください）"
  exit 1
fi
if [ "${#WU_ERRS[@]}" -gt 0 ]; then
  echo "[ERROR] ウォームアップを実行できないため開始しません（上の [エラー] を確認し、ファイルを置くか props/STb4_FullPerfCapa_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE を直してください。ウォームアップを実行せずに開始する場合は --no-warmup）"
  exit 1
fi
if [ "$PLAN_ONLY" = "1" ]; then
  echo "（--plan のため、実行計画の表示だけで終了します。JMeter は起動していません）"
  exit 0
fi

# ---- (2) 開始前の確認
if [ "$ASSUME_YES" != "1" ]; then
  printf 'この内容で性能試験を開始しますか？ 開始する場合は y を入力して Enter [y/N]: '
  ans=""
  read -r ans || true
  case "$ans" in
    y|Y|yes|YES|Yes) ;;
    *) echo; echo "中止しました（JMeter は起動していません）。確認を省略して開始する場合は --yes を付けてください。"; exit 2 ;;
  esac
fi

# ---- (2b) ウォームアップ（props/ の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE を設定した場合。RESULT: OK の場合だけ JMeter を起動する）
WU_RESULT=""
if [ "$WU_ON" = "1" ]; then
  if [ "$IS_WIN" = "1" ]; then
    WU_CMD=(powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "$(wu_win "$WU_SCRIPT")")
    if [ -n "$WU_TFULL" ]; then WU_CMD+=(-TargetFile "$(wu_win "$WU_TFULL")"); fi
    if [ -n "$WU_RFULL" ]; then WU_CMD+=(-RequestFile "$(wu_win "$WU_RFULL")"); fi
  else
    WU_CMD=(bash "$WU_SCRIPT")
    if [ -n "$WU_TFULL" ]; then WU_CMD+=(-f "$WU_TFULL"); fi
    if [ -n "$WU_RFULL" ]; then WU_CMD+=(-r "$WU_RFULL"); fi
  fi
  say ""
  say "ウォームアップ    : 開始 $(date '+%Y-%m-%d %H:%M:%S')  ${WU_CMD[*]}"
  WU_START="$(date +%s)"
  "${WU_CMD[@]}"
  WU_RC=$?
  WU_SEC=$(($(date +%s) - WU_START))
  if [ "$WU_RC" -ne 0 ]; then
    if [ "$WU_RC" = "1" ]; then
      say "ウォームアップ    : 失敗（RESULT: NG。確認に失敗した対象・リクエストがあります。終了コード 1・所要 ${WU_SEC} 秒）"
    else
      say "ウォームアップ    : 失敗（終了コード ${WU_RC}。引数・対象の一覧ファイル・リクエストファイルの誤り、または必要なコマンドがありません。所要 ${WU_SEC} 秒）"
    fi
    echo "[ERROR] ウォームアップが成功しなかったため、性能試験を開始しません（JMeter は起動していません）。上のウォームアップの表示を確認してから、もう一度実行してください（ウォームアップを実行せずに開始する場合は --no-warmup）"
    exit 1
  fi
  WU_RESULT="RESULT: OK（JMeter の前に実行。所要 ${WU_SEC} 秒）"
  say "ウォームアップ    : RESULT: OK（所要 ${WU_SEC} 秒）。性能試験を開始します"
fi

# ---- (3) JMeter の実行
RUN_ID="${RP}_$(date +%Y%m%d_%H%M%S)"
RUN_BASE="$RUN_ID"
k=2
RESULTS_DIR="${BASE_DIR}/results"
mkdir -p "$RESULTS_DIR" || { echo "[ERROR] 結果フォルダを作成できません: $RESULTS_DIR"; exit 1; }
while :; do
  OUT="$RESULTS_DIR/$RUN_ID"
  if [ ! -e "$OUT.zip" ] && [ ! -e "$OUT.tar.gz" ] && mkdir -- "$OUT" 2>/dev/null; then break; fi
  if [ ! -e "$OUT" ] && [ ! -L "$OUT" ] && [ ! -e "$OUT.zip" ] && [ ! -e "$OUT.tar.gz" ]; then echo "[ERROR] 結果フォルダを作成できません: $OUT"; exit 1; fi
  RUN_ID="${RUN_BASE}_$k"
  k=$((k + 1))
done
START_EPOCH="$(date +%s)"
START_AT="$(date '+%Y-%m-%d %H:%M:%S')"
say ""
say "開始: ${START_AT}  RUN_ID=${RUN_ID}  OUT=${OUT}"
# デバッグモード: デバッグログの出力先を JMeter に渡す（-JDEBUG_LOG。本番モードは渡さない = 書き出さない）
DEBUG_FILE=""
DEBUG_ARGS=()
if [ "$DEBUG_MODE" = "1" ]; then
  DEBUG_FILE="${OUT}/debug_requests_${RUN_ID}.txt"
  DEBUG_ARGS=("-JDEBUG_LOG=${DEBUG_FILE}")
  say "デバッグログ      : ${DEBUG_FILE}"
  echo "  （1 リクエストごとに追記します。実行中は、別の端末で tail -f \"${DEBUG_FILE}\" を実行すると確認できます）"
fi
echo "  途中で止める場合は、別の端末で ${JMETER_HOME}/bin/shutdown.sh（実行中のリクエストの完了を待って停止。集計 CSV も出力）"
echo "  を実行してください（Ctrl+C・端末の切断で止めると、集計 CSV と HTML レポートは作られません）。"
# 実行中の [監視] の行（JMX の C02）の文字コード: Git Bash の端末は UTF-8 だが、Windows の Java はパイプへの出力を MS932 で書くため、
# この端末と同じ UTF-8 で書くように JMeter に指定する（Linux は Java がロケールの文字コードで書く。指定しない）
CONSOLE_ARGS=()
if [ "$IS_WIN" = "1" ]; then CONSOLE_ARGS=("-Dsun.stdout.encoding=UTF-8" "-Dstdout.encoding=UTF-8"); fi
SSO_ARGS=()
if [ "$STEADY_SUMMARY_ONLY_OPT" = "1" ]; then SSO_ARGS=("-JSTEADY_SUMMARY_ONLY=true"); fi
# 実行中の進捗監視（JMeter とは別プロセスで jmeter.log・出力ファイルの進行を確認し、監視中の画面更新および終了処理 1/4～4/4 を表示）
watch_progress() {
  local logf="$1" jtlf="$2" csvf="$3" repdir="$4" start_ep="$5" sso_on="${6:-0}"
  local htmlf="${repdir}/index.html"
  local prog_sec=10 mon_beat=20
  if [[ "${PERF_PROGRESS_SEC:-}" =~ ^[0-9]+$ ]] && [ "${PERF_PROGRESS_SEC}" -ge 1 ] && [ "${PERF_PROGRESS_SEC}" -le 300 ]; then
    prog_sec="${PERF_PROGRESS_SEC}"
    mon_beat="${prog_sec}"
  fi
  local log_pos=0 last_jtl=0 phase=0 phase_start="$start_ep" last_beat="$start_ep" last_disp="$start_ep" steady_quiet=0
  local now sz chunk chunk_u jtl_sz new_phase el pel jtl_kb act_txt rep_cnt rep_det
  while :; do
    sleep 1 || exit 0
    now="$(date +%s)"
    chunk=""
    if [ -f "$logf" ]; then
      sz="$(wc -c < "$logf" 2>/dev/null || echo 0)"
      sz="${sz//[^0-9]/}"
      [ -n "$sz" ] || sz=0
      if [ "$sz" -gt "$log_pos" ]; then
        if [ $((sz - log_pos)) -gt 262144 ]; then log_pos=$((sz - 262144)); fi
        chunk="$(tail -c +"$((log_pos + 1))" "$logf" 2>/dev/null | head -c 262144 || true)"
        log_pos="$sz"
        if [ "$IS_WIN" = "1" ] && [ -n "$chunk" ] && command -v iconv >/dev/null 2>&1; then
          case "$chunk" in
            *'予定の全区間（'*|*'試験を終了します:'*|*'全スレッドが停止しました'*|*'集計 CSV の出力が完了しました'*|*'基準時刻T0='*|*'監視 '*) ;;
            *)
              chunk_u="$(printf '%s' "$chunk" | iconv -c -f CP932 -t UTF-8 2>/dev/null || true)"
              [ -n "$chunk_u" ] && chunk="${chunk}"$'\n'"${chunk_u}"
              ;;
          esac
        fi
      fi
    fi
    jtl_sz=0
    if [ -f "$jtlf" ]; then
      jtl_sz="$(wc -c < "$jtlf" 2>/dev/null || echo 0)"
      jtl_sz="${jtl_sz//[^0-9]/}"
      [ -n "$jtl_sz" ] || jtl_sz=0
    fi
    if [ "$sso_on" = "1" ] && [ "$steady_quiet" = "0" ]; then
      case "$chunk" in
        *'STEADY_SUMMARY_ONLY_ACTIVE'*) steady_quiet=1 ;;
      esac
    fi
    case "$chunk" in
      *'summary = '*|*'監視 '*|*'PERF 監視 '*|*'PERF [終了処理]'*) last_disp="$now" ;;
    esac
    new_phase="$phase"
    if [ "$new_phase" -lt 1 ]; then
      if [ "$jtl_sz" -gt 0 ]; then
        new_phase=1
      else
        case "$chunk" in
          *'Starting standalone test'*|*'PERF 基準時刻T0='*|*'summary = '*) new_phase=1 ;;
        esac
      fi
    fi
    if [ "$new_phase" -lt 2 ]; then
      case "$chunk" in
        *'予定の全区間（'*|*'試験を終了します:'*|*'PERF [終了処理] スレッドの停止'*|*'Asking threads to stop'*|*'Stopping test'*) new_phase=2 ;;
      esac
    fi
    if [ "$new_phase" -lt 3 ]; then
      case "$chunk" in
        *'Starting tearDown'*|*'PERF [終了処理] 全スレッドが停止しました'*) new_phase=3 ;;
      esac
    fi
    if [ "$new_phase" -lt 4 ]; then
      if [ -f "$csvf" ]; then
        new_phase=4
      else
        case "$chunk" in
          *'PERF [終了処理] 集計 CSV の出力が完了しました'*|*'Start report generation'*|*'Flushing result collector before report Generation'*|*'Will generate dashboard in folder:'*|*'Start data exporting'*) new_phase=4 ;;
        esac
      fi
    fi
    if [ "$new_phase" -lt 5 ]; then
      if [ -f "$htmlf" ] && [ "$new_phase" -ge 4 ]; then
        new_phase=5
      else
        case "$chunk" in
          *'End of report generation'*|*'... end of run'*) new_phase=5 ;;
        esac
      fi
    fi
    if [ "$new_phase" -ne "$phase" ]; then
      phase="$new_phase"
      phase_start="$now"
      case "$phase" in
        2) echo "[進捗] $(date '+%H:%M:%S') [終了処理 1/4] スレッドの停止を待っています（実行中のリクエスト完了後に停止します）..."; last_beat="$now"; last_disp="$now" ;;
        3) echo "[進捗] $(date '+%H:%M:%S') [終了処理 2/4] 全スレッドが停止しました。集計 CSV を出力しています..."; last_beat="$now"; last_disp="$now" ;;
        4) echo "[進捗] $(date '+%H:%M:%S') [終了処理 3/4] HTML レポートを作成しています（JTL のサイズにより数十秒～数分かかります）..."; last_beat="$now"; last_disp="$now" ;;
        5) echo "[進捗] $(date '+%H:%M:%S') [終了処理 4/4] HTML レポートの作成が完了しました。JMeter の終了を待っています..."; last_beat="$now"; last_disp="$now" ;;
      esac
    else
      el=$((now - start_ep))
      pel=$((now - phase_start))
      if [ "$phase" -eq 0 ] && [ $((now - last_beat)) -ge "$prog_sec" ]; then
        echo "[進捗] $(date '+%H:%M:%S') 起動中: JMeter の起動とテスト計画の読み込みを待っています（経過 ${el} 秒）..."
        last_beat="$now"; last_disp="$now"
      elif [ "$phase" -eq 1 ] && [ "$steady_quiet" != "1" ] && [ $((now - last_disp)) -ge "$mon_beat" ] && [ $((now - last_beat)) -ge "$mon_beat" ]; then
        jtl_kb=$((jtl_sz / 1024))
        if [ "$jtl_sz" -gt "$last_jtl" ]; then act_txt="送信継続中"; else act_txt="実行中"; fi
        echo "[進捗] $(date '+%H:%M:%S') [実行中] 経過 $(hms "$el") ／ ${act_txt}（JTL ${jtl_kb} KB・JMeter 稼働中）"
        last_jtl="$jtl_sz"; last_beat="$now"; last_disp="$now"
      elif [ "$phase" -ge 2 ] && [ $((now - last_beat)) -ge "$prog_sec" ]; then
        case "$phase" in
          2) echo "[進捗] $(date '+%H:%M:%S') [終了処理 1/4] スレッドの停止を待っています（経過 ${pel} 秒・JMeter 稼働中）..." ;;
          3) echo "[進捗] $(date '+%H:%M:%S') [終了処理 2/4] 集計 CSV を出力しています（経過 ${pel} 秒・JMeter 稼働中）..." ;;
          4)
            rep_cnt=0
            if [ -d "$repdir" ]; then
              rep_cnt="$(find "$repdir" -type f 2>/dev/null | wc -l | tr -d ' ' || true)"
              [ -n "$rep_cnt" ] || rep_cnt=0
            fi
            if [ "$rep_cnt" -gt 0 ]; then rep_det="出力済み ${rep_cnt} ファイル"; else rep_det="JTL 集計中"; fi
            echo "[進捗] $(date '+%H:%M:%S') [終了処理 3/4] HTML レポートを作成しています（経過 ${pel} 秒・${rep_det}）..."
            ;;
          *) echo "[進捗] $(date '+%H:%M:%S') [終了処理 4/4] JMeter の終了を待っています（経過 ${pel} 秒）..." ;;
        esac
        last_beat="$now"; last_disp="$now"
      fi
    fi
  done
}
PROG_PID=""
watch_progress "${OUT}/jmeter_${RUN_ID}.log" "${OUT}/result_${RUN_ID}.jtl" "${OUT}/perf_summary_${RUN_ID}.csv" "${OUT}/report_all" "$START_EPOCH" "$SSO_ON" </dev/null &
PROG_PID=$!
INTERRUPTED=0
RUN_JMX="$JMX"
TMP_JMX=""
if [ -n "$DISABLE_TG" ]; then
  TMP_JMX="${BASE_DIR}/.run_${RUN_ID}__STb4_FullPerfCapa.jmx"
  if PERF_DIS_TG="$DISABLE_TG" awk '
    BEGIN { n = split(ENVIRON["PERF_DIS_TG"], P, ",") }
    {
      line = $0
      if (index(line, "<ThreadGroup ") > 0) {
        for (i = 1; i <= n; i++) {
          if (P[i] != "" && index(line, "testname=\"" P[i]) > 0) {
            sub(/enabled="true"/, "enabled=\"false\"", line)
            break
          }
        }
      }
      print line
    }' "$JMX" > "$TMP_JMX" && [ -s "$TMP_JMX" ]; then
    RUN_JMX="$TMP_JMX"
  else
    rm -f "$TMP_JMX" 2>/dev/null || true
    TMP_JMX=""
  fi
fi
trap 'INTERRUPTED=1' INT
trap '[ -n "${PROG_PID:-}" ] && kill "$PROG_PID" 2>/dev/null || true; [ -n "${TMP_JMX:-}" ] && rm -f "$TMP_JMX" 2>/dev/null || true' EXIT
"${LAUNCHER[@]}" -n \
  -t "$RUN_JMX" \
  -q "$ENV_PROPS" \
  -q "$PAT_PROPS" \
  -JRUN_ID="${RUN_ID}" \
  -JRESULT_DIR="${OUT}" \
  -JJTL_FILE="${OUT}/result_${RUN_ID}.jtl" \
  ${DEBUG_ARGS[@]+"${DEBUG_ARGS[@]}"} \
  -l "${OUT}/result_${RUN_ID}.jtl" \
  -j "${OUT}/jmeter_${RUN_ID}.log" \
  -e -o "${OUT}/report_all" \
  ${CONSOLE_ARGS[@]+"${CONSOLE_ARGS[@]}"} \
  ${SSO_ARGS[@]+"${SSO_ARGS[@]}"} \
  ${JARGS[@]+"${JARGS[@]}"}
RC=$?
trap - INT
if [ -n "$TMP_JMX" ]; then
  rm -f "$TMP_JMX" 2>/dev/null || true
  TMP_JMX=""
fi
if [ -n "$PROG_PID" ]; then
  kill "$PROG_PID" 2>/dev/null || true
  wait "$PROG_PID" 2>/dev/null || true
  PROG_PID=""
fi
END_EPOCH="$(date +%s)"
ELAPSED=$((END_EPOCH - START_EPOCH))
echo "[進捗] $(date '+%H:%M:%S') JMeter が終了しました（終了コード ${RC}・所要 ${ELAPSED} 秒）。実行結果を集計しています..."

# ---- (4) 実行結果の表示
JTL="${OUT}/result_${RUN_ID}.jtl"
LOG="${OUT}/jmeter_${RUN_ID}.log"
CSV="${OUT}/perf_summary_${RUN_ID}.csv"
say ""
say "==================== 性能試験 実行結果 ===================="
say "RUN_ID            : ${RUN_ID}"
say "開始 ～ 終了      : ${START_AT} ～ $(date '+%Y-%m-%d %H:%M:%S')"
say "実行した所要時間  : ${ELAPSED} 秒 ($(hms "$ELAPSED"))  ※ 計画 ${TOTAL_SEC} 秒 ($(hms "$TOTAL_SEC"))。JMeter の起動・HTML レポートの作成時間を含みます"
say "JMeter の終了コード: ${RC}"
[ -n "$WU_RESULT" ] && say "ウォームアップ    : ${WU_RESULT}"
[ "$WU_SET" = "1" ] && [ "$WU_ON" != "1" ] && say "ウォームアップ    : 実行していません（--no-warmup）"
[ -n "$SEND_NOTE" ] && say "送信対象          : ${SEND_NOTE}（集計 CSV・下の実績は、送信対象の API だけの集計です）"
[ "$INTERRUPTED" = "1" ] && say "[警告] Ctrl+C で中断されました。結果は途中までです"
if [ -f "$CSV" ]; then
  say "--- かけた負荷（実績。perf_summary_${RUN_ID}.csv の【総合計】全API。EVAL = 評価区間） ---"
  say "$(awk '
    function csvsplit(s, f,   n, i, c, inq, cur, len) {
      n = 0; cur = ""; inq = 0; len = length(s)
      for (i = 1; i <= len; i++) {
        c = substr(s, i, 1)
        if (inq) {
          if (c != "\"") cur = cur c
          else if (substr(s, i + 1, 1) == "\"") { cur = cur c; i++ }
          else inq = 0
        } else if (c == "\"") inq = 1
        else if (c == ",") { f[++n] = cur; cur = "" }
        else cur = cur c
      }
      f[++n] = cur
      return n
    }
    NR == 1 { next }
    {
      line = $0
      sub(/\r$/, "", line)
      if (line == "") next
      n = csvsplit(line, f)
      if (n < 25) next
      if (f[8] == "SUBTOTAL" && f[9] == "TOTAL") {
        printf "  ステージ%s %-6s %6s秒  目標 %10s件/s  実績 %10s件/s  差 %7s%%  件数 %9s  エラー %7s (%s%%)  平均 %sms  90%%tile %sms  判定 %s\n", f[3], f[4], f[7], f[14], f[17], (f[18] == "" ? "-" : f[18]), f[16], f[20], (f[21] == "" ? "-" : f[21]), (f[22] == "" ? "-" : f[22]), (f[25] == "" ? "-" : f[25]), f[19]
        cnt += f[16]; err += f[20]; sec += f[7]
      } else if (f[8] == "API" && f[4] == "EVAL") {
        if (f[19] == "OK") ok++
        else if (f[19] == "NG") { ng++; nglist = nglist ((nglist == "") ? "" : "、") "ステージ" f[3] " " f[9] }
        else other++
      }
    }
    END {
      printf "  合計: 送信 %d 件 ／ エラー %d 件 (%.3f%%) ／ 平均 %.4f 件/s（負荷をかけた時間 %d 秒 (%d:%02d:%02d)）\n", cnt, err, (cnt > 0 ? err * 100 / cnt : 0), (sec > 0 ? cnt / sec : 0), sec, int(sec / 3600), int((sec % 3600) / 60), sec % 60
      printf "  評価区間の送信量の判定（API 別）: OK %d 件 ／ NG %d 件 ／ 参考・対象外 %d 件%s\n", ok, ng, other, (ng > 0 ? "（NG: " nglist "）" : "")
    }' "$CSV")"
else
  say "[警告] 集計 CSV（perf_summary_${RUN_ID}.csv）がありません（開始前の停止・入力エラー・強制終了など）。${LOG} を確認してください"
fi
if [ -f "$LOG" ]; then
  LAST="$(grep 'summary = ' "$LOG" | tail -n 1 | sed 's/^.*summary = /summary = /')"
  [ -n "$LAST" ] && say "JMeter の集計（全体）: ${LAST}"
  # 実行中の [監視] の出来事（JMX の C02 が jmeter.log に「PERF 監視 記号 内容」で残す: 試験の開始・全スレッドの起動・定常状態への移行 など）
  #   jmeter.log の文字コードは Java の既定（Linux は多くが UTF-8。Git Bash で動かす Windows の JMeter は MS932）。UTF-8 で見つからない場合は MS932 から変換して探す
  MON_EVENTS="$(LC_ALL=C grep -F 'PERF 監視 ' "$LOG" | head -n 40)"
  if [ -z "$MON_EVENTS" ] && command -v iconv >/dev/null 2>&1; then
    MON_EVENTS="$(iconv -c -f CP932 -t UTF-8 "$LOG" 2>/dev/null | LC_ALL=C grep -F 'PERF 監視 ' | head -n 40)"
  fi
  MON_EVENTS="$(printf '%s\n' "$MON_EVENTS" | tr -d '\r' | LC_ALL=C sed 's/^\(.\{19\}\).*PERF 監視 /  \1  /')"
  if [ -n "$MON_EVENTS" ]; then
    say "--- 立ち上がり・定常状態（jmeter.log の [監視] の出来事。● = 全スレッドが起動（Ramp-Up 完了） ／ ★ = 定常状態に移行 ／ ◆ = 評価区間の開始） ---"
    say "$MON_EVENTS"
  fi
fi
# デバッグモード: デバッグログの場所・件数（OK / NG）と、API ごとの最初のリクエスト・NG の最初の 3 件を表示する
#   （リクエストの行 = 「送信時刻 | OK または NG | HTTP リクエストの名前 | …」。# で始まる行は説明・合計）
if [ "$DEBUG_MODE" = "1" ]; then
  if [ -f "$DEBUG_FILE" ]; then
    say "--- デバッグログ（--debug。1 リクエスト 1 行: 送信時刻 | 結果 | HTTP リクエストの名前 | メソッド URL | ステータス | レスポンスメッセージ | リクエストボディ | リクエストヘッダ | エラー） ---"
    say "  ファイル    : ${DEBUG_FILE}"
    say "$(PERF_DEBUG_FILE="$DEBUG_FILE" awk '
      { sub(/\r$/, "") }
      /^[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9] [0-9][0-9]:[0-9][0-9]:[0-9][0-9][.][0-9][0-9][0-9] [|] (OK|NG) [|] / {
        n++
        if (substr($0, 24, 8) == " | NG | ") { ng++; if (ng <= 3) G[ng] = $0 }
        lab = substr($0, 32)
        p = index(lab, " | ")
        if (p > 0) lab = substr(lab, 1, p - 1)
        if (!(lab in SEEN)) { SEEN[lab] = 1; na++; if (na <= 20) A[na] = $0 }
      }
      END {
        printf "  件数        : %d 件（OK %d 件 ／ NG %d 件）\n", n, n - ng, ng
        if (na > 0) {
          print "  API ごとの最初のリクエスト（" na " API" (na > 20 ? "。先頭の 20 API を表示" : "") "）:"
          for (i = 1; i <= na && i <= 20; i++) print "    " A[i]
        }
        if (ng > 0) {
          print "  NG の最初の " (ng < 3 ? ng : 3) " 件（NG の行の一覧: grep -F \" | NG | \" \"" ENVIRON["PERF_DEBUG_FILE"] "\"）:"
          for (i = 1; i <= ng && i <= 3; i++) print "    " G[i]
        }
      }' "$DEBUG_FILE")"
    say "  全件の確認  : less \"${DEBUG_FILE}\""
  else
    say "[警告] デバッグログがありません: ${DEBUG_FILE}（HTTP リクエストを 1 件も送信していないか、JMX の「任意_デバッグログ」が無効になっています）"
  fi
fi
say "--- 結果ファイル（${OUT}） ---"
[ -f "$CSV" ] && say "  集計CSV     : ${CSV}"
[ -f "${OUT}/report_all/index.html" ] && say "  HTMLレポート: ${OUT}/report_all/index.html"
[ -f "$JTL" ] && say "  JTL         : ${JTL}"
[ -f "$LOG" ] && say "  JMeter ログ : ${LOG}"
[ -n "$DEBUG_FILE" ] && [ -f "$DEBUG_FILE" ] && say "  デバッグログ: ${DEBUG_FILE}"
[ -f "${OUT}/perf_report_cmds_${RUN_ID}.txt" ] && say "  区間別レポート作成コマンド: ${OUT}/perf_report_cmds_${RUN_ID}.txt"
STATUS=0
if [ ! -f "$JTL" ]; then
  say "[ERROR] 結果ファイル（JTL）がありません。JMeter がテストを実行していません。上のメッセージと ${LOG} を確認してください"
  STATUS=1
elif [ "$RC" -ne 0 ]; then
  say "[ERROR] JMeter がエラーで終了しました（終了コード ${RC}）。${LOG} を確認してください"
  STATUS="$RC"
elif grep -Fq 'API CSV input failed:' "$LOG" 2>/dev/null; then
  say "[ERROR] API の CSV 読み込みに失敗したため試験を中止しました: $LOG"
  STATUS=1
fi
if [ -f "$LOG" ] && grep -Fq 'OutOfMemoryError' "$LOG" 2>/dev/null; then
  say "[ERROR] JMeter でメモリ不足（OutOfMemoryError）が発生しました。props/STb4_FullPerfCapa_env.properties の HEAP 設定または空きメモリを確認してください: ${LOG}"
  [ "$STATUS" = "0" ] && STATUS=1
fi
if [ -f "$LOG" ] && [ ! -f "${OUT}/report_all/index.html" ] && grep -Eq 'Error generating the report|GenerationException' "$LOG" 2>/dev/null; then
  say "[警告] HTML レポートの作成でエラーが発生しました（${LOG} を確認してください。集計 CSV・JTL が出力されていれば結果の確認は可能です）"
fi
say "============================================================"
printf '%s' "$SUMMARY" > "${OUT}/run_summary_${RUN_ID}.txt" 2>/dev/null || true

# ---- (5) 結果フォルダの zip（results/<RUN_ID>.zip。中身は <RUN_ID>/ フォルダごと）
make_zip() {
  # $1 = 結果フォルダの親 / $2 = 結果フォルダの名前 / $3 = 作成する zip。使えるコマンドを順に試す
  local parent="$1" name="$2" zip="$3" py jar
  rm -f "$zip"
  if command -v zip >/dev/null 2>&1 && (cd "$parent" && zip -rq "$zip" "$name"); then return 0; fi
  rm -f "$zip"
  for py in python3 python; do
    if command -v "$py" >/dev/null 2>&1 && "$py" -c '
import os, sys, zipfile
root, name, out = sys.argv[1], sys.argv[2], sys.argv[3]
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as z:
    for d, ds, fs in os.walk(os.path.join(root, name)):
        ds.sort()
        for f in sorted(fs):
            p = os.path.join(d, f)
            z.write(p, os.path.relpath(p, root).replace(os.sep, "/"))
' "$parent" "$name" "$zip" 2>/dev/null; then return 0; fi
    rm -f "$zip"
  done
  if [ "$IS_WIN" = "1" ] && command -v powershell.exe >/dev/null 2>&1 && command -v cygpath >/dev/null 2>&1; then
    if PERF_ZIP_SRC="$(cygpath -w "${parent}/${name}")" PERF_ZIP_DST="$(cygpath -w "$zip")" powershell.exe -NoLogo -NoProfile -Command \
      'Add-Type -AssemblyName System.IO.Compression.FileSystem; [System.IO.Compression.ZipFile]::CreateFromDirectory($env:PERF_ZIP_SRC, $env:PERF_ZIP_DST, [System.IO.Compression.CompressionLevel]::Optimal, $true)' >/dev/null 2>&1; then return 0; fi
    rm -f "$zip"
  fi
  for jar in jar "${JAVA_HOME:-/nonexistent}/bin/jar"; do
    if command -v "$jar" >/dev/null 2>&1 && "$jar" cfM "$zip" -C "$parent" "$name" 2>/dev/null; then return 0; fi
    rm -f "$zip"
  done
  return 1
}
if [ ! -f "$JTL" ]; then
  echo "（テストを実行していないため、結果フォルダの zip は作成していません）"
elif [ "$NO_ZIP" = "1" ]; then
  echo "（--no-zip のため、結果フォルダの zip は作成していません）"
else
  ZIP="${BASE_DIR}/results/${RUN_ID}.zip"
  echo "結果フォルダを zip にまとめています ..."
  if make_zip "${BASE_DIR}/results" "$RUN_ID" "$ZIP"; then
    ARC="$ZIP"
  elif tar czf "${BASE_DIR}/results/${RUN_ID}.tar.gz" -C "${BASE_DIR}/results" "$RUN_ID" 2>/dev/null; then
    ARC="${BASE_DIR}/results/${RUN_ID}.tar.gz"
    echo "[警告] zip を作成できるコマンド（zip / python3 / jar）が無いため、tar.gz で作成しました"
  else
    ARC=""
    rm -f "${BASE_DIR}/results/${RUN_ID}.tar.gz"
    echo "[警告] 結果フォルダのアーカイブを作成できません（ディスクの空き容量・書き込み権限を確認してください）: ${ZIP}"
  fi
  if [ -n "$ARC" ]; then
    echo "結果のアーカイブ  : ${ARC}（$(du -h "$ARC" 2>/dev/null | cut -f1)。中身は ${RUN_ID}/ フォルダ）"
    [ "$IS_WIN" = "1" ] || echo "  手元の PC に取得する例     : scp ユーザー@このサーバ:${ARC} ."
    echo "  Excel レポート（Windows）  : アーカイブを展開し、jmeter_report.bat -i <展開した ${RUN_ID} フォルダ>"
  fi
fi
echo ""
echo "=========================================================================="
if [ "$STATUS" = "0" ]; then
  echo "[完了] すべての処理が正常に終了しました（終了コード 0）。"
  echo "       このコンソールは閉じて大丈夫です。"
else
  echo "[終了] 処理は終了しましたが、エラーが発生しています（終了コード ${STATUS}）。"
  echo "       上のメッセージとログを確認のうえ、このコンソールを閉じてください。"
fi
echo "=========================================================================="
exit "$STATUS"
