#!/usr/bin/env bash
# =====================================================================
# 性能試験 起動ヘルパー（Linux / Git Bash 用・perf_manual 構成。jmeter_api_tool 1.5.0 で生成）
#   対象   : run/run_STb4_FullPerfCapa.sh（JMX: STb4_FullPerfCapa.jmx）
#   使い方 : 下の「編集箇所」でパラメータを編集・保存し、引数なしで実行します。
#              ./run/run_STb4_FullPerfCapa_helper.sh
#   応用   : このファイルを run/ 内で別名コピーすれば、用途別の起動ファイルを複数持てます
#            （例: run_STb4_FullPerfCapa_helper_p1_API01.sh）。
#   perf_manual: p0～p3 で定常稼働の指示待ちになると、steady 用の別コンソールも通常どおり自動起動します
#                （抑止する場合は OPT_NO_STEADY_CONSOLE=1）。
# ---------------------------------------------------------------------
# パラメータ一覧（簡潔リファレンス）:
#   [基本パターン] PATTERN
#     p0 = 疎通確認（10% / Ramp-Up 1分 → steady 待ち → 約4分）
#     p1 = ピーク負荷（100% / Ramp-Up 10分 → steady 待ち → 約60分）
#     p2 = ロングラン（100% / Ramp-Up 10分 → steady 待ち → 約180分）
#     p3 = 段階増加（100%→125%→150% / Ramp-Up 10分 → steady 待ち → 約100分）
#     steady = 実行中の試験を定常稼働（評価区間）へ移行
#     status = 実行中の試験の状況を表示
#     stop   = 実行中の試験を中止（集計 CSV は出力）
#   GATE_RUN_ID（steady / status / stop 用の RUN_ID。空欄 = 実行中の試験を自動選択）
#   [実行スクリプトオプション]（1 = 有効 / 0 = 無効）
#     OPT_PLAN                (--plan)                : 実行計画のみ表示（JMeter 起動なし）
#     OPT_YES                 (--yes)                 : 開始前の y/N 確認を省略
#     OPT_NO_ZIP              (--no-zip)              : 終了後の結果 ZIP 作成を省略
#     OPT_DEBUG               (--debug)               : 全リクエストをデバッグログに出力
#     OPT_NO_WARMUP           (--no-warmup)           : 開始前ウォームアップを省略
#     OPT_NO_STEADY_CONSOLE   (--no-steady-console)   : steady 用別コンソールの自動起動を抑止
#     OPT_STEADY_SUMMARY_ONLY (--steady-summary-only) : 定常移行後は JMeter 標準サマリーのみ表示
#   [主な JMeter プロパティ]（空欄 = props/ または JMX の既定値を使用）
#     PROP_SEND_ONLY          (-JSEND_ONLY=...)       : 送信対象の絞り込み（API01 / M / B / IN / SF / IN:M / SF:B 等）
#     PROP_LOAD_FACTORS       (-JLOAD_FACTORS=...)    : 負荷倍率（カンマ区切り。例: 1.0,1.25,1.5,1.75）
#     PROP_RAMPUP_SEC         (-JRAMPUP_SEC=...)      : 初期 Ramp-Up 秒数
#     PROP_HOLD_SEC           (-JHOLD_SEC=...)        : 各段階の定常持続秒数
#     PROP_SETTLE_SEC         (-JSETTLE_SEC=...)      : 安定待ち秒数（評価から除外）
#     PROP_STEP_RAMP_SEC      (-JSTEP_RAMP_SEC=...)   : 段階間 Ramp-Up 秒数（2 段目以降）
#     PROP_MONITOR_SEC        (-JMONITOR_SEC=...)     : [監視] の表示間隔（秒。既定 30）
#     PROP_MEAS_MODE          (-JMEAS_MODE=...)       : 計測 API 呼出方式（independent / chain）
#     PROP_BG_SCALE_MODE      (-JBG_SCALE_MODE=...)   : 背景負荷の倍率（follow / fixed）
#     PROP_STARTUP_WAIT_SEC   (-JSTARTUP_WAIT_SEC=..) : 定常稼働の指示を待つ上限秒数（既定 3600）
#     PROP_READY_COUNT        (-JREADY_COUNT=...)     : 立ち上がり判定 ◎ に必要な連続回数（既定 3）
#     PROP_READY_ERROR_PCT    (-JREADY_ERROR_PCT=...) : 立ち上がり判定のエラー率上限 %（既定 1）
#   [その他の追加引数] EXTRA_ARGS=( ... ) 配列に 1 引数ずつ指定
#     主なキー: -JAPI01_RATE_PH=... / -JAPI01_THREADS=... / -JM00_THREADS=...
#       -JDESIGN_RT_SEC_M=... / -JDESIGN_RT_SEC_B=... / -JTHREAD_SAFETY=... / -JTHREAD_MIN=...
#       -JCONNECT_TIMEOUT=... / -JRESPONSE_TIMEOUT=... / -JTOLERANCE_PCT=... / -JCHAIN_GAP_MS=...
#       -JSTEADY_SUMMARY_ONLY=true|false / -q props/custom.properties / -Lorg.apache.jmeter=WARN
#   [終了後のコンソール保持] KEEP_CONSOLE
#     0 = 終了後にそのまま戻る（既定） / 1 = 対話端末なら Enter 入力まで待機
#   [任意の環境変数] JMETER_HOME / JAVA_HOME / HEAP は props/STb4_FullPerfCapa_env.properties でも設定可
# =====================================================================
if [ -z "${BASH_VERSION:-}" ]; then
  exec bash "$0" "$@"
fi
set -u

# =====================================================================
# [編集箇所] 実行パラメータ設定（ここを編集・保存し、引数なしで実行）
# =====================================================================
# パターン: p0 / p1 / p2 / p3 / steady / status / stop
PATTERN="p0"

# steady / status / stop 実行時に RUN_ID を明示する場合のみ指定（空欄 = 自動選択）
GATE_RUN_ID=""

# 実行スクリプトオプション（1 = 有効 / 0 = 無効）
OPT_PLAN=0
OPT_YES=0
OPT_NO_ZIP=0
OPT_DEBUG=0
OPT_NO_WARMUP=0
OPT_NO_STEADY_CONSOLE=0
OPT_STEADY_SUMMARY_ONLY=0

# 主な JMeter プロパティ（空欄なら props/ または JMX の既定値）
PROP_SEND_ONLY=""
PROP_LOAD_FACTORS=""
PROP_RAMPUP_SEC=""
PROP_HOLD_SEC=""
PROP_SETTLE_SEC=""
PROP_STEP_RAMP_SEC=""
PROP_MONITOR_SEC=""
PROP_MEAS_MODE=""
PROP_BG_SCALE_MODE=""
PROP_STARTUP_WAIT_SEC=""
PROP_READY_COUNT=""
PROP_READY_ERROR_PCT=""

# その他の追加引数（1 引数ずつ配列要素で指定。空白を含む値もそのまま引用符で囲めます）
# 例: EXTRA_ARGS=("-JAPI01_THREADS=10" "-q" "props/custom.properties" "-Lorg.apache.jmeter=WARN")
EXTRA_ARGS=()

# 終了後にコンソールを閉じずに入力待ちにするか（0 = そのまま終了（既定） / 1 = Enter 待ち）
KEEP_CONSOLE=0

# 任意の環境変数上書き（有効にする場合は先頭の # を削除）
# export JMETER_HOME="/opt/apache-jmeter-5.6.3"
# export JAVA_HOME="/usr/lib/jvm/java-17"
# export HEAP="-Xms4g -Xmx4g -XX:MaxMetaspaceSize=512m"

# =====================================================================
# [以下は編集不要] 起動処理
# =====================================================================
trim_ws() {
  local s="$1"
  s="${s#"${s%%[![:space:]]*}"}"
  s="${s%"${s##*[![:space:]]}"}"
  printf '%s' "$s"
}

parse_flag() {
  local name="$1" raw="$2" low
  low="$(printf '%s' "$(trim_ws "$raw")" | tr '[:upper:]' '[:lower:]')"
  case "$low" in
    ""|0|false|off|no) printf '0' ;;
    1|true|on|yes)     printf '1' ;;
    *)
      echo "[ERROR] オプション設定が不正です: ${name}=${raw}（1 または 0 を指定してください）" >&2
      return 1
      ;;
  esac
}

add_prop() {
  local key="$1" val
  val="$(trim_ws "$2")"
  if [ -n "$val" ]; then
    ARGS+=("-J${key}=${val}")
  fi
}

format_disp() {
  local out="./run/run_STb4_FullPerfCapa.sh" a
  if [ "${#ARGS[@]}" -gt 0 ]; then
    for a in "${ARGS[@]}"; do
      case "$a" in
        ""|*[[:space:]]*|*\'*|*\"*|*\&*|*\|*|*\;*|*\(*|*\)*|*\<*|*\>*|*\**|*\?*)
          out="${out} '$(printf '%s' "$a" | sed "s/'/'\\''/g")'"
          ;;
        *)
          out="${out} ${a}"
          ;;
      esac
    done
  fi
  printf '%s' "$out"
}

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
BASE_DIR="$(cd "${SCRIPT_DIR}/.." && pwd)"
RUN_SH="${SCRIPT_DIR}/run_STb4_FullPerfCapa.sh"

IS_HELP=0
if [ "$#" -eq 1 ] && { [ "$1" = "-h" ] || [ "$1" = "--help" ]; }; then
  IS_HELP=1
elif [ "$#" -gt 0 ]; then
  echo "[ERROR] このヘルパーは引数なしで実行します。パラメータの変更はファイル内の [編集箇所] を編集してください（直接引数を渡す場合は ./run/run_STb4_FullPerfCapa.sh を実行してください）。" >&2
  exit 1
fi

KEEP_RAW="${PERF_HELPER_KEEP_CONSOLE:-${KEEP_CONSOLE:-0}}"
KEEP_OPEN="$(parse_flag "KEEP_CONSOLE" "$KEEP_RAW")" || exit 1

ARGS=()
pat="$(trim_ws "${PATTERN:-}")"
if [ -z "$pat" ]; then
  if [ "$IS_HELP" != "1" ]; then
    echo "[ERROR] PATTERN が空欄です。ファイル内の [編集箇所] で PATTERN（例: p0, p1, p2, p3）を設定してください。" >&2
    exit 1
  fi
else
  # validate flags before building ARGS so errors abort cleanly
  _f_err=0
  parse_flag "OPT_PLAN" "${OPT_PLAN:-0}" >/dev/null || _f_err=1
  parse_flag "OPT_YES" "${OPT_YES:-0}" >/dev/null || _f_err=1
  parse_flag "OPT_NO_ZIP" "${OPT_NO_ZIP:-0}" >/dev/null || _f_err=1
  parse_flag "OPT_DEBUG" "${OPT_DEBUG:-0}" >/dev/null || _f_err=1
  parse_flag "OPT_NO_WARMUP" "${OPT_NO_WARMUP:-0}" >/dev/null || _f_err=1
  parse_flag "OPT_NO_STEADY_CONSOLE" "${OPT_NO_STEADY_CONSOLE:-0}" >/dev/null || _f_err=1
  parse_flag "OPT_STEADY_SUMMARY_ONLY" "${OPT_STEADY_SUMMARY_ONLY:-0}" >/dev/null || _f_err=1
  if [ "$_f_err" != "0" ]; then
    exit 1
  fi
  pat_low="$(printf '%s' "$pat" | tr '[:upper:]' '[:lower:]')"
  if [ "$pat_low" = "steady" ] || [ "$pat_low" = "status" ] || [ "$pat_low" = "stop" ]; then
    ARGS+=("$pat_low")
    gate_id="$(trim_ws "${GATE_RUN_ID:-}")"
    [ -n "$gate_id" ] && ARGS+=("$gate_id")
    if [ "$pat_low" != "status" ] && [ "$(parse_flag "OPT_YES" "${OPT_YES:-0}")" = "1" ]; then
      ARGS+=("--yes")
    fi
  else
    ARGS+=("$pat")
    [ "$(parse_flag "OPT_PLAN" "${OPT_PLAN:-0}")" = "1" ] && ARGS+=("--plan")
    [ "$(parse_flag "OPT_YES" "${OPT_YES:-0}")" = "1" ] && ARGS+=("--yes")
    [ "$(parse_flag "OPT_NO_ZIP" "${OPT_NO_ZIP:-0}")" = "1" ] && ARGS+=("--no-zip")
    [ "$(parse_flag "OPT_DEBUG" "${OPT_DEBUG:-0}")" = "1" ] && ARGS+=("--debug")
    [ "$(parse_flag "OPT_NO_WARMUP" "${OPT_NO_WARMUP:-0}")" = "1" ] && ARGS+=("--no-warmup")
    [ "$(parse_flag "OPT_NO_STEADY_CONSOLE" "${OPT_NO_STEADY_CONSOLE:-0}")" = "1" ] && ARGS+=("--no-steady-console")
    [ "$(parse_flag "OPT_STEADY_SUMMARY_ONLY" "${OPT_STEADY_SUMMARY_ONLY:-0}")" = "1" ] && ARGS+=("--steady-summary-only")
    add_prop "SEND_ONLY" "${PROP_SEND_ONLY:-}"
    add_prop "LOAD_FACTORS" "${PROP_LOAD_FACTORS:-}"
    add_prop "RAMPUP_SEC" "${PROP_RAMPUP_SEC:-}"
    add_prop "HOLD_SEC" "${PROP_HOLD_SEC:-}"
    add_prop "SETTLE_SEC" "${PROP_SETTLE_SEC:-}"
    add_prop "STEP_RAMP_SEC" "${PROP_STEP_RAMP_SEC:-}"
    add_prop "MONITOR_SEC" "${PROP_MONITOR_SEC:-}"
    add_prop "MEAS_MODE" "${PROP_MEAS_MODE:-}"
    add_prop "BG_SCALE_MODE" "${PROP_BG_SCALE_MODE:-}"
    add_prop "STARTUP_WAIT_SEC" "${PROP_STARTUP_WAIT_SEC:-}"
    add_prop "READY_COUNT" "${PROP_READY_COUNT:-}"
    add_prop "READY_ERROR_PCT" "${PROP_READY_ERROR_PCT:-}"
    if [ "${#EXTRA_ARGS[@]}" -gt 0 ]; then
      ARGS+=("${EXTRA_ARGS[@]}")
    fi
  fi
fi

DISP_CMD="$(format_disp)"
if [ "$IS_HELP" = "1" ]; then
  echo "=========================================================================="
  echo "[起動ヘルパー] run/run_STb4_FullPerfCapa.sh 用ヘルパー（JMX: STb4_FullPerfCapa.jmx）"
  echo "  ヘルパーファイル : $0"
  echo "  作業フォルダ     : ${BASE_DIR}"
  echo "  現在の設定       : ${DISP_CMD}"
  echo "  使い方           : ファイル内の [編集箇所] を編集・保存し、引数なしで実行します。"
  echo "=========================================================================="
  exit 0
fi

if [ ! -f "$RUN_SH" ]; then
  echo "[ERROR] 実行スクリプトが見つかりません: ${RUN_SH}" >&2
  exit 1
fi

cd "$BASE_DIR" || exit 1
echo "=========================================================================="
echo "[起動ヘルパー] ヘルパー : $(basename "$0")"
echo "               作業場所 : ${BASE_DIR}"
echo "               実行内容 : ${DISP_CMD}"
echo "=========================================================================="

if [ -x "$RUN_SH" ]; then
  "$RUN_SH" "${ARGS[@]}"
else
  bash "$RUN_SH" "${ARGS[@]}"
fi
RC=$?

if [ "$KEEP_OPEN" = "1" ] && [ -t 0 ]; then
  echo ""
  echo "=========================================================================="
  echo "[起動ヘルパー] 終了しました（終了コード: ${RC}）。"
  printf "Enter キーを押すと閉じます..."
  read -r _ || true
fi
exit "$RC"
