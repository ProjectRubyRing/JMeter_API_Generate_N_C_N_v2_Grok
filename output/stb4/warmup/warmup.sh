#!/usr/bin/env bash
#
# warmup.sh - JMeter 実行前のウォームアップ (Linux 用)
#
# テスト用LANに接続した直後は名前解決の初回アクセスに時間がかかり、JMeter が
# 「ホストが見つからない」エラーになることがある。本スクリプトは対象ホストの
# 名前解決 (ポート指定時は TCP 接続も) を成功するまでリトライし、最後に全対象を
# もう一度確認する。
# 続いて、リクエストファイル (requests.txt) に書いた HTTP リクエストを curl で
# 1 件ずつ送信し、ステータス 200 が返るかを確認する。失敗したリクエストがあっても
# (ウォームアップに失敗していても) すべてのリクエストを送信する。
# すべて成功すれば終了コード 0、1つでも失敗すれば 1 を返す。
#
# 名前解決には getent を使う。これは JMeter (Java) と同じ OS のリゾルバ
# (/etc/hosts, /etc/nsswitch.conf, /etc/resolv.conf) を通るため。
#
# ※ 画面出力は端末のロケールに依存しないよう英語 (ASCII) にしている。

set -u

MAX_ATTEMPTS=10
INTERVAL_SEC=3
TIMEOUT_SEC=5
TARGET_FILE=""
REQUEST_FILE=""
HTTP_TIMEOUT_SEC=30
INSECURE=0
SCRIPT_DIR=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)

usage() {
    cat <<'EOF'
Usage: warmup.sh [-f FILE] [-r FILE] [-n ATTEMPTS] [-i SEC] [-t SEC] [-T SEC] [-k] [TARGET...]

Resolve each target host (and connect to its TCP port, if one is given) with
retries, so that the first JMeter request does not fail with "unknown host".
Then send each HTTP request in the request file once with curl and check that
it returns status 200. All requests are sent, even if some of them fail.

TARGET formats:
  host                 name resolution only
  host:port            name resolution + TCP connect
  http[s]://host/...   name resolution + TCP connect (port 80/443 if omitted)

Options:
  -f FILE      read targets from FILE (one per line, '#' starts a comment)
               default: targets.txt next to this script, if no TARGET is given
  -r FILE      read HTTP requests from FILE (format: see requests.sample.txt)
               default: requests.txt next to this script, if it exists
  -n ATTEMPTS  max attempts per target      (default: 10)
  -i SEC       wait between attempts        (default: 3)
  -t SEC       timeout of a single check    (default: 5)
  -T SEC       timeout of an HTTP request   (default: 30)
  -k           do not verify the server certificate of HTTPS requests
  -h           show this help

The hosts of the HTTP requests are warmed up as targets, too.

Exit code: 0 = all checks OK, 1 = at least one check failed, 2 = usage error
EOF
}

die_usage() {
    echo "ERROR: $1" >&2
    echo "Try 'warmup.sh -h' for help." >&2
    exit 2
}

is_uint() { [[ $1 =~ ^[0-9]+$ ]]; }

while getopts ":f:r:n:i:t:T:kh" opt; do
    case "$opt" in
        f) TARGET_FILE=$OPTARG ;;
        r) REQUEST_FILE=$OPTARG ;;
        n) MAX_ATTEMPTS=$OPTARG ;;
        i) INTERVAL_SEC=$OPTARG ;;
        t) TIMEOUT_SEC=$OPTARG ;;
        T) HTTP_TIMEOUT_SEC=$OPTARG ;;
        k) INSECURE=1 ;;
        h) usage; exit 0 ;;
        :) die_usage "option -$OPTARG requires a value" ;;
        *) die_usage "unknown option -$OPTARG" ;;
    esac
done
shift $((OPTIND - 1))

{ is_uint "$MAX_ATTEMPTS" && [ "$MAX_ATTEMPTS" -ge 1 ]; } || die_usage "-n must be an integer >= 1"
is_uint "$INTERVAL_SEC" || die_usage "-i must be an integer >= 0"
{ is_uint "$TIMEOUT_SEC" && [ "$TIMEOUT_SEC" -ge 1 ]; } || die_usage "-t must be an integer >= 1"
{ is_uint "$HTTP_TIMEOUT_SEC" && [ "$HTTP_TIMEOUT_SEC" -ge 1 ]; } || die_usage "-T must be an integer >= 1"

command -v getent >/dev/null 2>&1 || { echo "ERROR: 'getent' command is required." >&2; exit 2; }
command -v timeout >/dev/null 2>&1 || { echo "ERROR: 'timeout' command is required." >&2; exit 2; }

# ---- 対象リストの組み立て ---------------------------------------------------

RAW_TARGETS=("$@")

# 引数もファイル指定もなければ、スクリプトと同じ場所の targets.txt を使う
if [ ${#RAW_TARGETS[@]} -eq 0 ] && [ -z "$TARGET_FILE" ]; then
    [ -f "$SCRIPT_DIR/targets.txt" ] && TARGET_FILE=$SCRIPT_DIR/targets.txt
fi

if [ -n "$TARGET_FILE" ]; then
    [ -f "$TARGET_FILE" ] && [ -r "$TARGET_FILE" ] || die_usage "cannot read target file: $TARGET_FILE"
    while IFS= read -r line || [ -n "$line" ]; do
        line=${line#$'\xEF\xBB\xBF'}    # UTF-8 の BOM を除く
        line=${line%%#*}                # コメント除去
        line=${line//$'\r'/}            # Windows で編集された CRLF 対策
        read -r -a words <<< "$line"    # 空白で分け、ファイル名のパターンとして展開しない
        RAW_TARGETS+=(${words[@]+"${words[@]}"})
    done < "$TARGET_FILE"
fi

# ---- HTTP リクエストの読み込み ----------------------------------------------
#
# 書式 (詳細は requests.sample.txt):
#   [GET|POST] URL    リクエストの開始 (メソッド省略時は GET)
#   Name: value       リクエストヘッダ
#   (空行)
#   本文              リクエストボディ (POST のみ。複数行可)
# 次のリクエスト行か "###" 行までが 1 つのリクエスト。"#" で始まる行はコメント。

REQ_METHODS=()      # GET / POST
REQ_URLS=()         # URL
REQ_HEADERS=()      # ヘッダ ("Name: value" を改行区切りで連結)
REQ_BODIES=()       # 本文 (GET は空)

# -r の指定がなければ、スクリプトと同じ場所の requests.txt があれば使う
if [ -z "$REQUEST_FILE" ] && [ -f "$SCRIPT_DIR/requests.txt" ]; then
    REQUEST_FILE=$SCRIPT_DIR/requests.txt
fi

die_request() {     # die_request 行番号 メッセージ
    echo "ERROR: $REQUEST_FILE line $1: $2" >&2
    echo "See requests.sample.txt for the format." >&2
    exit 2
}

# 前後の空白を除いた文字列を TRIMMED に入れる
trim() {
    TRIMMED=${1#"${1%%[![:space:]]*}"}
    TRIMMED=${TRIMMED%"${TRIMMED##*[![:space:]]}"}
}

# "[METHOD] http(s)://..." の行なら RL_METHOD (大文字) と RL_URL を設定して 0 を返す。
# 未対応のメソッド (PUT など) もここで拾い、呼び出し側でエラーにする。
REQUEST_LINE_RE='^[[:space:]]*((GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS|TRACE|CONNECT)[[:space:]]+)?(https?://[^[:space:]]+)([[:space:]]+HTTP/[0-9.]+)?[[:space:]]*$'
HEADER_RE='^[A-Za-z0-9!#$%&*+.^_|~-]+:'
is_request_line() {
    local rc scheme
    shopt -s nocasematch
    [[ $1 =~ $REQUEST_LINE_RE ]]
    rc=$?
    shopt -u nocasematch
    [ $rc -eq 0 ] || return 1
    RL_METHOD=${BASH_REMATCH[2]^^}
    RL_URL=${BASH_REMATCH[3]}
    [ -n "$RL_METHOD" ] || RL_METHOD=GET
    scheme=${RL_URL%%://*}                      # "HTTPS://..." も受け付ける
    RL_URL=${scheme,,}://${RL_URL#*://}
    return 0
}

CUR_METHOD="" CUR_URL="" CUR_HEADERS="" CUR_BODY=() CUR_STATE=none

# 読み込み中のリクエストを確定して REQ_* に追加する
flush_request() {
    [ -n "$CUR_URL" ] || return 0
    local first=0 last=$((${#CUR_BODY[@]} - 1)) body="" j
    # 本文の前後の空行は無視する
    while [ $first -le $last ] && [[ ${CUR_BODY[$first]} =~ ^[[:space:]]*$ ]]; do first=$((first + 1)); done
    while [ $last -ge $first ] && [[ ${CUR_BODY[$last]} =~ ^[[:space:]]*$ ]]; do last=$((last - 1)); done
    for ((j = first; j <= last; j++)); do
        [ $j -gt $first ] && body+=$'\n'
        body+=${CUR_BODY[$j]}
    done
    REQ_METHODS+=("$CUR_METHOD")
    REQ_URLS+=("$CUR_URL")
    REQ_HEADERS+=("$CUR_HEADERS")
    REQ_BODIES+=("$body")
    CUR_URL=""
}

if [ -n "$REQUEST_FILE" ]; then
    [ -f "$REQUEST_FILE" ] && [ -r "$REQUEST_FILE" ] || die_usage "cannot read request file: $REQUEST_FILE"
    lineno=0
    while IFS= read -r line || [ -n "$line" ]; do
        lineno=$((lineno + 1))
        line=${line%$'\r'}                                  # CRLF 対策
        [ $lineno -eq 1 ] && line=${line#$'\xEF\xBB\xBF'}   # UTF-8 の BOM を除く
        if [[ $line =~ ^[[:space:]]*### ]]; then            # 区切り行
            flush_request
            CUR_STATE=none
            continue
        fi
        [[ $line =~ ^[[:space:]]*# ]] && continue           # コメント行
        if is_request_line "$line"; then                    # 新しいリクエストの開始
            case "$RL_METHOD" in
                GET|POST) ;;
                *) die_request "$lineno" "unsupported method '$RL_METHOD' (use GET or POST)" ;;
            esac
            flush_request
            CUR_METHOD=$RL_METHOD CUR_URL=$RL_URL CUR_HEADERS="" CUR_BODY=() CUR_STATE=headers
            continue
        fi
        trim "$line"
        case "$CUR_STATE" in
            none)
                [ -z "$TRIMMED" ] && continue
                die_request "$lineno" "expected a request line like 'GET https://host/path': $TRIMMED"
                ;;
            headers)        # 空行まではヘッダ
                if [ -z "$TRIMMED" ]; then
                    CUR_STATE=body
                    continue
                fi
                [[ $TRIMMED =~ $HEADER_RE ]] ||
                    die_request "$lineno" "invalid header (write 'Name: value'; put a blank line before the body): $TRIMMED"
                CUR_HEADERS+="$TRIMMED"$'\n'
                ;;
            body)           # 空行の後は本文
                if [ "$CUR_METHOD" = GET ]; then
                    [ -z "$TRIMMED" ] && continue
                    die_request "$lineno" "a GET request cannot have a body (use POST): $TRIMMED"
                fi
                CUR_BODY+=("$line")
                ;;
        esac
    done < "$REQUEST_FILE"
    flush_request
fi

# ---- 対象の分解 -------------------------------------------------------------

HOSTS=()    # ホスト名
PORTS=()    # ポート番号 (空なら名前解決のみ)
LABELS=()   # 表示用

# "host" / "host:port" / "[v6]:port" / "http(s)://host[:port]/path" を分解する
add_target() {
    local raw=$1 rest=$1 host port="" default_port=""

    case "${rest,,}" in
        http://*)  default_port=80;  rest=${rest#*://} ;;
        https://*) default_port=443; rest=${rest#*://} ;;
    esac
    rest=${rest%%[/?#]*}    # パス・クエリ・フラグメントを捨てる
    rest=${rest##*@}        # user:pass@ を捨てる

    if [[ $rest =~ ^\[([^]]+)\](:([0-9]+))?$ ]]; then          # [IPv6]:port
        host=${BASH_REMATCH[1]}; port=${BASH_REMATCH[3]}
    elif [[ $rest =~ ^([^:]+)(:([0-9]+))?$ ]]; then            # host:port
        host=${BASH_REMATCH[1]}; port=${BASH_REMATCH[3]}
    elif [[ $rest =~ ^[0-9A-Fa-f:.]*:[0-9A-Fa-f:.]*:[0-9A-Fa-f:.]*$ ]]; then  # 括弧なし IPv6
        host=$rest
    else
        die_usage "invalid target: $raw"
    fi
    case "$host" in
        -*) die_usage "invalid target: $raw" ;;
    esac
    [ -n "$port" ] || port=$default_port
    if [ -n "$port" ]; then
        local p=${port#"${port%%[!0]*}"}
        if [ -z "$p" ] || [ ${#p} -gt 5 ] || [ "$p" -lt 1 ] || [ "$p" -gt 65535 ]; then
            die_usage "invalid port in target: $raw"
        fi
        port=$p
    fi

    local label=$host
    if [ -n "$port" ]; then
        case "$host" in
            *:*) label="[$host]:$port" ;;
            *)   label="$host:$port" ;;
        esac
    fi

    local l label_lc="${label,,}"
    for l in ${LABELS[@]+"${LABELS[@]}"}; do    # 重複は無視（大文字・小文字を区別しない）
        [ "${l,,}" = "$label_lc" ] && return 0
    done
    HOSTS+=("$host"); PORTS+=("$port"); LABELS+=("$label")
}

for t in ${RAW_TARGETS[@]+"${RAW_TARGETS[@]}"}; do
    add_target "$t"
done
# HTTP リクエスト先のホストもウォームアップの対象にする
for t in ${REQ_URLS[@]+"${REQ_URLS[@]}"}; do
    add_target "$t"
done

[ ${#LABELS[@]} -gt 0 ] || die_usage "no targets given"

if [ ${#REQ_URLS[@]} -gt 0 ]; then
    command -v curl >/dev/null 2>&1 ||
        { echo "ERROR: 'curl' command is required for the HTTP requests in $REQUEST_FILE." >&2; exit 2; }
fi

# ---- チェック処理 -----------------------------------------------------------

now_ms() {
    local ns
    ns=$(date +%s%N 2>/dev/null)
    if [[ $ns =~ ^[0-9]{11,}$ ]]; then
        echo $((ns / 1000000))
    else
        echo $(($(date +%s) * 1000))
    fi
}

# 1対象をチェックする。結果の説明を DETAIL に入れ、成功なら 0 を返す。
DETAIL=""
check_target() {
    local host=$1 port=$2 out rc ips t0 t1 t2

    t0=$(now_ms)
    out=$(timeout "$TIMEOUT_SEC" getent ahosts -- "$host" 2>/dev/null)
    rc=$?
    t1=$(now_ms)
    if [ $rc -eq 124 ]; then
        DETAIL="DNS timeout (${TIMEOUT_SEC}s)"
        return 1
    elif [ $rc -ne 0 ] || [ -z "$out" ]; then
        DETAIL="DNS: host not found ($((t1 - t0)) ms)"
        return 1
    fi
    ips=$(awk '!seen[$1]++ { printf "%s%s", sep, $1; sep = "," }' <<<"$out")
    DETAIL="DNS $ips ($((t1 - t0)) ms)"

    [ -n "$port" ] || return 0

    # bash の /dev/tcp で TCP 接続を試す (接続できたらすぐ閉じる)
    # shellcheck disable=SC2016
    timeout "$TIMEOUT_SEC" bash -c 'exec 3<>"/dev/tcp/$1/$2"' _ "$host" "$port" 2>/dev/null
    rc=$?
    t2=$(now_ms)
    if [ $rc -eq 124 ]; then
        DETAIL="$DETAIL, TCP $port timeout (${TIMEOUT_SEC}s)"
        return 1
    elif [ $rc -ne 0 ]; then
        DETAIL="$DETAIL, TCP $port connect failed ($((t2 - t1)) ms)"
        return 1
    fi
    DETAIL="$DETAIL, TCP $port connected ($((t2 - t1)) ms)"
    return 0
}

# HTTP ステータスコードの説明 (表示用) を REASON に入れる
http_reason() {
    case "$1" in
        201) REASON="Created" ;;               202) REASON="Accepted" ;;
        204) REASON="No Content" ;;            301) REASON="Moved Permanently" ;;
        302) REASON="Found" ;;                 303) REASON="See Other" ;;
        304) REASON="Not Modified" ;;          307) REASON="Temporary Redirect" ;;
        308) REASON="Permanent Redirect" ;;    400) REASON="Bad Request" ;;
        401) REASON="Unauthorized" ;;          403) REASON="Forbidden" ;;
        404) REASON="Not Found" ;;             405) REASON="Method Not Allowed" ;;
        408) REASON="Request Timeout" ;;       409) REASON="Conflict" ;;
        413) REASON="Content Too Large" ;;     415) REASON="Unsupported Media Type" ;;
        422) REASON="Unprocessable Content" ;; 429) REASON="Too Many Requests" ;;
        500) REASON="Internal Server Error" ;; 501) REASON="Not Implemented" ;;
        502) REASON="Bad Gateway" ;;           503) REASON="Service Unavailable" ;;
        504) REASON="Gateway Timeout" ;;
        *)   REASON="" ;;
    esac
}

# 応答本文の先頭を 1 行にまとめて出力する (制御文字は空白に置き換える)
response_excerpt() {
    local s
    [ -s "$1" ] || return 0
    s=$(head -c 2000 "$1" | tr '\000-\037\177' ' ' | tr -s ' ')
    trim "$s"
    s=$TRIMMED
    [ ${#s} -le 120 ] || s="${s:0:120}..."
    printf '%s' "$s"
}

# HTTP リクエスト (番号 i) を 1 回送信する。結果の説明を DETAIL に、ステータスが
# 200 以外のときは応答本文の先頭を EXCERPT に入れ、ステータス 200 なら 0 を返す。
EXCERPT=""
check_http() {
    local i=$1 h wo rc code="000" secs="" location="" elapsed="" err
    local args=(-q --globoff -sS -o "$TMP_DIR/response" -w '%{http_code}|%{time_total}|%{redirect_url}'
                --max-time "$HTTP_TIMEOUT_SEC")
    [ "$INSECURE" -eq 1 ] && args+=(-k)
    while IFS= read -r h; do
        [ -n "$h" ] && args+=(-H "$h")
    done <<<"${REQ_HEADERS[$i]}"

    EXCERPT=""
    rm -f "$TMP_DIR/response" "$TMP_DIR/stderr"
    if [ "${REQ_METHODS[$i]}" = POST ]; then
        # 本文は標準入力から渡す (本文の先頭が @ でもファイル名と解釈されないように)
        wo=$(printf '%s' "${REQ_BODIES[$i]}" |
             curl "${args[@]}" --data-binary @- "${REQ_URLS[$i]}" 2>"$TMP_DIR/stderr")
    else
        wo=$(curl "${args[@]}" "${REQ_URLS[$i]}" 2>"$TMP_DIR/stderr" </dev/null)
    fi
    rc=$?
    if [[ $wo =~ ^([0-9]{3})\|([^|]*)\|(.*)$ ]]; then
        code=${BASH_REMATCH[1]} secs=${BASH_REMATCH[2]} location=${BASH_REMATCH[3]}
    fi
    if [[ $secs =~ ^([0-9]+)[.,]([0-9]{3}) ]]; then
        elapsed=" ($((10#${BASH_REMATCH[1]} * 1000 + 10#${BASH_REMATCH[2]})) ms)"
    fi

    if [ $rc -ne 0 ]; then      # 名前解決・接続・タイムアウト・TLS などのエラー
        err=$(grep '^curl: (' "$TMP_DIR/stderr" 2>/dev/null | tail -n 1)
        [ -n "$err" ] || err=$(tr -s '\r\n' '  ' <"$TMP_DIR/stderr" 2>/dev/null)
        trim "$err"
        DETAIL=${TRIMMED:-"curl exit code $rc"}
        if { [ $rc -eq 51 ] || [ $rc -eq 60 ]; } && [ "$INSECURE" -eq 0 ]; then
            DETAIL="$DETAIL (to skip the certificate check, run with -k)"
        fi
        return 1
    fi
    if [ "$code" = 200 ]; then
        DETAIL="HTTP 200$elapsed"
        return 0
    fi
    if [ "$code" = 000 ]; then
        DETAIL="no HTTP response"
        return 1
    fi
    http_reason "$code"
    DETAIL="HTTP $code${REASON:+ $REASON}, expected 200$elapsed"
    [ -n "$location" ] && DETAIL="$DETAIL, Location: $location"
    EXCERPT=$(response_excerpt "$TMP_DIR/response")
    return 1
}

echo "=== JMeter warm-up: ${#LABELS[@]} target(s), max $MAX_ATTEMPTS attempts," \
     "interval ${INTERVAL_SEC}s, timeout ${TIMEOUT_SEC}s ==="
if [ -r /etc/resolv.conf ]; then
    echo "DNS servers: $(awk '$1 == "nameserver" { printf "%s%s", sep, $2; sep = ", " }' /etc/resolv.conf)"
fi

TARGET_DETAILS=()   # 失敗した対象の最後のエラー内容

# 未成功の対象だけを、全対象が成功するか MAX_ATTEMPTS 回に達するまで繰り返す
pending=("${!LABELS[@]}")
attempt=1
while :; do
    failed=()
    for i in "${pending[@]}"; do
        if check_target "${HOSTS[$i]}" "${PORTS[$i]}"; then
            printf '[ OK ] %-30s %s (attempt %d)\n' "${LABELS[$i]}" "$DETAIL" "$attempt"
        else
            printf '[FAIL] %-30s %s (attempt %d/%d)\n' "${LABELS[$i]}" "$DETAIL" "$attempt" "$MAX_ATTEMPTS"
            failed+=("$i")
            TARGET_DETAILS[$i]=$DETAIL
        fi
    done
    pending=(${failed[@]+"${failed[@]}"})
    if [ ${#pending[@]} -eq 0 ] || [ "$attempt" -ge "$MAX_ATTEMPTS" ]; then
        break
    fi
    attempt=$((attempt + 1))
    echo "  ... ${#pending[@]} target(s) not ready, retrying in ${INTERVAL_SEC}s"
    sleep "$INTERVAL_SEC"
done

# 最終確認: ウォームアップ後の状態で全対象をもう一度チェックする
ng=()
if [ ${#pending[@]} -eq 0 ]; then
    echo "--- verify ---"
    for i in "${!LABELS[@]}"; do
        if check_target "${HOSTS[$i]}" "${PORTS[$i]}"; then
            printf '[ OK ] %-30s %s\n' "${LABELS[$i]}" "$DETAIL"
        else
            printf '[FAIL] %-30s %s\n' "${LABELS[$i]}" "$DETAIL"
            ng+=("$i")
            TARGET_DETAILS[$i]=$DETAIL
        fi
    done
else
    ng=("${pending[@]}")
fi

# HTTP チェック: 失敗したリクエストがあっても、すべてのリクエストを 1 回ずつ送信する
http_ng=()
HTTP_DETAILS=()     # 失敗したリクエストのエラー内容
if [ ${#REQ_URLS[@]} -gt 0 ]; then
    TMP_DIR=$(mktemp -d "${TMPDIR:-/tmp}/warmup.XXXXXX") ||
        { echo "ERROR: cannot create a temporary directory." >&2; exit 2; }
    trap 'rm -rf "$TMP_DIR"' EXIT
    trap 'rm -rf "$TMP_DIR"; exit 130' INT
    trap 'rm -rf "$TMP_DIR"; exit 143' TERM

    width=30        # 表示の桁そろえ (最大 60 桁)
    for url in "${REQ_URLS[@]}"; do
        [ $((${#url} + 5)) -gt $width ] && width=$((${#url} + 5))
    done
    [ $width -le 60 ] || width=60

    echo "--- HTTP check: ${#REQ_URLS[@]} request(s), timeout ${HTTP_TIMEOUT_SEC}s ---"
    for i in "${!REQ_URLS[@]}"; do
        printf -v label '%-4s %s' "${REQ_METHODS[$i]}" "${REQ_URLS[$i]}"
        if check_http "$i"; then
            printf '[ OK ] %-*s %s\n' "$width" "$label" "$DETAIL"
        else
            printf '[FAIL] %-*s %s\n' "$width" "$label" "$DETAIL"
            [ -z "$EXCERPT" ] || printf '       response: %s\n' "$EXCERPT"
            http_ng+=("$i")
            HTTP_DETAILS[$i]=$DETAIL
        fi
    done
fi

if [ ${#ng[@]} -eq 0 ] && [ ${#http_ng[@]} -eq 0 ]; then
    summary="all ${#LABELS[@]} target(s) are ready"
    if [ ${#REQ_URLS[@]} -gt 0 ]; then
        summary="$summary, all ${#REQ_URLS[@]} HTTP request(s) returned 200"
    fi
    echo "=== RESULT: OK - $summary. You can start JMeter. ==="
    exit 0
fi

summary=""
if [ ${#ng[@]} -gt 0 ]; then
    summary="${#ng[@]} of ${#LABELS[@]} target(s)"
fi
if [ ${#http_ng[@]} -gt 0 ]; then
    summary="${summary:+$summary and }${#http_ng[@]} of ${#REQ_URLS[@]} HTTP request(s)"
fi
echo "=== RESULT: NG - $summary failed: ==="
for i in ${ng[@]+"${ng[@]}"}; do
    echo "  - ${LABELS[$i]}: ${TARGET_DETAILS[$i]}"
done
for i in ${http_ng[@]+"${http_ng[@]}"}; do
    echo "  - ${REQ_METHODS[$i]} ${REQ_URLS[$i]}: ${HTTP_DETAILS[$i]}"
done
if [ ${#ng[@]} -gt 0 ]; then
    echo "Check the LAN cable / IP address / DNS server settings, then run again."
fi
if [ ${#http_ng[@]} -gt 0 ]; then
    echo "Check the server status and the HTTP requests in $REQUEST_FILE, then run again."
fi
exit 1
