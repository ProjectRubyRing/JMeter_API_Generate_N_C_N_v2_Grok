// perf 構成のデバッグログ（D01）と、Z01 がデバッグログを閉じる処理を、モックの JMeter 環境で確かめる（test_perf_scripts.py）。
//   システムプロパティ jmx.basedir: JMX のフォルダ（RESULT_DIR=~/res の出力先）
// 成功すると最後に「DEBUG LOG OK」を出力する。
import java.time.LocalDateTime
import java.time.ZoneId
import org.apache.jmeter.protocol.http.sampler.HTTPSampleResult
import org.apache.jmeter.protocol.http.sampler.MockAssertion

File base = new File(System.getProperty('jmx.basedir'))
def dName = '任意_デバッグログ（-JDEBUG_LOG指定時のみ・1リクエスト1行）'
def zName = 'Z01_API別・グループ別集計CSVの出力'
long t0 = LocalDateTime.of(2026, 1, 2, 3, 4, 5, 678000000).atZone(ZoneId.systemDefault()).toInstant().toEpochMilli()
String ts = '2026-01-02 03:04:05.678'
def http = { Map m -> new HTTPSampleResult([label: 'API01_IN_計測_テスト', start: t0, method: 'POST', url: 'https://api.example.test/v1/check'] + m) }
def runD = { vars, props, res, log = null -> env.run(dName, [vars: vars, props: props, log: log ?: env.MockLog.newInstance(), sampleResult: res]) }
// デバッグログの中身: [BOM の有無, # で始まる行, リクエストの行（実行スクリプトが数える形式）]
def read = { File f ->
    String text = f.getText('UTF-8')
    boolean bom = text.startsWith('﻿')
    def lines = (bom ? text.substring(1) : text).readLines()
    [bom, lines.findAll { it.startsWith('#') },
     lines.findAll { it ==~ /[0-9]{4}-[0-9]{2}-[0-9]{2} [0-9]{2}:[0-9]{2}:[0-9]{2}\.[0-9]{3} \| (OK|NG) \| .*/ }, lines]
}

// ---- 1) 本番モード（DEBUG_LOG なし・false）: 何も書かない。最初の HTTP リクエストで決めた結果（false）を保持する
def vars0 = env.resolve([RESULT_DIR: '~/res0', RUN_ID: 'R0'])
def props0 = new Properties()
runD(vars0, props0, env.MockResult.newInstance(label: 'x', start: t0, time: 1))     // HTTP 以外のサンプルでは決めない
assert !props0.containsKey('PERF_DEBUG')
runD(vars0, props0, http([:]))
assert props0.get('PERF_DEBUG') == Boolean.FALSE
def varsF = env.resolve([DEBUG_LOG: 'false', RESULT_DIR: '~/res0', RUN_ID: 'R0'])
def propsF = new Properties()
runD(varsF, propsF, http([:]))
assert propsF.get('PERF_DEBUG') == Boolean.FALSE
assert !new File(base, 'res0').exists()
println 'PRODUCTION MODE OK'

// ---- 2) デバッグモード（DEBUG_LOG=true）: RESULT_DIR の debug_requests_<RUN_ID>.txt に、1 リクエスト 1 行で書く
def vars = env.resolve([DEBUG_LOG: 'true', RESULT_DIR: '~/res', RUN_ID: 'DBG'])
def props = new Properties()
String DS = '$' + '{'
def cases = [
    // JSON: 入れ子・配列（1 からの連番）・数値・true / false / null・空の文字列・空の配列・\u エスケープ・改行 + 複数ヘッダ
    [http(body: '{"keiyakuNo":"K0001","kana":"\\u30e4\\u30de\\u30c0","amount":12.50,"flag":true,"none":null,"memo":"","tags":[],' +
                '"items":[{"code":"A1","qty":1},{"code":"B2","qty":2}],"note":"a\\nb"}',
          requestHeaders: 'Connection: keep-alive\nContent-Type: application/json; charset=UTF-8\nUser-ID: u001\nX-Empty:\n'),
     ' | OK | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: keiyakuNo=K0001, kana=ヤマダ, amount=12.50, flag=true, none=null, memo="", tags=[], ' +
     'items_1_code=A1, items_1_qty=1, items_2_code=B2, items_2_qty=2, note=a\\nb | ' +
     'リクエストヘッダ: Connection: keep-alive, Content-Type: application/json; charset=UTF-8, User-ID: u001, X-Empty:'],
    // URL のクエリ（GET）: % を戻し、同じ名前には連番を付ける（ヘッダなし）
    [http(method: 'GET', url: 'https://api.example.test/v1/search?a=1&name=%E5%B1%B1%E7%94%B0&a=2&q=x+y'),
     ' | OK | API01_IN_計測_テスト | GET https://api.example.test/v1/search?a=1&name=%E5%B1%B1%E7%94%B0&a=2&q=x+y | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: a_1=1, name=山田, a_2=2, q=x y | リクエストヘッダ: なし'],
    // 秘密の値: 認可情報・Cookie・API キーなどのヘッダは、ヘッダ名だけを残して ***（大文字・小文字は区別しない。名前に token・secret・
    // password・authorization・api-key を含むヘッダも）。URL の userinfo も ***。ほかのヘッダ・クエリの値はそのまま
    [http(method: 'GET', url: 'https://user1:pass-word@api.example.test/v1/check?id=1',
          requestHeaders: 'Authorization: Bearer secret-value\nCookie: SESSION=cookie-secret; theme=dark\nAccept: application/json\n' +
                          'proxy-authorization: Basic cHJveHk6eHg=\nX-API-KEY: key-1\nX-Api-Key: key-2\nAPI-Key: key-3\nSet-Cookie: sc-1\n' +
                          'X-Auth-Token: tok-1\nX-Client-Secret: cs-1\nDB-Password: pw-1\nX-Authorization-Info: ai-1\nX-My-Api-Key-Id: ak-1\n' +
                          'User-ID: u777\n'),
     ' | OK | API01_IN_計測_テスト | GET https://***@api.example.test/v1/check?id=1 | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: id=1 | リクエストヘッダ: Authorization: ***, Cookie: ***, Accept: application/json, proxy-authorization: ***, ' +
     'X-API-KEY: ***, X-Api-Key: ***, API-Key: ***, Set-Cookie: ***, X-Auth-Token: ***, X-Client-Secret: ***, DB-Password: ***, ' +
     'X-Authorization-Info: ***, X-My-Api-Key-Id: ***, User-ID: u777'],
    // XML: 属性（xmlns は除く）・名前空間の接頭辞を除いた要素名・同じ名前が続く要素の連番・空の要素
    [http(body: '<?xml version="1.0" encoding="UTF-8"?>\n<ns:req xmlns:ns="urn:x" ver="2"><ns:customer id="C1"><name>山田</name></ns:customer>' +
                '<item>a</item><item>b</item><empty/></ns:req>', requestHeaders: 'Content-Type: application/xml\n'),
     ' | OK | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: ver=2, customer_id=C1, customer_name=山田, item_1=a, item_2=b, empty="" | リクエストヘッダ: Content-Type: application/xml'],
    // form
    [http(body: 'x=1&y=a+b&z=%E3%81%82', requestHeaders: 'Content-Type: application/x-www-form-urlencoded\n'),
     ' | OK | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: x=1, y=a b, z=あ | リクエストヘッダ: Content-Type: application/x-www-form-urlencoded'],
    // multipart（ファイルはファイル名）
    [http(body: '--BOUND\r\nContent-Disposition: form-data; name="f1"\r\nContent-Type: text/plain\r\n\r\nv1\r\n' +
                '--BOUND\r\nContent-Disposition: form-data; name="file"; filename="a.txt"\r\n\r\nDATA\r\n--BOUND--\r\n',
          requestHeaders: 'Content-Type: multipart/form-data; boundary=BOUND\n'),
     ' | OK | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: f1=v1, file=（ファイル a.txt） | リクエストヘッダ: Content-Type: multipart/form-data; boundary=BOUND'],
    // そのほかの本文（raw）は BODY=本文（改行は \n）
    [http(body: 'hello\nworld', requestHeaders: 'Content-Type: text/plain\n'),
     ' | OK | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: BODY=hello\\nworld | リクエストヘッダ: Content-Type: text/plain'],
    // JSON として読めない本文（データファイルの JSON の誤りなど）は、本文のまま
    [http(body: '{"a":', requestHeaders: 'Content-Type: application/json\n'),
     ' | OK | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: BODY={"a":（JSON として解析できないため本文のまま） | リクエストヘッダ: Content-Type: application/json'],
    // HTTP のエラー: 応答メッセージ・検証の失敗・応答の本文
    [http(ok: false, code: '500', message: 'Internal Server Error', body: '{"id":"X"}', requestHeaders: 'User-ID: u500\n',
          assertions: [new MockAssertion(failure: true, failureMessage: 'HTTPステータスが2xx以外')], responseData: '{"error":"boom",\n"detail":"x"}'),
     ' | NG | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 500 | レスポンスメッセージ: Internal Server Error | ' +
     'リクエストボディ: id=X | リクエストヘッダ: User-ID: u500 | エラー: HTTPステータスが2xx以外 ／ 応答: {"error":"boom",\\n"detail":"x"}'],
    // 応答が無い（接続できない）: ステータスは「応答なし」、レスポンスメッセージ・エラーは例外の名前と内容（応答の本文 = スタックトレースは書かない）
    [http(ok: false, code: 'Non HTTP response code: java.net.ConnectException', message: 'Non HTTP response message: Connection refused',
          body: '{"id":"Y"}', responseData: 'java.net.ConnectException: Connection refused\n\tat x.y(Z.java:1)'),
     ' | NG | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 応答なし | レスポンスメッセージ: java.net.ConnectException: Connection refused | ' +
     'リクエストボディ: id=Y | リクエストヘッダ: なし | エラー: java.net.ConnectException: Connection refused'],
    // 200 でも検証（業務結果コード）の失敗: レスポンスメッセージに OK、エラーに検証失敗と応答本文
    [http(ok: false, code: '200', message: 'OK', body: '{"id":"Z"}', assertions: [new MockAssertion(failure: true, failureMessage: 'Value expected to be 0, but found 9')],
          responseData: '{"resultCode":9}'),
     ' | NG | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: id=Z | リクエストヘッダ: なし | エラー: Value expected to be 0, but found 9 ／ 応答: {"resultCode":9}'],
    // 置換されていない変数（データファイルの 1 行目に無い変数名）
    [http(body: '{"id":"' + DS + 'API01_id}"}'),
     ' | OK | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: id=' + DS + 'API01_id} | リクエストヘッダ: なし | 注意: 置換されていない変数（' +
     DS + '…}）または <EOF> を送信しています（データファイルの 1 行目の変数名・空行を確認してください）'],
    // 長い値は 300 文字まで
    [http(body: '{"big":"' + ('x' * 400) + '"}'),
     ' | OK | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: big=' + ('x' * 300) + '…（全 400 文字） | リクエストヘッダ: なし'],
    // パラメータが無い・名前に使えない文字（空白・記号）は _（データファイルの列名と同じ）
    [http(method: 'GET', url: 'https://api.example.test/v1/ping'),
     ' | OK | API01_IN_計測_テスト | GET https://api.example.test/v1/ping | ステータス: 200 | レスポンスメッセージ: OK | リクエストボディ: なし | リクエストヘッダ: なし'],
    [http(body: '{"first name":"A","a-b":"B","日本語":"C"}'),
     ' | OK | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: first_name=A, a_b=B, 日本語=C | リクエストヘッダ: なし'],
    // 空のレスポンスメッセージ・長いヘッダ・ヘッダ内の未置換変数 / <EOF>
    [http(message: '', requestHeaders: 'X-Long: ' + ('h' * 310) + '\nUser-ID: ' + DS + 'API01_HEADER_User_ID}\n'),
     ' | OK | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: なし | ' +
     'リクエストボディ: なし | リクエストヘッダ: X-Long: ' + ('h' * 292) + '…（全 318 文字）, User-ID: ' + DS + 'API01_HEADER_User_ID} | ' +
     '注意: 置換されていない変数（' + DS + '…}）または <EOF> を送信しています（データファイルの 1 行目の変数名・空行を確認してください）'],
    // ヘッダのみ <EOF> を送った場合
    [http(requestHeaders: 'User-ID: <EOF>\n'),
     ' | OK | API01_IN_計測_テスト | POST https://api.example.test/v1/check | ステータス: 200 | レスポンスメッセージ: OK | ' +
     'リクエストボディ: なし | リクエストヘッダ: User-ID: <EOF> | ' +
     '注意: 置換されていない変数（' + DS + '…}）または <EOF> を送信しています（データファイルの 1 行目の変数名・空行を確認してください）'],
]
def log = env.MockLog.newInstance()
cases.each { c -> runD(vars, props, c[0], log) }
assert props.get('PERF_DEBUG') instanceof Map
File f = new File(base, 'res/debug_requests_DBG.txt')
assert f.isFile()
assert log.lines.any { it.contains('PERF デバッグログ: ') && it.contains('debug_requests_DBG.txt') }
// テストの終了時（Z01）: 合計件数を書いて閉じる（集計データが無い場合も閉じる）。以後のリクエストは書かない
env.run(zName, [vars: vars, props: props, log: log])
assert props.get('PERF_DEBUG') == Boolean.FALSE
runD(vars, props, http([:]), log)
def got = read(f)
assert got[0], 'BOM（Windows のメモ帳・PowerShell でも文字化けしないように）'
assert got[1].size() == 4
assert got[1][0].startsWith('# デバッグログ（1 リクエスト 1 行。応答を受け取った順に追記）  RUN_ID: DBG  作成: ')
assert got[1][1].startsWith('# 形式: 送信時刻 | 結果（OK / NG） | HTTP リクエストの名前 | メソッド URL | ステータス: HTTP ステータスコード | レスポンスメッセージ: 応答メッセージ | リクエストボディ: 項目名=値')
assert got[1][2].startsWith('# リクエストボディは URL のクエリとリクエストボディの値')
int ngN = cases.count { !it[0].isSuccessful() }
assert ngN == 3
assert got[1][3] ==~ ('# 終了: [0-9]{4}-[0-9]{2}-[0-9]{2} [0-9]{2}:[0-9]{2}:[0-9]{2}  合計 ' + cases.size() + ' 件（OK ' + (cases.size() - ngN) +
                      ' 件 ／ NG ' + ngN + ' 件）')
assert got[3][-1] == got[1][3], '合計の行は最後'
assert got[2].size() == cases.size()
cases.eachWithIndex { c, i -> assert got[2][i] == ts + c[1] }
// マスクする前の秘密の値は、デバッグログ・JMeter のログのどこにも書かない
def secrets = ['secret-value', 'cookie-secret', 'user1', 'pass-word', 'cHJveHk6eHg=', 'key-1', 'key-2', 'key-3', 'sc-1', 'tok-1', 'cs-1', 'pw-1',
               'ai-1', 'ak-1']
String whole = f.getText('UTF-8')
secrets.each { s -> assert !whole.contains(s) : s }
assert !log.lines.any { String l -> secrets.any { l.contains(it) } }
println 'DEBUG MODE OK'

// ---- 3) DEBUG_LOG にファイルのパス（~/ = JMX のフォルダ）・プロパティだけの指定・既にあるファイルへの追記
def vt = env.resolve([DEBUG_LOG: '~/sub/dbg.txt', RESULT_DIR: '~/res3', RUN_ID: 'T'])
def pt = new Properties()
runD(vt, pt, http(body: '{"n":1}'))
env.run(zName, [vars: vt, props: pt, log: env.MockLog.newInstance()])
def vp = env.resolve([RESULT_DIR: '~/res3', RUN_ID: 'T2'])
def pp = new Properties()
pp.setProperty('DEBUG_LOG', new File(base, 'sub/dbg.txt').getPath())                 // 共通変数が空の場合はプロパティを使う
runD(vp, pp, http(body: '{"n":2}'))
env.run(zName, [vars: vp, props: pp, log: env.MockLog.newInstance()])
def got3 = read(new File(base, 'sub/dbg.txt'))
assert got3[0] && got3[1].count { it.startsWith('# デバッグログ') } == 1, '既にあるファイルには説明の行を書かずに追記する'
assert got3[2].collect { it.substring(it.indexOf('ステータス: ')) } == [
    'ステータス: 200 | レスポンスメッセージ: OK | リクエストボディ: n=1 | リクエストヘッダ: なし',
    'ステータス: 200 | レスポンスメッセージ: OK | リクエストボディ: n=2 | リクエストヘッダ: なし'
]
assert got3[1].count { it.startsWith('# 終了: ') } == 2
assert !new File(base, 'res3').exists()
// 書き込めない場所: 警告して、以後は何もしない（テストは止めない）
new File(base, 'blocker').text = 'x'
def vb = env.resolve([DEBUG_LOG: new File(base, 'blocker/x.txt').getPath(), RESULT_DIR: '~/res4', RUN_ID: 'B'])
def pb = new Properties()
def lb = env.MockLog.newInstance()
runD(vb, pb, http([:]), lb)
assert pb.get('PERF_DEBUG') == Boolean.FALSE
assert lb.lines.any { it.startsWith('WARN PERF デバッグログを作成できないため、出力しません') }
println 'DEBUG LOG OK'
