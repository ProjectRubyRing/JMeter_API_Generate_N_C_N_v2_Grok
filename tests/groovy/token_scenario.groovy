// アクセストークン読込（共通データ SPEC の scripts.access_token）を、モックの JMeter 環境で確かめる（test_perf_scripts.py）。
//   1) 読めたトークンは、ファイルが無い・空の間（トークンの更新でファイルを作り直す間）も使い続け（空の Authorization を送らない）、
//      次の API で読み直す。新しい内容を置くと、次の API から切り替わる。同じ状態の警告は 1 回だけ
//   2) 一度も読み込めていないファイルだけ空（これまでどおりの警告）
//   3) ファイル名の * ?: 一致するファイルが無い間は前回のファイルのトークンを使い、新しいファイルを置くと切り替わる
//   4) トークンのファイル（フォルダ + ファイル名）ごとに共有し、別のフォルダ（別のスレッドグループ）のトークンと混ざらない
//   システムプロパティ jmx.basedir: JMX のフォルダ（相対パスの基準）。成功すると最後に「TOKEN OK」を出力する。
def name = env.scripts.keySet().find { it.startsWith('[任意] アクセストークン読込') }
assert name != null : 'アクセストークン読込がありません: ' + env.scripts.keySet()
File base = new File(System.getProperty('jmx.basedir'))
def props = new Properties()
def log = env.MockLog.newInstance()
// API を 1 回呼び出す（パラメータ欄 = フォルダ|ファイル名 でアクセストークン読込を実行し、変数 ACCESS_TOKEN を返す）
def call = { String params ->
    def vars = env.MockVars.newInstance()
    env.run(name, [vars: vars, props: props, log: log, Parameters: params])
    vars.get('ACCESS_TOKEN')
}
def warns = { String part -> log.lines.count { it.startsWith('WARN [AccessToken] ') && it.contains(part) } }
String KEPT = '（前回のトークンを使い、次の API で読み直します）'

// ---- 1) 固定のファイル名: 削除・空の間は前回のトークン。新しい内容に切り替わる
File dirA = new File(base, 'tokA')
dirA.mkdirs()
File fa = new File(dirA, 'access_token.txt')
fa.setText('token-A1', 'UTF-8')
assert call('tokA|access_token.txt') == 'token-A1'
assert fa.delete()
assert call('tokA|access_token.txt') == 'token-A1'
assert call('tokA|access_token.txt') == 'token-A1'
assert warns('ファイルが見つかりません' + KEPT + ': ') == 1
fa.setText('', 'UTF-8')
assert call('tokA|access_token.txt') == 'token-A1'
assert call('tokA|access_token.txt') == 'token-A1'
assert warns('ファイルが空です' + KEPT + ': ') == 1
fa.setText('token-A2\n', 'UTF-8')
assert call('tokA|access_token.txt') == 'token-A2'
assert fa.delete()
assert call('tokA|access_token.txt') == 'token-A2'
assert warns('ファイルが見つかりません' + KEPT + ': ') == 2
fa.setText('token-A3', 'UTF-8')
assert call('tokA|access_token.txt') == 'token-A3'
println 'TOKEN KEEP OK'

// ---- 2) 一度も読み込めていないファイル: 空（警告は状態ごとに 1 回）。読めると切り替わる
File dirB = new File(base, 'tokB')
dirB.mkdirs()
File fb = new File(dirB, 'b.txt')
assert call('tokB|b.txt') == ''
assert call('tokB|b.txt') == ''
assert log.lines.count { it == 'WARN [AccessToken] ファイルが見つかりません: ' + fb.getAbsolutePath() } == 1
fb.setText('', 'UTF-8')
assert call('tokB|b.txt') == ''
assert log.lines.count { it == 'WARN [AccessToken] ファイルが空です: ' + fb.getAbsolutePath() } == 1
fb.setText('token-B1', 'UTF-8')
assert call('tokB|b.txt') == 'token-B1'
assert call('tokA|access_token.txt') == 'token-A3'
println 'TOKEN FIRST READ OK'

// ---- 3) ファイル名に * ?: 一致するファイルが無い間は前回のファイルのトークン。新しいファイルを置くと切り替わる
//      （フォルダの確認は 1 秒に 1 回。確認した時刻を戻して、次の API でフォルダを確認させる）
File dirC = new File(base, 'tokC')
dirC.mkdirs()
def rescan = { -> props.get('ACCESS_TOKEN_LATEST').values().each { it[0] = 0L } }
File c1 = new File(dirC, 'one.token')
c1.setText('token-C1', 'UTF-8')
assert call('tokC|*.token') == 'token-C1'
assert c1.delete()
rescan()
assert call('tokC|*.token') == 'token-C1'
assert call('tokC|*.token') == 'token-C1'
assert warns('ファイルが見つかりません' + KEPT + ': ') == 3
new File(dirC, 'two.token').setText('token-C2', 'UTF-8')
rescan()
assert call('tokC|*.token') == 'token-C2'
println 'TOKEN GLOB OK'

// ---- 4) トークンのファイルごとに共有: ほかのファイルのトークンと混ざらない（B を削除しても、B は B の前回のトークン）
assert fb.delete()
assert call('tokB|b.txt') == 'token-B1'
assert call('tokA|access_token.txt') == 'token-A3' && call('tokC|*.token') == 'token-C2'
assert !log.lines.any { it.startsWith('ERROR') }

// ---- 5) teardown_end は ACCESS_TOKEN_LATEST / CACHE に加え ACCESS_TOKEN_WARNED も解放する（GUI 再実行時に警告が抑止されない）
def tdName = env.scripts.keySet().find { it.startsWith('[任意] テスト終了処理') }
assert tdName != null : 'テスト終了処理がありません: ' + env.scripts.keySet()
assert props.get('ACCESS_TOKEN_WARNED') != null
def srStub = [setIgnore: { -> }]
env.run(tdName, [vars: env.MockVars.newInstance(), props: props, log: log, SampleResult: srStub])
assert props.get('ACCESS_TOKEN_LATEST') == null
assert props.get('ACCESS_TOKEN_CACHE') == null
assert props.get('ACCESS_TOKEN_WARNED') == null
println 'TOKEN OK'
