// perf 構成の JMX の C02（実行中の状況表示）を、モックの JMeter 環境で確かめる（test_perf_scripts.py）。
//   コンソールへの表示（[監視] の行）と jmeter.log の「PERF 監視」の行を、経過時間をずらして（区間の時刻表と T0 を前にずらす）確かめる:
//   試験の開始 → Ramp-Up の途中の API 別の Active スレッド数・起動待ち → 全スレッドの起動（●）→ 予定の時刻（■）→ 定常状態への移行（★）
//   → 評価区間の開始（◆）→ 定常期間の推移（API 別の Active スレッド数・合計・動作中の API の数の直近 6 回分。Ramp-Up の間は表示しない）
//   → 予定より早いスレッドの終了（[警告]）と、送信間隔が長いための終了（* = 正常）→ 全区間の終わり（■）。
//   連続実行モード（M00）・送信対象の絞り込み（送信しない API）・MONITOR_SEC=0・MONITOR_SEC の入力誤り・表示の失敗が負荷の制御に影響しないこと・
//   表示する文字が Windows のコンソール（MS932）で表せることも確かめる。
//   args[2]: stb4（input/stb4 の記入例）。成功すると最後に「MONITOR HARNESS OK」を出力する。
import java.nio.charset.Charset

def mode = args.length > 2 ? args[2] : 'stb4'
def setupName = 'S01_負荷パターン計算・スレッド数算出'
def ctrlName = 'C01_負荷倍率・ステージ更新'
def monName = env.scripts.keySet().find { it.startsWith('C02_') }
assert monName != null : 'C02 の要素がありません: ' + env.scripts.keySet()

// ---- コンソール（System.out）への出力を集める
def realOut = System.out
def buf = new ByteArrayOutputStream()
def allOut = new StringBuilder()
def capture = { Closure body ->
    buf.reset()
    System.setOut(new PrintStream(buf, true, 'UTF-8'))
    try { body() } finally { System.setOut(realOut) }
    String text = buf.toString('UTF-8')
    realOut.print(text)
    allOut << text
    text
}

def runSetup = { Map ov ->
    def vars = env.resolve(ov)
    def props = new Properties()
    def log = env.MockLog.newInstance()
    def ctx = env.MockCtx.newInstance()
    env.run(setupName, [vars: vars, props: props, log: log, ctx: ctx])
    [vars: vars, props: props, log: log, ctx: ctx]
}

// ---- 1) 入力の確認（MONITOR_SEC は 0 以上の数値）
def bad = runSetup([PATTERN: 'P1', MONITOR_SEC: '-1', RESULT_DIR: '~/res', RUN_ID: 'mon'])
assert bad.ctx.engine.stopped && bad.log.lines.any { it.contains('PERF [入力エラー] MONITOR_SEC=-1 は0以上を指定してください') }
bad = runSetup([PATTERN: 'P1', MONITOR_SEC: 'abc', RESULT_DIR: '~/res', RUN_ID: 'mon'])
assert bad.ctx.engine.stopped && bad.log.lines.any { it.contains('PERF [入力エラー] MONITOR_SEC=abc は数値ではありません') }
def ok0 = runSetup([PATTERN: 'P1', RESULT_DIR: '~/res', RUN_ID: 'mon'])
assert !ok0.ctx.engine.stopped && ok0.props.getProperty('PERF_MON_SEC') == '30' && ok0.props.getProperty('PERF_STEADY_SUMMARY_ONLY') == 'false'
bad = runSetup([PATTERN: 'P1', STEADY_SUMMARY_ONLY: 'maybe', RESULT_DIR: '~/res', RUN_ID: 'mon'])
assert bad.ctx.engine.stopped && bad.log.lines.any { it.contains('PERF [入力エラー] STEADY_SUMMARY_ONLY=maybe は true / false のいずれかを指定してください') }
['true', 'TRUE', '1', 'yes', 'on'].each { v ->
    def okT = runSetup([PATTERN: 'P1', STEADY_SUMMARY_ONLY: v, RESULT_DIR: '~/res', RUN_ID: 'mon'])
    assert !okT.ctx.engine.stopped && okT.props.getProperty('PERF_STEADY_SUMMARY_ONLY') == 'true' : v
}
['', 'false', 'FALSE', '0', 'no', 'off'].each { v ->
    def okF = runSetup([PATTERN: 'P1', STEADY_SUMMARY_ONLY: v, RESULT_DIR: '~/res', RUN_ID: 'mon'])
    assert !okF.ctx.engine.stopped && okF.props.getProperty('PERF_STEADY_SUMMARY_ONLY') == 'false' : v
}
println 'MONITOR INPUT OK'

// ---- 2) 通しの表示（P1・Ramp-Up 60 秒・定常 120 秒（安定待ち 30 秒）・10 秒ごとの表示）
def r = runSetup([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '120', SETTLE_SEC: '30', MONITOR_SEC: '10', RESULT_DIR: '~/res', RUN_ID: 'mon'])
def props = r.props, vars = r.vars, log = r.log, ctx = r.ctx
assert props.getProperty('PERF_MON_SEC') == '10'
def apis = props.get('PERF_APIS')
def sending = apis.findAll { (it.rate as double) > 0d }
// API ごとのスレッドグループ（名前は TG_<番号>_…）と、制御用のスレッドグループ（集計の対象外）
def tgs = [:]
apis.each { a -> tgs[a.id] = env.MockThreadGroup.newInstance(name: 'TG_' + a.id + '_' + a.cat + '_x', plan: a.threads as int) }
ctx.engine.groups = [env.MockThreadGroup.newInstance(name: 'C00_負荷倍率コントローラ', plan: 1, active: 1)] + tgs.values()
def setTg = { String id, int active, int wait -> tgs[id].active = active; tgs[id].wait = wait }
sending.each { a -> setTg(a.id, 1, (a.threads as int) - 1) }
env.run(ctrlName, [vars: vars, props: props, log: log])          // T0 と区間の時刻表を確定する
long t0 = props.get('PERF_T0') as long
def abs0 = props.get('PERF_SCHED_ABS')
// 経過 sec 秒の時点として C02 を実行する（区間の時刻表と T0 を、T0 からの実際の経過時間の分を差し引いて前にずらす）
def at = { double sec, Closure prepare = null ->
    long shift = (long) (sec * 1000) - (System.currentTimeMillis() - t0)
    props.put('PERF_SCHED_ABS', abs0.collect { m -> def x = new LinkedHashMap(m); x.sa = (m.sa as long) - shift; x.ea = (m.ea as long) - shift; x })
    props.put('PERF_T0', Long.valueOf(t0 - shift))
    if (prepare) prepare()
    capture { env.run(monName, [vars: vars, props: props, log: log, ctx: ctx]) }
}
// 送信件数（L01 の集計と同じ形: API_ID|ステージ|区間 → [件数・エラー・応答時間の合計…]）を加える
def agg = props.get('PERF_AGG')
def addSamples = { String id, long n, long errs, long msEach, Map target = agg, String phase = 'RAMP' ->
    String key = id + '|1|' + phase
    Object[] cell = (Object[]) target.get(key)
    if (cell == null) { cell = [new long[8], new long[15001], id] as Object[]; target.put(key, cell) }
    long[] st = (long[]) cell[0]
    st[0] += n; st[1] += errs; st[2] += n * msEach
}
def total = { -> agg.values().sum { ((long[]) ((Object[]) it)[0])[0] } ?: 0L }
double target = sending.sum { (it.rate as double) / 3600d }
def mon = { -> props.get('PERF_MON') }
// 直近 30 秒の送信量を、目標の pct% にする（30 秒前の記録を置く）
def rateAt = { double pct -> def m = mon(); m.ring.clear(); m.ring.addLast([System.currentTimeMillis() - 30000L, total() - Math.round(target * 30d * pct / 100d)] as long[]) }
// 定常期間の推移の表（最後に表示した表）の行: 見出しの 2 行の後の、API ごとの行・合計の行・動作中の API の行
def trendRows = { String text ->
    def ls = text.readLines()
    int h = ls.findLastIndexOf { it.startsWith('  --- 定常期間の推移（') }
    (h < 0) ? [] : ls.drop(h + 2).takeWhile { it.startsWith('  ') && !it.startsWith('  ---') }
}
// API（または 合計）の行の Active の推移（右端が今回。回数 n = (項目の数 - 先頭 2 つ - 使用率・状態) ÷ 3）と、状態（API の行の最後の項目）
def trendAct = { String row ->
    def t = row.trim().split(/\s+/) as List
    int n = row.trim().startsWith('合計 ') ? (int) ((t.size() - 3) / 3) : (int) ((t.size() - 4) / 3)
    t.subList(2, 2 + n)
}
// 動作中の API の行の、回ごとの API の数（右端が今回）
def trendRun = { String text ->
    def m = (trendRows(text).find { it.startsWith('  動作中の API ') } =~ /^  動作中の API((?:\s+[-\d]+)+)\s+（/)
    m.find() ? (m.group(1).trim().split(/\s+/) as List) : null
}

// 2-1) 試験の開始（▲）: ステージごとの Ramp-Up と定常状態の予定・表示の間隔
def out = at(1)
assert out.contains('[監視] ') && out.contains('▲ 試験を開始しました（基準時刻 T0 = ')
assert out.contains('Ramp-Up で ' + sending.sum { it.threads as int } + ' スレッドを順に起動し、')
assert out.contains('ステージ1  Ramp-Up 0:00:00～0:01:00 → 定常状態 0:01:00～0:03:00（')
assert out.contains('10 秒ごと（MONITOR_SEC）に、API 別の Active スレッド数（動作中）・起動待ち・終了・送信量を表示します')
assert log.lines.any { it.startsWith('INFO PERF 監視 ▲ 試験を開始しました') }

// 2-2) Ramp-Up の途中（経過 30 秒）: 定期の表示。API 別の Active / 計画 / 起動待ち / 終了・状態・送信量と目標・動作中の API の数
sending.each { a -> int p = a.threads as int; setTg(a.id, (int) Math.ceil(p / 2d), p - (int) Math.ceil(p / 2d)); addSamples(a.id as String, Math.round((a.rate as double) / 3600d * 10d * 0.5d), 0, 25) }
out = at(30, { mon().next = 0L; mon().snapT = System.currentTimeMillis() - 10000L })
assert out.contains('ステージ1 RAMP: Ramp-Up 中 50%。定常状態の予定 ')
assert out.contains('  API    区分  グループ  Active /  計画  起動待ち   終了  状態')
assert out.contains('動作中の API ' + sending.size() + ' / ' + sending.size())
def a1 = sending[0]
int p1 = a1.threads as int
assert out.readLines().any { it.startsWith('  ' + a1.id + '  ') && it.contains(String.format('%6d / %5d  %8d  %5d  起動中', (int) Math.ceil(p1 / 2d), p1, p1 - (int) Math.ceil(p1 / 2d), 0)) }
assert log.lines.any { it.startsWith('INFO 監視 ') && it.contains('経過 0:00:30') && !it.split('\n')[0].contains('PERF') }
assert !out.contains('定常期間の推移')                              // Ramp-Up の間は、定常期間の推移を表示しない
mon().next = Long.MAX_VALUE                                         // 以降の定期の表示は、明示した時だけ（実際の時刻で表示しない）

// 2-3) 全スレッドの起動（●。経過 59 秒）
sending.each { a -> setTg(a.id, a.threads as int, 0) }
out = at(59)
assert out.contains('● 全スレッドが起動しました（Ramp-Up 完了）: 起動 ' + sending.sum { it.threads as int } + ' / ' + sending.sum { it.threads as int } + ' スレッド')

// 2-4) 予定の時刻（経過 61 秒。安定待ちの区間に入った）: 送信量が目標の 70% のため、定常状態を待つ（■）
out = at(61, { rateAt(70) })
assert out.contains('■ ステージ1 の Ramp-Up の予定の時間が終わり、定常の区間に入りました。定常状態になるのを待っています（')
assert out.contains('目標の ±5% の外')
assert !out.contains('★')

// 2-5) 送信量が目標どおり（99%）になった（経過 75 秒）: 定常状態に移行（★）
out = at(75, { rateAt(99) })
assert out.contains('★ 定常状態に移行しました（ステージ1・負荷倍率 計測 1.000・背景 1.000。経過 0:01:15')
assert out.contains('目標の ±5% 以内')
assert out.contains('安定待ち（SETTLE）～') && out.contains('→ 評価区間（EVAL）')
assert log.lines.any { it.startsWith('INFO PERF 監視 ★ 定常状態に移行しました（ステージ1') }
assert out.readLines().count { it.startsWith('[監視] ') && it.contains('★ 定常状態に移行しました') } == 1
out = at(80, { rateAt(99) })
assert !out.contains('★')                                         // 1 つのステージで 1 回だけ

// 2-6) 評価区間の開始（◆。経過 91 秒。定常状態を確認済みのため [注意] は出さない）
out = at(91, { rateAt(100) })
assert out.contains('◆ ステージ1 の評価区間（EVAL）を開始しました: ')
assert !out.contains('[注意]')

// 2-6b) 定常期間の推移（定期の表示に加える表）: API 別の Active スレッド数・達成率・平均応答時間の直近 6 回分と使用率・状態、合計と
//       動作中の API の数（Active が 1 以上の API）。定常期間に入ってからの値を、表示のたびに 1 回分ずつ加える（左が古く、右端が今回）
int planSum = sending.sum { it.threads as int }
// 経過 sec 秒に定期の表示をする（send = 前回から 10 秒分の送信を目標どおりに加える）。その後の定期の表示は、明示した時だけ
def show = { double sec, boolean send ->
    def o = at(sec, {
        if (send) sending.each { a -> addSamples(a.id as String, Math.round((a.rate as double) / 3600d * 10d), 0, 25) }
        mon().next = 0L
        mon().snapT = System.currentTimeMillis() - 10000L
    })
    mon().next = Long.MAX_VALUE
    o
}
out = show(92, true)
assert out.contains('  --- 定常期間の推移（10 秒ごとの直近 6 回。左が古く、右端が今回 ／ Active = スレッドグループの動作中のスレッド数（summary の行の Active: と同じ数え方）／ ' +
        '動作中の API = Active が 1 以上の API の数 ／ ')
assert out.contains('  API     計画   Active の推移                    達成率の推移                     平均 ms の推移                      使用率  状態')
def rows1 = trendRows(out)
assert rows1.size() == sending.size() + 2 : rows1
def tr1 = rows1.find { it.startsWith('  ' + a1.id + '  ') }
assert trendAct(tr1) == [String.valueOf(p1)] && tr1.endsWith('  動作中') && tr1.contains(' 100% ') : tr1   // 定常期間に入って最初の表示は 1 回分
assert trendAct(rows1.find { it.startsWith('  合計 ') }) == [String.valueOf(planSum)]
assert trendRun(out) == [String.valueOf(sending.size())]
assert rows1[-1].endsWith('（送信する API ' + sending.size() + ' 件）')
// 2 回目: 1 回分ずつ増える（Active の推移・動作中の API の数）
out = show(93, true)
def tr2 = trendRows(out).find { it.startsWith('  ' + a1.id + '  ') }
assert trendAct(tr2) == [String.valueOf(p1), String.valueOf(p1)] : tr2
assert trendRun(out) == [String.valueOf(sending.size())] * 2
// 応答が無い API（スレッドは動作中だが、今回の目標の件数が 3 件以上なのに件数が 0）は「動作中・送信なし」
out = show(94, false)
def big = sending.max { it.rate as double }
assert trendRows(out).find { it.startsWith('  ' + big.id + '  ') }.endsWith('  動作中・送信なし')
assert trendRun(out) == [String.valueOf(sending.size())] * 3              // スレッドは動作中のため、動作中の API の数は変わらない

// 2-7) 予定より早いスレッドの終了（[警告]）: 送信間隔が残りの時間より短いのに終了した（3 秒以上続いた場合に 1 回だけ）
def fast = sending.findAll { it.cat == '背景' }.max { (it.rate as double) / (it.threads as int) }
int pf = fast.threads as int
setTg(fast.id as String, pf - 1, 0)
out = at(100)
assert !out.contains('[警告]')
out = at(101, { mon().drop[fast.id as String] = System.currentTimeMillis() - 4000L })
assert out.contains('[警告] ' + fast.id + ' のスレッドが予定より早く終了しました（Active ' + (pf - 1) + ' / ' + pf + '・終了 1）')
assert log.lines.any { it.startsWith('WARN PERF 監視 [警告] ' + fast.id) }
out = at(102, { mon().drop[fast.id as String] = System.currentTimeMillis() - 8000L })
assert !out.contains('[警告]')                                     // 同じスレッドグループは 1 回だけ
setTg(fast.id as String, pf, 0)

// 2-8) 送信間隔が残りの時間より長いスレッドの終了（正常。終了に * と理由）: 送信量の少ない API（経過 150 秒・残り 30 秒）
def slow = sending.findAll { it.cat == '背景' }.min { (it.rate as double) / (it.threads as int) }
int ps = slow.threads as int
setTg(slow.id as String, 0, 0)
out = at(150, { mon().next = 0L; mon().snapT = System.currentTimeMillis() - 10000L; mon().drop[slow.id as String] = System.currentTimeMillis() - 9000L })
assert out.readLines().any { it.startsWith('  ' + slow.id + '  ') && it.contains(String.format('%6d / %5d  %8d  %5s  終了', 0, ps, 0, ps + '*')) }
assert out.contains('* 1 スレッドの送信間隔が残りの時間より長いため、送信の後に終了したスレッド（JMeter の仕様。')
assert out.contains('（終了: ' + slow.id)
assert !out.contains('[警告]')
// 定常期間の推移: その API の Active が 0 になり（状態 = 終了*）、合計と動作中の API の数が減ったことが、前の回と並べて分かる
def rowsE = trendRows(out)
def trS = rowsE.find { it.startsWith('  ' + slow.id + '  ') }
assert trendAct(trS) == [String.valueOf(ps)] * 3 + ['0'] && trS.endsWith('  終了*') : trS
assert trendAct(rowsE.find { it.startsWith('  合計 ') }) == [String.valueOf(planSum)] * 3 + [String.valueOf(planSum - ps)]
assert trendRun(out) == [String.valueOf(sending.size())] * 3 + [String.valueOf(sending.size() - 1)]
assert rowsE[-1].endsWith('（送信する API ' + sending.size() + ' 件。Active が 0 の API: ' + slow.id + '）')

// 2-9) 全区間の終わり（■。このスレッドの終了の直前）。定期の表示は出さない
out = at(179, { ctx.thread.endTime = System.currentTimeMillis() + 800L; mon().next = 0L })
assert out.contains('■ 予定の全区間（0:03:00）が終わります。')
assert !out.contains('区分  グループ')
out = at(179.5)
assert !out.contains('■ 予定の全区間')                             // 1 回だけ

// 2-10) コンソールに表示する文字（[監視] の行）は Windows のコンソール（MS932）でも表せる
def shown = allOut.toString().readLines().findAll { it.contains('監視') || it.startsWith('  ') || it.startsWith('=====') }
assert shown.size() > 30
shown.each { line -> assert Charset.forName('MS932').newEncoder().canEncode(line) : 'MS932 で表せない文字: ' + line }
println 'MONITOR TIMELINE OK'

// ---- 3) 連続実行モード（M00）と送信対象の絞り込み（送信しない API）
def rc = runSetup([PATTERN: 'P1', MEAS_MODE: 'chain', SEND_ONLY: 'IN', RAMPUP_SEC: '60', HOLD_SEC: '120', SETTLE_SEC: '30', MONITOR_SEC: '10',
                   RESULT_DIR: '~/res', RUN_ID: 'mon2'])
def pc = rc.props
int th00 = pc.getProperty('PERF_TH_M00') as int
assert th00 > 0
def apis2 = pc.get('PERF_APIS')
rc.ctx.engine.groups = apis2.collect { a -> env.MockThreadGroup.newInstance(name: 'TG_' + a.id + '_' + a.cat + '_x', plan: a.threads as int, active: a.threads as int) } +
        [env.MockThreadGroup.newInstance(name: 'TG_M00_計測_連続実行モード[IN]', plan: th00, active: th00)]
env.run(ctrlName, [vars: rc.vars, props: pc, log: rc.log])
capture { env.run(monName, [vars: rc.vars, props: pc, log: rc.log, ctx: rc.ctx]) }
pc.get('PERF_MON').next = 0L
out = capture { env.run(monName, [vars: rc.vars, props: pc, log: rc.log, ctx: rc.ctx]) }
def m00 = apis2.findAll { it.thMode == 'M00で実行' }
assert m00.size() >= 2
m00.each { a -> assert out.readLines().any { it.startsWith('  ' + a.id + '  ') && it.contains(String.format('%6d / %5d', th00, th00)) && it.contains('動作中(M00)') } }
def outSel = apis2.findAll { it.thMode == '対象外' }
assert outSel && !out.contains('対象外')
outSel.each { a -> assert !out.contains(a.id as String) : '対象外 API が [監視] に出力されました: ' + a.id }
assert !out.contains('定常期間の推移')

// 個別 API 指定（API01 のみ / 背景負荷 B のみ）の [監視]: 対象 API と該当区分の負荷倍率のみ出力する
def rm1 = runSetup([PATTERN: 'P1', SEND_ONLY: 'API01', RAMPUP_SEC: '60', HOLD_SEC: '120', SETTLE_SEC: '30', MONITOR_SEC: '10',
                    RESULT_DIR: '~/res', RUN_ID: 'mon_api01'])
def apisM1 = rm1.props.get('PERF_APIS')
rm1.ctx.engine.groups = apisM1.findAll { it.sel }.collect { a -> env.MockThreadGroup.newInstance(name: 'TG_' + a.id + '_' + a.cat + '_x', plan: a.threads as int, active: a.threads as int) }
env.run(ctrlName, [vars: rm1.vars, props: rm1.props, log: rm1.log])
def outM1Start = capture { env.run(monName, [vars: rm1.vars, props: rm1.props, log: rm1.log, ctx: rm1.ctx]) }
assert outM1Start.contains('送信対象  SEND_ONLY=API01（対象 1 件: API01）')
assert !outM1Start.contains('API02') && !outM1Start.contains('API03')
rm1.props.get('PERF_MON').next = 0L
def outM1Tick = capture { env.run(monName, [vars: rm1.vars, props: rm1.props, log: rm1.log, ctx: rm1.ctx]) }
assert outM1Tick.contains('負荷倍率 計測 ') && !outM1Tick.contains('背景 ')
assert outM1Tick.readLines().any { it.startsWith('  API01  ') }
assert !outM1Tick.contains('API02') && !outM1Tick.contains('API03') && !outM1Tick.contains('対象外')

def rb1 = runSetup([PATTERN: 'P1', SEND_ONLY: 'B', RAMPUP_SEC: '60', HOLD_SEC: '120', SETTLE_SEC: '30', MONITOR_SEC: '10',
                    RESULT_DIR: '~/res', RUN_ID: 'mon_bg'])
def apisB1 = rb1.props.get('PERF_APIS')
rb1.ctx.engine.groups = apisB1.findAll { it.sel }.collect { a -> env.MockThreadGroup.newInstance(name: 'TG_' + a.id + '_' + a.cat + '_x', plan: a.threads as int, active: a.threads as int) }
env.run(ctrlName, [vars: rb1.vars, props: rb1.props, log: rb1.log])
def outB1Start = capture { env.run(monName, [vars: rb1.vars, props: rb1.props, log: rb1.log, ctx: rb1.ctx]) }
assert outB1Start.contains('送信対象  SEND_ONLY=B（対象 8 件:')
assert !outB1Start.contains('API01') && !outB1Start.contains('API02')
rb1.props.get('PERF_MON').next = 0L
def outB1Tick = capture { env.run(monName, [vars: rb1.vars, props: rb1.props, log: rb1.log, ctx: rb1.ctx]) }
assert outB1Tick.contains('負荷倍率 背景 ') && !outB1Tick.contains('負荷倍率 計測 ')
assert outB1Tick.readLines().any { it.startsWith('  API03  ') }
assert !outB1Tick.contains('API01') && !outB1Tick.contains('API02') && !outB1Tick.contains('対象外')
// 評価区間の 1 秒後の時点にする（区間の時刻表と T0 を前にずらす）。次の C02 で定期の表示をする
def toEval = { Properties p ->
    def absC = p.get('PERF_SCHED_ABS')
    long sh = (absC.find { it.ph == 'EVAL' }.sa as long) + 1000L - System.currentTimeMillis()
    p.put('PERF_SCHED_ABS', absC.collect { m -> def x = new LinkedHashMap(m); x.sa = (m.sa as long) - sh; x.ea = (m.ea as long) - sh; x })
    p.put('PERF_T0', Long.valueOf((p.get('PERF_T0') as long) - sh))
    p.get('PERF_MON').next = 0L
}
// 定常期間の推移: 連続実行モードの API は M00 のスレッド数（状態に (M00)）。合計は M00 のスレッドグループを 1 回だけ数える
toEval(pc)
// 連続実行モードでも応答がある場合の表示を検証するため、集計に各 API のサンプルを入れる。
m00.each { a -> addSamples(a.id as String, 1L, 0L, 25L, pc.get('PERF_AGG') as Map, 'EVAL') }
out = capture { env.run(monName, [vars: rc.vars, props: pc, log: rc.log, ctx: rc.ctx]) }
def rowsC = trendRows(out)
m00.each { a -> def row = rowsC.find { it.startsWith('  ' + a.id + '  ') }; assert row != null && trendAct(row) == [String.valueOf(th00)] && row.endsWith('  動作中(M00)') : row }
def send2 = apis2.findAll { (it.rate as double) > 0d }
int planC = (send2.findAll { it.thMode != 'M00で実行' }.sum { it.threads as int } ?: 0) + th00
assert trendAct(rowsC.find { it.startsWith('  合計 ') }) == [String.valueOf(planC)]
assert trendRun(out) == [String.valueOf(send2.size())] && rowsC.size() == send2.size() + 2
println 'MONITOR CHAIN OK'

// ---- 4) MONITOR_SEC=0: 定期の表示はしない（出来事は表示する）
def rz = runSetup([PATTERN: 'P1', MONITOR_SEC: '0', RESULT_DIR: '~/res', RUN_ID: 'mon3'])
env.run(ctrlName, [vars: rz.vars, props: rz.props, log: rz.log])
out = capture { env.run(monName, [vars: rz.vars, props: rz.props, log: rz.log, ctx: rz.ctx]) }
assert out.contains('API 別の定期の表示はしません（MONITOR_SEC=0）')
rz.props.get('PERF_MON').next = 0L
out = capture { env.run(monName, [vars: rz.vars, props: rz.props, log: rz.log, ctx: rz.ctx]) }
assert !out.contains('区分  グループ')
println 'MONITOR OFF OK'

// ---- 5) 表示に失敗しても、負荷の制御（C01）は続き、警告は 1 回だけ。スレッドグループを読み取れない場合は - と表示する
def rf = runSetup([PATTERN: 'P1', MONITOR_SEC: '10', RESULT_DIR: '~/res', RUN_ID: 'mon4'])
env.run(ctrlName, [vars: rf.vars, props: rf.props, log: rf.log])
rf.props.get('PERF_AGG').put('API01|1|RAMP', 'broken')
2.times { capture { env.run(monName, [vars: rf.vars, props: rf.props, log: rf.log, ctx: rf.ctx]) } }
assert rf.log.lines.count { it.contains('PERF C02: 実行中の状況表示に失敗しました（負荷の制御は続けます）') } == 1
env.run(ctrlName, [vars: rf.vars, props: rf.props, log: rf.log])
assert rf.props.getProperty('PERF_FACTOR_M') != null
rf.props.get('PERF_AGG').remove('API01|1|RAMP')
rf.props.remove('PERF_MON')
rf.props.remove('PERF_MON_ERR')
int failures = rf.log.lines.count { it.contains('PERF C02: 実行中の状況表示に失敗しました') }
out = capture { env.run(monName, [vars: rf.vars, props: rf.props, log: rf.log]) }      // ctx なし = スレッドグループを読み取れない
rf.props.get('PERF_MON').next = 0L
out = capture { env.run(monName, [vars: rf.vars, props: rf.props, log: rf.log]) }
assert out.contains('スレッド数は読み取れません') && out.readLines().any { it.startsWith('  API01  ') && it.contains('不明') }
// 定常期間の推移も、スレッド数を読み取れない場合は - と「不明」（表示を続ける）
toEval(rf.props)
out = capture { env.run(monName, [vars: rf.vars, props: rf.props, log: rf.log]) }
def rowsF = trendRows(out)
assert trendAct(rowsF.find { it.startsWith('  API01  ') }) == ['-'] && rowsF.find { it.startsWith('  API01  ') }.endsWith('  不明')
assert trendAct(rowsF.find { it.startsWith('  合計 ') }) == ['-'] && trendRun(out) == ['-']
assert rf.log.lines.count { it.contains('PERF C02: 実行中の状況表示に失敗しました') } == failures
println 'MONITOR ISOLATION OK'

// ---- 6) STEADY_SUMMARY_ONLY=true: 定常状態移行後は JMeter CLI 標準のサマリー表示のみ（[監視] の拡張表示・途中イベントをコンソール出力しない）
//   6-1) 正常移行（★ の後に静粛化 → 定期表示・◆・ステージ2 イベント・[警告] はコンソールに出ず jmeter.log には残る。■ 全区間終了はコンソールに表示）
def rq = runSetup([PATTERN: 'P3', LOAD_FACTORS: '1.0,1.25', RAMPUP_SEC: '60', HOLD_SEC: '120', STEP_RAMP_SEC: '30', SETTLE_SEC: '30',
                   MONITOR_SEC: '10', STEADY_SUMMARY_ONLY: 'true', RESULT_DIR: '~/res', RUN_ID: 'mon_sso'])
assert !rq.ctx.engine.stopped && rq.props.getProperty('PERF_STEADY_SUMMARY_ONLY') == 'true'
String planSso = new File(System.getProperty('jmx.basedir'), 'res/perf_plan_mon_sso.txt').getText('UTF-8')
assert planSso.contains('定常移行後の表示  : JMeter CLI 標準のサマリー表示のみ（STEADY_SUMMARY_ONLY=true')
def apisQ = rq.props.get('PERF_APIS')
def sendQ = apisQ.findAll { (it.rate as double) > 0d }
def tgsQ = [:]
apisQ.each { a -> tgsQ[a.id] = env.MockThreadGroup.newInstance(name: 'TG_' + a.id + '_' + a.cat + '_x', plan: a.threads as int) }
rq.ctx.engine.groups = [env.MockThreadGroup.newInstance(name: 'C00_負荷倍率コントローラ', plan: 1, active: 1)] + tgsQ.values()
sendQ.each { a -> tgsQ[a.id].active = 1; tgsQ[a.id].wait = (a.threads as int) - 1 }
env.run(ctrlName, [vars: rq.vars, props: rq.props, log: rq.log])
long t0Q = rq.props.get('PERF_T0') as long
def absQ0 = rq.props.get('PERF_SCHED_ABS')
def atQ = { double sec, Closure prep = null ->
    long sh = (long) (sec * 1000) - (System.currentTimeMillis() - t0Q)
    rq.props.put('PERF_SCHED_ABS', absQ0.collect { m -> def x = new LinkedHashMap(m); x.sa = (m.sa as long) - sh; x.ea = (m.ea as long) - sh; x })
    rq.props.put('PERF_T0', Long.valueOf(t0Q - sh))
    if (prep) prep()
    capture { env.run(monName, [vars: rq.vars, props: rq.props, log: rq.log, ctx: rq.ctx]) }
}
double tgtQ = sendQ.sum { (it.rate as double) / 3600d }
def rateQ = { double pct ->
    def m = rq.props.get('PERF_MON')
    m.ring.clear()
    m.ring.addLast([System.currentTimeMillis() - 30000L, -Math.round(tgtQ * 30d * pct / 100d)] as long[])
}
out = atQ(1)
assert out.contains('定常状態への移行後は JMeter CLI 標準のサマリー表示のみを行います（STEADY_SUMMARY_ONLY=true')
out = atQ(30, { rq.props.get('PERF_MON').next = 0L; rq.props.get('PERF_MON').snapT = System.currentTimeMillis() - 10000L })
assert out.contains('ステージ1 RAMP: Ramp-Up 中') && out.contains('区分  グループ')
rq.props.get('PERF_MON').next = Long.MAX_VALUE
sendQ.each { a -> tgsQ[a.id].active = a.threads as int; tgsQ[a.id].wait = 0 }
out = atQ(59)
assert out.contains('● 全スレッドが起動しました')
out = atQ(65, { rateQ(100) })
assert out.contains('★ 定常状態に移行しました（ステージ1') && out.contains('以降は JMeter CLI 標準のサマリー表示のみを行います（STEADY_SUMMARY_ONLY=true')
assert rq.props.get('PERF_MON').steadyQuiet == true
assert rq.log.lines.any { it.contains('STEADY_SUMMARY_ONLY_ACTIVE') }
// 定常移行後: ◆・定期表示・ステージ2 ▲・[警告] はコンソールに一切出力しないが、PERF 監視ログには記録する
// （モックの log.info/warn は System.out にも "INFO ..." / "WARN ..." を書くため、コンソール行だけを抽出して検証する）
def consoleOnly = { String s -> s.readLines().findAll { it && !it.startsWith('INFO ') && !it.startsWith('WARN ') && !it.startsWith('ERROR ') }.join('\n') }
out = atQ(91, { rateQ(100) })
assert consoleOnly(out).isEmpty() : '定常移行後の ◆ がコンソールに出力されました: ' + consoleOnly(out)
assert rq.log.lines.any { it.startsWith('INFO PERF 監視 ◆ ステージ1 の評価区間（EVAL）を開始しました') }
int monLogBefore = rq.log.lines.count { it.startsWith('INFO 監視 ') }
out = atQ(100, { rq.props.get('PERF_MON').next = 0L; rq.props.get('PERF_MON').snapT = System.currentTimeMillis() - 10000L })
assert consoleOnly(out).isEmpty() : '定常移行後の定期 [監視] がコンソールに出力されました: ' + consoleOnly(out)
assert rq.log.lines.count { it.startsWith('INFO 監視 ') } == monLogBefore
out = atQ(181)
assert consoleOnly(out).isEmpty() : '定常移行後のステージ2 ▲ がコンソールに出力されました: ' + consoleOnly(out)
assert rq.log.lines.any { it.startsWith('INFO PERF 監視 ▲ ステージ2 の段階間 Ramp-Up（TRANS）を開始しました') }
def fastQ = sendQ.findAll { it.cat == '背景' }.max { (it.rate as double) / (it.threads as int) }
tgsQ[fastQ.id].active = (fastQ.threads as int) - 1
atQ(185)
out = atQ(186, { rq.props.get('PERF_MON').drop[fastQ.id as String] = System.currentTimeMillis() - 4000L })
assert consoleOnly(out).isEmpty() : '定常移行後の [警告] がコンソールに出力されました: ' + consoleOnly(out)
assert rq.log.lines.any { it.startsWith('WARN PERF 監視 [警告] ' + fastQ.id) }
tgsQ[fastQ.id].active = fastQ.threads as int
// 全区間の終わり（■）はコンソールに表示する
out = atQ(329, { rq.ctx.thread.endTime = System.currentTimeMillis() + 800L; rq.props.get('PERF_MON').next = 0L })
assert consoleOnly(out).contains('■ 予定の全区間（')

//   6-2) フォールバックA: ★ 未確認のまま SETTLE → EVAL に入った場合も静粛化する
def rfa = runSetup([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '120', SETTLE_SEC: '30', MONITOR_SEC: '10',
                    STEADY_SUMMARY_ONLY: 'true', RESULT_DIR: '~/res', RUN_ID: 'mon_sso_fa'])
def apisFA = rfa.props.get('PERF_APIS')
def tgsFA = [:]
apisFA.each { a -> tgsFA[a.id] = env.MockThreadGroup.newInstance(name: 'TG_' + a.id + '_' + a.cat + '_x', plan: a.threads as int, active: 1, wait: Math.max(0, (a.threads as int) - 1)) }
rfa.ctx.engine.groups = tgsFA.values().toList()
env.run(ctrlName, [vars: rfa.vars, props: rfa.props, log: rfa.log])
long t0FA = rfa.props.get('PERF_T0') as long
def absFA0 = rfa.props.get('PERF_SCHED_ABS')
def atFA = { double sec, Closure prep = null ->
    long sh = (long) (sec * 1000) - (System.currentTimeMillis() - t0FA)
    rfa.props.put('PERF_SCHED_ABS', absFA0.collect { m -> def x = new LinkedHashMap(m); x.sa = (m.sa as long) - sh; x.ea = (m.ea as long) - sh; x })
    rfa.props.put('PERF_T0', Long.valueOf(t0FA - sh))
    if (prep) prep()
    capture { env.run(monName, [vars: rfa.vars, props: rfa.props, log: rfa.log, ctx: rfa.ctx]) }
}
atFA(1)
atFA(61)
out = atFA(91)
assert consoleOnly(out).contains('[注意]') && consoleOnly(out).contains('◆ ステージ1 の評価区間（EVAL）を開始しました') && consoleOnly(out).contains('以降は JMeter CLI 標準のサマリー表示のみを行います')
assert rfa.props.get('PERF_MON').steadyQuiet == true && rfa.log.lines.any { it.contains('STEADY_SUMMARY_ONLY_ACTIVE') }
out = atFA(105, { rfa.props.get('PERF_MON').next = 0L })
assert consoleOnly(out).isEmpty()

//   6-3) フォールバックB: SETTLE_SEC=0 で ★ 未確認のまま EVAL が継続した場合も静粛化する
def rfb = runSetup([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '120', SETTLE_SEC: '0', MONITOR_SEC: '10',
                    STEADY_SUMMARY_ONLY: 'true', RESULT_DIR: '~/res', RUN_ID: 'mon_sso_fb'])
def apisFB = rfb.props.get('PERF_APIS')
def tgsFB = [:]
apisFB.each { a -> tgsFB[a.id] = env.MockThreadGroup.newInstance(name: 'TG_' + a.id + '_' + a.cat + '_x', plan: a.threads as int, active: 1, wait: Math.max(0, (a.threads as int) - 1)) }
rfb.ctx.engine.groups = tgsFB.values().toList()
env.run(ctrlName, [vars: rfb.vars, props: rfb.props, log: rfb.log])
long t0FB = rfb.props.get('PERF_T0') as long
def absFB0 = rfb.props.get('PERF_SCHED_ABS')
def atFB = { double sec, Closure prep = null ->
    long sh = (long) (sec * 1000) - (System.currentTimeMillis() - t0FB)
    rfb.props.put('PERF_SCHED_ABS', absFB0.collect { m -> def x = new LinkedHashMap(m); x.sa = (m.sa as long) - sh; x.ea = (m.ea as long) - sh; x })
    rfb.props.put('PERF_T0', Long.valueOf(t0FB - sh))
    if (prep) prep()
    capture { env.run(monName, [vars: rfb.vars, props: rfb.props, log: rfb.log, ctx: rfb.ctx]) }
}
atFB(1)
atFB(61)
assert !rfb.props.get('PERF_MON').steadyQuiet
out = atFB(95, { rfb.props.get('PERF_MON').pend.at = System.currentTimeMillis() - 35000L })
assert consoleOnly(out).contains('定常状態（★）を未確認のまま評価区間（EVAL）が継続しているため') && rfb.props.get('PERF_MON').steadyQuiet == true
out = atFB(105, { rfb.props.get('PERF_MON').next = 0L })
assert consoleOnly(out).isEmpty()

// 新規追加分の出力もすべて MS932 で表せること
allOut.toString().readLines().each { line -> assert Charset.forName('MS932').newEncoder().canEncode(line) : 'MS932 で表せない文字: ' + line }
println 'MONITOR STEADY SUMMARY ONLY OK'
println 'MONITOR HARNESS OK (' + mode + ')'
