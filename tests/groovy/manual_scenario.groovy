// perf_manual 構成の JMX の S01 / C01 / C02 と、共通の T01 / L01 / Z01 を、モックの JMeter 環境で確かめる（test_perf_scripts.py）。
//   経過時間は、記録した時刻（T0・区間・状態・表示の予定など）を前にずらして進める。
//   1) 入力の確認（MONITOR_SEC・STARTUP_WAIT_SEC・READY_COUNT・READY_ERROR_PCT）と、計画（区間の上限・1 分値の配列・実行計画のファイル）
//   2) 通し: 立ち上げ（▲・Ramp-Up の途中の推移と判定・● 全スレッドの起動・■ Ramp-Up の時間の終わり）→ 立ち上がりの条件（◎）→
//      実行状況のファイル → 定常稼働の指示（steady_<RUN_ID>.flag。★・区間の確定・各スレッドの終了時刻・実行計画への追記）→
//      評価区間（定常期間の推移: API 別の Active スレッド数・合計・動作中の API の数の直近 6 回分）→
//      全区間の終わり（■）→ 集計 CSV（RAMP / SETTLE / EVAL の行）
//   3) Ramp-Up の途中の指示（Ramp-Up の終わりから評価区間）・P3 の段階増加（2 段目以降は段階間 Ramp-Up の後に自動）
//   4) 中止の指示（stop_<RUN_ID>.flag）・指示を待つ上限の超過（[注意] の予告 → 終了）・前の試験の指示のファイルを使わないこと
//   5) スレッドの終了時刻を設定できない場合（終了予定の時刻に停止を指示する）・表示の失敗が制御に影響しないこと
//   1 分値: 立ち上げの間に総実行時間を短い見通しにした後で最初のサンプルを数えても、定常稼働の指示の後の分の件数が 0 にならないこと
//   args[2]: stb4（input/stb4 の記入例を perf_manual で生成した JMX）。成功すると最後に「MANUAL HARNESS OK」を出力する。
import java.nio.charset.Charset

def mode = args.length > 2 ? args[2] : 'stb4'
def setupName = 'S01_負荷パターン計算・スレッド数算出'
def ctrlName = env.scripts.keySet().find { it.startsWith('C01_') && it.contains('定常稼働') }
def monName = env.scripts.keySet().find { it.startsWith('C02_') }
def tagName = env.scripts.keySet().find { it.startsWith('共通_集計タグ付与') }
def aggName = env.scripts.keySet().find { it.startsWith('共通_API別・ステージ別集計') }
def teardownName = 'Z01_API別・グループ別集計CSVの出力'
assert ctrlName != null && monName != null && tagName != null && aggName != null : 'perf_manual の要素がありません: ' + env.scripts.keySet()
File base = new File(System.getProperty('jmx.basedir'))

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

// 1 回の試験（S01 を実行し、API ごとのスレッドグループ・スレッドを用意する）
def start = { Map ov, Class tgClass = null ->
    def vars = env.resolve(ov)
    def props = new Properties()
    def log = env.MockLog.newInstance()
    def ctx = env.MockCtx.newInstance()
    env.run(setupName, [vars: vars, props: props, log: log, ctx: ctx])
    def r = [vars: vars, props: props, log: log, ctx: ctx, tgs: [:], threads: []]
    if (props.get('PERF_APIS') == null) return r
    props.get('PERF_APIS').each { a ->
        int n = a.threads as int
        def tg = (tgClass ?: env.MockThreadGroup).newInstance(name: 'TG_' + a.id + '_' + a.cat + '_x', plan: n)
        if (tg.hasProperty('allThreads')) (0..<n).each { def t = env.MockThread.newInstance(endTime: 9999999999999L); tg.allThreads[t] = null; r.threads << t }
        r.tgs[a.id] = tg
    }
    int th00 = (props.getProperty('PERF_TH_M00') ?: '0') as int
    if (th00 > 0) {
        def tg = env.MockThreadGroup.newInstance(name: 'TG_M00_計測_連続実行モード', plan: th00)
        (0..<th00).each { def t = env.MockThread.newInstance(endTime: 9999999999999L); tg.allThreads[t] = null; r.threads << t }
        r.tgs['M00'] = tg
    }
    ctx.engine.groups = r.tgs.values().toList()
    ctx.thread.endTime = 9999999999999L
    r
}
// 定期の表示をしない「次の表示の時刻」（経過時間をずらす shift で引いても桁あふれしない大きな値）。at が使う
final long NEVER = Long.MAX_VALUE >> 1
// 経過時間を進める: 記録した時刻を ms だけ前にずらす
def shift = { Map r, long ms ->
    def props = r.props
    props.put('PERF_T0', Long.valueOf((props.get('PERF_T0') as long) - ms))
    props.put('PERF_SCHED_ABS', props.get('PERF_SCHED_ABS').collect { m -> def x = new LinkedHashMap(m); x.sa = (m.sa as long) - ms; x.ea = (m.ea as long) - ms; x })
    def g = props.get('PERF_GATE')
    ['t0', 'rampEnd', 'waitLimit', 'pe', 'reqAt', 'at', 'endAt', 'statusAt'].each { k -> if (g[k] != null) g[k] = (g[k] as long) - ms }
    def mon = props.get('PERF_MON')
    if (mon != null) {
        ['snapT', 'next'].each { k -> if (mon[k] != null) mon[k] = (mon[k] as long) - ms }
        def ring2 = new ArrayDeque()
        mon.ring.each { long[] x -> ring2.addLast([x[0] - ms, x[1]] as long[]) }
        mon.ring = ring2
        mon.drop.keySet().toList().each { k -> mon.drop[k] = (mon.drop[k] as long) - ms }
        if (mon.pend != null) mon.pend.at = (mon.pend.at as long) - ms
    }
    def rs = props.get('PERF_GATE_READY_SINCE')
    if (rs != null) props.put('PERF_GATE_READY_SINCE', Long.valueOf((rs as long) - ms))
    def cutAt = props.get('PERF_SCHED_CUT')
    if (cutAt != null) props.put('PERF_SCHED_CUT', Long.valueOf((cutAt as long) - ms))
    if (r.ctx.thread.endTime < 9000000000000L) r.ctx.thread.endTime -= ms
    r.threads.each { t -> if (t.endTime < 9000000000000L) t.endTime -= ms }
    [g.flagSteady, g.flagStop].each { File f -> if (f.isFile()) f.setLastModified(f.lastModified() - ms) }
}
// 経過 sec 秒の時点として C01 → C02 を実行する（表示を返す）。定期の表示は、tick などで明示した時（次の表示の時刻 = 0）だけにする
// （実際の時刻による表示が入ると、立ち上がりの判定の回数・定常期間の推移の回数が、実行の速さで変わるため）
def at = { Map r, double sec, Closure prepare = null ->
    if (r.props.get('PERF_T0') != null) shift(r, (long) (sec * 1000) - (System.currentTimeMillis() - (r.props.get('PERF_T0') as long)))
    if (prepare) prepare()
    def mon = r.props.get('PERF_MON')
    if (mon != null && (mon.next as long) != 0L) mon.next = NEVER
    capture {
        env.run(ctrlName, [vars: r.vars, props: r.props, log: r.log, ctx: r.ctx])
        env.run(monName, [vars: r.vars, props: r.props, log: r.log, ctx: r.ctx])
    }
}
// 送信件数（L01 の集計と同じ形）を加える / 直近 30 秒の送信量を目標の pct% にする / 次の定期の表示を「いま」にする
def addSamples = { Map r, String id, long n, long errs, long msEach ->
    def agg = r.props.get('PERF_AGG')
    Object[] cell = (Object[]) agg.get(id + '|1|SETTLE')
    if (cell == null) { cell = [new long[8], new long[15001], id] as Object[]; agg.put(id + '|1|SETTLE', cell) }
    long[] st = (long[]) cell[0]
    st[0] += n; st[1] += errs; st[2] += n * msEach
}
def sending = { Map r -> r.props.get('PERF_APIS').findAll { (it.rate as double) > 0d } }
def tick = { Map r, double pct, long errs = 0L, long msEach = 25L ->
    // 前回の表示から 10 秒分の送信を、目標の pct% で加える（定期の表示の間隔 = 10 秒）
    def mon = r.props.get('PERF_MON')
    double fm = Double.parseDouble(r.props.getProperty('PERF_FACTOR_M'))
    sending(r).each { a -> addSamples(r, a.id as String, Math.round((a.rate as double) / 3600d * fm * 10d * pct / 100d), 0L, msEach) }
    if (errs > 0) addSamples(r, sending(r)[0].id as String, 0L, errs, msEach)
    mon.next = 0L
    mon.snapT = System.currentTimeMillis() - 10000L
}
def setUp = { Map r, int up -> r.tgs.each { id, tg -> int p = tg.plan; tg.active = Math.min(p, up < 0 ? p : up); tg.wait = p - tg.active } }
def statusOf = { Map r -> def f = r.props.get('PERF_GATE').statusFile; f.isFile() ? f.getText('UTF-8') : '' }
def flag = { Map r, String kind ->
    File f = new File(r.props.getProperty('PERF_RESULT_DIR'), kind + '_' + r.props.getProperty('PERF_RUN_ID') + '.flag')
    f.getParentFile().mkdirs()
    f.setText(kind + '\nREQUESTED_AT=2026-01-01 10:00:00\nUSER=tester\nHOST=pc01\n', 'UTF-8')
    f
}
// 共通の T01（集計タグ）だけを実行し、送信開始時刻 ts のサンプルの区間（PHASE）を返す（集計には加えない）
def tagOnly = { Map r, long ts ->
    def res = env.MockResult.newInstance(label: sending(r)[0].label as String, start: ts, time: 30L)
    def v = env.MockVars.newInstance()
    env.run(tagName, [vars: v, props: r.props, log: r.log, prev: res, ctx: r.ctx])
    v.get('PHASE')
}

// ---- 1) 入力の確認と計画
[[ov: [MONITOR_SEC: '0'], msg: 'MONITOR_SEC=0 は1以上を指定してください'],
 [ov: [STARTUP_WAIT_SEC: '0'], msg: 'STARTUP_WAIT_SEC=0 は1以上を指定してください'],
 [ov: [READY_COUNT: '0'], msg: 'READY_COUNT=0 は1以上を指定してください'],
 [ov: [READY_ERROR_PCT: '-1'], msg: 'READY_ERROR_PCT=-1.0 は0～100を指定してください'],
 [ov: [STARTUP_WAIT_SEC: 'x'], msg: 'STARTUP_WAIT_SEC=x は数値ではありません'],
 [ov: [STEADY_SUMMARY_ONLY: 'invalid'], msg: 'STEADY_SUMMARY_ONLY=invalid は true / false のいずれかを指定してください']].each { c ->
    def b = start([PATTERN: 'P1', RESULT_DIR: '~/res', RUN_ID: 'bad'] + c.ov)
    assert b.ctx.engine.stopped && b.log.lines.any { it.contains('PERF [入力エラー] ' + c.msg) } : c.msg + ' / ' + b.log.lines.findAll { it.contains('入力エラー') }
}
def r0 = start([PATTERN: 'P1', RESULT_DIR: '~/res', RUN_ID: 'plan'])
assert !r0.ctx.engine.stopped
assert r0.props.getProperty('PERF_GATE_WAIT_SEC') == '3600' && r0.props.getProperty('PERF_GATE_READY_COUNT') == '3' && r0.props.getProperty('PERF_MON_SEC') == '30'
assert r0.props.getProperty('PERF_TOTAL_SEC') == String.valueOf(600 + 3600 + 3600 + 30)     // Ramp-Up + 指示を待つ上限 + 指示の後 + 余裕
assert r0.props.getProperty('PERF_GATE_STEM') == 'STb4_FullPerfCapa'
assert r0.props.get('PERF_SCHED_REL').collect { it.ph } == ['RAMP', 'SETTLE'] && r0.props.get('PERF_GATE_SEGS').collect { it.ph } == ['EVAL']
r0.props.get('PERF_APIS').each { a -> assert ((long[]) r0.props.get('PERF_PM').get(a.id)).length == (int) ((600 + 3600 + 3600 + 30) / 60) + 3 }
String plan0 = new File(base, 'res/perf_plan_plan.txt').getText('UTF-8')
assert plan0.contains('定常稼働への移行  : 人が判断します（perf_manual）。Ramp-Up の後は 1 段目の負荷のまま定常稼働の指示（実行スクリプトの steady）を最大 3600 秒')
assert plan0.contains('総実行時間        : 定常稼働の指示の後に決まります（Ramp-Up 600 秒 ＋ 指示を待つ時間（最大 3600 秒）＋ 指示の後 3600 秒。最長 7800 秒 (2:10:00)）')
assert plan0.contains('Ramp-Up           : 600 秒 ／ 段階間Ramp-Up: 300 秒 ／ 定常(各段階): 3600 秒（うち安定待ち 300 秒）')
assert !(plan0 =~ /(?m)^総実行時間\s*:\s*\d+ 秒/)                      // Excel レポートは、指示の後に追記する総実行時間を読む
def r3 = start([PATTERN: 'P3', RESULT_DIR: '~/res', RUN_ID: 'plan3'])
assert r3.props.get('PERF_GATE_SEGS').collect { it.no + it.ph } == ['1EVAL', '2TRANS', '2SETTLE', '2EVAL', '3TRANS', '3SETTLE', '3EVAL']
assert r3.props.getProperty('PERF_GATE_STEADY_SEC') == String.valueOf(1800 + 2 * (300 + 1800))
println 'MANUAL INPUT OK'

// ---- 2) 通し（P1・Ramp-Up 60 秒・定常 120 秒・10 秒ごとの表示・2 回続けて満たすと ◎）
def r = start([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '120', MONITOR_SEC: '10', READY_COUNT: '2', STARTUP_WAIT_SEC: '300',
               RESULT_DIR: '~/res', RUN_ID: 'man'])
def props = r.props, log = r.log
int planAll = sending(r).sum { (it.threads as int) }
setUp(r, 1)
// 2-1) 試験の開始（▲）: 立ち上げの予定・指示のしかた・指示のファイル
def out = capture { env.run(ctrlName, [vars: r.vars, props: props, log: log, ctx: r.ctx]); env.run(monName, [vars: r.vars, props: props, log: log, ctx: r.ctx]) }
def g = props.get('PERF_GATE')
assert g.state == 'STARTUP' && props.get('PERF_SCHED_ABS').collect { it.ph } == ['RAMP', 'SETTLE']
assert out.contains('▲ 試験を開始しました（基準時刻 T0 = ') && out.contains('Ramp-Up で ' + planAll + ' スレッドを順に起動し、その後は定常稼働の指示を待ちます')
assert out.contains('定常稼働へ移行する: ') && out.contains('run_STb4_FullPerfCapa')
assert out.contains('steady_man.flag')
assert out.contains('立ち上がりの判定（◎）: 全スレッドの起動・送信量が目標の ±5% 以内・エラー率 1% 以下 を 2 回続けて満たしたとき')
assert log.lines.any { it.startsWith('INFO PERF 基準時刻T0=') && it.contains('立ち上げを開始します（perf_manual）') }
assert statusOf(r).contains('STATE=STARTUP') && statusOf(r).contains('READY=0/2')
assert new File(base, 'res/perf_windows_man.csv').getText('UTF-8').contains(',SETTLE,')
// 2-2) Ramp-Up の途中（経過 30 秒）: 推移と判定（全スレッドの起動 ×）
setUp(r, -1); r.tgs.each { id, tg -> tg.active = (int) Math.ceil(tg.plan / 2d); tg.wait = tg.plan - tg.active }
out = at(r, 30, { tick(r, 50); g.statusAt = 0L })
assert statusOf(r).contains('PHASE=RAMP') && statusOf(r).contains('WAIT_READY=0')
assert out.contains('立ち上げ: Ramp-Up 中 50%（全スレッドの起動予定 ')
assert out.contains('--- 立ち上がりの推移（10 秒ごとの直近 6 回。')
assert out.contains('[立ち上がりの判定] 全スレッドの起動 × ') && out.contains('→ 続けて満たした回数 0 / 2')
assert out.contains('まだ満たしていない条件: 起動していないスレッド ')
def a1 = sending(r)[0]
assert out.readLines().any { it.startsWith('  ' + a1.id + '  ') && it.contains('起動中') && it.contains('50%') }
// 2-3) 全スレッドの起動（●）・Ramp-Up の予定の時間の終わり（■）
setUp(r, -1)
out = at(r, 59)
assert out.contains('● 全スレッドが起動しました（Ramp-Up 完了）: 起動 ' + planAll + ' / ' + planAll + ' スレッド')
out = at(r, 61)
assert out.contains('■ Ramp-Up の予定の時間が終わりました。1 段目の負荷のまま、定常稼働の指示を待っています（上限 ')
assert props.get('PERF_SCHED_ABS')[-1].ph == 'SETTLE' && (props.get('PERF_SCHED_ABS')[-1].ea as long) > System.currentTimeMillis()
// 定常稼働指示待ちへ入った直後に、2 秒を待たず即時 perf_status へ PHASE=SETTLE / WAIT_READY=1 を書き出す
assert statusOf(r).contains('PHASE=SETTLE') && statusOf(r).contains('WAIT_READY=1')
// 2-4) 送信量が 80%（未達）→ 判定 ×。その後 100% が続くと、2 回続けて満たして ◎（判定は人が行う）
out = at(r, 70, { tick(r, 80) })
assert out.contains('[立ち上がりの判定] 全スレッドの起動 ○ ') && out.contains('送信量 × ') && out.contains('→ 続けて満たした回数 0 / 2')
assert out.readLines().any { it.startsWith('  ' + a1.id + '  ') && it.contains('未達(80%)') }
assert out.contains('まだ満たしていない条件: 送信量が目標の ±5% の外（' + a1.id + ' 80%')
// 件数の多い API（今回の目標が 100 件以上）は今回の値で判定する（80% の後でも、今回が 100% なら OK）
out = at(r, 80, { tick(r, 100) })
assert out.readLines().any { it.startsWith('  ' + a1.id + '  ') && it.contains('  OK') } && !out.contains('◎ 立ち上がりの条件')
double sec = 80
int shownAt = -1
for (int k = 0; k < 4 && shownAt < 0; k++) {
    sec += 10
    out = at(r, sec, { tick(r, 99) })
    if (out.contains('◎ 立ち上がりの条件を満たしました（')) shownAt = (int) sec
}
assert shownAt > 0 && shownAt <= 100 : '◎ が表示されません'
assert out.contains('→ 続けて満たした回数 2 / 2  ◎ 定常稼働へ移行できます')
assert out.contains('◎ 立ち上がりの条件を満たしました（全スレッドの起動・送信量が目標の ±5% 以内・エラー率 1% 以下 を 2 回続けて確認。経過 0:01:')
assert out.contains('定常稼働へ移行する場合は、')
assert log.lines.any { it.startsWith('INFO PERF 監視 ◎ 立ち上がりの条件を満たしました') }
assert out.readLines().count { it.startsWith('[監視] ') && it.contains('◎ 立ち上がりの条件を満たしました') } == 1
assert out.readLines().any { it.startsWith('  ' + a1.id + '  ') && it.contains('  OK') }
// 2-5) エラーが増えた（エラー率 > 1%）→ △（条件を満たさなくなった）→ 戻る
sec += 10
out = at(r, sec, { tick(r, 100, 500L) })
assert out.contains('△ 立ち上がりの条件を満たさなくなりました（エラー率 ') && out.contains('→ 続けて満たした回数 0 / 2')
assert out.readLines().any { it.startsWith('  ' + a1.id + '  ') && it.contains('エラー(') }
shownAt = -1
for (int k = 0; k < 4 && shownAt < 0; k++) {
    sec += 10
    out = at(r, sec, { tick(r, 100) })
    if (out.contains('◎ 立ち上がりの条件を満たしました（')) shownAt = (int) sec
}
assert shownAt > 0 : '◎ が再び表示されません'
// 実行状況のファイル: 状態・判定・最新の表示（実行スクリプトの status / steady が読む）
sec += 1
at(r, sec, { g.statusAt = 0L })
String st = statusOf(r)
assert st.contains('RUN_ID=man') && st.contains('STATE=STARTUP') && st.contains('READY=2/2') && st.contains('\n---\n')
assert st.contains('[立ち上がりの判定]') && (st =~ /(?m)^UPDATED_SEC=\d+$/) && st.contains('STEADY_FILE=') && st.contains('steady_man.flag')
// 2-6) 定常稼働の指示（steady_man.flag）: 区間の確定・各スレッドの終了時刻・実行計画への追記・★
flag(r, 'steady')
double trig = sec + 4
out = at(r, trig)
assert g.state == 'STEADY'
def absS = props.get('PERF_SCHED_ABS')
assert absS.collect { it.ph } == ['RAMP', 'SETTLE', 'EVAL']
long t0 = props.get('PERF_T0') as long
assert Math.abs(((absS[1].ea as long) - t0) / 1000d - trig) < 1.5 && Math.abs(((absS[2].ea as long) - (absS[2].sa as long)) / 1000d - 120d) < 0.01
long endAt = absS[2].ea as long
assert g.endAt == endAt && r.threads.every { it.endTime == endAt } && r.ctx.thread.endTime == endAt
assert props.getProperty('PERF_TOTAL_SEC') == String.valueOf((long) Math.ceil((endAt - t0) / 1000d))
assert out.contains('★ 定常稼働に移行しました（定常稼働の指示 ') && out.contains('（2026-01-01 10:00:00 tester@pc01）')
assert out.contains('評価区間（EVAL）ステージ1 ') && out.contains('試験の終了予定 ') && out.contains('指示の時点の立ち上がりの判定: ◎ 条件を満たしています（2 / 2 回）')
assert log.lines.any { it.startsWith('INFO PERF ★ 定常稼働の指示を受け付けました（2026-01-01 10:00:00 tester@pc01）。評価区間（EVAL）') }
String plan1 = new File(base, 'res/perf_plan_man.txt').getText('UTF-8')
long totalSec = Long.parseLong(props.getProperty('PERF_TOTAL_SEC'))
assert plan1.contains('--- 定常稼働の指示（') && plan1.contains('総実行時間        : ' + totalSec + ' 秒 (')
String win1 = new File(base, 'res/perf_windows_man.csv').getText('UTF-8')
assert win1.contains(',RAMP,') && win1.contains(',SETTLE,') && win1.contains(',EVAL,')
assert new File(base, 'res/perf_report_cmds_man.txt').getText('UTF-8').contains('ステージ1 評価区間')
at(r, trig + 1, { g.statusAt = 0L })
assert statusOf(r).contains('STATE=STEADY') && statusOf(r).contains('STEADY_AT=2') && statusOf(r).contains('END_AT=2') && statusOf(r).contains('STEADY_BY=FLAG') && statusOf(r).contains('WAIT_READY=0')
// 2-7) 評価区間の定期の表示（立ち上がりの推移・判定の代わりに、定常期間の推移を表示する）・同じ指示を 2 回受け付けない
//      定常期間の推移 = API 別の Active スレッド数・達成率・平均応答時間の直近 6 回分と使用率・状態、合計と動作中の API の数の行。
//      定常稼働に入ってからの値で、表示のたびに 1 回分ずつ加える（立ち上げの間の値は引き継がない）
def trendRows = { String text ->
    def ls = text.readLines()
    int h = ls.findLastIndexOf { it.startsWith('  --- 定常期間の推移（') }
    (h < 0) ? [] : ls.drop(h + 2).takeWhile { it.startsWith('  ') && !it.startsWith('  ---') }
}
def trendAct = { String row -> def t = row.trim().split(/\s+/) as List; t.subList(2, 2 + (int) ((t.size() - (row.trim().startsWith('合計 ') ? 3 : 4)) / 3)) }
def trendRun = { String text ->
    def m = (trendRows(text).find { it.startsWith('  動作中の API ') } =~ /^  動作中の API((?:\s+[-\d]+)+)\s+（/)
    m.find() ? (m.group(1).trim().split(/\s+/) as List) : null
}
out = at(r, trig + 15, { tick(r, 100) })
assert out.contains('定常稼働・評価区間 ～') && !out.contains('[立ち上がりの判定]') && !out.contains('★')
assert out.contains('  --- 定常期間の推移（10 秒ごとの直近 6 回。左が古く、右端が今回 ／ Active = スレッドグループの動作中のスレッド数') && !out.contains('--- 立ち上がりの推移')
int nSend = sending(r).size()
def rowsS = trendRows(out)
assert rowsS.size() == nSend + 2 : rowsS
def trA = rowsS.find { it.startsWith('  ' + a1.id + '  ') }
assert trendAct(trA) == [String.valueOf(a1.threads as int)] && trA.endsWith('  動作中') : trA       // 立ち上げの間の値は引き継がない
assert trendAct(rowsS.find { it.startsWith('  合計 ') }) == [String.valueOf(planAll)] && trendRun(out) == [String.valueOf(nSend)]
// 実行状況のファイル（status / steady が表示する最新の [監視] の表示）にも、定常期間の推移を書く
at(r, trig + 16, { g.statusAt = 0L })
assert statusOf(r).contains('STATE=STEADY') && statusOf(r).contains('  --- 定常期間の推移（') && !statusOf(r).contains('[立ち上がりの判定]')
// 2 回目: 1 回分ずつ増える。スレッドが終わった API は Active が 0（状態 = 終了）になり、動作中の API の数が減る
def bg1 = sending(r).find { it.cat == '背景' }
r.tgs[bg1.id].active = 0
out = at(r, trig + 25, { tick(r, 100) })
def rowsS2 = trendRows(out)
def trB = rowsS2.find { it.startsWith('  ' + bg1.id + '  ') }
assert trendAct(trB) == [String.valueOf(bg1.threads as int), '0'] && trB.contains('  終了') : trB
assert trendAct(rowsS2.find { it.startsWith('  ' + a1.id + '  ') }) == [String.valueOf(a1.threads as int)] * 2
assert trendRun(out) == [String.valueOf(nSend), String.valueOf(nSend - 1)]
assert rowsS2[-1].endsWith('（送信する API ' + nSend + ' 件。Active が 0 の API: ' + bg1.id + '）')
r.tgs[bg1.id].active = r.tgs[bg1.id].plan
// 2-8) 全区間の終わり（■）
out = at(r, trig + 119, { r.ctx.thread.endTime = System.currentTimeMillis() + 800L; props.get('PERF_MON').next = 0L })
assert out.contains('■ 予定の全区間（' + String.format('%d:%02d:%02d', (long) (totalSec / 3600), (long) ((totalSec % 3600) / 60), (long) (totalSec % 60)) + '）が終わります。')
assert !r.ctx.engine.asked
// 2-9) 共通の T01（集計タグ）/ L01（集計）/ Z01（集計 CSV）: 区間の時刻で RAMP / SETTLE / EVAL に分かれる
def lbl = a1.label as String
def runSample = { long ts ->
    def res = env.MockResult.newInstance(label: lbl, start: ts, time: 30L)
    def vars = env.MockVars.newInstance()
    env.run(tagName, [vars: vars, props: props, log: log, prev: res, ctx: r.ctx])
    env.run(aggName, [vars: vars, props: props, log: log, sampleResult: res, ctx: r.ctx])
    vars.get('PHASE')
}
props.put('PERF_AGG', new java.util.concurrent.ConcurrentHashMap())
def absE = props.get('PERF_SCHED_ABS')                 // 経過時間を進めた後の区間の時刻
assert runSample((absE[0].sa as long) + 1000L) == 'RAMP'
assert runSample((absE[1].sa as long) + 1000L) == 'SETTLE'
assert runSample((absE[2].sa as long) + 1000L) == 'EVAL'
// 予定どおりの終わり（区間を締めない。PERF_SCHED_CUT なし）: 最後の区間の終わりより後に始まったサンプルは、これまでどおり END
assert props.get('PERF_SCHED_CUT') == null && tagOnly(r, (absE[-1].ea as long) + 500L) == 'END'
env.run(teardownName, [vars: r.vars, props: props, log: log, ctx: r.ctx])
String sum = new File(base, 'res/perf_summary_man.csv').getText('UTF-8')
assert sum.readLines().any { it.contains('"RAMP"') && it.contains('"' + a1.id + '"') && it.contains(',1,') }
assert sum.readLines().any { it.contains('"SETTLE"') && it.contains('"参考（安定待ち）"') }
assert sum.readLines().any { it.contains('"EVAL"') && it.contains('"' + a1.id + '"') }
String minutely = new File(base, 'res/perf_minutely_man.csv').getText('UTF-8')
assert minutely.readLines().size() - 1 == (int) Math.ceil(Long.parseLong(props.getProperty('PERF_TOTAL_SEC')) / 60d)
println 'MANUAL TIMELINE OK'

// ---- 3) Ramp-Up の途中の指示（Ramp-Up の終わりから評価区間）と、P3 の段階増加
def rd = start([PATTERN: 'P3', RAMPUP_SEC: '60', HOLD_SEC: '60', STEP_RAMP_SEC: '20', SETTLE_SEC: '10', MONITOR_SEC: '10', READY_COUNT: '2',
                STARTUP_WAIT_SEC: '300', RESULT_DIR: '~/res', RUN_ID: 'defer'])
setUp(rd, -1)
at(rd, 1)
at(rd, 2)                                           // 開始の直後（3 秒未満）は指示を受け付けない
flag(rd, 'steady')
out = at(rd, 2.5)
assert rd.props.get('PERF_GATE').state == 'STARTUP'
out = at(rd, 30)
def gd = rd.props.get('PERF_GATE')
assert gd.state == 'STEADY'
def absD = rd.props.get('PERF_SCHED_ABS')
assert absD.collect { it.no + it.ph } == ['1RAMP', '1EVAL', '2TRANS', '2SETTLE', '2EVAL', '3TRANS', '3SETTLE', '3EVAL']
assert (absD[1].sa as long) == (gd.rampEnd as long)
assert out.contains('Ramp-Up の途中で指示を受け付けたため、Ramp-Up の終わり（') && out.contains('ステージ2～3: 段階間 Ramp-Up → 安定待ち → 評価区間')
assert out.contains('[注意] 指示の時点では、立ち上がりの条件を満たしていません')
assert !out.contains('--- 定常期間の推移') : 'Ramp-Up 中に定常期間の推移を出してはいけません'
out = at(rd, 40, { tick(rd, 50) })
assert !out.contains('--- 定常期間の推移') : 'steady 受付後でも RAMP 中は定常期間の推移を出さず履歴を汚染しないこと'
assert !rd.props.get('PERF_MON').sh : 'RAMP 中は定常履歴 mon.sh を記録しないこと'
out = at(rd, 61)
assert out.contains('◆ ステージ1 の評価区間（EVAL）を開始しました: ')
out = at(rd, 121)
assert out.contains('▲ ステージ2 の段階間 Ramp-Up（TRANS）を開始しました: 負荷倍率 計測 1.000→1.250')
out = at(rd, 141.5, { rd.props.get('PERF_MON').ring.clear() })
assert out.contains('■ ステージ2 の段階間 Ramp-Up の予定の時間が終わり、定常の区間に入りました。定常状態になるのを待っています')
println 'MANUAL DEFER OK'

// ---- 4) 中止の指示・指示を待つ上限の超過・前の試験の指示のファイル
def rs = start([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '120', MONITOR_SEC: '10', STARTUP_WAIT_SEC: '300', RESULT_DIR: '~/res', RUN_ID: 'stop'])
setUp(rs, -1)
File old = flag(rs, 'steady')
old.setLastModified(System.currentTimeMillis() - 3600000L)  // 前の試験（T0 より前）に作られた指示のファイルは使わない
at(rs, 1)
out = at(rs, 90)
assert rs.props.get('PERF_GATE').state == 'STARTUP'
flag(rs, 'stop')
out = at(rs, 95)
def gs = rs.props.get('PERF_GATE')
assert gs.state == 'END' && rs.ctx.engine.asked && gs.reason.contains('中止の指示（stop_stop.flag（2026-01-01 10:00:00 tester@pc01））を受け付けました')
def absT = rs.props.get('PERF_SCHED_ABS')
assert absT.collect { it.ph } == ['RAMP', 'SETTLE'] && Math.abs(((absT[1].ea as long) - (rs.props.get('PERF_T0') as long)) / 1000d - 95d) < 1.5
assert rs.props.getProperty('PERF_TOTAL_SEC') == '95' || rs.props.getProperty('PERF_TOTAL_SEC') == '96'
// 区間を締めた時刻（PERF_SCHED_CUT）: 停止の指示がスレッドに届くまでの間に送信を始めたサンプル（締めた後 10 秒まで）は、
// 区間の外（END）にせず、最後の区間（SETTLE）に数える（集計 CSV の件数と JTL の行数がそろう）。それより後は END
long cutS = rs.props.get('PERF_SCHED_CUT') as long
assert cutS == (absT[-1].ea as long)
assert tagOnly(rs, cutS - 100L) == 'SETTLE' && tagOnly(rs, cutS + 300L) == 'SETTLE' && tagOnly(rs, cutS + 9000L) == 'SETTLE'
assert tagOnly(rs, cutS + 11000L) == 'END'
assert out.contains('■ 試験を終了します: 中止の指示（stop_stop.flag')
assert statusOf(rs).contains('STATE=END') && statusOf(rs).contains('REASON=中止の指示')
assert rs.log.lines.any { it.startsWith('INFO PERF ■ 試験を終了します: 中止の指示') }
out = at(rs, 96)
assert !out.contains('■ 試験を終了します') && !out.contains('区分  グループ')          // 1 回だけ・終了処理中は定期の表示をしない
def rt = start([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '120', MONITOR_SEC: '10', STARTUP_WAIT_SEC: '200', RESULT_DIR: '~/res', RUN_ID: 'tout'])
setUp(rt, -1)
at(rt, 1)
out = at(rt, 201)
assert out.contains('[注意] 定常稼働の指示を待つ上限（') && out.contains('まで あと 0:00:59')
assert rt.props.get('PERF_GATE').state == 'STARTUP'
out = at(rt, 260.5)
assert rt.props.get('PERF_GATE').state == 'END' && rt.ctx.engine.asked
assert out.contains('■ 試験を終了します: 定常稼働の指示が無いまま、指示を待つ上限（STARTUP_WAIT_SEC=200 秒。')
assert rt.props.get('PERF_SCHED_ABS').every { it.ph != 'EVAL' }
long cutT = rt.props.get('PERF_SCHED_CUT') as long                  // 指示を待つ上限の超過でも、締めた後に始まったサンプルは SETTLE
assert cutT == (rt.props.get('PERF_SCHED_ABS')[-1].ea as long) && tagOnly(rt, cutT + 500L) == 'SETTLE'
println 'MANUAL STOP OK'

// ---- 5) スレッドの終了時刻を設定できない（スレッドグループに allThreads が無い）場合と、表示の失敗
def rf = start([PATTERN: 'P1', RAMPUP_SEC: '0', HOLD_SEC: '60', MONITOR_SEC: '10', STARTUP_WAIT_SEC: '300', RESULT_DIR: '~/res', RUN_ID: 'nofld'])
rf.ctx.engine.groups = [new Object() { String getName() { 'TG_X' } }]
at(rf, 1)
flag(rf, 'steady')
out = at(rf, 10)
def gf = rf.props.get('PERF_GATE')
assert gf.state == 'STEADY' && (gf.thrSet as int) < 0
assert rf.log.lines.any { it.contains('スレッドの終了時刻を設定できないため、終了予定の時刻に停止を指示します') }
assert rf.ctx.thread.endTime == (gf.endAt as long)
at(rf, 30)
assert !rf.ctx.engine.asked
at(rf, 69)
assert rf.ctx.engine.asked && rf.log.lines.any { it.contains('PERF 終了予定の時刻になったため、スレッドに停止を指示します') }
def rx = start([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '60', MONITOR_SEC: '10', STARTUP_WAIT_SEC: '300', RESULT_DIR: '~/res', RUN_ID: 'brk'])
at(rx, 1)
rx.props.get('PERF_AGG').put('API01|1|RAMP', 'broken')
2.times { at(rx, 20, { rx.props.get('PERF_MON').next = 0L }) }
assert rx.log.lines.count { it.contains('PERF C02: 実行中の状況表示に失敗しました（負荷の制御は続けます）') } == 1
flag(rx, 'steady')
at(rx, 70)
assert rx.props.get('PERF_GATE').state == 'STEADY'                     // 表示に失敗しても、指示は受け付ける
println 'MANUAL ISOLATION OK'

// ---- 1 分値（perf_minutely）: 立ち上げの間に C01 は ThreadGroup.duration が参照する PERF_TOTAL_SEC を短く書き換えず
//      上限のまま保持し、経過実績は PERF_ACTUAL_SEC へ記録する。定常稼働の指示の後に延びた分の 1 分値も 0 にならない
def rm = start([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '600', MONITOR_SEC: '10', STARTUP_WAIT_SEC: '300', RESULT_DIR: '~/res', RUN_ID: 'pm'])
setUp(rm, -1)
at(rm, 0)
at(rm, 66)
long upperSec = 60L + 300L + 600L + 30L
assert Long.parseLong(rm.props.getProperty('PERF_TOTAL_SEC')) == upperSec : rm.props.getProperty('PERF_TOTAL_SEC')
long actualSec = Long.parseLong(rm.props.getProperty('PERF_ACTUAL_SEC'))
assert actualSec < 120 : actualSec
def am = sending(rm)[0]
def countAt = { long ts ->
    def res = env.MockResult.newInstance(label: am.label as String, start: ts, time: 30L)
    def v = env.MockVars.newInstance()
    env.run(tagName, [vars: v, props: rm.props, log: rm.log, prev: res, ctx: rm.ctx])
    env.run(aggName, [vars: v, props: rm.props, log: rm.log, sampleResult: res, ctx: rm.ctx])
}
countAt((rm.props.get('PERF_T0') as long) + 66000L)                 // 最初のサンプル（立ち上げ待機中。2 分目）
flag(rm, 'steady')
at(rm, 100)
assert rm.props.get('PERF_GATE').state == 'STEADY'
long fullSec = Long.parseLong(rm.props.getProperty('PERF_TOTAL_SEC'))
assert fullSec > 600 && fullSec < upperSec : fullSec
assert rm.props.getProperty('PERF_ACTUAL_SEC') == String.valueOf(fullSec)
long t0m = rm.props.get('PERF_T0') as long
int nMinM = (int) Math.ceil(fullSec / 60d)
(1..<nMinM).each { int k -> countAt(t0m + k * 60000L + 20000L) }   // 2 分目以降（延びた側を含む）に 1 件ずつ
env.run(teardownName, [vars: rm.vars, props: rm.props, log: rm.log, ctx: rm.ctx])
def mRows = new File(base, 'res/perf_minutely_pm.csv').getText('UTF-8').readLines()
assert mRows.size() - 1 == nMinM : mRows.size()
int mCol = mRows[0].substring(1).split(',').toList().indexOf(am.id as String)
def perMin = mRows.drop(1).collect { (it.split(',') as List)[mCol] as long }
assert perMin[0] == 0L && perMin[1] == 2L && perMin.drop(2).every { it == 1L } : perMin
println 'MANUAL MINUTELY OK'

// ---- 5b) 待機保護（ensureStartupEnd）・不正フラグ拒否（flagOf）・予期しない終了の警告（Z01）
def rg = start([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '120', MONITOR_SEC: '10', STARTUP_WAIT_SEC: '3600', RESULT_DIR: '~/res', RUN_ID: 'guard'])
setUp(rg, -1)
at(rg, 1)
def gg = rg.props.get('PERF_GATE')
long shortEnd = System.currentTimeMillis() + 5000L
rg.threads[0].endTime = shortEnd
rg.ctx.thread.endTime = shortEnd
gg.endGuardAt = 0L
at(rg, 70)
long expectedMinEnd = (gg.waitLimit as long) + (gg.steadySec as long) * 1000L + 15000L
assert rg.threads[0].endTime >= expectedMinEnd : 'ワーカーのスレッド終了時刻が待機上限以降に延長されていません'
assert rg.ctx.thread.endTime >= expectedMinEnd : 'コントローラのスレッド終了時刻が待機上限以降に延長されていません'
assert rg.props.getProperty('PERF_TOTAL_SEC') == String.valueOf(60 + 3600 + 120 + 30)
assert rg.log.lines.any { it.contains('PERF C01: 立ち上げ待機中のスレッド') && it.contains('延長して保護しました') }
// 不正な指示ファイル（コマンド不一致・RUN_ID 不一致）は受け付けない
File gfSteady = gg.flagSteady as File
gfSteady.setText('stop\nREQUESTED_AT=2026-01-01 10:00:00\nRUN_ID=guard\n', 'UTF-8')
at(rg, 75)
assert gg.state == 'STARTUP' : 'stop ヘッダの steady フラグを受け付けてはいけません'
gfSteady.setText('steady\nREQUESTED_AT=2026-01-01 10:00:00\nRUN_ID=OTHER_RUN\n', 'UTF-8')
at(rg, 80)
assert gg.state == 'STARTUP' : '別 RUN_ID の steady フラグを受け付けてはいけません'
gfSteady.setText('steady\nREQUESTED_AT=2026-01-01 10:00:00\nUSER=tester\nHOST=pc01\nRUN_ID=guard\n', 'UTF-8')
at(rg, 85)
assert gg.state == 'STEADY' && gg.steadyBy == 'FLAG'

// 立ち上げ待機中（STARTUP）に指示無しで予期せず Z01（tearDown）へ到達した場合: 警告出力・UNEXPECTED_END=1・1分値は実績経過分のみ
def ru = start([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '600', MONITOR_SEC: '10', STARTUP_WAIT_SEC: '3600', RESULT_DIR: '~/res', RUN_ID: 'unexp'])
setUp(ru, -1)
at(ru, 1)
at(ru, 75)
def au = sending(ru)[0]
def resU = env.MockResult.newInstance(label: au.label as String, start: (ru.props.get('PERF_T0') as long) + 70000L, time: 30L)
def vU = env.MockVars.newInstance()
env.run(tagName, [vars: vU, props: ru.props, log: ru.log, prev: resU, ctx: ru.ctx])
env.run(aggName, [vars: vU, props: ru.props, log: ru.log, sampleResult: resU, ctx: ru.ctx])
String zOutU = capture { env.run(teardownName, [vars: ru.vars, props: ru.props, log: ru.log, ctx: ru.ctx]) }
assert zOutU.contains('[警告]') && zOutU.contains('最初から試験をやり直してください') : zOutU
assert ru.log.lines.any { it.contains('PERF [警告]') && it.contains('最初から試験をやり直してください') }
String stU = statusOf(ru)
assert stU.contains('STATE=END') && stU.contains('UNEXPECTED_END=1') && stU.contains('WAIT_READY=0') && stU.contains('最初から試験をやり直してください') : stU
def mRowsU = new File(base, 'res/perf_minutely_unexp.csv').getText('UTF-8').readLines()
assert mRowsU.size() - 1 <= 3 : '途中終了の 1 分値行数が過大です: ' + (mRowsU.size() - 1)

// 指示フラグ無し（steadyBy != FLAG）で STEADY になって終了した場合: Z01 が警告出力・UNEXPECTED_END=1
def rs2 = start([PATTERN: 'P1', RAMPUP_SEC: '10', HOLD_SEC: '60', MONITOR_SEC: '10', STARTUP_WAIT_SEC: '300', RESULT_DIR: '~/res', RUN_ID: 'unflagged'])
setUp(rs2, -1)
at(rs2, 1)
rs2.props.get('PERF_GATE').state = 'STEADY'
rs2.props.get('PERF_GATE').steadyBy = ''
String zOutS2 = capture { env.run(teardownName, [vars: rs2.vars, props: rs2.props, log: rs2.log, ctx: rs2.ctx]) }
assert zOutS2.contains('[警告]') && zOutS2.contains('定常稼働の指示を受け付けずに定常処理が起動して終了しました。最初から試験をやり直してください') : zOutS2
assert rs2.log.lines.any { it.contains('PERF [警告]') && it.contains('定常稼働の指示を受け付けずに定常処理が起動して終了しました') }
assert statusOf(rs2).contains('UNEXPECTED_END=1')
println 'MANUAL GUARD OK'

// ---- 5c) STEADY_SUMMARY_ONLY=true: 立ち上げ中は [監視] の推移・判定を表示し、定常稼働移行後は JMeter CLI 標準のサマリー表示のみ
def rso = start([PATTERN: 'P3', LOAD_FACTORS: '1.0,1.25', RAMPUP_SEC: '60', HOLD_SEC: '120', STEP_RAMP_SEC: '20', SETTLE_SEC: '10',
                 MONITOR_SEC: '10', READY_COUNT: '2', STARTUP_WAIT_SEC: '300', STEADY_SUMMARY_ONLY: 'true', RESULT_DIR: '~/res', RUN_ID: 'man_sso'])
assert !rso.ctx.engine.stopped && rso.props.getProperty('PERF_STEADY_SUMMARY_ONLY') == 'true'
String planSo = new File(base, 'res/perf_plan_man_sso.txt').getText('UTF-8')
assert planSo.contains('定常移行後の表示  : JMeter CLI 標準のサマリー表示のみ（STEADY_SUMMARY_ONLY=true')
setUp(rso, -1)
out = capture { env.run(ctrlName, [vars: rso.vars, props: rso.props, log: rso.log, ctx: rso.ctx]); env.run(monName, [vars: rso.vars, props: rso.props, log: rso.log, ctx: rso.ctx]) }
assert out.contains('定常稼働への移行後は JMeter CLI 標準のサマリー表示のみを行います（STEADY_SUMMARY_ONLY=true')
// 立ち上げ中は通常通り [監視]・立ち上がりの推移・判定・◎ を表示する
out = at(rso, 70, { tick(rso, 100) })
assert out.contains('--- 立ち上がりの推移') && out.contains('[立ち上がりの判定]')
out = at(rso, 80, { tick(rso, 100) })
assert out.contains('◎ 立ち上がりの条件を満たしました')
// steady 指示 → ★ を表示して静粛化（STEADY_SUMMARY_ONLY_ACTIVE をログ記録、PERF_GATE_TEXT も更新）
flag(rso, 'steady')
out = at(rso, 85)
assert out.contains('★ 定常稼働に移行しました') && out.contains('以降は JMeter CLI 標準のサマリー表示のみを行います（STEADY_SUMMARY_ONLY=true')
assert rso.props.get('PERF_MON').steadyQuiet == true
assert rso.log.lines.any { it.contains('STEADY_SUMMARY_ONLY_ACTIVE') }
at(rso, 86, { rso.props.get('PERF_GATE').statusAt = 0L })
assert statusOf(rso).contains('定常稼働移行後は JMeter CLI 標準のサマリー表示のみの設定')
// 定常稼働後: 定期 [監視]・ステージ2 の ▲ / ■ / ★ / ◆ はコンソールに一切出力しないが、PERF 監視ログには記録する
// （モックの log.info/warn は System.out にも "INFO ..." / "WARN ..." を書くため、コンソール行だけを抽出して検証する）
def consoleOnly = { String s -> s.readLines().findAll { it && !it.startsWith('INFO ') && !it.startsWith('WARN ') && !it.startsWith('ERROR ') }.join('\n') }
int mlogBefore = rso.log.lines.count { it.startsWith('INFO 監視 ') }
out = at(rso, 100, { tick(rso, 100) })
assert consoleOnly(out).isEmpty() : '定常稼働後の定期 [監視] がコンソールに出力されました: ' + consoleOnly(out)
assert rso.log.lines.count { it.startsWith('INFO 監視 ') } == mlogBefore
out = at(rso, 206)
assert consoleOnly(out).isEmpty() : '定常稼働後のステージ2 ▲ がコンソールに出力されました: ' + consoleOnly(out)
assert rso.log.lines.any { it.startsWith('INFO PERF 監視 ▲ ステージ2 の段階間 Ramp-Up（TRANS）を開始しました') }
// 予定の全区間終了（■）はコンソールに表示する
out = at(rso, 344, { rso.ctx.thread.endTime = System.currentTimeMillis() + 800L; rso.props.get('PERF_MON').next = 0L })
assert consoleOnly(out).contains('■ 予定の全区間（')

// Ramp-Up 中に早期 steady 指示を出した場合: Ramp-Up 中は表示を継続し、EVAL 開始（◆）で静粛化する
def rse = start([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '120', MONITOR_SEC: '10', READY_COUNT: '2',
                 STARTUP_WAIT_SEC: '300', STEADY_SUMMARY_ONLY: '1', RESULT_DIR: '~/res', RUN_ID: 'man_sso_early'])
assert rse.props.getProperty('PERF_STEADY_SUMMARY_ONLY') == 'true'
setUp(rse, -1)
at(rse, 1)
flag(rse, 'steady')
out = at(rse, 30)
assert consoleOnly(out).contains('★ 定常稼働に移行しました') && consoleOnly(out).contains('Ramp-Up の終わりから評価区間（定常稼働）に入った後は、JMeter CLI 標準のサマリー表示のみを行います')
assert rse.props.get('PERF_MON').steadyQuiet == false
out = at(rse, 40, { tick(rse, 50) })
assert consoleOnly(out).contains('Ramp-Up 中')
out = at(rse, 61)
assert consoleOnly(out).contains('◆ ステージ1 の評価区間（EVAL）を開始しました') && consoleOnly(out).contains('以降は JMeter CLI 標準のサマリー表示のみを行います')
assert rse.props.get('PERF_MON').steadyQuiet == true
out = at(rse, 80, { tick(rse, 100) })
assert consoleOnly(out).isEmpty()
// stop による終了（■ 試験を終了します）も静粛化中にコンソールへ表示する
flag(rse, 'stop')
out = at(rse, 90)
assert consoleOnly(out).contains('■ 試験を終了します: 中止の指示')
println 'MANUAL STEADY SUMMARY ONLY OK'

// ---- 5d) SEND_ONLY（個別 API / 背景負荷のみ）での perf_manual 立ち上がり確認・定常移行・status・集計の対象隔離
[['API01', ['API01'], ['API02', 'API03', 'API07'], '計測'],
 ['API02', ['API02'], ['API01', 'API03', 'API10'], '計測'],
 ['B', ['API03', 'API04', 'API05', 'API06', 'API07', 'API08', 'API09', 'API10'], ['API01', 'API02'], '背景']].each { spec ->
    String cond = spec[0]; List wantIds = spec[1]; List skipIds = spec[2]; String catWord = spec[3]
    String otherCat = (catWord == '計測') ? '背景' : '計測'
    String rid = 'man_so_' + cond.toLowerCase()
    def rso2 = start([PATTERN: 'P1', SEND_ONLY: cond, RAMPUP_SEC: '60', HOLD_SEC: '120', MONITOR_SEC: '10', READY_COUNT: '2',
                      STARTUP_WAIT_SEC: '300', RESULT_DIR: '~/res', RUN_ID: rid])
    assert !rso2.ctx.engine.stopped : cond
    // 対象 API 以外の ThreadGroup は存在しない状態（実行スクリプトが一時 JMX で無効化した状態）を模擬
    rso2.tgs = rso2.tgs.findAll { k, v -> k in wantIds }
    rso2.ctx.engine.groups = rso2.tgs.values().toList()
    assert rso2.props.get('PERF_PM').keySet().toList().sort() == wantIds.sort()
    String plSo = new File(base, 'res/perf_plan_' + rid + '.txt').getText('UTF-8')
    assert plSo.contains('SEND_ONLY=' + cond) && !plSo.contains('対象外')
    skipIds.each { sid -> assert !plSo.contains(sid) : sid + ' leaked into perf_plan for ' + cond }
    setUp(rso2, -1)
    def outSo = capture { env.run(ctrlName, [vars: rso2.vars, props: rso2.props, log: rso2.log, ctx: rso2.ctx]); env.run(monName, [vars: rso2.vars, props: rso2.props, log: rso2.log, ctx: rso2.ctx]) }
    assert outSo.contains('送信対象  SEND_ONLY=' + cond)
    skipIds.each { sid -> assert !outSo.contains(sid) : sid + ' leaked into start banner for ' + cond }
    // 立ち上がりの推移・判定: 担当 API のみで ◎ になり、他 API は一切出ない
    outSo = at(rso2, 70, { tick(rso2, 100); rso2.props.get('PERF_GATE').statusAt = 0L })
    assert outSo.contains('--- 立ち上がりの推移') && outSo.contains('負荷倍率 ' + catWord + ' ') && !outSo.contains('負荷倍率 ' + otherCat + ' ')
    skipIds.each { sid -> assert !outSo.contains(sid) : sid + ' leaked into startup monitor for ' + cond }
    String stSo = statusOf(rso2)
    assert stSo.contains('SEND_ONLY=' + cond)
    skipIds.each { sid -> assert !stSo.contains(sid) : sid + ' leaked into perf_status for ' + cond }
    outSo = at(rso2, 80, { tick(rso2, 100) })
    assert outSo.contains('◎ 立ち上がりの条件を満たしました')
    // steady 指示 → 定常期間の推移・集計 CSV も対象 API のみ
    flag(rso2, 'steady')
    outSo = at(rso2, 85)
    assert outSo.contains('★ 定常稼働に移行しました')
    outSo = at(rso2, 95, { tick(rso2, 100) })
    assert outSo.contains('--- 定常期間の推移')
    skipIds.each { sid -> assert !outSo.contains(sid) : sid + ' leaked into steady monitor for ' + cond }
    env.run(teardownName, [vars: rso2.vars, props: rso2.props, log: rso2.log, ctx: rso2.ctx])
    String sumSo = new File(base, 'res/perf_summary_' + rid + '.csv').getText('UTF-8')
    String minSo = new File(base, 'res/perf_minutely_' + rid + '.csv').getText('UTF-8')
    String cmdSo = new File(base, 'res/perf_report_cmds_' + rid + '.txt').getText('UTF-8')
    wantIds.each { wid -> assert sumSo.contains('"' + wid + '"') && minSo.readLines()[0].contains(wid) }
    skipIds.each { sid ->
        assert !sumSo.contains(sid) : sid + ' leaked into perf_summary for ' + cond
        assert !minSo.contains(sid) : sid + ' leaked into perf_minutely for ' + cond
        assert !cmdSo.contains(sid) : sid + ' leaked into perf_report_cmds for ' + cond
    }
    assert !rso2.log.lines.any { l -> skipIds.any { sid -> l.contains(sid) } } : 'excluded API leaked into log for ' + cond
}
println 'MANUAL SEND_ONLY OK'

// ---- 5b) perf_manual C01 初回コンパイル遅延時の t0 逆算（PERF_TOTAL_SEC ベース）と T01 の RAMPUP_SEC=0 初期タグ
def rt0 = start([PATTERN: 'P1', RESULT_DIR: '~/res', RUN_ID: 'man_t0chk', RAMPUP_SEC: '0', STARTUP_WAIT_SEC: '120', HOLD_SEC: '60'])
long totalSecM = Long.parseLong(rt0.props.getProperty('PERF_TOTAL_SEC'))
long schedStartM = System.currentTimeMillis() - 2500L
rt0.ctx.thread.endTime = schedStartM + totalSecM * 1000L
// T01: PERF_SCHED_ABS 未確定かつ RAMPUP_SEC=0 でも先頭区間（SETTLE）が付くこと
assert rt0.props.get('PERF_SCHED_ABS') == null
String firstPhM = rt0.props.get('PERF_SCHED_REL')[0].ph as String
assert firstPhM == 'SETTLE' : firstPhM
String initTagPh = tagOnly(rt0, schedStartM + 500L)
assert initTagPh == firstPhM : "expected $firstPhM, got $initTagPh"
capture { env.run(ctrlName, [vars: rt0.vars, props: rt0.props, log: rt0.log, ctx: rt0.ctx]) }
assert (rt0.props.get('PERF_T0') as long) == schedStartM : "expected $schedStartM, got ${rt0.props.get('PERF_T0')}"
println 'MANUAL T0 BACKCALC & RAMPUP0 TAG OK'

// ---- 6) コンソールに表示する文字（[監視]・[警告] の行）は Windows のコンソール（MS932）でも表せる
def shown = allOut.toString().readLines().findAll { it.contains('監視') || it.contains('[警告]') || it.startsWith('  ') || it.startsWith('=====') }
assert shown.size() > 50
shown.each { line -> assert Charset.forName('MS932').newEncoder().canEncode(line) : 'MS932 で表せない文字: ' + line }
println 'MANUAL HARNESS OK (' + mode + ')'
