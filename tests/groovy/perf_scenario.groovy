// perf 構成の JMX の Groovy（S01 / C01 / T01 / L01 / Z01）を、モックの JMeter 環境で通しで実行して確かめる（test_perf_scripts.py）。
//   args[2]: stb4（input/stb4 の記入例。設計書の値と比べる）/ fixed（同じく BG_SCALE_MODE=fixed）/ sample（集計グループなし）/
//            bg（背景 API だけ。集計グループ X）
//   システムプロパティ jmx.basedir: JMX のフォルダ（RESULT_DIR=~/res の出力先）
// 成功すると最後に「PERF HARNESS OK」を出力する。
def mode = args.length > 2 ? args[2] : 'stb4'
File base = new File(System.getProperty('jmx.basedir'))
def setupName = 'S01_負荷パターン計算・スレッド数算出'
def ctrlName = 'C01_負荷倍率・ステージ更新'
def tagName = '共通_集計タグ付与（API_ID/CONTAINER/STAGE等）'
def aggName = '共通_API別・ステージ別集計（tearDownでCSV出力）'
def zName = 'Z01_API別・グループ別集計CSVの出力'

def runSetup = { Map ov ->
    def vars = env.resolve(ov)
    def props = new Properties()
    def log = env.MockLog.newInstance()
    def ctx = env.MockCtx.newInstance()
    env.run(setupName, [vars: vars, props: props, log: log, ctx: ctx])
    [vars: vars, props: props, log: log, ctx: ctx]
}
def ths = { Properties p -> def m = new TreeMap(); p.each { k, v -> if (k.toString().startsWith('PERF_TH_')) m[k.toString()] = v }; m }
def total = { Properties p -> ths(p).values().collect { it as int }.sum() + (p.getProperty('PERF_CTRL_TH') as int) }

// ---- 1) パターン別の総実行時間・スレッド数（STb4 設計書 3-6 / 3-7: P1 = 4200 秒・483 スレッド、P3 = 6600 秒・722 スレッド）
def expected = [P1: [4200, 483], P2: [11400, 483], P3: [6600, 722]]
expected.each { pat, exp ->
    def r = runSetup([PATTERN: pat, RESULT_DIR: '~/res', RUN_ID: 'chk'])
    assert !r.ctx.engine.stopped
    assert r.props.getProperty('PERF_TOTAL_SEC') == String.valueOf(exp[0])
    println "THREADS ${pat} total=${total(r.props)} ${ths(r.props)}"
    if (mode == 'stb4') {
        assert total(r.props) == exp[1]
        assert r.props.getProperty('PERF_TH_API01') == (pat == 'P3' ? '330' : '220')
    }
}
// ---- 2) 連続実行モード・入力誤り
def rc = runSetup([PATTERN: 'P1', MEAS_MODE: 'chain', RESULT_DIR: '~/res', RUN_ID: 'chk'])
if (mode == 'bg') {
    // 計測 API が 2 件未満のため連続実行モードは指定できない（入力誤りとして送信前に停止する）
    assert rc.ctx.engine.stopped && rc.log.lines.any { it.contains('MEAS_MODE=chain') }
} else {
    assert rc.props.getProperty('PERF_TH_API01') == '0' && rc.props.getProperty('PERF_TH_API02') == '0'
    assert (rc.props.getProperty('PERF_TH_M00') as int) > 0
}
if (mode == 'stb4') assert rc.props.getProperty('PERF_TH_M00') == '440'
def re = runSetup([PATTERN: 'P3', LOAD_FACTORS: '1.0,abc', HOLD_SEC: '0', RESULT_DIR: '~/res', RUN_ID: 'chk'])
assert re.ctx.engine.stopped && re.ctx.engine.now
assert re.props.getProperty('PERF_CTRL_TH') == '0' && re.props.getProperty('PERF_TOTAL_SEC') == '1'
assert ths(re.props).values().every { it == '0' }
assert re.log.lines.any { it.contains('PERF [入力エラー]') && it.contains('abc') }
assert runSetup([PATTERN: 'P9', RESULT_DIR: '~/res', RUN_ID: 'chk']).ctx.engine.stopped
assert runSetup([PATTERN: 'P1', API01_RATE_PH: 'NaN', RESULT_DIR: '~/res', RUN_ID: 'chk']).ctx.engine.stopped
def r0 = runSetup([PATTERN: 'P1', API01_RATE_PH: '0', RESULT_DIR: '~/res', RUN_ID: 'chk'])
assert !r0.ctx.engine.stopped && r0.props.getProperty('PERF_TH_API01') == '0'
println 'INPUT CHECKS OK'

// ---- 3) 短縮した P3 で通しの実行（送信量どおりのサンプルを作り、集計 CSV の判定を確かめる）
def ov = [PATTERN: 'P3', RAMPUP_SEC: '60', HOLD_SEC: '90', SETTLE_SEC: '20', STEP_RAMP_SEC: '30', RESULT_DIR: '~/res', RUN_ID: 'SIM']
if (mode == 'fixed') ov.BG_SCALE_MODE = 'fixed'
def r = runSetup(ov)
def props = r.props
assert props.getProperty('PERF_TOTAL_SEC') == '390'
def vars = r.vars
def log = r.log
// C00 の持続時間が始まった後に、C01 の初回コンパイルが完了した状況を再現する。
long scheduledStart = System.currentTimeMillis() - 2000L
r.ctx.thread.endTime = scheduledStart + 390000L
env.run(ctrlName, [vars: vars, props: props, log: log, ctx: r.ctx])
long t0 = props.get('PERF_T0') as long
def abs = props.get('PERF_SCHED_ABS')
assert t0 == scheduledStart
assert abs[-1].ea == r.ctx.thread.endTime
def apis = props.get('PERF_APIS')
File res = new File(base, 'res')
assert new File(res, 'perf_plan_SIM.txt').isFile()
assert new File(res, 'perf_windows_SIM.csv').getText('UTF-8').startsWith('﻿STAGE_NO,PHASE,')
def cmds = new File(res, 'perf_report_cmds_SIM.txt').getText('UTF-8')
assert cmds.contains('_EVAL_ALL"')
if (mode == 'stb4' || mode == 'fixed') assert cmds.contains('_EVAL_G_IN"') && cmds.contains('_EVAL_MEAS"') && cmds.contains("sample_filter='^(\\Q")
if (mode == 'bg') assert cmds.contains('_EVAL_G_X"') && !cmds.contains('_EVAL_MEAS"')
// 負荷倍率（C01）: 経過時間をずらして確かめる
def factorAt = { double sec ->
    long shift = (long) (sec * 1000) - (System.currentTimeMillis() - t0)
    def shifted = abs.collect { m -> def x = new LinkedHashMap(m); x.sa = (m.sa as long) - shift; x.ea = (m.ea as long) - shift; x }
    props.put('PERF_SCHED_ABS', shifted)
    props.put('PERF_T0', Long.valueOf(t0 - shift))
    env.run(ctrlName, [vars: vars, props: props, log: log])
    props.put('PERF_SCHED_ABS', abs)
    props.put('PERF_T0', Long.valueOf(t0))
    [props.getProperty('PERF_FACTOR_M') as double, props.getProperty('PERF_FACTOR_B') as double]
}
def f1 = factorAt(100), f2 = factorAt(165), f3 = factorAt(200), f4 = factorAt(380)
println "FACTORS t=100 ${f1} t=165 ${f2} t=200 ${f3} t=380 ${f4}"
assert Math.abs(f1[0] - 1.0) < 1e-6 && Math.abs(f2[0] - 1.125) < 0.02 && Math.abs(f3[0] - 1.25) < 1e-6 && Math.abs(f4[0] - 1.5) < 1e-6
assert Math.abs(f4[1] - (mode == 'fixed' ? 1.0 : 1.5)) < 1e-6
assert log.lines.any { it.contains('PERF ▶ ステージ3 EVAL') }

// サンプルの生成（RAMP はスレッドの順次起動による直線増加、TRANS は負荷倍率の直線補間）
def effFactor = { Map a, long ts ->
    boolean isB = a.cat == '背景'
    def seg = abs.find { ts < (it.ea as long) }
    if (seg == null) return 0d
    double fa = (isB ? seg.fb0 : seg.fm0) as double, fz = (isB ? seg.fb1 : seg.fm1) as double
    double frac = Math.min(1d, Math.max(0d, (ts - (seg.sa as long)) / (double) ((seg.ea as long) - (seg.sa as long))))
    return seg.ph == 'RAMP' ? fa * frac : fa + (fz - fa) * frac
}
int n = 0
def rnd = new Random(1)
apis.each { a ->
    double rate = (a.rate as double) / 3600d
    if (rate <= 0d) return
    double acc = rnd.nextDouble()
    for (long ms = 0; ms < 390000L; ms += 50L) {
        long ts = t0 + ms
        acc += rate * effFactor(a, ts) * 0.05d
        while (acc >= 1d) {
            acc -= 1d
            def s = env.MockResult.newInstance(label: a.label, start: ts, time: 20 + rnd.nextInt(60), ok: rnd.nextInt(500) != 0, latency: 10, connect: 0)
            def v = env.MockVars.newInstance()
            env.run(tagName, [vars: v, props: props, prev: s, log: log])
            assert v.get('API_ID') == a.id && v.get('CATEGORY') == a.cat
            env.run(aggName, [vars: v, props: props, sampleResult: s, log: log])
            n++
        }
    }
}
// API 以外のサンプル（OTHER）は集計しない。名前を変えた HTTP リクエストは番号の前方一致で判定する
def other = env.MockResult.newInstance(label: '[任意] Excelデータ読込 (JSR223 Sampler)', start: t0 + 1000, time: 5)
def ov2 = env.MockVars.newInstance()
env.run(tagName, [vars: ov2, props: props, prev: other, log: log])
assert ov2.get('API_ID') == 'OTHER' && ov2.get('PHASE') == 'RAMP'
env.run(aggName, [vars: ov2, props: props, sampleResult: other, log: log])
def renamed = env.MockResult.newInstance(label: apis[0].id + '_renamed', start: t0 + 400000, time: 5)
def rv = env.MockVars.newInstance()
env.run(tagName, [vars: rv, props: props, prev: renamed, log: log])
assert rv.get('API_ID') == apis[0].id && rv.get('PHASE') == 'END'
println "SAMPLES ${n}"
env.run(zName, [vars: vars, props: props, log: log])
def lines = new File(res, 'perf_summary_SIM.csv').getText('UTF-8').readLines()
assert lines[0].startsWith('﻿RUN_ID,PATTERN,STAGE_NO,PHASE')
def hdr = lines[0].substring(1).split(',').toList()
def rows = lines.drop(1).collect { l -> l.split(',', -1).toList().collect { it.replaceAll('^"|"$', '') } }
def col = { List row, String name -> row[hdr.indexOf(name)] }
def evals = rows.findAll { col(it, 'PHASE') == 'EVAL' }
def keys = evals.findAll { col(it, 'STAGE_NO') == '1' }.collect { col(it, 'API_ID') }
println "EVAL keys(stage1): ${keys}"
if (mode == 'sample') assert keys.takeRight(2) == ['SUB_M', 'TOTAL']
else if (mode == 'bg') assert keys.takeRight(4) == ['SUB_B_X', 'SUB_B', 'CONT_X', 'TOTAL'] && !keys.contains('SUB_M')
else assert keys.takeRight(7) == ['SUB_M', 'SUB_B_IN', 'SUB_B_SF', 'SUB_B', 'CONT_IN', 'CONT_SF', 'TOTAL']
int ok = evals.count { col(it, 'JUDGE') == 'OK' }, ng = evals.count { col(it, 'JUDGE') == 'NG' }
println "EVAL judge OK=${ok} NG=${ng} other=${evals.size() - ok - ng}"
assert ng == 0 && ok > 0
evals.findAll { col(it, 'JUDGE') == 'OK' }.each { assert Math.abs(col(it, 'DEVIATION_PCT') as double) < 2.0 }
def total1 = evals.find { col(it, 'STAGE_NO') == '1' && col(it, 'API_ID') == 'TOTAL' }
assert Math.abs((col(total1, 'TARGET_TPS') as double) - apis.sum { (it.rate as double) / 3600d }) < 1e-3
def minutely = new File(res, 'perf_minutely_SIM.csv').getText('UTF-8').readLines()
assert minutely.size() == 1 + 7
assert log.lines.any { it.contains('評価区間(EVAL)の判定結果') }
println 'PERF HARNESS OK (' + mode + ')'
