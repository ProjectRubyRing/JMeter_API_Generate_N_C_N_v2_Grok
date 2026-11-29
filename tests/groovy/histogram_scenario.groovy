// 応答時間の分布（L01 の区分ごとの件数）と、Z01 の集計 CSV のパーセンタイル（P50 / P90 / P95 / P99）を、モックの JMeter 環境で確かめる
// （test_perf_scripts.py）。
//   1) 少ない件数: 計算式（件数 n に対し ceil(p/100*n) 番目。10 秒以上は 10ms 刻みの区間の上端、60 秒以上は 60000ms。最大値を超えない）の値
//   2) 区分の件数が int の上限（2,147,483,647）を超える: L01 の加算が負にならない（区分ごとの件数は long）
//   3) 1 区分に 30 億件: API の行・小計（計測 API 計）・総合計の行のパーセンタイルが負・空にならず、その区分の代表値になる
//   args[2]: stb4（input/stb4 の記入例を perf 構成で生成した JMX）。成功すると最後に「HISTOGRAM OK」を出力する。
def setupName = 'S01_負荷パターン計算・スレッド数算出'
def ctrlName = 'C01_負荷倍率・ステージ更新'
def tagName = '共通_集計タグ付与（API_ID/CONTAINER/STAGE等）'
def aggName = '共通_API別・ステージ別集計（tearDownでCSV出力）'
def zName = 'Z01_API別・グループ別集計CSVの出力'
File base = new File(System.getProperty('jmx.basedir'))

// 1 回の試験: S01 → C01（基準時刻 T0 と区間を確定）。集計 CSV は RESULT_DIR=~/res の perf_summary_<RUN_ID>.csv
def start = { String runId ->
    def vars = env.resolve([PATTERN: 'P1', RAMPUP_SEC: '60', HOLD_SEC: '120', SETTLE_SEC: '20', RESULT_DIR: '~/res', RUN_ID: runId])
    def props = new Properties()
    def log = env.MockLog.newInstance()
    def ctx = env.MockCtx.newInstance()
    env.run(setupName, [vars: vars, props: props, log: log, ctx: ctx])
    assert !ctx.engine.stopped
    env.run(ctrlName, [vars: vars, props: props, log: log])
    [vars: vars, props: props, log: log, ctx: ctx]
}
// サンプル 1 件を T01（集計タグ）→ L01（集計）に渡す
def sample = { Map r, String label, long ts, long ms ->
    def s = env.MockResult.newInstance(label: label, start: ts, time: ms, ok: true, latency: 1, connect: 0)
    def v = env.MockVars.newInstance()
    env.run(tagName, [vars: v, props: r.props, prev: s, log: r.log])
    env.run(aggName, [vars: v, props: r.props, sampleResult: s, log: r.log])
    v.get('PHASE')
}
// 集計 CSV のステージ1・評価区間（EVAL）の行: API_ID → 列名 → 値
def evalRows = { String runId ->
    def lines = new File(base, 'res/perf_summary_' + runId + '.csv').getText('UTF-8').readLines()
    def hdr = lines[0].substring(1).split(',').toList()
    def rows = [:]
    lines.drop(1).each { l ->
        def cols = l.split(',', -1).toList().collect { it.replaceAll('^"|"$', '') }
        def m = [:]
        hdr.eachWithIndex { h, i -> m[h] = cols[i] }
        if (m.PHASE == 'EVAL' && m.STAGE_NO == '1') rows[m.API_ID] = m
    }
    rows
}
def pcts = { Map row -> [row.P50_MS, row.P90_MS, row.P95_MS, row.P99_MS] }

// ---- 1) 少ない件数（10 件）: 5 番目 = 50 / 9 番目 = 12,345ms（10ms 刻みの区間 12,340～12,349 の上端 12,349）/
//         10 番目 = 70,000ms（60 秒以上は 60,000）。最小・最大はそのまま
def r1 = start('PCT')
def ev1 = r1.props.get('PERF_SCHED_ABS').find { it.ph == 'EVAL' && (it.no as int) == 1 }
def m1 = r1.props.get('PERF_APIS').find { it.cat == '計測' }
[10L, 20L, 30L, 40L, 50L, 60L, 70L, 80L, 12345L, 70000L].each { long ms -> assert sample(r1, m1.label as String, (ev1.sa as long) + 1000L, ms) == 'EVAL' }
env.run(zName, [vars: r1.vars, props: r1.props, log: r1.log])
def rows1 = evalRows('PCT')
[m1.id, 'SUB_M', 'TOTAL'].each { id ->
    def row = rows1[id]
    assert row != null && row.ACTUAL_COUNT == '10' && row.MIN_MS == '10' && row.MAX_MS == '70000' : id + ' ' + row
    assert pcts(row) == ['50', '12349', '60000', '60000'] : id + ' ' + pcts(row)
}
println 'HISTOGRAM SMALL COUNTS OK'

// ---- 2) L01: 区分の件数が int の上限を超えても負にならない（30ms の区分に 2,147,483,647 件を置き、1 件加える）
def r2 = start('BIG')
def ev2 = r2.props.get('PERF_SCHED_ABS').find { it.ph == 'EVAL' && (it.no as int) == 1 }
def meas = r2.props.get('PERF_APIS').findAll { it.cat == '計測' }
assert meas.size() == 2
def agg = r2.props.get('PERF_AGG')
long IMAX = Integer.MAX_VALUE
Object[] c1 = [new long[8], new long[15001], meas[0].label] as Object[]
long[] st1 = (long[]) c1[0]
long[] h1 = (long[]) c1[1]
st1[0] = IMAX; st1[2] = IMAX * 30L; st1[3] = 30L; st1[4] = 30L; h1[30] = IMAX
agg.put(meas[0].id + '|1|EVAL', c1)
assert sample(r2, meas[0].label as String, (ev2.sa as long) + 1000L, 30L) == 'EVAL'
long got30 = h1[30]
long gotN = st1[0]
assert got30 == IMAX + 1L && got30 > 0L && gotN == IMAX + 1L : 'L01 の区分の件数 ' + got30 + ' / 件数 ' + gotN
println 'HISTOGRAM L01 LONG OK'

// ---- 3) 1 区分に 30 億件（計測 API の 1 件目は 30ms、2 件目は 45ms）: API の行はその区分の値。
//         小計・総合計は区分の件数を足して 60 億件（半分ずつ 30ms と 45ms）になり、P50 = 30 / P90～P99 = 45
long BIG = 3000000000L
st1[0] = BIG; st1[2] = BIG * 30L; h1[30] = BIG
Object[] c2 = [new long[8], new long[15001], meas[1].label] as Object[]
long[] st2 = (long[]) c2[0]
long[] h2 = (long[]) c2[1]
st2[0] = BIG; st2[2] = BIG * 45L; st2[3] = 45L; st2[4] = 45L; h2[45] = BIG
agg.put(meas[1].id + '|1|EVAL', c2)
env.run(zName, [vars: r2.vars, props: r2.props, log: r2.log])
def rows2 = evalRows('BIG')
assert rows2[meas[0].id].ACTUAL_COUNT == '3000000000' && pcts(rows2[meas[0].id]) == ['30', '30', '30', '30'] : rows2[meas[0].id]
assert rows2[meas[1].id].ACTUAL_COUNT == '3000000000' && pcts(rows2[meas[1].id]) == ['45', '45', '45', '45'] : rows2[meas[1].id]
['SUB_M', 'TOTAL'].each { id ->
    def row = rows2[id]
    assert row.ACTUAL_COUNT == '6000000000' && row.MIN_MS == '30' && row.MAX_MS == '45' : id + ' ' + row
    assert pcts(row) == ['30', '45', '45', '45'] : id + ' ' + pcts(row)
}
println 'HISTOGRAM OK'
