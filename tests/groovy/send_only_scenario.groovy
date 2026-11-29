// perf 構成の JMX の送信対象の絞り込み（プロパティ SEND_ONLY）を、モックの JMeter 環境で確かめる（test_perf_scripts.py）。
//   S01: 条件（集計グループ / 負荷区分 / 集計グループ:負荷区分）に当てはまる API だけにスレッドを割り当てる。未指定の場合はすべての API
//   C01: 区間別レポートの作成コマンドに、送信対象の API だけを入れる
//   Z01: 送信対象の API だけを集計する（対象外の API の行・列を出力せず、小計・総合計にも含めない）
//   args[2]: send_stb4（input/stb4 の記入例: IN の計測 2・IN の背景 4・SF の背景 4）/
//            send_mixed（計測 API の集計グループが IN と SF に分かれ、集計グループなしの API もある API一覧）
//   システムプロパティ jmx.basedir: JMX のフォルダ（RESULT_DIR=~/res の出力先）
// 成功すると最後に「SEND ONLY OK」を出力する。
def mode = args.length > 2 ? args[2] : 'send_stb4'
File base = new File(System.getProperty('jmx.basedir'))
def setupName = 'S01_負荷パターン計算・スレッド数算出'
def ctrlName = 'C01_負荷倍率・ステージ更新'
def tagName = '共通_集計タグ付与（API_ID/CONTAINER/STAGE等）'
def aggName = '共通_API別・ステージ別集計（tearDownでCSV出力）'
def zName = 'Z01_API別・グループ別集計CSVの出力'

def runSetup = { Map ov ->
    def vars = env.resolve([RESULT_DIR: '~/res', RUN_ID: 'chk'] + ov)
    def props = new Properties()
    def log = env.MockLog.newInstance()
    def ctx = env.MockCtx.newInstance()
    env.run(setupName, [vars: vars, props: props, log: log, ctx: ctx])
    [vars: vars, props: props, log: log, ctx: ctx]
}
// スレッドを割り当てた API の番号（送信する API）・送信対象（sel）の API の番号・API ごとの算出方法
def sent = { r -> r.props.get('PERF_APIS').findAll { (it.threads as int) > 0 }.collect { it.id } }
def selected = { r -> r.props.get('PERF_APIS').findAll { it.sel }.collect { it.id } }
def modeOf = { r, String id -> r.props.get('PERF_APIS').find { it.id == id }.thMode }
def th = { r, String id -> r.props.getProperty('PERF_TH_' + id) }
def planText = { String runId -> new File(new File(base, 'res'), 'perf_plan_' + runId + '.txt').getText('UTF-8') }
def stoppedWith = { Map ov, String text ->
    def r = runSetup(ov)
    assert r.ctx.engine.stopped && r.ctx.engine.now
    assert r.log.lines.any { it.contains('PERF [入力エラー]') && it.contains(text) } : r.log.lines.findAll { it.contains('入力エラー') }
    assert r.props.stringPropertyNames().findAll { it.startsWith('PERF_TH_') }.every { r.props.getProperty(it) == '0' }
    true
}

if (mode == 'send_stb4') {
    def all = (1..10).collect { String.format('API%02d', it) }
    def inM = all[0..1], inB = all[2..5], sfB = all[6..9]

    // ---- 1) 未指定: すべての API が送信対象（これまでと同じ）。実行計画に「送信対象」の行は出力しない
    def r0 = runSetup([PATTERN: 'P1', RUN_ID: 'none'])
    assert !r0.ctx.engine.stopped
    assert sent(r0) == all && selected(r0) == all
    assert r0.props.getProperty('PERF_SEND_ONLY') == ''
    assert !planText('none').contains('送信対象')
    // 実行計画の見出しの行は、これまでと同じ（Excel レポートなどが読み取るため、書き方を変えない）
    def planLines = planText('none').readLines()
    ['==================== 性能試験 実行計画 ====================', 'パターン          : ', '負荷倍率（段階）  : ', 'Ramp-Up           : ',
     '総実行時間        : ', '計測APIの呼出方式 : ', '結果の出力先      : ', '--- 区間（T0 からの経過） ---'].eachWithIndex { String h, int i ->
        assert planLines[i].startsWith(h) : planLines[i]
    }
    def baseTh = all.collectEntries { [(it): th(r0, it)] }
    assert baseTh.API01 == '220' && baseTh.API04 == '10'
    // 値が空・区切り文字だけの場合も未指定と同じ
    ['', '  ', ',', ' , ; '].each { String v ->
        def r = runSetup([PATTERN: 'P1', SEND_ONLY: v])
        assert !r.ctx.engine.stopped && sent(r) == all && r.props.getProperty('PERF_SEND_ONLY') == ''
    }

    // ---- 2) 条件: 集計グループ / 負荷区分 / 集計グループ:負荷区分。並べた条件のどれかに当てはまる API だけを送信する
    def cases = [
        'IN'           : inM + inB,          // IN が設定されている API のみ
        'SF'           : sfB,                // SF が設定されている API のみ
        'M'            : inM,                // 負荷区分が計測の API のみ
        'B'            : inB + sfB,          // 負荷区分が背景の API のみ
        'IN:M'         : inM,                // IN の計測 API
        'IN:B'         : inB,                // IN の背景 API
        'SF:B'         : sfB,                // SF の背景 API
        'IN:M,SF:B'    : inM + sfB,
        'IN:B,SF:B'    : inB + sfB,
        'sf:b'         : sfB,                // 英字の大文字・小文字は区別しない
        'in'           : inM + inB,
        '計測'         : inM,                // 負荷区分は日本語でも指定できる
        'IN:背景'      : inB,
        'MEAS'         : inM,
        'bg'           : inB + sfB,
        '*:M'          : inM,                // * = すべて
        'SF:*'         : sfB,
        'IN:'          : inM + inB,
        ':B'           : inB + sfB,
        '*'            : all,
        'IN:M; SF:B'   : inM + sfB,          // 区切りは , ; / + 空白
        'IN:M/SF:B'    : inM + sfB,
        'IN:M+SF:B'    : inM + sfB,
        ' IN:M  SF:B ' : inM + sfB,
        ' M,IN:M,IN '  : inM + inB,          // 重なる条件は和集合
        'API01'        : ['API01'],          // 個別 API 番号での指定（計測 API #1 のみ）
        'api02'        : ['API02'],          // 英字の大文字・小文字は区別しない
        'API01,API03'  : ['API01', 'API03'], // 複数 API 番号の指定
        'API01_IN_計測_販売条件チェック': ['API01'] // ラベル完全一致での指定
    ]
    cases.each { String cond, List want ->
        def r = runSetup([PATTERN: 'P1', SEND_ONLY: cond])
        assert !r.ctx.engine.stopped : cond
        assert sent(r) == want : cond + ' → ' + sent(r)
        assert selected(r) == want : cond
        // 送信する API のスレッド数・送信量は未指定の場合と同じ。対象外の API は 0 スレッド・送信量 0・「対象外」
        all.each { String id ->
            if (id in want) {
                assert th(r, id) == baseTh[id] : cond + ' ' + id
                assert modeOf(r, id) == '自動'
            } else {
                assert th(r, id) == '0' && modeOf(r, id) == '対象外' : cond + ' ' + id
                assert (r.props.getProperty('PERF_RATE_' + id) as double) == 0d
            }
        }
        assert r.props.getProperty('PERF_CTRL_TH') == '1'
    }
    println 'SELECTION OK'

    // ---- 3) 実行計画（perf_plan）: 指定した場合だけ「送信対象」の行を出力し、対象外の API の行・番号は出力しない
    def rp = runSetup([PATTERN: 'P1', SEND_ONLY: 'IN:M, SF:B', RUN_ID: 'plan'])
    assert rp.props.getProperty('PERF_SEND_ONLY') == 'IN:M,SF:B'
    def plan = planText('plan')
    assert plan.contains('送信対象          : SEND_ONLY=IN:M,SF:B（対象 API のみを送信・集計）→ 対象 6 件: API01 API02 API07 API08 API09 API10\n')
    assert !plan.contains('対象外')
    inB.each { String id -> assert !plan.contains(id) : '対象外 API が実行計画に出力されました: ' + id }
    // 個別 API 指定（API01 のみ）: 計測倍率のみが出力され、他 API（API02〜API10）や背景倍率は出力されない
    def rp1 = runSetup([PATTERN: 'P1', SEND_ONLY: 'API01', RUN_ID: 'plan_api01'])
    def plan1 = planText('plan_api01')
    assert plan1.contains('送信対象          : SEND_ONLY=API01（対象 API のみを送信・集計）→ 対象 1 件: API01\n')
    assert plan1.contains('API01_IN_計測_販売条件チェック')
    assert !plan1.contains('背景倍率=')
    all.findAll { it != 'API01' }.each { String id -> assert !plan1.contains(id) : '対象外 API が plan_api01 に混入: ' + id }
    assert !rp1.log.lines.any { it.contains('API02') || it.contains('API03') }
    // 連続実行モード（MEAS_MODE=chain）で計測 API の一部（API01 のみ）はエラーで停止する
    assert stoppedWith([PATTERN: 'P1', MEAS_MODE: 'chain', SEND_ONLY: 'API01'], 'MEAS_MODE=chain（連続実行）では計測 API を 1 反復で順に送信するため')

    // ---- 4) 送信量による制御（APIxx_RATE_PH=0）・スレッド数の指定（APIxx_THREADS）は、送信対象の API にそのまま使える
    def rr = runSetup([PATTERN: 'P1', SEND_ONLY: 'IN', API03_RATE_PH: '0', API04_THREADS: '5', API07_THREADS: '9', API08_RATE_PH: '0'])
    assert !rr.ctx.engine.stopped
    assert sent(rr) == ['API01', 'API02', 'API04', 'API05', 'API06']
    assert modeOf(rr, 'API03') == '送信しない' && modeOf(rr, 'API04') == '指定' && th(rr, 'API04') == '5'
    assert modeOf(rr, 'API07') == '対象外' && th(rr, 'API07') == '0'          // 対象外の API は、スレッド数を指定しても起動しない
    assert modeOf(rr, 'API08') == '対象外'
    assert selected(rr) == inM + inB                                          // 送信量 0 の API も、集計の対象（これまでと同じ）
    // 対象外の API でも、送信量の値の誤りは入力エラーにする
    assert stoppedWith([PATTERN: 'P1', SEND_ONLY: 'IN', API07_RATE_PH: 'abc'], 'API07_RATE_PH=abc')

    // ---- 5) 条件の誤り: 当てはまる API が無い・負荷区分の語の誤りは、送信前に停止する
    assert stoppedWith([PATTERN: 'P1', SEND_ONLY: 'XX'], "SEND_ONLY の条件 'XX' に当てはまる API がありません（集計グループ: IN / SF ／")
    assert stoppedWith([PATTERN: 'P1', SEND_ONLY: 'IN,XX'], "SEND_ONLY の条件 'XX' に当てはまる API がありません")
    assert stoppedWith([PATTERN: 'P1', SEND_ONLY: 'SF:M'], "SEND_ONLY の条件 'SF:M' に当てはまる API がありません")
    assert stoppedWith([PATTERN: 'P1', SEND_ONLY: '-'], "SEND_ONLY の条件 '-' に当てはまる API がありません")
    assert stoppedWith([PATTERN: 'P1', SEND_ONLY: 'IN:Z'], "SEND_ONLY の条件 'IN:Z' の負荷区分 'Z' は M（計測）/ B（背景）のいずれかを指定してください")
    assert stoppedWith([PATTERN: 'P1', SEND_ONLY: 'M:IN'], "SEND_ONLY の条件 'M:IN' の負荷区分 'IN' は")
    assert stoppedWith([PATTERN: 'P1', SEND_ONLY: 'IN:M:B'], "SEND_ONLY の条件 'IN:M:B' の負荷区分 'M:B' は")

    // ---- 6) 連続実行モード（MEAS_MODE=chain）: 計測 API が送信対象なら M00 で送信し、対象外なら M00 も起動しない
    def rc1 = runSetup([PATTERN: 'P1', MEAS_MODE: 'chain', SEND_ONLY: 'M'])
    assert !rc1.ctx.engine.stopped
    assert rc1.props.getProperty('PERF_TH_M00') == '440' && th(rc1, 'API01') == '0' && modeOf(rc1, 'API01') == 'M00で実行'
    assert sent(rc1) == [] && selected(rc1) == inM
    def rc2 = runSetup([PATTERN: 'P1', MEAS_MODE: 'chain', SEND_ONLY: 'B'])
    assert !rc2.ctx.engine.stopped
    assert rc2.props.getProperty('PERF_TH_M00') == '0' && modeOf(rc2, 'API01') == '対象外' && modeOf(rc2, 'API02') == '対象外'
    assert sent(rc2) == inB + sfB
    def rc3 = runSetup([PATTERN: 'P1', MEAS_MODE: 'chain', SEND_ONLY: 'IN'])
    assert rc3.props.getProperty('PERF_TH_M00') == '440' && sent(rc3) == inB
    println 'INPUT CHECKS OK'

    // ---- 7) 通しの実行（短縮した P3）: 送信対象の API だけにサンプルを作り、集計 CSV が送信対象の API だけの集計になることを確かめる
    def simulate = { String cond, String runId ->
        def r = runSetup([PATTERN: 'P3', RAMPUP_SEC: '60', HOLD_SEC: '90', SETTLE_SEC: '20', STEP_RAMP_SEC: '30', RUN_ID: runId] +
                (cond == null ? [:] : [SEND_ONLY: cond]))
        assert !r.ctx.engine.stopped
        def props = r.props, vars = r.vars, log = r.log
        env.run(ctrlName, [vars: vars, props: props, log: log])
        long t0 = props.get('PERF_T0') as long
        def abs = props.get('PERF_SCHED_ABS')
        def apis = props.get('PERF_APIS')
        def effFactor = { Map a, long ts ->
            boolean isB = a.cat == '背景'
            def seg = abs.find { ts < (it.ea as long) }
            if (seg == null) return 0d
            double fa = (isB ? seg.fb0 : seg.fm0) as double, fz = (isB ? seg.fb1 : seg.fm1) as double
            double frac = Math.min(1d, Math.max(0d, (ts - (seg.sa as long)) / (double) ((seg.ea as long) - (seg.sa as long))))
            return seg.ph == 'RAMP' ? fa * frac : fa + (fz - fa) * frac
        }
        def rnd = new Random(1)
        def counts = [:]
        apis.each { a ->
            double rate = (a.rate as double) / 3600d
            if ((a.threads as int) <= 0 || rate <= 0d) return            // スレッドの無い API は 1 件も送信しない
            double acc = rnd.nextDouble()
            int n = 0
            for (long ms = 0; ms < 390000L; ms += 50L) {
                long ts = t0 + ms
                acc += rate * effFactor(a, ts) * 0.05d
                while (acc >= 1d) {
                    acc -= 1d
                    def s = env.MockResult.newInstance(label: a.label, start: ts, time: 20 + rnd.nextInt(60), ok: true, latency: 10, connect: 0)
                    def v = env.MockVars.newInstance()
                    env.run(tagName, [vars: v, props: props, prev: s, log: log])
                    env.run(aggName, [vars: v, props: props, sampleResult: s, log: log])
                    n++
                }
            }
            counts[a.id] = n
        }
        env.run(zName, [vars: vars, props: props, log: log])
        File res = new File(base, 'res')
        def lines = new File(res, 'perf_summary_' + runId + '.csv').getText('UTF-8').readLines()
        def hdr = lines[0].substring(1).split(',').toList()
        def rows = lines.drop(1).collect { l -> l.split(',', -1).toList().collect { it.replaceAll('^"|"$', '') } }
        def col = { List row, String name -> row[hdr.indexOf(name)] }
        [apis: apis, counts: counts, rows: rows, col: col, log: log,
         minutely: new File(res, 'perf_minutely_' + runId + '.csv').getText('UTF-8').readLines(),
         cmds: new File(res, 'perf_report_cmds_' + runId + '.txt').getText('UTF-8')]
    }
    def stage1 = { x, String type -> x.rows.findAll { x.col(it, 'PHASE') == 'EVAL' && x.col(it, 'STAGE_NO') == '1' && x.col(it, 'ROW_TYPE') == type }.collect { x.col(it, 'API_ID') } }
    def totalOf = { x -> x.rows.find { x.col(it, 'PHASE') == 'EVAL' && x.col(it, 'STAGE_NO') == '1' && x.col(it, 'API_ID') == 'TOTAL' } }
    def tps = { x, List ids -> x.apis.findAll { it.id in ids }.sum { (it.defRate as double) / 3600d } }

    // 未指定: すべての API の行と、これまでと同じ小計
    def xa = simulate(null, 'ALL')
    assert stage1(xa, 'API') == all
    assert stage1(xa, 'SUBTOTAL') == ['SUB_M', 'SUB_B_IN', 'SUB_B_SF', 'SUB_B', 'CONT_IN', 'CONT_SF', 'TOTAL']
    assert xa.minutely[0].substring(1) == 'MINUTE_NO,MINUTE_START,STAGE_NO,PHASE,' + (all + ['SUB_M', 'SUB_B_IN', 'SUB_B_SF', 'SUB_B', 'TOTAL']).join(',')
    assert Math.abs((xa.col(totalOf(xa), 'TARGET_TPS') as double) - tps(xa, all)) < 1e-3
    assert !xa.log.lines.any { it.contains('送信対象の絞り込み') }

    // IN の計測 API と SF の背景 API: 対象外（IN の背景 API）の行・列が無く、小計・総合計にも含まれない
    def x1 = simulate('IN:M,SF:B', 'SEL1')
    assert x1.counts.keySet().toList() == inM + sfB
    assert stage1(x1, 'API') == inM + sfB
    assert stage1(x1, 'SUBTOTAL') == ['SUB_M', 'SUB_B_SF', 'SUB_B', 'CONT_IN', 'CONT_SF', 'TOTAL']
    assert x1.rows.collect { x1.col(it, 'API_ID') }.intersect(inB).isEmpty()
    assert x1.minutely[0].substring(1) == 'MINUTE_NO,MINUTE_START,STAGE_NO,PHASE,' + (inM + sfB + ['SUB_M', 'SUB_B_SF', 'SUB_B', 'TOTAL']).join(',')
    def t1 = totalOf(x1)
    assert Math.abs((x1.col(t1, 'TARGET_TPS') as double) - tps(x1, inM + sfB)) < 1e-3
    assert x1.col(t1, 'JUDGE') == 'OK' && Math.abs(x1.col(t1, 'DEVIATION_PCT') as double) < 2.0
    def e1 = x1.rows.findAll { x1.col(it, 'PHASE') == 'EVAL' }
    assert e1.count { x1.col(it, 'JUDGE') == 'NG' } == 0 && e1.count { x1.col(it, 'JUDGE') == 'OK' } > 0
    // 総合計の件数 = 送信した API の件数の合計（全区間）
    assert x1.rows.findAll { x1.col(it, 'API_ID') == 'TOTAL' }.sum { x1.col(it, 'ACTUAL_COUNT') as long } == x1.counts.values().sum()
    // グループ計（CONT_IN）は IN の計測 API だけ、背景負荷の小計は SF だけ
    def g1 = x1.rows.find { x1.col(it, 'PHASE') == 'EVAL' && x1.col(it, 'STAGE_NO') == '1' && x1.col(it, 'API_ID') == 'CONT_IN' }
    assert Math.abs((x1.col(g1, 'TARGET_TPS') as double) - tps(x1, inM)) < 1e-3
    // 区間別レポートの作成コマンド: 送信対象の API のラベルだけ
    assert x1.cmds.contains('_EVAL_G_IN"') && x1.cmds.contains('_EVAL_G_SF"') && x1.cmds.contains('_EVAL_MEAS"') && x1.cmds.contains('_EVAL_BG"')
    assert !x1.cmds.contains('API03_IN_背景_') && x1.cmds.contains('API07_SF_背景_')
    assert x1.log.lines.any { it.contains('PERF 送信対象の絞り込み: SEND_ONLY=IN:M,SF:B（集計した API 6 件: API01 API02 API07 API08 API09 API10）') }
    assert !x1.log.lines.any { it.contains('API03') || it.contains('API04') || it.contains('対象外の') }

    // 計測 API 単体（API01 のみ / API02 のみ）: 担当 API のみが集計され、他の API の情報は CSV・コマンド・ログに一切出力されない
    ['API01', 'API02'].each { String targetId ->
        def xm = simulate(targetId, 'SEL_' + targetId)
        assert xm.counts.keySet().toList() == [targetId]
        assert stage1(xm, 'API') == [targetId]
        assert stage1(xm, 'SUBTOTAL') == ['SUB_M', 'CONT_IN', 'TOTAL']
        assert xm.minutely[0].substring(1) == 'MINUTE_NO,MINUTE_START,STAGE_NO,PHASE,' + targetId + ',SUB_M,TOTAL'
        assert Math.abs((xm.col(totalOf(xm), 'TARGET_TPS') as double) - tps(xm, [targetId])) < 1e-3
        assert xm.cmds.contains(targetId + '_IN_計測_') && !xm.cmds.contains('_EVAL_BG"')
        all.findAll { it != targetId }.each { String other ->
            assert !xm.cmds.contains(other) : other + ' leaked into cmds for ' + targetId
            assert !xm.log.lines.any { it.contains(other) } : other + ' leaked into log for ' + targetId
        }
    }

    // 背景 API だけ: 計測 API の行・小計（SUB_M）が無い
    def x2 = simulate('B', 'SEL2')
    assert stage1(x2, 'API') == inB + sfB
    assert stage1(x2, 'SUBTOTAL') == ['SUB_B_IN', 'SUB_B_SF', 'SUB_B', 'CONT_IN', 'CONT_SF', 'TOTAL']
    assert !x2.cmds.contains('_EVAL_MEAS"') && !x2.cmds.contains('API01_IN_計測_')
    assert Math.abs((x2.col(totalOf(x2), 'TARGET_TPS') as double) - tps(x2, inB + sfB)) < 1e-3

    // SF が設定されている API だけ: IN の API の行・小計・グループ計が無い
    def x3 = simulate('SF', 'SEL3')
    assert stage1(x3, 'API') == sfB && stage1(x3, 'SUBTOTAL') == ['SUB_B_SF', 'SUB_B', 'CONT_SF', 'TOTAL']
    assert x3.cmds.contains('_EVAL_G_SF"') && !x3.cmds.contains('_EVAL_G_IN"')
    println 'AGGREGATION OK'
} else {
    // send_mixed: API01 計測/IN・API02 計測/SF・API03 背景/SF・API04 背景/集計グループなし
    def all = ['API01', 'API02', 'API03', 'API04']
    def r0 = runSetup([PATTERN: 'P1'])
    assert !r0.ctx.engine.stopped && sent(r0) == all
    // 集計グループなしの API は - で指定する
    def cases = ['-': ['API04'], '-:B': ['API04'], 'SF': ['API02', 'API03'], 'IN,-': ['API01', 'API04'], 'SF:M': ['API02'], 'B': ['API03', 'API04'],
                 'M': ['API01', 'API02']]
    cases.each { String cond, List want ->
        def r = runSetup([PATTERN: 'P1', SEND_ONLY: cond])
        assert !r.ctx.engine.stopped : cond
        assert sent(r) == want : cond + ' → ' + sent(r)
    }
    assert stoppedWith([PATTERN: 'P1', SEND_ONLY: 'XX'], "SEND_ONLY の条件 'XX' に当てはまる API がありません（集計グループ: IN / SF / - ／")
    assert stoppedWith([PATTERN: 'P1', SEND_ONLY: '-:M'], "SEND_ONLY の条件 '-:M' に当てはまる API がありません")
    // 連続実行モード: 計測 API の一部だけが送信対象の場合は、送信前に停止する（M00 は 1 反復で計測 API を順に送るため）
    assert stoppedWith([PATTERN: 'P1', MEAS_MODE: 'chain', SEND_ONLY: 'IN'],
            'MEAS_MODE=chain（連続実行）では計測 API を 1 反復で順に送信するため、計測 API の一部だけを送信対象にすることはできません（SEND_ONLY の対象: API01 ／ 対象外: API02）')
    assert stoppedWith([PATTERN: 'P1', MEAS_MODE: 'chain', SEND_ONLY: 'SF'], 'SEND_ONLY の対象: API02 ／ 対象外: API01')
    // 計測 API がすべて送信対象・すべて対象外の場合は実行できる
    def rc1 = runSetup([PATTERN: 'P1', MEAS_MODE: 'chain', SEND_ONLY: 'M,-'])
    assert !rc1.ctx.engine.stopped && (rc1.props.getProperty('PERF_TH_M00') as int) > 0 && sent(rc1) == ['API04']
    def rc2 = runSetup([PATTERN: 'P1', MEAS_MODE: 'chain', SEND_ONLY: 'B'])
    assert !rc2.ctx.engine.stopped && rc2.props.getProperty('PERF_TH_M00') == '0' && sent(rc2) == ['API03', 'API04']
    def rc3 = runSetup([PATTERN: 'P1', MEAS_MODE: 'chain'])
    assert !rc3.ctx.engine.stopped && (rc3.props.getProperty('PERF_TH_M00') as int) > 0
    println 'MIXED OK'
}
println 'SEND ONLY OK (' + mode + ')'
