// JMX の JSR223 スクリプトを、モックの JMeter 環境（vars / props / log / ctx / prev / sampleResult）で実行するハーネス。
// 使い方: groovy runner.groovy <JMX> <シナリオ.groovy> [シナリオの引数...]
//   シナリオには env（scripts: 要素名 → スクリプト、resolve: 共通変数の ${__P(名前,既定値)} を解決した vars、run: 実行）を渡す。
import javax.xml.parsers.DocumentBuilderFactory

// JMeter の変数（vars）の代わり: 変数名 → 値。反復の番号は常に 1
class MockVars {
    Map m = [:]
    String get(String k) { m[k] }
    void put(String k, String v) { m[k] = v }
    int getIteration() { 1 }
}
// JMeter のログ（log）の代わり: 出力した行を lines に残し、標準出力にも書く（シナリオがログの内容を確かめるため）
class MockLog {
    List lines = []
    void info(String s) { lines << ('INFO ' + s); println('INFO ' + s) }
    void warn(String s) { lines << ('WARN ' + s); println('WARN ' + s) }
    void error(String s, Throwable t = null) { lines << ('ERROR ' + s); println('ERROR ' + s) }
}
// JMeter のエンジンの代わり: stopTest が呼ばれたか（stopped）、即時停止か（now）を記録する。
// groups は実行中のスレッドグループ（JMeter 5.6.3 の StandardJMeterEngine の private な groups と同じ名前。C02 が読む）
// askThreadsToStop（実行中のリクエストの完了を待って停止する指示。perf_manual の C01 が使う）は asked に記録する
class MockEngine {
    boolean stopped = false
    boolean now = false
    boolean asked = false
    List groups = []
    void stopTest(boolean n) { stopped = true; now = n }
    void stopTest() { stopped = true }
    void askThreadsToStop() { asked = true }
}
// スレッドグループの代わり: 名前・計画のスレッド数・動作中（Active）・起動待ち（wait）の数
//   getNumberOfThreads = 動作中、numberOfActiveThreads = 作成済みで終了していない数（起動待ち + 動作中。JMeter の ThreadGroup と同じ）
//   allThreads はスレッド（MockThread）→ Java のスレッド（JMeter 5.6.3 の ThreadGroup の private な allThreads と同じ名前。perf_manual の C01 が
//   定常稼働の指示を受け付けたときに、各スレッドの終了時刻を設定し直す）
class MockThreadGroup {
    String name; int plan; int active = 0; int wait = 0
    Map allThreads = [:]
    String getName() { name }
    int getNumThreads() { plan }
    int getNumberOfThreads() { active }
    int numberOfActiveThreads() { active + wait }
}
// JMeter のスレッド（ctx.getThread()）の代わり: 終了予定時刻（スケジューラの終了時刻）だけを持つ
class MockThread { long endTime = 0L; long getEndTime() { endTime }; void setEndTime(long t) { endTime = t } }
// JMeter のコンテキスト（ctx）の代わり: getEngine() と getThread() を持つ
class MockCtx {
    MockEngine engine = new MockEngine()
    MockThread thread = new MockThread()
    MockEngine getEngine() { engine }
    MockThread getThread() { thread }
}
// サンプルの結果（prev / sampleResult）の代わり: ラベル・開始時刻・応答時間・成否・Latency・Connect
class MockResult {
    String label; long start; long time; boolean ok = true; long latency = 0; long connect = 0
    String getSampleLabel() { label }
    long getStartTime() { start }
    long getTime() { time }
    boolean isSuccessful() { ok }
    long getLatency() { latency }
    long getConnectTime() { connect }
}

// JMX を読み、JSR223 の要素のスクリプト（要素名 → スクリプト）と、共通変数（User Defined Variables。名前 → 値）を集める
def doc = DocumentBuilderFactory.newInstance().newDocumentBuilder().parse(new File(args[0]))
def scripts = [:]
def udv = [:]
def all = doc.getElementsByTagName('*')
for (int i = 0; i < all.getLength(); i++) {
    def e = all.item(i)
    if (e.getNodeName().startsWith('JSR223')) {
        def ps = e.getChildNodes()
        for (int j = 0; j < ps.getLength(); j++) {
            def p = ps.item(j)
            if (p.getNodeType() == 1 && p.getAttribute('name') == 'script') scripts[e.getAttribute('testname')] = p.getTextContent()
        }
    }
    if (e.getNodeName() == 'elementProp' && e.getAttribute('elementType') == 'Argument') {
        String n = null, v = null
        def ps = e.getChildNodes()
        for (int j = 0; j < ps.getLength(); j++) {
            def p = ps.item(j)
            if (p.getNodeType() != 1) continue
            if (p.getAttribute('name') == 'Argument.name') n = p.getTextContent()
            if (p.getAttribute('name') == 'Argument.value') v = p.getTextContent()
        }
        if (n != null) udv[n] = v
    }
}
def env = [scripts: scripts, udv: udv, MockVars: MockVars, MockLog: MockLog, MockCtx: MockCtx, MockResult: MockResult,
           MockThreadGroup: MockThreadGroup, MockThread: MockThread]
// ${__P(NAME,default)} を -J 相当の上書きと既定値で解決する（既定値の中の __time は固定値）
env.resolve = { Map overrides ->
    def vars = new MockVars()
    udv.each { k, v ->
        def m = (v =~ /^\$\{__P\(([A-Za-z0-9_.\-]+),(.*)\)\}$/)
        String val = v
        if (m.matches()) {
            String name = m.group(1), d = m.group(2)
            if (d.startsWith('${__time(')) d = '20260101_000000'
            val = overrides.containsKey(name) ? overrides[name] : d.replace('\\,', ',').replace('\\\\', '\\')
        }
        vars.put(k, val)
    }
    vars
}
// 要素名のスクリプトを、渡した変数（binding）で実行する（コンパイル結果は使い回す）
def compiled = [:]
env.run = { String name, Map binding ->
    if (!scripts.containsKey(name)) throw new IllegalArgumentException('script not found: ' + name + ' in ' + scripts.keySet())
    def s = compiled[name]
    if (s == null) {
        s = new GroovyShell().parse(scripts[name])
        compiled[name] = s
    }
    s.setBinding(new Binding(binding))
    s.run()
}
// シナリオ（args[1]）を、env と引数を渡して実行する
def scenario = new GroovyShell(new Binding([env: env, args: args])).parse(new File(args[1]))
scenario.run()
