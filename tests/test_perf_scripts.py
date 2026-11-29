"""perf 構成の Groovy（S01 / C01 / T01 / L01 / D01 / Z01）を、モックの JMeter 環境で通しで実行して確かめる（JMeter 本体は使わない）。

Groovy の jar が必要です（次の順に探し、見つからない場合は skip）:
  環境変数 GROOVY_JAR（例: /opt/apache-jmeter-5.6.3/lib/groovy-3.0.20.jar）
  環境変数 JMETER_HOME の lib/groovy-<版>.jar
送信量どおりのサンプルを作って集計 CSV の判定（評価区間の ±5%）・負荷倍率・入力誤り時の停止・連続実行モードを確かめ、
input/stb4 の記入例では、設計書（STb4 全体パフォキャパ検証）のスレッド数・総実行時間と一致することを確かめます。
デバッグログ（D01。実行スクリプトの --debug = -JDEBUG_LOG）は、HTTP リクエストの結果（スタブ）から書く 1 行の形式を確かめます。
"""
import glob
import os
import shutil
import subprocess
import unittest
from pathlib import Path

from support import CORE as core, ROOT, quiet, workdir, write_csv

HERE = Path(__file__).resolve().parent / 'groovy'
JAVA = shutil.which('java')


# Groovy の jar を探す（環境変数 GROOVY_JAR → JMETER_HOME/lib の順。無ければ None）
def groovy_jar():
    if os.environ.get('GROOVY_JAR') and os.path.isfile(os.environ['GROOVY_JAR']):
        return os.environ['GROOVY_JAR']
    home = os.environ.get('JMETER_HOME')
    if home:
        found = sorted(glob.glob(os.path.join(home, 'lib', 'groovy-[0-9]*.jar')))
        if found:
            return found[-1]
    return None


GROOVY = groovy_jar()


@unittest.skipUnless(JAVA and GROOVY, 'Java と Groovy の jar（GROOVY_JAR または JMETER_HOME/lib）が必要です')
# perf 構成の JMX に埋め込んだ Groovy（S01 / C01 / T01 / L01 / D01 / Z01）を、モックの JMeter 環境で通しで実行する
class PerfScriptTests(unittest.TestCase):
    def run_scenario(self, td, jmx, mode, scenario='perf_scenario.groovy', done=None):
        classes = td / 'classes'
        if not classes.is_dir():
            # JMeter のクラスのスタブ（FileServer・HTTPSampleResult）
            subprocess.run([JAVA, '-cp', GROOVY, 'org.codehaus.groovy.tools.FileSystemCompiler', '-d', str(classes),
                            str(HERE / 'FileServer.groovy'), str(HERE / 'HTTPSampleResult.groovy')],
                           check=True, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        base = td / ('base_' + mode)
        base.mkdir()
        result = subprocess.run([JAVA, '-Dfile.encoding=UTF-8', '-Djmx.basedir=' + str(base),
                                 '-cp', GROOVY + os.pathsep + str(classes), 'groovy.ui.GroovyMain',
                                 str(HERE / 'runner.groovy'), str(jmx), str(HERE / scenario), mode],
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=600)
        out = result.stdout.decode('utf-8', 'replace')
        self.assertEqual(result.returncode, 0, out[-4000:])
        self.assertIn(done or ('PERF HARNESS OK (%s)' % mode), out)
        return out

    def test_stb4_sample_matches_the_design(self):
        with workdir() as td:
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(ROOT / 'input' / 'stb4' / 'api_definition_stb4.csv'),
                                                    'out': str(td / 'out')}), 0)
            jmx = td / 'out' / 'STb4_FullPerfCapa.jmx'
            out = self.run_scenario(td, jmx, 'stb4')
            self.assertIn('THREADS P1 total=483', out)
            self.assertIn('THREADS P3 total=722', out)
            self.run_scenario(td, jmx, 'fixed')

    def test_console_monitor(self):
        # 実行中の状況表示（C02）: コンソールの [監視] の行に、試験の開始・API 別の Active スレッド数（動作中）・起動待ち・終了・送信量と目標・
        # 動作中の API の数を表示し、全スレッドの起動（●）・予定の時刻（■）・定常状態への移行（★。全スレッドが起動済みで直近 30 秒の送信量が
        # 目標の ±5% 以内）・評価区間の開始（◆）・予定より早いスレッドの終了（[警告]）・送信間隔が長いための終了（* = 正常）・全区間の終わりを
        # 表示する。連続実行モード・送信しない API・MONITOR_SEC=0・入力誤り・表示の失敗が負荷の制御に影響しないことも確かめる
        with workdir() as td:
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(ROOT / 'input' / 'stb4' / 'api_definition_stb4.csv'),
                                                    'out': str(td / 'out')}), 0)
            out = self.run_scenario(td, td / 'out' / 'STb4_FullPerfCapa.jmx', 'stb4', 'monitor_scenario.groovy', 'MONITOR HARNESS OK (stb4)')
            for done in ('MONITOR INPUT OK', 'MONITOR TIMELINE OK', 'MONITOR CHAIN OK', 'MONITOR OFF OK', 'MONITOR ISOLATION OK'):
                self.assertIn(done, out)

    def test_manual_gate(self):
        # perf_manual 構成（定常稼働への移行を人が判断する）の S01 / C01 / C02: 入力の確認・計画（区間の上限・1 分値の配列・実行計画）、
        # 立ち上げの表示（API 別の Active スレッド数の推移・達成率・平均応答時間・使用率と、立ち上がりの判定 ◎ / △）、実行状況のファイル、
        # 定常稼働の指示（steady_<RUN_ID>.flag）による区間の確定・各スレッドの終了時刻・実行計画への追記・★、Ramp-Up の途中の指示、
        # P3 の段階増加、中止の指示・指示を待つ上限の超過、前の試験の指示のファイルを使わないこと、スレッドの終了時刻を設定できない場合、
        # 表示の失敗が制御に影響しないこと、共通の T01 / L01 / Z01 の集計（RAMP / SETTLE / EVAL）と、立ち上げの間に総実行時間を短い見通しに
        # した後で最初のサンプルを数えても、定常稼働の指示の後の分の 1 分値が 0 にならないこと（S01 が先に用意する配列）を確かめる
        with workdir() as td:
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(ROOT / 'input' / 'stb4' / 'api_definition_stb4.csv'),
                                                    'settings': str(ROOT / 'input' / 'stb4' / 'api_definition_stb4_manual_settings.csv'),
                                                    'out': str(td / 'out')}), 0)
            out = self.run_scenario(td, td / 'out' / 'STb4_FullPerfCapa.jmx', 'stb4', 'manual_scenario.groovy', 'MANUAL HARNESS OK (stb4)')
            for done in ('MANUAL INPUT OK', 'MANUAL TIMELINE OK', 'MANUAL DEFER OK', 'MANUAL STOP OK', 'MANUAL ISOLATION OK',
                         'MANUAL MINUTELY OK', 'MANUAL GUARD OK'):
                self.assertIn(done, out)

    def test_debug_log(self):
        # デバッグログ（D01）: 本番モード（DEBUG_LOG なし）は何も書かず、デバッグモードは 1 リクエスト 1 行（送信時刻 | OK / NG |
        # 名前 | メソッド URL | ステータス | レスポンスメッセージ | リクエストボディ | リクエストヘッダ | エラー）で書く。Z01 が合計件数を書いて閉じる。
        # 認可情報・Cookie・API キーなどのヘッダと URL の userinfo は *** にし、マスクする前の値はファイル・ログのどこにも書かない
        with workdir() as td:
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(ROOT / 'input' / 'stb4' / 'api_definition_stb4.csv'),
                                                    'out': str(td / 'out')}), 0)
            out = self.run_scenario(td, td / 'out' / 'STb4_FullPerfCapa.jmx', 'debug', 'debug_scenario.groovy', 'DEBUG LOG OK')
            self.assertIn('PRODUCTION MODE OK', out)
            self.assertIn('DEBUG MODE OK', out)

    def test_response_time_histogram_counts_do_not_overflow(self):
        # 応答時間の分布（L01 の区分ごとの件数）は long: 少ない件数のパーセンタイルは計算式どおり（これまでと同じ値）で、L01 の加算は
        # int の上限（2,147,483,647）を超えても負にならない。1 区分に 30 億件でも、API の行・小計（計測 API 計）・総合計の P50～P99 が
        # 負・空にならず、その区分の値になる
        with workdir() as td:
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(ROOT / 'input' / 'stb4' / 'api_definition_stb4.csv'),
                                                    'out': str(td / 'out')}), 0)
            out = self.run_scenario(td, td / 'out' / 'STb4_FullPerfCapa.jmx', 'stb4', 'histogram_scenario.groovy', 'HISTOGRAM OK')
            for done in ('HISTOGRAM SMALL COUNTS OK', 'HISTOGRAM L01 LONG OK'):
                self.assertIn(done, out)

    def test_access_token_keeps_the_previous_token_while_the_file_is_replaced(self):
        # アクセストークン読込（standard / perf 共通）: 読めたトークンは、ファイルが無い・空の間（更新でファイルを作り直す間・*.token を
        # 入れ替える間）も使い続け、新しい内容を置くと次の API から切り替わる。一度も読めていない場合だけ空。ほかのファイルのトークンと混ざらない
        with workdir() as td:
            write_csv(td / 'api.csv', [['URL', 'メソッド'], ['http://127.0.0.1:1/a', 'GET']])
            write_csv(td / 'set.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF'], ['access_token_dir', 'tok']])
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'api.csv'), 'settings': str(td / 'set.csv'),
                                                    'out': str(td / 'out')}), 0)
            out = self.run_scenario(td, td / 'out' / 'api_test.jmx', 'token', 'token_scenario.groovy', 'TOKEN OK')
            for done in ('TOKEN KEEP OK', 'TOKEN FIRST READ OK', 'TOKEN GLOB OK'):
                self.assertIn(done, out)

    def test_sample_api_list_without_groups(self):
        with workdir() as td:
            write_csv(td / 'perf_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['access_token_dir', 'tok']])
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(ROOT / 'input' / 'api_definition.csv'), 'settings': str(td / 'perf_settings.csv'),
                                                    'out': str(td / 'out')}), 0)
            self.run_scenario(td, td / 'out' / 'api_test.jmx', 'sample')

    def test_background_apis_only(self):
        with workdir() as td:
            write_csv(td / 'bg.csv', [['No', 'URL', 'メソッド', '負荷区分', '送信量(件/時)', '集計グループ'],
                                      ['1', 'https://x.test/a', 'GET', '背景', '7200', 'X'], ['2', 'https://x.test/b', 'GET', 'B', '3600', 'X']])
            write_csv(td / 'bg_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'bg.csv'), 'out': str(td / 'out')}), 0)
            self.run_scenario(td, td / 'out' / 'api_test.jmx', 'bg')

    def test_send_only_selects_the_apis_to_send_and_to_summarize(self):
        # 送信対象の絞り込み（プロパティ SEND_ONLY）: 集計グループ（IN / SF）・負荷区分（M = 計測 / B = 背景）・その組み合わせ（IN:M など）の
        # 条件に当てはまる API だけにスレッドを割り当て（S01）、その API だけを集計する（Z01）。未指定の場合は、すべての API（これまでと同じ）
        with workdir() as td:
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(ROOT / 'input' / 'stb4' / 'api_definition_stb4.csv'),
                                                    'out': str(td / 'out')}), 0)
            out = self.run_scenario(td, td / 'out' / 'STb4_FullPerfCapa.jmx', 'send_stb4', 'send_only_scenario.groovy', 'SEND ONLY OK (send_stb4)')
            for done in ('SELECTION OK', 'INPUT CHECKS OK', 'AGGREGATION OK'):
                self.assertIn(done, out)
            # 計測 API の集計グループが分かれている API一覧・集計グループなしの API（- で指定）・連続実行モードで一部だけを対象にした場合の停止
            write_csv(td / 'mixed.csv', [['No', 'URL', 'メソッド', '負荷区分', '送信量(件/時)', '集計グループ'],
                                         ['1', 'https://x.test/a', 'GET', '計測', '3600', 'IN'], ['2', 'https://x.test/b', 'GET', '計測', '3600', 'SF'],
                                         ['3', 'https://x.test/c', 'GET', '背景', '7200', 'SF'], ['4', 'https://x.test/d', 'GET', '背景', '7200', '']])
            write_csv(td / 'mixed_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'mixed.csv'), 'out': str(td / 'mixed')}), 0)
            out = self.run_scenario(td, td / 'mixed' / 'api_test.jmx', 'send_mixed', 'send_only_scenario.groovy', 'SEND ONLY OK (send_mixed)')
            self.assertIn('MIXED OK', out)


if __name__ == '__main__':
    unittest.main()
