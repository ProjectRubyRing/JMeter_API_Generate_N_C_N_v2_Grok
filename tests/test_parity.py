"""Python / PowerShell / bash の各実装が、同じ入力から同じファイルを出力することの確認（CLI 経由）。"""
import re
import shutil
import unittest
import xml.etree.ElementTree as ET
import zipfile

from support import (CORE as core, ROOT, RUNTIMES, cli, comparable_files, merge_args, option, prop, samplers, workdir,
                     write_csv, write_xlsx)

FIXTURES = ROOT / 'tests' / 'fixtures'


# 各実装（Python / PowerShell / bash）で同じコマンドを実行し、出力が一致することを確かめるテストの共通部分
class ParityCase(unittest.TestCase):
    def run_all(self, td, make_args, expect_rc=0, prepare=None):
        """各実装で実行し、出力フォルダの内容を返す（実装間で一致することを確認）。"""
        results = {}
        for rt in RUNTIMES:
            out = td / rt
            out.mkdir()
            if prepare:
                prepare(out)
            rc, log = cli(rt, *make_args(rt, out), cwd=out)
            self.assertEqual(rc, expect_rc, '%s: %s' % (rt, log))
            results[rt] = comparable_files(out)
        first = RUNTIMES[0]
        for rt in RUNTIMES[1:]:
            self.assertEqual(sorted(results[rt]), sorted(results[first]), rt)
            for name in results[first]:
                self.assertEqual(results[rt][name], results[first][name], '%s と %s で %s が違います' % (first, rt, name))
        return results[first]


# リポジトリに置いているサンプル（input/・output/・docs/）が、現在のツールの出力と一致すること
class SampleTests(ParityCase):
    def test_checked_in_samples_are_current(self):
        # output/ のサンプルは input/ のテンプレートから生成したもの（xlsx / csv のどちらからでも同じ）
        checked_in = comparable_files(ROOT / 'output')
        with workdir() as td:
            for src in ('api_definition.xlsx', 'api_definition.csv'):
                folder = td / src.replace('.', '_')
                folder.mkdir()
                files = self.run_all(folder, lambda rt, out: ['generate', '-i', ROOT / 'input' / src, '-o', out])
                for name in ('api_test.jmx', 'api_test_linux_cmd.txt', 'warmup/api_test_targets.txt', 'warmup/warmup.sh',
                             'warmup/warmup.bat', 'warmup/warmup.ps1'):
                    # テストプランのコメントには入力ファイル名が入る（xlsx / csv の違い以外は同じ）
                    got = files[name].replace('入力: ' + src, '入力: api_definition.xlsx')
                    self.assertEqual(got, checked_in[name], src + ' → ' + name)

    def test_checked_in_perf_sample_is_current(self):
        # output/stb4/ は input/stb4/ の記入例（perf 構成）から生成したもの
        # data/*.csv はボディ用 10 件と、API ごとのヘッダ用 10 件。
        checked_in = comparable_files(ROOT / 'output' / 'stb4')
        with workdir() as td:
            files = self.run_all(td, lambda rt, out: ['generate', '-i', ROOT / 'input' / 'stb4' / 'api_definition_stb4.csv', '-o', out])
        self.assertEqual(sorted(files), sorted(checked_in))
        self.assertEqual(len([n for n in files if n.startswith('data/')]), 20)
        for name in files:
            self.assertEqual(files[name], checked_in[name], name)

    def test_checked_in_perf_manual_sample_is_current(self):
        # output/stb4_manual/ は input/stb4/ の記入例を perf_manual 構成（定常稼働への移行を人が判断する。
        # 設定は input/stb4/api_definition_stb4_manual_settings.csv）で生成したもの
        checked_in = comparable_files(ROOT / 'output' / 'stb4_manual')
        with workdir() as td:
            files = self.run_all(td, lambda rt, out: ['generate', '-i', ROOT / 'input' / 'stb4' / 'api_definition_stb4.csv',
                                                      '-s', ROOT / 'input' / 'stb4' / 'api_definition_stb4_manual_settings.csv', '-o', out])
        self.assertEqual(sorted(files), sorted(checked_in))
        for name in files:
            self.assertEqual(files[name], checked_in[name], name)
        # perf 構成のサンプルと同じファイル構成で、違うのは perf_manual 用の JMX（S01・C01・C02 など）・負荷パターン・実行スクリプト・手順書だけ
        perf = comparable_files(ROOT / 'output' / 'stb4')
        self.assertEqual(sorted(files), sorted(perf))
        stem = 'STb4_FullPerfCapa'
        preset_bats = ['run/run_%s_helper_%s_%s.bat' % (stem, lbl, pat)
                       for lbl, _so, pat in core.PERF['files']['run_helper_bat_presets']]
        self.assertEqual(sorted(n for n in files if files[n] != perf[n]), sorted(
            [stem + '.jmx', stem + '_linux_cmd.txt', stem + '_windows_cmd.txt', 'props/%s_env.properties' % stem] +
            ['props/%s_%s.properties' % (stem, p) for p in ('p0_smoke', 'p1_peak', 'p2_longrun', 'p3_step')] +
            ['run/run_%s.%s' % (stem, ext) for ext in ('sh', 'bat', 'ps1')] +
            ['run/run_%s_helper.%s' % (stem, ext) for ext in ('sh', 'bat')] +
            preset_bats))
        # JMX: perf 構成と同じ要素（スレッドグループ・HTTP リクエスト・集計・後処理など）を持ち、名前が違うのは C01・C02 だけ
        names = lambda text: re.findall(r'testname="([^"]*)"', text)
        manual, base = names(files[stem + '.jmx']), names(perf[stem + '.jmx'])
        self.assertEqual(len(manual), len(base))
        self.assertEqual([(a, b) for a, b in zip(base, manual) if a != b],
                         [(core.PERF['names']['ctrl_script'], core.PERF_MANUAL['names']['ctrl_script']),
                          (core.PERF['names']['monitor_script'], core.PERF_MANUAL['names']['monitor_script'])])
        self.assertIn('STARTUP_WAIT_SEC=3600', files['props/%s_env.properties' % stem])
        self.assertIn('steady', files['run/run_%s.sh' % stem])

    def test_templates_and_manual_are_current(self):
        with workdir() as td:
            files = self.run_all(td, lambda rt, out: ['init', '-o', out / 'input'])
            checked_in = comparable_files(ROOT / 'input')
            for name in ('api_definition.xlsx', 'api_definition.csv', 'api_definition_settings.csv', 'openapi_config.csv',
                         'api_definition_headers.csv', 'api_definition_patterns.csv'):
                self.assertEqual(files['input/' + name], checked_in[name], name)
        with workdir() as td:
            files = self.run_all(td, lambda rt, out: ['manual', '-o', out / 'docs'])
            checked_in = comparable_files(ROOT / 'docs')
            for name in ('JMeter_Usage_Guide.md', 'JMeter_Usage_Guide.xlsx'):
                self.assertEqual(files['docs/' + name], checked_in[name], name)


# generate（Excel / CSV / OpenAPI・--split・perf 構成・データファイル）の出力が実装間で一致すること
class GenerateTests(ParityCase):
    def test_dry_run_without_update_leaves_output_untouched(self):
        with workdir() as td:
            out = td / 'out'
            out.mkdir()
            original = out / 'api_test.jmx'
            original.write_bytes(b'existing plan')
            for rt in RUNTIMES:
                args = ['generate', '-i', ROOT / 'input/api_definition.xlsx', '-f', option(rt, 'dry-run')]
                for folder in (out, td / 'new'):
                    rc, log = cli(rt, *args, '-o', folder)
                    self.assertNotEqual(rc, 0, log)
                self.assertEqual(list(out.iterdir()), [original])
                self.assertEqual(original.read_bytes(), b'existing plan')
                self.assertFalse((td / 'new').exists())

    def test_openapi_features(self):
        spec = FIXTURES / 'openapi_features.json'
        with workdir() as td:
            files = self.run_all(td, lambda rt, out: ['generate', '-i', spec, '-o', out, option(rt, 'seed'), '42',
                                                      option(rt, 'use-examples')])
        self.assertIn('features-api.jmx', files)
        with workdir() as td:
            self.run_all(td, lambda rt, out: ['generate', '-i', spec, '-o', out, option(rt, 'seed'), '7',
                                              option(rt, 'required-only')])

    def test_servers_with_settings_and_connection_overrides(self):
        spec = FIXTURES / 'openapi_features.json'
        with workdir() as td:
            write_csv(td / 'settings.csv', [['設定キー', '設定値'], ['base_url', 'https://override.test/base']])
            write_csv(td / 'oa.csv', [['設定キー', '設定値'], ['HOST', 'configured.test']])
            for mode, extra, hosts in (
                    ('definition', [], {'/v1/query': 'localhost', '/up/upload': 'files.example.com', '/x/xml': 'xml.example.com'}),
                    ('settings', ['-s', td / 'settings.csv'], {'/base/query': 'override.test', '/base/upload': 'override.test'}),
                    ('connection', ['-c', td / 'oa.csv'], {'/v1/query': 'configured.test', '/up/upload': 'configured.test'})):
                (td / mode).mkdir()
                self.run_all(td / mode, lambda rt, out: ['generate', '-i', spec, '-o', out, option(rt, 'seed'), '1'] + extra)
                jmx = td / mode / RUNTIMES[0] / 'features-api.jmx'
                root = ET.parse(str(jmx)).getroot()
                udv = dict((prop(a, 'Argument.name'), prop(a, 'Argument.value'))
                           for a in root.findall('.//Arguments/collectionProp/elementProp'))
                found = {}
                for s in samplers(jmx):
                    var = prop(s, 'HTTPSampler.domain')[2:-1]               # ${HOST_2} → HOST_2
                    host = udv[var].split(',', 1)[1][:-2]                    # ${__P(HOST_2,files.example.com)} → files.example.com
                    found[prop(s, 'HTTPSampler.path').split('?')[0]] = host
                for path, host in hosts.items():
                    with self.subTest(mode=mode, path=path):
                        self.assertEqual(found.get(path), host)

    def test_split_and_reserved_names(self):
        with workdir() as td:
            write_csv(td / 'api.csv', [['No', 'URL', 'メソッド'], ['1', 'https://example.test/a', 'GET'],
                                       ['1', 'https://example.test/b', 'GET']])
            (td / 'out').mkdir()
            files = self.run_all(td / 'out', lambda rt, out: ['generate', '-i', td / 'api.csv', '-o', out, '-n', 'CON.jmx',
                                                              option(rt, 'split')])
            self.assertEqual(sorted(n for n in files if n.endswith('.jmx')), ['_CON_API01.jmx', '_CON_API01_2.jmx'])

    def test_perf_structure_from_table_and_openapi(self):
        # perf 構成（設定 jmx_structure = perf）: JMX・props/・run/・Linux 用のコマンドが各実装で一致する
        # 先頭の計測 API は無効（連続実行モードの送信量の制御は、次の有効な計測 API に置く）
        rows = [['No', 'API名', 'URL', 'メソッド', 'リクエストボディ', '待機時間(ms)', '負荷区分', '送信量(件/時)', '集計グループ', 'データファイル', '有効'],
                ['1', '計測A', 'https://a.test/x', 'POST', '{"k":"${V}"}', '100', '計測', '7200.5', 'IN', 'data/A.tsv', 'N'],
                ['2', "計測'B", 'https://a.test/y', 'GET', '', '', '', '', 'IN', '', ''],
                ['3', '背景C', 'https://b.test:8443/z', 'GET', '', '', '背景', '36', 'SF', 'data/C.csv', ''],
                ['4', '計測D', 'https://a.test/w', 'GET', '', '', 'm', '10', 'SF', 'data/D.tsv', 'Y']]
        settings = [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['access_token_dir', 'tok'],
                    ['user_variables', 'ENV=ステージ'], ['test_plan_name', '性能 試験']]
        with workdir() as td:
            write_csv(td / 'api.csv', rows)
            write_xlsx(td / 'api.xlsx', [('API一覧', rows)])
            write_csv(td / 'settings.csv', settings)
            for name, extra in (('csv', []), ('xlsx', []), ('split', None)):
                (td / name).mkdir()
                src = td / ('api.xlsx' if name == 'xlsx' else 'api.csv')
                files = self.run_all(td / name, lambda rt, out: ['generate', '-i', src, '-s', td / 'settings.csv', '-o', out] +
                                     (extra if extra is not None else [option(rt, 'split')]))
                stems = ['api_test'] if extra is not None else ['api_test_API01', 'api_test_API02', 'api_test_API03', 'api_test_API04']
                for stem in stems:
                    expected_run = [
                        stem + '.jmx', stem + '_linux_cmd.txt', stem + '_windows_cmd.txt',
                        'props/%s_env.properties' % stem, 'props/%s_p3_step.properties' % stem,
                        'run/run_%s.sh' % stem, 'run/run_%s_helper.sh' % stem,
                        'run/run_%s.bat' % stem, 'run/run_%s.ps1' % stem, 'run/run_%s_helper.bat' % stem,
                    ] + ['run/run_%s_helper_%s_%s.bat' % (stem, lbl, pat)
                         for lbl, _so, pat in core.PERF['files']['run_helper_bat_presets']]
                    for f in expected_run:
                        self.assertIn(f, files, name)
                self.assertFalse([n for n in files if n.endswith('.base.json')], name)
            write_csv(td / 'oa.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF']])
            (td / 'oa').mkdir()
            files = self.run_all(td / 'oa', lambda rt, out: ['generate', '-i', FIXTURES / 'openapi_features.json', '-s', td / 'oa.csv',
                                                             '-o', out, option(rt, 'seed'), '3'])
            self.assertIn('props/features-api_env.properties', files)
            self.assertIn('features-api_windows_cmd.txt', files)

    def test_perf_data_files_are_created_or_checked_the_same(self):
        # perf 構成のデータファイル列: 無いファイルはひな形を作成し（内容を比較）、あるファイルは変えずに形式を確かめる（表示を比較）
        rows = [['No', 'API名', 'URL', 'メソッド', 'クエリパラメータ', 'ボディ形式', 'リクエストボディ', 'JSON抽出', '負荷区分', 'データファイル'],
                ['1', 'a', 'https://a.test/a', 'POST', 'q=${KEYWORD}', 'json', '${A_BODY}', 'ID=$.id', '計測', 'data/new_a.csv'],
                ['2', 'b', 'https://a.test/b', 'GET', 'id=${ID}&n=${NAME}', '', '', '', '背景', 'data/new_b.tsv'],
                ['3', 'c', 'https://a.test/c', 'GET', '', '', '', '', '背景', 'data/ok.tsv'],
                ['4', 'd', 'https://a.test/d', 'GET', '', '', '', '', '背景', 'data/bad.tsv'],
                ['5', 'e', 'https://a.test/e', 'GET', '', '', '', '', '背景', 'data/bad.csv'],
                ['6', 'f', 'https://a.test/f', 'GET', '', '', '', '', '背景', 'data/sjis.tsv'],
                ['7', 'g', 'https://a.test/g', 'GET', '', '', '', '', '背景', 'data\\win.tsv'],
                ['8', 'h', 'https://a.test/h', 'GET', '', '', '', '', '背景', '${DIR}/x.tsv'],
                ['9', 'i', 'https://a.test/i', 'GET', '', '', '', '', '背景', 'data/bad.tsv']]
        existing = {'ok.tsv': b'\xef\xbb\xbfX\tY\r\n1\t2\r\n', 'bad.tsv': b'A\tA\t\tB C\n1\n\n', 'bad.csv': b'A,B\n{"a":1}\n"x\n',
                    'sjis.tsv': b'A\n\x82\xa0\n'}
        pm, E, fill = core.PERF['msg'], core.PERF['data_file']['errors'], core.fill

        def problem(name, ids, *details):
            return ['[WARN] ' + fill(pm['data_problem'], {'PATH': './data/' + name, 'IDS': ids, 'DETAIL': d}) for d in details]
        expected = (
            ['[INFO] ' + fill(pm['data_created'], {'PATH': './data/new_a.csv', 'IDS': 'API01', 'VARS': 'KEYWORD, A_BODY', 'N': '5'}),
             '[INFO] ' + fill(pm['data_created'], {'PATH': './data/new_b.tsv', 'IDS': 'API02', 'VARS': 'NAME', 'N': '5'}),     # ID は抽出した値
             '[INFO] ' + fill(pm['data_checked'], {'PATH': './data/ok.tsv', 'IDS': 'API03', 'VARS': 'X, Y', 'N': '1'})] +
            problem('bad.tsv', 'API04, API09', fill(E['header_empty'], {'COLS': '3'}), fill(E['header_dup'], {'NAMES': '「A」'}),
                    fill(E['header_char'], {'NAMES': '「B C」'}), fill(E['blank'], {'LINES': '3 行目'}),
                    fill(E['columns'], {'N': '4', 'LINES': '2 行目'})) +
            problem('bad.csv', 'API05', fill(E['quote'], {'LINES': '2 行目'}), fill(E['unclosed'], {'LINE': '3'})) +
            problem('sjis.tsv', 'API06', E['encoding']) +
            ['[WARN] ' + fill(pm['data_backslash'], {'PATH': 'data/win.tsv', 'IDS': 'API07'}),    # 表示の \ は / にそろえて比較
             '[INFO] ' + fill(pm['data_created'], {'PATH': './data/win.tsv', 'IDS': 'API07', 'VARS': 'API07_DATA', 'N': '5'}),
             '[INFO] ' + fill(pm['data_skip'], {'PATH': '${DIR}/x.tsv', 'IDS': 'API08'})])
        with workdir() as td:
            write_csv(td / 'api.csv', rows)
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            files = {}
            for rt in RUNTIMES:
                out = td / rt
                (out / 'data').mkdir(parents=True)
                for name, data in existing.items():
                    (out / 'data' / name).write_bytes(data)
                rc, log = cli(rt, 'generate', '-i', td / 'api.csv', '-o', '.', cwd=out)
                self.assertEqual(rc, 0, '%s: %s' % (rt, log))
                # [INFO] / [WARN] の行だけを比べる（最後に表示する移送ガイドにも「データファイル」という語があるため）
                lines = [x.rstrip('\r').replace('\\', '/') for x in log.split('\n') if x.startswith('[') and 'データファイル' in x]
                self.assertEqual(lines, [x.replace('\\', '/') for x in expected], rt)
                for name, data in existing.items():
                    self.assertEqual((out / 'data' / name).read_bytes(), data, '%s: %s' % (rt, name))    # 既にあるファイルは変えない
                files[rt] = comparable_files(out)
        for rt in RUNTIMES[1:]:
            self.assertEqual(files[rt], files[RUNTIMES[0]], rt)
        self.assertEqual(files[RUNTIMES[0]]['data/new_a.csv'].split('\n')[:2],
                         ['KEYWORD,A_BODY', 'KEYWORD-000001,"{""_sample"":""A-000001"",""_note"":""REPLACE_WITH_REAL_REQUEST_JSON""}"'])

    def test_perf_request_body_values_become_data_file_variables_the_same(self):
        # リクエストボディに記入した値（ボディ形式ごと）→ データファイルの変数（APIxx_項目名・連番）と、JMX からの参照・表示が同じこと
        rows = [['No', 'API名', 'URL', 'メソッド', 'ボディ形式', 'リクエストボディ', '負荷区分', 'データファイル'],
                ['1', 'j', 'https://a.test/j', 'POST', 'json',
                 '{\n "user": {"id": "u001", "名前": "山田"},\n "a\\\\b": 1.5e2, "ok": true, "none": null, "empty": "", "esc\\u00e9\\ud83d": "q\\"t",\n'
                 ' "items": [{"code": "A1", "tags": ["x", "y"]}, {"code": "B2"}], "nested": [[1, 2], []]\n}',
                 '計測', 'data/j.tsv'],
                ['2', 'x', 'https://a.test/x', 'POST', 'xml',
                 '<?xml version="1.0"?>\n<!DOCTYPE r [<!ENTITY e "x">]>\n<s:r xmlns:s="urn:s" xsi:nil="false" id="R1">\n <it n="1"><v> 1 </v></it>\n'
                 ' <it n="2"><v>a &amp; b, "c"</v><!-- c --></it>\n <m>a\nb</m><e/>\n</s:r>', '計測', 'data/x.csv'],
                ['3', 'f', 'https://a.test/f', 'POST', 'form', 'a=1&b=x y\nb=z\nd=%41%42\n日本=語\ne=\\', '背景', 'data/f.tsv'],
                ['4', 'm', 'https://a.test/m', 'POST', 'multipart', 'f=%E6%97%A5', '背景', 'data/m.tsv'],
                ['5', 'r', 'https://a.test/r', 'PUT', 'raw', '  C:\\tmp\n\tx  ', '背景', 'data/r.tsv'],
                ['6', 'r2', 'https://a.test/r2', 'PUT', 'raw', '  C:\\tmp\n\tx  ', '背景', 'data/r2.csv'],
                ['7', 'bad', 'https://a.test/b', 'POST', 'json', '{"a": 1,\n "b": [1, 2}', '背景', 'data/b.tsv'],
                ['8', 'deep', 'https://a.test/d', 'POST', 'xml', '<a>' * 65 + '</a>' * 65, '背景', 'data/d.tsv'],
                ['9', 'old', 'https://a.test/o', 'POST', 'json', '{"a": 1, "b": "x"}', '背景', 'data/old.tsv'],
                ['10', 'sh', 'https://a.test/s', 'POST', 'auto', '[{"a": 1}, {"a": 2}]', '背景', 'data/j.tsv'],
                ['11', 'skip', 'https://a.test/k', 'POST', 'json', '{"a": [1]}', '背景', '${DIR}/k.tsv']]
        with workdir() as td:
            write_csv(td / 'api.csv', rows)
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                                ['user_variables', 'API01_ok=1']])
            files, logs = {}, {}
            for rt in RUNTIMES:
                out = td / rt
                (out / 'data').mkdir(parents=True)
                (out / 'data' / 'old.tsv').write_bytes(b'API09_a\n5\n')
                rc, log = cli(rt, 'generate', '-i', td / 'api.csv', '-o', '.', cwd=out)
                self.assertEqual(rc, 0, '%s: %s' % (rt, log))
                # 表示の比較では、実行環境で変わる部分をそろえる（ファイルの内容は下でそのまま比べる）:
                #   パスの区切り（Windows の PowerShell は \）、コンソールのコードページで表せない文字
                #   （Windows の cp932 では、変数名 API01_escé_ の é が e や ? になる）
                logs[rt] = [re.sub(r'(API01_esc)[^_]_', r'\1?_', x.rstrip('\r').replace('\\', '/'))
                            for x in log.split('\n') if x.startswith('[') and ('データファイル' in x or 'リクエストボディ' in x)]
                files[rt] = comparable_files(out)
        for rt in RUNTIMES[1:]:
            self.assertEqual(logs[rt], logs[RUNTIMES[0]], rt)
            self.assertEqual(sorted(files[rt]), sorted(files[RUNTIMES[0]]), rt)
            for name in files[RUNTIMES[0]]:
                self.assertEqual(files[rt][name], files[RUNTIMES[0]][name], '%s: %s' % (rt, name))
        got = files[RUNTIMES[0]]
        self.assertEqual(got['data/j.tsv'].split('\n')[0].split('\t'), [
            'API01_user_id', 'API01_user_名前', 'API01_a_b', 'API01_ok_2', 'API01_none', 'API01_empty', 'API01_esc\u00e9_', 'API01_items_1_code',
            'API01_items_1_tags_1', 'API01_items_1_tags_2', 'API01_items_2_code', 'API01_nested_1_1', 'API01_nested_1_2', 'API10_1_a',
            'API10_2_a'])
        self.assertEqual(got['data/old.tsv'], 'API09_a\n5\n')
        log = '\n'.join(logs[RUNTIMES[0]])
        for text in ('API05_BODY', 'API07: ', 'API08: ', 'API09_b', '${DIR}/k.tsv'):
            self.assertIn(text, log)

    def test_invalid_inputs_fail_without_jmx(self):
        with workdir() as td:
            (td / 'bad.csv').write_text('URL,メソッド,リクエストボディ\nhttps://example.test,POST,"open\n', encoding='utf-8')
            (td / 'bad.json').write_text('{"openapi": "3.0.3", "paths": ', encoding='utf-8')
            write_xlsx(td / 'f.xlsx', [('API一覧', [['URL', 'メソッド'], ['https://example.test/a', 'GET']])])
            with zipfile.ZipFile(str(td / 'f.xlsx')) as z:
                entries = [(i.filename, z.read(i.filename)) for i in z.infolist()]
            with zipfile.ZipFile(str(td / 'formula.xlsx'), 'w') as z:
                for name, data in entries:
                    if name == 'xl/worksheets/sheet1.xml':
                        data = re.sub(rb'<c r="A2"([^>]*?) t="s"([^>]*)><v>\d+</v></c>', rb'<c r="A2"\1\2><f>1+1</f></c>', data)
                    z.writestr(name, data)
            for name in ('bad.csv', 'bad.json', 'formula.xlsx'):
                (td / name.replace('.', '_')).mkdir()
                files = self.run_all(td / name.replace('.', '_'), lambda rt, out: ['generate', '-i', td / name, '-o', out],
                                     expect_rc=1)
                self.assertFalse([n for n in files if n.endswith('.jmx')], name)

    def test_custom_error_assertion_parity(self):
        # カスタムエラー有効 / カスタムエラー文字列（カンマ区切り・\, エスケープ・${変数}）の
        # standard / perf 構成・差分更新（-u）が各実装（Python / PowerShell / bash）で完全一致すること
        rows = [
            ['No', 'API名', 'URL', 'メソッド', '期待ステータス', 'カスタムエラー有効', 'カスタムエラー文字列', '負荷区分', '送信量(件/時)', 'データファイル'],
            ['1', 'first', 'https://a.test/one', 'GET', '200', 'Y', r'ERROR,エラー,BAD\,CODE,${ERR_WORD}', '計測', '3600', 'data/one.tsv'],
            ['2', 'second', 'https://a.test/two', 'GET', '200', 'N', 'FATAL,SYSTEM_ERROR', '背景', '1800', ''],
            ['3', 'third', 'https://a.test/three', 'GET', '200', '', 'AUTO_ON', '背景', '1800', ''],
            ['4', 'plain', 'https://a.test/four', 'GET', '200', '', '', '背景', '1800', ''],
        ]
        with workdir() as td:
            write_csv(td / 'api.csv', rows)
            write_xlsx(td / 'api.xlsx', [('API一覧', rows)])
            write_csv(td / 'std_settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            write_csv(td / 'perf_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            for name, src, cfg in (('std_csv', td / 'api.csv', td / 'std_settings.csv'),
                                   ('std_xlsx', td / 'api.xlsx', td / 'std_settings.csv'),
                                   ('perf_csv', td / 'api.csv', td / 'perf_settings.csv'),
                                   ('perf_xlsx', td / 'api.xlsx', td / 'perf_settings.csv')):
                (td / name).mkdir()
                files = self.run_all(td / name, lambda rt, out, s=src, c=cfg: ['generate', '-i', s, '-s', c, '-o', out])
                self.assertIn('JSR223Assertion', files['api_test.jmx'], name)
                self.assertIn('-JCUSTOM_ERROR=', files['api_test_linux_cmd.txt'], name)
                self.assertIn('-JAPI01_CUSTOM_ERROR=', files['api_test_linux_cmd.txt'], name)
                self.assertIn('-JAPI02_CUSTOM_ERROR=', files['api_test_linux_cmd.txt'], name)
                self.assertIn('-JAPI03_CUSTOM_ERROR=', files['api_test_linux_cmd.txt'], name)
                self.assertNotIn('-JAPI04_CUSTOM_ERROR=', files['api_test_linux_cmd.txt'], name)
                if name.startswith('perf_'):
                    self.assertIn('#CUSTOM_ERROR=', files['props/api_test_env.properties'], name)
                    self.assertIn('#API01_CUSTOM_ERROR=true', files['props/api_test_env.properties'], name)
                    self.assertIn('#API02_CUSTOM_ERROR=false', files['props/api_test_env.properties'], name)
                    self.assertIn('#API03_CUSTOM_ERROR=true', files['props/api_test_env.properties'], name)
                    self.assertIn('ERR_WORD', files['data/one.tsv'], name)
            # 差分更新（-u）でカスタムエラー有効/文字列を変更したときも実装間で一致すること
            rows_v2 = [rows[0], rows[1],
                       ['2', 'second', 'https://a.test/two', 'GET', '200', 'Y', 'UPDATED_ERR', '背景', '1800', ''],
                       rows[3], rows[4]]
            write_csv(td / 'api_v2.csv', rows_v2)

            def prepare_update(out):
                rc, log = cli('python', 'generate', '-i', td / 'api.csv', '-s', td / 'std_settings.csv', '-o', out, cwd=out)
                self.assertEqual(rc, 0, log)
            (td / 'upd').mkdir()
            ufiles = self.run_all(td / 'upd', lambda rt, out: ['generate', '-i', td / 'api_v2.csv', '-s', td / 'std_settings.csv',
                                                               option(rt, 'update'), out / 'api_test.jmx'], prepare=prepare_update)
            self.assertIn('true|${__P(API02_CUSTOM_ERROR,)}|${__P(CUSTOM_ERROR,)}|UPDATED_ERR', ufiles['api_test.jmx'])


    def test_perf_warmup_settings_are_written_the_same(self):
        # 設定 warmup_target_file / warmup_request_file（実行スクリプトが開始前に実行するウォームアップ）: props/ の env.properties への書き方
        # （引用符を外す・\ と日本語のエスケープ・空欄は # 付きの記入例）と、generate の表示（実行すること・無いファイルの警告）が各実装で一致する
        pm, fill = core.PERF['msg'], core.fill
        rows = [['No', 'API名', 'URL', 'メソッド', '負荷区分'], ['1', 'a', 'https://a.test/a', 'GET', '計測']]
        cases = (('target_only', 'perf', 'warmup/api_test_targets.txt', '',
                  ['WARMUP_TARGET_FILE=warmup/api_test_targets.txt', '#WARMUP_REQUEST_FILE=warmup/requests.txt'],
                  ['[INFO] ' + fill(pm['warmup_on'], {'FILES': '対象の一覧 warmup/api_test_targets.txt'})]),
                 ('both', 'perf_manual', '"C:\\jm test\\ウォームアップ.txt"', ' warmup/requests.txt ',
                  ['WARMUP_TARGET_FILE=C:\\\\jm test\\\\' + ''.join('\\u%04X' % ord(c) for c in 'ウォームアップ') + '.txt',
                   'WARMUP_REQUEST_FILE=warmup/requests.txt'],
                  ['[INFO] ' + fill(pm['warmup_on'], {'FILES': '対象の一覧 C:\\jm test\\ウォームアップ.txt ／ リクエストファイル warmup/requests.txt'}),
                   '[WARN] ' + fill(pm['warmup_missing'], {'WHAT': pm['warmup_what_target'], 'PATH': core._resolve_data('C:\\jm test\\ウォームアップ.txt', '.'),
                                                           'KEY': 'warmup_target_file'}),
                   '[WARN] ' + fill(pm['warmup_missing'], {'WHAT': pm['warmup_what_request'], 'PATH': core._resolve_data('warmup/requests.txt', '.'),
                                                           'KEY': 'warmup_request_file'})]),
                 ('none', 'perf', '', '', ['#WARMUP_TARGET_FILE=warmup/api_test_targets.txt', '#WARMUP_REQUEST_FILE=warmup/requests.txt'], []),
                 ('standard', 'standard', 'warmup/api_test_targets.txt', '', [], ['[INFO] ' + pm['warmup_standard']]))
        with workdir() as td:
            write_csv(td / 'api.csv', rows)
            for name, structure, target, request, props, messages in cases:
                with self.subTest(name):
                    write_csv(td / (name + '.csv'), [['設定キー', '設定値'], ['jmx_structure', structure], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                                     ['warmup_target_file', target], ['warmup_request_file', request]])
                    files = {}
                    for rt in RUNTIMES:
                        out = td / name / rt
                        out.mkdir(parents=True)
                        rc, log = cli(rt, 'generate', '-i', td / 'api.csv', '-s', td / (name + '.csv'), '-o', '.', cwd=out)
                        self.assertEqual(rc, 0, '%s: %s' % (rt, log))
                        # ウォームアップの設定の [INFO] / [WARN] の行（Windows のパスの \ は / にそろえて比べる）
                        lines = [x.rstrip('\r').replace('\\', '/') for x in log.split('\n')
                                 if x.startswith(('[INFO] ウォームアップ: ', '[WARN] ウォームアップの', '[INFO] 設定 warmup_'))]
                        self.assertEqual(lines, [x.replace('\\', '/') for x in messages], rt)
                        files[rt] = comparable_files(out)
                    for rt in RUNTIMES[1:]:
                        self.assertEqual(files[rt], files[RUNTIMES[0]], rt)
                    if props:
                        env = files[RUNTIMES[0]]['props/api_test_env.properties'].split('\n')
                        for line in props:
                            self.assertIn(line, env)
                    else:
                        self.assertNotIn('props/api_test_env.properties', files[RUNTIMES[0]])


# add-curl で追記した CSV / Excel が実装間で一致すること
class AddCurlTests(ParityCase):
    def test_multiple_commands_into_csv_and_xlsx(self):
        with workdir() as td:
            (td / 'curl.txt').write_text(
                "curl 'https://api.example.test/a?x=1&y=a+b' -H 'accept: application/json' ;\n"
                "curl 'https://api.example.test/b' -H 'content-type: application/json' --data-raw '{\"k\":\"v\"}' ;\n"
                "curl -u user:pass -F 'title=日本 語' -F 'memo=50%' https://api.example.test/c | jq .\n", encoding='utf-8')

            def prepare(out):
                shutil.copy(str(ROOT / 'input' / 'api_definition.csv'), str(out))
                shutil.copy(str(ROOT / 'input' / 'api_definition.xlsx'), str(out))
            for ext in ('csv', 'xlsx'):
                (td / ext).mkdir()
                self.run_all(td / ext, lambda rt, out: ['add-curl', '-i', out / ('api_definition.' + ext),
                                                        option(rt, 'curl-file'), td / 'curl.txt'], prepare=prepare)
                for rt in RUNTIMES:
                    # 元のファイルは 1 回の実行で 1 つだけ退避する（.bak は名前に日時を含むため比較の対象外）
                    self.assertEqual(len(list((td / ext / rt).glob('api_definition.%s.*.bak' % ext))), 1, rt)
            rows = core.parse_csv(core.read_text(str(td / 'csv' / RUNTIMES[0] / 'api_definition.csv'))[0])
            self.assertEqual([r[4] for r in rows[-3:]], ['https://api.example.test/a', 'https://api.example.test/b',
                                                          'https://api.example.test/c'])
            self.assertEqual([r[0] for r in rows[-3:]], ['5', '6', '7'])

    def test_add_curl_eol_and_encoding_parity(self):
        """CR / LF / CRLF（末尾改行あり/なし）・引用符内改行・UTF-8 BOM/CP932/UTF-16 の追記結果が全ランタイムでバイト一致すること。"""
        base_header = 'No,URL,メソッド,リクエストボディ'
        base_row = '1,https://a.test/0,GET,"q1\nq2"'
        for name, eol, trailing, enc, bom in (
            ('cr_trail', '\r', True, 'utf-8', False),
            ('cr_notrail', '\r', False, 'utf-8', False),
            ('lf_notrail', '\n', False, 'utf-8', False),
            ('crlf_bom', '\r\n', True, 'utf-8', True),
            ('cp932_cr', '\r', False, 'cp932', False),
            ('utf16le_cr', '\r', True, 'utf-16-le', True),
        ):
            with self.subTest(case=name), workdir() as td:
                prefix = b''
                if bom:
                    prefix = b'\xef\xbb\xbf' if enc == 'utf-8' else b'\xff\xfe'
                orig = prefix + (base_header + eol + base_row + (eol if trailing else '')).encode(enc)
                expected = orig + (('' if trailing else eol) + '2,https://a.test/1,GET,' + eol).encode(enc)
                for rt in RUNTIMES:
                    d = td / rt
                    d.mkdir()
                    p = d / 'api.csv'
                    p.write_bytes(orig)
                    rc, log = cli(rt, 'add-curl', '-i', p, option(rt, 'curl'), 'curl https://a.test/1', cwd=d)
                    self.assertEqual(rc, 0, '%s: %s' % (rt, log))
                    self.assertEqual(p.read_bytes(), expected, '%s: バイト列が一致しません' % rt)
                    baks = list(d.glob('api.csv.*.bak'))
                    self.assertEqual(len(baks), 1, rt)
                    self.assertEqual(baks[0].read_bytes(), orig, rt)


# generate -u（差分更新）の結果が実装間で一致すること
class UpdateTests(ParityCase):
    def test_update_keeps_gui_changes_and_applies_definition_changes(self):
        with workdir() as td:
            rows = [['No', 'API名', 'URL', 'メソッド', 'クエリパラメータ'],
                    ['1', 'search', 'https://example.test/search', 'GET', 'q=a'],
                    ['2', 'remove', 'https://example.test/item', 'DELETE', 'id=1']]
            write_csv(td / 'v1.csv', rows)
            write_csv(td / 'v2.csv', rows[:2] + [['2', 'remove', 'https://example.test/item', 'DELETE', 'id=2'],
                                                 ['3', 'add', 'https://example.test/add', 'POST', '']])

            def prepare(out):
                rc, log = cli('python', 'generate', '-i', td / 'v1.csv', '-o', out, cwd=out)
                self.assertEqual(rc, 0, log)
                jmx = out / 'api_test.jmx'
                # JMeter GUI での変更の代わり: API01 のパスを書き換える
                jmx.write_text(jmx.read_text(encoding='utf-8').replace('>/search<', '>/search-gui<'), encoding='utf-8')
            files = self.run_all(td, lambda rt, out: ['generate', '-i', td / 'v2.csv', option(rt, 'update'), out / 'api_test.jmx'],
                                 prepare=prepare)
            jmx = td / RUNTIMES[0] / 'api_test.jmx'
            paths = [prop(s, 'HTTPSampler.path') for s in samplers(jmx)]
            self.assertEqual(paths, ['/search-gui', '/item?id=2', '/add'])
            self.assertIn('api_test.jmx.base.json', files)


# merge（複数の JMX・--split の出力・--per-api）の結果が実装間で一致すること
class MergeTests(ParityCase):
    def test_merge_output_cannot_replace_an_explicit_input(self):
        with workdir() as td:
            write_csv(td / 'api.csv', [['URL', 'メソッド'], ['https://example.test/', 'GET']])
            rc, log = cli('python', 'generate', '-i', td / 'api.csv', '-o', td)
            self.assertEqual(rc, 0, log)
            base, first, second = [td / name for name in ('api_test.jmx', 'one.jmx', 'two.jmx')]
            content = base.read_bytes()
            first.write_bytes(content)
            second.write_bytes(content)
            for rt in RUNTIMES:
                for target in (base, first):
                    rc, log = cli(rt, 'merge', '-t', base, '-n', target.name, *merge_args(rt, [first, second]))
                    self.assertNotEqual(rc, 0, log)
                    self.assertIn('出力先', log)
                    self.assertEqual(target.read_bytes(), content)
                self.assertFalse(list(td.glob('*.bak')))

    def test_merge_openapi_jmx_into_table_jmx(self):
        spec = FIXTURES / 'openapi_features.json'
        with workdir() as td:
            # 従来形式の merge を検証するため、可変ヘッダのサイドカーは付けない。
            # 新形式の明示的な拒否は test_api_data で確認する。
            shutil.copy(str(ROOT / 'input' / 'api_definition.csv'), str(td / 'table.csv'))
            write_csv(td / 'b.csv', [['設定キー', '設定値'], ['access_token_dir', 'tokA'], ['cookies', 'sid=1'],
                                     ['user_variables', 'ENV=dev']])
            write_csv(td / 'oa1.csv', [['設定キー', '設定値'], ['TOKEN_DIR', 'tokB'], ['HEADERS', 'X-From: openapi']])
            write_csv(td / 'oa2.csv', [['設定キー', '設定値'], ['TOKEN_DIR', 'tokC'], ['HOST', 'other.test']])
            write_csv(td / 's2.csv', [['設定キー', '設定値'], ['user_variables', 'ENV=stg'], ['excel_file', 'data/other.xlsx'],
                                      ['threads', '3']])

            def prepare(out):
                for args in (['-i', td / 'table.csv', '-s', td / 'b.csv'],
                             ['-i', spec, '-c', td / 'oa1.csv', '--seed', '1'],
                             ['-i', spec, '-c', td / 'oa2.csv', '-s', td / 's2.csv', '--seed', '2', '-n', 'second.jmx'],
                             ['-i', spec, '-c', td / 'oa1.csv', '--seed', '1', '--split', '-o', out / 'split']):
                    rc, log = cli('python', 'generate', '-o', out, *args, cwd=out)
                    self.assertEqual(rc, 0, log)
            for mode in ('two', 'per-api', 'split'):
                (td / mode).mkdir()

                def make(rt, out, mode=mode):
                    base = ['merge', '-t', out / 'api_test.jmx', '-n', mode + '.jmx']
                    if mode == 'two':
                        return base + merge_args(rt, [out / 'features-api.jmx', out / 'second.jmx'])
                    if mode == 'per-api':
                        return base + merge_args(rt, [out / 'second.jmx']) + [option(rt, 'per-api')]
                    return base + merge_args(rt, [out / 'split' / 'features-api_API*.jmx'])
                files = self.run_all(td / mode, make, prepare=prepare)
                self.assertIn(mode + '.jmx', files)
                self.assertIn(mode + '_linux_cmd.txt', files)
                self.assertNotIn(mode + '.jmx.base.json', files)
            root = ET.parse(str(td / 'two' / RUNTIMES[0] / 'two.jmx')).getroot()
            tgs = [t.get('testname') for t in root.iter('ThreadGroup')]
            self.assertEqual([t.split(' ')[1] for t in tgs], ['メイン処理', '追加処理2', '追加処理3'])
            root = ET.parse(str(td / 'split' / RUNTIMES[0] / 'split.jmx')).getroot()
            self.assertEqual(len(list(root.iter('ThreadGroup'))), 1 + len(list((td / 'split' / RUNTIMES[0] / 'split').glob('*.jmx'))))


if __name__ == '__main__':
    unittest.main()
