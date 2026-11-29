"""Per-API header sequences and weighted body CSVs, in both generators and real JMeter."""
import base64
import csv
import io
import json
import re
import unittest
import xml.etree.ElementTree as ET

from support import CORE as core, RUNTIMES, cli, comparable_files, prop, workdir, write_csv, write_xlsx


API_HEAD = ['No', 'API名', 'メソッド', 'URL', 'ヘッダ', 'ボディ形式', 'リクエストボディ', 'データファイル']
HEADER_HEAD = ['No', 'ヘッダ名', 'データファイル']
PATTERN_HEAD = ['No', '送信量比率(%)', 'データファイル']
# 入力パターンごとのヘッダデータファイルを指定する場合の見出し（4 列目は任意の列。3 列の表も従来どおり読める）
PATTERN_HEAD_WITH_HEADER = PATTERN_HEAD + ['ヘッダデータファイル']
# API01: 33.3% はボディの CSV に User-ID の列を持たせ（同じ行から読む）、66.7% は別のヘッダ CSV。
# API02: 50% はパターンのヘッダ CSV、もう 50% は API のヘッダ CSV（ヘッダデータシートのデータファイル）
PATTERN_HEADERS = [['1', '33.3', 'data/one.csv', 'data/one.csv'], ['1', '66.7', 'data/two.csv', 'data/two_users.csv'],
                   ['2', '50.0', 'data/a.csv', 'data/a_actors.csv'], ['2', '50.0', 'data/b.csv', '']]
# 可変ヘッダの値の連番（両シートの任意の列: 指定文字列・開始番号・終了番号）
SEQ_HEAD = ['指定文字列', '開始番号', '終了番号']
# API01: ヘッダデータシートで User-ID を USER0001～USER0005（X-Tenant は連番なし）。50% はボディの CSV にヘッダの列を持たせ、
#        パターンの連番 P98～P102 にする。もう 50% は別のヘッダ CSV（ヘッダデータシートの連番を使う）
# API02: API のヘッダ CSV に、" と , を含む指定文字列の連番。API03: 本文全体が 1 つの変数のボディ（ひな形 5 行）と 7 行の連番
SEQ_ROWS = [
    ['1', 'one', 'POST', 'http://127.0.0.1/one', 'User-ID: first\nX-Fixed: keep\nX-Tenant: t0', 'json', '{"id":"original","n":7}', ''],
    ['2', 'two', 'POST', 'http://127.0.0.1/two', 'X-Actor: second', 'json', '{"id":"other"}', ''],
    ['3', 'three', 'POST', 'http://127.0.0.1/three', 'User-ID: u3', 'json', '${BODY3}', ''],
]
SEQ_HEADERS = [['1', 'User-ID', '', 'USER', '0001', '0005'], ['1', 'X-Tenant', '', '', '', ''],
               ['2', 'X-Actor', 'data/API02_headers.csv', 'a,"b', '8', '12'], ['3', 'User-ID', '', '', '', '']]
SEQ_PATTERNS = [['1', '50.0', 'data/one.csv', 'data/one.csv', 'P', '98', '102'],
                ['1', '50.0', 'data/two.csv', 'data/two_h.csv', '', '', ''],
                ['3', '100.0', 'data/three.csv', 'data/three.csv', 'Z', '1', '7']]


def fixture(td, structure='perf', patterns=None, headers=None, rows=None):
    # 入力パターンの行に 4 列目（ヘッダデータファイル）がある場合は、その列を持つ見出しで書く。
    # ヘッダデータ・入力パターンの行に連番の列（指定文字列・開始番号・終了番号）がある場合は、その列も見出しに加える
    rows = rows or [
        ['1', 'same name', 'POST', 'http://127.0.0.1/one', 'User-ID: first\nX-Fixed: keep', 'json',
         '{"id":"original","n":7,"ok":true,"nested":{"items":["a","b"]},"empty":null}', 'data/old.csv'],
        ['2', 'same name', 'POST', 'http://127.0.0.1/two', 'X-Actor: second\nX-Fixed: still', 'json', '{"id":"other"}', ''],
    ]
    headers = headers if headers is not None else [['1', 'User-ID', 'data/API01_headers.csv'], ['2', 'X-Actor', 'data/API02_headers.csv']]
    patterns = patterns if patterns is not None else [['1', '33.3', 'data/one.csv'], ['1', '66.7', 'data/two.csv'], ['2', '100.0', 'data/other.csv']]
    pattern_head = (PATTERN_HEAD_WITH_HEADER + SEQ_HEAD if any(len(p) > 4 for p in patterns) else
                    PATTERN_HEAD_WITH_HEADER if any(len(p) > 3 for p in patterns) else PATTERN_HEAD)
    header_head = HEADER_HEAD + SEQ_HEAD if any(len(h) > 3 for h in headers) else HEADER_HEAD
    settings = [['設定キー', '設定値'], ['jmx_structure', structure], ['threads', '1'], ['loops', '3'],
                ['csv_data', 'OFF'], ['excel_data', 'OFF'], ['common_preprocessor', 'OFF'],
                ['common_postprocessor', 'OFF'], ['setup_teardown', 'OFF'], ['result_log', 'OFF'],
                ['error_writer', 'OFF'], ['jtl_writer', 'OFF'], ['default_wait_ms', '0'],
                ['counter', 'OFF'], ['random_variable', 'OFF']]
    sheets = [('API一覧', [API_HEAD] + rows), ('設定', settings),
              ('ヘッダデータ', [header_head] + headers), ('入力パターン', [pattern_head] + patterns)]
    write_xlsx(td / 'api.xlsx', sheets)
    write_csv(td / 'api.csv', [API_HEAD] + rows)
    write_csv(td / 'api_settings.csv', settings)
    write_csv(td / 'api_headers.csv', [header_head] + headers)
    write_csv(td / 'api_patterns.csv', [pattern_head] + patterns)


def read_csv(path):
    with open(str(path), encoding='utf-8', newline='') as f:
        return list(csv.reader(f))


class ApiDataTests(unittest.TestCase):
    def test_generation_parity_initial_values_and_variable_names(self):
        with workdir() as td:
            for structure in ('standard', 'perf'):
                fixture(td, structure)
                outputs = []
                for rt in RUNTIMES:
                    for ext in ('xlsx', 'csv'):
                        out = td / (structure + rt + ext)
                        out.mkdir()
                        rc, log = cli(rt, 'generate', '-i', td / ('api.' + ext), '-o', '.', cwd=out)
                        self.assertEqual(rc, 0, rt + log)
                        outputs.append(comparable_files(out))
                        one = list(csv.reader(io.StringIO((out / 'data/one.csv').read_text(encoding='utf-8'))))
                        two = list(csv.reader(io.StringIO((out / 'data/two.csv').read_text(encoding='utf-8'))))
                        self.assertEqual(one, two)
                        self.assertEqual(one[0], ['API01_id', 'API01_n', 'API01_ok', 'API01_nested_items_1', 'API01_nested_items_2', 'API01_empty'])
                        self.assertEqual(one[1], ['original', '7', 'true', 'a', 'b', 'null'])
                        self.assertEqual((out / 'data/API01_headers.csv').read_text(encoding='utf-8'), 'User-ID\nfirst\n')
                        self.assertFalse((out / 'data/old.csv').exists())
                        root = ET.parse(out / 'api_test.jmx').getroot()
                        datasets = list(root.iter('CSVDataSet'))
                        self.assertFalse(any('old.csv' in prop(n, 'filename') for n in datasets))
                        scripts = [n for n in root.iter('JSR223PreProcessor') if prop(n, 'parameters').startswith('read|')]
                        self.assertEqual(len(scripts), 4 if structure == 'perf' else 2)  # independent + M00
                        conf = json.loads(base64.b64decode(prop(scripts[0], 'parameters').split('|')[1]))
                        self.assertEqual([int(p['weight']) for p in conf['patterns']], [333, 667])
                        self.assertEqual(conf['header']['mapping'], ['API01_HEADER_User_ID'])
                        hs = [(prop(n, 'Header.name'), prop(n, 'Header.value')) for n in root.iter('elementProp') if n.get('elementType') == 'Header']
                        self.assertIn(('User-ID', '${API01_HEADER_User_ID}'), hs)
                        self.assertIn(('X-Actor', '${API02_HEADER_X_Actor}'), hs)
                        self.assertIn(('X-Fixed', 'keep'), hs)
                        self.assertIn(('X-Fixed', 'still'), hs)
                for files in outputs[1:]:
                    for name in outputs[0]:
                        if name.endswith('.base.json'):
                            continue
                        expected, actual = outputs[0][name], files[name]
                        if isinstance(actual, str):
                            actual = actual.replace('api.csv', 'api.xlsx')
                            expected = expected.replace('api.csv', 'api.xlsx')
                        self.assertEqual(actual, expected, name)

    def test_invalid_mapping_ratios_and_paths_are_rejected(self):
        invalid = [
            [['1', '33.33', 'data/a.csv'], ['1', '66.67', 'data/b.csv']],
            [['1', '99.9', 'data/a.csv']], [['1', '100.1', 'data/a.csv']],
            [['1', '-1', 'data/a.csv']], [['1', 'NaN', 'data/a.csv']],
            [['8', '100', 'data/a.csv']], [['', '100', 'data/a.csv']],
            [['1', '50', 'data/a.csv'], ['1', '50', 'data/A.csv']],
            [['1', '100', '../a.csv']], [['1', '100', 'data/a.tsv']],
        ]
        with workdir() as td:
            for i, patterns in enumerate(invalid):
                fixture(td, patterns=patterns)
                for rt in RUNTIMES:
                    out = td / (str(i) + rt)
                    rc, log = cli(rt, 'generate', '-i', td / 'api.xlsx', '-o', out)
                    self.assertNotEqual(rc, 0, log)
                    self.assertFalse((out / 'api_test.jmx').exists())

    def test_existing_csv_is_preserved_and_missing_columns_fail(self):
        with workdir() as td:
            fixture(td)
            for rt in RUNTIMES:
                out = td / rt
                out.mkdir()
                args = ['generate', '-i', td / 'api.xlsx', '-o', '.', '-f']
                rc, log = cli(rt, *args, cwd=out)
                self.assertEqual(rc, 0, log)
                path = out / 'data/API01_headers.csv'
                path.write_bytes(b'User-ID\r\n001\r\n002\r\n')
                rc, log = cli(rt, *args, cwd=out)
                self.assertEqual(rc, 0, log)
                self.assertEqual(path.read_bytes(), b'User-ID\r\n001\r\n002\r\n')
                path = out / 'data/two.csv'
                path.write_bytes(b'WRONG\r\nvalue\r\n')
                rc, log = cli(rt, *args, cwd=out)
                self.assertNotEqual(rc, 0, log)
                self.assertEqual(path.read_bytes(), b'WRONG\r\nvalue\r\n')

    def test_header_configuration_errors_and_api_number_collisions(self):
        cases = [
            [['1', 'Missing-Header', 'data/h.csv']],
            [['1', 'User-ID', 'data/h.csv'], ['1', 'user-id', 'data/h.csv']],
            [['1', 'User-ID', 'data/h.csv'], ['2', 'X-Actor', 'data/h.csv']],
            [['1', 'User-ID', 'data/one.csv']],
            [['1', 'Bad Header', 'data/h.csv']],
        ]
        with workdir() as td:
            for i, headers in enumerate(cases):
                fixture(td, headers=headers)
                for rt in RUNTIMES:
                    out = td / (str(i) + rt)
                    rc, log = cli(rt, 'generate', '-i', td / 'api.xlsx', '-o', out)
                    self.assertNotEqual(rc, 0, rt + log)
                    self.assertFalse((out / 'api_test.jmx').exists())
            fixture(td, rows=[['01', 'same', 'GET', 'http://localhost/', 'User-ID: x', '', '', ''],
                             ['1', 'same', 'GET', 'http://localhost/', 'User-ID: x', '', '', '']],
                    patterns=[], headers=[['1', 'User-ID', '']])
            for rt in RUNTIMES:
                rc, log = cli(rt, 'generate', '-i', td / 'api.xlsx', '-o', td / ('dup' + rt))
                self.assertNotEqual(rc, 0, rt + log)

    def test_force_preserves_common_sample_also_used_as_api_data(self):
        with workdir() as td:
            fixture(td, headers=[['1', 'User-ID', 'data/testdata.csv']], patterns=[])
            settings = td / 'api_settings.csv'
            with settings.open(encoding='utf-8-sig', newline='') as f:
                rows = list(csv.reader(f))
            write_csv(settings, [[key, 'ON' if key == 'csv_data' else value] for key, value in rows])
            for rt in RUNTIMES:
                out = td / rt
                (out / 'data').mkdir(parents=True)
                shared = out / 'data/testdata.csv'
                shared.write_bytes(b'User-ID\r\n001\r\n002\r\n')
                rc, log = cli(rt, 'generate', '-i', td / 'api.csv', '-o', out, '-f')
                self.assertEqual(rc, 0, log)
                self.assertEqual(shared.read_bytes(), b'User-ID\r\n001\r\n002\r\n')

    def test_multiple_headers_and_body_formats_keep_initial_data_in_every_pattern(self):
        bodies = [('json', '{"v":"日本語,quote\\\"", "n":0}'),
                  ('xml', '<r a="1"><v>text</v><v>more</v></r>'),
                  ('form', 'a=x&b=2'), ('multipart', 'a=x&b=2'), ('raw', 'line1\nline2'),
                  ('json', '{"v":"${EXPLICIT}","fixed":42}')]
        rows, headers, patterns = [], [], []
        for i, (kind, body) in enumerate(bodies, 1):
            rows.append([str(i), kind, 'POST', 'http://localhost/' + str(i), 'X-Actor: 001\nX-Other: abc\nX-Fixed: unchanged', kind, body, ''])
            headers += [[str(i), 'X-Actor', ''], [str(i), 'X-Other', '']]
            patterns += [[str(i), '0.1', 'data/%da.csv' % i], [str(i), '99.9', 'data/%db.csv' % i], [str(i), '0.0', 'data/%dc.csv' % i]]
        with workdir() as td:
            fixture(td, rows=rows, headers=headers, patterns=patterns)
            outputs = []
            for rt in RUNTIMES:
                out = td / rt
                out.mkdir()
                rc, log = cli(rt, 'generate', '-i', td / 'api.xlsx', '-o', '.', cwd=out)
                self.assertEqual(rc, 0, rt + log)
                for i in range(1, len(rows) + 1):
                    self.assertEqual((out / ('data/%da.csv' % i)).read_bytes(), (out / ('data/%db.csv' % i)).read_bytes())
                    self.assertEqual((out / ('data/%da.csv' % i)).read_bytes(), (out / ('data/%dc.csv' % i)).read_bytes())
                    self.assertEqual((out / ('data/API%02d_headers.csv' % i)).read_bytes(), b'X-Actor,X-Other\r\n001,abc\r\n')
                outputs.append(comparable_files(out))
            for result in outputs[1:]:
                self.assertEqual(result, outputs[0])

    def test_checked_in_stb4_excel_and_csv_have_identical_api_settings(self):
        from support import ROOT, quiet
        with quiet():
            excel = core.load_input(str(ROOT / 'input/stb4/api_definition_stb4.xlsx'), None)
            csv_input = core.load_input(str(ROOT / 'input/stb4/api_definition_stb4.csv'), None)
        # Excel stores 100.0 as the number 100; compare its validated tenths, not display spelling.
        for raw, records in (excel, csv_input):
            for rec in records:
                for pattern in rec['_patterns']:
                    pattern.pop('ratio')
        self.assertEqual(excel, csv_input)

    def test_weighted_and_legacy_data_keep_extracted_variables(self):
        rows = [
            ['1', 'source', 'POST', 'http://localhost/one', '', 'json', '{"n":1}', ''],
            ['2', 'consumer', 'POST', 'http://localhost/two', '', 'json', '{"id":"${SHARED}","fixed":3}', 'data/legacy.csv'],
        ]
        with workdir() as td:
            fixture(td, rows=rows, headers=[], patterns=[['1', '100', 'data/weighted.csv']])
            write_csv(td / 'api.csv', [API_HEAD + ['post_script'],
                                     rows[0] + ["vars.put('SHARED', 'response-value')"], rows[1] + ['']])
            for rt in RUNTIMES:
                out = td / rt
                rc, log = cli(rt, 'generate', '-i', td / 'api.csv', '-o', out)
                self.assertEqual(rc, 0, log)
                self.assertEqual((out / 'data/legacy.csv').read_text(encoding='utf-8').splitlines()[0], 'API02_DATA')
                root = ET.parse(out / 'api_test.jmx').getroot()
                self.assertIn(rows[1][6], [n.text for n in root.iter('stringProp') if n.get('name') == 'Argument.value'])

    def test_split_and_unsupported_update_merge_are_explicit(self):
        from support import merge_args, option
        with workdir() as td:
            fixture(td, 'standard')
            for rt in RUNTIMES:
                out = td / rt
                out.mkdir()
                rc, log = cli(rt, 'generate', '-i', td / 'api.xlsx', '-o', out, option(rt, 'split'))
                self.assertEqual(rc, 0, log)
                for aid in ('API01', 'API02'):
                    root = ET.parse(out / ('api_test_' + aid + '.jmx')).getroot()
                    self.assertEqual(len(list(root.iter('HTTPSamplerProxy'))), 1)
                    self.assertTrue(all(n.get('testname').startswith(aid) for n in root.iter('JSR223PreProcessor')
                                        if prop(n, 'parameters').startswith('read|')))
                first, second = out / 'api_test_API01.jmx', out / 'api_test_API02.jmx'
                before = first.read_bytes()
                rc, log = cli(rt, 'generate', '-i', td / 'api.xlsx', option(rt, 'update'), first)
                self.assertNotEqual(rc, 0, log)
                self.assertIn('対象外', log)
                rc, log = cli(rt, 'merge', '-t', first, *merge_args(rt, [second]))
                self.assertNotEqual(rc, 0, log)
                self.assertIn('対象外', log)
                self.assertEqual(first.read_bytes(), before)

    # ------------------------------------------------------------------ 入力パターンごとのヘッダデータファイル
    def test_pattern_header_files_generation_parity_and_properties(self):
        # 入力パターンの「ヘッダデータファイル」: データファイルと同じ CSV（ヘッダの列を先頭に追加）・別の CSV・空欄（API のヘッダ CSV）。
        # 生成する CSV・JMX の設定・コメント・props は Python / PowerShell / bash、Excel / CSV で同じ
        headers = [['1', 'User-ID', ''], ['2', 'X-Actor', 'data/API02_headers.csv']]
        body_names = ['API01_id', 'API01_n', 'API01_ok', 'API01_nested_items_1', 'API01_nested_items_2', 'API01_empty']
        body_values = ['original', '7', 'true', 'a', 'b', 'null']
        with workdir() as td:
            for structure in ('standard', 'perf'):
                fixture(td, structure, patterns=PATTERN_HEADERS, headers=headers)
                outputs = []
                for rt in RUNTIMES:
                    for ext in ('xlsx', 'csv'):
                        out = td / (structure + rt + ext)
                        out.mkdir()
                        rc, log = cli(rt, 'generate', '-i', td / ('api.' + ext), '-o', '.', cwd=out)
                        self.assertEqual(rc, 0, rt + log)
                        self.assertNotIn('ヘッダデータシートのデータファイルは使いません', log)
                        read = lambda name: list(csv.reader(io.StringIO((out / 'data' / name).read_text(encoding='utf-8'))))
                        self.assertEqual(read('one.csv'), [['User-ID'] + body_names, ['first'] + body_values])
                        self.assertEqual(read('two.csv'), [body_names, body_values])
                        self.assertEqual(read('two_users.csv'), [['User-ID'], ['first']])
                        self.assertEqual(read('a_actors.csv'), [['X-Actor'], ['second']])
                        self.assertEqual(read('API02_headers.csv'), [['X-Actor'], ['second']])
                        # API01 はすべてのパターンにヘッダデータファイルがあるため、API のヘッダ CSV は作らない
                        self.assertFalse((out / 'data/API01_headers.csv').exists())
                        root = ET.parse(out / 'api_test.jmx').getroot()
                        nodes = dict((n.get('testname'), n) for n in root.iter('JSR223PreProcessor') if prop(n, 'parameters').startswith('read|'))
                        conf = json.loads(base64.b64decode(prop(nodes['API01_CSV入力'], 'parameters').split('|')[1]))
                        self.assertIsNone(conf['header'])
                        self.assertEqual(conf['patterns'][0]['header'], {'names': ['User-ID'], 'mapping': ['API01_HEADER_User_ID']})
                        self.assertEqual((conf['patterns'][1]['header']['file'], conf['patterns'][1]['header']['property']),
                                         ('data/two_users.csv', 'API01_HEADER_FILE_2'))
                        conf2 = json.loads(base64.b64decode(prop(nodes['API02_CSV入力'], 'parameters').split('|')[1]))
                        self.assertEqual(conf2['header']['file'], 'data/API02_headers.csv')
                        self.assertEqual(conf2['patterns'][0]['header']['property'], 'API02_HEADER_FILE_1')
                        self.assertNotIn('header', conf2['patterns'][1])
                        comment = prop(nodes['API01_CSV入力'], 'TestPlan.comments').split('\n')[1:]
                        self.assertEqual(comment, ['API01_DATA_FILE_1=${__P(API01_DATA_FILE_1,data/one.csv)} (33.3%) ヘッダ: User-ID',
                                                   'API01_DATA_FILE_2=${__P(API01_DATA_FILE_2,data/two.csv)} (66.7%)',
                                                   'API01_HEADER_FILE_2=${__P(API01_HEADER_FILE_2,data/two_users.csv)} (66.7%)'])
                        hs = [(prop(n, 'Header.name'), prop(n, 'Header.value')) for n in root.iter('elementProp') if n.get('elementType') == 'Header']
                        self.assertIn(('User-ID', '${API01_HEADER_User_ID}'), hs)
                        self.assertIn(('X-Actor', '${API02_HEADER_X_Actor}'), hs)
                        if structure == 'perf':
                            env = (out / 'props/api_test_env.properties').read_text(encoding='utf-8')
                            files = [x for x in env.splitlines() if re.match(r'^API0[12]_(DATA|HEADER)_FILE', x)]
                            self.assertEqual(files, ['API01_DATA_FILE_1=data/one.csv', 'API01_DATA_FILE_2=data/two.csv',
                                                     'API01_HEADER_FILE_2=data/two_users.csv', 'API02_HEADER_FILE=data/API02_headers.csv',
                                                     'API02_DATA_FILE_1=data/a.csv', 'API02_HEADER_FILE_1=data/a_actors.csv',
                                                     'API02_DATA_FILE_2=data/b.csv'])
                        # Linux 用の手順書: パターンのヘッダ CSV も -J の説明と移送するファイルに載せる
                        guide = (out / 'api_test_linux_cmd.txt').read_text(encoding='utf-8')
                        self.assertIn('-JAPI01_HEADER_FILE_2=data/two_users.csv', guide)
                        self.assertIn('data/two_users.csv', guide.split('-JAPI01_HEADER_FILE_2')[0])
                        self.assertIn('（API01_HEADER_FILE_2）', guide)
                        outputs.append(comparable_files(out))
                for files in outputs[1:]:
                    self.assertEqual(sorted(files), sorted(outputs[0]))
                    for name in outputs[0]:
                        expected, actual = outputs[0][name], files[name]
                        if isinstance(actual, str):
                            actual = actual.replace('api.csv', 'api.xlsx')
                            expected = expected.replace('api.csv', 'api.xlsx')
                        self.assertEqual(actual, expected, name)

    def test_pattern_header_files_initial_rows_and_existing_csv(self):
        # 本文全体が 1 つの変数のボディ（ひな形 5 行）でも、ヘッダの列は各行に API一覧の値を入れる。既にある CSV は変えず、
        # ヘッダの列が無ければ生成エラー。ヘッダデータシートのデータファイルを書いたのにすべてのパターンが自分のファイルを持つ場合は警告
        rows = [['1', 'whole', 'POST', 'http://127.0.0.1/one', 'User-ID: u0', 'json', '${BODY1}', '']]
        with workdir() as td:
            fixture(td, 'standard', rows=rows, headers=[['1', 'User-ID', 'data/unused.csv']],
                    patterns=[['1', '100.0', 'data/whole.csv', 'data/whole.csv']])
            for rt in RUNTIMES:
                out = td / rt
                out.mkdir()
                args = ['generate', '-i', td / 'api.xlsx', '-o', '.', '-f']
                rc, log = cli(rt, *args, cwd=out)
                self.assertEqual(rc, 0, rt + log)
                self.assertIn('[WARN] API01: すべての入力パターンにヘッダデータファイルがあるため、ヘッダデータシートのデータファイルは使いません: data/unused.csv', log)
                self.assertFalse((out / 'data/unused.csv').exists())
                with (out / 'data/whole.csv').open(encoding='utf-8', newline='') as f:
                    data = list(csv.reader(f))
                self.assertEqual(data[0], ['User-ID', 'BODY1'])
                self.assertEqual([r[0] for r in data[1:]], ['u0'] * 5)
                self.assertTrue(all(json.loads(r[1])['_sample'] == 'BODY1-%06d' % i for i, r in enumerate(data[1:], 1)))
                root = ET.parse(out / 'api_test.jmx').getroot()
                comment = [prop(n, 'TestPlan.comments') for n in root.iter('JSR223PreProcessor') if n.get('testname') == 'API01_CSV入力'][0]
                self.assertTrue(comment.endswith('\nAPI01_DATA_FILE=${__P(API01_DATA_FILE,data/whole.csv)} (100.0%) ヘッダ: User-ID'), comment)
                path = out / 'data/whole.csv'
                path.write_bytes(b'User-ID,BODY1\r\nu1,{}\r\nu2,{}\r\n')
                rc, log = cli(rt, *args, cwd=out)
                self.assertEqual(rc, 0, rt + log)
                self.assertEqual(path.read_bytes(), b'User-ID,BODY1\r\nu1,{}\r\nu2,{}\r\n')
                path.write_bytes(b'BODY1\r\n{}\r\n')
                rc, log = cli(rt, *args, cwd=out)
                self.assertNotEqual(rc, 0, rt + log)
                self.assertIn('不足列: User-ID', log)
                self.assertEqual(path.read_bytes(), b'BODY1\r\n{}\r\n')

    def test_pattern_header_file_errors(self):
        headers = [['1', 'User-ID', ''], ['2', 'X-Actor', '']]
        cases = [
            # ヘッダデータシートに可変ヘッダが無い API
            ([['1', 'User-ID', '']], [['1', '100', 'data/a.csv'], ['2', '100', 'data/b.csv', 'data/b_h.csv']]),
            # 同じ API の 2 つのパターン・ほかの API・API のヘッダ CSV と同じヘッダ CSV
            (headers, [['1', '50', 'data/a.csv', 'data/h.csv'], ['1', '50', 'data/b.csv', 'data/h.csv'], ['2', '100', 'data/c.csv']]),
            (headers, [['1', '100', 'data/a.csv', 'data/h.csv'], ['2', '100', 'data/b.csv', 'data/h.csv']]),
            ([['1', 'User-ID', ''], ['2', 'X-Actor', 'data/h.csv']], [['1', '100', 'data/a.csv', 'data/h.csv'], ['2', '100', 'data/b.csv']]),
            # ほかのパターン・ほかの API のボディの CSV、従来のデータファイル（API一覧のデータファイル列）
            (headers, [['1', '50', 'data/a.csv', 'data/b.csv'], ['1', '50', 'data/b.csv'], ['2', '100', 'data/c.csv']]),
            (headers, [['1', '100', 'data/a.csv', 'data/a.csv'], ['2', '100', 'data/a.csv']]),
            (headers, [['1', '100', 'data/a.csv', 'data/old.csv']]),
            # 大文字小文字だけが違うデータファイル・CSV 以外・出力先の外
            (headers, [['1', '100', 'data/a.csv', 'data/A.csv']]),
            (headers, [['1', '100', 'data/a.csv', 'data/a.tsv']]),
            (headers, [['1', '100', 'data/a.csv', '../a.csv']]),
        ]
        rows = [
            ['1', 'one', 'POST', 'http://127.0.0.1/one', 'User-ID: first', 'json', '{"id":"x"}', ''],
            ['2', 'two', 'POST', 'http://127.0.0.1/two', 'X-Actor: second', 'json', '{"id":"y"}', 'data/old.csv'],
        ]
        with workdir() as td:
            for i, (h, patterns) in enumerate(cases):
                fixture(td, 'perf', rows=rows, headers=h, patterns=patterns)
                for rt in RUNTIMES:
                    out = td / (str(i) + rt)
                    rc, log = cli(rt, 'generate', '-i', td / 'api.csv', '-o', out)
                    self.assertNotEqual(rc, 0, '%d %s %s' % (i, rt, log))
                    self.assertIn('[ERROR]', log)
                    self.assertFalse((out / 'api_test.jmx').exists())
                    self.assertFalse((out / 'data').exists(), '%d %s: CSV を作る前に定義の誤りを止める' % (i, rt))

    # ------------------------------------------------------------------ 可変ヘッダの値の連番（指定文字列・開始番号・終了番号）
    def test_header_sequences_generation_parity(self):
        # ヘッダデータシートの連番はその行のヘッダの列（パターンの別のヘッダ CSV にも使う）、入力パターンの連番は先頭の可変ヘッダの列。
        # 開始番号の桁数で 0 埋め、" と , を含む指定文字列は CSV の規則で囲む。ボディのひな形の行は連番の行数までくり返す。
        # 生成する CSV は Python / PowerShell / bash、Excel / CSV で同じ
        users = [['USER%04d' % n, 't0'] for n in range(1, 6)]
        with workdir() as td:
            fixture(td, 'standard', rows=SEQ_ROWS, headers=SEQ_HEADERS, patterns=SEQ_PATTERNS)
            outputs = []
            for rt in RUNTIMES:
                for ext in ('xlsx', 'csv'):
                    out = td / (rt + ext)
                    out.mkdir()
                    rc, log = cli(rt, 'generate', '-i', td / ('api.' + ext), '-o', '.', cwd=out)
                    self.assertEqual(rc, 0, rt + log)
                    self.assertNotIn('[WARN]', log)
                    data = out / 'data'
                    self.assertEqual(read_csv(data / 'one.csv'), [['User-ID', 'X-Tenant', 'API01_id', 'API01_n']] +
                                     [['P%d' % n, 't0', 'original', '7'] for n in range(98, 103)])
                    self.assertEqual(read_csv(data / 'two.csv'), [['API01_id', 'API01_n'], ['original', '7']])
                    self.assertEqual(read_csv(data / 'two_h.csv'), [['User-ID', 'X-Tenant']] + users)
                    self.assertEqual(read_csv(data / 'API02_headers.csv'), [['X-Actor']] + [['a,"b%d' % n] for n in range(8, 13)])
                    self.assertIn(b'\r\n"a,""b8"\r\n', (data / 'API02_headers.csv').read_bytes())
                    three = read_csv(data / 'three.csv')
                    self.assertEqual(three[0], ['User-ID', 'BODY3'])
                    self.assertEqual([r[0] for r in three[1:]], ['Z%d' % n for n in range(1, 8)])
                    self.assertEqual([json.loads(r[1])['_sample'] for r in three[1:]],
                                     ['BODY3-%06d' % ((i % 5) + 1) for i in range(7)])
                    # API01 はすべてのパターンにヘッダデータファイルがあるため API のヘッダ CSV を作らない（API03 も同じ）
                    self.assertFalse((data / 'API01_headers.csv').exists())
                    self.assertFalse((data / 'API03_headers.csv').exists())
                    for line in ('two_h.csv（連番 5 行: User-ID: USER0001～USER0005）', 'one.csv（連番 5 行: User-ID: P98～P102）',
                                 'API02_headers.csv（連番 5 行: X-Actor: a,"b8～a,"b12）', 'three.csv（連番 7 行: User-ID: Z1～Z7）'):
                        self.assertIn(line, log.replace('\\', '/'))
                    self.assertIn('two.csv\n', log.replace('\r', ''))       # 連番の無い CSV は従来どおりの表示
                    outputs.append(comparable_files(out))
            for files in outputs[1:]:
                self.assertEqual(sorted(files), sorted(outputs[0]))
                for name in outputs[0]:
                    expected, actual = outputs[0][name], files[name]
                    if isinstance(actual, str):
                        actual = actual.replace('api.csv', 'api.xlsx')
                        expected = expected.replace('api.csv', 'api.xlsx')
                    self.assertEqual(actual, expected, name)

    def test_header_sequence_existing_csv_is_kept_and_mismatch_is_warned(self):
        # 既にある CSV は変えない（-f でも）。連番の指定と行数・先頭の値が同じなら警告しない。違えば警告し、
        # CSV を削除してから generate すると指定どおりに作り直す
        with workdir() as td:
            fixture(td, 'standard', rows=SEQ_ROWS, headers=SEQ_HEADERS, patterns=SEQ_PATTERNS)
            changed_headers = [list(h) for h in SEQ_HEADERS]
            changed_headers[0][5] = '0006'                                   # USER0001～USER0006（行数が違う）
            changed_patterns = [list(p) for p in SEQ_PATTERNS]
            changed_patterns[0][4] = 'Q'                                     # Q98～Q102（行数は同じ・先頭の値が違う）
            for rt in RUNTIMES:
                fixture(td, 'standard', rows=SEQ_ROWS, headers=SEQ_HEADERS, patterns=SEQ_PATTERNS)
                out = td / rt
                out.mkdir()
                args = ['generate', '-i', td / 'api.csv', '-o', '.', '-f']
                rc, log = cli(rt, *args, cwd=out)
                self.assertEqual(rc, 0, rt + log)
                rc, log = cli(rt, *args, cwd=out)
                self.assertEqual(rc, 0, rt + log)
                self.assertNotIn('[WARN]', log)
                before = dict((p.name, p.read_bytes()) for p in (out / 'data').iterdir())
                fixture(td, 'standard', rows=SEQ_ROWS, headers=changed_headers, patterns=changed_patterns)
                rc, log = cli(rt, *args, cwd=out)
                self.assertEqual(rc, 0, rt + log)
                warns = sorted(x.replace('\\', '/') for x in log.splitlines() if x.startswith('[WARN]'))
                self.assertEqual(warns, [
                    '[WARN] API01: 既にある CSV は変更しません。行数（5 行）・先頭の値が連番の指定（5 行: User-ID: Q98～Q102）と違います'
                    '（指定どおりに作り直す場合は、CSV を削除してから generate してください）: ./data/one.csv',
                    '[WARN] API01: 既にある CSV は変更しません。行数（5 行）・先頭の値が連番の指定（6 行: User-ID: USER0001～USER0006）と違います'
                    '（指定どおりに作り直す場合は、CSV を削除してから generate してください）: ./data/two_h.csv'], rt + log)
                self.assertEqual(dict((p.name, p.read_bytes()) for p in (out / 'data').iterdir()), before)
                (out / 'data/two_h.csv').unlink()
                rc, log = cli(rt, *args, cwd=out)
                self.assertEqual(rc, 0, rt + log)
                self.assertEqual(read_csv(out / 'data/two_h.csv'), [['User-ID', 'X-Tenant']] + [['USER%04d' % n, 't0'] for n in range(1, 7)])
                self.assertEqual(len([x for x in log.splitlines() if x.startswith('[WARN]')]), 1, rt + log)   # one.csv だけ

    def test_header_sequence_upper_limit_and_errors(self):
        # 件数の上限（SPEC の api_data.seq_max = 100,000）ちょうどは作成できる。定義の誤りは、どの CSV も作る前に生成エラー
        limit = core.SPEC['api_data']['seq_max']
        self.assertEqual(limit, 100000)
        rows = [['1', 'one', 'POST', 'http://127.0.0.1/one', 'User-ID: first\nX-Tenant: t0', 'json', '{"id":"x"}', '']]
        with workdir() as td:
            fixture(td, 'standard', rows=rows, headers=[['1', 'User-ID', '', '', '0', str(limit - 1)]], patterns=[])
            for rt in RUNTIMES:
                out = td / ('max' + rt)
                rc, log = cli(rt, 'generate', '-i', td / 'api.csv', '-o', out)
                self.assertEqual(rc, 0, rt + log)
                data = (out / 'data/API01_headers.csv').read_bytes().split(b'\r\n')
                self.assertEqual((len(data), data[0], data[1], data[-2], data[-1]), (limit + 2, b'User-ID', b'0', b'99999', b''))
            seq = lambda prefix, start, end: [['1', 'User-ID', '', prefix, start, end]]
            cases = [
                (seq('USER', '', ''), []), (seq('', '1', ''), []), (seq('', '', '9'), []),             # 開始番号・終了番号の片方・指定文字列だけ
                (seq('U', '1a', '10'), []), (seq('U', '１', '10'), []), (seq('U', '-1', '10'), []),    # 半角数字以外
                (seq('U', '1', '1' * 19), []), (seq('U', '10', '9'), []),                            # 19 桁・開始番号 > 終了番号
                (seq('U', '0', str(limit)), []),                                                      # 件数が上限を超える
                (seq('U\tX', '1', '5'), []),                                                          # 制御文字
                # 同じ CSV の連番の件数の違い（ヘッダデータシートどうし・パターンの連番とヘッダデータシートの連番）
                ([['1', 'User-ID', '', 'U', '1', '5'], ['1', 'X-Tenant', '', 'T', '1', '6']], []),
                ([['1', 'User-ID', '', '', '', ''], ['1', 'X-Tenant', '', 'T', '1', '6']],
                 [['1', '100.0', 'data/a.csv', 'data/a_h.csv', 'P', '1', '5']]),
                # 入力パターンの連番は、ヘッダデータファイルを記入したパターンだけ
                ([['1', 'User-ID', '', '', '', '']], [['1', '100.0', 'data/a.csv', '', 'P', '1', '5']]),
                ([['1', 'User-ID', '', '', '', '']], [['1', '100.0', 'data/a.csv', 'data/a_h.csv', 'P', '5', '']]),
            ]
            for i, (headers, patterns) in enumerate(cases):
                fixture(td, 'standard', rows=rows, headers=headers, patterns=patterns)
                for rt in RUNTIMES:
                    out = td / (str(i) + rt)
                    rc, log = cli(rt, 'generate', '-i', td / 'api.csv', '-o', out)
                    self.assertNotEqual(rc, 0, '%d %s %s' % (i, rt, log))
                    self.assertIn('[ERROR]', log)
                    self.assertFalse((out / 'data').exists(), '%d %s: CSV を作る前に定義の誤りを止める' % (i, rt))

    def test_template_and_checked_in_samples_have_header_sequences(self):
        from support import ROOT, quiet
        # テンプレート（init の出力）: 両シートの見出しに連番の列があり、ヘッダデータの No 1 は USER0001～USER0010 の記入例
        sheets = core.xlsx_read(str(ROOT / 'input/api_definition.xlsx'))
        for kind, labels in (('headers', HEADER_HEAD + SEQ_HEAD), ('patterns', PATTERN_HEAD_WITH_HEADER + SEQ_HEAD)):
            name, rows = core._find_sheet(sheets, [core.SPEC['api_data'][kind]['sheet']])
            self.assertEqual(rows[0][1], labels, kind)
        self.assertEqual(read_csv(ROOT / 'output/data/API01_headers.csv'), [['User-ID']] + [['USER%04d' % n] for n in range(1, 11)])
        self.assertEqual(read_csv(ROOT / 'output/data/API02_headers.csv'), [['User-ID'], ['xxxxxx']])
        # stb4 の記入例: 背景負荷 API はヘッダデータシートの連番、計測対象 API は入力パターンのヘッダデータファイルの連番
        with quiet():
            excel = core.load_input(str(ROOT / 'input/stb4/api_definition_stb4.xlsx'), None)[1]
        seqs = dict((r['no'], [(h['seq'] or {}).get('prefix') for h in r['_headers']] +
                     [(p['header_file'], dict(p['seq'] or {})) for p in r['_patterns']]) for r in excel)
        self.assertEqual(seqs['1'], [None, ('data/M01_hanbai_joken_check_headers.csv', {'prefix': 'U', 'start': 10001, 'end': 11000, 'width': 5})])
        self.assertEqual(seqs['2'], [None, ('data/M02_reihyo_simulation_headers.csv', {'prefix': 'U', 'start': 20001, 'end': 21000, 'width': 5})])
        for no in range(3, 11):
            self.assertEqual(seqs[str(no)], ['U', ('', {})])
        for folder in ('stb4', 'stb4_manual'):
            data = ROOT / 'output' / folder / 'data'
            self.assertEqual(read_csv(data / 'M01_hanbai_joken_check_headers.csv'), [['User-ID']] + [['U%d' % n] for n in range(10001, 11001)])
            self.assertEqual(read_csv(data / 'M02_reihyo_simulation_headers.csv'), [['User-ID']] + [['U%d' % n] for n in range(20001, 21001)])
            for no in range(3, 11):
                self.assertEqual(read_csv(data / ('API%02d_headers.csv' % no)), [['User-ID']] + [['U%05d' % n] for n in range(1, 101)])
            self.assertFalse((data / 'API01_headers.csv').exists())
            self.assertFalse((data / 'API02_headers.csv').exists())


if __name__ == '__main__':
    unittest.main()
