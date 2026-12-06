"""JMeter 5.6.3 で実行し、ローカルの HTTP サーバが受け取ったリクエストを確認する（外部の API は呼び出さない）。

環境変数 JMETER_HOME に JMeter 5.6.3 のフォルダを設定すると実行します（未設定・Java が無い場合は skip）。
"""
import csv
import json
import os
import re
import shutil
import subprocess
import threading
import time
import unittest
import zipfile
from email import policy
from email.parser import BytesParser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

from support import BASH, CORE as core, POWERSHELL, RUNTIMES, _decode, cli, merge_args, option, workdir, write_csv, write_xlsx

JMETER = Path(os.environ.get('JMETER_HOME', '')) if os.environ.get('JMETER_HOME') else None
JAVA = shutil.which('java')
READY = bool(JAVA and JMETER and (JMETER / 'bin' / 'ApacheJMeter.jar').is_file())


# テスト用の HTTP サーバのハンドラ: 受け取ったリクエスト（メソッド・パス・ヘッダ・ボディ）を記録して 200 を返す
class Receiver(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def receive(self):
        length = int(self.headers.get('Content-Length') or 0)
        body = self.rfile.read(length) if length else b''
        self.server.requests.append((self.command, self.path, dict(self.headers), body))
        callback = getattr(self.server, 'after_request', None)
        if callback:
            callback(len(self.server.requests))
        responder = getattr(self.server, 'responder', None)
        if responder:
            status, data = responder(self.command, self.path, dict(self.headers), body)
        else:
            status = 500 if urlsplit(self.path).path.endswith('/failure') else 200
            data = json.dumps({'ok': True, 'token': 'extracted-value'}).encode()
        self.send_response(status)
        self.send_header('Content-Type', 'application/json')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        if self.command != 'HEAD':
            self.wfile.write(data)

    do_GET = do_POST = do_PUT = do_PATCH = do_DELETE = do_OPTIONS = do_HEAD = do_TRACE = receive


class ReceiverServer(ThreadingHTTPServer):
    # Ramp-Up や負荷の切替で複数の JMeter スレッドが同時に接続する。
    request_queue_size = 64


@unittest.skipUnless(READY, 'JMETER_HOME（JMeter 5.6.3）と Java が必要です')
# 生成した JMX を JMeter 5.6.3 で実行し、ローカルの HTTP サーバが受け取ったリクエストと結果ファイルを確かめる
class JMeterTests(unittest.TestCase):
    def setUp(self):
        self.server = ReceiverServer(('127.0.0.1', 0), Receiver)
        self.server.requests = []
        self.base = 'http://127.0.0.1:%d' % self.server.server_port
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self):
        self.server.shutdown()
        self.server.server_close()
        self.thread.join()

    def run_plan(self, jmx, out, *props):
        out.mkdir(parents=True, exist_ok=True)
        cmd = [JAVA, '-Xms128m', '-Xmx256m', '-jar', str(JMETER / 'bin' / 'ApacheJMeter.jar'), '-n', '-t', str(jmx),
               '-l', str(out / 'result.jtl'), '-j', str(out / 'jmeter.log'), '-JRESULT_DIR=' + str(out),
               '-Jjmeter.save.saveservice.subresults=false'] + list(props)
        result = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
        log = (out / 'jmeter.log').read_text(encoding='utf-8', errors='replace')
        self.assertEqual(result.returncode, 0, result.stdout.decode('utf-8', 'replace') + log)
        with (out / 'result.jtl').open(encoding='utf-8-sig', newline='') as f:
            return list(csv.DictReader(f)), log

    def generate(self, rt, out, *args):
        rc, log = cli(rt, 'generate', '-o', out, *args, cwd=out.parent)
        self.assertEqual(rc, 0, '%s: %s' % (rt, log))

    # ------------------------------------------------------------------ リクエストの形
    def table_rows(self):
        return [['No', 'URL', 'メソッド', 'クエリパラメータ', 'ヘッダ', 'ボディ形式', 'リクエストボディ', '期待ステータス'],
                ['1', '/query', 'GET', 'a%26b=\nq=x%20y 日本語\nrepeat=1\nrepeat=2', '', '', '', '200'],
                ['2', '/plus?p=a+b&r=c%2Bd', 'GET', '', '', '', '', '200'],
                ['3', '/form?q=a%20b', 'POST', '', '', 'form', 'a%26b=x%26y%25\nplain=1+2', '200'],
                ['4', '/multipart', 'POST', '', '', 'multipart', 'a%26b=%20x%26y%25%E6%97%A5%E6%9C%AC%E8%AA%9E%20', '200'],
                ['5', '/raw', 'PUT', '', 'Content-Type: text/plain', 'raw', '  text\n ', '200'],
                ['6', '/json', 'PATCH', '', '', 'json', '{"value": "日本語"}', '200'],
                ['7', '/head', 'HEAD', 'q=value', '', '', '', '200'],
                ['8', '/delete', 'DELETE', 'q=value', '', '', '', '200'],
                ['9', '/options', 'OPTIONS', 'q=value', '', '', '', '200'],
                ['10', '/trace', 'TRACE', 'q=value', '', '', '', '200']]

    def check_table_requests(self, requests):
        self.assertEqual(len(requests), 10, requests)
        for method, target, headers, body in requests:
            path = urlsplit(target).path
            query = parse_qs(urlsplit(target).query, keep_blank_values=True)
            with self.subTest(method=method, path=path):
                if path == '/query':
                    self.assertEqual(query, {'a&b': [''], 'q': ['x y 日本語'], 'repeat': ['1', '2']})
                elif path == '/plus':
                    self.assertEqual(query, {'p': ['a b'], 'r': ['c+d']})
                elif path == '/form':
                    self.assertEqual(query, {'q': ['a b']})
                    self.assertEqual(parse_qs(body.decode(), keep_blank_values=True), {'a&b': ['x&y%'], 'plain': ['1+2']})
                elif path == '/multipart':
                    msg = BytesParser(policy=policy.default).parsebytes(
                        ('Content-Type: ' + headers['Content-Type'] + '\r\n\r\n').encode() + body)
                    parts = list(msg.iter_parts())
                    self.assertEqual([p.get_param('name', header='content-disposition') for p in parts], ['a&b'])
                    self.assertEqual(parts[0].get_payload(decode=True).decode('utf-8'), ' x&y%日本語 ')
                elif path == '/raw':
                    self.assertEqual(body, b'  text\n ')
                elif path == '/json':
                    self.assertEqual(json.loads(body.decode('utf-8')), {'value': '日本語'})
                else:
                    # HEAD / DELETE / OPTIONS / TRACE: クエリは URL だけに付き、ボディは送らない
                    self.assertEqual(query, {'q': ['value']})
                    self.assertEqual(body, b'')

    def test_table_requests_on_all_runtimes(self):
        with workdir() as td:
            write_xlsx(td / 'api.xlsx', [('API一覧', self.table_rows())])
            write_csv(td / 'api.csv', self.table_rows())
            write_csv(td / 'settings.csv', [['設定キー', '設定値'], ['base_url', self.base], ['csv_data', 'OFF'],
                                            ['excel_data', 'OFF']])
            for rt in RUNTIMES:
                for ext in ('xlsx', 'csv'):
                    with self.subTest(runtime=rt, input=ext):
                        self.server.requests.clear()
                        out = td / (rt + ext)
                        out.mkdir()
                        self.generate(rt, out, '-i', td / ('api.' + ext), '-s', td / 'settings.csv')
                        results, log = self.run_plan(out / 'api_test.jmx', out / 'run')
                        self.assertTrue(all(r['success'] == 'true' for r in results), results)
                        self.check_table_requests(self.server.requests)

    def openapi_spec(self):
        return {
            'openapi': '3.0.3', 'info': {'title': 'wire', 'version': '1'}, 'servers': [{'url': self.base + '/v1'}],
            'paths': {
                '/styles/{label}/{matrix}': {'get': {'parameters': [
                    {'name': 'label', 'in': 'path', 'required': True, 'style': 'label', 'explode': True,
                     'schema': {'type': 'array', 'items': {'type': 'string'}}, 'example': ['a', 'b']},
                    {'name': 'matrix', 'in': 'path', 'required': True, 'style': 'matrix',
                     'schema': {'type': 'object'}, 'example': {'k': 'v w'}}],
                    'responses': {'200': {'description': 'ok'}}}},
                '/query': {'get': {'parameters': [
                    {'name': 'csv', 'in': 'query', 'explode': False, 'schema': {'type': 'array', 'items': {'type': 'string'}},
                     'example': ['a,b', 'c']},
                    {'name': 'a&b', 'in': 'query', 'schema': {'type': 'string'}, 'example': ''},
                    {'name': 'json', 'in': 'query', 'content': {'application/json': {'example': {'k': [1, 2]}}}}],
                    'responses': {'200': {'description': 'ok'}}}},
                '/upload': {'post': {'requestBody': {'required': True, 'content': {'multipart/form-data': {
                    'schema': {'type': 'object'}, 'example': {'title': ' a&b 日本 ', 'memo': '50%'}}}},
                    'responses': {'200': {'description': 'ok'}}}},
                '/items': {'delete': {'parameters': [{'name': 'ids', 'in': 'query', 'explode': False,
                                                      'schema': {'type': 'array', 'items': {'type': 'integer'}},
                                                      'example': [1, 2]}],
                                      'responses': {'200': {'description': 'ok'}}}},
                '/other': {'servers': [{'url': self.base + '/alt'}],
                           'get': {'responses': {'200': {'description': 'ok'}}}},
            }}

    def test_openapi_requests_on_all_runtimes(self):
        with workdir() as td:
            (td / 'api.json').write_text(json.dumps(self.openapi_spec(), ensure_ascii=False), encoding='utf-8')
            write_csv(td / 'settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            write_csv(td / 'oa.csv', [['設定キー', '設定値'], ['API_HEADERS', 'なし']])
            for rt in RUNTIMES:
                with self.subTest(runtime=rt):
                    self.server.requests.clear()
                    out = td / rt
                    out.mkdir()
                    self.generate(rt, out, '-i', td / 'api.json', '-s', td / 'settings.csv', '-c', td / 'oa.csv',
                                  option(rt, 'use-examples'), option(rt, 'seed'), '1')
                    results, log = self.run_plan(out / 'wire.jmx', out / 'run')
                    self.assertTrue(all(r['success'] == 'true' for r in results), results)
                    got = dict((urlsplit(t).path, (m, t, h, b)) for m, t, h, b in self.server.requests)
                    self.assertEqual(sorted(got), ['/alt/other', '/v1/items', '/v1/query', '/v1/styles/.a.b/;matrix=k,v%20w',
                                                   '/v1/upload'])
                    raw_query = urlsplit(got['/v1/query'][1]).query
                    self.assertIn('csv=a%2Cb,c', raw_query)      # 値の中のカンマと区切りのカンマを区別できる
                    self.assertEqual(parse_qs(raw_query, keep_blank_values=True)['a&b'], [''])
                    self.assertEqual(json.loads(parse_qs(raw_query)['json'][0]), {'k': [1, 2]})
                    method, target, headers, body = got['/v1/items']
                    self.assertEqual((method, parse_qs(urlsplit(target).query), body), ('DELETE', {'ids': ['1,2']}, b''))
                    method, target, headers, body = got['/v1/upload']
                    msg = BytesParser(policy=policy.default).parsebytes(
                        ('Content-Type: ' + headers['Content-Type'] + '\r\n\r\n').encode() + body)
                    values = dict((p.get_param('name', header='content-disposition'), p.get_payload(decode=True).decode('utf-8'))
                                  for p in msg.iter_parts())
                    self.assertEqual(values, {'title': ' a&b 日本 ', 'memo': '50%'})

    # ------------------------------------------------------------------ 実行時の Groovy
    def test_excel_csv_variables_and_token_rotation(self):
        with workdir() as td:
            tokens = td / 'tokens'
            tokens.mkdir()
            token_file = tokens / 'access_token.txt'
            token_file.write_text(' first-token\n', encoding='utf-8-sig')

            def rotate(count):
                if count == 1:
                    token_file.write_text('second-token', encoding='utf-8')
            self.server.after_request = rotate
            write_xlsx(td / 'api.xlsx', [('API一覧', [
                ['URL', 'メソッド', 'クエリパラメータ', 'ヘッダ', '期待ステータス', 'JSON抽出'],
                [self.base + '/vars', 'GET', 'user=${USER_ID}\nitem=${ITEM_CODE}\nseq=${SEQ}', 'X-Previous: ${PREVIOUS}', '200',
                 'PREVIOUS=$.token'],
                [self.base + '/vars', 'GET', 'user=${USER_ID}\nitem=${ITEM_CODE}\nseq=${SEQ}', 'X-Previous: ${PREVIOUS}', '200', '']])])
            # Excel データは ~/ と \ の区切りで指定（JMX のフォルダ基準）
            write_csv(td / 'settings.csv', [['設定キー', '設定値'], ['loops', '2'], ['access_token_dir', str(tokens)],
                                            ['excel_file', '~/data\\testdata.xlsx']])
            out = td / 'out'
            out.mkdir()
            self.generate('python', out, '-i', td / 'api.xlsx', '-s', td / 'settings.csv')
            core.build_testdata_xlsx(str(out / 'data' / 'testdata.xlsx'))
            results, log = self.run_plan(out / 'api_test.jmx', td / 'run')
            self.assertEqual(len(results), 4, results)
            requests = self.server.requests
            queries = [parse_qs(urlsplit(r[1]).query) for r in requests]
            self.assertEqual(queries[0]['user'], [core.SPEC['sample_csv']['rows'][0][0]])
            self.assertEqual(queries[2]['user'], [core.SPEC['sample_csv']['rows'][1][0]])
            self.assertEqual(queries[0]['item'], queries[1]['item'])
            self.assertNotEqual(queries[0]['item'], queries[2]['item'])
            self.assertEqual(requests[0][2]['Authorization'], 'Bearer first-token')
            for request in requests[1:]:
                self.assertEqual(request[2]['Authorization'], 'Bearer second-token')
                self.assertEqual(request[2]['X-Previous'], 'extracted-value')

    def test_excel_load_failure_stops_before_any_request(self):
        with workdir() as td:
            write_csv(td / 'api.csv', [['URL', 'メソッド'], [self.base + '/must-not-run', 'GET']])
            write_xlsx(td / 'header_only.xlsx', [('data', [['ITEM_CODE']])])
            write_xlsx(td / 'ok.xlsx', [('data', [['VALUE'], ['v']])])
            # 計算結果の無い数式（A2）
            with zipfile.ZipFile(str(td / 'ok.xlsx')) as z:
                entries = [(i.filename, z.read(i.filename)) for i in z.infolist()]
            with zipfile.ZipFile(str(td / 'formula.xlsx'), 'w') as z:
                for name, data in entries:
                    if name == 'xl/worksheets/sheet1.xml':
                        data = re.sub(rb'<c r="A2"([^>]*?) t="s"([^>]*)><v>\d+</v></c>', rb'<c r="A2"\1\2><f>1+1</f></c>', data)
                    z.writestr(name, data)
            for name in ('missing.xlsx', 'header_only.xlsx', 'formula.xlsx'):
                with self.subTest(excel=name):
                    self.server.requests.clear()
                    write_csv(td / 'settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_file', str(td / name)]])
                    out = td / name.replace('.', '_')
                    out.mkdir()
                    self.generate('python', out, '-i', td / 'api.csv', '-s', td / 'settings.csv')
                    results, log = self.run_plan(out / 'api_test.jmx', out / 'run')
                    self.assertEqual(self.server.requests, [])
                    self.assertTrue(any(r['success'] == 'false' and 'Excel' in r['label'] for r in results), results)
            # ファイルパスを空にすると読み込まずに実行する
            self.server.requests.clear()
            out = td / 'empty'
            out.mkdir()
            write_csv(td / 'settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF']])
            self.generate('python', out, '-i', td / 'api.csv', '-s', td / 'settings.csv')
            results, log = self.run_plan(out / 'api_test.jmx', out / 'run', '-JEXCEL_FILE=')
            self.assertEqual(len(self.server.requests), 1)
            self.assertTrue(all(r['success'] == 'true' for r in results), results)

    @unittest.skipUnless(os.name == 'nt', 'ファイルのロックは Windows で確認する')
    def test_token_read_failure_keeps_the_previous_token(self):
        import msvcrt
        with workdir() as td:
            tokens = td / 'tokens'
            tokens.mkdir()
            token_file = tokens / 'access_token.txt'
            token_file.write_text('first-token', encoding='utf-8')
            state = {}

            def lock(count):
                if count == 1:
                    token_file.write_text('second-token', encoding='utf-8')
                    state['f'] = open(str(token_file), 'r+b')
                    msvcrt.locking(state['f'].fileno(), msvcrt.LK_NBLCK, 1)
                elif count == 2:
                    msvcrt.locking(state['f'].fileno(), msvcrt.LK_UNLCK, 1)
                    state['f'].close()
            self.server.after_request = lock
            write_csv(td / 'api.csv', [['URL', 'メソッド'], [self.base + '/a', 'GET'], [self.base + '/b', 'GET'],
                                       [self.base + '/c', 'GET']])
            write_csv(td / 'settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                            ['access_token_dir', str(tokens)]])
            out = td / 'out'
            out.mkdir()
            self.generate('python', out, '-i', td / 'api.csv', '-s', td / 'settings.csv')
            results, log = self.run_plan(out / 'api_test.jmx', out / 'run')
            self.assertEqual([r[2]['Authorization'] for r in self.server.requests],
                             ['Bearer first-token', 'Bearer first-token', 'Bearer second-token'])
            # jmeter.log の文字コードは Java の既定（日本語の Windows は MS932）のため、例外のクラス名で確認する
            self.assertIn('java.io.IOException', log)

    def test_token_file_replacement_keeps_the_previous_token(self):
        # トークンの更新でファイルを削除して作り直す間（無い → 空 → 新しい内容）・*.token を入れ替える間も、前回読み込んだトークンを送り
        # （空の Authorization を送らない）、新しい内容を置くと次のリクエストから切り替わる
        with workdir() as td:
            write_csv(td / 'api.csv', [['URL', 'メソッド']] + [[self.base + '/' + p, 'GET'] for p in ('a', 'b', 'c', 'd')])
            for kind, pattern, old_name, new_name in (('fixed', 'access_token.txt', 'access_token.txt', 'access_token.txt'),
                                                      ('glob', '*.token', 'a.token', 'b.token')):
                with self.subTest(file=pattern):
                    self.server.requests.clear()
                    tokens = td / ('tokens_' + kind)
                    tokens.mkdir()
                    (tokens / old_name).write_text('first-token', encoding='utf-8')

                    def replace(count, tokens=tokens, old_name=old_name, new_name=new_name, glob=(kind == 'glob')):
                        if count == 1:
                            (tokens / old_name).unlink()                                # 削除（作り直す前）
                        elif count == 2:
                            (tokens / new_name).write_text('', encoding='utf-8')        # 空（書き込みの前）
                        elif count == 3:
                            (tokens / new_name).write_text('second-token', encoding='utf-8')
                        if glob:
                            time.sleep(1.2)                                             # *.token のフォルダの確認は 1 秒に 1 回
                    self.server.after_request = replace
                    write_csv(td / ('settings_%s.csv' % kind), [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                                              ['access_token_dir', str(tokens)], ['access_token_file', pattern]])
                    out = td / ('out_' + kind)
                    out.mkdir()
                    self.generate('python', out, '-i', td / 'api.csv', '-s', td / ('settings_%s.csv' % kind))
                    results, log = self.run_plan(out / 'api_test.jmx', out / 'run')
                    self.assertEqual(len(results), 4, results)
                    self.assertEqual([r[2].get('Authorization') for r in self.server.requests],
                                     ['Bearer first-token', 'Bearer first-token', 'Bearer first-token', 'Bearer second-token'])

    # ------------------------------------------------------------------ merge（スレッドグループごとのトークン・接続先・データ）
    def test_merged_thread_groups_keep_tokens_hosts_and_data_apart(self):
        other = ThreadingHTTPServer(('127.0.0.1', 0), Receiver)
        other.requests = []
        thread = threading.Thread(target=other.serve_forever, daemon=True)
        thread.start()
        try:
            self.check_merged(other, 'http://127.0.0.1:%d' % other.server_port)
        finally:
            other.shutdown()
            other.server_close()
            thread.join()

    def check_merged(self, other, other_base):
        with workdir() as td:
            out = td / 'out'
            out.mkdir()
            for d in ('tokA', 'tokB'):
                (out / d).mkdir()
            (out / 'tokA' / 'access_token.txt').write_text('token-A1', encoding='utf-8')
            token_b = out / 'tokB' / 'b.token'
            token_b.write_text('token-B1', encoding='utf-8')
            # マージ先（CSV）: tokA のトークン・Excel データ testdata.xlsx・ENV=dev
            write_csv(td / 'api.csv', [['URL', 'メソッド', 'ヘッダ', '期待ステータス'],
                                       [self.base + '/base/one', 'GET', 'X-Env: ${ENV}\nX-Item: ${ITEM_CODE}', '200'],
                                       [self.base + '/base/two', 'GET', 'X-Env: ${ENV}\nX-Item: ${ITEM_CODE}', '200']])
            write_csv(td / 'settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['access_token_dir', 'tokA'],
                                            ['user_variables', 'ENV=dev']])
            # 追加する JMX（OpenAPI）: 別のサーバ・tokB の *.token・Excel データ other.xlsx・ENV=stg
            spec = {'openapi': '3.0.3', 'info': {'title': 'merged', 'version': '1'}, 'servers': [{'url': other_base + '/v1'}],
                    'paths': {'/items': {'get': {'responses': {'200': {'description': 'ok'}}}},
                              '/orders': {'post': {'requestBody': {'content': {'application/json': {'example': {'a': 1}}}},
                                                   'responses': {'200': {'description': 'ok'}}}}}}
            (td / 'api.json').write_text(json.dumps(spec), encoding='utf-8')
            write_csv(td / 'oa_settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_file', 'data/other.xlsx'],
                                               ['user_variables', 'ENV=stg']])
            write_csv(td / 'oa.csv', [['設定キー', '設定値'], ['TOKEN_DIR', 'tokB'], ['HEADERS', 'X-From: openapi'],
                                      ['API_HEADERS', 'X-Env: ${ENV}\nX-Other: ${OTHER_CODE}']])
            self.generate('python', out, '-i', td / 'api.csv', '-s', td / 'settings.csv')
            self.generate('python', out, '-i', td / 'api.json', '-s', td / 'oa_settings.csv', '-c', td / 'oa.csv',
                          option('python', 'use-examples'), option('python', 'seed'), '1')
            write_xlsx(out / 'data' / 'other.xlsx', [('data', [['OTHER_CODE'], ['O-1'], ['O-2']])])
            item = core.SPEC['sample_excel']['rows'][0][core.SPEC['sample_excel']['header'].index('ITEM_CODE')]
            for rt in RUNTIMES:
                with self.subTest(runtime=rt):
                    for name, extra in (('merged_%s.jmx' % rt, []), ('perapi_%s.jmx' % rt, [option(rt, 'per-api')])):
                        rc, log = cli(rt, 'merge', '-t', out / 'api_test.jmx', '-n', name,
                                      *(merge_args(rt, [out / 'merged.jmx']) + extra), cwd=out)
                        self.assertEqual(rc, 0, log)
                    # 1. スレッドグループ 2 つ: 追加した側のトークンだけを実行中に差し替える
                    self.server.requests.clear()
                    other.requests = []
                    token_b.write_text('token-B1', encoding='utf-8')

                    def rotate(count):
                        if count == 1:
                            token_b.write_text('token-B2-rotated', encoding='utf-8')
                    other.after_request = rotate
                    results, log = self.run_plan(out / ('merged_%s.jmx' % rt), td / ('run_' + rt))
                    self.assertTrue(all(r['success'] == 'true' for r in results), results)
                    self.assertEqual(sorted(urlsplit(r[1]).path for r in self.server.requests), ['/base/one', '/base/two'])
                    self.assertEqual(sorted(urlsplit(r[1]).path for r in other.requests), ['/v1/items', '/v1/orders'])
                    for method, target, headers, body in self.server.requests:
                        self.assertEqual(headers['Authorization'], 'Bearer token-A1')
                        self.assertEqual((headers['X-Env'], headers['X-Item']), ('dev', item))
                        self.assertNotIn('X-From', headers)
                    self.assertEqual([r[2]['Authorization'] for r in other.requests], ['Bearer token-B1', 'Bearer token-B2-rotated'])
                    for method, target, headers, body in other.requests:
                        self.assertEqual((headers['X-Env'], headers['X-From'], headers['X-Other']), ('stg', 'openapi', 'O-1'))
                    # 2. API ごとのスレッドグループ（同時に実行）: 同じトークンのファイルを共用し、Excel の行は順に払い出す
                    self.server.requests.clear()
                    other.requests = []
                    other.after_request = None
                    token_b.write_text('token-B1', encoding='utf-8')
                    results, log = self.run_plan(out / ('perapi_%s.jmx' % rt), td / ('run_perapi_' + rt))
                    self.assertTrue(all(r['success'] == 'true' for r in results), results)
                    self.assertEqual(len(self.server.requests), 2)
                    self.assertEqual(set(r[2]['Authorization'] for r in self.server.requests), {'Bearer token-A1'})
                    self.assertEqual(sorted(urlsplit(r[1]).path for r in other.requests), ['/v1/items', '/v1/orders'])
                    self.assertEqual(set(r[2]['Authorization'] for r in other.requests), {'Bearer token-B1'})
                    self.assertEqual(sorted(r[2]['X-Other'] for r in other.requests), ['O-1', 'O-2'])
                    self.assertEqual(len(set(r['threadName'].rsplit(' ', 1)[0] for r in results)), 3)

    @unittest.skipUnless(os.name == 'nt', 'ファイルのロックは Windows で確認する')
    def test_token_read_failure_never_uses_another_thread_groups_token(self):
        # v1.1.0 のスクリプトは読み込んだトークンを 1 つだけ共有していたため、読み込みに失敗すると、
        # ほかのスレッドグループ（別のフォルダ）のトークンを送っていた
        import msvcrt
        with workdir() as td:
            out = td / 'out'
            out.mkdir()
            for d in ('tokA', 'tokB'):
                (out / d).mkdir()
            (out / 'tokA' / 'access_token.txt').write_text('token-A1', encoding='utf-8')
            locked = out / 'tokB' / 'b.token'
            locked.write_text('token-B1', encoding='utf-8')
            write_csv(td / 'a.csv', [['URL', 'メソッド'], [self.base + '/a/1', 'GET'], [self.base + '/a/2', 'GET']])
            write_csv(td / 'a_set.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF'], ['access_token_dir', 'tokA']])
            write_csv(td / 'b.csv', [['URL', 'メソッド'], [self.base + '/b/1', 'GET'], [self.base + '/b/2', 'GET']])
            write_csv(td / 'b_set.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF'], ['access_token_dir', 'tokB'],
                                         ['access_token_file', '*.token']])
            self.generate('python', out, '-i', td / 'a.csv', '-s', td / 'a_set.csv', '-n', 'a.jmx')
            self.generate('python', out, '-i', td / 'b.csv', '-s', td / 'b_set.csv', '-n', 'b.jmx')
            rc, log = cli('python', 'merge', '-t', out / 'a.jmx', '-m', out / 'b.jmx', cwd=out)
            self.assertEqual(rc, 0, log)
            with locked.open('r+b') as f:
                msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
                try:
                    self.run_plan(out / 'a_merged.jmx', out / 'run', '-JLOOPS=3')
                finally:
                    f.seek(0)
                    msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
            sent = dict((p, set()) for p in ('a', 'b'))
            for method, target, headers, body in self.server.requests:
                sent[urlsplit(target).path.split('/')[1]].add(headers.get('Authorization', ''))
            self.assertEqual(sent['a'], {'Bearer token-A1'})
            self.assertEqual(len(self.server.requests), 12)
            self.assertNotIn('Bearer token-A1', sent['b'])

    # ------------------------------------------------------------------ perf 構成（性能・キャパシティ試験）
    # 短時間の試験でも送信量がそろうよう、設計応答時間を小さくしてスレッドを少なくする（1 スレッドの送信間隔を短くする）
    PERF_PROPS = ('-Jsample_variables=API_ID,CONTAINER,CATEGORY,STAGE_NO,PHASE,TARGET_FACTOR', '-JRUN_ID=T1',
                  '-JDESIGN_RT_SEC_M=0.3', '-JDESIGN_RT_SEC_B=0.3')

    def perf_plan(self, td):
        out = td / 'out'
        (out / 'tok').mkdir(parents=True)
        (out / 'tok' / 'access_token.txt').write_text('perf-token', encoding='utf-8')
        (out / 'data').mkdir()
        (out / 'data' / 'm1.tsv').write_text('M1_BODY\n{"n":1}\n{"n":2}\n', encoding='utf-8')
        write_csv(td / 'perf.csv', [['No', 'API名', 'URL', 'メソッド', 'リクエストボディ', 'ボディ形式', '負荷区分', '送信量(件/時)', '集計グループ',
                                     'データファイル'],
                                    ['1', 'm1', self.base + '/m1', 'POST', '${M1_BODY}', 'json', '計測', '36000', 'IN', 'data/m1.tsv'],
                                    # data/m2.tsv は置かない（generate がテストデータのひな形を作成する）
                                    ['2', 'm2', self.base + '/m2', 'POST', '${M2_BODY}', 'json', '計測', '36000', 'IN', 'data/m2.tsv'],
                                    ['3', 'b1', self.base + '/b1', 'GET', '', '', '背景', '7200', 'SF', '']])
        write_csv(td / 'perf_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                             ['access_token_dir', 'tok']])
        self.generate('python', out, '-i', td / 'perf.csv')
        return out / 'api_test.jmx'

    @unittest.skipUnless(POWERSHELL, 'PowerShell が必要です')
    def test_windows_perf_runner_loads_jmx_with_installation_aliases(self):
        with workdir() as td:
            write_csv(td / 'api.csv', [['No', 'URL', 'メソッド', '負荷区分', '集計グループ', '送信量(件/時)'],
                                       ['1', self.base + '/ping', 'GET', '計測', 'IN', '36000']])
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf']])
            out = td / 'plan and results'
            self.generate('powershell', out, '-i', td / 'api.csv', '-n', 'fast_stb4.jmx')
            home = JMETER.resolve()
            if os.name == 'nt':
                command = ['cmd.exe', '/d', '/c', str(out / 'run/run_fast_stb4.bat')]
            else:
                # Linux では .bat の代わりに同じ JMETER_BIN と引数を実際の JMeter に渡す。
                real_home = home
                home = td / 'JMeter install'
                shutil.copytree(real_home / 'bin', home / 'bin')
                (home / 'lib').symlink_to(real_home / 'lib', target_is_directory=True)
                bat = home / 'bin/jmeter.bat'
                bat.write_text('#!/bin/sh\nexec java -Xms64m -Xmx256m -jar "${JMETER_BIN}ApacheJMeter.jar" "$@"\n')
                bat.chmod(0o755)
                command = [POWERSHELL, '-NoProfile', '-File', str(out / 'run/run_fast_stb4.ps1')]
            caller = td / 'caller'
            caller.mkdir()
            shadow = caller / 'saveservice.properties'
            shadow.write_text('# missing jmeterTestPlan mapping\n')
            env = dict(os.environ, JMETER_HOME=str(home), JMETER_BIN=str(td / 'other installation') + os.sep,
                       HEAP='-Xms64m -Xmx256m')
            args = ['p1', '-y', '--no-zip', '-JSEND_ONLY=IN:M', '-JRAMPUP_SEC=1', '-JHOLD_SEC=3', '-JSETTLE_SEC=0',
                    '-JAPI01_RATE_PH=36000', '-JAPI01_THREADS=1', '-JPROTOCOL=http',
                    '-JHOST=127.0.0.1', '-JPORT=' + str(self.server.server_port)]
            for extra in (['-Jsaveservice_properties=' + str(shadow)], []):
                result = subprocess.run(command + args + extra, cwd=caller, env=env, stdin=subprocess.DEVNULL,
                                        stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
                if extra:
                    self.assertNotEqual(result.returncode, 0, result.stdout)
                    self.assertIn(b'CannotResolveClassException: jmeterTestPlan', result.stdout)
                    self.assertEqual(self.server.requests, [])
                else:
                    self.assertEqual(result.returncode, 0, result.stdout)
                    self.assertTrue(self.server.requests)
                    self.assertEqual({path for _, path, _, _ in self.server.requests}, {'/ping'})
                    self.assertTrue(list((out / 'results').glob('*/report_all/index.html')))

    @unittest.skipUnless(os.name == 'nt' and POWERSHELL, 'Windows PowerShell が必要です')
    def test_windows_perf_runner_overrides_relative_user_properties_and_special_paths(self):
        with workdir() as td:
            write_csv(td / 'api.csv', [['No', 'URL', 'メソッド', '負荷区分', '集計グループ', '送信量(件/時)'],
                                       ['1', self.base + '/ping', 'GET', '計測', 'IN', '36000']])
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf']])
            out = td / 'plan (1)&test'
            self.generate('powershell', out, '-i', td / 'api.csv', '-n', 'fast_stb4.jmx')

            # user.properties が saveservice_properties=saveservice.properties を持ち、起動フォルダに壊れたファイルがある場合 +
            # 引用符と末尾の \ 付き JMETER_HOME + 特殊文字（空白・括弧・&）を含むフォルダと引数で実行が成功すること
            cfg_dir = td / 'cfg'
            cfg_dir.mkdir()
            user_props = cfg_dir / 'user.properties'
            user_props.write_text('saveservice_properties=saveservice.properties\n', encoding='ascii')
            main_props = cfg_dir / 'jmeter.properties'
            main_props.write_text('user.properties=' + str(user_props).replace('\\', '\\\\') + '\n', encoding='ascii')
            caller = td / 'caller'
            caller.mkdir()
            (caller / 'saveservice.properties').write_text('# broken caller saveservice\n', encoding='ascii')

            env = dict(os.environ, JMETER_HOME='"' + str(JMETER.resolve()) + os.sep + '"', HEAP='-Xms64m -Xmx256m')
            ps_args = ['p1', '-y', '--no-zip', '-p', str(main_props), '-JSEND_ONLY=IN:M', '-JRAMPUP_SEC=1',
                       '-JHOLD_SEC=2', '-JSETTLE_SEC=0', '-JAPI01_RATE_PH=36000', '-JAPI01_THREADS=1',
                       '-JPROTOCOL=http', '-JHOST=127.0.0.1', '-JPORT=' + str(self.server.server_port),
                       '-JFILTER=(a|b)&c']
            cmd_line = 'cmd.exe /d /s /c "' + ' '.join('"' + str(x) + '"' for x in [out / 'run/run_fast_stb4.bat'] + ps_args) + '"'
            result = subprocess.run(cmd_line, cwd=caller, env=env, stdin=subprocess.DEVNULL,
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
            self.assertEqual(result.returncode, 0, result.stdout)
            self.assertTrue(self.server.requests)
            self.assertEqual({path for _, path, _, _ in self.server.requests}, {'/ping'})
            self.assertTrue(list((out / 'results').glob('*/report_all/index.html')))

    @unittest.skipUnless(os.name == 'nt' and POWERSHELL, 'Windows PowerShell が必要です')
    def test_windows_direct_run_overrides_relative_user_properties(self):
        with workdir() as td:
            write_csv(td / 'api.csv', [['API名', 'URL', 'メソッド', '期待ステータス'],
                                       ['ping', self.base + '/ping', 'GET', '200']])
            out = td / 'out'
            out.mkdir()
            self.generate('powershell', out, '-i', td / 'api.csv')
            cfg_dir = td / 'cfg'
            cfg_dir.mkdir()
            user_props = cfg_dir / 'user.properties'
            user_props.write_text('saveservice_properties=saveservice.properties\n', encoding='ascii')
            main_props = cfg_dir / 'jmeter.properties'
            main_props.write_text('user.properties=' + str(user_props).replace('\\', '\\\\') + '\n', encoding='ascii')
            caller = td / 'caller'
            caller.mkdir()
            (caller / 'saveservice.properties').write_text('# broken caller saveservice\n', encoding='ascii')
            env = dict(os.environ, JMETER_HOME='"' + str(JMETER.resolve()) + os.sep + '"')
            bat = Path(__file__).resolve().parent.parent / 'jmeter_api_tool.bat'
            result = subprocess.run(['cmd.exe', '/d', '/c', str(bat), 'run', '-t', str(out / 'api_test.jmx'), '-o',
                                     str(td / 'result'), '-Heap', '256m', '-ExtraArgs', '-p ' + str(main_props),
                                     '-FailOnError'], cwd=caller, env=env, stdin=subprocess.DEVNULL,
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
            self.assertEqual(result.returncode, 0, result.stdout)
            self.assertEqual({path for _, path, _, _ in self.server.requests}, {'/ping'})

    def test_perf_structure_sends_each_api_at_its_rate(self):
        with workdir() as td:
            jmx = self.perf_plan(td)
            run = td / 'run'
            results, log = self.run_plan(jmx, run, '-JPATTERN=P3', '-JRAMPUP_SEC=3', '-JHOLD_SEC=10', '-JSETTLE_SEC=2', '-JSTEP_RAMP_SEC=2',
                                         *self.PERF_PROPS)
            labels = set(r['label'] for r in results)
            self.assertEqual(labels, {'API01_IN_計測_m1', 'API02_IN_計測_m2', 'API03_SF_背景_b1'})
            self.assertTrue(all(r['success'] == 'true' for r in results), [r for r in results if r['success'] != 'true'][:3])
            self.assertTrue(set(r['PHASE'] for r in results) <= {'RAMP', 'SETTLE', 'EVAL', 'TRANS', 'END'})
            self.assertEqual(set(r['API_ID'] for r in results), {'API01', 'API02', 'API03'})
            # アクセストークン（スレッドグループごとの読込）・API ごとのテストデータ（TSV）
            self.assertEqual(set(h.get('Authorization') for m, t, h, b in self.server.requests), {'Bearer perf-token'})
            bodies = set(b for m, t, h, b in self.server.requests if urlsplit(t).path == '/m1')
            self.assertEqual(bodies, {b'{"n":1}', b'{"n":2}'})
            # データファイルが無かった API は、generate が作成したひな形（仮の JSON）の行を順に送る
            bodies = set(b for m, t, h, b in self.server.requests if urlsplit(t).path == '/m2')
            samples = set(('{"_sample":"M2-%06d","_note":"REPLACE_WITH_REAL_REQUEST_JSON"}' % k).encode() for k in range(1, 6))
            self.assertTrue(bodies and bodies <= samples, bodies)
            # 実行計画・区間時刻表・集計 CSV（評価区間の送信量）
            for name in ('perf_plan_T1.txt', 'perf_windows_T1.csv', 'perf_report_cmds_T1.txt', 'perf_minutely_T1.csv'):
                self.assertTrue((run / name).is_file(), name)
            with (run / 'perf_summary_T1.csv').open(encoding='utf-8-sig', newline='') as f:
                rows = list(csv.DictReader(f))
            evals = [r for r in rows if r['PHASE'] == 'EVAL']
            self.assertEqual(sorted(set(r['STAGE_NO'] for r in evals)), ['1', '2', '3'])
            for stage, factor in (('1', 1.0), ('3', 1.5)):
                sub = [r for r in evals if r['STAGE_NO'] == stage and r['API_ID'] == 'SUB_M'][0]
                self.assertAlmostEqual(float(sub['TARGET_TPS']), 20 * factor, places=3)
                self.assertLess(abs(float(sub['DEVIATION_PCT'])), 25, sub)
            self.assertIn('PERF', log)
            # 本番モード（DEBUG_LOG を指定しない）はデバッグログを書かない
            self.assertEqual(list(run.glob('debug_requests_*')), [])

    def test_perf_debug_log_records_each_request(self):
        # デバッグモード（-JDEBUG_LOG。実行スクリプトの --debug）: 全リクエストを 1 行ずつ、送信先 URL・HTTP ステータスコード・
        # レスポンスメッセージ・リクエストボディ（URL クエリとデータファイルから送った値）・リクエストヘッダ（共通ヘッダ・API 別ヘッダ・
        # ヘッダ CSV）・エラー詳細の順で書く
        # 認可情報（アクセストークン読込が付ける Authorization: Bearer …）は、ヘッダ名だけを残して値を *** にする（送信はそのまま）。
        # Cookie の値もデバッグログに書かない
        with workdir() as td:
            out = td / 'out'
            (out / 'data').mkdir(parents=True)
            (out / 'tok').mkdir()
            (out / 'tok' / 'access_token.txt').write_text('secret-value', encoding='utf-8')
            (out / 'data' / 'g.tsv').write_text('G_Q\nabc\ndef\n', encoding='utf-8')
            write_csv(td / 'dbg.csv', [['No', 'API名', 'URL', 'メソッド', 'ヘッダ', 'リクエストボディ', 'ボディ形式', '負荷区分', '送信量(件/時)', 'データファイル'],
                                       ['1', 'j', self.base + '/j?mode=check', 'POST', 'User-ID: u001\nX-Api: v1\nCookie: SESSION=cookie-secret',
                                        '{"user":{"id":"u001","name":"山田"},"items":[{"code":"A1"}]}', 'json', '計測', '36000', 'data/j.tsv'],
                                       ['2', 'g', self.base + '/g?q=${G_Q}', 'GET', 'X-Api: v2', '', '', '背景', '36000', 'data/g.tsv'],
                                       ['3', 'e', self.base + '/failure', 'POST', 'X-Err: yes', '{"n":1}', 'json', '背景', '7200', '']])
            write_csv(td / 'dbg_headers.csv', [['No', 'ヘッダ名', 'データファイル'], ['1', 'User-ID', 'data/API01_headers.csv']])
            write_csv(td / 'dbg_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                                ['common_headers', 'X-Common: cval'], ['access_token_dir', 'tok']])
            self.generate('python', out, '-i', td / 'dbg.csv')
            # j.tsv と API01_headers.csv は generate が作成。それぞれの 3 行目にほかの値を追加する
            lines = (out / 'data' / 'j.tsv').read_text(encoding='utf-8').split('\n')
            self.assertEqual(lines[:2], ['API01_user_id\tAPI01_user_name\tAPI01_items_1_code', 'u001\t山田\tA1'])
            with (out / 'data' / 'j.tsv').open('a', encoding='utf-8', newline='') as f:
                f.write('u002\t鈴木\tZ9\n')
            write_csv(out / 'data' / 'API01_headers.csv', [['User-ID'], ['u001'], ['u002']], bom=False)
            run = td / 'run'
            results, log = self.run_plan(out / 'api_test.jmx', run, '-JPATTERN=P1', '-JRAMPUP_SEC=2', '-JHOLD_SEC=4', '-JSETTLE_SEC=1',
                                         '-JDEBUG_LOG=true', *self.PERF_PROPS)
            raw = (run / 'debug_requests_T1.txt').read_bytes()
            self.assertTrue(raw.startswith(b'\xef\xbb\xbf'), 'BOM 付き UTF-8')
            text = raw.decode('utf-8-sig').replace('\r\n', '\n')
            comments = [x for x in text.split('\n') if x.startswith('#')]
            reqs = [x for x in text.split('\n') if re.match(r'\d{4}-\d\d-\d\d \d\d:\d\d:\d\d\.\d{3} \| (OK|NG) \| ', x)]
            self.assertEqual(len(comments), 4, comments)                          # 説明 3 行・最後に合計（Z01）
            self.assertEqual(len(reqs), len(results))                             # 1 リクエスト 1 行（JTL の行と同じ数）
            ng = len([r for r in results if r['success'] != 'true'])
            self.assertEqual(comments[-1].split('  ', 1)[1], '合計 %d 件（OK %d 件 ／ NG %d 件）' % (len(reqs), len(reqs) - ng, ng))
            self.assertTrue(text.rstrip('\n').endswith(comments[-1]))
            # 左からの出力順（ステータス → レスポンスメッセージ → リクエストボディ → リクエストヘッダ（→ エラー））を全行で確認
            for r in reqs:
                cols = r.split(' | ')
                self.assertGreaterEqual(len(cols), 8, r)
                self.assertTrue(cols[4].startswith('ステータス: '), r)
                self.assertTrue(cols[5].startswith('レスポンスメッセージ: '), r)
                self.assertTrue(cols[6].startswith('リクエストボディ: '), r)
                self.assertTrue(cols[7].startswith('リクエストヘッダ: '), r)
            before_hdr = lambda x: ' | '.join(x.split(' | ')[2:7])
            hdr_part = lambda x: x.split(' | ')[7]
            j_rows = [x for x in reqs if ' | API01_' in x]
            self.assertEqual(set(before_hdr(x) for x in j_rows),
                             {'API01_計測_j | POST %s/j?mode=check | ステータス: 200 | レスポンスメッセージ: OK | '
                              'リクエストボディ: mode=check, user_id=%s, user_name=%s, items_1_code=%s'
                              % (self.base, a, b, c) for a, b, c in (('u001', '山田', 'A1'), ('u002', '鈴木', 'Z9'))})
            self.assertEqual(set(re.search(r'User-ID: (u\d+)', hdr_part(x)).group(1) for x in j_rows), {'u001', 'u002'})
            for x in j_rows:
                self.assertIn('X-Api: v1', hdr_part(x))
                self.assertIn('X-Common: cval', hdr_part(x))
                self.assertIn('Content-Type: application/json', hdr_part(x))
            g_rows = [x for x in reqs if ' | API02_' in x]
            self.assertEqual(set(before_hdr(x) for x in g_rows),
                             {'API02_背景_g | GET %s/g?q=%s | ステータス: 200 | レスポンスメッセージ: OK | リクエストボディ: q=%s'
                              % (self.base, v, v) for v in ('abc', 'def')})
            for x in g_rows:
                self.assertIn('X-Api: v2', hdr_part(x))
                self.assertIn('X-Common: cval', hdr_part(x))
            e_rows = [x for x in reqs if ' | API03_' in x]
            self.assertEqual(set(x.split(' | ', 1)[1].split(' | リクエストヘッダ: ')[0] for x in e_rows),
                             {'NG | API03_背景_e | POST %s/failure | ステータス: 500 | レスポンスメッセージ: Internal Server Error | リクエストボディ: n=1' % self.base})
            for x in e_rows:
                self.assertIn('X-Err: yes', hdr_part(x))
                self.assertIn('X-Common: cval', hdr_part(x))
                self.assertTrue(x.endswith(' | エラー: HTTPステータスが2xx以外 ／ 応答: {"ok": true, "token": "extracted-value"}'), x)
            self.assertEqual(ng, len(e_rows))
            # 秘密の値: デバッグログには書かない（ヘッダ名と *** だけ）。サーバには、これまでどおりの値を送る。
            # Cookie: JMeter 5.6.3（HTTPHC4Impl）は、送信したヘッダの一覧（getRequestHeaders）に Cookie を含めない（getAllHeadersExceptCookie）
            # ため、デバッグログに Cookie の行は無い。Cookie の行を *** にすることは debug_scenario.groovy で確かめる
            self.assertNotIn('secret-value', text)
            self.assertNotIn('cookie-secret', text)
            for x in reqs:
                self.assertIn('Authorization: ***', hdr_part(x))
                self.assertNotRegex(hdr_part(x), r'(?i)cookie: (?!\*\*\*)')
            self.assertEqual(set(h.get('Authorization') for m, t, h, b in self.server.requests), {'Bearer secret-value'})
            self.assertEqual(set(h.get('Cookie') for m, t, h, b in self.server.requests if urlsplit(t).path == '/j'),
                             {'SESSION=cookie-secret'})

    @unittest.skipUnless((os.name == 'nt' and POWERSHELL) or BASH, 'run スクリプトを実行できません')
    def test_perf_run_script_debug_end_to_end(self):
        # 生成された run 配下のスクリプト（--debug）を実際の JMeter 5.6.3 で実行し、標準出力と debug_requests_<RUN_ID>.txt を確認
        with workdir() as td:
            write_csv(td / 'api.csv', [['No', 'API名', 'URL', 'メソッド', 'ヘッダ', 'リクエストボディ', 'ボディ形式', '負荷区分', '送信量(件/時)'],
                                       ['1', 'ok', self.base + '/ok', 'POST', 'User-ID: u99\nX-Role: perf', '{"k":"v"}', 'json', '計測', '7200']])
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                                ['common_headers', 'X-App: demo']])
            runners = []
            if os.name == 'nt' and POWERSHELL:
                runners.append(('bat', 'powershell', ['cmd.exe', '/d', '/c', 'run\\run_api_test.bat']))
            if BASH:
                runners.append(('sh', 'bash', [BASH, 'run/run_api_test.sh']))
            env = dict(os.environ, JMETER_HOME=str(JMETER), HEAP='-Xms128m -Xmx256m -XX:MaxMetaspaceSize=128m')
            for kind, rt, cmd in runners:
                with self.subTest(runner=kind):
                    out = td / ('out_' + kind)
                    self.generate(rt, out, '-i', td / 'api.csv')
                    res = subprocess.run([cmd[0]] + cmd[1:-1] + [str(out / cmd[-1]), 'p0', '-y', '--no-zip', '--debug',
                                                                  '-JRAMPUP_SEC=1', '-JHOLD_SEC=2', '-JSETTLE_SEC=0'],
                                         cwd=str(out), env=env, stdin=subprocess.DEVNULL,
                                         stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
                    out_text = _decode(res.stdout)
                    self.assertEqual(res.returncode, 0, out_text)
                    dbg_files = list((out / 'results').glob('P0_*/debug_requests_P0_*.txt'))
                    self.assertEqual(len(dbg_files), 1, out_text)
                    dbg_lines = [l for l in dbg_files[0].read_text(encoding='utf-8-sig').splitlines()
                                 if re.match(r'\d{4}-\d\d-\d\d \d\d:\d\d:\d\d\.\d{3} \| ', l)]
                    self.assertTrue(dbg_lines, out_text)
                    line = dbg_lines[0]
                    cols = line.split(' | ')
                    self.assertEqual(cols[2:7], ['API01_計測_ok', 'POST %s/ok' % self.base, 'ステータス: 200', 'レスポンスメッセージ: OK', 'リクエストボディ: k=v'], line)
                    self.assertTrue(cols[7].startswith('リクエストヘッダ: '), line)
                    self.assertIn('User-ID: u99', cols[7])
                    self.assertIn('X-Role: perf', cols[7])
                    self.assertIn('X-App: demo', cols[7])
                    self.assertIn('--- デバッグログ（--debug。1 リクエスト 1 行: 送信時刻 | 結果 | HTTP リクエストの名前 | メソッド URL | ステータス | レスポンスメッセージ | リクエストボディ | リクエストヘッダ | エラー） ---', out_text)
                    self.assertIn(line, out_text)

    @staticmethod
    def trend_tables(lines):
        """コンソールの [監視] の定期の表示にある「定常期間の推移」の表を、表示の順に返す: [({API・合計: 行}, 動作中の API の数の推移), …]"""
        tables = []
        for i, x in enumerate(lines):
            if not x.startswith('  --- 定常期間の推移（'):
                continue
            rows, run = {}, None
            for y in lines[i + 2:]:
                m = re.match(r'^  動作中の API((?:\s+[-\d]+)+)\s+（', y)
                if m:
                    run = m.group(1).split()
                    break
                if not y.startswith('  ') or y.startswith('  ---'):
                    break
                rows[y.split()[0]] = y
            tables.append((rows, run))
        return tables

    @staticmethod
    def trend_values(row):
        """定常期間の推移の API（または 合計）の行の、Active の推移（左が古く、右端が今回）"""
        t = row.split()
        n = (len(t) - (3 if t[0] == '合計' else 4)) // 3
        return t[2:2 + n]

    def test_perf_console_monitor_shows_active_threads_and_steady_state(self):
        # 実行中の状況表示（C02）: JMeter のコンソールに、summary の行に続けて [監視] の行で、API 別の Active スレッド数（JMeter 5.6.3 の
        # スレッドグループから読む）・起動待ち・終了・送信量を表示し、全スレッドの起動（●）・定常状態への移行（★。実際の送信量で確認）・
        # 評価区間の開始（◆）・全区間の終わり（■）を表示する。定常期間（Ramp-Up の後）は、API 別の Active スレッド数・合計・動作中の API の数の
        # 推移（定常期間の推移）も表示する。jmeter.log には出来事を「PERF 監視」の行で残し、負荷の制御は変わらない
        with workdir() as td:
            jmx = self.perf_plan(td)
            run = td / 'run'
            run.mkdir()
            cmd = [JAVA, '-Xms128m', '-Xmx256m', '-jar', str(JMETER / 'bin' / 'ApacheJMeter.jar'), '-n', '-t', str(jmx),
                   '-l', str(run / 'result.jtl'), '-j', str(run / 'jmeter.log'), '-JRESULT_DIR=' + str(run),
                   '-Jjmeter.save.saveservice.subresults=false', '-Jsummariser.interval=10', '-JPATTERN=P1', '-JRAMPUP_SEC=2',
                   '-JHOLD_SEC=36', '-JSETTLE_SEC=12', '-JMONITOR_SEC=5'] + list(self.PERF_PROPS)
            result = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=240)
            console = _decode(result.stdout)
            raw = (run / 'jmeter.log').read_bytes()
            try:
                log = raw.decode('utf-8')
            except UnicodeDecodeError:
                log = raw.decode('cp932', errors='replace')          # Windows の JMeter は jmeter.log を MS932 で書く
            self.assertEqual(result.returncode, 0, console + log)
            lines = [x.rstrip('\r') for x in console.split('\n')]
            self.assertTrue(any(x.startswith('[監視] ') and '▲ 試験を開始しました' in x for x in lines), console)
            self.assertTrue(any(x.startswith('  API    区分  グループ  Active /  計画  起動待ち   終了  状態') for x in lines), console)
            # API ごとのスレッドグループの Active スレッド数（計画 = 設計応答時間 0.3 秒・安全係数 1.2 から: API01 / API02 = 4、API03 = 2）
            for aid, threads in (('API01', 4), ('API02', 4), ('API03', 2)):
                self.assertTrue(any(x.startswith('  %s  ' % aid) and ('%6d / %5d' % (threads, threads)) in x and '動作中' in x for x in lines), (aid, console))
            for mark in ('● 全スレッドが起動しました（Ramp-Up 完了）: 起動 10 / 10 スレッド', '★ 定常状態に移行しました（ステージ1',
                         '◆ ステージ1 の評価区間（EVAL）を開始しました', '■ 予定の全区間（0:00:38）が終わります'):
                self.assertTrue(any(x.startswith('[監視] ') and mark in x for x in lines), (mark, console))
            self.assertTrue(any(x.startswith('summary +') for x in lines), console)
            self.assertIn('PERF 監視 ★ 定常状態に移行しました（ステージ1', log)
            self.assertNotIn('PERF C02', log)                           # 表示に失敗していない
            # 定常期間の推移（Ramp-Up の後の定期の表示に加える表）: API 別の Active スレッド数の直近 6 回分（スレッドグループの値）・合計・
            # 動作中の API の数。表示のたびに 1 回分ずつ増える
            trends = self.trend_tables(lines)
            self.assertGreaterEqual(len(trends), 3, console)
            self.assertTrue(any(x.startswith('  --- 定常期間の推移（5 秒ごとの直近 6 回。') for x in lines), console)
            t_rows, t_run = trends[-1]
            n = min(6, len(trends))
            for aid, threads in (('API01', 4), ('API02', 4), ('API03', 2)):
                self.assertEqual(self.trend_values(t_rows[aid]), [str(threads)] * n, (aid, console))
            self.assertEqual(self.trend_values(t_rows['合計']), ['10'] * n, console)
            self.assertEqual(t_run, ['3'] * n, console)                 # 動作中の API（3 件とも Active が 1 以上）
            # 負荷の制御（C01）は変わらない: 評価区間の送信量は目標どおり
            with (run / 'perf_summary_T1.csv').open(encoding='utf-8-sig', newline='') as f:
                rows = list(csv.DictReader(f))
            total = [r for r in rows if r['PHASE'] == 'EVAL' and r['API_ID'] == 'TOTAL'][0]
            self.assertLess(abs(float(total['DEVIATION_PCT'])), 10, total)

    def test_perf_steady_summary_only_suppresses_post_steady_monitor(self):
        # perf 構成 + STEADY_SUMMARY_ONLY=true:
        # Ramp-Up 中の [監視] と ★ 定常状態への移行までは通常表示し、定常移行後は JMeter CLI 標準の summary 表示のみ
        # （[監視] 定期表・定常期間の推移・◆ はコンソールに出さない。jmeter.log への記録と ■ 全区間終了、集計 CSV は正常）
        with workdir() as td:
            jmx = self.perf_plan(td)
            run = td / 'run'
            run.mkdir()
            cmd = [JAVA, '-Xms128m', '-Xmx256m', '-jar', str(JMETER / 'bin' / 'ApacheJMeter.jar'), '-n', '-t', str(jmx),
                   '-l', str(run / 'result.jtl'), '-j', str(run / 'jmeter.log'), '-JRESULT_DIR=' + str(run),
                   '-Jjmeter.save.saveservice.subresults=false', '-Jsummariser.interval=6', '-JPATTERN=P1', '-JRAMPUP_SEC=2',
                   '-JHOLD_SEC=36', '-JSETTLE_SEC=14', '-JMONITOR_SEC=2', '-JSTEADY_SUMMARY_ONLY=true'] + list(self.PERF_PROPS)
            result = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=240)
            console = _decode(result.stdout)
            raw = (run / 'jmeter.log').read_bytes()
            try:
                log = raw.decode('utf-8')
            except UnicodeDecodeError:
                log = raw.decode('cp932', errors='replace')
            self.assertEqual(result.returncode, 0, console + log)
            lines = [x.rstrip('\r') for x in console.split('\n')]
            self.assertTrue(any(x.startswith('[監視] ') and '▲ 試験を開始しました' in x for x in lines), console)
            self.assertTrue(any('STEADY_SUMMARY_ONLY=true' in x for x in lines), console)
            star_matches = [i for i, x in enumerate(lines) if x.startswith('[監視] ') and '★ 定常状態に移行しました' in x]
            self.assertTrue(star_matches, console)
            star_idx = star_matches[0]
            # ★ の枠線（=====）の次の行から ■ 予定の全区間 までが定常監視区間
            after_star = next(i for i in range(star_idx + 1, len(lines)) if lines[i].startswith('=====')) + 1
            end_idx = next(i for i in range(after_star, len(lines)) if lines[i].startswith('[監視] ') and '■ 予定の全区間（' in lines[i])
            mid = lines[after_star:end_idx]
            self.assertTrue(any(x.startswith(('summary +', 'summary =')) for x in mid), ('定常中に標準 summary が表示されること', mid))
            self.assertFalse(any(x.startswith('[監視] ') for x in mid), ('定常中に [監視] を表示しないこと', mid))
            self.assertFalse(any('定常期間の推移' in x or '区分  グループ' in x for x in mid), ('定常中に拡張表を表示しないこと', mid))
            self.assertIn('STEADY_SUMMARY_ONLY_ACTIVE', log)
            self.assertIn('PERF 監視 ◆ ステージ1 の評価区間（EVAL）を開始しました', log)
            self.assertNotIn('PERF C02', log)
            with (run / 'perf_summary_T1.csv').open(encoding='utf-8-sig', newline='') as f:
                rows = list(csv.DictReader(f))
            total = [r for r in rows if r['PHASE'] == 'EVAL' and r['API_ID'] == 'TOTAL'][0]
            self.assertLess(abs(float(total['DEVIATION_PCT'])), 15, total)

    # ------------------------------------------------------------------ perf_manual 構成（定常稼働への移行を人が判断する）
    MANUAL_PROPS = ('-Jjmeter.save.saveservice.subresults=false', '-Jsummariser.interval=10', '-JPATTERN=P1', '-JRAMPUP_SEC=2', '-JHOLD_SEC=12',
                    '-JMONITOR_SEC=2', '-JREADY_COUNT=2', '-Jsample_variables=API_ID,CONTAINER,CATEGORY,STAGE_NO,PHASE,TARGET_FACTOR', '-JRUN_ID=T1',
                    '-JDESIGN_RT_SEC_M=0.3', '-JDESIGN_RT_SEC_B=0.3')

    def perf_manual_plan(self, td):
        out = td / 'out'
        out.mkdir(parents=True)
        write_csv(td / 'manual.csv', [['No', 'API名', 'URL', 'メソッド', '負荷区分', '送信量(件/時)', '集計グループ'],
                                      ['1', 'm1', self.base + '/m1', 'GET', '計測', '36000', 'IN'],
                                      ['2', 'b1', self.base + '/b1', 'GET', '背景', '7200', 'SF']])
        write_csv(td / 'manual_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf_manual'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
        self.generate('python', out, '-i', td / 'manual.csv')
        return out / 'api_test.jmx'

    def run_manual(self, jmx, run, order, *props):
        """perf_manual の JMX を実行し、order（steady / stop / None）の指示を出す。戻り値: (コンソール, jmeter.log, JTL の行, 指示した時刻, 終了した時刻)
        steady は立ち上がりの条件を満たした（実行状況の READY=2/2）後、stop は 10 秒後に、結果フォルダに指示のファイルを作る"""
        run.mkdir(parents=True)
        cmd = [JAVA, '-Xms128m', '-Xmx256m', '-jar', str(JMETER / 'bin' / 'ApacheJMeter.jar'), '-n', '-t', str(jmx), '-l', str(run / 'result.jtl'),
               '-j', str(run / 'jmeter.log'), '-JRESULT_DIR=' + str(run)] + list(self.MANUAL_PROPS) + list(props)
        t0 = time.time()
        proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        buf = []
        reader = threading.Thread(target=lambda: buf.append(proc.stdout.read()), daemon=True)
        reader.start()
        status = run / 'perf_status_T1.txt'
        trig = None
        try:
            while proc.poll() is None and time.time() - t0 < 150:
                time.sleep(0.3)
                if trig is not None or order is None or not status.is_file():
                    continue
                try:
                    text = status.read_text(encoding='utf-8')
                except OSError:
                    continue
                if (order == 'steady' and 'READY=2/2' in text) or (order == 'stop' and time.time() - t0 > 10):
                    (run / ('%s_T1.flag' % order)).write_text(order + '\nREQUESTED_AT=x\nUSER=tester\nHOST=pc01\n', encoding='utf-8')
                    trig = time.time() - t0
            proc.wait(timeout=90)
        finally:
            if proc.poll() is None:
                proc.kill()
        end = time.time() - t0
        reader.join(10)
        proc.stdout.close()
        console = _decode(buf[0] if buf else b'')
        raw = (run / 'jmeter.log').read_bytes()
        try:
            log = raw.decode('utf-8')
        except UnicodeDecodeError:
            log = raw.decode('cp932', errors='replace')          # Windows の JMeter は jmeter.log を MS932 で書く
        self.assertEqual(proc.returncode, 0, console + log)
        with (run / 'result.jtl').open(encoding='utf-8-sig', newline='') as f:
            rows = list(csv.DictReader(f))
        return console, log, rows, trig, end

    def summary_rows(self, run):
        with (run / 'perf_summary_T1.csv').open(encoding='utf-8-sig', newline='') as f:
            return list(csv.DictReader(f))

    def test_perf_manual_waits_for_the_steady_order(self):
        # perf_manual: Ramp-Up の後は定常稼働の指示を待ち（立ち上がりの推移・判定を表示し、条件を満たすと ◎）、指示のファイル（steady）を受け付けた
        # 時刻から評価区間（HOLD_SEC 秒）を始め、各スレッドの終了時刻を設定し直して、指示の HOLD_SEC 秒後に終わる（JMeter 5.6.3 のスレッドグループ）
        with workdir() as td:
            jmx = self.perf_manual_plan(td)
            run = td / 'run'
            console, log, rows, trig, end = self.run_manual(jmx, run, 'steady', '-JSTARTUP_WAIT_SEC=90')
            self.assertIsNotNone(trig, console)
            lines = [x.rstrip('\r') for x in console.split('\n')]
            for mark in ('▲ 試験を開始しました', '● 全スレッドが起動しました（Ramp-Up 完了）: 起動 6 / 6 スレッド', '■ Ramp-Up の予定の時間が終わりました',
                         '◎ 立ち上がりの条件を満たしました', '★ 定常稼働に移行しました（定常稼働の指示 ', '■ 予定の全区間（'):
                self.assertTrue(any(x.startswith('[監視] ') and mark in x for x in lines), (mark, console))
            self.assertTrue(any(x.startswith('  --- 立ち上がりの推移（2 秒ごとの直近 6 回。') for x in lines), console)
            self.assertTrue(any(x.startswith('  [立ち上がりの判定] 全スレッドの起動 ○ 6 / 6 ') for x in lines), console)
            self.assertTrue(any(x.startswith('  API01      4 ') and x.rstrip().endswith('OK') for x in lines), console)
            self.assertIn('PERF ★ 定常稼働の指示を受け付けました（x tester@pc01）。評価区間（EVAL）', log)
            self.assertIn('PERF 監視 ◎ 立ち上がりの条件を満たしました', log)
            self.assertNotIn('PERF C02', log)                            # 表示に失敗していない
            self.assertNotIn('スレッドの終了時刻を設定できない', log)     # 各スレッドの終了時刻を設定し直した
            # 定常稼働に移行した後は、立ち上がりの推移・判定の代わりに、定常期間の推移（API 別の Active スレッド数・合計・動作中の API の数。
            # 定常稼働に入ってからの値）を表示する
            k = next(i for i, x in enumerate(lines) if x.startswith('[監視] ') and '★ 定常稼働に移行しました' in x)
            self.assertFalse(any(x.startswith('  --- 定常期間の推移（') for x in lines[:k]), console)
            self.assertFalse(any(x.startswith(('  --- 立ち上がりの推移（', '  [立ち上がりの判定]')) for x in lines[k:]), console)
            trends = self.trend_tables(lines[k:])
            self.assertGreaterEqual(len(trends), 2, console)
            self.assertTrue(any(x.startswith('  --- 定常期間の推移（2 秒ごとの直近 6 回。') for x in lines[k:]), console)
            t_rows, t_run = trends[-1]
            n = min(6, len(trends))
            self.assertEqual(self.trend_values(t_rows['API01']), ['4'] * n, console)
            self.assertEqual(self.trend_values(t_rows['合計']), ['6'] * n, console)
            self.assertEqual(t_run, ['2'] * n, console)
            # 指示の HOLD_SEC（12 秒）後に終わる（スレッドグループの持続時間の上限 = 2 + 90 + 12 + 30 秒まで待たない）
            self.assertLess(end - trig, 40, (trig, end))
            phases = [r['PHASE'] for r in rows]
            self.assertEqual(set(phases), {'RAMP', 'SETTLE', 'EVAL'})
            self.assertTrue(all(r['success'] == 'true' for r in rows))
            status = (run / 'perf_status_T1.txt').read_text(encoding='utf-8')
            self.assertIn('STATE=STEADY', status)
            self.assertIn('READY=2/2', status)
            self.assertIn('\n  --- 定常期間の推移（2 秒ごとの直近 6 回。', status)    # status / steady が表示する最新の [監視] の表示
            total = [r for r in self.summary_rows(run) if r['PHASE'] == 'EVAL' and r['API_ID'] == 'TOTAL'][0]
            self.assertAlmostEqual(float(total['WINDOW_SEC']), 12, delta=1)
            self.assertLess(abs(float(total['DEVIATION_PCT'])), 10, total)
            plan = (run / 'perf_plan_T1.txt').read_text(encoding='utf-8')
            self.assertIn('--- 定常稼働の指示（', plan)
            self.assertTrue(re.search(r'(?m)^総実行時間\s*:\s*\d+ 秒', plan), plan)
            for name in ('perf_windows_T1.csv', 'perf_report_cmds_T1.txt', 'perf_minutely_T1.csv', 'steady_T1.flag'):
                self.assertTrue((run / name).is_file(), name)

    def test_perf_manual_stop_and_wait_limit(self):
        # 中止の指示（stop）・指示を待つ上限（STARTUP_WAIT_SEC）の超過: 実行中のリクエストの完了を待って停止し、集計 CSV を出力する（評価区間は無い）。
        # 待っていた間のリクエストは、止めた時刻まで SETTLE に数える
        with workdir() as td:
            jmx = self.perf_manual_plan(td)
            for order, props, reason in (('stop', ['-JSTARTUP_WAIT_SEC=90'], '中止の指示（stop_T1.flag（x tester@pc01））を受け付けました'),
                                         (None, ['-JSTARTUP_WAIT_SEC=8'], '定常稼働の指示が無いまま、指示を待つ上限（STARTUP_WAIT_SEC=8 秒。')):
                with self.subTest(order=order):
                    run = td / ('run_%s' % order)
                    console, log, rows, trig, end = self.run_manual(jmx, run, order, *props)
                    self.assertLess(end, 60, console)
                    self.assertIn('PERF ■ 試験を終了します: ' + reason, log)
                    self.assertTrue(any(x.startswith('[監視] ') and '■ 試験を終了します: ' + reason in x for x in console.split('\n')), console)
                    self.assertEqual(set(r['PHASE'] for r in rows), {'RAMP', 'SETTLE'})
                    status = (run / 'perf_status_T1.txt').read_text(encoding='utf-8')
                    self.assertIn('STATE=END', status)
                    self.assertIn('REASON=' + reason, status)
                    sub = [r for r in self.summary_rows(run) if r['API_ID'] == 'TOTAL']
                    self.assertEqual([r['PHASE'] for r in sub], ['RAMP', 'SETTLE'])
                    self.assertEqual(sum(int(r['ACTUAL_COUNT']) for r in sub), len(rows))

    def test_perf_manual_stop_counts_requests_started_until_the_threads_stop(self):
        # 中止の指示（stop）: C01 は区間を締めた時刻（PERF_SCHED_CUT）を記録してから停止を指示する。停止の指示は JMeter が別のスレッドで
        # 各スレッドに伝えるため、その間に送信を始めたサンプルは締めた時刻より後になるが、区間の外（END）にせず最後の区間（SETTLE）に数える
        # （JTL の区間と集計 CSV の件数の合計がそろう）。停止の指示がスレッドに届くのが遅い環境を再現するため、C01 の停止の指示の前に
        # 2 秒待つようにした JMX で確かめる（直す前は、この間のサンプルが END になり、負荷の高い時にまれに上のテストが失敗していた）
        with workdir() as td:
            jmx = self.perf_manual_plan(td)
            text = jmx.read_text(encoding='utf-8')
            key = 'try { ctx.getEngine().askThreadsToStop() }'
            j = text.index(key, text.index('// 停止の指示は、ファイルの出力より先に行う'))
            slow = jmx.with_name('slow_stop.jmx')
            slow.write_text(text[:j] + 'try { Thread.sleep(2000L); ctx.getEngine().askThreadsToStop() }' + text[j + len(key):], encoding='utf-8')
            run = td / 'run'
            console, log, rows, trig, end = self.run_manual(slow, run, 'stop', '-JSTARTUP_WAIT_SEC=90')
            self.assertIn('PERF ■ 試験を終了します: 中止の指示（stop_T1.flag（x tester@pc01））を受け付けました', log)
            with (run / 'perf_windows_T1.csv').open(encoding='utf-8-sig', newline='') as f:
                windows = list(csv.DictReader(f))
            self.assertEqual([w['PHASE'] for w in windows], ['RAMP', 'SETTLE'])
            cut = int(windows[-1]['END_MS'])
            late = [r for r in rows if int(r['timeStamp']) >= cut]           # 締めた後に送信を始めたサンプル（JTL の時刻は送信開始）
            self.assertGreater(len(late), 0, console)
            self.assertEqual(set(r['PHASE'] for r in late), {'SETTLE'})
            self.assertEqual(set(r['PHASE'] for r in rows), {'RAMP', 'SETTLE'})
            sub = [r for r in self.summary_rows(run) if r['API_ID'] == 'TOTAL']
            self.assertEqual([r['PHASE'] for r in sub], ['RAMP', 'SETTLE'])
            self.assertEqual(sum(int(r['ACTUAL_COUNT']) for r in sub), len(rows))

    def test_perf_manual_run_script_steady_end_to_end(self):
        # 実行スクリプト（Windows: run_JMX名.bat → .ps1、それ以外: run_JMX名.sh）: p1 で立ち上げ → 別のプロセスで status・steady →
        # 定常稼働（評価区間）→ 実行結果に定常稼働への移行（指示を受け付けた時刻・評価区間・終了予定）を表示する
        if os.name == 'nt' and POWERSHELL:
            runner = lambda out: ['cmd.exe', '/d', '/c', str(out / 'run' / 'run_api_test.bat')]
        elif BASH:
            runner = lambda out: [BASH, str(out / 'run' / 'run_api_test.sh')]
        else:
            self.skipTest('PowerShell（Windows）または bash が必要です')
        with workdir() as td:
            jmx = self.perf_manual_plan(td)
            out = jmx.parent
            env = dict(os.environ, JMETER_HOME=str(JMETER), PERF_ACK_SEC='20')
            opts = ['-JRAMPUP_SEC=2', '-JHOLD_SEC=10', '-JMONITOR_SEC=2', '-JREADY_COUNT=2', '-JSTARTUP_WAIT_SEC=90', '-JDESIGN_RT_SEC_M=0.3',
                    '-JDESIGN_RT_SEC_B=0.3', '-Jsummariser.interval=10']
            p1 = subprocess.Popen(runner(out) + ['p1', '-y', '--no-zip'] + opts, cwd=str(out), env=env, stdout=subprocess.PIPE,
                                  stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL)
            buf = []
            reader = threading.Thread(target=lambda: buf.append(p1.stdout.read()), daemon=True)
            reader.start()
            t0 = time.time()
            status_out = steady_out = None
            try:
                while p1.poll() is None and time.time() - t0 < 180:
                    time.sleep(0.5)
                    found = list((out / 'results').glob('*/perf_status_*.txt')) if (out / 'results').is_dir() else []
                    if not found or steady_out is not None:
                        continue
                    try:
                        text = found[0].read_text(encoding='utf-8')
                    except OSError:
                        continue
                    if 'READY=2/2' in text:
                        r = subprocess.run(runner(out) + ['status'], cwd=str(out), env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                           stdin=subprocess.DEVNULL, timeout=60)
                        status_out = (r.returncode, _decode(r.stdout))
                        r = subprocess.run(runner(out) + ['steady', '-y'], cwd=str(out), env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                           stdin=subprocess.DEVNULL, timeout=60)
                        steady_out = (r.returncode, _decode(r.stdout))
                p1.wait(timeout=120)
            finally:
                if p1.poll() is None:
                    p1.kill()
            reader.join(10)
            p1.stdout.close()
            text = _decode(buf[0] if buf else b'')
            self.assertEqual(p1.returncode, 0, text)
            self.assertIsNotNone(steady_out, text)
            self.assertEqual(status_out[0], 0, status_out[1])
            self.assertIn('状態              : 立ち上げ中（定常稼働の指示を待っています）', status_out[1])
            self.assertIn('◎ 定常稼働へ移行できます', status_out[1])
            self.assertEqual(steady_out[0], 0, steady_out[1])
            self.assertIn('定常稼働の指示が受け付けられました: 評価区間の開始 ', steady_out[1])
            self.assertIn('定常稼働への移行  : 指示を受け付けた時刻 ', text)
            self.assertRegex(text, r'ステージ1 EVAL\s+1\d秒  目標 +12\.0000件/s')
            self.assertIn('評価区間の送信量の判定（API 別）: OK 2 件 ／ NG 0 件', text)
            self.assertIn('★ 定常稼働に移行しました（定常稼働の指示 ', text)
            self.assertIn('[完了] すべての処理が正常に終了しました（終了コード 0）。', text)
            self.assertIn('このコンソールは閉じて大丈夫です。', text)

    def test_perf_manual_steady_summary_only_end_to_end(self):
        # perf_manual + 実行スクリプト --steady-summary-only:
        # 立ち上げ中は [監視] の推移・判定・◎ を通常表示し、steady による定常稼働移行（★）の後は
        # コンソールに JMeter CLI 標準の summary 行のみを表示（[監視] 表・定常期間の推移・[進捗] [実行中] を出さない）。
        # 終了時は ■・[終了処理 1/4～4/4]・[完了] バナー・集計 CSV が正常に出力される
        if os.name == 'nt' and POWERSHELL:
            runner = lambda out: ['cmd.exe', '/d', '/c', str(out / 'run' / 'run_api_test.bat')]
        elif BASH:
            runner = lambda out: [BASH, str(out / 'run' / 'run_api_test.sh')]
        else:
            self.skipTest('PowerShell（Windows）または bash が必要です')
        with workdir() as td:
            jmx = self.perf_manual_plan(td)
            out = jmx.parent
            env = dict(os.environ, JMETER_HOME=str(JMETER), PERF_ACK_SEC='20', PERF_PROGRESS_SEC='1')
            opts = ['-JRAMPUP_SEC=2', '-JHOLD_SEC=14', '-JMONITOR_SEC=2', '-JREADY_COUNT=2', '-JSTARTUP_WAIT_SEC=90',
                    '-JDESIGN_RT_SEC_M=0.3', '-JDESIGN_RT_SEC_B=0.3', '-Jsummariser.interval=6']
            p1 = subprocess.Popen(runner(out) + ['p1', '-y', '--no-zip', '--no-steady-console', '--steady-summary-only'] + opts,
                                  cwd=str(out), env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL)
            buf = []
            reader = threading.Thread(target=lambda: buf.append(p1.stdout.read()), daemon=True)
            reader.start()
            t0 = time.time()
            steady_out = None
            try:
                while p1.poll() is None and time.time() - t0 < 180:
                    time.sleep(0.5)
                    found = list((out / 'results').glob('*/perf_status_*.txt')) if (out / 'results').is_dir() else []
                    if not found or steady_out is not None:
                        continue
                    try:
                        st_text = found[0].read_text(encoding='utf-8')
                    except OSError:
                        continue
                    if 'READY=2/2' in st_text:
                        r = subprocess.run(runner(out) + ['steady', '-y'], cwd=str(out), env=env, stdout=subprocess.PIPE,
                                           stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=60)
                        steady_out = (r.returncode, _decode(r.stdout))
                p1.wait(timeout=120)
            finally:
                if p1.poll() is None:
                    p1.kill()
            reader.join(10)
            p1.stdout.close()
            text = _decode(buf[0] if buf else b'')
            self.assertEqual(p1.returncode, 0, text)
            self.assertIsNotNone(steady_out, text)
            self.assertEqual(steady_out[0], 0, steady_out[1])
            lines = [x.rstrip('\r') for x in text.split('\n')]
            self.assertIn('定常移行後の表示  : JMeter CLI 標準の summary 表示のみ', text)
            self.assertTrue(any('--- 立ち上がりの推移' in x for x in lines), text)
            self.assertTrue(any('◎ 立ち上がりの条件を満たしました' in x for x in lines), text)
            star_idx = next(i for i, x in enumerate(lines) if x.startswith('[監視] ') and '★ 定常稼働に移行しました' in x)
            after_star = next(i for i in range(star_idx + 1, len(lines)) if lines[i].startswith('=====')) + 1
            end_idx = next(i for i in range(after_star, len(lines)) if lines[i].startswith('[監視] ') and '■ 予定の全区間（' in lines[i])
            mid = lines[after_star:end_idx]
            self.assertTrue(any(x.startswith(('summary +', 'summary =')) for x in mid), ('定常中に標準 summary が表示されること', mid))
            self.assertFalse(any(x.startswith('[監視] ') for x in mid), ('定常中に [監視] を表示しないこと', mid))
            self.assertFalse(any('定常期間の推移' in x or '区分  グループ' in x for x in mid), ('定常中に拡張表を表示しないこと', mid))
            self.assertFalse(any('[実行中] 経過 ' in x for x in mid), ('定常中に [進捗] [実行中] を表示しないこと', mid))
            self.assertIn('[完了] すべての処理が正常に終了しました（終了コード 0）。', text)
            self.assertIn('評価区間の送信量の判定（API 別）: OK 2 件 ／ NG 0 件', text)
            run_dirs = [p for p in (out / 'results').iterdir() if p.is_dir()]
            self.assertEqual(len(run_dirs), 1, run_dirs)
            st_final = list(run_dirs[0].glob('perf_status_*.txt'))[0].read_text(encoding='utf-8')
            self.assertIn('定常稼働移行後は JMeter CLI 標準のサマリー表示のみの設定', st_final)
            log_raw = list(run_dirs[0].glob('jmeter_*.log'))[0].read_bytes()
            try:
                log_txt = log_raw.decode('utf-8')
            except UnicodeDecodeError:
                log_txt = log_raw.decode('cp932', errors='replace')
            self.assertIn('STEADY_SUMMARY_ONLY_ACTIVE', log_txt)

    def test_perf_manual_slow_api_wakes_and_shows_progress_and_completion(self):
        # 低頻度 API（120 件/時・2 スレッド = 1 スレッド 60 秒待機）を含む perf_manual 構成を実際の JMeter 5.6.3 ＋ 実行スクリプトで動かし、
        # 全区間終了後にタイマー待機で 60 秒ハングせず即座に起床して停止し、Z01 進捗・[進捗]・完了メッセージが表示されることを確かめる
        if os.name == 'nt' and POWERSHELL:
            runner = lambda out: ['cmd.exe', '/d', '/c', str(out / 'run' / 'run_api_test.bat')]
        elif BASH:
            runner = lambda out: [BASH, str(out / 'run' / 'run_api_test.sh')]
        else:
            self.skipTest('PowerShell（Windows）または bash が必要です')
        with workdir() as td:
            out = td / 'out'
            out.mkdir(parents=True)
            write_csv(td / 'slow.csv', [['No', 'API名', 'URL', 'メソッド', '負荷区分', '送信量(件/時)', '集計グループ'],
                                        ['1', 'fast', self.base + '/m1', 'GET', '計測', '36000', 'IN'],
                                        ['2', 'slow', self.base + '/b1', 'GET', '背景', '120', 'SF']])
            write_csv(td / 'slow_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf_manual'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            self.generate('python', out, '-i', td / 'slow.csv')
            env = dict(os.environ, JMETER_HOME=str(JMETER), PERF_ACK_SEC='20', PERF_PROGRESS_SEC='1', PERF_TEST_MEM_MB='4096,1331')
            env.pop('HEAP', None)
            opts = ['-JRAMPUP_SEC=2', '-JHOLD_SEC=6', '-JMONITOR_SEC=2', '-JREADY_COUNT=2', '-JSTARTUP_WAIT_SEC=120',
                    '-JDESIGN_RT_SEC_M=0.3', '-JDESIGN_RT_SEC_B=0.3', '-Jsummariser.interval=10']
            p1 = subprocess.Popen(runner(out) + ['p1', '-y', '--no-zip', '--no-steady-console'] + opts, cwd=str(out), env=env,
                                  stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL)
            buf = []
            reader = threading.Thread(target=lambda: buf.append(p1.stdout.read()), daemon=True)
            reader.start()
            t0 = time.time()
            trig = None
            steady_out = None
            try:
                while p1.poll() is None and time.time() - t0 < 180:
                    time.sleep(0.5)
                    found = list((out / 'results').glob('*/perf_status_*.txt')) if (out / 'results').is_dir() else []
                    if not found or steady_out is not None:
                        continue
                    try:
                        st_text = found[0].read_text(encoding='utf-8')
                    except OSError:
                        continue
                    if 'WAIT_READY=1' in st_text:
                        r = subprocess.run(runner(out) + ['steady', '-y'], cwd=str(out), env=env, stdout=subprocess.PIPE,
                                           stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=60)
                        steady_out = (r.returncode, _decode(r.stdout))
                        trig = time.time()
                p1.wait(timeout=90)
            finally:
                if p1.poll() is None:
                    p1.kill()
            finished = time.time()
            reader.join(10)
            p1.stdout.close()
            text = _decode(buf[0] if buf else b'')
            self.assertEqual(p1.returncode, 0, text)
            self.assertIsNotNone(steady_out, text)
            self.assertEqual(steady_out[0], 0, steady_out[1])
            # 低頻度 API の 60 秒タイマースリープを待たず、HOLD_SEC=6 秒＋レポート作成を含めて 40 秒未満で完了すること
            self.assertLess(finished - trig, 40, (finished - trig, text))
            self.assertIn('HEAP: -Xms256m -Xmx896m -XX:MaxMetaspaceSize=256m', text)
            for marker in ('■ 予定の全区間（', '[終了処理] 全スレッドが停止しました。集計 CSV を出力しています...',
                           '[終了処理] 集計 CSV の出力が完了しました', '[進捗] ', 'JMeter が終了しました（終了コード 0',
                           '[完了] すべての処理が正常に終了しました（終了コード 0）。', 'このコンソールは閉じて大丈夫です。'):
                self.assertIn(marker, text, (marker, text))
            run_dirs = [p for p in (out / 'results').iterdir() if p.is_dir()]
            self.assertEqual(len(run_dirs), 1, run_dirs)
            self.assertTrue((run_dirs[0] / 'report_all' / 'index.html').is_file(), text)
            self.assertTrue(list(run_dirs[0].glob('perf_summary_*.csv')), text)

    def test_perf_chain_mode_sends_measurement_apis_in_order(self):
        with workdir() as td:
            jmx = self.perf_plan(td)
            results, log = self.run_plan(jmx, td / 'run', '-JPATTERN=P1', '-JRAMPUP_SEC=2', '-JHOLD_SEC=6', '-JSETTLE_SEC=1', '-JMEAS_MODE=chain',
                                         *self.PERF_PROPS)
            meas = [r for r in results if r['label'].startswith(('API01_', 'API02_'))]
            self.assertTrue(meas)
            self.assertTrue(all(r['threadName'].startswith('TG_M00') for r in meas), set(r['threadName'] for r in meas))
            n1 = len([r for r in meas if r['label'].startswith('API01_')])
            n2 = len(meas) - n1
            self.assertLessEqual(abs(n1 - n2), 10)     # 終了時刻に 1 件目だけ送ったスレッドの分（連続実行モードのスレッド数以下）
            self.assertTrue(any(r['label'].startswith('API03_') for r in results))

    def test_perf_send_only_sends_and_summarizes_only_the_selected_apis(self):
        # 送信対象の絞り込み（-JSEND_ONLY=条件）: 条件（集計グループ / M = 計測 / B = 背景 / 集計グループ:負荷区分）に当てはまる API だけを
        # 送信し（対象外の API は 1 件も送らない）、実行計画・集計 CSV も送信対象の API だけになる。条件に当てはまる API が無い場合は、
        # API を 1 件も送らずに停止する（未指定の場合にすべての API を送ることは test_perf_structure_sends_each_api_at_its_rate で確認）
        with workdir() as td:
            jmx = self.perf_plan(td)          # API01・API02 = IN の計測 API、API03 = SF の背景 API
            short = ('-JPATTERN=P1', '-JRAMPUP_SEC=2', '-JHOLD_SEC=6', '-JSETTLE_SEC=1') + self.PERF_PROPS

            def summary(run):
                with (run / 'perf_summary_T1.csv').open(encoding='utf-8-sig', newline='') as f:
                    return list(csv.DictReader(f))
            # IN の計測 API だけ（SF の背景 API は送らない）
            run = td / 'run_in_m'
            results, log = self.run_plan(jmx, run, '-JSEND_ONLY=IN:M', *short)
            self.assertEqual(set(r['label'] for r in results), {'API01_IN_計測_m1', 'API02_IN_計測_m2'})
            self.assertEqual(set(urlsplit(t).path for m, t, h, b in self.server.requests), {'/m1', '/m2'})
            self.assertTrue(all(r['success'] == 'true' for r in results), [r for r in results if r['success'] != 'true'][:3])
            rows = summary(run)
            self.assertEqual(sorted(set(r['API_ID'] for r in rows)), ['API01', 'API02', 'CONT_IN', 'SUB_M', 'TOTAL'])
            total = [r for r in rows if r['PHASE'] == 'EVAL' and r['API_ID'] == 'TOTAL'][0]
            self.assertAlmostEqual(float(total['TARGET_TPS']), 20.0, places=3)        # 36000 件/時 × 2 API（背景 API の 2 件/s は含まない）
            with (run / 'perf_minutely_T1.csv').open(encoding='utf-8-sig', newline='') as f:
                self.assertEqual(next(csv.reader(f))[4:], ['API01', 'API02', 'SUB_M', 'TOTAL'])
            plan = (run / 'perf_plan_T1.txt').read_text(encoding='utf-8')
            self.assertIn('SEND_ONLY=IN:M', plan)
            self.assertIn('API01 API02', plan)
            self.assertNotIn('API03_SF_', (run / 'perf_report_cmds_T1.txt').read_text(encoding='utf-8'))
            # 背景 API だけ（計測 API は送らない）
            self.server.requests.clear()
            run = td / 'run_b'
            results, log = self.run_plan(jmx, run, '-JSEND_ONLY=B', *short)
            self.assertEqual(set(r['label'] for r in results), {'API03_SF_背景_b1'})
            self.assertEqual(set(urlsplit(t).path for m, t, h, b in self.server.requests), {'/b1'})
            self.assertEqual(sorted(set(r['API_ID'] for r in summary(run))), ['API03', 'CONT_SF', 'SUB_B', 'SUB_B_SF', 'TOTAL'])
            # 集計グループの指定（SF = SF の API だけ。この API一覧では背景 API の 1 件）
            self.server.requests.clear()
            results, log = self.run_plan(jmx, td / 'run_sf', '-JSEND_ONLY=sf', *short)
            self.assertEqual(set(r['label'] for r in results), {'API03_SF_背景_b1'})
            # 条件に当てはまる API が無い場合は、入力エラーとして 1 件も送らずに停止する
            self.server.requests.clear()
            out = td / 'run_err'
            out.mkdir()
            cmd = [JAVA, '-Xms128m', '-Xmx256m', '-jar', str(JMETER / 'bin' / 'ApacheJMeter.jar'), '-n', '-t', str(jmx),
                   '-l', str(out / 'result.jtl'), '-j', str(out / 'jmeter.log'), '-JRESULT_DIR=' + str(out), '-JSEND_ONLY=XX']
            subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
            log = (out / 'jmeter.log').read_text(encoding='utf-8', errors='replace')
            self.assertEqual(self.server.requests, [])
            self.assertIn('PERF [', log)
            self.assertIn("'XX'", log)

    def test_perf_input_error_stops_before_any_request(self):
        with workdir() as td:
            jmx = self.perf_plan(td)
            out = td / 'run'
            out.mkdir()
            cmd = [JAVA, '-Xms128m', '-Xmx256m', '-jar', str(JMETER / 'bin' / 'ApacheJMeter.jar'), '-n', '-t', str(jmx),
                   '-l', str(out / 'result.jtl'), '-j', str(out / 'jmeter.log'), '-JRESULT_DIR=' + str(out), '-JLOAD_FACTORS=1.0,abc']
            subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
            log = (out / 'jmeter.log').read_text(encoding='utf-8', errors='replace')
            self.assertEqual(self.server.requests, [])
            # 「PERF [入力エラー] LOAD_FACTORS の要素 'abc' は数値ではありません」（日本語の部分は jmeter.log の文字コードに依存するため ASCII で確認）
            self.assertIn('PERF [', log)
            self.assertIn("'abc'", log)

    def test_perf_explicit_body_variables_keep_literal_values(self):
        # 自動生成した CSV の明示変数が実際に展開され、固定値は変わらないことを両実装の JMX で確認する。
        body = '{"id":"${ITEM_ID}","name":"${商品名}","again":"${ITEM_ID}","qty":7,"fixed":"keep"}'
        with workdir() as td:
            write_csv(td / 'api.csv', [['API名', 'URL', 'メソッド', 'ボディ形式', 'リクエストボディ', 'データファイル', '送信量(件/時)'],
                                     ['explicit', self.base + '/explicit', 'POST', 'json', body, 'data/items.csv', '36000']])
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            for rt in RUNTIMES:
                out = td / rt
                out.mkdir()
                self.generate(rt, out, '-i', td / 'api.csv')
                with (out / 'data' / 'items.csv').open(encoding='utf-8', newline='') as f:
                    rows = list(csv.reader(f))
                self.assertEqual(rows[0], ['ITEM_ID', '商品名'], rt)
                del self.server.requests[:]
                self.run_plan(out / 'api_test.jmx', td / ('run_' + rt), '-JPATTERN=P1', '-JRAMPUP_SEC=2', '-JHOLD_SEC=4',
                              '-JSETTLE_SEC=1', *self.PERF_PROPS)
                sent = [json.loads(b.decode('utf-8')) for m, t, h, b in self.server.requests if urlsplit(t).path == '/explicit']
                self.assertTrue(sent, rt)
                self.assertEqual({(b['id'], b['name']) for b in sent}, {tuple(row) for row in rows[1:]}, rt)
                for b in sent:
                    self.assertEqual(b, {'id': b['id'], 'name': b['name'], 'again': b['id'], 'qty': 7, 'fixed': 'keep'}, rt)

    def test_perf_request_body_values_come_from_the_data_file(self):
        # リクエストボディに記入した値をデータファイルの変数にした JMX は、データファイルの初期データ（generate が作成した 2 行目）で、
        # データファイルを使わない場合と同じリクエストを送り、追加した行の値も送る
        bodies = {
            # JSON: 入れ子・配列（連番）・数値・true / null・空文字列・エスケープ（\\ \"）・日本語・キーの \（${ が無い本文は \ をそのまま送る）
            'j': ('json', '{\n  "user": {"id": "u001", "name": "山田 太郎"},\n  "a\\\\b": 1.5e2, "ok": true, "none": null, "empty": "",\n'
                          '  "path": "C:\\\\dir\\\\\\"q\\"",\n  "items": [{"code": "A1", "qty": 2}, {"code": "B2", "qty": 3, "tags": ["x", "y"]}],\n'
                          '  "nested": [[1, 2], []]\n}', 'data/j.tsv'),
            # XML（名前空間の接頭辞・属性・同じ名前の要素の連番・実体参照・, と " を含む値は CSV の引用符で囲む）
            'x': ('xml', '<?xml version="1.0" encoding="UTF-8"?>\n<soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/">\n'
                         ' <soap:Body>\n  <order id="O-1">\n   <item code="A"><qty>1</qty></item>\n   <item code="B"><qty>2</qty></item>\n'
                         '   <memo>a &amp; b, "c"</memo>\n  </order>\n </soap:Body>\n</soap:Envelope>', 'data/x.csv'),
            # form（同じ名前の項目の連番・%XX で書いた値はそのまま送る）・multipart・raw
            'f': ('form', 'a=1 2\ntag=x\ntag=y\npct=50%25&enc=%E6%97%A5', 'data/f.tsv'),
            'm': ('multipart', 'name=%E6%97%A5%E6%9C%AC\nnote=a b', 'data/m.tsv'),
            'r': ('raw', ' C:\\temp\\x.txt\n', 'data/r.tsv'),
        }
        head = ['No', 'API名', 'URL', 'メソッド', 'ヘッダ', 'ボディ形式', 'リクエストボディ', '負荷区分', '送信量(件/時)', 'データファイル']
        settings = [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF']]
        sent = {}
        with workdir() as td:
            for mode in ('plain', 'data'):
                rows = [head] + [[str(i + 1), k, self.base + '/' + k, 'POST', 'Content-Type: text/plain' if kind == 'raw' else '', kind, body,
                                  '背景', '36000', path if mode == 'data' else '']
                                 for i, (k, (kind, body, path)) in enumerate(sorted(bodies.items()))]
                write_csv(td / (mode + '.csv'), rows)
                write_csv(td / (mode + '_settings.csv'), settings)
                out = td / mode
                out.mkdir()
                self.generate('python', out, '-i', td / (mode + '.csv'))
                if mode == 'data':
                    # 2 行目 = リクエストボディの値。3 行目にほかの値を追加する（API01 = f / API02 = j）
                    with (out / 'data' / 'f.tsv').open('a', encoding='utf-8') as f:
                        f.write('9\tp\tq\t1%25\t%E6%9C%88\n')
                    lines = (out / 'data' / 'j.tsv').read_text(encoding='utf-8').split('\n')
                    with (out / 'data' / 'j.tsv').open('a', encoding='utf-8') as f:
                        f.write(lines[1].replace('u001', 'u002').replace('A1', 'Z9') + '\n')
                del self.server.requests[:]
                self.run_plan(out / 'api_test.jmx', td / ('run_' + mode), '-JPATTERN=P1', '-JRAMPUP_SEC=2', '-JHOLD_SEC=4', '-JSETTLE_SEC=1',
                              *self.PERF_PROPS)
                got = {}
                for m, t, h, b in self.server.requests:
                    if urlsplit(t).path[1:] == 'm':
                        msg = BytesParser(policy=policy.default).parsebytes(('Content-Type: ' + h['Content-Type'] + '\r\n\r\n').encode() + b)
                        b = tuple((p.get_param('name', header='content-disposition'), p.get_payload(decode=True).decode('utf-8'))
                                  for p in msg.iter_parts())
                    got.setdefault(urlsplit(t).path[1:], set()).add(b)
                sent[mode] = got
        plain, data = sent['plain'], sent['data']
        for k in bodies:
            self.assertEqual(len(plain[k]), 1, k)
        self.assertEqual(plain['j'], {bodies['j'][1].encode('utf-8')})            # 記入したとおり（\ もそのまま）
        self.assertEqual(plain['x'], {bodies['x'][1].encode('utf-8')})
        self.assertEqual(plain['r'], {bodies['r'][1].encode('utf-8')})
        self.assertEqual(parse_qs(list(plain['f'])[0].decode()), {'a': ['1 2'], 'tag': ['x', 'y'], 'pct': ['50%'], 'enc': ['日']})
        self.assertEqual(plain['m'], {(('name', '日本'), ('note', 'a b'))})
        # データファイルの変数を参照する JMX: 2 行目（初期データ）は、データファイルを使わない場合と同じリクエスト
        for k in ('x', 'm', 'r'):
            self.assertEqual(data[k], plain[k], k)
        self.assertEqual(len(data['j']), 2, data['j'])
        self.assertIn(list(plain['j'])[0], data['j'])
        added = json.loads([b for b in data['j'] if b not in plain['j']][0].decode('utf-8'))
        self.assertEqual((added['user']['id'], added['items'][0]['code'], added['a\\b'], added['path']), ('u002', 'Z9', 150.0, 'C:\\dir\\"q"'))
        self.assertEqual(len(data['f']), 2, data['f'])
        self.assertIn(list(plain['f'])[0], data['f'])
        added = [b for b in data['f'] if b not in plain['f']][0].decode()
        self.assertEqual(parse_qs(added), {'a': ['9'], 'tag': ['p', 'q'], 'pct': ['1%'], 'enc': ['月']})

    def test_api_header_and_weighted_csv_sequences(self):
        from collections import Counter
        from test_api_data import fixture
        with workdir() as td:
            fixture(td, 'standard')
            for rt in RUNTIMES:
                self.server.requests.clear()
                out = td / rt
                out.mkdir()
                self.generate(rt, out, '-i', td / 'api.xlsx')
                (out / 'data/API01_headers.csv').write_bytes(b'\xef\xbb\xbf"User-ID"\r\n001\r\n002\r\n003\r\n')
                write_csv(out / 'data/API02_headers.csv', [['X-Actor'], ['a'], ['b']])
                for name, prefix in [('one', 'A'), ('two', 'B')]:
                    with (out / ('data/' + name + '.csv')).open(encoding='utf-8', newline='') as f:
                        rows = list(csv.reader(f))
                    template = rows[1]
                    write_csv(out / ('data/' + name + '.csv'), [rows[0]] + [[prefix + str(i)] + template[1:] for i in (1, 2, 3)])
                for threads, loops in [(1, 1000), (5, 200)]:
                    self.server.requests.clear()
                    results, log = self.run_plan(out / 'api_test.jmx', out / ('run' + str(threads)),
                        '-JHOST=127.0.0.1', '-JPORT=' + str(self.server.server_port), '-JPROTOCOL=http',
                        '-JTHREADS=' + str(threads), '-JLOOPS=' + str(loops), '-JRAMP_UP=0')
                    self.assertTrue(all(r['success'] == 'true' for r in results), log[-4000:])
                    requests = self.server.requests
                    one = [(h, json.loads(b)) for m, p, h, b in requests if p == '/one']
                    two = [(h, json.loads(b)) for m, p, h, b in requests if p == '/two']
                    self.assertEqual((len(one), len(two)), (1000, 1000), log[-4000:])
                    self.assertEqual(Counter(b['id'][0] for h, b in one), {'A': 333, 'B': 667})
                    self.assertEqual(Counter(h['User-ID'] for h, b in one), {'001': 334, '002': 333, '003': 333})
                    self.assertEqual(Counter(h['X-Actor'] for h, b in two), {'a': 500, 'b': 500})
                    self.assertTrue(all(h['X-Fixed'] == 'keep' and b['n'] == 7 and b['ok'] is True and b['empty'] is None for h, b in one))
                    self.assertTrue(all(h['X-Fixed'] == 'still' and 'User-ID' not in h and b == {'id': 'other'} for h, b in two))
                    if threads == 1:
                        self.assertEqual([h['User-ID'] for h, b in one[:6]], ['001', '002', '003'] * 2)
                        for prefix in ('A', 'B'):
                            seq = [b['id'] for h, b in one if b['id'].startswith(prefix)]
                            self.assertEqual(seq, [prefix + str(i % 3 + 1) for i in range(len(seq))])

    def test_api_csv_missing_file_stops_before_sending(self):
        from test_api_data import fixture
        with workdir() as td:
            fixture(td, 'standard')
            out = td / 'out'
            out.mkdir()
            self.generate('python', out, '-i', td / 'api.xlsx')
            (out / 'data/two.csv').unlink()
            results, log = self.run_plan(out / 'api_test.jmx', out / 'run',
                '-JHOST=127.0.0.1', '-JPORT=' + str(self.server.server_port), '-JPROTOCOL=http')
            self.assertEqual(self.server.requests, [])
            self.assertIn('API CSV input failed', log)

    def test_api_csv_patterns_in_perf_independent_and_chain(self):
        from test_api_data import fixture
        with workdir() as td:
            fixture(td, 'perf')
            out = td / 'out'
            out.mkdir()
            self.generate('python', out, '-i', td / 'api.xlsx')
            write_csv(out / 'data/API01_headers.csv', [['User-ID'], ['001'], ['002'], ['003']])
            write_csv(out / 'data/API02_headers.csv', [['X-Actor'], ['left'], ['right']])
            for name, value in [('one', 'A'), ('two', 'B')]:
                with (out / ('data/' + name + '.csv')).open(encoding='utf-8', newline='') as f:
                    rows = list(csv.reader(f))
                rows[1][0] = value
                write_csv(out / ('data/' + name + '.csv'), rows)
            for mode in ('independent', 'chain'):
                self.server.requests.clear()
                results, log = self.run_plan(out / 'api_test.jmx', out / mode,
                    '-JPATTERN=P1', '-JRAMPUP_SEC=1', '-JHOLD_SEC=3', '-JSETTLE_SEC=0',
                    '-JMEAS_MODE=' + mode, '-JAPI01_RATE_PH=72000', '-JAPI02_RATE_PH=72000',
                    '-JAPI01_THREADS=1', '-JAPI02_THREADS=1', '-JM00_THREADS=1', '-JCHAIN_GAP_MS=0',
                    '-JHOST=127.0.0.1', '-JPORT=' + str(self.server.server_port), '-JPROTOCOL=http', *self.PERF_PROPS)
                self.assertTrue(results and all(r['success'] == 'true' for r in results), log[-4000:])
                for path, name, expected in [('/one', 'User-ID', ['001', '002', '003']), ('/two', 'X-Actor', ['left', 'right'])]:
                    subset = [(h, json.loads(b)) for m, p, h, b in self.server.requests if p == path]
                    self.assertGreater(len(subset), 15, log[-4000:])
                    self.assertEqual([h[name] for h, b in subset], [expected[i % len(expected)] for i in range(len(subset))])
                    if path == '/one':
                        self.assertLessEqual(abs(sum(b['id'] == 'A' for h, b in subset) - len(subset) * .333), 1)

    def write_pattern_header_csvs(self, out):
        """入力パターンのヘッダデータファイル（test_api_data.PATTERN_HEADERS）の CSV に、パターンを見分けられる値を書く。
        API01: one.csv = User-ID と本文の id（UAn と An を同じ行）、two.csv の id（Bn）と two_users.csv の User-ID（UBn）は別々に進む。
        API02: a.csv（an）と a_actors.csv（xan）、b.csv（bn）と API のヘッダ CSV（xbn）"""
        with (out / 'data/one.csv').open(encoding='utf-8', newline='') as f:
            rows = list(csv.reader(f))
        self.assertEqual(rows[0][:2], ['User-ID', 'API01_id'])
        write_csv(out / 'data/one.csv', [rows[0]] + [['UA%d' % i, 'A%d' % i] + rows[1][2:] for i in (1, 2, 3)])
        with (out / 'data/two.csv').open(encoding='utf-8', newline='') as f:
            rows = list(csv.reader(f))
        write_csv(out / 'data/two.csv', [rows[0]] + [['B%d' % i] + rows[1][1:] for i in (1, 2)])
        write_csv(out / 'data/two_users.csv', [['User-ID'], ['UB1'], ['UB2'], ['UB3']])
        write_csv(out / 'data/a.csv', [['API02_id'], ['a1'], ['a2']])
        write_csv(out / 'data/a_actors.csv', [['X-Actor'], ['xa1'], ['xa2'], ['xa3']])
        write_csv(out / 'data/b.csv', [['API02_id'], ['b1']])
        write_csv(out / 'data/API02_headers.csv', [['X-Actor'], ['xb1'], ['xb2']])

    def received_pattern_headers(self):
        """受け取ったリクエスト → (API01 の [(User-ID, 本文の id)], API02 の [(X-Actor, 本文の id)])（受け取った順）。"""
        one = [(h['User-ID'], json.loads(b)['id']) for m, p, h, b in self.server.requests if p == '/one']
        two = [(h['X-Actor'], json.loads(b)['id']) for m, p, h, b in self.server.requests if p == '/two']
        return one, two

    def test_api_pattern_header_files_follow_the_selected_pattern(self):
        # 入力パターンのヘッダデータファイル: 可変ヘッダ（User-ID）は選んだパターンの CSV から読む（データファイルと同じ CSV なら
        # ボディと同じ行）。ヘッダデータファイルの無いパターンは API のヘッダ CSV を読む。どの CSV も、読んだときだけ次の行に進む
        from collections import Counter
        from test_api_data import PATTERN_HEADERS, fixture
        with workdir() as td:
            fixture(td, 'standard', patterns=PATTERN_HEADERS, headers=[['1', 'User-ID', ''], ['2', 'X-Actor', 'data/API02_headers.csv']])
            for rt in RUNTIMES:
                out = td / rt
                out.mkdir()
                self.generate(rt, out, '-i', td / 'api.xlsx')
                self.write_pattern_header_csvs(out)
                for threads, loops in [(1, 1000), (5, 200)]:
                    self.server.requests.clear()
                    results, log = self.run_plan(out / 'api_test.jmx', out / ('run' + str(threads)),
                        '-JHOST=127.0.0.1', '-JPORT=' + str(self.server.server_port), '-JPROTOCOL=http',
                        '-JTHREADS=' + str(threads), '-JLOOPS=' + str(loops), '-JRAMP_UP=0')
                    self.assertTrue(all(r['success'] == 'true' for r in results), log[-4000:])
                    one, two = self.received_pattern_headers()
                    self.assertEqual((len(one), len(two)), (1000, 1000), log[-4000:])
                    self.assertEqual(Counter(i[0] for u, i in one), {'A': 333, 'B': 667})
                    self.assertTrue(all(u == 'U' + i for u, i in one if i.startswith('A')), one[:20])
                    self.assertEqual(Counter(u for u, i in one if i.startswith('B')), {'UB1': 223, 'UB2': 222, 'UB3': 222})
                    self.assertEqual(Counter(i[0] for x, i in two), {'a': 500, 'b': 500})
                    self.assertEqual(Counter(x for x, i in two if i.startswith('a')), {'xa1': 167, 'xa2': 167, 'xa3': 166})
                    self.assertEqual(Counter(x for x, i in two if i.startswith('b')), {'xb1': 250, 'xb2': 250})
                    if threads == 1:
                        for pairs, prefix, n in [(one, 'A', 3), (one, 'B', 2), (two, 'a', 2), (two, 'b', 1)]:
                            ids = [i for x, i in pairs if i.startswith(prefix)]
                            self.assertEqual(ids, [prefix + str(k % n + 1) for k in range(len(ids))])
                        for pairs, prefix, header, n in [(one, 'B', 'UB', 3), (two, 'a', 'xa', 3), (two, 'b', 'xb', 2)]:
                            values = [x for x, i in pairs if i.startswith(prefix)]
                            self.assertEqual(values, [header + str(k % n + 1) for k in range(len(values))])
            # パターンのヘッダ CSV が無い場合は、開始前（setUp の CSV の確認）に止めて送信しない。ボディと同じ CSV のヘッダの列に
            # 改行がある場合は、そのパターンを選んだリクエストを送らずに止める（1 回目は 66.7% の B、2 回目に A を選ぶ。設定 loops = 3）
            out = td / RUNTIMES[0]
            for change in ('missing', 'line_break'):
                self.server.requests.clear()
                if change == 'missing':
                    (out / 'data/two_users.csv').unlink()
                else:
                    write_csv(out / 'data/two_users.csv', [['User-ID'], ['UB1']])
                    with (out / 'data/one.csv').open(encoding='utf-8', newline='') as f:
                        rows = list(csv.reader(f))
                    write_csv(out / 'data/one.csv', [rows[0], ['U\nA1'] + rows[1][1:]])
                results, log = self.run_plan(out / 'api_test.jmx', out / ('stop_' + change),
                    '-JHOST=127.0.0.1', '-JPORT=' + str(self.server.server_port), '-JPROTOCOL=http')
                one, two = self.received_pattern_headers()
                self.assertEqual(one, [] if change == 'missing' else [('UB1', 'B1')], change)
                self.assertIn('API CSV input failed: API01', log)

    def test_api_pattern_header_files_in_perf_independent_and_chain(self):
        # perf 構成（API ごとのスレッドグループ・連続実行モード M00）でも、パターンごとに同じ規則で読む。比率 0.0 のパターンの CSV は開かない
        from test_api_data import PATTERN_HEADERS, fixture
        with workdir() as td:
            patterns = PATTERN_HEADERS + [['2', '0.0', 'data/zero.csv', 'data/zero_actors.csv']]
            fixture(td, 'perf', patterns=patterns, headers=[['1', 'User-ID', ''], ['2', 'X-Actor', 'data/API02_headers.csv']])
            out = td / 'out'
            out.mkdir()
            self.generate('python', out, '-i', td / 'api.xlsx')
            self.write_pattern_header_csvs(out)
            (out / 'data/zero.csv').unlink()
            (out / 'data/zero_actors.csv').unlink()
            for mode in ('independent', 'chain'):
                self.server.requests.clear()
                results, log = self.run_plan(out / 'api_test.jmx', out / mode,
                    '-JPATTERN=P1', '-JRAMPUP_SEC=1', '-JHOLD_SEC=3', '-JSETTLE_SEC=0',
                    '-JMEAS_MODE=' + mode, '-JAPI01_RATE_PH=72000', '-JAPI02_RATE_PH=72000',
                    '-JAPI01_THREADS=1', '-JAPI02_THREADS=1', '-JM00_THREADS=1', '-JCHAIN_GAP_MS=0',
                    '-JHOST=127.0.0.1', '-JPORT=' + str(self.server.server_port), '-JPROTOCOL=http', *self.PERF_PROPS)
                self.assertTrue(results and all(r['success'] == 'true' for r in results), log[-4000:])
                self.assertNotIn('API CSV input failed', log)
                one, two = self.received_pattern_headers()
                self.assertGreater(min(len(one), len(two)), 15, log[-4000:])
                self.assertTrue(all(u == 'U' + i for u, i in one if i.startswith('A')), one[:20])
                for pairs, prefix, header, n in [(one, 'B', 'UB', 3), (two, 'a', 'xa', 3), (two, 'b', 'xb', 2)]:
                    values = [x for x, i in pairs if i.startswith(prefix)]
                    self.assertEqual(values, [header + str(k % n + 1) for k in range(len(values))], (mode, prefix))

    def test_api_header_sequences_are_sent_in_order(self):
        # 連番（指定文字列・開始番号・終了番号）で generate が作ったヘッダの CSV を、JMeter が上から順に送る（最終行の次は先頭）。
        # API01: パターン 1 = ボディと同じ CSV の P98～P102、パターン 2 = 別のヘッダ CSV の USER0001～USER0005（X-Tenant は固定値）。
        # API02: " と , を含む値 a,"b8～a,"b12。API03: Z1～Z7 と、くり返したボディのひな形（同じ行から読む）
        from collections import Counter
        from test_api_data import SEQ_HEADERS, SEQ_PATTERNS, SEQ_ROWS, fixture
        with workdir() as td:
            fixture(td, 'standard', rows=SEQ_ROWS, headers=SEQ_HEADERS, patterns=SEQ_PATTERNS)
            out = td / 'out'
            out.mkdir()
            self.generate('python', out, '-i', td / 'api.xlsx')
            results, log = self.run_plan(out / 'api_test.jmx', out / 'run', '-JTHREADS=1', '-JLOOPS=20', '-JRAMP_UP=0',
                                         '-JHOST=127.0.0.1', '-JPORT=' + str(self.server.server_port), '-JPROTOCOL=http')
            self.assertTrue(results and all(r['success'] == 'true' for r in results), log[-4000:])
            sent = lambda path, name: [h[name] for m, p, h, b in self.server.requests if urlsplit(p).path == path]
            one = sent('/one', 'User-ID')
            self.assertEqual(Counter(u[0] for u in one), {'P': 10, 'U': 10}, one)
            for prefix, values in (('P', ['P%d' % n for n in range(98, 103)]), ('U', ['USER%04d' % n for n in range(1, 6)])):
                got = [u for u in one if u.startswith(prefix)]
                self.assertEqual(got, [values[k % 5] for k in range(len(got))], prefix)
            self.assertEqual(set(sent('/one', 'X-Tenant')), {'t0'})
            self.assertEqual(sent('/two', 'X-Actor'), ['a,"b%d' % (8 + k % 5) for k in range(20)])
            three = [(h['User-ID'], json.loads(b)['_sample']) for m, p, h, b in self.server.requests if urlsplit(p).path == '/three']
            self.assertEqual(three, [('Z%d' % (k % 7 + 1), 'BODY3-%06d' % (k % 7 % 5 + 1)) for k in range(20)])

    def test_api_csv_one_tenth_and_zero_percent(self):
        from collections import Counter
        from test_api_data import fixture
        with workdir() as td:
            fixture(td, 'standard', rows=[['1', 'boundary', 'POST', self.base + '/one', '', 'json', '{"kind":"initial"}', '']],
                    headers=[], patterns=[['1', '0.1', 'data/a.csv'], ['1', '99.9', 'data/b.csv'], ['1', '0.0', 'data/zero.csv']])
            out = td / 'out'
            out.mkdir()
            self.generate('python', out, '-i', td / 'api.xlsx')
            (out / 'data/zero.csv').unlink()
            for file, value in [('a', 'rare'), ('b', 'normal')]:
                write_csv(out / ('data/' + file + '.csv'), [['API01_kind'], [value]])
            results, log = self.run_plan(out / 'api_test.jmx', out / 'run', '-JTHREADS=4', '-JLOOPS=250')
            self.assertTrue(all(r['success'] == 'true' for r in results), log[-4000:])
            self.assertEqual(Counter(json.loads(b)['kind'] for m, p, h, b in self.server.requests), {'rare': 1, 'normal': 999})

    def test_perf_send_only_initializes_csvs_for_selected_apis(self):
        from test_api_data import fixture
        with workdir() as td:
            fixture(td, 'perf')
            with (td / 'api.csv').open(encoding='utf-8-sig', newline='') as f:
                rows = list(csv.reader(f))
            for row, group in zip(rows, ['集計グループ', 'ONE', 'TWO']):
                row.append(group)
            write_csv(td / 'api.csv', rows)
            out = td / 'out'
            out.mkdir()
            self.generate('python', out, '-i', td / 'api.csv')
            (out / 'data/API02_headers.csv').unlink()
            (out / 'data/other.csv').unlink()
            results, log = self.run_plan(out / 'api_test.jmx', out / 'run', '-JSEND_ONLY=ONE',
                '-JPATTERN=P1', '-JRAMPUP_SEC=1', '-JHOLD_SEC=3', '-JSETTLE_SEC=0', '-JAPI01_RATE_PH=7200',
                '-JHOST=127.0.0.1', '-JPORT=' + str(self.server.server_port), '-JPROTOCOL=http', *self.PERF_PROPS)
            self.assertTrue(results and all(r['success'] == 'true' for r in results), log[-4000:])
            self.assertEqual({path for _, path, _, _ in self.server.requests}, {'/one'})
            self.assertNotIn('API CSV input failed', log)

    def test_custom_error_assertion_and_runtime_toggle(self):
        # HTTP 200 でもレスポンス本文にカスタムエラー文字列（カンマ区切り・\, エスケープ・${変数}）が含まれる場合は
        # アサーション失敗にし、実行時の -JAPIxx_CUSTOM_ERROR / -JCUSTOM_ERROR で有効・無効を切り替えられること
        def responder(method, path, headers, body):
            p = urlsplit(path).path
            if p == '/bs':
                return 200, b'path=C:\\err\\path'
            payloads = {
                '/err1': {'status': 'ok', 'msg': 'システムエラーが発生しました'},
                '/err2': {'detail': 'BAD,CODE occurred'},
                '/ok': {'status': 'success', 'msg': 'all good'},
                '/plain': {'status': 'ERROR', 'msg': 'unchecked'},
                '/dyn': {'code': 'NG_CODE'},
                '/partial': {'detail': 'BAD only without comma'},
            }
            return 200, json.dumps(payloads.get(p, {'ok': True}), ensure_ascii=False).encode('utf-8')

        self.server.responder = responder
        rows = [
            ['No', 'API名', 'URL', 'メソッド', '期待ステータス', 'カスタムエラー有効', 'カスタムエラー文字列'],
            ['1', 'err1', self.base + '/err1', 'GET', '200', 'Y', 'ERROR,エラー,FAILED'],
            ['2', 'err2', self.base + '/err2', 'GET', '200', 'N', r'BAD\,CODE,FAILED'],
            ['3', 'ok', self.base + '/ok', 'GET', '200', 'Y', 'ERROR,FAILED'],
            ['4', 'plain', self.base + '/plain', 'GET', '200', '', ''],
            ['5', 'dyn', self.base + '/dyn', 'GET', '200', 'Y', '${DYN_ERR}'],
            ['6', 'partial', self.base + '/partial', 'GET', '200', 'Y', r'BAD\,CODE,FAILED'],
            ['7', 'bs', self.base + '/bs', 'GET', '200', 'Y', r'C:\err\path,OTHER'],
        ]
        with workdir() as td:
            write_xlsx(td / 'api.xlsx', [('API一覧', rows)])
            write_csv(td / 'settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                            ['user_variables', 'DYN_ERR=NG_CODE']])
            out = td / 'out'
            out.mkdir()
            self.generate('python', out, '-i', td / 'api.xlsx', '-s', td / 'settings.csv')
            cases = [
                ('default', [],
                 {'API01': 'false', 'API02': 'true', 'API03': 'true', 'API04': 'true', 'API05': 'false', 'API06': 'true', 'API07': 'false'},
                 {'API01': 'エラー', 'API05': 'NG_CODE', 'API07': r'C:\err\path'}),
                ('api01_off', ['-JAPI01_CUSTOM_ERROR=false'],
                 {'API01': 'true', 'API02': 'true', 'API03': 'true', 'API04': 'true', 'API05': 'false', 'API06': 'true', 'API07': 'false'},
                 {'API05': 'NG_CODE', 'API07': r'C:\err\path'}),
                ('api02_on', ['-JAPI02_CUSTOM_ERROR=true'],
                 {'API01': 'false', 'API02': 'false', 'API03': 'true', 'API04': 'true', 'API05': 'false', 'API06': 'true', 'API07': 'false'},
                 {'API01': 'エラー', 'API02': 'BAD,CODE', 'API05': 'NG_CODE', 'API07': r'C:\err\path'}),
                ('global_off', ['-JCUSTOM_ERROR=false'],
                 {'API01': 'true', 'API02': 'true', 'API03': 'true', 'API04': 'true', 'API05': 'true', 'API06': 'true', 'API07': 'true'},
                 {}),
                ('global_on', ['-JCUSTOM_ERROR=true'],
                 {'API01': 'false', 'API02': 'false', 'API03': 'true', 'API04': 'true', 'API05': 'false', 'API06': 'true', 'API07': 'false'},
                 {'API01': 'エラー', 'API02': 'BAD,CODE', 'API05': 'NG_CODE', 'API07': r'C:\err\path'}),
                ('api_on_over_global_off', ['-JCUSTOM_ERROR=false', '-JAPI02_CUSTOM_ERROR=true'],
                 {'API01': 'true', 'API02': 'false', 'API03': 'true', 'API04': 'true', 'API05': 'true', 'API06': 'true', 'API07': 'true'},
                 {'API02': 'BAD,CODE'}),
                ('api_off_over_global_on', ['-JCUSTOM_ERROR=true', '-JAPI01_CUSTOM_ERROR=false'],
                 {'API01': 'true', 'API02': 'false', 'API03': 'true', 'API04': 'true', 'API05': 'false', 'API06': 'true', 'API07': 'false'},
                 {'API02': 'BAD,CODE', 'API05': 'NG_CODE', 'API07': r'C:\err\path'}),
            ]
            for name, props, expected, expected_msgs in cases:
                with self.subTest(case=name):
                    results, log = self.run_plan(out / 'api_test.jmx', td / ('run_' + name), *props)
                    by_id = dict((r['label'].split('_', 1)[0], r) for r in results)
                    self.assertEqual(dict((k, v['success']) for k, v in by_id.items()), expected, results)
                    for aid, token in expected_msgs.items():
                        self.assertIn('カスタムエラー文字列を検出しました（HTTP 200）: ' + token, by_id[aid].get('failureMessage', ''), by_id[aid])
            # perf 構成でも HTTP 200 カスタムエラー判定と -JCUSTOM_ERROR 切替が動作すること
            perf_rows = [
                ['No', 'API名', 'URL', 'メソッド', '期待ステータス', 'カスタムエラー有効', 'カスタムエラー文字列', '負荷区分', '送信量(件/時)'],
                ['1', 'err1', self.base + '/err1', 'GET', '200', 'Y', 'ERROR,エラー', '計測', '7200'],
                ['2', 'err2', self.base + '/err2', 'GET', '200', 'N', r'BAD\,CODE', '背景', '7200'],
            ]
            write_csv(td / 'perf.csv', perf_rows)
            write_csv(td / 'perf_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'],
                                                 ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            pout = td / 'perf_out'
            pout.mkdir()
            self.generate('python', pout, '-i', td / 'perf.csv')
            common = ('-JPATTERN=P1', '-JRAMPUP_SEC=1', '-JHOLD_SEC=2', '-JSETTLE_SEC=0',
                      '-JAPI01_THREADS=1', '-JAPI02_THREADS=1') + self.PERF_PROPS
            res_def, _ = self.run_plan(pout / 'api_test.jmx', td / 'perf_def', *common)
            self.assertTrue(any(r['API_ID'] == 'API01' and r['success'] == 'false' for r in res_def), res_def)
            self.assertTrue(all(r['success'] == 'true' for r in res_def if r['API_ID'] == 'API02'), res_def)
            res_off, _ = self.run_plan(pout / 'api_test.jmx', td / 'perf_off', '-JCUSTOM_ERROR=false', *common)
            self.assertTrue(res_off and all(r['success'] == 'true' for r in res_off), res_off)

    # ------------------------------------------------------------------ run コマンド
    @unittest.skipUnless((os.name == 'nt' and POWERSHELL) or (os.name != 'nt' and 'bash' in RUNTIMES), 'run コマンドを実行できません')
    def test_run_reports_csv_abort_even_after_a_successful_request(self):
        from test_api_data import fixture
        with workdir() as td:
            rt = 'powershell' if os.name == 'nt' else 'bash'
            fixture(td, 'standard', rows=[['1', 'one', 'GET', self.base + '/one', 'User-ID: first', '', '', '']],
                    headers=[['1', 'User-ID', 'data/header.csv']], patterns=[])
            out = td / 'out'
            out.mkdir()
            self.generate(rt, out, '-i', td / 'api.csv')
            path = out / 'data/header.csv'
            for missing in (True, False):
                self.server.requests.clear()
                if missing:
                    path.unlink()
                else:
                    write_csv(path, [['User-ID'], ['valid'], ['bad', 'extra']])
                rc, log = cli(rt, 'run', '-t', out / 'api_test.jmx', '-o', td / 'results',
                              option(rt, 'jmeter-home'), JMETER, option(rt, 'heap'), '256m', option(rt, 'fail-on-error'))
                self.assertEqual(rc, 1, log)
                self.assertIn('CSV 読み込みに失敗', log)
                self.assertEqual([h['User-ID'] for _, _, h, _ in self.server.requests], [] if missing else ['valid'])

    @unittest.skipUnless((os.name == 'nt' and POWERSHELL) or (os.name != 'nt' and 'bash' in RUNTIMES), 'run コマンドを実行できません')
    def test_run_reports_failure_and_creates_report(self):
        with workdir() as td:
            rt = 'powershell' if os.name == 'nt' else 'bash'
            write_csv(td / 'api.csv', [['API名', 'URL', 'メソッド', '期待ステータス'],
                                       ['failure,quoted', self.base + '/failure', 'GET', '200']])
            out = td / 'out'
            out.mkdir()
            self.generate(rt, out, '-i', td / 'api.csv')
            rc, log = cli(rt, 'run', '-t', out / 'api_test.jmx', '-o', td / 'result', option(rt, 'jmeter-home'), JMETER,
                          option(rt, 'heap'), '256m', option(rt, 'fail-on-error'), cwd=td)
            self.assertEqual(rc, 2, log)
            self.assertEqual(len(list((td / 'result').glob('*/report/index.html'))), 1, log)


if __name__ == '__main__':
    unittest.main()
