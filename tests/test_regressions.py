"""Python コアの単体テスト（不具合の再発防止）。PowerShell 版との一致は test_parity.py で確認する。"""
import base64
import contextlib
import io
import json
import os
import random
import re
import shutil
import subprocess
import sys
import unittest
import xml.etree.ElementTree as ET
import zipfile
from collections import OrderedDict
from pathlib import Path
from unittest import mock

from support import BASH, CORE as core, POWERSHELL, ROOT, RUNTIMES, _decode, arguments, cli, config, context, merge_args, option, prop, quiet, record, rewrite_zip, workdir, write_csv, write_xlsx


# API一覧の 1 行（既定値 + values）を normalize_api に通した結果
def api(**values):
    with quiet():
        return core.normalize_api(record(**values), 0, config())


# クエリパラメータの置き場所（GET は Parameters タブ、それ以外は URL）
class QueryPlacementTests(unittest.TestCase):
    def test_only_get_uses_parameters_tab(self):
        # JMeter 5.6.3: DELETE の Parameters は URL とボディの両方に送られ、HEAD / TRACE の Parameters は送られない
        self.assertEqual(api(method='GET', query='q=value')['args'], [('q', 'value', True)])
        for method in ('DELETE', 'OPTIONS', 'HEAD', 'TRACE', 'POST', 'PUT', 'PATCH'):
            with self.subTest(method=method):
                a = api(method=method, query='q=value')
                self.assertEqual(a['path'], '/api?q=value')
                self.assertEqual(a['args'], [])

    def test_body_is_ignored_for_methods_without_body(self):
        for method in ('GET', 'DELETE', 'OPTIONS', 'HEAD', 'TRACE'):
            with self.subTest(method=method):
                a = api(method=method, body_type='raw', body='text')
                self.assertEqual((a['body'], a['kind']), ('', ''))
                self.assertTrue(any(method in w for w in core.WARNINGS))


# URL エンコード（%XX を含む値・日本語・multipart・+ の扱い）
class EncodingTests(unittest.TestCase):
    def test_raw_pairs_are_encoded_by_jmeter(self):
        self.assertEqual(api(method='GET', query='q=a b 日本')['args'], [('q', 'a b 日本', True)])

    def test_mixed_encoding_is_completed_without_double_encoding(self):
        a = api(method='GET', query='a%26b=\nq=x%20y 日本語')
        self.assertEqual(a['args'], [('a%26b', '', False), ('q', 'x%20y%20%E6%97%A5%E6%9C%AC%E8%AA%9E', False)])

    def test_encoded_name_with_plain_value(self):
        self.assertEqual(api(method='GET', query='filter%5Bname%5D=x')['args'], [('filter%5Bname%5D', 'x', False)])

    def test_url_query_plus_means_space(self):
        self.assertEqual(api(method='POST', url='https://example.test/?q=a+b&r=c%2Bd')['path'], '/?q=a%20b&r=c%2Bd')
        self.assertEqual(api(method='GET', url='https://example.test/?q=a+b')['args'], [('q', 'a%20b', False)])

    def test_plus_in_query_column_is_literal(self):
        self.assertEqual(api(method='GET', query='q=a+b')['args'], [('q', 'a+b', True)])

    def test_encoded_query_keeps_structural_separators(self):
        self.assertEqual(api(method='POST', query='ids=a%20b,c%2Cd')['path'], '/api?ids=a%20b,c%2Cd')

    def test_variables_are_not_encoded(self):
        self.assertEqual(api(method='POST', query='q=${VALUE} x%20')['path'], '/api?q=${VALUE}%20x%20')

    def test_form_pairs_use_the_same_rules(self):
        a = api(body_type='form', body='a%26b=x%26y%25\nplain=1+2')
        self.assertEqual(a['args'], [('a%26b', 'x%26y%25', False), ('plain', '1+2', True)])

    def test_multipart_values_are_decoded(self):
        a = api(body_type='multipart', body='a%26b=%20x%26y%25%E6%97%A5%E6%9C%AC%E8%AA%9E%20\nname=日本 語')
        self.assertEqual(a['args'], [('a&b', ' x&y%日本語 ', False), ('name', '日本 語', False)])
        self.assertEqual(core.pct_decode('%FF%FE'), '%FF%FE', 'UTF-8 として読めない場合は元のまま')


# URL の確認（不正な URL・認証情報・${変数} を使った URL）
class UrlTests(unittest.TestCase):
    def test_invalid_urls_are_skipped(self):
        for url in ('http:///x', 'ftp://example.test/x', 'https://example.test:99999/x', 'https://exa mple.test/x'):
            with self.subTest(url=url):
                self.assertIsNone(api(url=url))
                self.assertTrue(core.WARNINGS)

    def test_userinfo_is_removed(self):
        a = api(url='https://user:pass@example.test/x')
        self.assertEqual((a['url'], a['host']), ('https://example.test/x', 'example.test'))
        self.assertTrue(any('認証情報' in w for w in core.WARNINGS))

    def test_variable_scheme_host_and_port(self):
        a = api(url='${PROTOCOL}://${HOST}:${PORT}/v')
        self.assertEqual((a['scheme'], a['host'], a['port'], a['path']), ('${PROTOCOL}', '${HOST}', '${PORT}', '/v'))

    def test_ipv6_and_trace(self):
        a = api(url='http://[::1]:8080/x', method='TRACE')
        self.assertEqual((a['host'], a['port']), ('[::1]', '8080'))
        self.assertFalse(core.WARNINGS)

    def test_cookie_header_warning_depends_on_cookie_manager(self):
        with quiet():
            core.normalize_api(record(headers='Cookie: a=b'), 0, config())
            self.assertTrue(any('Cookie' in w for w in core.WARNINGS))
        with quiet():
            core.normalize_api(record(headers='Cookie: a=b'), 0, config(cookie_manager='OFF'))
            self.assertFalse(core.WARNINGS)


# API一覧・設定の表の読み込み（ボディの空白・範囲外の数値・CSV の引用符）
class TableTests(unittest.TestCase):
    def test_body_whitespace_is_kept(self):
        rows = [(1, ['url', 'method', 'body_type', 'body', 'pre_script']),
                (2, ['https://example.test', 'PUT', 'raw', '  text\n ', '  log.info("x")  ']),
                (3, ['https://example.test', 'PUT', 'raw', '   ', ''])]
        recs = core.load_api_table(rows, 'test')
        self.assertEqual(recs[0]['body'], '  text\n ')
        self.assertEqual(recs[0]['pre_script'], 'log.info("x")')
        self.assertEqual(recs[1]['body'], '')
        self.assertEqual(api(method='PUT', body_type='raw', body='  text\n ')['body'], '  text\n ')

    def test_unclosed_csv_quote_is_an_error(self):
        with self.assertRaises(core.ToolError) as cm:
            core.parse_csv('url,body\nhttps://example.test,"open\n', ',', 'api.csv')
        self.assertIn('2 行目', str(cm.exception))

    def test_settings_out_of_range_use_defaults(self):
        for values in ({'threads': '-1'}, {'threads': '0'}, {'loops': '-2'}, {'ramp_up': '-1'}, {'duration': '-2'},
                       {'connect_timeout': '-5'}, {'threads': '99999999999'}):
            with self.subTest(values=values):
                cfg = config(**values)
                key = list(values)[0]
                self.assertEqual(cfg[key], core._setting_default(key))
                self.assertTrue(core.WARNINGS)
        cfg = config(random_min='10', random_max='1')
        self.assertEqual((cfg['random_min'], cfg['random_max']), ('1', '99999'))
        self.assertEqual(config(loops='-1', threads='1')['loops'], '-1')
        self.assertEqual(config(csv_data='none')['csv_data'], 'OFF')


# Excel（xlsx）の読み書き（_xHHHH_・数式・エラー値・相対パスのシート）
class ExcelTests(unittest.TestCase):
    def test_xhhhh_escape_round_trip(self):
        self.assertEqual(core.xl_unescape('_x0041_ _x005F_x0041_ _x000D_'), 'A _x0041_ \r')
        self.assertEqual(core.xl_escape('_x0041_'), '_x005F_x0041_')
        with workdir() as td:
            write_xlsx(td / 'a.xlsx', [('API一覧', [['url', 'body'], ['https://example.test', '_x0041_ 日本語']])])
            self.assertEqual(core.xlsx_read(str(td / 'a.xlsx'))[0][1][1][1], ['https://example.test', '_x0041_ 日本語'])

    def test_relative_sheet_target(self):
        with workdir() as td:
            write_xlsx(td / 'a.xlsx', [('API一覧', [['url'], ['https://example.test']])])
            rewrite_zip(td / 'a.xlsx', td / 'b.xlsx', lambda n, d: d.replace(
                b'worksheets/sheet1.xml', b'./worksheets/../worksheets/sheet1.xml') if n.endswith('workbook.xml.rels') else d)
            self.assertEqual(core.xlsx_read(str(td / 'b.xlsx'))[0][1][1][1], ['https://example.test'])

    def test_unreadable_cells_fail_only_on_used_sheets(self):
        with workdir() as td:
            write_xlsx(td / 'a.xlsx', [('API一覧', [['url'], ['https://example.test']]), ('メモ', [['x']])])
            # 1 枚目の A2 を計算結果の無い数式、2 枚目の A1 をエラー値にする
            with zipfile.ZipFile(str(td / 'a.xlsx')) as z:
                s1 = z.read('xl/worksheets/sheet1.xml').decode('utf-8')
                s2 = z.read('xl/worksheets/sheet2.xml').decode('utf-8')
            s1 = re.sub(r'<c r="A2"([^>]*?) t="(s|inlineStr)"([^>]*)>.*?</c>', r'<c r="A2"\1\3><f>1+1</f></c>', s1, flags=re.S)
            s2 = re.sub(r'<c r="A1"([^>]*?) t="(s|inlineStr)"([^>]*)>.*?</c>', r'<c r="A1"\1\3 t="e"><v>#REF!</v></c>', s2, flags=re.S)
            rewrite_zip(td / 'a.xlsx', td / 'b.xlsx', lambda n, d: s1.encode() if n.endswith('sheet1.xml') else (
                s2.encode() if n.endswith('sheet2.xml') else d))
            core.xlsx_read(str(td / 'b.xlsx'))
            with self.assertRaises(core.ToolError) as cm:
                core.xlsx_check(str(td / 'b.xlsx'), 'API一覧')
            self.assertIn('A2', str(cm.exception))
            with self.assertRaises(core.ToolError):
                core.xlsx_check(str(td / 'b.xlsx'), 'メモ')
            # 使うのは「API一覧」だけなので、「メモ」のエラー値は generate では問題にならない
            rewrite_zip(td / 'a.xlsx', td / 'c.xlsx', lambda n, d: s2.encode() if n.endswith('sheet2.xml') else d)
            with quiet():
                raw, recs = core.load_input(str(td / 'c.xlsx'), None, {})
            self.assertEqual(recs[0]['url'], 'https://example.test')


# OpenAPI 定義からの変換（style / explode・servers・encoding・--required-only・同じシードで同じデータ）
class OpenApiTests(unittest.TestCase):
    def path_of(self, style, explode, example, name='id'):
        op = {'parameters': [{'name': name, 'in': 'path', 'required': True, 'style': style, 'explode': explode,
                              'example': example}]}
        with quiet():
            return core.build_operation(context(), dict(path='/x/{%s}' % name, item={}, op=op, method='GET', key='get',
                                                         is_any=False), 'test')['url']

    def test_path_styles(self):
        cases = [('simple', False, ['a b', 'c/d'], '/x/a%20b,c%2Fd'), ('simple', True, {'k': 'v', 'n': 1}, '/x/k=v,n=1'),
                 ('simple', False, {'k': 'v'}, '/x/k,v'), ('label', False, ['a', 'b'], '/x/.a,b'),
                 ('label', True, ['a', 'b'], '/x/.a.b'), ('label', True, {'k': 'v', 'n': 1}, '/x/.k=v.n=1'),
                 ('matrix', False, 'blue', '/x/;id=blue'), ('matrix', False, ['a', 'b'], '/x/;id=a,b'),
                 ('matrix', True, ['a', 'b'], '/x/;id=a;id=b'), ('matrix', True, {'k': 'v'}, '/x/;k=v'),
                 ('matrix', False, {'k': 'v', 'n': 'x y'}, '/x/;id=k,v,n,x%20y')]
        for style, explode, example, expected in cases:
            with self.subTest(style=style, explode=explode, example=example):
                self.assertEqual(self.path_of(style, explode, example), expected)

    def test_query_styles_keep_values_distinguishable(self):
        q = core.query_pairs
        self.assertEqual(q('ids', ['a,b', 'c d'], 'form', False), [('ids', 'a%2Cb,c%20d', True)])
        self.assertEqual(q('ids', ['a', 'b'], 'form', True), [('ids', 'a', False), ('ids', 'b', False)])
        self.assertEqual(q('ids', ['x', 'y'], 'spaceDelimited', False), [('ids', 'x%20y', True)])
        self.assertEqual(q('ids', ['p', 'q'], 'pipeDelimited', False), [('ids', 'p%7Cq', True)])
        self.assertEqual(q('f', {'a': 'b c'}, 'deepObject', True), [('f[a]', 'b c', False)])
        self.assertEqual(q('o', core.to_gen({'k': 1, 'v': 'x,y'}), 'form', False), [('o', 'k,1,v,x%2Cy', True)])
        self.assertEqual(core.oa_row_pairs(q('ids', ['a,b', 'c'], 'form', False)), 'ids=a%2Cb,c')
        self.assertEqual(api(method='GET', query='ids=a%2Cb,c')['args'], [('ids', 'a%2Cb,c', False)])

    def test_row_pairs_encode_names_and_values_separately(self):
        self.assertEqual(core.oa_row_pairs([('a&b', 'x')]), 'a%26b=x')
        self.assertEqual(core.oa_row_pairs([('a', ' x&y ')]), 'a=%20x%26y%20')
        self.assertEqual(api(method='GET', query=core.oa_row_pairs([('a&b', '')]))['args'], [('a%26b', '', False)])

    def test_form_encoding_and_content_parameters(self):
        op = {'requestBody': {'content': {'application/x-www-form-urlencoded': {
            'example': {'ids': ['a', 'b'], 'n': 'x y'}, 'encoding': {'ids': {'explode': False}}}}}}
        self.assertEqual(core.build_body(context(), op)['pairs'], [('ids', 'a,b', True), ('n', 'x y', False)])
        p = {'name': 'filter', 'in': 'query', 'content': {'application/json': {'example': {'ids': [1, 2]}}}}
        self.assertEqual(core.param_text(context(), p), '{"ids":[1,2]}')
        p = {'name': 'q', 'in': 'query', 'content': {'text/plain': {'example': 'abc'}}}
        self.assertEqual(core.param_text(context(), p), 'abc')

    def test_required_only_skips_optional_body(self):
        op = {'requestBody': {'content': {'application/json': {'schema': {'type': 'object'}}}}}
        self.assertIsNone(core.build_body(context(required_only=True), op))
        op['requestBody']['required'] = True
        self.assertIsNotNone(core.build_body(context(required_only=True), op))

    def test_accept_skips_wildcards(self):
        op = {'responses': {'200': {'content': {'*/*': {}, 'application/xml': {}}}}}
        self.assertEqual(core.pick_accept(context(), op), 'application/xml')

    def test_operation_and_path_servers(self):
        doc = {'servers': [{'url': 'https://api.example.test/v1'}]}
        ctx = context(doc)
        item = {'servers': [{'url': 'https://files.example.test:8443/up'}]}
        op = {'servers': [{'url': '/v2'}]}
        self.assertEqual(core.op_server_url(ctx, dict(op=op, item=item)), 'https://api.example.test/v2')
        self.assertEqual(core.op_server_url(ctx, dict(op={}, item=item)), 'https://files.example.test:8443/up')
        self.assertEqual(core.op_server_url(ctx, dict(op={}, item={})), '')

    def test_same_seed_generates_the_same_test_data(self):
        # データ生成は JMeter_Tools の openapi2jmx と同じ（同じシードなら同じ値）。v1.0.0 の出力で固定する
        schema = json.loads('''{"type": "object", "required": ["id", "name"], "properties": {
          "id": {"type": "integer", "minimum": 1, "maximum": 999},
          "name": {"type": "string", "minLength": 3, "maxLength": 8},
          "code": {"type": "string", "pattern": "^[A-Z]{2}-[0-9]{3}$"},
          "mail": {"type": "string", "format": "email"},
          "uuid": {"type": "string", "format": "uuid"},
          "at": {"type": "string", "format": "date-time"},
          "price": {"type": "number", "minimum": 0.5, "maximum": 99.5},
          "tags": {"type": "array", "items": {"type": "string", "enum": ["a", "b", "c"]}, "minItems": 2, "maxItems": 3,
                   "uniqueItems": true},
          "flag": {"type": "boolean"},
          "nested": {"type": "object", "properties": {"x": {"type": "integer", "multipleOf": 5, "minimum": 10, "maximum": 50}}}
        }}''', object_pairs_hook=OrderedDict)
        ctx = core.Ctx({}, 12345, {'required_only': False, 'use_examples': False, 'any_method': 'GET'})
        values = [core.to_json(core.gen_value(ctx, schema, 0, []), 0, False) for _ in range(3)]
        self.assertEqual(values, [
            '{"id":316,"name":"AbyX0eYQ","code":"II-555","mail":"ysdq4s1j@example.com",'
            '"uuid":"8236478b-76df-40b3-8ecf-378da1f9955e","at":"2026-07-07T00:36:43Z","price":16.95,"tags":["a","c"],'
            '"flag":true,"nested":{"x":15}}',
            '{"id":532,"name":"tuiLKtPp","code":"LB-733","mail":"58wjhn7p@example.com",'
            '"uuid":"fff176ca-f4cd-4de4-ab0e-585334c85ca4","at":"2025-12-02T06:55:30Z","price":80.14,"tags":["c","b"],'
            '"flag":true,"nested":{"x":25}}',
            '{"id":740,"name":"hXUNCt5n","code":"IX-303","mail":"9ybqb3ro@example.com",'
            '"uuid":"31cc944b-bb76-47fe-ac6a-8b2cf8f5bff7","at":"2025-03-19T20:09:13Z","price":62.33,"tags":["a","c"],'
            '"flag":false,"nested":{"x":35}}'])


# add-curl の curl コマンドの解析（複数のコマンド・引用符・各オプション）
class CurlTests(unittest.TestCase):
    def test_multiple_commands(self):
        split = core.curl_commands
        bash = "curl 'https://a.test/x' \\\n  -H 'a: b' ;\ncurl 'https://a.test/y' -d 'k=v' ;\n"
        self.assertEqual(split(bash), [['curl', 'https://a.test/x', '-H', 'a: b'], ['curl', 'https://a.test/y', '-d', 'k=v']])
        cmd = 'curl "https://a.test/x" ^\r\n  -H "a: b" &\r\ncurl "https://a.test/y"\r\n'
        self.assertEqual(split(cmd), [['curl', 'https://a.test/x', '-H', 'a: b'], ['curl', 'https://a.test/y']])
        self.assertEqual(split('curl https://a.test/x\ncurl https://a.test/y'), [['curl', 'https://a.test/x'], ['curl', 'https://a.test/y']])
        self.assertEqual(split('curl https://a.test/x | jq . && curl -I https://a.test/y'),
                         [['curl', 'https://a.test/x'], ['jq', '.'], ['curl', '-I', 'https://a.test/y']])
        # 継続記号の無い折り返し（次の行が curl で始まらない）は 1 つのコマンドとして読む
        self.assertEqual(split('curl https://a.test/x\n  -H "a: b"'), [['curl', 'https://a.test/x', '-H', 'a: b']])

    def test_add_curl_appends_every_command(self):
        with workdir() as td:
            core.write_text(str(td / 'api.csv'), core.to_csv([['No', 'URL', 'メソッド'], ['1', 'https://a.test/0', 'GET']]), bom=True)
            core.write_text(str(td / 'c.txt'), 'curl https://a.test/1 ;\ncurl -X DELETE https://a.test/2\n')
            with quiet():
                self.assertEqual(core.cmd_add_curl({'input': str(td / 'api.csv'), 'curl_file': str(td / 'c.txt')}, []), 0)
            rows = core.parse_csv(core.read_text(str(td / 'api.csv'))[0])
            self.assertEqual([r[:3] for r in rows[1:]], [['1', 'https://a.test/0', 'GET'], ['2', 'https://a.test/1', 'GET'],
                                                         ['3', 'https://a.test/2', 'DELETE']])
            self.assertEqual(len(list(td.glob('api.csv.*.bak'))), 1)

    def test_add_curl_preserves_eol_and_encoding_bytes(self):
        """add-curl が CR / LF / CRLF、末尾改行有無、引用符内改行、各種文字コード、--dry-run、退避ファイルを正確に保持することを検証する。"""
        base_header = 'No,URL,メソッド,リクエストボディ'
        base_row = '1,https://a.test/0,GET,"line1\nline2"'
        for name, eol, trailing, enc, bom in (
            ('cr_trail', '\r', True, 'utf-8', False),
            ('cr_notrail', '\r', False, 'utf-8', False),
            ('lf_trail', '\n', True, 'utf-8', False),
            ('lf_notrail', '\n', False, 'utf-8', False),
            ('crlf_trail', '\r\n', True, 'utf-8', True),
            ('crlf_notrail', '\r\n', False, 'utf-8', False),
            ('cp932_cr', '\r', False, 'cp932', False),
            ('utf16le_cr', '\r', True, 'utf-16-le', True),
            ('utf16be_lf', '\n', False, 'utf-16-be', True),
        ):
            with self.subTest(case=name), workdir() as td:
                # 1 行目の引用符内に別種の改行を含めてもレコード区切りを誤認しないこと
                body_text = base_header + eol + base_row + (eol if trailing else '')
                prefix = b''
                if bom:
                    prefix = b'\xef\xbb\xbf' if enc == 'utf-8' else (b'\xff\xfe' if enc == 'utf-16-le' else b'\xfe\xff')
                orig_bytes = prefix + body_text.encode(enc)
                csv_path = td / 'api.csv'
                csv_path.write_bytes(orig_bytes)

                # --dry-run では変更も退避もしない
                with quiet():
                    self.assertEqual(core.cmd_add_curl({'input': str(csv_path), 'curl': 'curl https://a.test/1', 'dry_run': True}, []), 0)
                self.assertEqual(csv_path.read_bytes(), orig_bytes)
                self.assertEqual(list(td.glob('api.csv.*.bak')), [])

                # 実際の追記
                with quiet():
                    self.assertEqual(core.cmd_add_curl({'input': str(csv_path), 'curl': 'curl https://a.test/1'}, []), 0)
                after = csv_path.read_bytes()
                baks = list(td.glob('api.csv.*.bak'))
                self.assertEqual(len(baks), 1)
                self.assertEqual(baks[0].read_bytes(), orig_bytes)
                expected_suffix = (( '' if trailing else eol) + '2,https://a.test/1,GET,' + eol).encode(enc)
                self.assertEqual(after, orig_bytes + expected_suffix)
                rows = core.parse_csv(core.read_text(str(csv_path))[0])
                self.assertEqual(len(rows), 3)
                self.assertEqual(rows[1][3], 'line1\nline2')
                self.assertEqual(rows[2][:3], ['2', 'https://a.test/1', 'GET'])


# ファイルの扱い（Windows の予約名・退避ファイルの連番・書き込み失敗時に元のファイルを残す・JTL の集計）
class FileTests(unittest.TestCase):
    def test_reserved_windows_names(self):
        self.assertEqual(core.safe_file_name('CON.jmx', 'x.jmx'), '_CON.jmx')
        self.assertEqual(core.safe_file_name('lpt1', 'x.jmx'), '_lpt1')
        self.assertEqual(core.safe_file_name('console.jmx', 'x.jmx'), 'console.jmx')

    def test_backups_in_the_same_second_are_all_kept(self):
        with workdir() as td, quiet(), mock.patch.object(core, 'timestamp', return_value='20260101_000000'):
            path = str(td / 'api.jmx')
            for text in ('one', 'two', 'three'):
                core.write_jmx(path, text)
            self.assertEqual(sorted(p.name for p in td.iterdir()),
                             ['api.jmx', 'api.jmx.20260101_000000.bak', 'api.jmx.20260101_000000_2.bak'])
            self.assertEqual(sorted(p.read_text() for p in td.iterdir()), ['one', 'three', 'two'])

    def test_failed_write_keeps_the_current_file(self):
        with workdir() as td, quiet():
            path = td / 'api.jmx'
            path.write_text('original')
            with mock.patch.object(core, 'write_file', side_effect=core.ToolError('disk full')):
                with self.assertRaises(core.ToolError):
                    core.write_jmx(str(path), 'replacement')
            self.assertEqual([p.name for p in td.iterdir()], ['api.jmx'])
            self.assertEqual(path.read_text(), 'original')

    def test_jtl_summary_reads_csv(self):
        with workdir() as td, quiet():
            path = td / 'result.jtl'
            path.write_text('timeStamp,label,success,message\n1,"API,a",false,"line1\nline2"\n2,API b,true,ok\n',
                            encoding='utf-8')
            self.assertEqual(core.cmd_jtl_summary(str(path)), 3)
            path.write_text('timeStamp,label,success\n1,a,true\n', encoding='utf-8')
            self.assertEqual(core.cmd_jtl_summary(str(path)), 0)
            # ヘッダのみ（0 件）→ 終了コード 4
            path.write_text('timeStamp,label,success\n', encoding='utf-8')
            self.assertEqual(core.cmd_jtl_summary(str(path)), 4)
            # ヘッダ無し旧形式 JTL（1 行目が失敗、引用符内カンマ・改行あり）→ 終了コード 3
            path.write_text('1700000000001,10,"GET /a,b",500,"line1\nline2",TG 1-1,text,false,err\n', encoding='utf-8')
            self.assertEqual(core.cmd_jtl_summary(str(path)), 3)
            # ヘッダ無し旧形式 JTL（成功のみ）→ 終了コード 0
            path.write_text('1700000000001,10,GET /a,200,OK,TG 1-1,text,true,\n', encoding='utf-8')
            self.assertEqual(core.cmd_jtl_summary(str(path)), 0)
            # ラベルや応答メッセージが success でも先頭のサンプルを見出しと誤認しない。
            path.write_text('  \t\n1700000000001,10,success,500,NG,TG 1-1,text,false,\n'
                            '1700000000002,10,b,200,success,TG 1-1,text,true,\n', encoding='utf-8')
            self.assertEqual(core.cmd_jtl_summary(str(path)), 3)
            path.write_text('<testResults/>\n', encoding='utf-8')
            self.assertEqual(core.cmd_jtl_summary(str(path)), 0)
            self.assertTrue(core.WARNINGS)


class MergeTests(unittest.TestCase):
    """merge: Excel / CSV の JMX に OpenAPI の JMX を別のスレッドグループとして追加する。"""

    def generate(self, out, rows, settings, name, oa_conf=None, spec=None):
        td = out.parent
        if spec is None:
            write_csv(td / (name + '.csv'), rows)
            src = td / (name + '.csv')
        else:
            src = td / (name + '.json')
            src.write_text(json.dumps(spec), encoding='utf-8')
        write_csv(td / (name + '_set.csv'), [['設定キー', '設定値']] + settings)
        opts = {'input': str(src), 'settings': str(td / (name + '_set.csv')), 'out': str(out), 'jmx_name': name + '.jmx',
                'seed': '1', 'use_examples': True}
        if oa_conf is not None:
            write_csv(td / (name + '_oa.csv'), [['設定キー', '設定値']] + oa_conf)
            opts['oa_config'] = str(td / (name + '_oa.csv'))
        with quiet():
            self.assertEqual(core.cmd_generate(opts), 0)
        return out / (name + '.jmx')

    def openapi(self, url):
        return {'openapi': '3.0.3', 'info': {'title': 'oa', 'version': '1'}, 'servers': [{'url': url}],
                'paths': {'/items': {'get': {'responses': {'200': {'description': 'ok'}}}},
                          '/orders': {'post': {'requestBody': {'content': {'application/json': {'example': {'a': 1}}}},
                                               'responses': {'200': {'description': 'ok'}}}}}}

    def merge(self, base, adds, **extra):
        opts = {'jmx': str(base), 'merge': [str(a) for a in adds]}
        opts.update(extra)
        with quiet():
            self.assertEqual(core.cmd_merge(opts), 0)
        name = extra.get('jmx_name') or base.stem + '_merged.jmx'
        return ET.parse(str(base.parent / name)).getroot()

    def groups(self, root):
        ht = root.find('hashTree/hashTree')
        kids = list(ht)
        return [(kids[i], kids[i + 1]) for i in range(0, len(kids), 2)]

    def tg(self, root, prefix):
        found = [(el, ht) for el, ht in self.groups(root) if el.tag.endswith('ThreadGroup') and el.get('testname').startswith(prefix)]
        self.assertTrue(found, prefix)
        return found[0]

    def headers(self, ht):
        return [(prop(h, 'Header.name'), prop(h, 'Header.value'))
                for m in ht.findall('HeaderManager') for h in m.iter('elementProp')]

    def token_params(self, ht):
        return [prop(j, 'parameters') for j in ht.findall('JSR223PreProcessor')
                if j.get('testname') == core.SPEC['names']['access_token']]

    def test_tokens_hosts_and_headers_stay_in_each_thread_group(self):
        with workdir() as td:
            out = td / 'out'
            base = self.generate(out, [['URL', 'メソッド'], ['https://base.test/a', 'GET']],
                                 [['access_token_dir', 'tokA'], ['user_variables', 'ENV=dev'], ['csv_data', 'OFF']], 'base')
            oa1 = self.generate(out, None, [['user_variables', 'ENV=dev'], ['csv_data', 'OFF']], 'oa1',
                                [['TOKEN_DIR', 'tokB'], ['HEADERS', 'X-From: oa1']], self.openapi('http://oa.test:8080/v1'))
            oa2 = self.generate(out, None, [['user_variables', 'ENV=stg'], ['csv_data', 'OFF'], ['threads', '5']], 'oa2',
                                [['TOKEN_DIR', 'tokB']], self.openapi('http://oa.test:8080/v1'))
            root = self.merge(base, [oa1, oa2])
            # テストプラン直下には共通ヘッダ・クッキー管理を置かない（全スレッドグループの API に付くため）
            self.assertFalse([el for el, ht in self.groups(root) if el.tag in ('HeaderManager', 'CookieManager')])
            main = self.tg(root, core.SPEC['names']['main_tg'])[1]
            g2 = self.tg(root, '[任意] 追加処理2 ')[1]
            g3 = self.tg(root, '[任意] 追加処理3 ')[1]
            self.assertEqual(self.headers(main), [('Authorization', 'Bearer ${ACCESS_TOKEN}')])
            self.assertEqual(self.headers(g2)[:2], [('X-From', 'oa1'), ('Authorization', 'Bearer ${ACCESS_TOKEN}')])
            self.assertNotIn('X-From', [k for k, v in self.headers(g3)])
            # トークンのフォルダ・ファイルは、マージ先と違えば _2 を付け、追加する JMX どうしで同じなら共用する
            self.assertEqual(self.token_params(main), ['${__P(ACCESS_TOKEN_DIR,tokA)}|${__P(ACCESS_TOKEN_FILE,access_token.txt)}'])
            self.assertEqual(self.token_params(g2), ['${__P(ACCESS_TOKEN_DIR_2,tokB)}|${__P(ACCESS_TOKEN_FILE_2,*.token)}'])
            self.assertEqual(self.token_params(g3), self.token_params(g2))
            # 接続先は組（PROTOCOL / HOST / PORT）で同じ番号。共通変数 ENV は値が違う oa2 だけ ENV_2
            udv = dict((prop(a, 'Argument.name'), prop(a, 'Argument.value')) for a in root.find('hashTree/hashTree/Arguments').iter('elementProp'))
            self.assertEqual(udv['HOST'], '${__P(HOST,base.test)}')
            self.assertEqual((udv['PROTOCOL_2'], udv['HOST_2'], udv['PORT_2']),
                             ('${__P(PROTOCOL_2,http)}', '${__P(HOST_2,oa.test)}', '${__P(PORT_2,8080)}'))
            self.assertEqual((udv['ENV'], udv['ENV_2']), ('${__P(ENV,dev)}', '${__P(ENV_2,stg)}'))
            for ht in (g2, g3):
                self.assertEqual(set(prop(s, 'HTTPSampler.domain') for s in ht.findall('HTTPSamplerProxy')), {'${HOST_2}'})
            # スレッド数: 既定値が同じなら THREADS を共用し、違えば THREADS_2
            self.assertEqual(self.tg(root, '[任意] 追加処理2 ')[0].findtext("stringProp[@name='ThreadGroup.num_threads']"), '${__P(THREADS,1)}')
            self.assertEqual(self.tg(root, '[任意] 追加処理3 ')[0].findtext("stringProp[@name='ThreadGroup.num_threads']"), '${__P(THREADS_2,5)}')
            # テスト全体の要素（開始・終了処理・リスナー）は追加しない
            names = [el.get('testname') for el, ht in self.groups(root)]
            self.assertEqual(names.count(core.SPEC['names']['setup_tg']), 1)
            self.assertEqual(names.count(core.SPEC['names']['result_log']), 1)
            self.assertFalse([n for n in names if n.startswith('[任意] 事前処理 追加処理')])     # Excel は同じファイルのため読み直さない

    def test_per_api_thread_groups_share_one_token_source(self):
        with workdir() as td:
            out = td / 'out'
            base = self.generate(out, [['URL', 'メソッド'], ['https://base.test/a', 'GET']], [['csv_data', 'OFF']], 'base')
            oa = self.generate(out, None, [['csv_data', 'OFF'], ['excel_file', 'data/other.xlsx']], 'oa', [['TOKEN_DIR', 'tok']],
                               self.openapi('http://oa.test/v1'))
            root = self.merge(base, [oa], per_api=True)
            tgs = [(el, ht) for el, ht in self.groups(root) if el.get('testname').startswith('[任意] 追加処理2-')]
            self.assertEqual([el.get('testname').split(' ')[1] for el, ht in tgs], ['追加処理2-1', '追加処理2-2'])
            self.assertEqual([el.get('testname').split(' ', 2)[2] for el, ht in tgs],
                             ['API01_GET /items (Thread Group)', 'API02_POST /orders (Thread Group)'])
            for el, ht in tgs:
                self.assertEqual(len(ht.findall('HTTPSamplerProxy')), 1)
                self.assertEqual(self.token_params(ht), ['${__P(ACCESS_TOKEN_DIR,tok)}|${__P(ACCESS_TOKEN_FILE,*.token)}'])
                self.assertIn(('Authorization', 'Bearer ${ACCESS_TOKEN}'), self.headers(ht))
                rows = [j for j in ht.findall('JSR223PreProcessor') if j.get('testname') == core.SPEC['names']['excel_row']]
                self.assertEqual([prop(j, 'parameters') for j in rows], ['2'])
            # 別の Excel はデータ番号 2 で、追加処理2 の事前処理で読み込む
            el, ht = self.tg(root, '[任意] 事前処理 追加処理2')
            self.assertEqual([prop(j, 'parameters') for j in ht.findall('JSR223Sampler')],
                             ['${__P(EXCEL_FILE_2,data/other.xlsx)}|${__P(EXCEL_SHEET_2,)}|2'])

    def test_legacy_scripts_are_upgraded_and_merged_jmx_is_not_updated(self):
        with workdir() as td:
            out = td / 'out'
            base = self.generate(out, [['URL', 'メソッド'], ['https://base.test/a', 'GET']], [['access_token_dir', 'tok']], 'base')
            oa = self.generate(out, None, [], 'oa', [['TOKEN_DIR', 'tok2']], self.openapi('http://oa.test/v1'))
            old = '// old access token script\nvars.put("ACCESS_TOKEN", "x")\n'
            text = base.read_text(encoding='utf-8')
            current = core.xesc(core.SPEC['scripts']['access_token'])
            self.assertIn(current, text)
            base.write_text(text.replace(current, core.xesc(old)), encoding='utf-8')
            legacy = dict(core.MRG['legacy_scripts'], access_token=[core.hashlib.sha256(old.encode('utf-8')).hexdigest()])
            with mock.patch.dict(core.MRG, legacy_scripts=legacy):
                root = self.merge(base, [oa])
            scripts = [prop(j, 'script') for j in root.iter('JSR223PreProcessor')
                       if j.get('testname') == core.SPEC['names']['access_token']]
            self.assertEqual(scripts, [core.SPEC['scripts']['access_token']] * 2)
            write_csv(td / 'api.csv', [['URL', 'メソッド'], ['https://base.test/a', 'GET']])
            with quiet(), self.assertRaises(core.ToolError) as cm:
                core.cmd_generate({'input': str(td / 'api.csv'), 'update': str(out / 'base_merged.jmx')})
            self.assertIn('merge', str(cm.exception))

    def test_linux_cmd_describes_numbered_properties(self):
        self.assertIn(core.LXC['props']['ACCESS_TOKEN_DIR'], core.lx_desc('ACCESS_TOKEN_DIR_2'))
        self.assertIn(core.fill(core.LXC['nth_prop'], {'N': '2'}), core.lx_desc('ACCESS_TOKEN_DIR_2'))
        self.assertIn(core.fill(core.LXC['nth_host'], {'N': '3'}), core.lx_desc('HOST_3'))
        self.assertEqual(core.lx_desc('USER_2'), core.LXC['user_desc'])

    def test_merge_reads_each_input_once_and_is_atomic_on_error(self):
        """merge は各追加 JMX を 1 回だけ解析し、2 つ目以降に非対象/破損 JMX があれば出力ファイルを一切作らないこと。"""
        with workdir() as td:
            out = td / 'out'
            base = self.generate(out, [['URL', 'メソッド'], ['https://base.test/a', 'GET']], [], 'base')
            add1 = self.generate(out, [['URL', 'メソッド'], ['https://a1.test/x', 'GET']], [], 'add1')
            add2 = self.generate(out, [['URL', 'メソッド'], ['https://a2.test/y', 'GET']], [], 'add2')
            with quiet(), mock.patch.object(core, 'mg_read', wraps=core.mg_read) as spy:
                rc = core.cmd_merge({'jmx': str(base), 'merge': [str(add1), str(add2)], 'out': str(out), 'jmx_name': 'once.jmx'})
            self.assertEqual(rc, 0)
            self.assertEqual(spy.call_count, 3, 'base 1 回 + add 各 1 回 = 計 3 回であること')
            self.assertTrue((out / 'once.jmx').is_file())

            # 2 つ目が perf JMX / 破損 XML の場合は例外終了し出力ファイルを作らない
            perf = self.generate(out, [['URL', 'メソッド', '負荷区分'], ['https://p.test/x', 'GET', '計測']],
                                 [['jmx_structure', 'perf']], 'perf_bad')
            broken = out / 'broken.jmx'
            broken.write_text('<jmeterTestPlan><unclosed>', encoding='utf-8')
            for bad, name in ((perf, 'fail_perf.jmx'), (broken, 'fail_broken.jmx')):
                with self.subTest(bad=bad.name), quiet():
                    with self.assertRaises(core.ToolError):
                        core.cmd_merge({'jmx': str(base), 'merge': [str(add1), str(bad)], 'out': str(out), 'jmx_name': name})
                self.assertFalse((out / name).exists())
                self.assertFalse((out / (name[:-4] + '_linux_cmd.txt')).exists())


class PerfTests(unittest.TestCase):
    """perf 構成（設定 jmx_structure = perf）: API ごとのスレッドグループ・送信量の制御・負荷パターン。"""
    PN = core.SPEC['perf']['names']
    HEAD = ['No', 'API名', 'URL', 'メソッド', 'リクエストボディ', 'ボディ形式', '期待ステータス', '待機時間(ms)', 'JSON抽出',
            '負荷区分', '送信量(件/時)', '集計グループ', 'データファイル', '有効']
    ROWS = [['1', '販売条件チェック', 'https://in.test/m01', 'POST', '${M01_BODY}', 'json', '', '500', 'ID=$.id', '計測', '220000', 'IN',
             'data/M01.tsv', 'Y'],
            ['2', "例表's\\算出", 'https://in.test/m02', 'POST', '{"a":1}', '', '200', '', '', '', '', 'IN', '', ''],
            ['3', '契約内容照会', 'https://sf.test/b05', 'GET', '', '', '', '', '', '背景', '8820', 'SF', 'data/B05.csv', 'Y'],
            ['4', '停止中', 'https://sf.test/b06', 'GET', '', '', '', '', '', 'b', '0', '', '', 'N']]

    def generate(self, td, rows=None, settings=None, name='perf', **opts):
        write_csv(td / (name + '.csv'), [self.HEAD] + (self.ROWS if rows is None else rows))
        write_csv(td / (name + '_settings.csv'), [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'],
                                                  ['excel_data', 'OFF']] + (settings or []))
        args = {'input': str(td / (name + '.csv')), 'out': str(td / 'out')}
        args.update(opts)
        with quiet():
            self.assertEqual(core.cmd_generate(args), 0)
            warnings = list(core.WARNINGS)
        return td / 'out' / 'api_test.jmx', warnings

    def tree(self, path):
        root = ET.parse(str(path)).getroot()
        kids = list(root.find('hashTree/hashTree'))
        return root, [(kids[i], kids[i + 1]) for i in range(0, len(kids), 2)]

    def test_standard_is_the_default_and_ignores_perf_columns(self):
        self.assertEqual(config()['jmx_structure'], 'standard')
        with workdir() as td:
            write_csv(td / 'a.csv', [self.HEAD] + self.ROWS)
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'a.csv'), 'out': str(td / 'out')}), 0)
                self.assertFalse(any('負荷区分' in w or '集計グループ' in w for w in core.WARNINGS))
            text = (td / 'out' / 'api_test.jmx').read_text(encoding='utf-8')
            self.assertIn(core.SPEC['names']['main_tg'], text)
            self.assertNotIn('PERF_', text)
            self.assertNotIn(self.PN['setup_tg'], text)
            self.assertTrue((td / 'out' / 'api_test.jmx.base.json').is_file())
            self.assertFalse((td / 'out' / 'props').exists())

    def test_thread_group_per_api_with_throughput_control(self):
        with workdir() as td:
            jmx, warnings = self.generate(td, settings=[['access_token_dir', 'tok']])
            root, top = self.tree(jmx)
            names = [el.get('testname') for el, ht in top]
            for key in ('status', 'tag', 'agg', 'setup_tg', 'ctrl_tg', 'teardown_tg'):
                self.assertIn(self.PN[key], names)
            tgs = [(el, ht) for el, ht in top if el.tag == 'ThreadGroup' and el.get('testname').startswith('TG_')]
            self.assertEqual([el.get('testname') for el, ht in tgs],
                             ['TG_API01_計測_販売条件チェック[IN]', "TG_API02_計測_例表's\\算出[IN]",
                              core.fill(self.PN['chain_tg'], {'GROUP': '[IN]'}), 'TG_API03_背景_契約内容照会[SF]', 'TG_API04_背景_停止中'])
            self.assertEqual([el.get('enabled') for el, ht in tgs], ['true', 'true', 'true', 'true', 'false'])
            for el, ht in tgs:
                self.assertEqual(prop(el, 'ThreadGroup.scheduler'), 'true')
                self.assertEqual(prop(el, 'ThreadGroup.duration'), '${__P(PERF_TOTAL_SEC,1)}')
                self.assertEqual(prop(el, 'ThreadGroup.ramp_time'), '${__P(PERF_RAMPUP_SEC,0)}')
                self.assertEqual(el.find(".//stringProp[@name='LoopController.loops']").text, '-1')
                # アクセストークン読込はスレッドグループごと（読み込み方は standard と同じスクリプト）
                tokens = [j for j in ht.findall('JSR223PreProcessor') if j.get('testname') == core.SPEC['names']['access_token']]
                self.assertEqual([prop(j, 'script') for j in tokens], [core.SPEC['scripts']['access_token']])
            el, ht = tgs[0]
            self.assertEqual(prop(el, 'ThreadGroup.num_threads'), '${__P(PERF_TH_API01,0)}')
            sampler = ht.find('HTTPSamplerProxy')
            self.assertEqual(sampler.get('testname'), 'API01_IN_計測_販売条件チェック')
            ctt = sampler_children = list(ht[list(ht).index(sampler) + 1])
            timers = [x for x in sampler_children if x.tag == 'ConstantThroughputTimer']
            self.assertEqual(len(timers), 1)
            self.assertEqual(prop(timers[0], 'throughput'),
                             '${__jexl3(${__P(PERF_RATE_API01,0)} / 60.0 * ${__P(PERF_FACTOR_M,1)} / ${__P(PERF_TH_API01,1)})}')
            self.assertEqual(timers[0].find("intProp[@name='calcMode']").text, '0')
            waits = [x for x in ctt if x.tag == 'ConstantTimer']
            self.assertEqual([w.get('enabled') for w in waits], ['false'])
            data = [x for x in ht.findall('CSVDataSet')]
            self.assertEqual([(prop(d, 'filename'), prop(d, 'delimiter'), prop(d, 'quotedData'), prop(d, 'variableNames'))
                              for d in data], [('${__P(API01_DATA_FILE,data/M01.tsv)}', '\\t', 'false', '')])
            el, ht = tgs[3]
            self.assertIn('PERF_FACTOR_B', prop(next(ht.iter('ConstantThroughputTimer')), 'throughput'))
            self.assertEqual([prop(d, 'delimiter') for d in ht.findall('CSVDataSet')], [','])
            # 連続実行モード（M00）: 計測 API を上から順に、1 件目に送信量の制御、2 件目以降に間隔
            el, ht = tgs[2]
            self.assertEqual(prop(el, 'ThreadGroup.num_threads'), '${__P(PERF_TH_M00,0)}')
            self.assertEqual([s.get('testname') for s in ht.findall('HTTPSamplerProxy')],
                             ['API01_IN_計測_販売条件チェック', "API02_IN_計測_例表's\\算出"])
            self.assertEqual([t.get('testname') for t in ht.iter('ConstantThroughputTimer')], [core.fill(self.PN['chain_ctt'], {'N': '2'})])
            self.assertEqual([prop(t, 'ConstantTimer.delay') for t in ht.iter('ConstantTimer') if t.get('enabled') == 'true'],
                             ['${CHAIN_GAP_MS}'])
            # 共通変数: 送信量（空欄は perf_rate_per_hour、不正な値は警告して既定値）・スレッド数
            udv = dict((prop(a, 'Argument.name'), prop(a, 'Argument.value')) for a in root.find('hashTree/hashTree/Arguments').iter('elementProp'))
            self.assertEqual((udv['API01_RATE_PH'], udv['API02_RATE_PH'], udv['API03_RATE_PH'], udv['API04_RATE_PH']),
                             ('${__P(API01_RATE_PH,220000)}', '${__P(API02_RATE_PH,3600)}', '${__P(API03_RATE_PH,8820)}', '${__P(API04_RATE_PH,0)}'))
            self.assertEqual(udv['PATTERN'], '${__P(PATTERN,P1)}')
            self.assertEqual(udv['RUN_ID'], '${__P(RUN_ID,${__time(yyyyMMdd_HHmmss)})}')
            self.assertEqual(udv['M00_THREADS'], '${__P(M00_THREADS,0)}')
            # S01 の API 定義（Groovy の文字列としてエスケープ）
            s01 = [j for j in root.iter('JSR223PreProcessor') if j.get('testname') == self.PN['setup_script']][0]
            script = prop(s01, 'script')
            self.assertNotIn('@@API_TABLE@@', script)
            self.assertIn("    ['API02', true, '計測', 'IN', 'API02_IN_計測_例表\\'s\\\\算出', 3600d],", script)
            self.assertIn("    ['API04', false, '背景', '', 'API04_背景_停止中', 0d]\n]", script)
            # 認証ヘッダは共通ヘッダ（全スレッドグループの API に付く）
            self.assertIn(('Authorization', 'Bearer ${ACCESS_TOKEN}'),
                          [(prop(h, 'Header.name'), prop(h, 'Header.value')) for m in root.find('hashTree/hashTree').findall('HeaderManager')
                           if m.get('enabled') == 'true' for h in m.iter('elementProp')])
            # GUI 用のリスナーは無効、エラー詳細は有効
            listeners = dict((el.get('testname'), el.get('enabled')) for el, ht in top if el.tag == 'ResultCollector')
            self.assertEqual(listeners[core.SPEC['names']['view_tree']], 'false')
            self.assertEqual(listeners[core.SPEC['names']['error_xml']], 'true')
            # 待機時間・2xx 以外の期待ステータス・抽出した値の受け渡しは、案内を表示する（エラーにはしない）
            self.assertFalse([w for w in warnings if '2xx' in w])
            # データファイルが無い場合はひな形を作成する（警告にはしない）
            self.assertFalse([w for w in warnings if 'data' in w])
            self.assertTrue((td / 'out' / 'data' / 'M01.tsv').read_bytes().startswith(b'M01_BODY\n{"_sample":"M01-000001"'))
            self.assertTrue((td / 'out' / 'data' / 'B05.csv').read_bytes().startswith(b'API03_DATA\r\nAPI03_DATA-000001\r\n'))
            self.assertFalse((td / 'out' / 'api_test.jmx.base.json').exists())

    def test_single_measurement_api_has_no_chain_group_and_values_are_checked(self):
        with workdir() as td:
            rows = [['1', 'a', 'https://x.test/a', 'GET', '', '', '404', '', '', '計測', '007.50', 'G-1', ''],
                    ['2', 'b', 'https://x.test/b', 'GET', '', '', '', '', '', '背景', 'x', 'グループ', '']]
            jmx, warnings = self.generate(td, rows)
            root, top = self.tree(jmx)
            self.assertFalse([el for el, ht in top if el.get('testname').startswith('TG_M00')])
            udv = dict((prop(a, 'Argument.name'), prop(a, 'Argument.value')) for a in root.find('hashTree/hashTree/Arguments').iter('elementProp'))
            self.assertEqual(udv['API01_RATE_PH'], '${__P(API01_RATE_PH,7.5)}')       # 先頭の 0 を除く（__jexl3 の 8 進数を避ける）
            self.assertEqual(udv['API02_RATE_PH'], '${__P(API02_RATE_PH,3600)}')
            self.assertNotIn('M00_THREADS', udv)
            self.assertEqual([el.get('testname') for el, ht in top if el.get('testname').startswith('TG_')],
                             ['TG_API01_計測_a[G-1]', 'TG_API02_背景_b'])
            self.assertTrue(any('送信量(件/時)「x」' in w for w in warnings))
            self.assertTrue(any('集計グループ「グループ」' in w for w in warnings))
            self.assertTrue(any('2xx' in w and 'API01' in w for w in warnings))
        with workdir() as td:
            jmx, warnings = self.generate(td, [['1', 'c', 'https://x.test/c', 'GET', '', '', '', '', '', 'bad', '', '', '']])
            root, top = self.tree(jmx)
            self.assertTrue(any('負荷区分「bad」' in w for w in warnings))
            self.assertIn('TG_API01_計測_c', [el.get('testname') for el, ht in top])

    def test_chain_throughput_control_is_on_the_first_enabled_measurement_api(self):
        # 先頭の計測 API が無効のとき、連続実行モード（M00）の送信量の制御は次の有効な計測 API に置く
        # （無効な HTTP リクエストの配下のタイマーは働かず、送信量が制御されなくなるため）
        rows = [list(r) for r in self.ROWS]
        rows[0][-1] = 'N'
        rows.append(['5', '計測3', 'https://in.test/m05', 'GET', '', '', '', '', '', '計測', '100', 'IN', 'data/M05.csv', 'Y'])
        with workdir() as td:
            jmx, warnings = self.generate(td, rows=rows)
            root, top = self.tree(jmx)
            chain = [(el, ht) for el, ht in top if el.get('testname') == core.fill(self.PN['chain_tg'], {'GROUP': '[IN]'})]
            self.assertEqual(len(chain), 1)
            el, ht = chain[0]
            kids = list(ht)
            reqs = [(kids[i], kids[i + 1]) for i in range(len(kids) - 1) if kids[i].tag == 'HTTPSamplerProxy']
            self.assertEqual([(s.get('testname'), s.get('enabled')) for s, h in reqs],
                             [('API01_IN_計測_販売条件チェック', 'false'), ("API02_IN_計測_例表's\\算出", 'true'), ('API05_IN_計測_計測3', 'true')])
            self.assertEqual([[t.get('testname') for t in h.findall('ConstantThroughputTimer')] for s, h in reqs],
                             [[], [core.fill(self.PN['chain_ctt'], {'N': '2'})], []])
            self.assertEqual([[t.get('enabled') for t in h.findall('ConstantTimer') if t.get('testname') == self.PN['chain_gap']] for s, h in reqs],
                             [['true'], [], ['true']])
            self.assertIn('API02→API05', prop(next(ht.iter('ConstantThroughputTimer')), 'TestPlan.comments'))
            self.assertIn('API02→API05', prop(el, 'TestPlan.comments'))
            # 無効な API のテストデータは無効（有効な API のテストデータだけ読む）
            self.assertEqual([(d.get('testname'), d.get('enabled')) for d in ht.findall('CSVDataSet')],
                             [(core.fill(self.PN['chain_data'], {'ID': 'API01'}), 'false'),
                              (core.fill(self.PN['chain_data'], {'ID': 'API05'}), 'true')])
            # API ごとのスレッドグループ: 無効な API はスレッドグループごと無効
            tgs = dict((e.get('testname'), e.get('enabled')) for e, h in top if e.get('testname').startswith('TG_API'))
            self.assertEqual(tgs['TG_API01_計測_販売条件チェック[IN]'], 'false')
            self.assertEqual(tgs['TG_API05_計測_計測3[IN]'], 'true')

    def test_number_and_text_helpers(self):
        self.assertEqual([core.perf_number(v) for v in ('0', '007', '1.50', '2.000', '1e3', '-1', '1.1234567', '')],
                         ['0', '7', '1.5', '2', None, None, None, None])
        self.assertEqual(core.perf_category(' M '), '計測')
        self.assertEqual(core.perf_category('Background'), '背景')
        self.assertIsNone(core.perf_category('x'))
        self.assertEqual([core.perf_tps(v) for v in ('220000', '324', '0.18', '0')], ['61.1111', '0.0900', '0.0001', '0.0000'])
        self.assertEqual(core.prop_esc(' a\\b=c 日本\U0001F600\t'), '\\ a\\\\b=c \\u65E5\\u672C\\uD83D\\uDE00\\t')
        self.assertEqual(core.groovy_str("a'b\\c\nd"), "'a\\'b\\\\c\\nd'")

    def test_properties_and_run_scripts(self):
        with workdir() as td:
            jmx, warnings = self.generate(td, settings=[['user_variables', 'ENV=ステージ\nPATH_X=C:\\work'], ['test_plan_name', '性能 試験'],
                                                        ['access_token_dir', 'C:\\tok;/opt/tok']])
            props = td / 'out' / 'props'
            self.assertEqual(sorted(p.name for p in props.iterdir()),
                             ['api_test_env.properties', 'api_test_p0_smoke.properties', 'api_test_p1_peak.properties',
                              'api_test_p2_longrun.properties', 'api_test_p3_step.properties'])
            env = (props / 'api_test_env.properties').read_text(encoding='utf-8')
            lines = env.split('\n')
            self.assertIn('ENV=\\u30B9\\u30C6\\u30FC\\u30B8', lines)
            self.assertIn('PATH_X=C:\\\\work', lines)
            self.assertIn('ACCESS_TOKEN_DIR=C:\\\\tok;/opt/tok', lines)
            self.assertIn('#API01_RATE_PH=220000', lines)
            self.assertIn('#M00_THREADS=0', lines)
            self.assertIn('sample_variables=API_ID,CONTAINER,CATEGORY,STAGE_NO,PHASE,TARGET_FACTOR', lines)
            self.assertIn('jmeter.reportgenerator.report_title=\\u6027\\u80FD \\u8A66\\u9A13', lines)
            # 値の行（コメント以外）は ASCII だけ（ISO-8859-1 で読まれるため）
            self.assertTrue(all(ord(c) < 128 for x in lines if x and not x.startswith('#') for c in x))
            p3 = (props / 'api_test_p3_step.properties').read_text(encoding='utf-8')
            self.assertIn('PATTERN=P3\nLOAD_FACTORS=1.0,1.25,1.5\n', p3)
            run = td / 'out' / 'run'
            preset_names = ['run_api_test_helper_%s_%s.bat' % (lbl, pat)
                            for lbl, _so, pat in core.PERF['files']['run_helper_bat_presets']]
            self.assertEqual(sorted(p.name for p in run.iterdir()),
                             sorted(['run_api_test.bat', 'run_api_test.ps1', 'run_api_test.sh',
                                     'run_api_test_helper.bat', 'run_api_test_helper.sh'] + preset_names))
            sh = (run / 'run_api_test.sh').read_bytes()
            bat = (run / 'run_api_test.bat').read_bytes()
            ps1 = (run / 'run_api_test.ps1').read_bytes()
            hsh = (run / 'run_api_test_helper.sh').read_bytes()
            hbat = (run / 'run_api_test_helper.bat').read_bytes()
            self.assertNotIn(b'\r', sh)
            self.assertNotIn(b'\r', hsh)
            self.assertFalse(hsh.startswith(b'\xef\xbb\xbf'))
            self.assertEqual(hbat.count(b'\r\n'), hbat.count(b'\n'))
            self.assertTrue(all(b < 128 for b in hbat), 'helper bat は ASCII のみ')
            preset_props = core.PERF['files']['run_helper_bat_preset_props']
            self.assertEqual(preset_props, {'p2': {'MONITOR_SEC': '60'}})
            for lbl, so, pat in core.PERF['files']['run_helper_bat_presets']:
                pbat = (run / ('run_api_test_helper_%s_%s.bat' % (lbl, pat))).read_bytes()
                self.assertEqual(pbat.count(b'\r\n'), pbat.count(b'\n'), (lbl, pat))
                self.assertTrue(all(b < 128 for b in pbat), (lbl, pat))
                self.assertIn(('set "PATTERN=%s"\r\n' % pat).encode('ascii'), pbat, (lbl, pat))
                self.assertIn(('set "PROP_SEND_ONLY=%s"\r\n' % so).encode('ascii'), pbat, (lbl, pat))
                mon = preset_props.get(pat, {}).get('MONITOR_SEC', '')
                self.assertIn(('set "PROP_MONITOR_SEC=%s"\r\n' % mon).encode('ascii'), pbat, (lbl, pat))
                restored = pbat.replace(('set "PATTERN=%s"\r\n' % pat).encode('ascii'), b'set "PATTERN=p0"\r\n', 1)
                restored = restored.replace(('set "PROP_SEND_ONLY=%s"\r\n' % so).encode('ascii'), b'set "PROP_SEND_ONLY="\r\n', 1)
                if mon:
                    restored = restored.replace(('set "PROP_MONITOR_SEC=%s"\r\n' % mon).encode('ascii'), b'set "PROP_MONITOR_SEC="\r\n', 1)
                self.assertEqual(restored, hbat, (lbl, pat))
            self.assertIn(b'ENV_PROPS="${BASE_DIR}/props/api_test_env.properties"', sh)
            self.assertIn(b'JMX="${BASE_DIR}/api_test.jmx"', sh)
            # .bat は .ps1 を起動するだけのファイル（ASCII・CRLF）、.ps1 が本体（BOM 付き UTF-8・CRLF）
            self.assertEqual(bat.count(b'\r\n'), bat.count(b'\n'))
            self.assertTrue(all(b < 128 for b in bat), 'bat は ASCII のみ（コマンドプロンプトの文字コードに依存しない）')
            self.assertIn(b'set "RUN_PS1=%~dp0run_api_test.ps1"', bat)
            self.assertIn(b'powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%RUN_PS1%" %*', bat)
            self.assertTrue(ps1.startswith(b'\xef\xbb\xbf'), '.ps1 は BOM 付き UTF-8（Windows PowerShell 5.1 の文字化け防止）')
            self.assertEqual(ps1.count(b'\r\n'), ps1.count(b'\n'))
            self.assertIn(b"$Stem = 'api_test'", ps1)
            self.assertIn(b"$JmxName = 'api_test.jmx'", ps1)
            # テストプランの名前はスクリプトに書かない（" や $ を含む名前でスクリプトが壊れないように、実行時に JMX から読む。
            # 名前を変えて生成し直しても、実行スクリプトの内容は変わらない）
            for body in (sh, bat, ps1, hsh, hbat):
                self.assertNotIn('性能 試験'.encode('utf-8'), body)
                self.assertNotIn(b'@@', body)
            # JMeter を起動できない・テストを実行しなかった場合は、結果フォルダの zip を作らずにエラーで終わる
            # （JMeter は引数の誤りなどでも終了コード 0 で終わることがあるため、JTL が作られたかどうかでも確かめる）
            self.assertLess(sh.index(b'if [ ! -f "${JMETER_HOME}/bin/jmeter" ]'), sh.index(b'mkdir -- "$OUT"'))
            self.assertLess(sh.index(b'if [ ! -f "$JTL" ]; then\n  say "[ERROR]'), sh.index(b'make_zip "${BASE_DIR}/results"'))
            self.assertLess(ps1.index(b'if (-not [System.IO.File]::Exists($jmBat))'), ps1.index(b'[IO.Directory]::Move($pending, $out)'))
            if os.name == 'nt':
                # JMETER_HOME が誤っている場合（かっこを含むパスでも .bat の構文が崩れないこと）
                result = subprocess.run(['cmd.exe', '/c', str(run / 'run_api_test.bat'), 'p0'], stdout=subprocess.PIPE,
                                        stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                                        env=dict(os.environ, JMETER_HOME='C:\\no such (x86)\\jmeter'), timeout=120)
                out = result.stdout.decode('ascii', 'replace')
                self.assertEqual(result.returncode, 1, out)
                self.assertIn('[ERROR]', out)
                self.assertIn('"C:\\no such (x86)\\jmeter\\bin\\jmeter.bat"', out)
                self.assertFalse((td / 'out' / 'results').exists(), '結果フォルダを作る前に止まること')
            # 既にあるファイルは上書きしない（-f で作り直す）
            (props / 'api_test_env.properties').write_text('HOST=edited\n', encoding='utf-8')
            self.generate(td, settings=[['test_plan_name', 'x']])
            self.assertEqual((props / 'api_test_env.properties').read_text(encoding='utf-8'), 'HOST=edited\n')
            # 実行スクリプトが、いまの版で生成する内容と違う場合（前の版で生成したもの・編集したもの）は、作り直し方を案内する
            (run / 'run_api_test.sh').write_bytes(sh + b'# edited\n')
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                self.assertEqual(core.cmd_generate({'input': str(td / 'perf.csv'), 'out': str(td / 'out')}), 0)
            notes = [x for x in out.getvalue().split('\n') if x.startswith('[INFO] 実行スクリプトが')]
            self.assertEqual(len(notes), 1, out.getvalue())
            self.assertIn('run/run_api_test.sh', notes[0])
            self.assertNotIn('run_api_test.ps1', notes[0])
            self.assertEqual((run / 'run_api_test.sh').read_bytes(), sh + b'# edited\n')
            self.generate(td, settings=[['test_plan_name', 'x']], force=True)
            self.assertNotEqual((props / 'api_test_env.properties').read_text(encoding='utf-8'), 'HOST=edited\n')
            self.assertNotIn(b'# edited', (run / 'run_api_test.sh').read_bytes())

    def test_linux_cmd_uses_property_files(self):
        with workdir() as td:
            jmx, warnings = self.generate(td)
            text = (td / 'out' / 'api_test_linux_cmd.txt').read_text(encoding='utf-8')
            self.assertIn('-q props/api_test_env.properties', text)
            self.assertIn('-q props/api_test_p1_peak.properties', text)
            self.assertIn('./run/run_api_test.sh p1', text)
            self.assertIn('run/run_api_test.ps1', text)
            # 移送ガイド: アーカイブに入れるのは JMX のフォルダ直下の名前（props/・run/・data/・warmup/ はフォルダごと）
            self.assertIn('tar -czf api_test_bundle.tar.gz api_test.jmx api_test_linux_cmd.txt props run data warmup\n', text)
            self.assertIn('tar.exe -czf api_test_bundle.tar.gz api_test.jmx api_test_linux_cmd.txt props run data warmup\n', text)
            self.assertIn('cd "' + core.LXC['cd_here'] + '"', text)       # ファイルには、作成した PC のパスを書かない
            self.assertNotIn(str(td), text)
            self.assertIn("sed -i 's/\\r$//' run/*.sh props/*.properties warmup/*.sh", text)
            # 実行スクリプトの前に、ウォームアップ（対象 = JMX の接続先）を実行する
            warmup = r'\./warmup/warmup\.sh -f warmup/api_test_targets\.txt'
            self.assertRegex(text, r'\nchmod \+x run/run_api_test\.sh warmup/warmup\.sh\n' + warmup + r' [^\n]*\n\./run/run_api_test\.sh p0 --plan')
            self.assertRegex(text, r'\n {8}' + warmup + r' [^\n]*\n {8}\./run/run_api_test\.sh p0 --plan')     # 移送ガイドの (5) 実行
            self.assertRegex(text, '\n  例: ' + warmup + r' && \./run/run_api_test\.sh p1\n')
            self.assertEqual(core.wu_targets(jmx.read_text(encoding='utf-8'))[0],
                             [('in.test:443', '${PROTOCOL}://${HOST}:${PORT}'), ('sf.test:443', '${PROTOCOL_2}://${HOST_2}:${PORT_2}')])
            self.assertIn('export JMETER_HOME=/opt/apache-jmeter-5.6.3', text)
            self.assertNotIn('@@', text)
            self.assertIn('  -JAPI01_RATE_PH=220000\n      ' + core.fill(core.PERF['linux_api_props']['RATE_PH'], {'ID': 'API01'}), text)
            self.assertIn('data/M01.tsv', text)
            self.assertNotIn('-JPERF_', text)

    def test_perf_jmx_is_not_updated_or_merged(self):
        with workdir() as td:
            jmx, warnings = self.generate(td)
            with quiet(), self.assertRaises(core.ToolError) as cm:
                core.cmd_generate({'input': str(td / 'perf.csv'), 'update': str(jmx)})
            self.assertIn('perf', str(cm.exception))
            write_csv(td / 'std.csv', [self.HEAD] + self.ROWS)
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'std.csv'), 'out': str(td / 'std'), 'jmx_name': 'std.jmx'}), 0)
            for base, add in ((jmx, td / 'std' / 'std.jmx'), (td / 'std' / 'std.jmx', jmx)):
                with quiet(), self.assertRaises(core.ToolError) as cm:
                    core.cmd_merge({'jmx': str(base), 'merge': [str(add)], 'jmx_name': 'm.jmx'})
                self.assertIn('perf', str(cm.exception))
                self.assertFalse((base.parent / 'm.jmx').exists())
            # standard の JMX を perf の設定で -u することもできない（構成が変わるため）
            with quiet(), self.assertRaises(core.ToolError) as cm:
                core.cmd_generate({'input': str(td / 'perf.csv'), 'update': str(td / 'std' / 'std.jmx')})
            self.assertIn('jmx_structure', str(cm.exception))


    def test_perf_manual_structure_and_switching_kinds(self):
        # perf_manual 構成（定常稼働への移行を人が判断する）: perf 構成と同じ JMX の形で、C01・C02 だけが違う。UDV に指示を待つ上限・立ち上がりの
        # 判定の項目を加え、env のファイル・実行スクリプトも perf_manual 用になる。perf 構成の出力は変わらない
        PM = core.PERF_MANUAL
        self.assertEqual(config(jmx_structure='perf_manual')['jmx_structure'], 'perf_manual')
        self.assertEqual(config(jmx_structure='Perf_Manual')['jmx_structure'], core.resolve_settings({'jmx_structure': 'Perf_Manual'})['jmx_structure'])
        self.assertTrue(core.is_perf({'jmx_structure': 'perf_manual'}) and core.is_perf_manual({'jmx_structure': 'perf_manual'}))
        self.assertTrue(core.is_perf({'jmx_structure': 'perf'}) and not core.is_perf_manual({'jmx_structure': 'perf'}))
        self.assertFalse(core.is_perf({'jmx_structure': 'standard'}))
        with workdir() as td:
            perf_jmx, _ = self.generate(td / 'p')
            manual_jmx, warnings = self.generate(td / 'm', settings=[['jmx_structure', 'perf_manual']])
            self.assertEqual(warnings, [])
            # 生成の結果の表示: JMX の構成と、次に実行するコマンド（定常稼働の指示 steady を含む）
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                self.assertEqual(core.cmd_generate({'input': str(td / 'm' / 'perf.csv'), 'out': str(td / 'm' / 'out')}), 0)
            self.assertIn('JMX の構成: perf_manual（', out.getvalue())
            self.assertIn('./run/run_api_test.sh steady', out.getvalue())
            pt, mt = perf_jmx.read_text(encoding='utf-8'), manual_jmx.read_text(encoding='utf-8')
            self.assertFalse(core.perf_manual_jmx(pt))
            self.assertTrue(core.perf_manual_jmx(mt))
            names = lambda t: re.findall(r'testname="([^"]*)"', t)
            self.assertEqual([(a, b) for a, b in zip(names(pt), names(mt)) if a != b],
                             [(self.PN['ctrl_script'], PM['names']['ctrl_script']), (self.PN['monitor_script'], PM['names']['monitor_script'])])
            # UDV: MONITOR_SEC の後に STARTUP_WAIT_SEC・READY_COUNT・READY_ERROR_PCT（値は ${__P(…)} で -J・env のファイルから上書きできる）
            root = ET.parse(str(manual_jmx)).getroot()
            udv = [e.get('name') for e in root.iter('elementProp') if e.get('elementType') == 'Argument']
            i = udv.index('MONITOR_SEC')
            self.assertEqual(udv[i + 1:i + 4], ['STARTUP_WAIT_SEC', 'READY_COUNT', 'READY_ERROR_PCT'])
            self.assertNotIn('STARTUP_WAIT_SEC', udv[:i])
            self.assertIn('${__P(STARTUP_WAIT_SEC,3600)}', mt)
            self.assertNotIn('STARTUP_WAIT_SEC', pt)
            # S01 は実行計画のファイル名に JMX の名前を使う（@@RUN_STEM@@ を置き換え済み）
            self.assertNotIn('@@', mt)
            env = (td / 'm' / 'out' / 'props' / 'api_test_env.properties').read_text(encoding='utf-8').split('\n')
            self.assertEqual([x for x in env if x.startswith(('STARTUP_WAIT_SEC=', 'READY_COUNT=', 'READY_ERROR_PCT='))],
                             ['STARTUP_WAIT_SEC=3600', 'READY_COUNT=3', 'READY_ERROR_PCT=1'])
            self.assertLess(env.index('TOLERANCE_PCT=5'), env.index('STARTUP_WAIT_SEC=3600'))
            prun, mrun = td / 'p' / 'out' / 'run', td / 'm' / 'out' / 'run'
            preset_fnames = ['run_api_test_helper_%s_%s.bat' % (lbl, pat)
                             for lbl, _so, pat in core.PERF['files']['run_helper_bat_presets']]
            all_run_fnames = ['run_api_test.sh', 'run_api_test_helper.sh', 'run_api_test.ps1',
                              'run_api_test.bat', 'run_api_test_helper.bat'] + preset_fnames
            for fname in all_run_fnames:
                p, m = (prun / fname).read_bytes(), (mrun / fname).read_bytes()
                self.assertNotEqual(p, m, fname)
                self.assertNotIn(b'perf_manual', p, fname)
                self.assertIn(b'perf_manual', m, fname)
                self.assertNotIn(b'@@', m, fname)
            # 負荷パターンのファイルは perf と同じ値（P0～P3）で、perf_manual の説明が付く
            for name in ('p0_smoke', 'p1_peak', 'p2_longrun', 'p3_step'):
                pp = (td / 'p' / 'out' / 'props' / ('api_test_%s.properties' % name)).read_text(encoding='utf-8')
                mp = (td / 'm' / 'out' / 'props' / ('api_test_%s.properties' % name)).read_text(encoding='utf-8')
                values = lambda t: [x for x in t.split('\n') if x and not x.startswith('#')]
                self.assertEqual(values(pp), values(mp), name)
            # -u（JMX の更新）・merge はできない（perf と同じ）
            with quiet(), self.assertRaises(core.ToolError) as cm:
                core.cmd_generate({'input': str(td / 'm' / 'perf.csv'), 'settings': str(td / 'm' / 'perf_settings.csv'), 'update': str(manual_jmx)})
            self.assertIn('perf', str(cm.exception))
            with quiet(), self.assertRaises(core.ToolError) as cm:
                core.cmd_merge({'jmx': str(manual_jmx), 'merge': [str(perf_jmx)], 'jmx_name': 'm.jmx'})
            self.assertIn('perf', str(cm.exception))
            # 構成を切り替えて同じフォルダに generate: 既にある実行スクリプトは別の構成のものなので、上書きせずに警告する（-f で作り直す）
            def regenerate(structure, force=False):
                args = {'input': str(td / 'p' / 'perf.csv'), 'out': str(td / 'p' / 'out')}
                if force:
                    args['force'] = True
                write_csv(td / 'p' / 'perf_settings.csv', [['設定キー', '設定値'], ['jmx_structure', structure], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
                with quiet():
                    self.assertEqual(core.cmd_generate(args), 0)
                    return list(core.WARNINGS)
            psh = (prun / 'run_api_test.sh').read_bytes()
            warnings = regenerate('perf_manual')
            files = ', '.join(['run/run_api_test.sh', 'run/run_api_test_helper.sh', 'run/run_api_test.bat',
                               'run/run_api_test.ps1', 'run/run_api_test_helper.bat'] +
                              ['run/' + fn for fn in preset_fnames])
            kind = [w for w in warnings if '既にある実行スクリプトは' in w]
            self.assertEqual(len(kind), 1, warnings)
            self.assertIn('既にある実行スクリプトは perf 構成のものです: ', kind[0])
            self.assertIn('この JMX（perf_manual 構成）の実行スクリプトにするには', kind[0])
            for name in files.split(', '):
                self.assertIn(name, kind[0])
            self.assertEqual((prun / 'run_api_test.sh').read_bytes(), psh)
            self.assertTrue(core.perf_manual_jmx((td / 'p' / 'out' / 'api_test.jmx').read_text(encoding='utf-8')))
            warnings = regenerate('perf_manual', force=True)
            self.assertFalse([w for w in warnings if '既にある実行スクリプトは' in w], warnings)
            self.assertEqual((prun / 'run_api_test.sh').read_bytes(), (mrun / 'run_api_test.sh').read_bytes())
            # 元に戻す（perf_manual → perf）
            warnings = regenerate('perf')
            kind = [w for w in warnings if '既にある実行スクリプトは' in w]
            self.assertEqual(len(kind), 1, warnings)
            self.assertIn('既にある実行スクリプトは perf_manual 構成のものです: ', kind[0])
            self.assertIn('この JMX（perf 構成）の実行スクリプトにするには', kind[0])
            self.assertFalse(regenerate('perf', force=True))
            self.assertEqual((prun / 'run_api_test.sh').read_bytes(), psh)


def jmeter_csv_read(text, pos):
    """JMeter 5.6.3 の CSVSaveService.csvReadFile（引用符の解釈ありの 1 件の読み込み）をそのまま移したもの（比較用）。
    pos は [位置]。引用符の誤りは IOError。"""
    state, out, buf, push, ch = 'INITIAL', [], [], False, None
    while pos[0] < len(text):
        ch = text[pos[0]]
        pos[0] += 1
        push = False
        if state == 'INITIAL':
            if ch == '"':
                state = 'QUOTED'
            elif ch in ',\n\r':
                push = True
            else:
                buf.append(ch)
                state = 'PLAIN'
        elif state == 'PLAIN':
            if ch == '"':
                raise IOError('Cannot have quote-char in plain field')
            elif ch in ',\n\r':
                push, state = True, 'INITIAL'
            else:
                buf.append(ch)
        elif state == 'QUOTED':
            if ch == '"':
                state = 'EMBEDDEDQUOTE'
            else:
                buf.append(ch)
        else:
            if ch == '"':
                buf.append('"')
                state = 'QUOTED'
            elif ch in ',\n\r':
                push, state = True, 'INITIAL'
            else:
                raise IOError('Cannot have single quote-char in quoted field')
        if push:
            if ch == '\r' and pos[0] < len(text) and text[pos[0]] == '\n':
                pos[0] += 1
            out.append(''.join(buf))
            buf = []
        if ch in '\n\r' and state != 'QUOTED':
            return out
    if state == 'QUOTED':
        raise IOError('Missing trailing quote-char in quoted field')
    if buf or push or state == 'EMBEDDEDQUOTE':
        out.append(''.join(buf))
    return out


class PerfDataFileTests(unittest.TestCase):
    """perf 構成の「データファイル」列: 無ければテストデータのひな形を作成し、あれば内容を変えずに JMeter が読める形式か確かめる。"""
    HEAD = ['No', 'API名', 'URL', 'メソッド', 'クエリパラメータ', 'ヘッダ', 'ボディ形式', 'リクエストボディ', '応答検証文字列', 'JSON抽出',
            '前処理スクリプト', '負荷区分', 'データファイル']
    PM = core.PERF['msg']
    E = core.PERF['data_file']['errors']

    def row(self, no, data_file, url='https://a.test/x', method='GET', query='', headers='', body_type='', body='', expected='',
            json_extract='', pre=''):
        return [str(no), 'api%d' % no, url, method, query, headers, body_type, body, expected, json_extract, pre, '計測', data_file]

    def generate(self, td, rows, settings=None, structure='perf', **opts):
        values = OrderedDict([('jmx_structure', structure), ('csv_data', 'OFF'), ('excel_data', 'OFF')])
        values.update(settings or {})
        write_csv(td / 'perf.csv', [self.HEAD] + rows)
        write_csv(td / 'perf_settings.csv', [['設定キー', '設定値']] + [[k, v] for k, v in values.items()])
        args = {'input': str(td / 'perf.csv'), 'out': str(td / 'out')}
        args.update(opts)
        del core.WARNINGS[:]
        log = io.StringIO()
        with contextlib.redirect_stdout(log):
            self.assertEqual(core.cmd_generate(args), 0)
        return log.getvalue(), list(core.WARNINGS)

    def path(self, td, rel):
        return os.path.join(str(td / 'out'), rel)

    def test_template_header_is_the_variables_only_the_data_file_sets(self):
        # 連番・乱数・アクセストークン・共通変数・perf のパラメータ・接続先・共通前処理・vars.put・抽出・関数の変数は除く（参照の順）
        rows = [self.row(1, 'data/a.tsv', url='https://a.test/items/${ITEM_ID}?r=${RANDOM_NO}', method='POST',
                         query='q=${KEYWORD}&s=${SEQ}', headers='X-Token: ${ACCESS_TOKEN}\nX-Env: ${ENV}\nX-Run: ${RUN_ID}\nX-Host: ${HOST_2}',
                         body_type='json', body='{"qty":${QTY},"ts":"${TIMESTAMP}","sig":"${SIG}","id":"${AUTH_ID}","t":"${__time()}",'
                                                '"u":"${__UUID}","q2":"${QTY}"}',
                         expected='${EXPECT}', json_extract='AUTH_ID=$.id', pre="vars.put('SIG', 'x')")]
        with workdir() as td:
            log, warnings = self.generate(td, rows, {'access_token_dir': 'tok', 'user_variables': 'ENV=stg'})
            data = (td / 'out' / 'data' / 'a.tsv').read_bytes()
            self.assertEqual(core.check_data_file(self.path(td, 'data/a.tsv'), True), ([], ['ITEM_ID', 'KEYWORD', 'QTY', 'EXPECT'], 5))
        self.assertEqual(data.decode('utf-8').split('\n'),
                         ['ITEM_ID\tKEYWORD\tQTY\tEXPECT'] +
                         ['ITEM_ID-%06d\tKEYWORD-%06d\tQTY-%06d\tEXPECT-%06d' % (k, k, k, k) for k in range(1, 6)] + [''])
        self.assertFalse(data.startswith(b'\xef\xbb\xbf'))    # BOM なしの UTF-8・LF（JMeter は UTF-8 で読む）
        self.assertNotIn(b'\r', data)
        self.assertFalse(warnings)
        self.assertIn(core.fill(self.PM['data_created'], {'PATH': self.path(td, 'data/a.tsv'), 'IDS': 'API01',
                                                          'VARS': 'ITEM_ID, KEYWORD, QTY, EXPECT', 'N': '5'}), log)

    def test_switched_off_elements_do_not_exclude_their_variables(self):
        # 連番・乱数・共通前処理を OFF にした場合は、その変数もデータファイルで設定する。CSV データの列は除く
        rows = [self.row(1, 'data/b.tsv', query='a=${SEQ}&b=${RANDOM_NO}&c=${TIMESTAMP}&d=${USER_ID}&e=${KEYWORD}')]
        with workdir() as td:
            self.generate(td, rows, {'counter': 'OFF', 'random_variable': 'OFF', 'common_preprocessor': 'OFF', 'csv_data': 'ON',
                                     'csv_variables': 'USER_ID,PASSWORD'})
            header = (td / 'out' / 'data' / 'b.tsv').read_text(encoding='utf-8').split('\n')[0]
        self.assertEqual(header, 'SEQ\tRANDOM_NO\tTIMESTAMP\tKEYWORD')

    def test_whole_json_body_gets_placeholder_json_and_csv_is_quoted(self):
        rows = [self.row(1, 'data/m01.csv', method='POST', body_type='json', body=' ${M01_BODY}\n'),
                self.row(2, 'data/m01.csv', method='POST', body_type='json', body='${OTHER}'),   # 同じファイル: 両 API の変数名を含めて 1 回だけ
                self.row(3, 'data/c.csv', method='POST', body_type='raw', body='${C_BODY}'),     # JSON 以外のボディは仮の値
                self.row(4, 'data/none.TSV')]                                                    # 参照する変数が無い: APIxx_DATA
        with workdir() as td:
            log, warnings = self.generate(td, rows)
            m01 = (td / 'out' / 'data' / 'm01.csv').read_bytes()
            c = (td / 'out' / 'data' / 'c.csv').read_bytes()
            none = (td / 'out' / 'data' / 'none.TSV').read_bytes()
            for name, tsv in (('m01.csv', False), ('c.csv', False), ('none.TSV', True)):
                self.assertEqual(core.check_data_file(self.path(td, 'data/' + name), tsv)[0], [], name)   # ひな形は形式の誤りにならない
        sample = (b'"{""_sample"":""M01-%06d"",""_note"":""REPLACE_WITH_REAL_REQUEST_JSON""}",'
                  b'"{""_sample"":""OTHER-%06d"",""_note"":""REPLACE_WITH_REAL_REQUEST_JSON""}"\r\n')
        self.assertEqual(m01, b'M01_BODY,OTHER\r\n' + b''.join(sample % (k, k) for k in range(1, 6)))
        self.assertEqual(c, b'C_BODY\r\n' + b''.join(b'C-%06d\r\n' % k for k in range(1, 6)))
        self.assertEqual(none, b'API04_DATA\n' + b''.join(b'API04_DATA-%06d\n' % k for k in range(1, 6)))
        self.assertEqual(log.count(core.fill(self.PM['data_created'], {'PATH': '', 'IDS': '', 'VARS': '', 'N': ''})[:10]), 3)
        self.assertIn('（API01, API02。', log)
        self.assertFalse(warnings)

    def test_existing_file_is_not_changed_even_with_force(self):
        rows = [self.row(1, 'data/a.tsv', method='POST', body_type='json', body='${A_BODY}')]
        content = b'\xef\xbb\xbfA_BODY\r\n{"a":1}\r\n{"a":2}\r\n'      # BOM 付き UTF-8・CRLF は JMeter 5.6.3 が読める
        with workdir() as td:
            path = td / 'out' / 'data' / 'a.tsv'
            path.parent.mkdir(parents=True)
            path.write_bytes(content)
            os.utime(str(path), (1000000000, 1000000000))
            for force in (False, True):
                log, warnings = self.generate(td, rows, force=force)
                self.assertEqual(path.read_bytes(), content)
                self.assertEqual(os.stat(str(path)).st_mtime, 1000000000)
                self.assertFalse(warnings)
                self.assertIn(core.fill(self.PM['data_checked'], {'PATH': self.path(td, 'data/a.tsv'), 'IDS': 'API01', 'VARS': 'A_BODY',
                                                                  'N': '2'}), log)
            # 形式の誤りは警告するだけで、ファイルは変えない
            path.write_bytes(b'A_BODY\n{"a":1}\n\n')
            log, warnings = self.generate(td, rows)
            self.assertEqual(path.read_bytes(), b'A_BODY\n{"a":1}\n\n')
        self.assertEqual(warnings, [core.fill(self.PM['data_problem'], {
            'PATH': self.path(td, 'data/a.tsv'), 'IDS': 'API01', 'DETAIL': core.fill(self.E['blank'], {'LINES': '3 行目'})})])

    def test_format_errors_follow_jmeter_csv_data_set_rules(self):
        E, fill = self.E, core.fill
        cases = [
            # (内容, .tsv か, 期待する誤り, 変数名, データの行数)
            (b'A\n1\n', True, [], ['A'], 1),
            (b'\xef\xbb\xbf A \r\n1\r\n', True, [], ['A'], 1),                 # BOM は除き、変数名の前後の空白は JMeter と同じく除く
            (b'A\n{"x":"a,b"}\n"q"\n', True, [], ['A'], 2),                     # .tsv は引用符を解釈しない
            (b'"A","B"\n"x\ny",1\n"{""k"":1}",2\n,\n', False, [], ['A', 'B'], 3),    # 引用符で囲んだ値の改行・""
            (b'A,B\r1,2\r3,4', False, [], ['A', 'B'], 2),                       # 行の区切りは \r でもよい
            (b'', True, [E['empty']], [], 0),
            (b'\xef\xbb\xbf', True, [E['empty']], [], 0),
            (b'\xff\xfeA\x00\n\x00', True, [E['encoding']], [], 0),             # UTF-16
            (b'A\n\x82\xa0\n', True, [E['encoding']], [], 0),                  # Shift_JIS
            (b'A\n1\x002\n', True, [E['encoding']], [], 0),
            (b'"A\n\x82\xa0\n', True, [E['encoding']], [], 0),                 # 文字コードの誤りを優先（ファイルの最後まで読む）
            (b'"A\n1\n', True, [E['header_quote']], [], 0),
            (b'A"B",C\n1,2\n', False, [E['header_quote']], [], 0),
            (b'\n1\n', True, [E['header_blank']], [], 0),
            (b'A\t\tB\tA\tC D\n1\t2\t3\t4\t5\n', True,
             [fill(E['header_empty'], {'COLS': '2'}), fill(E['header_dup'], {'NAMES': '「A」'}), fill(E['header_char'], {'NAMES': '「C D」'})],
             ['A', '', 'B', 'A', 'C D'], 1),
            (b'A,B\n1,2\n', True, [fill(E['header_char'], {'NAMES': '「A,B」'})], ['A,B'], 1),           # .tsv なのにカンマ区切り
            (b'A\tB\n1\t2\n', False, [fill(E['header_char'], {'NAMES': '「A\\tB」'})], ['A\tB'], 1),   # .csv なのにタブ区切り
            (b'A\n', True, [E['no_rows']], ['A'], 0),
            (b'A\n\n', True, [E['no_rows'], fill(E['blank'], {'LINES': '2 行目'})], ['A'], 0),
            (b'A\n1\n\n2\n\n', False, [fill(E['blank'], {'LINES': '3, 5 行目'})], ['A'], 2),
            (b'A\tB\n1\n1\t2\t3\n1\t2\n', True, [fill(E['columns'], {'N': '2', 'LINES': '2, 3 行目'})], ['A', 'B'], 3),
            (b'A\n{"a":1}\n"x"y\n"ok"\n', False, [fill(E['quote'], {'LINES': '2, 3 行目'})], ['A'], 3),
            (b'A,B\n1,2\n"abc,3\n4,5\n', False, [fill(E['unclosed'], {'LINE': '3'})], ['A', 'B'], 2),
            (b'A,B\n' + b'1\n' * 7, False, [fill(E['columns'], {'N': '2', 'LINES': '2, 3, 4, 5, 6 行目など計 7 行'})], ['A', 'B'], 7),
        ]
        with workdir() as td:
            for i, (data, tsv, problems, names, rows) in enumerate(cases):
                with self.subTest(i=i, data=data):
                    p = td / ('d%d' % i)
                    p.write_bytes(data)
                    self.assertEqual(core.check_data_file(str(p), tsv), (problems, names, rows))

    def test_validator_reads_records_like_jmeter(self):
        # 引用符の解釈ありの読み方（行数・空行・列の数・引用符の誤り）が JMeter の CSVSaveService.csvReadFile と同じであること
        rnd = random.Random(20261109)
        marks = {'quote': '引用符（"）の使い方が正しくない', 'unclosed': '閉じられていません', 'columns': '列の数が',
                 'blank': '空行があります'}
        with workdir() as td:
            p = str(td / 'case.csv')
            for i in range(3000):
                body = ''.join(rnd.choice('"",ab\n\n\r') for _ in range(rnd.randint(0, 16)))
                with open(p, 'w', encoding='utf-8', newline='') as f:
                    f.write('A,B\n' + body)
                problems, names, rows = core.check_data_file(p, False)
                kinds = set(k for k, m in marks.items() for x in problems if m in x)
                text = 'A,B\n' + core.norm_nl(body)
                pos, ref_rows, ref_blank, ref_cols, error = [4], 0, False, False, False
                while pos[0] < len(text):
                    blank = text[pos[0]] == '\n'
                    try:
                        rec = jmeter_csv_read(text, pos)
                    except IOError:
                        error = True
                        break
                    if blank:
                        ref_blank = True
                        continue
                    ref_rows += 1
                    ref_cols = ref_cols or len(rec) != 2
                with self.subTest(body=body):
                    self.assertEqual(bool(kinds & {'quote', 'unclosed'}), error)
                    if not error:
                        self.assertEqual((rows, 'blank' in kinds, 'columns' in kinds), (ref_rows, ref_blank, ref_cols))

    def test_paths_that_cannot_be_used_here(self):
        rows = [self.row(1, '${DATA_DIR}/a.tsv'), self.row(2, 'data\\b.tsv'), self.row(3, 'data'), self.row(4, 'blocker/c.tsv')]
        if os.name != 'nt':
            rows.append(self.row(5, 'C:\\perf\\d.tsv'))    # Windows のパスは、Windows 以外では場所を決められない
        with workdir() as td:
            (td / 'out' / 'data').mkdir(parents=True)
            (td / 'out' / 'blocker').write_text('x', encoding='utf-8')    # フォルダを作れない（同じ名前のファイルがある）
            log, warnings = self.generate(td, rows)
            self.assertTrue((td / 'out' / 'data' / 'b.tsv').is_file())   # \ も区切りとして扱う（警告する）
            self.assertEqual(sorted(p.name for p in (td / 'out' / 'data').iterdir()), ['b.tsv'])
            self.assertEqual(sorted(p.name for p in (td / 'out').iterdir() if p.name not in ('props', 'run')),
                             ['api_test.jmx', 'api_test_linux_cmd.txt', 'api_test_windows_cmd.txt', 'blocker', 'data', 'warmup'])
        fill = core.fill
        self.assertIn(fill(self.PM['data_skip'], {'PATH': '${DATA_DIR}/a.tsv', 'IDS': 'API01'}), log)
        self.assertEqual(warnings[:3], [
            fill(self.PM['data_backslash'], {'PATH': 'data\\b.tsv', 'IDS': 'API02'}),
            fill(self.PM['data_problem'], {'PATH': self.path(td, 'data'), 'IDS': 'API03', 'DETAIL': self.E['not_file']}),
            fill(self.PM['data_write'], {'PATH': self.path(td, 'blocker/c.tsv'), 'IDS': 'API04'})])
        if os.name != 'nt':
            self.assertIn(fill(self.PM['data_skip'], {'PATH': 'C:\\perf\\d.tsv', 'IDS': 'API05'}), log)

    def test_standard_structure_does_not_use_data_files(self):
        with workdir() as td:
            log, warnings = self.generate(td, [self.row(1, 'data/a.tsv', query='q=${Q}')], structure='standard')
            self.assertFalse((td / 'out' / 'data' / 'a.tsv').exists())
        self.assertIn(self.PM['standard_cols'], log)
        self.assertNotIn('data/a.tsv', log)


class PerfBodyDataFileTests(unittest.TestCase):
    """perf 構成のデータファイル: リクエストボディに記入した値をデータファイルの変数（APIxx_項目名。配列などは連番）にして JMX から参照し、
    データファイルが無ければ記入した値を初期データ 1 行として作成する。"""
    HEAD, PM, row, generate, path = (PerfDataFileTests.HEAD, PerfDataFileTests.PM, PerfDataFileTests.row, PerfDataFileTests.generate,
                                     PerfDataFileTests.path)

    def body_row(self, no, data_file, body_type, body, method='POST', **values):
        return self.row(no, data_file, url='https://a.test/%d' % no, method=method, body_type=body_type, body=body, **values)

    def jmx_samplers(self, td):
        return dict((s.get('testname'), s) for s in ET.parse(str(td / 'out' / 'api_test.jmx')).getroot().iter('HTTPSamplerProxy'))

    def raw_body(self, sampler):
        return [prop(a, 'Argument.value') for a in sampler.findall(".//collectionProp[@name='Arguments.arguments']/elementProp")][0]

    def test_json_values_become_columns_with_numbered_array_items(self):
        body = ('{\n "user": {"id": "u001", "name": "山田"},\n "age": 30, "rate": -1.5e3, "vip": true, "memo": null, "empty": "",\n'
                ' "items": [{"code": "A1", "tags": ["x", "y"]}, {"code": "B2"}],\n'
                ' "a-b.c": "k", "キー": "値", "esc\\u00e9": "q\\"t"\n}')
        names = ['API01_user_id', 'API01_user_name', 'API01_age', 'API01_rate', 'API01_vip', 'API01_memo', 'API01_empty',
                 'API01_items_1_code', 'API01_items_1_tags_1', 'API01_items_1_tags_2', 'API01_items_2_code', 'API01_a_b_c', 'API01_キー',
                 'API01_escé']
        with workdir() as td:
            log, warnings = self.generate(td, [self.body_row(1, 'data/j.tsv', 'json', body, query='qty=${QTY}&seq=${SEQ}')])
            data = (td / 'out' / 'data' / 'j.tsv').read_text(encoding='utf-8')
            check = core.check_data_file(self.path(td, 'data/j.tsv'), True)
            sampler = self.jmx_samplers(td)['API01_計測_api1']
            comment = [prop(c, 'TestPlan.comments') for c in ET.parse(str(td / 'out' / 'api_test.jmx')).getroot().iter('CSVDataSet')]
        # 1 行目 = 参照している変数（QTY。SEQ は連番）とリクエストボディの項目、2 行目 = 記入した値（文字列は引用符の中のまま）
        self.assertEqual(data.split('\n'), ['\t'.join(['QTY'] + names),
                                            '\t'.join(['QTY-000001', 'u001', '山田', '30', '-1.5e3', 'true', 'null', '', 'A1', 'x', 'y', 'B2',
                                                       'k', '値', 'q\\"t']), ''])
        self.assertEqual(check, ([], ['QTY'] + names, 1))
        self.assertEqual(self.raw_body(sampler), (
            '{\n "user": {"id": "${API01_user_id}", "name": "${API01_user_name}"},\n "age": ${API01_age}, "rate": ${API01_rate}, '
            '"vip": ${API01_vip}, "memo": ${API01_memo}, "empty": "${API01_empty}",\n'
            ' "items": [{"code": "${API01_items_1_code}", "tags": ["${API01_items_1_tags_1}", "${API01_items_1_tags_2}"]}, '
            '{"code": "${API01_items_2_code}"}],\n "a-b.c": "${API01_a_b_c}", "キー": "${API01_キー}", "esc\\\\u00e9": "${API01_escé}"\n}'))
        self.assertIn(core.fill(core.PERF['comments']['data_body'], {'ID': 'API01', 'N': '14'}), comment[0])
        self.assertFalse(warnings)
        self.assertIn(core.fill(self.PM['data_created_body'], {'PATH': self.path(td, 'data/j.tsv'), 'IDS': 'API01',
                                                               'VARS': ', '.join(['QTY'] + names)}), log)
        self.assertIn(core.fill(self.PM['data_body_mapped'], {'ID': 'API01', 'KIND': 'json', 'N': '14', 'PATH': self.path(td, 'data/j.tsv')}),
                      log)

    def test_xml_form_multipart_and_raw_follow_the_body_type(self):
        xml = ('<?xml version="1.0"?>\n<!-- c -->\n<ns:req xmlns:ns="urn:a" xmlns="urn:b" xsi:type="t" ver="2">\n <head><id>H1</id></head>\n'
               ' <line no="1"><amt>100</amt></line>\n <line no="2"><amt> 200 </amt><memo><![CDATA[x]]></memo></line>\n <empty/>\n'
               ' <multi>a\nb</multi>\n</ns:req>')
        rows = [self.body_row(1, 'data/x.csv', 'xml', xml, query='note=${NOTE}'),
                self.body_row(2, 'data/f.tsv', 'form', 'a=1&b=x y\nb=z\nd=%41%42\n日本=語'),
                self.body_row(3, 'data/m.tsv', 'multipart', 'f=%E6%97%A5'),
                self.body_row(4, 'data/r.csv', 'raw', '  line1\n\tline2  '),
                self.body_row(5, 'data/r.tsv', 'raw', '  line1\n\tline2  '),          # タブ・改行を含む値は .tsv に書けない
                self.body_row(6, 'data/v.tsv', 'raw', 'id=${SEQ}')]                    # ${…} を含む raw の本文はそのまま
        with workdir() as td:
            log, warnings = self.generate(td, rows)
            files = dict((p.name, p.read_bytes()) for p in (td / 'out' / 'data').iterdir())
            checks = dict((n, core.check_data_file(self.path(td, 'data/' + n), n.endswith('.tsv'))[0]) for n in files)
            s = self.jmx_samplers(td)
        self.assertEqual(files['x.csv'].decode('utf-8'), (
            'NOTE,API01_ver,API01_head_id,API01_line_1_no,API01_line_1_amt,API01_line_2_no,API01_line_2_amt,API01_multi\r\n'
            'NOTE-000001,2,H1,1,100,2,200,"a\nb"\r\n'))
        self.assertEqual(self.raw_body(s['API01_計測_api1']), (
            '<?xml version="1.0"?>\n<!-- c -->\n<ns:req xmlns:ns="urn:a" xmlns="urn:b" xsi:type="t" ver="${API01_ver}">\n'
            ' <head><id>${API01_head_id}</id></head>\n <line no="${API01_line_1_no}"><amt>${API01_line_1_amt}</amt></line>\n'
            ' <line no="${API01_line_2_no}"><amt> ${API01_line_2_amt} </amt><memo><![CDATA[x]]></memo></line>\n <empty/>\n'
            ' <multi>${API01_multi}</multi>\n</ns:req>'))
        # form: 同じ名前の項目は連番。%XX で書いた値はエンコード済みのまま（JMeter はエンコードしない）
        self.assertEqual(files['f.tsv'].decode('utf-8'), 'API02_a\tAPI02_b_1\tAPI02_b_2\tAPI02_d\tAPI02_日本\n1\tx y\tz\t%41%42\t語\n')
        self.assertEqual(arguments(s['API02_計測_api2']), [
            ('a', '${API02_a}', 'true'), ('b', '${API02_b_1}', 'true'), ('b', '${API02_b_2}', 'true'),
            ('d', '${API02_d}', 'false'), ('日本', '${API02_日本}', 'true')])
        self.assertEqual(files['m.tsv'].decode('utf-8'), 'API03_f\n日\n')
        self.assertEqual(arguments(s['API03_計測_api3']), [('f', '${API03_f}', 'false')])
        # raw: 本文全体（前後の空白・改行を除く）を APIxx_BODY に。.csv は改行・タブを引用符で囲んで書く
        self.assertEqual(files['r.csv'].decode('utf-8'), 'API04_BODY\r\n"line1\n\tline2"\r\n')
        self.assertEqual(self.raw_body(s['API04_計測_api4']), '  ${API04_BODY}  ')
        self.assertEqual(files['r.tsv'], b'API05_DATA\n' + b''.join(b'API05_DATA-%06d\n' % k for k in range(1, 6)))
        self.assertEqual(self.raw_body(s['API05_計測_api5']), '  line1\n\tline2  ')
        self.assertEqual(self.raw_body(s['API06_計測_api6']), 'id=${SEQ}')
        self.assertEqual(checks, dict((n, []) for n in files))      # 作成したデータファイルは形式の誤りにならない
        self.assertEqual(warnings, [core.fill(self.PM['data_body_tsv'], {'ID': 'API05', 'VARS': 'API05_BODY'})])
        for aid, kind, n, name in (('API01', 'xml', '7', 'x.csv'), ('API02', 'form', '5', 'f.tsv'), ('API03', 'multipart', '1', 'm.tsv'),
                                   ('API04', 'raw', '1', 'r.csv')):
            self.assertIn(core.fill(self.PM['data_body_mapped'], {'ID': aid, 'KIND': kind, 'N': n, 'PATH': self.path(td, 'data/' + name)}), log)
        self.assertNotIn('API05 のリクエストボディ', log)

    def test_tsv_keeps_values_with_tabs_and_newlines_and_xml_text_is_trimmed(self):
        with workdir() as td:
            log, warnings = self.generate(td, [self.body_row(1, 'data/x.tsv', 'xml', '<a>\n <b>\n  one\n </b>\n <c>x\ty</c>\n <d>z</d>\n</a>')])
            data = (td / 'out' / 'data' / 'x.tsv').read_text(encoding='utf-8')
            body = self.raw_body(self.jmx_samplers(td)['API01_計測_api1'])
        self.assertEqual(data, 'API01_b\tAPI01_d\none\tz\n')
        self.assertEqual(body, '<a>\n <b>\n  ${API01_b}\n </b>\n <c>x\ty</c>\n <d>${API01_d}</d>\n</a>')
        self.assertEqual(warnings, [core.fill(self.PM['data_body_tsv'], {'ID': 'API01', 'VARS': 'API01_c'})])

    def test_existing_file_without_the_column_keeps_the_written_value(self):
        rows = [self.body_row(1, 'data/a.tsv', 'json', '{"a": 1, "b": "x", "c": [true]}')]
        with workdir() as td:
            path = td / 'out' / 'data' / 'a.tsv'
            path.parent.mkdir(parents=True)
            path.write_bytes(b'API01_a\tAPI01_c_1\n5\tfalse\n')
            log, warnings = self.generate(td, rows, force=True)
            self.assertEqual(path.read_bytes(), b'API01_a\tAPI01_c_1\n5\tfalse\n')     # 既にあるファイルは変えない
            body = self.raw_body(self.jmx_samplers(td)['API01_計測_api1'])
        self.assertEqual(body, '{"a": ${API01_a}, "b": "x", "c": [${API01_c_1}]}')
        self.assertEqual(warnings, [core.fill(self.PM['data_body_missing'], {'PATH': self.path(td, 'data/a.tsv'), 'ID': 'API01',
                                                                             'VARS': 'API01_b'})])
        self.assertIn(core.fill(self.PM['data_body_mapped'], {'ID': 'API01', 'KIND': 'json', 'N': '2', 'PATH': self.path(td, 'data/a.tsv')}), log)

    def test_bodies_that_cannot_be_parsed_are_sent_as_written(self):
        T = core.PERF['data_file']['body_errors']
        rows = [self.body_row(1, 'data/a.tsv', 'json', '{"a": 1,\n "b": [1, 2}'),
                self.body_row(2, 'data/b.tsv', 'xml', '<a>\n<b>1</c>\n</a>'),
                self.body_row(3, 'data/c.tsv', 'json', '[' * 65 + ']' * 65),
                self.body_row(4, 'data/d.tsv', 'auto', '<a>1</a><b>2</b>'),         # auto → xml（ルート要素が 2 つ）
                self.body_row(5, 'data/e.tsv', 'json', '[' * 64 + '1' + ']' * 64)]  # 入れ子 64 段までは読む
        with workdir() as td:
            log, warnings = self.generate(td, rows)
            s = self.jmx_samplers(td)
            bodies = [self.raw_body(s['API%02d_計測_api%d' % (k, k)]) for k in range(1, 6)]
            e = (td / 'out' / 'data' / 'e.tsv').read_text(encoding='utf-8')
        self.assertEqual(bodies[:4], [r[7] for r in rows[:4]])
        self.assertEqual(bodies[4], '[' * 64 + '${API05_' + '_'.join(['1'] * 64) + '}' + ']' * 64)
        self.assertEqual(e.split('\n')[1], '1')
        self.assertEqual(warnings, [
            core.fill(self.PM['data_body_parse'], {'ID': 'API01', 'KIND': 'json', 'DETAIL': core.fill(T['json'], {'LINE': '2'})}),
            core.fill(self.PM['data_body_parse'], {'ID': 'API02', 'KIND': 'xml', 'DETAIL': core.fill(T['xml'], {'LINE': '2'})}),
            core.fill(self.PM['data_body_parse'], {'ID': 'API03', 'KIND': 'json', 'DETAIL': core.fill(T['depth'], {'MAX': '64'})}),
            core.fill(self.PM['data_body_parse'], {'ID': 'API04', 'KIND': 'xml', 'DETAIL': core.fill(T['xml'], {'LINE': '1'})})])

    def test_shared_file_has_every_apis_columns_and_chain_mode_uses_them(self):
        # 同じデータファイルの API: 1 行目は各 API の項目の変数（API ごとの接頭辞で重ならない）。ほかで値を設定する変数とは _2 で分ける
        rows = [self.body_row(1, 'data/s.tsv', 'json', '{"a": 1}'), self.body_row(2, 'data/s.tsv', 'json', '{"a": 2, "b": [3]}')]
        with workdir() as td:
            log, warnings = self.generate(td, rows, {'user_variables': 'API01_a=zzz'})
            data = (td / 'out' / 'data' / 's.tsv').read_text(encoding='utf-8')
            plan = ET.parse(str(td / 'out' / 'api_test.jmx')).getroot()
            bodies = [(s.get('testname'), self.raw_body(s)) for s in plan.iter('HTTPSamplerProxy')]
        self.assertEqual(data, 'API01_a_2\tAPI02_a\tAPI02_b_1\n1\t2\t3\n')
        self.assertEqual(bodies, [('API01_計測_api1', '{"a": ${API01_a_2}}'), ('API02_計測_api2', '{"a": ${API02_a}, "b": [${API02_b_1}]}'),
                                  ('API01_計測_api1', '{"a": ${API01_a_2}}'), ('API02_計測_api2', '{"a": ${API02_a}, "b": [${API02_b_1}]}')])
        self.assertFalse(warnings)
        self.assertIn('（API01, API02。', log)

    def test_backslashes_are_doubled_only_when_the_body_had_no_variables(self):
        # JMeter は ${…} を含む値の \\ → \ などを解釈するため、${ の無かった本文は残りの部分の \ を \\ にして、記入したとおりに送る
        rows = [self.body_row(1, 'data/a.tsv', 'json', '{"k\\\\x": "v\\\\w", "n": 1}'),
                self.body_row(2, 'data/b.tsv', 'json', '{"k\\\\x": "${SEQ}", "n": 1}'),
                self.body_row(3, 'data/c.tsv', 'xml', '<a p="\\">\\<b>1</b></a>')]
        with workdir() as td:
            self.generate(td, rows)
            s = self.jmx_samplers(td)
            bodies = [self.raw_body(s['API%02d_計測_api%d' % (k, k)]) for k in (1, 2, 3)]
            data = (td / 'out' / 'data' / 'a.tsv').read_text(encoding='utf-8')
        self.assertEqual(bodies, ['{"k\\\\\\\\x": "${API01_k_x}", "n": ${API01_n}}', '{"k\\\\x": "${SEQ}", "n": 1}',
                                  '<a p="${API03_p}">\\\\<b>${API03_b}</b></a>'])
        self.assertEqual(data, 'API01_k_x\tAPI01_n\nv\\\\w\t1\n')

    def test_files_placed_by_the_user_get_the_variable_names(self):
        rows = [self.body_row(1, '${DIR}/a.tsv', 'json', '{"a": [1, 2]}'), self.body_row(2, 'data', 'json', '{"b": 1}')]
        with workdir() as td:
            (td / 'out' / 'data').mkdir(parents=True)
            log, warnings = self.generate(td, rows)
            s = self.jmx_samplers(td)
        self.assertEqual(self.raw_body(s['API01_計測_api1']), '{"a": [${API01_a_1}, ${API01_a_2}]}')
        self.assertEqual(self.raw_body(s['API02_計測_api2']), '{"b": ${API02_b}}')
        self.assertIn(core.fill(self.PM['data_body_need'], {'PATH': '${DIR}/a.tsv', 'IDS': 'API01', 'VARS': 'API01_a_1, API01_a_2'}), log)
        self.assertIn(core.fill(self.PM['data_body_need'], {'PATH': self.path(td, 'data'), 'IDS': 'API02', 'VARS': 'API02_b'}), log)

    def test_parsers(self):
        J = core.json_body_items
        self.assertEqual(J(' "abc" '), [(1, 6, [], 'abc', True)])
        self.assertEqual(J('[1, ${X}, {"k": ${__time()}}, []]'), [(1, 2, [1], '1', False)])
        self.assertEqual(J('{"a":{"b":[[0]]}}'), [(12, 13, ['a', 'b', 1, 1], '0', False)])
        for bad in ('', '{', '{"a" 1}', '[1,]', '01', '1 2', '{"a": tru}', '"open', '{a: 1}', '${X'):
            with self.subTest(bad=bad):
                self.assertRaises(core.BodyParseError, J, bad)
        X = core.xml_body_items
        self.assertEqual(X('<r>1</r>'), [(3, 4, ['r'], '1', False)])
        self.assertEqual(X('<!DOCTYPE r [<!ENTITY e "x">]><r a=\'1\'/>'), [(36, 37, ['a'], '1', False)])
        for bad in ('', 'text', '<r>', '<r></s>', '<r/><s/>', '<r a=1/>', 'x<r/>'):
            with self.subTest(bad=bad):
                self.assertRaises(core.BodyParseError, X, bad)
        self.assertEqual(core.data_name_part('a-b c　d日本\U0001F600_9'), 'a_b_c_d日本\U0001F600_9')
        self.assertEqual(core.json_unescape('a\\u00e9\\ud83d\\n\\"'), 'aé_\n"')


# 環境変数設定（JMETER_HOME / JAVA_HOME / Path / HEAP）の xlsx・CSV・Base64・perf・run 起動時適用
class EnvSettingsTests(unittest.TestCase):
    WINDOWS = os.name == 'nt'

    def _norm_path(self, p):
        s = os.path.normpath(str(p)).replace('\\', '/')
        if self.WINDOWS and len(s) >= 2 and s[1] == ':' and s[0].isalpha():
            return s[0].lower() + s[1:]
        return s

    def _split_path(self, raw_path):
        out = []
        for entry in (raw_path or '').split(os.pathsep):
            if self.WINDOWS and entry.startswith('/') and len(entry) >= 3 and entry[1].isalpha() and entry[2] == '/':
                entry = entry[1] + ':' + entry[2:]
            out.append(self._norm_path(entry))
        return out

    def _build_mock_java(self, dest_bin_dirs):
        if self.WINDOWS and POWERSHELL:
            src_cs = r'''using System;
using System.IO;
using System.Text;
public class MockJava {
    static string JsonEsc(string s) {
        if (s == null) return "";
        return s.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "\\r").Replace("\n", "\\n");
    }
    public static int Main(string[] args) {
        foreach (string a in args) {
            if (a == "-version") {
                Console.Error.WriteLine("openjdk version \"17.0.99\"");
                return 0;
            }
        }
        string rdir = "";
        string jtl = "";
        for (int i = 0; i < args.Length; i++) {
            string a = args[i];
            if (a.StartsWith("-JRESULT_DIR=")) rdir = a.Substring("-JRESULT_DIR=".Length);
            else if (a == "-l" && i + 1 < args.Length) jtl = args[i + 1];
        }
        if (rdir != "") {
            Directory.CreateDirectory(rdir);
            if (jtl == "") jtl = Path.Combine(rdir, "result.jtl");
            File.WriteAllText(jtl, "timeStamp,elapsed,label,responseCode,responseMessage,threadName,dataType,success,failureMessage,bytes,sentBytes,grpThreads,allThreads,URL,Latency,IdleTime,Connect\n1700000000000,10,GET /ping,200,OK,TG 1-1,text,true,,100,50,1,1,https://example.test/ping,10,0,5\n", new UTF8Encoding(false));
            var sb = new StringBuilder();
            sb.Append("{");
            sb.Append("\"JMETER_HOME\":\"").Append(JsonEsc(Environment.GetEnvironmentVariable("JMETER_HOME"))).Append("\",");
            sb.Append("\"JAVA_HOME\":\"").Append(JsonEsc(Environment.GetEnvironmentVariable("JAVA_HOME"))).Append("\",");
            sb.Append("\"PATH\":\"").Append(JsonEsc(Environment.GetEnvironmentVariable("PATH"))).Append("\",");
            sb.Append("\"HEAP\":\"").Append(JsonEsc(Environment.GetEnvironmentVariable("HEAP"))).Append("\",");
            sb.Append("\"args\":[");
            for (int i = 0; i < args.Length; i++) {
                if (i > 0) sb.Append(",");
                sb.Append("\"").Append(JsonEsc(args[i])).Append("\"");
            }
            sb.Append("]}");
            File.WriteAllText(Path.Combine(rdir, "mock_env.json"), sb.ToString(), new UTF8Encoding(false));
        }
        return 0;
    }
}'''
            base_exe = dest_bin_dirs[0] / 'java.exe'
            dest_bin_dirs[0].mkdir(parents=True, exist_ok=True)
            ps_script = "$ErrorActionPreference = 'Stop'\n$code = @'\n" + src_cs + "\n'@\nAdd-Type -TypeDefinition $code -OutputAssembly '" + str(base_exe).replace("'", "''") + "' -OutputType ConsoleApplication\n"
            enc = base64.b64encode(ps_script.encode('utf-16-le')).decode('ascii')
            win_ps = shutil.which('powershell.exe') or POWERSHELL
            res = subprocess.run([win_ps, '-NoProfile', '-EncodedCommand', enc],
                                 stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
            self.assertEqual(res.returncode, 0, _decode(res.stdout))
            for d in dest_bin_dirs[1:]:
                d.mkdir(parents=True, exist_ok=True)
                shutil.copy2(base_exe, d / 'java.exe')
        py_java_stub = (
            'import json, os, sys\n'
            'args = sys.argv[1:]\n'
            'if "-version" in args:\n'
            '    sys.stderr.write(\'openjdk version "17.0.99"\\n\')\n'
            '    sys.exit(0)\n'
            'rdir = jtl = ""\n'
            'for i, a in enumerate(args):\n'
            '    if a.startswith("-JRESULT_DIR="): rdir = a.split("=", 1)[1]\n'
            '    elif a == "-l" and i + 1 < len(args): jtl = args[i + 1]\n'
            'if rdir:\n'
            '    os.makedirs(rdir, exist_ok=True)\n'
            '    jtl = jtl or os.path.join(rdir, "result.jtl")\n'
            '    with open(jtl, "w", encoding="utf-8") as f:\n'
            '        f.write("timeStamp,elapsed,label,responseCode,responseMessage,threadName,dataType,success,failureMessage,bytes,sentBytes,grpThreads,allThreads,URL,Latency,IdleTime,Connect\\n1700000000000,10,GET /ping,200,OK,TG 1-1,text,true,,100,50,1,1,https://example.test/ping,10,0,5\\n")\n'
            '    with open(os.path.join(rdir, "mock_env.json"), "w", encoding="utf-8") as f:\n'
            '        json.dump({"JMETER_HOME": os.environ.get("JMETER_HOME", ""), "JAVA_HOME": os.environ.get("JAVA_HOME", ""), "PATH": os.environ.get("PATH", ""), "HEAP": os.environ.get("HEAP", ""), "args": args}, f)\n'
        )
        for d in dest_bin_dirs:
            d.mkdir(parents=True, exist_ok=True)
            sh_java = d / 'java'
            if not sh_java.exists():
                stub_py = d / 'java_stub.py'
                stub_py.write_text(py_java_stub, encoding='utf-8')
                sh_java.write_text('#!/usr/bin/env bash\nexec "%s" -X utf8 "%s" "$@"\n' % (Path(sys.executable).as_posix(), stub_py.as_posix()), encoding='utf-8')
                sh_java.chmod(0o755)

    def _build_mock_jmeter(self, home):
        (home / 'bin').mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(home / 'bin' / 'ApacheJMeter.jar', 'w') as zf:
            zf.writestr('META-INF/MANIFEST.MF', 'Manifest-Version: 1.0\nImplementation-Version: 5.6.3\n')
        (home / 'bin' / 'saveservice.properties').write_text('jmeterTestPlan=org.apache.jmeter.save.converters.TestPlanConverter\n', encoding='utf-8')
        py_stub = (
            'import json, os, sys\n'
            'rdir = jtl = ""\n'
            'args = sys.argv[1:]\n'
            'for i, a in enumerate(args):\n'
            '    if a.startswith("-JRESULT_DIR="): rdir = a.split("=", 1)[1]\n'
            '    elif a == "-l" and i + 1 < len(args): jtl = args[i + 1]\n'
            'if rdir:\n'
            '    os.makedirs(rdir, exist_ok=True)\n'
            '    jtl = jtl or os.path.join(rdir, "result.jtl")\n'
            '    with open(jtl, "w", encoding="utf-8") as f:\n'
            '        f.write("timeStamp,elapsed,label,responseCode,responseMessage,threadName,dataType,success,failureMessage,bytes,sentBytes,grpThreads,allThreads,URL,Latency,IdleTime,Connect\\n1700000000000,10,GET /ping,200,OK,TG 1-1,text,true,,100,50,1,1,https://example.test/ping,10,0,5\\n")\n'
            '    with open(os.path.join(rdir, "mock_env.json"), "w", encoding="utf-8") as f:\n'
            '        json.dump({k: os.environ.get(k, "") for k in ("JMETER_HOME", "JAVA_HOME", "PATH", "HEAP")} | {"args": args} if sys.version_info >= (3, 9) else {"JMETER_HOME": os.environ.get("JMETER_HOME", ""), "JAVA_HOME": os.environ.get("JAVA_HOME", ""), "PATH": os.environ.get("PATH", ""), "HEAP": os.environ.get("HEAP", ""), "args": args}, f)\n'
        )
        (home / 'bin' / 'jm_stub.py').write_text(py_stub, encoding='utf-8')
        sh = home / 'bin' / 'jmeter'
        sh.write_bytes(('#!/usr/bin/env bash\nexec "%s" -X utf8 "%s" "$@"\n' % (Path(sys.executable).as_posix(), (home / 'bin' / 'jm_stub.py').as_posix())).encode('utf-8'))
        sh.chmod(0o755)
        (home / 'bin' / 'jmeter.bat').write_bytes(('@echo off\r\n"%s" -X utf8 "%s" %%*\r\nexit /b %%ERRORLEVEL%%\r\n' % (sys.executable, home / 'bin' / 'jm_stub.py')).encode('ascii'))
        return home

    def _write_settings_xlsx(self, path, values):
        rows = [['設定キー', '設定項目', '設定値']] + [[k, k, v] for k, v in values]
        write_xlsx(path, [(core.TPL['settings_sheet'], rows)])

    def test_checked_in_api_definition_xlsx_and_base64_include_env_settings(self):
        xlsx = ROOT / 'input' / 'api_definition.xlsx'
        sheets = core.xlsx_read(str(xlsx))
        sname, srows = core._find_sheet(sheets, [core.TPL['settings_sheet'], 'settings'])
        self.assertIsNotNone(srows)
        tbl = core.load_settings_table(srows, 'api_definition.xlsx')
        for k in ('jmeter_home', 'java_home', 'path', 'heap'):
            self.assertIn(k, tbl)
            self.assertEqual(tbl[k], '')

        csv_raw = core.load_settings_table(
            [(i + 1, r) for i, r in enumerate(core.parse_csv(core.read_text(str(ROOT / 'input' / 'api_definition_settings.csv'))[0], ',', 'settings.csv'))],
            'settings.csv')
        for k in ('jmeter_home', 'java_home', 'path', 'heap'):
            self.assertIn(k, csv_raw)
            self.assertEqual(csv_raw[k], '')

        for x_path, b_path in ((xlsx, ROOT / 'input' / 'api_definition_base64.txt'),
                               (ROOT / 'docs' / 'JMeter_Usage_Guide.xlsx', ROOT / 'docs' / 'JMeter_Usage_Guide_base64.txt')):
            bdata = b_path.read_bytes()
            self.assertTrue(bdata.endswith(b'\n'))
            self.assertNotIn(b'\r', bdata)
            self.assertEqual(bdata.count(b'\n'), 1)
            self.assertEqual(base64.b64decode(bdata.strip()), x_path.read_bytes())

        guide = (ROOT / 'docs' / 'JMeter_Usage_Guide.md').read_text(encoding='utf-8')
        for token in ('jmeter_home', 'java_home', 'Path（追加するパス）', 'HEAP', 'ENV_PATH'):
            self.assertIn(token, guide)

    def test_checked_in_xlsx_match_their_base64_and_open_cleanly(self):
        # docs/・input/・output/ の xlsx は壊れていない zip で、同じフォルダの「xlsx名_base64.txt」と同じ内容
        xs = sorted(list((ROOT / 'docs').glob('*.xlsx')) + list((ROOT / 'input').rglob('*.xlsx')) + list((ROOT / 'output').rglob('*.xlsx')))
        pairs = 0
        for x in xs:
            with zipfile.ZipFile(str(x)) as z:
                self.assertIsNone(z.testzip(), x.name)
            b = x.with_name(x.stem + '_base64.txt')
            if b.exists():
                self.assertEqual(base64.b64decode(b.read_bytes().strip()), x.read_bytes(), b.name)
                pairs += 1
        self.assertGreaterEqual(pairs, 8)
        # 手で保守している性能試験の利用ガイド（openpyxl で編集）: 「=」で始まる文字列（コンソールの表示例の区切りの行など）を
        # 数式として保存すると、Excel で開けないファイルになる。数式のセルが無く、perf_manual 構成の説明（13.8）があること
        guide = ROOT / 'docs' / 'JMeter_Perf_Usage_Guide.xlsx'
        texts = set()
        with zipfile.ZipFile(str(guide)) as z:
            sheets = [n for n in z.namelist() if n.startswith('xl/worksheets/sheet')]
            self.assertTrue(sheets)
            for name in sheets:
                root = ET.fromstring(z.read(name))
                ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
                self.assertEqual([c.get('r') for c in root.iter(ns + 'c') if c.find(ns + 'f') is not None], [], name)
                texts.update(t.text for t in root.iter(ns + 't') if t.text)
        self.assertIn('13.8 定常稼働への移行を人が判断する（perf_manual 構成）', texts)
        self.assertIn('=' * 100, texts)                    # 区切りの行は文字列として保存
        md = (ROOT / 'docs' / 'JMeter_Perf_Usage_Guide.md').read_text(encoding='utf-8')
        self.assertIn('### 13.8 定常稼働への移行を人が判断する（perf_manual 構成）', md)
        for token in ('STARTUP_WAIT_SEC', 'READY_COUNT', 'READY_ERROR_PCT', core.PERF_MANUAL['names']['ctrl_script'], core.PERF_MANUAL['names']['monitor_script']):
            self.assertIn(token, md)
        # 定常期間の推移（[監視] の定期の表示に加える、API 別の Active スレッド数・動作中の API の数の推移）の説明と表示例が md と xlsx の両方にあること
        for row in ('  --- 定常期間の推移（30 秒ごとの直近 6 回。左が古く、右端が今回 ／ Active = スレッドグループの動作中のスレッド数（summary の行の Active: と同じ数え方）／ …） ---',
                    '  動作中の API    10   10   10   10   10   10   （送信する API 10 件）'):
            self.assertIn(row, texts)
            self.assertIn('\n' + row + '\n', md)
        self.assertEqual(sum(1 for t in texts if t == '定常期間の推移'), 1)          # 13.2 と 13.8 の表の項目（同じ文字列は 1 つにまとめて数える）
        self.assertEqual(md.count('| 定常期間の推移 |'), 2)
        # 内部プロパティ（7.9）: perf_manual で試験を途中で終えたときに区間を締めた時刻（T01 が最後の区間に数える範囲）
        self.assertIn('PERF_SCHED_CUT', texts)
        self.assertIn('| `PERF_SCHED_CUT` | ', md)

    def test_resolve_settings_and_perf_env_properties_env_vars(self):
        with quiet():
            cfg_empty = core.resolve_settings({})
        for k in ('jmeter_home', 'java_home', 'path', 'heap'):
            self.assertEqual(cfg_empty[k], '')
        env_empty = core.perf_env_text({'PLAN': 'p', 'VERSION': '1', 'JMX': 'a.jmx', 'STEM': 'a'}, [], cfg_empty, [])
        for key in ('JMETER_HOME', 'JAVA_HOME', 'ENV_PATH', 'HEAP'):
            self.assertIn('#%s=' % key, env_empty)

        for bad_heap in ('not_valid_heap', '-', '-  '):
            del core.WARNINGS[:]
            with quiet():
                cfg_bad = core.resolve_settings({'heap': bad_heap, 'jmeter_home': '"C:\\jm"'})
            self.assertEqual(cfg_bad['heap'], '', bad_heap)
            self.assertEqual(cfg_bad['jmeter_home'], 'C:\\jm')
            self.assertTrue(any('heap' in w for w in core.WARNINGS), bad_heap)

        with quiet():
            cfg_set = core.resolve_settings({
                'jmeter_home': 'C:\\tools\\apache-jmeter-5.6.3',
                'java_home': '"C:\\Program Files\\Java\\jdk-17"',
                'path': 'C:\\tools\\bin1;C:\\tools\\bin2',
                'heap': '-Xms4g -Xmx4g -XX:MaxMetaspaceSize=512m',
            })
        env_set = core.perf_env_text({'PLAN': 'p', 'VERSION': '1', 'JMX': 'a.jmx', 'STEM': 'a'}, [], cfg_set, [])
        self.assertIn('JMETER_HOME=C:\\\\tools\\\\apache-jmeter-5.6.3', env_set)
        self.assertIn('JAVA_HOME=C:\\\\Program Files\\\\Java\\\\jdk-17', env_set)
        self.assertIn('ENV_PATH=C:\\\\tools\\\\bin1;C:\\\\tools\\\\bin2', env_set)
        self.assertIn('HEAP=-Xms4g -Xmx4g -XX:MaxMetaspaceSize=512m', env_set)

    def _run_tool_cases(self, mode):
        with workdir() as td:
            jm_cfg = self._build_mock_jmeter(td / 'jm_cfg')
            jm_cli = self._build_mock_jmeter(td / 'jm_cli')
            jdk_env = td / 'jdk_env'
            jdk_cfg = td / 'jdk_cfg'
            self._build_mock_java([jdk_env / 'bin', jdk_cfg / 'bin'])
            extra_a = td / 'tools_a'
            extra_b = td / 'tools_b'
            extra_a.mkdir()
            extra_b.mkdir()

            ws = td / 'ws'
            (ws / 'input').mkdir(parents=True)
            jmx_path = ws / 'api.jmx'
            jmx_path.write_text('<?xml version="1.0" encoding="UTF-8"?>\n<jmeterTestPlan version="1.2" properties="5.0" jmeter="5.6.3"><hashTree><TestPlan testname="T"/></hashTree></jmeterTestPlan>\n', encoding='utf-8')
            self._write_settings_xlsx(ws / 'input' / 'api_definition.xlsx', [
                ('jmeter_home', str(jm_cfg)),
                ('java_home', str(jdk_cfg)),
                ('path', str(extra_a) + ';' + str(extra_b)),
                ('heap', '2g'),
            ])

            def invoke(tool_args, env_ovr=None, out_name='res'):
                e = dict(os.environ)
                for k in ('JMETER_HOME', 'JAVA_HOME', 'HEAP'):
                    e.pop(k, None)
                if env_ovr:
                    e.update(env_ovr)
                out_dir = ws / out_name
                if mode == 'ps1':
                    cmd = [POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
                           str(ROOT / 'jmeter_api_tool.ps1'), 'run', '-Jmx', str(jmx_path), '-OutDir', str(out_dir)] + tool_args
                else:
                    cmd = [BASH, str(ROOT / 'jmeter_api_tool.sh'), 'run', '-t', str(jmx_path), '-o', str(out_dir)] + tool_args
                return subprocess.run(cmd, cwd=str(ws), env=e, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)

            # 1. 既定の input/api_definition.xlsx（設定シート）から 4 つの環境変数をすべて適用
            res = invoke([], env_ovr={'JAVA_HOME': str(jdk_env)}, out_name='r1')
            self.assertEqual(res.returncode, 0, _decode(res.stdout))
            env1 = json.loads(next((ws / 'r1').glob('*/mock_env.json')).read_text(encoding='utf-8'))
            self.assertEqual(self._norm_path(env1['JMETER_HOME']), self._norm_path(jm_cfg))
            self.assertEqual(self._norm_path(env1['JAVA_HOME']), self._norm_path(jdk_cfg))
            self.assertEqual(env1['HEAP'], '-Xms2g -Xmx2g -XX:MaxMetaspaceSize=256m')
            p1 = self._split_path(env1['PATH'])
            self.assertIn(self._norm_path(extra_a), p1)
            self.assertIn(self._norm_path(extra_b), p1)
            self.assertLess(p1.index(self._norm_path(extra_a)), p1.index(self._norm_path(extra_b)))
            self.assertIn(self._norm_path(jdk_cfg / 'bin'), p1)
            if mode == 'ps1':
                self.assertIn('-Xms2g', env1['args'])
                self.assertIn('-Xmx2g', env1['args'])

            # 2. -s / -SettingsFile 指定で JAVA_HOME 未設定時は既存環境の JAVA_HOME を保持し、完全な HEAP 引数も使用
            custom_xlsx = td / 'custom.xlsx'
            self._write_settings_xlsx(custom_xlsx, [
                ('jmeter_home', str(jm_cfg)),
                ('java_home', ''),
                ('path', ''),
                ('heap', '-Xms3g -Xmx3g -XX:MaxMetaspaceSize=512m'),
            ])
            sflag = '-SettingsFile' if mode == 'ps1' else '-s'
            res2 = invoke([sflag, str(custom_xlsx)], env_ovr={'JAVA_HOME': str(jdk_env)}, out_name='r2')
            self.assertEqual(res2.returncode, 0, _decode(res2.stdout))
            env2 = json.loads(next((ws / 'r2').glob('*/mock_env.json')).read_text(encoding='utf-8'))
            self.assertEqual(self._norm_path(env2['JAVA_HOME']), self._norm_path(jdk_env))
            self.assertEqual(env2['HEAP'], '-Xms3g -Xmx3g -XX:MaxMetaspaceSize=512m')
            if mode == 'ps1':
                self.assertIn('-Xms3g', env2['args'])
                self.assertIn('-XX:MaxMetaspaceSize=512m', env2['args'])

            # 3. CLI 引数（--jmeter-home / -JMeterHome と --heap / -Heap）は設定ファイルより優先（サイズ形式・JVM 引数形式の両方）
            custom_csv = td / 'custom_settings.csv'
            write_csv(custom_csv, [['設定キー', '設定値'], ['jmeter_home', str(jm_cfg)], ['java_home', ''], ['heap', '2g']])
            jhflag = '-JMeterHome' if mode == 'ps1' else '--jmeter-home'
            hpflag = '-Heap' if mode == 'ps1' else '--heap'
            res3 = invoke([sflag, str(custom_csv), jhflag, str(jm_cli), hpflag, '512m'],
                          env_ovr={'JAVA_HOME': str(jdk_env)}, out_name='r3')
            self.assertEqual(res3.returncode, 0, _decode(res3.stdout))
            env3 = json.loads(next((ws / 'r3').glob('*/mock_env.json')).read_text(encoding='utf-8'))
            self.assertEqual(self._norm_path(env3['JMETER_HOME']), self._norm_path(jm_cli))
            self.assertEqual(env3['HEAP'], '-Xms512m -Xmx512m -XX:MaxMetaspaceSize=256m')

            heap_jvm = '-Xms1g -Xmx1g -XX:MaxMetaspaceSize=512m'
            hp_jvm_args = [hpflag + ':' + heap_jvm] if mode == 'ps1' else [hpflag, heap_jvm]
            res3b = invoke([sflag, str(custom_csv), jhflag, str(jm_cli)] + hp_jvm_args,
                           env_ovr={'JAVA_HOME': str(jdk_env)}, out_name='r3b')
            self.assertEqual(res3b.returncode, 0, _decode(res3b.stdout))
            env3b = json.loads(next((ws / 'r3b').glob('*/mock_env.json')).read_text(encoding='utf-8'))
            self.assertEqual(env3b['HEAP'], heap_jvm)
            if mode == 'ps1':
                self.assertIn('-Xms1g', env3b['args'])
                self.assertIn('-XX:MaxMetaspaceSize=512m', env3b['args'])

            # 3c. 設定キーの大文字・小文字混在と env_path の別名も読み込める
            mixed_csv = td / 'mixed_case_settings.csv'
            write_csv(mixed_csv, [
                ['設定キー', '設定値'],
                ['JMeter_Home', str(jm_cfg)],
                ['Java_Home', str(jdk_cfg)],
                ['env_path', str(extra_b)],
                ['Heap', '768m'],
            ])
            res3c = invoke([sflag, str(mixed_csv)], env_ovr={'JAVA_HOME': str(jdk_env)}, out_name='r3c')
            self.assertEqual(res3c.returncode, 0, _decode(res3c.stdout))
            env3c = json.loads(next((ws / 'r3c').glob('*/mock_env.json')).read_text(encoding='utf-8'))
            self.assertEqual(self._norm_path(env3c['JMETER_HOME']), self._norm_path(jm_cfg))
            self.assertEqual(self._norm_path(env3c['JAVA_HOME']), self._norm_path(jdk_cfg))
            self.assertEqual(env3c['HEAP'], '-Xms768m -Xmx768m -XX:MaxMetaspaceSize=256m')
            self.assertIn(self._norm_path(extra_b), self._split_path(env3c['PATH']))

            # 3d. 空白のみの環境変数 HEAP は未設定として扱う
            empty_heap_csv = td / 'empty_heap.csv'
            write_csv(empty_heap_csv, [['設定キー', '設定値'], ['jmeter_home', str(jm_cfg)]])
            res3d = invoke([sflag, str(empty_heap_csv)], env_ovr={'JAVA_HOME': str(jdk_env), 'HEAP': '   '}, out_name='r3d')
            self.assertEqual(res3d.returncode, 0, _decode(res3d.stdout))

            # 4. 異常系（存在しない JAVA_HOME / 存在しない JMETER_HOME / 不正な heap・単独ハイフン）は失敗し空の結果フォルダを作らない
            bad_jh = td / 'bad_jh.csv'
            write_csv(bad_jh, [['設定キー', '設定値'], ['jmeter_home', str(jm_cfg)], ['java_home', str(td / 'no_jdk')]])
            res4 = invoke([sflag, str(bad_jh)], out_name='r_bad_jh')
            self.assertNotEqual(res4.returncode, 0)
            self.assertIn('JAVA_HOME に java が見つかりません', _decode(res4.stdout))

            bad_jm = td / 'bad_jm.csv'
            write_csv(bad_jm, [['設定キー', '設定値'], ['jmeter_home', str(td / 'no_jmeter')]])
            res5 = invoke([sflag, str(bad_jm)], env_ovr={'JAVA_HOME': str(jdk_env)}, out_name='r_bad_jm')
            self.assertNotEqual(res5.returncode, 0)
            self.assertIn('指定されたフォルダに JMeter がありません', _decode(res5.stdout))

            for bad_val, tag in (('badheap', 'r_bad_hp'), ('-', 'r_dash_hp')):
                bad_hp = td / ('%s.csv' % tag)
                write_csv(bad_hp, [['設定キー', '設定値'], ['jmeter_home', str(jm_cfg)], ['heap', bad_val]])
                res6 = invoke([sflag, str(bad_hp)], env_ovr={'JAVA_HOME': str(jdk_env)}, out_name=tag)
                self.assertNotEqual(res6.returncode, 0, bad_val)
                self.assertIn('heap の形式が不正です', _decode(res6.stdout))
                self.assertFalse((ws / tag).exists())

            hp_dash_args = [hpflag + ':-'] if mode == 'ps1' else [hpflag, '-']
            res7 = invoke([sflag, str(empty_heap_csv)] + hp_dash_args, env_ovr={'JAVA_HOME': str(jdk_env)}, out_name='r_cli_dash')
            self.assertNotEqual(res7.returncode, 0)
            self.assertIn('または JVM 引数', _decode(res7.stdout))
            self.assertFalse((ws / 'r_cli_dash').exists())

            res8 = invoke([sflag, str(empty_heap_csv)], env_ovr={'JAVA_HOME': str(jdk_env), 'HEAP': '-'}, out_name='r_env_dash')
            self.assertNotEqual(res8.returncode, 0)
            self.assertIn('環境変数 HEAP の形式が不正です', _decode(res8.stdout))
            self.assertFalse((ws / 'r_env_dash').exists())

    @unittest.skipUnless(POWERSHELL, 'PowerShell がありません')
    def test_run_command_applies_env_settings_ps1_and_restores_caller_env(self):
        self._run_tool_cases('ps1')
        with workdir() as td:
            jm_cfg = self._build_mock_jmeter(td / 'jm_cfg')
            jdk_cfg = td / 'jdk_cfg'
            self._build_mock_java([jdk_cfg / 'bin'])
            jmx = td / 'api.jmx'
            jmx.write_text('<?xml version="1.0" encoding="UTF-8"?>\n<jmeterTestPlan version="1.2" properties="5.0" jmeter="5.6.3"><hashTree><TestPlan testname="T"/></hashTree></jmeterTestPlan>\n', encoding='utf-8')
            s_csv = td / 's.csv'
            write_csv(s_csv, [['設定キー', '設定値'], ['jmeter_home', str(jm_cfg)], ['java_home', str(jdk_cfg)], ['path', str(td)], ['heap', '2g']])
            ps_cmd = (
                "$env:JMETER_HOME = 'C:\\orig_jm'; $env:JAVA_HOME = 'C:\\orig_jdk'; $env:HEAP = '-Xms512m -Xmx512m'; "
                "$origPath = $env:PATH; & '{t}' run -Jmx '{x}' -SettingsFile '{s}' -OutDir '{o}' | Out-Null; $rc = $LASTEXITCODE; "
                "Write-Output ('RC=' + $rc); Write-Output ('JM=' + $env:JMETER_HOME); "
                "Write-Output ('JH=' + $env:JAVA_HOME); Write-Output ('HP=' + $env:HEAP); "
                "Write-Output ('PEQ=' + ($env:PATH -ceq $origPath))"
            ).format(t=str(ROOT / 'jmeter_api_tool.ps1').replace("'", "''"), x=str(jmx).replace("'", "''"),
                     s=str(s_csv).replace("'", "''"), o=str(td / 'res').replace("'", "''"))
            res = subprocess.run([POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', ps_cmd],
                                 cwd=str(td), stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
            out = _decode(res.stdout)
            self.assertEqual(res.returncode, 0, out)
            self.assertIn('RC=0', out)
            self.assertIn('JM=C:\\orig_jm', out)
            self.assertIn('JH=C:\\orig_jdk', out)
            self.assertIn('HP=-Xms512m -Xmx512m', out)
            self.assertIn('PEQ=True', out)

    @unittest.skipUnless(BASH, 'bash（Git Bash）がありません')
    def test_run_command_applies_env_settings_sh(self):
        self._run_tool_cases('sh')

    @unittest.skipUnless(BASH, 'bash（Git Bash）がありません')
    def test_sh_run_no_python_fallback_multiline_csv_and_nonexec_java(self):
        with workdir() as td:
            jm_cfg = self._build_mock_jmeter(td / 'jm_cfg')
            jdk_cfg = td / 'jdk_cfg'
            self._build_mock_java([jdk_cfg / 'bin'])
            extra_a = td / 'tools_a'
            extra_b = td / 'tools_b'
            extra_a.mkdir()
            extra_b.mkdir()
            ws = td / 'ws'
            (ws / 'input').mkdir(parents=True)
            jmx = ws / 'api.jmx'
            jmx.write_text('<?xml version="1.0" encoding="UTF-8"?>\n<jmeterTestPlan version="1.2" properties="5.0" jmeter="5.6.3"><hashTree><TestPlan testname="T"/></hashTree></jmeterTestPlan>\n', encoding='utf-8')

            # 1. python3 が無い環境を模擬したコピーで、既定 xlsx のスキップ警告 → CSV フォールバック（改行入り引用符 path 含む）と -s foo.xlsx エラーを検証
            sh_src = (ROOT / 'jmeter_api_tool.sh').read_text(encoding='utf-8')
            self.assertIn('find_python() {', sh_src)
            sh_nopy = td / 'jmeter_api_tool_nopy.sh'
            sh_nopy.write_text(sh_src.replace('find_python() {', 'find_python() { return 1; }\n_orig_find_python() {', 1), encoding='utf-8')

            # 既定の input/api_definition.xlsx と複数行引用符 path を含む input/api_definition_settings.csv を配置
            self._write_settings_xlsx(ws / 'input' / 'api_definition.xlsx', [('jmeter_home', str(jm_cfg))])
            ml_csv = ws / 'input' / 'api_definition_settings.csv'
            ml_csv.write_bytes(
                ('\ufeff設定キー,設定値\r\n'
                 'JMeter_Home,"%s"\r\n'
                 'Java_Home,"%s"\r\n'
                 'ENV_PATH,"%s\r\n%s"\r\n'
                 'Heap,1536m\r\n' % (str(jm_cfg), str(jdk_cfg), str(extra_a), str(extra_b))).encode('utf-8')
            )
            e = dict(os.environ)
            for k in ('JMETER_HOME', 'JAVA_HOME', 'HEAP'):
                e.pop(k, None)
            res_fb = subprocess.run([BASH, str(sh_nopy), 'run', '-t', str(jmx), '-o', str(ws / 'r_fb')],
                                    cwd=str(ws), env=e, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
            out_fb = _decode(res_fb.stdout)
            self.assertEqual(res_fb.returncode, 0, out_fb)
            self.assertIn('python3 が見つからないため', out_fb)
            self.assertIn('api_definition_settings.csv を読み込みます', out_fb)
            env_fb = json.loads(next((ws / 'r_fb').glob('*/mock_env.json')).read_text(encoding='utf-8'))
            self.assertEqual(self._norm_path(env_fb['JMETER_HOME']), self._norm_path(jm_cfg))
            self.assertEqual(self._norm_path(env_fb['JAVA_HOME']), self._norm_path(jdk_cfg))
            self.assertEqual(env_fb['HEAP'], '-Xms1536m -Xmx1536m -XX:MaxMetaspaceSize=256m')
            p_fb = self._split_path(env_fb['PATH'])
            self.assertIn(self._norm_path(extra_a), p_fb)
            self.assertIn(self._norm_path(extra_b), p_fb)
            self.assertLess(p_fb.index(self._norm_path(extra_a)), p_fb.index(self._norm_path(extra_b)))

            # CSV が無い場合は既存環境変数へフォールバック（警告付きで成功）
            ml_csv.unlink()
            e_env = dict(e, JMETER_HOME=str(jm_cfg), JAVA_HOME=str(jdk_cfg))
            res_env = subprocess.run([BASH, str(sh_nopy), 'run', '-t', str(jmx), '-o', str(ws / 'r_env')],
                                     cwd=str(ws), env=e_env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
            out_env = _decode(res_env.stdout)
            self.assertEqual(res_env.returncode, 0, out_env)
            self.assertIn('既存環境の環境変数を使用します', out_env)

            # 明示的に -s で .xlsx を指定した場合は python3 必須エラー
            res_x = subprocess.run([BASH, str(sh_nopy), 'run', '-t', str(jmx), '-s', str(ws / 'input' / 'api_definition.xlsx'), '-o', str(ws / 'r_x')],
                                   cwd=str(ws), env=e_env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
            self.assertNotEqual(res_x.returncode, 0)
            self.assertIn('python3（3.6 以上）が必要です', _decode(res_x.stdout))

            # 2. POSIX で bin/java に実行権限が無い JAVA_HOME はエラー終了し結果フォルダを作らない
            if not self.WINDOWS:
                nonexec_jdk = td / 'nonexec_jdk'
                (nonexec_jdk / 'bin').mkdir(parents=True)
                nx_java = nonexec_jdk / 'bin' / 'java'
                nx_java.write_text('#!/usr/bin/env bash\nexit 0\n', encoding='utf-8')
                nx_java.chmod(0o644)
                nx_csv = td / 'nx.csv'
                write_csv(nx_csv, [['設定キー', '設定値'], ['jmeter_home', str(jm_cfg)], ['java_home', str(nonexec_jdk)]])
                res_nx = subprocess.run([BASH, str(ROOT / 'jmeter_api_tool.sh'), 'run', '-t', str(jmx), '-s', str(nx_csv), '-o', str(ws / 'r_nx')],
                                        cwd=str(ws), env=e, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
                self.assertNotEqual(res_nx.returncode, 0)
                self.assertIn('bin/java に実行権限がありません', _decode(res_nx.stdout))
                self.assertFalse((ws / 'r_nx').exists())

    @unittest.skipUnless(BASH, 'bash（Git Bash）がありません')
    def test_sh_check_data_heap_validation_and_offline_isolation(self):
        with workdir() as td:
            # 1 API + 1 データファイルを持つ最小 JMX を生成
            write_csv(td / 'api.csv', [
                ['No', 'API名', 'メソッド', 'URL', 'ヘッダ', 'ボディ形式', 'リクエストボディ', '期待ステータス'],
                ['1', 'ping', 'POST', 'http://127.0.0.1:8080/ping', 'User-ID: A0001', 'json', '{"id":"${API01_id}"}', '200'],
            ])
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF']])
            write_csv(td / 'api_headers.csv', [['No', 'ヘッダ名', 'データファイル'], ['1', 'User-ID', '']])
            write_csv(td / 'api_patterns.csv', [['No', '送信量比率(%)', 'データファイル', 'ヘッダデータファイル'], ['1', '100', 'data/p1.csv', 'data/p1.csv']])
            proj = td / 'proj'
            proj.mkdir()
            rc, log = cli('python', 'generate', '-i', td / 'api.csv', '-s', td / 'api_settings.csv', '-o', proj)
            self.assertEqual(rc, 0, log)
            write_csv(proj / 'data' / 'p1.csv', [['User-ID', 'API01_id'], ['A0001', '1'], ['A0002', '2']], bom=False)
            jmx = proj / 'api_test.jmx'

            # トレースと環境変数を記録するモック JMeter / Java（実 JMeter 不要）
            jm_mock = td / 'jm_mock'
            (jm_mock / 'bin').mkdir(parents=True)
            with zipfile.ZipFile(jm_mock / 'bin' / 'ApacheJMeter.jar', 'w') as zf:
                zf.writestr('META-INF/MANIFEST.MF', 'Manifest-Version: 1.0\nImplementation-Version: 5.6.3\n')
            (jm_mock / 'bin' / 'saveservice.properties').write_text('jmeterTestPlan=org.apache.jmeter.save.converters.TestPlanConverter\n', encoding='utf-8')
            jm_stub = (
                'import json, os, sys\n'
                'rdir = trace = jtl = ""\n'
                'args = sys.argv[1:]\n'
                'for i, a in enumerate(args):\n'
                '    if a.startswith("-JRESULT_DIR="): rdir = a.split("=", 1)[1]\n'
                '    elif a.startswith("-JDATA_CHECK_TRACE="): trace = a.split("=", 1)[1]\n'
                '    elif a == "-l" and i + 1 < len(args): jtl = args[i + 1]\n'
                'if rdir:\n'
                '    os.makedirs(rdir, exist_ok=True)\n'
                '    if trace:\n'
                '        with open(trace, "w", encoding="utf-8") as f:\n'
                '            f.write("1700000000001\\tAPI01\\tAPI01_ping\\ttrue\\t200\\tOK\\t\\t0\\t1000\\tdata/p1.csv\\t1\\tdata/p1.csv\\t1\\t\\t0\\n")\n'
                '    if jtl:\n'
                '        with open(jtl, "w", encoding="utf-8") as f:\n'
                '            f.write("timeStamp,elapsed,label,responseCode,responseMessage,threadName,dataType,success,failureMessage\\n1700000000001,5,API01_ping,200,OK,TG 1-1,text,true,\\n")\n'
                '    with open(os.path.join(rdir, "mock_env.json"), "w", encoding="utf-8") as f:\n'
                '        json.dump({"HEAP_SET": ("HEAP" in os.environ), "HEAP": os.environ.get("HEAP", "")}, f)\n'
            )
            (jm_mock / 'bin' / 'jm_stub.py').write_text(jm_stub, encoding='utf-8')
            jm_sh = jm_mock / 'bin' / 'jmeter'
            jm_sh.write_bytes(('#!/usr/bin/env bash\nexec "%s" -X utf8 "%s" "$@"\n' % (Path(sys.executable).as_posix(), (jm_mock / 'bin' / 'jm_stub.py').as_posix())).encode('utf-8'))
            jm_sh.chmod(0o755)
            jdk_mock = td / 'jdk_mock'
            self._build_mock_java([jdk_mock / 'bin'])

            base_env = dict(os.environ)
            for k in ('JMETER_HOME', 'JAVA_HOME', 'HEAP'):
                base_env.pop(k, None)
            base_env['JAVA_HOME'] = str(jdk_mock)
            empty_cfg = td / 'empty_cfg.csv'
            write_csv(empty_cfg, [['設定キー', '設定値'], ['jmeter_home', str(jm_mock)]])

            def run_cd(args, env_ovr=None):
                e = dict(base_env)
                if env_ovr:
                    e.update(env_ovr)
                return subprocess.run([BASH, str(ROOT / 'jmeter_api_tool.sh'), 'check-data', '-t', str(jmx)] + args,
                                      cwd=str(td), env=e, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)

            # 1. 不正な設定ファイル heap（非サイズ/非JVM引数・単独ハイフン・改行混入）は JMeter 起動前に終了コード 1
            for bad_val, tag in (('abc', 'cfg_abc'), ('-', 'cfg_dash'), ('-Xms1g\n-Xmx1g', 'cfg_nl')):
                with self.subTest(case=tag):
                    cfg = td / ('%s.csv' % tag)
                    write_csv(cfg, [['設定キー', '設定値'], ['jmeter_home', str(td / 'no_jm')], ['heap', bad_val]])
                    out_dir = td / ('out_' + tag)
                    res = run_cd(['-s', str(cfg), '-o', str(out_dir)])
                    out = _decode(res.stdout)
                    self.assertEqual(res.returncode, 1, out)
                    self.assertIn('heap の形式が不正です', out)
                    self.assertFalse(out_dir.exists())

            # 2. 不正な環境変数 HEAP（abc / - / 改行混入）も JMeter 起動前に終了コード 1
            for bad_val, tag in (('abc', 'env_abc'), ('-', 'env_dash'), ('-Xms1g\n-Xmx1g', 'env_nl')):
                with self.subTest(case=tag):
                    out_dir = td / ('out_' + tag)
                    res = run_cd(['-s', str(empty_cfg), '--jmeter-home', str(td / 'no_jm'), '-o', str(out_dir)],
                                 env_ovr={'HEAP': bad_val})
                    out = _decode(res.stdout)
                    self.assertEqual(res.returncode, 1, out)
                    self.assertIn('環境変数 HEAP の形式が不正です', out)
                    self.assertFalse(out_dir.exists())

            # 3. 正当な値（設定 2g・環境変数 -Xms1g -Xmx1g・未指定時は HEAP を export しない）は通ること
            cfg_2g = td / 'cfg_2g.csv'
            write_csv(cfg_2g, [['設定キー', '設定値'], ['jmeter_home', str(jm_mock)], ['heap', '2g']])
            for tag, extra_args, env_ovr, exp_set, exp_heap in (
                ('cfg_2g', ['-s', str(cfg_2g)], {}, True, '-Xms2g -Xmx2g -XX:MaxMetaspaceSize=256m'),
                ('env_jvm', ['-s', str(empty_cfg)], {'HEAP': '-Xms1g -Xmx1g'}, True, '-Xms1g -Xmx1g'),
                ('unset', ['-s', str(empty_cfg)], {}, False, ''),
            ):
                with self.subTest(case=tag):
                    out_dir = td / ('ok_' + tag)
                    res = run_cd(extra_args + ['-o', str(out_dir)], env_ovr=env_ovr)
                    out = _decode(res.stdout)
                    self.assertEqual(res.returncode, 0, out)
                    me = json.loads(next(out_dir.glob('*/mock_env.json')).read_text(encoding='utf-8'))
                    self.assertEqual(me['HEAP_SET'], exp_set, me)
                    self.assertEqual(me['HEAP'], exp_heap, me)

            # 4. オフライン解析（--result-dir）は不正な HEAP や存在しない JMETER_HOME でも起動準備を通らず成功すること
            trace = td / 'offline_trace.tsv'
            trace.write_text('1700000000001\tAPI01\tAPI01_ping\ttrue\t200\tOK\t\t0\t1000\tdata/p1.csv\t1\tdata/p1.csv\t1\t\t0\n', encoding='utf-8')
            off_xlsx = td / 'offline.xlsx'
            res_off = run_cd(['--result-dir', str(trace), '-o', str(off_xlsx)],
                             env_ovr={'HEAP': 'invalid_heap', 'JMETER_HOME': str(td / 'no_jm')})
            self.assertEqual(res_off.returncode, 0, _decode(res_off.stdout))
            self.assertTrue(off_xlsx.is_file())

    @unittest.skipUnless(POWERSHELL, 'PowerShell がありません')
    def test_ps1_check_data_heap_validation_and_env_restore(self):
        with workdir() as td:
            jmx = td / 'api.jmx'
            jmx.write_text('<?xml version="1.0" encoding="UTF-8"?>\n<jmeterTestPlan version="1.2" properties="5.0" jmeter="5.6.3"><hashTree><TestPlan testname="T"/></hashTree></jmeterTestPlan>\n', encoding='utf-8')
            bad_cfg = td / 'bad_cfg.csv'
            write_csv(bad_cfg, [['設定キー', '設定値'], ['jmeter_home', str(td / 'no_jm')], ['heap', 'abc']])
            empty_cfg = td / 'empty_cfg.csv'
            write_csv(empty_cfg, [['設定キー', '設定値'], ['jmeter_home', str(td / 'no_jm')]])
            ps_cmd = (
                "$env:JMETER_HOME = 'C:\\orig_jm'; $env:JAVA_HOME = 'C:\\orig_jdk'; $env:HEAP = '-Xms512m -Xmx512m'; "
                "$origPath = $env:PATH; "
                "& '{t}' check-data -Jmx '{x}' -SettingsFile '{b}' -OutDir '{o1}'; $rc1 = $LASTEXITCODE; "
                "$env:HEAP = 'bad_env_heap'; "
                "& '{t}' check-data -Jmx '{x}' -SettingsFile '{e}' -OutDir '{o2}'; $rc2 = $LASTEXITCODE; "
                "Write-Output ('RC1=' + $rc1); Write-Output ('RC2=' + $rc2); "
                "Write-Output ('JM=' + $env:JMETER_HOME); Write-Output ('HP=' + $env:HEAP); "
                "Write-Output ('PEQ=' + ($env:PATH -ceq $origPath))"
            ).format(t=str(ROOT / 'jmeter_api_tool.ps1').replace("'", "''"), x=str(jmx).replace("'", "''"),
                     b=str(bad_cfg).replace("'", "''"), e=str(empty_cfg).replace("'", "''"),
                     o1=str(td / 'o1').replace("'", "''"), o2=str(td / 'o2').replace("'", "''"))
            res = subprocess.run([POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', ps_cmd],
                                 cwd=str(td), stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
            out = _decode(res.stdout)
            self.assertEqual(res.returncode, 0, out)
            self.assertIn('RC1=1', out)
            self.assertIn('RC2=1', out)
            self.assertIn('heap の形式が不正です', out)
            self.assertIn('環境変数 HEAP の形式が不正です', out)
            self.assertIn('JM=C:\\orig_jm', out)
            self.assertIn('HP=bad_env_heap', out)
            self.assertIn('PEQ=True', out)
            self.assertFalse((td / 'o1').exists())
            self.assertFalse((td / 'o2').exists())

    @unittest.skipUnless(BASH, 'bash（Git Bash）がありません')
    def test_sh_run_no_python_jtl_fallback_quoted_csv(self):
        with workdir() as td:
            jdk_cfg = td / 'jdk_cfg'
            self._build_mock_java([jdk_cfg / 'bin'])
            jm_home = td / 'jm_jtl'
            (jm_home / 'bin').mkdir(parents=True)
            with zipfile.ZipFile(jm_home / 'bin' / 'ApacheJMeter.jar', 'w') as zf:
                zf.writestr('META-INF/MANIFEST.MF', 'Manifest-Version: 1.0\nImplementation-Version: 5.6.3\n')
            # 環境変数 MOCK_JTL_SRC の内容を -l の JTL へ書くモック JMeter（statistics.json は作らない）
            jm_sh = jm_home / 'bin' / 'jmeter'
            jm_sh.write_bytes((
                '#!/usr/bin/env bash\n'
                'jtl=""\n'
                'while [ $# -gt 0 ]; do\n'
                '  if [ "$1" = "-l" ]; then jtl="$2"; shift 2; else shift; fi\n'
                'done\n'
                'mkdir -p "$(dirname "$jtl")"\n'
                'cp "$MOCK_JTL_SRC" "$jtl"\n'
                'exit 0\n'
            ).encode('utf-8'))
            jm_sh.chmod(0o755)

            sh_src = (ROOT / 'jmeter_api_tool.sh').read_text(encoding='utf-8')
            sh_nopy = td / 'jmeter_api_tool_nopy.sh'
            sh_nopy.write_text(sh_src.replace('find_python() {', 'find_python() { return 1; }\n_orig_find_python() {', 1), encoding='utf-8')
            jmx = td / 'api.jmx'
            jmx.write_text('<?xml version="1.0" encoding="UTF-8"?>\n<jmeterTestPlan version="1.2" properties="5.0" jmeter="5.6.3"><hashTree><TestPlan testname="T"/></hashTree></jmeterTestPlan>\n', encoding='utf-8')
            cfg_csv = td / 's.csv'
            write_csv(cfg_csv, [['設定キー', '設定値'], ['jmeter_home', str(jm_home)], ['java_home', str(jdk_cfg)]])

            std_hdr = 'timeStamp,elapsed,label,responseCode,responseMessage,threadName,dataType,success,failureMessage,bytes,sentBytes,grpThreads,allThreads,URL,Latency,IdleTime,Connect'
            cases = [
                # 1. 単純な JTL（エラー 0）
                ('simple_ok',
                 (std_hdr + '\n'
                  '1700000000001,10,GET /a,200,OK,TG 1-1,text,true,,100,50,1,1,https://a.test/a,10,0,1\n'
                  '1700000000002,12,GET /b,200,OK,TG 1-1,text,true,,100,50,1,1,https://a.test/b,12,0,1\n').encode('utf-8'),
                 0, '件数: 2 / エラー（概算）: 0'),
                # 2. 単純な JTL（エラー 1）
                ('simple_err',
                 (std_hdr + '\n'
                  '1700000000001,10,GET /a,200,OK,TG 1-1,text,true,,100,50,1,1,https://a.test/a,10,0,1\n'
                  '1700000000002,15,GET /b,500,NG,TG 1-1,text,false,boom,100,50,1,1,https://a.test/b,15,0,1\n').encode('utf-8'),
                 2, '件数: 2 / エラー（概算）: 1'),
                # 3. 引用符内カンマ・エスケープ引用符・フィールド内改行・BOM・CRLF を含む JTL（従来 awk -F',' は $8 がずれて失敗する）
                ('quoted_comma_multiline_err',
                 ('\ufeff' + std_hdr + '\r\n'
                  '1700000000001,10,"GET /a,b ""q""",500,"Server,Error",TG 1-1,text,false,"line1\r\nline2",100,50,1,1,https://a.test/a,10,0,1\r\n'
                  '1700000000002,12,"GET /c,d",200,OK,TG 1-1,text,true,,100,50,1,1,https://a.test/c,12,0,1\r\n').encode('utf-8'),
                 2, '件数: 2 / エラー（概算）: 1'),
                # 4. 引用符内カンマにより 7 列目（"false"）が単純分割で 8 列目にずれるが、実際の success 列は true の JTL
                ('quoted_comma_no_false_positive',
                 (std_hdr + '\n'
                  '1700000000001,10,"GET /a,b",200,OK,TG 1-1,false,true,,100,50,1,1,https://a.test/a,10,0,1\n').encode('utf-8'),
                 0, '件数: 1 / エラー（概算）: 0'),
                # 5. 列順が異なる JTL（success が 3 列目）
                ('custom_col_order',
                 ('timeStamp,label,success,message\n'
                  '1,"API,a",false,"line1\nline2"\n'
                  '2,API b,true,ok\n').encode('utf-8'),
                 2, '件数: 2 / エラー（概算）: 1'),
                # 6. ヘッダ行のみ（データ 0 件）→ 終了コード 1
                ('header_only',
                 (std_hdr + '\n').encode('utf-8'),
                 1, '件数: 0 / エラー（概算）: 0'),
                # 7. ヘッダ無し旧形式 JTL（8 列目が true/false、引用符内カンマ含む）
                ('headerless_legacy',
                 ('1700000000001,10,"GET /a,b",500,NG,TG 1-1,text,false,err\n'
                  '1700000000002,12,GET /c,200,OK,TG 1-1,text,true,\n').encode('utf-8'),
                 2, '件数: 2 / エラー（概算）: 1'),
                ('headerless_success_label',
                 b'  \t\n1700000000001,10,success,500,NG,TG 1-1,text,false,\n',
                 2, '件数: 1 / エラー（概算）: 1'),
                # 8. XML 形式 JTL（success 列なし → 警告のみ・終了コード 0）
                ('xml_no_success',
                 b'<testResults/>\n',
                 0, 'JTL に success 列が無いため'),
            ]
            base_env = dict(os.environ)
            for k in ('JMETER_HOME', 'JAVA_HOME', 'HEAP'):
                base_env.pop(k, None)
            for name, content, exp_rc, exp_text in cases:
                with self.subTest(case=name):
                    src = td / ('%s.jtl' % name)
                    src.write_bytes(content)
                    env = dict(base_env, MOCK_JTL_SRC=str(src))
                    res = subprocess.run(
                        [BASH, str(sh_nopy), 'run', '-t', str(jmx), '-s', str(cfg_csv), '-o', str(td / ('out_' + name)), '--fail-on-error'],
                        cwd=str(td), env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180,
                    )
                    out = _decode(res.stdout)
                    self.assertEqual(res.returncode, exp_rc, out)
                    self.assertIn(exp_text, out)

    def test_run_and_check_data_secret_redaction_and_headerless_jtl(self):
        """run / check-data のログ・dc_plan.json から機密値がマスクされ、実引数には正確に届くこと、およびヘッダ無し JTL が PS / Bash(Python) で正しく集計されること。"""
        with workdir() as td:
            write_csv(td / 'api.csv', [
                ['No', 'API名', 'メソッド', 'URL', 'ヘッダ', 'ボディ形式', 'リクエストボディ', '期待ステータス'],
                ['1', 'ping', 'POST', 'http://127.0.0.1:8080/ping', 'User-ID: A0001', 'json', '{"id":"${API01_id}"}', '200'],
            ])
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF']])
            write_csv(td / 'api_headers.csv', [['No', 'ヘッダ名', 'データファイル'], ['1', 'User-ID', '']])
            write_csv(td / 'api_patterns.csv', [['No', '送信量比率(%)', 'データファイル', 'ヘッダデータファイル'], ['1', '100', 'data/p1.csv', 'data/p1.csv']])
            proj = td / 'proj'
            proj.mkdir()
            rc, log = cli('python', 'generate', '-i', td / 'api.csv', '-s', td / 'api_settings.csv', '-o', proj)
            self.assertEqual(rc, 0, log)
            write_csv(proj / 'data' / 'p1.csv', [['User-ID', 'API01_id'], ['A0001', '1'], ['A0002', '2']], bom=False)
            jmx = proj / 'api_test.jmx'

            jm_mock = td / 'jm_red'
            (jm_mock / 'bin').mkdir(parents=True)
            with zipfile.ZipFile(jm_mock / 'bin' / 'ApacheJMeter.jar', 'w') as zf:
                zf.writestr('META-INF/MANIFEST.MF', 'Manifest-Version: 1.0\nImplementation-Version: 5.6.3\n')
            (jm_mock / 'bin' / 'saveservice.properties').write_text('jmeterTestPlan=org.apache.jmeter.save.converters.TestPlanConverter\n', encoding='utf-8')

            capture_py = td / 'capture_stub.py'
            capture_py.write_text(
                'import json, os, sys\n'
                'args = sys.argv[1:]\n'
                'if args == ["-version"]:\n'
                '    sys.stderr.write(\'openjdk version "17.0.11" 2024-04-16\\n\')\n'
                '    sys.exit(0)\n'
                'cap = os.environ.get("MOCK_CAPTURE_JSON", "")\n'
                'if cap:\n'
                '    with open(cap, "w", encoding="utf-8") as f:\n'
                '        json.dump({"argv": args, "HEAP": os.environ.get("HEAP", "")}, f)\n'
                'jtl = trace = ""\n'
                'for i, a in enumerate(args):\n'
                '    if a == "-l" and i + 1 < len(args): jtl = args[i + 1]\n'
                '    elif a.startswith("-JDATA_CHECK_TRACE="): trace = a.split("=", 1)[1]\n'
                'if trace:\n'
                '    os.makedirs(os.path.dirname(trace), exist_ok=True)\n'
                '    with open(trace, "w", encoding="utf-8") as f:\n'
                '        f.write("1700000000001\\tAPI01\\tAPI01_ping\\ttrue\\t200\\tOK\\t\\t0\\t1000\\tdata/p1.csv\\t1\\tdata/p1.csv\\t1\\t\\t0\\n")\n'
                'if jtl:\n'
                '    os.makedirs(os.path.dirname(jtl), exist_ok=True)\n'
                '    src = os.environ.get("MOCK_JTL_SRC", "")\n'
                '    if src:\n'
                '        with open(src, "rb") as sf, open(jtl, "wb") as df: df.write(sf.read())\n'
                '    else:\n'
                '        with open(jtl, "w", encoding="utf-8") as f:\n'
                '            f.write("timeStamp,elapsed,label,responseCode,responseMessage,threadName,dataType,success,failureMessage\\n1700000000001,5,API01_ping,200,OK,TG 1-1,text,true,\\n")\n'
                'sys.exit(int(os.environ.get("MOCK_EXIT_CODE", "0")))\n',
                encoding='utf-8',
            )
            jdk_mock = td / 'jdk_red'
            (jdk_mock / 'bin').mkdir(parents=True)
            if os.name == 'nt' and POWERSHELL:
                win_ps = shutil.which('powershell.exe') or POWERSHELL
                mock_cs = r'''using System;
using System.IO;
using System.Text;
public class MockRedJava {
    static string JE(string s) { return (s ?? "").Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "\\r").Replace("\n", "\\n"); }
    public static int Main(string[] args) {
        if (args.Length == 1 && args[0] == "-version") { Console.Error.WriteLine("openjdk version \"17.0.11\""); return 0; }
        string cap = Environment.GetEnvironmentVariable("MOCK_CAPTURE_JSON");
        if (!string.IsNullOrEmpty(cap)) {
            var sb = new StringBuilder();
            sb.Append("{\"HEAP\":\"").Append(JE(Environment.GetEnvironmentVariable("HEAP"))).Append("\",\"argv\":[");
            for (int i = 0; i < args.Length; i++) { if (i > 0) sb.Append(","); sb.Append("\"").Append(JE(args[i])).Append("\""); }
            sb.Append("]}");
            File.WriteAllText(cap, sb.ToString(), new UTF8Encoding(false));
        }
        string jtl = "", trace = "";
        for (int i = 0; i < args.Length; i++) {
            if (args[i] == "-l" && i + 1 < args.Length) jtl = args[i + 1];
            else if (args[i].StartsWith("-JDATA_CHECK_TRACE=")) trace = args[i].Substring("-JDATA_CHECK_TRACE=".Length);
        }
        if (!string.IsNullOrEmpty(trace)) {
            Directory.CreateDirectory(Path.GetDirectoryName(trace));
            File.WriteAllText(trace, "1700000000001\tAPI01\tAPI01_ping\ttrue\t200\tOK\t\t0\t1000\tdata/p1.csv\t1\tdata/p1.csv\t1\t\t0\n", new UTF8Encoding(false));
        }
        if (!string.IsNullOrEmpty(jtl)) {
            Directory.CreateDirectory(Path.GetDirectoryName(jtl));
            string src = Environment.GetEnvironmentVariable("MOCK_JTL_SRC");
            if (!string.IsNullOrEmpty(src)) File.Copy(src, jtl, true);
            else File.WriteAllText(jtl, "timeStamp,elapsed,label,responseCode,responseMessage,threadName,dataType,success,failureMessage\n1700000000001,5,API01_ping,200,OK,TG 1-1,text,true,\n", new UTF8Encoding(false));
        }
        int ec = 0;
        int.TryParse(Environment.GetEnvironmentVariable("MOCK_EXIT_CODE") ?? "0", out ec);
        return ec;
    }
}'''
                ps_build = "$ErrorActionPreference='Stop'\n$c = @'\n" + mock_cs + "\n'@\nAdd-Type -TypeDefinition $c -OutputAssembly '" + str(jdk_mock / 'bin' / 'java.exe').replace("'", "''") + "' -OutputType ConsoleApplication\n"
                enc = base64.b64encode(ps_build.encode('utf-16-le')).decode('ascii')
                rb = subprocess.run([win_ps, '-NoProfile', '-EncodedCommand', enc], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
                self.assertEqual(rb.returncode, 0, _decode(rb.stdout))
            java_sh = jdk_mock / 'bin' / 'java'
            java_sh.write_bytes(('#!/usr/bin/env bash\nexec "%s" -X utf8 "%s" "$@"\n' % (Path(sys.executable).as_posix(), capture_py.as_posix())).encode('utf-8'))
            java_sh.chmod(0o755)
            jm_sh = jm_mock / 'bin' / 'jmeter'
            jm_sh.write_bytes(('#!/usr/bin/env bash\nexec "%s" -X utf8 "%s" "$@"\n' % (Path(sys.executable).as_posix(), capture_py.as_posix())).encode('utf-8'))
            jm_sh.chmod(0o755)

            cfg_csv = td / 'cfg.csv'
            write_csv(cfg_csv, [['設定キー', '設定値'], ['jmeter_home', str(jm_mock)], ['java_home', str(jdk_mock)]])
            markers = [
                'TOK_MARKER_991', 'HEAP_MARKER_992', 'EXTRA_MARKER_993', 'SYS_MARKER_994',
                'PROXY_PASS_995', 'PROXY_USER_996', 'HPASS_997', 'RAW_MARKER_998',
            ]
            jtl_hdrless = td / 'headerless_err.jtl'
            jtl_hdrless.write_text('  \t\n1700000000001,10,success,500,"line1\nline2",TG 1-1,text,false,err\n'
                                    '1700000000002,10,"GET /a,b",200,OK,TG 1-1,text,true,\n', encoding='utf-8')
            jtl_hdr_only = td / 'header_only.jtl'
            jtl_hdr_only.write_text('timeStamp,elapsed,label,responseCode,responseMessage,threadName,dataType,success,failureMessage\n', encoding='utf-8')

            base_env = dict(os.environ)
            for k in ('JMETER_HOME', 'JAVA_HOME', 'HEAP', 'MOCK_JTL_SRC', 'MOCK_CAPTURE_JSON', 'MOCK_EXIT_CODE'):
                base_env.pop(k, None)

            if POWERSHELL:
                # 1) PowerShell run: 機密マスク + 実引数の厳密到達
                cap_ps = td / 'cap_ps.json'
                env_ps = dict(base_env, MOCK_CAPTURE_JSON=str(cap_ps))
                res = subprocess.run(
                    [POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(ROOT / 'jmeter_api_tool.ps1'),
                     'run', '-t', str(jmx), '-s', str(cfg_csv), '-o', str(td / 'out_ps_red'),
                     '-Prop', 'API_TOKEN=TOK_MARKER_991',
                     '-Heap:-Xms512m -Xmx512m -Djavax.net.ssl.keyStorePassword=HEAP_MARKER_992',
                     '-ExtraArgs:-JEXTRA_SECRET=EXTRA_MARKER_993 -Dsys.pass=SYS_MARKER_994 -a PROXY_PASS_995 -u PROXY_USER_996 -H user:HPASS_997@proxy.local -P 8080 --custom RAW_MARKER_998'],
                    cwd=str(td), env=env_ps, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120,
                )
                out = _decode(res.stdout)
                self.assertEqual(res.returncode, 0, out)
                for m in markers:
                    self.assertNotIn(m, out, 'PowerShell run ログに機密値が漏洩: ' + m)
                self.assertIn('-Xms512m -Xmx512m -Djavax.net.ssl.keyStorePassword=***', out)
                self.assertIn('-JAPI_TOKEN=***', out)
                self.assertIn('***@proxy.local', out)
                self.assertIn('-P 8080', out)
                got = json.loads(cap_ps.read_text(encoding='utf-8'))
                joined = ' '.join(got['argv'])
                for m in markers:
                    self.assertIn(m, joined, 'PowerShell 実引数に値が渡っていません: ' + m)

                # 2) PowerShell run: ヘッダ無し JTL の失敗検知（--fail-on-error で 2、未指定で 0）と 0 件 JTL で 1
                for tag, jsrc, extra, exp_rc in (
                    ('ps_hl_fail', jtl_hdrless, ['-FailOnError'], 2),
                    ('ps_hl_nofail', jtl_hdrless, [], 0),
                    ('ps_zero', jtl_hdr_only, ['-FailOnError'], 1),
                ):
                    with self.subTest(case=tag):
                        r2 = subprocess.run(
                            [POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(ROOT / 'jmeter_api_tool.ps1'),
                             'run', '-t', str(jmx), '-s', str(cfg_csv), '-o', str(td / tag)] + extra,
                            cwd=str(td), env=dict(base_env, MOCK_JTL_SRC=str(jsrc)),
                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120,
                        )
                        self.assertEqual(r2.returncode, exp_rc, _decode(r2.stdout))

            if BASH and 'bash' in RUNTIMES:
                # 3) Bash run: 機密マスク + 実引数の厳密到達
                cap_sh = td / 'cap_sh.json'
                env_sh = dict(base_env, MOCK_CAPTURE_JSON=str(cap_sh))
                res = subprocess.run(
                    [BASH, str(ROOT / 'jmeter_api_tool.sh'), 'run', '-t', str(jmx), '-s', str(cfg_csv),
                     '-o', str(td / 'out_sh_red'),
                     '-J', 'API_TOKEN=TOK_MARKER_991',
                     '--heap', '-Xms512m -Xmx512m -Djavax.net.ssl.keyStorePassword=HEAP_MARKER_992',
                     '--', '-JEXTRA_SECRET=EXTRA_MARKER_993', '-Dsys.pass=SYS_MARKER_994',
                     '-a', 'PROXY_PASS_995', '-u', 'PROXY_USER_996', '-H', 'user:HPASS_997@proxy.local',
                     '-P', '8080', '--custom', 'RAW_MARKER_998'],
                    cwd=str(td), env=env_sh, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120,
                )
                out = _decode(res.stdout)
                self.assertEqual(res.returncode, 0, out)
                for m in markers:
                    self.assertNotIn(m, out, 'Bash run ログに機密値が漏洩: ' + m)
                self.assertIn('-JAPI_TOKEN=***', out)
                self.assertIn('***@proxy.local', out)
                got = json.loads(cap_sh.read_text(encoding='utf-8'))
                joined = ' '.join(got['argv']) + ' ' + got['HEAP']
                for m in markers:
                    self.assertIn(m, joined, 'Bash 実引数/HEAP に値が渡っていません: ' + m)

                # 4) Bash check-data: dc_plan.json と標準出力に機密値を保存/出力しない
                cd_out = td / 'cd_sh_red'
                res_cd = subprocess.run(
                    [BASH, str(ROOT / 'jmeter_api_tool.sh'), 'check-data', '-t', str(jmx), '-s', str(cfg_csv),
                     '-o', str(cd_out), '-J', 'API_TOKEN=TOK_MARKER_991',
                     '--heap', '-Xms512m -Xmx512m -Djavax.net.ssl.keyStorePassword=HEAP_MARKER_992'],
                    cwd=str(td), env=base_env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120,
                )
                out_cd = _decode(res_cd.stdout)
                self.assertEqual(res_cd.returncode, 0, out_cd)
                self.assertNotIn('TOK_MARKER_991', out_cd)
                self.assertNotIn('HEAP_MARKER_992', out_cd)
                plan_json = next(cd_out.glob('*/dc_plan.json'))
                plan_txt = plan_json.read_text(encoding='utf-8')
                self.assertNotIn('TOK_MARKER_991', plan_txt)
                self.assertIn('API_TOKEN', plan_txt)

                # 5) Bash-with-Python run: ヘッダ無し JTL 失敗検知（--fail-on-error で 2、未指定で 0）
                for tag, extra, exp_rc in (('sh_hl_fail', ['--fail-on-error'], 2), ('sh_hl_nofail', [], 0)):
                    with self.subTest(case=tag):
                        r3 = subprocess.run(
                            [BASH, str(ROOT / 'jmeter_api_tool.sh'), 'run', '-t', str(jmx), '-s', str(cfg_csv),
                             '-o', str(td / tag)] + extra,
                            cwd=str(td), env=dict(base_env, MOCK_JTL_SRC=str(jtl_hdrless)),
                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120,
                        )
                        self.assertEqual(r3.returncode, exp_rc, _decode(r3.stdout))


# 開始前のウォームアップの設定（warmup_target_file / warmup_request_file）: perf 構成の実行スクリプトが、開始の確認の後、
# JMeter の前に warmup/ のスクリプトを実行する。設定は props/JMX名_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE に書く
class WarmupSettingsTests(unittest.TestCase):
    VALS = {'PLAN': 'p', 'VERSION': '1', 'JMX': 'a.jmx', 'STEM': 'a'}

    def test_settings_are_in_the_templates_and_blank_by_default(self):
        keys = [s['key'] for s in core.SPEC['settings']]
        # 性能試験の設定の後、環境変数の設定の前（「ウォームアップ」の区分）
        self.assertEqual(keys[keys.index('perf_rate_per_hour') + 1:keys.index('jmeter_home')], ['warmup_target_file', 'warmup_request_file'])
        for s in core.SPEC['settings']:
            if s['key'].startswith('warmup_'):
                self.assertEqual((s['category'], s['default'], s['type']), ('ウォームアップ', '', 'text'), s['key'])
                self.assertIn('--no-warmup', s['desc'])
        sheets = core.xlsx_read(str(ROOT / 'input' / 'api_definition.xlsx'))
        sname, srows = core._find_sheet(sheets, [core.TPL['settings_sheet'], 'settings'])
        xlsx = core.load_settings_table(srows, 'api_definition.xlsx')
        csv = core.load_settings_table(
            [(i + 1, r) for i, r in enumerate(core.parse_csv(core.read_text(str(ROOT / 'input' / 'api_definition_settings.csv'))[0], ',', 's.csv'))], 's.csv')
        for table in (xlsx, csv):
            self.assertEqual((table['warmup_target_file'], table['warmup_request_file']), ('', ''))
        guide = (ROOT / 'docs' / 'JMeter_Usage_Guide.md').read_text(encoding='utf-8')
        for token in ('`warmup_target_file`', '`warmup_request_file`', '--no-warmup', 'PERF_NO_WARMUP', 'WARMUP_TARGET_FILE'):
            self.assertIn(token, guide)

    def test_env_properties(self):
        # 空欄: # を付けた記入例（generate が作る対象の一覧・warmup/requests.txt）。実行環境の設定の後、JTL の形式の前に書く
        with quiet():
            cfg = core.resolve_settings({})
        self.assertEqual((cfg['warmup_target_file'], cfg['warmup_request_file']), ('', ''))
        text = core.perf_env_text(self.VALS, [], cfg, [])
        lines = text.split('\n')
        self.assertIn('#WARMUP_TARGET_FILE=warmup/a_targets.txt', lines)
        self.assertIn('#WARMUP_REQUEST_FILE=warmup/requests.txt', lines)
        self.assertLess(text.index('#HEAP='), text.index('# ---- 開始前のウォームアップ（run/run_a.* が'), text)
        self.assertLess(text.index('#WARMUP_REQUEST_FILE='), text.index('# ---- 結果ファイル（JTL）の形式'), text)
        self.assertNotIn('@@', text)
        # 記入した値: 前後の引用符と空白を外し、Java のプロパティの書き方（\ → \\、日本語 → \uXXXX）で書く（# は付けない）
        with quiet():
            cfg = core.resolve_settings({'warmup_target_file': ' "C:\\jmeter test\\ウォームアップ\\t.txt" ', 'warmup_request_file': "'warmup/requests.txt'"})
        self.assertEqual(cfg['warmup_target_file'], 'C:\\jmeter test\\ウォームアップ\\t.txt')
        lines = core.perf_env_text(self.VALS, [], cfg, []).split('\n')
        self.assertIn('WARMUP_TARGET_FILE=C:\\\\jmeter test\\\\\\u30A6\\u30A9\\u30FC\\u30E0\\u30A2\\u30C3\\u30D7\\\\t.txt', lines)
        self.assertIn('WARMUP_REQUEST_FILE=warmup/requests.txt', lines)
        self.assertNotIn('#WARMUP_TARGET_FILE=warmup/a_targets.txt', lines)
        # 改行を含む値は 1 つのファイルのパスではないため、警告して空欄（実行しない）として扱う
        with quiet():
            cfg = core.resolve_settings({'warmup_request_file': 'a.txt\nb.txt'})
            self.assertEqual(cfg['warmup_request_file'], '')
            self.assertEqual(core.WARNINGS, [core.fill(core.PERF['msg']['warmup_newline'], {'KEY': 'warmup_request_file'})])

    def test_generate_shows_the_warmup_and_missing_files(self):
        # generate: perf / perf_manual 構成は、ウォームアップを実行することと使うファイルを表示し、無いファイルは警告する。standard 構成は使わないことを表示する
        pm = core.PERF['msg']
        rows = [['No', 'API名', 'URL', 'メソッド', '負荷区分'], ['1', 'a', 'https://a.test/a', 'GET', '計測']]
        with workdir() as td:
            write_csv(td / 'api.csv', rows)
            for structure in ('perf', 'perf_manual', 'standard'):
                with self.subTest(structure=structure):
                    write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['jmx_structure', structure], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                                        ['warmup_target_file', 'warmup/api_test_targets.txt'], ['warmup_request_file', 'warmup/requests.txt']])
                    out = td / structure
                    buf = io.StringIO()
                    del core.WARNINGS[:]
                    with contextlib.redirect_stdout(buf):
                        self.assertEqual(core.cmd_generate({'input': str(td / 'api.csv'), 'out': str(out)}), 0)
                    log = buf.getvalue()
                    if structure == 'standard':
                        self.assertIn('[INFO] ' + pm['warmup_standard'], log)
                        self.assertNotIn('ウォームアップ: ', log)
                        self.assertEqual(core.WARNINGS, [])
                        continue
                    self.assertIn('[INFO] ' + core.fill(pm['warmup_on'], {'FILES': '対象の一覧 warmup/api_test_targets.txt ／ リクエストファイル warmup/requests.txt'}),
                                  log)
                    # 対象の一覧は generate が作るため警告しない。requests.txt は作らないため警告する
                    self.assertEqual(core.WARNINGS, [core.fill(pm['warmup_missing'], {'WHAT': pm['warmup_what_request'],
                                                                                      'PATH': os.path.join(str(out), 'warmup/requests.txt'),
                                                                                      'KEY': 'warmup_request_file'})])
                    env = (out / 'props' / 'api_test_env.properties').read_text(encoding='utf-8').split('\n')
                    self.assertIn('WARMUP_TARGET_FILE=warmup/api_test_targets.txt', env)
                    self.assertIn('WARMUP_REQUEST_FILE=warmup/requests.txt', env)
                    self.assertTrue((out / 'warmup' / 'api_test_targets.txt').is_file())
                    self.assertFalse((out / 'warmup' / 'requests.txt').exists())
                    # 実行スクリプトは、--no-warmup（PERF_NO_WARMUP=1）とウォームアップの処理を持つ
                    for ext in ('sh', 'ps1', 'bat'):
                        script = (out / 'run' / ('run_api_test.' + ext)).read_text(encoding='utf-8-sig')
                        self.assertIn('--no-warmup', script, ext)
                        self.assertIn('PERF_NO_WARMUP', script, ext)
                        if ext != 'bat':
                            self.assertIn('WARMUP_TARGET_FILE', script, ext)
                            self.assertIn('WARMUP_REQUEST_FILE', script, ext)
        # 既に置いたファイルは警告しない（\ で区切った相対パスも、実行スクリプトと同じく / として確かめる）
        with workdir() as td:
            write_csv(td / 'api.csv', rows)
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                                ['warmup_request_file', 'warmup\\requests.txt']])
            (td / 'out' / 'warmup').mkdir(parents=True)
            (td / 'out' / 'warmup' / 'requests.txt').write_text('GET https://a.test/a\n', encoding='utf-8')
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'api.csv'), 'out': str(td / 'out')}), 0)
                self.assertEqual(core.WARNINGS, [])


class CustomErrorAssertionTests(unittest.TestCase):
    @staticmethod
    def _eval_jmeter_compound_escapes(text):
        # JMeter の FunctionParser（CompoundVariable）が行う \ エスケープ展開（\\ / \, / \$）を再現
        out, i, n = [], 0, len(text)
        while i < n:
            if text[i] == '\\' and i + 1 < n and text[i + 1] in ('\\', ',', '$'):
                out.append(text[i + 1])
                i += 2
                continue
            out.append(text[i])
            i += 1
        return ''.join(out)

    @staticmethod
    def _decode_groovy_patterns(joined):
        # SPEC['scripts']['custom_error_assertion'] のパターン分解ロジックと同じ規則
        patterns, cur, i, n = [], [], 0, len(joined)
        while i < n:
            ch = joined[i]
            if ch == '\\' and i + 1 < n and joined[i + 1] in (',', '\\'):
                cur.append(joined[i + 1])
                i += 2
                continue
            if ch == ',':
                tok = ''.join(cur).strip()
                if tok and tok not in patterns:
                    patterns.append(tok)
                cur = []
            else:
                cur.append(ch)
            i += 1
        tok = ''.join(cur).strip()
        if tok and tok not in patterns:
            patterns.append(tok)
        return patterns

    def test_split_and_join_custom_error_texts(self):
        self.assertEqual(core.split_custom_error_texts(''), [])
        self.assertEqual(core.split_custom_error_texts(' , , \n '), [])
        self.assertEqual(core.split_custom_error_texts('ERROR'), ['ERROR'])
        self.assertEqual(core.split_custom_error_texts(' ERROR , エラー,\r\nFAILED , ERROR '), ['ERROR', 'エラー', 'FAILED'])

        # \, エスケープ・バックスラッシュ・パイプ・JSON 引用符が JMeter FunctionParser → Groovy の 2 段階で往復一致
        raw = r'code:100\,msg:err, "status":"ERROR", A|B, C:\err\path, trail\, , dup, dup'
        items = core.split_custom_error_texts(raw)
        self.assertEqual(items, ['code:100,msg:err', '"status":"ERROR"', 'A|B', r'C:\err\path', 'trail,', 'dup'])
        joined = core.join_custom_error_texts(items)
        self.assertEqual(self._decode_groovy_patterns(self._eval_jmeter_compound_escapes(joined)), items)

        # 末尾バックスラッシュを含む項目でも JMeter 評価後にカンマ区切りが壊れないこと
        trail_bs = ['end\\', 'next,item', 'plain']
        self.assertEqual(
            self._decode_groovy_patterns(self._eval_jmeter_compound_escapes(core.join_custom_error_texts(trail_bs))),
            trail_bs,
        )

    def test_normalize_api_custom_error_flags_and_warnings(self):
        cfg = core.resolve_settings({})

        def norm(en, txt):
            del core.WARNINGS[:]
            rec = record(url='https://example.test/ping', custom_error_enabled=en, custom_error_text=txt)
            with quiet():
                api = core.normalize_api(rec, 0, cfg)
            return api, list(core.WARNINGS)

        # 空欄 + 空欄 → 無効・警告なし
        a, w = norm('', '')
        self.assertFalse(a['custom_error_enabled'])
        self.assertEqual(a['custom_error_texts'], [])
        self.assertEqual(w, [])

        # 空欄 + 文字列あり → 既定で有効・警告なし
        a, w = norm('', 'ERROR, FAILED')
        self.assertTrue(a['custom_error_enabled'])
        self.assertEqual(a['custom_error_texts'], ['ERROR', 'FAILED'])
        self.assertEqual(w, [])

        # Y / N の明示指定（全角・日本語含む）
        for truthy in ('Y', 'ｙ', 'true', 'はい', '有効'):
            a, w = norm(truthy, 'ERR')
            self.assertTrue(a['custom_error_enabled'], truthy)
            self.assertEqual(w, [], truthy)
        for falsy in ('N', 'ｎ', 'false', 'いいえ', '無効'):
            a, w = norm(falsy, 'ERR')
            self.assertFalse(a['custom_error_enabled'], falsy)
            self.assertEqual(w, [], falsy)

        # Y だが文字列が空 → 警告して無効
        a, w = norm('Y', '')
        self.assertFalse(a['custom_error_enabled'])
        self.assertEqual(a['custom_error_texts'], [])
        self.assertTrue(any('カスタムエラー文字列が空のため無効' in x for x in w), w)

        # N かつ文字列が空 → 警告なし
        a, w = norm('N', '')
        self.assertFalse(a['custom_error_enabled'])
        self.assertEqual(w, [])

        # 不正なフラグ → 警告して文字列有無に応じた既定値
        a, w = norm('maybe', 'ERR')
        self.assertTrue(a['custom_error_enabled'])
        self.assertTrue(any('Y / N で記入してください（Y として扱います）' in x for x in w), w)
        a, w = norm('maybe', '')
        self.assertFalse(a['custom_error_enabled'])
        self.assertTrue(any('Y / N で記入してください（N として扱います）' in x for x in w), w)

        # カスタムエラー文字列内の ${変数} が data_refs に含まれること
        a, w = norm('Y', 'ERROR,${CUSTOM_ERR_TOKEN}')
        self.assertIn('CUSTOM_ERR_TOKEN', a['data_refs'])

        # 列エイリアスの読み込み確認
        recs = core.load_api_table([
            (1, ['URL', 'custom_error', 'error_text']),
            (2, ['https://example.test/a', 'N', 'ERR1,ERR2']),
        ], 'alias.csv')
        self.assertEqual(recs[0]['custom_error_enabled'], 'N')
        self.assertEqual(recs[0]['custom_error_text'], 'ERR1,ERR2')

    def test_generated_jmx_and_guides_standard_and_perf(self):
        with workdir() as td:
            # 1. standard 構成（CSV / Excel 両対応・要素順序・プロパティ・linux_cmd）
            write_csv(td / 'api.csv', [
                ['No', 'API名', 'URL', 'メソッド', '期待ステータス', '応答検証文字列', 'カスタムエラー有効', 'カスタムエラー文字列', '応答時間上限(ms)'],
                ['1', 'one', 'https://example.test/one', 'GET', '200', 'OK', 'Y', 'ERROR, エラー, FAILED', '3000'],
                ['2', 'two', 'https://example.test/two', 'POST', '200', '', 'N', r'code:100\,msg:err, A|B, C:\err', ''],
                ['3', 'three', 'https://example.test/three', 'GET', '200', '', '', '', ''],
            ])
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            out_std = td / 'out_std'
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'api.csv'), 'out': str(out_std)}), 0)
            jmx = (out_std / 'api_test.jmx').read_text(encoding='utf-8')
            root = ET.fromstring(jmx)
            assertions = root.findall('.//JSR223Assertion')
            self.assertEqual(len(assertions), 2)

            a1, a2 = assertions
            self.assertEqual(a1.attrib['testname'], '[任意] API01 カスタムエラー検証 (JSR223 Assertion)')
            self.assertEqual(a1.attrib['enabled'], 'true')
            self.assertEqual(a1.find("./stringProp[@name='scriptLanguage']").text, 'groovy')
            self.assertEqual(a1.find("./stringProp[@name='cacheKey']").text, 'true')
            self.assertEqual(
                a1.find("./stringProp[@name='parameters']").text,
                'true|${__P(API01_CUSTOM_ERROR,)}|${__P(CUSTOM_ERROR,)}|ERROR,エラー,FAILED',
            )
            self.assertIn('初期設定: 有効 (true)', a1.find("./stringProp[@name='TestPlan.comments']").text)
            self.assertNotIn('${', a1.find("./stringProp[@name='script']").text)

            self.assertEqual(a2.attrib['testname'], '[任意] API02 カスタムエラー検証 (JSR223 Assertion)')
            self.assertEqual(
                a2.find("./stringProp[@name='parameters']").text,
                r'false|${__P(API02_CUSTOM_ERROR,)}|${__P(CUSTOM_ERROR,)}|code:100\\,msg:err,A|B,C:\\\\err',
            )
            self.assertIn('初期設定: 無効 (false)', a2.find("./stringProp[@name='TestPlan.comments']").text)

            # API01 配下の要素順: ResponseAssertion(本文) → JSR223Assertion → DurationAssertion
            self.assertLess(jmx.index('API01 応答本文検証'), jmx.index('API01 カスタムエラー検証'))
            self.assertLess(jmx.index('API01 カスタムエラー検証'), jmx.index('API01 応答時間検証'))

            # linux_cmd.txt: 既定値は空欄で出力され、-JCUSTOM_ERROR=false の単独変更が API 側既定値と競合しない
            lx = (out_std / 'api_test_linux_cmd.txt').read_text(encoding='utf-8')
            self.assertIn('-JCUSTOM_ERROR= ', lx)
            self.assertIn('-JAPI01_CUSTOM_ERROR= ', lx)
            self.assertIn('-JAPI02_CUSTOM_ERROR=', lx)
            self.assertNotIn('API03_CUSTOM_ERROR', lx)
            self.assertIn('全 API のカスタムエラー検証の有効/無効を一括切替', lx)
            self.assertIn('API01 のカスタムエラー検証の有効/無効', lx)
            self.assertIn('API02 のカスタムエラー検証の有効/無効', lx)

            # 2. perf 構成（独立 TG + M00 連続実行 TG・env.properties・linux_cmd・windows_cmd）
            write_csv(td / 'perf.csv', [
                ['No', 'API名', 'URL', 'メソッド', 'カスタムエラー有効', 'カスタムエラー文字列', '負荷区分', '送信量(件/時)', '集計グループ'],
                ['1', 'm1', 'https://example.test/m1', 'GET', 'Y', 'ERROR,FAIL', '計測', '3600', 'IN'],
                ['2', 'm2', 'https://example.test/m2', 'GET', 'N', 'NG_CODE', '計測', '3600', 'IN'],
                ['3', 'b1', 'https://example.test/b1', 'GET', '', '', '背景', '3600', 'SF'],
            ])
            write_csv(td / 'perf_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            out_perf = td / 'out_perf'
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'perf.csv'), 'out': str(out_perf)}), 0)
            perf_jmx = (out_perf / 'api_test.jmx').read_text(encoding='utf-8')
            perf_root = ET.fromstring(perf_jmx)
            # 独立 TG（API01, API02）+ M00 連続実行 TG（API01, API02）= 計 4 件
            self.assertEqual(len(perf_root.findall('.//JSR223Assertion')), 4)

            env_txt = (out_perf / 'props' / 'api_test_env.properties').read_text(encoding='utf-8')
            self.assertIn('#CUSTOM_ERROR=', env_txt)
            self.assertIn('#API01_CUSTOM_ERROR=true', env_txt)
            self.assertIn('#API02_CUSTOM_ERROR=false', env_txt)
            self.assertNotIn('API03_CUSTOM_ERROR', env_txt)

            for guide_name in ('api_test_linux_cmd.txt', 'api_test_windows_cmd.txt'):
                guide = (out_perf / guide_name).read_text(encoding='utf-8')
                self.assertIn('CUSTOM_ERROR', guide, guide_name)
                self.assertIn('API01_CUSTOM_ERROR', guide, guide_name)
                self.assertIn('API02_CUSTOM_ERROR', guide, guide_name)
                self.assertIn('API01 のカスタムエラー検証の有効/無効', guide, guide_name)

    def test_update_jmx_adds_modifies_protects_and_removes_custom_error(self):
        with workdir() as td:
            csv_path = td / 'api.csv'
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            write_csv(csv_path, [
                ['No', 'API名', 'URL', 'メソッド', 'カスタムエラー有効', 'カスタムエラー文字列'],
                ['1', 'one', 'https://example.test/one', 'GET', 'Y', 'ERROR'],
                ['2', 'two', 'https://example.test/two', 'GET', '', ''],
            ])
            out = td / 'out'
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(csv_path), 'out': str(out)}), 0)
            jmx_path = out / 'api_test.jmx'

            # 更新 1: API01 を無効化＋文字列追加、API02 に新規追加
            write_csv(csv_path, [
                ['No', 'API名', 'URL', 'メソッド', 'カスタムエラー有効', 'カスタムエラー文字列'],
                ['1', 'one', 'https://example.test/one', 'GET', 'N', 'ERROR,FATAL'],
                ['2', 'two', 'https://example.test/two', 'GET', 'Y', 'NG_TEXT'],
            ])
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(csv_path), 'update': str(jmx_path)}), 0)
            root = ET.fromstring(jmx_path.read_text(encoding='utf-8'))
            by_name = {e.attrib['testname']: e for e in root.findall('.//JSR223Assertion')}
            self.assertEqual(len(by_name), 2)
            self.assertEqual(
                by_name['[任意] API01 カスタムエラー検証 (JSR223 Assertion)'].find("./stringProp[@name='parameters']").text,
                'false|${__P(API01_CUSTOM_ERROR,)}|${__P(CUSTOM_ERROR,)}|ERROR,FATAL',
            )
            self.assertEqual(
                by_name['[任意] API02 カスタムエラー検証 (JSR223 Assertion)'].find("./stringProp[@name='parameters']").text,
                'true|${__P(API02_CUSTOM_ERROR,)}|${__P(CUSTOM_ERROR,)}|NG_TEXT',
            )

            # 更新 2: JMeter 側で API02 のスクリプトを独自改変しても保護され、API01 の削除と API02 のパラメータ更新は反映される
            raw = jmx_path.read_text(encoding='utf-8')
            marker = '// custom user edit\n'
            a2_idx = raw.index('[任意] API02 カスタムエラー検証 (JSR223 Assertion)')
            pos = raw.index('<stringProp name="script">', a2_idx) + len('<stringProp name="script">')
            jmx_path.write_text(raw[:pos] + marker + raw[pos:], encoding='utf-8')
            write_csv(csv_path, [
                ['No', 'API名', 'URL', 'メソッド', 'カスタムエラー有効', 'カスタムエラー文字列'],
                ['1', 'one', 'https://example.test/one', 'GET', '', ''],
                ['2', 'two', 'https://example.test/two', 'GET', 'N', 'NG_TEXT,TIMEOUT_ERR'],
            ])
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(csv_path), 'update': str(jmx_path)}), 0)
            root = ET.fromstring(jmx_path.read_text(encoding='utf-8'))
            assertions = root.findall('.//JSR223Assertion')
            self.assertEqual(len(assertions), 1)
            self.assertEqual(assertions[0].attrib['testname'], '[任意] API02 カスタムエラー検証 (JSR223 Assertion)')
            self.assertEqual(
                assertions[0].find("./stringProp[@name='parameters']").text,
                'false|${__P(API02_CUSTOM_ERROR,)}|${__P(CUSTOM_ERROR,)}|NG_TEXT,TIMEOUT_ERR',
            )
            self.assertTrue(assertions[0].find("./stringProp[@name='script']").text.startswith(marker))

    def test_merge_preserves_custom_error_assertions_and_defaults(self):
        with workdir() as td:
            write_csv(td / 's.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            write_csv(td / 'a.csv', [
                ['No', 'API名', 'URL', 'メソッド', 'カスタムエラー有効', 'カスタムエラー文字列'],
                ['1', 'a1', 'https://a.example.test/one', 'GET', 'Y', 'ERR_A'],
            ])
            write_csv(td / 'b.csv', [
                ['No', 'API名', 'URL', 'メソッド', 'カスタムエラー有効', 'カスタムエラー文字列'],
                ['1', 'b1', 'https://b.example.test/one', 'GET', 'N', 'ERR_B'],
            ])
            out = td / 'out'
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'a.csv'), 'settings': str(td / 's.csv'), 'out': str(out), 'jmx_name': 'a.jmx'}), 0)
                self.assertEqual(core.cmd_generate({'input': str(td / 'b.csv'), 'settings': str(td / 's.csv'), 'out': str(out), 'jmx_name': 'b.jmx'}), 0)
                self.assertEqual(core.cmd_merge({'jmx': str(out / 'a.jmx'), 'merge': [str(out / 'b.jmx')], 'out': str(out), 'jmx_name': 'ab.jmx'}), 0)
            root = ET.fromstring((out / 'ab.jmx').read_text(encoding='utf-8'))
            params = [e.find("./stringProp[@name='parameters']").text for e in root.findall('.//JSR223Assertion')]
            self.assertEqual(params, [
                'true|${__P(API01_CUSTOM_ERROR,)}|${__P(CUSTOM_ERROR,)}|ERR_A',
                'false|${__P(API01_CUSTOM_ERROR,)}|${__P(CUSTOM_ERROR,)}|ERR_B',
            ])
            lx = (out / 'ab_linux_cmd.txt').read_text(encoding='utf-8')
            self.assertIn('-JCUSTOM_ERROR=', lx)
            self.assertIn('-JAPI01_CUSTOM_ERROR=', lx)

    def test_checked_in_template_and_manual_include_custom_error_columns(self):
        # テンプレート Excel: 列・記入例・Y,N ドロップダウン入力規則を確認
        xlsx = ROOT / 'input' / 'api_definition.xlsx'
        sheets = core.xlsx_read(str(xlsx))
        _, rows = core._find_sheet(sheets, [core.TPL['api_sheet']])
        recs = core.load_api_table(rows, 'api_definition.xlsx')
        self.assertEqual((recs[0]['custom_error_enabled'], recs[0]['custom_error_text']), ('Y', 'ERROR,エラー,FAILED'))
        self.assertEqual((recs[1]['custom_error_enabled'], recs[1]['custom_error_text']), ('N', 'ERROR,システムエラー'))
        self.assertEqual((recs[2]['custom_error_enabled'], recs[2]['custom_error_text']), ('', ''))
        self.assertEqual((recs[3]['custom_error_enabled'], recs[3]['custom_error_text']), ('', ''))

        keys = [c['key'] for c in core.SPEC['api_columns']]
        ce_col = core.col_letter(keys.index('custom_error_enabled') + 1)
        with zipfile.ZipFile(str(xlsx)) as zf:
            sheet1 = zf.read('xl/worksheets/sheet1.xml').decode('utf-8')
        self.assertIn('sqref="%s5:%s%d"' % (ce_col, ce_col, core.TPL['validation_rows']), sheet1)

        # 利用方法マニュアルに必要な記述があること
        guide = (ROOT / 'docs' / 'JMeter_Usage_Guide.md').read_text(encoding='utf-8')
        for token in ('カスタムエラー有効', 'カスタムエラー文字列', 'CUSTOM_ERROR', 'APIxx_CUSTOM_ERROR', 'JSR223 Assertion'):
            self.assertIn(token, guide)

        # Groovy スクリプトに JMeter 変数展開の衝突（${...}）が無いこと
        script = core.SPEC['scripts']['custom_error_assertion']
        self.assertNotIn('${', script)
        self.assertIn("raw.split('\\\\|', 4)", script)
        self.assertIn('AssertionResult.setFailure(true)', script)


# PowerShell 版 run の追加引数（-ExtraArgs・環境変数 JVM_ARGS）: 引用符（" '）で囲んだ空白では区切らない（bash 版の -- 以降と同じく、
# 空白を含む値を 1 つの引数として JMeter・Java に渡す）。閉じていない引用符は JMeter を起動する前にエラー
@unittest.skipUnless(POWERSHELL, 'PowerShell が必要です')
class PowerShellExtraArgsTests(unittest.TestCase):
    # jmeter_api_tool.ps1 から Split-ArgumentText（と New-ToolError）の定義だけを構文木で取り出して呼ぶ（スクリプトの本体・JMeter は実行しない）
    SCRIPT = r'''
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0
$tokens = $null; $errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($env:TEST_TOOL_PS1, [ref]$tokens, [ref]$errors)
$defs = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and @('Split-ArgumentText', 'New-ToolError') -contains $n.Name }, $true)
foreach ($d in $defs) { . ([ScriptBlock]::Create($d.Extent.Text)) }
$results = @()
foreach ($text in ([System.IO.File]::ReadAllText($env:TEST_ARG_CASES, [System.Text.Encoding]::UTF8) | ConvertFrom-Json)) {
    try {
        $list = Split-ArgumentText $text '-ExtraArgs'
        $results += , @{ ok = $true; args = @($list) }
    } catch {
        $results += , @{ ok = $false; error = $_.Exception.Message }
    }
}
[System.IO.File]::WriteAllText($env:TEST_ARG_OUT, (ConvertTo-Json -InputObject $results -Depth 4 -Compress), (New-Object System.Text.UTF8Encoding($false)))
'''

    def split(self, cases):
        """Split-ArgumentText の結果: 文字列ごとに ['引数', …]（エラーは ('error', メッセージ)）。"""
        with workdir() as td:
            (td / 'split.ps1').write_text(self.SCRIPT, encoding='utf-8-sig')
            (td / 'cases.json').write_text(json.dumps(cases, ensure_ascii=False), encoding='utf-8')
            env = dict(os.environ, TEST_TOOL_PS1=str(ROOT / 'jmeter_api_tool.ps1'), TEST_ARG_CASES=str(td / 'cases.json'),
                       TEST_ARG_OUT=str(td / 'out.json'))
            result = subprocess.run([POWERSHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(td / 'split.ps1')],
                                    env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
            self.assertEqual(result.returncode, 0, _decode(result.stdout))
            got = json.loads((td / 'out.json').read_text(encoding='utf-8'))
        return [r['args'] if r['ok'] else ('error', r['error']) for r in got]

    def test_quoted_values_with_spaces_stay_one_argument(self):
        cases = ['-JFOO="C:\\Program Files\\jmeter" -H proxy.example.com',
                 "'-JHOME=C:\\Program Files\\x'",
                 '-Ja=1 -Jb=2',
                 '  -H   proxy.example.com\t-P 8080  ',
                 '-JX="it\'s" -JY=\'say "hi"\'',
                 '-Jpath=C:\\a\\b\\c -Jempty=""',
                 '',
                 '-JX="abc',
                 "-JY='abc"]
        got = self.split(cases)
        self.assertEqual(got[0], ['-JFOO=C:\\Program Files\\jmeter', '-H', 'proxy.example.com'])   # 引用符は除き、中の空白では区切らない
        self.assertEqual(got[1], ['-JHOME=C:\\Program Files\\x'])                                  # ' でも同じ
        self.assertEqual(got[2], ['-Ja=1', '-Jb=2'])                                               # 引用符が無い 2 つのオプションは 2 つのまま
        self.assertEqual(got[3], ['-H', 'proxy.example.com', '-P', '8080'])                        # 前後・連続する空白（タブ）は区切り
        self.assertEqual(got[4], ["-JX=it's", '-JY=say "hi"'])                                     # もう一方の引用符は文字として残す
        self.assertEqual(got[5], ['-Jpath=C:\\a\\b\\c', '-Jempty='])                               # \ はそのまま（Windows のパス）
        self.assertEqual(got[6], [])                                                               # 空の指定は何も足さない
        for i, quote in ((7, '"'), (8, "'")):
            self.assertEqual(got[i][0], 'error', got[i])
            self.assertIn('-ExtraArgs の引用符（%s）が閉じていません' % quote, got[i][1])

    def test_run_stops_on_an_unclosed_quote_before_starting_jmeter(self):
        # run コマンド: -ExtraArgs・環境変数 JVM_ARGS の閉じていない引用符は、JMeter を探す前にエラー（終了コード 1）
        with workdir() as td:
            jmx = td / 'plan.jmx'
            jmx.write_text('<jmeterTestPlan/>\n', encoding='utf-8')
            base = [POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(ROOT / 'jmeter_api_tool.ps1'),
                    'run', '-t', str(jmx), '-OutDir', str(td / 'result'), '-JMeterHome', str(td / 'no_jmeter')]
            for args, extra_env, message in (
                    (['-ExtraArgs', '-H proxy -JX="a b'], {}, '[ERROR] -ExtraArgs の引用符（"）が閉じていません: -H proxy -JX="a b'),
                    ([], {'JVM_ARGS': "-Dx='a b"}, "[ERROR] 環境変数 JVM_ARGS の引用符（'）が閉じていません: -Dx='a b")):
                with self.subTest(args=args, env=extra_env):
                    env = dict((k, v) for k, v in os.environ.items() if k.upper() != 'JVM_ARGS')
                    env.update(extra_env)
                    result = subprocess.run(base + args, cwd=str(td), env=env, stdout=subprocess.PIPE,
                                            stderr=subprocess.STDOUT, timeout=120)
                    out = _decode(result.stdout)
                    self.assertEqual(result.returncode, 1, out)
                    self.assertIn(message, out)
                    self.assertFalse((td / 'result').exists(), out)


class AuditBugfixRegressionTests(unittest.TestCase):
    """コード監査で修正した不具合（.sh / .ps1 両実装）の再発防止テスト。"""

    def test_single_column_empty_csv_and_header_seq_subset_parity(self):
        # 1) 1 列で初期値が空の CSV は "" で書き出し、自己検証を通ること
        # 2) 入力パターンで header_file == file かつ entry.names が header_names の部分集合 + 連番でも .ps1 が末尾カンマを付けないこと
        with workdir() as td:
            write_csv(td / 's.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            write_csv(td / 'a1.csv', [['No', 'API名', 'URL', 'メソッド', 'ヘッダ', 'リクエストボディ'],
                                      ['1', 'empty', 'https://a.test/e', 'POST', 'X-Opt: ', '{"memo": ""}']])
            write_csv(td / 'a1_patterns.csv', [['No', 'パターン名', '送信量比率(%)', 'データファイル'], ['1', 'p1', '100', 'data/empty.csv']])
            write_csv(td / 'a2.csv', [['No', 'API名', 'URL', 'メソッド', 'ヘッダ'],
                                      ['1', 'sub', 'https://a.test/users/${User-ID}', 'GET', 'User-ID: u0']])
            write_csv(td / 'a2_headers.csv', [['No', 'ヘッダ名', 'データファイル', '指定文字列', '開始番号', '終了番号'],
                                              ['1', 'User-ID', '', 'U', '0001', '0003']])
            write_csv(td / 'a2_patterns.csv', [['No', 'パターン名', '送信量比率(%)', 'データファイル', 'ヘッダデータファイル'],
                                               ['1', 'p1', '100', 'data/sub.csv', 'data/sub.csv']])
            for rt in RUNTIMES:
                with self.subTest(rt=rt):
                    o1 = td / ('o1_' + rt)
                    rc, out = cli(rt, 'generate', '-i', td / 'a1.csv', '-s', td / 's.csv', '-o', o1)
                    self.assertEqual(rc, 0, out)
                    self.assertEqual((o1 / 'data' / 'empty.csv').read_bytes(), b'API01_memo\r\n""\r\n')
                    o2 = td / ('o2_' + rt)
                    rc, out = cli(rt, 'generate', '-i', td / 'a2.csv', '-s', td / 's.csv', '-o', o2)
                    self.assertEqual(rc, 0, out)
                    self.assertEqual((o2 / 'data' / 'sub.csv').read_bytes(), b'User-ID\r\nU0001\r\nU0002\r\nU0003\r\n')

    def test_update_2way_zero_diff_writes_matching_base_for_3way(self):
        # 基準ファイルが無い状態で差分 0 の -u を実行しても、出力した .jmx.base.json の 1 行目が JMX と一致し、次回は 3-way になること
        with workdir() as td:
            write_csv(td / 's.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            write_csv(td / 'api.csv', [['No', 'API名', 'URL', 'メソッド'], ['1', 'one', 'https://a.test/1', 'GET']])
            for rt in RUNTIMES:
                with self.subTest(rt=rt):
                    out_dir = td / ('u_' + rt)
                    rc, log1 = cli(rt, 'generate', '-i', td / 'api.csv', '-s', td / 's.csv', '-o', out_dir)
                    self.assertEqual(rc, 0, log1)
                    jmx = out_dir / 'api_test.jmx'
                    base = out_dir / 'api_test.jmx.base.json'
                    # 生成日時を過去にしてから基準ファイルを削除
                    txt = jmx.read_text(encoding='utf-8')
                    jmx.write_text(re.sub(r'\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}', '2020-01-01 00:00:00', txt, count=1), encoding='utf-8')
                    base.unlink()
                    rc, log2 = cli(rt, 'generate', '-i', td / 'api.csv', '-s', td / 's.csv', option(rt, 'update'), jmx)
                    self.assertEqual(rc, 0, log2)
                    self.assertTrue(base.is_file(), log2)
                    # 次回の -u で「この JMX の生成時のものではない」警告が出ないこと
                    rc, log3 = cli(rt, 'generate', '-i', td / 'api.csv', '-s', td / 's.csv', option(rt, 'update'), jmx)
                    self.assertEqual(rc, 0, log3)
                    self.assertNotIn('この JMX の生成時のものではないため使いません', log3)

    def test_merge_udv_collision_does_not_drop_variable(self):
        # merge で HOST -> HOST_2 にリネームされたプロパティ変数と既存の HOST_2=${SEQ} が衝突せず共存すること
        with workdir() as td:
            write_csv(td / 'sa.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            write_csv(td / 'sb.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF'], ['user_variables', 'HOST_2=${SEQ}']])
            write_csv(td / 'a.csv', [['No', 'API名', 'URL', 'メソッド'], ['1', 'a1', 'https://a.test/a1', 'GET']])
            write_csv(td / 'b.csv', [['No', 'API名', 'URL', 'メソッド', 'ヘッダ'], ['1', 'b1', 'https://b.test/b1', 'GET', 'X-My: ${HOST_2}']])
            for rt in RUNTIMES:
                with self.subTest(rt=rt):
                    o = td / ('m_' + rt)
                    self.assertEqual(cli(rt, 'generate', '-i', td / 'a.csv', '-s', td / 'sa.csv', '-o', o, '-n', 'a.jmx')[0], 0)
                    self.assertEqual(cli(rt, 'generate', '-i', td / 'b.csv', '-s', td / 'sb.csv', '-o', o, '-n', 'b.jmx')[0], 0)
                    rc, log = cli(rt, 'merge', '-t', o / 'a.jmx', *merge_args(rt, [o / 'b.jmx']), '-o', o, '-n', 'ab.jmx')
                    self.assertEqual(rc, 0, log)
                    ab = (o / 'ab.jmx').read_text(encoding='utf-8')
                    self.assertIn('${__P(HOST_2,b.test)}', ab)
                    self.assertIn('HOST_2_2', ab)
                    self.assertIn('${SEQ}', ab)
                    self.assertIn('${HOST_2_2}', ab)

    def test_openapi_extreme_float_bounds_and_huge_api_int(self):
        # OpenAPI の IEEE 754 float/double 上限（decimal の上限超え）および API 一覧の巨大な整数で .ps1 がクラッシュしないこと
        spec = {
            'openapi': '3.0.3',
            'info': {'title': 'FloatTest', 'version': '1.0'},
            'servers': [{'url': 'https://api.example.test'}],
            'paths': {'/items': {'post': {'requestBody': {'required': True, 'content': {'application/json': {'schema': {
                'type': 'object', 'required': ['f', 'd', 'n'], 'properties': {
                    'f': {'type': 'number', 'format': 'float', 'minimum': -3.4028235e+38, 'maximum': 3.4028235e+38},
                    'd': {'type': 'number', 'format': 'double', 'maximum': 1.7976931348623157e+308},
                    'n': {'type': 'integer', 'multipleOf': 1e+30},
                },
            }}}}, 'responses': {'200': {'description': 'ok'}}}}},
        }
        with workdir() as td:
            (td / 'oa.json').write_text(json.dumps(spec), encoding='utf-8')
            write_csv(td / 'big.csv', [['No', 'API名', 'URL', 'メソッド', '待機時間(ms)'],
                                       ['1', 'big', 'http://a.test:000080/x', 'GET', '99999999999999999999']])
            write_csv(td / 's.csv', [['設定キー', '設定値'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            for rt in RUNTIMES:
                with self.subTest(rt=rt):
                    rc, log = cli(rt, 'generate', '-i', td / 'oa.json', '-o', td / ('oa_' + rt))
                    self.assertEqual(rc, 0, log)
                    rc2, log2 = cli(rt, 'generate', '-i', td / 'big.csv', '-s', td / 's.csv', '-o', td / ('big_' + rt))
                    self.assertEqual(rc2, 0, log2)

    def test_curl_caret_in_single_quotes_and_long_opt_equals(self):
        # bash の単一引用符内の ^" で cmd.exe と誤認されないこと、および --option=value 形式を解釈すること
        with workdir() as td:
            write_csv(td / 'api.csv', [['No', 'API名', 'URL', 'メソッド', 'クエリパラメータ', 'ヘッダ', 'リクエストボディ'],
                                       ['1', 'init', 'https://a.test/0', 'GET', '', '', '']])
            c1 = "curl -X POST 'https://api.example.com/x' -H 'Content-Type: application/json' -d '{\"sym\":\"A^\"}'"
            c2 = "curl --request=POST --header='X-Key: 123' --data='{\"a\":1}' --url=https://api.example.com/items?p=1"
            (td / 'c.txt').write_text(c1 + '\n' + c2 + '\n', encoding='utf-8')
            for rt in RUNTIMES:
                with self.subTest(rt=rt):
                    f = td / ('api_' + rt + '.csv')
                    shutil.copy2(td / 'api.csv', f)
                    rc, log = cli(rt, 'add-curl', '-i', f, option(rt, 'curl-file'), td / 'c.txt')
                    self.assertEqual(rc, 0, log)
                    rows = core.parse_csv(core.read_text(str(f))[0], ',', str(f))
                    self.assertEqual(len(rows), 4, (rt, rows))
                    self.assertEqual(rows[2][2], 'https://api.example.com/x')
                    self.assertEqual(rows[2][3], 'POST')
                    self.assertEqual(rows[2][6], '{"sym":"A^"}')
                    self.assertEqual(rows[3][2], 'https://api.example.com/items')
                    self.assertEqual(rows[3][3], 'POST')
                    self.assertEqual(rows[3][4], 'p=1')
                    self.assertIn('X-Key: 123', rows[3][5])
                    self.assertEqual(rows[3][6], '{"a":1}')

    def test_transfer_list_token_base_and_unc_exclusion_and_api_data_fixes(self):
        # 1) ACCESS_TOKEN_DIR=~/ が linux_cmd に含まれ、UNC パス (\\server\share\...) が Linux 一覧から除外されること
        # 2) ヘッダデータ置換後の古い ${OLD_TOK} が入力パターン CSV に残らないこと & $ を含むヘッダ名を事前拒否すること
        # 3) 無効 API のみ api_data の JMX でも -u / merge が拒否され、wu_targets が無効 Arguments・範囲外ポートを無視すること
        with workdir() as td:
            write_csv(td / 's.csv', [['設定キー', '設定値'], ['csv_data', 'ON'], ['csv_file', r'\\fileserver\share\data.csv'],
                                     ['excel_data', 'OFF'], ['access_token_dir', '~/'], ['access_token_file', 'access_token.txt']])
            write_csv(td / 'a.csv', [['No', 'API名', 'URL', 'メソッド', 'ヘッダ', 'リクエストボディ'],
                                     ['1', 't', 'https://a.test/t', 'POST', 'X-Tok: ${OLD_TOK}', '{"id": 1}']])
            write_csv(td / 'a_headers.csv', [['No', 'ヘッダ名', 'データファイル'], ['1', 'X-Tok', 'data/h.csv']])
            write_csv(td / 'a_patterns.csv', [['No', 'パターン名', '送信量比率(%)', 'データファイル'], ['1', 'p1', '100', 'data/p.csv']])
            for rt in RUNTIMES:
                with self.subTest(rt=rt):
                    o = td / ('o_' + rt)
                    rc, log = cli(rt, 'generate', '-i', td / 'a.csv', '-s', td / 's.csv', '-o', o)
                    self.assertEqual(rc, 0, log)
                    lx = (o / 'api_test_linux_cmd.txt').read_text(encoding='utf-8')
                    self.assertIn('    access_token.txt', lx)
                    self.assertNotIn('//fileserver/share/data.csv', lx)
                    p_csv = (o / 'data' / 'p.csv').read_text(encoding='utf-8')
                    self.assertNotIn('OLD_TOK', p_csv)
                    self.assertIn('API01_id', p_csv)

            # $ を含む可変ヘッダ名は CSV を作らず拒否
            write_csv(td / 'bad.csv', [['No', 'API名', 'URL', 'メソッド', 'ヘッダ'], ['1', 'b', 'https://a.test/b', 'GET', 'X-$Id: abc']])
            write_csv(td / 'bad_headers.csv', [['No', 'ヘッダ名', 'データファイル'], ['1', 'X-$Id', 'data/bad_h.csv']])
            for rt in RUNTIMES:
                o_bad = td / ('bad_' + rt)
                rc, log = cli(rt, 'generate', '-i', td / 'bad.csv', '-o', o_bad)
                self.assertNotEqual(rc, 0, log)
                self.assertFalse((o_bad / 'data' / 'bad_h.csv').exists())

            # 無効 API のみ api_data の JMX でも -u が拒否されること
            write_csv(td / 'dis.csv', [['No', 'API名', 'URL', 'メソッド', '有効', 'ヘッダ'], ['1', 'd', 'https://a.test/d', 'GET', 'N', 'X-Tok: v']])
            write_csv(td / 'dis_headers.csv', [['No', 'ヘッダ名', 'データファイル'], ['1', 'X-Tok', 'data/dh.csv']])
            o_dis = td / 'dis_out'
            self.assertEqual(cli('python', 'generate', '-i', td / 'dis.csv', '-o', o_dis)[0], 0)
            for rt in RUNTIMES:
                rc, log = cli(rt, 'generate', '-i', td / 'dis.csv', option(rt, 'update'), o_dis / 'api_test.jmx')
                self.assertNotEqual(rc, 0, (rt, log))

            # wu_targets: 無効 Arguments を無視し、範囲外ポート (0 / 99999) を落とすこと
            sample_jmx = (
                '<?xml version="1.0" encoding="UTF-8"?><jmeterTestPlan version="1.2"><hashTree>'
                '<TestPlan testclass="TestPlan" testname="t" enabled="true"/><hashTree>'
                '<Arguments testclass="Arguments" testname="off" enabled="false"><collectionProp name="Arguments.arguments">'
                '<elementProp name="H" elementType="Argument"><stringProp name="Argument.name">H</stringProp>'
                '<stringProp name="Argument.value">disabled.test</stringProp></elementProp></collectionProp></Arguments><hashTree/>'
                '<Arguments testclass="Arguments" testname="on" enabled="true"><collectionProp name="Arguments.arguments">'
                '<elementProp name="H" elementType="Argument"><stringProp name="Argument.name">H</stringProp>'
                '<stringProp name="Argument.value">active.test</stringProp></elementProp></collectionProp></Arguments><hashTree/>'
                '<HTTPSamplerProxy testclass="HTTPSamplerProxy" testname="s1" enabled="true">'
                '<stringProp name="HTTPSampler.domain">${H}</stringProp><stringProp name="HTTPSampler.port">99999</stringProp>'
                '<stringProp name="HTTPSampler.protocol">https</stringProp></HTTPSamplerProxy><hashTree/>'
                '<HTTPSamplerProxy testclass="HTTPSamplerProxy" testname="s2" enabled="true">'
                '<stringProp name="HTTPSampler.domain">zero.test</stringProp><stringProp name="HTTPSampler.port">0</stringProp>'
                '<stringProp name="HTTPSampler.protocol">http</stringProp></HTTPSamplerProxy><hashTree/>'
                '</hashTree></hashTree></jmeterTestPlan>\n'
            )
            targets, unresolved = core.wu_targets(sample_jmx)
            self.assertEqual([t[0] for t in targets], ['active.test', 'zero.test'])
            self.assertEqual(unresolved, [])

            # perf_data_known: RESULT_DIR / STARTUP_WAIT_SEC / API01_RATE_PH / API01_THREADS / M00_THREADS が既知扱いになること
            cfg = config(jmx_structure='perf_manual', csv_data='OFF', excel_data='OFF')
            apis = [core.normalize_api(record(no='1', url='https://a.test/1', perf_category='計測', perf_rate='3600'), 0, cfg)]
            known = core.perf_data_known(cfg, apis, '')
            for name in ('RESULT_DIR', 'STARTUP_WAIT_SEC', 'READY_COUNT', 'READY_ERROR_PCT', 'M00_THREADS', 'API01_RATE_PH', 'API01_THREADS'):
                self.assertIn(name, known)


if __name__ == '__main__':
    unittest.main()
