"""ウォームアップ（warmup/）: JMX の接続先から作る対象の一覧・generate / linux-cmd での出力・Linux 用の手順・スクリプト本体。"""
import contextlib
import http.server
import io
import os
import re
import shutil
import socket
import subprocess
import threading
import unittest

import embed_warmup
import test_parity
from support import BASH, CORE as core, POWERSHELL, ROOT, RUNTIMES, cli, quiet, workdir, write_csv

W = core.WUP
WARMUP = ROOT / 'warmup'


def sampler(domain, port='', protocol='', enabled=True, cls='HTTPSamplerProxy'):
    """HTTP リクエスト（cls='ConfigTestElement' は HTTP リクエストの既定値）の要素。"""
    return ('<%s guiclass="HttpTestSampleGui" testclass="%s" testname="x" enabled="%s">\n'
            '  <stringProp name="HTTPSampler.domain">%s</stringProp>\n  <stringProp name="HTTPSampler.port">%s</stringProp>\n'
            '  <stringProp name="HTTPSampler.protocol">%s</stringProp>\n  <stringProp name="HTTPSampler.path">/x</stringProp>\n</%s>\n'
            % (cls, cls, 'true' if enabled else 'false', core.xesc(domain), core.xesc(port), core.xesc(protocol), cls))


def udv(*pairs):
    """共通変数（User Defined Variables）の要素。"""
    items = ''.join('<elementProp name="%s" elementType="Argument"><stringProp name="Argument.name">%s</stringProp>'
                    '<stringProp name="Argument.value">%s</stringProp><stringProp name="Argument.metadata">=</stringProp>'
                    '</elementProp>\n' % (k, k, core.xesc(v)) for k, v in pairs)
    return '<Arguments testclass="Arguments" testname="v" enabled="true"><collectionProp name="Arguments.arguments">\n%s</collectionProp></Arguments>\n' % items


def jmx(*parts):
    return ('<?xml version="1.0" encoding="UTF-8"?>\n<jmeterTestPlan version="1.2" properties="5.0" jmeter="5.6.3"><hashTree>\n'
            '<TestPlan testclass="TestPlan" testname="t" enabled="true"/>\n<hashTree>\n%s</hashTree>\n</hashTree></jmeterTestPlan>\n'
            % ''.join(parts))


# 様々な書き方の接続先（共通変数・プロパティの既定値・既定値の継承・無効・決められないもの）
SAMPLE = jmx(
    udv(('PROTOCOL', '${__P(PROTOCOL,https)}'), ('HOST', '${__P(HOST,api.test)}'), ('PORT', '${__P(PORT,)}'),
        ('HOST_2', '${__P(HOST_2,b.test)}'), ('PORT_2', '${__P(PORT_2,8443)}'), ('BASE', '${HOST_2}'), ('V6', '${__P(V6,::1)}'),
        ('ESC', '${__P(ESC,c\\,d.test)}')),
    sampler('${HOST}', '${PORT}', '${PROTOCOL}'),
    sampler('${HOST}', '${PORT}', '${PROTOCOL}'),            # 同じ接続先は 1 件
    sampler('${BASE}', '${PORT_2}', 'HTTPS'),                # 共通変数の中の参照・プロトコルの大文字
    sampler('plain.test', '', ''),                           # プロトコルの既定は http（ポート 80）
    sampler('${V6}', '9000', 'http'),                        # IPv6 は [ ] で囲む
    sampler('off.test', '', 'https', enabled=False),         # 無効な HTTP リクエストは除く
    sampler('${UNKNOWN}', '', 'https'),                      # 決められないもの（一覧のコメントに書く）
    sampler('${ESC}', '', 'https'),                          # \, は , に戻す（, を含むホスト名は決められない）
    sampler('name.test', '${UNKNOWN_PORT}', 'https'),        # ポートを決められない → 名前解決だけ
    sampler('', '', ''))                                     # 接続先なし → 対象外


class TargetTests(unittest.TestCase):
    def test_targets_are_resolved_from_the_jmx_defaults(self):
        targets, unresolved = core.wu_targets(SAMPLE)
        self.assertEqual(targets, [('api.test:443', '${PROTOCOL}://${HOST}:${PORT}'), ('b.test:8443', 'HTTPS://${BASE}:${PORT_2}'),
                                   ('plain.test:80', 'http://plain.test'), ('[::1]:9000', 'http://${V6}:9000'),
                                   ('name.test', 'https://name.test:${UNKNOWN_PORT}')])
        self.assertEqual(unresolved, ['https://${UNKNOWN}', 'https://${ESC}'])
        self.assertEqual(core.wu_resolve('${ESC}', {'ESC': '${__P(ESC,c\\,d.test)}'}), 'c,d.test')

    def test_empty_fields_use_the_http_defaults(self):
        text = jmx(sampler('dflt.test', '8080', 'http', cls='ConfigTestElement'), sampler('', '', ''), sampler('x.test', '', ''))
        self.assertEqual(core.wu_targets(text), ([('dflt.test:8080', 'http://dflt.test:8080'), ('x.test:8080', 'http://x.test:8080')], []))

    def test_targets_text_is_ascii_and_readable_by_the_scripts(self):
        body = core.wu_targets_text('/tmp/load test.jmx', jmx(udv(('HOST', '${__P(HOST,a.test)}')), sampler('${HOST}', '', 'https'),
                                                             sampler('${X}', '', '')))
        body.encode('ascii')
        self.assertIn('\n\na.test:443    # https://${HOST}\n', body)
        self.assertIn('\n\n' + W['targets_unresolved'] + '\n#   http://${X}\n', body)
        self.assertIn('./warmup/warmup.sh -f warmup/load test_targets.txt', body)
        self.assertNotIn('@@', body)
        self.assertTrue(body.endswith('\n') and not body.endswith('\n\n'))
        # 対象の行以外はコメント（warmup.sh / .ps1 は # から後ろを読まない）
        active = [line.split('#', 1)[0].strip() for line in body.split('\n')]
        self.assertEqual([x for x in active if x], ['a.test:443'])
        self.assertIn('\n' + W['targets_none'] + '\n', core.wu_targets_text('a.jmx', jmx()))


class OutputTests(unittest.TestCase):
    def test_linux_cmd_force_refreshes_only_managed_warmup_files(self):
        with workdir() as td:
            for rt in RUNTIMES:
                folder = td / rt
                folder.mkdir()
                plan = folder / 'sample.jmx'
                plan.write_text(SAMPLE, encoding='utf-8')
                wd = folder / 'warmup'
                wd.mkdir()
                targets = wd / 'sample_targets.txt'
                targets.write_bytes(b'edited.test\n')
                custom = wd / 'requests.txt'
                custom.write_bytes(b'GET http://localhost/health\n')
                args = ['linux-cmd', '-t', plan, '-o', folder / 'guides']
                rc, log = cli(rt, *args)
                self.assertEqual(rc, 0, log)
                self.assertEqual(targets.read_bytes(), b'edited.test\n')
                rc, log = cli(rt, *args, '-f')
                self.assertEqual(rc, 0, log)
                self.assertIn(b'api.test:443', targets.read_bytes())
                self.assertEqual(custom.read_bytes(), b'GET http://localhost/health\n')
                self.assertEqual(plan.read_text(encoding='utf-8'), SAMPLE)

    def generate(self, td, force=False):
        out = io.StringIO()
        with quiet(), contextlib.redirect_stdout(out):
            self.assertEqual(core.cmd_generate({'input': str(td / 'api.csv'), 'out': str(td / 'out'), 'force': force}), 0)
        return out.getvalue()

    def test_generate_writes_the_warmup_files(self):
        with workdir() as td:
            write_csv(td / 'api.csv', [['URL', 'メソッド'], ['https://svc.test:8443/a', 'GET']])
            log = self.generate(td)
            wd = td / 'out' / 'warmup'
            self.assertEqual(sorted(p.name for p in wd.iterdir()), ['api_test_targets.txt', 'warmup.bat', 'warmup.ps1', 'warmup.sh'])
            self.assertEqual((wd / 'warmup.sh').read_bytes(), (WARMUP / 'warmup.sh').read_bytes().replace(b'\r\n', b'\n'))
            for name in ('warmup.bat', 'warmup.ps1'):
                self.assertEqual((wd / name).read_bytes(), (WARMUP / name).read_bytes().replace(b'\r\n', b'\n').replace(b'\n', b'\r\n'))
            if os.name != 'nt':
                self.assertTrue(os.access(str(wd / 'warmup.sh'), os.X_OK))
            self.assertIn('\nsvc.test:8443    # ', (wd / 'api_test_targets.txt').read_text(encoding='ascii'))
            self.assertIn(core.fill(W['msg']['created'], {'FILES': 'warmup/warmup.sh, warmup/warmup.bat, warmup/warmup.ps1, '
                                                                   'warmup/api_test_targets.txt'}), log)
            # 2 回目: 同じスクリプトは何も表示しない・対象の一覧（サーバの接続先に書き換えたもの）は上書きしない
            (wd / 'api_test_targets.txt').write_text('edited.test:443\n', encoding='ascii')
            log = self.generate(td)
            self.assertEqual((wd / 'api_test_targets.txt').read_text(encoding='ascii'), 'edited.test:443\n')
            self.assertIn(core.fill(W['msg']['kept'], {'FILES': 'warmup/api_test_targets.txt'}), log)
            self.assertEqual([x for x in log.split('\n') if x.startswith('[INFO]') and 'warmup/warmup.' in x], [])
            # 前の版のスクリプト（または編集したもの）は案内する。-f で作り直す
            (wd / 'warmup.sh').write_bytes(b'#!/bin/bash\necho old\n')
            log = self.generate(td)
            self.assertIn(core.fill(W['msg']['kept_old'], {'FILES': 'warmup/warmup.sh', 'VERSION': core.VERSION}), log)
            self.generate(td, force=True)
            self.assertEqual((wd / 'warmup.sh').read_bytes(), W['sh'].encode('utf-8'))
            self.assertIn('\nsvc.test:8443    # ', (wd / 'api_test_targets.txt').read_text(encoding='ascii'))

    def test_linux_cmd_runs_the_warmup_before_jmeter(self):
        with workdir() as td:
            write_csv(td / 'api.csv', [['URL', 'メソッド'], ['https://svc.test/a', 'GET']])
            self.generate(td)
            text = (td / 'out' / 'api_test_linux_cmd.txt').read_text(encoding='utf-8')
            self.assertIn('tar -czf api_test_bundle.tar.gz api_test.jmx api_test_linux_cmd.txt data warmup\n', text)
            self.assertIn("sed -i 's/\\r$//' warmup/*.sh", text)
            self.assertIn('chmod +x warmup/*.sh', text)
            for f, desc in core.wu_files('api_test'):
                self.assertRegex(text, '\n    %s +%s\n' % (f.replace('.', '\\.'), desc.replace('(', '\\(').replace(')', '\\)')))
            # 「3. 実行コマンド」: (A) ウォームアップ → (B) JMeter
            a = text.index('\n(A) ')
            self.assertLess(a, text.index('\ncd /opt/jmeter_test\nchmod +x warmup/warmup.sh\n./warmup/warmup.sh -f warmup/api_test_targets.txt\n'))
            self.assertLess(text.index('./warmup/warmup.sh -f warmup/api_test_targets.txt\n'), text.index('\n(B) '))
            self.assertLess(text.index('\n(B) '), text.index('\njmeter -n -t api_test.jmx'))
            self.assertIn('./warmup/warmup.sh -f warmup/api_test_targets.txt && jmeter -n -t ...', text)
            self.assertIn('./warmup/warmup.sh -f warmup/api_test_targets.txt && ./jmeter_api_tool.sh run -t api_test.jmx', text)
            # Git Bash には getent が無いため、Windows 用の warmup.bat を使う
            self.assertIn('./warmup/warmup.bat -TargetFile warmup/api_test_targets.txt', text)
            self.assertNotIn('@@', text)

    def test_linux_cmd_writes_the_warmup_files_next_to_the_jmx(self):
        with workdir() as td:
            write_csv(td / 'api.csv', [['URL', 'メソッド'], ['https://svc.test/a', 'GET']])
            self.generate(td)
            shutil.rmtree(str(td / 'out' / 'warmup'))
            with quiet():
                self.assertEqual(core.cmd_linux_cmd({'jmx': str(td / 'out' / 'api_test.jmx'), 'out': str(td / 'txt')}), 0)
            self.assertTrue((td / 'out' / 'warmup' / 'api_test_targets.txt').is_file())
            self.assertFalse((td / 'txt' / 'warmup').exists())
            text = (td / 'txt' / 'api_test_linux_cmd.txt').read_text(encoding='utf-8')
            self.assertIn('tar -czf api_test_bundle.tar.gz api_test.jmx data warmup\n', text)


# 対象の一覧（PowerShell 版は別の実装）が、各実装で同じになること
class ParityTests(test_parity.ParityCase):
    def test_targets_are_the_same(self):
        with workdir() as td:
            files = self.run_all(td, lambda rt, out: ['linux-cmd', '-t', out / 'sample.jmx'],
                                 prepare=lambda out: (out / 'sample.jmx').write_text(SAMPLE, encoding='utf-8'))
        targets = files['warmup/sample_targets.txt']
        self.assertIn('\napi.test:443     # ${PROTOCOL}://${HOST}:${PORT}\nb.test:8443      # ', targets)
        self.assertIn('\n#   https://${UNKNOWN}\n#   https://${ESC}\n', targets)
        self.assertIn('\n    warmup/sample_targets.txt  ', files['sample_linux_cmd.txt'])


# スクリプト本体（warmup/）と、ツールに埋め込んだ写し
class ScriptTests(unittest.TestCase):
    def test_embedded_copies_are_current(self):
        texts = embed_warmup.script_texts()
        for key in ('sh', 'bat', 'ps1'):
            self.assertEqual(W[key], texts[key], 'warmup/ の変更後は python tests/embed_warmup.py を実行してください（%s）' % key)

    def test_encodings_and_line_endings(self):
        sh = (WARMUP / 'warmup.sh').read_bytes()
        self.assertFalse(sh.startswith(b'\xef\xbb\xbf'))
        self.assertNotIn(b'\r', sh, 'warmup.sh の改行は LF（Linux で実行するため）')
        for name in ('warmup.bat', 'warmup.ps1'):
            data = (WARMUP / name).read_bytes()
            data.decode('ascii')     # Windows PowerShell 5.1 は BOM の無い .ps1 を ANSI で読むため、ASCII だけで書く
            self.assertEqual(data.count(b'\r\n'), data.count(b'\n'), name + ' の改行は CRLF')

    @unittest.skipUnless(BASH, 'bash がありません')
    def test_bash_syntax(self):
        subprocess.run([BASH, '-n', str(WARMUP / 'warmup.sh')], check=True)

    @unittest.skipUnless(POWERSHELL, 'PowerShell がありません')
    def test_powershell_syntax(self):
        script = ("$t = $null; $e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile('%s', [ref]$t, [ref]$e); "
                  "if ($e.Count) { $e | Out-String -Width 200; exit 1 }" % str(WARMUP / 'warmup.ps1').replace("'", "''"))
        result = subprocess.run([POWERSHELL, '-NoProfile', '-Command', script], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        self.assertEqual(result.returncode, 0, result.stdout.decode('utf-8', 'replace'))

    def check_runs(self, command):
        """生成した対象の一覧で、ウォームアップを実行する（OK = 0 / 接続できない = 1 / 指定の誤り = 2）。"""
        listener = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        closed = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try:
            listener.bind(('127.0.0.1', 0))
            listener.listen(5)
            closed.bind(('127.0.0.1', 0))     # listen しない = 接続を拒否されるポート
            with workdir() as td:
                for name, port, rc, word in (('ok', listener.getsockname()[1], 0, 'RESULT: OK'),
                                             ('ng', closed.getsockname()[1], 1, 'RESULT: NG')):
                    text = jmx(udv(('HOST', '${__P(HOST,127.0.0.1)}'), ('PORT', '${__P(PORT,%d)}' % port)),
                               sampler('${HOST}', '${PORT}', 'http'))
                    (td / (name + '.txt')).write_text(core.wu_targets_text(name + '.jmx', text), encoding='ascii')
                    result = subprocess.run(command(td / (name + '.txt')), stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                            stdin=subprocess.DEVNULL, timeout=120)
                    out = result.stdout.decode('utf-8', 'replace')
                    self.assertEqual(result.returncode, rc, out)
                    self.assertIn(word, out)
                    self.assertIn('127.0.0.1:%d' % port, out)
                result = subprocess.run(command(td / 'missing.txt'), stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                        stdin=subprocess.DEVNULL, timeout=120)
                self.assertEqual(result.returncode, 2, result.stdout)
        finally:
            listener.close()
            closed.close()

    @unittest.skipUnless(os.name == 'nt' and POWERSHELL, 'Windows のみ')
    def test_warmup_bat_runs_the_ps1(self):
        self.check_runs(lambda f: ['cmd.exe', '/d', '/c', str(WARMUP / 'warmup.bat'), '-MaxAttempts', '1', '-TimeoutSec', '3',
                                   '-NoFlushDns', '-TargetFile', str(f)])

    @unittest.skipUnless(os.name == 'nt' and POWERSHELL, 'Windows のみ')
    def test_warmup_ps1_usage_validation_and_commas_in_url(self):
        # 範囲外の数値・6 桁ポート・不正なターゲット（コロン 1 個・先頭ハイフン）は exit 2（利用方法の誤り）
        for extra in (['-MaxAttempts', '0', '127.0.0.1'],
                      ['-MaxAttempts', '1', '127.0.0.1:999999'],
                      ['-MaxAttempts', '1', 'dead:beef'],
                      ['-MaxAttempts', '1', '--bad-host']):
            r = subprocess.run([POWERSHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(WARMUP / 'warmup.ps1')] + extra,
                               stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=60)
            self.assertEqual(r.returncode, 2, (extra, r.stdout.decode('utf-8', 'replace')))
        # warmup.bat は --help / -? / 後ろの位置の -Help でもヘルプを返す
        for args in (['--help'], ['-?'], ['127.0.0.1', '-Help']):
            r = subprocess.run(['cmd.exe', '/d', '/c', str(WARMUP / 'warmup.bat')] + args,
                               stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=60)
            self.assertEqual(r.returncode, 0, (args, r.stdout.decode('utf-8', 'replace')))
        # TargetFile 内の URL にカンマが含まれていても分割されないこと
        listener = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try:
            listener.bind(('127.0.0.1', 0))
            listener.listen(5)
            port = listener.getsockname()[1]
            with workdir() as td:
                tf = td / 'targets.txt'
                tf.write_text('# comment\n\nhttp://127.0.0.1:%d/ok?ids=1,2\n' % port, encoding='ascii')
                r = subprocess.run(['cmd.exe', '/d', '/c', str(WARMUP / 'warmup.bat'), '-MaxAttempts', '1', '-TimeoutSec', '3',
                                    '-NoFlushDns', '-TargetFile', str(tf)],
                                   stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=60)
                out = r.stdout.decode('utf-8', 'replace')
                self.assertEqual(r.returncode, 0, out)
                self.assertIn('RESULT: OK - all 1 target(s) are ready', out)
            # -Target でカンマ区切りの複数 URL と URL クエリ内カンマが両立すること
            r2 = subprocess.run([POWERSHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(WARMUP / 'warmup.ps1'),
                                 '-MaxAttempts', '1', '-TimeoutSec', '3', '-NoFlushDns',
                                 '-Target', 'http://127.0.0.1:%d/a?ids=1,2,http://127.0.0.1:%d/b' % (port, port)],
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=60)
            out2 = r2.stdout.decode('utf-8', 'replace')
            self.assertEqual(r2.returncode, 0, out2)
            self.assertIn('RESULT: OK - all 1 target(s) are ready', out2)
        finally:
            listener.close()

    @unittest.skipUnless(BASH and shutil.which('getent') and shutil.which('timeout'), 'bash・getent・timeout がありません（Linux のみ）')
    def test_warmup_sh(self):
        self.check_runs(lambda f: [BASH, str(WARMUP / 'warmup.sh'), '-n', '1', '-t', '3', '-f', str(f)])


class _HttpHandler(http.server.BaseHTTPRequestHandler):
    """HTTP チェックの相手: /ok = 200、/echo = 本文とヘッダが期待どおりなら 200（違えば 400）、/ng = 401、/moved = 302。"""
    BODY = '{"name": "テスト \\"q\\"",\n "n": 1}'.encode('utf-8')     # 複数行・日本語・" を含む本文

    def reply(self, code, body=b'', location=None):
        self.server.paths.append((self.command, self.path))
        self.send_response(code)
        if location:
            self.send_header('Location', location)
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path == '/ok':
            self.reply(200, b'ok')
        elif self.path == '/ng':
            self.reply(401, b'{"error":"invalid_token",\n "message":"expired"}')
        elif self.path == '/moved':
            self.reply(302, location='http://127.0.0.1:%d/ok' % self.server.server_address[1])
        else:
            self.reply(404)

    def do_POST(self):
        body = self.rfile.read(int(self.headers.get('Content-Length') or 0))
        ok = (self.path == '/echo' and body == self.BODY and self.headers.get('X-Test') == 'a "quoted" value'
              and self.headers.get('Content-Type') == 'application/json')
        self.reply(200 if ok else 400, b'' if ok else b'got: ' + body)

    def log_message(self, *args):
        pass


# HTTP チェック（requests.txt）: ローカルの HTTP サーバに送り、ステータス 200 かを確認する
class HttpCheckTests(unittest.TestCase):
    def check_http(self, command):
        server = http.server.ThreadingHTTPServer(('127.0.0.1', 0), _HttpHandler)
        server.paths = []
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        port = server.server_address[1]
        base = 'http://127.0.0.1:%d' % port
        env = dict(os.environ, no_proxy='127.0.0.1,localhost', NO_PROXY='127.0.0.1,localhost')

        def run(name, text):
            path = td / name
            path.write_bytes(text.encode('utf-8'))
            del server.paths[:]
            result = subprocess.run(command(path), stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                    stdin=subprocess.DEVNULL, env=env, timeout=120)
            return result.returncode, result.stdout.decode('utf-8', 'replace')

        try:
            with workdir() as td:
                env['CURL_HOME'] = str(td)
                (td / '.curlrc').write_bytes(b'location\n')
                # 成功: GET（メソッド省略）と、ヘッダ・本文付きの POST。リクエスト先のホストはウォームアップの対象に加わる
                rc, out = run('ok.txt', '# comment\n### top\n%s/ok\n\n### post\nPOST %s/echo\nContent-Type: application/json\n'
                                        'X-Test: a "quoted" value\n\n%s\n\n' % (base, base, _HttpHandler.BODY.decode('utf-8')))
                self.assertEqual(rc, 0, out)
                self.assertIn('127.0.0.1:%d' % port, out)
                self.assertIn('--- HTTP check: 2 request(s)', out)
                self.assertRegex(out, r'\[ OK \] POST %s/echo +HTTP 200 ' % re.escape(base))
                self.assertIn('all 2 HTTP request(s) returned 200', out)
                self.assertEqual(server.paths, [('GET', '/ok'), ('POST', '/echo')])
                # curl の URL 展開で 1 行の POST が複数回送信されないこと。
                rc, out = run('literal.txt', 'POST %s/echo?range=[1-2]\n\nbody\n' % base)
                self.assertEqual(rc, 1, out)  # この URL にはテストサーバーが 400 を返す
                self.assertEqual(server.paths, [('POST', '/echo?range=[1-2]')])
                # 失敗: 200 以外・リダイレクト（追跡しない）。失敗があっても全件を送信する
                rc, out = run('ng.txt', '%s/ng\n%s/moved\nGET %s/ok\n' % (base, base, base))
                self.assertEqual(rc, 1, out)
                self.assertIn('HTTP 401 Unauthorized, expected 200', out)
                self.assertIn('response: {"error":"invalid_token", "message":"expired"}', out)
                self.assertIn('HTTP 302 Found, expected 200', out)
                self.assertIn('Location: %s/ok' % base, out)
                self.assertIn('RESULT: NG - 2 of 3 HTTP request(s) failed', out)
                self.assertEqual(server.paths, [('GET', '/ng'), ('GET', '/moved'), ('GET', '/ok')])
                # 書式の誤り（未対応のメソッド）: 終了コード 2 で、何も送信しない
                rc, out = run('bad.txt', '%s/ok\nPUT %s/ok\n' % (base, base))
                self.assertEqual(rc, 2, out)
                self.assertIn("line 2: unsupported method 'PUT'", out)
                self.assertEqual(server.paths, [])
        finally:
            server.shutdown()
            server.server_close()

    @unittest.skipUnless(os.name == 'nt' and POWERSHELL and shutil.which('curl.exe'), 'Windows（curl.exe）のみ')
    def test_warmup_bat_http_check(self):
        self.check_http(lambda f: ['cmd.exe', '/d', '/c', str(WARMUP / 'warmup.bat'), '-MaxAttempts', '1', '-TimeoutSec', '3',
                                   '-NoFlushDns', '-RequestFile', str(f)])

    @unittest.skipUnless(BASH and shutil.which('getent') and shutil.which('timeout') and shutil.which('curl'),
                         'bash・getent・timeout・curl がありません（Linux のみ）')
    def test_warmup_sh_http_check(self):
        self.check_http(lambda f: [BASH, str(WARMUP / 'warmup.sh'), '-n', '1', '-t', '3', '-r', str(f)])


if __name__ == '__main__':
    unittest.main()
