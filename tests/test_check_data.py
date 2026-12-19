"""check-data（入力データ・入力ヘッダ全行チェック + 送信量比率検定 + Excel 出力）の総合テスト。"""
import base64
import http.server
import json
import os
import re
import socketserver
import subprocess
import threading
import time
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from support import (BASH, CORE as core, POWERSHELL, PS1, ROOT, RUNTIMES, cli, comparable_files,
                     option, quiet, workdir, write_csv)


def _find_jmeter():
    env = os.environ.get('JMETER_HOME', '').strip()
    if env and (Path(env) / 'bin' / 'ApacheJMeter.jar').is_file():
        return env
    for cand in (r'C:\tools\apache-jmeter-5.6.3', r'C:\apache-jmeter-5.6.3', '/opt/apache-jmeter-5.6.3'):
        if (Path(cand) / 'bin' / 'ApacheJMeter.jar').is_file():
            return cand
    return ''


JMETER_HOME = _find_jmeter()

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}


def _xlsx_read_sheets(xlsx_path):
    """生成されたチェック結果 .xlsx の全シート文字列・スタイル XML を読み出す。"""
    out = {}
    with zipfile.ZipFile(str(xlsx_path)) as z:
        sst = []
        if 'xl/sharedStrings.xml' in z.namelist():
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            for si in root.findall('m:si', NS):
                sst.append(''.join(t.text or '' for t in si.iter('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t')))
        wb = ET.fromstring(z.read('xl/workbook.xml'))
        names = [s.get('name') for s in wb.findall('.//m:sheet', NS)]
        for idx, name in enumerate(names, 1):
            xml = z.read('xl/worksheets/sheet%d.xml' % idx)
            sroot = ET.fromstring(xml)
            rows = []
            for row in sroot.findall('.//m:sheetData/m:row', NS):
                vals = []
                for c in row.findall('m:c', NS):
                    t = c.get('t')
                    v = c.find('m:v', NS)
                    if t == 's' and v is not None and v.text is not None:
                        vals.append(sst[int(v.text)])
                    elif v is not None and v.text is not None:
                        vals.append(v.text)
                    else:
                        vals.append('')
                rows.append(vals)
            out[name] = rows
        out['_names'] = names
        out['_styles'] = z.read('xl/styles.xml').decode('utf-8')
        out['_workbook'] = z.read('xl/workbook.xml').decode('utf-8')
    return out


def _col_num(ref):
    m = re.match(r'^([A-Z]+)(\d+)$', ref)
    c = 0
    for ch in m.group(1):
        c = c * 26 + (ord(ch) - 64)
    return int(m.group(2)), c


def _audit_xlsx(tc, xlsx_path):
    """OOXML の整形式・結合セル重複なし・数式なし・Meiryo UI・指定カラーパレット・セル設定を厳格に検証する。"""
    with zipfile.ZipFile(str(xlsx_path)) as z:
        names = z.namelist()
        # 1. 全 XML パートが整形式 XML であること
        for n in names:
            if n.endswith('.xml') or n.endswith('.rels'):
                ET.fromstring(z.read(n))

        # 2. 5 シート構成と定義名
        wb = ET.fromstring(z.read('xl/workbook.xml'))
        sheets = [s.get('name') for s in wb.findall('.//m:sheet', NS)]
        tc.assertEqual(sheets, ['サマリー', '問題行・変更推奨一覧', '送信量比率チェック', '列プロファイル詳細', '実送信結果一覧'])
        def_names = [dn.get('name') for dn in wb.findall('.//m:definedName', NS)]
        tc.assertIn('_xlnm.Print_Titles', def_names)

        # 3. styles.xml: 全フォントが Meiryo UI (charset 128)、文字色・塗りつぶし色が厳格に規定色のみ
        st = ET.fromstring(z.read('xl/styles.xml'))
        allowed_font_colors = {'FF333333', 'FF1A2B4C', 'FF800020', 'FFFFFFFF'}
        allowed_fill_colors = {'FF1A2B4C', 'FFF2F2F2', 'FFF7F7F7', 'FFEBEBEB', 'FFFFFFFF'}
        fonts = st.findall('.//m:fonts/m:font', NS)
        tc.assertGreater(len(fonts), 0)
        for f in fonts:
            fname = f.find('m:name', NS)
            tc.assertIsNotNone(fname)
            tc.assertEqual(fname.get('val'), 'Meiryo UI')
            cs = f.find('m:charset', NS)
            tc.assertIsNotNone(cs)
            tc.assertEqual(cs.get('val'), '128')
            col = f.find('m:color', NS)
            tc.assertIsNotNone(col)
            tc.assertIn(col.get('rgb'), allowed_font_colors, '未許可の文字色: ' + str(col.get('rgb')))

        for fl in st.findall('.//m:fills/m:fill/m:patternFill', NS):
            if fl.get('patternType') == 'solid':
                fg = fl.find('m:fgColor', NS)
                tc.assertIsNotNone(fg)
                tc.assertIn(fg.get('rgb'), allowed_fill_colors, '未許可の塗りつぶし色: ' + str(fg.get('rgb')))

        # 4. 各シート: 数式なし・結合セル重複なし・グリッド線非表示・横向きページ設定・フッターあり
        for idx in range(1, 6):
            sroot = ET.fromstring(z.read('xl/worksheets/sheet%d.xml' % idx))
            tc.assertEqual(len(sroot.findall('.//m:f', NS)), 0, '数式セルが存在します: sheet%d' % idx)
            sv = sroot.find('.//m:sheetView', NS)
            tc.assertIsNotNone(sv)
            tc.assertEqual(sv.get('showGridLines'), '0')
            ps = sroot.find('.//m:pageSetup', NS)
            tc.assertIsNotNone(ps)
            tc.assertEqual(ps.get('orientation'), 'landscape')
            hf = sroot.find('.//m:headerFooter/m:oddFooter', NS)
            tc.assertIsNotNone(hf)
            tc.assertIn('&P', hf.text or '')
            seen = set()
            for mc in sroot.findall('.//m:mergeCells/m:mergeCell', NS):
                a, b = mc.get('ref').split(':')
                r1, c1 = _col_num(a)
                r2, c2 = _col_num(b)
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        tc.assertNotIn((r, c), seen, '結合セル重複: sheet%d (%d,%d)' % (idx, r, c))
                        seen.add((r, c))


def _make_sample_project(td, rows_p1, rows_p2, rows_p2h, api_header_rows=None, w1='33.3', w2='66.7', extra_body_json=False, single=False):
    """2パターン + ヘッダデータを持つ標準 JMX と入力 CSV 一式を生成するヘルパー（single=True はパターン 1 つ: p1.csv・100%）。"""
    body_tpl = '{"id":"${API01_id}","dt":"${API01_dt}","tag":"${API01_tag}","payload":${API01_payload}}' if extra_body_json else '{"id":"${API01_id}","dt":"${API01_dt}","tag":"${API01_tag}"}'
    write_csv(td / 'api.csv', [
        ['No', 'API名', 'メソッド', 'URL', 'ヘッダ', 'ボディ形式', 'リクエストボディ', '期待ステータス'],
        ['1', '注文登録', 'POST', 'http://127.0.0.1:${__P(PORT,8080)}/api/orders',
         'User-ID: A0001\nX-Trace-Id: T0001', 'json', body_tpl, '200'],
    ])
    write_csv(td / 'api_settings.csv', [
        ['設定キー', '設定値'],
        ['csv_data', 'OFF'],
    ])
    write_csv(td / 'api_headers.csv', [
        ['No', 'ヘッダ名', 'データファイル'],
        ['1', 'User-ID', ''],
    ])
    write_csv(td / 'api_patterns.csv', [
        ['No', '送信量比率(%)', 'データファイル', 'ヘッダデータファイル'],
        ['1', '100.0' if single else w1, 'data/p1.csv', 'data/p1.csv'],
    ] + ([] if single else [['1', w2, 'data/p2.csv', 'data/p2_h.csv']]))
    out = td / 'out'
    out.mkdir()
    rc, log = cli('python', 'generate', '-i', td / 'api.csv', '-s', td / 'api_settings.csv', '-o', out)
    assert rc == 0, log
    write_csv(out / 'data' / 'p1.csv', rows_p1, bom=False)
    if not single:
        write_csv(out / 'data' / 'p2.csv', rows_p2, bom=False)
        write_csv(out / 'data' / 'p2_h.csv', rows_p2h, bom=False)
    if api_header_rows is not None:
        write_csv(out / 'data' / 'API01_headers.csv', api_header_rows, bom=False)
    return out / 'api_test.jmx'


def _write_trace(path, records):
    lines = ['\t'.join(str(x) for x in rec) for rec in records]
    path.write_text('\n'.join(lines) + '\n', encoding='utf-8')


class _LocalTestServer:
    """テスト用のローカル HTTP サーバ（127.0.0.1 の空きポート）。"""
    def __init__(self, fail_on_uid=None):
        self.received = []
        self.fail_on_uid = fail_on_uid
        self._lock = threading.Lock()
        outer = self

        class Handler(http.server.BaseHTTPRequestHandler):
            def log_message(self, fmt, *args):
                pass

            def _handle(self):
                length = int(self.headers.get('Content-Length') or 0)
                body = self.rfile.read(length).decode('utf-8', 'replace') if length else ''
                uid = self.headers.get('User-ID', '')
                with outer._lock:
                    outer.received.append((self.command, self.path, uid, body))
                if outer.fail_on_uid and uid == outer.fail_on_uid:
                    self.send_response(500)
                    self.send_header('Content-Type', 'application/json')
                    self.end_headers()
                    self.wfile.write(b'{"error":"injected"}')
                    return
                self.send_response(200)
                self.send_header('Content-Type', 'application/json')
                self.end_headers()
                self.wfile.write(b'{"status":"ok"}')

            do_GET = _handle
            do_POST = _handle
            do_PUT = _handle
            do_DELETE = _handle

        class ThreadedServer(socketserver.ThreadingMixIn, http.server.HTTPServer):
            daemon_threads = True

        self._srv = ThreadedServer(('127.0.0.1', 0), Handler)
        self.port = self._srv.server_address[1]
        self._th = threading.Thread(target=self._srv.serve_forever, daemon=True)
        self._th.start()

    def close(self):
        self._srv.shutdown()
        self._srv.server_close()


class StatMathTests(unittest.TestCase):
    """カイ二乗上側確率 Q(df/2, chi2/2) の数値精度（Python コア・PowerShell C# エンジン双方）。"""
    # 標準統計表の臨界値: (df, chi2, expected_p)
    CASES = [
        (1, 3.841458820694124, 0.05),
        (1, 6.6348966010212145, 0.01),
        (1, 10.827566170662733, 0.001),
        (2, 5.991464547107979, 0.05),
        (2, 9.21034037197618, 0.01),
        (3, 7.814727903251179, 0.05),
        (5, 11.070497693516351, 0.05),
        (5, 15.08627246938899, 0.01),
        (1, 0.0, 1.0),
    ]

    def test_python_gammq_accuracy(self):
        for df, chi2, exp_p in self.CASES:
            with self.subTest(df=df, chi2=chi2):
                got = core.dc_gammq(df / 2.0, chi2 / 2.0)
                self.assertAlmostEqual(got, exp_p, places=6)

    @unittest.skipUnless(POWERSHELL, 'PowerShell が利用できません')
    def test_powershell_csharp_gammq_accuracy(self):
        # jmeter_api_tool.ps1 の埋め込み C# ソースを直接コンパイルして GammQ を検証（Windows PowerShell 5.1 / PowerShell 7 両対応）
        ps_script = (
            "$t = [IO.File]::ReadAllText('" + str(PS1).replace("'", "''") + "', [Text.Encoding]::UTF8); "
            "$m = [regex]::Match($t, '(?ms)\\$script:DcCSharpSource = @''\\r?\\n(.*?)\\r?\\n''@'); "
            "if ($PSVersionTable.ContainsKey('PSEdition') -and $PSVersionTable.PSEdition -eq 'Core') { "
            "  Add-Type -TypeDefinition $m.Groups[1].Value -ErrorAction Stop "
            "} else { "
            "  Add-Type -AssemblyName System.Xml,System.IO.Compression,System.IO.Compression.FileSystem; "
            "  $refs = [string[]]@(([System.Xml.XmlDocument].Assembly.Location,[System.Xml.XmlReader].Assembly.Location,"
            "  [System.IO.Compression.ZipArchive].Assembly.Location,[System.Text.RegularExpressions.Regex].Assembly.Location)|Select-Object -Unique); "
            "  Add-Type -TypeDefinition $m.Groups[1].Value -ReferencedAssemblies $refs -ErrorAction Stop "
            "}; "
            "$cases = @(@(1,3.841458820694124),@(1,6.6348966010212145),@(2,5.991464547107979),@(3,7.814727903251179),@(5,11.070497693516351)); "
            "foreach ($c in $cases) { [Console]::WriteLine([JmDataCheck.DcEngine]::GammQ($c[0]/2.0, $c[1]/2.0).ToString('R', [Globalization.CultureInfo]::InvariantCulture)) }"
        )
        res = subprocess.run([POWERSHELL, '-NoLogo', '-NoProfile', '-Command', ps_script],
                             stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
        out = res.stdout.decode('utf-8', 'replace').strip().splitlines()
        self.assertEqual(res.returncode, 0, '\n'.join(out))
        expected = [0.05, 0.01, 0.05, 0.05, 0.05]
        self.assertEqual(len(out), len(expected))
        for got_s, exp_p in zip(out, expected):
            self.assertAlmostEqual(float(got_s), exp_p, places=6)

    def test_check_data_cli_works_on_both_desktop_and_pwsh7(self):
        import shutil
        shells = []
        for name in ('powershell.exe', 'pwsh.exe', 'pwsh'):
            p = shutil.which(name)
            if p and p.lower() not in [s[1].lower() for s in shells]:
                shells.append((name, p))
        if not shells:
            self.skipTest('PowerShell が見つかりません')
        with workdir() as td:
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag']] + [['A%04d' % i, 'ID%04d' % i, '2026-11-01', 'OK'] for i in range(1, 21)]
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag']] + [['ID%04d' % i, '2026-11-01', 'OK'] for i in range(1, 21)]
            rows_p2h = [['User-ID']] + [['B%04d' % i] for i in range(1, 21)]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h, w1='50.0', w2='50.0')
            trace = td / 'data_check_trace.tsv'
            recs = (
                [[1700000000000 + k, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '0', '500', 'data/p1.csv', k, 'data/p1.csv', k, '', 0] for k in range(1, 11)] +
                [[1700000001000 + k, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '1', '500', 'data/p2.csv', k, 'data/p2_h.csv', k, '', 0] for k in range(1, 11)]
            )
            _write_trace(trace, recs)
            snapshots = {}
            for label, exe in shells:
                with self.subTest(shell=label):
                    out_dir = td / ('sh_' + label.replace('.', '_'))
                    out_dir.mkdir()
                    out_xlsx = out_dir / 'rep.xlsx'
                    res = subprocess.run(
                        [exe, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(PS1),
                         'check-data', '-t', str(jmx), '-ResultDir', str(trace), '-Calls', 'auto', '-o', str(out_xlsx), '-FailOnError'],
                        cwd=str(out_dir), stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120,
                    )
                    log = res.stdout.decode('utf-8', 'replace')
                    self.assertEqual(res.returncode, 0, '%s: %s' % (label, log))
                    self.assertTrue(out_xlsx.is_file())
                    _audit_xlsx(self, out_xlsx)
                    sh = _xlsx_read_sheets(out_xlsx)
                    self.assertIn('合格（問題なし）', '\n'.join(' '.join(r) for r in sh['サマリー']))
                    snapshots[label] = comparable_files(out_dir)['rep.xlsx']
            if len(snapshots) >= 2:
                first_k = list(snapshots.keys())[0]
                for k in list(snapshots.keys())[1:]:
                    self.assertEqual(snapshots[k], snapshots[first_k], '%s vs %s の Excel 出力が一致しません' % (first_k, k))


class FourDimensionsAndStructureTests(unittest.TestCase):
    """4 観点（文字数・文字種・データフォーマット・連番状態）＋ CSV 構造・JSON・エッジケースの検証。"""

    def test_all_four_dimensions_and_edge_cases(self):
        with workdir() as td:
            # 基準行: データ 1〜5 行目。未呼出行に各種の正常・異常ケースを配置
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag', 'API01_payload']]
            for i in range(1, 31):
                uid = 'A%04d' % i
                oid = 'Z%d' % i                       # ゼロ埋めなし連番（Z9 -> Z10 で桁数が自然に増える）
                dt = '2026-11-%02d' % ((i - 1) % 28 + 1)  # 日付（連番として誤検知してはならない）
                tag = 'ITEM-%03d' % (i % 7 + 1)
                payload = json.dumps({'code': 'C%03d' % i, 'qty': i, 'kana': 'テスト'}, ensure_ascii=False)
                # 異常注入（未呼出行のみ）
                if i == 12:
                    uid = 'Ａ００１２'                 # 全角英数字（文字種＋連番逸脱）
                elif i == 14:
                    dt = '2026-02-30'                  # 存在しない日付（データフォーマット）
                elif i == 15:
                    dt = '2026/11/15'                  # 区切り違い日付（ハイフン修正推奨）
                elif i == 16:
                    tag = ' ITEM-003 '                 # 前後空白（文字数）
                elif i == 17:
                    payload = '{"code":"C017","qty":17'  # 不正 JSON 構文
                elif i == 18:
                    payload = json.dumps({'code': 'C018', 'qty': '18', 'kana': 'ﾃｽﾄ', 'extra': 1}, ensure_ascii=False)  # 型不一致 + 余剰キー + 半角カナ
                elif i == 19:
                    payload = json.dumps({'code': 'C019', 'kana': 'テスト'}, ensure_ascii=False)  # 必須キー qty 欠落
                elif i == 20:
                    uid = 'A0025'                      # 単独逸脱（次行 A0021 で復帰）
                elif i == 22:
                    tag = ''                           # 必須列が空欄
                rows_p1.append([uid, oid, dt, tag, payload])

            # p2_h: 欠番 + 重複（上書き重複後に偽の欠番エラーが出ないことを検証）+ 逆転 + ゼロ埋め桁数不一致
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag', 'API01_payload']]
            rows_p2h = [['User-ID']]
            for i in range(1, 31):
                rows_p2.append(['P%04d' % i, '2026-11-%02d' % ((i - 1) % 28 + 1), 'TAG-01', json.dumps({'k': i})])
                if i < 15:
                    val = 'B%04d' % i
                elif i == 15:
                    val = 'B0016'  # 欠番 B0015（ここから +1 シフト）
                elif i < 20:
                    val = 'B%04d' % (i + 1)
                elif i == 20:
                    val = 'B0019'  # 重複（行18と同じ値で B0021 を上書き）-> 行21 B0022 は正常継続すべき！
                elif i == 21:
                    val = 'B0022'  # 重複直後の正常行（偽欠番が出ないこと）
                elif i == 22:
                    val = 'B0010'  # 逆転（既存の B0010 だと重複になるため未出の小さい値にする -> 下で調整）
                elif i == 25:
                    val = 'B26'    # ゼロ埋め桁数不一致
                else:
                    val = 'B%04d' % (i + 1)
                rows_p2h.append([val])
            # 行22の逆転は未出かつ前行より小さい値にするため、開始を B0101〜 にする
            rows_p2h = [['User-ID']]
            for i in range(1, 31):
                if i < 15:
                    val = 'B%04d' % (100 + i)       # B0101 .. B0114
                elif i == 15:
                    val = 'B0116'                    # 欠番 B0115
                elif i < 20:
                    val = 'B%04d' % (101 + i)       # B0117 .. B0120
                elif i == 20:
                    val = 'B0119'                    # 重複（データ18行目と同じ値で B0121 を上書き）
                elif i == 21:
                    val = 'B0122'                    # 重複の次行（シフト継続、偽欠番なし）
                elif i == 22:
                    val = 'B0050'                    # 逆転（未出かつ前行 B0122 より小）
                elif i == 23:
                    val = 'B0051'                    # 逆転後の継続（単独異常ではない）
                elif i == 24:
                    val = 'B52'                      # ゼロ埋め桁数不一致（2桁 vs 4桁）
                else:
                    val = 'B%04d' % (28 + i)
                rows_p2h.append([val])

            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h, extra_body_json=True)
            # トレース: パターン1 を 6 回（行1..6）、パターン2 を 10 回（行1..10）= 合計 16 回（必要最小件数 16）
            trace = td / 'data_check_trace.tsv'
            recs = []
            ts = 1700000000000
            for k in range(1, 7):
                recs.append([ts + k, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '0', '333', 'data/p1.csv', k, 'data/p1.csv', k, '', 0])
            for k in range(1, 11):
                recs.append([ts + 100 + k, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '1', '667', 'data/p2.csv', k, 'data/p2_h.csv', k, '', 0])
            _write_trace(trace, recs)

            with quiet():
                plan = core.dc_inspect_jmx(str(jmx), [], [], False, 'auto', 5)
                calls, src = core.dc_load_calls(plan, str(trace))
                rep = core.dc_analyze_all(plan, calls, src, alpha=0.05, min_expected=5, max_issues=10000)

            issues = rep['issues']
            # 1. API01_dt の正常な日付行で連番誤検知がないこと（行14, 15のみフォーマットエラー）
            dt_issues = [x for x in issues if x['col'] == 'API01_dt']
            self.assertEqual([(x['data_row'], x['category']) for x in dt_issues], [(14, 'データフォーマット'), (15, 'データフォーマット')])
            self.assertIn('2026-11-15', dt_issues[1]['recommend'])

            # 2. Z1..Z30 のゼロ埋めなし連番は Z9->Z10 の桁数増加で文字数エラーを出さないこと
            oid_issues = [x for x in issues if x['col'] == 'API01_id']
            self.assertEqual(oid_issues, [], 'ゼロ埋めなし連番の自然桁増で誤検知: %s' % oid_issues)

            # 3. 全角英数字 Ａ００１２ の文字種エラーと半角変換推奨値 A0012
            fw_issues = [x for x in issues if x['data_row'] == 12 and x['col'] == 'User-ID' and x['category'] == '文字種']
            self.assertEqual(len(fw_issues), 1)
            self.assertIn('A0012', fw_issues[0]['recommend'])

            # 4. 前後空白（行16）の文字数警告と除去提案
            sp_issues = [x for x in issues if x['data_row'] == 16 and x['col'] == 'API01_tag' and x['category'] == '文字数']
            self.assertEqual(len(sp_issues), 1)
            self.assertIn('ITEM-003', sp_issues[0]['recommend'])

            # 5. JSON 検査（行17構文エラー、行18型不一致・余剰キー・半角カナ、行19必須キー欠落）
            self.assertTrue(any(x['data_row'] == 17 and 'JSON 構文エラー' in x['detail'] for x in issues))
            self.assertTrue(any(x['data_row'] == 18 and x['col'] == 'API01_payload.$.qty' and '型が基準' in x['detail'] for x in issues))
            self.assertTrue(any(x['data_row'] == 18 and x['col'] == 'API01_payload.$.extra' and '存在しない JSON キー' in x['detail'] for x in issues))
            self.assertTrue(any(x['data_row'] == 18 and x['col'] == 'API01_payload.$.kana' and 'テスト' in x['recommend'] for x in issues))
            self.assertTrue(any(x['data_row'] == 19 and x['col'] == 'API01_payload.$.qty' and '欠落' in x['detail'] for x in issues))

            # 6. 単独逸脱（行20 A0025 -> A0020 を推奨し、行21 A0021 でエラーなし）
            p1_uid_seq = [x for x in issues if x['disp_path'] == 'data/p1.csv' and x['col'] == 'User-ID' and x['category'] == '連番状態']
            self.assertTrue(any(x['data_row'] == 20 and '単独で逸脱' in x['detail'] and 'A0020' in x['recommend'] for x in p1_uid_seq))
            self.assertFalse(any(x['data_row'] == 21 for x in p1_uid_seq))

            # 7. p2_h: 欠番(15)・重複(20)・重複次行(21)で偽欠番なし・逆転(22)・ゼロ埋め桁不一致(24)
            p2h_seq = [x for x in issues if x['disp_path'] == 'data/p2_h.csv' and x['category'] == '連番状態']
            self.assertTrue(any(x['data_row'] == 15 and 'B0115' in x['detail'] for x in p2h_seq))
            self.assertTrue(any(x['data_row'] == 20 and '重複' in x['detail'] and 'B0121' in x['recommend'] for x in p2h_seq))
            self.assertFalse(any(x['data_row'] == 21 for x in p2h_seq), '重複直後の行21で偽欠番が発生: %s' % p2h_seq)
            self.assertTrue(any(x['data_row'] == 22 and '逆転' in x['detail'] for x in p2h_seq))
            self.assertTrue(any(x['data_row'] == 24 and 'ゼロ埋め桁数' in x['detail'] and 'B0052' in x['recommend'] for x in p2h_seq))

            # 8. 送信量比率: 5 vs 10 (33.3% / 66.7%, N=15 >= 15) -> 問題なし（有意な差なし）
            self.assertEqual(len(rep['ratio_summaries']), 1)
            self.assertEqual(rep['ratio_summaries'][0]['verdict'], '問題なし（有意な差なし）')

    def test_csv_structure_encoding_and_header_newline(self):
        with workdir() as td:
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag'],
                       ['A0001', '1', '2026-11-01', 'X'],
                       ['A0002', '2', '2026-11-02', 'X']]
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag'], ['1', '2026-11-01', 'X'], ['2', '2026-11-02', 'X']]
            rows_p2h = [['User-ID'], ['B0001'], ['B0002']]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h)

            # p1.csv に空行・列数不一致・ヘッダ改行を混入、p2_h.csv を Shift-JIS に書き換え
            p1_path = jmx.parent / 'data' / 'p1.csv'
            p1_path.write_text(
                'User-ID,API01_id,API01_dt,API01_tag\n'
                'A0001,1,2026-11-01,X\n'
                'A0002,2,2026-11-02,X\n'
                '\n'
                'A0003,3,2026-11-03\n'
                '"A0004\nBAD",4,2026-11-04,X\n',
                encoding='utf-8'
            )
            p2h_path = jmx.parent / 'data' / 'p2_h.csv'
            p2h_path.write_bytes('User-ID\nB0001\nB0002\n日本語テスト\n'.encode('cp932'))

            trace = td / 'data_check_trace.tsv'
            _write_trace(trace, [
                [1700000000001, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '0', '333', 'data/p1.csv', 1, 'data/p1.csv', 1, '', 0],
                [1700000000002, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '0', '333', 'data/p1.csv', 2, 'data/p1.csv', 2, '', 0],
                [1700000000003, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '1', '667', 'data/p2.csv', 1, 'data/p2_h.csv', 1, '', 0],
            ])
            with quiet():
                plan = core.dc_inspect_jmx(str(jmx), [], [], False, '5', 5)
                calls, src = core.dc_load_calls(plan, str(trace))
                rep = core.dc_analyze_all(plan, calls, src)
            issues = rep['issues']
            self.assertTrue(any(x['category'] == 'CSV構造' and '空行' in x['detail'] for x in issues))
            self.assertTrue(any(x['category'] == 'CSV構造' and '列数' in x['detail'] for x in issues))
            self.assertTrue(any(x['category'] == '文字種' and 'HTTP ヘッダ値に改行' in x['detail'] for x in issues))
            self.assertTrue(any(x['category'] == 'CSV構造' and 'UTF-8 ではありません' in x['detail'] for x in issues))

    def test_zero_pad_overflow_is_notice_only(self):
        with workdir() as td:
            # 2 桁ゼロ埋め（U01..U04 が基準、U100..U102 で 3 桁へ桁あふれ）
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag']]
            for n in range(1, 103):
                rows_p1.append(['U%02d' % n, str(n), '2026-11-01', 'OK'])
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag'], ['1', '2026-11-01', 'OK']]
            rows_p2h = [['User-ID'], ['B0001']]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h, w1='100.0', w2='0.0')
            trace = td / 'data_check_trace.tsv'
            _write_trace(trace, [
                [1700000000000 + k, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '0', '1000', 'data/p1.csv', k, 'data/p1.csv', k, '', 0]
                for k in range(1, 5)  # U01 .. U04
            ])
            with quiet():
                plan = core.dc_inspect_jmx(str(jmx), [], [], False, '5', 5)
                calls, src = core.dc_load_calls(plan, str(trace))
                rep = core.dc_analyze_all(plan, calls, src)
            # U100..U102 は「注意」のみでエラー・警告 0（文字数・フォーマットでの二重計上なし）
            self.assertEqual(rep['counts']['errors'], 0)
            self.assertEqual(rep['counts']['warnings'], 0)
            self.assertEqual(rep['counts']['notices'], 3)
            self.assertEqual(rep['overall_level'], '要確認（警告・注意あり）')


class RatioCheckTests(unittest.TestCase):
    """送信量比率の統計検定（問題なし / 有意差あり / 件数未達 / 0.0% 送信検出 / 単一パターン / デバッグログ照合）。"""

    def _run_ratio_case(self, w1, w2, n1, n2, use_jtl_debug=False):
        with workdir() as td:
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag']] + [['A%04d' % i, '1', '2026-11-01', 'P1TAG'] for i in range(1, 51)]
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag']] + [['2', '2026-11-01', 'P2TAG'] for i in range(1, 51)]
            rows_p2h = [['User-ID']] + [['B%04d' % i] for i in range(1, 51)]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h, w1=w1, w2=w2)
            rdir = td / 'res'
            rdir.mkdir()
            if use_jtl_debug:
                jtl_rows = [['timeStamp', 'elapsed', 'label', 'responseCode', 'responseMessage', 'threadName', 'dataType', 'success', 'failureMessage']]
                dbg_lines = []
                for i in range(1, n1 + 1):
                    jtl_rows.append([str(1700000000000 + i), '5', 'API01_注文登録', '200', 'OK', 't1', 'text', 'true', ''])
                    dbg_lines.append('2026-11-24 10:00:00 | T1 | API01_注文登録 | POST | http://x | 200 | リクエストボディ: id=1, tag=P1TAG | リクエストヘッダ: User-ID: A%04d' % i)
                for i in range(1, n2 + 1):
                    jtl_rows.append([str(1700000001000 + i), '5', 'API01_注文登録', '200', 'OK', 't1', 'text', 'true', ''])
                    dbg_lines.append('2026-11-24 10:00:01 | T1 | API01_注文登録 | POST | http://x | 200 | リクエストボディ: id=2, tag=P2TAG | リクエストヘッダ: User-ID: B%04d' % i)
                write_csv(rdir / 'result.jtl', jtl_rows, bom=False)
                (rdir / 'debug_requests_R1.txt').write_text('\n'.join(dbg_lines) + '\n', encoding='utf-8')
            else:
                recs = []
                w1i, w2i = int(round(float(w1) * 10)), int(round(float(w2) * 10))
                for i in range(1, n1 + 1):
                    recs.append([1700000000000 + i, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '0', w1i, 'data/p1.csv', i, 'data/p1.csv', i, '', 0])
                for i in range(1, n2 + 1):
                    recs.append([1700000001000 + i, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '1', w2i, 'data/p2.csv', i, 'data/p2_h.csv', i, '', 0])
                _write_trace(rdir / 'data_check_trace.tsv', recs)
            with quiet():
                plan = core.dc_inspect_jmx(str(jmx), [], [], False, 'auto', 5)
                calls, src = core.dc_load_calls(plan, str(rdir))
                return core.dc_analyze_all(plan, calls, src, alpha=0.05, min_expected=5)

    def test_ratio_no_significant_diff(self):
        rep = self._run_ratio_case('33.3', '66.7', 10, 20)
        rs = rep['ratio_summaries'][0]
        self.assertEqual(rs['verdict'], '問題なし（有意な差なし）')
        self.assertGreaterEqual(rs['pval'], 0.05)
        self.assertNotIn('設定どおりの送信量比率です', rs['comment'])
        self.assertTrue(rep['overall_ok'])
        self.assertEqual(rep['counts']['issues_total'], 0)

    def test_ratio_significant_diff(self):
        rep = self._run_ratio_case('33.3', '66.7', 25, 5)
        rs = rep['ratio_summaries'][0]
        self.assertEqual(rs['verdict'], '問題あり（有意な差あり）')
        self.assertLess(rs['pval'], 0.05)
        self.assertFalse(rep['overall_ok'])
        self.assertTrue(any(x['category'] == '送信量比率' for x in rep['issues']))

    def test_ratio_insufficient_sample_size(self):
        rep = self._run_ratio_case('33.3', '66.7', 2, 4)  # N=6 < N_min=ceil(5/0.333)=16
        rs = rep['ratio_summaries'][0]
        self.assertEqual(rs['verdict'], '判定対象外（必要件数未達）')
        self.assertEqual(rs['n_min'], 16)
        self.assertIn('最低 16 件', rs['comment'])
        self.assertIn('件数が不足', rep['overall_msg'])

    def test_expected_count_just_below_minimum_is_not_rounded_up(self):
        rep = self._run_ratio_case('35.7', '64.3', 5, 9)
        rs = rep['ratio_summaries'][0]
        self.assertEqual(rs['n_min'], 15)
        self.assertIn('4.998', rs['comment'])
        self.assertEqual(rs['verdict'], '判定対象外（必要件数未達）')
        with workdir() as td:
            path = td / 'boundary.xlsx'
            core.dc_build_excel(rep, str(path))
            rows = _xlsx_read_sheets(path)['送信量比率チェック']
            summary = next(r for r in rows if r and rs['verdict'] in r)
            detail = next(r for r in rows if len(r) > 1 and r[1] == 'パターン1')
            self.assertAlmostEqual(float(summary[7]), 4.998)
            self.assertAlmostEqual(float(detail[7]), 4.998)

    def test_small_positive_p_value_is_not_reported_as_zero(self):
        rep = self._run_ratio_case('50', '50', 48, 2)
        rs = rep['ratio_summaries'][0]
        self.assertTrue(0 < rs['pval'] < 1e-10)
        self.assertNotIn('p=0.0000 ', rs['comment'])
        with workdir() as td:
            xlsx = td / 'small.xlsx'
            core.dc_build_excel(rep, str(xlsx))
            sheets = _xlsx_read_sheets(xlsx)
            for name, col in [('サマリー', 8), ('送信量比率チェック', 10)]:
                row = next(r for r in sheets[name] if r and r[0] == 'API01' and '問題あり（有意な差あり）' in r)
                self.assertAlmostEqual(float(row[col]) / rs['pval'], 1.0, places=5)

    def test_ratio_zero_weight_pattern_sent(self):
        rep = self._run_ratio_case('100.0', '0.0', 10, 2)
        rs = rep['ratio_summaries'][0]
        self.assertEqual(rs['verdict'], '問題あり（0.0%パターン送信検出）')
        self.assertTrue(any(x['category'] == '送信量比率' and '0.0%' in x['detail'] for x in rep['issues']))

    def test_ratio_single_pattern_ok(self):
        rep = self._run_ratio_case('100.0', '0.0', 5, 0)
        rs = rep['ratio_summaries'][0]
        self.assertEqual(rs['verdict'], '単一パターン（100.0%・問題なし）')
        self.assertTrue(rep['overall_ok'])

    def test_offline_jtl_with_debug_log_detects_skewed_ratio(self):
        rep = self._run_ratio_case('33.3', '66.7', 24, 6, use_jtl_debug=True)
        self.assertIn('デバッグログ', rep['mapping_source'])
        self.assertEqual(rep['ratio_summaries'][0]['verdict'], '問題あり（有意な差あり）')

    def test_unidentifiable_and_partial_jtl_never_fabricates_ratio_pass(self):
        """トレース・対応デバッグログなしの複数パターン JTL は SWRR で捏造せず「判定不能」とし、部分一致も合否断定しない。"""
        with workdir() as td:
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag']] + [['A%04d' % i, '1', '2026-11-01', 'P1TAG'] for i in range(1, 31)]
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag']] + [['2', '2026-11-01', 'P2TAG'] for i in range(1, 31)]
            rows_p2h = [['User-ID']] + [['B%04d' % i] for i in range(1, 31)]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h, w1='50.0', w2='50.0')
            # p1.csv に CSV 構造エラー（空行）を 1 件入れて、判定不能時でも CSV 構造検査が継続されることを確認
            p1_path = jmx.parent / 'data' / 'p1.csv'
            p1_path.write_text(p1_path.read_text(encoding='utf-8') + '\n', encoding='utf-8')

            # Case 1: 20 件成功 JTL のみ（トレースなし・デバッグログなし）
            rdir_none = td / 'res_none'
            rdir_none.mkdir()
            jtl_rows = [['timeStamp', 'elapsed', 'label', 'responseCode', 'responseMessage', 'threadName', 'dataType', 'success', 'failureMessage']]
            for i in range(1, 21):
                jtl_rows.append([str(1700000000000 + i), '5', 'API01_注文登録', '200', 'OK', 't1', 'text', 'true', ''])
            write_csv(rdir_none / 'result.jtl', jtl_rows, bom=False)

            comp = {}
            for rt in RUNTIMES:
                out_dir = td / ('none_' + rt)
                out_dir.mkdir()
                out_xlsx = out_dir / 'rep.xlsx'
                rc, log = cli(rt, 'check-data', '-t', jmx, option(rt, 'result-dir'), rdir_none,
                              option(rt, 'calls'), 'auto', '-o', out_xlsx, option(rt, 'fail-on-error'), cwd=out_dir)
                self.assertEqual(rc, 2, '%s: %s' % (rt, log))
                self.assertIn('判定不能（パターン未特定）', log)
                self.assertIn('総呼出 20 件 / 特定 0 件 / 不明 20 件', log)
                _audit_xlsx(self, out_xlsx)
                sh = _xlsx_read_sheets(out_xlsx)
                s1 = '\n'.join(' '.join(r) for r in sh['サマリー'])
                s2 = '\n'.join(' '.join(r) for r in sh['問題行・変更推奨一覧'])
                s3 = '\n'.join(' '.join(r) for r in sh['送信量比率チェック'])
                s5 = '\n'.join(' '.join(r) for r in sh['実送信結果一覧'])
                self.assertIn('判定不能（パターン未特定）', s1)
                self.assertIn('CSV構造', s2)
                self.assertIn('判定不能（パターン未特定）', s3)
                s3_rows = sh['送信量比率チェック']
                api_row = [r for r in s3_rows if len(r) >= 14 and r[0] == 'API01'][0]
                self.assertEqual(api_row[3], '20')
                self.assertEqual(api_row[4], '0')
                self.assertEqual(api_row[5], '20')
                self.assertEqual(api_row[8], '-')
                self.assertEqual(api_row[10], '-')
                self.assertEqual(api_row[12], '判定不能（パターン未特定）')
                s3_data = '\n'.join(' '.join(r) for r in s3_rows[4:])
                self.assertNotIn('問題なし（有意な差なし）', s3_data)
                self.assertIn('特定不能', s5)
                comp[rt] = comparable_files(out_dir)['rep.xlsx']
            for rt in RUNTIMES[1:]:
                self.assertEqual(comp[rt], comp[RUNTIMES[0]], '%s vs %s' % (RUNTIMES[0], rt))

            # Case 2: 20 件 JTL に対し整合するデバッグログが 10 件のみ（部分特定 → 合否断定しない）
            rdir_part = td / 'res_partial'
            rdir_part.mkdir()
            write_csv(rdir_part / 'result_RUNP.jtl', jtl_rows, bom=False)
            dbg_lines = [
                '2026-11-24 10:00:00 | OK | API01_注文登録 | POST http://x | ステータス: 200 | レスポンスメッセージ: OK | リクエストボディ: id=1, tag=P1TAG | リクエストヘッダ: User-ID: A%04d' % i
                for i in range(1, 11)
            ]
            (rdir_part / 'debug_requests_RUNP.txt').write_text('\n'.join(dbg_lines) + '\n', encoding='utf-8')
            for rt in RUNTIMES:
                out_dir = td / ('part_' + rt)
                out_dir.mkdir()
                out_xlsx = out_dir / 'rep.xlsx'
                rc, log = cli(rt, 'check-data', '-t', jmx, option(rt, 'result-dir'), rdir_part,
                              '-o', out_xlsx, option(rt, 'fail-on-error'), cwd=out_dir)
                self.assertEqual(rc, 2, '%s: %s' % (rt, log))
                self.assertIn('判定不能（一部パターン未特定）', log)
                self.assertIn('総呼出 20 件 / 特定 10 件 / 不明 10 件', log)
                sh = _xlsx_read_sheets(out_xlsx)
                s3_rows = sh['送信量比率チェック']
                # API 総合判定行の p 値が '-' であること
                api_row = [r for r in s3_rows if len(r) >= 14 and r[0] == 'API01'][0]
                self.assertEqual(api_row[3], '20')
                self.assertEqual(api_row[4], '10')
                self.assertEqual(api_row[5], '10')
                self.assertEqual(api_row[10], '-')
                self.assertEqual(api_row[12], '判定不能（一部パターン未特定）')

    def test_debug_log_pairing_isolation_by_run_id_and_alignment(self):
        """他 RUN_ID のデバッグログ・複数ログ・不整合ログを誤対応付けしないことを検証する。"""
        with workdir() as td:
            # パターン 2 のデータ行は API01_id で区別できる（101～130）。対応付けたデバッグログの送信値が 1 行だけに一致し、
            # その行が基準行になる（行を区別できないデータでは基準行が無く、警告になる: RowEvidenceTests）
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag']] + [['A%04d' % i, '1', '2026-11-01', 'P1TAG'] for i in range(1, 31)]
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag']] + [['%d' % (100 + i), '2026-11-01', 'P2TAG'] for i in range(1, 31)]
            rows_p2h = [['User-ID']] + [['B%04d' % i] for i in range(1, 31)]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h, w1='50.0', w2='50.0')

            jtl_rows = [['timeStamp', 'elapsed', 'label', 'responseCode', 'responseMessage', 'threadName', 'dataType', 'success', 'failureMessage']]
            for i in range(1, 21):
                jtl_rows.append([str(1700000000000 + i), '5', 'API01_注文登録', '200', 'OK', 't1', 'text', 'true', ''])
            dbg_p1_all = [
                '2026-11-24 10:00:00 | OK | API01_注文登録 | POST http://x | ステータス: 200 | レスポンスメッセージ: OK | リクエストボディ: id=1, tag=P1TAG | リクエストヘッダ: User-ID: A%04d' % i
                for i in range(1, 21)
            ]
            dbg_balanced = [
                '2026-11-24 10:00:00 | OK | API01_注文登録 | POST http://x | ステータス: 200 | レスポンスメッセージ: OK | リクエストボディ: id=%d, tag=%s | リクエストヘッダ: User-ID: %s%04d'
                % (1 if i <= 10 else 100 + i, 'P1TAG' if i <= 10 else 'P2TAG', 'A' if i <= 10 else 'B', i)
                for i in range(1, 21)
            ]

            # 1) result_RUNA.jtl + debug_requests_RUNB.txt のみ → 誤ペアリング禁止（判定不能）
            d1 = td / 'other_id_only'
            d1.mkdir()
            write_csv(d1 / 'result_RUNA.jtl', jtl_rows, bom=False)
            (d1 / 'debug_requests_RUNB.txt').write_text('\n'.join(dbg_p1_all) + '\n', encoding='utf-8')
            for rt in RUNTIMES:
                rc, log = cli(rt, 'check-data', '-t', jmx, option(rt, 'result-dir'), d1 / 'result_RUNA.jtl',
                              '-o', td / ('o1_%s.xlsx' % rt), option(rt, 'fail-on-error'))
                self.assertEqual(rc, 2, '%s: %s' % (rt, log))
                self.assertIn('判定不能（パターン未特定）', log)

            # 2) result_RUNA.jtl + debug_requests_RUNA.txt（均衡）+ debug_requests_RUNB.txt（偏り）
            #    RUNB の有無で結果が変わらないこと（常に RUNA とだけ対応付けられる）
            d2 = td / 'multi_id'
            d2.mkdir()
            write_csv(d2 / 'result_RUNA.jtl', jtl_rows, bom=False)
            (d2 / 'debug_requests_RUNA.txt').write_text('\n'.join(dbg_balanced) + '\n', encoding='utf-8')
            (d2 / 'debug_requests_RUNB.txt').write_text('\n'.join(dbg_p1_all) + '\n', encoding='utf-8')
            for rt in RUNTIMES:
                rc, log = cli(rt, 'check-data', '-t', jmx, option(rt, 'result-dir'), d2 / 'result_RUNA.jtl',
                              '-o', td / ('o2a_%s.xlsx' % rt), option(rt, 'fail-on-error'))
                self.assertEqual(rc, 0, '%s: %s' % (rt, log))
                self.assertIn('問題なし（有意な差なし）', log)
            (d2 / 'debug_requests_RUNB.txt').unlink()
            for rt in RUNTIMES:
                rc, log = cli(rt, 'check-data', '-t', jmx, option(rt, 'result-dir'), d2 / 'result_RUNA.jtl',
                              '-o', td / ('o2b_%s.xlsx' % rt), option(rt, 'fail-on-error'))
                self.assertEqual(rc, 0, '%s: %s' % (rt, log))
                self.assertIn('問題なし（有意な差なし）', log)

            # 3) result.jtl + 複数の debug_requests_*.txt → 一意に決まらないため対応付けない
            d3 = td / 'ambig_result'
            d3.mkdir()
            write_csv(d3 / 'result.jtl', jtl_rows, bom=False)
            (d3 / 'debug_requests_R1.txt').write_text('\n'.join(dbg_balanced) + '\n', encoding='utf-8')
            (d3 / 'debug_requests_R2.txt').write_text('\n'.join(dbg_p1_all) + '\n', encoding='utf-8')
            for rt in RUNTIMES:
                rc, log = cli(rt, 'check-data', '-t', jmx, option(rt, 'result-dir'), d3,
                              '-o', td / ('o3_%s.xlsx' % rt), option(rt, 'fail-on-error'))
                self.assertEqual(rc, 2, '%s: %s' % (rt, log))
                self.assertIn('判定不能（パターン未特定）', log)

            # 4) 同一 ID だがステータスコード不整合（JTL は 200 OK、debug は 500 NG）→ 整合性検証で棄却
            d4 = td / 'misaligned'
            d4.mkdir()
            write_csv(d4 / 'result_RUNX.jtl', jtl_rows, bom=False)
            dbg_bad = [line.replace('| OK |', '| NG |').replace('ステータス: 200', 'ステータス: 500') for line in dbg_balanced]
            (d4 / 'debug_requests_RUNX.txt').write_text('\n'.join(dbg_bad) + '\n', encoding='utf-8')
            for rt in RUNTIMES:
                rc, log = cli(rt, 'check-data', '-t', jmx, option(rt, 'result-dir'), d4 / 'result_RUNX.jtl',
                              '-o', td / ('o4_%s.xlsx' % rt), option(rt, 'fail-on-error'))
                self.assertEqual(rc, 2, '%s: %s' % (rt, log))
                self.assertIn('判定不能（パターン未特定）', log)


_JTL_HEAD = ['timeStamp', 'elapsed', 'label', 'responseCode', 'responseMessage', 'threadName', 'dataType', 'success', 'failureMessage']


def _jtl_row(k, ok=True):
    return [str(1700000000000 + k), '5', 'API01_注文登録', '200' if ok else '500', 'OK' if ok else 'Internal Server Error', 't1', 'text',
            'true' if ok else 'false', '' if ok else 'injected']


def _dbg_line(body, hdr, ok=True):
    # D01（デバッグログ）と同じ形式の 1 行
    return ('2026-11-24 10:00:00.000 | %s | API01_注文登録 | POST http://x | ステータス: %s | レスポンスメッセージ: %s | リクエストボディ: %s | リクエストヘッダ: %s'
            % ('OK' if ok else 'NG', '200' if ok else '500', 'OK' if ok else 'Internal Server Error', body, hdr))


def _sheet_rows(sh, name, first_col):
    """シートの表のうち、B 列（_xlsx_read_sheets の 0 列目）が first_col に合う行。"""
    return [r for r in sh[name] if r and first_col(r[0])]


class RowEvidenceTests(unittest.TestCase):
    """トレースの無い JTL で、呼出の順から行番号を作らないこと（パターンの根拠と行の根拠を分ける）。
    区分: trace（トレース）/ debug-row（送信値がデータ行 1 行だけに一致）/ debug-pattern（パターンだけ分かる）/ unknown。
    Python・PowerShell（C#）・bash の Excel が一致し、区分ごとの件数・p 値の空欄・基準行の有無が同じであること。"""

    def _run_all(self, td, jmx, src, tag, expect_rc):
        """全ランタイムで check-data（オフライン）を実行し、{ランタイム: (ログ, シート)} を返す。Excel の XML は全ランタイムで一致すること。"""
        out = {}
        comp = {}
        for rt in RUNTIMES:
            out_dir = td / ('%s_%s' % (tag, rt))
            out_dir.mkdir()
            xlsx = out_dir / 'rep.xlsx'
            rc, log = cli(rt, 'check-data', '-t', jmx, option(rt, 'result-dir'), src, '-o', xlsx, option(rt, 'fail-on-error'), cwd=out_dir)
            if expect_rc is not None:
                self.assertEqual(rc, expect_rc, '%s: %s' % (rt, log))
            _audit_xlsx(self, xlsx)
            out[rt] = (log, _xlsx_read_sheets(xlsx))
            comp[rt] = comparable_files(out_dir)['rep.xlsx']
        for rt in RUNTIMES[1:]:
            self.assertEqual(comp[rt], comp[RUNTIMES[0]], '%s と %s の Excel が一致しません（%s）' % (RUNTIMES[0], rt, tag))
        return out

    @staticmethod
    def _file_rows(sh):
        # サマリーのファイル別の表: {対象ファイル: 行}（列: API, API名, 種別, パターン, ファイル, 総行数, OK, NG, 未呼出, 構造, 文字数, 文字種, 形式, 連番, 判定）
        return dict((r[4], r) for r in sh['サマリー'] if len(r) >= 15 and r[0] == 'API01' and r[4].startswith('data/'))

    @staticmethod
    def _call_log(sh):
        # 実送信結果一覧: [(選択パターン, 対応根拠, データ行, ヘッダ行)]
        return [(r[6], r[7], r[9], r[11]) for r in sh['実送信結果一覧'] if len(r) >= 12 and r[1] == 'API01']

    @staticmethod
    def _issues(sh):
        # 問題行・変更推奨一覧の行（No, 重要度, 区分, API, 種別, ファイル, データ行, CSV行, 列, 基準, 値, 内容, 推奨）
        return [r for r in sh['問題行・変更推奨一覧'] if len(r) >= 13 and r[0].isdigit()]

    def test_two_patterns_plain_jtl_fabricates_neither_ratio_nor_rows(self):
        """パターン 2 つ・トレースもデバッグログも無い成功 JTL: 比率は判定不能、行は特定しない（未呼出行の乖離 0 件）、合格にしない。"""
        with workdir() as td:
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag']] + [['A%04d' % i, 'ID%04d' % i, '2026-11-01', 'OK'] for i in range(1, 21)]
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag']] + [['ID%04d' % i, '2026-11-01', 'OK'] for i in range(1, 21)]
            rows_p2h = [['User-ID']] + [['B%04d' % i] for i in range(1, 21)]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h, w1='50.0', w2='50.0')
            rdir = td / 'res'
            rdir.mkdir()
            write_csv(rdir / 'result.jtl', [_JTL_HEAD] + [_jtl_row(k) for k in range(1, 21)], bom=False)
            for rt, (log, sh) in self._run_all(td, jmx, rdir, 'two', 2).items():
                with self.subTest(rt=rt):
                    self.assertIn('判定不能（パターン未特定）', log)
                    self.assertIn('使用行の根拠     : トレース 0 件 ／ デバッグログ行一致 0 件 ／ パターンのみ 0 件 ／ 根拠なし 20 件', log)
                    self.assertIn('要確認（警告・注意あり）', '\n'.join(' '.join(r) for r in sh['サマリー']))
                    files = self._file_rows(sh)
                    self.assertEqual(sorted(files), ['data/p1.csv', 'data/p2.csv', 'data/p2_h.csv'])
                    for f, r in files.items():
                        self.assertEqual((r[6], r[7], r[14]), ('0', '0', '基準行なし（行未特定）'), f)
                        self.assertEqual(r[10:14], ['0', '0', '0', '0'], f)
                    issues = self._issues(sh)
                    self.assertFalse([r for r in issues if len(r) > 2 and r[2] in ('文字数', '文字種', 'データフォーマット', '連番状態')])
                    self.assertTrue(all(x[1] == '特定不能' and x[2] == '-' for x in self._call_log(sh)), self._call_log(sh))
                    api_row = [r for r in sh['送信量比率チェック'] if len(r) >= 14 and r[0] == 'API01'][0]
                    self.assertEqual((api_row[4], api_row[5], api_row[10]), ('0', '20', '-'))

    def test_single_pattern_plain_jtl_does_not_take_rows_from_call_order(self):
        """パターン 1 つ・データ 10 行・JTL 3 件（トレース・デバッグログなし）: 比率は単一パターン（100%）でよいが、行 1～3 を基準にしない。
        行 1～3 だけ形式が違うデータで、呼出の順から行 1～3 を基準にすると行 4～10 がすべて「乖離」になる。"""
        with workdir() as td:
            rows = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag']]
            for i in range(1, 11):
                rows.append(['U%03d' % i if i <= 3 else 'USER-%05d' % i, 'ID%04d' % i, '2026-11-%02d' % i, 'OK'])
            jmx = _make_sample_project(td, rows, None, None, single=True)
            rdir = td / 'res'
            rdir.mkdir()
            write_csv(rdir / 'result.jtl', [_JTL_HEAD] + [_jtl_row(k) for k in range(1, 4)], bom=False)
            for rt, (log, sh) in self._run_all(td, jmx, rdir, 'single', 2).items():
                with self.subTest(rt=rt):
                    self.assertIn('単一パターン（100.0%・問題なし）', log)
                    self.assertIn('根拠なし 3 件', log)
                    files = self._file_rows(sh)
                    self.assertEqual(list(files), ['data/p1.csv'])
                    r = files['data/p1.csv']
                    self.assertEqual((r[5], r[6], r[7], r[14]), ('10', '0', '0', '基準行なし（行未特定）'))
                    issues = self._issues(sh)
                    self.assertFalse([x for x in issues if len(x) > 2 and x[2] in ('文字数', '文字種', 'データフォーマット', '連番状態')], issues)
                    warn = [x for x in issues if len(x) > 10 and x[1] == '警告' and x[2] == 'API実行エラー']
                    self.assertEqual([x[10] for x in warn], ['行の特定 0 件（行未特定 3 件）'])
                    self.assertEqual(self._call_log(sh), [('パターン1 (100.0%)', '単一パターン（行未特定）', '-', '-')] * 3)
                    self.assertIn('使用したパターン・データ行の記録なし', '\n'.join(' '.join(x) for x in sh['サマリー']))

    def test_debug_log_rows_only_when_sent_values_match_one_row(self):
        """同一実行のデバッグログ: 送信値が 1 行だけに一致した呼出だけ、その行が基準行になる（debug-row）。2 行以上に一致した呼出は
        比率に数えるが行にはしない（debug-pattern）。一致しない呼出・デバッグログの無い呼出は不明（unknown）。行を特定できない失敗は API ごとに示す。
        トレースの実測（trace）は従来どおり、行がそのまま基準行になる。"""
        with workdir() as td:
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag']] + [['A%04d' % i, 'ID%04d' % i, '2026-11-01', 'OK'] for i in range(1, 21)]
            # パターン 2: 行 1・2 は同じ値（送信値が 2 行に一致する）、行 3 以降は値で区別できる
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag']] + [['P2-%04d' % max(i, 2), '2026-11-01', 'OK'] for i in range(1, 21)]
            rows_p2h = [['User-ID']] + [['B%04d' % i] for i in range(1, 21)]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h, w1='50.0', w2='50.0')
            rdir = td / 'res'
            rdir.mkdir()
            write_csv(rdir / 'result_R1.jtl', [_JTL_HEAD] + [_jtl_row(k, ok=(k != 5)) for k in range(1, 6)], bom=False)
            (rdir / 'debug_requests_R1.txt').write_text('\n'.join([
                '# デバッグログ（1 リクエスト 1 行）',
                _dbg_line('id=ID0002, dt=2026-11-01, tag=OK', 'User-ID: A0002, X-Trace-Id: T0001'),     # パターン 1 の行 2 だけ → debug-row
                _dbg_line('id=P2-0002, dt=2026-11-01, tag=OK', 'User-ID: B0001, X-Trace-Id: T0001'),    # パターン 2 の行 1・2 → debug-pattern
                _dbg_line('id=ID0007, dt=2026-11-01, tag=OK', 'User-ID: A0007, X-Trace-Id: T0001'),     # パターン 1 の行 7 だけ → debug-row
                _dbg_line('id=NOPE, dt=2026-11-01, tag=OK', 'User-ID: A0003, X-Trace-Id: T0001'),       # どの行にも一致しない → unknown
            ]) + '\n', encoding='utf-8')                                                                      # 5 件目（失敗）はログなし → unknown
            for rt, (log, sh) in self._run_all(td, jmx, rdir, 'dbg', 2).items():
                with self.subTest(rt=rt):
                    self.assertIn('使用行の根拠     : トレース 0 件 ／ デバッグログ行一致 2 件 ／ パターンのみ 1 件 ／ 根拠なし 2 件', log)
                    self.assertIn('判定不能（一部パターン未特定）（総呼出 5 件 / 特定 3 件 / 不明 2 件）', log)
                    self.assertEqual(self._call_log(sh), [
                        ('パターン1 (50.0%)', 'デバッグログ照合（行一致）', '2', '2'),
                        ('パターン2 (50.0%)', 'デバッグログ照合（パターンのみ・行未特定）', '-', '-'),
                        ('パターン1 (50.0%)', 'デバッグログ照合（行一致）', '7', '7'),
                        ('特定不能', '特定不能', '-', '-'),
                        ('特定不能', '特定不能', '-', '-'),
                    ])
                    files = self._file_rows(sh)
                    self.assertEqual((files['data/p1.csv'][6], files['data/p1.csv'][7]), ('2', '0'))
                    for f in ('data/p2.csv', 'data/p2_h.csv'):
                        self.assertEqual((files[f][6], files[f][14]), ('0', '基準行なし（行未特定）'), f)
                    # 比率: 行一致 2 件（パターン 1）とパターンのみ 1 件（パターン 2）を観測度数に数え、p 値は空欄
                    ratio = sh['送信量比率チェック']
                    api_row = [r for r in ratio if len(r) >= 14 and r[0] == 'API01'][0]
                    self.assertEqual((api_row[3], api_row[4], api_row[5], api_row[10]), ('5', '3', '2', '-'))
                    pat_rows = [r for r in ratio if len(r) >= 9 and r[0] == 'API01' and r[1].startswith('パターン')]
                    self.assertEqual([(r[1], r[8]) for r in pat_rows], [('パターン1', '2'), ('パターン2', '1')])
                    # 行を特定できない失敗（5 件目）は、API ごとの 1 件のエラー
                    err = [x for x in self._issues(sh) if len(x) > 10 and x[1] == 'エラー' and x[2] == 'API実行エラー']
                    self.assertEqual([(x[4], x[6], x[10]) for x in err], [('実送信結果', '-', '失敗 1 件（例: HTTP 500 Internal Server Error / injected）')])
                    self.assertIn('デバッグログ照合 + JTL（result_R1.jtl / debug_requests_R1.txt、行一致 2 件・パターンのみ 1 件・根拠なし 2 件）',
                                  '\n'.join(' '.join(x) for x in sh['サマリー']))

            # トレース（trace）: 記録された行がそのまま基準行（コンソールに区分の行を出さない）
            trace = td / 'data_check_trace.tsv'
            _write_trace(trace, [
                [1700000000000 + k, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '0', '500', 'data/p1.csv', k, 'data/p1.csv', k, '', 0] for k in (1, 2)
            ] + [[1700000000100, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '1', '500', 'data/p2.csv', 3, 'data/p2_h.csv', 3, '', 0]])
            for rt, (log, sh) in self._run_all(td, jmx, trace, 'trace', None).items():
                with self.subTest(rt=rt, src='trace'):
                    self.assertNotIn('使用行の根拠', log)
                    self.assertEqual(self._call_log(sh), [('パターン1 (50.0%)', 'トレース実測', '1', '1'), ('パターン1 (50.0%)', 'トレース実測', '2', '2'),
                                                          ('パターン2 (50.0%)', 'トレース実測', '3', '3')])
                    files = self._file_rows(sh)
                    self.assertEqual([files[f][6] for f in ('data/p1.csv', 'data/p2.csv', 'data/p2_h.csv')], ['2', '1', '1'])

    def test_debug_items_parsing_is_the_same_in_python_and_csharp(self):
        """デバッグログの項目の分解（値の中の「, 」・*** に伏せたヘッダ・省略された長い値・""）と、データの値の 1 行表記。"""
        cases = [('id=1, note=a, b, c, tag=X', '='), ('User-ID: A1, Accept: text/html, application/json, Authorization: ***', ': '),
                 ('BODY={"x":1}', '='), ('なし', '='), ('v=""', '='), ('long=' + 'x' * 300 + '…（全 400 文字）', '=')]
        py = [[n, core.dc_debug_value(v, sep == ': ')] for text, sep in cases for n, v in core.dc_debug_items(text, sep)]
        self.assertEqual(py, [['id', '1'], ['note', 'a, b, c'], ['tag', 'X'], ['User-ID', 'A1'], ['Accept', 'text/html, application/json'],
                              ['Authorization', None], ['BODY', '{"x":1}'], ['v', ''], ['long', None]])
        self.assertEqual(core.dc_debug_norm('a\r\nb\tc', False), 'a\\nb c')
        self.assertEqual(core.dc_debug_norm(' A1 \t', True), 'A1')
        if not POWERSHELL:
            self.skipTest('PowerShell が利用できません')
        ps_lines = [
            "$t = [IO.File]::ReadAllText('" + str(PS1).replace("'", "''") + "', [Text.Encoding]::UTF8)",
            "$m = [regex]::Match($t, '(?ms)\\$script:DcCSharpSource = @''\\r?\\n(.*?)\\r?\\n''@')",
            "$src = $m.Groups[1].Value.Replace('static List<string[]> DebugItems(', 'public static List<string[]> DebugItems(')"
            ".Replace('static string DebugValue(', 'public static string DebugValue(').Replace('static string DebugNorm(', 'public static string DebugNorm(')",
            "if ($PSVersionTable.ContainsKey('PSEdition') -and $PSVersionTable.PSEdition -eq 'Core') { Add-Type -TypeDefinition $src -ErrorAction Stop } else {",
            "  Add-Type -AssemblyName System.Xml,System.IO.Compression,System.IO.Compression.FileSystem",
            "  $refs = [string[]]@(([System.Xml.XmlDocument].Assembly.Location,[System.Xml.XmlReader].Assembly.Location,"
            "[System.IO.Compression.ZipArchive].Assembly.Location,[System.Text.RegularExpressions.Regex].Assembly.Location)|Select-Object -Unique)",
            "  Add-Type -TypeDefinition $src -ReferencedAssemblies $refs -ErrorAction Stop }",
            "$cases = @(" + ','.join("@('%s','%s')" % (t.replace("'", "''"), s) for t, s in cases) + ")",
            "$out = New-Object System.Collections.Generic.List[object]",
            "foreach ($c in $cases) { foreach ($it in [JmDataCheck.DcEngine]::DebugItems($c[0], $c[1])) { $out.Add(@($it[0], [JmDataCheck.DcEngine]::DebugValue($it[1], ($c[1] -eq ': ')))) } }",
            '$out.Add(@([JmDataCheck.DcEngine]::DebugNorm("a`r`nb`tc", $false), [JmDataCheck.DcEngine]::DebugNorm(" A1 `t", $true)))',
        ]
        with workdir() as td:
            res_path = td / 'items.json'
            script = td / 'parse.ps1'
            ps_lines.append("[IO.File]::WriteAllText('" + str(res_path).replace("'", "''") + "', (ConvertTo-Json -InputObject $out.ToArray() -Depth 3 -Compress), "
                            "(New-Object Text.UTF8Encoding($false)))")
            script.write_bytes(b'\xef\xbb\xbf' + '\r\n'.join(ps_lines).encode('utf-8'))
            res = subprocess.run([POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(script)],
                                 stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
            self.assertEqual(res.returncode, 0, res.stdout.decode('utf-8', 'replace'))
            got = json.loads(res_path.read_text(encoding='utf-8'))
            self.assertEqual(got[:-1], py)
            self.assertEqual(got[-1], ['a\\nb c', 'A1'])


class ParityAndExcelAuditTests(unittest.TestCase):
    """Python / PowerShell / bash の 3 実装間で Excel XML が完全一致し、指定スタイルを満たすことを検証。"""

    def test_three_runtime_excel_parity_and_styling_audit(self):
        with workdir() as td:
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag', 'API01_payload']]
            for i in range(1, 21):
                uid = 'Ａ００１０' if i == 10 else ('A%04d' % i)
                dt = '2026-02-30' if i == 12 else ('2026-11-%02d' % i)
                pl = '{"code":"C%03d","qty":%d}' % (i, i)
                if i == 15:
                    pl = '{"code":"C015","qty":"bad"}'
                rows_p1.append([uid, 'Z%d' % i, dt, 'OK', pl])
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag', 'API01_payload']] + [['P%04d' % i, '2026-11-%02d' % i, 'OK', '{"k":1}'] for i in range(1, 21)]
            rows_p2h = [['User-ID']] + [['B%04d' % (i if i < 12 else i + 1)] for i in range(1, 21)]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h, extra_body_json=True)
            trace = td / 'data_check_trace.tsv'
            recs = (
                [[1700000000000 + k, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '0', '333', 'data/p1.csv', k, 'data/p1.csv', k, '', 0] for k in range(1, 6)] +
                [[1700000001000 + k, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '1', '667', 'data/p2.csv', k, 'data/p2_h.csv', k, '', 0] for k in range(1, 11)]
            )
            _write_trace(trace, recs)

            results = {}
            for rt in RUNTIMES:
                out = td / ('rt_' + rt)
                out.mkdir()
                out_xlsx = out / 'report.xlsx'
                rc, log = cli(rt, 'check-data', '-t', jmx,
                              option(rt, 'result-dir'), trace,
                              option(rt, 'calls'), 'auto',
                              '-o', out_xlsx,
                              option(rt, 'base64'),
                              option(rt, 'fail-on-error'),
                              cwd=out)
                self.assertEqual(rc, 2, '%s: %s' % (rt, log))
                self.assertTrue(out_xlsx.is_file(), '%s: xlsx 未生成' % rt)
                b64_file = out / 'report_base64.txt'
                self.assertTrue(b64_file.is_file(), '%s: base64 未生成' % rt)
                self.assertEqual(base64.b64decode(b64_file.read_text(encoding='ascii').strip()), out_xlsx.read_bytes())
                _audit_xlsx(self, out_xlsx)
                results[rt] = comparable_files(out)['report.xlsx']

            first = RUNTIMES[0]
            for rt in RUNTIMES[1:]:
                self.assertEqual(results[rt], results[first], '%s と %s で report.xlsx の XML が一致しません' % (first, rt))


class OptionValidationAndPropTests(unittest.TestCase):
    """check-data 引数事前検証（NaN/Infinity/負数・JMeter 未起動）、Windows -Prop カンマ値/エスケープ、既定出力先を検証する。"""

    def test_invalid_options_fail_before_jmeter_and_offline(self):
        with workdir() as td:
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag'], ['A0001', '1', '2026-11-01', 'OK']]
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag'], ['2', '2026-11-01', 'OK']]
            rows_p2h = [['User-ID'], ['B0001']]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h, w1='100.0', w2='0.0')
            trace = td / 'data_check_trace.tsv'
            _write_trace(trace, [[1700000000001, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '0', '1000', 'data/p1.csv', 1, 'data/p1.csv', 1, '', 0]])

            bad_cases = [
                ('alpha_nan', 'alpha', 'NaN'),
                ('alpha_inf', 'alpha', 'Infinity'),
                ('alpha_ninf', 'alpha', '-Infinity'),
                ('alpha_zero', 'alpha', '0'),
                ('alpha_one', 'alpha', '1'),
                ('alpha_neg', 'alpha', '-0.1'),
                ('alpha_str', 'alpha', 'abc'),
                ('minexp_zero', 'min-expected', '0'),
                ('minexp_neg', 'min-expected', '-1'),
                ('minexp_str', 'min-expected', 'abc'),
                ('maxiss_neg', 'max-issues', '-1'),
                ('maxiss_str', 'max-issues', 'abc'),
                ('calls_zero', 'calls', '0'),
                ('calls_neg', 'calls', '-1'),
                ('calls_str', 'calls', 'abc'),
            ]
            # 1) オフラインモード: 全ランタイムで終了コード 1・レポート未作成
            for tag, opt_name, val in bad_cases:
                for rt in RUNTIMES:
                    with self.subTest(mode='offline', rt=rt, case=tag):
                        out_xlsx = td / ('off_%s_%s.xlsx' % (tag, rt))
                        rc, log = cli(rt, 'check-data', '-t', jmx, option(rt, 'result-dir'), trace,
                                      option(rt, opt_name), val, '-o', out_xlsx, cwd=td)
                        self.assertEqual(rc, 1, '%s %s: %s' % (rt, tag, log))
                        self.assertFalse(out_xlsx.exists())

            # 2) 有効な --max-issues 0 は正常動作する + 既定出力先（フォルダ指定 / 単一ファイル指定）
            for rt in RUNTIMES:
                with self.subTest(mode='valid_max0', rt=rt):
                    rdir = td / ('def_dir_' + rt)
                    rdir.mkdir()
                    tcopy = rdir / 'data_check_trace.tsv'
                    tcopy.write_bytes(trace.read_bytes())
                    rc, log = cli(rt, 'check-data', '-t', jmx, option(rt, 'result-dir'), tcopy,
                                  option(rt, 'max-issues'), '0', cwd=td)
                    self.assertEqual(rc, 0, '%s: %s' % (rt, log))
                    self.assertEqual(len(list(rdir.glob('DataCheck_*.xlsx'))), 1)

            # 3) 実送信モード（存在しない JMeter を指定）: JMeter 探索・結果フォルダ作成より前に終了コード 1 で失敗
            for tag, opt_name, val in (('alpha_nan', 'alpha', 'NaN'), ('alpha_inf', 'alpha', 'Infinity'),
                                       ('minexp_zero', 'min-expected', '0'), ('maxiss_neg', 'max-issues', '-1'),
                                       ('calls_zero', 'calls', '0')):
                for rt in [r for r in RUNTIMES if r in ('powershell', 'bash')]:
                    with self.subTest(mode='live_precheck', rt=rt, case=tag):
                        out_dir = td / ('live_%s_%s' % (tag, rt))
                        rc, log = cli(rt, 'check-data', '-t', jmx, option(rt, opt_name), val,
                                      option(rt, 'jmeter-home'), td / 'no_such_jmeter', '-o', out_dir, cwd=td)
                        self.assertEqual(rc, 1, '%s %s: %s' % (rt, tag, log))
                        self.assertNotIn('JMeter が見つかりません', log)
                        self.assertFalse(out_dir.exists())

    @unittest.skipUnless(POWERSHELL, 'PowerShell が利用できません')
    def test_windows_prop_comma_values_escape_and_bat(self):
        """Windows -Prop で SEND_ONLY=API01,API02・配列・\\, エスケープ・上書き順・.bat 経由が正しく動作することを検証する。"""
        with workdir() as td:
            # 3 API の perf JMX を作成し、-Prop SEND_ONLY=API01,API02 で 2 API が選択され API03 が除外されることを検証
            write_csv(td / 'api.csv', [
                ['No', 'API名', 'メソッド', 'URL', 'ヘッダ', '負荷区分', '送信量(件/時)', '集計グループ'],
                ['1', 'a1', 'GET', 'http://127.0.0.1:8080/a1', 'User-ID: U01', '計測', '3600', 'IN'],
                ['2', 'a2', 'GET', 'http://127.0.0.1:8080/a2', 'User-ID: U02', '計測', '3600', 'IN'],
                ['3', 'a3', 'GET', 'http://127.0.0.1:8080/a3', 'User-ID: U03', '背景', '3600', 'BG'],
            ])
            write_csv(td / 'api_headers.csv', [
                ['No', 'ヘッダ名', 'データファイル'],
                ['1', 'User-ID', 'data/h1.csv'],
                ['2', 'User-ID', 'data/h2.csv'],
                ['3', 'User-ID', 'data/h3.csv'],
            ])
            write_csv(td / 'settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            proj = td / 'proj'
            proj.mkdir()
            rc, log = cli('python', 'generate', '-i', td / 'api.csv', '-s', td / 'settings.csv', '-o', proj)
            self.assertEqual(rc, 0, log)
            jmx = proj / 'api_test.jmx'
            trace = td / 'data_check_trace.tsv'
            _write_trace(trace, [
                [1700000000001, 'API01', 'API01_IN_計測_a1', 'true', '200', 'OK', '', '-1', '0', '', 0, 'data/h1.csv', 1, '', 0],
                [1700000000002, 'API02', 'API02_IN_計測_a2', 'true', '200', 'OK', '', '-1', '0', '', 0, 'data/h2.csv', 1, '', 0],
            ])

            # 1) PowerShell 直接: -Prop "SEND_ONLY=API01,API02,HOST=stg.example.com"
            out1 = td / 'prop1.xlsx'
            rc1, log1 = cli('powershell', 'check-data', '-t', jmx, '-ResultDir', trace,
                            '-Prop', 'SEND_ONLY=API01,API02,HOST=stg.example.com', '-o', out1, cwd=td)
            self.assertEqual(rc1, 0, log1)
            s1 = '\n'.join(' '.join(r) for r in _xlsx_read_sheets(out1)['サマリー'])
            self.assertIn('API01', s1)
            self.assertIn('API02', s1)
            self.assertNotIn('API03', s1)

            # 2) jmeter_api_tool.bat 経由でも -Prop "SEND_ONLY=API01,API02" がそのまま届くこと
            if os.name == 'nt':
                out_bat = td / 'prop_bat.xlsx'
                r_bat = subprocess.run(
                    ['cmd.exe', '/d', '/c', str(ROOT / 'jmeter_api_tool.bat'), 'check-data',
                     '-t', str(jmx), '-ResultDir', str(trace), '-Prop', 'SEND_ONLY=API01,API02', '-o', str(out_bat)],
                    cwd=str(td), stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120,
                )
                self.assertEqual(r_bat.returncode, 0, r_bat.stdout.decode('cp932', errors='replace'))
                sb = '\n'.join(' '.join(r) for r in _xlsx_read_sheets(out_bat)['サマリー'])
                self.assertIn('API01', sb)
                self.assertIn('API02', sb)
                self.assertNotIn('API03', sb)

            # 3) Resolve-PropArgs 単体検証: 配列・カンマ値・\, エスケープ・Windows パス・上書き順・不正時マスク
            ps_script = (
                "$ErrorActionPreference = 'Stop'\n"
                "$tokens = $null; $errors = $null\n"
                "$ast = [System.Management.Automation.Language.Parser]::ParseFile('" + str(PS1).replace("'", "''") + "', [ref]$tokens, [ref]$errors)\n"
                "$defs = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and @('Resolve-PropArgs', 'New-ToolError') -contains $n.Name }, $true)\n"
                "foreach ($d in $defs) { . ([ScriptBlock]::Create($d.Extent.Text)) }\n"
                "$res = [ordered]@{\n"
                "  single = @((Resolve-PropArgs @('HOST=stg.example.com')).ToArray());\n"
                "  multi = @((Resolve-PropArgs @('HOST=stg.example.com,PORT=8443')).ToArray());\n"
                "  commaVal = @((Resolve-PropArgs @('SEND_ONLY=API01,API02')).ToArray());\n"
                "  mixed = @((Resolve-PropArgs @('SEND_ONLY=API01,API02,HOST=stg.example.com')).ToArray());\n"
                "  psArray = @((Resolve-PropArgs @('SEND_ONLY=API01,API02', 'HOST=stg.example.com')).ToArray());\n"
                "  escaped = @((Resolve-PropArgs @('FILTER=a=1\\,b=2,HOST=stg.example.com')).ToArray());\n"
                "  winPath = @((Resolve-PropArgs @('DIR=C:\\data\\sub,HOST=stg.example.com')).ToArray());\n"
                "  overrideOrder = @((Resolve-PropArgs @('A=1,A=2')).ToArray());\n"
                "}\n"
                "try { [void](Resolve-PropArgs @('=SECRET_VAL_XYZ')); $res.badErr = '' } catch { $res.badErr = $_.Exception.Message }\n"
                "[IO.File]::WriteAllText('" + str(td / 'prop_res.json').replace("'", "''") + "', (ConvertTo-Json $res -Depth 4), (New-Object Text.UTF8Encoding($false)))\n"
            )
            res = subprocess.run([POWERSHELL, '-NoLogo', '-NoProfile', '-Command', ps_script],
                                 stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
            self.assertEqual(res.returncode, 0, res.stdout.decode('utf-8', 'replace'))
            got = json.loads((td / 'prop_res.json').read_text(encoding='utf-8'))
            self.assertEqual(got['single'], ['HOST=stg.example.com'])
            self.assertEqual(got['multi'], ['HOST=stg.example.com', 'PORT=8443'])
            self.assertEqual(got['commaVal'], ['SEND_ONLY=API01,API02'])
            self.assertEqual(got['mixed'], ['SEND_ONLY=API01,API02', 'HOST=stg.example.com'])
            self.assertEqual(got['psArray'], ['SEND_ONLY=API01,API02', 'HOST=stg.example.com'])
            self.assertEqual(got['escaped'], ['FILTER=a=1,b=2', 'HOST=stg.example.com'])
            self.assertEqual(got['winPath'], ['DIR=C:\\data\\sub', 'HOST=stg.example.com'])
            self.assertEqual(got['overrideOrder'], ['A=1', 'A=2'])
            self.assertIn('=***', got['badErr'])
            self.assertNotIn('SECRET_VAL_XYZ', got['badErr'])


@unittest.skipUnless(JMETER_HOME, 'JMETER_HOME が見つからないため実通信テストをスキップします')
class LiveJMeterCheckDataTests(unittest.TestCase):
    """JMeter 5.6.3 とローカル HTTP サーバを使った check-data 実通信 E2E テスト。"""

    def test_live_standard_clean_and_anomaly_on_ps_and_bash(self):
        srv = _LocalTestServer()
        try:
            with workdir() as td:
                # 1. 完全に正常なデータ（合格・終了コード 0）
                rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag']] + [
                    ['A%04d' % i, 'ID%04d' % i, '2026-11-%02d' % ((i - 1) % 28 + 1), 'OK'] for i in range(1, 51)
                ]
                rows_p2 = [['API01_id', 'API01_dt', 'API01_tag']] + [
                    ['ID%04d' % i, '2026-11-%02d' % ((i - 1) % 28 + 1), 'OK'] for i in range(1, 51)
                ]
                rows_p2h = [['User-ID']] + [['B%04d' % i] for i in range(1, 51)]
                jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h)

                live_rts = [rt for rt in RUNTIMES if rt in ('powershell', 'bash')]
                for rt in live_rts:
                    with self.subTest(case='clean', runtime=rt):
                        srv.received.clear()
                        out_xlsx = td / ('clean_%s.xlsx' % rt)
                        rc, log = cli(rt, 'check-data', '-t', jmx,
                                      option(rt, 'calls'), 'auto',
                                      option(rt, 'prop'), 'PORT=%d' % srv.port,
                                      option(rt, 'jmeter-home'), JMETER_HOME,
                                      '-o', out_xlsx,
                                      option(rt, 'fail-on-error'),
                                      cwd=td)
                        self.assertEqual(rc, 0, '%s: %s' % (rt, log))
                        self.assertEqual(len(srv.received), 16, '%s: --calls auto (33.3%% -> 16件)' % rt)
                        _audit_xlsx(self, out_xlsx)
                        sh = _xlsx_read_sheets(out_xlsx)
                        s1_flat = '\n'.join(' '.join(r) for r in sh['サマリー'])
                        s3_flat = '\n'.join(' '.join(r) for r in sh['送信量比率チェック'])
                        self.assertIn('合格（問題なし）', s1_flat)
                        self.assertIn('問題なし（有意な差なし）', s3_flat)

                # 2. 未呼出行に異常を注入（不合格・終了コード 2）
                rows_p1[25][0] = 'Ａ００２５'
                rows_p2h[30][0] = 'B0035'
                write_csv(jmx.parent / 'data' / 'p1.csv', rows_p1, bom=False)
                write_csv(jmx.parent / 'data' / 'p2_h.csv', rows_p2h, bom=False)
                for rt in live_rts:
                    with self.subTest(case='anomaly', runtime=rt):
                        out_xlsx = td / ('ng_%s.xlsx' % rt)
                        rc, log = cli(rt, 'check-data', '-t', jmx,
                                      option(rt, 'calls'), 'auto',
                                      option(rt, 'prop'), 'PORT=%d' % srv.port,
                                      option(rt, 'jmeter-home'), JMETER_HOME,
                                      '-o', out_xlsx,
                                      option(rt, 'fail-on-error'),
                                      cwd=td)
                        self.assertEqual(rc, 2, '%s: %s' % (rt, log))
                        sh = _xlsx_read_sheets(out_xlsx)
                        s2_flat = '\n'.join(' '.join(r) for r in sh['問題行・変更推奨一覧'])
                        self.assertIn('Ａ００２５', s2_flat)
                        self.assertIn('A0025', s2_flat)
                        self.assertIn('B0035', s2_flat)
        finally:
            srv.close()

    def test_live_perf_send_only_chain_and_api_error_row(self):
        srv = _LocalTestServer(fail_on_uid='U00002')
        try:
            with workdir() as td:
                write_csv(td / 'api.csv', [
                    ['No', 'API名', 'メソッド', 'URL', 'ヘッダ', 'ボディ形式', 'リクエストボディ', '負荷区分', '送信量(件/時)', '集計グループ', 'データファイル', '期待ステータス'],
                    ['1', '計測API1', 'POST', 'http://127.0.0.1:${__P(PORT,8080)}/m1', 'User-ID: U00001', 'json', '{"k":"${K1}"}', '計測', '3600', 'IN', 'data/m1.csv', '200'],
                    ['2', '計測API2', 'GET', 'http://127.0.0.1:${__P(PORT,8080)}/m2', 'User-ID: M00001', '', '', '計測', '3600', 'IN', '', '200'],
                    ['3', '背景API', 'GET', 'http://127.0.0.1:${__P(PORT,8080)}/b1', 'User-ID: B00001', '', '', '背景', '3600', 'BG', '', '200'],
                ])
                write_csv(td / 'api_headers.csv', [
                    ['No', 'ヘッダ名', 'データファイル', '指定文字列', '開始番号', '終了番号'],
                    ['1', 'User-ID', 'data/m1_h.csv', 'U', '00001', '00030'],
                    ['2', 'User-ID', 'data/m2_h.csv', 'M', '00001', '00030'],
                    ['3', 'User-ID', 'data/b1_h.csv', 'B', '00001', '00030'],
                ])
                write_csv(td / 'settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf']])
                out = td / 'perf_out'
                out.mkdir()
                rc, log = cli('python', 'generate', '-i', td / 'api.csv', '-s', td / 'settings.csv', '-o', out)
                self.assertEqual(rc, 0, log)
                # m1.csv（レガシー CSVDataSet）に 30 行 + 異常1行
                m1_rows = [['K1']] + [['KEY%04d' % i] for i in range(1, 31)]
                m1_rows[20] = ['ＫＥＹ００２０']
                write_csv(out / 'data' / 'm1.csv', m1_rows, bom=False)

                jmx = out / 'api_test.jmx'
                rt = 'powershell' if 'powershell' in RUNTIMES else 'bash'
                out_xlsx = td / 'perf_check.xlsx'
                prop_args = (['-Prop', 'PORT=%d,SEND_ONLY=M,MEAS_MODE=chain' % srv.port] if rt == 'powershell'
                             else ['-J', 'PORT=%d' % srv.port, '-J', 'SEND_ONLY=M', '-J', 'MEAS_MODE=chain'])
                rc, log = cli(rt, 'check-data', '-t', jmx,
                              option(rt, 'calls'), '4',
                              *prop_args,
                              option(rt, 'jmeter-home'), JMETER_HOME,
                              '-o', out_xlsx,
                              option(rt, 'fail-on-error'),
                              cwd=td)
                self.assertEqual(rc, 2, log)
                # SEND_ONLY=M + MEAS_MODE=chain のため TG_M00 で /m1 -> /m2 が 4 反復呼ばれる（/b1 は呼ばれない）
                paths = [p for _, p, _, _ in srv.received]
                self.assertEqual(paths, ['/m1', '/m2'] * 4)
                sh = _xlsx_read_sheets(out_xlsx)
                s2_flat = '\n'.join(' '.join(r) for r in sh['問題行・変更推奨一覧'])
                self.assertIn('API実行エラー', s2_flat)       # U00002 の HTTP 500
                self.assertIn('ＫＥＹ００２０', s2_flat)     # レガシー CSVDataSet 未呼出行の異常検出
                self.assertIn('KEY0020', s2_flat)

                # 個別 API ID 指定（SEND_ONLY=API01 / API02 / API03）で担当 API のみが実行・検査されること
                for target_id, want_path in (('API01', '/m1'), ('API02', '/m2'), ('API03', '/b1')):
                    with self.subTest(send_only=target_id):
                        srv.received.clear()
                        out_so = td / ('perf_check_%s.xlsx' % target_id)
                        so_args = (['-Prop', 'PORT=%d,SEND_ONLY=%s' % (srv.port, target_id)] if rt == 'powershell'
                                   else ['-J', 'PORT=%d' % srv.port, '-J', 'SEND_ONLY=%s' % target_id])
                        rc_so, log_so = cli(rt, 'check-data', '-t', jmx,
                                            option(rt, 'calls'), '3',
                                            *so_args,
                                            option(rt, 'jmeter-home'), JMETER_HOME,
                                            '-o', out_so,
                                            cwd=td)
                        self.assertEqual(rc_so, 0, log_so)
                        self.assertEqual({p for _, p, _, _ in srv.received}, {want_path})
                        self.assertEqual(len(srv.received), 3)
        finally:
            srv.close()


class LargeScalePerformanceTests(unittest.TestCase):
    """50,000 行 CSV を Python / PowerShell 双方で高速に全行チェックできることを検証。"""

    def test_50k_rows_performance(self):
        with workdir() as td:
            n_rows = 50000
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag']] + [
                ['U%06d' % i, 'ID%06d' % i, '2026-11-01', 'NORMAL'] for i in range(1, n_rows + 1)
            ]
            rows_p1[45000][0] = 'Ｕ０４５０００'
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag'], ['ID000001', '2026-11-01', 'NORMAL']]
            rows_p2h = [['User-ID'], ['B000001']]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h, w1='100.0', w2='0.0')
            trace = td / 'data_check_trace.tsv'
            _write_trace(trace, [
                [1700000000000 + k, 'API01', 'API01_注文登録', 'true', '200', 'OK', '', '0', '1000', 'data/p1.csv', k, 'data/p1.csv', k, '', 0]
                for k in range(1, 6)
            ])
            for rt in [r for r in RUNTIMES if r in ('python', 'powershell')]:
                with self.subTest(runtime=rt):
                    out_xlsx = td / ('perf50k_%s.xlsx' % rt)
                    t0 = time.perf_counter()
                    rc, log = cli(rt, 'check-data', '-t', jmx,
                                  option(rt, 'result-dir'), trace,
                                  '-o', out_xlsx,
                                  option(rt, 'fail-on-error'),
                                  cwd=td, timeout=60)
                    dt = time.perf_counter() - t0
                    self.assertEqual(rc, 2, '%s: %s' % (rt, log))
                    self.assertLess(dt, 30.0, '%s: 5万行処理が遅すぎます (%.2fs)' % (rt, dt))
                    sh = _xlsx_read_sheets(out_xlsx)
                    s2_flat = '\n'.join(' '.join(r) for r in sh['問題行・変更推奨一覧'])
                    self.assertIn('Ｕ０４５０００', s2_flat)


class AuditBugfixTests(unittest.TestCase):
    """4パターン有意差エラー計上・極小alpha表示・Unicode上付き数字・サロゲートペア・非パターンAPI・>128KB JTL集計の回帰テスト。"""

    def test_four_pattern_chi_square_significant_with_small_z_fails_both_runtimes(self):
        # 25% x 4, observed [32, 32, 18, 18] (n=100): chi2=7.84, df=3, p=0.0494 < 0.05, |z|=1.62 < 1.96
        with workdir() as td:
            data_dir = td / 'data'
            data_dir.mkdir()
            for i in range(1, 5):
                write_csv(data_dir / ('p%d.csv' % i), [['API01_id'], ['ID%d001' % i]])
            api_rows = [
                ['No', 'API名', 'メソッド', 'URL', 'ボディ形式', 'リクエストボディ', '期待ステータス'],
                ['1', '注文', 'POST', 'https://example.test/orders', 'json', '{"id":"${API01_id}"}', '200'],
            ]
            pat_rows = [
                ['No', '送信量比率(%)', 'データファイル', 'ヘッダデータファイル'],
                ['1', '25.0', 'data/p1.csv', ''],
                ['1', '25.0', 'data/p2.csv', ''],
                ['1', '25.0', 'data/p3.csv', ''],
                ['1', '25.0', 'data/p4.csv', ''],
            ]
            in_csv = td / 'api.csv'
            write_csv(in_csv, api_rows)
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['csv_data', 'OFF']])
            write_csv(td / 'api_patterns.csv', pat_rows)
            out_dir = td / 'gen'
            out_dir.mkdir()
            rc_g, log_g = cli('python', 'generate', '-i', in_csv, '-s', td / 'api_settings.csv', '-o', out_dir, cwd=td)
            self.assertEqual(rc_g, 0, log_g)
            jmx = out_dir / 'api_test.jmx'
            for i in range(1, 5):
                write_csv(out_dir / 'data' / ('p%d.csv' % i), [['API01_id'], ['ID%d001' % i]])
            trace_rows = []
            ts = 1700000000000
            for idx, cnt in enumerate((32, 32, 18, 18)):
                for _ in range(cnt):
                    ts += 1
                    trace_rows.append([ts, 'API01', 'API01_注文', 'true', '200', 'OK', '', str(idx), '250',
                                       'data/p%d.csv' % (idx + 1), 1, '', 0, '', 0])
            trace = td / 'data_check_trace.tsv'
            _write_trace(trace, trace_rows)

            for rt in [r for r in RUNTIMES if r in ('python', 'powershell')]:
                with self.subTest(runtime=rt):
                    xlsx = td / ('chi4_%s.xlsx' % rt)
                    rc, log = cli(rt, 'check-data', '-t', jmx,
                                  option(rt, 'result-dir'), trace,
                                  '-o', xlsx,
                                  option(rt, 'fail-on-error'),
                                  cwd=td)
                    self.assertEqual(rc, 2, '%s: p=0.0494<0.05 なのに終了コード 2 にならず: %s' % (rt, log))
                    sh = _xlsx_read_sheets(xlsx)
                    s1 = '\n'.join(' '.join(r) for r in sh['サマリー'])
                    s2 = '\n'.join(' '.join(r) for r in sh['問題行・変更推奨一覧'])
                    s3 = '\n'.join(' '.join(r) for r in sh['送信量比率チェック'])
                    self.assertNotIn('合格（問題なし）', s1)
                    self.assertIn('送信量比率', s2)
                    self.assertIn('問題あり（有意な差あり）', s3)
                    self.assertIn('乖離あり', s3)

                    # 小さい alpha=0.001 が 0.00 に丸められないこと
                    xlsx_a = td / ('alpha_%s.xlsx' % rt)
                    rc_a, log_a = cli(rt, 'check-data', '-t', jmx,
                                      option(rt, 'result-dir'), trace,
                                      option(rt, 'alpha'), '0.001',
                                      '-o', xlsx_a, cwd=td)
                    self.assertEqual(rc_a, 0, '%s: %s' % (rt, log_a))
                    sh_a = _xlsx_read_sheets(xlsx_a)
                    s1_a = '\n'.join(' '.join(r) for r in sh_a['サマリー'])
                    s3_a = '\n'.join(' '.join(r) for r in sh_a['送信量比率チェック'])
                    self.assertIn('α=0.001', s1_a)
                    self.assertIn('0.001', s3_a)
                    self.assertNotIn('α=0.00 ', s1_a)

                    xlsx_b = td / ('tiny_alpha_%s.xlsx' % rt)
                    rc_b, log_b = cli(rt, 'check-data', '-t', jmx, option(rt, 'result-dir'), trace,
                                      option(rt, 'alpha'), '0.0000000001', '-o', xlsx_b, cwd=td)
                    self.assertEqual(rc_b, 0, log_b)
                    small = _xlsx_read_sheets(xlsx_b)
                    threshold = next(r[11] for r in small['送信量比率チェック'] if r and r[0] == 'API01')
                    self.assertEqual(float(threshold), 1e-10)
                    self.assertIn('α=' + threshold, '\n'.join(' '.join(r) for r in small['サマリー']))

    def test_unicode_superscript_sequence_surrogate_props_and_large_jtl_summary(self):
        # 上付き数字 m² / m³ で ValueError にならないこと
        self.assertIsNone(core.dc_detect_sequence([(1, 'm²'), (2, 'm³')]))
        self.assertIsNone(core.dc_detect_sequence([(1, '値１'), (2, '値２')]))
        with workdir() as td:
            # prop_esc の UTF-16 サロゲートペアが孤立サロゲートにならず UTF-8 エンコード可能であること
            pf = td / 'surr.properties'
            pf.write_text('EMOJI=\\uD83D\\uDE00\n', encoding='ascii')
            got = core.dc_read_props_file(str(pf))
            self.assertEqual(got['EMOJI'], '\U0001F600')
            got['EMOJI'].encode('utf-8')
            # 128KB 超の failureMessage を含む JTL でも cmd_jtl_summary が例外で落ちないこと
            big_jtl = td / 'big.jtl'
            big_jtl.write_text(
                'timeStamp,elapsed,label,responseCode,responseMessage,threadName,dataType,success,failureMessage\n'
                '1700000000000,10,API01,500,ERR,TG 1-1,text,false,"%s"\n' % ('X' * 200000),
                encoding='utf-8')
            self.assertEqual(core.cmd_jtl_summary(str(big_jtl)), 3)


class HeaderDataDirTests(unittest.TestCase):
    def test_header_data_dir_replaces_only_header_csv_directories(self):
        self.assertEqual(core.header_data_dir_path('API03_HEADER_FILE', 'data/API03_headers.csv', 'data/user_b'),
                         'data/user_b/API03_headers.csv')
        self.assertEqual(core.header_data_dir_path('API01_HEADER_FILE_2', r'data\two_users.csv', 'data/alt/'),
                         'data/alt/two_users.csv')
        self.assertEqual(core.header_data_dir_path('API01_HEADER_FILE', r'C:\data\API01_headers.csv', r'D:\sets\b\\'),
                         'D:/sets/b/API01_headers.csv')
        self.assertEqual(core.header_data_dir_path('API01_DATA_FILE', 'data/one.csv', 'data/alt'), 'data/one.csv')
        self.assertEqual(core.header_data_dir_path('API01_HEADER_FILE', 'data/API01_headers.csv', '  '),
                         'data/API01_headers.csv')
        self.assertEqual(core.header_data_dir_path('', 'data/API01_headers.csv', 'data/alt'), 'data/API01_headers.csv')

    def test_check_data_plan_uses_header_data_dir(self):
        with workdir() as td:
            rows_p1 = [['User-ID', 'API01_id', 'API01_dt', 'API01_tag'], ['A0001', '1', '2026-11-01', 'X']]
            rows_p2 = [['API01_id', 'API01_dt', 'API01_tag'], ['1', '2026-11-01', 'X']]
            rows_p2h = [['User-ID'], ['B0001']]
            jmx = _make_sample_project(td, rows_p1, rows_p2, rows_p2h)
            with quiet():
                base = core.dc_inspect_jmx(str(jmx), [], [], True, '5', 5)
                switched = core.dc_inspect_jmx(
                    str(jmx), [], ['HEADER_DATA_DIR=data\\alt\\', 'API01_HEADER_FILE_2=custom/name.csv'], True, '5', 5)
                blank = core.dc_inspect_jmx(str(jmx), [], ['HEADER_DATA_DIR=   '], True, '5', 5)

            def headers(plan):
                found = {}
                for api in plan['apis']:
                    for pat in api['patterns']:
                        own = pat.get('header') or {}
                        if own.get('property', '').endswith('_HEADER_FILE') or '_HEADER_FILE_' in own.get('property', ''):
                            found[own['property']] = own['raw_path'].replace('\\', '/')
                        found['body:' + pat['property']] = pat['raw_path'].replace('\\', '/')
                return found

            base_h = headers(base)
            self.assertIn('data/p2_h.csv', base_h.values())
            switched_h = headers(switched)
            self.assertIn('data/alt/name.csv', switched_h.values())
            self.assertNotIn('data/p2_h.csv', switched_h.values())
            self.assertIn('data/p1.csv', switched_h.values())
            self.assertIn('data/p2.csv', switched_h.values())
            self.assertEqual(headers(blank), base_h)


if __name__ == '__main__':
    unittest.main()
