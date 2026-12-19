"""jmeter_csv_editor.ps1（JMeter の CSV Data Set が読む CSV / TSV を編集する画面アプリ）のテスト。

- 文字コード・改行・構文、埋め込み C# 5.0 / PowerShell の静的検査、.bat の引数走査と起動（-Help）
- JMeter の読み方の再現（保存前の確認）: 27 通りのファイルで、確認の結果（エラー・警告の種類）と、
  編集せずに書き出した内容が元のファイルと 1 バイトも違わないこと
- 環境変数 JMETER_HOME があれば、同じファイルを JMeter 5.6.3 の CSV Data Set で実際に読み、
  1 回ごとの変数の値が、再現した読み方と一致すること
- -Check（終了コード・JSON・近くの JMX から CSV Data Set を自動で見つけること）
- データの自動追加（他列は空白）・既存列の一括更新（連番・固定文字列+連番・ランダム文字列・
  複数文字列の繰り返し・範囲数値の繰り返し・固定文字列）の生成エンジン・CLI・1 回の元に戻す / やり直し
- 画面: 画面外にウィンドウを開き、JMX との連携・編集・保存（未変更の行はそのまま・バックアップ・一時ファイル経由）・
  元に戻す・修正案の適用・文字コードの変換・ほかのアプリでの変更・ロック中の保存・読み取り専用・絞り込み・検索・
  行と列の操作・貼り付け・自動追加 / 一括更新ダイアログ
PowerShell（Windows PowerShell 5.1）が無い環境では実行系テストを skip（静的検査は常に実行）。
"""
import json
import os
import re
import shutil
import subprocess
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from support import POWERSHELL, ROOT, workdir

EDITOR = ROOT / 'jmeter_csv_editor.ps1'
BAT = ROOT / 'jmeter_csv_editor.bat'
JMETER = Path(os.environ['JMETER_HOME']) if os.environ.get('JMETER_HOME') else None
JAVA = shutil.which('java')
JMETER_READY = bool(JAVA and JMETER and (JMETER / 'bin' / 'ApacheJMeter.jar').is_file())
WINDOWS = os.name == 'nt'

# (名前, ファイルの内容, 区切り文字, 引用符を解釈, 変数名, 1 行目を読み飛ばす, 文字コード, 期待する確認の結果, JMeter と比べるか)
CASES = [
    ('q_blank', b'A,B\r\na1,b1\r\n\r\na3,b3\r\n', ',', True, '', False, 'UTF-8', ['E_BLANK'], True),
    ('t_blank', b'A\tB\na1\tb1\n\na3\tb3\n', '\\t', False, '', False, 'UTF-8', ['E_BLANK'], True),
    ('bom_hdr', b'\xef\xbb\xbfA,B\r\na1,b1\r\n', ',', True, '', False, 'UTF-8', [], True),
    ('bom_hdr_t', b'\xef\xbb\xbfA\tB\na1\tb1\n', '\\t', False, '', False, 'UTF-8', [], True),
    ('q_multiline', b'A,B\r\n"x\r\ny",b1\r\na2,b2\r\n', ',', True, '', False, 'UTF-8', [], True),
    ('q_plainquote', b'A,B\r\nab"c,d\r\na2,b2\r\na3,b3\r\n', ',', True, '', False, 'UTF-8', ['E_QUOTE'], True),
    ('q_afterquote', b'A,B\r\n"ab" ,d\r\na2,b2\r\na3,b3\r\n', ',', True, '', False, 'UTF-8', ['E_QUOTE', 'I_SPACES'], True),
    ('cr_only', b'A,B\ra1,b1\ra2,b2\r', ',', True, '', False, 'UTF-8', [], True),
    ('t_hdr_quote', b'"A"\t"B C"\na1\t"b1"\n', '\\t', False, '', False, 'UTF-8', ['W_NAME_CHAR'], True),
    ('names_trunc', b'a1,b1,c1\r\n', ',', True, 'A,,B , C', False, 'UTF-8', [], True),
    ('cols', b'A,B,C\r\na1,b1,c1\r\na2\r\na3,b3,c3,d3\r\na4,b4,\r\n', ',', True, '', False, 'UTF-8', ['E_FEWER', 'W_EXTRA'], True),
    ('t_trailing', b'A\tB\na1\t\n\tb2\n', '\\t', False, '', False, 'UTF-8', [], True),
    ('end_blank', b'A,B\r\na1,b1\r\n\r\n', ',', True, '', False, 'UTF-8', ['E_BLANK'], True),
    ('no_eol', b'A,B\r\na1,b1', ',', True, '', False, 'UTF-8', [], True),
    ('spaces', b' A , B \r\n a1 , b1 \r\n', ',', True, '', False, 'UTF-8', ['I_SPACES'], True),
    ('q_empty1', b'A\r\n""\r\nx\r\n\r\ny\r\n', ',', True, '', False, 'UTF-8', ['W_BLANK_1COL'], True),
    ('t_quotes_data', b'A\tB\n"a1"\t"b""1"\n', '\\t', False, '', False, 'UTF-8', [], True),
    ('ign_names', b'A,B\r\na1,b1\r\n', ',', True, 'A,B', True, 'UTF-8', [], True),
    ('noign_names', b'A,B\r\na1,b1\r\n', ',', True, 'A,B', False, 'UTF-8', ['W_HEADER_AS_DATA'], True),
    ('multi_delim_q', b'A;;B\r\na1;;b1\r\n', ';;', True, '', False, 'UTF-8', ['W_NAME_EMPTY', 'W_DELIM_MULTI'], True),
    ('multi_delim_n', b'A;;B\na1;;b1\n', ';;', False, '', False, 'UTF-8', ['E_FEWER', 'W_NAME_EMPTY'], True),
    ('sjis_as_utf8', 'A,B\r\nテスト,b1\r\n'.encode('cp932'), ',', True, '', False, 'UTF-8', ['E_ENC_MISMATCH'], False),
    ('q_unclosed', b'A,B\r\n"a1,b1\r\na2,b2\r\n', ',', True, '', False, 'UTF-8', ['E_UNCLOSED'], True),
    ('empty_hdr_q', b'\r\na1,b1\r\n', ',', True, '', False, 'UTF-8', ['E_NO_VARS'], False),
    ('t_crlf_in_q', b'A\tB\n"x\ty"\tb1\n', '\\t', True, '', False, 'UTF-8', [], True),
    ('json_tsv', 'ID\tBODY\n1\t{"a":[1,2]}\n2\t{"a":[1,2}\n'.encode('utf-8'), '\\t', False, '', False, 'UTF-8', ['W_JSON'], True),
    ('header_diff', b'USER,PASS\r\nu1,p1\r\n', ',', True, 'USER_ID,PASSWORD', True, 'UTF-8', ['W_HEADER_DIFF'], True),
]

# 再現した読み方を 1 つの PowerShell でまとめて求める（dot-source で関数・C# を読み込む）
HARNESS = r'''
param([string]$Editor, [string]$Cases, [string]$Out)
$ErrorActionPreference = 'Stop'
. $Editor
Initialize-Core
$items = [IO.File]::ReadAllText($Cases, [Text.Encoding]::UTF8) | ConvertFrom-Json
$res = New-Object System.Collections.Generic.List[object]
foreach ($c in $items) {
    $s = New-Object JmCsvEditor.ReadSettings
    $s.Delimiter = $c.delimiter; $s.Quoted = $c.quoted; $s.VariableNames = $c.names; $s.IgnoreFirstLine = $c.ignore; $s.FileEncoding = $c.encoding
    $job = New-Object JmCsvEditor.LoadJob
    $job.Path = $c.path; $job.S = $s
    $job.RunSync()
    if ($job.Error) { $res.Add([ordered]@{ name = $c.name; error = $job.Error }); continue }
    $d = $job.Result
    $o = $d.Build()
    $cr = [JmCsvEditor.Validator]::Run($d, $o)
    $same = [Linq.Enumerable]::SequenceEqual([byte[]]$o.Bytes, [byte[]][IO.File]::ReadAllBytes($c.path))
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($e in $cr.Emu) { $rows.Add([ordered]@{ line = $e.Line; values = [string[]]$e.Values; error = $e.Error }) }
    $codes = New-Object System.Collections.Generic.List[string]
    foreach ($i in $cr.Issues) { $codes.Add($i.Code) }
    $res.Add([ordered]@{ name = $c.name; same = $same; names = [string[]]$cr.Names; fatal = $cr.Fatal; rows = $rows.ToArray(); codes = $codes.ToArray(); enc = $d.EncKey })
}
[IO.File]::WriteAllText($Out, (ConvertTo-Json $res.ToArray() -Depth 8), (New-Object Text.UTF8Encoding($false)))
'''

# 1 回ごとに変数の値を書き出す JMeter の Groovy（書いた後は __KEEP__ にして、次の回に設定されなかった変数を分かるようにする）
GROOVY = r'''
def names = Parameters.split("\\|", -1)
def sb = new StringBuilder()
sb.append(vars.getIteration())
names.each { n ->
  def v = vars.get(n)
  sb.append("\t").append(v == null ? "<null>" : v.replace("\\", "\\\\").replace("\r", "\\r").replace("\n", "\\n").replace("\t", "\\t"))
  vars.put(n, "__KEEP__")
}
new File(vars.get("PROBE_DIR"), ctx.getThreadGroup().getName() + ".txt").append(sb.toString() + "\n", "UTF-8")
'''


def run_ps(*args, timeout=600):
    cmd = [POWERSHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA'] + [str(a) for a in args]
    r = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=timeout)
    try:
        out = r.stdout.decode('utf-8')
    except UnicodeDecodeError:
        out = r.stdout.decode('cp932', errors='replace')
    return r.returncode, out


def emulate(tmp):
    """CASES のファイルを書き、エディタの再現した読み方を求める（名前 → 結果）。"""
    items = []
    for (name, data, delim, quoted, names, ignore, enc, _codes, _cmp) in CASES:
        p = tmp / (name + '.dat')
        p.write_bytes(data)
        items.append({'name': name, 'path': str(p), 'delimiter': delim, 'quoted': quoted, 'names': names, 'ignore': ignore, 'encoding': enc})
    (tmp / 'cases.json').write_text(json.dumps(items, ensure_ascii=False), encoding='utf-8')
    (tmp / 'harness.ps1').write_bytes(b'\xef\xbb\xbf' + HARNESS.encode('utf-8'))
    code, out = run_ps('-File', tmp / 'harness.ps1', EDITOR, tmp / 'cases.json', tmp / 'out.json')
    if code != 0:
        raise AssertionError(out)
    return {r['name']: r for r in json.loads((tmp / 'out.json').read_text(encoding='utf-8'))}


def as_list(v):
    if v is None:
        return []
    return v if isinstance(v, list) else [v]


def expected_iterations(names, rows, loops):
    """再現した 1 周目の読み方から、各回に JMeter の変数に入る値を求める（recycle=false・stopThread=false）。"""
    probe = []
    for n in names:
        if n and n not in probe:
            probe.append(n)
    state = {n: '<null>' for n in probe}
    result = []
    for i in range(loops):
        if i > 0:
            state = {n: '__KEEP__' for n in probe}
        if i < len(rows) and not rows[i]['error'] and as_list(rows[i]['values']):
            values = as_list(rows[i]['values'])
            for k in range(min(len(names), len(values))):
                if names[k] in state:
                    state[names[k]] = values[k]
        else:
            state = {n: '<EOF>' for n in probe}
        result.append([state[n] for n in probe])
    return probe, result


class SourceTests(unittest.TestCase):
    @unittest.skipUnless(POWERSHELL, 'PowerShell がありません')
    def test_slash_question_opens_command_help(self):
        result = subprocess.run([POWERSHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(EDITOR), '/?'],
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
        self.assertEqual(result.returncode, 0, result.stdout)
        self.assertIn(b'-Check', result.stdout)

    def test_encodings_and_line_endings(self):
        ps = EDITOR.read_bytes()
        self.assertTrue(ps.startswith(b'\xef\xbb\xbf'), '.ps1 は BOM 付き UTF-8（Windows PowerShell 5.1 の文字化け防止）')
        self.assertEqual(ps.count(b'\r\n'), ps.count(b'\n'), '.ps1 の改行は CRLF')
        bat = BAT.read_bytes()
        self.assertTrue(all(b < 128 for b in bat), '.bat は ASCII だけ（cmd.exe はコードページで読むため）')
        self.assertEqual(bat.count(b'\r\n'), bat.count(b'\n'), '.bat の改行は CRLF')

    @unittest.skipUnless(POWERSHELL, 'PowerShell がありません')
    def test_powershell_syntax(self):
        script = ("$t = $null; $e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile('%s', [ref]$t, [ref]$e); "
                  "if ($e.Count) { $e | Out-String -Width 200; exit 1 }" % str(EDITOR).replace("'", "''"))
        r = subprocess.run([POWERSHELL, '-NoProfile', '-Command', script], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        self.assertEqual(r.returncode, 0, r.stdout.decode('utf-8', 'replace'))

    @unittest.skipUnless(WINDOWS, 'Windows のみ')
    def test_batch_help(self):
        r = subprocess.run(['cmd.exe', '/d', '/c', str(BAT), '-Help'], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=300)
        self.assertEqual(r.returncode, 0, r.stdout)
        self.assertIn(b'-Check', r.stdout)
        self.assertIn(b'-Analyze', r.stdout)
        self.assertIn(b'-AutoAdd', r.stdout)
        self.assertIn(b'-UpdateColumn', r.stdout)

    def test_batch_console_flag_scan(self):
        # どの位置にある CLI / ヘルプ引数でもコンソール起動に切り替わり、%* を壊さないこと（call を使うと /? が CALL のヘルプに奪われるため goto ループで走査する）
        bat = BAT.read_text(encoding='ascii')
        self.assertNotIn('call :scan_args', bat)
        self.assertIn(':scan_args', bat)
        self.assertIn(':scan_empty', bat)
        self.assertIn(':scan_done', bat)
        for flag in ('-Check', '-Analyze', '-AutoAdd', '-UpdateColumn', '-Help', '-h', '--help', '-?', '/?'):
            self.assertIn('"%s"' % flag, bat, '.bat が %s を検出できること' % flag)
        if WINDOWS:
            for args in (['/?'], ['dummy.csv', '/?'], ['-h'], ['--help']):
                r = subprocess.run(['cmd.exe', '/d', '/c', str(BAT)] + args, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
                self.assertEqual(r.returncode, 0, (args, r.stdout))
                self.assertIn(b'-Check', r.stdout, args)
                self.assertIn(b'-AutoAdd', r.stdout, args)
                self.assertNotIn(b'CALL [drive:][path]filename', r.stdout, args)

    def test_embedded_csharp5_and_ps_structure(self):
        # 埋め込み C# が C# 5.0 互換で括弧・文字列が釣り合っており、主要クラス・PS 関数が重複なく揃うこと
        ps_text = EDITOR.read_text(encoding='utf-8-sig')
        m_cs = re.search(r"\$script:CoreSource\s*=\s*@'\r?\n(.*?)\r?\n'@", ps_text, re.S)
        self.assertIsNotNone(m_cs, '$script:CoreSource が見つかりません')
        cs_code = m_cs.group(1)

        # C# 字句走査（コメント・文字列・文字リテラルを除外して括弧バランスと C# 6+ 禁止構文を確認）
        i, n = 0, len(cs_code)
        stack = []
        cleaned = []
        pairs = {'(': ')', '[': ']', '{': '}'}
        closing = {')': '(', ']': '[', '}': '{'}
        while i < n:
            c = cs_code[i]
            nxt = cs_code[i + 1] if i + 1 < n else ''
            if c == '/' and nxt == '/':
                while i < n and cs_code[i] != '\n':
                    i += 1
                continue
            if c == '/' and nxt == '*':
                i += 2
                while i + 1 < n and not (cs_code[i] == '*' and cs_code[i + 1] == '/'):
                    if cs_code[i] == '\n':
                        cleaned.append('\n')
                    i += 1
                i += 2
                continue
            self.assertFalse(
                (c == '$' and nxt == '"') or cs_code[i:i + 3] in ('$@"', '@$"'),
                'C# 6+ の補間文字列は Windows PowerShell 5.1 (C# 5.0) で使えません',
            )
            if c == '@' and nxt == '"':
                i += 2
                cleaned.append('""')
                while i < n:
                    if cs_code[i] == '"':
                        if i + 1 < n and cs_code[i + 1] == '"':
                            i += 2
                            continue
                        i += 1
                        break
                    if cs_code[i] == '\n':
                        cleaned.append('\n')
                    i += 1
                continue
            if c in ('"', "'"):
                q = c
                i += 1
                cleaned.append(q + q)
                while i < n:
                    if cs_code[i] == '\\':
                        i += 2
                        continue
                    if cs_code[i] == q:
                        i += 1
                        break
                    self.assertNotEqual(cs_code[i], '\n', 'C# の未終端リテラルがあります')
                    i += 1
                continue
            if c in pairs:
                stack.append(c)
            elif c in closing:
                self.assertTrue(stack and stack[-1] == closing[c], 'C# の括弧が一致しません: %r' % c)
                stack.pop()
            cleaned.append(c)
            i += 1
        self.assertEqual(stack, [], 'C# に閉じていない括弧があります: %r' % (stack,))
        cs_clean = ''.join(cleaned)

        for pat, desc in (
            (r'\?\.', 'null 条件演算子 ?.'),
            (r'\?\[', 'null 条件インデクサ ?['),
            (r'\?\?=', 'null 合体代入 ??='),
            (r'\bnameof\s*\(', 'nameof()'),
            (r'\bout\s+var\b', 'out var'),
            (r'\busing\s+static\b', 'using static'),
            (r'\bSystem\.Numerics\b', 'System.Numerics'),
        ):
            self.assertIsNone(re.search(pat, cs_clean), 'C# 6+ 構文（%s）が含まれています' % desc)

        for sym in (
            'class FillSpec', 'class FillResult', 'class DataGenerator',
            'AutoAddRows', 'UpdateColumnValues', 'AllDataRecs', 'RangeDataRecs',
            'VisibleRecs', 'PinRange',
            'ActiveRowIndex', 'ActiveRec', 'DetailSyncRequested',
            'SyncColumnFromDetail', 'ContainsField', 'SelectFirstField',
            'class CsvAnalyzer', 'class XlsxBook', 'class DistReportBuilder', 'class AnalyzeJob',
        ):
            self.assertIn(sym, cs_clean, 'C# に %s が定義されていません' % sym)

        # PowerShell 側の関数定義（重複なし・主要関数あり）と括弧バランス
        ps_only = ps_text[:m_cs.start()] + ps_text[m_cs.end():]
        i, n = 0, len(ps_only)
        pstack = []
        pclean = []
        while i < n:
            c = ps_only[i]
            nxt = ps_only[i + 1] if i + 1 < n else ''
            if c == '<' and nxt == '#':
                i += 2
                while i + 1 < n and not (ps_only[i] == '#' and ps_only[i + 1] == '>'):
                    if ps_only[i] == '\n':
                        pclean.append('\n')
                    i += 1
                i += 2
                continue
            if c == '#':
                while i < n and ps_only[i] != '\n':
                    i += 1
                continue
            if c == '@' and nxt in ("'", '"') and i + 2 < n and ps_only[i + 2] in ('\r', '\n'):
                q = nxt
                i += 2
                pclean.append(q + q)
                while i < n:
                    if ps_only[i] == '\n':
                        pclean.append('\n')
                        i += 1
                        if i + 1 < n and ps_only[i] == q and ps_only[i + 1] == '@':
                            i += 2
                            break
                    else:
                        i += 1
                continue
            if c == "'":
                i += 1
                pclean.append("''")
                while i < n:
                    if ps_only[i] == "'":
                        if i + 1 < n and ps_only[i + 1] == "'":
                            i += 2
                            continue
                        i += 1
                        break
                    if ps_only[i] == '\n':
                        pclean.append('\n')
                    i += 1
                continue
            if c == '"':
                i += 1
                pclean.append('""')
                while i < n:
                    if ps_only[i] == '`':
                        i += 2
                        continue
                    if ps_only[i] == '"':
                        i += 1
                        break
                    if ps_only[i] == '\n':
                        pclean.append('\n')
                    i += 1
                continue
            if c in pairs:
                pstack.append(c)
            elif c in closing:
                self.assertTrue(pstack and pstack[-1] == closing[c], 'PS の括弧が一致しません: %r' % c)
                pstack.pop()
            pclean.append(c)
            i += 1
        self.assertEqual(pstack, [], 'PS に閉じていない括弧があります: %r' % (pstack,))
        ps_clean = ''.join(pclean)

        fn_names = re.findall(r'^\s*function\s+([A-Za-z][A-Za-z0-9_-]*)\b', ps_clean, re.M)
        self.assertEqual(len(fn_names), len(set(fn_names)), 'PowerShell 関数名が重複しています')
        fn_set = set(fn_names)
        for fn in (
            'New-FillDialog', 'Show-FillDialog', 'Invoke-OpenFillDialog',
            'Invoke-AutoAddRows', 'Invoke-UpdateColumn', 'Invoke-BatchFillMode',
            'Resolve-ColumnIndex', 'Resolve-CliReadSettings', 'Get-FillItemsFromText',
            'Sync-DetailFromGrid', 'Show-RowDetail', 'Move-DetailRow',
            'Get-AnalyzeFileList', 'New-AnalyzeTargets', 'Invoke-AnalyzeMode',
            'Update-AnalyzeDialogLayout', 'New-AnalyzeDialog', 'Invoke-OpenAnalyzeDialog',
        ):
            self.assertIn(fn, fn_set, 'PowerShell 関数 %s が定義されていません' % fn)

        for wire in (
            'Add_CurrentCellChanged',
            'Add_SelectionChanged',
            'Add_DetailSyncRequested',
            'SyncColumnFromDetail',
        ):
            self.assertIn(wire, ps_clean, '詳細同期のイベント連携 %s が見つかりません' % wire)

    def test_analyze_dialog_layout_structure(self):
        # フォルダ内 CSV データ分布分析ダイアログで下部ボタンが見切れるレイアウト崩れ（GrowOnly 膨張・Percent 行へのボタン配置）の再発防止
        ps_text = EDITOR.read_text(encoding='utf-8-sig')
        m = re.search(
            r'function\s+New-AnalyzeDialog\b.*?\r?\nfunction\s+Invoke-OpenAnalyzeDialog\b',
            ps_text, re.S,
        )
        self.assertIsNotNone(m, 'New-AnalyzeDialog が見つかりません')
        body = m.group(0)
        for panel in ('$hdr', '$pDir', '$pOut'):
            self.assertIn(
                "%s.AutoSizeMode = 'GrowAndShrink'" % panel, body,
                '%s に GrowAndShrink が設定されていないと既定高さ 100px に膨張して下部ボタンが押し出されます' % panel,
            )
        self.assertNotIn("$btns.Dock = 'Bottom'", body)
        self.assertIn("$btns.Dock = 'Fill'", body)
        self.assertIn('$root.Controls.Add($btns, 0, 6)', body)
        self.assertIn('$f.Add_Load({ Update-AnalyzeDialogLayout $this })', body)
        self.assertIn('Update-AnalyzeDialogLayout $f', body)


@unittest.skipUnless(WINDOWS and POWERSHELL, 'Windows Forms と Windows PowerShell が必要です')
class EmulationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls._wd = workdir()
        cls.tmp = cls._wd.__enter__()
        cls.results = emulate(cls.tmp)

    @classmethod
    def tearDownClass(cls):
        cls._wd.__exit__(None, None, None)

    def test_issue_codes(self):
        for (name, _data, _d, _q, _n, _i, _e, codes, _cmp) in CASES:
            with self.subTest(name):
                r = self.results[name]
                self.assertNotIn('error', r)
                self.assertEqual(sorted(as_list(r['codes'])), sorted(codes))

    def test_unchanged_save_is_byte_identical(self):
        # 編集していない行は、元のテキストのまま書き出す（引用符・改行・BOM・文字コードを含めて同じ）
        for (name, *_rest) in CASES:
            with self.subTest(name):
                self.assertTrue(self.results[name]['same'])

    def test_known_jmeter_reads(self):
        # JMeter 5.6.3 で確かめた読み方（JMETER_HOME が無い環境でも確認する）
        r = self.results
        self.assertEqual(as_list(r['q_blank']['rows'][1]['values']), [''])              # 引用符あり: 空行 = 空の値 1 つ
        self.assertEqual(as_list(r['t_blank']['rows'][1]['values']), [])                # 引用符なし: 空行 = <EOF>
        self.assertEqual(as_list(r['bom_hdr']['names']), ['A', 'B'])                     # UTF-8 の BOM は除く
        self.assertEqual(as_list(r['q_multiline']['rows'][0]['values']), ['x\r\ny', 'b1'])
        self.assertEqual(r['q_plainquote']['rows'][0]['error'], 'plain')                 # 読めない行のあと、行の残りを次の回に読む
        self.assertEqual(as_list(r['q_plainquote']['rows'][1]['values']), ['c', 'd'])
        self.assertEqual(as_list(r['q_afterquote']['rows'][1]['values']), ['', 'd'])
        self.assertEqual(as_list(r['t_hdr_quote']['names']), ['A', 'B C'])              # 1 行目は引用符を解釈する
        self.assertEqual(as_list(r['t_hdr_quote']['rows'][0]['values']), ['a1', '"b1"'])  # データは解釈しない
        self.assertEqual(as_list(r['names_trunc']['names']), ['A', 'B', 'C'])
        self.assertEqual(as_list(r['spaces']['names']), ['A', 'B'])
        self.assertEqual(as_list(r['spaces']['rows'][0]['values']), [' a1 ', ' b1 '])
        self.assertEqual(as_list(r['multi_delim_q']['names']), ['A', '', 'B'])
        self.assertEqual(as_list(r['multi_delim_n']['rows'][0]['values']), ['a1', 'b1'])
        self.assertEqual(r['q_unclosed']['rows'][0]['error'], 'unclosed')
        self.assertEqual(r['sjis_as_utf8']['enc'], 'Shift_JIS')

    @unittest.skipUnless(JMETER_READY, 'JMETER_HOME（JMeter 5.6.3）と Java が必要です')
    def test_matches_jmeter(self):
        # 同じファイルを JMeter 5.6.3 の CSV Data Set（recycle=false）で読み、1 回ごとの変数の値を比べる
        groups = []
        expect = {}
        for (name, _data, delim, quoted, names, ignore, enc, _codes, compare) in CASES:
            r = self.results[name]
            if not compare or r.get('fatal'):
                continue
            probe, iters = expected_iterations(as_list(r['names']), as_list(r['rows']), len(as_list(r['rows'])) + 1)
            if not probe:
                continue
            expect[name] = iters
            groups.append(self._thread_group(name, self.tmp / (name + '.dat'), delim, quoted, names, ignore, enc, probe, len(iters)))
        self.assertGreaterEqual(len(expect), 20)
        probe_dir = self.tmp / 'probe'
        probe_dir.mkdir(exist_ok=True)
        jmx = self.tmp / 'probe.jmx'
        jmx.write_text(
            '<?xml version="1.0" encoding="UTF-8"?>\n<jmeterTestPlan version="1.2" properties="5.0" jmeter="5.6.3"><hashTree>'
            '<TestPlan guiclass="TestPlanGui" testclass="TestPlan" testname="probe" enabled="true">'
            '<boolProp name="TestPlan.serialize_threadgroups">true</boolProp>'
            '<elementProp name="TestPlan.user_defined_variables" elementType="Arguments"><collectionProp name="Arguments.arguments">'
            '<elementProp name="PROBE_DIR" elementType="Argument"><stringProp name="Argument.name">PROBE_DIR</stringProp>'
            '<stringProp name="Argument.value">%s</stringProp><stringProp name="Argument.metadata">=</stringProp></elementProp>'
            '</collectionProp></elementProp></TestPlan><hashTree>%s</hashTree></hashTree></jmeterTestPlan>\n'
            % (escape(probe_dir.as_posix()), ''.join(groups)), encoding='utf-8')
        launcher = JMETER / 'bin' / ('jmeter.bat' if WINDOWS else 'jmeter')
        r = subprocess.run([str(launcher), '-n', '-t', str(jmx), '-j', str(self.tmp / 'jmeter.log'), '-l', str(self.tmp / 'r.jtl')],
                           stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=600)
        self.assertEqual(r.returncode, 0, r.stdout.decode('utf-8', 'replace'))
        for name, iters in expect.items():
            with self.subTest(name):
                out = (probe_dir / (name + '.txt')).read_text(encoding='utf-8').splitlines()
                got = []
                for line in out:
                    parts = line.split('\t')[1:]
                    got.append([p.replace('\\t', '\t').replace('\\n', '\n').replace('\\r', '\r').replace('\\\\', '\\') for p in parts])
                self.assertEqual(got, iters)

    @staticmethod
    def _thread_group(name, path, delim, quoted, names, ignore, enc, probe, loops):
        return (
            '<ThreadGroup guiclass="ThreadGroupGui" testclass="ThreadGroup" testname="%s" enabled="true">'
            '<stringProp name="ThreadGroup.on_sample_error">continue</stringProp>'
            '<elementProp name="ThreadGroup.main_controller" elementType="LoopController" guiclass="LoopControlPanel" testclass="LoopController" enabled="true">'
            '<boolProp name="LoopController.continue_forever">false</boolProp><stringProp name="LoopController.loops">%d</stringProp></elementProp>'
            '<stringProp name="ThreadGroup.num_threads">1</stringProp><stringProp name="ThreadGroup.ramp_time">0</stringProp></ThreadGroup><hashTree>'
            '<CSVDataSet guiclass="TestBeanGUI" testclass="CSVDataSet" testname="csv" enabled="true">'
            '<stringProp name="delimiter">%s</stringProp><stringProp name="fileEncoding">%s</stringProp><stringProp name="filename">%s</stringProp>'
            '<boolProp name="ignoreFirstLine">%s</boolProp><boolProp name="quotedData">%s</boolProp><boolProp name="recycle">false</boolProp>'
            '<stringProp name="shareMode">shareMode.group</stringProp><boolProp name="stopThread">false</boolProp>'
            '<stringProp name="variableNames">%s</stringProp></CSVDataSet><hashTree/>'
            '<JSR223Sampler guiclass="TestBeanGUI" testclass="JSR223Sampler" testname="probe" enabled="true">'
            '<stringProp name="scriptLanguage">groovy</stringProp><stringProp name="parameters">%s</stringProp>'
            '<stringProp name="cacheKey">true</stringProp><stringProp name="script">%s</stringProp></JSR223Sampler><hashTree/></hashTree>'
            % (name, loops, escape(delim), enc, escape(path.as_posix()), str(ignore).lower(), str(quoted).lower(), escape(names),
               escape('|'.join(probe)), escape(GROOVY)))


@unittest.skipUnless(WINDOWS and POWERSHELL, 'Windows PowerShell が必要です')
class CheckCommandTests(unittest.TestCase):
    def test_check_finds_jmx_and_reports(self):
        with workdir() as tmp:
            data = tmp / 'data'
            data.mkdir()
            (data / 'users.csv').write_bytes(b'\xef\xbb\xbfUSER,PASS\r\nu1,p1\r\n\r\nu3\r\n')
            (tmp / 'plan.jmx').write_text(
                '<?xml version="1.0" encoding="UTF-8"?><jmeterTestPlan version="1.2"><hashTree>'
                '<TestPlan guiclass="TestPlanGui" testclass="TestPlan" testname="計画" enabled="true"/><hashTree>'
                '<CSVDataSet guiclass="TestBeanGUI" testclass="CSVDataSet" testname="ユーザー" enabled="true">'
                '<stringProp name="delimiter">,</stringProp><stringProp name="fileEncoding">UTF-8</stringProp>'
                '<stringProp name="filename">${__P(USERS,data/users.csv)}</stringProp><boolProp name="ignoreFirstLine">true</boolProp>'
                '<boolProp name="quotedData">true</boolProp><stringProp name="variableNames">USER,PASS</stringProp></CSVDataSet><hashTree/>'
                '</hashTree></hashTree></jmeterTestPlan>', encoding='utf-8')
            code, out = run_ps('-File', EDITOR, '-Check', data / 'users.csv', '-ReportJson', tmp / 'r.json')
            self.assertEqual(code, 2, out)                    # エラーあり
            rep = json.loads((tmp / 'r.json').read_text(encoding='utf-8'))
            self.assertIn('ユーザー', rep['source'])
            self.assertEqual(rep['settings']['variableNames'], 'USER,PASS')
            self.assertTrue(rep['settings']['ignoreFirstLine'])
            self.assertEqual(sorted(i['code'] for i in rep['issues']), ['E_BLANK', 'E_FEWER'])
            blank = [i for i in rep['issues'] if i['code'] == 'E_BLANK'][0]
            self.assertEqual(blank['locations'][0]['dataRow'], 2)
            self.assertEqual(blank['fixCode'], 'DELETE_BLANK')
            # 同じ JSON 出力先で設定を上書き（1 行目を読み飛ばさない）→ 見出しがデータとして読まれる警告
            code, out = run_ps('-File', EDITOR, '-Check', data / 'users.csv', '-IgnoreFirstLine', 'false', '-ReportJson', tmp / 'r.json')
            rep = json.loads((tmp / 'r.json').read_text(encoding='utf-8'))
            self.assertEqual(rep['names'], ['USER', 'PASS'])
            self.assertIn('W_HEADER_AS_DATA', [i['code'] for i in rep['issues']])
            self.assertIn('コマンドで指定', rep['source'])
            (data / 'users.csv').write_bytes(b'USER,PASS\r\nu1,p1\r\n')
            code, out = run_ps('-File', EDITOR, '-Check', data / 'users.csv')
            self.assertEqual(code, 0, out)
            code, out = run_ps('-File', EDITOR, '-Check', tmp / 'none.csv')
            self.assertEqual(code, 3, out)

    def test_check_rejects_output_collision_and_preserves_files(self):
        with workdir() as tmp:
            data = tmp / 'data'
            data.mkdir()
            csv_path = data / 'users.csv'
            csv_orig = b'\xef\xbb\xbfUSER,PASS\r\nu1,p1\r\n'
            csv_path.write_bytes(csv_orig)
            jmx_path = tmp / 'plan.jmx'
            jmx_orig = (
                '<?xml version="1.0" encoding="UTF-8"?><jmeterTestPlan version="1.2"><hashTree>'
                '<TestPlan guiclass="TestPlanGui" testclass="TestPlan" testname="計画" enabled="true"/><hashTree>'
                '<CSVDataSet guiclass="TestBeanGUI" testclass="CSVDataSet" testname="ユーザー" enabled="true">'
                '<stringProp name="delimiter">,</stringProp><stringProp name="fileEncoding">UTF-8</stringProp>'
                '<stringProp name="filename">data/users.csv</stringProp><boolProp name="ignoreFirstLine">true</boolProp>'
                '<boolProp name="quotedData">true</boolProp><stringProp name="variableNames">USER,PASS</stringProp></CSVDataSet><hashTree/>'
                '</hashTree></hashTree></jmeterTestPlan>'
            ).encode('utf-8')
            jmx_path.write_bytes(jmx_orig)
            alt_csv = str(data / '..' / 'DATA' / 'USERS.CSV')
            alt_jmx = str(data / '..' / 'PLAN.JMX')
            for bad_json, target_file, orig_bytes in (
                (str(csv_path), csv_path, csv_orig),
                (alt_csv, csv_path, csv_orig),
                (str(jmx_path), jmx_path, jmx_orig),
                (alt_jmx, jmx_path, jmx_orig),
            ):
                with self.subTest(report_json=bad_json):
                    code, out = run_ps('-File', EDITOR, '-Check', csv_path, '-ReportJson', bad_json)
                    self.assertEqual(code, 3, out)
                    self.assertEqual(target_file.read_bytes(), orig_bytes)
            # 明示 -Jmx 指定先との衝突も拒否
            other_jmx = tmp / 'explicit.jmx'
            other_jmx.write_bytes(jmx_orig)
            code, out = run_ps('-File', EDITOR, '-Check', csv_path, '-Jmx', other_jmx, '-ReportJson', other_jmx)
            self.assertEqual(code, 3, out)
            self.assertEqual(other_jmx.read_bytes(), jmx_orig)
            # 別パスなら正常に出力できる
            ok_json = tmp / 'check_ok.json'
            code, out = run_ps('-File', EDITOR, '-Check', csv_path, '-ReportJson', ok_json)
            self.assertEqual(code, 0, out)
            self.assertTrue(ok_json.is_file())
            self.assertEqual(csv_path.read_bytes(), csv_orig)

    def test_sample_data_files_have_no_problems(self):
        # STb4 のヘッダ・ボディ CSV は UTF-8、引用符あり、1 行目を列名として読む。
        # standard の既存 CSV は引き続き JMX の CSV Data Set を自動検出する。
        for p in [ROOT / 'output' / 'data' / 'testdata.csv'] + sorted((ROOT / 'output' / 'stb4' / 'data').glob('*.csv')):
            with self.subTest(p.name), workdir() as tmp:
                code, out = run_ps('-File', EDITOR, '-Check', p, '-ReportJson', tmp / 'r.json')
                self.assertEqual(code, 0, out)
                rep = json.loads((tmp / 'r.json').read_text(encoding='utf-8'))
                if p.name == 'testdata.csv':
                    self.assertTrue(rep['source'].startswith('JMX '), rep['source'])
                self.assertEqual(rep['settings']['delimiter'], ',')


FILL_HARNESS = r'''
param([string]$Editor, [string]$Out)
$ErrorActionPreference = 'Stop'
. $Editor
Initialize-Core
$R = [ordered]@{}

# 1. 連番 (seq): 開始・増分・ゼロ埋め・連続回数
$s1 = New-Object JmCsvEditor.FillSpec
$s1.Pattern = 'seq'; $s1.Start = 10; $s1.Step = -2; $s1.PadWidth = 4; $s1.RepeatEach = 2
$R.seq = [string[]]([JmCsvEditor.DataGenerator]::Generate($s1, 6))

# 2. 固定文字列 + 連番 (prefix-seq)
$s2 = New-Object JmCsvEditor.FillSpec
$s2.Pattern = 'prefix-seq'; $s2.Prefix = 'USER_'; $s2.Suffix = '@ex.test'; $s2.Start = 1; $s2.Step = 1; $s2.PadWidth = 3
$R.prefixSeq = [string[]]([JmCsvEditor.DataGenerator]::Generate($s2, 3))

# 3. ランダム文字列 (random): シード再現・ユニーク(小空間 Fisher-Yates & 大空間 HashSet)・UUID・容量超過エラー
$s3a = New-Object JmCsvEditor.FillSpec
$s3a.Pattern = 'random'; $s3a.Charset = 'custom'; $s3a.CustomChars = 'AB'; $s3a.MinLength = 2; $s3a.MaxLength = 2; $s3a.Unique = $true; $s3a.Seed = 'seed1'
$g3a = [JmCsvEditor.DataGenerator]::Generate($s3a, 4)
$g3b = [JmCsvEditor.DataGenerator]::Generate($s3a, 4)
$R.randSmallSame = (($g3a -join ',') -eq ($g3b -join ','))
$R.randSmallDistinct = (@($g3a | Select-Object -Unique).Count)
$R.randOverflowErr = [JmCsvEditor.DataGenerator]::Validate($s3a, 5)

$s3l = New-Object JmCsvEditor.FillSpec
$s3l.Pattern = 'random'; $s3l.Charset = 'lower-num'; $s3l.MinLength = 6; $s3l.MaxLength = 10; $s3l.Prefix = 'TK_'; $s3l.Suffix = '_X'; $s3l.Unique = $true; $s3l.Seed = '42'
$g3l = [JmCsvEditor.DataGenerator]::Generate($s3l, 50)
$R.randLargeDistinct = (@($g3l | Select-Object -Unique).Count)
$R.randLargePrefixOk = (@($g3l | Where-Object { $_ -like 'TK_*_X' }).Count)

$s3u = New-Object JmCsvEditor.FillSpec
$s3u.Pattern = 'random'; $s3u.Charset = 'uuid'; $s3u.Seed = 'u1'; $s3u.Unique = $true
$g3u1 = [JmCsvEditor.DataGenerator]::Generate($s3u, 3)
$g3u2 = [JmCsvEditor.DataGenerator]::Generate($s3u, 3)
$R.uuidSame = (($g3u1 -join ',') -eq ($g3u2 -join ','))
$R.uuidLen = $g3u1[0].Length

# 4. 複数文字列の繰り返し (list): cycle / bounce / random + RepeatEach
$s4c = New-Object JmCsvEditor.FillSpec
$s4c.Pattern = 'list'; $s4c.Items = [string[]]@('RED', 'BLUE', 'GREEN'); $s4c.Order = 'cycle'; $s4c.RepeatEach = 2
$R.listCycle = [string[]]([JmCsvEditor.DataGenerator]::Generate($s4c, 7))
$s4b = New-Object JmCsvEditor.FillSpec
$s4b.Pattern = 'list'; $s4b.Items = [string[]]@('A', 'B', 'C'); $s4b.Order = 'bounce'; $s4b.RepeatEach = 1
$R.listBounce = [string[]]([JmCsvEditor.DataGenerator]::Generate($s4b, 7))
$s4r = New-Object JmCsvEditor.FillSpec
$s4r.Pattern = 'list'; $s4r.Items = [string[]]@('X', 'Y', 'Z'); $s4r.Order = 'random'; $s4r.Seed = 's9'
$g4r1 = [JmCsvEditor.DataGenerator]::Generate($s4r, 10)
$g4r2 = [JmCsvEditor.DataGenerator]::Generate($s4r, 10)
$R.listRandSame = (($g4r1 -join ',') -eq ($g4r2 -join ','))

# 5. 範囲数値の繰り返し (range): 昇順/降順・cycle/bounce/random・接頭辞/接尾辞・ゼロ埋め
$s5a = New-Object JmCsvEditor.FillSpec
$s5a.Pattern = 'range'; $s5a.Start = 1; $s5a.End = 5; $s5a.Step = 2; $s5a.PadWidth = 2; $s5a.Prefix = 'P'; $s5a.Order = 'cycle'
$R.rangeAsc = [string[]]([JmCsvEditor.DataGenerator]::Generate($s5a, 5))
$s5d = New-Object JmCsvEditor.FillSpec
$s5d.Pattern = 'range'; $s5d.Start = 3; $s5d.End = 1; $s5d.Step = 1; $s5d.Order = 'bounce'
$R.rangeDescBounce = [string[]]([JmCsvEditor.DataGenerator]::Generate($s5d, 6))

# 6. 固定文字列 (fixed)
$s6 = New-Object JmCsvEditor.FillSpec
$s6.Pattern = 'fixed'; $s6.FixedValue = 'ACTIVE'
$R.fixed = [string[]]([JmCsvEditor.DataGenerator]::Generate($s6, 3))

# 7. CsvDoc.AutoAddRows（指定列以外は空白）+ UpdateColumnValues（他列は維持・all/blank/nonblank）+ 1 回で Undo / Redo
$doc = New-Object JmCsvEditor.CsvDoc
$doc.Load("ID,NAME,STATUS`r`n1,Alice,`r`n2,,KEEP`r`n", $null)
$frAdd = $doc.AutoAddRows($doc.Recs.Count, 1, $s2, 2, $null)
$R.addCount = $frAdd.Added
$R.addFirst = $frAdd.FirstRec
$R.addRows = @(($doc.Recs[3].F -join '|'), ($doc.Recs[4].F -join '|'))
$R.addUndoLabel = $doc.UndoLabel
# Undo で 1 回で戻る
[void]$doc.Undo()
$R.afterAddUndo = $doc.DataCount
# Redo で戻る
[void]$doc.Redo()
$R.afterAddRedo = $doc.DataCount

# 範囲指定 (データ 2～4 行目) で STATUS 列の「空白セルのみ」を更新 → 行 2(KEEP) はスキップ、行 3,4 が更新、他列はそのまま
$rangeRecs = $doc.RangeDataRecs(4, 2) # 逆順でも 2..4 になる
$frUpd = $doc.UpdateColumnValues($rangeRecs, 2, $s6, 'blank', $null)
$R.updUpdated = $frUpd.Updated
$R.updSkipped = $frUpd.Skipped
$R.updRows = @(($doc.Recs[1].F -join '|'), ($doc.Recs[2].F -join '|'), ($doc.Recs[3].F -join '|'), ($doc.Recs[4].F -join '|'))
$R.updUndoLabel = $doc.UndoLabel
[void]$doc.Undo()
$R.afterUpdUndo = @(($doc.Recs[2].F -join '|'), ($doc.Recs[3].F -join '|'), ($doc.Recs[4].F -join '|'))

# 空白クリア (fixed = '')
$sBlank = New-Object JmCsvEditor.FillSpec
$sBlank.Pattern = 'fixed'; $sBlank.FixedValue = ''
$frClr = $doc.UpdateColumnValues($doc.AllDataRecs(), 2, $sBlank, 'nonblank', $null)
$R.clrUpdated = $frClr.Updated
$R.clrSkipped = $frClr.Skipped
$R.clrRow2 = ($doc.Recs[2].F -join '|')

# 空ファイル（0 行）への AutoAddRows → 見出し + データ行が作られ、1 回の Undo で空に戻る
$emptyDoc = New-Object JmCsvEditor.CsvDoc
$emptyDoc.S.VariableNames = 'A,B'
$emptyDoc.S.IgnoreFirstLine = $true
$emptyDoc.Load('', $null)
$frEmpty = $emptyDoc.AutoAddRows(0, 0, $s1, 2, $null)
$R.emptyRecs = $emptyDoc.Recs.Count
$R.emptyHdr = ($emptyDoc.Recs[0].F -join '|')
$R.emptyRow1 = ($emptyDoc.Recs[1].F -join '|')
[void]$emptyDoc.Undo()
$R.emptyAfterUndo = $emptyDoc.Recs.Count

[IO.File]::WriteAllText($Out, (ConvertTo-Json $R -Depth 5), (New-Object Text.UTF8Encoding($false)))
'''


@unittest.skipUnless(WINDOWS and POWERSHELL, 'Windows PowerShell が必要です')
class DataGeneratorTests(unittest.TestCase):
    def test_generator_and_doc_operations(self):
        with workdir() as tmp:
            (tmp / 'fill.ps1').write_bytes(b'\xef\xbb\xbf' + FILL_HARNESS.encode('utf-8'))
            code, out = run_ps('-File', tmp / 'fill.ps1', EDITOR, tmp / 'fill.json')
            self.assertEqual(code, 0, out)
            r = json.loads((tmp / 'fill.json').read_text(encoding='utf-8'))
            self.assertEqual(r['seq'], ['0010', '0010', '0008', '0008', '0006', '0006'])
            self.assertEqual(r['prefixSeq'], ['USER_001@ex.test', 'USER_002@ex.test', 'USER_003@ex.test'])
            self.assertTrue(r['randSmallSame'])
            self.assertEqual(r['randSmallDistinct'], 4)
            self.assertTrue(r['randOverflowErr'])
            self.assertEqual(r['randLargeDistinct'], 50)
            self.assertEqual(r['randLargePrefixOk'], 50)
            self.assertTrue(r['uuidSame'])
            self.assertEqual(r['uuidLen'], 36)
            self.assertEqual(r['listCycle'], ['RED', 'RED', 'BLUE', 'BLUE', 'GREEN', 'GREEN', 'RED'])
            self.assertEqual(r['listBounce'], ['A', 'B', 'C', 'B', 'A', 'B', 'C'])
            self.assertTrue(r['listRandSame'])
            self.assertEqual(r['rangeAsc'], ['P01', 'P03', 'P05', 'P01', 'P03'])
            self.assertEqual(r['rangeDescBounce'], ['3', '2', '1', '2', '3', '2'])
            self.assertEqual(r['fixed'], ['ACTIVE', 'ACTIVE', 'ACTIVE'])
            # AutoAddRows: 指定列以外は空白・1 回で Undo/Redo
            self.assertEqual(r['addCount'], 2)
            self.assertEqual(r['addFirst'], 3)
            self.assertEqual(r['addRows'], ['|USER_001@ex.test|', '|USER_002@ex.test|'])
            self.assertIn('自動追加', r['addUndoLabel'])
            self.assertEqual(r['afterAddUndo'], 2)
            self.assertEqual(r['afterAddRedo'], 4)
            # UpdateColumnValues: 他列を維持・blank 条件・範囲指定・Undo
            self.assertEqual(r['updUpdated'], 2)
            self.assertEqual(r['updSkipped'], 1)
            self.assertEqual(r['updRows'], ['1|Alice|', '2||KEEP', '|USER_001@ex.test|ACTIVE', '|USER_002@ex.test|ACTIVE'])
            self.assertIn('一括更新', r['updUndoLabel'])
            self.assertEqual(r['afterUpdUndo'], ['2||KEEP', '|USER_001@ex.test|', '|USER_002@ex.test|'])
            # 空白クリア (nonblank)
            self.assertEqual(r['clrUpdated'], 1)
            self.assertEqual(r['clrSkipped'], 3)
            self.assertEqual(r['clrRow2'], '2||')
            # 空ファイルへの AutoAddRows
            self.assertEqual(r['emptyRecs'], 3)
            self.assertEqual(r['emptyHdr'], 'A|B')
            self.assertEqual(r['emptyRow1'], '0010|')
            self.assertEqual(r['emptyAfterUndo'], 0)


@unittest.skipUnless(WINDOWS and POWERSHELL, 'Windows PowerShell が必要です')
class BatchFillCommandTests(unittest.TestCase):
    def test_update_respects_replace_lock_and_can_retry_after_close(self):
        with workdir() as tmp:
            src = tmp / 'values.csv'
            original = b'ID,VALUE\r\n1,old\r\n'
            src.write_bytes(original)
            args = ('-File', EDITOR, '-UpdateColumn', src, '-Column', 'VALUE',
                    '-Pattern', 'fixed', '-Values', 'new', '-NoBackup')
            # Windows の通常の読み取りハンドルは書き込みを許可するが、置換を許可しない。
            # 置換に失敗しても、上書きコピーで元のデータを書き換えてはいけない。
            with src.open('rb') as handle:
                code, out = run_ps(*args)
                self.assertEqual(code, 3, out)
                self.assertEqual(handle.read(), original)
            self.assertEqual(src.read_bytes(), original)
            self.assertEqual(list(tmp.glob('*.tmp')), [])
            code, out = run_ps(*args)
            self.assertEqual(code, 0, out)
            self.assertEqual(src.read_bytes(), original.replace(b'old', b'new'))
            self.assertEqual(list(tmp.glob('*.tmp')), [])

    def test_cli_autoadd_and_update_column(self):
        with workdir() as tmp:
            csv_path = tmp / 'users.csv'
            csv_path.write_bytes(b'USER_ID,ROLE,SCORE\r\nU001,admin,\r\nU002,,10\r\n')
            out_add = tmp / 'added.csv'
            # 1. -AutoAdd: 固定文字列 + 連番（指定列以外は空白）
            code, out = run_ps(
                '-File', EDITOR, '-AutoAdd', csv_path, '-Column', 'USER_ID',
                '-Pattern', 'prefix-seq', '-Prefix', 'U', '-Start', '3', '-Pad', '3', '-Count', '3',
                '-OutPath', out_add, '-NoBackup',
            )
            self.assertEqual(code, 0, out)
            self.assertEqual(
                out_add.read_bytes().decode('utf-8'),
                'USER_ID,ROLE,SCORE\r\nU001,admin,\r\nU002,,10\r\nU003,,\r\nU004,,\r\nU005,,\r\n',
            )
            # 2. -UpdateColumn: 複数文字列の繰り返し（空白セルだけ更新・他列は維持）
            code, out = run_ps(
                '-File', EDITOR, '-UpdateColumn', out_add, '-Column', 'ROLE',
                '-Pattern', 'list', '-Values', 'member,guest', '-UpdateMode', 'blank', '-NoBackup',
            )
            self.assertEqual(code, 0, out)
            self.assertEqual(
                out_add.read_bytes().decode('utf-8'),
                'USER_ID,ROLE,SCORE\r\nU001,admin,\r\nU002,member,10\r\nU003,guest,\r\nU004,member,\r\nU005,guest,\r\n',
            )
            # 3. -UpdateColumn: 範囲数値の繰り返し（行範囲 3..5 に反映）
            code, out = run_ps(
                '-File', EDITOR, '-UpdateColumn', out_add, '-Column', '3',
                '-Pattern', 'range', '-Start', '100', '-End', '200', '-Step', '50',
                '-RowStart', '3', '-RowEnd', '5', '-NoBackup',
            )
            self.assertEqual(code, 0, out)
            self.assertEqual(
                out_add.read_bytes().decode('utf-8'),
                'USER_ID,ROLE,SCORE\r\nU001,admin,\r\nU002,member,10\r\nU003,guest,100\r\nU004,member,150\r\nU005,guest,200\r\n',
            )
            # 3b. .bat 経由の -UpdateColumn（単一行範囲・空文字クリア）でも正常終了すること
            r_bat = subprocess.run(
                ['cmd.exe', '/d', '/c', str(BAT), '-UpdateColumn', str(out_add), '-Column', 'SCORE',
                 '-Pattern', 'fixed', '-Values', '', '-RowStart', '3', '-RowEnd', '3', '-NoBackup'],
                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120,
            )
            self.assertEqual(r_bat.returncode, 0, r_bat.stdout.decode('cp932', errors='replace'))
            self.assertEqual(
                out_add.read_bytes().decode('utf-8'),
                'USER_ID,ROLE,SCORE\r\nU001,admin,\r\nU002,member,10\r\nU003,guest,\r\nU004,member,150\r\nU005,guest,200\r\n',
            )
            # 4. 不正な列名・不正なパターン・モード競合は終了コード 3
            code, _ = run_ps('-File', EDITOR, '-AutoAdd', out_add, '-Column', 'NO_SUCH_COL', '-Count', '1', '-NoBackup')
            self.assertEqual(code, 3)
            code, _ = run_ps('-File', EDITOR, '-UpdateColumn', out_add, '-Column', '1', '-Pattern', 'bogus', '-NoBackup')
            self.assertEqual(code, 3)
            code, _ = run_ps('-File', EDITOR, '-AutoAdd', '-UpdateColumn', out_add, '-Column', '1', '-NoBackup')
            self.assertEqual(code, 3)
            code, _ = run_ps('-File', EDITOR, '-Check', '-AutoAdd', out_add, '-Column', '1', '-NoBackup')
            self.assertEqual(code, 3)


# 画面の操作（画面外に開いたウィンドウで、メニューと同じ関数を呼ぶ。メッセージは自動で答える）
GUI = r'''
param([string]$Editor, [string]$Dir, [string]$Out)
$ErrorActionPreference = 'Stop'
$env:APPDATA = Join-Path $Dir 'appdata'
$env:LOCALAPPDATA = Join-Path $Dir 'localappdata'
. $Editor
Initialize-Core
[JmCsvEditor.Native]::DpiAware()
[System.Windows.Forms.Application]::EnableVisualStyles()
Initialize-AppState
$form = New-MainForm
$form.StartPosition = 'Manual'
$form.Location = New-Object System.Drawing.Point(-5000, -5000)
$form.ShowInTaskbar = $false
$form.Show()
$App = $script:App
$R = [ordered]@{}
$script:Answers = New-Object System.Collections.Generic.Queue[string]
$script:Messages = New-Object System.Collections.Generic.List[string]
function Show-Msg([string]$text, [string]$buttons = 'OK', [string]$kind = 'info', [string]$title = '') {
    $script:Messages.Add($text)
    if ($script:Answers.Count -gt 0) { return $script:Answers.Dequeue() }
    if ($buttons -like 'Yes*') { return 'Yes' }
    return 'OK'
}
$script:DialogAction = 'fix'
$script:Dialogs = New-Object System.Collections.Generic.List[string]
function Show-CheckDialog($cr, [string]$mode) {
    $script:Dialogs.Add((@($cr.Issues | ForEach-Object { $_.Code }) -join ','))
    if ($script:DialogAction -eq 'fix') {
        $codes = New-Object System.Collections.Generic.List[string]
        foreach ($i in $cr.Issues) { if ($i.FixCode -and $i.FixDefault -and -not $codes.Contains($i.FixCode)) { $codes.Add($i.FixCode) } }
        if ($codes.Count -gt 0) { return @{ Action = 'fix'; Codes = $codes } }
    }
    return @{ Action = $script:DialogAction }
}
function Show-InputBox([string]$title, [string]$prompt, [string]$value = '', [string]$note = '') {
    if ($script:Inputs.Count -gt 0) { return $script:Inputs.Dequeue() }
    return $value
}
$script:Inputs = New-Object System.Collections.Generic.Queue[string]
function Pump { for ($i = 0; $i -lt 3; $i++) { [System.Windows.Forms.Application]::DoEvents() } }
function B64([string]$p) { [Convert]::ToBase64String([IO.File]::ReadAllBytes($p)) }
$d1 = Join-Path $Dir 'proj\data\users.csv'
$orig = B64 $d1

# 1. JMX から CSV Data Set を見つけて開く
Open-CsvFile $d1 -NoConfirm
Pump
$d = $App.Doc
$R.link = $App.Link.TestName
$R.vars = $d.S.VariableNames
$R.headerOffset = $d.HeaderOffset
$R.rows = $App.Grid.RowCount
$R.check = $App.Ctl.StCheck.Text
$R.detail = $App.Ctl.DetailTitle.Text
$R.initialDetailRec = $App.DetailRec
$R.initialFieldsRec = $App.Fields.Rec
$R.initialFieldCount = $App.Fields.FieldCount
$R.initialEditor = $App.Editor.Text
# 2. 編集せずに保存 → 同じバイト列。バックアップが作られる
$R.saveUnchanged = Save-Document
$R.unchangedSame = ((B64 $d1) -eq $orig)
$R.backups = @(Get-ChildItem -LiteralPath (Get-BackupDir $d1) -File).Count
# 3. 値を編集して保存 → 編集した行だけが変わる
[void]$d.SetCell($d.HeaderOffset + 1, 2, 'a,b "c"')
$R.dirtyAfterEdit = (Test-DocDirty)
$R.title = $form.Text
$R.saveEdited = Save-Document
$R.edited = [IO.File]::ReadAllText($d1, [Text.Encoding]::UTF8)
# 4. 元に戻して保存 → 元のファイルと同じ
$App.Grid.UndoAction()
[void](Save-Document)
$R.undoSame = ((B64 $d1) -eq $orig)
# 5. 行の操作・貼り付け・絞り込み・検索
[void]$App.Grid.GoTo($d.HeaderOffset, 0)
$App.Grid.InsertRows($true, $false)
$R.afterInsert = $d.DataCount
$App.Grid.PasteText("x1`tx2`tx3`r`n")
$R.pasted = ($d.Recs[$App.Grid.CurrentRec].F -join '|')
$App.Grid.InsertRows($true, $true)
$R.afterDuplicate = $d.DataCount
$App.Grid.DeleteSelectedRows()
$R.afterDelete = $d.DataCount
$App.Ctl.FilterText.Text = 'u2'
Invoke-ApplyFilter
$App.Ctl.FilterText.Text = 'u3'
Invoke-ApplyFilter
$R.filtered = $App.Grid.RowCount
$R.filteredDetail = $App.Ctl.DetailTitle.Text
$R.filteredFieldsRec = $App.Fields.Rec
$R.filteredEditor = $App.Editor.Text
Clear-Filter
$R.unfiltered = $App.Grid.RowCount
$R.unfilteredSynced = ($App.DetailRec -eq $App.Grid.ActiveRec -and $App.Fields.Rec -eq $App.Grid.ActiveRec)
[void]$App.Grid.GoTo($d.HeaderOffset, 0)
$R.found = $App.Grid.FindNext('P3', $false, $false, $false, $true)
$R.foundRec = $App.Grid.CurrentRec - $d.HeaderOffset + 1
$n = $App.Grid.ReplaceAll('p', 'Q', $true, $false, $false)
$R.replaced = $n
$App.Grid.UndoAction()
# 6. 詳細の編集欄（改行を含む値）
Read-EditorField ($d.HeaderOffset + 1) 2
$App.Editor.Text = "line1`r`nline2"
Save-Editor
$R.editorValue = $d.Recs[$d.HeaderOffset + 1].Get(2)
# 一覧のセル・詳細の表の値を、DataGridView の編集の流れ（編集の開始 → 入力 → 確定）で編集する
[void]$App.Grid.GoTo($d.HeaderOffset + 2, 1)
[void]$App.Grid.BeginEdit($true)
$App.Grid.EditingControl.Text = 'cellEdit'
[void]$App.Grid.EndEdit()
$R.gridEdit = $d.Recs[$d.HeaderOffset + 2].Get(1)
[void]$App.Fields.SelectField(0)
$App.Fields.CurrentCell = $App.Fields.Item(2, $App.Fields.CurrentCell.RowIndex)
[void]$App.Fields.BeginEdit($true)
$App.Fields.EditingControl.Text = 'fieldEdit'
[void]$App.Fields.EndEdit()
$R.fieldEdit = $d.Recs[$d.HeaderOffset + 2].Get(0)
$R.fieldGridAfter = $App.Fields.FieldCount
# 6b. 左側一覧の行選択（行見出し選択・複数行選択・見出し表示からの復帰・詳細項目絞り込み）と右側詳細欄の同期・編集
[void]$App.Grid.GoTo($d.HeaderOffset, 0)
$App.Grid.ClearSelection()
$App.Grid.Rows[1].Selected = $true
Pump
$R.rowSelDetailRec = $App.DetailRec
$R.rowSelFieldsRec = $App.Fields.Rec
$R.rowSelDetailTitle = $App.Ctl.DetailTitle.Text
$R.rowSelEditor = $App.Editor.Text
$R.rowSelPos = $App.Ctl.StPos.Text
$App.Editor.Text = 'rowSelEdited'
Save-Editor
$R.rowSelSaved = $d.Recs[$d.HeaderOffset + 1].Get(0)
$R.rowSelRow1Untouched = $d.Recs[$d.HeaderOffset].Get(0)
$App.Grid.Rows[2].Selected = $true
Pump
$R.multiSelSub = $App.Ctl.DetailSub.Text
$R.multiSelPos = $App.Ctl.StPos.Text
[void]$App.Fields.SelectField(2)
Pump
$R.multiSelKept = $App.Grid.Rows.GetRowCount('Selected')
$App.Ctl.FieldFilter.Text = 'PASS'
Pump
$R.fieldFilterCol = $App.EdCol
$App.Ctl.FieldFilter.Text = ''
Pump
Show-RowDetail 0
$R.hdrDetailTitle = $App.Ctl.DetailTitle.Text
$R.hdrPrevEnabled = $App.Ctl.DetailPrev.Enabled
$R.hdrNextEnabled = $App.Ctl.DetailNext.Enabled
Move-DetailRow 1
$R.afterHdrNextRec = $App.DetailRec
# 7. 読み取り専用
Set-ReadOnlyMode $true
$R.readOnlyEdit = $d.SetCell($d.HeaderOffset, 0, 'zzz')
Set-ReadOnlyMode $false
# 8. 保存前の確認: 列の足りない行を作る → 修正案（足りない列を補う）を適用して保存
[void]$d.SetFields($d.HeaderOffset, [string[]]@('only'), 'test', 0)
$script:Dialogs.Clear()
$R.saveFixed = Save-Document
$R.dialogs = $script:Dialogs.ToArray()
$R.fixedRow = ($d.Recs[$d.HeaderOffset].F -join '|')
$R.fixedFile = [IO.File]::ReadAllText($d1, [Text.Encoding]::UTF8)
# 9. 保存前の確認で「キャンセル」→ 保存しない
[void]$d.SetFields($d.HeaderOffset, [string[]]@('only2'), 'test', 0)
$script:DialogAction = 'cancel'
$before = B64 $d1
$R.saveCancelled = Save-Document
$R.cancelKept = ((B64 $d1) -eq $before)
$script:DialogAction = 'fix'
# 10. ほかのアプリで変更されたファイルの上書きは確認する（いいえ → 保存しない）
[void]$d.SetFields($d.HeaderOffset, [string[]]@('u9', 'p9', 'n9'), 'test', 0)
Start-Sleep -Milliseconds 50
[IO.File]::AppendAllText($d1, "ext,ext,ext`r`n")
$script:Answers.Enqueue('No')
$R.saveExternal = Save-Document
$R.externalAsked = (@($script:Messages | Where-Object { $_ -like '*ほかのアプリでファイルが変更*' }).Count -gt 0)
# 11. ロック中のファイル → 保存できない（元のファイル・一時ファイルは残らない）
$lock = [IO.File]::Open($d1, 'Open', 'Read', 'None')
$script:Answers.Enqueue('Yes')
$R.saveLocked = Save-Document
$lock.Dispose()
$R.tmpLeft = @(Get-ChildItem -LiteralPath (Split-Path $d1) -Filter '*.tmp' -Force).Count
# 12. 文字コード: Shift_JIS のファイル（JMeter は UTF-8）→ 修正案で UTF-8 にして保存
$d2 = Join-Path $Dir 'sjis\names.csv'
$script:Answers.Enqueue('No')
Open-CsvFile $d2
Pump
$R.sjisEnc = $App.Doc.EncKey
$R.sjisCheck = (@($App.LastCheck.Issues | ForEach-Object { $_.Code }) -join ',')
$R.saveSjis = Save-Document
$R.sjisBytes = B64 $d2
# 13. 列の操作（1 行目を変数名にする TSV）
$d3 = Join-Path $Dir 'tsv\body.tsv'
Open-CsvFile $d3 -NoConfirm
Pump
$App.MenuCol = 0
Invoke-InsertColumn $true
$R.colInserted = ($App.Doc.VarNames -join ',')
$App.MenuCol = 1
Invoke-DeleteColumn
$R.colDeleted = ($App.Doc.VarNames -join ',')
$App.Grid.UndoAction(); $App.Grid.UndoAction()
$R.colUndo = ($App.Doc.VarNames -join ',')
$App.MenuCol = 0
$script:Inputs.Enqueue('ID2')
Invoke-RenameColumn
$R.renamed = ($App.Doc.VarNames -join ',')
# 見出し変更を元に戻すと、絞り込み / 列移動コンボも連動して戻ること
$App.Grid.UndoAction()
$R.renameUndoCombo = [string]$App.Ctl.GoCol.Items[0]
$App.Grid.RedoAction()
# タブを含む値（引用符なしの TSV では書けない）→ 修正案で空白に置き換えて保存
[void]$App.Doc.SetCell(1, 1, "{`"a`":`t1}")
$R.saveTsv = Save-Document
$R.tsvFile = [IO.File]::ReadAllText($d3, [Text.Encoding]::UTF8)

# 14. 自動追加 / 一括更新ダイアログ + Undo ラベル + 絞り込み中の行削除
$dlg = New-FillDialog 'add' 0
$st = $dlg.Tag
$st.PatBox.SelectedIndex = 1 # 固定文字列 + 連番
$st.SeqPrefix.Text = 'AUTO_'
$st.SeqStart.Value = 1
$st.SeqPad.Value = 2
$st.AddCount.Value = 3
Update-FillDialogLayout $dlg
Update-FillDialogPreview $dlg
$R.fillAddPreviewRows = $st.PrevGrid.Rows.Count
Invoke-FillDialogExecute $dlg $false
$R.fillAddedCount = $App.Doc.DataCount
$R.fillAddedRows = @(($App.Doc.Recs[2].F -join '|'), ($App.Doc.Recs[3].F -join '|'), ($App.Doc.Recs[4].F -join '|'))
$R.fillUndoMenu = $App.Ctl.MiUndo.Text
$R.fillLastAddedStart = $App.LastAddedRange.StartRow1
$R.fillLastAddedEnd = $App.LastAddedRange.EndRow1
# 直前に追加した範囲 (2..4 行目) の 2 列目をリスト繰り返しで一括更新
$st.RbUpd.Checked = $true
$st.ColBox.SelectedIndex = 1
$st.UpdScope.SelectedIndex = 3
$st.RowStart.Value = $App.LastAddedRange.StartRow1
$st.RowEnd.Value = $App.LastAddedRange.EndRow1
$st.PatBox.SelectedIndex = 3 # 複数文字列の繰り返し
$st.LstText.Text = "X`r`nY"
Update-FillDialogLayout $dlg
Update-FillDialogPreview $dlg
Invoke-FillDialogExecute $dlg $false
$R.fillUpdRows = @(($App.Doc.Recs[2].F -join '|'), ($App.Doc.Recs[3].F -join '|'), ($App.Doc.Recs[4].F -join '|'))
$dlg.Dispose()
# 絞り込み中に行削除しても無関係な行が Pinned に入らないこと
$App.Ctl.FilterText.Text = 'AUTO_'
Invoke-ApplyFilter
$R.fillFilteredBeforeDel = $App.Grid.RowCount
[void]$App.Grid.GoTo($App.Grid.RecAt(0), 0)
$App.Grid.DeleteSelectedRows()
$R.fillFilteredAfterDel = $App.Grid.RowCount
$R.fillPinnedAfterDel = $App.Grid.Pinned.Count
Clear-Filter

$App.Doc.MarkDirty()
$form.Dispose()
[IO.File]::WriteAllText($Out, (ConvertTo-Json $R -Depth 5), (New-Object Text.UTF8Encoding($false)))
'''


@unittest.skipUnless(POWERSHELL and WINDOWS, 'Windows PowerShell が必要です')
class GuiTests(unittest.TestCase):
    def test_editing_workflow(self):
        with workdir() as tmp:
            data = tmp / 'proj' / 'data'
            data.mkdir(parents=True)
            original = b'USER,PASS,NOTE\r\nu1,p1,"multi\r\nline"\r\nu2,p2,n2\r\nu3,P3,"x,y"\r\n'
            (data / 'users.csv').write_bytes(original)
            (tmp / 'proj' / 'plan.jmx').write_text(
                '<?xml version="1.0" encoding="UTF-8"?><jmeterTestPlan version="1.2"><hashTree>'
                '<TestPlan guiclass="TestPlanGui" testclass="TestPlan" testname="計画" enabled="true"/><hashTree>'
                '<ThreadGroup guiclass="ThreadGroupGui" testclass="ThreadGroup" testname="TG" enabled="true"/><hashTree>'
                '<CSVDataSet guiclass="TestBeanGUI" testclass="CSVDataSet" testname="ユーザー" enabled="true">'
                '<stringProp name="delimiter">,</stringProp><stringProp name="fileEncoding">UTF-8</stringProp>'
                '<stringProp name="filename">${__P(USERS,data/users.csv)}</stringProp><boolProp name="ignoreFirstLine">true</boolProp>'
                '<boolProp name="quotedData">true</boolProp><stringProp name="variableNames">USER,PASS,NOTE</stringProp></CSVDataSet><hashTree/>'
                '<CSVDataSet guiclass="TestBeanGUI" testclass="CSVDataSet" testname="ほかのファイル" enabled="true">'
                '<stringProp name="filename">data/other.csv</stringProp></CSVDataSet><hashTree/>'
                '</hashTree></hashTree></hashTree></jmeterTestPlan>', encoding='utf-8')
            (tmp / 'sjis').mkdir()
            (tmp / 'sjis' / 'names.csv').write_bytes('NAME\r\n山田\r\n'.encode('cp932'))
            (tmp / 'tsv').mkdir()
            (tmp / 'tsv' / 'body.tsv').write_bytes(b'ID\tBODY\n1\t{"a":1}\n')
            (tmp / 'gui.ps1').write_bytes(b'\xef\xbb\xbf' + GUI.encode('utf-8'))
            code, out = run_ps('-File', tmp / 'gui.ps1', EDITOR, tmp, tmp / 'gui.json')
            self.assertEqual(code, 0, out)
            r = json.loads((tmp / 'gui.json').read_text(encoding='utf-8'))
            # JMX の CSV Data Set の設定で開く
            self.assertEqual(r['link'], 'ユーザー')
            self.assertEqual(r['vars'], 'USER,PASS,NOTE')
            self.assertEqual(r['headerOffset'], 1)
            self.assertEqual(r['rows'], 3)
            self.assertIn('問題なし', r['check'])
            self.assertIn('データ 1', r['detail'])
            self.assertEqual(r['initialDetailRec'], 1)
            self.assertEqual(r['initialFieldsRec'], 1)
            self.assertEqual(r['initialFieldCount'], 3)
            self.assertEqual(r['initialEditor'], 'u1')
            # 保存: 未変更は同じバイト列・バックアップ・編集した行だけが変わる・元に戻すと元どおり
            self.assertTrue(r['saveUnchanged'])
            self.assertTrue(r['unchangedSame'])
            self.assertEqual(r['backups'], 1)
            self.assertTrue(r['dirtyAfterEdit'])
            self.assertIn('users.csv *', r['title'])
            self.assertTrue(r['saveEdited'])
            self.assertEqual(r['edited'], 'USER,PASS,NOTE\r\nu1,p1,"multi\r\nline"\r\nu2,p2,"a,b ""c"""\r\nu3,P3,"x,y"\r\n')
            self.assertTrue(r['undoSame'])
            # 行の操作・貼り付け・絞り込み・検索・置換
            self.assertEqual(r['afterInsert'], 4)
            self.assertEqual(r['pasted'], 'x1|x2|x3')
            self.assertEqual(r['afterDuplicate'], 5)
            self.assertEqual(r['afterDelete'], 4)
            self.assertEqual(r['filtered'], 1)
            self.assertIn('データ 4', r['filteredDetail'])
            self.assertEqual(r['filteredFieldsRec'], 4)
            self.assertEqual(r['filteredEditor'], 'u3')
            self.assertEqual(r['unfiltered'], 4)
            self.assertTrue(r['unfilteredSynced'])
            self.assertTrue(r['found'])
            self.assertEqual(r['foundRec'], 4)
            self.assertEqual(r['replaced'], 2)
            self.assertEqual(r['editorValue'], 'line1\r\nline2')
            self.assertEqual(r['gridEdit'], 'cellEdit')
            self.assertEqual(r['fieldEdit'], 'fieldEdit')
            self.assertEqual(r['fieldGridAfter'], 3)
            # 左側一覧の行選択と右側詳細欄の同期・編集
            self.assertEqual(r['rowSelDetailRec'], 2)
            self.assertEqual(r['rowSelFieldsRec'], 2)
            self.assertIn('データ 2', r['rowSelDetailTitle'])
            self.assertEqual(r['rowSelEditor'], 'x1')
            self.assertIn('行 2', r['rowSelPos'])
            self.assertIn('1 行を選択', r['rowSelPos'])
            self.assertEqual(r['rowSelSaved'], 'rowSelEdited')
            self.assertEqual(r['rowSelRow1Untouched'], 'u1')
            self.assertIn('一覧で 2 行を選択中', r['multiSelSub'])
            self.assertIn('2 行を選択', r['multiSelPos'])
            self.assertEqual(r['multiSelKept'], 2)
            self.assertEqual(r['fieldFilterCol'], 1)
            self.assertIn('1 行目（見出し）', r['hdrDetailTitle'])
            self.assertFalse(r['hdrPrevEnabled'])
            self.assertTrue(r['hdrNextEnabled'])
            self.assertEqual(r['afterHdrNextRec'], 1)
            self.assertFalse(r['readOnlyEdit'])
            # 保存前の確認と修正案
            self.assertTrue(r['saveFixed'])
            self.assertEqual(r['dialogs'][0], 'E_FEWER')
            self.assertEqual(r['fixedRow'], 'only||')
            self.assertIn('\r\nonly,,\r\n', r['fixedFile'])
            self.assertFalse(r['saveCancelled'])
            self.assertTrue(r['cancelKept'])
            self.assertFalse(r['saveExternal'])
            self.assertTrue(r['externalAsked'])
            self.assertFalse(r['saveLocked'])
            self.assertEqual(r['tmpLeft'], 0)
            # 文字コードの修正案（Shift_JIS → UTF-8）
            self.assertEqual(r['sjisEnc'], 'Shift_JIS')
            self.assertIn('E_ENC_MISMATCH', r['sjisCheck'])
            self.assertTrue(r['saveSjis'])
            import base64
            self.assertEqual(base64.b64decode(r['sjisBytes']).decode('utf-8'), 'NAME\r\n山田\r\n')
            # 列の操作・列名の変更（Undo 連動）・タブを含む値の修正案
            self.assertEqual(r['colInserted'], 'ID,NEW_COLUMN2,BODY')
            self.assertEqual(r['colDeleted'], 'ID,BODY')
            self.assertEqual(r['colUndo'], 'ID,BODY')
            self.assertEqual(r['renamed'], 'ID2,BODY')
            self.assertIn('ID', r['renameUndoCombo'])
            self.assertNotIn('ID2', r['renameUndoCombo'])
            self.assertTrue(r['saveTsv'])
            self.assertEqual(r['tsvFile'], 'ID2\tBODY\n1\t{"a": 1}\n')
            # 自動追加 / 一括更新ダイアログ + Undo ラベル + 絞り込み中削除
            self.assertEqual(r['fillAddPreviewRows'], 3)
            self.assertEqual(r['fillAddedCount'], 4)
            self.assertEqual(r['fillAddedRows'], ['AUTO_01|', 'AUTO_02|', 'AUTO_03|'])
            self.assertIn('自動追加', r['fillUndoMenu'])
            self.assertEqual(r['fillLastAddedStart'], 2)
            self.assertEqual(r['fillLastAddedEnd'], 4)
            self.assertEqual(r['fillUpdRows'], ['AUTO_01|X', 'AUTO_02|Y', 'AUTO_03|X'])
            self.assertEqual(r['fillFilteredBeforeDel'], 3)
            self.assertEqual(r['fillFilteredAfterDel'], 2)
            self.assertEqual(r['fillPinnedAfterDel'], 0)

    def test_audit_bugfix_regressions(self):
        # MTA 再起動の終了コード・標準出力・空文字引数維持、負の行範囲、RangeDataRecs、Dirty >500、header_quote、UTF-16LE、ReadOnly、Expand-JMeterValue
        with workdir() as tmp:
            # 1) MTA 再起動: 存在しないファイルで終了コード 3 かつエラー出力、空の -VariableNames "" も渡ること
            r_mta = subprocess.run(
                [POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-MTA',
                 '-File', str(EDITOR), '-Check', str(tmp / 'no_such.csv')],
                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120,
            )
            self.assertEqual(r_mta.returncode, 3, r_mta.stdout)
            self.assertIn(b'[ERROR]', r_mta.stdout)
            ok_csv = tmp / 'ok.csv'
            ok_csv.write_bytes(b'A,B\r\n1,2\r\n')
            r_empty = subprocess.run(
                [POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-MTA',
                 '-File', str(EDITOR), '-Check', str(ok_csv), '-VariableNames', ''],
                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120,
            )
            self.assertEqual(r_empty.returncode, 0, r_empty.stdout)
            # 2) 負の -RowStart は終了コード 3
            code_neg, out_neg = run_ps('-File', EDITOR, '-UpdateColumn', ok_csv, '-Column', 'A', '-Pattern', 'fixed', '-Values', 'x', '-RowStart', '-1', '-NoBackup')
            self.assertEqual(code_neg, 3, out_neg)
            # 3) 埋め込み C#・PowerShell 関数の単体検証
            harness = r'''
param([string]$Editor, [string]$Out)
$ErrorActionPreference = 'Stop'
. $Editor
Initialize-Core
$R = [ordered]@{}
# RangeDataRecs: start > dc かつ end=0 で末尾行を上書きしないこと
$doc = New-Object JmCsvEditor.CsvDoc
$doc.Load("A,B`r`n1,2`r`n3,4`r`n5,6`r`n", $null)
$R.rangeBeyond = $doc.RangeDataRecs(10, 0).Count
$R.rangeSwap = $doc.RangeDataRecs(3, 2).Count
# Dirty: 500 回超の編集後に Undo しても Dirty が true のまま（savedEvicted）
for ($i = 0; $i -lt 505; $i++) { [void]$doc.SetCell(1, 0, ('v' + $i)) }
while ($doc.CanUndo) { [void]$doc.Undo() }
$R.dirtyAfterEvict = $doc.Dirty
# ReadOnly: Undo / Redo を拒否
$doc.ReadOnly = $true
$R.roRedo = ($null -eq $doc.Redo())
$doc.ReadOnly = $false
# header_quote: 不正ヘッダ引用符でもデータ行に偽 E_SPLIT / E_NO_DATA を出さない + HEADER_STRIP_QUOTES で改行除去
$hd = New-Object JmCsvEditor.CsvDoc
$hd.Load("`"A`"x,B`r`n1,2`r`n3,4`r`n", $null)
$ho = $hd.Build()
$hcr = [JmCsvEditor.Validator]::Run($hd, $ho)
$R.hqCodes = @($hcr.Issues | ForEach-Object { $_.Code })
$R.hqNamesCount = $hcr.Names.Length
# UTF-16LE BOM 付き + fileEncoding=UTF-16LE で無限ループする SET_ENC_JMETER を出さない & BOM なし UTF-16LE を読める
$u16Bytes = [System.Text.Encoding]::Unicode.GetBytes("A,B`r`n1,2`r`n")
$decU16 = [JmCsvEditor.Codec]::Decode($u16Bytes, 'UTF-16LE')
$R.u16NoBomEnc = $decU16.EncKey
$R.u16NoBomOk = $decU16.Text.StartsWith('A,B')
$u16Doc = New-Object JmCsvEditor.CsvDoc
$u16Doc.S.FileEncoding = 'UTF-16LE'
$u16Doc.EncKey = 'UTF-16LE'
$u16Doc.Load("A,B`r`n1,2`r`n", $null)
$u16Cr = [JmCsvEditor.Validator]::Run($u16Doc, $u16Doc.Build())
$R.u16FixCodes = @($u16Cr.Issues | Where-Object { $_.FixCode } | ForEach-Object { $_.FixCode })
# Expand-JMeterValue: \, のアンエスケープ
$R.expandedComma = Expand-JMeterValue '${__P(DELIM,\,)}'
[IO.File]::WriteAllText($Out, (ConvertTo-Json $R -Depth 4), (New-Object Text.UTF8Encoding($false)))
'''
            (tmp / 'reg.ps1').write_bytes(b'\xef\xbb\xbf' + harness.encode('utf-8'))
            code, out = run_ps('-File', tmp / 'reg.ps1', EDITOR, tmp / 'reg.json')
            self.assertEqual(code, 0, out)
            r = json.loads((tmp / 'reg.json').read_text(encoding='utf-8'))
            self.assertEqual(r['rangeBeyond'], 0)
            self.assertEqual(r['rangeSwap'], 2)
            self.assertTrue(r['dirtyAfterEvict'])
            self.assertTrue(r['roRedo'])
            self.assertIn('E_HEADER_QUOTE', as_list(r['hqCodes']))
            self.assertNotIn('E_SPLIT', as_list(r['hqCodes']))
            self.assertNotIn('E_NO_DATA', as_list(r['hqCodes']))
            self.assertEqual(r['hqNamesCount'], 2)
            self.assertEqual(r['u16NoBomEnc'], 'UTF-16LE')
            self.assertTrue(r['u16NoBomOk'])
            self.assertNotIn('SET_ENC_JMETER', as_list(r['u16FixCodes']))
            self.assertEqual(r['expandedComma'], ',')


LARGE_300K_HARNESS = r'''
param([string]$Editor, [string]$Dir, [string]$Out)
$ErrorActionPreference = 'Stop'
$env:APPDATA = Join-Path $Dir 'appdata'
$env:LOCALAPPDATA = Join-Path $Dir 'localappdata'
. $Editor
Initialize-Core

Add-Type -TypeDefinition @'
using System.IO;
using System.Text;
public static class LargeTestGen {
    public static void Write300k(string path, int rows) {
        using (var sw = new StreamWriter(path, false, new UTF8Encoding(false), 65536)) {
            sw.Write("USER_ID,TENANT,ROLE,STATUS,NOTE\r\n");
            for (int i = 1; i <= rows; i++) {
                if (i == 299999) {
                    sw.Write("USER_299999,T099,member\r\n"); // intentional E_FEWER near tail
                } else if (i == 100) {
                    sw.Write("USER_000100,T000,admin,ACTIVE,\"multi\r\nline, note\"\r\n");
                } else {
                    sw.Write("USER_"); sw.Write(i.ToString("D6"));
                    sw.Write(",T"); sw.Write((i % 100).ToString("D3"));
                    sw.Write(",member,ACTIVE,\"ok, "); sw.Write(i % 50); sw.Write("\"\r\n");
                }
            }
        }
    }
}
'@

$csv = Join-Path $Dir 'large_300k.csv'
[LargeTestGen]::Write300k($csv, 300000)

$R = [ordered]@{}

# 1. Load + byte-identical unchanged Build + Check-only Build(false) + streaming Validator
$job = New-Object JmCsvEditor.LoadJob
$job.Path = $csv; $job.S = New-Object JmCsvEditor.ReadSettings
$job.RunSync()
if ($job.Error) { throw $job.Error }
$doc = $job.Result
$R.dataCount = $doc.DataCount
$outFull = $doc.Build()
$R.unchangedExact = [Linq.Enumerable]::SequenceEqual([byte[]]$outFull.Bytes, [byte[]][IO.File]::ReadAllBytes($csv))
$outCheck = $doc.Build($false, $null, $null)
$R.checkBytesNull = ($null -eq $outCheck.Bytes)
$cr = [JmCsvEditor.Validator]::Run($doc, $outCheck)
$R.emuCount = $cr.EmuCount
$R.emuStored = $cr.Emu.Count
$R.issueCodes = @($cr.Issues | ForEach-Object { $_.Code })
$R.fewerRec = $cr.Issues[0].Locs[0].Rec
$R.fewerLine = $cr.Issues[0].Locs[0].Line

# CheckJob (background thread)
$cjob = New-Object JmCsvEditor.CheckJob
$cjob.Doc = $doc; $cjob.BuildBytes = $false
$cjob.RunSync()
$R.checkJobEmuCount = $cjob.Result.EmuCount
$R.checkJobErrors = $cjob.Result.Errors

# Non-UTF-8 streaming CheckEncoding parity (Bytes == null vs Bytes != null)
$sjisPath = Join-Path $Dir 'sjis_check.csv'
[IO.File]::WriteAllBytes($sjisPath, [Text.Encoding]::GetEncoding(932).GetBytes("ID,NAME`r`n1,①テスト`r`n"))
$sjob = New-Object JmCsvEditor.LoadJob
$sjob.Path = $sjisPath; $sjob.S = New-Object JmCsvEditor.ReadSettings
$sjob.RunSync()
$sdoc = $sjob.Result
$scrNoBytes = [JmCsvEditor.Validator]::Run($sdoc, $sdoc.Build($false, $null, $null))
$scrBytes = [JmCsvEditor.Validator]::Run($sdoc, $sdoc.Build($true, $null, $null))
$R.sjisMismatchSame = ((@($scrNoBytes.Issues | ForEach-Object { $_.Code }) -join ',') -eq (@($scrBytes.Issues | ForEach-Object { $_.Code }) -join ','))
$R.sjisFixSame = ((@($scrNoBytes.Issues | ForEach-Object { $_.FixCode }) -join ',') -eq (@($scrBytes.Issues | ForEach-Object { $_.FixCode }) -join ','))
$sdoc.S.FileEncoding = 'Shift_JIS'
$scrJava = [JmCsvEditor.Validator]::Run($sdoc, $sdoc.Build($false, $null, $null))
$R.sjisJavaCodes = @($scrJava.Issues | ForEach-Object { $_.Code })

# 2. GUI offscreen 300k operations (filter shrink speed, single edit cache, bulk update, LocGrid, Fill preview)
[JmCsvEditor.Native]::DpiAware()
[System.Windows.Forms.Application]::EnableVisualStyles()
Initialize-AppState
$form = New-MainForm
$form.StartPosition = 'Manual'
$form.Location = New-Object System.Drawing.Point(-5000, -5000)
$form.ShowInTaskbar = $false
$form.Show()
$App = $script:App

Open-CsvFile $csv -NoConfirm
$R.guiRows = $App.Grid.RowCount
$R.guiCheckEmuCount = $App.LastCheck.EmuCount

# Filter 300k -> ~100 rows (regression guard for 51.6s WinForms RowCount shrink bug)
$swFilter = [Diagnostics.Stopwatch]::StartNew()
$App.Ctl.FilterText.Text = 'USER_2999'
Invoke-ApplyFilter
$swFilter.Stop()
$R.filterRows = $App.Grid.RowCount
$R.filterMs = $swFilter.ElapsedMilliseconds
Clear-Filter
$R.afterClearFilterRows = $App.Grid.RowCount

# Single edit + incremental ChangedCount cache + Undo/Redo
[void]$App.Doc.SetCell(250000, 3, 'PAUSED')
$R.changedAfterEdit = $App.Doc.ChangedCount()
$App.Grid.UndoAction()
$R.changedAfterUndo = $App.Doc.ChangedCount()

# FindNext across 300k rows
[void]$App.Grid.GoTo(1, 0)
$R.findHit = $App.Grid.FindNext('USER_299990', $true, $true, $false, $true)
$R.findRec = $App.Grid.CurrentRec

# SelectAll + SelectedRowCount / SelectedRecCount cache
$App.Grid.SelectAll()
$R.selRowCount = $App.Grid.SelectedRowCount
$R.selRecCount = $App.Grid.SelectedRecCount
$App.Grid.ClearSelection()
$R.selAfterClear = $App.Grid.SelectedRowCount

# BuildUpdatePreview exact 300k counts (blank mode: only row 299999 is missing STATUS col)
$prevInfo = $App.Doc.BuildUpdatePreview($null, $App.Doc.HeaderOffset, $App.Doc.DataCount, 3, 'blank')
$R.prevTotal = $prevInfo.TotalCount
$R.prevEligible = $prevInfo.EligibleCount
$R.prevSkipped = $prevInfo.SkippedCount

# Bulk UpdateColumnValues + Undo + Redo on 300k rows
$sp = New-Object JmCsvEditor.FillSpec
$sp.Pattern = 'prefix-seq'; $sp.Prefix = 'S_'; $sp.Start = 1; $sp.PadWidth = 6
$frUpd = $App.Doc.UpdateColumnValues($App.Doc.AllDataRecs(), 3, $sp, 'all', $null)
$R.bulkUpdated = $frUpd.Updated
$R.bulkRow300k = $App.Doc.Recs[300000].Get(3)
$App.Grid.UndoAction()
$R.bulkAfterUndo = $App.Doc.Recs[300000].Get(3)

# Show-CheckDialog with virtual LocGrid
[void](Show-CheckDialog $App.LastCheck 'check')
$R.locGridRows = $App.CheckDlg.Tag.Locs.RowCount
$App.CheckDlg.Close(); $App.CheckDlg.Dispose()

$form.Dispose()
[IO.File]::WriteAllText($Out, (ConvertTo-Json $R -Depth 5), (New-Object Text.UTF8Encoding($false)))
'''


@unittest.skipUnless(POWERSHELL and WINDOWS, 'Windows PowerShell が必要です')
class LargeScale300kTests(unittest.TestCase):
    def test_300k_rows_load_edit_filter_and_check(self):
        with workdir() as tmp:
            (tmp / 'large300k.ps1').write_bytes(b'\xef\xbb\xbf' + LARGE_300K_HARNESS.encode('utf-8'))
            code, out = run_ps('-File', tmp / 'large300k.ps1', EDITOR, tmp, tmp / 'large300k.json', timeout=300)
            self.assertEqual(code, 0, out)
            r = json.loads((tmp / 'large300k.json').read_text(encoding='utf-8'))
            self.assertEqual(r['dataCount'], 300000)
            self.assertTrue(r['unchangedExact'])
            self.assertTrue(r['checkBytesNull'])
            self.assertEqual(r['emuCount'], 300000)
            self.assertEqual(r['emuStored'], 5000)
            self.assertEqual(as_list(r['issueCodes']), ['E_FEWER'])
            self.assertEqual(r['fewerRec'], 299999)
            self.assertEqual(r['fewerLine'], 300001)  # +1 header +1 multiline row at 100
            self.assertEqual(r['checkJobEmuCount'], 300000)
            self.assertEqual(r['checkJobErrors'], 1)
            self.assertTrue(r['sjisMismatchSame'])
            self.assertTrue(r['sjisFixSame'])
            self.assertIn('W_SJIS_JAVA', as_list(r['sjisJavaCodes']))
            self.assertEqual(r['guiRows'], 300000)
            self.assertEqual(r['guiCheckEmuCount'], 300000)
            self.assertEqual(r['filterRows'], 100)
            self.assertLess(r['filterMs'], 5000, '30万行の絞り込みが極端に遅くなっています（RowCount 縮小のリグレッション）')
            self.assertEqual(r['afterClearFilterRows'], 300000)
            self.assertEqual(r['changedAfterEdit'], 1)
            self.assertEqual(r['changedAfterUndo'], 0)
            self.assertTrue(r['findHit'])
            self.assertEqual(r['findRec'], 299990)
            self.assertEqual(r['selRowCount'], 300000)
            self.assertEqual(r['selRecCount'], 300000)
            self.assertEqual(r['selAfterClear'], 0)
            self.assertEqual(r['prevTotal'], 300000)
            self.assertEqual(r['prevEligible'], 1)
            self.assertEqual(r['prevSkipped'], 299999)
            self.assertEqual(r['bulkUpdated'], 300000)
            self.assertEqual(r['bulkRow300k'], 'S_300000')
            self.assertEqual(r['bulkAfterUndo'], 'ACTIVE')
            self.assertEqual(r['locGridRows'], 1)


@unittest.skipUnless(WINDOWS and POWERSHELL, 'Windows PowerShell が必要です')
class AnalyzeDistributionTests(unittest.TestCase):
    NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

    def _read_xlsx(self, path):
        zf = zipfile.ZipFile(str(path))
        wb = ET.fromstring(zf.read('xl/workbook.xml'))
        names = [s.get('name') for s in wb.find('m:sheets', self.NS)]
        sst_root = ET.fromstring(zf.read('xl/sharedStrings.xml'))
        strings = [''.join(t.text or '' for t in si.iter('{%s}t' % self.NS['m'])) for si in sst_root.findall('m:si', self.NS)]
        styles = ET.fromstring(zf.read('xl/styles.xml'))
        return zf, names, strings, styles

    def _sheet_cells(self, zf, names, strings, sheet_name):
        idx = names.index(sheet_name) + 1
        root = ET.fromstring(zf.read('xl/worksheets/sheet%d.xml' % idx))
        out = {}
        for c in root.iter('{%s}c' % self.NS['m']):
            v = c.find('m:v', self.NS)
            if v is None:
                continue
            out[c.get('r')] = strings[int(v.text)] if c.get('t') == 's' else float(v.text)
        return root, out

    def _create_sample_folder(self, root_dir):
        data_dir = root_dir / 'csv_root'
        sub_dir = data_dir / 'sub'
        sub_dir.mkdir(parents=True)

        # 1. 多様な型・分布・重複行・偏り・空白・式文字列を含む CSV
        rows = [
            'CODE,AMOUNT,RATE,REGION,STATUS,ENV,CREATED_AT,OPT_NOTE,EMPTY_COL,MIXED,FORMULA_TXT',
            '0001,100,1.5,EAST,OK,PROD,2026-01-01 10:00:00,note1,,10,=SUM(A1)',
            '0002,200,2.5,WEST,OK,PROD,2026-01-02 10:00:00,,,20,normal',
            '0003,300,3.5,NORTH,OK,PROD,2026-01-03 10:00:00,note2,,30,text',
            '0004,400,4.5,SOUTH,OK,PROD,2026-01-04 10:00:00,,,abc,text',
            '0005,500,5.5,EAST,OK,PROD,2026-01-05 10:00:00,note3,,def,text',
            '0006,600,6.5,WEST,OK,PROD,2026-01-06 10:00:00,,,ghi,text',
            '0007,700,7.5,NORTH,OK,PROD,2026-01-07 10:00:00,note4,,40,text',
            '0008,800,8.5,SOUTH,OK,PROD,2026-01-08 10:00:00,,,50,text',
            '0009,900,9.5,EAST,OK,PROD,2026-01-09 10:00:00,note5,,60,text',
            '0010,0,-1.5,WEST,NG,PROD,2026-01-10 10:00:00,,,70,text',
            '0001,100,1.5,EAST,OK,PROD,2026-01-01 10:00:00,note1,,10,=SUM(A1)',  # 完全重複行
        ]
        (data_dir / 'sales.csv').write_bytes(('\r\n'.join(rows) + '\r\n').encode('utf-8'))

        # 2. サブフォルダ: JSON（正常+不正）・複数行・列欠損・前後空白
        sub_rows = [
            'ID,PAYLOAD,TAG',
            '1,"{""k"":1}", alpha ',
            '2,"{""k"":2}","multi\r\nline"',
            '3,"{""broken"":}",beta',
            '4,"{""k"":4}"',  # TAG 列欠損
        ]
        (sub_dir / 'payloads.csv').write_bytes(('\r\n'.join(sub_rows) + '\r\n').encode('utf-8'))

        # 3. サブフォルダ: Shift_JIS 日本語 CSV
        (sub_dir / 'sjis_items.csv').write_bytes('品目,分類\r\nりんご,果物\r\nみかん,果物\r\nキャベツ,野菜\r\n'.encode('cp932'))

        # 4. サブフォルダ: ヘッダのみ（データ 0 行）
        (sub_dir / 'header_only.csv').write_bytes(b'COL_A,COL_B\r\n')

        # 5. サブフォルダ: TSV（既定では除外、-IncludeTsv で対象）
        (sub_dir / 'extra.tsv').write_bytes(b'K\tV\n1\tx\n2\ty\n')
        return data_dir

    def test_histogram_counts_and_labels_use_the_same_decimal_boundaries(self):
        with workdir() as tmp:
            src = tmp / 'steps.csv'
            src.write_text('value,small\n' + ''.join(f'0.{i},1.00000{i}\n' for i in range(1, 7)),
                           encoding='utf-8')
            path = tmp / 'dist.xlsx'
            result = subprocess.run([POWERSHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
                                     str(EDITOR), '-Analyze', str(src), '-OutPath', str(path)],
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
            self.assertEqual(result.returncode, 0, result.stdout)
            zf, names, strings, _ = self._read_xlsx(path)
            with zf:
                _, cells = self._sheet_cells(zf, names, strings, '数値分布・ヒストグラム')
                start = next(int(k[1:]) for k, v in cells.items() if v == '階級区間') + 1
                for offset, prefix in [(0, '0.'), (5, '1.00000')]:
                    rows = range(start + offset, start + offset + 5)
                    self.assertEqual([cells['J%d' % r] for r in rows], [1, 1, 1, 1, 2])
                    self.assertEqual([cells['F%d' % r] for r in rows],
                                     [f'{prefix}{i} 以上 {prefix}{i + 1} ' + ('未満' if i < 5 else '以下')
                                      for i in range(1, 6)])

    def test_analyze_folder_statistics_and_excel_design(self):
        with workdir() as tmp:
            data_dir = self._create_sample_folder(tmp)
            out_xlsx = tmp / 'dist_report.xlsx'
            out_json = tmp / 'dist_report.json'

            # .bat 経由の実行
            r_bat = subprocess.run(
                ['cmd.exe', '/d', '/c', str(BAT), '-Analyze', str(data_dir),
                 '-OutPath', str(out_xlsx), '-ReportJson', str(out_json), '-TopN', '5'],
                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180,
            )
            self.assertEqual(r_bat.returncode, 0, r_bat.stdout.decode('cp932', errors='replace'))
            self.assertTrue(out_xlsx.is_file())
            self.assertTrue(out_json.is_file())

            # 1. 分析統計（JSON）の正確性を検証
            rep = json.loads(out_json.read_text(encoding='utf-8'))
            self.assertEqual(rep['totalFiles'], 4)  # TSV は除外
            self.assertEqual(rep['readableFiles'], 4)
            self.assertEqual(rep['errorFiles'], 0)
            self.assertEqual(rep['totalDataRows'], 11 + 4 + 3 + 0)
            self.assertEqual(rep['numericCols'], 3)  # sales.AMOUNT, sales.RATE, payloads.ID
            self.assertGreater(rep['warnAlerts'], 0)
            self.assertGreater(rep['cautionAlerts'], 0)

            by_rel = {f['relPath'].replace('/', '\\'): f for f in rep['files']}
            sales = by_rel['sales.csv']
            self.assertEqual(sales['dataRows'], 11)
            self.assertEqual(sales['dupRows'], 1)
            self.assertEqual(sales['judgment'], '要確認')  # EMPTY_COL が全空白警告
            cols_sales = {c['name']: c for c in sales['columns']}
            self.assertEqual(cols_sales['CODE']['inferredType'], 'コード(0埋め)')
            self.assertEqual(cols_sales['AMOUNT']['inferredType'], '数値(整数)')
            self.assertEqual(cols_sales['AMOUNT']['numMin'], 0.0)
            self.assertEqual(cols_sales['AMOUNT']['numMax'], 900.0)
            self.assertEqual(cols_sales['RATE']['inferredType'], '数値(小数)')
            self.assertEqual(cols_sales['RATE']['numMin'], -1.5)
            self.assertEqual(cols_sales['STATUS']['distLabel'], '偏り大')  # 10/11 = 90.9%
            self.assertEqual(cols_sales['ENV']['distLabel'], '単一値(固定)')
            self.assertIsNone(cols_sales['ENV']['normEntropy'])
            self.assertEqual(cols_sales['CREATED_AT']['inferredType'], '日時')
            self.assertEqual(cols_sales['EMPTY_COL']['inferredType'], '空のみ')
            self.assertEqual(cols_sales['EMPTY_COL']['emptyRate'], 1.0)
            self.assertEqual(cols_sales['MIXED']['inferredType'], '混在(数値/文字)')
            self.assertEqual(len(cols_sales['CODE']['topValues']), 5)  # -TopN 5

            payloads = by_rel['sub\\payloads.csv']
            self.assertEqual(payloads['dataRows'], 4)
            self.assertGreater(payloads['jmErrors'], 0)  # 列欠損 E_FEWER
            cols_pl = {c['name']: c for c in payloads['columns']}
            self.assertEqual(cols_pl['PAYLOAD']['inferredType'], 'JSON')
            self.assertEqual(cols_pl['TAG']['missing'], 1)

            sjis = by_rel['sub\\sjis_items.csv']
            self.assertEqual(sjis['encoding'], 'Shift_JIS')
            self.assertEqual(sjis['dataRows'], 3)

            hdr_only = by_rel['sub\\header_only.csv']
            self.assertEqual(hdr_only['dataRows'], 0)
            self.assertEqual(hdr_only['judgment'], '要確認')

            # 2. Excel (.xlsx) の OpenXML 構造・デザイン・セル設定を厳密検証
            zf, names, strings, styles = self._read_xlsx(out_xlsx)
            try:
                # 全 XML エントリが整形式であること
                for zname in zf.namelist():
                    if zname.endswith('.xml') or zname.endswith('.rels'):
                        ET.fromstring(zf.read(zname))

                # シート構成・シート名制約（31文字以内・重複なし）
                self.assertEqual(names[:4], ['サマリー', '列別分布一覧', '頻度分布_上位値', '数値分布・ヒストグラム'])
                self.assertEqual(len(names), 8)  # 4 共通 + 4 個別シート
                self.assertEqual(len(names), len(set(n.lower() for n in names)))
                for n in names:
                    self.assertLessEqual(len(n), 31)

                # フォントは全スタイルで Meiryo UI、文字色は指定パレット（#333333 / #1A2B4C / #800020 / #FFFFFF）のみ
                allowed_font_colors = {'FF333333', 'FF1A2B4C', 'FF800020', 'FFFFFFFF'}
                seen_font_colors = set()
                for font in styles.find('m:fonts', self.NS).findall('m:font', self.NS):
                    self.assertEqual(font.find('m:name', self.NS).get('val'), 'Meiryo UI')
                    col = font.find('m:color', self.NS).get('rgb')
                    self.assertIn(col, allowed_font_colors)
                    seen_font_colors.add(col)
                self.assertEqual(seen_font_colors, allowed_font_colors, '標準・アクセント・警告・白ヘッダの 4 色すべてが使われること')

                # 塗りはモノトーン（白・グレー）とミッドナイトネイビー（アクセント）のみ
                allowed_fills = {'FF1A2B4C', 'FFF2F2F2', 'FFF7F7F7', 'FFEBEBEB'}
                for fill in styles.find('m:fills', self.NS).findall('m:fill', self.NS):
                    pf = fill.find('m:patternFill', self.NS)
                    fg = pf.find('m:fgColor', self.NS)
                    if fg is not None:
                        self.assertIn(fg.get('rgb'), allowed_fills)

                # 表示形式（数値・パーセント・日時・テキスト @）が定義されていること
                fmt_codes = {f.get('formatCode') for f in styles.iter('{%s}numFmt' % self.NS['m'])}
                for req_fmt in ('#,##0', '#,##0.0', '#,##0.00', '0.0%', '0.00%', 'yyyy/mm/dd hh:mm:ss', '@'):
                    self.assertIn(req_fmt, fmt_codes)

                # グラフも Meiryo UI + 指定配色で出力されていること
                chart_files = [z for z in zf.namelist() if z.startswith('xl/charts/chart') and z.endswith('.xml')]
                self.assertGreaterEqual(len(chart_files), 3)
                for cf in chart_files:
                    ctext = zf.read(cf).decode('utf-8')
                    self.assertIn('typeface="Meiryo UI"', ctext)
                    self.assertIn('val="1A2B4C"', ctext)

                # =SUM(A1) や 0001 が数式 (<f>) にならず共有文字列として安全に出力されていること
                self.assertIn('=SUM(A1)', strings)
                self.assertIn('0001', strings)
                fmts = {int(f.get('numFmtId')): f.get('formatCode') for f in styles.iter('{%s}numFmt' % self.NS['m'])}
                xfs = [int(x.get('numFmtId')) for x in styles.find('m:cellXfs', self.NS).findall('m:xf', self.NS)]

                def col_idx(ref):
                    return sum((ord(ch) - 64) * 26 ** idx for idx, ch in enumerate(reversed(re.match(r'[A-Z]+', ref).group(0))))

                for si in range(len(names)):
                    sxml = zf.read('xl/worksheets/sheet%d.xml' % (si + 1)).decode('utf-8')
                    self.assertNotIn('<f>', sxml)
                    self.assertIn('showGridLines="0"', sxml)
                    self.assertIn('orientation="landscape"', sxml)
                    sroot = ET.fromstring(sxml)
                    # 日時セルの幅 >= 20（Excel の #### 表示を防止）
                    col_w = {}
                    for col_el in sroot.iter('{%s}col' % self.NS['m']):
                        for ci in range(int(col_el.get('min')), int(col_el.get('max')) + 1):
                            col_w[ci] = float(col_el.get('width'))
                    merges = {}
                    covered = set()
                    for m_el in sroot.iter('{%s}mergeCell' % self.NS['m']):
                        a_ref, b_ref = m_el.get('ref').split(':')
                        merges[a_ref] = b_ref
                        c1, r1 = col_idx(a_ref), int(re.search(r'\d+', a_ref).group(0))
                        c2, r2 = col_idx(b_ref), int(re.search(r'\d+', b_ref).group(0))
                        for rr in range(r1, r2 + 1):
                            for cc in range(c1, c2 + 1):
                                self.assertNotIn((rr, cc), covered, '結合セルが重複しています: %s %s' % (names[si], m_el.get('ref')))
                                covered.add((rr, cc))
                    for c_el in sroot.iter('{%s}c' % self.NS['m']):
                        if c_el.find('m:v', self.NS) is None or c_el.get('t'):
                            continue
                        if 'yyyy' in fmts.get(xfs[int(c_el.get('s', '0'))], ''):
                            ref = c_el.get('r')
                            tot_w = sum(col_w.get(k, 8.09) for k in range(col_idx(ref), col_idx(merges.get(ref, ref)) + 1))
                            self.assertGreaterEqual(tot_w, 20.0, '日時セルの幅不足: %s %s (%.1f)' % (names[si], ref, tot_w))
                    # ハイパーリンクの遷移先シートがすべて実在すること
                    for hl in sroot.iter('{%s}hyperlink' % self.NS['m']):
                        loc = hl.get('location')
                        m = re.match(r"^'(.+)'!", loc)
                        self.assertIsNotNone(m, loc)
                        self.assertIn(m.group(1).replace("''", "'"), names)

                # シート内の実セル値も確認（サマリー・列別分布一覧・数値分布）
                _, sum_cells = self._sheet_cells(zf, names, strings, 'サマリー')
                self.assertEqual(sum_cells['B1'], 'CSV データ分布分析レポート')
                _, num_cells = self._sheet_cells(zf, names, strings, '数値分布・ヒストグラム')
                self.assertIn('AMOUNT', num_cells.values())
                self.assertIn(900.0, num_cells.values())
                self.assertIn(-1.5, num_cells.values())
            finally:
                zf.close()

            # 3. -NoRecurse / -IncludeTsv / -MaxSheets / 単一ファイル / 異常系
            out_norec = tmp / 'norec.xlsx'
            out_norec_json = tmp / 'norec.json'
            code, out = run_ps('-File', EDITOR, '-Analyze', data_dir, '-NoRecurse', '-OutPath', out_norec, '-ReportJson', out_norec_json)
            self.assertEqual(code, 0, out)
            self.assertEqual(json.loads(out_norec_json.read_text(encoding='utf-8'))['totalFiles'], 1)

            out_tsv = tmp / 'with_tsv.xlsx'
            out_tsv_json = tmp / 'with_tsv.json'
            code, out = run_ps('-File', EDITOR, '-Analyze', data_dir, '-IncludeTsv', '-MaxSheets', '1', '-OutPath', out_tsv, '-ReportJson', out_tsv_json)
            self.assertEqual(code, 0, out)
            self.assertEqual(json.loads(out_tsv_json.read_text(encoding='utf-8'))['totalFiles'], 5)
            zf2, names2, _, _ = self._read_xlsx(out_tsv)
            zf2.close()
            self.assertEqual(len(names2), 5)  # 4 共通 + MaxSheets=1 個別シート

            out_single = tmp / 'single.xlsx'
            code, out = run_ps('-File', EDITOR, '-Analyze', data_dir / 'sales.csv', '-OutPath', out_single)
            self.assertEqual(code, 0, out)
            self.assertTrue(out_single.is_file())

            empty_dir = tmp / 'empty_dir'
            empty_dir.mkdir()
            for bad_args in (
                ['-Analyze', tmp / 'no_such_dir'],
                ['-Analyze', empty_dir],
                ['-Analyze', data_dir, '-TopN', '0'],
                ['-Analyze', data_dir, '-MaxSheets', '-1'],
                ['-Analyze', '-Check', data_dir],
            ):
                code, _ = run_ps('-File', EDITOR, *bad_args)
                self.assertEqual(code, 3, bad_args)

    def test_analyze_output_collision_and_atomic_save_protection(self):
        import ctypes
        with workdir() as tmp:
            data_dir = self._create_sample_folder(tmp)
            sales_path = data_dir / 'sales.csv'
            sales_orig = sales_path.read_bytes()
            tsv_path = data_dir / 'sub' / 'extra.tsv'
            tsv_orig = tsv_path.read_bytes()
            jmx_path = tmp / 'plan.jmx'
            jmx_orig = (
                '<?xml version="1.0" encoding="UTF-8"?><jmeterTestPlan version="1.2"><hashTree>'
                '<TestPlan guiclass="TestPlanGui" testclass="TestPlan" testname="計画" enabled="true"/><hashTree>'
                '<CSVDataSet guiclass="TestBeanGUI" testclass="CSVDataSet" testname="売上" enabled="true">'
                '<stringProp name="delimiter">,</stringProp><stringProp name="fileEncoding">UTF-8</stringProp>'
                '<stringProp name="filename">csv_root/sales.csv</stringProp><boolProp name="ignoreFirstLine">true</boolProp>'
                '<boolProp name="quotedData">true</boolProp><stringProp name="variableNames"></stringProp></CSVDataSet><hashTree/>'
                '</hashTree></hashTree></jmeterTestPlan>'
            ).encode('utf-8')
            jmx_path.write_bytes(jmx_orig)

            # 1) 拡張子補完後の -OutPath (.xlsx) と -ReportJson が衝突 → どちらも作成されない
            code, out = run_ps('-File', EDITOR, '-Analyze', data_dir, '-OutPath', tmp / 'result', '-ReportJson', tmp / 'RESULT.XLSX')
            self.assertEqual(code, 3, out)
            self.assertFalse((tmp / 'result.xlsx').exists())

            # 2) -ReportJson がフォルダ内の 2 つ目以降の TSV に衝突 → 入力 TSV 不変・Excel も作られない
            out_a = tmp / 'should_not_exist.xlsx'
            code, out = run_ps('-File', EDITOR, '-Analyze', data_dir, '-IncludeTsv', '-OutPath', out_a,
                               '-ReportJson', str(data_dir / 'sub' / '..' / 'SUB' / 'EXTRA.TSV'))
            self.assertEqual(code, 3, out)
            self.assertEqual(tsv_path.read_bytes(), tsv_orig)
            self.assertFalse(out_a.exists())

            # 3) -ReportJson が参照 JMX に衝突 → JMX 不変・Excel も作られない
            code, out = run_ps('-File', EDITOR, '-Analyze', data_dir, '-Jmx', jmx_path, '-OutPath', out_a, '-ReportJson', jmx_path)
            self.assertEqual(code, 3, out)
            self.assertEqual(jmx_path.read_bytes(), jmx_orig)
            self.assertFalse(out_a.exists())

            # 4) -OutPath が既存の .xlsx 入力と衝突（拡張子が .xlsx の場合も含む）→ 入力不変・JSON も作られない
            code, out = run_ps('-File', EDITOR, '-Analyze', sales_path, '-OutPath', tmp / 'ok.xlsx',
                               '-ReportJson', str(data_dir / '..' / 'CSV_ROOT' / 'SALES.CSV'))
            self.assertEqual(code, 3, out)
            self.assertEqual(sales_path.read_bytes(), sales_orig)
            self.assertFalse((tmp / 'ok.xlsx').exists())

            # 5) 原子保存: 既存 Excel ファイルが他プロセスに排他ロックされていると保存失敗し、元バイト列が無傷で .tmp も残らない
            locked = tmp / 'locked_report.xlsx'
            sentinel = b'EXISTING_XLSX_SENTINEL_BYTES_0123456789'
            locked.write_bytes(sentinel)
            k32 = ctypes.windll.kernel32
            k32.CreateFileW.restype = ctypes.c_void_p
            k32.CreateFileW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p,
                                        ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p]
            k32.CloseHandle.argtypes = [ctypes.c_void_p]
            handle = k32.CreateFileW(str(locked), 0xC0000000, 0, None, 3, 0x80, None)
            self.assertNotEqual(handle, ctypes.c_void_p(-1).value)
            try:
                code, out = run_ps('-File', EDITOR, '-Analyze', sales_path, '-OutPath', locked)
                self.assertEqual(code, 3, out)
            finally:
                k32.CloseHandle(handle)
            self.assertEqual(locked.read_bytes(), sentinel)
            self.assertEqual(list(tmp.glob('*.tmp')), [])

            # ロック解除後は正常に上書き更新でき、.tmp も残らない
            code, out = run_ps('-File', EDITOR, '-Analyze', sales_path, '-OutPath', locked)
            self.assertEqual(code, 0, out)
            self.assertNotEqual(locked.read_bytes(), sentinel)
            self.assertEqual(list(tmp.glob('*.tmp')), [])
            zf, names, _, _ = self._read_xlsx(locked)
            zf.close()
            self.assertIn('サマリー', names)

    def test_analyze_gui_dialog(self):
        with workdir() as tmp:
            data_dir = self._create_sample_folder(tmp)
            out_xlsx = tmp / 'gui_dist.xlsx'
            harness = r'''
param([string]$Editor, [string]$Dir, [string]$DataDir, [string]$OutXlsx, [string]$OutJson)
$ErrorActionPreference = 'Stop'
$env:APPDATA = Join-Path $Dir 'appdata'
$env:LOCALAPPDATA = Join-Path $Dir 'localappdata'
. $Editor
Initialize-Core
[JmCsvEditor.Native]::DpiAware()
[System.Windows.Forms.Application]::EnableVisualStyles()
Initialize-AppState
$form = New-MainForm
$form.StartPosition = 'Manual'
$form.Location = New-Object System.Drawing.Point(-5000, -5000)
$form.ShowInTaskbar = $false
$form.Show()
function Show-Msg([string]$text, [string]$buttons = 'OK', [string]$kind = 'info', [string]$title = '') { return 'OK' }
$dlg = New-AnalyzeDialog $DataDir
$dlg.StartPosition = 'Manual'
$dlg.Location = New-Object System.Drawing.Point(-5000, -5000)
$dlg.Show()
[System.Windows.Forms.Application]::DoEvents()
$st = $dlg.Tag
$R = [ordered]@{}
$runRect = $dlg.RectangleToClient($st.RunBtn.RectangleToScreen($st.RunBtn.ClientRectangle))
$closeRect = $dlg.RectangleToClient($st.CloseBtn.RectangleToScreen($st.CloseBtn.ClientRectangle))
$R.clientW = $dlg.ClientSize.Width
$R.clientH = $dlg.ClientSize.Height
$R.runRect = [ordered]@{ left = $runRect.Left; top = $runRect.Top; right = $runRect.Right; bottom = $runRect.Bottom; width = $runRect.Width; height = $runRect.Height }
$R.closeRect = [ordered]@{ left = $closeRect.Left; top = $closeRect.Top; right = $closeRect.Right; bottom = $closeRect.Bottom; width = $closeRect.Width; height = $closeRect.Height }
$R.foundDefault = $st.FoundCount
$st.ChkTsv.Checked = $true
$R.foundWithTsv = $st.FoundCount
$st.ChkRec.Checked = $false
$R.foundNoRec = $st.FoundCount
$st.ChkRec.Checked = $true
$st.ChkTsv.Checked = $false
$st.ChkOpen.Checked = $false
$st.OutBox.Text = $OutXlsx
$R.executed = Invoke-AnalyzeDialogExecute $dlg
$R.savedDir = [string]$script:App.Conf.Analyze.Dir
$R.outExists = (Test-Path -LiteralPath $OutXlsx -PathType Leaf)
$dlg.Close()
$dlg.Dispose()
$form.Dispose()
[IO.File]::WriteAllText($OutJson, (ConvertTo-Json $R -Depth 4), (New-Object Text.UTF8Encoding($false)))
'''
            (tmp / 'gui_analyze.ps1').write_bytes(b'\xef\xbb\xbf' + harness.encode('utf-8'))
            code, out = run_ps('-File', tmp / 'gui_analyze.ps1', EDITOR, tmp, data_dir, out_xlsx, tmp / 'gui_analyze.json')
            self.assertEqual(code, 0, out)
            r = json.loads((tmp / 'gui_analyze.json').read_text(encoding='utf-8'))
            # 下部の実行・閉じるボタンがダイアログのクライアント領域内に完全に収まっていること
            for key in ('runRect', 'closeRect'):
                rect = r[key]
                self.assertGreaterEqual(rect['left'], 0, (key, r))
                self.assertGreaterEqual(rect['top'], 0, (key, r))
                self.assertLessEqual(rect['right'], r['clientW'], (key, r))
                self.assertLessEqual(rect['bottom'], r['clientH'], (key, r))
                self.assertGreaterEqual(rect['height'], 24, (key, r))
                self.assertGreaterEqual(rect['width'], 70, (key, r))
            self.assertLessEqual(r['runRect']['right'], r['closeRect']['left'], r)
            self.assertEqual(r['foundDefault'], 4)
            self.assertEqual(r['foundWithTsv'], 5)
            self.assertEqual(r['foundNoRec'], 1)
            self.assertTrue(r['executed'])
            self.assertTrue(r['outExists'])
            self.assertEqual(r['savedDir'], str(data_dir))
            zf, names, _, _ = self._read_xlsx(out_xlsx)
            zf.close()
            self.assertEqual(len(names), 8)

    def test_histogram_preview_json_template_unique_rate_and_collision_fixes(self):
        """整数ヒストグラム・PreviewValue 厳密長・${...} JSON テンプレート・列重み平均ユニーク率・-AutoAdd/-Analyze 衝突保護を検証。"""
        with workdir() as tmp:
            data_dir = tmp / 'dist_in'
            data_dir.mkdir()
            # 1..5 整数列 + 0..10 整数列（10ビン）+ ${...} JSON テンプレート列 + 厳密 12 文字文字列
            rows = ['n_small,n_ten,payload']
            for i in range(1, 551):
                rows.append('%d,%d,"{""id"": ${USER_ID}}"' % (((i - 1) % 5) + 1, (i - 1) % 11))
            # 別ファイル: 1列のみ（全て同一値: uniqueRate = 1/20 = 0.05）→ ファイル平均と列平均が異なる
            (data_dir / 'a.csv').write_bytes(b'\xef\xbb\xbf' + ('\r\n'.join(rows) + '\r\n').encode('utf-8'))
            (data_dir / 'b.csv').write_bytes(b'\xef\xbb\xbf' + ('const\r\n' + 'SAME\r\n' * 20).encode('utf-8'))

            out_dir_exists = tmp / 'existing_dir'
            out_dir_exists.mkdir()
            # -Analyze -OutPath に既存フォルダを指定すると .xlsx を勝手に付けず終了コード 3 で拒否すること
            c_dir, o_dir = run_ps('-File', EDITOR, '-Analyze', data_dir, '-OutPath', out_dir_exists)
            self.assertEqual(c_dir, 3, o_dir)
            self.assertFalse((tmp / 'existing_dir.xlsx').exists())

            # -AutoAdd -OutPath が参照 JMX や -ValuesFile と衝突するとき終了コード 3 で保護すること
            jmx_f = tmp / 'plan.jmx'
            jmx_bytes = b'<jmeterTestPlan version="1.2"/>'
            jmx_f.write_bytes(jmx_bytes)
            vals_f = tmp / 'vals.txt'
            vals_bytes = b'A\r\nB\r\n'
            vals_f.write_bytes(vals_bytes)
            c_val, o_val = run_ps('-File', EDITOR, '-AutoAdd', data_dir / 'b.csv', '-Column', '1',
                                  '-Pattern', 'list', '-ValuesFile', vals_f, '-Count', '2', '-OutPath', vals_f)
            self.assertEqual(c_val, 3, o_val)
            self.assertEqual(vals_f.read_bytes(), vals_bytes)
            c_d2, o_d2 = run_ps('-File', EDITOR, '-AutoAdd', data_dir / 'b.csv', '-Column', '1',
                                '-Pattern', 'seq', '-Count', '2', '-OutPath', out_dir_exists)
            self.assertEqual(c_d2, 3, o_d2)

            # C# コア検証: BuildHistogram / PreviewValue / ${...} JSON / 列重み AvgUniqueRate / Issue.Where (>5000件) / Jm.Breaks
            check_json = tmp / 'check_res.json'
            ps = r'''
param([string]$Editor, [string]$DataDir, [string]$OutJson)
$ErrorActionPreference = 'Stop'
. $Editor
Initialize-Core
$exact = [JmCsvEditor.CsvAnalyzer]::PreviewValue('ABCDE', 5)
$over = [JmCsvEditor.CsvAnalyzer]::PreviewValue('ABCDEF', 5)
$t1 = New-Object JmCsvEditor.AnalyzeTarget; $t1.FullPath = Join-Path $DataDir 'a.csv'; $t1.RelPath = 'a.csv'; $t1.Settings = New-DefaultSettings
$t2 = New-Object JmCsvEditor.AnalyzeTarget; $t2.FullPath = Join-Path $DataDir 'b.csv'; $t2.RelPath = 'b.csv'; $t2.Settings = New-DefaultSettings
$opt = New-Object JmCsvEditor.AnalyzeOptions; $opt.TargetDir = $DataDir; $opt.TopN = 5
$tl = New-Object 'System.Collections.Generic.List[JmCsvEditor.AnalyzeTarget]'; $tl.Add($t1); $tl.Add($t2)
$fd = [JmCsvEditor.CsvAnalyzer]::AnalyzeFolder($tl, $opt, $null, $null)
$fa = $fd.Files[0]
$smallLabels = @($fa.Columns[0].Histogram | ForEach-Object { $_.Label })
$h10 = $fa.Columns[1].Histogram
$h10Last = $h10[$h10.Count - 1].Label
$iss = New-Object JmCsvEditor.Issue
for ($i = 1; $i -le 6000; $i++) { $iss.Add($i, 0, $i + 1, 'x') }
$brk = [JmCsvEditor.Jm]::Breaks("a`r`nb", 0, 2)
$res = @{
    exact = $exact; over = $over
    smallLabels = $smallLabels
    h10Last = $h10Last
    jsonInvalid = $fa.Columns[2].JsonInvalidCount
    avgUnique = [Math]::Round($fd.AvgUniqueRate, 6)
    expectedColWeighted = [Math]::Round(($fa.Columns[0].UniqueRate + $fa.Columns[1].UniqueRate + $fa.Columns[2].UniqueRate + $fd.Files[1].Columns[0].UniqueRate) / 4.0, 6)
    whereText = $iss.Where(1)
    brk = $brk
}
[IO.File]::WriteAllText($OutJson, (ConvertTo-Json $res -Depth 4), (New-Object Text.UTF8Encoding($false)))
'''
            (tmp / 'unit_chk.ps1').write_bytes(b'\xef\xbb\xbf' + ps.encode('utf-8'))
            cu, ou = run_ps('-File', tmp / 'unit_chk.ps1', EDITOR, data_dir, check_json)
            self.assertEqual(cu, 0, ou)
            r = json.loads(check_json.read_text(encoding='utf-8'))
            self.assertEqual(r['exact'], 'ABCDE')
            self.assertEqual(r['over'], 'ABCDE…')
            self.assertEqual(r['smallLabels'], ['1', '2', '3', '4', '5'])
            self.assertEqual(r['h10Last'], '9 以上 10 以下')
            self.assertEqual(r['jsonInvalid'], 0)
            self.assertAlmostEqual(r['avgUnique'], r['expectedColWeighted'], places=5)
            self.assertIn('5,995 行', r['whereText'])
            self.assertEqual(r['brk'], 1)


if __name__ == '__main__':
    unittest.main()
