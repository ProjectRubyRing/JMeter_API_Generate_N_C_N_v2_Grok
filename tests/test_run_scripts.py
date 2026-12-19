"""perf 構成の実行スクリプト（run/run_JMX名.sh、Windows は run_JMX名.bat → run_JMX名.ps1）を、JMeter の代役で実行して確かめる。

実行スクリプトは、(1) 実行計画（所要時間・負荷・API 別のスレッド数とその決め方）を表示 → (2) y / N の確認 → (3) JMeter を実行 → (4) 実行結果を表示
→ (5) 結果フォルダを zip にまとめる、の順に動く。JMeter の代わりに、引数を記録して JTL・ログ・集計 CSV を作る
代役（tests の中で作る小さな Python スクリプト）を JMETER_HOME に置いて、この流れを確かめる（JMeter 本体は使わない）。

  .sh         : bash がある場合（Linux。Windows では Git Bash）
  .bat / .ps1 : Windows で PowerShell がある場合（.sh と同じ実行計画を表示することも確かめる）
"""
import contextlib
import http.server
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import unittest
import zipfile
from pathlib import Path

from support import BASH, CORE as core, POWERSHELL, ROOT, _decode, quiet, workdir, write_csv

WINDOWS = os.name == 'nt'
# 開始前のウォームアップ（warmup/）を実際に動かすのに必要なもの: Windows（.bat と Git Bash の .sh。どちらも warmup.ps1 を使う）は
# PowerShell と curl.exe、Linux（warmup.sh）は getent・timeout・curl
WARMUP_READY = (bool(POWERSHELL) and bool(shutil.which('curl.exe'))) if WINDOWS else all(shutil.which(c) for c in ('getent', 'timeout', 'curl'))

# デバッグログ（JMX の D01 が -JDEBUG_LOG のファイルに書く、1 リクエスト 1 行）の代役のリクエストの行（2 API・NG 1 件）
DEBUG_LINES = [
    '2026-01-01 10:00:01.123 | OK | API01_IN_計測_a | POST https://x.test/a | ステータス: 200 | レスポンスメッセージ: OK | リクエストボディ: id=1, name=山田 | リクエストヘッダ: Content-Type: application/json, User-ID: u1',
    '2026-01-01 10:00:01.456 | NG | API02_x | POST https://x.test/b | ステータス: 500 | レスポンスメッセージ: Internal Server Error | リクエストボディ: id=2 | リクエストヘッダ: Content-Type: application/json, User-ID: u2 | エラー: HTTPステータスが2xx以外',
    '2026-01-01 10:00:02.789 | OK | API01_IN_計測_a | POST https://x.test/a | ステータス: 200 | レスポンスメッセージ: OK | リクエストボディ: id=3, name=鈴木 | リクエストヘッダ: Content-Type: application/json, User-ID: u3',
]

# 実行中の状況表示（JMX の C02）が jmeter.log に書く行の代役: 出来事（PERF 監視 …）と、定期の表示（監視 …。PERF を付けない・表の行が続く）
MON_LOGGER = 'o.a.j.m.J.C02_実行中の状況表示（API別Activeスレッド数・定常状態への移行）: '
MON_EVENTS = [
    ('2026-01-01 10:00:01,100 INFO ', '▲ 試験を開始しました（基準時刻 T0 = 2026/01/01 10:00:01）。Ramp-Up で 60 スレッドを順に起動し、10:01:01 に定常状態へ移行する予定です'),
    ('2026-01-01 10:00:59,200 INFO ', '● 全スレッドが起動しました（Ramp-Up 完了）: 起動 60 / 60 スレッド（Active 60） ／ 動作中の API 10 / 10（経過 0:00:58）'),
    ('2026-01-01 10:01:01,300 INFO ', '★ 定常状態に移行しました（ステージ1・負荷倍率 計測 0.100・背景 0.100。経過 0:01:00）'),
    ('2026-01-01 10:02:01,400 WARN ', '[注意] ステージ2 は定常状態を確認できないまま評価区間に入りました（起動待ちのスレッドが 1 本ある）'),
]
MON_LINES = ([t + MON_LOGGER + 'PERF 監視 ' + x for t, x in MON_EVENTS[:3]] +
             ['2026-01-01 10:01:32,000 INFO ' + MON_LOGGER + '監視 10:01:32  経過 0:01:31 / 0:05:00  ステージ1 SETTLE: 定常状態・安定待ち',
              '  API    区分  グループ  Active /  計画  起動待ち   終了  状態', '  API01  計測  IN            22 /    22         0      0  動作中'] +
             [t + MON_LOGGER + 'PERF 監視 ' + x for t, x in MON_EVENTS[3:]])

# JMeter の代役: 引数を args.txt に記録し、-l の JTL・-j のログ・HTML レポート・集計 CSV（perf_summary）を作る。
#   -JDEBUG_LOG がある場合は、そのファイルにデバッグログ（BOM 付き・改行 CRLF。説明の行・DEBUG_LINES・合計の行）を書く
#   ログには、summariser の行と、実行中の状況表示の行（MON_LINES）を書く
#   環境変数 FAKE_NOJTL=1: 何も作らずに終了（JMeter がテストを実行しなかった場合）/ FAKE_NOCSV=1: 集計 CSV を作らない
#   / FAKE_NODEBUG=1: デバッグログを作らない / FAKE_RC: 終了コード / FAKE_LOG_ENC: ログの文字コード（既定 utf-8。cp932 = Windows の JMeter）
#   / FAKE_NOMON=1: 実行中の状況表示の行を書かない（前の版の JMX）
STUB = r'''# -*- coding: utf-8 -*-
import json, os, sys
args = sys.argv[1:]
out = run_id = jtl = log = dbg = jmx_arg = ''
for i, a in enumerate(args):
    if a.startswith('-JRESULT_DIR='):
        out = a.split('=', 1)[1]
    elif a.startswith('-JRUN_ID='):
        run_id = a.split('=', 1)[1]
    elif a.startswith('-JDEBUG_LOG='):
        dbg = a.split('=', 1)[1]
    elif a == '-t':
        jmx_arg = args[i + 1]
    elif a == '-l':
        jtl = args[i + 1]
    elif a == '-j':
        log = args[i + 1]
with open(os.path.join(out, 'args.txt'), 'w', encoding='utf-8') as f:
    f.write('\n'.join(args) + '\n')
if os.environ.get('PERF_RECORD_JMX') == '1' and out and jmx_arg and os.path.isfile(jmx_arg):
    import shutil as _sh
    _sh.copy2(jmx_arg, os.path.join(out, 'passed.jmx'))
if os.environ.get('PERF_RECORD_ENV') == '1' and out:
    with open(os.path.join(out, 'env.json'), 'w', encoding='utf-8') as f:
        json.dump({
            'JMETER_HOME': os.environ.get('JMETER_HOME', ''),
            'JAVA_HOME': os.environ.get('JAVA_HOME', ''),
            'PATH': os.environ.get('PATH', ''),
            'HEAP': os.environ.get('HEAP', ''),
        }, f)
if os.environ.get('FAKE_NOJTL') == '1':
    sys.exit(0)
if os.environ.get('FAKE_SLOW_PROGRESS') == '1':
    import time as _tp
    log_enc = os.environ.get('FAKE_LOG_ENC') or 'utf-8'
    def _alog(s):
        with open(log, 'a', encoding=log_enc) as _f:
            _f.write(s + '\n')
    with open(jtl, 'w', encoding='utf-8') as f:
        f.write('timeStamp,elapsed,label\n1,2,a\n')
    _alog('2026-01-01 10:00:00,000 INFO o.a.j.e.StandardJMeterEngine: Starting standalone test')
    _alog('2026-01-01 10:00:00,100 INFO o.a.j.m.J.C01: PERF 基準時刻T0=2026/01/01 10:00:00 を確定')
    if os.environ.get('FAKE_STEADY_QUIET') == '1':
        _alog('2026-01-01 10:00:00,200 INFO o.a.j.m.J.C02: PERF 監視 ★ 定常状態に移行しました（ステージ1）')
        _alog('2026-01-01 10:00:00,300 INFO o.a.j.m.J.C02: PERF 定常移行後は JMeter CLI 標準のサマリー表示のみに切り替えました（STEADY_SUMMARY_ONLY_ACTIVE）')
    _tp.sleep(2.4)
    _alog('2026-01-01 10:00:10,000 INFO o.a.j.m.J.C02: PERF 監視 ■ 予定の全区間（0:00:10）が終わります。この後、スレッドの停止・集計 CSV の出力・HTML レポートの作成を行い、JMeter が終了します')
    _tp.sleep(1.4)
    _alog('2026-01-01 10:00:11,000 INFO o.a.j.e.StandardJMeterEngine: Starting tearDown thread groups')
    _alog('2026-01-01 10:00:11,100 INFO o.a.j.m.J.Z01: PERF [終了処理] 全スレッドが停止しました。集計 CSV を出力しています')
    _tp.sleep(1.4)
    _alog('2026-01-01 10:00:12,000 INFO o.a.j.m.J.Z01: PERF [終了処理] 集計 CSV の出力が完了しました: perf_summary_%s.csv' % run_id)
    _alog('2026-01-01 10:00:12,100 INFO o.a.j.r.d.ReportGenerator: Start report generation')
    _tp.sleep(1.4)
    os.makedirs(os.path.join(out, 'report_all'), exist_ok=True)
    with open(os.path.join(out, 'report_all', 'index.html'), 'w') as f:
        f.write('<html></html>')
    _alog('2026-01-01 10:00:13,000 INFO o.a.j.r.d.ReportGenerator: End of report generation')
    _tp.sleep(1.4)
if dbg and os.environ.get('FAKE_NODEBUG') != '1':
    with open(dbg, 'w', encoding='utf-8-sig', newline='') as f:
        f.write('# デバッグログ（1 リクエスト 1 行。応答を受け取った順に追記）  RUN_ID: %s  作成: 2026-01-01 10:00:00\r\n' % run_id)
        f.write('# 形式: 送信時刻 | 結果（OK / NG） | HTTP リクエストの名前 | メソッド URL | ステータス: HTTP ステータスコード | レスポンスメッセージ: 応答メッセージ | リクエストボディ: 項目名=値, … | リクエストヘッダ: ヘッダ名: 値, …\r\n')
        for line in @@DEBUG_LINES@@:
            f.write(line + '\r\n')
        f.write('# 終了: 2026-01-01 10:04:00  合計 3 件（OK 2 件 ／ NG 1 件）\r\n')
with open(jtl, 'w', encoding='utf-8') as f:
    f.write('timeStamp,elapsed,label\n1,2,a\n')
with open(log, 'a' if os.environ.get('FAKE_SLOW_PROGRESS') == '1' else 'w', encoding=os.environ.get('FAKE_LOG_ENC') or 'utf-8') as f:
    f.write('2026-01-01 10:00:00,000 INFO o.a.j.r.Summariser: summary = 2770 in 00:04:00 = 11.5/s Avg: 12 Min: 3 Max: 40 Err: 4 (0.14%)\n')
    if os.environ.get('FAKE_OOM') == '1':
        f.write('2026-01-01 10:00:05,000 ERROR o.a.j.JMeter: java.lang.OutOfMemoryError: Java heap space\n')
    if os.environ.get('FAKE_NOMON') != '1':
        for line in @@MON_LINES@@:
            f.write(line + '\n')
os.makedirs(os.path.join(out, 'report_all'), exist_ok=True)
with open(os.path.join(out, 'report_all', 'index.html'), 'w') as f:
    f.write('<html></html>')
# perf_manual: JMX の C01 が書く実行状況（FAKE_GATE=steady / timeout / startup_unexpected / startup_frozen / steady_early / steady_unflagged / wait_ready_flow / ramp_only）
gate = os.environ.get('FAKE_GATE', '')
if gate:
    import time as _t
    st_path = os.path.join(out, 'perf_status_%s.txt' % run_id)
    def _wstatus(state, phase='END', wr='0', upd='2026/01/01 10:12:00', upd_sec=1, req='', steady='', end='', ready='3/3', reason='', sby='', unexp=''):
        tmp_p = st_path + '.tmp'
        with open(tmp_p, 'w', encoding='utf-8') as f:
            f.write('# status\nRUN_ID=%s\nSTATE=%s\nPHASE=%s\nWAIT_READY=%s\nUPDATED=%s\nUPDATED_SEC=%d\nT0=2026/01/01 10:00:00\n'
                    'RAMP_END=2026/01/01 10:01:00\nWAIT_LIMIT=2026/01/01 11:01:00\nREQUESTED_AT=%s\nSTEADY_AT=%s\nEND_AT=%s\n'
                    'READY=%s\nREADY_SINCE=\nREASON=%s\nSTEADY_BY=%s\nUNEXPECTED_END=%s\nSTEADY_FILE=x\nSTOP_FILE=y\n---\n'
                    '[監視] 10:08:30  経過 0:08:30\n'
                    % (run_id, state, phase, wr, upd, upd_sec, req, steady, end, ready, reason, sby, unexp))
        for _try in range(10):
            try:
                os.replace(tmp_p, st_path)
                break
            except PermissionError:
                _t.sleep(0.05)
        else:
            with open(st_path, 'w', encoding='utf-8') as f2:
                f2.write(open(tmp_p, encoding='utf-8').read())
    if gate == 'steady':
        _wstatus('END', req='2026/01/01 10:05:00', steady='2026/01/01 10:05:00', end='2026/01/01 10:09:00')
    elif gate == 'startup_unexpected':
        _wstatus('END', ready='0/3', end='2026/01/01 10:05:00',
                 reason='定常稼働の指示を待っている途中に試験が予期せず終了しました。最初から試験をやり直してください', unexp='1')
    elif gate == 'startup_frozen':
        _wstatus('STARTUP', phase='SETTLE', wr='1', upd='2026/01/01 10:05:00', ready='1/3', reason='')
    elif gate == 'steady_early':
        _wstatus('STEADY', phase='EVAL', wr='0', upd='2026/01/01 10:06:00', req='2026/01/01 10:05:00',
                 steady='2026/01/01 10:05:00', end='2026/01/01 10:09:00', sby='FLAG')
    elif gate == 'steady_unflagged':
        _wstatus('STEADY', phase='END', wr='0', upd='2026/01/01 10:09:00', steady='2026/01/01 10:05:00',
                 end='2026/01/01 10:09:00', reason='定常稼働の指示を受け付けずに定常処理が起動して終了しました。最初から試験をやり直してください', unexp='1')
    elif gate == 'wait_ready_flow':
        _wstatus('STARTUP', phase='RAMP', wr='0', upd_sec=int(_t.time()), ready='0/3')
        _t.sleep(0.9)
        with open(os.path.join(out, 'wait_ready_ts.txt'), 'w', encoding='utf-8') as tf:
            tf.write('%.6f\n' % _t.time())
        _wstatus('STARTUP', phase='SETTLE', wr='1', upd_sec=int(_t.time()), ready='1/3')
        _t.sleep(1.5)
        _wstatus('END', req='2026/01/01 10:05:00', steady='2026/01/01 10:05:00', end='2026/01/01 10:09:00', sby='FLAG')
    elif gate == 'ramp_only':
        _wstatus('STARTUP', phase='RAMP', wr='0', upd_sec=int(_t.time()), ready='0/3')
        _t.sleep(1.0)
        _wstatus('END', ready='0/3', end='2026/01/01 10:00:30', reason='中止の指示を受け付けました')
    else:
        _wstatus('END', ready='0/3', end='2026/01/01 11:01:01',
                 reason='定常稼働の指示が無いまま、指示を待つ上限（STARTUP_WAIT_SEC=3600 秒。2026/01/01 11:01:00）に達したため、試験を終了します')
if os.environ.get('FAKE_NOCSV') != '1':
    head = ('RUN_ID,PATTERN,STAGE_NO,PHASE,WINDOW_START,WINDOW_END,WINDOW_SEC,ROW_TYPE,API_ID,CONTAINER,CATEGORY,LABEL,TARGET_FACTOR,'
            'TARGET_TPS,TARGET_COUNT,ACTUAL_COUNT,ACTUAL_TPS,DEVIATION_PCT,JUDGE,ERROR_COUNT,ERROR_PCT,AVG_MS,MIN_MS,P50_MS,P90_MS,P95_MS,'
            'P99_MS,MAX_MS,AVG_LATENCY_MS,AVG_CONNECT_MS,PER_MIN_TARGET,PER_MIN_MIN,PER_MIN_MAX,PER_MIN_MAX_DEV_PCT')
    tail = ',12.5,3,10,20,25,30,40,11.0,1.0,,,,'
    rows = [
        # ラベルに , と " を含む API（CSV の引用符の中）・判定 NG の API・総合計
        '"%s","P0",1,"RAMP","2026/01/01 10:00:00","2026/01/01 10:01:00",60,"API","API01","IN","\u8a08\u6e2c","API01_IN_a,""b""",0.0500,3.0556,183.3,180,3.0000,-1.82,"\u5bfe\u8c61\u5916",0,0.000',
        '"%s","P0",1,"RAMP","2026/01/01 10:00:00","2026/01/01 10:01:00",60,"SUBTOTAL","TOTAL","-","-","\u3010\u7dcf\u5408\u8a08\u3011\u5168API",,6.6329,398.0,390,6.5000,-2.00,"\u5bfe\u8c61\u5916",1,0.256',
        '"%s","P0",1,"EVAL","2026/01/01 10:02:00","2026/01/01 10:05:00",180,"API","API01","IN","\u8a08\u6e2c","API01_IN_a,""b""",0.1000,6.1111,1100.0,1098,6.1000,-0.18,"OK",0,0.000',
        '"%s","P0",1,"EVAL","2026/01/01 10:02:00","2026/01/01 10:05:00",180,"API","API02","IN","\u8a08\u6e2c","API02_x",0.1000,6.1111,1100.0,900,5.0000,-18.18,"NG",3,0.333',
        '"%s","P0",1,"EVAL","2026/01/01 10:02:00","2026/01/01 10:05:00",180,"SUBTOTAL","TOTAL","-","-","\u3010\u7dcf\u5408\u8a08\u3011\u5168API",,13.2658,2387.8,2380,13.2222,-0.33,"OK",3,0.126',
    ]
    with open(os.path.join(out, 'perf_summary_%s.csv' % run_id), 'w', encoding='utf-8-sig', newline='') as f:
        f.write(head + '\r\n' + ''.join((r % run_id) + tail + '\r\n' for r in rows))
sys.exit(int(os.environ.get('FAKE_RC', '0')))
'''.replace('@@DEBUG_LINES@@', repr(DEBUG_LINES)).replace('@@MON_LINES@@', repr(MON_LINES))


def make_jmeter(td):
    """JMeter の代役を置いたフォルダ（JMETER_HOME）を作る。bin/jmeter（bash 用）と bin/jmeter.bat（Windows 用）。"""
    home = td / 'fake_jmeter'
    (home / 'bin').mkdir(parents=True)
    stub = home / 'stub.py'
    stub.write_text(STUB, encoding='utf-8')
    sh = home / 'bin' / 'jmeter'
    sh.write_bytes(('#!/usr/bin/env bash\nexec "%s" -X utf8 "%s" "$@"\n' % (Path(sys.executable).as_posix(), stub.as_posix())).encode('utf-8'))
    sh.chmod(0o755)
    (home / 'bin' / 'jmeter.bat').write_bytes(('@echo off\r\n"%s" -X utf8 "%s" %%*\r\nexit /b %%ERRORLEVEL%%\r\n' % (sys.executable, stub)).encode('ascii'))
    return home


# 終了後の Excel レポート（AUTO_REPORT）の jmeter_report.bat の代役: 引数を FAKE_REPORT_RECORD のファイルに 1 行（タブ区切り）で記録し、
# -o のファイル（レポートの代わり）を作る。FAKE_REPORT_RC: 終了コード（0 以外はレポートを作らない）。表示は ASCII だけ
REPORT_STUB = r'''# -*- coding: utf-8 -*-
import os, sys
args = sys.argv[1:]
rec = os.environ.get('FAKE_REPORT_RECORD', '')
if rec:
    with open(rec, 'a', encoding='utf-8') as f:
        f.write('\t'.join(args) + '\n')
rc = int(os.environ.get('FAKE_REPORT_RC', '0'))
print('[INFO] fake jmeter_report (rc=%d)' % rc)
if rc == 0 and '-o' in args:
    with open(args[args.index('-o') + 1], 'wb') as f:
        f.write(b'PK fake report')
sys.exit(rc)
'''


def make_report_tool(folder):
    """jmeter_report.bat の代役を folder に置く（実行スクリプトは jmeter_report.bat と jmeter_report.ps1 がそろったフォルダを探すため、.ps1 も置く）。"""
    folder.mkdir(parents=True, exist_ok=True)
    stub = folder / 'fake_report.py'
    stub.write_text(REPORT_STUB, encoding='utf-8')
    bat = folder / 'jmeter_report.bat'
    bat.write_bytes(('@echo off\r\n"%s" -X utf8 "%s" %%*\r\nexit /b %%ERRORLEVEL%%\r\n' % (sys.executable, stub)).encode('ascii'))
    (folder / 'jmeter_report.ps1').write_text('# fake\n', encoding='utf-8')
    return bat


def same_path(a, b):
    """同じファイル・フォルダを指すか（短い名前・大文字小文字・区切りの違いを除く）。"""
    return os.path.normcase(os.path.realpath(str(a))) == os.path.normcase(os.path.realpath(str(b)))


class OutputWatcher:
    """起動したプロセスの表示を別のスレッドで読み続け、表示が条件を満たすまで待てるようにする（起動の速さに左右されないように）。"""

    def __init__(self, proc):
        self.proc = proc
        self._buf = bytearray()
        self._lock = threading.Lock()
        self._thread = threading.Thread(target=self._pump, daemon=True)
        self._thread.start()

    def _pump(self):
        while True:
            chunk = self.proc.stdout.read1(4096)
            if not chunk:
                return
            with self._lock:
                self._buf += chunk

    def text(self):
        with self._lock:
            data = bytes(self._buf)
        return _decode(data)

    def wait_for(self, predicate, timeout=60):
        """表示が predicate を満たすまで待つ（満たしたら True）。"""
        deadline = time.time() + timeout
        while time.time() < deadline:
            if predicate(self.text()):
                return True
            if self.proc.poll() is not None:
                self._thread.join(10)
                return predicate(self.text())
            time.sleep(0.2)
        return False

    def finish(self, answer=None, timeout=60):
        """answer を送って（None は送らずに）終わるのを待ち、(終了コード, 表示) を返す。"""
        try:
            if answer is not None:
                self.proc.stdin.write(answer)
                self.proc.stdin.flush()
            self.proc.wait(timeout=timeout)
        finally:
            if self.proc.poll() is None:
                self.proc.kill()
                self.proc.wait()
            self._thread.join(10)
            for f in (self.proc.stdin, self.proc.stdout):
                try:
                    f.close()
                except OSError:
                    pass
        return self.proc.returncode, self.text()


def generate_stb4(td, name='stb4'):
    """input/stb4 の記入例（計測 2・背景 8 API）から perf 構成の JMX・props/・run/ を生成する。"""
    out = td / name
    with quiet():
        assert core.cmd_generate({'input': str(ROOT / 'input' / 'stb4' / 'api_definition_stb4.csv'), 'out': str(out)}) == 0
    return out


def generate_stb4_manual(td, name='stb4m'):
    """input/stb4 の記入例を perf_manual 構成（定常稼働への移行を人が判断する）で生成する。"""
    out = td / name
    with quiet():
        assert core.cmd_generate({'input': str(ROOT / 'input' / 'stb4' / 'api_definition_stb4.csv'),
                                  'settings': str(ROOT / 'input' / 'stb4' / 'api_definition_stb4_manual_settings.csv'), 'out': str(out)}) == 0
    return out


def gate_status(res, run_id, state, ready='1/3', steady='', end='', reason='', age=0, phase='SETTLE', wait_ready='1', steady_by='', unexpected=''):
    """perf_manual の実行状況のファイル（実行中の JMX の C01 が書く perf_status_<RUN_ID>.txt）を、更新が age 秒前として書く。"""
    res.mkdir(parents=True, exist_ok=True)
    text = ('# 実行状況\nRUN_ID=%s\nSTATE=%s\nPHASE=%s\nWAIT_READY=%s\nUPDATED=2026/01/01 10:05:04\nUPDATED_SEC=%d\nT0=2026/01/01 10:00:00\n'
            'RAMP_END=2026/01/01 10:01:00\nWAIT_LIMIT=2026/01/01 11:01:00\nREQUESTED_AT=%s\nSTEADY_AT=%s\nEND_AT=%s\nREADY=%s\nREADY_SINCE=\n'
            'REASON=%s\nSTEADY_BY=%s\nUNEXPECTED_END=%s\nSTEADY_FILE=x\nSTOP_FILE=y\n'
            '---\n[監視] 10:05:02  経過 0:05:00  ステージ1 SETTLE: 立ち上げ: 定常稼働の指示を待っています（テスト）\n'
            % (run_id, state, phase, wait_ready, int(time.time()) - age, steady, steady, end, ready, reason, steady_by, unexpected))
    (res / ('perf_status_%s.txt' % run_id)).write_text(text, encoding='utf-8')


def plan_block(text):
    """実行計画の表示のうち、実行環境で変わらない部分（テスト計画 ～ 接続先。パス・時刻を含む行は除く）。"""
    lines = [x.rstrip('\r') for x in text.split('\n')]
    start = next(i for i, x in enumerate(lines) if x.startswith('テスト計画'))
    end = next(i for i, x in enumerate(lines) if x.startswith('終了見込み'))
    return lines[start:end]


def decode_lines(data):
    """表示を行ごとに UTF-8 → OEM（日本語の Windows は cp932）の順で読む。Git Bash の .sh は UTF-8 で書き、そこから起動する
    Windows PowerShell の warmup.ps1 はパイプへの表示を cp932 で書くため（DNS サーバのアダプタ名など）、1 つの出力に両方が混ざる。"""
    out = []
    for raw in data.split(b'\n'):
        try:
            out.append(raw.decode('utf-8'))
        except UnicodeDecodeError:
            out.append(raw.decode('oem' if WINDOWS else 'utf-8', errors='replace'))
    return '\n'.join(out)


def warmup_lines(text):
    """実行計画のウォームアップの行（区切りの \\ は / にそろえる。.ps1 は props\\・warmup\\ と書くため）。"""
    keep = ('ウォームアップ    : ', '  対象の一覧      : ', '  リクエスト      : ', '[エラー] ウォームアップ')
    return [x.rstrip('\r').replace('\\', '/') for x in text.split('\n') if x.startswith(keep)]


class _WarmupHandler(http.server.BaseHTTPRequestHandler):
    """ウォームアップの HTTP チェックの相手: /ok = 200、それ以外 = 401。受け取ったリクエストを server.paths に記録する。"""
    def do_GET(self):
        self.server.paths.append((self.command, self.path))
        body = b'ok' if self.path == '/ok' else b'{"error":"denied"}'
        self.send_response(200 if self.path == '/ok' else 401)
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *args):
        pass


@contextlib.contextmanager
def warmup_server():
    """127.0.0.1 の HTTP サーバ（ウォームアップの名前解決・TCP 接続・HTTP チェックの相手）。"""
    server = http.server.ThreadingHTTPServer(('127.0.0.1', 0), _WarmupHandler)
    server.paths = []
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        yield server
    finally:
        server.shutdown()
        server.server_close()


def generate_warmup(td, port, structure='perf', target='', request=''):
    """127.0.0.1:port に送る 1 API の perf（perf_manual）構成を、ウォームアップの設定（warmup_target_file / warmup_request_file）付きで生成する。
    generate は JMX の接続先から warmup/api_test_targets.txt（127.0.0.1:port）を作る。"""
    write_csv(td / 'wu.csv', [['No', 'API名', 'URL', 'メソッド', '負荷区分', '送信量(件/時)'],
                              ['1', 'api1', 'http://127.0.0.1:%d/ok' % port, 'GET', '計測', '3600']])
    write_csv(td / 'wu_settings.csv', [['設定キー', '設定値'], ['jmx_structure', structure], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                       ['warmup_target_file', target], ['warmup_request_file', request]])
    out = td / ('wu_' + structure)
    with quiet():
        assert core.cmd_generate({'input': str(td / 'wu.csv'), 'out': str(out)}) == 0
    return out


class RunScriptCase(unittest.TestCase):
    STEM = 'STb4_FullPerfCapa'

    def script_env(self, home, env=None):
        """実行スクリプトの環境変数（テストを実行する環境の PERF_・FAKE_ の値は引き継がない）。"""
        e = dict(os.environ, JMETER_HOME=str(home))
        for k in ('PERF_YES', 'PERF_NO_ZIP', 'PERF_DEBUG', 'PERF_NO_WARMUP', 'PERF_NO_STEADY_CONSOLE', 'PERF_STEADY_CONSOLE_CMD',
                  'PERF_FORCE_STEADY_CONSOLE', 'PERF_RECORD_ENV', 'PERF_TEST_MEM_MB', 'PERF_PROGRESS_SEC', 'HEAP', 'FAKE_NOJTL',
                  'FAKE_NOCSV', 'FAKE_NODEBUG', 'FAKE_RC', 'FAKE_LOG_ENC', 'FAKE_NOMON', 'FAKE_GATE', 'FAKE_SLOW_PROGRESS',
                  'FAKE_OOM', 'PERF_ACK_SEC', 'PERF_REPORT_OPEN_CMD', 'PERF_REPORT_DIR', 'PERF_REPORT_FILE', 'FAKE_REPORT_RECORD',
                  'FAKE_REPORT_RC'):
            e.pop(k, None)
        e.update(env or {})
        return e

    def start_script(self, out, home, *args, env=None):
        """実行スクリプトを起動して Popen を返す（標準入力はパイプ。答えは後から送る）。"""
        return subprocess.Popen(self.command(out) + list(args), cwd=str(out), env=self.script_env(home, env), stdin=subprocess.PIPE,
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT)

    def run_script(self, out, home, *args, stdin=None, env=None, cwd=None, decode=_decode):
        """実行スクリプトを実行し (終了コード, 表示) を返す（stdin = None は入力なし。確認には答えない）。"""
        e = self.script_env(home, env)
        result = subprocess.run(self.command(out) + list(args), cwd=str(cwd or out), env=e, timeout=300, stdout=subprocess.PIPE,
                                stderr=subprocess.STDOUT, input=(stdin.encode('ascii') if stdin is not None else None),
                                stdin=(subprocess.DEVNULL if stdin is None else None))
        return result.returncode, decode(result.stdout)

    def run_warmup(self, out, home, *args, stdin=None, env=None):
        """ウォームアップを使う実行スクリプトを実行する（ローカルの HTTP サーバにはプロキシを通さない。表示は行ごとに読む）。"""
        e = {'no_proxy': '127.0.0.1,localhost', 'NO_PROXY': '127.0.0.1,localhost'}
        e.update(env or {})
        return self.run_script(out, home, *args, stdin=stdin, env=e, decode=decode_lines)

    def results(self, out):
        return sorted(p.name for p in (out / 'results').iterdir()) if (out / 'results').is_dir() else []

    def assertLine(self, line, text):
        """表示に line とちょうど同じ行がある（行末の CR は除く）。"""
        self.assertIn(line, [x.rstrip('\r') for x in text.split('\n')], text)

    # ---- 以下は .sh / .bat（.ps1）で同じ内容を確かめる（サブクラスが command を決める）
    def check_plan_matches_the_design(self):
        # STb4 設計書 3-6 / 3-7: P1 = 4200 秒・483 スレッド、P2 = 11400 秒、P3 = 6600 秒・722 スレッド、連続実行モード = 440 スレッド
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            for key, sec, hms, threads in (('p1', 4200, '1:10:00', 483), ('P2', 11400, '3:10:00', 483), ('p3', 6600, '1:50:00', 722)):
                rc, text = self.run_script(out, home, key, '--plan')
                self.assertEqual(rc, 0, text)
                self.assertIn('所要時間（計画）  : %d 秒 (%s)' % (sec, hms), text)
                self.assertIn('スレッド数の合計: %d（' % threads, text)
                self.assertIn('テスト計画        : STb4_全体パフォキャパ検証（FAST契約管理基盤）', text)
                self.assertIn('INTRA_HOST = https://intra-api.example.local:443', text)
                self.assertNotIn('[警告]', text)
            self.assertIn('  ステージ3  倍率 1.500（背景 1.500）  定常 1:20:00～1:50:00  合計   198.1533件/s（713352件/時）  計測   183.3333件/s  背景    14.8200件/s',
                          text)
            self.assertIn('  API01  100%=   61.1111件/s(   220000件/時)  最大倍率時=   91.6667件/s  スレッド=330[自動]  API01_IN_計測_販売条件チェック', text)
            # API別 スレッド数: 自動（リトルの法則）は、計算式に実際に使った値を入れて表示し、使った設定値とその指定元も表示する
            self.assertLine('--- API別 スレッド数（開始時に起動するスレッド数と、その決め方） ---', text)
            self.assertLine('  設定方法        : 自動（リトルの法則で算出）10 件 ／ 手動（APIxx_THREADS で指定）0 件 ／ 起動しない（送信量 0・無効）0 件', text)
            self.assertIn('  リトルの法則    : 同時に処理中の件数 L = 到着率 λ[件/s] × 1 件の処理時間 W[秒]', text)
            self.assertIn('  自動の計算式    : スレッド数 = 切り上げ( 送信量[件/s] × 最大負荷倍率 × 設計応答時間[秒] × 安全係数 )', text)
            self.assertLine('  最大負荷倍率    : LOAD_FACTORS=1.0,1.25,1.5 [p3] → 計測 1.5（最大値） ／ 背景 1.5（BG_SCALE_MODE=follow [p3]: 最大値）', text)
            self.assertLine('  設計応答時間    : 計測 3 秒（DESIGN_RT_SEC_M=3 [env]） ／ 背景 3 秒（DESIGN_RT_SEC_B=3 [env]）', text)
            self.assertLine('  安全係数        : 1.2（THREAD_SAFETY=1.2 [env]）', text)
            self.assertLine('  最小スレッド数  : 2（THREAD_MIN=2 [env]）', text)
            self.assertLine('  API01  計測    330 スレッド  自動（リトルの法則）: 61.1111件/s × 1.5 × 3秒 × 1.2 = 330.0000 → 切り上げ 330', text)
            self.assertLine('  API03  背景      2 スレッド  自動（リトルの法則）: 0.0900件/s × 1.5 × 3秒 × 1.2 = 0.4860 → 切り上げ 1 → 最小値 2（THREAD_MIN）',
                            text)
            self.assertLine('  API04  背景     15 スレッド  自動（リトルの法則）: 2.7500件/s × 1.5 × 3秒 × 1.2 = 14.8500 → 切り上げ 15', text)
            self.assertLine('  合計           722 スレッド  （API のスレッドグループ 721 ＋ 負荷倍率コントローラ 1）', text)
            rc, text = self.run_script(out, home, 'p1', '-JMEAS_MODE=chain', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('  M00（連続実行モード）スレッド=440  1反復で API01→API02 を順に送信', text)
            self.assertIn('スレッド=M00で実行(440)[M00で実行]', text)
            # 連続実行モード: M00 は 1 反復の API の数の分の設計応答時間（3 秒 × 2 API）で算出する
            self.assertLine('  設定方法        : 自動（リトルの法則で算出）9 件 ／ 手動（APIxx_THREADS・M00_THREADS で指定）0 件 ／ 起動しない（送信量 0・無効）0 件'
                            ' ／ M00 で実行 2 件', text)
            self.assertLine('  API01  計測      - スレッド  M00 で実行（連続実行モード。スレッド数は M00 の行）', text)
            self.assertLine('  M00    計測    440 スレッド  自動（リトルの法則）: 61.1111件/s × 1 × 6秒（3秒 × 2 API） × 1.2 = 440.0000 → 切り上げ 440', text)
            self.assertLine('  合計           483 スレッド  （API のスレッドグループ 482 ＋ 負荷倍率コントローラ 1）', text)
            self.assertEqual(self.results(out), [], '--plan は JMeter を起動しない（結果フォルダも作らない）')

    def check_manual_threads_and_sources(self):
        # 手動（APIxx_THREADS / M00_THREADS）: 指定した値と指定元を表示し、参考として自動の場合の値と、
        # その数で目標の送信量を送れる応答時間の上限（リトルの法則を逆に使う: スレッド数 ÷ 到着率）を表示する
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            (td / 'threads.properties').write_text('API04_THREADS=5\nTHREAD_SAFETY = 1.5\nAPI09_RATE_PH=7200\n', encoding='utf-8')
            rc, text = self.run_script(out, home, 'p1', '-q', str(td / 'threads.properties'), '-JAPI05_THREADS=7', '-JLOAD_FACTORS=',
                                       '-JDESIGN_RT_SEC_M=2.5', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertLine('  設定方法        : 自動（リトルの法則で算出）8 件 ／ 手動（APIxx_THREADS で指定）2 件 ／ 起動しない（送信量 0・無効）0 件', text)
            # 値の指定元: -q = 追加のファイル / -J = 実行時の指定 / env・p1 = props/ のファイル / JMX = JMX の既定値。空の値は未指定（既定値）
            self.assertLine('  最大負荷倍率    : LOAD_FACTORS 未指定のため PATTERN=P1 の既定 1.0 → 計測 1（最大値） ／ 背景 1（BG_SCALE_MODE=follow [JMX]: 最大値）',
                            text)
            self.assertLine('  設計応答時間    : 計測 2.5 秒（DESIGN_RT_SEC_M=2.5 [-J]） ／ 背景 3 秒（DESIGN_RT_SEC_B=3 [env]）', text)
            self.assertLine('  安全係数        : 1.5（THREAD_SAFETY=1.5 [-q]）', text)
            self.assertLine('  API01  計測    230 スレッド  自動（リトルの法則）: 61.1111件/s × 1 × 2.5秒 × 1.5 = 229.1667 → 切り上げ 230', text)
            self.assertLine('  API04  背景      5 スレッド  手動: API04_THREADS=5 [-q]（参考: 自動の場合は 13 スレッド'
                            ' ／ 応答時間が 5 ÷ 2.7500件/s = 1.82 秒以内なら目標の送信量を送れる）', text)
            self.assertLine('  API05  背景      7 スレッド  手動: API05_THREADS=7 [-J]（参考: 自動の場合は 2 スレッド'
                            ' ／ 応答時間が 7 ÷ 0.1600件/s = 43.75 秒以内なら目標の送信量を送れる）', text)
            # 送信量を props / -J で変えた API は、送信量の値と指定元も表示する（API一覧の値のままの API は表示しない）
            self.assertLine('  API09  背景      9 スレッド  自動（リトルの法則）: 2.0000件/s × 1 × 3秒 × 1.5 = 9.0000 → 切り上げ 9'
                            '（送信量: API09_RATE_PH=7200 [-q]）', text)
            self.assertLine('  合計           512 スレッド  （API のスレッドグループ 511 ＋ 負荷倍率コントローラ 1）', text)
            self.assertIn('スレッド数の合計: 512（', text)
            self.assertIn('スレッド=5[指定]', text)
            # 連続実行モードの M00_THREADS（1 反復 = 計測 API 2 件の応答時間の上限）
            rc, text = self.run_script(out, home, 'p1', '-JMEAS_MODE=chain', '-JM00_THREADS=9', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertLine('  M00    計測      9 スレッド  手動: M00_THREADS=9 [-J]（参考: 自動の場合は 440 スレッド'
                            ' ／ 1 反復の応答時間が 9 ÷ 61.1111件/s = 0.15 秒以内なら目標の送信量を送れる）', text)
            self.assertLine('  合計            52 スレッド  （API のスレッドグループ 51 ＋ 負荷倍率コントローラ 1）', text)
            rc, text = self.run_script(out, home, 'p1', '-JMEAS_MODE=chain', '-JAPI01_RATE_PH=0', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertLine('  M00    計測      0 スレッド  起動しない: 送信量 0（API01_RATE_PH=0 [-J]）', text)
            self.assertEqual(self.results(out), [])

    def check_overrides_and_input_errors(self):
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            # -J は -q のファイルより優先。追加の -q は env・パターンのファイルより後（-J より前）
            (td / 'extra.properties').write_text('# comment\nHOLD_SEC = 100\nAPI01_RATE_PH=3600\nSF_HOST=sf.override.test\n', encoding='utf-8')
            rc, text = self.run_script(out, home, 'p3', '-JLOAD_FACTORS=1.0,1.25,1.5,1.75', '-q', str(td / 'extra.properties'), '-JAPI02_RATE_PH=0',
                                       '-J', 'RAMPUP_SEC=10', '-JBG_SCALE_MODE=fixed', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('負荷倍率（段階）  : 1.0000,1.2500,1.5000,1.7500', text)
            self.assertIn('Ramp-Up           : 10 秒 ／ 段階間Ramp-Up: 300 秒 ／ 定常(各段階): 100 秒（うち安定待ち 0 秒）', text)
            self.assertIn('所要時間（計画）  : 1310 秒 (0:21:50)', text)                  # 10 + 4 × 100 + 3 × 300
            self.assertIn('[警告] SETTLE_SEC(300) が HOLD_SEC(100) 以上のため 0 として扱います', text)
            self.assertIn('  ステージ4  倍率 1.750（背景 1.000）', text)                     # 背景は 1 段目の倍率で固定
            self.assertIn('  API01  100%=    1.0000件/s(     3600件/時)  最大倍率時=    1.7500件/s  スレッド=7[自動]', text)   # ceil(1 × 1.75 × 3 × 1.2)
            self.assertIn('スレッド=0（送信しない）[送信しない]  API02_IN_計測_例表シミュレーション算出', text)
            self.assertIn('SF_HOST = https://sf.override.test:443', text)
            # API別 スレッド数: -J・-q で変えた値は、その値と指定元で表示する（背景は fixed のため 1 段目の倍率で算出）
            self.assertLine('  最大負荷倍率    : LOAD_FACTORS=1.0,1.25,1.5,1.75 [-J] → 計測 1.75（最大値） ／ 背景 1（BG_SCALE_MODE=fixed [-J]: 1 段目の値）', text)
            self.assertLine('  API01  計測      7 スレッド  自動（リトルの法則）: 1.0000件/s × 1.75 × 3秒 × 1.2 = 6.3000 → 切り上げ 7'
                            '（送信量: API01_RATE_PH=3600 [-q]）', text)
            self.assertLine('  API02  計測      0 スレッド  起動しない: 送信量 0（API02_RATE_PH=0 [-J]）', text)
            self.assertLine('  API04  背景     10 スレッド  自動（リトルの法則）: 2.7500件/s × 1 × 3秒 × 1.2 = 9.9000 → 切り上げ 10', text)
            # 入力値の誤りは、JMeter を起動する前にエラーで止める（JMX の S01 と同じ検証）
            rc, text = self.run_script(out, home, 'p1', '-JHOLD_SEC=abc', '-JPATTERN=P9', '-JLOAD_FACTORS=1,x,9', '-JBG_SCALE_MODE=up',
                                       '-JAPI03_RATE_PH=-1', '--yes')
            self.assertEqual(rc, 1, text)
            for message in ('[入力エラー] PATTERN=P9 は未定義です', "[入力エラー] LOAD_FACTORS の要素 'x' は数値ではありません",
                            '[入力エラー] 負荷倍率 9 は範囲外です', '[入力エラー] HOLD_SEC=abc は数値ではありません',
                            '[入力エラー] BG_SCALE_MODE=up は follow / fixed', '[入力エラー] API03_RATE_PH=-1 は0以上'):
                self.assertIn(message, text)
            self.assertIn('[ERROR] 入力値に誤りがあるため開始しません', text)
            rc, text = self.run_script(out, home, 'p1', '-JMEAS_MODE=chain', '-JAPI01_RATE_PH=7200', '--plan')
            self.assertIn('[警告] MEAS_MODE=chain では計測 API はすべて API01 と同じ件数（1 反復 = 2 API）で送信されます', text)
            # 引数の誤り・JMeter が無い場合
            rc, text = self.run_script(out, home, 'px')
            self.assertEqual(rc, 1, text)
            self.assertIn('[ERROR] パターンは p0 / p1 / p2 / p3 で指定してください: px', text)
            rc, text = self.run_script(out, home)
            self.assertEqual(rc, 1, text)
            self.assertIn('使い方:', text)
            rc, text = self.run_script(out, td / 'no_jmeter', 'p0', '--yes')
            self.assertEqual(rc, 1, text)
            self.assertIn('[ERROR] JMeter が見つかりません', text)
            self.assertEqual(self.results(out), [], '開始前に止まった場合は、結果フォルダを作らない')

    def check_confirmation(self):
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            for answer in (None, '', 'n\n', 'no\n', 'x\n'):
                rc, text = self.run_script(out, home, 'p0', stdin=answer)
                self.assertEqual(rc, 2, text)
                self.assertIn('この内容で性能試験を開始しますか？', text)
                self.assertIn('中止しました（JMeter は起動していません）', text)
            self.assertEqual(self.results(out), [])
            rc, text = self.run_script(out, home, 'p0', '--no-zip', stdin='y\n')
            self.assertEqual(rc, 0, text)
            self.assertIn('性能試験 実行結果', text)
            self.assertEqual(len(self.results(out)), 1)
            rc, text = self.run_script(out, home, 'p0', '--no-zip', env={'PERF_YES': '1'})       # 環境変数でも確認を省略できる
            self.assertEqual(rc, 0, text)
            self.assertNotIn('開始しますか', text)

    def check_run_shows_the_result_and_makes_a_zip(self):
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            rc, text = self.run_script(out, home, 'p0', '-y', '-JHOLD_SEC=120', '-Lorg.apache.jmeter=WARN', cwd=td)   # JMX のフォルダ以外から実行
            self.assertEqual(rc, 0, text)
            names = self.results(out)
            self.assertEqual(len(names), 2, names)
            run_id, archive = names
            self.assertRegex(run_id, r'^P0_\d{8}_\d{6}$')
            self.assertEqual(archive, run_id + '.zip')
            folder = out / 'results' / run_id
            # JMeter に渡した引数: スクリプトのオプション（-y）は渡さず、追加のオプションは最後にそのまま渡す
            args = (folder / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
            self.assertEqual(args[0], '-n')
            self.assertEqual([Path(a).name for a in (args[2], args[4], args[6])],
                             [self.STEM + '.jmx', self.STEM + '_env.properties', self.STEM + '_p0_smoke.properties'])
            self.assertEqual((args[1], args[3], args[5], args[7]), ('-t', '-q', '-q', '-JRUN_ID=' + run_id))
            self.assertEqual(args[-2:], ['-JHOLD_SEC=120', '-Lorg.apache.jmeter=WARN'])
            self.assertNotIn('-y', args)
            self.assertEqual(Path(args[8].split('=', 1)[1]).name, run_id)
            # 実行結果: 所要時間・区間ごとの負荷（総合計）・判定（ラベルに , と " を含む API も正しく数える）
            self.assertIn('所要時間（計画）  : 180 秒 (0:03:00)', text)
            self.assertRegex(text, r'実行した所要時間  : \d+ 秒 \(\d+:\d\d:\d\d\)  ※ 計画 180 秒 \(0:03:00\)')
            self.assertIn('JMeter の終了コード: 0', text)
            self.assertIn('  ステージ1 EVAL      180秒  目標    13.2658件/s  実績    13.2222件/s  差   -0.33%  件数      2380  エラー       3 (0.126%)'
                          '  平均 12.5ms  90%tile 20ms  判定 OK', text)
            self.assertIn('  合計: 送信 2770 件 ／ エラー 4 件 (0.144%) ／ 平均 11.5417 件/s（負荷をかけた時間 240 秒 (0:04:00)）', text)
            self.assertIn('  評価区間の送信量の判定（API 別）: OK 1 件 ／ NG 1 件 ／ 参考・対象外 0 件（NG: ステージ1 API02）', text)
            self.assertIn('JMeter の集計（全体）: summary = 2770 in 00:04:00 = 11.5/s', text)
            self.assertIn('結果のアーカイブ  : ', text)
            self.assertIn(archive, text)
            # zip: 中身は <RUN_ID>/ フォルダごと（区切りは /）。開始前の実行計画と実行結果の記録（run_summary）も入る
            with zipfile.ZipFile(str(out / 'results' / archive)) as z:
                entries = [n for n in z.namelist() if not n.endswith('/')]
                self.assertEqual(sorted(entries), sorted(run_id + '/' + n for n in (
                    'args.txt', 'result_%s.jtl' % run_id, 'jmeter_%s.log' % run_id, 'perf_summary_%s.csv' % run_id,
                    'run_summary_%s.txt' % run_id, 'report_all/index.html')))
                summary = z.read('%s/run_summary_%s.txt' % (run_id, run_id)).decode('utf-8-sig')
            self.assertIn('性能試験 実行計画（開始前の確認）', summary)
            self.assertIn('性能試験 実行結果', summary)
            self.assertIn('合計: 送信 2770 件', summary)

    def check_failures(self):
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            # JMeter がテストを実行しなかった（JTL が無い）: エラーで終わり、zip は作らない
            rc, text = self.run_script(out, home, 'p0', '--yes', env={'FAKE_NOJTL': '1'})
            self.assertEqual(rc, 1, text)
            self.assertIn('[ERROR] 結果ファイル（JTL）がありません', text)
            self.assertNotIn('結果のアーカイブ', text)
            self.assertEqual([n for n in self.results(out) if n.endswith('.zip')], [])
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            # JMeter がエラーで終了・集計 CSV が無い: JMeter の終了コードで終わる（結果は zip にまとめる）
            rc, text = self.run_script(out, home, 'p0', '--yes', env={'FAKE_RC': '3', 'FAKE_NOCSV': '1'})
            self.assertEqual(rc, 3, text)
            self.assertIn('[警告] 集計 CSV（perf_summary_', text)
            self.assertIn('[ERROR] JMeter がエラーで終了しました（終了コード 3）', text)
            self.assertEqual(len([n for n in self.results(out) if n.endswith('.zip')]), 1)
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            rc, text = self.run_script(out, home, 'p0', '--yes', env={'PERF_NO_ZIP': '1'})
            self.assertEqual(rc, 0, text)
            self.assertIn('--no-zip のため', text)
            self.assertEqual([n for n in self.results(out) if n.endswith('.zip')], [])

    def check_debug_mode(self):
        # デバッグモード（--debug / PERF_DEBUG=1）: 実行計画に表示し、JMeter に -JDEBUG_LOG（結果フォルダの debug_requests_<RUN_ID>.txt）を
        # 渡す。終了後はデバッグログの場所・件数・API ごとの最初のリクエスト・NG の最初の行を表示する。既定（本番モード）は渡さない
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            rc, text = self.run_script(out, home, 'p0', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('実行モード        : 本番（デバッグログは書き出しません。', text)
            self.assertNotIn('デバッグログ      :', text)
            rc, text = self.run_script(out, home, 'p0', '--plan', '--debug')
            self.assertEqual(rc, 0, text)
            self.assertIn('実行モード        : デバッグ（--debug）。全リクエストの送信先 URL・HTTP ステータスコード・レスポンスメッセージ・リクエストボディ・リクエストヘッダ', text)
            expect = re.search(r'想定送信件数（全区間の合計・概算）: 約 (\d+) 件', text).group(1)
            self.assertIn('debug_requests_P0_<開始日時>.txt（想定 約 %s 行。実行中も追記されます）' % expect, text)
            self.assertNotIn('[注意]', text)                                       # 疎通確認（p0）では注意を表示しない
            rc, text = self.run_script(out, home, 'p1', '--plan', env={'PERF_DEBUG': '1'})     # 環境変数でも指定できる
            self.assertEqual(rc, 0, text)
            self.assertIn('実行モード        : デバッグ（--debug）', text)
            self.assertIn('[注意] デバッグモードでは全リクエストを 1 行ずつ書き出すため', text)
            self.assertEqual(self.results(out), [])
            # 本番モードの実行: -JDEBUG_LOG を渡さず、デバッグログの表示もしない
            rc, text = self.run_script(out, home, 'p0', '--yes', '--no-zip')
            self.assertEqual(rc, 0, text)
            run_id = self.results(out)[0]
            self.assertNotIn('DEBUG_LOG', (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8'))
            for shown in ('デバッグログ      :', '--- デバッグログ', '  デバッグログ:', '[警告] デバッグログ'):
                self.assertNotIn(shown, text)
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            rc, text = self.run_script(out, home, 'p0', '-y', '--debug', '-JHOLD_SEC=120')
            self.assertEqual(rc, 0, text)
            run_id, archive = self.results(out)
            name = 'debug_requests_%s.txt' % run_id
            # -JDEBUG_LOG は -JJTL_FILE の後（追加のオプションは最後のまま）。--debug は JMeter に渡さない
            args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
            self.assertTrue(args[9].startswith('-JJTL_FILE='), args)
            self.assertTrue(args[10].startswith('-JDEBUG_LOG='), args)
            path = args[10].split('=', 1)[1]
            self.assertEqual(Path(path).name, name)
            self.assertEqual(Path(path).parent.name, run_id)
            self.assertEqual(args[-1], '-JHOLD_SEC=120')
            self.assertNotIn('--debug', args)
            self.assertLine('デバッグログ      : ' + path, text)                    # 開始時（実行中も確認できるように）
            self.assertLine('--- デバッグログ（--debug。1 リクエスト 1 行: 送信時刻 | 結果 | HTTP リクエストの名前 | メソッド URL | ステータス | レスポンスメッセージ | リクエストボディ | リクエストヘッダ'
                            ' | エラー） ---', text)
            self.assertLine('  ファイル    : ' + path, text)
            self.assertLine('  件数        : 3 件（OK 2 件 ／ NG 1 件）', text)
            self.assertLine('  API ごとの最初のリクエスト（2 API）:', text)
            self.assertLine('    ' + DEBUG_LINES[0], text)
            self.assertLine('    ' + DEBUG_LINES[1], text)
            self.assertNotIn(DEBUG_LINES[2], text)                                   # 同じ API の 2 件目は表示しない
            self.assertIn('  NG の最初の 1 件（NG の行の一覧: ', text)
            self.assertEqual(text.count('    ' + DEBUG_LINES[1]), 2)                 # API ごとの最初・NG の最初
            self.assertIn('  全件の確認  : ', text)
            self.assertLine('  デバッグログ: ' + path, text)                          # 結果ファイルの一覧
            with zipfile.ZipFile(str(out / 'results' / archive)) as z:
                self.assertIn(run_id + '/' + name, z.namelist())
                summary = z.read('%s/run_summary_%s.txt' % (run_id, run_id)).decode('utf-8-sig')
            self.assertIn('  件数        : 3 件（OK 2 件 ／ NG 1 件）', summary)
            # デバッグログが作られなかった場合（HTTP リクエストを 1 件も送信しなかったなど）は警告する
            rc, text = self.run_script(out, home, 'p0', '-y', '--debug', '--no-zip', env={'FAKE_NODEBUG': '1'})
            self.assertEqual(rc, 0, text)
            self.assertIn('[警告] デバッグログがありません: ', text)
        with workdir() as td:
            # 前の版で生成した JMX（デバッグログの出力処理が無い）に --debug を付けた場合は、JMeter を起動せずにエラー
            out, home = generate_stb4(td), make_jmeter(td)
            jmx = out / (self.STEM + '.jmx')
            jmx.write_bytes(jmx.read_bytes().replace(b'DEBUG_LOG', b'OLD_X'))
            for extra in (['--yes'], ['--plan']):
                rc, text = self.run_script(out, home, 'p0', '--debug', *extra)
                self.assertEqual(rc, 1, text)
                self.assertIn('[エラー] この JMX にはデバッグログの出力処理（DEBUG_LOG）がありません', text)
                self.assertIn('[ERROR] --debug を指定しましたが、JMX にデバッグログの出力処理が無いため開始しません', text)
            rc, text = self.run_script(out, home, 'p0', '--plan')                     # --debug を付けなければ実行できる
            self.assertEqual(rc, 0, text)
            self.assertEqual(self.results(out), [])

    def check_send_only(self):
        # 送信対象の絞り込み（JMeter のプロパティ SEND_ONLY。-JSEND_ONLY=条件 または props のファイル）:
        # 条件（集計グループ / M = 計測 / B = 背景 / 集計グループ:負荷区分）に当てはまる API だけを送信する。実行計画に、送信する API と
        # 送信しない API を集計グループ・負荷区分ごとに表示し、スレッド数・負荷も送信する API だけで計算する。未指定の場合はすべての API
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            # 未指定: すべての API を送信（スレッド数などは、これまでと同じ）
            rc, text = self.run_script(out, home, 'p1', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertLine('送信対象          : すべての API（SEND_ONLY 未指定） → 送信する API 10 件 ／ 送信しない API 0 件', text)
            self.assertLine('  IN 計測  送信する 2 件（API01 API02）', text)
            self.assertLine('  IN 背景  送信する 4 件（API03 API04 API05 API06）', text)
            self.assertLine('  SF 背景  送信する 4 件（API07 API08 API09 API10）', text)
            self.assertIn('スレッド数の合計: 483（', text)
            self.assertLine('  設定方法        : 自動（リトルの法則で算出）10 件 ／ 手動（APIxx_THREADS で指定）0 件 ／ 起動しない（送信量 0・無効）0 件', text)
            self.assertNotIn('[対象外]', text)
            self.assertNotIn('送信対象外', text)
            # 条件ごとの、送信する API の数・スレッド数の合計（負荷倍率コントローラの 1 を含む）・内訳の行・非出力（除外）API
            # SEND_ONLY 指定時は対象外の API を計画・サマリーに一切出力しない
            in_m, in_b, sf_b = 'API01 API02', 'API03 API04 API05 API06', 'API07 API08 API09 API10'
            cases = [
                ('IN', 6, 457, ['  IN 計測  送信する 2 件（%s）' % in_m, '  IN 背景  送信する 4 件（%s）' % in_b], ['API07', 'API08', 'API09', 'API10']),
                ('SF', 4, 27, ['  SF 背景  送信する 4 件（%s）' % sf_b], ['API01', 'API02', 'API03', 'API04', 'API05', 'API06']),
                ('M', 2, 441, ['  IN 計測  送信する 2 件（%s）' % in_m], ['API03', 'API07', 'API10']),
                ('B', 8, 43, ['  IN 背景  送信する 4 件（%s）' % in_b, '  SF 背景  送信する 4 件（%s）' % sf_b], ['API01', 'API02']),
                ('API01', 1, 221, ['  IN 計測  送信する 1 件（API01）'], ['API02', 'API03', 'API07', 'API10']),
                ('API02', 1, 221, ['  IN 計測  送信する 1 件（API02）'], ['API01', 'API03', 'API07', 'API10']),
                ('IN:M', 2, 441, ['  IN 計測  送信する 2 件（%s）' % in_m], ['API03', 'API07']),
                ('IN:B', 4, 17, ['  IN 背景  送信する 4 件（%s）' % in_b], ['API01', 'API02', 'API07']),
                ('SF:B', 4, 27, ['  SF 背景  送信する 4 件（%s）' % sf_b], ['API01', 'API03']),
                ('IN:B,SF:B', 8, 43, ['  IN 背景  送信する 4 件（%s）' % in_b, '  SF 背景  送信する 4 件（%s）' % sf_b], ['API01', 'API02']),
                ('in:m+sf', 6, 467, ['  IN 計測  送信する 2 件（%s）' % in_m, '  SF 背景  送信する 4 件（%s）' % sf_b], ['API03', 'API04', 'API05', 'API06']),
            ]
            for cond, n_send, threads, lines, excluded in cases:
                with self.subTest(cond=cond):
                    rc, text = self.run_script(out, home, 'p1', '-JSEND_ONLY=' + cond, '--plan')
                    self.assertEqual(rc, 0, text)
                    self.assertLine('送信対象          : SEND_ONLY=%s [-J]（対象 API のみを送信・集計） → 送信する API %d 件'
                                    % (cond, n_send), text)
                    for line in lines:
                        self.assertLine(line, text)
                    for ex_id in excluded:
                        self.assertNotIn(ex_id, text, '対象外 %s が計画に出力されました (cond=%s)' % (ex_id, cond))
                    self.assertNotIn('[対象外]', text)
                    self.assertNotIn('送信対象外', text)
                    self.assertIn('スレッド数の合計: %d（' % threads, text)
                    self.assertLine('  合計         %5d スレッド  （API のスレッドグループ %d ＋ 負荷倍率コントローラ 1）' % (threads, threads - 1), text)
                    self.assertNotIn('[警告]', text)
            # 計測 API のみ（IN:M）: 段階ごとの負荷は「計測 API のみ」、対象外 API は一切表示しない
            rc, text = self.run_script(out, home, 'p1', '-JSEND_ONLY=IN:M', '--plan')
            self.assertIn('--- 段階ごとの負荷（定常時の目標送信量。計測 API のみ） ---', text)
            self.assertIn('  ステージ1  倍率 1.000  定常 0:10:00～1:10:00  計測   122.2222件/s（440000件/時）', text)
            self.assertIn('  API01  100%=   61.1111件/s(   220000件/時)  最大倍率時=   61.1111件/s  スレッド=220[自動]  API01_IN_計測_販売条件チェック', text)
            self.assertNotIn('API03', text)
            self.assertNotIn('API07', text)
            self.assertLine('  設定方法        : 自動（リトルの法則で算出）2 件 ／ 手動（APIxx_THREADS で指定）0 件 ／ 起動しない（送信量 0・無効）0 件', text)
            self.assertLine('  API01  計測    220 スレッド  自動（リトルの法則）: 61.1111件/s × 1 × 3秒 × 1.2 = 220.0000 → 切り上げ 220', text)
            # 送信量による制御（APIxx_RATE_PH=0）・スレッド数の指定は、送信対象の API にそのまま使える（対象外 API は表示しない）
            rc, text = self.run_script(out, home, 'p1', '-JSEND_ONLY=IN', '-JAPI03_RATE_PH=0', '-JAPI04_THREADS=5', '-JAPI08_RATE_PH=0', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertLine('送信対象          : SEND_ONLY=IN [-J]（対象 API のみを送信・集計） → 送信する API 5 件 ／ 送信しない対象 API 1 件', text)
            self.assertLine('  IN 背景  送信する 3 件（API04 API05 API06） ／ 送信しない 1 件（API03[送信量 0]）', text)
            self.assertLine('  API03  背景      0 スレッド  起動しない: 送信量 0（API03_RATE_PH=0 [-J]）', text)
            self.assertNotIn('API07', text.split('送信対象          :')[1])
            self.assertNotIn('API08', text.split('送信対象          :')[1])
            self.assertLine('  設定方法        : 自動（リトルの法則で算出）4 件 ／ 手動（APIxx_THREADS で指定）1 件 ／ 起動しない（送信量 0・無効）1 件', text)
            # 連続実行モード: 計測 API が送信対象なら M00 で送信し、対象外なら M00 も起動しない
            rc, text = self.run_script(out, home, 'p1', '-JMEAS_MODE=chain', '-JSEND_ONLY=M', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertLine('  IN 計測  送信する 2 件（API01 API02）', text)
            self.assertLine('  M00    計測    440 スレッド  自動（リトルの法則）: 61.1111件/s × 1 × 6秒（3秒 × 2 API） × 1.2 = 440.0000 → 切り上げ 440', text)
            self.assertLine('  合計           441 スレッド  （API のスレッドグループ 440 ＋ 負荷倍率コントローラ 1）', text)
            rc, text = self.run_script(out, home, 'p1', '-JMEAS_MODE=chain', '-JSEND_ONLY=B', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertNotIn('API01', text)
            self.assertNotIn('API02', text)
            self.assertNotIn('M00', text.split('--- API別 スレッド数')[1].split('--- 接続先')[0].replace('M00_THREADS', ''))
            self.assertLine('  合計            43 スレッド  （API のスレッドグループ 42 ＋ 負荷倍率コントローラ 1）', text)
            # props のファイルでも指定できる（-q のファイル・props/ の env のファイル）。-J が優先し、空の値は未指定（すべての API）
            (td / 'only.properties').write_text('SEND_ONLY = SF:B\n', encoding='utf-8')
            rc, text = self.run_script(out, home, 'p1', '-q', str(td / 'only.properties'), '--plan')
            self.assertLine('送信対象          : SEND_ONLY=SF:B [-q]（対象 API のみを送信・集計） → 送信する API 4 件', text)
            env_props = out / 'props' / (self.STEM + '_env.properties')
            env_text = env_props.read_text(encoding='utf-8')
            self.assertIn('\n#SEND_ONLY=\n', env_text)                              # 生成した env のファイルには、記入例を # 付きで書く
            env_props.write_text(env_text.replace('\n#SEND_ONLY=\n', '\nSEND_ONLY=B\n'), encoding='utf-8')
            rc, text = self.run_script(out, home, 'p1', '--plan')
            self.assertLine('送信対象          : SEND_ONLY=B [env]（対象 API のみを送信・集計） → 送信する API 8 件', text)
            rc, text = self.run_script(out, home, 'p1', '-JSEND_ONLY=IN:M', '--plan')
            self.assertLine('送信対象          : SEND_ONLY=IN:M [-J]（対象 API のみを送信・集計） → 送信する API 2 件', text)
            rc, text = self.run_script(out, home, 'p1', '-JSEND_ONLY=', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertLine('送信対象          : すべての API（SEND_ONLY 未指定） → 送信する API 10 件 ／ 送信しない API 0 件', text)
            self.assertIn('スレッド数の合計: 483（', text)
            env_props.write_text(env_text, encoding='utf-8')
            # 条件の誤り（当てはまる API が無い・負荷区分の語の誤り）は、JMeter を起動する前にエラーで止める（JMX の S01 と同じ検証）
            rc, text = self.run_script(out, home, 'p1', '-JSEND_ONLY=XX,IN:Z,SF:M', '--yes')
            self.assertEqual(rc, 1, text)
            for message in ("[入力エラー] SEND_ONLY の条件 'XX' に当てはまる API がありません（集計グループ: IN / SF ／ 負荷区分: M = 計測 / B = 背景 ／ 組み合わせ: 集計グループ:負荷区分 ／ API番号: API01～API10）",
                            "[入力エラー] SEND_ONLY の条件 'IN:Z' の負荷区分 'Z' は M（計測）/ B（背景）のいずれかを指定してください（書き方: 集計グループ:負荷区分。例: IN:M）",
                            "[入力エラー] SEND_ONLY の条件 'SF:M' に当てはまる API がありません"):
                self.assertIn(message, text)
            self.assertIn('[ERROR] 入力値に誤りがあるため開始しません', text)
            self.assertEqual(self.results(out), [])
            # テストデータの確認は、送信する API のデータファイルだけ（送信しない API のデータファイルが無くても警告しない）
            (out / 'data' / 'B05_keiyaku_naiyo_shokai_shoken.csv').unlink()
            (out / 'data' / 'API07_headers.csv').unlink()
            rc, text = self.run_script(out, home, 'p1', '--plan')
            self.assertIn('[警告] テストデータがありません: ', text)
            self.assertIn('（API07_DATA_FILE）', text)
            self.assertIn('（API07_HEADER_FILE）', text)
            rc, text = self.run_script(out, home, 'p1', '-JSEND_ONLY=IN', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertNotIn('[警告]', text)
        with workdir() as td:
            # 実行: SEND_ONLY 指定時は対象外 ThreadGroup を enabled="false" にした一時 JMX（.run_<RUN_ID>__*.jmx）を JMeter に渡し、終了後に自動削除する
            out, home = generate_stb4(td), make_jmeter(td)
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', '-JSEND_ONLY=API01', env={'PERF_RECORD_JMX': '1'})
            self.assertEqual(rc, 0, text)
            run_id = self.results(out)[0]
            args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
            self.assertEqual(args[-1], '-JSEND_ONLY=API01')
            passed_t = args[args.index('-t') + 1]
            self.assertIn('.run_' + run_id + '__', os.path.basename(passed_t))
            self.assertFalse(os.path.exists(passed_t), '一時 JMX が終了後に削除されていません: ' + passed_t)
            passed_jmx = (out / 'results' / run_id / 'passed.jmx').read_text(encoding='utf-8')
            self.assertRegex(passed_jmx, r'<ThreadGroup[^>]*testname="TG_API01_[^"]*"[^>]*enabled="true"')
            for ex_id in ('API02', 'API03', 'API07', 'API10', 'M00'):
                self.assertRegex(passed_jmx, r'<ThreadGroup[^>]*testname="TG_%s_[^"]*"[^>]*enabled="false"' % ex_id)
            shown = '送信対象          : SEND_ONLY=API01 [-J]（対象 API のみを送信・集計） → 送信する API 1 件'
            self.assertLine(shown, text)                                             # 開始前の実行計画
            self.assertLine(shown + '（集計 CSV・下の実績は、送信対象の API だけの集計です）', text)   # 実行結果
            summary = (out / 'results' / run_id / ('run_summary_%s.txt' % run_id)).read_text(encoding='utf-8-sig')
            self.assertEqual(summary.count(shown), 2)
            plan_part = summary.split('==================== 性能試験 実行結果 ====================')[0]
            for ex_id in ('API02', 'API03', 'API07', 'API10'):
                self.assertNotIn(ex_id, plan_part)
            # 未指定の実行では元の JMX をそのまま使い、実行結果に送信対象を表示しない（JMeter にも渡さない）
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip')
            self.assertEqual(rc, 0, text)
            self.assertEqual(text.count('送信対象          : '), 1)
            run_id = [n for n in self.results(out) if n != run_id][0]
            args2 = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
            self.assertNotIn('SEND_ONLY', '\n'.join(args2))
            self.assertEqual(os.path.basename(args2[args2.index('-t') + 1]), self.STEM + '.jmx')
        with workdir() as td:
            # 前の版で生成した JMX（送信対象の絞り込みの処理が無い）に SEND_ONLY を指定した場合は、JMeter を起動せずにエラー
            # （指定しても、すべての API を送信してしまうため）。指定しなければ、これまでと同じように実行できる
            out, home = generate_stb4(td), make_jmeter(td)
            jmx = out / (self.STEM + '.jmx')
            jmx.write_bytes(jmx.read_bytes().replace(b'SEND_ONLY', b'OLD_X'))
            for extra in (['--yes'], ['--plan']):
                rc, text = self.run_script(out, home, 'p0', '-JSEND_ONLY=IN', *extra)
                self.assertEqual(rc, 1, text)
                self.assertIn('[エラー] この JMX には送信対象の絞り込み（SEND_ONLY）の処理がありません', text)
                self.assertIn('[ERROR] SEND_ONLY を指定しましたが、JMX に送信対象の絞り込みの処理が無いため開始しません', text)
            rc, text = self.run_script(out, home, 'p1', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('スレッド数の合計: 483（', text)
            self.assertEqual(self.results(out), [])

    def check_send_only_with_mixed_groups(self):
        # 計測 API の集計グループが分かれている API一覧・集計グループなしの API（- で指定）。連続実行モードでは、計測 API の一部だけを
        # 送信対象にできない（M00 は 1 反復で計測 API を順に送るため。JMeter を起動する前にエラーで止める）
        with workdir() as td:
            write_csv(td / 'mixed.csv', [['No', 'URL', 'メソッド', '負荷区分', '送信量(件/時)', '集計グループ', '有効'],
                                         ['1', 'https://x.test/a', 'GET', '計測', '3600', 'IN', 'Y'], ['2', 'https://x.test/b', 'GET', '計測', '3600', 'SF', 'Y'],
                                         ['3', 'https://x.test/c', 'GET', '背景', '7200', 'SF', 'Y'], ['4', 'https://x.test/d', 'GET', '背景', '7200', '', 'Y'],
                                         ['5', 'https://x.test/e', 'GET', '背景', '7200', 'IN', 'N']])
            write_csv(td / 'mixed_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            out = td / 'mixed'
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'mixed.csv'), 'out': str(out)}), 0)
            home = make_jmeter(td)
            self.STEM = 'api_test'
            try:
                rc, text = self.run_script(out, home, 'p1', '--plan')
                self.assertEqual(rc, 0, text)
                self.assertLine('送信対象          : すべての API（SEND_ONLY 未指定） → 送信する API 4 件 ／ 送信しない API 1 件', text)
                for line in ('  IN 計測  送信する 1 件（API01）', '  SF 計測  送信する 1 件（API02）', '  SF 背景  送信する 1 件（API03）',
                             '  - 背景  送信する 1 件（API04）', '  IN 背景  送信しない 1 件（API05[無効]）'):
                    self.assertLine(line, text)
                rc, text = self.run_script(out, home, 'p1', '-JSEND_ONLY=-,SF:M', '--plan')
                self.assertEqual(rc, 0, text)
                for line in ('  SF 計測  送信する 1 件（API02）', '  - 背景  送信する 1 件（API04）'):
                    self.assertLine(line, text)
                for ex_id in ('API01', 'API03', 'API05'):
                    self.assertNotIn(ex_id, text)
                rc, text = self.run_script(out, home, 'p1', '-JSEND_ONLY=XX', '--plan')
                self.assertEqual(rc, 1, text)
                self.assertIn("[入力エラー] SEND_ONLY の条件 'XX' に当てはまる API がありません（集計グループ: IN / SF / - ／", text)
                rc, text = self.run_script(out, home, 'p1', '-JMEAS_MODE=chain', '-JSEND_ONLY=IN', '--yes')
                self.assertEqual(rc, 1, text)
                self.assertIn('[入力エラー] MEAS_MODE=chain（連続実行）では計測 API を 1 反復で順に送信するため、計測 API の一部だけを送信対象にすることはできません'
                              '（SEND_ONLY の対象: API01 ／ 対象外: API02）。SEND_ONLY の条件を見直すか、MEAS_MODE=independent で実行してください', text)
                rc, text = self.run_script(out, home, 'p1', '-JMEAS_MODE=chain', '-JSEND_ONLY=M', '--plan')
                self.assertEqual(rc, 0, text)
                self.assertIn('  M00（連続実行モード）スレッド=8  1反復で API01→API02 を順に送信', text)
                self.assertNotIn('API03', text)
                self.assertNotIn('API04', text)
                self.assertNotIn('API05', text)
                self.assertEqual(self.results(out), [])
            finally:
                del self.STEM

    def check_console_monitor(self):
        # 実行中の表示（JMX の C02 が、summary の行に続けて [監視] の行に API 別の Active スレッド数・送信量・定常状態への移行などを表示する）:
        # 実行計画に表示の間隔（MONITOR_SEC）とその指定元を表示し、入力値の誤りは JMeter を起動する前に止める。終了後は、jmeter.log の
        # 「PERF 監視」の出来事（定期の表示の行は除く）を実行結果に表示する（jmeter.log が UTF-8 / MS932（Windows の JMeter）のどちらでも）
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            shown = '実行中の表示      : JMeter の summary の行に続けて、[監視] の行に API 別の Active スレッド数（動作中のスレッド数）・送信量を %s 秒ごとに表示し、' \
                    '全スレッドの起動（●）・定常状態への移行（★）・評価区間の開始（◆）を表示します（%s）'
            rc, text = self.run_script(out, home, 'p1', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertLine(shown % (30, 'MONITOR_SEC=30 [JMX]'), text)
            rc, text = self.run_script(out, home, 'p1', '-JMONITOR_SEC=60', '--plan')
            self.assertLine(shown % (60, 'MONITOR_SEC=60 [-J]'), text)
            rc, text = self.run_script(out, home, 'p1', '-JMONITOR_SEC=0', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertLine('実行中の表示      : JMeter の summary の行と、[監視] の行に全スレッドの起動（●）・定常状態への移行（★）・評価区間の開始（◆）を表示します'
                            '（API 別の定期の表示なし: MONITOR_SEC=0 [-J]）', text)
            env_props = out / 'props' / (self.STEM + '_env.properties')
            env_text = env_props.read_text(encoding='utf-8')
            self.assertIn('\n#MONITOR_SEC=30\n', env_text.replace('\r\n', '\n'))   # 生成した env のファイルには、記入例を # 付きで書く
            env_props.write_text(env_text.replace('#MONITOR_SEC=30', 'MONITOR_SEC=15'), encoding='utf-8')
            rc, text = self.run_script(out, home, 'p1', '--plan')
            self.assertLine(shown % (15, 'MONITOR_SEC=15 [env]'), text)
            env_props.write_text(env_text, encoding='utf-8')
            # 入力値の誤り（負の数・数値でない）は、JMeter を起動する前にエラーで止める（JMX の S01 と同じ検証）
            for value, message in (('-1', '[入力エラー] MONITOR_SEC=-1 は0以上を指定してください'), ('abc', '[入力エラー] MONITOR_SEC=abc は数値ではありません')):
                rc, text = self.run_script(out, home, 'p1', '-JMONITOR_SEC=' + value, '--yes')
                self.assertEqual(rc, 1, text)
                self.assertLine(message, text)
                self.assertIn('[ERROR] 入力値に誤りがあるため開始しません', text)
            self.assertEqual(self.results(out), [])
            # 実行: 実行結果に、jmeter.log の [監視] の出来事を表示し、記録（run_summary）に残す。定期の表示の行・表の行は表示しない
            events = ['  ' + t[:19] + '  ' + x for t, x in MON_EVENTS]
            for enc in ('utf-8', 'cp932'):
                with self.subTest(log_encoding=enc):
                    prev = set(self.results(out))
                    rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', env={'FAKE_LOG_ENC': enc})
                    self.assertEqual(rc, 0, text)
                    run_id = (set(self.results(out)) - prev).pop()
                    head = '--- 立ち上がり・定常状態（jmeter.log の [監視] の出来事。● = 全スレッドが起動（Ramp-Up 完了） ／ ★ = 定常状態に移行 ／ ◆ = 評価区間の開始） ---'
                    self.assertLine(head, text)
                    lines = [x.rstrip('\r') for x in text.split('\n')]
                    start = lines.index(head)
                    self.assertEqual(lines[start + 1:start + 1 + len(events)], events, text)
                    self.assertTrue(lines[start + 1 + len(events)].startswith('--- 結果ファイル'), text)
                    self.assertNotIn('経過 0:01:31', text)
                    summary = (out / 'results' / run_id / ('run_summary_%s.txt' % run_id)).read_text(encoding='utf-8-sig')
                    self.assertIn(events[2], summary)
                    args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
                    # Git Bash（Windows）で動かす .sh は、[監視] の行をこの端末と同じ UTF-8 で書くように JMeter に指定する（追加のオプションの前）
                    expected = ['-Dsun.stdout.encoding=UTF-8', '-Dstdout.encoding=UTF-8'] if (self.IS_SH and WINDOWS) else []
                    self.assertEqual([a for a in args if a.startswith(('-Dsun.stdout.encoding=', '-Dstdout.encoding='))], expected)
            # 前の版で生成した JMX（実行中の状況表示が無い）: 実行計画にその旨を表示する（エラーにはしない）。実行結果に出来事の一覧は出さない
            jmx = out / (self.STEM + '.jmx')
            jmx.write_bytes(jmx.read_bytes().replace(b'MONITOR_SEC', b'OLD_MON'))
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', env={'FAKE_NOMON': '1'})
            self.assertEqual(rc, 0, text)
            self.assertIn('実行中の表示      : JMeter の summary の行（30 秒ごとの全体の集計）だけです（この JMX は前の版の jmeter_api_tool で生成したため、', text)
            self.assertNotIn('--- 立ち上がり・定常状態', text)

    # ---- perf_manual 構成（定常稼働への移行を人が判断する）の実行スクリプト
    def run_manual(self, out, home, *args, stdin=None, env=None):
        """perf_manual の実行スクリプト（run_JMX名）を実行する（out は generate_stb4_manual の出力先）。"""
        return self.run_script(out, home, *args, stdin=stdin, env=env)

    def check_manual_plan(self):
        # 実行計画: 定常稼働への移行（指示を待つ上限）・立ち上がりの判定の条件・所要時間（指示の時刻 S ＋ 定常。最短と最長）・定常の時刻（S からの経過）。
        # 入力値の誤り（STARTUP_WAIT_SEC・READY_COUNT・READY_ERROR_PCT・MONITOR_SEC=0）は JMeter を起動する前に止める。perf 構成の JMX は開始しない
        with workdir() as td:
            out, home = generate_stb4_manual(td), make_jmeter(td)
            rc, text = self.run_manual(out, home, 'p1', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertLine('定常稼働への移行  : 人が判断します（perf_manual）。Ramp-Up の後は 1 段目の負荷のまま、定常稼働の指示（steady）を最大 3600 秒'
                            '（STARTUP_WAIT_SEC=3600 [env]）待ち、指示の時刻 S からステージ1 の評価区間（EVAL）3600 秒', text)
            self.assertLine('立ち上がりの判定  : 30 秒ごと（MONITOR_SEC）に、全スレッドの起動・送信量（目標の ±5%）・エラー率（1% 以下）を確かめ、'
                            '3 回（READY_COUNT）続けて満たすと ◎ を表示します（移行の判断は人が行います）', text)
            self.assertLine('所要時間（計画）  : 定常稼働の指示の時刻 S ＋ 3600 秒 (1:00:00)。最短 4200 秒 (1:10:00。Ramp-Up の終わりに指示した場合) ～ '
                            '最長 7800 秒 (2:10:00。指示を待つ上限の直前に指示した場合)  ※ このあとに HTML レポートの作成時間（数十秒～数分）が加わります', text)
            self.assertIn('  ステージ1  倍率 1.000（背景 1.000）  定常 S+0:00:00～S+1:00:00  合計   132.1022件/s', text)
            self.assertIn('終了見込み        : 定常稼働の指示の 1:00:00 後（いま開始し、Ramp-Up の終わり ', text)
            self.assertIn('定常稼働の指示    : 立ち上がりを確認して OK なら、', text)
            self.assertNotIn('[警告]', text)
            # P3: 2 段目以降は段階間 Ramp-Up の後の安定待ち（SETTLE_SEC）。所要時間 = S ＋ 1800 × 3 ＋ 300 × 2
            rc, text = self.run_manual(out, home, 'p3', '-JSTARTUP_WAIT_SEC=600', '-JREADY_COUNT=5', '-JREADY_ERROR_PCT=0.5', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('最大 600 秒（STARTUP_WAIT_SEC=600 [-J]）待ち、指示の時刻 S からステージ1 の評価区間（EVAL）1800 秒。安定待ち 300 秒は 2 段目以降（段階間 Ramp-Up の後）だけ', text)
            self.assertIn('エラー率（0.5% 以下）を確かめ、5 回（READY_COUNT）続けて満たすと ◎', text)
            self.assertIn('所要時間（計画）  : 定常稼働の指示の時刻 S ＋ 6000 秒 (1:40:00)。最短 6600 秒 (1:50:00。', text)
            self.assertIn('  ステージ3  倍率 1.500（背景 1.500）  定常 S+1:10:00～S+1:40:00', text)
            for args, message in ((['-JSTARTUP_WAIT_SEC=0'], '[入力エラー] STARTUP_WAIT_SEC=0 は1以上を指定してください（Ramp-Up の後、定常稼働の指示を待つ上限の秒数）'),
                                  (['-JREADY_COUNT=x'], '[入力エラー] READY_COUNT=x は数値ではありません'),
                                  (['-JREADY_ERROR_PCT=101'], '[入力エラー] READY_ERROR_PCT=101 は0～100を指定してください（立ち上がりの判定のエラー率の上限 %）'),
                                  (['-JMONITOR_SEC=0'], '[入力エラー] MONITOR_SEC=0 は1以上を指定してください（perf_manual では、この間隔で API 別の Active スレッド数の推移と立ち上がりの判定を表示します）')):
                with self.subTest(args=args):
                    rc, text = self.run_manual(out, home, 'p1', *(args + ['--yes']))
                    self.assertEqual(rc, 1, text)
                    self.assertLine(message, text)
                    self.assertIn('[ERROR] 入力値に誤りがあるため開始しません', text)
            # perf 構成の JMX（定常稼働の指示を待つ処理が無い）は開始しない
            perf = generate_stb4(td, 'perf')
            (out / (self.STEM + '.jmx')).write_bytes((perf / (self.STEM + '.jmx')).read_bytes())
            rc, text = self.run_manual(out, home, 'p1', '--yes')
            self.assertEqual(rc, 1, text)
            self.assertIn('[エラー] この JMX は perf_manual 構成ではありません', text)
            self.assertIn('[ERROR] この JMX は perf_manual 構成ではないため開始しません', text)
            self.assertEqual(self.results(out), [])

    def check_manual_gate_commands(self):
        # steady / status / stop: results/ の実行中の試験（状況の更新が 30 秒以内）の状況を表示し、y で指示のファイルを作り、JMX の受け付けを待つ
        with workdir() as td:
            out, home = generate_stb4_manual(td), make_jmeter(td)
            run_id = 'P1_20260101_100000'
            res = out / 'results' / run_id
            flag = res / ('steady_%s.flag' % run_id)
            # 実行中の試験が無い
            rc, text = self.run_manual(out, home, 'steady', '-y')
            self.assertEqual(rc, 1, text)
            self.assertIn('[ERROR] 実行中の試験（perf_manual）が見つかりません', text)
            # status: 状況を表示するだけ
            gate_status(res, run_id, 'STARTUP')
            rc, text = self.run_manual(out, home, 'status')
            self.assertEqual(rc, 0, text)
            self.assertIn('==================== 実行中の試験の状況（perf_manual） ====================', text)
            self.assertIn('RUN_ID            : %s（結果フォルダ: ' % run_id, text)
            self.assertLine('状態              : 立ち上げ中（定常稼働の指示を待っています）', text)
            self.assertLine('立ち上がりの判定  : 条件を続けて満たした回数 1 / 3', text)
            self.assertIn('[監視] 10:05:02  経過 0:05:00  ステージ1 SETTLE: 立ち上げ: 定常稼働の指示を待っています（テスト）', text)
            self.assertFalse(list(res.glob('*.flag')))
            # steady: 確認で n → 指示しない（終了コード 2）。条件を満たしていないことを [注意] で知らせる
            rc, text = self.run_manual(out, home, 'steady', stdin='n\n')
            self.assertEqual(rc, 2, text)
            self.assertIn('[注意] 立ち上がりの条件をまだ満たしていません（続けて満たした回数 1 / 3）', text)
            self.assertIn('中止しました（指示は出していません）', text)
            self.assertFalse(flag.exists())
            # steady -y: 指示のファイルを作り、JMX（の代わり）が受け付けたことを表示する
            def ack():
                # JMX の C01 の代わり: 指示のファイルができたら、状態を STEADY にする（実行スクリプトが読み取り中で書けない場合は書き直す）
                for _ in range(200):
                    if flag.exists():
                        try:
                            gate_status(res, run_id, 'STEADY', ready='3/3', steady='2026/01/01 10:06:00', end='2026/01/01 11:06:00')
                            return
                        except OSError:
                            pass
                    time.sleep(0.1)
            gate_status(res, run_id, 'STARTUP', ready='3/3')
            th = threading.Thread(target=ack)
            th.start()
            rc, text = self.run_manual(out, home, 'steady', '-y', env={'PERF_ACK_SEC': '20'})
            th.join()
            self.assertEqual(rc, 0, text)
            self.assertNotIn('[注意] 立ち上がりの条件', text)
            self.assertIn('指示のファイルを作成しました: ', text)
            self.assertIn('定常稼働の指示が受け付けられました: 評価区間の開始 2026/01/01 10:06:00 ／ 試験の終了予定 2026/01/01 11:06:00', text)
            body = flag.read_text(encoding='utf-8').split('\n')
            self.assertEqual(body[0], 'steady')
            self.assertTrue(body[1].startswith('REQUESTED_AT=') and body[2].startswith('USER=') and body[3].startswith('HOST='), body)
            # 既に定常稼働: 指示は不要（終了コード 0）
            rc, text = self.run_manual(out, home, 'steady', '-y')
            self.assertEqual(rc, 0, text)
            self.assertIn('既に定常稼働に移行しています（評価区間の開始 2026/01/01 10:06:00・終了予定 2026/01/01 11:06:00）。', text)
            # stop: 受け付けを確認できない場合は [警告]（終了コード 1。指示のファイルは残す）
            gate_status(res, run_id, 'STARTUP')
            rc, text = self.run_manual(out, home, 'stop', '-y', env={'PERF_ACK_SEC': '1'})
            self.assertEqual(rc, 1, text)
            self.assertIn('[警告] 1 秒以内に JMeter の受け付けを確認できませんでした。', text)
            self.assertTrue((res / ('stop_%s.flag' % run_id)).exists())
            # 実行中の試験が 2 件: RUN_ID を指定する
            other = 'P1_20260101_110000'
            gate_status(out / 'results' / other, other, 'STARTUP')
            rc, text = self.run_manual(out, home, 'status')
            self.assertEqual(rc, 1, text)
            self.assertIn('[ERROR] 実行中の試験が 2 件あります。RUN_ID を指定してください', text)
            rc, text = self.run_manual(out, home, 'status', other)
            self.assertEqual(rc, 0, text)
            self.assertIn('RUN_ID            : %s（' % other, text)
            # 更新が古い（30 秒より前）状況は、実行中の試験とみなさない
            gate_status(res, run_id, 'STARTUP', age=120)
            gate_status(out / 'results' / other, other, 'STARTUP', age=60)
            rc, text = self.run_manual(out, home, 'steady', '-y')
            self.assertEqual(rc, 1, text)
            self.assertIn('[ERROR] 実行中の試験（perf_manual）が見つかりません', text)
            self.assertIn('  最後に更新された試験: RUN_ID=%s' % other, text)
            # 指示に使えない引数
            rc, text = self.run_manual(out, home, 'steady', 'A', 'B')
            self.assertEqual(rc, 1, text)
            self.assertIn('[ERROR] steady に指定できるのは RUN_ID（省略可）と -y / --yes だけです: A B', text)

    def check_manual_run_result(self):
        # 実行結果: 定常稼働への移行（指示を受け付けた時刻・評価区間・終了予定、または移行しなかった理由）と、立ち上がり・定常稼働の出来事
        with workdir() as td:
            out, home = generate_stb4_manual(td), make_jmeter(td)
            rc, text = self.run_manual(out, home, 'p0', '-y', '--no-zip', env={'FAKE_GATE': 'steady'})
            self.assertEqual(rc, 0, text)
            self.assertIn('この内容で性能試験（立ち上げ）を開始しますか？', self.run_manual(out, home, 'p0', stdin='n\n')[1])
            self.assertIn('定常稼働の指示    : [監視] の表示で立ち上がりを確認して OK なら、別の', text)
            self.assertIn('※ 計画 540 秒 (0:09:00。T0 ～ 定常稼働の指示の後の終了予定)', text)
            self.assertLine('定常稼働への移行  : 指示を受け付けた時刻 2026/01/01 10:05:00 ／ 評価区間の開始 2026/01/01 10:05:00 ／ 終了予定 2026/01/01 10:09:00', text)
            self.assertLine('--- 立ち上がり・定常稼働（jmeter.log の [監視] の出来事。● = 全スレッドが起動（Ramp-Up 完了） ／ ◎ = 立ち上がりの条件を満たした ／ '
                            '★ = 定常稼働・定常状態に移行 ／ ◆ = 評価区間の開始 ／ ■ = 試験の終わり） ---', text)
            rc, text = self.run_manual(out, home, 'p0', '-y', '--no-zip', env={'FAKE_GATE': 'timeout'})
            self.assertEqual(rc, 0, text)
            self.assertIn('※ 定常稼働の指示を受け付けていないため、計画の所要時間は決まっていません', text)
            self.assertLine('定常稼働への移行  : 移行していません（定常稼働の指示が無いまま、指示を待つ上限（STARTUP_WAIT_SEC=3600 秒。2026/01/01 11:01:00）に'
                            '達したため、試験を終了します）。評価区間（EVAL）が無いため、送信量の判定はありません', text)
            rc, text = self.run_manual(out, home, 'p0', '-y', '--no-zip')
            self.assertEqual(rc, 0, text)
            self.assertIn('定常稼働への移行  : 実行状況（perf_status_P0_', text)

    def check_manual_restart_warnings_and_reload(self):
        # 予期しない終了・意図しない定常起動に対する「最初からやり直してください」警告、steady の再読込 (r) と確認後の再確認、on_sample_error 警告
        with workdir() as td:
            out, home = generate_stb4_manual(td), make_jmeter(td)
            run_id = 'P1_20260101_100000'
            res = out / 'results' / run_id
            flag = res / ('steady_%s.flag' % run_id)

            # 1) 立ち上げ待機中に終了した試験へ steady → [ERROR] + やり直し [警告]
            gate_status(res, run_id, 'STARTUP', age=60)
            rc, text = self.run_manual(out, home, 'steady', '-y')
            self.assertEqual(rc, 1, text)
            self.assertIn('[ERROR] 実行中の試験（perf_manual）が見つかりません', text)
            self.assertIn('[警告] 定常稼働の指示を待っている途中で試験が終了または停止しています', text)
            self.assertIn('最初から試験をやり直してください', text)

            # 2) 定常処理へ入った状態で終了していた試験へ steady → 定常起動・終了に関するやり直し [警告]
            gate_status(res, run_id, 'STEADY', steady='2026/01/01 10:02:00', end='2026/01/01 10:06:00', age=60)
            rc, text = self.run_manual(out, home, 'steady', '-y')
            self.assertEqual(rc, 1, text)
            self.assertIn('[警告] 定常稼働の指示を出す前に、定常処理が開始または終了している状態です', text)
            self.assertIn('最初から試験をやり直してください', text)

            # 3) 実行中だが既に STEADY / END の試験へ steady → 既存の案内 + やり直し [警告]（終了コード 0）
            gate_status(res, run_id, 'STEADY', steady='2026/01/01 10:02:00', end='2026/01/01 10:06:00', age=0)
            rc, text = self.run_manual(out, home, 'steady', '-y')
            self.assertEqual(rc, 0, text)
            self.assertIn('既に定常稼働に移行しています', text)
            self.assertIn('[警告] 定常稼働の指示を出していないのに定常処理が起動している場合は', text)
            self.assertIn('最初から試験をやり直してください', text)

            gate_status(res, run_id, 'END', reason='上限到達', age=0)
            rc, text = self.run_manual(out, home, 'steady', '-y')
            self.assertEqual(rc, 0, text)
            self.assertIn('試験は既に終了処理中です', text)
            self.assertIn('[警告] 定常稼働の指示を出す前に試験が終了処理に入っています', text)
            self.assertIn('最初から試験をやり直してください', text)

            # 4) 対話モードで r（最新表示）→ n（中止）
            gate_status(res, run_id, 'STARTUP', ready='1/3', age=0)
            rc, text = self.run_manual(out, home, 'steady', stdin='r\nn\n')
            self.assertEqual(rc, 2, text)
            self.assertEqual(text.count('==================== 実行中の試験の状況（perf_manual） ===================='), 2, text)
            self.assertFalse(flag.exists())

            # 5) 確認プロンプト待ちの間に試験が終了した場合、y を入力してもフラグを作らずやり直し [警告]（終了コード 1）
            gate_status(res, run_id, 'STARTUP', ready='3/3', age=0)
            e = dict(os.environ, JMETER_HOME=str(home))
            for k in ('PERF_YES', 'PERF_NO_STEADY_CONSOLE', 'PERF_STEADY_CONSOLE_CMD', 'PERF_FORCE_STEADY_CONSOLE'):
                e.pop(k, None)
            w = OutputWatcher(subprocess.Popen(self.command(out) + ['steady', run_id], cwd=str(out), env=e,
                                               stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT))
            # 確認の質問が出てから（実行中の試験の状況を読み取った後に）試験を止める。起動にかかる時間は環境で違う（約 2 秒のこともある）ため、
            # 決まった秒数は待たない（0.8 秒だけ待つと、状況を読み取る前に止まり「試験が見つかりません」の場合になる）
            self.assertTrue(w.wait_for(lambda t: '[y/r/N]: ' in t), w.text())
            gate_status(res, run_id, 'STARTUP', ready='3/3', age=120)
            rc, text = w.finish(b'y\n')
            self.assertEqual(rc, 1, text)
            self.assertIn('[警告] 定常稼働の指示を出す前に試験が終了または停止したため', text)
            self.assertIn('最初から試験をやり直してください', text)
            self.assertFalse(flag.exists())

            # 6) steady の指示ファイルに RUN_ID= が 5 行目へ記録される
            gate_status(res, run_id, 'STARTUP', ready='3/3', age=0)
            def ack():
                for _ in range(200):
                    if flag.exists():
                        try:
                            gate_status(res, run_id, 'STEADY', ready='3/3', steady='2026/01/01 10:06:00', end='2026/01/01 11:06:00', steady_by='FLAG')
                            return
                        except OSError:
                            pass
                    time.sleep(0.05)
            th = threading.Thread(target=ack)
            th.start()
            rc, text = self.run_manual(out, home, 'steady', run_id, '-y', env={'PERF_ACK_SEC': '15'})
            th.join()
            self.assertEqual(rc, 0, text)
            body = flag.read_text(encoding='utf-8').splitlines()
            self.assertGreaterEqual(len(body), 5, body)
            self.assertEqual(body[4], 'RUN_ID=' + run_id)

            # 7) メイン実行結果 (4) の異常終了・途中終了に対するやり直し [警告]（正常な steady では出ない）
            rc, text = self.run_manual(out, home, 'p0', '-y', '--no-zip', '--no-steady-console', env={'FAKE_GATE': 'steady'})
            self.assertEqual(rc, 0, text)
            self.assertNotIn('最初から試験をやり直してください', text)

            for mode in ('startup_unexpected', 'startup_frozen', 'steady_early', 'steady_unflagged'):
                with self.subTest(fake_gate=mode):
                    rc, text = self.run_manual(out, home, 'p0', '-y', '--no-zip', '--no-steady-console', env={'FAKE_GATE': mode})
                    self.assertEqual(rc, 0, text)
                    self.assertIn('[警告]', text)
                    self.assertIn('最初から試験をやり直してください', text)

            # 8) JMX の TG_ スレッドグループで on_sample_error が continue 以外なら実行計画で警告する
            jmx = out / (self.STEM + '.jmx')
            orig_jmx = jmx.read_text(encoding='utf-8')
            edited_jmx = orig_jmx.replace(
                'testname="TG_API01_計測_販売条件チェック[IN]" enabled="true">',
                'testname="TG_API01_計測_販売条件チェック[IN]" enabled="true">\n        <!-- edited -->', 1)
            idx_tg = edited_jmx.index('TG_API01_')
            idx_err = edited_jmx.index('<stringProp name="ThreadGroup.on_sample_error">continue</stringProp>', idx_tg)
            edited_jmx = edited_jmx[:idx_err] + '<stringProp name="ThreadGroup.on_sample_error">stoptest</stringProp>' + edited_jmx[idx_err + len('<stringProp name="ThreadGroup.on_sample_error">continue</stringProp>'):]
            jmx.write_text(edited_jmx, encoding='utf-8')
            rc, text = self.run_manual(out, home, 'p1', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('[警告] スレッドグループ TG_API01_計測_販売条件チェック[IN] のエラー時動作（on_sample_error）が continue 以外（stoptest）になっています', text)

    def check_manual_steady_console_auto_launch(self):
        # 定常稼働指示待ち（WAIT_READY=1 / PHASE=SETTLE）になったら steady 実行用の別コンソールを 1 回だけ自動起動する
        with workdir() as td:
            out, home = generate_stb4_manual(td), make_jmeter(td)

            # 1) 実行計画の表示（既定 = 自動起動あり / --no-steady-console・環境変数 = 自動起動なし）
            rc, text = self.run_manual(out, home, 'p1', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('steady 用コンソール: 定常稼働の指示待ちになった時点で、実行コマンド付きの別コンソールを自動で起動します', text)
            for extra_args, extra_env in ((['--no-steady-console'], {}), ([], {'PERF_NO_STEADY_CONSOLE': '1'})):
                rc, text = self.run_manual(out, home, 'p1', '--plan', *extra_args, env=extra_env)
                self.assertEqual(rc, 0, text)
                self.assertIn('steady 用コンソール: 自動起動しません', text)

            # 2) Ramp-Up 中（WAIT_READY=0）は起動せず、指示待ち（WAIT_READY=1）へ移行した時点で 1 回だけ起動する
            rec_file = td / 'console_launches.jsonl'
            recorder = td / 'record_console.py'
            recorder.write_text(
                'import json, os, sys, time\n'
                'with open(sys.argv[1], "a", encoding="utf-8") as f:\n'
                '    f.write(json.dumps({"ts": time.time(), "run_id": os.environ.get("PERF_STEADY_RUN_ID", ""), '
                '"cmd": os.environ.get("PERF_STEADY_COMMAND", ""), "wd": os.environ.get("PERF_STEADY_WORKDIR", "")}) + "\\n")\n',
                encoding='utf-8')
            hook_cmd = '"%s" "%s" "%s"' % (Path(sys.executable).as_posix() if self.IS_SH else sys.executable,
                                           recorder.as_posix() if self.IS_SH else str(recorder),
                                           rec_file.as_posix() if self.IS_SH else str(rec_file))
            prev = set(self.results(out))
            rc, text = self.run_manual(out, home, 'p0', '-y', '--no-zip',
                                       env={'FAKE_GATE': 'wait_ready_flow', 'PERF_STEADY_CONSOLE_CMD': hook_cmd})
            self.assertEqual(rc, 0, text)
            run_id = (set(self.results(out)) - prev).pop()
            self.assertTrue(rec_file.is_file(), text)
            records = [json.loads(ln) for ln in rec_file.read_text(encoding='utf-8').splitlines() if ln.strip()]
            self.assertEqual(len(records), 1, records)
            self.assertEqual(records[0]['run_id'], run_id)
            self.assertIn('steady ' + run_id, records[0]['cmd'])
            ready_ts = float((out / 'results' / run_id / 'wait_ready_ts.txt').read_text(encoding='utf-8').strip())
            self.assertGreaterEqual(records[0]['ts'], ready_ts - 0.05, 'Ramp-Up 中に起動してはいけません')
            self.assertIn('[自動起動] 定常稼働の指示待ちになったため、steady 実行用の別コンソールを起動しました', text)

            # 3) Ramp-Up のまま終了（WAIT_READY=1 にならない）場合は起動しない
            rec_file.unlink()
            rc, text = self.run_manual(out, home, 'p0', '-y', '--no-zip',
                                       env={'FAKE_GATE': 'ramp_only', 'PERF_STEADY_CONSOLE_CMD': hook_cmd})
            self.assertEqual(rc, 0, text)
            self.assertFalse(rec_file.exists(), 'Ramp-Up 中のみで終わったのに起動されました')

            # 4) --no-steady-console / PERF_NO_STEADY_CONSOLE=1 では起動せず、JMeter にもオプションを渡さない
            for extra_args, extra_env in ((['--no-steady-console'], {}), ([], {'PERF_NO_STEADY_CONSOLE': '1'})):
                prev = set(self.results(out))
                e2 = {'FAKE_GATE': 'wait_ready_flow', 'PERF_STEADY_CONSOLE_CMD': hook_cmd}
                e2.update(extra_env)
                rc, text = self.run_manual(out, home, 'p0', '-y', '--no-zip', *extra_args, env=e2)
                self.assertEqual(rc, 0, text)
                self.assertFalse(rec_file.exists())
                rid2 = (set(self.results(out)) - prev).pop()
                j_args = (out / 'results' / rid2 / 'args.txt').read_text(encoding='utf-8').splitlines()
                self.assertNotIn('--no-steady-console', j_args)

            # 5) --auto-console バナー表示と、PERF_YES=1 継承時でも自動移行せず必ず確認を求めること
            rid3 = 'P1_20260101_120000'
            res3 = out / 'results' / rid3
            gate_status(res3, rid3, 'STARTUP', ready='3/3', age=0)
            rc, text = self.run_manual(out, home, 'steady', rid3, '--auto-console', stdin='n\n', env={'PERF_YES': '1'})
            self.assertEqual(rc, 2, text)
            self.assertIn('[定常稼働の指示用コンソール（自動起動）]', text)
            self.assertIn('RUN_ID       : ' + rid3, text)
            self.assertIn('実行コマンド : ', text)
            self.assertIn('steady ' + rid3, text)
            self.assertIn('> ', text)
            self.assertFalse((res3 / ('steady_%s.flag' % rid3)).exists(), '自動起動コンソールは PERF_YES=1 でも自動移行してはいけません')

    def _norm_path_for_compare(self, p):
        s = os.path.normpath(str(p)).replace('\\', '/')
        if WINDOWS and len(s) >= 2 and s[1] == ':' and s[0].isalpha():
            return s[0].lower() + s[1:]
        return s

    def _split_env_path(self, raw_path):
        items = []
        for entry in (raw_path or '').split(os.pathsep):
            if WINDOWS and BASH and entry.startswith('/') and len(entry) >= 3 and entry[1].isalpha() and entry[2] == '/':
                entry = entry[1] + ':' + entry[2:]
            items.append(self._norm_path_for_compare(entry))
        return items

    def check_env_properties_applied_and_java_home_fallback(self):
        # props/*_env.properties の JMETER_HOME / JAVA_HOME / ENV_PATH / HEAP を起動時に適用し、JAVA_HOME 未設定時は既存環境を利用する
        with workdir() as td:
            home_env = make_jmeter(td / 'env_jm')
            home_cfg = make_jmeter(td / 'cfg_jm')
            java_env = td / 'jdk_env'
            java_cfg = td / 'jdk cfg (x86)'
            for jdir in (java_env, java_cfg):
                (jdir / 'bin').mkdir(parents=True)
                for exe in ('java', 'java.exe'):
                    (jdir / 'bin' / exe).write_text('stub', encoding='ascii')
            extra_a = td / 'tools dir' / 'bin a'
            extra_b = td / 'tools_b'
            extra_a.mkdir(parents=True)
            extra_b.mkdir(parents=True)

            write_csv(td / 'perf.csv', [['No', 'API名', 'URL', 'メソッド', '負荷区分', '送信量(件/時)'],
                                        ['1', 'api1', 'https://x.test/a', 'GET', '計測', '3600']])
            write_csv(td / 'perf_settings.csv', [
                ['設定キー', '設定値'],
                ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                ['jmeter_home', str(home_cfg)],
                ['java_home', str(java_cfg)],
                ['path', str(extra_a) + ';' + str(extra_b)],
                ['heap', '2g'],
            ])
            out = td / 'out'
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'perf.csv'), 'out': str(out)}), 0)
            self.STEM = 'api_test'
            try:
                # 1. 設定ファイル由来の JMETER_HOME / JAVA_HOME / ENV_PATH / HEAP が既存環境変数に優先して適用される
                prev = set(self.results(out))
                rc, text = self.run_script(out, home_env, 'p0', '-y', '--no-zip',
                                           env={'JAVA_HOME': str(java_env), 'HEAP': '-Xms512m -Xmx512m', 'PERF_RECORD_ENV': '1'})
                self.assertEqual(rc, 0, text)
                run_id = (set(self.results(out)) - prev).pop()
                recorded = json.loads((out / 'results' / run_id / 'env.json').read_text(encoding='utf-8'))
                self.assertEqual(self._norm_path_for_compare(recorded['JMETER_HOME']), self._norm_path_for_compare(home_cfg))
                self.assertEqual(self._norm_path_for_compare(recorded['JAVA_HOME']), self._norm_path_for_compare(java_cfg))
                self.assertEqual(recorded['HEAP'], '-Xms2g -Xmx2g -XX:MaxMetaspaceSize=256m')
                self.assertIn('HEAP: -Xms2g -Xmx2g -XX:MaxMetaspaceSize=256m', text)
                path_items = self._split_env_path(recorded['PATH'])
                idx_jh = path_items.index(self._norm_path_for_compare(java_cfg / 'bin'))
                idx_a = path_items.index(self._norm_path_for_compare(extra_a))
                idx_b = path_items.index(self._norm_path_for_compare(extra_b))
                self.assertLess(idx_a, idx_b)
                self.assertLess(idx_jh, path_items.index(self._norm_path_for_compare(extra_b)) + 10)

                # 2. JAVA_HOME が未設定（# コメント / 空欄）なら既存環境の JAVA_HOME を保持し、完全な HEAP JVM 引数もそのまま適用される
                env_prop = out / 'props' / 'api_test_env.properties'
                prop_text = env_prop.read_text(encoding='utf-8')
                prop_text = re.sub(r'(?m)^JAVA_HOME=.*$', '#JAVA_HOME=', prop_text)
                prop_text = re.sub(r'(?m)^HEAP=.*$', 'HEAP=-Xms3g -Xmx3g -XX:MaxMetaspaceSize=512m', prop_text)
                env_prop.write_text(prop_text, encoding='utf-8')
                prev = set(self.results(out))
                rc, text = self.run_script(out, home_env, 'p0', '-y', '--no-zip',
                                           env={'JAVA_HOME': str(java_env), 'PERF_RECORD_ENV': '1'})
                self.assertEqual(rc, 0, text)
                run_id = (set(self.results(out)) - prev).pop()
                recorded2 = json.loads((out / 'results' / run_id / 'env.json').read_text(encoding='utf-8'))
                self.assertEqual(self._norm_path_for_compare(recorded2['JAVA_HOME']), self._norm_path_for_compare(java_env))
                self.assertEqual(recorded2['HEAP'], '-Xms3g -Xmx3g -XX:MaxMetaspaceSize=512m')
                self.assertIn('HEAP: -Xms3g -Xmx3g -XX:MaxMetaspaceSize=512m', text)
            finally:
                del self.STEM

    def check_pattern_header_files(self):
        # 入力パターンのヘッダデータファイル（APIxx_HEADER_FILE_n）も、開始前にテストデータがあるかを確かめる（比率 0.0 のパターンは除く）
        from test_api_data import PATTERN_HEADERS, fixture
        with workdir() as td:
            home = make_jmeter(td)
            fixture(td, 'perf', patterns=PATTERN_HEADERS + [['2', '0.0', 'data/zero.csv', 'data/zero_actors.csv']],
                    headers=[['1', 'User-ID', ''], ['2', 'X-Actor', 'data/API02_headers.csv']])
            out = td / 'out'
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'api.csv'), 'out': str(out)}), 0)
            self.STEM = 'api_test'
            try:
                rc, text = self.run_script(out, home, 'p1', '--plan')
                self.assertEqual(rc, 0, text)
                self.assertNotIn('テストデータがありません', text)
                for name in ('two_users.csv', 'a_actors.csv', 'one.csv', 'zero.csv', 'zero_actors.csv'):
                    (out / 'data' / name).unlink()
                rc, text = self.run_script(out, home, 'p1', '--plan')
                self.assertEqual(rc, 0, text)
                missing = sorted(re.findall(r'\[警告\] テストデータがありません: .*?（(API\w+)）', text))
                self.assertEqual(missing, ['API01_DATA_FILE_1', 'API01_HEADER_FILE_2', 'API02_HEADER_FILE_1'], text)
            finally:
                del self.STEM

    def check_header_data_dir_switches_header_csv_folder(self):
        # -JHEADER_DATA_DIR は、可変ヘッダ CSV のファイル名を残してフォルダだけを一斉に切り替える。
        # ボディ CSV と、ボディと同じ CSV に入れたヘッダは切り替えない。
        from test_api_data import PATTERN_HEADERS, fixture
        with workdir() as td:
            home = make_jmeter(td)
            fixture(td, 'perf', patterns=PATTERN_HEADERS,
                    headers=[['1', 'User-ID', ''], ['2', 'X-Actor', 'data/API02_headers.csv']])
            out = td / 'out'
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'api.csv'), 'out': str(out)}), 0)
            self.STEM = 'api_test'
            try:
                alt = out / 'data' / 'alt'
                alt.mkdir()
                for name in ('two_users.csv', 'a_actors.csv', 'API02_headers.csv'):
                    (out / 'data' / name).rename(alt / name)
                rc, text = self.run_script(out, home, 'p1', '--plan', '-JHEADER_DATA_DIR=data/alt/')
                self.assertEqual(rc, 0, text)
                self.assertIn('可変ヘッダのフォルダ: data/alt/', text)
                self.assertNotIn('テストデータがありません', text)
                self.assertIn('User-ID: first（data/alt/two_users.csv）', text)
                self.assertIn('（列なし X-Actor=second: data/alt/API02_headers.csv） / （列なし X-Actor=second: data/alt/a_actors.csv）', text)
                # スラッシュだけのフォルダは、末尾の / を除くと空になる。JMeter と同じく切り替えない。
                rc, text = self.run_script(out, home, 'p1', '--plan', '-JHEADER_DATA_DIR=/')
                self.assertEqual(rc, 0, text)
                slash = text.replace('\\', '/')
                self.assertNotIn('//two_users.csv', slash)
                self.assertIn('User-ID: （ファイルがありません: data/two_users.csv）', slash)
                rc, text = self.run_script(out, home, 'p1', '--plan', '-JHEADER_DATA_DIR=///')
                self.assertEqual(rc, 0, text)
                self.assertIn('User-ID: （ファイルがありません: data/two_users.csv）', text.replace('\\', '/'))
                rc, text = self.run_script(out, home, 'p1', '--plan', '-JHEADER_DATA_DIR=data\\missing')
                self.assertEqual(rc, 0, text)
                self.assertIn('可変ヘッダのフォルダ: data\\missing', text)
                missing = sorted(re.findall(r'\[警告\] テストデータがありません: .*?（(API\w+)）', text))
                self.assertEqual(missing, ['API01_HEADER_FILE_2', 'API02_HEADER_FILE', 'API02_HEADER_FILE_1'], text)
                self.assertIn('data/missing/two_users.csv', text.replace('\\', '/'))
                self.assertIn('User-ID: （ファイルがありません: data/missing/two_users.csv）', text.replace('\\', '/'))
                self.assertNotIn('data/missing/one.csv', text.replace('\\', '/'))
                (out / 'data' / 'one.csv').unlink()
                rc, text = self.run_script(out, home, 'p1', '--plan', '-JHEADER_DATA_DIR=data/alt')
                self.assertEqual(rc, 0, text)
                missing = sorted(re.findall(r'\[警告\] テストデータがありません: .*?（(API\w+)）', text))
                self.assertEqual(missing, ['API01_DATA_FILE_1'], text)
            finally:
                del self.STEM

    def check_env_properties_errors(self):
        # props/*_env.properties に存在しない JAVA_HOME や不正な HEAP がある場合、JMeter 起動前にエラー終了する
        with workdir() as td:
            home = make_jmeter(td)
            write_csv(td / 'perf.csv', [['No', 'API名', 'URL', 'メソッド', '負荷区分', '送信量(件/時)'],
                                        ['1', 'api1', 'https://x.test/a', 'GET', '計測', '3600']])
            write_csv(td / 'perf_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF']])
            out = td / 'out'
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'perf.csv'), 'out': str(out)}), 0)
            env_prop = out / 'props' / 'api_test_env.properties'
            base_prop = env_prop.read_text(encoding='utf-8')
            self.STEM = 'api_test'
            try:
                env_prop.write_text(base_prop + '\nJAVA_HOME=' + core.prop_esc(str(td / 'missing_jdk')) + '\n', encoding='utf-8')
                rc, text = self.run_script(out, home, 'p0', '--plan')
                self.assertNotEqual(rc, 0, text)
                self.assertIn('JAVA_HOME に java が見つかりません', text)
                self.assertEqual(self.results(out), [])

                for bad_heap in ('invalid_heap', '-'):
                    env_prop.write_text(base_prop + '\nHEAP=' + bad_heap + '\n', encoding='utf-8')
                    rc, text = self.run_script(out, home, 'p0', '--plan')
                    self.assertNotEqual(rc, 0, text)
                    self.assertIn('HEAP の形式が不正です', text)
                    self.assertEqual(self.results(out), [])

                env_prop.write_text(base_prop, encoding='utf-8')
                rc, text = self.run_script(out, home, 'p0', '--plan', env={'HEAP': '-'})
                self.assertNotEqual(rc, 0, text)
                self.assertIn('HEAP の形式が不正です', text)
                self.assertEqual(self.results(out), [])
            finally:
                del self.STEM

    # ---- 開始前のウォームアップ（props/ の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE。設定 warmup_target_file / warmup_request_file）
    def warmup_script(self):
        """実行スクリプトが使うウォームアップのスクリプトと、表示の区切り（Linux の .sh = warmup.sh、Git Bash の .sh・.ps1 = warmup.ps1）。"""
        return ('warmup.sh' if self.IS_SH and not WINDOWS else 'warmup.ps1'), ('/' if self.IS_SH else '\\')

    def check_warmup(self):
        with warmup_server() as server, workdir() as td:
            home, port = make_jmeter(td), server.server_address[1]
            out = generate_warmup(td, port, target='warmup/api_test_targets.txt', request='warmup/requests.txt')
            (out / 'warmup' / 'requests.txt').write_text('GET http://127.0.0.1:%d/ok\n' % port, encoding='utf-8')
            script, sep = self.warmup_script()
            self.STEM = 'api_test'
            try:
                # 実行計画: 実行することと使うファイル（--plan ではウォームアップも JMeter も実行しない）
                rc, text = self.run_warmup(out, home, 'p0', '--plan')
                self.assertEqual(rc, 0, text)
                self.assertLine('ウォームアップ    : 実行します（開始の確認の後、JMeter を起動する前に warmup%s%s を実行し、RESULT: OK の場合だけ'
                                '性能試験を開始します。実行しない場合は --no-warmup を付けて実行）' % (sep, script), text)
                self.assertLine('  対象の一覧      : warmup/api_test_targets.txt（WARMUP_TARGET_FILE。接続先の名前解決・TCP 接続を、成功するまで繰り返して確認）', text)
                self.assertLine('  リクエスト      : warmup/requests.txt（WARMUP_REQUEST_FILE。HTTP リクエストを 1 回ずつ送り、ステータス 200 を確認）', text)
                self.assertNotIn('JMeter warm-up', text)
                self.assertEqual((server.paths, self.results(out)), ([], []))
                # 確認で n: ウォームアップも実行しない
                rc, text = self.run_warmup(out, home, 'p0', stdin='n\n')
                self.assertEqual(rc, 2, text)
                self.assertNotIn('JMeter warm-up', text)
                self.assertEqual((server.paths, self.results(out)), ([], []))
                # 実行: 開始の確認（y）の後、JMeter の前にウォームアップ（対象の一覧の 127.0.0.1:port と、HTTP チェックの /ok）→ RESULT: OK → JMeter
                rc, text = self.run_warmup(out, home, 'p0', '--no-zip', stdin='y\n')
                self.assertEqual(rc, 0, text)
                self.assertIn('127.0.0.1:%d' % port, text)
                self.assertIn('=== RESULT: OK - all 1 target(s) are ready, all 1 HTTP request(s) returned 200. You can start JMeter. ===', text)
                self.assertEqual(server.paths, [('GET', '/ok')])            # JMeter（の代役）は送らない。送ったのはウォームアップだけ
                self.assertLess(text.index('開始しますか'), text.index('JMeter warm-up'))
                self.assertLess(text.index('RESULT: OK - all'), text.index('開始: '))
                self.assertRegex(text, r'ウォームアップ    : 開始 \d{4}-\d\d-\d\d \d\d:\d\d:\d\d  .*warmup.%s' % re.escape(script))
                self.assertRegex(text, r'ウォームアップ    : RESULT: OK（所要 \d+ 秒）。性能試験を開始します')
                self.assertRegex(text, r'ウォームアップ    : RESULT: OK（JMeter の前に実行。所要 \d+ 秒）')     # 実行結果
                (run_id,) = self.results(out)
                folder = out / 'results' / run_id
                self.assertTrue((folder / 'args.txt').is_file())
                summary = (folder / ('run_summary_%s.txt' % run_id)).read_text(encoding='utf-8-sig')
                self.assertRegex(summary, r'ウォームアップ    : RESULT: OK（所要 \d+ 秒）。性能試験を開始します')
                self.assertLess(summary.index('ウォームアップ    : RESULT: OK（所要'), summary.index('開始: '))
                # --no-warmup / PERF_NO_WARMUP=1: 設定していても実行しない
                for args, extra in ((['--no-warmup'], {}), ([], {'PERF_NO_WARMUP': '1'})):
                    with self.subTest(args=args, env=extra):
                        del server.paths[:]
                        rc, text = self.run_warmup(out, home, 'p0', '-y', '--no-zip', *args, env=extra)
                        self.assertEqual(rc, 0, text)
                        self.assertLine('ウォームアップ    : 実行しません（--no-warmup のため。props%sapi_test_env.properties の設定: '
                                        'WARMUP_TARGET_FILE=warmup/api_test_targets.txt ／ WARMUP_REQUEST_FILE=warmup/requests.txt）' % sep, text)
                        self.assertLine('ウォームアップ    : 実行していません（--no-warmup）', text)
                        self.assertNotIn('JMeter warm-up', text)
                        self.assertEqual(server.paths, [])
                self.assertEqual(len(self.results(out)), 3)
                # 失敗（RESULT: NG・終了コード 1）: JMeter を起動しない（結果フォルダも作らない）。実行スクリプトの終了コードは 1
                (out / 'warmup' / 'requests.txt').write_text('GET http://127.0.0.1:%d/ng\n' % port, encoding='utf-8')
                del server.paths[:]
                rc, text = self.run_warmup(out, home, 'p0', '-y', '--no-zip')
                self.assertEqual(rc, 1, text)
                self.assertIn('RESULT: NG - 1 of 1 HTTP request(s) failed', text)
                self.assertRegex(text, r'ウォームアップ    : 失敗（RESULT: NG。確認に失敗した対象・リクエストがあります。終了コード 1・所要 \d+ 秒）')
                self.assertIn('[ERROR] ウォームアップが成功しなかったため、性能試験を開始しません（JMeter は起動していません）。', text)
                self.assertEqual(server.paths, [('GET', '/ng')])
                self.assertEqual(len(self.results(out)), 3)
                # 指定の誤り（リクエストファイルの書式。ウォームアップの終了コード 2）: 何も送らずに止める
                (out / 'warmup' / 'requests.txt').write_text('PUT http://127.0.0.1:%d/ok\n' % port, encoding='utf-8')
                del server.paths[:]
                rc, text = self.run_warmup(out, home, 'p0', '-y', '--no-zip')
                self.assertEqual(rc, 1, text)
                self.assertIn("unsupported method 'PUT'", text)
                self.assertRegex(text, r'ウォームアップ    : 失敗（終了コード 2。引数・対象の一覧ファイル・リクエストファイルの誤り')
                self.assertEqual((server.paths, len(self.results(out))), ([], 3))
                # ファイルが無い: 実行計画でエラーにして開始しない（--plan も終了コード 1）。--no-warmup なら開始できる
                (out / 'warmup' / 'requests.txt').unlink()
                rc, text = self.run_warmup(out, home, 'p0', '--plan')
                self.assertEqual(rc, 1, text)
                missing = [x.rstrip('\r') for x in text.split('\n') if x.startswith('[エラー] ウォームアップのリクエストファイルがありません: ')]
                self.assertEqual(len(missing), 1, text)
                self.assertTrue(missing[0].replace('\\', '/').endswith('/warmup/requests.txt（WARMUP_REQUEST_FILE）'), missing)
                self.assertIn('[ERROR] ウォームアップを実行できないため開始しません', text)
                rc, text = self.run_warmup(out, home, 'p0', '-y', '--no-zip')
                self.assertEqual((rc, len(self.results(out))), (1, 3), text)
                rc, text = self.run_warmup(out, home, 'p0', '--plan', '--no-warmup')
                self.assertEqual(rc, 0, text)
                # リクエストファイルだけを設定（対象の一覧は # のまま）: リクエスト先のホストを確かめてから HTTP チェック
                env_prop = out / 'props' / 'api_test_env.properties'
                base = env_prop.read_text(encoding='utf-8')
                env_prop.write_text(base.replace('\nWARMUP_TARGET_FILE=', '\n#WARMUP_TARGET_FILE='), encoding='utf-8')
                (out / 'warmup' / 'requests.txt').write_text('GET http://127.0.0.1:%d/ok\n' % port, encoding='utf-8')
                del server.paths[:]
                rc, text = self.run_warmup(out, home, 'p0', '-y', '--no-zip')
                self.assertEqual(rc, 0, text)
                self.assertLine('  対象の一覧      : なし（WARMUP_TARGET_FILE は未設定。リクエストファイルの接続先だけを確認）', text)
                self.assertIn('RESULT: OK - all 1 target(s) are ready, all 1 HTTP request(s) returned 200', text)
                self.assertEqual(server.paths, [('GET', '/ok')])
                # 対象の一覧だけを設定: リクエストファイルは、ウォームアップのスクリプトの既定（warmup/requests.txt があれば読む）
                env_prop.write_text(base.replace('\nWARMUP_REQUEST_FILE=', '\n#WARMUP_REQUEST_FILE='), encoding='utf-8')
                rc, text = self.run_warmup(out, home, 'p0', '--plan')
                self.assertEqual(rc, 0, text)
                self.assertLine('  リクエスト      : warmup%srequests.txt（WARMUP_REQUEST_FILE は未設定のため、ウォームアップのスクリプトの既定のファイル。'
                                'HTTP リクエストを 1 回ずつ送り、ステータス 200 を確認）' % sep, text)
                (out / 'warmup' / 'requests.txt').unlink()
                del server.paths[:]
                rc, text = self.run_warmup(out, home, 'p0', '-y', '--no-zip')
                self.assertEqual(rc, 0, text)
                self.assertLine('  リクエスト      : なし（WARMUP_REQUEST_FILE は未設定。HTTP チェックはしません）', text)
                self.assertIn('=== RESULT: OK - all 1 target(s) are ready. You can start JMeter. ===', text)
                self.assertEqual(server.paths, [])
                # 両方とも未設定（# のまま）: 実行しない
                env_prop.write_text(base.replace('\nWARMUP_TARGET_FILE=', '\n#WARMUP_TARGET_FILE=')
                                    .replace('\nWARMUP_REQUEST_FILE=', '\n#WARMUP_REQUEST_FILE='), encoding='utf-8')
                rc, text = self.run_warmup(out, home, 'p0', '-y', '--no-zip')
                self.assertEqual(rc, 0, text)
                self.assertLine('ウォームアップ    : 実行しません（props%sapi_test_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE が未設定。'
                                '設定すると、開始の確認の後、JMeter の前に warmup%s のスクリプトを実行します）' % (sep, sep), text)
                self.assertNotIn('JMeter warm-up', text)
                self.assertNotIn('ウォームアップ    : 実行していません', text)
            finally:
                del self.STEM

    def check_warmup_manual(self):
        # perf_manual: 立ち上げ（p0～p3）の前にウォームアップを実行し、steady / status / stop では実行しない
        with warmup_server() as server, workdir() as td:
            home, port = make_jmeter(td), server.server_address[1]
            out = generate_warmup(td, port, structure='perf_manual', request='warmup/requests.txt')
            (out / 'warmup' / 'requests.txt').write_text('GET http://127.0.0.1:%d/ok\n' % port, encoding='utf-8')
            script, sep = self.warmup_script()
            self.STEM = 'api_test'
            try:
                rc, text = self.run_warmup(out, home, 'p1', '--plan')
                self.assertEqual(rc, 0, text)
                self.assertLine('ウォームアップ    : 実行します（開始の確認の後、JMeter を起動する前に warmup%s%s を実行し、RESULT: OK の場合だけ'
                                '性能試験を開始します。実行しない場合は --no-warmup を付けて実行）' % (sep, script), text)
                self.assertLine('  対象の一覧      : なし（WARMUP_TARGET_FILE は未設定。リクエストファイルの接続先だけを確認）', text)
                rc, text = self.run_warmup(out, home, 'p0', '-y', '--no-zip', env={'FAKE_GATE': 'steady'})
                self.assertEqual(rc, 0, text)
                self.assertIn('RESULT: OK - all 1 target(s) are ready, all 1 HTTP request(s) returned 200', text)
                self.assertRegex(text, r'ウォームアップ    : RESULT: OK（JMeter の前に実行。所要 \d+ 秒）')
                self.assertLine('定常稼働への移行  : 指示を受け付けた時刻 2026/01/01 10:05:00 ／ 評価区間の開始 2026/01/01 10:05:00 ／ 終了予定 2026/01/01 10:09:00',
                                text)
                self.assertEqual(server.paths, [('GET', '/ok')])
                for cmd in (['status'], ['steady', '-y'], ['stop', '-y']):
                    with self.subTest(cmd=cmd):
                        del server.paths[:]
                        rc, text = self.run_warmup(out, home, *cmd, env={'PERF_ACK_SEC': '1'})
                        self.assertNotIn('ウォームアップ', text)
                        self.assertNotIn('JMeter warm-up', text)
                        self.assertEqual(server.paths, [])
                # 失敗: JMeter（立ち上げ）を起動しない
                (out / 'warmup' / 'requests.txt').write_text('GET http://127.0.0.1:%d/ng\n' % port, encoding='utf-8')
                before = self.results(out)
                rc, text = self.run_warmup(out, home, 'p0', '-y', '--no-zip', env={'FAKE_GATE': 'steady'})
                self.assertEqual(rc, 1, text)
                self.assertIn('[ERROR] ウォームアップが成功しなかったため、性能試験を開始しません（JMeter は起動していません）。', text)
                self.assertEqual(self.results(out), before)
            finally:
                del self.STEM

    def check_warmup_not_configured(self):
        # 設定していない（記入例の stb4）: 実行計画に「実行しません」と表示し、env.properties には # 付きの記入例がある
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            script, sep = self.warmup_script()
            rc, text = self.run_script(out, home, 'p0', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertLine('ウォームアップ    : 実行しません（props%s%s_env.properties の WARMUP_TARGET_FILE・WARMUP_REQUEST_FILE が未設定。'
                            '設定すると、開始の確認の後、JMeter の前に warmup%s のスクリプトを実行します）' % (sep, self.STEM, sep), text)
            env = (out / 'props' / ('%s_env.properties' % self.STEM)).read_text(encoding='utf-8').split('\n')
            self.assertIn('#WARMUP_TARGET_FILE=warmup/%s_targets.txt' % self.STEM, env)
            self.assertIn('#WARMUP_REQUEST_FILE=warmup/requests.txt', env)
            # --no-warmup は、設定していない場合も受け付ける（JMeter には渡さない）
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', '--no-warmup')
            self.assertEqual(rc, 0, text)
            (run_id,) = self.results(out)
            args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')
            self.assertNotIn('--no-warmup', args)
            self.assertNotIn('ウォームアップ    : 実行していません', text)

    def check_progress_low_memory_and_completion_banner(self):
        # 低メモリ環境（例: 4GB RAM / 2.7GB 使用済み = 空き 1331MB）での HEAP 自動調整、実行中・終了処理 1/4～4/4 の進捗表示、
        # OOM 検知、正常完了時「このコンソールは閉じて大丈夫です」およびエラー終了バナーを perf / perf_manual の両方で確かめる
        with workdir() as td:
            home = make_jmeter(td)
            for label, out, extra_run in (('perf', generate_stb4(td, 'stb4_p'), {}),
                                          ('perf_manual', generate_stb4_manual(td, 'stb4_m'), {'FAKE_GATE': 'steady'})):
                with self.subTest(mode=label):
                    # 1) 4GB RAM・空き 1331MB（Windows Server 2022 2vCPU/4GB で 2.7GB 利用済みの条件）→ HEAP を自動縮小（警告なし）
                    prev = set(self.results(out))
                    rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip',
                                               env=dict(extra_run, PERF_TEST_MEM_MB='4096,1331', PERF_RECORD_ENV='1'))
                    self.assertEqual(rc, 0, text)
                    run_id = (set(self.results(out)) - prev).pop()
                    rec = json.loads((out / 'results' / run_id / 'env.json').read_text(encoding='utf-8'))
                    self.assertEqual(rec['HEAP'], '-Xms256m -Xmx896m -XX:MaxMetaspaceSize=256m')
                    self.assertIn('HEAP: -Xms256m -Xmx896m -XX:MaxMetaspaceSize=256m。空きメモリ 1331MB / 総メモリ 4096MB に合わせて自動調整', text)
                    self.assertNotIn('[警告]', text)
                    self.assertIn('[完了] すべての処理が正常に終了しました（終了コード 0）。', text)
                    self.assertIn('このコンソールは閉じて大丈夫です。', text)

                    # 2) 十分なメモリ（16GB / 空き 8GB）→ 既定の 4GB のまま（自動調整なし）
                    rc, text = self.run_script(out, home, 'p0', '--plan', env={'PERF_TEST_MEM_MB': '16384,8192'})
                    self.assertEqual(rc, 0, text)
                    self.assertIn('HEAP: -Xms4g -Xmx4g -XX:MaxMetaspaceSize=512m）', text)
                    self.assertNotIn('自動調整', text)

                    # 3) 明示的な HEAP 指定は低メモリ環境でも優先される
                    rc, text = self.run_script(out, home, 'p0', '--plan', env={'PERF_TEST_MEM_MB': '4096,1331', 'HEAP': '2g'})
                    self.assertEqual(rc, 0, text)
                    self.assertIn('HEAP: -Xms2g -Xmx2g -XX:MaxMetaspaceSize=256m）', text)
                    self.assertNotIn('自動調整', text)

                    # 4) 監視中のリフレッシュ進捗（[実行中]）と終了処理 1/4～4/4 の進捗表示＋完了バナー
                    rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip',
                                               env=dict(extra_run, FAKE_SLOW_PROGRESS='1', PERF_PROGRESS_SEC='1'))
                    self.assertEqual(rc, 0, text)
                    for marker in ('[進捗] ', '[実行中] 経過 ', '[終了処理 1/4] スレッドの停止を待っています',
                                   '[終了処理 2/4] 全スレッドが停止しました。集計 CSV を出力しています',
                                   '[終了処理 3/4] HTML レポートを作成しています',
                                   '[終了処理 4/4] HTML レポートの作成が完了しました。JMeter の終了を待っています',
                                   'JMeter が終了しました（終了コード 0',
                                   '[完了] すべての処理が正常に終了しました（終了コード 0）。',
                                   'このコンソールは閉じて大丈夫です。'):
                        self.assertIn(marker, text, (label, marker, text))

                    # 5) エラー終了・OutOfMemoryError 検知 → エラー終了バナー（「閉じて大丈夫」は出さない）
                    rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', env=dict(extra_run, FAKE_RC='3'))
                    self.assertEqual(rc, 3, text)
                    self.assertIn('[終了] 処理は終了しましたが、エラーが発生しています（終了コード 3）。', text)
                    self.assertNotIn('このコンソールは閉じて大丈夫です。', text)

                    rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', env=dict(extra_run, FAKE_OOM='1'))
                    self.assertEqual(rc, 1, text)
                    self.assertIn('[ERROR] JMeter でメモリ不足（OutOfMemoryError）が発生しました', text)

    def check_steady_summary_only(self):
        # 定常移行後の標準サマリー表示のみ（--steady-summary-only / PERF_STEADY_SUMMARY_ONLY=1 / STEADY_SUMMARY_ONLY=true）:
        # perf / perf_manual の両構成で、実行計画の表示・優先順位（-J が --steady-summary-only より優先）・入力エラー・旧 JMX エラー・
        # JMeter 引数・watch_progress の [実行中] 抑制と終了処理 1/4～4/4 の維持を確かめる
        with workdir() as td:
            home = make_jmeter(td)
            for label, out, extra_run, plan_on, plan_off in (
                ('perf', generate_stb4(td, 'sso_p'), {},
                 '定常移行後の表示  : JMeter CLI 標準の summary 表示のみ（画面描画負荷軽減のため、定常状態移行後の [監視] 拡張表示を省略します: %s）',
                 '定常移行後の表示  : JMeter の summary 表示に続けて [監視] の拡張表示を行います（既定。定常状態移行後を標準サマリーのみにする場合は --steady-summary-only または -JSTEADY_SUMMARY_ONLY=true）'),
                ('perf_manual', generate_stb4_manual(td, 'sso_m'), {'FAKE_GATE': 'steady'},
                 '定常移行後の表示  : JMeter CLI 標準の summary 表示のみ（立ち上げ中は [監視] の推移・判定を表示し、定常稼働移行後の [監視] 拡張表示を省略します: %s）',
                 '定常移行後の表示  : JMeter の summary 表示に続けて [監視] の拡張表示を行います（既定。定常稼働移行後を標準サマリーのみにする場合は --steady-summary-only または -JSTEADY_SUMMARY_ONLY=true）'),
            ):
                with self.subTest(mode=label):
                    # 1) 既定（false）: 拡張表示あり、-JSTEADY_SUMMARY_ONLY は渡さない
                    rc, text = self.run_script(out, home, 'p1', '--plan')
                    self.assertEqual(rc, 0, text)
                    self.assertLine(plan_off, text)

                    # 2) --steady-summary-only / PERF_STEADY_SUMMARY_ONLY=1 / -JSTEADY_SUMMARY_ONLY=true / env.properties
                    rc, text = self.run_script(out, home, 'p1', '--steady-summary-only', '--plan')
                    self.assertEqual(rc, 0, text)
                    self.assertLine(plan_on % 'STEADY_SUMMARY_ONLY=true [--steady-summary-only]', text)

                    rc, text = self.run_script(out, home, 'p1', '--plan', env={'PERF_STEADY_SUMMARY_ONLY': '1'})
                    self.assertEqual(rc, 0, text)
                    self.assertLine(plan_on % 'STEADY_SUMMARY_ONLY=true [--steady-summary-only]', text)

                    rc, text = self.run_script(out, home, 'p1', '-JSTEADY_SUMMARY_ONLY=true', '--plan')
                    self.assertEqual(rc, 0, text)
                    self.assertLine(plan_on % 'STEADY_SUMMARY_ONLY=true [-J]', text)

                    env_props = out / 'props' / (self.STEM + '_env.properties')
                    env_text = env_props.read_text(encoding='utf-8')
                    self.assertIn('\n#STEADY_SUMMARY_ONLY=false\n', env_text.replace('\r\n', '\n'))
                    env_props.write_text(env_text.replace('#STEADY_SUMMARY_ONLY=false', 'STEADY_SUMMARY_ONLY=true'), encoding='utf-8')
                    try:
                        rc, text = self.run_script(out, home, 'p1', '--plan')
                        self.assertEqual(rc, 0, text)
                        self.assertLine(plan_on % 'STEADY_SUMMARY_ONLY=true [env]', text)
                        # env=true でも -JSTEADY_SUMMARY_ONLY=false で上書きできる
                        rc, text = self.run_script(out, home, 'p1', '-JSTEADY_SUMMARY_ONLY=false', '--plan')
                        self.assertEqual(rc, 0, text)
                        self.assertLine(plan_off, text)
                    finally:
                        env_props.write_text(env_text, encoding='utf-8')

                    # 3) --steady-summary-only より明示的な -JSTEADY_SUMMARY_ONLY=false が優先される
                    rc, text = self.run_script(out, home, 'p1', '--steady-summary-only', '-JSTEADY_SUMMARY_ONLY=false', '--plan')
                    self.assertEqual(rc, 0, text)
                    self.assertLine(plan_off, text)

                    # 4) 入力値の誤り
                    rc, text = self.run_script(out, home, 'p1', '-JSTEADY_SUMMARY_ONLY=maybe', '--yes')
                    self.assertEqual(rc, 1, text)
                    self.assertLine('[入力エラー] STEADY_SUMMARY_ONLY=maybe は true / false のいずれかを指定してください', text)
                    self.assertIn('[ERROR] 入力値に誤りがあるため開始しません', text)
                    self.assertEqual(self.results(out), [])

                    # 5) 実行時引数と watch_progress の [実行中] 抑制（終了処理 1/4～4/4・[完了] は維持）
                    prev = set(self.results(out))
                    rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', '--steady-summary-only', '-JHOLD_SEC=120',
                                               env=dict(extra_run, FAKE_SLOW_PROGRESS='1', FAKE_STEADY_QUIET='1', PERF_PROGRESS_SEC='1'))
                    self.assertEqual(rc, 0, text)
                    run_id = (set(self.results(out)) - prev).pop()
                    args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
                    self.assertIn('-JSTEADY_SUMMARY_ONLY=true', args)
                    self.assertNotIn('--steady-summary-only', args)
                    self.assertLess(args.index('-JSTEADY_SUMMARY_ONLY=true'), args.index('-JHOLD_SEC=120'))
                    self.assertNotIn('[実行中] 経過 ', text)
                    for marker in ('[終了処理 1/4] スレッドの停止を待っています',
                                   '[終了処理 2/4] 全スレッドが停止しました。集計 CSV を出力しています',
                                   '[終了処理 3/4] HTML レポートを作成しています',
                                   '[終了処理 4/4] HTML レポートの作成が完了しました。JMeter の終了を待っています',
                                   '[完了] すべての処理が正常に終了しました（終了コード 0）。'):
                        self.assertIn(marker, text, (label, marker, text))

                    # 既定実行では -JSTEADY_SUMMARY_ONLY を渡さない
                    prev = set(self.results(out))
                    rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', env=extra_run)
                    self.assertEqual(rc, 0, text)
                    run_id = (set(self.results(out)) - prev).pop()
                    args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
                    self.assertFalse(any('STEADY_SUMMARY_ONLY' in a for a in args), args)

                    # 6) 前の版の JMX（STEADY_SUMMARY_ONLY なし）に --steady-summary-only を指定するとエラーで止める
                    jmx = out / (self.STEM + '.jmx')
                    orig_jmx = jmx.read_bytes()
                    try:
                        jmx.write_bytes(orig_jmx.replace(b'STEADY_SUMMARY_ONLY', b'OLD_SSO_KEY'))
                        for extra in (['--plan'], ['--yes']):
                            rc, text = self.run_script(out, home, 'p0', '--steady-summary-only', *extra)
                            self.assertEqual(rc, 1, text)
                            self.assertIn('[エラー] この JMX には定常移行後の標準サマリー表示のみ（STEADY_SUMMARY_ONLY）の処理がありません', text)
                            self.assertIn('[ERROR] STEADY_SUMMARY_ONLY / --steady-summary-only を指定しましたが、', text)
                    finally:
                        jmx.write_bytes(orig_jmx)


@unittest.skipUnless(BASH, 'bash がありません')
# run/run_JMX名.sh（Linux / Git Bash）
class ShellRunScriptTests(RunScriptCase):
    IS_SH = True

    def command(self, out):
        return [BASH, str(out / 'run' / ('run_%s.sh' % self.STEM))]

    def test_console_monitor(self):
        self.check_console_monitor()

    def test_plan_matches_the_design(self):
        self.check_plan_matches_the_design()

    def test_overrides_and_input_errors(self):
        self.check_overrides_and_input_errors()

    def test_manual_threads_and_sources(self):
        self.check_manual_threads_and_sources()

    def test_confirmation(self):
        self.check_confirmation()

    def test_run_shows_the_result_and_makes_a_zip(self):
        self.check_run_shows_the_result_and_makes_a_zip()

    def test_failures(self):
        self.check_failures()

    def test_debug_mode(self):
        self.check_debug_mode()

    def test_send_only(self):
        self.check_send_only()

    def test_send_only_with_mixed_groups(self):
        self.check_send_only_with_mixed_groups()

    def test_env_properties_applied_and_java_home_fallback(self):
        self.check_env_properties_applied_and_java_home_fallback()

    def test_env_properties_errors(self):
        self.check_env_properties_errors()

    def test_pattern_header_files(self):
        self.check_pattern_header_files()

    def test_header_data_dir_switches_header_csv_folder(self):
        self.check_header_data_dir_switches_header_csv_folder()

    def test_perf_manual_plan(self):
        self.check_manual_plan()

    def test_perf_manual_gate_commands(self):
        self.check_manual_gate_commands()

    def test_perf_manual_run_result(self):
        self.check_manual_run_result()

    def test_perf_manual_restart_warnings_and_reload(self):
        self.check_manual_restart_warnings_and_reload()

    def test_perf_manual_steady_console_auto_launch(self):
        self.check_manual_steady_console_auto_launch()

    def test_perf_manual_sample_syntax(self):
        # output/stb4_manual/run の .sh は構文が正しい
        subprocess.run([BASH, '-n', str(ROOT / 'output' / 'stb4_manual' / 'run' / ('run_%s.sh' % self.STEM))], check=True)

    @unittest.skipUnless(WARMUP_READY, 'ウォームアップを動かせません（Windows: PowerShell・curl.exe ／ Linux: getent・timeout・curl）')
    def test_warmup(self):
        self.check_warmup()

    @unittest.skipUnless(WARMUP_READY, 'ウォームアップを動かせません（Windows: PowerShell・curl.exe ／ Linux: getent・timeout・curl）')
    def test_warmup_perf_manual(self):
        self.check_warmup_manual()

    def test_warmup_not_configured(self):
        self.check_warmup_not_configured()

    def test_progress_low_memory_and_completion_banner(self):
        self.check_progress_low_memory_and_completion_banner()

    def test_steady_summary_only(self):
        self.check_steady_summary_only()

    def test_syntax_and_special_characters_in_the_plan_name(self):
        # テストプラン名に " $ ` を含んでも、スクリプトが壊れない・コマンドとして実行されない（名前は実行時に JMX から読む）
        with workdir() as td:
            name = 'a"b $(touch %s) `c` \\ \'d\' & <e>' % (td / 'pwned').as_posix()
            write_csv(td / 'p.csv', [['No', 'API名', 'URL', 'メソッド', '負荷区分', '送信量(件/時)'], ['1', "it's", 'https://x.test/a', 'GET', '計測', '3600']])
            write_csv(td / 'p_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                              ['test_plan_name', name]])
            with quiet():
                self.assertEqual(core.cmd_generate({'input': str(td / 'p.csv'), 'out': str(td / 'out')}), 0)
            script = td / 'out' / 'run' / 'run_api_test.sh'
            subprocess.run([BASH, '-n', str(script)], check=True)
            home = make_jmeter(td)
            e = dict(os.environ, JMETER_HOME=str(home))
            result = subprocess.run([BASH, str(script), 'p0', '--plan'], cwd=str(td), env=e, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                    stdin=subprocess.DEVNULL, timeout=120)
            text = _decode(result.stdout)
            self.assertEqual(result.returncode, 0, text)
            self.assertIn('テスト計画        : ' + name, text)
            self.assertIn("  API01  100%=    1.0000件/s(     3600件/時)  最大倍率時=    0.1000件/s  スレッド=2[自動]  API01_計測_it\\'s", text)
            self.assertFalse((td / 'pwned').exists())

    def test_generated_sample_matches_the_template(self):
        # output/stb4/run のスクリプトは、SPEC のひな形どおり（構文も正しい）
        for name in ('run_%s.sh' % self.STEM,):
            subprocess.run([BASH, '-n', str(ROOT / 'output' / 'stb4' / 'run' / name)], check=True)


@unittest.skipUnless(WINDOWS and POWERSHELL, 'Windows の PowerShell が必要です')
# run\run_JMX名.bat → run_JMX名.ps1（Windows）
class WindowsRunScriptTests(RunScriptCase):
    IS_SH = False

    def command(self, out):
        return ['cmd.exe', '/d', '/c', str(out / 'run' / ('run_%s.bat' % self.STEM))]

    def test_console_monitor(self):
        self.check_console_monitor()

    @unittest.skipUnless(BASH, 'bash（Git Bash）がありません')
    def test_console_monitor_plan_is_the_same_as_the_shell_script(self):
        # 実行計画の「実行中の表示」の行と、MONITOR_SEC の入力エラーの表示・終了コードは、.ps1 と .sh で同じ
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            for args, code in ((['p1'], 0), (['p0', '-JMONITOR_SEC=0'], 0), (['p3', '-JMONITOR_SEC=120'], 0), (['p1', '-JMONITOR_SEC=-5'], 1),
                               (['p1', '-JMONITOR_SEC=x1'], 1)):
                with self.subTest(args=args):
                    rc_ps, ps = self.run_script(out, home, *(args + ['--plan']))
                    e = dict(os.environ, JMETER_HOME=str(home))
                    result = subprocess.run([BASH, str(out / 'run' / ('run_%s.sh' % self.STEM))] + args + ['--plan'], cwd=str(out), env=e,
                                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=300)
                    sh = _decode(result.stdout)
                    self.assertEqual((rc_ps, result.returncode), (code, code), ps + sh)
                    self.assertEqual(plan_block(ps), plan_block(sh))
                    pick = lambda t: [x.rstrip('\r') for x in t.split('\n') if x.startswith('実行中の表示')]
                    self.assertEqual(len(pick(ps)), 1, ps)
                    self.assertEqual(pick(ps), pick(sh))

    def test_plan_matches_the_design(self):
        self.check_plan_matches_the_design()

    def test_overrides_and_input_errors(self):
        self.check_overrides_and_input_errors()

    def test_manual_threads_and_sources(self):
        self.check_manual_threads_and_sources()

    def test_confirmation(self):
        self.check_confirmation()

    def test_run_shows_the_result_and_makes_a_zip(self):
        self.check_run_shows_the_result_and_makes_a_zip()

    def test_failures(self):
        self.check_failures()

    def test_debug_mode(self):
        self.check_debug_mode()

    def test_send_only(self):
        self.check_send_only()

    def test_send_only_with_mixed_groups(self):
        self.check_send_only_with_mixed_groups()

    def test_env_properties_applied_and_java_home_fallback(self):
        self.check_env_properties_applied_and_java_home_fallback()

    def test_env_properties_errors(self):
        self.check_env_properties_errors()

    def test_pattern_header_files(self):
        self.check_pattern_header_files()

    def test_header_data_dir_switches_header_csv_folder(self):
        self.check_header_data_dir_switches_header_csv_folder()

    def test_perf_manual_plan(self):
        self.check_manual_plan()

    def test_perf_manual_gate_commands(self):
        self.check_manual_gate_commands()

    def test_perf_manual_run_result(self):
        self.check_manual_run_result()

    def test_perf_manual_restart_warnings_and_reload(self):
        self.check_manual_restart_warnings_and_reload()

    def test_perf_manual_steady_console_auto_launch(self):
        self.check_manual_steady_console_auto_launch()

    def _open_recorder(self, td):
        """PERF_REPORT_OPEN_CMD（レポートのフォルダを開く代わりのコマンド）: 受け取った PERF_REPORT_DIR|PERF_REPORT_FILE を 1 行ずつ記録する。"""
        opened = td / 'opened.txt'
        recorder = td / 'record_open.py'
        recorder.write_text('import os, sys\nwith open(sys.argv[1], "a", encoding="utf-8") as f:\n'
                            '    f.write(os.environ.get("PERF_REPORT_DIR", "") + "|" + os.environ.get("PERF_REPORT_FILE", "") + "\\n")\n',
                            encoding='utf-8')
        return opened, '"%s" "%s" "%s"' % (sys.executable, recorder, opened)

    def test_auto_report_after_the_test(self):
        # 終了後の Excel レポート（props/*_env.properties の AUTO_REPORT。既定 true）: 結果フォルダの zip を作った後に
        # jmeter_report.bat -i <結果フォルダ> -o <結果フォルダ>\JMeter_Report_<RUN_ID>.xlsx を実行し、レポートを出力したフォルダを開く。
        # jmeter_report.bat は JMX のフォルダから上のフォルダへ探す。レポートの作成に失敗しても、終了コードは試験の結果のまま
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            base = (out / 'props' / ('%s_env.properties' % self.STEM)).read_text(encoding='utf-8')
            self.assertIn('\nAUTO_REPORT=true\n#AUTO_REPORT_TOOL=C:/tools/jmeter_api_tool/jmeter_report.bat\n', base)
            # 1) jmeter_report.bat が見つからない: 実行計画と終了後に知らせる（[警告] にはしない。試験の結果は変わらない）
            rc, text = self.run_script(out, home, 'p0', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('終了後のレポート  : 作成しません（jmeter_report.bat が見つかりません。JMX のフォルダとその上のフォルダを探しました。', text)
            self.assertNotIn('[警告]', text)
            rc, text = self.run_script(out, home, 'p0', '-y')
            self.assertEqual(rc, 0, text)
            self.assertIn('（jmeter_report.bat が見つからないため、Excel レポートは作成していません。作成する場合は jmeter_report.bat -i "', text)
            self.assertNotIn('  Excel レポート            : ', text)
            self.assertNotIn('[警告]', text)
            self.assertIn('[完了] すべての処理が正常に終了しました（終了コード 0）。', text)
            # 2) JMX のフォルダの上のフォルダ（td）に jmeter_report.bat と jmeter_report.ps1 がある: zip の後に作り、フォルダを開く
            tool = make_report_tool(td)
            rec = td / 'report_args.txt'
            opened, hook = self._open_recorder(td)
            rc, text = self.run_script(out, home, 'p0', '--plan')
            self.assertEqual(rc, 0, text)
            line = [x.rstrip('\r') for x in text.split('\n') if x.startswith('終了後のレポート  : ')]
            self.assertEqual(len(line), 1, text)
            head = '終了後のレポート  : 作成します（試験の終了後に jmeter_report.bat で Excel レポートを結果フォルダに作成し、そのフォルダを開きます: '
            self.assertTrue(line[0].startswith(head) and line[0].endswith('。作成しない場合は AUTO_REPORT=false）'), line)
            self.assertTrue(same_path(line[0][len(head):-len('。作成しない場合は AUTO_REPORT=false）')], tool), line)
            prev = set(self.results(out))
            rc, text = self.run_script(out, home, 'p0', '-y', env={'FAKE_REPORT_RECORD': str(rec), 'PERF_REPORT_OPEN_CMD': hook}, decode=decode_lines)
            self.assertEqual(rc, 0, text)
            run_id = [n for n in set(self.results(out)) - prev if not n.endswith('.zip')][0]
            folder = out / 'results' / run_id
            report = folder / ('JMeter_Report_%s.xlsx' % run_id)
            self.assertTrue(report.is_file(), text)
            calls = [ln.split('\t') for ln in rec.read_text(encoding='utf-8').splitlines()]
            self.assertEqual(len(calls), 1, calls)
            self.assertEqual((calls[0][0], calls[0][2]), ('-i', '-o'), calls)
            self.assertTrue(same_path(calls[0][1], folder) and same_path(calls[0][3], report), calls)
            opens = [ln.split('|') for ln in opened.read_text(encoding='utf-8').splitlines()]
            self.assertEqual(len(opens), 1, opens)
            self.assertTrue(same_path(opens[0][0], folder) and same_path(opens[0][1], report), opens)
            for marker in ('Excel レポートを作成しています（AUTO_REPORT）: ', '[INFO] fake jmeter_report (rc=0)', 'Excel レポート    : ',
                           'レポートのフォルダ: ', '（フォルダを開きました）', '[完了] すべての処理が正常に終了しました（終了コード 0）。'):
                self.assertIn(marker, text)
            self.assertNotIn('  Excel レポート            : ', text)          # 手で作る場合の案内は出さない
            # zip を作った後にレポートを作る（zip にはレポートは入らない）
            self.assertLess(text.index('結果のアーカイブ  : '), text.index('Excel レポートを作成しています'))
            with zipfile.ZipFile(str(out / 'results' / (run_id + '.zip'))) as z:
                self.assertEqual([n for n in z.namelist() if 'JMeter_Report_' in n], [])
            # 3) 対話型のコンソールでない（PERF_REPORT_OPEN_CMD も無い）場合は、フォルダを開かずに場所だけを表示する
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', decode=decode_lines)
            self.assertEqual(rc, 0, text)
            self.assertIn('（対話型のコンソールではないため、フォルダは開いていません）', text)
            # 4) jmeter_report.bat がエラーで終わった: [警告] と完了の表示で知らせ、終了コードは試験の結果（0）のまま。フォルダは開かない
            opened.unlink()
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', env={'FAKE_REPORT_RC': '1', 'PERF_REPORT_OPEN_CMD': hook},
                                       decode=decode_lines)
            self.assertEqual(rc, 0, text)
            self.assertIn('[警告] Excel レポートを作成できませんでした（jmeter_report.bat の終了コード 1）。上の表示を確認し、後から jmeter_report.bat -i "', text)
            self.assertIn('[完了] 性能試験は正常に終了しました（終了コード 0）。ただし、Excel レポートは作成できませんでした（上の [警告] を確認してください）。', text)
            self.assertNotIn('すべての処理が正常に終了しました', text)
            self.assertFalse(opened.exists())
            # 5) JMeter がエラーで終わっても、JTL があればレポートを作る（終了コードは JMeter の終了コード）。JTL が無い場合は作らない
            rec.unlink()
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', env={'FAKE_RC': '3', 'FAKE_REPORT_RECORD': str(rec)}, decode=decode_lines)
            self.assertEqual(rc, 3, text)
            self.assertEqual(len(rec.read_text(encoding='utf-8').splitlines()), 1)
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', env={'FAKE_NOJTL': '1', 'FAKE_REPORT_RECORD': str(rec)}, decode=decode_lines)
            self.assertEqual(rc, 1, text)
            self.assertIn('（テストを実行していないため、Excel レポートは作成していません）', text)
            self.assertEqual(len(rec.read_text(encoding='utf-8').splitlines()), 1)

    def test_auto_report_settings(self):
        # AUTO_REPORT_TOOL = jmeter_report.bat の場所（JMX のフォルダからの相対パス・絶対パス・フォルダ。\\ の書き方も可）。無い場所は [警告]（試験は開始できる）。
        # AUTO_REPORT=false（props の値・-J）は作らない（手で作る場合の案内を表示）／ true・false 以外は [警告] で作らない ／ 未指定は true と同じ
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            tool = make_report_tool(td / 'tools' / 'report')
            rec = td / 'report_args.txt'
            env_prop = out / 'props' / ('%s_env.properties' % self.STEM)
            base = env_prop.read_text(encoding='utf-8')
            sample = '\n#AUTO_REPORT_TOOL=C:/tools/jmeter_api_tool/jmeter_report.bat\n'
            rc, text = self.run_script(out, home, 'p0', '--plan')
            self.assertIn('終了後のレポート  : 作成しません（jmeter_report.bat が見つかりません。', text)      # td/tools/report は JMX のフォルダの上ではない
            for value in (core.prop_esc(str(tool)), core.prop_esc(str(tool.parent)), '../tools/report/jmeter_report.bat',
                          str(tool.parent).replace('\\', '/')):
                with self.subTest(tool=value):
                    env_prop.write_text(base.replace(sample, '\nAUTO_REPORT_TOOL=' + value + '\n'), encoding='utf-8')
                    rc, text = self.run_script(out, home, 'p0', '--plan')
                    self.assertEqual(rc, 0, text)
                    self.assertIn('終了後のレポート  : 作成します（', text)
                    self.assertNotIn('[警告]', text)
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', env={'FAKE_REPORT_RECORD': str(rec)}, decode=decode_lines)
            self.assertEqual(rc, 0, text)
            self.assertEqual(len(rec.read_text(encoding='utf-8').splitlines()), 1)
            self.assertIn('Excel レポート    : ', text)
            # 指定した場所に jmeter_report.bat が無い: [警告]（試験は開始し、レポートは作らない）
            env_prop.write_text(base.replace(sample, '\nAUTO_REPORT_TOOL=../no_such/jmeter_report.bat\n'), encoding='utf-8')
            rc, text = self.run_script(out, home, 'p0', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('[警告] AUTO_REPORT_TOOL の jmeter_report.bat がありません: ', text)
            self.assertIn('（AUTO_REPORT_TOOL=../no_such/jmeter_report.bat [env]。終了後の Excel レポートは作成しません）', text)
            self.assertLine('終了後のレポート  : 作成しません（上の [警告] を確認してください）', text)
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip')
            self.assertEqual(rc, 0, text)
            self.assertIn('（AUTO_REPORT の設定に誤りがあるため、Excel レポートは作成していません（実行計画の [警告] を参照）。', text)
            # AUTO_REPORT=false / OFF（props の値）・-JAUTO_REPORT=false: 作らない（jmeter_report.bat が見つかる場合も）
            with_tool = base.replace(sample, '\nAUTO_REPORT_TOOL=' + core.prop_esc(str(tool)) + '\n')
            rec.unlink()
            for prop_text, args, ref in ((with_tool.replace('\nAUTO_REPORT=true\n', '\nAUTO_REPORT=false\n'), [], 'AUTO_REPORT=false [env]'),
                                         (with_tool.replace('\nAUTO_REPORT=true\n', '\nAUTO_REPORT=OFF\n'), [], 'AUTO_REPORT=OFF [env]'),
                                         (with_tool, ['-JAUTO_REPORT=false'], 'AUTO_REPORT=false [-J]')):
                with self.subTest(ref=ref):
                    env_prop.write_text(prop_text, encoding='utf-8')
                    rc, text = self.run_script(out, home, 'p0', '--plan', *args)
                    self.assertEqual(rc, 0, text)
                    self.assertLine('終了後のレポート  : 作成しません（%s。作成する場合は AUTO_REPORT=true）' % ref, text)
                    rc, text = self.run_script(out, home, 'p0', '-y', *args, env={'FAKE_REPORT_RECORD': str(rec)})
                    self.assertEqual(rc, 0, text)
                    self.assertIn('  Excel レポート            : jmeter_report.bat -i "', text)
                    self.assertNotIn('Excel レポートを作成しています', text)
                    self.assertFalse(rec.exists())
            # true / false 以外: [警告]（レポートは作らない）
            env_prop.write_text(with_tool.replace('\nAUTO_REPORT=true\n', '\nAUTO_REPORT=maybe\n'), encoding='utf-8')
            rc, text = self.run_script(out, home, 'p0', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('[警告] AUTO_REPORT=maybe [env] は true / false で指定してください（終了後の Excel レポートは作成しません）', text)
            self.assertLine('終了後のレポート  : 作成しません（上の [警告] を確認してください）', text)
            # 未指定（AUTO_REPORT の行が無い前の版の env のファイル）は true と同じ
            env_prop.write_text(with_tool.replace('\nAUTO_REPORT=true\n', '\n'), encoding='utf-8')
            rc, text = self.run_script(out, home, 'p0', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('終了後のレポート  : 作成します（', text)

    def test_auto_report_perf_manual(self):
        # perf_manual 構成も、終了後に Excel レポートを作ってフォルダを開く（env のファイルには STEADY_CONSOLE_REFRESH_SEC と AUTO_REPORT がある）
        with workdir() as td:
            out, home = generate_stb4_manual(td), make_jmeter(td)
            env_text = (out / 'props' / ('%s_env.properties' % self.STEM)).read_text(encoding='utf-8')
            self.assertIn('\nSTEADY_CONSOLE_REFRESH_SEC=10\n', env_text)
            self.assertIn('\nAUTO_REPORT=true\n', env_text)
            make_report_tool(td)
            rec = td / 'report_args.txt'
            opened, hook = self._open_recorder(td)
            rc, text = self.run_script(out, home, 'p0', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('終了後のレポート  : 作成します（', text)
            prev = set(self.results(out))
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', '--no-steady-console',
                                       env={'FAKE_GATE': 'steady', 'FAKE_REPORT_RECORD': str(rec), 'PERF_REPORT_OPEN_CMD': hook}, decode=decode_lines)
            self.assertEqual(rc, 0, text)
            run_id = (set(self.results(out)) - prev).pop()
            report = out / 'results' / run_id / ('JMeter_Report_%s.xlsx' % run_id)
            self.assertTrue(report.is_file(), text)
            self.assertEqual(len(rec.read_text(encoding='utf-8').splitlines()), 1)
            self.assertTrue(same_path(opened.read_text(encoding='utf-8').splitlines()[0].split('|')[1], report))
            self.assertIn('[完了] すべての処理が正常に終了しました（終了コード 0）。', text)

    def test_perf_manual_steady_console_refresh_and_highlight(self):
        # 定常稼働の指示用コンソール（steady --auto-console）: STEADY_CONSOLE_REFRESH_SEC 秒ごとに r と同じく状況を読み直して書き換え、
        # 立ち上がりの判定が ◎（READY が n/n）になると強調して表示する。0 = 自動で書き換えない ／ 誤り = [警告] と既定の 10 秒。
        # （テストは標準入力をパイプにして動かす。コンソールのキー入力の場合も、自動更新と答えの扱いは同じ）
        with workdir() as td:
            out, home = generate_stb4_manual(td), make_jmeter(td)
            env_prop = out / 'props' / ('%s_env.properties' % self.STEM)
            base = env_prop.read_text(encoding='utf-8')
            set_refresh = lambda v: env_prop.write_text(base.replace('\nSTEADY_CONSOLE_REFRESH_SEC=10\n', '\nSTEADY_CONSOLE_REFRESH_SEC=%s\n' % v),
                                                        encoding='utf-8')
            rid = 'P1_20260101_120000'
            res = out / 'results' / rid
            flag = res / ('steady_%s.flag' % rid)
            status_head = '==================== 実行中の試験の状況（perf_manual） ===================='
            band = '  ◎◎◎  定常稼働へ移行できます（立ち上がりの条件を 3 回続けて満たしました）  ◎◎◎'
            note = '[注意] 立ち上がりの条件をまだ満たしていません（続けて満たした回数 1 / 3）'
            count = lambda n: (lambda t: t.count(status_head) >= n)

            # 実行計画: 別コンソールの色・自動更新の間隔・強調表示を表示する
            rc, text = self.run_manual(out, home, 'p1', '--plan')
            self.assertEqual(rc, 0, text)
            self.assertIn('別コンソールは背景色を変えて表示し、状況を 10 秒ごとに自動で書き換え（STEADY_CONSOLE_REFRESH_SEC=10 [env]）、'
                          '立ち上がりの判定が ◎ になると強調して表示します', text)
            # 1) 1 秒ごと: 1 / 3 の間は [注意]、3 / 3 になると書き換えた画面に ◎ の帯を表示する。n で中止（指示のファイルは作らない）
            set_refresh(1)
            gate_status(res, rid, 'STARTUP', ready='1/3')
            w = OutputWatcher(self.start_script(out, home, 'steady', rid, '--auto-console'))
            self.assertTrue(w.wait_for(count(3)), w.text())                    # 最初の表示と、自動更新 2 回
            gate_status(res, rid, 'STARTUP', ready='3/3')
            self.assertTrue(w.wait_for(lambda t: t.count(band) >= 2), w.text())  # ◎ になった後の自動更新 2 回
            rc, text = w.finish(b'n\n')
            self.assertEqual(rc, 2, text)
            self.assertIn('  自動更新     : 1 秒ごとに状況を読み直して、この画面を書き換えます（最終更新 ', text)
            self.assertEqual(text.count('[定常稼働の指示用コンソール（自動起動）]'), text.count(status_head), text)  # 書き換えるたびに見出しから表示する
            self.assertIn(note, text)
            self.assertIn('        y を入力して Enter を押すと、定常稼働（評価区間）を開始します', text)
            self.assertLess(text.index(note), text.index(band))
            self.assertNotIn(note, text[text.index(band):])                     # ◎ になった後は [注意] を表示しない
            self.assertIn('中止しました（指示は出していません）', text)
            self.assertFalse(flag.exists())
            # 2) 自動更新で試験の終了（END）を読み取った場合は、r と同じく知らせて終わる（終了コード 1）
            gate_status(res, rid, 'STARTUP', ready='1/3')
            w = OutputWatcher(self.start_script(out, home, 'steady', rid, '--auto-console'))
            self.assertTrue(w.wait_for(count(1)), w.text())
            gate_status(res, rid, 'END', reason='上限到達')
            rc, text = w.finish()
            self.assertEqual(rc, 1, text)
            self.assertIn('試験は既に終了処理中です（指示は不要です）。', text)
            self.assertIn('[警告] 定常稼働の指示を出す前に試験が終了処理に入っています', text)
            # 3) 自動更新の後に y: 指示のファイルを作り、受け付けを表示する
            gate_status(res, rid, 'STARTUP', ready='3/3')
            w = OutputWatcher(self.start_script(out, home, 'steady', rid, '--auto-console', env={'PERF_ACK_SEC': '20'}))
            self.assertTrue(w.wait_for(count(2)), w.text())

            def ack():
                for _ in range(400):
                    if flag.exists():
                        try:
                            gate_status(res, rid, 'STEADY', ready='3/3', steady='2026/01/01 12:06:00', end='2026/01/01 13:06:00', steady_by='FLAG')
                            return
                        except OSError:
                            pass
                    time.sleep(0.05)
            th = threading.Thread(target=ack)
            th.start()
            rc, text = w.finish(b'y\n')
            th.join()
            self.assertEqual(rc, 0, text)
            self.assertIn(band, text)
            self.assertTrue(flag.is_file())
            self.assertIn('定常稼働の指示が受け付けられました: 評価区間の開始 2026/01/01 12:06:00', text)
            flag.unlink()
            # 4) 0 = 自動で書き換えない（r で書き換える）／ 誤った値 = [警告] と既定の 10 秒
            for value, header in (('0', '  自動更新     : しません（STEADY_CONSOLE_REFRESH_SEC=0。最新の状況は r を入力して Enter で表示します）'),
                                  ('abc', '  自動更新     : 10 秒ごとに状況を読み直して、この画面を書き換えます（最終更新 ')):
                with self.subTest(refresh=value):
                    set_refresh(value)
                    gate_status(res, rid, 'STARTUP', ready='1/3')
                    w = OutputWatcher(self.start_script(out, home, 'steady', rid, '--auto-console'))
                    self.assertTrue(w.wait_for(lambda t: '[y/r/N]: ' in t), w.text())
                    time.sleep(2)
                    self.assertEqual(w.text().count(status_head), 1, w.text())      # 自動では書き換えない（10 秒より前）
                    rc, text = w.finish(b'r\nn\n')
                    self.assertEqual(rc, 2, text)
                    self.assertIn(header, text)
                    self.assertEqual(text.count(status_head), 2, text)               # 最初の表示と r の分だけ
                    if value == 'abc':
                        self.assertIn('[警告] STEADY_CONSOLE_REFRESH_SEC=abc は 0～3600 の整数（秒）で指定してください（既定の 10 秒ごとに書き換えます）', text)
                        rc, text = self.run_manual(out, home, 'p1', '--plan')
                        self.assertEqual(rc, 0, text)
                        self.assertIn('[警告] STEADY_CONSOLE_REFRESH_SEC=abc は 0～3600 の整数（秒）で指定してください', text)
            # 5) 自動起動でない steady（手で実行）は、これまでどおり自動では書き換えない
            set_refresh(1)
            gate_status(res, rid, 'STARTUP', ready='1/3')
            w = OutputWatcher(self.start_script(out, home, 'steady', rid))
            self.assertTrue(w.wait_for(lambda t: '[y/r/N]: ' in t), w.text())
            time.sleep(2.5)
            rc, text = w.finish(b'n\n')
            self.assertEqual(rc, 2, text)
            self.assertEqual(text.count(status_head), 1, text)
            self.assertNotIn('[定常稼働の指示用コンソール（自動起動）]', text)

    @unittest.skipUnless(WARMUP_READY, 'curl.exe がありません')
    def test_warmup(self):
        self.check_warmup()

    @unittest.skipUnless(WARMUP_READY, 'curl.exe がありません')
    def test_warmup_perf_manual(self):
        self.check_warmup_manual()

    def test_warmup_not_configured(self):
        self.check_warmup_not_configured()

    def test_progress_low_memory_and_completion_banner(self):
        self.check_progress_low_memory_and_completion_banner()

    def test_steady_summary_only(self):
        self.check_steady_summary_only()

    @unittest.skipUnless(BASH, 'bash（Git Bash）がありません')
    def test_steady_summary_only_plan_is_the_same_as_the_shell_script(self):
        # 定常移行後の表示の行と STEADY_SUMMARY_ONLY の入力エラー・終了コードは、perf / perf_manual とも .ps1 と .sh で一致する
        with workdir() as td:
            home = make_jmeter(td)
            for label, out in (('perf', generate_stb4(td, 'sp')), ('perf_manual', generate_stb4_manual(td, 'sm'))):
                for args, code in ((['p1'], 0), (['p1', '--steady-summary-only'], 0),
                                   (['p1', '-JSTEADY_SUMMARY_ONLY=true'], 0),
                                   (['p1', '--steady-summary-only', '-JSTEADY_SUMMARY_ONLY=false'], 0),
                                   (['p1', '-JSTEADY_SUMMARY_ONLY=invalid'], 1)):
                    with self.subTest(mode=label, args=args):
                        rc_ps, ps = self.run_script(out, home, *(args + ['--plan']))
                        e = dict(os.environ, JMETER_HOME=str(home))
                        result = subprocess.run([BASH, str(out / 'run' / ('run_%s.sh' % self.STEM))] + args + ['--plan'],
                                                cwd=str(out), env=e, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                                stdin=subprocess.DEVNULL, timeout=300)
                        sh = _decode(result.stdout)
                        self.assertEqual((rc_ps, result.returncode), (code, code), ps + sh)
                        self.assertEqual(plan_block(ps), plan_block(sh))
                        pick = lambda t: [x.rstrip('\r') for x in t.split('\n') if x.startswith('定常移行後の表示')]
                        self.assertEqual(len(pick(ps)), 1, ps)
                        self.assertEqual(pick(ps), pick(sh))

    @unittest.skipUnless(BASH, 'bash（Git Bash）がありません')
    def test_warmup_plan_is_the_same_as_the_shell_script(self):
        # 実行計画のウォームアップの行（実行するか・使うファイル・ファイルが無い場合のエラー）と終了コードは、.ps1 と Git Bash の .sh で同じ
        # （区切りの \ と / の違いを除く。Git Bash の .sh も warmup.ps1 を使う）
        with workdir() as td:
            home = make_jmeter(td)
            out = generate_warmup(td, 8080, structure='perf', target='warmup/api_test_targets.txt', request='warmup/requests.txt')
            env_prop = out / 'props' / 'api_test_env.properties'
            base = env_prop.read_text(encoding='utf-8')
            self.STEM = 'api_test'
            try:
                cases = (('両方', base, True, [], {}, 0), ('--no-warmup', base, True, ['--no-warmup'], {}, 0),
                         ('PERF_NO_WARMUP', base, True, [], {'PERF_NO_WARMUP': '1'}, 0), ('ファイルが無い', base, False, [], {}, 1),
                         ('対象だけ・既定の requests.txt', base.replace('\nWARMUP_REQUEST_FILE=', '\n#WARMUP_REQUEST_FILE='), True, [], {}, 0),
                         ('リクエストだけ', base.replace('\nWARMUP_TARGET_FILE=', '\n#WARMUP_TARGET_FILE='), True, [], {}, 0),
                         ('未設定', base.replace('\nWARMUP_TARGET_FILE=', '\n#WARMUP_TARGET_FILE=')
                          .replace('\nWARMUP_REQUEST_FILE=', '\n#WARMUP_REQUEST_FILE='), False, [], {}, 0),
                         ('Windows のパス', base.replace('\nWARMUP_TARGET_FILE=warmup/', '\nWARMUP_TARGET_FILE=warmup\\\\'), True, [], {}, 0))
                for name, prop_text, has_requests, args, extra, code in cases:
                    with self.subTest(name):
                        env_prop.write_text(prop_text, encoding='utf-8')
                        req = out / 'warmup' / 'requests.txt'
                        if has_requests:
                            req.write_text('GET http://127.0.0.1:8080/ok\n', encoding='utf-8')
                        elif req.exists():
                            req.unlink()
                        rc_ps, ps = self.run_script(out, home, 'p0', '--plan', *args, env=extra, decode=decode_lines)
                        e = dict(os.environ, JMETER_HOME=str(home))
                        e.pop('PERF_NO_WARMUP', None)
                        e.update(extra)
                        result = subprocess.run([BASH, str(out / 'run' / 'run_api_test.sh'), 'p0', '--plan'] + args, cwd=str(out), env=e,
                                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=300)
                        sh = decode_lines(result.stdout)
                        self.assertEqual((rc_ps, result.returncode), (code, code), ps + sh)
                        self.assertTrue(warmup_lines(ps), ps)
                        self.assertEqual(warmup_lines(ps), warmup_lines(sh))
            finally:
                del self.STEM

    @unittest.skipUnless(BASH, 'bash（Git Bash）がありません')
    def test_perf_manual_plan_is_the_same_as_the_shell_script(self):
        # perf_manual の実行計画（定常稼働への移行・立ち上がりの判定・所要時間を含む）と入力エラーの表示・終了コードは、.ps1 と .sh で同じ
        with workdir() as td:
            out, home = generate_stb4_manual(td), make_jmeter(td)
            for args, code in ((['p1'], 0), (['p3', '-JSTARTUP_WAIT_SEC=120', '-JREADY_ERROR_PCT=2.5'], 0), (['p0', '-JRAMPUP_SEC=0'], 0),
                               (['p1', '-JSEND_ONLY=IN', '-JMEAS_MODE=chain'], 0), (['p1', '-JREADY_COUNT=0'], 1), (['p2', '-JMONITOR_SEC=0'], 1)):
                with self.subTest(args=args):
                    rc_ps, ps = self.run_manual(out, home, *(args + ['--plan']))
                    e = dict(os.environ, JMETER_HOME=str(home))
                    result = subprocess.run([BASH, str(out / 'run' / ('run_%s.sh' % self.STEM))] + args + ['--plan'], cwd=str(out), env=e,
                                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=300)
                    sh = _decode(result.stdout)
                    self.assertEqual((rc_ps, result.returncode), (code, code), ps + sh)
                    self.assertEqual(plan_block(ps), plan_block(sh))

    def test_powershell_syntax(self):
        with workdir() as td:
            out = generate_stb4(td)
            path = str(out / 'run' / ('run_%s.ps1' % self.STEM))
            script = ("$t = $null; $e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile('%s', [ref]$t, [ref]$e); "
                      "if ($e.Count) { $e | Out-String -Width 200; exit 1 }" % path.replace("'", "''"))
            result = subprocess.run([POWERSHELL, '-NoProfile', '-Command', script], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
            self.assertEqual(result.returncode, 0, _decode(result.stdout))

    def test_powershell_restores_caller_environment(self):
        with workdir() as td:
            out, home_cfg, home_orig = generate_stb4(td), make_jmeter(td / 'cfg'), make_jmeter(td / 'orig')
            jdk_cfg = td / 'jdk_cfg'
            (jdk_cfg / 'bin').mkdir(parents=True)
            (jdk_cfg / 'bin' / 'java.exe').write_text('stub', encoding='ascii')
            env_prop = out / 'props' / ('%s_env.properties' % self.STEM)
            env_prop.write_text(
                env_prop.read_text(encoding='utf-8')
                + '\nJMETER_HOME=' + core.prop_esc(str(home_cfg))
                + '\nJAVA_HOME=' + core.prop_esc(str(jdk_cfg))
                + '\nENV_PATH=' + core.prop_esc(str(td))
                + '\nHEAP=2g\n',
                encoding='utf-8')
            ps_script = str(out / 'run' / ('run_%s.ps1' % self.STEM)).replace("'", "''")
            cmd = (
                "$env:JMETER_HOME = '{h}'; $env:JAVA_HOME = 'C:\\orig_jdk'; $env:HEAP = '-Xms512m -Xmx512m'; "
                "$origPath = $env:PATH; & '{s}' p0 --plan | Out-Null; $rc = $LASTEXITCODE; "
                "Write-Output ('RC=' + $rc); Write-Output ('JM=' + $env:JMETER_HOME); "
                "Write-Output ('JH=' + $env:JAVA_HOME); Write-Output ('HP=' + $env:HEAP); "
                "Write-Output ('PEQ=' + ($env:PATH -ceq $origPath))"
            ).format(h=str(home_orig).replace("'", "''"), s=ps_script)
            result = subprocess.run([POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', cmd],
                                    cwd=str(out), stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=300)
            out_text = _decode(result.stdout)
            self.assertEqual(result.returncode, 0, out_text)
            self.assertIn('RC=0', out_text)
            self.assertIn('JM=' + str(home_orig), out_text)
            self.assertIn('JH=C:\\orig_jdk', out_text)
            self.assertIn('HP=-Xms512m -Xmx512m', out_text)
            self.assertIn('PEQ=True', out_text)

    @unittest.skipUnless(BASH, 'bash（Git Bash）がありません')
    def test_plan_is_the_same_as_the_shell_script(self):
        # .ps1 と .sh は同じ実行計画を表示する（パス・時刻の行を除いて一致）
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            (td / 'extra.properties').write_text('THREAD_SAFETY=1.5\nAPI04_THREADS=5\nAPI01_RATE_PH=3600\n', encoding='utf-8')
            for args in (['p0'], ['p3'], ['p3', '-JLOAD_FACTORS=1.0,1.25,1.5,1.75', '-JBG_SCALE_MODE=fixed', '-JAPI03_RATE_PH=0'],
                         ['p1', '-JMEAS_MODE=chain', '-JAPI02_RATE_PH=100', '-JTHREAD_MIN=0', '-JRAMPUP_SEC=0'],
                         ['p2', '-JAPI05_THREADS=7', '-JM00_THREADS=9', '-JDESIGN_RT_SEC_B=0.5', '-JTHREAD_SAFETY=2'],
                         ['p1', '-q', str(td / 'extra.properties'), '-JLOAD_FACTORS=', '-JDESIGN_RT_SEC_M=2.5'],
                         ['p3', '-JMEAS_MODE=chain', '-JM00_THREADS=50', '-JAPI01_RATE_PH=7200']):
                with self.subTest(args=args):
                    rc_ps, ps = self.run_script(out, home, *(args + ['--plan']))
                    e = dict(os.environ, JMETER_HOME=str(home))
                    result = subprocess.run([BASH, str(out / 'run' / ('run_%s.sh' % self.STEM))] + args + ['--plan'], cwd=str(out), env=e,
                                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=300)
                    sh = _decode(result.stdout)
                    self.assertEqual((rc_ps, result.returncode), (0, 0), ps + sh)
                    self.assertEqual(plan_block(ps), plan_block(sh))

    @unittest.skipUnless(BASH, 'bash（Git Bash）がありません')
    def test_send_only_plan_is_the_same_as_the_shell_script(self):
        # 送信対象の絞り込み（SEND_ONLY）を指定した実行計画も、.ps1 と .sh で同じ（入力エラーの表示・終了コードを含む）
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            (td / 'only.properties').write_text('SEND_ONLY=IN:B, SF:B\nAPI04_THREADS=5\n', encoding='utf-8')
            for args, code in ((['p1', '-JSEND_ONLY=IN'], 0), (['p0', '-JSEND_ONLY=sf'], 0), (['p3', '-JSEND_ONLY=M', '-JBG_SCALE_MODE=fixed'], 0),
                               (['p1', '-JSEND_ONLY=API01'], 0), (['p3', '-JSEND_ONLY=API02'], 0), (['p1', '-JSEND_ONLY=api01,API03'], 0),
                               (['p1', '-JSEND_ONLY=B', '-JAPI03_RATE_PH=0', '-JAPI07_THREADS=7'], 0),
                               (['p3', '-JSEND_ONLY=IN:M+SF:B', '-JLOAD_FACTORS=1.0,1.25'], 0), (['p1', '-JSEND_ONLY=*:M;IN:*'], 0),
                               (['p2', '-q', str(td / 'only.properties')], 0), (['p1', '-q', str(td / 'only.properties'), '-JSEND_ONLY='], 0),
                               (['p1', '-JMEAS_MODE=chain', '-JSEND_ONLY=M', '-JM00_THREADS=9'], 0), (['p1', '-JMEAS_MODE=chain', '-JSEND_ONLY=IN:B'], 0),
                               (['p1', '-JSEND_ONLY=XX,IN:Z,SF:M,M:IN,-', '-JHOLD_SEC=abc'], 1), (['p1', '-JSEND_ONLY=IN:M:B'], 1)):
                with self.subTest(args=args):
                    rc_ps, ps = self.run_script(out, home, *(args + ['--plan']))
                    e = dict(os.environ, JMETER_HOME=str(home))
                    result = subprocess.run([BASH, str(out / 'run' / ('run_%s.sh' % self.STEM))] + args + ['--plan'], cwd=str(out), env=e,
                                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=300)
                    sh = _decode(result.stdout)
                    self.assertEqual((rc_ps, result.returncode), (code, code), ps + sh)
                    self.assertEqual(plan_block(ps), plan_block(sh))
                    self.assertIn('送信対象          : ', sh)

    def test_windows_saveservice_args_and_special_characters(self):
        with workdir() as td:
            out, home = generate_stb4(td), make_jmeter(td)
            install_ss = str(home / 'bin' / 'saveservice.properties')
            caller = td / 'caller'
            caller.mkdir()

            # 既定値（未定義）・特殊文字（括弧・&・=・スペース）を 2 つの独立した引数として正しく渡す
            prev = set(self.results(out))
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', '-JSPACE=x y', '-JLIST=1,2', cwd=caller)
            self.assertEqual(rc, 0, text)
            run_id = (set(self.results(out)) - prev).pop()
            args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
            self.assertIn('-d', args)
            self.assertEqual(args[args.index('-d') + 1], str(home))
            self.assertIn('-Jsaveservice_properties=' + install_ss, args)
            self.assertIn('-Dsaveservice_properties=' + install_ss, args)
            self.assertIn('-JSPACE=x y', args)
            self.assertIn('-JLIST=1,2', args)

            # run_*.ps1 にパイプ・括弧・&・= を含む引数を渡しても jmeter.bat で分割・エラーにならない
            prev = set(self.results(out))
            ps_res = subprocess.run(
                [POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
                 str(out / 'run' / ('run_%s.ps1' % self.STEM)), 'p0', '-y', '--no-zip',
                 '-JFILTER=(a|b)&c=1,2', '-JSPACE=x y'],
                cwd=str(caller), env=dict(os.environ, JMETER_HOME=str(home)),
                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, timeout=300)
            self.assertEqual(ps_res.returncode, 0, _decode(ps_res.stdout))
            run_id = (set(self.results(out)) - prev).pop()
            args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
            self.assertIn('-JFILTER=(a|b)&c=1,2', args)
            self.assertIn('-JSPACE=x y', args)

            # user.properties が相対パスを指定し、起動フォルダに無効なファイルがある場合 + 引用符と末尾の \ 付き JMETER_HOME
            (home / 'bin' / 'user.properties').write_text('saveservice_properties=saveservice.properties\n', encoding='utf-8')
            (caller / 'saveservice.properties').write_text('# broken caller saveservice\n', encoding='utf-8')
            prev = set(self.results(out))
            rc, text = self.run_script(out, '"' + str(home) + '\\"', 'p0', '-y', '--no-zip', cwd=caller)
            self.assertEqual(rc, 0, text)
            run_id = (set(self.results(out)) - prev).pop()
            args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
            self.assertEqual(args[args.index('-d') + 1], str(home))
            self.assertIn('-Jsaveservice_properties=' + install_ss, args)

            # user.properties が有効なカスタム saveservice.properties を指す場合は上書きしない
            valid_custom = td / 'custom_saveservice.properties'
            valid_custom.write_text('jmeterTestPlan=org.apache.jmeter.save.converters.TestPlanConverter\n', encoding='utf-8')
            (home / 'bin' / 'user.properties').write_text(
                'saveservice_properties=' + str(valid_custom).replace('\\', '\\\\') + '\n', encoding='utf-8')
            prev = set(self.results(out))
            rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', cwd=caller)
            self.assertEqual(rc, 0, text)
            run_id = (set(self.results(out)) - prev).pop()
            args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
            self.assertNotIn('-Jsaveservice_properties=' + install_ss, args)
            self.assertNotIn('-Dsaveservice_properties=' + install_ss, args)

            # CLI で明示的に -J / -D saveservice_properties を指定した場合は上書きしない
            for flag in ('-Jsaveservice_properties=explicit.properties', '-Dsaveservice_properties=explicit.properties'):
                prev = set(self.results(out))
                rc, text = self.run_script(out, home, 'p0', '-y', '--no-zip', flag, cwd=caller)
                self.assertEqual(rc, 0, text)
                run_id = (set(self.results(out)) - prev).pop()
                args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').split('\n')[:-1]
                self.assertNotIn('-Jsaveservice_properties=' + install_ss, args)
                self.assertNotIn('-Dsaveservice_properties=' + install_ss, args)
                self.assertIn(flag, args)


# 生成した実行スクリプト（ひな形）の内容
class RunScriptTemplateTests(unittest.TestCase):
    def test_presets_are_the_same_as_the_jmx_script(self):
        # 負荷パターンの既定値（倍率・Ramp-Up・定常・段階間・安定待ち）は、JMX の S01・.sh・.ps1 で同じ
        files = core.PERF['files']
        setup = core.PERF['scripts']['setup']
        for key, factors, rampup, hold, step, settle in (('P0', '0.1', 60, 240, 30, 60), ('P1', '1.0', 600, 3600, 300, 300),
                                                         ('P2', '1.0', 600, 10800, 300, 300), ('P3', '1.0,1.25,1.5', 600, 1800, 300, 300)):
            with self.subTest(pattern=key):
                self.assertRegex(setup, r"%s: \[name: '[^']+',\s+factors: '%s',\s+rampup: %d,\s+hold: %d,\s+stepRamp: %d,\s+settle: %d\s*\]"
                                 % (key, re.escape(factors), rampup, hold, step, settle))
                self.assertRegex(files['run_sh'], r'PF_\["%s"\] = "%s";\s+PR\["%s"\] = %d;\s+PH\["%s"\] = %d;\s+PS\["%s"\] = %d;\s+PT\["%s"\] = %d\n'
                                 % (key, re.escape(factors), key, rampup, key, hold, key, step, key, settle))
                self.assertRegex(files['run_ps1'], r"'%s' = @\('[^']+', '%s', %d, %d, %d, %d\)" % (key, re.escape(factors), rampup, hold, step, settle))
                name = re.search(r"%s: \[name: '([^']+)'" % key, setup).group(1)
                self.assertIn('PN["%s"] = "%s"' % (key, name), files['run_sh'])
                self.assertIn("'%s' = @('%s'," % (key, name), files['run_ps1'])

    def test_templates_have_no_unfilled_placeholders_or_broken_quotes(self):
        for label, files in (('perf', core.PERF['files']), ('perf_manual', core.PERF['manual']['files'])):
            self.assertFalse(files['run_ps1'].startswith('\ufeff'), '%s:run_ps1 に BOM を直接含めないこと（書出し時に二重 BOM になる）' % label)
            for key in ('run_sh', 'run_helper_sh', 'run_bat', 'run_ps1', 'run_helper_bat'):
                text = core.fill(files[key], {'PLAN': 'p', 'VERSION': '1', 'JMX': 'a.jmx', 'STEM': 'a'})
                self.assertNotIn('@@', text, '%s:%s' % (label, key))
            self.assertTrue(all(ord(c) < 128 for c in files['run_bat']), label)
            self.assertTrue(all(ord(c) < 128 for c in files['run_helper_bat']), label)
            # ヘルパーファイルにはパラメータ一覧のコメントがあること
            for key in ('run_helper_sh', 'run_helper_bat'):
                for token in ('PATTERN', 'OPT_PLAN', 'OPT_YES', 'OPT_NO_ZIP', 'OPT_DEBUG', 'OPT_NO_WARMUP',
                              'OPT_STEADY_SUMMARY_ONLY', 'PROP_SEND_ONLY', 'PROP_LOAD_FACTORS', 'EXTRA_ARGS', 'KEEP_CONSOLE'):
                    self.assertIn(token, files[key], '%s:%s:%s' % (label, key, token))
                if label == 'perf_manual':
                    self.assertIn('perf_manual', files[key], '%s:%s' % (label, key))
                    for token in ('steady', 'status', 'stop', 'GATE_RUN_ID', 'OPT_NO_STEADY_CONSOLE',
                                  'PROP_STARTUP_WAIT_SEC', 'PROP_READY_COUNT', 'PROP_READY_ERROR_PCT'):
                        self.assertIn(token, files[key], '%s:%s:%s' % (label, key, token))
                else:
                    self.assertNotIn('perf_manual', files[key], '%s:%s' % (label, key))
            # .sh の中の awk・python・PowerShell のプログラムは '...' で囲んでいるため、その中に ' を書かない
            sh = files['run_sh']
            start = sh.index("LC_ALL=C awk '") + len("LC_ALL=C awk '")
            self.assertNotIn("'", sh[start:sh.index("' \"$ENV_PROPS\")", start)], label)
            start = sh.index("awk -v q=\"'\" '") + len("awk -v q=\"'\" '")
            self.assertNotIn("'", sh[start:sh.index("}' mode=jmx")], label)
            start = sh.index('say "$(awk \'') + len('say "$(awk \'')
            self.assertNotIn("'", sh[start:sh.index("}' \"$CSV\")")], label)
            start = sh.index('PERF_DEBUG_FILE="$DEBUG_FILE" awk \'') + len('PERF_DEBUG_FILE="$DEBUG_FILE" awk \'')
            self.assertNotIn("'", sh[start:sh.index("}' \"$DEBUG_FILE\")")], label)

    def test_generated_run_ps1_has_single_utf8_bom(self):
        # 生成・同梱の run_*.ps1 は単一の UTF-8 BOM で始まり、PowerShell 5.1 で 1 行目エラーにならない
        for rel in ('output/stb4/run/run_STb4_FullPerfCapa.ps1', 'output/stb4_manual/run/run_STb4_FullPerfCapa.ps1'):
            data = (ROOT / rel).read_bytes()
            self.assertTrue(data.startswith(b'\xef\xbb\xbf# ===='), (rel, data[:16]))
            self.assertFalse(data.startswith(b'\xef\xbb\xbf\xef\xbb\xbf'), (rel, data[:16]))
            if WINDOWS and POWERSHELL:
                res = subprocess.run([POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(ROOT / rel), '-h'],
                                     stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
                out = _decode(res.stdout)
                self.assertEqual(res.returncode, 0, (rel, out))
                self.assertNotIn('CommandNotFoundException', out, (rel, out))
                self.assertIn('--steady-summary-only', out, (rel, out))

    def test_generated_helper_scripts_syntax(self):
        # 同梱サンプルのヘルパー (.sh / .bat およびプリセット .bat 16 種内の PowerShell 本体) の構文を検証する
        expected_presets = [
            [lbl, so, pat]
            for pat in ('p0', 'p1', 'p2', 'p3')
            for lbl, so in (('API01', 'API01'), ('API02', 'API02'), ('B', 'B'), ('SFB', 'SF:B'))
        ]
        self.assertEqual(core.PERF['files']['run_helper_bat_presets'], expected_presets)
        preset_props = core.PERF['files']['run_helper_bat_preset_props']
        self.assertEqual(preset_props, {'p2': {'MONITOR_SEC': '60'}})
        for rel in ('output/stb4/run/run_STb4_FullPerfCapa_helper.sh', 'output/stb4_manual/run/run_STb4_FullPerfCapa_helper.sh'):
            if BASH:
                subprocess.run([BASH, '-n', str(ROOT / rel)], check=True)
        bat_rels = ['output/stb4/run/run_STb4_FullPerfCapa_helper.bat', 'output/stb4_manual/run/run_STb4_FullPerfCapa_helper.bat']
        for base_dir in ('output/stb4/run', 'output/stb4_manual/run'):
            base_data = (ROOT / base_dir / 'run_STb4_FullPerfCapa_helper.bat').read_bytes()
            self.assertIn(b'set "PROP_MONITOR_SEC="\r\n', base_data, base_dir)
            for lbl, so, pat in expected_presets:
                rel = '%s/run_STb4_FullPerfCapa_helper_%s_%s.bat' % (base_dir, lbl, pat)
                bat_rels.append(rel)
                data = (ROOT / rel).read_bytes()
                self.assertIn(('set "PATTERN=%s"\r\n' % pat).encode('ascii'), data, rel)
                self.assertIn(('set "PROP_SEND_ONLY=%s"\r\n' % so).encode('ascii'), data, rel)
                mon = preset_props.get(pat, {}).get('MONITOR_SEC', '')
                self.assertIn(('set "PROP_MONITOR_SEC=%s"\r\n' % mon).encode('ascii'), data, rel)
                restored = data.replace(('set "PATTERN=%s"\r\n' % pat).encode('ascii'), b'set "PATTERN=p0"\r\n', 1)
                restored = restored.replace(('set "PROP_SEND_ONLY=%s"\r\n' % so).encode('ascii'), b'set "PROP_SEND_ONLY="\r\n', 1)
                if mon:
                    restored = restored.replace(('set "PROP_MONITOR_SEC=%s"\r\n' % mon).encode('ascii'), b'set "PROP_MONITOR_SEC="\r\n', 1)
                self.assertEqual(restored, base_data, rel)
        for rel in bat_rels:
            data = (ROOT / rel).read_bytes()
            self.assertEqual(data.count(b'\r\n'), data.count(b'\n'), rel)
            self.assertTrue(all(b < 128 for b in data), rel)
        if WINDOWS and POWERSHELL:
            # 1 回の PowerShell 起動で全ヘルパー .bat の PowerShell 本体構文を一括検査する
            paths_ps = ', '.join("'" + str(ROOT / rel).replace("'", "''") + "'" for rel in bat_rels)
            script = (
                "foreach ($p in @(%s)) { "
                "$c = [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8); "
                "$m = [regex]::Match($c, '(?m)^:PS_HELPER_BODY\\r?$'); "
                "if (-not $m.Success) { Write-Output ('NO_MARKER:' + $p); exit 1 }; "
                "$t = $null; $e = $null; "
                "[void][System.Management.Automation.Language.Parser]::ParseInput($c.Substring($m.Index + $m.Length), [ref]$t, [ref]$e); "
                "if ($e.Count) { Write-Output $p; $e | Out-String -Width 200; exit 1 } }"
            ) % paths_ps
            res = subprocess.run([POWERSHELL, '-NoProfile', '-Command', script],
                                 stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
            self.assertEqual(res.returncode, 0, _decode(res.stdout))


class RunHelperScriptTests(unittest.TestCase):
    """起動ヘルパー（run/run_JMX名_helper.bat および .sh）の引数なし起動・設定編集・perf_manual 自動起動・ダブルクリック挙動を検証する。"""
    STEM = 'STb4_FullPerfCapa'

    def _edit_bat(self, path, updates):
        text = path.read_text(encoding='ascii')
        for k, v in updates.items():
            pattern = re.compile(r'(?m)^set "' + re.escape(k) + r'=.*"$')
            new_line = 'set "%s=%s"' % (k, v)
            self.assertRegex(text, pattern, 'key %s not found in %s' % (k, path))
            text = pattern.sub(lambda _m, rep=new_line: rep, text, count=1)
        path.write_bytes(text.replace('\r\n', '\n').replace('\n', '\r\n').encode('ascii'))

    def _edit_sh(self, path, updates):
        text = path.read_text(encoding='utf-8')
        for k, v in updates.items():
            if k == 'EXTRA_ARGS':
                pattern = re.compile(r'(?m)^EXTRA_ARGS=\(.*\)$')
                new_line = 'EXTRA_ARGS=(%s)' % v
            else:
                pattern = re.compile(r'(?m)^' + re.escape(k) + r'=.*$')
                new_line = '%s=%s' % (k, v)
            self.assertRegex(text, pattern, 'key %s not found in %s' % (k, path))
            text = pattern.sub(lambda _m, rep=new_line: rep, text, count=1)
        path.write_bytes(text.replace('\r\n', '\n').encode('utf-8'))

    def _run_helper(self, kind, helper_path, home, *cli_args, stdin=None, env=None, cwd=None):
        e = dict(os.environ, JMETER_HOME=str(home))
        for k in ('PERF_YES', 'PERF_NO_ZIP', 'PERF_DEBUG', 'PERF_NO_WARMUP', 'PERF_NO_STEADY_CONSOLE',
                  'PERF_STEADY_CONSOLE_CMD', 'PERF_FORCE_STEADY_CONSOLE', 'PERF_STEADY_SUMMARY_ONLY',
                  'PERF_HELPER_KEEP_CONSOLE', 'FAKE_GATE', 'FAKE_RC', 'PERF_ACK_SEC', 'PERF_REPORT_OPEN_CMD',
                  'FAKE_REPORT_RECORD', 'FAKE_REPORT_RC'):
            e.pop(k, None)
        e.update(env or {})
        cmd = [BASH, str(helper_path)] if kind == 'sh' else ['cmd.exe', '/d', '/c', str(helper_path)]
        res = subprocess.run(cmd + list(cli_args), cwd=str(cwd or helper_path.parent.parent), env=e,
                             stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                             input=(stdin.encode('ascii') if stdin is not None else None),
                             stdin=(subprocess.DEVNULL if stdin is None else None), timeout=300)
        return res.returncode, _decode(res.stdout)

    def _kinds(self):
        ks = []
        if BASH:
            ks.append('sh')
        if WINDOWS and POWERSHELL:
            ks.append('bat')
        return ks

    def test_helper_perf_no_args_editing_and_copying(self):
        kinds = self._kinds()
        if not kinds:
            self.skipTest('bash / PowerShell がありません')
        for kind in kinds:
            with self.subTest(kind=kind), workdir() as td:
                # 空白・括弧を含むフォルダでも動作すること
                out = generate_stb4(td, 'perf dir (1)')
                home = make_jmeter(td)
                helper = out / 'run' / ('run_%s_helper.%s' % (self.STEM, kind))
                self.assertTrue(helper.is_file())

                # 1) -h でヘルプと現在設定を表示（終了コード 0）
                rc, text = self._run_helper(kind, helper, home, '-h')
                self.assertEqual(rc, 0, text)
                self.assertIn('p0', text)

                # 2) OPT_PLAN=1 に編集し、引数なしで実行計画のみ表示
                if kind == 'bat':
                    self._edit_bat(helper, {'OPT_PLAN': '1'})
                else:
                    self._edit_sh(helper, {'OPT_PLAN': '1'})
                rc, text = self._run_helper(kind, helper, home, cwd=td)
                self.assertEqual(rc, 0, text)
                self.assertIn('P0_SMOKE', text)
                self.assertFalse((out / 'results').exists())

                # 3) パラメータ一式（特殊文字・空白・カンマ・コロン・-q を含む）を編集し、引数なしで本実行
                extra_props = td / 'my props' / 'custom.properties'
                extra_props.parent.mkdir(parents=True)
                extra_props.write_text('API04_THREADS=5\n', encoding='utf-8')
                if kind == 'bat':
                    self._edit_bat(helper, {
                        'PATTERN': 'p3',
                        'OPT_PLAN': '0',
                        'OPT_YES': '1',
                        'OPT_NO_ZIP': '1',
                        'OPT_DEBUG': '1',
                        'OPT_NO_WARMUP': '1',
                        'OPT_STEADY_SUMMARY_ONLY': '1',
                        'PROP_SEND_ONLY': 'IN:B,SF:B',
                        'PROP_LOAD_FACTORS': '1.0,1.25,1.5,1.75',
                        'PROP_HOLD_SEC': '120',
                        'EXTRA_ARGS': "-JSPACE='x y' -JFILTER='(a|b)&c=1,2' -q '%s' -Lorg.apache.jmeter=WARN" % str(extra_props),
                    })
                else:
                    self._edit_sh(helper, {
                        'PATTERN': '"p3"',
                        'OPT_PLAN': '0',
                        'OPT_YES': '1',
                        'OPT_NO_ZIP': '1',
                        'OPT_DEBUG': '1',
                        'OPT_NO_WARMUP': '1',
                        'OPT_STEADY_SUMMARY_ONLY': '1',
                        'PROP_SEND_ONLY': '"IN:B,SF:B"',
                        'PROP_LOAD_FACTORS': '"1.0,1.25,1.5,1.75"',
                        'PROP_HOLD_SEC': '"120"',
                        'EXTRA_ARGS': '"-JSPACE=x y" "-JFILTER=(a|b)&c=1,2" "-q" "%s" "-Lorg.apache.jmeter=WARN"' % extra_props.as_posix(),
                    })
                rc, text = self._run_helper(kind, helper, home, cwd=td)
                self.assertEqual(rc, 0, text)
                res_names = sorted(p.name for p in (out / 'results').iterdir())
                self.assertEqual(len(res_names), 1, res_names)  # --no-zip なので zip なし
                run_id = res_names[0]
                self.assertRegex(run_id, r'^P3_\d{8}_\d{6}$')
                j_args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').splitlines()
                for expected_arg in ('-JSTEADY_SUMMARY_ONLY=true', '-JSEND_ONLY=IN:B,SF:B',
                                     '-JLOAD_FACTORS=1.0,1.25,1.5,1.75', '-JHOLD_SEC=120',
                                     '-JSPACE=x y', '-JFILTER=(a|b)&c=1,2', '-Lorg.apache.jmeter=WARN'):
                    self.assertIn(expected_arg, j_args, j_args)
                self.assertTrue((out / 'results' / run_id / ('debug_requests_%s.txt' % run_id)).is_file())
                self.assertIn('API04_THREADS=5 [-q]', text)

                # 4) run/ 内に別名コピーしてもパス編集なしで引数なし実行できる
                preset = out / 'run' / ('preset_p1_API01.%s' % kind)
                shutil.copy2(str(helper), str(preset))
                if kind == 'bat':
                    self._edit_bat(preset, {'PATTERN': 'p1', 'OPT_PLAN': '1', 'PROP_SEND_ONLY': 'API01', 'PROP_LOAD_FACTORS': '', 'EXTRA_ARGS': ''})
                else:
                    self._edit_sh(preset, {'PATTERN': '"p1"', 'OPT_PLAN': '1', 'PROP_SEND_ONLY': '"API01"', 'PROP_LOAD_FACTORS': '""', 'EXTRA_ARGS': ''})
                rc, text = self._run_helper(kind, preset, home, cwd=td)
                self.assertEqual(rc, 0, text)
                self.assertIn('P1_PEAK', text)
                self.assertIn('SEND_ONLY=API01', text)

    def test_helper_perf_manual_auto_console_and_gate_commands(self):
        kinds = self._kinds()
        if not kinds:
            self.skipTest('bash / PowerShell がありません')
        for kind in kinds:
            with self.subTest(kind=kind), workdir() as td:
                out = generate_stb4_manual(td)
                home = make_jmeter(td)
                helper = out / 'run' / ('run_%s_helper.%s' % (self.STEM, kind))
                self.assertTrue(helper.is_file())

                rec_file = td / 'steady_console.jsonl'
                recorder = td / 'record.py'
                recorder.write_text(
                    'import json, os, sys\n'
                    'with open(sys.argv[1], "a", encoding="utf-8") as f:\n'
                    '    f.write(json.dumps({"run_id": os.environ.get("PERF_STEADY_RUN_ID", ""), '
                    '"cmd": os.environ.get("PERF_STEADY_COMMAND", ""), "wd": os.environ.get("PERF_STEADY_WORKDIR", "")}) + "\\n")\n',
                    encoding='utf-8')
                hook_cmd = '"%s" "%s" "%s"' % (
                    Path(sys.executable).as_posix() if kind == 'sh' else sys.executable,
                    recorder.as_posix() if kind == 'sh' else str(recorder),
                    rec_file.as_posix() if kind == 'sh' else str(rec_file),
                )

                # 1) perf_manual: 引数なしで起動し、定常稼働指示待ちで steady 別コンソールが自動起動されること
                if kind == 'bat':
                    self._edit_bat(helper, {
                        'PATTERN': 'p0', 'OPT_YES': '1', 'OPT_NO_ZIP': '1',
                        'PROP_SEND_ONLY': 'API01', 'PROP_STARTUP_WAIT_SEC': '1800',
                        'PROP_READY_COUNT': '4', 'PROP_READY_ERROR_PCT': '2.5',
                    })
                else:
                    self._edit_sh(helper, {
                        'PATTERN': '"p0"', 'OPT_YES': '1', 'OPT_NO_ZIP': '1',
                        'PROP_SEND_ONLY': '"API01"', 'PROP_STARTUP_WAIT_SEC': '"1800"',
                        'PROP_READY_COUNT': '"4"', 'PROP_READY_ERROR_PCT': '"2.5"',
                    })
                rc, text = self._run_helper(kind, helper, home, cwd=td,
                                            env={'FAKE_GATE': 'wait_ready_flow', 'PERF_STEADY_CONSOLE_CMD': hook_cmd})
                self.assertEqual(rc, 0, text)
                self.assertTrue(rec_file.is_file(), text)
                recs = [json.loads(ln) for ln in rec_file.read_text(encoding='utf-8').splitlines() if ln.strip()]
                self.assertEqual(len(recs), 1, recs)
                run_id = recs[0]['run_id']
                self.assertIn('steady ' + run_id, recs[0]['cmd'])
                j_args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').splitlines()
                for exp in ('-JSEND_ONLY=API01', '-JSTARTUP_WAIT_SEC=1800', '-JREADY_COUNT=4', '-JREADY_ERROR_PCT=2.5'):
                    self.assertIn(exp, j_args, j_args)

                # 2) OPT_NO_STEADY_CONSOLE=1 で自動起動を抑止できること
                rec_file.unlink()
                if kind == 'bat':
                    self._edit_bat(helper, {'OPT_NO_STEADY_CONSOLE': '1'})
                else:
                    self._edit_sh(helper, {'OPT_NO_STEADY_CONSOLE': '1'})
                rc, text = self._run_helper(kind, helper, home, cwd=td,
                                            env={'FAKE_GATE': 'wait_ready_flow', 'PERF_STEADY_CONSOLE_CMD': hook_cmd})
                self.assertEqual(rc, 0, text)
                self.assertFalse(rec_file.exists())

                # 3) PROP_* や OPT_PLAN が残ったままでも PATTERN=status / steady / stop が正常動作すること
                live_id = 'P1_20260101_130000'
                live_dir = out / 'results' / live_id
                gate_status(live_dir, live_id, 'STARTUP', ready='3/3', age=0)
                if kind == 'bat':
                    self._edit_bat(helper, {'PATTERN': 'status', 'GATE_RUN_ID': live_id, 'OPT_PLAN': '1', 'OPT_DEBUG': '1'})
                else:
                    self._edit_sh(helper, {'PATTERN': '"status"', 'GATE_RUN_ID': '"%s"' % live_id, 'OPT_PLAN': '1', 'OPT_DEBUG': '1'})
                rc, text = self._run_helper(kind, helper, home, cwd=td)
                self.assertEqual(rc, 0, text)
                self.assertIn('RUN_ID            : ' + live_id, text)

                flag = live_dir / ('steady_%s.flag' % live_id)
                def ack_steady():
                    for _ in range(200):
                        if flag.exists():
                            try:
                                gate_status(live_dir, live_id, 'STEADY', ready='3/3',
                                            steady='2026/01/01 13:05:00', end='2026/01/01 14:05:00', steady_by='FLAG')
                                return
                            except OSError:
                                pass
                        time.sleep(0.05)
                th = threading.Thread(target=ack_steady)
                th.start()
                if kind == 'bat':
                    self._edit_bat(helper, {'PATTERN': 'steady', 'GATE_RUN_ID': live_id, 'OPT_YES': '1'})
                else:
                    self._edit_sh(helper, {'PATTERN': '"steady"', 'GATE_RUN_ID': '"%s"' % live_id, 'OPT_YES': '1'})
                rc, text = self._run_helper(kind, helper, home, cwd=td, env={'PERF_ACK_SEC': '15'})
                th.join()
                self.assertEqual(rc, 0, text)
                self.assertTrue(flag.is_file())
                self.assertIn('定常稼働の指示が受け付けられました', text)

    def test_helper_validation_and_negative_cases(self):
        kinds = self._kinds()
        if not kinds:
            self.skipTest('bash / PowerShell がありません')
        for kind in kinds:
            with self.subTest(kind=kind), workdir() as td:
                out = generate_stb4(td)
                home = make_jmeter(td)
                helper = out / 'run' / ('run_%s_helper.%s' % (self.STEM, kind))
                orig = helper.read_bytes()

                # 1) CLI 引数を直接渡すとエラー（ヘルパー編集＋引数なし実行を強制）
                rc, text = self._run_helper(kind, helper, home, 'p1')
                self.assertEqual(rc, 1, text)
                self.assertIn('[ERROR]', text)

                # 2) PATTERN 空欄はエラー
                helper.write_bytes(orig)
                if kind == 'bat':
                    self._edit_bat(helper, {'PATTERN': ''})
                else:
                    self._edit_sh(helper, {'PATTERN': '""'})
                rc, text = self._run_helper(kind, helper, home)
                self.assertEqual(rc, 1, text)
                self.assertIn('PATTERN', text)

                # 3) 不正な OPT_* 値はエラー
                helper.write_bytes(orig)
                if kind == 'bat':
                    self._edit_bat(helper, {'OPT_PLAN': '2'})
                else:
                    self._edit_sh(helper, {'OPT_PLAN': '2'})
                rc, text = self._run_helper(kind, helper, home)
                self.assertEqual(rc, 1, text)
                self.assertIn('OPT_PLAN', text)

                # 4) 不正な KEEP_CONSOLE 値はエラー
                helper.write_bytes(orig)
                if kind == 'bat':
                    self._edit_bat(helper, {'KEEP_CONSOLE': 'maybe'})
                else:
                    self._edit_sh(helper, {'KEEP_CONSOLE': '"maybe"'})
                rc, text = self._run_helper(kind, helper, home)
                self.assertEqual(rc, 1, text)
                self.assertIn('KEEP_CONSOLE', text)

                # 5) .bat: EXTRA_ARGS の閉じていない引用符はエラー
                if kind == 'bat':
                    helper.write_bytes(orig)
                    self._edit_bat(helper, {'EXTRA_ARGS': "-JFOO='unclosed"})
                    rc, text = self._run_helper(kind, helper, home)
                    self.assertEqual(rc, 1, text)
                    self.assertIn('Unclosed quote', text)

                # 6) 対象ランナー欠損時はエラー
                helper.write_bytes(orig)
                target = out / 'run' / ('run_%s.%s' % (self.STEM, kind))
                target.unlink()
                rc, text = self._run_helper(kind, helper, home)
                self.assertEqual(rc, 1, text)
                self.assertIn('[ERROR]', text)

    @unittest.skipUnless(WINDOWS and POWERSHELL, 'Windows / PowerShell が必要です')
    def test_windows_bat_helper_double_click_keeps_console_open(self):
        # エクスプローラからのダブルクリック相当（ShellExecute）で run_*_helper.bat を起動したとき:
        #   1) perf: テスト実行完了後も PowerShell コンソールが自動で閉じず生存し続けること（KEEP_CONSOLE=auto）
        #   2) perf_manual: ダブルクリック起動でも steady 用別コンソール自動起動が動作し、完了後もメインコンソールが残ること
        #   3) KEEP_CONSOLE=0 指定時は完了後に自動終了すること
        with workdir() as td:
            home = make_jmeter(td)
            out_p = generate_stb4(td, 'dbl_perf')
            helper_p = out_p / 'run' / ('run_%s_helper.bat' % self.STEM)
            self._edit_bat(helper_p, {'PATTERN': 'p0', 'OPT_YES': '1', 'OPT_NO_ZIP': '1', 'KEEP_CONSOLE': 'auto'})
            # env.properties に JMETER_HOME を設定（ShellExecute で確実に代役 JMeter を参照させる）
            env_prop = out_p / 'props' / ('%s_env.properties' % self.STEM)
            env_prop.write_text(env_prop.read_text(encoding='utf-8') + '\nJMETER_HOME=' + core.prop_esc(str(home)) + '\n', encoding='utf-8')

            def launch_shell_execute(bat_path, extra_env=None):
                e = dict(os.environ)
                for k in ('PERF_HELPER_KEEP_CONSOLE', 'PERF_NO_STEADY_CONSOLE', 'PERF_STEADY_CONSOLE_CMD', 'FAKE_GATE'):
                    e.pop(k, None)
                e.update(extra_env or {})
                ps = "$p = Start-Process -FilePath '%s' -WindowStyle Minimized -PassThru; Write-Output $p.Id" % str(bat_path).replace("'", "''")
                r = subprocess.run([POWERSHELL, '-NoLogo', '-NoProfile', '-Command', ps],
                                   env=e, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=30)
                self.assertEqual(r.returncode, 0, _decode(r.stdout))
                return int(_decode(r.stdout).strip().splitlines()[-1])

            def is_alive(pid):
                r = subprocess.run([POWERSHELL, '-NoLogo', '-NoProfile', '-Command',
                                    'if (Get-Process -Id %d -ErrorAction SilentlyContinue) { exit 0 } else { exit 1 }' % pid],
                                   stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=15)
                return r.returncode == 0

            def kill_tree(pid):
                subprocess.run(['taskkill', '/PID', str(pid), '/T', '/F'],
                               stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15)

            # 1) perf: KEEP_CONSOLE=auto → テスト完了後もコンソールが閉じずに開いたまま残る
            pid1 = launch_shell_execute(helper_p)
            try:
                deadline = time.time() + 45
                while time.time() < deadline:
                    if list((out_p / 'results').glob('P0_*/run_summary_*.txt')) if (out_p / 'results').is_dir() else []:
                        break
                    time.sleep(0.3)
                summaries = list((out_p / 'results').glob('P0_*/run_summary_*.txt')) if (out_p / 'results').is_dir() else []
                self.assertEqual(len(summaries), 1, 'ダブルクリック起動したテストが完了していません')
                time.sleep(2.5)
                self.assertTrue(is_alive(pid1), 'ダブルクリック起動後にコンソールが勝手に閉じてしまいました')
            finally:
                kill_tree(pid1)

            # 2) perf_manual: ダブルクリック起動でも steady コンソール自動起動が動作し、完了後もメインコンソールが残る
            out_m = generate_stb4_manual(td, 'dbl_manual')
            helper_m = out_m / 'run' / ('run_%s_helper.bat' % self.STEM)
            self._edit_bat(helper_m, {'PATTERN': 'p0', 'OPT_YES': '1', 'OPT_NO_ZIP': '1', 'KEEP_CONSOLE': 'auto'})
            env_m = out_m / 'props' / ('%s_env.properties' % self.STEM)
            env_m.write_text(env_m.read_text(encoding='utf-8') + '\nJMETER_HOME=' + core.prop_esc(str(home)) + '\n', encoding='utf-8')
            rec_file = td / 'dbl_steady.jsonl'
            recorder = td / 'dbl_rec.py'
            recorder.write_text(
                'import json, os, sys\n'
                'with open(sys.argv[1], "a", encoding="utf-8") as f:\n'
                '    f.write(json.dumps({"run_id": os.environ.get("PERF_STEADY_RUN_ID", ""), '
                '"cmd": os.environ.get("PERF_STEADY_COMMAND", "")}) + "\\n")\n',
                encoding='utf-8')
            hook_cmd = '"%s" "%s" "%s"' % (sys.executable, str(recorder), str(rec_file))
            pid2 = launch_shell_execute(helper_m, extra_env={'FAKE_GATE': 'wait_ready_flow', 'PERF_STEADY_CONSOLE_CMD': hook_cmd})
            try:
                deadline = time.time() + 45
                while time.time() < deadline:
                    if list((out_m / 'results').glob('P0_*/run_summary_*.txt')) if (out_m / 'results').is_dir() else []:
                        break
                    time.sleep(0.3)
                summaries_m = list((out_m / 'results').glob('P0_*/run_summary_*.txt')) if (out_m / 'results').is_dir() else []
                self.assertEqual(len(summaries_m), 1, 'perf_manual ダブルクリック起動のテストが完了していません')
                self.assertTrue(rec_file.is_file(), 'perf_manual ダブルクリック起動時に steady 別コンソール自動起動が呼ばれませんでした')
                recs = [json.loads(ln) for ln in rec_file.read_text(encoding='utf-8').splitlines() if ln.strip()]
                self.assertEqual(len(recs), 1, recs)
                self.assertIn('steady ' + recs[0]['run_id'], recs[0]['cmd'])
                time.sleep(2.5)
                self.assertTrue(is_alive(pid2), 'perf_manual ダブルクリック起動後にコンソールが勝手に閉じてしまいました')
            finally:
                kill_tree(pid2)

            # 3) KEEP_CONSOLE=0 指定時は完了後に自動終了する
            self._edit_bat(helper_p, {'KEEP_CONSOLE': '0'})
            pid3 = launch_shell_execute(helper_p)
            try:
                deadline = time.time() + 45
                while time.time() < deadline and is_alive(pid3):
                    time.sleep(0.3)
                self.assertFalse(is_alive(pid3), 'KEEP_CONSOLE=0 なのにコンソールが終了しませんでした')
            finally:
                if is_alive(pid3):
                    kill_tree(pid3)

    @unittest.skipUnless(WINDOWS and POWERSHELL, 'Windows / PowerShell が必要です')
    def test_helper_bat_default_presets_execution_and_args(self):
        # デフォルト出力される 16 種のプリセット .bat（perf / perf_manual）について:
        #   - .bat のみ 16 種が追加され、.sh のプリセットは追加されないこと
        #   - 全 16 種が -h で意図した PATTERN と -JSEND_ONLY=... を表示すること（SFB は SF:B）
        #   - 代表プリセットを実際に引数なしで実行し、--plan / 実実行（args.txt）とも設定どおり動作すること
        presets = core.PERF['files']['run_helper_bat_presets']
        self.assertEqual(len(presets), 16)
        with workdir() as td:
            home = make_jmeter(td)
            for label, gen_fn in (('perf', generate_stb4), ('perf_manual', generate_stb4_manual)):
                out = gen_fn(td, 'preset_' + label)
                run_dir = out / 'run'
                # .sh プリセットは追加されないこと
                self.assertEqual(sorted(p.name for p in run_dir.glob('*_helper*.sh')),
                                 ['run_%s_helper.sh' % self.STEM])
                expected_bats = sorted(['run_%s_helper.bat' % self.STEM] +
                                       ['run_%s_helper_%s_%s.bat' % (self.STEM, lbl, pat) for lbl, _so, pat in presets])
                self.assertEqual(sorted(p.name for p in run_dir.glob('*_helper*.bat')), expected_bats)

                # 全 16 種で -h により設定済みコマンド（PATTERN / SEND_ONLY / p2 は MONITOR_SEC=60）を確認
                for lbl, so, pat in presets:
                    pbat = run_dir / ('run_%s_helper_%s_%s.bat' % (self.STEM, lbl, pat))
                    rc, text = self._run_helper('bat', pbat, home, '-h', cwd=td)
                    self.assertEqual(rc, 0, (label, lbl, pat, text))
                    expected_arg = '"-JSEND_ONLY=%s"' % so if ':' in so else '-JSEND_ONLY=%s' % so
                    if pat == 'p2':
                        self.assertIn('.\\run\\run_%s.bat %s %s -JMONITOR_SEC=60' % (self.STEM, pat, expected_arg),
                                      text, (label, lbl, pat, text))
                    else:
                        self.assertIn('.\\run\\run_%s.bat %s %s' % (self.STEM, pat, expected_arg),
                                      text, (label, lbl, pat, text))
                        self.assertNotIn('-JMONITOR_SEC=', text, (label, lbl, pat, text))

                # 代表 4 パターン×4 ターゲットを --plan および実実行（args.txt）で検証
                samples = [
                    ('API01', 'API01', 'p0', 'P0_SMOKE', ['API01']),
                    ('API02', 'API02', 'p1', 'P1_PEAK', ['API02']),
                    ('B', 'B', 'p2', 'P2_LONGRUN', ['API03', 'API10']),
                    ('SFB', 'SF:B', 'p3', 'P3_STEP', ['API07', 'API10']),
                ]
                for lbl, so, pat, pat_name, expected_apis in samples:
                    pbat = run_dir / ('run_%s_helper_%s_%s.bat' % (self.STEM, lbl, pat))
                    orig = pbat.read_bytes()
                    # 1) --plan 実行
                    self._edit_bat(pbat, {'OPT_PLAN': '1'})
                    rc, text = self._run_helper('bat', pbat, home, cwd=td)
                    self.assertEqual(rc, 0, (label, lbl, pat, text))
                    self.assertIn(pat_name, text)
                    self.assertIn('SEND_ONLY=%s' % so, text)
                    if pat == 'p2':
                        self.assertIn('MONITOR_SEC=60 [-J]', text, (label, lbl, pat, text))
                    else:
                        self.assertNotIn('MONITOR_SEC=60', text, (label, lbl, pat, text))
                    for api_id in expected_apis:
                        self.assertIn(api_id, text)
                    # 2) 実実行（args.txt で JMeter への -JSEND_ONLY= / p2 は -JMONITOR_SEC=60 受け渡しを確認）
                    pbat.write_bytes(orig)
                    self._edit_bat(pbat, {'OPT_YES': '1', 'OPT_NO_ZIP': '1', 'OPT_NO_WARMUP': '1'})
                    before = set(p.name for p in (out / 'results').iterdir()) if (out / 'results').is_dir() else set()
                    rc, text = self._run_helper('bat', pbat, home, cwd=td)
                    self.assertEqual(rc, 0, (label, lbl, pat, text))
                    after = set(p.name for p in (out / 'results').iterdir())
                    created = sorted(after - before)
                    self.assertEqual(len(created), 1, created)
                    run_id = created[0]
                    self.assertTrue(run_id.startswith(pat.upper() + '_'), run_id)
                    j_args = (out / 'results' / run_id / 'args.txt').read_text(encoding='utf-8').splitlines()
                    self.assertIn('-JSEND_ONLY=' + so, j_args, (label, lbl, pat, j_args))
                    if pat == 'p2':
                        self.assertIn('-JMONITOR_SEC=60', j_args, (label, lbl, pat, j_args))
                    else:
                        self.assertFalse(any(a.startswith('-JMONITOR_SEC=') for a in j_args), (label, lbl, pat, j_args))


if __name__ == '__main__':
    unittest.main()
