"""jmeter_report.ps1（JMeter の実行結果 → Excel レポート）のテスト。

合成した結果フォルダ（standard 構成 / perf 構成）からレポートを作り、xlsx の構造・統計値・判定・説明書を確認する。
PowerShell が無い環境では skip（Windows PowerShell 5.1 / PowerShell 7）。
"""
import base64
import json
import math
import os
import random
import re
import subprocess
import unittest
import xml.dom.minidom
import xml.etree.ElementTree as ET
import zipfile

from support import POWERSHELL, ROOT, workdir

REPORT = ROOT / 'jmeter_report.ps1'
GUIDE = ROOT / 'docs' / 'JMeter_Report_Metrics_Guide.xlsx'
GUIDE_B64 = ROOT / 'docs' / 'JMeter_Report_Metrics_Guide_base64.txt'
NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
T0 = 1794200000000
JTL_HEAD = ('timeStamp,elapsed,label,responseCode,responseMessage,threadName,dataType,success,failureMessage,'
            'bytes,sentBytes,grpThreads,allThreads,URL,Latency,IdleTime,Connect')


# jmeter_report.ps1 を実行し、(終了コード, 出力) を返す
def run_report(*args):
    cmd = [POWERSHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(REPORT)] + [str(a) for a in args]
    result = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=600)
    try:
        out = result.stdout.decode('utf-8')
    except UnicodeDecodeError:
        out = result.stdout.decode('cp932', errors='replace')
    return result.returncode, out


def pct(values, p):
    """JMeter の HTML レポート（commons-math の Percentile）と同じ算出方法。"""
    a = sorted(values)
    n = len(a)
    pos = p * (n + 1) / 100.0
    if pos < 1:
        return float(a[0])
    if pos >= n:
        return float(a[-1])
    f = math.floor(pos)
    return a[int(f) - 1] + (pos - f) * (a[int(f)] - a[int(f) - 1])


# CSV の 1 フィールド（, " 改行を含む値は "..." で囲む）
def csv_field(s):
    s = str(s)
    return '"' + s.replace('"', '""') + '"' if any(c in s for c in ',"\n\r') else s


class Book:
    """xlsx の各シートのセルの値（共有文字列を展開）を読む。"""

    def __init__(self, path):
        self.zip = zipfile.ZipFile(str(path))
        sst = ET.fromstring(self.zip.read('xl/sharedStrings.xml'))
        self.strings = [''.join(t.text or '' for t in si.iter('{%s}t' % NS['m'])) for si in sst.findall('m:si', NS)]
        wb = ET.fromstring(self.zip.read('xl/workbook.xml'))
        self.names = [s.get('name') for s in wb.find('m:sheets', NS)]

    def xml(self, name):
        return self.zip.read('xl/worksheets/sheet%d.xml' % (self.names.index(name) + 1)).decode('utf-8')

    def cells(self, name):
        root = ET.fromstring(self.xml(name))
        out = {}
        for c in root.iter('{%s}c' % NS['m']):
            v = c.find('m:v', NS)
            if v is None:
                continue
            out[c.get('r')] = self.strings[int(v.text)] if c.get('t') == 's' else float(v.text)
        return out

    def rows(self, name):
        rows = {}
        for ref, v in self.cells(name).items():
            m = re.match(r'([A-Z]+)(\d+)$', ref)
            rows.setdefault(int(m.group(2)), {})[m.group(1)] = v
        return rows

    def text(self, name):
        return '\n'.join(str(v) for v in self.cells(name).values())


ALL_SHEETS = ['サマリー', 'API別統計', '時系列', '周期・スパイク分析', '応答時間分布', 'エラー分析', '送信量判定', 'ステージ別', '1分値推移', 'ログ分析', '試験情報']
# (シート, サマリーの「シートの構成」の項目, そのシートの見出し): 見出しを出力した場合だけ、目次に項目が載る
TOC_ITEMS = [('API別統計', '応答時間の内訳', '応答時間の内訳（平均）'),
             ('API別統計', 'スレッドグループ別', 'スレッドグループ（JTL のスレッド名から集計）'),
             ('時系列', 'API 別の平均応答時間の推移', 'API 別の平均応答時間（ms）'),
             ('エラー分析', 'エラーの種類別', 'エラーの種類別（件数の多い順）'),
             ('エラー分析', 'エラーの例', 'エラーの例（JTL'),
             ('エラー分析', 'エラーの詳細', 'エラーの詳細（'),
             ('送信量判定', '評価区間以外の区間', '評価区間以外の区間（参考: 総合計）'),
             ('1分値推移', '評価区間の 1 分値の安定性', '対象の分数'),
             ('ログ分析', 'summariser', 'summariser（JMeter が'),
             ('ログ分析', 'PERF ログ', 'PERF のログ'),
             ('ログ分析', 'テスト終了のログ', 'テスト終了のログ（'),
             ('試験情報', '実行時のプロパティ', '実行時のプロパティ（-J'),
             ('試験情報', '読み込んだプロパティファイル', '読み込んだプロパティファイル（-q）'),
             ('試験情報', '区間時刻表', '区間時刻表（perf_windows）'),
             ('試験情報', '実行計画', '実行計画（perf_plan）'),
             ('試験情報', '区間別の HTML レポート', '区間別の HTML レポートを作るコマンド')]
# (シート, 説明文に出てくる語, そのシートの見出し)
DESC_ITEMS = [('ログ分析', 'summariser', 'summariser（JMeter が'), ('ログ分析', 'PERF', 'PERF のログ'),
              ('試験情報', '実行計画', '実行計画（perf_plan）'), ('試験情報', '区間時刻表', '区間時刻表（perf_windows）'),
              ('試験情報', '実行時のプロパティ', '実行時のプロパティ（-J'), ('エラー分析', 'エラーの例', 'エラーの例（JTL')]


# シートの見出し（1 行目）
def rows_title(book, name):
    return str(book.rows(name)[1]['B'])


# 日時（yyyy/mm/dd hh:mm:ss）の表示に必要な幅（Excel の列幅の単位。結合したセルは列の幅の合計）。日時の文字列の幅は
# 約 18.3（Meiryo UI 10pt）で、余裕が無いと、表示倍率・画面の拡大率によって Excel が「########」と表示する
DT_MIN_WIDTH = 20


# セル番地（例: AB12）→ 列番号（1 始まり）
def col_index(ref):
    return sum((ord(ch) - 64) * 26 ** i for i, ch in enumerate(reversed(re.match(r'[A-Z]+', ref).group(0))))


def date_cell_widths(book, name):
    """シートの日時のセル（表示形式に yyyy を含む、値のあるセル）ごとの [(セル番地, 表示に使える幅)]。結合したセルは列の幅の合計。"""
    styles = ET.fromstring(book.zip.read('xl/styles.xml'))
    fmts = dict((int(f.get('numFmtId')), f.get('formatCode')) for f in styles.iter('{%s}numFmt' % NS['m']))
    xfs = [int(x.get('numFmtId')) for x in styles.find('m:cellXfs', NS).findall('m:xf', NS)]
    root = ET.fromstring(book.xml(name))
    widths = {}
    for col in root.iter('{%s}col' % NS['m']):
        for c in range(int(col.get('min')), int(col.get('max')) + 1):
            widths[c] = float(col.get('width'))
    merges = dict(m.get('ref').split(':') for m in root.iter('{%s}mergeCell' % NS['m']))
    out = []
    for c in root.iter('{%s}c' % NS['m']):
        if c.find('m:v', NS) is None or c.get('t') or 'yyyy' not in fmts.get(xfs[int(c.get('s', '0'))], ''):
            continue
        ref = c.get('r')
        out.append((ref, sum(widths.get(k, 8.09) for k in range(col_index(ref), col_index(merges.get(ref, ref)) + 1))))
    return out


# ブック内のすべてのグラフのタイトル・系列名
def chart_titles(book):
    out = []
    for name in book.zip.namelist():
        if name.startswith('xl/charts/chart'):
            out.extend(re.findall(r'<a:t>([^<]*)</a:t>', book.zip.read(name).decode('utf-8')))
    return '\n'.join(out)


def write_standard(folder):
    """standard 構成の結果フォルダ（run コマンドの出力と同じファイル）を作る。"""
    rnd = random.Random(42)
    labels = ['API01_ログイン(POST JSON)', 'API02_検索, 一覧(GET)']
    samples = []
    for i in range(600):
        lb = labels[i % 2]
        el = int(rnd.lognormvariate(5.0 if i % 2 == 0 else 5.6, 0.4))
        ok = not (i % 2 == 1 and rnd.random() < 0.08)
        samples.append({'ts': T0 + i * 150 + rnd.randint(0, 40), 'el': el, 'lb': lb, 'ok': ok, 'th': 'TG 1-%d' % (i % 5 + 1)})
    folder.mkdir(parents=True)
    lines = [JTL_HEAD]
    for s in samples:
        fm = '' if s['ok'] else 'Test failed: code expected something using /\n\n****** received  : [[[5]]]00\n\n/'
        rc, rm = ('200', 'OK') if s['ok'] else ('500', 'Internal Server Error, "x"')
        lines.append(','.join(csv_field(x) for x in [s['ts'], s['el'], s['lb'], rc, rm, s['th'], 'text', str(s['ok']).lower(), fm,
                                                       700, 300, 5, 5, 'http://127.0.0.1/a', max(0, s['el'] - 3), 0, 0]))
    (folder / 'result.jtl').write_text('\n'.join(lines) + '\n', encoding='utf-8', newline='')
    (folder / 'result_all.jtl').write_text('\n'.join([lines[0]] + lines[:0:-1]) + '\n', encoding='utf-8', newline='')
    api = ['日時\t結果\tステータス\t応答時間ms\t受信バイト\tラベル\tリクエスト\tスレッド\tメッセージ']
    for s in samples:
        api.append('2026-11-08 10:00:00.000\t%s\t%s\t%d\t700\t%s\tGET http://127.0.0.1/a\t%s\t%s' % (
            'OK' if s['ok'] else 'NG', '200' if s['ok'] else '500', s['el'], s['lb'], s['th'], 'OK' if s['ok'] else 'Internal Server Error / 検証: NG'))
        if not s['ok']:
            api.append('\t[REQUEST] GET http://127.0.0.1/a')
            api.append('\t[RESPONSE] {"error": "x"}')
    ng = sum(1 for s in samples if not s['ok'])
    api.append('# ==== テスト終了: 合計=%d 成功=%d 失敗=%d 経過秒=90' % (len(samples), len(samples) - ng, ng))
    (folder / 'api_result.log').write_text('\n'.join(api) + '\n', encoding='utf-8', newline='')
    log = ['2026-11-08 10:00:00,001 INFO o.a.j.JMeter: Setting JMeter property: THREADS=5',
           '2026-11-08 10:00:00,002 INFO o.a.j.JMeter: Version 5.6.3',
           '2026-11-08 10:00:00,003 INFO o.a.j.JMeter: java.version=17.0.11',
           '2026-11-08 10:00:00,004 INFO o.a.j.JMeter: file.encoding=MS932',
           '2026-11-08 10:00:01,000 INFO o.a.j.s.SaveService: Loading file: C:\\work\\api_test.jmx',
           '2026-11-08 10:00:02,000 WARN o.a.j.p.h.s.HTTPSamplerBase: Existing CookieManager [任意] クッキー管理 superseded by [任意] クッキー管理',
           '2026-11-08 10:00:02,001 INFO o.a.j.e.J.[任意] API03 後処理 (JSR223 PostProcessor): 注文番号=ORD1 / ステータス=200',
           '2026-11-08 10:00:30,000 INFO o.a.j.r.Summariser: summary +    300 in 00:00:30 =   10.0/s Avg:   200 Min:    50 Max:   900 Err:     5 (1.67%) Active: 5 Started: 5 Finished: 0',
           '2026-11-08 10:01:30,000 INFO o.a.j.r.Summariser: summary =    600 in 00:01:30 =    6.7/s Avg:   210 Min:    40 Max:   990 Err:    %d (%.2f%%)' % (ng, ng * 100.0 / len(samples)),
           '2026-11-08 10:01:31,000 INFO o.a.j.e.StandardJMeterEngine: Notifying test listeners of end of test']
    (folder / 'jmeter.log').write_bytes(('\r\n'.join(log) + '\r\n').encode('cp932'))
    stats = {}
    for name in labels + ['Total']:
        sub = [s for s in samples if name == 'Total' or s['lb'] == name]
        stats[name] = {'transaction': name, 'sampleCount': len(sub), 'errorCount': sum(1 for s in sub if not s['ok'])}
    (folder / 'report').mkdir()
    (folder / 'report' / 'statistics.json').write_text(json.dumps(stats, ensure_ascii=False), encoding='utf-8')
    return samples


def write_perf(folder, run_id='P3_TEST'):
    """perf 構成の結果フォルダ（集計 CSV なし: JTL・区間時刻表・実行計画から送信量を判定する）を作る。"""
    folder.mkdir(parents=True)
    wins = [(1, 'RAMP', 0, 20, 1.0, 1.0), (1, 'EVAL', 20, 80, 1.0, 1.0), (2, 'TRANS', 80, 90, 1.0, 1.5), (2, 'EVAL', 90, 150, 1.5, 1.5)]
    w = ['\ufeffSTAGE_NO,PHASE,FACTOR_M_START,FACTOR_M_END,FACTOR_B_START,FACTOR_B_END,START,END,DURATION_SEC,START_MS,END_MS,REPORT_START_DATE,REPORT_END_DATE']
    for st, ph, a, b, f0, f1 in wins:
        w.append('%d,%s,%.4f,%.4f,%.4f,%.4f,2026/11/08 10:%02d:%02d,2026/11/08 10:%02d:%02d,%d,%d,%d,x,y' % (
            st, ph, f0, f1, f0, f1, a // 60, a % 60, b // 60, b % 60, b - a, T0 + a * 1000, T0 + b * 1000))
    (folder / ('perf_windows_%s.csv' % run_id)).write_text('\r\n'.join(w) + '\r\n', encoding='utf-8')
    plan = ['==================== 性能試験 実行計画 ====================',
            'パターン          : P3_STEP（高負荷・段階増加）  (PATTERN=P3)',
            '負荷倍率（段階）  : 1.0000,1.5000',
            'Ramp-Up           : 20 秒 ／ 段階間Ramp-Up: 10 秒 ／ 定常(各段階): 60 秒（うち安定待ち 0 秒）',
            '総実行時間        : 150 秒 (0:02:30)',
            '計測APIの呼出方式 : independent ／ 背景負荷の倍率: follow',
            '  API01_IN_計測_照会                 [計測/IN] 100%=   2.0000件/s(     7200件/時)  最大倍率時=   3.0000件/s  スレッド=11[自動]  1スレッドの送信間隔(最大倍率時)=3.67秒',
            '  API02_SF_背景_試算                 [背景/SF] 100%=   1.0000件/s(     3600件/時)  最大倍率時=   1.5000件/s  スレッド=6[自動]  1スレッドの送信間隔(最大倍率時)=4.00秒']
    (folder / ('perf_plan_%s.txt' % run_id)).write_text('\n'.join(plan) + '\n', encoding='utf-8')
    rows = [JTL_HEAD.replace(',URL', '') + ',"API_ID","CONTAINER","CATEGORY","STAGE_NO","PHASE","TARGET_FACTOR"']
    rnd = random.Random(7)
    # API01 は目標どおり（2 件/秒 → 3 件/秒）、API02 はステージ 2 で目標 1.5 件/秒に対して 1 件/秒（NG）
    for api, lab, cont, cat, rates in (('API01', 'API01_IN_計測_照会', 'IN', '計測', (2, 3)), ('API02', 'API02_SF_背景_試算', 'SF', '背景', (1, 1))):
        for st, ph, a, b, f0, f1 in wins:
            rate = rates[0] if st == 1 else rates[1]
            for k in range((b - a) * rate):
                ts = T0 + a * 1000 + int(k * 1000 / rate)
                el = int(rnd.lognormvariate(5.2 if st == 1 else 5.8, 0.3))
                if api == 'API02' and st == 2:
                    el = int(rnd.gauss(3900, 40))   # 1 スレッドの送信間隔（4.00 秒）に近い → スレッド数の不足で送れない
                rows.append(','.join(str(x) for x in [ts, el, lab, 200, 'OK', 'TG_%s 1-1' % api, 'text', 'true', '', 196, 300, 3, 6, el, 0, 0,
                                                      api, cont, cat, st, ph, '%.4f' % f1]))
    (folder / ('result_%s.jtl' % run_id)).write_text('\n'.join(rows) + '\n', encoding='utf-8', newline='')


def write_perf_chain(folder, run_id='P1_CHAIN'):
    """perf 構成・連続実行モード（MEAS_MODE=chain）の結果フォルダ（集計 CSV なし）。JMeter 5.6.3 の実際の出力と同じ形の、
    API名に空白があるラベル・応答の無い例外（URL の置換されていない変数）・shutdown での停止のログと、結果フォルダで後から実行した
    jmeter -g（区間別 HTML レポートの作成。-j なし）が作った jmeter.log を置く。"""
    folder.mkdir(parents=True)
    wins = [(1, 'RAMP', 0, 10), (1, 'EVAL', 10, 70)]
    w = ['\ufeffSTAGE_NO,PHASE,FACTOR_M_START,FACTOR_M_END,FACTOR_B_START,FACTOR_B_END,START,END,DURATION_SEC,START_MS,END_MS,REPORT_START_DATE,REPORT_END_DATE']
    for st, ph, a, b in wins:
        w.append('%d,%s,1.0000,1.0000,1.0000,1.0000,2026/11/08 10:%02d:%02d,2026/11/08 10:%02d:%02d,%d,%d,%d,x,y' % (
            st, ph, a // 60, a % 60, b // 60, b % 60, b - a, T0 + a * 1000, T0 + b * 1000))
    (folder / ('perf_windows_%s.csv' % run_id)).write_text('\r\n'.join(w) + '\r\n', encoding='utf-8')
    # (ラベル, 区分, 集計グループ, 100% 時の件/秒, スレッド数の表示, 算出, 1 スレッドの送信間隔（秒。M00 で送信する API は 0）)
    apis = [('API01_IN_計測_照会 A', '計測', 'IN', 2.0, 'M00で実行(4)', 'M00で実行', 0.0),
            ('API02_IN_計測_更新', '計測', 'IN', 2.0, 'M00で実行(4)', 'M00で実行', 0.0),
            ('API03_SF_背景_試算 B', '背景', 'SF', 1.0, '2', '自動', 2.0),
            ('API04_SF_背景_変数', '背景', 'SF', 1.0, '2', '自動', 2.0)]
    plan = ['==================== 性能試験 実行計画 ====================',
            'パターン          : P1_PEAK（ピーク負荷）  (PATTERN=P1)',
            '負荷倍率（段階）  : 1.0000',
            'Ramp-Up           : 10 秒 ／ 段階間Ramp-Up: 300 秒 ／ 定常(各段階): 60 秒（うち安定待ち 0 秒）',
            '総実行時間        : 70 秒 (0:01:10)',
            '計測APIの呼出方式 : chain ／ 背景負荷の倍率: follow']
    for lab, cat, cont, tps, th, mode, iv in apis:
        # S01 と同じ書式（ラベルは 34 文字に左寄せ）
        plan.append('  %-34s [%s/%s] 100%%=%9.4f件/s(%9.0f件/時)  最大倍率時=%9.4f件/s  スレッド=%s[%s]  1スレッドの送信間隔(最大倍率時)=%.2f秒'
                    % (lab, cat, cont, tps, tps * 3600, tps, th, mode, iv))
    plan += ['  M00（連続実行モード）スレッド=4  1反復で API01→API02 を順に送信', '============================================================']
    (folder / ('perf_plan_%s.txt' % run_id)).write_text('\n'.join(plan) + '\n', encoding='utf-8')
    rows = [JTL_HEAD.replace(',URL', '') + ',"API_ID","CONTAINER","CATEGORY","STAGE_NO","PHASE","TARGET_FACTOR"']
    # 評価区間の件/秒: 連続実行の API01・API02 は 1.5（目標 2 → NG。応答は速い）、API03 は 0.8（目標 1 → NG。応答時間が送信間隔 2 秒に近い）、
    # API04 は 1（OK）。API04 の立ち上がりの 3 件は、URL の置換されていない変数による送信前の例外（応答なし。perf 構成の
    # 共通_応答コード検証が失敗のメッセージを付ける）
    for (lab, cat, cont, tps, th, mode, iv), rate, el in zip(apis, (1.5, 1.5, 0.8, 1.0), (120, 130, 1950, 100)):
        api = lab[:5]
        thread = 'TG_M00_計測_連続実行モード[IN] 1-1' if mode == 'M00で実行' else 'TG_%s_%s_x[%s] 1-1' % (api, cat, cont)
        for st, ph, a, b in wins:
            r = 1.0 if ph == 'RAMP' else rate
            for k in range(int((b - a) * r)):
                ts = T0 + a * 1000 + int(k * 1000 / r)
                if api == 'API04' and ph == 'RAMP' and k < 3:
                    fields = [ts, 0, lab, 'Non HTTP response code: java.net.URISyntaxException',
                              'Non HTTP response message: Illegal character in query at index 30: http://127.0.0.1/x?v=${V}', thread, 'text',
                              'false', 'HTTPステータスが2xx以外', 2600, 0, 1, 9, 0, 0, 0, api, cont, cat, st, ph, '1.0000']
                else:
                    fields = [ts, el, lab, 200, 'OK', thread, 'text', 'true', '', 196, 300, 1, 9, el, 0, 0, api, cont, cat, st, ph, '1.0000']
                rows.append(','.join(csv_field(x) for x in fields))
    (folder / ('result_%s.jtl' % run_id)).write_text('\n'.join(rows) + '\n', encoding='utf-8', newline='')
    # 試験のログ（実行スクリプトの -j）。JMeter 5.6.3 が shutdown.sh / shutdown.cmd（Shutdown コマンド）を受け取ったときの行を含む
    log = ['2026-11-08 10:00:00,001 INFO o.a.j.JMeter: Version 5.6.3',
           '2026-11-08 10:00:00,002 INFO o.a.j.JMeter: java.version=17.0.11',
           '2026-11-08 10:00:00,003 INFO o.a.j.JMeter: Setting JMeter property: HOST=perf-target.test',
           '2026-11-08 10:00:01,000 INFO o.a.j.s.SaveService: Loading file: C:\\work\\perf.jmx',
           '2026-11-08 10:01:10,000 INFO o.a.j.JMeter: Command: Shutdown received from /127.0.0.1',
           '2026-11-08 10:01:10,001 INFO o.a.j.t.JMeterThread: Stopping: TG_M00_計測_連続実行モード[IN] 1-1',
           '2026-11-08 10:01:12,000 INFO o.a.j.e.StandardJMeterEngine: Notifying test listeners of end of test']
    run_log = folder / ('jmeter_%s.log' % run_id)
    run_log.write_bytes(('\r\n'.join(log) + '\r\n').encode('cp932'))
    # 結果フォルダで後から実行した jmeter -g のログ（試験のログより新しい）
    report_log = folder / 'jmeter.log'
    report_log.write_bytes(b'2026-11-08 11:00:00,001 INFO o.a.j.JMeter: Version 5.6.3\r\n'
                           b'2026-11-08 11:00:00,002 INFO o.a.j.JMeter: Setting JMeter property: HOST=report-only.test\r\n'
                           b'2026-11-08 11:00:00,003 INFO o.a.j.JMeter: Setting JMeter property: jmeter.reportgenerator.start_date=20261108100010\r\n')
    st = run_log.stat()
    os.utime(str(report_log), (st.st_atime + 60, st.st_mtime + 60))


def write_perf_manual(folder, run_id, steady):
    """perf_manual 構成（定常稼働への移行を人が判断する）の結果フォルダ（集計 CSV なし）。steady=True は定常稼働の指示を T0 の 30 秒後に
    受け付けて評価区間（EVAL）60 秒の後に終わった試験、False は指示が無いまま、指示を待つ上限で終わった試験（評価区間が無い）。"""
    folder.mkdir(parents=True)
    wins = [(1, 'RAMP', 0, 10), (1, 'SETTLE', 10, 30)] + ([(1, 'EVAL', 30, 90)] if steady else [])
    w = ['﻿STAGE_NO,PHASE,FACTOR_M_START,FACTOR_M_END,FACTOR_B_START,FACTOR_B_END,START,END,DURATION_SEC,START_MS,END_MS,REPORT_START_DATE,REPORT_END_DATE']
    for st, ph, a, b in wins:
        w.append('%d,%s,1.0000,1.0000,1.0000,1.0000,2026/11/08 10:%02d:%02d,2026/11/08 10:%02d:%02d,%d,%d,%d,x,y' % (
            st, ph, a // 60, a % 60, b // 60, b % 60, b - a, T0 + a * 1000, T0 + b * 1000))
    (folder / ('perf_windows_%s.csv' % run_id)).write_text('\r\n'.join(w) + '\r\n', encoding='utf-8')
    # S01 の実行計画（総実行時間は定常稼働の指示の後に決まる）。指示を受け付けた場合は C01 が確定した総実行時間と区間を追記する
    plan = ['==================== 性能試験 実行計画 ====================',
            'パターン          : P1_PEAK（ピーク負荷）  (PATTERN=P1)',
            '負荷倍率（段階）  : 1.0000',
            'Ramp-Up           : 10 秒 ／ 段階間Ramp-Up: 300 秒 ／ 定常(各段階): 60 秒（うち安定待ち 300 秒）',
            '定常稼働への移行  : 人が判断します（perf_manual）。Ramp-Up の後は 1 段目の負荷のまま定常稼働の指示（実行スクリプトの steady）を最大 20 秒'
            '（STARTUP_WAIT_SEC）待ち、指示の時刻からステージ1 の評価区間（EVAL）を始めます',
            '総実行時間        : 定常稼働の指示の後に決まります（Ramp-Up 10 秒 ＋ 指示を待つ時間（最大 20 秒）＋ 指示の後 60 秒。最長 120 秒 (0:02:00)）',
            '計測APIの呼出方式 : independent ／ 背景負荷の倍率: follow',
            '  API01_IN_計測_照会                 [計測/IN] 100%=   2.0000件/s(     7200件/時)  最大倍率時=   2.0000件/s  スレッド=8[自動]  1スレッドの送信間隔(最大倍率時)=4.00秒',
            '============================================================']
    if steady:
        plan += ['--- 定常稼働の指示（2026/11/08 10:00:30 に受け付け（2026-11-08 10:00:29 tester@pc01）） ---',
                 '総実行時間        : 90 秒 (0:01:30)（T0 2026/11/08 10:00:00 ～ 終了予定 2026/11/08 10:01:30）',
                 '--- 区間（T0 からの経過。確定） ---',
                 '  ステージ1 RAMP         0～     10秒 (0:00:00～0:00:10)  計測倍率 0.000→1.000  背景倍率 0.000→1.000',
                 '  ステージ1 SETTLE      10～     30秒 (0:00:10～0:00:30)  計測倍率 1.000→1.000  背景倍率 1.000→1.000',
                 '  ステージ1 EVAL        30～     90秒 (0:00:30～0:01:30)  計測倍率 1.000→1.000  背景倍率 1.000→1.000',
                 '============================================================']
    (folder / ('perf_plan_%s.txt' % run_id)).write_text('\n'.join(plan) + '\n', encoding='utf-8')
    rows = [JTL_HEAD.replace(',URL', '') + ',"API_ID","CONTAINER","CATEGORY","STAGE_NO","PHASE","TARGET_FACTOR"']
    for st, ph, a, b in wins:
        for k in range((b - a) * 2):
            ts = T0 + a * 1000 + k * 500
            rows.append(','.join(str(x) for x in [ts, 150, 'API01_IN_計測_照会', 200, 'OK', 'TG_API01 1-1', 'text', 'true', '', 196, 300, 8, 8, 150, 0, 0,
                                                  'API01', 'IN', '計測', st, ph, '1.0000']))
    (folder / ('result_%s.jtl' % run_id)).write_text('\n'.join(rows) + '\n', encoding='utf-8', newline='')


def write_spike(folder, mode, minutes=8, sf_threads=10, sf_interval=2.0):
    """周期・スパイク分析の合成データ（JTL に Latency・Connect・threadName・CONTAINER の列。集計グループ IN・SF・約 20 件/秒）。
    応答時間は約 220 ms。スレッドは Ramp-Up 40 秒の間にばらばらに開始し、2 秒ごとに送信する。接続は 60 秒で作り直す
    （props の httpclient4.time_to_live=60000。jmeter.log の Loading additional properties from で読む）。
      server: 毎分 17.0～17.8 秒に IN の API のサーバの処理が止まる（処理中・到着した要求は停止の終わりまで待つ）
      ttl   : 接続の作り直し（新規接続）のたびに、接続の確立に 700 ms かかる（スレッドごとに約 60 秒ごと。時刻はスレッドごとに異なる）
      client: 毎分 17.0～17.8 秒に JMeter が止まる（すべてのスレッドが開始できず、処理中のリクエストの応答時間が 800 ms 伸びる）
    sf_threads・sf_interval: SF の API のスレッド数・送信の間隔（秒）。少なくすると、スパイク中の SF の件数が少なく判定できない"""
    folder.mkdir(parents=True)
    rnd = random.Random(11)
    t0 = T0 - (T0 % 60000) + 3000
    apis = [('API01', 'API01_IN_計測_照会', 'IN', '計測', 20), ('API02', 'API02_IN_計測_更新', 'IN', '計測', 10), ('API03', 'API03_SF_背景_試算', 'SF', '背景', sf_threads)]
    dur = minutes * 60.0
    out = []
    for api, lab, cont, cat, th in apis:
        iv = sf_interval if cont == 'SF' else 2.0
        for t in range(th):
            start = rnd.uniform(0, 40)
            born = None
            k = 0
            while True:
                ts = start + k * iv + rnd.uniform(-0.05, 0.05)
                k += 1
                if ts >= dur:
                    break
                el = rnd.lognormvariate(math.log(220), 0.08)
                con = 0
                if born is None or ts - born >= 60.0:
                    born = ts
                    con = 700 if mode == 'ttl' else rnd.randint(8, 14)
                    el += con
                lat = el - 3
                abs_s = t0 / 1000.0 + ts
                st = abs_s - (abs_s % 60) + 17.0
                if mode == 'server' and cont == 'IN' and st - el / 1000.0 <= abs_s < st + 0.8:
                    add = (st + 0.8 - max(abs_s, st)) * 1000
                    el += add
                    lat += add
                if mode == 'client':
                    if st <= abs_s < st + 0.8:
                        ts += (st + 0.8 - abs_s) + rnd.uniform(0, 0.03)
                    elif abs_s < st < abs_s + el / 1000.0:
                        el += 800
                        lat += 800
                out.append((int(t0 + ts * 1000), int(el), lab, 'TG_%s 1-%d' % (api, t + 1), th, int(lat), int(con), api, cont, cat))
    out.sort(key=lambda s: s[0] + s[1])
    rows = [JTL_HEAD.replace(',URL', '') + ',"API_ID","CONTAINER","CATEGORY"']
    for ts, el, lab, tn, th, lat, con, api, cont, cat in out:
        rows.append(','.join(str(x) for x in [ts, el, lab, 200, 'OK', tn, 'text', 'true', '', 196, 300, th, 40, lat, 0, con, api, cont, cat]))
    (folder / 'result.jtl').write_text('\n'.join(rows) + '\n', encoding='utf-8', newline='')
    props = folder / 'env.properties'
    props.write_text('httpclient4.time_to_live=60000\nsummariser.interval=30\n', encoding='utf-8')
    log = ['2026-11-08 10:00:00,001 INFO o.a.j.JMeter: Version 5.6.3',
           '2026-11-08 10:00:00,002 INFO o.a.j.JMeter: Loading additional properties from: %s' % props]
    (folder / 'jmeter.log').write_text('\r\n'.join(log) + '\r\n', encoding='utf-8')
    return out


@unittest.skipUnless(POWERSHELL, 'PowerShell がありません')
# jmeter_report.ps1 が作る Excel レポート・説明書の構造と数値を確かめる（PowerShell が無い場合は skip）
class ReportTests(unittest.TestCase):
    def check_package(self, path):
        with zipfile.ZipFile(str(path)) as z:
            for name in z.namelist():
                if name.endswith('.xml') or name.endswith('.rels'):
                    xml.dom.minidom.parseString(z.read(name))   # 整形式であること
            for name in z.namelist():
                if not name.startswith('xl/worksheets/sheet'):
                    continue
                text = z.read(name).decode('utf-8')
                # 結合セルが重ならないこと（重なると Excel が修復の対象にする）
                cells = set()
                for ref in re.findall(r'<mergeCell ref="([A-Z]+\d+:[A-Z]+\d+)"/>', text):
                    a, b = ref.split(':')
                    ca, ra = re.match(r'([A-Z]+)(\d+)', a).groups()
                    cb, rb = re.match(r'([A-Z]+)(\d+)', b).groups()
                    col = lambda s: sum((ord(ch) - 64) * 26 ** i for i, ch in enumerate(reversed(s)))
                    for r in range(int(ra), int(rb) + 1):
                        for c in range(col(ca), col(cb) + 1):
                            self.assertNotIn((r, c), cells, '%s: 結合セルの重なり %s' % (name, ref))
                            cells.add((r, c))
                # フッターの文字の大きさ（&9）の直後に数字が続かないこと（&91 = 91pt になる）
                self.assertIsNone(re.search(r'&amp;9[0-9]', text), name)

    def check_consistency(self, book):
        """レポートの目次・説明文・参照先が、そのレポートに実際に出力した内容と合っていること。"""
        texts = dict((name, book.text(name)) for name in book.names)
        whole = '\n'.join(texts.values())
        # サマリーの「シートの構成」: 並びはブックのシートと同じ
        rows = book.rows('サマリー')
        top = [r for r, cells in rows.items() if cells.get('B') == 'シートの構成'][0]
        toc = dict((rows[r]['B'], rows[r].get('E', '')) for r in rows if r > top + 1 and 'B' in rows[r])
        self.assertEqual(list(toc), book.names[1:])
        self.assertTrue(all(toc.values()), toc)
        # 目次の項目は、そのシートに見出しがある場合だけ載る（出力していない内容を目次に書かない）
        for sheet, item, heading in TOC_ITEMS:
            if sheet not in book.names:
                continue
            self.assertEqual(item in toc[sheet], heading in texts[sheet], '%s: 目次「%s」と見出し「%s」' % (sheet, item, heading))
        # 各シートの説明文（3 行目）も、出力した内容だけを挙げる
        for sheet, word, heading in DESC_ITEMS:
            desc = str(book.rows(sheet).get(3, {}).get('B', ''))
            self.assertEqual(word in desc, heading in texts[sheet], '%s: 説明文の「%s」と見出し「%s」' % (sheet, word, heading))
        self.assertEqual('スレッド数' in rows_title(book, '時系列'), '同時に動いているスレッド数' in chart_titles(book), '時系列の見出しとグラフ')
        # このレポートに無いシートを、本文から参照しない
        for name in ALL_SHEETS:
            if name not in book.names:
                self.assertNotIn(name + 'シート', whole)
                self.assertNotIn('「' + name + '」', whole)
        # 丸数字などの番号（凡例・一覧に無い番号の参照）を出力しない
        self.assertIsNone(re.search('[①-⓿❶-➓㉑-㉟㊱-㊿]', whole))
        return toc

    def check_view(self, book):
        """Excel で開いたときの表示を確かめる。戻り値は {シート: 日時のセルの数}。
        - 時系列: ウィンドウ枠を固定しない（グラフが表の上にあるため、表の見出し行で固定するとグラフ全体が固定範囲になり、
          スクロールしても下の表だけが動いてグラフ全体を確認できない）
        - 日時の列: 「########」と表示されない幅（DT_MIN_WIDTH 以上）"""
        self.assertEqual(re.findall(r'<pane\b[^>]*>', book.xml('時系列')), [], '時系列のウィンドウ枠を固定しない')
        counts = {}
        for name in book.names:
            for ref, width in date_cell_widths(book, name):
                self.assertGreaterEqual(width, DT_MIN_WIDTH, '%s!%s: 日時の列の幅' % (name, ref))
                counts[name] = counts.get(name, 0) + 1
        return counts

    def check_items(self, report_path, items_path):
        """出力項目一覧（_Items.xlsx）が、レポートに実際に出力した項目だけを、レポートの位置とともに載せていること。
        戻り値は {シート: [(表・グラフ, 項目, 種類, 説明, 見方, 注意点), ...]}。"""
        self.assertTrue(items_path.is_file(), items_path)
        self.check_package(items_path)
        rep = Book(report_path)
        book = Book(items_path)
        self.assertEqual(book.names, ['概要', '項目一覧'])
        rows = book.rows('項目一覧')
        hdr = [r for r, c in rows.items() if c.get('B') == 'No' and c.get('C') == 'シート'][0]
        data = [rows[r] for r in sorted(rows) if r > hdr]
        self.assertEqual([int(c['B']) for c in data], list(range(1, len(data) + 1)))
        # シートはレポートと同じ順で、すべてのシートが載る
        order = []
        for c in data:
            if c['C'] not in order:
                order.append(c['C'])
        self.assertEqual(order, rep.names)
        cells = dict((name, rep.cells(name)) for name in rep.names)
        charts = chart_titles(rep)
        out = {}
        for c in data:
            name = str(c.get('E'))
            kind = c.get('F')
            # 説明が未登録の項目が無いこと・説明の中の {P} などがすべて置き換わっていること
            self.assertNotIn('未登録', str(c.get('H', '')), c)
            for col in 'HIJ':
                self.assertIsNone(re.search(r'\{[A-Z0-9]+\}', str(c.get(col, ''))), c)
            if kind == '－':
                self.assertEqual(name, '（項目なし）')
            else:
                self.assertTrue(str(c.get('H', '')), c)
            # 項目の表記: 列名が変わる列は「一覧での名前\n（実際の列名・…）」→ 先頭の実際の列名で照合する
            label = name.split('\n（', 1)[1][:-1].split('・')[0].split(' ほか ')[0] if '\n（' in name else name
            if kind == 'グラフ':
                self.assertIn(label, charts, c)
            elif kind in ('列', '項目', '指標', '判定項目', '行'):
                # 位置のセルに、その項目の表記がある（レポートに実際に出力した項目である）
                self.assertEqual(str(cells[c['C']].get(c['K'])), label, '%s!%s' % (c['C'], c.get('K')))
            out.setdefault(c['C'], []).append((str(c.get('D')), name, kind, str(c.get('H', '')), str(c.get('I', '')), str(c.get('J', ''))))
        # 概要: シート別の行（レポートのシートの順）と、項目一覧の各シートの先頭の行へのリンク
        top = book.rows('概要')
        head = [r for r, c in top.items() if c.get('B') == 'シート' and c.get('E') == '項目一覧の行'][0]
        listed = [top[r]['B'] for r in sorted(top) if r > head and top[r].get('B') in rep.names]
        self.assertEqual(listed, rep.names)
        links = re.findall(r'location="&apos;項目一覧&apos;!B(\d+)"|location="\'項目一覧\'!B(\d+)"', book.xml('概要'))
        firsts = [r for r in sorted(rows) if r > hdr and rows[r]['C'] != rows.get(r - 1, {}).get('C')]
        self.assertEqual([int(a or b) for a, b in links], firsts)
        return out

    def test_source_files(self):
        ps = REPORT.read_bytes()
        self.assertTrue(ps.startswith(b'\xef\xbb\xbf'), '.ps1 は BOM 付き UTF-8（Windows PowerShell 5.1 の文字化け防止）')
        self.assertEqual(ps.count(b'\r\n'), ps.count(b'\n'), '.ps1 の改行は CRLF')
        bat = (ROOT / 'jmeter_report.bat').read_bytes()
        self.assertEqual(bat.count(b'\r\n'), bat.count(b'\n'), '.bat の改行は CRLF')
        script = ("$t = $null; $e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile('%s', [ref]$t, [ref]$e); "
                  "if ($e.Count) { $e | Out-String -Width 200; exit 1 }" % str(REPORT).replace("'", "''"))
        result = subprocess.run([POWERSHELL, '-NoProfile', '-Command', script], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        self.assertEqual(result.returncode, 0, result.stdout.decode('utf-8', 'replace'))

    def test_standard_report(self):
        with workdir() as td:
            folder = td / 'result' / 'api_test_20261108_100000'
            samples = write_standard(folder)
            rc, out = run_report('-i', td / 'result', '-Base64')
            self.assertEqual(rc, 0, out)
            path = folder / 'JMeter_Report_api_test_20261108_100000.xlsx'
            self.assertTrue(path.is_file(), out)
            self.check_package(path)
            # -Base64: 改行なしの 1 行で、復元すると xlsx と一致
            b64 = (folder / 'JMeter_Report_api_test_20261108_100000_base64.txt').read_bytes()
            self.assertNotIn(b'\n', b64)
            self.assertEqual(base64.b64decode(b64), path.read_bytes())
            book = Book(path)
            self.assertEqual(book.names, ['サマリー', 'API別統計', '時系列', '周期・スパイク分析', '応答時間分布', 'エラー分析', 'ログ分析', '試験情報'])
            # API 別の統計値（件数・エラー・平均・90%tile）が JTL から求めた値と一致すること
            found = 0
            seen = set()
            for _, row in sorted(book.rows('API別統計').items()):
                lb = row.get('C')
                sub = [s for s in samples if s['lb'] == lb]
                if not sub or lb in seen:
                    continue   # 同じシートの 2 つ目以降の表（応答時間の内訳など）は対象外
                seen.add(lb)
                found += 1
                el = [s['el'] for s in sub]
                self.assertEqual(row['F'], len(sub), lb)
                self.assertEqual(row['G'], sum(1 for s in sub if not s['ok']), lb)
                self.assertAlmostEqual(row['I'], sum(el) / len(el), places=6, msg=lb)
                self.assertAlmostEqual(row['L'], pct(el, 90), places=6, msg=lb)
                self.assertAlmostEqual(row['N'], pct(el, 99), places=6, msg=lb)
            self.assertEqual(found, 2, 'カンマを含むラベルも 1 つの API として集計すること')
            summary = book.text('サマリー')
            self.assertIn('不合格', summary)                       # API02 のエラー率が 1% を超える
            self.assertIn('API02_検索, 一覧(GET)', summary)
            info = book.text('試験情報')
            self.assertGreaterEqual(info.count('一致'), 3, info)   # statistics.json・結果ログ・result_all.jtl と一致
            self.assertNotIn('差あり', info)
            log = book.text('ログ分析')
            self.assertIn('Existing CookieManager', log)
            self.assertNotIn('注文番号=ORD1', log, 'ロガー名に空白がある INFO の行を、直前の WARN の続きとして扱わないこと')
            self.assertIn('MS932', log)
            # 目次・説明文は出力した内容どおり。standard 構成のレポートに、perf 構成だけの内容（PERF ログ・実行計画など）を書かない
            toc = self.check_consistency(book)
            self.assertIn('エラーの詳細', toc['エラー分析'])
            self.assertIn('summariser', toc['ログ分析'])
            # Excel での表示: 時系列はウィンドウ枠を固定せず、エラーの発生日時（エラーの種類別・例・詳細）・ファイルの更新日時は
            # 「########」にならない幅
            dates = self.check_view(book)
            self.assertGreaterEqual(dates.get('エラー分析', 0), 3, dates)
            self.assertGreater(dates.get('試験情報', 0), 0, dates)
            whole = '\n'.join(book.text(name) for name in book.names)
            for word in ('PERF', 'perf_', '実行計画', '区間時刻表', '送信量'):
                self.assertNotIn(word, whole)
            # 出力項目一覧: レポートと同じフォルダに出力し、サマリーから参照する。-Base64 で一覧の Base64 も出力する
            items_path = folder / 'JMeter_Report_api_test_20261108_100000_Items.xlsx'
            self.assertIn('JMeter_Report_api_test_20261108_100000_Items.xlsx', str(book.rows('サマリー')[3]['B']))
            self.assertIn('項目一覧 : ', out)
            b64 = (folder / 'JMeter_Report_api_test_20261108_100000_Items_base64.txt').read_bytes()
            self.assertNotIn(b'\n', b64)
            self.assertEqual(base64.b64decode(b64), items_path.read_bytes())
            items = self.check_items(path, items_path)
            self.assertNotIn('送信量判定', items)
            names = dict((sheet, set(x[1] for x in rows)) for sheet, rows in items.items())
            for sheet, name in (('API別統計', '平均Latency(ms)'), ('API別統計', '処理待ち(ms)'), ('API別統計', '全体（合計）'), ('時系列', 'スレッド数'),
                                ('時系列', '同時に動いているスレッド数'), ('エラー分析', '検証の結果'), ('ログ分析', '動作中'), ('試験情報', '名前'),
                                ('サマリー', '90%tile 応答時間'), ('サマリー', 'エラー率（全体）')):
                self.assertIn(name, names[sheet], sheet)
            # 列名が試験で変わる列は 1 行にまとめ、実際の列名を併記する
            self.assertIn('応答コードごとの列\n（200・500）', names['エラー分析'])
            self.assertIn('分類ごとの列\n（HTTP 5xx（サーバエラー））', names['エラー分析'])
            self.assertIn('API ごとの列\n（API01_ログイン(POST JSON)・API02_検索, 一覧(GET)）', names['時系列'])
            # 実行していない perf 構成の項目・この結果に無い表は載らない
            for word in ('送信量', '負荷倍率', 'PERF のログの行', 'プロパティファイルのパス'):
                self.assertFalse([x for rows in items.values() for x in rows if word in x[1]], word)

    def test_limits_include_exact_percent_and_interpolated_response_time(self):
        with workdir() as td:
            jtl = td / 'result.jtl'
            # 90 番目が 100、91 番目が 1100。位置 90.9 の補間値はちょうど 1000。
            jtl.write_text('timeStamp,elapsed,label,success\n' + ''.join(
                f'{T0 + k * 100},{100 if k < 90 else 1100},API01,{k >= 7}\n'
                for k in range(100)), encoding='utf-8')
            for err_limit, rt_limit, expected in [('7', '1000', '注意'), ('6.9999', '999.9999', 'NG')]:
                with self.subTest(err_limit=err_limit, rt_limit=rt_limit):
                    target = td / f'{expected}.xlsx'
                    rc, out = run_report('-i', jtl, '-o', target, '-ErrorRateLimit', err_limit,
                                         '-ResponseTimeLimit', rt_limit)
                    self.assertEqual(rc, 0, out)
                    book = Book(target)
                    api = next(r for r in book.rows('API別統計').values() if r.get('C') == 'API01' and 'X' in r)
                    self.assertEqual((api['H'], api['L'], api['X']), (0.07, 1000, expected))
                    for reason in ('エラー率が基準超過', '90%tile が基準超過'):
                        self.assertEqual(reason in api['Y'], expected == 'NG')
                    self.assertIn('要確認' if expected == '注意' else '不合格', book.cells('サマリー').values())
                    self.assertNotIn('受信量（KB/秒）', chart_titles(book))
                    self.assertNotIn('受信(KB/秒)', book.text('時系列'))

    def test_invalid_numeric_options_are_rejected(self):
        for option, value in [('-ErrorRateLimit', 'NaN'), ('-ErrorRateLimit', '101'),
                              ('-ResponseTimeLimit', 'Infinity'), ('-ResponseTimeLimit', '-1'),
                              ('-ApdexSatisfied', '-1'), ('-ApdexTolerated', '-1'), ('-Interval', '-1')]:
            with self.subTest(option=option, value=value):
                rc, out = run_report('-Help', option, value)
                self.assertNotEqual(rc, 0, out)
                self.assertIn(option[1:], ''.join(out.split()))

    def test_batch_reserves_report_and_item_names_together(self):
        with workdir() as td:
            for run in ('A', 'A_Items', 'A_Items_2'):
                write_simple_jtl(td / run, [(0, 10, 'API', True)])
            rc, out = self._run_ps_harness(
                f". '{REPORT}'\n$c = Get-ReportCandidates '{td}'\n"
                "$sets = @{}\n$sets.auto = @($c | ForEach-Object { $_.SuggestedBaseName })\n"
                "foreach ($order in @('first','last')) {\n"
                "  $runs = if ($order -eq 'first') { 'A','A_iTeMs','A_Items_2' } else { 'A_Items','A','A_2' }\n"
                "  $candidates = @($runs | ForEach-Object { @{RunId=$_} })\n"
                f"  $plan = Resolve-BatchOutputPaths $candidates '{td / 'out.xlsx'}'\n"
                "  $sets[$order] = @($plan | ForEach-Object { $_.OutPath; $_.ItemsPath })\n"
                "}\n$sets | ConvertTo-Json -Compress\n")
            self.assertEqual(rc, 0, out)
            sets = json.loads(out)
            bases = sets.pop('auto')
            sets['auto'] = [base + suffix for base in bases for suffix in ('.xlsx', '_Items.xlsx')]
            for order, paths in sets.items():
                with self.subTest(order=order):
                    self.assertEqual(len({p.lower() for p in paths}), 6, paths)
                    for main, items in zip(paths[::2], paths[1::2]):
                        self.assertEqual(items, main[:-5] + '_Items.xlsx')

    def test_jtl_readers_skip_leading_blanks_and_accept_mixed_timestamp_formats(self):
        with workdir() as td:
            csv = td / 'samples.csv'
            xml = td / 'samples.jtl'
            csv.write_text('\ufeff\n \t\ntimeStamp;elapsed;label;success\n'
                           f'{T0};10;a;true\n2026-11-09 00:01:02.003;20;b;false\n'
                           f'{T0 + 300};30;c;true\n', encoding='utf-8')
            xml.write_text('\n  \n<testResults><sample ts="1700000000000" t="10" lb="x" s="true"/></testResults>',
                           encoding='utf-8')
            rc, out = self._run_ps_harness(
                f". '{REPORT}'\n$D = New-Data\nRead-JtlCsv '{csv}' $D\n"
                f"@{{Csv=(Test-JtlHeader '{csv}'); Xml=(Test-XmlFile '{xml}'); "
                "N=$D.N; Bad=$D.Bad; Labels=$D.Labels; Errors=$D.LErr} | ConvertTo-Json -Compress\n")
            self.assertEqual(rc, 0, out)
            self.assertEqual(json.loads(out), dict(Csv=True, Xml=True, N=3, Bad=0,
                                                   Labels=['a', 'b', 'c'], Errors=[0, 1, 0]))

    def test_result_log_does_not_attach_truncated_rows_to_previous_error(self):
        with workdir() as td:
            log = td / 'api_result.log'
            log.write_text('time\tstatus\tcode\telapsed\tbytes\tlabel\turl\tthread\n'
                           '2026-11-08 00:00:00.000\tNG\t500\t10\t12\tAPI01\tGET /a\tTG 1-1\n'
                           '\t[RESPONSE] first\n2026-11-08 00:00:01.000\tNG\t500\n\t[RESPONSE] second\n',
                           encoding='utf-8')
            rc, out = self._run_ps_harness(
                f". '{REPORT}'\n$D = New-Data\n$r = Read-ApiResultLog '{log}' $D 5\n"
                "@{N=$D.N; Bad=$D.Bad; Response=$r.Details[0].Response} | ConvertTo-Json -Compress\n")
            self.assertEqual(rc, 0, out)
            self.assertEqual(json.loads(out), dict(N=1, Bad=1, Response='first'))

    def test_declared_numeric_fields_are_nonnegative_integers(self):
        with workdir() as td:
            fields = ['bytes', 'sentBytes', 'Latency', 'Connect', 'grpThreads', 'allThreads']
            attrs = ['by', 'sby', 'lt', 'ct', 'ng', 'na']
            valid = ['3000000000', '2', '3', '0', '1', '1']
            rows = [valid]
            for k, invalid in enumerate(['-1', '1.5', 'bad', '0.1', '-2', '2147483648']):
                rows.append(valid[:k] + [invalid] + valid[k + 1:])
            csv = td / 'plain.jtl'
            csv.write_text('timeStamp,elapsed,label,success,' + ','.join(fields) + '\n' + ''.join(
                f'{T0},10,API01,true,' + ','.join(row) + '\n' for row in rows), encoding='utf-8')
            xml = td / 'samples.jtl'
            xml.write_text('<testResults>' + ''.join(
                f'<httpSample ts="{T0}" t="10" lb="API01" s="true" ' +
                ' '.join(f'{k}="{v}"' for k, v in zip(attrs, row)) + '/>' for row in rows) +
                '</testResults>', encoding='utf-8')
            log = td / 'api_result.log'
            log.write_text('time\tstatus\tcode\telapsed\tbytes\tlabel\turl\tthread\n' + ''.join(
                f'2026-11-08 00:00:00.000\tOK\t200\t10\t{size}\tAPI01\tGET /a\tTG 1-1\n'
                for size in ['3000000000', '-1', '1.5']), encoding='utf-8')
            for source, reader, bad in [(csv, 'Read-JtlCsv', 6), (xml, 'Read-SampleXml', 6),
                                        (log, 'Read-ApiResultLog', 2)]:
                with self.subTest(source=source.name):
                    rc, out = self._run_ps_harness(
                        f". '{REPORT}'\n$D = New-Data\n"
                        f"[void]({reader} '{source}' $D 0)\n"
                        "@{ N=$D.N; Bad=$D.Bad; Bytes=$D.LBy[0] } | ConvertTo-Json -Compress\n")
                    self.assertEqual(rc, 0, out)
                    self.assertEqual(json.loads(out), {'N': 1, 'Bad': bad, 'Bytes': 3000000000})

    def test_fallback_preserves_hourly_targets_and_tolerance_boundaries(self):
        with workdir() as td:
            folder = td / 'P3_TEST'
            write_perf(folder)
            # 1200 件/時の表示は 0.3333 件/秒。60 秒では正確に 20 件なので「参考」にしない。
            plan = folder / 'perf_plan_P3_TEST.txt'
            plan.write_text(plan.read_text(encoding='utf-8').replace('2.0000件/s(     7200', '0.3333件/s(     1200'),
                            encoding='utf-8')
            jtl = folder / 'result_P3_TEST.jtl'
            lines = ['timeStamp,elapsed,label,success,API_ID,CATEGORY,STAGE_NO,PHASE']
            for label, category, count in [('API01_IN_計測_照会', '計測', 21), ('API02_SF_背景_試算', '背景', 63)]:
                lines.extend(f'{T0 + 20000 + k * 500},50,{label},true,{label[:5]},{category},1,EVAL'
                             for k in range(count))
            jtl.write_text('\n'.join(lines) + '\n', encoding='utf-8')
            target = td / 'perf.xlsx'
            rc, out = run_report('-i', folder, '-o', target)
            self.assertEqual(rc, 0, out)
            book = Book(target)
            rows = [r for r in book.rows('送信量判定').values() if r.get('C') in ('API01', 'API02')]
            self.assertEqual([(r['L'], r['M'], r['K']) for r in rows],
                             [(20, 21, 'OK'), (60, 63, 'OK'), (30, 0, 'NG'), (90, 0, 'NG')])
            for row in rows[:2]:
                self.assertAlmostEqual(row['J'], 5)
            stage = next(r for r in book.rows('ステージ別').values() if str(r.get('B')).startswith('S1（'))
            self.assertEqual(stage['G'], 'OK')
            self.assertAlmostEqual(stage['F'], 5)

    @unittest.skipUnless(os.name == 'nt', 'Windows cmd が必要')
    def test_bat_propagates_status_with_inherited_errorlevel_variable(self):
        for inherited, arg, expected in [('17', '-Help', 0), ('0', '-UnknownOption', 1)]:
            with self.subTest(arg=arg):
                r = subprocess.run(['cmd.exe', '/d', '/c', str(ROOT / 'jmeter_report.bat'), arg],
                                   env=dict(os.environ, ERRORLEVEL=inherited),
                                   stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
                self.assertEqual(r.returncode, expected, r.stdout)

    def test_merge_short_summariser_intervals_and_different_jtl_columns(self):
        with workdir() as td:
            archives = [td / 'full.zip', td / 'sparse.zip']
            for k, path in enumerate(archives):
                fields, values = (',bytes,Latency,Connect,allThreads', ',1024,90,10,3') if k == 0 else ('', '')
                log = ['2026-11-08 10:00:00,001 INFO o.a.j.JMeter: Setting JMeter property: summariser.interval=5']
                for second in (5, 10):
                    log.append(f'2026-11-08 10:00:{second:02d},001 INFO o.a.j.r.Summariser: summary +'
                               ' 10 in 00:00:05 = 2.0/s Avg: 100 Min: 80 Max: 120 Err: 0 (0.00%)'
                               ' Active: 3 Started: 3 Finished: 0')
                with zipfile.ZipFile(path, 'w') as z:
                    z.writestr('result.jtl', f'timeStamp,elapsed,label,success{fields}\n{T0},100,X,true{values}\n')
                    z.writestr('jmeter.log', '\n'.join(log) + '\n')
            target = td / 'combined.xlsx'
            rc, out = run_report('-z', ','.join(map(str, archives)), '-o', target)
            self.assertEqual(rc, 0, out)
            book = Book(target)
            periodic = [(r['C'], r['D'], r['E'], r['K']) for r in book.rows('ログ分析').values()
                        if isinstance(r.get('B'), float) and 'K' in r]
            self.assertEqual(periodic, [(20, 5, 4, 6), (20, 5, 4, 6)])
            total = next(r for r in book.rows('API別統計').values() if r.get('C') == '全体（合計）')
            self.assertEqual((total['F'], total['I']), (2, 100))
            self.assertEqual([total[c] for c in 'RTUV'], ['-'] * 4)
            self.assertNotIn('受信(KB/秒)', book.text('時系列'))
            self.assertNotIn('スレッド数', rows_title(book, '時系列'))

    def test_merge_minutely_distinguishes_zero_and_missing_counts(self):
        rc, out = self._run_ps_harness(
            f". '{REPORT}'\n" + """
            $head = @('MINUTE_NO','MINUTE_START','STAGE_NO','PHASE','API01','API02','TOTAL')
            $a = @{ Header=$head; Rows=@() }
            $b = @{ Header=$head; Rows=@() }
            foreach ($k in 0..3) {
                $time = '2026/11/08 10:0' + $k + ':00'
                $a.Rows += ,@([string]($k+1),$time,'1','EVAL','5','3','8')
                if ($k -lt 3) {
                    $value = @('0','-1','2.5')[$k]
                    $b.Rows += ,@([string]($k+1),$time,'1','EVAL',$value,'2','')
                }
            }
            $plan = @{ Apis=@(@{Label='API01_a'; Cat='背景'; Cont='-'}, @{Label='API02_b'; Cat='計測'; Cont='IN'}) }
            $mm = Merge-PerfMinutely @($a,$b) $plan $null $null
            $mm | ConvertTo-Json -Depth 4 -Compress
            """)
        self.assertEqual(rc, 0, out)
        mm = json.loads(out.splitlines()[-1])
        self.assertNotIn('SUB_B_-', mm['Header'])
        rows = [dict(zip(mm['Header'], row)) for row in mm['Rows']]
        self.assertEqual([r['API01'] for r in rows], ['5', '', '', ''])
        self.assertEqual([r['SUB_M'] for r in rows], ['5', '5', '5', ''])
        self.assertEqual([r['SUB_B'] for r in rows], ['5', '', '', ''])
        self.assertEqual([r['TOTAL'] for r in rows], ['10', '', '', ''])

    def test_merged_counts_rates_and_missing_statistics(self):
        rc, out = self._run_ps_harness(
            f". '{REPORT}'\n" + """
            $data = New-Data
            $data.Has.Perf = $true
            Add-Sample $data 1700000000000 42 'API01_x' $true '200' '' '' '' 0 0 0 0 0 0 ''
            $data.St[0] = 1
            $data.Ph[0] = 3
            $data.LInfo[0].Cat = '計測'
            $data.LInfo[0].Cont = 'IN'
            $row = @{Stage=1; Phase='EVAL'; WinSec=60; RowType='API'; ApiId='API01'; Label='API01_x'
                     Cat='計測'; Cont='IN'; TargetTps=0.5; TargetCount=30; ActualCount=1; ActualTps=0.0167
                     Err=0; Avg=42; Max=42; Min=42}
            $empty = $row.Clone()
            $empty.ActualCount = 0
            $empty.ActualTps = 0
            $empty.Avg = $empty.Min = $empty.Max = $null
            $a = Merge-PerfSummaries @(@($row), @($empty)) $data $null $null 5
            $b = Merge-PerfSummaries @(@($empty), @($empty)) $data $null $null 5
            $other = $row.Clone()
            $other.ActualCount = 62
            $other.ActualTps = 1.0333
            $other.Avg = $other.Max = $other.Err = $null
            $c = Merge-PerfSummaries @(@($row), @($other)) $data $null $null 5
            $other.ActualCount = 56
            $other.ActualTps = 0.9333
            $d = Merge-PerfSummaries @(@($row), @($other)) $data $null $null 5
            $other.ActualCount = 55
            $other.ActualTps = 0.9167
            $e = Merge-PerfSummaries @(@($row), @($other)) $data $null $null 5
            @{one=$a; empty=$b; high=$c; low=$d; outside=$e} | ConvertTo-Json -Depth 4 -Compress
            """)
        self.assertEqual(rc, 0, out)
        result = json.loads(out)
        for row in result['one']:
            self.assertEqual(row['P90'], 42)
            self.assertAlmostEqual(row['ActualTps'], 1 / 60)
        for row in result['empty']:
            self.assertIsNone(row['ErrPct'])
            self.assertIsNone(row['Avg'])
        for row in result['high']:
            for key in ('Avg', 'Max', 'Err', 'ErrPct', 'P90'):
                self.assertIsNone(row[key], key)
        for name, expected in [('high', 'OK'), ('low', 'OK'), ('outside', 'NG')]:
            self.assertEqual({r['Judge'] for r in result[name]}, {expected})

    def test_merged_summary_uses_consistent_plan_before_rounding(self):
        rc, out = self._run_ps_harness(
            f". '{REPORT}'\n" + """
$plan = @{Apis=@(@{Label='API01_x'; RatePh=1200; Tps=(1200/3600.0)})}
$record = @{STAGE_NO='1'; PHASE='EVAL'; WINDOW_SEC='60'; ROW_TYPE='API'; API_ID='API01'; LABEL='API01_x'
    CATEGORY='計測'; TARGET_FACTOR='1.0000'; TARGET_TPS='0.3333'; TARGET_COUNT='20.0'
    ACTUAL_COUNT='21'; ACTUAL_TPS='0.3500'; ERROR_COUNT='0'; JUDGE='OK'}
$rows = Get-PerfRows @($record) $plan
$combined = Merge-PerfSummaries @($rows, $rows) $null $null $null 5
$record.TARGET_TPS = '0.3300'
$record.TARGET_COUNT = '19.8'
$other = Get-PerfRows @($record) $plan
$mismatch = Merge-PerfSummaries @($other, $other) $null $null $null 5
@{combined=$combined; mismatch=$mismatch; original=$rows[0].TargetTps} | ConvertTo-Json -Depth 4 -Compress
""")
        self.assertEqual(rc, 0, out)
        result = json.loads(out)
        self.assertEqual(result['original'], 0.3333)
        self.assertEqual({r['ApiId'] for r in result['combined']}, {'API01', 'SUB_M', 'TOTAL'})
        for row in result['combined']:
            self.assertEqual((row['TargetCount'], row['ActualCount'], row['Dev'], row['Judge']), (40, 42, 5, 'OK'))
        for row in result['mismatch']:
            self.assertEqual((row['TargetTps'], row['Judge']), (0.66, 'NG'))

    def test_plan_midpoint_rounding_and_missing_window_millis(self):
        """Z01 の TARGET_TPS / TARGET_COUNT は Java の %.4f / %.1f（0.5 は 0 から遠い側）。
        63件/時 × 1.5 = 0.02625 は 0.0263、3件/時の 60 秒は 0.05 件で 0.1。
        偶数への丸め（0.0262・0.0）だと表示と一致せず、計画の正確な値を合算に使えない
        （2 送信元で 0.0526 件/秒・0.2 件になる）。ミリ秒の無い区間は時刻 0 として統合しない。"""
        rc, out = self._run_ps_harness(
            f". '{REPORT}'\n" + """
$plan = @{Apis=@(@{Label='API01_x'; RatePh=63; Tps=(63/3600.0)})}
$record = @{STAGE_NO='1'; PHASE='EVAL'; WINDOW_SEC='3600'; ROW_TYPE='API'; API_ID='API01'; LABEL='API01_x'
    CATEGORY='計測'; CONTAINER='IN'; TARGET_FACTOR='1.5000'; TARGET_TPS='0.0263'; TARGET_COUNT='94.5'
    ACTUAL_COUNT='95'; ACTUAL_TPS='0.0264'; ERROR_COUNT='0'}
$rows = Get-PerfRows @($record) $plan
$mid = Merge-PerfSummaries @($rows, $rows) $null $null $null 5
$planLow = @{Apis=@(@{Label='API02_x'; RatePh=3; Tps=(3/3600.0)})}
$lowRec = @{STAGE_NO='1'; PHASE='EVAL'; WINDOW_SEC='60'; ROW_TYPE='API'; API_ID='API02'; LABEL='API02_x'
    CATEGORY='計測'; CONTAINER='IN'; TARGET_FACTOR='1.0000'; TARGET_TPS='0.0008'; TARGET_COUNT='0.1'
    ACTUAL_COUNT='0'; ACTUAL_TPS='0'; ERROR_COUNT='0'}
$lowRows = Get-PerfRows @($lowRec) $planLow
$low = Merge-PerfSummaries @($lowRows, $lowRows) $null $null $null 5
$withMs = Get-PerfWindows @(@{STAGE_NO='1'; PHASE='EVAL'; DURATION_SEC='60'; START='2026/11/08 10:00:00'; END='2026/11/08 10:01:00'; START_MS='1700000000000'; END_MS='1700000060000'})
$noMs = Get-PerfWindows @(@{STAGE_NO='1'; PHASE='EVAL'; DURATION_SEC='60'; START=''; END=''})
$merged = Merge-PerfWindows @($noMs, $withMs)
@{ Plan63=$rows[0].PlanTps; Mid=$mid; Plan3=$lowRows[0].PlanTps; Low=$low
   StartMs=$merged[0].StartMs; EndMs=$merged[0].EndMs; Start=$merged[0].Start; Sec=$merged[0].Sec } | ConvertTo-Json -Depth 5 -Compress
""")
        self.assertEqual(rc, 0, out)
        result = json.loads([line for line in out.splitlines() if line.strip()][-1])
        self.assertAlmostEqual(result['Plan63'], 63 / 3600.0 * 1.5)
        for row in result['Mid']:
            if row['ApiId'] in ('API01', 'SUB_M', 'TOTAL'):
                self.assertAlmostEqual(row['TargetTps'], 63 / 3600.0 * 1.5 * 2)
                self.assertAlmostEqual(row['TargetCount'], 63 / 3600.0 * 1.5 * 3600 * 2)
        self.assertAlmostEqual(result['Plan3'], 3 / 3600.0)
        for row in result['Low']:
            if row['ApiId'] in ('API02', 'SUB_M', 'TOTAL'):
                self.assertAlmostEqual(row['TargetCount'], 0.1)
                self.assertAlmostEqual(row['TargetTps'], 3 / 3600.0 * 2)
        self.assertEqual(result['StartMs'], 1700000000000)
        self.assertEqual(result['EndMs'], 1700000060000)
        self.assertEqual(result['Start'], '2026/11/08 10:00:00')
        self.assertAlmostEqual(result['Sec'], 60)

    def test_invalid_jtl_values_do_not_change_counts_or_duration(self):
        with workdir() as td:
            jtl = td / 'result.jtl'
            jtl.write_text(
                'timeStamp,elapsed,label,success\n'
                f'{T0},100,API01,true\n'
                ',50,missing_time,true\n'
                f'{T0 + 100},,missing_elapsed,true\n'
                f'{T0 + 200},-20,negative_elapsed,true\n'
                f'{T0 + 300},2.5,fractional_elapsed,true\n'
                '253402300800000,50,out_of_range_time,true\n'
                f'{T0 + 400},0,API01,true\n', encoding='utf-8')
            target = td / 'numeric.xlsx'
            rc, out = run_report('-i', jtl, '-o', target)
            self.assertEqual(rc, 0, out)
            self.assertIn('読み込めない行が 5 行', out)
            rows = Book(target).rows('API別統計')
            api = next(r for r in rows.values() if r.get('C') == 'API01' and 'F' in r)
            self.assertEqual((api['F'], api['I'], api['J'], api['P'], api['Q']), (2, 50, 0, 50, 5))

    def test_xml_and_result_log_skip_invalid_numeric_samples(self):
        with workdir() as td:
            jtl = td / 'result.jtl'
            jtl.write_text(
                '<testResults>'
                f'<sample ts="{T0}" t="100" lb="API01" s="true"/>'
                '<sample t="100" lb="missing_time" s="true"/>'
                f'<sample ts="{T0 + 100}" t="2.5" lb="bad_elapsed" s="true"/>'
                f'<sample ts="{T0 + 400}" t="0" lb="API01" s="true"/>'
                '</testResults>', encoding='utf-8')
            log = td / 'api_result.log'
            log.write_text(
                'time\tstatus\tcode\telapsed\tbytes\tlabel\turl\tthread\n'
                '2026-11-08 00:00:00.000\tOK\t200\t100\t12\tAPI01\tGET /a\tTG 1-1\n'
                '\tOK\t200\t100\t12\tmissing_time\tGET /a\tTG 1-1\n'
                '2026-11-08 00:00:00.200\tOK\t200\t-1\t12\tbad_elapsed\tGET /a\tTG 1-1\n'
                '2026-11-08 00:00:00.400\tOK\t200\t0\t12\tAPI01\tGET /a\tTG 1-1\n',
                encoding='utf-8')
            for source in (jtl, log):
                with self.subTest(source=source.name):
                    target = td / f'{source.stem}.xlsx'
                    rc, out = run_report('-i', source, '-o', target)
                    self.assertEqual(rc, 0, out)
                    self.assertIn('読み込めない行が 2 行', out)
                    rows = Book(target).rows('API別統計')
                    api = next(r for r in rows.values() if r.get('C') == 'API01' and 'F' in r)
                    self.assertEqual((api['F'], api['I'], api['J'], api['P'], api['Q']), (2, 50, 0, 50, 5))

    def test_large_elapsed_values_preserve_small_variance_and_thresholds(self):
        with workdir() as td:
            jtl = td / 'result.jtl'
            jtl.write_text(
                'timeStamp,elapsed,label,success\n'
                f'{T0},2000000000,API01,true\n'
                f'{T0 + 500},2000000002,API01,true\n'
                f'{T0 + 1000},2000000002,API02,true\n'
                f'{T0 + 1500},2000000004,API02,true\n', encoding='utf-8')
            target = td / 'large.xlsx'
            rc, out = run_report('-i', jtl, '-o', target, '-ResponseTimeLimit', '2200000000.5', '-ApdexSatisfied', '2000000000')
            self.assertEqual(rc, 0, out)
            rows = Book(target).rows('API別統計')
            by_label = {r['C']: r for r in rows.values() if 'P' in r and r.get('C') in ('API01', 'API02', '全体（合計）')}
            self.assertEqual(by_label['API01']['P'], 1)
            self.assertEqual(by_label['API02']['P'], 1)
            self.assertAlmostEqual(by_label['全体（合計）']['P'], math.sqrt(2))
            self.assertEqual(by_label['全体（合計）']['W'], 0.625)

    def test_headerless_legacy_jtl_counts_samples(self):
        """見出しのない旧形式 JTL（9 列・引用符内カンマ）と、URL なし 16 列を件数どおり集計する。"""
        with workdir() as td:
            short = td / 'short'
            short.mkdir()
            (short / 'result.jtl').write_text(
                '1700000000001,10,"GET /a,b",500,NG,TG 1-1,text,false,err\n'
                '1700000000002,12,GET /c,200,OK,TG 1-1,text,true,\n',
                encoding='utf-8', newline='')
            rc, out = run_report('-i', short, '-o', short / 'short.xlsx')
            self.assertEqual(rc, 0, out)
            book = Book(short / 'short.xlsx')
            self.check_package(short / 'short.xlsx')
            rows = {}
            for _, row in book.rows('API別統計').items():
                lb = row.get('C')
                if lb in ('GET /a,b', 'GET /c', '全体（合計）'):
                    rows[lb] = row
            self.assertEqual(rows['GET /a,b']['F'], 1)
            self.assertEqual(rows['GET /a,b']['G'], 1)
            self.assertEqual(rows['GET /c']['F'], 1)
            self.assertEqual(rows['GET /c']['G'], 0)
            self.assertEqual(rows['全体（合計）']['F'], 2)
            self.assertEqual(rows['全体（合計）']['G'], 1)
            short_summary = book.text('サマリー')
            self.assertNotIn('読み込めるリクエストがありません', short_summary)
            # 2 件の時刻差は 13ms。秒へ四捨五入すると 0 秒になり、件数/秒と矛盾する
            self.assertIn('13 ミリ秒', short_summary)
            self.assertIn('0:00:00.013', short_summary)
            self.assertNotIn('（0 秒）', short_summary)

            wide = td / 'wide16'
            wide.mkdir()
            (wide / 'result.jtl').write_text(
                '1700000000003,20,GET /d,200,OK,TG 1-1,text,true,,100,40,1,1,15,0,4\n',
                encoding='utf-8', newline='')
            rc, out = run_report('-i', wide, '-o', wide / 'wide.xlsx')
            self.assertEqual(rc, 0, out)
            book = Book(wide / 'wide.xlsx')
            # 件数の行（F=件数）。応答時間の内訳表も同じラベルを C 列に出すため、件数 1・エラー 0 の行で判定する
            hit = [row for row in book.rows('API別統計').values()
                   if row.get('C') == 'GET /d' and row.get('F') == 1 and row.get('G') == 0]
            self.assertEqual(len(hit), 1, book.text('サマリー'))
            summary = book.text('サマリー')
            # 16 列（URL なし）の末尾は Connect=4・Latency=15。URL ありの並びに誤認すると列不足で 0 件になる
            self.assertIn('接続 4.0 ms', summary)
            self.assertIn('処理待ち（最初の 1 バイトまで）11.0 ms', summary)
            self.assertIn('20 ミリ秒', summary)
            self.assertNotIn('（0 秒）', summary)
            self.assertNotIn('読み込めるリクエストがありません', summary)

            bad = td / 'bad'
            bad.mkdir()
            (bad / 'result.jtl').write_text('1700000000001,xx,GET /x\n', encoding='utf-8', newline='')
            rc, out = run_report('-i', bad, '-o', bad / 'bad.xlsx')
            self.assertEqual(rc, 0, out)
            self.assertIn('読み込めるリクエストがありません', Book(bad / 'bad.xlsx').text('サマリー'))

    def test_headerless_jtl_with_optional_url_and_sample_variables(self):
        cases = {
            'without_url': (
                '1700000000000,20,API01,200,OK,TG 1-1,text,true,,100,40,1,1,15,0,4,api_01',
                'API01', 4, 15,
            ),
            'with_url': (
                '1700000000000;20;"API01/a,b,c,d,e,f,g,h,i,j,k,l,m,n,o,p";200;OK;TG 1-1;text;true;;100;40;1;1;https://example.test/a;15',
                'API01/a,b,c,d,e,f,g,h,i,j,k,l,m,n,o,p', None, 15,
            ),
        }
        with workdir() as td:
            for name, (data, label, connect, latency) in cases.items():
                with self.subTest(name=name):
                    jtl = td / (name + '.jtl')
                    jtl.write_text(data + '\n', encoding='utf-8')
                    output = td / (name + '.xlsx')
                    rc, log = run_report('-i', jtl, '-o', output)
                    self.assertEqual(rc, 0, log)
                    book = Book(output)
                    rows = [r for r in book.rows('API別統計').values()
                            if r.get('C') == label and r.get('F') == 1]
                    self.assertEqual(len(rows), 1, book.text('サマリー'))
                    self.assertEqual(rows[0]['U'], latency)
                    if connect is not None:
                        self.assertEqual(rows[0]['V'], connect)
                    self.check_items(output, td / (name + '_Items.xlsx'))

    def test_named_result_only_uses_its_own_perf_inputs(self):
        with workdir() as td:
            folder = td / 'mixed'
            write_perf(folder, 'P3_TEST')
            (folder / 'perf_summary_OTHER.csv').write_text(
                'STAGE_NO,PHASE,ROW_TYPE,API_ID,LABEL,JUDGE\n1,EVAL,API,API99,other API,NG\n',
                encoding='utf-8')
            (folder / 'jmeter_OTHER.log').write_text(
                '2026-11-08 10:00:01,000 FATAL o.a.j.JMeter: unrelated failure\n', encoding='utf-8')
            for i, source in enumerate((folder, folder / 'result_P3_TEST.jtl')):
                with self.subTest(source=source):
                    output = td / ('report_%d.xlsx' % i)
                    rc, log = run_report('-i', source, '-o', output)
                    self.assertEqual(rc, 0, log)
                    book = Book(output)
                    self.assertNotIn('other API', book.text('送信量判定'))
                    self.assertIn('JTL と実行計画から再計算', book.text('送信量判定'))
                    self.assertNotIn('unrelated failure', book.text('ログ分析'))
                    self.assertIn('未使用（別の RUN_ID）', book.text('試験情報'))

    def test_parent_search_and_period_for_run_across_midnight(self):
        with workdir() as td:
            source = td / 'runs' / 'csv_run'
            source.mkdir(parents=True)
            (source / 'samples.csv').write_text(
                'timeStamp,elapsed,label,success\n'
                '2026-11-08 23:59:59.900,250,API01,true\n', encoding='utf-8')
            summary_only = source.parent / 'summary_only'
            summary_only.mkdir()
            (summary_only / 'perf_summary_OTHER.csv').write_text('STAGE_NO,PHASE\n1,EVAL\n', encoding='utf-8')
            output = td / 'report.xlsx'
            rc, log = run_report('-i', source.parent, '-o', output)
            self.assertEqual(rc, 0, log)
            book = Book(output)
            title = book.rows('サマリー')[2]['B']
            self.assertIn('2026/11/08 23:59:59 ～ 2026/11/09 00:00:00', title)
            self.assertIn('samples.csv', book.text('試験情報'))
            rows = book.rows('サマリー').values()
            threads = next(r for r in rows if '同時に動いた最大スレッド数' in r.values())
            self.assertIn('-', threads.values())
            items = self.check_items(output, td / 'report_Items.xlsx')
            self.assertIn('集計データ', [x[1] for x in items['サマリー']])

    def test_report_lists_only_what_it_outputs(self):
        # JTL だけの結果フォルダ（jmeter.log・HTML レポート・結果ログなし、Latency / スレッド数 / スレッド名の列なし、エラー 0 件）:
        # 出力しない表・グラフ（応答時間の内訳・スレッドグループ・スレッド数・summariser・実行時のプロパティなど）を、目次・説明文に書かない
        with workdir() as td:
            folder = td / 'result' / 'only_jtl_20261108_100000'
            folder.mkdir(parents=True)
            lines = ['timeStamp,elapsed,label,responseCode,success,bytes']
            for i in range(120):
                lines.append('%d,%d,API%02d_x,200,true,500' % (T0 + i * 500, 100 + i % 7, i % 2 + 1))
            (folder / 'result.jtl').write_text('\n'.join(lines) + '\n', encoding='utf-8', newline='')
            # フォルダ名の末尾の \（Tab キーの補完で付く）があっても、RUN ID・既定のレポート名はフォルダ名から決まる
            # （判定の基準を変えて、出力項目一覧の説明・列名がこのレポートの値になることも確かめる）
            rc, out = run_report('-i', str(folder) + '\\', '-Percentile', '95', '-ResponseTimeLimit', '2500')
            self.assertEqual(rc, 0, out)
            path = folder / 'JMeter_Report_only_jtl_20261108_100000.xlsx'
            self.assertTrue(path.is_file(), out)
            self.check_package(path)
            book = Book(path)
            self.assertEqual(book.names, ['サマリー', 'API別統計', '時系列', '周期・スパイク分析', '応答時間分布', 'エラー分析', 'ログ分析', '試験情報'])
            toc = self.check_consistency(book)
            summary = book.text('サマリー')
            self.assertIn('RUN ID: only_jtl_20261108_100000', summary)
            self.assertIn('合格', summary)
            self.assertNotIn('応答時間の内訳', toc['API別統計'])
            self.assertNotIn('スレッドグループ', toc['API別統計'])
            self.assertIn('受信量', toc['時系列'])
            self.assertNotIn('スレッド数', toc['時系列'])
            self.assertEqual(rows_title(book, '時系列'), '時系列（スループット・応答時間・エラー・受信量の推移）')
            self.assertIn('受信量（KB/秒）', chart_titles(book))
            self.assertEqual(toc['エラー分析'], 'エラーの有無（0 件）、応答コードの内訳')
            self.assertEqual(toc['ログ分析'], 'jmeter.log が無いため、分析していません')
            self.assertEqual(toc['試験情報'], '入力ファイル、データの照合、このレポートの判定基準')
            self.assertEqual(rows_title(book, '試験情報'), '試験情報（入力ファイル・データの照合・判定基準）')
            whole = '\n'.join(book.text(name) for name in book.names)
            for word in ('PERF', 'perf_', '実行計画', '区間時刻表', '送信量', 'summariser', 'よくある問題と対策'):
                self.assertNotIn(word, whole)
            # 出力項目一覧: 出力しなかった表・列（応答時間の内訳・スレッドグループ・スレッド数・エラーの種類別など）は載らない
            items = self.check_items(path, folder / 'JMeter_Report_only_jtl_20261108_100000_Items.xlsx')
            names = dict((sheet, [x[1] for x in rows]) for sheet, rows in items.items())
            for sheet, name in (('API別統計', '処理待ち(ms)'), ('API別統計', '起動したスレッド数（ログ）'), ('時系列', 'スレッド数'), ('時系列', '同時に動いているスレッド数'),
                                ('エラー分析', '分類'), ('エラー分析', '発生日時'), ('試験情報', '名前')):
                self.assertNotIn(name, names[sheet], sheet)
            self.assertIn('受信量（KB/秒）', names['時系列'])
            # jmeter.log が無いログ分析は、項目なしとその理由（目次の内容）の 1 行
            self.assertEqual([(x[1], x[3]) for x in items['ログ分析']], [('（項目なし）', 'jmeter.log が無いため、分析していません')])
            # 列名・説明は、このレポートの判定基準（95%tile・2,500 ms）による
            rows = dict((x[1], x) for x in items['サマリー'])
            self.assertIn('95%tile 応答時間', rows)
            self.assertIn('全リクエストの 95%tile', rows['95%tile 応答時間'][3])
            self.assertIn('基準（2,500 ms）', rows['95%tile 応答時間'][4])
            within = [x for x in items['応答時間分布'] if x[1] == '基準(2,500ms)以内の割合']
            self.assertEqual(len(within), 1)
            self.assertIn('基準（2,500 ms）以下', within[0][3])
            p95 = [x for x in items['API別統計'] if x[1] == '95%tile(ms)'][0]
            self.assertIn('判定に使うパーセンタイル', p95[4])
            self.assertNotIn('判定に使う', [x for x in items['API別統計'] if x[1] == '90%tile(ms)'][0][4])

    def test_perf_report_recomputes_send_rate_from_jtl(self):
        with workdir() as td:
            folder = td / 'results' / 'P3_TEST'
            write_perf(folder)
            rc, out = run_report('-i', folder, '-o', td / 'perf.xlsx')
            self.assertEqual(rc, 0, out)
            self.check_package(td / 'perf.xlsx')
            book = Book(td / 'perf.xlsx')
            self.assertEqual(book.names, ['サマリー', 'API別統計', '時系列', '周期・スパイク分析', '応答時間分布', 'エラー分析', '送信量判定', 'ステージ別', 'ログ分析', '試験情報'])
            judge = book.rows('送信量判定')
            ng = [r for r in judge.values() if r.get('K') == 'NG']
            self.assertEqual([(r['C'], round(r['I'], 4), round(r['H'], 4)) for r in ng], [('API02', 1.0, 1.5)])
            ok = [r for r in judge.values() if r.get('K') == 'OK']
            self.assertEqual(sorted(r['C'] for r in ok), ['API01', 'API01', 'API02'])
            summary = book.text('サマリー')
            self.assertIn('perf_summary_P3_TEST.csv が見つかりません', summary)
            self.assertIn('不合格', summary)
            # 1 スレッドの送信間隔は、そのステージの負荷倍率で換算する（ステージ 2 の API02: 4.00 × 最大 1.5 ÷ 1.5 = 4.00 秒）
            self.assertIn('ステージ2: 4.00 秒', summary)
            self.assertIn('API02_THREADS', summary)
            # 目次・説明文は出力した内容どおり（この結果フォルダには jmeter.log・集計 CSV・1 分値 CSV が無い）
            toc = self.check_consistency(book)
            self.check_view(book)
            self.assertEqual(toc['ログ分析'], 'jmeter.log が無いため、分析していません')
            self.assertEqual(toc['試験情報'], '入力ファイル、データの照合、このレポートの判定基準、区間時刻表、実行計画')
            self.assertIn('S + ステージ', str(book.rows('時系列')[3]['B']))
            self.assertIn('TRANS = 段階間の増加', str(book.rows('時系列')[3]['B']))
            self.assertNotIn('SETTLE', str(book.rows('時系列')[3]['B']), 'この試験の区間時刻表に無い区間の種類は、説明に挙げない')
            # 出力項目一覧（-o の名前 + _Items.xlsx）: perf 構成のシートの項目。ステージごとの表・列は 1 行にまとめる
            items = self.check_items(td / 'perf.xlsx', td / 'perf_Items.xlsx')
            self.assertIn('perf_Items.xlsx', str(book.rows('サマリー')[3]['B']))
            judge = [x for x in items['送信量判定'] if x[1] == '差(%)']
            self.assertEqual(len(judge), 1, 'ステージ 1・2 の表の同じ列は 1 行')
            self.assertEqual(judge[0][0], '評価区間ごとの送信量（ステージ別の表）')
            self.assertIn('±5%', judge[0][4])
            self.assertIn('ステージごとの列\n（S1・S2）', [x[1] for x in items['ステージ別']])
            self.assertIn('区間', [x[1] for x in items['時系列']])
            self.assertNotIn('1分値推移', items, '1 分値 CSV が無いため、1分値推移シートと項目は無い')

    def test_jtl_fallback_includes_planned_api_without_samples(self):
        with workdir() as td:
            folder = td / 'P3_TEST'
            write_perf(folder)
            windows = folder / 'perf_windows_P3_TEST.csv'
            windows.write_text(windows.read_text(encoding='utf-8').replace(
                '1,EVAL,1.0000,1.0000,1.0000,1.0000,', '1,EVAL,1.0000,1.0000,1.0000,2.0000,'), encoding='utf-8')
            plan = folder / 'perf_plan_P3_TEST.txt'
            with plan.open('a', encoding='utf-8') as f:
                f.write('  API03_IN_背景_未送信 [背景/IN] 100%=1.0000件/s( 3600件/時)  最大倍率時=1.5000件/s'
                        '  スレッド=2[算出]  1スレッドの送信間隔(最大倍率時)=1.33秒\n')
            target = td / 'missing_api.xlsx'
            rc, out = run_report('-i', folder, '-o', target)
            self.assertEqual(rc, 0, out)
            book = Book(target)
            planned = [r for r in book.rows('送信量判定').values() if r.get('C') == 'API03']
            self.assertEqual(len(planned), 2)
            for row in planned:
                self.assertEqual((row['G'], row['H'], row['L']), (1.5, 1.5, 90))
                self.assertEqual((row['I'], row['J'], row['K'], row['M'], row['N']), (0, -100, 'NG', 0, 0))
                self.assertIsNone(row.get('P'))
            self.assertIn('API03_IN_背景_未送信', book.text('サマリー'))

    def test_items_of_minutely_sheet(self):
        # perf_minutely（1 分ごとの送信件数）がある perf 構成: 1分値推移シートの列（API の番号・小計）とグラフも出力項目一覧に載る
        import datetime
        with workdir() as td:
            folder = td / 'results' / 'P3_MIN'
            write_perf(folder, 'P3_MIN')
            mm = ['MINUTE_NO,MINUTE_START,STAGE_NO,PHASE,API01,API02,SUB_M,SUB_B,SUB_B_SF,TOTAL']
            for no, off, st, ph, a1, a2 in ((1, 0, 1, 'RAMP', 40, 20), (2, 20, 1, 'EVAL', 120, 60), (3, 90, 2, 'EVAL', 180, 60)):
                start = datetime.datetime.fromtimestamp((T0 + off * 1000) / 1000.0).strftime('%Y/%m/%d %H:%M:%S')
                mm.append('%d,%s,%d,%s,%d,%d,%d,%d,%d,%d' % (no, start, st, ph, a1, a2, a1, a2, a2, a1 + a2))
            (folder / 'perf_minutely_P3_MIN.csv').write_text('\n'.join(mm) + '\n', encoding='utf-8')
            rc, out = run_report('-i', folder, '-o', td / 'min.xlsx')
            self.assertEqual(rc, 0, out)
            book = Book(td / 'min.xlsx')
            self.assertIn('1分値推移', book.names)
            items = self.check_items(td / 'min.xlsx', td / 'min_Items.xlsx')
            names = [x[1] for x in items['1分値推移']]
            for name in ('1 分ごとの送信件数（件/分）', '分', '開始時刻', 'API ごとの列\n（API01・API02）', '計測 計', '背景 計', '背景負荷のグループ別の計の列\n（背景 SF）',
                         '総合計', '対象の分数', '変動係数'):
                self.assertIn(name, names)

    def test_perf_report_chain_mode_stopped_run_and_extra_log(self):
        # JMeter 5.6.3 での実行結果から見つかった誤りの再発防止（結果フォルダは write_perf_chain の説明を参照）
        with workdir() as td:
            folder = td / 'results' / 'P1_CHAIN'
            write_perf_chain(folder)
            (folder / 'debug_requests_P1_CHAIN.txt').write_text(
                '2026-11-08 10:00:10.000 | OK | 200 OK | 120ms | GET | http://127.0.0.1/a | API01_IN_計測_照会 A | BODY= | HEADERS=\n',
                encoding='utf-8')
            (folder / 'run_summary_P1_CHAIN.txt').write_text('パターン: P1\n終了コード: 0\n', encoding='utf-8')
            rc, out = run_report('-i', folder, '-o', td / 'chain.xlsx')
            self.assertEqual(rc, 0, out)
            self.check_package(td / 'chain.xlsx')
            book = Book(td / 'chain.xlsx')
            self.check_consistency(book)
            items = self.check_items(td / 'chain.xlsx', td / 'chain_Items.xlsx')
            self.assertIn('計測 API の呼び出し方 ／ 背景負荷の倍率', [x[1] for x in items['試験情報']])
            summary = book.rows('サマリー')
            info = book.rows('試験情報')

            def finding(view, target):
                hits = [r for r in summary.values() if r.get('B') in ('重大', '警告', '注意', '情報') and r.get('C') == view and r.get('D') == target]
                self.assertEqual(len(hits), 1, (view, target))
                return hits[0]
            # API名に空白があるラベル（API01・API03）も実行計画の行を読み、目標の件数から判定する（以前は読めずに判定なし）
            self.assertIn('M00で実行(4)', [r.get('M') for r in info.values() if r.get('B') == 'API01_IN_計測_照会 A'])
            judge = book.rows('送信量判定')
            self.assertEqual(sorted(r['C'] for r in judge.values() if r.get('K') == 'NG'), ['API01', 'API02', 'API03'])
            self.assertEqual([r['C'] for r in judge.values() if r.get('K') == 'OK'], ['API04'])
            # 連続実行モードの API の送信量 NG: M00 のスレッド数を案内する（以前は送信間隔 0.00 秒に近いとして APIxx_THREADS を案内していた）
            for label, api in (('API01_IN_計測_照会 A', 'API01'), ('API02_IN_計測_更新', 'API02')):
                act = finding('送信量', label)['J']
                self.assertIn('M00_THREADS', act)
                self.assertNotIn(api + '_THREADS', act)
                self.assertNotIn('0.00 秒', act)
            # 自分のスレッドで送信する API は、そのステージの 1 スレッドの送信間隔と比べる（空白を含むラベルでも）
            act = finding('送信量', 'API03_SF_背景_試算 B')['J']
            self.assertIn('ステージ1: 2.00 秒', act)
            self.assertIn('API03_THREADS', act)
            # 応答の無い例外（Non HTTP response code）は、共通_応答コード検証の失敗メッセージがあっても「検証エラー（応答内容）」にしない
            err = finding('エラー', 'API04_SF_背景_変数')
            self.assertIn('主なエラー: その他 Non HTTP response code: java.net.URISyntaxException', err['F'])
            self.assertIn('応答を受け取る前に失敗', err['J'])
            self.assertNotIn('検証エラー（応答内容）', book.text('サマリー'))
            # shutdown（Command: Shutdown received）で停止した試験として扱う
            self.assertEqual(finding('実行', 'JMeter')['F'], 'テストが停止操作または停止条件で終了しています。')
            # 試験のログ（jmeter_<RUN_ID>.log）を読み、後から作られた jmeter.log（jmeter -g のログ）は使わない
            self.assertEqual(dict((r.get('E'), r.get('L')) for r in info.values() if r.get('B') == 'JMeter ログ'),
                             {'jmeter_P1_CHAIN.log': '使用', 'jmeter.log': '未使用（別のログを使用）'})
            # perf 構成のデバッグログ・実行サマリーが「その他」ではなく専用の種類として分類される
            self.assertEqual(dict((r.get('E'), (r.get('B'), r.get('L'))) for r in info.values()
                                  if r.get('E') in ('debug_requests_P1_CHAIN.txt', 'run_summary_P1_CHAIN.txt')),
                             {'debug_requests_P1_CHAIN.txt': ('デバッグログ（perf 構成）', '未使用（参考）'),
                              'run_summary_P1_CHAIN.txt': ('実行サマリー（perf 構成）', '未使用（参考）')})
            self.assertIn('HOST=perf-target.test', book.text('サマリー'))
            self.assertNotIn('report-only.test', '\n'.join(book.text(name) for name in book.names))

    def test_perf_manual_report_needs_the_steady_order(self):
        # perf_manual 構成: 定常稼働の指示を受け付けた試験は、C01 が実行計画に追記した総実行時間と評価区間で判定する（R20 にならない）。
        # 指示が無いまま終わった試験（評価区間が無い）は、R20（警告）で知らせ、合格にしない
        manual_msg = '定常稼働の指示を受け付けずに試験が終了したため、評価区間（EVAL）がありません（perf_manual 構成。送信量の判定はしていません）。'
        with workdir() as td:
            for run_id, steady in (('P1_MANUAL_OK', True), ('P1_MANUAL_NG', False)):
                with self.subTest(steady=steady):
                    folder = td / 'results' / run_id
                    write_perf_manual(folder, run_id, steady)
                    xlsx = td / ('%s.xlsx' % run_id)
                    rc, out = run_report('-i', folder, '-o', xlsx)
                    self.assertEqual(rc, 0, out)
                    self.check_package(xlsx)
                    book = Book(xlsx)
                    self.check_consistency(book)
                    summary = book.rows('サマリー')
                    found = [(r.get('B'), r.get('C'), r.get('D'), r.get('F')) for r in summary.values() if r.get('B') in ('重大', '警告', '注意', '情報')]
                    texts = [f[3] for f in found]
                    # 総合判定（見出し「総合判定」の次の行の B 列）
                    head = min(n for n, r in summary.items() if r.get('B') == '総合判定')
                    verdict = summary[head + 1]['B']
                    if steady:
                        self.assertNotIn(manual_msg, texts)
                        self.assertFalse([t for t in texts if t and t.startswith('計画の総実行時間 ')], found)
                        judge = book.rows('送信量判定')
                        self.assertEqual([(r.get('C'), r.get('K')) for r in judge.values() if r.get('C') == 'API01'], [('API01', 'OK')])
                        # 問題点は、集計 CSV を置いていないこと（JTL から再計算）の警告だけ
                        self.assertEqual([f[:3] for f in found], [('警告', 'データ', '集計 CSV')], found)
                        self.assertEqual(verdict, '要確認', found)
                    else:
                        self.assertIn(('警告', '実行', '全体', manual_msg), found)
                        self.assertEqual(sorted(f[:3] for f in found), [('警告', 'データ', '集計 CSV'), ('警告', '実行', '全体')], found)
                        self.assertEqual(verdict, '要確認', found)
                        self.assertFalse([r for r in book.rows('送信量判定').values() if r.get('K') in ('OK', 'NG')])

    # 周期・スパイク分析シートの「判定のまとめ」（項目名 → 値）と、サマリーの問題点（重要度・観点・対象 → 内容・推奨される対応）
    def spike_kv(self, book):
        rows = book.rows('周期・スパイク分析')
        head = min(r for r, c in rows.items() if c.get('B') == '判定のまとめ')
        out = {}
        for r in sorted(rows):
            if r <= head:
                continue
            c = rows[r]
            if 'B' not in c or str(c['B']).startswith('所見'):
                break
            out[str(c['B'])] = str(c.get('F', ''))
        return out

    def findings(self, book):
        return dict(((r.get('B'), r.get('C'), r.get('D')), (r.get('F'), r.get('J'))) for r in book.rows('サマリー').values()
                    if r.get('B') in ('重大', '警告', '注意'))

    def test_spike_period_and_densest_window(self):
        cases = [([17, 47, 77, 107, 137], 180, 30), ([30, 300, 629], 660, None)]
        with workdir() as td:
            for peaks, seconds, period in cases:
                with self.subTest(peaks=peaks):
                    jtl = td / f'spike_{seconds}.jtl'
                    jtl.write_text('timeStamp,elapsed,label,success\n' + ''.join(
                        f'{T0 + sec * 1000 + i * 50},{1000 if sec in peaks else 50},API01,true\n'
                        for sec in range(seconds) for i in range(12)
                    ), encoding='utf-8')
                    rc, out = self._run_ps_harness(
                        f". '{REPORT}'\n"
                        "$d = New-Data\n"
                        f"Read-JtlCsv '{jtl}' $d\n"
                        "$opt = @{ Pct = 90; RtLimit = 3000; SlowMs = 500; Ttl = 60000; SummInt = 30 }\n"
                        "$sp = (Get-Analysis $d $opt).Spike\n"
                        "@{ Period=$sp.Period; Window=$sp.Window; Peaks=@($sp.Events | ForEach-Object { $_.Peak }) }"
                        " | ConvertTo-Json -Compress\n")
                    self.assertEqual(rc, 0, out)
                    result = json.loads(out)
                    self.assertEqual(result['Peaks'], peaks)
                    self.assertEqual(result['Period'], period)
                    start, end = result['Window']
                    self.assertTrue(start <= peaks[0] <= peaks[-1] <= end)
                    self.assertEqual(end - start + 1, min(seconds, 600))

    def test_gap_overlap_and_thirds_keep_time_boundaries(self):
        rc, out = self._run_ps_harness(
            f". '{REPORT}'\n"
            "$starts = [long[]]@(1000, 2000, 2000, 5000)\n"
            "$buckets = @(for ($i = 0; $i -lt 9; $i++) {\n"
            "    $count = if ($i -in 0,1,2,3,5,6) { 10 } else { 0 }\n"
            "    @{ Start = $i * 10000; N = $count; Avg = $i * 100; Eff = 10 }\n"
            "})\n"
            "$r = Compare-Thirds $buckets 0 90000 10000\n"
            "@{ OutsideBefore=(Get-StartGapMs $starts 0 999); OutsideAfter=(Get-StartGapMs $starts 5001 6000);"
            " Edge=(Get-StartGapMs $starts 2000 2000); First=$r.AvgFirst; Last=$r.AvgLast; TpsLast=$r.TpsLast }"
            " | ConvertTo-Json -Compress\n")
        self.assertEqual(rc, 0, out)
        result = json.loads(out)
        self.assertEqual(result['OutsideBefore'], None)
        self.assertEqual(result['OutsideAfter'], None)
        self.assertEqual(result['Edge'], 3000)
        self.assertEqual(result['First'], 100)
        self.assertEqual(result['Last'], 600)
        self.assertAlmostEqual(result['TpsLast'], 1 / 3)

    def test_half_up_duration_and_interval_percentiles(self):
        """秒の四捨五入は 0.5 を切り上げる（2.5 秒を 2 秒にしない）。間隔の 10%・90% は応答時間と同じ補間。"""
        rc, out = self._run_ps_harness(
            f". '{REPORT}'\n"
            "$list = New-Object 'System.Collections.Generic.List[long]'\n"
            "foreach ($v in @(10, 20)) { $list.Add([long]$v) }\n"
            "$q2 = Get-Quantiles $list\n"
            "$list.Clear(); foreach ($v in @(10, 20, 30)) { $list.Add([long]$v) }\n"
            "$q3 = Get-Quantiles $list\n"
            "$list.Clear(); foreach ($v in 1..10) { $list.Add([long]($v * 10)) }\n"
            "$q10 = Get-Quantiles $list\n"
            "$elapsed = [int[]]@(10, 20, 30, 40, 50, 60, 70, 80, 90, 100)\n"
            "@{ Hms25=(Hms 2.5); Hms15=(Hms 1.5); Hms905=(Hms 90.5);"
            " Dur25=((DurJa 2.5) -eq '3 秒'); Dur905=((DurJa 90.5) -eq '1 分 31 秒');"
            " Ms25=(Get-SubSecondMs 0.0025); Ms15=(Get-SubSecondMs 0.0015); HmsNear1=(Hms 0.9996);"
            " P90n2=$q2.P90; P90n3=$q3.P90; P10n10=$q10.P10; P50n10=$q10.P50; P90n10=$q10.P90;"
            " ApiP90=(PctOf $elapsed 0 10 90) } | ConvertTo-Json -Compress\n")
        self.assertEqual(rc, 0, out)
        result = json.loads(out)
        self.assertEqual(result['Hms25'], '0:00:03')
        self.assertEqual(result['Hms15'], '0:00:02')
        self.assertEqual(result['Hms905'], '0:01:31')
        self.assertTrue(result['Dur25'])
        self.assertTrue(result['Dur905'])
        self.assertEqual(result['Ms25'], 3)
        self.assertEqual(result['Ms15'], 2)
        self.assertEqual(result['HmsNear1'], '0:00:01')
        self.assertEqual(result['P90n2'], 20)
        self.assertEqual(result['P90n3'], 30)
        self.assertAlmostEqual(result['P10n10'], pct(list(range(10, 101, 10)), 10))
        self.assertAlmostEqual(result['P50n10'], pct(list(range(10, 101, 10)), 50))
        self.assertAlmostEqual(result['P90n10'], pct(list(range(10, 101, 10)), 90))
        self.assertAlmostEqual(result['ApiP90'], result['P90n10'])

    def test_partial_bucket_rate_and_phase_span_include_elapsed(self):
        """端の区間の件/秒は、1 秒未満でも実際の時間で割る。区間時刻表が無いときの件/秒は、最後の終了時刻までを分母にする。"""
        rc, out = self._run_ps_harness(
            f". '{REPORT}'\n"
            "$base = 1700000000000L\n"
            "$path = Join-Path $PSScriptRoot 'partial.jtl'\n"
            "$lines = @('timeStamp,elapsed,label,responseCode,responseMessage,threadName,dataType,success,failureMessage,bytes,sentBytes,grpThreads,allThreads,URL,Latency,IdleTime,Connect,STAGE_NO,PHASE')\n"
            "foreach ($off in @(800, 820, 840, 860, 880, 1000, 1100, 1200, 1300)) {\n"
            "    $lines += ('{0},50,A,200,OK,TG 1-1,text,true,,100,10,1,1,http://h,40,0,0,1,EVAL' -f ($base + $off))\n"
            "}\n"
            "foreach ($k in 0..3) {\n"
            "    $lines += ('{0},250,B,200,OK,TG 1-1,text,true,,100,10,1,1,http://h,40,0,0,2,EVAL' -f ($base + 5000))\n"
            "}\n"
            "[IO.File]::WriteAllLines($path, $lines)\n"
            "$D = New-Data\n"
            "Read-JtlCsv $path $D\n"
            "$opt = @{ Pct = 90; RtLimit = 3000.0; ErrLimit = 1.0; Interval = 1; Plan = $null; EvalWindows = $null; IsPerf = $true; SlowMs = 0; Ttl = 60000.0; TtlSrc = ''; SummInt = 30; Gran = 60000.0; GranSrc = '' }\n"
            "$A = Get-Analysis $D $opt\n"
            "$b0 = @($A.Buckets | Where-Object { $_.Start -eq $base })[0]\n"
            "$bLast = @($A.Buckets | Where-Object { $_.Start -eq ($base + 5000) })[0]\n"
            "$sumN = 0L; foreach ($b in $A.Buckets) { $sumN += $b.N }\n"
            "$p1 = $A.Stage.Phase[11]; $p2 = $A.Stage.Phase[19]\n"
            "@{ N=$A.N; SumN=$sumN; B0N=$b0.N; B0Tps=$b0.Tps; B0Eff=$b0.Eff; LastN=$bLast.N; LastTps=$bLast.Tps; LastEff=$bLast.Eff;"
            " P1N=$p1.N; P1Span=($p1.LastEnd - $p1.FirstTs); P2N=$p2.N; P2Span=($p2.LastEnd - $p2.FirstTs) } | ConvertTo-Json -Compress\n")
        self.assertEqual(rc, 0, out)
        result = json.loads(out)
        self.assertEqual(result['N'], 13)
        self.assertEqual(result['SumN'], 13)
        self.assertEqual(result['B0N'], 5)
        self.assertAlmostEqual(result['B0Eff'], 0.2)
        self.assertAlmostEqual(result['B0Tps'], 25.0)
        self.assertEqual(result['LastN'], 4)
        self.assertAlmostEqual(result['LastEff'], 0.001)
        self.assertAlmostEqual(result['LastTps'], 4000.0)
        self.assertEqual(result['P1N'], 9)
        self.assertEqual(result['P1Span'], 550)
        self.assertEqual(result['P2N'], 4)
        self.assertEqual(result['P2Span'], 250)

    def test_spike_analysis_server_side_periodic_stall(self):
        """毎分 17 秒に IN の API だけが 0.8 秒止まる（サーバ側）: 約 60 秒の周期・毎分 17 秒・処理待ち・IN だけ・JMeter 側の停止なし・
        新規接続と無関係（time_to_live と同じ約 60 秒でも、再接続が原因ではないと示す）。-SlowThreshold で基準を変えられる。"""
        with workdir() as td:
            folder = td / 'result' / 'spike_server'
            write_spike(folder, 'server')
            rc, out = run_report('-i', folder, '-o', td / 'server.xlsx')
            self.assertEqual(rc, 0, out)
            self.check_package(td / 'server.xlsx')
            book = Book(td / 'server.xlsx')
            self.assertEqual(book.names[3], '周期・スパイク分析')
            self.check_consistency(book)
            kv = self.spike_kv(book)
            self.assertTrue(kv['遅延サンプルの基準'].startswith('API ごとに、応答時間が中央値の 2 倍以上'), kv)
            self.assertTrue(kv['スパイクの周期'].startswith('約 60.0 秒'), kv)
            self.assertIn('毎分 17 秒前後', kv['スパイクの時刻（毎分の何秒目か）'])
            self.assertTrue(kv['遅延の主な内訳（増分）'].startswith('サーバの処理待ち'), kv)
            self.assertIn('新規接続と遅延の関係はありません', kv['新規接続と遅延'])
            self.assertIn('httpclient4.time_to_live = 60,000 ms（プロパティの値） と一致', kv['スレッドごとの再接続の間隔'])
            self.assertTrue(kv['JMeter 側の一時停止の兆候'].startswith('なし'), kv)
            text = book.text('周期・スパイク分析')
            self.assertIn('JMeter の再接続はスパイクの原因ではありません', text)
            self.assertIn('スパイクは集計グループ IN の API で起きており、SF の API では起きていません', text)
            self.assertIn('summariser', text)
            rows = book.rows('周期・スパイク分析')
            grp = dict((c.get('B'), c.get('I')) for c in rows.values() if c.get('B') in ('IN', 'SF'))
            self.assertEqual(grp, {'IN': 'あり', 'SF': 'なし'})
            # 毎分の秒の表: 17 秒の行に、すべてのスパイクの山がある
            som = dict((c.get('B'), c) for c in rows.values() if str(c.get('B', '')).endswith(' 秒') and 'F' in c)
            self.assertEqual(som['17 秒']['F'], max(c['F'] for c in som.values()))
            found = self.findings(book)
            self.assertIn(('注意', 'スパイク・周期', '全体'), found)
            self.assertIn('約 60.0 秒の周期', found[('注意', 'スパイク・周期', '全体')][0])
            self.assertIn('サーバ側の定期処理', found[('注意', 'スパイク・周期', '全体')][1])
            self.assertNotIn(('注意', '接続', '全体'), found)
            self.assertNotIn(('注意', '実行環境', 'JMeter'), found)
            self.assertIn('周期・スパイク分析シート', book.text('サマリー'))
            self.assertIn('周期・スパイク分析', str(book.rows('時系列')[3]['B']))
            self.assertIn('-SlowThreshold', book.text('試験情報'))
            items = self.check_items(td / 'server.xlsx', td / 'server_Items.xlsx')
            names = [x[1] for x in items['周期・スパイク分析']]
            for name in ('スパイクの周期', '時刻の秒ごとの遅延の割合', '応答時間（1 秒ごと・ms）', '主な API（遅延件数）', 'スパイクでの遅延', '再接続の間隔（スレッドごと）'):
                self.assertIn(name, names)
            self.assertIn('時刻の秒ごとの遅延の割合', chart_titles(book))
            # -SlowThreshold: すべての API に同じ基準
            rc, out = run_report('-i', folder, '-o', td / 'fixed.xlsx', '-SlowThreshold', '600')
            self.assertEqual(rc, 0, out)
            fixed = Book(td / 'fixed.xlsx')
            self.assertEqual(self.spike_kv(fixed)['遅延サンプルの基準'], '応答時間が 600 ms 以上（-SlowThreshold で指定）')
            api = [c for c in fixed.rows('周期・スパイク分析').values() if str(c.get('C', '')).startswith('API0') and isinstance(c.get('E'), float)]
            self.assertEqual(sorted(set(c['E'] for c in api)), [600.0])

    def test_spike_analysis_slow_reconnects_and_jmeter_pause(self):
        """ttl: 新規接続（time_to_live による作り直し）だけが遅い → 接続の確立が原因（R29）。全体のスパイクにはならない。
        client: JMeter が止まる → すべてのグループで遅延・リクエストの開始の空白（R30）。"""
        with workdir() as td:
            folder = td / 'result' / 'spike_ttl'
            write_spike(folder, 'ttl')
            rc, out = run_report('-i', folder, '-o', td / 'ttl.xlsx')
            self.assertEqual(rc, 0, out)
            book = Book(td / 'ttl.xlsx')
            self.check_consistency(book)
            kv = self.spike_kv(book)
            self.assertTrue(kv['遅延の主な内訳（増分）'].startswith('接続の確立（Connect）'), kv)
            self.assertIn('新規接続のリクエストが遅延しやすい状態です', kv['新規接続と遅延'])
            self.assertIn('と一致', kv['スレッドごとの再接続の間隔'])
            found = self.findings(book)
            self.assertIn(('注意', '接続', '全体'), found)
            self.assertIn('httpclient4.time_to_live', found[('注意', '接続', '全体')][1])
            self.assertNotIn(('注意', 'スパイク・周期', '全体'), found, 'スレッドごとに時刻の異なる再接続は、全体のスパイクにしない')
            self.check_items(td / 'ttl.xlsx', td / 'ttl_Items.xlsx')

            folder = td / 'result' / 'spike_client'
            write_spike(folder, 'client')
            rc, out = run_report('-i', folder, '-o', td / 'client.xlsx')
            self.assertEqual(rc, 0, out)
            book = Book(td / 'client.xlsx')
            self.check_consistency(book)
            kv = self.spike_kv(book)
            self.assertTrue(kv['JMeter 側の一時停止の兆候'].startswith('あり'), kv)
            self.assertTrue(kv['スパイクの周期'].startswith('約 60.0 秒'), kv)
            found = self.findings(book)
            self.assertIn(('注意', '実行環境', 'JMeter'), found)
            self.assertIn('JVM_ARGS', found[('注意', '実行環境', 'JMeter')][1])
            self.assertIn('JMeter（負荷をかける側）の一時停止', found[('注意', 'スパイク・周期', '全体')][1])
            self.assertIn('すべての集計グループ（IN・SF）の API で同時に起きています', book.text('周期・スパイク分析'))
            self.check_items(td / 'client.xlsx', td / 'client_Items.xlsx')

    def test_short_rows_are_not_counted_as_a_nameless_thread_group(self):
        """見出しで threadName を後ろの列にした JTL の短い行（threadName が無い）を、名前の無いスレッドグループとして数えない。
        短い失敗行も読み込みを止めずにエラーとして数える（スレッド名は 1 か所で、行の長さを確かめて読む）。"""
        with workdir() as td:
            (td / 'r').mkdir()
            (td / 'r' / 'result.jtl').write_text('timeStamp,elapsed,label,success,threadName\n1700000000001,10,GET /a,true,TG 1-1\n'
                                                 '1700000000002,12,GET /b,true\n'
                                                 '1700000000003,13,GET /c,false\n'
                                                 '1700000000004,14,GET /c,false,TG 1-2\n', encoding='utf-8', newline='')
            rc, out = run_report('-i', td / 'r', '-o', td / 'short.xlsx')
            self.assertEqual(rc, 0, out)
            book = Book(td / 'short.xlsx')
            rows = book.rows('API別統計')
            head = [r for r, c in rows.items() if c.get('B') == 'スレッドグループ'][0]
            self.assertEqual([c.get('B') for r, c in sorted(rows.items()) if r > head], ['TG'])
            total = [c for c in rows.values() if c.get('C') == '全体（合計）'][0]
            self.assertEqual((total['F'], total['G']), (4, 2))
            errs = book.rows('エラー分析')
            head = [r for r, c in errs.items() if str(c.get('B', '')).startswith('エラーの例（JTL')][0]
            self.assertEqual(sorted(c.get('D') for r, c in errs.items() if r > head + 1 and c.get('D') in ('GET /c',)), ['GET /c', 'GET /c'])

    def test_distribution_bucket_names_do_not_share_a_bound(self):
        """度数分布の区間の名前: 100 ms ちょうどは「0 ～ 100 ms」だけに数え、次の区間の名前は 101 ms から（同じ境界を隣の区間の始点に書かない）。"""
        with workdir() as td:
            (td / 'r').mkdir()
            (td / 'r' / 'result.jtl').write_text('timeStamp,elapsed,label,success\n1700000000001,100,GET /a,true\n', encoding='utf-8', newline='')
            rc, out = run_report('-i', td / 'r', '-o', td / 'dist.xlsx')
            self.assertEqual(rc, 0, out)
            book = Book(td / 'dist.xlsx')
            names = ['0 ～ 100 ms', '101 ～ 200 ms', '201 ～ 300 ms', '301 ～ 500 ms', '501 ～ 1,000 ms', '1,001 ～ 2,000 ms', '2,001 ～ 3,000 ms',
                     '3,001 ～ 5,000 ms', '5,001 ～ 10,000 ms', '10,000 ms 超']
            rows = book.rows('応答時間分布')
            overall = dict((c['B'], c.get('D')) for c in rows.values() if c.get('B') in names)
            self.assertEqual(list(overall), names)
            self.assertEqual(overall['0 ～ 100 ms'], 1)
            self.assertEqual([overall[n] for n in names[1:]], [0] * 9)
            # API 別の表の列名も同じ名前（境界の値が、2 つの区間の名前に出ない）
            api_head = [c for c in rows.values() if c.get('B') == 'API（ラベル）' and '0 ～ 100 ms' in c.values()][0]
            cols = [v for k, v in sorted(api_head.items(), key=lambda kv: (len(kv[0]), kv[0])) if v in names]
            self.assertEqual(cols, names)
            starts = [n.split(' ～ ')[0] for n in names if ' ～ ' in n]
            ends = [n.split(' ～ ')[1].replace(' ms', '') for n in names if ' ～ ' in n]
            self.assertFalse(set(starts) & set(ends), (starts, ends))
            items = self.check_items(td / 'dist.xlsx', td / 'dist_Items.xlsx')
            desc = [x[3] for x in items['応答時間分布'] if x[1] == '応答時間の範囲'][0]
            self.assertIn('101～200', desc)
            self.assertIn('100 ms は「0 ～ 100 ms」', desc)

    def test_spike_groups_not_judged_are_not_called_all(self):
        """集計グループ IN だけがスパイクで遅延し、SF はスパイク中の件数が少なく判定していない場合: 所見に「すべての集計グループ」「同時」と
        書かず、SF を判定していないこと（件数）を書く。両方を判定できた場合の「同時」の文は test_spike_analysis_slow_reconnects_and_jmeter_pause。"""
        with workdir() as td:
            folder = td / 'result' / 'spike_sparse_sf'
            write_spike(folder, 'server', sf_threads=1, sf_interval=29.0)
            rc, out = run_report('-i', folder, '-o', td / 'sparse.xlsx')
            self.assertEqual(rc, 0, out)
            book = Book(td / 'sparse.xlsx')
            rows = book.rows('周期・スパイク分析')
            grp = dict((c.get('B'), c) for c in rows.values() if c.get('B') in ('IN', 'SF') and 'I' in c)
            self.assertEqual(grp['IN']['I'], 'あり')
            self.assertEqual(grp['SF']['I'], '－（件数不足）')
            self.assertLess(grp['SF']['F'], 5)
            text = book.text('周期・スパイク分析')
            self.assertNotIn('すべての集計グループ', text)
            self.assertIn('スパイクは集計グループ IN の API で起きています。集計グループ SF（スパイク中 %d 件）は、スパイク中の件数が少ない（5 件未満）ため、'
                          'スパイクで遅延したかを判定していません。' % int(grp['SF']['F']), text)
            self.assertIn('すべてのグループで同時に起きたか（JMeter・ネットワーク・共通の基盤の問題か）は、この結果からは判断できません。', text)

    def test_guide_and_base64_are_current(self):
        with workdir() as td:
            rc, out = run_report('-Guide', '-o', td / 'guide.xlsx')
            self.assertEqual(rc, 0, out)
            self.check_package(td / 'guide.xlsx')
            with zipfile.ZipFile(str(td / 'guide.xlsx')) as a, zipfile.ZipFile(str(GUIDE)) as b:
                self.assertEqual(sorted(a.namelist()), sorted(b.namelist()))
                for name in a.namelist():
                    if name == 'docProps/core.xml':
                        continue   # 作成日時
                    self.assertEqual(a.read(name), b.read(name), 'docs の説明書が最新ではありません（-Guide で再出力）: ' + name)
        # 説明書の中の番号の参照（No.7・R04 など）は、説明書に載っている番号だけを指す
        book = Book(GUIDE)
        basic = book.rows('基本指標')
        numbers = set(int(cells['B']) for cells in basic.values() if isinstance(cells.get('B'), float))
        for n in re.findall(r'No\.(\d+)', book.text('基本指標')):
            self.assertIn(int(n), numbers, '基本指標の No.%s' % n)
        ids = set(str(cells.get('B')) for cells in book.rows('判定ロジック').values())
        for name in book.names:
            text = book.text(name)
            for rid in re.findall(r'\bR\d\d\b', text):
                self.assertIn(rid, ids, '%s: 判定ロジックの ID %s' % (name, rid))
            self.assertIsNone(re.search('[①-⓿❶-➓㉑-㉟㊱-㊿]', text), name)
        b64 = GUIDE_B64.read_bytes()
        self.assertNotIn(b'\n', b64, 'GitHub のコピーボタンで復元できるよう改行なしの 1 行')
        self.assertEqual(base64.b64decode(b64), GUIDE.read_bytes(), 'Base64 の内容が docs の xlsx と一致すること')

    def _run_ps_harness(self, ps_code, shell=None):
        """PowerShell ハーネスを一時スクリプトで実行し、(終了コード, 出力) を返す（shell: 使う PowerShell。既定は POWERSHELL）。"""
        with workdir() as hd:
            harness = hd / 'harness.ps1'
            harness.write_bytes(b'\xef\xbb\xbf' + ps_code.replace('\r\n', '\n').replace('\n', '\r\n').encode('utf-8'))
            cmd = [shell or POWERSHELL, '-NoLogo', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(harness)]
            result = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=300)
            try:
                out = result.stdout.decode('utf-8')
            except UnicodeDecodeError:
                out = result.stdout.decode('cp932', errors='replace')
            return result.returncode, out

    def test_auto_detect_input_candidates_and_display_names(self):
        """同階層の input 配下から出力可能なディレクトリだけを自動認識し、わかりやすい選択名と重複しない出力名を作ること。"""
        import shutil
        with workdir() as td:
            app = td / 'app'
            app.mkdir()
            shutil.copy2(str(REPORT), str(app / 'jmeter_report.ps1'))
            shutil.copy2(str(ROOT / 'jmeter_report.bat'), str(app / 'jmeter_report.bat'))
            inp = app / 'input'
            inp.mkdir()

            # 出力不可（無視すべきファイル・ディレクトリ）
            (inp / 'api_definition.csv').write_text('No,有効,API名,URL\n1,Y,テスト,https://example.test\n', encoding='utf-8')
            (inp / 'stb4').mkdir()
            (inp / 'stb4' / 'api_definition_stb4.csv').write_text('No,有効,API名,URL\n1,Y,テスト,https://example.test\n', encoding='utf-8')
            (inp / 'empty_dir').mkdir()
            (inp / 'only_log').mkdir()
            (inp / 'only_log' / 'jmeter.log').write_text('2026-11-08 10:00:00,001 INFO o.a.j.JMeter: Version 5.6.3\n', encoding='utf-8')
            (inp / 'only_summary').mkdir()
            (inp / 'only_summary' / 'perf_summary_X.csv').write_text('STAGE_NO,PHASE\n1,EVAL\n', encoding='utf-8')
            only_html = inp / 'only_html' / 'report'
            (only_html / 'content' / 'js').mkdir(parents=True)
            (only_html / 'sbadmin2-1.0.7').mkdir(parents=True)
            (only_html / 'statistics.json').write_text('{"Total":{"transaction":"Total","sampleCount":10,"errorCount":0}}', encoding='utf-8')
            (only_html / 'index.html').write_text('<html></html>', encoding='utf-8')

            # 出力可能 1: standard 構成（HTML レポート・ログ・JTL あり）
            std_dir = inp / 'api_test_20261108_100000'
            write_standard(std_dir)
            (std_dir / 'report' / 'index.html').write_text('<html></html>', encoding='utf-8')
            (std_dir / 'report' / 'content').mkdir()

            # 出力可能 2: perf 構成（ネストされた結果フォルダ + jmeter_<RUN_ID>.log）
            perf_dir = inp / '20261118_結合試験' / 'results' / 'P3_20261118_140500'
            write_perf(perf_dir, 'P3_20261118_140500')
            (perf_dir / 'jmeter_P3_20261118_140500.log').write_text(
                '2026-11-18 14:05:00,001 INFO o.a.j.JMeter: Version 5.6.3\n'
                '2026-11-18 14:05:01,000 INFO o.a.j.s.SaveService: Loading file: /opt/jmeter_test/STb4_FullPerfCapa.jmx\n',
                encoding='utf-8')

            # 出力可能 3 & 4: JTL 形式の CSV と、そのさらに配下にネストされた結果フォルダ
            csv_dir = inp / 'csv_jtl_run'
            csv_dir.mkdir()
            (csv_dir / 'results.csv').write_text(
                '\ufefftimeStamp,elapsed,label,responseCode,success,bytes\n%d,120,API01,200,true,500\n' % (T0 + 10000),
                encoding='utf-8')
            nested_dir = csv_dir / 'nested_retry'
            nested_dir.mkdir()
            (nested_dir / 'result.jtl').write_text(
                'timeStamp,elapsed,label,responseCode,success,bytes\n%d,150,API01,200,true,500\n' % (T0 + 20000),
                encoding='utf-8')

            # 出力可能 5: api_result.log のみ（JTL なし）
            apilog_dir = inp / 'log_only_run'
            apilog_dir.mkdir()
            (apilog_dir / 'api_result.log').write_text(
                '日時\t結果\tステータス\t応答時間ms\t受信バイト\tラベル\tリクエスト\tスレッド\tメッセージ\n'
                '2026-11-09 11:00:00.000\tOK\t200\t120\t500\tAPI01\tGET http://127.0.0.1/a\tTG 1-1\tOK\n',
                encoding='utf-8')

            # 出力可能 6 & 7: 親フォルダ違いで同名の RUN ID（衝突回避の検証）
            for env_name in ('envA', 'envB'):
                d = inp / env_name / 'dup_run'
                d.mkdir(parents=True)
                (d / 'result.jtl').write_text(
                    'timeStamp,elapsed,label,responseCode,success,bytes\n%d,100,API01,200,true,400\n' % (T0 + 30000),
                    encoding='utf-8')

            # 出力可能 8: 角括弧・空白・括弧を含むフォルダ名
            special_dir = inp / 'special [1]' / 'run (a)'
            special_dir.mkdir(parents=True)
            (special_dir / 'result.jtl').write_text(
                'timeStamp,elapsed,label,responseCode,success,bytes\n%d,110,API01,200,true,400\n' % (T0 + 40000),
                encoding='utf-8')

            json_out = td / 'candidates.json'
            ps = (
                "$ErrorActionPreference = 'Stop'\n"
                ". '%s'\n"
                "$inDir = Get-DefaultInputDir\n"
                "$outDir = Get-DefaultOutputDir\n"
                "$cands = Get-ReportCandidates $inDir\n"
                "$payload = @{\n"
                "  DefaultInput = $inDir\n"
                "  DefaultOutput = $outDir\n"
                "  Candidates = @($cands | ForEach-Object {\n"
                "    @{ Dir = $_.Dir; RelPath = $_.RelPath; RelDisplay = $_.RelDisplay; RunId = $_.RunId;\n"
                "       StructLabel = $_.StructLabel; DisplayName = $_.DisplayName; DataSummary = $_.DataSummary;\n"
                "       SuggestedBaseName = $_.SuggestedBaseName; IsApiLogOnly = $_.IsApiLogOnly }\n"
                "  })\n"
                "}\n"
                "[System.IO.File]::WriteAllText('%s', ($payload | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($false)))\n"
            ) % (str(app / 'jmeter_report.ps1').replace("'", "''"), str(json_out).replace("'", "''"))
            rc, out = self._run_ps_harness(ps)
            self.assertEqual(rc, 0, out)
            data = json.loads(json_out.read_text(encoding='utf-8'))
            self.assertEqual(os.path.normcase(data['DefaultInput']), os.path.normcase(str(inp)))
            self.assertEqual(os.path.normcase(data['DefaultOutput']), os.path.normcase(str(app / 'output')))

            by_rel = dict((c['RelPath'], c) for c in data['Candidates'])
            expected_rels = {
                'api_test_20261108_100000',
                '20261118_結合試験\\results\\P3_20261118_140500',
                'csv_jtl_run',
                'csv_jtl_run\\nested_retry',
                'log_only_run',
                'envA\\dup_run',
                'envB\\dup_run',
                'special [1]\\run (a)',
            }
            self.assertEqual(set(by_rel.keys()), expected_rels, by_rel.keys())
            # わかりやすい選択名の確認
            perf_c = by_rel['20261118_結合試験\\results\\P3_20261118_140500']
            self.assertEqual(perf_c['StructLabel'], 'perf')
            self.assertIn('[perf]', perf_c['DisplayName'])
            self.assertIn('20261118_結合試験', perf_c['DisplayName'])
            self.assertIn('STb4_FullPerfCapa', perf_c['DisplayName'])
            self.assertIn('P3_STEP（高負荷・段階増加）', perf_c['DisplayName'])
            self.assertIn('[P3_20261118_140500]', perf_c['DisplayName'])
            self.assertNotIn('results', perf_c['DisplayName'])

            std_c = by_rel['api_test_20261108_100000']
            self.assertEqual(std_c['StructLabel'], 'standard')
            self.assertIn('[standard]', std_c['DisplayName'])
            self.assertIn('api_test_20261108_100000', std_c['DisplayName'])
            self.assertIn('600 件', std_c['DataSummary'])

            self.assertIn('(api_result.log のみ)', by_rel['log_only_run']['DisplayName'])
            self.assertTrue(by_rel['log_only_run']['IsApiLogOnly'])

            # 選択名・出力ベース名がすべて一意で衝突しないこと
            disp_names = [c['DisplayName'] for c in data['Candidates']]
            base_names = [c['SuggestedBaseName'].lower() for c in data['Candidates']]
            self.assertEqual(len(disp_names), len(set(disp_names)), disp_names)
            self.assertEqual(len(base_names), len(set(base_names)), base_names)
            self.assertEqual(by_rel['envA\\dup_run']['SuggestedBaseName'], 'JMeter_Report_envA_dup_run')
            self.assertEqual(by_rel['envB\\dup_run']['SuggestedBaseName'], 'JMeter_Report_envB_dup_run')
            self.assertEqual(perf_c['SuggestedBaseName'], 'JMeter_Report_P3_20261118_140500')

            # input 直下に JTL を置いた場合も認識すること
            (inp / 'result.jtl').write_text(
                'timeStamp,elapsed,label,responseCode,success,bytes\n%d,90,API01,200,true,300\n' % (T0 + 50000),
                encoding='utf-8')
            rc2, out2 = self._run_ps_harness(ps)
            self.assertEqual(rc2, 0, out2)
            data2 = json.loads(json_out.read_text(encoding='utf-8'))
            root_hits = [c for c in data2['Candidates'] if c['RelPath'] == '']
            self.assertEqual(len(root_hits), 1)
            self.assertEqual(root_hits[0]['RelDisplay'], '(input 直下)')

    @unittest.skipUnless(os.name == 'nt', 'Windows のみ（WinForms ダイアログ検証）')
    def test_selection_dialog_ui_and_default_output_end_to_end(self):
        """選択ダイアログ（WinForms）の操作・レイアウト・絞り込み・キャンセル・空状態と、同階層 output への一括レポート出力を検証する。"""
        import shutil
        with workdir() as td:
            app = td / 'app'
            app.mkdir()
            shutil.copy2(str(REPORT), str(app / 'jmeter_report.ps1'))
            shutil.copy2(str(ROOT / 'jmeter_report.bat'), str(app / 'jmeter_report.bat'))
            inp = app / 'input'
            inp.mkdir()
            (inp / 'api_definition.csv').write_text('No,有効,API名,URL\n1,Y,dummy,https://example.test\n', encoding='utf-8')

            # 出力可能な 4 フォルダ（perf / 同名重複 2 件 / api_result.log のみ）
            write_perf(inp / 'phase1' / 'results' / 'P3_UI', 'P3_UI')
            for env_name in ('envA', 'envB'):
                d = inp / env_name / 'same_run'
                d.mkdir(parents=True)
                lines = ['timeStamp,elapsed,label,responseCode,success,bytes']
                for i in range(40):
                    lines.append('%d,%d,API01_%s,200,true,500' % (T0 + i * 200, 100 + i, env_name))
                (d / 'result.jtl').write_text('\n'.join(lines) + '\n', encoding='utf-8')
            apilog_dir = inp / 'apilog_only'
            apilog_dir.mkdir()
            api_lines = ['日時\t結果\tステータス\t応答時間ms\t受信バイト\tラベル\tリクエスト\tスレッド\tメッセージ']
            for i in range(20):
                api_lines.append('2026-11-08 10:00:%02d.000\tOK\t200\t120\t500\tAPI01_LOG\tGET http://127.0.0.1/a\tTG 1-1\tOK' % i)
            (apilog_dir / 'api_result.log').write_text('\n'.join(api_lines) + '\n', encoding='utf-8')

            # 空の入力ディレクトリ（0 件時の空状態表示の検証用）
            empty_root = td / 'empty_in'
            empty_root.mkdir()

            res_json = td / 'ui_result.json'
            ps = (
                "$ErrorActionPreference = 'Stop'\n"
                ". '%s'\n"
                "$inDir = Get-DefaultInputDir\n"
                "$outDir = Get-DefaultOutputDir\n"
                "$checks = @{}\n"
                # 1. 空の入力フォルダ: 表示時に EmptyLabel が表示され、レポート出力ボタンが無効であること
                "$dEmpty = New-CandidateDialog '%s' $outDir\n"
                "try {\n"
                "  $tE = New-Object System.Windows.Forms.Timer; $tE.Interval = 80\n"
                "  $tE.Tag = @($dEmpty, $checks)\n"
                "  $tE.Add_Tick({\n"
                "    $this.Stop()\n"
                "    $d = $this.Tag[0]; $ck = $this.Tag[1]\n"
                "    $ck.EmptyRows = $d.Controls.Grid.Rows.Count\n"
                "    $ck.EmptyLabelVisible = [bool]$d.Controls.EmptyLabel.Visible\n"
                "    $ck.EmptyLabelText = [string]$d.Controls.EmptyLabel.Text\n"
                "    $ck.EmptyOkEnabled = [bool]$d.Controls.BtnOk.Enabled\n"
                "    $d.Controls.BtnCancel.PerformClick()\n"
                "  })\n"
                "  $dEmpty.Form.Add_Shown({ $tE.Start() })\n"
                "  [void]$dEmpty.Form.ShowDialog()\n"
                "  $tE.Dispose()\n"
                "} finally {\n"
                "  $dEmpty.Form.Dispose(); foreach ($fk in $dEmpty.Fonts.Keys) { $dEmpty.Fonts[$fk].Dispose() }\n"
                "}\n"
                # 2. キャンセル動作: ShowDialog が Cancel を返し Confirmed = false であること
                "$dCancel = New-CandidateDialog $inDir $outDir\n"
                "try {\n"
                "  $tC = New-Object System.Windows.Forms.Timer; $tC.Interval = 120\n"
                "  $tC.Tag = $dCancel\n"
                "  $tC.Add_Tick({ $this.Stop(); $this.Tag.Controls.BtnCancel.PerformClick() })\n"
                "  $dCancel.Form.Add_Shown({ $tC.Start() })\n"
                "  $drC = $dCancel.Form.ShowDialog()\n"
                "  $tC.Dispose()\n"
                "  $checks.CancelDialogResult = [string]$drC\n"
                "  $checks.CancelConfirmed = [bool]$dCancel.State.Confirmed\n"
                "} finally {\n"
                "  $dCancel.Form.Dispose(); foreach ($fk in $dCancel.Fonts.Keys) { $dCancel.Fonts[$fk].Dispose() }\n"
                "}\n"
                # 3. 通常の選択・絞り込み・全解除・全選択・ボタン配置検証・OK 確定 → output へ一括出力
                "$dlg = New-CandidateDialog $inDir $outDir\n"
                "try {\n"
                "  $tOk = New-Object System.Windows.Forms.Timer; $tOk.Interval = 120\n"
                "  $tOk.Tag = @($dlg, $checks, $outDir)\n"
                "  $tOk.Add_Tick({\n"
                "    $this.Stop()\n"
                "    $d = $this.Tag[0]; $ck = $this.Tag[1]; $od = $this.Tag[2]\n"
                "    $f = $d.Form\n"
                "    $ck.InitInput = $d.Controls.InputBox.Text\n"
                "    $ck.InitOutput = $d.Controls.OutputBox.Text\n"
                "    $ck.InitRows = $d.Controls.Grid.Rows.Count\n"
                "    $ck.InitChecked = $d.State.CheckedDirs.Count\n"
                "    $ck.InitDetailHasOutput = $d.Controls.DetailBox.Text.Contains($od)\n"
                "    $d.Controls.FilterBox.Text = 'envA'\n"
                "    $ck.FilteredRows = $d.Controls.Grid.Rows.Count\n"
                "    $d.Controls.BtnFilterClear.PerformClick()\n"
                "    $ck.AfterClearFilterRows = $d.Controls.Grid.Rows.Count\n"
                "    $d.Controls.BtnClearAll.PerformClick()\n"
                "    $ck.AfterClearAllChecked = $d.State.CheckedDirs.Count\n"
                "    $ck.AfterClearAllOkEnabled = [bool]$d.Controls.BtnOk.Enabled\n"
                "    $d.Controls.BtnSelectAll.PerformClick()\n"
                "    $ck.AfterSelectAllChecked = $d.State.CheckedDirs.Count\n"
                "    $ck.AfterSelectAllOkEnabled = [bool]$d.Controls.BtnOk.Enabled\n"
                "    $okPt = $f.PointToClient($d.Controls.BtnOk.PointToScreen([System.Drawing.Point]::Empty))\n"
                "    $cnPt = $f.PointToClient($d.Controls.BtnCancel.PointToScreen([System.Drawing.Point]::Empty))\n"
                "    $ck.OkInsideClient = ($okPt.X -ge 0 -and ($okPt.X + $d.Controls.BtnOk.Width) -le $f.ClientSize.Width -and $okPt.Y -ge 0 -and ($okPt.Y + $d.Controls.BtnOk.Height) -le $f.ClientSize.Height)\n"
                "    $ck.CancelInsideClient = ($cnPt.X -ge 0 -and ($cnPt.X + $d.Controls.BtnCancel.Width) -le $f.ClientSize.Width -and $cnPt.Y -ge 0 -and ($cnPt.Y + $d.Controls.BtnCancel.Height) -le $f.ClientSize.Height)\n"
                "    $d.Controls.BtnOk.PerformClick()\n"
                "  })\n"
                "  $dlg.Form.Add_Shown({ $tOk.Start() })\n"
                "  $dr = $dlg.Form.ShowDialog()\n"
                "  $tOk.Dispose()\n"
                "  $checks.OkDialogResult = [string]$dr\n"
                "  $checks.OkConfirmed = [bool]$dlg.State.Confirmed\n"
                "  $checks.SelectedCount = $dlg.State.Selected.Count\n"
                "  $selected = $dlg.State.Selected\n"
                "  $outTarget = $dlg.State.OutputTarget\n"
                "} finally {\n"
                "  $dlg.Form.Dispose(); foreach ($fk in $dlg.Fonts.Keys) { $dlg.Fonts[$fk].Dispose() }\n"
                "}\n"
                "$batch = Invoke-ReportBatch $selected $outTarget\n"
                "$checks.BatchSucceeded = $batch.Succeeded.Count\n"
                "$checks.BatchFailed = $batch.Failed.Count\n"
                "$checks.OutFiles = @($batch.Succeeded | ForEach-Object { $_.Result.OutPath })\n"
                "$checks.ItemsFiles = @($batch.Succeeded | ForEach-Object { $_.Result.ItemsPath })\n"
                "[System.IO.File]::WriteAllText('%s', ($checks | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($false)))\n"
            ) % (
                str(app / 'jmeter_report.ps1').replace("'", "''"),
                str(empty_root).replace("'", "''"),
                str(res_json).replace("'", "''"),
            )
            rc, out = self._run_ps_harness(ps)
            self.assertEqual(rc, 0, out)
            ck = json.loads(res_json.read_text(encoding='utf-8'))
            self.assertEqual(ck['EmptyRows'], 0)
            self.assertTrue(ck['EmptyLabelVisible'])
            self.assertIn('レポート出力可能なディレクトリが見つかりませんでした', ck['EmptyLabelText'])
            self.assertFalse(ck['EmptyOkEnabled'])
            self.assertEqual(ck['CancelDialogResult'], 'Cancel')
            self.assertFalse(ck['CancelConfirmed'])
            self.assertEqual(os.path.normcase(ck['InitInput']), os.path.normcase(str(inp)))
            self.assertEqual(os.path.normcase(ck['InitOutput']), os.path.normcase(str(app / 'output')))
            self.assertEqual(ck['InitRows'], 4)
            self.assertEqual(ck['InitChecked'], 1)
            self.assertTrue(ck['InitDetailHasOutput'])
            self.assertEqual(ck['FilteredRows'], 1)
            self.assertEqual(ck['AfterClearFilterRows'], 4)
            self.assertEqual(ck['AfterClearAllChecked'], 0)
            self.assertFalse(ck['AfterClearAllOkEnabled'])
            self.assertEqual(ck['AfterSelectAllChecked'], 4)
            self.assertTrue(ck['AfterSelectAllOkEnabled'])
            self.assertTrue(ck['OkInsideClient'], 'レポート出力ボタンがウィンドウ内に収まっていること')
            self.assertTrue(ck['CancelInsideClient'], 'キャンセルボタンがウィンドウ内に収まっていること')
            self.assertEqual(ck['OkDialogResult'], 'OK')
            self.assertTrue(ck['OkConfirmed'])
            self.assertEqual(ck['SelectedCount'], 4)
            self.assertEqual(ck['BatchSucceeded'], 4, out)
            self.assertEqual(ck['BatchFailed'], 0, out)

            # 同階層の output ディレクトリに 4 件すべてのレポートと項目一覧が衝突せず出力されていること
            out_dir = app / 'output'
            expected_reports = {
                'JMeter_Report_P3_UI.xlsx',
                'JMeter_Report_envA_same_run.xlsx',
                'JMeter_Report_envB_same_run.xlsx',
                'JMeter_Report_apilog_only.xlsx',
            }
            actual_reports = set(os.path.basename(p) for p in ck['OutFiles'])
            self.assertEqual(actual_reports, expected_reports)
            for rep_p, items_p in zip(ck['OutFiles'], ck['ItemsFiles']):
                rp = out_dir / os.path.basename(rep_p)
                ip = out_dir / os.path.basename(items_p)
                self.assertEqual(os.path.normcase(str(rp)), os.path.normcase(rep_p))
                self.assertTrue(rp.is_file(), rp)
                self.assertTrue(ip.is_file(), ip)
                self.check_package(rp)
                self.check_consistency(Book(rp))
                self.check_items(rp, ip)

    def test_cli_out_directory_and_bat_help(self):
        """-i と -o <フォルダ> の直接指定でそのフォルダにレポートが出力されること、および jmeter_report.bat -Help が動くこと。"""
        with workdir() as td:
            folder = td / 'run1'
            folder.mkdir()
            (folder / 'result.jtl').write_text(
                'timeStamp,elapsed,label,responseCode,success,bytes\n%d,100,API01,200,true,500\n' % T0,
                encoding='utf-8')
            out_dir = td / 'out_dir'
            out_dir.mkdir()
            rc, out = run_report('-i', folder, '-o', out_dir)
            self.assertEqual(rc, 0, out)
            rep = out_dir / 'JMeter_Report_run1.xlsx'
            self.assertTrue(rep.is_file(), out)
            self.assertTrue((out_dir / 'JMeter_Report_run1_Items.xlsx').is_file(), out)
            self.check_package(rep)
        if os.name == 'nt':
            bat_text = (ROOT / 'jmeter_report.bat').read_text(encoding='ascii')
            self.assertIn('-STA', bat_text, 'WinForms ダイアログ用に -STA を指定すること')
            r = subprocess.run(['cmd.exe', '/d', '/c', str(ROOT / 'jmeter_report.bat'), '-Help'],
                               stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
            self.assertEqual(r.returncode, 0, r.stdout)
            with workdir() as td2:
                run_dir = td2 / 'run_bat'
                run_dir.mkdir()
                (run_dir / 'result.jtl').write_text(
                    'timeStamp,elapsed,label,responseCode,success,bytes\n%d,100,API01,200,true,500\n' % T0,
                    encoding='utf-8')
                new_space_dir = td2 / 'new out dir'
                cmd_str = '"%s" -i "%s" -o "%s\\"' % (ROOT / 'jmeter_report.bat', run_dir, new_space_dir)
                r2 = subprocess.run('cmd.exe /d /c "%s"' % cmd_str,
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
                self.assertEqual(r2.returncode, 0, r2.stdout)
                self.assertTrue((new_space_dir / 'JMeter_Report_run_bat.xlsx').is_file(),
                                '末尾 \\ 付きの引用符フォルダ指定が新規フォルダ出力として扱われること')
                self.assertFalse((td2 / 'new out dir.xlsx').exists())

    @unittest.skipUnless(os.name == 'nt', 'Windows cmd が必要')
    def test_bat_preserves_exclamation_mark_in_script_directory_and_args(self):
        import shutil

        with workdir() as td:
            app = td / 'report!tools'
            app.mkdir()
            shutil.copy2(REPORT, app)
            shutil.copy2(ROOT / 'jmeter_report.bat', app)
            (app / 'result!test.jtl').write_text(
                f'timeStamp,elapsed,label,success\n{T0},25,API01,true\n', encoding='utf-8')
            cmd = 'cmd.exe /d /v:on /c jmeter_report.bat -i result^^!test.jtl -o output.xlsx'
            result = subprocess.run(cmd, cwd=app, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
            self.assertEqual(result.returncode, 0, result.stdout)
            self.assertTrue((app / 'output.xlsx').is_file())

    def test_audit_bugfix_regressions(self):
        """監査で修正した不具合（FATAL ログ・全件参考 EVAL・DURATION_SEC=0・JTL 内 EVAL の R20 誤検知・XML httpSample・ガイドのフォルダ指定）の回帰検証。"""
        with workdir() as td:
            # 1) FATAL ログの検知・XML <httpSample> の正常分類・Invoke-Guide のディレクトリ出力
            f1 = td / 'fatal_run'
            f1.mkdir()
            (f1 / 'result.jtl').write_text(
                '<?xml version="1.0" encoding="UTF-8"?>\n<testResults version="1.2">\n'
                '<httpSample t="50" lt="40" ct="5" ts="%d" s="true" lb="API01_ok" rc="200" rm="OK" tn="TG 1-1" by="100" sby="50" ng="1" na="1"/>\n'
                '</testResults>\n' % T0,
                encoding='utf-8')
            (f1 / 'jmeter.log').write_text(
                '2026-11-08 10:00:01,000 FATAL o.a.j.JMeter: Fatal error in test\n'
                '  at line1\n  at line2\n  at line3\n  at line4\n  java.lang.OutOfMemoryError: Java heap space\n',
                encoding='utf-8')
            rc, out = run_report('-i', f1, '-o', td / 'fatal_rep.xlsx')
            self.assertEqual(rc, 0, out)
            book = Book(td / 'fatal_rep.xlsx')
            summary = book.text('サマリー')
            log_sheet = book.text('ログ分析')
            err_sheet = book.text('エラー分析')
            self.assertIn('不合格', summary)
            self.assertIn('FATAL', summary)
            self.assertIn('FATAL', log_sheet)
            self.assertIn('OutOfMemoryError', summary)
            self.assertNotIn('HTTP 以外', err_sheet)

            # 2) perf_windows の DURATION_SEC=0・全 API 参考の EVAL・JTL のみ EVAL（R20 誤検知なし）
            f2 = td / 'P1_REF_ONLY'
            f2.mkdir()
            (f2 / 'result_P1_REF_ONLY.jtl').write_text(
                'timeStamp,elapsed,label,responseCode,success,bytes,API_ID,STAGE_NO,PHASE\n'
                '%d,20,API01_x,200,true,100,API01,1,EVAL\n'
                '%d,25,API01_x,200,true,100,API01,1,EVAL\n' % (T0, T0 + 1000),
                encoding='utf-8')
            (f2 / 'perf_windows_P1_REF_ONLY.csv').write_text(
                'RUN_ID,PATTERN,STAGE_NO,PHASE,START_TIME,END_TIME,DURATION_SEC,MEAS_FACTOR,BG_FACTOR\n'
                'P1_REF_ONLY,P1,1,RAMP,2026/11/08 09:59:00,2026/11/08 09:59:00,0,1.0,1.0\n'
                'P1_REF_ONLY,P1,1,EVAL,2026/11/08 10:00:00,2026/11/08 10:01:00,60,1.0,1.0\n',
                encoding='utf-8')
            (f2 / 'perf_summary_P1_REF_ONLY.csv').write_text(
                'RUN_ID,PATTERN,STAGE_NO,PHASE,WINDOW_START,WINDOW_END,WINDOW_SEC,ROW_TYPE,API_ID,CONTAINER,CATEGORY,LABEL,TARGET_FACTOR,'
                'TARGET_TPS,TARGET_COUNT,ACTUAL_COUNT,ACTUAL_TPS,DEVIATION_PCT,JUDGE,ERROR_COUNT,ERROR_PCT,AVG_MS,MIN_MS,P50_MS,P90_MS,P95_MS,P99_MS,MAX_MS,AVG_LATENCY_MS,AVG_CONNECT_MS\n'
                'P1_REF_ONLY,P1,1,EVAL,2026/11/08 10:00:00,2026/11/08 10:01:00,60,API,API01,IN,計測,API01_x,1.0,0.05,3,2,0.0333,-33.33,参考,0,0.0,22.5,20,20,25,25,25,25,0,0\n',
                encoding='utf-8')
            rc2, out2 = run_report('-i', f2, '-o', td / 'ref_rep.xlsx')
            self.assertEqual(rc2, 0, out2)
            book2 = Book(td / 'ref_rep.xlsx')
            sum2 = book2.text('サマリー')
            self.assertNotIn('判定対象の 0 件すべて', sum2)
            self.assertNotIn('定常稼働の指示（steady）が無い', sum2)
            self.assertNotIn('NaN', sum2)
            self.assertNotIn('Infinity', sum2)
            self.assertNotIn('JTL と集計 CSV（perf_summary）の評価区間の件数', book2.text('試験情報'))

            # 3) -Guide -o <dir> がフォルダ内に JMeter_Report_Metrics_Guide.xlsx を出力すること
            gdir = td / 'guide_dir'
            gdir.mkdir()
            rc3, out3 = run_report('-Guide', '-o', gdir)
            self.assertEqual(rc3, 0, out3)
            self.assertTrue((gdir / 'JMeter_Report_Metrics_Guide.xlsx').is_file(), out3)
            self.assertTrue((gdir / 'JMeter_Report_Metrics_Guide_base64.txt').is_file(), out3)

    def _build_split_perf_zip(self, zip_path, run_id, host_name, send_only, apis_spec,
                              nested=True, err_count=0, log_warn='', log_err=''):
        """分散実行サーバ 1 台分の perf 構成結果 ZIP を作成する（JTL・perf_summary・perf_minutely・perf_windows・perf_plan・jmeter.log・error_detail.xml・statistics.json）。"""
        wins = [(1, 'RAMP', 0, 20, 1.0, 1.0), (1, 'EVAL', 20, 80, 1.0, 1.0),
                (2, 'TRANS', 80, 90, 1.0, 1.5), (2, 'EVAL', 90, 150, 1.5, 1.5)]
        prefix = (run_id + '/') if nested else ''
        rnd = random.Random(hash((run_id, send_only)) & 0xFFFFFFFF)
        jtl_rows = [JTL_HEAD.replace(',URL', '') + ',"API_ID","CONTAINER","CATEGORY","STAGE_NO","PHASE","TARGET_FACTOR"']
        err_xml_items = []
        per_api_eval = {}
        minutely_counts = {0: {}, 1: {}, 2: {}}
        all_samples = []
        tot_threads = sum(a['threads'] for a in apis_spec)
        for a in apis_spec:
            aid, lab, cont, cat = a['id'], a['label'], a['cont'], a['cat']
            err_rem = err_count if a is apis_spec[0] else 0
            for st, ph, sa, sb, f0, f1 in wins:
                rate = a['tps'] * f1
                cnt = int(round((sb - sa) * rate))
                eval_els = []
                eval_errs = 0
                for k in range(cnt):
                    ts = T0 + sa * 1000 + int(k * 1000 / max(rate, 0.1))
                    el = a['base_ms'] + (st - 1) * 40 + (k % 30)
                    ok = True
                    rc, rm, fm = '200', 'OK', ''
                    if ph == 'EVAL' and st == 1 and err_rem > 0:
                        ok = False; rc = '500'; rm = 'Internal Server Error'; fm = 'HTTPステータスが2xx以外'
                        err_rem -= 1; eval_errs += 1
                        err_xml_items.append(
                            '<httpSample t="%d" lt="%d" ct="2" ts="%d" s="false" lb="%s" rc="500" rm="Internal Server Error" '
                            'tn="TG_%s 1-1" by="250" sby="120" ng="%d" na="%d">'
                            '<assertionResult><name>共通_応答コード検証</name><failure>true</failure><error>false</error>'
                            '<failureMessage>HTTPステータスが2xx以外</failureMessage></assertionResult>'
                            '<responseData class="java.lang.String">{"err":"%s"}</responseData>'
                            '<java.net.URL>http://127.0.0.1/%s</java.net.URL><method>POST</method></httpSample>'
                            % (el, max(1, el - 5), ts, lab, aid, a['threads'], tot_threads, aid, aid.lower())
                        )
                    all_samples.append((ts, el, lab, ok, aid, cont, cat, st, ph))
                    if ph == 'EVAL':
                        eval_els.append(el)
                    m_idx = (ts - T0) // 60000
                    if m_idx in minutely_counts:
                        minutely_counts[m_idx][aid] = minutely_counts[m_idx].get(aid, 0) + 1
                    jtl_rows.append(','.join(csv_field(x) for x in [
                        ts, el, lab, rc, rm, 'TG_%s 1-1' % aid, 'text', str(ok).lower(), fm,
                        500, 200, a['threads'], tot_threads, max(1, el - 4), 0, 2,
                        aid, cont, cat, st, ph, '%.4f' % f1
                    ]))
                if ph == 'EVAL':
                    per_api_eval[(st, aid)] = (a, cnt, eval_errs, eval_els, f1, sb - sa)

        # perf_windows
        w_lines = ['\ufeffSTAGE_NO,PHASE,FACTOR_M_START,FACTOR_M_END,FACTOR_B_START,FACTOR_B_END,START,END,DURATION_SEC,START_MS,END_MS,REPORT_START_DATE,REPORT_END_DATE']
        for st, ph, sa, sb, f0, f1 in wins:
            w_lines.append('%d,%s,%.4f,%.4f,%.4f,%.4f,2026/11/08 10:%02d:%02d,2026/11/08 10:%02d:%02d,%d,%d,%d,x,y' % (
                st, ph, f0, f1, f0, f1, sa // 60, sa % 60, sb // 60, sb % 60, sb - sa, T0 + sa * 1000, T0 + sb * 1000))

        # perf_plan (target-only)
        p_lines = [
            '==================== 性能試験 実行計画 ====================',
            'パターン          : P3_STEP（高負荷・段階増加）  (PATTERN=P3)',
            '負荷倍率（段階）  : 1.0000,1.5000',
            'Ramp-Up           : 20 秒 ／ 段階間Ramp-Up: 10 秒 ／ 定常(各段階): 60 秒（うち安定待ち 0 秒）',
            '総実行時間        : 150 秒 (0:02:30)',
            '計測APIの呼出方式 : independent ／ 背景負荷の倍率: follow',
            '送信対象          : SEND_ONLY=%s（対象 API のみを送信・集計）→ 対象 %d 件: %s' % (
                send_only, len(apis_spec), ' '.join(a['id'] for a in apis_spec)),
        ]
        for a in apis_spec:
            p_lines.append('  %-34s [%s/%s] 100%%=%9.4f件/s(%9.0f件/時)  最大倍率時=%9.4f件/s  スレッド=%d[自動]  1スレッドの送信間隔(最大倍率時)=%.2f秒' % (
                a['label'], a['cat'], a['cont'], a['tps'], a['tps'] * 3600, a['tps'] * 1.5, a['threads'], a['threads'] / (a['tps'] * 1.5)))

        # perf_summary (server-local API rows + server-local TOTAL)
        s_lines = ['\ufeffSTAGE_NO,PHASE,WINDOW_START,WINDOW_END,WINDOW_SEC,ROW_TYPE,API_ID,CONTAINER,CATEGORY,LABEL,TARGET_FACTOR,'
                   'TARGET_TPS,TARGET_COUNT,ACTUAL_COUNT,ACTUAL_TPS,DEVIATION_PCT,JUDGE,ERROR_COUNT,ERROR_PCT,'
                   'AVG_MS,MIN_MS,P50_MS,P90_MS,P95_MS,P99_MS,MAX_MS,AVG_LATENCY_MS,AVG_CONNECT_MS,'
                   'PER_MIN_TARGET,PER_MIN_MIN,PER_MIN_MAX,PER_MIN_MAX_DEV_PCT']
        for st, sa, sb in ((1, 20, 80), (2, 90, 150)):
            ws = '2026/11/08 10:%02d:%02d' % (sa // 60, sa % 60)
            we = '2026/11/08 10:%02d:%02d' % (sb // 60, sb % 60)
            tot_tgt = tot_cnt = tot_err = 0.0
            for a in apis_spec:
                _, cnt, errs, els, f1, dur = per_api_eval[(st, a['id'])]
                tgt_tps = a['tps'] * f1
                act_tps = cnt / float(dur)
                dev = (act_tps - tgt_tps) / tgt_tps * 100.0
                avg = sum(els) / float(len(els))
                s_lines.append('%d,EVAL,%s,%s,%d,API,%s,%s,%s,%s,%.4f,%.4f,%.1f,%d,%.4f,%.2f,OK,%d,%.2f,%.1f,%d,%.1f,%.1f,%.1f,%.1f,%d,%.1f,2.0,%.1f,%d,%d,0.0' % (
                    st, ws, we, dur, a['id'], a['cont'], a['cat'], a['label'], f1, tgt_tps, tgt_tps * dur, cnt, act_tps, dev,
                    errs, errs * 100.0 / cnt, avg, min(els), pct(els, 50), pct(els, 90), pct(els, 95), pct(els, 99), max(els), max(1.0, avg - 4),
                    tgt_tps * 60.0, cnt, cnt))
                tot_tgt += tgt_tps; tot_cnt += cnt; tot_err += errs
            s_lines.append('%d,EVAL,%s,%s,60,SUBTOTAL,TOTAL,-,-,【総合計】全API,,%.4f,%.1f,%d,%.4f,0.00,OK,%d,%.2f,100.0,50,100.0,120.0,125.0,130.0,150,95.0,2.0,%.1f,%d,%d,0.0' % (
                st, ws, we, tot_tgt, tot_tgt * 60, int(tot_cnt), tot_cnt / 60.0, int(tot_err), tot_err * 100.0 / tot_cnt,
                tot_tgt * 60.0, int(tot_cnt), int(tot_cnt)))

        # perf_minutely
        ids = [a['id'] for a in apis_spec]
        has_m = any(a['cat'] == '計測' for a in apis_spec)
        has_b = any(a['cat'] == '背景' for a in apis_spec)
        b_conts = sorted({a['cont'] for a in apis_spec if a['cat'] == '背景'})
        sub_cols = (['SUB_M'] if has_m else []) + ['SUB_B_' + c for c in b_conts] + (['SUB_B'] if has_b else []) + ['TOTAL']
        m_lines = ['\ufeff' + ','.join(['MINUTE_NO', 'MINUTE_START', 'STAGE_NO', 'PHASE'] + ids + sub_cols)]
        for mi, (stg, ph) in enumerate(((1, 'EVAL'), (2, 'EVAL'), (2, 'EVAL'))):
            mc = minutely_counts[mi]
            vals = [mc.get(aid, 0) for aid in ids]
            svals = []
            if has_m:
                svals.append(sum(mc.get(a['id'], 0) for a in apis_spec if a['cat'] == '計測'))
            for c in b_conts:
                svals.append(sum(mc.get(a['id'], 0) for a in apis_spec if a['cat'] == '背景' and a['cont'] == c))
            if has_b:
                svals.append(sum(mc.get(a['id'], 0) for a in apis_spec if a['cat'] == '背景'))
            svals.append(sum(vals))
            m_lines.append(','.join([str(mi + 1), '2026/11/08 10:%02d:00' % mi, str(stg), ph] + [str(x) for x in vals + svals]))

        # jmeter log (with transient .run_<RUN_ID>__ JMX path)
        l_lines = [
            '2026-11-08 10:00:00,001 INFO o.a.j.JMeter: Version 5.6.3',
            '2026-11-08 10:00:00,002 INFO o.a.j.JMeter: java.version=17.0.11',
            '2026-11-08 10:00:00,003 INFO o.a.j.JMeter: os.name=Linux',
            '2026-11-08 10:00:00,004 INFO o.a.j.JMeter: IP: 10.0.0.1 Name: %s' % host_name,
            '2026-11-08 10:00:00,005 INFO o.a.j.JMeter: Available Processors = 8',
            '2026-11-08 10:00:00,006 INFO o.a.j.JMeter: Max memory = 2147483648',
            '2026-11-08 10:00:00,007 INFO o.a.j.JMeter: file.encoding=UTF-8',
            '2026-11-08 10:00:00,010 INFO o.a.j.JMeter: Setting JMeter property: SEND_ONLY=%s' % send_only,
            '2026-11-08 10:00:00,011 INFO o.a.j.JMeter: Setting JMeter property: INTRA_HOST=https://api.example.test',
            '2026-11-08 10:00:00,020 INFO o.a.j.s.SaveService: Loading file: /opt/loadtest/.run_%s__STb4_FullPerfCapa.jmx' % run_id,
        ]
        for a in apis_spec:
            l_lines.append('2026-11-08 10:00:01,000 INFO o.a.j.e.StandardJMeterEngine: Starting %d threads for group TG_%s.' % (a['threads'], a['id']))
        l_lines.append('2026-11-08 10:00:01,500 INFO o.a.j.e.StandardJMeterEngine: All thread groups have been started')
        l_lines.append('2026-11-08 10:00:02,000 INFO o.a.j.m.J.C01: PERF 基準時刻T0=2026/11/08 10:00:00 許容 ±5%% (%s)' % send_only)
        if log_warn:
            l_lines.append('2026-11-08 10:00:30,000 WARN o.a.j.p.h.s.HTTPSamplerBase: %s' % log_warn)
        if log_err:
            l_lines.append('2026-11-08 10:00:40,000 ERROR o.a.j.t.JMeterThread: %s' % log_err)
        tot_n = len(all_samples)
        tot_e = sum(1 for s in all_samples if not s[3])
        l_lines.append('2026-11-08 10:00:30,000 INFO o.a.j.r.Summariser: summary +    %d in 00:00:30 =   10.0/s Avg:   120 Min:    50 Max:   250 Err:     %d (%.2f%%) Active: %d Started: %d Finished: 0' % (
            tot_n // 2, tot_e, tot_e * 100.0 / max(1, tot_n // 2), tot_threads, tot_threads))
        l_lines.append('2026-11-08 10:02:30,000 INFO o.a.j.r.Summariser: summary =    %d in 00:02:30 =   10.0/s Avg:   120 Min:    50 Max:   250 Err:     %d (%.2f%%)' % (
            tot_n, tot_e, tot_e * 100.0 / max(1, tot_n)))
        l_lines.append('2026-11-08 10:02:31,000 INFO o.a.j.e.StandardJMeterEngine: Notifying test listeners of end of test')

        # statistics.json
        stats = {'Total': {'transaction': 'Total', 'sampleCount': tot_n, 'errorCount': tot_e}}
        for a in apis_spec:
            sub = [s for s in all_samples if s[2] == a['label']]
            stats[a['label']] = {'transaction': a['label'], 'sampleCount': len(sub), 'errorCount': sum(1 for s in sub if not s[3])}

        with zipfile.ZipFile(str(zip_path), 'w', zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(prefix + 'result_%s.jtl' % run_id, ('\n'.join(jtl_rows) + '\n').encode('utf-8'))
            zf.writestr(prefix + 'perf_windows_%s.csv' % run_id, ('\r\n'.join(w_lines) + '\r\n').encode('utf-8'))
            zf.writestr(prefix + 'perf_plan_%s.txt' % run_id, ('\n'.join(p_lines) + '\n').encode('utf-8'))
            zf.writestr(prefix + 'perf_summary_%s.csv' % run_id, ('\r\n'.join(s_lines) + '\r\n').encode('utf-8'))
            zf.writestr(prefix + 'perf_minutely_%s.csv' % run_id, ('\r\n'.join(m_lines) + '\r\n').encode('utf-8'))
            zf.writestr(prefix + 'perf_report_cmds_%s.txt' % run_id, ('# cmds for %s\njmeter -g result_%s.jtl\n' % (send_only, run_id)).encode('utf-8'))
            zf.writestr(prefix + 'jmeter_%s.log' % run_id, ('\n'.join(l_lines) + '\n').encode('utf-8'))
            zf.writestr(prefix + 'report_all/statistics.json', json.dumps(stats, ensure_ascii=False).encode('utf-8'))
            if err_xml_items:
                xml_body = '<?xml version="1.0" encoding="UTF-8"?>\n<testResults version="1.2">\n' + '\n'.join(err_xml_items) + '\n</testResults>\n'
                zf.writestr(prefix + 'error_detail.xml', xml_body.encode('utf-8'))
        return all_samples

    def test_multi_zip_merge_perf_three_servers_and_recalculations(self):
        """3 サーバ分散実行（API01 / API02 / 背景負荷 B）の ZIP をマージし、通常と同じレポート構成・正確な小計再計算・スレッド合算・エラー詳細/ログ統合・項目一覧を検証する。"""
        with workdir() as td:
            z1 = td / 'srv1_api01.zip'
            z2 = td / 'srv2_api02.zip'
            z3 = td / 'srv3_bg.zip'
            s1 = self._build_split_perf_zip(
                z1, 'P3_SRV1', 'load-srv1', 'API01',
                [{'id': 'API01', 'label': 'API01_IN_計測_販売条件チェック', 'cont': 'IN', 'cat': '計測', 'tps': 2.0, 'threads': 10, 'base_ms': 100}],
                nested=True, err_count=2, log_warn='Server1 sample warning 123',
            )
            s2 = self._build_split_perf_zip(
                z2, 'P3_SRV2', 'load-srv2', 'API02',
                [{'id': 'API02', 'label': 'API02_IN_計測_例表シミュレーション算出', 'cont': 'IN', 'cat': '計測', 'tps': 2.0, 'threads': 12, 'base_ms': 150}],
                nested=True, err_count=3, log_err='Server2 thread error 456',
            )
            s3 = self._build_split_perf_zip(
                z3, 'P3_SRV3', 'load-srv3', 'B',
                [{'id': 'API03', 'label': 'API03_IN_背景_販売条件チェック', 'cont': 'IN', 'cat': '背景', 'tps': 1.0, 'threads': 4, 'base_ms': 80},
                 {'id': 'API07', 'label': 'API07_SF_背景_契約内容照会', 'cont': 'SF', 'cat': '背景', 'tps': 1.0, 'threads': 2, 'base_ms': 90}],
                nested=False, err_count=1, log_warn='Server1 sample warning 789',
            )
            all_s = s1 + s2 + s3
            out_dir = td / 'merged_out'
            out_dir.mkdir()
            # CLI -MergeZip（カンマ区切り・-Base64）
            rc, out = run_report('-MergeZip', '%s,%s,%s' % (z1, z2, z3), '-o', out_dir, '-Base64')
            self.assertEqual(rc, 0, out)
            xlsx_list = [p for p in out_dir.glob('*.xlsx') if not p.name.endswith('_Items.xlsx')]
            self.assertEqual(len(xlsx_list), 1, out)
            rep_path = xlsx_list[0]
            items_path = out_dir / (rep_path.stem + '_Items.xlsx')
            b64_path = out_dir / (rep_path.stem + '_base64.txt')
            self.assertTrue(items_path.is_file())
            self.assertTrue(b64_path.is_file())
            self.assertEqual(base64.b64decode(b64_path.read_bytes()), rep_path.read_bytes())

            self.check_package(rep_path)
            book = Book(rep_path)
            self.assertEqual(book.names, ['サマリー', 'API別統計', '時系列', '周期・スパイク分析', '応答時間分布', 'エラー分析', '送信量判定', 'ステージ別', '1分値推移', 'ログ分析', '試験情報'])
            self.check_consistency(book)
            self.check_view(book)
            self.check_items(rep_path, items_path)

            # サマリー: 合算件数・合算最大スレッド数 (10+12+6=28)・一時 JMX 名 .run_ の非漏洩・マージ元 ZIP 表示
            summary_txt = book.text('サマリー')
            self.assertIn('STb4_FullPerfCapa.jmx', summary_txt)
            self.assertNotIn('.run_P3_SRV', summary_txt)
            self.assertIn('マージ元 ZIP', summary_txt)
            self.assertIn('srv1_api01.zip', summary_txt)
            self.assertIn('28（送信元別の区間最大を合算）', summary_txt)
            self.assertIn('送信元ごとに最大値の発生時刻が異なる場合があります', book.text('時系列'))
            # 総リクエスト数の一致
            api_rows = book.rows('API別統計')
            tot_row = [r for r in api_rows.values() if r.get('C') == '全体（合計）'][0]
            self.assertEqual(int(tot_row['F']), len(all_s))
            self.assertEqual(int(tot_row['G']), 6)

            # エラー分析: 3 ZIP の error_detail.xml が統合（2 + 3 + 1 = 6 件）
            err_txt = book.text('エラー分析')
            self.assertIn('error_detail.xml（3 件の ZIP から統合）', err_txt)
            self.assertIn('API01_IN_計測_販売条件チェック', err_txt)
            self.assertIn('API02_IN_計測_例表シミュレーション算出', err_txt)
            self.assertIn('API03_IN_背景_販売条件チェック', err_txt)

            # 送信量判定: 再計算された全小計（SUB_M / SUB_B_IN / SUB_B_SF / SUB_B / CONT_IN / CONT_SF / TOTAL）が存在し正確であること
            judge_rows = book.rows('送信量判定')
            sub_ids = {r.get('C') for r in judge_rows.values() if r.get('B') == '小計'}
            self.assertEqual(sub_ids, {'SUB_M', 'SUB_B_IN', 'SUB_B_SF', 'SUB_B', 'CONT_IN', 'CONT_SF', 'TOTAL'})
            s1_sub_m = [r for r in judge_rows.values() if r.get('B') == '小計' and r.get('C') == 'SUB_M'][0]
            s1_meas_els = [x[1] for x in all_s if x[7] == 1 and x[8] == 'EVAL' and x[6] == '計測']
            self.assertEqual(int(s1_sub_m['M']), len(s1_meas_els))
            self.assertAlmostEqual(float(s1_sub_m['Q']), pct(s1_meas_els, 90), places=0)
            s1_total = [r for r in judge_rows.values() if r.get('B') == '小計' and r.get('C') == 'TOTAL'][0]
            s1_all_els = [x[1] for x in all_s if x[7] == 1 and x[8] == 'EVAL']
            self.assertEqual(int(s1_total['M']), len(s1_all_els))
            self.assertAlmostEqual(float(s1_total['H']), 6.0, places=2)  # 2+2+1+1 = 6.0 TPS

            # 1分値推移: 全 4 API と再計算小計列があること
            min_txt = book.text('1分値推移')
            for col_name in ('API01', 'API02', 'API03', 'API07', '計測 計', '背景 IN', '背景 SF', '背景 計', '総合計'):
                self.assertIn(col_name, min_txt)

            # ログ分析: 3 サーバのホスト・WARN/ERROR 集約・PERF タグ付き行
            log_txt = book.text('ログ分析')
            for h in ('load-srv1', 'load-srv2', 'load-srv3'):
                self.assertIn(h, log_txt)
            self.assertIn('Server1 sample warning', log_txt)
            self.assertIn('Server2 thread error', log_txt)
            self.assertIn('[srv1_api01]', log_txt)
            self.assertIn('[srv3_bg]', log_txt)

            # 試験情報: マージ元 ZIP 一覧 + データ照合すべて一致（差あり 0）
            info_txt = book.text('試験情報')
            self.assertIn('マージ元 ZIP 一覧', info_txt)
            for zn in ('srv1_api01.zip', 'srv2_api02.zip', 'srv3_bg.zip'):
                self.assertIn(zn, info_txt)
            self.assertGreaterEqual(info_txt.count('一致'), 3)
            self.assertNotIn('差あり', info_txt)

            # jmeter_report.bat -MergeZip 経由でも動作すること
            if os.name == 'nt':
                bat_out = td / 'bat_merged.xlsx'
                cmd_str = '"%s" -MergeZip "%s,%s,%s" -o "%s"' % (ROOT / 'jmeter_report.bat', z1, z2, z3, bat_out)
                r_bat = subprocess.run('cmd.exe /d /c "%s"' % cmd_str,
                                       stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=180)
                self.assertEqual(r_bat.returncode, 0, r_bat.stdout)
                self.assertTrue(bat_out.is_file())
                self.assertTrue((td / 'bat_merged_Items.xlsx').is_file())

    def test_merge_keeps_partial_jtl_and_minutely_out_of_aggregate_metrics(self):
        with workdir() as td:
            z1, z2 = td / 'server1.zip', td / 'server2.zip'
            z2_full = td / 'server2_full.zip'
            apis = [{'id': 'API01', 'label': 'API01_IN_計測_照会', 'cont': 'IN', 'cat': '計測',
                     'tps': 2.0, 'threads': 4, 'base_ms': 100}]
            s1 = self._build_split_perf_zip(z1, 'P3_SRV1', 'server1', 'API01', apis)
            s2 = self._build_split_perf_zip(z2_full, 'P3_SRV2', 'server2', 'API01',
                                            [dict(apis[0], base_ms=300)])
            with zipfile.ZipFile(z2_full) as source, zipfile.ZipFile(z2, 'w') as dest:
                for name in source.namelist():
                    if 'perf_minutely_' in name:
                        continue
                    data = source.read(name)
                    if name.endswith('.jtl'):
                        lines = data.splitlines(keepends=True)
                        data = b''.join([lines[0]] + [line for line in lines[1:] if b',EVAL,' not in line])
                        self.assertLess(len(data), sum(map(len, lines)))
                    dest.writestr(name, data)

            target = td / 'merged.xlsx'
            rc, out = run_report('-z', f'{z1},{z2}', '-o', target)
            self.assertEqual(rc, 0, out)
            book = Book(target)
            self.assertNotIn('1分値推移', book.names)
            self.assertIn('perf_minutely', out)
            rows = book.rows('送信量判定').values()
            total = next(row for row in rows if row.get('C') == 'TOTAL')
            self.assertEqual(total['M'], sum(sample[7:9] == (1, 'EVAL') for sample in s1 + s2))
            self.assertIsNone(total.get('Q'))
            self.assertIsNone(total.get('U'))
            self.assertIn('差あり', book.text('試験情報'))

    def test_multi_zip_merge_dialog_ui_and_edge_cases(self):
        """複数 ZIP マージの異常系（1件のみ・Zip-Slip・JTL なし）、standard 構成 2 ZIP マージ、WinForms ダイアログ切替 UI を検証する。"""
        import shutil
        with workdir() as td:
            # 1) 異常系: 1 ZIP のみ
            z_one = td / 'only1.zip'
            with zipfile.ZipFile(str(z_one), 'w') as zf:
                zf.writestr('result.jtl', 'timeStamp,elapsed,label,responseCode,success,bytes\n%d,50,API01,200,true,100\n' % T0)
            rc1, out1 = run_report('-MergeZip', z_one)
            self.assertNotEqual(rc1, 0)
            self.assertIn('2 つ以上', out1)

            # 2) 異常系: Zip-Slip（ディレクトリトラバーサル）拒否
            z_slip = td / 'slip.zip'
            with zipfile.ZipFile(str(z_slip), 'w') as zf:
                zf.writestr('../escape.txt', 'bad')
                zf.writestr('result.jtl', 'timeStamp,elapsed,label,responseCode,success,bytes\n%d,50,API01,200,true,100\n' % T0)
            rc2, out2 = run_report('-MergeZip', '%s,%s' % (z_one, z_slip), '-o', td / 'slip.xlsx')
            self.assertNotEqual(rc2, 0)
            self.assertIn('不正なパス', out2)

            # 3) 異常系: JTL なしの ZIP
            z_empty = td / 'no_jtl.zip'
            with zipfile.ZipFile(str(z_empty), 'w') as zf:
                zf.writestr('readme.txt', 'no jtl here')
            rc3, out3 = run_report('-MergeZip', '%s,%s' % (z_one, z_empty), '-o', td / 'empty.xlsx')
            self.assertNotEqual(rc3, 0)
            self.assertIn('見つかりません', out3)

            # 4) standard 構成 2 ZIP マージ（同一 API が 2 サーバに分散）
            z_st1 = td / 'std1.zip'
            z_st2 = td / 'std2.zip'
            for zp, base_el, th in ((z_st1, 100, 4), (z_st2, 200, 6)):
                rows = [JTL_HEAD]
                for i in range(25):
                    rows.append('%d,%d,API01_共通,200,OK,TG 1-1,text,true,,400,100,%d,%d,http://127.0.0.1/x,50,0,1' % (T0 + i * 1000, base_el + i, th, th))
                with zipfile.ZipFile(str(zp), 'w') as zf:
                    zf.writestr('run/result.jtl', ('\n'.join(rows) + '\n').encode('utf-8'))
            std_out = td / 'std_merged.xlsx'
            rc4, out4 = run_report('-MergeZip', '%s,%s' % (z_st1, z_st2), '-o', std_out)
            self.assertEqual(rc4, 0, out4)
            self.check_package(std_out)
            b_std = Book(std_out)
            self.assertEqual(b_std.names, ['サマリー', 'API別統計', '時系列', '周期・スパイク分析', '応答時間分布', 'エラー分析', 'ログ分析', '試験情報'])
            self.check_consistency(b_std)
            self.check_items(std_out, td / 'std_merged_Items.xlsx')
            self.assertIn('50 件', b_std.text('サマリー'))
            self.assertIn('10', b_std.text('サマリー'))  # 最大スレッド数 4 + 6 = 10

            # 5) WinForms ダイアログ: 通常出力 ⇔ 複数 ZIP マージ出力の切替・ZIP 検出・2件未満で無効・マージ出力実行
            if os.name == 'nt':
                app = td / 'app'
                app.mkdir()
                shutil.copy2(str(REPORT), str(app / 'jmeter_report.ps1'))
                inp = app / 'input'
                inp.mkdir()
                self._build_split_perf_zip(inp / 's1.zip', 'P3_U1', 'h1', 'API01',
                                           [{'id': 'API01', 'label': 'API01_IN_計測_販売条件チェック', 'cont': 'IN', 'cat': '計測', 'tps': 1.0, 'threads': 5, 'base_ms': 80}])
                self._build_split_perf_zip(inp / 's2.zip', 'P3_U2', 'h2', 'API02',
                                           [{'id': 'API02', 'label': 'API02_IN_計測_例表シミュレーション算出', 'cont': 'IN', 'cat': '計測', 'tps': 1.0, 'threads': 5, 'base_ms': 90}])
                res_json = td / 'merge_ui.json'
                ps = (
                    "$ErrorActionPreference = 'Stop'\n"
                    ". '%s'\n"
                    "$inDir = Get-DefaultInputDir; $outDir = Get-DefaultOutputDir\n"
                    "$ck = @{}\n"
                    "$dlg = New-CandidateDialog $inDir $outDir\n"
                    "try {\n"
                    "  $tm = New-Object System.Windows.Forms.Timer; $tm.Interval = 120\n"
                    "  $tm.Tag = @($dlg, $ck)\n"
                    "  $tm.Add_Tick({\n"
                    "    $this.Stop()\n"
                    "    $d = $this.Tag[0]; $c = $this.Tag[1]; $f = $d.Form\n"
                    "    $c.InitMode = $d.State.Mode\n"
                    "    $d.Controls.RadioMergeZip.Checked = $true\n"
                    "    $c.MergeMode = $d.State.Mode\n"
                    "    $c.ZipPanelVisible = [bool]$d.Controls.ZipPanel.Visible\n"
                    "    $c.ZipRows = $d.Controls.ZipGrid.Rows.Count\n"
                    "    $c.ZipCheckedInit = $d.State.CheckedZips.Count\n"
                    "    $c.OkEnabledTwo = [bool]$d.Controls.BtnOk.Enabled\n"
                    "    $c.OkTextMerge = $d.Controls.BtnOk.Text\n"
                    "    Toggle-ZipGridRowCheck $d.State 0\n"
                    "    $c.OkEnabledOne = [bool]$d.Controls.BtnOk.Enabled\n"
                    "    Toggle-ZipGridRowCheck $d.State 0\n"
                    "    $d.Controls.MergedNameBox.Text = 'Custom_Merged_UI'\n"
                    "    $c.DetailHasPreview = $d.Controls.DetailBox.Text.Contains('Custom_Merged_UI.xlsx')\n"
                    "    $okPt = $f.PointToClient($d.Controls.BtnOk.PointToScreen([System.Drawing.Point]::Empty))\n"
                    "    $cnPt = $f.PointToClient($d.Controls.BtnCancel.PointToScreen([System.Drawing.Point]::Empty))\n"
                    "    $c.OkInside = ($okPt.X -ge 0 -and ($okPt.X + $d.Controls.BtnOk.Width) -le $f.ClientSize.Width -and $okPt.Y -ge 0 -and ($okPt.Y + $d.Controls.BtnOk.Height) -le $f.ClientSize.Height)\n"
                    "    $c.CancelInside = ($cnPt.X -ge 0 -and ($cnPt.X + $d.Controls.BtnCancel.Width) -le $f.ClientSize.Width -and $cnPt.Y -ge 0 -and ($cnPt.Y + $d.Controls.BtnCancel.Height) -le $f.ClientSize.Height)\n"
                    "    $d.Controls.BtnOk.PerformClick()\n"
                    "  })\n"
                    "  $dlg.Form.Add_Shown({ $tm.Start() })\n"
                    "  $dr = $dlg.Form.ShowDialog(); $tm.Dispose()\n"
                    "  $ck.DialogResult = [string]$dr\n"
                    "  $ck.Confirmed = [bool]$dlg.State.Confirmed\n"
                    "  $ck.SelectedZips = $dlg.State.SelectedZips.Count\n"
                    "  $resolved = Resolve-MergedOutputPath $dlg.State.SelectedZips $dlg.State.OutputTarget $dlg.State.MergedFileName\n"
                    "  $zpaths = @($dlg.State.SelectedZips | ForEach-Object { $_.ZipPath })\n"
                    "  $res = Invoke-MergedZipReport -ZipPaths $zpaths -TargetOut $resolved.OutPath -CustomBaseName $dlg.State.MergedFileName\n"
                    "  $ck.OutPath = $res.OutPath; $ck.ItemsPath = $res.ItemsPath\n"
                    "} finally {\n"
                    "  $dlg.Form.Dispose(); foreach ($fk in $dlg.Fonts.Keys) { $dlg.Fonts[$fk].Dispose() }\n"
                    "}\n"
                    "[IO.File]::WriteAllText('%s', ($ck | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding($false)))\n"
                ) % (str(app / 'jmeter_report.ps1').replace("'", "''"), str(res_json).replace("'", "''"))
                rc_ui, out_ui = self._run_ps_harness(ps)
                self.assertEqual(rc_ui, 0, out_ui)
                ck = json.loads(res_json.read_text(encoding='utf-8'))
                self.assertEqual(ck['InitMode'], 'Normal')
                self.assertEqual(ck['MergeMode'], 'MergeZip')
                self.assertTrue(ck['ZipPanelVisible'])
                self.assertEqual(ck['ZipRows'], 2)
                self.assertEqual(ck['ZipCheckedInit'], 2)
                self.assertTrue(ck['OkEnabledTwo'])
                self.assertFalse(ck['OkEnabledOne'])
                self.assertEqual(ck['OkTextMerge'], 'マージして出力')
                self.assertTrue(ck['DetailHasPreview'])
                self.assertTrue(ck['OkInside'])
                self.assertTrue(ck['CancelInside'])
                self.assertEqual(ck['DialogResult'], 'OK')
                self.assertTrue(ck['Confirmed'])
                self.assertEqual(ck['SelectedZips'], 2)
                rp = pathlib.Path(ck['OutPath']) if 'pathlib' in globals() else __import__('pathlib').Path(ck['OutPath'])
                ip = __import__('pathlib').Path(ck['ItemsPath'])
                self.assertEqual(rp.name, 'Custom_Merged_UI.xlsx')
                self.assertTrue(rp.is_file())
                self.assertTrue(ip.is_file())
                self.check_package(rp)
                self.check_consistency(Book(rp))
                self.check_items(rp, ip)

    def test_merge_zip_deduplication_and_atomic_save(self):
        """同一 ZIP 重複除去（表記ゆれ・カンマ含むファイル名・同内容別ファイル）と、ロック時の原子保存保護（本体/_Items.xlsx）を検証する。"""
        import ctypes
        import shutil
        with workdir() as td:
            z1 = td / 'srv1.zip'
            z2 = td / 'srv2.zip'
            s1 = self._build_split_perf_zip(
                z1, 'P3_D1', 'host1', 'API01',
                [{'id': 'API01', 'label': 'API01_IN_計測_照会', 'cont': 'IN', 'cat': '計測', 'tps': 1.0, 'threads': 4, 'base_ms': 80}],
            )
            s2 = self._build_split_perf_zip(
                z2, 'P3_D2', 'host2', 'API02',
                [{'id': 'API02', 'label': 'API02_IN_計測_登録', 'cont': 'IN', 'cat': '計測', 'tps': 1.0, 'threads': 6, 'base_ms': 90}],
            )

            # 1) 同一 ZIP の重複指定・相対/大文字小文字違い → 1 件になり 2 つ以上エラー。既存の出力・_Items.xlsx は無傷
            existing_out = td / 'keep.xlsx'
            existing_items = td / 'keep_Items.xlsx'
            keep_bytes = b'KEEP_MAIN_BYTES'
            keep_items_bytes = b'KEEP_ITEMS_BYTES'
            existing_out.write_bytes(keep_bytes)
            existing_items.write_bytes(keep_items_bytes)
            sub = td / 'sub'
            sub.mkdir()
            alt_z1 = str(sub / '..' / 'SRV1.ZIP')
            for spec in ('%s,%s' % (z1, z1), '%s,%s' % (z1, alt_z1)):
                with self.subTest(dup_only=spec):
                    rc, out = run_report('-MergeZip', spec, '-o', existing_out)
                    self.assertNotEqual(rc, 0, out)
                    self.assertIn('2 つ以上', out)
                    self.assertEqual(existing_out.read_bytes(), keep_bytes)
                    self.assertEqual(existing_items.read_bytes(), keep_items_bytes)

            # 2) A, A, B → 重複除去されて A, B と同件数・同ソース数（2 件）になる
            out_ab = td / 'ab.xlsx'
            out_aab = td / 'aab.xlsx'
            rc_ab, log_ab = run_report('-MergeZip', '%s,%s' % (z1, z2), '-o', out_ab)
            self.assertEqual(rc_ab, 0, log_ab)
            rc_aab, log_aab = run_report('-MergeZip', '%s,%s,%s' % (z1, alt_z1, z2), '-o', out_aab)
            self.assertEqual(rc_aab, 0, log_aab)
            self.assertIn('重複', log_aab)
            b_ab, b_aab = Book(out_ab), Book(out_aab)
            tot_ab = [r for r in b_ab.rows('API別統計').values() if r.get('C') == '全体（合計）'][0]['F']
            tot_aab = [r for r in b_aab.rows('API別統計').values() if r.get('C') == '全体（合計）'][0]['F']
            self.assertEqual(int(tot_aab), int(tot_ab))
            self.assertEqual(int(tot_aab), len(s1) + len(s2))
            self.assertIn('2 件', b_aab.text('試験情報'))

            # 3) カンマを含むファイル名を ; 区切りで渡しても壊れない
            zc1 = td / 'srv,1.zip'
            zc2 = td / 'srv,2.zip'
            shutil.copy2(str(z1), str(zc1))
            shutil.copy2(str(z2), str(zc2))
            out_comma = td / 'comma_names.xlsx'
            rc_c, log_c = run_report('-MergeZip', '%s;%s' % (zc1, zc2), '-o', out_comma)
            self.assertEqual(rc_c, 0, log_c)
            self.assertTrue(out_comma.is_file())

            # 4) 内容・RUN_ID が同一でも別ファイルなら両方合算する
            z1_copy = td / 'srv1_copy.zip'
            shutil.copy2(str(z1), str(z1_copy))
            out_same_content = td / 'same_content.xlsx'
            rc_sc, log_sc = run_report('-MergeZip', '%s,%s' % (z1, z1_copy), '-o', out_same_content)
            self.assertEqual(rc_sc, 0, log_sc)
            b_sc = Book(out_same_content)
            tot_sc = [r for r in b_sc.rows('API別統計').values() if r.get('C') == '全体（合計）'][0]['F']
            self.assertEqual(int(tot_sc), len(s1) * 2)

            # 5) 原子保存（Windows 排他ロック時）: 本体ロック時は元ファイル無傷、_Items.xlsx ロック時は本体成功 + _Items 失敗を明示し旧 _Items 無傷
            if os.name == 'nt':
                folder = td / 'single_res'
                write_standard(folder)
                target = td / 'atomic_rep.xlsx'
                target_items = td / 'atomic_rep_Items.xlsx'
                rc_init, log_init = run_report('-i', folder, '-o', target)
                self.assertEqual(rc_init, 0, log_init)
                orig_main = target.read_bytes()
                orig_items = target_items.read_bytes()

                k32 = ctypes.windll.kernel32
                k32.CreateFileW.restype = ctypes.c_void_p
                k32.CreateFileW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p,
                                            ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p]
                k32.CloseHandle.argtypes = [ctypes.c_void_p]

                # (a) 本体 .xlsx を排他ロック → 失敗・元バイト列保持・.tmp 残存なし
                h1 = k32.CreateFileW(str(target), 0xC0000000, 0, None, 3, 0x80, None)
                self.assertNotEqual(h1, ctypes.c_void_p(-1).value)
                try:
                    rc_l1, log_l1 = run_report('-i', folder, '-o', target)
                    self.assertNotEqual(rc_l1, 0, log_l1)
                finally:
                    k32.CloseHandle(h1)
                self.assertEqual(target.read_bytes(), orig_main)
                self.assertEqual(list(td.glob('*.tmp')), [])

                # (b) _Items.xlsx を排他ロック → 失敗・本体保存済かつ項目一覧失敗の旨を出力・旧 _Items バイト列保持・.tmp 残存なし
                h2 = k32.CreateFileW(str(target_items), 0xC0000000, 0, None, 3, 0x80, None)
                self.assertNotEqual(h2, ctypes.c_void_p(-1).value)
                try:
                    rc_l2, log_l2 = run_report('-i', folder, '-o', target)
                    self.assertNotEqual(rc_l2, 0, log_l2)
                    self.assertIn('レポート本体は保存済み', log_l2)
                    self.assertIn('項目一覧', log_l2)
                finally:
                    k32.CloseHandle(h2)
                self.assertEqual(target_items.read_bytes(), orig_items)
                self.assertEqual(list(td.glob('*.tmp')), [])
                self.check_package(target)

    def test_audit_regressions_delimiter_runid_parsed_merge_and_spike(self):
        """区切り文字誤検出（引用内カンマ+数字）・相対URL・曖昧マルチランログ隔離・api_result.log直指定・ParseD NaN拒否・3回スパイク周期表記・CONTAINER='-'除外・部分perf_summaryフォールバックを検証。"""
        with workdir() as td:
            # 1) セミコロン区切り・見出しなし・引用内に ",100," を含むラベル + 相対 URL
            semi = td / 'semi.jtl'
            semi.write_text(
                '1700000000000;25;"API01,100,foo";200;OK;TG 1-1;text;true;;100;40;2;2;/api/v1/items;15;0;3\n',
                encoding='utf-8')
            out_semi = td / 'semi.xlsx'
            rc, log = run_report('-i', semi, '-o', out_semi)
            self.assertEqual(rc, 0, log)
            b_semi = Book(out_semi)
            rows = [r for r in b_semi.rows('API別統計').values() if r.get('C') == 'API01,100,foo' and r.get('F') == 1]
            self.assertEqual(len(rows), 1, b_semi.text('API別統計'))
            self.assertEqual(rows[0]['U'], 15)
            self.assertEqual(rows[0]['V'], 3)
            self.check_items(out_semi, td / 'semi_Items.xlsx')

            # 2) result.jtl と result_OTHER.jtl + jmeter_OTHER.log の混在時、別 RUN_ID のログを紐付けず「未使用（別の RUN_ID）」と表示
            amb = td / 'ambig'
            amb.mkdir()
            (amb / 'result.jtl').write_text('timeStamp,elapsed,label,success\n1700000000000,10,API01,true\n', encoding='utf-8')
            (amb / 'result_OTHER.jtl').write_text('timeStamp,elapsed,label,success\n1700000000000,20,API99,true\n', encoding='utf-8')
            (amb / 'jmeter_OTHER.log').write_text('2026-11-08 10:00:01,000 FATAL o.a.j.JMeter: unrelated boom\n', encoding='utf-8')
            out_amb = td / 'amb.xlsx'
            rc2, log2 = run_report('-i', amb, '-o', out_amb)
            self.assertEqual(rc2, 0, log2)
            b_amb = Book(out_amb)
            self.assertNotIn('unrelated boom', b_amb.text('ログ分析'))
            self.assertIn('未使用（別の RUN_ID）', b_amb.text('試験情報'))
            # bytes 列なし時は '-' を表示
            api_r = [r for r in b_amb.rows('API別統計').values() if r.get('C') == 'API01'][0]
            self.assertEqual(api_r['R'], '-')
            self.assertEqual(api_r['T'], '-')

            # 3) api_result.log を -i で直接ファイル指定しても集計できること
            al_dir = td / 'apilog_only'
            al_dir.mkdir()
            al_file = al_dir / 'api_result.log'
            al_file.write_text('2026-11-08 10:00:00.000\tOK\t200\t12\t120\tAPI01\tGET https://example.test/a\tTG 1-1\tOK\n', encoding='utf-8')
            out_al = td / 'apilog.xlsx'
            rc3, log3 = run_report('-i', al_file, '-o', out_al)
            self.assertEqual(rc3, 0, log3)
            self.assertIn('1 件', Book(out_al).text('サマリー'))

            # 4) 日またぎ + BucketSec < 60 の時系列は秒付き (MM/dd HH:mm:ss) で区別されること
            mid = td / 'midnight.jtl'
            mid.write_text(
                'timeStamp,elapsed,label,success\n'
                '2026-11-08 23:59:58.100,10,API01,true\n'
                '2026-11-09 00:00:02.100,12,API01,true\n',
                encoding='utf-8')
            out_mid = td / 'midnight.xlsx'
            rc4, log4 = run_report('-i', mid, '-o', out_mid)
            self.assertEqual(rc4, 0, log4)
            ts_txt = Book(out_mid).text('時系列')
            self.assertIn('11/08 23:59:58', ts_txt)
            self.assertIn('11/09 00:00:02', ts_txt)

            # 5) ちょうど 3 回のスパイクでは周期を「明確な周期はありません」と誤表記しないこと（4 回未満）
            sp3 = td / 'spike3.jtl'
            sp_lines = ['timeStamp,elapsed,label,responseCode,success,threadName,allThreads,Latency,Connect']
            base_ts = 1700000000000
            for sec in range(180):
                is_sp = sec in (20, 80, 140)
                for k in range(5):
                    el = 900 if is_sp else 50
                    sp_lines.append('%d,%d,API01,200,true,TG 1-%d,5,%d,0' % (base_ts + sec * 1000 + k * 10, el, k + 1, el - 5))
            sp3.write_text('\n'.join(sp_lines) + '\n', encoding='utf-8')
            out_sp3 = td / 'spike3.xlsx'
            rc5, log5 = run_report('-i', sp3, '-o', out_sp3)
            self.assertEqual(rc5, 0, log5)
            sp_txt = Book(out_sp3).text('周期・スパイク分析')
            self.assertIn('4 回未満', sp_txt)
            self.assertNotIn('明確な周期はありません', sp_txt)

            # 6) ParseD の NaN/Infinity 拒否・Expand-ResultZipSafe のコロン拒否・Get-StageStats 空CATEGORY除外・Merge-PerfSummaries CONTAINER='-'除外
            ps = (
                "$ErrorActionPreference = 'Stop'\n"
                ". '%s'\n"
                "if ($null -ne (ParseD 'NaN')) { throw 'NaN accepted' }\n"
                "if ($null -ne (ParseD 'Infinity')) { throw 'Inf accepted' }\n"
                "if ($null -ne (ParseD '-Infinity')) { throw '-Inf accepted' }\n"
                "if ((ParseD '12.5') -ne 12.5) { throw 'valid double rejected' }\n"
                "$D = New-Data; $D.Has.Perf = $true; [void](Add-Label $D 'API_EMPTY'); $D.LInfo[0].Cat = ''; $D.LInfo[0].Cont = '-'\n"
                "$D.Ts.Add(1700000000000L); $D.El.Add(10); $D.Ok.Add($true); $D.Li.Add(0); $D.St.Add(1); $D.Ph.Add(3); $D.Lt.Add(5); $D.Cn.Add(0); $D.N = 1\n"
                "$sg = Get-StageStats $D @{ N=1; L=1 } ($D.Ts.ToArray()) ($D.El.ToArray()) ($D.Ok.ToArray()) ($D.Li.ToArray()) @{ Pct=90 }\n"
                "if ($sg.Cat.ContainsKey(2)) { throw 'empty category classified as meas' }\n"
                "$sl = New-Object System.Collections.Generic.List[object]\n"
                "$sl.Add(@{ Stage=1; Phase='EVAL'; WinStart='2026/11/08 10:00:00'; WinEnd='2026/11/08 10:01:00'; WinSec=60; RowType='API'; ApiId='API01'; Cont='-'; Cat='背景'; Label='API_EMPTY'; Factor=1.0; TargetTps=1.0; TargetCount=60.0; ActualCount=1.0; ActualTps=0.02; Dev=-98.0; Judge='NG'; Err=0.0; ErrPct=0.0; Avg=10.0; Min=10.0; P50=10.0; P90=10.0; P95=10.0; P99=10.0; Max=10.0; AvgLat=5.0; AvgCon=0.0 })\n"
                "$m = Merge-PerfSummaries @(,$sl) $D $null $null 5.0\n"
                "if (@($m | Where-Object { $_.ApiId -eq 'CONT_-' -or $_.ApiId -eq 'SUB_B_-' }).Count -gt 0) { throw 'CONT_- created' }\n"
                "Write-Output 'UNIT_OK'\n"
            ) % str(REPORT).replace("'", "''")
            rc6, out6 = self._run_ps_harness(ps)
            self.assertEqual(rc6, 0, out6)
            self.assertIn('UNIT_OK', out6)

            # 7) 部分 perf_summary（2 ZIP 中 1 件のみ perf_summary あり）時は警告して JTL から再計算
            zp1 = td / 'part1.zip'
            zp2 = td / 'part2.zip'
            self._build_split_perf_zip(zp1, 'P1_A', 'h1', 'API01',
                                       [{'id': 'API01', 'label': 'API01_IN_計測_A', 'cont': 'IN', 'cat': '計測', 'tps': 1.0, 'threads': 2, 'base_ms': 40}])
            self._build_split_perf_zip(zp2, 'P1_B', 'h2', 'API02',
                                       [{'id': 'API02', 'label': 'API02_IN_計測_B', 'cont': 'IN', 'cat': '計測', 'tps': 1.0, 'threads': 2, 'base_ms': 50}],
                                       include_summary=False) if 'include_summary' in self._build_split_perf_zip.__code__.co_varnames else None
            if not zp2.exists():
                self._build_split_perf_zip(zp2, 'P1_B', 'h2', 'API02',
                                           [{'id': 'API02', 'label': 'API02_IN_計測_B', 'cont': 'IN', 'cat': '計測', 'tps': 1.0, 'threads': 2, 'base_ms': 50}])
                zp2_clean = td / 'part2_nosum.zip'
                with zipfile.ZipFile(str(zp2), 'r') as zin, zipfile.ZipFile(str(zp2_clean), 'w') as zout:
                    for info in zin.infolist():
                        if 'perf_summary_' not in info.filename:
                            zout.writestr(info, zin.read(info.filename))
                zp2 = zp2_clean
            out_part = td / 'part_merged.xlsx'
            rc7, log7 = run_report('-MergeZip', '%s,%s' % (zp1, zp2), '-o', out_part)
            self.assertEqual(rc7, 0, log7)
            self.assertIn('統合 JTL から再計算します', log7)
            self.assertIn('JTL と実行計画から再計算', Book(out_part).text('送信量判定'))

            # 8) ZIP 内のコロン（ドライブ文字/代替ストリーム）拒否
            bad_zip = td / 'colon.zip'
            with zipfile.ZipFile(str(bad_zip), 'w') as zf:
                zf.writestr('C:/evil.txt', b'x')
            rc8, log8 = run_report('-MergeZip', '%s,%s' % (zp1, bad_zip), '-o', td / 'bad_zip.xlsx')
            self.assertNotEqual(rc8, 0, log8)

    def test_number_display_keeps_nonzero_values_and_drops_signed_zero(self):
        """文章の数値: 0 でない比率を 0.000%・0%・0.0% と書かず、小さい値ほど大きく表示しない（指定の桁で 0 に丸まる場合は 0 でない桁まで）。
        表示の桁で 0 に丸まる値は -0.0・+0.0% と書かない（PowerShell 7 の .NET は -0.04 を '-0.0' と書く）。
        計算した基準（基準の 80% など）は 2 進数の誤差の桁（2000.2400000000002）を書かない。Windows PowerShell 5.1 と PowerShell 7 で同じ表示。"""
        import shutil
        ratios = [1e-9, 1e-8, 5e-8, 1e-7, 1e-6, 4e-6, 1e-5, 4e-5, 9e-5, 1e-4, 4e-4, 4.9e-4, 5e-4, 1e-3, 4e-3, 4.9e-3, 5e-3, 1e-2, 0.5, 1.0]
        ps = ("$ErrorActionPreference = 'Stop'\n. '__REPORT__'\n"
              "$mono = @{}\n"
              "foreach ($dec in 0, 1, 2) { $mono[[string]$dec] = @(foreach ($r in @(__RATIOS__)) { Pc $r $dec }) }\n"
              "@{ Mono = $mono\n"
              "   Pc = @((Pc 0.0123), (Pc 0), (Pc 0.00005), (Pc 0.000001), (Pc 0.00000001), (Pc 0.004 0), (Pc 0.00004 0), (Pc 0.0004 1), (Pc 0.00009 1), (Pc 0.5 0))\n"
              "   Sgn = @((SgnPc -0.04), (SgnPc 0.04), (SgnPc 0), (SgnPc 12.34), (SgnPc -0.06), (SgnPc -12.34))\n"
              "   Num = @((Ms -0.04), (Ms 1234.4), (Ms 12.34), (N1 -0.04), (N0 -0.4), (N2 -0.004), (Tps -0.001), (N1 1234.56))\n"
              "   Lim = @((Format-Limit (2500.3 * 0.8)), (Format-Limit (1.1 * 0.8)), (Format-Limit 2500.5), (Format-Limit 3000)) } | ConvertTo-Json -Depth 4 -Compress\n"
              ).replace('__REPORT__', str(REPORT).replace("'", "''")).replace('__RATIOS__', ', '.join(repr(r) for r in ratios))
        shells = [POWERSHELL]
        pwsh = shutil.which('pwsh')
        if pwsh and os.path.normcase(pwsh) != os.path.normcase(POWERSHELL):
            shells.append(pwsh)
        for shell in shells:
            with self.subTest(shell=shell):
                rc, out = self._run_ps_harness(ps, shell)
                self.assertEqual(rc, 0, out)
                result = json.loads(out)
                for dec, texts in result['Mono'].items():
                    values = [float(t.rstrip('%')) for t in texts]
                    self.assertTrue(all(v > 0 for v in values), (dec, texts))
                    self.assertEqual(values, sorted(values), (dec, texts))
                self.assertEqual(result['Pc'], ['1.23%', '0.00%', '0.005%', '0.0001%', '0.000001%', '0.4%', '0.004%', '0.04%', '0.01%', '50%'])
                self.assertEqual(result['Sgn'], ['0.0%', '0.0%', '0.0%', '+12.3%', '-0.1%', '-12.3%'])
                self.assertEqual(result['Num'], ['0.0 ms', '1,234 ms', '12.3 ms', '0.0', '0', '0.00', '0.00 件/秒', '1,234.6'])
                self.assertEqual(result['Lim'], ['2000.24', '0.88', '2500.5', '3,000'])

    def test_partial_window_seconds_use_millisecond_bounds(self):
        """区間の秒数は perf_windows の START_MS / END_MS から求める（DURATION_SEC は C01 が切り捨てた整数秒）。perf_manual の中止の指示で
        20.9 秒で締めた評価区間の件/秒・目標件数・判定は、Z01 と同じく 20.9 秒で計算する（20 秒で割ると 43 件 → 2.15 件/秒・+7.5%・NG）。
        集計 CSV の WINDOW_SEC（四捨五入の整数秒）から件/秒を復元するのは、ACTUAL_TPS と小数 4 桁まで一致する場合だけ。"""
        import time
        t0 = T0
        sa, ea = t0 + 10000, t0 + 10000 + 20900
        label = 'API01_IN_計測_照会'

        def dt(ms):
            return time.strftime('%Y/%m/%d %H:%M:%S', time.localtime(ms // 1000))
        with workdir() as td:
            folder = td / 'PM_CUT'
            folder.mkdir()
            (folder / 'perf_windows_PM_CUT.csv').write_text('\r\n'.join([
                '﻿STAGE_NO,PHASE,FACTOR_M_START,FACTOR_M_END,FACTOR_B_START,FACTOR_B_END,START,END,DURATION_SEC,START_MS,END_MS,REPORT_START_DATE,REPORT_END_DATE',
                '1,RAMP,0.0000,1.0000,0.0000,1.0000,%s,%s,10,%d,%d,x,y' % (dt(t0), dt(sa), t0, sa),
                '1,EVAL,1.0000,1.0000,1.0000,1.0000,%s,%s,%d,%d,%d,x,y' % (dt(sa), dt(ea), (ea - sa) // 1000, sa, ea)]) + '\r\n', encoding='utf-8')
            (folder / 'perf_plan_PM_CUT.txt').write_text('\n'.join([
                'パターン          : P1_PEAK（ピーク負荷）  (PATTERN=P1)', '負荷倍率（段階）  : 1.0000',
                '  %-34s [計測/IN] 100%%=   2.0000件/s(     7200件/時)  最大倍率時=   2.0000件/s  スレッド=8[自動]  1スレッドの送信間隔(最大倍率時)=4.00秒' % label]) + '\n',
                encoding='utf-8')
            rows = ['timeStamp,elapsed,label,responseCode,success,API_ID,CONTAINER,CATEGORY,STAGE_NO,PHASE']
            rows += ['%d,100,%s,200,true,API01,IN,計測,1,RAMP' % (t0 + k * 500, label) for k in range(20)]
            rows += ['%d,100,%s,200,true,API01,IN,計測,1,EVAL' % (sa + k * 20900 // 43, label) for k in range(43)]
            (folder / 'result_PM_CUT.jtl').write_text('\n'.join(rows) + '\n', encoding='utf-8')
            out = td / 'pm_cut.xlsx'
            rc, log = run_report('-i', folder, '-o', out)
            self.assertEqual(rc, 0, log)
            book = Book(out)
            judge = [r for r in book.rows('送信量判定').values() if r.get('B') == 'API' and r.get('F') == label]
            self.assertEqual(len(judge), 1, book.text('送信量判定'))
            self.assertAlmostEqual(judge[0]['I'], 43 / 20.9, places=9)
            self.assertAlmostEqual(judge[0]['J'], (43 / 20.9 - 2) / 2 * 100, places=6)
            self.assertEqual(judge[0]['K'], 'OK')
            self.assertAlmostEqual(judge[0]['L'], 41.8, places=9)
            stage = list(book.rows('ステージ別').values())
            self.assertTrue(any(r.get('B') == label and isinstance(r.get('E'), float) and abs(r['E'] - 43 / 20.9) < 1e-9 for r in stage),
                            book.text('ステージ別'))
            phase = [r for r in stage if r.get('C') == '評価区間（EVAL）']
            self.assertEqual([(r['F'], r['G']) for r in phase], [(20.9, 43)])
            self.assertAlmostEqual(phase[0]['H'], 43 / 20.9, places=9)

        ps = ("$ErrorActionPreference = 'Stop'\n. '__REPORT__'\n"
              "function New-WinRec([string]$stage, [string]$sec, [long]$from, [long]$to) { @{ STAGE_NO = $stage; PHASE = 'EVAL'; DURATION_SEC = $sec; START_MS = [string]$from; END_MS = [string]$to } }\n"
              "$w = Get-PerfWindows @((New-WinRec '1' '20' __SA__ __EA__), (New-WinRec '2' '25' __SA__ __EA__), @{ STAGE_NO = '3'; PHASE = 'EVAL'; DURATION_SEC = '60' }, (New-WinRec '4' '' __SA__ __EA__))\n"
              "$m = Merge-PerfWindows @((Get-PerfWindows @(New-WinRec '1' '20' __SA__ __EA__)), (Get-PerfWindows @(New-WinRec '1' '21' __SA__ (__SA__ + 21000))))\n"
              "$rec = @{ STAGE_NO = '1'; PHASE = 'EVAL'; WINDOW_SEC = '21'; ROW_TYPE = 'API'; API_ID = 'API01'; LABEL = 'API01_x'; CATEGORY = '計測'; CONTAINER = 'IN'\n"
              "    TARGET_FACTOR = '1.0000'; TARGET_TPS = '2.0000'; TARGET_COUNT = '41.8'; ACTUAL_COUNT = '43'; ACTUAL_TPS = '2.0574'; DEVIATION_PCT = '2.87'; JUDGE = 'OK'; ERROR_COUNT = '0' }\n"
              "$cut = Get-PerfTotal (Get-PerfRows @($rec)) 'EVAL' 5.0\n"
              "$rec.WINDOW_SEC = '60'; $rec.TARGET_COUNT = '120.0'; $rec.ACTUAL_COUNT = '121'; $rec.ACTUAL_TPS = '2.0167'\n"
              "$whole = Get-PerfTotal (Get-PerfRows @($rec)) 'EVAL' 5.0\n"
              "$rec.ACTUAL_TPS = ''\n"
              "$noTps = Get-PerfTotal (Get-PerfRows @($rec)) 'EVAL' 5.0\n"
              "@{ Secs = @($w | ForEach-Object { $_.Sec }); Merged = $m[0].Sec; Cut = $cut.ActualTps; CutDev = $cut.Dev; Whole = $whole.ActualTps; NoTps = $noTps.ActualTps } | ConvertTo-Json -Compress\n"
              ).replace('__REPORT__', str(REPORT).replace("'", "''")).replace('__SA__', str(sa)).replace('__EA__', str(ea))
        rc, out = self._run_ps_harness(ps)
        self.assertEqual(rc, 0, out)
        result = json.loads(out)
        # 20.9 秒（DURATION_SEC = 切り捨ての 20）→ 20.9、DURATION_SEC と合わない（25）→ 25、ミリ秒の列なし → 60、DURATION_SEC なし → 20.9
        self.assertEqual(result['Secs'], [20.9, 25, 60, 20.9])
        self.assertAlmostEqual(result['Merged'], 20.95)
        # WINDOW_SEC 21 から復元した 43 ÷ 21 = 2.0476 は ACTUAL_TPS（2.0574）と合わない → ACTUAL_TPS を使う
        self.assertEqual(result['Cut'], 2.0574)
        self.assertAlmostEqual(result['CutDev'], 2.87)
        # 整数秒の区間（121 ÷ 60 = 2.01666…）は、小数 4 桁の ACTUAL_TPS より正確な、件数 ÷ 秒数を使う
        self.assertAlmostEqual(result['Whole'], 121 / 60, places=12)
        self.assertAlmostEqual(result['NoTps'], 121 / 60, places=12)

    def test_numerical_boundary_precision_fixes(self):
        """IEEE 754 浮動小数点誤差による境界誤判定（基準 80%・スパイク 3 倍/2 倍・R10/R11 1.2 倍/30ms・R15/R18 送信間隔・R17 PmDev 20%・R19 1.5 倍と TOTAL 倍率表示）の回帰検証。"""
        ps = r"""
$ErrorActionPreference = 'Stop'
. '__REPORT__'
# 1) 80% 基準境界: lim=129.7 (129.7*0.8 = 103.75999999999999 in IEEE 754) と lim=3 (3*0.8 = 2.4000000000000004)
$opt1 = @{ Pct = 90; RtLimit = 129.7; ErrLimit = 1.0 }
$D1 = New-Data; $D1.Has.Latency = $true; $D1.Has.Connect = $true; $D1.ApdexT = 500; $D1.ApdexF = 1500
[void](Add-Label $D1 'API01')
$mkA = {
    param([double]$pctVal, [double]$avg = 100.0, [double]$avgLat = 50.0, [double]$avgCon = 0.0, $thirds = @())
    $lbl = @{ Ix = 0; Label = 'API01'; N = 50L; Err = 0L; ErrPct = 0.0; Pct = $pctVal; Avg = $avg; Med = 100.0; P90 = $pctVal; P99 = $pctVal; Max = $pctVal; Tail = 1.0; AvgLat = $avgLat; AvgCon = $avgCon; Apdex = 1.0; Kind = 'HTTP' }
    $tot = @{ N = 50L; Err = 0L; ErrRate = 0.0; ErrPct = 0.0; Pct = $pctVal; Avg = $avg; AvgCon = $avgCon; CnRatio = 0.0; Apdex = 1.0; DurSec = 60.0 }
    return @{ Empty = $false; L = 1; N = 50L; Total = $tot; Labels = @($lbl); Thirds = $thirds; Burst = $null; Spike = $null; Findings = (New-Object System.Collections.Generic.List[object]); BucketSec = 10 }
}
$A_eq = & $mkA 103.76
$Rep_eq = @{ A = $A_eq; D = $D1; Opt = $opt1; IsPerf = $false; PerfRows = @(); HasSummary = $false; Tol = 5.0; Log = $null; PerfNg = @{} }
$jEq = Get-LabelJudge $A_eq.Labels[0] $Rep_eq
$critEq = Get-Criteria $Rep_eq
$cEq = @($critEq | Where-Object { $_.Item -like '応答時間 90%tile*' })[0].Judge
Get-Findings $A_eq $D1 @{ Opt = $opt1; IsPerf = $false; PerfRows = @(); HasSummary = $false; RunId = 'R'; Tol = 5.0; Plan = $null; Log = $null; Checks = @(); Windows = @() }
$fEq = @($A_eq.Findings | Where-Object { $_.Area -eq '応答時間' -and $_.Sev -eq '注意' }).Count
$rt80_1297 = (Get-ItemVars $Rep_eq)['{RT80}']
# 99.9 × (1999 + 1) ÷ 100 = 1998。位置は整数なので最後の要素の影響は受けない。
$sorted = New-Object 'int[]' 1999
$sorted[1998] = 2000000000
$p999 = Get-LinearPct $sorted 0 1999 99.9

$A_gt = & $mkA 103.77
$Rep_gt = @{ A = $A_gt; D = $D1; Opt = $opt1; IsPerf = $false; PerfRows = @(); HasSummary = $false; Tol = 5.0; Log = $null; PerfNg = @{} }
$jGt = Get-LabelJudge $A_gt.Labels[0] $Rep_gt

$opt3 = @{ Pct = 90; RtLimit = 3.0; ErrLimit = 1.0 }
$A_3eq = & $mkA 2.4
$j3Eq = Get-LabelJudge $A_3eq.Labels[0] @{ A = $A_3eq; D = $D1; Opt = $opt3; PerfNg = @{} }
$A_3gt = & $mkA 2.41
$j3Gt = Get-LabelJudge $A_3gt.Labels[0] @{ A = $A_3gt; D = $D1; Opt = $opt3; PerfNg = @{} }

# 2) R10/R11 Compare-Thirds: 97/3 -> 194/5 (exact 1.2x, float 1.1999999999999997) と 320/3 -> 410/3 (exact 30ms, float 29.999999999999986)
$t1 = @{ Name = '全体'; From = 1700000000000L; To = 1700000120000L; AvgFirst = (97.0 / 3.0); AvgLast = (194.0 / 5.0); RtRatio = ((194.0 / 5.0) / (97.0 / 3.0)); TpsFirst = 1.0; TpsLast = 1.0; TpsRatio = 1.0; Labels = @(@{ Ix = 0; First = (320.0 / 3.0); Last = (410.0 / 3.0); Ratio = ((410.0 / 3.0) / (320.0 / 3.0)) }) }
$t2 = @{ Name = '全体2'; From = 1700000000000L; To = 1700000120000L; AvgFirst = (320.0 / 3.0); AvgLast = (410.0 / 3.0); RtRatio = ((410.0 / 3.0) / (320.0 / 3.0)); TpsFirst = 1.0; TpsLast = 1.0; TpsRatio = 1.0; Labels = @() }
$A_th = & $mkA 50.0 50.0 25.0 0.0 @($t1, $t2)
Get-Findings $A_th $D1 @{ Opt = @{ Pct = 90; RtLimit = 1000.0; ErrLimit = 1.0 }; IsPerf = $false; PerfRows = @(); HasSummary = $false; RunId = 'R'; Tol = 5.0; Plan = $null; Log = $null; Checks = @(); Windows = @() }
$fStabApi = @($A_th.Findings | Where-Object { $_.Area -eq '安定性' -and $_.Sev -eq '警告' -and $_.Target -eq 'API01' }).Count
$fStabAll = @($A_th.Findings | Where-Object { $_.Area -eq '安定性' -and $_.Sev -eq '警告' -and $_.Target -eq '全体2' }).Count
$critStab = Get-Criteria @{ A = $A_th; D = $D1; Opt = @{ Pct = 90; RtLimit = 1000.0; ErrLimit = 1.0 }; IsPerf = $false; PerfRows = @(); HasSummary = $false; Tol = 5.0; Log = $null }
$cStab = @($critStab | Where-Object { $_.Item -like '応答時間の安定性*' })[0].Judge

# 3) R15/R18 送信間隔 80% / 90% (Threads=3, Tps=1.0, Factor=1.0 => iv=3.0s, Avg=2400ms / 2700ms) + R17 PmDev=20.0 + R19 1.5x (0.3/0.2) & TOTAL factor fallback
$planP = @{ TotalSec = 60.0; Factors = '1.0,2.0'; BgMode = 'scaled'; Manual = $false
    Apis = @(@{ Label = 'API01'; Cat = '背景'; Cont = 'BG'; Tps = 1.0; RatePh = 3600.0; Threads = 3; IntervalSec = 3.0; Mode = '' }) }
$pRows = @(
    @{ Stage = 1; Phase = 'EVAL'; RowType = 'API'; ApiId = 'API01'; Cat = '背景'; Cont = 'BG'; Label = 'API01'; Factor = 1.0; TargetTps = 1.0; ActualTps = 1.0; Dev = 0.0; Judge = 'OK'; Avg = 2400.0; P90 = 0.2; PmTarget = 125.0; PmMin = 100.0; PmMax = 125.0; PmDev = 20.00000000000001 }
    @{ Stage = 1; Phase = 'EVAL'; RowType = 'SUBTOTAL'; ApiId = 'TOTAL'; Cat = '-'; Cont = '-'; Label = 'TOTAL'; Factor = $null; TargetTps = 1.0; ActualTps = 1.0; Dev = 0.0; Judge = 'OK'; Avg = 2400.0; P90 = 0.2 }
    @{ Stage = 2; Phase = 'EVAL'; RowType = 'API'; ApiId = 'API01'; Cat = '背景'; Cont = 'BG'; Label = 'API01'; Factor = 2.0; TargetTps = 2.0; ActualTps = 1.5; Dev = -25.0; Judge = 'NG'; Avg = 1350.0; P90 = 0.3 }
    @{ Stage = 2; Phase = 'EVAL'; RowType = 'SUBTOTAL'; ApiId = 'TOTAL'; Cat = '-'; Cont = '-'; Label = 'TOTAL'; Factor = $null; TargetTps = 2.0; ActualTps = 1.5; Dev = -25.0; Judge = 'NG'; Avg = 1350.0; P90 = 0.3 }
)
$A_pf = & $mkA 50.0
Get-Findings $A_pf $D1 @{ Opt = @{ Pct = 90; RtLimit = 1000.0; ErrLimit = 1.0 }; IsPerf = $true; PerfRows = $pRows; HasSummary = $true; RunId = 'R'; Tol = 5.0; Plan = $planP; Log = $null; Checks = @(); Windows = @() }
$fR18 = @($A_pf.Findings | Where-Object { $_.Area -eq 'スレッド数' }).Count
$fR15Act = @($A_pf.Findings | Where-Object { $_.Area -eq '送信量' -and $_.Sev -eq '重大' })[0].Action
$fR17 = @($A_pf.Findings | Where-Object { $_.Area -eq '送信量の安定性' }).Count
$fR19 = @($A_pf.Findings | Where-Object { $_.Area -eq 'キャパシティ' })[0]

# 4) スパイク参加 ちょうど 3 倍 (SpSlow/SpN = 3/5, OutSlow/OutN = 1/5) と 新規接続ちょうど 2 倍 (12/20 vs 30/100)
$D2 = New-Data; $D2.Has.Connect = $true; $D2.Has.Latency = $true; $D2.Has.Perf = $true
$tBase = 1700000000000L
# 200 samples across 40 seconds; spike at sec 10 (5 samples of API_EXACT: 3 slow, 2 fast; plus 15 slow of API_TRIG so sec 10 is definitely a spike)
# outside spike: API_EXACT has 5 samples (1 slow, 4 fast => 1/5 = 0.2, 3*0.2 = 0.6000000000000001 in float)
for ($s = 0; $s -lt 40; $s++) {
    for ($k = 0; $k -lt 5; $k++) {
        $ts = $tBase + $s * 1000L + $k * 50L
        if ($s -eq 10) {
            $el = if ($k -lt 3) { 900 } else { 50 }
            $cn = if ($k -lt 3) { 10 } else { 0 }
            Add-Sample $D2 $ts $el 'API_EXACT' $true '200' 'OK' '' 'TG 1-1' 1 1 100 50 $el $cn '' $null 0
            for ($m = 0; $m -lt 3; $m++) {
                Add-Sample $D2 ($ts + 1) 900 'API_TRIG' $true '200' 'OK' '' 'TG 1-2' 1 1 100 50 900 10 '' $null 0
            }
        } elseif ($s -eq 20) {
            $el = if ($k -eq 0) { 900 } else { 50 }
            Add-Sample $D2 $ts $el 'API_EXACT' $true '200' 'OK' '' 'TG 1-1' 1 1 100 50 $el 0 '' $null 0
        } else {
            Add-Sample $D2 $ts 50 'API_TRIG' $true '200' 'OK' '' 'TG 1-2' 1 1 100 50 50 0 '' $null 0
        }
    }
}
$D2.LInfo[$D2.LabelIx['API_EXACT']].Cont = 'G1'
$D2.LInfo[$D2.LabelIx['API_TRIG']].Cont = 'G2'
$A2 = Get-Analysis $D2 @{ Pct = 90; RtLimit = 1000.0; ErrLimit = 1.0; Interval = 0; Plan = $null; EvalWindows = @(); IsPerf = $true; SlowMs = 500; Ttl = 60000.0; TtlSrc = 'd'; SummInt = 30; Gran = 60000.0; GranSrc = 'd' }
$spExact = @($A2.Spike.Labels | Where-Object { $D2.Labels[$_.Ix] -eq 'API_EXACT' })[0]
$grExact = @($A2.Spike.Groups | Where-Object { $_.Name -eq 'G1' })[0]

# ConnSlow exact 2x: total 100 samples, 30 new conn (30%), 20 slow samples, 12 new conn among slow (60% == 2 * 30%)
$D3 = New-Data; $D3.Has.Connect = $true; $D3.Has.Latency = $true
for ($i = 0; $i -lt 100; $i++) {
    $isSlow = ($i -lt 20)
    $isNew = ($i -lt 12) -or ($i -ge 20 -and $i -lt 38)
    $el = if ($isSlow) { 900 } else { 50 }
    $cn = if ($isNew) { 10 } else { 0 }
    Add-Sample $D3 ($tBase + $i * 1000L) $el 'API01' $true '200' 'OK' '' 'TG 1-1' 1 1 100 50 $el $cn '' $null 0
}
$A3 = Get-Analysis $D3 @{ Pct = 90; RtLimit = 1000.0; ErrLimit = 1.0; Interval = 0; Plan = $null; EvalWindows = @(); IsPerf = $false; SlowMs = 500; Ttl = 60000.0; TtlSrc = 'd'; SummInt = 30; Gran = 60000.0; GranSrc = 'd' }

@{
    JEq = $jEq[0]; CEq = $cEq; FEq = $fEq; Rt80 = $rt80_1297; JGt = $jGt[0]
    J3Eq = $j3Eq[0]; J3Gt = $j3Gt[0]; P999 = $p999
    FStabApi = $fStabApi; FStabAll = $fStabAll; CStab = $cStab
    FR18 = $fR18; FR15HasThread = ($fR15Act -like '*スレッド数が足りず*'); FR17 = $fR17
    FR19Sev = $fR19.Sev; FR19Text = $fR19.Text
    SpPart = $spExact.Part; GrPart = $grExact.Part; ConnSlow = $A3.Spike.ConnSlow
} | ConvertTo-Json -Compress
""".replace('__REPORT__', str(REPORT).replace("'", "''"))
        rc, out = self._run_ps_harness(ps)
        self.assertEqual(rc, 0, out)
        res = json.loads(out)
        self.assertEqual(res['JEq'], 'OK')
        self.assertEqual(res['CEq'], 'OK')
        self.assertEqual(res['FEq'], 0)
        self.assertEqual(res['Rt80'], '103.76')
        self.assertEqual(res['JGt'], '注意')
        self.assertEqual(res['J3Eq'], 'OK')
        self.assertEqual(res['J3Gt'], '注意')
        self.assertEqual(res['P999'], 0)
        self.assertEqual(res['FStabApi'], 1)
        self.assertEqual(res['FStabAll'], 1)
        # 判定基準と結果の語は、同じ条件の問題点の重要度（R10 = 警告）と同じ
        self.assertEqual(res['CStab'], '警告')
        self.assertEqual(res['FR18'], 1)
        self.assertTrue(res['FR15HasThread'])
        self.assertEqual(res['FR17'], 0)
        self.assertEqual(res['FR19Sev'], '警告')
        self.assertIn('負荷倍率 1.00 → 2.00', res['FR19Text'])
        self.assertTrue(res['SpPart'])
        self.assertTrue(res['GrPart'])
        self.assertTrue(res['ConnSlow'])

    def test_spike_log_merge_and_perf_edge_bugfixes(self):
        """未ソート JTL のスレッド間隔・baseGap=0 の一時停止検出・SlowWait 非負・Build-SpikeSheet の MaxValue 番兵・Merge-JMeterLogs 同サーバ多重 summary+ と N=0 Min・Merge-PerfSummaries の RAMP 倍率/PmDev/欠損行/JTLメタ補完を検証。"""
        ps = r"""
$ErrorActionPreference = 'Stop'
. '__REPORT__'
# 1) 未ソート JTL (エポック 0 含む) の再接続・遅延間隔 + Connect > Latency 時の SlowWait >= 0 + baseGap=0 での StallSuspect
$D = New-Data; $D.Has.Connect = $true; $D.Has.Latency = $true
# epoch 0 と 60s, 120s を逆順・混在で投入 (同一スレッド TG 1-1)
Add-Sample $D 60000L 900 'API01' $true '200' 'OK' '' 'TG 1-1' 1 1 100 50 100 200 '' $null 0
Add-Sample $D 0L 900 'API01' $true '200' 'OK' '' 'TG 1-1' 1 1 100 50 100 200 '' $null 0
Add-Sample $D 120000L 900 'API01' $true '200' 'OK' '' 'TG 1-1' 1 1 100 50 100 200 '' $null 0
# 通常の秒は同時開始 (gap=0ms) のリクエストを各秒 2 件ずつ、スパイク秒 (sec=20, 40) には 1 秒内に 5 件の遅延 (Connect=200 > Latency=100、間に 500ms の空白)
for ($s = 1; $s -le 50; $s++) {
    if ($s -eq 20 -or $s -eq 40) {
        $offs = @(0L, 100L, 200L, 700L, 800L)
        for ($k = 0; $k -lt 5; $k++) {
            Add-Sample $D ($s * 1000L + $offs[$k]) 900 'API01' $true '200' 'OK' '' ('TG 2-' + $s + '-' + ($k + 1)) 10 10 100 50 100 200 '' $null 0
        }
    } elseif ($s -notin @(19, 21, 39, 41)) {
        for ($k = 0; $k -lt 10; $k++) {
            Add-Sample $D ($s * 1000L + $k * 100L) 20 'API01' $true '200' 'OK' '' ('TG 3-' + ($k + 1)) 10 10 100 50 20 0 '' $null 0
        }
    }
}
$A = Get-Analysis $D @{ Pct = 90; RtLimit = 1000.0; ErrLimit = 1.0; Interval = 0; Plan = $null; EvalWindows = @(); IsPerf = $false; SlowMs = 500; Ttl = 60000.0; TtlSrc = 'd'; SummInt = 30; Gran = 60000.0; GranSrc = 'd' }
$sp = $A.Spike

# 2) Build-SpikeSheet: Thr=[long]::MaxValue は空欄、Thr=[int]::MaxValue (2147483647) はそのまま表示
$bk = New-Book
$D_thr = New-Data; [void](Add-Label $D_thr 'API_EMPTY'); [void](Add-Label $D_thr 'API_INTMAX')
$A_thr = @{ Empty = $false; L = 2; BucketSec = 10; Total = @{ First = 1700000000000L }; MaxStart = 1700000010000L
    Labels = @(@{ Ix = 0; Label = 'API_EMPTY' }, @{ Ix = 1; Label = 'API_INTMAX' })
    Sec = @{ SecLab = $false }; Spike = @{
        Available = $true; Fixed = $false; SlowMs = 0; SlowTotal = 0L; SlowRatio = 0.0; SlowAvg = $null
        Events = (New-Object System.Collections.Generic.List[object]); SpikeSeconds = 0; SpikeShare = 0.0; SpikeSlowAvg = $null; SpikeMax = $null
        Period = $null; IntervalMedian = $null; PeriodShare = $null; PhaseShare = 0.0; PhaseSec = 0; PhaseCount = 0
        Inc = $null; HasLatency = $false; HasConnect = $false; HasTh = $false; Ttl = 60000.0; TtlSrc = 'd'
        NewAll = 0.0; NewSlow = $null; ConnSlow = $false; IvNew = @{ N = 0 }; IvSlow = @{ N = 0 }; TtlMatch = $false; TtlShare = $null
        Util = $null; StallSuspect = $false; StallEvents = 0; GapSpike = $null; GapBase = $null
        Groups = (New-Object System.Collections.Generic.List[object]); SomN = (New-Object long[] 60); SomSlow = (New-Object long[] 60); SomEv = (New-Object int[] 60)
        IntervalTop = (New-Object System.Collections.Generic.List[object]); Window = $null; SummSlotShare = $null; Gran = 60000.0; GranSrc = 'd'
        Labels = @(
            @{ Ix = 0; N = 0L; Thr = [long]::MaxValue; Slow = 0L; SlowRate = $null; SpRate = $null; OutRate = $null; Part = $null; SlowAvg = $null; NormAvg = $null; Inc = $null; IncCn = $null; IncWait = $null; IncRecv = $null; NewSlow = $null; NewAll = $null }
            @{ Ix = 1; N = 1L; Thr = [long][int]::MaxValue; Slow = 0L; SlowRate = 0.0; SpRate = $null; OutRate = $null; Part = $null; SlowAvg = $null; NormAvg = 10.0; Inc = $null; IncCn = $null; IncWait = $null; IncRecv = $null; NewSlow = $null; NewAll = $null }
        )
    } }
Build-SpikeSheet $bk @{ A = $A_thr; D = $D_thr; TitleLine = 't'; IsPerf = $false; Windows = @() }
$shSp = $bk.Sheets[0]
$thrEmpty = 'MISSING'; $thrIntMax = 'MISSING'
for ($rr = 1; $rr -le $shSp.MaxRow; $rr++) {
    $c3 = $null
    if ($shSp.Cells.TryGetValue(([long]$rr * 16384L + 3L), [ref]$c3)) {
        if ($c3[0] -eq 'API_EMPTY') { $c5 = $null; $thrEmpty = if ($shSp.Cells.TryGetValue(([long]$rr * 16384L + 5L), [ref]$c5)) { $c5[0] } else { $null } }
        if ($c3[0] -eq 'API_INTMAX') { $c5 = $null; $thrIntMax = if ($shSp.Cells.TryGetValue(([long]$rr * 16384L + 5L), [ref]$c5)) { $c5[0] } else { $null } }
    }
}

# 3) Merge-JMeterLogs: 同サーバ同スロット多重 summary+ (Sec 合算・Active/Started 非倍増) + N=0 サーバの Min=0 で Min を汚染しない
$t10 = [datetime]::ParseExact('2026-11-08 10:00:20', 'yyyy-MM-dd HH:mm:ss', $script:Inv)
$t11 = [datetime]::ParseExact('2026-11-08 10:00:25', 'yyyy-MM-dd HH:mm:ss', $script:Inv)
$t12 = [datetime]::ParseExact('2026-11-08 10:00:22', 'yyyy-MM-dd HH:mm:ss', $script:Inv)
$lg1 = @{ Path = 'a.log'; Version = '5.6.3'; Java = '17'; Os = 'Linux'; MaxMem = 1024; Cpu = '4'; Encoding = 'UTF-8'; Jmx = 'a.jmx'; Host = 'h1'
    Props = [ordered]@{}; PropFiles = @(); Levels = [ordered]@{ ERROR = 0; WARN = 0; INFO = 0; DEBUG = 0 }; Groups = @(); Perf = @(); ThreadGroups = @()
    First = $t10; Last = $t11; Started = $t10; EndOfTest = $t11; ApiNg = 0; TestEnd = ''; Fatal = @(); Lines = 10; Stopped = $false
    Summ = @(
        @{ Time = $t10; Kind = '+'; N = 300L; Sec = 30; Tps = 10.0; Avg = 100.0; Min = 50.0; Max = 200.0; Err = 0L; ErrPct = 0.0; Active = 10; Started = 10; Finished = 0 }
        @{ Time = $t11; Kind = '+'; N = 50L; Sec = 5; Tps = 10.0; Avg = 120.0; Min = 60.0; Max = 180.0; Err = 0L; ErrPct = 0.0; Active = 0; Started = 10; Finished = 10 }
    )
    SummTotal = @{ Time = $t11; Kind = '='; N = 350L; Sec = 35; Tps = 10.0; Avg = 103.0; Min = 50.0; Max = 200.0; Err = 0L; ErrPct = 0.0; Active = $null; Started = $null; Finished = $null }
}
$lg2 = @{ Path = 'b.log'; Version = '5.6.3'; Java = '17'; Os = 'Linux'; MaxMem = 1024; Cpu = '4'; Encoding = 'UTF-8'; Jmx = 'a.jmx'; Host = 'h2'
    Props = [ordered]@{}; PropFiles = @(); Levels = [ordered]@{ ERROR = 0; WARN = 0; INFO = 0; DEBUG = 0 }; Groups = @(); Perf = @(); ThreadGroups = @()
    First = $t12; Last = $t12; Started = $t12; EndOfTest = $t12; ApiNg = 0; TestEnd = ''; Fatal = @(); Lines = 5; Stopped = $false
    Summ = @(@{ Time = $t12; Kind = '+'; N = 0L; Sec = 30; Tps = 0.0; Avg = 0.0; Min = 0.0; Max = 0.0; Err = 0L; ErrPct = 0.0; Active = 0; Started = 0; Finished = 0 })
    SummTotal = @{ Time = $t12; Kind = '='; N = 0L; Sec = 30; Tps = 0.0; Avg = 0.0; Min = 0.0; Max = 0.0; Err = 0L; ErrPct = 0.0; Active = $null; Started = $null; Finished = $null }
}
$ml = Merge-JMeterLogs @(@{ Tag = 's1'; Log = $lg1 }, @{ Tag = 's2'; Log = $lg2 }) 30

# 4) Merge-PerfSummaries: RAMP 小計倍率 = Fm1/2 (0.5)、$calcPm の負数/小数/短縮行除外・PmDev ちょうど 20%、CATEGORY/CONTAINER なし JTL でもパーセンタイル算出
$Dm = New-Data; $Dm.Has.Perf = $true
for ($k = 0; $k -lt 4; $k++) {
    Add-Sample $Dm (1700000000000L + $k * 1000L) (100 + $k * 10) 'API01_IN_A' $true '200' 'OK' '' 'TG 1-1' 1 1 100 50 50 0 '' $null 0
    $Dm.St[$k] = 1; $Dm.Ph[$k] = 3
}
$mw = @(
    @{ Stage = 1; Phase = 'RAMP'; Fm0 = 1.0; Fm1 = 1.0; Fb0 = 1.0; Fb1 = 1.0; Start = '2026/11/08 10:00:00'; End = '2026/11/08 10:01:00'; Sec = 60.0; StartMs = 1L; EndMs = 60001L }
    @{ Stage = 1; Phase = 'EVAL'; Fm0 = 1.0; Fm1 = 1.0; Fb0 = 1.0; Fb1 = 1.0; Start = '2026/11/08 10:01:00'; End = '2026/11/08 10:04:00'; Sec = 180.0; StartMs = 60001L; EndMs = 240001L }
)
$mmRows = New-Object System.Collections.Generic.List[object]
$mmRows.Add([string[]]@('1', '2026/11/08 10:01:00', '1', 'EVAL', '100', '100', '200', '200'))
$mmRows.Add([string[]]@('2', '2026/11/08 10:02:00', '1', 'EVAL', '-1', '2.5', '100', '100'))
$mmRows.Add([string[]]@('3', '2026/11/08 10:03:00', '1', 'EVAL', '125'))
$mm = @{ Header = [string[]]@('MINUTE_NO', 'MINUTE_START', 'STAGE_NO', 'PHASE', 'API01', 'API02', 'SUB_M', 'TOTAL'); Rows = $mmRows }
$sl1 = New-Object System.Collections.Generic.List[object]
$sl1.Add(@{ Stage = 1; Phase = 'RAMP'; WinStart = '2026/11/08 10:00:00'; WinEnd = '2026/11/08 10:01:00'; WinSec = 60.0; RowType = 'API'; ApiId = 'API01'; Cont = 'IN'; Cat = '計測'; Label = 'API01_IN_A'; Factor = 0.5; TargetTps = 1.0; TargetCount = 60.0; ActualCount = 10.0; ActualTps = 0.1667; Dev = -83.33; Judge = '参考（評価区間外）'; Err = 0.0; ErrPct = 0.0; Avg = 50.0; Min = 50.0; P50 = 50.0; P90 = 50.0; P95 = 50.0; P99 = 50.0; Max = 50.0; AvgLat = 20.0; AvgCon = 0.0; Source = 'perf_summary' })
$sl1.Add(@{ Stage = 1; Phase = 'EVAL'; WinStart = '2026/11/08 10:01:00'; WinEnd = '2026/11/08 10:04:00'; WinSec = 180.0; RowType = 'API'; ApiId = 'API01'; Cont = 'IN'; Cat = '計測'; Label = 'API01_IN_A'; Factor = 1.0; TargetTps = (7500.0 / 3600.0); TargetCount = 375.0; ActualCount = 4.0; ActualTps = (4.0 / 180.0); Dev = -98.0; Judge = 'NG'; Err = 0.0; ErrPct = 0.0; Avg = 115.0; Min = 100.0; P50 = 115.0; P90 = 130.0; P95 = 130.0; P99 = 130.0; Max = 130.0; AvgLat = 50.0; AvgCon = 0.0; Source = 'perf_summary' })
$sl2 = New-Object System.Collections.Generic.List[object]
$sl2.Add(@{ Stage = 1; Phase = 'EVAL'; WinStart = '2026/11/08 10:01:00'; WinEnd = '2026/11/08 10:04:00'; WinSec = 180.0; RowType = 'API'; ApiId = 'API02'; Cont = 'IN'; Cat = '計測'; Label = 'API02_IN_B'; Factor = 1.0; TargetTps = (7500.0 / 3600.0); TargetCount = 375.0; ActualCount = 0.0; ActualTps = 0.0; Dev = -100.0; Judge = 'NG'; Err = 0.0; ErrPct = 0.0; Avg = $null; Min = $null; P50 = $null; P90 = $null; P95 = $null; P99 = $null; Max = $null; AvgLat = $null; AvgCon = $null; Source = 'perf_summary' })
$mp = Merge-PerfSummaries @($sl1, $sl2) $Dm $mw $mm 5.0
$rampSubM = @($mp | Where-Object { $_.Phase -eq 'RAMP' -and $_.ApiId -eq 'SUB_M' })[0]
$evalSubM = @($mp | Where-Object { $_.Phase -eq 'EVAL' -and $_.ApiId -eq 'SUB_M' })[0]
$evalCont = @($mp | Where-Object { $_.Phase -eq 'EVAL' -and $_.ApiId -eq 'CONT_IN' })[0]

@{
    IvNewN = $sp.IvNew.N; IvNewP50 = $sp.IvNew.P50; IvSlowN = $sp.IvSlow.N; IvSlowP50 = $sp.IvSlow.P50
    SlowWait = $sp.Events[0].SlowWait; GapBase = $sp.GapBase; StallSuspect = $sp.StallSuspect
    ThrEmpty = $thrEmpty; ThrIntMax = $thrIntMax
    SummN = $ml.Summ[0].N; SummSec = $ml.Summ[0].Sec; SummTps = $ml.Summ[0].Tps; SummMin = $ml.Summ[0].Min
    SummAct = $ml.Summ[0].Active; SummSta = $ml.Summ[0].Started; SummFin = $ml.Summ[0].Finished; SummTotMin = $ml.SummTotal.Min
    RampFac = $rampSubM.Factor; EvalSubMP50 = $evalSubM.P50
    ContPmMin = $evalCont.PmMin; ContPmMax = $evalCont.PmMax; ContPmDev = $evalCont.PmDev
} | ConvertTo-Json -Compress
""".replace('__REPORT__', str(REPORT).replace("'", "''"))
        rc, out = self._run_ps_harness(ps)
        self.assertEqual(rc, 0, out)
        res = json.loads(out)
        self.assertEqual(res['IvNewN'], 2)
        self.assertAlmostEqual(res['IvNewP50'], 60000.0)
        self.assertEqual(res['IvSlowN'], 2)
        self.assertAlmostEqual(res['IvSlowP50'], 60000.0)
        self.assertEqual(res['SlowWait'], 0.0)
        self.assertEqual(res['GapBase'], 100.0)
        self.assertTrue(res['StallSuspect'])
        self.assertIsNone(res['ThrEmpty'])
        self.assertEqual(res['ThrIntMax'], 2147483647)
        self.assertEqual(res['SummN'], 350)
        self.assertEqual(res['SummSec'], 35)
        self.assertAlmostEqual(res['SummTps'], 10.0)
        self.assertEqual(res['SummMin'], 50.0)
        self.assertEqual(res['SummAct'], 0)
        self.assertEqual(res['SummSta'], 10)
        self.assertEqual(res['SummFin'], 10)
        self.assertEqual(res['SummTotMin'], 50.0)
        self.assertAlmostEqual(res['RampFac'], 0.5)
        self.assertAlmostEqual(res['EvalSubMP50'], 115.0)
        # row 1 のみ有効 (100+100=200)、row 2 は負数/小数で除外、row 3 は短縮行で除外。PmTarget=250 に対し 200 はちょうど 20.0%
        self.assertEqual(res['ContPmMin'], 200.0)
        self.assertEqual(res['ContPmMax'], 200.0)
        self.assertEqual(res['ContPmDev'], 20.0)

    def test_perf_stage_alignment_and_defensive_parsing_bugfixes(self):
        """複数 ZIP で区間長が異なる場合のステージ別 API TPS 整合性、perf_windows 欠損時の負荷倍率補完、小数 ACTUAL_COUNT の照合検知、および異常 error_detail.xml / Apdex / PERF 許容値の防御処理を確認する。"""
        import time
        with workdir() as td:
            # 1) 複数 ZIP でサーバごとに EVAL 区間長が異なるケース (Server1: 60s で 600 件 = 10 TPS, Server2: 120s で 1200 件 = 10 TPS)
            def dt_str(ms):
                return time.strftime('%Y/%m/%d %H:%M:%S', time.localtime(ms // 1000))

            def make_win_zip(zpath, rid, api_id, label, sec, n_eval):
                d = td / rid
                d.mkdir()
                t_start = T0
                t_end = t_start + sec * 1000
                (d / ('perf_windows_%s.csv' % rid)).write_text(
                    'STAGE_NO,PHASE,FACTOR_M_START,FACTOR_M_END,FACTOR_B_START,FACTOR_B_END,START,END,DURATION_SEC,START_MS,END_MS,REPORT_START_DATE,REPORT_END_DATE\n'
                    '1,EVAL,1.0000,1.0000,1.0000,1.0000,%s,%s,%d,%d,%d,x,y\n' % (dt_str(t_start), dt_str(t_end), sec, t_start, t_end),
                    encoding='utf-8')
                tps = n_eval / float(sec)
                (d / ('perf_summary_%s.csv' % rid)).write_text(
                    'STAGE_NO,PHASE,WINDOW_START,WINDOW_END,WINDOW_SEC,ROW_TYPE,API_ID,CONTAINER,CATEGORY,LABEL,TARGET_FACTOR,TARGET_TPS,TARGET_COUNT,ACTUAL_COUNT,ACTUAL_TPS,DEVIATION_PCT,JUDGE,ERROR_COUNT,ERROR_PCT,AVG_MS,MIN_MS,P50_MS,P90_MS,P95_MS,P99_MS,MAX_MS,AVG_LATENCY_MS,AVG_CONNECT_MS\n'
                    '1,EVAL,%s,%s,%d,API,%s,IN,計測,%s,1.0000,%.4f,%.1f,%d,%.4f,0.00,OK,0,0.00,50.0,50,50,50,50,50,50,25.0,0.0\n'
                    '1,EVAL,%s,%s,%d,SUBTOTAL,TOTAL,-,-,【総合計】全API,,%.4f,%.1f,%d,%.4f,0.00,OK,0,0.00,50.0,50,50,50,50,50,50,25.0,0.0\n'
                    % (dt_str(t_start), dt_str(t_end), sec, api_id, label, tps, float(n_eval), n_eval, tps,
                       dt_str(t_start), dt_str(t_end), sec, tps, float(n_eval), n_eval, tps),
                    encoding='utf-8')
                jtl = ['timeStamp,elapsed,label,responseCode,success,API_ID,CONTAINER,CATEGORY,STAGE_NO,PHASE']
                step = (sec * 1000) // n_eval
                for k in range(n_eval):
                    jtl.append('%d,50,%s,200,true,%s,IN,計測,1,EVAL' % (t_start + k * step, label, api_id))
                (d / ('result_%s.jtl' % rid)).write_text('\n'.join(jtl) + '\n', encoding='utf-8')
                with zipfile.ZipFile(str(zpath), 'w') as zf:
                    for fp in d.iterdir():
                        zf.write(str(fp), '%s/%s' % (rid, fp.name))

            z1, z2 = td / 'w60.zip', td / 'w120.zip'
            l1, l2 = 'API01_IN_計測_短', 'API02_IN_計測_長'
            make_win_zip(z1, 'W60', 'API01', l1, 60, 600)
            make_win_zip(z2, 'W120', 'API02', l2, 120, 1200)
            out_m = td / 'diff_win_merged.xlsx'
            rc1, log1 = run_report('-MergeZip', '%s,%s' % (z1, z2), '-o', out_m)
            self.assertEqual(rc1, 0, log1)
            bm = Book(out_m)
            stage_rows = list(bm.rows('ステージ別').values())
            tps_rows = [r for r in stage_rows if r.get('B') in (l1, l2) and isinstance(r.get('E'), float) and abs(r['E'] - 10.0) < 0.01]
            self.assertEqual({r['B'] for r in tps_rows}, {l1, l2}, bm.text('ステージ別'))

            # 2) perf_windows 欠損 + TOTAL 倍率空欄 + 小数 ACTUAL_COUNT (10.5 vs 10) + 異常 error_detail.xml ts + 負 Apdex + 異常 PERF 許容値
            d_def = td / 'defensive_run'
            d_def.mkdir()
            jtl_d = ['timeStamp,elapsed,label,responseCode,responseMessage,success,API_ID,CONTAINER,CATEGORY,STAGE_NO,PHASE']
            for k in range(10):
                ok_s = 'false' if k == 0 else 'true'
                code_s = '500' if k == 0 else '200'
                jtl_d.append('%d,100,API01_IN_計測_A,%s,Err,%s,API01,IN,計測,1,EVAL' % (T0 + k * 1000, code_s, ok_s))
            (d_def / 'result_DEF1.jtl').write_text('\n'.join(jtl_d) + '\n', encoding='utf-8')
            (d_def / 'perf_summary_DEF1.csv').write_text(
                'STAGE_NO,PHASE,WINDOW_START,WINDOW_END,WINDOW_SEC,ROW_TYPE,API_ID,CONTAINER,CATEGORY,LABEL,TARGET_FACTOR,TARGET_TPS,TARGET_COUNT,ACTUAL_COUNT,ACTUAL_TPS,DEVIATION_PCT,JUDGE,ERROR_COUNT,ERROR_PCT,AVG_MS,MIN_MS,P50_MS,P90_MS,P95_MS,P99_MS,MAX_MS,AVG_LATENCY_MS,AVG_CONNECT_MS\n'
                '1,EVAL,2026/11/08 10:00:00,2026/11/08 10:01:00,60,API,API01,IN,計測,API01_IN_計測_A,1.5000,0.5000,30.0,10.5,0.1750,-65.00,NG,1,10.00,100.0,100,100,100,100,100,100,50.0,0.0\n'
                '1,EVAL,2026/11/08 10:00:00,2026/11/08 10:01:00,60,SUBTOTAL,TOTAL,-,-,【総合計】全API,,0.5000,30.0,10.5,0.1750,-65.00,NG,1,10.00,100.0,100,100,100,100,100,100,50.0,0.0\n',
                encoding='utf-8')
            (d_def / 'error_detail.xml').write_text(
                '<?xml version="1.0" encoding="UTF-8"?><testResults version="1.2">'
                '<httpSample t="100" ts="9999999999999999" s="false" lb="API01_IN_計測_A" rc="500"/>'
                '<httpSample t="100" s="false" lb="API01_IN_計測_A" rc="500"/>'
                '</testResults>\n', encoding='utf-8')
            (d_def / 'jmeter_DEF1.log').write_text(
                '2026-11-08 10:00:00,000 INFO o.a.j.JMeter: Version 5.6.3\n'
                '2026-11-08 10:00:00,001 INFO o.a.j.JMeter: Setting JMeter property: jmeter.reportgenerator.apdex_satisfied_threshold=-10\n'
                '2026-11-08 10:00:00,002 INFO o.a.j.JMeter: Setting JMeter property: jmeter.reportgenerator.apdex_tolerated_threshold=0\n'
                '2026-11-08 10:00:00,003 INFO o.a.j.JMeter: Setting JMeter property: TOLERANCE_PCT=-5\n'
                '2026-11-08 10:00:00,004 INFO o.a.j.e.J.Z01: PERF 判定 許容 ±.%\n',
                encoding='utf-8')
            out_def = td / 'defensive.xlsx'
            rc2, log2 = run_report('-i', d_def, '-o', out_def)
            self.assertEqual(rc2, 0, log2)
            bd = Book(out_def)
            # perf_windows 無しでもステージ別に負荷倍率 1.50 が補完される
            self.assertIn('S1（×1.50）', bd.text('ステージ別'))
            # 負の Apdex プロパティは無視されて既定値 T=500 / F=1500 を維持
            self.assertIn('T=500 ms', bd.text('サマリー'))
            # 小数 ACTUAL_COUNT (10.5 vs 10) が「差あり」として検知される
            self.assertIn('差あり', bd.text('試験情報'))
            self.assertIn('10.5', bd.text('試験情報'))
            # 異常 ts の error_detail.xml が落ちず、1969/12/31 などの不正日時も出ない
            err_rows = bd.rows('エラー分析')
            det_rows = [r for r in err_rows.values() if r.get('D') == 'API01_IN_計測_A' and r.get('F') == '500']
            self.assertEqual(len(det_rows), 2, bd.text('エラー分析'))
            for dr in det_rows:
                self.assertNotIn('B', dr)


def write_simple_jtl(folder, rows):
    """timeStamp,elapsed,label,success だけの JTL。rows: (T0 からのミリ秒, 応答時間, ラベル, 成功) の並び。"""
    folder.mkdir(parents=True, exist_ok=True)
    lines = ['timeStamp,elapsed,label,success'] + ['%d,%d,%s,%s' % (T0 + t, el, lb, 'true' if ok else 'false') for t, el, lb, ok in rows]
    (folder / 'result.jtl').write_text('\n'.join(lines) + '\n', encoding='utf-8', newline='')


def write_log(folder, *events):
    """jmeter.log（起動の INFO の行と、events の行。events は「レベル ロガー: メッセージ」）。"""
    lines = ['2026-11-08 10:00:00,001 INFO o.a.j.JMeter: Version 5.6.3']
    lines += ['2026-11-08 10:00:05,%03d %s' % (k, e) for k, e in enumerate(events)]
    (folder / 'jmeter.log').write_text('\r\n'.join(lines) + '\r\n', encoding='utf-8')


def stage_windows(n, sec=60):
    """perf 構成の区間（ステージ, 区間, 開始秒, 終了秒）: 立ち上がり 10 秒のあと、評価区間 sec 秒をステージの数だけ（間に段階間の増加 5 秒）。"""
    wins, t = [(1, 'RAMP', 0, 10)], 10
    for s in range(1, n + 1):
        if s > 1:
            wins.append((s, 'TRANS', t, t + 5))
            t += 5
        wins.append((s, 'EVAL', t, t + sec))
        t += sec
    return wins


def thirds_el(table):
    """評価区間の前・中・後の 1/3 ごとの応答時間（table[ステージ] = (前, 中, 後)。評価区間以外は前の値）。"""
    def el_of(st, ph, a, b, t):
        if ph != 'EVAL':
            return table[st][0]
        return table[st][min(2, int((t - a) * 3 / (b - a)))]
    return el_of


def write_perf_windows(folder, run_id, wins, el_of, windows_file=True):
    """perf 構成の結果フォルダ（JTL と区間時刻表 perf_windows だけ。1 API・5 件/秒）。windows_file=False は区間時刻表なし。"""
    folder.mkdir(parents=True)
    if windows_file:
        w = ['\ufeffSTAGE_NO,PHASE,FACTOR_M_START,FACTOR_M_END,FACTOR_B_START,FACTOR_B_END,START,END,DURATION_SEC,START_MS,END_MS,REPORT_START_DATE,REPORT_END_DATE']
        for st, ph, a, b in wins:
            w.append('%d,%s,1.0000,1.0000,1.0000,1.0000,2026/11/08 10:%02d:%02d,2026/11/08 10:%02d:%02d,%d,%d,%d,x,y' % (
                st, ph, a // 60 % 60, a % 60, b // 60 % 60, b % 60, b - a, T0 + a * 1000, T0 + b * 1000))
        (folder / ('perf_windows_%s.csv' % run_id)).write_text('\r\n'.join(w) + '\r\n', encoding='utf-8')
    rows = [JTL_HEAD.replace(',URL', '') + ',"API_ID","CONTAINER","CATEGORY","STAGE_NO","PHASE","TARGET_FACTOR"']
    for st, ph, a, b in wins:
        for k in range((b - a) * 5):
            t = a + k / 5.0
            el = el_of(st, ph, a, b, t)
            rows.append(','.join(str(x) for x in [T0 + int(t * 1000), el, 'API01_IN_計測_照会', 200, 'OK', 'TG_API01 1-1', 'text', 'true', '', 196, 300,
                                                  3, 3, el, 0, 0, 'API01', 'IN', '計測', st, ph, '1.0000']))
    (folder / ('result_%s.jtl' % run_id)).write_text('\n'.join(rows) + '\n', encoding='utf-8', newline='')


@unittest.skipUnless(POWERSHELL, 'PowerShell がありません')
# サマリーの判定基準と結果・問題点・ポイント・総合判定が、同じ条件について同じ重要度の語で、同じ区間・件数を示すこと
# （判定表の語 = 問題点の重要度: 重大 → NG / 警告 → 警告 / 注意 → 注意。説明書の判定ロジック R01～R30）
class SummaryJudgementTests(unittest.TestCase):
    check_package = ReportTests.check_package
    check_items = ReportTests.check_items

    def report(self, td, name, src, *args):
        out = td / (name + '.xlsx')
        rc, log = run_report('-i', src, '-o', out, *args)
        self.assertEqual(rc, 0, log)
        return out, Book(out)

    @staticmethod
    def criteria(book):
        """判定基準と結果: {判定項目: (基準, 実績, 判定, 補足)}。Apdex の行は 'Apdex' で引く。"""
        rows = book.rows('サマリー')
        head = [r for r, c in rows.items() if c.get('B') == '判定項目' and c.get('E') == '基準'][0]
        out = {}
        for r in sorted(rows):
            if r <= head:
                continue
            c = rows[r]
            if 'I' not in c:
                break
            key = 'Apdex' if str(c['B']).startswith('Apdex') else c['B']
            out[key] = (c.get('E'), c.get('G'), c['I'], str(c.get('J', '')))
        return out

    @staticmethod
    def verdict(book):
        """(総合判定, 判定の理由)"""
        c = [c for c in book.rows('サマリー').values() if c.get('B') in ('合格', '要確認', '不合格')][0]
        return c['B'], str(c.get('E', ''))

    @staticmethod
    def finding_rows(book):
        """問題点・リスクと推奨対応: [(重要度, 観点, 対象, 内容)]（表の順）"""
        return [(c['B'], c.get('C'), str(c.get('D')), str(c.get('F', ''))) for r, c in sorted(book.rows('サマリー').items())
                if c.get('B') in ('重大', '警告', '注意')]

    @staticmethod
    def points(book):
        """ポイントの文（番号を除く）"""
        rows = book.rows('サマリー')
        head = [r for r, c in rows.items() if c.get('B') == 'ポイント（数値から読み取れること）'][0]
        out = []
        for r in sorted(rows):
            if r <= head:
                continue
            m = re.match(r'\d+\. (.*)$', str(rows[r].get('B', '')), re.S)
            if not m:
                break
            out.append(m.group(1))
        return out

    def test_missing_success_column_explains_inferred_result(self):
        with workdir() as td:
            src = td / 'result.jtl'
            src.write_text('timeStamp,elapsed,label,responseCode\n'
                           f'{T0},10,A,200\n{T0 + 100},20,B,302\n', encoding='utf-8')
            _, book = self.report(td, 'inferred', src)
            with book.zip:
                _, actual, judge, note = self.criteria(book)['エラー率（全体）']
                self.assertEqual(judge, 'OK')
                self.assertIn('0 件', actual)
                self.assertIn('success 列', note)
                self.assertIn('2xx', note)
                self.assertIn('3xx', note)
                self.assertIn('応答コード', '\n'.join(self.points(book)))
                self.assertIn('検証の成否', book.text('エラー分析'))

    def test_points_explain_scope_ties_and_percentiles(self):
        with workdir() as td:
            src = td / 'result.jtl'
            src.write_text('timeStamp,elapsed,label,success,Latency,Connect\n' + ''.join(
                f'{T0 + i * 100},100,API{i % 2},true,65,30\n' for i in range(120)), encoding='utf-8')
            for p in (50, 99):
                with self.subTest(percentile=p):
                    _, book = self.report(td, 'p%d' % p, src, '-Percentile', p)
                    level, reason = self.verdict(book)
                    self.assertEqual(level, '合格')
                    self.assertIn('評価できなかった項目', reason)
                    points = '\n'.join(self.points(book))
                    self.assertNotIn('大半', points)
                    self.assertNotIn('最も大きい API', points)
                    self.assertIn('どの API も', points)
                    stats = next(x for x in self.points(book) if '全体の平均応答時間' in x)
                    self.assertEqual(stats.count('99%tile'), 1)
                    self.assertEqual(stats.count('中央値'), 1)
                    self.assertNotIn('50%tile', stats)
                    book.zip.close()

    def test_api_error_rate_over_limit_is_a_criteria_row(self):
        """全体のエラー率 0.1%（基準 1% 以内）で API01 だけ 100%: 判定表の「エラー率が基準を超えた API」が NG、不合格の理由にその行名。
        エラーが無ければ、この行は 0 件で OK（合格）。"""
        with workdir() as td:
            src = td / 'api_err'
            write_simple_jtl(src, [(0, 100, 'API01', False)] + [(100 + i * 100, 100, 'API02', True) for i in range(999)])
            path, book = self.report(td, 'api_err', src)
            crit = self.criteria(book)
            self.assertEqual(crit['エラー率（全体）'][2], '警告')
            self.assertEqual(crit['エラー率が基準を超えた API'][1:3], ('1 件 / 2 API', 'NG'))
            level, reason = self.verdict(book)
            self.assertEqual(level, '不合格')
            self.assertIn('基準を満たしていない項目があります（エラー率が基準を超えた API）。', reason)
            self.assertIn(('重大', 'エラー', 'API01'), [f[:3] for f in self.finding_rows(book)])
            # API別統計の見出し: 警告色の意味がセルの色と同じ（基準超過だけではない）
            head = str(book.rows('API別統計')[3]['B'])
            for word in ('基準を超えた値', 'エラーが 1 件以上ある値', 'Apdex が 0.85 未満の値', '判定が OK 以外'):
                self.assertIn(word, head)
            # 出力項目一覧: 追加した行の説明が登録されている（未登録にならない）
            items = self.check_items(path, td / 'api_err_Items.xlsx')
            row = [x for x in items['サマリー'] if x[1] == 'エラー率が基準を超えた API'][0]
            self.assertEqual(row[2], '判定項目')
            self.assertIn('1 件以上で NG', row[4])
            self.assertIn('全体のエラー率が基準以内でも、この行が NG なら不合格', row[4])

            src = td / 'no_err'
            write_simple_jtl(src, [(i * 100, 100, 'API%02d' % (i % 2 + 1), True) for i in range(1000)])
            _, book = self.report(td, 'no_err', src)
            crit = self.criteria(book)
            self.assertEqual(crit['エラー率が基準を超えた API'][1:3], ('0 件 / 2 API', 'OK'))
            self.assertEqual(crit['エラー率（全体）'][2], 'OK')
            self.assertEqual(self.verdict(book)[0], '合格')

    def test_stability_row_shows_the_warned_window(self):
        """評価区間 A（10 → 25 ms: 比 2.5・差 15 ms）と B（200 → 280 ms: 比 1.4・差 80 ms）: 判定表は問題点と同じ区間 B を警告で示す。
        A だけなら OK。差 30 ms 以上でも比 1.2 未満は警告にしない。劣化の区間が 2 つなら差が最大の区間と、もう 1 つの区間の名前。"""
        wins = [(1, 'RAMP', 0, 20), (1, 'EVAL', 20, 80), (2, 'TRANS', 80, 90), (2, 'EVAL', 90, 150)]
        cases = [('ab', {1: (10, 17, 25), 2: (200, 240, 280)}, '警告', 'ステージ2 評価区間', ['ステージ2 評価区間']),
                 ('a_only', {1: (10, 17, 25), 2: (200, 200, 200)}, 'OK', 'ステージ1 評価区間', []),
                 ('ratio_low', {1: (100, 100, 100), 2: (300, 325, 350)}, 'OK', 'ステージ2 評価区間', []),
                 ('two', {1: (100, 150, 200), 2: (300, 400, 500)}, '警告', 'ステージ2 評価区間', ['ステージ1 評価区間', 'ステージ2 評価区間'])]
        with workdir() as td:
            for name, table, judge, shown, warned in cases:
                with self.subTest(name):
                    src = td / name / 'P3_TEST'
                    write_perf_windows(src, 'P3_TEST', wins, thirds_el(table))
                    _, book = self.report(td, name, src)
                    item = self.criteria(book)['応答時間の安定性（前半→後半）']
                    self.assertEqual(item[2], judge, item)
                    self.assertTrue(item[3].startswith(shown + 'の前半 1/3 と後半 1/3'), item)
                    stab = [f[2] for f in self.finding_rows(book) if f[:2] == ('警告', '安定性') and f[2].startswith('ステージ')]
                    self.assertEqual(stab, warned)
                    if warned:
                        self.assertEqual(self.verdict(book)[0], '要確認')
                    if name == 'two':
                        self.assertIn('基準を超えた区間は 2 区間（表示していない区間: ステージ1 評価区間）', item[3])
                    else:
                        self.assertNotIn('基準を超えた区間', item[3])

    def test_criteria_words_match_finding_severity(self):
        """判定表の語を問題点の重要度に揃える: エラーあり（基準以内）R02 = 警告、Apdex 0.70 未満 R13 = 警告・0.70 以上 0.85 未満 = 注意、
        jmeter.log の ERROR R22 = 警告、FATAL R21 = NG。エラー 0・Apdex 0.90・ERROR 0 は OK で合格。出力項目一覧の見方も同じ語。"""
        with workdir() as td:
            src = td / 'one_err'
            write_simple_jtl(src, [(i * 100, 100, 'API01', i != 500) for i in range(1000)])
            path, book = self.report(td, 'one_err', src)
            self.assertEqual(self.criteria(book)['エラー率（全体）'][2], '警告')
            self.assertIn(('警告', 'エラー', '全体'), [f[:3] for f in self.finding_rows(book)])
            self.assertEqual(self.verdict(book)[0], '要確認')
            items = self.check_items(path, td / 'one_err_Items.xlsx')
            point = dict((x[1], x[4]) for x in items['サマリー'] if x[2] == '判定項目')
            self.assertIn('エラーが 1 件以上あれば警告', point['エラー率（全体）'])
            self.assertNotIn('注意', point['エラー率（全体）'])
            judge = [x for x in items['サマリー'] if x[0] == '判定基準と結果' and x[1] == '判定'][0]
            self.assertIn('警告 = 確認が必要（要確認の要因）', judge[3])
            self.assertIn('注意 = 傾向として確認を推奨（総合判定は変わりません）', judge[3])

            src = td / 'apdex50'
            write_simple_jtl(src, [(i * 100, 1000, 'API01', True) for i in range(1000)])
            write_log(src, 'ERROR o.a.j.t.JMeterThread: Test failed!')
            path, book = self.report(td, 'apdex50', src)
            crit = self.criteria(book)
            self.assertEqual((crit['Apdex'][1][:5], crit['Apdex'][2]), ('0.500', '警告'))
            self.assertEqual(crit['JMeter ログのエラー'][2], '警告')
            found = [f[:3] for f in self.finding_rows(book)]
            self.assertIn(('警告', 'Apdex', '全体'), found)
            self.assertIn(('警告', '実行環境', 'JMeter'), found)
            self.assertEqual(self.verdict(book)[0], '要確認')
            items = self.check_items(path, td / 'apdex50_Items.xlsx')
            point = dict((x[1], x[4]) for x in items['サマリー'] if x[2] == '判定項目')
            self.assertIn('0.70 未満は警告', [v for k, v in point.items() if k.startswith('Apdex')][0])
            self.assertIn('ERROR があれば警告', point['JMeter ログのエラー'])

            src = td / 'apdex80'
            write_simple_jtl(src, [(i * 100, 300 if i % 5 < 3 else 1000, 'API01', True) for i in range(1000)])
            write_log(src, 'FATAL o.a.j.JMeter: engine failure')
            _, book = self.report(td, 'apdex80', src)
            crit = self.criteria(book)
            self.assertEqual((crit['Apdex'][1][:5], crit['Apdex'][2]), ('0.800', '注意'))
            self.assertEqual(crit['JMeter ログのエラー'][2], 'NG')
            found = [f[:3] for f in self.finding_rows(book)]
            self.assertIn(('注意', 'Apdex', '全体'), found)
            self.assertIn(('重大', '実行環境', 'JMeter'), found)
            level, reason = self.verdict(book)
            self.assertEqual(level, '不合格')
            self.assertIn('（JMeter ログのエラー）', reason)

            src = td / 'clean'
            write_simple_jtl(src, [(i * 100, 300 if i % 5 < 4 else 1000, 'API01', True) for i in range(1000)])
            write_log(src)
            _, book = self.report(td, 'clean', src)
            crit = self.criteria(book)
            self.assertEqual(crit['Apdex'][1][:5], '0.900')
            for key in ('エラー率（全体）', 'エラー率が基準を超えた API', 'Apdex', 'JMeter ログのエラー', '応答時間の安定性（前半→後半）'):
                self.assertEqual(crit[key][2], 'OK', key)
            self.assertEqual(self.verdict(book)[0], '合格')

    def test_stability_not_evaluated_says_why(self):
        """前半・後半を評価しなかった理由を、実際の条件で書く（60 秒未満・時系列の区間が 8 未満・1/3 に区間が 2 つずつ入らない・評価区間が無い）。"""
        stab = '応答時間の安定性（前半→後半）'
        with workdir() as td:
            src = td / 'iv30'
            write_simple_jtl(src, [(i * 100, 100, 'API01', True) for i in range(900)])
            _, book = self.report(td, 'iv30', src, '-Interval', '30')
            item = self.criteria(book)[stab]
            self.assertEqual(item[2], '－')
            self.assertNotIn('60 秒未満', item[3])
            self.assertRegex(item[3], r'^時系列の区間が 8 未満（\d 区間・集計の間隔 30 秒）のため評価していません（-Interval で')

            src = td / 's30'
            write_simple_jtl(src, [(i * 100, 100, 'API01', True) for i in range(300)])
            _, book = self.report(td, 's30', src)
            self.assertEqual(self.criteria(book)[stab][2:], ('－', '定常状態が 60 秒未満のため評価していません'))

            flat = thirds_el({1: (100, 100, 100), 2: (100, 100, 100)})
            src = td / 'short' / 'P3_SHORT'
            write_perf_windows(src, 'P3_SHORT', stage_windows(2, sec=40), flat)
            _, book = self.report(td, 'short', src)
            self.assertEqual(self.criteria(book)[stab][2:], ('－', 'ステージ1 評価区間・ステージ2 評価区間が 60 秒未満のため評価していません'))

            src = td / 'coarse' / 'P3_COARSE'
            write_perf_windows(src, 'P3_COARSE', stage_windows(2), flat)
            _, book = self.report(td, 'coarse', src, '-Interval', '30')
            item = self.criteria(book)[stab]
            self.assertEqual(item[2], '－')
            self.assertTrue(item[3].startswith('ステージ1 評価区間・ステージ2 評価区間の前半 1/3・後半 1/3 に、時系列の区間（30 秒）が 2 つずつ入らない'
                                               'ため評価していません（-Interval で'), item)

            src = td / 'nowin' / 'P3_NOWIN'
            write_perf_windows(src, 'P3_NOWIN', stage_windows(2), flat, windows_file=False)
            _, book = self.report(td, 'nowin', src)
            self.assertEqual(self.criteria(book)[stab][2:], ('－', '評価区間（perf_windows の EVAL）が無いため評価していません'))

    def test_points_cover_every_evaluation_window(self):
        """ポイントの前半・後半の文: 4 段は 4 段とも書く（4 段目だけの劣化が出る）。standard 構成の 1 区間は 1 文。
        10 段は 1 文にまとめ、劣化した 10 段目を含む 8 区間と「ほか 2 区間」。"""
        with workdir() as td:
            src = td / 'four' / 'P3_FOUR'
            write_perf_windows(src, 'P3_FOUR', stage_windows(4), thirds_el({1: (100,) * 3, 2: (120,) * 3, 3: (150,) * 3, 4: (200, 300, 400)}))
            _, book = self.report(td, 'four', src)
            pts = [p for p in self.points(book) if '前半と後半' in p]
            self.assertEqual([p.split('の前半と後半')[0] for p in pts], ['ステージ%d 評価区間' % s for s in (1, 2, 3, 4)])
            self.assertTrue(pts[3].startswith('ステージ4 評価区間の前半と後半で、平均応答時間は 200 ms → 400 ms（+100.0%）'), pts[3])

            src = td / 'std'
            write_simple_jtl(src, [(i * 100, 100, 'API01', True) for i in range(1200)])
            _, book = self.report(td, 'std', src)
            pts = [p for p in self.points(book) if '前半と後半' in p]
            self.assertEqual(len(pts), 1)
            self.assertTrue(pts[0].startswith('定常状態の前半と後半で'), pts)

            table = dict((s, (100,) * 3) for s in range(1, 10))
            table[10] = (200, 300, 400)
            src = td / 'ten' / 'P3_TEN'
            write_perf_windows(src, 'P3_TEN', stage_windows(10), thirds_el(table))
            _, book = self.report(td, 'ten', src)
            pts = [p for p in self.points(book) if '前半と後半' in p]
            self.assertEqual(len(pts), 1, pts)
            for s in range(1, 8):
                self.assertIn('ステージ%d 評価区間 100 ms → 100 ms（0.0%%）' % s, pts[0])
            self.assertIn('ステージ10 評価区間 200 ms → 400 ms（+100.0%）でした（ほか 2 区間）。', pts[0])
            self.assertNotIn('ステージ8 評価区間', pts[0])
            self.assertNotIn('ステージ9 評価区間', pts[0])
            self.assertIn('差が最も大きいのはステージ10 評価区間（+200 ms）です。', pts[0])

    def test_truncated_findings_say_how_many_are_omitted(self):
        """問題点の表示の上限: API ごとのエラー率の超過は 15 API（16 件目は「ほか 1 件」。判定表・総合判定は全件）、
        API ごとの安定性は区間ごとに 5 件（7 件なら「ほか 2 件」）。上限以内なら「ほか」を書かない。"""
        def err_rows(n_over):
            rows, k = [], 0
            for i in range(20):
                for j in range(40):
                    rows.append((k * 50, 100, 'API%02d' % (i + 1), not (i < n_over and j % 2 == 0)))
                    k += 1
            return rows

        def deg_rows(n_deg):
            rows = []
            for k in range(3000):
                t, lb = k * 40, k % 10
                rows.append((t, 100 if lb >= n_deg or t < 40000 else (150 if t < 80000 else 200), 'API%02d' % (lb + 1), True))
            return rows

        with workdir() as td:
            for n_over in (16, 15):
                with self.subTest(errors=n_over):
                    src = td / ('err%d' % n_over)
                    write_simple_jtl(src, err_rows(n_over))
                    path, book = self.report(td, 'err%d' % n_over, src)
                    api = [f for f in self.finding_rows(book) if f[:2] == ('重大', 'エラー') and f[2] != '全体']
                    self.assertEqual([f[2] for f in api], ['API%02d' % (i + 1) for i in range(15)])
                    more = [f for f in api if 'ほか' in f[3]]
                    if n_over == 16:
                        self.assertEqual(more, [api[-1]])
                        self.assertIn('このほか 1 件の API（API16）もエラー率が基準を超えています。全件は API別統計シート', api[-1][3])
                        items = self.check_items(path, td / 'err16_Items.xlsx')
                        caution = [x[5] for x in items['サマリー'] if x[1] == '内容（根拠の数値）'][0]
                        self.assertIn('15 API まで', caution)
                        self.assertIn('表示しなかった分も含めた全件', caution)
                    else:
                        self.assertEqual(more, [])
                    self.assertEqual(self.criteria(book)['エラー率が基準を超えた API'][1:3], ('%d 件 / 20 API' % n_over, 'NG'))
                    self.assertEqual(self.verdict(book)[0], '不合格')
            for n_deg, extra in ((7, 2), (5, 0)):
                with self.subTest(degraded=n_deg):
                    src = td / ('deg%d' % n_deg)
                    write_simple_jtl(src, deg_rows(n_deg))
                    _, book = self.report(td, 'deg%d' % n_deg, src)
                    deg = [f for f in self.finding_rows(book) if f[:2] == ('警告', '安定性') and f[2].startswith('API')]
                    self.assertEqual(len(deg), 5)
                    more = [f for f in deg if 'ほか' in f[3]]
                    if extra:
                        self.assertEqual(more, [deg[-1]])
                        self.assertIn('このほか %d 件の API（' % extra, deg[-1][3])
                        self.assertIn('も、前半と後半で平均応答時間が 20% 以上（30 ms 以上）増えています。', deg[-1][3])
                    else:
                        self.assertEqual(more, [])

    def test_guide_describes_the_actual_rules(self):
        """説明書: 基本指標 No.21 は実装の条件（「6 つ未満」ではない）、R03・R10 は表示の上限と全件の扱い、判定表の取り得る値に警告。"""
        book = Book(GUIDE)
        no21 = ' '.join(str(v) for v in [c for c in book.rows('基本指標').values() if c.get('B') == 21][0].values())
        self.assertNotIn('6 つ未満', no21)
        for word in ('60 秒未満', '2 つずつ完全には入らない', '時系列の区間が 8 未満', '評価区間（EVAL）が無い'):
            self.assertIn(word, no21)
        logic = dict((c.get('B'), str(c.get('D', ''))) for c in book.rows('判定ロジック').values())
        self.assertIn('表示は 15 API まで', logic['R03'])
        self.assertIn('全件を含める', logic['R03'])
        self.assertIn('区間ごとに 5 件・合計 8 件まで', logic['R10'])
        self.assertIn('判定は OK / 警告 / 注意 / NG / －', book.text('シート別の項目'))


if __name__ == '__main__':
    unittest.main()
