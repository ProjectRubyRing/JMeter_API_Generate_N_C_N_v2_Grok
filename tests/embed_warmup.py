"""warmup/ のスクリプト（warmup.sh / warmup.bat / warmup.ps1）を、jmeter_api_tool.sh / .ps1 の SPEC（warmup の sh / bat / ps1）に写す。

generate は、SPEC の写しから JMX のフォルダの warmup/ にスクリプトを出力します（ツールを 1 ファイルで持ち運べるようにするため）。
warmup/ のスクリプトを変更したら、このスクリプトを実行して写しを更新してください（test_warmup が一致を確認します）:
    python tests/embed_warmup.py
"""
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SH = ROOT / 'jmeter_api_tool.sh'
PS1 = ROOT / 'jmeter_api_tool.ps1'
WARMUP = ROOT / 'warmup'
SH_SPEC = re.compile(r"^SPEC = json\.loads\(r'''(.*?)'''\)", re.S | re.M)
PS1_SPEC = re.compile(r"^\$script:SpecJson = @'\n(.*?)\n'@", re.S | re.M)
SCRIPTS = (('sh', 'warmup.sh'), ('bat', 'warmup.bat'), ('ps1', 'warmup.ps1'))


def script_texts():
    """warmup/ のスクリプト → SPEC に入れる文字列（改行は LF。generate が .bat・.ps1 を CRLF にして出力する）。
    .bat・.ps1 は ASCII だけで書く（Windows PowerShell 5.1 は BOM の無い .ps1 を ANSI で読むため）。"""
    out = {}
    for key, name in SCRIPTS:
        data = (WARMUP / name).read_bytes()
        out[key] = data.decode('utf-8' if key == 'sh' else 'ascii').replace('\r\n', '\n')
    return out


def rewrite_spec(change):
    """両スクリプトの SPEC を change(spec) で書き換える（.sh は LF、.ps1 は BOM 付き UTF-8・CRLF）。"""
    sh = SH.read_bytes().decode('utf-8')
    ps = PS1.read_bytes().decode('utf-8-sig').replace('\r\n', '\n')
    m_sh, m_ps = SH_SPEC.search(sh), PS1_SPEC.search(ps)
    if m_sh is None or m_ps is None:
        raise SystemExit('jmeter_api_tool.sh または .ps1 に SPEC ブロックが見つかりません')
    if m_sh.group(1) != m_ps.group(1):
        raise SystemExit('jmeter_api_tool.sh と .ps1 の SPEC が一致していません（先にそろえてください）')
    spec = json.loads(m_sh.group(1))
    change(spec)
    text = json.dumps(spec, ensure_ascii=False, indent=1)
    if "'''" in text or re.search(r"^'@", text, re.M):
        raise SystemExit("SPEC に ''' や、行頭の '@ は書けません")
    sh = sh[:m_sh.start(1)] + text + sh[m_sh.end(1):]
    ps = ps[:m_ps.start(1)] + text + ps[m_ps.end(1):]
    SH.write_bytes(sh.encode('utf-8'))
    PS1.write_bytes(b'\xef\xbb\xbf' + ps.replace('\n', '\r\n').encode('utf-8'))


def embed(spec):
    spec['warmup'].update(script_texts())


if __name__ == '__main__':
    rewrite_spec(embed)
    print('warmup/ のスクリプトを jmeter_api_tool.sh / .ps1 の SPEC に写しました')
