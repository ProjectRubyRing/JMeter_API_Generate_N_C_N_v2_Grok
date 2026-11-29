"""perf 生成時の Windows Server 用手順（Linux 手順の併存・配置・実行・実装間一致）。"""
import os
import subprocess
import unittest
import zipfile

from support import CORE as core, POWERSHELL, ROOT, _decode, normalized, option, quiet, workdir, write_csv
from test_parity import ParityCase
from test_run_scripts import make_jmeter


def generate(out, **opts):
    with quiet():
        return core.cmd_generate(dict(input=str(ROOT / 'input' / 'stb4' / 'api_definition_stb4.csv'),
                                      out=str(out), **opts))


class WindowsCommandTests(unittest.TestCase):
    def test_generate_adds_windows_guide_and_preserves_linux_guide(self):
        with workdir() as td:
            self.assertEqual(generate(td), 0)
            guide = td / 'STb4_FullPerfCapa_windows_cmd.txt'
            text = guide.read_text(encoding='utf-8-sig')
            linux = (td / 'STb4_FullPerfCapa_linux_cmd.txt').read_text(encoding='utf-8')
            self.assertEqual(normalized(linux), normalized(core.lx_text(str(td / 'STb4_FullPerfCapa.jmx'))[0]))
            self.assertIn('Windows Server', text)
            self.assertIn('C:\\jmeter_test', text)
            for s in ('Compress-Archive -LiteralPath', 'Expand-Archive -LiteralPath',
                      'STb4_FullPerfCapa_linux_cmd.txt', 'STb4_FullPerfCapa_windows_cmd.txt',
                      'warmup\\STb4_FullPerfCapa_targets.txt', 'run\\run_STb4_FullPerfCapa.bat',
                      'run\\run_STb4_FullPerfCapa.ps1', 'run\\run_STb4_FullPerfCapa_helper.bat',
                      'run\\run_STb4_FullPerfCapa_helper_API01_p0.bat', 'run\\run_STb4_FullPerfCapa_helper_SFB_p3.bat',
                      'SEND_ONLY=SF:B',
                      'powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File',
                      'if ($LASTEXITCODE -ne 0)', 'if errorlevel 1 exit /b', 'RESULT: OK', 'RESULT: NG',
                      'p0 --plan', 'p0 --debug', 'p1', 'p2', 'p3', '-JSEND_ONLY=IN:M',
                      '-JLOAD_FACTORS=1.0,1.25,1.5,1.75', '-q', 'props\\STb4_FullPerfCapa_env.properties',
                      'props\\STb4_FullPerfCapa_p1_peak.properties', 'shutdown.cmd', 'stoptest.cmd',
                      'Select-String', 'Get-Content', 'jmeter_report.bat'):
                self.assertIn(s, text)
            for lbl, so, pat in core.PERF['files']['run_helper_bat_presets']:
                rel_w = 'run\\run_STb4_FullPerfCapa_helper_%s_%s.bat' % (lbl, pat)
                line_w = next(l for l in text.splitlines() if rel_w in l)
                self.assertIn('SEND_ONLY=' + so, line_w)
                rel_l = 'run/run_STb4_FullPerfCapa_helper_%s_%s.bat' % (lbl, pat)
                line_l = next(l for l in linux.splitlines() if rel_l in l)
                self.assertIn('SEND_ONLY=' + so, line_l)
                if pat == 'p2':
                    self.assertIn('MONITOR_SEC=60', line_w)
                    self.assertIn('MONITOR_SEC=60', line_l)
                else:
                    self.assertNotIn('MONITOR_SEC=60', line_w)
                    self.assertNotIn('MONITOR_SEC=60', line_l)
            self.assertNotIn('@@', text)
            self.assertNotIn(str(td), text)
            self.assertNotIn('-JPERF_', text)
            for linux_only in ('chmod ', 'sed -i ', 'nohup ', '/opt/jmeter_test', 'export JMETER_HOME', 'Linux では不要'):
                self.assertNotIn(linux_only, text)

    def test_regeneration_keeps_edited_configuration_and_refreshes_guide(self):
        with workdir() as td:
            generate(td)
            props = td / 'props' / 'STb4_FullPerfCapa_env.properties'
            targets = td / 'warmup' / 'STb4_FullPerfCapa_targets.txt'
            runner = td / 'run' / 'run_STb4_FullPerfCapa.ps1'
            helper = td / 'run' / 'run_STb4_FullPerfCapa_helper.bat'
            preset = td / 'run' / 'run_STb4_FullPerfCapa_helper_SFB_p1.bat'
            guide = td / 'STb4_FullPerfCapa_windows_cmd.txt'
            for f in (props, targets, runner, helper, preset, guide):
                f.write_text('edited\n', encoding='utf-8')
            generate(td)
            for f in (props, targets, runner, helper, preset):
                self.assertEqual(f.read_text(encoding='utf-8'), 'edited\n')
            self.assertIn('Windows Server', guide.read_text(encoding='utf-8-sig'))

    def test_standard_does_not_add_windows_guide(self):
        with workdir() as td:
            with quiet():
                core.cmd_generate({'input': str(ROOT / 'input' / 'api_definition.csv'), 'out': str(td)})
            self.assertTrue((td / 'api_test_linux_cmd.txt').is_file())
            self.assertFalse(list(td.glob('*_windows_cmd.txt')))


class WindowsCommandParityTests(ParityCase):
    def test_windows_paths_missing_files_and_split_are_the_same(self):
        with workdir() as td:
            write_csv(td / 'api.csv', [['No', 'URL', 'メソッド', '負荷区分', 'データファイル'],
                                     ['1', 'https://a.test/a', 'GET', '背景', "data [one]'s/a.tsv"],
                                     ['2', 'https://a.test/b', 'GET', '背景', 'data/b.tsv']])
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'],
                                               ['csv_data', 'OFF'], ['excel_data', 'OFF'],
                                               ['access_token_dir', 'C:\\tokens;\\\\server\\share\\tokens;../tokens;/opt/tokens;missing'],
                                               ['user_variables', "NOTE=${__P(NOTE,O'Brien $value; x)}\nCSV_FILE=C:\\load data\\b.csv"]])
            files = self.run_all(td, lambda rt, out: ['generate', '-i', td / 'api.csv', '-o', out, option(rt, 'split')])
            for stem in ('api_test_API01', 'api_test_API02'):
                text = files[stem + '_windows_cmd.txt']
                self.assertIn(stem + '_linux_cmd.txt', files)
                self.assertIn('C:\\tokens', text)
                self.assertIn('\\\\server\\share\\tokens', text)
                self.assertIn('..\\tokens', text)
                self.assertIn('missing', text)
                self.assertIn("'-JNOTE=O''Brien $value; x'", text)
                self.assertNotIn('/opt/tokens/', text)
                archive = next(l for l in text.splitlines() if l.startswith('Compress-Archive '))
                self.assertNotIn('C:\\tokens', archive)
                self.assertNotIn('missing', archive)
            self.assertIn("'data [one]''s'", files['api_test_API01_windows_cmd.txt'])
            self.assertIn('C:\\load data\\b.csv', files['api_test_API02_windows_cmd.txt'])

    def test_tilde_token_dir_is_the_jmx_folder_in_windows_and_linux_guides(self):
        # ACCESS_TOKEN_DIR の ~/ は JMX のフォルダ（アクセストークン読込と同じ解決。ユーザーのホームではない）。Windows 用手順も
        # Linux 用手順と同じく、~/ を除いた相対パス（tokens）として扱い、ZIP / tar に入れる。~/ を除いた後に .. を含むものは、
        # これまでどおり JMX のフォルダの外（ZIP に入れず、位置関係を保って配置する案内）
        with workdir() as td:
            write_csv(td / 'api.csv', [['No', 'URL', 'メソッド', '負荷区分'], ['1', 'https://a.test/a', 'GET', '背景']])
            write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'], ['csv_data', 'OFF'],
                                               ['excel_data', 'OFF'], ['access_token_dir', '~/tokens;~/../shared/tokens']])
            files = self.run_all(td, lambda rt, out: ['generate', '-i', td / 'api.csv', '-o', out],
                                 prepare=lambda out: (out / 'tokens').mkdir())
            win = files['api_test_windows_cmd.txt']
            linux = files['api_test_linux_cmd.txt']
            self.assertNotIn('ホーム', win)
            self.assertNotIn('~\\tokens', win)
            self.assertIn('tokens\\access_token.txt', win)
            archive = next(l for l in win.splitlines() if l.startswith('Compress-Archive '))
            self.assertIn("'tokens'", archive)
            self.assertNotIn('~', archive)
            note = next(l for l in win.splitlines() if 'JMX のフォルダ外のため' in l)
            self.assertIn('（~\\ は JMX のフォルダを表します）', note)
            self.assertIn("'..\\shared\\tokens\\access_token.txt'", note)
            # Linux 用手順も同じ扱い（tokens は tar に入れ、../shared/tokens はフォルダの外）
            self.assertIn('tokens/access_token.txt', linux)
            tar = next(l for l in linux.splitlines() if l.strip().startswith('tar -czf '))
            self.assertIn(' tokens', tar)
            self.assertNotIn('shared', tar)
            self.assertIn('../shared/tokens/access_token.txt', linux)

    @unittest.skipUnless(os.name == 'nt' and POWERSHELL, 'Windows / PowerShell が必要です')
    def test_documented_archive_deployment_and_bat_ps1_plan_commands(self):
        with workdir() as td:
            source = td / 'source with spaces'
            generate(source)
            text = (source / 'STb4_FullPerfCapa_windows_cmd.txt').read_text(encoding='utf-8-sig')
            archive = next(l for l in text.splitlines() if l.startswith('Compress-Archive '))
            deployed = td / 'deployed with spaces'
            script = archive + "\nExpand-Archive -LiteralPath 'STb4_FullPerfCapa_bundle.zip' -DestinationPath '%s'\n" % str(deployed).replace("'", "''")
            result = subprocess.run([POWERSHELL, '-NoProfile', '-Command', "$ErrorActionPreference='Stop'; " + script],
                                    cwd=str(source), stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
            self.assertEqual(result.returncode, 0, _decode(result.stdout))
            with zipfile.ZipFile(str(source / 'STb4_FullPerfCapa_bundle.zip')) as z:
                names = [n.replace('\\', '/') for n in z.namelist()]
            for name in ('STb4_FullPerfCapa.jmx', 'STb4_FullPerfCapa_linux_cmd.txt', 'STb4_FullPerfCapa_windows_cmd.txt',
                         'run/run_STb4_FullPerfCapa.bat', 'run/run_STb4_FullPerfCapa.ps1',
                         'run/run_STb4_FullPerfCapa_helper.bat',
                         'warmup/STb4_FullPerfCapa_targets.txt') + tuple(
                             'run/run_STb4_FullPerfCapa_helper_%s_%s.bat' % (lbl, pat)
                             for lbl, _so, pat in core.PERF['files']['run_helper_bat_presets']):
                self.assertIn(name, names)
            home = make_jmeter(td)
            commands = [l for l in text.splitlines() if l.endswith('p0 --plan') and
                        (l.startswith('& ') or l.startswith('powershell.exe '))]
            self.assertEqual(len(commands), 2)
            for command in commands:
                result = subprocess.run([POWERSHELL, '-NoProfile', '-Command', command + '; exit $LASTEXITCODE'],
                                        cwd=str(deployed), env=dict(os.environ, JMETER_HOME=str(home)),
                                        stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
                self.assertEqual(result.returncode, 0, _decode(result.stdout))
                self.assertIn('実行計画', _decode(result.stdout))
            self.assertFalse((deployed / 'results').exists(), '--plan は JMeter を実行しない')


@unittest.skipUnless(os.name == 'nt' and POWERSHELL, 'Windows / PowerShell が必要です')
class WindowsWorkflowTests(unittest.TestCase):
    def test_documented_workflows_stop_on_warmup_failure_and_create_results_on_success(self):
        # 手順書の実行ブロックをそのまま使う。接続確認と JMeter は代役にして外部へ通信しない。
        with workdir() as td:
            home = make_jmeter(td)
            for mode in ('A', 'B', 'C'):
                for warmup_rc in (1, 0):
                    with self.subTest(mode=mode, warmup_rc=warmup_rc):
                        out = td / ('run %s %s' % (mode, warmup_rc))
                        generate(out)
                        text = (out / 'STb4_FullPerfCapa_windows_cmd.txt').read_text(encoding='utf-8-sig')
                        (out / 'warmup' / 'warmup.bat').write_bytes(('@echo off\r\nexit /b %s\r\n' % warmup_rc).encode('ascii'))
                        (out / 'warmup' / 'warmup.ps1').write_text('exit %s\n' % warmup_rc, encoding='ascii')
                        if mode == 'C':
                            block = '@echo off\n' + text.split('@echo off\n', 1)[1].split('\n\n(D)', 1)[0]
                            block = block.replace('C:\\jmeter_test', str(out)).replace('C:\\apache-jmeter-5.6.3', str(home))
                            script = out / 'run_p0.bat'
                            script.write_bytes(block.replace('\n', '\r\n').encode('ascii'))
                            command = ['cmd.exe', '/d', '/c', str(script)]
                        else:
                            title = '(' + mode + ') PowerShell '
                            section = text.split(title, 1)[1]
                            block = section[section.index('Set-Location '):].split('\n\n', 1)[0]
                            block = block.replace('C:\\jmeter_test', str(out).replace("'", "''"))
                            script = out / 'run_p0.ps1'
                            script.write_bytes(b'\xef\xbb\xbf' + block.replace('\n', '\r\n').encode('utf-8'))
                            command = [POWERSHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(script)]
                        result = subprocess.run(command, input=b'y\r\n', cwd=str(out),
                                                env=dict(os.environ, JMETER_HOME=str(home)),
                                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
                        log = _decode(result.stdout)
                        if warmup_rc:
                            self.assertNotEqual(result.returncode, 0, log)
                            self.assertFalse((out / 'results').exists(), log)
                        else:
                            self.assertEqual(result.returncode, 0, log)
                            self.assertEqual(len(list((out / 'results').glob('*.zip'))), 1, log)
                            self.assertEqual(len(list((out / 'results').glob('*/result_*.jtl'))), 1, log)


if __name__ == '__main__':
    unittest.main()
