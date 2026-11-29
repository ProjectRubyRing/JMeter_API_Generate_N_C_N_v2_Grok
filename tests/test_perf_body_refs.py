"""perf データファイル: 明示した変数名を優先し、固定値を維持する。"""
import csv
import io
import json
import unittest
import xml.etree.ElementTree as ET

from support import RUNTIMES, cli, comparable_files, prop, workdir, write_csv


class PerfBodyReferenceTests(unittest.TestCase):
    HEAD = ['No', 'API名', 'URL', 'メソッド', 'ボディ形式', 'リクエストボディ', 'データファイル']

    def generate(self, td, cases, existing=None, extra_settings=()):
        write_csv(td / 'api.csv', [self.HEAD] + [
            [str(i), name, 'https://example.test/' + name, method, kind, body, path]
            for i, (name, method, kind, body, path) in enumerate(cases, 1)])
        write_csv(td / 'api_settings.csv', [['設定キー', '設定値'], ['jmx_structure', 'perf'],
                                           ['csv_data', 'OFF'], ['excel_data', 'OFF']] + list(extra_settings))
        results = []
        for rt in RUNTIMES:
            out = td / rt
            out.mkdir()
            for name, content in (existing or {}).items():
                path = out / name
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(content)
            rc, log = cli(rt, 'generate', '-i', td / 'api.csv', '-o', '.', '-f', cwd=out)
            self.assertEqual(rc, 0, '%s: %s' % (rt, log))
            results.append(comparable_files(out))
            for name, content in (existing or {}).items():
                self.assertEqual((out / name).read_bytes(), content, rt)
        for result in results[1:]:
            self.assertEqual(result, results[0])
        results[0]['api_test.jmx'] = (td / RUNTIMES[0] / 'api_test.jmx').read_text(encoding='utf-8-sig')
        return results[0]

    def test_explicit_variables_preserve_fixed_values_in_all_body_formats(self):
        cases = [
            ('json', 'POST', 'json', '{"id":"${ITEM_ID}","again":"${ITEM_ID}","n":7,"fixed":"keep"}', 'data/j.csv'),
            ('xml', 'POST', 'xml', '<a id="${ITEM_ID}"><n>7</n><v>${OTHER}</v></a>', 'data/x.tsv'),
            ('form', 'POST', 'form', 'id=${ITEM_ID}&fixed=keep&again=${ITEM_ID}', 'data/f.csv'),
            ('multi', 'POST', 'multipart', 'id=${ITEM_ID}\nfixed=keep', 'data/m.csv'),
            ('raw', 'PUT', 'raw', 'prefix-${ITEM_ID}-suffix', 'data/r.csv'),
            ('names', 'POST', 'auto', '{"id":"${商品名}","v":"${user.id}","a":"${user-id}","n":"${item}",'
             '"N":"${ITEM}","repeat":"${商品名}","fixed":7}', 'data/n.csv'),
        ]
        with workdir() as td:
            files = self.generate(td, cases)
        headers = [('j.csv', ['ITEM_ID']), ('x.tsv', ['ITEM_ID', 'OTHER']), ('f.csv', ['ITEM_ID']),
                   ('m.csv', ['ITEM_ID']), ('r.csv', ['ITEM_ID']), ('n.csv', ['商品名', 'user.id', 'user-id', 'item', 'ITEM'])]
        for name, header in headers:
            rows = list(csv.reader(io.StringIO(files['data/' + name]), delimiter='\t' if name.endswith('.tsv') else ','))
            self.assertEqual(rows[0], header, name)
            self.assertEqual(len(rows), 6, name)
        samplers = list(ET.fromstring(files['api_test.jmx']).iter('HTTPSamplerProxy'))
        for sampler, case in zip(samplers[:len(cases)], cases):
            args = sampler.findall(".//collectionProp[@name='Arguments.arguments']/elementProp")
            if case[2] in ('form', 'multipart'):
                self.assertEqual([(prop(a, 'Argument.name'), prop(a, 'Argument.value')) for a in args],
                                 [('id', '${ITEM_ID}'), ('fixed', 'keep')] +
                                 ([('again', '${ITEM_ID}')] if case[2] == 'form' else []))
            else:
                self.assertEqual(prop(args[0], 'Argument.value'), case[3])

    def test_shared_file_collects_body_references_and_literal_columns(self):
        cases = [('a', 'POST', 'json', '{"v":"${FIRST}","fixed":1}', 'data/shared.csv'),
                 ('b', 'POST', 'json', '{"v":"${SECOND}","again":"${FIRST}","fixed":2}', 'data/shared.csv'),
                 ('c', 'POST', 'json', '{"v":3}', 'data/shared.csv')]
        with workdir() as td:
            files = self.generate(td, cases)
        self.assertEqual(list(csv.reader(io.StringIO(files['data/shared.csv']))),
                         [['FIRST', 'SECOND', 'API03_v'], ['FIRST-000001', 'SECOND-000001', '3']])

    def test_known_variables_do_not_trigger_literal_conversion_or_shadowing(self):
        cases = [('known', 'POST', 'json', '{"seq":"${SEQ}","env":"${ENV}","fixed":1}', 'data/a.csv'),
                 ('function', 'POST', 'json', '{"f":"${__UUID()}","fixed":2}', 'data/b.csv'),
                 ('ignored', 'GET', 'json', '{"id":"${IGNORED}"}', 'data/c.csv')]
        with workdir() as td:
            files = self.generate(td, cases, extra_settings=[['user_variables', 'ENV=test']])
        for name, header in [('a.csv', 'API01_DATA'), ('b.csv', 'API02_fixed'), ('c.csv', 'API03_DATA')]:
            self.assertEqual(files['data/' + name].splitlines()[0], header)
        self.assertEqual(list(csv.reader(io.StringIO(files['data/b.csv'])))[1], ['2'])

    def test_shared_whole_json_variables_get_json_samples(self):
        cases = [('a', 'POST', 'json', '${本文_BODY}', 'data/shared.csv'),
                 ('b', 'POST', 'json', '${SECOND_BODY}', 'data/shared.csv')]
        with workdir() as td:
            files = self.generate(td, cases)
        rows = list(csv.reader(io.StringIO(files['data/shared.csv'])))
        self.assertEqual(rows[0], ['本文_BODY', 'SECOND_BODY'])
        self.assertEqual(len(rows), 6)
        for i, row in enumerate(rows[1:], 1):
            self.assertEqual([json.loads(value)['_sample'] for value in row], ['本文-%06d' % i, 'SECOND-%06d' % i])

    def test_existing_data_is_preserved_even_with_force(self):
        cases = [('old', 'POST', 'json', '{"id":"${ITEM_ID}","fixed":7}', 'data/a.csv')]
        with workdir() as td:
            files = self.generate(td, cases, existing={'data/a.csv': b'ITEM_ID\r\nreal-value\r\n'})
        sampler = next(ET.fromstring(files['api_test.jmx']).iter('HTTPSamplerProxy'))
        self.assertEqual(sampler.find(".//stringProp[@name='Argument.value']").text, cases[0][3])


if __name__ == '__main__':
    unittest.main()
