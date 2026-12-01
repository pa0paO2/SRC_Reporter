from datetime import datetime
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

import MDreporter as reporter

ROOT = Path(__file__).resolve().parents[1]
PACKET = ('POST /demo?x=1&y=%20 HTTP/1.1\n'
          'Host: demo.invalid\n'
          'X-Demo: A|B <tag>&value\n'
          '  continuation\n'
          'Content-Type: application/json\n\n'
          '{"message":"demo\\ntext", "path":"C:\\demo"}')


def table_packet(value):
    return value.replace('|', '\\|').replace('\n', '<br>')


class HttpPacketAndDateTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        self.config = self.root / 'config.json'
        self.config.write_text(json.dumps({
            'word_template_path': str(ROOT / 'template/SRC模板.docx'),
            'output_dir': str(self.root / 'report'),
        }), encoding='utf-8')
        self.md = self.root / 'input.md'
        self.md.write_text('### 虚构问题\n步骤', encoding='utf-8')

    def write_packet_md(self, second=False):
        text = ('### 虚构问题一\n\n| 字段 | 值 |\n|---|---|\n'
                '| HTTP数据包 | ' + table_packet(PACKET) + ' |\n\n'
                '#### 复现流程\n步骤甲\n#### 修改方案\n建议甲')
        if second:
            text += ('\n### 虚构问题二\n| 字段 | 值 |\n|---|---|\n'
                     '| http 数据包 | GET /second HTTP/1.1<br>Host: second.invalid |\n\n'
                     '#### 复现流程\n步骤乙\n#### 修改方案\n建议乙')
        self.md.write_text(text, encoding='utf-8')

    def test_default_date_folder_created_and_reused(self):
        with patch('MDreporter.datetime') as clock:
            clock.now.return_value = datetime(2026, 12, 1, 10, 0)
            result = reporter.generate_report(str(self.md), str(self.config))
            expected = self.root / 'report' / '2026-12-01'
            self.assertEqual(Path(result['output_path']).parent, expected)
            self.assertTrue(expected.is_dir())
            sentinel = expected / 'preserved.txt'
            sentinel.write_text('keep', encoding='utf-8')
            again = reporter.generate_report(str(self.md), str(self.config))
            self.assertEqual(again['output_path'], result['output_path'])
            self.assertEqual(sentinel.read_text(encoding='utf-8'), 'keep')

    def test_custom_base_directory_gets_date_once(self):
        with patch('MDreporter.datetime') as clock:
            clock.now.return_value = datetime(2026, 12, 1, 23, 59)
            expected = self.root / 'chosen' / '2026-12-01'
            result = reporter.generate_report(str(self.md), str(self.config), output_dir=str(expected))
            self.assertEqual(Path(result['output_path']).parent, expected)
            self.assertFalse((expected / '2026-12-01').exists())

    def test_explicit_filename_stays_exact(self):
        target = self.root / 'exact.docx'
        result = reporter.generate_report(str(self.md), str(self.config), output_path=str(target))
        self.assertEqual(Path(result['output_path']), target)
        self.assertFalse((self.root / 'report').exists())

    def test_packet_table_preserves_breaks_spaces_json_and_special_characters(self):
        self.write_packet_md()
        parsed = reporter.parse_md_document(self.md.read_text(encoding='utf-8'))
        details = parsed['漏洞列表'][0]['漏洞详情']
        self.assertEqual(details['数据包'], PACKET)
        self.assertEqual(details['复现过程'], '步骤甲')
        result = reporter.generate_report(str(self.md), str(self.config), mode='src')
        doc = Document(result['output_path'])
        cell = doc.tables[2].cell(0, 1)
        self.assertEqual(cell.text.rstrip('\n'), PACKET)
        self.assertNotIn('<br>', cell.text)
        self.assertEqual(len(doc.inline_shapes), 0)
        runs = [r for p in cell.paragraphs for r in p.runs if r.text]
        self.assertTrue(all(r.font.name == 'Consolas' and r.font.size.pt == 9 for r in runs))

    def test_src_packets_do_not_mix(self):
        self.write_packet_md(second=True)
        result = reporter.generate_report(str(self.md), str(self.config), mode='src')
        first, second = [Document(item['output_path']) for item in result['reports']]
        self.assertIn('POST /demo', first.tables[2].cell(0, 1).text)
        self.assertNotIn('/second', first.tables[2].cell(0, 1).text)
        self.assertIn('GET /second', second.tables[2].cell(0, 1).text)
        self.assertNotIn('POST /demo', second.tables[2].cell(0, 1).text)

    def test_internal_packets_remain_separated(self):
        self.write_packet_md(second=True)
        result = reporter.generate_report(str(self.md), str(self.config), mode='internal')
        cell = Document(result['output_path']).tables[2].cell(0, 1)
        self.assertIn('1. 虚构问题一', cell.text)
        self.assertIn('2. 虚构问题二', cell.text)
        self.assertIn(PACKET, cell.text)
        self.assertIn('────', cell.text)
        self.assertNotIn('```', cell.text)

    def test_packet_aliases_and_conflicting_sources(self):
        for name in ('数据包', 'HTTP数据包', 'HTTP 数据包', 'http数据包', '请求数据包'):
            parsed = reporter.parse_md_document('### 示例\n|字段|值|\n|---|---|\n|'
                                                + name + '|GET / HTTP/1.1<br/>Host: demo.invalid|\n')
            self.assertEqual(parsed['漏洞列表'][0]['漏洞详情']['数据包'],
                             'GET / HTTP/1.1\nHost: demo.invalid')
        with self.assertRaisesRegex(ValueError, '不能同时填写'):
            reporter.parse_md_document('### 示例\n|字段|值|\n|---|---|\n|HTTP数据包|GET /|\n'
                                       '#### 请求数据包\n```http\nGET /other\n```')
        with self.assertRaisesRegex(ValueError, '重复字段'):
            reporter.parse_md_document('### 示例\n|字段|值|\n|---|---|\n'
                                       '|HTTP数据包|GET /|\n|请求数据包|GET /other|')

    def test_table_packet_does_not_steal_code_from_reproduction(self):
        parsed = reporter.parse_md_document('### 示例\n|字段|值|\n|---|---|\n|HTTP数据包|GET /|\n'
                                           '#### 复现流程\n```text\nkeep this code\n```')
        self.assertIn('keep this code', parsed['漏洞列表'][0]['漏洞详情']['复现过程'])
        self.assertEqual(parsed['漏洞列表'][0]['漏洞详情']['数据包'], 'GET /')

    def test_http_placeholder_and_long_cell_can_grow(self):
        doc = Document()
        table = doc.add_table(rows=1, cols=1)
        table.cell(0, 0).text = '{{HTTP数据包}}'
        table.rows[0].height = Pt(10)
        table.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        table.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
        table.cell(0, 0)._tc.get_or_add_tcPr().append(OxmlElement('w:noWrap'))
        template = self.root / 'template.docx'
        output = self.root / 'long.docx'
        doc.save(template)
        template_bytes = template.read_bytes()
        long_packet = PACKET + '\n' + '\n'.join('X-Demo-%d: %s' % (i, 'a' * 100) for i in range(150))
        self.assertTrue(reporter.replace_in_word_template(str(template), str(output), {'{数据包}': long_packet}))
        rendered = Document(output)
        self.assertEqual(rendered.tables[0].cell(0, 0).text.rstrip('\n'), long_packet)
        self.assertEqual(rendered.tables[0].rows[0].height_rule, WD_ROW_HEIGHT_RULE.AT_LEAST)
        self.assertFalse(list(rendered.tables[0].rows[0]._tr.iter(qn('w:cantSplit'))))
        self.assertFalse(list(rendered.tables[0].cell(0, 0)._tc.iter(qn('w:noWrap'))))
        self.assertEqual(template.read_bytes(), template_bytes)


if __name__ == '__main__':
    unittest.main()
