import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
import pandas as pd

import MDreporter as reporter

ROOT = Path(__file__).resolve().parents[1]


def report_text(document):
    return '\n'.join([p.text for p in document.paragraphs] +
                     [c.text for t in document.tables for row in t.rows for c in row.cells])


class ReportModesTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        self.config = self.root / 'config.json'
        self.config.write_text(json.dumps({
            'word_template_path': str(ROOT / 'template/SRC模板.docx')
        }), encoding='utf-8')

    def write_md(self, text):
        md = self.root / 'input.md'
        md.write_text(text, encoding='utf-8')
        return str(md)

    def generate(self, mode, text=None, **kwargs):
        md = self.write_md(text) if text is not None else str(ROOT / 'examples/report.md')
        return reporter.generate_report(md, str(self.config), mode=mode,
                                        output_dir=str(self.root / 'output'), **kwargs)

    def test_section_markers_do_not_leak_and_fixes_are_routed(self):
        parsed = reporter.parse_md_document((ROOT / 'examples/report.md').read_text(encoding='utf-8'))
        first, second = parsed['漏洞列表']
        self.assertNotIn('复现流程', first['漏洞详情']['复现过程'])
        self.assertNotIn('修复建议', first['漏洞详情']['复现过程'])
        self.assertNotIn('补充演示状态检查', first['漏洞详情']['复现过程'])
        self.assertEqual(first['漏洞详情']['解决方案'], '补充演示状态检查。')
        self.assertEqual(second['漏洞详情']['解决方案'], '补充第二个演示场景的提示信息。')
        self.assertEqual(first['任务信息']['危害级别'], '高危')
        self.assertEqual(second['任务信息']['漏洞URL'], 'https://demo.invalid/scene-two')

    def test_internal_summary_and_original_template_sections(self):
        result = self.generate('internal')
        self.assertEqual((result['report_count'], result['vulnerability_count']), (1, 2))
        doc = Document(result['output_path'])
        self.assertIn('2项安全问题', doc.paragraphs[0].text)
        names = doc.tables[1].cell(0, 1).text
        self.assertIn('1. 演示问题一', names)
        self.assertIn('2. 演示问题二', names)
        self.assertIn('高危：1项', doc.tables[1].cell(1, 1).text)
        self.assertIn('中危：1项', doc.tables[1].cell(1, 1).text)
        reproduction = doc.tables[2].cell(1, 1).text
        self.assertIn('1. 演示问题一', reproduction)
        self.assertIn('2. 演示问题二', reproduction)
        self.assertIn('────', reproduction)
        self.assertNotIn('复现流程', reproduction)
        self.assertNotIn('修复建议', reproduction)
        self.assertNotIn('补充演示状态检查', reproduction)
        fixes = doc.tables[3].cell(0, 1).text
        self.assertIn('补充演示状态检查', fixes)
        self.assertIn('补充第二个演示场景', fixes)
        self.assertEqual(len(doc.inline_shapes), 2)
        self.assertEqual(doc.styles.element.xml, Document(ROOT / 'template/SRC模板.docx').styles.element.xml)

    def test_src_reports_do_not_contaminate_each_other(self):
        result = self.generate('src')
        self.assertEqual((result['report_count'], result['vulnerability_count']), (2, 2))
        self.assertNotIn('output_path', result)
        first, second = [Document(item['output_path']) for item in result['reports']]
        self.assertEqual(first.tables[1].cell(0, 1).text, '演示问题一（虚构）')
        self.assertEqual(second.tables[1].cell(0, 1).text, '演示问题二（虚构）')
        self.assertNotIn('演示问题二', report_text(first))
        self.assertNotIn('演示问题一', report_text(second))
        self.assertIn('补充演示状态检查', first.tables[3].cell(0, 1).text)
        self.assertNotIn('补充第二个', report_text(first))
        self.assertIn('补充第二个', second.tables[3].cell(0, 1).text)
        self.assertEqual([len(first.inline_shapes), len(second.inline_shapes)], [1, 1])

    def test_internal_groups_per_company_and_system(self):
        result = self.generate('internal', '|字段|值|\n|---|---|\n|系统名称|系统甲|\n'
                               '### 问题一\n步骤甲\n### 问题二\n|字段|值|\n|---|---|\n'
                               '|系统名称|系统乙|\n\n步骤乙\n### 问题三\n步骤丙')
        self.assertEqual(result['report_count'], 2)
        self.assertEqual([r['vulnerability_count'] for r in result['reports']], [2, 1])
        self.assertEqual([r['system'] for r in result['reports']], ['系统甲', '系统乙'])
        self.assertNotIn('步骤乙', report_text(Document(result['reports'][0]['output_path'])))

    def test_global_vulnerability_name_does_not_filter_modes(self):
        result = self.generate('src', '|字段|值|\n|---|---|\n|漏洞名称|问题一|\n'
                               '### 问题一\n甲\n### 问题二\n乙')
        self.assertEqual(result['report_count'], 2)

    def test_explicit_system_parent_headings_group_reports(self):
        result = self.generate('internal', '## 系统：系统甲\n### 问题一\n步骤甲\n'
                               '### 问题二\n步骤乙\n## 系统：系统乙\n### 问题三\n步骤丙')
        self.assertEqual([r['system'] for r in result['reports']], ['系统甲', '系统乙'])
        self.assertEqual([r['vulnerability_count'] for r in result['reports']], [2, 1])

    def test_duplicate_titles_have_unique_paths(self):
        result = self.generate('src', '### 相同标题\n甲\n### 相同标题\n乙')
        paths = [r['output_path'] for r in result['reports']]
        self.assertEqual(len(set(paths)), 2)
        self.assertIn('甲', report_text(Document(paths[0])))
        self.assertNotIn('乙', report_text(Document(paths[0])))
        self.assertIn('乙', report_text(Document(paths[1])))

    def test_later_image_failure_does_not_publish_half_batch(self):
        with self.assertRaises(RuntimeError):
            self.generate('src', '### 问题一\n普通文字\n### 问题二\n![图](missing.png)')
        self.assertEqual(list((self.root / 'output').rglob('*.docx')), [])
        self.assertEqual(list((self.root / 'output').rglob('.src-reporter-*')), [])

    def test_multiple_reports_reject_single_output_path(self):
        with self.assertRaisesRegex(ValueError, 'output-dir'):
            reporter.generate_report(str(ROOT / 'examples/report.md'), str(self.config),
                                      output_path=str(self.root / 'out.docx'), mode='src')
        self.assertFalse((self.root / 'out.docx').exists())

    def test_locked_existing_report_is_preserved_with_clear_error(self):
        target = self.root / 'locked.docx'
        target.write_bytes(b'existing report')
        real_replace = reporter.os.replace

        def replace(source, destination):
            if Path(destination) == target:
                raise PermissionError('locked')
            return real_replace(source, destination)

        with patch('MDreporter.os.replace', side_effect=replace):
            with self.assertRaisesRegex(PermissionError, 'Word/WPS'):
                reporter.generate_report(str(ROOT / 'examples/report.md'), str(self.config),
                                          output_path=str(target), mode='internal')
        self.assertEqual(target.read_bytes(), b'existing report')
        self.assertEqual(list(self.root.glob('.src-reporter-*')), [])

    def test_local_fixes_take_priority_and_excel_fills_each_finding(self):
        excel = self.root / 'synthetic.xlsx'
        pd.DataFrame([
            {'漏洞名称': '问题一', '威胁描述': '描述甲', '解决方案': '库修复甲'},
            {'漏洞名称': '问题二', '威胁描述': '描述乙', '解决方案': '库修复乙'},
        ]).to_excel(excel, index=False)
        config = json.loads(self.config.read_text(encoding='utf-8'))
        config['xls_file_path'] = str(excel)
        self.config.write_text(json.dumps(config), encoding='utf-8')
        result = self.generate('src', '### 问题一\n#### 复现过程\n步骤甲\n'
                               '#### 修改方案\n手工修复甲\n### 问题二\n步骤乙')
        first, second = [Document(r['output_path']) for r in result['reports']]
        self.assertEqual(first.tables[3].cell(0, 1).text.strip(), '手工修复甲')
        self.assertEqual(second.tables[3].cell(0, 1).text.strip(), '库修复乙')
        self.assertIn('描述甲', first.tables[1].cell(2, 1).text)
        self.assertIn('描述乙', second.tables[1].cell(2, 1).text)

    def test_code_markers_and_images_in_request_are_literal(self):
        text = ('### 问题一\n#### 请求数据包\n````text\n### 不是漏洞\n'
                '#### 修复建议\n![图](missing.png)\n```\n````\n'
                '#### 复现流程\n步骤甲\n#### 整改方案\n真正建议')
        result = self.generate('src', text)
        self.assertEqual(result['vulnerability_count'], 1)
        doc = Document(result['output_path'])
        self.assertIn('![图](missing.png)', doc.tables[2].cell(0, 1).text)
        self.assertEqual(doc.tables[3].cell(0, 1).text.strip(), '真正建议')
        self.assertEqual(len(doc.inline_shapes), 0)

    def test_solution_code_preserves_heading_text(self):
        result = reporter.parse_md_document('### 问题\n#### 修复建议\n````md\n'
                                             '#### 复现流程\n```\n````\n真正建议')
        details = result['漏洞列表'][0]['漏洞详情']
        self.assertIn('#### 复现流程', details['解决方案'])
        self.assertEqual(details['复现过程'], '')

    def test_src_cli_output_directory(self):
        completed = subprocess.run([
            sys.executable, str(ROOT / 'MDreporter.py'), str(ROOT / 'examples/report.md'),
            '--config', str(self.config), '--mode', 'src', '--output-dir', str(self.root / 'cli'),
        ], capture_output=True, encoding='utf-8')
        self.assertEqual(completed.returncode, 0, completed.stdout + completed.stderr)
        self.assertIn('2 份报告', completed.stdout)
        self.assertEqual(len(list((self.root / 'cli').rglob('*.docx'))), 2)


if __name__ == '__main__':
    unittest.main()
