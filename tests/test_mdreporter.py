import contextlib
import io
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest

from docx import Document
import pandas as pd

import MDreporter as reporter

ROOT = Path(__file__).resolve().parents[1]


class LegacyReporterTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)

    def test_original_metadata_layout_and_selected_title(self):
        text = ('### 任务信息\n|公司名称|虚构单位|\n|:---:|---|\n'
                '|测试日期|2026-01-15|\n|漏洞名称|演示问题|\n|新增字段|任意值|\n'
                '### 演示问题\n代码之前\n```http\nDEMO\n```\n代码之后\n'
                '### 笔记\n私有笔记')
        result = reporter.parse_md_string(text)
        self.assertEqual(result['任务信息']['公司名称'], '虚构单位')
        self.assertEqual(result['任务信息']['测试日期'], '2026-01-15')
        self.assertEqual(result['任务信息']['新增字段'], '任意值')
        self.assertEqual(result['漏洞详情']['数据包'], 'DEMO')
        self.assertIn('代码之前', result['漏洞详情']['复现过程'])
        self.assertIn('代码之后', result['漏洞详情']['复现过程'])
        self.assertNotIn('私有笔记', result['漏洞详情']['漏洞详情'])

    def test_custom_heading_level_and_multiple_findings(self):
        result = reporter.parse_md_string('|字段|值|\n|---|---|\n|测试人|演示员|\n'
                                          '## 问题一\n文字\n## 问题二\n文字', 2)
        self.assertIn('问题一', result['漏洞详情']['漏洞详情'])
        self.assertIn('问题二', result['漏洞详情']['漏洞详情'])

    def test_dynamic_alias(self):
        result = reporter.flatten_dict({'任务信息': {'测试单位': '虚构单位'}},
                                       field_mapping={'测试单位': '公司'})
        self.assertEqual(result['{公司}'], '虚构单位')

    def test_duplicate_and_missing_title_fail(self):
        with self.assertRaises(ValueError):
            reporter.parse_md_string('|字段|值|\n|---|---|\n|测试人|a|\n|测试人|b|\n### 问题\n')
        with self.assertRaises(ValueError):
            reporter.parse_md_string('无漏洞标题')

    def test_no_fake_heading_in_code(self):
        result = reporter.parse_md_string('### 演示问题\n```md\n### 这不是漏洞\n```\n后续步骤')
        self.assertIn('后续步骤', result['漏洞详情']['复现过程'])
        self.assertEqual(result['任务信息']['漏洞名称'], '演示问题')

    def test_example_end_to_end_includes_images_and_fields(self):
        output = self.root / 'report.docx'
        result = reporter.generate_report(str(ROOT / 'examples/report.md'),
                                          str(ROOT / 'examples/config.json'), str(output))
        self.assertTrue(result['ok'])
        doc = Document(output)
        original = Document(ROOT / 'template/SRC模板.docx')
        all_text = '\n'.join([p.text for p in doc.paragraphs] +
                             [c.text for t in doc.tables for r in t.rows for c in r.cells])
        self.assertIn('星屿演示实验室', all_text)
        self.assertIn('2026-01-15', all_text)
        self.assertEqual(len(doc.tables), len(original.tables))
        self.assertEqual(doc.sections[0].page_width, original.sections[0].page_width)
        self.assertEqual(doc.sections[0].left_margin, original.sections[0].left_margin)
        self.assertEqual(doc.styles.element.xml, original.styles.element.xml)
        self.assertEqual(len(doc.inline_shapes), 2)
        expected = (ROOT / 'examples/images/demo.png').read_bytes()
        blobs = [r.target_part.blob for r in doc.part.rels.values() if not r.is_external
                 and r.reltype.endswith('/image')]
        self.assertIn(expected, blobs)
        self.assertFalse('个人笔记' in all_text)

    def test_legacy_reproduction_and_asset_images(self):
        image = self.root / '截图 空格.png'
        shutil.copyfile(ROOT / 'examples/images/demo.png', image)
        doc = Document()
        doc.add_paragraph('{复现过程}')
        doc.add_paragraph('{{资产证明}}')
        template, output = self.root / 'template.docx', self.root / 'out.docx'
        doc.save(template)
        self.assertTrue(reporter.replace_in_word_template(str(template), str(output), {
            '{复现过程}': '之前\n![步骤](截图%20空格.png)\n之后',
            '{资产证明}': '![证明](截图%20空格.png)'}, str(self.root)))
        image.unlink()
        self.assertEqual(len(Document(output).inline_shapes), 2)

    def test_run_format_and_both_braces(self):
        doc = Document()
        p = doc.add_paragraph()
        p.add_run('前缀 ').italic = True
        p.add_run('{{公').bold = True
        p.add_run('司}} / {公司}')
        p.add_run(' 后缀').underline = True
        template, output = self.root / 'template.docx', self.root / 'out.docx'
        doc.save(template)
        self.assertTrue(reporter.replace_in_word_template(str(template), str(output), {'{公司}': '虚构单位'}))
        p = Document(output).paragraphs[0]
        self.assertEqual(p.text, '前缀 虚构单位 / 虚构单位 后缀')
        self.assertTrue(p.runs[0].italic and p.runs[-1].underline)

    def test_missing_images_and_unknown_fields_do_not_write_output(self):
        doc = Document()
        doc.add_paragraph('{复现过程}')
        template, output = self.root / 'template.docx', self.root / 'out.docx'
        doc.save(template)
        self.assertFalse(reporter.replace_in_word_template(str(template), str(output),
                         {'{复现过程}': '![图](missing.png)'}, str(self.root)))
        self.assertFalse(output.exists())
        self.assertFalse(reporter.replace_in_word_template(str(template), str(output), {}))
        self.assertFalse(output.exists())

    def test_excel_enrichment_remains_available(self):
        excel = self.root / 'synthetic.xlsx'
        pd.DataFrame([{'漏洞名称': '演示问题', '威胁描述': '虚构描述', '解决方案': '虚构建议'}]).to_excel(excel, index=False)
        result = {'任务信息': {'漏洞名称': '演示问题'}, '漏洞详情': {}}
        reporter.find_vulnerability_in_excel(result, str(excel))
        self.assertEqual(result['漏洞详情']['威胁描述'], '虚构描述')

    def test_cli_old_entry_and_failure_exit_code(self):
        command = [sys.executable, str(ROOT / 'MDreporter.py'), str(ROOT / 'examples/report.md'),
                   '--config', str(ROOT / 'examples/config.json'), '--output', str(self.root / 'cli.docx')]
        success = subprocess.run(command, capture_output=True, encoding='utf-8')
        self.assertEqual(success.returncode, 0, success.stderr)
        self.assertIn('报告生成成功', success.stdout)
        command[2] = str(self.root / 'missing.md')
        failed = subprocess.run(command, capture_output=True, encoding='utf-8')
        self.assertEqual(failed.returncode, 1)
        self.assertNotIn('报告生成成功', failed.stdout)


if __name__ == '__main__':
    with contextlib.redirect_stdout(io.StringIO()):
        unittest.main()
