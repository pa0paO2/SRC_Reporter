import re
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.oxml.ns import qn
import os
import urllib.parse
import argparse
import json
import tempfile
import sys
from copy import deepcopy
from collections import Counter
from datetime import datetime


HTTP_PACKET_FIELDS = ('数据包', 'HTTP数据包', 'HTTP 数据包', 'http数据包',
                      '请求数据包', 'HTTP请求包', 'HTTP请求', '请求报文', '请求包')


def _is_packet_field(name):
    normalized = re.sub(r'\s+', '', name).casefold()
    return normalized in {re.sub(r'\s+', '', item).casefold() for item in HTTP_PACKET_FIELDS}


def _packet_cell_text(value):
    # 只转换表格换行标记，不能将 JSON 中的字面 \\n、URL 的 % 编码等擅自解码。
    if value.startswith('`') and value.endswith('`'):
        fence = re.match(r'^`+', value)[0]
        if len(value) >= 2 * len(fence) and value.endswith(fence):
            value = value[len(fence):-len(fence)]
    return re.sub(r'<br\s*/?>', '\n', value, flags=re.I)


def read_md_file(file_path):
    try:
        # 使用UTF-8编码打开文件
        with open(file_path, 'r', encoding='utf-8-sig') as f:
            content = f.read()
            print("[+] 读取{" + file_path + "}成功")
            # print(content)
            return content
    except Exception as e:
        print(f"[-] 读取文件失败: {str(e)}")
        return None


def _metadata_rows(lines):
    """沿用两列信息表，兼容第一行直接写字段值的旧格式。"""
    result = {}
    fence_char, fence_length = '', 0
    for line in lines:
        fence = re.match(r'^ {0,3}(`{3,}|~{3,})(.*)$', line)
        if fence:
            if not fence_char:
                fence_char, fence_length = fence[1][0], len(fence[1])
            elif fence[1][0] == fence_char and len(fence[1]) >= fence_length and not fence[2].strip():
                fence_char = ''
            continue
        if fence_char or not line.lstrip().startswith('|'):
            continue
        cells = [re.sub(r'\\\|', '|', cell).strip()
                 for cell in re.split(r'(?<!\\)\|', line.strip().strip('|'))]
        if len(cells) != 2:
            raise ValueError('任务信息请使用两列“字段 | 值”表格')
        key, value = cells
        if all(re.fullmatch(r':?-{3,}:?', c.replace(' ', '')) for c in cells):
            continue
        if key in {'字段', '字段名', '项目', '任务信息'} and value in {'值', '内容', '字段值'}:
            continue
        if _is_packet_field(key):
            key, value = '数据包', _packet_cell_text(value)
        if not key or key in {'复现过程', '漏洞详情', '威胁描述', '解决方案'}:
            raise ValueError(f'任务信息字段名为空或为正文保留名称：{key}')
        if key in result:
            raise ValueError(f'任务信息存在重复字段：{key}')
        result[key] = value
    return result


def _section_kind(title):
    title = title.strip(' *：:')
    title = re.sub(r'^(?:[一二三四五六七八九十]+[、.．]|\d+[、.．])\s*', '', title)
    title = title.strip(' *：:')
    if _is_packet_field(title):
        return '数据包'
    aliases = {
        '复现': ('复现流程', '复现过程', '复现步骤', '漏洞复现', '漏洞复现过程', '验证过程'),
        '解决方案': ('修复建议', '修改方案', '修复方案', '解决方案', '整改建议', '整改方案',
                    '修改建议', '修复措施', '整改措施', '漏洞修复建议'),
        '威胁描述': ('威胁描述', '漏洞描述', '漏洞影响', '风险描述', '漏洞危害'),
        '数据包': HTTP_PACKET_FIELDS,
    }
    return next((key for key, names in aliases.items() if title in names), None)


def _first_code_block(text):
    lines = text.splitlines(keepends=True)
    for index, line in enumerate(lines):
        opening = re.match(r'^ {0,3}(`{3,}|~{3,})(.*)$', line.rstrip('\r\n'))
        if not opening:
            continue
        for end in range(index + 1, len(lines)):
            closing = re.match(r'^ {0,3}(`{3,}|~{3,})\s*$', lines[end])
            if closing and closing[1][0] == opening[1][0] and len(closing[1]) >= len(opening[1]):
                return ''.join(lines[index + 1:end]).strip(), ''.join(lines[:index] + lines[end + 1:]).strip()
        raise ValueError('Markdown 代码块未闭合')
    return '', text.strip()


def _finding_sections(lines, heading_level, shared_packet=''):
    local_lines, offset = [], 0
    # 漏洞标题后、正文开始前的信息表可覆盖公司/系统/级别/URL 等共享字段。
    for offset, line in enumerate(lines):
        if not line.strip() or line.lstrip().startswith('|') or re.fullmatch(r'\s*#{1,6}\s+漏洞信息\s*', line):
            local_lines.append(line)
            continue
        break
    else:
        offset = len(lines)
    metadata = _metadata_rows(local_lines)
    has_local_packet = '数据包' in metadata
    table_packet = metadata.pop('数据包', shared_packet)
    blocks = {key: [] for key in ('复现', '解决方案', '威胁描述', '数据包')}
    current, fence_char, fence_length = '复现', '', 0
    for line in lines[offset:]:
        fence = re.match(r'^ {0,3}(`{3,}|~{3,})(.*)$', line)
        heading = None if fence_char else re.match(r'^ {0,3}(#{1,6})\s+(.+?)\s*#*\s*$', line)
        kind = _section_kind(heading[2]) if heading and len(heading[1]) > heading_level else None
        if kind:
            current = kind
            continue
        blocks[current].append(line)
        if fence:
            if not fence_char:
                fence_char, fence_length = fence[1][0], len(fence[1])
            elif fence[1][0] == fence_char and len(fence[1]) >= fence_length and not fence[2].strip():
                fence_char = ''
    if fence_char:
        raise ValueError('Markdown 代码块未闭合')
    blocks = {key: '\n'.join(value).strip() for key, value in blocks.items()}
    if has_local_packet and table_packet.strip() and blocks['数据包'].strip():
        raise ValueError('同一漏洞的 HTTP 数据包不能同时填写在信息表和数据包子节中，请保留一处')
    if blocks['数据包']:
        code, _ = _first_code_block(blocks['数据包'])
        data, reproduction = code or blocks['数据包'], blocks['复现']
    elif table_packet.strip():
        data, reproduction = table_packet, blocks['复现']
    else:
        data, reproduction = _first_code_block(blocks['复现'])
    return metadata, {'数据包': data, '复现过程': reproduction,
                      '威胁描述': blocks['威胁描述'], '解决方案': blocks['解决方案']}


def parse_md_document(md_string, heading_level=3, excluded_sections=None):
    """解析为共享信息和独立漏洞；两种输出模式使用同一数据，不相互串内容。"""
    if type(heading_level) is not int or not 1 <= heading_level <= 6:
        raise ValueError('漏洞标题级别必须为 1 到 6 的整数')
    excluded = set(excluded_sections if excluded_sections is not None else ['任务信息', '笔记', '备注'])
    excluded.update(['测试总结', '测试结论', '报告总结', '总结'])
    # 按原有标题分节；代码块内的 ### 不参与分节。
    sections, current, preamble = [], None, []
    fence_char, fence_length = '', 0
    for line in md_string.splitlines():
        fence = re.match(r'^ {0,3}(`{3,}|~{3,})(.*)$', line)
        heading = None if fence_char else re.match(r'^ {0,3}(#{1,6})\s+(.+?)\s*#*\s*$', line)
        if heading and len(heading[1]) <= heading_level:
            current = {'level': len(heading[1]), 'title': heading[2], 'lines': []}
            sections.append(current)
        elif current is None:
            preamble.append(line)
        else:
            current['lines'].append(line)
        if fence:
            if not fence_char:
                fence_char, fence_length = fence[1][0], len(fence[1])
            elif fence[1][0] == fence_char and len(fence[1]) >= fence_length and not fence[2].strip():
                fence_char = ''

    candidates = [s for s in sections if s['level'] == heading_level and s['title'] not in excluded]
    if not candidates:
        raise ValueError(f'未找到 {heading_level} 级漏洞标题')
    first = sections.index(candidates[0])
    metadata_lines = preamble + [line for s in sections[:first] for line in s['lines']]
    metadata = _metadata_rows(metadata_lines)
    defaults = {key: '' for key in ('公司名称', '单位地址', '系统名称', '域名', '漏洞名称',
                                    '漏洞URL', '危害级别', '测试日期', '修改日期', '资产证明')}
    defaults.update(metadata)
    shared_packet = defaults.pop('数据包', '')
    findings, current_system = [], None
    candidate_ids = {id(section) for section in candidates}
    for section in sections:
        system_heading = re.fullmatch(r'(?:系统|系统名称|测试系统)\s*[:：]\s*(.+)', section['title'])
        if section['level'] < heading_level and system_heading:
            current_system = system_heading[1].strip()
        if id(section) not in candidate_ids:
            continue
        local, details = _finding_sections(section['lines'], heading_level, shared_packet)
        info = dict(defaults)
        if current_system is not None:
            info['系统名称'] = current_system
        info.update(local)
        info['漏洞名称'] = section['title']
        if not info['测试日期']:
            now = datetime.now()
            info['测试日期'] = f'{now.year}年{now.month}月{now.day}日'
        if not info.get('日期'):
            info['日期'] = info['测试日期']
        if not info['系统名称']:
            info['系统名称'] = info.get('系统') or info.get('测试系统') or ''
        findings.append({'任务信息': info, '漏洞详情': details})
    return {'任务信息': metadata, '漏洞列表': findings}


def _complete_finding(finding):
    title = finding['任务信息']['漏洞名称']
    details = finding['漏洞详情']
    blocks = ['### ' + title]
    for key, heading in (('威胁描述', '威胁描述'), ('数据包', '请求数据包'),
                         ('复现过程', '复现流程'), ('解决方案', '修复建议')):
        if details.get(key):
            value = details[key]
            if key == '数据包':
                fence = '`' * max(3, max((len(m[0]) + 1 for m in re.finditer(r'`+', value)), default=3))
                value = fence + '\n' + value + '\n' + fence
            blocks.append('#### ' + heading + '\n' + value)
    return '\n\n'.join(blocks)


# //TODO: 内部测试模式的漏洞统计与汇总展示待优化，后续再处理。
def combine_findings(findings):
    """沿用模板原字段，将每个漏洞编号并隔开，修复建议仍留在独立位置。"""
    if len(findings) == 1:
        result = deepcopy(findings[0])
        result['任务信息']['漏洞数量'] = '1'
        result['漏洞详情']['漏洞详情'] = _complete_finding(findings[0])
        return result
    info = deepcopy(findings[0]['任务信息'])
    info['漏洞数量'] = str(len(findings))
    for key in ('漏洞名称', '漏洞URL'):
        info[key] = '\n'.join(f'{index}. {finding["任务信息"][key] or "未提供"}'
                              for index, finding in enumerate(findings, 1))
    levels = Counter(f['任务信息']['危害级别'] or '未定级' for f in findings)
    info['危害级别'] = '；'.join(f'{key}：{value}项' for key, value in levels.items())
    details = {}
    for key in ('数据包', '复现过程', '威胁描述', '解决方案'):
        parts = []
        for index, finding in enumerate(findings, 1):
            value = finding['漏洞详情'][key]
            if key == '数据包' and value:
                fence = '`' * max(3, max((len(m[0]) + 1 for m in re.finditer(r'`+', value)), default=3))
                value = fence + '\n' + value + '\n' + fence
            parts.append(f'### {index}. {finding["任务信息"]["漏洞名称"]}\n\n{value or "未提供"}')
        details[key] = '\n\n---\n\n'.join(parts)
    details['漏洞详情'] = '\n\n---\n\n'.join(_complete_finding(f) for f in findings)
    return {'任务信息': info, '漏洞详情': details}


def parse_md_string(md_string, heading_level=3, excluded_sections=None):
    """保留原解析函数入口；生成模式使用 parse_md_document 读取全部漏洞。"""
    document = parse_md_document(md_string, heading_level, excluded_sections)
    name = document['任务信息'].get('漏洞名称')
    findings = document['漏洞列表']
    if name:
        findings = [f for f in findings if f['任务信息']['漏洞名称'] == name]
        if not findings:
            raise ValueError(f'未找到与任务信息“漏洞名称”一致的标题：{name}')
    return combine_findings(findings)


def find_vulnerability_in_excel(result, excel_file_path, dataframe=None):
    """
    在Excel文件中查找漏洞名称并返回对应行的内容

    参数:
    result (dict): 包含任务信息的字典，通过parse_md_string函数生成
    excel_file_path (str): Excel文件的路径

    返回:
    pandas.DataFrame: 包含匹配行的DataFrame，如果未找到则返回空DataFrame
    """
    # 读取Excel文件
    try:
        df = pd.read_excel(excel_file_path) if dataframe is None else dataframe
    except Exception as e:
        raise ValueError(f'读取Excel文件失败：{excel_file_path}') from e

    # 获取漏洞名称
    vulnerability_name = result.get('任务信息', {}).get('漏洞名称')
    if not vulnerability_name:
        print("[-] 未找到漏洞名称，请到{" + excel_file_path + "}中检查漏洞名称是否相同！")
        return pd.DataFrame()

    # 在Excel文件中查找漏洞名称
    if '漏洞名称' in df.columns:
        # 查找完全匹配的行
        matching_rows = df[df['漏洞名称'] == vulnerability_name]

        if not matching_rows.empty:
            print(f"[+] 找到 {len(matching_rows)} 条匹配记录")
            print("[+] 匹配到 **" + vulnerability_name + "** 漏洞")
            # 提取威胁描述和解决方案字段
            threat_description = matching_rows['威胁描述'].iloc[0] if '威胁描述' in matching_rows.columns else ''
            solution = matching_rows['解决方案'].iloc[0] if '解决方案' in matching_rows.columns else ''
            threat_description = '' if pd.isna(threat_description) else str(threat_description)
            solution = '' if pd.isna(solution) else str(solution)
            # print(threat_description)
            # print(solution)
            # 添加到result的漏洞名部分
            if '漏洞详情' in result:
                if not result['漏洞详情'].get('威胁描述', '').strip():
                    result['漏洞详情']['威胁描述'] = threat_description
                if not result['漏洞详情'].get('解决方案', '').strip():
                    result['漏洞详情']['解决方案'] = solution
                print("[+] 已使用漏洞库补充未填写的威胁描述和解决方案")

            return matching_rows
        else:
            print(f"[-] 未找到漏洞名称为 '{vulnerability_name}' 的记录")

    return pd.DataFrame()


def flatten_dict(nested_dict, prefix='', field_mapping=None):
    """
    将嵌套字典转换为平面替换字典（无前缀）
    :param nested_dict: 嵌套字典
    :param prefix: 内部使用参数，无需传递
    :return: 平面字典 {'{{键名}}': 值}
    """
    flat_dict = {}
    for key, value in nested_dict.items():
        if isinstance(value, dict):
            flat_dict.update(flatten_dict(value))
        else:
            # # 处理Windows路径中的反斜杠
            # if isinstance(value, str) and '\\' in value:
            #     value = value.replace('\\', '/')
            flat_dict[f"{{{key}}}"] = value  # 改为单层花括号更符合常见模板格式
    for source, target in (field_mapping or {}).items():
        if f'{{{source}}}' not in flat_dict:
            raise ValueError(f'字段映射的源字段不存在：{source}')
        flat_dict[f'{{{target}}}'] = flat_dict[f'{{{source}}}']
    if '{数据包}' in flat_dict:
        for name in HTTP_PACKET_FIELDS:
            flat_dict['{' + name + '}'] = flat_dict['{数据包}']
    return flat_dict


def replace_in_word_template(template_path, output_path, replacements, md_base_dir=None,
                             title_summary=None, structured_data=False, verbose=True):
    """
    完整的Word模板处理函数，包含：
    1. URL编码解码（如%20转空格）
    2. 智能占位符检测
    3. 图片插入功能
    4. 空内容跳过优化
    """
    try:

        if os.path.realpath(template_path) == os.path.realpath(output_path):
            raise ValueError('输出文件不能覆盖 Word 模板')
        output_dir = os.path.dirname(output_path)
        if output_dir:  # 非空目录时才创建
            os.makedirs(output_dir, exist_ok=True)
        doc = Document(template_path)

        # ================= 预处理复现过程内容 =================
        def resolve_image_path(raw_path):
            decoded = urllib.parse.unquote(raw_path.strip().strip('<>'))
            if re.match(r'https?://', decoded, re.I):
                raise ValueError('图片请使用本地文件路径，不自动下载网络图片')
            path = os.path.normpath(os.path.join(md_base_dir or os.getcwd(), decoded))
            if not os.path.isfile(path):
                raise FileNotFoundError(f'图片不存在：{path}')
            return path

        def extract_text_paths(content):
            """保留旧图片插入流程，补充 Markdown、相对路径、中文和空格路径。"""
            images, lines = [], []
            image_pattern = r'!\[[^\]]*\]\((<[^>]+>|(?:[^()]|\([^()]*\))+)\)'
            fence_char, fence_length = '', 0

            def replace_image(match):
                raw_path = re.sub(r'\s+"[^"\n]*"$', '', match[1]).strip()
                images.append(resolve_image_path(raw_path))
                return '[图片位置]'

            for line in str(content).splitlines():
                fence = re.match(r'^ {0,3}(`{3,}|~{3,})(.*)$', line)
                if fence:
                    if not fence_char:
                        fence_char, fence_length = fence[1][0], len(fence[1])
                    elif fence[1][0] == fence_char and len(fence[1]) >= fence_length and not fence[2].strip():
                        fence_char = ''
                    lines.append(line)
                    continue
                if fence_char:
                    lines.append(line)
                    continue
                replaced = re.sub(image_pattern, replace_image, line)
                if replaced == line and re.fullmatch(
                    r'\s*(?:[a-zA-Z]:[\\/]|/|\.{1,2}[\\/]|[^\s/\\]+[/\\])[^\r\n]+\.(?:png|jpe?g|gif|bmp|tiff?)\s*',
                    line, re.I
                ):
                    images.append(resolve_image_path(line.strip()))
                    replaced = '[图片位置]'
                lines.append(replaced)
            return images, '\n'.join(lines)

        def insert_markdown_content(anchor, content, literal=False):
            """沿用 python-docx 插图，在模板锚点前按原顺序新增标题、文字和图片。"""
            paths, processed = ([], str(content)) if literal else extract_text_paths(content)
            base_properties = anchor._p.pPr
            base_run_properties = next((run._r.rPr for run in anchor.runs if run._r.rPr is not None), None)
            image_index, fence_char, fence_length = 0, '', 0
            paragraph_index = 0
            for line in processed.splitlines():
                fence = None if literal else re.match(r'^ {0,3}(`{3,}|~{3,})(.*)$', line)
                if fence and not fence_char:
                    fence_char, fence_length = fence[1][0], len(fence[1])
                    continue
                if fence and fence_char and fence[1][0] == fence_char and len(fence[1]) >= fence_length and not fence[2].strip():
                    fence_char = ''
                    continue
                heading = None if fence_char or literal else re.match(r'^(#{1,6})\s+(.+)$', line)
                paragraph = doc.add_paragraph()
                anchor._p.addprevious(paragraph._p)
                if base_properties is not None:
                    paragraph._p.insert(0, deepcopy(base_properties))
                paragraph_index += 1
                if paragraph_index > 1:
                    paragraph.paragraph_format.page_break_before = False
                # 继承原模板占位符的直接段落/字体格式。
                paragraph.style = anchor.style
                paragraph.paragraph_format.keep_together = anchor.paragraph_format.keep_together
                if heading:
                    line = heading[2]
                    paragraph.paragraph_format.keep_with_next = True
                if not fence_char and not literal and re.fullmatch(r'\s*(?:-{3,}|\*{3,})\s*', line):
                    line = '────────────────────────'
                parts = line.split('[图片位置]') if not fence_char and not literal else [line]
                for index, part in enumerate(parts):
                    run = paragraph.add_run(part)
                    if base_run_properties is not None:
                        run._r.insert(0, deepcopy(base_run_properties))
                    if heading:
                        run.bold = True
                    if fence_char or literal:
                        run.font.name = 'Consolas'
                        run.font.size = Pt(9)
                        paragraph.paragraph_format.space_before = Pt(0)
                        paragraph.paragraph_format.space_after = Pt(0)
                        paragraph.paragraph_format.line_spacing = 1.0
                        paragraph.paragraph_format.keep_together = False
                        paragraph.paragraph_format.keep_with_next = False
                    if index < len(parts) - 1:
                        paragraph.add_run().add_picture(paths[image_index], width=Inches(5.5))
                        image_index += 1
            # Word 要求表格单元格最后是段落；清空而不删除原锚点。
            anchor.clear()

        # ================= 段落处理核心逻辑 =================
        def process_paragraph(paragraph):
            """增强型段落处理函数"""
            original_text = paragraph.text
            original_text = re.sub(r'\{\{\s*([^{}]+?)\s*\}\}', r'{\1}', original_text)

            # 跳过空段落
            if not original_text.strip():
                return

            block_keys = ('漏洞详情', '复现过程', '解决方案', '威胁描述', '数据包')
            marker = re.fullmatch(r'\{\s*([^{}]+?)\s*\}', original_text.strip())
            if marker and _is_packet_field(marker[1]):
                original_text = '{数据包}'
                # 长报文允许撑高单元格、跨页，不改变原模板文件。
                cell = next(paragraph._p.iterancestors(qn('w:tc')), None)
                if cell is not None:
                    for tag in ('w:noWrap', 'w:tcFitText'):
                        for item in list(cell.iter(qn(tag))):
                            item.getparent().remove(item)
                    row = next(cell.iterancestors(qn('w:tr')), None)
                    if row is not None:
                        for item in list(row.iter(qn('w:cantSplit'))):
                            item.getparent().remove(item)
                        for item in row.iter(qn('w:trHeight')):
                            if item.get(qn('w:hRule')) == 'exact':
                                item.set(qn('w:hRule'), 'atLeast')
            for name in block_keys:
                key = '{' + name + '}'
                if original_text.strip() == key:
                    value = replacements.get(key, '')
                    if value:
                        insert_markdown_content(paragraph, value, literal=name == '数据包' and not structured_data)
                    else:
                        paragraph.clear()
                    return
                if name in ('漏洞详情', '复现过程') and key in original_text:
                    raise ValueError(f'{name}占位符必须独占一个段落或单元格段落')

            if '{资产证明}' in original_text:
                asset_proof = replacements.get('{资产证明}', '')
                match = re.search(r'!\[.*?\]\((.*?)\)', asset_proof)
                img_path = None
                if match:
                    raw_path = match.group(1)
                    img_path = resolve_image_path(raw_path)
                    img_path = img_path.replace('\\', '/')  # Windows 兼容
                else:
                    if not asset_proof:
                        paragraph.clear()
                        return
                    raise ValueError('资产证明应为 Markdown 图片格式：![说明](图片路径)')

                # 清空段落
                paragraph.clear()

                # 真正插入图片
                if os.path.isfile(img_path):
                    try:
                        paragraph.add_run().add_picture(img_path, width=Inches(5.5))
                        print(f'[+] 资产证明图片已插入：{img_path}')
                    except Exception as e:
                        raise ValueError(f'资产证明图片插入失败：{img_path}') from e
                else:
                    raise FileNotFoundError(f'资产证明图片不存在：{img_path}')
                return  # 防止后续逻辑覆盖

            # 普通占位符处理（优化版）
            if '{' not in original_text and '}' not in original_text:
                return

            # ...（原有普通占位符处理逻辑保持不变）...
            # 精确提取占位符
            placeholders = re.findall(r'\{[^{}]*\}', original_text)
            if not placeholders:
                return

            # 仅修改占位符区间，保留周围格式；兼容单/双花括号及跨 run 标记。
            source_text = paragraph.text
            spans, offset = [], 0
            for run in paragraph.runs:
                end = offset + len(run.text)
                spans.append((run, offset, end))
                offset = end
            token_pattern = r'\{\{\s*([^{}]+?)\s*\}\}|\{([^{}]+)\}'
            paragraph_values = replacements
            if title_summary and paragraph._p is doc.paragraphs[0]._p:
                paragraph_values = dict(replacements, **{'{漏洞名称}': title_summary})
            for match in reversed(list(re.finditer(token_pattern, source_text))):
                key = '{' + (match[1] or match[2]).strip() + '}'
                if _is_packet_field((match[1] or match[2]).strip()):
                    key = '{数据包}'
                if key not in paragraph_values:
                    continue
                first = True
                for run, start, end in spans:
                    if start >= match.end() or end <= match.start():
                        continue
                    left, right = max(0, match.start() - start), min(end, match.end()) - start
                    run.text = run.text[:left] + (str(paragraph_values[key]) if first else '') + run.text[right:]
                    first = False

        # ================= 文档遍历处理 =================
        def walk_paragraphs(container):
            yield from container.paragraphs
            for table in container.tables:
                for row in table.rows:
                    for cell in row.cells:
                        yield from walk_paragraphs(cell)

        all_paragraphs = list(walk_paragraphs(doc))
        for section in doc.sections:
            for container in (section.header, section.footer, section.first_page_header,
                              section.first_page_footer, section.even_page_header, section.even_page_footer):
                all_paragraphs.extend(walk_paragraphs(container))
        unique, seen = [], set()
        for paragraph in all_paragraphs:
            if paragraph._p not in seen:
                unique.append(paragraph)
                seen.add(paragraph._p)
        missing = set()
        for paragraph in unique:
            for match in re.finditer(r'\{\{\s*([^{}]+?)\s*\}\}|\{([^{}]+)\}', paragraph.text):
                key = '{' + (match[1] or match[2]).strip() + '}'
                if _is_packet_field((match[1] or match[2]).strip()):
                    key = '{数据包}'
                if key not in replacements:
                    missing.add(key)
        if missing:
            raise ValueError('模板占位符缺少对应字段：' + ', '.join(sorted(missing)))
        for paragraph in unique:
            process_paragraph(paragraph)

        with tempfile.NamedTemporaryFile(dir=output_dir or '.', suffix='.docx', delete=False) as stream:
            temp_path = stream.name
        try:
            doc.save(temp_path)
            os.replace(temp_path, output_path)
        finally:
            if os.path.exists(temp_path):
                os.remove(temp_path)

        if verbose:
            print(f"[+] 文档已生成：{output_path}")
        return True

    except Exception as e:
        print(f"[-] 处理失败：{str(e)}")
        return False


def read_config(config_path='config.json'):
    """
    读取配置文件，获取 xls_file_path 和 word_template_path
    """
    try:
        with open(config_path, 'r', encoding='utf-8-sig') as f:
            config = json.load(f)
            # 验证必要字段存在
            if not isinstance(config, dict) or not config.get('word_template_path'):
                raise ValueError('配置文件中缺少 word_template_path')
            base_dir = os.path.dirname(os.path.abspath(config_path))
            for key in ('word_template_path', 'xls_file_path', 'output_dir',
                        'internal_template_path', 'src_template_path'):
                if config.get(key):
                    config[key] = os.path.normpath(os.path.join(base_dir, config[key]))
            mapping = config.get('field_mapping', {})
            if not isinstance(mapping, dict) or not all(
                isinstance(k, str) and isinstance(v, str) and k.strip() and v.strip()
                and not any(c in k + v for c in '{}\r\n') for k, v in mapping.items()
            ):
                raise ValueError('field_mapping 必须为字段名到占位符名的 JSON 对象')
            if len(set(mapping.values())) != len(mapping):
                raise ValueError('field_mapping 的目标占位符不能重复')
            required = config.get('required_fields', [])
            if not isinstance(required, list) or not all(isinstance(k, str) for k in required):
                raise ValueError('required_fields 必须为字段名数组')
            excluded = config.get('excluded_sections', ['任务信息', '笔记', '备注'])
            if not isinstance(excluded, list) or not all(isinstance(k, str) for k in excluded):
                raise ValueError('excluded_sections 必须为章节名数组')
            if config.get('report_mode', 'internal') not in ('internal', 'src'):
                raise ValueError('report_mode 必须是 internal 或 src')
            return config
    except FileNotFoundError:
        raise FileNotFoundError(f"配置文件 {config_path} 不存在")
    except json.JSONDecodeError:
        raise ValueError("配置文件格式错误，必须是合法的 JSON")


def _safe_filename(value, fallback='未命名'):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', str(value)).strip(' .')[:70] or fallback


def _dated_output_dir(base_dir):
    day = datetime.now().strftime('%Y-%m-%d')
    base_dir = os.path.abspath(base_dir)
    return base_dir if os.path.basename(base_dir) == day else os.path.join(base_dir, day)


def generate_report(md_file_path, config_path='config.json', output_path=None, heading_level=None,
                    *, mode=None, output_dir=None):
    """内部模式按公司/系统汇总，SRC 模式逐漏洞生成；保留原四个位置参数。"""
    config = read_config(config_path)
    mode = mode or config.get('report_mode', 'internal')
    if mode not in ('internal', 'src'):
        raise ValueError('模式必须是 internal（内部测试）或 src（SRC 众测）')
    md_file_path = os.path.abspath(md_file_path)
    if not os.path.isfile(md_file_path):
        raise FileNotFoundError(f'Markdown 文件不存在：{md_file_path}')
    template_path = config.get(mode + '_template_path') or config['word_template_path']
    if not os.path.isfile(template_path):
        raise FileNotFoundError(f'Word 模板不存在：{template_path}')
    content = read_md_file(md_file_path)
    if content is None:
        raise ValueError('无法读取 Markdown，请检查文件权限及 UTF-8 编码')
    level = heading_level if heading_level is not None else config.get('vulnerability_heading_level', 3)
    document = parse_md_document(content, level, config.get('excluded_sections'))
    findings = document['漏洞列表']
    for finding in findings:
        for key in config.get('required_fields', []):
            if not finding['任务信息'].get(key, '').strip():
                raise ValueError(f'漏洞“{finding["任务信息"]["漏洞名称"]}”缺少必填字段：{key}')
    excel_path = config.get('xls_file_path')
    if excel_path:
        if not os.path.isfile(excel_path):
            raise FileNotFoundError(f'Excel 漏洞库不存在：{excel_path}')
        try:
            dataframe = pd.read_excel(excel_path)
        except Exception as exc:
            raise ValueError(f'读取Excel文件失败：{excel_path}') from exc
        if '漏洞名称' not in dataframe.columns:
            raise ValueError('Excel 漏洞库缺少“漏洞名称”列')
        for finding in findings:
            find_vulnerability_in_excel(finding, excel_path, dataframe=dataframe)

    groups = []
    if mode == 'src':
        groups = [[finding] for finding in findings]
    else:
        by_system = {}
        for finding in findings:
            info = finding['任务信息']
            company = info.get('公司名称') or info.get('公司') or info.get('测试单位') or ''
            key = (company, info['系统名称'])
            by_system.setdefault(key, []).append(finding)
        groups = list(by_system.values())
    if output_path and output_dir:
        raise ValueError('--output 与 --output-dir 不能同时使用')
    if output_path and len(groups) != 1:
        raise ValueError('本次会生成多个报告，请使用 --output-dir 指定输出目录')
    destination_dir = _dated_output_dir(output_dir or config.get('output_dir', 'report'))
    plans = []
    for index, group in enumerate(groups, 1):
        result = combine_findings(group)
        replacements = flatten_dict(result, field_mapping=config.get('field_mapping'))
        info = result['任务信息']
        if output_path:
            target = os.path.abspath(output_path)
        else:
            if mode == 'src':
                name = f'{index:03d}_{_safe_filename(info["漏洞名称"])}.docx'
            else:
                system = _safe_filename(info['系统名称'], '未命名系统')
                name = f'{index:03d}_{system}_内部测试报告.docx'
            target = os.path.join(destination_dir, name)
        if os.path.splitext(target)[1].lower() != '.docx':
            raise ValueError('输出文件扩展名必须为 .docx')
        if any(os.path.realpath(target) == os.path.realpath(path)
               for path in (md_file_path, config_path, template_path, excel_path) if path):
            raise ValueError('输出路径不能覆盖输入文件')
        if os.path.isdir(target):
            raise ValueError(f'输出路径是目录：{target}')
        plans.append({'target': target, 'replacements': replacements, 'group': group})

    # 全部渲染成功后才发布；后一个漏洞缺图时，不留下前面半批结果。
    staging_parent = os.path.dirname(plans[0]['target'])
    os.makedirs(staging_parent, exist_ok=True)
    reports = []
    with tempfile.TemporaryDirectory(prefix='.src-reporter-', dir=staging_parent) as staging:
        for index, plan in enumerate(plans, 1):
            staged_path = os.path.join(staging, f'{index}.docx')
            title = f'{len(plan["group"])}项安全问题' if mode == 'internal' and len(plan['group']) > 1 else None
            if not replace_in_word_template(template_path, staged_path, plan['replacements'],
                                            md_base_dir=os.path.dirname(md_file_path),
                                            title_summary=title, structured_data=len(plan['group']) > 1,
                                            verbose=False):
                raise RuntimeError('Word 报告生成失败，请查看上面的具体错误；本次未发布报告')
            plan['staged'] = staged_path
        for plan in plans:
            os.makedirs(os.path.dirname(plan['target']), exist_ok=True)
            try:
                os.replace(plan['staged'], plan['target'])
            except PermissionError as exc:
                raise PermissionError(f'无法写入报告：{plan["target"]}。请关闭占用文件的 Word/WPS，'
                                      '或检查目录权限、改用其他输出路径。') from exc
            reports.append({'output_path': plan['target'],
                            'system': plan['group'][0]['任务信息']['系统名称'],
                            'vulnerability_count': len(plan['group']),
                            'vulnerabilities': [f['任务信息']['漏洞名称'] for f in plan['group']]})
    result = {'ok': True, 'mode': mode, 'report_count': len(reports),
              'vulnerability_count': len(findings), 'reports': reports}
    if len(reports) == 1:
        result['output_path'] = reports[0]['output_path']
    return result


def main():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8')
    # 解析命令行参数
    parser = argparse.ArgumentParser(description='生成漏洞报告文档')
    parser.add_argument('md_file_path', help='Markdown 文件路径（如：漏洞描述.md）')
    parser.add_argument('--config', default='config.json', help='JSON 配置路径，默认 config.json')
    parser.add_argument('--output', help='精确指定一个 DOCX 路径（不再追加日期目录）')
    parser.add_argument('--heading-level', type=int, choices=range(1, 7), help='漏洞标题级别，默认 3')
    parser.add_argument('--mode', choices=('internal', 'src'), help='internal 按系统汇总；src 按漏洞拆分')
    parser.add_argument('--output-dir', help='输出根目录，自动在其下创建当天日期文件夹')
    args = parser.parse_args()

    try:

        result = generate_report(args.md_file_path, args.config, args.output, args.heading_level,
                                 mode=args.mode, output_dir=args.output_dir)
        print(f'报告生成成功：{result["report_count"]} 份报告，{result["vulnerability_count"]} 个漏洞')
        for report in result['reports']:
            print(f'  {report["output_path"]}')


    except Exception as e:
        print(f"错误发生: {str(e)}")
        exit(1)


if __name__ == "__main__":
    main()
