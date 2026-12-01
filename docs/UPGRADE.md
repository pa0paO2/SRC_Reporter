# 原脚本增量升级

本次修改直接基于原 `MDreporter.py`，保留 `read_md_file`、`parse_md_string`、
`find_vulnerability_in_excel`、`flatten_dict`、`replace_in_word_template`、`read_config`、`main`。
Excel 仍用 pandas/openpyxl，Word 及图片仍用 python-docx，无新增运行依赖。
原源码及本地业务资料已在项目外备份；发布版本以原仓库 Git 历史对比，不携带本地备份目录。

## 原用法继续使用

```sh
python MDreporter.py 测试报告.md
```

默认仍读 `config.json`，保留原 `xls_file_path`、`word_template_path`。
现在 Excel 路径可以省略；如果配置了，文件不存在或无法读取会报错。
配置中的相对模板/Excel/输出目录路径相对于配置文件；原来放在项目根的配置无需迁移。

## 动态信息表

```markdown
### 任务信息

| 字段 | 值 |
| --- | --- |
| 公司 | 星屿实验室（虚构） |
| 日期 | 2026-01-15 |
| 测试人 | 演示员（虚构） |
| 自定义编号 | DEMO-007 |

### 演示问题（虚构）

#### 复现流程

1. 打开演示页面。

![步骤截图](images/demo.png)
```

Word 中写 `{公司}` 或 `{{公司}}` 均可。同名自动替换，新增字段无需改代码或配置。
未在模板出现的字段忽略；模板有占位符而没有源数据会报错。
兼容旧信息表第一行直接写 `| 公司名称 | 单位值 |`，不会把第一行的数据丢掉。
本增量版使用两列信息表；横向多列信息表暂不支持。

## 可选配置

```json
{
  "word_template_path": "template/SRC模板.docx",
  "xls_file_path": "private/knowledge.xlsx",
  "vulnerability_heading_level": 3,
  "report_mode": "internal",
  "field_mapping": {"测试单位": "公司"},
  "required_fields": ["测试单位", "测试人"],
  "excluded_sections": ["任务信息", "笔记", "备注"],
  "output_dir": "report"
}
```

只有字段名不同时才需要 `field_mapping`，仍放在原 JSON 配置中，不引入 YAML。
`required_fields` 可省略；旧的“测试日期”为空时，继续按原规则补当前日期。
`漏洞详情`、`复现过程`、`威胁描述`、`解决方案` 是正文保留字段名；`数据包` 现可用于信息表录入 HTTP 报文。

## 日期输出目录

未指定精确文件名时，在输出根目录下自动创建当天的 `YYYY-MM-DD` 子目录，存在则复用。
日期按运行电脑的本地日期生成，不使用 Markdown 中的测试日期（旧报告也按生成当天归档）。

```text
report/
└── 2026-12-01/
    ├── 001_演示系统_内部测试报告.docx
    ├── 001_演示问题一.docx
    └── 002_演示问题二.docx
```

`--output-dir` 和配置 `output_dir` 指定的是根目录，同样追加当天日期。
若指定的目录名称已经是当天日期，不重复嵌套。`--output` 是精确文件路径，继续原样使用。

## 信息表中的 HTTP 数据包

```markdown
### 演示问题（虚构）

| 字段 | 值 |
| --- | --- |
| 危害级别 | 中危 |
| HTTP数据包 | POST /demo HTTP/1.1<br>Host: demo.invalid<br>Content-Type: application/json<br><br>{"demo":true} |

#### 复现流程

1. 记录观察结果和截图。
```

`HTTP数据包`、`HTTP 数据包`、`数据包`、`请求数据包` 等名称均可，自动写入现有模板的 `{数据包}`。
模板也可写 `{HTTP数据包}` 或 `{{HTTP数据包}}`，占位符独占一个段落或单元格段落。
表格中 `<br>` / `<br/>` / `<br />` 表示换行，`<br><br>` 表示空行；字面竖线需写 `\|`。
不会解码 HTTP 内容中的 `%20`、JSON 的 `\n` 或 Windows 反斜杠，避免改变报文本身。

Word 中使用 9pt Consolas 等宽字体，保留缩进、空行及 `<>&` 等字符；长报文允许表格行撑高和跨页。
仅调整生成文件中的数据包区域，不修改你的源 Word 模板。
两种模式都支持：内部模式按漏洞编号分隔报文，SRC 模式只放当前漏洞的报文。

长报文建议写成独立章节，直接粘贴即可，不必手动转换换行：

````markdown
#### HTTP数据包

```http
POST /demo HTTP/1.1
Host: demo.invalid
Content-Type: application/json

{"demo":true}
```
````

同一漏洞的信息表和独立数据包章节只选一种，重复填写会报错。
局部数据包优先于共享信息表的数据包；只有未显式填写数据包时，才沿用旧规则从复现正文
提取首个代码块。显式填写数据包后，复现流程中的其他代码仍留在复现位置。

## 正文、图片和 Excel

- 原 `{数据包}`、`{复现过程}`、`{资产证明}` 继续支持，兼容双花括号。
- 新增 `{{漏洞详情}}`：独占一个段落，插入含漏洞标题、子标题、代码及截图的完整内容。
  普通单元格中的独立段落也可用，段落样式由当前 Word 模板提供。
- 图片沿用 `add_picture()` 嵌入，保留原有绝对路径，新增以 MD 所在目录解析的相对路径；
  支持中文、空格和 URL 编码，缺失或损坏直接失败，不再把缺图当成功。
- 可用 `--heading-level 2` 或配置项改变漏洞标题级别；代码块内的假标题不参与分节。
- `#### 复现流程` / `复现过程` / `复现步骤` 的标题只作为字段边界，不重复写入模板正文。
- `#### 修复建议` / `修改方案` / `解决方案` / `整改方案` 等内容填入 `{解决方案}`。
  `#### 威胁描述` / `漏洞描述` / `漏洞影响` 填入 `{威胁描述}`；请求数据包也独立提取。
  子节必须比漏洞标题更深，代码块里的同名标题按代码保留。
- Excel 现在逐漏洞查询，一次生成只读取一次库；Markdown 中已填写的说明/建议优先，库只补缺。
- 两种模式都导出所有漏洞；全局“漏洞名称”不再限制生成数量。单独调用旧 `parse_md_string()`
  仍保留按该字段选中漏洞的兼容行为。默认排除“笔记/备注/测试总结”等非漏洞章节。
- 本版是轻量 Markdown 排版：标题、逐行文字、代码与图片；不提供完整 CommonMark、
  自动漏洞汇总表、富文本表格或自动结论。列表保留输入中的序号和文字。
- 普通字段支持段落、表格、嵌套表格及页眉页脚，兼容跨 run 占位符并保留周围格式。
- 保留原有同名输出覆盖行为；写入先经过同目录临时文件，失败时不留下半成品。

## 两种模式

### 内部测试：按系统汇总

```sh
python MDreporter.py examples/report.md --config examples/config.json --mode internal --output-dir report/internal
```

按“公司 + 系统名称”分组，每组一份报告。现有模板的漏洞名称区域显示编号清单，危害级别区域
显示等级数量；复现、数据包、威胁描述和修复建议分别按漏洞编号并用分隔线区分。
报告标题使用“存在 N 项安全问题”，避免把所有漏洞名称挤在封面。
`{漏洞数量}` 可选，现有模板无需增加它也可使用统计信息。

共享信息表提供默认系统；在漏洞标题后、复现正文前增加信息表可以覆盖系统/级别/URL：

```markdown
### 演示问题（虚构）

| 字段 | 值 |
| --- | --- |
| 系统名称 | 演示系统乙（虚构） |
| 危害级别 | 中危 |
| 漏洞URL | https://demo.invalid/scene-two |

#### 复现流程

1. 记录步骤和截图。

#### 修改方案

填写此漏洞的建议。
```

也可以使用更高层的明确系统标题，例如默认漏洞级别为 3 时：

```markdown
## 系统：演示系统甲（虚构）
### 演示问题一
#### 复现流程
步骤一。
## 系统：演示系统乙（虚构）
### 演示问题二
#### 复现流程
步骤二。
```

单个漏洞的信息表优先于系统父标题，系统父标题优先于共享表。
报告封面其他公共字段以该组首个漏洞为准；需独立封面的不同系统请明确填写系统名称。

### SRC 众测：逐漏洞拆分

```sh
python MDreporter.py examples/report.md --config examples/config.json --mode src --output-dir report/src
```

每个漏洞一份 DOCX，按输入顺序生成 `001_漏洞名.docx`、`002_漏洞名.docx` 等。
相同漏洞名称仍使用不同序号，避免相互覆盖；只带入各自的内容和截图。
公共信息继承自共享表，漏洞局部信息表优先；报告总结不会混入各个 SRC 漏洞正文。

`report_mode` 可放原 JSON 配置，默认 `internal`，命令行 `--mode` 优先。
可选 `internal_template_path`、`src_template_path` 为两种模式指定不同的已有 Word 模板；
未设置时都沿用原 `word_template_path`。
`--output` 只用于本次恰好一份报告时；多报告使用 `--output-dir`，两参数不能同时使用。
整批先完成解析/图片校验及临时渲染，再发布文件，避免后一个漏洞缺图时留下前半批。
最终多个文件的发布不是文件系统事务；发布期间遇到文件占用等问题时，已发布文件可能存在。

## 完整虚构示例

```sh
python MDreporter.py examples/report.md --config examples/config.json
python -m unittest discover -s tests -v
```

示例配置直接引用现有 `template/SRC模板.docx`，不创建或修改你的 Word 模板。
未配置 Excel 时，威胁描述和解决方案保留空值；配置 Excel 后仍按原流程补充。
“日期”未填写时使用“测试日期”，以兼容现有模板。可用原 Python 3.9 环境运行，
依赖安装仍按根目录 `requirements.txt`。

新增 `generate_report(md_file_path, config_path='config.json', output_path=None, heading_level=None,
*, mode=None, output_dir=None)` 供库调用，失败抛异常。成功结果包含 `mode`、`report_count`、
`vulnerability_count` 和 `reports` 数组（每份报告含输出路径、系统、漏洞数量、漏洞名称列表）。
恰好一份时继续返回顶层 `output_path`，兼容旧调用方；多份时遍历 `reports`。
原流程仍会打印进度，未来 MCP stdio 适配器需将这些日志
转至 stderr，避免污染协议输出。当前尚未实现 MCP Server。
