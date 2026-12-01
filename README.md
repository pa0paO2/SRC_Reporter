# SRC Reporter

基于 Markdown 和 Word 模板生成授权安全测试报告。继续维护原 `MDreporter.py`，
支持图文复现、动态信息表、HTTP 数据包及可选 Excel 漏洞库。

A Markdown-to-Word report generator for authorized security assessments, with embedded
screenshots, configurable metadata and optional Excel enrichment.

仅限已获授权的测试使用。仓库示例全部虚构，请勿提交真实资产、客户报告、凭证或漏洞截图。

## 功能

- `internal`：同一公司/系统的漏洞汇总成一份报告，漏洞之间编号并分隔。
- `src`：一份 Markdown 中的漏洞分别生成独立 Word 报告。
- 信息表字段自动对应 `{字段}` / `{{字段}}`，字段名不同时可使用 JSON 别名映射。
- 分别提取复现步骤、HTTP 数据包、威胁描述、修复建议，避免内容进入错误章节。
- 本地截图直接嵌入 DOCX，支持相对/绝对路径、中文、空格及 URL 编码路径。
- HTTP 报文等宽展示，保留换行、空格和特殊字符，长报文允许表格撑高、跨页。
- 自动创建当天日期输出目录，Excel 逐漏洞补充 Markdown 未填写的说明和建议。

内部漏洞统计和汇总展示仍待优化，代码中已保留 `//TODO` 标记。
GUI 和 MCP Server 为后续计划，本版提供本地 CLI 与可复用函数。

## 安装

Python 3.9+，无需安装 Word 即可生成 DOCX。CI 配置检查 Windows / Ubuntu 的 Python 3.9、3.11、3.12。

```sh
git clone https://github.com/pa0paO2/SRC_Reporter.git
cd SRC_Reporter
python -m venv .venv
```

Windows PowerShell：

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe MDreporter.py examples/report.md --mode src
```

Linux / macOS：

```sh
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python MDreporter.py examples/report.md --mode src
```

后续命令假设使用已安装依赖的 Python 环境。

## 快速开始

默认配置已引用现有 `template/SRC模板.docx`，无需 Excel 即可运行：

```sh
# 内部测试：按公司/系统汇总，默认模式
python MDreporter.py examples/report.md --mode internal

# SRC 众测：按漏洞拆分
python MDreporter.py examples/report.md --mode src
```

输出目录形如 `report/YYYY-MM-DD/`，日期按运行电脑的当天日期生成。
目录不存在时创建，存在时复用；同名输出保留原脚本的覆盖行为。

```sh
# 指定根目录，仍会追加当天日期
python MDreporter.py examples/report.md --mode src --output-dir report/src

# 本次恰好一份报告时，可精确指定文件路径，不再追加日期
python MDreporter.py examples/report.md --mode internal --output output/demo.docx
```

多份报告使用 `--output-dir`；`--output` 与 `--output-dir` 不能同时使用。
失败退出码为 1，命令行参数错误为 2；成功为 0。

## 编写 Markdown

```markdown
### 任务信息

| 字段 | 值 |
| --- | --- |
| 公司名称 | 星屿演示实验室（虚构） |
| 系统名称 | 纸飞机演示系统（虚构） |
| 日期 | 2026-01-15 |
| 测试人 | 演示测试员（虚构） |

### 演示问题（虚构）

| 字段 | 值 |
| --- | --- |
| 危害级别 | 中危 |
| 漏洞URL | https://demo.invalid/example |
| HTTP数据包 | GET /demo HTTP/1.1<br>Host: demo.invalid<br>X-Demo: synthetic |

#### 复现流程

1. 打开隔离的演示页面。

![步骤截图](images/demo.png)

#### 修改方案

补充演示状态检查。
```

- 默认三级标题为漏洞名，可用 `--heading-level 2` 等调整；子节标题应更深一级。
- 首个漏洞前的信息表为共享信息；漏洞标题后的信息表可覆盖该漏洞的系统、等级、URL 等。
- 可用 `## 系统：演示系统甲` / `## 系统：演示系统乙` 组织多个系统。
- 同名字段自动填入模板；未使用的字段忽略。必填校验可在配置中指定。
- 兼容旧表格首行直接写 `| 公司名称 | 值 |`；当前使用两列表格。
- 默认排除“笔记”“备注”“测试总结”等非漏洞章节，代码块内的标题不参与分节。

复现流程等标题仅用于识别内容，不重复写入模板的复现单元格。
“修改方案 / 修复建议 / 解决方案”均填入模板 `{解决方案}`。
完整示例见 [examples/report.md](examples/report.md)。

## Word 模板与图片

默认使用原版式 `template/SRC模板.docx`，备用 `template/模板1.docx` 可按字段映射适配。
普通占位符可在段落、表格、嵌套表格及页眉页脚中，支持跨格式块。
`{复现过程}`、`{数据包}`、`{解决方案}` 等正文标记应独占段落或单元格段落。
只有纯示例文字的地方不会自动替换，需要明确写入占位符。

图片路径相对 Markdown 文件所在目录解析，最终嵌入 DOCX；缺图或损坏会报错。
不自动下载网络图片。图片保留原脚本的 5.5 英寸宽度，特殊版式可后续单独适配。

截图占位：后续添加仅使用虚构数据生成的报告截图；当前可直接运行示例查看 Word。

## HTTP 数据包

信息表使用 `HTTP数据包`、`HTTP 数据包` 或 `数据包` 等字段。
`<br>` 表示换行，`<br><br>` 表示空行，竖线需写成 `\|`。
报文会填入 `{数据包}`，也支持 `{HTTP数据包}` / `{{HTTP数据包}}`。

长报文建议直接放代码块：

````markdown
#### HTTP数据包

```http
POST /demo HTTP/1.1
Host: demo.invalid
Content-Type: application/json

{"demo":true}
```
````

同一漏洞不要在信息表和数据包子节重复填写。
URL 的 `%20`、JSON 的字面 `\n` 和反斜杠不会被擅自解码。

## 配置和可选 Excel

根目录 `config.json` 控制默认模板、模式、标题级别及输出根目录。
`--config` 可指定其他 JSON，配置中的相对路径以配置文件目录为基准。

有本地漏洞库或别名需求时，可创建已忽略的 `config.local.json`：

```json
{
  "word_template_path": "template/SRC模板.docx",
  "xls_file_path": "private/knowledge.xlsx",
  "report_mode": "src",
  "vulnerability_heading_level": 3,
  "field_mapping": {"测试单位": "公司名称"},
  "required_fields": ["测试单位"],
  "output_dir": "report"
}
```

```sh
python MDreporter.py private/report.md --config config.local.json --mode src
```

上例需要对应的本地 Markdown 和 Excel 文件；Excel 至少包含“漏洞名称”列，
可包含“威胁描述”“解决方案”。按漏洞标题精确匹配，Markdown 已填写的内容优先。
未配置 Excel 时也可运行；仓库不携带实际业务漏洞库。
`internal_template_path` / `src_template_path` 可分别指定两种模式的已有 Word 模板。

## 测试与项目结构

```sh
python -m pip install -r requirements-dev.txt
python -m ruff check --no-cache --select F MDreporter.py tests
python -m unittest discover -s tests -v
```

```text
SRC_Reporter/
├── MDreporter.py
├── config.json
├── requirements.txt
├── requirements-dev.txt
├── README.md / LICENSE / CONTRIBUTING.md / CHANGELOG.md
├── template/                 原 Word 模板
├── examples/                 虚构 MD、配置及图片
├── tests/                    解析、图片、模式、HTTP 和日期回归测试
├── docs/UPGRADE.md            兼容说明及库接口
├── docs/RELEASING.md          更新原仓库与发布步骤
└── .github/workflows/         CI 与 tag Release
```

[升级说明](docs/UPGRADE.md) · [发布指南](docs/RELEASING.md) · [贡献指南](CONTRIBUTING.md)

后续计划：优化内部统计 TODO、增强排版与模板检查，再接入 MCP 和 GUI。
当前为轻量 Markdown 排版，不提供完整 CommonMark、正文富文本表格或自动结论生成。

## License

[MIT](LICENSE)，保留原项目作者署名。
