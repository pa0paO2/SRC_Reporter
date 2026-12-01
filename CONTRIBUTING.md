# 贡献指南

本项目继续维护原 `MDreporter.py`，保持 Markdown、Word 模板和可选 Excel 漏洞库流程兼容。
新增功能或问题修复请说明输入场景、预期行为和验证方式。

```sh
python -m pip install -r requirements-dev.txt
python -m ruff check --select F MDreporter.py tests
python -m unittest discover -s tests -v
```

使用虚构数据提供最小复现；不要在 Issue、PR、测试或示例中添加客户资产、真实请求、凭证和截图。
内部统计的优化已留 TODO，后续修改应独立提交，避免与其他功能混在一起。
改变 CLI 参数或库返回结构时请更新 README、升级说明和相关回归测试。

提交前检查暂存差异，确认只包含需要公开的文件；贡献沿用项目 MIT 许可证。
