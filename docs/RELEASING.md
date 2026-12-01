# 更新原 GitHub 仓库

远程仓库为 `https://github.com/pa0paO2/SRC_Reporter.git`，默认分支 `master`。
本地更新分支 `update/report-modes` 基于原仓库历史创建；保持原项目，不另起无关提交历史。

## 验证与提交

```sh
python -m pip install -r requirements-dev.txt
python -m ruff check --no-cache --select F MDreporter.py tests
python -m unittest discover -s tests -v
git status --short
git diff --cached --stat
git diff --cached
git add -A
git commit -m "feat: add report modes, Markdown metadata and HTTP packet rendering"
git push -u origin update/report-modes
gh pr create --base master --head update/report-modes --fill
```

提交前查看差异，确认不包含本地业务数据。原始业务样本和本地资料已移至项目外备份；
`report/`、`output/`、`private/`、本地配置及 Excel 文件均由忽略规则保护。

## 合并后发布

待 PR 检查通过并合并后，更新 CHANGELOG，再选择实际版本号创建 tag。下面仅为版本示例：

```sh
git switch master
git pull --ff-only origin master
git tag -a v0.2.0 -m "SRC Reporter v0.2.0"
git push origin v0.2.0
gh run list --workflow release.yml --limit 5
gh release view v0.2.0
```

tag 会触发测试与 Release 工作流，发布跟踪源码 ZIP，不上传本地生成报告。
ZIP 是 Python 源码项目，使用者仍需安装依赖，不是独立桌面程序。
建议保护 `master`：通过 PR 合并、要求 CI、禁止 force push 和删除；单人维护可按实际情况设置审核人数。

本次准备不包含远程推送、PR 创建或 tag 发布；这些命令供审阅后执行。
