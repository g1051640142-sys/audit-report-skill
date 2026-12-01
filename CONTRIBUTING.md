# 团队协作修改指南（Contributing）

欢迎团队成员共同完善本 Skill。为保证评审口径统一与数据安全，请遵循以下协作规范：

## 1. 什么文件可以提交，什么绝对不能提交

- **可以修改并提交**：
  - `.agents/skills/audit-report/SKILL.md`：主流程与步骤调整
  - `.agents/skills/audit-report/references/rules_and_edge_cases.md`：审核明细话术、多级子目、特殊情况口径
  - `.agents/skills/audit-report/references/second_class_fees_guide.md`：二类费计费文件文号、费率区间与计算式模板
  - `.agents/skills/audit-report/scripts/audit_report_tool.py`：解析与校验脚本
  - `.agents/skills/audit-report/resources/评审报告编制补充信息填写模板.docx`：空白信息填写模板
- **严禁提交**：
  - 任何真实项目的 `*.xlsx`、`*.docx`、`*.pdf` 文件（含项目金额、单位名称、合同及批复数据）。

## 2. 推荐协作流程（Branch + PR）

1. 从 `main` 拉取最新代码并新建分支：
   ```bash
   git checkout main
   git pull origin main
   git checkout -b feat/update-fee-rules
   ```
2. 修改对应文档或脚本，并在本地用脱敏测试数据运行校验脚本确认无报错：
   ```bash
   python .agents/skills/audit-report/scripts/audit_report_tool.py --help
   ```
3. 提交并推送分支后，在 GitHub 发起 Pull Request，至少请 1 位项目审核人复核口径后合并到 `main`。

## 3. 编写规则变更要求

- 新增或调整二类费公式时，务必注明**文件全称、文号、适用基数及下浮约定**。
- 修改 `SKILL.md` 时保持精简，大段示例或公式对照表放入 `references/` 目录并通过相对路径链接。
