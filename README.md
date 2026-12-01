# 工程预/结算评审报告编制 Skill（多人协作仓库）

本仓库沉淀了**工程预算/结算评审报告**的标准化编制流程、边界口径、二类费规则参考与自检脚本，基于 [Antigravity Workspace Skills](.agents/skills/audit-report/SKILL.md) 规范构建。

团队成员只需克隆本仓库并用 Antigravity 打开，即可直接启用 `audit-report` Skill，按统一口径生成与复核 Word 评审报告，并可通过 Pull Request 共同迭代规则与二类费计费模板。

---

## 目录结构

```text
audit-report-skill/
├── .agents/skills/audit-report/
│   ├── SKILL.md                             # Skill 主指令文件（核心工作流）
│   ├── scripts/
│   │   └── audit_report_tool.py             # 模板解析、明细三分类与终稿自检脚本（纯标准库）
│   ├── references/
│   │   ├── rules_and_edge_cases.md          # 三类互斥明细、多级子目、尾差与清色规则
│   │   └── second_class_fees_guide.md       # 工程建设其他费（二类费）计费文件对照表
│   └── resources/
│       └── 评审报告编制补充信息填写模板.docx  # 每次编制报告前可选填写的补充信息表
├── .github/
│   ├── ISSUE_TEMPLATE/
│   │   └── rule_update.md                   # 规则/二类费公式补充 Issue 模板
│   └── PULL_REQUEST_TEMPLATE.md             # 协作提交 PR 检查清单
├── .gitignore                               # 屏蔽业务项目 Excel/Word，防止敏感数据误传
├── CONTRIBUTING.md                          # 团队协作修改规范
└── README.md
```

---

## 快速使用（团队成员）

1. **克隆仓库**
   ```bash
   git clone <你的GitHub仓库URL>
   ```
2. **在 Antigravity 中启用**
   - 直接打开本仓库作为工作区，Antigravity 会自动识别 `.agents/skills/audit-report/SKILL.md`。
   - 若需要在其他业务目录（如日常 `写报告/` 目录）跨文件夹调用，可在业务目录的 `.agents/skills.json` 中添加相对路径：
     ```json
     {
       "entries": [
         { "path": "audit-report-skill/.agents/skills" }
       ]
     }
     ```
3. **开始编制报告**
   - 将 **Word 报告底稿模板**、**Excel 对比表**（及可选填好的 `resources/评审报告编制补充信息填写模板.docx`）发给助手，说明本次出具对象即可。

---

## 安全提醒

- 本仓库 `.gitignore` 默认忽略工作区中的业务 `*.xlsx`、`*.xls`、`*.docx` 文件（仅保留 `resources/评审报告编制补充信息填写模板.docx`）。
- **切勿将真实项目的工程结算表、合同或含敏感金额的正式报告上传至公共仓库！**
