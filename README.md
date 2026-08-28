# My Skills

个人 Claude Code Skills 集合仓库，存放自己创建的技能，可分享给同事安装使用。

## 技能列表

### weekly-report-analyzer（周报分析）

分析项目周报表格的填写质量并打分（满分 100 分）。读取周报 xlsx 表格，按评分规则逐列检查（卡点是否精炼、下周计划是否有目标/操作人/时间、本周成果是否量化等），输出格式精美的 Word 分析报告，逐项目指出问题并给出可直接照抄的具体修改建议。

**触发词**：「周报分析」「检查周报」「周报打分」「周报质量」等。

**特点**：

- 评分规则独立维护在 `references/scoring-rules.md`，可按需增删检查项、调整权重
- 纯 Python 标准库实现，无需安装任何第三方依赖（Python 3 即可）
- 本地解析 xlsx、本地生成 Word，数据不出本机

## 安装

将某个技能文件夹复制到以下任一位置：

| 位置 | 生效范围 |
|------|---------|
| `~/.claude/skills/` | 所有项目生效 |
| `<项目>/.claude/skills/` | 仅该项目生效 |

例如安装「周报分析」技能：

```bash
# 用户级安装（所有项目可用）
cp -r weekly-report-analyzer ~/.claude/skills/

# 或项目级安装
cp -r weekly-report-analyzer <你的项目>/.claude/skills/
```

重启 Claude Code 后，输入「周报分析」即可触发。

## 目录结构

```
myskills/
├── weekly-report-analyzer/        # 周报分析技能
│   ├── SKILL.md                   # 技能主文件（流程 + 触发词）
│   ├── references/
│   │   └── scoring-rules.md       # 评分规则库（可迭代）
│   └── scripts/
│       ├── parse_xlsx.py          # xlsx 本地解析
│       └── build_report.py        # Word 报告生成
└── (未来更多技能)
```
