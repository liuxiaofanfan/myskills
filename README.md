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

### 方式一：npx skills add（推荐）

使用 Skills CLI 一键安装（需已安装 Node.js）：

```bash
# 用户级安装（所有项目可用）
npx skills add liuxiaofanfan/myskills --skill weekly-report-analyzer -g -y
```

> `-g` 表示全局（用户级）安装，`-y` 跳过确认提示。

### 方式二：手动安装（git clone / 下载 zip）

**1. 获取技能**

```bash
git clone https://github.com/liuxiaofanfan/myskills.git
cd myskills
```

或：仓库页面点击「Code → Download ZIP」下载后解压。

**2. 复制到 skills 目录**

将技能文件夹复制到以下任一位置：

| 位置 | 生效范围 |
|------|---------|
| `~/.claude/skills/` | 所有项目生效 |
| `<项目>/.claude/skills/` | 仅该项目生效 |

```bash
# 用户级安装（所有项目可用）
cp -r skills/weekly-report-analyzer ~/.claude/skills/

# 或项目级安装
cp -r skills/weekly-report-analyzer <你的项目>/.claude/skills/
```

> 注意：技能必须连同内部的 `references/`、`scripts/` 一起整体复制，不能只复制 SKILL.md 单个文件。

**3. 重启生效**

重启 Claude Code，输入「周报分析」即可触发。

### 更新技能

```bash
# 方式一：npx skills update
npx skills update

# 方式二：手动拉取后重新覆盖
cd myskills && git pull
cp -r skills/weekly-report-analyzer ~/.claude/skills/
```

## 目录结构

```
myskills/
├── skills/
│   └── weekly-report-analyzer/     # 周报分析技能
│       ├── SKILL.md                # 技能主文件（流程 + 触发词）
│       ├── references/
│       │   └── scoring-rules.md    # 评分规则库（可迭代）
│       └── scripts/
│           ├── parse_xlsx.py       # xlsx 本地解析
│           └── build_report.py     # Word 报告生成
├── LICENSE                         # MIT 协议
└── README.md
```

> 目录结构遵循 skills.sh 生态规范（`skills/<技能名>/SKILL.md`），后续新增技能只需在 `skills/` 下新建子目录。
