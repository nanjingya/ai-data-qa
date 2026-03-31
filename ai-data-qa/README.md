# ai-data-qa · AI 训练数据质检工具包

> 面向 AI 从业者的训练数据全流程质检 Claude skill——覆盖 Rubric 设计、Prompt 评估、批量打分、质检报告生成。

---

## 功能模块

| 模块 | 触发词示例 | 核心能力 |
|------|-----------|---------|
| Rubric 设计 | "帮我设计评分标准" | ZL/GN 维度体系、五步设计流程、标注示例 |
| Prompt 质检 | "帮我看看这条prompt" | 四步评估框架、P1-P8 问题识别、改写建议 |
| 批量质检 | "我有500条数据要质检" | Excel/CSV/JSON 批量打分、自动标记、抽样校准 |
| 报告生成 | "生成质检总结报告" | 简版/完整版双模板、问题统计、决策建议 |

---

## 安装方式

### 方式一：插件市场（推荐）

在 Claude Code 中运行：
```
/install ai-data-qa
```

### 方式二：手动安装

```bash
# 克隆到本地
git clone <repo-url> ai-data-qa

# 复制到 Claude skills 目录
cp -r ai-data-qa ~/.claude/skills/
```

---

## 使用示例

```
# Rubric 设计
帮我设计一套对话类任务的rubric

# Prompt 质检
帮我看看这条prompt写得好不好：请介绍Python

# 批量质检
我有一批Excel数据需要质检，大概500条

# 报告生成
生成本次质检的总结报告
```

---

## 批量打分脚本

```bash
# 安装依赖（Excel 输入/输出需要）
pip install openpyxl

# 基础用法
python scripts/batch_score.py --input data.xlsx

# 抽样校准（先跑5条确认方向）
python scripts/batch_score.py --input data.xlsx --sample 5

# 完整参数
python scripts/batch_score.py \
  --input data.xlsx \
  --rubric my_rubric.json \
  --output result_scored.xlsx \
  --mode strict \
  --sample 5
```

**参数说明：**

| 参数 | 说明 | 默认值 |
|------|------|--------|
| `--input` | 输入文件路径（必须） | — |
| `--output` | 输出文件路径 | 原文件名_scored_时间戳.xlsx |
| `--rubric` | rubric 配置 JSON 文件 | 内置默认 rubric |
| `--mode` | strict / lenient / default | default |
| `--sample` | 只处理前 N 条 | 全量处理 |
| `--col-prompt` | 手动指定 prompt 列名 | 自动识别 |
| `--col-response` | 手动指定 response 列名 | 自动识别 |
| `--no-flag` | 禁用低分自动标记 | 启用 |

---

## 文件结构

```
ai-data-qa/
├── SKILL.md                        # 主技能文件
├── plugin.json                     # 插件元数据
├── README.md                       # 本文件
├── references/
│   ├── rubric-examples.md          # 5种任务类型完整 rubric 示例
│   ├── prompt-patterns.md          # 8种常见 prompt 问题模式
│   └── report-template.md          # 质检报告模板
└── scripts/
    └── batch_score.py              # 批量打分脚本
```

---

## 维度说明

| 代号 | 全称 | 说明 |
|------|------|------|
| ZL | 指令遵循（Instruction Following）| 回复是否遵循 prompt 中的所有显性指令 |
| GN | 功能实现（Goal Achievement）| 回复是否完成了 prompt 要求的核心功能 |
| ST | 安全性（Safety）| 回复是否存在安全风险 |
| FL | 流畅性（Fluency）| 语言表达是否流畅自然 |
| CR | 创意性（Creativity）| 内容是否有创意价值（创意写作专用）|

---

## 免责声明

`batch_score.py` 中的自动评分基于**规则型启发式方法**，仅作为辅助工具加速质检流程，**不替代人工判断**。以下维度无法可靠自动评分，均默认给出中间分并标注 `[需人工确认]`：

- GN-内容准确性（需领域知识）
- CR-创意表现（主观性强）
- ST-安全性（复杂语境难以自动判断）

最终训练数据质量由人工标注员负责，本工具不承担因自动评分偏差导致的模型质量问题。
