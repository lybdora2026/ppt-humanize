# ppt-humanize

通用的 PowerPoint (`.pptx`) 去 AI 味审查与精炼 Agent Skill，适用于学术答辩、数学建模、课程汇报、技术评审与商务汇报。

它将去 AI 味拆解为**事实保真、语言克制、版式合理、审查可验证**四个维度，既可作为独立的 PPT 质量审查工具使用，也可与其他 PPT 生成类 Skill 协同工作。

## 核心能力

- **Rule 0 事实保真**：严禁编造数字、实验设置、基线或偷换指标；修改后可通过脚本逐页核对数值、正负号、单位、出现次数、指标归属、表格单元格及原生图表系列数据。
- **语境豁免与分级审查**：按 `ERROR / WARNING / INFO` 分级定位到具体文本框、表格单元格或原生图表；内置领域豁免（如 `闭环控制`、`n!`、`n → ∞`、访谈原话问句、基准表 `✓/✗`、带连接线的流程图）。
- **几何版式分析**：区分显式填色、主题继承样式与无填充形状，支持组合图形仿射坐标换算，检测真实卡片嵌套、KPI 数字卡片行、底部重复总结横条与跨页版式单调。
- **场景化配置（`--profile`）**：内置 `academic`（默认）、`modeling`、`business`、`teaching` 四套配置，统一维护于 `config/rules.json`。
- **原文件保护与四种任务模式**：支持 `audit-only`、`refine`、`verify`、`assist`，默认另存优化版本，不覆盖源文件。

## 目录结构

```text
ppt-humanize/
├── SKILL.md                          # Skill 入口规范与工作流
├── config/
│   └── rules.json                    # 统一词库、机械句式、豁免正则与场景配置
├── references/
│   ├── factual-integrity.md          # Rule 0 事实保真规范
│   ├── style-rewriting-guide.md      # 标题层级、句式改写与语境豁免参考
│   ├── layout-patterns.md            # 版式克制与多样化参考
│   ├── domain-profiles.md            # 场景配置与加权文本密度说明
│   └── visual-qa-checklist.md        # 跨页叙事与视觉验收清单
├── scripts/
│   ├── audit_ai_smell.py             # 主审查脚本（文本、表格、原生图表、分级与退出码）
│   ├── audit_layout.py               # 几何版式与卡片嵌套审查模块
│   └── compare_decks.py              # 修改前后事实保真与对象完整性对比脚本
└── tests/
    └── test_auditor.py               # 22 项自动化回归测试
```

## 快速开始

### 1. 作为 Agent Skill 安装

将本仓库克隆或复制到你的全局或项目 Skills 目录：

```bash
# Antigravity 全局配置目录
git clone https://github.com/lybdora2026/ppt-humanize.git ~/.gemini/config/skills/ppt-humanize
```

### 2. 依赖安装

```bash
pip install python-pptx
```

### 3. 命令行直接使用

```bash
# 审查单个 PPT（默认检查全部页面）
python scripts/audit_ai_smell.py deck.pptx --profile academic

# 仅跳过封面和目录的版式检查，但继续审查其标题和文字
python scripts/audit_ai_smell.py deck.pptx --profile modeling --skip-layout-slides 1,2

# 对比修改前后的事实保真度与对象完整性（图表、表格、超链接、备注、版式）
python scripts/compare_decks.py original.pptx refined.pptx --profile academic

# 运行全部 22 项回归测试
python tests/test_auditor.py
```

## 自动化检测边界

脚本返回 `ERROR = 0` 不代表事实完全无误或视觉排版已经完美。自动化脚本无法替代：

- 改写语句与原文之间的语义等价性与因果核查
- 统计显著性（如 `p < 0.05`）及专业结论核验
- 位图图片（PNG/JPG）中的文字与数值检查
- 渲染后的实际文字溢出、遮挡与视觉层级检查

交付前请结合原始材料核对关键数据，并目视检查渲染结果。
