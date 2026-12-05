# academic-ppt-style

面向理工科实验汇报、学科竞赛答辩、毕业/结题答辩与科研组会的 **AI Agent Skill**，基于 `python-pptx` 生成原生可编辑、结构严谨、投影清晰的高质量 16:9 `.pptx` 演示文稿。

## 核心特性

- **双模式预设（`formal` / `concise`）**
  - `formal`（详尽正式版）：上下双段封面、学院深蓝目录页、与目录 1:1 对应的章节过渡页、页眉 `● 章节 ➢ 小节`、右上角**扁平胶囊步骤进度条**、底部浅冰蓝通栏结论条。
  - `concise`（简约答辩版）：顶部深蓝实线封面、深蓝目录、简洁页眉、居中红字结论、纯文字总结/展望页极浅灰扁平圆角卡片。
- **学术级字体与数学排版**
  - 自动拆分中英文 run：中文 `Microsoft YaHei`（或 `SimSun`），英文/数字/单位严格 `Times New Roman`。
  - 内置平衡括号富文本解析器：`$...$` 内物理量自动斜体，三角/对数函数（`cos`/`sin`/`ln`）与增量 `Δ` 自动正体，负指数 `^{-1}` 自动转不间断数学负号。
  - 双层 `zh-CN` 激活 PowerPoint 原生中文避头尾（禁则），杜绝行首孤立标点与孤字折行。
- **投影友好与严格学术组件**
  - 白底 + 红黑蓝三色体系，彻底禁用浅灰/中灰文字，教室大屏投影清晰锐利。
  - 彻底清除 PowerPoint 默认主题阴影（`<a:effectRef idx="0">`），杜绝框内文字重影。
  - 严格纯白底学术三线表（`1.5pt / 1.0pt / 1.5pt` 黑线，无蓝色填充，短表自动拉高行高）。
  - 紧缩文本框（`SHAPE_TO_FIT_TEXT`）+ 真实视觉重心垂直居中 + 默认 1.5 倍行距 + 自适应 GB/T 7714 参考文献排版。
- **自动化质检与高清渲染闭环**
  - `scripts/export_and_audit.py` 自动扫描中英字体、色板/禁灰、源码标记残留、主题重影、表格填充、越界及答辩礼仪禁用词，并支持在 Windows 上调用本机 PowerPoint 导出每页高清 PNG 供视觉自检。

## 目录结构

```text
academic-ppt-style/
├── SKILL.md                         # Skill 主指令与工作流
├── references/
│   ├── layout-guide.md              # 双模式版式坐标与组件规范
│   └── typography-and-math.md       # 中英分字体、数学变量与三线表规范
└── scripts/
    ├── ppt_style_kit.py             # python-pptx 高阶样式封装库
    └── export_and_audit.py          # 静态硬指标质检 + PNG 渲染脚本
```

## 快速安装

### 1. 安装 Python 依赖
```bash
pip install python-pptx matplotlib PyMuPDF
```

### 2. 安装为 Agent Skill
将本仓库克隆到你的 Agent 全局技能目录（例如 `~/.agents/skills/`）：

```bash
git clone https://github.com/fly8fly828/academic-ppt-style.git ~/.agents/skills/academic-ppt-style
```

安装后新开对话，直接向 AI 提出制作竞赛答辩、实验汇报、课程展示或结题答辩 PPT 的需求即可自动触发（可指定“正式版 `formal`”或“简约版 `concise`”）。
