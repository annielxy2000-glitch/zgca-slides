# ZGCA Slides — 蓝色正式学术 × 咨询级 PPT 生成插件 / Skill

一套开箱即用的 **Antigravity Plugin**（同时内置完全独立的标准 **Agent Skill**），让 AI Agent 默认以「纯白底 + 学院主题蓝 `#0134AA` + 六边形页眉 + 柔光蓝判断条 + 深藏青结论条 `#13233A`」风格高质量生成可编辑 `.pptx`，并自动完成 LibreOffice 转图视觉验收。

---

## 核心特性

- **一库双形态**：既是标准 Antigravity Plugin（装上即自带默认规则，面板一键开关），里面的 `skills/zgca-slides/` 又完全自包含，可直接拷贝给 Claude Code / Cursor / Codex 使用。
- **蓝色学院风 2.0 规范 + 22 张内置标杆参考页**：内置 `assets/reference_slides/` 22 张真实原版标杆页（涵盖大模型研报证据页、RSI 闭环+深藏青结论条、具身 5 层蓝白渐变金字塔、3×2 胶囊场景卡+底部大数字带、三线表、三环飞轮、专家头像引言、学术 `Source` 脚注等），写代码前自动对标，杜绝 AI 模板味。
- **内置 Python 排版组件库（`zgca_kit.py`）**：封装六边形母版页眉、封面/章节页、深蓝判断横幅、卡片、闭环图、大数字、结论条，并**自动注入 OOXML `<a:ea>` 东亚字体标签**，彻底解决 macOS / Windows 跨平台中文字体丢失问题。
- **一键视觉质检脚本（`render_qa.sh`）**：隔离 LibreOffice 沙箱配置目录，一键输出 150 DPI 逐页 PNG 供 Agent 视觉自检。

---

## 快速安装（1 分钟上手）

### 方式一：Antigravity 用户（推荐，装上即默认生效）

```bash
git clone https://github.com/annielxy2000-glitch/zgca-slides.git ~/.gemini/config/plugins/zgca-slides
```

或在 GitHub 页面下载 ZIP，解压到 `~/.gemini/config/plugins/zgca-slides/`。  
刷新后即可在 Antigravity 的 **Customizations（自定义）** 面板看到 **ZGCA Slides (Blue Academic PPT)**，随时一键开启或关闭。

> **提示**：开启后默认所有 PPT 需求都会自动采用蓝色学院风；如果某次想用其他模板，直接在对话里说明即可，或在面板中临时关闭插件。

### 方式二：Claude Code / Cursor / Codex 等其他 Agent 用户

将仓库内的 `skills/zgca-slides/` 目录复制到本地 Skills 目录：

```bash
cp -r skills/zgca-slides ~/.agents/skills/zgca-slides
```

*(如工具使用 `~/.claude/skills/` 等其他路径，替换目标目录即可；若希望 AI 同步参考 22 张标杆图，可将 `assets/reference_slides/` 一并拷入。)*

---

## 本地依赖（首次安装检查）

```bash
# Python PPT 生成与图片处理库（必需）
pip install python-pptx PyMuPDF

# 视觉验收转图工具（macOS，强烈推荐）
brew install --cask libreoffice
brew install poppler
```

> 不装 LibreOffice 也能正常生成 `.pptx`，但装上后 AI 会在交付前自动将每页渲染为 PNG 并逐页自检排版、截断与重叠问题。

---

## 目录结构

```text
zgca-slides/
├── plugin.json                        # Antigravity Plugin 清单
├── README.md                          # 使用说明
├── assets/
│   ├── logo.svg                       # 插件图标
│   └── reference_slides/              # 22 张标杆参考页（视觉对齐白名单）
├── rules/
│   └── AGENTS.md                      # 默认规则：做 PPT 自动启用本风格
└── skills/
    └── zgca-slides/                   # 独立自包含 Skill
        ├── SKILL.md                   # 核心工作流与触发说明
        ├── references/
        │   ├── style-guide.md         # 蓝色视觉规范与字号红线
        │   ├── page-types.md          # 标杆版式库
        │   ├── logic-patterns.md      # 闭环/金字塔/引言/图标规范
        │   ├── input-contract.md      # 输入与模式契约
        │   ├── checklist.md           # 视觉 QA 自检清单
        │   └── examples.md            # Slide Spec 示例
        └── scripts/
            ├── zgca_kit.py            # python-pptx 组件库
            └── render_qa.sh           # LibreOffice + Poppler 转图脚本
```

---

## 使用示例（直接套用）

安装启用后，直接把文字、大纲或旧 PPT 截图发给 AI：

- **单页文字可视化**：「把这段文字做成一页蓝色学院风的高级可视化 PPT，生成 `.pptx`，原文要点严格保留」
- **整套汇报 PPT**：「根据这份大纲先规划一套 10 页的技术趋势汇报故事线，我确认后再生成 `.pptx`」
- **旧 PPT 截图翻新**：「把这张旧 PPT 截图按蓝色学院风重构，直接生成可编辑的 `.pptx`，数据与文字严格保留」
- **先画示意图再进 PPT**：「先帮我画一张这个系统架构的蓝色风格示意图看效果，确认后再落成 `.pptx`」

---

## 使用小贴士

- **控制信息密度**：阅读型材料可加一句「信息密集版」，上台汇报可加一句「演讲精炼版」。
- **自带素材直接喂**：论文配图、Logo、数据表或截图都可以直接发给 AI，会自动排入页面，不会编造数据。
- **局部快速迭代**：生成后可按页微调，例如「第 3 页改成三列对比卡片，底部加一条深藏青结论条」。
