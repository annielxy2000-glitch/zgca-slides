---
name: zgca-slides
description: >
  以「蓝色正式学术风 × 咨询级信息可视化」体系设计并生成高质量 PPT / Slides（.pptx）与配套架构示意图。
  作为制作、美化、重构 PPT、幻灯片、演示文稿、单页可视化的默认首选 Skill，覆盖从叙事规划、版式设计、
  python-pptx 代码生成（内置 zgca_kit.py 组件库）到 LibreOffice + Poppler 转图视觉验收（render_qa.sh）的完整闭环。
  核心视觉锚点：纯白画布、六边形蓝色页眉、学院主题蓝 #0134AA、柔光蓝判断条、深海藏青结论条 #13233A，
  重点沉淀大模型与具身智能前沿汇报的标杆版式。
user-invocable: true
---

# ZGCA Slides — 蓝色正式学术 × 咨询级 PPT 生成体系

把演讲大纲、文字素材、研报数据或旧版页面，转化为**对齐严格、逻辑清晰、视觉克制且高信息密度**的 `.pptx` 演示文稿或单页可视化图。

**核心精神：结构先行，蓝色锚定，对齐红线，图文紧耦合，出图必验收。**

---

## 快速决策：什么时候用哪条路径？

| 场景 | 执行路径 |
| --- | --- |
| **整套新 PPT（多页）** | Phase 1 收集输入 → Phase 2 全局故事线确认 → Phase 3 `zgca_kit.py` 生成 `.pptx` → Phase 4 `render_qa.sh` 转图视觉自检 |
| **单页美化 / 文字可视化成 PPT** | 确认原文保留边界 → 选定标杆版式 → `zgca_kit.py` 生成 `.pptx` → `render_qa.sh` 转图验收 |
| **纯概念示意图（先看图再转 PPT）** | 按同一蓝色视觉规范手写 SVG → PyMuPDF / Chrome 渲染 PNG 验收 → 确认后再用 `zgca_kit.py` 落盘 `.pptx` |
| **修改已有 `.pptx` 模板** | 用 `python-pptx` 或 `officecli` 在原模板上增量编辑 → `render_qa.sh` 转图验收 |

---

## 核心风格锚点（蓝色学院风 2.0）

- **画布底色**：正文页默认 **纯白 `#FFFFFF`**（不随意使用深色整页背景；封面页可用深蓝渐变 + 六边形环绕）。
- **母版页眉**：所有正文页左上角固定 **`⬢ 蓝色正六边形 + 主题蓝粗体标题`**，推荐「`领域：核心命题（维度）`」结构（如 `大模型：通过后训练提升智能（编程）`）。
- **主色系统（以蓝为纲）**：
  - 学院主题蓝 `#0134AA` / 深蓝 `#0B3AA6`（标题、判断横幅、核心节点、大数字、重点词）
  - 柔光浅蓝 `#EDF2FC` / 浅蓝灰 `#F4F6FA`（二级标题底条、轻量卡片背景）
  - 深海藏青 `#13233A`（底部通栏金句 / 结论条）
  - 中性灰体系 `#1A1A1A`（正文黑）、`#3F3F3F`（次级灰）、`#7F7F7F`（来源脚注）、`#DCE3F0`（极细边框）
- **语义辅助色（极克制，仅用于分类/对比）**：
  - 对比暖棕/陶土橙 `#B04C17`：仅在双轨/三轨并列对比（如人形 vs 非人形、优势 vs 劣势、瓶颈高亮）时使用。
  - 沉稳绿 `#5B8A3C`：仅在三轨并列第三类或“工程转化/正向优势”标注时使用。
  - 警示红 `#C0262D`：极少使用，仅点在极少数痛点词或爆点数字上。
- **明确弃用（强红线）**：
  - **严禁左侧竖条装饰（Left Accent Bar）**：禁止在任何卡片、提示横幅、列表项左侧添加彩色或深色竖形条/粗左边框（这是典型的 AI 模板味，标杆范例中从不使用）。
  - **严禁“套娃式小白卡堆叠”**：禁止在一个大圆角框里机械堆叠一排带左侧竖条的独立小白卡；多条目信息应在统一板块内用**加粗蓝字小标题 + 极细水平分割线 `#E5E7EB`**、**顶部胶囊头栏**、**三线表**或**逻辑图示**组织。
  - 禁止高饱和蓝紫渐变块、红黄绿彩虹色块、杂乱投影、标题下装饰横线、纯文字堆砌页。

---

## 端到端 4 步生成流程

### Phase 1：输入梳理与原文保护
1. 提取用户已提供的标题、文案、数据、截图与要求，不重复询问已有信息。
2. **原文保护红线**：
   - 用户明确给出文案/大纲时，**严禁擅自删减、改写核心结论**；
   - **严禁编造没有证据的数据或解释段落**。
3. 识别图文缺口：哪些页面适合配论文图/评测柱图/产品图/Logo，已有素材直接复用，缺失且关键的集中询问一次。

### Phase 2：全局故事线 & 版式规划（范例白名单）
- **范例白名单铁律**：所有常规页面**必须严格复用**内置标杆参考图库（`../../assets/reference_slides/`，共 22 张真实原版标杆页）中出现过的版式与组件；**范例里没有出现过的卡片装饰或嵌套套路一律禁止自创**。唯一允许拓展的例外，是确能提升信息表达的高级数据/逻辑可视化图（如架构图、演进曲线、评测柱图、流程/闭环/金字塔图）。
- **写代码前先看图对标**：选定页型后，务必用 `read_file` 打开 `../../assets/reference_slides/` 中对应的 1–2 张参考图，按原版比例、留白、头栏和分隔方式严格复刻。
- **多页 PPT**：先输出故事线总览表（页码 | 板块 | 页面标题 | 核心观点 | 选用版式 & 对标参考图 | 视觉锚点），新拟或大幅调整的故事线先整体确认一次再写代码；用户已定大纲直接执行。
- **单页 PPT**：直接选定最匹配内容逻辑的标杆版式与参考图（见 [references/page-types.md](references/page-types.md)），无需繁琐前置表格。
- 避免连续 3 页使用完全相同的版式，保证视觉节奏张弛有度。

### Phase 3：用内置组件库生成 `.pptx`
**优先调用本 Skill 自带的 `scripts/zgca_kit.py`**（基于 `python-pptx`），避免重复手写底层 XML 和踩中文字体坑：

```python
import sys
sys.path.insert(0, "<skill_dir>/scripts")
from zgca_kit import ZgcaDeck, C

deck = ZgcaDeck()
slide = deck.add_content_slide("大模型：未来趋势是从“被训练”走向“参与创造更强的AI”")
deck.add_banner(slide, "核心判断：从单模型走向“模型 × 环境 × 任务 × 评价”进化系统")
# ... 使用组件库方法添加卡片、闭环、大数字、专家引言、Source 脚注、深藏青结论条 ...
deck.save("output.pptx")
```

**工程避坑红线（已封装在 `zgca_kit.py` 中，手写代码时也必须遵守）**：
1. **东亚字体 `<a:ea>` 显式注入**：`python-pptx` 只设 `run.font.name` 在 macOS LibreOffice 渲染时会丢失中文字体。必须同时写入 `<a:ea>` 与 `<a:cs>` 节点；`zgca_kit.py` 会自动探测本机可用无衬线中文字体（`Microsoft YaHei` → `Hiragino Sans GB` → `PingFang SC` → `Noto Sans CJK SC`）。
2. **16:9 宽屏画布**：统一 `13.333 × 7.5 inch`，左右安全边距 `≥ 0.55 inch`。
3. **矢量图标/小图**：用极简线性 SVG（Lucide 风格，描边 2px，主题蓝或深灰）通过 `PyMuPDF (fitz)` 转透明高清 PNG 插入，或用原生 `python-pptx` 几何形状绘制，不依赖外部不可达网络。

### Phase 4：强制视觉验收闭环（Visual QA）
**生成 `.pptx` 后绝不直接交付，必须运行本 Skill 自带的渲染脚本并逐页看图检查：**

```bash
bash <skill_dir>/scripts/render_qa.sh output.pptx /tmp/qa_slides
```

1. `render_qa.sh` 已内置 `HOME=/tmp` 与 `-env:UserInstallation=file:///tmp/lo_profile`，彻底解决沙箱下 LibreOffice 卡死问题，并自动用 `pdftoppm` 输出 150 DPI 逐页 PNG。
2. 用 `read_file` 逐页查看生成的 `slide-*.png`，对照 [references/checklist.md](references/checklist.md) 检查：
   - 文字是否溢出、截断、出现孤字（末行仅 1–2 字）？
   - 中文是否清晰正常渲染（无方块/空白/回退异常）？
   - 元素是否严格对齐、间距一致、无箭头与文字碰撞？
   - 蓝色是否克制有层次，核心视觉锚点是否 3 秒内抓眼球？
3. 发现任何问题 → 修改生成脚本 → 重新生成并跑 `render_qa.sh` → 再次看图确认，至少完成一轮“检查→修复→复检”后交付。

---

## 按需加载的参考文档（`references/`）

| 文件 | 何时读取 |
| --- | --- |
| [references/style-guide.md](references/style-guide.md) | 确认精确色值、字号层级、边距、圆角、卡片与结论条样式 |
| [references/page-types.md](references/page-types.md) | 选择标杆版式（含大模型 P14/18–24 & 具身 P40–47 高频页型） |
| [references/logic-patterns.md](references/logic-patterns.md) | 绘制闭环/飞轮、金字塔、公式头、人物引言、Source 脚注与图标 |
| [references/input-contract.md](references/input-contract.md) | 多页长 deck 收集输入、识别图片需求、区分信息密集/演讲精炼模式 |
| [references/checklist.md](references/checklist.md) | 交付前逐项视觉 QA 与反模式自检 |
| [references/examples.md](references/examples.md) | 查看标准 Slide Spec 写法示例 |
