<p align="center">
  <img src="docs/assets/fig2pptx-hero-zh.jpg" alt="fig2pptx — AI 图表一键转原生可编辑 PPT" width="100%"/>
</p>

<p align="center">
  <b>简体中文</b> | <a href="README_en.md">English</a>
</p>

# fig2pptx

**将各类 AI 生成图表转换为真正可编辑、经版面回看校验的原生 PowerPoint（`.pptx`）—— Python CLI 与独立 Agent Skill。**

`fig2pptx` 支持将当前主流 AI 绘图的 **6 大格式**——**Scene JSON、Draw.io（`.drawio`）、Mermaid（`.mmd`）、SVG（`.svg`）、HTML/CSS（`.html`）、以及 PNG/JPG/WebP 位图（如 Nano Banana / GPT-Image）**——按格式自动分流最优解析路线，输出可直接拖拽、改字、换色的原生 PPTX 幻灯片。

> **非商业许可声明**：本项目采用 **PolyForm Noncommercial License 1.0.0** 协议。个人学习、学术科研、教学与非营利交流**完全免费使用、修改与分享**；**禁止任何未经书面授权的商业用途**。详见 [许可协议](#许可协议)。

---

## 核心特性

1. **拒绝伪整页贴图**：严格输出原生可编辑文本与形状，导出前强制校验结构与可编辑性，拦截“整页平铺图片 + 零可编辑文字”的假 PPT。
2. **中英混排防意外折行**：每个文本 run 显式写入 OOXML `a:latin` / `a:ea` 字体、精确文本框边距与 `a:noAutofit`，结合 `fontTools` 字形宽度测算，避免 PowerPoint 打开后乱折行。
3. **真实连接器绑定**：对齐的直线连接器生成原生 `p:cxnSp`（含 `a:stCxn` / `a:endCxn`），在 PowerPoint 中拖动节点时箭头自动跟随；折线与曲线连接器在质量报告中如实区分统计。
4. **回看渲染与自动纠偏闭环**：支持通过 Windows PowerPoint COM 或跨平台 LibreOffice 将生成的 `.pptx` 重新渲染为图片，结合文本行数遥测与区域视觉 Diff 自动识别溢出并定点修正。
5. **默认 100% 本地离线与安全沙箱**：全链路本地运行，不向任何外部云端视觉 API 上传图片；内置严格无头浏览器离线 CSP（禁止外部请求与页面内联脚本）以及本地资源路径越界拦截。

---

## 6 类格式自动分流策略

| 层级 | 输入格式 | 解析路线 | PPT 编辑策略 |
| :--- | :--- | :--- | :--- |
| **Tier 1：强结构化图** | **Scene JSON**（`.json`）、**Draw.io**（`.drawio` / `.dio` / `.xml`）、**Mermaid**（`.mmd` / `.mermaid`） | 直接图结构 AST / XML 解析 + `fontTools` 中英文字宽计算 | **100% 原生基础形状**（矩形、圆角矩形、菱形、圆柱、六边形等）+ **100% 原生文本** + **真实绑定连接器（`p:cxnSp`）** |
| **Tier 2：矢量与代码图** | **SVG**（`.svg`）、**HTML/CSS**（`.html` / `.htm`） | SVG 样式级联与路径几何解析；HTML 本地无头 Edge/Chrome 实时 DOM 布局提取 + 内嵌 `<svg>` 协同解析 | **100% 原生可编辑文本** + 原生卡片形状 + **相邻同色路径合并为单个原生矢量图标** + 端口吸附连接线 |
| **Tier 3：栅格位图** | **PNG / JPG / WebP / BMP**（Nano Banana、GPT-Image、截图） | 本地离线 `RapidOCR`（ONNX）文字识别 + 内部双聚类前景/背景色求解 + `OpenCV` 卡片检测与图标透明抠图 | **分层混合模式（`hybrid`）**：原生 OCR 文本 + 提升的原生圆角卡片 + 透明 PNG 图标 + 擦除文字后的残差背景层；或 **安全覆盖模式（`overlay`）**：去字底图 + 原生可编辑文本 |

---

## 系统架构

```text
  Scene JSON / Draw.io / Mermaid / SVG / HTML / PNG, JPG, WebP 位图
                                │
                      各格式确定性解析器 Importers
                                │
                                ▼
                   统一场景图中间表示 Scene Graph IR (JSON)
                     （结构校验 + 可编辑性校验 + 路径沙箱）
                                │
             原生 PPTX 导出引擎 (python-pptx + OOXML 补丁)
       (a:latin + a:ea, a:noAutofit, a:custGeom, a:stCxn/a:endCxn)
                                │
                                ▼
            回看渲染校验 (PowerPoint COM / LibreOffice Headless)
                     + 区域视觉 Diff 与定点自动纠偏
                                │
          ┌─────────────────────┼─────────────────────┐
          ▼                     ▼                     ▼
    editable.pptx           scene.json         quality_report.json
                                               + visual_diff.png
```

---

## 安装指南

需要 **Python 3.10+**。

### 方式一：AI Agent 一键安装（最省心，推荐）

适用于 **Claude Code、Codex、Antigravity、Cursor、Windsurf、OpenClaw** 等任意支持终端执行的 AI Agent。直接复制下面整段话发给你的 Agent 即可自动完成安装与自检：

```text
请帮我从 https://github.com/fjf1113/fig2pptx.git 一键安装 fig2pptx（CLI 工具 + Agent Skill）：
1. 检查本地 Python 3.10+ 环境，将仓库 clone 到一个干净的本地目录（例如 ~/tools/fig2pptx 或 D:\tools\fig2pptx，避开网盘同步目录）。
2. 按当前系统安装依赖：
   - Windows：pip install -e ".[bitmap,windows]"
   - macOS / Linux：pip install -e ".[bitmap]"
   （如果本地环境暂不支持 RapidOCR/OpenCV，可先降级安装核心版 pip install -e . 并告诉我。）
3. 将仓库中的 skills/fig2pptx/ 目录安装/复制到你当前的全局 skills 目录中，方便后续对话自动调用。
4. 运行 fig2pptx doctor 以及一次冒烟测试：fig2pptx convert examples/llm_rag_agent.json -o output/smoke.pptx --no-verify，最后把环境检查结果和安装状态汇报给我。
```

安装完成后，以后在对话里直接跟你的 Agent 说一句话即可使用：
> *“用 fig2pptx 把这张 `diagram.svg`（或 `.drawio` / `.mmd` / `.html` / `.png`）转成可编辑的 PPTX。”*

---

### 方式二：手动命令行安装

```bash
git clone https://github.com/fjf1113/fig2pptx.git
cd fig2pptx

# 基础安装（支持 Scene JSON / Draw.io / Mermaid / SVG / HTML）
pip install -e .

# Windows 完整安装（额外包含本地离线 OCR + OpenCV + PowerPoint COM 回看校验）
pip install -e ".[bitmap,windows]"

# macOS / Linux 完整安装（额外包含本地离线 OCR + OpenCV）
pip install -e ".[bitmap]"
```

也可以不 clone 仓库，直接一行命令从 GitHub 安装：

```bash
# Windows 完整版
pip install "fig2pptx[bitmap,windows] @ git+https://github.com/fjf1113/fig2pptx.git"

# macOS / Linux 完整版
pip install "fig2pptx[bitmap] @ git+https://github.com/fjf1113/fig2pptx.git"
```

安装后检查本地字体、PowerPoint / LibreOffice、无头浏览器与 OCR 依赖：

```bash
fig2pptx doctor
fig2pptx formats
```

---

## 命令行快速上手

```bash
# Tier 1：结构化图表（Scene JSON / Draw.io / Mermaid）
fig2pptx convert examples/llm_rag_agent.json -o output/rag.pptx
fig2pptx convert examples/cloud_microservices.drawio -o output/drawio.pptx
fig2pptx convert examples/crispr_gene_editing.mmd -o output/mermaid.pptx

# Tier 2：矢量与网页图（SVG / HTML）
fig2pptx convert examples/single_cell_multiomics.svg -o output/svg.pptx
fig2pptx convert examples/distributed_llm_stack.html -o output/html.pptx --viewport-width 1440 --viewport-height 810

# Tier 3：AI 生成位图（Nano Banana / GPT-Image 的 PNG / JPG / WebP）
fig2pptx convert examples/protein_drug_discovery_banana.jpg -o output/banana_hybrid.pptx --bitmap-mode hybrid
fig2pptx convert examples/protein_drug_discovery_banana.webp -o output/banana_overlay.pptx --bitmap-mode overlay
```

### 常用参数说明

| 参数 | 默认值 | 说明 |
| :--- | :--- | :--- |
| `-o, --output <路径>` | `<输入文件名>.pptx` | 输出 `.pptx` 路径 |
| `--slide-mode {16:9,match}` | 自动（Scene JSON 保留原画布模式，其余默认 `16:9`） | 适配标准 16:9 宽屏，或按原图长宽比输出（自动限制在 PowerPoint 56 英寸上限内） |
| `--bitmap-mode {hybrid,overlay}` | `hybrid` | 位图模式：`hybrid` 提升原生卡片与透明图标；`overlay` 保留去字底图 + 原生文本 |
| `--page-index <n>` | `0` | 多页 `.drawio` 文件的页码索引（从 0 开始） |
| `--viewport-width / --viewport-height` | `1600 / 1000` | 解析 `.html` 时无头浏览器的视口宽高（px） |
| `--no-consolidate-icons` | 关闭 | 禁用单色矢量图标路径合并 |
| `--standalone-text` | 关闭 | 将全部文字作为独立文本框输出，不附着到卡片形状内（SVG / 位图） |
| `--max-repairs <n>` | `3` | 最大自动纠偏轮数（`>= 0`） |
| `--no-verify` | 关闭 | 跳过 PowerPoint COM / LibreOffice 回看渲染与视觉 Diff |
| `--artifacts-dir <目录>` | 输出文件同目录 | 存放 `_scene.json`、`_quality_report.json` 与差异对比图 |

---

## 手动安装 Agent Skill

独立可移植的 Skill 位于 [`skills/fig2pptx/`](skills/fig2pptx/SKILL.md)，与仓库外层路径零耦合：

1. 先按上方步骤在本地 Python 环境安装 `fig2pptx`；
2. 将 `skills/fig2pptx/` 整个目录复制到对应 Agent 的全局技能目录（或使用 `npx skills add fjf1113/fig2pptx`）：
   - **Claude Code**：`~/.claude/skills/fig2pptx/`
   - **Codex**：`~/.codex/skills/fig2pptx/`
   - **Cursor**：`~/.cursor/skills/fig2pptx/`
   - **Antigravity**：`~/.gemini/antigravity/skills/fig2pptx/`

---

## 产物与透明质量报告

每次转换会同步输出：
- **`<name>.pptx`**：可直接编辑的原生 PowerPoint 文件；
- **`<name>_scene.json`**：可移植的统一场景中间表示（外部引用图片会自动归档至同目录 `_assets/`，支持跨目录二次转换）；
- **`<name>_quality_report.json`**：完整披露包完整性、原生文本/形状/矢量数量、真实绑定连接器数、局部贴图降级数、折行问题与视觉相似度；
- **`<name>_rendered.png` 与 `<name>_visual_diff.png`**：回看渲染图与原图/输出/差异三栏对比图（开启验证时生成）。

### 适用边界说明
- **推荐优先输入结构化或矢量格式**（Scene JSON / Draw.io / Mermaid / SVG / HTML），可获得接近 100% 的原生形状与文字编辑体验。
- **位图输入（PNG / JPG / WebP）**：复杂艺术插画或渐变图形无法仅从像素无损反推矢量路径，`fig2pptx` 会优先保证文字 100% 可编辑、规整卡片提升为原生形状，并将复杂插图以透明/去字残差层保留，在质量报告中如实披露。
- **HTML 输入**：需要本地安装 Edge 或 Chrome 浏览器用于离线 DOM 布局提取。

---

## 开发与测试

```bash
pip install -e ".[bitmap,dev]"
pytest -v
```

仓库目录结构：

```text
fig2pptx/
├── src/fig2pptx/
│   ├── ir/           # 统一 Scene Graph IR Schema 与结构/安全校验器
│   ├── importers/    # Scene JSON / Draw.io / Mermaid / SVG / HTML / Bitmap 解析器
│   ├── layout/       # fontTools 中英文字宽测算、字体解析、SVG 路径与仿射几何
│   ├── exporters/    # python-pptx + OOXML 补丁（cxnSp、custGeom、a:ea/a:latin）
│   ├── renderers/    # 离线无头 Edge/Chrome、PowerPoint COM、LibreOffice 渲染器
│   ├── quality/      # 包校验、文本检查、视觉 Diff 与闭环自动纠偏
│   └── cli.py        # CLI 入口（convert / doctor / formats / schema）
├── skills/fig2pptx/  # 独立可移植 Agent Skill（SKILL.md、脚本、参考文档）
├── examples/         # 覆盖全部 6 类格式的公开示例（计算机与生物领域）
└── tests/            # 单元测试、集成测试与安全回归测试
```

---

## 协作致谢

本项目由 **[@fjf1113](https://github.com/fjf1113)** 发起、定义架构需求与工程标准，并在多 Agent 协同工作流下共同完成：

- **Antigravity (Google DeepMind)**：核心架构实现、6 类格式解析器与 OOXML 导出引擎开发、端到端验证与文档编写；
- **Codex (OpenAI)**：多轮全仓库深度代码审查、离线安全沙箱加固与边界回归漏洞排查。

---

## 许可协议

本项目采用 **[PolyForm Noncommercial License 1.0.0](LICENSE)**（`PolyForm-Noncommercial-1.0.0`）协议发布：

- **允许**：个人学习、兴趣研究、学术科研、教学、公益/非营利组织使用，以及在保留版权与协议声明前提下的修改与非商业再分发；
- **禁止**：任何直接或间接的**商业用途**（包括集成到商业软件、收费服务/SaaS、企业商业交付等）。如需商业授权，请联系项目作者获取书面许可。

> Required Notice: Copyright (c) 2026 fjf1113 (https://github.com/fjf1113/fig2pptx)
