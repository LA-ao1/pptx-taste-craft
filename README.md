# PPTX Taste Craft (`v4.5`)

> **Natively editable, design-grade PowerPoint (`.pptx`) Agent Skill — built from scratch with Python primitives, 14 curated visual styles, 14 generic 16:9 backdrops, 126 native SVG icons, 84 vector SVG text frames, unified deck background guardrails, WCAG AA contrast scrims, and Nano Banana 3 visual asset integration.**
>
> **高审美原生可编辑 `.pptx` Agent 技能库**：所有文字、表格、图表均保持 100% 原生可编辑，内置 **14 套视觉风格参考图 + 14 张 16:9 通用无字背景板 + 126 枚矢量 `.svg` 图标 + 84 个透明镂空矢量 `.svg` 文字边框**、全套背景风格统一校验、WCAG AA 自动对比度遮罩、静态版式质检（Lint）与视觉审查双门禁。

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](./LICENSE)
[![Version](https://img.shields.io/badge/Skill-v4.5-blue.svg)](./skills/pptx-taste-craft/SKILL.md)
[![Tests](https://img.shields.io/badge/Regression%20Tests-54%20Passing-brightgreen.svg)](./skills/pptx-taste-craft/scripts/test_regression.py)
[![Bilibili Promo](https://img.shields.io/badge/Bilibili-Watch%20Promo%20Video-FB7299?logo=bilibili&logoColor=white)](https://www.bilibili.com/video/BV1H1UNzZEoS)

> **🎬 宣传动画演示（60s Launch Promo）：** [点击前往 B 站观看 (`BV1H1UNzZEoS`)](https://www.bilibili.com/video/BV1H1UNzZEoS)

---

## Why PPTX Taste Craft? / 为什么选择这套 Skill？

AI-generated presentations usually fall into two extremes: **ugly rigid templates** or **pretty but 100% uneditable flat images**. `pptx-taste-craft` bridges both worlds:

1. **100% Native Editability（全原生可编辑）**：Every headline, body paragraph, table (`add_table`), and chart (`add_native_chart`) is a genuine PowerPoint/WPS native object with clean CJK + Latin `<a:ea>` font binding.
2. **14 Built-in Style References + 14 Generic 16:9 Backdrops + 126 SVG Icons + 84 Vector SVG Text Frames（自带 14 套画风库 + 14 张通用背景板 + 126 枚矢量图标 + 84 个矢量边框）**：
   - Every preset ships with a 16:9 visual reference card (`style_refs/`), a clean text-free 1920×1080 surface backdrop (`backdrops/`, with open-license provenance in `SOURCES.json`), **9 native SVG icons** (`icons/<preset>/`), and **6 transparent hollow vector `.svg` text frames** (`text_frames/<preset>/`).
   - Reuse `backdrops/<preset>.jpg` across content slides to maintain a unified deck-wide background style; `sk.add_svg_frame(...)` stretches any `.svg` text frame cleanly with zero pixelation; `sk.add_svg_icon(...)` renders icons as native recolorable DrawingML shapes.
3. **Deterministic Readability & Aesthetics Guardrails（确定性防翻车门禁）**：
   - **Auto WCAG AA Scrim (`add_scrim`)**：Samples the actual backdrop pixels behind your text box and computes the minimum scrim opacity needed to guarantee `>= 4.5:1` contrast.
   - **Hollow Styled Frames (`add_styled_frame`)**：Auto-detects the transparent interior hole of decorative RGBA frames, places a native card fill behind it, and keeps text 100% editable inside.
   - **Two-Gate QA**：Static linter (`lint_pptx.py --strict`, checking overlap, overflow, distortion, Z-order occlusion, presenting-mode copy density, and visual pacing) + rendered slide contact-sheet audit (`export_slides.py`).
4. **Zero-Cold-Start AI Asset Pipeline（可选 Nano Banana 3 生图管线）**：Works seamlessly with Antigravity's built-in `image-generator` subagent (zero external API key) or any host image-generation tool — and also works **100% offline** using the 126 built-in icons + native charts.

---

## 14 Curated Visual Styles / 内置 14 套视觉风格画廊

All 14 presets are bundled inside `skills/pptx-taste-craft/assets/style_library/` (14 × 16:9 Style References + 14 × 16:9 Generic Backdrops + 126 SVG Icons + 84 SVG Text Frames).

| Preset ID | 风格名称 | 风格参考图 (`style_refs/`) | 通用 16:9 背景板 (`backdrops/`) |
| :--- | :--- | :---: | :---: |
| `handdrawn_notebook` | 01 手绘网格笔记本 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/handdrawn_notebook.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/handdrawn_notebook.jpg" width="220" /> |
| `keynote_glass_3d` | 02 Apple Keynote 磨砂 3D | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/keynote_glass_3d.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/keynote_glass_3d.jpg" width="220" /> |
| `executive_minimal` | 03 麦肯锡极简商务 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/executive_minimal.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/executive_minimal.jpg" width="220" /> |
| `editorial_swiss` | 04 高级杂志编辑风 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/editorial_swiss.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/editorial_swiss.jpg" width="220" /> |
| `oriental_ink` | 05 现代东方水墨国风 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/oriental_ink.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/oriental_ink.jpg" width="220" /> |
| `academic_clean` | 06 科研学术清透风 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/academic_clean.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/academic_clean.jpg" width="220" /> |
| `warm_paper_flat` | 07 暖纸剪纸插画风 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/warm_paper_flat.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/warm_paper_flat.jpg" width="220" /> |
| `dark_cyber_dash` | 08 深色赛博数据屏 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/dark_cyber_dash.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/dark_cyber_dash.jpg" width="220" /> |
| `claymorphism_3d` | 09 软粘土 3D 风 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/claymorphism_3d.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/claymorphism_3d.jpg" width="220" /> |
| `isometric_tech` | 10 等轴测 3D 架构风 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/isometric_tech.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/isometric_tech.jpg" width="220" /> |
| `chalkboard_lecture` | 11 教室黑板粉笔风 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/chalkboard_lecture.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/chalkboard_lecture.jpg" width="220" /> |
| `blueprint_engineering` | 12 工程蓝图图纸风 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/blueprint_engineering.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/blueprint_engineering.jpg" width="220" /> |
| `bauhaus_geometric` | 13 包豪斯几何现代主义 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/bauhaus_geometric.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/bauhaus_geometric.jpg" width="220" /> |
| `neo_pop_bento` | 14 新波普活力便当风 | <img src="skills/pptx-taste-craft/assets/style_library/style_refs/neo_pop_bento.jpg" width="260" /> | <img src="skills/pptx-taste-craft/assets/style_library/backdrops/neo_pop_bento.jpg" width="220" /> |

---

## Quick Start / 快速安装

### 1. Install the Skill / 安装技能

- **Using `skills` CLI (Codex / Claude Code / Cursor / Antigravity):**
  ```bash
  npx -y skills@latest add LA-ao1/pptx-taste-craft --skill pptx-taste-craft --global
  ```
- **Manual Install:**
  Clone this repository and copy `skills/pptx-taste-craft/` into your agent's skills directory:
  - **Antigravity**: `~/.gemini/config/skills/pptx-taste-craft`
  - **Claude Code**: `~/.claude/skills/pptx-taste-craft`
  - **Codex**: `~/.codex/skills/pptx-taste-craft`

### 2. Install Python Dependencies / 安装依赖

```bash
pip install -r requirements.txt
# Or with uv:
uv pip install -r requirements.txt
```

> **Optional visual slide export (Gate B):** On Windows, install `pywin32` (uses PowerPoint or WPS COM); on macOS/Linux, install LibreOffice (`soffice`) + `pdftoppm`.

### 3. Pre-flight Check & Regression Tests / 环境体检与单测

```bash
python skills/pptx-taste-craft/scripts/check_env.py
python skills/pptx-taste-craft/scripts/test_regression.py
```

---

## Useful Local Tools / 实用本地脚本

- **Slice built-in 3×3 style icons into transparent RGBA PNGs:**
  ```bash
  python skills/pptx-taste-craft/scripts/slice_asset_sheet.py handdrawn_notebook --index 1 --out icon_01.png
  python skills/pptx-taste-craft/scripts/slice_asset_sheet.py oriental_ink --all --out-dir ./icons
  ```
- **Validate generated RGBA / 16:9 backdrop assets:**
  ```bash
  python skills/pptx-taste-craft/scripts/validate_assets.py hero.png --expect-rgba --autocrop --json
  python skills/pptx-taste-craft/scripts/validate_assets.py bg.jpg --expect-opaque --aspect 16:9 --json
  ```
- **Run strict static lint on any generated deck:**
  ```bash
  python skills/pptx-taste-craft/scripts/lint_pptx.py deck.pptx --strict --strict-boxes --mode presenting
  ```

---

## Cross-Agent Compatibility / 跨 Agent 使用说明

- **Antigravity**：Native out-of-the-box support — uses the built-in `image-generator` subagent (Nano Banana 3, zero API key) for bespoke backdrops and styled frames, plus all 126 built-in sliced icons.
- **Claude Code / Codex / Cursor**：Full native `.pptx` composition, 14 style presets, 126 built-in RGBA icons, `lint_pptx.py`, and `export_slides.py` work 100% locally. If you want bespoke AI backdrops, point the asset step to your host's image-generation tool or MCP server.

---

## Repository Structure / 仓库结构

```text
pptx-taste-craft/
├── README.md
├── LICENSE
├── .gitignore
├── requirements.txt
└── skills/
    └── pptx-taste-craft/
        ├── SKILL.md                      # Main Agent skill specification (v4.5)
        ├── assets/
        │   └── style_library/
        │       ├── style_refs/           # 14 × 16:9 style reference cards
        │       ├── backdrops/            # 14 × 16:9 generic text-free backdrops + SOURCES.json
        │       ├── icons/                # 126 native SVG icons (9 per preset)
        │       └── text_frames/          # 84 hollow vector SVG text frames (6 per preset)
        ├── references/
        │   ├── nano-banana-assets.md     # 14 presets, prompt templates & visual tiers
        │   ├── taste-design-system.md    # WCAG palettes, type floors, copy budgets
        │   ├── composition-playbook.md   # From-scratch page composition principles
        │   └── api-signatures.md         # slide_kit.py primitive reference
        └── scripts/
            ├── slide_kit.py              # Native PPTX primitives, auto-scrim, styled frames
            ├── slice_asset_sheet.py      # Local 3×3 RGBA icon slicer
            ├── validate_assets.py        # RGBA / aspect / autocrop validator
            ├── blend_artwork.py          # Paper-background artwork canvas blender
            ├── lint_pptx.py              # Strict geometry, overlap, contrast & pacing linter
            ├── export_slides.py          # PowerPoint / WPS / LibreOffice PNG + contact sheet
            ├── check_env.py              # Environment & font portability pre-flight
            └── test_regression.py        # 53-test regression suite
```

## License

MIT License — see [LICENSE](./LICENSE).
