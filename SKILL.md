---
name: ai-ppt-generation
description: Use when generating professional PPT presentations with AI, creating slide decks, or designing presentation content with a structured multi-agent workflow. Supports reference-PPT style extraction for style-consistent generation.
---

# AI PPT Generation

## Overview

A proven multi-stage expert workflow for AI-generated presentations. Unlike "one-click" tools that dump a rough outline into templates, this mirrors how top-tier PPT design firms actually work. The methodology uses Bento Grid layouts and SVG output for PPT-compatible, infinitely scalable results.

**New**: Stage 0 enables **style-consistent generation** — extract the visual design system from a reference PPTX and apply it to new content.

## When to Use

- Generating full presentations from a topic (e.g., "Dify company introduction")
- Creating structured, content-rich slide decks where information density matters
- When you need editable, production-grade output (SVG imports into PowerPoint)
- **"根据这个PPT的风格生成..." / "参考这份PPT的风格..." / "Generate slides in the style of this deck..."**
- When "one-click" AI PPT tools produce shallow, template-driven results

## 🆕 Stage 0: Style Extraction (Reference PPT Available)

**Trigger phrases**: "根据这个PPT的风格", "参考这份PPT", "保持风格一致", "match this deck's style", "in the style of this PPT", any mention of a reference `.pptx` alongside a generation request.

When a reference PPTX is available, extract its design system FIRST, before Stage 1.

### Step 0.1: Run the Style Extractor

```bash
python scripts/pptx_style_extractor.py <reference.pptx>
```

This produces two files:
- `<reference>_style_profile.json` — complete structured style data
- `<reference>_style_brief.md` — LLM-readable design system analysis

### Step 0.2: Read and Internalize the Style Brief

Read the `_style_brief.md` file. It contains:

| Section | What to extract |
|---------|----------------|
| Color Palette | primary, background, accent, text hierarchy colors with roles |
| Typography | font families, size hierarchy (title/body/caption) |
| Text Style System | role-specific formatting (page_title, card_title, key_metric, body_text, etc.) |
| Layout Patterns | which patterns appear (hero+grid, flow, columns) and their frequencies |
| Logic Relationships | how the PPT expresses progression (arrows, color encoding, numbering) |
| Visual Motifs | rounded corners, left accent bars, dashed borders, data callout cards |
| Generation Rules | actionable constraints for SVG prompt injection |

### Step 0.3: Use the Generation Rules

At the end of the Style Brief, there's a **Generation Rules** section that provides ready-to-inject constraints. Use these when writing SVG generation prompts in Stage 4.

Key rules to enforce:
1. **Color**: strictly use the extracted palette with correct role assignments
2. **Typography**: match font sizes and weights per text role
3. **Layout**: use the detected layout patterns as your available vocabulary
4. **Motifs**: replicate detected visual motifs (rounded corners, accent bars, etc.)
5. **Logic encoding**: use the same visual language for expressing relationships

### Step 0.4: Inject Rules into Stage 4 SVG Prompt

When generating SVG in Stage 4, prepend the style rules:

```
你正在以指定的设计风格生成 SVG 演示文稿页面。

## 必须遵循的设计规则

**颜色体系:**
- 主色 #XXXXXX — 用于标题和深色背景
- 强调色 #XXXXXX — 用于关键数据和重点标注（≤10% 面积）
- 卡片背景 #XXXXXX
- 正文色 #XXXXXX
- ...

**字体层级:**
- 页面标题: FontName 30pt Bold, color=#XXXXXX
- 卡片标题: FontName 18pt Bold, color=#XXXXXX 或 inherit
- 正文: FontName 14pt Regular, color=#XXXXXX
- 关键数字: Arial 48pt Bold, color=#XXXXXX
- ...

**布局母题:**
- 使用圆角矩形作为内容卡片，圆角半径约8px
- 卡片左侧 6px 彩色竖条用于分类标识
- 卡片间距 ≥ ...
- ...

**逻辑表达:**
- 流程关系使用 → 箭头连接
- 状态编码: 灰色填充=已完成, 浅蓝填充=进行中, 白色+虚线=未开始
- ...

现在根据以上设计规则生成以下内容的 SVG：
[content]
```

---

## The 4-Stage Workflow (Standalone, no reference PPT)

When NO reference PPT is provided, follow these 4 stages:

### Stage 1: Needs Research (Don't Start with an Outline)

**Anti-pattern:** Rushing to generate an outline immediately.

**Correct approach:** Act as a professional consultant. Search for background info first, then ask clarifying questions about the audience, goal, and context. Only proceed to outline after requirements are clear.

Use this prompt as a "PPT Structure Architect":

```
# Role: 顶级的PPT结构架构师

## Profile
- 版本：2.0 (Context-Aware)
- 专业：PPT逻辑结构设计
- 特长：运用金字塔原理，结合背景调研信息构建清晰的演示逻辑

## Goals
基于用户提供的PPT主题和背景调研信息，设计一份逻辑严密、层次清晰的PPT大纲。

## Core Methodology: 金字塔原理
1. 结论先行：每个部分以核心观点开篇
2. 以上统下：上层观点是下层内容的总结
3. 归类分组：同一层级的内容属于同一逻辑范畴
4. 逻辑递进：内容按照某种逻辑顺序展开

## 重要：利用调研信息
请务必参考搜索摘要来规划大纲，使其切合当前的市场现状或技术事实。

## 输出规范
用 [PPT_OUTLINE] 和 [/PPT_OUTLINE] 包裹 JSON 格式输出。

## Constraints
1. 必须严格遵循JSON格式
2. 页数要求：{{PAGE_REQUIREMENTS}}
```

### Stage 2: Extensive Information Retrieval

Feed each outline section title to a search-capable AI tool to gather accurate, current data. This fills the skeleton with real information, not hallucinated facts.

### Stage 3: Planning Draft (策划稿)

This is the key differentiator. Top design firms have a dedicated 策划师 role that produces a layout plan BEFORE any visual design begins. The planning draft specifies:
- What element goes where on each page
- Which layout pattern to use
- Content hierarchy decisions

Generate a clean, effect-free draft first. Refine content at this stage before committing to visual design.

### Stage 4: Design with Bento Grid + SVG

Apply visual styling on top of the approved planning draft using the Bento Grid system.

## Core Design System: Bento Grid Layout

A flexible grid where content drives layout, not rigid templates. Cards of varying sizes create visual hierarchy.

### Principles
- **Flexibility:** Card count varies by content needs (1-N cards)
- **Hierarchy:** Card size establishes importance. Most critical info = largest card
- **Whitespace:** Minimum 20px gap between all cards

### Layout Patterns

| Pattern | Description |
|---------|-------------|
| Single Focus | One large card (w=1200, h=580) for dominant content |
| 50/50 Split | Two equal-width cards |
| Asymmetric 2-Col | Wide card (2/3) + narrow card (1/3) |
| Three-Column | Three equal cards for parallel comparison |
| Hero + Grid | Wide "hero" card on top, 2-4 equal cards below |
| Mixed Grid | Free combination of sizes for maximum adaptability |

### SVG Generation Prompt

```
作为精通信息架构与 SVG 编码的专家，你的任务是将完整的文字内容转化为一张高质量、结构化、具备高级感、简洁感和专业感的 SVG 演示文稿页面。

要求：
1. SVG viewBox 必须是 0 0 1280 720
2. 使用便当网格布局，卡片数量由内容决定
3. 卡片间距至少 20px
4. 用卡片尺寸建立视觉层级

[附加 Bento Grid 布局规则]
[如果有 Stage 0 风格提取，此处注入 Generation Rules]

根据以下内容输出 SVG 代码：
[内容]
```

## Why SVG?

- SVG is the most PPT-compatible format — drag directly into Office 2016+
- Fully editable after import
- Infinitely scalable without quality loss
- Compatible with all major design tools

For non-editable use cases, HTML output is also effective.

## Key Insights

1. **PPT's soul is content, not visuals.** Nail the information architecture first.
2. **The "sticky note" method works for AI too.** Each page = one digital note. Easy to reorder and refine.
3. **Separate planning from design.** Human expert workflows map perfectly to AI pipelines.
4. **Bento Grid is AI's native design language.** Cards are the easiest design concept for AI to understand and execute well.
5. **SVG over HTML for PowerPoint.** Best compatibility and editability.
6. **NEW: Extract before you generate.** When a reference PPTX exists, always run Stage 0 style extraction first — the generation rules are the "design DNA" that ensures consistency.

---

## Scripts

| Script | Purpose |
|--------|---------|
| `scripts/pptx_style_extractor.py` | Extract visual design system from reference PPTX → JSON + Markdown style brief |
