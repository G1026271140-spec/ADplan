# 碧莲盛置顶计划 PPT 设计参考 - Design Spec

> Human-readable design narrative. Machine-readable execution contract: `spec_lock.md`. On divergence, `spec_lock.md` wins.

## I. Project Information

| Item | Value |
| ---- | ----- |
| **Project Name** | 碧莲盛置顶计划 PPT 设计参考 |
| **Canvas Format** | PPT 16:9 (1280x720) |
| **Page Count** | 4 |
| **Design Style** | General Consulting + professional medical service experience |
| **Target Audience** | 碧莲盛品牌方、医美营销团队、策划评审 |
| **Use Case** | 基于 AdPlan Auditor 分析报告生成一版 PPT 设计参考，展示差异化视觉和转化闭环 |
| **Created Date** | 2026-05-27 |

---

## II. Canvas Specification

| Property | Value |
| -------- | ----- |
| **Format** | PPT 16:9 |
| **Dimensions** | 1280x720 |
| **viewBox** | `0 0 1280 720` |
| **Margins** | Left/Right 54px, Top 42px, Bottom 38px |
| **Content Area** | x=54, y=42, w=1172, h=640 |

---

## III. Visual Theme

### Theme Style

- **Style**: General Consulting + professional medical service experience
- **Theme**: Light theme
- **Tone**: 医疗可信、清爽现代、服务流程清晰、克制但有温度

### Color Scheme

| Role | HEX | Purpose |
| ---- | --- | ------- |
| **Background** | `#F6FAF9` | 主背景 |
| **Secondary bg** | `#FFFFFF` | 卡片、信息区 |
| **Primary** | `#0E5F63` | 标题、主线条 |
| **Accent** | `#3EAD62` | 进度、成功、行动按钮 |
| **Secondary accent** | `#C7A45B` | 成果、重点提醒 |
| **Body text** | `#173638` | 正文 |
| **Secondary text** | `#5D7375` | 注释、说明 |
| **Tertiary text** | `#91A4A6` | 页码、脚注 |
| **Border/divider** | `#CFE0DF` | 分割线、卡片边框 |
| **Success** | `#3EAD62` | 正向指标 |
| **Warning** | `#B85C4A` | 风险、同质化提示 |

### AI Image Strategy

- **Image Rendering**: `corporate-photo`
- **Image Palette**: `cool-corporate`

---

## IV. Typography System

### Font Plan

**Typography direction**: CJK-primary modern medical sans.

| Role | Chinese | English | Fallback tail |
| ---- | ------- | ------- | ------------- |
| **Title** | `"Microsoft YaHei"` | `Arial` | `sans-serif` |
| **Body** | `"Microsoft YaHei"` | `Arial` | `sans-serif` |
| **Emphasis** | `"Microsoft YaHei"` | `Arial` | `sans-serif` |
| **Code** | — | `Consolas, "Courier New"` | `monospace` |

**Per-role font stacks**

- Title: `"Microsoft YaHei", Arial, sans-serif`
- Body: `"Microsoft YaHei", Arial, sans-serif`
- Emphasis: `"Microsoft YaHei", Arial, sans-serif`
- Code: `Consolas, "Courier New", monospace`

### Font Size Hierarchy

Baseline body size: 18px.

| Purpose | Current Project |
| ------- | --------------- |
| Cover title | 58-76px |
| Page title | 30-38px |
| Subtitle | 22-26px |
| Body | 18px |
| Annotation | 13-15px |
| Footnote | 10-12px |

---

## V. Layout Principles

### Page Structure

- **Header area**: 42-98px, title / section signal / page number.
- **Content area**: 110-640px, one dominant visual plus concise structured explanation.
- **Footer area**: 640-690px, principle line or source note.

### Layout Pattern Library

- Page 1: full-bleed strategic cover with image panel and three summary cards.
- Page 2: horizontal user journey flow with six steps and supporting proof blocks.
- Page 3: asymmetric split, IP board image plus persona logic cards.
- Page 4: spatial concept board with large experience render and floor-zoning annotations.

### Spacing Specification

- Safe margin: 54px.
- Content block gap: 24-34px.
- Card padding: 18-26px.
- Card border radius: 14px.
- Icon-text gap: 10px.

---

## VI. Icon Usage Specification

Use inline simple line icons only for this compact reference deck. Do not use brand logos or copied platform icons.

Recommended concepts:

- scan
- doctor
- appointment
- diary
- share
- privacy
- data
- clinic

---

## VII. Visualization Specification

- Use process flows, KPI chips, and diagnostic cards.
- Avoid decorative chart overload; every chart-like element must explain conversion logic.
- Use progress dots and numbered steps to make the service pathway inspectable.

---

## VIII. Image Resource List

| ID | File | Usage |
| -- | ---- | ----- |
| hairline_file | `images/hairline_file.jpg` | Page 1 and Page 2 service journey visual reference |
| doctor_ip | `images/doctor_ip.jpg` | Page 3 doctor IP visual reference |
| priority_lab | `images/priority_lab.jpg` | Page 4 offline experience visual reference |

---

## IX. Page-by-Page Outline

| Page | Title | Rhythm | Purpose |
| ---- | ----- | ------ | ------- |
| 01 | 从“置顶计划”到“发际线优先档案” | anchor | 定义升级方向 |
| 02 | 用一条闭环，把种草变成咨询转化 | dense | 展示机制闭环 |
| 03 | “毛囊侦探”医生 IP：证据感 + 同理心 | anchor | 展示专业人格 |
| 04 | Hairline Priority Lab：把信任做成线下体验 | breathing | 展示空间化体验 |

---

## X. Speaker Notes Plan

Each slide has a short note in `notes/` that explains design intent and how it relates back to the AdPlan Auditor report.

---

## XI. Technical Constraints

- Canvas must stay `0 0 1280 720`.
- Do not use real brand logos, copied slogans, or platform marks.
- No `rgba()`, `<foreignObject>`, scripts, animation, or external web assets.
- Keep text within container bounds.
- Images must come from the project's `images/` folder.
