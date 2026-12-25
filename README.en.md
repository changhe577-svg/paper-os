<div align="center">

<img src="./assets/hero-banner.jpg" alt="Paper OS — All-in-One Chinese & Bilingual Academic Paper Agent Skill" width="100%">

<p>
  <a href="https://github.com/changhe577-svg/paper-os/actions/workflows/validate.yml"><img src="https://github.com/changhe577-svg/paper-os/actions/workflows/validate.yml/badge.svg" alt="Validate"></a>
  <a href="./CHANGELOG.md"><img src="https://img.shields.io/badge/version-3.4.0-0ea5e9?style=flat-square" alt="Version 3.4.0"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-10b981?style=flat-square" alt="MIT License"></a>
  <img src="https://img.shields.io/badge/static_prompt-~2.6k--5.2k_tokens-8b5cf6?style=flat-square" alt="Measured Static Prompt Size">
  <img src="https://img.shields.io/badge/python-%E2%89%A53.10_stdlib_only-334155?style=flat-square" alt="Python >= 3.10 Stdlib Only">
</p>

<p>
  <a href="./README.md">简体中文</a> · <strong>English</strong> &nbsp;|&nbsp;
  <a href="#why-paper-os">Why Paper OS</a> ·
  <a href="#showcase">Showcase</a> ·
  <a href="#real-trial-anonymized--5-round-audit">Real Trial & Audits</a> ·
  <a href="#quick-install">Quick Install</a> ·
  <a href="#3-minute-quick-demo">3-Min Demo</a> ·
  <a href="#four-zero-dependency-scripts">Stdlib Scripts</a> ·
  <a href="#contact--community">Community</a>
</p>

</div>

> **Built from the ground up for real Chinese & bilingual thesis constraints (GB/T 7714, CNKI exports, Wenjuanxing surveys, and strict university `.docx` templates) — not a translated generic English paper prompt.** Unifies **topic scoping & real DOI/CNKI citation audits → anti-defensive outlining → data profiling, reliability & zero-dependency SVG scientific figures → sectioned drafting with word-count gates → 3-role blind review & 18-pattern scholarly de-AI → zero-format-loss OOXML `.docx` assembly/patching & defense prep** inside a **low-context external state machine** backed by **4 zero-dependency Python (≥ 3.10) scripts**.

---

## Why Paper OS

The hardest part of shipping a defense-ready thesis is never "finding another prompt"—it is **tool fragmentation and context bloat**:

| Pain Point | Fragmented Prompts / Loose Skills | Paper OS |
| :--- | :--- | :--- |
| **Disconnected tools** | Separate prompts for citations, charts, drafting, review, de-AI, and Word formatting drift out of sync | **Single entry point, 6 seamless stages** — start from 0 or **jump in at any stage** |
| **Context explosion** | Giant monolithic rules + single endless chat bloat past 100k+ tokens and lose coherence | **4-layer low-context architecture**: 68-line `SKILL.md` + mutually exclusive stage guides (measured static prompt 11.5–14.1 KB, ~2.6k–5.2k tokens) + external `state.json` + compact script summaries (**design target: 4k–12k tokens/turn**) |
| **Fabricated refs & numbers** | Hallucinated DOIs or invented "+42% gain" claims | **Zero-fabrication rule + script hard gates**: `verify_refs.py` verifies real DOIs read-only; `docx_audit.py` blocks lost or fabricated numbers |
| **Chart pitfalls** | Bare mean bars on small n, pie charts, dual Y-axes, broken CJK glyphs (`□□□`) | **Profile-first + direct stdlib SVG**: `profile_data.py` blocks bad charts & catches survey junk; `render_chart.py` renders 5 publication SVG chart types with zero dependencies |
| **Broken university `.docx` templates** | Markdown → Pandoc round-trip destroys covers, section page numbers, headers & footers | **In-place OOXML Run-level patching** (with pure-stdlib fallback) + sanitized SVG vector embedding (`svgBlip`) + automated structure/number/citation verification |

### Built for Chinese Thesis Constraints

| Common Thesis Pitfall | How Paper OS Blocks or Solves It |
| :--- | :--- |
| **GB/T 7714 author/subtitle/issue formatting errors** | `verify_refs.py` merges Crossref subtitles, normalizes `Family Initials`, preserves issue without volume (`2023(4)`), and keeps `[D]`/`[C]`/`[M]`/`[EB/OL]` fields intact |
| **Chinese papers without DOIs (CNKI / NoteExpress / Zotero)** | `verify_refs.py import-bib` parses `.bib`/`.ris` (UTF-8 / GB18030, with `@string` & LaTeX unescape) offline for missing-field & duplicate checks (explicitly states completeness-only; verify authenticity in CNKI) |
| **Survey platform metadata & privacy leaks** | `profile_data.py` isolates submit time / duration / source / ID / IP / name / email / phone / WeChat columns (zero raw PII in JSON) and detects speeders, straight-lining & duplicate rows |
| **Likert text scales, reverse items & out-of-range values** | Recognizes CJK/English Likert text; `--scale "Dim=Q1,Q2,-Q3"` / `Q3(R)` auto-reverses items, blocks duplicate items & out-of-range values, and exports `--export-dims` (retaining outcome variables) for charts |
| **Small-n bar chart abuse & SVG-to-Word failures** | Intercepts `n < 10` bare bars; `render_chart.py` generates 5 publication SVG chart types and `docx_audit.py embed-svg` sanitizes & embeds them via `svgBlip` + valid PNG fallback |
| **False positives on anonymized `XXX` entities** | Downgrades `XXX` to a non-blocking warning (mutable via `--allow-placeholder XXX`) and exempts `TODO`/`XXX` inside reference titles, while hard-blocking `【待填】`/`【插图】`/`[待核验]` across body, tables, headers & footnotes |
| **Silent number fabrication or cover/ref corruption** | `docx_audit.py verify` locks covers/headings/numbered references/acknowledgements by default and enforces exact data-number conservation (including tables, headers & footnotes, with `1,000 == 1000` equivalence) |
| **Draft falling far short of word quota** | `docx_audit.py word-count` checks `state.json` chapter quotas & `.docx`/`.md` CJK counts (non-greedy handoff stripping, GB18030-safe), alerting when deviation exceeds ±20% |

---

## 6-Stage Lifecycle (Start at 0 or Jump In Anywhere)

<p align="center">
  <img src="./assets/workflow-showcase.jpg" alt="Academic Paper 0-to-1 Craft Workflow from Raw Research and Data Plots to Bound Manuscript" width="100%">
</p>

| Stage | Entry Signal | Mutually Exclusive Reference | Zero-Dependency Script | Artifact |
| :--- | :--- | :--- | :--- | :--- |
| **Stage 1 · Topic & Citations** | Scoping, proposal, DOI verification, GB/T 7714 / APA 7 | [01-research-and-citations.md](./skills/paper-os/references/01-research-and-citations.md) | [verify_refs.py](./skills/paper-os/scripts/verify_refs.py) | `01_topic_and_refs.md` |
| **Stage 2 · Outline & Narrative** | Structure, CER argument chain, anti-defensive story | [02-outline-and-argument.md](./skills/paper-os/references/02-outline-and-argument.md) | — | `02_outline_blueprint.md` |
| **Stage 3 · Data & Figures** | CSV/XLSX profiling, reliability, SVG chart generation, three-line tables | [03-figures-and-tables.md](./skills/paper-os/references/03-figures-and-tables.md) | [profile_data.py](./skills/paper-os/scripts/profile_data.py) + [render_chart.py](./skills/paper-os/scripts/render_chart.py) | `03_figures/` |
| **Stage 4 · Sectioned Drafting** | Chapter-by-chapter writing, voice calibration, bilingual abstract, word-count gate | [04-drafting-and-voice.md](./skills/paper-os/references/04-drafting-and-voice.md) | [docx_audit.py](./skills/paper-os/scripts/docx_audit.py) | `drafts/ch01.md..chXX.md` |
| **Stage 5 · Blind Review & De-AI** | 3-role peer review (incl. Devil's Advocate), 18-pattern scholarly de-AI | [05-review-and-de-ai.md](./skills/paper-os/references/05-review-and-de-ai.md) | [docx_audit.py](./skills/paper-os/scripts/docx_audit.py) | `05_review_report.md` |
| **Stage 6 · Word Final & Defense** | In-place OOXML `.docx` patching, dual verification, 10-slide defense deck & Q&A | [06-docx-and-defense.md](./skills/paper-os/references/06-docx-and-defense.md) | [docx_audit.py](./skills/paper-os/scripts/docx_audit.py) + [verify_refs.py](./skills/paper-os/scripts/verify_refs.py) | `final.docx` + defense kit |

> Full 6-stage walkthrough with verbatim script outputs from repository demo files: [examples/end-to-end-walkthrough.md](./examples/end-to-end-walkthrough.md).

### End-to-End 0→1 Engineering Flowchart (Decision Gates & Rework Loops)

```mermaid
flowchart TD
    Start(["Start: Thesis / Paper / Patch Request"])
    Entry{"Start from 0, or<br/>jump in mid-way?"}
    S1["Stage 1 · Topic & Citations<br/>FINER scoping · verify_refs.py DOI / CNKI audit"]
    G1{"Gate 1: Topic & Refs<br/>User Confirmed?"}
    S2["Stage 2 · Outline & Narrative<br/>3-level outline · CER chain · Anti-defensive story"]
    G2{"Gate 2: Outline & Figures<br/>User Confirmed?"}
    S3["Stage 3 · Data & Figures<br/>profile_data.py Cronbach alpha · render_chart.py SVG"]
    G3{"Survey QC, Sample Basis<br/>& Plot Valid?"}
    State[("External State Machine · paper_workspace/state.json<br/>Persists RQs / key_stats / word quotas / placeholders<br/>Run /compact or start a clean chat at any stage boundary")]
    S4["Stage 4 · Sectioned Drafting<br/>Chapter slices + 200w handoff · docx_audit.py word-count"]
    G4{"Chapter & Total Words<br/>Within ±20% Quota?"}
    S5["Stage 5 · Blind Review & De-AI<br/>3-role review · 18-pattern de-AI · docx_audit.py scan"]
    G5{"Gate 3: Review & De-AI<br/>Direction Confirmed?"}
    S6["Stage 6 · Word Final & Defense<br/>docx_audit.py patch / embed-svg · verify + audit-docx"]
    G6{"Structure / Numbers / Refs<br/>Dual Gate PASS?"}
    Done(["Deliver: final.docx + Audit Checklist + Defense Kit"])

    Start --> Entry
    Entry -->|"Start from 0"| S1
    Entry -.->|"Jump in (SKILL.md 68L router · 1 stage guide)"| State

    S1 --> G1
    G1 -->|"No · Refine"| S1
    G1 -->|"Yes · 01_topic_and_refs.md"| S2

    S2 --> G2
    G2 -->|"No · Restructure"| S2
    G2 -->|"Yes · 02_outline_blueprint.md"| S3

    S3 --> G3
    G3 -->|"No · Clean / Replot"| S3
    G3 -->|"Yes · Save key_stats"| State

    State --> S4
    S4 --> G4
    G4 -->|"No · Expand / Trim"| S4
    G4 -->|"Yes · Clean context"| S5

    S5 --> G5
    G5 -->|"No · Revise draft & re-review"| S5
    G5 -->|"Yes · 05_review_report.md"| S6

    S6 --> G6
    G6 -->|"FAIL (exit 2) · Fix & re-verify"| S6
    G6 -->|"PASS · Zero format loss"| Done

    classDef startEnd fill:#eff6ff,stroke:#0066cc,stroke-width:1.5px,color:#1e3a8a
    classDef stage fill:#ffffff,stroke:#3b82f6,stroke-width:1.5px,color:#0f172a
    classDef gate fill:#fffbeb,stroke:#f59e0b,stroke-width:1.8px,color:#92400e
    classDef stateBus fill:#e0f2fe,stroke:#0284c7,stroke-width:2px,color:#0c4a6e
    classDef finish fill:#dcfce7,stroke:#16a34a,stroke-width:2px,color:#14532d

    class Start startEnd
    class S1,S2,S3,S4,S5,S6 stage
    class Entry,G1,G2,G3,G4,G5,G6 gate
    class State stateBus
    class Done finish
```

---

## Showcase

> **Full 0→1 Simulation Run**: A complete 6-stage simulated undergraduate thesis run (150 synthetic survey rows) caught 100% of injected speeders & straight-liners, computed reverse-scored Cronbach's alpha accurately, reduced Stage 5 de-AI risk score from **`20.0` to `2.0`**, and passed both final OOXML verification and citation audit ([walkthrough](./examples/end-to-end-walkthrough.md) · [synthetic datasets](./examples/data/README.md)).
>
> All 5 scientific figures and 4 terminal cards below are generated live from the **synthetic demo datasets** in [examples/data/](./examples/data/README.md) using the repository's zero-dependency Python stdlib scripts. Every command below can be reproduced verbatim or regenerated in one command via `python scripts/generate_showcase.py`.

### 1. Zero-Dependency Publication SVG Figure Gallery (`render_chart.py`)

No `matplotlib` or `pandas` required — generates clean white-background, spine-trimmed, colorblind-safe (Okabe-Ito / `RdBu_r`) vector SVGs ready for Word, PowerPoint, or LaTeX:

<table>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/figures/fig1_bar_ci95.svg" alt="Bar chart with 95% CI (synthetic demo data)" width="100%">
      <p align="center"><strong>1. Bar Chart + 95% CI Error Bars</strong> (synthetic demo)</p>
    </td>
    <td width="50%" valign="top">
      <img src="./examples/figures/fig2_strip_small_n.svg" alt="Small-sample strip plot with median and IQR (synthetic demo data)" width="100%">
      <p align="center"><strong>2. Small-Sample Strip Plot + Median/IQR</strong> (n=6/group · synthetic demo)</p>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/figures/fig3_line_trend.svg" alt="Multi-series line chart with 95% CI band (synthetic demo data)" width="100%">
      <p align="center"><strong>3. Multi-Series Line + 95% CI Band + Redundant Encoding</strong> (synthetic demo)</p>
    </td>
    <td width="50%" valign="top">
      <img src="./examples/figures/fig4_scatter_ols.svg" alt="Scatter plot with OLS regression and 95% CI (synthetic demo data)" width="100%">
      <p align="center"><strong>4. Scatter + OLS Fit + 95% CI + r/R²/p Annotation</strong> (synthetic demo)</p>
    </td>
  </tr>
</table>

<p align="center">
  <img src="./examples/figures/fig5_heatmap_corr.svg" alt="Lower-triangle correlation heatmap from XLSX (synthetic demo data)" width="76%"><br>
  <strong>5. Lower-Triangle Pearson Correlation Heatmap (RdBu_r + significance stars · rendered directly from <code>.xlsx</code> synthetic demo)</strong>
</p>

<details>
<summary><strong>Click to copy the exact reproduction commands for all 5 figures</strong></summary>

```bash
python skills/paper-os/scripts/render_chart.py bar examples/data/survey_demo.csv --x 购买渠道 --y 复购意愿 --error ci95 --title "不同购买渠道复购意愿对比（95% CI · 模拟数据演示）" --out examples/figures/fig1_bar_ci95.svg
python skills/paper-os/scripts/render_chart.py strip examples/data/experiment_small_n.csv --x 分组 --y 配送耗时 --ylabel "配送耗时（分钟）" --title "小样本分组配送耗时分布（n=6/组 · 模拟数据演示）" --out examples/figures/fig2_strip_small_n.svg
python skills/paper-os/scripts/render_chart.py line examples/data/trend_demo.csv --x 月份 --y 准时履约率 --hue 策略 --error ci95 --ylabel "准时履约率（%）" --title "两类调度策略月度准时履约率趋势（95% CI · 模拟数据演示）" --out examples/figures/fig3_line_trend.svg
python skills/paper-os/scripts/render_chart.py scatter examples/data/survey_demo.csv --x 页面清晰度 --y 复购意愿 --hue 购买渠道 --title "页面清晰度与复购意愿线性关系（OLS + 95% CI · 模拟数据演示）" --out examples/figures/fig4_scatter_ols.svg
python skills/paper-os/scripts/render_chart.py heatmap examples/data/survey_demo.xlsx --cols 界面美观,导航清晰,操作繁琐,履约时效,复购意愿 --title "量表题项与复购意愿相关矩阵（模拟数据演示）" --out examples/figures/fig5_heatmap_corr.svg
```

</details>

### 2. Real Script Terminal Showcase Cards (All 4 Zero-Dependency Scripts)

<table>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/figures/term_profile_data.svg" alt="profile_data.py Apple-style terminal card (synthetic demo)" width="100%">
    </td>
    <td width="50%" valign="top">
      <img src="./examples/figures/term_verify_refs.svg" alt="verify_refs.py Apple-style terminal card" width="100%">
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/figures/term_docx_audit.svg" alt="docx_audit.py Apple-style terminal card (synthetic demo)" width="100%">
    </td>
    <td width="50%" valign="top">
      <img src="./examples/figures/term_render_chart.svg" alt="render_chart.py Apple-style terminal card (synthetic demo)" width="100%">
    </td>
  </tr>
</table>

<details>
<summary><strong>Click to copy exact commands behind all 4 terminal showcase cards</strong></summary>

```bash
# 1. Profile synthetic survey + auto-reverse Cronbach's alpha + speeder/straight-lining guardrails
python skills/paper-os/scripts/profile_data.py examples/data/survey_demo.csv --group 购买渠道 --scale "界面体验=界面美观,导航清晰,-操作繁琐"

# 2. Verify real Crossref DOI (GB/T 7714) & block fabricated DOI with [待核验] (exit 2)
python skills/paper-os/scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 10.9999/fake-doi-000 --style gbt7714

# 3. Verify .docx catching dropped footer, altered figures & 【待填】 while sparing anonymized XXX (exit 2)
python skills/paper-os/scripts/docx_audit.py verify examples/data/demo_orig.docx examples/data/demo_tampered.docx

# 4. Render publication-ready OLS scatter SVG with sample-basis annotation
python skills/paper-os/scripts/render_chart.py scatter examples/data/survey_demo.csv --x 页面清晰度 --y 复购意愿 --hue 购买渠道 --out paper_workspace/demo_scatter.svg
```

</details>

### 3. Scholarly De-AI Before/After Comparison (Stage 5)

<p align="center">
  <img src="./examples/figures/deai_before_after.svg" alt="Before and after scholarly de-AI comparison card" width="100%">
</p>

| Dimension | Before (Template AI Prose) | After (Scholarly Voice) | Automated Gate |
| :--- | :--- | :--- | :--- |
| **Style & Density** | Formulaic theory opener, strawman contrast, copula avoidance, buzzwords & inflated closing | Direct causal prose aligned with empirical findings | Risk score **`24.5 → 0.0`** |
| **Integrity & Layout** | Contains `2025`, `8.4%`, `5.1%` & direct interviewee quote | Exact figures preserved; direct quote skipped by scanner | **Exact number conservation OK · Zero OOXML loss** |

---

## Real Trial (Anonymized) & 5-Round Audit

### 1. Anonymized Real Thesis Trial (Stage 1)

Tested on a real e-commerce survey-based undergraduate thesis (fully anonymized — no title, university, sample count, or date disclosed):

- **Zero fabrication**: Because the topic was already fixed, Paper OS skipped unsolicited title brainstorming, recorded only verified facts in the 4 Socratic scoping questions, and left all 6 unknown fields (word target/deadline, university template, valid sample size, raw dataset, scale structure, Chinese reference base) as explicit `【待填】` placeholders.
- **Data-first alignment warning**: Proposed 3 research questions and explicitly warned not to force conclusions if actual survey dimensions do not align — adjust the RQs instead.
- **Candid FINER assessment (`17 / 25`)**: Pointed out novelty and feasibility bottlenecks directly (*"writable, but success hinges on sample quality rather than prose polish"*).
- **Live citation checks**: Verified SERVQUAL (1985) and E-S-QUAL (2005) via Crossref into GB/T 7714 format, and blocked an intentionally invalid DOI as `NOT_FOUND` (`[待核验]`).

### 2. How We Verify Ourselves (5 Public Adversarial Audits)

Every major improvement was stress-tested, reproduced with TDD tests, and documented in public GitHub issues:

- **[Issue #1](https://github.com/changhe577-svg/paper-os/issues/1)**: 25 bugs from two simulation runs (4 P0) — `.xlsx` parsing, OpenAlex 429 fallback rerank, GB/T 7714 formatting, placeholder blocking, survey quality checks, APA auditing — **25/25 verified**.
- **[Issue #2](https://github.com/changhe577-svg/paper-os/issues/2)**: 8 edge-case & accuracy fixes — anonymized `XXX` handling, removing hardcoded author `mailto`, Python ≥ 3.10 + multi-OS CI matrix, measured static prompt table, reverse-scored `-Q3`, and adding `render_chart.py` — **8/8 verified**.
- **[Issue #3](https://github.com/changhe577-svg/paper-os/issues/3)**: Reproducible synthetic datasets, 5-chart SVG gallery, real terminal showcase cards, 3-minute demo & repository polish.
- **[Issue #4](https://github.com/changhe577-svg/paper-os/issues/4)**: 4 end-to-end stage handoff gaps (`embed-svg`, `--export-dims`, Markdown→template assembly rules, `word-count` quota gate) + 4 scope & consistency refinements.
- **[Issue #7](https://github.com/changhe577-svg/paper-os/issues/7)**: Comprehensive deep audit (**7 P0 + 30 P1 + P2 hardening**) — universal `--out` input-overwrite protection, Zip Bomb limits, SVG script/external-image sanitization, `.xlsx` 1904/`t="n"` dates, missing-sheet/hidden-sheet/merged-cell/formula handling, scale duplicate/out-of-range blocking, SPSS unbiased skewness, zero-leak PII isolation, `scatter`/`line` `clipPath` & gap breaks, expanded repo validator & SHA-pinned 6-node CI (incl. Python 3.13).

Backed by **4 stdlib-only Python (≥ 3.10) scripts (sharing `_common.py`)**, **72 automated regression tests**, **6-node cross-platform CI (Ubuntu Python 3.10 / 3.11 / 3.12 / 3.13 + Windows Python 3.12 + macOS Python 3.12)**, and one-command showcase regeneration (`scripts/generate_showcase.py`).

---

## Low-Context Architecture (CI-Enforced Budget)

Long paper workflows often collapse once context snowballs past 80k–150k tokens. `paper-os` enforces a 4-layer anti-bloat design:

1. **Hard Static Caps (CI-gated)**: Main router [SKILL.md](./skills/paper-os/SKILL.md) stays **≤ 120 lines** (68 lines, 6.6 KB); each stage reference (`01..06`) stays **≤ 160 lines** (4.9–7.5 KB) and loads **mutually exclusively**.
2. **External State Machine (`paper_workspace/state.json`)**: Under 1.5 KB; records stage, RQs, `key_stats`, `target_words`, chapter status, and unresolved placeholders so you can `/compact` or open a fresh session at any stage boundary without carrying prior chat bloat.
3. **Chapter-Sliced Drafting & Isolated Review**: Drafts load only the current chapter outline, a 200-word handoff summary from the prior chapter, and chapter-local citations; blind review and de-AI run in clean contexts.
4. **Compact-First Local Scripts**: Heavy CSV/XLSX math, citation API lookups, SVG figure rendering, and OOXML inspection execute locally in Python, printing concise summaries (≤ 40 lines) while writing full JSON/SVG outputs via `--out`.

### Measured Static Prompt Size & Design Target

| Load Unit | Measured Lines / Cap | Measured UTF-8 Size | Measured Chars | Est. Token Range | Loading Policy |
| :--- | :---: | :---: | :---: | :---: | :--- |
| `SKILL.md` (Router) | 68 / 120 | 6.6 KB | 3,903 | ~1.5k–2.4k | Always loaded |
| `references/01`–`06` (Single Stage) | 51–107 / 160 | 4.9–7.5 KB | 2,254–4,833 | ~1.1k–2.8k | **Mutually exclusive (1 per stage)** |
| **Static Prompt Total / Stage** | **119–175** | **11.5–14.1 KB** | **6,157–8,736** | **~2.6k–5.2k** | Measured static base |
| `state.json` + Script Summary + Single Chapter | — | ~4–12 KB | — | ~1.8k–7.0k | Dynamic working budget (design target: **4k–12k tokens/turn**) |

---

## Four Zero-Dependency Scripts

All tools require **Python ≥ 3.10 standard library only** (no `python-docx`, `pandas`, `matplotlib`, or `requests` required; CI-verified across Ubuntu Python 3.10–3.13 + Windows 3.12 + macOS 3.12). **I/O & Network Scope**: scripts **never modify input files** (all `--out` / `--export-dims` targets reject resolved-path input overwrites and support `--no-clobber`); network access is limited to read-only queries against public Crossref / OpenAlex APIs in `verify_refs.py` (no personal email is sent by default; custom non-official `--api-base` blocks sending `api_key` unless explicitly permitted).

```bash
# 1. Verify DOIs (6x concurrent + 7d local cache; supports gbt7714 / apa7 / ieee / bibtex), CNKI/Zotero .bib/.ris field audit, and .docx citation checks
python skills/paper-os/scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 --style apa7 --mailto you@example.edu
python skills/paper-os/scripts/verify_refs.py import-bib references.ris --style ieee --out paper_workspace/refs_imported.json
python skills/paper-os/scripts/verify_refs.py audit-docx thesis.docx --out paper_workspace/ref_audit.json

# 2. Stream-profile CSV/TSV/XLSX with Cronbach's alpha (-Q3 reverse-scoring) & --export-dims CSV (retaining outcome vars) for direct plotting
python skills/paper-os/scripts/profile_data.py survey.xlsx --group treatment --scale "Satisfaction=Q1,Q2,-Q3" --export-dims paper_workspace/03_figures/dims.csv --out paper_workspace/data_profile.json

# 3. Render publication-ready vector SVG figures (bar / strip / line / scatter / heatmap) with automatic safe downsampling on large scatters
python skills/paper-os/scripts/render_chart.py bar     survey.xlsx --x group --y score --error ci95 --out paper_workspace/03_figures/fig1_bar.svg
python skills/paper-os/scripts/render_chart.py scatter paper_workspace/03_figures/dims.csv --x Quality --y Satisfaction --out paper_workspace/03_figures/fig2_scatter.svg
python skills/paper-os/scripts/render_chart.py heatmap survey.xlsx --cols Q1,Q2,Q3,Q4 --out paper_workspace/03_figures/fig3_corr.svg

# 4. Run-level OOXML patching, sanitized SVG embedding (svgBlip + PNG fallback), word-count quota (±20%), and dual verification
python skills/paper-os/scripts/docx_audit.py patch thesis.docx --edits paper_workspace/edits.json --out thesis_patched.docx
python skills/paper-os/scripts/docx_audit.py embed-svg thesis.docx paper_workspace/03_figures/fig1_bar.svg --replace-marker "【插图：图1】" --caption "Fig 1 Comparison" --out thesis_with_fig.docx
python skills/paper-os/scripts/docx_audit.py word-count paper_workspace/state.json --sync-state
python skills/paper-os/scripts/docx_audit.py verify thesis.docx thesis_final.docx --before paper_workspace/before_audit.json --allow-placeholder XXX
```

---

## Quick Install

### Option 1: Agent Skills CLI (Recommended)
```bash
npx skills add changhe577-svg/paper-os
```

### Option 2: Claude Code Plugin Marketplace
```text
/plugin marketplace add changhe577-svg/paper-os
/plugin install paper-os@paper-os
```

### Option 3: Ask Your AI Agent Directly
```text
Please install this Agent Skill for me: https://github.com/changhe577-svg/paper-os
```

### Option 4: Cross-Platform Safe Installer Scripts (Dry-Run by Default)
<details>
<summary><strong>Windows PowerShell / macOS & Linux Bash commands</strong></summary>

```powershell
# Windows (PowerShell; default target: claude; prunes backups beyond -KeepBackups 5; excludes __pycache__)
git clone https://github.com/changhe577-svg/paper-os.git
cd paper-os
.\scripts\install.ps1 -Target claude
.\scripts\install.ps1 -Target antigravity -Apply
```

```bash
# macOS / Linux (Bash; default target: claude; supports --target claude and --target=claude)
git clone https://github.com/changhe577-svg/paper-os.git
cd paper-os
bash ./scripts/install.sh --target claude
bash ./scripts/install.sh --target claude --apply
```

</details>

### Option 5: Web Chat Zero-Install Edition
Paste [dist/prompt-lite.md](./dist/prompt-lite.md) directly into ChatGPT / Claude / DeepSeek / Kimi web chat.

---

## 3-Minute Quick Demo

Try the full stdlib loop immediately on any machine with Python ≥ 3.10 (zero `pip install` needed):

```bash
# 1. Clone the repository
git clone https://github.com/changhe577-svg/paper-os.git && cd paper-os

# 2. Profile 120 synthetic survey rows with automatic reverse-scored Cronbach's alpha
python skills/paper-os/scripts/profile_data.py examples/data/survey_demo.csv --group 购买渠道 --scale "界面体验=界面美观,导航清晰,-操作繁琐"
# Expected: excludes survey metadata, reports α=0.8412, flags speeders/straight-lining, and suggests chart types

# 3. Render a publication-ready 95% CI vector bar chart (SVG) with zero external libraries
python skills/paper-os/scripts/render_chart.py bar examples/data/survey_demo.csv --x 购买渠道 --y 复购意愿 --error ci95 --out paper_workspace/demo_bar.svg
# Expected: writes paper_workspace/demo_bar.svg (clean white canvas, Okabe-Ito palette, 95% CI bars)

# 4. Verify a real DOI via Crossref (or run the offline .docx verification guardrail below)
python skills/paper-os/scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 --style apa7
# Expected: prints verified Nature AlphaFold citation (Jumper, J., ...) with exit code 0
# (Offline alternative: python skills/paper-os/scripts/docx_audit.py verify examples/data/demo_orig.docx examples/data/demo_tampered.docx)
```

---

## Repository Structure

```text
.
├── README.md / README.en.md                         # Bilingual homepages (feature-equivalent)
├── CHANGELOG.md                                     # Release history
├── CONTRIBUTING.md | SECURITY.md                    # Contribution guide & security policy
├── LICENSE                                          # MIT License
├── .claude-plugin/ | .codex-plugin/ | .cursor-plugin/
├── .github/workflows/validate.yml                   # 6-node CI (Ubuntu 3.10–3.13 + Win/macOS 3.12, SHA-pinned)
├── assets/                                          # Optimized hero/workflow banners & community QR
├── dist/prompt-lite.md                              # Single-file web chat paste edition
├── examples/
│   ├── end-to-end-walkthrough.md                    # Full Stage 1–6 walkthrough using real repo demo files
│   ├── data/                                        # Synthetic demo CSV / XLSX / DOCX datasets
│   └── figures/                                     # 5 SVG charts + 4 Apple-style terminal cards + de-AI card
├── scripts/
│   ├── install.ps1 | install.sh                     # Cross-platform safe installers (aligned defaults & pruning)
│   ├── generate_showcase.py                         # One-command generator for all 5 charts & 4 terminal cards
│   └── validate_repo.py                             # Full repo gate (budget, anchors, contracts, manifests, tests, PII)
├── tests/                                           # 72 stdlib-only regression & invariant tests across 6 suites
└── skills/paper-os/
    ├── SKILL.md                                     # Minimal router protocol (≤ 120 lines)
    ├── references/01..06-*.md                       # 6 mutually exclusive stage guides (each ≤ 160 lines)
    └── scripts/                                     # Shared _common.py + 4 stdlib-only Python (>=3.10) tools
```

---

## Scope, Ethics, Acknowledgements & License

This skill supports structured research planning, statistical visualization hygiene, template-safe `.docx` editing, and scholarly clarity. It strictly forbids fabricating data or references, does not guarantee bypassing third-party detectors, and must never be used to evade institutional AI disclosure policies.

All documentation, demo data, and code in this repository are original MIT-licensed implementations inspired by open-source community practices including `Imbad0202/academic-research-skills`, `Yuan1z0825/nature-skills`, `K-Dense-AI/claude-scientific-writer`, `Adkid-Zephyr/anti-defensive-writing-Skill`, `Haojae/scipilot-figure-skill`, `zLanqing/codex-claude-academic-skills`, `blader/humanizer`, `op7418/Humanizer-zh`, `AIScientists-Dev/academic-humanizer`, and `hardikpandya/stop-slop`.

## Contact & Community

Questions, bug reports, university/journal template requests, or workflow ideas are always welcome:

- **Email**: [changhe577@gmail.com](mailto:changhe577@gmail.com)
- **QQ Community Group**: `paper-os交流群` (Group ID: **`1139023102`**)

<p align="center">
  <img src="./assets/qq-group-qr.jpg" alt="paper-os QQ Community Group QR Code (1139023102)" width="240">
</p>

Released under the [MIT License](./LICENSE).
