<div align="center">

<img src="./assets/hero-banner.jpg" alt="Paper OS — All-in-One Chinese & Bilingual Academic Paper Agent Skill" width="100%">

<p>
  <a href="https://github.com/changhe577-svg/paper-os/actions/workflows/validate.yml"><img src="https://github.com/changhe577-svg/paper-os/actions/workflows/validate.yml/badge.svg" alt="Validate"></a>
  <a href="./CHANGELOG.md"><img src="https://img.shields.io/badge/version-3.3.0-0ea5e9?style=flat-square" alt="Version 3.3.0"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-10b981?style=flat-square" alt="MIT License"></a>
  <img src="https://img.shields.io/badge/static_prompt-~2.5k--5.3k_tokens-8b5cf6?style=flat-square" alt="Measured Static Prompt Size">
  <img src="https://img.shields.io/badge/python-%E2%89%A53.10_stdlib_only-334155?style=flat-square" alt="Python >= 3.10 Stdlib Only">
</p>

<p>
  <a href="./README.md">简体中文</a> · <strong>English</strong> &nbsp;|&nbsp;
  <a href="#built-for-chinese-thesis-constraints">Why Paper OS</a> ·
  <a href="#showcase">Showcase</a> ·
  <a href="#real-trial-anonymized--4-round-audit">Real Trial & Audits</a> ·
  <a href="#quick-install">Quick Install</a> ·
  <a href="#3-minute-quick-demo">3-Min Demo</a> ·
  <a href="#four-zero-dependency-scripts">Stdlib Scripts</a> ·
  <a href="#contact--community">Community</a>
</p>

</div>

> **Built from the ground up for real Chinese & bilingual thesis constraints (GB/T 7714, CNKI exports, Wenjuanxing surveys, and strict university `.docx` templates) — not a translated generic English paper prompt.** Unifies **topic scoping & real DOI/CNKI citation audits → anti-defensive outlining → data profiling, reliability & zero-dependency SVG scientific figures → sectioned drafting with word-count gates → 3-role blind review & 18-pattern scholarly de-AI → zero-format-loss OOXML `.docx` assembly/patching & defense prep** inside a **low-context external state machine** backed by **4 zero-dependency Python (≥ 3.10) scripts**.

---

## Built for Chinese Thesis Constraints

| Common Thesis Pitfall | How Paper OS Blocks or Solves It |
| :--- | :--- |
| **GB/T 7714 author/subtitle/issue formatting errors** | `verify_refs.py` merges Crossref subtitles, normalizes `Family Initials`, and preserves issue numbers without volume (`2023(4)`) |
| **Chinese papers without DOIs (CNKI / NoteExpress / Zotero)** | `verify_refs.py import-bib` parses `.bib`/`.ris` (UTF-8 / GB18030) offline for missing-field & duplicate checks (explicitly states completeness-only; verify authenticity in CNKI) |
| **Survey platform metadata & IP privacy leaks** | `profile_data.py` isolates submit time / duration / source / ID columns, flags IP/privacy columns for removal, and detects speeders, straight-lining & duplicate rows |
| **Likert text scales & reverse-scored items** | Recognizes Chinese/English Likert text scales; `--scale "Dim=Q1,Q2,-Q3"` / `Q3(R)` auto-reverses items for Cronbach's alpha/CITC and exports `--export-dims` CSV directly for charts |
| **Small-n bar chart abuse & SVG-to-Word failures** | Intercepts `n < 10` bare bars; `render_chart.py` generates 5 publication SVG chart types and `docx_audit.py embed-svg` embeds them into `.docx` via `svgBlip` + valid PNG fallback |
| **False positives on anonymized `XXX` entities** | Downgrades `XXX` to a non-blocking warning (mutable via `--allow-placeholder XXX`) and exempts `TODO`/`XXX` inside reference titles, while hard-blocking `【待填】`/`[待核验]` |
| **Silent number fabrication or cover/ref corruption** | `docx_audit.py verify` locks covers/headings/references/acknowledgements by default and enforces exact data-number conservation |
| **Draft falling far short of word quota** | `docx_audit.py word-count` checks `state.json` chapter quotas & `.docx` body CJK count, raising alerts when deviation exceeds ±20% |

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

---

## Showcase

> **Full 0→1 Simulation Run**: A complete 6-stage simulated undergraduate thesis run (150 synthetic survey rows) caught 100% of injected speeders & straight-liners, computed reverse-scored Cronbach's alpha accurately, reduced Stage 5 de-AI risk score from **`20.0` to `2.0`**, and passed both final OOXML verification and citation audit ([walkthrough](./examples/end-to-end-walkthrough.md) · [synthetic datasets](./examples/data/README.md)).
>
> All 5 scientific figures and 4 terminal cards below are generated live from the **synthetic demo datasets** in [examples/data/](./examples/data/README.md) using the repository's zero-dependency Python stdlib scripts. Every command below can be copied and reproduced verbatim on a fresh clone.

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

## Real Trial (Anonymized) & 4-Round Audit

### 1. Anonymized Real Thesis Trial (Stage 1)

Tested on a real e-commerce survey-based undergraduate thesis (fully anonymized — no title, university, sample count, or date disclosed):

- **Zero fabrication**: Because the topic was already fixed, Paper OS skipped unsolicited title brainstorming, recorded only verified facts in the 4 Socratic scoping questions, and left all 6 unknown fields (word target/deadline, university template, valid sample size, raw dataset, scale structure, Chinese reference base) as explicit `【待填】` placeholders.
- **Data-first alignment warning**: Proposed 3 research questions and explicitly warned not to force conclusions if actual survey dimensions do not align — adjust the RQs instead.
- **Candid FINER assessment (`17 / 25`)**: Pointed out novelty and feasibility bottlenecks directly (*"writable, but success hinges on sample quality rather than prose polish"*).
- **Live citation checks**: Verified SERVQUAL (1985) and E-S-QUAL (2005) via Crossref into GB/T 7714 format, and blocked an intentionally invalid DOI as `NOT_FOUND` (`[待核验]`).

### 2. How We Verify Ourselves (4 Public Adversarial Audits)

Every major improvement was stress-tested, reproduced with TDD tests, and signed off in public GitHub issues:

- **[Issue #1](https://github.com/changhe577-svg/paper-os/issues/1)**: 25 bugs from two simulation runs (4 P0) — `.xlsx` parsing, OpenAlex 429 fallback rerank, GB/T 7714 formatting, placeholder blocking, survey quality checks, APA auditing — **25/25 verified**.
- **[Issue #2](https://github.com/changhe577-svg/paper-os/issues/2)**: 8 edge-case & accuracy fixes — anonymized `XXX` handling, removing hardcoded author `mailto`, Python ≥ 3.10 + 5-node CI matrix, measured static prompt table, reverse-scored `-Q3`, and adding `render_chart.py` — **8/8 verified**.
- **[Issue #3](https://github.com/changhe577-svg/paper-os/issues/3)**: Reproducible synthetic datasets, 5-chart SVG gallery, real terminal showcase cards, 3-minute demo & repository polish.
- **[Issue #4](https://github.com/changhe577-svg/paper-os/issues/4)**: 4 end-to-end stage handoff gaps (`embed-svg`, `--export-dims`, Markdown→template assembly rules, `word-count` quota gate) + 4 scope & consistency refinements.

Backed by **4 stdlib-only Python (≥ 3.10) scripts**, **49+ automated regression tests**, **Linux / Windows / macOS × Python 3.10–3.12 CI**, and verbatim reproducible showcase commands.

---

## Low-Context Architecture (CI-Enforced Budget)

Long paper workflows often collapse once context snowballs past 80k–150k tokens. `paper-os` enforces a 4-layer anti-bloat design:

1. **Hard Static Caps (CI-gated)**: Main router [SKILL.md](./skills/paper-os/SKILL.md) stays **≤ 120 lines** (68 lines, 6.7 KB); each stage reference (`01..06`) stays **≤ 160 lines** (5.0–8.8 KB) and loads **mutually exclusively**. Measured single-stage static prompt load is **11.7–15.5 KB (~2.5k–5.3k estimated tokens)**, targeting **4k–12k tokens/turn** including `state.json` (with `key_stats` & `target_words`) and single-chapter working context (varies by tokenizer and chapter length).
2. **External State Machine (`paper_workspace/state.json`)**: Under 1.5 KB; records stage, RQs, chapter status, and unresolved placeholders so you can `/compact` or open a fresh session at any stage boundary without carrying prior chat bloat.
3. **Chapter-Sliced Drafting & Isolated Review**: Drafts load only the current chapter outline, a 200-word handoff summary from the prior chapter, and chapter-local citations; blind review and de-AI run in clean contexts.
4. **Compact-First Local Scripts**: Heavy CSV/XLSX math, citation API lookups, SVG figure rendering, and OOXML inspection execute locally in Python, printing concise summaries (≤ 40 lines) while writing full JSON/SVG outputs via `--out`.

---

## Four Zero-Dependency Scripts

All tools require **Python ≥ 3.10 standard library only** (no `python-docx`, `pandas`, `matplotlib`, or `requests` required; CI-verified across Linux, Windows, macOS and Python 3.10–3.12). **I/O & Network Scope**: scripts **never modify input files** (outputs are written only to explicit `--out` paths); network access is limited to read-only queries against public Crossref / OpenAlex APIs in `verify_refs.py` (no personal email is sent by default; pass your own `--mailto` or `PAPER_OS_MAILTO` for polite-pool priority).

```bash
# 1. Verify DOIs (Crossref), exact-title lookup (search-title), CNKI/Zotero .bib/.ris field audit (import-bib; completeness only), and .docx citation checks
python skills/paper-os/scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 --style apa7 --mailto you@example.edu
python skills/paper-os/scripts/verify_refs.py import-bib references.ris --style gbt7714 --out paper_workspace/refs_imported.json
python skills/paper-os/scripts/verify_refs.py audit-docx thesis.docx --out paper_workspace/ref_audit.json

# 2. Profile CSV/TSV/XLSX with Cronbach's alpha (-Q3 reverse-scoring) & --export-dims CSV for direct plotting
python skills/paper-os/scripts/profile_data.py survey.xlsx --group treatment --scale "Satisfaction=Q1,Q2,-Q3" --export-dims paper_workspace/03_figures/dims.csv --out paper_workspace/data_profile.json

# 3. Render publication-ready vector SVG figures (bar / strip / line / scatter / heatmap) with explicit sample-basis annotations
python skills/paper-os/scripts/render_chart.py bar     survey.xlsx --x group --y score --error ci95 --out paper_workspace/03_figures/fig1_bar.svg
python skills/paper-os/scripts/render_chart.py scatter paper_workspace/03_figures/dims.csv --x Quality --y Satisfaction --out paper_workspace/03_figures/fig2_scatter.svg
python skills/paper-os/scripts/render_chart.py heatmap survey.xlsx --cols Q1,Q2,Q3,Q4 --out paper_workspace/03_figures/fig3_corr.svg

# 4. Embed SVG into .docx (svgBlip + PNG fallback), enforce word-count quota (±20%), and run dual verification
python skills/paper-os/scripts/docx_audit.py embed-svg thesis.docx paper_workspace/03_figures/fig1_bar.svg --replace-marker "【插图：图1】" --caption "Fig 1 Comparison" --out thesis_with_fig.docx
python skills/paper-os/scripts/docx_audit.py word-count paper_workspace/state.json --sync-state
python skills/paper-os/scripts/docx_audit.py verify thesis.docx thesis_final.docx --before paper_workspace/before_audit.json --allow-placeholder XXX
```

---

## Quick Install

```bash
# Option 1: Agent Skills CLI (recommended)
npx skills add changhe577-svg/paper-os

# Option 2: Claude Code Plugin Marketplace
# /plugin marketplace add changhe577-svg/paper-os
# /plugin install paper-os@paper-os
```

- **Windows / macOS / Linux safe scripts** (dry-run by default): `.\scripts\install.ps1 -Target antigravity -Apply` or `bash ./scripts/install.sh --target=claude --apply`.
- **Web Chat paste-ready edition** (no CLI needed): copy [dist/prompt-lite.md](./dist/prompt-lite.md).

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
# Expected: prints verified Nature AlphaFold citation with exit code 0
# (Offline alternative: python skills/paper-os/scripts/docx_audit.py verify examples/data/demo_orig.docx examples/data/demo_tampered.docx)
```

---

## Contact & Community

Questions, bug reports, university/journal template requests, or workflow ideas are always welcome:

- **Email**: [changhe577@gmail.com](mailto:changhe577@gmail.com)
- **QQ Community Group**: `paper-os交流群` (Group ID: **`1139023102`**)

<p align="center">
  <img src="./assets/qq-group-qr.jpg" alt="paper-os QQ Community Group QR Code (1139023102)" width="240">
</p>

## Scope, Ethics & License

This skill supports structured research planning, statistical visualization hygiene, template-safe `.docx` editing, and scholarly clarity. It strictly forbids fabricating data or references, does not guarantee bypassing third-party detectors, and must never be used to evade institutional AI disclosure policies.

Released under the [MIT License](./LICENSE).
