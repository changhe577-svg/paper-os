<div align="center">

<img src="./assets/hero-banner.jpg" alt="Paper OS — All-in-One Chinese & Bilingual Academic Paper Agent Skill" width="100%">

<p>
  <a href="https://github.com/changhe577-svg/paper-os/actions/workflows/validate.yml"><img src="https://github.com/changhe577-svg/paper-os/actions/workflows/validate.yml/badge.svg" alt="Validate"></a>
  <a href="./CHANGELOG.md"><img src="https://img.shields.io/badge/version-3.2.0-0ea5e9?style=flat-square" alt="Version 3.2.0"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-10b981?style=flat-square" alt="MIT License"></a>
  <img src="https://img.shields.io/badge/static_prompt-~2.4k--4.7k_tokens-8b5cf6?style=flat-square" alt="Measured Static Prompt Size">
  <img src="https://img.shields.io/badge/python-%E2%89%A53.10_stdlib_only-334155?style=flat-square" alt="Python >= 3.10 Stdlib Only">
</p>

<p>
  <a href="./README.md">简体中文</a> · <strong>English</strong> &nbsp;|&nbsp;
  <a href="#quick-install">Quick Install</a> ·
  <a href="#6-stage-lifecycle">6-Stage Lifecycle</a> ·
  <a href="#low-context-architecture">Low-Context Architecture</a> ·
  <a href="#four-zero-dependency-scripts">Stdlib Scripts</a> ·
  <a href="./examples/end-to-end-walkthrough.md">Walkthrough</a> ·
  <a href="#contact--community">Community</a>
</p>

</div>

> **One unified Agent Skill for writing Chinese & bilingual academic papers from 0 to 1**: combines **topic scoping & real DOI/reference verification (GB/T 7714 & APA 7) → anti-defensive outlining → data profiling & zero-dependency publication SVG figures/three-line tables → sectioned drafting → 3-role blind review & 18-pattern academic de-AI polishing → zero-format-loss OOXML `.docx` patching & defense prep** inside a **low-context external state machine** backed by **4 zero-dependency Python (≥ 3.10) scripts**.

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
| **Stage 4 · Sectioned Drafting** | Chapter-by-chapter writing, voice calibration, bilingual abstract | [04-drafting-and-voice.md](./skills/paper-os/references/04-drafting-and-voice.md) | — | `drafts/ch01.md..chXX.md` |
| **Stage 5 · Blind Review & De-AI** | 3-role peer review (incl. Devil's Advocate), 18-pattern scholarly de-AI | [05-review-and-de-ai.md](./skills/paper-os/references/05-review-and-de-ai.md) | [docx_audit.py](./skills/paper-os/scripts/docx_audit.py) | `05_review_report.md` |
| **Stage 6 · Word Final & Defense** | In-place OOXML `.docx` patching, dual verification, 10-slide defense deck & Q&A | [06-docx-and-defense.md](./skills/paper-os/references/06-docx-and-defense.md) | [docx_audit.py](./skills/paper-os/scripts/docx_audit.py) + [verify_refs.py](./skills/paper-os/scripts/verify_refs.py) | `final.docx` + defense kit |

---

## Low-Context Architecture (CI-Enforced Budget)

Long paper workflows often collapse once context snowballs past 80k–150k tokens. `paper-os` enforces a 4-layer anti-bloat design:

1. **Hard Static Caps (CI-gated)**: Main router [SKILL.md](./skills/paper-os/SKILL.md) stays **≤ 120 lines** (66 lines, 6.5 KB); each stage reference (`01..06`) stays **≤ 160 lines** (4.5–7.3 KB) and loads **mutually exclusively**. Measured single-stage static prompt load is **11.0–13.8 KB (~2.4k–4.7k estimated tokens)**, targeting **4k–12k tokens/turn** including `state.json` and single-chapter working context (varies by tokenizer and chapter length).
2. **External State Machine (`paper_workspace/state.json`)**: Under 1.5 KB; records stage, RQs, chapter status, and unresolved placeholders so you can `/compact` or open a fresh session at any stage boundary without carrying prior chat bloat.
3. **Chapter-Sliced Drafting & Isolated Review**: Drafts load only the current chapter outline, a 200-word handoff summary from the prior chapter, and chapter-local citations; blind review and de-AI run in clean contexts.
4. **Compact-First Local Scripts**: Heavy CSV/XLSX math, citation API lookups, SVG figure rendering, and OOXML inspection execute locally in Python, printing concise summaries (≤ 40 lines) while writing full JSON/SVG outputs via `--out`.

---

## Four Zero-Dependency Scripts

All tools require **Python ≥ 3.10 standard library only** (no `python-docx`, `pandas`, `matplotlib`, or `requests` required; CI-verified across Linux, Windows, macOS and Python 3.10–3.12). **I/O & Network Scope**: scripts **never modify input files** (outputs are written only to explicit `--out` paths); network access is limited to read-only queries against public Crossref / OpenAlex APIs in `verify_refs.py` (no personal email is sent by default; pass your own `--mailto` or `PAPER_OS_MAILTO` for polite-pool priority).

```bash
# 1. Verify DOIs (Crossref), search titles (OpenAlex + Crossref fallback), import CNKI/Zotero .bib/.ris, and audit numeric/APA .docx citations
python skills/paper-os/scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 --style apa7 --mailto you@example.edu
python skills/paper-os/scripts/verify_refs.py import-bib references.ris --style gbt7714 --out paper_workspace/refs_imported.json
python skills/paper-os/scripts/verify_refs.py audit-docx thesis.docx --out paper_workspace/ref_audit.json

# 2. Profile CSV/TSV/XLSX with survey quality checks, Likert scales, Cronbach's alpha (supports -Q3 / Q3(R) reverse-scoring) & chart guardrails
python skills/paper-os/scripts/profile_data.py survey.xlsx --group treatment --scale "Satisfaction=Q1,Q2,-Q3" --scale-range 1-5 --out paper_workspace/data_profile.json

# 3. Render publication-ready vector SVG figures (bar / strip / line / scatter / heatmap) with Okabe-Ito & RdBu_r palettes
python skills/paper-os/scripts/render_chart.py bar     survey.xlsx --x group --y score --error ci95 --out paper_workspace/03_figures/fig1_bar.svg
python skills/paper-os/scripts/render_chart.py scatter survey.xlsx --x latency --y satisfaction --out paper_workspace/03_figures/fig2_scatter.svg
python skills/paper-os/scripts/render_chart.py heatmap survey.xlsx --cols Q1,Q2,Q3,Q4 --out paper_workspace/03_figures/fig3_corr.svg

# 4. Inspect .docx OOXML, enforce default locked sections, content-aligned diff, tiered placeholder checks (--allow-placeholder) & exact number conservation
python skills/paper-os/scripts/docx_audit.py inspect thesis.docx
python skills/paper-os/scripts/docx_audit.py scan thesis.docx --out paper_workspace/before_audit.json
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
