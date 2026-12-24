<div align="center">

<img src="./assets/banner.svg" alt="Zero-Format-Loss DOCX — Surgical OOXML .docx Editing & Layered Chinese/Academic De-AI Writing Skill" width="100%">

<p>
  <a href="https://github.com/changhe577-svg/personal-agent-skills/actions/workflows/validate.yml"><img src="https://github.com/changhe577-svg/personal-agent-skills/actions/workflows/validate.yml/badge.svg" alt="Validate"></a>
  <a href="./CHANGELOG.md"><img src="https://img.shields.io/badge/version-2.0.0-0ea5e9?style=flat-square" alt="Version 2.0.0"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-10b981?style=flat-square" alt="MIT License"></a>
  <img src="https://img.shields.io/badge/python-stdlib_only-6366f1?style=flat-square" alt="Python Stdlib Only">
  <img src="https://img.shields.io/badge/works_with-Claude_Code_%7C_Codex_%7C_Cursor_%7C_Antigravity-1e293b?style=flat-square" alt="Compatible Agents">
</p>

<p>
  <a href="./README.md">简体中文</a> · <strong>English</strong> &nbsp;|&nbsp;
  <a href="#quick-install">Quick Install</a> ·
  <a href="#before--after">Before &amp; After</a> ·
  <a href="#why-this-skill">Why This Skill</a> ·
  <a href="#zero-dependency-audit-cli">Audit CLI</a> ·
  <a href="./examples/before-after.md">Examples</a>
</p>

</div>

> **An Agent Skill purpose-built for Chinese academic & professional Word (`.docx`) documents**: strips mechanical AI tells and translationese via **18 layered patterns + 3 register profiles**, edits paragraphs **in-place at the OOXML run level** without breaking templates, and ships a **zero-dependency Python audit/verification CLI** that guards document structure and enforces **zero fabricated numbers**.

---

## Before & After

<p align="center">
  <img src="./assets/before-after.svg" alt="Before and After comparison showing de-AI rewriting with OOXML format preservation and number conservation" width="100%">
</p>

See [examples/before-after.md](./examples/before-after.md) for additional Chinese academic, lab report, zero-fabrication boundary, and keep-untouched cases along with real CLI outputs.

---

## Why This Skill

Most popular humanizer skills target English blog posts or plain Markdown. Running them on real Chinese theses or formatted `.docx` reports usually triggers three failure modes: **broken Word layouts, casualized academic voice, and hallucinated statistics inserted to sound "specific."**

| Dimension | Generic Plain-Text Humanizers | Zero-Format-Loss DOCX |
| :--- | :--- | :--- |
| **Word Template Integrity** | Often round-trips via Markdown/Pandoc, breaking cover pages, section breaks, headers, footers, and tables | **In-place OOXML run-level editing** preserving images, equations, field codes, footnotes, and run styling; includes a pure-stdlib fallback when `python-docx` is absent |
| **Fact & Number Safety** | Frequently invents concrete metrics or examples to replace vague prose | **Strict information conservation + automated number diffing**: lifts existing numbers forward, flags missing evidence as `[材料稀薄]`, and fails verification on any dropped or invented number |
| **Scholarly Register** | Strips valid hedging and passive voice or injects conversational punchlines | **3-register routing (Academic / Lab Report / Business Proposal) + anti-over-editing guardrails** preserving calibrated hedging, technical terms, and direct quotes |
| **Chinese Academic Tells** | Focuses on English buzzwords while missing Chinese structural templates | **5 dimensions, 18 Chinese/academic patterns**: theory-first openers, boilerplate closers, strawman contrasts, copula avoidance, 5 empirical translationese structures, and dirty Markdown residue |
| **Verification** | Subjective "done" claim with no checks | **Zero-dependency Python CLI** (`inspect` / `scan` / `verify`) exiting `0` on full pass and `2` on structural, hygiene, or number-conservation violations |

---

## Quick Install

### Option 1: Agent Skills CLI (Recommended)

```bash
npx skills add changhe577-svg/personal-agent-skills
```

### Option 2: Claude Code Plugin Marketplace

```text
/plugin marketplace add changhe577-svg/personal-agent-skills
/plugin install zero-format-loss-docx@zero-format-loss-docx
```

### Option 3: Ask Your Agent Directly

```text
Install this Agent Skill for me: https://github.com/changhe577-svg/personal-agent-skills
```

### Option 4: Cross-Platform Safe Installer Scripts (Dry-Run by Default)

```powershell
# Windows (PowerShell)
git clone https://github.com/changhe577-svg/personal-agent-skills.git
cd personal-agent-skills
.\scripts\install.ps1 -Target antigravity          # read-only preview
.\scripts\install.ps1 -Target antigravity -Apply   # apply install (antigravity | claude | codex | cursor | all)
```

```bash
# macOS / Linux (Bash)
git clone https://github.com/changhe577-svg/personal-agent-skills.git
cd personal-agent-skills
bash ./scripts/install.sh --target=claude          # read-only preview
bash ./scripts/install.sh --target=claude --apply  # apply install
```

### Option 5: Web Chat Paste-Ready Edition (No CLI Needed)

Copy [dist/prompt-lite.md](./dist/prompt-lite.md) directly into any web chat interface (ChatGPT, Claude, DeepSeek, Kimi) for plain-text Chinese de-AI editing.

---

## Zero-Dependency Audit CLI

[docx_audit.py](./skills/zero-format-loss-docx/scripts/docx_audit.py) uses **Python 3 standard library only** (`zipfile`, `xml.etree.ElementTree`, `re`, `json`) and never modifies input files:

```bash
# 1. Read-only structural inspection (sections, headers/footers, page fields, tables, media, comments, paragraph indices)
python skills/zero-format-loss-docx/scripts/docx_audit.py inspect thesis.docx

# 2. Paragraph-level AI tell & hygiene scan (skips direct quotes and References automatically)
python skills/zero-format-loss-docx/scripts/docx_audit.py scan thesis.docx --json > before.json

# 3. Post-edit dual verification (structure zero-loss + locked paragraphs + clean hygiene + exact number conservation)
python skills/zero-format-loss-docx/scripts/docx_audit.py verify thesis.docx thesis_final.docx --before before.json --allowed-paragraphs 2-15
```

- Exit `0`: all structural, hygiene, locked-paragraph, and number-conservation checks passed.
- Exit `2`: blocking issue detected (e.g., deleted header/footer/page field, lost protected node, out-of-scope edit, residual comment/Markdown, or lost/invented numeric token).

---

## Architecture (Progressive Disclosure)

- **[SKILL.md](./skills/zero-format-loss-docx/SKILL.md)** — Core orchestration: prompt-injection defense, 4-level conflict arbitration, 3-register matrix, anti-over-editing redlines, 5-step loop (supports both `.docx` and plain-text/Markdown inputs), and a 60-point 6-dimension quality scorecard (rework threshold < 48).
- **[references/de-ai-patterns.md](./skills/zero-format-loss-docx/references/de-ai-patterns.md)** — 18 layered patterns across 5 dimensions, each with `Before / After / Keep` triads and a register intensity table.
- **[references/ooxml-editing.md](./skills/zero-format-loss-docx/references/ooxml-editing.md)** — Run-level in-place patching guide for both `python-docx` and pure-stdlib XML fallback, report-to-paragraph mapping SOP, and comment/track-change cleanup.
- **[scripts/docx_audit.py](./skills/zero-format-loss-docx/scripts/docx_audit.py)** — Standalone read-only inspector, scanner, and dual verifier.

---

## Scope & Ethics

This skill is an editing and format-preservation workflow designed to improve clarity, remove repetitive AI phrasing, and safeguard Word templates and empirical data. It is **not** an authorship detector, makes no guarantee about third-party AI detectors, and must not be used to fabricate data, forge citations, or evade institutional disclosure policies.

## License

Released under the [MIT License](./LICENSE).
