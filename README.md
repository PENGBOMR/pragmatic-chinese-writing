# `pragmatic-chinese-writing` (V1.0)

**Unified Pragmatic Chinese Writing Skill: Academic/Technical Prose & Slide-Deck Scripting (Zero-Dependency Python 3.10+ Toolkit)**  
**务实中文学术/技术长文写作、去 AI 味微创改写与中文 PPT/口播写作审计一体化技能（纯标准库零依赖脚本工具包）**

`pragmatic-chinese-writing` is a standalone Antigravity, Codex, and Claude Code skill that unifies two high-frequency Chinese writing modes under one pragmatic anti-AI philosophy while preserving strict genre-specific quantitative gates:

1. **Mode A — Academic & Pragmatic Prose (`学术与务实长文写作`)**: Empirically calibrated on 7 high-level Chinese empirical and review papers (`50,774` body Chinese characters, `913` sentences, `2,520` comma-clauses) for Chinese journal articles, reviews, theses, monograph chapters, grant proposals, opening reports, and technical/policy feasibility reports. Supports from-scratch drafting and surgical de-AI smoothing of existing `.docx`/`.md`/`.txt` drafts with native Word Track Changes (`<w:del>/<w:ins>`), per-section character-count parity (`<= ±8%` per section, `<= ±5%` total), and Zotero/EndNote/NoteExpress/Mendeley citation-field protection.
2. **Mode B — Pragmatic Chinese PPT & Talk Scripts (`中文 PPT 与口播写作`)**: Built for scientific presentations (group meetings, paper reading, thesis proposals/midterm/final defenses, conference talks, grant reviews) and pragmatic work briefings (solution reviews, milestone retrospectives). Enforces one-assertion-per-slide headlines (`<= 22` chars, explicit S-V-O), strict on-slide text budgets (`35–95` units, hard cap `<= 135`), strict Eye/Ear separation (minimal slide skeleton vs. conversational speaker notes), numeric restraint, and deterministic auditing on both Markdown drafts and real `.pptx` files with zero external packages.

---

## 核心规范与工程能力 / Key Capabilities

- **Shared Pragmatic Anti-AI Core, Separate Genre Gates (同源反虚浮，分体裁控标尺)**: Both modes protect standard scientific terminology (`土壤呼吸`, `感热通量`, `交叉验证`, `空间异质性`, `系统误差`, etc.) while blocking AI filler clichés, corporate/internet jargon (`赋能`, `抓手`, `闭环`, `颗粒度`), bureaucratic filler, inflated literary verbs, prose em-dash insertions (`——`), concept-quote abuse, and internal code/underscore identifier leaks (`model_run_v2`, `wind_dir_raw`, `R_n`). Mode A respects academic sentence rhythm (comma-clause median `20` chars, tiered light verbs `<= 8.0/1k`) while Mode B enforces 3-second scannability (`<= 135` units/slide, `0` quotes, talk-time `180–210` chars/min).
- **8 Situational Academic Playbooks + 7 PPT Deck Blueprints**: Covers exactly what to say—and what never to say—across 8 academic prose situations (opening with hard scale/controversy, fair critique of prior work, explaining formulas with failure boundaries, structured results, honest error-direction limitations, justifying excluded indicators, 4-ledger policy/cost analysis, grounded conclusions) and 7 presentation scenarios with 6 standard slide layouts.
- **100% Zero-Dependency Python 3.10+ Standard Library Toolkit**:
  - `chinese_academic_audit.py`: Deterministic Mode A prose style, clause-rhythm, diction, and `--before` section-parity auditor for `.docx`, `.md`, `.txt`, and `--text`.
  - `chinese_track_changes.py`: Zero-dependency native Word OOXML `<w:del>/<w:ins>` phrase-scale redliner with citation-field/bibliography/style/numeric protection and automatic rollback, plus Markdown/HTML diff and `parity`/`verify` subcommands.
  - `chinese_ppt_audit.py`: Dual-input Mode B auditor for Markdown slide scripts and `.pptx` decks, featuring a pure-stdlib `zipfile` + `xml.etree.ElementTree` `.pptx` reader (extracting slide titles, bodies, tables, and linked speaker notes without requiring `python-pptx`, while seamlessly supporting `python-pptx` when present) plus `--json` and `--json-out`.

---

## 仓库结构 / Repository Structure

```text
pragmatic-chinese-writing/
├── SKILL.md                                     # Dual-mode router, shared redlines, Mode A & B 5-stage workflows
├── README.md                                    # Bilingual overview, CLI guide, installation, ecosystem map
├── LICENSE                                      # MIT License
├── .gitignore                                   # Python, OS, and Office temp-file ignores
├── .gitattributes                               # Cross-platform LF line endings & binary asset markers
├── .github/workflows/ci.yml                     # Multi-OS (Ubuntu + Windows) Python 3.11/3.12 zero-dependency CI
├── agents/
│   └── openai.yaml                              # Codex / Agent UI metadata
├── references/
│   ├── prose_situational_playbook.md            # Mode A: 8 academic writing situations & AI vs pragmatic contrasts
│   ├── prose_diction_and_rhythm.md              # Mode A: 50,774-char benchmarks, banlists, light-verb tiers, whitelist
│   ├── ppt_deck_blueprints.md                   # Mode B: 7 academic/work deck blueprints & 6 slide layout budgets
│   ├── ppt_anti_bloat_and_plain_chinese.md      # Mode B: anti-jargon tables, S-V-O rules & synthetic Pairs A–I
│   └── ppt_slide_and_script_patterns.md         # Mode B: Eye/Ear split, S-V-O headline formulas & natural transitions
├── scripts/
│   ├── chinese_academic_audit.py                # Mode A: deterministic .docx/.md/.txt prose & parity auditor
│   ├── chinese_track_changes.py                 # Mode A: zero-dependency Word OOXML track-changes & protection engine
│   └── chinese_ppt_audit.py                     # Mode B: zero-dependency .pptx & Markdown slide/script auditor
└── tests/
    └── test_pragmatic_chinese_writing.py        # Zero-dependency end-to-end test suite (Mode A, Mode B, hygiene)
```

Direct links: [SKILL.md](./SKILL.md) · [prose_situational_playbook.md](./references/prose_situational_playbook.md) · [prose_diction_and_rhythm.md](./references/prose_diction_and_rhythm.md) · [ppt_deck_blueprints.md](./references/ppt_deck_blueprints.md) · [ppt_anti_bloat_and_plain_chinese.md](./references/ppt_anti_bloat_and_plain_chinese.md) · [ppt_slide_and_script_patterns.md](./references/ppt_slide_and_script_patterns.md) · [chinese_academic_audit.py](./scripts/chinese_academic_audit.py) · [chinese_track_changes.py](./scripts/chinese_track_changes.py) · [chinese_ppt_audit.py](./scripts/chinese_ppt_audit.py) · [test_pragmatic_chinese_writing.py](./tests/test_pragmatic_chinese_writing.py) · [openai.yaml](./agents/openai.yaml) · [LICENSE](./LICENSE)

---

## 命令行用法 / CLI Usage (Zero Third-Party Dependencies, Python 3.10+)

### 1. Mode A — Audit Chinese Academic/Technical Prose / 审计中文长文语体与分节字数

```bash
# Audit a manuscript or draft (.docx / .md / .txt; mode: empirical | review | proposal)
python -B scripts/chinese_academic_audit.py draft.md --mode empirical

# Audit a revised draft against the original to verify per-section parity (<= ±8% section, <= ±5% total)
python -B scripts/chinese_academic_audit.py revised.docx --mode empirical --before original.docx --json-out audit_prose.json

# Audit pasted Chinese prose directly
python -B scripts/chinese_academic_audit.py --text "河口湿地承接了流域近35%的入海氮负荷。" --mode empirical
```

### 2. Mode A — Protected Surgical Word Track Changes & Diff / Word 原生修订与引文格式保护

```bash
# Apply phrase-scale native Word Track Changes (<w:del>/<w:ins>) + auto-verify styles, citations, refs & numbers
python -B scripts/chinese_track_changes.py docx source.docx edits.json \
    --tracked source_tracked.docx --clean source_clean.docx --author "Pragmatic Chinese Editor"

# Generate phrase-level Markdown/HTML diff + per-section parity table
python -B scripts/chinese_track_changes.py text before.md after.md --out diff_tracked.md

# Standalone parity check or independent DOCX protection verification
python -B scripts/chinese_track_changes.py parity before.docx after.docx --json
python -B scripts/chinese_track_changes.py verify source.docx source_tracked.docx --tracked --clean source_clean.docx
```

### 3. Mode B — Audit Chinese PPT Markdown or `.pptx` Decks / 审计中文 PPT 文案与幻灯片文件

```bash
# Audit a Markdown slide script or real PowerPoint (.pptx) deck (pure-stdlib .pptx reader included)
python -B scripts/chinese_ppt_audit.py slides_draft.md
python -B scripts/chinese_ppt_audit.py presentation.pptx --json-out audit_ppt.json

# Audit inline slide Markdown directly (bash ANSI-C quoting passes real newlines; or pipe via stdin)
python -B scripts/chinese_ppt_audit.py --text $'## Slide 1 | [封面]\n### 标题\n某北方灌区蒸散观测进展' --json
```

Exit codes:
- `chinese_academic_audit.py`: `0` for `READY` / `PASS_WITH_WARNINGS` (`FAIL=0`); `1` for `FAIL` (`FAIL>0`).
- `chinese_ppt_audit.py`: `0` for `PASS` / `PASS_WITH_WARNINGS` (`FAIL=0, WARN<3`); `1` for `REVISE` (`FAIL>0` or `WARN>=3`).
- `chinese_track_changes.py`: `0` on `PASS`; `1` on `parity` `FAIL`; `2` on `verify` `BLOCK` or `TrackChangeError`/validation error; `3` when `docx --on-unsafe query` skips unsafe edits.

### 4. Run Self-Test Suite / 运行零依赖自动化自检

```bash
python -B tests/test_pragmatic_chinese_writing.py
```

---

## 安装方式 / Installation

```bash
# Antigravity
git clone https://github.com/PENGBOMR/pragmatic-chinese-writing.git ~/.gemini/config/skills/pragmatic-chinese-writing

# Codex
git clone https://github.com/PENGBOMR/pragmatic-chinese-writing.git ~/.codex/skills/pragmatic-chinese-writing

# Shared agents directory
git clone https://github.com/PENGBOMR/pragmatic-chinese-writing.git ~/.agents/skills/pragmatic-chinese-writing
```

---

## 技能生态分工 / Ecosystem Division of Labor

| Skill | Core Scope (核心职责) | When to Hand Off (边界与衔接) |
|---|---|---|
| **`pragmatic-chinese-writing`** *(This Repo)* | Unified Chinese academic/pragmatic prose (Mode A: drafting, de-AI smoothing, protected Word Track Changes) & Chinese PPT/talk scripts (Mode B: deck blueprints, Eye/Ear separation, `.pptx`/MD auditing). | Owns Chinese prose style and Chinese presentation scripting; delegates English prose, hard Word layout formatting, and journal correspondence below. |
| **`human-plain-scientific-writing`** | Plain-English smoothing and drafting of **English** scientific manuscripts with strict per-section word parity and citation-field protection. | Use for English manuscript drafting or plain-language smoothing; do not use for Chinese prose or PPT decks. |
| **`bopeng-manuscript-formatting-and-rules`** | Hard Word manuscript layout (Times New Roman, three-line tables, OMML equations, APA 7 references, IMRaD floors). | Use for strict manuscript typesetting and formatting; does not rewrite Chinese prose style. |
| **`bopeng-coverletter-and-response`** | Initial Submission Cover Letters, Revision Cover Letters (Tiers 1–3), and blue-black Word Responses to Reviewers. | Use for journal correspondence and blue-black `.docx` rebuttal production. |
| **`calibrated-scientific-defense`** | Pre-submission claim-boundary testing, peer-review triage, and major-revision anti-accretion discipline. | Use for revision strategy, pushback calibration, and preventing defensive bloat during major revision. |
| **`scientific-editage-style`** | Mechanical Editage-style word-boundary copyediting (`COARSE`/`FINE`) on existing English `.docx` manuscripts. | Use strictly for protected mechanical English copyediting; never mix with drafting. |

---

## Privacy & License

All examples, contrast pairs, blueprints, and test fixtures in this repository are **100% synthetic** and contain zero personal paths, author identities, emails, private code identifiers, or unpublished research data. Released under the [MIT License](./LICENSE).
