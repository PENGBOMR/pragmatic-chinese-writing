#!/usr/bin/env python3
"""
Deterministic Pragmatic Chinese PPT Writing Auditor (Mode B of pragmatic-chinese-writing, V1.0).

Pure Python 3.10+ standard library only (zero required third-party dependencies).
Supports both:
  1. Markdown / plain-text slide scripts (## Slide N | [页类型], ### 结论标题, ### 页内要点, ### 图表与视觉承载, ### 演讲备注)
  2. Real PowerPoint (.pptx) decks via optional python-pptx OR built-in pure-stdlib OOXML fallback
     (zipfile + xml.etree.ElementTree: slide order, title/body/table extraction, and speaker notes)

Hard FAIL gates enforce:
  - Slide text restraint (no Word-doc text walls >135 units; bullets <=6; single line <=36 units)
  - Explicit S-V-O assertion titles (no empty label titles like 研究背景/数据/RESULT 1; no verbless noun-stack titles; title <=26 units)
  - Plain everyday verbs/nouns with scientific terminology preserved (ban obscure literary verbs/nouns, nominalized weak verbs like 进行估算/实现反演, awkward translationese syntax, tangled >=3-connector logic sentences, long pre-verb subject stacks, and bloated preposition openers)
  - Numeric restraint (no >=8-number dump slides or >=4-number dump bullets)
  - Zero concept quotes ("" / “” / 「」 / '') and zero dashes (—— / — / -- / spaced parenthetical dash)
  - Zero AI translationese, corporate jargon (赋能/抓手/闭环/颗粒度), bureaucratic filler, coined hyphen chains, or nested modifier monsters
  - Zero underscore code identifiers/subscripts, internal workflow/option/version codes, or opaque short-code soup

Usage:
    python chinese_ppt_audit.py <deck.pptx_or_draft.md> [--json] [--json-out report.json]
    python chinese_ppt_audit.py --text "Paste Chinese slide markdown here..." [--json]
"""

from __future__ import annotations

import argparse
from collections import Counter
import json
import os
from pathlib import Path
import posixpath
import re
import statistics
import sys
import xml.etree.ElementTree as ET
import zipfile

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

try:
    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER
except ImportError:
    Presentation = None
    PP_PLACEHOLDER = None

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# --- Blacklists & Regexes ---

BANNED_CLICHE_PATTERNS = [
    # Corporate / internet jargon
    ("大厂黑话", re.compile(r"赋能|抓手|闭环|颗粒度|拉齐|对齐认知|打通.{0,4}链路|数据链路|底层逻辑|顶层设计|破局|痛点|生态矩阵|方法论沉淀|沉淀方法论|全链路|组合拳|心智占领")),
    # AI / pseudo-academic empty bloat
    ("AI科研空话", re.compile(r"范式重构|范式跃迁|范式转变|范式壁垒|多维耦合|深度耦合|协同调控|内在机理|深层机制|亟需量化|亟待厘清|尚不明晰|深远启示|生态韧性|提供.{0,8}(?:科学依据|理论支撑|决策参考|重要依据|路径尺度证据|地表过程依据)|(?:弥补|填补).{0,14}空白")),
    # Bureaucratic filler
    ("公文官话", re.compile(r"全方位|立体化|全周期|多维度(?!\s*分析)|取得阶段性成效|取得显著成效|稳步推进|扎实开展|高度重视|进一步深化|全面提升|强有力.{0,4}支撑")),
    # Slogan parallel cliché
    ("空泛口号句式", re.compile(r"从[\u4e00-\u9fff]{2,8}(?:走向|迈向)[\u4e00-\u9fff]{2,8}")),
]

COINED_CHAIN_PATTERNS = [
    ("三段中文连字符生造词", re.compile(r"[\u4e00-\u9fff]{2,}[\-–][\u4e00-\u9fff]{2,}[\-–][\u4e00-\u9fff]{2,}")),
    ("生造伪学术框架词", re.compile(r"(?:驱动型|导向型|耦合型|主导型)[\u4e00-\u9fff]{2,10}(?:框架|机制|指标|体系|模式)")),
]

OBSCURE_WORD_PATTERNS = [
    (
        "生僻装腔动词",
        re.compile(
            r"刻画|凸显|彰显|印证|佐证|阐释|阐明|探析|剖析|(?<!亟待)厘清|甄别|遴选|研判|溯源|擘画|锚定|"
            r"掣肘|囿于|秉持|恪守|摒弃|维系|催生|衍生|钳制|解构|重塑|嬗变|跃迁|依托于|立足于|着眼于|"
            r"聚焦于|致力于|亟待(?!厘清)|亟须|尚欠|匮乏|匮缺|迭加|互馈|撬动|倒逼|旨在|兼具|致使|予以|加以|"
            r"(?<!材料)(?<!样品)(?<!微观)(?<!结构)(?<!形貌)(?<!光谱)(?<!电镜)(?<!仪器)(?<!化学)(?<!物理)表征"
        ),
    ),
    (
        "生僻抽象名词",
        re.compile(
            r"桎梏|藩篱|(?<!范式)壁垒|鸿沟|症结|梗阻|视域|语境|图景|脉络|谱系|肌理|禀赋|质效|效能|态势|底座|基座|中枢|耦合体|新格局|宏阔格局"
        ),
    ),
]

NOMINALIZED_WEAK_VERB_RE = re.compile(
    r"(?:进行|开展|实施|作出|做出|给予|予以|加以)(?:了)?(?:系统(?:的|化)?|全面(?:的)?|深入(?:的)?|精准(?:的)?|有效(?:的)?|进一步(?:的)?)?"
    r"[\u4e00-\u9fff]{0,6}(?:估算|验证|检验|对比|比较|反演|测算|统计|评估|分析|核验|校核|探讨|阐释|梳理|优化|处理|筛选|调控|监测|量化|归因)"
    r"|实现(?:了)?[\u4e00-\u9fff]{0,8}(?:反演|估算|提升|改善|优化|刻画|量化|归因|预测|监测)"
    r"|(?:呈现出|表现出)[\u4e00-\u9fff]{2,12}(?:特征|态势|格局)"
)

OBSCURE_SYNTAX_RE = re.compile(
    r"系[\u4e00-\u9fffA-Za-z0-9]{2,18}所致"
    r"|得以[\u4e00-\u9fff]{2,8}"
    r"|有鉴于此|鉴于此|诚然[，,]|毋庸置疑|不难看出|由此可见|概而言之|换言之|质言之|简言之"
    r"|就[\u4e00-\u9fffA-Za-z0-9]{2,10}而言"
    r"|使得[\u4e00-\u9fffA-Za-z0-9]{1,14}(?:遭受|呈现|面临)"
    r"|通过[\u4e00-\u9fffA-Za-z0-9、]{2,18}后[，,]"
)

LOGIC_CATEGORY_PATTERNS = [
    ("转折", re.compile(r"虽然|尽管|即使|即便|然而|但是|(?<!不)但(?!是)|不过")),
    ("因果", re.compile(r"由于|因为|鉴于|因此|因而|所以|从而|进而|以便|以致")),
    ("条件", re.compile(r"如果|假如|若是|倘若|只要|除非")),
    ("时间情境", re.compile(r"当[\u4e00-\u9fffA-Za-z0-9]{2,14}时|随着[\u4e00-\u9fffA-Za-z0-9]{2,14}(?:的|而)")),
]

OBSCURED_SUBJECT_PREP_RE = re.compile(
    r"^(?:在|对|对于|关于|通过|随着|针对|基于)[\u4e00-\u9fffA-Za-z0-9、（）()]{15,}[，,]"
    r"|^(?:在|通过|针对|基于)[\u4e00-\u9fffA-Za-z0-9、]{4,18}[，,]对[\u4e00-\u9fffA-Za-z0-9、]{2,16}"
)

LONG_SUBJECT_MODIFIER_RE = re.compile(
    r"^([\u4e00-\u9fffA-Za-z0-9、]{8,}的[\u4e00-\u9fffA-Za-z0-9、]{6,})"
    r"(?:是|为|呈|导致|引起|说明|证明|显示|提高|降低|增加|减少|超过|低于|高于|决定|控制|影响|下降|上升|减弱|增强|变化|推高|拉低)"
)

NOUN_STACK_TITLE_END_RE = re.compile(
    r"(?:特征|格局|机制|机理|框架|系统|概述|概况|简介|介绍|分析|研究|探讨|探析|进展|复盘|评审|方案|计划|设计|对比|比较|总结|汇报|评估|现状|背景|意义|因素|变化|分布)$"
)
TITLE_ASSERTION_RE = re.compile(
    r"是|不是|为|有|没有|无|缺|能|不能|可|不可|会|不会|需|须|应|用|测|算|看|证明|说明|显示|表明|反映|"
    r"导致|引起|带来|决定|主控|控制|提高|提升|降低|压低|减少|增加|上升|下降|减弱|增强|超过|远超|低于|高于|"
    r"等于|不等于|优于|劣于|差|占|存了|覆盖|保留|剔除|拆分|改为|改用|建议|先|再|但|却|仍|更|最|明显|显著|"
    r"偏大|偏小|偏高|偏低|稳定|很稳|较稳|不够|不足|难|易|？|\?"
)

EMPTY_TITLE_RE = re.compile(
    r"^(?:第?[一二三四五六七八九十\d]+[章部分节、.:\s]*)?"
    r"(?:前言|引言|导言|背景|研究背景|背景介绍|立项背景|研究意义|科学意义|研究区|研究区概述|研究区域|研究概况|"
    r"数据|数据来源|数据与方法|材料与方法|研究方法|方法|方法框架|统计分析|统计分析要点|数据处理|技术路线|"
    r"结果|实验结果|主要结果|结果分析|结果与讨论|讨论|讨论与分析|结论|主要结论|总结|小结|研究结论|"
    r"项目进展|工作进展|阶段进展|工作总结|阶段总结|工作复盘|复盘|下一步|下一步计划|未来展望|展望|问题与不足|存在问题|"
    r"参考文献|致谢|感谢|"
    r"INTRO|INTRODUCTION|BACKGROUND|METHOD|METHODS|DATA|STUDY\s*SITE|QUESTION|RESULT\s*\d*|RESULTS|DISCUSSION|CONCLUSION|CONCLUSIONS|SUMMARY)"
    r"\s*[\d一二三四五]*[:：]?$",
    re.I,
)

BREADCRUMB_RE = re.compile(
    r"^(?:\d{1,2}|INTRO|INTRODUCTION|METHOD|METHODS|QUESTION|STUDY\s*SITE|RESULT\s*\d*|DISCUSSION|CONCLUSION|SUMMARY|BACKGROUND|前言|方法|结果|讨论|结论)$",
    re.I,
)
CITATION_FOOTER_RE = re.compile(
    r"^(?:[（(]?\s*(?:[A-Z][a-z]+(?:\s+et\s+al\.)?|\w+\s*等|IPCC|FAO|UNEP)[^，。]{0,60}(?:19|20)\d{2}[a-z]?\s*[)）]?\s*[;；]?\s*)+$"
)

COORD_RE = re.compile(
    r"\b\d+(?:\.\d+)?\s*°(?:\s*\d+(?:\.\d+)?\s*[′'](?:\s*\d+(?:\.\d+)?\s*[″\"])?)?\s*[NSEW]?\b"
)
QUOTE_RE = re.compile(
    r"“[^”\n]{1,100}”|‘[^’\n]{1,100}’|「[^」\n]{1,100}」|『[^』\n]{1,100}』|"
    r"\"[^\"\n]{1,100}\"|(?<![A-Za-z0-9])'[^'\n]{1,80}'(?![A-Za-z])|[“”「」『』\"]"
)
EM_OR_DOUBLE_DASH_RE = re.compile(r"——|—|--")
SPACED_PAREN_DASH_RE = re.compile(
    r"(?:(?<=[\u4e00-\u9fff])|(?<=[A-Za-z]{2})|(?<=[\)\]）]))[ \t]+[–\-][ \t]+(?=[\u4e00-\u9fffA-Za-z\(（])"
)
BUREAUCRATIC_PREFIX_RE = re.compile(
    r"(?:在[\u4e00-\u9fffA-Za-z0-9]{4,28}(?:背景下|作用下|前提下|框架下)[，,]|"
    r"基于[\u4e00-\u9fffA-Za-z0-9]{2,24}[，,]针对[\u4e00-\u9fffA-Za-z0-9]{2,48}[，,])"
)

URL_RE = re.compile(r"https?://\S+")
UNDERSCORE_ID_RE = re.compile(r"(?<![A-Za-z0-9_])[A-Za-z][A-Za-z0-9]*(?:_[A-Za-z0-9]+)+(?![A-Za-z0-9_])")
INTERNAL_CODE_LABEL_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?:"
    r"(?:Option|Track|Gate|Workflow|Pipeline|Package|Scheme|Variant|Config|Setup|Exp|Submodel|Model|Scenario|Baseline)\s*[-]?\s*(?:[A-Z]\d{0,2}[a-z]?|\d{1,2}[A-Za-z]?)"
    r"|Case\s*[-]?\s*[A-Z]\d{1,2}[a-z]?"
    r"|Run\s*[-]?\s*\d{1,2}[A-Za-z]?"
    r"|Sol\d+"
    r"|P0\d{2,}"
    r"|v0\d+(?!\.\d)"
    r"|v\d{2,}(?!\.\d)"
    r")(?![A-Za-z0-9_])"
)
CAMEL_CODE_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?:"
    r"[A-Z][a-z]{2,}[A-Z][a-z]{1,}[A-Za-z0-9]*"
    r"|[a-z]{2,}[A-Z][a-z]{2,}[A-Za-z0-9]*"
    r"|[A-Z][a-z]{2,}[A-Z]\d*"
    r")(?![A-Za-z0-9_])"
)
ALLOWED_CAMEL_WORDS = {
    "ArcGIS", "PowerPoint", "GitHub", "GitLab", "LaTeX", "BibTeX",
    "NetCDF", "GeoTIFF", "WorldClim", "BioClim", "TerraClimate", "DayMet",
    "SciPy", "NumPy", "PyTorch", "TensorFlow", "LightGBM", "CatBoost", "XGBoost",
    "RandomForest", "OpenStreetMap", "EarthEngine", "GoogleEarth",
    "JavaScript", "TypeScript", "PostgreSQL", "MySQL", "SQLite",
    "FluxNet", "AmeriFlux", "EuroFlux", "ChinaFlux", "BioScience", "GeoHealth",
    "OneEarth", "SciData", "NatCommun", "GlobalChange", "DeVries", "VanDer",
}
PPT_POINTER_RE = re.compile(
    r"(?:(?:图|表|附图|附表|公式|第)\s*S?\d+[a-z]?|"
    r"(?:Supplementary\s+|Extended\s+Data\s+)?"
    r"(?:Figs?|Figures?|Tables?|Tabs?|Eqs?|Equations?|Slide|Box|Notes?|Texts?|Data|Code|Appendix|Section)\.?\s*"
    r"S?\d+[a-z]?(?:(?:\s*[,–\-&]\s*|\s+and\s+)S?\d*[a-z]?)*)",
    re.I,
)
OPAQUE_SHORT_CODE_RE = re.compile(r"(?<![A-Za-z0-9_])([A-Z]\d{1,2}[a-z]?)(?![A-Za-z0-9_]|\.\d)")
ALLOWED_PPT_SHORT_CODES = {
    "Q1", "Q2", "Q3", "Q4",
    "C3", "C4", "N2", "O2", "H2", "R2", "Q10", "K1",
    "C13", "C14", "N15", "O18", "P32", "S34", "U10",
}

THANKS_RE = re.compile(r"谢谢|致谢|感谢聆听|感谢各位|欢迎批评指正|请各位老师指正|Q\s*&\s*A|thank\s+you", re.I)


def find_camel_codes(text):
    s = URL_RE.sub(" ", text)
    hits = []
    for m in CAMEL_CODE_RE.finditer(s):
        tok = m.group(0)
        if tok in ALLOWED_CAMEL_WORDS or tok.startswith(("Mc", "Mac")):
            continue
        hits.append(tok)
    return hits


def find_opaque_short_codes(text):
    s = URL_RE.sub(" ", text)
    s = PPT_POINTER_RE.sub(" ", s)
    s = re.sub(r"(?<![A-Za-z0-9])(?:SSP\d+[–\-]\d+\.\d+|RCP\d+\.\d+)(?![A-Za-z0-9])", " ", s, flags=re.I)
    s = re.sub(r"(?<![A-Za-z0-9])F1(?=\s*(?:score|分数|值))", " ", s, flags=re.I)
    s = re.sub(r"(?<![A-Za-z0-9])L[12](?=\s*(?:norm|regularization|penalty|loss|正则|范数))", " ", s, flags=re.I)
    s = re.sub(r"(?<![A-Za-z0-9])P\d+(?=\s*页)", " ", s)
    hits = []
    for m in OPAQUE_SHORT_CODE_RE.finditer(s):
        tok = m.group(1)
        if tok in ALLOWED_PPT_SHORT_CODES:
            continue
        hits.append(tok)
    return hits


def count_units(text):
    """Count Chinese characters + English/numeric word tokens as unified reading units."""
    cjk = len(re.findall(r"[\u4e00-\u9fff]", text))
    en = len(re.findall(r"[A-Za-z0-9]+(?:[.\-][A-Za-z0-9]+)*", text))
    return cjk + en


def count_cjk(text):
    return len(re.findall(r"[\u4e00-\u9fff]", text))


def count_ppt_numbers(text):
    """Count standalone data numbers in Chinese/bilingual PPT text while excluding dates, citations, formulas, list markers."""
    s = COORD_RE.sub("", text)
    # Strip ISO dates & Chinese dates & times (e.g., 2025-07-05, 11月20日, 06:00-18:00)
    s = re.sub(r"\b(?:19|20)\d{2}[-/.]\d{1,2}(?:[-/.]\d{1,2})?\b", "", s)
    s = re.sub(r"\b\d{1,2}:\d{2}(?:[:]\d{2})?(?:\s*[–\-]\s*\d{1,2}:\d{2})?\b", "", s)
    s = re.sub(r"(?:19|20)\d{2}\s*年(?:\s*\d{1,2}\s*月(?:\s*\d{1,2}\s*日)?)?", "", s)
    s = re.sub(r"\d{1,2}\s*月\s*\d{1,2}\s*日", "", s)
    s = re.sub(r"\b(?:18|19|20)\d{2}(?:\s*[–\-]\s*(?:18|19|20)\d{2})?s?\b", "", s)
    # Strip figure/table/section/quarter/slide refs & list numbering
    s = re.sub(r"(?:图|表|附图|附表|公式|第)\s*S?\d+[a-z]?(?:[–\-]\d+)?(?:章|节|部分|页|条|步|类|层|组|种|套|项)?", "", s)
    s = re.sub(r"\b(?:Fig|Figs|Figure|Table|Tab|Eq|Slide|Q|S)\.?\s*S?\d+[a-z]?(?:[–\-]\d+)?\b", "", s, flags=re.I)
    s = re.sub(r"(?m)^\s*(?:\d+[.、)）]|[（(]\d+[)）])\s*", "", s)
    s = re.sub(r"\b16:9\b|\b4:3\b", "", s)
    # Strip chemical formulas, R2, PM2.5, model names with digits (e.g., CS650, LAI-2200, XM1000, MkII)
    s = re.sub(r"\b(?:N2O|CO2|CH4|O2|N2|NH3|NH4|NO3|NO2|H2O|SO2|PM2\.5|R2|R²|r2|r²|SSP\d+[–\-]\d+\.\d+|RCP\d+\.\d+)\b", "", s)
    s = re.sub(r"\b[A-Za-z]{2,}[-_]?\d+[A-Za-z0-9]*\b", "", s)
    # Strip unit exponents
    s = re.sub(r"(?:ha|yr|m|kg|g|L|MJ|day|cm|km|mol|hr|sec|d|y|t)[–\-−^]\d+", "", s)
    s = re.sub(r"\b(?:km|cm|mm|m)[23²³]\b", "", s)
    # Collapse depth bin lists like 0–20、20–40、40–60 和 60–100 cm
    s = re.sub(
        r"\d+(?:\.\d+)?[–\-]\d+(?:\.\d+)?(?:[、,，]\s*\d+(?:\.\d+)?[–\-]\d+(?:\.\d+)?)+[、,，]?\s*(?:和|与|and)?\s*\d+(?:\.\d+)?[–\-]\d+(?:\.\d+)?\s*(?:cm|mm|m)",
        "<DEPTH_LIST>",
        s,
    )
    # Collapse value ± error and numeric ranges into 1 data number
    s = re.sub(
        r"[~≈<>≤≥±]?\s*\d+(?:,\d{3})*(?:\.\d+)?%?\s*(?:±|\+/-|[–\-到至])\s*\d+(?:,\d{3})*(?:\.\d+)?%?",
        "<NUM>",
        s,
    )
    return re.findall(r"<NUM>|<DEPTH_LIST>|(?<![A-Za-z0-9])\d+(?:,\d{3})*(?:\.\d+)?%?(?![A-Za-z0-9])", s)


def cjk_ngrams(text, n=4):
    chars = "".join(re.findall(r"[\u4e00-\u9fff]", text))
    if len(chars) < n:
        return set()
    return {chars[i : i + n] for i in range(len(chars) - n + 1)}


def _build_slide_record(
    idx: int,
    text_items: list[tuple[bool, float, float, bool, str]],
    table_lines: list[str],
    has_table: bool,
    notes: str,
) -> dict:
    # Identify best title candidate (ignoring page numbers, tiny breadcrumbs, citation footers)
    title = ""
    title_idx = -1
    candidates = []
    for i, (is_ph, pt, tr, is_bold, line) in enumerate(text_items):
        if BREADCRUMB_RE.match(line) or CITATION_FOOTER_RE.match(line):
            continue
        lu = count_units(line)
        len_penalty = -35 if lu > 34 else (0 if lu >= 6 else -12)
        top_bonus = 25 if tr < 0.22 else (10 if tr < 0.36 else -25)
        bold_bonus = 10 if is_bold else 0
        score = (100 if is_ph else 0) + (pt * 2.2) + top_bonus + bold_bonus + len_penalty - (tr * 20)
        candidates.append((score, i, line))
    if candidates:
        candidates.sort(key=lambda x: -x[0])
        _, title_idx, title = candidates[0]
    elif text_items:
        title_idx = 0
        title = text_items[0][4]

    body_lines = []
    for i, (_, _, _, _, line) in enumerate(text_items):
        if i == title_idx:
            continue
        if BREADCRUMB_RE.match(line) or CITATION_FOOTER_RE.match(line):
            continue
        body_lines.append(line)

    all_on_slide = " ".join([title] + body_lines + table_lines)
    total_units = count_units(all_on_slide)

    # Classify role
    role = "CONTENT"
    if idx == 1 and total_units <= 65 and len(body_lines) <= 5 and not has_table:
        role = "COVER"
    elif THANKS_RE.search(all_on_slide) and total_units <= 40 and not has_table:
        role = "THANKS"
    elif total_units <= 32 and len(body_lines) <= 2 and not has_table:
        role = "DIVIDER"

    return {
        "index": idx,
        "role": role,
        "title": title,
        "body_lines": body_lines,
        "table_lines": table_lines,
        "has_table": has_table,
        "notes": notes,
    }


def _load_slides_from_pptx_python_pptx(path: str) -> list[dict]:
    prs = Presentation(path)
    slide_h = prs.slide_height or 6858000
    slides = []
    for idx, sl in enumerate(prs.slides, 1):
        notes = ""
        if sl.has_notes_slide and sl.notes_slide.notes_text_frame:
            notes = sl.notes_slide.notes_text_frame.text.strip()

        text_items = []  # (is_title_ph, max_pt, top_ratio, is_bold, line_text)
        table_lines = []
        has_table = False

        for sh in sl.shapes:
            if sh.has_table:
                has_table = True
                for row in sh.table.rows:
                    cells = [c.text.strip().replace("\n", " ") for c in row.cells if c.text.strip()]
                    if cells:
                        table_lines.append(" | ".join(cells))
                continue
            if not sh.has_text_frame:
                continue
            is_title_ph = False
            if sh.is_placeholder and PP_PLACEHOLDER is not None:
                try:
                    pt = sh.placeholder_format.type
                    if pt in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
                        is_title_ph = True
                except Exception:
                    pass
            top_ratio = (sh.top / slide_h) if (sh.top is not None and slide_h) else 0.5
            for par in sh.text_frame.paragraphs:
                line = par.text.strip()
                if not line:
                    continue
                pts = [r.font.size.pt for r in par.runs if r.font and r.font.size]
                if not pts and par.font and par.font.size:
                    pts = [par.font.size.pt]
                max_pt = max(pts) if pts else 16.0
                is_bold = any(bool(r.font and r.font.bold) for r in par.runs) or bool(par.font and par.font.bold)
                text_items.append((is_title_ph, max_pt, top_ratio, is_bold, line))

        slides.append(_build_slide_record(idx, text_items, table_lines, has_table, notes))
    return slides


def _parse_rels_xml(raw_bytes: bytes) -> list[tuple[str, str, str]]:
    """Return [(id, type, target), ...] from an OOXML .rels part."""
    root = ET.fromstring(raw_bytes)
    rels: list[tuple[str, str, str]] = []
    for elem in root:
        if elem.tag.rsplit("}", 1)[-1] != "Relationship":
            continue
        rid = elem.attrib.get("Id", "")
        rtype = elem.attrib.get("Type", "")
        target = elem.attrib.get("Target", "")
        if target:
            rels.append((rid, rtype, target))
    return rels


def _resolve_zip_member(
    base_part: str,
    target: str,
    name_set: set[str],
    lower_map: dict[str, str],
) -> str | None:
    t = target.replace("\\", "/").strip()
    if not t:
        return None
    candidates: list[str] = []
    if t.startswith("/"):
        candidates.append(posixpath.normpath(t.lstrip("/")))
    else:
        base_dir = posixpath.dirname(base_part.replace("\\", "/"))
        candidates.append(posixpath.normpath(posixpath.join(base_dir, t)))
        candidates.append(posixpath.normpath(t.lstrip("./")))
    for cand in candidates:
        if cand in name_set:
            return cand
        low = cand.lower()
        if low in lower_map:
            return lower_map[low]
    return None


def _extract_a_para_text_and_style(p_elem: ET.Element) -> tuple[str, float, bool]:
    parts: list[str] = []
    pts: list[float] = []
    is_bold = False

    ppr = p_elem.find(f"{{{A_NS}}}pPr")
    def_rpr = ppr.find(f"{{{A_NS}}}defRPr") if ppr is not None else None
    if def_rpr is not None and (def_rpr.attrib.get("b") or "").lower() in ("1", "true"):
        is_bold = True

    for child in p_elem:
        tag = child.tag
        if tag in (f"{{{A_NS}}}r", f"{{{A_NS}}}fld"):
            rpr = child.find(f"{{{A_NS}}}rPr")
            if rpr is not None:
                sz = rpr.attrib.get("sz")
                if sz and sz.isdigit():
                    pts.append(int(sz) / 100.0)
                if (rpr.attrib.get("b") or "").lower() in ("1", "true"):
                    is_bold = True
            for t_el in child.findall(f"{{{A_NS}}}t"):
                if t_el.text:
                    parts.append(t_el.text)
        elif tag == f"{{{A_NS}}}br":
            parts.append("\n")

    if not pts and def_rpr is not None:
        sz = def_rpr.attrib.get("sz")
        if sz and sz.isdigit():
            pts.append(int(sz) / 100.0)

    max_pt = max(pts) if pts else 16.0
    return "".join(parts), max_pt, is_bold


def _extract_txbody_plain_text(txbody: ET.Element) -> str:
    para_texts = []
    for p_el in txbody.findall(f"{{{A_NS}}}p"):
        txt, _, _ = _extract_a_para_text_and_style(p_el)
        para_texts.append(txt)
    return "\n".join(para_texts)


def _extract_notes_text_from_xml(notes_bytes: bytes) -> str:
    root = ET.fromstring(notes_bytes)
    body_texts: list[str] = []
    fallback_texts: list[str] = []
    skip_ph_types = {"sldnum", "sldimg", "hdr", "ftr", "dt"}
    for sp in root.findall(f".//{{{P_NS}}}sp"):
        txbody = sp.find(f"{{{P_NS}}}txBody")
        if txbody is None:
            txbody = sp.find(f"{{{A_NS}}}txBody")
        if txbody is None:
            continue
        txt = _extract_txbody_plain_text(txbody).strip()
        if not txt:
            continue
        ph = sp.find(f"./{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
        ph_type = (ph.attrib.get("type", "") if ph is not None else "").lower()
        if ph_type == "body":
            body_texts.append(txt)
        elif ph_type not in skip_ph_types:
            fallback_texts.append(txt)
    chosen = body_texts if body_texts else fallback_texts
    return "\n".join(chosen).strip()


def _walk_sp_tree(
    container: ET.Element,
    slide_h: int,
    text_items: list[tuple[bool, float, float, bool, str]],
    table_lines: list[str],
) -> bool:
    has_table = False
    for elem in container:
        tag = elem.tag
        if tag == f"{{{P_NS}}}grpSp":
            if _walk_sp_tree(elem, slide_h, text_items, table_lines):
                has_table = True
            continue
        if tag == f"{{{P_NS}}}graphicFrame":
            tbl = elem.find(f".//{{{A_NS}}}tbl")
            if tbl is not None:
                has_table = True
                for tr in tbl.findall(f"{{{A_NS}}}tr"):
                    cells = []
                    for tc in tr.findall(f"{{{A_NS}}}tc"):
                        txb = tc.find(f"{{{A_NS}}}txBody")
                        if txb is None:
                            txb = tc.find(f"{{{P_NS}}}txBody")
                        if txb is not None:
                            ct = _extract_txbody_plain_text(txb).strip().replace("\n", " ")
                            if ct:
                                cells.append(ct)
                    if cells:
                        table_lines.append(" | ".join(cells))
            continue
        if tag == f"{{{P_NS}}}sp":
            txbody = elem.find(f"{{{P_NS}}}txBody")
            if txbody is None:
                txbody = elem.find(f"{{{A_NS}}}txBody")
            if txbody is None:
                continue
            ph = elem.find(f"./{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
            ph_type = (ph.attrib.get("type", "") if ph is not None else "").lower()
            is_title_ph = ph_type in ("title", "ctrtitle")
            top_ratio = 0.5
            off = elem.find(f"./{{{P_NS}}}spPr/{{{A_NS}}}xfrm/{{{A_NS}}}off")
            if off is not None and slide_h:
                y_str = off.attrib.get("y")
                if y_str is not None:
                    try:
                        top_ratio = int(y_str) / slide_h
                    except ValueError:
                        pass
            for p_el in txbody.findall(f"{{{A_NS}}}p"):
                raw_line, max_pt, is_bold = _extract_a_para_text_and_style(p_el)
                line = raw_line.strip()
                if not line:
                    continue
                text_items.append((is_title_ph, max_pt, top_ratio, is_bold, line))
    return has_table


def _load_slides_from_pptx_stdlib(path: str) -> list[dict]:
    """Pure Python standard-library .pptx loader (zipfile + ElementTree)."""
    with zipfile.ZipFile(path, "r") as zf:
        raw_names = zf.namelist()
        name_set = set(raw_names)
        lower_map = {n.replace("\\", "/").lower(): n for n in raw_names}

        slide_h = 6858000
        slide_parts: list[str] = []

        pres_part = lower_map.get("ppt/presentation.xml")
        if pres_part:
            pres_root = ET.fromstring(zf.read(pres_part))
            sld_sz = pres_root.find(f".//{{{P_NS}}}sldSz")
            if sld_sz is not None:
                cy = sld_sz.attrib.get("cy")
                if cy and cy.isdigit() and int(cy) > 0:
                    slide_h = int(cy)

            pres_rels_part = lower_map.get("ppt/_rels/presentation.xml.rels")
            rid_to_target: dict[str, str] = {}
            if pres_rels_part:
                for rid, _rtype, target in _parse_rels_xml(zf.read(pres_rels_part)):
                    if rid:
                        rid_to_target[rid] = target

            sld_id_lst = pres_root.find(f".//{{{P_NS}}}sldIdLst")
            if sld_id_lst is not None and rid_to_target:
                seen: set[str] = set()
                for sld_id in sld_id_lst.findall(f"{{{P_NS}}}sldId"):
                    rid = sld_id.attrib.get(f"{{{R_NS}}}id")
                    if not rid:
                        continue
                    target = rid_to_target.get(rid)
                    if not target:
                        continue
                    resolved = _resolve_zip_member(pres_part, target, name_set, lower_map)
                    if resolved and resolved not in seen:
                        seen.add(resolved)
                        slide_parts.append(resolved)

        if not slide_parts:
            numbered: list[tuple[int, str]] = []
            others: list[str] = []
            for name in raw_names:
                norm = name.replace("\\", "/")
                m = re.match(r"^ppt/slides/slide(\d+)\.xml$", norm, re.I)
                if m:
                    numbered.append((int(m.group(1)), name))
                elif re.match(r"^ppt/slides/[^/]+\.xml$", norm, re.I):
                    others.append(name)
            numbered.sort(key=lambda x: (x[0], x[1]))
            others.sort()
            slide_parts = [name for _, name in numbered] + others

        slides: list[dict] = []
        for idx, slide_part in enumerate(slide_parts, 1):
            notes = ""
            norm_slide = slide_part.replace("\\", "/")
            rels_candidate = posixpath.join(
                posixpath.dirname(norm_slide),
                "_rels",
                posixpath.basename(norm_slide) + ".rels",
            )
            rels_part = rels_candidate if rels_candidate in name_set else lower_map.get(rels_candidate.lower())
            if rels_part:
                for _rid, rtype, target in _parse_rels_xml(zf.read(rels_part)):
                    if "notesslide" in rtype.lower() or "notesslide" in target.lower():
                        notes_part = _resolve_zip_member(slide_part, target, name_set, lower_map)
                        if notes_part:
                            notes = _extract_notes_text_from_xml(zf.read(notes_part))
                            break

            slide_root = ET.fromstring(zf.read(slide_part))
            sp_tree = slide_root.find(f".//{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            text_items: list[tuple[bool, float, float, bool, str]] = []
            table_lines: list[str] = []
            has_table = False
            if sp_tree is not None:
                has_table = _walk_sp_tree(sp_tree, slide_h, text_items, table_lines)

            slides.append(_build_slide_record(idx, text_items, table_lines, has_table, notes))
        return slides


def load_slides_from_pptx(path: str | os.PathLike[str]) -> list[dict]:
    path_str = os.fspath(path)
    if not os.path.isfile(path_str):
        raise FileNotFoundError(f"PPTX file not found: {path_str}")
    if Presentation is not None:
        try:
            return _load_slides_from_pptx_python_pptx(path_str)
        except Exception:
            if zipfile.is_zipfile(path_str):
                return _load_slides_from_pptx_stdlib(path_str)
            raise
    return _load_slides_from_pptx_stdlib(path_str)


def load_slides_from_markdown(text):
    # Split by ## Slide N or ## 第N页
    header_pat = re.compile(r"(?m)^##\s+(?:Slide\s*\d+|第\s*\d+\s*页|P\d+).*$")
    matches = list(header_pat.finditer(text))
    raw_blocks = []
    if matches:
        for i, m in enumerate(matches):
            start = m.start()
            end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
            raw_blocks.append((m.group(0).strip(), text[m.end() : end]))
    elif re.search(r"(?m)^---+\s*$", text):
        parts = [p.strip() for p in re.split(r"(?m)^---+\s*$", text) if p.strip()]
        for i, p in enumerate(parts, 1):
            raw_blocks.append((f"## Slide {i}", p))
    else:
        raw_blocks.append(("## Slide 1", text))

    slides = []
    for idx, (hdr, body) in enumerate(raw_blocks, 1):
        role = "CONTENT"
        if re.search(r"封面|cover", hdr, re.I):
            role = "COVER"
        elif re.search(r"目录|过渡|章节|divider|toc", hdr, re.I):
            role = "DIVIDER"
        elif re.search(r"致谢|结束|thanks|q&a", hdr, re.I):
            role = "THANKS"

        # Parse ### subsections
        sec = "BODY"
        title_lines = []
        body_lines = []
        table_lines = []
        notes_lines = []
        has_table = False

        in_code = False
        for raw_line in body.splitlines():
            line = raw_line.strip()
            if line.startswith("```"):
                in_code = not in_code
                continue
            if in_code or not line:
                continue
            m_sub = re.match(r"^###\s*(.+)$", line)
            if m_sub:
                sh = m_sub.group(1).strip()
                if re.search(r"标题|title", sh, re.I):
                    sec = "TITLE"
                elif re.search(r"要点|正文|页内|内容|表格|body", sh, re.I):
                    sec = "BODY"
                elif re.search(r"图表|视觉|承载|配图|版式|visual", sh, re.I):
                    sec = "VISUAL"
                elif re.search(r"备注|讲稿|口播|notes|script", sh, re.I):
                    sec = "NOTES"
                else:
                    sec = "BODY"
                continue

            # Strip markdown bold/backticks for clean prose checking
            clean_line = re.sub(r"`([^`]+)`", r"\1", line)
            clean_line = re.sub(r"\*\*([^*]+)\*\*", r"\1", clean_line)
            clean_line = re.sub(r"^>\s*", "", clean_line)

            if sec == "VISUAL":
                # Keep markdown tables if user placed a data table inside visual section
                if clean_line.startswith("|"):
                    if not re.match(r"^\|[\s\-:|]+\|$", clean_line):
                        has_table = True
                        table_lines.append(clean_line.strip("|").strip())
                continue
            if sec == "TITLE":
                title_lines.append(re.sub(r"^[-*+]\s+", "", clean_line))
            elif sec == "NOTES":
                notes_lines.append(re.sub(r"^[-*+]\s+", "", clean_line))
            else:
                if clean_line.startswith("|"):
                    if not re.match(r"^\|[\s\-:|]+\|$", clean_line):
                        has_table = True
                        table_lines.append(clean_line.strip("|").strip())
                else:
                    stripped = re.sub(r"^[-*+•]\s+", "", clean_line)
                    if stripped:
                        body_lines.append(stripped)

        title = " ".join(title_lines).strip()
        if not title and body_lines:
            # Fallback if no ### 标题 subheading was provided
            title = body_lines.pop(0)
        notes = " ".join(notes_lines).strip()

        all_on_slide = " ".join([title] + body_lines + table_lines)
        if role == "CONTENT":
            if THANKS_RE.search(all_on_slide) and count_units(all_on_slide) <= 40 and not has_table:
                role = "THANKS"
            elif idx == 1 and count_units(all_on_slide) <= 55 and len(body_lines) <= 3 and not has_table and not title_lines:
                role = "COVER"

        slides.append({
            "index": idx,
            "role": role,
            "title": title,
            "body_lines": body_lines,
            "table_lines": table_lines,
            "has_table": has_table,
            "notes": notes,
        })
    return slides


def check_text_hygiene(text, slide_idx, scope_label, fails, warns=None, short_code_counter=None):
    """Run quote, dash, cliché, obscure-word, SVO/syntax, coined-chain, nested-modifier, and internal-code checks."""
    if not text:
        return 0, 0, 0, 0, 0

    no_coord = COORD_RE.sub("", text)
    no_url = URL_RE.sub(" ", text)
    q_hits = QUOTE_RE.findall(no_coord)
    if q_hits:
        fails.append({
            "code": "QUOTE_ABUSE",
            "slide": slide_idx,
            "scope": scope_label,
            "detail": f"出现概念引号 {q_hits[:3]}；请直接陈述，不用引号框词。",
            "snippet": text[:160],
        })

    em_hits = EM_OR_DOUBLE_DASH_RE.findall(text)
    sp_dash_hits = SPACED_PAREN_DASH_RE.findall(text)
    d_cnt = len(em_hits) + len(sp_dash_hits)
    if d_cnt > 0:
        fails.append({
            "code": "DASH_ABUSE",
            "slide": slide_idx,
            "scope": scope_label,
            "detail": f"出现破折号/空格插话杠 ({d_cnt} 处)；改用逗号、括号或拆句。",
            "snippet": text[:160],
        })

    for cat, pat in BANNED_CLICHE_PATTERNS:
        found = pat.findall(text)
        if found:
            uniq = list(dict.fromkeys(found))[:4]
            fails.append({
                "code": "AI_OR_BUZZWORD_CLICHE",
                "slide": slide_idx,
                "scope": scope_label,
                "detail": f"命中{cat}：{uniq}；换成具体主语和日常动词。",
                "snippet": text[:160],
            })

    obscure_cnt = 0
    for cat, pat in OBSCURE_WORD_PATTERNS:
        found = pat.findall(text)
        if found:
            uniq = list(dict.fromkeys(found))[:5]
            obscure_cnt += len(found)
            fails.append({
                "code": "OBSCURE_WORD_CLICHE",
                "slide": slide_idx,
                "scope": scope_label,
                "detail": f"命中{cat}：{uniq}；换成常用大白话动名词（科研通用术语正常保留）。",
                "snippet": text[:160],
            })

    nom_hits = NOMINALIZED_WEAK_VERB_RE.findall(text)
    if nom_hits:
        uniq = list(dict.fromkeys(nom_hits))[:4]
        obscure_cnt += len(nom_hits)
        fails.append({
            "code": "NOMINALIZED_WEAK_VERB",
            "slide": slide_idx,
            "scope": scope_label,
            "detail": f"假动词名物化削弱主谓宾：{uniq}；删掉 进行/实现/呈现出…特征，直接亮真动词。",
            "snippet": text[:160],
        })

    syn_hits = OBSCURE_SYNTAX_RE.findall(text)
    if syn_hits:
        uniq = list(dict.fromkeys(syn_hits))[:4]
        obscure_cnt += len(syn_hits)
        fails.append({
            "code": "OBSCURE_SYNTAX_PATTERN",
            "slide": slide_idx,
            "scope": scope_label,
            "detail": f"命中绕嘴文言/翻译腔句式：{uniq}；改为主谓宾直白短句。",
            "snippet": text[:160],
        })

    for cat, pat in COINED_CHAIN_PATTERNS:
        found = pat.findall(text)
        if found:
            uniq = list(dict.fromkeys(found))[:3]
            fails.append({
                "code": "COINED_CHAIN_JARGON",
                "slide": slide_idx,
                "scope": scope_label,
                "detail": f"命中{cat}：{uniq}；拆成平实并列或短句。",
                "snippet": text[:160],
            })

    # Sentence-level SVO clarity, nested modifiers, tangled logic, and spoken sentence length checks
    for sent in re.split(r"[。！？!?;\n]+", text):
        sent = sent.strip()
        if not sent:
            continue
        u = count_units(sent)
        clauses = [c.strip() for c in re.split(r"[，,：:]+", sent) if c.strip()]
        nested_clause = any(c.count("的") >= 3 and count_units(c) > 22 for c in clauses)
        de_cnt = sent.count("的")
        if nested_clause or (de_cnt >= 4 and u > 38):
            fails.append({
                "code": "LONG_NESTED_MODIFIER",
                "slide": slide_idx,
                "scope": scope_label,
                "detail": f"单句/单分句嵌套过重（含 {de_cnt} 个'的'，长 {u} 字单元）；拆成短句平铺。",
                "snippet": sent[:160],
            })
        elif BUREAUCRATIC_PREFIX_RE.search(sent) and u > 24:
            fails.append({
                "code": "LONG_NESTED_MODIFIER",
                "slide": slide_idx,
                "scope": scope_label,
                "detail": f"命中官话嵌套起手句式（{u} 字单元）；去掉套壳直接给主语和结论。",
                "snippet": sent[:160],
            })

        logic_hits = []
        logic_cats = 0
        for _, lpat in LOGIC_CATEGORY_PATTERNS:
            lh = lpat.findall(sent)
            if lh:
                logic_cats += 1
                logic_hits.extend(lh)
        if (logic_cats >= 3 or len(logic_hits) >= 4) and u > 28:
            obscure_cnt += 1
            fails.append({
                "code": "TANGLED_LOGIC_SENTENCE",
                "slide": slide_idx,
                "scope": scope_label,
                "detail": f"单句叠加 {logic_cats} 类共 {len(logic_hits)} 个逻辑连词（{logic_hits[:5]}，{u} 字单元），句式绕嘴；拆成两句平铺主谓宾。",
                "snippet": sent[:160],
            })

        if OBSCURED_SUBJECT_PREP_RE.search(sent):
            obscure_cnt += 1
            fails.append({
                "code": "OBSCURED_SUBJECT_PREPOSITION",
                "slide": slide_idx,
                "scope": scope_label,
                "detail": "过长介词短语或介词连环套淹没了主语；缩短状语或直接把执行者放到句首作主语。",
                "snippet": sent[:160],
            })

        for cl in clauses:
            m_subj = LONG_SUBJECT_MODIFIER_RE.search(cl)
            if m_subj and count_units(m_subj.group(1)) >= 20:
                obscure_cnt += 1
                fails.append({
                    "code": "LONG_SUBJECT_MODIFIER",
                    "slide": slide_idx,
                    "scope": scope_label,
                    "detail": f"动词前主语定语过长（{count_units(m_subj.group(1))} 字单元），主谓被拉远；把条件拆成前句短状语。",
                    "snippet": cl[:160],
                })

        if scope_label == "讲稿":
            has_colon = ("：" in sent) or (":" in sent)
            if (not has_colon and u > 52) or (has_colon and u > 72):
                fails.append({
                    "code": "LONG_SPOKEN_SENTENCE",
                    "slide": slide_idx,
                    "scope": scope_label,
                    "detail": f"口播单句过长（{u} 字单元，硬上限 52）；拆成 15–35 字主谓宾短句更利于开口说。",
                    "snippet": sent[:160],
                })
            elif warns is not None and not has_colon and u > 42:
                warns.append({
                    "code": "SPOKEN_SENTENCE_DENSE",
                    "slide": slide_idx,
                    "scope": scope_label,
                    "detail": f"口播单句偏长（{u} 字单元，建议 15–35 字）。",
                    "snippet": sent[:160],
                })

    u_hits = UNDERSCORE_ID_RE.findall(no_url)
    if u_hits:
        fails.append({
            "code": "UNDERSCORE_IDENTIFIER",
            "slide": slide_idx,
            "scope": scope_label,
            "detail": f"出现带下划线的内部变量或伪下标 {list(dict.fromkeys(u_hits))[:5]}；译成直观中文物理名或使用规范下标。",
            "snippet": text[:160],
        })

    ic_hits = INTERNAL_CODE_LABEL_RE.findall(no_url)
    if ic_hits:
        fails.append({
            "code": "INTERNAL_CODE_LABEL",
            "slide": slide_idx,
            "scope": scope_label,
            "detail": f"出现内部方案/流程/模型/版本代号 {list(dict.fromkeys(ic_hits))[:5]}；改用直观中文名称。",
            "snippet": text[:160],
        })

    cc_hits = find_camel_codes(no_url)
    if cc_hits:
        fails.append({
            "code": "CAMEL_CODE_IDENTIFIER",
            "slide": slide_idx,
            "scope": scope_label,
            "detail": f"出现代码式驼峰代号 {list(dict.fromkeys(cc_hits))[:5]}；改用直观中文名称。",
            "snippet": text[:160],
        })

    sc_hits = find_opaque_short_codes(no_url)
    if sc_hits:
        if short_code_counter is not None:
            for sc in sc_hits:
                short_code_counter[sc] += 1
        if len(set(sc_hits)) >= 2 or len(sc_hits) >= 3:
            fails.append({
                "code": "OPAQUE_SHORT_CODES",
                "slide": slide_idx,
                "scope": scope_label,
                "detail": f"出现无直观含义的字母数字短代号 {list(dict.fromkeys(sc_hits))[:6]}；改用中文模型或组别名称，避免让听众背密码本。",
                "snippet": text[:160],
            })

    return len(q_hits), d_cnt, len(u_hits), len(ic_hits) + len(cc_hits), obscure_cnt


def audit_slides(slides):
    if not slides:
        return {"status": "ERROR", "message": "No slides detected."}

    fails = []
    warns = []
    content_units = []
    content_nums = []
    notes_present = 0
    total_notes_cjk = 0
    total_quotes = 0
    total_dashes = 0
    total_underscore_ids = 0
    total_internal_codes = 0
    total_obscure_svo = 0
    deck_short_codes = Counter()
    title_counter = Counter()
    per_slide_summary = []

    for sl in slides:
        idx = sl["index"]
        role = sl["role"]
        title = sl["title"].strip()
        body_lines = sl["body_lines"]
        table_lines = sl["table_lines"]
        has_table = sl["has_table"]
        notes = sl["notes"].strip()

        on_slide_text = "\n".join([title] + body_lines + table_lines)
        non_table_text = "\n".join([title] + body_lines)
        u_total = count_units(on_slide_text)
        u_title = count_units(title)
        b_cnt = len(body_lines)
        nums_non_table = count_ppt_numbers(non_table_text)
        nums_all = count_ppt_numbers(on_slide_text)

        # Hygiene checks on screen text AND speaker notes
        q1, d1, u1, ic1, ob1 = check_text_hygiene(on_slide_text, idx, "页内", fails, warns, deck_short_codes)
        q2, d2, u2, ic2, ob2 = check_text_hygiene(notes, idx, "讲稿", fails, warns, deck_short_codes)
        total_quotes += q1 + q2
        total_dashes += d1 + d2
        total_underscore_ids += u1 + u2
        total_internal_codes += ic1 + ic2
        total_obscure_svo += ob1 + ob2

        if notes:
            total_notes_cjk += count_cjk(notes)

        per_slide_summary.append({
            "slide": idx,
            "role": role,
            "title": title[:40],
            "units": u_total,
            "bullets": b_cnt,
            "data_nums": len(nums_non_table),
            "notes_cjk": count_cjk(notes),
            "has_table": has_table,
        })

        if role != "CONTENT":
            continue

        content_units.append(u_total)
        content_nums.append(len(nums_non_table))
        if count_cjk(notes) >= 20:
            notes_present += 1
        if title:
            title_counter[title] += 1

        # 1. Title checks
        if not title or EMPTY_TITLE_RE.match(title):
            fails.append({
                "code": "EMPTY_LABEL_TITLE",
                "slide": idx,
                "scope": "页标题",
                "detail": f"空壳虚标题 '{title or '(空)'}'；改为带结论/判断的人话标题（<=22 字）。",
                "snippet": title,
            })
        elif u_title > 26:
            fails.append({
                "code": "TITLE_TOO_LONG",
                "slide": idx,
                "scope": "页标题",
                "detail": f"标题过长（{u_title} 字单元，硬上限 26）；压缩为 1 句核心判断。",
                "snippet": title[:120],
            })
        elif u_title >= 10 and NOUN_STACK_TITLE_END_RE.search(title) and not TITLE_ASSERTION_RE.search(title):
            fails.append({
                "code": "NO_VERB_TITLE",
                "slide": idx,
                "scope": "页标题",
                "detail": "标题为无动词纯名词堆砌，看不出主谓宾和结论；改为 [主语 + 动词 + 核心判断]。",
                "snippet": title[:120],
            })

        # 2. Slide text wall & density checks
        wall_limit = 165 if has_table else 135
        dense_limit = 135 if has_table else 100
        if u_total > wall_limit:
            fails.append({
                "code": "SLIDE_TEXT_WALL",
                "slide": idx,
                "scope": "页内",
                "detail": f"页内文字过载（{u_total} 字单元 > 上限 {wall_limit}）；把解释和过程移入演讲备注，页面只留骨架。",
                "snippet": title[:80],
            })
        elif u_total > dense_limit:
            warns.append({
                "code": "SLIDE_TEXT_DENSE",
                "slide": idx,
                "scope": "页内",
                "detail": f"页内偏密（{u_total} 字单元，建议 35–95）。",
                "snippet": title[:80],
            })

        # 3. Bullet count & line length checks
        if b_cnt > 6:
            fails.append({
                "code": "TOO_MANY_BULLETS",
                "slide": idx,
                "scope": "页内",
                "detail": f"页内要点/正文共 {b_cnt} 行（硬上限 6 行，建议 2–4 条）；拆分页面或收进小表/讲稿。",
                "snippet": title[:80],
            })
        elif b_cnt > 4:
            warns.append({
                "code": "BULLETS_DENSE",
                "slide": idx,
                "scope": "页内",
                "detail": f"页内共 {b_cnt} 条要点（建议 2–4 条）。",
                "snippet": title[:80],
            })

        for li, line in enumerate(body_lines, 1):
            lu = count_units(line)
            if lu > 36:
                fails.append({
                    "code": "LONG_BULLET_LINE",
                    "slide": idx,
                    "scope": f"要点{li}",
                    "detail": f"单条要点长 {lu} 字单元（硬上限 36，建议 <=22）；把解释移入讲稿。",
                    "snippet": line[:120],
                })
            elif lu > 26:
                warns.append({
                    "code": "BULLET_LINE_DENSE",
                    "slide": idx,
                    "scope": f"要点{li}",
                    "detail": f"单条要点 {lu} 字单元（建议 <=22）。",
                    "snippet": line[:120],
                })
            lnums = count_ppt_numbers(line)
            if len(lnums) >= 4:
                fails.append({
                    "code": "NUMBER_DUMP_BULLET",
                    "slide": idx,
                    "scope": f"要点{li}",
                    "detail": f"单条要点塞入 {len(lnums)} 个数据数（{lnums[:5]}）；只留极值或区间，明细进表。",
                    "snippet": line[:120],
                })

        # 4. Slide-level numeric dump check
        if len(nums_non_table) >= 8 or (has_table and len(nums_all) >= 16):
            fails.append({
                "code": "NUMBER_DUMP_SLIDE",
                "slide": idx,
                "scope": "页内",
                "detail": f"单页数据过多（非表区 {len(nums_non_table)} 个，全页 {len(nums_all)} 个）；下沉到图表或极简小表。",
                "snippet": title[:80],
            })

        # 5. Notes copy-paste overlap check (catch either full-slide or subset verbatim copy)
        body_str = " ".join(body_lines)
        if count_cjk(body_str) >= 25 and count_cjk(notes) >= 30:
            bg = cjk_ngrams(body_str, 4)
            ng = cjk_ngrams(notes, 4)
            if bg and ng:
                overlap = len(bg & ng) / min(len(bg), len(ng))
                if overlap >= 0.70:
                    warns.append({
                        "code": "NOTES_COPY_PASTE",
                        "slide": idx,
                        "scope": "讲稿",
                        "detail": f"演讲备注与页内正文 4-gram 局部重合率达 {100*overlap:.0f}%；讲稿应口语化解释逻辑，不要照抄念字。",
                        "snippet": notes[:100],
                    })

    # Deck-level structural warnings
    n_content = len(content_units)
    if n_content >= 4 and notes_present / n_content < 0.5:
        warns.append({
            "code": "MISSING_SPEAKER_NOTES",
            "slide": 0,
            "scope": "全篇",
            "detail": f"仅 {notes_present}/{n_content} 页内容页配有演讲备注；眼耳分层要求关键页配有口播讲稿。",
            "snippet": "",
        })
    for t, cnt in title_counter.items():
        if cnt >= 2 and not EMPTY_TITLE_RE.match(t):
            warns.append({
                "code": "DUPLICATE_TITLES",
                "slide": 0,
                "scope": "全篇",
                "detail": f"多页使用完全相同的标题 '{t}' ({cnt} 次)；每页标题应体现该页独立推进。",
                "snippet": "",
            })
    mean_nums = round(statistics.mean(content_nums), 2) if content_nums else 0.0
    if n_content >= 3 and mean_nums > 4.0:
        warns.append({
            "code": "DECK_NUMBER_HEAVY",
            "slide": 0,
            "scope": "全篇",
            "detail": f"内容页平均非表数据达 {mean_nums} 个/页（建议 <=3.0/页）；整体偏向报数流水账。",
            "snippet": "",
        })
    distinct_short_codes = len(deck_short_codes)
    if distinct_short_codes >= 3:
        fails.append({
            "code": "OPAQUE_SHORT_CODE_DENSITY",
            "slide": 0,
            "scope": "全篇",
            "detail": f"全篇累计出现 {distinct_short_codes} 个无直观含义短代号 {deck_short_codes.most_common(8)}；请改用直观中文名称。",
            "snippet": "",
        })
    elif distinct_short_codes >= 1:
        warns.append({
            "code": "OPAQUE_SHORT_CODE_DENSITY",
            "slide": 0,
            "scope": "全篇",
            "detail": f"全篇出现 {distinct_short_codes} 个短代号 {deck_short_codes.most_common(4)}；建议替换为中文名称。",
            "snippet": "",
        })

    status = "PASS"
    if fails:
        status = "REVISE"
    elif len(warns) >= 3:
        status = "REVISE"
    elif warns:
        status = "PASS_WITH_WARNINGS"

    est_minutes = round(total_notes_cjk / 195.0, 1) if total_notes_cjk else 0.0

    return {
        "status": status,
        "metrics": {
            "total_slides": len(slides),
            "content_slides": n_content,
            "mean_content_units": round(statistics.mean(content_units), 1) if content_units else 0.0,
            "max_content_units": max(content_units) if content_units else 0,
            "slides_over_135_units": sum(1 for x in content_units if x > 135),
            "mean_nums_per_content_slide": mean_nums,
            "quote_count": total_quotes,
            "dash_count": total_dashes,
            "underscore_ids": total_underscore_ids,
            "internal_codes": total_internal_codes,
            "opaque_short_codes_distinct": distinct_short_codes,
            "obscure_svo_hits": total_obscure_svo,
            "notes_coverage_pct": round(100 * notes_present / n_content, 1) if n_content else 0.0,
            "total_notes_cjk": total_notes_cjk,
            "est_talk_minutes": est_minutes,
        },
        "fail_count": len(fails),
        "warn_count": len(warns),
        "fails": fails,
        "warns": warns,
        "slides": per_slide_summary,
    }


def main():
    parser = argparse.ArgumentParser(description="Audit Chinese PPT scripts (.md/.txt) or PowerPoint decks (.pptx).")
    parser.add_argument("path", nargs="?", help="Path to .pptx, .md, or .txt file")
    parser.add_argument("--text", help="Direct inline Markdown slide text to audit")
    parser.add_argument("--json", action="store_true", help="Print JSON output to stdout")
    parser.add_argument("--json-out", help="Write JSON audit report to file")
    args = parser.parse_args()

    if args.text is not None:
        slides = load_slides_from_markdown(args.text)
    elif args.path:
        ext = os.path.splitext(args.path)[1].lower()
        if ext == ".pptx":
            slides = load_slides_from_pptx(args.path)
        else:
            with open(args.path, "r", encoding="utf-8", errors="replace") as f:
                slides = load_slides_from_markdown(f.read())
    else:
        slides = load_slides_from_markdown(sys.stdin.read())

    res = audit_slides(slides)
    if args.json_out:
        out_p = Path(args.json_out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(res, indent=2, ensure_ascii=False), encoding="utf-8")

    if args.json:
        print(json.dumps(res, indent=2, ensure_ascii=False))
    else:
        m = res.get("metrics", {})
        print(f"STATUS: {res['status']}  (FAIL={res.get('fail_count', 0)}, WARN={res.get('warn_count', 0)})")
        if m:
            print(
                f"DECK   : total={m['total_slides']} slides (content={m['content_slides']}), "
                f"mean={m['mean_content_units']}u, max={m['max_content_units']}u, >135u={m['slides_over_135_units']}"
            )
            print(
                f"HYGIENE: nums/slide={m['mean_nums_per_content_slide']}, quotes={m['quote_count']}, dashes={m['dash_count']}, "
                f"obscure_svo={m['obscure_svo_hits']}, underscore_ids={m['underscore_ids']}, internal_codes={m['internal_codes']}, "
                f"short_codes={m['opaque_short_codes_distinct']}, notes={m['notes_coverage_pct']}% ({m['total_notes_cjk']} CJK, ~{m['est_talk_minutes']} min)"
            )
        if res.get("fails"):
            print("\n--- FAIL ITEMS (Must Fix) ---")
            for item in res["fails"][:30]:
                loc = f"[Slide {item['slide']}/{item['scope']}] " if item["slide"] else "[DECK] "
                print(f"  {loc}{item['code']}: {item['detail']}")
                if item["snippet"]:
                    print(f"       -> {item['snippet']}")
            if len(res["fails"]) > 30:
                print(f"  ... and {len(res['fails']) - 30} more FAIL items.")
        if res.get("warns"):
            print("\n--- WARN ITEMS (Review) ---")
            for item in res["warns"][:15]:
                loc = f"[Slide {item['slide']}/{item['scope']}] " if item["slide"] else "[DECK] "
                print(f"  {loc}{item['code']}: {item['detail']}")
                if item["snippet"]:
                    print(f"       -> {item['snippet']}")

    sys.exit(0 if res.get("status") in ("PASS", "PASS_WITH_WARNINGS") else 1)


if __name__ == "__main__":
    main()
