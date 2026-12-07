#!/usr/bin/env python3
"""
Deterministic Pragmatic Chinese Academic Writing Auditor (Mode A of pragmatic-chinese-writing, V1.0).

Pure Python 3.10+ standard library only (zero third-party dependencies).
Supports .docx, .md, .txt, --text, and stdin, plus optional --before parity check.

Empirically calibrated on 7 high-level Chinese empirical & review manuscripts
(50,774 body Chinese characters, 913 sentences, 2,520 comma-clauses):
  - Whole-sentence median ~55 zh chars (empirical 50-55, review 56-66), CV ~0.76
  - Comma-clause median 20 zh chars (P90 = 43 zh chars)
  - "的" density mean 1.88/sentence (~3.3 per 100 zh chars)
  - Paired quotes 0.41 per 1,000 zh chars (coined terms / named methods / rare vivid analogy only)
  - Zero em-dash insertions (——) in body prose, zero rhetorical ? / ! in body prose
  - Zero AI filler clichés, zero corporate/bureaucratic jargon, zero inflated literary verbs
  - Natural moderate light verbs (进行/存在/实现/开展 ~4.1/1k) allowed within cap; bloated chains FAIL

Usage:
    python chinese_academic_audit.py <file.docx_or_md_or_txt> [--mode empirical|review|proposal]
    python chinese_academic_audit.py <revised.docx> --before <original.docx> [--mode empirical]
    python chinese_academic_audit.py --text "粘贴中文段落..." [--json]
"""

from __future__ import annotations

import argparse
from collections import Counter
import json
import os
from pathlib import Path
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

W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W_PREFIX = "{" + W_URI + "}"

CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
UNIT_COUNT_RE = re.compile(
    r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]|(?:[A-Za-z0-9]+(?:[.\-'][A-Za-z0-9]+)*)"
)
URL_RE = re.compile(r"https?://\S+")
INLINE_CODE_RE = re.compile(r"`[^`\n]+`")

REFERENCE_HEADING_RE = re.compile(
    r"^(?:(?:\d+(?:\.\d+)*\.?\s*)|(?:[一二三四五六七八九十]+[、.\s]*))?"
    r"(?:参考文献|参考文献目录|主要参考文献|references|bibliography|literature\s+cited)\s*[:：]?$",
    re.I,
)
CAPTION_LINE_RE = re.compile(
    r"^(?:图|表|附表|附图|Fig\.?|Figure|Table)\s*[A-Za-z]?\d+(?:[.\-]\d+)?(?:\s|$|[：:.（(])",
    re.I,
)
MD_HEADING_RE = re.compile(r"^(#{1,6})\s+(.+?)\s*#*$")
CHINESE_SECTION_HEADING_RE = re.compile(
    r"^(?:"
    r"(?:摘要|摘\s*要|引言|前言|绪论|研究区概况|研究区域|材料与方法|研究方法|数据与方法|数据处理|"
    r"结果|主要结果|结果与分析|结果与讨论|讨论|讨论与分析|结论|主要结论|结语|总结与展望|研究展望|展望|"
    r"致谢|基金项目|作者贡献|数据可用性|参考文献)"
    r"|(?:\d+(?:\.\d+){0,2}\s+[\u4e00-\u9fffA-Za-z][\u4e00-\u9fffA-Za-z0-9、（）()\-—–\s]{1,40})"
    r"|(?:[一二三四五六七八九十]+、[\u4e00-\u9fffA-Za-z0-9、（）()]{1,36})"
    r"|(?:（[一二三四五六七八九十]+）[\u4e00-\u9fffA-Za-z0-9、（）()]{1,36})"
    r")\s*[:：]?$"
)
DOCX_HEADING_STYLE_RE = re.compile(r"^(?:heading\s*[1-6]|title|subtitle|标题\s*[1-6]|\d+)$", re.I)

# --- Hard FAIL Pattern Groups ---

HARD_BAN_GROUPS = [
    (
        "AI_CLICHE_FILLER",
        "AI空话与套话",
        re.compile(
            r"值得注意的是|总而言之|综上所述|不难发现|不难看出|显而易见|不可否认|毋庸置疑|"
            r"换言之|质言之|概而言之|归根结底|本质上(?:来说|来看|讲)|从某种意义上(?:来说|来看|讲)|"
            r"有鉴于此|众所周知|至关重要|前所未有|里程碑式?|革命性(?:突破|进展)?|划时代|"
            r"(?:填补|弥补)[\u4e00-\u9fffA-Za-z0-9]{0,12}空白|"
            r"提供[\u4e00-\u9fff]{0,6}(?:重要)?(?:理论支撑|科学依据|决策参考)|"
            r"在当今(?:时代|社会|背景下)|随着[\u4e00-\u9fffA-Za-z0-9]{2,18}的蓬勃发展|举世瞩目"
        ),
    ),
    (
        "CORPORATE_JARGON",
        "大厂黑话与公文官话",
        re.compile(
            r"赋能|抓手|闭环|颗粒度|拉齐|打通[\u4e00-\u9fff]{0,4}链路|全链路|"
            r"底层逻辑|顶层设计|痛点|破局|心智|组合拳|降维打击|双向奔赴|"
            r"全方位|立体化|深层次|提质增效|高质量落地|形成合力|有机结合|深度融合|"
            r"稳步推进|扎实开展|高度重视|进一步深化"
        ),
    ),
    (
        "INFLATED_LITERARY_WORD",
        "生僻装腔动名词或伪文言句式",
        re.compile(
            r"凸显|彰显|阐释|厘清|剖析|探析|甄别|遴选|研判|溯源|擘画|锚定|"
            r"掣肘|桎梏|藩篱|症结|梗阻|囿于|秉持|恪守|摒弃|维系|催生|钳制|"
            r"解构|重塑|嬗变|跃迁|撬动|倒逼|予以|"
            r"加以(?:分析|研究|探讨|评估|验证|利用|解决|完善|改进|说明|阐明)|"
            r"视域|图景|脉络|谱系|肌理|禀赋|质效|"
            r"范式重构|范式跃迁|范式转变|范式壁垒|深度耦合|多维耦合|协同调控|"
            r"系[\u4e00-\u9fffA-Za-z0-9]{2,16}所致|得以[\u4e00-\u9fff]{2,6}"
        ),
    ),
    (
        "LIGHT_VERB_BLOAT_CHAIN",
        "臃肿轻动词套壳链",
        re.compile(
            r"对[\u4e00-\u9fffA-Za-z0-9、（）()]{2,22}进行(?:了)?"
            r"(?:系统(?:的|性|化)?|全面(?:的)?|深入(?:的)?|精准(?:的)?|综合(?:的)?|多维度(?:的)?)"
            r"[\u4e00-\u9fff]{0,6}(?:分析|研究|评估|探讨|剖析|梳理|量化|估算|对比|测算)"
            r"|实现(?:了)?对[\u4e00-\u9fffA-Za-z0-9、]{2,20}的"
            r"(?:精准|全面|深度|有效|系统)[\u4e00-\u9fff]{0,4}(?:刻画|评估|量化|反演|调控|预测|监测)"
        ),
    ),
    (
        "AI_CONTRAST_TEMPLATE",
        "AI廉价对比或三连递进套壳",
        re.compile(
            r"(?:不是|并非)[\u4e00-\u9fffA-Za-z0-9、（）()]{1,18}[，,]?而是"
            r"|不仅[\u4e00-\u9fffA-Za-z0-9、]{2,22}[，,]?而且[\u4e00-\u9fffA-Za-z0-9、]{2,22}[，,]?更"
        ),
    ),
]

EM_DASH_PROSE_RE = re.compile(r"——|--")
EMOTIONAL_PUNCT_RE = re.compile(r"[？！]|(?<=[\u4e00-\u9fff])[?!]")

PAIRED_QUOTE_RE = re.compile(
    r"“[^”\n]{1,60}”|‘[^’\n]{1,60}’|「[^」\n]{1,60}」|『[^』\n]{1,60}』|\"[^\"\n]{1,60}\""
)
LIGHT_VERB_RE = re.compile(r"进行|存在|实现|开展")

HALFWIDTH_PUNCT_IN_ZH_RE = re.compile(r"[\u4e00-\u9fff][,;][\u4e00-\u9fff]")

UNDERSCORE_ID_RE = re.compile(r"(?<![A-Za-z0-9_])[A-Za-z][A-Za-z0-9]*(?:_[A-Za-z0-9]+)+(?![A-Za-z0-9_])")
INTERNAL_CODE_LABEL_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?:"
    r"(?:Option|Track|Gate|Workflow|Pipeline|Package|Scheme|Variant|Config|Setup|Submodel|Scenario|Baseline)\s*[-]?\s*(?:[A-Z]\d{0,2}[a-z]?|\d{1,2}[A-Za-z]?)"
    r"|Run\s*[-]?\s*\d{1,2}[A-Za-z]?"
    r"|Sol\d+|P0\d{2,}|v0\d+(?!\.\d)"
    r")(?![A-Za-z0-9_])"
)
CAMEL_CODE_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?:"
    r"[A-Z][a-z]{2,}[A-Z][a-z]{1,}[A-Za-z0-9]*"
    r"|[a-z]{2,}[A-Z][a-z]{2,}[A-Za-z0-9]*"
    r")(?![A-Za-z0-9_])"
)
ALLOWED_CAMEL_WORDS = {
    "ArcGIS", "PowerPoint", "GitHub", "GitLab", "LaTeX", "BibTeX", "EndNote", "NoteExpress",
    "NetCDF", "GeoTIFF", "WorldClim", "BioClim", "TerraClimate", "DayMet",
    "SciPy", "NumPy", "PyTorch", "TensorFlow", "LightGBM", "CatBoost", "XGBoost",
    "RandomForest", "OpenStreetMap", "EarthEngine", "GoogleEarth",
    "JavaScript", "TypeScript", "PostgreSQL", "MySQL", "SQLite",
    "FluxNet", "AmeriFlux", "EuroFlux", "ChinaFlux", "ChinaFLUX", "BioScience", "GeoHealth",
    "OneEarth", "SciData", "NatCommun", "GlobalChange", "DeVries", "VanDer", "McMaster",
    "MacArthur", "PubMed", "CrossRef", "ScienceDirect", "ResearchGate", "WordPress",
}

MODE_PROFILES = {
    "empirical": {
        "label": "实证论文",
        "median_warn": 85.0,
        "super_long_sent": 130,
        "super_long_fail_pct": 15.0,
    },
    "review": {
        "label": "中文综述/专著",
        "median_warn": 95.0,
        "super_long_sent": 150,
        "super_long_fail_pct": 18.0,
    },
    "proposal": {
        "label": "基金/开题/可行性报告",
        "median_warn": 85.0,
        "super_long_sent": 135,
        "super_long_fail_pct": 15.0,
    },
}


def count_zh(text: str) -> int:
    return len(CJK_RE.findall(text))


def count_units(text: str) -> int:
    return len(UNIT_COUNT_RE.findall(text))


def strip_urls_and_code(text: str) -> str:
    s = URL_RE.sub(" ", text)
    s = INLINE_CODE_RE.sub(" ", s)
    return s


def snippet(text: str, start: int, end: int, pad: int = 18) -> str:
    s = max(0, start - pad)
    e = min(len(text), end + pad)
    out = text[s:e].replace("\n", " ").strip()
    if s > 0:
        out = "…" + out
    if e < len(text):
        out = out + "…"
    return out


# ---------------------------------------------------------------------------
# Document Loading (DOCX & Markdown/Text)
# ---------------------------------------------------------------------------

def _docx_para_accepted_text(p_elem: ET.Element) -> str:
    parts: list[str] = []

    def walk(node: ET.Element, in_del: bool = False):
        tag = node.tag
        if tag in (W_PREFIX + "del", W_PREFIX + "moveFrom"):
            return
        if tag == W_PREFIX + "t" and not in_del:
            if node.text:
                parts.append(node.text)
        elif tag == W_PREFIX + "tab" and not in_del:
            parts.append(" ")
        elif tag in (W_PREFIX + "br", W_PREFIX + "cr") and not in_del:
            parts.append("\n")
        for child in node:
            walk(child, in_del)

    walk(p_elem, False)
    return "".join(parts)


def _docx_para_style(p_elem: ET.Element) -> str:
    ppr = p_elem.find(W_PREFIX + "pPr")
    if ppr is None:
        return ""
    pstyle = ppr.find(W_PREFIX + "pStyle")
    if pstyle is None:
        return ""
    return pstyle.attrib.get(W_PREFIX + "val", "")


def load_document_sections(path: str | None = None, text: str | None = None) -> list[dict]:
    """Return list of sections: [{section: str, paragraphs: [str], headings: [str]}]."""
    if text is not None:
        return _parse_markdown_or_text(text)
    if path is None:
        return _parse_markdown_or_text(sys.stdin.read())
    p = Path(path)
    if p.suffix.lower() == ".docx":
        return _parse_docx(p)
    return _parse_markdown_or_text(p.read_text(encoding="utf-8", errors="replace"))


def _parse_docx(path: Path) -> list[dict]:
    with zipfile.ZipFile(path, "r") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    body = root.find(W_PREFIX + "body")
    if body is None:
        return [{"section": "正文", "paragraphs": [], "headings": []}]

    sections: list[dict] = []
    cur = {"section": "正文", "paragraphs": [], "headings": []}

    for child in body:
        if child.tag != W_PREFIX + "p":
            continue
        raw = _docx_para_accepted_text(child).strip()
        if not raw:
            continue
        if REFERENCE_HEADING_RE.match(raw):
            break
        style = _docx_para_style(child)
        is_heading = bool(DOCX_HEADING_STYLE_RE.match(style)) or (
            len(raw) <= 45 and not raw.endswith(("。", "！", "？", "；")) and bool(CHINESE_SECTION_HEADING_RE.match(raw))
        )
        if is_heading:
            if cur["paragraphs"] or cur["headings"]:
                sections.append(cur)
            cur = {"section": raw, "paragraphs": [], "headings": [raw]}
            continue
        if CAPTION_LINE_RE.match(raw) and len(raw) <= 120:
            continue
        cur["paragraphs"].append(raw)

    if cur["paragraphs"] or cur["headings"] or not sections:
        sections.append(cur)
    return sections


def _parse_markdown_or_text(raw_text: str) -> list[dict]:
    text = raw_text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    # Strip YAML frontmatter
    if text.startswith("---\n"):
        end_fm = text.find("\n---", 4)
        if end_fm != -1:
            text = text[end_fm + 4 :].lstrip("\n")

    sections: list[dict] = []
    cur = {"section": "正文", "paragraphs": [], "headings": []}
    in_code_fence = False
    buf: list[str] = []

    def flush_buf():
        if not buf:
            return
        para = " ".join(x.strip() for x in buf if x.strip()).strip()
        buf.clear()
        if not para:
            return
        if CAPTION_LINE_RE.match(para) and len(para) <= 120:
            return
        cur["paragraphs"].append(para)

    for line in text.split("\n"):
        s = line.strip()
        if s.startswith("```"):
            flush_buf()
            in_code_fence = not in_code_fence
            continue
        if in_code_fence:
            continue
        if not s:
            flush_buf()
            continue
        if re.fullmatch(r"[-*_]{3,}", s):
            flush_buf()
            continue
        if s.startswith("|") and s.endswith("|"):
            flush_buf()
            continue
        if s.startswith("![") and "](" in s:
            flush_buf()
            continue
        if s.startswith(">"):
            s = s.lstrip(">").strip()
            if not s:
                flush_buf()
                continue

        m_md = MD_HEADING_RE.match(s)
        if m_md:
            flush_buf()
            h_txt = m_md.group(2).strip()
            if REFERENCE_HEADING_RE.match(h_txt):
                break
            if cur["paragraphs"] or cur["headings"]:
                sections.append(cur)
            cur = {"section": h_txt, "paragraphs": [], "headings": [h_txt]}
            continue

        if REFERENCE_HEADING_RE.match(s):
            flush_buf()
            break

        if (
            len(s) <= 45
            and not s.endswith(("。", "！", "？", "；"))
            and CHINESE_SECTION_HEADING_RE.match(s)
        ):
            flush_buf()
            if cur["paragraphs"] or cur["headings"]:
                sections.append(cur)
            cur = {"section": s, "paragraphs": [], "headings": [s]}
            continue

        # Strip markdown bullet markers cleanly
        s_clean = re.sub(r"^(?:[-*+]\s+)", "", s)
        # Strip inline markdown bold/italic markers so phrase checks work cleanly
        s_clean = re.sub(r"\*\*([^*]+)\*\*", r"\1", s_clean)
        buf.append(s_clean)

    flush_buf()
    if cur["paragraphs"] or cur["headings"] or not sections:
        sections.append(cur)
    return sections


# ---------------------------------------------------------------------------
# Parity Check (--before)
# ---------------------------------------------------------------------------

def evaluate_section_parity(
    before_sections: list[dict],
    after_sections: list[dict],
    max_section_drift: float = 0.08,
    target_section_drift: float = 0.05,
    max_total_drift: float = 0.05,
    short_section_floor: int = 25,
) -> dict:
    b_rows = [
        {"section": s["section"], "units": sum(count_units(p) for p in s["paragraphs"])}
        for s in before_sections
        if s["paragraphs"]
    ]
    a_rows = [
        {"section": s["section"], "units": sum(count_units(p) for p in s["paragraphs"])}
        for s in after_sections
        if s["paragraphs"]
    ]

    rows = []
    fails = []
    warns = []

    if len(b_rows) != len(a_rows):
        fails.append(
            f"分节数量变化：原稿 {len(b_rows)} 节 ({[r['section'] for r in b_rows]})，"
            f"改后 {len(a_rows)} 节 ({[r['section'] for r in a_rows]})"
        )

    for i in range(min(len(b_rows), len(a_rows))):
        name = b_rows[i]["section"]
        bu = b_rows[i]["units"]
        au = a_rows[i]["units"]
        delta = au - bu
        drift = (delta / bu) if bu > 0 else (0.0 if au == 0 else 1.0)
        hard_cap = max(short_section_floor, round(bu * max_section_drift))
        soft_cap = max(15, round(bu * target_section_drift))
        if abs(delta) > hard_cap:
            st = "FAIL"
            fails.append(f"节[{name}]字数漂移超上限：{bu} -> {au} ({delta:+d}, {drift*100:+.1f}%，上限 ±{max_section_drift*100:.0f}%)")
        elif abs(delta) > soft_cap:
            st = "WARN"
            warns.append(f"节[{name}]字数偏离理想区间：{bu} -> {au} ({delta:+d}, {drift*100:+.1f}%，建议 <= ±{target_section_drift*100:.0f}%)")
        else:
            st = "PASS"
        rows.append({
            "section": name,
            "before_units": bu,
            "after_units": au,
            "delta": delta,
            "drift_pct": round(drift * 100, 1),
            "status": st,
        })

    tot_b = sum(r["units"] for r in b_rows)
    tot_a = sum(r["units"] for r in a_rows)
    tot_delta = tot_a - tot_b
    tot_drift = (tot_delta / tot_b) if tot_b > 0 else 0.0
    tot_cap = max(short_section_floor, round(tot_b * max_total_drift))
    if abs(tot_delta) > tot_cap:
        tot_st = "FAIL"
        fails.append(f"全篇总字数漂移超上限：{tot_b} -> {tot_a} ({tot_delta:+d}, {tot_drift*100:+.1f}%，上限 ±{max_total_drift*100:.0f}%)")
    else:
        tot_st = "PASS"

    return {
        "status": "FAIL" if fails else ("PASS_WITH_WARNINGS" if warns else "PASS"),
        "sections": rows,
        "total": {
            "before_units": tot_b,
            "after_units": tot_a,
            "delta": tot_delta,
            "drift_pct": round(tot_drift * 100, 1),
            "status": tot_st,
        },
        "fails": fails,
        "warns": warns,
    }


# ---------------------------------------------------------------------------
# Core Auditor
# ---------------------------------------------------------------------------

def audit_sections(
    sections: list[dict],
    mode: str = "empirical",
    before_sections: list[dict] | None = None,
) -> dict:
    prof = MODE_PROFILES.get(mode, MODE_PROFILES["empirical"])
    fails: list[dict] = []
    warns: list[dict] = []

    all_paras: list[tuple[str, int, str]] = []
    for sec in sections:
        sec_name = sec["section"]
        for p_idx, p_txt in enumerate(sec["paragraphs"], 1):
            all_paras.append((sec_name, p_idx, p_txt))

    full_body = "\n".join(p for _, _, p in all_paras)
    total_zh = count_zh(full_body)
    total_units = count_units(full_body)

    if total_zh == 0:
        return {
            "status": "FAIL",
            "mode": mode,
            "fail_count": 1,
            "warn_count": 0,
            "metrics": {"total_zh": 0, "total_units": 0, "paragraphs": 0},
            "fails": [{"code": "EMPTY_INPUT", "section": "全文", "detail": "未检测到可审计的中文正文段落。", "snippet": ""}],
            "warns": [],
            "parity": None,
        }

    # Sentence & comma-clause segmentation
    sentences: list[tuple[str, str]] = []
    clauses: list[tuple[str, str]] = []
    quote_hits: list[tuple[str, str]] = []
    light_verb_hits = Counter()
    para_open_seq_hits = set()
    scaffold_words_seen = set()

    for sec_name, p_idx, para in all_paras:
        clean = strip_urls_and_code(para)
        loc = f"{sec_name}#P{p_idx}"

        # 1. Hard ban groups
        for code, label, rx in HARD_BAN_GROUPS:
            for m in rx.finditer(clean):
                fails.append({
                    "code": code,
                    "section": loc,
                    "detail": f"命中{label}「{m.group(0)}」；请删除或改写为平实学术表达。",
                    "snippet": snippet(clean, m.start(), m.end()),
                })

        # 2. Em-dash in prose (—— or --)
        for m in EM_DASH_PROSE_RE.finditer(clean):
            fails.append({
                "code": "EM_DASH_IN_PROSE",
                "section": loc,
                "detail": "正文出现破折号插句（——/--）；请改为括号补充或拆成两个短句。",
                "snippet": snippet(clean, m.start(), m.end()),
            })

        # 3. Emotional punctuation (？ / ！）
        for m in EMOTIONAL_PUNCT_RE.finditer(clean):
            fails.append({
                "code": "EMOTIONAL_PUNCTUATION",
                "section": loc,
                "detail": f"正文出现情绪化标点「{m.group(0)}」；中文学术正文应改用陈述句。",
                "snippet": snippet(clean, m.start(), m.end()),
            })

        # 4. Internal codes / underscore identifiers
        for m in UNDERSCORE_ID_RE.finditer(clean):
            fails.append({
                "code": "INTERNAL_CODE_OR_UNDERSCORE",
                "section": loc,
                "detail": f"正文泄露带下划线代码名或伪下标「{m.group(0)}」；请改为中文物理名称或正规下标。",
                "snippet": snippet(clean, m.start(), m.end()),
            })
        for m in INTERNAL_CODE_LABEL_RE.finditer(clean):
            fails.append({
                "code": "INTERNAL_CODE_OR_UNDERSCORE",
                "section": loc,
                "detail": f"正文泄露内部方案/运行/版本代号「{m.group(0)}」；请改用直观中文名称。",
                "snippet": snippet(clean, m.start(), m.end()),
            })
        for m in CAMEL_CODE_RE.finditer(clean):
            tok = m.group(0)
            if tok not in ALLOWED_CAMEL_WORDS:
                fails.append({
                    "code": "INTERNAL_CODE_OR_UNDERSCORE",
                    "section": loc,
                    "detail": f"正文疑似泄露代码驼峰变量「{tok}」；如非专有软件名请改为中文表达。",
                    "snippet": snippet(clean, m.start(), m.end()),
                })

        # 5. Half-width punctuation glued inside Chinese prose
        for m in HALFWIDTH_PUNCT_IN_ZH_RE.finditer(clean):
            warns.append({
                "code": "HALFWIDTH_PUNCT_IN_ZH",
                "section": loc,
                "detail": f"中文句子内混用半角标点「{m.group(0)}」；请统一使用全角中文标点。",
                "snippet": snippet(clean, m.start(), m.end()),
            })

        # 6. Paired quotes (counted across doc, thresholded later)
        for m in PAIRED_QUOTE_RE.finditer(clean):
            quote_hits.append((loc, m.group(0)))

        # 7. Light verbs
        for m in LIGHT_VERB_RE.finditer(clean):
            light_verb_hits[m.group(0)] += 1

        # 8. Mechanical scaffolding detectors
        for kw in ("首先", "其次", "再次", "最后"):
            if re.search(rf"(?:^|[。；！？?!])\s*{kw}[，,、：:]", clean):
                scaffold_words_seen.add(kw)
        m_ord = re.match(r"^(第[一二三])[，,、：:]", clean)
        if m_ord:
            para_open_seq_hits.add(m_ord.group(1))

        # 9. Split into sentences and comma-clauses
        for raw_s in re.split(r"[。！？]", clean):
            s = raw_s.strip()
            if count_zh(s) >= 4:
                sentences.append((loc, s))
                for raw_c in re.split(r"[，；：]", s):
                    c = raw_c.strip()
                    if count_zh(c) >= 3:
                        clauses.append((loc, c))

    # --- Document-level checks ---

    # Mechanical scaffolding (首先 + 其次 + 最后/再次, or 第一/第二/第三 paragraph sequence)
    if "首先" in scaffold_words_seen and "其次" in scaffold_words_seen and (
        "最后" in scaffold_words_seen or "再次" in scaffold_words_seen
    ):
        fails.append({
            "code": "MECHANICAL_SCAFFOLDING",
            "section": "全文",
            "detail": "正文出现机械三段式「首先……其次……最后/再次……」排比；请改用段内紧凑编号 1) 2) 3) 或 ①②③。",
            "snippet": "",
        })
    if {"第一", "第二", "第三"}.issubset(para_open_seq_hits):
        fails.append({
            "code": "MECHANICAL_SCAFFOLDING",
            "section": "全文",
            "detail": "多段段首机械套用「第一，/第二，/第三，」；请合并逻辑并改用段内 1) 2) 3) 或自然主语开头。",
            "snippet": "",
        })

    # Concept quotes density
    quote_count = len(quote_hits)
    quote_per_1k = round(quote_count * 1000.0 / total_zh, 2)
    if quote_count >= 3 and quote_per_1k > 2.5:
        fails.append({
            "code": "CONCEPT_QUOTE_OVERUSE",
            "section": "全文",
            "detail": f"正文成对引号过多（共 {quote_count} 处，{quote_per_1k}/千字，上限 <= 2.5/千字）；示例：{[q[1] for q in quote_hits[:5]]}。仅首提术语或方法名可加引号。",
            "snippet": "",
        })
    elif quote_count >= 2 and quote_per_1k > 1.0:
        warns.append({
            "code": "CONCEPT_QUOTE_OVERUSE",
            "section": "全文",
            "detail": f"正文引号偏多（共 {quote_count} 处，{quote_per_1k}/千字，实证基线 0.41/千字）；请检查是否为普通词套概念引号：{[q[1] for q in quote_hits[:5]]}。",
            "snippet": "",
        })

    # Light verbs density (calibrated: natural ~4.1/1k; require absolute floor to avoid short-excerpt noise)
    lv_total = sum(light_verb_hits.values())
    lv_per_1k = round(lv_total * 1000.0 / total_zh, 2)
    if total_zh >= 250:
        if lv_total >= 6 and lv_per_1k > 13.0:
            fails.append({
                "code": "LIGHT_VERB_DENSITY",
                "section": "全文",
                "detail": f"轻动词（进行/存在/实现/开展）严重泛滥：{lv_total} 次（{lv_per_1k}/千字，实证基线 4.1/千字，上限 <= 13.0/千字），分布 {dict(light_verb_hits)}。",
                "snippet": "",
            })
        elif lv_total >= 4 and lv_per_1k > 8.0:
            warns.append({
                "code": "LIGHT_VERB_DENSITY",
                "section": "全文",
                "detail": f"轻动词偏密：{lv_total} 次（{lv_per_1k}/千字，建议 <= 8.0/千字），分布 {dict(light_verb_hits)}；可改用直接实义动词。",
                "snippet": "",
            })

    # Sentence length & burstiness
    sent_lens = [count_zh(s) for _, s in sentences]
    med_sent = round(statistics.median(sent_lens), 1) if sent_lens else 0.0
    mean_sent = round(statistics.mean(sent_lens), 1) if sent_lens else 0.0
    cv_sent = (
        round(statistics.stdev(sent_lens) / mean_sent, 2)
        if len(sent_lens) >= 2 and mean_sent > 0
        else 0.0
    )
    super_long_sents = [(loc, s, count_zh(s)) for loc, s in sentences if count_zh(s) > prof["super_long_sent"]]
    super_long_pct = round(100.0 * len(super_long_sents) / len(sentences), 1) if sentences else 0.0

    if med_sent > prof["median_warn"]:
        warns.append({
            "code": "SENTENCE_LENGTH_HIGH",
            "section": "全文",
            "detail": f"[{prof['label']}] 整句中位长度偏长（{med_sent} 字，建议 <= {int(prof['median_warn'])} 字）；请拆开多步因果。",
            "snippet": "",
        })
    if len(sentences) >= 6 and cv_sent < 0.22:
        warns.append({
            "code": "LOW_RHYTHM_BURSTINESS",
            "section": "全文",
            "detail": f"句长过于整齐呆板（变异系数 CV={cv_sent} < 0.22，真实语料约 0.76）；建议交错使用短判断句与复合分析句。",
            "snippet": "",
        })
    if len(super_long_sents) >= 2 and super_long_pct > prof["super_long_fail_pct"]:
        fails.append({
            "code": "SUPER_LONG_SENTENCES",
            "section": super_long_sents[0][0],
            "detail": f"超长句（>{prof['super_long_sent']} 字）占比过高：{len(super_long_sents)}/{len(sentences)}（{super_long_pct}%）；请拆分长句。",
            "snippet": super_long_sents[0][1][:60] + "…",
        })
    elif super_long_sents:
        warns.append({
            "code": "SUPER_LONG_SENTENCES",
            "section": super_long_sents[0][0],
            "detail": f"发现 {len(super_long_sents)} 个超长句（>{prof['super_long_sent']} 字，最长 {max(x[2] for x in super_long_sents)} 字）；建议拆成两句。",
            "snippet": super_long_sents[0][1][:60] + "…",
        })

    # Comma-clause bloat (empirical median = 20 zh chars, P90 = 43)
    clause_lens = [count_zh(c) for _, c in clauses]
    med_clause = round(statistics.median(clause_lens), 1) if clause_lens else 0.0
    bloated_clauses = [(loc, c, count_zh(c)) for loc, c in clauses if count_zh(c) > 50]
    bloated_pct = round(100.0 * len(bloated_clauses) / len(clauses), 1) if clauses else 0.0
    if len(bloated_clauses) >= 2 and bloated_pct > 25.0:
        fails.append({
            "code": "COMMA_CLAUSE_BLOAT",
            "section": bloated_clauses[0][0],
            "detail": f"逗号分句过长（>50 字）占比达 {bloated_pct}%（{len(bloated_clauses)}/{len(clauses)}，实证基线中位 20 字）；请砍定语堆叠。",
            "snippet": bloated_clauses[0][1][:55] + "…",
        })
    elif (bloated_clauses and bloated_pct > 12.0) or any(x[2] > 75 for x in bloated_clauses):
        worst = max(bloated_clauses, key=lambda x: x[2])
        warns.append({
            "code": "COMMA_CLAUSE_BLOAT",
            "section": worst[0],
            "detail": f"存在过长逗号分句（>50 字共 {len(bloated_clauses)} 处，占比 {bloated_pct}%，最长 {worst[2]} 字，基线中位 20 字）。",
            "snippet": worst[1][:55] + "…",
        })

    # "的" density (empirical mean = 1.88/sent ~ 3.3 per 100 zh chars)
    total_de = full_body.count("的")
    de_per_100 = round(total_de * 100.0 / total_zh, 2)
    de_per_sent = round(total_de / len(sentences), 2) if sentences else 0.0
    if total_zh >= 150:
        if de_per_100 > 8.5:
            fails.append({
                "code": "DE_DENSITY_OVERLOAD",
                "section": "全文",
                "detail": f"「的」字堆叠过多：{de_per_100}/百字（句均 {de_per_sent}，实证基线约 3.3/百字，上限 <= 8.5/百字）；请把多重定语改写成主动动词短句。",
                "snippet": "",
            })
        elif de_per_100 > 6.5:
            warns.append({
                "code": "DE_DENSITY_OVERLOAD",
                "section": "全文",
                "detail": f"「的」字偏密：{de_per_100}/百字（句均 {de_per_sent}，建议 <= 6.5/百字）。",
                "snippet": "",
            })
    stacked_de_clauses = [(loc, c, c.count("的")) for loc, c in clauses if c.count("的") >= 4]
    if stacked_de_clauses:
        loc, c_txt, c_cnt = stacked_de_clauses[0]
        warns.append({
            "code": "DE_CLAUSE_STACK",
            "section": loc,
            "detail": f"单分句连叠 {c_cnt} 个「的」（共 {len(stacked_de_clauses)} 处）；建议拆分定语从句。",
            "snippet": c_txt[:55],
        })

    # Optional --before parity check
    parity_res = None
    if before_sections is not None:
        parity_res = evaluate_section_parity(before_sections, sections)
        for msg in parity_res["fails"]:
            fails.append({"code": "SECTION_CHAR_PARITY", "section": "分节字数", "detail": msg, "snippet": ""})
        for msg in parity_res["warns"]:
            warns.append({"code": "SECTION_CHAR_PARITY", "section": "分节字数", "detail": msg, "snippet": ""})

    status = "FAIL" if fails else ("PASS_WITH_WARNINGS" if warns else "READY")

    return {
        "status": status,
        "mode": mode,
        "fail_count": len(fails),
        "warn_count": len(warns),
        "metrics": {
            "paragraphs": len(all_paras),
            "sentences": len(sentences),
            "comma_clauses": len(clauses),
            "total_zh": total_zh,
            "total_units": total_units,
            "median_sentence_zh": med_sent,
            "mean_sentence_zh": mean_sent,
            "sentence_cv": cv_sent,
            "median_clause_zh": med_clause,
            "bloated_clauses_over_50": len(bloated_clauses),
            "de_per_100_zh": de_per_100,
            "de_per_sentence": de_per_sent,
            "quotes_count": quote_count,
            "quotes_per_1k_zh": quote_per_1k,
            "light_verbs_total": lv_total,
            "light_verbs_per_1k_zh": lv_per_1k,
        },
        "fails": fails,
        "warns": warns,
        "parity": parity_res,
    }


def format_report(res: dict) -> str:
    m = res["metrics"]
    lines = [
        f"STATUS: {res['status']}  (FAIL={res['fail_count']}, WARN={res['warn_count']}, mode={res['mode']})",
        f"RHYTHM : zh={m.get('total_zh', 0)}, sents={m.get('sentences', 0)} "
        f"(median={m.get('median_sentence_zh', 0)}字, CV={m.get('sentence_cv', 0)}), "
        f"clauses={m.get('comma_clauses', 0)} (median={m.get('median_clause_zh', 0)}字, >50字={m.get('bloated_clauses_over_50', 0)})",
        f"DICTION: 的={m.get('de_per_100_zh', 0)}/百字 (句均{m.get('de_per_sentence', 0)}), "
        f"引号={m.get('quotes_count', 0)} ({m.get('quotes_per_1k_zh', 0)}/千字), "
        f"轻动词={m.get('light_verbs_total', 0)} ({m.get('light_verbs_per_1k_zh', 0)}/千字)",
    ]
    if res.get("parity"):
        p = res["parity"]
        tot = p["total"]
        lines.append(
            f"PARITY : {p['status']} | total={tot['before_units']}->{tot['after_units']} "
            f"({tot['delta']:+d}, {tot['drift_pct']:+.1f}%)"
        )
    if res["fails"]:
        lines.append("\n--- FAIL ITEMS (必须修改) ---")
        for item in res["fails"][:30]:
            lines.append(f"  [{item['section']}] {item['code']}: {item['detail']}")
            if item.get("snippet"):
                lines.append(f"       -> {item['snippet']}")
        if len(res["fails"]) > 30:
            lines.append(f"  ... 其余 {len(res['fails']) - 30} 项省略")
    if res["warns"]:
        lines.append("\n--- WARN ITEMS (建议复查) ---")
        for item in res["warns"][:20]:
            lines.append(f"  [{item['section']}] {item['code']}: {item['detail']}")
            if item.get("snippet"):
                lines.append(f"       -> {item['snippet']}")
    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description="Audit Chinese academic manuscripts (.docx/.md/.txt) for pragmatic style and AI clichés.")
    parser.add_argument("path", nargs="?", help="Path to .docx, .md, or .txt file")
    parser.add_argument("--text", help="Direct Chinese prose text to audit")
    parser.add_argument("--mode", choices=["empirical", "review", "proposal"], default="empirical")
    parser.add_argument("--before", help="Optional original .docx/.md/.txt file to verify per-section char parity")
    parser.add_argument("--json", action="store_true", help="Print JSON output to stdout")
    parser.add_argument("--json-out", help="Write JSON audit report to file")
    args = parser.parse_args()

    sections = load_document_sections(path=args.path, text=args.text)
    before_sections = load_document_sections(path=args.before) if args.before else None
    res = audit_sections(sections, mode=args.mode, before_sections=before_sections)

    if args.json_out:
        out_p = Path(args.json_out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")

    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(format_report(res))

    sys.exit(0 if res["status"] in ("READY", "PASS_WITH_WARNINGS") else 1)


if __name__ == "__main__":
    main()
