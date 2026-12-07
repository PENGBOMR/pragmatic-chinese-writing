#!/usr/bin/env python3
"""
Zero-dependency unittest suite for pragmatic-chinese-writing (V1.0).
Covers Mode A (academic/technical prose + protected DOCX track changes),
Mode B (Chinese PPT Markdown + pure-stdlib .pptx auditing), and public-repo hygiene.

Run with:
    python -B tests/test_pragmatic_chinese_writing.py
"""

from __future__ import annotations

import json
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile

ROOT = Path(__file__).resolve().parent.parent
PROSE_AUDIT_SCRIPT = ROOT / "scripts" / "chinese_academic_audit.py"
TRACK_SCRIPT = ROOT / "scripts" / "chinese_track_changes.py"
PPT_AUDIT_SCRIPT = ROOT / "scripts" / "chinese_ppt_audit.py"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def run_py(
    script: Path,
    *args: str,
    env_overrides: dict[str, str] | None = None,
) -> subprocess.CompletedProcess[str]:
    env = os.environ.copy()
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    if env_overrides:
        env.update(env_overrides)
    return subprocess.run(
        [sys.executable, "-B", str(script), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
    )


def run_ppt_audit_without_python_pptx(*cli_args: str) -> subprocess.CompletedProcess[str]:
    """Run chinese_ppt_audit.py in a subprocess where python-pptx is unavailable."""
    harness = (
        "import importlib.util, sys\n"
        "sys.modules['pptx'] = None\n"
        "sys.modules['pptx.enum'] = None\n"
        "sys.modules['pptx.enum.shapes'] = None\n"
        "script_path = sys.argv[1]\n"
        "sys.argv = [script_path] + sys.argv[2:]\n"
        "spec = importlib.util.spec_from_file_location('chinese_ppt_audit_stdlib_test', script_path)\n"
        "mod = importlib.util.module_from_spec(spec)\n"
        "spec.loader.exec_module(mod)\n"
        "assert mod.Presentation is None, 'Expected python-pptx to be blocked'\n"
        "mod.main()\n"
    )
    env = os.environ.copy()
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    return subprocess.run(
        [sys.executable, "-B", "-c", harness, str(PPT_AUDIT_SCRIPT), *cli_args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
    )


def _xml_escape(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def make_synthetic_docx(path: Path, body_xml_inner: str) -> None:
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        "</Types>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )
    settings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:settings xmlns:w="{W_NS}"><w:zoom w:percent="100"/></w:settings>'
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W_NS}"><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>'
    )
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
        f"<w:body>{body_xml_inner}<w:sectPr/></w:body></w:document>"
    )
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/_rels/document.xml.rels", doc_rels)
        zf.writestr("word/settings.xml", settings_xml)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/document.xml", document_xml)


def _pptx_para_xml(text: str, sz_hundredths: int = 1800, bold: bool = False) -> str:
    b_attr = ' b="1"' if bold else ""
    return (
        "<a:p>"
        f'<a:r><a:rPr lang="zh-CN" sz="{sz_hundredths}"{b_attr}/>'
        f"<a:t>{_xml_escape(text)}</a:t></a:r>"
        "</a:p>"
    )


def _pptx_slide_xml(
    title: str,
    bullets: list[str],
    table_rows: list[list[str]] | None = None,
) -> str:
    shapes: list[str] = []
    if title:
        shapes.append(
            "<p:sp>"
            "<p:nvSpPr>"
            '<p:cNvPr id="2" name="Title 1"/>'
            "<p:cNvSpPr/>"
            '<p:nvPr><p:ph type="title"/></p:nvPr>'
            "</p:nvSpPr>"
            '<p:spPr><a:xfrm><a:off x="457200" y="274638"/><a:ext cx="8229600" cy="700000"/></a:xfrm></p:spPr>'
            "<p:txBody><a:bodyPr/><a:lstStyle/>"
            + _pptx_para_xml(title, sz_hundredths=2800, bold=True)
            + "</p:txBody></p:sp>"
        )
    if bullets:
        bullet_paras = "".join(_pptx_para_xml(line, sz_hundredths=1800, bold=False) for line in bullets)
        shapes.append(
            "<p:sp>"
            "<p:nvSpPr>"
            '<p:cNvPr id="3" name="Content Placeholder 2"/>'
            "<p:cNvSpPr/>"
            '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr>'
            "</p:nvSpPr>"
            '<p:spPr><a:xfrm><a:off x="457200" y="1300000"/><a:ext cx="8229600" cy="4000000"/></a:xfrm></p:spPr>'
            f"<p:txBody><a:bodyPr/><a:lstStyle/>{bullet_paras}</p:txBody>"
            "</p:sp>"
        )
    if table_rows:
        n_cols = max(len(r) for r in table_rows)
        grid_cols = "".join('<a:gridCol w="2500000"/>' for _ in range(n_cols))
        rows_xml = []
        for row in table_rows:
            cells_xml = "".join(
                "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>"
                + _pptx_para_xml(cell, sz_hundredths=1400, bold=False)
                + "</a:txBody><a:tcPr/></a:tc>"
                for cell in row
            )
            rows_xml.append(f'<a:tr h="370840">{cells_xml}</a:tr>')
        shapes.append(
            "<p:graphicFrame>"
            "<p:nvGraphicFramePr>"
            '<p:cNvPr id="4" name="Table 3"/>'
            "<p:cNvGraphicFramePr/>"
            "<p:nvPr/>"
            "</p:nvGraphicFramePr>"
            '<p:xfrm><a:off x="457200" y="3400000"/><a:ext cx="8229600" cy="2200000"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            f"<a:tbl><a:tblPr/><a:tblGrid>{grid_cols}</a:tblGrid>{''.join(rows_xml)}</a:tbl>"
            "</a:graphicData></a:graphic>"
            "</p:graphicFrame>"
        )

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sld xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        "<p:grpSpPr/>"
        f"{''.join(shapes)}"
        "</p:spTree></p:cSld></p:sld>"
    )


def _pptx_notes_xml(notes_text: str, slide_num: int) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:notes xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        "<p:grpSpPr/>"
        "<p:sp>"
        '<p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr/>'
        '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        "<p:spPr/>"
        "<p:txBody><a:bodyPr/><a:lstStyle/>"
        + _pptx_para_xml(notes_text, sz_hundredths=1200)
        + "</p:txBody></p:sp>"
        "<p:sp>"
        '<p:nvSpPr><p:cNvPr id="3" name="Slide Number"/><p:cNvSpPr/>'
        '<p:nvPr><p:ph type="sldNum" idx="10"/></p:nvPr></p:nvSpPr>'
        "<p:spPr/>"
        "<p:txBody><a:bodyPr/><a:lstStyle/>"
        + _pptx_para_xml(str(slide_num), sz_hundredths=1000)
        + "</p:txBody></p:sp>"
        "</p:spTree></p:cSld></p:notes>"
    )


def make_synthetic_pptx(
    path: Path,
    slides_spec: list[dict],
    slide_order: list[int] | None = None,
) -> None:
    """Build a minimal OOXML .pptx package using pure stdlib zipfile.

    Each item in slides_spec supports:
        title: str
        bullets: list[str]
        table_rows: list[list[str]] | None
        notes: str | None
    slide_order (1-based slide indices) lets tests verify ppt/presentation.xml ordering.
    """
    n = len(slides_spec)
    order = slide_order if slide_order is not None else list(range(1, n + 1))

    ct_overrides = [
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
    ]
    pres_rels = []
    sld_id_entries = []

    for i in range(1, n + 1):
        ct_overrides.append(
            f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        )
        pres_rels.append(
            f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>'
        )
        if slides_spec[i - 1].get("notes"):
            ct_overrides.append(
                f'<Override PartName="/ppt/notesSlides/notesSlide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>'
            )

    for seq_idx, slide_file_num in enumerate(order):
        sld_id_entries.append(f'<p:sldId id="{256 + seq_idx}" r:id="rId{slide_file_num}"/>')

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f"{''.join(ct_overrides)}"
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        "</Relationships>"
    )
    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:presentation xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">'
        f"<p:sldIdLst>{''.join(sld_id_entries)}</p:sldIdLst>"
        '<p:sldSz cx="12192000" cy="6858000"/>'
        "</p:presentation>"
    )
    pres_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">{"".join(pres_rels)}</Relationships>'
    )

    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("ppt/presentation.xml", pres_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels_xml)
        for i, spec in enumerate(slides_spec, 1):
            zf.writestr(
                f"ppt/slides/slide{i}.xml",
                _pptx_slide_xml(
                    title=spec.get("title", ""),
                    bullets=spec.get("bullets", []),
                    table_rows=spec.get("table_rows"),
                ),
            )
            notes = spec.get("notes")
            if notes:
                slide_rels = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f'<Relationships xmlns="{PKG_REL_NS}">'
                    f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{i}.xml"/>'
                    "</Relationships>"
                )
                zf.writestr(f"ppt/slides/_rels/slide{i}.xml.rels", slide_rels)
                zf.writestr(f"ppt/notesSlides/notesSlide{i}.xml", _pptx_notes_xml(notes, i))


# ---------------------------------------------------------------------------
# Synthetic Test Fixtures (100% synthetic, zero private data)
# ---------------------------------------------------------------------------

CLEAN_EMPIRICAL_MD = """# 灌水量对某北方灌区冬小麦水分利用效率的影响

## 摘要
北方平原冬小麦生产高度依赖地下水灌溉，如何兼顾稳产与节水仍是区域农田管理面临的实际问题。本文基于连续 3 年田间定位试验，比较了 4 个灌水梯度下冬小麦产量、耗水量及水分利用效率的差异。结果表明，水分利用效率随灌水量增加先升后降，整体排序为 360 mm ＜ 120 mm ＜ 300 mm ＜ 240 mm（p < 0.05，n = 36）。在当地降水条件下，240 mm 接近兼顾产量与节水的临界灌水阈值。

## 1 引言
农田耗水占当地地下水开采总量的 65% 以上。国内外学者围绕节水灌溉开展了大量试验，形成了调亏灌溉和微喷灌等实用技术。然而，从实际推广情况来看，现有方案仍面临 3 个突出限制：1) 多数结论来自单一湿润年份，缺乏干旱与丰水年际对比；2) 室内盆栽结果难以直接外推到田间群体水平；3) 部分高效设施投入成本高，农户接受度低。

## 2 讨论与局限
必须指出，本文仅测定了冬小麦生育期内的浅层土壤水分变化，未监测 2 m 以下深层渗漏的长期累积效应。在降雨偏丰年份，直接按表层水量平衡推算农田耗水，可能会低估深层补给量。客观而言，3 年观测周期仍较有限，但不同灌水梯度间的相对排序在不同降水年型下较为一致，仍可为区域灌溉定额修订提供参考。

## 参考文献
1. 张三, 李四. 2021. 北方农田水分利用研究进展. 生态学报, 41(2): 100-108.
"""

CLEAN_REVIEW_MD = """# 河口湿地氮截留功能与评估方法进展——基于近海观测数据的分析

## 1 研究现状与方法局限
河口湿地承接了流域近 35% 的入海氮负荷，在缓解近海富营养化中作用明显。近年来，国内外围绕湿地反硝化过程开展了大量观测工作，表明盐度、淹水历时与有机碳供应之间具有明显交互作用，直接影响最终脱氮效率。

仔细分析已有文献的数据来源，会发现现有估算结果在空间异质性和不确定性方面仍存在明显偏差：1) 室内泥柱培养会破坏原有孔隙结构，且难以模拟潮汐干湿交替；2) 单次采样受温度敏感性干扰大，容易引入系统误差；3) 不同研究采用的测定装置与换算系数不统一，跨区数据缺乏可比性。这种仅靠单点培养推算全流域通量的做法，类似“管中窥豹”，难以反映真实野外观测格局。

## 2 指标取舍与成本可行性
此次区域评估体系未纳入土壤胞外酶活性，理由如下：1) 酶活性受采样当日温湿度影响大，短期波动剧烈；2) 常规环境监测站缺乏配套前处理条件，难以持续完成大范围测定。从技术成熟度和经费成本看，优先布设自动水质与水位连续监测仪更可行；成本高昂的同位素示踪目前仅适合在典型站点示范，不提倡全面铺开。
"""

CLEAN_PROPOSAL_MD = """## 1 立项依据与研究目标
某北方灌区浅层地下水位近 10 年持续下降，如何确定既稳产又控水的灌溉阈值，仍是区域水资源配置的核心难题。已有试验多停留在单季观测，缺少跨干旱与偏丰年型的田间验证。本项目拟利用 3 年田间定位试验，重点明确以下 2 个问题：1) 不同灌水梯度对深层渗漏与根系吸水的分配规律；2) 考虑降雨年型与设备维护成本后的最优灌溉方案。

## 2 技术可行性与风险控制
从设备成熟度与运维成本看，土壤水分自动监测站布设简便，可稳定获取连续序列；深层蒸渗仪造价高，仅在主试验区布设 2 套用于校核边界条件。若遇极端暴雨导致表层积水，项目组将同步记录排水量并补充敏感性分析，避免低估深层补给误差。
"""

AI_BLOATED_MD = """## 引言
在当今时代，随着全球气候变化的蓬勃发展，湿地碳氮循环机理的厘清显得至关重要。值得注意的是，传统模型面临严峻的范式壁垒与桎梏——它们无法赋能区域治理，也未能打通数据链路，在底层逻辑上存在明显痛点，亟需填补这一空白！

首先，这些研究对野外监测数据进行了系统性深入分析，凸显了多维耦合态势。其次，这种差异不是由气候引起，而是由复杂的“生态韧性”、“空间脉络”、“碳汇枢纽”与“微域图景”共同彰显，难道不发人深省吗？最后，综上所述，系样本不足所致，相关参数保存在 soil_temp_raw 与 OptionB 之中，未来应全方位推进高质量落地，为生态文明建设提供重要理论支撑。
"""

CLEAN_PPT_MD = """## Slide 1 | [封面]
### 标题
某北方灌区农田蒸散观测进展
### 页内要点
- 汇报人：示例课题组
- 范围：生长季 5–9 月连续观测
### 演讲备注
各位老师好，今天汇报生长季农田蒸散的阶段进展。我会重点讲清数据质控、主要影响因子和下一步验证计划。

## Slide 2 | [内容页-一图一结论]
### 结论标题
剔除供电中断与超限值后，保留有效小时样本 74%
### 页内要点
- 原始序列覆盖 5–9 月，共筛除供电中断与超限记录
- 白天数据完整率高，夜间静风期缺测相对集中
- 质控后可用于生长季日变化与气象归因对比
### 图表与视觉承载
- 主视觉：逐月有效小时样本占比柱状图，高亮 7 月降雨缺测时段
### 演讲备注
我们先把数据底账交代清楚。拿到五个月原始记录后，我们按统一标准去掉了断电和超限时段。最终剩下七成多有效小时数据，白天覆盖很完整。主要缺口集中在夜间风速太弱的时段，后续做全天核算时要补齐这一段。

## Slide 3 | [内容页-一图一结论]
### 结论标题
太阳辐射和风速决定白天感热通量的主要变化
### 页内要点
- 白天感热通量呈单峰变化，午后达到峰值
- 太阳辐射和饱和水汽压差与通量变化最稳定
- 广义加性模型交叉验证解释率升至 64%
### 图表与视觉承载
- 主视觉：白天感热通量日变化曲线与因子贡献排序图
### 演讲备注
看清数据边界后，我们进入核心发现。右图里的曲线走势很直观，上午随太阳升高感热快速爬坡，中午过后回落。换用广义加性模型后，验证精度比原来线性回归明显抬升。主要贡献来自辐射强度和空气干燥程度。

## Slide 4 | [内容页-边界与表格]
### 结论标题
模型在采样区内精度很稳，但跨区外推误差明显变大
### 页内要点
- 采样区内拟合可靠，跨区空间外推不确定性偏高
- 下一步补测深层容重并核验高异质性区域
### 图表与视觉承载
| 验证方式 | 解释率范围 | 主要适用边界 |
|---|---|---|
| 随机交叉验证 | 0.58–0.74 | 采样区内插值可靠 |
| 空间分块外推 | <=0.19 | 无样本区仅看大致格局 |
### 演讲备注
这一页把短板直接亮出来。样点内部预测表现很稳，但一旦推到没采过样的区域，精度掉得很快。主要原因是深层容重实测点偏少，而且不同地块的异质性差别大。下阶段我们准备先补关键剖面，再重算外推误差。
"""

DIRTY_PPT_MD = """## Slide 1 | [封面]
### 标题
测试演示文稿
### 页内要点
- 示例汇报

## Slide 2 | [内容页]
### 结论标题
研究背景
### 页内要点
- 本研究围绕顶层设计，以自动化采集为抓手，深度赋能多端数据链路并形成闭环，亟需量化内在机理，全方位推动高质量落地。
- 该模型依托于多源剖面，对三层土壤有机碳进行了系统估算与精度验证，旨在厘清垂直分异脉络并阐释气候掣肘机制，打破传统范式壁垒。
- 源区-地表-水分三维耦合过程——借助动态足迹“赋能”通量归因，参数保存在 model_run_v2、wind_dir_raw 与 OptionB 之中。
- 随机交叉验证 R² 分别为 0.61、0.58、0.66、0.70、0.74、0.73、0.19、0.15、0.12，涵盖 12 个站点、8 种林型与 24 组剖面实测明细数据。
- 要点五继续堆砌超长解释句子，把本该放进演讲备注里的背景、公式推导、设备型号和采样过程全部硬塞进同一页屏幕里面让观众根本看不完。
- 要点六继续堆文字导致页面行数直接突破六行硬上限，彻底破坏幻灯片三秒扫读节奏。
- 要点七进一步制造文字墙，确认审计脚本能够同时拦截页内文字过载、要点行数过多和单条要点过长三类硬伤。
### 演讲备注
这一页讲稿虽然短，但页内同时埋了空壳标题、大厂黑话、生僻词、假动词名物化、三段连字符、引号、破折号、下划线变量和数字轰炸。

## Slide 3 | [内容页]
### 结论标题
某北方灌区农田生长季蒸散量及水热变化特征
### 页内要点
- 样点分布在三个气候带
- 表层和深层储量差异存在梯度
### 演讲备注
这一页专门验证无动词纯名词堆叠标题会被稳定拦截。
"""


class TestModeAProseAndTrackChanges(unittest.TestCase):
    def test_clean_empirical_passes_ready(self) -> None:
        proc = run_py(PROSE_AUDIT_SCRIPT, "--text", CLEAN_EMPIRICAL_MD, "--mode", "empirical", "--json")
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        data = json.loads(proc.stdout)
        self.assertEqual(data["status"], "READY", data)
        self.assertEqual(data["fail_count"], 0)
        self.assertEqual(data["warn_count"], 0)

    def test_clean_review_passes_ready_and_preserves_terms(self) -> None:
        proc = run_py(PROSE_AUDIT_SCRIPT, "--text", CLEAN_REVIEW_MD, "--mode", "review", "--json")
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        data = json.loads(proc.stdout)
        self.assertEqual(data["status"], "READY", data)
        self.assertEqual(data["fail_count"], 0)
        self.assertEqual(data["warn_count"], 0)
        # Subtitle em-dash was not falsely flagged; natural light verbs & single quote allowed
        self.assertGreater(data["metrics"]["light_verbs_total"], 0)
        self.assertEqual(data["metrics"]["quotes_count"], 1)

    def test_clean_proposal_mode_passes_ready(self) -> None:
        proc = run_py(PROSE_AUDIT_SCRIPT, "--text", CLEAN_PROPOSAL_MD, "--mode", "proposal", "--json")
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        data = json.loads(proc.stdout)
        self.assertEqual(data["status"], "READY", data)
        self.assertEqual(data["fail_count"], 0)

    def test_ai_bloated_prose_triggers_all_expected_defect_codes(self) -> None:
        proc = run_py(PROSE_AUDIT_SCRIPT, "--text", AI_BLOATED_MD, "--mode", "empirical", "--json")
        self.assertEqual(proc.returncode, 1)
        data = json.loads(proc.stdout)
        self.assertEqual(data["status"], "FAIL")
        codes = {item["code"] for item in data["fails"]}
        expected = {
            "AI_CLICHE_FILLER",
            "CORPORATE_JARGON",
            "INFLATED_LITERARY_WORD",
            "LIGHT_VERB_BLOAT_CHAIN",
            "AI_CONTRAST_TEMPLATE",
            "EM_DASH_IN_PROSE",
            "EMOTIONAL_PUNCTUATION",
            "MECHANICAL_SCAFFOLDING",
            "INTERNAL_CODE_OR_UNDERSCORE",
            "CONCEPT_QUOTE_OVERUSE",
        }
        self.assertTrue(expected.issubset(codes), f"Missing codes: {expected - codes}; got {codes}")

    def test_before_section_parity_passes_and_catches_silent_shrinking(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            p_orig = td_p / "orig.md"
            p_good = td_p / "good.md"
            p_shrunk = td_p / "shrunk.md"
            json_out = td_p / "prose_report.json"

            p_orig.write_text(CLEAN_EMPIRICAL_MD, encoding="utf-8")
            p_good.write_text(
                CLEAN_EMPIRICAL_MD.replace("实际问题", "核心难题").replace("实用技术", "常用技术"),
                encoding="utf-8",
            )
            p_shrunk.write_text(
                CLEAN_EMPIRICAL_MD.replace(
                    "农田耗水占当地地下水开采总量的 65% 以上。国内外学者围绕节水灌溉开展了大量试验，形成了调亏灌溉和微喷灌等实用技术。然而，从实际推广情况来看，现有方案仍面临 3 个突出限制：1) 多数结论来自单一湿润年份，缺乏干旱与丰水年际对比；2) 室内盆栽结果难以直接外推到田间群体水平；3) 部分高效设施投入成本高，农户接受度低。",
                    "北方农田耗水多，现有节水方案仍有不足。",
                ),
                encoding="utf-8",
            )

            r_good = run_py(
                PROSE_AUDIT_SCRIPT,
                str(p_good),
                "--before",
                str(p_orig),
                "--json",
                "--json-out",
                str(json_out),
            )
            self.assertEqual(r_good.returncode, 0, r_good.stdout + r_good.stderr)
            d_good = json.loads(r_good.stdout)
            self.assertEqual(d_good["parity"]["status"], "PASS")
            self.assertTrue(json_out.exists())
            self.assertEqual(json.loads(json_out.read_text(encoding="utf-8"))["status"], "READY")

            r_shrunk = run_py(PROSE_AUDIT_SCRIPT, str(p_shrunk), "--before", str(p_orig), "--json")
            self.assertEqual(r_shrunk.returncode, 1)
            d_shrunk = json.loads(r_shrunk.stdout)
            self.assertEqual(d_shrunk["parity"]["status"], "FAIL")
            self.assertIn("SECTION_CHAR_PARITY", {f["code"] for f in d_shrunk["fails"]})

    def test_docx_track_changes_roundtrip_and_protection_gates(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            src = td_p / "source.docx"
            tracked = td_p / "tracked.docx"
            clean = td_p / "clean.docx"
            log_path = td_p / "audit_log.json"

            body_xml = (
                "<w:p><w:r><w:t>摘要</w:t></w:r></w:p>"
                "<w:p><w:r><w:t>北方冬小麦灌溉管理至关重要，值得注意的是，本试验在 240 mm 灌水量下水分利用效率最高（p &lt; 0.05），"
                "该结论与已有观测一致（李明等，2021）。</w:t></w:r></w:p>"
                "<w:p><w:r><w:t>1 引言</w:t></w:r></w:p>"
                "<w:p><w:r><w:t>前人研究凸显了农田节水的紧迫性</w:t></w:r>"
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText> ADDIN ZOTERO_ITEM </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                "<w:r><w:t>[1]</w:t></w:r>"
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                "<w:r><w:t>，但长期田间定位对比仍然缺乏。</w:t></w:r></w:p>"
                "<w:p><w:r><w:t>参考文献</w:t></w:r></w:p>"
                "<w:p><w:r><w:t>1. 李明, 王华. 2021. 冬小麦节水灌溉试验. 农业工程学报, 37(5): 12-20.</w:t></w:r></w:p>"
            )
            make_synthetic_docx(src, body_xml)

            # 1) Valid surgical edits preserving Zotero field, Chinese citation, 参考文献 & numbers
            edits_ok = td_p / "edits_ok.json"
            edits_ok.write_text(
                json.dumps(
                    [
                        {
                            "before": "北方冬小麦灌溉管理至关重要，值得注意的是，本试验在 240 mm 灌水量下",
                            "after": "北方冬小麦灌溉管理直接影响地下水消耗，本试验在 240 mm 灌水量下",
                            "reason": "去除AI套话，改写为具体事实",
                        },
                        {
                            "before": "前人研究凸显了农田节水的紧迫性",
                            "after": "前人研究表明农田节水势在必行",
                            "reason": "替换装腔动词凸显为表明",
                        },
                    ],
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            r_ok = run_py(
                TRACK_SCRIPT,
                "docx",
                str(src),
                str(edits_ok),
                "--tracked",
                str(tracked),
                "--clean",
                str(clean),
                "--log",
                str(log_path),
            )
            self.assertEqual(r_ok.returncode, 0, r_ok.stdout + r_ok.stderr)
            self.assertTrue(tracked.exists() and clean.exists() and log_path.exists())

            with zipfile.ZipFile(tracked, "r") as zf:
                doc_xml = zf.read("word/document.xml").decode("utf-8")
            self.assertIn(":del ", doc_xml)
            self.assertIn(":ins ", doc_xml)
            self.assertIn("ADDIN ZOTERO_ITEM", doc_xml)

            # Clean DOCX passes Mode A prose audit as READY with --before parity
            r_aud = run_py(PROSE_AUDIT_SCRIPT, str(clean), "--before", str(src), "--mode", "empirical", "--json")
            self.assertEqual(r_aud.returncode, 0, r_aud.stdout + r_aud.stderr)
            self.assertEqual(json.loads(r_aud.stdout)["status"], "READY")

            # Verify & parity subcommands pass
            r_ver = run_py(TRACK_SCRIPT, "verify", str(src), str(tracked), "--tracked", "--clean", str(clean), "--json")
            self.assertEqual(r_ver.returncode, 0, r_ver.stdout + r_ver.stderr)
            self.assertEqual(json.loads(r_ver.stdout)["status"], "PASS")

            r_par = run_py(TRACK_SCRIPT, "parity", str(src), str(clean), "--json")
            self.assertEqual(r_par.returncode, 0, r_par.stdout + r_par.stderr)
            self.assertEqual(json.loads(r_par.stdout)["status"], "PASS")

            # 2) Refuse in-place overwrite
            r_ov = run_py(TRACK_SCRIPT, "docx", str(src), str(edits_ok), "--tracked", str(src))
            self.assertNotEqual(r_ov.returncode, 0)

            # 3) Block touching Zotero field
            edits_bad_zotero = td_p / "edits_bad_zotero.json"
            edits_bad_zotero.write_text(
                json.dumps([{"before": "紧迫性[1]，但", "after": "紧迫性，但"}], ensure_ascii=False),
                encoding="utf-8",
            )
            r_bz = run_py(TRACK_SCRIPT, "docx", str(src), str(edits_bad_zotero), "--tracked", str(td_p / "bz.docx"))
            self.assertNotEqual(r_bz.returncode, 0)
            self.assertTrue(
                ("PROTECTED_CITATION" in r_bz.stderr) or ("NUMBER_OR_OPERATOR_ALTERED" in r_bz.stderr),
                r_bz.stderr,
            )

            # 4) Block touching Chinese author-year citation
            edits_bad_cite = td_p / "edits_bad_cite.json"
            edits_bad_cite.write_text(
                json.dumps([{"before": "（李明等，2021）", "after": "（张明等，2021）"}], ensure_ascii=False),
                encoding="utf-8",
            )
            r_bc = run_py(TRACK_SCRIPT, "docx", str(src), str(edits_bad_cite), "--tracked", str(td_p / "bc.docx"))
            self.assertNotEqual(r_bc.returncode, 0)
            self.assertIn("PROTECTED_CITATION", r_bc.stderr)

            # 5) Block editing inside 参考文献
            edits_bad_ref = td_p / "edits_bad_ref.json"
            edits_bad_ref.write_text(
                json.dumps([{"before": "冬小麦节水灌溉试验", "after": "冬小麦灌溉试验"}], ensure_ascii=False),
                encoding="utf-8",
            )
            r_br = run_py(TRACK_SCRIPT, "docx", str(src), str(edits_bad_ref), "--tracked", str(td_p / "br.docx"))
            self.assertNotEqual(r_br.returncode, 0)
            self.assertIn("REFERENCE_LIST_PROTECTED", r_br.stderr)

            # 6) Block silently altering a numeric value or statistical operator
            edits_bad_num = td_p / "edits_bad_num.json"
            edits_bad_num.write_text(
                json.dumps([{"before": "240 mm 灌水量下", "after": "260 mm 灌水量下"}], ensure_ascii=False),
                encoding="utf-8",
            )
            r_bn = run_py(TRACK_SCRIPT, "docx", str(src), str(edits_bad_num), "--tracked", str(td_p / "bn.docx"))
            self.assertNotEqual(r_bn.returncode, 0)
            self.assertIn("NUMBER_OR_OPERATOR_ALTERED", r_bn.stderr)

            edits_bad_op = td_p / "edits_bad_op.json"
            edits_bad_op.write_text(
                json.dumps([{"before": "（p < 0.05）", "after": "（p > 0.05）"}], ensure_ascii=False),
                encoding="utf-8",
            )
            r_bo = run_py(TRACK_SCRIPT, "docx", str(src), str(edits_bad_op), "--tracked", str(td_p / "bo.docx"))
            self.assertNotEqual(r_bo.returncode, 0)
            self.assertIn("NUMBER_OR_OPERATOR_ALTERED", r_bo.stderr)

    def test_markdown_text_diff_mode(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            b = td_p / "b.md"
            a = td_p / "a.md"
            out_md = td_p / "diff.md"
            out_html = td_p / "diff.html"
            b.write_text("# 引言\n\n值得注意的是，湿地氮截留受盐度影响明显（张华等，2022）。\n", encoding="utf-8")
            a.write_text("# 引言\n\n野外监测表明，湿地氮截留受盐度影响明显（张华等，2022）。\n", encoding="utf-8")

            r_md = run_py(TRACK_SCRIPT, "text", str(b), str(a), "--out", str(out_md))
            self.assertEqual(r_md.returncode, 0, r_md.stdout + r_md.stderr)
            diff_txt = out_md.read_text(encoding="utf-8")
            self.assertIn("~~值得注意的是~~", diff_txt)
            self.assertIn("**野外监测表明**", diff_txt)
            self.assertIn("（张华等，2022）", diff_txt)

            r_html = run_py(TRACK_SCRIPT, "text", str(b), str(a), "--format", "html", "--out", str(out_html))
            self.assertEqual(r_html.returncode, 0, r_html.stdout + r_html.stderr)
            html_txt = out_html.read_text(encoding="utf-8")
            self.assertIn("<del>值得注意的是</del>", html_txt)
            self.assertIn("<ins>野外监测表明</ins>", html_txt)


class TestModeBPptMarkdownAndPptx(unittest.TestCase):
    def test_clean_ppt_markdown_passes_zero_fails(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            md_path = Path(td) / "clean_deck.md"
            json_out = Path(td) / "ppt_clean.json"
            md_path.write_text(CLEAN_PPT_MD, encoding="utf-8")

            proc = run_py(PPT_AUDIT_SCRIPT, str(md_path), "--json", "--json-out", str(json_out))
            self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
            data = json.loads(proc.stdout)
            self.assertEqual(data["status"], "PASS", data)
            self.assertEqual(data["fail_count"], 0)
            self.assertEqual(data["warn_count"], 0)
            self.assertEqual(data["metrics"]["total_slides"], 4)
            self.assertEqual(data["metrics"]["content_slides"], 3)
            self.assertEqual(data["metrics"]["notes_coverage_pct"], 100.0)
            self.assertTrue(json_out.exists())
            self.assertEqual(json.loads(json_out.read_text(encoding="utf-8")), data)

    def test_dirty_ppt_markdown_fails_expected_defect_codes(self) -> None:
        proc = run_py(PPT_AUDIT_SCRIPT, "--text", DIRTY_PPT_MD, "--json")
        self.assertEqual(proc.returncode, 1)
        data = json.loads(proc.stdout)
        self.assertEqual(data["status"], "REVISE")
        codes = {item["code"] for item in data["fails"]}
        expected = {
            "EMPTY_LABEL_TITLE",
            "NO_VERB_TITLE",
            "SLIDE_TEXT_WALL",
            "TOO_MANY_BULLETS",
            "LONG_BULLET_LINE",
            "AI_OR_BUZZWORD_CLICHE",
            "OBSCURE_WORD_CLICHE",
            "NOMINALIZED_WEAK_VERB",
            "COINED_CHAIN_JARGON",
            "QUOTE_ABUSE",
            "DASH_ABUSE",
            "UNDERSCORE_IDENTIFIER",
            "INTERNAL_CODE_LABEL",
            "NUMBER_DUMP_BULLET",
            "NUMBER_DUMP_SLIDE",
        }
        self.assertTrue(expected.issubset(codes), f"Missing PPT codes: {expected - codes}; got {codes}")

    def test_synthetic_pptx_clean_deck_normal_and_stdlib_fallback(self) -> None:
        slides_spec = [
            {
                "title": "某北方灌区农田蒸散观测进展",
                "bullets": ["汇报人：示例课题组", "范围：5–9 月连续观测"],
                "notes": "各位老师好，今天汇报生长季农田蒸散观测的阶段结果与质控边界。",
            },
            {
                "title": "太阳辐射和风速决定白天感热通量变化",
                "bullets": [
                    "白天感热通量呈单峰变化，午后达到峰值",
                    "辐射和饱和水汽压差与通量关系最稳定",
                    "广义加性模型交叉验证解释率升至 64%",
                ],
                "notes": "大家先看主曲线走势，上午随太阳升高感热快速增加，午后逐步回落。换用广义加性模型后，验证精度明显提高。",
            },
            {
                "title": "模型在采样区内较稳，但跨区外推误差偏大",
                "bullets": [
                    "采样区内精度稳定，跨区外推不确定性偏高",
                    "下阶段补测深层容重并核验高异质性区域",
                ],
                "table_rows": [
                    ["验证方式", "解释率", "适用范围"],
                    ["随机验证", "0.58–0.74", "采样区内可靠"],
                    ["空间外推", "<=0.19", "空白区看格局"],
                ],
                "notes": "右表把两种验证结果并列放出来。采样区内预测很可靠，但推到空白区域误差明显变大。下一步必须补深层剖面。",
            },
        ]

        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            pptx_path = td_p / "clean_synthetic.pptx"
            json_out_normal = td_p / "normal.json"
            json_out_stdlib = td_p / "stdlib.json"

            # Put slide 1 first, then slide 3 before slide 2 in sldIdLst to verify presentation.xml ordering
            make_synthetic_pptx(pptx_path, slides_spec, slide_order=[1, 3, 2])

            r_normal = run_py(PPT_AUDIT_SCRIPT, str(pptx_path), "--json", "--json-out", str(json_out_normal))
            self.assertEqual(r_normal.returncode, 0, r_normal.stdout + r_normal.stderr)
            d_normal = json.loads(r_normal.stdout)

            r_stdlib = run_ppt_audit_without_python_pptx(str(pptx_path), "--json", "--json-out", str(json_out_stdlib))
            self.assertEqual(r_stdlib.returncode, 0, r_stdlib.stdout + r_stdlib.stderr)
            d_stdlib = json.loads(r_stdlib.stdout)

            # Both paths must produce identical PASS results
            self.assertEqual(d_normal, d_stdlib)
            self.assertEqual(d_stdlib["status"], "PASS", d_stdlib)
            self.assertEqual(d_stdlib["fail_count"], 0)
            self.assertEqual(d_stdlib["warn_count"], 0)
            self.assertEqual(d_stdlib["metrics"]["total_slides"], 3)
            self.assertEqual(d_stdlib["metrics"]["content_slides"], 2)
            self.assertEqual(d_stdlib["metrics"]["notes_coverage_pct"], 100.0)
            # Confirm presentation.xml slide order [1, 3, 2] was respected (table slide is index 2)
            self.assertTrue(d_stdlib["slides"][1]["has_table"])
            self.assertIn("跨区外推", d_stdlib["slides"][1]["title"])
            self.assertFalse(d_stdlib["slides"][2]["has_table"])
            self.assertIn("太阳辐射", d_stdlib["slides"][2]["title"])
            self.assertEqual(json.loads(json_out_normal.read_text(encoding="utf-8")), d_normal)
            self.assertEqual(json.loads(json_out_stdlib.read_text(encoding="utf-8")), d_stdlib)

    def test_synthetic_pptx_dirty_deck_catches_table_and_notes_defects_in_stdlib_mode(self) -> None:
        slides_spec = [
            {
                "title": "示例汇报封面",
                "bullets": ["测试组"],
                "notes": "开场简介。",
            },
            {
                "title": "研究背景",
                "bullets": [
                    "通过自动化采集赋能数据链路——打破“传统”壁垒",
                ],
                "table_rows": [
                    ["指标", "说明"],
                    ["变量名", "wind_dir_raw"],
                ],
                "notes": "讲稿中也故意放入内部代号 OptionB 与大厂黑话顶层设计，确保 stdlib 解析器能检查备注内容。",
            },
        ]
        with tempfile.TemporaryDirectory() as td:
            pptx_path = Path(td) / "dirty_synthetic.pptx"
            make_synthetic_pptx(pptx_path, slides_spec)

            r_normal = run_py(PPT_AUDIT_SCRIPT, str(pptx_path), "--json")
            r_stdlib = run_ppt_audit_without_python_pptx(str(pptx_path), "--json")

            self.assertEqual(r_normal.returncode, 1)
            self.assertEqual(r_stdlib.returncode, 1)
            d_normal = json.loads(r_normal.stdout)
            d_stdlib = json.loads(r_stdlib.stdout)
            self.assertEqual(d_normal, d_stdlib)
            self.assertEqual(d_stdlib["status"], "REVISE")

            codes = {f["code"] for f in d_stdlib["fails"]}
            scopes = {f["scope"] for f in d_stdlib["fails"]}
            for expected_code in (
                "EMPTY_LABEL_TITLE",
                "AI_OR_BUZZWORD_CLICHE",
                "QUOTE_ABUSE",
                "DASH_ABUSE",
                "UNDERSCORE_IDENTIFIER",
                "INTERNAL_CODE_LABEL",
            ):
                self.assertIn(expected_code, codes, f"Missing {expected_code} in {codes}")
            self.assertIn("页内", scopes)
            self.assertIn("讲稿", scopes)


class TestUnifiedSkillAndPublicRepoHygiene(unittest.TestCase):
    def test_skill_frontmatter_metadata_license_and_ci_exist(self) -> None:
        skill_md = (ROOT / "SKILL.md").read_text(encoding="utf-8")
        self.assertTrue(skill_md.startswith("---\n"))
        end_fm = skill_md.find("\n---\n", 4)
        self.assertGreater(end_fm, 0, "Missing closing YAML frontmatter delimiter in SKILL.md")
        fm = skill_md[4:end_fm]
        self.assertRegex(fm, r"(?m)^name:\s*pragmatic-chinese-writing\s*$")
        self.assertRegex(fm, r"(?m)^description:")

        license_path = ROOT / "LICENSE"
        self.assertTrue(license_path.exists())
        self.assertIn("MIT License", license_path.read_text(encoding="utf-8"))

        ci_path = ROOT / ".github" / "workflows" / "ci.yml"
        self.assertTrue(ci_path.exists())
        ci_txt = ci_path.read_text(encoding="utf-8")
        self.assertIn("ubuntu-latest", ci_txt)
        self.assertIn("windows-latest", ci_txt)
        self.assertIn("tests/test_pragmatic_chinese_writing.py", ci_txt)

        openai_yaml = ROOT / "agents" / "openai.yaml"
        self.assertTrue(openai_yaml.exists())
        self.assertIn("Pragmatic Chinese Writing", openai_yaml.read_text(encoding="utf-8"))

    def test_all_relative_markdown_links_resolve(self) -> None:
        for md_name in ("SKILL.md", "README.md"):
            md_path = ROOT / md_name
            txt = md_path.read_text(encoding="utf-8")
            links = [m.group(1) for m in re.finditer(r"\]\((\./[^)#]+)", txt)]
            self.assertGreater(len(links), 0, f"Expected relative links in {md_name}")
            for rel in links:
                target = (md_path.parent / rel).resolve()
                self.assertTrue(target.exists(), f"Broken relative link in {md_name}: {rel}")

    def test_zero_pyc_and_lf_line_endings(self) -> None:
        pyc_files = list(ROOT.rglob("*.pyc"))
        pycache_dirs = [p for p in ROOT.rglob("__pycache__") if p.is_dir()]
        self.assertEqual(pyc_files, [], f"Found stray .pyc files: {pyc_files}")
        self.assertEqual(pycache_dirs, [], f"Found stray __pycache__ dirs: {pycache_dirs}")

        lf_exts = {".py", ".md", ".yml", ".yaml"}
        for path in sorted(ROOT.rglob("*")):
            if not path.is_file() or ".git" in path.parts:
                continue
            if path.suffix.lower() in lf_exts:
                raw = path.read_bytes()
                self.assertFalse(raw.startswith(b"\xef\xbb\xbf"), f"UTF-8 BOM found in {path.relative_to(ROOT)}")
                self.assertNotIn(b"\r\n", raw, f"CRLF line endings found in {path.relative_to(ROOT)}")

    def test_public_repo_privacy_hygiene(self) -> None:
        """Verify zero local paths, emails, private model IDs, or legacy self-names leak in repo files."""
        forbidden_patterns = [
            ("WINDOWS_USER_PATH", re.compile(r"[A-Za-z]:\\Users\\", re.I)),
            ("WINDOWS_DOWNLOAD_PATH", re.compile(r"[A-Za-z]:\\Edge", re.I)),
            ("UNIX_HOME_PATH", re.compile(r"/(?:Users|home)/[A-Za-z0-9._-]+/")),
            ("CLOUD_DRIVE_PATH", re.compile(r"OneDrive", re.I)),
            ("EMAIL_ADDRESS", re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")),
            ("PRIVATE_MULTI_CAMEL_ID", re.compile(r"\b[A-Z]_[A-Z][a-z]+[A-Z][a-z]+_")),
            ("LEGACY_SPLIT_SKILL_NAME", re.compile(r"pragmatic-chinese-(?:academic|ppt)-writing")),
        ]
        this_file = Path(__file__).resolve()
        for path in sorted(ROOT.rglob("*")):
            if not path.is_file() or ".git" in path.parts or path.resolve() == this_file:
                continue
            txt = path.read_text(encoding="utf-8", errors="ignore")
            for label, pat in forbidden_patterns:
                m = pat.search(txt)
                self.assertIsNone(
                    m,
                    f"Privacy/hygiene leak [{label}] in {path.relative_to(ROOT)}: {m.group(0) if m else ''!r}",
                )


    def test_cli_help_and_ascii_console_resilience(self) -> None:
        for script in (PROSE_AUDIT_SCRIPT, TRACK_SCRIPT, PPT_AUDIT_SCRIPT):
            proc = run_py(script, "--help", env_overrides={"PYTHONIOENCODING": "ascii"})
            self.assertEqual(proc.returncode, 0, f"--help failed for {script.name}: {proc.stderr}")
            self.assertIn("usage:", proc.stdout.lower())

        # Verify Chinese CLI output never crashes under non-UTF-8 console encoding
        r_prose = run_py(
            PROSE_AUDIT_SCRIPT,
            "--text",
            "河口湿地承接了流域近35%的入海氮负荷。",
            "--mode",
            "empirical",
            env_overrides={"PYTHONIOENCODING": "ascii"},
        )
        self.assertEqual(r_prose.returncode, 0, r_prose.stderr)

        r_ppt = run_py(
            PPT_AUDIT_SCRIPT,
            "--text",
            "## Slide 1 | [封面]\n### 标题\n某北方灌区蒸散观测进展\n",
            env_overrides={"PYTHONIOENCODING": "ascii"},
        )
        self.assertEqual(r_ppt.returncode, 0, r_ppt.stderr)


if __name__ == "__main__":
    unittest.main(verbosity=2)
