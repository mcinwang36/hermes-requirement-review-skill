#!/usr/bin/env python3
"""
AI 需求共创产品经理 Agent — 评审报告生成器
风格：产品经理需求澄清纪要，不是模板报告
"""

import sys
import json
from datetime import datetime
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

# ── Color palette ──
COLOR_PRIMARY   = "1A3C6E"
COLOR_SECONDARY = "4A6FA5"
COLOR_ACCENT    = "2E75B6"
COLOR_PASS      = "2D7D46"
COLOR_WARN      = "8B6914"
COLOR_FAIL      = "8B3A3A"
COLOR_BODY      = "2C2C2C"
COLOR_MUTED     = "888888"
COLOR_BORDER    = "D8D8D8"
COLOR_CALLOUT   = "F0F4FA"


def hex_rgb(h):
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_cell_bg(cell, hex_color):
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}" w:val="clear"/>')
    cell._element.get_or_add_tcPr().append(shd)


def set_cell_text(cell, text, bold=False, color=None, size=Pt(9.5)):
    cell.text = ""
    para = cell.paragraphs[0]
    para.paragraph_format.space_before = Pt(3)
    para.paragraph_format.space_after = Pt(3)
    run = para.add_run(str(text))
    run.font.size = size
    run.font.name = "微软雅黑"
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    if bold:
        run.bold = True
    if color:
        run.font.color.rgb = color


def add_section_title(doc, text):
    h = doc.add_heading(text, level=1)
    for run in h.runs:
        run.font.name = "微软雅黑"
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        run.font.color.rgb = hex_rgb(COLOR_PRIMARY)
    return h


def add_sub_title(doc, text):
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(10)
    para.paragraph_format.space_after = Pt(2)
    run = para.add_run(text)
    run.bold = True
    run.font.size = Pt(11)
    run.font.name = "微软雅黑"
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    run.font.color.rgb = hex_rgb(COLOR_SECONDARY)
    return para


def add_body(doc, text, indent=None, color=None, size=Pt(10.5), space_after=Pt(6)):
    para = doc.add_paragraph()
    run = para.add_run(str(text))
    run.font.size = size
    run.font.name = "微软雅黑"
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    run.font.color.rgb = hex_rgb(color or COLOR_BODY)
    if indent:
        para.paragraph_format.left_indent = Cm(indent)
    para.paragraph_format.space_after = space_after
    return para


def add_bullet(doc, text, color=None, indent=0.5):
    para = doc.add_paragraph()
    para.paragraph_format.left_indent = Cm(indent)
    para.paragraph_format.space_after = Pt(3)
    run = para.add_run(f"· {text}")
    run.font.size = Pt(10.5)
    run.font.name = "微软雅黑"
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    run.font.color.rgb = hex_rgb(color or COLOR_BODY)
    return para


def add_divider(doc, light=False):
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(4)
    para.paragraph_format.space_after = Pt(4)
    color = "E8E8E8" if light else COLOR_BORDER
    pPr = para._element.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{"2" if light else "4"}" w:space="1" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def add_callout(doc, text):
    para = doc.add_paragraph()
    para.paragraph_format.left_indent = Cm(0.5)
    para.paragraph_format.right_indent = Cm(0.5)
    para.paragraph_format.space_before = Pt(6)
    para.paragraph_format.space_after = Pt(6)
    pPr = para._element.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="12" w:space="4" w:color="{COLOR_ACCENT}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    run = para.add_run(str(text))
    run.font.size = Pt(10.5)
    run.font.name = "微软雅黑"
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    run.font.color.rgb = hex_rgb(COLOR_BODY)
    return para



def generate_report_brd(data: dict, output_path: str):
    """BRD 需求澄清纪要（假设检验版）"""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.8)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)

    # ── 标题区 ──
    title = doc.add_heading('BRD 需求澄清纪要', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in title.runs:
        run.font.color.rgb = hex_rgb(COLOR_PRIMARY)
        run.font.size = Pt(20)
        run.font.name = "微软雅黑"
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    meta = doc.add_paragraph()
    r1 = meta.add_run(f"{datetime.now().strftime('%Y年%m月%d日')}  ·  内部文件")
    r1.font.size = Pt(9)
    r1.font.color.rgb = hex_rgb(COLOR_MUTED)
    meta.paragraph_format.space_after = Pt(2)
    add_divider(doc)

    # ── 第一部分：核心判断 ──
    add_section_title(doc, "一、核心判断")

    essence = data.get("brd_essence", "") or data.get("requirement_essence", "")
    if essence:
        add_sub_title(doc, "这份 BRD 想解决的问题")
        add_callout(doc, essence)

    # First Constraint（支持新旧字段）
    fc = data.get("first_constraint", {})
    if fc:
        fc_dim = fc.get("dimension", "")
        fc_desc = fc.get("description", "")
        fc_original = fc.get("original_claim", "")
        fc_why = fc.get("why_assumption", "")
        fc_if_wrong = fc.get("if_wrong", "") or fc.get("consequence", "")
        fc_min_val = fc.get("min_validation", "")
        fc_chain = fc.get("causal_chain", "")
        fc_confidence = fc.get("confidence", "")
        fc_alt = fc.get("alternative_explanation", "")

        add_sub_title(doc, "当前最关键的待验证假设")
        label = f"[{fc_dim}] " if fc_dim else ""
        if fc_desc:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(f"{label}{fc_desc}")
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.name = "微软雅黑"
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r.font.color.rgb = hex_rgb(COLOR_FAIL)
        if fc_original:
            add_body(doc, f"文档声称：{fc_original}", color=COLOR_MUTED, size=Pt(10))
        if fc_why:
            add_body(doc, f"为什么是假设：{fc_why}", color=COLOR_WARN, size=Pt(10))
        if fc_if_wrong:
            add_body(doc, f"假设错误的影响：{fc_if_wrong}", color=COLOR_FAIL, size=Pt(10))
        if fc_min_val:
            add_body(doc, f"最小验证路径：{fc_min_val}", color=COLOR_SECONDARY, size=Pt(10))
        if fc_chain:
            add_body(doc, f"根因分析：{fc_chain}", color=COLOR_MUTED, size=Pt(9.5))
        if fc_confidence:
            add_body(doc, f"置信度：{fc_confidence}", color=COLOR_MUTED, size=Pt(9.5))
        if fc_alt:
            add_body(doc, f"备选解读：{fc_alt}", color=COLOR_MUTED, size=Pt(9.5))

    best_next = data.get("best_next_step", "")
    if best_next:
        add_sub_title(doc, "当前最需要验证的一步")
        add_callout(doc, best_next)

    verdict = data.get("verdict", "")
    verdict_reason = data.get("verdict_reason", "")
    if verdict:
        add_sub_title(doc, "评审意见")
        verdict_color = COLOR_PASS if "推进" in verdict and "需要" not in verdict else (
            COLOR_WARN if "补充" in verdict or "需要" in verdict else COLOR_FAIL
        )
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(verdict)
        r.bold = True
        r.font.size = Pt(12)
        r.font.name = "微软雅黑"
        r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        r.font.color.rgb = hex_rgb(verdict_color)
        if verdict_reason:
            add_body(doc, verdict_reason)

    top_risk = data.get("top_risk", "")
    if top_risk:
        add_sub_title(doc, "当前最大风险")
        add_callout(doc, top_risk)

    add_divider(doc)

    # ── 第二部分：假设检验总览（新字段）──
    assumption_check = data.get("assumption_check", {})
    if assumption_check:
        add_section_title(doc, "二、假设检验总览")
        dim_order = ["范围", "边界", "目标", "现状", "流程", "价值"]
        for dim in dim_order:
            val = assumption_check.get(dim, "")
            if val:
                is_confirmed = "已确认" in str(val)
                icon = "✅" if is_confirmed else "⚠️"
                color = COLOR_PASS if is_confirmed else COLOR_WARN
                add_body(doc, f"{icon} {dim}：{val}", color=color, size=Pt(10), space_after=Pt(3))
        add_divider(doc, light=True)

    # ── 第三部分：核心假设深度分析 ──
    core = data.get("core_analysis", {})
    core_title = core.get("title", "核心假设深度分析") if core else "核心假设深度分析"
    sec_num = "三" if assumption_check else "二"
    add_section_title(doc, f"{sec_num}、{core_title}")

    if core:
        original = core.get("original_claim", "") or core.get("current_state", "")
        why = core.get("why_assumption", "") or core.get("gap", "")
        if_wrong = core.get("if_wrong", "") or core.get("consequence", "")
        min_val = core.get("min_validation", "")

        if original:
            add_sub_title(doc, "文档声称")
            add_body(doc, original)
        if why:
            add_sub_title(doc, "为什么是待验证假设")
            add_body(doc, why, color=COLOR_WARN)
        if if_wrong:
            add_sub_title(doc, "假设错误的影响")
            add_body(doc, if_wrong, color=COLOR_FAIL)
        if min_val:
            add_sub_title(doc, "最小验证路径")
            add_body(doc, min_val, color=COLOR_SECONDARY)

    supplementary = data.get("supplementary", {})
    # 新字段 other_assumptions，兼容旧字段 other_gaps / other_risks
    other_items = (supplementary.get("other_assumptions", []) or
                   supplementary.get("other_gaps", []) or
                   supplementary.get("other_risks", [])) if supplementary else []
    if other_items:
        add_sub_title(doc, "其他待验证假设")
        for item in other_items:
            if item:
                add_bullet(doc, item, color=COLOR_WARN)

    add_divider(doc)

    # ── 第四部分：下一步验证行动 ──
    actions = data.get("clarification_actions", []) or data.get("next_actions", [])
    sec_num2 = "四" if assumption_check else "三"
    add_section_title(doc, f"{sec_num2}、下一步验证行动")

    if actions:
        def get_priority(a):
            return a.get("priority", 99) if isinstance(a, dict) else 99
        for i, action in enumerate(sorted(actions, key=get_priority), 1):
            if isinstance(action, dict):
                act = action.get("action", "")
                who = action.get("who", "") or action.get("why", "")
                output = action.get("output", "")
                if act:
                    p = doc.add_paragraph()
                    p.paragraph_format.space_before = Pt(6)
                    p.paragraph_format.space_after = Pt(2)
                    r = p.add_run(f"{i}. {act}")
                    r.bold = True
                    r.font.size = Pt(10.5)
                    r.font.name = "微软雅黑"
                    r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                    r.font.color.rgb = hex_rgb(COLOR_BODY)
                    if who:
                        add_body(doc, who, indent=0.5, color=COLOR_MUTED, size=Pt(10), space_after=Pt(2))
                    if output:
                        add_body(doc, f"产出：{output}", indent=0.5, color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(4))
            else:
                p = doc.add_paragraph()
                r = p.add_run(f"{i}. {str(action)}")
                r.font.size = Pt(10.5)
                r.font.name = "微软雅黑"
                r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    # ── 第五部分：已确认为事实的内容（按需）──
    already = (supplementary.get("already_confirmed", []) or
               supplementary.get("already_clear", [])) if supplementary else []
    if already:
        add_divider(doc)
        sec_num3 = "五" if assumption_check else "四"
        add_section_title(doc, f"{sec_num3}、已确认为事实的内容")
        for item in already:
            if item:
                add_bullet(doc, item, color=COLOR_PASS)

    # ── 页脚 ──
    doc.add_paragraph()
    add_divider(doc)
    footer = doc.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer.add_run("— 本文件由 AI 产品经理 Agent 生成，供内部参考 —")
    fr.font.size = Pt(8)
    fr.font.color.rgb = hex_rgb(COLOR_MUTED)
    fr.italic = True

    doc.save(output_path)
    print(f"评审报告已生成: {output_path}")

def generate_report_pm(data: dict, output_path: str):
    """旧版 PM 分析纪要（保留兼容）"""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.8)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)

    title = doc.add_heading('需求分析纪要', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in title.runs:
        run.font.color.rgb = hex_rgb(COLOR_PRIMARY)
        run.font.size = Pt(20)
        run.font.name = "微软雅黑"
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    meta = doc.add_paragraph()
    r1 = meta.add_run(f"{datetime.now().strftime('%Y年%m月%d日')}  ·  内部文件")
    r1.font.size = Pt(9)
    r1.font.color.rgb = hex_rgb(COLOR_MUTED)
    meta.paragraph_format.space_after = Pt(2)
    add_divider(doc)

    add_section_title(doc, "一、核心判断")
    essence = data.get("requirement_essence", "")
    if essence:
        add_sub_title(doc, "当前需求本质")
        add_callout(doc, essence)

    fc = data.get("first_constraint", {}) or data.get("core_contradiction", {})
    if fc:
        add_sub_title(doc, "第一约束（First Constraint）")
        fc_type = fc.get("type", "")
        fc_desc = fc.get("description", "")
        fc_chain = fc.get("causal_chain", "")
        fc_consequence = fc.get("consequence", "")
        fc_confidence = fc.get("confidence", "")
        fc_alt = fc.get("alternative_explanation", "")
        label = f"[{fc_type}] " if fc_type else ""
        if fc_desc:
            p = doc.add_paragraph()
            r = p.add_run(f"{label}{fc_desc}")
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.name = "微软雅黑"
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r.font.color.rgb = hex_rgb(COLOR_FAIL)
        if fc_chain:
            add_body(doc, f"追溯路径：{fc_chain}", color=COLOR_MUTED, size=Pt(10))
        if fc_consequence:
            add_body(doc, f"如果不解决：{fc_consequence}", color=COLOR_WARN, size=Pt(10))
        if fc_confidence:
            add_body(doc, f"置信度：{fc_confidence}", color=COLOR_MUTED, size=Pt(9.5))
        if fc_alt:
            add_body(doc, f"备选解释：{fc_alt}", color=COLOR_MUTED, size=Pt(9.5))

    best_next = data.get("best_next_step", "")
    if best_next:
        add_sub_title(doc, "当前优先级最高的一步")
        add_callout(doc, best_next)

    verdict = data.get("verdict", "")
    verdict_reason = data.get("verdict_reason", "")
    if verdict:
        add_sub_title(doc, "当前阶段建议")
        verdict_color = COLOR_PASS if "推进" in verdict and "条件" not in verdict else (
            COLOR_WARN if "条件" in verdict else COLOR_FAIL
        )
        p = doc.add_paragraph()
        r = p.add_run(verdict)
        r.bold = True
        r.font.size = Pt(12)
        r.font.name = "微软雅黑"
        r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        r.font.color.rgb = hex_rgb(verdict_color)
        if verdict_reason:
            add_body(doc, verdict_reason)

    top_risk = data.get("top_risk", "")
    if top_risk:
        add_sub_title(doc, "当前最大风险")
        add_callout(doc, top_risk)

    add_divider(doc)

    core = data.get("core_analysis", {})
    core_title = core.get("title", "核心问题分析") if core else "核心问题分析"
    add_section_title(doc, f"二、{core_title}")
    if core:
        for para_text in core.get("paragraphs", []):
            if para_text:
                add_body(doc, para_text)

    supplementary = data.get("supplementary", {})
    section_num = 3

    ai_fit = supplementary.get("ai_fit", {}) if supplementary else {}
    suitable = [x for x in ai_fit.get("suitable", []) if x] if ai_fit else []
    rule_based = [x for x in ai_fit.get("rule_based", []) if x] if ai_fit else []
    if suitable or rule_based:
        add_divider(doc)
        add_section_title(doc, f"{section_num}、AI 适配性")
        section_num += 1
        if suitable:
            add_sub_title(doc, "适合 AI 的场景")
            for item in suitable:
                add_bullet(doc, item, color=COLOR_PASS)
        if rule_based:
            add_sub_title(doc, "更适合规则的场景")
            for item in rule_based:
                add_bullet(doc, item, color=COLOR_SECONDARY)

    mvp = supplementary.get("mvp", {}) if supplementary else {}
    defer = [x for x in mvp.get("defer", []) if x] if mvp else []
    phase1 = [x for x in mvp.get("phase1", []) if x] if mvp else []
    if defer or phase1:
        add_divider(doc)
        add_section_title(doc, f"{section_num}、MVP 建议")
        section_num += 1
        if phase1:
            add_sub_title(doc, "建议第一阶段先做")
            for i, item in enumerate(phase1, 1):
                p = doc.add_paragraph()
                r = p.add_run(f"{i}. {item}")
                r.font.size = Pt(10.5)
                r.font.name = "微软雅黑"
                r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        if defer:
            add_sub_title(doc, "当前不建议做")
            for item in defer:
                add_bullet(doc, item, color=COLOR_MUTED)

    add_divider(doc)
    next_actions = data.get("next_actions", [])
    add_section_title(doc, f"{section_num}、下一步行动")
    if next_actions:
        def get_priority(a):
            return a.get("priority", 99) if isinstance(a, dict) else 99
        for i, action in enumerate(sorted(next_actions, key=get_priority), 1):
            if isinstance(action, dict):
                act = action.get("action", "")
                why = action.get("why", "")
                output = action.get("output", "")
                if act:
                    p = doc.add_paragraph()
                    p.paragraph_format.space_before = Pt(6)
                    r = p.add_run(f"{i}. {act}")
                    r.bold = True
                    r.font.size = Pt(10.5)
                    r.font.name = "微软雅黑"
                    r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                    r.font.color.rgb = hex_rgb(COLOR_BODY)
                    if why:
                        add_body(doc, why, indent=0.5, color=COLOR_MUTED, size=Pt(10), space_after=Pt(2))
                    if output:
                        add_body(doc, f"产出：{output}", indent=0.5, color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(4))

    doc.add_paragraph()
    add_divider(doc)
    footer = doc.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer.add_run("— 本文件由 AI 产品经理 Agent 生成，供内部参考 —")
    fr.font.size = Pt(8)
    fr.font.color.rgb = hex_rgb(COLOR_MUTED)
    fr.italic = True

    doc.save(output_path)
    print(f"评审报告已生成: {output_path}")


def generate_report_legacy(data: dict, output_path: str):
    """旧版评分结构兼容"""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    title = doc.add_heading('业务需求文档评审意见', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in title.runs:
        run.font.color.rgb = hex_rgb(COLOR_PRIMARY)
        run.font.size = Pt(22)

    meta = doc.add_paragraph()
    r1 = meta.add_run(f"评审日期：{datetime.now().strftime('%Y年%m月%d日')}")
    r1.font.size = Pt(9)
    r1.font.color.rgb = hex_rgb(COLOR_MUTED)
    add_divider(doc)

    add_section_title(doc, "一、评审概要")
    total_score = data.get("total_score", 0)
    max_score = data.get("max_score", 100)
    passed = total_score >= 60
    result_para = doc.add_paragraph()
    r = result_para.add_run("评审结论：建议通过" if passed else "评审结论：建议驳回修订")
    r.bold = True
    r.font.size = Pt(13)
    r.font.color.rgb = hex_rgb(COLOR_PASS if passed else COLOR_FAIL)
    add_body(doc, f"综合评分：{total_score} / {max_score}")

    doc.add_paragraph()
    add_divider(doc)
    footer = doc.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer.add_run("— 本评审意见由需求评审系统自动生成 —")
    fr.font.size = Pt(8)
    fr.font.color.rgb = hex_rgb(COLOR_MUTED)
    fr.italic = True

    doc.save(output_path)
    print(f"评审报告已生成: {output_path}")




def generate_report_v3(data: dict, output_path: str):
    """v3.0 需求侦查版报告（文档内外缺口 + Top3 追问 + 角色反证）"""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.8)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)

    # ── 标题区 ──
    stage = data.get("stage", "initial_review")
    stage_label = "初审报告（文档侦查）" if stage == "initial_review" else "复审报告（补充后定论）"
    title = doc.add_heading(f'BRD 需求{stage_label}', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in title.runs:
        run.font.color.rgb = hex_rgb(COLOR_PRIMARY)
        run.font.size = Pt(20)
        run.font.name = "微软雅黑"
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    meta = doc.add_paragraph()
    r_type = data.get("requirement_type", "未识别")
    r1 = meta.add_run(f"{datetime.now().strftime('%Y年%m月%d日')}  ·  需求类型：{r_type}")
    r1.font.size = Pt(9)
    r1.font.color.rgb = hex_rgb(COLOR_MUTED)
    meta.paragraph_format.space_after = Pt(2)
    add_divider(doc)

    # ── 第一部分：核心判断 ──
    add_section_title(doc, "一、核心判断")
    essence = data.get("brd_essence", "")
    if essence:
        add_sub_title(doc, "这份 BRD 想解决的业务问题")
        add_callout(doc, essence)

    fc = data.get("first_constraint", {})
    if fc:
        fc_dim = fc.get("dimension", "")
        fc_desc = fc.get("description", "")
        fc_impact = fc.get("impact", "")
        add_sub_title(doc, "当前阻碍推进的 First Constraint")
        label = f"[{fc_dim}] " if fc_dim else ""
        if fc_desc:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(f"{label}{fc_desc}")
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.name = "微软雅黑"
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r.font.color.rgb = hex_rgb(COLOR_FAIL)
        if fc_impact:
            add_body(doc, f"如果不解决：{fc_impact}", color=COLOR_WARN, size=Pt(10))

    verdict = data.get("verdict", "")
    verdict_reason = data.get("verdict_reason", "")
    if verdict:
        add_sub_title(doc, "评审意见")
        verdict_color = COLOR_PASS if "立项" in verdict else (COLOR_WARN if "补充" in verdict or "复审" in verdict else COLOR_FAIL)
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(verdict)
        r.bold = True
        r.font.size = Pt(12)
        r.font.name = "微软雅黑"
        r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        r.font.color.rgb = hex_rgb(verdict_color)
        if verdict_reason:
            add_body(doc, verdict_reason)

    top_risk = data.get("top_risk", "")
    if top_risk:
        add_sub_title(doc, "当前最大风险")
        add_callout(doc, top_risk)
    add_divider(doc)

    # ── 第二部分：文档内审查（事实 vs 假设）──
    facts = data.get("confirmed_facts", [])
    assumptions = data.get("doc_assumptions", [])
    if facts or assumptions:
        add_section_title(doc, "二、文档内审查")
        if facts:
            add_sub_title(doc, "已确认为事实（有数据支撑）")
            for item in facts:
                add_bullet(doc, item, color=COLOR_PASS)
        if assumptions:
            add_sub_title(doc, "待验证假设（有描述无证据）")
            for item in assumptions:
                add_bullet(doc, item, color=COLOR_WARN)
        add_divider(doc, light=True)

    # ── 第三部分：文档外缺口 ──
    gaps = data.get("doc_external_gaps", [])
    if gaps:
        add_section_title(doc, "三、文档外关键缺口")
        add_sub_title(doc, "文档未呈现，但该类需求成立必须知道的信息")
        for gap in gaps:
            add_bullet(doc, gap, color=COLOR_FAIL)
        add_divider(doc, light=True)

    # ── 第四部分：Top 3 高价值追问 ──
    questions = data.get("top_3_questions", [])
    if questions:
        add_section_title(doc, "四、Top 3 高价值追问")
        add_body(doc, "按「决策影响/信息增益/获取成本/可验证性」排序，仅限 3 个。", color=COLOR_MUTED, size=Pt(9))
        for q in questions:
            q_text = q.get("question", "")
            who = q.get("who", "")
            why = q.get("why_critical", "")
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(f"{q.get('priority', '?')}. {q_text}")
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.name = "微软雅黑"
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            if who:
                add_body(doc, f"找谁：{who}", indent=0.5, color=COLOR_MUTED, size=Pt(10), space_after=Pt(2))
            if why:
                add_body(doc, f"为什么关键：{why}", indent=0.5, color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(4))
        add_divider(doc, light=True)

    # ── 第五部分：多角色反证 ──
    roles = data.get("role_simulations", {})
    if roles and any(roles.values()):
        add_section_title(doc, "五、多角色反证洞察")
        role_labels = {
            "business_owner": "业务负责人视角",
            "frontline": "一线使用者视角",
            "ops": "运营管理者视角",
            "finance": "财务/经营视角",
            "product": "产品负责人视角",
            "devil_advocate": "反方评审者视角"
        }
        for key, label in role_labels.items():
            val = roles.get(key, "")
            if val:
                add_sub_title(doc, label)
                add_body(doc, val)
        add_divider(doc)

    # ── 页脚 ──
    doc.add_paragraph()
    add_divider(doc)
    footer = doc.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer.add_run("— 本文件由 AI 产品经理 Agent (v3.0 侦查版) 生成 —")
    fr.font.size = Pt(8)
    fr.font.color.rgb = hex_rgb(COLOR_MUTED)
    fr.italic = True

    doc.save(output_path)
    print(f"评审报告 v3.0 已生成: {output_path}")

def generate_report_v4(data: dict, output_path: str):
    """v4.0 痛点共创版报告（痛点真实性判断 + 价值评估 + 3角色反证 + Top3追问）"""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.8)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)

    # ── 标题区 ──
    stage = data.get("stage", "initial")
    stage_label = "初审报告（痛点验证）" if stage == "initial" else "复审报告（建议定论）"
    title = doc.add_heading(f'BRD 需求{stage_label}', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in title.runs:
        run.font.color.rgb = hex_rgb(COLOR_PRIMARY)
        run.font.size = Pt(20)
        run.font.name = "微软雅黑"
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    meta = doc.add_paragraph()
    r1 = meta.add_run(f"{datetime.now().strftime('%Y年%m月%d日')}  ·  痛点共创版")
    r1.font.size = Pt(9)
    r1.font.color.rgb = hex_rgb(COLOR_MUTED)
    meta.paragraph_format.space_after = Pt(2)
    add_divider(doc)

    # ── 第一部分：核心判断 ──
    add_section_title(doc, "一、核心判断")
    essence = data.get("brd_essence", "")
    if essence:
        add_sub_title(doc, "这个需求本质上是")
        add_callout(doc, essence)

    # 痛点验证状态
    ppv = data.get("pain_point_validation", {})
    if ppv:
        add_sub_title(doc, "痛点真实性判断")
        ppv_overall = ppv.get("overall", "未验证")
        color_map = {"已充分验证": COLOR_PASS, "部分验证": COLOR_WARN, "未验证": COLOR_FAIL}
        overall_color = color_map.get(ppv_overall, COLOR_FAIL)

        for dim_key, label in [("owner", "谁在承担"), ("frequency_impact", "频率 × 影响"), ("cost_of_inaction", "不做的损失")]:
            item = ppv.get(dim_key, {})
            evidence = item.get("evidence", "未提及")
            strength = item.get("strength", "缺失")
            strength_icon = "✅" if strength == "强" else ("⚠️" if strength == "弱" else "❌")
            strength_color = COLOR_PASS if strength == "强" else (COLOR_WARN if strength == "弱" else COLOR_FAIL)

            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            r1 = p.add_run(f"{strength_icon} {label}：")
            r1.bold = True
            r1.font.size = Pt(10.5)
            r1.font.name = "微软雅黑"
            r1._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r1.font.color.rgb = hex_rgb(strength_color)
            r2 = p.add_run(evidence)
            r2.font.size = Pt(10.5)
            r2.font.name = "微软雅黑"
            r2._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r2.font.color.rgb = hex_rgb(COLOR_BODY)

        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        r = p.add_run(f"总体判断：{ppv_overall}")
        r.bold = True
        r.font.size = Pt(11)
        r.font.name = "微软雅黑"
        r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        r.font.color.rgb = hex_rgb(overall_color)

    # 评审意见
    verdict = data.get("verdict", "")
    verdict_reason = data.get("verdict_reason", "")
    if verdict:
        add_sub_title(doc, "评审意见")
        verdict_color = COLOR_PASS if "推进" in verdict else (COLOR_WARN if "补充" in verdict or "验证" in verdict else COLOR_FAIL)
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(verdict)
        r.bold = True
        r.font.size = Pt(12)
        r.font.name = "微软雅黑"
        r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        r.font.color.rgb = hex_rgb(verdict_color)
        if verdict_reason:
            add_body(doc, verdict_reason)

    # 最关键不确定性
    key_unc = data.get("key_uncertainty", "")
    if key_unc:
        add_sub_title(doc, "当前最关键的不确定性")
        add_callout(doc, key_unc)

    # 下一步动作
    next_action = data.get("next_action", "")
    if next_action:
        add_sub_title(doc, "建议的下一步动作")
        add_body(doc, next_action, color=COLOR_SECONDARY)

    add_divider(doc)

    # ── 第二部分：文档假设扫描 ──
    doc_assumptions = data.get("doc_assumptions", [])
    if doc_assumptions:
        add_section_title(doc, "二、文档假设扫描")
        for item in doc_assumptions:
            dim = item.get("dimension", "")
            finding = item.get("finding", "")
            status = item.get("status", "⚠️")
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r1 = p.add_run(f"{status} {dim}：")
            r1.bold = True
            r1.font.size = Pt(10.5)
            r1.font.name = "微软雅黑"
            r1._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r1.font.color.rgb = hex_rgb(COLOR_PASS if status == "✅" else (COLOR_WARN if status == "⚠️" else COLOR_FAIL))
            r2 = p.add_run(finding)
            r2.font.size = Pt(10.5)
            r2.font.name = "微软雅黑"
            r2._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r2.font.color.rgb = hex_rgb(COLOR_BODY)
        add_divider(doc, light=True)

    # ── 第三部分：价值评估（仅阶段二）──
    va = data.get("value_assessment", {})
    if va and any(va.values()):
        add_section_title(doc, "三、价值评估")
        scale = va.get("scale", "")
        gen = va.get("generalization", "")
        alt = va.get("alternative_solutions", "")
        if scale:
            add_sub_title(doc, "价值量级")
            add_body(doc, scale)
        if gen:
            add_sub_title(doc, "泛化潜力")
            add_body(doc, gen)
        if alt:
            add_sub_title(doc, "非系统解法")
            add_body(doc, alt)
        add_divider(doc, light=True)

    # ── 第四部分：多角色反证 ──
    roles = data.get("role_perspectives", {})
    if roles and any(roles.values()):
        add_section_title(doc, "四、多角色反证洞察")
        role_labels = {
            "frontline": "一线使用者视角",
            "business_owner": "业务负责人视角",
            "devil_advocate": "反方视角"
        }
        for key, label in role_labels.items():
            val = roles.get(key, "")
            if val:
                add_sub_title(doc, label)
                add_body(doc, val)
        add_divider(doc)

    # ── 第五部分：Top 3 追问 ──
    questions = data.get("top_3_questions", [])
    if questions:
        add_section_title(doc, "五、Top 3 高价值追问")
        add_body(doc, "按决策影响 / 信息增益 / 获取成本 / 可验证性排序，仅限 3 个。", color=COLOR_MUTED, size=Pt(9))
        for q in questions:
            q_text = q.get("question", "")
            who = q.get("who", "")
            what = q.get("what_to_get", "")
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(f"{q.get('priority', '?')}. {q_text}")
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.name = "微软雅黑"
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            if who:
                add_body(doc, f"找谁：{who}", indent=0.5, color=COLOR_MUTED, size=Pt(10), space_after=Pt(2))
            if what:
                add_body(doc, f"拿到什么算验证成功：{what}", indent=0.5, color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(4))
        add_divider(doc)

    # ── 页脚 ──
    doc.add_paragraph()
    add_divider(doc)
    footer = doc.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer.add_run("— 本文件由 AI 产品经理 Agent (v4.0 痛点共创版) 生成 —")
    fr.font.size = Pt(8)
    fr.font.color.rgb = hex_rgb(COLOR_MUTED)
    fr.italic = True

    doc.save(output_path)
    print(f"评审报告 v4.0 已生成: {output_path}")

def generate_report_v4_1(data: dict, output_path: str):
    """v4.1 业务领域推理版报告（SPEC检查 + 数字溯源 + 颗粒度诊断 + 拆解框架 + Top3追问）"""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.8)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)

    # ── 标题区 ──
    req_type = data.get("requirement_type", "未识别")
    stage = data.get("stage", "initial")
    stage_label = "初审报告（前提验证）" if stage == "initial" else "复审报告（建议定论）"
    title = doc.add_heading(f'BRD 需求{stage_label}', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in title.runs:
        run.font.color.rgb = hex_rgb(COLOR_PRIMARY)
        run.font.size = Pt(20)
        run.font.name = "微软雅黑"
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    meta = doc.add_paragraph()
    r1 = meta.add_run(f"{datetime.now().strftime('%Y年%m月%d日')}  ·  需求类型：{req_type}  ·  v4.1 业务领域推理版")
    r1.font.size = Pt(9)
    r1.font.color.rgb = hex_rgb(COLOR_MUTED)
    meta.paragraph_format.space_after = Pt(2)
    add_divider(doc)

    # ── 第一部分：核心判断 ──
    add_section_title(doc, "一、核心判断")
    essence = data.get("brd_essence", "")
    if essence:
        add_sub_title(doc, "这个需求本质上是")
        add_callout(doc, essence)

    # SPEC 检查
    spec = data.get("spec_check", {})
    if spec:
        add_sub_title(doc, "SPEC 检查（量化目标的前提条件）")
        spec_overall = spec.get("spec_overall", "")
        overall_color = COLOR_PASS if spec_overall == "完整" else (COLOR_WARN if spec_overall == "部分缺失" else COLOR_FAIL)
        items = [
            ("输入空间界定", spec.get("input_space_defined", "")),
            ("输出规则穷举", spec.get("output_rules_exhaustive", "")),
            ("Bad Case分类", spec.get("bad_case_classified", "")),
        ]
        for label, val in items:
            icon = "✅" if val in ("已定义", "已穷举", "已分类") else ("⚠️" if val in ("不清晰", "部分") else "❌")
            color = COLOR_PASS if val in ("已定义", "已穷举", "已分类") else (COLOR_WARN if val in ("不清晰", "部分") else COLOR_FAIL)
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            r1 = p.add_run(f"{icon} {label}：")
            r1.bold = True
            r1.font.size = Pt(10.5)
            r1.font.name = "微软雅黑"
            r1._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r1.font.color.rgb = hex_rgb(color)
            r2 = p.add_run(val)
            r2.font.size = Pt(10.5)
            r2.font.name = "微软雅黑"
            r2._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r2.font.color.rgb = hex_rgb(COLOR_BODY)
        blocking = spec.get("blocking_targets", [])
        if blocking:
            add_body(doc, "因 SPEC 未定义而无效的目标：", color=COLOR_FAIL, size=Pt(10))
            for t in blocking:
                add_bullet(doc, t, color=COLOR_FAIL)

        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        r = p.add_run(f"SPEC 总体状态：{spec_overall}")
        r.bold = True
        r.font.size = Pt(11)
        r.font.name = "微软雅黑"
        r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        r.font.color.rgb = hex_rgb(overall_color)

    # 数字溯源
    num_audit = data.get("number_audit", [])
    if num_audit:
        add_sub_title(doc, "数字溯源")
        tbl = doc.add_table(rows=1 + len(num_audit), cols=4)
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = True
        hdr_cells = tbl.rows[0].cells
        hdr_cells[0].width = Cm(4)
        hdr_cells[1].width = Cm(1.5)
        hdr_cells[2].width = Cm(1.5)
        hdr_cells[3].width = Cm(8)
        for i, h in enumerate(["数字", "类型", "状态", "问题描述"]):
            set_cell_text(hdr_cells[i], h, bold=True, color=hex_rgb(COLOR_PRIMARY), size=Pt(9))
        for i, item in enumerate(num_audit):
            row_cells = tbl.rows[i + 1].cells
            set_cell_text(row_cells[0], str(item.get("number", "")), size=Pt(9))
            type_val = item.get("type", "")
            type_color = COLOR_PASS if type_val == "证据型" else COLOR_WARN
            set_cell_text(row_cells[1], type_val, color=hex_rgb(type_color), size=Pt(9))
            status_val = item.get("status", "")
            status_color = COLOR_PASS if status_val == "可用" else (COLOR_WARN if status_val == "待溯源" else COLOR_FAIL)
            set_cell_text(row_cells[2], status_val, color=hex_rgb(status_color), size=Pt(9))
            set_cell_text(row_cells[3], str(item.get("issue", "")), size=Pt(9))
        add_divider(doc, light=True)

    # 颗粒度诊断
    gran = data.get("granularity_check", {})
    if gran:
        add_sub_title(doc, "颗粒度诊断")
        is_exec = gran.get("is_executable", False)
        icon = "✅" if is_exec else "❌"
        color = COLOR_PASS if is_exec else COLOR_FAIL
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(f"{icon} 是否到执行粒度：{'是' if is_exec else '否'}")
        r.bold = True
        r.font.size = Pt(10.5)
        r.font.name = "微软雅黑"
        r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        r.font.color.rgb = hex_rgb(color)
        framework = gran.get("decomposition_framework", "")
        if framework:
            add_body(doc, f"拆解维度：{framework}", color=COLOR_SECONDARY, size=Pt(10))
        matrix = gran.get("priority_matrix", "")
        if matrix:
            add_body(doc, f"优先级评估：{matrix}", size=Pt(10))

    # 痛点验证状态
    ppv = data.get("pain_point_validation", {})
    if ppv:
        add_sub_title(doc, "痛点真实性判断")
        ppv_overall = ppv.get("overall", "未验证")
        color_map = {"已充分验证": COLOR_PASS, "部分验证": COLOR_WARN, "未验证": COLOR_FAIL}
        overall_color = color_map.get(ppv_overall, COLOR_FAIL)
        for dim_key, label in [("owner", "谁在承担"), ("frequency_impact", "频率 × 影响"), ("cost_of_inaction", "不做的损失")]:
            item = ppv.get(dim_key, {})
            evidence = item.get("evidence", "未提及")
            strength = item.get("strength", "缺失")
            strength_icon = "✅" if strength == "强" else ("⚠️" if strength == "弱" else "❌")
            strength_color = COLOR_PASS if strength == "强" else (COLOR_WARN if strength == "弱" else COLOR_FAIL)
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            r1 = p.add_run(f"{strength_icon} {label}：")
            r1.bold = True
            r1.font.size = Pt(10.5)
            r1.font.name = "微软雅黑"
            r1._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r1.font.color.rgb = hex_rgb(strength_color)
            r2 = p.add_run(evidence)
            r2.font.size = Pt(10.5)
            r2.font.name = "微软雅黑"
            r2._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r2.font.color.rgb = hex_rgb(COLOR_BODY)
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        r = p.add_run(f"总体判断：{ppv_overall}")
        r.bold = True
        r.font.size = Pt(11)
        r.font.name = "微软雅黑"
        r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        r.font.color.rgb = hex_rgb(overall_color)

    # 评审意见
    verdict = data.get("verdict", "")
    verdict_reason = data.get("verdict_reason", "")
    if verdict:
        add_sub_title(doc, "评审意见")
        verdict_color = COLOR_PASS if "推进" in verdict else (COLOR_WARN if "补充" in verdict or "验证" in verdict else COLOR_FAIL)
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(verdict)
        r.bold = True
        r.font.size = Pt(12)
        r.font.name = "微软雅黑"
        r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        r.font.color.rgb = hex_rgb(verdict_color)
        if verdict_reason:
            add_body(doc, verdict_reason)

    # 最关键不确定性
    key_unc = data.get("key_uncertainty", "")
    if key_unc:
        add_sub_title(doc, "当前最关键的不确定性")
        add_callout(doc, key_unc)

    # Road Map（仅阶段二）
    roadmap = data.get("roadmap", "")
    if roadmap:
        add_sub_title(doc, "建议 Road Map")
        add_body(doc, roadmap, color=COLOR_SECONDARY)

    # 下一步动作
    next_action = data.get("next_action", "")
    if next_action:
        add_sub_title(doc, "建议的下一步动作")
        add_body(doc, next_action, color=COLOR_SECONDARY)

    add_divider(doc)

    # ── 第二部分：文档假设扫描 ──
    doc_assumptions = data.get("doc_assumptions", [])
    if doc_assumptions:
        add_section_title(doc, "二、文档假设扫描")
        for item in doc_assumptions:
            dim = item.get("dimension", "")
            finding = item.get("finding", "")
            status = item.get("status", "⚠️")
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r1 = p.add_run(f"{status} {dim}：")
            r1.bold = True
            r1.font.size = Pt(10.5)
            r1.font.name = "微软雅黑"
            r1._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r1.font.color.rgb = hex_rgb(COLOR_PASS if status == "✅" else (COLOR_WARN if status == "⚠️" else COLOR_FAIL))
            r2 = p.add_run(finding)
            r2.font.size = Pt(10.5)
            r2.font.name = "微软雅黑"
            r2._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r2.font.color.rgb = hex_rgb(COLOR_BODY)
        add_divider(doc, light=True)

    # ── 第三部分：价值评估（仅阶段二）──
    va = data.get("value_assessment", {})
    if va and any(va.values()):
        add_section_title(doc, "三、价值评估")
        scale = va.get("scale", "")
        gen = va.get("generalization", "")
        alt = va.get("alternative_solutions", "")
        if scale:
            add_sub_title(doc, "价值量级")
            add_body(doc, scale)
        if gen:
            add_sub_title(doc, "泛化潜力")
            add_body(doc, gen)
        if alt:
            add_sub_title(doc, "非系统解法")
            add_body(doc, alt)
        add_divider(doc, light=True)

    # ── 第四部分：多角色反证 ──
    roles = data.get("role_perspectives", {})
    if roles and any(roles.values()):
        add_section_title(doc, "四、多角色反证洞察")
        role_labels = {
            "frontline": "一线使用者视角",
            "business_owner": "业务负责人视角",
            "devil_advocate": "反方视角"
        }
        for key, label in role_labels.items():
            val = roles.get(key, "")
            if val:
                add_sub_title(doc, label)
                add_body(doc, val)
        add_divider(doc)

    # ── 第五部分：Top 3 追问 ──
    questions = data.get("top_3_questions", [])
    if questions:
        add_section_title(doc, "五、Top 3 高价值追问")
        add_body(doc, "按决策影响 / 信息增益 / 获取成本 / 可验证性排序，仅限 3 个。", color=COLOR_MUTED, size=Pt(9))
        for q in questions:
            q_text = q.get("question", "")
            who = q.get("who", "")
            what = q.get("what_to_get", "")
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(f"{q.get('priority', '?')}. {q_text}")
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.name = "微软雅黑"
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            if who:
                add_body(doc, f"找谁：{who}", indent=0.5, color=COLOR_MUTED, size=Pt(10), space_after=Pt(2))
            if what:
                add_body(doc, f"拿到什么算验证成功：{what}", indent=0.5, color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(4))
        add_divider(doc)

    # ── 页脚 ──
    doc.add_paragraph()
    add_divider(doc)
    footer = doc.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer.add_run("— 本文件由 AI 产品经理 Agent (v4.1 业务领域推理版) 生成 —")
    fr.font.size = Pt(8)
    fr.font.color.rgb = hex_rgb(COLOR_MUTED)
    fr.italic = True

    doc.save(output_path)
    print(f"评审报告 v4.1 已生成: {output_path}")

def generate_report(data: dict, output_path: str):
    """自动判断格式"""
    # v4.1 格式优先（业务领域推理版）
    if "spec_check" in data or "number_audit" in data or "granularity_check" in data:
        generate_report_v4_1(data, output_path)
    # v4.0 格式（痛点共创版）
    elif "pain_point_validation" in data or "key_uncertainty" in data:
        generate_report_v4(data, output_path)
    # v3.0 格式（需求侦查版）
    elif "top_3_questions" in data or "role_simulations" in data:
        generate_report_v3(data, output_path)
    # BRD 格式 (旧版兼容)
    elif "brd_essence" in data or "clarification_actions" in data:
        generate_report_brd(data, output_path)
    # 旧版 PM 格式
    elif any(k in data for k in {"verdict", "first_constraint", "requirement_essence",
                                  "best_next_step", "next_actions", "supplementary",
                                  "core_contradiction", "ai_fit", "mvp"}):
        generate_report_pm(data, output_path)
    else:
        generate_report_legacy(data, output_path)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python generate_report.py --file <JSON文件路径> [输出路径]")
        sys.exit(1)

    output_path = "需求分析纪要.docx"

    if sys.argv[1] == "--file":
        json_path = sys.argv[2]
        output_path = sys.argv[3] if len(sys.argv) > 3 else output_path
        with open(json_path, "r", encoding="utf-8") as f:
            data = json.load(f)
    else:
        data = json.loads(sys.argv[1])
        output_path = sys.argv[2] if len(sys.argv) > 2 else output_path

    generate_report(data, output_path)
