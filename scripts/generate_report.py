#!/usr/bin/env python3
"""
AI 需求共创产品经理 Agent — 评审报告生成器 v5.0
风格：产品经理需求澄清纪要，不是模板报告
新增：业务本质理解、系统能力抽象、方案合理性评估、全维度风险识别、演进路径规划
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


def _translate_status(val):
    if "已有" in val or "已明确" in val or "清晰" in val or "已列齐" in val or "已分类" in val:
        return "✅ 清楚了"
    if "部分" in val:
        return "⚠️ 缺了一些"
    if "未明确" in val or "缺失" in val or "未定义" in val or "仅汇总" in val or "未提及" in val:
        return "❌ 完全没写"
    return val


def _risk_color(prob, impact):
    if prob == "高" and impact == "高":
        return COLOR_FAIL
    if prob == "中" or impact == "中":
        return COLOR_WARN
    return COLOR_PASS


def generate_report_v5(data: dict, output_path: str):
    """v5.0 资深AI产品经理版报告"""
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
    r1 = meta.add_run(f"{datetime.now().strftime('%Y年%m月%d日')}  ·  需求类型：{req_type}  ·  v5.0 资深AI产品经理版")
    r1.font.size = Pt(9)
    r1.font.color.rgb = hex_rgb(COLOR_MUTED)
    meta.paragraph_format.space_after = Pt(2)
    add_divider(doc)

    # ═══════════════════════════════════════════
    # 第一部分：核心判断
    # ═══════════════════════════════════════════
    add_section_title(doc, "一、核心结论")

    # 业务本质
    essence = data.get("brd_essence", "")
    if essence:
        add_sub_title(doc, "这个需求到底想解决什么？")
        add_callout(doc, essence)

    # 评审结论
    verdict = data.get("verdict", "")
    verdict_reason = data.get("verdict_reason", "")
    if verdict:
        add_sub_title(doc, "评审结论")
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

    # 最关键不确定性
    key_uncertainty = data.get("key_uncertainty", "")
    if key_uncertainty:
        add_sub_title(doc, "现在最卡脖子的问题")
        add_callout(doc, key_uncertainty)

    add_divider(doc)

    # ═══════════════════════════════════════════
    # 第二部分：详细诊断
    # ═══════════════════════════════════════════
    add_section_title(doc, "二、详细诊断")

    # ── 2.1 业务本质理解 ──
    biz = data.get("business_understanding", {})
    if biz:
        add_sub_title(doc, "2.1 这个业务的本质是什么？")
        scenario = biz.get("scenario", "")
        if scenario:
            add_body(doc, f"场景：{scenario}", color=COLOR_BODY, size=Pt(10), space_after=Pt(4))
        stakeholders = biz.get("stakeholders", {})
        if stakeholders:
            beneficiaries = stakeholders.get("beneficiaries", [])
            resistors = stakeholders.get("resistors", [])
            if beneficiaries:
                add_body(doc, "受益者：", bold=False, color=COLOR_PASS, size=Pt(10), space_after=Pt(2))
                for b in beneficiaries:
                    add_bullet(doc, b, color=COLOR_PASS)
            if resistors:
                add_body(doc, "可能有阻力的人：", bold=False, color=COLOR_WARN, size=Pt(10), space_after=Pt(2))
                for r in resistors:
                    add_bullet(doc, r, color=COLOR_WARN)
        goal_translation = biz.get("business_goal_translation", "")
        if goal_translation:
            add_body(doc, f"业务目标翻译：{goal_translation}", color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(4))

    # ── 2.2 系统能力模型 ──
    cap = data.get("capability_model", {})
    if cap:
        add_sub_title(doc, "2.2 系统需要提供哪些本事？")
        capabilities = cap.get("capabilities", [])
        if capabilities:
            # 创建能力表格
            table = doc.add_table(rows=1 + len(capabilities), cols=3)
            table.style = 'Table Grid'
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            headers = ["能力名称", "当前状态", "说明"]
            for i, h in enumerate(headers):
                set_cell_text(table.rows[0].cells[i], h, bold=True, color=hex_rgb("FFFFFF"))
                set_cell_bg(table.rows[0].cells[i], COLOR_PRIMARY)
            for idx, c in enumerate(capabilities):
                row = table.rows[idx + 1]
                set_cell_text(row.cells[0], c.get("name", ""), bold=True)
                status = c.get("status", "")
                status_color = COLOR_PASS if "已有" in status else (COLOR_WARN if "部分" in status else COLOR_FAIL)
                status_icon = "✅" if "已有" in status else ("⚠️" if "部分" in status else "❌")
                set_cell_text(row.cells[1], f"{status_icon} {status}", color=hex_rgb(status_color))
                set_cell_text(row.cells[2], c.get("description", ""))
        relationship = cap.get("relationship", "")
        if relationship:
            add_body(doc, f"能力之间的关系：{relationship}", color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(3))
        maturity = cap.get("overall_maturity", "")
        if maturity:
            add_body(doc, f"整体成熟度：{maturity}", color=COLOR_BODY, size=Pt(10), space_after=Pt(4))

    # ── 2.3 方案合理性评估 ──
    sol = data.get("solution_evaluation", {})
    if sol:
        add_sub_title(doc, "2.3 提出的方案能解决问题吗？")
        match = sol.get("problem_match", "")
        match_icon = "✅" if "完全" in match else ("⚠️" if "部分" in match else "❌")
        match_color = COLOR_PASS if "完全" in match else (COLOR_WARN if "部分" in match else COLOR_FAIL)
        add_body(doc, f"{match_icon} 方案与问题匹配度：{match}", color=match_color, size=Pt(10), space_after=Pt(3))
        match_details = sol.get("match_details", "")
        if match_details:
            add_body(doc, match_details, color=COLOR_BODY, size=Pt(10), space_after=Pt(3))
        alternatives = sol.get("alternatives", "")
        if alternatives:
            add_body(doc, f"替代方案：{alternatives}", color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(3))
        complexity = sol.get("complexity", "")
        if complexity:
            add_body(doc, f"复杂度评估：{complexity}", color=COLOR_BODY, size=Pt(10), space_after=Pt(4))

    # ── 2.4 前提条件检查 ──
    rules = data.get("plain_rules_check", {})
    if rules:
        add_sub_title(doc, "2.4 AI 能干什么、不能干什么，定义清楚了吗？")
        scope = rules.get("applicable_scope_defined", "")
        out = rules.get("result_rules_complete", "")
        bad = rules.get("error_cases_classified", "")
        overall = rules.get("rules_overall", "")
        add_body(doc, f"AI 到底能处理哪些情况（边界）：{_translate_status(scope)}", color=COLOR_BODY, size=Pt(10), space_after=Pt(3))
        add_body(doc, f"AI 吐出来的结果长啥样（格式/字段）：{_translate_status(out)}", color=COLOR_BODY, size=Pt(10), space_after=Pt(3))
        add_body(doc, f"出错了/异常情况怎么办：{_translate_status(bad)}", color=COLOR_BODY, size=Pt(10), space_after=Pt(3))
        blocking = rules.get("blocking_targets", [])
        if blocking:
            add_body(doc, "⚠️ 以下目标现在无法验证，因为前提条件没定好：", color=COLOR_FAIL, size=Pt(10), space_after=Pt(3))
            for t in blocking:
                add_bullet(doc, t, color=COLOR_FAIL)

    # ── 2.5 数字核对 ──
    nums = data.get("number_check", [])
    if nums:
        add_sub_title(doc, "2.5 文档里的数字靠谱吗？")
        tbl = doc.add_table(rows=1 + len(nums), cols=4)
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr = tbl.rows[0].cells
        for i, h in enumerate(["数字", "类型", "状态", "问题描述"]):
            set_cell_text(hdr[i], h, bold=True, color=hex_rgb(COLOR_PRIMARY), size=Pt(9))
        for i, n in enumerate(nums):
            row = tbl.rows[i + 1].cells
            set_cell_text(row[0], str(n.get("number", "")), size=Pt(9))
            type_val = n.get("type", "")
            type_color = COLOR_PASS if "真实" in type_val else COLOR_WARN
            set_cell_text(row[1], type_val, color=hex_rgb(type_color), size=Pt(9))
            status_val = n.get("status", "")
            status_color = COLOR_PASS if status_val == "可用" else (COLOR_WARN if status_val == "待确认" else COLOR_FAIL)
            set_cell_text(row[2], status_val, color=hex_rgb(status_color), size=Pt(9))
            set_cell_text(row[3], str(n.get("issue", "")), size=Pt(9))

    # ── 2.6 需求拆解判断 ──
    gran = data.get("breakdown_check", {})
    if gran:
        add_sub_title(doc, "2.6 需求拆得够细吗？能直接派活给开发吗？")
        is_exec = gran.get("is_executable", False)
        if is_exec:
            add_body(doc, "✅ 拆得够细了，开发可以直接开工。", color=COLOR_PASS, size=Pt(10), space_after=Pt(3))
        else:
            add_body(doc, "❌ 还没拆够细，开发拿到会懵。建议按下面拆开做：", color=COLOR_FAIL, size=Pt(10), space_after=Pt(3))
            matrix = gran.get("priority_matrix", {})
            if matrix:
                table = doc.add_table(rows=len(matrix) + 1, cols=5)
                table.style = 'Table Grid'
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                headers = ["功能模块", "痛点有多痛", "技术难不难", "规则/数据全不全", "建议优先级"]
                for i, h in enumerate(headers):
                    set_cell_text(table.rows[0].cells[i], h, bold=True, color=hex_rgb("FFFFFF"))
                    set_cell_bg(table.rows[0].cells[i], COLOR_PRIMARY)
                for idx, (k, v) in enumerate(matrix.items()):
                    row = table.rows[idx + 1]
                    set_cell_text(row.cells[0], k, bold=True)
                    set_cell_text(row.cells[1], v.get("痛点强度", ""))
                    set_cell_text(row.cells[2], v.get("技术成熟度", ""))
                    rules_lvl = v.get("规则完整度", "")
                    rules_trans = {"高": "很全", "中": "缺一些", "低": "缺很多", "极低": "基本没写"}.get(rules_lvl, rules_lvl)
                    set_cell_text(row.cells[3], rules_trans)
                    set_cell_text(row.cells[4], v.get("优先级", ""), bold=True, color=hex_rgb(COLOR_ACCENT))

    # ── 2.7 Top 3 风险 ──
    risks = data.get("risk_identification", [])
    if risks:
        add_sub_title(doc, "2.7 最大的风险是什么？（Top 3）")
        for i, risk in enumerate(risks, 1):
            rtype = risk.get("type", "")
            rdesc = risk.get("description", "")
            rprob = risk.get("probability", "")
            rimpact = risk.get("impact", "")
            rmitigation = risk.get("mitigation", "")
            rcolor = _risk_color(rprob, rimpact)
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            r = p.add_run(f"{i}. [{rtype}] {rdesc}")
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.name = "微软雅黑"
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r.font.color.rgb = hex_rgb(rcolor)
            add_body(doc, f"发生概率：{rprob}  |  影响程度：{rimpact}", color=COLOR_MUTED, size=Pt(10), space_after=Pt(2))
            if rmitigation:
                add_body(doc, f"应对方案：{rmitigation}", color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(4))

    add_divider(doc)

    # ═══════════════════════════════════════════
    # 第三部分：接下来找谁拿什么
    # ═══════════════════════════════════════════
    add_section_title(doc, "三、接下来找谁拿什么")

    questions = data.get("top_3_questions", [])
    if questions:
        for i, q in enumerate(questions, 1):
            question = q.get("question", "")
            who = q.get("who", "")
            target = q.get("what_to_get", "")
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            r = p.add_run(f"{i}. 问什么：{question}")
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.name = "微软雅黑"
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r.font.color.rgb = hex_rgb(COLOR_BODY)
            if who:
                add_body(doc, who, indent=0.5, color=COLOR_MUTED, size=Pt(10), space_after=Pt(2))
            if target:
                add_body(doc, f"拿到什么算成功：{target}", indent=0.5, color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(4))

    # ═══════════════════════════════════════════
    # 第四部分：先做什么后做什么（仅阶段二）
    # ═══════════════════════════════════════════
    roadmap = data.get("roadmap", {})
    if roadmap and isinstance(roadmap, dict):
        add_section_title(doc, "四、先做什么后做什么")
        phase1 = roadmap.get("phase1", {})
        phase2 = roadmap.get("phase2", {})
        phase3 = roadmap.get("phase3", {})
        for phase, label in [(phase1, "第一阶段（验证期）"), (phase2, "第二阶段（扩展期）"), (phase3, "第三阶段（成熟期）")]:
            if phase:
                goal = phase.get("goal", "")
                scope = phase.get("scope", "")
                criteria = phase.get("success_criteria", phase.get("dependencies", ""))
                timeline = phase.get("timeline", "")
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(8)
                r = p.add_run(label)
                r.bold = True
                r.font.size = Pt(11)
                r.font.name = "微软雅黑"
                r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                r.font.color.rgb = hex_rgb(COLOR_SECONDARY)
                if goal:
                    add_body(doc, f"目标：{goal}", color=COLOR_BODY, size=Pt(10), space_after=Pt(2))
                if scope:
                    add_body(doc, f"范围：{scope}", color=COLOR_BODY, size=Pt(10), space_after=Pt(2))
                if criteria:
                    add_body(doc, f"验证标准/依赖：{criteria}", color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(2))
                if timeline:
                    add_body(doc, f"预计周期：{timeline}", color=COLOR_MUTED, size=Pt(10), space_after=Pt(4))

    # ── 页脚 ──
    doc.add_paragraph()
    add_divider(doc)
    footer = doc.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer.add_run("— 本文件由 AI 产品经理 Agent (v5.0 资深AI产品经理版) 生成，供内部参考 —")
    fr.font.size = Pt(8)
    fr.font.color.rgb = hex_rgb(COLOR_MUTED)
    fr.italic = True

    doc.save(output_path)
    print(f"评审报告已生成: {output_path}")


def generate_report_brd(data: dict, output_path: str):
    """BRD 需求澄清纪要（v4.2 彻底大白话版）"""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.8)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.5)

    title = doc.add_heading('BRD 需求诊断报告', level=0)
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

    add_section_title(doc, "一、核心结论")
    essence = data.get("brd_essence", "")
    if essence:
        add_sub_title(doc, "这个需求到底想解决什么？")
        add_callout(doc, essence)

    verdict = data.get("verdict", "")
    verdict_reason = data.get("verdict_reason", "")
    if verdict:
        add_sub_title(doc, "评审结论")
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

    key_uncertainty = data.get("key_uncertainty", "")
    if key_uncertainty:
        add_sub_title(doc, "现在最卡脖子的问题")
        add_callout(doc, key_uncertainty)

    add_divider(doc)
    add_section_title(doc, "二、详细诊断")

    pain = data.get("pain_point_validation", {})
    if pain:
        add_sub_title(doc, "痛点是不是真的？")
        owner = pain.get("owner", {}).get("strength", "未知")
        freq = pain.get("frequency_impact", {}).get("strength", "未知")
        cost = pain.get("cost_of_inaction", {}).get("strength", "未知")
        trans = {"强": "✅ 证据很扎实", "弱": "⚠️ 证据有点虚", "缺失": "❌ 没提到"}
        add_body(doc, f"谁在痛：{trans.get(owner, owner)}", color=COLOR_BODY, size=Pt(10), space_after=Pt(3))
        add_body(doc, f"痛得多频繁/多狠：{trans.get(freq, freq)}", color=COLOR_BODY, size=Pt(10), space_after=Pt(3))
        add_body(doc, f"不解决有多大损失：{trans.get(cost, cost)}", color=COLOR_BODY, size=Pt(10), space_after=Pt(3))

    rules = data.get("plain_rules_check", {})
    if rules:
        add_sub_title(doc, "AI 能干什么、不能干什么，定义清楚了吗？")
        scope = rules.get("applicable_scope_defined", "")
        out = rules.get("result_rules_complete", "")
        bad = rules.get("error_cases_classified", "")
        add_body(doc, f"AI 到底能处理哪些情况（边界）：{_translate_status(scope)}", color=COLOR_BODY, size=Pt(10), space_after=Pt(3))
        add_body(doc, f"AI 吐出来的结果长啥样（格式/字段）：{_translate_status(out)}", color=COLOR_BODY, size=Pt(10), space_after=Pt(3))
        add_body(doc, f"出错了/异常情况怎么办：{_translate_status(bad)}", color=COLOR_BODY, size=Pt(10), space_after=Pt(3))
        blocking = rules.get("blocking_targets", [])
        if blocking:
            add_body(doc, "⚠️ 以下目标现在无法验证，因为前提条件没定好：", color=COLOR_FAIL, size=Pt(10), space_after=Pt(3))
            for t in blocking:
                add_bullet(doc, t, color=COLOR_FAIL)

    nums = data.get("number_check", [])
    if nums:
        add_sub_title(doc, "文档里的数字靠谱吗？")
        for n in nums:
            num_val = n.get("number", "")
            n_type = n.get("type", "")
            n_issue = n.get("issue", "")
            type_txt = "✅ 已发生的真数据" if "真实" in n_type else "🤔 拍脑袋定的目标/需要解释"
            status_txt = n.get("status", "")
            if n_issue and ("待确认" in status_txt or "无效" in status_txt):
                add_body(doc, f"· {num_val}（{type_txt}）：{n_issue}", color=COLOR_WARN, size=Pt(10), space_after=Pt(3))

    gran = data.get("breakdown_check", {})
    if gran:
        add_sub_title(doc, "需求拆得够细吗？能直接派活给开发吗？")
        is_exec = gran.get("is_executable", False)
        if is_exec:
            add_body(doc, "✅ 拆得够细了，开发可以直接开工。", color=COLOR_PASS, size=Pt(10), space_after=Pt(3))
        else:
            add_body(doc, "❌ 还没拆够细，开发拿到会懵。建议按下面拆开做：", color=COLOR_FAIL, size=Pt(10), space_after=Pt(3))
            matrix = gran.get("priority_matrix", {})
            if matrix:
                table = doc.add_table(rows=len(matrix) + 1, cols=5)
                table.style = 'Table Grid'
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                headers = ["功能模块", "痛点有多痛", "技术难不难", "规则/数据全不全", "建议优先级"]
                for i, h in enumerate(headers):
                    set_cell_text(table.rows[0].cells[i], h, bold=True, color=hex_rgb("FFFFFF"))
                    set_cell_bg(table.rows[0].cells[i], COLOR_PRIMARY)
                for idx, (k, v) in enumerate(matrix.items()):
                    row = table.rows[idx + 1]
                    set_cell_text(row.cells[0], k, bold=True)
                    set_cell_text(row.cells[1], v.get("痛点强度", ""))
                    set_cell_text(row.cells[2], v.get("技术成熟度", ""))
                    rules_lvl = v.get("规则完整度", "")
                    rules_trans = {"高": "很全", "中": "缺一些", "低": "缺很多", "极低": "基本没写"}.get(rules_lvl, rules_lvl)
                    set_cell_text(row.cells[3], rules_trans)
                    set_cell_text(row.cells[4], v.get("优先级", ""), bold=True, color=hex_rgb(COLOR_ACCENT))

    add_divider(doc)
    add_section_title(doc, "三、接下来找谁拿什么")
    questions = data.get("top_3_questions", [])
    if questions:
        for i, q in enumerate(questions, 1):
            question = q.get("question", "")
            who = q.get("who", "")
            target = q.get("what_to_get", "")
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            r = p.add_run(f"{i}. 问什么：{question}")
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.name = "微软雅黑"
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            r.font.color.rgb = hex_rgb(COLOR_BODY)
            if who:
                add_body(doc, who, indent=0.5, color=COLOR_MUTED, size=Pt(10), space_after=Pt(2))
            if target:
                add_body(doc, f"拿到什么算成功：{target}", indent=0.5, color=COLOR_SECONDARY, size=Pt(10), space_after=Pt(4))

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


def generate_report_v4_1(data: dict, output_path: str):
    """v4.2 彻底大白话版报告（兼容旧版数据）"""
    data.setdefault("plain_rules_check", data.get("spec_check", {}))
    data.setdefault("number_check", data.get("number_audit", []))
    data.setdefault("breakdown_check", data.get("granularity_check", {}))
    spec = data.get("plain_rules_check", {})
    if "input_space_defined" in spec:
        spec = {
            "applicable_scope_defined": spec.get("input_space_defined", ""),
            "result_rules_complete": spec.get("output_rules_exhaustive", ""),
            "error_cases_classified": spec.get("bad_case_classified", ""),
            "rules_overall": spec.get("spec_overall", ""),
            "blocking_targets": spec.get("blocking_targets", []),
        }
        data["plain_rules_check"] = spec
    gran = data.get("breakdown_check", {})
    if "decomposition_framework" in gran:
        gran = {
            "is_executable": gran.get("is_executable", True),
            "breakdown_framework": gran.get("decomposition_framework", ""),
            "priority_matrix": gran.get("priority_matrix", {}),
        }
        data["breakdown_check"] = gran
    # 对于旧版 v4.1 数据，使用 v5 报告生成器（它兼容旧字段）
    generate_report_v5(data, output_path)


def generate_report_v4(data: dict, output_path: str):
    """v4.0 痛点共创版报告（兼容旧版）"""
    generate_report_v5(data, output_path)


def generate_report_v3(data: dict, output_path: str):
    """v3.0 需求侦查版（兼容旧版）"""
    generate_report_v5(data, output_path)


def generate_report_pm(data: dict, output_path: str):
    """旧版 PM 分析纪要（保留兼容）"""
    generate_report_v5(data, output_path)


def generate_report_legacy(data: dict, output_path: str):
    """旧版评分结构兼容"""
    generate_report_v5(data, output_path)


def generate_report(data: dict, output_path: str):
    """自动判断格式 — 统一走 v5 报告生成器"""
    generate_report_v5(data, output_path)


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
