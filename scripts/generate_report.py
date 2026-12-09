#!/usr/bin/env python3
"""Render a validated bid-review JSON payload to a professional DOCX report."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any, Iterable

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from validate_payload import validate


# standard_business_brief preset with a named Chinese-font override.
FONT = "Microsoft YaHei"
BLUE = "2E74B5"
DARK_BLUE = "1F4D78"
INK = "20242A"
MUTED = "667085"
LIGHT_GRAY = "F2F4F7"
MID_GRAY = "D0D5DD"
WHITE = "FFFFFF"
RED = "9B1C1C"
AMBER = "7A5A00"
GREEN = "1F6B45"
TABLE_WIDTH_DXA = 9360
TABLE_INDENT_DXA = 120


DOMAIN_LABELS = {
    "QUALIFICATION": "资格性",
    "COMPLIANCE": "符合性",
    "STAR_MANDATORY": "星号/强制项",
    "ATTACHMENT_FORMAT": "附件格式",
    "IMPORTANT_TABLES": "重要表格",
    "PAGE_REFERENCES": "响应页码",
    "CERTIFICATE_VALIDITY": "证件有效期",
    "SIGNATURE_STAMP": "签字盖章",
    "CROSS_FILE_CONSISTENCY": "跨文件一致性",
    "VERSION_DIFF": "版本差异",
    "TECHNICAL_RESPONSE": "技术响应偏离",
    "SCORING": "评分核查",
}
STATUS_LABELS = {
    "PASS": "通过",
    "PASS_WITH_NOTES": "通过（有提示）",
    "NEEDS_FIX": "待修改",
    "FAIL": "不通过",
    "MANUAL_REVIEW": "待人工确认",
    "NOT_REVIEWED": "未审查",
    "NOT_APPLICABLE": "不适用",
}
STAGE_LABELS = {
    "INITIAL": "初审",
    "SECONDARY": "复审",
    "FINAL": "终审",
    "COMPREHENSIVE": "全面审查"
}
BRANCH_LABELS = {"TECHNICAL_DEVIATION": "技术响应偏离", "SCORING": "评分核查"}


def set_run_font(run, size: float | None = None, bold: bool | None = None,
                 color: str = INK, name: str = FONT) -> None:
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), name)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top: int = 80, start: int = 120,
                     bottom: int = 80, end: int = 120) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for tag, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{tag}"))
        if node is None:
            node = OxmlElement(f"w:{tag}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def apply_table_geometry(table, widths: Iterable[int], indent: int = TABLE_INDENT_DXA) -> None:
    widths = list(widths)
    if sum(widths) != TABLE_WIDTH_DXA:
        raise ValueError(f"Table widths must sum to {TABLE_WIDTH_DXA}, got {sum(widths)}")
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(TABLE_WIDTH_DXA))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), str(indent))
    tbl_ind.set(qn("w:type"), "dxa")
    layout = tbl_pr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tbl_pr.append(layout)
    layout.set(qn("w:type"), "fixed")
    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            width = widths[min(idx, len(widths) - 1)]
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(width))
            tc_w.set(qn("w:type"), "dxa")
            set_cell_margins(cell)


def repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    tr_pr.append(header)


def style_cell(cell, text: str, *, bold: bool = False, color: str = INK,
               fill: str | None = None, align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.LEFT,
               size: float = 9.5) -> None:
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.1
    run = p.add_run(text if text not in (None, "") else "—")
    set_run_font(run, size=size, bold=bold, color=color)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    if fill:
        set_cell_shading(cell, fill)


def add_table(doc, rows: int, widths: list[int]):
    table = doc.add_table(rows=rows, cols=len(widths))
    table.style = "Table Grid"
    apply_table_geometry(table, widths)
    return table


def add_heading(doc, text: str, level: int = 1) -> None:
    p = doc.add_paragraph(style=f"Heading {level}")
    p.add_run(text)


def add_body(doc, text: str, *, color: str = INK, bold: bool = False,
             after: float = 6, align: WD_ALIGN_PARAGRAPH | None = None) -> None:
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.1
    run = p.add_run(text)
    set_run_font(run, size=11, bold=bold, color=color)


def add_page_field(paragraph, field_name: str) -> None:
    run = paragraph.add_run()
    fld_char1 = OxmlElement("w:fldChar")
    fld_char1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = field_name
    fld_char2 = OxmlElement("w:fldChar")
    fld_char2.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_char1, instr, fld_char2])
    set_run_font(run, size=9, color=MUTED)


def configure_document(doc: Document) -> None:
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.right_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = FONT
    normal._element.rPr.rFonts.set(qn("w:ascii"), FONT)
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), FONT)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.font.size = Pt(11)
    normal.font.color.rgb = RGBColor.from_string(INK)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.1
    for level, size, before, after, color in (
        (1, 16, 16, 8, BLUE),
        (2, 13, 12, 6, BLUE),
        (3, 12, 8, 4, DARK_BLUE),
    ):
        style = styles[f"Heading {level}"]
        style.font.name = FONT
        style._element.rPr.rFonts.set(qn("w:ascii"), FONT)
        style._element.rPr.rFonts.set(qn("w:hAnsi"), FONT)
        style._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True

    header = section.header
    p = header.paragraphs[0]
    p.text = "投标文件审查｜证据式检查报告"
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_run_font(p.runs[0], size=9, bold=True, color=MUTED)

    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run("第 ")
    set_run_font(r, size=9, color=MUTED)
    add_page_field(p, "PAGE")
    r = p.add_run(" 页 / 共 ")
    set_run_font(r, size=9, color=MUTED)
    add_page_field(p, "NUMPAGES")
    r = p.add_run(" 页")
    set_run_font(r, size=9, color=MUTED)


def location_text(loc: dict[str, Any] | None) -> str:
    if not loc:
        return "未提供"
    parts = [loc.get("file_name") or loc.get("file_id") or "未知文件"]
    if loc.get("section"):
        parts.append(str(loc["section"]))
    if loc.get("pdf_page"):
        parts.append(f"PDF 第{loc['pdf_page']}页")
    if loc.get("printed_page"):
        parts.append(f"印刷页码 {loc['printed_page']}")
    return "｜".join(parts)


def evidence_text(evidence: dict[str, Any] | None) -> str:
    if not evidence:
        return "—"
    return "\n".join(part for part in (
        location_text(evidence.get("location")), evidence.get("exact_text"), evidence.get("context")
    ) if part)


def conclusion_style(status: str) -> tuple[str, str, str]:
    if status == "PASS":
        return "通过", GREEN, "EAF6EF"
    if status == "FAIL":
        return "不通过", RED, "FDECEC"
    return "待人工确认", AMBER, "FFF7DD"


def render_title(doc: Document, data: dict[str, Any], template_mode: bool) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run("投标文件审查报告")
    set_run_font(run, size=23, bold=True, color=INK)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(16)
    branches = data.get("branch", ["STANDARD"])
    scopes = [STAGE_LABELS[data["review_stage"]]] if "STANDARD" in branches else []
    scopes.extend(BRANCH_LABELS[branch] for branch in branches if branch in BRANCH_LABELS)
    subtitle = f"审查范围：{'、'.join(scopes)}｜报告编号：{data.get('review_id', '由工作流生成')}"
    run = p.add_run(subtitle)
    set_run_font(run, size=11, color=MUTED)

    label, color, fill = conclusion_style(data.get("overall_status", "MANUAL_REVIEW_REQUIRED"))
    table = add_table(doc, 1, [1900, 7460])
    style_cell(table.cell(0, 0), "基本结论", bold=True, color=WHITE, fill=color,
               align=WD_ALIGN_PARAGRAPH.CENTER, size=11)
    conclusion = "模板：由工作流填充结论" if template_mode else data.get("conclusion_text") or label
    style_cell(table.cell(0, 1), f"{label}｜{conclusion}", bold=True, color=color, fill=fill, size=11)


def render_project(doc: Document, data: dict[str, Any]) -> None:
    add_heading(doc, "一、项目与审查信息", 1)
    project = data.get("project", {})
    rows = [
        ("项目名称", project.get("project_name")),
        ("项目编号/包号", " / ".join(x for x in [project.get("project_number"), project.get("lot_number")] if x)),
        ("采购人", project.get("purchaser")),
        ("投标人", project.get("bidder")),
        ("生成时间", data.get("generated_at")),
    ]
    table = add_table(doc, len(rows), [1800, 7560])
    for idx, (label, value) in enumerate(rows):
        style_cell(table.cell(idx, 0), label, bold=True, color=DARK_BLUE, fill=LIGHT_GRAY)
        style_cell(table.cell(idx, 1), str(value or "待填写"))


def render_dashboard(doc: Document, data: dict[str, Any]) -> None:
    add_heading(doc, "二、审查总览", 1)
    headers = ["检查域", "状态", "A", "B", "C", "人工", "说明"]
    dashboard = data.get("dashboard", [])
    table = add_table(doc, max(2, len(dashboard) + 1), [1600, 1100, 700, 700, 700, 700, 3860])
    for idx, header in enumerate(headers):
        style_cell(table.cell(0, idx), header, bold=True, color=WHITE, fill=DARK_BLUE,
                   align=WD_ALIGN_PARAGRAPH.CENTER)
    repeat_table_header(table.rows[0])
    if not dashboard:
        dashboard = [{"domain": key, "status": "NOT_REVIEWED", "a_count": 0, "b_count": 0,
                      "c_count": 0, "manual_count": 0, "note": "由工作流填充"}
                     for key in DOMAIN_LABELS]
        while len(table.rows) < len(dashboard) + 1:
            table.add_row()
        apply_table_geometry(table, [1600, 1100, 700, 700, 700, 700, 3860])
    for row_idx, item in enumerate(dashboard, start=1):
        values = [
            DOMAIN_LABELS.get(item.get("domain"), item.get("domain", "")),
            STATUS_LABELS.get(item.get("status"), item.get("status", "")),
            str(item.get("a_count", 0)), str(item.get("b_count", 0)), str(item.get("c_count", 0)),
            str(item.get("manual_count", 0)), item.get("note") or "—"
        ]
        for col_idx, value in enumerate(values):
            align = WD_ALIGN_PARAGRAPH.CENTER if col_idx in range(1, 6) else WD_ALIGN_PARAGRAPH.LEFT
            style_cell(table.cell(row_idx, col_idx), value, align=align, size=9)

    summary = data.get("summary", {})
    add_body(doc, f"问题统计：A 类 {summary.get('a_count', 0)} 项，B 类 {summary.get('b_count', 0)} 项，"
                  f"C 类 {summary.get('c_count', 0)} 项，待人工确认 {summary.get('manual_count', 0)} 项。",
             bold=True, color=DARK_BLUE, after=4)


def render_files(doc: Document, data: dict[str, Any]) -> None:
    add_heading(doc, "三、文件与解析完整性", 1)
    headers = ["编号", "文件名", "角色", "页数", "解析状态", "备注"]
    files = data.get("files", [])
    table = add_table(doc, max(2, len(files) + 1), [900, 2300, 900, 700, 1100, 3460])
    for idx, header in enumerate(headers):
        style_cell(table.cell(0, idx), header, bold=True, color=WHITE, fill=DARK_BLUE,
                   align=WD_ALIGN_PARAGRAPH.CENTER)
    repeat_table_header(table.rows[0])
    if not files:
        files = [{"file_id": "—", "name": "由工作流填充", "role": "—", "page_count": None,
                  "parse_status": "—", "notes": "—"}]
    for row_idx, item in enumerate(files, start=1):
        values = [item.get("file_id"), item.get("name"), item.get("role"), item.get("page_count"),
                  item.get("parse_status"), item.get("notes")]
        for col_idx, value in enumerate(values):
            align = WD_ALIGN_PARAGRAPH.CENTER if col_idx in (0, 2, 3, 4) else WD_ALIGN_PARAGRAPH.LEFT
            style_cell(table.cell(row_idx, col_idx), str(value or "—"), align=align, size=9)
    parse = data.get("parsing_summary", {})
    coverage = "完整" if parse.get("coverage_complete") else "不完整/待确认"
    add_body(doc, f"解析覆盖：{coverage}。{parse.get('notes') or ''}", color=MUTED)


def render_findings(doc: Document, data: dict[str, Any]) -> None:
    add_heading(doc, "四、问题清单", 1)
    findings = sorted(data.get("findings", []), key=lambda x: ("ABC".find(x.get("risk_level", "C")), x.get("finding_id", "")))
    if not findings:
        add_body(doc, "当前无 A/B/C 类问题。模板使用时，本节由工作流逐条填充。", color=MUTED)
        return
    labels = [
        ("投标文件位置/页码", lambda f: location_text(f.get("bid_location"))),
        ("当前内容", lambda f: f.get("current_content")),
        ("招标文件依据/页码", lambda f: evidence_text(f.get("tender_basis"))),
        ("差异说明", lambda f: f.get("difference")),
        ("是否可能废标", lambda f: "是" if f.get("may_cause_rejection") else "否/未确认"),
        ("风险说明", lambda f: f.get("rejection_rationale") or "无"),
        ("明确修改方法", lambda f: f.get("corrective_action")),
        ("置信度/复核状态", lambda f: f"{f.get('confidence', '—')} / {f.get('review_status', '—')}")
    ]
    risk_colors = {"A": RED, "B": AMBER, "C": DARK_BLUE}
    risk_fills = {"A": "FDECEC", "B": "FFF7DD", "C": "EEF4FA"}
    for finding in findings:
        risk = finding.get("risk_level", "C")
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(f"[{risk} 类] {finding.get('finding_id', '')}｜{finding.get('title', '')}")
        set_run_font(run, size=12, bold=True, color=risk_colors[risk])
        details = [(label, getter(finding)) for label, getter in labels]
        if finding.get("related_locations"):
            details.append(("其他关联位置", "\n".join(map(location_text, finding["related_locations"]))))
        table = add_table(doc, len(details), [1750, 7610])
        for row_idx, (label, value) in enumerate(details):
            style_cell(table.cell(row_idx, 0), label, bold=True, color=risk_colors[risk], fill=risk_fills[risk], size=9)
            style_cell(table.cell(row_idx, 1), str(value or "—"), size=9.5)


def render_manual(doc: Document, data: dict[str, Any]) -> None:
    add_heading(doc, "五、待人工确认事项", 1)
    items = data.get("manual_reviews", [])
    if not items:
        add_body(doc, "无待人工确认事项。", color=MUTED)
        return
    for item in items:
        rows = [
            ("事项", f"{item.get('item_id', '')}｜{item.get('title', '')}"),
            ("位置", location_text(item.get("location"))),
            ("招标依据", evidence_text(item.get("basis"))),
            ("无法确认原因", item.get("reason")),
            ("是否阻断结论", "是" if item.get("blocks_conclusion") else "否"),
            ("人工核验方法", item.get("recommended_action")),
            ("状态", {"OPEN": "待核验", "CONFIRMED": "已确认", "CLOSED": "已关闭"}.get(item.get("status")))
        ]
        table = add_table(doc, len(rows), [1750, 7610])
        for idx, (label, value) in enumerate(rows):
            style_cell(table.cell(idx, 0), label, bold=True, color=AMBER, fill="FFF7DD")
            style_cell(table.cell(idx, 1), str(value or "—"))
        doc.add_paragraph().paragraph_format.space_after = Pt(2)


def render_conflicts(doc: Document, data: dict[str, Any]) -> None:
    add_heading(doc, "六、招标文件内部冲突", 1)
    conflicts = data.get("tender_conflicts", [])
    if not conflicts:
        add_body(doc, "未发现需要列示的招标文件内部冲突。", color=MUTED)
        return
    for item in conflicts:
        add_body(doc, f"{item.get('conflict_id', '')}｜{item.get('topic', '')}", bold=True, color=AMBER, after=3)
        for idx, ev in enumerate(item.get("evidences", []), start=1):
            add_body(doc, f"依据 {idx}：{evidence_text(ev)}", after=3)
        add_body(doc, f"影响：{item.get('impact', '—')}\n建议：{item.get('recommendation', '—')}", color=DARK_BLUE)


def render_limitations(doc: Document, data: dict[str, Any]) -> None:
    add_heading(doc, "七、未覆盖范围与限制", 1)
    limitations = data.get("limitations", [])
    if not limitations:
        add_body(doc, "未发现需要列示的覆盖限制。", color=MUTED)
        return
    table = add_table(doc, len(limitations) + 1, [1200, 2860, 2400, 2900])
    for idx, header in enumerate(["代码", "说明", "影响", "建议"]):
        style_cell(table.cell(0, idx), header, bold=True, color=WHITE, fill=DARK_BLUE,
                   align=WD_ALIGN_PARAGRAPH.CENTER)
    repeat_table_header(table.rows[0])
    for row_idx, item in enumerate(limitations, start=1):
        values = [item.get("code"), item.get("description"), item.get("impact"), item.get("recommended_action")]
        for col_idx, value in enumerate(values):
            style_cell(table.cell(row_idx, col_idx), str(value or "—"), size=9)


def render_conclusion(doc: Document, data: dict[str, Any]) -> None:
    add_heading(doc, "八、结论与下一步", 1)
    label, color, fill = conclusion_style(data.get("overall_status", "MANUAL_REVIEW_REQUIRED"))
    table = add_table(doc, 3, [1900, 7460])
    style_cell(table.cell(0, 0), "基本结论", bold=True, color=WHITE, fill=color, align=WD_ALIGN_PARAGRAPH.CENTER)
    style_cell(table.cell(0, 1), label, bold=True, color=color, fill=fill, size=11)
    gate_label = "本次范围能否通过" if data.get("branch", ["STANDARD"]) != ["STANDARD"] else "能否进入下一阶段"
    style_cell(table.cell(1, 0), gate_label, bold=True, color=DARK_BLUE, fill=LIGHT_GRAY)
    gate = data.get("can_enter_next_stage")
    gate_text = "可以" if gate is True else "不可以" if gate is False else "待人工确认"
    style_cell(table.cell(1, 1), gate_text, bold=True)
    style_cell(table.cell(2, 0), "结论说明", bold=True, color=DARK_BLUE, fill=LIGHT_GRAY)
    style_cell(table.cell(2, 1), data.get("conclusion_text") or "由工作流生成")
    add_body(doc, "说明：本报告依据已上传且成功解析的文件生成，用于内部质量检查，不代替采购人、评审专家或法律专业人员的最终判断。",
             color=MUTED, after=0)


def render_review_items(doc: Document, items: list[dict[str, Any]]) -> None:
    add_heading(doc, "附录　逐项核查", 1)
    if not items:
        add_body(doc, "逐项记录由工作流填充。", color=MUTED)
        return
    table = add_table(doc, len(items) + 1, [2070, 3645, 3645])
    for col, label in enumerate(["事项与状态", "招标依据", "投标证据与观察"]):
        style_cell(table.cell(0, col), label, bold=True, color=WHITE, fill=DARK_BLUE)
    repeat_table_header(table.rows[0])
    for row, item in enumerate(items, start=1):
        scope = DOMAIN_LABELS[item["domain"]]
        label = STATUS_LABELS[item["status"]]
        evidence = "\n".join(map(location_text, item["bid_locations"]))
        columns = (
            f"{scope}\n{item['item_id']} {item['title']}\n{label}",
            evidence_text(item["tender_basis"]),
            "\n".join(part for part in (evidence, item["observation"]) if part),
        )
        for col, value in enumerate(columns):
            style_cell(table.cell(row, col), value, size=9)


def build_report(data: dict[str, Any], output: Path, template_mode: bool = False) -> None:
    doc = Document()
    configure_document(doc)
    render_title(doc, data, template_mode)
    render_project(doc, data)
    render_dashboard(doc, data)
    render_files(doc, data)
    render_findings(doc, data)
    render_manual(doc, data)
    render_conflicts(doc, data)
    render_limitations(doc, data)
    render_conclusion(doc, data)
    if template_mode or "review_items" in data:
        render_review_items(doc, data.get("review_items", []))
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)


def template_payload() -> dict[str, Any]:
    dashboard = [
        {"domain": key, "status": "NOT_REVIEWED", "a_count": 0, "b_count": 0,
         "c_count": 0, "manual_count": 0, "note": "由工作流填充"}
        for key in DOMAIN_LABELS
    ]
    return {
        "schema_version": "1.0.0",
        "review_id": "由工作流生成",
        "generated_at": "由工作流生成",
        "review_stage": "INITIAL",
        "project": {"project_name": "待填写", "project_number": "待填写", "lot_number": "待填写",
                    "purchaser": "待填写", "bidder": "待填写"},
        "files": [],
        "parsing_summary": {"coverage_complete": False, "notes": "由工作流填充"},
        "dashboard": dashboard,
        "findings": [],
        "manual_reviews": [],
        "tender_conflicts": [],
        "limitations": [],
        "summary": {"a_count": 0, "b_count": 0, "c_count": 0, "manual_count": 0,
                    "conflict_count": 0, "open_finding_count": 0},
        "overall_status": "MANUAL_REVIEW_REQUIRED",
        "can_enter_next_stage": None,
        "conclusion_text": "由工作流填充"
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--input", type=Path, help="Validated review-result JSON")
    group.add_argument("--template", action="store_true", help="Generate a blank reusable report template")
    parser.add_argument("--output", required=True, type=Path, help="Output .docx path")
    args = parser.parse_args()
    if args.template:
        data = template_payload()
    else:
        with args.input.open("r", encoding="utf-8") as handle:
            data = json.load(handle)
        errors = validate(data)
        if errors:
            parser.exit(1, "\n".join(errors) + "\n")
    build_report(data, args.output, template_mode=args.template)


if __name__ == "__main__":
    main()
