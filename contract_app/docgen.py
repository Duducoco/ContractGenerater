"""Word document generation helpers."""

try:
    from docx import Document
    from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    Document = None

from .rmb import num_to_rmb_upper


def set_cell_border(cell, **kwargs):
    """给单元格设置边框。"""
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        if edge in kwargs:
            element = OxmlElement(tag)
            for attr, val in kwargs[edge].items():
                element.set(qn(attr), val)
            tc_borders.append(element)
    tc_pr.append(tc_borders)


def set_table_borders(table):
    """给整张表设置黑色细边框。"""
    border_attrs = {"w:val": "single", "w:sz": "4", "w:space": "0", "w:color": "000000"}
    for row in table.rows:
        for cell in row.cells:
            set_cell_border(cell, top=border_attrs, left=border_attrs, bottom=border_attrs, right=border_attrs)


def add_run_with_font(para, text, bold=False, size=12, font_name="宋体", color=None):
    run = para.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    if color:
        run.font.color.rgb = RGBColor(*color)
    return run


def setup_page_layout(doc):
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    for attr in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
        setattr(section, attr, Cm(2.5))


def generate_document(data: dict, save_path: str):
    """根据 data 字典生成 Word 文档。"""
    doc = Document()
    setup_page_layout(doc)

    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_para.paragraph_format.space_after = Pt(6)
    add_run_with_font(title_para, data["title"], bold=True, size=16)

    def add_info_line(label, value, bold_label=True):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        add_run_with_font(p, label, bold=bold_label, size=11)
        add_run_with_font(p, value, bold=False, size=11)
        return p

    add_info_line("供应商：", data["supplier"])
    add_info_line("纳税人识别号：", data["supplier_tax"])
    add_info_line("购买方：", data["buyer"])
    add_info_line("纳税人识别号：", data["buyer_tax"])
    if data.get("service_name"):
        add_info_line("服务名称：", data["service_name"])
    add_info_line("业务描述：", data["business_desc"])

    cost_title = doc.add_paragraph()
    cost_title.paragraph_format.space_before = Pt(6)
    cost_title.paragraph_format.space_after = Pt(4)
    add_run_with_font(cost_title, "成本报价：", bold=True, size=11)

    rows_data = data.get("rows", [])
    headers = data.get("headers")
    if not headers:
        table_type = data.get("table_type", "数据标注")
        if table_type == "数据标注":
            headers = ["数据类型", "条数", "单价（元）", "总价（元）"]
        else:
            headers = data.get("custom_headers", ["项目", "数量", "单价（元）", "总价（元）"])

    col_count = len(headers)
    table = doc.add_table(rows=1 + len(rows_data) + 1, cols=col_count)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"

    def set_cell_format(p, alignment=WD_ALIGN_PARAGRAPH.LEFT):
        p.alignment = alignment
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE

    hdr_row = table.rows[0]
    for ci, h in enumerate(headers):
        cell = hdr_row.cells[ci]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        set_cell_format(p)
        add_run_with_font(p, h, bold=True, size=12)

    total_amount = 0.0
    for ri, row_vals in enumerate(rows_data):
        tr = table.rows[ri + 1]
        for ci in range(col_count):
            cell = tr.cells[ci]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            set_cell_format(p)
            val = row_vals[ci] if ci < len(row_vals) else ""
            add_run_with_font(p, str(val), size=12)
        try:
            total_amount += float(str(row_vals[-1]).replace(",", ""))
        except Exception:
            pass

    last_tr = table.rows[-1]
    merged = last_tr.cells[0]
    for ci in range(1, col_count):
        merged = merged.merge(last_tr.cells[ci])
    p = merged.paragraphs[0]
    set_cell_format(p)
    amount_label = data.get("amount_label", "合同金额")
    rmb_upper = num_to_rmb_upper(total_amount)
    amount_text = f"{amount_label}   小写：¥{total_amount:,.2f}   大写：{rmb_upper}"
    add_run_with_font(p, amount_text, bold=True, size=12)

    set_table_borders(table)

    doc.add_paragraph()
    doc.add_paragraph()

    date_para = doc.add_paragraph()
    date_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    date_para.paragraph_format.space_before = Pt(2)
    date_para.paragraph_format.space_after = Pt(4)
    add_run_with_font(date_para, data["sign_date"], size=11)

    supplier_para = doc.add_paragraph()
    supplier_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    supplier_para.paragraph_format.space_before = Pt(2)
    add_run_with_font(supplier_para, data["supplier"], size=11)

    doc.save(save_path)


def generate_acceptance_report(data: dict, save_path: str):
    """生成验收报告。"""
    doc = Document()
    setup_page_layout(doc)

    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_para.paragraph_format.space_after = Pt(10)
    add_run_with_font(title_para, data.get("title", "验收报告"), bold=True, size=16)

    buyer = str(data.get("buyer", "")).strip()
    supplier = str(data.get("supplier", "")).strip()
    service_name = str(data.get("service_name", "")).strip()
    business_desc = str(data.get("business_desc", "")).strip().rstrip("。")

    intro_para = doc.add_paragraph()
    intro_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    intro_para.paragraph_format.first_line_indent = Pt(24)
    intro_para.paragraph_format.space_after = Pt(6)
    intro_text = (
        f"{buyer}（购买方）委托{supplier}（供应商）采购的“{service_name}”服务项目，"
        f"旨在{business_desc}。"
    )
    add_run_with_font(intro_para, intro_text, size=12)

    review_para = doc.add_paragraph()
    review_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    review_para.paragraph_format.first_line_indent = Pt(24)
    review_para.paragraph_format.space_after = Pt(6)
    add_run_with_font(
        review_para,
        "经审查，该项目服务内容已按合同约定全部完成交付，实际交付成果符合合同约定的技术指标与服务要求，验收通过。",
        size=12,
    )

    detail_para = doc.add_paragraph()
    detail_para.paragraph_format.space_after = Pt(6)
    add_run_with_font(detail_para, "具体交付明细如下：", size=12)

    headers = data.get("acceptance_headers") or ["项目", "条数"]
    if len(headers) < 2:
        headers = ["项目", "条数"]
    rows_data = data.get("acceptance_rows", [])
    table = doc.add_table(rows=1 + len(rows_data), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"

    hdr_row = table.rows[0]
    for ci in range(2):
        cell = hdr_row.cells[ci]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        add_run_with_font(p, str(headers[ci]), bold=True, size=12)

    for ri, row_vals in enumerate(rows_data):
        tr = table.rows[ri + 1]
        for ci in range(2):
            cell = tr.cells[ci]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
            val = row_vals[ci] if ci < len(row_vals) else ""
            add_run_with_font(p, str(val), size=12)

    set_table_borders(table)

    doc.add_paragraph()
    doc.add_paragraph()

    owner_para = doc.add_paragraph()
    owner_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    owner_para.paragraph_format.space_after = Pt(4)
    add_run_with_font(owner_para, "项目负责人：_________", size=12)

    date_para = doc.add_paragraph()
    date_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_run_with_font(date_para, "  年  月   日", size=12)

    doc.save(save_path)
