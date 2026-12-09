# -*- coding: utf-8 -*-
"""
通用《逐句圖文學習單》Word (.docx) 生成與驗證工具
讀取 worksheet_data.json 與獨立單圖，產出 A4 逐句圖文學習單。
"""
import argparse
import json
import os
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

DEFAULT_FONT_NAME = "DFKai-SB"  # 標楷體


def set_run_font(run, size_pt, bold=False, color_hex=None, font_name=DEFAULT_FONT_NAME):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_hex:
        run.font.color.rgb = RGBColor.from_string(color_hex.lstrip("#"))
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = tcMar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tcMar.append(node)
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")


def set_cell_shading(cell, fill_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex.lstrip("#")}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_table_borders(table, color_hex="CBD5D0", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def add_styled_paragraph(
    container,
    text="",
    size_pt=12,
    bold=False,
    color_hex="222222",
    align=WD_ALIGN_PARAGRAPH.LEFT,
    space_before=0,
    space_after=4,
    line_spacing=1.25,
    font_name=DEFAULT_FONT_NAME,
):
    p = container.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if text:
        r = p.add_run(text)
        set_run_font(r, size_pt, bold=bold, color_hex=color_hex, font_name=font_name)
    return p


def render_comparison_table(doc, headers, col_widths_cm, rows, cell_pad_v=100, font_name=DEFAULT_FONT_NAME):
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl, color_hex="94A3B8", sz="6")

    prevent_row_split(tbl.rows[0])
    for c_idx, h_text in enumerate(headers):
        cell = tbl.rows[0].cells[c_idx]
        cell.width = Cm(col_widths_cm[c_idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, "2D5A4C")
        set_cell_margins(cell, top=90, bottom=90, left=100, right=100)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_text)
        set_run_font(r, 12, bold=True, color_hex="FFFFFF", font_name=font_name)

    for r_idx, r_vals in enumerate(rows, start=1):
        prevent_row_split(tbl.rows[r_idx])
        for c_idx, val in enumerate(r_vals):
            cell = tbl.rows[r_idx].cells[c_idx]
            cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=cell_pad_v, bottom=cell_pad_v, left=100, right=100)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx == 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            set_run_font(r, 11.5, bold=(c_idx == 0), color_hex="1F473C" if c_idx == 0 else "222222", font_name=font_name)


def build_doc(data, img_dir, out_docx, font_name=DEFAULT_FONT_NAME):
    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(1.4)
    section.bottom_margin = Cm(1.4)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)

    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(12)
    rPr = normal.element.get_or_add_rPr()
    rFonts = OxmlElement("w:rFonts")
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        rFonts.set(qn(f"w:{attr}"), font_name)
    rPr.insert(0, rFonts)

    title = data["title"]
    author = data.get("author", "")
    task_prompt = data.get("task_prompt", "看左邊的圖、讀右邊的課文，對照白話和關鍵詞，把每一句讀懂！")
    sentences = data["sentences"]

    # Footer
    footer_p = section.footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer_p.add_run(title)
    set_run_font(fr, 10, bold=False, color_hex="6B7280", font_name=font_name)

    # Header Block
    add_styled_paragraph(
        doc,
        title,
        size_pt=20,
        bold=True,
        color_hex="2D5A4C",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=0,
        space_after=4,
        font_name=font_name,
    )
    author_prefix = f"作者：{author}　｜　" if author else ""
    add_styled_paragraph(
        doc,
        f"{author_prefix}班級：________　姓名：__________　座號：____",
        size_pt=12,
        bold=False,
        color_hex="333333",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=0,
        space_after=6,
        font_name=font_name,
    )

    # Task Prompt Box
    task_tbl = doc.add_table(rows=1, cols=1)
    task_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    task_tbl.autofit = False
    set_table_borders(task_tbl, color_hex="B8D0C6", sz="6")
    t_cell = task_tbl.cell(0, 0)
    t_cell.width = Cm(18.0)
    set_cell_shading(t_cell, "EEF5F2")
    set_cell_margins(t_cell, top=90, bottom=90, left=160, right=160)
    tp = t_cell.paragraphs[0]
    tp.paragraph_format.space_before = Pt(0)
    tp.paragraph_format.space_after = Pt(0)
    tr1 = tp.add_run("學習任務：")
    set_run_font(tr1, 11.5, bold=True, color_hex="2D5A4C", font_name=font_name)
    tr2 = tp.add_run(task_prompt)
    set_run_font(tr2, 11.5, bold=False, color_hex="222222", font_name=font_name)

    add_styled_paragraph(doc, "", size_pt=6, space_before=0, space_after=4, font_name=font_name)

    # Sentence Table
    main_tbl = doc.add_table(rows=len(sentences), cols=2)
    main_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    main_tbl.autofit = False
    set_table_borders(main_tbl, color_hex="CBD5D0", sz="4")

    for idx, item in enumerate(sentences):
        num = item.get("num", idx + 1)
        img_name = item.get("image", f"{num:02d}.png")
        img_path = img_name if os.path.isabs(img_name) else os.path.join(img_dir, img_name)
        if not os.path.exists(img_path):
            raise FileNotFoundError(f"找不到第 {num} 句圖片：{img_path}")

        row = main_tbl.rows[idx]
        prevent_row_split(row)

        left_cell, right_cell = row.cells[0], row.cells[1]
        left_cell.width = Cm(6.8)
        right_cell.width = Cm(11.2)
        left_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        right_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(left_cell, top=100, bottom=100, left=100, right=100)
        set_cell_margins(right_cell, top=100, bottom=100, left=140, right=140)

        if idx % 2 == 1:
            set_cell_shading(right_cell, "FAFBF9")

        lp = left_cell.paragraphs[0]
        lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        lp.paragraph_format.space_before = Pt(0)
        lp.paragraph_format.space_after = Pt(0)
        lp.add_run().add_picture(img_path, width=Cm(6.2))

        rp1 = right_cell.paragraphs[0]
        rp1.paragraph_format.space_before = Pt(0)
        rp1.paragraph_format.space_after = Pt(5)
        rp1.paragraph_format.line_spacing = 1.25
        set_run_font(rp1.add_run(f"【第 {num} 句】\n"), 12, bold=True, color_hex="9A4B3B", font_name=font_name)
        set_run_font(rp1.add_run(item["original"]), 15.5, bold=True, color_hex="1F473C", font_name=font_name)

        if item.get("vernacular"):
            rp2 = right_cell.add_paragraph()
            rp2.paragraph_format.space_before = Pt(0)
            rp2.paragraph_format.space_after = Pt(4)
            rp2.paragraph_format.line_spacing = 1.25
            set_run_font(rp2.add_run("白話："), 12, bold=True, color_hex="444444", font_name=font_name)
            set_run_font(rp2.add_run(item["vernacular"]), 12.5, bold=False, color_hex="222222", font_name=font_name)

        if item.get("keywords"):
            rp3 = right_cell.add_paragraph()
            rp3.paragraph_format.space_before = Pt(0)
            rp3.paragraph_format.space_after = Pt(0)
            rp3.paragraph_format.line_spacing = 1.2
            set_run_font(rp3.add_run("關鍵詞："), 11.5, bold=True, color_hex="3B5B6B", font_name=font_name)
            set_run_font(rp3.add_run(item["keywords"]), 11.5, bold=False, color_hex="4A5568", font_name=font_name)

    # Challenge & Teacher Key Pages (optional)
    challenge = data.get("challenge")
    if challenge:
        doc.add_page_break()
        add_styled_paragraph(
            doc,
            challenge.get("title", "課文小挑戰"),
            size_pt=16,
            bold=True,
            color_hex="2D5A4C",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            space_before=0,
            space_after=10,
            font_name=font_name,
        )

        cmp_data = challenge.get("comparison")
        if cmp_data:
            add_styled_paragraph(
                doc,
                cmp_data.get("heading", "第一關：重點比一比"),
                size_pt=13.5,
                bold=True,
                color_hex="9A4B3B",
                space_before=4,
                space_after=6,
                font_name=font_name,
            )
            render_comparison_table(
                doc,
                cmp_data["headers"],
                cmp_data["col_widths_cm"],
                cmp_data["rows"],
                cell_pad_v=110,
                font_name=font_name,
            )

        mc_data = challenge.get("multiple_choice")
        if mc_data:
            add_styled_paragraph(
                doc,
                mc_data.get("heading", "選擇題（請圈出正確答案）"),
                size_pt=13.5,
                bold=True,
                color_hex="9A4B3B",
                space_before=14,
                space_after=6,
                font_name=font_name,
            )
            for q in mc_data["questions"]:
                add_styled_paragraph(doc, q["question"], size_pt=12, bold=True, color_hex="222222", space_before=4, space_after=2, font_name=font_name)
                add_styled_paragraph(doc, f"　　{q['options']}", size_pt=11.5, bold=False, color_hex="333333", space_before=0, space_after=6, font_name=font_name)

        oq_data = challenge.get("open_question")
        if oq_data:
            add_styled_paragraph(
                doc,
                oq_data.get("heading", "想想看、寫一句"),
                size_pt=13.5,
                bold=True,
                color_hex="9A4B3B",
                space_before=12,
                space_after=6,
                font_name=font_name,
            )
            add_styled_paragraph(doc, oq_data["prompt"], size_pt=12, bold=True, color_hex="222222", space_before=2, space_after=10, font_name=font_name)
            lines = oq_data.get("lines", 2)
            for li in range(lines):
                prefix = "我的想法：" if li == 0 else "　　　　　"
                add_styled_paragraph(
                    doc,
                    f"{prefix}______________________________________________________________________",
                    size_pt=12,
                    bold=False,
                    color_hex="444444",
                    space_before=4 if li == 0 else 2,
                    space_after=12 if li == 0 else 6,
                    font_name=font_name,
                )

        # Teacher Answer Page
        has_answers = (
            (cmp_data and cmp_data.get("answer_rows"))
            or (mc_data and any(q.get("answer") for q in mc_data["questions"]))
            or (oq_data and oq_data.get("answer_note"))
        )
        if has_answers:
            doc.add_page_break()
            add_styled_paragraph(
                doc,
                "教師參考解答（列印給學生時可略過本頁）",
                size_pt=16,
                bold=True,
                color_hex="2D5A4C",
                align=WD_ALIGN_PARAGRAPH.CENTER,
                space_before=0,
                space_after=10,
                font_name=font_name,
            )
            if cmp_data and cmp_data.get("answer_rows"):
                add_styled_paragraph(
                    doc,
                    f"{cmp_data.get('heading', '比較表').split('（')[0]}（參考解答）",
                    size_pt=13.5,
                    bold=True,
                    color_hex="9A4B3B",
                    space_before=4,
                    space_after=6,
                    font_name=font_name,
                )
                render_comparison_table(
                    doc,
                    cmp_data["headers"],
                    cmp_data["col_widths_cm"],
                    cmp_data["answer_rows"],
                    cell_pad_v=90,
                    font_name=font_name,
                )
            if mc_data and any(q.get("answer") for q in mc_data["questions"]):
                add_styled_paragraph(
                    doc,
                    "選擇題解答",
                    size_pt=13.5,
                    bold=True,
                    color_hex="9A4B3B",
                    space_before=14,
                    space_after=6,
                    font_name=font_name,
                )
                ans_lines = "\n".join(q["answer"] for q in mc_data["questions"] if q.get("answer"))
                add_styled_paragraph(
                    doc, ans_lines, size_pt=12, bold=False, color_hex="222222", space_before=2, space_after=10, line_spacing=1.4, font_name=font_name
                )
            if oq_data and oq_data.get("answer_note"):
                add_styled_paragraph(doc, oq_data["answer_note"], size_pt=12, bold=False, color_hex="444444", space_before=4, space_after=4, font_name=font_name)

    os.makedirs(os.path.dirname(os.path.abspath(out_docx)), exist_ok=True)
    doc.save(out_docx)
    print(f"Saved: {out_docx}")


def verify_doc(data, out_docx):
    doc = Document(out_docx)
    expected_count = len(data["sentences"])
    actual_count = len(doc.inline_shapes)
    assert actual_count == expected_count, f"內嵌圖片數量不符：預期 {expected_count}，實際 {actual_count}"

    chunks = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                chunks.append(cell.text)
    joined = "\n".join(chunks)

    for idx, item in enumerate(data["sentences"], start=1):
        orig = item["original"]
        assert orig in joined, f"第 {idx} 句原文遺失：{orig}"

    print(f"VERIFICATION PASSED: inline_shapes={actual_count}, sentences={expected_count}/{expected_count}, bytes={os.path.getsize(out_docx)}")


def main():
    parser = argparse.ArgumentParser(description="產出逐句圖文 Word 學習單 (.docx)")
    parser.add_argument("--data", required=True, help="worksheet_data.json 路徑")
    parser.add_argument("--img-dir", required=True, help="圖片資料夾路徑")
    parser.add_argument("--out", required=True, help="輸出 .docx 檔案路徑")
    parser.add_argument("--font", default=DEFAULT_FONT_NAME, help="Word 字型名稱（預設 DFKai-SB 標楷體）")
    parser.add_argument("--verify", action="store_true", help="產出後自動驗證圖片數與原文完整性")
    args = parser.parse_args()

    with open(args.data, "r", encoding="utf-8") as f:
        data = json.load(f)

    build_doc(data, args.img_dir, args.out, font_name=args.font)
    if args.verify:
        verify_doc(data, args.out)


if __name__ == "__main__":
    main()
