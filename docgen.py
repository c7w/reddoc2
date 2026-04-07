"""
Document generator for RedDoc2 — 《学习参考资料》.

Opens the reference .docx template, preserves all formatting, and replaces
variable content: cover info, TOC, articles grouped by category with section
breaks, footnotes, and last-page metadata.

Template structure (from 送审稿, to be adapted):
  Para  0: "学习参考资料·第一议题"     (Heading 2)   → REPLACE title
  Para  1: period text                 (Normal)      → REPLACE period
  Para  2: (empty)                     (Normal)      → keep
  Para  3: "党委宣传部 编 ... 日期"    (Normal)      → REPLACE
  Para  4: "———————..."                (toc 1)       → keep
  Para  5: (empty)                     (toc 1)       → keep
  Para  6: "目  录"                    (toc 1)       → keep
  Para  7-12: TOC entries              (toc 1)       → REPLACE
  Para 13: (empty) [SECTION BREAK]     (toc 1)       → keep
  Para 14+: Articles                                 → REPLACE
  Last section: trailing + last page table           → update table
"""
import copy
import re
from datetime import date
from pathlib import Path

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import lxml.etree as etree

from collection import Collection, CategoryGroup
from scrapers.base import Article

TEMPLATE_PATH = Path(__file__).parent / "template.docx"

TOC_TAB_POS = 7483

FONT_TOC_EA = "宋体"
FONT_TOC_LATIN = "Times New Roman Regular"
FONT_ARTICLE_TITLE = "黑体"
FONT_BODY_EA = "宋体"
FONT_BODY_LATIN = "Times New Roman"
SIZE_ARTICLE_TITLE = Pt(15)
BODY_FIRST_INDENT = Cm(0.85)

TITLE_MAX_DISPLAY_WIDTH = 25
_TITLE_BREAK_CHARS = set("，、；：。！？——…—")


# ─── Text utilities ──────────────────────────────────

def _char_display_width(ch: str) -> float:
    if "\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" or "\uff00" <= ch <= "\uffef":
        return 1.0
    return 0.5


def _display_width(text: str) -> float:
    return sum(_char_display_width(c) for c in text)


def smart_split_title(title: str, max_width: float = TITLE_MAX_DISPLAY_WIDTH) -> list[str]:
    if _display_width(title) <= max_width:
        return [title]
    best_pos = None
    best_distance = float("inf")
    half = max_width / 2
    running_w = 0.0
    for i, ch in enumerate(title):
        running_w += _char_display_width(ch)
        if running_w > max_width:
            break
        if ch in _TITLE_BREAK_CHARS or ch == " ":
            dist = abs(running_w - half)
            if dist < best_distance:
                best_distance = dist
                best_pos = i + 1
    if best_pos is None:
        mid_w = 0.0
        for i, ch in enumerate(title):
            mid_w += _char_display_width(ch)
            if mid_w >= half:
                best_pos = i + 1
                break
    first = title[:best_pos].rstrip()
    rest = title[best_pos:].lstrip()
    if not rest:
        return [first]
    return [first] + smart_split_title(rest, max_width)


# ─── Run / font helpers ─────────────────────────────

def set_run_font(run, ea_font=None, latin_font=None, size=None, bold=None):
    if size:
        run.font.size = size
    if bold is not None:
        run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    if ea_font or latin_font:
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
            rpr.insert(0, rfonts)
        if ea_font:
            rfonts.set(qn("w:eastAsia"), ea_font)
        if latin_font:
            rfonts.set(qn("w:ascii"), latin_font)
            rfonts.set(qn("w:hAnsi"), latin_font)


# ─── XML-level paragraph operations ─────────────────

def _remove_paragraph(paragraph):
    p = paragraph._element
    p.getparent().remove(p)


def _insert_paragraph_after(doc, ref_paragraph, style_name=None):
    from docx.text.paragraph import Paragraph
    new_p = parse_xml(f'<w:p {nsdecls("w")}/>')
    ref_paragraph._element.addnext(new_p)
    new_para = Paragraph(new_p, doc)
    if style_name:
        try:
            new_para.style = doc.styles[style_name]
        except KeyError:
            pass
    return new_para


def _clear_paragraph_content(paragraph):
    p = paragraph._element
    for child in list(p):
        if child.tag != qn("w:pPr"):
            p.remove(child)


# ─── Footnote handling ───────────────────────────────

def _get_footnotes_part(doc):
    for rel in doc.part.rels.values():
        if "footnote" in rel.reltype.lower():
            return rel.target_part
    return None


def _add_footnote_to_paragraph(paragraph, footnote_text, doc):
    """Add a footnote to the end of a paragraph (template style IDs "14" / "7")."""
    if not footnote_text:
        return

    footnotes_part = _get_footnotes_part(doc)
    if footnotes_part is None:
        print("  [WARN] No footnotes part in template")
        return

    footnotes_xml = etree.fromstring(footnotes_part.blob)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

    existing_ids = []
    for fn in footnotes_xml.findall(".//w:footnote", ns):
        fn_id = fn.get(qn("w:id"))
        if fn_id is not None:
            existing_ids.append(int(fn_id))
    next_id = max(existing_ids, default=-1) + 1

    footnote_el = etree.SubElement(footnotes_xml, qn("w:footnote"))
    footnote_el.set(qn("w:id"), str(next_id))

    fn_para = etree.SubElement(footnote_el, qn("w:p"))
    fn_ppr = etree.SubElement(fn_para, qn("w:pPr"))
    fn_pstyle = etree.SubElement(fn_ppr, qn("w:pStyle"))
    fn_pstyle.set(qn("w:val"), "7")
    fn_spacing = etree.SubElement(fn_ppr, qn("w:spacing"))
    fn_spacing.set(qn("w:line"), "240")
    fn_spacing.set(qn("w:lineRule"), "auto")

    fn_ref_run = etree.SubElement(fn_para, qn("w:r"))
    fn_ref_rpr = etree.SubElement(fn_ref_run, qn("w:rPr"))
    fn_ref_style = etree.SubElement(fn_ref_rpr, qn("w:rStyle"))
    fn_ref_style.set(qn("w:val"), "14")
    fn_vert = etree.SubElement(fn_ref_rpr, qn("w:vertAlign"))
    fn_vert.set(qn("w:val"), "baseline")
    etree.SubElement(fn_ref_run, qn("w:footnoteRef"))

    space_run = etree.SubElement(fn_para, qn("w:r"))
    space_t = etree.SubElement(space_run, qn("w:t"))
    space_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    space_t.text = " "

    text_run = etree.SubElement(fn_para, qn("w:r"))
    text_t = etree.SubElement(text_run, qn("w:t"))
    text_t.text = footnote_text

    footnotes_part._blob = etree.tostring(
        footnotes_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    run_el = etree.SubElement(paragraph._element, qn("w:r"))
    run_rpr = etree.SubElement(run_el, qn("w:rPr"))
    run_rstyle = etree.SubElement(run_rpr, qn("w:rStyle"))
    run_rstyle.set(qn("w:val"), "14")
    run_rfonts = etree.SubElement(run_rpr, qn("w:rFonts"))
    run_rfonts.set(qn("w:hint"), "eastAsia")
    run_lang = etree.SubElement(run_rpr, qn("w:lang"))
    run_lang.set(qn("w:val"), "en-US")
    run_lang.set(qn("w:eastAsia"), "zh-CN")
    fn_ref = etree.SubElement(run_el, qn("w:footnoteReference"))
    fn_ref.set(qn("w:id"), str(next_id))


def _clear_old_footnotes(doc):
    footnotes_part = _get_footnotes_part(doc)
    if not footnotes_part:
        return
    footnotes_xml = etree.fromstring(footnotes_part.blob)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    for fn in list(footnotes_xml.findall(".//w:footnote", ns)):
        fn_type = fn.get(qn("w:type"))
        if fn_type in ("separator", "continuationSeparator"):
            continue
        footnotes_xml.remove(fn)
    footnotes_part._blob = etree.tostring(
        footnotes_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )


# ─── Last page table ────────────────────────────────

def _update_last_page_table(doc, collection: Collection):
    if not doc.tables:
        print("  [WARN] No tables found in document")
        return
    table = doc.tables[-1]
    cell_map = {
        (0, 0): ("审核：", collection.reviewer),
        (0, 1): ("责任编辑：", collection.editors),
        (1, 0): ("网址：", collection.website),
        (1, 1): ("联系电话：", collection.phone),
    }
    for (row_idx, col_idx), (label, value) in cell_map.items():
        if row_idx >= len(table.rows) or col_idx >= len(table.columns):
            continue
        cell = table.cell(row_idx, col_idx)
        for para in cell.paragraphs:
            for run in para.runs:
                run.text = ""
            if para.runs:
                para.runs[0].text = label + value
            else:
                _clear_paragraph_content(para)
                para.add_run(label + value)


# ─── TOC helpers ─────────────────────────────────────

def _make_toc_rpr_xml():
    rpr = etree.Element(qn("w:rPr"))
    rfonts = etree.SubElement(rpr, qn("w:rFonts"))
    rfonts.set(qn("w:hint"), "default")
    rfonts.set(qn("w:ascii"), FONT_TOC_LATIN)
    rfonts.set(qn("w:hAnsi"), FONT_TOC_LATIN)
    rfonts.set(qn("w:eastAsia"), FONT_TOC_EA)
    rfonts.set(qn("w:cs"), FONT_TOC_LATIN)
    b = etree.SubElement(rpr, qn("w:b"))
    b.set(qn("w:val"), "0")
    bcs = etree.SubElement(rpr, qn("w:bCs"))
    bcs.set(qn("w:val"), "0")
    return rpr


def _make_toc_category_rpr_xml():
    """Run properties for category header lines in the TOC — bold."""
    rpr = etree.Element(qn("w:rPr"))
    rfonts = etree.SubElement(rpr, qn("w:rFonts"))
    rfonts.set(qn("w:hint"), "default")
    rfonts.set(qn("w:ascii"), FONT_TOC_LATIN)
    rfonts.set(qn("w:hAnsi"), FONT_TOC_LATIN)
    rfonts.set(qn("w:eastAsia"), FONT_TOC_EA)
    rfonts.set(qn("w:cs"), FONT_TOC_LATIN)
    return rpr


# ─── Section break / header helpers ──────────────────

def _add_section_break_after(doc, ref_paragraph, header_text: str = ""):
    """
    Insert a section break (next page) after ref_paragraph.
    If header_text is given, set the new section's header to that text.
    Returns the paragraph that contains the section break.
    """
    break_para = _insert_paragraph_after(doc, ref_paragraph)
    p_el = break_para._element
    ppr = p_el.get_or_add_pPr()

    sect_pr = etree.SubElement(ppr, qn("w:sectPr"))

    # Page size B5 and margins (matching template)
    pg_sz = etree.SubElement(sect_pr, qn("w:pgSz"))
    pg_sz.set(qn("w:w"), "10319")  # B5 width in twips
    pg_sz.set(qn("w:h"), "14571")  # B5 height in twips
    pg_mar = etree.SubElement(sect_pr, qn("w:pgMar"))
    pg_mar.set(qn("w:top"), "1440")
    pg_mar.set(qn("w:right"), "1417")
    pg_mar.set(qn("w:bottom"), "1440")
    pg_mar.set(qn("w:left"), "1417")
    pg_mar.set(qn("w:header"), "851")
    pg_mar.set(qn("w:footer"), "992")
    pg_mar.set(qn("w:gutter"), "0")

    # Header reference — we'll set the header text via the document's sections later
    if header_text:
        hdr_ref = etree.SubElement(sect_pr, qn("w:headerReference"))
        hdr_ref.set(qn("w:type"), "default")

    return break_para


# ─── Main generation ─────────────────────────────────

def generate_document(collection: Collection, output_path: str):
    """Generate the full Word document from a Collection."""
    template_path = str(TEMPLATE_PATH)
    print(f"Using template: {template_path}")
    doc = Document(template_path)

    # 1. Update cover
    _update_cover(doc, collection)

    # 2. Replace TOC
    _replace_toc_entries(doc, collection)

    # 3. Clear old footnotes
    _clear_old_footnotes(doc)

    # 4. Replace article content (with category sections)
    _replace_articles(doc, collection)

    # 5. Update last page table
    _update_last_page_table(doc, collection)

    # Save
    doc.save(output_path)
    print(f"\nDocument saved to: {output_path}")


def _replace_para_text_preserving_format(paragraph, new_text: str):
    """Replace all text in a paragraph while keeping the first run's formatting."""
    runs = paragraph.runs
    if not runs:
        paragraph.add_run(new_text)
        return
    # Copy rPr from the first non-empty run (or first run)
    ref_run = runs[0]
    for r in runs:
        if r.text.strip():
            ref_run = r
            break
    ref_rpr = copy.deepcopy(ref_run._element.find(qn("w:rPr")))

    _clear_paragraph_content(paragraph)
    new_run = paragraph.add_run(new_text)
    if ref_rpr is not None:
        new_run._element.insert(0, ref_rpr)


def _update_cover(doc, collection: Collection):
    """
    Update the cover page, preserving template run formatting (fonts/sizes).
    Template structure:
      Para 0: "学习参考资料·第一议题"  Heading 2, 华文中宋 26pt, CENTER
      Para 1: "（2026年第4期 总第109期）"  Normal, bold, CENTER
      Para 2: (empty tab)
      Para 3: "党委宣传部 编 ... 日期"  Normal, 14pt bold
      Para 4: "———..." divider  toc 1
    """
    # Para 0: main title — preserve 华文中宋 26pt from template
    _replace_para_text_preserving_format(doc.paragraphs[0], "学习参考资料")

    # Para 1: period — preserve bold + CENTER from template
    period_text = collection.period_display
    if not period_text:
        period_text = f"{collection.year}年"
    _replace_para_text_preserving_format(doc.paragraphs[1], period_text)

    # Para 3: editor + date — preserve 14pt bold from template
    date_str = (
        f"{collection.pub_date.year} 年 "
        f"{collection.pub_date.month}月{collection.pub_date.day}日"
    )
    editor_date_text = f"党委宣传部  编印                       {date_str}"
    _replace_para_text_preserving_format(doc.paragraphs[3], editor_date_text)

    # Insert thematic title + abstract AFTER the divider line (para 4)
    # Template: [0]title [1]period [2]empty [3]editor [4]divider [5]empty [6]"目 录"
    if collection.title or collection.abstract:
        divider_para = doc.paragraphs[4]  # the ——— divider line
        insert_after = divider_para

        if collection.title:
            # Empty line before title
            spacer = _insert_paragraph_after(doc, insert_after)
            insert_after = spacer

            title_para = _insert_paragraph_after(doc, insert_after)
            title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_t = title_para.add_run(collection.title)
            set_run_font(run_t, ea_font="黑体", size=Pt(15), bold=True)
            rpr = run_t._element.get_or_add_rPr()
            u_el = etree.SubElement(rpr, qn("w:u"))
            u_el.set(qn("w:val"), "single")
            insert_after = title_para

        if collection.abstract:
            # Empty line before abstract body
            spacer = _insert_paragraph_after(doc, insert_after)
            insert_after = spacer

            for para_text in collection.abstract.split("\n"):
                para_text = para_text.strip()
                if not para_text:
                    continue
                abs_para = _insert_paragraph_after(doc, insert_after, "Normal")
                abs_para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                abs_para.paragraph_format.first_line_indent = BODY_FIRST_INDENT
                run_abs = abs_para.add_run(para_text)
                set_run_font(run_abs, ea_font=FONT_BODY_EA, latin_font=FONT_BODY_LATIN)
                insert_after = abs_para


def _replace_toc_entries(doc, collection: Collection):
    """
    Remove old TOC entries and insert new ones grouped by category.
    """
    toc_heading_idx = None
    for i, p in enumerate(doc.paragraphs):
        text = p.text.strip().replace(" ", "").replace("\u3000", "")
        if text == "目录":
            toc_heading_idx = i
            break

    if toc_heading_idx is None:
        toc_heading_idx = 6

    ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    paras_to_remove = []
    for i in range(toc_heading_idx + 1, len(doc.paragraphs)):
        p = doc.paragraphs[i]
        has_sectpr = p._element.find(f'.//{{{ns_w}}}sectPr') is not None
        if has_sectpr:
            break
        paras_to_remove.append(p)

    for p in paras_to_remove:
        _remove_paragraph(p)

    toc_heading = doc.paragraphs[toc_heading_idx]
    last_inserted = toc_heading

    global_art_idx = 0
    for cat_idx, cat_group in enumerate(collection.categories):
        # Category header line — bold, no dot leader, no page number
        cat_para = _insert_paragraph_after(doc, last_inserted, "toc 1")
        run_cat = cat_para.add_run(cat_group.name)
        set_run_font(
            run_cat,
            ea_font=FONT_TOC_EA,
            latin_font=FONT_TOC_LATIN,
            bold=True,
        )
        last_inserted = cat_para

        # Article entries under this category
        for art in cat_group.articles:
            title_text = art.title
            bookmark_name = f"_Toc_Art_{global_art_idx}"

            new_para = _insert_paragraph_after(doc, last_inserted, "toc 1")
            p_el = new_para._element

            ppr = p_el.get_or_add_pPr()
            tabs = parse_xml(
                f'<w:tabs {nsdecls("w")}>'
                f'<w:tab w:val="right" w:leader="dot" w:pos="{TOC_TAB_POS}"/>'
                f'<w:tab w:val="clear" w:pos="7587"/>'
                f'</w:tabs>'
            )
            ppr.append(tabs)
            ppr_rpr = copy.deepcopy(_make_toc_rpr_xml())
            ppr.append(ppr_rpr)

            # Indent article titles under category
            ind = etree.SubElement(ppr, qn("w:ind"))
            ind.set(qn("w:left"), "420")

            # HYPERLINK field begin
            r_begin = etree.SubElement(p_el, qn("w:r"))
            rpr1 = copy.deepcopy(_make_toc_rpr_xml())
            r_begin.append(rpr1)
            fld_begin = etree.SubElement(r_begin, qn("w:fldChar"))
            fld_begin.set(qn("w:fldCharType"), "begin")

            r_instr = etree.SubElement(p_el, qn("w:r"))
            rpr2 = copy.deepcopy(_make_toc_rpr_xml())
            r_instr.append(rpr2)
            instr_text = etree.SubElement(r_instr, qn("w:instrText"))
            instr_text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            instr_text.text = f' HYPERLINK \\l {bookmark_name} '

            r_sep = etree.SubElement(p_el, qn("w:r"))
            rpr3 = copy.deepcopy(_make_toc_rpr_xml())
            r_sep.append(rpr3)
            fld_sep = etree.SubElement(r_sep, qn("w:fldChar"))
            fld_sep.set(qn("w:fldCharType"), "separate")

            # Title text
            r_title = etree.SubElement(p_el, qn("w:r"))
            rpr_t = copy.deepcopy(_make_toc_rpr_xml())
            r_title.append(rpr_t)
            t_el = etree.SubElement(r_title, qn("w:t"))
            t_el.text = title_text

            # Tab
            r_tab = etree.SubElement(p_el, qn("w:r"))
            rpr_tab = copy.deepcopy(_make_toc_rpr_xml())
            r_tab.append(rpr_tab)
            etree.SubElement(r_tab, qn("w:tab"))

            # PAGEREF field
            r_pr_begin = etree.SubElement(p_el, qn("w:r"))
            rpr_prb = copy.deepcopy(_make_toc_rpr_xml())
            r_pr_begin.append(rpr_prb)
            fld_pr_begin = etree.SubElement(r_pr_begin, qn("w:fldChar"))
            fld_pr_begin.set(qn("w:fldCharType"), "begin")

            r_pr_instr = etree.SubElement(p_el, qn("w:r"))
            rpr_pri = copy.deepcopy(_make_toc_rpr_xml())
            r_pr_instr.append(rpr_pri)
            pr_instr = etree.SubElement(r_pr_instr, qn("w:instrText"))
            pr_instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            pr_instr.text = f' PAGEREF {bookmark_name} \\h '

            r_pr_sep = etree.SubElement(p_el, qn("w:r"))
            rpr_prs = copy.deepcopy(_make_toc_rpr_xml())
            r_pr_sep.append(rpr_prs)
            fld_pr_sep = etree.SubElement(r_pr_sep, qn("w:fldChar"))
            fld_pr_sep.set(qn("w:fldCharType"), "separate")

            r_pg = etree.SubElement(p_el, qn("w:r"))
            rpr_pg = copy.deepcopy(_make_toc_rpr_xml())
            r_pg.append(rpr_pg)
            pg_t = etree.SubElement(r_pg, qn("w:t"))
            pg_t.text = "1"

            r_pr_end = etree.SubElement(p_el, qn("w:r"))
            rpr_pre = copy.deepcopy(_make_toc_rpr_xml())
            r_pr_end.append(rpr_pre)
            fld_pr_end = etree.SubElement(r_pr_end, qn("w:fldChar"))
            fld_pr_end.set(qn("w:fldCharType"), "end")

            # HYPERLINK end
            r_hyp_end = etree.SubElement(p_el, qn("w:r"))
            rpr_he = copy.deepcopy(_make_toc_rpr_xml())
            r_hyp_end.append(rpr_he)
            fld_hyp_end = etree.SubElement(r_hyp_end, qn("w:fldChar"))
            fld_hyp_end.set(qn("w:fldCharType"), "end")

            last_inserted = new_para
            global_art_idx += 1


def _replace_articles(doc, collection: Collection):
    """
    Remove old article content and insert new articles grouped by category.
    Each category group is separated by a section break and gets a page header.
    """
    ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    first_sect_break_idx = None
    for i, p in enumerate(doc.paragraphs):
        has_sectpr = p._element.find(f'.//{{{ns_w}}}sectPr') is not None
        if has_sectpr:
            first_sect_break_idx = i
            break

    if first_sect_break_idx is None:
        print("[ERROR] Could not find first section break")
        return

    second_sect_break_idx = None
    for i, p in enumerate(doc.paragraphs):
        if i <= first_sect_break_idx:
            continue
        has_sectpr = p._element.find(f'.//{{{ns_w}}}sectPr') is not None
        if has_sectpr:
            second_sect_break_idx = i
            break

    paras_to_remove = []
    start_rm = first_sect_break_idx + 1
    end_rm = second_sect_break_idx if second_sect_break_idx else len(doc.paragraphs)
    for i in range(start_rm, end_rm):
        paras_to_remove.append(doc.paragraphs[i])
    for p in paras_to_remove:
        _remove_paragraph(p)

    sect_break_para = doc.paragraphs[first_sect_break_idx]
    last_inserted = sect_break_para

    # Spacer
    spacer = _insert_paragraph_after(doc, last_inserted)
    last_inserted = spacer

    bookmark_id_counter = 100
    global_art_idx = 0

    for cat_idx, cat_group in enumerate(collection.categories):
        # Category header paragraph (page header text)
        if cat_idx > 0:
            # Section break before new category (except the first)
            break_para = _insert_paragraph_after(doc, last_inserted)
            run = break_para.add_run()
            run.add_break(WD_BREAK.PAGE)
            last_inserted = break_para

        # Add a category label paragraph at the start of each section
        cat_header = _insert_paragraph_after(doc, last_inserted, "Normal")
        cat_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_cat = cat_header.add_run(cat_group.name)
        set_run_font(run_cat, ea_font="黑体", size=Pt(15), bold=True)
        last_inserted = cat_header

        for art_idx_in_cat, art in enumerate(cat_group.articles):
            raw_title_lines = art.title_lines if art.title_lines else [art.title]
            title_lines: list[str] = []
            for tl in raw_title_lines:
                title_lines.extend(smart_split_title(tl))
            body_paragraphs = art.body_paragraphs
            bookmark_name = f"_Toc_Art_{global_art_idx}"

            # Page break before each article (except the first in this category)
            if art_idx_in_cat > 0:
                bp = _insert_paragraph_after(doc, last_inserted)
                run = bp.add_run()
                run.add_break(WD_BREAK.PAGE)
                last_inserted = bp

            # Article title
            title_para = _insert_paragraph_after(doc, last_inserted, "标题11")
            p_el = title_para._element

            bm_start = etree.SubElement(p_el, qn("w:bookmarkStart"))
            bm_start.set(qn("w:id"), str(bookmark_id_counter))
            bm_start.set(qn("w:name"), bookmark_name)

            for i, line in enumerate(title_lines):
                if i > 0:
                    run_br = title_para.add_run()
                    set_run_font(
                        run_br,
                        ea_font=FONT_ARTICLE_TITLE,
                        latin_font=FONT_ARTICLE_TITLE,
                        size=SIZE_ARTICLE_TITLE,
                    )
                    run_br.add_break()
                run = title_para.add_run(line)
                set_run_font(
                    run,
                    ea_font=FONT_ARTICLE_TITLE,
                    latin_font=FONT_ARTICLE_TITLE,
                    size=SIZE_ARTICLE_TITLE,
                )

            bm_end = etree.SubElement(p_el, qn("w:bookmarkEnd"))
            bm_end.set(qn("w:id"), str(bookmark_id_counter))
            bookmark_id_counter += 1

            # Footnote — combine primary + extra
            footnote_combined = art.footnote or ""
            if art.extra_footnote:
                if footnote_combined:
                    footnote_combined += f"  {art.extra_footnote}"
                else:
                    footnote_combined = art.extra_footnote

            if footnote_combined:
                _add_footnote_to_paragraph(title_para, footnote_combined, doc)

            last_inserted = title_para

            # Body paragraphs
            for para_data in body_paragraphs:
                is_centered = False
                if isinstance(para_data, list) and para_data:
                    is_centered = para_data[0].get("centered", False)

                body_para = _insert_paragraph_after(doc, last_inserted, "Normal")
                if is_centered:
                    body_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                else:
                    body_para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    body_para.paragraph_format.first_line_indent = BODY_FIRST_INDENT

                if isinstance(para_data, str):
                    run = body_para.add_run(para_data)
                    set_run_font(run, ea_font=FONT_BODY_EA, latin_font=FONT_BODY_LATIN)
                else:
                    for seg in para_data:
                        run = body_para.add_run(seg["text"])
                        set_run_font(
                            run,
                            ea_font=FONT_BODY_EA,
                            latin_font=FONT_BODY_LATIN,
                            bold=seg.get("bold", False) or None,
                        )

                last_inserted = body_para

            global_art_idx += 1
