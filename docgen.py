"""
Document generator for RedDoc2 — 《学习参考资料》.

Opens the reference .docx template, preserves all formatting, and replaces
variable content: cover info, TOC, articles grouped by category with section
breaks, footnotes, and last-page metadata.

Formatting is matched by extracting reference rPr/pPr XML fragments from
the template's own paragraphs and cloning them for new content.

Template structure:
  Para  0: "学习参考资料"             (Heading 2, 华文中宋 26pt, CENTER)
  Para  1: "（2026年第4期 总第109期）" (Normal, bold, CENTER)
  Para  2: (empty tab)               (Normal)
  Para  3: "党委宣传部 编 ... 日期"   (Normal, 14pt bold)
  Para  4: "———————..."              (toc 1, line-spacing 1.0)
  Para  5: (empty)                   (toc 1, CENTER)
  Para  6: "目  录"                  (toc 1, CENTER, 16pt, space-before/after)
  Para  7-12: TOC entries            (toc 1, with HYPERLINK/PAGEREF fields)
  Para 13: (empty) [SECTION BREAK]   (toc 1)
  Para 14: (empty)                   (Normal Web)
  Para 15: Article 1 title           (标题11, 黑体 15pt, CENTER)
  Para 16+: Article 1 body           (Normal, JUSTIFY, indent 2chars, 宋体)
  ...
  Last section: trailing + last page table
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


# ─── Template formatting references ─────────────────
# These are extracted from the template at generation time and cloned
# into every new paragraph/run to ensure exact formatting match.

class _TemplateRefs:
    """Holds deep-copied XML fragments from the template."""
    toc_entry_ppr: etree._Element = None     # pPr from a TOC entry (para 7)
    toc_entry_rpr: etree._Element = None     # rPr from a TOC entry run
    article_title_rpr: etree._Element = None  # rPr from an article title run (para 15 run[1])
    body_ppr: etree._Element = None           # pPr from a body paragraph (para 16)
    body_rpr: etree._Element = None           # rPr from a body paragraph run


def _extract_template_refs(doc) -> _TemplateRefs:
    """Extract reference formatting from the template before any modifications."""
    refs = _TemplateRefs()

    # TOC entry (para 7) — pPr with tabs, rPr
    p7 = doc.paragraphs[7]
    ppr7 = p7._element.find(qn("w:pPr"))
    if ppr7 is not None:
        refs.toc_entry_ppr = copy.deepcopy(ppr7)
    for run in p7.runs:
        rpr = run._element.find(qn("w:rPr"))
        if rpr is not None:
            refs.toc_entry_rpr = copy.deepcopy(rpr)
            break

    # Article title (para 15, run[1] which has the 黑体 font)
    p15 = doc.paragraphs[15]
    if len(p15.runs) > 1:
        rpr15 = p15.runs[1]._element.find(qn("w:rPr"))
        if rpr15 is not None:
            refs.article_title_rpr = copy.deepcopy(rpr15)

    # Body paragraph (para 16) — pPr with indent + justify
    p16 = doc.paragraphs[16]
    ppr16 = p16._element.find(qn("w:pPr"))
    if ppr16 is not None:
        refs.body_ppr = copy.deepcopy(ppr16)
    if p16.runs:
        rpr16 = p16.runs[0]._element.find(qn("w:rPr"))
        if rpr16 is not None:
            refs.body_rpr = copy.deepcopy(rpr16)

    return refs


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


def _replace_para_text_preserving_format(paragraph, new_text: str):
    """Replace all text in a paragraph while keeping the first run's formatting."""
    runs = paragraph.runs
    if not runs:
        paragraph.add_run(new_text)
        return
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


def _make_body_para(doc, refs: _TemplateRefs, ref_paragraph):
    """Create a new body paragraph with exact template pPr (indent + justify)."""
    para = _insert_paragraph_after(doc, ref_paragraph)
    if refs.body_ppr is not None:
        ppr_copy = copy.deepcopy(refs.body_ppr)
        # Remove any rPr inside pPr (that's paragraph-level default, we set it per-run)
        for child_rpr in ppr_copy.findall(qn("w:rPr")):
            ppr_copy.remove(child_rpr)
        para._element.insert(0, ppr_copy)
    return para


def _add_body_run(para, text: str, refs: _TemplateRefs, bold=None):
    """Add a run with exact template body rPr."""
    run = para.add_run(text)
    if refs.body_rpr is not None:
        rpr_copy = copy.deepcopy(refs.body_rpr)
        if bold:
            b_el = rpr_copy.find(qn("w:b"))
            if b_el is None:
                b_el = etree.SubElement(rpr_copy, qn("w:b"))
        run._element.insert(0, rpr_copy)
    return run


def _add_title_run(para, text: str, refs: _TemplateRefs):
    """Add a run with exact template article title rPr (黑体 15pt)."""
    run = para.add_run(text)
    if refs.article_title_rpr is not None:
        run._element.insert(0, copy.deepcopy(refs.article_title_rpr))
    return run


# ─── Footnote handling ───────────────────────────────

def _get_footnotes_part(doc):
    for rel in doc.part.rels.values():
        if "footnote" in rel.reltype.lower():
            return rel.target_part
    return None


def _add_footnote_to_paragraph(paragraph, footnote_text, doc):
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

def _make_toc_rpr(refs: _TemplateRefs) -> etree._Element:
    """Clone exact TOC entry rPr from template."""
    if refs.toc_entry_rpr is not None:
        return copy.deepcopy(refs.toc_entry_rpr)
    # Fallback
    rpr = etree.Element(qn("w:rPr"))
    rfonts = etree.SubElement(rpr, qn("w:rFonts"))
    rfonts.set(qn("w:hint"), "default")
    rfonts.set(qn("w:ascii"), "Times New Roman Regular")
    rfonts.set(qn("w:hAnsi"), "Times New Roman Regular")
    rfonts.set(qn("w:eastAsia"), "\u5b8b\u4f53")
    rfonts.set(qn("w:cs"), "Times New Roman Regular")
    b = etree.SubElement(rpr, qn("w:b"))
    b.set(qn("w:val"), "0")
    bcs = etree.SubElement(rpr, qn("w:bCs"))
    bcs.set(qn("w:val"), "0")
    return rpr


# ─── Section break / header helpers ──────────────────

def _add_section_break_after(doc, ref_paragraph, header_text: str = ""):
    break_para = _insert_paragraph_after(doc, ref_paragraph)
    p_el = break_para._element
    ppr = p_el.get_or_add_pPr()
    sect_pr = etree.SubElement(ppr, qn("w:sectPr"))

    pg_sz = etree.SubElement(sect_pr, qn("w:pgSz"))
    pg_sz.set(qn("w:w"), "10319")
    pg_sz.set(qn("w:h"), "14571")
    pg_mar = etree.SubElement(sect_pr, qn("w:pgMar"))
    pg_mar.set(qn("w:top"), "1440")
    pg_mar.set(qn("w:right"), "1417")
    pg_mar.set(qn("w:bottom"), "1440")
    pg_mar.set(qn("w:left"), "1417")
    pg_mar.set(qn("w:header"), "851")
    pg_mar.set(qn("w:footer"), "992")
    pg_mar.set(qn("w:gutter"), "0")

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

    # Extract reference formatting BEFORE any modifications
    refs = _extract_template_refs(doc)

    # 1. Update cover
    _update_cover(doc, collection, refs)

    # 2. Replace TOC
    _replace_toc_entries(doc, collection, refs)

    # 3. Clear old footnotes
    _clear_old_footnotes(doc)

    # 4. Replace article content (with category sections)
    _replace_articles(doc, collection, refs)

    # 5. Update last page table
    _update_last_page_table(doc, collection)

    doc.save(output_path)
    print(f"\nDocument saved to: {output_path}")


def _update_cover(doc, collection: Collection, refs: _TemplateRefs):
    """
    Update cover page text, preserving template run formatting exactly.
    """
    # Para 0: title — preserve 华文中宋 26pt
    _replace_para_text_preserving_format(doc.paragraphs[0], "学习参考资料")

    # Para 1: period — preserve bold + CENTER
    period_text = collection.period_display
    if not period_text:
        period_text = f"{collection.year}年"
    _replace_para_text_preserving_format(doc.paragraphs[1], period_text)

    # Para 3: editor + date — preserve 14pt bold
    date_str = (
        f"{collection.pub_date.year} 年 "
        f"{collection.pub_date.month}月{collection.pub_date.day}日"
    )
    editor_date_text = f"党委宣传部  编印                       {date_str}"
    _replace_para_text_preserving_format(doc.paragraphs[3], editor_date_text)

    # Insert thematic title + abstract AFTER the divider (para 4)
    if collection.title or collection.abstract:
        divider_para = doc.paragraphs[4]
        insert_after = divider_para

        if collection.title:
            spacer = _insert_paragraph_after(doc, insert_after)
            insert_after = spacer

            title_para = _insert_paragraph_after(doc, insert_after)
            title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_t = title_para.add_run(collection.title)
            if refs.article_title_rpr is not None:
                rpr_copy = copy.deepcopy(refs.article_title_rpr)
                b_el = rpr_copy.find(qn("w:b"))
                if b_el is None:
                    etree.SubElement(rpr_copy, qn("w:b"))
                u_el = etree.SubElement(rpr_copy, qn("w:u"))
                u_el.set(qn("w:val"), "single")
                run_t._element.insert(0, rpr_copy)
            insert_after = title_para

        if collection.abstract:
            spacer = _insert_paragraph_after(doc, insert_after)
            insert_after = spacer

            for para_text in collection.abstract.split("\n"):
                para_text = para_text.strip()
                if not para_text:
                    continue
                abs_para = _make_body_para(doc, refs, insert_after)
                _add_body_run(abs_para, para_text, refs)
                insert_after = abs_para


def _replace_toc_entries(doc, collection: Collection, refs: _TemplateRefs):
    """Remove old TOC entries and insert new ones grouped by category."""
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
        # Category header — bold, no dot leader, no page number
        cat_para = _insert_paragraph_after(doc, last_inserted, "toc 1")
        run_cat = cat_para.add_run(cat_group.name)
        # Use TOC rPr but set bold to true
        if refs.toc_entry_rpr is not None:
            rpr_copy = copy.deepcopy(refs.toc_entry_rpr)
            b_el = rpr_copy.find(qn("w:b"))
            if b_el is not None:
                b_el.set(qn("w:val"), "1")
            else:
                etree.SubElement(rpr_copy, qn("w:b"))
            bcs_el = rpr_copy.find(qn("w:bCs"))
            if bcs_el is not None:
                bcs_el.set(qn("w:val"), "1")
            run_cat._element.insert(0, rpr_copy)
        last_inserted = cat_para

        # Article entries under this category
        for art in cat_group.articles:
            title_text = art.title
            bookmark_name = f"_Toc_Art_{global_art_idx}"

            new_para = _insert_paragraph_after(doc, last_inserted, "toc 1")
            p_el = new_para._element

            # Set pPr from template TOC entry (has tabs, indent)
            if refs.toc_entry_ppr is not None:
                ppr_copy = copy.deepcopy(refs.toc_entry_ppr)
                # Add indent for articles under category
                ind = ppr_copy.find(qn("w:ind"))
                if ind is None:
                    ind = etree.SubElement(ppr_copy, qn("w:ind"))
                ind.set(qn("w:left"), "420")
                p_el.insert(0, ppr_copy)

            # HYPERLINK field begin
            r_begin = etree.SubElement(p_el, qn("w:r"))
            r_begin.append(_make_toc_rpr(refs))
            fld_begin = etree.SubElement(r_begin, qn("w:fldChar"))
            fld_begin.set(qn("w:fldCharType"), "begin")

            r_instr = etree.SubElement(p_el, qn("w:r"))
            r_instr.append(_make_toc_rpr(refs))
            instr_text = etree.SubElement(r_instr, qn("w:instrText"))
            instr_text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            instr_text.text = f' HYPERLINK \\l {bookmark_name} '

            r_sep = etree.SubElement(p_el, qn("w:r"))
            r_sep.append(_make_toc_rpr(refs))
            fld_sep = etree.SubElement(r_sep, qn("w:fldChar"))
            fld_sep.set(qn("w:fldCharType"), "separate")

            # Title text run
            r_title = etree.SubElement(p_el, qn("w:r"))
            r_title.append(_make_toc_rpr(refs))
            t_el = etree.SubElement(r_title, qn("w:t"))
            t_el.text = title_text

            # Tab
            r_tab = etree.SubElement(p_el, qn("w:r"))
            r_tab.append(_make_toc_rpr(refs))
            etree.SubElement(r_tab, qn("w:tab"))

            # PAGEREF field
            r_pr_begin = etree.SubElement(p_el, qn("w:r"))
            r_pr_begin.append(_make_toc_rpr(refs))
            fld_pr_begin = etree.SubElement(r_pr_begin, qn("w:fldChar"))
            fld_pr_begin.set(qn("w:fldCharType"), "begin")

            r_pr_instr = etree.SubElement(p_el, qn("w:r"))
            r_pr_instr.append(_make_toc_rpr(refs))
            pr_instr = etree.SubElement(r_pr_instr, qn("w:instrText"))
            pr_instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            pr_instr.text = f' PAGEREF {bookmark_name} \\h '

            r_pr_sep = etree.SubElement(p_el, qn("w:r"))
            r_pr_sep.append(_make_toc_rpr(refs))
            fld_pr_sep = etree.SubElement(r_pr_sep, qn("w:fldChar"))
            fld_pr_sep.set(qn("w:fldCharType"), "separate")

            r_pg = etree.SubElement(p_el, qn("w:r"))
            r_pg.append(_make_toc_rpr(refs))
            pg_t = etree.SubElement(r_pg, qn("w:t"))
            pg_t.text = "1"

            r_pr_end = etree.SubElement(p_el, qn("w:r"))
            r_pr_end.append(_make_toc_rpr(refs))
            fld_pr_end = etree.SubElement(r_pr_end, qn("w:fldChar"))
            fld_pr_end.set(qn("w:fldCharType"), "end")

            # HYPERLINK end
            r_hyp_end = etree.SubElement(p_el, qn("w:r"))
            r_hyp_end.append(_make_toc_rpr(refs))
            fld_hyp_end = etree.SubElement(r_hyp_end, qn("w:fldChar"))
            fld_hyp_end.set(qn("w:fldCharType"), "end")

            last_inserted = new_para
            global_art_idx += 1


def _replace_articles(doc, collection: Collection, refs: _TemplateRefs):
    """Remove old articles and insert new ones grouped by category."""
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

    # Spacer after section break
    spacer = _insert_paragraph_after(doc, last_inserted)
    last_inserted = spacer

    bookmark_id_counter = 100
    global_art_idx = 0

    for cat_idx, cat_group in enumerate(collection.categories):
        if cat_idx > 0:
            break_para = _insert_paragraph_after(doc, last_inserted)
            run = break_para.add_run()
            run.add_break(WD_BREAK.PAGE)
            last_inserted = break_para

        # Category label (centered, 黑体 15pt bold)
        cat_header = _insert_paragraph_after(doc, last_inserted, "Normal")
        cat_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_cat = cat_header.add_run(cat_group.name)
        if refs.article_title_rpr is not None:
            rpr_copy = copy.deepcopy(refs.article_title_rpr)
            etree.SubElement(rpr_copy, qn("w:b"))
            run_cat._element.insert(0, rpr_copy)
        last_inserted = cat_header

        for art_idx_in_cat, art in enumerate(cat_group.articles):
            raw_title_lines = art.title_lines if art.title_lines else [art.title]
            title_lines: list[str] = []
            for tl in raw_title_lines:
                title_lines.extend(smart_split_title(tl))
            body_paragraphs = art.body_paragraphs
            bookmark_name = f"_Toc_Art_{global_art_idx}"

            # Page break before each article (except first in category)
            if art_idx_in_cat > 0:
                bp = _insert_paragraph_after(doc, last_inserted)
                run = bp.add_run()
                run.add_break(WD_BREAK.PAGE)
                last_inserted = bp

            # Article title (标題11 style, centered)
            title_para = _insert_paragraph_after(doc, last_inserted, "标题11")
            p_el = title_para._element

            bm_start = etree.SubElement(p_el, qn("w:bookmarkStart"))
            bm_start.set(qn("w:id"), str(bookmark_id_counter))
            bm_start.set(qn("w:name"), bookmark_name)

            for i, line in enumerate(title_lines):
                if i > 0:
                    run_br = title_para.add_run()
                    if refs.article_title_rpr is not None:
                        run_br._element.insert(0, copy.deepcopy(refs.article_title_rpr))
                    run_br.add_break()
                _add_title_run(title_para, line, refs)

            bm_end = etree.SubElement(p_el, qn("w:bookmarkEnd"))
            bm_end.set(qn("w:id"), str(bookmark_id_counter))
            bookmark_id_counter += 1

            # Footnote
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

                if is_centered:
                    body_para = _insert_paragraph_after(doc, last_inserted, "Normal")
                    body_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                else:
                    body_para = _make_body_para(doc, refs, last_inserted)

                if isinstance(para_data, str):
                    _add_body_run(body_para, para_data, refs)
                else:
                    for seg in para_data:
                        _add_body_run(
                            body_para,
                            seg["text"],
                            refs,
                            bold=seg.get("bold", False) or None,
                        )

                last_inserted = body_para

            global_art_idx += 1
