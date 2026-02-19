# backend/multilevel.py

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import re
import os

# ---------- Field helpers ----------

# Add below imports or near other helpers
def apply_heading_colors(doc, h1_color=RGBColor(60, 45, 218), h2_color=RGBColor(4, 13, 67)):
    """
    Apply colors to built-in Heading 1 and Heading 2.
    Sets style color and enforces color on existing paragraphs using these styles.
    """
    
    # Style-level (helps future headings)
    try:
        h1_style = doc.styles['Heading 1']
        h1_style.font.color.rgb = h1_color
    except Exception:
        pass

    try:
        h2_style = doc.styles['Heading 2']
        h2_style.font.color.rgb = h2_color
    except Exception:
        pass

    # Paragraph-level (enforce on current content)
    for p in doc.paragraphs:
        style_name = getattr(p.style, 'name', '') or ''
        if style_name == 'Heading 1':
            if not p.runs:
                p.add_run("")
            for run in p.runs:
                run.font.color.rgb = h1_color
        elif style_name == 'Heading 2':
            if not p.runs:
                p.add_run("")
            for run in p.runs:
                run.font.color.rgb = h2_color


def enable_update_fields_on_open(doc):
    """
    Ensure Word updates fields (PAGE/NUMPAGES, TOC) automatically when opening the document.
    Inserts <w:updateFields w:val="true"/> into document settings.
    """
    if not hasattr(doc, "settings") or doc.settings is None:
        return
    settings_el = doc.settings._element
    update_el = settings_el.find(qn('w:updateFields'))
    if update_el is None:
        update_el = OxmlElement('w:updateFields')
        settings_el.append(update_el)
    update_el.set(qn('w:val'), 'true')

def add_field(paragraph, field_code, font_size=None, font_name=None, font_color=None):
    """
    Insert a Word field using the canonical sequence:
      [begin] [instrText] [separate] [result placeholder] [end]
    Word will populate/update the result when fields are refreshed.
    """
    # Begin
    begin_run = paragraph.add_run()
    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    begin_run._r.append(fld_begin)

    # Instruction
    instr_run = paragraph.add_run()
    instr_text = OxmlElement('w:instrText')
    instr_text.set(qn('xml:space'), 'preserve')
    instr_text.text = field_code  # e.g., 'PAGE', 'NUMPAGES', or TOC instruction
    instr_run._r.append(instr_text)

    # Separate
    sep_run = paragraph.add_run()
    fld_separate = OxmlElement('w:fldChar')
    fld_separate.set(qn('w:fldCharType'), 'separate')
    sep_run._r.append(fld_separate)

    # Result placeholder (formatted via python-docx)
    result_run = paragraph.add_run("")
    if font_size:
        result_run.font.size = font_size
    if font_name:
        result_run.font.name = font_name
    if font_color:
        result_run.font.color.rgb = font_color

    # End
    end_run = paragraph.add_run()
    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    end_run._r.append(fld_end)

# ---------- TOC helpers ----------

def insert_toc_at_start(
    doc,
    levels=5,
    font_name='Calibri',
    font_size_pt=Pt(12),
    font_color=RGBColor(0, 0, 0),
    include_styles_map=None,
    hyperlinks=True,
    hide_page_numbers_in_web=True,
    use_outline_levels=True
):
    """
    Insert a TOC at the very start of the document.
    Switches:
      \\o "1-N"   include Heading 1..N
      \\h         hyperlinks
      \\z         hide page nos in web layout
      \\u         use outline levels
      \\t "Style,Level,Style,Level" custom style mapping
    """
    # Create a paragraph at the start
    if doc.paragraphs:
        toc_para = doc.paragraphs[0].insert_paragraph_before("")
    else:
        toc_para = doc.add_paragraph("")
    toc_para.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT

    # Build TOC field code with escaped backslashes to avoid invalid escape warnings
    parts = [f'TOC \\o "1-{levels}"']
    if hyperlinks:
        parts.append('\\h')
    if hide_page_numbers_in_web:
        parts.append('\\z')
    if use_outline_levels:
        parts.append('\\u')
    if include_styles_map:
        # Example: include_styles_map = {"Title": 1, "Subtitle": 2}
        mapped = []
        for name, lvl in include_styles_map.items():
            mapped.append(f'{name},{lvl}')
        parts.append(f'\\t "{",".join(mapped)}"')

    toc_field_code = " ".join(parts)

    add_field(
        toc_para,
        toc_field_code,
        font_size=font_size_pt,
        font_name=font_name,
        font_color=font_color
    )

def format_toc_styles(
    doc,
    levels=5,
    toc_font_name='Calibri',
    toc_font_size_pt=Pt(12),
    toc_font_color=RGBColor(0, 0, 0),
    heading_font_name='Calibri',
    heading_font_size_pt=Pt(14),
    heading_font_color=RGBColor(0, 0, 0)
):
    """
    Customize built-in TOC styles: 'TOC 1'..'TOC N' and 'TOC Heading'.
    Not all style properties are editable via python-docx; font attributes are the most reliable.
    """
    # TOC entry styles
    for level in range(1, levels + 1):
        style_name = f'TOC {level}'
        try:
            s = doc.styles[style_name]
            s.font.name = toc_font_name
            s.font.size = toc_font_size_pt
            s.font.color.rgb = toc_font_color
        except Exception:
            # Some templates may not expose TOC styles; skip if missing or read-only
            pass

    # TOC heading style
    try:
        toc_heading = doc.styles['TOC Heading']
        toc_heading.font.name = heading_font_name
        toc_heading.font.size = heading_font_size_pt
        toc_heading.font.color.rgb = heading_font_color
        # Optionally, insert a TOC heading if desired (commented out here)
        # heading_para = doc.paragraphs[0].insert_paragraph_before("Table of Contents")
        # heading_para.style = doc.styles['TOC Heading']
    except Exception:
        pass

# ---------- Footer token replacement (paragraphs and tables) ----------

# Fixed pattern: allow optional spaces inside braces
TOKEN_PATTERN = re.compile(r'{\s*(PAGE|NUMPAGES)\s*}', re.IGNORECASE)

def _copy_run_format(dst_run, src_run):
    try:
        dst_run.font.size = src_run.font.size
        dst_run.font.name = src_run.font.name
        dst_run.bold = src_run.bold
        dst_run.italic = src_run.italic
        dst_run.underline = src_run.underline
        if getattr(src_run.font, "color", None) and getattr(src_run.font.color, "rgb", None):
            dst_run.font.color.rgb = src_run.font.color.rgb
    except Exception:
        pass

def _rebuild_paragraph_with_fields(paragraph, base_font_name, base_font_size_pt, base_color):
    """
    Replace any {PAGE}/{NUMPAGES} tokens within a paragraph's runs by constructing a new paragraph
    with identical text and formatting, inserting real Word fields at token positions.
    """
    new_para = paragraph.insert_paragraph_before("")
    new_para.alignment = paragraph.alignment
    try:
        new_para.style = paragraph.style
    except Exception:
        pass

    found_token = False

    for run in paragraph.runs:
        text = run.text or ""
        pos = 0
        for m in TOKEN_PATTERN.finditer(text):
            if m.start() > pos:
                before = new_para.add_run(text[pos:m.start()])
                _copy_run_format(before, run)

            token = m.group(1).upper()
            add_field(
                new_para,
                token,
                font_size=run.font.size or base_font_size_pt,
                font_name=run.font.name or base_font_name,
                font_color=(run.font.color.rgb if getattr(run.font, "color", None) and getattr(run.font.color, "rgb", None) else base_color)
            )
            found_token = True
            pos = m.end()

        if pos < len(text):
            after = new_para.add_run(text[pos:])
            _copy_run_format(after, run)

    if not found_token:
        for run in paragraph.runs:
            clone = new_para.add_run(run.text)
            _copy_run_format(clone, run)

    elem = paragraph._element
    parent = elem.getparent()
    if parent is not None:
        parent.remove(elem)

    return found_token

def _replace_footer_tokens_in_story(story, base_font_name, base_font_size_pt, base_color):
    """
    Walk the footer story and replace tokens in both top-level paragraphs and inside tables.
    If no tokens found anywhere, rebuild footer to a standard "Page [PAGE] of [NUMPAGES]".
    """
    replaced_any = False

    for p in list(story.paragraphs):
        if TOKEN_PATTERN.search(p.text or ""):
            if _rebuild_paragraph_with_fields(p, base_font_name, base_font_size_pt, base_color):
                replaced_any = True

    def walk_table(table):
        nonlocal replaced_any
        for row in table.rows:
            for cell in row.cells:
                for p in list(cell.paragraphs):
                    if TOKEN_PATTERN.search(p.text or ""):
                        if _rebuild_paragraph_with_fields(p, base_font_name, base_font_size_pt, base_color):
                            replaced_any = True
                for nested in cell.tables:
                    walk_table(nested)

    for table in story.tables:
        walk_table(table)

    if not replaced_any:
        ftr_el = story._element
        for child in list(ftr_el):
            ftr_el.remove(child)

        std_p = story.add_paragraph("")
        std_p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

        run_page = std_p.add_run("Page ")
        run_page.font.size = base_font_size_pt
        run_page.font.name = base_font_name
        run_page.font.color.rgb = base_color

        add_field(std_p, 'PAGE', font_size=base_font_size_pt, font_name=base_font_name, font_color=base_color)

        run_of = std_p.add_run(" of ")
        run_of.font.size = base_font_size_pt
        run_of.font.name = base_font_name
        run_of.font.color.rgb = base_color

        add_field(std_p, 'NUMPAGES', font_size=base_font_size_pt, font_name=base_font_name, font_color=base_color)

# ---------- Margin helpers ----------

def ensure_page_number_start(section, start=1):
    """
    Force page numbering of this section to start at a specific number.
    """
    sectPr = section._sectPr
    pgNumType = None
    for child in sectPr.iterchildren():
        if child.tag == qn('w:pgNumType'):
            pgNumType = child
            break
    if pgNumType is None:
        pgNumType = OxmlElement('w:pgNumType')
        sectPr.append(pgNumType)
    pgNumType.set(qn('w:start'), str(start))

def collapse_body_empty_paragraphs(doc):
    """
    Collapse consecutive empty paragraphs in the document body to a single empty paragraph.
    Header/footer paragraphs are not touched. Paragraphs containing fields (e.g., TOC) are preserved.
    """
    def has_field(paragraph):
        return len(paragraph._p.xpath('.//*[local-name()="fldChar"]')) > 0

    to_delete = []
    prev_empty = False

    for p in doc.paragraphs:
        if has_field(p):
            prev_empty = False
            continue

        is_empty = (p.text.strip() == '')
        if is_empty:
            if prev_empty:
                to_delete.append(p)
            else:
                prev_empty = True
        else:
            prev_empty = False

    for p in to_delete:
        elem = p._element
        parent = elem.getparent()
        if parent is not None:
            parent.remove(elem)

def format_table_fonts(doc, font_name='Calibri', font_size=Pt(12), font_color=RGBColor(0, 0, 0)):
    """
    Apply font formatting to all text in tables (including nested tables).
    """
    def _format_table(table):
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if not paragraph.runs:
                        paragraph.add_run("")
                    for run in paragraph.runs:
                        run.font.name = font_name
                        run.font.size = font_size
                        run.font.color.rgb = font_color
                for nested in cell.tables:
                    _format_table(nested)
    for table in doc.tables:
        _format_table(table)

# ---------- Main ----------

def format_word_document(
    input_path,
    output_path,
    header_text="",
    base_font_name="Calibri",
    base_font_size=12,
    toc_levels=5,
    toc_include_styles=None,
    toc_font_name="Calibri",
    toc_font_size=12,
    toc_color=(0, 0, 0),
    toc_heading_font_name="Calibri",
    toc_heading_font_size=14,
    toc_heading_color=(0, 0, 0),
    insert_toc=True
):
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Input file not found: {input_path}")

    try:
        doc = Document(input_path)
    except Exception as e:
        raise RuntimeError(f"Failed to read input .docx: {e}")

    base_font_size_pt = Pt(base_font_size)
    base_color = RGBColor(0, 0, 0)

    # Page setup and header/footer
    for section in doc.sections:
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)

        # Ensure single footer across pages
        section.different_first_page_header_footer = False
        section.header.is_linked_to_previous = False
        section.footer.is_linked_to_previous = False

        # Header
        header = section.header
        for p in list(header.paragraphs):
            elem = p._element
            parent = elem.getparent()
            if parent is not None:
                parent.remove(elem)
        header_para = header.add_paragraph("")
        header_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        if header_text:
            header_run = header_para.add_run(header_text)
            header_run.font.size = base_font_size_pt
            header_run.font.name = base_font_name
            header_run.font.color.rgb = base_color
            header_run.bold = True

        # Footer: replace tokens or rebuild with PAGE/NUMPAGES fields
        _replace_footer_tokens_in_story(
            section.footer,
            base_font_name=base_font_name,
            base_font_size_pt=base_font_size_pt,
            base_color=base_color
        )

    # Insert TOC at start and customize TOC styles
    if insert_toc:
        insert_toc_at_start(
            doc,
            levels=toc_levels,
            font_name=toc_font_name,
            font_size_pt=Pt(toc_font_size),
            font_color=RGBColor(*toc_color),
            include_styles_map=toc_include_styles or {},
            hyperlinks=True,
            hide_page_numbers_in_web=True,
            use_outline_levels=True
        )
        format_toc_styles(
            doc,
            levels=toc_levels,
            toc_font_name=toc_font_name,
            toc_font_size_pt=Pt(toc_font_size),
            toc_font_color=RGBColor(*toc_color),
            heading_font_name=toc_heading_font_name,
            heading_font_size_pt=Pt(toc_heading_font_size),
            heading_font_color=RGBColor(*toc_heading_color)
        )

    # Start numbering at 1
    if doc.sections:
        ensure_page_number_start(doc.sections[0], start=1)

    # Body formatting
    for paragraph in doc.paragraphs:
        if not paragraph.runs:
            paragraph.add_run("")
        for run in paragraph.runs:
            run.font.size = base_font_size_pt
            run.font.color.rgb = base_color
            run.font.name = base_font_name
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY


    # Apply requested heading colors AFTER body formatting
    apply_heading_colors(doc, h1_color=RGBColor(60, 45, 218), h2_color=RGBColor(4, 13, 67))

    # Tables formatting
    format_table_fonts(doc, font_name=base_font_name, font_size=base_font_size_pt, font_color=base_color)

    # Collapse only body empty paragraphs (fields preserved)
    collapse_body_empty_paragraphs(doc)

    # Update fields on open (TOC, PAGE/NUMPAGES)
    enable_update_fields_on_open(doc)

    # Save
    out_dir = os.path.dirname(output_path)
    if out_dir and not os.path.exists(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    try:
        doc.save(output_path)
    except Exception as e:
        raise RuntimeError(f"Failed to save output .docx: {e}")

    return "Document formatted successfully! TOC and page numbers will auto-update when opened in Word."
