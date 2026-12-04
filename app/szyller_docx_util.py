"""Helpers for filling Word templates without losing their formatting."""
from docx.shared import Inches, RGBColor


def iter_paragraphs(container):
    """All paragraphs in a document/cell, including nested tables, headers and footers."""
    for p in container.paragraphs:
        yield p
    for t in getattr(container, "tables", []):
        for row in t.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)


def all_paragraphs(doc):
    yield from iter_paragraphs(doc)
    for s in doc.sections:
        for part in (s.header, s.footer):
            yield from iter_paragraphs(part)


def replace_runs(doc, mapping, plain=None):
    """Replace placeholder text inside runs. Keys in `plain` also lose the gray italic placeholder style."""
    plain = plain or set()
    for p in all_paragraphs(doc):
        for r in p.runs:
            for k, v in mapping.items():
                if k in r.text:
                    r.text = r.text.replace(k, str(v))
                    if k in plain:
                        r.font.italic = False
                        r.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)


def set_cell(cell, text, bold=None):
    """Replace a cell's text, keeping the first run's formatting."""
    p = cell.paragraphs[0]
    runs = p.runs
    if runs:
        runs[0].text = str(text)
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        if bold is not None:
            runs[0].font.bold = bold
    else:
        r = p.add_run(str(text))
        if bold is not None:
            r.font.bold = bold
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def fill_table(table, rows, start_row=1, start_col=0):
    for i, vals in enumerate(rows):
        if start_row + i >= len(table.rows):
            break
        cells = table.rows[start_row + i].cells
        for j, v in enumerate(vals):
            if v is None or start_col + j >= len(cells):
                continue
            set_cell(cells[start_col + j], v)


def resize_rows(table, n_data_rows, template_row=1):
    """Make a table have exactly n data rows (after the header) by copying or removing rows."""
    import copy
    while len(table.rows) - 1 > n_data_rows:
        tr = table.rows[template_row]._tr
        tr.getparent().remove(tr)
    while len(table.rows) - 1 < n_data_rows:
        tr = copy.deepcopy(table.rows[template_row]._tr)
        table.rows[template_row]._tr.addnext(tr)


def find_table(doc_or_cell, startswith):
    for t in doc_or_cell.tables:
        if t.rows[0].cells[0].text.strip().startswith(startswith):
            return t
        for row in t.rows:
            for cell in row.cells:
                found = find_table(cell, startswith) if cell.tables else None
                if found is not None:
                    return found
    return None


def table_to_picture(table, image_path, width_in):
    """Replace a placeholder chart box (dashed single-cell table) with a centered picture."""
    from docx.oxml import OxmlElement
    from docx.text.paragraph import Paragraph
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    p_el = OxmlElement("w:p")
    table._tbl.addprevious(p_el)
    para = Paragraph(p_el, table._parent)
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.add_run().add_picture(str(image_path), width=Inches(width_in))
    table._tbl.getparent().remove(table._tbl)
