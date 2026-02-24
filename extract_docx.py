#!/usr/bin/env python3
"""
Comprehensive DOCX extraction script.
Extracts paragraphs, tables, images, headers/footers, and section properties.
"""

import os
import json
from docx import Document
from docx.shared import Inches, Pt, Emu, Cm
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

DOC_PATH = "/Users/davidchambers/ClaudeCode/SUNY-PIA/SUNY Purchase Teams Voice PIA Request Form-2-6-26.docx"
IMAGE_DIR = "/Users/davidchambers/ClaudeCode/SUNY-PIA/extracted_images"

doc = Document(DOC_PATH)

# Helper to convert EMU to inches
def emu_to_inches(emu):
    if emu is None:
        return None
    return round(emu / 914400, 4)

def emu_to_points(emu):
    if emu is None:
        return None
    return round(emu / 12700, 2)

def get_alignment_name(alignment):
    if alignment is None:
        return None
    mapping = {
        WD_ALIGN_PARAGRAPH.LEFT: "LEFT",
        WD_ALIGN_PARAGRAPH.CENTER: "CENTER",
        WD_ALIGN_PARAGRAPH.RIGHT: "RIGHT",
        WD_ALIGN_PARAGRAPH.JUSTIFY: "JUSTIFY",
        WD_ALIGN_PARAGRAPH.DISTRIBUTE: "DISTRIBUTE",
    }
    return mapping.get(alignment, str(alignment))

print("=" * 80)
print("DOCUMENT EXTRACTION REPORT")
print("=" * 80)

# ============================================================
# 1. SECTION PROPERTIES
# ============================================================
print("\n" + "=" * 80)
print("SECTION PROPERTIES")
print("=" * 80)

for i, section in enumerate(doc.sections):
    print(f"\n--- Section {i} ---")
    print(f"  Page Width:        {emu_to_inches(section.page_width)} inches ({section.page_width} EMU)")
    print(f"  Page Height:       {emu_to_inches(section.page_height)} inches ({section.page_height} EMU)")
    print(f"  Left Margin:       {emu_to_inches(section.left_margin)} inches ({section.left_margin} EMU)")
    print(f"  Right Margin:      {emu_to_inches(section.right_margin)} inches ({section.right_margin} EMU)")
    print(f"  Top Margin:        {emu_to_inches(section.top_margin)} inches ({section.top_margin} EMU)")
    print(f"  Bottom Margin:     {emu_to_inches(section.bottom_margin)} inches ({section.bottom_margin} EMU)")
    print(f"  Gutter:            {emu_to_inches(section.gutter)} inches ({section.gutter} EMU)")
    print(f"  Header Distance:   {emu_to_inches(section.header_distance)} inches ({section.header_distance} EMU)")
    print(f"  Footer Distance:   {emu_to_inches(section.footer_distance)} inches ({section.footer_distance} EMU)")
    print(f"  Orientation:       {section.orientation}")
    print(f"  Start Type:        {section.start_type}")
    print(f"  Different First Page Header/Footer: {section.different_first_page_header_footer}")

# ============================================================
# 2. HEADERS AND FOOTERS
# ============================================================
print("\n" + "=" * 80)
print("HEADERS AND FOOTERS")
print("=" * 80)

for i, section in enumerate(doc.sections):
    print(f"\n--- Section {i} ---")

    # Default header
    header = section.header
    print(f"  Header is linked to previous: {header.is_linked_to_previous}")
    if not header.is_linked_to_previous:
        print(f"  Header paragraphs:")
        for j, para in enumerate(header.paragraphs):
            print(f"    [{j}] Style='{para.style.name}' | Alignment={get_alignment_name(para.alignment)} | Text='{para.text}'")
            for run in para.runs:
                print(f"         Run: text='{run.text}' bold={run.bold} italic={run.italic} underline={run.underline} font_name={run.font.name} font_size={run.font.size}")
        if header.tables:
            print(f"  Header tables: {len(header.tables)}")
            for ti, table in enumerate(header.tables):
                for ri, row in enumerate(table.rows):
                    for ci, cell in enumerate(row.cells):
                        print(f"    Table[{ti}] Row[{ri}] Cell[{ci}]: '{cell.text}'")
    else:
        print("  (Header linked to previous / default)")

    # Default footer
    footer = section.footer
    print(f"  Footer is linked to previous: {footer.is_linked_to_previous}")
    if not footer.is_linked_to_previous:
        print(f"  Footer paragraphs:")
        for j, para in enumerate(footer.paragraphs):
            print(f"    [{j}] Style='{para.style.name}' | Alignment={get_alignment_name(para.alignment)} | Text='{para.text}'")
            for run in para.runs:
                print(f"         Run: text='{run.text}' bold={run.bold} italic={run.italic} underline={run.underline} font_name={run.font.name} font_size={run.font.size}")
    else:
        print("  (Footer linked to previous / default)")

    # First page header/footer
    if section.different_first_page_header_footer:
        first_header = section.first_page_header
        print(f"  First Page Header is linked to previous: {first_header.is_linked_to_previous}")
        if not first_header.is_linked_to_previous:
            print(f"  First Page Header paragraphs:")
            for j, para in enumerate(first_header.paragraphs):
                print(f"    [{j}] Style='{para.style.name}' | Alignment={get_alignment_name(para.alignment)} | Text='{para.text}'")
        first_footer = section.first_page_footer
        print(f"  First Page Footer is linked to previous: {first_footer.is_linked_to_previous}")
        if not first_footer.is_linked_to_previous:
            print(f"  First Page Footer paragraphs:")
            for j, para in enumerate(first_footer.paragraphs):
                print(f"    [{j}] Style='{para.style.name}' | Alignment={get_alignment_name(para.alignment)} | Text='{para.text}'")

# ============================================================
# 3. DOCUMENT BODY - PARAGRAPHS (with full run details)
# ============================================================
print("\n" + "=" * 80)
print("BODY PARAGRAPHS")
print("=" * 80)

# We need to iterate body elements in order to interleave paragraphs and tables
body = doc.element.body

element_index = 0
para_index = 0
table_index = 0

for child in body:
    tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag

    if tag == 'p':
        para = doc.paragraphs[para_index]
        print(f"\n--- Paragraph [{para_index}] ---")
        print(f"  Style:     '{para.style.name}'")
        print(f"  Alignment: {get_alignment_name(para.alignment)}")
        print(f"  Text:      '{para.text}'")

        # Paragraph-level formatting from XML
        pPr = child.find(qn('w:pPr'))
        if pPr is not None:
            numPr = pPr.find(qn('w:numPr'))
            if numPr is not None:
                ilvl = numPr.find(qn('w:ilvl'))
                numId = numPr.find(qn('w:numId'))
                print(f"  List: numId={numId.get(qn('w:val')) if numId is not None else None}, ilvl={ilvl.get(qn('w:val')) if ilvl is not None else None}")

            ind = pPr.find(qn('w:ind'))
            if ind is not None:
                left = ind.get(qn('w:left'))
                right = ind.get(qn('w:right'))
                firstLine = ind.get(qn('w:firstLine'))
                hanging = ind.get(qn('w:hanging'))
                print(f"  Indent: left={left} right={right} firstLine={firstLine} hanging={hanging}")

            spacing = pPr.find(qn('w:spacing'))
            if spacing is not None:
                before = spacing.get(qn('w:before'))
                after = spacing.get(qn('w:after'))
                line = spacing.get(qn('w:line'))
                lineRule = spacing.get(qn('w:lineRule'))
                print(f"  Spacing: before={before} after={after} line={line} lineRule={lineRule}")

        # Runs
        for ri, run in enumerate(para.runs):
            font = run.font
            print(f"  Run[{ri}]: text='{run.text}'")
            print(f"    bold={run.bold} italic={run.italic} underline={run.underline}")
            print(f"    font_name={font.name} font_size={font.size} color={font.color.rgb if font.color and font.color.rgb else None}")
            print(f"    highlight={font.highlight_color} strike={font.strike} subscript={font.subscript} superscript={font.superscript}")

        # Check for inline images in runs
        for drawing in child.iter(qn('w:drawing')):
            inline = drawing.find(qn('wp:inline'))
            anchor = drawing.find(qn('wp:anchor'))
            img_elem = inline if inline is not None else anchor
            if img_elem is not None:
                extent = img_elem.find(qn('wp:extent'))
                if extent is not None:
                    cx = int(extent.get('cx', 0))
                    cy = int(extent.get('cy', 0))
                    print(f"  [IMAGE in paragraph] width={emu_to_inches(cx)}in height={emu_to_inches(cy)}in")

        # Check for form fields (checkboxes, text inputs)
        for fldChar in child.iter(qn('w:fldChar')):
            fld_type = fldChar.get(qn('w:fldCharType'))
            print(f"  [FIELD CHAR] type={fld_type}")

        for checkBox in child.iter(qn('w:checkBox')):
            checked_elem = checkBox.find(qn('w:checked'))
            default_elem = checkBox.find(qn('w:default'))
            checked = checked_elem.get(qn('w:val')) if checked_elem is not None else None
            default = default_elem.get(qn('w:val')) if default_elem is not None else None
            print(f"  [CHECKBOX] checked={checked} default={default}")

        for ffData in child.iter(qn('w:ffData')):
            name_elem = ffData.find(qn('w:name'))
            field_name = name_elem.get(qn('w:val')) if name_elem is not None else None
            textInput = ffData.find(qn('w:textInput'))
            ddList = ffData.find(qn('w:ddList'))
            checkBox = ffData.find(qn('w:checkBox'))
            ff_type = "text" if textInput is not None else ("dropdown" if ddList is not None else ("checkbox" if checkBox is not None else "unknown"))
            print(f"  [FORM FIELD] name='{field_name}' type={ff_type}")
            if textInput is not None:
                default_elem = textInput.find(qn('w:default'))
                maxLength_elem = textInput.find(qn('w:maxLength'))
                ff_default = default_elem.get(qn('w:val')) if default_elem is not None else None
                ff_maxlen = maxLength_elem.get(qn('w:val')) if maxLength_elem is not None else None
                print(f"    default='{ff_default}' maxLength={ff_maxlen}")
            if ddList is not None:
                result_elem = ddList.find(qn('w:result'))
                ff_result = result_elem.get(qn('w:val')) if result_elem is not None else None
                entries = [e.get(qn('w:val')) for e in ddList.findall(qn('w:listEntry'))]
                print(f"    result={ff_result} entries={entries}")

        para_index += 1

    elif tag == 'tbl':
        table = doc.tables[table_index]
        print(f"\n{'#' * 60}")
        print(f"TABLE [{table_index}]")
        print(f"{'#' * 60}")
        print(f"  Rows: {len(table.rows)}, Columns: {len(table.columns)}")

        # Table style
        print(f"  Table Style: {table.style.name if table.style else None}")

        # Table alignment
        tblPr = child.find(qn('w:tblPr'))
        if tblPr is not None:
            jc = tblPr.find(qn('w:jc'))
            if jc is not None:
                print(f"  Table Alignment: {jc.get(qn('w:val'))}")
            tblW = tblPr.find(qn('w:tblW'))
            if tblW is not None:
                print(f"  Table Width: {tblW.get(qn('w:w'))} type={tblW.get(qn('w:type'))}")

        # Column widths from tblGrid
        tblGrid = child.find(qn('w:tblGrid'))
        if tblGrid is not None:
            gridCols = tblGrid.findall(qn('w:gridCol'))
            col_widths = [gc.get(qn('w:w')) for gc in gridCols]
            print(f"  Grid Column Widths (twips): {col_widths}")

        for ri, row in enumerate(table.rows):
            print(f"\n  --- Row [{ri}] ---")
            # Row height
            trPr = row._tr.find(qn('w:trPr'))
            if trPr is not None:
                trHeight = trPr.find(qn('w:trHeight'))
                if trHeight is not None:
                    print(f"    Row Height: {trHeight.get(qn('w:val'))} rule={trHeight.get(qn('w:hRule'))}")
                cantSplit = trPr.find(qn('w:cantSplit'))
                if cantSplit is not None:
                    print(f"    Can't Split: True")
                tblHeader = trPr.find(qn('w:tblHeader'))
                if tblHeader is not None:
                    print(f"    Table Header Row: True")

            for ci, cell in enumerate(row.cells):
                print(f"    Cell [{ri},{ci}]: '{cell.text}'")

                # Cell properties
                tcPr = cell._tc.find(qn('w:tcPr'))
                if tcPr is not None:
                    tcW = tcPr.find(qn('w:tcW'))
                    if tcW is not None:
                        print(f"      Width: {tcW.get(qn('w:w'))} type={tcW.get(qn('w:type'))}")
                    gridSpan = tcPr.find(qn('w:gridSpan'))
                    if gridSpan is not None:
                        print(f"      Grid Span (col merge): {gridSpan.get(qn('w:val'))}")
                    vMerge = tcPr.find(qn('w:vMerge'))
                    if vMerge is not None:
                        val = vMerge.get(qn('w:val'), 'continue')
                        print(f"      Vertical Merge: {val}")
                    shd = tcPr.find(qn('w:shd'))
                    if shd is not None:
                        fill = shd.get(qn('w:fill'))
                        color = shd.get(qn('w:color'))
                        val = shd.get(qn('w:val'))
                        print(f"      Shading: fill={fill} color={color} val={val}")
                    vAlign = tcPr.find(qn('w:vAlign'))
                    if vAlign is not None:
                        print(f"      Vertical Align: {vAlign.get(qn('w:val'))}")

                # Cell paragraphs with full detail
                for pi, para in enumerate(cell.paragraphs):
                    print(f"      Para[{pi}]: style='{para.style.name}' align={get_alignment_name(para.alignment)} text='{para.text}'")
                    for rri, run in enumerate(para.runs):
                        font = run.font
                        print(f"        Run[{rri}]: '{run.text}' bold={run.bold} italic={run.italic} underline={run.underline} font={font.name} size={font.size} color={font.color.rgb if font.color and font.color.rgb else None}")

                    # Check for form fields in table cells
                    for ffData in para._p.iter(qn('w:ffData')):
                        name_elem = ffData.find(qn('w:name'))
                        field_name = name_elem.get(qn('w:val')) if name_elem is not None else None
                        textInput = ffData.find(qn('w:textInput'))
                        ddList = ffData.find(qn('w:ddList'))
                        checkBox = ffData.find(qn('w:checkBox'))
                        ff_type = "text" if textInput is not None else ("dropdown" if ddList is not None else ("checkbox" if checkBox is not None else "unknown"))
                        print(f"        [FORM FIELD] name='{field_name}' type={ff_type}")
                        if checkBox is not None:
                            checked_elem = checkBox.find(qn('w:checked'))
                            default_elem = checkBox.find(qn('w:default'))
                            checked = checked_elem.get(qn('w:val')) if checked_elem is not None else None
                            default = default_elem.get(qn('w:val')) if default_elem is not None else None
                            print(f"          checked={checked} default={default}")
                        if textInput is not None:
                            default_elem = textInput.find(qn('w:default'))
                            maxLength_elem = textInput.find(qn('w:maxLength'))
                            ff_default = default_elem.get(qn('w:val')) if default_elem is not None else None
                            ff_maxlen = maxLength_elem.get(qn('w:val')) if maxLength_elem is not None else None
                            print(f"          default='{ff_default}' maxLength={ff_maxlen}")
                        if ddList is not None:
                            result_elem = ddList.find(qn('w:result'))
                            ff_result = result_elem.get(qn('w:val')) if result_elem is not None else None
                            entries = [e.get(qn('w:val')) for e in ddList.findall(qn('w:listEntry'))]
                            print(f"          result={ff_result} entries={entries}")

        table_index += 1

    elif tag == 'sdt':
        # Structured document tag (content control)
        print(f"\n--- Structured Document Tag (Content Control) ---")
        alias = child.find('.//' + qn('w:alias'))
        tag_elem = child.find('.//' + qn('w:tag'))
        print(f"  Alias: {alias.get(qn('w:val')) if alias is not None else None}")
        print(f"  Tag: {tag_elem.get(qn('w:val')) if tag_elem is not None else None}")
        # Get text content
        texts = [t.text for t in child.iter(qn('w:t')) if t.text]
        print(f"  Text: '{' '.join(texts)}'")

    elif tag == 'sectPr':
        pass  # Already handled above
    else:
        print(f"\n--- Unknown element: {tag} ---")

# ============================================================
# 4. IMAGES / EMBEDDED PICTURES
# ============================================================
print("\n" + "=" * 80)
print("IMAGES / EMBEDDED MEDIA")
print("=" * 80)

image_count = 0
for rel in doc.part.rels.values():
    if "image" in rel.reltype:
        image_count += 1
        image_part = rel.target_part
        content_type = image_part.content_type
        blob = image_part.blob
        # Determine extension
        ext_map = {
            'image/png': '.png',
            'image/jpeg': '.jpg',
            'image/gif': '.gif',
            'image/bmp': '.bmp',
            'image/tiff': '.tiff',
            'image/x-emf': '.emf',
            'image/x-wmf': '.wmf',
        }
        ext = ext_map.get(content_type, '.bin')
        filename = f"image_{image_count}{ext}"
        filepath = os.path.join(IMAGE_DIR, filename)
        with open(filepath, 'wb') as f:
            f.write(blob)
        print(f"  Image {image_count}: {filename} ({content_type}, {len(blob)} bytes) -> {filepath}")

if image_count == 0:
    print("  No images found in document.")

# Also check headers/footers for images
for i, section in enumerate(doc.sections):
    for part_name, part_obj in [("header", section.header), ("footer", section.footer)]:
        if not part_obj.is_linked_to_previous:
            for rel in part_obj.part.rels.values():
                if "image" in rel.reltype:
                    image_count += 1
                    image_part = rel.target_part
                    content_type = image_part.content_type
                    blob = image_part.blob
                    ext_map = {
                        'image/png': '.png',
                        'image/jpeg': '.jpg',
                        'image/gif': '.gif',
                        'image/bmp': '.bmp',
                        'image/tiff': '.tiff',
                        'image/x-emf': '.emf',
                        'image/x-wmf': '.wmf',
                    }
                    ext = ext_map.get(content_type, '.bin')
                    filename = f"{part_name}_image_{image_count}{ext}"
                    filepath = os.path.join(IMAGE_DIR, filename)
                    with open(filepath, 'wb') as f:
                        f.write(blob)
                    print(f"  {part_name.title()} Image {image_count}: {filename} ({content_type}, {len(blob)} bytes) -> {filepath}")

# ============================================================
# 5. DOCUMENT STYLES USED
# ============================================================
print("\n" + "=" * 80)
print("STYLES USED IN DOCUMENT")
print("=" * 80)

styles_used = set()
for para in doc.paragraphs:
    styles_used.add(para.style.name)
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                styles_used.add(para.style.name)
for style_name in sorted(styles_used):
    style = doc.styles[style_name]
    base = style.base_style.name if style.base_style else None
    font = style.font
    pf = style.paragraph_format if hasattr(style, 'paragraph_format') else None
    print(f"  '{style_name}':")
    print(f"    base_style={base}")
    print(f"    font: name={font.name} size={font.size} bold={font.bold} italic={font.italic} color={font.color.rgb if font.color and font.color.rgb else None}")
    if pf:
        print(f"    paragraph_format: alignment={get_alignment_name(pf.alignment)} space_before={pf.space_before} space_after={pf.space_after} line_spacing={pf.line_spacing}")

# ============================================================
# 6. CORE PROPERTIES
# ============================================================
print("\n" + "=" * 80)
print("CORE PROPERTIES")
print("=" * 80)
props = doc.core_properties
print(f"  Title:    {props.title}")
print(f"  Subject:  {props.subject}")
print(f"  Author:   {props.author}")
print(f"  Category: {props.category}")
print(f"  Comments: {props.comments}")
print(f"  Created:  {props.created}")
print(f"  Modified: {props.modified}")
print(f"  Last Modified By: {props.last_modified_by}")
print(f"  Revision: {props.revision}")

print("\n" + "=" * 80)
print("EXTRACTION COMPLETE")
print("=" * 80)
