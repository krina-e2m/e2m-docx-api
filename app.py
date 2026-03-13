from flask import Flask, request, send_file, jsonify
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io
import os

app = Flask(__name__)

# ── Colour constants ──────────────────────────────────────────────────────────
NAVY   = RGBColor(0x1F, 0x38, 0x64)
DKBLUE = RGBColor(0x2E, 0x40, 0x57)

def set_cell_bg(cell, hex_color):
    hex_color = hex_color.lstrip('#')
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def set_cell_borders(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side in ['top', 'left', 'bottom', 'right']:
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), '4')
        el.set(qn('w:color'), 'AAAAAA')
        tcBorders.append(el)
    tcPr.append(tcBorders)

def set_cell_margins(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for side, val in [('top','80'),('bottom','80'),('left','120'),('right','120')]:
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:w'), val)
        el.set(qn('w:type'), 'dxa')
        tcMar.append(el)
    tcPr.append(tcMar)

def fmt(run, bold=False, italic=False, size=11, color=None, font='Arial'):
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.name = font
    if color:
        run.font.color.rgb = color

def add_heading(doc, num, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after  = Pt(8)
    r = p.add_run(f'{num}. {title}')
    fmt(r, bold=True, size=14, color=DKBLUE)

def add_body(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    fmt(p.add_run(str(text or '')), size=11)

def add_subhead(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(3)
    fmt(p.add_run(str(text or '')), bold=True, size=11)

def add_bullet(doc, text):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(3)
    fmt(p.add_run(str(text or '')), size=11)

def add_numbered(doc, text):
    p = doc.add_paragraph(style='List Number')
    p.paragraph_format.space_after = Pt(3)
    fmt(p.add_run(str(text or '')), size=11)

def add_bold_bullet(doc, label, desc):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(3)
    fmt(p.add_run(str(label or '') + ': '), bold=True, size=11)
    fmt(p.add_run(str(desc or '')), size=11)

def add_gap(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)

def make_table(doc, col_widths, headers, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    # Header
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.width = Inches(col_widths[i])
        set_cell_bg(cell, 'BDD7EE')
        set_cell_borders(cell)
        set_cell_margins(cell)
        cell.text = ''
        fmt(cell.paragraphs[0].add_run(str(h)), bold=True, size=10)
    # Rows
    for ri, row in enumerate(rows):
        fill = 'F2F2F2' if ri % 2 == 0 else 'FFFFFF'
        for ci, val in enumerate(row):
            cell = table.rows[ri + 1].cells[ci]
            cell.width = Inches(col_widths[ci])
            set_cell_bg(cell, fill)
            set_cell_borders(cell)
            set_cell_margins(cell)
            cell.text = ''
            fmt(cell.paragraphs[0].add_run(str(val or 'Not specified in workflow JSON.')), size=11)

# ── Main builder ──────────────────────────────────────────────────────────────
def build_docx(payload):
    structured = payload.get('structured', {})
    s = structured.get('sections', {})
    date_str = payload.get('dateStr', '')
    wf_name  = structured.get('workflowName', payload.get('workflowName', 'Workflow Documentation'))

    doc = Document()
    sec = doc.sections[0]
    sec.page_width   = Inches(8.5)
    sec.page_height  = Inches(11)
    for attr in ('left_margin','right_margin','top_margin','bottom_margin'):
        setattr(sec, attr, Inches(1))

    # Title
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    fmt(p.add_run(wf_name), bold=True, size=24, color=NAVY)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_after = Pt(24)
    fmt(p2.add_run(f'Technical Documentation  -  {date_str}'), bold=True, size=16, color=DKBLUE)

    # S1
    add_heading(doc, 1, 'General Information')
    make_table(doc, [2.5, 4.0], ['Field', 'Value'],
               [[r.get('field',''), r.get('value','')] for r in s.get('s1_general', [])])
    add_gap(doc)

    # S2
    s2 = s.get('s2_summary', {})
    add_heading(doc, 2, 'Executive Summary & Objective')
    add_body(doc, s2.get('paragraph', ''))
    add_subhead(doc, 'Key Benefits:')
    for b in s2.get('keyBenefits', []): add_bullet(doc, b)
    add_subhead(doc, 'Time Saved:')
    for b in s2.get('timeSaved', []): add_bullet(doc, b)
    add_gap(doc)
    add_body(doc, s2.get('integrations', ''))
    add_gap(doc)

    # S3
    s3 = s.get('s3_problem', {})
    add_heading(doc, 3, 'What Problem Does This Solve?')
    add_body(doc, s3.get('paragraph', ''))
    make_table(doc, [1.5, 2.5, 2.5],
               ['Feature', 'Before Automation (Manual)', 'After Automation (System)'],
               [[r.get('feature',''), r.get('before',''), r.get('after','')] for r in s3.get('table', [])])
    add_gap(doc)

    # S4
    add_heading(doc, 4, 'Business Use Cases')
    for uc in s.get('s4_usecases', []):
        add_bold_bullet(doc, uc.get('label',''), uc.get('description',''))
    add_gap(doc)

    # S5
    add_heading(doc, 5, 'Business Impact')
    make_table(doc, [1.5, 3.0, 2.0],
               ['Impact Area', 'Description', 'Expected Benefit'],
               [[r.get('area',''), r.get('description',''), r.get('benefit','')] for r in s.get('s5_impact', [])])
    add_gap(doc)

    # S6
    s6 = s.get('s6_architecture', {})
    add_heading(doc, 6, 'System Architecture')
    add_body(doc, s6.get('pipeline', ''))
    make_table(doc, [2.5, 4.0], ['Component', 'Function'],
               [[r.get('component',''), r.get('function','')] for r in s6.get('components', [])])
    add_gap(doc)

    # S7
    s7 = s.get('s7_overview', {})
    add_heading(doc, 7, 'Solution Overview & How the System Works')
    add_body(doc, s7.get('paragraph', ''))
    add_subhead(doc, 'Integrated Tools:')
    for t in s7.get('tools', []): add_bullet(doc, t)
    add_subhead(doc, 'Step-by-Step Workflow:')
    for step in s7.get('steps', []): add_numbered(doc, step)
    add_gap(doc)

    # S8
    s8 = s.get('s8_credentials', {})
    add_heading(doc, 8, 'Workflow API & Credential Cost Summary')
    add_body(doc, s8.get('intro', ''))
    make_table(doc, [1.4, 1.9, 1.8, 1.4],
               ['Credential Type', 'Data Needed from Client', 'Used In Node', 'Pricing'],
               [[r.get('type',''), r.get('dataNeeded',''), r.get('usedIn',''), r.get('pricing','')] for r in s8.get('table', [])])
    for b in s8.get('costBullets', []): add_bullet(doc, b)
    p_d = doc.add_paragraph()
    p_d.paragraph_format.space_before = Pt(6)
    r_d = p_d.add_run(str(s8.get('disclaimer', '')))
    r_d.italic = True
    fmt(r_d, italic=True, size=9)
    add_gap(doc)

    # S9
    add_heading(doc, 9, 'Access Details')
    make_table(doc, [1.6, 3.2, 1.7],
               ['Access Type', 'Application URL / Path', 'Credentials / Notes'],
               [[r.get('accessType',''), r.get('urlPath',''), r.get('notes','')] for r in s.get('s9_access', [])])
    add_gap(doc)

    # S10
    s10 = s.get('s10_config', {})
    add_heading(doc, 10, 'Configuration Guide & Installation Steps')
    add_subhead(doc, 'Prerequisites:')
    for p_item in s10.get('prerequisites', []): add_bullet(doc, p_item)
    for step in s10.get('steps', []):
        add_subhead(doc, step.get('title', ''))
        if step.get('table'):
            make_table(doc, [3.25, 3.25], ['Credential', 'Where to Set It'],
                       [[r.get('credential',''), r.get('where','')] for r in step['table']])
        for item in step.get('items', []): add_bullet(doc, item)
    add_gap(doc)

    # S11
    add_heading(doc, 11, 'Input Details')
    make_table(doc, [1.3, 2.3, 1.7, 1.2],
               ['Input Name', 'Description', 'Format / Source', 'Frequency'],
               [[r.get('name',''), r.get('description',''), r.get('format',''), r.get('frequency','')] for r in s.get('s11_inputs', [])])
    add_gap(doc)

    # S12
    s12 = s.get('s12_outputs', {})
    add_heading(doc, 12, 'Output Details')
    make_table(doc, [1.8, 2.8, 1.9],
               ['Output Name', 'Description', 'Format / Destination'],
               [[r.get('name',''), r.get('description',''), r.get('destination','')] for r in s12.get('table', [])])
    add_body(doc, s12.get('example', ''))
    add_gap(doc)

    # S13
    add_heading(doc, 13, 'Walkthrough & Training Material')
    make_table(doc, [1.6, 3.4, 1.5],
               ['Material Type', 'Link / Location', 'Notes'],
               [[r.get('type',''), r.get('link',''), r.get('notes','')] for r in s.get('s13_training', [])])
    add_gap(doc)

    # S14
    add_heading(doc, 14, 'Troubleshooting Guide')
    make_table(doc, [1.8, 2.5, 2.2],
               ['Issue', 'Symptoms', 'Solution'],
               [[r.get('issue',''), r.get('symptoms',''), r.get('solution','')] for r in s.get('s14_troubleshooting', [])])
    add_gap(doc)

    # S15
    s15 = s.get('s15_performance', {})
    add_heading(doc, 15, 'Performance Metrics')
    make_table(doc, [2.17, 2.17, 2.16],
               ['Metric', 'Target', 'Typical'],
               [[r.get('metric',''), r.get('target',''), r.get('typical','')] for r in s15.get('table', [])])
    add_subhead(doc, 'Success Rates:')
    for b in s15.get('successRates', []): add_bullet(doc, b)
    add_gap(doc)

    # S16
    add_heading(doc, 16, 'Limitations of the Solution')
    make_table(doc, [1.8, 2.5, 2.2],
               ['Limitation / Constraint', 'Description', 'Possible Future Enhancement'],
               [[r.get('limitation',''), r.get('description',''), r.get('enhancement','')] for r in s.get('s16_limitations', [])])
    add_gap(doc)

    # S17
    add_heading(doc, 17, 'Steps to View or Import Data')
    for item in s.get('s17_import', []):
        add_subhead(doc, item.get('step', ''))
        for sub in item.get('sub', []): add_bullet(doc, sub)

    # Save to buffer
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

# ── Routes ────────────────────────────────────────────────────────────────────
@app.route('/health', methods=['GET'])
def health():
    return jsonify({'status': 'ok'})

@app.route('/build-docx', methods=['POST'])
def build_docx_route():
    try:
        payload = request.get_json(force=True)
        if not payload:
            return jsonify({'error': 'No JSON body received'}), 400
        if 'structured' not in payload:
            return jsonify({'error': 'Missing structured key in payload'}), 400

        buf = build_docx(payload)
        file_name = payload.get('fileName', 'Filled_Document.docx')

        return send_file(
            buf,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=file_name
        )
    except Exception as e:
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port)
