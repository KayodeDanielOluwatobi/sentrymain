import os
import re
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from PIL import Image

# -------------------------------------------------------------
# XML HELPERS
# -------------------------------------------------------------
def set_page_numbering(section, fmt="decimal", start=None):
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:fmt"), fmt)
    if start is not None:
        pgNumType.set(qn("w:start"), str(start))

def add_page_number(run):
    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), "PAGE")
    run._r.append(fldSimple)

def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'  <w:top w:w="{top}" w:type="dxa"/>'
        f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'  <w:left w:w="{left}" w:type="dxa"/>'
        f'  <w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)

def set_cell_shading(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{color_hex}"/>')
    tcPr.append(shd)

def set_table_borders(table, top_sz="12", bottom_sz="12"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{top_sz}" w:space="0" w:color="000000"/>'
        f'  <w:bottom w:val="single" w:sz="{bottom_sz}" w:space="0" w:color="000000"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideH w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def set_cell_border_bottom(cell, sz="8", color="000000"):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)

def set_box_borders(table, border_color="D2D2D2", fill_color="F8F8F8"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'  <w:right w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'  <w:insideH w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)
    for row in table.rows:
        for cell in row.cells:
            set_cell_shading(cell, fill_color)

# -------------------------------------------------------------
# CITATIONS & LABELS
# -------------------------------------------------------------
CITATIONS = {
    'aliyu2013': 'Aliyu et al., 2013',
    'ashton2009': 'Ashton, 2009',
    'dini2024': 'Dini and Ria, 2024',
    'divya2009': 'Divya and Ostergaard, 2009',
    'dzahir2023': 'Dzahir and Chia, 2023',
    'espressif2024': 'Espressif Systems, 2024',
    'expodocs2024': 'Expo, 2024',
    'firebasedocs2024': 'Firebase, 2024',
    'fraunhofer2022': 'Fraunhofer, 2022',
    'hannan2017': 'Hannan et al., 2017',
    'ijcrt2025': 'IJCRT, 2025',
    'ijpeds2023': 'IJPEDS, 2023',
    'kit2024': 'KIT, 2024',
    'nitta2015': 'Nitta et al., 2015',
    'oasis2019': 'OASIS, 2019',
    'omar2014': 'Omar et al., 2014',
    'pillet2025': 'Pillet et al., 2025',
    'piller2001': 'Piller et al., 2001',
    'rashid2014': 'Rashid, 2014',
}

LABEL_MAP = {
    # Equations
    'eq:pac': '3.1',
    'eq:pdc': '3.2',
    'eq:idc_max': '3.3',
    'eq:idc_nom': '3.4',
    'eq:ampacity': '3.5',
    'eq:rcable': '3.6',
    'eq:vdrop': '3.7',
    'eq:pvdrop': '3.8',
    'eq:ploss': '3.9',
    'eq:celldv': '3.10',
    'eq:cell_delta': '3.11',
    'eq:cap_test_avg': '4.1',
    # Figures
    'fig:sysarch': '3.1',
    'fig:cells_purchased': '3.2',
    'fig:spacers': '3.3',
    'fig:compression_hardware': '3.4',
    'fig:plate_drawing': '3.4a',
    'fig:compression_parts': '3.4b',
    'fig:assembly_sequence': '3.5',
    'fig:cells_assembled': '3.5a',
    'fig:assembly_progress': '3.5b',
    'fig:jkbms': '3.6',
    'fig:bms_integration': '3.7',
    'fig:bms_wired': '3.7a',
    'fig:pack_cased': '3.7b',
    'fig:bms_settings': '3.8',
    'fig:inverter_rear': '3.9',
    'fig:bms_charging': '3.10',
    'fig:bms_status': '3.11',
    'fig:relay_sensors': '3.12',
    'fig:relay_module': '3.12a',
    'fig:sensors_relay': '3.12b',
    'fig:buck': '3.13',
    'fig:tft_pages_1': '3.14',
    'fig:tft_splash': '3.14a',
    'fig:tft_p1': '3.14b',
    'fig:tft_p2': '3.14c',
    'fig:tft_pages_2': '3.15',
    'fig:tft_p3': '3.15a',
    'fig:tft_p4': '3.15b',
    'fig:app_screens': '3.16',
    'fig:app_battery': '3.16a',
    'fig:app_energy': '3.16b',
    'fig:app_diag': '3.16c',
    'fig:hist_charts': '3.17',
    'fig:hist_voltage': '3.17a',
    'fig:hist_cells': '3.17b',
    'fig:controller_assembly': '3.18',
    'fig:controller_overview': '3.18a',
    'fig:controller_wired': '3.18b',
    'fig:controller_complete': '3.19',
    'fig:final_packaging': '3.20',
    'fig:packaging_exterior_1': '3.20a',
    'fig:packaging_exterior_2': '3.20b',
    'fig:pzem_setup': '3.21',
    'fig:pzem_wiring': '3.21a',
    'fig:pzem_back': '3.21b',
    'fig:pzem_results': '4.1',
    'fig:pzem_read_70': '4.1a',
    'fig:pzem_read_0': '4.1b',
    # Tables
    'tab:litoverview': '2.1',
    'tab:litgaps': '2.2',
    'tab:bmsconfig': '3.1',
    'tab:inverterspec': '3.2',
    'tab:esp1pins': '3.3',
    'tab:esp2pins': '3.4',
    'tab:bmsbytes': '3.5',
    'tab:priorities': '3.6',
    'tab:app_alarms': '3.7',
    'tab:bms_errors': '3.8',
    'tab:capacity_test': '4.1',
    'tab:parseddata': '4.2',
    'tab:sensoraccuracy': '4.3',
    'tab:shedresults': '4.4',
    'tab:latency': '4.5',
    # Listings
    'lst:uartjson': '3.2',
    'lst:acs758': '3.4',
    # Sections
    'sec:cablesizing': '3.2.3',
    'sec:bmscalib': '3.2.6',
}

# -------------------------------------------------------------
# IMAGE HANDLING
# -------------------------------------------------------------
RAW_IMG_DIR = "extracted_project"
PROC_IMG_DIR = "images_processed"

transforms = {
    'image of the lifepo4 battery purchased_.jpg': {'rotate': 90},
    'The 4 channel relay 1.jpg': {'rotate': 90},
    'The buck converter.jpg': {'rotate': 90, 'trim_pct': (0.35, 0, 0, 0)},
    'image of the assembled battery with BMS wire connections on it.jpg': {'rotate': 90},
    'The splash screen of the tft module 2.jpg': {'rotate': 270},
    'Tft screen showing the first page of the carousel which contains the SOC, voltage, power and current_.jpg': {'rotate': 270},
    'The tft showing the second screen of the carousel showing the temperatures, min and max voltage cell.jpg': {'rotate': 270},
    'The tft screen showing individual voltage LS of the 4 cells.jpg': {'rotate': 270},
    'The tft showing the third carousel showing the load prioritization_.jpg': {'rotate': 270, 'trim_pct': (0, 0, 0.25, 0)},
    'controller.jpg': {'rotate': 90},
    'A pic of the whole component sitting in the enclosure with jumper wires connection 1.jpg': {'rotate': 90},
    'A pic of the whole component sitting in the enclosure 2.jpg': {'rotate': 90},
    'packaged_box_exterior_1.jpg': {'rotate': 270},
    'packaged_box_exterior_2.jpg': {},
}

def get_image_path(fn):
    if not fn:
        return None
    fn = fn.strip()
    proc_p = os.path.join(PROC_IMG_DIR, fn)
    raw_p = os.path.join(RAW_IMG_DIR, fn)
    
    if os.path.exists(proc_p):
        return proc_p
    elif os.path.exists(raw_p):
        if fn in transforms:
            t = transforms[fn]
            try:
                im = Image.open(raw_p)
                if 'trim_pct' in t:
                    w, h = im.size
                    l, top, r, b = t['trim_pct']
                    im = im.crop((int(w * l), int(h * top), int(w * (1 - r)), int(h * (1 - b))))
                if 'rotate' in t:
                    im = im.rotate(t['rotate'], expand=True)
                im.save(proc_p)
                return proc_p
            except Exception as e:
                print(f"Error processing image {fn}: {e}")
                return raw_p
        return raw_p
    return None

# -------------------------------------------------------------
# TABLE PARSER
# -------------------------------------------------------------
def parse_latex_table(raw_latex):
    m_cap = re.search(r'\\caption\{(.*?)\}', raw_latex, re.DOTALL)
    caption = m_cap.group(1).replace('\n', ' ').strip() if m_cap else ""
    m_lbl = re.search(r'\\label\{(.*?)\}', raw_latex)
    label = m_lbl.group(1).strip() if m_lbl else ""
    
    headers = []
    data_rows = []
    
    if r'\endfirsthead' in raw_latex:
        # Longtable
        m_hdr = re.search(r'\\toprule(.*?)\\midrule.*?\\endfirsthead', raw_latex, re.DOTALL)
        if m_hdr:
            hdr_str = m_hdr.group(1).strip()
            hdr_str = re.sub(r'\\\\\s*$', '', hdr_str)
            tokens = re.split(r'(?<!\\)&', hdr_str)
            headers = [t.strip().replace(r'\&', '&') for t in tokens if t.strip()]
            
        m_body = re.search(r'\\endlastfoot(.*?)\\end\{longtable\}', raw_latex, re.DOTALL)
        if m_body:
            body_str = m_body.group(1).strip()
            for r in body_str.split(r'\\'):
                r_clean = r.strip()
                r_clean = re.sub(r'\\(toprule|midrule|bottomrule|hline)', '', r_clean).strip()
                if not r_clean or r_clean.startswith('%'):
                    continue
                tokens = re.split(r'(?<!\\)&', r_clean)
                cells = [t.strip().replace(r'\&', '&') for t in tokens]
                if any(cells):
                    data_rows.append(cells)
    else:
        # Standard tabular
        m_body = re.search(r'\\begin\{tabular\}(?:\{.*?\})?(.*?)\\end\{tabular\}', raw_latex, re.DOTALL)
        if m_body:
            body = m_body.group(1)
            raw_rows = body.split(r'\\')
            all_rows = []
            for r in raw_rows:
                r_clean = r.strip()
                r_clean = re.sub(r'\\(toprule|midrule|bottomrule|hline)', '', r_clean).strip()
                if not r_clean or r_clean.startswith('%'):
                    continue
                tokens = re.split(r'(?<!\\)&', r_clean)
                cells = [t.strip().replace(r'\&', '&') for t in tokens]
                if any(cells):
                    all_rows.append(cells)
            if all_rows:
                headers = all_rows[0]
                data_rows = all_rows[1:]
                
    return caption, label, headers, data_rows

# -------------------------------------------------------------
# LATEX TEXT CLEANING & RUN BUILDING
# -------------------------------------------------------------
def clean_latex_macros(text):
    if not text:
        return ""
    # Citations
    text = re.sub(r'\\citep\{([^}]+)\}', lambda m: '(' + '; '.join([CITATIONS.get(k.strip(), k.strip()) for k in m.group(1).split(',')]) + ')', text)
    text = re.sub(r'\\citet\{([^}]+)\}', lambda m: ', '.join([CITATIONS.get(k.strip(), k.strip()) for k in m.group(1).split(',')]), text)
    text = re.sub(r'\\cite\{([^}]+)\}', lambda m: '(' + '; '.join([CITATIONS.get(k.strip(), k.strip()) for k in m.group(1).split(',')]) + ')', text)

    # Cross refs
    text = re.sub(r'\\eqref\{([^}]+)\}', lambda m: f"({LABEL_MAP.get(m.group(1), m.group(1))})", text)
    text = re.sub(r'\\ref\{([^}]+)\}', lambda m: LABEL_MAP.get(m.group(1), m.group(1)), text)

    # Quotes and dashes
    text = text.replace("``", '"').replace("''", '"').replace("`", "'")
    text = text.replace("---", "—").replace("--", "–")
    text = text.replace("~", " ")

    # Escaped symbols
    text = text.replace(r'\%', '%').replace(r'\&', '&').replace(r'\_', '_').replace(r'\#', '#').replace(r'\$', '$')
    return text

def add_math_run(p, math_str, font_name="Times New Roman", font_size=12, italic=True):
    math_str = math_str.strip()
    repl = [
        (r'\text{LiFePO}_4', 'LiFePO₄'),
        (r'\text{LiFePO}\textsubscript{4}', 'LiFePO₄'),
        (r'\textsubscript{4}', '₄'),
        (r'\textsuperscript{2}', '²'),
        (r'^{\circ}\text{C}', '°C'),
        (r'^{\circ}\text{C}', '°C'),
        (r'^{\circ}', '°'),
        (r'\Delta', 'Δ'),
        (r'\Omega', 'Ω'),
        (r'\phi', 'φ'),
        (r'\mu', 'μ'),
        (r'\eta', 'η'),
        (r'\rho', 'ρ'),
        (r'\approx', '≈'),
        (r'\times', '×'),
        (r'\cdot', '·'),
        (r'\le', '≤'),
        (r'\leq', '≤'),
        (r'\ge', '≥'),
        (r'\geq', '≥'),
        (r'\neq', '≠'),
        (r'\pm', '±'),
        (r'\,', ' '),
        (r'\quad', '    '),
        (r'\qquad', '        '),
    ]
    for k, v in repl:
        math_str = math_str.replace(k, v)

    math_str = re.sub(r'\\text\{([^}]+)\}', r'\1', math_str)

    parts = re.split(r'(_\{[^}]+\}|\^\{[^}]+\}|_[0-9a-zA-Z]|\^[0-9a-zA-Z])', math_str)
    for part in parts:
        if not part:
            continue
        run = p.add_run()
        run.font.name = font_name
        run.font.size = Pt(font_size)
        if part.startswith('_{') and part.endswith('}'):
            run.text = part[2:-1]
            run.font.subscript = True
            run.font.italic = False
        elif part.startswith('^{') and part.endswith('}'):
            run.text = part[2:-1]
            run.font.superscript = True
            run.font.italic = False
        elif part.startswith('_') and len(part) == 2:
            run.text = part[1]
            run.font.subscript = True
            run.font.italic = False
        elif part.startswith('^') and len(part) == 2:
            run.text = part[1]
            run.font.superscript = True
            run.font.italic = False
        else:
            run.text = part
            run.font.italic = italic if re.search(r'[a-zA-Z]', part) else False

def add_formatted_text(p, text, default_font="Times New Roman", default_size=12, default_bold=False, default_italic=False, default_color=None):
    text = clean_latex_macros(text)
    
    token_pattern = re.compile(
        r'(\\textbf\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}|'
        r'\\textit\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}|'
        r'\\emph\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}|'
        r'\\texttt\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}|'
        r'\\textsubscript\{[^{}]*\}|'
        r'\\textsuperscript\{[^{}]*\}|'
        r'\\texorpdfstring\{([^}]+)\}\{[^}]*\}|'
        r'\$[^$]+\$)'
    )
    
    pos = 0
    for match in token_pattern.finditer(text):
        start, end = match.span()
        if start > pos:
            plain = text[pos:start]
            r = p.add_run(plain)
            r.font.name = default_font
            r.font.size = Pt(default_size)
            r.font.bold = default_bold
            r.font.italic = default_italic
            if default_color:
                r.font.color.rgb = default_color

        tok = match.group(0)
        if tok.startswith(r'\texorpdfstring'):
            m_top = re.match(r'\\texorpdfstring\{([^}]+)\}', tok)
            inner = m_top.group(1) if m_top else ""
            add_formatted_text(p, inner, default_font=default_font, default_size=default_size, default_bold=default_bold, default_italic=default_italic, default_color=default_color)
        elif tok.startswith(r'\textbf{') and tok.endswith('}'):
            inner = tok[8:-1]
            add_formatted_text(p, inner, default_font=default_font, default_size=default_size, default_bold=True, default_italic=default_italic, default_color=default_color)
        elif tok.startswith(r'\textit{') and tok.endswith('}'):
            inner = tok[8:-1]
            add_formatted_text(p, inner, default_font=default_font, default_size=default_size, default_bold=default_bold, default_italic=True, default_color=default_color)
        elif tok.startswith(r'\emph{') and tok.endswith('}'):
            inner = tok[6:-1]
            add_formatted_text(p, inner, default_font=default_font, default_size=default_size, default_bold=default_bold, default_italic=True, default_color=default_color)
        elif tok.startswith(r'\texttt{') and tok.endswith('}'):
            inner = tok[8:-1]
            r = p.add_run(inner)
            r.font.name = "Consolas"
            r.font.size = Pt(default_size * 0.9)
            r.font.bold = default_bold
        elif tok.startswith(r'\textsubscript{') and tok.endswith('}'):
            inner = tok[15:-1]
            r = p.add_run(inner)
            r.font.name = default_font
            r.font.size = Pt(default_size)
            r.font.subscript = True
        elif tok.startswith(r'\textsuperscript{') and tok.endswith('}'):
            inner = tok[17:-1]
            r = p.add_run(inner)
            r.font.name = default_font
            r.font.size = Pt(default_size)
            r.font.superscript = True
        elif tok.startswith('$') and tok.endswith('$'):
            add_math_run(p, tok[1:-1], font_name=default_font, font_size=default_size, italic=True)

        pos = end

    if pos < len(text):
        plain = text[pos:]
        r = p.add_run(plain)
        r.font.name = default_font
        r.font.size = Pt(default_size)
        r.font.bold = default_bold
        r.font.italic = default_italic
        if default_color:
            r.font.color.rgb = default_color

print("docx_builder_helpers module ready.")
