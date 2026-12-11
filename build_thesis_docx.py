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

print("Starting build_thesis_docx.py...")

# Paths
LATEX_PATH = "report.tex"
RAW_IMG_DIR = "extracted_project"
PROC_IMG_DIR = "images_processed"
OUTPUT_DOCX = "Final_Year_Project_Report_Kayode_Daniel.docx"

os.makedirs(PROC_IMG_DIR, exist_ok=True)

# -------------------------------------------------------------
# IMAGE PREPROCESSING & ROTATION
# -------------------------------------------------------------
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
    fn = fn.strip()
    proc_p = os.path.join(PROC_IMG_DIR, fn)
    raw_p = os.path.join(RAW_IMG_DIR, fn)
    
    if os.path.exists(proc_p):
        return proc_p
    elif os.path.exists(raw_p):
        if fn in transforms:
            t = transforms[fn]
            im = Image.open(raw_p)
            if 'trim_pct' in t:
                w, h = im.size
                l, top, r, b = t['trim_pct']
                im = im.crop((int(w * l), int(h * top), int(w * (1 - r)), int(h * (1 - b))))
            if 'rotate' in t:
                im = im.rotate(t['rotate'], expand=True)
            im.save(proc_p)
            return proc_p
        return raw_p
    return None

# Pre-rotate all listed images
for k in transforms:
    get_image_path(k)

# -------------------------------------------------------------
# CITATION MAPPINGS
# -------------------------------------------------------------
citations = {
    'aliyu2013': 'Aliyu et al. (2013)',
    'ashton2009': 'Ashton (2009)',
    'dini2024': 'Dini and Ria (2024)',
    'divya2009': 'Divya and Ostergaard (2009)',
    'dzahir2023': 'Dzahir and Chia (2023)',
    'espressif2024': 'Espressif Systems (2024)',
    'expodocs2024': 'Expo (2024)',
    'firebasedocs2024': 'Firebase (2024)',
    'fraunhofer2022': 'Fraunhofer (2022)',
    'hannan2017': 'Hannan et al. (2017)',
    'ijcrt2025': 'IJCRT (2025)',
    'ijpeds2023': 'IJPEDS (2023)',
    'kit2024': 'KIT (2024)',
    'nitta2015': 'Nitta et al. (2015)',
    'oasis2019': 'OASIS (2019)',
    'omar2014': 'Omar et al. (2014)',
    'pillet2025': 'Pillet et al. (2025)',
    'piller2001': 'Piller et al. (2001)',
    'rashid2014': 'Rashid (2014)',
}

def format_citations(text):
    def replace_citep(m):
        keys = [k.strip() for k in m.group(1).split(',')]
        cits = [citations.get(k, k) for k in keys]
        return '(' + '; '.join(cits) + ')'

    def replace_citet(m):
        keys = [k.strip() for k in m.group(1).split(',')]
        cits = [citations.get(k, k) for k in keys]
        return ', '.join(cits)

    text = re.sub(r'\\citep\{([^}]+)\}', replace_citep, text)
    text = re.sub(r'\\citet\{([^}]+)\}', replace_citet, text)
    text = re.sub(r'\\cite\{([^}]+)\}', replace_citep, text)
    return text

print("Image preprocessing & citation mappings configured.")
