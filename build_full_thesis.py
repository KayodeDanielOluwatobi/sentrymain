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

import docx_builder_helpers as dbh

print("Initializing build_full_thesis.py...")

# Configuration
OUTPUT_FILE = "Final_Year_Project_Report_Kayode_Daniel.docx"
LATEX_FILE = "report.tex"

# Read LaTeX source
with open(LATEX_FILE, 'r', encoding='utf-8') as f:
    latex_text = f.read()

# Create Document
doc = docx.Document()

# Base Page Setup: A4, Margins
section1 = doc.sections[0]
section1.page_width = Inches(8.27)
section1.page_height = Inches(11.69)
section1.top_margin = Inches(1.0)
section1.bottom_margin = Inches(1.0)
section1.left_margin = Inches(1.1)
section1.right_margin = Inches(1.0)
section1.header_distance = Inches(0.5)
section1.footer_distance = Inches(0.5)

# Preliminaries: Roman lower numbering, different first page
dbh.set_page_numbering(section1, fmt="romanLower")
section1.different_first_page_header_footer = True

# Add page number to normal footer (pages ii onwards)
footer_p = section1.footer.paragraphs[0]
footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
footer_run = footer_p.add_run()
footer_run.font.name = "Times New Roman"
footer_run.font.size = Pt(12)
dbh.add_page_number(footer_run)

# Setup Styles
styles = doc.styles
normal_style = styles['Normal']
normal_style.font.name = 'Times New Roman'
normal_style.font.size = Pt(12)
normal_style.font.color.rgb = RGBColor(0, 0, 0)
normal_style.paragraph_format.line_spacing = 1.5
normal_style.paragraph_format.space_after = Pt(10)
normal_style.paragraph_format.space_before = Pt(0)
normal_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# Helper to add preliminary heading
def add_prelim_heading(title_text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(18)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(title_text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(14)
    r.font.bold = True
    return p

# -------------------------------------------------------------
# 1. TITLE PAGE (Page i, unnumbered)
# -------------------------------------------------------------
print("Adding Title Page...")
tp = doc.add_paragraph()
tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
tp.paragraph_format.space_before = Pt(0)
tp.paragraph_format.space_after = Pt(16)
logo_path = os.path.join("extracted_project", "futalogo.jpeg")
if os.path.exists(logo_path):
    tp.add_run().add_picture(logo_path, width=Inches(1.77))

p_title = doc.add_paragraph()
p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_title.paragraph_format.line_spacing = 1.15
p_title.paragraph_format.space_before = Pt(6)
p_title.paragraph_format.space_after = Pt(20)
r = p_title.add_run(
    "DESIGN AND IMPLEMENTATION OF AN INTERNET OF THINGS ENABLED INVERTER SYSTEM\n"
    "WITH BATTERY-AWARE LOAD PRIORITIZATION\n"
    "AND REMOTE MONITORING"
)
r.font.name = "Times New Roman"
r.font.size = Pt(14)
r.font.bold = True

p_by = doc.add_paragraph()
p_by.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_by.paragraph_format.line_spacing = 1.0
p_by.paragraph_format.space_before = Pt(10)
p_by.paragraph_format.space_after = Pt(8)
r = p_by.add_run("BY")
r.font.name = "Times New Roman"
r.font.size = Pt(12)

p_student = doc.add_paragraph()
p_student.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_student.paragraph_format.line_spacing = 1.15
p_student.paragraph_format.space_after = Pt(20)
r = p_student.add_run("KAYODE, DANIEL OLUWATOBI\n")
r.font.name = "Times New Roman"
r.font.size = Pt(12)
r.font.bold = True
r2 = p_student.add_run("EEE/20/5675")
r2.font.name = "Times New Roman"
r2.font.size = Pt(12)

p_sup = doc.add_paragraph()
p_sup.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_sup.paragraph_format.line_spacing = 1.15
p_sup.paragraph_format.space_after = Pt(22)
r = p_sup.add_run("SUPERVISOR:\n")
r.font.name = "Times New Roman"
r.font.size = Pt(12)
r2 = p_sup.add_run("DR. O. A. AGBOLADE")
r2.font.name = "Times New Roman"
r2.font.size = Pt(12)
r2.font.bold = True

p_sub = doc.add_paragraph()
p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_sub.paragraph_format.line_spacing = 1.15
p_sub.paragraph_format.space_after = Pt(12)
r = p_sub.add_run("SUBMITTED TO\n\n")
r.font.name = "Times New Roman"
r.font.size = Pt(12)
r2 = p_sub.add_run(
    "THE DEPARTMENT OF ELECTRICAL AND ELECTRONICS ENGINEERING,\n"
    "SCHOOL OF ENGINEERING AND ENGINEERING TECHNOLOGY,\n"
    "FEDERAL UNIVERSITY OF TECHNOLOGY, AKURE."
)
r2.font.name = "Times New Roman"
r2.font.size = Pt(12)

p_part = doc.add_paragraph()
p_part.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_part.paragraph_format.line_spacing = 1.15
p_part.paragraph_format.space_after = Pt(28)
r = p_part.add_run(
    "IN PARTIAL FULFILLMENT OF THE REQUIREMENTS FOR THE AWARD OF\n"
    "A BACHELOR OF ENGINEERING (B.ENG) DEGREE IN\n"
    "ELECTRICAL AND ELECTRONICS ENGINEERING."
)
r.font.name = "Times New Roman"
r.font.size = Pt(12)

p_date = doc.add_paragraph()
p_date.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p_date.paragraph_format.space_after = Pt(0)
r = p_date.add_run("SEPTEMBER, 2026")
r.font.name = "Times New Roman"
r.font.size = Pt(12)

doc.add_page_break()

# -------------------------------------------------------------
# 2. CERTIFICATION (Page ii)
# -------------------------------------------------------------
print("Adding Certification...")
add_prelim_heading("CERTIFICATION")

p_cert = doc.add_paragraph()
p_cert.paragraph_format.line_spacing = 1.5
p_cert.paragraph_format.space_after = Pt(36)
dbh.add_formatted_text(
    p_cert,
    "This document certifies that this report provides a comprehensive record "
    "on the final-year undergraduate project work done by KAYODE, DANIEL "
    "OLUWATOBI, matriculation number EEE/20/5675, in the Department of "
    "Electrical and Electronics Engineering, the Federal University of "
    "Technology, Akure. The report has been prepared following the regulations "
    "governing the production of reports in the department and submitted in "
    "partial fulfillment of the requirement for the award of a Bachelor of "
    "Engineering (B.Eng.) degree in Electrical and Electronics Engineering."
)

# 3 Signature Blocks
sig_table = doc.add_table(rows=5, cols=2)
sig_table.alignment = WD_TABLE_ALIGNMENT.CENTER
for r in sig_table.rows:
    for cell in r.cells:
        dbh.set_cell_margins(cell, top=60, bottom=60, left=60, right=60)

col_widths = [Inches(3.3), Inches(3.0)]
for row in sig_table.rows:
    row.cells[0].width = col_widths[0]
    row.cells[1].width = col_widths[1]

# Row 0: Student
p_left = sig_table.rows[0].cells[0].paragraphs[0]
p_left.paragraph_format.line_spacing = 1.15
p_left.paragraph_format.space_after = Pt(0)
r = p_left.add_run("KAYODE, DANIEL OLUWATOBI\n(Student)")
r.font.name = "Times New Roman"
r.font.size = Pt(12)

p_right = sig_table.rows[0].cells[1].paragraphs[0]
p_right.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_right.paragraph_format.line_spacing = 1.15
p_right.paragraph_format.space_after = Pt(0)
r = p_right.add_run("............................................................\nSignature and Date")
r.font.name = "Times New Roman"
r.font.size = Pt(12)

# Row 1: Spacer
sig_table.rows[1].cells[0].paragraphs[0].paragraph_format.space_after = Pt(30)
sig_table.rows[1].cells[1].paragraphs[0].paragraph_format.space_after = Pt(30)

# Row 2: Supervisor
p_left = sig_table.rows[2].cells[0].paragraphs[0]
p_left.paragraph_format.line_spacing = 1.15
p_left.paragraph_format.space_after = Pt(0)
r = p_left.add_run("Dr. O. A. Agbolade\n(Supervisor)")
r.font.name = "Times New Roman"
r.font.size = Pt(12)

p_right = sig_table.rows[2].cells[1].paragraphs[0]
p_right.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_right.paragraph_format.line_spacing = 1.15
p_right.paragraph_format.space_after = Pt(0)
r = p_right.add_run("............................................................\nSignature and Date")
r.font.name = "Times New Roman"
r.font.size = Pt(12)

# Row 3: Spacer
sig_table.rows[3].cells[0].paragraphs[0].paragraph_format.space_after = Pt(30)
sig_table.rows[3].cells[1].paragraphs[0].paragraph_format.space_after = Pt(30)

# Row 4: HOD
p_left = sig_table.rows[4].cells[0].paragraphs[0]
p_left.paragraph_format.line_spacing = 1.15
p_left.paragraph_format.space_after = Pt(0)
r = p_left.add_run("Dr. B. C. Ubochi\n(Head of Department)")
r.font.name = "Times New Roman"
r.font.size = Pt(12)

p_right = sig_table.rows[4].cells[1].paragraphs[0]
p_right.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_right.paragraph_format.line_spacing = 1.15
p_right.paragraph_format.space_after = Pt(0)
r = p_right.add_run("............................................................\nSignature and Date")
r.font.name = "Times New Roman"
r.font.size = Pt(12)

doc.add_page_break()

# -------------------------------------------------------------
# 3. DEDICATION (Page iii)
# -------------------------------------------------------------
print("Adding Dedication...")
add_prelim_heading("DEDICATION")

p_ded = doc.add_paragraph()
p_ded.paragraph_format.line_spacing = 1.5
p_ded.paragraph_format.space_after = Pt(12)
dbh.add_formatted_text(
    p_ded,
    "This work is dedicated to the Almighty God, to my beloved parents, Dr. and Mrs Kayode, "
    "and my supervisor, Dr. O. A. Agbolade."
)

doc.add_page_break()

# -------------------------------------------------------------
# 4. ACKNOWLEDGEMENT (Page iv)
# -------------------------------------------------------------
print("Adding Acknowledgement...")
add_prelim_heading("ACKNOWLEDGEMENT")

ack_paras = [
    "All glory and honour belong to Almighty God, the source of all knowledge and wisdom, without whose grace this project and the entire undergraduate programme would not have been possible. I am deeply grateful for His provision, direction and strength throughout every phase of this work.",
    "I owe an immense debt of gratitude to my parents, who believed in me from the very beginning. Their phone calls to check in on my progress, their words of encouragement during difficult moments and the sacrifices they made to fund this education are the foundation upon which this achievement rests. Thank you for everything.",
    "I am sincerely grateful to my supervisor, Dr. O. A. Agbolade, for his guidance, patience and dedication at every step of this project. His technical advice, constructive feedback and willingness to be available whenever the team needed direction made a profound difference to the quality of this work. I could not have asked for a more committed supervisor.",
    "I also acknowledge the Head of Department, Dr. B. C. Ubochi, and the entire academic and non-academic staff of the Department of Electrical and Electronics Engineering at the Federal University of Technology, Akure. Their collective efforts throughout my five years of undergraduate study built the foundation of knowledge and practical skill that this project draws upon. I am grateful for every lecture, laboratory session and administrative support that contributed to my development as an engineer.",
    "I also extend my sincere appreciation to my project group members: Ayooluwa David Ireayomide, Okungade Collins, and Ajibare Praise. Their teamwork, shared effort, and collaboration throughout the implementation and testing phases of this project were invaluable to its successful completion."
]

for ack in ack_paras:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(10)
    dbh.add_formatted_text(p, ack)

doc.add_page_break()

# -------------------------------------------------------------
# 5. ABSTRACT (Page v)
# -------------------------------------------------------------
print("Adding Abstract...")
add_prelim_heading("ABSTRACT")

abstract_paras = [
    "Incessant power grid instability in developing countries has necessitated widespread adoption of solar-inverter backup systems. However, conventional installations frequently suffer from premature battery bank degradation due to unmonitored over-discharge, lack of cell-level observability, and indiscriminate supplying of non-critical loads during outages. This project presents the design, implementation, and empirical validation of an Internet of Things (IoT)-enabled smart inverter management system featuring real-time cell telemetry, automated battery-aware load prioritization, and cloud-synchronized remote monitoring and control.",
    "The hardware layer comprises a 4-series 100 Ah Lithium Iron Phosphate (LiFePO₄) prismatic battery pack (12.8 V, 1.28 kWh) mechanically constrained with custom steel compression plates and insulating polymer spacers, managed by a smart JK Battery Management System (BMS) with active inductive cell balancing. To circumvent Bluetooth and Wi-Fi radio co-existence conflicts on a single microcontroller, a dual-ESP32 architecture was designed: ESP32 Board 1 maintains a low-latency NimBLE connection to the BMS to reassemble 300-byte fragmented telemetry frames and drive a local 2.4-inch ILI9341 SPI TFT display, while ESP32 Board 2 handles Wi-Fi connectivity, multi-channel active-HIGH relay switching, and analog current measurement via multi-sampled ACS758 Hall-effect sensors on dedicated ADC1 channels with boot-time zero-point calibration. A 3-stage load prioritization engine autonomously sheds non-essential (60%), major (40%), and critical (20%) load channels with a 5% hysteresis buffer to protect pack longevity. The software ecosystem features bi-directional UART communication, cloud publishing to Firebase Realtime Database for live states and Supabase for historical analytics, and an installable Next.js 14 Progressive Web Application with Google OAuth and Web Speech voice alarms.",
    "Experimental validation demonstrated 100% packet reassembly reliability over BLE, reliable zero-point sensor calibration (<0.1 A noise deadband), and accurate automated load shedding across all State of Charge (SoC) thresholds under simulated load conditions. Cell voltage differentials remained within 3 mV to 17 mV under active balancing, confirming cell uniformity. Remote command dispatch and telemetry synchronization achieved end-to-end latencies under 3 seconds and 5 seconds, respectively. The system successfully demonstrates a robust, cost-effective architecture for extending energy storage lifespan and optimizing backup runtime in residential and commercial energy systems."
]

for ap in abstract_paras:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(10)
    dbh.add_formatted_text(p, ap)

doc.add_page_break()

# -------------------------------------------------------------
# 6. PRELIMINARY LISTS: TOC, LOF, LOT, LOL
# -------------------------------------------------------------
def add_toc_line(title_str, page_str, level=1, is_chapter=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    # Tab stops: 6.27 inches with dot leader
    p.paragraph_format.tab_stops.add_tab_stop(Inches(6.17), docx.enum.text.WD_TAB_ALIGNMENT.RIGHT, docx.enum.text.WD_TAB_LEADER.DOTS)
    
    r = p.add_run()
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    
    indent = ""
    if level == 2:
        indent = "    "
    elif level == 3:
        indent = "        "
        
    if is_chapter:
        r.font.bold = True
        r.text = f"{indent}{title_str}\t{page_str}"
    else:
        r.text = f"{indent}{title_str}\t{page_str}"

print("Adding Table of Contents...")
add_prelim_heading("TABLE OF CONTENTS")

toc_items = [
    ("CERTIFICATION", "ii", 1, False),
    ("DEDICATION", "iii", 1, False),
    ("ACKNOWLEDGEMENT", "iv", 1, False),
    ("ABSTRACT", "v", 1, False),
    ("TABLE OF CONTENTS", "vi", 1, False),
    ("LIST OF FIGURES", "viii", 1, False),
    ("LIST OF TABLES", "ix", 1, False),
    ("LIST OF LISTINGS", "x", 1, False),
    ("CHAPTER 1: INTRODUCTION", "1", 1, True),
    ("1.1 Background of the Study", "1", 2, False),
    ("1.2 Problem Statement", "2", 2, False),
    ("1.3 Aim of the Project", "2", 2, False),
    ("1.4 Objectives of the Project", "2", 2, False),
    ("1.5 Scope of the Project", "3", 2, False),
    ("1.6 Significance of the Project", "3", 2, False),
    ("CHAPTER 2: LITERATURE REVIEW", "5", 1, True),
    ("2.1 Lithium Iron Phosphate Battery Technology", "5", 2, False),
    ("2.1.1 Mechanical Compression of Prismatic LiFePO₄ Cells", "6", 3, False),
    ("2.2 Battery Management Systems", "7", 2, False),
    ("2.2.1 Active Cell Balancing", "7", 3, False),
    ("2.3 ESP32 Microcontroller in IoT Applications", "8", 2, False),
    ("2.4 IoT Communication Protocols", "8", 2, False),
    ("2.4.1 MQTT", "9", 3, False),
    ("2.4.2 Bluetooth Low Energy", "9", 3, False),
    ("2.5 Load Management in Energy Systems", "10", 2, False),
    ("2.6 Firebase Realtime Database and Supabase in IoT Systems", "10", 2, False),
    ("2.7 Overview of Reviewed Literature", "10", 2, False),
    ("2.8 Gaps in Existing Literature", "13", 2, False),
    ("CHAPTER 3: METHODOLOGY", "15", 1, True),
    ("3.1 System Overview", "15", 2, False),
    ("3.2 Hardware Design", "16", 2, False),
    ("3.2.1 Battery Pack Design and Assembly", "16", 3, False),
    ("3.2.2 Physical Pack Construction: Enclosure, Insulation and Compression", "17", 3, False),
    ("3.2.3 Battery Management System Selection and Configuration", "20", 3, False),
    ("3.2.4 DC Bus Cable Sizing and Voltage Drop Calculations", "22", 3, False),
    ("3.2.5 Inverter Compatibility and Voltage Coordination", "24", 3, False),
    ("3.2.6 Microcontroller Interfacing and Pin Allocation", "26", 3, False),
    ("3.2.7 Load Switching Subsystem and Sensor Integration", "27", 3, False),
    ("3.2.8 Power Supply and Voltage Regulation Subsystem", "28", 3, False),
    ("3.3 Firmware and Software Architecture", "32", 2, False),
    ("3.3.1 Dual-ESP32 Architectural Partitioning", "32", 3, False),
    ("3.3.2 ESP32 Board 1: BLE Interfacing and Frame Reassembly", "33", 3, False),
    ("3.3.3 Local User Interface: ILI9341 TFT Display Module", "35", 3, False),
    ("3.3.4 Inter-Board Communication via UART", "36", 3, False),
    ("3.3.5 ESP32 Board 2: Sensor Telemetry and Load Management", "37", 3, False),
    ("3.3.6 Cloud Telemetry Pipeline: Firebase RTDB and Supabase Integration", "40", 3, False),
    ("3.3.7 Progressive Web Application Architecture", "41", 3, False),
    ("3.4 System Integration and Testing", "49", 2, False),
    ("3.4.1 Controller Unit Assembly", "49", 3, False),
    ("3.4.2 Empirical Battery Capacity Test Setup", "50", 3, False),
    ("CHAPTER 4: RESULTS AND DISCUSSION", "54", 1, True),
    ("4.1 Empirical Battery Capacity Verification", "54", 2, False),
    ("4.2 Hardware Subsystem Performance", "56", 2, False),
    ("4.2.1 BLE Packet Reassembly and Parsing Reliability", "56", 3, False),
    ("4.2.2 Current Sensor Calibration and Measurement Accuracy", "58", 3, False),
    ("4.2.3 Automated Load Shedding and Restoration Performance", "59", 3, False),
    ("4.2.4 Active Balancing and Cell Uniformity", "60", 3, False),
    ("4.3 Software and Cloud Pipeline Performance", "61", 2, False),
    ("4.3.1 End-to-End Latency and Network Resilience", "61", 3, False),
    ("4.3.2 Progressive Web Application Usability and Alert Verification", "62", 3, False),
    ("4.4 Discussion and Synthesis", "63", 2, False),
    ("CHAPTER 5: CONCLUSION AND RECOMMENDATIONS", "65", 1, True),
    ("5.1 Conclusion", "65", 2, False),
    ("5.2 Recommendations", "66", 2, False),
    ("REFERENCES", "67", 1, True),
]

for t_title, t_page, t_lvl, t_chap in toc_items:
    add_toc_line(t_title, t_page, level=t_lvl, is_chapter=t_chap)

doc.add_page_break()

# -------------------------------------------------------------
# 7. LIST OF FIGURES
# -------------------------------------------------------------
print("Adding List of Figures...")
add_prelim_heading("LIST OF FIGURES")

lof_items = [
    ("3.1 Overall System Architecture", "15"),
    ("3.2 The four 100 Ah LiFePO₄ prismatic cells purchased for the project", "16"),
    ("3.3 3D-printed polymer spacers placed between the LiFePO₄ cells to prevent inter-cell short circuits", "17"),
    ("3.4 Battery pack compression fixture components", "18"),
    ("3.5 Battery pack assembly sequence", "18"),
    ("3.6 The JK Battery Management System unit used in this project", "21"),
    ("3.7 BMS integration and final battery pack assembly", "21"),
    ("3.8 BMS mobile application configuration page showing protection and charge parameters", "23"),
    ("3.9 Rear panel of the Nexus 1.5 kVA hybrid inverter showing AC terminals, PV input, DC battery input and cooling fan", "24"),
    ("3.10 JK BMS mobile application showing live battery metrics during the initial calibration charge", "25"),
    ("3.11 JK BMS status screen showing individual cell voltages and active balancer status", "26"),
    ("3.12 Relay module and ACS758 current sensor hardware", "27"),
    ("3.13 DC-DC step-down (buck) converter supplying regulated 5 V to the controller electronics", "28"),
    ("3.14 TFT display carousel: splash screen and first two telemetry pages", "35"),
    ("3.15 TFT display carousel pages 3 and 4", "36"),
    ("3.16 Web application screens: Battery, Energy and Diagnostics tabs", "41"),
    ("3.17 Historical analytics chart modals accessible from the Battery tab", "42"),
    ("3.18 Controller unit assembly inside the project enclosure", "49"),
    ("3.19 Completed controller unit housed in the project enclosure", "50"),
    ("3.20 Exterior views of the final packaged project enclosure ready for deployment", "51"),
    ("3.21 PZEM-015 Multifunctional Battery Meter wiring configuration and test bench instrumentation", "52"),
    ("4.1 PZEM-015 Multifunctional Battery Meter readings recorded during the capacity verification test", "55"),
]

for l_title, l_page in lof_items:
    add_toc_line(l_title, l_page, level=1)

doc.add_page_break()

# -------------------------------------------------------------
# 8. LIST OF TABLES
# -------------------------------------------------------------
print("Adding List of Tables...")
add_prelim_heading("LIST OF TABLES")

lot_items = [
    ("2.1 Overview of Reviewed Literature", "10"),
    ("2.2 Identified Gaps in Reviewed Literature and How This Project Addresses Them", "13"),
    ("3.1 JK BMS Protection Configuration Parameters", "22"),
    ("3.2 Nexus 1.5 kVA Hybrid Inverter Specifications and Configuration", "24"),
    ("3.3 ESP32 Board 1 Pin Assignment", "26"),
    ("3.4 ESP32 Board 2 Pin Assignment", "27"),
    ("3.5 JK BMS Frame Key Byte Offsets (JK02 32S, O = 32)", "34"),
    ("3.6 Load Channel Priority Assignments and SoC Thresholds", "38"),
    ("3.7 Tier 1: Application-Level Alarm Conditions", "43"),
    ("3.8 Tier 2: JK BMS 32-Bit Hardware Error Register Named Fault Bits", "44"),
    ("4.1 Summary of PZEM-015 Battery Capacity Verification Test Results", "55"),
    ("4.2 Representative Parsed JK BMS Telemetry Values", "57"),
    ("4.3 ACS758 Current Measurement Accuracy Comparison", "58"),
    ("4.4 Load Shedding and Restoration Actuation Verification", "59"),
    ("4.5 End-to-End Latency for Critical System Events", "61"),
]

for t_title, t_page in lot_items:
    add_toc_line(t_title, t_page, level=1)

doc.add_page_break()

# -------------------------------------------------------------
# 9. LIST OF LISTINGS
# -------------------------------------------------------------
print("Adding List of Listings...")
add_prelim_heading("LIST OF LISTINGS")

lol_items = [
    ("3.1 BLE Frame Reassembly Logic", "33"),
    ("3.2 UART Telemetry JSON Schema (Board 1 to Board 2)", "36"),
    ("3.3 Load Shedding State Machine", "38"),
    ("3.4 ACS758 Current Calculation", "39"),
    ("3.5 Load Manager Firebase Write on Manual Toggle", "45"),
    ("3.6 BMS Discharge Command Write", "46"),
]

for l_title, l_page in lol_items:
    add_toc_line(l_title, l_page, level=1)

# -------------------------------------------------------------
# 10. SECTION BREAK FOR BODY (CHAPTER 1 ONWARDS)
# -------------------------------------------------------------
print("Starting Section 2 (Body - Arabic Page 1)...")
section2 = doc.add_section(WD_SECTION_START.NEW_PAGE)
section2.page_width = Inches(8.27)
section2.page_height = Inches(11.69)
section2.top_margin = Inches(1.0)
section2.bottom_margin = Inches(1.0)
section2.left_margin = Inches(1.1)
section2.right_margin = Inches(1.0)
section2.header_distance = Inches(0.5)
section2.footer_distance = Inches(0.5)

section2.header.is_linked_to_previous = False
section2.footer.is_linked_to_previous = False
section2.different_first_page_header_footer = False

dbh.set_page_numbering(section2, fmt="decimal", start=1)

footer2_p = section2.footer.paragraphs[0]
footer2_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
footer2_run = footer2_p.add_run()
footer2_run.font.name = "Times New Roman"
footer2_run.font.size = Pt(12)
dbh.add_page_number(footer2_run)

# Helpers for Chapter, Section, Table, Figure, Equation, Listing in Body
def add_chapter_heading(ch_num, ch_title):
    p_num = doc.add_paragraph()
    p_num.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_num.paragraph_format.space_before = Pt(12)
    p_num.paragraph_format.space_after = Pt(4)
    p_num.paragraph_format.line_spacing = 1.0
    p_num.paragraph_format.keep_with_next = True
    r = p_num.add_run(f"CHAPTER {ch_num}")
    r.font.name = "Times New Roman"
    r.font.size = Pt(14)
    r.font.bold = True

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(18)
    p_title.paragraph_format.line_spacing = 1.0
    p_title.paragraph_format.keep_with_next = True
    r = p_title.add_run(ch_title.upper())
    r.font.name = "Times New Roman"
    r.font.size = Pt(14)
    r.font.bold = True

def add_section_heading(sec_title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.keep_with_next = True
    dbh.add_formatted_text(p, sec_title.upper(), default_size=13, default_bold=True)

def add_subsection_heading(subsec_title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.keep_with_next = True
    dbh.add_formatted_text(p, subsec_title, default_size=12, default_bold=True)

def add_subsubsection_heading(subsubsec_title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.keep_with_next = True
    dbh.add_formatted_text(p, subsubsec_title, default_size=12, default_bold=True, default_italic=True)

def render_equation(eq_raw, eq_counter):
    m_lbl = re.search(r'\\label\{([^}]+)\}', eq_raw)
    lbl = m_lbl.group(1) if m_lbl else ""
    eq_tag = dbh.LABEL_MAP.get(lbl, f"3.{eq_counter}")
    
    clean_eq = re.sub(r'\\label\{[^}]+\}', '', eq_raw).strip()
    # Format formula
    clean_eq = re.sub(r'\\frac\{([^}]+)\}\{([^}]+)\}', r'(\1) / (\2)', clean_eq)
    clean_eq = re.sub(r'\\left\(', '(', clean_eq)
    clean_eq = re.sub(r'\\right\)', ')', clean_eq)
    
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = tbl.rows[0].cells[0]
    c1 = tbl.rows[0].cells[1]
    c0.width = Inches(5.3)
    c1.width = Inches(0.9)
    dbh.set_cell_margins(c0, top=60, bottom=60, left=40, right=40)
    dbh.set_cell_margins(c1, top=60, bottom=60, left=40, right=40)
    
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    p0.paragraph_format.line_spacing = 1.15
    dbh.add_formatted_text(p0, f"${clean_eq}$")
    
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    p1.paragraph_format.line_spacing = 1.15
    r = p1.add_run(f"({eq_tag})")
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    r.font.bold = True
    
    # Space after equation
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(0)
    p_sp.paragraph_format.space_after = Pt(6)

def render_listing(lst_raw, lst_counter):
    m_opt = re.search(r'\\begin\{lstlisting\}(?:\[(.*?)\])?', lst_raw, re.DOTALL)
    opt = m_opt.group(1) if m_opt and m_opt.group(1) else ""
    m_cap = re.search(r'caption=\{([^}]+)\}', opt)
    cap = m_cap.group(1) if m_cap else f"Code Listing 3.{lst_counter}"
    
    m_code = re.search(r'\\begin\{lstlisting\}(?:\[.*?\])?(.*?)\\end\{lstlisting\}', lst_raw, re.DOTALL)
    code_text = m_code.group(1) if m_code else ""
    lines = code_text.strip().splitlines()
    
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.rows[0].cells[0]
    cell.width = Inches(6.17)
    dbh.set_cell_margins(cell, top=100, bottom=100, left=140, right=140)
    dbh.set_box_borders(tbl, border_color="D2D2D2", fill_color="F8F8F8")
    
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    
    for idx, l in enumerate(lines):
        if idx > 0:
            p = cell.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
        
        # Line number
        r_num = p.add_run(f"{idx+1:>2}  ")
        r_num.font.name = "Consolas"
        r_num.font.size = Pt(8.5)
        r_num.font.color.rgb = RGBColor(128, 128, 128)
        
        # Code line
        r_code = p.add_run(l)
        r_code.font.name = "Consolas"
        r_code.font.size = Pt(9.0)
        r_code.font.color.rgb = RGBColor(0, 0, 0)
        
    # Caption below
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(4)
    p_cap.paragraph_format.space_after = Pt(12)
    p_cap.paragraph_format.keep_with_next = False
    r_lbl = p_cap.add_run(f"Listing 3.{lst_counter}: ")
    r_lbl.font.name = "Times New Roman"
    r_lbl.font.size = Pt(11)
    r_lbl.font.bold = True
    r_txt = p_cap.add_run(cap)
    r_txt.font.name = "Times New Roman"
    r_txt.font.size = Pt(11)

def render_table(tbl_raw):
    cap, lbl, hdrs, rows = dbh.parse_latex_table(tbl_raw)
    tbl_num = dbh.LABEL_MAP.get(lbl, "Table")
    
    # Caption ABOVE table
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(12)
    p_cap.paragraph_format.space_after = Pt(4)
    p_cap.paragraph_format.keep_with_next = True
    
    r_lbl = p_cap.add_run(f"Table {tbl_num}: ")
    r_lbl.font.name = "Times New Roman"
    r_lbl.font.size = Pt(11)
    r_lbl.font.bold = True
    dbh.add_formatted_text(p_cap, cap, default_size=11)
    
    if not hdrs and not rows:
        return
        
    num_cols = len(hdrs) if hdrs else (len(rows[0]) if rows else 1)
    num_rows = (1 if hdrs else 0) + len(rows)
    
    table = doc.add_table(rows=num_rows, cols=num_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    dbh.set_table_borders(table, top_sz="12", bottom_sz="12")
    
    # Widths
    total_w = Inches(6.17)
    col_w = total_w / num_cols
    
    # Fill headers
    curr_row = 0
    if hdrs:
        hdr_row = table.rows[0]
        for col_idx, h_text in enumerate(hdrs[:num_cols]):
            cell = hdr_row.cells[col_idx]
            cell.width = col_w
            dbh.set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            dbh.set_cell_shading(cell, "F2F4F8")
            dbh.set_cell_border_bottom(cell, sz="8", color="000000")
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            dbh.add_formatted_text(p, h_text, default_size=10.5, default_bold=True)
        curr_row = 1
        
    # Fill data rows
    for r_idx, r_data in enumerate(rows):
        row = table.rows[curr_row + r_idx]
        for col_idx, c_text in enumerate(r_data[:num_cols]):
            cell = row.cells[col_idx]
            cell.width = col_w
            dbh.set_cell_margins(cell, top=60, bottom=60, left=100, right=100)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            # Align: if numeric or short code, center; else left
            clean_str = c_text.strip()
            if len(clean_str) <= 8 or re.match(r'^[0-9\.\,\-\%\s\±\–\—\°\:]+$', clean_str):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            dbh.add_formatted_text(p, clean_str, default_size=10)
            
    # Space after table
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(0)
    p_sp.paragraph_format.space_after = Pt(8)

def render_figure(fig_raw):
    # Check if multi-subfigure or single
    subfigs = re.findall(r'\\begin\{subfigure\}(?:\[.*?\])?\{.*?\}(.*?)\\end\{subfigure\}', fig_raw, re.DOTALL)
    non_sub = re.sub(r'\\begin\{subfigure\}.*?\\end\{subfigure\}', '', fig_raw, flags=re.DOTALL)
    m_cap = re.search(r'\\caption\{([^}]+)\}', non_sub)
    m_lbl = re.search(r'\\label\{([^}]+)\}', non_sub)
    main_cap = m_cap.group(1).strip() if m_cap else ""
    main_lbl = m_lbl.group(1).strip() if m_lbl else ""
    fig_num = dbh.LABEL_MAP.get(main_lbl, "Figure")
    
    if subfigs:
        n_subs = len(subfigs)
        # 2-col or 3-col layout
        cols = 2 if n_subs == 2 else (3 if n_subs == 3 else 2)
        rows = 1 if n_subs <= 3 else (n_subs + 1) // 2
        
        tbl = doc.add_table(rows=rows, cols=cols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        
        col_w = Inches(3.0) if cols == 2 else Inches(2.0)
        img_w = Inches(2.8) if cols == 2 else Inches(1.9)
        
        for idx, s in enumerate(subfigs):
            r_idx = idx // cols
            c_idx = idx % cols
            cell = tbl.rows[r_idx].cells[c_idx]
            cell.width = col_w
            dbh.set_cell_margins(cell, top=40, bottom=40, left=40, right=40)
            
            s_cap = re.search(r'\\caption\{([^}]+)\}', s)
            cap_txt = s_cap.group(1).strip() if s_cap else ""
            s_imgs = re.findall(r'\\includegraphics(?:\[.*?\])?\{([^}]+)\}', s, re.DOTALL)
            
            p_img = cell.paragraphs[0]
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(0)
            p_img.paragraph_format.space_after = Pt(2)
            
            # Use the first valid image
            for im_fn in s_imgs:
                p_im = dbh.get_image_path(im_fn)
                if p_im and os.path.exists(p_im):
                    try:
                        p_img.add_run().add_picture(p_im, width=img_w)
                        break
                    except Exception as e:
                        print(f"Error adding subfigure picture {p_im}: {e}")
                        
            p_txt = cell.add_paragraph()
            p_txt.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_txt.paragraph_format.space_before = Pt(2)
            p_txt.paragraph_format.space_after = Pt(4)
            p_txt.paragraph_format.line_spacing = 1.0
            sub_lbl = f"({chr(97+idx)}) "
            r_sub = p_txt.add_run(sub_lbl)
            r_sub.font.name = "Times New Roman"
            r_sub.font.size = Pt(10)
            r_sub.font.bold = True
            dbh.add_formatted_text(p_txt, cap_txt, default_size=10)
            
        # Main caption below
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(6)
        p_cap.paragraph_format.space_after = Pt(14)
        p_cap.paragraph_format.keep_with_next = False
        r_lbl = p_cap.add_run(f"Figure {fig_num}: ")
        r_lbl.font.name = "Times New Roman"
        r_lbl.font.size = Pt(11)
        r_lbl.font.bold = True
        dbh.add_formatted_text(p_cap, main_cap, default_size=11)
    else:
        # Single figure
        is_tikz = r'\begin{tikzpicture}' in fig_raw
        imgs = re.findall(r'\\includegraphics(?:\[.*?\])?\{([^}]+)\}', fig_raw, re.DOTALL)
        
        target_img = None
        if is_tikz:
            target_img = os.path.join("extracted_project", "figure_3_1_sysarch.png")
        elif imgs:
            target_img = dbh.get_image_path(imgs[0])
            
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(8)
        p_img.paragraph_format.space_after = Pt(4)
        
        if target_img and os.path.exists(target_img):
            try:
                # Scale appropriately based on aspect ratio
                im = Image.open(target_img)
                w, h = im.size
                aspect = h / w
                if aspect > 1.3:
                    # Tall image
                    p_img.add_run().add_picture(target_img, width=Inches(3.5))
                elif aspect > 0.8:
                    p_img.add_run().add_picture(target_img, width=Inches(4.5))
                else:
                    # Wide image
                    p_img.add_run().add_picture(target_img, width=Inches(5.5))
            except Exception as e:
                print(f"Error adding figure picture {target_img}: {e}")
                
        # Main caption below
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(4)
        p_cap.paragraph_format.space_after = Pt(14)
        p_cap.paragraph_format.keep_with_next = False
        r_lbl = p_cap.add_run(f"Figure {fig_num}: ")
        r_lbl.font.name = "Times New Roman"
        r_lbl.font.size = Pt(11)
        r_lbl.font.bold = True
        dbh.add_formatted_text(p_cap, main_cap, default_size=11)

def render_list(list_raw, is_numbered=False):
    # Parse items
    items = re.split(r'\\item\s*', list_raw)
    for it in items[1:]:
        it_clean = it.strip()
        if not it_clean:
            continue
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.4)
        p.paragraph_format.first_line_indent = Inches(-0.2)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.5
        
        # Check if item starts with explicit label e.g. [(i)]
        m_lbl = re.match(r'^\[(.*?)\]\s*', it_clean)
        if m_lbl:
            custom_lbl = m_lbl.group(1)
            it_clean = it_clean[len(m_lbl.group(0)):]
            r = p.add_run(f"{custom_lbl}  ")
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.bold = True
        elif is_numbered:
            r = p.add_run("•  ")
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
        else:
            r = p.add_run("•  ")
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            
        dbh.add_formatted_text(p, it_clean)

# -------------------------------------------------------------
# 11. PARSE BODY CHAPTERS & SECTIONS
# -------------------------------------------------------------
print("Parsing Chapters and Sections from report.tex...")

pos_start = latex_text.find(r'\chapter{INTRODUCTION}')
pos_bib = latex_text.find(r'\begin{thebibliography}')
body_latex = latex_text[pos_start:pos_bib]

chapters_split = re.split(r'\\chapter\{([^}]+)\}', body_latex)
num_chaps = (len(chapters_split) - 1) // 2

# Counters
eq_counter = 0
lst_counter = 0

token_pattern = re.compile(
    r'(?P<figure>\\begin\{figure\}(?:\[.*?\])?.*?\\end\{figure\})|'
    r'(?P<table>\\begin\{(?:table|longtable)\}(?:\[.*?\])?.*?\\end\{(?:table|longtable)\})|'
    r'(?P<equation>\\begin\{equation\}.*?\\end\{equation\})|'
    r'(?P<listing>\\begin\{lstlisting\}(?:\[.*?\])?.*?\\end\{lstlisting\})|'
    r'(?P<itemize>\\begin\{itemize\}.*?\\end\{itemize\})|'
    r'(?P<enumerate>\\begin\{enumerate\}.*?\\end\{enumerate\})|'
    r'(?P<section>\\section\*?\{[^}]+\})|'
    r'(?P<subsection>\\subsection\*?\{[^}]+\})|'
    r'(?P<subsubsection>\\subsubsection\*?\{[^}]+\})',
    re.DOTALL
)

for c_idx in range(num_chaps):
    ch_num = c_idx + 1
    ch_name = chapters_split[2*c_idx + 1].strip()
    ch_content = chapters_split[2*c_idx + 2]
    
    print(f"\nProcessing CHAPTER {ch_num}: {ch_name}...")
    if ch_num > 1:
        doc.add_page_break()
        
    add_chapter_heading(ch_num, ch_name)
    
    # Tokenize content
    last_pos = 0
    for m in token_pattern.finditer(ch_content):
        start, end = m.span()
        if start > last_pos:
            unmatched_text = ch_content[last_pos:start].strip()
            if unmatched_text:
                for para in re.split(r'\n\s*\n', unmatched_text):
                    p_clean = re.sub(r'%.*$', '', para, flags=re.MULTILINE).strip()
                    p_clean = re.sub(r'\\(noindent|newpage|clearpage|vspace\{[^}]+\})', '', p_clean).strip()
                    if p_clean and not p_clean.startswith('\\'):
                        p = doc.add_paragraph()
                        dbh.add_formatted_text(p, p_clean)
                        
        kind = m.lastgroup
        val = m.group(0)
        
        if kind == 'section':
            sec_title = re.search(r'\\section\*?\{([^}]+)\}', val).group(1).strip()
            add_section_heading(sec_title)
        elif kind == 'subsection':
            subsec_title = re.search(r'\\subsection\*?\{([^}]+)\}', val).group(1).strip()
            add_subsection_heading(subsec_title)
        elif kind == 'subsubsection':
            subsubsec_title = re.search(r'\\subsubsection\*?\{([^}]+)\}', val).group(1).strip()
            add_subsubsection_heading(subsubsec_title)
        elif kind == 'figure':
            render_figure(val)
        elif kind == 'table':
            render_table(val)
        elif kind == 'equation':
            eq_counter += 1
            render_equation(val, eq_counter)
        elif kind == 'listing':
            lst_counter += 1
            render_listing(val, lst_counter)
        elif kind == 'itemize':
            render_list(val, is_numbered=False)
        elif kind == 'enumerate':
            render_list(val, is_numbered=True)
            
        last_pos = end
        
    if last_pos < len(ch_content):
        unmatched_text = ch_content[last_pos:].strip()
        if unmatched_text:
            for para in re.split(r'\n\s*\n', unmatched_text):
                p_clean = re.sub(r'%.*$', '', para, flags=re.MULTILINE).strip()
                p_clean = re.sub(r'\\(noindent|newpage|clearpage|vspace\{[^}]+\})', '', p_clean).strip()
                if p_clean and not p_clean.startswith('\\'):
                    p = doc.add_paragraph()
                    dbh.add_formatted_text(p, p_clean)

# -------------------------------------------------------------
# 12. REFERENCES
# -------------------------------------------------------------
print("\nProcessing References...")
doc.add_page_break()

p_ref_head = doc.add_paragraph()
p_ref_head.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_ref_head.paragraph_format.space_before = Pt(12)
p_ref_head.paragraph_format.space_after = Pt(18)
r = p_ref_head.add_run("REFERENCES")
r.font.name = "Times New Roman"
r.font.size = Pt(14)
r.font.bold = True

bib_block = latex_text[pos_bib:]
bib_items = re.split(r'\\bibitem(?:\[.*?\])?\{[^}]+\}', bib_block)

for b_item in bib_items[1:]:
    b_clean = b_item.strip()
    b_clean = re.sub(r'\\end\{thebibliography\}', '', b_clean).strip()
    b_clean = re.sub(r'%.*$', '', b_clean, flags=re.MULTILINE).strip()
    if not b_clean:
        continue
    # One clean paragraph per reference
    b_single_line = ' '.join(b_clean.splitlines()).strip()
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.5)
    p.paragraph_format.first_line_indent = Inches(-0.5)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(8)
    dbh.add_formatted_text(p, b_single_line)

# Save document
print(f"\nSaving final document to {OUTPUT_FILE}...")
doc.save(OUTPUT_FILE)
print("SUCCESS: Document built and saved!")
