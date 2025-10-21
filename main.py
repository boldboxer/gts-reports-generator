"""
COMPREHENSIVE LEARNER REPORT GENERATOR (MODULAR APPROACH)
----------------------------------------------------------
Generates complete learner reports by creating each component separately
and then merging them to avoid page overlap issues.

Components:
1. Cover Page
2. Learning Areas Performance  
3. Term 3 & Annual Summary
4. Teacher Comments & Assessment

Organizes output by grade folders with centralized link management.
"""

import os
import re
import pandas as pd
import glob
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, 
    PageBreak, KeepTogether
)
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader

# Import PDF merger
try:
    from pypdf import PdfMerger, PdfReader, PdfWriter
except ImportError:
    from PyPDF2 import PdfMerger, PdfReader, PdfWriter

# Import Word document components
from docx import Document
from docx.shared import Inches, Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import OxmlElement, parse_xml

# ===============================================================
# CENTRALIZED LINK MANAGEMENT
# ===============================================================
import json

CURRENT_GRADE = "Grade 2"

with open("grade_links.json") as f:
    GRADE_LINKS = json.load(f)

if CURRENT_GRADE not in GRADE_LINKS:
    raise ValueError(f"Grade '{CURRENT_GRADE}' not found in grade_links.json")

LEARNING_AREA_LINKS = GRADE_LINKS[CURRENT_GRADE]["LEARNING_AREA_LINKS"]
TOTALS_SHEET_LINKS = GRADE_LINKS[CURRENT_GRADE]["TOTALS_SHEET_LINKS"]


OUTPUT_DIR = "Complete_Reports"
TEMP_DIR = "temp_components"
LOGO_PATH = "school_logo.png"

# ===============================================================
# UTILITY FUNCTIONS
# ===============================================================

def format_google_sheet_url(url: str) -> str:
    """Convert any Google Sheet link into a CSV export link."""
    match = re.search(r"/d/([a-zA-Z0-9-_]+)", url)
    gid_match = re.search(r"gid=(\d+)", url)
    if not match:
        raise ValueError("Invalid Google Sheets URL.")
    sheet_id = match.group(1)
    gid = gid_match.group(1) if gid_match else "0"
    return f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"

def load_learning_area_sheet(url: str) -> pd.DataFrame:
    """Load learning area sheet from Google Sheets."""
    csv_link = format_google_sheet_url(url)
    print(f"🔗 Fetching CSV → {csv_link}")
    df = pd.read_csv(csv_link, header=[0, 1, 2], engine="python", on_bad_lines="skip")
    return df

def load_and_flatten_totals(sheet_url):
    """Load and flatten the totals sheet."""
    csv_link = format_google_sheet_url(sheet_url)
    df = pd.read_csv(csv_link, header=[0, 1], engine="python", on_bad_lines="skip")
    
    # Flatten header
    new_cols, last_area = [], ""
    for c1, c2 in df.columns:
        c1, c2 = str(c1).strip(), str(c2).strip()
        if not c1.startswith("Unnamed") and c1:
            last_area = c1
        new_cols.append(f"{last_area} {c2}".strip() if c2 else last_area)
    df.columns = new_cols
    return df

def shade_cell(cell, shade):
    """Add shading to a table cell."""
    try:
        tcPr = cell._element.tcPr
        if tcPr is None:
            tcPr = OxmlElement('w:tcPr')
            cell._element.append(tcPr)
        
        cell_shading = OxmlElement('w:shd')
        cell_shading.set(qn('w:fill'), shade)
        tcPr.append(cell_shading)
    except Exception as e:
        print(f"      ⚠️ Could not shade cell: {e}")

# ===============================================================
# DATA PROCESSING FUNCTIONS
# ===============================================================

def parse_learning_area(df: pd.DataFrame, learning_area_name: str):
    """Extracts strand → sub-strand mapping and each learner's scores."""
    # Identify metadata columns
    meta_mask = df.columns.get_level_values(2).str.lower().isin(
        ["term", "year", "admission no", "name", "grade"]
    )
    meta_cols = df.columns[meta_mask]

    comment_cols = [c for c in df.columns if "comment" in " ".join(str(col) for col in c).lower()]
    total_cols = [c for c in df.columns if "total" in " ".join(str(col) for col in c).lower()]

    # Non-meta learning columns
    content_cols = [c for c in df.columns if c not in meta_cols
                    and c not in comment_cols and c not in total_cols]

    # Build strand → list of (sub_strand, column) mappings in order
    strand_sub_cols = []
    last_strand = None
    
    for col in content_cols:
        strand = str(col[0]).strip()
        sub_strand = str(col[1]).strip() or str(col[2]).strip()
        
        # Skip empty strands and sub-strands
        if not strand or strand.lower() == "nan" or not sub_strand or sub_strand.lower() == "nan":
            continue
            
        # If strand is unnamed, use the last known strand
        if strand.lower().startswith("unnamed"):
            strand = last_strand
        else:
            last_strand = strand
            
        if strand and sub_strand:
            strand_sub_cols.append((strand, sub_strand, col))

    # Group by strand while preserving order
    strand_map = {}
    for strand, sub_strand, col in strand_sub_cols:
        if strand not in strand_map:
            strand_map[strand] = []
        strand_map[strand].append((sub_strand, col))

    # Prepare learner records
    learners = []
    for _, row in df.iterrows():
        learner = {
            "Term": row.get(meta_cols[0], "") if len(meta_cols) > 0 else "",
            "Year": row.get(meta_cols[1], "") if len(meta_cols) > 1 else "",
            "Admission No": str(row.get(meta_cols[2], "")).strip() if len(meta_cols) > 2 else "",  # 🔧 Convert to string
            "Name": row.get(meta_cols[3], "") if len(meta_cols) > 3 else "",
            "Grade": str(row.get(meta_cols[4], "")).strip() if len(meta_cols) > 4 else "",  # 🔧 ADD .strip() HERE
            "Learning Area": learning_area_name,
            "Comment": row.get(comment_cols[0]) if comment_cols else "",
            "Total": row.get(total_cols[0]) if total_cols else "",
            "Strands": {}
        }
        
        # Populate strand scores
        for strand, sub_cols in strand_map.items():
            learner["Strands"][strand] = {}
            for sub_strand, col in sub_cols:
                score = row.get(col, "")
                learner["Strands"][strand][sub_strand] = score
        
        # Only add learners with valid names
        if learner["Name"] and str(learner["Name"]).strip() and str(learner["Name"]).strip().lower() != "name":
            learners.append(learner)
    
    return learners

def reshape_totals_data(df):
    """Reshape totals data into a tidy format."""
    import re
    
    def find_col(keyword):
        for col in df.columns:
            if keyword.lower() in col.lower():
                return col
        return None

    col_term = find_col("term")
    col_year = find_col("year")
    col_adm = find_col("admission")
    col_name = find_col("name")
    col_grade = find_col("grade")
    base_cols = [col_term, col_year, col_adm, col_name, col_grade]

    # FIX: Clean admission numbers immediately
    if col_adm and col_adm in df.columns:
        df[col_adm] = df[col_adm].astype(str).str.replace(r'\.0$', '', regex=True)

    # 🔧 ADD THIS: Clean grade column to remove whitespace inconsistencies
    if col_grade and col_grade in df.columns:
        df[col_grade] = df[col_grade].astype(str).str.strip()
        print(f"      🔧 Cleaned Grade column: {df[col_grade].unique()}")

    area_candidates = set()
    for col in df.columns:
        if any(k in col.lower() for k in ["exam", "term", "average", "comment"]):
            prefix = re.split(r"(exam|term|average|comment)", col, flags=re.IGNORECASE)[0].strip()
            if prefix and not prefix.lower().startswith("unnamed"):
                area_candidates.add(prefix.strip())
    learning_areas = sorted(area_candidates)

    uses_term = any("term 1" in c.lower() for c in df.columns)
    label_prefix = "Term" if uses_term else "Exam"

    def safe_get(row, area_cols, keyword):
        keyword_clean = re.sub(r"[^a-z0-9]+", "", keyword.lower())
        for c in area_cols:
            c_clean = re.sub(r"[^a-z0-9]+", "", c.lower())
            if keyword_clean in c_clean:
                return str(row.get(c, "")).strip()
        return ""

    records = []
    for _, row in df.iterrows():
        term, year, adm_no, name, grade = [str(row.get(c, "")).strip() for c in base_cols if c]
        for area in learning_areas:
            area_cols = [c for c in df.columns if area.lower() in c.lower()]
            record = {
                "Term": term,
                "Year": year,
                "Admission No": adm_no,
                "Name": name,
                "Grade": grade,
                "Learning Area": area.title(),
                f"{label_prefix} 1": safe_get(row, area_cols, f"{label_prefix} 1"),
                f"{label_prefix} 2": safe_get(row, area_cols, f"{label_prefix} 2"),
                f"{label_prefix} 3": safe_get(row, area_cols, f"{label_prefix} 3"),
                "Average Total Score / Performance Level": safe_get(row, area_cols, "average"),
                "Comment": safe_get(row, area_cols, "comment"),
            }
            # Only add records with names
            if name and name.lower() != "name":
                records.append(record)

    tidy_df = pd.DataFrame(records)
    
    # 🔧 FIX: Convert Admission No to string for consistent matching
    if 'Admission No' in tidy_df.columns:
        tidy_df['Admission No'] = tidy_df['Admission No'].astype(str).str.strip()
        print(f"      🔧 Converted Admission No to strings: {tidy_df['Admission No'].unique()}")
    
    return tidy_df

# =============================================
# PDF GENERATION COMPONENTS (SEPARATE FILES)
# =============================================

def clean_score(score):
    """Clean and normalize score values."""
    if not score or pd.isna(score):
        return ""
    
    score_str = str(score).strip().upper()
    cleaned = re.sub(r'[ .]', '', score_str)
    
    if cleaned in ['EE', 'E.E', 'E E']:
        return "E.E"
    elif cleaned in ['ME', 'M.E', 'M E']:
        return "M.E"
    elif cleaned in ['AE', 'A.E', 'A E']:
        return "A.E"
    elif cleaned in ['BE', 'B.E', 'B E']:
        return "B.E"
    else:
        return score_str

def clean_score_for_doc(score):
    """Wrapper for clean_score function to use in Word document generation."""
    return clean_score(score)

def create_learning_area_table_pdf(learner_area_data):
    """Build a single learning-area table for PDF."""
    la_name = learner_area_data["Learning Area"]
    strands = learner_area_data["Strands"]
    comment = learner_area_data["Comment"]
    total = learner_area_data["Total"]

    col_widths = [5.5*cm, 1.8*cm, 1.8*cm, 1.8*cm, 1.8*cm, 5.5*cm]

    data = [
        [
            Paragraph("<b>Strands & Sub-strands</b>", ParagraphStyle("header", alignment=1, fontSize=10)),
            Paragraph("<b>Scores and Performance Level</b>", ParagraphStyle("header", alignment=1, fontSize=10)),
            "", "", "", 
            Paragraph("<b>Teacher's Comment</b>", ParagraphStyle("header", alignment=1, fontSize=10))
        ],
        [
            "", Paragraph("<b>E.E</b>", ParagraphStyle("subheader", alignment=1, fontSize=9)),
            Paragraph("<b>M.E</b>", ParagraphStyle("subheader", alignment=1, fontSize=9)),
            Paragraph("<b>A.E</b>", ParagraphStyle("subheader", alignment=1, fontSize=9)),
            Paragraph("<b>B.E</b>", ParagraphStyle("subheader", alignment=1, fontSize=9)),
            "",
        ],
    ]

    for strand, sub_strands in strands.items():
        data.append([Paragraph(f"<b>{strand}</b>", ParagraphStyle("strand", alignment=0, fontSize=9)), "", "", "", "", ""])
        
        for sub_strand, score in sub_strands.items():
            row = [Paragraph(sub_strand, ParagraphStyle("normal", alignment=0, fontSize=8, leftIndent=8)), "", "", "", "", ""]
            
            clean_score_value = clean_score(score)
            if clean_score_value:
                if clean_score_value == "E.E":
                    row[1] = Paragraph("E.E", ParagraphStyle("score", alignment=1, fontSize=8))
                elif clean_score_value == "M.E":
                    row[2] = Paragraph("M.E", ParagraphStyle("score", alignment=1, fontSize=8))
                elif clean_score_value == "A.E":
                    row[3] = Paragraph("A.E", ParagraphStyle("score", alignment=1, fontSize=8))
                elif clean_score_value == "B.E":
                    row[4] = Paragraph("B.E", ParagraphStyle("score", alignment=1, fontSize=8))
                else:
                    row[2] = Paragraph(clean_score_value, ParagraphStyle("score", alignment=1, fontSize=8))
            else:
                for i in range(1, 5):
                    row[i] = Paragraph("-", ParagraphStyle("score", alignment=1, fontSize=8, textColor=colors.grey))
            
            data.append(row)

    data.append([
        Paragraph("<b>Total Score / Performance Level</b>", ParagraphStyle("footer", alignment=0, fontSize=9)),
        "", "", "", "",
        Paragraph(f"{comment} ({total})", ParagraphStyle("comment", alignment=0, fontSize=8))
    ])

    table = Table(data, colWidths=col_widths, repeatRows=2)
    
    style = TableStyle([
        ('SPAN', (0,0), (0,1)), ('SPAN', (1,0), (4,0)), ('SPAN', (5,0), (5,1)),
        ('BACKGROUND', (0,0), (-1,1), colors.lightgrey),
        ('ALIGN', (0,0), (-1,-1), 'LEFT'), ('ALIGN', (1,0), (4,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'), ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('LINEABOVE', (0,0), (-1,0), 1.5, colors.black), ('LINEBELOW', (0,1), (-1,1), 1.5, colors.black),
        ('LINELEFT', (0,0), (0,1), 1.5, colors.black), ('LINERIGHT', (-1,0), (-1,1), 1.5, colors.black),
        ('LINEABOVE', (0,-1), (-1,-1), 1.5, colors.black), ('LINEBELOW', (0,-1), (-1,-1), 1.5, colors.black),
        ('LINELEFT', (0,0), (0,-1), 1.5, colors.black), ('LINERIGHT', (5,0), (5,-1), 1.5, colors.black),
    ])
    
    current_row = 2
    for strand, sub_strands in strands.items():
        style.add('BACKGROUND', (0, current_row), (-1, current_row), colors.lightgrey)
        style.add('SPAN', (0, current_row), (-1, current_row))
        
        if len(sub_strands) > 1:
            style.add('SPAN', (5, current_row + 1), (5, current_row + len(sub_strands)))
        
        current_row += 1 + len(sub_strands)
    
    table.setStyle(style)
    
    learning_area_block = [
        Paragraph(f"<b>{la_name}</b>", ParagraphStyle("learning_area", alignment=1, fontSize=12, spaceAfter=4)),
        table,
        Spacer(1, 8)  # Reduced spacing after table
    ]

    return [KeepTogether(learning_area_block)]

def create_totals_table(records, title, styles, prefix):
    """Create a totals table for either Term 3 or Annual data with increased height."""
    if records.empty:
        return []
    
    elements = []
    normal = styles["Normal"]
    
    elements.append(Paragraph(f"<b>{title}</b>", styles["Heading2"]))
    elements.append(Spacer(1, 6))
    
    # Headers for portrait A4
    headers = [
        "Learning Area", 
        f"{prefix} 1", 
        f"{prefix} 2", 
        f"{prefix} 3",
        "Average", 
        "Comment"
    ]
    
    table_data = [[Paragraph(h, normal) for h in headers]]
    
    for _, row in records.iterrows():
        area = str(row.get("Learning Area", "")).strip()
        if not area or area.lower() == "learning area":
            continue
            
        table_data.append([
            Paragraph(area, normal),
            Paragraph(str(row.get(f"{prefix} 1", "")), normal),
            Paragraph(str(row.get(f"{prefix} 2", "")), normal),
            Paragraph(str(row.get(f"{prefix} 3", "")), normal),
            Paragraph(str(row.get("Average Total Score / Performance Level", "")), normal),
            Paragraph(str(row.get("Comment", "")), normal),
        ])
    
    # Column widths optimized for A4 portrait with better spacing
    col_widths = [
        4.0*cm,  # Learning Area
        2.0*cm,  # Term/Exam 1
        2.0*cm,  # Term/Exam 2
        2.0*cm,  # Term/Exam 3
        2.5*cm,  # Average
        4.5*cm   # Comment
    ]
    
    # Calculate row heights - increased for better readability
    row_heights = [0.8*cm] * len(table_data)
    
    table = Table(table_data, repeatRows=1, colWidths=col_widths, rowHeights=row_heights, hAlign="LEFT")
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (1, 0), (3, -1), "CENTER"),  # Center align score columns
        ("ALIGN", (4, 0), (4, -1), "CENTER"),  # Center align average column
        ("FONTSIZE", (0, 0), (-1, -1), 9),     # Slightly larger font
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),  # Increased padding
        ("TOPPADDING", (0, 0), (-1, -1), 8),     # Increased padding
        ("LEFTPADDING", (0, 0), (-1, -1), 6),    # Increased padding
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),   # Increased padding
    ]))
    
    elements.append(table)
    elements.append(Spacer(1, 16))  # Increased spacing after table
    
    return elements

# ===================================================================================
# COMPONENT GENERATION FUNCTIONS (SEPARATE FILES WITH PAGE NUMBER PLACEHOLDERS)
# ===================================================================================

def generate_cover_page(learner, output_path, logo_path):
    """Generate cover page as separate PDF."""
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        leftMargin=2*cm,
        rightMargin=2*cm,
        topMargin=2*cm,
        bottomMargin=2*cm,
    )
    
    def draw_cover(canvas, doc):
        """Draw cover page content."""
        width, height = A4
        canvas.saveState()

        # School logo
        if os.path.exists(logo_path):
            try:
                logo = ImageReader(logo_path)
                logo_width = 4.5 * cm
                logo_height = 4.5 * cm
                canvas.drawImage(
                    logo,
                    width / 2 - logo_width / 2,
                    height - 5.5 * cm,
                    width=logo_width,
                    height=logo_height,
                    preserveAspectRatio=True,
                    mask='auto'
                )
            except Exception as e:
                print(f"⚠️ Could not draw logo: {e}")

        # School Name & Report Title
        canvas.setFont("Helvetica-Bold", 18)
        canvas.drawCentredString(width / 2, height - 6.6 * cm, "Name of School")
        canvas.setFont("Helvetica", 13)
        canvas.drawCentredString(width / 2, height - 7.4 * cm, "Learner Performance Report")

        # Learner Details
        y = height - 9.4 * cm
        details = [
            ("Name:", learner["Name"]),
            ("Admission No:", learner["Admission No"]),
            ("Grade:", learner["Grade"]),
            ("Term:", learner["Term"]),
            ("Year:", learner["Year"]),
        ]

        for label, value in details:
            canvas.setFont("Helvetica-Bold", 12)
            canvas.drawString(3 * cm, y, str(label))
            canvas.setFont("Helvetica", 12)
            canvas.drawString(6 * cm, y, str(value))
            y -= 0.9 * cm

        # Parent/Guardian Details
        y -= 1.8 * cm
        canvas.setFont("Helvetica-Bold", 12)
        canvas.drawString(3 * cm, y, "Parent / Guardian Details:")

        canvas.setFont("Helvetica", 11)
        y -= 0.8 * cm
        canvas.drawString(3 * cm, y, "Name:")
        canvas.line(5 * cm, y, 12.5 * cm, y)
        canvas.drawString(13 * cm, y, "Relation:")
        canvas.line(15.5 * cm, y, width - 2 * cm, y)

        y -= 1.0 * cm
        canvas.drawString(3 * cm, y, "Mobile Contact:")
        canvas.line(7 * cm, y, 12.5 * cm, y)
        canvas.drawString(13 * cm, y, "Email:")
        canvas.line(15.5 * cm, y, width - 2 * cm, y)

        # Comments & Signatures Section
        y -= 2.2 * cm
        canvas.setFont("Helvetica-Bold", 12)
        canvas.drawString(3 * cm, y, "Parent / Guardian's Comment:")
        canvas.line(3 * cm, y - 0.6 * cm, width - 3 * cm, y - 0.6 * cm)
        canvas.line(3 * cm, y - 1.3 * cm, width - 3 * cm, y - 1.3 * cm)
        y -= 2.0 * cm
        canvas.setFont("Helvetica", 11)
        canvas.drawString(3 * cm, y, "Signature: _______________________________")

        y -= 2.5 * cm
        canvas.setFont("Helvetica-Bold", 12)
        canvas.drawString(3 * cm, y, "Class Teacher's Comment:")
        canvas.line(3 * cm, y - 0.6 * cm, width - 3 * cm, y - 0.6 * cm)
        canvas.line(3 * cm, y - 1.3 * cm, width - 3 * cm, y - 1.3 * cm)
        y -= 2.0 * cm
        canvas.setFont("Helvetica", 11)
        canvas.drawString(3 * cm, y, "Signature: _______________________________")

        # Page number
        canvas.setFont("Helvetica", 9)
        # canvas.drawCentredString(width / 2.0, 0.5 * cm, "1")
        
        canvas.restoreState()
    
    # Create minimal content
    elements = []
    styles = getSampleStyleSheet()
    elements.append(Paragraph(" ", styles["Normal"]))
    
    doc.build(elements, onFirstPage=draw_cover)
    return True
    print(f"      📄 Generated {output_path} - {os.path.getsize(output_path)} bytes")

def generate_learning_areas(learner_records, output_path):
    """Generate learning areas performance as separate PDF without page numbers."""
    if not learner_records:
        return False
        
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        leftMargin=2*cm,
        rightMargin=2*cm,
        topMargin=2*cm,
        bottomMargin=2*cm,
    )
    
    elements = []
    styles = getSampleStyleSheet()
    
    # Header
    learner = learner_records[0]
    
    # DEBUG: Show what learning areas are being processed
    learning_areas = [la["Learning Area"] for la in learner_records]
    print(f"      📚 Processing {len(learner_records)} learning areas: {', '.join(learning_areas)}")
    
    # Add main header
    elements.extend([
        Paragraph("<b>LEARNING AREAS PERFORMANCE</b>", styles["Heading1"]),
        Spacer(1, 6),
        Paragraph(f"Name: <b>{learner['Name']}</b> | Admission No: <b>{learner['Admission No']}</b> | Grade: <b>{learner['Grade']}</b>", styles["Normal"]),
        Paragraph(f"Term: <b>{learner['Term']}</b> | Year: <b>{learner['Year']}</b>", styles["Normal"]),
        Spacer(1, 12)
    ])
    
    # Learning area tables - use minimal KeepTogether and natural flow
    for i, la_data in enumerate(learner_records):
        # Add learning area table without forcing it to stay together
        la_elements = create_learning_area_table_pdf(la_data)
        elements.extend(la_elements)
        
        # Add reasonable space between learning areas
        if i < len(learner_records) - 1:
            elements.append(Spacer(1, 8))
    
    try:
        doc.build(elements)  # No page numbers added here
        # Check the generated file size
        file_size = os.path.getsize(output_path)
        print(f"      📄 Generated learning areas: {file_size} bytes")
        return True
    except Exception as e:
        print(f"      ❌ Error generating learning areas: {e}")
        return False


def generate_totals_and_comments(learner, term3_df, annual_df, output_path):
    """Generate totals and teacher comments as separate PDF."""
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        leftMargin=1.5*cm,
        rightMargin=1.5*cm,
        topMargin=1.5*cm,
        bottomMargin=1.5*cm,
    )
    
    elements = []
    styles = getSampleStyleSheet()
    
    # Term 3 & Annual Summary
    elements.append(Paragraph("<b>TERM 3 AND ANNUAL SUMMARY</b>", styles["Heading1"]))
    elements.append(Spacer(1, 6))
    elements.append(Paragraph(f"Name: <b>{learner['Name']}</b>", styles["Normal"]))
    elements.append(Paragraph(f"Admission No: <b>{learner['Admission No']}</b> | Grade: <b>{learner['Grade']}</b>", styles["Normal"]))
    elements.append(Paragraph(f"Term: <b>{learner['Term']}</b> | Year: <b>{learner['Year']}</b>", styles["Normal"]))
    elements.append(Spacer(1, 12))

    # Get records for this learner - FIXED: Use proper filtering
    adm = learner["Admission No"]
        
    # Filter records for this specific learner
    term3_records = term3_df[term3_df["Admission No"] == adm]
    annual_records = annual_df[annual_df["Admission No"] == adm]
    
    print(f"      🔍 Looking for Admission No: {adm}")
     # 🔍 DEBUG: Show what Admission No values we have
    print(f"      🔍 Learner Admission No: '{learner['Admission No']}' (type: {type(learner['Admission No'])})")
    print(f"      🔍 Term 3 Admission Nos: {term3_df['Admission No'].unique().tolist() if 'Admission No' in term3_df.columns else 'No column'}")
    print(f"      🔍 Annual Admission Nos: {annual_df['Admission No'].unique().tolist() if 'Admission No' in annual_df.columns else 'No column'}")
    
    print(f"      📊 All Term 3 records: {len(term3_df)}")
    print(f"      📊 All Annual records: {len(annual_df)}")
    print(f"      📊 Term 3 records found: {len(term3_records)}")
    print(f"      📊 Annual records found: {len(annual_records)}")
    
    # Term 3 Table
    if not term3_records.empty:
        # Detect prefix
        uses_term = any("term 1" in str(c).lower() for c in term3_records.columns)
        term3_prefix = "Term" if uses_term else "Exam"
        
        term3_elements = create_totals_table(term3_records, "Term 3 Results", styles, term3_prefix)
        elements.extend(term3_elements)
    else:
        print(f"      ⚠️ No Term 3 data for {learner['Name']}")
    
    # Annual Table
    if not annual_records.empty:
        # Detect prefix
        uses_term = any("term 1" in str(c).lower() for c in annual_records.columns)
        annual_prefix = "Term" if uses_term else "Exam"
        
        annual_elements = create_totals_table(annual_records, "Annual Learner Summary", styles, annual_prefix)
        elements.extend(annual_elements)
    else:
        print(f"      ⚠️ No Annual data for {learner['Name']}")
    
    # Teacher Comments Page
    elements.append(PageBreak())
    elements.append(Paragraph("<b>TEACHER'S COMMENTS AND ASSESSMENT</b>", styles["Heading1"]))
    elements.append(Spacer(1, 20))
    
    section_style = ParagraphStyle(
        'SectionHeader',
        parent=styles['Heading2'],
        fontSize=12,
        spaceAfter=6,
        spaceBefore=12
    )
    
    line_style = ParagraphStyle(
        'LineStyle',
        parent=styles['Normal'],
        fontSize=10,
        leading=16,
        borderPadding=4,
        spaceAfter=8
    )
    
    # Teacher comment on performance and core competencies
    elements.append(Paragraph("<b>Teacher comment on performance and core competencies achieved:</b>", section_style))
    elements.append(Spacer(1, 4))
    for i in range(2):
        elements.append(Paragraph("_________________________________________________________________________________________" * 2, line_style))
    
    elements.append(Spacer(1, 12))
    
    # Comments on learner behaviour
    elements.append(Paragraph("<b>Comments on learner behaviour:</b>", section_style))
    elements.append(Spacer(1, 4))
    for i in range(2):
        elements.append(Paragraph("_________________________________________________________________________________________" * 2, line_style))
    
    elements.append(Spacer(1, 12))
    
    # Recommendations
    elements.append(Paragraph("<b>Recommendations:</b>", section_style))
    elements.append(Spacer(1, 4))
    for i in range(2):
        elements.append(Paragraph("_________________________________________________________________________________________" * 2, line_style))
    
    elements.append(Spacer(1, 20))
    
    # Next term dates
    date_style = ParagraphStyle(
        'DateStyle',
        parent=styles['Normal'],
        fontSize=11,
        spaceBefore=16
    )
    
    elements.append(Paragraph("Next term begins: _______________________________", date_style))
    elements.append(Spacer(1, 4))
    elements.append(Paragraph("Closing date: ___________________________________", date_style))
    
    
    
    # Only build if we have content
    if len(elements) > 10:  # More than just headers and comments
        doc.build(elements)  # Removed onFirstPage and onLaterPages parameters
        return True
    else:
        print(f"      ❌ Not enough content for {learner['Name']}")
        return False
        print(f"      📄 Generated {output_path} - {os.path.getsize(output_path)} bytes")


# ===============================================================
# WORD DOCUMENT GENERATION FUNCTIONS
# ===============================================================

def clean_score_for_word(score):
    """Clean and normalize score values for Word documents."""
    if not score or pd.isna(score):
        return ""
    
    score_str = str(score).strip().upper()
    cleaned = re.sub(r'[ .]', '', score_str)
    
    if cleaned in ['EE', 'E.E', 'E E']:
        return "E.E"
    elif cleaned in ['ME', 'M.E', 'M E']:
        return "M.E"
    elif cleaned in ['AE', 'A.E', 'A E']:
        return "A.E"
    elif cleaned in ['BE', 'B.E', 'B E']:
        return "B.E"
    else:
        return score_str

def create_word_cover_page(learner, doc, logo_path):
    """Add cover page to Word document matching PDF style - optimized for one page."""
    try:
        # Add school logo if available - positioned at top right with text wrapping
        if os.path.exists(logo_path):
            try:
                # Create a table for logo and header alignment
                header_table = doc.add_table(rows=1, cols=2)
                header_table.autofit = False
                
                # Logo cell (right aligned)
                logo_cell = header_table.rows[0].cells[0]
                logo_cell.width = Inches(1.8)
                logo_para = logo_cell.add_paragraph()
                logo_run = logo_para.add_run()
                logo_run.add_picture(logo_path, width=Inches(1.5))
                
                # School info cell (left aligned)
                info_cell = header_table.rows[0].cells[1]
                info_cell.width = Inches(4.2)
                
                # School Name
                school_para = info_cell.add_paragraph()
                school_run = school_para.add_run("Name of School")
                school_run.bold = True
                school_run.font.size = Inches(0.16)
                
                # Report Title
                report_para = info_cell.add_paragraph()
                report_run = report_para.add_run("Learner Performance Report")
                report_run.font.size = Inches(0.12)
                
            except Exception as e:
                print(f"      ⚠️ Could not add logo to Word document: {e}")
                # Fallback: Add text-only header
                school_title = doc.add_paragraph()
                school_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
                school_run = school_title.add_run("Name of School")
                school_run.bold = True
                school_run.font.size = Inches(0.16)
                
                report_title = doc.add_paragraph()
                report_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
                report_run = report_title.add_run("Learner Performance Report")
                report_run.font.size = Inches(0.12)
        else:
            # Text-only header if no logo
            school_title = doc.add_paragraph()
            school_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            school_run = school_title.add_run("Name of School")
            school_run.bold = True
            school_run.font.size = Inches(0.16)
            
            report_title = doc.add_paragraph()
            report_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            report_run = report_title.add_run("Learner Performance Report")
            report_run.font.size = Inches(0.12)
        
        doc.add_paragraph()  # Spacing
        
        # Learner Details Table with compact styling
        details_table = doc.add_table(rows=5, cols=2)
        details_table.autofit = False
        details_table.style = 'Table Grid'
        
        # Set column widths
        details_table.columns[0].width = Inches(1.5)
        details_table.columns[1].width = Inches(3.5)
        
        details = [
            ("Name:", learner["Name"]),
            ("Admission No:", learner["Admission No"]),
            ("Grade:", learner["Grade"]),
            ("Term:", learner["Term"]),
            ("Year:", learner["Year"]),
        ]
        
        for i, (label, value) in enumerate(details):
            # Label cell
            label_cell = details_table.rows[i].cells[0]
            label_cell.text = label
            for paragraph in label_cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True
            
            # Value cell
            value_cell = details_table.rows[i].cells[1]
            value_cell.text = str(value)
        
        doc.add_paragraph()  # Spacing
        
        # Parent/Guardian Details - using paragraphs instead of tables
        parent_title = doc.add_paragraph()
        parent_title.add_run("Parent / Guardian Details:").bold = True
        
        # Name and Relation on same line
        name_relation_para = doc.add_paragraph()
        name_relation_para.add_run("Name: _________________________________________")
        name_relation_para.add_run("   Relation: ___________________________________")
        
        # Mobile and Email on same line  
        contact_para = doc.add_paragraph()
        contact_para.add_run("Mobile Contact: _______________________________")
        contact_para.add_run("   Email: ________________________________________")
        
        doc.add_paragraph()  # Spacing
        
        # Parent Comment Section - full width lines
        parent_comment = doc.add_paragraph()
        parent_comment.add_run("Parent / Guardian's Comment:").bold = True
        
        # Full width comment lines
        for i in range(2):
            comment_line = doc.add_paragraph()
            comment_line.add_run("____________________________________________________________________________________")
        
        parent_signature = doc.add_paragraph()
        parent_signature.add_run("Signature: _________________________________________________")
        
        doc.add_paragraph()  # Spacing
        
        # Teacher Comment Section - full width lines
        teacher_comment = doc.add_paragraph()
        teacher_comment.add_run("Class Teacher's Comment:").bold = True
        
        # Full width comment lines
        for i in range(2):
            comment_line = doc.add_paragraph()
            comment_line.add_run("____________________________________________________________________________________")
        
        teacher_signature = doc.add_paragraph()
        teacher_signature.add_run("Signature: _________________________________________________")
        
        # Add page break for next section
        doc.add_page_break()
        
    except Exception as e:
        print(f"      ❌ Error creating Word cover page: {e}")
        import traceback
        traceback.print_exc()

def create_word_learning_areas(learner_records, doc):
    """Add learning areas performance to Word document in stacked A4 style."""
    # === GLOBAL STYLE CONTROLS ===
    WIDTH_SCALE = 0.60     # lower = narrower table # ↓ Shrink total table width (0.85 = 15% narrower)
    FONT_SCALE = 1.3       # higher = larger text # ↑ Scale up all font sizes proportionally
    LINE_SPACING = 1.1     # higher = taller rows # ↑ Add vertical spacing between lines (≈ 20% taller rows)

    # === PAGE MARGINS (A4 optimized) ===
    section = doc.sections[0]
    section.left_margin   = Inches(0.8)   # reduce left margin
    section.right_margin  = Inches(0.8)   # reduce right margin
    section.top_margin    = Inches(1.0)
    section.bottom_margin = Inches(1.6)

    # === HEADER SECTION ===
    heading = doc.add_paragraph()
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = heading.add_run("LEARNING AREAS PERFORMANCE")
    run.bold = True
    run.font.size = Pt(14 * FONT_SCALE)

    learner = learner_records[0]
    info_para = doc.add_paragraph()
    info_para.add_run("Name: ").bold = True
    info_para.add_run(f"{learner['Name']}  |  ")
    info_para.add_run("Admission No: ").bold = True
    info_para.add_run(f"{learner['Admission No']}  |  ")
    info_para.add_run("Grade: ").bold = True
    info_para.add_run(f"{learner['Grade']}")

    term_para = doc.add_paragraph()
    term_para.add_run("Term: ").bold = True
    term_para.add_run(f"{learner['Term']}  |  ")
    term_para.add_run("Year: ").bold = True
    term_para.add_run(f"{learner['Year']}")

    doc.add_paragraph()  # spacing before tables

    # === EACH LEARNING AREA ===
    for i, la_data in enumerate(learner_records):
        create_stacked_learning_area_table(la_data, doc,
                                           width_scale=WIDTH_SCALE,
                                           font_scale=FONT_SCALE,
                                           line_spacing=LINE_SPACING)
        if i < len(learner_records) - 1:
            doc.add_paragraph()  # spacing between tables

    doc.add_page_break()


def create_stacked_learning_area_table(la_data, doc, width_scale=1.0, font_scale=1.0, line_spacing=1.0):
    """Create a single learning area table in styled A4 format."""
    # --- Title ---
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_para.add_run(la_data["Learning Area"])
    title_run.bold = True
    title_run.font.size = Pt(12 * font_scale)

    # --- Table Setup ---
    table = doc.add_table(rows=1, cols=6)
    table.style = 'Table Grid'
    table.autofit = False
    table.allow_autofit = False

    # Adjust column widths (≈ 6.8 inches total)
    base_widths = [2.5, 0.8, 0.8, 0.8, 0.8, 2.1]
    column_widths = [Inches(w * width_scale) for w in base_widths]
    for j, width in enumerate(column_widths):
        table.columns[j].width = width

    # --- Header Row ---
    hdr_cells = table.rows[0].cells
    headers = ["Strands & Sub-strands", "E.E", "M.E", "A.E", "B.E", "Teacher's Comment"]
    for j, header in enumerate(headers):
        hdr_cells[j].text = header
        shade_cell(hdr_cells[j], "D9E1F2")
        for paragraph in hdr_cells[j].paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.line_spacing = line_spacing
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Pt(10 * font_scale)

    # --- Data Rows ---
    alt_row = False
    for strand, sub_strands in la_data["Strands"].items():
        # Strand row
        strand_row = table.add_row()
        strand_cell = strand_row.cells[0]
        strand_cell.text = strand
        strand_cell.merge(strand_row.cells[5])
        shade_cell(strand_cell, "E6E6E6")
        for p in strand_cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = line_spacing
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(10 * font_scale)

        # Sub-strand rows
        for sub_strand, score in sub_strands.items():
            row_cells = table.add_row().cells
            alt_row = not alt_row
            if alt_row:
                for c in row_cells:
                    shade_cell(c, "F9F9F9")

            row_cells[0].text = sub_strand.strip()
            cleaned_score_value = clean_score_for_word(score) if score else ""

            # Mark correct performance column
            mapping = {"E.E": 1, "M.E": 2, "A.E": 3, "B.E": 4}
            if cleaned_score_value in mapping:
                row_cells[mapping[cleaned_score_value]].text = cleaned_score_value
            else:
                row_cells[2].text = cleaned_score_value if cleaned_score_value else "-"

            # Style text and spacing
            for c in range(6):
                for p in row_cells[c].paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c > 0 else WD_ALIGN_PARAGRAPH.LEFT
                    p.paragraph_format.space_before = Pt(2 * font_scale)
                    p.paragraph_format.space_after = Pt(2 * font_scale)
                    p.paragraph_format.line_spacing = line_spacing
                    for r in p.runs:
                        r.font.size = Pt(9.5 * font_scale)

    # --- Total Row ---
    total_row = table.add_row()
    total_cell = total_row.cells[0]
    total_cell.text = "Total Score / Performance Level"
    total_cell.merge(total_row.cells[4])
    total_row.cells[5].text = f"{la_data['Comment']} ({la_data['Total']})"

    for c in total_row.cells:
        shade_cell(c, "D9E1F2")
        for p in c.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = line_spacing
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(10 * font_scale)


def create_word_totals_and_comments(learner, term3_df, annual_df, doc):
    """Add totals and comments to Word document matching the styled A4 format."""
    # === GLOBAL STYLE CONTROLS ===
    WIDTH_SCALE = 0.60
    FONT_SCALE = 1.3
    LINE_SPACING = 1.1

    # === PAGE MARGINS (A4 optimized) ===
    section = doc.sections[0]
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)
    section.top_margin = Inches(1.0)
    section.bottom_margin = Inches(1.6)

    # === HEADER ===
    heading = doc.add_paragraph()
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = heading.add_run("TERM 3 AND ANNUAL SUMMARY")
    run.bold = True
    run.font.size = Pt(14 * FONT_SCALE)

    info_para = doc.add_paragraph()
    info_para.add_run("Name: ").bold = True
    info_para.add_run(f"{learner['Name']}  |  ")
    info_para.add_run("Admission No: ").bold = True
    info_para.add_run(f"{learner['Admission No']}  |  ")
    info_para.add_run("Grade: ").bold = True
    info_para.add_run(f"{learner['Grade']}")

    term_para = doc.add_paragraph()
    term_para.add_run("Term: ").bold = True
    term_para.add_run(f"{learner['Term']}  |  ")
    term_para.add_run("Year: ").bold = True
    term_para.add_run(f"{learner['Year']}")
    term_para.paragraph_format.line_spacing = LINE_SPACING

    doc.add_paragraph()  # spacing before tables

    adm = learner["Admission No"]
    term3_records = term3_df[term3_df["Admission No"] == adm]
    annual_records = annual_df[annual_df["Admission No"] == adm]

    # === TERM 3 TABLE ===
    if not term3_records.empty:
        t3_title = doc.add_paragraph()
        t3_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        t3_run = t3_title.add_run("Term 3 Results")
        t3_run.bold = True
        t3_run.font.size = Pt(12 * FONT_SCALE)
        create_word_totals_table(term3_records, doc, width_scale=WIDTH_SCALE, font_scale=FONT_SCALE)

    # === ANNUAL TABLE ===
    if not annual_records.empty:
        annual_title = doc.add_paragraph()
        annual_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        a_run = annual_title.add_run("Annual Learner Summary")
        a_run.bold = True
        a_run.font.size = Pt(12 * FONT_SCALE)
        create_word_totals_table(annual_records, doc, width_scale=WIDTH_SCALE, font_scale=FONT_SCALE)

    # === COMMENTS PAGE (always starts on new page) ===
    doc.add_page_break()

    comments_heading = doc.add_paragraph()
    comments_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c_run = comments_heading.add_run("TEACHER'S COMMENTS AND ASSESSMENT")
    c_run.bold = True
    c_run.font.size = Pt(14 * FONT_SCALE)

    doc.add_paragraph()  # spacing

    def section_title(title):
        p = doc.add_paragraph()
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(11 * FONT_SCALE)

    def draw_lines(n=2):
        for _ in range(n):
            line_para = doc.add_paragraph()
            run = line_para.add_run("_" * 90)
            run.font.size = Pt(10 * FONT_SCALE)

    # Teacher comment
    section_title("Teacher comment on performance and core competencies achieved:")
    draw_lines()

    doc.add_paragraph()

    # Learner behaviour
    section_title("Comments on learner behaviour:")
    draw_lines()

    doc.add_paragraph()

    # Recommendations
    section_title("Recommendations:")
    draw_lines()

    doc.add_paragraph()
    doc.add_paragraph()

    # Dates
    date_para = doc.add_paragraph()
    date_para.add_run("Next term begins: _______________________________").font.size = Pt(10 * FONT_SCALE)
    doc.add_paragraph("Closing date: ___________________________________").runs[0].font.size = Pt(10 * FONT_SCALE)


def create_word_totals_table(records, doc, width_scale=1.0, font_scale=1.0):
    """Create totals table with consistent styling."""
    if records.empty:
        return

    uses_term = any("term 1" in str(c).lower() for c in records.columns)
    prefix = "Term" if uses_term else "Exam"

    # === TABLE SETUP ===
    table = doc.add_table(rows=1, cols=6)
    table.style = 'Table Grid'
    table.autofit = False
    table.allow_autofit = False

    # Adjust widths (~6.8 in total before scaling)
    base_widths = [2.4, 0.8, 0.8, 0.8, 0.8, 2.2]
    col_widths = [Inches(w * width_scale) for w in base_widths]
    for i, w in enumerate(col_widths):
        table.columns[i].width = w

    # === HEADER ROW (with shading) ===
    hdr_cells = table.rows[0].cells
    headers = ["Learning Area", f"{prefix} 1", f"{prefix} 2", f"{prefix} 3", "Average", "Comment"]
    for i, header in enumerate(headers):
        hdr_cells[i].text = header
        shade_cell(hdr_cells[i], "D9E1F2")  # header shading only
        for p in hdr_cells[i].paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(10 * font_scale)

    # === DATA ROWS (white background) ===
    for _, row in records.iterrows():
        r_cells = table.add_row().cells

        values = [
            row.get("Learning Area", ""),
            row.get(f"{prefix} 1", ""),
            row.get(f"{prefix} 2", ""),
            row.get(f"{prefix} 3", ""),
            row.get("Average Total Score / Performance Level", ""),
            row.get("Comment", "")
        ]

        for i, val in enumerate(values):
            r_cells[i].text = str(val)
            for p in r_cells[i].paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i > 0 else WD_ALIGN_PARAGRAPH.LEFT
                for run in p.runs:
                    run.font.size = Pt(9.5 * font_scale)

    # Add spacing after table
    doc.add_paragraph()

def generate_complete_word_report(learner_records, term3_df, annual_df, output_path):
    """Generate complete Word document report."""
    try:
        doc = Document()
        
        # Set page margins
        sections = doc.sections
        for section in sections:
            section.top_margin = Cm(2)
            section.bottom_margin = Cm(2)
            section.left_margin = Cm(2)
            section.right_margin = Cm(2)
        
        learner = learner_records[0]
        
        # Generate components
        create_word_cover_page(learner, doc, LOGO_PATH)
        create_word_learning_areas(learner_records, doc)
        create_word_totals_and_comments(learner, term3_df, annual_df, doc)
        
        # Save document
        doc.save(output_path)
        print(f"      📝 Generated Word document: {os.path.getsize(output_path)} bytes")
        return True
        
    except Exception as e:
        print(f"      ❌ Error generating Word document: {e}")
        import traceback
        traceback.print_exc()
        return False

# ===============================================================
# CONTINUOUS PAGE NUMBERING FUNCTIONS
# ===============================================================

def add_continuous_page_numbers(input_pdf_path, output_pdf_path):
    """Add continuous page numbers to a PDF file using reportlab canvas overlay."""
    try:
        from reportlab.pdfgen import canvas
        from reportlab.lib.pagesizes import A4
        
        # Read the input PDF
        reader = PdfReader(input_pdf_path)
        
        # Create a new PDF writer
        writer = PdfWriter()
        
        # Add page numbers to each page
        for page_num, page in enumerate(reader.pages, 1):
            # Create a temporary buffer for the page number overlay
            from io import BytesIO
            packet = BytesIO()
            
            # Create a canvas with the same page size
            can = canvas.Canvas(packet, pagesize=A4)
            
            # Draw the page number at the bottom center
            can.setFont("Helvetica", 9)
            can.drawCentredString(A4[0] / 2, 0.5 * cm, f"{page_num}")
            can.save()
            
            # Move to the beginning of the buffer
            packet.seek(0)
            
            # Create a new page with the number overlay
            number_overlay = PdfReader(packet).pages[0]
            
            # Merge the overlay with the original page
            page.merge_page(number_overlay)
            
            # Add the modified page to the writer
            writer.add_page(page)
        
        # Write the output PDF
        with open(output_pdf_path, 'wb') as output_file:
            writer.write(output_file)
            
        return True
        
    except Exception as e:
        print(f"❌ Error adding page numbers to {input_pdf_path}: {e}")
        import traceback
        traceback.print_exc()
        return False

def add_page_number_to_page(page, page_num):
    """Add page number to an existing PDF page as overlay."""
    from reportlab.pdfgen import canvas
    from io import BytesIO
    
    # Create a buffer for the PDF
    buffer = BytesIO()
    
    # Get page dimensions
    media_box = page.mediabox
    width = float(media_box.width)
    height = float(media_box.height)
    
    # Create a canvas with the same dimensions as the original page
    c = canvas.Canvas(buffer, pagesize=(width, height))
    
    # Draw the page number at the bottom center (as overlay)
    c.setFont("Helvetica", 9)
    c.drawCentredString(width / 2, 0.5 * cm, f"{page_num}")
    
    c.save()
    
    # Merge the page number overlay with the original page
    buffer.seek(0)
    number_page = PdfReader(buffer).pages[0]
    page.merge_page(number_page)

def debug_pdf_content(pdf_path):
    """Debug function to check PDF content."""
    try:
        reader = PdfReader(pdf_path)
        print(f"   🔍 DEBUG: {pdf_path} has {len(reader.pages)} pages")
        return True
    except Exception as e:
        print(f"   🔍 DEBUG: Error reading {pdf_path}: {e}")
        return False

def create_page_number_layer(width, height, page_num):
    """Create a PDF page with just the page number."""
    from reportlab.pdfgen import canvas
    from io import BytesIO
    
    # Create a buffer for the PDF
    buffer = BytesIO()
    
    # Create a canvas with the same dimensions as the original page
    c = canvas.Canvas(buffer, pagesize=(width, height))
    
    # Draw the page number at the bottom center
    c.setFont("Helvetica", 9)
    c.drawCentredString(width / 2, 0.5 * cm, f"{page_num}")
    
    c.save()
    
    # Return the page with the page number
    buffer.seek(0)
    return PdfReader(buffer).pages[0]

def combine_pdfs_with_continuous_numbers(component_files, output_path):
    """Combine individual component PDFs into final report with continuous page numbering."""
    try:
        # First, merge all components without page numbers
        temp_merged = os.path.join(TEMP_DIR, f"temp_merged_{os.path.basename(output_path)}")
        merger = PdfMerger()
        
        for component_file in component_files:
            if os.path.exists(component_file):
                merger.append(component_file)
        
        with open(temp_merged, 'wb') as output_file:
            merger.write(output_file)
        merger.close()
        
        print(f"      📄 Temporary merged file created: {os.path.getsize(temp_merged)} bytes")
        
        # Now add continuous page numbers to the merged document
        if add_continuous_page_numbers(temp_merged, output_path):
            print(f"      ✅ Page numbers added successfully: {os.path.getsize(output_path)} bytes")
            # Clean up temporary file
            try:
                os.remove(temp_merged)
            except:
                pass
            return True
        else:
            print(f"      ❌ Failed to add page numbers")
            return False
        
    except Exception as e:
        print(f"❌ Error combining PDFs with continuous numbering: {e}")
        import traceback
        traceback.print_exc()
        return False

def check_pdf_content(pdf_path, description):
    """Check if PDF has visible content."""
    try:
        reader = PdfReader(pdf_path)
        if len(reader.pages) == 0:
            print(f"   ⚠️ {description}: No pages")
            return False
        
        # Try to extract text from first page as a basic content check
        first_page = reader.pages[0]
        text = first_page.extract_text()
        has_text = len(text.strip()) > 0
        
        print(f"   🔍 {description}: {len(reader.pages)} pages, has text: {has_text}")
        if has_text:
            print(f"      Sample text: {text[:100]}...")
        return True
    except Exception as e:
        print(f"   ❌ {description}: Error reading - {e}")
        return False

# ===============================================================
# MAIN EXECUTION FUNCTION
# ===============================================================

def main():
    """Main function to generate complete reports using modular approach."""
    # Create directories
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    os.makedirs(TEMP_DIR, exist_ok=True)
    
    print("🚀 STARTING COMPREHENSIVE LEARNER REPORT GENERATION")
    print("📁 Using modular approach to avoid page overlap")
    print("=" * 60)
    
    # Load all data
    print("\n📥 LOADING DATA FROM GOOGLE SHEETS...")
    
    # Load learning areas data
    all_learners = []
    for area_name, url in LEARNING_AREA_LINKS.items():
        print(f"   📘 Processing {area_name}...")
        try:
            df = load_learning_area_sheet(url)
            learners = parse_learning_area(df, area_name)
            all_learners.extend(learners)
            print(f"   ✅ Loaded {len(learners)} learners")
        except Exception as e:
            print(f"   ❌ Error loading {area_name}: {e}")
    
    # Load totals data
    print(f"\n   📊 Loading Term 3 data...")
    term3_raw = load_and_flatten_totals(TOTALS_SHEET_LINKS["Term 3"])
    term3_df = reshape_totals_data(term3_raw)
    
    print(f"   📊 Loading Annual data...")
    annual_raw = load_and_flatten_totals(TOTALS_SHEET_LINKS["Annual"])
    annual_df = reshape_totals_data(annual_raw)
    
    print(f"   ✅ Term 3: {len(term3_df)} records")
    print(f"   ✅ Annual: {len(annual_df)} records")
    
    if not all_learners:
        print("❌ No learner data found!")
        return
    
    # Group learners by admission number and grade - CORRECTED VERSION
    learners_by_grade = {}
    for learner in all_learners:
        grade = learner["Grade"]
        adm = learner["Admission No"]
        name = learner["Name"]
    
        # Skip learners with invalid names
        if not name or str(name).strip().lower() == "name":
            continue
        
        if grade not in learners_by_grade:
            learners_by_grade[grade] = {}
    
        if adm not in learners_by_grade[grade]:
            learners_by_grade[grade][adm] = []
    
        # Add ALL learning areas for this learner
        learners_by_grade[grade][adm].append(learner)

    print(f"\n📊 ORGANIZING BY GRADE...")
    if not learners_by_grade:
        print("❌ No valid learners found after grouping!")
        return
    
    for grade in sorted(learners_by_grade.keys()):
        print(f"   🎓 Grade {grade}: {len(learners_by_grade[grade])} learners")

    # Debug: Check how many learning areas per learner
    print(f"\n📊 LEARNING AREAS PER LEARNER:")
    for grade, grade_learners in learners_by_grade.items():
        for adm, learner_records in grade_learners.items():
            learning_areas = [la["Learning Area"] for la in learner_records]
            print(f"   🎓 {learner_records[0]['Name']} ({adm}): {len(learner_records)} learning areas - {', '.join(learning_areas)}")
        
    
    print(f"\n📊 ORGANIZING BY GRADE...")
    for grade in sorted(learners_by_grade.keys()):
        print(f"   🎓 Grade {grade}: {len(learners_by_grade[grade])} learners")
    
    # Generate reports using modular approach
    print(f"\n🖨️ GENERATING COMPLETE REPORTS (MODULAR APPROACH)...")
    total_generated = 0
    
    for grade, grade_learners in learners_by_grade.items():
        grade_folder = f"Grade_{grade.replace(' ', '_')}"
        grade_path = os.path.join(OUTPUT_DIR, grade_folder)
        
        # Create subfolders for PDFs and Word documents
        pdf_subfolder = os.path.join(grade_path, "PDF_Reports")
        word_subfolder = os.path.join(grade_path, "Word_Reports")
        
        os.makedirs(pdf_subfolder, exist_ok=True)
        os.makedirs(word_subfolder, exist_ok=True)

        print(f"\n🎓 PROCESSING GRADE {grade}:")
        print(f"   📁 Output folder: {grade_folder}")
        print(f"   📄 PDF subfolder: {pdf_subfolder}")
        print(f"   📝 Word subfolder: {word_subfolder}")
        
        grade_count = 0
        for adm, learner_records in grade_learners.items():
            learner = learner_records[0]
            name = learner["Name"]
            
            safe_name = name.replace(" ", "_")
            final_pdf_filename = f"{grade}_{safe_name}_Complete_Report.pdf"
            final_pdf_path = os.path.join(pdf_subfolder, final_pdf_filename)
            
            # Generate individual components
            component_files = []
            
            # 1. Cover Page
            cover_path = os.path.join(TEMP_DIR, f"cover_{safe_name}.pdf")
            print(f"   📄 Generating cover page...")
            if generate_cover_page(learner, cover_path, LOGO_PATH):
                component_files.append(cover_path)
            
            # 2. Learning Areas
            learning_path = os.path.join(TEMP_DIR, f"learning_{safe_name}.pdf")
            print(f"   📊 Generating learning areas...")
            if generate_learning_areas(learner_records, learning_path):
                component_files.append(learning_path)
            
            # 3. Totals & Comments
            totals_path = os.path.join(TEMP_DIR, f"totals_{safe_name}.pdf")
            print(f"   📈 Generating totals and comments...")
            if generate_totals_and_comments(learner, term3_df, annual_df, totals_path):
                component_files.append(totals_path)
            
            # Combine all components WITH CONTINUOUS PAGE NUMBERING
            if len(component_files) == 3:
                print(f"   🔄 Combining components with continuous page numbering...")

                # Debug: Check if component files have content
                for i, comp_file in enumerate(component_files):
                    desc = ["Cover", "Learning Areas", "Totals & Comments"][i]
                    check_pdf_content(comp_file, desc)

                if combine_pdfs_with_continuous_numbers(component_files, final_pdf_path):

                    # Check final output
                    check_pdf_content(final_pdf_path, "Final Report")
                    print(f"   ✅ {name} (continuous numbering applied)")

                    # GENERATE WORD DOCUMENT
                    word_filename = f"{grade}_{safe_name}_Complete_Report.docx"
                    word_doc_path = os.path.join(word_subfolder, word_filename) # using word_path variable from above

                    print(f"   📝 Generating Word document...")
                    if generate_complete_word_report(learner_records, term3_df, annual_df, word_doc_path):
                        print(f"   ✅ {name} (Word document generated)")

                    grade_count += 1
                    total_generated += 1
                else:
                    print(f"   ❌ Failed to combine: {name}")
            else:
                print(f"   ❌ Missing components for: {name}")
                print(f"      Generated {len(component_files)}/3 components")
        
        print(f"   📄 Generated {grade_count} reports for Grade {grade}")
        
        # Clean up temporary files for this grade
        temp_files = glob.glob(os.path.join(TEMP_DIR, "*.pdf"))
        for temp_file in temp_files:
            try:
                os.remove(temp_file)
            except:
                pass
    
    # Clean up temp directory
    try:
        os.rmdir(TEMP_DIR)
    except:
        pass
    
    print(f"\n🎉 COMPLETED SUCCESSFULLY!")
    print("=" * 60)
    print(f"📊 TOTAL REPORTS GENERATED: {total_generated}")
    print(f"📁 OUTPUT DIRECTORY: {OUTPUT_DIR}")
    print(f"📂 ORGANIZED BY: Grade folders")
    print("\n📋 REPORT COMPONENTS INCLUDED:")
    print("   1. Cover Page with Biodata & Signatures")
    print("   2. Learning Areas Performance Tables") 
    print("   3. Term 3 & Annual Summary Tables")
    print("   4. Teacher Comments & Assessment Page")
    print(f"\n💡 APPROACH: Generated components separately and merged with CONTINUOUS PAGE NUMBERING")
    print(f"📄 OUTPUT FORMATS: PDF (with continuous numbering) + Word Document")
    print(f"📁 ORGANIZED BY: Grade folders → PDF_Reports / Word_Reports subfolders")

if __name__ == "__main__":
    main()