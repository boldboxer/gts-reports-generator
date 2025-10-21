# Learner Report Generator

A comprehensive Python application for generating learner performance reports from Google Sheets data. This modular system creates professional PDF and Word documents with continuous page numbering and consistent formatting.

##  Features

- **Multi-format Output**: Generates both PDF and Word document reports
- **Modular Architecture**: Creates report components separately to avoid page overlap
- **Continuous Page Numbering**: Automatically numbers pages across all components
- **Google Sheets Integration**: Pulls data directly from Google Sheets URLs
- **Grade-based Organization**: Outputs organized by grade folders with subfolders for PDF/Word
- **Data Validation**: Includes sanity checks to validate data structure before generation

## 📁 Project Structure

learner-report-generator/\
├── main.py # Main report generation script\
├── sanity_check.py # Data validation and structure checking\
├── grade_links.json # Configuration for grade-specific Google Sheets\
├── school_logo.png # School logo for cover pages\
├── requirements.txt # Python dependencies\
└── [README.md](https://readme.md/) # This file


## 🛠️ Installation

1. **Clone the repository**:
   ```bash
   git clone <your-repo-url>
   cd learner-report-generator

1.  Install dependencies:

    ```bash
    pip install -r requirements.txt

2.  Configure your grade links in `grade_links.json`:

    ```json

    {
      "Grade 3": {
        "LEARNING_AREA_LINKS": {
          "Mathematical Activities": "https://docs.google.com/spreadsheets/d/...",
          "English Activities": "https://docs.google.com/spreadsheets/d/...",
          "Kiswahili Activities": "https://docs.google.com/spreadsheets/d/..."
        },
        "TOTALS_SHEET_LINKS": {
          "Term 3": "https://docs.google.com/spreadsheets/d/...",
          "Annual": "https://docs.google.com/spreadsheets/d/..."
        }
      }
    }

📊 Usage
--------

### 1\. Data Validation

Always run the sanity check first to validate your Google Sheets structure:

    
    python sanity_check.py

### 2\. Report Generation

After validation passes, generate the complete reports:


    python main.py

### 3\. Configuration

Set your processing preferences in `main.py`:

    python
    # CONFIGURATION - Set which data to process
    PROCESS_TERM_3 = False    # Set to False to skip Term 3 data
    PROCESS_ANNUAL = True     # Set to False to skip Annual data
    CURRENT_GRADE = "Grade 3" # Set the target grade level

📋 Report Components
--------------------

Each learner receives a comprehensive report including:

| Component | Description | Format |
| --- | --- | --- |
| Cover Page | Biodata, parent/guardian details, signatures | PDF/Word |
| Learning Areas | Strands, sub-strands, performance levels (E.E, M.E, A.E, B.E) | PDF/Word |
| Term Summary | Term 3 results with averages and comments | PDF/Word |
| Annual Summary | Year-end performance summary | PDF/Word |
| Teacher Assessment | Comments, behavior notes, recommendations | PDF/Word |

🎯 Output Structure
-------------------

Reports are organized in the `Complete_Reports` directory:

```
Complete_Reports/
└── Grade_Grade_3/
    ├── PDF_Reports/
    │   ├── Grade_3_Learner_Name_Complete_Report.pdf
    │   └── ...
    └── Word_Reports/
        ├── Grade_3_Learner_Name_Complete_Report.docx
        └── ...
```

🔧 Data Requirements
--------------------

### Learning Area Sheets

-   Header Format: 3-row header structure

-   Required Columns: Term, Year, Admission No, Name, Grade, Comment, Total

-   Strand Structure: Strand → Sub-strand hierarchy in columns

### Totals Sheets

-   Header Format: 2-row header structure

-   Required Columns: Admission No, Name, Grade, Learning Area scores

-   Score Columns: Term/Exam 1, 2, 3, Average, Comment

⚠️ Common Issues & Solutions
----------------------------

| Issue | Cause | Solution |
| --- | --- | --- |
| `Admission numbers loaded as floats` | Numeric values converted to floats | Script automatically handles conversion |
| `Mixed admission number formats` | Inconsistent data types | Use consistent string formatting |
| `No common admission numbers` | Grade formatting mismatches | Ensure consistent grade labels |
| `Missing metadata columns` | Incorrect header structure | Verify 3-row header format |

 Data Quality Checklist
-------------------------

Before running the generator, ensure your Google Sheets have:

-   ✔️ Consistent grade labels (no leading/trailing spaces)

-   ✔️ Admission numbers as text (not numeric with .0 suffixes)

-   ✔️ Complete header rows (3 rows for learning areas, 2 for totals)

-   ✔️ No blank rows between data

-   ✔️ Consistent column naming conventions

 Customization
----------------

### School Branding

Replace `school_logo.png` with your institution's logo for custom cover pages.

### Styling

Modify the style constants in the Word document functions:

```
WIDTH_SCALE = 0.60     # Table width adjustment
FONT_SCALE = 1.3       # Font size multiplier
LINE_SPACING = 1.1     # Row height adjustment
```

📄 Dependencies
---------------

python

# Core PDF/Word Generation
reportlab >= 3.6.12
python-docx >= 1.1.0
pypdf2 >= 3.0.1

# Data Processing
pandas >= 2.0.0
numpy >= 1.24.0

# Additional Utilities
requests >= 2.31.0

🤝 Contributing
---------------

1.  Fork the repository

2.  Create a feature branch (`git checkout -b feature/improvement`)

3.  Commit changes (`git commit -am 'Add new feature'`)

4.  Push to branch (`git push origin feature/improvement`)

5.  Create a Pull Request

📞 Support
----------

For issues with:

-   Data structure: Run `python sanity_check.py` for detailed validation

-   Report generation: Check console logs for specific error messages

-   Google Sheets access: Verify sharing permissions and URL formats

License
----------

This project is licensed under the MIT License - see the LICENSE file for details.

```
This README provides:
- Clear installation and usage instructions
- Visual tables for easy reference
- Code formatting for configuration examples
- Troubleshooting guides
- Comprehensive project overview
- Professional structure suitable for GitHub
```


