---

### 📄 Файл `README.en.md` (Английский)

```markdown
# 🔍 Double Finder

**Tool for detecting patient mix-up risks in a hospital**

**Python:** 3.8+ | **License:** MIT | **Version:** 6.0

🇬🇧 [English](README.en.md) | 🇷🇺 [Русский](README.md)

---

## 📋 About

Double Finder is a Python script for analyzing Excel exports from a Medical Information System (MIS). It identifies patients who may be confused due to:

- **Full name match**
- **Surname and initials match**
- **Full surname match**
- **Partial surname match** (Levenshtein distance = 1, first letter is the same)

The script accounts for **patients being in the same department simultaneously** and generates a detailed Excel report with analytics.

---

## 🎯 Why is this needed?

Patients with identical or similar surnames may be hospitalized simultaneously. This creates a risk of medical errors — patients can be confused.

**Double Finder helps to:**
- Assess the scale of the problem
- Identify departments with the highest risk
- Justify the implementation of protective measures
- Monitor dynamics and verify the effectiveness of changes

---

## 🚀 Quick Start

### 1. Install dependencies

```bash```
pip install pandas openpyxl python-Levenshtein

2. Prepare data

Place the Excel export from your MIS into the data/ folder.

Required columns:

    Surname, Name, Patronymic

    Date of birth

    Admission date, Discharge date

    Admission department, Actual discharge department

    Medical record number

3. Run the script
bash

python double_finder_v_6.py

A dialog box will open for selecting the Excel file.
4. Results

The report will appear in the reports/ folder:
text

reports/risk_report_YYYYMMDD_HHMMSS.xlsx

## 📊 Report Structure

The Excel report contains 4 sheets:
Sheet	Content
By Department	Summary of risk groups by department
By Hospital	Overall summary for the entire hospital
By Surname	Each patient in a separate row with group size
Risk Statistics	Analytical metrics (daily load, frequency, duration)

Sample metrics (from real data):
Metric	Value
Daily active risk groups	6.75
Daily patients at risk	13.5
New situation arises	every 1.1 days
Average risk duration	7.3 days
Risk per 1000 hospitalizations	25.8

## 📁 Project Structure
text

double_finder/
├── data/                              # Source data
│   └── patient_test.xlsx              # Excel file with patients
├── reports/                           # Analysis results
│   └── risk_report_YYYYMMDD_HHMMSS.xlsx  # Report (4 sheets)
├── double_finder_v_6.py               # Main script
├── README.md                          # Documentation
└── requirements.txt                   # Dependencies

## 🛠️ Technical Details
Algorithms
Function	Description
parse_date()	Parsing dates in formats DD.MM.YYYY, YYYY-MM-DD, DD-MM-YYYY
levenshtein_similar()	Levenshtein distance = 1, first letter is the same
is_overlap()	Checks overlapping hospitalization periods
classify_similarity()	Determines similarity type (4 levels)
is_same_person()	Excludes duplicates (full name + date of birth)
get_period_days()	Calculates the actual period duration
Dependencies
bash

pandas >= 1.3.0
openpyxl >= 3.0.0
python-Levenshtein >= 0.12.0

## 📈 Statistics

Your main metric formula:
text

Daily active risk groups = Total overlap time / Period duration

Additional metrics:
Metric	Formula
Risk population	patient-days / period
Frequency	number_of_groups / period
Duration	sum_overlap_days / number_of_groups
Risk per 1000 hospitalizations	(groups / hospitalizations) × 1000

## 🔧 Versioning
Version	Date	Changes
v.1.0	10.06.2026	Basic name match search
v.1.1	10.06.2026	Added hospitalization overlap check
v.1.2	11.06.2026	Added "By Surname" sheet
v.2.0	11.06.2026	Excluded duplicates (full name + DOB)
v.4.0	12.06.2026	Added "Group Size" column
v.5.0	12.06.2026	Extended terminal statistics
v.6.0	12.06.2026	File selection via dialog box

File name format: double_finder_v{MAJOR}.{MINOR}.py

Documentation at the beginning of the file:
python

"""
Double Finder v6.0
Finding patients at risk of confusion in a hospital
"""

## 🤝 Contributing

If you'd like to improve the script:

    Fork the repository

    Create a branch for your feature:
    bash

    git checkout -b feature/amazing-feature

    Commit your changes:
    bash

    git commit -m 'Add some amazing feature'

    Push to the branch:
    bash

    git push origin feature/amazing-feature

    Create a Pull Request

## 📄 License

Distributed under the MIT License. See the LICENSE file for details.

## 📧 Contacts

    ✉️ Email: skokovso@ya.ru

    🖥️ GitVerse: gitverse.ru/skokovso

    🐛 Report an issue: GitVerse Issues

    🔗 GitHub: github.com/skokovso/DoubleFinder

