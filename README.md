# Google Sheets Class Report PDF Generator

A Python-based automation tool that reads student class report data from Google Sheets and generates professionally formatted PDF reports using ReportLab.

## Project Overview

This project automates the process of generating class report PDFs from data stored in Google Sheets.

Instead of manually preparing and formatting reports, the Python application retrieves the spreadsheet data, identifies student records and subject details, and generates a structured PDF document.

## Features

- **Google Sheets Integration:** Reads class report data directly from Google Sheets.
- **Automatic Data Detection:** Identifies student records, subject groups and relevant headings.
- **Dynamic Table Generation:** Creates formatted tables based on the available spreadsheet data.
- **Automatic Column Sizing:** Adjusts column widths and font sizes for better readability.
- **Faculty Details:** Identifies and includes faculty and signature details where available.
- **Multi-page PDF Generation:** Generates reports across multiple pages when required.
- **Landscape A4 Layout:** Produces neatly formatted PDF reports.

## Technologies Used

- Python
- Google Sheets API
- Google Service Account Authentication
- gspread
- Google Auth
- ReportLab

## Project Structure

```text
Google-Sheets-Class-Report-PDF-Generator/
│
├── Class_report.py
├── requirements.txt
├── README.md
└── .gitignore
```

## Installation

### 1. Clone the repository

```bash
git clone https://github.com/Jabastin07/Google-Sheets-Class-Report-PDF-Generator.git
```

### 2. Open the project folder

```bash
cd Google-Sheets-Class-Report-PDF-Generator
```

### 3. Create a virtual environment (recommended)

```bash
python -m venv .venv
```

Activate it on Windows:

```bash
.venv\Scripts\activate
```

### 4. Install dependencies

```bash
pip install -r requirements.txt
```

## Google Sheets Configuration

1. Create or select a Google Cloud project.
2. Enable the Google Sheets API and Google Drive API.
3. Create a Google Service Account.
4. Download its JSON credentials file.
5. Place the credentials file in your local project folder.
6. Share your Google Sheet with the service account email address.

**Important:** Keep your credentials file private. Never upload service account credentials or private student data to GitHub.

## Usage

Run the Python program:

```bash
python Class_report.py
```

You can also provide the spreadsheet name, credentials file and output PDF filename:

```bash
python Class_report.py "SHEET NAME" credentialsIA.json output.pdf
```

The generated PDF will be saved using the specified output filename.

## Output

The application generates a structured class report PDF containing student details, subject information, faculty details and signature sections where available.

## Author

**Jabastin M.**

B.E. Computer Science and Engineering (Data Science)

GitHub: [Jabastin07](https://github.com/Jabastin07)

---

*This project demonstrates Python automation, Google Sheets integration, data processing and automated PDF report generation.*
