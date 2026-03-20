# Document Automation Tool

A Python-based document automation tool that generates Word reports from CSV data, converts Word documents to PDF, and merges multiple PDF files.

## Features

- Generate Word reports with titles, paragraphs, and tables from CSV data
- Convert Word documents (.docx) to PDF
- Merge multiple PDF files into a single document
- Command-line interface for easy automation
- Comprehensive error handling and user-friendly messages

## Requirements

- Python 3.8+
- LibreOffice (for Word to PDF conversion) - [Download](https://www.libreoffice.org/download/download-libreoffice/)

## Installation

1. Clone or download this repository

2. Create and activate a virtual environment:
   ```bash
   python -m venv venv
   
   # Windows
   venv\Scripts\activate
   
   # Linux/macOS
   source venv/bin/activate
   ```

3. Install dependencies:
   ```bash
   pip install python-docx PyPDF2 pandas click
   ```

4. Install LibreOffice (required for Word to PDF conversion):
   - Download from: https://www.libreoffice.org/download/download-libreoffice/
   - Install with default settings

## Usage

The tool provides four main commands:

### 1. Generate Word Report from CSV

```bash
python doc_auto.py generate-word --csv <CSV_FILE> --output <OUTPUT_DOCX> [--template <TEMPLATE_DOCX>] [--title <REPORT_TITLE>]
```

**Example:**
```bash
python doc_auto.py generate-word --csv sample_data.csv --output report.docx --title "Employee Report"
```

### 2. Convert Word to PDF

```bash
python doc_auto.py word-to-pdf --word <INPUT_DOCX> [--output <OUTPUT_PDF>]
```

**Example:**
```bash
python doc_auto.py word-to-pdf --word report.docx --output report.pdf
```

### 3. Merge Multiple PDFs

```bash
python doc_auto.py merge-pdfs --pdfs <PDF1> --pdfs <PDF2> ... --output <MERGED_PDF>
```

**Example:**
```bash
python doc_auto.py merge-pdfs --pdfs part1.pdf --pdfs part2.pdf --output full_report.pdf
```

### 4. Generate PDF Report Directly (Word -> PDF)

```bash
python doc_auto.py generate-pdf --csv <CSV_FILE> --output <OUTPUT_PDF> [--template <TEMPLATE_DOCX>] [--title <REPORT_TITLE>]
```

**Example:**
```bash
python doc_auto.py generate-pdf --csv sample_data.csv --output report.pdf --title "Employee Report"
```

## Command Options

### Global Options
- `--help`: Show help message and exit
- `--version`: Show version information and exit

### generate-word Options
- `--csv TEXT`: Path to input CSV file (required)
- `--template TEXT`: Path to Word template file (.docx) (optional)
- `--output TEXT`: Path to output Word document (.docx) (required)
- `--title TEXT`: Report title (default: "Report")

### word-to-pdf Options
- `--word TEXT`: Path to input Word document (.docx) (required)
- `--output TEXT`: Path to output PDF file (optional, defaults to same directory as Word file)

### merge-pdfs Options
- `--pdfs TEXT`: Paths to PDF files to merge (multiple, required)
- `--output TEXT`: Path to output merged PDF file (required)

### generate-pdf Options
- `--csv TEXT`: Path to input CSV file (required)
- `--template TEXT`: Path to Word template file (.docx) (optional)
- `--output TEXT`: Path to output PDF file (required)
- `--title TEXT`: Report title (default: "Report")

## Project Structure

```
csv-word/
├── doc_auto_tool/
│   ├── __init__.py          # Package initialization
│   ├── word_generator.py    # Word document generation module
│   ├── pdf_processor.py     # PDF processing module
│   └── main.py              # Command-line interface
├── doc_auto.py              # Main entry point
├── sample_data.csv          # Sample CSV data
├── README.md                # This file
└── requirements.txt         # Python dependencies
```

## Error Handling

The tool includes comprehensive error handling for common issues:

- File not found errors
- Invalid file formats
- Missing dependencies (LibreOffice)
- CSV parsing errors
- PDF merging errors

All errors include user-friendly messages to help diagnose and fix issues.

## Examples

### Complete Workflow Example

1. Generate a Word report from CSV:
   ```bash
   python doc_auto.py generate-word --csv sample_data.csv --output employees.docx --title "Employee Directory"
   ```

2. Convert the Word report to PDF:
   ```bash
   python doc_auto.py word-to-pdf --word employees.docx
   ```

3. Merge multiple PDFs:
   ```bash
   python doc_auto.py merge-pdfs --pdfs cover.pdf --pdfs employees.pdf --pdfs appendix.pdf --output full_report.pdf
   ```

### Using a Template

You can use a custom Word template with your own styling:

1. Create a Word document (.docx) with your desired styling (fonts, colors, headers, footers, etc.)

2. Generate a report using your template:
   ```bash
   python doc_auto.py generate-word --csv sample_data.csv --template my_template.docx --output report.docx --title "Sales Report"
   ```

## Troubleshooting

### "LibreOffice not found" Error

If you see this error when trying to convert Word to PDF:

1. Make sure LibreOffice is installed
2. Try adding LibreOffice to your system PATH
3. Or specify the full path to soffice.exe in the `pdf_processor.py` file

### PDF Conversion Issues

- Ensure your Word document is not corrupted
- Try opening and saving the Word document manually before conversion
- Check that LibreOffice has permissions to read/write in the output directory

### CSV Format Issues

- Ensure your CSV file has a header row
- Ensure all rows have the same number of columns
- Check for special characters that might cause parsing issues

## License

MIT
