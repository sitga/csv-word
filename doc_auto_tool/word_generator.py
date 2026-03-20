"""
Word Document Generator Module

This module provides functionality to generate Word documents from CSV data
using templates. It supports creating titles, paragraphs, and tables in the
generated documents.
"""

import csv
from typing import List, Dict, Any, Optional
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH


class WordGenerator:
    """
    A class to generate Word documents from CSV data and templates.

    Attributes:
        template_path (Optional[Path]): Path to the Word template file
        document (Document): The Word document object being created
    """

    def __init__(self, template_path: Optional[str] = None):
        """
        Initialize the WordGenerator with an optional template.

        Args:
            template_path: Path to the Word template file (.docx), defaults to None
        """
        self.template_path = Path(template_path) if template_path else None
        self.document = Document(template_path) if template_path else Document()

    def read_csv_data(self, csv_path: str) -> List[Dict[str, Any]]:
        """
        Read data from a CSV file and return as a list of dictionaries.

        Args:
            csv_path: Path to the CSV file

        Returns:
            List of dictionaries where each dictionary represents a row

        Raises:
            FileNotFoundError: If the CSV file doesn't exist
            csv.Error: If there's an error reading the CSV file
        """
        csv_path = Path(csv_path)
        if not csv_path.exists():
            raise FileNotFoundError(f"CSV file not found: {csv_path}")

        data = []
        try:
            with open(csv_path, 'r', encoding='utf-8') as file:
                reader = csv.DictReader(file)
                for row in reader:
                    data.append(row)
            return data
        except csv.Error as e:
            raise csv.Error(f"Error reading CSV file: {e}")

    def add_title(self, text: str, level: int = 1) -> None:
        """
        Add a title to the document.

        Args:
            text: The title text
            level: Heading level (1-9), defaults to 1
        """
        self.document.add_heading(text, level=level)

    def add_paragraph(self, text: str, style: Optional[str] = None) -> None:
        """
        Add a paragraph to the document.

        Args:
            text: The paragraph text
            style: Optional style to apply to the paragraph
        """
        self.document.add_paragraph(text, style=style)

    def add_table(self, data: List[Dict[str, Any]], 
                  headers: Optional[List[str]] = None) -> None:
        """
        Add a table to the document from the given data.

        Args:
            data: List of dictionaries containing the table data
            headers: Optional list of headers, defaults to keys of first row
        """
        if not data:
            return

        # Use provided headers or extract from first row
        if headers is None:
            headers = list(data[0].keys())

        # Create table
        table = self.document.add_table(rows=1, cols=len(headers))
        table.style = 'Table Grid'

        # Add headers
        hdr_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            hdr_cells[i].text = header
            # Bold header text
            for paragraph in hdr_cells[i].paragraphs:
                for run in paragraph.runs:
                    run.bold = True

        # Add data rows
        for row in data:
            row_cells = table.add_row().cells
            for i, header in enumerate(headers):
                row_cells[i].text = str(row.get(header, ''))

    def generate_report(self, csv_path: str, title: str = "Report") -> None:
        """
        Generate a complete report from CSV data.

        Args:
            csv_path: Path to the CSV file
            title: Report title, defaults to "Report"
        """
        data = self.read_csv_data(csv_path)
        
        # Add title
        self.add_title(title)
        
        # Add summary paragraph
        self.add_paragraph(f"This report contains data from {csv_path}. "
                          f"Total records: {len(data)}")
        
        # Add table with data
        self.add_table(data)

    def save(self, output_path: str) -> None:
        """
        Save the generated document to the specified path.

        Args:
            output_path: Path where the document should be saved

        Raises:
            IOError: If there's an error saving the document
        """
        output_path = Path(output_path)
        try:
            self.document.save(output_path)
        except IOError as e:
            raise IOError(f"Error saving document: {e}")
