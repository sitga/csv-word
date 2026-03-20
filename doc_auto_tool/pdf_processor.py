"""
PDF Processor Module

This module provides functionality to convert Word documents to PDF
and merge multiple PDF files into a single document.
"""

import os
import subprocess
import sys
from typing import List
from pathlib import Path
from PyPDF2 import PdfMerger


class PDFProcessor:
    """
    A class to handle PDF operations including Word to PDF conversion and PDF merging.

    Attributes:
        libreoffice_path (str): Path to LibreOffice executable for Word to PDF conversion
    """

    def __init__(self):
        """Initialize the PDFProcessor."""
        self.libreoffice_path = self._find_libreoffice()

    def _find_libreoffice(self) -> str:
        """
        Find the LibreOffice executable path.

        Returns:
            Path to LibreOffice executable

        Raises:
            RuntimeError: If LibreOffice is not found
        """
        # Common LibreOffice paths
        paths = [
            "libreoffice",
            "soffice",
            "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
            "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
            "/usr/bin/libreoffice",
            "/usr/bin/soffice",
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        ]

        for path in paths:
            try:
                result = subprocess.run(
                    [path, "--version"],
                    capture_output=True,
                    text=True,
                    check=False
                )
                if result.returncode == 0:
                    return path
            except (FileNotFoundError, PermissionError):
                continue

        raise RuntimeError(
            "LibreOffice not found. Please install LibreOffice to use Word to PDF conversion. "
            "Download from: https://www.libreoffice.org/download/download-libreoffice/"
        )

    def word_to_pdf(self, word_path: str, output_dir: Optional[str] = None) -> str:
        """
        Convert a Word document to PDF using LibreOffice.

        Args:
            word_path: Path to the Word document
            output_dir: Directory to save the PDF, defaults to same directory as Word file

        Returns:
            Path to the generated PDF file

        Raises:
            FileNotFoundError: If the Word file doesn't exist
            RuntimeError: If conversion fails
        """
        word_path = Path(word_path)
        if not word_path.exists():
            raise FileNotFoundError(f"Word file not found: {word_path}")

        if word_path.suffix.lower() not in ['.docx', '.doc']:
            raise ValueError(f"Invalid file format: {word_path.suffix}. Expected .docx or .doc")

        # Set output directory
        if output_dir:
            output_dir = Path(output_dir)
            output_dir.mkdir(parents=True, exist_ok=True)
        else:
            output_dir = word_path.parent

        # Generate output PDF path
        pdf_path = output_dir / f"{word_path.stem}.pdf"

        # Run LibreOffice conversion
        try:
            result = subprocess.run(
                [
                    self.libreoffice_path,
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(output_dir),
                    str(word_path)
                ],
                capture_output=True,
                text=True,
                check=True
            )

            if not pdf_path.exists():
                raise RuntimeError(f"PDF file was not generated: {pdf_path}")

            return str(pdf_path)

        except subprocess.CalledProcessError as e:
            raise RuntimeError(f"Word to PDF conversion failed: {e.stderr}")

    def merge_pdfs(self, pdf_paths: List[str], output_path: str) -> str:
        """
        Merge multiple PDF files into a single PDF.

        Args:
            pdf_paths: List of paths to PDF files to merge
            output_path: Path to save the merged PDF

        Returns:
            Path to the merged PDF file

        Raises:
            FileNotFoundError: If any PDF file doesn't exist
            ValueError: If no PDF paths are provided
            RuntimeError: If merging fails
        """
        if not pdf_paths:
            raise ValueError("No PDF files provided for merging")

        # Validate all PDF files exist
        for path in pdf_paths:
            pdf_path = Path(path)
            if not pdf_path.exists():
                raise FileNotFoundError(f"PDF file not found: {pdf_path}")
            if pdf_path.suffix.lower() != '.pdf':
                raise ValueError(f"Invalid file format: {pdf_path.suffix}. Expected .pdf")

        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)

        try:
            merger = PdfMerger()

            for path in pdf_paths:
                merger.append(path)

            merger.write(str(output_path))
            merger.close()

            return str(output_path)

        except Exception as e:
            raise RuntimeError(f"PDF merging failed: {e}")

    def is_pdf_file(self, file_path: str) -> bool:
        """
        Check if a file is a PDF file.

        Args:
            file_path: Path to the file

        Returns:
            True if the file is a PDF, False otherwise
        """
        path = Path(file_path)
        return path.exists() and path.suffix.lower() == '.pdf'
