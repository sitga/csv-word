#!/usr/bin/env python3
"""
Document Automation Tool - Main Module

This module provides the command line interface for the document automation tool.
It supports:
1. Generating Word reports from CSV data
2. Converting Word documents to PDF
3. Merging multiple PDF files
"""

import click
from pathlib import Path
from typing import Optional, List
from .word_generator import WordGenerator
from .pdf_processor import PDFProcessor


@click.group()
@click.version_option(version="1.0.0")
def cli() -> None:
    """Document Automation Tool - Generate Word reports and process PDFs"""
    pass


@cli.command()
@click.option('--csv', required=True, help='Path to input CSV file')
@click.option('--template', help='Path to Word template file (.docx)')
@click.option('--output', required=True, help='Path to output Word document (.docx)')
@click.option('--title', default='Report', help='Report title')
def generate_word(csv: str, template: Optional[str], output: str, title: str) -> None:
    """Generate a Word report from CSV data"""
    try:
        generator = WordGenerator(template)
        generator.generate_report(csv, title)
        generator.save(output)
        click.echo(f"Successfully generated Word document: {output}")
    except Exception as e:
        click.echo(f"Error: {e}", err=True)
        raise click.Abort()


@cli.command()
@click.option('--word', required=True, help='Path to input Word document (.docx)')
@click.option('--output', help='Path to output PDF file (default: same directory as Word file)')
def word_to_pdf(word: str, output: Optional[str]) -> None:
    """Convert a Word document to PDF"""
    try:
        processor = PDFProcessor()
        
        # Determine output directory if output path is not provided
        output_dir = None
        if output:
            output_path = Path(output)
            output_dir = output_path.parent
            output_name = output_path.name
            if not output_name.endswith('.pdf'):
                output = str(output_dir / f"{output_path.stem}.pdf")
        
        pdf_path = processor.word_to_pdf(word, output_dir)
        
        # Rename if custom output path was provided
        if output and Path(pdf_path) != Path(output):
            Path(pdf_path).rename(output)
            pdf_path = output
            
        click.echo(f"Successfully converted to PDF: {pdf_path}")
    except Exception as e:
        click.echo(f"Error: {e}", err=True)
        raise click.Abort()


@cli.command()
@click.option('--pdfs', required=True, multiple=True, help='Paths to PDF files to merge (can specify multiple times)')
@click.option('--output', required=True, help='Path to output merged PDF file')
def merge_pdfs(pdfs: List[str], output: str) -> None:
    """Merge multiple PDF files into one"""
    try:
        processor = PDFProcessor()
        merged_path = processor.merge_pdfs(list(pdfs), output)
        click.echo(f"Successfully merged PDFs into: {merged_path}")
    except Exception as e:
        click.echo(f"Error: {e}", err=True)
        raise click.Abort()


@cli.command()
@click.option('--csv', required=True, help='Path to input CSV file')
@click.option('--template', help='Path to Word template file (.docx)')
@click.option('--output', required=True, help='Path to output PDF file')
@click.option('--title', default='Report', help='Report title')
def generate_pdf(csv: str, template: Optional[str], output: str, title: str) -> None:
    """Generate a PDF report directly from CSV data (Word -> PDF)"""
    try:
        # Generate Word document first
        generator = WordGenerator(template)
        generator.generate_report(csv, title)
        
        # Save to temporary Word file
        temp_word = Path(output).with_suffix('.docx')
        generator.save(str(temp_word))
        click.echo(f"Generated temporary Word document: {temp_word}")
        
        # Convert to PDF
        processor = PDFProcessor()
        pdf_path = processor.word_to_pdf(str(temp_word))
        
        # Move to desired output location
        if Path(pdf_path) != Path(output):
            Path(pdf_path).rename(output)
            pdf_path = output
            
        # Clean up temporary Word file
        temp_word.unlink(missing_ok=True)
        
        click.echo(f"Successfully generated PDF report: {pdf_path}")
    except Exception as e:
        click.echo(f"Error: {e}", err=True)
        raise click.Abort()


if __name__ == '__main__':
    cli()
