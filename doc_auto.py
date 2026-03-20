#!/usr/bin/env python3
"""
Document Automation Tool - Entry Point

This script serves as the main entry point for the document automation tool.
It imports and runs the CLI from the doc_auto_tool package.
"""

import sys
from pathlib import Path

# Add the project root to the Python path
sys.path.insert(0, str(Path(__file__).parent))

from doc_auto_tool.main import cli

if __name__ == '__main__':
    cli()
