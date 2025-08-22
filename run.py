#!/usr/bin/env python3
"""
Simple launcher for the Cover Letter Generator application.
"""

import sys
import subprocess

def check_dependencies():
    """Check if required packages are installed."""
    try:
        import PyQt5
        import docx
        return True
    except ImportError as e:
        print(f"Missing dependency: {e}")
        print("Please install requirements: pip install -r requirements.txt")
        return False

def main():
    if not check_dependencies():
        sys.exit(1)
    
    # Import and run the main application
    from cover_letter_generator import main as run_app
    run_app()

if __name__ == "__main__":
    main()