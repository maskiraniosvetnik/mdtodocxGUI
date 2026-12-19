#!/bin/bash
# Script to run the Markdown to DOCX GUI Converter

cd "$(dirname "$0")"

# Check if Python 3 is available
if command -v python3 &> /dev/null; then
    PYTHON=python3
elif command -v python &> /dev/null; then
    PYTHON=python
else
    echo "Error: Python 3 is required to run this application."
    echo "Please install Python 3 and try again."
    exit 1
fi

# Install required packages if not already installed
if [ ! -f ".installed" ]; then
    echo "Installing required packages..."
    pip3 install -r requirements.txt --user
    touch ".installed"
    echo "Installation complete!"
fi

# Run the application
echo "Starting Markdown to DOCX GUI Converter..."
$PYTHON md_to_docx_gui.py
