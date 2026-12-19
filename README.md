# Markdown to DOCX GUI Converter

A graphical user interface application that converts Markdown text to formatted DOCX (Microsoft Word) documents.

## Features

- **Full Markdown Support**: Converts all common Markdown elements to properly formatted DOCX
- **Text Formatting**: Bold, italic, bold+italic combinations
- **Headings**: All heading levels (# to ######)
- **Lists**: Ordered and unordered lists
- **Code**: Inline code and code blocks
- **Blockquotes**: Properly formatted blockquotes
- **Horizontal Rules**: Lines and separators
- **Links**: URL support
- **Customizable**: Change font, font size, and output folder
- **User-Friendly**: Easy-to-use GUI with menu and keyboard shortcuts

## Supported Markdown Syntax

### Headings
```markdown
# Heading 1
## Heading 2
### Heading 3
#### Heading 4
```

### Text Formatting
```markdown
**bold** or __bold__
*italic* or _italic_
***bold and italic***
`inline code`
```

### Lists
```markdown
- Unordered list
* Another unordered item
+ Another one

1. Ordered list
2. Second item
3. Third item
```

### Code Blocks
```markdown
```python
def hello():
    print("Hello, World!")
```
```

### Blockquotes
```markdown
> This is a quote
> Multiple lines supported
```

### Links
```markdown
[Link text](https://example.com)
```

### Horizontal Rules
```markdown
---
***
___
```

## Requirements

- Python 3.6 or higher
- Required Python packages (listed in `requirements.txt`):
  - `python-docx` - For creating DOCX files
  - `markdown` - For parsing Markdown
  - `Pillow` - For icon support (optional)

## Installation

### Method 1: Automatic Installation (Linux/Mac)

1. Navigate to the application folder:
   ```bash
   cd ~/Documents/mdtodocxGUI
   ```

2. Make the run script executable:
   ```bash
   chmod +x run.sh
   ```

3. Run the application:
   ```bash
   ./run.sh
   ```
   
   This will automatically install the required Python packages on first run.

### Method 2: Manual Installation

1. Install the required packages:
   ```bash
   pip3 install -r requirements.txt --user
   ```

2. Run the application:
   ```bash
   python3 md_to_docx_gui.py
   ```

### Method 3: Windows

Double-click `run.bat` or run from command prompt:
```cmd
cd %USERPROFILE%\Documents\mdtodocxGUI
run.bat
```

## Usage

### Main Window
- **Input Area**: Type or paste your Markdown text
- **Open Button**: Open an existing Markdown file
- **Save DOCX Button**: Save as DOCX file with custom name
- **Export Button**: Quick export to DOCX (auto-generates filename)

### Menu Options
- **File Menu**: New, Open, Save Markdown, Save DOCX As, Quick Export, Exit
- **Edit Menu**: Cut, Copy, Paste, Select All, Clear
- **Settings Menu**: Change Output Folder, Font, Font Size
- **Help Menu**: Markdown Syntax Guide, About

### Keyboard Shortcuts
- `Ctrl+N`: New file
- `Ctrl+O`: Open file
- `Ctrl+S`: Save Markdown
- `Ctrl+Shift+S`: Save DOCX As
- `Ctrl+E`: Quick Export
- `Ctrl+A`: Select All
- `Ctrl+X`: Cut
- `Ctrl+C`: Copy
- `Ctrl+V`: Paste

## Customization

### Change Font
Go to **Settings > Font** and select from available fonts:
- Calibri (default)
- Arial
- Times New Roman
- Verdana
- Segoe UI

### Change Font Size
Go to **Settings > Font Size** and select a size (8, 9, 10, 11, 12, 14, 16).

### Change Output Folder
Go to **Settings > Change Output Folder** to select where exported DOCX files are saved.

## File Locations

- **Application**: `~/Documents/mdtodocxGUI/`
- **Main Script**: `md_to_docx_gui.py`
- **Requirements**: `requirements.txt`
- **Run Script (Linux/Mac)**: `run.sh`
- **Run Script (Windows)**: `run.bat`
- **Default Output**: `~/Documents/`

## Troubleshooting

### Python not found
Ensure Python 3 is installed and in your PATH. Download from [python.org](https://www.python.org/)

### Missing packages
Run: `pip3 install -r requirements.txt --user`

### DOCX files not opening
Ensure you have Microsoft Word or a compatible word processor (LibreOffice, OpenOffice, etc.) installed.

## Technical Details

The application uses:
- **Tkinter** for the GUI
- **python-docx** for DOCX file creation
- **markdown** library for parsing Markdown syntax

The converter turns the Markdown into HTML with the `markdown` library and then builds the Word document from that HTML:
1. Block elements (headings, lists, quotes, code blocks, tables, images, horizontal rules)
2. Inline formatting (bold, italic, strikethrough, code, links) inside any of them

## License

Free to use. Provided as-is, without any warranty.

## Version History

- **1.0.0** (2026-07-15): Initial release
