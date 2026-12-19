# Quick Start Guide

## Overview

The **Markdown to DOCX GUI Converter** is a simple desktop application that converts Markdown text to beautifully formatted Microsoft Word DOCX documents. It supports all common Markdown syntax including headings, bold, italic, lists, code blocks, blockquotes, and more.

## Location

The application is located at:
```
~/Documents/mdtodocxGUI/
```

## Running the Application

### Linux/Mac

```bash
# Method 1: Using the run script (recommended)
cd ~/Documents/mdtodocxGUI
chmod +x run.sh
./run.sh

# Method 2: Direct Python execution
cd ~/Documents/mdtodocxGUI
python3 md_to_docx_gui.py
```

### Windows

```cmd
# Double-click the run.bat file
# Or from command prompt:
cd %USERPROFILE%\Documents\mdtodocxGUI
run.bat
```

## First Run

On the first run, the application will automatically install the required Python packages. This may take a few minutes depending on your internet connection.

## Basic Usage

1. **Type or paste** your Markdown text into the main input area
2. **Click "Export"** to quickly save as DOCX with a default filename
3. **Click "Save DOCX As..."** to choose a custom filename and location
4. **Use "Open"** to load an existing Markdown file

## Keyboard Shortcuts

| Shortcut | Action |
|----------|--------|
| Ctrl+N | New file |
| Ctrl+O | Open file |
| Ctrl+S | Save Markdown |
| Ctrl+Shift+S | Save DOCX As |
| Ctrl+E | Quick Export |
| Ctrl+A | Select All |
| Ctrl+X | Cut |
| Ctrl+C | Copy |
| Ctrl+V | Paste |

## Customization

### Change Font
- Go to **Settings > Font**
- Choose from: Calibri, Arial, Times New Roman, Verdana, Segoe UI

### Change Font Size
- Go to **Settings > Font Size**
- Choose from: 8, 9, 10, 11, 12, 14, 16

### Change Output Folder
- Go to **Settings > Change Output Folder**
- Select where you want DOCX files to be saved by default

## Supported Markdown Features

### Text Formatting
- `**bold**` or `__bold__` → **bold**
- `*italic*` or `_italic_` → *italic*
- `***bold+italic***` → ***bold+italic***
- `` `inline code` `` → `inline code`

### Headings
- `# Heading 1`
- `## Heading 2`
- `### Heading 3`
- And so on up to `###### Heading 6`

### Lists
- `- Unordered item`
- `* Unordered item`
- `+ Unordered item`
- `1. Ordered item`

### Code Blocks
```markdown
```python
code here
```
```

### Blockquotes
```markdown
> Quote text
> Multiple lines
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

## Troubleshooting

### "Python not found" error
- Install Python 3 from [python.org](https://www.python.org/)
- Make sure Python is in your PATH

### "Module not found" error
- Run: `pip3 install -r requirements.txt --user`

### DOCX file won't open
- Install Microsoft Word, LibreOffice, or OpenOffice
- Ensure the file extension is `.docx`

### Application crashes
- Try running from terminal to see error messages
- Ensure you have write permissions in the application folder

## Files in the Application Folder

| File | Purpose |
|------|---------|
| `md_to_docx_gui.py` | Main application code |
| `requirements.txt` | Required Python packages |
| `run.sh` | Linux/Mac launch script |
| `run.bat` | Windows launch script |
| `README.md` | Full documentation |
| `QUICKSTART.md` | This guide |

## Need Help?

- Check the **Help > Markdown Syntax** menu for a complete syntax guide
- Check the **Help > About** menu for version information
- Visit the official Markdown guide at [daringfireball.net/projects/markdown](https://daringfireball.net/projects/markdown)

## Enjoy!

The Markdown to DOCX Converter makes it easy to create professional-looking Word documents from simple text. Perfect for reports, documentation, and any text that needs formatting!
