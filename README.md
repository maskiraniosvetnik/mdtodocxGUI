# mdtodocxGUI
Small GUI tool that turns markdown into a word document (.docx). Good for when an AI chat givesyou markdown and school or work wants a word file.

## installation

On Arch based:

```bash
sudo pacman -S python tk python-markdown python-pillow
pip install --user python-docx
```

On Debian based:

```bash
sudo apt install python3 python3-tk
pip install --user -r requirements.txt
```

On Windows just run `run.bat`, it installs what it needs the firsttime.

## how to run?

```bash
./run.sh
```
or `python3 md_to_docx_gui.py`

## HowTo

1. Paste your markdown in the big box or open a `.md` file (Ctrl+O)
2. Pick font and size in Settings if you want
3. Click Export (Ctrl+E)
4. The .docx goes to the folder you picked (Documents by default)

It understands headings, bold, italic, ~~strike~~, `code`, lists (also inside lists), quotes, code blocks, tables, links, images and horizontal lines.

Pro tip: images work only if the file is on your pc, put the path relative to the .md file. Online images just show as `[Image: ...]`

## shortcuts

Ctrl+N new, Ctrl+O open, Ctrl+S save markdown, Ctrl+Shift+S save as, Ctrl+E export, Ctrl+A select all

## hint
Settings (font, size, last folder) are saved in `~/.config/mdtodocx/settings.json` so you dont have to pickthem every time.

## known problems

- lists deeper than 3 levels only get more indent
- online images are not downloaded
- default fonts are windows fonts (Calibri), on linux word or libreoffice will swap them
