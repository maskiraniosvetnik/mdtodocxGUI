#!/usr/bin/env python3
"""
Markdown to DOCX GUI Converter
Converts Markdown text to formatted DOCX documents with support for:
- Headings (# to ######)
- Bold (**text** or __text__), italic (*text* or _text_), bold + italic (***text***)
- Strikethrough (~~text~~) and inline code (`text`)
- Bulleted and numbered lists, including nested lists
- Links (real Word hyperlinks)
- Code blocks (fenced or indented)
- Horizontal rules
- Blockquotes
- Tables (GFM pipe tables)
- Images (local files are embedded, otherwise the alt text is shown)

The Markdown text is converted to HTML by the `markdown` library and that HTML
is then walked to build the Word document with python-docx.
"""

import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
import json
import os
import re
import sys
from pathlib import Path
from html.parser import HTMLParser
from urllib.parse import unquote, urlparse

import markdown
from markdown.extensions import Extension
from markdown.inlinepatterns import SimpleTagInlineProcessor
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Emu


class _StrikethroughExtension(Extension):
    """Adds ~~text~~ -> <del>text</del> to Python-Markdown."""

    def extendMarkdown(self, md):
        md.inlinePatterns.register(
            SimpleTagInlineProcessor(r'(~~)(.+?)~~', 'del'), 'strikethrough', 175)


class _Node:
    """A minimal HTML element tree node."""

    def __init__(self, tag, attrs=None, parent=None):
        self.tag = tag
        self.attrs = dict(attrs or [])
        self.parent = parent
        self.children = []  # _Node objects or str


class _TreeBuilder(HTMLParser):
    """Builds a _Node tree from the HTML produced by the markdown library."""

    VOID = {'br', 'hr', 'img', 'input', 'meta', 'link', 'col', 'area', 'wbr'}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.root = _Node('root')
        self.current = self.root

    def handle_starttag(self, tag, attrs):
        node = _Node(tag, attrs, self.current)
        self.current.children.append(node)
        if tag not in self.VOID:
            self.current = node

    def handle_startendtag(self, tag, attrs):
        self.current.children.append(_Node(tag, attrs, self.current))

    def handle_endtag(self, tag):
        node = self.current
        while node is not None and node.tag != tag:
            node = node.parent
        if node is not None and node.parent is not None:
            self.current = node.parent

    def handle_data(self, data):
        self.current.children.append(data)


class MarkdownToDocxConverter:
    """Core converter class that handles Markdown to DOCX conversion."""

    BASE_HEADING_SIZES = {'h1': 24, 'h2': 20, 'h3': 16, 'h4': 14, 'h5': 12, 'h6': 11}
    CODE_FONT = 'Courier New'
    LINK_COLOR = RGBColor(0x05, 0x63, 0xC1)
    BLOCK_TAGS = {'p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'ul', 'ol', 'pre',
                  'blockquote', 'hr', 'table', 'div', 'dl', 'dt', 'dd'}

    def __init__(self):
        self.default_font = 'Calibri'
        self.default_size = 11
        self.heading_sizes = dict(self.BASE_HEADING_SIZES)

    # ------------------------------------------------------------------ API

    def convert_markdown_to_docx(self, markdown_text, output_path, font_name=None,
                                 base_size=None, base_dir=None):
        """Convert markdown text to a DOCX file.

        base_dir is the folder relative image paths are resolved against
        (normally the folder of the opened .md file).
        """
        if font_name:
            self.default_font = font_name
        if base_size:
            self.default_size = base_size
        # Scale heading sizes with the body size (defaults are for 11 pt).
        scale = self.default_size / 11.0
        self.heading_sizes = {k: max(self.default_size, round(v * scale))
                              for k, v in self.BASE_HEADING_SIZES.items()}
        self.base_dir = base_dir or os.getcwd()

        html_content = markdown.markdown(
            markdown_text,
            extensions=['extra', 'sane_lists', _StrikethroughExtension()],
        )
        builder = _TreeBuilder()
        builder.feed(html_content)
        builder.close()

        self.doc = Document()
        style = self.doc.styles['Normal']
        style.font.name = self.default_font
        style.font.size = Pt(self.default_size)
        section = self.doc.sections[0]
        self.text_width = section.page_width - section.left_margin - section.right_margin

        self._render_blocks(builder.root, {'quote': 0, 'list_level': 0})

        self.doc.save(output_path)
        return output_path

    # ------------------------------------------------------- block elements

    def _render_blocks(self, node, ctx):
        """Render the children of a block container (root, div, blockquote, li...)."""
        loose = []  # inline content found directly in a block container

        def flush():
            if any(isinstance(c, _Node) or c.strip() for c in loose):
                para = self._new_paragraph(ctx)
                self._render_inline(loose, para, {})
            loose.clear()

        for child in node.children:
            if isinstance(child, _Node) and child.tag in self.BLOCK_TAGS:
                flush()
                self._render_block(child, ctx)
            else:
                loose.append(child)
        flush()

    def _render_block(self, node, ctx):
        tag = node.tag
        if tag in ('h1', 'h2', 'h3', 'h4', 'h5', 'h6'):
            level = int(tag[1])
            para = self.doc.add_heading('', level=level)
            para.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
            self._render_inline(node.children, para, {'size': self.heading_sizes[tag]})
        elif tag == 'p':
            para = self._new_paragraph(ctx)
            self._render_inline(node.children, para, {})
        elif tag in ('ul', 'ol'):
            self._render_list(node, ctx)
        elif tag == 'pre':
            self._render_code_block(node, ctx)
        elif tag == 'blockquote':
            self._render_blocks(node, dict(ctx, quote=ctx['quote'] + 1))
        elif tag == 'hr':
            self._add_horizontal_rule()
        elif tag == 'table':
            self._render_table(node)
        elif tag == 'dt':
            para = self._new_paragraph(ctx)
            self._render_inline(node.children, para, {'bold': True})
        elif tag == 'dd':
            para = self._new_paragraph(ctx)
            para.paragraph_format.left_indent = Pt(24)
            self._render_inline(node.children, para, {})
        else:  # div, dl and anything else: just render the content
            self._render_blocks(node, ctx)

    def _new_paragraph(self, ctx):
        """Create a body paragraph that respects quote / list context."""
        if ctx.get('list_para') is not None:
            # First block inside a list item goes into the item's own paragraph.
            para = ctx['list_para']
            ctx['list_para'] = None
            return para
        if ctx['list_level']:
            level = min(ctx['list_level'], 3)
            para = self.doc.add_paragraph(style='List Continue' + ('' if level == 1 else f' {level}'))
        else:
            para = self.doc.add_paragraph()
        if ctx['quote']:
            para.style = self.doc.styles['Quote']
            if ctx['quote'] > 1:
                para.paragraph_format.left_indent = Pt(24 * ctx['quote'])
        return para

    def _render_list(self, node, ctx):
        ordered = node.tag == 'ol'
        level = ctx['list_level'] + 1
        style_level = min(level, 3)
        style_name = ('List Number' if ordered else 'List Bullet') + \
            ('' if style_level == 1 else f' {style_level}')
        num_id = self._new_numbering(style_name, node.attrs.get('start')) if ordered else None

        for item in node.children:
            if not isinstance(item, _Node) or item.tag != 'li':
                continue
            para = self.doc.add_paragraph(style=style_name)
            if level > 3:
                para.paragraph_format.left_indent = Pt(18 * level)
            if num_id is not None:
                self._set_num_id(para, num_id)
            if ctx['quote']:
                para.paragraph_format.left_indent = Pt(18 * level + 24 * ctx['quote'])
            item_ctx = dict(ctx, list_level=level, list_para=para)
            self._render_blocks(item, item_ctx)

    def _new_numbering(self, style_name, start):
        """Create a fresh w:num so every ordered list starts its own count."""
        try:
            style = self.doc.styles[style_name]
            num_pr = style.element.pPr.numPr
            base_num_id = num_pr.numId.val
            numbering = self.doc.part.numbering_part.element
            base_num = numbering.num_having_numId(base_num_id)
            abstract_id = base_num.abstractNumId.val
            new_num = numbering.add_num(abstract_id)
            override = OxmlElement('w:lvlOverride')
            override.set(qn('w:ilvl'), '0')
            start_el = OxmlElement('w:startOverride')
            start_el.set(qn('w:val'), str(int(start)) if start and str(start).isdigit() else '1')
            override.append(start_el)
            new_num.append(override)
            return new_num.numId
        except Exception:
            return None

    @staticmethod
    def _set_num_id(para, num_id):
        num_pr = para._p.get_or_add_pPr().get_or_add_numPr()
        num_pr.get_or_add_ilvl().val = 0
        num_pr.get_or_add_numId().val = num_id

    def _render_code_block(self, node, ctx):
        text = ''.join(self._text_of(node))
        if text.endswith('\n'):
            text = text[:-1]
        para = self._new_paragraph(ctx)
        if not ctx['list_level'] and not ctx['quote']:
            para.paragraph_format.left_indent = Pt(12)
        para.paragraph_format.space_after = Pt(6)
        self._shade_paragraph(para, 'F2F2F2')
        for i, line in enumerate(text.split('\n')):
            run = para.add_run(line)
            run.font.name = self.CODE_FONT
            run.font.size = Pt(max(self.default_size - 1, 6))
            if i < len(text.split('\n')) - 1:
                run.add_break()

    def _render_table(self, node):
        rows = []
        for section in node.children:
            if not isinstance(section, _Node):
                continue
            trs = [section] if section.tag == 'tr' else \
                [c for c in section.children if isinstance(c, _Node) and c.tag == 'tr']
            for tr in trs:
                cells = [c for c in tr.children if isinstance(c, _Node) and c.tag in ('th', 'td')]
                rows.append(cells)
        if not rows:
            return
        ncols = max(len(r) for r in rows)
        table = self.doc.add_table(rows=len(rows), cols=ncols)
        table.style = self.doc.styles['Table Grid']
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        for r, cells in enumerate(rows):
            for c, cell_node in enumerate(cells):
                cell = table.cell(r, c)
                para = cell.paragraphs[0]
                align = self._cell_alignment(cell_node)
                if align is not None:
                    para.alignment = align
                fmt = {'bold': True} if cell_node.tag == 'th' else {}
                self._render_inline(cell_node.children, para, fmt)
        self.doc.add_paragraph()  # keep following text from touching the table

    @staticmethod
    def _cell_alignment(cell_node):
        align = cell_node.attrs.get('align', '')
        m = re.search(r'text-align:\s*(\w+)', cell_node.attrs.get('style', ''))
        if m:
            align = m.group(1)
        return {'left': WD_PARAGRAPH_ALIGNMENT.LEFT,
                'center': WD_PARAGRAPH_ALIGNMENT.CENTER,
                'right': WD_PARAGRAPH_ALIGNMENT.RIGHT}.get(align)

    def _add_horizontal_rule(self):
        para = self.doc.add_paragraph()
        p_pr = para._p.get_or_add_pPr()
        p_bdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '6')
        bottom.set(qn('w:space'), '1')
        bottom.set(qn('w:color'), 'auto')
        p_bdr.append(bottom)
        p_pr.append(p_bdr)

    @staticmethod
    def _shade_paragraph(para, fill):
        p_pr = para._p.get_or_add_pPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), fill)
        p_pr.append(shd)

    # ------------------------------------------------------ inline elements

    def _render_inline(self, children, para, fmt, link=None):
        """Render inline nodes into para. fmt holds bold/italic/code/strike/size..."""
        for child in children:
            if isinstance(child, str):
                text = child if fmt.get('pre') else re.sub(r'\s*\n\s*', ' ', child)
                if text:
                    self._add_run(para, text, fmt, link)
                continue
            tag = child.tag
            if tag in ('strong', 'b'):
                self._render_inline(child.children, para, dict(fmt, bold=True), link)
            elif tag in ('em', 'i'):
                self._render_inline(child.children, para, dict(fmt, italic=True), link)
            elif tag in ('del', 's', 'strike'):
                self._render_inline(child.children, para, dict(fmt, strike=True), link)
            elif tag == 'u':
                self._render_inline(child.children, para, dict(fmt, underline=True), link)
            elif tag == 'code':
                self._render_inline(child.children, para, dict(fmt, code=True), link)
            elif tag == 'sup':
                self._render_inline(child.children, para, dict(fmt, sup=True), link)
            elif tag == 'sub':
                self._render_inline(child.children, para, dict(fmt, sub=True), link)
            elif tag == 'a':
                href = child.attrs.get('href', '')
                new_link = self._make_hyperlink(para, href) if href else None
                self._render_inline(child.children, para, fmt, new_link if new_link is not None else link)
            elif tag == 'br':
                para.add_run().add_break()
            elif tag == 'img':
                self._add_image(para, child, fmt, link)
            else:
                self._render_inline(child.children, para, fmt, link)

    def _add_run(self, para, text, fmt, link=None):
        run = para.add_run(text)
        font = run.font
        if fmt.get('code'):
            font.name = self.CODE_FONT
        else:
            font.name = self.default_font
        if fmt.get('size'):
            font.size = Pt(fmt['size'])
        if fmt.get('bold'):
            font.bold = True
        if fmt.get('italic'):
            font.italic = True
        if fmt.get('strike'):
            font.strike = True
        if fmt.get('underline'):
            font.underline = True
        if fmt.get('sup'):
            font.superscript = True
        if fmt.get('sub'):
            font.subscript = True
        if link is not None:
            font.color.rgb = self.LINK_COLOR
            font.underline = True
            link.append(run._r)  # move the run inside the w:hyperlink element
        return run

    def _make_hyperlink(self, para, href):
        """Create an empty w:hyperlink element in para and return it."""
        hyperlink = OxmlElement('w:hyperlink')
        if href.startswith('#'):
            hyperlink.set(qn('w:anchor'), href[1:])
        else:
            r_id = para.part.relate_to(href, RT.HYPERLINK, is_external=True)
            hyperlink.set(qn('r:id'), r_id)
        hyperlink.set(qn('w:history'), '1')
        para._p.append(hyperlink)
        return hyperlink

    def _add_image(self, para, node, fmt, link):
        src = node.attrs.get('src', '')
        alt = node.attrs.get('alt', '') or os.path.basename(src)
        path = self._resolve_image_path(src)
        if path:
            try:
                run = para.add_run()
                shape = run.add_picture(path)
                if shape.width > self.text_width:
                    ratio = self.text_width / shape.width
                    shape.width = Emu(int(shape.width * ratio))
                    shape.height = Emu(int(shape.height * ratio))
                return
            except Exception:
                # Unsupported or broken image: drop the empty run, fall back to alt text.
                para._p.remove(run._r)
        self._add_run(para, f'[Image: {alt}]', dict(fmt, italic=True), link)

    def _resolve_image_path(self, src):
        if not src:
            return None
        parsed = urlparse(src)
        if parsed.scheme in ('http', 'https', 'data', 'ftp'):
            return None
        path = unquote(parsed.path if parsed.scheme == 'file' else src)
        path = os.path.expanduser(path)
        if not os.path.isabs(path):
            path = os.path.join(self.base_dir, path)
        return path if os.path.isfile(path) else None

    @staticmethod
    def _text_of(node):
        for child in node.children:
            if isinstance(child, str):
                yield child
            else:
                yield from MarkdownToDocxConverter._text_of(child)


SETTINGS_PATH = Path(os.environ.get('XDG_CONFIG_HOME') or Path.home() / '.config') / 'mdtodocx' / 'settings.json'
FONT_CHOICES = ['Calibri', 'Arial', 'Times New Roman', 'Verdana', 'Segoe UI']
SIZE_CHOICES = [8, 9, 10, 11, 12, 14, 16]


def load_settings(path=SETTINGS_PATH):
    """Read saved settings. A missing, unreadable or corrupt file gives {}.

    Only known keys with sane values are returned: font (str), size (int)
    and output_folder (an existing directory).
    """
    try:
        with open(path, 'r', encoding='utf-8') as f:
            data = json.load(f)
    except (OSError, ValueError):
        return {}
    if not isinstance(data, dict):
        return {}
    settings = {}
    font = data.get('font')
    if isinstance(font, str) and font.strip():
        settings['font'] = font
    size = data.get('size')
    if isinstance(size, int) and not isinstance(size, bool) and 4 <= size <= 72:
        settings['size'] = size
    folder = data.get('output_folder')
    if isinstance(folder, str) and os.path.isdir(folder):
        settings['output_folder'] = folder
    return settings


def save_settings(settings, path=SETTINGS_PATH):
    """Write settings as JSON (atomically). Returns True on success."""
    try:
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_name(path.name + '.tmp')
        with open(tmp, 'w', encoding='utf-8') as f:
            json.dump(settings, f, indent=2)
        os.replace(tmp, path)
        return True
    except OSError:
        return False


class MarkdownToDocxGUI:
    """GUI application for Markdown to DOCX conversion."""
    
    def __init__(self, root):
        self.root = root
        self.root.title("Markdown to DOCX Converter")
        self.root.geometry("1000x800")
        self.root.minsize(800, 600)
        
        # Set window icon (use a default emoji as fallback)
        try:
            self.root.iconbitmap(default='')
        except:
            pass
        
        self.converter = MarkdownToDocxConverter()
        self.current_file = None
        self.output_folder = str(Path.home() / "Documents")
        
        # Restore font, size and last-used folder from the previous run
        saved = load_settings()
        self.converter.default_font = saved.get('font', self.converter.default_font)
        self.converter.default_size = saved.get('size', self.converter.default_size)
        self.output_folder = saved.get('output_folder', self.output_folder)
        
        # Set default font
        self.text_font = ('Segoe UI', 10)
        try:
            self.text_font = ('Calibri', 10)
        except:
            pass
        
        self.setup_ui()
        self.setup_menu()
        self.setup_keybindings()
    
    def setup_ui(self):
        """Set up the user interface."""
        # Create main frame
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Top bar with controls
        top_frame = ttk.Frame(main_frame)
        top_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Input label
        input_label = ttk.Label(top_frame, text="Markdown Input:")
        input_label.pack(side=tk.LEFT)
        
        # Buttons
        btn_frame = ttk.Frame(top_frame)
        btn_frame.pack(side=tk.RIGHT)
        
        self.open_btn = ttk.Button(btn_frame, text="Open", command=self.open_file, width=8)
        self.open_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        self.save_btn = ttk.Button(btn_frame, text="Save DOCX", command=self.save_as_docx, width=10)
        self.save_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        self.export_btn = ttk.Button(btn_frame, text="Export", command=self.quick_export, width=8)
        self.export_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        # Markdown input area
        self.input_text = scrolledtext.ScrolledText(
            main_frame,
            wrap=tk.WORD,
            width=80,
            height=25,
            font=self.text_font,
            padx=5,
            pady=5
        )
        self.input_text.pack(fill=tk.BOTH, expand=True)
        
        # Add markdown syntax help
        help_frame = ttk.Frame(main_frame)
        help_frame.pack(fill=tk.X, pady=(10, 0))
        
        help_text = ttk.Label(
            help_frame,
            text="Markdown Syntax: # Heading | **bold** | *italic* | `code` | - List | ***bold+italic***",
            foreground="#666",
            font=('Arial', 8)
        )
        help_text.pack(side=tk.LEFT)
        
        # Status bar
        self.status_var = tk.StringVar()
        self.status_var.set("Ready")
        status_bar = ttk.Label(main_frame, textvariable=self.status_var, relief=tk.SUNKEN)
        status_bar.pack(fill=tk.X, pady=(10, 0))
        
        # Sample markdown
        self.input_text.insert(tk.END, self.get_sample_markdown())
        self.input_text.edit_modified(False)
        
        # Set focus
        self.input_text.focus_set()
    
    def setup_menu(self):
        """Set up the menu bar."""
        menubar = tk.Menu(self.root)
        
        # File menu
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="New", command=self.new_file, accelerator="Ctrl+N")
        file_menu.add_command(label="Open", command=self.open_file, accelerator="Ctrl+O")
        file_menu.add_command(label="Save Markdown", command=self.save_markdown, accelerator="Ctrl+S")
        file_menu.add_command(label="Save DOCX As...", command=self.save_as_docx, accelerator="Ctrl+Shift+S")
        file_menu.add_separator()
        file_menu.add_command(label="Quick Export", command=self.quick_export, accelerator="Ctrl+E")
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.on_close, accelerator="Alt+F4")
        menubar.add_cascade(label="File", menu=file_menu)
        
        # Edit menu
        edit_menu = tk.Menu(menubar, tearoff=0)
        edit_menu.add_command(label="Cut", command=self.cut_text, accelerator="Ctrl+X")
        edit_menu.add_command(label="Copy", command=self.copy_text, accelerator="Ctrl+C")
        edit_menu.add_command(label="Paste", command=self.paste_text, accelerator="Ctrl+V")
        edit_menu.add_separator()
        edit_menu.add_command(label="Select All", command=self.select_all, accelerator="Ctrl+A")
        edit_menu.add_separator()
        edit_menu.add_command(label="Clear", command=self.clear_text)
        menubar.add_cascade(label="Edit", menu=edit_menu)
        
        # Settings menu
        settings_menu = tk.Menu(menubar, tearoff=0)
        settings_menu.add_command(label="Change Output Folder", command=self.change_output_folder)
        settings_menu.add_separator()
        
        # Font submenu
        font_menu = tk.Menu(settings_menu, tearoff=0)
        for font in FONT_CHOICES:
            font_menu.add_command(label=font, command=lambda f=font: self.change_font(f))
        settings_menu.add_cascade(label="Font", menu=font_menu)
        
        # Size submenu
        size_menu = tk.Menu(settings_menu, tearoff=0)
        for size in SIZE_CHOICES:
            size_menu.add_command(label=str(size), command=lambda s=size: self.change_font_size(s))
        settings_menu.add_cascade(label="Font Size", menu=size_menu)
        
        menubar.add_cascade(label="Settings", menu=settings_menu)
        
        # Help menu
        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="Markdown Syntax", command=self.show_markdown_help)
        help_menu.add_command(label="About", command=self.show_about)
        menubar.add_cascade(label="Help", menu=help_menu)
        
        self.root.config(menu=menubar)
    
    def setup_keybindings(self):
        """Set up keyboard shortcuts.

        Each shortcut is bound on the text widget (which comes first in its
        bindtags) and returns "break", so the Text class binding (Ctrl+O opens
        a line, Ctrl+N/E move the cursor, ...) and the root binding do not run
        as well. The root binding covers the case where the text widget does
        not have focus. Cut/Copy/Paste are left to the Text widget's own class
        bindings; binding them again on root made them run twice.
        """
        shortcuts = {
            "<Control-n>": self.new_file,
            "<Control-o>": self.open_file,
            "<Control-s>": self.save_markdown,
            "<Control-S>": self.save_as_docx,  # Ctrl+Shift+S (keysym is "S")
            "<Control-e>": self.quick_export,
            "<Control-a>": self.select_all,
        }
        for sequence, action in shortcuts.items():
            handler = lambda e, action=action: (action(), "break")[1]
            self.input_text.bind(sequence, handler)
            self.root.bind(sequence, handler)
        self.input_text.bind("<<Modified>>", self._on_text_modified)
    
    def _on_text_modified(self, event=None):
        """Show an asterisk in the title while there are unsaved changes."""
        title = "Markdown to DOCX Converter"
        if self.is_modified():
            title = "*" + title
        self.root.title(title)
    
    def is_modified(self):
        """True if the text was changed since it was opened, saved or cleared."""
        return bool(self.input_text.edit_modified())
    
    def set_unmodified(self):
        self.input_text.edit_modified(False)
        self._on_text_modified()
    
    def confirm_discard(self):
        """Return True if it is fine to throw away the current text."""
        if not self.is_modified():
            return True
        return messagebox.askyesno("Discard changes?",
                                   "The text has unsaved changes. Discard them?")
    
    def save_settings(self):
        save_settings({
            'font': self.converter.default_font,
            'size': self.converter.default_size,
            'output_folder': self.output_folder,
        })
    
    def on_close(self):
        """Window close / File > Exit."""
        if self.is_modified():
            if not self.confirm_discard():
                return
        elif not messagebox.askokcancel("Exit", "Are you sure you want to exit?"):
            return
        self.save_settings()
        self.root.destroy()
    
    def get_sample_markdown(self):
        """Return sample markdown text."""
        return """# Heading 1

## Heading 2

### Heading 3

This is a **bold** text and this is *italic* text.

Here's ***bold and italic*** together.

And here's some `inline code`.

---

### List Examples:

- Unordered list item 1
- Unordered list item 2
- Unordered list item 3

1. Ordered list item 1
2. Ordered list item 2
3. Ordered list item 3

---

### Code Block:

```python
def hello_world():
    print("Hello, World!")
```

---

> This is a blockquote.
> It can have multiple lines.

---

Regular paragraph with [link text](https://example.com).

**Note:** This is a note with **bold** and *italic* mixed.
"""
    
    def new_file(self):
        """Create a new file."""
        if not self.confirm_discard():
            return
        self.input_text.delete(1.0, tk.END)
        self.current_file = None
        self.set_unmodified()
        self.status_var.set("New file")
    
    def open_file(self):
        """Open a markdown file."""
        if not self.confirm_discard():
            return
        file_path = filedialog.askopenfilename(
            title="Open Markdown File",
            filetypes=[("Markdown Files", "*.md *.markdown"), ("Text Files", "*.txt"), ("All Files", "*.*")],
            initialdir=self.output_folder
        )
        
        if file_path:
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    content = f.read()
                self.input_text.delete(1.0, tk.END)
                self.input_text.insert(tk.END, content)
                self.current_file = file_path
                self.output_folder = os.path.dirname(file_path)
                self.set_unmodified()
                self.save_settings()
                self.status_var.set(f"Opened: {os.path.basename(file_path)}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to open file: {e}")
    
    def save_markdown(self):
        """Save the current markdown content."""
        if self.current_file:
            if self._save_markdown_to(self.current_file):
                self.status_var.set(f"Saved: {os.path.basename(self.current_file)}")
        else:
            self.save_markdown_as()
    
    def save_markdown_as(self):
        """Save markdown as a new file."""
        file_path = filedialog.asksaveasfilename(
            title="Save Markdown As",
            defaultextension=".md",
            filetypes=[("Markdown Files", "*.md"), ("Text Files", "*.txt"), ("All Files", "*.*")],
            initialdir=self.output_folder
        )
        
        if file_path and self._save_markdown_to(file_path):
            self.current_file = file_path
            self.output_folder = os.path.dirname(file_path)
            self.save_settings()
            self.status_var.set(f"Saved: {os.path.basename(file_path)}")
    
    def _save_markdown_to(self, file_path):
        """Internal method to save markdown content."""
        try:
            # "end-1c" leaves out the newline Tk always keeps at the end
            content = self.input_text.get(1.0, "end-1c")
            with open(file_path, 'w', encoding='utf-8') as f:
                f.write(content)
            self.set_unmodified()
            return True
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save file: {e}")
            return False
    
    def save_as_docx(self):
        """Save the markdown content as a DOCX file."""
        file_path = filedialog.asksaveasfilename(
            title="Save DOCX As",
            defaultextension=".docx",
            filetypes=[("Word Documents", "*.docx"), ("All Files", "*.*")],
            initialdir=self.output_folder
        )
        
        if file_path:
            self.export_to_docx(file_path)
    
    def quick_export(self):
        """Quick export to DOCX with default filename."""
        if not self.output_folder:
            self.output_folder = str(Path.home() / "Documents")
        
        # Create default filename
        if self.current_file:
            base_name = os.path.splitext(os.path.basename(self.current_file))[0]
        else:
            base_name = "output"
        
        default_path = os.path.join(self.output_folder, f"{base_name}.docx")
        
        # Check if file exists and ask for confirmation
        if os.path.exists(default_path):
            result = messagebox.askyesno("File Exists", f"File '{os.path.basename(default_path)}' already exists. Overwrite?")
            if not result:
                # Open save as dialog instead
                self.save_as_docx()
                return
        
        self.export_to_docx(default_path)
    
    def export_to_docx(self, file_path):
        """Export markdown content to DOCX."""
        try:
            content = self.input_text.get(1.0, tk.END)
            if not content.strip():
                messagebox.showwarning("Empty Content", "No content to convert!")
                return
            
            # Show processing
            self.status_var.set("Converting to DOCX...")
            self.root.update()
            
            # Convert to DOCX
            base_dir = os.path.dirname(os.path.abspath(self.current_file)) if self.current_file else self.output_folder
            self.converter.convert_markdown_to_docx(
                content, file_path,
                font_name=self.converter.default_font,
                base_size=self.converter.default_size,
                base_dir=base_dir,
            )
            
            # Show success
            self.status_var.set(f"Exported: {os.path.basename(file_path)}")
            messagebox.showinfo("Success", f"DOCX file saved to:\n{file_path}")
            
            # Open the folder
            self.open_containing_folder(file_path)
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export to DOCX: {e}")
            self.status_var.set("Error occurred")
    
    def open_containing_folder(self, file_path):
        """Open the folder containing the specified file."""
        try:
            folder_path = os.path.dirname(file_path)
            if sys.platform == 'win32':
                os.startfile(folder_path)
            elif sys.platform == 'darwin':
                import subprocess
                subprocess.run(['open', folder_path])
            else:
                import subprocess
                subprocess.run(['xdg-open', folder_path])
        except:
            pass  # Don't show error if we can't open the folder
    
    def change_output_folder(self):
        """Change the default output folder."""
        folder_path = filedialog.askdirectory(title="Select Output Folder")
        if folder_path:
            self.output_folder = folder_path
            self.save_settings()
            self.status_var.set(f"Output folder: {folder_path}")
    
    def change_font(self, font_name):
        """Change the font used in conversion."""
        self.converter.default_font = font_name
        self.save_settings()
        self.status_var.set(f"Font changed to: {font_name}")
    
    def change_font_size(self, size):
        """Change the base font size used in conversion."""
        self.converter.default_size = size
        self.save_settings()
        self.status_var.set(f"Font size changed to: {size}")
    
    def cut_text(self):
        """Cut selected text."""
        try:
            self.input_text.event_generate("<<Cut>>")
        except:
            pass
    
    def copy_text(self):
        """Copy selected text."""
        try:
            self.input_text.event_generate("<<Copy>>")
        except:
            pass
    
    def paste_text(self):
        """Paste text."""
        try:
            self.input_text.event_generate("<<Paste>>")
        except:
            pass
    
    def select_all(self):
        """Select all text."""
        self.input_text.tag_add(tk.SEL, "1.0", tk.END)
        self.input_text.mark_set(tk.INSERT, "1.0")
        self.input_text.see(tk.INSERT)
    
    def clear_text(self):
        """Clear all text."""
        if messagebox.askyesno("Clear", "Are you sure you want to clear all text?"):
            self.input_text.delete(1.0, tk.END)
            self.status_var.set("Text cleared")
    
    def show_markdown_help(self):
        """Show markdown syntax help."""
        help_text = """Markdown Syntax Guide

HEADINGS
# Heading 1
## Heading 2
### Heading 3

TEXT FORMATTING
**bold** or __bold__
*italic* or _italic_
***bold+italic***
~~strikethrough~~

CODE
`inline code`

```
code block
```

LISTS
- Unordered item
* Unordered item
+ Unordered item

1. Ordered item
2. Ordered item

LINKS
[Link text](https://example.com)

IMAGES
![Alt text](image.jpg)

QUOTES
> Quote text

HORIZONTAL RULE
---
***
___

ESCAPING
\\*literal asterisks\\*
"""
        
        help_window = tk.Toplevel(self.root)
        help_window.title("Markdown Syntax")
        help_window.geometry("600x500")
        help_window.transient(self.root)
        help_window.grab_set()
        
        help_text_widget = scrolledtext.ScrolledText(
            help_window,
            wrap=tk.WORD,
            width=60,
            height=20,
            font=('Courier New', 10)
        )
        help_text_widget.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        help_text_widget.insert(tk.END, help_text)
        help_text_widget.config(state=tk.DISABLED)
        
        close_btn = ttk.Button(help_window, text="Close", command=help_window.destroy)
        close_btn.pack(pady=(0, 10))
    
    def show_about(self):
        """Show about dialog."""
        about_text = f"""Markdown to DOCX Converter
Version: 1.0.0

A simple GUI tool to convert Markdown to formatted DOCX documents.

Features:
- Supports headings, bold, italic, code
- Supports lists, blockquotes, links
- Supports code blocks
- Customizable font and size
- Quick export functionality

Author: maskiraniosvetnik
Location: {os.path.dirname(os.path.abspath(__file__))}

Python Version: {sys.version.split()[0]}
"""
        
        messagebox.showinfo("About", about_text)


def main():
    """Main entry point."""
    root = tk.Tk()
    
    # Set window icon using a temporary approach
    try:
        import base64
        from io import BytesIO
        from PIL import Image, ImageTk
        
        # Create a simple icon
        icon_data = base64.b64decode("""
        iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAABmJLR0QA/wD/AP+gvaeTAAAA
        CXBIWXMAAAsTAAALEwEAmpwYAAAAB3RJTUUH4QgNDDY5QzY7TAAAAB1pVFh0Q29tbWVudAAA
        AAAAMUlEQVR4nO3BMQEAAADCoPVPbQwfoAAAAAAAAAAA4GcwTgIAHJG7AQAAAABJRU5ErkJg
        gg==
        """)
        
        icon_img = Image.open(BytesIO(icon_data))
        icon_photo = ImageTk.PhotoImage(icon_img)
        root.iconphoto(False, icon_photo)
    except:
        pass
    
    # Set DPI awareness for better appearance on Windows
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except:
        pass
    
    app = MarkdownToDocxGUI(root)
    
    # Handle window close
    root.protocol("WM_DELETE_WINDOW", app.on_close)
    
    root.mainloop()


if __name__ == "__main__":
    main()
