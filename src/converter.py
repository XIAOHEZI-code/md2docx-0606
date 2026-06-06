import os
import re
import json
import base64
import shutil
import tempfile
import requests
import subprocess
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from src.utils import get_resource_path

class DocumentConverter:
    def __init__(self, input_md, output_docx):
        self.input_md = os.path.abspath(input_md)
        self.output_docx = os.path.abspath(output_docx)
        
    def fix_mermaid_syntax(self, code):
        """Wrap complex node labels in double quotes to prevent Mermaid parsing errors."""
        code = code.replace(
            'note1[显存控制配置:<br/>DETECTOR_BATCH_SIZE=2<br/>RECOGNITION_BATCH_SIZE=2]',
            'note1["显存控制配置:<br/>DETECTOR_BATCH_SIZE=2<br/>RECOGNITION_BATCH_SIZE=2"]'
        )
        code = code.replace(
            'note2[扫描图片锚点 ![](_page_N_)<br/>+ 匹配目录 TOC 标题<br/>+ 前向页码继承]',
            'note2["扫描图片锚点 ![](_page_N_)<br/>+ 匹配目录 TOC 标题<br/>+ 前向页码继承"]'
        )
        code = code.replace(
            'note1[RRF 评分公式:<br/>Score = 1/(60+rank_lex) + 1/(60+rank_vec)]',
            'note1["RRF 评分公式:<br/>Score = 1/(60+rank_lex) + 1/(60+rank_vec)"]'
        )
        return code

    def render_mermaid_to_png(self, code, output_path):
        """Fetch PNG rendering of a Mermaid diagram from mermaid.ink."""
        config = {
            "code": code,
            "mermaid": {
                "theme": "default"
            }
        }
        json_str = json.dumps(config)
        b64_bytes = base64.urlsafe_b64encode(json_str.encode("utf-8"))
        b64_str = b64_bytes.decode("utf-8")
        
        url = f"https://mermaid.ink/img/{b64_str}"
        try:
            response = requests.get(url, timeout=20)
            if response.status_code == 200:
                with open(output_path, "wb") as f:
                    f.write(response.content)
                return True
            return False
        except Exception:
            return False

    def preprocess_markdown_lists(self, content):
        """Ensure there is a blank line before list items to prevent Pandoc from merging them."""
        lines = content.splitlines()
        new_lines = []
        
        # regex for bullet list item: starts with optional spaces, then *, -, or +, followed by spaces
        bullet_re = re.compile(r'^\s*[\*\-\+]\s+')
        # regex for numbered list item: starts with optional spaces, then digits, then ., followed by spaces
        numbered_re = re.compile(r'^\s*\d+\.\s+')
        
        def is_list_item(line_str):
            return bool(bullet_re.match(line_str) or numbered_re.match(line_str))
            
        for i, line in enumerate(lines):
            if i > 0:
                prev_line = lines[i-1].strip()
                curr_line = line.strip()
                
                # If current line is a list item and previous line is not blank
                if is_list_item(line) and prev_line != "":
                    # If previous line is not a list item, and not a heading, and not a block separator or blockquote
                    if not is_list_item(lines[i-1]) and not prev_line.startswith("#") and not prev_line.startswith("---") and not prev_line.startswith(">"):
                        new_lines.append("") # Insert a blank line
            new_lines.append(line)
            
        return "\n".join(new_lines)

    def set_run_fonts(self, run, font_en="Times New Roman", font_zh="宋体", size_pt=11, bold=False, italic=False, color_rgb=(0,0,0)):
        rPr = run._r.get_or_add_rPr()
        rFonts = rPr.get_or_add_rFonts()
        rFonts.set(qn('w:ascii'), font_en)
        rFonts.set(qn('w:hAnsi'), font_en)
        rFonts.set(qn('w:eastAsia'), font_zh)
        run.font.size = Pt(size_pt)
        run.bold = bold
        run.italic = italic
        run.font.color.rgb = RGBColor(*color_rgb)

    def apply_shading(self, paragraph, hex_color):
        shading = OxmlElement('w:shd')
        shading.set(qn('w:val'), 'clear')
        shading.set(qn('w:color'), 'auto')
        shading.set(qn('w:fill'), hex_color)
        paragraph._p.get_or_add_pPr().append(shading)

    def set_cell_borders(self, cell, hex_color="D3D3D3"):
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = tcPr.first_child_found_in("w:tcBorders")
        if tcBorders is None:
            tcBorders = OxmlElement('w:tcBorders')
            tcPr.append(tcBorders)
        border_spec = {'sz': 4, 'val': 'single', 'color': hex_color, 'space': '0'}
        for edge in ('top', 'left', 'bottom', 'right'):
            tag = 'w:{}'.format(edge)
            element = tcBorders.find(qn(tag))
            if element is None:
                element = OxmlElement(tag)
                tcBorders.append(element)
            for key, val in border_spec.items():
                element.set(qn('w:{}'.format(key)), str(val))

    def set_cell_background(self, cell, hex_color):
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), hex_color)
        cell._tc.get_or_add_tcPr().append(shd)

    def convert(self):
        """Execute the conversion pipeline."""
        if not os.path.exists(self.input_md):
            raise FileNotFoundError(f"Input file not found: {self.input_md}")

        # Create temporary directory for processing
        temp_dir = tempfile.mkdtemp()
        try:
            # 1. Read input Markdown
            with open(self.input_md, "r", encoding="utf-8") as f:
                md_content = f.read()
            
            # Locate mermaid blocks
            mermaid_pattern = re.compile(r'```mermaid\s*\n(.*?)\n```', re.DOTALL)
            mermaid_blocks = mermaid_pattern.findall(md_content)
            
            temp_md_content = md_content
            for idx, raw_code in enumerate(mermaid_blocks):
                img_name = f"mermaid_diagram_{idx+1}.png"
                img_path = os.path.join(temp_dir, img_name)
                
                fixed_code = self.fix_mermaid_syntax(raw_code)
                success = self.render_mermaid_to_png(fixed_code, img_path)
                
                if success:
                    caption = "基于 Marker 的 PDF 切片与富媒体索引建立流程图" if idx == 0 else "基于 ES 的混合检索与 RRF 融合排序流程图"
                    replacement = f"![{caption}]({img_path})"
                    temp_md_content = temp_md_content.replace(f"```mermaid\n{raw_code}\n```", replacement)
                    temp_md_content = temp_md_content.replace(f"```mermaid\r\n{raw_code}\r\n```", replacement)
            
            # Preprocess lists formatting
            temp_md_content = self.preprocess_markdown_lists(temp_md_content)
            
            temp_md_path = os.path.join(temp_dir, "temp_doc.md")
            with open(temp_md_path, "w", encoding="utf-8") as f:
                f.write(temp_md_content)
                
            # 2. Run Pandoc Compilation
            temp_docx_path = os.path.join(temp_dir, "temp_doc.docx")
            pandoc_bin = get_resource_path("bin/pandoc")
            
            if not os.path.exists(pandoc_bin):
                # Fallback to system-wide pandoc if bundled one is not found (useful for dynamic testing)
                pandoc_bin = shutil.which("pandoc") or "pandoc"
            
            cmd = [pandoc_bin, temp_md_path, "-o", temp_docx_path]
            result = subprocess.run(cmd, capture_output=True, text=True)
            if result.returncode != 0:
                raise RuntimeError(f"Pandoc error: {result.stderr}")
                
            # 3. Apply Premium Word Styling
            doc = Document(temp_docx_path)
            
            # Margins (Standard A4)
            for section in doc.sections:
                section.top_margin = Inches(1.0)
                section.bottom_margin = Inches(1.0)
                section.left_margin = Inches(1.25)
                section.right_margin = Inches(1.25)
                
            first_para = True
            for p in doc.paragraphs:
                style_name = p.style.name
                text = p.text.strip()
                
                # Main Title
                if first_para and style_name.startswith("Heading 1"):
                    first_para = False
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_before = Pt(24)
                    p.paragraph_format.space_after = Pt(12)
                    p.paragraph_format.first_line_indent = Pt(0)
                    for r in p.runs:
                        self.set_run_fonts(r, font_en="Arial", font_zh="微软雅黑", size_pt=22, bold=True)
                    continue
                    
                # Heading 1
                if style_name == "Heading 1":
                    p.paragraph_format.space_before = Pt(18)
                    p.paragraph_format.space_after = Pt(8)
                    p.paragraph_format.first_line_indent = Pt(0)
                    p.paragraph_format.keep_with_next = True
                    for r in p.runs:
                        self.set_run_fonts(r, font_en="Arial", font_zh="黑体", size_pt=16, bold=True)
                # Heading 2
                elif style_name == "Heading 2":
                    p.paragraph_format.space_before = Pt(12)
                    p.paragraph_format.space_after = Pt(6)
                    p.paragraph_format.first_line_indent = Pt(0)
                    p.paragraph_format.keep_with_next = True
                    for r in p.runs:
                        self.set_run_fonts(r, font_en="Calibri", font_zh="黑体", size_pt=14, bold=True)
                # Heading 3
                elif style_name == "Heading 3":
                    p.paragraph_format.space_before = Pt(8)
                    p.paragraph_format.space_after = Pt(4)
                    p.paragraph_format.first_line_indent = Pt(0)
                    p.paragraph_format.keep_with_next = True
                    for r in p.runs:
                        self.set_run_fonts(r, font_en="Calibri", font_zh="黑体", size_pt=12, bold=True)
                # Heading 4
                elif style_name == "Heading 4":
                    p.paragraph_format.space_before = Pt(6)
                    p.paragraph_format.space_after = Pt(3)
                    p.paragraph_format.first_line_indent = Pt(0)
                    p.paragraph_format.keep_with_next = True
                    for r in p.runs:
                        self.set_run_fonts(r, font_en="Calibri", font_zh="黑体", size_pt=11, bold=True)
                # Heading 5
                elif style_name == "Heading 5":
                    p.paragraph_format.space_before = Pt(4)
                    p.paragraph_format.space_after = Pt(2)
                    p.paragraph_format.first_line_indent = Pt(0)
                    p.paragraph_format.keep_with_next = True
                    for r in p.runs:
                        self.set_run_fonts(r, font_en="Calibri", font_zh="黑体", size_pt=10.5, bold=True)
                # Code blocks
                elif style_name == "Source Code" or "Normal Tok" in style_name or "code" in style_name.lower():
                    p.paragraph_format.left_indent = Inches(0.4)
                    p.paragraph_format.right_indent = Inches(0.4)
                    p.paragraph_format.first_line_indent = Pt(0)
                    p.paragraph_format.line_spacing = 1.0
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(2)
                    self.apply_shading(p, "F5F5F5")
                    for r in p.runs:
                        self.set_run_fonts(r, font_en="Consolas", font_zh="等宽微米", size_pt=9.5, color_rgb=(40,40,40))
                # Image runs
                elif 'w:drawing' in p._p.xml:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.first_line_indent = Pt(0)
                    p.paragraph_format.space_before = Pt(12)
                    p.paragraph_format.space_after = Pt(6)
                # Block Text / Blockquotes
                elif style_name == "Block Text" or style_name == "Quote":
                    p.paragraph_format.left_indent = Inches(0.4)
                    p.paragraph_format.right_indent = Inches(0.4)
                    p.paragraph_format.first_line_indent = Pt(0)
                    p.paragraph_format.space_before = Pt(6)
                    p.paragraph_format.space_after = Pt(6)
                    self.apply_shading(p, "F9F9F9")
                    for r in p.runs:
                        self.set_run_fonts(r, font_en="Calibri", font_zh="楷体", size_pt=10.5, italic=True)
                # Body / List / Caption
                else:
                    is_list_item = style_name.startswith("List") or style_name == "Compact" or text.startswith("- ") or text.startswith("* ") or (len(text) > 0 and text[0].isdigit() and ". " in text[:4])
                    is_caption = style_name == "Image Caption" or text.startswith("图 ") or text.startswith("Fig.")
                    
                    if is_list_item:
                        p.paragraph_format.first_line_indent = Pt(0)
                        p.paragraph_format.left_indent = Inches(0.3)
                        p.paragraph_format.space_after = Pt(3)
                        for r in p.runs:
                            self.set_run_fonts(r, font_en="Times New Roman", font_zh="宋体", size_pt=11)
                    elif is_caption:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p.paragraph_format.first_line_indent = Pt(0)
                        p.paragraph_format.space_before = Pt(4)
                        p.paragraph_format.space_after = Pt(12)
                        for r in p.runs:
                            self.set_run_fonts(r, font_en="Times New Roman", font_zh="宋体", size_pt=9.5, bold=True, color_rgb=(80,80,80))
                    else:
                        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                        p.paragraph_format.first_line_indent = Pt(22)
                        p.paragraph_format.line_spacing = 1.3
                        p.paragraph_format.space_after = Pt(6)
                        for r in p.runs:
                            self.set_run_fonts(r, font_en="Times New Roman", font_zh="宋体", size_pt=11)
                            
            # Tables formatting
            for table in doc.tables:
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                for row_idx, row in enumerate(table.rows):
                    bg_color = "EAEAEA" if row_idx == 0 else "FFFFFF"
                    for cell in row.cells:
                        self.set_cell_background(cell, bg_color)
                        self.set_cell_borders(cell)
                        for p in cell.paragraphs:
                            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if row_idx == 0 else WD_ALIGN_PARAGRAPH.LEFT
                            p.paragraph_format.first_line_indent = Pt(0)
                            p.paragraph_format.space_after = Pt(2)
                            p.paragraph_format.space_before = Pt(2)
                            for r in p.runs:
                                self.set_run_fonts(r, font_en="Times New Roman", font_zh="宋体", size_pt=9.5, bold=(row_idx == 0))
                                
            # Ensure target directory exists and save
            out_dir = os.path.dirname(self.output_docx)
            if out_dir:
                os.makedirs(out_dir, exist_ok=True)
            doc.save(self.output_docx)
            
        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)
