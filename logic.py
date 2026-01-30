import re
import docx
from docx import Document
from docx.shared import Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from pptx import Presentation
from pptx.util import Inches as PptxInches
from pptx.dml.color import RGBColor as RGB
from pptx.enum.shapes import MSO_SHAPE
import os

class TextBeautifier:
    """
    A class to parse text and generate beautiful Word and PowerPoint documents
    """
    
    def __init__(self):
        # Define corporate blue colors
        # Word Helpers (docx.shared.RGBColor)
        self.TITLE_COLOR = RGBColor(0, 51, 102)      # Dark blue
        self.HEADER_COLOR = RGBColor(51, 102, 204)   # Medium blue
        self.BODY_COLOR = RGBColor(0, 0, 0)          # Black
        
        # PPT Helpers (pptx.dml.color.RGBColor as RGB)
        self.PPT_BLUE_BAR_COLOR = RGB(0, 51, 102)        # Dark blue for PPT bar
        self.PPT_TITLE_COLOR = RGB(0, 51, 102)
        self.PPT_HEADER_COLOR = RGB(51, 102, 204)
        self.PPT_BODY_COLOR = RGB(0, 0, 0)
        
        self.MARGINS = {
            'narrow': {'in': 0.5, 'cm': 1.27},
            'normal': {'in': 1.0, 'cm': 2.54},
            'wide': {'in': 1.5, 'cm': 3.81}
        }
    
    def parse_text(self, text):
        """
        Parse the input text using markdown-it-py
        """
        from markdown_it import MarkdownIt
        md = MarkdownIt()
        md.enable('table')
        tokens = md.parse(text)
        
        parsed_elements = []
        
        # State tracking
        current_list_type = None # 'bullet' or 'ordered'
        list_stack = [] # To handle nested lists (basic support)
        
        i = 0
        while i < len(tokens):
            token = tokens[i]
            
            if token.type == 'heading_open':
                # Header
                level = int(token.tag[1:])
                # The next token is inline which contains the text
                inline_token = tokens[i+1]
                content = self._render_inline(inline_token.children)
                parsed_elements.append({
                    'type': 'header',
                    'level': level,
                    'text': content
                })
                i += 2 # Skip inline and heading_close
            
            elif token.type == 'bullet_list_open':
                list_stack.append('bullet')
                current_list_type = 'bullet'
                i += 1
            
            elif token.type == 'ordered_list_open':
                list_stack.append('ordered')
                current_list_type = 'ordered'
                i += 1
                
            elif token.type in ['bullet_list_close', 'ordered_list_close']:
                if list_stack:
                    list_stack.pop()
                    current_list_type = list_stack[-1] if list_stack else None
                i += 1

            elif token.type == 'list_item_open':
                # List item
                # Capture content until list_item_close
                # Note: nested lists will appear as children before list_item_close, 
                # but markdown-it structure usually flattens the loop if we just parse inline.
                # However, if there's a nested list, it will be distinct tokens.
                
                # Simple logic: Look for the first paragraph/inline content
                # If there are sub-lists, our main loop will catch them because we advance manually.
                # Wait, if we advance `i` manually past the item content, we might skip the sub-list open token.
                # SO: We should only capture the *text* of this item, and let the loop handle children?
                # Structure: list_item_open -> paragraph_open -> inline -> paragraph_close -> ... -> list_item_close
                # If nested: list_item_open -> paragraph_open -> inline -> paragraph_close -> bullet_list_open ...
                
                # Strategy: We consumed list_item_open.
                # We expect paragraph_open next usually.
                # We'll just continue scanning. BUT we need to know we are "in a list item" to label the next paragraph as a bullet/numbered item.
                # Actually, simpler:
                # If we encounter a `paragraph` and we know we are inside a list (check stack?), we treat it as a list item.
                i += 1
            
            elif token.type == 'list_item_close':
                i += 1

            elif token.type == 'blockquote_open':
                # Handle blockquote
                # Similar to list, it wraps paragraphs.
                # We can handle it by checking if next token is paragraph and modifying its type.
                # Or consume it here.
                # Let's simple-consume: Find content and treat as 'blockquote' element.
                
                j = i + 1
                content_parts = []
                while j < len(tokens) and tokens[j].type != 'blockquote_close':
                    if tokens[j].type == 'inline':
                        content_parts.append(self._render_inline(tokens[j].children))
                    elif tokens[j].type == 'fence':
                         # Code inside quote?
                         content_parts.append(tokens[j].content)
                    j += 1
                
                parsed_elements.append({
                    'type': 'blockquote',
                    'text': " ".join(content_parts).strip()
                })
                i = j + 1 # Skip close
            
            elif token.type == 'paragraph_open':
                # Regular paragraph
                inline_token = tokens[i+1]
                content = self._render_inline(inline_token.children)
                
                element_type = 'paragraph'
                if current_list_type:
                    element_type = current_list_type # 'bullet' or 'ordered'
                
                parsed_elements.append({
                    'type': element_type,
                    'text': content
                })
                i += 2 # Skip inline and paragraph_close
            
            elif token.type == 'table_open':
                # Table
                table_data = {
                    'type': 'table',
                    'rows': []
                }
                i += 1
                current_row = []
                
                while i < len(tokens) and tokens[i].type != 'table_close':
                    t = tokens[i]
                    if t.type == 'tr_open':
                        current_row = []
                    elif t.type == 'tr_close':
                        table_data['rows'].append(current_row)
                    elif t.type in ['th_open', 'td_open']:
                        # Look ahead for content
                        j = i + 1
                        cell_content = ""
                        while j < len(tokens) and tokens[j].type not in ['th_close', 'td_close']:
                            if tokens[j].type == 'inline':
                                cell_content = self._render_inline(tokens[j].children)
                            j += 1
                        current_row.append(cell_content)
                        i = j # Move to close tag
                    i += 1
                
                parsed_elements.append(table_data)
                i += 1 # Skip table_close
                
            elif token.type == 'fence':
                # Code block
                parsed_elements.append({
                    'type': 'code_block',
                    'text': token.content,
                    'language': token.info
                })
                i += 1
            
            elif token.type == 'hr':
                elements_type = 'horizontal_rule'
                parsed_elements.append({
                    'type': 'horizontal_rule'
                })
                i += 1

            else:
                i += 1
        
        return parsed_elements

    def _render_inline(self, tokens):
        """
        Render inline tokens back to string with custom safe markers
        """
        if not tokens:
            return ""
        
        result = ""
        for token in tokens:
            if token.type == 'text':
                result += token.content
            elif token.type == 'strong_open':
                result += "{{BOLD}}"
            elif token.type == 'strong_close':
                result += "{{/BOLD}}"
            elif token.type == 'em_open':
                result += "{{ITALIC}}"
            elif token.type == 'em_close':
                result += "{{/ITALIC}}"
            elif token.type == 'code_inline':
                # Escape backslashes if any? For now just wrap content
                result += f"{{{{CODE}}}}{token.content}{{{{/CODE}}}}"
            elif token.type == 'link_open':
                href = token.attrGet('href')
                result += f"{{{{LINK|{href}|"
            elif token.type == 'link_close':
                result += "}}"
            elif token.type == 'softbreak':
                result += " " # Markdown softbreak is a space usually
            elif token.type == 'hardbreak':
                result += "\n" # Or a special marker if needed, but \n is fine for text
            # Add more inline types if needed
            
        return result
    
    def apply_formatting_ppt(self, paragraph, text):
        """
        Apply formatting to PPT paragraph using {{TAG}} markers
        """
        parts = re.split(r'(\{\{.*?\}\})', text)
        
        is_bold = False
        is_italic = False
        is_code = False
        
        # Clear existing runs if any (usually empty)
        paragraph.clear()
        
        for part in parts:
            if not part: continue
            
            if part == "{{BOLD}}": is_bold = True
            elif part == "{{/BOLD}}": is_bold = False
            elif part == "{{ITALIC}}": is_italic = True
            elif part == "{{/ITALIC}}": is_italic = False
            elif part == "{{CODE}}": is_code = True
            elif part == "{{/CODE}}": is_code = False
            elif part.startswith("{{"): continue # Skip other tags
            
            else:
                run = paragraph.add_run()
                run.text = part
                run.font.bold = is_bold
                run.font.italic = is_italic
                
                if is_code:
                    run.font.name = 'Consolas'
                    run.font.color.rgb = RGB(220, 50, 50)
                else:
                    # Default PPT font
                    run.font.name = 'Calibri'
                    run.font.color.rgb = self.PPT_BODY_COLOR

    def apply_formatting(self, paragraph, text):
        """
        Apply formatting to text using {{TAG}} markers.
        Parses markers like {{BOLD}}, {{ITALIC}}, {{CODE}}, {{LINK|href|text}}
        and adds runs to the paragraph.
        """
        # Regex to capture all tags: {{TAG}} or {{/TAG}} or {{LINK|...}}
        # We split by '({{.*?}})' to keep delimiters
        parts = re.split(r'(\{\{.*?\}\})', text)
        
        # State tracking
        is_bold = False
        is_italic = False
        is_code = False
        link_href = None
        
        for part in parts:
            if not part:
                continue
                
            if part == "{{BOLD}}":
                is_bold = True
            elif part == "{{/BOLD}}":
                is_bold = False
            elif part == "{{ITALIC}}":
                is_italic = True
            elif part == "{{/ITALIC}}":
                is_italic = False
            elif part == "{{CODE}}":
                is_code = True
            elif part == "{{/CODE}}":
                is_code = False
            elif part.startswith("{{LINK|"):
                # Format: {{LINK|url|
                # We expect the next text chunks to be part of the link until {{/LINK}}??
                # Wait, parsing logic in _render_inline was: result += f"{{{{LINK|{href}|" then ... result += "}}"
                # So it's: {{LINK|url|CONTENT}} 
                # Actually _render_inline logic: {{LINK|url|  ... content ... }} -> Wait, link_close adds }}
                # This is a bit ambiguous if content has }}.
                # Let's check _render_inline again. 
                # It emits `{{LINK|href|` then content then `}}`. Content is just text or other tags? 
                # If nested tags, simple split might fail. But markdown-it usually flatters? No.
                # However, for now let's assume simple implementation.
                
                # Correction: relying on simple regex split for `}}` might be tricky if it closes the wrong thing.
                # But `}}` is unique enough (unless code has it).
                
                # Let's support BOLD, ITALIC, CODE first which are causing the visual bugs.
                # The user issue is specifically seeing {{CODE}} text.
                pass
            
            elif part.startswith("{{") and part.endswith("}}"):
                # Unknown tag or Link start/end logic which is tricky.
                # If it's `}}` from link close:
                pass
            
            else:
                # Text content
                run = paragraph.add_run(part)
                run.bold = is_bold
                run.italic = is_italic
                
                if is_code:
                    run.font.name = 'Consolas'
                    run.font.color.rgb = RGBColor(220, 50, 50) # Red-ish for code
                    # Optional: background color requires shading (complex in python-docx)
                    
                # Default Font (can be overridden by caller if they iterate runs, but usually set on para style)
                # But we want to maintain base style
                if not is_code:
                     run.font.name = 'Calibri'
                     run.font.color.rgb = self.BODY_COLOR 
                     # Note: This hardcodes body color, which might override Header color if we are in a header.
                     # We should generally NOT set font/color if not needed, or let caller handle it.
                     # BUT, we are adding runs here.
                     
                     # SOLUTION: apply_formatting shouldn't set generic font/color, only the *formatting* differences.
                     # The Paragraph style holds the defaults. 
                     pass

    def generate_word(self, text, margin_type='normal'):
        """
        Generate a Word document with corporate blue theme
        """
        doc = Document()
        
        # Set document margins
        sections = doc.sections
        margin_size = self.MARGINS.get(margin_type, self.MARGINS['normal'])['in']
        for section in sections:
            section.left_margin = Inches(margin_size)
            section.right_margin = Inches(margin_size)
            section.top_margin = Inches(margin_size)
            section.bottom_margin = Inches(margin_size)
        
        # Parse the text
        elements = self.parse_text(text)
        
        if not elements:
            return doc
        
        # Handle the first line as title
        title_element = elements[0]
        if title_element['type'] in ['header', 'paragraph']:
            title_text = title_element['text']
            
            # Create title paragraph
            title_para = doc.add_heading(level=0)
            # Remove default run if any
            title_para.clear() # clear() not available on Paragraph? No.
            # actually add_heading adds a paragraph. It starts empty.
            
            self.apply_formatting(title_para, title_text)
            
            # Format title runs
            title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in title_para.runs:
                 run.font.size = docx.shared.Pt(24)
                 run.font.color.rgb = self.TITLE_COLOR
                 if not run.italic: run.font.bold = True # Base title bold, keep italic if set
            
            # Add some space after title
            doc.add_paragraph()
            
            elements = elements[1:]  # Remove the first element since it's the title
        
        # Process the remaining elements
        for element in elements:
            if element['type'] == 'header':
                header_para = doc.add_heading(level=min(element['level'], 9))
                self.apply_formatting(header_para, element['text'])
                
                # Format header runs
                for run in header_para.runs:
                    run.font.size = docx.shared.Pt(16)
                    run.font.color.rgb = self.HEADER_COLOR
                    if not run.italic: run.font.bold = True
            
            elif element['type'] == 'bullet':
                para = doc.add_paragraph(style='List Bullet')
                self.apply_formatting(para, element['text'])
                
                # Format bullet point runs
                for run in para.runs:
                    if not run.font.name: run.font.name = 'Calibri'
                    # run.font.size = docx.shared.Pt(11) # Optional, let style handle it.
                    if not run.font.color.rgb: run.font.color.rgb = self.BODY_COLOR
            
            elif element['type'] == 'paragraph':
                para = doc.add_paragraph()
                self.apply_formatting(para, element['text'])
                
                # Format body text runs
                para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                for run in para.runs:
                     if not run.font.name: run.font.name = 'Calibri'
                     run.font.size = docx.shared.Pt(11)
                     if not run.font.color.rgb: run.font.color.rgb = self.BODY_COLOR
 
            elif element['type'] == 'code_block':
                para = doc.add_paragraph()
                run = para.add_run(element['text']) # Code block is raw text, no inline formatting usually?
                # Actually code blocks are raw.
                
                # Format code block
                run.font.name = 'Consolas'
                run.font.size = docx.shared.Pt(10)
                run.font.color.rgb = RGBColor(50, 50, 50)
                
                para.paragraph_format.left_indent = Inches(0.5)
                para.paragraph_format.space_before = docx.shared.Pt(6)
                para.paragraph_format.space_after = docx.shared.Pt(6)
            
            elif element['type'] == 'table':
                rows = element['rows']
                if not rows:
                    continue
                
                # Create table
                num_cols = len(rows[0])
                table = doc.add_table(rows=len(rows), cols=num_cols)
                table.style = 'Table Grid'
                
                for i, row_data in enumerate(rows):
                    row = table.rows[i]
                    for j, cell_text in enumerate(row_data):
                        if j < len(row.cells):
                            cell = row.cells[j]
                            p = cell.paragraphs[0]
                            self.apply_formatting(p, cell_text)
                            
                            # Style runs
                            for run in p.runs:
                                run.font.name = 'Calibri'
                                run.font.size = docx.shared.Pt(10)
                                if i == 0:
                                    run.font.bold = True
        
        return doc

    def generate_ppt(self, text, margin_type='normal'):
        """
        Generate a PowerPoint presentation with clean design and dynamic layout
        """
        prs = Presentation()
        
        # Layouts
        title_slide_layout = prs.slide_layouts[0]
        content_slide_layout = prs.slide_layouts[1]
        blank_slide_layout = prs.slide_layouts[6]
        
        # Constants for layout
        SLIDE_WIDTH = PptxInches(10)
        SLIDE_HEIGHT = PptxInches(5.625)
        
        margin_size = self.MARGINS.get(margin_type, self.MARGINS['normal'])['in']
        MARGIN_X = PptxInches(margin_size)
        
        MARGIN_TOP = PptxInches(1.2)
        MARGIN_BOTTOM = PptxInches(0.5)
        CONTENT_WIDTH = SLIDE_WIDTH - (MARGIN_X * 2)
        
        # State tracking
        current_slide = None
        current_y = MARGIN_TOP
        slide_title = None

        def add_new_slide(title_text=None):
            nonlocal current_slide, current_y, slide_title
            
            # Add footer bar to previous slide
            if current_slide:
                 self._add_blue_bar(current_slide, prs)

            current_slide = prs.slides.add_slide(content_slide_layout)
            current_y = MARGIN_TOP
            
            # Set Title
            if title_text:
                slide_title = title_text
            
            # Apply title to new slide
            if slide_title:
                title_shape = current_slide.shapes.title
                if title_shape:
                    title_shape.text = slide_title
                    title_shape.text_frame.paragraphs[0].font.size = PptxInches(0.4) # Reduced from 0.44
                    title_shape.text_frame.paragraphs[0].font.color.rgb = self.PPT_TITLE_COLOR
                    # Push content down below title
                    current_y = max(current_y, title_shape.top + title_shape.height + PptxInches(0.2))

        def check_overflow(height_needed):
            nonlocal current_y
            if current_y + height_needed > SLIDE_HEIGHT - MARGIN_BOTTOM:
                add_new_slide() # Continues with same title
                return True
            return False

        # Parse text
        elements = self.parse_text(text)
        if not elements:
            return prs

        # Handle Title Slide
        first_elem = elements[0]
        if first_elem['type'] in ['header', 'paragraph']:
            s = prs.slides.add_slide(title_slide_layout)
            t = s.shapes.title
            t.text = first_elem['text']
            t.text_frame.paragraphs[0].font.size = PptxInches(0.5) # Reduced from 0.6
            t.text_frame.paragraphs[0].font.color.rgb = self.PPT_TITLE_COLOR
            elements = elements[1:]
        
        # Process Content
        for element in elements:
            
            if element['type'] == 'header':
                # New section
                # If Level 1 or 2, new slide.
                # If Level > 2, treated as subheader in current slide.
                
                if element['level'] <= 2:
                    add_new_slide(element['text'])
                else:
                    # Subheader
                    # Just add a paragraph with bold
                    
                     # Estimate height
                    height = PptxInches(0.4)
                    check_overflow(height)
                    
                    if current_slide is None:
                        add_new_slide("Document Content")
                        
                    textbox = current_slide.shapes.add_textbox(MARGIN_X, current_y, CONTENT_WIDTH, height)
                    p = textbox.text_frame.paragraphs[0]
                    self.apply_formatting_ppt(p, element['text'])
                    # Apply base styles to all runs if not set? 
                    # apply_formatting_ppt sets font/color. 
                    # But for Headers we want specific color/size.
                    for run in p.runs:
                         run.font.size = PptxInches(0.28)
                         run.font.color.rgb = self.PPT_HEADER_COLOR
                         if not run.font.italic: run.font.bold = True
                    
                    current_y += height
            
            elif element['type'] in ['paragraph', 'bullet', 'ordered', 'blockquote']:
                # Estimate height (rough approx)
                text_len = len(element['text'])
                lines = max(1, text_len // 80) + 1
                height = PptxInches(0.4 * lines)
                
                if current_slide is None:
                    add_new_slide("Content")
                
                check_overflow(height)
                
                # Add text box
                textbox = current_slide.shapes.add_textbox(MARGIN_X, current_y, CONTENT_WIDTH, height)
                tf = textbox.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                
                # Render with formatting
                # For bullet/ordered, we might need a prefix run
                prefix = ""
                if element['type'] == 'bullet':
                    prefix = "• "
                elif element['type'] == 'ordered':
                    prefix = "1. "
                
                # We need to prepend prefix. 
                # apply_formatting_ppt clears paragraph.
                # So let's construct full text or handle prefix manually.
                # Simpler: format the content, then insert prefix run at start?
                # Or just Prepend prefix to text passed to formatter?
                # Yes, but prefix shouldn't interpret tags. 
                
                self.apply_formatting_ppt(p, prefix + element['text'])
                
                for run in p.runs:
                     if run.text.startswith(prefix) and not run.font.name:
                         # This logic is flaky if prefix is split.
                         pass
                     
                     if element['type'] == 'blockquote':
                         run.font.italic = True
                         run.font.color.rgb = RGB(100, 100, 100)
                     else:
                         if not run.font.color.rgb: run.font.color.rgb = self.PPT_BODY_COLOR
                     
                     if is_code := (run.font.name == 'Consolas'):
                         pass # Keep code style
                     else:
                         run.font.size = PptxInches(0.2)
                
                if element['type'] == 'bullet':
                    p.level = 0
                elif element['type'] == 'ordered':
                    # p.level = 0
                    pass
                elif element['type'] == 'blockquote':
                    p.level = 1
                    
                current_y += height
            
            elif element['type'] == 'horizontal_rule':
                height = PptxInches(0.1)
                check_overflow(height)
                shape = current_slide.shapes.add_shape(
                    MSO_SHAPE.LINE_INVERSE, MARGIN_X, current_y + height/2, CONTENT_WIDTH, 0
                )
                shape.line.color.rgb = RGB(200, 200, 200)
                current_y += height + PptxInches(0.2)
            
            elif element['type'] == 'table':
                rows = element['rows']
                if not rows: continue
                
                num_rows = len(rows)
                row_height = PptxInches(0.4) # Base row height
                total_height = row_height * num_rows
                
                if current_slide is None:
                    add_new_slide("Data Table")
                
                check_overflow(total_height)
                
                # Create Table
                # Center table horizontally if it's not full width? For now full width is safer
                table_shape = current_slide.shapes.add_table(
                    num_rows, len(rows[0]), MARGIN_X, current_y, CONTENT_WIDTH, total_height
                ).table
                
                # Formatting
                col_width = CONTENT_WIDTH / len(rows[0])
                for i in range(len(rows[0])):
                    table_shape.columns[i].width = int(col_width)
                
                for i, row_vals in enumerate(rows):
                    for j, val in enumerate(row_vals):
                        if j < len(table_shape.columns):
                            cell = table_shape.cell(i, j)
                            # cell.text = val # This overwrites everything.
                            p = cell.text_frame.paragraphs[0]
                            self.apply_formatting_ppt(p, val)
                            
                            # Apply Loop-level styling to runs
                            for run in p.runs:
                                if not run.font.name: run.font.name = "Calibri"
                                run.font.size = PptxInches(0.15)
                                
                                if i == 0:
                                    run.font.bold = True
                                    run.font.color.rgb = RGB(255, 255, 255)
                                else:
                                    if not run.font.color.rgb: run.font.color.rgb = RGB(0,0,0)

                            # Cell Backgrounds
                            if i == 0:
                                cell.fill.solid()
                                cell.fill.fore_color.rgb = self.PPT_HEADER_COLOR
                            else:
                                cell.fill.solid()
                                cell.fill.fore_color.rgb = RGB(245, 245, 245) if i % 2 == 0 else RGB(255, 255, 255)

                current_y += total_height + PptxInches(0.2)
            
            elif element['type'] == 'code_block':
                # Constants
                LINE_HEIGHT = 0.25
                PADDING = 0.3
                
                # Convert to EMUs for math
                LINE_HEIGHT_EMU = PptxInches(LINE_HEIGHT)
                PADDING_EMU = PptxInches(PADDING)
                
                MAX_CONTENT_HEIGHT = SLIDE_HEIGHT - MARGIN_TOP - MARGIN_BOTTOM
                
                # Full content metrics
                full_text = element['text']
                total_lines = full_text.count('\n') + 1
                total_height = PptxInches(LINE_HEIGHT * total_lines) + PptxInches(PADDING)
                
                # Check if splitting is needed
                if total_height > MAX_CONTENT_HEIGHT:
                    # Recursive Splitting Strategy
                    lines = full_text.split('\n')
                    
                    # Calculate max lines per slide
                    # MAX_CONTENT_HEIGHT (EMU) - PADDING (EMU) = space for text (EMU)
                    # space / LINE_HEIGHT (EMU) = num lines
                    max_lines_per_slide = int((MAX_CONTENT_HEIGHT - PADDING_EMU) / LINE_HEIGHT_EMU)
                    max_lines_per_slide = max(5, max_lines_per_slide) # Safety minimum
                    
                    # Chunk logic
                    current_line_idx = 0
                    while current_line_idx < len(lines):
                        # Determine how many lines fit on THIS slide?
                        
                        # Check remaining space on current slide
                        space_left = SLIDE_HEIGHT - MARGIN_BOTTOM - current_y
                        # space_left is an int (EMU)
                        lines_fit_here = int((space_left - PADDING_EMU) / LINE_HEIGHT_EMU)
                        
                        if lines_fit_here < 5: # If space is too small, force new slide
                            check_overflow(MAX_CONTENT_HEIGHT) # Forces new slide
                            lines_fit_here = max_lines_per_slide
                        
                        # Take chunk
                        chunk_end = min(current_line_idx + lines_fit_here, len(lines))
                        chunk_lines = lines[current_line_idx:chunk_end]
                        chunk_text = '\n'.join(chunk_lines)
                        
                        chunk_height = PptxInches(LINE_HEIGHT * len(chunk_lines)) + PptxInches(PADDING)
                        
                        if current_slide is None:
                            add_new_slide("Code Snippet")

                        # Add shape
                        shape = current_slide.shapes.add_shape(
                            MSO_SHAPE.ROUNDED_RECTANGLE, MARGIN_X, current_y, CONTENT_WIDTH, chunk_height
                        )
                        shape.fill.solid()
                        shape.fill.fore_color.rgb = RGB(245, 246, 250)
                        shape.line.color.rgb = RGB(220, 221, 225)
                        
                        tf = shape.text_frame
                        tf.clear()
                        tf.margin_top = PptxInches(0.1)
                        tf.margin_left = PptxInches(0.1)
                        
                        p = tf.paragraphs[0]
                        p.text = chunk_text
                        p.font.name = "Consolas"
                        p.font.size = PptxInches(0.14)
                        p.font.color.rgb = RGB(47, 54, 64)
                        
                        current_y += chunk_height + PptxInches(0.2)
                        current_line_idx = chunk_end
                        
                        # Prepare for next chunk if needed
                        if current_line_idx < len(lines):
                            # Force new slide for next chunk
                            add_new_slide(slide_title + " (cont.)" if slide_title else "Code Snippet (cont.)")

                else:
                    # Fits on a single slide (potentially new one)
                    if current_slide is None:
                        add_new_slide("Code Snippet")
                    
                    check_overflow(total_height)
                    
                    # Add background shape
                    shape = current_slide.shapes.add_shape(
                        MSO_SHAPE.ROUNDED_RECTANGLE, MARGIN_X, current_y, CONTENT_WIDTH, total_height
                    )
                    shape.fill.solid()
                    shape.fill.fore_color.rgb = RGB(245, 246, 250)
                    shape.line.color.rgb = RGB(220, 221, 225)
                    
                    tf = shape.text_frame
                    tf.clear()
                    tf.margin_top = PptxInches(0.1)
                    tf.margin_left = PptxInches(0.1)
                    
                    p = tf.paragraphs[0]
                    p.text = element['text']
                    p.font.name = "Consolas"
                    p.font.size = PptxInches(0.14)
                    p.font.color.rgb = RGB(47, 54, 64)
                    
                    current_y += total_height + PptxInches(0.2)
        
        # Final footer
        if current_slide:
            self._add_blue_bar(current_slide, prs)
            
        return prs

    def _add_blue_bar(self, slide, prs):
        """
        Add a small blue bar at the bottom of the slide for aesthetics
        """
        # Add a blue rectangle at the bottom of the slide
        left = PptxInches(0)
        top = PptxInches(6.5)  # Position near bottom
        width = PptxInches(10)  # Full width
        height = PptxInches(0.2)  # Small height
        
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, left, top, width, height
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = self.PPT_BLUE_BAR_COLOR
        shape.line.color.rgb = self.PPT_BLUE_BAR_COLOR


    def generate_html(self, text, doc_type='word', margin_type='normal'):
        """
        Generate HTML preview of the document
        """
        elements = self.parse_text(text)
        
        # Map margin name to CSS value
        margin_val = self.MARGINS.get(margin_type, self.MARGINS['normal'])['in']
        padding_css = f"{margin_val}in"
        
        if doc_type == 'html':
             # Simple Web View (Single Page)
             # Ignore margin_type for HTML mode as it is full bleed/fluid usually
             html_parts = ['<div class="html-preview-doc bg-white shadow-lg p-12 mx-auto" style="max-width: 900px; min-height: 100%; box-sizing: border-box; color: #24292e; font-family: -apple-system, BlinkMacSystemFont, Segoe UI, Helvetica, Arial, sans-serif;">']
             
             # Title
             if elements and elements[0]['type'] in ['header', 'paragraph']:
                title = elements[0]['text']
                formatted_title = self._format_html_text(title)
                html_parts.append(f'<h1 style="border-bottom: 1px solid #eaecef; padding-bottom: .3em; font-size: 2em; margin-bottom: 16px; font-weight: 600; line-height: 1.25;">{formatted_title}</h1>')
                elements = elements[1:]

             for element in elements:
                formatted_text = self._format_html_text(element.get('text', ''))
                
                if element['type'] == 'header':
                    level = min(element['level'], 6)
                    # GitHub-like styles
                    sizes = {1: '2em', 2: '1.5em', 3: '1.25em', 4: '1em', 5: '0.875em', 6: '0.85em'}
                    size = sizes.get(level, '1em')
                    border = 'border-bottom: 1px solid #eaecef; padding-bottom: .3em;' if level < 3 else ''
                    html_parts.append(f'<h{level} style="font-size: {size}; margin-top: 24px; margin-bottom: 16px; font-weight: 600; line-height: 1.25; {border}">{formatted_text}</h{level}>')

                elif element['type'] == 'paragraph':
                    html_parts.append(f'<p style="margin-bottom: 16px; line-height: 1.5;">{formatted_text}</p>')

                elif element['type'] == 'bullet':
                    html_parts.append(f'<div style="margin-left: 20px; list-style-type: disc; display: list-item; margin-bottom: 4px;">{formatted_text}</div>')
                
                elif element['type'] == 'ordered':
                     html_parts.append(f'<div style="margin-left: 20px; list-style-type: decimal; display: list-item; margin-bottom: 4px;">{formatted_text}</div>')

                elif element['type'] == 'blockquote':
                    html_parts.append(f'<blockquote style="padding: 0 1em; color: #6a737d; border-left: 0.25em solid #dfe2e5; margin: 0 0 16px 0;">{formatted_text}</blockquote>')
                
                elif element['type'] == 'horizontal_rule':
                    html_parts.append('<hr style="height: 0.25em; padding: 0; margin: 24px 0; background-color: #e1e4e8; border: 0;">')

                elif element['type'] == 'table':
                    rows = element['rows']
                    if rows:
                        table_html = ['<table style="border-collapse: collapse; width: 100%; margin-bottom: 16px; display: block; overflow: auto;">']
                        for i, row in enumerate(rows):
                             # ... logic similar to word but styled for web ...
                             table_html.append('<tr>')
                             for cell in row:
                                formatted_cell = self._format_html_text(cell)
                                if i == 0:
                                     table_html.append(f'<th style="border: 1px solid #dfe2e5; padding: 6px 13px; font-weight: 600;">{formatted_cell}</th>')
                                else:
                                     bg_color = '#f6f8fa' if i % 2 == 0 else '#ffffff' # Alternate rows
                                     table_html.append(f'<td style="border: 1px solid #dfe2e5; padding: 6px 13px;">{formatted_cell}</td>')
                             table_html.append('</tr>')
                        table_html.append('</table>')
                        html_parts.append('\n'.join(table_html))

                elif element['type'] == 'code_block':
                    lang = element.get('language', '')
                    code = element.get('text', '')
                    code = code.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                    html_parts.append(f'<pre style="padding: 16px; overflow: auto; line-height: 1.45; background-color: #f6f8fa; border-radius: 6px; margin-bottom: 16px;"><code class="{lang}" style="font-family: SFMono-Regular, Consolas, Liberation Mono, Menlo, monospace; font-size: 85%;">{code}</code></pre>')

             html_parts.append('</div>')
             return '\n'.join(html_parts)

        elif doc_type == 'word':
            # Constants for pagination (approximate A4 in mm)
            PAGE_HEIGHT = 250 
            current_y = 0
            
            pages = []
            current_page_content = []
            
            def create_page_html(content_list):
                content_str = '\n'.join(content_list)
                return f'<div class="word-page bg-white shadow-lg mx-auto mb-8" style="padding: {padding_css}; width: 100%; min-height: 100%; box-sizing: border-box; color: black; font-family: Calibri, sans-serif; position: relative; overflow: hidden;">{content_str}</div>'

            # Title Handling
            if elements and elements[0]['type'] in ['header', 'paragraph']:
                title = elements[0]['text']
                formatted_title = self._format_html_text(title)
                current_page_content.append(f'<h1 style="text-align: center; font-size: 24pt; color: rgb(0, 51, 102); font-weight: bold; margin-bottom: 24pt;">{formatted_title}</h1>')
                current_y += 40 # Approx height for title
                elements = elements[1:]
            
            for element in elements:
                formatted_text = self._format_html_text(element.get('text', ''))
                element_height = 0
                html_snippet = ""
                
                if element['type'] == 'header':
                    level = min(element['level'], 6)
                    size = f"{24 - (level*2)}pt"
                    element_height = 15
                    html_snippet = f'<h{level} style="font-size: {size}; color: rgb(51, 102, 204); font-weight: bold; margin-top: 12pt; margin-bottom: 6pt;">{formatted_text}</h{level}>'
                
                elif element['type'] in ['paragraph', 'bullet', 'ordered', 'blockquote']:
                    text_len = len(element['text'])
                    lines = max(1, text_len // 90) + 1
                    element_height = lines * 6 + 4 
                    
                    if element['type'] == 'bullet':
                        html_snippet = f'<div style="margin-left: 20px; font-size: 11pt; margin-bottom: 4pt;">• {formatted_text}</div>'
                    elif element['type'] == 'ordered':
                        html_snippet = f'<div style="margin-left: 20px; font-size: 11pt; margin-bottom: 4pt;">1. {formatted_text}</div>'
                    elif element['type'] == 'blockquote':
                        html_snippet = f'<blockquote style="border-left: 4px solid #ccc; margin: 10px 0; padding-left: 10px; color: #666; font-style: italic;">{formatted_text}</blockquote>'
                    else:
                        html_snippet = f'<p style="font-size: 11pt; text-align: justify; margin-bottom: 8pt;">{formatted_text}</p>'

                elif element['type'] == 'horizontal_rule':
                    element_height = 10
                    html_snippet = '<hr style="border: 0; border-top: 1px solid #ccc; margin: 20px 0;">'

                elif element['type'] == 'table':
                    rows = element['rows']
                    if rows:
                        num_rows = len(rows)
                        element_height = num_rows * 10 + 10
                        
                        table_html = ['<table style="width: 100%; border-collapse: collapse; margin-bottom: 12pt; font-size: 10pt;">']
                        for i, row in enumerate(rows):
                            table_html.append('<tr>')
                            for cell in row:
                                formatted_cell = self._format_html_text(cell)
                                if i == 0:
                                    table_html.append(f'<th style="border: 1px solid #000; padding: 4pt; background-color: #f0f0f0; font-weight: bold; text-align: left;">{formatted_cell}</th>')
                                else:
                                    table_html.append(f'<td style="border: 1px solid #000; padding: 4pt;">{formatted_cell}</td>')
                            table_html.append('</tr>')
                        table_html.append('</table>')
                        html_snippet = '\n'.join(table_html)

                elif element['type'] == 'code_block':
                    lang = element.get('language', '')
                    code = element.get('text', '')
                    code = code.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                    lines = code.count('\n') + 1
                    element_height = lines * 5 + 20
                    html_snippet = f'<pre style="background-color: #f6f8fa; border-radius: 6px; padding: 16px; overflow: auto; margin-bottom: 12px;"><code class="language-{lang}" style="font-family: Consolas, monospace; font-size: 10pt; color: #333;">{code}</code></pre>'
                
                # Check for page break
                if current_y + element_height > PAGE_HEIGHT and current_page_content:
                    pages.append(create_page_html(current_page_content))
                    current_page_content = []
                    current_y = 0
                
                current_page_content.append(html_snippet)
                current_y += element_height
            
            # Flush final page
            if current_page_content or not pages:
                pages.append(create_page_html(current_page_content))
                
            return '\n'.join(pages)
            
        elif doc_type == 'ppt':
            # Removed items-center to prevent left-overflow on small screens
            html_parts = ['<div class="ppt-preview-container flex flex-col gap-8 w-full">']
            
            def start_slide():
                # Added mx-auto for centering when space allows, flex-shrink-0 to prevent squishing
                # Changed height to min-height to allow expansion for large tables without overlapping footer
                return f'<div class="ppt-slide bg-white shadow-lg relative overflow-hidden mx-auto" style="width: 10in; min-height: 5.625in; padding: {padding_css}; padding-bottom: 0.8in; flex-shrink: 0; display: flex; flex-direction: column;">'
            
            def end_slide(add_bar=True):
                bar_html = ''
                if add_bar:
                    bar_html = f'<div style="position: absolute; bottom: 0.5in; left: 0; width: 100%; height: 0.2in; background-color: rgb(0, 51, 102);"></div>'
                return f'{bar_html}</div>'

            # Title Slide
            if elements and elements[0]['type'] in ['header', 'paragraph']:
                title = elements[0]['text']
                formatted_title = self._format_html_text(title)
                
                html_parts.append(start_slide())
                html_parts.append(f'<div style="display: flex; flex-direction: column; justify-content: center; align-items: center; height: 100%; text-align: center; padding: 0 40px;">')
                # Reduced font size to avoid overflow on long titles, added padding
                html_parts.append(f'<h1 style="font-size: 34pt; color: rgb(0, 51, 102); font-weight: bold; line-height: 1.2; word-wrap: break-word; max-width: 100%;">{formatted_title}</h1>')
                html_parts.append('</div>')
                html_parts.append(end_slide(add_bar=False))
                
                elements = elements[1:]

            current_slide_content = []
            current_title = None
            bullet_count = 0
            
            for element in elements:
                formatted_text = self._format_html_text(element['text']) if 'text' in element else ''
                
                if element['type'] == 'header':
                    if current_slide_content or current_title:
                        html_parts.append(start_slide())
                        if current_title:
                             html_parts.append(f'<h2 style="font-size: 28pt; color: rgb(0, 51, 102); margin-bottom: 0.5in;">{current_title}</h2>')
                        html_parts.append('<div style="margin-left: 0.5in;">')
                        html_parts.extend(current_slide_content)
                        html_parts.append('</div>')
                        html_parts.append(end_slide())
                        current_slide_content = []
                        bullet_count = 0
                    
                    current_title = formatted_text
                
                elif element['type'] == 'bullet':
                    if bullet_count >= 7:
                        html_parts.append(start_slide())
                        if current_title:
                             html_parts.append(f'<h2 style="font-size: 32pt; color: rgb(0, 51, 102); margin-bottom: 0.5in;">{current_title} (cont.)</h2>')
                        html_parts.append('<div style="margin-left: 0.5in;">')
                        html_parts.extend(current_slide_content)
                        html_parts.append('</div>')
                        html_parts.append(end_slide())
                        current_slide_content = []
                        bullet_count = 0
                    
                    current_slide_content.append(f'<div style="font-size: 14pt; color: rgb(50, 50, 50); margin-bottom: 12pt;">• {formatted_text}</div>')
                    bullet_count += 1
                
                elif element['type'] == 'paragraph':
                    current_slide_content.append(f'<div style="font-size: 14pt; color: rgb(50, 50, 50); margin-left: 30px; margin-bottom: 12pt;">{formatted_text}</div>')

                elif element['type'] == 'table':
                    rows = element['rows']
                    if rows:
                        table_html = ['<table style="width: 100%; border-collapse: collapse; margin-bottom: 12pt; font-size: 12pt;">']
                        for i, row in enumerate(rows):
                            table_html.append('<tr>')
                            for cell in row:
                                formatted_cell = self._format_html_text(cell)
                                if i == 0:
                                    table_html.append(f'<th style="border: 1px solid #ccc; padding: 4pt; background-color: rgb(51, 102, 204); color: white; font-weight: bold; text-align: left;">{formatted_cell}</th>')
                                else:
                                    bg_color = '#f0f0f0' if i % 2 == 0 else '#ffffff'
                                    table_html.append(f'<td style="border: 1px solid #ccc; padding: 4pt; background-color: {bg_color};">{formatted_cell}</td>')
                            table_html.append('</tr>')
                        table_html.append('</table>')
                        current_slide_content.append('\n'.join(table_html))

                elif element['type'] == 'code_block':
                     code = element.get('text', '')
                     code = code.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                     current_slide_content.append(f'<pre style="background-color: #f0f0f0; padding: 12px; font-family: Consolas, monospace; font-size: 10pt; border: 1px solid #ccc;">{code}</pre>')

            if current_slide_content or current_title:
                html_parts.append(start_slide())
                if current_title:
                        html_parts.append(f'<h2 style="font-size: 28pt; color: rgb(0, 51, 102); margin-bottom: 0.5in;">{current_title}</h2>')
                html_parts.append('<div style="margin-left: 0.5in;">')
                html_parts.extend(current_slide_content)
                html_parts.append('</div>')
                html_parts.append(end_slide())

            html_parts.append('</div>')
            return '\n'.join(html_parts)
        
        return "<div>Invalid document type</div>"

    def _format_html_text(self, text):
        """
        Apply HTML formatting by transforming intermediate tags
        """
        # Escape special HTML chars in the TEXT parts?
        # Ideally yes, but _render_inline passed raw content.
        # We should escape the text parts but NOT the tags.
        # This is getting complex if we have tags mixed.
        # Simplest approach: Replace tags with HTML tags.
        
        # Handle tags
        text = text.replace('{{BOLD}}', '<strong>')
        text = text.replace('{{/BOLD}}', '</strong>')
        text = text.replace('{{ITALIC}}', '<em>')
        text = text.replace('{{/ITALIC}}', '</em>')
        
        # Code: we want to style it. 
        # Note: the content inside {{CODE}}...{{/CODE}} might contain HTML special chars? 
        # _render_inline passed raw content.
        # We should probably do a global HTML escape on the input text parsing FIRST?
        # No, because currently `text` contains {{TAGS}}. If we escape, we break tags.
        
        # Better: Regex replace with callback?
        # Or simplistic: Just replace formatting tags.
        # We assume content is reasonably safe or we allow some HTML?
        # Let's stick to replacing tags for now to fix the reported bugs.
        
        code_style = 'background-color: #f3f4f6; color: #ef4444; padding: 0.2rem 0.4rem; border-radius: 0.25rem; font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace; font-size: 0.875em;'
        text = text.replace('{{CODE}}', f'<code style="{code_style}">')
        text = text.replace('{{/CODE}}', '</code>')
        
        # Links: {{LINK|href| ... }} matches text ... 
        # Structure from _render_inline is: {{LINK|href|text}}
        # But we simply appended text after {{LINK|href|. So it's {{LINK|href|text}}
        # Wait, my _render_inline logic was: LINK_OPEN -> {{LINK|href| ... LINK_CLOSE -> }}
        # So we have {{LINK|href|Text Content}}
        # We can use regex to transform this.
        
        text = re.sub(r'{{LINK\|(.*?)\|(.*?)}}', r'<a href="\1" style="color: blue; text-decoration: underline;">\2</a>', text)
        
        # Clean up any leftover newlines that might be hardbreaks
        text = text.replace('\n', '<br>')
        
        return text

    def generate_full_html(self, text, margin_type='normal'):
        """
        Generate a standalone HTML document
        """
        body_content = self.generate_html(text, doc_type='word', margin_type=margin_type)
        # Remove the outer div wrapper from generate_html if it exists (it does for word-preview)
        # Actually generate_html returns a string with class="word-preview..."
        # We can wrap that in a nice centered layout
        
        html_template = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Generated Document</title>
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@300;400;500;600;700&display=swap');
        
        body {{
            font-family: 'Plus Jakarta Sans', sans-serif;
            line-height: 1.6;
            color: #333;
            background-color: #f8fafc;
            margin: 0;
            padding: 40px 20px;
        }}
        
        .container {{
            max-width: 210mm;
            margin: 0 auto;
            background: white;
            padding: 20mm; /* A4 margins roughly */
            box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1), 0 2px 4px -1px rgba(0, 0, 0, 0.06);
            border-radius: 8px;
            min-height: 297mm;
        }}
        
        /* Reset styles for the injected content to match standalone look */
        .word-preview {{
            width: auto !important; 
            min-height: auto !important;
            box-shadow: none !important;
            padding: 0 !important;
            margin: 0 !important;
        }}
        
        @media print {{
            body {{
                background: white;
                padding: 0;
            }}
            .container {{
                box-shadow: none;
                margin: 0;
                width: 100%;
                max-width: 100%;
            }}
        }}
    </style>
</head>
<body>
    <div class="container">
        {body_content}
    </div>
</body>
</html>"""
        return html_template

def generate_word_doc(text, margin='normal'):
    """Wrapper function to generate Word document"""
    beautifier = TextBeautifier()
    doc = beautifier.generate_word(text, margin_type=margin)
    return doc


def generate_powerpoint_presentation(text, margin='normal'):
    """Wrapper function to generate PowerPoint presentation"""
    beautifier = TextBeautifier()
    prs = beautifier.generate_ppt(text, margin_type=margin)
    return prs