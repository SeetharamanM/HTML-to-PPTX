import sys
import os
import tempfile
import requests
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_PARAGRAPH_ALIGNMENT
from bs4 import BeautifulSoup

def add_textbox(slide, text, left, top, width, height, font_style=None):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    p = tf.add_paragraph()
    p.text = text
    if font_style:
        run = p.runs[0]
        run.font.bold = font_style.get('bold', False)
        run.font.italic = font_style.get('italic', False)
        run.font.underline = font_style.get('underline', False)
        run.font.size = Pt(18)
    return txBox

def add_image(slide, img_src, left, top, width=None, height=None):
    try:
        if img_src.startswith("http"):
            response = requests.get(img_src)
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
            tmp.write(response.content)
            tmp.close()
            img_path = tmp.name
        else:
            img_path = img_src
        slide.shapes.add_picture(img_path, left, top, width, height)
        if img_src.startswith("http"):
            os.unlink(img_path)
    except Exception as e:
        print(f"Could not add image: {img_src}. Error: {e}")

def parse_font_style(tag):
    style = {'bold': False, 'italic': False, 'underline': False}
    if tag.find('b') or tag.name == 'b' or tag.get('style', '').find('font-weight:bold') != -1:
        style['bold'] = True
    if tag.find('i') or tag.name == 'i' or tag.get('style', '').find('font-style:italic') != -1:
        style['italic'] = True
    if tag.find('u') or tag.name == 'u' or tag.get('style', '').find('text-decoration:underline') != -1:
        style['underline'] = True
    return style

def html_to_pptx(html_file, pptx_file):
    prs = Presentation()
    with open(html_file, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f, "html.parser")

    headers = soup.find_all(['h1', 'h2'])
    for header in headers:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = header.get_text()

        # Gather all siblings until the next header
        content = []
        for sib in header.next_siblings:
            if getattr(sib, 'name', None) in ['h1', 'h2']:
                break
            if hasattr(sib, 'name'):
                content.append(sib)

        # Y positions for items
        y_pos = Inches(1.5)
        for c in content:
            if c.name == 'p':
                font_style = parse_font_style(c)
                add_textbox(slide, c.get_text(), Inches(1), y_pos, Inches(7), Inches(0.5), font_style)
                y_pos += Inches(0.6)
            elif c.name in ['ul', 'ol']:
                for li in c.find_all('li'):
                    font_style = parse_font_style(li)
                    bullet = "• " if c.name == 'ul' else "1. "
                    add_textbox(slide, bullet + li.get_text(), Inches(1.2), y_pos, Inches(6.8), Inches(0.4), font_style)
                    y_pos += Inches(0.5)
            elif c.name == 'img' and c.get('src'):
                add_image(slide, c['src'], Inches(1), y_pos, Inches(2), Inches(2))
                y_pos += Inches(2.2)
            elif hasattr(c, 'get_text'): # fallback for text outside tags
                add_textbox(slide, c.get_text(), Inches(1), y_pos, Inches(7), Inches(0.5))
                y_pos += Inches(0.6)

    prs.save(pptx_file)

if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: python html_to_pptx_advanced.py input.html output.pptx")
    else:
        html_to_pptx(sys.argv[1], sys.argv[2])