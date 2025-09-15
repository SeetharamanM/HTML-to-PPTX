import sys
from pptx import Presentation
from bs4 import BeautifulSoup

def html_to_pptx(html_file, pptx_file):
    prs = Presentation()
    with open(html_file, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f, "html.parser")

    # Each <h1> or <h2> becomes a slide title, other text becomes slide content
    for header in soup.find_all(["h1", "h2"]):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = header.get_text()
        # Get siblings until next header
        content = []
        for sib in header.next_siblings:
            if sib.name in ["h1", "h2"]:
                break
            if hasattr(sib, "get_text"):
                content.append(sib.get_text())
        slide.placeholders[1].text = "\n".join(content).strip()

    prs.save(pptx_file)

if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: python html_to_pptx.py input.html output.pptx")
    else:
        html_to_pptx(sys.argv[1], sys.argv[2])