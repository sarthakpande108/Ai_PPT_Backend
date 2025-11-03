import os
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor

def create_ppt_from_txt(folder_path, output_filename):
    prs = Presentation()

    text_files = sorted(
        [f for f in os.listdir(folder_path) if f.endswith(".txt")],
        key=lambda x: int(''.join(filter(str.isdigit, x)) or 0)
    )

    if not text_files:
        raise ValueError("No text files found in folder.")

    for file_name in text_files:
        slide_path = os.path.join(folder_path, file_name)
        with open(slide_path, "r", encoding="utf-8") as f:
            content = f.read().strip()

        slide_layout = prs.slide_layouts[1]
        slide = prs.slides.add_slide(slide_layout)

        lines = content.splitlines()
        title_text = lines[0] if lines else file_name
        body_text = "\n".join(lines[1:]) if len(lines) > 1 else ""

        slide.shapes.title.text = title_text
        content_box = slide.placeholders[1]
        content_box.text = body_text

        for paragraph in content_box.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(18)
                run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

    prs.save(output_filename)
    return output_filename
