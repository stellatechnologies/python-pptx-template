from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN


def add_title_slide(prs, title_text):
    layout = prs.slide_layouts[5]  # Title Only
    slide = prs.slides.add_slide(layout)
    tx = slide.shapes.title
    if tx:
        tx.text = title_text
    else:
        t = slide.shapes.add_textbox(Inches(1), Inches(0.7), Inches(8), Inches(1))
        t.text_frame.text = title_text
    return slide


def make_bullets(path):
    prs = Presentation()
    slide = add_title_slide(prs, "Bullets Demo")
    tb = slide.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(4))
    tf = tb.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.level = 0
    p.text = "{% for item in items %}{{ item }}{% endfor %}"
    prs.save(path)


def make_table(path):
    prs = Presentation()
    slide = add_title_slide(prs, "Table Demo")
    rows, cols = 2, 3  # header + one data row
    left, top, width, height = Inches(1), Inches(1.8), Inches(8), Inches(2)
    table = slide.shapes.add_table(rows, cols, left, top, width, height).table
    # headers
    table.cell(0, 0).text = "Name"
    table.cell(0, 1).text = "Qty"
    table.cell(0, 2).text = "Price"
    # data row templating
    table.cell(1, 0).text = "{% for row in rows %}{{ row.name }}"
    table.cell(1, 1).text = "{{ row.qty }}"
    table.cell(1, 2).text = "{{ row.price }}{% endfor %}"
    prs.save(path)


def make_slide_loop(path):
    prs = Presentation()
    slide = add_title_slide(prs, "Slide Loop Demo")
    # slide-level loop marker
    tb_loop = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(4), Inches(0.5))
    tb_loop.text_frame.text = "{%s for s in slides %}{% endfor %}"
    # title driven by s
    tb_title = slide.shapes.add_textbox(Inches(1), Inches(1.0), Inches(8), Inches(1))
    tb_title.text_frame.text = "{{ s[\"title\"] }}"
    # bullets
    tb_bul = slide.shapes.add_textbox(Inches(1), Inches(2.0), Inches(4), Inches(3))
    tb_bul.text_frame.text = "{% for x in s[\"bullets\"] %}{{ x }}{% endfor %}"
    # image frame
    tb_img = slide.shapes.add_textbox(Inches(6), Inches(2.0), Inches(3), Inches(3))
    tb_img.text_frame.text = "{{ s[\"image\"] }}"
    prs.save(path)


def make_conditionals(path):
    prs = Presentation()
    slide = add_title_slide(prs, "Conditionals Demo")
    tb = slide.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(1))
    tb.text_frame.text = "{% if show_note %}Note: {{ note }}{% endif %}"
    tb2 = slide.shapes.add_textbox(Inches(1), Inches(2.8), Inches(8), Inches(2))
    tb2.text_frame.text = "{{ intro }}"
    prs.save(path)


def make_images_fit(path):
    prs = Presentation()
    slide = add_title_slide(prs, "Images Fit Demo")
    tb = slide.shapes.add_textbox(Inches(3), Inches(2), Inches(4), Inches(3))
    tb.text_frame.text = "{{ s[\"image\"] }}"
    # slide loop marker for two items in tests/data_images_fit.json
    tb_loop = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(4), Inches(0.5))
    tb_loop.text_frame.text = "{%s for s in slides %}{% endfor %}"
    prs.save(path)


def main():
    os.makedirs("tests/templates", exist_ok=True)
    make_bullets("tests/templates/Bullets.pptx")
    make_table("tests/templates/Table.pptx")
    make_slide_loop("tests/templates/SlideLoop.pptx")
    make_conditionals("tests/templates/Conditionals.pptx")
    make_images_fit("tests/templates/ImagesFit.pptx")
    print("Built starter templates in tests/templates/")


if __name__ == "__main__":
    import os
    main()


