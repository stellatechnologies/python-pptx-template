import os
import sys
import json

# Add parent directory to path so we can import pptxtpl
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))
from pptxtpl import PptxTemplate

TESTS = [
    {
        "name": "bullets",
        "template": "templates/Bullets.pptx",
        "data": "data_bullets.json",
        "output": "out_bullets.pptx",
        "instructions": "In a bulleted text box, put: {% for item in items %}{{ item }}{% endfor %}"
    },
    {
        "name": "table",
        "template": "templates/Table.pptx",
        "data": "data_table.json",
        "output": "out_table.pptx",
        "instructions": (
            "Create a table with a header row and exactly one data row.\n"
            "Data row cells:\n"
            "- Cell 1: {% for row in rows %}{{ row.name }}\n"
            "- Cell 2: {{ row.qty }}\n"
            "- Cell 3: {{ row.price }}{% endfor %}"
        ),
    },
    {
        "name": "slide_loop",
        "template": "templates/SlideLoop.pptx",
        "data": "data_slide_loop.json",
        "output": "out_slide_loop.pptx",
        "instructions": (
            "Add a plain textbox on the slide: {%s for s in slides %}{% endfor %}.\n"
            "- Title shape: {{ s[\"title\"] }}\n"
            "- Image textbox as frame: {{ s[\"image\"] }}\n"
            "- Bullets box: {% for x in s[\"bullets\"] %}{{ x }}{% endfor %}"
        ),
    },
    {
        "name": "conditionals",
        "template": "templates/Conditionals.pptx",
        "data": "data_conditionals.json",
        "output": "out_conditionals.pptx",
        "instructions": (
            "Paragraph example: {% if show_note %}Note: {{ note }}{% endif %}.\n"
            "Multiline example shape: {{ intro }} (contains \\n which becomes new line)."
        ),
    },
    {
        "name": "images_fit",
        "template": "templates/ImagesFit.pptx",
        "data": "data_images_fit.json",
        "output": "out_images_fit.pptx",
        "instructions": (
            "Add a textbox sized as the desired frame, with: {{ s[\"image\"] }}.\n"
            "The image will preserve aspect ratio and be centered within the frame."
        ),
    },
]


def run_test(t):
    # Convert paths to be relative to tests directory
    test_dir = os.path.dirname(__file__)
    template_path = os.path.join(test_dir, t["template"])
    data_path = os.path.join(test_dir, t["data"])
    output_path = os.path.join(test_dir, t["output"])

    tpl = PptxTemplate(template_path)
    with open(data_path) as f:
        ctx = json.load(f)
    tpl.render(ctx)
    tpl.save(output_path)
    print(f"Wrote {t['output']}  -- Template instructions:\n{t['instructions']}\n")


if __name__ == "__main__":
    for test in TESTS:
        run_test(test)