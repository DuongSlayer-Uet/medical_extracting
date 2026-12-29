

import json
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

INPUT_FILE = "powerpoint.pptx"
OUTPUT_FILE = "pptx_extract.json"


def extract_shapes(shapes):
    elements = []

    for shape in shapes:

        # Extract grouped shapes
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            elements.extend(extract_shapes(shape.shapes))
            continue

        # Extract text
        if shape.has_text_frame:
            text = shape.text.strip()

            if text:
                elements.append({
                    "type": "text",
                    "content": text
                })

        # Extract tables
        if shape.has_table:
            rows = []

            for row in shape.table.rows:
                cells = []

                for cell in row.cells:
                    cells.append(cell.text.strip())

                rows.append(cells)

            elements.append({
                "type": "table",
                "content": rows
            })

    return elements


def extract_pptx(input_file):
    prs = Presentation(input_file)

    data = {
        "source": input_file,
        "total_slides": len(prs.slides),
        "slides": []
    }

    for index, slide in enumerate(prs.slides, start=1):

        slide_data = {
            "slide_number": index,
            "elements": extract_shapes(slide.shapes)
        }

        data["slides"].append(slide_data)

    return data


def main():
    data = extract_pptx(INPUT_FILE)

    with open(OUTPUT_FILE, "w", encoding="utf-8") as file:
        json.dump(
            data,
            file,
            ensure_ascii=False,
            indent=2
        )

    print(f"Extracted {data['total_slides']} slides")
    print(f"Output: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()

