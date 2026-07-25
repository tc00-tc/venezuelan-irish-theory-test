from pathlib import Path
import json
import pdfplumber


PROJECT_FOLDER = Path(__file__).resolve().parent.parent
PDF_FILE = PROJECT_FOLDER / "data" / "old_question_bank.pdf"
OUTPUT_FILE = PROJECT_FOLDER / "data" / "pdf_layout_diagnostic.json"

# PDF page numbers to inspect.
# Page 2 is the first question page.
PAGES_TO_INSPECT = [2, 3, 20, 40]


def round_value(value):
    if value is None:
        return None
    return round(float(value), 2)


def main():
    if not PDF_FILE.exists():
        print("PDF not found:")
        print(PDF_FILE)
        return

    results = []

    with pdfplumber.open(PDF_FILE) as pdf:
        print(f"PDF contains {len(pdf.pages)} pages.")
        print()

        for page_number in PAGES_TO_INSPECT:
            if page_number > len(pdf.pages):
                continue

            page = pdf.pages[page_number - 1]

            words = page.extract_words(
                x_tolerance=2,
                y_tolerance=3,
                keep_blank_chars=False,
                use_text_flow=False,
            )

            horizontal_lines = []
            vertical_lines = []

            for line in page.lines:
                x0 = round_value(line.get("x0"))
                x1 = round_value(line.get("x1"))
                top = round_value(line.get("top"))
                bottom = round_value(line.get("bottom"))

                width = abs((x1 or 0) - (x0 or 0))
                height = abs((bottom or 0) - (top or 0))

                record = {
                    "x0": x0,
                    "x1": x1,
                    "top": top,
                    "bottom": bottom,
                    "width": round(width, 2),
                    "height": round(height, 2),
                }

                if width > height:
                    horizontal_lines.append(record)
                else:
                    vertical_lines.append(record)

            rectangles = []

            for rectangle in page.rects:
                rectangles.append(
                    {
                        "x0": round_value(rectangle.get("x0")),
                        "x1": round_value(rectangle.get("x1")),
                        "top": round_value(rectangle.get("top")),
                        "bottom": round_value(rectangle.get("bottom")),
                        "width": round_value(rectangle.get("width")),
                        "height": round_value(rectangle.get("height")),
                    }
                )

            word_records = []

            for word in words:
                word_records.append(
                    {
                        "text": word["text"],
                        "x0": round_value(word["x0"]),
                        "x1": round_value(word["x1"]),
                        "top": round_value(word["top"]),
                        "bottom": round_value(word["bottom"]),
                    }
                )

            page_result = {
                "page_number": page_number,
                "page_width": round_value(page.width),
                "page_height": round_value(page.height),
                "word_count": len(words),
                "line_count": len(page.lines),
                "rectangle_count": len(page.rects),
                "horizontal_line_count": len(horizontal_lines),
                "vertical_line_count": len(vertical_lines),
                "horizontal_lines": horizontal_lines,
                "vertical_lines": vertical_lines,
                "rectangles": rectangles,
                "words": word_records,
            }

            results.append(page_result)

            print(f"Page {page_number}")
            print(f"  Width: {page.width:.2f}")
            print(f"  Height: {page.height:.2f}")
            print(f"  Words: {len(words)}")
            print(f"  PDF lines: {len(page.lines)}")
            print(f"  Horizontal lines: {len(horizontal_lines)}")
            print(f"  Vertical lines: {len(vertical_lines)}")
            print(f"  Rectangles: {len(page.rects)}")
            print()

    with open(
        OUTPUT_FILE,
        "w",
        encoding="utf-8",
    ) as output:
        json.dump(
            results,
            output,
            ensure_ascii=False,
            indent=2,
        )

    print("Diagnostic complete.")
    print("File created at:")
    print(OUTPUT_FILE)


if __name__ == "__main__":
    main()