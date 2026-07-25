from pathlib import Path
import re
import sys

import pandas as pd
import pdfplumber
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


PROJECT_FOLDER = Path(__file__).resolve().parent.parent
PDF_FILE = PROJECT_FOLDER / "data" / "old_question_bank.pdf"
OUTPUT_FILE = PROJECT_FOLDER / "data" / "old_questions.xlsx"


CATEGORY_HEADINGS = {
    "control of vehicle": "Control of Vehicle",
    "technical matters": "Technical Matters",
    "managing risk": "Managing Risk",
    "legal matters/rules of the road": "Legal Matters/Rules of the Road",
    "safe and responsible driving": "Safe and Responsible Driving",
}


def clean_text(value) -> str:
    if value is None:
        return ""

    text = str(value)
    text = text.replace("\n", " ")
    text = text.replace("\r", " ")
    text = text.replace("\u00a0", " ")
    text = re.sub(r"\s+", " ", text)

    return text.strip()


def remove_question_number(text: str) -> str:
    """
    Remove numbering such as:
    1.
    75.What
    100) What
    """

    return re.sub(
        r"^\s*(?:question\s*)?\d+\s*[\.\)\-:]?\s*",
        "",
        clean_text(text),
        flags=re.IGNORECASE,
    ).strip()


def contains_category(text: str) -> str | None:
    normalised = clean_text(text).lower()

    for heading, category in CATEGORY_HEADINGS.items():
        if heading in normalised:
            return category

    return None


def is_junk(text: str) -> bool:
    cleaned = clean_text(text)
    lowered = cleaned.lower()

    if not cleaned:
        return True

    if re.fullmatch(r"\d{1,3}", cleaned):
        return True

    junk_values = {
        "jimenez",
        "theory test",
        "driver theory test",
        "english",
        "spanish",
        "inglés",
        "español",
    }

    return lowered in junk_values


def group_words_into_lines(
    words: list[dict],
    y_tolerance: float = 3.0,
) -> list[dict]:
    """
    Reconstruct visual lines from individual PDF words.
    """

    if not words:
        return []

    words = sorted(
        words,
        key=lambda word: (
            round(float(word["top"]), 1),
            float(word["x0"]),
        ),
    )

    rows: list[list[dict]] = []

    for word in words:
        word_top = float(word["top"])
        matched_row = None

        for row in rows:
            average_top = sum(
                float(existing["top"])
                for existing in row
            ) / len(row)

            if abs(word_top - average_top) <= y_tolerance:
                matched_row = row
                break

        if matched_row is None:
            rows.append([word])
        else:
            matched_row.append(word)

    lines = []

    for row in rows:
        row = sorted(
            row,
            key=lambda item: float(item["x0"]),
        )

        text = clean_text(
            " ".join(item["text"] for item in row)
        )

        if text:
            lines.append(
                {
                    "text": text,
                    "top": min(
                        float(item["top"])
                        for item in row
                    ),
                    "bottom": max(
                        float(item["bottom"])
                        for item in row
                    ),
                }
            )

    return sorted(
        lines,
        key=lambda line: line["top"],
    )


def starts_with_question_number(text: str) -> bool:
    """
    Detect lines such as:
    1. What...
    75.What...
    120) When...
    """

    return bool(
        re.match(
            r"^\s*\d{1,4}\s*[\.\)\-:]?\s*[A-Za-z]",
            clean_text(text),
        )
    )


def get_question_number(text: str) -> int | None:
    match = re.match(
        r"^\s*(\d{1,4})\s*[\.\)\-:]?",
        clean_text(text),
    )

    if not match:
        return None

    return int(match.group(1))


def extract_text_from_box(
    page,
    box: tuple[float, float, float, float],
) -> str:
    """
    Extract and clean text from one rectangular page region.
    """

    cropped = page.crop(box)

    text = cropped.extract_text(
        x_tolerance=2,
        y_tolerance=3,
        layout=False,
    )

    return clean_text(text)


def find_question_starts(page) -> list[dict]:
    """
    Find every numbered question start in the English half.
    """

    width = float(page.width)
    height = float(page.height)

    # English occupies approximately the left half.
    left_box = (
        0,
        0,
        width * 0.50,
        height,
    )

    left_page = page.crop(left_box)

    words = left_page.extract_words(
        x_tolerance=2,
        y_tolerance=3,
        keep_blank_chars=False,
        use_text_flow=False,
    )

    lines = group_words_into_lines(words)

    starts = []

    for line in lines:
        if starts_with_question_number(line["text"]):
            starts.append(
                {
                    "number": get_question_number(
                        line["text"]
                    ),
                    "top": line["top"],
                    "text": line["text"],
                }
            )

    return starts


def clean_extracted_question(
    text: str,
    language: str,
) -> str:
    text = clean_text(text)

    if language == "en":
        text = remove_question_number(text)

    # Remove common trailing page-number artefacts.
    text = re.sub(
        r"\s+\d{1,3}\s*$",
        "",
        text,
    )

    return text.strip()


def valid_question_pair(
    english: str,
    spanish: str,
) -> bool:
    if len(english) < 8:
        return False

    if len(spanish) < 8:
        return False

    if is_junk(english) or is_junk(spanish):
        return False

    return True


def extract_questions() -> tuple[list[dict], list[dict]]:
    if not PDF_FILE.exists():
        raise FileNotFoundError(
            f"\nPDF not found:\n{PDF_FILE}"
        )

    records = []
    diagnostics = []

    current_category = "Uncategorised"

    with pdfplumber.open(PDF_FILE) as pdf:
        total_pages = len(pdf.pages)

        print(
            f"PDF opened successfully: "
            f"{total_pages} pages"
        )
        print(
            "Using numbered English questions "
            "to define bilingual row boundaries."
        )
        print()

        # Page 1 is the contents/title page.
        for page_number, page in enumerate(
            pdf.pages[1:],
            start=2,
        ):
            print(
                f"Reading page {page_number} "
                f"of {total_pages}..."
            )

            page_width = float(page.width)
            page_height = float(page.height)

            full_page_text = clean_text(
                page.extract_text() or ""
            )

            detected_category = contains_category(
                full_page_text
            )

            if detected_category:
                current_category = detected_category

            starts = find_question_starts(page)

            diagnostics.append(
                {
                    "page": page_number,
                    "question_starts_found": len(starts),
                    "category": current_category,
                }
            )

            if not starts:
                continue

            for index, start in enumerate(starts):
                top = max(
                    0,
                    float(start["top"]) - 1,
                )

                if index + 1 < len(starts):
                    bottom = (
                        float(starts[index + 1]["top"])
                        - 1
                    )
                else:
                    bottom = page_height

                if bottom <= top:
                    continue

                # Small centre gap avoids text leaking
                # from one language into the other.
                centre = page_width / 2
                centre_gap = 3

                english_box = (
                    0,
                    top,
                    centre - centre_gap,
                    bottom,
                )

                spanish_box = (
                    centre + centre_gap,
                    top,
                    page_width,
                    bottom,
                )

                english = extract_text_from_box(
                    page,
                    english_box,
                )

                spanish = extract_text_from_box(
                    page,
                    spanish_box,
                )

                english = clean_extracted_question(
                    english,
                    language="en",
                )

                spanish = clean_extracted_question(
                    spanish,
                    language="es",
                )

                if not valid_question_pair(
                    english,
                    spanish,
                ):
                    diagnostics.append(
                        {
                            "page": page_number,
                            "question_starts_found":
                                f"Rejected Q{start['number']}",
                            "category": current_category,
                        }
                    )
                    continue

                records.append(
                    {
                        "old_id": len(records) + 1,
                        "original_number":
                            start["number"],
                        "category":
                            current_category,
                        "question_en":
                            english,
                        "question_es":
                            spanish,
                        "source_page":
                            page_number,
                        "image_file":
                            "",
                        "review_status":
                            "Needs review",
                    }
                )

    return records, diagnostics


def format_workbook() -> None:
    workbook = load_workbook(OUTPUT_FILE)

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="D9EAF7",
    )

    questions = workbook["Questions"]

    for cell in questions[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
        )

    widths = {
        "A": 10,
        "B": 16,
        "C": 35,
        "D": 75,
        "E": 75,
        "F": 14,
        "G": 20,
        "H": 20,
    }

    for column, width in widths.items():
        questions.column_dimensions[column].width = width

    for row in questions.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True,
            )

    questions.freeze_panes = "A2"
    questions.auto_filter.ref = questions.dimensions

    for sheet_name in [
        "Summary",
        "Diagnostics",
    ]:
        sheet = workbook[sheet_name]

        for cell in sheet[1]:
            cell.font = Font(bold=True)
            cell.fill = header_fill

        for row in sheet.iter_rows():
            for cell in row:
                cell.alignment = Alignment(
                    vertical="top",
                    wrap_text=True,
                )

        sheet.column_dimensions["A"].width = 22
        sheet.column_dimensions["B"].width = 28
        sheet.column_dimensions["C"].width = 40

    workbook.save(OUTPUT_FILE)


def save_excel(
    records: list[dict],
    diagnostics: list[dict],
) -> None:
    if not records:
        raise RuntimeError(
            "No numbered bilingual question rows "
            "were extracted."
        )

    dataframe = pd.DataFrame(records)
    diagnostics_df = pd.DataFrame(diagnostics)

    summary = pd.DataFrame(
        [
            {
                "measurement":
                    "Bilingual rows extracted",
                "value":
                    len(dataframe),
            },
            {
                "measurement":
                    "Pages containing numbered starts",
                "value":
                    int(
                        (
                            diagnostics_df[
                                "question_starts_found"
                            ].apply(
                                lambda value:
                                    isinstance(value, int)
                                    and value > 0
                            )
                        ).sum()
                    ),
            },
            {
                "measurement":
                    "Images extracted",
                "value":
                    0,
            },
        ]
    )

    OUTPUT_FILE.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    with pd.ExcelWriter(
        OUTPUT_FILE,
        engine="openpyxl",
    ) as writer:
        dataframe.to_excel(
            writer,
            sheet_name="Questions",
            index=False,
        )

        summary.to_excel(
            writer,
            sheet_name="Summary",
            index=False,
        )

        diagnostics_df.to_excel(
            writer,
            sheet_name="Diagnostics",
            index=False,
        )

    format_workbook()


def main() -> None:
    try:
        records, diagnostics = extract_questions()

        save_excel(
            records,
            diagnostics,
        )

        print()
        print("Extraction complete.")
        print(
            f"Bilingual rows extracted: "
            f"{len(records)}"
        )
        print()
        print("Excel file created at:")
        print(OUTPUT_FILE)
        print()
        print(
            "Images were ignored for this version."
        )

    except FileNotFoundError as error:
        print(error)
        sys.exit(1)

    except PermissionError:
        print(
            "\nPermission error.\n"
            "Close old_questions.xlsx and the PDF, "
            "then run the script again."
        )
        sys.exit(1)

    except Exception as error:
        print()
        print("The extraction stopped because of an error:")
        print(type(error).__name__)
        print(error)
        sys.exit(1)


if __name__ == "__main__":
    main()