from pathlib import Path
import re
import sys

import pandas as pd
import pdfplumber


# ============================================================
# PROJECT PATHS
# ============================================================

PROJECT_FOLDER = Path(__file__).resolve().parent.parent
DATA_FOLDER = PROJECT_FOLDER / "data"

OUTPUT_EXCEL = DATA_FOLDER / "bilingual_questions_all.xlsx"
OUTPUT_CSV = DATA_FOLDER / "bilingual_questions_all.csv"
REVIEW_EXCEL = DATA_FOLDER / "bilingual_questions_review.xlsx"


# ============================================================
# EXTRACTION SETTINGS
# ============================================================

# Most question tables run approximately from x=72 to x=523.
TABLE_LEFT_MIN = 55
TABLE_RIGHT_MAX = 540

# A horizontal line must be at least this wide to be treated
# as a potential question-row boundary.
MIN_HORIZONTAL_LINE_WIDTH = 300

# Ignore very small gaps that cannot contain a question.
MIN_ROW_HEIGHT = 18

# Ignore extremely large gaps, which are more likely to contain
# headings, blank areas or page decorations rather than one row.
MAX_ROW_HEIGHT = 220

# Small amount removed from each edge of a crop so that border
# lines do not interfere with text extraction.
CROP_PADDING = 2

# Minimum useful text length on either side.
MIN_TEXT_LENGTH = 3


# ============================================================
# TEXT CLEANING
# ============================================================

def clean_text(text):
    """
    Clean extracted PDF text while preserving punctuation
    and Spanish accented characters.
    """

    if not text:
        return ""

    text = text.replace("\u00ad", "")
    text = text.replace("\xa0", " ")

    # Join words broken over lines with a hyphen.
    text = re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", text)

    # Replace all line breaks and repeated spaces with one space.
    text = re.sub(r"\s+", " ", text)

    # Remove spaces before punctuation.
    text = re.sub(r"\s+([,.?!;:])", r"\1", text)

    # Correct unnecessary spaces after opening punctuation.
    text = re.sub(r"([¿¡(\[]) +", r"\1", text)

    return text.strip()


def text_is_useful(text):
    """
    Decide whether extracted text is substantial enough
    to be considered part of a bilingual question.
    """

    if not text:
        return False

    letters = re.findall(r"[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]", text)

    return (
        len(text) >= MIN_TEXT_LENGTH
        and len(letters) >= 2
    )


# ============================================================
# PDF DETECTION
# ============================================================

def find_pdf_file():
    """
    Automatically find the source PDF inside the data folder.

    If there is more than one PDF, the script displays them and
    stops so that the correct file can be specified safely.
    """

    pdf_files = sorted(DATA_FOLDER.glob("*.pdf"))

    if not pdf_files:
        print()
        print("ERROR: No PDF file was found in:")
        print(DATA_FOLDER)
        print()
        print("Place the bilingual question-bank PDF inside the data folder.")
        sys.exit(1)

    if len(pdf_files) == 1:
        return pdf_files[0]

    print()
    print("More than one PDF was found in the data folder:")
    print()

    for number, pdf_file in enumerate(pdf_files, start=1):
        print(f"{number}. {pdf_file.name}")

    print()
    print("Temporarily move the other PDFs out of the data folder,")
    print("leaving only the bilingual question-bank PDF.")
    sys.exit(1)


# ============================================================
# PDF GEOMETRY
# ============================================================

def get_horizontal_boundaries(page):
    """
    Locate long horizontal PDF lines that can act as question-row
    boundaries.
    """

    candidates = []

    for line in page.lines:
        x0 = float(line.get("x0", 0))
        x1 = float(line.get("x1", 0))
        top = float(line.get("top", 0))
        bottom = float(line.get("bottom", top))

        width = abs(x1 - x0)
        height = abs(bottom - top)

        is_horizontal = width > height
        within_table_area = (
            min(x0, x1) <= TABLE_LEFT_MIN + 30
            and max(x0, x1) >= TABLE_RIGHT_MAX - 30
        )

        if (
            is_horizontal
            and width >= MIN_HORIZONTAL_LINE_WIDTH
            and within_table_area
        ):
            candidates.append((top + bottom) / 2)

    # Rectangles may contain borders that are not represented in
    # page.lines. Include their top and bottom edges as candidates.
    for rectangle in page.rects:
        x0 = float(rectangle.get("x0", 0))
        x1 = float(rectangle.get("x1", 0))
        top = float(rectangle.get("top", 0))
        bottom = float(rectangle.get("bottom", 0))
        width = abs(x1 - x0)

        if (
            width >= 180
            and x0 >= 50
            and x1 <= 550
        ):
            candidates.extend([top, bottom])

    return merge_close_positions(candidates, tolerance=2.5)


def get_vertical_dividers(page):
    """
    Locate vertical lines that may divide English and Spanish.
    """

    candidates = []

    for line in page.lines:
        x0 = float(line.get("x0", 0))
        x1 = float(line.get("x1", x0))
        top = float(line.get("top", 0))
        bottom = float(line.get("bottom", 0))

        width = abs(x1 - x0)
        height = abs(bottom - top)

        is_vertical = height > width
        x_position = (x0 + x1) / 2

        if (
            is_vertical
            and height >= 40
            and 220 <= x_position <= 340
        ):
            candidates.append(
                {
                    "x": x_position,
                    "top": min(top, bottom),
                    "bottom": max(top, bottom),
                    "height": height,
                }
            )

    return candidates


def merge_close_positions(values, tolerance=2.5):
    """
    Merge duplicate or nearly identical coordinates.
    """

    if not values:
        return []

    values = sorted(values)
    groups = [[values[0]]]

    for value in values[1:]:
        if abs(value - groups[-1][-1]) <= tolerance:
            groups[-1].append(value)
        else:
            groups.append([value])

    return [
        sum(group) / len(group)
        for group in groups
    ]


def choose_divider_for_row(vertical_dividers, row_top, row_bottom):
    """
    Choose the centre divider that overlaps the current row.

    The PDF sometimes uses x≈276 and sometimes x≈285.
    """

    row_middle = (row_top + row_bottom) / 2

    overlapping = []

    for divider in vertical_dividers:
        if divider["top"] <= row_middle <= divider["bottom"]:
            overlapping.append(divider)

    if overlapping:
        # Prefer the divider nearest the expected central region.
        best = min(
            overlapping,
            key=lambda divider: abs(divider["x"] - 280),
        )
        return best["x"]

    # Safe fallback based on the diagnostic layout.
    return 280


def determine_table_edges(page):
    """
    Determine the outer left and right edges of the table.
    """

    left_candidates = []
    right_candidates = []

    for line in page.lines:
        x0 = float(line.get("x0", 0))
        x1 = float(line.get("x1", 0))
        top = float(line.get("top", 0))
        bottom = float(line.get("bottom", 0))

        width = abs(x1 - x0)
        height = abs(bottom - top)

        if width > height and width >= MIN_HORIZONTAL_LINE_WIDTH:
            left_candidates.append(min(x0, x1))
            right_candidates.append(max(x0, x1))

    if left_candidates and right_candidates:
        table_left = max(40, min(left_candidates))
        table_right = min(page.width - 40, max(right_candidates))
    else:
        table_left = 72
        table_right = 523

    return table_left, table_right


# ============================================================
# ROW EXTRACTION
# ============================================================

def extract_crop_text(page, x0, top, x1, bottom):
    """
    Extract text from one rectangular portion of the page.
    """

    if x1 <= x0 or bottom <= top:
        return ""

    crop = page.crop(
        (
            max(0, x0),
            max(0, top),
            min(page.width, x1),
            min(page.height, bottom),
        )
    )

    text = crop.extract_text(
        x_tolerance=2,
        y_tolerance=4,
        layout=False,
    )

    return clean_text(text)


def extract_rows_from_boundaries(page, page_number):
    """
    Extract bilingual question pairs using the horizontal PDF
    boundaries and centre column divider.
    """

    boundaries = get_horizontal_boundaries(page)
    dividers = get_vertical_dividers(page)
    table_left, table_right = determine_table_edges(page)

    extracted_rows = []
    rejected_rows = []

    if len(boundaries) < 2:
        return extracted_rows, rejected_rows, boundaries

    for index in range(len(boundaries) - 1):
        row_top = boundaries[index]
        row_bottom = boundaries[index + 1]
        row_height = row_bottom - row_top

        if row_height < MIN_ROW_HEIGHT:
            continue

        if row_height > MAX_ROW_HEIGHT:
            continue

        divider_x = choose_divider_for_row(
            dividers,
            row_top,
            row_bottom,
        )

        English = extract_crop_text(
            page,
            table_left + CROP_PADDING,
            row_top + CROP_PADDING,
            divider_x - CROP_PADDING,
            row_bottom - CROP_PADDING,
        )

        Spanish = extract_crop_text(
            page,
            divider_x + CROP_PADDING,
            row_top + CROP_PADDING,
            table_right - CROP_PADDING,
            row_bottom - CROP_PADDING,
        )

        row_record = {
            "page": page_number,
            "row_on_page": index + 1,
            "row_top": round(row_top, 2),
            "row_bottom": round(row_bottom, 2),
            "row_height": round(row_height, 2),
            "divider_x": round(divider_x, 2),
            "english": English,
            "spanish": Spanish,
        }

        english_ok = text_is_useful(English)
        spanish_ok = text_is_useful(Spanish)

        if english_ok and spanish_ok:
            extracted_rows.append(row_record)

        elif english_ok or spanish_ok:
            row_record["review_reason"] = (
                "Text found in only one language column"
            )
            rejected_rows.append(row_record)

    return extracted_rows, rejected_rows, boundaries


# ============================================================
# FALLBACK EXTRACTION
# ============================================================

def group_words_into_lines(words, y_tolerance=4):
    """
    Group PDF words into visual text lines.
    """

    if not words:
        return []

    words = sorted(
        words,
        key=lambda word: (
            float(word["top"]),
            float(word["x0"]),
        ),
    )

    lines = []

    for word in words:
        word_top = float(word["top"])

        matching_line = None

        for line in reversed(lines[-4:]):
            if abs(line["top"] - word_top) <= y_tolerance:
                matching_line = line
                break

        if matching_line is None:
            matching_line = {
                "top": word_top,
                "bottom": float(word["bottom"]),
                "words": [],
            }
            lines.append(matching_line)

        matching_line["words"].append(word)
        matching_line["bottom"] = max(
            matching_line["bottom"],
            float(word["bottom"]),
        )

    for line in lines:
        line["words"].sort(key=lambda word: float(word["x0"]))

    return lines


def extract_fallback_page(page, page_number):
    """
    Fallback for a page where PDF border lines cannot be found.

    It groups text into visual blocks using vertical gaps, then
    separates English and Spanish at the centre of the page.
    """

    words = page.extract_words(
        x_tolerance=2,
        y_tolerance=3,
        keep_blank_chars=False,
        use_text_flow=False,
    )

    relevant_words = [
        word
        for word in words
        if 55 <= float(word["x0"]) <= 540
    ]

    lines = group_words_into_lines(relevant_words)

    if not lines:
        return [], []

    blocks = []
    current_block = [lines[0]]

    for previous_line, current_line in zip(lines, lines[1:]):
        gap = current_line["top"] - previous_line["bottom"]

        if gap >= 18:
            blocks.append(current_block)
            current_block = [current_line]
        else:
            current_block.append(current_line)

    blocks.append(current_block)

    extracted = []
    rejected = []

    for block_number, block in enumerate(blocks, start=1):
        top = min(line["top"] for line in block) - 2
        bottom = max(line["bottom"] for line in block) + 2

        English = extract_crop_text(
            page,
            72,
            top,
            278,
            bottom,
        )

        Spanish = extract_crop_text(
            page,
            280,
            top,
            523,
            bottom,
        )

        record = {
            "page": page_number,
            "row_on_page": block_number,
            "row_top": round(top, 2),
            "row_bottom": round(bottom, 2),
            "row_height": round(bottom - top, 2),
            "divider_x": 279,
            "english": English,
            "spanish": Spanish,
            "extraction_method": "text-gap fallback",
        }

        if text_is_useful(English) and text_is_useful(Spanish):
            extracted.append(record)
        elif text_is_useful(English) or text_is_useful(Spanish):
            record["review_reason"] = (
                "Fallback extraction found only one language"
            )
            rejected.append(record)

    return extracted, rejected


# ============================================================
# OUTPUT CLEANING
# ============================================================

def remove_obvious_headings(dataframe):
    """
    Flag likely section headings rather than automatically deleting
    them silently.
    """

    if dataframe.empty:
        return dataframe

    dataframe["possible_heading"] = False

    heading_patterns = [
        r"^[A-Za-z ]+:$",
        r"^(control of vehicle|rules of the road|risk perception)",
    ]

    for index, row in dataframe.iterrows():
        english = str(row["english"]).strip()

        for pattern in heading_patterns:
            if re.search(pattern, english, flags=re.IGNORECASE):
                dataframe.at[index, "possible_heading"] = True
                break

    return dataframe


def identify_duplicates(dataframe):
    """
    Mark duplicate bilingual pairs without deleting them.
    """

    if dataframe.empty:
        return dataframe

    dataframe["duplicate_pair"] = dataframe.duplicated(
        subset=["english", "spanish"],
        keep="first",
    )

    return dataframe


def save_excel(dataframe, review_dataframe, page_summary):
    """
    Save the main dataset, review items and page statistics.
    """

    with pd.ExcelWriter(
        OUTPUT_EXCEL,
        engine="openpyxl",
    ) as writer:
        dataframe.to_excel(
            writer,
            sheet_name="Questions",
            index=False,
        )

        page_summary.to_excel(
            writer,
            sheet_name="Page Summary",
            index=False,
        )

        review_dataframe.to_excel(
            writer,
            sheet_name="Needs Review",
            index=False,
        )

        # Make the workbook easier to inspect.
        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for column_cells in worksheet.columns:
                maximum_length = 0

                for cell in column_cells:
                    value = "" if cell.value is None else str(cell.value)
                    maximum_length = max(
                        maximum_length,
                        min(len(value), 80),
                    )

                worksheet.column_dimensions[
                    column_cells[0].column_letter
                ].width = maximum_length + 2

    dataframe.to_csv(
        OUTPUT_CSV,
        index=False,
        encoding="utf-8-sig",
    )

    with pd.ExcelWriter(
        REVIEW_EXCEL,
        engine="openpyxl",
    ) as writer:
        review_dataframe.to_excel(
            writer,
            sheet_name="Review",
            index=False,
        )


# ============================================================
# MAIN PROGRAM
# ============================================================

def main():
    DATA_FOLDER.mkdir(parents=True, exist_ok=True)

    pdf_file = find_pdf_file()

    print("=" * 68)
    print("BILINGUAL DRIVER THEORY QUESTION EXTRACTOR")
    print("=" * 68)
    print()
    print(f"Source PDF: {pdf_file.name}")
    print()

    all_rows = []
    all_rejected = []
    page_statistics = []

    with pdfplumber.open(pdf_file) as pdf:
        total_pages = len(pdf.pages)

        print(f"PDF pages: {total_pages}")
        print()

        for page_number, page in enumerate(pdf.pages, start=1):
            rows, rejected, boundaries = extract_rows_from_boundaries(
                page,
                page_number,
            )

            method = "PDF horizontal lines"

            # Use fallback only when the page contains no usable
            # line-based bilingual rows.
            if not rows and len(boundaries) < 2:
                rows, rejected = extract_fallback_page(
                    page,
                    page_number,
                )
                method = "Text-gap fallback"

            for row in rows:
                row.setdefault("extraction_method", method)

            all_rows.extend(rows)
            all_rejected.extend(rejected)

            page_statistics.append(
                {
                    "page": page_number,
                    "horizontal_boundaries": len(boundaries),
                    "accepted_rows": len(rows),
                    "review_rows": len(rejected),
                    "method": method,
                }
            )

            print(
                f"Page {page_number:>2}/{total_pages}: "
                f"{len(rows):>2} accepted, "
                f"{len(rejected):>2} review, "
                f"{len(boundaries):>2} boundaries"
            )

    questions_df = pd.DataFrame(all_rows)
    review_df = pd.DataFrame(all_rejected)
    page_summary_df = pd.DataFrame(page_statistics)

    if questions_df.empty:
        print()
        print("No bilingual rows were extracted.")
        print("Check that the correct PDF is in the data folder.")
        return

    questions_df.insert(
        0,
        "question_id",
        range(1, len(questions_df) + 1),
    )

    questions_df = remove_obvious_headings(questions_df)
    questions_df = identify_duplicates(questions_df)

    preferred_columns = [
        "question_id",
        "page",
        "row_on_page",
        "english",
        "spanish",
        "possible_heading",
        "duplicate_pair",
        "extraction_method",
        "row_top",
        "row_bottom",
        "row_height",
        "divider_x",
    ]

    questions_df = questions_df[
        [
            column
            for column in preferred_columns
            if column in questions_df.columns
        ]
    ]

    save_excel(
        questions_df,
        review_df,
        page_summary_df,
    )

    duplicate_count = int(
        questions_df["duplicate_pair"].sum()
    )

    heading_count = int(
        questions_df["possible_heading"].sum()
    )

    print()
    print("=" * 68)
    print("EXTRACTION COMPLETE")
    print("=" * 68)
    print()
    print(f"Accepted bilingual rows: {len(questions_df)}")
    print(f"Rows needing review:    {len(review_df)}")
    print(f"Possible duplicates:    {duplicate_count}")
    print(f"Possible headings:      {heading_count}")
    print()
    print("Files created:")
    print(OUTPUT_EXCEL)
    print(OUTPUT_CSV)
    print(REVIEW_EXCEL)
    print()
    print("Open bilingual_questions_all.xlsx first.")
    print("The main questions are in the Questions sheet.")
    print("Anything uncertain is in the Needs Review sheet.")


if __name__ == "__main__":
    main()