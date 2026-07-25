from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Any

import pandas as pd
import requests
from rapidfuzz import fuzz, process


# ============================================================
# FILE LOCATIONS
# ============================================================

PROJECT_FOLDER = Path(__file__).resolve().parent.parent
DATA_FOLDER = PROJECT_FOLDER / "data"

INPUT_FILE = DATA_FOLDER / "Irish Theory Test - Spanish.xlsx"
DOWNLOADED_DATASET = DATA_FOLDER / "github_theory_questions.json"

OUTPUT_FILE = DATA_FOLDER / "Irish Theory Test - Matched Answers.xlsx"
OUTPUT_CSV = DATA_FOLDER / "Irish Theory Test - Matched Answers.csv"


# ============================================================
# GITHUB DATASET
# ============================================================

DATASET_URL = (
    "https://raw.githubusercontent.com/"
    "adamisntdead/theory-test-questions/"
    "master/data.json"
)


# ============================================================
# MATCH SETTINGS
# ============================================================

# Matches at or above this score will be accepted automatically.
AUTO_ACCEPT_SCORE = 88

# Matches below this score are considered weak.
LOW_CONFIDENCE_SCORE = 72

# Number of alternative possible matches saved for review.
TOP_ALTERNATIVES = 3


# ============================================================
# TEXT CLEANING
# ============================================================

def clean_text(value: Any) -> str:
    if value is None or pd.isna(value):
        return ""

    text = str(value)

    text = text.replace("\u00ad", "")
    text = text.replace("\xa0", " ")
    text = text.replace("’", "'")
    text = text.replace("“", '"')
    text = text.replace("”", '"')

    text = re.sub(r"\s+", " ", text)

    return text.strip()


def normalise_text(value: Any) -> str:
    text = clean_text(value).lower()

    replacements = {
        "&": " and ",
        "motorway": "motorway",
        "kilometres": "kilometers",
        "kilometre": "kilometer",
        "metres": "meters",
        "metre": "meter",
        "licence": "license",
        "tyres": "tires",
        "tyre": "tire",
        "centre": "center",
        "travelling": "traveling",
        "signalling": "signaling",
    }

    for old, new in replacements.items():
        text = text.replace(old, new)

    text = re.sub(r"[^a-z0-9\s]", " ", text)
    text = re.sub(r"\s+", " ", text)

    return text.strip()


# ============================================================
# LOAD BILINGUAL QUESTIONS
# ============================================================

def load_bilingual_questions() -> pd.DataFrame:
    if not INPUT_FILE.exists():
        raise FileNotFoundError(
            f"The bilingual question file was not found:\n{INPUT_FILE}"
        )

    # The uploaded workbook has no heading row, so header=None is important.
    dataframe = pd.read_excel(
        INPUT_FILE,
        sheet_name=0,
        header=None,
    )

    if dataframe.shape[1] < 2:
        raise ValueError(
            "The spreadsheet must have English in column A "
            "and Spanish in column B."
        )

    dataframe = dataframe.iloc[:, :2].copy()
    dataframe.columns = ["english", "spanish"]

    dataframe["english"] = dataframe["english"].apply(clean_text)
    dataframe["spanish"] = dataframe["spanish"].apply(clean_text)

    dataframe = dataframe[
        dataframe["english"].ne("")
    ].copy()

    dataframe = dataframe.reset_index(drop=True)

    dataframe.insert(
        0,
        "question_id",
        range(1, len(dataframe) + 1),
    )

    dataframe["normalised_english"] = (
        dataframe["english"].apply(normalise_text)
    )

    return dataframe


# ============================================================
# DOWNLOAD AND LOAD GITHUB DATASET
# ============================================================

def download_dataset() -> None:
    print("Downloading GitHub answer dataset...")

    response = requests.get(
        DATASET_URL,
        timeout=60,
        headers={
            "User-Agent": "Irish-Theory-Test-Study-App/1.0"
        },
    )

    response.raise_for_status()

    # Confirm that the response is valid JSON before saving it.
    dataset = response.json()

    if not isinstance(dataset, list):
        raise ValueError(
            "The downloaded dataset was not in the expected list format."
        )

    DOWNLOADED_DATASET.write_text(
        json.dumps(
            dataset,
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )

    print(f"Dataset downloaded: {len(dataset)} entries")


def load_answer_dataset() -> pd.DataFrame:
    download_dataset()

    with DOWNLOADED_DATASET.open(
        "r",
        encoding="utf-8",
    ) as file:
        raw_data = json.load(file)

    records = []

    for entry in raw_data:
        question = clean_text(entry.get("question"))
        options = entry.get("questions", [])

        if not isinstance(options, list):
            options = []

        options = [
            clean_text(option)
            for option in options
            if clean_text(option)
        ]

        while len(options) < 4:
            options.append("")

        records.append(
            {
                "source_id": entry.get("id", ""),
                "source_question": question,
                "normalised_source_question": normalise_text(question),
                "category": clean_text(entry.get("heading")),
                "option_a": options[0],
                "option_b": options[1],
                "option_c": options[2],
                "option_d": options[3],
                "correct_answer": clean_text(entry.get("answer")),
                "explanation": clean_text(entry.get("explanation")),
                "image_url": clean_text(entry.get("image")),
            }
        )

    dataframe = pd.DataFrame(records)

    dataframe = dataframe[
        dataframe["normalised_source_question"].ne("")
    ].copy()

    dataframe = dataframe.reset_index(drop=True)

    return dataframe


# ============================================================
# MATCHING
# ============================================================

def calculate_match_score(
    bilingual_question: str,
    source_question: str,
) -> float:
    ratio = fuzz.ratio(
        bilingual_question,
        source_question,
    )

    token_sort = fuzz.token_sort_ratio(
        bilingual_question,
        source_question,
    )

    token_set = fuzz.token_set_ratio(
        bilingual_question,
        source_question,
    )

    partial = fuzz.partial_ratio(
        bilingual_question,
        source_question,
    )

    score = (
        ratio * 0.35
        + token_sort * 0.20
        + token_set * 0.30
        + partial * 0.15
    )

    shorter = min(
        len(bilingual_question),
        len(source_question),
    )

    if shorter >= 35:
        if (
            bilingual_question in source_question
            or source_question in bilingual_question
        ):
            score += 7

    return round(min(score, 100), 2)
    """
    Combine several fuzzy matching techniques.

    This handles small wording differences better than relying
    on a single similarity method.
    """

    ratio = fuzz.ratio(
        bilingual_question,
        source_question,
    )

    token_sort = fuzz.token_sort_ratio(
        bilingual_question,
        source_question,
    )

    token_set = fuzz.token_set_ratio(
        bilingual_question,
        source_question,
    )

    partial = fuzz.partial_ratio(
        bilingual_question,
        source_question,
    )

    score = (
        ratio * 0.35
        + token_sort * 0.20
        + token_set * 0.30
        + partial * 0.15
    )

    return round(score, 2)


def confidence_label(score: float) -> str:
    if score >= AUTO_ACCEPT_SCORE:
        return "High"

    if score >= LOW_CONFIDENCE_SCORE:
        return "Medium"

    return "Low"


def match_questions(
    bilingual: pd.DataFrame,
    answers: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame]:

    source_choices = (
        answers["normalised_source_question"]
        .fillna("")
        .tolist()
    )

    matched_rows = []
    alternative_rows = []

    for index, bilingual_row in bilingual.iterrows():
        question = bilingual_row["normalised_english"]

        # RapidFuzz first creates a shortlist of likely candidates.
        shortlist = process.extract(
            question,
            source_choices,
            scorer=fuzz.WRatio,
            limit=15,
        )

        scored_candidates = []

        for _, _, source_index in shortlist:
            source_row = answers.iloc[source_index]

            score = calculate_match_score(
                question,
                source_row["normalised_source_question"],
            )

            scored_candidates.append(
                (
                    score,
                    source_index,
                )
            )

        scored_candidates.sort(
            key=lambda item: item[0],
            reverse=True,
        )

        best_score, best_source_index = scored_candidates[0]
        best_source = answers.iloc[best_source_index]

        confidence = confidence_label(best_score)

        matched_rows.append(
            {
                "question_id": bilingual_row["question_id"],
                "english": bilingual_row["english"],
                "spanish": bilingual_row["spanish"],
                "matched_source_question": (
                    best_source["source_question"]
                ),
                "match_score": best_score,
                "match_confidence": confidence,
                "accepted_automatically": (
                    "Yes"
                    if best_score >= AUTO_ACCEPT_SCORE
                    else "No"
                ),
                "category": best_source["category"],
                "option_a": best_source["option_a"],
                "option_b": best_source["option_b"],
                "option_c": best_source["option_c"],
                "option_d": best_source["option_d"],
                "correct_answer": best_source["correct_answer"],
                "explanation": best_source["explanation"],
                "image_url": best_source["image_url"],
                "source_id": best_source["source_id"],
                "manually_verified": "",
                "review_notes": "",
            }
        )

        for rank, (
            alternative_score,
            alternative_index,
        ) in enumerate(
            scored_candidates[:TOP_ALTERNATIVES],
            start=1,
        ):
            alternative = answers.iloc[alternative_index]

            alternative_rows.append(
                {
                    "question_id": bilingual_row["question_id"],
                    "english": bilingual_row["english"],
                    "alternative_rank": rank,
                    "match_score": alternative_score,
                    "source_question": (
                        alternative["source_question"]
                    ),
                    "correct_answer": (
                        alternative["correct_answer"]
                    ),
                    "category": alternative["category"],
                    "source_id": alternative["source_id"],
                }
            )

        print(
            f"Matched {index + 1} of {len(bilingual)} questions",
            end="\r",
        )

    print()

    return (
        pd.DataFrame(matched_rows),
        pd.DataFrame(alternative_rows),
    )


# ============================================================
# SAVE RESULTS
# ============================================================

def save_results(
    matches: pd.DataFrame,
    alternatives: pd.DataFrame,
) -> None:

    needs_review = matches[
        matches["match_confidence"].ne("High")
    ].copy()

    summary = pd.DataFrame(
        {
            "Metric": [
                "Total bilingual questions",
                "High-confidence matches",
                "Medium-confidence matches",
                "Low-confidence matches",
                "Automatically accepted",
                "Needs review",
            ],
            "Value": [
                len(matches),
                int(
                    (
                        matches["match_confidence"] == "High"
                    ).sum()
                ),
                int(
                    (
                        matches["match_confidence"] == "Medium"
                    ).sum()
                ),
                int(
                    (
                        matches["match_confidence"] == "Low"
                    ).sum()
                ),
                int(
                    (
                        matches["accepted_automatically"] == "Yes"
                    ).sum()
                ),
                len(needs_review),
            ],
        }
    )

    with pd.ExcelWriter(
        OUTPUT_FILE,
        engine="openpyxl",
    ) as writer:

        matches.to_excel(
            writer,
            sheet_name="Matched Questions",
            index=False,
        )

        needs_review.to_excel(
            writer,
            sheet_name="Needs Review",
            index=False,
        )

        alternatives.to_excel(
            writer,
            sheet_name="Alternatives",
            index=False,
        )

        summary.to_excel(
            writer,
            sheet_name="Summary",
            index=False,
        )

        for sheet_name, dataframe in {
            "Matched Questions": matches,
            "Needs Review": needs_review,
            "Alternatives": alternatives,
            "Summary": summary,
        }.items():
            worksheet = writer.sheets[sheet_name]
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for column_cells in worksheet.columns:
                letter = column_cells[0].column_letter

                max_length = max(
                    len(str(cell.value or ""))
                    for cell in column_cells[:100]
                )

                worksheet.column_dimensions[letter].width = min(
                    max(max_length + 2, 12),
                    55,
                )

    matches.to_csv(
        OUTPUT_CSV,
        index=False,
        encoding="utf-8-sig",
    )


# ============================================================
# MAIN
# ============================================================

def main() -> None:
    print("=" * 70)
    print("IRISH THEORY TEST ANSWER MATCHER")
    print("=" * 70)

    try:
        bilingual = load_bilingual_questions()

        print(
            f"\nBilingual questions loaded: {len(bilingual)}"
        )

        answers = load_answer_dataset()

        print(
            f"Source answer questions loaded: {len(answers)}"
        )

        matches, alternatives = match_questions(
            bilingual,
            answers,
        )

        save_results(
            matches,
            alternatives,
        )

        high_count = int(
            (
                matches["match_confidence"] == "High"
            ).sum()
        )

        medium_count = int(
            (
                matches["match_confidence"] == "Medium"
            ).sum()
        )

        low_count = int(
            (
                matches["match_confidence"] == "Low"
            ).sum()
        )

        print("\n" + "=" * 70)
        print("MATCHING COMPLETE")
        print("=" * 70)

        print(f"\nTotal questions:    {len(matches)}")
        print(f"High confidence:    {high_count}")
        print(f"Medium confidence:  {medium_count}")
        print(f"Low confidence:     {low_count}")

        print("\nFiles created:")

        print(OUTPUT_FILE)
        print(OUTPUT_CSV)
        print(DOWNLOADED_DATASET)

        print(
            "\nOpen the Summary sheet first, followed by "
            "Needs Review."
        )

    except Exception as error:
        print("\nERROR:")
        print(error)
        sys.exit(1)


if __name__ == "__main__":
    main()