from pathlib import Path

import pandas as pd
from rapidfuzz import fuzz, process


PROJECT_FOLDER = Path(__file__).resolve().parent.parent
DATA_FOLDER = PROJECT_FOLDER / "data"

CLEAN_QUESTIONS_FILE = (
    DATA_FOLDER / "Irish Theory Test - Spanish.csv"
)

MATCHED_ANSWERS_FILE = (
    DATA_FOLDER / "Irish Theory Test - Matched Answers.xlsx"
)

OUTPUT_FILE = (
    DATA_FOLDER / "Irish Theory Test - Complete.xlsx"
)


def clean_text(value: object) -> str:
    if value is None or pd.isna(value):
        return ""

    return " ".join(str(value).split()).strip()


def normalise_text(value: object) -> str:
    return clean_text(value).lower()


def main() -> None:
    print("Loading clean English and Spanish questions...")

    clean_questions = pd.read_csv(
        CLEAN_QUESTIONS_FILE,
        header=None,
        usecols=[0, 1],
        names=["english_clean", "spanish_clean"],
    )

    clean_questions["english_clean"] = (
        clean_questions["english_clean"].apply(clean_text)
    )

    clean_questions["spanish_clean"] = (
        clean_questions["spanish_clean"].apply(clean_text)
    )

    clean_questions = clean_questions[
        clean_questions["english_clean"].ne("")
    ].reset_index(drop=True)

    print("Loading matched answers...")

    matched_answers = pd.read_excel(
        MATCHED_ANSWERS_FILE,
        sheet_name="Matched Questions",
    )

    matched_answers["english"] = (
        matched_answers["english"].apply(clean_text)
    )

    matched_answers = matched_answers[
        matched_answers["english"].ne("")
    ].reset_index(drop=True)

    matched_lookup = {
        index: normalise_text(question)
        for index, question in enumerate(
            matched_answers["english"]
        )
    }

    output_rows = []

    print(
        f"Clean questions: {len(clean_questions)}"
    )

    print(
        f"Matched questions: {len(matched_answers)}"
    )

    print("\nMatching clean questions to answers...")

    for index, clean_row in clean_questions.iterrows():
        clean_english = clean_row["english_clean"]

        result = process.extractOne(
            normalise_text(clean_english),
            matched_lookup,
            scorer=fuzz.WRatio,
        )

        if result is None:
            print(
                f"No match found for row {index + 1}"
            )
            continue

        _, clean_match_score, matched_index = result

        matched_row = matched_answers.iloc[
            matched_index
        ].copy()

        matched_row["english"] = clean_english
        matched_row["spanish"] = clean_row[
            "spanish_clean"
        ]

        matched_row["clean_question_match_score"] = (
            round(clean_match_score, 2)
        )

        output_rows.append(matched_row)

        print(
            f"Matched {index + 1} of "
            f"{len(clean_questions)}",
            end="\r",
        )

    complete = pd.DataFrame(output_rows)

    complete.to_excel(
        OUTPUT_FILE,
        sheet_name="Matched Questions",
        index=False,
    )

    low_clean_matches = complete[
        complete["clean_question_match_score"] < 85
    ]

    print("\n\nCOMPLETE")
    print(f"Questions saved: {len(complete)}")
    print(
        "Clean-question matches below 85: "
        f"{len(low_clean_matches)}"
    )
    print(f"Created:\n{OUTPUT_FILE}")


if __name__ == "__main__":
    main()