from pathlib import Path
import time

import pandas as pd
from deep_translator import GoogleTranslator


PROJECT_FOLDER = Path(__file__).resolve().parent.parent
DATA_FOLDER = PROJECT_FOLDER / "data"

INPUT_FILE = (
    DATA_FOLDER
    / "Irish Theory Test - Complete.xlsx"
)

OUTPUT_FILE = (
    DATA_FOLDER
    / "Irish Theory Test - Complete Bilingual.xlsx"
)

SHEET_NAME = "Matched Questions"


COLUMNS_TO_TRANSLATE = {
    "option_a": "option_a_spanish",
    "option_b": "option_b_spanish",
    "option_c": "option_c_spanish",
    "option_d": "option_d_spanish",
    "correct_answer": "correct_answer_spanish",
    "explanation": "explanation_spanish",
}


def clean_text(value: object) -> str:
    if value is None or pd.isna(value):
        return ""

    return " ".join(str(value).split()).strip()


def main() -> None:
    print("Loading complete question file...")

    dataframe = pd.read_excel(
        INPUT_FILE,
        sheet_name=SHEET_NAME,
    )

    translator = GoogleTranslator(
        source="en",
        target="es",
    )

    translation_cache: dict[str, str] = {}

    for english_column, spanish_column in COLUMNS_TO_TRANSLATE.items():
        if english_column not in dataframe.columns:
            print(
                f"Skipping missing column: {english_column}"
            )
            continue

        print(f"\nTranslating {english_column}...")

        translated_values = []

        total_rows = len(dataframe)

        for index, value in enumerate(
            dataframe[english_column]
        ):
            text = clean_text(value)

            if not text:
                translated_values.append("")
                continue

            if text in translation_cache:
                translated_values.append(
                    translation_cache[text]
                )
                continue

            try:
                translated_text = translator.translate(
                    text
                )

                translated_text = clean_text(
                    translated_text
                )

                translation_cache[text] = (
                    translated_text
                )

                translated_values.append(
                    translated_text
                )

            except Exception as error:
                print(
                    f"\nTranslation failed on row "
                    f"{index + 2}: {error}"
                )

                translated_values.append("")
                time.sleep(2)

            print(
                f"{english_column}: "
                f"{index + 1} of {total_rows}",
                end="\r",
            )

            time.sleep(0.12)

        dataframe[spanish_column] = (
            translated_values
        )

    dataframe.to_excel(
        OUTPUT_FILE,
        sheet_name=SHEET_NAME,
        index=False,
    )

    print("\n\nTRANSLATION COMPLETE")
    print(f"Created:\n{OUTPUT_FILE}")


if __name__ == "__main__":
    main()