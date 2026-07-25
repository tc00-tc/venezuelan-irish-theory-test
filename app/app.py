from __future__ import annotations

import html
import json
import random
import re
from pathlib import Path

import pandas as pd
import streamlit as st


# ============================================================
# PAGE SETTINGS
# ============================================================

st.set_page_config(
    page_title="The Venezuelan Irish Theory Test",
    page_icon="🚗",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ============================================================
# FILE LOCATION
# ============================================================

PROJECT_FOLDER = Path(__file__).resolve().parent.parent
DATA_FOLDER = PROJECT_FOLDER / "data"

QUESTION_FILE = (
    DATA_FOLDER
    / "Irish Theory Test - Complete Bilingual.xlsx"
)

SHEET_NAME = "Matched Questions"


# ============================================================
# CSS
# ============================================================

st.markdown(
    """
    <style>
        .block-container {
            max-width: 1100px;
            padding-top: 1.5rem;
            padding-bottom: 3rem;
        }

        .app-title {
            text-align: center;
            font-size: 2.25rem;
            font-weight: 800;
            margin-bottom: 0.2rem;
        }

        .app-subtitle {
            text-align: center;
            color: #666666;
            font-size: 1rem;
            margin-bottom: 1.7rem;
        }

        .score-box {
            text-align: center;
            border-radius: 12px;
            padding: 0.9rem;
            margin-bottom: 1rem;
            background: rgba(128, 128, 128, 0.08);
            font-size: 1rem;
            font-weight: 650;
        }

        .question-card {
            border: 1px solid rgba(128, 128, 128, 0.30);
            border-radius: 16px;
            padding: 1.3rem;
            margin-bottom: 1rem;
            background: rgba(128, 128, 128, 0.05);
            min-height: 180px;
        }

        .question-language {
            font-size: 0.95rem;
            font-weight: 700;
            margin-bottom: 0.8rem;
            color: #666666;
        }

        .question-text {
            font-size: 1.25rem;
            line-height: 1.55;
            font-weight: 600;
        }

        .question-number {
            color: #777777;
            font-size: 0.9rem;
            margin-bottom: 1rem;
        }

        .status-correct {
            border-left: 5px solid #2e8b57;
            padding: 0.75rem 1rem;
            background: rgba(46, 139, 87, 0.08);
            border-radius: 8px;
            margin-bottom: 1rem;
        }

        .status-incorrect {
            border-left: 5px solid #c94040;
            padding: 0.75rem 1rem;
            background: rgba(201, 64, 64, 0.09);
            border-radius: 8px;
            margin-bottom: 1rem;
        }

        div.stButton > button {
            border-radius: 10px;
            min-height: 44px;
            font-weight: 600;
        }

        @media (max-width: 700px) {
            .app-title {
                font-size: 1.75rem;
            }

            .question-text {
                font-size: 1.1rem;
            }

            .question-card {
                min-height: auto;
            }
        }
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# TEXT FUNCTIONS
# ============================================================

def clean_text(value: object) -> str:
    if value is None or pd.isna(value):
        return ""

    text = str(value)
    text = re.sub(r"\s+", " ", text)

    return text.strip()


def normalise_answer(value: object) -> str:
    text = clean_text(value).lower()
    text = text.replace("’", "'")

    text = re.sub(
        r"^[a-d][\.\)\:\-\s]+",
        "",
        text,
    )

    text = re.sub(
        r"[^a-z0-9áéíóúüñ\s]",
        " ",
        text,
    )

    text = re.sub(r"\s+", " ", text)

    return text.strip()


def answers_match(
    selected_answer: str,
    correct_answer: str,
    english_options: list[str],
) -> bool:
    selected_normalised = normalise_answer(
        selected_answer
    )

    correct_clean = clean_text(
        correct_answer
    )

    correct_normalised = normalise_answer(
        correct_clean
    )

    if selected_normalised == correct_normalised:
        return True

    answer_lower = correct_clean.lower().strip()

    letter_positions = {
        "a": 0,
        "b": 1,
        "c": 2,
        "d": 3,
    }

    if answer_lower in letter_positions:
        correct_index = letter_positions[
            answer_lower
        ]

        if correct_index < len(english_options):
            return (
                selected_normalised
                == normalise_answer(
                    english_options[correct_index]
                )
            )

    if answer_lower.isdigit():
        number = int(answer_lower)

        possible_indices = []

        if 0 <= number <= 3:
            possible_indices.append(number)

        if 1 <= number <= 4:
            possible_indices.append(number - 1)

        for correct_index in possible_indices:
            if correct_index < len(english_options):
                if (
                    selected_normalised
                    == normalise_answer(
                        english_options[correct_index]
                    )
                ):
                    return True

    return False


def find_correct_option_index(
    correct_answer: str,
    english_options: list[str],
) -> int | None:
    correct_clean = clean_text(
        correct_answer
    )

    correct_normalised = normalise_answer(
        correct_clean
    )

    for index, option in enumerate(
        english_options
    ):
        if (
            normalise_answer(option)
            == correct_normalised
        ):
            return index

    answer_lower = correct_clean.lower().strip()

    letter_positions = {
        "a": 0,
        "b": 1,
        "c": 2,
        "d": 3,
    }

    if answer_lower in letter_positions:
        index = letter_positions[answer_lower]

        if index < len(english_options):
            return index

    if answer_lower.isdigit():
        number = int(answer_lower)

        if 1 <= number <= 4:
            return number - 1

        if 0 <= number <= 3:
            return number

    return None


# ============================================================
# LOAD QUESTIONS
# ============================================================

@st.cache_data
def load_questions() -> pd.DataFrame:
    if not QUESTION_FILE.exists():
        raise FileNotFoundError(
            "The question file could not be found:\n"
            f"{QUESTION_FILE}"
        )

    dataframe = pd.read_excel(
        QUESTION_FILE,
        sheet_name=SHEET_NAME,
    )

    required_columns = {
        "english",
        "spanish",
        "option_a",
        "option_b",
        "option_c",
        "option_d",
        "correct_answer",
    }

    missing_columns = required_columns.difference(
        dataframe.columns
    )

    if missing_columns:
        raise ValueError(
            "The spreadsheet is missing these columns:\n"
            + ", ".join(
                sorted(missing_columns)
            )
        )

    dataframe = dataframe.copy()

    text_columns = [
        "english",
        "spanish",
        "option_a",
        "option_b",
        "option_c",
        "option_d",
        "option_a_spanish",
        "option_b_spanish",
        "option_c_spanish",
        "option_d_spanish",
        "correct_answer",
        "correct_answer_spanish",
        "explanation",
        "explanation_spanish",
        "match_confidence",
        "category",
        "image_url",
    ]

    for column in text_columns:
        if column in dataframe.columns:
            dataframe[column] = (
                dataframe[column]
                .apply(clean_text)
            )

    dataframe = dataframe[
        dataframe["english"].ne("")
    ].copy()

    dataframe = dataframe.reset_index(
        drop=True
    )

    if "question_id" not in dataframe.columns:
        dataframe["question_id"] = (
            dataframe.index + 1
        )

    dataframe["question_id"] = (
        dataframe["question_id"]
        .apply(clean_text)
    )

    return dataframe


try:
    questions = load_questions()

except Exception as error:
    st.error(
        "The app could not load the question file."
    )
    st.exception(error)
    st.stop()


if questions.empty:
    st.error(
        "No questions were found in the spreadsheet."
    )
    st.stop()


# ============================================================
# SESSION STATE
# ============================================================

default_state = {
    "current_index": 0,
    "answer_submitted": False,
    "last_answer_correct": False,
    "selected_option_index": None,
    "correct_count": 0,
    "incorrect_count": 0,
    "answered_count": 0,
    "search_text": "",
    "question_results": {},
    "progress_message": "",
}

for key, value in default_state.items():
    if key not in st.session_state:
        st.session_state[key] = value


# ============================================================
# SESSION FUNCTIONS
# ============================================================

def reset_current_answer() -> None:
    st.session_state.answer_submitted = False
    st.session_state.last_answer_correct = False
    st.session_state.selected_option_index = None


def next_question(question_count: int) -> None:
    if question_count == 0:
        return

    st.session_state.current_index = (
        st.session_state.current_index + 1
    ) % question_count

    reset_current_answer()


def previous_question(
    question_count: int,
) -> None:
    if question_count == 0:
        return

    st.session_state.current_index = (
        st.session_state.current_index - 1
    ) % question_count

    reset_current_answer()


def random_question(
    question_count: int,
) -> None:
    if question_count <= 1:
        st.session_state.current_index = 0
        reset_current_answer()
        return

    new_index = st.session_state.current_index

    while (
        new_index
        == st.session_state.current_index
    ):
        new_index = random.randrange(
            question_count
        )

    st.session_state.current_index = new_index
    reset_current_answer()


def reset_quiz() -> None:
    st.session_state.current_index = 0
    st.session_state.correct_count = 0
    st.session_state.incorrect_count = 0
    st.session_state.answered_count = 0
    st.session_state.question_results = {}
    st.session_state.progress_message = (
        "All progress has been reset."
    )

    reset_current_answer()


def recalculate_progress_totals() -> None:
    correct_total = sum(
        result == "correct"
        for result in st.session_state[
            "question_results"
        ].values()
    )

    incorrect_total = sum(
        result == "incorrect"
        for result in st.session_state[
            "question_results"
        ].values()
    )

    st.session_state.correct_count = correct_total
    st.session_state.incorrect_count = incorrect_total
    st.session_state.answered_count = (
        correct_total + incorrect_total
    )


def create_progress_file() -> str:
    progress_data = {
        "app": "The Venezuelan Irish Theory Test",
        "version": 1,
        "question_results": (
            st.session_state.question_results
        ),
    }

    return json.dumps(
        progress_data,
        ensure_ascii=False,
        indent=2,
    )


def load_progress_file(
    uploaded_file,
) -> None:
    progress_data = json.load(uploaded_file)

    if not isinstance(progress_data, dict):
        raise ValueError(
            "The selected file is not a valid "
            "progress file."
        )

    loaded_results = progress_data.get(
        "question_results",
        {},
    )

    if not isinstance(loaded_results, dict):
        raise ValueError(
            "The progress file does not contain "
            "valid question results."
        )

    valid_question_ids = set(
        questions["question_id"].astype(str)
    )

    cleaned_results = {}

    for question_id, result in (
        loaded_results.items()
    ):
        question_id = str(question_id)

        if (
            question_id in valid_question_ids
            and result in {
                "correct",
                "incorrect",
            }
        ):
            cleaned_results[question_id] = result

    st.session_state.question_results = (
        cleaned_results
    )

    recalculate_progress_totals()

    st.session_state.current_index = 0

    st.session_state.progress_message = (
        "Progress restored successfully."
    )

    reset_current_answer()


# ============================================================
# HEADER
# ============================================================

st.markdown(
    '<div class="app-title">'
    '🇻🇪 The Venezuelan Irish Theory Test 🇮🇪'
    '</div>',
    unsafe_allow_html=True,
)

st.markdown(
    '<div class="app-subtitle">'
    'Preguntas bilingües para practicar '
    'el examen teórico irlandés'
    '</div>',
    unsafe_allow_html=True,
)


# ============================================================
# SIDEBAR
# ============================================================

with st.sidebar:
    st.header("Configuración / Settings")

    display_mode = st.radio(
        "Display / Idioma",
        options=[
            "English and Spanish",
            "English only",
            "Español solamente",
        ],
    )

    study_filter = st.radio(
        "Question status / Estado",
        options=[
            "All questions",
            "Unanswered only",
            "Incorrect only",
            "Correct only",
        ],
    )

    search_text = st.text_input(
        "Search questions",
        value=st.session_state.search_text,
        placeholder=(
            "Search in English or Spanish..."
        ),
    )

    st.session_state.search_text = search_text

    st.divider()

    correct_total = sum(
        result == "correct"
        for result in st.session_state[
            "question_results"
        ].values()
    )

    incorrect_total = sum(
        result == "incorrect"
        for result in st.session_state[
            "question_results"
        ].values()
    )

    answered_unique = (
        correct_total + incorrect_total
    )

    unanswered_total = max(
        len(questions) - answered_unique,
        0,
    )

    st.metric(
        "Correct / Correctas",
        correct_total,
    )

    st.metric(
        "Incorrect / Incorrectas",
        incorrect_total,
    )

    st.metric(
        "Unanswered / Sin responder",
        unanswered_total,
    )

    st.divider()

    st.subheader(
        "Save progress / Guardar progreso"
    )

    st.download_button(
        label="⬇️ Save progress",
        data=create_progress_file(),
        file_name="theory_test_progress.json",
        mime="application/json",
        use_container_width=True,
    )

    uploaded_progress = st.file_uploader(
        "Load saved progress",
        type=["json"],
        help=(
            "Select a previously downloaded "
            "theory_test_progress.json file."
        ),
    )

    if uploaded_progress is not None:
        if st.button(
            "⬆️ Restore progress",
            use_container_width=True,
        ):
            try:
                load_progress_file(
                    uploaded_progress
                )

                st.rerun()

            except Exception as error:
                st.error(
                    "That progress file could not "
                    "be loaded."
                )

                st.exception(error)

    st.divider()

    if st.button(
        "Reset all progress",
        use_container_width=True,
    ):
        reset_quiz()
        st.rerun()


# ============================================================
# PROGRESS MESSAGE
# ============================================================

if st.session_state.progress_message:
    st.success(
        st.session_state.progress_message
    )

    st.session_state.progress_message = ""


# ============================================================
# FILTER QUESTIONS
# ============================================================

filtered_questions = questions.copy()

if search_text.strip():
    search_normalised = (
        search_text.lower().strip()
    )

    search_mask = (
        filtered_questions["english"]
        .str.lower()
        .str.contains(
            search_normalised,
            na=False,
            regex=False,
        )
        |
        filtered_questions["spanish"]
        .str.lower()
        .str.contains(
            search_normalised,
            na=False,
            regex=False,
        )
    )

    filtered_questions = (
        filtered_questions[search_mask]
    )


if study_filter != "All questions":
    question_results = (
        st.session_state.question_results
    )

    if study_filter == "Unanswered only":
        answered_ids = set(
            question_results.keys()
        )

        filtered_questions = (
            filtered_questions[
                ~filtered_questions[
                    "question_id"
                ].isin(answered_ids)
            ]
        )

    elif study_filter == "Incorrect only":
        incorrect_ids = {
            question_id
            for question_id, result
            in question_results.items()
            if result == "incorrect"
        }

        filtered_questions = (
            filtered_questions[
                filtered_questions[
                    "question_id"
                ].isin(incorrect_ids)
            ]
        )

    elif study_filter == "Correct only":
        correct_ids = {
            question_id
            for question_id, result
            in question_results.items()
            if result == "correct"
        }

        filtered_questions = (
            filtered_questions[
                filtered_questions[
                    "question_id"
                ].isin(correct_ids)
            ]
        )


filtered_questions = (
    filtered_questions.reset_index(drop=True)
)


if filtered_questions.empty:
    if study_filter == "Incorrect only":
        st.success(
            "You currently have no incorrect "
            "questions to practise. 🎉"
        )

    elif study_filter == "Unanswered only":
        st.success(
            "You have answered every question. 🎉"
        )

    elif study_filter == "Correct only":
        st.info(
            "No questions have been marked "
            "correct yet."
        )

    else:
        st.warning(
            "No questions match the current "
            "search."
        )

    st.stop()


question_count = len(filtered_questions)


if (
    st.session_state.current_index
    >= question_count
):
    st.session_state.current_index = 0
    reset_current_answer()


# ============================================================
# SCORE
# ============================================================

score_percentage = 0

if st.session_state.answered_count > 0:
    score_percentage = round(
        (
            st.session_state.correct_count
            / st.session_state.answered_count
        )
        * 100
    )


st.markdown(
    f'<div class="score-box">'
    f'Progress: '
    f'{st.session_state.correct_count} correct · '
    f'{st.session_state.incorrect_count} incorrect · '
    f'{st.session_state.answered_count} answered '
    f'· {score_percentage}% correct'
    f'</div>',
    unsafe_allow_html=True,
)


# ============================================================
# CURRENT QUESTION
# ============================================================

current_position = (
    st.session_state.current_index
)

current_question = filtered_questions.iloc[
    current_position
]

english_question = clean_text(
    current_question["english"]
)

spanish_question = clean_text(
    current_question["spanish"]
)

question_id = clean_text(
    current_question["question_id"]
)

question_status = (
    st.session_state.question_results.get(
        question_id
    )
)


st.markdown(
    f'<div class="question-number">'
    f'Question {current_position + 1} '
    f'of {question_count} · ID {question_id}'
    f'</div>',
    unsafe_allow_html=True,
)


if question_status == "correct":
    st.markdown(
        '<div class="status-correct">'
        '<strong>Previously answered correctly</strong>'
        ' / Respondida correctamente'
        '</div>',
        unsafe_allow_html=True,
    )

elif question_status == "incorrect":
    st.markdown(
        '<div class="status-incorrect">'
        '<strong>Previously answered incorrectly</strong>'
        ' / Respondida incorrectamente'
        '</div>',
        unsafe_allow_html=True,
    )


if display_mode == "English and Spanish":
    english_column, spanish_column = (
        st.columns(2)
    )

    with english_column:
        st.markdown(
            f'<div class="question-card">'
            f'<div class="question-language">'
            f'🇮🇪 English'
            f'</div>'
            f'<div class="question-text">'
            f'{html.escape(english_question)}'
            f'</div>'
            f'</div>',
            unsafe_allow_html=True,
        )

    with spanish_column:
        st.markdown(
            f'<div class="question-card">'
            f'<div class="question-language">'
            f'🇻🇪 Español'
            f'</div>'
            f'<div class="question-text">'
            f'{html.escape(spanish_question)}'
            f'</div>'
            f'</div>',
            unsafe_allow_html=True,
        )

elif display_mode == "English only":
    st.markdown(
        f'<div class="question-card">'
        f'<div class="question-language">'
        f'🇮🇪 English'
        f'</div>'
        f'<div class="question-text">'
        f'{html.escape(english_question)}'
        f'</div>'
        f'</div>',
        unsafe_allow_html=True,
    )

else:
    st.markdown(
        f'<div class="question-card">'
        f'<div class="question-language">'
        f'🇻🇪 Español'
        f'</div>'
        f'<div class="question-text">'
        f'{html.escape(spanish_question)}'
        f'</div>'
        f'</div>',
        unsafe_allow_html=True,
    )


# ============================================================
# IMAGE
# ============================================================

image_url = clean_text(
    current_question.get(
        "image_url",
        "",
    )
)

if image_url.startswith(
    ("http://", "https://")
):
    try:
        st.image(
            image_url,
            use_container_width=True,
        )
    except Exception:
        st.caption(
            "The image could not be loaded."
        )


# ============================================================
# ANSWER OPTIONS
# ============================================================

english_options = [
    clean_text(
        current_question["option_a"]
    ),
    clean_text(
        current_question["option_b"]
    ),
    clean_text(
        current_question["option_c"]
    ),
    clean_text(
        current_question["option_d"]
    ),
]

spanish_options = [
    clean_text(
        current_question.get(
            "option_a_spanish",
            "",
        )
    ),
    clean_text(
        current_question.get(
            "option_b_spanish",
            "",
        )
    ),
    clean_text(
        current_question.get(
            "option_c_spanish",
            "",
        )
    ),
    clean_text(
        current_question.get(
            "option_d_spanish",
            "",
        )
    ),
]


valid_option_indices = [
    index
    for index, option in enumerate(
        english_options
    )
    if option
]


if len(valid_option_indices) < 2:
    st.warning(
        "This question does not have enough "
        "answer options."
    )

else:
    option_labels = []

    for index in valid_option_indices:
        english_option = english_options[index]
        spanish_option = spanish_options[index]

        if (
            display_mode
            == "Español solamente"
            and spanish_option
        ):
            label = spanish_option

        elif (
            display_mode
            == "English and Spanish"
            and spanish_option
        ):
            label = (
                f"{spanish_option} — "
                f"{english_option}"
            )

        else:
            label = english_option

        option_labels.append(label)


    selected_label = st.radio(
        "Choose an answer / "
        "Selecciona una respuesta:",
        options=option_labels,
        index=None,
        key=(
            f"answer_{question_id}_"
            f"{current_position}_"
            f"{study_filter}"
        ),
        disabled=(
            st.session_state.answer_submitted
        ),
    )


    if not st.session_state.answer_submitted:
        if st.button(
            "Submit answer / Enviar respuesta",
            type="primary",
            use_container_width=True,
        ):
            if selected_label is None:
                st.warning(
                    "Choose an answer first."
                )

            else:
                selected_display_index = (
                    option_labels.index(
                        selected_label
                    )
                )

                selected_option_index = (
                    valid_option_indices[
                        selected_display_index
                    ]
                )

                selected_english_answer = (
                    english_options[
                        selected_option_index
                    ]
                )

                correct_answer = clean_text(
                    current_question[
                        "correct_answer"
                    ]
                )

                is_correct = answers_match(
                    selected_english_answer,
                    correct_answer,
                    english_options,
                )

                st.session_state[
                    "selected_option_index"
                ] = selected_option_index

                st.session_state[
                    "answer_submitted"
                ] = True

                st.session_state[
                    "last_answer_correct"
                ] = is_correct

                if is_correct:
                    st.session_state[
                        "question_results"
                    ][question_id] = "correct"

                else:
                    st.session_state[
                        "question_results"
                    ][question_id] = "incorrect"

                recalculate_progress_totals()

                st.rerun()


# ============================================================
# ANSWER RESULT
# ============================================================

if st.session_state.answer_submitted:
    correct_answer = clean_text(
        current_question["correct_answer"]
    )

    correct_index = find_correct_option_index(
        correct_answer,
        english_options,
    )

    if st.session_state.last_answer_correct:
        st.success(
            "Correct! / ¡Correcto! ✅"
        )

        if study_filter == "Incorrect only":
            st.info(
                "This question is now marked as "
                "correct and will leave the "
                "Incorrect only list when you "
                "move to another question."
            )

    else:
        st.error(
            "Incorrect / Incorrecto ❌"
        )

        st.markdown(
            "**Correct answer / "
            "Respuesta correcta:**"
        )

        if (
            correct_index is not None
            and correct_index
            < len(english_options)
        ):
            correct_english_option = (
                english_options[correct_index]
            )

            correct_spanish_option = (
                spanish_options[correct_index]
            )

            if correct_spanish_option:
                st.write(
                    correct_spanish_option
                )

                st.caption(
                    correct_english_option
                )

            else:
                st.write(
                    correct_english_option
                )

        else:
            st.write(correct_answer)


    explanation = clean_text(
        current_question.get(
            "explanation",
            "",
        )
    )

    explanation_spanish = clean_text(
        current_question.get(
            "explanation_spanish",
            "",
        )
    )

    if explanation or explanation_spanish:
        with st.expander(
            "Explanation / Explicación",
            expanded=True,
        ):
            if explanation_spanish:
                st.write(
                    explanation_spanish
                )

            if explanation:
                st.caption(
                    explanation
                )


# ============================================================
# NAVIGATION
# ============================================================

st.divider()

previous_column, random_column, next_column = (
    st.columns(3)
)

with previous_column:
    if st.button(
        "⬅ Previous",
        use_container_width=True,
    ):
        previous_question(question_count)
        st.rerun()

with random_column:
    if st.button(
        "🎲 Random",
        use_container_width=True,
    ):
        random_question(question_count)
        st.rerun()

with next_column:
    if st.button(
        "Next ➡",
        use_container_width=True,
    ):
        next_question(question_count)
        st.rerun()


# ============================================================
# PROGRESS BAR
# ============================================================

progress_value = (
    current_position + 1
) / question_count

st.progress(progress_value)

st.caption(
    f"{question_count} questions included "
    "under the current settings."
)