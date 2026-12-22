from pathlib import Path
from typing import Any
import json
import re

import pandas as pd


# =========================
# Пути
# =========================

ROOT: Path = Path("input")
OUT_ROOT: Path = Path("output")

OUT_ROOT.mkdir(exist_ok=True)


# =========================
# Настройки Excel
# =========================

DAYS: dict[str, tuple[int, int, int]] = {
    "monday": (4, 10, 3),
    "tuesday": (10, 16, 9),
    "wednesday": (16, 22, 15),
    "thursday": (22, 28, 21),
    "friday": (28, 34, 27),
    "saturday": (34, 40, 33),
}

BAD_SUBJECT_NAMES = {
    "дисциплины",
    "день недели",
    "понедельник",
    "вторник",
    "среда",
    "четверг",
    "пятница",
    "суббота",
}


# =========================
# Чтение Excel
# =========================

def read_excel_file(path: Path) -> pd.DataFrame:
    engine = "xlrd" if path.suffix.lower() == ".xls" else "openpyxl"
    return pd.read_excel(path, engine=engine)


def prepare_rows(df: pd.DataFrame) -> list[dict[str, Any]]:
    df = df.replace(r"^\s*$", pd.NA, regex=True)
    df = df.dropna(how="all")
    df = df.dropna(axis=1, how="all")

    rows = df.to_dict(orient="records")

    return [
        {key: value for key, value in row.items() if pd.notna(value)}
        for row in rows
    ]


# =========================
# Проверки
# =========================

def is_period(value: Any) -> bool:
    if value is None:
        return False

    text = str(value).lower()
    return "л.с" in text or "пр.с" in text


def looks_like_subject_name(value: Any) -> bool:
    if value is None:
        return False

    text = str(value).strip()
    text_lower = text.lower()

    if not text:
        return False

    if is_period(text):
        return False

    if text_lower in BAD_SUBJECT_NAMES:
        return False

    return True


def has_schedule_data(row: dict[str, Any]) -> bool:
    for start, end, _ in DAYS.values():
        for j in range(start, end):
            if row.get(f"Unnamed: {j}") is not None:
                return True

    return False


# =========================
# Преподаватели
# =========================

def find_teacher_column(clean_rows: list[dict[str, Any]]) -> str | None:
    for row in clean_rows:
        for key, value in row.items():
            if str(value).strip().lower() == "преподаватель":
                return key

    return None


def extract_teacher_from_subject_row(
    row: dict[str, Any],
    teacher_column: str | None
) -> str | None:
    if teacher_column is None:
        return None

    value = row.get(teacher_column)

    if value is None:
        return None

    text = str(value).strip()

    return text if text else None


def parse_teachers(value: Any) -> list[dict[str, Any]]:
    if value is None:
        return []

    text = str(value).strip()

    if not text:
        return []

    text = re.sub(r"\s+", " ", text)

    text = re.sub(r"\bЛ\.ПР\.?", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\bЛ\.?", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\bПР\.?", "", text, flags=re.IGNORECASE)
    # Пример формата: фамилия и инициалы.
    pattern = r"([А-ЯЁ][А-ЯЁа-яё\-]+\s+[А-ЯЁ]\.[А-ЯЁ]\.?)"

    matches = list(re.finditer(pattern, text))

    teachers: list[dict[str, Any]] = []

    for index, match in enumerate(matches):
        name = match.group(1).strip()

        if not name.endswith("."):
            name += "."

        start = match.end()
        end = matches[index + 1].start() if index + 1 < len(matches) else len(text)

        before = text[matches[index - 1].end():match.start()].strip() if index > 0 else text[:match.start()].strip()
        tail = text[start:end].strip()

        item: dict[str, Any] = {
            "name": name
        }

        groups_text = before if before else tail

        groups_text = groups_text.strip(" ,;")

        if groups_text:
            item["groups"] = groups_text

        teachers.append(item)

    if not teachers and text:
        return [{"raw": text}]

    return teachers


# =========================
# Парсинг периода
# =========================

def parse_period(value: Any) -> dict[str, Any] | None:
    if value is None:
        return None

    text = str(value).strip()

    if not text:
        return None

    result: dict[str, Any] = {}

    patterns = {
        "lecture": r"л\.с\s*(\d{2}\.\d{2})\.?\s*по\s*(\d{2}\.\d{2})\.?",
        "practice": r"пр\.с\s*(\d{2}\.\d{2})\.?\s*по\s*(\d{2}\.\d{2})\.?",
    }

    for key, pattern in patterns.items():
        match = re.search(pattern, text, flags=re.IGNORECASE)

        if match:
            result[key] = {
                "from": match.group(1),
                "to": match.group(2),
            }

    return result if result else {"raw": text}


# =========================
# Парсинг шапки
# =========================

def parse_header(value: Any) -> dict[str, Any]:
    text = str(value).strip()

    result: dict[str, Any] = {
        "raw": text
    }

    group_match = re.search(r"гр\.\s*([^\s-]+)", text, flags=re.IGNORECASE)
    students_match = re.search(r"-\s*(\d+)\s*чел", text, flags=re.IGNORECASE)
    subgroups_match = re.search(r"(\d+)\s*подгр", text, flags=re.IGNORECASE)

    if group_match:
        result["group"] = group_match.group(1)

    if students_match:
        result["students"] = int(students_match.group(1))

    if subgroups_match:
        result["subgroups"] = int(subgroups_match.group(1))

    if "гр." in text:
        result["title"] = text.split("гр.")[0].strip()

    return result


# =========================
# Парсинг аудитории
# =========================

def parse_classroom_value(value: Any) -> list[dict[str, Any]] | None:
    if value is None:
        return None

    text = str(value).strip()

    if not text:
        return None

    pattern = (
        r"(ДО|С)\s+"
        r"(\d{2}\.\d{2})\s+"
        r"(.+?)"
        r"(?=\s+(?:ДО|С)\s+\d{2}\.\d{2}|$)"
    )

    matches = re.findall(pattern, text, flags=re.IGNORECASE)

    if not matches:
        return [{"room": text}]

    result: list[dict[str, Any]] = []

    for marker, date, room in matches:
        item: dict[str, Any] = {
            "room": room.strip()
        }

        if marker.upper() == "ДО":
            item["until"] = date

        elif marker.upper() == "С":
            item["from"] = date

        result.append(item)

    return result


# =========================
# Сбор пар
# =========================

def fill_classrooms_by_type(
    classrooms: dict[str, Any],
    lesson_types: dict[str, Any],
) -> dict[str, Any]:
    last_classroom = None

    for par in classrooms:
        if classrooms[par] is not None:
            last_classroom = classrooms[par]

        elif lesson_types.get(par) is not None and last_classroom is not None:
            classrooms[par] = last_classroom

    return classrooms


def build_lessons(
    classrooms: dict[str, Any],
    lesson_types: dict[str, Any],
) -> dict[str, dict[str, Any]]:
    classrooms = fill_classrooms_by_type(classrooms, lesson_types)

    lessons: dict[str, dict[str, Any]] = {}

    for par in classrooms:
        classroom_value = classrooms.get(par)
        type_value = lesson_types.get(par)

        if classroom_value is None and type_value is None:
            continue

        lesson: dict[str, Any] = {}

        if type_value is not None:
            lesson["type"] = type_value

        parsed_classroom = parse_classroom_value(classroom_value)

        if parsed_classroom is not None:
            lesson["classroom"] = parsed_classroom

        lessons[par] = lesson

    return lessons


def build_day(
    classroom_row: dict[str, Any],
    type_row: dict[str, Any],
    start: int,
    end: int,
    offset: int,
) -> dict[str, dict[str, Any]]:
    classrooms = {
        f"par_{j - offset}": classroom_row.get(f"Unnamed: {j}")
        for j in range(start, end)
    }

    lesson_types = {
        f"par_{j - offset}": type_row.get(f"Unnamed: {j}")
        for j in range(start, end)
    }

    return build_lessons(classrooms, lesson_types)


def build_week(
    classroom_row: dict[str, Any] | None,
    type_row: dict[str, Any] | None,
) -> dict[str, Any]:
    if classroom_row is None or type_row is None:
        return {}

    week: dict[str, Any] = {}

    for day_name, (start, end, offset) in DAYS.items():
        day = build_day(
            classroom_row=classroom_row,
            type_row=type_row,
            start=start,
            end=end,
            offset=offset,
        )

        if day:
            week[day_name] = day

    return week


# =========================
# Поиск предметов
# =========================

def find_subject_starts(clean_rows: list[dict[str, Any]]) -> list[int]:
    starts: list[int] = []

    for index, row in enumerate(clean_rows):
        value = row.get("Unnamed: 1")

        if looks_like_subject_name(value) and has_schedule_data(row):
            starts.append(index)

    return starts


def find_period_row(
    clean_rows: list[dict[str, Any]],
    start: int,
    end: int,
) -> int | None:
    for index in range(start, end):
        value = clean_rows[index].get("Unnamed: 1")

        if is_period(value):
            return index

    return None


def build_subject_from_block(
    clean_rows: list[dict[str, Any]],
    subject_id: int,
    start: int,
    end: int,
    teacher_column: str | None,
) -> dict[str, Any]:
    subject_row = clean_rows[start]

    name = subject_row.get("Unnamed: 1")

    period_index = find_period_row(clean_rows, start, end)

    period_value = None
    if period_index is not None:
        period_value = clean_rows[period_index].get("Unnamed: 1")

    nchet_classroom_row = clean_rows[start]
    nchet_type_row = clean_rows[start + 1] if start + 1 < end else None

    chet_classroom_row = None
    chet_type_row = None

    if period_index is not None:
        chet_classroom_row = clean_rows[period_index]
        chet_type_row = clean_rows[period_index + 1] if period_index + 1 < end else None

    subject: dict[str, Any] = {
        "id": f"subj_{subject_id}",
        "name": str(name).strip() if name is not None else None,
        "period": parse_period(period_value),
        "nchet": build_week(nchet_classroom_row, nchet_type_row),
        "chet": build_week(chet_classroom_row, chet_type_row),
    }

    teacher_raw = extract_teacher_from_subject_row(
        row=subject_row,
        teacher_column=teacher_column,
    )

    teachers = parse_teachers(teacher_raw)

    if teachers:
        subject["teachers"] = teachers

    return subject


def build_subjects(clean_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    starts = find_subject_starts(clean_rows)
    teacher_column = find_teacher_column(clean_rows)

    subjects: list[dict[str, Any]] = []

    for number, start in enumerate(starts, start=1):
        end = starts[number] if number < len(starts) else len(clean_rows)

        subject = build_subject_from_block(
            clean_rows=clean_rows,
            subject_id=number,
            start=start,
            end=end,
            teacher_column=teacher_column,
        )

        subjects.append(subject)

    return subjects


# =========================
# Конвертация файла
# =========================

def excel_to_json_dict(xls_path: Path) -> dict[str, Any]:
    df = read_excel_file(xls_path)
    clean_rows = prepare_rows(df)

    if not clean_rows:
        return {}

    first_row = clean_rows[0]
    first_value = first_row[list(first_row.keys())[0]]

    return {
        "meta": parse_header(first_value),
        "subjects": build_subjects(clean_rows),
    }


# =========================
# Сохранение
# =========================

def save_json(data: dict[str, Any], src: Path) -> None:
    rel = src.relative_to(ROOT)
    out_path = (OUT_ROOT / rel).with_suffix(".json")

    out_path.parent.mkdir(parents=True, exist_ok=True)

    with open(out_path, "w", encoding="utf-8") as file:
        json.dump(data, file, ensure_ascii=False, indent=2)


def main() -> None:
    excel_files = list(ROOT.rglob("*.xls")) + list(ROOT.rglob("*.xlsx"))

    print(f"Найдено файлов: {len(excel_files)}")

    for src in excel_files:
        try:
            result = excel_to_json_dict(src)
            save_json(result, src)

            print(f"✅ {src}")

        except Exception as error:
            print(f"❌ Ошибка обработки файла: {src}")
            print(f"   Причина: {error}")


if __name__ == "__main__":
    main()