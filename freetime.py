from __future__ import annotations

import re
import tkinter as tk
import unicodedata
from collections import defaultdict
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from zipfile import BadZipFile

import pymupdf
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException


DAYS = ("월", "화", "수", "목", "금", "토")
PERIODS = range(16)
TEMPLATE_HEADERS = ("과목명", "분반", "요일", "시작교시", "종료교시")
OFFERING_HEADERS = ("교과목코드", "교과목명", "반", "요일/교시")
DAY_PERIOD_PATTERN = re.compile(r"([월화수목금토])\s*(\d{1,2})")


@dataclass(frozen=True)
class Meeting:
    course: str
    section: str
    day: str
    start_period: int
    end_period: int
    course_code: str = ""


@dataclass(frozen=True)
class Section:
    course: str
    name: str
    meetings: tuple[Meeting, ...]
    course_code: str = ""
    course_category: str = ""


@dataclass(frozen=True)
class ScheduleResult:
    meetings: tuple[Meeting, ...]
    sections: tuple[Section, ...]
    preferred_day_free: bool


def _normalize_course_code(value: object) -> str:
    if isinstance(value, bool) or value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    code = str(value).strip()
    return code.zfill(7) if code.isdigit() else code


def _normalize_course_name(value: str) -> str:
    normalized = unicodedata.normalize("NFKC", value).casefold()
    return re.sub(r"[^a-z0-9\uac00-\ud7a3]", "", normalized)


def _is_liberal_arts_section(section: Section) -> bool:
    return _normalize_course_name(section.course_category).startswith(
        _normalize_course_name("교양")
    )


_CURRICULUM_COURSE_ALIASES = {
    "전기전기실험": "전기전자실험",
}


def _period_number(value: object, row_number: int, column_name: str) -> int:
    if isinstance(value, bool):
        raise ValueError(f"{row_number}행의 {column_name} 값이 올바르지 않습니다.")
    if isinstance(value, int):
        period = value
    elif isinstance(value, float) and value.is_integer():
        period = int(value)
    else:
        match = re.fullmatch(r"\s*(\d+)\s*(?:교시)?\s*", str(value or ""))
        if not match:
            raise ValueError(f"{row_number}행의 {column_name} 값이 올바르지 않습니다.")
        period = int(match.group(1))

    if period not in PERIODS:
        raise ValueError(f"{row_number}행의 {column_name}은 0~15 사이여야 합니다.")
    return period


def _meetings_from_schedule(
    course: str, course_code: str, section: str, schedule: object, row_number: int
) -> list[Meeting]:
    periods_by_day: dict[str, set[int]] = defaultdict(set)
    for day, period_text in DAY_PERIOD_PATTERN.findall(str(schedule or "")):
        period = int(period_text)
        if period not in PERIODS:
            raise ValueError(
                f"{row_number}행의 요일/교시에 0~15 범위를 벗어난 교시가 있습니다."
            )
        periods_by_day[day].add(period)

    meetings: list[Meeting] = []
    for day in DAYS:
        periods = sorted(periods_by_day[day])
        if not periods:
            continue
        start = previous = periods[0]
        for period in periods[1:]:
            if period != previous + 1:
                meetings.append(
                    Meeting(course, section, day, start, previous, course_code)
                )
                start = period
            previous = period
        meetings.append(Meeting(course, section, day, start, previous, course_code))
    return meetings


def _build_options(
    grouped: dict[tuple[str, str, str], list[Meeting]],
    course_categories: dict[tuple[str, str, str], str] | None = None,
) -> dict[str, list[Section]]:
    options: dict[str, list[Section]] = defaultdict(list)
    for (course, course_code, section_name), raw_meetings in grouped.items():
        ordered_meetings = tuple(
            sorted(
                set(raw_meetings),
                key=lambda meeting: (
                    DAYS.index(meeting.day),
                    meeting.start_period,
                    meeting.end_period,
                ),
            )
        )
        for index, meeting in enumerate(ordered_meetings):
            for other in ordered_meetings[index + 1:]:
                if other.day != meeting.day:
                    break
                if other.start_period <= meeting.end_period:
                    raise ValueError(
                        f"{course} {section_name} 분반 안에 서로 겹치는 수업 시간이 있습니다."
                    )
        options[_normalize_course_name(course)].append(
            Section(
                course,
                section_name,
                ordered_meetings,
                course_code,
                (course_categories or {}).get((course, course_code, section_name), ""),
            )
        )
    return dict(options)


def read_course_options(
    file_path: str | Path, preferred_major: str | None = None
) -> dict[str, list[Section]]:
    """Read course offerings, preferring matching-major options for duplicate titles."""
    path = Path(file_path)
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("엑셀 .xlsx 또는 .xlsm 파일을 선택해 주세요.")

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        for worksheet in workbook.worksheets:
            header = next(
                worksheet.iter_rows(min_row=1, max_row=1, values_only=True), ()
            )
            normalized = [
                str(value).strip() if value is not None else "" for value in header
            ]
            if all(name in normalized for name in TEMPLATE_HEADERS):
                columns = {
                    name: normalized.index(name) for name in TEMPLATE_HEADERS
                }
                grouped: dict[tuple[str, str, str], list[Meeting]] = defaultdict(list)
                for row_number, values in enumerate(
                    worksheet.iter_rows(min_row=2, values_only=True), start=2
                ):
                    if not any(
                        value is not None and str(value).strip() for value in values
                    ):
                        continue

                    def cell(column_name: str) -> object:
                        index = columns[column_name]
                        return values[index] if index < len(values) else None

                    course_value = cell("과목명")
                    section_value = cell("분반")
                    day_value = cell("요일")
                    if any(
                        value is None or not str(value).strip()
                        for value in (course_value, section_value, day_value)
                    ):
                        raise ValueError(
                            f"{row_number}행에 과목명, 분반, 요일을 모두 입력해 주세요."
                        )

                    course = str(course_value).strip()
                    section = str(section_value).strip()
                    day = str(day_value).strip().replace("요일", "")
                    if day not in DAYS:
                        raise ValueError(
                            f"{row_number}행의 요일은 월~토 중 하나여야 합니다."
                        )
                    start = _period_number(cell("시작교시"), row_number, "시작교시")
                    end = _period_number(cell("종료교시"), row_number, "종료교시")
                    if end < start:
                        raise ValueError(
                            f"{row_number}행의 종료교시는 시작교시보다 빠를 수 없습니다."
                        )

                    key = (course, "", section)
                    grouped[key].append(Meeting(course, section, day, start, end))

                if not grouped:
                    raise ValueError("엑셀 파일에 읽을 수 있는 수업 분반이 없습니다.")
                return _build_options(grouped)

            if all(name in normalized for name in OFFERING_HEADERS):
                columns = {
                    name: normalized.index(name) for name in OFFERING_HEADERS
                }
                grouped = defaultdict(list)
                departments: dict[tuple[str, str, str], str] = {}
                course_categories: dict[tuple[str, str, str], str] = {}
                department_columns = [
                    normalized.index(name)
                    for name in ("개설학과", "주관학과")
                    if name in normalized
                ]
                category_index = (
                    normalized.index("이수구분")
                    if "이수구분" in normalized
                    else None
                )
                for row_number, values in enumerate(
                    worksheet.iter_rows(min_row=2, values_only=True), start=2
                ):
                    code_index = columns["교과목코드"]
                    name_index = columns["교과목명"]
                    section_index = columns["반"]
                    schedule_index = columns["요일/교시"]
                    code_value = values[code_index] if code_index < len(values) else None
                    name_value = values[name_index] if name_index < len(values) else None
                    section_value = (
                        values[section_index] if section_index < len(values) else None
                    )
                    if code_value is None and name_value is None:
                        continue
                    if name_value is None or section_value is None:
                        raise ValueError(
                            f"{row_number}행에 교과목명 또는 분반 정보가 없습니다."
                        )

                    course_code = _normalize_course_code(code_value)
                    course = str(name_value).strip()
                    section = str(section_value).strip()
                    key = (course, course_code, section)
                    grouped.setdefault(key, [])
                    departments[key] = " ".join(
                        str(values[index]).strip()
                        for index in department_columns
                        if index < len(values) and values[index] is not None
                    )
                    category_value = (
                        values[category_index]
                        if category_index is not None and category_index < len(values)
                        else None
                    )
                    course_categories[key] = (
                        str(category_value).strip()
                        if category_value is not None
                        else ""
                    )
                    schedule = (
                        values[schedule_index]
                        if schedule_index < len(values)
                        else None
                    )
                    grouped[key].extend(
                        _meetings_from_schedule(
                            course, course_code, section, schedule, row_number
                        )
                    )
                preferred_major_key = _normalize_course_name(preferred_major or "")
                if preferred_major_key:
                    matching_major_groups = {
                        key
                        for key, department in departments.items()
                        if preferred_major_key in _normalize_course_name(department)
                    }
                    matching_major_courses = {
                        _normalize_course_name(key[0])
                        for key in matching_major_groups
                    }
                    grouped = {
                        key: meetings
                        for key, meetings in grouped.items()
                        if (
                            _normalize_course_name(key[0])
                            not in matching_major_courses
                            or key in matching_major_groups
                        )
                    }
                if not grouped:
                    raise ValueError("개설강좌 파일에 읽을 수 있는 수업이 없습니다.")
                return _build_options(grouped, course_categories)

        raise ValueError(
            "엑셀에서 입력 형식에 맞는 열 제목을 찾지 못했습니다. "
            "개설강좌 파일 또는 입력 양식을 선택해 주세요."
        )
    finally:
        workbook.close()


def read_curriculum_major_name(file_path: str | Path) -> str:
    """Read the major name from the curriculum PDF title."""
    path = Path(file_path)
    if path.suffix.lower() != ".pdf":
        raise ValueError("교육과정 파일은 PDF를 선택해 주세요.")

    document = pymupdf.open(path)
    try:
        if document.needs_pass:
            raise ValueError("암호가 설정된 PDF는 읽을 수 없습니다.")
        if not len(document):
            raise ValueError("교육과정 PDF에 읽을 페이지가 없습니다.")

        for line in document[0].get_text().splitlines():
            if "교육과정" in line:
                major_name = line.split("교육과정", 1)[0].strip()
                if major_name:
                    return major_name
        raise ValueError("교육과정 PDF에서 전공명을 읽지 못했습니다.")
    finally:
        document.close()


def read_curriculum_course_names(
    file_path: str | Path, grade: int, semester: int
) -> dict[str, str]:
    """Read courses with credits in the selected curriculum year and semester."""
    if grade not in range(1, 5):
        raise ValueError("학년은 1~4 사이여야 합니다.")
    if semester not in (1, 2):
        raise ValueError("학기는 1 또는 2여야 합니다.")

    path = Path(file_path)
    if path.suffix.lower() != ".pdf":
        raise ValueError("교육과정 파일은 PDF를 선택해 주세요.")

    document = pymupdf.open(path)
    try:
        if document.needs_pass:
            raise ValueError("암호가 설정된 PDF는 읽을 수 없습니다.")

        course_names: dict[str, str] = {}
        found_semester_column = False
        for page_number, page in enumerate(document, start=1):
            words = page.get_text("words")
            grade_header = next(
                (
                    word
                    for word in words
                    if _normalize_course_name(word[4])
                    == _normalize_course_name(f"{grade}학년")
                ),
                None,
            )
            if grade_header is None:
                continue

            grade_center = (grade_header[0] + grade_header[2]) / 2
            semester_headers = [
                word
                for word in words
                if _normalize_course_name(word[4])
                == _normalize_course_name(str(semester))
                and grade_header[3] <= word[1] <= grade_header[3] + 24
                and abs((word[0] + word[2]) / 2 - grade_center)
                <= grade_header[2] - grade_header[0]
            ]
            if not semester_headers:
                continue
            semester_header = min(
                semester_headers,
                key=lambda word: abs((word[0] + word[2]) / 2 - grade_center),
            )
            semester_center = (semester_header[0] + semester_header[2]) / 2
            found_semester_column = True

            title_header = next(
                (
                    word
                    for word in words
                    if _normalize_course_name(word[4]) == _normalize_course_name("과목명")
                ),
                None,
            )
            if title_header is None:
                raise ValueError(
                    f"PDF {page_number}쪽에서 과목명 열을 찾을 수 없습니다."
                )

            title_center = (title_header[0] + title_header[2]) / 2
            vertical_boundaries = set()
            for drawing in page.get_drawings():
                for item in drawing.get("items", ()):
                    if item[0] == "l":
                        start, end = item[1], item[2]
                        if abs(start.x - end.x) < 0.1 and abs(start.y - end.y) > 100:
                            vertical_boundaries.add((start.x + end.x) / 2)
            left_boundaries = [
                boundary for boundary in vertical_boundaries if boundary < title_center
            ]
            right_boundaries = [
                boundary for boundary in vertical_boundaries if boundary > title_center
            ]
            if not left_boundaries or not right_boundaries:
                raise ValueError(
                    f"PDF {page_number}쪽에서 과목명 표의 경계를 찾을 수 없습니다."
                )
            title_left = max(left_boundaries)
            title_right = min(right_boundaries)
            semester_left_boundaries = [
                boundary
                for boundary in vertical_boundaries
                if boundary < semester_center
            ]
            semester_right_boundaries = [
                boundary
                for boundary in vertical_boundaries
                if boundary > semester_center
            ]
            if not semester_left_boundaries or not semester_right_boundaries:
                raise ValueError(
                    f"PDF {page_number}쪽에서 {grade}학년 {semester}학기 열의 경계를 찾을 수 없습니다."
                )
            semester_left = max(semester_left_boundaries)
            semester_right = min(semester_right_boundaries)

            for word in words:
                x0, y0, x1, y1 = word[:4]
                center_x = (x0 + x1) / 2
                center_y = (y0 + y1) / 2
                if not (
                    semester_left < center_x < semester_right
                    and center_y > semester_header[3]
                ):
                    continue
                title_words = sorted(
                    (
                        candidate
                        for candidate in words
                        if title_left
                        <= (candidate[0] + candidate[2]) / 2
                        <= title_right
                        and abs(
                            (candidate[1] + candidate[3]) / 2 - center_y
                        )
                        < 2.5
                    ),
                    key=lambda candidate: candidate[0],
                )
                title = " ".join(candidate[4] for candidate in title_words).strip()
                normalized_title = _normalize_course_name(title)
                normalized_title = _CURRICULUM_COURSE_ALIASES.get(
                    normalized_title, normalized_title
                )
                if (
                    not normalized_title
                    or normalized_title in {"소계", "전공합계", "편성합계"}
                    or "필수이수" in normalized_title
                ):
                    continue
                course_names.setdefault(normalized_title, title)

        if not found_semester_column:
            raise ValueError(
                f"PDF에서 {grade}학년 {semester}학기 열을 찾을 수 없습니다."
            )
        if not course_names:
            raise ValueError(
                f"{grade}학년 {semester}학기 열에서 과목명을 읽지 못했습니다. "
                "PDF가 텍스트를 포함하는지 확인해 주세요."
            )
        return course_names
    finally:
        document.close()


def build_schedule(
    course_options: dict[str, list[Section]], preferred_free_day: str
) -> ScheduleResult | None:
    """Choose one non-overlapping section per selected course."""
    if preferred_free_day not in DAYS:
        raise ValueError("공강 희망 요일은 월~토 중 하나여야 합니다.")
    if not course_options or any(not sections for sections in course_options.values()):
        raise ValueError("시간표를 만들 과목과 분반 정보가 필요합니다.")

    courses = sorted(
        course_options.items(),
        key=lambda item: (len(item[1]), item[0]),
    )
    minimum_preferred_periods = [
        min(
            sum(
                meeting.end_period - meeting.start_period + 1
                for meeting in section.meetings
                if meeting.day == preferred_free_day
            )
            for section in sections
        )
        for _, sections in courses
    ]
    occupied = {day: set() for day in DAYS}
    selected: list[Section] = []
    best_sections: tuple[Section, ...] | None = None
    best_preferred_period_count: int | None = None

    def visit(course_index: int) -> None:
        nonlocal best_sections, best_preferred_period_count
        current_preferred_count = len(occupied[preferred_free_day])
        if best_preferred_period_count is not None:
            lower_bound = current_preferred_count + sum(
                minimum_preferred_periods[course_index:]
            )
            if lower_bound >= best_preferred_period_count:
                return
        if course_index == len(courses):
            best_sections = tuple(selected)
            best_preferred_period_count = current_preferred_count
            return

        _, sections = courses[course_index]
        ordered_sections = sorted(
            sections,
            key=lambda section: (
                sum(
                    meeting.end_period - meeting.start_period + 1
                    for meeting in section.meetings
                    if meeting.day == preferred_free_day
                ),
                tuple(
                    (DAYS.index(meeting.day), meeting.start_period, meeting.end_period)
                    for meeting in section.meetings
                ),
                section.name,
            ),
        )

        for section in ordered_sections:
            if any(
                any(
                    period in occupied[meeting.day]
                    for period in range(meeting.start_period, meeting.end_period + 1)
                )
                for meeting in section.meetings
            ):
                continue

            for meeting in section.meetings:
                occupied[meeting.day].update(
                    range(meeting.start_period, meeting.end_period + 1)
                )
            selected.append(section)
            visit(course_index + 1)
            selected.pop()
            for meeting in section.meetings:
                occupied[meeting.day].difference_update(
                    range(meeting.start_period, meeting.end_period + 1)
                )

    visit(0)
    if best_sections is None:
        return None

    sections = tuple(
        sorted(best_sections, key=lambda section: (section.course, section.course_code))
    )
    meetings = tuple(
        sorted(
            (meeting for section in sections for meeting in section.meetings),
            key=lambda meeting: (
                DAYS.index(meeting.day),
                meeting.start_period,
                meeting.course,
            ),
        )
    )
    return ScheduleResult(
        meetings=meetings,
        sections=sections,
        preferred_day_free=not any(
            meeting.day == preferred_free_day for meeting in meetings
        ),
    )


def _timetable_rows(result: ScheduleResult) -> list[list[str]]:
    rows = []
    for period in PERIODS:
        row = [f"{period}교시"]
        for day in DAYS:
            matching = [
                f"{meeting.course} ({meeting.section})"
                for meeting in result.meetings
                if meeting.day == day
                and meeting.start_period <= period <= meeting.end_period
            ]
            row.append("\n".join(matching))
        rows.append(row)
    return rows


def save_schedule(
    file_path: str | Path,
    result: ScheduleResult,
    preferred_free_day: str,
    curriculum_course_names: set[str] | None = None,
) -> None:
    curriculum_course_names = curriculum_course_names or set()
    workbook = Workbook()
    timetable = workbook.active
    timetable.title = "시간표"
    timetable.append(["교시 / 요일", *DAYS])
    for cell in timetable[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2563EB")
        cell.alignment = Alignment(horizontal="center")

    for row in _timetable_rows(result):
        timetable.append(row)

    timetable.freeze_panes = "B2"
    timetable.column_dimensions["A"].width = 17
    for column in range(2, len(DAYS) + 2):
        timetable.column_dimensions[get_column_letter(column)].width = 24
    for row in timetable.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )
    for row in range(2, len(PERIODS) + 2):
        timetable.row_dimensions[row].height = 30

    details = workbook.create_sheet("배정 결과")
    details.append(["희망 공강 요일", f"{preferred_free_day}요일"])
    details.append(
        [
            "결과",
            "공강 가능" if result.preferred_day_free else "공강 불가 - 해당 요일 수업을 최소화한 시간표",
        ]
    )
    details.append([])
    details.append(
        [
            "과목명",
            "교과목코드",
            "분반",
            "요일",
            "시작교시",
            "종료교시",
            "교육과정 대상 과목",
        ]
    )
    for cell in details[4]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2563EB")

    for section in result.sections:
        course_meetings = section.meetings
        if not course_meetings:
            course_meetings = (
                Meeting(section.course, section.name, "", 0, 0, section.course_code),
            )
        for meeting in course_meetings:
            details.append(
                [
                    section.course,
                    section.course_code,
                    section.name,
                    f"{meeting.day}요일" if meeting.day else "시간 미표기",
                    meeting.start_period if meeting.day else "",
                    meeting.end_period if meeting.day else "",
                    "대상"
                    if _normalize_course_name(section.course)
                    in curriculum_course_names
                    else "",
                ]
            )
    details.freeze_panes = "A5"
    for column, width in zip(
        ("A", "B", "C", "D", "E", "F", "G"),
        (28, 16, 12, 14, 14, 14, 18),
    ):
        details.column_dimensions[column].width = width

    workbook.save(file_path)


class FreeTimeApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("시간표 만들기")
        self.root.minsize(900, 650)
        self.offering_path = tk.StringVar()
        self.curriculum_path = tk.StringVar()
        self.curriculum_grade = tk.StringVar()
        self.curriculum_semester = tk.StringVar()
        self.preferred_day = tk.StringVar(value=DAYS[0])
        self.search_text = tk.StringVar()
        self.status_text = tk.StringVar(value="개설강좌 파일을 불러오세요.")
        self.show_all_courses = tk.BooleanVar(value=False)
        self.show_liberal_arts_only = tk.BooleanVar(value=False)
        self.course_options: dict[str, list[Section]] = {}
        self.curriculum_course_names: dict[str, str] = {}
        self.curriculum_match_keys: set[str] = set()
        self.course_labels: dict[str, str] = {}
        self.loaded_curriculum_selection: tuple[int, int] | None = None
        self.available_keys: list[str] = []
        self.selected_keys: list[str] = []
        self.selected_course_options: dict[str, list[Section]] = {}

        container = ttk.Frame(root, padding=16)
        container.pack(fill="both", expand=True)
        ttk.Label(
            container,
            text="시간표 만들기",
            font=("Malgun Gothic", 16, "bold"),
        ).pack(anchor="w", pady=(0, 8))
        ttk.Label(
            container,
            text=(
                "개설강좌 파일에서 과목을 직접 골라 분반을 자동 배정합니다. "
                "교육과정 PDF에서 선택한 학년·학기의 과목을 우선 보여줍니다."
            ),
            wraplength=850,
        ).pack(anchor="w", pady=(0, 12))

        self._file_row(
            container,
            "개설강좌 파일:",
            self.offering_path,
            self.choose_offering_file,
        )
        self._file_row(
            container,
            "교육과정 PDF:",
            self.curriculum_path,
            self.choose_curriculum_file,
        )
        curriculum_selection = ttk.Frame(container)
        curriculum_selection.pack(anchor="w", pady=(8, 0))
        ttk.Label(curriculum_selection, text="교육과정 학년:").pack(side="left")
        ttk.Combobox(
            curriculum_selection,
            textvariable=self.curriculum_grade,
            values=tuple(str(grade) for grade in range(1, 5)),
            state="readonly",
            width=5,
        ).pack(side="left", padx=(8, 16))
        ttk.Label(curriculum_selection, text="학기:").pack(side="left")
        ttk.Combobox(
            curriculum_selection,
            textvariable=self.curriculum_semester,
            values=("1", "2"),
            state="readonly",
            width=5,
        ).pack(side="left", padx=(8, 0))
        ttk.Button(
            container, text="파일 읽고 과목 목록 불러오기", command=self.load_courses
        ).pack(anchor="e", pady=(8, 8))

        search_row = ttk.Frame(container)
        search_row.pack(fill="x", pady=(0, 6))
        ttk.Label(search_row, text="과목 검색:").pack(side="left")
        search_entry = ttk.Entry(search_row, textvariable=self.search_text)
        search_entry.pack(side="left", fill="x", expand=True, padx=(8, 0))
        self.search_text.trace_add("write", self._on_search_changed)
        ttk.Checkbutton(
            search_row,
            text="전체 개설 과목 보기",
            variable=self.show_all_courses,
            command=self._refresh_available,
        ).pack(side="right", padx=(8, 0))
        self.liberal_arts_checkbutton = ttk.Checkbutton(
            search_row,
            text="교양과목만 보기",
            variable=self.show_liberal_arts_only,
            command=self._refresh_available,
        )
        self.liberal_arts_checkbutton.state(["disabled"])
        self.liberal_arts_checkbutton.pack(side="right", padx=(8, 0))

        lists = ttk.Frame(container)
        lists.pack(fill="both", expand=True)
        available_frame = ttk.LabelFrame(lists, text="개설 과목")
        available_frame.pack(side="left", fill="both", expand=True)
        selected_frame = ttk.LabelFrame(lists, text="시간표에 넣을 과목")
        selected_frame.pack(side="right", fill="both", expand=True)

        self.available_listbox = self._listbox(available_frame)
        buttons = ttk.Frame(lists, padding=10)
        buttons.pack(side="left", fill="y")
        ttk.Button(
            buttons, text="추가 →", command=self.add_selected_courses
        ).pack(pady=(70, 8))
        ttk.Button(
            buttons, text="← 제거", command=self.remove_selected_courses
        ).pack()
        self.selected_listbox = self._listbox(selected_frame)

        bottom = ttk.Frame(container)
        bottom.pack(fill="x", pady=(12, 0))
        ttk.Label(bottom, text="비우고 싶은 요일:").pack(side="left")
        ttk.Combobox(
            bottom,
            textvariable=self.preferred_day,
            values=DAYS,
            state="readonly",
            width=7,
        ).pack(side="left", padx=(8, 16))
        ttk.Label(bottom, textvariable=self.status_text).pack(
            side="left", fill="x", expand=True
        )
        ttk.Button(
            bottom, text="시간표 만들기", command=self.generate_schedule
        ).pack(side="right")

    @staticmethod
    def _listbox(parent: ttk.LabelFrame) -> tk.Listbox:
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True, padx=6, pady=6)
        listbox = tk.Listbox(
            frame, selectmode=tk.EXTENDED, exportselection=False, height=16
        )
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=listbox.yview)
        listbox.configure(yscrollcommand=scrollbar.set)
        listbox.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        return listbox

    @staticmethod
    def _file_row(
        parent: ttk.Frame,
        label: str,
        variable: tk.StringVar,
        command,
    ) -> None:
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=3)
        ttk.Label(row, text=label, width=17).pack(side="left")
        ttk.Entry(row, textvariable=variable).pack(
            side="left", fill="x", expand=True
        )
        ttk.Button(row, text="찾아보기", command=command).pack(
            side="left", padx=(8, 0)
        )

    def choose_offering_file(self) -> None:
        path = filedialog.askopenfilename(
            title="개설강좌 엑셀 파일 선택",
            filetypes=(("Excel 파일", "*.xlsx *.xlsm"),),
        )
        if path:
            self.offering_path.set(path)

    def choose_curriculum_file(self) -> None:
        path = filedialog.askopenfilename(
            title="교육과정 PDF 선택",
            filetypes=(("PDF 파일", "*.pdf"),),
        )
        if path:
            self.curriculum_path.set(path)

    def load_courses(self) -> None:
        grade_text = self.curriculum_grade.get()
        semester_text = self.curriculum_semester.get()
        if not grade_text or not semester_text:
            messagebox.showerror("선택 필요", "교육과정 학년과 학기를 선택해 주세요.")
            return
        grade = int(grade_text)
        semester = int(semester_text)

        offering_path = self.offering_path.get().strip()
        if not offering_path:
            messagebox.showerror("파일 필요", "개설강좌 엑셀 파일을 선택해 주세요.")
            return
        curriculum_path = self.curriculum_path.get().strip()
        if not curriculum_path:
            messagebox.showerror("파일 필요", "교육과정 PDF를 선택해 주세요.")
            return

        try:
            curriculum_major = read_curriculum_major_name(curriculum_path)
            options = read_course_options(offering_path, curriculum_major)
            curriculum_course_names = read_curriculum_course_names(
                curriculum_path, grade, semester
            )
        except (
            OSError,
            ValueError,
            BadZipFile,
            InvalidFileException,
            pymupdf.FileDataError,
        ) as error:
            messagebox.showerror("파일 읽기 실패", str(error))
            return

        self.course_options = options
        self.curriculum_course_names = curriculum_course_names
        self.loaded_curriculum_selection = (grade, semester)
        self.selected_keys.clear()
        self.selected_course_options.clear()
        self.course_labels = {}
        offered_names = set()
        offered_name_labels: dict[str, str] = {}
        self.curriculum_match_keys = set()
        for key, sections in options.items():
            section = sections[0]
            normalized_name = _normalize_course_name(section.course)
            offered_names.add(normalized_name)
            label = f"{section.course} ({len(sections)}개 분반)"
            if normalized_name in curriculum_course_names:
                label += " · 교육과정 대상"
                self.curriculum_match_keys.add(key)
            self.course_labels[key] = label
            offered_name_labels.setdefault(normalized_name, label)

        has_course_categories = any(
            section.course_category
            for sections in options.values()
            for section in sections
        )
        if has_course_categories:
            self.liberal_arts_checkbutton.state(["!disabled"])
        else:
            self.show_liberal_arts_only.set(False)
            self.liberal_arts_checkbutton.state(["disabled"])

        self.show_all_courses.set(not self.curriculum_match_keys)
        self._refresh_available()
        self._refresh_selected()
        unmatched = [
            title
            for name, title in curriculum_course_names.items()
            if name not in offered_names
        ]
        category_note = (
            ""
            if has_course_categories
            else " · 교양 분류 정보 없음"
        )
        self.status_text.set(
            f"{grade}학년 {semester}학기 과목 {len(curriculum_course_names)}개 · "
            f"개설강좌 일치 {len(self.curriculum_match_keys)}개 · "
            f"미일치 {len(unmatched)}개{category_note}"
        )
        if unmatched:
            suggestions = []
            for name, title in list(curriculum_course_names.items()):
                if name in offered_names:
                    continue
                closest = max(
                    (
                        (
                            SequenceMatcher(None, name, candidate).ratio(),
                            offered_name_labels[candidate],
                        )
                        for candidate in offered_name_labels
                    ),
                    default=(0.0, ""),
                )
                if closest[0] >= 0.75:
                    suggestions.append(f"{title} → 비슷한 과목: {closest[1]}")
                else:
                    suggestions.append(title)
            sample = "\n".join(suggestions[:5])
            if len(suggestions) > 5:
                sample += "\n..."
            messagebox.showwarning(
                "일부 과목을 찾지 못함",
                "선택한 학년·학기의 과목 중 개설강좌 파일에서 찾지 못한 과목이 있습니다.\n"
                f"{sample}\n필요하면 전체 개설 과목 보기에서 유사 과목을 직접 선택하세요.",
            )

    def _refresh_available(self) -> None:
        query = self.search_text.get().strip().casefold()
        self.available_listbox.delete(0, tk.END)
        self.available_keys = []
        for key in sorted(self.course_options, key=lambda item: self.course_labels[item]):
            if key in self.selected_keys:
                continue
            if not self.show_all_courses.get() and key not in self.curriculum_match_keys:
                continue
            sections = self._sections_for_course(key)
            if not sections:
                continue
            label = self._course_label(key, sections)
            if query and query not in label.casefold():
                continue
            self.available_keys.append(key)
            self.available_listbox.insert(tk.END, label)

    def _sections_for_course(self, key: str) -> list[Section]:
        sections = self.course_options[key]
        if self.show_liberal_arts_only.get():
            return [
                section for section in sections if _is_liberal_arts_section(section)
            ]
        return sections

    def _course_label(self, key: str, sections: list[Section]) -> str:
        label = f"{sections[0].course} ({len(sections)}개 분반)"
        if key in self.curriculum_match_keys:
            label += " · 교육과정 대상"
        return label

    def _on_search_changed(self, *trace_info: str) -> None:
        if trace_info and trace_info[-1] == "write":
            self._refresh_available()

    def _refresh_selected(self) -> None:
        self.selected_listbox.delete(0, tk.END)
        for key in self.selected_keys:
            self.selected_listbox.insert(
                tk.END, self._course_label(key, self.selected_course_options[key])
            )

    def add_selected_courses(self) -> None:
        for index in self.available_listbox.curselection():
            key = self.available_keys[index]
            sections = self._sections_for_course(key)
            if key not in self.selected_keys and sections:
                self.selected_keys.append(key)
                self.selected_course_options[key] = list(sections)
        self._refresh_available()
        self._refresh_selected()

    def remove_selected_courses(self) -> None:
        indices = set(self.selected_listbox.curselection())
        self.selected_keys = [
            key for index, key in enumerate(self.selected_keys) if index not in indices
        ]
        self.selected_course_options = {
            key: self.selected_course_options[key] for key in self.selected_keys
        }
        self._refresh_available()
        self._refresh_selected()

    def show_schedule_preview(self, result: ScheduleResult) -> None:
        preferred_day = self.preferred_day.get()
        curriculum_course_names = set(self.curriculum_course_names)
        source_path = Path(self.offering_path.get())
        preview = tk.Toplevel(self.root)
        preview.title("시간표 미리보기")
        preview.geometry("1100x720")
        preview.minsize(900, 620)
        preview.transient(self.root)
        preview.grab_set()

        container = ttk.Frame(preview, padding=16)
        container.pack(fill="both", expand=True)
        ttk.Label(
            container,
            text="엑셀 저장 전 시간표를 확인해 주세요.",
            font=("Malgun Gothic", 13, "bold"),
        ).pack(anchor="w", pady=(0, 6))
        status_text = (
            f"{preferred_day}요일 공강 가능"
            if result.preferred_day_free
            else f"{preferred_day}요일 공강 불가 - 해당 요일 수업을 최소화했습니다."
        )
        ttk.Label(
            container,
            text=status_text,
            foreground="#166534" if result.preferred_day_free else "#B91C1C",
        ).pack(anchor="w", pady=(0, 8))

        timetable_frame = ttk.LabelFrame(container, text="주간 시간표")
        timetable_frame.pack(fill="both", expand=True, pady=(0, 8))
        columns = ("period", *DAYS)
        timetable = ttk.Treeview(
            timetable_frame, columns=columns, show="headings", height=len(PERIODS)
        )
        timetable.heading("period", text="교시")
        timetable.column("period", width=75, anchor="center", stretch=False)
        for day in DAYS:
            timetable.heading(day, text=day)
            timetable.column(day, width=145, anchor="center")
        for row in _timetable_rows(result):
            timetable.insert("", tk.END, values=row)
        scrollbar = ttk.Scrollbar(
            timetable_frame, orient="vertical", command=timetable.yview
        )
        timetable.configure(yscrollcommand=scrollbar.set)
        timetable.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        details_frame = ttk.LabelFrame(container, text="배정 분반")
        details_frame.pack(fill="x", pady=(0, 8))
        details_columns = ("course", "code", "section", "schedule")
        details = ttk.Treeview(
            details_frame,
            columns=details_columns,
            show="headings",
            height=min(6, max(1, len(result.sections))),
        )
        for column, heading, width in (
            ("course", "과목명", 250),
            ("code", "교과목코드", 120),
            ("section", "분반", 80),
            ("schedule", "수업시간", 360),
        ):
            details.heading(column, text=heading)
            details.column(column, width=width, anchor="center")
        for section in result.sections:
            meeting_labels = []
            for meeting in section.meetings:
                periods = (
                    str(meeting.start_period)
                    if meeting.start_period == meeting.end_period
                    else f"{meeting.start_period}~{meeting.end_period}"
                )
                meeting_labels.append(f"{meeting.day} {periods}교시")
            details.insert(
                "",
                tk.END,
                values=(
                    section.course,
                    section.course_code or "-",
                    section.name,
                    ", ".join(meeting_labels) or "시간 미표기",
                ),
            )
        details_scrollbar = ttk.Scrollbar(
            details_frame, orient="vertical", command=details.yview
        )
        details.configure(yscrollcommand=details_scrollbar.set)
        details.pack(side="left", fill="x", expand=True, padx=2, pady=2)
        details_scrollbar.pack(side="right", fill="y")

        buttons = ttk.Frame(container)
        buttons.pack(fill="x", pady=(4, 0))
        ttk.Button(buttons, text="닫기", command=preview.destroy).pack(side="right")
        ttk.Button(
            buttons,
            text="엑셀로 저장",
            command=lambda: self.save_preview_schedule(
                preview,
                result,
                preferred_day,
                curriculum_course_names,
                source_path,
            ),
        ).pack(side="right", padx=(0, 8))
        preview.focus_set()

    def save_preview_schedule(
        self,
        preview: tk.Toplevel,
        result: ScheduleResult,
        preferred_day: str,
        curriculum_course_names: set[str],
        source_path: Path,
    ) -> None:
        destination = filedialog.asksaveasfilename(
            parent=preview,
            title="완성된 시간표 저장",
            defaultextension=".xlsx",
            initialfile=f"{source_path.stem}_시간표.xlsx",
            filetypes=(("Excel 파일", "*.xlsx"),),
        )
        if not destination:
            return
        try:
            save_schedule(
                destination,
                result,
                preferred_day,
                curriculum_course_names,
            )
        except OSError as error:
            messagebox.showerror(
                "저장 실패", f"시간표를 저장하지 못했습니다.\n{error}", parent=preview
            )
            return

        preview.destroy()
        if result.preferred_day_free:
            messagebox.showinfo(
                "시간표 생성 완료",
                f"선택한 {len(result.sections)}개 과목의 시간표를 저장했습니다.\n{destination}",
                parent=self.root,
            )
        else:
            messagebox.showwarning(
                "희망 공강 요일 확보 불가",
                f"{preferred_day}요일을 비울 수 없어 해당 요일 수업을 "
                f"최소화한 시간표를 저장했습니다.\n{destination}",
                parent=self.root,
            )

    def generate_schedule(self) -> None:
        if not self.course_options:
            messagebox.showerror("과목 필요", "먼저 개설강좌 파일을 읽어 주세요.")
            return
        grade_text = self.curriculum_grade.get()
        semester_text = self.curriculum_semester.get()
        selected_curriculum = None
        if grade_text and semester_text:
            selected_curriculum = (int(grade_text), int(semester_text))
        if self.loaded_curriculum_selection != selected_curriculum:
            messagebox.showerror(
                "과목 목록 다시 불러오기",
                "교육과정 학년 또는 학기가 변경되었습니다. "
                "파일을 다시 읽고 과목 목록을 불러와 주세요.",
            )
            return
        if not self.selected_keys:
            messagebox.showerror("과목 필요", "시간표에 넣을 과목을 하나 이상 선택해 주세요.")
            return

        selected_options = {
            key: self.selected_course_options[key] for key in self.selected_keys
        }
        try:
            result = build_schedule(selected_options, self.preferred_day.get())
        except ValueError as error:
            messagebox.showerror("시간표 생성 실패", str(error))
            return

        if result is None:
            messagebox.showerror(
                "시간표 생성 실패",
                "선택한 과목들의 수업 시간이 서로 겹치지 않는 분반 조합이 없습니다.\n"
                "과목을 줄이거나 다른 과목을 선택해 주세요.",
            )
            return

        self.show_schedule_preview(result)


def main() -> None:
    root = tk.Tk()
    FreeTimeApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
