import tempfile
import unittest
from pathlib import Path

import pymupdf
from openpyxl import Workbook, load_workbook

from freetime import (
    Meeting,
    Section,
    build_schedule,
    _is_liberal_arts_section,
    _normalize_course_name,
    _timetable_rows,
    read_course_options,
    read_curriculum_course_names,
    read_curriculum_major_name,
    save_schedule,
)


class ScheduleTests(unittest.TestCase):
    def test_timetable_rows_show_the_selected_courses_at_their_periods(self):
        options = {
            "자료구조": [
                Section(
                    "자료구조",
                    "B",
                    (Meeting("자료구조", "B", "화", 1, 2),),
                )
            ],
            "영어": [
                Section("영어", "A", (Meeting("영어", "A", "화", 3, 4),))
            ],
        }

        result = build_schedule(options, "월")

        self.assertIsNotNone(result)
        rows = _timetable_rows(result)
        self.assertEqual(len(rows), 16)
        self.assertEqual(rows[1][2], "자료구조 (B)")
        self.assertEqual(rows[2][2], "자료구조 (B)")
        self.assertEqual(rows[3][2], "영어 (A)")
        self.assertEqual(rows[4][2], "영어 (A)")

    def test_selects_sections_that_keep_preferred_day_free(self):
        options = {
            "자료구조": [
                Section("자료구조", "A", (Meeting("자료구조", "A", "월", 1, 2),)),
                Section("자료구조", "B", (Meeting("자료구조", "B", "화", 1, 2),)),
            ],
            "영어": [
                Section("영어", "A", (Meeting("영어", "A", "화", 3, 4),)),
            ],
        }

        result = build_schedule(options, "월")

        self.assertIsNotNone(result)
        self.assertTrue(result.preferred_day_free)
        self.assertEqual({meeting.course for meeting in result.meetings}, {"자료구조", "영어"})
        self.assertEqual({meeting.day for meeting in result.meetings}, {"화"})

    def test_reports_preferred_day_unavailable_but_keeps_all_courses(self):
        options = {
            "자료구조": [
                Section("자료구조", "A", (Meeting("자료구조", "A", "월", 1, 2),))
            ],
            "영어": [
                Section("영어", "A", (Meeting("영어", "A", "화", 1, 2),))
            ],
        }

        result = build_schedule(options, "월")

        self.assertIsNotNone(result)
        self.assertFalse(result.preferred_day_free)
        self.assertEqual(len(result.meetings), 2)

    def test_returns_no_schedule_when_every_combination_conflicts(self):
        options = {
            "자료구조": [
                Section("자료구조", "A", (Meeting("자료구조", "A", "월", 1, 2),))
            ],
            "영어": [
                Section("영어", "A", (Meeting("영어", "A", "월", 2, 3),))
            ],
        }

        self.assertIsNone(build_schedule(options, "화"))

    def test_reads_multiple_meetings_for_a_section_and_saves_result(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "curriculum.xlsx"
            output = Path(directory) / "schedule.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.append(["과목명", "분반", "요일", "시작교시", "종료교시"])
            worksheet.append(["자료구조", "A", "월요일", 1, 2])
            worksheet.append(["자료구조", "A", "수", "3교시", "4교시"])
            worksheet.append(["자료구조", "B", "화", 5, 6])
            workbook.save(source)

            options = read_course_options(source)
            result = build_schedule(options, "금")
            self.assertIsNotNone(result)
            save_schedule(output, result, "금")

            loaded = load_workbook(output, data_only=True)
            try:
                details = loaded["배정 결과"]
                self.assertEqual(details["A5"].value, "자료구조")
                self.assertEqual(details.max_row, 6)
            finally:
                loaded.close()

    def test_reads_official_offerings_with_zero_and_saturday_periods(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "offerings.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.append(
                ["교과목코드", "교과목명", "반", "", "", "", "", "", "", "요일/교시"]
            )
            worksheet.append(["0000125", "컴퓨터의활용", "01", "", "", "", "", "", "", "월0 월1 토14 토15"])
            worksheet.append(["0000125", "컴퓨터의활용", "02", "", "", "", "", "", "", "화10 화11"])
            worksheet.append(["0000126", "컴퓨터의활용", "03", "", "", "", "", "", "", "수2 수3"])
            worksheet.append(["0000999", "회로이론II", "01", "", "", "", "", "", "", "목1 목2"])
            worksheet.append(["0000998", "회로이론Ⅱ", "02", "", "", "", "", "", "", "금1 금2"])
            workbook.save(source)

            options = read_course_options(source)

        course_key = _normalize_course_name("컴퓨터의활용")
        self.assertIn(course_key, options)
        section_a = next(
            section for section in options[course_key] if section.name == "01"
        )
        self.assertEqual(
            [(meeting.day, meeting.start_period, meeting.end_period)
             for meeting in section_a.meetings],
            [("월", 0, 1), ("토", 14, 15)],
        )
        self.assertEqual(
            {section.course_code for section in options[course_key]},
            {"0000125", "0000126"},
        )
        roman_numeral_key = _normalize_course_name("회로이론Ⅱ")
        self.assertEqual(len(options[roman_numeral_key]), 2)

    def test_reads_course_classification_for_liberal_arts_filter(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "offerings.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.append(
                ["교과목코드", "교과목명", "반", "요일/교시", "이수구분"]
            )
            worksheet.append(["100", "공통강좌", "01", "월1", "교양선택"])
            worksheet.append(["200", "공통강좌", "02", "화1", "전공선택"])
            worksheet.append(["300", "기초교양", "01", "수2", "교양필수"])
            worksheet.append(["400", "일반선택강좌", "01", "목3", "일반선택"])
            workbook.save(source)

            options = read_course_options(source)

        liberal_arts_sections = [
            section
            for sections in options.values()
            for section in sections
            if _is_liberal_arts_section(section)
        ]
        self.assertEqual(
            {section.course for section in liberal_arts_sections},
            {"공통강좌", "기초교양"},
        )
        self.assertEqual(
            {section.course_category for section in liberal_arts_sections},
            {"교양선택", "교양필수"},
        )
        self.assertEqual(
            {section.course_code for section in liberal_arts_sections},
            {"0000100", "0000300"},
        )

    def test_prefers_same_major_when_same_course_name_is_offered_by_other_majors(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "offerings.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.append(
                ["교과목코드", "교과목명", "반", "요일/교시", "개설학과", "주관학과"]
            )
            worksheet.append(
                ["100", "전자회로", "01", "토1 토2 토3", "전기전자응용공학과", "전기전자응용공학과"]
            )
            worksheet.append(
                ["200", "전자회로", "01", "목2 목3 목4", "스마트정보기술공학과", "스마트정보기술공학과"]
            )
            worksheet.append(
                [
                    "300",
                    "전자회로",
                    "01",
                    "수5 수6 수7",
                    "전기전자제어공학부 전기공학전공",
                    "전기전자제어공학부 전기공학전공",
                ]
            )
            worksheet.append(
                [
                    "300",
                    "전자회로",
                    "02",
                    "수6 수7 수8",
                    "전기전자제어공학부 전기공학전공",
                    "전기전자제어공학부 전기공학전공",
                ]
            )
            worksheet.append(
                ["400", "미적분", "01", "토1 토2", "수학과", "수학과"]
            )
            workbook.save(source)

            options = read_course_options(source, "전기공학전공")

        course_key = _normalize_course_name("전자회로")
        self.assertEqual(
            {section.course_code for section in options[course_key]},
            {"0000300"},
        )
        self.assertIn(_normalize_course_name("미적분"), options)
        result = build_schedule({course_key: options[course_key]}, "수")
        self.assertIsNotNone(result)
        self.assertEqual(
            {meeting.day for meeting in result.meetings},
            {"수"},
        )

    def test_filters_curriculum_courses_by_grade_and_semester(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "curriculum.pdf"
            font_path = Path(r"C:\Windows\Fonts\malgun.ttf")
            if not font_path.exists():
                self.skipTest("Korean Windows font is unavailable")

            document = pymupdf.open()
            page = document.new_page(width=400, height=300)
            page.insert_font(fontname="malgun", fontfile=str(font_path))
            page.insert_text(
                (100, 50),
                "전기공학전공 교육과정 편성표",
                fontname="malgun",
                fontsize=8,
            )
            for boundary in (80, 160, 182.5, 205, 227.5, 250):
                page.draw_line(
                    (boundary, 100), (boundary, 290), color=(0, 0, 0)
                )

            page.insert_text((172, 120), "1학년", fontname="malgun", fontsize=8)
            page.insert_text((217, 120), "2학년", fontname="malgun", fontsize=8)
            semester_centers = (171.25, 193.75, 216.25, 238.75)
            for center, semester in zip(semester_centers, (1, 2, 1, 2)):
                page.insert_text((center - 2, 140), str(semester), fontsize=8)

            page.insert_text((100, 160), "과목명", fontname="malgun", fontsize=8)
            rows = (
                ("△전기전기실험", 238.75, 180),
                ("회로이론", 216.25, 200),
                ("전자기학", 193.75, 220),
                ("제어공학", 238.75, 240),
                ("소계", 238.75, 260),
            )
            for title, center, baseline in rows:
                page.insert_text((88, baseline), title, fontname="malgun", fontsize=8)
                page.insert_text((center - 2, baseline), "3", fontsize=8)

            document.save(source)
            document.close()

            major = read_curriculum_major_name(source)
            year_two_semester_two = read_curriculum_course_names(source, 2, 2)
            year_one_semester_two = read_curriculum_course_names(source, 1, 2)
            year_two_semester_one = read_curriculum_course_names(source, 2, 1)

        self.assertEqual(major, "전기공학전공")
        alias_key = _normalize_course_name("전기전자실험")
        self.assertIn(alias_key, year_two_semester_two)
        self.assertEqual(
            _normalize_course_name(year_two_semester_two[alias_key]),
            _normalize_course_name("전기전기실험"),
        )
        self.assertEqual(
            set(year_two_semester_two),
            {alias_key, _normalize_course_name("제어공학")},
        )
        self.assertEqual(
            set(year_one_semester_two),
            {_normalize_course_name("전자기학")},
        )
        self.assertEqual(
            set(year_two_semester_one),
            {_normalize_course_name("회로이론")},
        )

    def test_rejects_invalid_curriculum_grade_or_semester(self):
        with self.assertRaisesRegex(ValueError, "학년"):
            read_curriculum_course_names("not-opened.pdf", 5, 1)
        with self.assertRaisesRegex(ValueError, "학기"):
            read_curriculum_course_names("not-opened.pdf", 1, 3)


if __name__ == "__main__":
    unittest.main()
