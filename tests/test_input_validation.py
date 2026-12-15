from datetime import date, datetime
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900

from attendance_analyzer.analyzer import AttendanceAnalyzer
from attendance_analyzer.config import AppConfig, LeaveConfig
from attendance_analyzer.excel_reader import DingTalkWorkbookReader, WorkbookInputError
from attendance_analyzer.report_writer import OvertimeReportWriter
from attendance_analyzer.time_utils import combine_date_time, parse_date_text, parse_datetime, parse_time


def valid_workbook():
    workbook = Workbook()
    daily = workbook.active
    daily.title = "每日统计"
    daily.append([])
    daily.append([])
    daily.append([
        "姓名", "UserId", "日期", "班次", "上班1打卡时间", "上班1打卡结果",
        "下班1打卡时间", "下班1打卡结果", "关联的审批单",
    ])
    daily.append([])
    daily.append(["Alice", "u1", "26-08-03 星期一", "A 09:30-18:30", "09:30", "正常", "20:00", "正常", ""])
    raw = workbook.create_sheet("原始记录")
    raw.append([])
    raw.append([])
    raw.append(["姓名", "UserId", "考勤日期", "打卡时间", "打卡结果"])
    raw.append(["Alice", "u1", "26-08-03 星期一", "2026-08-03 09:30", "正常"])
    raw.append(["Alice", "u1", "26-08-03 星期一", "2026-08-03 20:00", "正常"])
    return workbook


class InputValidationTest(unittest.TestCase):
    def read(self, workbook):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "attendance.xlsx"
            workbook.save(path)
            try:
                return DingTalkWorkbookReader(AppConfig()).read(path)
            finally:
                workbook.close()

    def test_valid_export_and_trailing_blank_rows_are_accepted(self):
        workbook = valid_workbook()
        workbook["每日统计"].cell(7, 1).number_format = "@"
        workbook["原始记录"].cell(8, 1).number_format = "@"
        data = self.read(workbook)
        self.assertEqual(len(data.daily_records), 1)
        self.assertEqual(len(data.raw_punches[("u1", date(2026, 8, 3))]), 2)
        self.assertEqual(data.input_issues, [])

    def test_merged_two_level_headers_preserve_field_names(self):
        workbook = valid_workbook()
        daily = workbook["每日统计"]
        for column in (1, 2, 3, 4, 9):
            daily.merge_cells(start_row=3, start_column=column, end_row=4, end_column=column)
        for column, label in ((5, "上班1"), (7, "下班1")):
            daily.cell(4, column, daily.cell(3, column).value)
            daily.cell(4, column + 1, daily.cell(3, column + 1).value)
            daily.cell(3, column).value = label
            daily.merge_cells(start_row=3, start_column=column, end_row=3, end_column=column + 1)
        data = self.read(workbook)
        self.assertEqual(len(data.daily_records), 1)
        self.assertEqual(data.daily_records[0].start_time_text, "09:30")
        self.assertEqual(data.daily_records[0].end_time_text, "20:00")
        self.assertEqual(data.input_issues, [])

    def test_required_header_merged_across_columns_is_still_duplicate(self):
        workbook = valid_workbook()
        workbook["每日统计"].merge_cells("A3:B3")
        with self.assertRaises(WorkbookInputError) as raised:
            self.read(workbook)
        issue = next(issue for issue in raised.exception.issues if issue.field_name == "姓名")
        self.assertEqual(issue.raw_value, "[1, 2]")

    def test_excel_dates_and_times_preserve_1900_and_1904_date_systems(self):
        for epoch in (CALENDAR_WINDOWS_1900, CALENDAR_MAC_1904):
            with self.subTest(epoch=epoch):
                workbook = valid_workbook()
                workbook.epoch = epoch
                workbook["每日统计"]["C5"] = date(2026, 8, 3)
                raw = workbook["原始记录"]
                for row, hour, minute in ((4, 9, 30), (5, 20, 0)):
                    raw.cell(row, 3).value = date(2026, 8, 3)
                    raw.cell(row, 4).value = datetime(2026, 8, 3, hour, minute)
                data = self.read(workbook)
                self.assertEqual(data.daily_records[0].work_date, date(2026, 8, 3))
                self.assertEqual(
                    [p.occurred_at for p in data.raw_punches[("u1", date(2026, 8, 3))]],
                    [datetime(2026, 8, 3, 9, 30), datetime(2026, 8, 3, 20)],
                )
                self.assertEqual(data.input_issues, [])

    def test_excel_error_values_remain_blocking_in_both_sheets(self):
        workbook = valid_workbook()
        workbook["每日统计"]["E5"] = "#VALUE!"
        workbook["原始记录"]["D4"] = "#REF!"
        with self.assertRaises(WorkbookInputError) as raised:
            self.read(workbook)
        errors = [issue for issue in raised.exception.issues if "Excel 错误值" in issue.message]
        self.assertEqual({issue.source_sheet for issue in errors}, {"每日统计", "原始记录"})
        self.assertTrue(all(issue.blocks_summary for issue in errors))

    def test_all_bad_cells_are_reported_with_source_and_original_value(self):
        workbook = valid_workbook()
        workbook["每日统计"]["E5"] = "10:30 trailing"
        workbook["每日统计"]["I5"] = "产假08-03 09:00到08-03 18:00"
        workbook["原始记录"]["D4"] = "2026-08-03 25:00"
        with self.assertRaises(WorkbookInputError) as raised:
            self.read(workbook)
        error = str(raised.exception)
        for fragment in ("每日统计 第 5 行", "原始记录 第 4 行", "10:30 trailing", "产假", "25:00"):
            self.assertIn(fragment, error)
        self.assertGreaterEqual(len(raised.exception.issues), 3)

    def test_missing_or_duplicate_required_header_is_error(self):
        for value in (None, "姓名"):
            with self.subTest(value=value):
                workbook = valid_workbook()
                workbook["每日统计"]["I3"] = value
                with self.assertRaisesRegex(WorkbookInputError, "表头"):
                    self.read(workbook)

    def test_both_header_errors_are_reported_before_row_validation(self):
        workbook = valid_workbook()
        workbook["每日统计"]["D3"] = None
        workbook["原始记录"]["E3"] = None
        workbook["每日统计"]["E5"] = "错误时间"
        with self.assertRaises(WorkbookInputError) as raised:
            self.read(workbook)
        self.assertEqual(
            [(i.source_sheet, i.field_name) for i in raised.exception.issues],
            [("每日统计", "班次"), ("原始记录", "打卡结果")],
        )

    def test_unmapped_cells_still_distinguish_missing_names_from_blank_rows(self):
        workbook = valid_workbook()
        workbook["每日统计"]["K7"] = "备注"
        workbook["原始记录"]["G8"] = "备注"
        with self.assertRaises(WorkbookInputError) as raised:
            self.read(workbook)
        self.assertEqual(
            [(i.source_sheet, i.source_row, i.field_name) for i in raised.exception.issues],
            [("每日统计", 7, "姓名"), ("原始记录", 8, "姓名")],
        )

    def test_optional_end_card_without_result_column_preserves_direction(self):
        workbook = valid_workbook()
        sheet = workbook["每日统计"]
        sheet["J3"], sheet["J5"] = "下班2打卡时间", "21:30"
        day = self.read(workbook).daily_records[0]
        self.assertEqual(day.additional_punches[:2], (("", ""), ("21:30", "")))

    def test_optional_punch_uses_leaf_header_and_existing_column_priority(self):
        workbook = valid_workbook()
        sheet = workbook["每日统计"]
        sheet["J3"], sheet["J4"], sheet["J5"] = "上班2打卡时间", "说明", "备注"
        sheet["K3"], sheet["K4"], sheet["K5"] = "下班2", "下班2打卡时间", "21:30"
        sheet["L3"], sheet["L4"], sheet["L5"] = "其他", "下班2打卡时间", "22:00"
        day = self.read(workbook).daily_records[0]
        self.assertEqual(day.additional_punches[:2], (("", ""), ("21:30", "")))

    def test_required_field_only_in_group_heading_reports_the_missing_column(self):
        workbook = valid_workbook()
        workbook["每日统计"]["E4"] = "说明"
        with self.assertRaises(WorkbookInputError) as raised:
            self.read(workbook)
        self.assertEqual([i.field_name for i in raised.exception.issues], ["上班1打卡时间"])

    def test_missing_names_are_reported_in_both_sheets(self):
        workbook = valid_workbook()
        workbook["每日统计"]["A5"] = None
        workbook["原始记录"]["A4"] = None
        with self.assertRaises(WorkbookInputError) as raised:
            self.read(workbook)
        for fragment in ("每日统计 第 5 行 [姓名]", "原始记录 第 4 行 [姓名]", "缺少姓名"):
            self.assertIn(fragment, str(raised.exception))

    def test_repeated_days_always_reference_the_first_source_row(self):
        workbook = valid_workbook()
        daily = workbook["每日统计"]
        for _ in range(2):
            daily.append([cell.value for cell in daily[5]])
        with self.assertRaises(WorkbookInputError) as raised:
            self.read(workbook)
        self.assertEqual([issue.source_row for issue in raised.exception.issues], [6, 7])
        for issue in raised.exception.issues:
            self.assertIn("首条在第 5 行", issue.message)

    def test_duplicate_day_and_orphan_raw_record_are_errors(self):
        workbook = valid_workbook()
        daily = workbook["每日统计"]
        daily.append([cell.value for cell in daily[5]])
        workbook["原始记录"].append(["Bob", "u2", "26-08-03 星期一", "2026-08-03 12:00", "正常"])
        with self.assertRaises(WorkbookInputError) as raised:
            self.read(workbook)
        self.assertIn("重复", str(raised.exception))
        self.assertIn("找不到对应", str(raised.exception))

    def test_numeric_identifier_unknown_status_and_formula_are_errors(self):
        workbook = valid_workbook()
        workbook["每日统计"]["B5"] = 12345678901234567890
        workbook["每日统计"]["E5"] = '=TEXT(TIME(9,30,0),"hh:mm")'
        workbook["原始记录"]["E4"] = "位置异常但不知道是否有效"
        with self.assertRaises(WorkbookInputError) as raised:
            self.read(workbook)
        for fragment in ("文本保存", "公式", "未知或空的打卡结果"):
            self.assertIn(fragment, str(raised.exception))

    def test_reversed_fallback_and_unrelated_raw_date_are_errors(self):
        workbook = valid_workbook()
        workbook["每日统计"]["E5"] = "18:00"
        workbook["每日统计"]["G5"] = "09:00"
        workbook["原始记录"]["D5"] = "2026-08-05 20:00"
        with self.assertRaises(WorkbookInputError) as raised:
            self.read(workbook)
        self.assertIn("先后顺序", str(raised.exception))
        self.assertIn("考勤当天或次日", str(raised.exception))

    def test_date_and_time_must_match_the_entire_value(self):
        for value in ("garbage 2026-08-03", "2026-08-03 or 2026-08-04", "2026-08-03 星期五", "2026-02-30"):
            with self.subTest(value=value):
                self.assertIsNone(parse_date_text(value))
        for value in ("garbage 10:30", "2026-08-04 10:30", "10:30:99", "10:30 trailing"):
            with self.subTest(value=value):
                self.assertIsNone(combine_date_time(date(2026, 8, 3), value))
        self.assertIsNone(parse_datetime("2026-08-03 10:3"))
        self.assertEqual(combine_date_time(date(2026, 8, 3), "次日 01:24:59"), datetime(2026, 8, 4, 1, 24, 59))
        with self.assertRaises(ValueError):
            parse_time("09:30 trailing")

    def test_config_rejects_coercion_and_unknown_keys(self):
        for section, key, value in (("workday", "count_non_workday_overtime", "随便"), ("overtime", "dinner_break_minutes", 2.5), ("workday", "work_minute", 450)):
            with self.subTest(key=key):
                data = AppConfig().to_dict()
                data[section][key] = value
                with self.assertRaises(ValueError):
                    AppConfig.from_dict(data)


class InputIssueResolutionTest(unittest.TestCase):
    def analyze(self, workbook):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "attendance.xlsx"
            workbook.save(path)
            try:
                analyzer = AttendanceAnalyzer(AppConfig())
                results = analyzer.analyze_overtime(path)
                return results, analyzer.last_input_issues
            finally:
                workbook.close()

    def test_empty_shift_skips_empty_day_but_rejects_raw_punches(self):
        for has_raw in (False, True):
            workbook = valid_workbook()
            for column in "DEFGH":
                workbook["每日统计"][column + "5"] = None
            if has_raw:
                with self.assertRaisesRegex(WorkbookInputError, "原始记录有打卡"):
                    self.analyze(workbook)
            else:
                workbook["原始记录"].delete_rows(4, 2)
                results, issues = self.analyze(workbook)
                self.assertEqual(issues, [])
                self.assertEqual(results[0].overtime_type, "未排班")
                self.assertEqual(results[0].required_work_minutes, 0)

    def test_missing_status_with_a_timestamp_warns_without_losing_punches(self):
        workbook = valid_workbook()
        workbook["每日统计"]["F5"] = "未打卡"
        workbook["原始记录"]["E5"] = "缺卡"
        results, issues = self.analyze(workbook)
        self.assertEqual(results[0].overtime_minutes, 60)
        self.assertEqual([issue.issue_type for issue in issues], ["打卡状态警告"] * 2)
        self.assertFalse(any(issue.blocks_summary for issue in issues))

    def test_leave_status_uses_real_time_and_classifies_by_approval(self):
        for kind in ("事假", "外出", "出差"):
            with self.subTest(kind=kind):
                workbook = valid_workbook()
                daily, raw = workbook["每日统计"], workbook["原始记录"]
                daily["E5"], daily["F5"], daily["G5"] = "13:38", "请假", "19:10"
                daily["I5"] = f"{kind}08-03 09:00到08-03 12:00"
                raw["D4"], raw["E4"], raw["D5"] = "2026-08-03 13:38", "请假", "2026-08-03 19:10"
                results, issues = self.analyze(workbook)
                self.assertEqual(issues, [])
                result = results[0]
                self.assertTrue(result.punch_pair_complete)
                self.assertEqual(result.late_minutes, 8)
                self.assertEqual(result.leave_deductible_minutes, 180 if kind == "事假" else 0)
                self.assertEqual(result.business_attendance_minutes, 0 if kind == "事假" else 180)

    def test_reexport_reallocates_grace_after_pending_punch_is_corrected(self):
        with tempfile.TemporaryDirectory() as directory:
            analyzer = AttendanceAnalyzer(AppConfig())
            path = Path(directory) / "attendance.xlsx"
            workbook = valid_workbook()
            daily = workbook["每日统计"]
            workbook["原始记录"].delete_rows(4, 2)
            daily["E5"], daily["G5"] = "10:35", None
            daily.append(["Alice", "u1", "26-08-04", "A 09:30-18:30", "10:10", "迟到", "19:00", "正常", ""])
            workbook.save(path)
            first, second = analyzer.analyze_overtime(path)
            self.assertFalse(first.punch_pair_complete)
            self.assertEqual((first.late_grace_minutes, first.late_chargeable_minutes), (30, 5))
            self.assertEqual((second.late_occurrence_number, second.late_chargeable_minutes), (2, 10))
            daily["E5"], daily["G5"] = "09:35", "19:00"
            workbook.save(path)
            workbook.close()
            first, second = analyzer.analyze_overtime(path)
            self.assertTrue(first.punch_pair_complete)
            self.assertEqual(first.late_minutes, 0)
            self.assertEqual((second.late_occurrence_number, second.late_grace_minutes, second.late_chargeable_minutes), (1, 10, 0))

    def test_multiday_leave_carries_across_existing_rows_for_same_employee_once(self):
        workbook = valid_workbook()
        daily = workbook["每日统计"]
        approval = "年假08-03 13:30到08-06 12:00"
        daily["I5"] = approval
        for day, shift, text in (("04", "休息", ""), ("05", "A 09:30-18:30", approval), ("06", "A 09:30-18:30", "")):
            daily.append(["Alice", "u1", "26-08-" + day, shift, "", "", "", "", text])
        daily.append(["Bob", "u2", "26-08-06", "A 09:30-18:30", "", "", "", "", ""])
        results, issues = self.analyze(workbook)
        self.assertEqual(issues, [])
        self.assertEqual([r.leave_work_minutes for r in results], [330, 0, 450, 180, 0])
        self.assertIn("跨天请假", "".join(results[3].notes))

    def test_paternity_leave_is_paid_only_for_scheduled_days_in_this_export(self):
        workbook = valid_workbook()
        daily = workbook["每日统计"]
        daily.delete_rows(5)
        daily.append([])  # 保留第 4 行子表头。
        workbook["原始记录"].delete_rows(4, 2)
        approval = "陪产假11-16 09:30到12-04 18:30 15天"
        for day in range(16, 31):
            rest = day in (21, 22, 28, 29)
            shift = "休息" if rest else "A 09:30-18:30"
            status = "" if rest else "请假"
            daily.append(["Alice", "u1", date(2026, 11, day), shift, "", status, "", status, approval])

        results, issues = self.analyze(workbook)

        self.assertEqual(issues, [])
        self.assertEqual(len(results), 15)
        self.assertEqual(sum(r.leave_non_deductible_minutes for r in results), 4950)
        for result in results:
            minutes = 0 if result.shift == "休息" else 450
            self.assertEqual(result.leave_minutes_by_type, {"陪产假": 450} if minutes else {})
            self.assertEqual(result.leave_work_minutes, minutes)
            self.assertEqual(result.leave_non_deductible_minutes, minutes)
            self.assertEqual(result.leave_deductible_minutes, 0)
            self.assertEqual(result.leave_unclassified_minutes, 0)
            self.assertFalse(result.leave_review_reason)

    def test_configured_leave_is_matched_literally_and_only_approval_counts(self):
        workbook = valid_workbook()
        daily, raw = workbook["每日统计"], workbook["原始记录"]
        daily["F5"] = raw["E4"] = "测试假(A)"
        daily["I5"] = "测试假(A)08-03 10:00到08-03 12:00"
        daily.append(["Alice", "u1", "26-08-04", "A 09:30-18:30", "09:30", "测试假(A)", "19:00", "正常", ""])
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "attendance.xlsx"
            workbook.save(path)
            workbook.close()
            config = AppConfig(leave=LeaveConfig(deductible=("测试假(A)",)))
            approved, status_only = AttendanceAnalyzer(config).analyze_overtime(path)
            self.assertEqual(approved.leave_deductible_minutes, 120)
            self.assertEqual(approved.leave_minutes_by_type, {"测试假(A)": 120})
            self.assertEqual(status_only.leave_work_minutes, 0)
            with self.assertRaisesRegex(WorkbookInputError, "审批无法完整解析"):
                AttendanceAnalyzer(AppConfig()).analyze_overtime(path)

    def test_raw_card_priority_and_single_raw_card_combines_with_daily(self):
        for count in (1, 2):
            workbook = valid_workbook()
            workbook["每日统计"]["E5"] = None
            workbook["每日统计"]["G5"] = "18:30"
            if count == 1:
                workbook["原始记录"].delete_rows(5)
            results, issues = self.analyze(workbook)
            self.assertEqual(issues, [])
            self.assertTrue(results[0].punch_pair_complete)
            self.assertEqual(results[0].used_daily_fallback, count == 1)
            self.assertEqual(results[0].overtime_minutes, 0 if count == 1 else 60)

    def test_both_next_day_punches_match_actual_approval_on_attendance_date(self):
        for fallback in (True, False):
            with self.subTest(fallback=fallback):
                workbook = valid_workbook()
                daily, raw = workbook["每日统计"], workbook["原始记录"]
                daily["D5"], daily["I5"] = "休息", "加班08-04 00:30到08-04 02:00"
                if fallback:
                    daily["E5"], daily["G5"] = "次日 00:30", "次日 02:00"
                    raw.delete_rows(4, 2)
                else:
                    daily["E5"], daily["G5"] = None, None
                    raw["D4"], raw["D5"] = "2026-08-04 00:30", "2026-08-04 02:00"
                results, issues = self.analyze(workbook)
                self.assertEqual(issues, [])
                self.assertEqual(results[0].work_date, date(2026, 8, 3))
                self.assertEqual(results[0].overtime_minutes, 90)
                self.assertFalse(results[0].approval_review_reason)

    def test_updated_old_punches_are_audited_without_pending_status(self):
        workbook = valid_workbook()
        raw = workbook["原始记录"]
        for status in ("打卡无效:此记录已被更新", "打卡无效：此记录已被更新"):
            raw.append(["Alice", "u1", "26-08-03 星期一", "2026-08-03 19:45", status])
        results, issues = self.analyze(workbook)
        result = results[0]
        self.assertEqual(issues, [])
        self.assertEqual(result.overtime_minutes, 60)
        self.assertEqual(result.last_clock_out, datetime(2026, 8, 3, 20))
        self.assertEqual(result.valid_raw_punch_count, 2)
        self.assertIn("原始记录第 6、7 行", "；".join(result.notes))
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "report.xlsx"
            OvertimeReportWriter(AppConfig()).write(path, results, issues)
            book = load_workbook(path, data_only=True)
            try:
                row = {cell.value: book["Alice"].cell(2, cell.column).value for cell in book["Alice"][1]}
                self.assertEqual(row["人工确认条数"], 0)
                self.assertEqual(row["人工确认状态"], "无")
                self.assertEqual(row["异常状态"], "正常")
                self.assertEqual(row["统计状态"], "有效")
                self.assertIn("已自动排除", row["备注"])
            finally:
                book.close()

    def test_incomplete_punch_pair_keeps_old_punch_warning(self):
        workbook = valid_workbook()
        workbook["每日统计"]["G5"] = None
        workbook["原始记录"]["E5"] = "打卡无效:此记录已被更新"
        results, issues = self.analyze(workbook)
        self.assertFalse(results[0].punch_pair_complete)
        self.assertEqual(results[0].overtime_minutes, 0)
        self.assertEqual(len(issues), 1)
        self.assertEqual(issues[0].issue_type, "原始数据被规则排除")

    def test_other_invalid_punch_reasons_still_require_confirmation(self):
        workbook = valid_workbook()
        workbook["原始记录"].append([
            "Alice", "u1", "26-08-03 星期一", "2026-08-03 19:45", "打卡无效:位置异常",
        ])
        results, issues = self.analyze(workbook)
        self.assertTrue(results[0].punch_pair_complete)
        self.assertEqual(len(issues), 1)
        self.assertEqual(issues[0].raw_value, "打卡无效:位置异常")

    def test_duplicate_with_an_additional_invalid_reason_stays_pending(self):
        workbook = valid_workbook()
        raw = workbook["原始记录"]
        for reason in ("已经打过卡了", "已经打过卡了,下班时间以最晚打卡时间为准", "已经打过卡了，位置异常"):
            raw.append(["Alice", "u1", "26-08-03", "2026-08-03 20:00:04", f"打卡无效：{reason}"])
        results, issues = self.analyze(workbook)
        self.assertEqual([issue.source_row for issue in issues], [8])
        self.assertIn("原始记录第 6、7 行", "；".join(results[0].notes))

    def test_duplicate_invalid_punch_requires_same_minute_and_complete_pair(self):
        for stamp, complete, resolved in (
            ("2026-08-03 09:30:59", True, True),
            ("2026-08-03 09:31", True, False),
            ("2026-08-04 09:30", True, False),
            ("2026-08-03 09:30", False, False),
        ):
            with self.subTest(stamp=stamp, complete=complete):
                workbook = valid_workbook()
                raw = workbook["原始记录"]
                raw.append(["Alice", "u1", "26-08-03", stamp, "打卡无效:已经打过卡了，上班时间以最早打卡时间为准"])
                if not complete:
                    raw.delete_rows(5)
                    workbook["每日统计"]["G5"] = None
                results, issues = self.analyze(workbook)
                self.assertEqual(len(issues), 0 if resolved else 1)
                self.assertEqual(results[0].overtime_minutes, 60 if complete else 0)
                if resolved:
                    self.assertIn("重复", "；".join(results[0].notes))
                    self.assertIn("原始记录第 6 行", "；".join(results[0].notes))

    def test_leave_punch_matches_only_its_point_request_without_claiming_approval(self):
        workbook = valid_workbook()
        daily, raw = workbook["每日统计"], workbook["原始记录"]
        daily["E5"], daily["F5"] = "13:30", "请假"
        raw["D4"], raw["E4"] = "2026-08-03 13:30:59", "请假"
        daily["I5"] = (
            "事假08-03 10:00到08-03 12:00，补卡申请08-03 13:30到08-03 13:30，"
            "补卡申请08-03 13:31到08-03 13:31"
        )
        results, issues = self.analyze(workbook)
        day = results[0]
        self.assertEqual(len(issues), 1)
        self.assertIn("13:31", issues[0].message)
        self.assertNotIn("13:30", issues[0].message)
        note = "；".join(day.notes)
        self.assertIn("补卡时间已匹配", note)
        self.assertIn("13:30", note)
        self.assertNotIn("审批通过", note)
        self.assertEqual(day.start_result, "请假")
        self.assertEqual((day.leave_deductible_minutes, day.late_minutes, day.overtime_minutes), (120, 0, 30))

    def test_leave_punch_needs_effective_leave_and_selected_card_pair(self):
        for approval, raw_status, complete in (
            ("", "请假", True),
            ("事假08-03 12:00到08-03 13:30", "请假", True),
            ("外出08-03 10:00到08-03 12:00", "请假", True),
            ("事假08-03 10:00到08-03 12:00", "正常", True),
            ("事假08-03 10:00到08-03 12:00", "请假", False),
        ):
            with self.subTest(approval=approval, raw_status=raw_status, complete=complete):
                workbook = valid_workbook()
                daily, raw = workbook["每日统计"], workbook["原始记录"]
                daily["F5"], raw["E4"] = "请假", raw_status
                daily["I5"] = "，".join(filter(None, (approval, "补卡申请08-03 09:30到08-03 09:30")))
                if not complete:
                    daily["G5"] = None
                    raw.delete_rows(5)
                results, issues = self.analyze(workbook)
                self.assertEqual(len(issues), 1)
                self.assertNotIn("补卡时间已匹配", "；".join(results[0].notes))

    def test_approved_supplement_matching_the_selected_card_is_resolved(self):
        for raw_time in ("2026-08-03 20:00", "2026-08-03 20:00:59"):
            with self.subTest(raw_time=raw_time):
                workbook = valid_workbook()
                workbook["每日统计"]["I5"] = "补卡申请08-03 20:00到08-03 20:00"
                workbook["原始记录"]["D5"] = raw_time
                workbook["原始记录"]["E5"] = "补卡审批通过"
                results, issues = self.analyze(workbook)
                self.assertEqual(issues, [])
                self.assertEqual(results[0].overtime_minutes, 60)
                self.assertIn("2026-08-03 20:00", "；".join(results[0].notes))
                self.assertIn("补卡申请已自动核对", "；".join(results[0].notes))

    def test_unmatched_supplement_time_or_status_remains_pending(self):
        for time_text, status in (("2026-08-03 20:00", "正常"), ("2026-08-03 19:59", "补卡审批通过")):
            with self.subTest(time_text=time_text, status=status):
                workbook = valid_workbook()
                workbook["每日统计"]["I5"] = "补卡申请08-03 20:00到08-03 20:00"
                workbook["原始记录"]["D5"] = time_text
                workbook["原始记录"]["E5"] = status
                results, issues = self.analyze(workbook)
                self.assertTrue(results[0].punch_pair_complete)
                self.assertEqual(len(issues), 1)
                self.assertIn("未匹配", issues[0].message)
                self.assertFalse(issues[0].blocks_summary)

    def test_approved_single_punch_does_not_replace_the_missing_pair(self):
        workbook = valid_workbook()
        workbook["每日统计"]["E5"] = None
        workbook["每日统计"]["I5"] = "补卡申请08-03 20:00到08-03 20:00"
        workbook["原始记录"].delete_rows(4)
        workbook["原始记录"]["E4"] = "补卡审批通过"
        results, issues = self.analyze(workbook)
        self.assertFalse(results[0].punch_pair_complete)
        self.assertEqual(results[0].overtime_minutes, 0)
        self.assertEqual(len(issues), 1)

    def test_only_the_selected_fallback_can_resolve_a_supplement(self):
        for use_fallback in (True, False):
            with self.subTest(use_fallback=use_fallback):
                workbook = valid_workbook()
                workbook["每日统计"]["H5"] = "补卡审批通过"
                workbook["每日统计"]["I5"] = "补卡申请08-03 20:00到08-03 20:00"
                if use_fallback:
                    workbook["原始记录"].delete_rows(4, 2)
                results, issues = self.analyze(workbook)
                self.assertEqual(results[0].used_daily_fallback, use_fallback)
                self.assertEqual(len(issues), 0 if use_fallback else 1)

    def test_fallback_for_one_card_does_not_override_the_other_raw_result(self):
        for raw_time, daily_status in (("09:30", "补卡审批通过"), ("09:30:59", "补卡审批通过"), ("09:30:59", "请假")):
            with self.subTest(raw_time=raw_time, daily_status=daily_status):
                workbook = valid_workbook()
                raw, daily = workbook["原始记录"], workbook["每日统计"]
                raw.delete_rows(5)
                raw["D4"] = f"2026-08-03 {raw_time}"
                daily["F5"], daily["H5"] = daily_status, "补卡审批通过"
                daily["I5"] = (
                    "事假08-03 10:00到08-03 12:00，补卡申请08-03 09:30到08-03 09:30，"
                    "补卡申请08-03 20:00到08-03 20:00"
                )
                results, issues = self.analyze(workbook)
                self.assertTrue(results[0].used_daily_fallback)
                self.assertEqual(results[0].overtime_minutes, 60)
                self.assertEqual(len(issues), 1)
                self.assertIn("09:30", issues[0].message)
                self.assertNotIn("20:00", issues[0].message)
                self.assertIn("20:00", "；".join(results[0].notes))

    def test_partial_supplement_matches_keep_the_unmatched_request(self):
        workbook = valid_workbook()
        workbook["每日统计"]["I5"] = (
            "补卡申请08-03 09:30到08-03 09:30，补卡申请08-03 20:00到08-03 20:00"
        )
        workbook["原始记录"]["E4"] = "补卡审批通过"
        results, issues = self.analyze(workbook)
        self.assertEqual(len(issues), 1)
        self.assertIn("20:00", issues[0].message)
        self.assertNotIn("09:30", issues[0].message)
        self.assertIn("09:30", "；".join(results[0].notes))

    def test_another_employee_or_attendance_day_cannot_resolve_the_request(self):
        for other_employee in (True, False):
            with self.subTest(other_employee=other_employee):
                workbook = valid_workbook()
                workbook["每日统计"]["I5"] = "补卡申请08-03 20:00到08-03 20:00"
                other = [cell.value for cell in workbook["每日统计"][5]]
                other[8] = ""
                if other_employee:
                    other[0], other[1] = "Bob", "u2"
                    attendance_date, clock_date = "26-08-03 星期一", "2026-08-03"
                else:
                    other[2] = "26-08-04 星期二"
                    attendance_date, clock_date = "26-08-04 星期二", "2026-08-04"
                workbook["每日统计"].append(other)
                workbook["原始记录"].append([other[0], other[1], attendance_date, f"{clock_date} 09:30", "正常"])
                workbook["原始记录"].append([other[0], other[1], attendance_date, f"{clock_date} 20:00", "补卡审批通过"])
                _, issues = self.analyze(workbook)
                self.assertEqual(len(issues), 1)
                self.assertEqual(issues[0].employee_name, "Alice")
                self.assertEqual(issues[0].work_date, date(2026, 8, 3))

    def test_next_day_approved_card_matches_its_original_attendance_day(self):
        workbook = valid_workbook()
        workbook["每日统计"]["G5"] = "次日 01:00"
        workbook["每日统计"]["I5"] = "补卡申请08-04 01:00到08-04 01:00"
        workbook["原始记录"]["D5"] = "2026-08-04 01:00"
        workbook["原始记录"]["E5"] = "补卡审批通过"
        results, issues = self.analyze(workbook)
        self.assertEqual(issues, [])
        self.assertEqual(results[0].work_date, date(2026, 8, 3))
        self.assertEqual(results[0].last_clock_out, datetime(2026, 8, 4, 1))

    def test_non_point_supplement_interval_is_not_automatically_resolved(self):
        workbook = valid_workbook()
        workbook["每日统计"]["I5"] = "补卡申请08-03 09:30到08-03 20:00"
        workbook["原始记录"]["E4"] = "补卡审批通过"
        workbook["原始记录"]["E5"] = "补卡审批通过"
        _, issues = self.analyze(workbook)
        self.assertEqual(len(issues), 1)

    def test_bad_approval_or_unknown_punch_is_still_blocking(self):
        for bad_approval, bad_punch in ((True, False), (False, True)):
            with self.subTest(bad_approval=bad_approval):
                workbook = valid_workbook()
                workbook["每日统计"]["I5"] = (
                    "补卡申请08-03 20:00到08-03 20:00，产假格式未知"
                    if bad_approval else "补卡申请08-03 20:00到08-03 20:00"
                )
                workbook["原始记录"]["E5"] = "补卡审批通过"
                if bad_punch:
                    workbook["原始记录"].append([
                        "Alice", "u1", "26-08-03 星期一", "2026-08-03 19:45", "未知状态",
                    ])
                with self.assertRaises(WorkbookInputError):
                    self.analyze(workbook)
