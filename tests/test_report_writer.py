from datetime import date, datetime
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

from attendance_analyzer.config import AppConfig, LeaveConfig, RestDayConfig, WorkdayConfig
from attendance_analyzer.models import DailyAttendance, InputIssue, OvertimeResult, PunchRecord
from attendance_analyzer.rules import OvertimeRule
from attendance_analyzer.report_review import supplement_punch_issue
from attendance_analyzer.report_writer import (
    OvertimeReportWriter, RED_FILL, RED_FONT, _finish_sheet, _mark_row,
    _style_header,
)


def _result(work_date: date, **overrides) -> OvertimeResult:
    values = {
        "employee_name": "Alice",
        "user_id": "u1",
        "work_date": work_date,
        "shift": "A",
        "first_clock_in": None,
        "last_clock_out": None,
        "standard_end": None,
        "dinner_break_minutes": 30,
        "overtime_start": None,
        "overtime_end": None,
        "raw_overtime_minutes": 0,
        "overtime_minutes": 0,
        "approval_text": "",
    }
    values.update(overrides)
    return OvertimeResult(**values)


class OvertimeReportWriterTest(unittest.TestCase):
    def test_formatting_preserves_independent_cell_formats_and_highlights(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["UserId", "日期", "备注", "分钟", "状态"])
        for day in (1, 2, 3):
            sheet.append(["000123", date(2026, 9, day), "详细计算说明" * 10, 60, "正常"])
        _mark_row(sheet[2], RED_FILL, RED_FONT)
        _mark_row(sheet[3], RED_FILL, RED_FONT)
        _style_header(sheet)
        _finish_sheet(sheet)

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "formatting.xlsx"
            workbook.save(path)
            workbook.close()
            saved = load_workbook(path)
            try:
                sheet = saved.active
                for row in sheet.iter_rows(min_row=2):
                    self.assertEqual(row[0].value, "000123")
                    self.assertEqual(row[0].number_format, "@")
                    self.assertEqual(row[1].number_format, "yyyy-mm-dd")
                    self.assertTrue(row[2].alignment.wrap_text)
                    self.assertEqual(row[3].number_format, "General")
                    self.assertEqual(row[4].number_format, "General")
                    self.assertFalse(row[4].alignment.wrap_text)
                    for cell in row:
                        self.assertEqual(cell.border.bottom.style, "hair")
                        if cell.row < 4:
                            self.assertEqual(cell.fill, RED_FILL)
                            self.assertEqual(cell.font, RED_FONT)
                        else:
                            self.assertIsNone(cell.fill.fill_type)
            finally:
                saved.close()

    def test_reusing_writer_recomputes_review_for_the_same_employee_and_date(self):
        writer = OvertimeReportWriter(AppConfig())
        day = date(2026, 8, 3)
        incomplete = _result(day, start_time_text="09:30", start_result="正常")
        complete = OvertimeRule(AppConfig()).calculate(
            DailyAttendance("Alice", "u1", day, "A", start_time_text="09:30", end_time_text="20:00"), [],
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "report.xlsx"
            for result, missing in ((incomplete, 1), (complete, 0)):
                writer.write(path, [result])
                workbook = load_workbook(path)
                try:
                    self.assertEqual(workbook["员工汇总"]["E2"].value, missing)
                    self.assertEqual(workbook["每日汇总"]["E2"].value, missing)
                    self.assertEqual(workbook["待补卡通知"]["A2"].value, "Alice" if missing else "未发现待补卡记录")
                    self.assertEqual(workbook["异常数据"]["A2"].value, "待补卡" if missing else "未发现异常数据")
                finally:
                    workbook.close()

    def test_configured_leave_categories_match_details_overview_and_settings(self):
        config = AppConfig(leave=LeaveConfig(non_deductible=("陪产假", "测试假")))
        day = DailyAttendance(
            "Alice", "u1", date(2026, 11, 16), "A 09:30-18:30",
            approval_text="陪产假11-16 09:30到11-16 12:00，测试假11-16 13:30到11-16 18:30",
        )
        result = OvertimeRule(config).calculate(day, [])
        self.assertIsNone(supplement_punch_issue(result, config))
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "report.xlsx"
            OvertimeReportWriter(config).write(path, [result])
            book = load_workbook(path, data_only=True)
            try:
                overview = dict(zip(*book["总览"].values))
                detail = dict(zip(*book["Alice"].values))
                self.assertEqual(overview["请假时间（不扣工资）（分钟）"], 450)
                self.assertEqual(overview["请假时间（扣工资）（分钟）"], 0)
                self.assertEqual(overview["工资分类待确认请假（分钟）"], 0)
                self.assertEqual(overview["陪产假分钟(不扣)"], 150)
                self.assertEqual(detail["陪产假分钟"], 150)
                self.assertEqual(detail["测试假分钟"], 300)
                self.assertEqual(dict(book["配置"].values)["不扣工资请假类型"], "陪产假、测试假")
                self.assertEqual(book["待审核清单"]["A2"].value, "未发现待审核记录")
            finally:
                book.close()

    def test_configured_holiday_without_attendance_does_not_require_punches(self):
        config = AppConfig(rest_day=RestDayConfig(holiday_dates=(date(2026, 10, 1),)))
        result = _result(date(2026, 10, 1), overtime_type="节假日", notes=["有效上下班打卡不足"])
        self.assertIsNone(supplement_punch_issue(result, config))

    def test_attendance_and_pending_leave_categories_remain_visible(self):
        result = _result(
            date(2026, 8, 3), business_attendance_minutes=150,
            leave_work_minutes=60, leave_unclassified_minutes=60,
            leave_review_reason="请假的工资分类未确认，请 HR 确认。", punch_pair_complete=True,
        )
        issue = InputIssue(
            "每日统计", 5, "Alice", "u1", date(2026, 8, 3), "关联的审批单",
            "补卡申请", "补卡待核对", "待确认", "核对后重跑", blocks_summary=False,
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "result.xlsx"
            OvertimeReportWriter(AppConfig()).write(path, [result], [issue])
            workbook = load_workbook(path, data_only=True)
            overview = {cell.value: workbook["总览"].cell(2, cell.column).value for cell in workbook["总览"][1]}
            self.assertEqual(overview["外出/出差出勤时间（分钟）"], 150)
            self.assertEqual(overview["工资分类待确认请假（分钟）"], 60)
            headers = [cell.value for cell in workbook["总览"][1]]
            self.assertEqual(workbook["总览"].cell(2, headers.index("人工确认状态") + 1).value, "待处理")
            self.assertIn("待审核", overview["统计状态"])
            daily = workbook["每日汇总"]
            self.assertIn("待审核", daily["B2"].value)
            employee = dict(zip(*workbook["Alice"].values))
            self.assertIsNone(employee["审批核对状态"])
            self.assertIn("待审核", employee["统计状态"])
            workbook.close()

    def test_missing_user_id_does_not_attach_warning_to_another_employee(self):
        day = date(2026, 8, 3)
        results = [_result(day, user_id=value, punch_pair_complete=True) for value in ("", "u1")]
        issue = InputIssue("每日统计", 5, "Alice", "", day, "上班1打卡结果",
                           "缺卡", "有时间", "保留时间", "核对", blocks_summary=False)
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "result.xlsx"
            OvertimeReportWriter(AppConfig()).write(path, results, [issue])
            workbook = load_workbook(path, data_only=True)
            try:
                header, *rows = workbook["总览"].values
                self.assertEqual([row[header.index("人工确认条数")] for row in rows], [1, 0])
                for sheet, count in zip(workbook.worksheets[1:3], (1, 0)):
                    self.assertEqual(dict(zip(*sheet.values))["人工确认条数"], count)
            finally:
                workbook.close()

    def test_full_day_sick_leave_is_unpaid_without_review_or_missing_punch(self):
        config = AppConfig()
        result = OvertimeRule(config).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 7, 17), "A 09:30-18:30",
            approval_text="病假07-17 08:30到07-17 18:30 7.5小时",
            start_result="请假", end_result="请假",
        ), [])
        self.assertEqual(result.leave_deductible_minutes, 450)
        self.assertEqual(result.leave_unclassified_minutes, 0)
        self.assertFalse(result.leave_review_reason)
        self.assertIsNone(supplement_punch_issue(result, config))

    def test_short_punches_require_a_supplement_only_for_uncovered_work_time(self):
        config = AppConfig()
        for end, missing in (("18:00", False), ("17:59", True)):
            with self.subTest(end=end):
                result = OvertimeRule(config).calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 7, 17), "A 09:30-18:30",
                    approval_text=f"病假07-17 09:00到07-17 {end}",
                    start_time_text="09:30", end_time_text="09:45",
                ), [])
                self.assertTrue(result.short_punch_group)
                self.assertEqual(result.overtime_minutes, 0)
                self.assertEqual(supplement_punch_issue(result, config) is not None, missing)

    def test_missing_punch_creates_notification_without_discarding_lateness(self):
        result = _result(
            date(2026, 5, 6),
            first_clock_in=datetime(2026, 5, 6, 10, 35),
            start_time_text="10:35",
            late_minutes=35,
            late_grace_minutes=30,
            late_chargeable_minutes=5,
            raw_punch_count=1,
            valid_raw_punch_count=1,
            punch_pair_complete=False,
            notes=["有效上下班打卡不足"],
        )

        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "result.xlsx"
            OvertimeReportWriter(AppConfig()).write(output_path, [result])
            workbook = load_workbook(output_path, data_only=True)

        notification = workbook["待补卡通知"]
        summary = workbook["员工汇总"]
        self.assertEqual(notification["A2"].value, "Alice")
        self.assertEqual(notification["E2"].value, "下班打卡")
        self.assertEqual(summary["C2"].value, "待补卡，缺卡日不计加班")
        self.assertEqual(summary["E2"].value, 1)
        self.assertEqual(summary["N2"].value, 5)
        detail = dict(zip(*workbook["Alice"].values))
        self.assertIn("扣工资 5 分钟", detail["加班计算说明"])
        workbook.close()

    def test_single_extra_card_retains_direction_for_lateness_and_notification(self):
        config = AppConfig()
        for extra, late, missing in (
            ((("10:07", "迟到"),), 7, "下班打卡"),
            ((("", ""), ("", ""), ("", ""), ("18:00", "正常")), 0, "上班打卡"),
        ):
            result = OvertimeRule(config).calculate(DailyAttendance(
                "Alice", "u1", date(2026, 5, 6), "A 09:30-18:30", additional_punches=extra,
            ), [])
            self.assertEqual(result.late_minutes, late)
            self.assertEqual(supplement_punch_issue(result, config)[0], missing)

    def test_invalid_daily_card_does_not_supply_a_missing_direction(self):
        config = AppConfig()
        result = OvertimeRule(config).calculate(
            DailyAttendance("Alice", "u1", date(2026, 5, 6), "A 09:30-18:30",
                            start_time_text="10:15", start_result="打卡无效"),
            [PunchRecord("Alice", "u1", datetime(2026, 5, 6, 10, 15), "正常", 1)],
        )
        self.assertEqual(result.late_minutes, 0)
        self.assertIn("方向不明", supplement_punch_issue(result, config)[1])

    def test_short_punches_with_unknown_direction_are_reported_for_correction(self):
        config = AppConfig()
        result = OvertimeRule(config).calculate(
            DailyAttendance("Alice", "u1", date(2026, 5, 6), "A 09:30-18:30"),
            [PunchRecord("Alice", "u1", datetime(2026, 5, 6, 10, minute), "正常", i)
             for i, minute in enumerate((1, 20))],
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "result.xlsx"
            OvertimeReportWriter(config).write(path, [result])
            workbook = load_workbook(path, data_only=True)
            try:
                notification = dict(zip(*workbook["待补卡通知"].values))
                self.assertIn("方向不明", notification["原因"])
                self.assertIn("方向不明", str(list(workbook["异常数据"].values)))
                self.assertEqual(dict(zip(*workbook["Alice"].values))["规则后迟到分钟"], 0)
            finally:
                workbook.close()

    def test_no_overlap_credits_actual_minutes_once_in_all_summaries(self):
        config = AppConfig()
        result = OvertimeRule(config).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 9, 26), "休息", start_time_text="10:17", end_time_text="19:30",
            approval_text="加班09-26 08:00到09-26 09:00",
        ), [])
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "result.xlsx"
            OvertimeReportWriter(config).write(path, [result])
            workbook = load_workbook(path, data_only=True)
            try:
                for sheet, count, credited, pending in (
                    ("总览", "加班天数", "加班时间（分钟）", "待审核加班时间（分钟）"),
                    ("员工汇总", "计入加班天数", "计入加班分钟", "待审核加班分钟"),
                    ("每日汇总", "加班人数", "加班分钟", "待审核加班分钟"),
                ):
                    row = dict(zip(*workbook[sheet].values))
                    self.assertEqual((row[count], row[credited], row[pending]), (1, 463, 0))
                review = dict(zip(*workbook["待审核清单"].values))
                self.assertIn("没有重合", review["审核原因"])
                self.assertEqual(review["实际加班分钟"], 463)
                self.assertEqual(review["待审核加班分钟"], 0)
                self.assertEqual(review["当日已计入加班分钟"], 463)
                self.assertIn("按实际打卡", review["审核原因"])
                self.assertNotIn("HR加班审核", review)
                self.assertEqual(dict(zip(*workbook["总览"].values))["人工确认状态"], "无")
                self.assertEqual(dict(zip(*workbook["加班明细"].values))["计入加班分钟"], 463)
            finally:
                workbook.close()

    def test_overtime_warning_is_visible_without_blocking_summary_or_pending_review(self):
        config = AppConfig()
        result = OvertimeRule(config).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 11, 29), "休息", start_time_text="08:19", end_time_text="20:47",
            approval_text="加班11-29 08:00到11-29 22:00",
        ), [])
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "result.xlsx"
            OvertimeReportWriter(config).write(path, [result])
            workbook = load_workbook(path, data_only=True)
            try:
                overview = dict(zip(*workbook["总览"].values))
                self.assertEqual(overview["加班时间（分钟）"], 658)
                self.assertEqual(overview["待审核加班时间（分钟）"], 0)
                self.assertEqual(overview["待审核天数"], 0)
                self.assertEqual(overview["异常天数"], 1)
                self.assertEqual(overview["其中提醒加班分钟（已计入）"], 658)
                self.assertIn("有效", overview["统计状态"])
                review = dict(zip(*workbook["待审核清单"].values))
                self.assertEqual(review["其中提醒加班分钟（已计入）"], 658)
                self.assertEqual(review["起止误差合计(分钟)"], 92)
                self.assertIn("已计入", review["审核类型"])
                self.assertIn("提醒", dict(zip(*workbook["Alice"].values))["审批核对状态"])
                detail = dict(zip(*workbook["异常数据"].values))["说明"]
                for part in ("晚到 19", "早走 73", "合计 92", "已计入 658"):
                    self.assertIn(part, detail)
            finally:
                workbook.close()

    def test_leave_review_and_overtime_reminder_share_one_row_without_deferring_overtime(self):
        config = AppConfig(workday=WorkdayConfig(require_overtime_approval=True))
        result = OvertimeRule(config).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 11, 23), "A 09:30-18:30", start_time_text="09:30", end_time_text="20:00",
            approval_text="请假11-23 10:00到11-23 11:00",
        ), [])
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "result.xlsx"
            OvertimeReportWriter(config).write(path, [result])
            workbook = load_workbook(path, data_only=True)
            try:
                self.assertEqual(workbook["待审核清单"].max_row, 2)
                review = dict(zip(*workbook["待审核清单"].values))
                self.assertIn("请假工资分类", review["审核类型"])
                self.assertIn("加班提醒", review["审核类型"])
                self.assertEqual(review["当日已计入加班分钟"], 60)
                overview = dict(zip(*workbook["总览"].values))
                self.assertEqual(overview["待审核天数"], 1)
                self.assertEqual(overview["工资分类待确认请假（分钟）"], 60)
                self.assertEqual(overview["加班时间（分钟）"], 60)
            finally:
                workbook.close()

    def test_report_separates_late_minutes_and_removes_overtime_cap_columns(self):
        result = OvertimeResult(
            employee_name="Alice",
            user_id="u1",
            work_date=date(2026, 7, 1),
            shift="A",
            first_clock_in=None,
            last_clock_out=None,
            standard_end=None,
            dinner_break_minutes=30,
            overtime_start=None,
            overtime_end=None,
            raw_overtime_minutes=0,
            overtime_minutes=0,
            approval_text="",
            late_minutes=45,
            late_occurrence_number=1,
            late_grace_minutes=30,
            late_chargeable_minutes=15,
            late_status="第1次迟到：宽限 30 分钟，扣款 15 分钟",
        )

        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "result.xlsx"
            OvertimeReportWriter(AppConfig()).write(output_path, [result])
            workbook = load_workbook(output_path, data_only=True)

        detail_header = [cell.value for cell in workbook["加班明细"][1]]
        review_header = [cell.value for cell in workbook["待审核清单"][1]]
        self.assertNotIn("是否封顶", detail_header)
        self.assertIn("扣款迟到分钟", detail_header)
        self.assertIn("需通知HR", review_header)

    def test_input_issue_is_written_to_manual_review_and_invalidates_summary(self):
        result = OvertimeResult(
            employee_name="Alice",
            user_id="u1",
            work_date=date(2026, 7, 1),
            shift="A",
            first_clock_in=None,
            last_clock_out=None,
            standard_end=None,
            dinner_break_minutes=30,
            overtime_start=None,
            overtime_end=None,
            raw_overtime_minutes=0,
            overtime_minutes=0,
            approval_text="",
        )
        input_issue = InputIssue(
            source_sheet="原始记录",
            source_row=12,
            employee_name="Alice",
            user_id="u1",
            work_date=date(2026, 7, 1),
            field_name="打卡时间",
            raw_value="25:00",
            message="原始打卡时间为空或无法解析。",
            impact="该打卡不参与统计。",
            suggested_action="修正打卡时间后重新导出并运行。",
        )

        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "result.xlsx"
            OvertimeReportWriter(AppConfig()).write(output_path, [result], [input_issue])
            workbook = load_workbook(output_path, data_only=True)

        manual_sheet = workbook["待人工确认"]
        summary = workbook["员工汇总"]
        self.assertEqual(manual_sheet["A2"].value, "原始记录")
        self.assertEqual(manual_sheet["G2"].value, "25:00")
        self.assertEqual(manual_sheet.auto_filter.ref, "A1:L2")
        self.assertTrue(manual_sheet["G2"].alignment.wrap_text)
        self.assertFalse(manual_sheet.data_validations.dataValidation)
        self.assertNotIn("HR加班审核", [cell.value for cell in workbook["待审核清单"][1]])
        self.assertEqual(summary["C2"].value, "待人工确认，汇总未生效")
        self.assertEqual(summary["D2"].value, 1)

    def test_employee_detail_has_full_month_and_marks_missing_punch_red(self):
        results = [
            _result(date(2026, 5, 1)),
            _result(
                date(2026, 5, 31),
                start_time_text="09:00",
                raw_punch_count=1,
                valid_raw_punch_count=1,
                punch_pair_complete=False,
                notes=["有效上下班打卡不足"],
            ),
        ]

        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "result.xlsx"
            OvertimeReportWriter(AppConfig()).write(output_path, results)
            workbook = load_workbook(output_path, data_only=True)

        employee = workbook["Alice"]
        headers = [cell.value for cell in employee[1]]
        leak_column = headers.index("漏卡") + 1
        self.assertEqual(employee.max_row, 32)
        self.assertEqual(employee.cell(3, headers.index("日类型") + 1).value, "缺少每日统计记录")
        self.assertEqual(employee.cell(2, 1).value.date(), date(2026, 5, 1))
        self.assertEqual(employee.cell(32, 1).value.date(), date(2026, 5, 31))
        self.assertEqual(employee.cell(32, leak_column).value, "下班打卡")
        self.assertEqual(employee.cell(32, 1).fill.fill_type, "solid")
        self.assertTrue(employee.cell(32, 1).fill.fgColor.rgb.endswith("FFC7CE"))

    def test_overview_exposes_each_late_calculation_stage(self):
        result = _result(
            date(2026, 7, 1),
            late_raw_minutes=45,
            late_leave_exempt_minutes=5,
            late_minutes=40,
            late_occurrence_number=1,
            late_grace_minutes=30,
            late_chargeable_minutes=10,
        )

        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "result.xlsx"
            OvertimeReportWriter(AppConfig()).write(output_path, [result])
            workbook = load_workbook(output_path, data_only=True)

        overview = workbook["总览"]
        values = {cell.value: overview.cell(2, index).value for index, cell in enumerate(overview[1], 1)}
        self.assertEqual(values["原始迟到次数"], 1)
        self.assertEqual(values["原始迟到分钟"], 45)
        self.assertEqual(values["请假抵扣迟到分钟"], 5)
        self.assertEqual(values["规则后迟到次数"], 1)
        self.assertEqual(values["规则后迟到分钟"], 40)
        self.assertEqual(values["宽限迟到分钟"], 30)
        self.assertEqual(values["扣工资迟到次数"], 1)
        self.assertEqual(values["扣工资迟到分钟"], 10)
        self.assertEqual(values["迟到次数（原始）"], 1)
        self.assertEqual(values["迟到时间（分钟）"], 45)
        self.assertEqual(values["迟到计入时间（分钟）"], 10)
        self.assertIn("加班时间（分钟）", values)
        self.assertIn("请假时间（不扣工资）（分钟）", values)
        self.assertIn("请假时间（扣工资）（分钟）", values)


if __name__ == "__main__":
    unittest.main()
