from datetime import date, datetime, timedelta
import unittest

from attendance_analyzer.analyzer import AttendanceAnalyzer
from attendance_analyzer.config import AppConfig, OvertimeConfig, RestDayConfig, WorkdayConfig
from attendance_analyzer.excel_reader import fallback_punches
from attendance_analyzer.models import DailyAttendance, PunchRecord
from attendance_analyzer.rules import OvertimeRule


class OvertimeRuleTest(unittest.TestCase):
    def test_lateness_uses_fixed_lunch_even_when_flexible_end_lunch_differs(self):
        config = AppConfig(workday=WorkdayConfig(lunch_break_minutes=60))
        result = OvertimeRule(config).calculate(
            DailyAttendance("Alice", "u1", date(2026, 8, 3), "A 09:30-18:30", start_time_text="13:45", end_time_text="20:00"),
            [],
        )
        self.assertEqual(result.late_raw_minutes, 135)
        self.assertEqual(result.late_minutes, 135)

    def test_flexible_start_and_dinner_break(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance("Alice", "u1", date(2026, 5, 6), "A 09:30-18:30"),
            [
                PunchRecord("Alice", "u1", datetime(2026, 5, 6, 9, 30), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 5, 6, 20, 0), "正常", 2),
            ],
        )

        self.assertEqual(result.standard_end, datetime(2026, 5, 6, 18, 30))
        self.assertEqual(result.overtime_start, datetime(2026, 5, 6, 19, 0))
        self.assertEqual(result.overtime_minutes, 60)

    def test_overtime_is_not_capped_by_default(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance("Alice", "u1", date(2026, 5, 6), "A 09:30-18:30"),
            [
                PunchRecord("Alice", "u1", datetime(2026, 5, 6, 8, 50), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 5, 6, 22, 30), "正常", 2),
            ],
        )

        self.assertEqual(result.standard_end, datetime(2026, 5, 6, 18, 0))
        self.assertEqual(result.overtime_minutes, 240)

    def test_late_start_uses_fixed_19_00_end_without_shifting(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance("Alice", "u1", date(2026, 5, 6), "A 09:30-18:30"),
            [
                PunchRecord("Alice", "u1", datetime(2026, 5, 6, 10, 8), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 5, 7, 1, 24), "正常", 2),
            ],
        )

        self.assertEqual(result.standard_end, datetime(2026, 5, 6, 19, 0))
        self.assertEqual(result.overtime_start, datetime(2026, 5, 6, 19, 30))
        self.assertEqual(result.overtime_minutes, 354)
        self.assertEqual(result.late_minutes, 8)

    def test_evening_only_counts_actual_overtime_and_keeps_lateness_after_approval(self):
        for kind in ("事假", "外出", "出差"):
            with self.subTest(kind=kind):
                result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 7, 1), "A 09:30-18:30", start_time_text="20:00", end_time_text="22:00",
                    approval_text=f"{kind}07-01 09:00到07-01 18:00",
                ), [])
                self.assertEqual(result.approved_non_punch_minutes, 450)
                self.assertEqual(result.late_minutes, 120)
                self.assertEqual(result.overtime_start, datetime(2026, 7, 1, 20))
                self.assertEqual(result.overtime_minutes, 120)
                self.assertFalse(result.approval_review_reason)

    def test_next_day_only_counts_actual_span_without_lateness(self):
        result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 7, 1), "A 09:30-18:30", start_time_text="次日 00:30", end_time_text="次日 02:00",
        ), [])
        self.assertEqual(result.work_date, date(2026, 7, 1))
        self.assertEqual(result.late_minutes, 0)
        self.assertEqual(result.overtime_start, datetime(2026, 7, 2, 0, 30))
        self.assertEqual(result.overtime_minutes, 90)

    def test_partial_leave_reduces_late_minutes_without_holding_evening_overtime(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance(
                "Alice",
                "u1",
                date(2026, 7, 1),
                "A 09:30-18:30",
                approval_text="事假07-01 10:00到07-01 12:00 2小时",
            ),
            [
                PunchRecord("Alice", "u1", datetime(2026, 7, 1, 12, 48), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 7, 1, 22, 0), "正常", 2),
            ],
        )

        self.assertEqual(result.approved_leave_minutes, 120)
        self.assertEqual(result.late_raw_minutes, 120)
        self.assertEqual(result.late_leave_exempt_minutes, 120)
        self.assertEqual(result.late_minutes, 0)
        self.assertEqual(result.actual_overtime_minutes, 150)
        self.assertEqual(result.reminded_overtime_minutes, 0)
        self.assertEqual(result.overtime_minutes, 150)
        self.assertEqual(result.leave_deductible_minutes, 120)
        self.assertFalse(result.leave_review_reason)

    def test_leave_minutes_are_split_by_type_and_fixed_lunch_is_removed(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance(
                "Alice",
                "u1",
                date(2026, 7, 1),
                "A 09:30-18:30",
                approval_text=(
                    "年假07-01 10:00到07-01 13:00 3小时，"
                    "事假07-01 13:30到07-01 15:00 1.5小时"
                ),
            ),
            [],
        )

        self.assertEqual(result.approved_leave_minutes, 270)
        self.assertEqual(result.leave_work_minutes, 210)
        self.assertEqual(result.leave_minutes_by_type, {"事假": 90, "年假": 120})
        self.assertEqual(result.leave_non_deductible_minutes, 120)
        self.assertEqual(result.leave_deductible_minutes, 90)

    def test_overlapping_leave_types_are_reported_for_hr_review(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance(
                "Alice",
                "u1",
                date(2026, 7, 1),
                "A 09:30-18:30",
                approval_text=(
                    "年假07-01 10:00到07-01 13:00 3小时，"
                    "事假07-01 11:00到07-01 12:00 1小时"
                ),
            ),
            [],
        )

        self.assertEqual(result.leave_overlap_minutes, 60)
        self.assertEqual(result.leave_work_minutes, 120)
        self.assertEqual(result.leave_non_deductible_minutes, 60)
        self.assertEqual(result.leave_deductible_minutes, 0)
        self.assertEqual(result.leave_unclassified_minutes, 60)
        self.assertIn("年假/事假", result.leave_overlap_types)
        self.assertIn("请 HR 确认", result.leave_review_reason)

    def test_daily_limit_keeps_earliest_minutes_regardless_of_approval_order(self):
        for morning, afternoon, leave_minutes, business_minutes in (
            ("事假", "年假", {"事假": 180, "年假": 270}, 0),
            ("事假", "外出", {"事假": 180}, 270),
            ("出差", "事假", {"事假": 270}, 180),
        ):
            with self.subTest(morning=morning, afternoon=afternoon):
                result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 7, 1), "A 09:30-18:30",
                    approval_text=f"{afternoon}07-01 13:30到07-01 19:00，{morning}07-01 09:00到07-01 12:00",
                ), [])
                self.assertEqual(result.leave_minutes_by_type, leave_minutes)
                self.assertEqual(result.leave_deductible_minutes, leave_minutes["事假"])
                self.assertEqual(result.business_attendance_minutes, business_minutes)
                self.assertEqual(result.approved_non_punch_minutes, 450)

    def test_overlap_beyond_daily_cap_is_reported_without_changing_payroll(self):
        result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 7, 1), "A 09:30-18:30",
            approval_text="事假07-01 09:00到07-01 19:00，年假07-01 18:00到07-01 19:00",
        ), [])
        self.assertEqual(result.leave_work_minutes, 450)
        self.assertEqual(result.leave_deductible_minutes, 450)
        self.assertEqual(result.leave_unclassified_minutes, 0)
        self.assertEqual(result.leave_overlap_minutes, 60)
        self.assertIn("年假/事假", result.leave_review_reason)

    def test_outside_work_and_lunch_do_not_exempt_punches(self):
        result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 7, 1), "A 09:30-18:30",
            approval_text="事假07-01 00:00到07-01 07:30，外出07-01 12:00到07-01 13:30，年假07-01 18:00到07-01 21:00",
        ), [])
        self.assertEqual(result.leave_minutes_by_type, {"年假": 60})
        self.assertEqual(result.approved_non_punch_minutes, 60)
        self.assertEqual(result.business_attendance_minutes, 0)

    def test_lunch_break_is_not_counted_as_late_after_leave(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance(
                "Alice",
                "u1",
                date(2026, 7, 1),
                "A 09:30-18:30",
                approval_text="事假07-01 10:00到07-01 12:00 2小时",
            ),
            [
                PunchRecord("Alice", "u1", datetime(2026, 7, 1, 13, 45), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 7, 1, 19, 0), "正常", 2),
            ],
        )

        self.assertEqual(result.late_raw_minutes, 135)
        self.assertEqual(result.late_leave_exempt_minutes, 120)
        self.assertEqual(result.late_minutes, 15)

    def test_multiday_leave_is_clipped_to_the_attendance_date(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance(
                "Alice",
                "u1",
                date(2026, 5, 9),
                "A 09:30-18:30",
                approval_text="年假05-08 09:30到05-22 18:30 12天",
            ),
            [],
        )

        self.assertEqual(result.approved_leave_minutes, 1440)
        self.assertEqual(result.leave_work_minutes, 450)
        self.assertEqual(result.leave_non_deductible_minutes, 450)

    def test_multiday_leave_excludes_rest_days(self):
        rule = OvertimeRule(AppConfig())
        results = []
        for offset in range(8):
            day = date(2026, 8, 15) + timedelta(days=offset)
            results.append(rule.calculate(DailyAttendance(
                "Alice", "u1", day, "休息" if day.weekday() >= 5 else "A 09:30-18:30",
                approval_text="年假08-15 08:05到08-22 08:05 37.5小时",
            ), []))
        self.assertEqual(sum(item.leave_work_minutes for item in results), 2250)
        self.assertTrue(all(item.leave_work_minutes == 0 for item in results if item.work_date.weekday() >= 5))

    def test_marriage_leave_is_fully_paid_across_a_weekend(self):
        rule = OvertimeRule(AppConfig())
        for day in range(4, 11):
            with self.subTest(day=day):
                rest = day in (7, 8)
                result = rule.calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 11, day), "休息" if rest else "A 09:30-18:30",
                    approval_text="婚假11-04 09:30到11-10 18:30 5天",
                ), [])
                self.assertEqual(result.leave_non_deductible_minutes, 0 if rest else 450)
                self.assertEqual(result.leave_deductible_minutes, 0)
                self.assertEqual(result.leave_unclassified_minutes, 0)
                self.assertFalse(result.leave_review_reason)

    def test_business_trip_is_attendance(self):
        rule = OvertimeRule(AppConfig())
        for kind in ("外出", "出差"):
            with self.subTest(kind=kind):
                result = rule.calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 8, 3), "A 09:30-18:30",
                    approval_text=f"{kind}08-03 09:00到08-03 12:00 2.5小时",
                ), [])
                self.assertEqual(result.business_attendance_minutes, 180)
                self.assertEqual(result.leave_work_minutes, 0)
                self.assertEqual(result.leave_deductible_minutes, 0)

    def test_sick_leave_is_unpaid_and_generic_leave_still_requires_review(self):
        rule = OvertimeRule(AppConfig())
        for kind, deductible, pending in (("病假", 180, 0), ("请假", 0, 180)):
            with self.subTest(kind=kind):
                result = rule.calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 8, 3), "A 09:30-18:30",
                    approval_text=f"{kind}08-03 09:00到08-03 12:00 3小时",
                ), [])
                self.assertEqual(result.leave_minutes_by_type, {kind: 180})
                self.assertEqual(result.leave_deductible_minutes, deductible)
                self.assertEqual(result.leave_unclassified_minutes, pending)
                self.assertEqual(result.leave_non_deductible_minutes, 0)
                self.assertEqual(bool(result.leave_review_reason), bool(pending))

    def test_leave_uses_interval_minus_lunch_without_clipping_to_displayed_shift(self):
        result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 8, 3), "A 09:30-18:30",
            approval_text="事假08-03 09:00到08-03 18:00 7小时",
        ), [])
        self.assertEqual(result.leave_work_minutes, 450)
        self.assertEqual(result.leave_deductible_minutes, 450)

    def test_additional_daily_punches_use_first_and_last_valid_punch(self):
        result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 8, 15), "休息",
            start_time_text="10:43", end_time_text="18:07",
            additional_punches=(("18:19", "正常"), ("20:00", "打卡无效:已更新")),
            approval_text="加班08-15 10:43到08-15 18:07 7.4小时",
        ), [])
        self.assertEqual(result.actual_overtime_minutes, 366)
        self.assertEqual(result.overtime_minutes, 354)
        self.assertEqual(result.overtime_end, datetime(2026, 8, 15, 18, 7))
        self.assertEqual(result.approval_overtime_minutes, 354)

    def test_duplicate_timestamp_is_not_a_punch_pair(self):
        punch = PunchRecord("Alice", "u1", datetime(2026, 8, 3, 10), "正常", 4)
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance("Alice", "u1", date(2026, 8, 3), "A 09:30-18:30"), [punch, punch]
        )
        self.assertFalse(result.punch_pair_complete)
        self.assertEqual(result.overtime_minutes, 0)

    def test_single_raw_punch_is_preserved_when_daily_fallback_is_empty(self):
        punch = PunchRecord("Alice", "u1", datetime(2026, 8, 3, 10, 15), "正常", 4)
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance("Alice", "u1", date(2026, 8, 3), "A 09:30-18:30"), [punch]
        )
        self.assertEqual(result.first_clock_in, punch.occurred_at)
        self.assertFalse(result.punch_pair_complete)

    def test_overlapping_overtime_approvals_are_counted_once(self):
        result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 8, 1), "休息",
            start_time_text="09:00", end_time_text="18:00",
            approval_text="加班08-01 09:00到08-01 18:00，加班08-01 09:00到08-01 18:00",
        ), [])
        self.assertEqual(result.approval_overtime_minutes, 450)
        self.assertEqual(result.approval_difference_minutes, 0)

    def test_weekday_rest_shift_is_not_a_statutory_holiday(self):
        result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 8, 3), "休息", start_time_text="10:00", end_time_text="18:00",
        ), [])
        self.assertEqual(result.overtime_type, "休息日")

    def test_late_leave_overlap_does_not_create_negative_exemption_before_lunch(self):
        result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 8, 3), "A 09:30-18:30",
            start_time_text="10:15", end_time_text="18:30",
            approval_text="事假08-03 10:00到08-03 12:00 2小时",
        ), [])
        self.assertEqual(result.late_raw_minutes, 15)
        self.assertEqual(result.late_leave_exempt_minutes, 15)
        self.assertEqual(result.late_minutes, 0)

    def test_cross_midnight_clock_out_counts_for_the_attendance_date(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance("Alice", "u1", date(2026, 5, 6), "A 09:30-18:30"),
            [
                PunchRecord("Alice", "u1", datetime(2026, 5, 6, 10, 8), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 5, 7, 1, 24), "正常", 2),
            ],
        )

        self.assertEqual(result.standard_end, datetime(2026, 5, 6, 19, 0))
        self.assertEqual(result.overtime_start, datetime(2026, 5, 6, 19, 30))
        self.assertEqual(result.overtime_minutes, 354)

    def test_daily_fallback_interprets_next_day_clock_out(self):
        punches = fallback_punches(
            DailyAttendance(
                "Alice",
                "u1",
                date(2026, 5, 6),
                "A 09:30-18:30",
                start_time_text="10:08",
                end_time_text="次日 01:24",
            )
        )

        self.assertEqual(
            [punch.occurred_at for punch in punches],
            [datetime(2026, 5, 6, 10, 8), datetime(2026, 5, 7, 1, 24)],
        )

    def test_short_punches_use_daily_direction_and_thirty_minutes_can_pair(self):
        rule = OvertimeRule(AppConfig())
        first = datetime(2026, 5, 6, 10, 8)
        last = first + timedelta(minutes=29, seconds=59)
        punches = [PunchRecord("Alice", "u1", stamp, "正常", i) for i, stamp in enumerate((first, last))]
        for start, end, direction, clock_in, clock_out, late in (
            ("10:37:59", "", "上班", first, None, 8),
            ("", "10:08", "下班", None, last, 0),
            ("", "", "不明", None, None, 0),
            ("10:08", "10:37:59", "不明", None, None, 0),
        ):
            with self.subTest(start=start, end=end):
                day = DailyAttendance("Alice", "u1", first.date(), "A 09:30-18:30", start_time_text=start, end_time_text=end)
                result = rule.calculate(day, punches)
                self.assertFalse(result.punch_pair_complete)
                self.assertTrue(result.short_punch_group)
                self.assertEqual(result.single_punch_direction, direction)
                self.assertEqual(result.first_clock_in, clock_in)
                self.assertEqual(result.last_clock_out, clock_out)
                self.assertEqual(result.late_minutes, late)
        result = rule.calculate(DailyAttendance(
            "Alice", "u1", first.date(), "A 09:30-18:30", start_time_text="10:08", end_time_text="10:38",
        ), [])
        self.assertTrue(result.punch_pair_complete)
        self.assertEqual(result.late_minutes, 8)

    def test_incomplete_punch_pair_is_not_calculation_ready(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance("Alice", "u1", date(2026, 5, 6), "A 09:30-18:30"),
            [PunchRecord("Alice", "u1", datetime(2026, 5, 6, 9, 30), "正常", 1)],
        )

        self.assertFalse(result.punch_pair_complete)
        self.assertEqual(result.overtime_minutes, 0)
        self.assertIn("有效上下班打卡不足", result.notes)

    def test_rest_day_deducts_fixed_lunch_but_not_dinner(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance(
                "Alice",
                "u1",
                date(2026, 7, 11),
                "休息",
                approval_text="加班07-11 09:45到07-11 19:00",
            ),
            [
                PunchRecord("Alice", "u1", datetime(2026, 7, 11, 9, 45), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 7, 11, 19, 0), "正常", 2),
            ],
        )

        self.assertEqual(result.overtime_type, "休息日")
        self.assertEqual(result.raw_overtime_minutes, 555)
        self.assertEqual(result.lunch_break_minutes, 90)
        self.assertEqual(result.dinner_break_minutes, 0)
        self.assertEqual(result.overtime_minutes, 465)
        self.assertEqual(result.approval_overtime_minutes, 465)
        self.assertEqual(result.approval_difference_minutes, 0)
        self.assertEqual(result.approval_review_reason, "")

    def test_approval_within_tolerance_uses_actual_rest_day_minutes(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance(
                "Alice",
                "u1",
                date(2026, 7, 18),
                "休息",
                approval_text="加班07-18 11:05到07-18 18:27",
            ),
            [
                PunchRecord("Alice", "u1", datetime(2026, 7, 18, 11, 5), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 7, 18, 18, 26), "正常", 2),
            ],
        )

        self.assertEqual(result.overtime_minutes, 351)
        self.assertEqual(result.approval_overtime_minutes, 352)
        self.assertEqual(result.approval_difference_minutes, 1)
        self.assertEqual(result.approval_review_reason, "")

    def test_approval_limits_credit_and_only_late_arrival_and_early_departure_warn(self):
        for start, end, error, expected, warn in (
            ("07:10", "20:00", 0, 570, False),
            ("08:05", "19:00", 5, 565, False),
            ("08:30", "18:30", 60, 510, False),
            ("08:30", "18:29", 61, 509, True),
            ("08:03", "20:04", 3, 567, False),
            ("07:16", "17:47", 73, 497, True),
        ):
            with self.subTest(start=start, end=end):
                result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 7, 18), "休息",
                    start_time_text=start, end_time_text=end,
                    approval_text="加班07-18 08:00到07-18 19:00",
                ), [])
                self.assertEqual(result.approval_checks[0].time_error_minutes, error)
                self.assertEqual(result.overtime_minutes, expected)
                self.assertEqual(bool(result.approval_review_reason), warn)
                self.assertEqual(result.reminded_overtime_minutes, expected if warn else 0)

    def test_clipped_rest_interval_applies_breaks_and_rounding_to_overlap_only(self):
        config = AppConfig(
            rest_day=RestDayConfig(approval_difference_tolerance_minutes=0, dinner_break_minutes=30),
            overtime=OvertimeConfig(rounding_unit_minutes=15),
        )
        result = OvertimeRule(config).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 7, 18), "休息", start_time_text="09:00", end_time_text="18:45",
            approval_text="加班07-18 13:10到07-18 17:00，加班07-18 16:00到07-18 18:46",
        ), [])
        self.assertEqual(result.actual_overtime_minutes, 480)
        self.assertEqual((result.lunch_break_minutes, result.dinner_break_minutes), (20, 15))
        self.assertEqual(result.overtime_minutes, 300)
        self.assertEqual(result.reminded_overtime_minutes, 300)

    def test_multiple_requests_credit_only_the_union_of_covered_work(self):
        for approval, expected, reminder in (
            ("加班07-18 09:00到07-18 12:00，加班07-18 13:30到07-18 18:00", 450, False),
            ("加班07-18 09:00到07-18 11:59，加班07-18 13:30到07-18 18:00", 449, True),
            ("加班07-18 09:00到07-18 10:00，加班07-18 17:00到07-18 18:00", 120, True),
            ("加班07-18 09:00到07-18 10:00，加班07-18 10:00到07-18 18:00", 450, False),
            ("加班07-18 08:30到07-18 08:50，加班07-18 10:00到07-18 18:00", 390, True),
        ):
            with self.subTest(approval=approval):
                result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 7, 18), "休息",
                    start_time_text="09:00", end_time_text="18:00", approval_text=approval,
                ), [])
                self.assertEqual(result.overtime_minutes, expected)
                self.assertEqual(bool(result.approval_review_reason), reminder)
                self.assertEqual(result.actual_overtime_minutes, 450)

    def test_no_overlap_credits_actual_time_with_reminder_even_within_tolerance(self):
        config = AppConfig(workday=WorkdayConfig(punch_pair_min_gap_minutes=10))
        result = OvertimeRule(config).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 7, 18), "休息",
            start_time_text="09:00", end_time_text="09:10", approval_text="加班07-18 09:15到07-18 09:25",
        ), [])
        self.assertEqual(result.overtime_minutes, 10)
        self.assertIn("没有重合", result.approval_review_reason)

    def test_multiday_approval_uses_each_days_punches_once(self):
        for day, minutes in ((18, 120), (19, 450), (20, 60)):
            with self.subTest(day=day):
                result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 7, day), "休息", start_time_text="09:00", end_time_text="18:00",
                    approval_text="加班07-18 16:00到07-20 10:00",
                ), [])
                self.assertEqual(result.overtime_minutes, minutes)
                self.assertIn("跨多日", result.approval_review_reason)
                self.assertIsNone(result.approval_overtime_minutes)

    def test_zero_after_clipping_does_not_fall_back_to_the_full_punch_interval(self):
        for start, end in (("12:00", "13:30"), ("09:10", "09:19")):
            result = OvertimeRule(AppConfig(overtime=OvertimeConfig(min_overtime_minutes=10))).calculate(
                DailyAttendance(
                    "Alice", "u1", date(2026, 7, 18), "休息", start_time_text="09:00", end_time_text="18:00",
                    approval_text=f"加班07-18 {start}到07-18 {end}",
                ), [],
            )
            self.assertEqual(result.actual_overtime_minutes, 450)
            self.assertEqual(result.overtime_minutes, 0)

    def test_invalid_daily_card_cannot_decide_short_group_direction(self):
        day = DailyAttendance(
            "Alice", "u1", date(2026, 7, 1), "A 09:30-18:30",
            start_time_text="10:15", start_result="打卡无效", end_time_text="10:20", end_result="正常",
        )
        punches = [PunchRecord("Alice", "u1", datetime(2026, 7, 1, 10, m), "正常", m) for m in (15, 20)]
        result = OvertimeRule(AppConfig()).calculate(day, punches)
        self.assertEqual(result.single_punch_direction, "下班")
        self.assertIsNone(result.first_clock_in)
        self.assertEqual(result.last_clock_out, punches[-1].occurred_at)

    def test_rest_day_removes_exact_lunch_overlap_before_counting_whole_minutes(self):
        for end, minutes in (("13:30:59", 0), ("13:31:00", 1)):
            result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
                "Alice", "u1", date(2026, 7, 18), "休息", start_time_text="12:00:01", end_time_text=end,
            ), [])
            self.assertEqual(result.actual_overtime_minutes, minutes)
            self.assertEqual(result.overtime_minutes, minutes)

    def test_rest_day_lunch_only_needs_no_approval(self):
        result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 7, 18), "休息", start_time_text="12:00", end_time_text="13:30",
        ), [])
        self.assertTrue(result.punch_pair_complete)
        self.assertEqual(result.lunch_break_minutes, 90)
        self.assertEqual(result.actual_overtime_minutes, 0)
        self.assertFalse(result.approval_review_reason)

    def test_leave_and_business_overlap_excludes_lunch_and_counts_each_minute_once(self):
        result = OvertimeRule(AppConfig()).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 7, 18), "A 09:30-18:30",
            approval_text="事假07-18 10:00到07-18 14:00，外出07-18 11:00到07-18 14:00，出差07-18 11:30到07-18 14:00",
        ), [])
        self.assertIn("请假与外出/出差重叠 90 分钟", result.leave_review_reason)
        self.assertEqual(result.leave_deductible_minutes, 150)
        self.assertEqual(result.business_attendance_minutes, 0)
        self.assertEqual(result.business_leave_overlap_minutes, 90)
        self.assertEqual(result.approved_non_punch_minutes, 150)
        lunch = OvertimeRule(AppConfig()).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 7, 18), "A 09:30-18:30",
            approval_text="事假07-18 10:00到07-18 13:30，出差07-18 12:00到07-18 18:00",
        ), [])
        self.assertFalse(lunch.leave_review_reason)

    def test_leave_review_does_not_block_workday_overtime(self):
        day = DailyAttendance(
            "Alice", "u1", date(2026, 7, 1), "A 09:30-18:30",
            start_time_text="09:30", end_time_text="20:00",
            approval_text="病假07-01 10:00到07-01 12:00，外出07-01 11:00到07-01 12:00",
        )
        result = OvertimeRule(AppConfig()).calculate(day, [])
        self.assertEqual(result.overtime_minutes, 60)
        self.assertEqual(result.reminded_overtime_minutes, 0)
        self.assertIn("重叠 60 分钟", result.leave_review_reason)
        self.assertEqual(result.leave_deductible_minutes, 120)
        self.assertNotIn("工资分类未确认", result.leave_review_reason)
        self.assertNotIn("是否可同时计薪", result.leave_review_reason)

    def test_approval_over_tolerance_warns_and_preserves_actual_for_audit(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance(
                "Alice",
                "u1",
                date(2026, 7, 18),
                "休息",
                approval_text="加班07-18 09:00到07-18 18:00",
            ),
            [
                PunchRecord("Alice", "u1", datetime(2026, 7, 18, 11, 5), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 7, 18, 18, 26), "正常", 2),
            ],
        )

        self.assertEqual(result.actual_overtime_minutes, 351)
        self.assertEqual(result.reminded_overtime_minutes, 325)
        self.assertEqual(result.overtime_minutes, 325)
        self.assertEqual(result.approval_overtime_minutes, 450)
        self.assertEqual(result.approval_difference_minutes, 99)
        self.assertIn("超过 60 分钟容差", result.approval_review_reason)

    def test_workday_overtime_needs_no_approval_when_switch_is_off(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance(
                "Alice",
                "u1",
                date(2026, 7, 1),
                "A 09:30-18:30",
                approval_text="加班07-01 20:00到07-01 22:00",
            ),
            [
                PunchRecord("Alice", "u1", datetime(2026, 7, 1, 9, 49), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 7, 1, 22, 4), "正常", 2),
            ],
        )

        self.assertEqual(result.overtime_minutes, 165)
        self.assertIsNone(result.approval_overtime_minutes)
        self.assertIsNone(result.approval_difference_minutes)
        self.assertEqual(result.approval_review_reason, "")

    def test_workday_switch_warns_but_counts_unapproved_overtime(self):
        config = AppConfig(workday=WorkdayConfig(require_overtime_approval=True))
        result = OvertimeRule(config).calculate(DailyAttendance(
            "Alice", "u1", date(2026, 7, 1), "A 09:30-18:30", start_time_text="20:00", end_time_text="22:00",
            approval_text="事假07-01 09:00到07-01 18:00",
        ), [])
        self.assertEqual(result.late_minutes, 120)
        self.assertEqual(result.leave_deductible_minutes, 450)
        self.assertEqual(result.reminded_overtime_minutes, 120)
        self.assertEqual(result.overtime_minutes, 120)
        self.assertIn("工作日", result.approval_review_reason)
        self.assertIn("未找到", result.approval_review_reason)

    def test_workday_approval_uses_personal_flexible_end(self):
        rule = OvertimeRule(AppConfig(workday=WorkdayConfig(require_overtime_approval=True)))
        for start, credited, error in (("09:00", 210, 0), ("10:00", 150, 45)):
            with self.subTest(start=start):
                result = rule.calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 7, 1), "A 09:30-18:30", start_time_text=start, end_time_text="22:00",
                    approval_text="加班07-01 18:15到07-01 22:00",
                ), [])
                self.assertEqual(result.overtime_minutes, credited)
                self.assertEqual(result.approval_checks[0].time_error_minutes, error)
                self.assertEqual(result.reminded_overtime_minutes, 0)

    def test_workday_compares_flexible_end_but_credits_only_after_dinner(self):
        rule = OvertimeRule(AppConfig(workday=WorkdayConfig(require_overtime_approval=True)))
        for start, end, error, expected in (
            ("18:15", "22:00", 0, 195),
            ("18:45", "22:00", 0, 195),
            ("18:45", "22:10", 10, 195),
            ("19:15", "21:15", 0, 120),
        ):
            with self.subTest(start=start, end=end):
                result = rule.calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 7, 1), "A 09:30-18:30", start_time_text="09:15", end_time_text="22:00",
                    approval_text=f"加班07-01 {start}到07-01 {end}",
                ), [])
                self.assertEqual(result.standard_end, datetime(2026, 7, 1, 18, 15))
                self.assertEqual(result.overtime_start.strftime("%H:%M"), max("18:45", start))
                self.assertEqual(result.approval_checks[0].time_error_minutes, error)
                self.assertEqual(result.overtime_minutes, expected)
                self.assertEqual(result.reminded_overtime_minutes, 0)

    def test_workday_approval_uses_actual_evening_and_next_day_cards(self):
        rule = OvertimeRule(AppConfig(workday=WorkdayConfig(require_overtime_approval=True)))
        for start, end, approval, expected in (
            ("20:00", "22:00", "加班07-01 20:00到07-01 22:00", 120),
            ("次日 00:30", "次日 02:00", "加班07-02 00:30到07-02 02:00", 90),
        ):
            with self.subTest(start=start):
                result = rule.calculate(DailyAttendance(
                    "Alice", "u1", date(2026, 7, 1), "A 09:30-18:30", start_time_text=start, end_time_text=end,
                    approval_text=approval,
                ), [])
                self.assertEqual(result.overtime_minutes, expected)
                self.assertFalse(result.approval_review_reason)

    def test_rest_day_punches_without_overtime_approval_require_review(self):
        result = OvertimeRule(AppConfig()).calculate(
            DailyAttendance("Alice", "u1", date(2026, 7, 11), "休息"),
            [
                PunchRecord("Alice", "u1", datetime(2026, 7, 11, 14, 0), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 7, 11, 18, 0), "正常", 2),
            ],
        )

        self.assertEqual(result.reminded_overtime_minutes, 240)
        self.assertEqual(result.overtime_minutes, 240)
        self.assertTrue(result.has_overtime)
        self.assertIn("未找到可解析的加班申请", result.approval_review_reason)

    def test_non_workday_dinner_is_not_deducted_by_default(self):
        config = AppConfig(
            rest_day=RestDayConfig(holiday_dates=(date(2026, 10, 1),)),
        )
        result = OvertimeRule(config).calculate(
            DailyAttendance("Alice", "u1", date(2026, 10, 1), "休息"),
            [
                PunchRecord("Alice", "u1", datetime(2026, 10, 1, 9, 45), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 10, 1, 20, 30), "正常", 2),
            ],
        )

        self.assertEqual(result.overtime_type, "节假日")
        self.assertEqual(result.lunch_break_minutes, 90)
        self.assertEqual(result.dinner_break_minutes, 0)
        self.assertEqual(result.reminded_overtime_minutes, 555)
        self.assertEqual(result.overtime_minutes, 555)

    def test_explicit_holiday_date_overrides_workday_shift(self):
        config = AppConfig(
            rest_day=RestDayConfig(holiday_dates=(date(2026, 10, 1),)),
        )
        result = OvertimeRule(config).calculate(
            DailyAttendance("Alice", "u1", date(2026, 10, 1), "A 09:30-18:30"),
            [
                PunchRecord("Alice", "u1", datetime(2026, 10, 1, 9, 45), "正常", 1),
                PunchRecord("Alice", "u1", datetime(2026, 10, 1, 20, 30), "正常", 2),
            ],
        )

        self.assertEqual(result.overtime_type, "节假日")
        self.assertEqual(result.lunch_break_minutes, 90)
        self.assertEqual(result.dinner_break_minutes, 0)
        self.assertEqual(result.reminded_overtime_minutes, 555)
        self.assertEqual(result.overtime_minutes, 555)

    def test_incomplete_holiday_record_uses_unified_non_workday_dinner_config(self):
        config = AppConfig(
            rest_day=RestDayConfig(holiday_dates=(date(2026, 10, 1),)),
        )
        result = OvertimeRule(config).calculate(
            DailyAttendance("Alice", "u1", date(2026, 10, 1), "休息"),
            [],
        )

        self.assertFalse(result.punch_pair_complete)
        self.assertEqual(result.overtime_type, "节假日")
        self.assertEqual(result.dinner_break_minutes, 0)

    def test_monthly_late_grace_uses_date_order_within_employee_and_month(self):
        config = AppConfig()
        rule = OvertimeRule(config)
        results = [
            rule.calculate(DailyAttendance("Alice", user_id, day, "A", start_time_text=start), [])
            for user_id, day, start in (
                ("u1", date(2026, 7, 3), "10:08"),
                ("u1", date(2026, 8, 1), "10:08"),
                ("u2", date(2026, 7, 3), "10:08"),
                ("u1", date(2026, 7, 2), "09:45"),
                ("u1", date(2026, 7, 1), "10:25"),
            )
        ]

        allocated = AttendanceAnalyzer(config)._allocate_monthly_late_grace(results)

        self.assertEqual([item.late_occurrence_number for item in allocated], [2, 1, 1, 0, 1])
        self.assertEqual([item.late_grace_minutes for item in allocated], [5, 8, 8, 0, 25])
        self.assertEqual(allocated[0].late_chargeable_minutes, 3)
        self.assertEqual(allocated[3].late_status, "无迟到")
        self.assertEqual(results[0].late_occurrence_number, 0)

    def test_monthly_late_grace_handles_45_minute_late(self):
        rule = OvertimeRule(AppConfig())
        results = []
        for day, start in ((date(2026, 7, 1), datetime(2026, 7, 1, 10, 45)),
                           (date(2026, 7, 2), datetime(2026, 7, 2, 10, 10))):
            results.append(
                rule.calculate(
                    DailyAttendance("Alice", "u1", day, "A"),
                    [
                        PunchRecord("Alice", "u1", start, "正常", 1),
                        PunchRecord("Alice", "u1", datetime(day.year, day.month, day.day, 19, 0), "正常", 2),
                    ],
                )
            )

        allocated = AttendanceAnalyzer(AppConfig())._allocate_monthly_late_grace(results)

        self.assertEqual(allocated[0].late_minutes, 45)
        self.assertEqual(allocated[0].late_grace_minutes, 30)
        self.assertEqual(allocated[0].late_chargeable_minutes, 15)
        self.assertEqual(allocated[1].late_minutes, 10)
        self.assertEqual(allocated[1].late_grace_minutes, 0)
        self.assertEqual(allocated[1].late_chargeable_minutes, 10)

    def test_monthly_late_grace_handles_four_one_minute_lates(self):
        rule = OvertimeRule(AppConfig())
        results = []
        for day_number in range(1, 5):
            day = date(2026, 7, day_number)
            results.append(
                rule.calculate(
                    DailyAttendance("Alice", "u1", day, "A"),
                    [
                        PunchRecord("Alice", "u1", datetime(2026, 7, day_number, 10, 1), "正常", 1),
                        PunchRecord("Alice", "u1", datetime(2026, 7, day_number, 19, 0), "正常", 2),
                    ],
                )
            )

        allocated = AttendanceAnalyzer(AppConfig())._allocate_monthly_late_grace(results)

        self.assertEqual([item.late_chargeable_minutes for item in allocated], [0, 0, 0, 1])


if __name__ == "__main__":
    unittest.main()
