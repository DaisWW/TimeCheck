from __future__ import annotations

from dataclasses import replace
from datetime import date, datetime, time, timedelta

from .approval import (
    BUSINESS_ATTENDANCE_TYPES,
    LeaveApprovalInterval,
    overlapping_interval_minutes,
    parse_leave_approval_intervals,
    parse_overtime_approval_intervals,
)
from .config import AppConfig
from .excel_reader import fallback_punches
from .models import DailyAttendance, OvertimeApprovalCheck, OvertimeResult, PunchRecord
from .time_utils import minutes_between, parse_shift_times, round_minutes


NON_DEDUCTIBLE_LEAVE_TYPES = frozenset({"年假", "调休"})
DEDUCTIBLE_LEAVE_TYPES = frozenset({"事假"})


class OvertimeRule:
    def __init__(self, config: AppConfig):
        self._config = config

    def calculate(
        self, day: DailyAttendance, raw_punches: list[PunchRecord], *, carried_leave: tuple[LeaveApprovalInterval, ...] = ()
    ) -> OvertimeResult:
        if not day.shift.strip():
            return replace(self._empty_result(day, "无排班，跳过统计"), overtime_type="未排班", required_work_minutes=0)
        notes: list[str] = []
        overtime_type = self._overtime_type(day)
        raw_punch_count = len(raw_punches)
        punches = self._valid_punches(raw_punches)
        valid_raw_punch_count = len(punches)
        used_daily_fallback = False
        daily = None
        if not punches or punches[0].occurred_at == punches[-1].occurred_at:
            daily = self._valid_punches(fallback_punches(day))
            extra = [p for p in daily if not punches or p.occurred_at != punches[0].occurred_at]
            if extra:
                punches = sorted(punches + extra, key=lambda p: p.occurred_at)
                notes.append("原始记录不足，合并每日统计的有效打卡")
                used_daily_fallback = True

        first_clock_in = punches[0].occurred_at if punches else None
        distinct = bool(punches and first_clock_in != punches[-1].occurred_at)
        minimum_gap = timedelta(minutes=self._config.workday.punch_pair_min_gap_minutes)
        punch_pair_complete = distinct and punches[-1].occurred_at - first_clock_in >= minimum_gap
        direction = ""
        if punches and not punch_pair_complete:
            if daily is None:
                daily = self._valid_punches(fallback_punches(day))
            times = {p.occurred_at for p in punches}
            directions = {p.direction for p in daily if p.occurred_at in times}
            direction = directions.pop() if len(directions) == 1 else "不明"
        if direction == "下班" or (distinct and direction == "不明"):
            first_clock_in = None
        start_known = punch_pair_complete or direction == "上班"
        leave_intervals = parse_leave_approval_intervals(day.approval_text, day.work_date.year) if day.approval_text else []
        inherited = [item for item in carried_leave if item not in leave_intervals]
        leave_intervals.extend(inherited)
        late_raw_minutes, late_leave_exempt_minutes, late_company_exempt_minutes, late_minutes = self._late_minutes(
            day,
            overtime_type,
            first_clock_in,
            start_known,
            leave_intervals,
        )

        if overtime_type != "工作日" and not self._config.workday.count_non_workday_overtime:
            result = self._empty_result(
                day,
                "非工作日暂不统计加班",
                raw_punch_count,
                valid_raw_punch_count,
                used_daily_fallback,
                punch_pair_complete,
                first_clock_in,
                late_minutes,
            )
        elif not punch_pair_complete:
            holiday = self._config.company_holiday_on(day.work_date)
            no_attendance = not (
                raw_punch_count or day.start_time_text or day.end_time_text
                or any(text for text, _ in day.additional_punches) or "加班" in day.approval_text
            )
            result = self._empty_result(
                day,
                "公司全天放假，无需考勤" if holiday and holiday.period == "全天" and no_attendance else "有效上下班打卡不足",
                raw_punch_count,
                valid_raw_punch_count,
                used_daily_fallback,
                punch_pair_complete,
                first_clock_in,
                late_minutes,
            )
        elif overtime_type != "工作日":
            result = self._calculate_rest_day(
                day,
                punches,
                raw_punch_count,
                valid_raw_punch_count,
                used_daily_fallback,
                notes,
                late_minutes,
            )
        else:
            result = self._calculate_workday(
                day,
                punches,
                raw_punch_count,
                valid_raw_punch_count,
                used_daily_fallback,
                notes,
                late_minutes,
            )

        if direction:
            result = replace(
                result, single_punch_direction=direction, short_punch_group=distinct,
                last_clock_out=punches[-1].occurred_at if direction == "下班" else None,
            )
        if inherited:
            inherited.sort(key=lambda item: (item.start, item.end, item.kind))
            descriptions = "、".join(f"{i.kind}{i.start:%Y-%m-%d %H:%M}至{i.end:%Y-%m-%d %H:%M}" for i in inherited)
            result = replace(result, notes=result.notes + [f"沿用本文件跨天请假：{descriptions}"])
        return self._finalize_result(
            day,
            result,
            punches,
            leave_intervals,
            late_raw_minutes,
            late_leave_exempt_minutes,
            late_company_exempt_minutes,
        )

    def _finalize_result(
        self,
        day: DailyAttendance,
        result: OvertimeResult,
        punches: list[PunchRecord],
        leave_intervals,
        late_raw_minutes: int,
        late_leave_exempt_minutes: int,
        late_company_exempt_minutes: int,
    ) -> OvertimeResult:
        holiday = self._config.company_holiday_on(day.work_date)
        work_start, work_end = self._work_bounds(day)
        required_minutes = self._config.workday.work_minutes if work_end > work_start else 0
        if holiday:
            if result.overtime_type == "工作日":
                required_minutes = min(minutes_between(work_start, work_end), self._config.workday.work_minutes)
            result = replace(
                result,
                company_holiday_period=holiday.period,
                company_holiday_note=holiday.note,
                notes=result.notes + [f"公司放假：{holiday.period}；{holiday.note}".rstrip("；")],
            )
            if result.overtime_type == "休息日" and holiday.period == "全天":
                result = replace(
                    result, company_holiday_overtime_minutes=result.overtime_minutes,
                    company_holiday_overtime_start=result.overtime_start,
                    company_holiday_overtime_end=result.overtime_end,
                )
            elif result.overtime_type == "休息日" and result.punch_pair_complete and result.last_clock_out:
                window = self._company_overtime_window(day, result.first_clock_in, result.last_clock_out)
                if window:
                    minutes = min(result.overtime_minutes, self._apply_minimum_and_round(self._approval_interval_minutes(*window)))
                    result = replace(
                        result, company_holiday_overtime_minutes=minutes,
                        company_holiday_overtime_start=window[0] if minutes else None,
                        company_holiday_overtime_end=window[1] if minutes else None,
                    )
        result = self._apply_approval_check(day, result)
        day_start = datetime.combine(day.work_date, time.min)
        day_end = day_start + timedelta(days=1)
        leave_intervals_only = [i for i in leave_intervals if i.kind not in BUSINESS_ATTENDANCE_TYPES]
        leave_breakdown = self._leave_breakdown(work_start, work_end, leave_intervals)
        leave_review_reasons: list[str] = []
        business_overlap = leave_breakdown["business_overlap"]
        if business_overlap:
            leave_review_reasons.append(f"请假与外出/出差重叠 {business_overlap} 分钟，重叠部分先计请假，请 HR 核对审批。")
        unclassified_types = set(leave_breakdown["minutes_by_type"]) - NON_DEDUCTIBLE_LEAVE_TYPES - DEDUCTIBLE_LEAVE_TYPES
        if unclassified_types:
            leave_review_reasons.append(f"{'、'.join(sorted(unclassified_types))}的工资分类未确认，请 HR 确认。")
        if leave_breakdown["overlap_minutes"]:
            counted = leave_breakdown["counted_overlap_minutes"]
            impact = f"其中 {counted} 分钟计入有效请假，工资分类待确认" if counted else "重叠部分在每日上限外，未计入有效请假"
            leave_review_reasons.append(
                f"不同请假类型区间重叠 {leave_breakdown['overlap_minutes']} 分钟"
                f"（{leave_breakdown['overlap_types']}），{impact}，请 HR 确认。"
            )
        return replace(
            result,
            approved_supplement_times=tuple(
                p.occurred_at.replace(second=0, microsecond=0) for p in punches if p.result == "补卡审批通过"
            ),
            leave_review_reason="；".join(leave_review_reasons),
            approved_leave_minutes=overlapping_interval_minutes(
                day_start,
                day_end,
                leave_intervals_only,
            ),
            leave_work_minutes=leave_breakdown["work_minutes"],
            leave_minutes_by_type=leave_breakdown["minutes_by_type"],
            leave_non_deductible_minutes=leave_breakdown["non_deductible_minutes"],
            leave_deductible_minutes=leave_breakdown["deductible_minutes"],
            leave_unclassified_minutes=leave_breakdown["unclassified_minutes"],
            business_attendance_minutes=leave_breakdown["business_minutes"],
            business_leave_overlap_minutes=business_overlap,
            approved_non_punch_minutes=leave_breakdown["work_minutes"] + leave_breakdown["business_minutes"],
            additional_punch_count=sum(bool(text) for text, _ in day.additional_punches),
            leave_overlap_minutes=leave_breakdown["overlap_minutes"],
            leave_overlap_types=leave_breakdown["overlap_types"],
            late_raw_minutes=late_raw_minutes,
            late_leave_exempt_minutes=late_leave_exempt_minutes,
            late_company_holiday_exempt_minutes=late_company_exempt_minutes,
            required_work_minutes=required_minutes,
        )

    def _leave_breakdown(self, day_start: datetime, day_end: datetime, intervals) -> dict:
        """请假与因公出勤在同一时间线上去重，共用每日时长上限。"""
        segments = self._effective_leave_segments(day_start, day_end, intervals)
        remaining = self._config.workday.work_minutes
        business_overlap = 0
        business_minutes = 0
        minutes_by_type: dict[str, int] = {}
        non_paid_minutes = 0
        deductible_minutes = 0
        unclassified_minutes = 0
        overlap_minutes = 0
        counted_overlap_minutes = 0
        overlap_types: set[str] = set()

        for start, end, kinds in segments:
            available = minutes_between(start, end)
            leave_kinds = kinds - BUSINESS_ATTENDANCE_TYPES
            # 审批冲突按完整工作时段提示，计薪和免打卡仅使用上限内的分钟。
            if leave_kinds and kinds & BUSINESS_ATTENDANCE_TYPES:
                business_overlap += available
            if len(leave_kinds) > 1:
                overlap_minutes += available
                overlap_types.add("/".join(sorted(leave_kinds, key=lambda kind: (kind not in NON_DEDUCTIBLE_LEAVE_TYPES, kind))))
            minutes = min(available, remaining)
            if not minutes:
                continue
            remaining -= minutes
            if not leave_kinds:
                business_minutes += minutes
                continue
            for kind in leave_kinds:
                minutes_by_type[kind] = minutes_by_type.get(kind, 0) + minutes

            if len(leave_kinds) > 1:
                counted_overlap_minutes += minutes
                unclassified_minutes += minutes
            elif leave_kinds & NON_DEDUCTIBLE_LEAVE_TYPES:
                non_paid_minutes += minutes
            elif leave_kinds & DEDUCTIBLE_LEAVE_TYPES:
                deductible_minutes += minutes
            else:
                unclassified_minutes += minutes

        return {
            "work_minutes": non_paid_minutes + deductible_minutes + unclassified_minutes,
            "business_minutes": business_minutes,
            "business_overlap": business_overlap,
            "minutes_by_type": dict(sorted(minutes_by_type.items())),
            "non_deductible_minutes": non_paid_minutes,
            "deductible_minutes": deductible_minutes,
            "unclassified_minutes": unclassified_minutes,
            "overlap_minutes": overlap_minutes,
            "counted_overlap_minutes": counted_overlap_minutes,
            "overlap_types": "、".join(sorted(overlap_types)),
        }

    def _effective_leave_segments(self, day_start: datetime, day_end: datetime, intervals):
        """Build disjoint, lunch-excluded segments carrying their leave types."""
        clipped = [
            LeaveApprovalInterval(
                kind=interval.kind,
                start=max(interval.start, day_start),
                end=min(interval.end, day_end),
            )
            for interval in intervals
            if interval.start < day_end and interval.end > day_start
        ]
        clipped = [interval for interval in clipped if interval.end > interval.start]
        if not clipped:
            return []

        boundaries = {day_start, day_end}
        for interval in clipped:
            boundaries.add(interval.start)
            boundaries.add(interval.end)

        lunch_start = datetime.combine(day_start.date(), self._config.rest_day.fixed_lunch_start)
        lunch_end = lunch_start + timedelta(minutes=self._config.rest_day.fixed_lunch_minutes)
        if lunch_start < day_end and lunch_end > day_start:
            boundaries.add(max(lunch_start, day_start))
            boundaries.add(min(lunch_end, day_end))

        ordered = sorted(boundaries)
        segments = []
        for start, end in zip(ordered, ordered[1:]):
            if end <= start:
                continue
            if start < lunch_end and end > lunch_start:
                continue
            kinds = frozenset(
                interval.kind
                for interval in clipped
                if interval.start < end and interval.end > start
            )
            if kinds:
                segments.append((start, end, kinds))
        return segments

    def _calculate_workday(
        self,
        day: DailyAttendance,
        punches: list[PunchRecord],
        raw_punch_count: int,
        valid_raw_punch_count: int,
        used_daily_fallback: bool,
        notes: list[str],
        late_minutes: int,
    ) -> OvertimeResult:
        first_clock_in = punches[0].occurred_at
        last_clock_out = punches[-1].occurred_at
        holiday = self._config.company_holiday_on(day.work_date)
        if holiday and holiday.period == "上午":
            standard_end = datetime.combine(day.work_date, parse_shift_times(day.shift)[1])
        elif holiday and holiday.period == "下午":
            standard_end = datetime.combine(day.work_date, self._config.rest_day.fixed_lunch_start)
        else:
            standard_end = self._standard_end(day.work_date, first_clock_in)
        overtime_start = self._workday_overtime_start(first_clock_in, standard_end)
        if holiday and holiday.period == "下午":
            overtime_start = standard_end + timedelta(minutes=self._config.rest_day.fixed_lunch_minutes)
        overtime_end = last_clock_out

        raw_minutes = 0 if holiday and holiday.period == "下午" else minutes_between(overtime_start, overtime_end)
        overtime_minutes = self._apply_minimum_and_round(raw_minutes)

        if overtime_minutes == 0 and last_clock_out > standard_end and not (holiday and holiday.period == "下午"):
            notes.append("未超过晚餐扣除时间")

        result = OvertimeResult(
            employee_name=day.employee_name,
            user_id=day.user_id,
            work_date=day.work_date,
            shift=day.shift,
            first_clock_in=first_clock_in,
            last_clock_out=last_clock_out,
            standard_end=standard_end,
            dinner_break_minutes=0 if holiday and holiday.period == "下午" else self._config.overtime.dinner_break_minutes,
            overtime_start=overtime_start,
            overtime_end=overtime_end if overtime_minutes else None,
            raw_overtime_minutes=raw_minutes,
            overtime_minutes=overtime_minutes,
            approval_text=day.approval_text,
            start_time_text=day.start_time_text,
            start_result=day.start_result,
            end_time_text=day.end_time_text,
            end_result=day.end_result,
            raw_punch_count=raw_punch_count,
            valid_raw_punch_count=valid_raw_punch_count,
            used_daily_fallback=used_daily_fallback,
            punch_pair_complete=True,
            overtime_type="工作日",
            late_minutes=late_minutes,
            source_row=day.source_row,
            notes=notes,
        )
        return self._add_company_overtime(day, result)

    def _workday_overtime_start(self, first_clock_in: datetime, standard_end: datetime) -> datetime:
        return max(first_clock_in, standard_end + timedelta(minutes=self._config.overtime.dinner_break_minutes))

    def _add_company_overtime(self, day: DailyAttendance, result: OvertimeResult) -> OvertimeResult:
        holiday = self._config.company_holiday_on(day.work_date)
        if not holiday or holiday.period == "全天":
            return result
        if not self._config.workday.count_non_workday_overtime:
            return replace(result, notes=result.notes + ["公司放假时段按配置不统计休息日加班"])
        window = self._company_overtime_window(day, result.first_clock_in, result.last_clock_out)
        if window is None:
            return result
        start, end = window
        effective, lunch, dinner = self._rest_interval_minutes(start, end)
        raw_minutes = minutes_between(start, end)
        company_minutes = self._apply_minimum_and_round(effective)
        lunch_start = datetime.combine(day.work_date, self._config.rest_day.fixed_lunch_start)
        lunch_end = lunch_start + timedelta(minutes=self._config.rest_day.fixed_lunch_minutes)
        effective_start = lunch_end if lunch_start <= start < lunch_end else start
        starts = ([result.overtime_start] if result.overtime_minutes else []) + ([effective_start] if company_minutes else [])
        ends = ([result.overtime_end] if result.overtime_minutes else []) + ([end] if company_minutes else [])
        return replace(
            result,
            overtime_minutes=result.overtime_minutes + company_minutes,
            raw_overtime_minutes=result.raw_overtime_minutes + raw_minutes,
            overtime_start=min(starts) if starts else result.overtime_start,
            overtime_end=max(ends) if ends else None,
            company_holiday_overtime_minutes=company_minutes,
            company_holiday_overtime_start=effective_start if company_minutes else None,
            company_holiday_overtime_end=end if company_minutes else None,
            lunch_break_minutes=lunch,
            dinner_break_minutes=dinner if holiday.period == "下午" else result.dinner_break_minutes,
            notes=result.notes + [
                f"公司{holiday.period}放假：放假时段实际工作按休息日加班计 {company_minutes} 分钟，"
                f"工作日加班另计 {result.overtime_minutes} 分钟；分段计算，不重复累计"
            ],
        )

    def _company_overtime_window(self, day: DailyAttendance, start: datetime, end: datetime):
        holiday = self._config.company_holiday_on(day.work_date)
        lunch_start = datetime.combine(day.work_date, self._config.rest_day.fixed_lunch_start)
        if holiday.period == "上午":
            start, end = max(start, datetime.combine(day.work_date, time.min)), min(end, lunch_start)
        else:
            start = max(start, lunch_start)
        return (start, end) if end > start else None

    def _calculate_rest_day(
        self,
        day: DailyAttendance,
        punches: list[PunchRecord],
        raw_punch_count: int,
        valid_raw_punch_count: int,
        used_daily_fallback: bool,
        notes: list[str],
        late_minutes: int,
    ) -> OvertimeResult:
        first_clock_in = punches[0].occurred_at
        last_clock_out = punches[-1].occurred_at
        overtime_type = self._overtime_type(day)
        effective, lunch_break_minutes, dinner_break_minutes = self._rest_interval_minutes(first_clock_in, last_clock_out)
        raw_minutes = minutes_between(first_clock_in, last_clock_out)
        overtime_minutes = self._apply_minimum_and_round(effective)
        notes.append(f"{overtime_type}按实际首末有效打卡计算，固定午休已扣除")

        return OvertimeResult(
            employee_name=day.employee_name,
            user_id=day.user_id,
            work_date=day.work_date,
            shift=day.shift,
            first_clock_in=first_clock_in,
            last_clock_out=last_clock_out,
            standard_end=None,
            dinner_break_minutes=dinner_break_minutes,
            overtime_start=first_clock_in,
            overtime_end=last_clock_out if overtime_minutes else None,
            raw_overtime_minutes=raw_minutes,
            overtime_minutes=overtime_minutes,
            approval_text=day.approval_text,
            start_time_text=day.start_time_text,
            start_result=day.start_result,
            end_time_text=day.end_time_text,
            end_result=day.end_result,
            raw_punch_count=raw_punch_count,
            valid_raw_punch_count=valid_raw_punch_count,
            used_daily_fallback=used_daily_fallback,
            punch_pair_complete=True,
            overtime_type=overtime_type,
            lunch_break_minutes=lunch_break_minutes,
            late_minutes=late_minutes,
            source_row=day.source_row,
            notes=notes,
        )

    def _apply_approval_check(self, day: DailyAttendance, result: OvertimeResult) -> OvertimeResult:
        workday = result.overtime_type == "工作日"
        check_workday = self._config.workday.require_overtime_approval and result.workday_overtime_minutes > 0
        company_minutes = result.company_holiday_overtime_minutes
        if not result.overtime_minutes or (workday and not check_workday and not company_minutes):
            return result

        day_start = datetime.combine(day.work_date, time.min)
        approvals = parse_overtime_approval_intervals(day.approval_text, day.work_date.year) if day.approval_text else []
        intervals = [
            interval for interval in approvals
            if interval.start.date() <= result.last_clock_out.date() and interval.end > day_start
        ]
        if any(i.start < day_start or i.end > day_start + timedelta(days=2) for i in intervals):
            minutes = result.overtime_minutes if not workday or check_workday else company_minutes
            check = OvertimeApprovalCheck("跨多日加班", minutes, reason="需要 HR 确认逐日分配。")
            return replace(
                result, approval_checks=(check,), pending_overtime_minutes=minutes,
                overtime_minutes=result.overtime_minutes - minutes,
                pending_company_holiday_minutes=company_minutes, company_holiday_overtime_minutes=0,
            )

        windows = []
        for interval in sorted(intervals, key=lambda item: item.start):
            if windows and interval.start <= windows[-1][1]:
                start, end = windows[-1]
                windows[-1] = (start, max(end, interval.end))
            else:
                windows.append((interval.start, interval.end))

        checks = []
        pending_company = 0
        if not workday:
            check = self._check_segment(
                result.overtime_type + "加班", result.overtime_minutes, result.first_clock_in,
                result.last_clock_out, windows,
            )
            checks.append(check)
            if check.reason:
                pending_company = company_minutes
        elif company_minutes:
            company_windows = [
                window for start, end in windows
                if (window := self._company_overtime_window(day, start, end)) is not None
            ]
            if result.company_holiday_period == "下午":
                lunch_end = result.standard_end + timedelta(minutes=self._config.rest_day.fixed_lunch_minutes)
                company_windows = [(max(start, lunch_end), end) for start, end in company_windows if end > lunch_end]
            check = self._check_segment(
                "公司放假时段", company_minutes, result.company_holiday_overtime_start,
                result.company_holiday_overtime_end, company_windows,
            )
            checks.append(check)
            if check.reason:
                pending_company = company_minutes

        if check_workday:
            if result.company_holiday_period == "上午":
                # 上午申请可能延伸至午休，只有跨过下班时间的申请才涉及晚间加班。
                windows = [(start, end) for start, end in windows if end > result.standard_end]
            # 申请按个人弹性下班核对，实际可计加班的区间还要扣除晚餐。
            reference = max(result.standard_end, result.first_clock_in)
            actual_start = self._workday_overtime_start(result.first_clock_in, result.standard_end)
            checks.append(self._check_segment(
                "工作日加班", result.workday_overtime_minutes, actual_start, result.last_clock_out,
                windows, reference_start=reference,
            ))

        pending = sum(check.actual_minutes for check in checks if check.reason)
        return replace(
            result, approval_checks=tuple(checks),
            pending_overtime_minutes=pending, overtime_minutes=result.overtime_minutes - pending,
            pending_company_holiday_minutes=pending_company,
            company_holiday_overtime_minutes=company_minutes - pending_company,
        )

    def _check_segment(
        self, scope: str, actual_minutes: int, actual_start: datetime, actual_end: datetime,
        windows: list[tuple[datetime, datetime]], *, reference_start: datetime | None = None,
    ) -> OvertimeApprovalCheck:
        if not windows:
            return OvertimeApprovalCheck(scope, actual_minutes, reason="未找到可解析的加班申请。")
        duration = minutes_between if reference_start is not None else self._approval_interval_minutes
        approval_minutes = sum(duration(start, end) for start, end in windows)
        tolerance = self._config.rest_day.approval_difference_tolerance_minutes
        start_error = abs((reference_start or actual_start) - windows[0][0])
        end_error = abs(actual_end - windows[-1][1])
        combined_error = start_error + end_error
        reasons = []
        if combined_error > timedelta(minutes=tolerance):
            reasons.append(
                f"开始误差 {start_error.total_seconds() / 60:g} 分钟，结束误差 {end_error.total_seconds() / 60:g} 分钟，"
                f"合计 {combined_error.total_seconds() / 60:g} 分钟，超过 {tolerance} 分钟容差"
            )
        if not any(duration(max(start, actual_start), min(end, actual_end)) for start, end in windows):
            reasons.append("申请与实际加班没有重合的有效时段")
        if any(
            duration(max(previous[1], actual_start), min(following[0], actual_end)) > 0
            for previous, following in zip(windows, windows[1:])
        ):
            reasons.append("分段申请之间存在未覆盖的工作时段")
        return OvertimeApprovalCheck(scope, actual_minutes, approval_minutes, combined_error.total_seconds() / 60, "；".join(reasons))

    def _approval_interval_minutes(self, start: datetime, end: datetime) -> int:
        return self._rest_interval_minutes(start, end)[0]

    def _rest_interval_minutes(self, start: datetime, end: datetime) -> tuple[int, int, int]:
        """先扣除实际休息区间，再分别取有效工作、午休、晚餐的整分钟。"""
        if end <= start:
            return 0, 0, 0
        rest = self._config.rest_day
        lunch = self._fixed_break_overlap(start, end, rest.fixed_lunch_start, rest.fixed_lunch_minutes)
        dinner = self._fixed_break_overlap(start, end, rest.dinner_break_start, rest.dinner_break_minutes)
        minute = timedelta(minutes=1)
        return max((end - start - lunch - dinner) // minute, 0), lunch // minute, dinner // minute

    @staticmethod
    def _fixed_break_overlap(
        start: datetime,
        end: datetime,
        break_start: time,
        break_minutes: int,
    ) -> timedelta:
        total = timedelta()
        if break_minutes == 0:
            return total
        current_date = start.date()
        while current_date <= end.date():
            period_start = datetime.combine(current_date, break_start)
            period_end = period_start + timedelta(minutes=break_minutes)
            total += max(min(end, period_end) - max(start, period_start), timedelta())
            current_date += timedelta(days=1)
        return total

    def _apply_minimum_and_round(self, minutes: int) -> int:
        if minutes < self._config.overtime.min_overtime_minutes:
            return 0
        return round_minutes(
            minutes,
            self._config.overtime.rounding_unit_minutes,
            self._config.overtime.rounding_mode,
        )

    def _standard_end(self, work_date: date, first_clock_in: datetime) -> datetime:
        workday = self._config.workday
        begin = datetime.combine(work_date, workday.flex_start_begin)
        end = datetime.combine(work_date, workday.flex_start_end)

        # 弹性下班 = 有效上班起算点 + 工作时长 + 午休时长。
        if first_clock_in < begin:
            start_ref = begin
        elif first_clock_in <= end:
            start_ref = first_clock_in
        else:
            start_ref = end

        return start_ref + timedelta(minutes=workday.work_minutes + workday.lunch_break_minutes)

    def _late_minutes(
        self,
        day: DailyAttendance,
        overtime_type: str,
        first_clock_in: datetime | None,
        start_known: bool,
        leave_intervals,
    ) -> tuple[int, int, int, int]:
        if (
            overtime_type != "工作日"
            or first_clock_in is None
            or not start_known
            or first_clock_in.date() != day.work_date
        ):
            return 0, 0, 0, 0

        latest_allowed_start = datetime.combine(day.work_date, self._config.workday.flex_start_end)
        work_start, work_end = self._work_bounds(day)
        holiday = self._config.company_holiday_on(day.work_date)
        comparison_end = min(first_clock_in, work_end) if holiday else first_clock_in
        lunch_start = datetime.combine(day.work_date, self._config.rest_day.fixed_lunch_start)
        lunch_end = lunch_start + timedelta(minutes=self._config.rest_day.fixed_lunch_minutes)
        lunch_overlap_minutes = minutes_between(
            max(latest_allowed_start, lunch_start),
            min(comparison_end, lunch_end),
        )
        raw_minutes = max(
            minutes_between(latest_allowed_start, comparison_end) - lunch_overlap_minutes,
            0,
        )
        company_exempt_minutes = 0
        if holiday and holiday.period == "上午":
            company_exempt_minutes = max(
                minutes_between(latest_allowed_start, min(comparison_end, work_start))
                - minutes_between(max(latest_allowed_start, lunch_start), min(comparison_end, work_start, lunch_end)),
                0,
            )
        approval_start = max(latest_allowed_start, work_start)
        approval_end = min(comparison_end, work_end)
        leave_exempt_minutes = overlapping_interval_minutes(
            approval_start,
            approval_end,
            leave_intervals,
        )
        leave_exempt_minutes -= overlapping_interval_minutes(
            max(approval_start, lunch_start),
            min(approval_end, lunch_end),
            leave_intervals,
        )
        return raw_minutes, leave_exempt_minutes, company_exempt_minutes, max(raw_minutes - company_exempt_minutes - leave_exempt_minutes, 0)

    def _work_bounds(self, day: DailyAttendance) -> tuple[datetime, datetime]:
        start = datetime.combine(day.work_date, time.min)
        if self._overtime_type(day) != "工作日":
            return start, start
        holiday = self._config.company_holiday_on(day.work_date)
        if not holiday:
            workday = self._config.workday
            return (
                datetime.combine(day.work_date, workday.flex_start_begin),
                datetime.combine(day.work_date, workday.flex_start_end)
                + timedelta(minutes=workday.work_minutes + workday.lunch_break_minutes),
            )
        lunch_start = datetime.combine(day.work_date, self._config.rest_day.fixed_lunch_start)
        if holiday.period == "上午":
            try:
                shift_end = parse_shift_times(day.shift)[1]
            except ValueError as error:
                raise ValueError(f"每日统计 第 {day.source_row} 行 [班次] 原值 {day.shift!r}：公司上午放假需要明确当天原班次的下班时间") from error
            start, end = lunch_start + timedelta(minutes=self._config.rest_day.fixed_lunch_minutes), datetime.combine(day.work_date, shift_end)
        else:
            start, end = datetime.combine(day.work_date, self._config.workday.flex_start_begin), lunch_start
        if end <= start:
            raise ValueError(f"每日统计 第 {day.source_row} 行 [班次] 原值 {day.shift!r}：公司半天放假后没有可用的工作时段")
        return start, end

    def _valid_punches(self, punches: list[PunchRecord]) -> list[PunchRecord]:
        invalid_prefixes = self._config.overtime.invalid_punch_prefixes
        valid = []
        for punch in punches:
            result = punch.result.strip()
            if any(result.startswith(prefix) for prefix in invalid_prefixes):
                continue
            valid.append(punch)
        return sorted(valid, key=lambda punch: punch.occurred_at)

    def _is_rest_day(self, day: DailyAttendance) -> bool:
        shift = day.shift.strip()
        return any(keyword in shift for keyword in self._config.workday.rest_shift_keywords)

    def _is_holiday(self, day: DailyAttendance) -> bool:
        return day.work_date in self._config.rest_day.holiday_dates

    def _overtime_type(self, day: DailyAttendance) -> str:
        if self._is_holiday(day):
            return "节假日"
        holiday = self._config.company_holiday_on(day.work_date)
        if holiday and holiday.period == "全天":
            return "休息日"
        return "休息日" if self._is_rest_day(day) else "工作日"

    def _empty_result(
        self,
        day: DailyAttendance,
        note: str,
        raw_punch_count: int = 0,
        valid_raw_punch_count: int = 0,
        used_daily_fallback: bool = False,
        punch_pair_complete: bool = False,
        first_clock_in: datetime | None = None,
        late_minutes: int = 0,
    ) -> OvertimeResult:
        overtime_type = self._overtime_type(day)
        dinner_break_minutes = self._config.overtime.dinner_break_minutes
        if overtime_type != "工作日":
            dinner_break_minutes = self._config.rest_day.dinner_break_minutes

        return OvertimeResult(
            employee_name=day.employee_name,
            user_id=day.user_id,
            work_date=day.work_date,
            shift=day.shift,
            first_clock_in=first_clock_in,
            last_clock_out=None,
            standard_end=None,
            dinner_break_minutes=dinner_break_minutes,
            overtime_start=None,
            overtime_end=None,
            raw_overtime_minutes=0,
            overtime_minutes=0,
            approval_text=day.approval_text,
            start_time_text=day.start_time_text,
            start_result=day.start_result,
            end_time_text=day.end_time_text,
            end_result=day.end_result,
            raw_punch_count=raw_punch_count,
            valid_raw_punch_count=valid_raw_punch_count,
            used_daily_fallback=used_daily_fallback,
            punch_pair_complete=punch_pair_complete,
            overtime_type=overtime_type,
            late_minutes=late_minutes,
            source_row=day.source_row,
            notes=[note],
        )
