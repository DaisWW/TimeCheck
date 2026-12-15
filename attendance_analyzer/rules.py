from __future__ import annotations

from collections.abc import Sequence
from dataclasses import replace
from datetime import datetime, time, timedelta

from .approval import LeaveApprovalInterval, merge_intervals
from .config import AppConfig
from .models import DailyAttendance, OvertimeApprovalCheck, OvertimeResult, PunchRecord, TimeWindow, fallback_punches
from .time_utils import minutes_between, round_minutes
from .workday import WorkSchedule, apply_leave


class OvertimeRule:
    def __init__(self, config: AppConfig):
        self._config = config

    def calculate(
        self, day: DailyAttendance, raw_punches: list[PunchRecord], *, carried_leave: tuple[LeaveApprovalInterval, ...] = ()
    ) -> OvertimeResult:
        if day.leave_config != self._config.leave:
            day = replace(day, leave_config=self._config.leave)
        schedule = WorkSchedule(day, self._config)
        approvals = day.approvals
        leave = approvals.leave
        inherited = tuple(item for item in carried_leave if item not in leave) if carried_leave else ()
        leave += inherited
        result = self._daily_result(day, raw_punches, schedule, leave)
        if schedule.day_type == "未排班":
            return result

        if leave:
            result = apply_leave(result, schedule, leave, self._config.leave)
        if schedule.count_overtime and result.punch_pair_complete:
            windows = []
            if approvals.overtime and (
                schedule.day_type != "工作日" or schedule.period or self._config.workday.require_overtime_approval
            ):
                windows = merge_intervals(
                    (item.start, item.end) for item in approvals.overtime
                    if item.start.date() <= result.last_clock_out.date() and item.end > schedule.day_start
                )
            if schedule.day_type == "工作日":
                result = self._calculate_workday(result, schedule, windows)
            else:
                result = self._calculate_rest_day(result, schedule, windows)
        if inherited:
            descriptions = "、".join(
                f"{item.kind}{item.start:%Y-%m-%d %H:%M}至{item.end:%Y-%m-%d %H:%M}"
                for item in sorted(inherited, key=lambda item: (item.start, item.end, item.kind))
            )
            result = replace(result, notes=result.notes + [f"沿用本文件跨天请假：{descriptions}"])
        if schedule.holiday:
            note = f"公司放假：{schedule.period}；{schedule.holiday.note}".rstrip("；")
            result = replace(result, notes=result.notes + [note])
        return result

    def _select_punches(
        self, day: DailyAttendance, raw: list[PunchRecord]
    ) -> tuple[list[PunchRecord], int, str]:
        """原始记录优先。只有一组有效卡时才需要从每日统计确认方向。"""
        if not day.shift.strip():
            return [], 0, ""
        invalid = self._config.overtime.invalid_punch_prefixes
        punches = sorted(
            (p for p in raw if not p.result.strip().startswith(invalid)),
            key=lambda p: p.occurred_at,
        )
        valid_count = len(punches)
        min_gap = timedelta(minutes=self._config.workday.punch_pair_min_gap_minutes)
        distinct = bool(punches and punches[0].occurred_at != punches[-1].occurred_at)
        if distinct and punches[-1].occurred_at - punches[0].occurred_at >= min_gap:
            return punches, valid_count, ""

        daily = [p for p in fallback_punches(day) if not p.result.strip().startswith(invalid)]
        if not distinct:
            raw_time = punches[0].occurred_at if punches else None
            punches.extend(p for p in daily if p.occurred_at != raw_time)
            punches.sort(key=lambda p: p.occurred_at)
            if not punches:
                return [], valid_count, ""
            gap = punches[-1].occurred_at - punches[0].occurred_at
            if gap and gap >= min_gap:
                return punches, valid_count, ""

        times = {p.occurred_at for p in punches}
        directions = {p.direction for p in daily if p.occurred_at in times}
        return punches, valid_count, directions.pop() if len(directions) == 1 else "不明"

    def _daily_result(
        self, day: DailyAttendance, raw: list[PunchRecord], schedule: WorkSchedule,
        leave: tuple[LeaveApprovalInterval, ...],
    ) -> OvertimeResult:
        punches, valid_count, direction = self._select_punches(day, raw)
        complete = bool(punches and not direction)
        short_group = bool(direction and punches[0].occurred_at != punches[-1].occurred_at)
        first = punches[0].occurred_at if punches else None
        if direction == "下班" or (short_group and direction == "不明"):
            first = None
        last = punches[-1].occurred_at if (complete and schedule.count_overtime) or direction == "下班" else None
        used_daily = len(punches) > valid_count
        raw_late, approved, exempt = schedule.lateness(first if direction != "不明" else None, leave)
        additional = sum(bool(text) for text, _ in day.additional_punches)
        notes = []
        if schedule.day_type == "未排班":
            notes.append("无排班，跳过统计")
        elif not schedule.count_overtime:
            notes.append("非工作日暂不统计加班")
        elif not complete:
            if schedule.period == "全天" and not (raw or day.start_time_text or day.end_time_text or additional or "加班" in day.approval_text):
                notes.append("公司全天放假，无需考勤")
            else:
                notes.append("有效上下班打卡不足")
        elif used_daily:
            notes.append("原始记录不足，合并每日统计的有效打卡")

        return OvertimeResult(
            employee_name=day.employee_name, user_id=day.user_id, work_date=day.work_date,
            shift=day.shift, approval_text=day.approval_text, source_row=day.source_row,
            start_time_text=day.start_time_text, start_result=day.start_result,
            end_time_text=day.end_time_text, end_result=day.end_result,
            first_clock_in=first, last_clock_out=last, raw_punch_count=len(raw),
            valid_raw_punch_count=valid_count, additional_punch_count=additional,
            used_daily_fallback=used_daily, punch_pair_complete=complete,
            single_punch_direction=direction, short_punch_group=short_group,
            approved_supplement_times=tuple(
                p.occurred_at.replace(second=0, microsecond=0) for p in punches if p.result == "补卡审批通过"
            ),
            overtime_type=schedule.day_type, dinner_break_minutes=schedule.dinner_minutes,
            standard_end=None, overtime_start=None, overtime_end=None, raw_overtime_minutes=0, overtime_minutes=0,
            required_work_minutes=schedule.required_minutes,
            company_holiday_period=schedule.period,
            company_holiday_note=schedule.holiday.note if schedule.holiday else "",
            late_raw_minutes=raw_late, late_leave_exempt_minutes=approved,
            late_company_holiday_exempt_minutes=exempt, late_minutes=max(raw_late - approved - exempt, 0),
            notes=notes,
        )

    def _calculate_workday(
        self, result: OvertimeResult, schedule: WorkSchedule, windows: list[TimeWindow],
    ) -> OvertimeResult:
        standard_end = schedule.standard_end(result.first_clock_in)
        if schedule.period == "下午":
            result = replace(result, standard_end=standard_end, overtime_start=schedule.lunch_end, dinner_break_minutes=0)
        else:
            start = max(result.first_clock_in, standard_end + timedelta(minutes=result.dinner_break_minutes))
            raw = minutes_between(start, result.last_clock_out)
            minutes = self._apply_minimum_and_round(raw)
            notes = result.notes
            if not minutes and result.last_clock_out > standard_end:
                notes = notes + ["未超过晚餐扣除时间"]
            end = result.last_clock_out
            checks = ()
            if minutes and self._config.workday.require_overtime_approval:
                # 申请按个人弹性下班核对，实际计时仍从扣完晚餐后开始。
                evening = [w for w in windows if w[1] > standard_end] if schedule.period == "上午" else windows
                check = self._check_segment(
                    schedule, "工作日加班", (start, end), minutes, evening,
                    reference_start=max(standard_end, result.first_clock_in),
                )
                checks = (check,)
                minutes = check.credited_minutes
                start, end = check.windows[0][0], check.windows[-1][1]
            result = replace(
                result, standard_end=standard_end, overtime_start=start, overtime_end=end if minutes else None,
                raw_overtime_minutes=raw, overtime_minutes=minutes, notes=notes, approval_checks=checks,
            )
        return self._add_company_overtime(result, schedule, windows) if schedule.period else result

    def _add_company_overtime(
        self, result: OvertimeResult, schedule: WorkSchedule, windows: list[TimeWindow],
    ) -> OvertimeResult:
        if not self._config.workday.count_non_workday_overtime:
            return replace(result, notes=result.notes + ["公司放假时段按配置不统计休息日加班"])
        window = schedule.company_window(result.first_clock_in, result.last_clock_out)
        if window is None:
            return result
        start, end = window
        effective, lunch, dinner = self._rest_minutes([window])
        company_minutes = self._apply_minimum_and_round(effective)
        if not company_minutes:
            return replace(
                result, raw_overtime_minutes=result.raw_overtime_minutes + minutes_between(start, end),
                lunch_break_minutes=lunch, dinner_break_minutes=dinner if schedule.period == "下午" else result.dinner_break_minutes,
            )
        company_windows = [part for w in windows if (part := schedule.company_window(*w))]
        if schedule.period == "下午":
            start = max(start, schedule.lunch_end)
            company_windows = [(max(a, schedule.lunch_end), b) for a, b in company_windows if b > schedule.lunch_end]
        check = self._check_segment(schedule, "公司放假时段", (start, end), company_minutes, company_windows)
        company_minutes = check.credited_minutes
        if check.windows != (window,):
            _, lunch, dinner = self._rest_minutes(check.windows)
        first, last = check.windows[0][0], check.windows[-1][1]
        return replace(
            result, approval_checks=(check, *result.approval_checks),
            overtime_minutes=result.overtime_minutes + company_minutes,
            raw_overtime_minutes=result.raw_overtime_minutes + minutes_between(*window),
            overtime_start=first if company_minutes else result.overtime_start,
            overtime_end=result.overtime_end or (last if company_minutes else None),
            company_holiday_overtime_minutes=company_minutes,
            company_holiday_overtime_start=first if company_minutes else None,
            company_holiday_overtime_end=last if company_minutes else None,
            lunch_break_minutes=lunch,
            dinner_break_minutes=dinner if schedule.period == "下午" else result.dinner_break_minutes,
        )

    def _calculate_rest_day(
        self, result: OvertimeResult, schedule: WorkSchedule, windows: list[TimeWindow],
    ) -> OvertimeResult:
        start, end = result.first_clock_in, result.last_clock_out
        effective, lunch, dinner = self._rest_minutes([(start, end)])
        minutes = self._apply_minimum_and_round(effective)
        if not minutes:
            return replace(
                result, lunch_break_minutes=lunch, dinner_break_minutes=dinner,
                overtime_start=start, raw_overtime_minutes=minutes_between(start, end),
            )

        check = self._check_segment(schedule, result.overtime_type + "加班", (start, end), minutes, windows)
        if check.windows != ((start, end),):
            _, lunch, dinner = self._rest_minutes(check.windows)
        result = replace(
            result, approval_checks=(check,), lunch_break_minutes=lunch, dinner_break_minutes=dinner,
            overtime_start=check.windows[0][0], overtime_end=check.windows[-1][1] if check.credited_minutes else None,
            raw_overtime_minutes=minutes_between(start, end), overtime_minutes=check.credited_minutes,
        )
        if result.overtime_type != "休息日" or not schedule.period or not result.overtime_minutes:
            return result
        # 公司假在原休息班次中只作分类，不能重复累计，也不能把分段申请的空档归入公司假。
        company_windows = [part for window in check.windows if (part := schedule.company_window(*window))]
        company = min(result.overtime_minutes, self._apply_minimum_and_round(self._rest_minutes(company_windows)[0]))
        return replace(
            result, company_holiday_overtime_minutes=company,
            company_holiday_overtime_start=company_windows[0][0] if company else None,
            company_holiday_overtime_end=company_windows[-1][1] if company else None,
        )

    def _check_segment(
        self, schedule: WorkSchedule, scope: str, actual: TimeWindow, actual_minutes: int,
        windows: list[TimeWindow], *, reference_start: datetime | None = None,
    ) -> OvertimeApprovalCheck:
        if not windows:
            return OvertimeApprovalCheck(
                scope, actual_minutes, actual_minutes, (actual,), reason="未找到可解析的加班申请，按实际打卡计算",
            )
        start, end = actual
        workday = reference_start is not None
        reasons = []
        if windows[0][0] < schedule.day_start or windows[-1][1] > schedule.day_start + timedelta(days=2):
            # 跨多日申请只核对当前考勤日卡对，避免把其他日期的申请时长和误差重复带入。
            reasons.append("跨多日申请，请核对本考勤日归属")
            approval_minutes = error_minutes = None
        else:
            approval_minutes = self._effective_minutes(windows, workday)
            late = max(timedelta(), (reference_start or start) - windows[0][0])
            early = max(timedelta(), windows[-1][1] - end)
            error_minutes = (late + early).total_seconds() / 60
            tolerance = self._config.rest_day.approval_difference_tolerance_minutes
            if error_minutes > tolerance:
                reasons.append(
                    f"晚到 {late.total_seconds() / 60:g} 分钟，早走 {early.total_seconds() / 60:g} 分钟，"
                    f"合计 {error_minutes:g} 分钟，超过 {tolerance} 分钟容差"
                )

        overlap = tuple((max(a, start), min(b, end)) for a, b in windows if a < end and b > start)
        if not overlap:
            reasons.append("申请与实际加班没有重合，按实际打卡计算")
            overlap = (actual,)
            credited = actual_minutes
        else:
            gaps = [
                (max(start, left[1]), min(end, right[0]))
                for left, right in zip(windows, windows[1:]) if left[1] < end and right[0] > start
            ]
            if gaps and self._effective_minutes(gaps, workday):
                reasons.append("分段申请之间有工作空档，仅计重合时段")
            credited = actual_minutes if overlap == (actual,) else self._apply_minimum_and_round(
                self._effective_minutes(overlap, workday)
            )
        return OvertimeApprovalCheck(
            scope, actual_minutes, credited, overlap, approval_minutes, error_minutes, "；".join(reasons),
        )

    def _effective_minutes(self, windows: Sequence[TimeWindow], workday: bool) -> int:
        if workday:
            # 工作日统计起点已扣除晚餐。
            return sum((end - start for start, end in windows), timedelta()) // timedelta(minutes=1)
        return self._rest_minutes(windows)[0]

    def _rest_minutes(self, windows: Sequence[TimeWindow]) -> tuple[int, int, int]:
        """各段扣除实际覆盖的休息时长，合并后再取整分钟。"""
        rest = self._config.rest_day
        duration = lunch = dinner = timedelta()
        for start, end in windows:
            duration += end - start
            lunch += self._fixed_break_overlap(start, end, rest.fixed_lunch_start, rest.fixed_lunch_minutes)
            dinner += self._fixed_break_overlap(start, end, rest.dinner_break_start, rest.dinner_break_minutes)
        minute = timedelta(minutes=1)
        return max((duration - lunch - dinner) // minute, 0), lunch // minute, dinner // minute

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
