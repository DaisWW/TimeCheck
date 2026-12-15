from __future__ import annotations

from dataclasses import replace
from datetime import datetime, time, timedelta

from .approval import LeaveApprovalInterval, OvertimeApprovalInterval, merge_intervals
from .config import AppConfig
from .models import DailyAttendance, OvertimeApprovalCheck, OvertimeResult, PunchRecord, fallback_punches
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
            if schedule.day_type == "工作日":
                result = self._calculate_workday(result, schedule)
            else:
                result = self._calculate_rest_day(result, schedule)
        if inherited:
            descriptions = "、".join(
                f"{item.kind}{item.start:%Y-%m-%d %H:%M}至{item.end:%Y-%m-%d %H:%M}"
                for item in sorted(inherited, key=lambda item: (item.start, item.end, item.kind))
            )
            result = replace(result, notes=result.notes + [f"沿用本文件跨天请假：{descriptions}"])
        if schedule.holiday:
            note = f"公司放假：{schedule.period}；{schedule.holiday.note}".rstrip("；")
            result = replace(result, notes=result.notes + [note])
        return self._apply_approval_check(result, schedule, approvals.overtime)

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

    def _calculate_workday(self, result: OvertimeResult, schedule: WorkSchedule) -> OvertimeResult:
        standard_end = schedule.standard_end(result.first_clock_in)
        if schedule.period == "下午":
            result = replace(result, standard_end=standard_end, overtime_start=schedule.lunch_end, dinner_break_minutes=0)
        else:
            start = self._workday_overtime_start(result.first_clock_in, standard_end)
            raw = minutes_between(start, result.last_clock_out)
            minutes = self._apply_minimum_and_round(raw)
            notes = result.notes
            if not minutes and result.last_clock_out > standard_end:
                notes = notes + ["未超过晚餐扣除时间"]
            result = replace(
                result, standard_end=standard_end, overtime_start=start,
                overtime_end=result.last_clock_out if minutes else None,
                raw_overtime_minutes=raw, overtime_minutes=minutes, notes=notes,
            )
        return self._add_company_overtime(result, schedule) if schedule.period else result

    def _workday_overtime_start(self, first_clock_in: datetime, standard_end: datetime) -> datetime:
        return max(first_clock_in, standard_end + timedelta(minutes=self._config.overtime.dinner_break_minutes))

    def _add_company_overtime(self, result: OvertimeResult, schedule: WorkSchedule) -> OvertimeResult:
        if not self._config.workday.count_non_workday_overtime:
            return replace(result, notes=result.notes + ["公司放假时段按配置不统计休息日加班"])
        window = schedule.company_window(result.first_clock_in, result.last_clock_out)
        if window is None:
            return result
        start, end = window
        effective, lunch, dinner = self._rest_interval_minutes(start, end)
        company_minutes = self._apply_minimum_and_round(effective)
        effective_start = max(start, schedule.lunch_end) if schedule.period == "下午" else start
        return replace(
            result,
            overtime_minutes=result.overtime_minutes + company_minutes,
            raw_overtime_minutes=result.raw_overtime_minutes + minutes_between(start, end),
            overtime_start=effective_start if company_minutes else result.overtime_start,
            overtime_end=result.overtime_end or (end if company_minutes else None),
            company_holiday_overtime_minutes=company_minutes,
            company_holiday_overtime_start=effective_start if company_minutes else None,
            company_holiday_overtime_end=end if company_minutes else None,
            lunch_break_minutes=lunch,
            dinner_break_minutes=dinner if schedule.period == "下午" else result.dinner_break_minutes,
            notes=result.notes + [
                f"公司{schedule.period}放假：放假时段实际工作按休息日加班计 {company_minutes} 分钟，"
                f"工作日加班另计 {result.overtime_minutes} 分钟；分段计算，不重复累计"
            ],
        )

    def _calculate_rest_day(self, result: OvertimeResult, schedule: WorkSchedule) -> OvertimeResult:
        start, end = result.first_clock_in, result.last_clock_out
        effective, lunch, dinner = self._rest_interval_minutes(start, end)
        minutes = self._apply_minimum_and_round(effective)
        result = replace(
            result, lunch_break_minutes=lunch, dinner_break_minutes=dinner,
            overtime_start=start, overtime_end=end if minutes else None,
            raw_overtime_minutes=minutes_between(start, end), overtime_minutes=minutes,
            notes=result.notes + [f"{result.overtime_type}按实际首末有效打卡计算，固定午休已扣除"],
        )
        if result.overtime_type != "休息日" or not schedule.period:
            return result
        if schedule.period == "全天":
            return replace(
                result, company_holiday_overtime_minutes=minutes,
                company_holiday_overtime_start=start, company_holiday_overtime_end=result.overtime_end,
            )
        window = schedule.company_window(start, end)
        if not window:
            return result
        company = min(minutes, self._apply_minimum_and_round(self._approval_interval_minutes(*window)))
        return replace(
            result, company_holiday_overtime_minutes=company,
            company_holiday_overtime_start=window[0] if company else None,
            company_holiday_overtime_end=window[1] if company else None,
        )

    def _apply_approval_check(
        self, result: OvertimeResult, schedule: WorkSchedule, approvals: tuple[OvertimeApprovalInterval, ...]
    ) -> OvertimeResult:
        workday = result.overtime_type == "工作日"
        check_workday = self._config.workday.require_overtime_approval and result.workday_overtime_minutes > 0
        company_minutes = result.company_holiday_overtime_minutes
        if not result.overtime_minutes or (workday and not check_workday and not company_minutes):
            return result
        day_start = schedule.day_start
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

        windows = merge_intervals((item.start, item.end) for item in intervals)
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
                if (window := schedule.company_window(start, end)) is not None
            ]
            if result.company_holiday_period == "下午":
                lunch_end = schedule.lunch_end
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
