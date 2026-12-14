from __future__ import annotations

from dataclasses import replace
from datetime import datetime, time, timedelta

from .approval import BUSINESS_ATTENDANCE_TYPES, LeaveApprovalInterval, overlapping_interval_minutes
from .config import AppConfig
from .models import DailyAttendance, OvertimeResult
from .time_utils import minutes_between, parse_shift_times


NON_DEDUCTIBLE_LEAVE_TYPES = frozenset({"年假", "调休"})
DEDUCTIBLE_LEAVE_TYPES = frozenset({"事假"})


class WorkSchedule:
    """同一考勤日的班次、公司假和工作时段，供迟到、请假和加班共用。"""

    def __init__(self, day: DailyAttendance, config: AppConfig):
        self.date = day.work_date
        self.day_start = datetime.combine(self.date, time.min)
        self.holiday = config.company_holiday_on(self.date)
        self.period = self.holiday.period if self.holiday else ""
        self.lunch_start = datetime.combine(self.date, config.rest_day.fixed_lunch_start)
        self.lunch_end = self.lunch_start + timedelta(minutes=config.rest_day.fixed_lunch_minutes)
        workday = config.workday
        self.earliest = datetime.combine(self.date, workday.flex_start_begin)
        self.latest = datetime.combine(self.date, workday.flex_start_end)
        self.shift_duration = timedelta(minutes=workday.work_minutes + workday.lunch_break_minutes)
        self.work_minutes = workday.work_minutes

        if self.date in config.rest_day.holiday_dates:
            self.day_type = "节假日"
        elif self.period == "全天" or any(word in day.shift for word in workday.rest_shift_keywords):
            self.day_type = "休息日"
        else:
            self.day_type = "工作日"
        self.dinner_minutes = (config.overtime if self.day_type == "工作日" else config.rest_day).dinner_break_minutes
        if not day.shift.strip():
            self.day_type = "未排班"
            self.holiday = None
            self.period = ""
        self.count_overtime = self.day_type == "工作日" or workday.count_non_workday_overtime
        self.start, self.end = self._work_bounds(day)
        self.required_minutes = min(minutes_between(self.start, self.end), self.work_minutes)

    def _work_bounds(self, day: DailyAttendance) -> tuple[datetime, datetime]:
        if self.day_type != "工作日":
            return self.day_start, self.day_start
        if not self.period:
            return self.earliest, self.latest + self.shift_duration
        if self.period == "上午":
            try:
                shift_end = parse_shift_times(day.shift)[1]
            except ValueError as error:
                raise ValueError(f"每日统计 第 {day.source_row} 行 [班次] 原值 {day.shift!r}：公司上午放假需要明确当天原班次的下班时间") from error
            start, end = self.lunch_end, datetime.combine(self.date, shift_end)
        else:
            start, end = self.earliest, self.lunch_start
        if end <= start:
            raise ValueError(f"每日统计 第 {day.source_row} 行 [班次] 原值 {day.shift!r}：公司半天放假后没有可用的工作时段")
        return start, end

    def standard_end(self, first_clock_in: datetime) -> datetime:
        if self.period:
            return self.end
        return min(max(first_clock_in, self.earliest), self.latest) + self.shift_duration

    def company_window(self, start: datetime, end: datetime) -> tuple[datetime, datetime] | None:
        if self.period == "上午":
            start, end = max(start, self.day_start), min(end, self.lunch_start)
        elif self.period == "下午":
            start = max(start, self.lunch_start)
        return (start, end) if end > start else None

    def _late_until(self, end: datetime) -> int:
        lunch = minutes_between(max(self.latest, self.lunch_start), min(end, self.lunch_end))
        return minutes_between(self.latest, end) - lunch

    def lateness(
        self, clock_in: datetime | None, intervals: tuple[LeaveApprovalInterval, ...]
    ) -> tuple[int, int, int]:
        if self.day_type != "工作日" or clock_in is None or clock_in.date() != self.date:
            return 0, 0, 0
        end = min(clock_in, self.end) if self.period else clock_in
        company = self._late_until(min(end, self.start)) if self.period == "上午" else 0
        left, right = max(self.latest, self.start), min(end, self.end)
        leave = overlapping_interval_minutes(left, right, intervals) - overlapping_interval_minutes(
            max(left, self.lunch_start), min(right, self.lunch_end), intervals
        )
        return self._late_until(end), leave, company


def _leave_segments(schedule: WorkSchedule, intervals: tuple[LeaveApprovalInterval, ...]):
    """按审批边界和午休拆成互不重叠的工作时段。"""
    start, end = schedule.start, schedule.end
    if start >= end:
        return
    boundaries = {start, end}
    for item in intervals:
        if item.start < end and item.end > start:
            boundaries.update((max(start, item.start), min(end, item.end)))
    for stamp in (schedule.lunch_start, schedule.lunch_end):
        if start < stamp < end:
            boundaries.add(stamp)
    ordered = sorted(boundaries)
    for left, right in zip(ordered, ordered[1:]):
        if left < schedule.lunch_end and right > schedule.lunch_start:
            continue
        kinds = {item.kind for item in intervals if item.start < right and item.end > left}
        if kinds:
            yield minutes_between(left, right), kinds


def apply_leave(
    result: OvertimeResult, schedule: WorkSchedule, intervals: tuple[LeaveApprovalInterval, ...]
) -> OvertimeResult:
    """请假与因公出勤按时间顺序共用每日上限，工资分类只覆盖计入的分钟。"""
    remaining = schedule.work_minutes
    business_overlap = business_minutes = 0
    minutes_by_type: dict[str, int] = {}
    non_deductible = deductible = unclassified = 0
    overlap_minutes = counted_overlap = 0
    overlap_types: set[str] = set()
    for available, kinds in _leave_segments(schedule, intervals):
        leave = kinds - BUSINESS_ATTENDANCE_TYPES
        # 审批冲突需要提示，即使重叠时段在每日上限之外。
        if leave and kinds & BUSINESS_ATTENDANCE_TYPES:
            business_overlap += available
        if len(leave) > 1:
            overlap_minutes += available
            overlap_types.add("/".join(sorted(leave, key=lambda kind: (kind not in NON_DEDUCTIBLE_LEAVE_TYPES, kind))))
        minutes = min(available, remaining)
        if not minutes:
            continue
        remaining -= minutes
        if not leave:
            business_minutes += minutes
            continue
        for kind in leave:
            minutes_by_type[kind] = minutes_by_type.get(kind, 0) + minutes
        if len(leave) > 1:
            counted_overlap += minutes
            unclassified += minutes
        elif leave & NON_DEDUCTIBLE_LEAVE_TYPES:
            non_deductible += minutes
        elif leave & DEDUCTIBLE_LEAVE_TYPES:
            deductible += minutes
        else:
            unclassified += minutes

    reasons = []
    overlap_text = "、".join(sorted(overlap_types))
    if business_overlap:
        reasons.append(f"请假与外出/出差重叠 {business_overlap} 分钟，重叠部分先计请假，请 HR 核对审批。")
    unknown = minutes_by_type.keys() - NON_DEDUCTIBLE_LEAVE_TYPES - DEDUCTIBLE_LEAVE_TYPES
    if unknown:
        reasons.append(f"{'、'.join(sorted(unknown))}的工资分类未确认，请 HR 确认。")
    if overlap_minutes:
        impact = f"其中 {counted_overlap} 分钟计入有效请假，工资分类待确认" if counted_overlap else "重叠部分在每日上限外，未计入有效请假"
        reasons.append(f"不同请假类型区间重叠 {overlap_minutes} 分钟（{overlap_text}），{impact}，请 HR 确认。")

    effective = non_deductible + deductible + unclassified
    return replace(
        result,
        approved_leave_minutes=overlapping_interval_minutes(
            schedule.day_start, schedule.day_start + timedelta(days=1),
            [i for i in intervals if i.kind not in BUSINESS_ATTENDANCE_TYPES],
        ),
        leave_work_minutes=effective,
        leave_minutes_by_type=dict(sorted(minutes_by_type.items())),
        leave_non_deductible_minutes=non_deductible,
        leave_deductible_minutes=deductible,
        leave_unclassified_minutes=unclassified,
        business_attendance_minutes=business_minutes,
        business_leave_overlap_minutes=business_overlap,
        approved_non_punch_minutes=effective + business_minutes,
        leave_overlap_minutes=overlap_minutes,
        leave_overlap_types=overlap_text,
        leave_review_reason="；".join(reasons),
    )
