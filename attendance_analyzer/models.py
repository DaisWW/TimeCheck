from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from functools import cached_property

from .approval import ParsedApprovals, parse_approvals
from .config import LeaveConfig
from .time_utils import combine_date_time


def person_key(user_id: str, name: str) -> str:
    return user_id.strip() or name.strip()


@dataclass(frozen=True)
class PunchRecord:
    employee_name: str
    user_id: str
    occurred_at: datetime
    result: str
    source_row: int
    direction: str = ""

    @property
    def minute(self) -> datetime:
        return self.occurred_at.replace(second=0, microsecond=0)


@dataclass(frozen=True)
class DailyAttendance:
    employee_name: str
    user_id: str
    work_date: date
    shift: str
    start_time_text: str = ""
    start_result: str = ""
    end_time_text: str = ""
    end_result: str = ""
    approval_text: str = ""
    source_row: int = 0
    additional_punches: tuple[tuple[str, str], ...] = ()
    leave_config: LeaveConfig = field(default_factory=LeaveConfig, kw_only=True, repr=False)

    @property
    def key(self) -> tuple[str, date]:
        return person_key(self.user_id, self.employee_name), self.work_date

    @cached_property
    def approvals(self) -> ParsedApprovals:
        return parse_approvals(self.approval_text, self.work_date.year, self.leave_config)

    @property
    def punch_fields(self) -> tuple[tuple[str, str], ...]:
        return (self.start_time_text, self.start_result), (self.end_time_text, self.end_result), *self.additional_punches


def fallback_punches(day: DailyAttendance) -> list[PunchRecord]:
    punches = []
    for index, (value, result) in enumerate(day.punch_fields):
        timestamp = combine_date_time(day.work_date, value)
        if timestamp is not None:
            punches.append(PunchRecord(
                day.employee_name, day.user_id, timestamp, result, day.source_row,
                direction="上班" if index % 2 == 0 else "下班",
            ))
    return sorted(punches, key=lambda punch: punch.occurred_at)


@dataclass(frozen=True)
class InputIssue:
    source_sheet: str
    source_row: int
    employee_name: str
    user_id: str
    work_date: date | None
    field_name: str
    raw_value: str
    message: str
    impact: str
    suggested_action: str
    issue_type: str = "解析问题"
    blocks_summary: bool = True


@dataclass(frozen=True)
class AttendanceData:
    daily_records: list[DailyAttendance]
    raw_punches: dict[tuple[str, date], list[PunchRecord]]
    input_issues: list[InputIssue] = field(default_factory=list)


TimeWindow = tuple[datetime, datetime]


@dataclass(frozen=True)
class OvertimeApprovalCheck:
    scope: str
    actual_minutes: int
    credited_minutes: int
    windows: tuple[TimeWindow, ...]
    approval_minutes: int | None = None
    time_error_minutes: float | None = None
    reason: str = ""


@dataclass(frozen=True)
class OvertimeResult:
    employee_name: str
    user_id: str
    work_date: date
    shift: str
    first_clock_in: datetime | None
    last_clock_out: datetime | None
    standard_end: datetime | None
    dinner_break_minutes: int
    overtime_start: datetime | None
    overtime_end: datetime | None
    raw_overtime_minutes: int
    overtime_minutes: int
    approval_text: str
    start_time_text: str = ""
    start_result: str = ""
    end_time_text: str = ""
    end_result: str = ""
    raw_punch_count: int = 0
    additional_punch_count: int = 0
    valid_raw_punch_count: int = 0
    used_daily_fallback: bool = False
    punch_pair_complete: bool = False
    single_punch_direction: str = ""
    short_punch_group: bool = False
    review_punches: tuple[PunchRecord, ...] = ()
    overtime_type: str = "工作日"
    lunch_break_minutes: int = 0
    approval_checks: tuple[OvertimeApprovalCheck, ...] = ()
    approved_leave_minutes: int = 0
    late_raw_minutes: int = 0
    late_leave_exempt_minutes: int = 0
    leave_review_reason: str = ""
    late_minutes: int = 0
    late_occurrence_number: int = 0
    late_grace_minutes: int = 0
    late_chargeable_minutes: int = 0
    late_status: str = ""
    # Keep raw approval coverage separate from lunch-excluded minutes.
    # Leave and business attendance do not consume minutes on rest days.
    leave_work_minutes: int = 0
    leave_minutes_by_type: dict[str, int] = field(default_factory=dict)
    leave_non_deductible_minutes: int = 0
    leave_deductible_minutes: int = 0
    leave_unclassified_minutes: int = 0
    business_attendance_minutes: int = 0
    business_leave_overlap_minutes: int = 0
    approved_non_punch_minutes: int = 0
    leave_overlap_minutes: int = 0
    leave_overlap_types: str = ""
    company_holiday_period: str = ""
    company_holiday_note: str = ""
    company_holiday_overtime_minutes: int = 0
    company_holiday_overtime_start: datetime | None = None
    company_holiday_overtime_end: datetime | None = None
    late_company_holiday_exempt_minutes: int = 0
    required_work_minutes: int | None = None
    source_row: int = 0
    notes: list[str] = field(default_factory=list)

    @property
    def approval_overtime_minutes(self) -> int | None:
        minutes = [c.approval_minutes for c in self.approval_checks if c.approval_minutes is not None]
        return sum(minutes) if minutes else None

    @property
    def approval_difference_minutes(self) -> int | None:
        differences = [
            abs(c.actual_minutes - c.approval_minutes)
            for c in self.approval_checks if c.approval_minutes is not None
        ]
        return sum(differences) if differences else None

    @property
    def approval_review_reason(self) -> str:
        return "；".join(
            f"{c.scope}，{c.reason}，已计入 {c.credited_minutes} 分钟" for c in self.approval_checks if c.reason
        )

    @property
    def reminded_overtime_minutes(self) -> int:
        return sum(c.credited_minutes for c in self.approval_checks if c.reason)

    @property
    def actual_overtime_minutes(self) -> int:
        # 还原审批裁切前的实际加班，含无需审批的时段。
        return self.overtime_minutes + sum(c.actual_minutes - c.credited_minutes for c in self.approval_checks)

    @property
    def overtime_hours(self) -> float:
        return round(self.overtime_minutes / 60, 2)

    @property
    def has_overtime(self) -> bool:
        return self.overtime_minutes > 0

    @property
    def has_attendance_signal(self) -> bool:
        return bool(
            self.raw_punch_count or self.additional_punch_count
            or self.start_time_text or self.end_time_text
            or self.first_clock_in or self.last_clock_out or "加班" in self.approval_text
        )

    @property
    def workday_overtime_minutes(self) -> int:
        return self.overtime_minutes - self.company_holiday_overtime_minutes if self.overtime_type == "工作日" else 0

    @property
    def rest_day_overtime_minutes(self) -> int:
        if self.overtime_type == "休息日":
            return self.overtime_minutes
        return self.company_holiday_overtime_minutes if self.overtime_type == "工作日" else 0
