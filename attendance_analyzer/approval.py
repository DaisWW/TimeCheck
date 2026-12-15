from __future__ import annotations

from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from datetime import datetime
from functools import lru_cache
import re

from .config import FIXED_APPROVAL_TYPES, LeaveConfig
from .time_utils import minutes_between


APPROVAL_DATE = r"(?:(?:\d{4}-)?\d{1,2}-\d{1,2}|(?:\d{4}/)?\d{1,2}/\d{1,2})"
APPROVAL_INTERVAL = (
    rf"(?P<start_date>{APPROVAL_DATE})\s*"
    r"(?P<start_time>\d{1,2}:\d{2})\s*到\s*"
    rf"(?P<end_date>{APPROVAL_DATE})\s*"
    r"(?P<end_time>\d{1,2}:\d{2})"
    r"(?:\s*\d+(?:\.\d+)?(?:小时|分钟|天))?"
)


@lru_cache(maxsize=1)
def _approval_pattern(leave: LeaveConfig) -> re.Pattern[str]:
    kinds = FIXED_APPROVAL_TYPES + leave.types
    return re.compile(r"(?P<kind>" + "|".join(map(re.escape, kinds)) + r")[:：\s]*" + APPROVAL_INTERVAL)


@dataclass(frozen=True)
class OvertimeApprovalInterval:
    start: datetime
    end: datetime


@dataclass(frozen=True)
class LeaveApprovalInterval:
    kind: str
    start: datetime
    end: datetime


@dataclass(frozen=True)
class ApprovalParseIssue:
    message: str
    blocks_summary: bool = True
    start: datetime | None = None
    end: datetime | None = None


@dataclass(frozen=True)
class ParsedApprovals:
    overtime: tuple[OvertimeApprovalInterval, ...] = ()
    leave: tuple[LeaveApprovalInterval, ...] = ()
    issues: tuple[ApprovalParseIssue, ...] = ()


_EMPTY_APPROVALS = ParsedApprovals()


def parse_overtime_approval_intervals(text: str, year: int) -> list[OvertimeApprovalInterval]:
    return list(parse_approvals(text, year).overtime)


def parse_leave_approval_intervals(text: str, year: int) -> list[LeaveApprovalInterval]:
    return list(parse_approvals(text, year).leave)


def approval_parse_issues(text: str, year: int) -> list[ApprovalParseIssue]:
    return list(parse_approvals(text, year).issues)


def merge_intervals(intervals: Iterable[tuple[datetime, datetime]]) -> list[tuple[datetime, datetime]]:
    merged: list[tuple[datetime, datetime]] = []
    for start, end in sorted(intervals):
        if not merged or start > merged[-1][1]:
            merged.append((start, end))
        elif end > merged[-1][1]:
            merged[-1] = (merged[-1][0], end)
    return merged


def overlapping_interval_minutes(
    start: datetime,
    end: datetime,
    intervals: Sequence[LeaveApprovalInterval],
) -> int:
    if end <= start or not intervals:
        return 0
    overlaps = merge_intervals(
        (max(start, interval.start), min(end, interval.end))
        for interval in intervals
        if interval.start < end and interval.end > start
    )
    return sum(minutes_between(left, right) for left, right in overlaps)


def parse_approvals(text: str, year: int, leave_config: LeaveConfig = LeaveConfig()) -> ParsedApprovals:
    if not text:
        return _EMPTY_APPROVALS
    overtime: list[OvertimeApprovalInterval] = []
    leave: list[LeaveApprovalInterval] = []
    issues: list[ApprovalParseIssue] = []
    pattern = _approval_pattern(leave_config)

    for part in re.split(r"[，,；;\n]+", text):
        part = part.strip()
        if not part:
            continue
        interval_match = pattern.fullmatch(part)
        if interval_match is None:
            issues.append(
                ApprovalParseIssue(
                    message=f"审批无法完整解析：{part!r}。请核对“考勤规则 → 请假”中的假别及时间格式。应为已知审批类型 + MM-DD HH:MM到MM-DD HH:MM，可附数字时长；多项用逗号、分号或换行分隔。",
                )
            )
            continue

        kind = interval_match.group("kind")
        try:
            start = _parse_datetime(
                interval_match.group("start_date"), interval_match.group("start_time"), year
            )
            end = _parse_datetime(
                interval_match.group("end_date"), interval_match.group("end_time"), year
            )
        except ValueError:
            issues.append(
                ApprovalParseIssue(
                    message=f"{kind}审批的日期或时间无效，未参与自动计算。",
                )
            )
            continue

        supplement = kind in {"补卡", "补卡申请"}
        if end < start or (end == start and not supplement):
            issues.append(ApprovalParseIssue(
                message=f"{kind}审批结束时间必须晚于开始时间；不自动补一天。跨午夜请写次日日期，跨年请写完整年份。",
            ))
            continue
        if supplement:
            issues.append(ApprovalParseIssue(
                message="存在补卡申请；当前不会自动用审批替代原始打卡，请 HR 确认后补卡并重新统计。",
                blocks_summary=False,
                start=start,
                end=end,
            ))
            continue
        if kind == "加班":
            overtime.append(OvertimeApprovalInterval(start=start, end=end))
        else:
            leave.append(LeaveApprovalInterval(kind=kind, start=start, end=end))

    return ParsedApprovals(tuple(overtime), tuple(leave), tuple(issues))


def _parse_datetime(date_text: str, time_text: str, year: int) -> datetime:
    parts = re.split(r"[-/]", date_text)
    if len(parts) == 3:
        year = int(parts.pop(0))
    month_text, day_text = parts
    hour_text, minute_text = time_text.split(":")
    return datetime(year, int(month_text), int(day_text), int(hour_text), int(minute_text))
