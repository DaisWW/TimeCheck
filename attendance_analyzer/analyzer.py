from __future__ import annotations

from collections import defaultdict
from collections.abc import Callable
from dataclasses import replace
from datetime import datetime, time
from pathlib import Path

from .approval import ApprovalParseIssue, LeaveApprovalInterval
from .config import AppConfig, BUSINESS_ATTENDANCE_TYPES
from .excel_reader import DingTalkWorkbookReader
from .models import AttendanceData, InputIssue, OvertimeResult, person_key
from .rules import OvertimeRule


_DUPLICATE_PUNCH_REASONS = {
    "打卡无效:已经打过卡了",
    "打卡无效:已经打过卡了，上班时间以最早打卡时间为准",
    "打卡无效:已经打过卡了，下班时间以最晚打卡时间为准",
}


class AttendanceAnalyzer:
    def __init__(self, config: AppConfig, *, stage: Callable[[str, str], None] | None = None):
        self._config = config
        self._stage = stage
        self._reader = DingTalkWorkbookReader(config)
        self._overtime_rule = OvertimeRule(config)
        self.last_input_issues: list[InputIssue] = []

    def analyze_overtime(self, input_path: Path) -> list[OvertimeResult]:
        if self._stage:
            self._stage("read", "正在读取和校验考勤文件")
        data = self._reader.read(input_path)
        results: list[OvertimeResult] = []
        multiday: dict[str, set[LeaveApprovalInterval]] = defaultdict(set)
        for day in data.daily_records:
            for item in day.approvals.leave:
                if item.kind not in BUSINESS_ATTENDANCE_TYPES and item.start.date() < item.end.date():
                    multiday[day.key[0]].add(item)

        if self._stage:
            self._stage("calculate", f"正在计算 {len(data.daily_records)} 条考勤记录")
        for index, day in enumerate(data.daily_records, 1):
            key = day.key
            punches = data.raw_punches.get(key, [])
            carried = ()
            if key[0] in multiday:
                midnight = datetime.combine(day.work_date, time.min)
                carried = tuple(item for item in multiday[key[0]] if item.start < midnight < item.end)
            results.append(self._overtime_rule.calculate(day, punches, carried_leave=carried))
            if self._stage and index % 100 == 0:
                self._stage("calculate", f"已计算 {index} / {len(data.daily_records)} 条考勤记录")

        self.last_input_issues = self._resolve_input_issues(data, results)
        return self._allocate_monthly_late_grace(results)

    def _resolve_input_issues(
        self, data: AttendanceData, results: list[OvertimeResult]
    ) -> list[InputIssue]:
        """仅将已核对的提示写入当日备注，返回仍需处理的输入问题。"""
        if not data.input_issues:
            return []
        by_day = {
            day.key: index for index, day in enumerate(data.daily_records) if results[index].review_punches
        }
        pending: list[InputIssue] = []
        notes: dict[int, list[str]] = defaultdict(list)
        excluded_rows: dict[tuple[int, str], list[int]] = defaultdict(list)
        matching_rows: dict[int, set[int]] = {}
        for issue in data.input_issues:
            key = (person_key(issue.user_id, issue.employee_name), issue.work_date)
            index = by_day.get(key)
            if index is None:
                pending.append(issue)
                continue
            result = results[index]
            if issue.issue_type == "原始数据被规则排除":
                reason = issue.raw_value.replace("：", ":").replace(",", "，")
                if reason == "打卡无效:此记录已被更新":
                    excluded_rows[index, "被更新的无效旧打卡"].append(issue.source_row)
                    continue
                if reason in _DUPLICATE_PUNCH_REASONS:
                    if index not in matching_rows:
                        minutes = {p.minute for p in result.review_punches}
                        matching_rows[index] = {p.source_row for p in data.raw_punches[key] if p.minute in minutes}
                    if issue.source_row in matching_rows[index]:
                        excluded_rows[index, "与有效卡同分钟的重复打卡"].append(issue.source_row)
                        continue
            if (issue.source_sheet == self._config.sheets.daily_sheet
                and issue.field_name == "关联的审批单" and issue.issue_type == "业务待确认"):
                unmatched = self._match_supplements(data.daily_records[index].approvals.issues, result, notes[index])
                if not unmatched:
                    continue
                issue = replace(
                    issue,
                    message="；".join(
                        f"补卡 {item.start:%Y-%m-%d %H:%M}到{item.end:%Y-%m-%d %H:%M} 未匹配到对应的单点补卡审批通过记录"
                        for item in unmatched
                    ),
                    impact="不使用补卡申请代替打卡；仍按实际有效卡计算。",
                    suggested_action="核对补卡审批状态和时间，补齐有效打卡后重新导出并统计。",
                )
            pending.append(issue)
        for (index, reason), rows in excluded_rows.items():
            notes[index].append(
                f"已自动排除 {len(rows)} 条{reason}（{self._config.sheets.raw_sheet}第 {'、'.join(map(str, rows))} 行）；当天有效打卡完整"
            )
        for index in by_day.values():
            result = results[index]
            results[index] = replace(result, notes=result.notes + notes[index], review_punches=())
        return pending

    @staticmethod
    def _match_supplements(
        requests: tuple[ApprovalParseIssue, ...], result: OvertimeResult, notes: list[str],
    ) -> list[ApprovalParseIssue]:
        punches = result.review_punches
        if result.used_daily_fallback and result.valid_raw_punch_count:
            # 只有每日统计卡带方向。同分钟相差几秒时，核对状态以原始卡为准。
            raw_minutes = {p.minute for p in punches if not p.direction}
            punches = tuple(p for p in punches if not p.direction or p.minute not in raw_minutes)
        approved = {p.minute for p in punches if p.result == "补卡审批通过"}
        on_leave = {p.minute for p in punches if p.result == "请假" and result.leave_work_minutes}
        unmatched = []
        for item in dict.fromkeys(requests):
            if item.blocks_summary or item.start != item.end:
                unmatched.append(item)
            elif item.start in approved:
                notes.append(f"补卡申请已自动核对：{item.start:%Y-%m-%d %H:%M} 与审批通过的有效打卡匹配（按分钟）")
            elif item.start in on_leave:
                notes.append(f"补卡时间已匹配：{item.start:%Y-%m-%d %H:%M}，有效打卡结果为“请假”")
            else:
                unmatched.append(item)
        return unmatched

    def _allocate_monthly_late_grace(self, results: list[OvertimeResult]) -> list[OvertimeResult]:
        allocated = list(results)
        grouped: dict[tuple[str, int, int], list[int]] = defaultdict(list)
        for index, result in enumerate(results):
            if result.late_minutes <= 0:
                allocated[index] = replace(result, late_status="无迟到")
                continue
            employee_key = person_key(result.user_id, result.employee_name)
            grouped[(employee_key, result.work_date.year, result.work_date.month)].append(index)

        workday = self._config.workday
        for indices in grouped.values():
            indices.sort(key=lambda index: results[index].work_date)
            remaining = workday.late_grace_minutes_per_month
            for occurrence, index in enumerate(indices, 1):
                result = results[index]
                grace_minutes = 0
                if occurrence <= workday.late_grace_occurrences_per_month:
                    grace_minutes = min(result.late_minutes, remaining)
                    remaining -= grace_minutes
                chargeable_minutes = result.late_minutes - grace_minutes
                if not chargeable_minutes:
                    detail = f"本次宽限 {grace_minutes} 分钟"
                elif grace_minutes:
                    detail = f"宽限 {grace_minutes} 分钟，扣款 {chargeable_minutes} 分钟"
                else:
                    detail = f"扣款 {chargeable_minutes} 分钟"

                allocated[index] = replace(
                    result,
                    late_occurrence_number=occurrence,
                    late_grace_minutes=grace_minutes,
                    late_chargeable_minutes=chargeable_minutes,
                    late_status=f"第{occurrence}次迟到：{detail}",
                )

        return allocated
