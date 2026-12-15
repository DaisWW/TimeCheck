from __future__ import annotations

from dataclasses import dataclass
from datetime import timedelta

from .config import AppConfig
from .models import OvertimeResult
from .time_utils import fmt_time


@dataclass(frozen=True, slots=True)
class ReviewedDay:
    """同一份报表的各张工作表共用每日审核结果。"""

    result: OvertimeResult
    supplement: tuple[str, str] | None
    anomalies: tuple[tuple[str, str], ...]
    approval_status: str
    review_reason: str
    status: str
    explanation: str


def summary_status(blocking: int, supplements: int, reviews: int, issues: int = 0, *, reminders: int = 0) -> str:
    if blocking:
        return "待人工确认，汇总未生效"
    if supplements:
        return "待补卡，缺卡日不计加班"
    if reviews:
        return "待审核"
    if issues:
        return "有效（有待确认项）"
    return "有效（加班提醒）" if reminders else "有效"


def review_day(result: OvertimeResult, config: AppConfig) -> ReviewedDay:
    supplement = supplement_punch_issue(result, config)
    anomalies: list[tuple[str, str]] = []
    if supplement:
        anomalies.append(("待补卡", supplement[1]))
    company_pair_confirmed = result.company_holiday_period and result.punch_pair_complete
    if (bool(result.start_time_text) != bool(result.end_time_text)
        and not company_pair_confirmed and not _has_approved_non_punch_reason(result, config)):
        if result.end_time_text:
            anomalies.append(("有下班无上班", "每日统计中缺少上班打卡时间，但存在下班打卡时间。"))
        else:
            anomalies.append(("有上班无下班", "每日统计中存在上班打卡时间，但缺少下班打卡时间。"))
    if ("缺卡" in result.start_result or "缺卡" in result.end_result) and result.raw_punch_count > 0 and not company_pair_confirmed:
        anomalies.append(("缺卡但有原始记录", "每日统计显示缺卡，但原始记录中存在该员工当天打卡流水。"))
    if result.raw_punch_count > 0 and result.valid_raw_punch_count == 0:
        anomalies.append(("原始记录全部无效", "原始记录存在打卡流水，但都被无效打卡规则排除。"))
    approval_reason = result.approval_review_reason
    if approval_reason:
        approval_status = "加班提醒（已计入）"
        anomalies.append(("加班提醒（已计入）", approval_reason))
    else:
        approval_status = "已核对" if result.approval_checks else ""
    if result.leave_review_reason:
        anomalies.append(("请假与外出/出差重叠" if result.business_leave_overlap_minutes else "请假待审核", result.leave_review_reason))
    if result.overtime_type != "工作日" and result.has_attendance_signal and not config.workday.count_non_workday_overtime:
        anomalies.append(("非工作日有打卡但未统计", "当天为非工作日，配置为不统计非工作日加班。"))
    if result.leave_overlap_minutes:
        anomalies.append(("请假类型重叠", f"不同请假类型重叠 {result.leave_overlap_minutes} 分钟：{result.leave_overlap_types}。"))

    review_reason = "；".join(filter(None, (approval_reason, result.leave_review_reason)))
    return ReviewedDay(
        result=result,
        supplement=supplement,
        anomalies=tuple(anomalies),
        approval_status=approval_status,
        review_reason=review_reason,
        status=_calculation_status(result, config, missing=bool(supplement), reminder=bool(approval_reason)),
        explanation=_calculation_text(result),
    )


def _has_approved_non_punch_reason(result: OvertimeResult, config: AppConfig) -> bool:
    required = result.required_work_minutes if result.required_work_minutes is not None else config.workday.work_minutes
    return required > 0 and result.approved_non_punch_minutes >= required


def supplement_punch_issue(result: OvertimeResult, config: AppConfig) -> tuple[str, str] | None:
    if result.punch_pair_complete or _has_approved_non_punch_reason(result, config):
        return None
    if result.short_punch_group:
        missing = {"上班": "下班打卡", "下班": "上班打卡", "不明": "上班和下班打卡"}
        direction = "方向不明" if result.single_punch_direction == "不明" else f"仅有{result.single_punch_direction}卡"
        return missing[result.single_punch_direction], (
            f"打卡间隔不足 {config.workday.punch_pair_min_gap_minutes} 分钟，"
            f"{direction}，请核对后补卡。"
        )
    if not result.shift.strip() or (result.overtime_type != "工作日" and not result.has_attendance_signal):
        return None
    direction = result.single_punch_direction
    if direction == "不明":
        return "打卡（方向待核对）", "有效打卡方向不明，请核对上下班时间后补卡。"
    if direction == "下班" or (not direction and not result.start_time_text and result.end_time_text):
        missing_type = "上班打卡"
    elif direction == "上班" or (not direction and result.start_time_text and not result.end_time_text):
        missing_type = "下班打卡"
    else:
        missing_type = "上班和下班打卡"
    return missing_type, "缺少成对有效打卡，当天加班不计入，补卡后需重新统计。"


def _calculation_status(result: OvertimeResult, config: AppConfig, *, missing: bool, reminder: bool) -> str:
    if result.overtime_type == "未排班":
        return "未排班，跳过"
    if missing:
        return "待补卡，加班未计入"
    if result.leave_review_reason:
        return "请假待审核，加班已计入" if result.has_overtime else "请假待审核"
    if reminder:
        return "有效（加班提醒）"
    if result.overtime_type != "工作日" and not config.workday.count_non_workday_overtime:
        return "休息日未统计"
    if result.company_holiday_period == "全天" and not result.has_attendance_signal:
        return "公司放假，免考勤"
    if result.first_clock_in is None or result.last_clock_out is None:
        return "未计算"
    return "有效"


def review_type(result: OvertimeResult) -> str:
    types: list[str] = []
    if result.approval_review_reason:
        types.append("加班提醒（已计入）")
    if result.leave_review_reason:
        if result.business_leave_overlap_minutes:
            types.append("请假与外出/出差重叠")
        if result.leave_overlap_minutes:
            types.append("请假类型重叠")
        if result.leave_unclassified_minutes:
            types.append("请假工资分类")
    return "、".join(types) or "请假待审核"


def _calculation_text(result: OvertimeResult) -> str:
    details = _leave_calculation_text(result)
    for check in result.approval_checks:
        intervals = "、".join(f"{fmt_time(a)}–{fmt_time(b)}" for a, b in check.windows)
        details += f"；{check.scope}计时区间 {intervals}"
        if check.reason:
            details += f"（{check.reason}）"
    if result.business_attendance_minutes:
        details += f"；外出/出差按审批区间扣午休计出勤 {result.business_attendance_minutes} 分钟"
    if result.company_holiday_period == "全天" and not result.has_attendance_signal:
        return "公司全天放假，免考勤，不计迟到或请假；无实际加班。"
    if result.company_holiday_period and result.overtime_type == "工作日":
        return (
            f"公司{result.company_holiday_period}放假；当天应出勤 {result.required_work_minutes} 分钟，"
            f"标准下班 {fmt_time(result.standard_end)}；公司放假时段按休息日计 {result.company_holiday_overtime_minutes} 分钟"
            f"（{fmt_time(result.company_holiday_overtime_start)}至{fmt_time(result.company_holiday_overtime_end)}），"
            f"工作日加班另计 {result.workday_overtime_minutes} 分钟；合计 {result.overtime_minutes} 分钟；"
            f"公司放假抵扣迟到 {result.late_company_holiday_exempt_minutes} 分钟，规则后迟到 {result.late_minutes} 分钟{details}。"
        )
    if result.overtime_type != "工作日" and result.first_clock_in and result.last_clock_out:
        deduction = f"固定午休扣除 {result.lunch_break_minutes} 分钟"
        if result.dinner_break_minutes:
            deduction += f"，晚餐扣除 {result.dinner_break_minutes} 分钟"
        return f"{result.overtime_type}首个有效打卡 {fmt_time(result.first_clock_in)}，最后有效打卡 {fmt_time(result.last_clock_out)}；{deduction}；计入 {result.overtime_minutes} 分钟{details}。"
    late_text = ""
    if result.late_minutes:
        late_text = f"；规则后迟到 {result.late_minutes} 分钟，宽限 {result.late_grace_minutes} 分钟，扣工资 {result.late_chargeable_minutes} 分钟"
    if result.first_clock_in is None or result.last_clock_out is None or result.standard_end is None:
        notes = "；".join(result.notes) or "缺少有效上下班打卡"
        return f"未计算加班，{notes}{late_text}{details}。"
    if result.first_clock_in.date() > result.work_date:
        return f"次日 {fmt_time(result.first_clock_in)} 至 {fmt_time(result.last_clock_out)} 归属原考勤日，不判迟到，计入加班 {result.overtime_minutes} 分钟{details}。"
    scheduled_start = result.standard_end + timedelta(minutes=result.dinner_break_minutes)
    return f"首个有效打卡 {fmt_time(result.first_clock_in)}，弹性下班 {fmt_time(result.standard_end)}，晚餐 {result.dinner_break_minutes} 分钟，规定起算 {fmt_time(scheduled_start)}，实际起算 {fmt_time(result.overtime_start)}，最后有效打卡 {fmt_time(result.last_clock_out)}，计入 {result.overtime_minutes} 分钟{late_text}{details}。"


def _leave_calculation_text(result: OvertimeResult) -> str:
    if not result.approved_leave_minutes:
        return ""
    text = f"；请假审批区间覆盖 {result.approved_leave_minutes} 分钟，按当天区间扣午休并限制日上限后有效 {result.leave_work_minutes} 分钟"
    if result.late_leave_exempt_minutes:
        text += f"，抵扣迟到 {result.late_leave_exempt_minutes} 分钟"
    if result.leave_overlap_minutes:
        text += f"，重叠 {result.leave_overlap_minutes} 分钟待 HR 确认"
    return text
