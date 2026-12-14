from __future__ import annotations

from .config import AppConfig
from .models import OvertimeResult


def summary_status(blocking: int, supplements: int, reviews: int, issues: int = 0) -> str:
    if blocking:
        return "待人工确认，汇总未生效"
    if supplements:
        return "待补卡，缺卡日不计加班"
    if reviews:
        return "待审核"
    return "有效（有待确认项）" if issues else "有效"


def anomalies_for(
    result: OvertimeResult, config: AppConfig, supplement_issue: tuple[str, str] | None,
) -> list[tuple[str, str]]:
    anomalies: list[tuple[str, str]] = []
    start_missing = not result.start_time_text and bool(result.end_time_text)
    end_missing = bool(result.start_time_text) and not result.end_time_text
    approved_non_punch = _has_approved_non_punch_reason(result, config)
    if supplement_issue is not None:
        anomalies.append(("待补卡", supplement_issue[1]))
    company_pair_confirmed = bool(result.company_holiday_period and result.punch_pair_complete)
    if start_missing and not approved_non_punch and not company_pair_confirmed:
        anomalies.append(("有下班无上班", "每日统计中缺少上班打卡时间，但存在下班打卡时间。"))
    if end_missing and not approved_non_punch and not company_pair_confirmed:
        anomalies.append(("有上班无下班", "每日统计中存在上班打卡时间，但缺少下班打卡时间。"))
    if ("缺卡" in result.start_result or "缺卡" in result.end_result) and result.raw_punch_count > 0 and not company_pair_confirmed:
        anomalies.append(("缺卡但有原始记录", "每日统计显示缺卡，但原始记录中存在该员工当天打卡流水。"))
    if result.raw_punch_count > 0 and result.valid_raw_punch_count == 0:
        anomalies.append(("原始记录全部无效", "原始记录存在打卡流水，但都被无效打卡规则排除。"))
    if reason := result.approval_review_reason:
        anomalies.append(("审批与实际打卡待审核", reason))
    if result.leave_review_reason:
        anomalies.append(("请假与外出/出差重叠" if result.business_leave_overlap_minutes else "请假待审核", result.leave_review_reason))
    if result.overtime_type != "工作日" and result.has_attendance_signal and not config.workday.count_non_workday_overtime:
        anomalies.append(("非工作日有打卡但未统计", "当天为非工作日，配置为不统计非工作日加班。"))
    if result.leave_overlap_minutes:
        anomalies.append(("请假类型重叠", f"不同请假类型重叠 {result.leave_overlap_minutes} 分钟：{result.leave_overlap_types}。"))
    return anomalies


def _has_approved_non_punch_reason(result: OvertimeResult, config: AppConfig) -> bool:
    required = result.required_work_minutes if result.required_work_minutes is not None else config.workday.work_minutes
    return required > 0 and result.approved_non_punch_minutes >= required


def supplement_punch_issue(result: OvertimeResult, config: AppConfig) -> tuple[str, str] | None:
    if result.short_punch_group:
        missing = {"上班": "下班打卡", "下班": "上班打卡", "不明": "上班和下班打卡"}
        direction = "方向不明" if result.single_punch_direction == "不明" else f"仅有{result.single_punch_direction}卡"
        return missing[result.single_punch_direction], (
            f"打卡间隔不足 {config.workday.punch_pair_min_gap_minutes} 分钟，"
            f"{direction}，请核对后补卡。"
        )
    if result.punch_pair_complete or _has_approved_non_punch_reason(result, config):
        return None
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


def calculation_status(result: OvertimeResult, config: AppConfig, missing_punch: bool) -> str:
    if result.overtime_type == "未排班":
        return "未排班，跳过"
    if missing_punch:
        return "待补卡，加班未计入"
    if result.pending_overtime_minutes and result.overtime_minutes:
        return f"部分加班待审核，已计入 {result.overtime_minutes} 分钟"
    if needs_review(result):
        return "待审核，该笔加班未计入" if result.pending_overtime_minutes else "待审核"
    if result.overtime_type != "工作日" and not config.workday.count_non_workday_overtime:
        return "休息日未统计"
    if result.company_holiday_period == "全天" and not result.has_attendance_signal:
        return "公司放假，免考勤"
    if result.first_clock_in is None or result.last_clock_out is None:
        return "未计算"
    return "有效"


def approval_status(result: OvertimeResult) -> str:
    if result.approval_review_reason:
        return "待审核"
    if result.approval_checks:
        return "已核对"
    return ""


def needs_review(result: OvertimeResult) -> bool:
    return bool(result.leave_review_reason or any(check.reason for check in result.approval_checks))


def review_type(result: OvertimeResult) -> str:
    types: list[str] = []
    if result.approval_review_reason:
        types.append("加班审批差异")
    if result.leave_review_reason:
        if result.business_leave_overlap_minutes:
            types.append("请假与外出/出差重叠")
        if result.leave_overlap_minutes:
            types.append("请假类型重叠")
        if result.leave_unclassified_minutes:
            types.append("请假工资分类")
    return "、".join(types) or "请假待审核"


def review_reason(result: OvertimeResult) -> str:
    return "；".join(reason for reason in (result.approval_review_reason, result.leave_review_reason) if reason)
