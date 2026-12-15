from __future__ import annotations

from collections import Counter, defaultdict
from collections.abc import Callable, Iterable
from copy import copy
from datetime import date, datetime, timedelta
from itertools import chain, groupby
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook
from openpyxl.cell import Cell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.writer.excel import ExcelWriter

from .config import AppConfig
from .models import InputIssue, OvertimeResult
from .report_review import ReviewedDay, review_day, review_type, summary_status
from .time_utils import fmt_dt, fmt_time


INVALID_SHEET_CHARS = re.compile(r"[\\/*?:\[\]]")

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
RED_FONT = Font(color="9C0006", bold=True)
AMBER_FILL = PatternFill("solid", fgColor="FFEB9C")
AMBER_FONT = Font(color="9C6500")
YELLOW_FILL = PatternFill("solid", fgColor="FFF2CC")
GRID_BORDER = Border(bottom=Side(style="hair", color="D9E2F3"))


class OvertimeReportWriter:
    """Write one auditable workbook for one input month."""

    def __init__(self, config: AppConfig, *, stage: Callable[[str, str], None] | None = None):
        self._config = config
        self._stage = stage

    def write(
        self,
        output_path: Path,
        results: list[OvertimeResult],
        input_issues: list[InputIssue] | None = None,
    ) -> None:
        input_issues = input_issues or []
        results = sorted(results, key=lambda item: (item.work_date, item.employee_name, item.user_id))
        days = [review_day(result, self._config) for result in results]
        grouped = _group_by_employee(days)
        issues_by_employee: dict[tuple[str, str], list[InputIssue]] = defaultdict(list)
        for issue in input_issues:
            issues_by_employee[(issue.employee_name, issue.user_id)].append(issue)
        dates = _date_range(results[0].work_date, results[-1].work_date) if results else []

        workbook = Workbook()
        if self._stage:
            self._stage("report", "正在生成总览和员工明细")
        overview = workbook.active
        overview.title = "总览"
        self._write_overview(overview, grouped, issues_by_employee, dates)

        # Employee tabs are the primary detailed view. They show every
        # calendar date in the input period, including days without punches.
        used_names = {"总览"}
        for employee_index, ((name, user_id), employee_days) in enumerate(grouped.items(), 1):
            sheet_name = _unique_sheet_name(name, used_names, employee_index)
            employee_sheet = workbook.create_sheet(sheet_name)
            self._write_employee_detail(
                employee_sheet,
                employee_days,
                issues_by_employee.get((name, user_id), []),
                dates,
            )
            if self._stage:
                self._stage("report", f"已生成 {employee_index} / {len(grouped)} 份员工明细")

        self._write_supplement_punch_notifications(workbook.create_sheet("待补卡通知"), days)
        self._write_approval_reviews(workbook.create_sheet("待审核清单"), days)
        self._write_input_issues(workbook.create_sheet("待人工确认"), input_issues)
        self._write_anomalies(workbook.create_sheet("异常数据"), days)
        self._write_daily_summary(workbook.create_sheet("每日汇总"), days, input_issues)

        # Retain the former all-person tabs for existing HR scripts.
        self._write_detail(workbook.create_sheet("加班明细"), days)
        self._write_employee_summary(workbook.create_sheet("员工汇总"), grouped, issues_by_employee)
        self._write_config(workbook.create_sheet("配置"), output_path, input_issues)

        for sheet in workbook.worksheets:
            _finish_sheet(sheet)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        if self._stage:
            self._stage("save", "正在保存 Excel 报表，请稍候")
        with ZipFile(output_path, "w", ZIP_DEFLATED, allowZip64=True, compresslevel=1) as archive:
            ExcelWriter(workbook, archive).save()

    def _write_overview(
        self,
        sheet,
        grouped: dict[tuple[str, str], list[ReviewedDay]],
        issues_by_employee: dict[tuple[str, str], list[InputIssue]],
        dates: list[date],
    ) -> None:
        leave_types = self._leave_types(chain.from_iterable(grouped.values()))
        legacy_headers = [
            "姓名", "UserId", "统计期间", "统计状态", "记录天数", "有效统计天数",
            "加班天数", "加班总分钟", "加班总小时", "工作日加班分钟", "休息日加班分钟",
            "节假日加班分钟", "待审核加班分钟", "漏卡天数", "请假审批覆盖分钟(原始)",
            "请假有效分钟(扣午休)",
        ]
        legacy_headers.extend(
            f"{kind}分钟" + ("(不扣)" if kind in self._config.leave.non_deductible else "")
            for kind in leave_types
        )
        legacy_headers.extend([
            "其他请假分钟", "不扣工资请假分钟", "扣工资请假分钟", "请假重叠分钟",
            "原始迟到次数", "原始迟到分钟", "请假抵扣迟到分钟", "规则后迟到次数",
            "规则后迟到分钟", "宽限迟到分钟",
            "扣工资迟到次数", "扣工资迟到分钟", "待审核天数", "异常天数",
            "人工确认条数", "阻断人工确认条数", "人工确认状态", "请假与加班并存天数",
        ])
        friendly_headers = [
            "加班时间（分钟）", "加班时间（小时）",
            "工作日加班时间（分钟）", "休息日加班时间（分钟）", "节假日加班时间（分钟）",
            "其中提醒加班分钟（已计入）",
            "请假时间（分钟）", "请假时间（不扣工资）（分钟）", "请假时间（扣工资）（分钟）",
            "请假重叠时间（分钟）",
            "迟到次数（原始）", "迟到时间（分钟）", "请假抵扣时间（分钟）",
            "迟到次数（规则后）", "迟到宽限时间（分钟）", "迟到计入次数", "迟到计入时间（分钟）",
            "时间差额（分钟）",
            "待审核天数", "漏卡天数", "异常天数", "人工确认条数", "阻断人工确认条数",
            "人工确认状态", "请假与加班并存天数",
            "外出/出差出勤时间（分钟）", "工资分类待确认请假（分钟）",
            "公司放假加班时间（分钟）", "公司放假抵扣迟到时间（分钟）",
        ]
        headers = legacy_headers[:7] + friendly_headers + legacy_headers[7:] + ["待审核加班时间（分钟）"]
        sheet.append(headers)

        # Keep the first occurrence when a friendly field intentionally mirrors
        # an older audit field.  The legacy columns remain available (hidden)
        # for existing HR scripts and backwards-compatible checks.
        header_index: dict[str, int] = {}
        for index, value in enumerate(headers):
            header_index.setdefault(str(value), index)

        period_text = _period_text(dates)
        for employee, days in grouped.items():
            issues = issues_by_employee.get(employee, [])
            output_row = _overview_row(days, issues, period_text, leave_types)
            cells = _append_row(sheet, output_row)
            if output_row[header_index["漏卡天数"]]:
                _mark_row(cells, RED_FILL, RED_FONT)
            elif output_row[header_index["待审核天数"]] or output_row[header_index["其中提醒加班分钟（已计入）"]]:
                _mark_cells(
                    cells,
                    {header_index["统计状态"], header_index["待审核天数"], header_index["其中提醒加班分钟（已计入）"]},
                    AMBER_FILL,
                    AMBER_FONT,
                )
            elif issues:
                _mark_cells(
                    cells,
                    {
                        header_index["统计状态"],
                        header_index["人工确认条数"],
                        header_index["阻断人工确认条数"],
                        header_index["人工确认状态"],
                    },
                    YELLOW_FILL,
                    None,
                )

        _style_header(sheet)
        # The compact block above is the reader-facing view.  Keep the old
        # metric columns hidden but present for audit/backward compatibility.
        visible_columns = 7 + len(friendly_headers)
        for column in range(visible_columns + 1, sheet.max_column + 1):
            sheet.column_dimensions[get_column_letter(column)].hidden = True

    def _leave_types(self, days: Iterable[ReviewedDay]) -> list[str]:
        found = {kind for day in days for kind in day.result.leave_minutes_by_type}
        ordered = [kind for kind in self._config.leave.types if kind in found]
        ordered.extend(sorted(found.difference(ordered)))
        return ordered

    def _write_employee_detail(
        self,
        sheet,
        days: list[ReviewedDay],
        input_issues: list[InputIssue],
        dates: list[date],
    ) -> None:
        leave_types = self._leave_types(days)
        headers = [
            "日期", "星期", "班次", "日类型", "每日统计上班打卡", "上班打卡结果",
            "每日统计下班打卡", "下班打卡结果", "首个有效打卡", "最后有效打卡",
            "成对有效打卡", "跨午夜按考勤日期归属", "原始记录数", "有效记录数",
            "使用每日统计兜底", "每日统计源行", "加班开始", "加班结束", "原始加班分钟",
            "午休扣除分钟", "晚餐扣除分钟", "计入加班分钟", "计入加班小时", "加班计算说明",
            "关联审批单", "请假类型", "请假审批覆盖分钟(原始)", "请假有效分钟(扣午休)",
        ]
        headers.extend(f"{kind}分钟" for kind in leave_types)
        headers.extend([
            "其他请假分钟", "不扣工资请假分钟", "扣工资请假分钟", "请假重叠分钟",
            "原始迟到分钟", "请假抵扣迟到分钟", "规则后迟到分钟", "迟到次数(月内)",
            "宽限迟到分钟", "扣工资迟到分钟", "迟到状态", "审批加班分钟", "审批差异分钟",
            "审批核对状态", "漏卡", "人工确认条数", "人工确认状态", "异常状态", "统计状态", "备注",
            "外出/出差出勤分钟", "工资分类待确认请假分钟",
            "公司放假时段", "公司放假说明", "公司放假加班分钟", "公司放假加班开始", "公司放假加班结束",
            "工作日加班分钟", "休息日加班分钟", "公司放假抵扣迟到分钟", "当天应出勤分钟",
        ])
        sheet.append(headers)

        header_index = {str(value): index for index, value in enumerate(headers)}

        by_date = {day.result.work_date: day for day in days}
        issue_counts = Counter(issue.work_date for issue in input_issues)
        for work_date in dates:
            day = by_date.get(work_date)
            result = day.result if day else None
            values = _employee_detail_row(day, work_date, issue_counts[work_date], self._config, leave_types)
            holiday = self._config.company_holiday_on(work_date)
            cells = _append_row(sheet, values + [
                result.business_attendance_minutes if result else 0,
                result.leave_unclassified_minutes if result else 0,
                holiday.period if holiday else "", holiday.note if holiday else "",
                result.company_holiday_overtime_minutes if result else 0,
                fmt_dt(result.company_holiday_overtime_start) if result else "",
                fmt_dt(result.company_holiday_overtime_end) if result else "",
                result.workday_overtime_minutes if result else 0,
                result.rest_day_overtime_minutes if result else 0,
                result.late_company_holiday_exempt_minutes if result else 0,
                result.required_work_minutes if result else 0,
            ])
            if values[header_index["漏卡"]]:
                _mark_row(cells, RED_FILL, RED_FONT)
            elif values[header_index["人工确认状态"]] == "待处理":
                _mark_cells(
                    cells,
                    {header_index["人工确认状态"], header_index["异常状态"]},
                    YELLOW_FILL,
                    None,
                )
            elif day and day.review_reason:
                _mark_cells(
                    cells,
                    {header_index["异常状态"], header_index["统计状态"]},
                    AMBER_FILL,
                    AMBER_FONT,
                )

        _style_header(sheet)

    @staticmethod
    def _write_detail(sheet, days: list[ReviewedDay]) -> None:
        headers = [
            "姓名", "UserId", "日期", "班次", "加班类型", "上班打卡", "下班打卡", "弹性下班",
            "午休扣除(分钟)", "晚餐扣除(分钟)", "加班开始", "加班结束", "原始加班分钟",
            "计入加班分钟", "计入加班小时", "关联审批单", "请假审批覆盖当日分钟(非计薪)",
            "请假有效分钟(扣午休)", "请假类型", "不扣工资请假分钟", "扣工资请假分钟", "请假重叠分钟",
            "审批加班分钟", "审批差异(分钟)", "审批核对状态", "原始迟到分钟", "请假抵扣迟到分钟",
            "迟到分钟", "迟到次数(月内)", "宽限迟到分钟", "扣款迟到分钟", "迟到状态", "统计状态",
            "备注", "计算说明",
            "公司放假时段", "公司放假说明", "公司放假加班分钟", "工作日加班分钟", "休息日加班分钟",
            "公司放假抵扣迟到分钟", "当天应出勤分钟",
        ]
        sheet.append(headers)
        for day in days:
            cells = _append_row(sheet, _legacy_detail_row(day))
            if day.supplement:
                _mark_row(cells, RED_FILL, RED_FONT)
        _style_header(sheet)

    @staticmethod
    def _write_employee_summary(
        sheet, grouped: dict[tuple[str, str], list[ReviewedDay]],
        issues_by_employee: dict[tuple[str, str], list[InputIssue]],
    ) -> None:
        sheet.append([
            "姓名", "UserId", "统计状态", "阻断输入条数", "待补卡天数", "待审核天数",
            "计入加班天数", "计入加班分钟", "计入加班小时", "迟到次数", "迟到分钟",
            "请假抵扣迟到分钟", "宽限迟到分钟", "扣款迟到分钟",
            "待审核加班分钟",
        ])
        for (name, user_id), days in grouped.items():
            blocking_issue_count = sum(issue.blocks_summary for issue in issues_by_employee.get((name, user_id), ()))
            items, supplement_count, review_count, reminders = _summary_items(days)
            minutes = sum(item.overtime_minutes for item in items)
            row = [
                name, user_id, summary_status(blocking_issue_count, supplement_count, review_count, reminders=reminders),
                blocking_issue_count, supplement_count, review_count, sum(item.has_overtime for item in items),
                minutes, round(minutes / 60, 2), sum(item.late_minutes > 0 for item in items),
                sum(item.late_minutes for item in items), sum(item.late_leave_exempt_minutes for item in items),
                sum(item.late_grace_minutes for item in items), sum(item.late_chargeable_minutes for item in items),
                0,  # 旧版待审核加班列保留为零，防止旧脚本重复相加。
            ]
            cells = _append_row(sheet, row)
            if supplement_count:
                _mark_row(cells, RED_FILL, RED_FONT)
        _style_header(sheet)

    @staticmethod
    def _write_daily_summary(
        sheet, days: list[ReviewedDay], input_issues: list[InputIssue]
    ) -> None:
        sheet.append([
            "日期", "统计状态", "人工确认条数", "阻断输入条数", "漏卡人数", "待审核人数",
            "加班人数", "加班分钟", "加班小时", "工作日加班分钟", "休息日加班分钟", "节假日加班分钟",
            "请假有效分钟", "扣工资请假分钟", "原始迟到分钟", "请假抵扣迟到分钟", "规则后迟到分钟",
            "宽限迟到分钟", "扣工资迟到分钟",
            "公司放假加班分钟", "公司放假抵扣迟到分钟",
            "待审核加班分钟",
        ])
        issues_by_date = Counter(issue.work_date for issue in input_issues)
        blocking_by_date = Counter(issue.work_date for issue in input_issues if issue.blocks_summary)
        # write 已按考勤日期排序，每次只汇总一天。
        for work_date, daily_records in groupby(days, key=lambda day: day.result.work_date):
            issue_count = issues_by_date[work_date]
            blocking = blocking_by_date[work_date]
            items, supplement, reviews, reminders = _summary_items(daily_records)
            minutes = sum(item.overtime_minutes for item in items)
            status = summary_status(blocking, supplement, reviews, issue_count, reminders=reminders)
            cells = _append_row(sheet, [
                work_date, status, issue_count, blocking, supplement, reviews,
                sum(item.has_overtime for item in items), minutes, round(minutes / 60, 2),
                sum(item.workday_overtime_minutes for item in items),
                sum(item.rest_day_overtime_minutes for item in items),
                sum(item.overtime_minutes for item in items if item.overtime_type == "节假日"),
                sum(item.leave_work_minutes for item in items), sum(item.leave_deductible_minutes for item in items),
                sum(item.late_raw_minutes for item in items), sum(item.late_leave_exempt_minutes for item in items),
                sum(item.late_minutes for item in items), sum(item.late_grace_minutes for item in items),
                sum(item.late_chargeable_minutes for item in items),
                sum(item.company_holiday_overtime_minutes for item in items),
                sum(item.late_company_holiday_exempt_minutes for item in items),
                0,  # 旧版待审核加班列保留为零，防止旧脚本重复相加。
            ])
            if supplement:
                _mark_row(cells, RED_FILL, RED_FONT)
            elif reviews or reminders:
                _mark_cells(cells, {1, 5} if reviews else {1}, AMBER_FILL, AMBER_FONT)
            elif issue_count:
                _mark_cells(cells, {1, 2}, YELLOW_FILL, None)
        _style_header(sheet)

    @staticmethod
    def _write_supplement_punch_notifications(sheet, days: list[ReviewedDay]) -> None:
        sheet.append(["姓名", "UserId", "日期", "班次", "需补打卡", "原因", "关联审批单", "建议通知"])
        notification_count = 0
        for day in days:
            if not day.supplement:
                continue
            result = day.result
            missing_type, reason = day.supplement
            cells = _append_row(sheet, [
                result.employee_name, result.user_id, result.work_date, result.shift, missing_type,
                reason, result.approval_text,
                f"请补齐 {result.work_date:%Y-%m-%d} 的{missing_type}；补卡后重新导出考勤并运行本工具。",
            ])
            _mark_row(cells, RED_FILL, RED_FONT)
            notification_count += 1
        if notification_count == 0:
            sheet.append(["未发现待补卡记录"])
        _style_header(sheet)

    def _write_approval_reviews(self, sheet, days: list[ReviewedDay]) -> None:
        sheet.append([
            "姓名", "UserId", "日期", "加班类型", "审核类型", "当日已计入加班分钟",
            "其中提醒加班分钟（已计入）", "审核原因", "实际首个打卡", "实际最后打卡",
            "实际加班分钟", "请假有效分钟", "请假重叠分钟", "审批加班分钟", "差异(分钟)",
            "起止合计容差(分钟)", "关联审批单", "需通知HR",
            "公司放假时段", "公司放假加班分钟", "审批核对范围", "审批核对实际分钟",
            "待审核加班分钟", "起止误差合计(分钟)",
        ])
        review_count = 0
        for day in days:
            if not day.review_reason:
                continue
            result = day.result
            checks = result.approval_checks
            errors = [c for c in checks if c.time_error_minutes is not None]
            if len(checks) > 1:
                error_text = "、".join(f"{c.scope} {c.time_error_minutes:g}" for c in errors)
            else:
                error_text = errors[0].time_error_minutes if errors else None
            cells = _append_row(sheet, [
                result.employee_name, result.user_id, result.work_date, result.overtime_type,
                review_type(result), result.overtime_minutes, result.reminded_overtime_minutes, day.review_reason,
                fmt_dt(result.first_clock_in), fmt_dt(result.last_clock_out),
                result.actual_overtime_minutes, result.leave_work_minutes, result.leave_overlap_minutes,
                result.approval_overtime_minutes, result.approval_difference_minutes,
                self._config.rest_day.approval_difference_tolerance_minutes, result.approval_text,
                "是", result.company_holiday_period, result.company_holiday_overtime_minutes,
                "、".join(c.scope for c in checks) or "无须核对加班",
                sum(c.actual_minutes for c in checks),
                0, error_text,
            ])
            _mark_row(cells, AMBER_FILL, AMBER_FONT)
            review_count += 1
        if review_count == 0:
            sheet.append(["未发现待审核记录"])
        _style_header(sheet)

    @staticmethod
    def _write_anomalies(sheet, days: list[ReviewedDay]) -> None:
        sheet.append([
            "异常类型", "姓名", "UserId", "日期", "班次", "上班打卡结果", "下班打卡结果",
            "原始记录数", "有效原始记录数", "使用每日统计兜底", "关联审批单", "说明",
        ])
        anomaly_count = 0
        for day in days:
            result = day.result
            for anomaly_type, message in day.anomalies:
                cells = _append_row(sheet, [
                    anomaly_type, result.employee_name, result.user_id, result.work_date, result.shift,
                    result.start_result, result.end_result, result.raw_punch_count, result.valid_raw_punch_count,
                    "是" if result.used_daily_fallback else "", result.approval_text, message,
                ])
                if "补卡" in anomaly_type or "缺卡" in anomaly_type:
                    _mark_row(cells, RED_FILL, RED_FONT)
                else:
                    _mark_row(cells, AMBER_FILL, AMBER_FONT)
                anomaly_count += 1
        if anomaly_count == 0:
            sheet.append(["未发现异常数据"])
        _style_header(sheet)

    @staticmethod
    def _write_input_issues(sheet, input_issues: list[InputIssue]) -> None:
        sheet.append([
            "来源工作表", "源行号", "姓名", "UserId", "考勤日期", "字段", "原始值", "问题",
            "对统计的影响", "建议处理", "问题类型", "阻断自动汇总",
        ])
        for issue in input_issues:
            cells = _append_row(sheet, [
                issue.source_sheet, issue.source_row, issue.employee_name, issue.user_id, issue.work_date,
                issue.field_name, issue.raw_value, issue.message, issue.impact, issue.suggested_action,
                issue.issue_type, "是" if issue.blocks_summary else "否",
            ])
            _mark_row(cells, YELLOW_FILL, None)
        if not input_issues:
            sheet.append(["未发现需要人工确认的输入数据"])
        _style_header(sheet)
        for row in sheet.iter_rows(min_row=2, min_col=7, max_col=12):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

    def _write_config(self, sheet, output_path: Path, input_issues: list[InputIssue]) -> None:
        workday = self._config.workday
        overtime = self._config.overtime
        rest_day = self._config.rest_day
        rows = [
            ("输出文件", str(output_path)),
            ("输入待人工确认总条数", len(input_issues)),
            ("其中阻断自动汇总条数", sum(issue.blocks_summary for issue in input_issues)),
            ("异常处理", "加班提醒已计入汇总，核对无误直接采用，无需另加。源数据有误时修正后重新导出。工具不修改审批状态。"),
            ("输出结构", "总览 → 每位员工整月明细 → 待补卡/待审核/待人工确认/异常/配置"),
            ("弹性上班开始", workday.flex_start_begin.strftime("%H:%M")),
            ("弹性上班结束", workday.flex_start_end.strftime("%H:%M")),
            ("超过弹性上班结束时间", "按弹性上班上限加工作分钟和午休分钟推算下班时间，迟到不顺延"),
            ("工作日加班需要审批", "是" if workday.require_overtime_approval else "否"),
            ("工作日加班起算", "标准下班加晚餐与实际首卡取较晚者。两张卡均在次日凌晨时按实际间隔计算，不判迟到。"),
            ("工作分钟", workday.work_minutes),
            ("午休分钟", workday.lunch_break_minutes),
            ("迟到次数宽限上限(月)", workday.late_grace_occurrences_per_month),
            ("迟到分钟宽限上限(月)", workday.late_grace_minutes_per_month),
            ("是否统计非工作日加班", str(workday.count_non_workday_overtime)),
            ("休息班次关键字", "、".join(workday.rest_shift_keywords)),
            ("缺卡处理", "待补卡日不计加班，已知上班时间的迟到照常分配宽限和计扣。补卡后重新导出统计。"),
            ("请假处理", "按有效工作时段扣除午休，请假与同日加班独立统计"),
            ("不扣工资请假类型", "、".join(self._config.leave.non_deductible) or "无"),
            ("扣工资请假类型", "、".join(self._config.leave.deductible) or "无"),
            ("工资分类待审核请假类型", "、".join(self._config.leave.review) or "无"),
            ("外出/出差", "按有效工作时段统计出勤，与请假重叠部分先计请假并报异常"),
            ("请假时间依据", "按工作范围裁切，扣午休和重复时段后，请假和外出、出差按时间先后共用每日工作分钟上限"),
            ("请假休息日", "休息日和节假日不计请假分钟"),
            ("输入解析失败", "整体报错并返回非零退出码；列出来源和原始值，不生成本文件的统计结果"),
            (
                "固定午休",
                f"{rest_day.fixed_lunch_start:%H:%M}-"
                f"{(datetime.combine(date.min, rest_day.fixed_lunch_start) + timedelta(minutes=rest_day.fixed_lunch_minutes)):%H:%M}",
            ),
            ("审批起止误差合计容差(分钟)", rest_day.approval_difference_tolerance_minutes),
            ("加班审批计时", "按申请和有效打卡的重合部分计入，多段申请去重，工作空档不计。仅晚到和早走计入误差。"),
            ("加班提醒", "超容差、分段有工作空档或跨多日时，重合部分照计。缺申请或完全错开时按成对有效打卡计算。详见待审核清单。"),
            ("非工作日晚餐时段起点", rest_day.dinner_break_start.strftime("%H:%M")),
            ("非工作日晚餐扣除分钟", rest_day.dinner_break_minutes),
            ("额外节假日日期", "、".join(item.isoformat() for item in rest_day.holiday_dates)),
            ("节假日识别", "仅 holiday_dates 明确配置的法定节假日；其余休息班次为休息日"),
            ("输入月份要求", "同一员工同一自然月须在一份完整文件中；迟到宽限不跨文件分配"),
            ("工作日晚餐扣除分钟", overtime.dinner_break_minutes),
            ("最小加班分钟", overtime.min_overtime_minutes),
            ("取整单位分钟", overtime.rounding_unit_minutes),
            ("取整方式", overtime.rounding_mode),
            ("无效打卡前缀", "、".join(overtime.invalid_punch_prefixes)),
            ("上下班最小间隔(分钟)", workday.punch_pair_min_gap_minutes),
            ("跨午夜归属", "按原始表考勤日期归属前一考勤日"),
            ("工资金额", "当前仅输出扣工资分钟；未配置时薪/日薪，因此不计算金额"),
            ("公司放假适用", "全员；全天免考勤，半天仅对剩余工作时段核算迟到和请假；法定节假日和原休息班次优先"),
            ("公司上午放假", "午休结束到岗，原班次下班；上午工作按休息日加班，正常下班加晚餐后另计工作日加班"),
            ("公司下午放假", "午休开始可下班；之后实际工作按休息日加班扣固定午休及非工作日晚餐，不再叠加工作日加班"),
            ("公司假审批", "放假时段独立核对，工作日晚间按工作日审批开关处理，两段分别取整并汇总"),
        ]
        rows.extend((f"公司放假 {item.work_date:%Y-%m-%d}", f"{item.period}；{item.note}") for item in self._config.company_holidays)
        sheet.append(["配置项", "值"])
        for row in rows:
            sheet.append(list(row))
        _style_header(sheet)


def _group_by_employee(days: list[ReviewedDay]) -> dict[tuple[str, str], list[ReviewedDay]]:
    grouped: dict[tuple[str, str], list[ReviewedDay]] = defaultdict(list)
    for day in days:
        grouped[(day.result.employee_name, day.result.user_id)].append(day)
    return dict(sorted(grouped.items()))


def _period_text(dates: list[date]) -> str:
    if not dates:
        return ""
    start, end = dates[0], dates[-1]
    return f"{start:%Y-%m}" if start.year == end.year and start.month == end.month else f"{start:%Y-%m-%d}至{end:%Y-%m-%d}"


def _date_range(start: date, end: date) -> list[date]:
    return [start + timedelta(days=offset) for offset in range((end - start).days + 1)]


def _unique_sheet_name(name: str, used: set[str], index: int) -> str:
    safe = INVALID_SHEET_CHARS.sub("_", str(name).strip()).strip() or f"员工{index}"
    safe = safe[:31]
    candidate = safe
    suffix = 2
    while candidate in used:
        tail = f"_{suffix}"
        candidate = f"{safe[:31 - len(tail)]}{tail}"
        suffix += 1
    used.add(candidate)
    return candidate


def _summary_items(days: Iterable[ReviewedDay]) -> tuple[list[OvertimeResult], int, int, int]:
    results = []
    supplements = reviews = reminders = 0
    for day in days:
        results.append(day.result)
        supplements += day.supplement is not None
        reviews += bool(day.result.leave_review_reason)
        reminders += day.result.reminded_overtime_minutes
    return results, supplements, reviews, reminders


def _overview_row(
    days: list[ReviewedDay], input_issues: list[InputIssue], period_text: str, leave_types: list[str],
) -> list[object]:
    items, supplement_count, review_count, reminders = _summary_items(days)
    all_issue_count = len(input_issues)
    blocking_issue_count = sum(issue.blocks_summary for issue in input_issues)
    minutes = sum(item.overtime_minutes for item in items)
    anomaly_dates = {day.result.work_date for day in days if day.anomalies}
    type_minutes = {kind: sum(item.leave_minutes_by_type.get(kind, 0) for item in items) for kind in leave_types}
    effective_leave = sum(item.leave_work_minutes for item in items)
    known_minutes = sum(type_minutes.values())
    other_leave = max(effective_leave - known_minutes, 0)
    # 可见列和隐藏的旧版审计列使用同一组汇总值，列顺序分别保留。
    overtime = [
        minutes, round(minutes / 60, 2),
        sum(item.workday_overtime_minutes for item in items),
        sum(item.rest_day_overtime_minutes for item in items),
        sum(item.overtime_minutes for item in items if item.overtime_type == "节假日"),
    ]
    leave = [
        sum(item.leave_non_deductible_minutes for item in items),
        sum(item.leave_deductible_minutes for item in items), sum(item.leave_overlap_minutes for item in items),
    ]
    lateness = [
        sum(item.late_raw_minutes > 0 for item in items), sum(item.late_raw_minutes for item in items),
        sum(item.late_leave_exempt_minutes for item in items), sum(item.late_minutes > 0 for item in items),
    ]
    charges = [
        sum(item.late_grace_minutes for item in items),
        sum(item.late_chargeable_minutes > 0 for item in items), sum(item.late_chargeable_minutes for item in items),
    ]
    issues = [
        len(anomaly_dates), all_issue_count, blocking_issue_count, "待处理" if all_issue_count else "无",
        sum(bool(item.leave_work_minutes and item.actual_overtime_minutes) for item in items),
    ]
    return [
        items[0].employee_name, items[0].user_id, period_text,
        summary_status(blocking_issue_count, supplement_count, review_count, all_issue_count, reminders=reminders),
        sum(item.overtime_type != "未排班" for item in items), sum(item.punch_pair_complete for item in items),
        sum(item.has_overtime for item in items),
        *overtime, reminders, effective_leave, *leave, *lateness, *charges,
        sum(item.approval_difference_minutes or 0 for item in items),
        review_count, supplement_count, *issues,
        sum(item.business_attendance_minutes for item in items),
        sum(item.leave_unclassified_minutes for item in items),
        sum(item.company_holiday_overtime_minutes for item in items),
        sum(item.late_company_holiday_exempt_minutes for item in items),
        *overtime, 0, supplement_count, sum(item.approved_leave_minutes for item in items), effective_leave,
        *type_minutes.values(), other_leave, *leave, *lateness, sum(item.late_minutes for item in items),
        *charges, review_count, *issues, 0,
    ]


def _employee_detail_row(
    day: ReviewedDay | None,
    work_date: date,
    issue_count: int,
    config: AppConfig,
    leave_types: list[str],
) -> list[object]:
    if day is None:
        day_type = _calendar_day_type(work_date, config)
        holiday = config.company_holiday_on(work_date)
        exempt = bool(holiday and holiday.period == "全天")
        return [
            work_date, _weekday_text(work_date), "", day_type, "", "", "", "", "", "", "否", "",
            0, 0, "", "", "", "", 0, 0, 0, 0, 0, "公司全天放假，无需考勤。" if exempt else "未找到该日期的每日统计记录。", "", "", 0, 0,
            *([0] * len(leave_types)), 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "",
            "" if exempt else "缺少每日统计记录", issue_count, "待处理" if issue_count else "无", "正常" if exempt else "缺少每日统计记录",
            "公司放假，免考勤" if exempt else "缺少每日统计记录", "",
        ]

    result = day.result
    anomaly_types = [kind for kind, _ in day.anomalies]
    if issue_count:
        anomaly_types.append("待人工确认")
    anomaly_status = "、".join(anomaly_types) or "正常"
    leave_types_text = "、".join(sorted(result.leave_minutes_by_type))
    known_minutes = sum(result.leave_minutes_by_type.get(kind, 0) for kind in leave_types)
    other_leave = max(result.leave_work_minutes - known_minutes, 0)
    cross_midnight = "是" if result.last_clock_out and result.last_clock_out.date() != result.work_date else "否"
    return [
        result.work_date, _weekday_text(result.work_date), result.shift, result.overtime_type,
        result.start_time_text, result.start_result, result.end_time_text, result.end_result,
        fmt_dt(result.first_clock_in), fmt_dt(result.last_clock_out),
        "是" if result.punch_pair_complete else "否", cross_midnight,
        result.raw_punch_count, result.valid_raw_punch_count, "是" if result.used_daily_fallback else "否",
        result.source_row, fmt_time(result.overtime_start), fmt_time(result.overtime_end),
        result.raw_overtime_minutes, result.lunch_break_minutes, result.dinner_break_minutes,
        result.overtime_minutes, result.overtime_hours, day.explanation, result.approval_text,
        leave_types_text, result.approved_leave_minutes, result.leave_work_minutes,
        *[result.leave_minutes_by_type.get(kind, 0) for kind in leave_types], other_leave,
        result.leave_non_deductible_minutes, result.leave_deductible_minutes, result.leave_overlap_minutes,
        result.late_raw_minutes, result.late_leave_exempt_minutes, result.late_minutes,
        result.late_occurrence_number, result.late_grace_minutes, result.late_chargeable_minutes,
        result.late_status, result.approval_overtime_minutes, result.approval_difference_minutes,
        day.approval_status, day.supplement[0] if day.supplement else "", issue_count,
        "待处理" if issue_count else "无", anomaly_status, day.status,
        "；".join(result.notes),
    ]


def _legacy_detail_row(day: ReviewedDay) -> list[object]:
    result = day.result
    return [
        result.employee_name, result.user_id, result.work_date, result.shift, result.overtime_type,
        fmt_dt(result.first_clock_in), fmt_dt(result.last_clock_out), fmt_time(result.standard_end),
        result.lunch_break_minutes, result.dinner_break_minutes, fmt_time(result.overtime_start),
        fmt_time(result.overtime_end), result.raw_overtime_minutes, result.overtime_minutes,
        result.overtime_hours, result.approval_text, result.approved_leave_minutes, result.leave_work_minutes,
        "、".join(sorted(result.leave_minutes_by_type)), result.leave_non_deductible_minutes,
        result.leave_deductible_minutes, result.leave_overlap_minutes, result.approval_overtime_minutes,
        result.approval_difference_minutes, day.approval_status, result.late_raw_minutes,
        result.late_leave_exempt_minutes, result.late_minutes, result.late_occurrence_number,
        result.late_grace_minutes, result.late_chargeable_minutes, result.late_status,
        day.status, "；".join(result.notes), day.explanation,
        result.company_holiday_period, result.company_holiday_note, result.company_holiday_overtime_minutes,
        result.workday_overtime_minutes, result.rest_day_overtime_minutes,
        result.late_company_holiday_exempt_minutes, result.required_work_minutes,
    ]


def _weekday_text(value: date) -> str:
    return ("一", "二", "三", "四", "五", "六", "日")[value.weekday()]


def _calendar_day_type(value: date, config: AppConfig) -> str:
    if value in config.rest_day.holiday_dates:
        return "节假日"
    holiday = config.company_holiday_on(value)
    if holiday:
        return f"公司放假（{holiday.period}）"
    return "缺少每日统计记录"


def _append_row(sheet, values):
    # 直接保留本行单元格供标色，避免 sheet[max_row] 再次扫描整张表。
    cells = tuple(Cell(sheet, value=value) for value in values)
    sheet.append(cells)
    return cells


def _style_header(sheet) -> None:
    header = sheet.cell(1, 1)
    header.fill = HEADER_FILL
    header.font = Font(color="FFFFFF", bold=True)
    header.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    header.border = Border(bottom=Side(style="medium", color="17365D"))
    for cell in sheet[1]:
        cell._style = copy(header._style)
    sheet.row_dimensions[1].height = 34


def _mark_row(row, fill: PatternFill, font: Font | None) -> None:
    styles = {}
    for cell in row:
        key = tuple(cell._style) if cell.has_style else None
        if key not in styles:
            cell.fill = fill
            if font is not None:
                cell.font = font
            styles[key] = copy(cell._style)
        else:
            cell._style = copy(styles[key])


def _mark_cells(row, indexes: set[int], fill: PatternFill, font: Font | None) -> None:
    for index in indexes:
        row[index].fill = fill
        if font is not None:
            row[index].font = font


def _finish_sheet(sheet) -> None:
    max_row, max_column = sheet.max_row, sheet.max_column
    sheet.auto_filter.ref = f"A1:{get_column_letter(max_column)}{max_row}"
    headers = next(sheet.iter_rows(min_row=1, max_row=1, max_col=max_column))
    number_formats = {
        cell.column: "@" if cell.value == "UserId" else "yyyy-mm-dd"
        for cell in headers if cell.value in {"UserId", "日期", "考勤日期"}
    }
    sheet.sheet_view.showGridLines = False
    if sheet.title == "总览":
        sheet.freeze_panes = "D2"
    elif sheet.title in {"待人工确认", "配置"}:
        sheet.freeze_panes = "A2"
    else:
        sheet.freeze_panes = "E2" if max_column > 25 else "A2"

    # 在复用最终样式前一并设置日期/文本格式，避免共享样式被后续修改。
    styles = {}
    for row in sheet.iter_rows(min_row=2, max_row=max_row, max_col=max_column):
        for cell in row:
            wrap_text = isinstance(cell.value, str) and (len(cell.value) > 24 or sheet.title == "待审核清单")
            number_format = number_formats.get(cell.column)
            key = (tuple(cell._style) if cell.has_style else None, wrap_text, number_format)
            if key not in styles:
                cell.border = GRID_BORDER
                if wrap_text:
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                if number_format:
                    cell.number_format = number_format
                styles[key] = cell._style
            else:
                cell._style = styles[key]

    for header_cell in headers:
        column_letter = get_column_letter(header_cell.column)
        header = str(header_cell.value)
        if header in {"待审核加班分钟", "待审核加班时间（分钟）"}:
            sheet.column_dimensions[column_letter].hidden = True
        if header in {"关联审批单", "加班计算说明", "计算说明", "备注", "问题", "对统计的影响", "建议处理", "审核原因"}:
            width = 34
        elif "状态" in header or header in {"统计期间", "异常状态", "请假类型", "漏卡", "人工确认状态"}:
            width = 20
        elif header in {"当日已计入加班分钟", "其中提醒加班分钟（已计入）", "审核类型"}:
            width = 21
        elif header == "UserId":
            width = 24
        elif "分钟" in header or "次数" in header or "天数" in header or "记录数" in header:
            width = 14
        else:
            column_cells = next(sheet.iter_cols(
                min_col=header_cell.column, max_col=header_cell.column, max_row=max_row,
            ))
            max_length = max((len(str(cell.value)) for cell in column_cells if cell.value is not None), default=8)
            width = min(max(max_length + 2, 10), 22)
        sheet.column_dimensions[column_letter].width = width

    if sheet.title == "待人工确认":
        for row in range(2, max_row + 1):
            sheet.row_dimensions[row].height = 48
