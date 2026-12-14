from __future__ import annotations

from collections import defaultdict
from collections.abc import Iterator
from contextlib import closing
from datetime import date
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.worksheet._reader import WorksheetReader
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.worksheet import Worksheet

from .approval import LEAVE_KEYWORDS
from .config import AppConfig
from .models import AttendanceData, DailyAttendance, InputIssue, PunchRecord, person_key
from .models import fallback_punches as fallback_punches
from .time_utils import combine_date_time, parse_date_text, parse_datetime, parse_shift_times


DAILY_FIELDS = (
    "姓名", "UserId", "日期", "班次", "上班1打卡时间", "上班1打卡结果",
    "下班1打卡时间", "下班1打卡结果", "关联的审批单",
)
PUNCH_PREFIXES = ("上班1", "下班1", "上班2", "下班2", "上班3", "下班3")
RAW_FIELDS = ("姓名", "UserId", "考勤日期", "打卡时间", "打卡结果")
PUNCH_RESULTS = frozenset((
    "正常", "迟到", "早退", "严重迟到", "旷工迟到", "缺卡", "未打卡", "补卡审批通过", *LEAVE_KEYWORDS,
))


class WorkbookInputError(ValueError):
    def __init__(self, path: Path, issues: list[InputIssue]):
        self.issues = issues
        lines = [f"输入校验失败：{path}（{len(issues)} 项），未生成统计结果。"]
        for issue in issues:
            lines.append(
                f"{issue.source_sheet} 第 {issue.source_row} 行 [{issue.field_name}] "
                f"原始值={issue.raw_value!r}：{issue.message}"
            )
        super().__init__("\n".join(lines))


class _InputRow:
    """同一行的校验和错误报告共用单元格原值及清理后的文本。"""

    def __init__(self, sheet: Worksheet, number: int, columns: dict[str, int], date_field: str):
        self.sheet = sheet.title
        self.number = number
        self.cells = {key: sheet.cell(number, column) for key, column in columns.items()}
        self.text = {key: "" if cell.value is None else str(cell.value).strip() for key, cell in self.cells.items()}
        self.name = self.text["姓名"]
        self.user_id = self.text["UserId"]
        self.work_date = parse_date_text(self.cells[date_field].value)

    def issue(
        self, field: str, message: str, impact: str, action: str, *,
        raw_value: str | None = None, issue_type: str = "解析问题", blocks_summary: bool = True,
    ) -> InputIssue:
        return InputIssue(
            self.sheet, self.number, self.name, self.user_id, self.work_date,
            field, self.text[field] if raw_value is None else raw_value,
            message, impact, action, issue_type, blocks_summary,
        )

    def punch_warning(self, prefix: str) -> InputIssue:
        stamp = self.text[prefix + "打卡时间"]
        field = prefix + "打卡结果"
        return self.issue(
            field, f"有打卡时间 {stamp}，结果却为{self.text[field]}。", "保留打卡时间，按实际有效卡配对。",
            "请在钉钉中核对打卡状态。", issue_type="打卡状态警告", blocks_summary=False,
        )


class DingTalkWorkbookReader:
    def __init__(self, config: AppConfig):
        self._config = config

    def read(self, path: Path) -> AttendanceData:
        # 不使用公式缓存，避免公式或未缓存的结果被当作空白输入。
        sheets = self._config.sheets
        try:
            with closing(load_workbook(path, data_only=False, read_only=True)) as workbook:
                for name in (sheets.daily_sheet, sheets.raw_sheet):
                    if name not in workbook.sheetnames:
                        raise ValueError(f"{path}：缺少工作表 {name!r}；实际工作表：{workbook.sheetnames}")
                daily_sheet = _read_data_sheet(workbook, sheets.daily_sheet)
                raw_sheet = _read_data_sheet(workbook, sheets.raw_sheet)
        except KeyError as error:
            raise ValueError(f"{path}：不是完整的 Excel 工作簿，请从钉钉重新导出原始考勤后重试。") from error

        issues: list[InputIssue] = []
        daily_rows = _sheet_rows(daily_sheet, issues, daily=True)
        raw_rows = _sheet_rows(raw_sheet, issues, daily=False)
        if issues:
            raise WorkbookInputError(path, issues)
        daily_records = self._read_daily_records(daily_rows, issues)
        raw_punches = self._read_raw_punches(raw_rows, issues)
        self._validate_relationships(daily_records, raw_punches, issues)
        blocking = [issue for issue in issues if issue.blocks_summary]
        if blocking:
            raise WorkbookInputError(path, blocking)
        if not daily_records:
            raise ValueError(f"{path}：每日统计没有考勤数据，不能生成空统计结果。")
        return AttendanceData(daily_records, raw_punches, issues)

    def _read_daily_records(self, rows: Iterator[_InputRow], issues: list[InputIssue]) -> list[DailyAttendance]:
        records = []
        for row in rows:
            if not row.name:
                issues.append(InputIssue(
                    row.sheet, row.number, "", "", None, "姓名", "",
                    "每日统计缺少姓名，无法归属该考勤记录。", "该行不参与统计。", "补全姓名后重新导出并运行。",
                ))
                continue
            if row.work_date is None:
                issues.append(row.issue(
                    "日期", "每日统计日期为空或无法解析。", "该行不参与统计。", "修正日期后重新导出并运行。",
                ))
                continue
            values = row.text
            day = DailyAttendance(
                employee_name=row.name, user_id=row.user_id, work_date=row.work_date,
                shift=values["班次"], approval_text=values["关联的审批单"], source_row=row.number,
                start_time_text=values["上班1打卡时间"], start_result=values["上班1打卡结果"],
                end_time_text=values["下班1打卡时间"], end_result=values["下班1打卡结果"],
                # 缺列时保留方向位置，只有下班2时不能识别成上班2。
                additional_punches=tuple(
                    (values.get(prefix + "打卡时间", ""), values.get(prefix + "打卡结果", ""))
                    for prefix in PUNCH_PREFIXES[2:]
                ),
            )
            self._validate_daily(row, day, issues)
            records.append(day)
        return records

    def _validate_daily(self, row: _InputRow, day: DailyAttendance, issues: list[InputIssue]) -> None:
        self._validate_fields(row, DAILY_FIELDS, issues)
        punches = day.punch_fields
        first = combine_date_time(day.work_date, day.start_time_text)
        last = combine_date_time(day.work_date, day.end_time_text)
        for field, stamp in (("上班1打卡时间", first), ("下班1打卡时间", last)):
            if row.text[field] and stamp is None:
                issues.append(row.issue(
                    field, "每日统计打卡时间无法解析。", "每日统计打卡兜底不可用；可能导致缺卡或加班不计入。",
                    "修正打卡时间后重新导出并运行。",
                ))
        for prefix, (value, _) in zip(PUNCH_PREFIXES[2:], day.additional_punches):
            time_field = prefix + "打卡时间"
            if time_field not in row.cells:
                continue
            result_field = prefix + "打卡结果"
            fields = (time_field, result_field) if result_field in row.cells else (time_field,)
            self._validate_fields(row, fields, issues)
            if value and combine_date_time(day.work_date, value) is None:
                issues.append(row.issue(
                    time_field, "额外打卡时间无法解析或不属于考勤当天/次日。",
                    "无法确认首末有效打卡。", "核对该打卡时间。",
                ))
        if first and last and last <= first:
            issues.append(row.issue(
                "上下班打卡时间", "上下班日期或先后顺序异常；次日打卡请明确写次日，不自动交换上下班。",
                "无法自动计算。", "核对日期及上下班方向。",
                raw_value=f"{day.start_time_text} → {day.end_time_text}",
            ))
        if not day.shift and (day.approval_text or any(stamp for stamp, _ in punches)):
            issues.append(row.issue(
                "班次", "有打卡或审批但缺少班次，不能默认按工作日计算。",
                "无法确认日期类型或工作时段。", "补齐当天排班。",
            ))
        approval_issues = day.approvals.issues
        if approval_issues:
            messages = dict.fromkeys(issue.message for issue in approval_issues)
            blocking = any(issue.blocks_summary for issue in approval_issues)
            issues.append(row.issue(
                "关联的审批单", "；".join(messages), "加班审批核对或请假抵扣无法自动执行。",
                "在钉钉审批中确认起止时间后重新导出并运行。",
                issue_type="解析问题" if blocking else "业务待确认", blocks_summary=blocking,
            ))
        for prefix, (stamp, status) in zip(PUNCH_PREFIXES, punches):
            if stamp and status in ("缺卡", "未打卡"):
                issues.append(row.punch_warning(prefix))

    def _read_raw_punches(
        self, rows: Iterator[_InputRow], issues: list[InputIssue],
    ) -> dict[tuple[str, date], list[PunchRecord]]:
        grouped: dict[tuple[str, date], list[PunchRecord]] = defaultdict(list)
        for row in rows:
            if not row.name:
                issues.append(row.issue(
                    "姓名", "原始记录缺少姓名，无法归属该打卡。", "该打卡不参与统计。", "补全姓名后重新导出并运行。",
                ))
                continue
            self._validate_fields(row, RAW_FIELDS, issues)
            stamp = parse_datetime(row.cells["打卡时间"].value)
            if stamp is None:
                issues.append(row.issue(
                    "打卡时间", "原始打卡时间为空或无法解析。", "该打卡不参与统计；可能导致缺卡或加班不计入。",
                    "修正打卡时间后重新导出并运行。",
                ))
            if row.work_date is None:
                issues.append(row.issue(
                    "考勤日期", "原始考勤日期为空或无法解析，无法确认跨午夜归属。",
                    "该打卡不参与统计。", "修正考勤日期后重新导出并运行。",
                ))
            if stamp is None or row.work_date is None:
                continue
            if (stamp.date() - row.work_date).days not in (0, 1):
                issues.append(row.issue(
                    "打卡时间", "打卡时间必须属于考勤当天或次日；不接受提前或跨多日的打卡归属。",
                    "无法自动计算。", "核对打卡时间和考勤日期。",
                ))
            result = row.text["打卡结果"]
            if result in ("缺卡", "未打卡"):
                issues.append(row.punch_warning(""))
            if result.startswith(self._config.overtime.invalid_punch_prefixes):
                issues.append(row.issue(
                    "打卡结果", "原始记录明确标记为打卡无效，当前不作为有效打卡。",
                    "该行不参与首末有效打卡；可能导致成对打卡不足。",
                    "确认该打卡是否应恢复有效；修正源数据后重新运行。",
                    issue_type="原始数据被规则排除", blocks_summary=False,
                ))
            # 跨午夜打卡按钉钉的考勤日期归属。
            key = (person_key(row.user_id, row.name), row.work_date)
            grouped[key].append(PunchRecord(row.name, row.user_id, stamp, result, row.number))

        for punches in grouped.values():
            punches.sort(key=lambda punch: punch.occurred_at)
        return dict(grouped)

    def _validate_fields(self, row: _InputRow, fields: tuple[str, ...], issues: list[InputIssue]) -> None:
        for field in fields:
            cell = row.cells[field]
            value = row.text[field]
            message = ""
            if cell.data_type in {"f", "e"}:
                message = "输入字段含公式或 Excel 错误值，必须提供明确的原始值。"
            elif field == "UserId" and cell.value is not None and not isinstance(cell.value, str):
                message = "UserId 必须以文本保存，避免长数字精度丢失。"
            elif field == "班次" and value and not any(word in value for word in self._config.workday.rest_shift_keywords):
                try:
                    parse_shift_times(value)
                except ValueError as error:
                    message = str(error)
            elif field.endswith("打卡结果") and value not in PUNCH_RESULTS:
                if (value or field == "打卡结果") and not value.startswith(self._config.overtime.invalid_punch_prefixes):
                    message = "未知或空的打卡结果，不能默认作为有效打卡。"
            if message:
                issues.append(row.issue(field, message, "无法自动计算。", "核对源单元格或确认新增格式。"))

    def _validate_relationships(
        self, days: list[DailyAttendance], grouped: dict[tuple[str, date], list[PunchRecord]], issues: list[InputIssue],
    ) -> None:
        daily_sheet = self._config.sheets.daily_sheet
        raw_sheet = self._config.sheets.raw_sheet
        first_rows: dict[tuple[str, date], int] = {}
        employee_names = {}
        for day in days:
            key = day.key
            employee_key = key[0]
            if not day.shift and grouped.get(key):
                issues.append(InputIssue(
                    daily_sheet, day.source_row, day.employee_name, day.user_id, day.work_date, "班次", "",
                    "原始记录有打卡但每日统计缺少班次。", "无法确认日期类型。", "在钉钉核对当天排班后重新导出。",
                ))
            if employee_key in employee_names and employee_names[employee_key] != day.employee_name:
                issues.append(InputIssue(
                    daily_sheet, day.source_row, day.employee_name, day.user_id, day.work_date,
                    "姓名/UserId", f"{day.employee_name}/{day.user_id}", "同一身份键对应不同姓名，不能合并考勤。",
                    "可能混合员工记录。", "核对姓名及 UserId。",
                ))
            employee_names[employee_key] = day.employee_name
            if key in first_rows:
                issues.append(InputIssue(
                    daily_sheet, day.source_row, day.employee_name, day.user_id, day.work_date,
                    "姓名/UserId/日期", str(key), f"同一员工同一天重复，首条在第 {first_rows[key]} 行。",
                    "会重复统计并消耗迟到宽限。", "确认并移除重复记录。",
                ))
            else:
                first_rows[key] = day.source_row
        for key, punches in grouped.items():
            for punch in punches:
                if key[0] in employee_names and punch.employee_name != employee_names[key[0]]:
                    issues.append(InputIssue(
                        raw_sheet, punch.source_row, punch.employee_name, punch.user_id, key[1],
                        "姓名/UserId", f"{punch.employee_name}/{punch.user_id}", "两表相同身份键的姓名不一致。",
                        "无法确认员工身份。", "核对两表姓名及 UserId。",
                    ))
                if key not in first_rows:
                    issues.append(InputIssue(
                        raw_sheet, punch.source_row, punch.employee_name, punch.user_id, key[1],
                        "姓名/UserId/考勤日期", str(key), "原始打卡找不到对应的每日统计，不能静默丢弃。",
                        "无法确认打卡归属。", "核对两表身份和日期，补齐每日统计。",
                    ))


def _read_data_sheet(workbook, name: str) -> Worksheet:
    # 沿用 openpyxl 的值/日期/公式解析，只绑定所需表的数据，省去输入表的版式处理。
    source = workbook[name]
    if isinstance(source, Worksheet):
        return source
    sheet = Worksheet(workbook)
    workbook._sheets[workbook._sheets.index(source)] = sheet
    sheet.title = name
    with source._get_source() as xml:
        reader = WorksheetReader(sheet, xml, source._shared_strings, False, False)
        reader.bind_cells()
    if reader.parser.merged_cells:
        ranges = [CellRange(item.ref) for item in reader.parser.merged_cells.mergeCell]
        for merged in ranges:
            sheet.cell(merged.min_row, merged.min_col)
            cells = merged.cells
            next(cells)  # 合并区域仅保留左上角的值，不重建边框和保护样式。
            for row, column in cells:
                sheet._cells[row, column] = MergedCell(sheet, row, column)
        sheet.merged_cells = MultiCellRange(ranges)
    return sheet


def _sheet_rows(sheet: Worksheet, issues: list[InputIssue], *, daily: bool) -> Iterator[_InputRow]:
    """先检查两张表的表头，再按需读取数据行。"""
    if daily:
        header_rows, required, date_field = (3, 4), DAILY_FIELDS, "日期"
    else:
        header_rows, required, date_field = (3,), RAW_FIELDS, "考勤日期"

    max_column = sheet.max_column
    matches = {field: [] for field in required}
    headers: dict[str, int] = {}
    for column in range(1, max_column + 1):
        labels = [str(_merged_value(sheet, row, column) or "").strip() for row in header_rows]
        labels = list(dict.fromkeys(label for label in labels if label))
        if not labels:
            continue
        for label in labels:
            if label in matches:
                matches[label].append(column)
        # 取最下层列名。独立列优先于分组下的同名子列。
        if len(labels) == 1:
            headers[labels[0]] = column
        else:
            headers.setdefault(labels[-1], column)

    columns = {}
    for field, positions in matches.items():
        if len(positions) != 1 or field not in headers:
            issues.append(InputIssue(
                sheet.title, header_rows[0], "", "", None, field, str(positions),
                "缺少必需表头或存在重复表头；不允许当作空列继续计算。",
                "无法解析工作表结构。", "使用钉钉每日统计/原始记录的完整导出格式。",
            ))
        else:
            columns[field] = headers[field]
    if daily:
        for prefix in PUNCH_PREFIXES[2:]:
            time_field, result_field = prefix + "打卡时间", prefix + "打卡结果"
            if time_field in headers:
                columns[time_field] = headers[time_field]
                if result_field in headers:
                    columns[result_field] = headers[result_field]
    return (
        _InputRow(sheet, number, columns, date_field)
        for number in range(header_rows[-1] + 1, sheet.max_row + 1)
        if _row_has_data(sheet, number, max_column)
    )


def _merged_value(sheet: Worksheet, row: int, column: int) -> Any:
    value = sheet.cell(row, column).value
    if value is not None:
        return value
    for cell_range in sheet.merged_cells.ranges:
        if cell_range.min_row <= row <= cell_range.max_row and cell_range.min_col <= column <= cell_range.max_col:
            return sheet.cell(cell_range.min_row, cell_range.min_col).value
    return None


def _row_has_data(sheet: Worksheet, row: int, max_column: int) -> bool:
    return any(
        value is not None and str(value).strip()
        for value in (sheet.cell(row, column).value for column in range(1, max_column + 1))
    )
