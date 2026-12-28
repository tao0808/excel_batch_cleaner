# -*- coding: utf-8 -*-
"""Excel 批量清洗的核心逻辑，不依赖界面。

窗口程序只负责选文件夹和展示结果，真正的读表、清洗、写文件都在这里完成。
"""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

try:
    from openpyxl.utils.exceptions import InvalidFileException
except ImportError:  # 极老版本 openpyxl 没有这个异常类
    InvalidFileException = OSError  # type: ignore[misc,assignment]

try:
    from xlrd.biffh import XLRDError
except ImportError:  # 未安装 xlrd 时，.xls 会在读取阶段给出明确提示
    XLRDError = ValueError  # type: ignore[misc,assignment]


EXCEL_SUFFIXES = {".xlsx", ".xls"}
# Excel 工作表名最长 31 个字符，且不能包含这些符号
INVALID_SHEET_CHARS = re.compile(r"[:\\/?*\[\]]")


@dataclass
class SheetStat:
    """单个工作表的清洗统计。"""

    sheet_name: str
    original_rows: int
    cleaned_rows: int
    missing_cells: int
    duplicate_rows: int
    empty_rows: int


@dataclass
class FileResult:
    """单个文件的处理结果。成功和失败都记录，方便写入汇总报告。"""

    file_name: str
    success: bool
    message: str = ""
    output_name: str = ""
    sheets: list[SheetStat] = field(default_factory=list)

    @property
    def original_rows(self) -> int:
        return sum(sheet.original_rows for sheet in self.sheets)

    @property
    def cleaned_rows(self) -> int:
        return sum(sheet.cleaned_rows for sheet in self.sheets)

    @property
    def missing_cells(self) -> int:
        return sum(sheet.missing_cells for sheet in self.sheets)

    @property
    def duplicate_rows(self) -> int:
        return sum(sheet.duplicate_rows for sheet in self.sheets)

    @property
    def empty_rows(self) -> int:
        return sum(sheet.empty_rows for sheet in self.sheets)


def list_excel_files(folder: Path) -> list[Path]:
    """列出文件夹中直接存放的 Excel 文件。

    不进入子文件夹，因此上次生成的 output 不会被再次清洗。
    以 ~$ 开头的是 Excel 打开文件时的临时锁文件，跳过。
    """

    files: list[Path] = []
    for path in folder.iterdir():
        if not path.is_file():
            continue
        if path.name.startswith("~$"):
            continue
        if path.suffix.lower() in EXCEL_SUFFIXES:
            files.append(path)
    return sorted(files, key=lambda item: item.name.lower())


def normalize_blanks(df: pd.DataFrame) -> pd.DataFrame:
    """把文本列里的空白字符串视为空值。

    只处理文本列，避免把数字 0 误判成空。
    """

    out = df.copy()

    def blank_to_na(value: object) -> object:
        if isinstance(value, str) and value.strip() == "":
            return pd.NA
        return value

    for column in out.columns:
        series = out[column]
        if pd.api.types.is_object_dtype(series) or pd.api.types.is_string_dtype(series):
            out[column] = series.map(blank_to_na)
    return out


def fill_missing(df: pd.DataFrame) -> pd.DataFrame:
    """按列类型填充空值：数字填 0，文本填“无”。

    日期列保持原样。把日期写成“无”会破坏日期类型，所以不在这里改。
    原本是整数、只是因为出现空值而被读成小数的列，填充后转回整数。
    """

    out = df.copy()
    for column in out.columns:
        series = out[column]
        if pd.api.types.is_bool_dtype(series):
            out[column] = series.fillna(False)
            continue
        if pd.api.types.is_numeric_dtype(series):
            filled = series.fillna(0)
            if pd.api.types.is_float_dtype(filled):
                original_numbers = series.dropna()
                is_whole = original_numbers.empty or bool(
                    ((original_numbers % 1) == 0).all()
                    and (original_numbers.abs() <= 2**53).all()
                )
                if is_whole:
                    filled = filled.round().astype("int64")
            out[column] = filled
            continue
        if pd.api.types.is_datetime64_any_dtype(series):
            continue
        if pd.api.types.is_object_dtype(series) or pd.api.types.is_string_dtype(series):
            out[column] = series.fillna("无")
    return out


def clean_dataframe(df: pd.DataFrame) -> tuple[pd.DataFrame, SheetStat]:
    """清洗一张表，并返回这张表的统计。

    顺序是：空白转空值 → 删除整行都空的记录 → 删除重复行 → 填充剩余空值。
    先去重再填充，这样两行只有空值位置不同时不会被当成同一行。
    """

    original_rows = int(len(df))
    normalized = normalize_blanks(df)

    # 没有列时无法判断空行，整表视为空
    if normalized.shape[1] == 0:
        stat = SheetStat(
            sheet_name="",
            original_rows=original_rows,
            cleaned_rows=0,
            missing_cells=0,
            duplicate_rows=0,
            empty_rows=original_rows,
        )
        return normalized.iloc[0:0].copy(), stat

    empty_mask = normalized.isna().all(axis=1)
    empty_rows = int(empty_mask.sum())
    kept = normalized.loc[~empty_mask].copy()

    # 缺失单元格只统计“去掉空行之后、填充之前”仍为空的格子，也就是实际会被填充的数量
    missing_cells = int(kept.isna().to_numpy().sum())
    duplicate_rows = int(kept.duplicated().sum())
    cleaned = fill_missing(kept.drop_duplicates())

    stat = SheetStat(
        sheet_name="",
        original_rows=original_rows,
        cleaned_rows=int(len(cleaned)),
        missing_cells=missing_cells,
        duplicate_rows=duplicate_rows,
        empty_rows=empty_rows,
    )
    return cleaned, stat


def read_workbook(path: Path) -> dict[str, pd.DataFrame]:
    """按扩展名选择引擎读取工作簿。

    .xlsx 用 openpyxl，.xls 用 xlrd。读失败时把原始异常抛出去，由调用方分类弹窗。
    """

    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        engine = "openpyxl"
    elif suffix == ".xls":
        engine = "xlrd"
    else:
        raise ValueError(f"不是支持的表格文件：{path.name}")

    try:
        workbook = pd.ExcelFile(path, engine=engine)
    except ImportError as exc:
        if suffix == ".xls":
            raise ImportError("读取 .xls 需要安装 xlrd，请先执行 pip install -r requirements.txt") from exc
        raise

    with workbook:
        if not workbook.sheet_names:
            raise ValueError("工作簿中没有工作表")
        return {name: workbook.parse(sheet_name=name) for name in workbook.sheet_names}


def safe_sheet_name(name: object, used: set[str]) -> str:
    """整理成 Excel 允许的工作表名，并避免重名。"""

    cleaned = INVALID_SHEET_CHARS.sub("_", str(name)).strip() or "Sheet"
    cleaned = cleaned[:31]
    candidate = cleaned
    number = 2
    while candidate.lower() in used:
        suffix = f"_{number}"
        candidate = f"{cleaned[: 31 - len(suffix)]}{suffix}"
        number += 1
    used.add(candidate.lower())
    return candidate


def output_filename(path: Path, used: set[str]) -> str:
    """决定输出文件名。旧版 .xls 一律另存为 .xlsx。

    同一个文件夹里如果同时有 a.xlsx 和 a.xls，后一个会加上后缀，避免互相覆盖。
    """

    candidate = f"{path.stem}.xlsx"
    if candidate.lower() in used:
        candidate = f"{path.stem}_{path.suffix.lower().lstrip('.')}.xlsx"
    stem = candidate[:-5]
    number = 2
    while candidate.lower() in used:
        candidate = f"{stem}_{number}.xlsx"
        number += 1
    used.add(candidate.lower())
    return candidate


def write_workbook(path: Path, sheets: list[tuple[str, pd.DataFrame]]) -> None:
    """把清洗后的各工作表写入一个新的 xlsx 文件。"""

    used_names: set[str] = set()
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet_name, frame in sheets:
            safe_name = safe_sheet_name(sheet_name, used_names)
            frame.to_excel(writer, sheet_name=safe_name, index=False)


def clean_file(path: Path, output_dir: Path, used_names: set[str]) -> FileResult:
    """清洗一个文件并保存。任何读取或写入错误都向上抛出。"""

    frames = read_workbook(path)
    cleaned_sheets: list[tuple[str, pd.DataFrame]] = []
    stats: list[SheetStat] = []

    for sheet_name, frame in frames.items():
        cleaned, stat = clean_dataframe(frame)
        stat.sheet_name = str(sheet_name)
        cleaned_sheets.append((stat.sheet_name, cleaned))
        stats.append(stat)

    output_name = output_filename(path, used_names)
    write_workbook(output_dir / output_name, cleaned_sheets)
    return FileResult(
        file_name=path.name,
        success=True,
        message="清洗完成",
        output_name=output_name,
        sheets=stats,
    )


def classify_error(exc: Exception, path: Path) -> tuple[str, str]:
    """把异常归成用户能看懂的三类：损坏、不是表格、权限不足。"""

    name = path.name
    if isinstance(exc, PermissionError) or (
        isinstance(exc, OSError) and getattr(exc, "errno", None) in {1, 13}
    ):
        return "权限错误", f"没有权限读取或保存文件：\n{name}\n\n{exc}"

    if isinstance(exc, (zipfile.BadZipFile, InvalidFileException)):
        return "文件损坏", f"文件已损坏，或内容不是有效的 Excel：\n{name}"

    if isinstance(exc, XLRDError):
        return "不是表格", f"这个文件不能当作 Excel 表格读取：\n{name}\n\n{exc}"

    text = str(exc).lower()
    invalid_marks = (
        "not a zip",
        "excel file format",
        "unsupported format",
        "can't find workbook",
        "expected bof",
        "workbook is encrypted",
        "不是支持的表格",
        "没有工作表",
    )
    if any(mark in text for mark in invalid_marks):
        return "不是表格", f"这个文件不是可读取的表格：\n{name}\n\n{exc}"

    return "处理失败", f"处理文件时出现问题：\n{name}\n\n{exc}"


def format_result(result: FileResult) -> str:
    """把一个文件的统计格式化成日志文本。"""

    if not result.success:
        return f"[失败] {result.file_name}\n  {result.message.splitlines()[0]}"

    lines = [f"[完成] {result.file_name}"]
    for sheet in result.sheets:
        lines.append(
            f"  工作表「{sheet.sheet_name}」"
            f"原始 {sheet.original_rows} 行，清洗后 {sheet.cleaned_rows} 行，"
            f"缺失单元格 {sheet.missing_cells}，重复行 {sheet.duplicate_rows}，"
            f"删除空行 {sheet.empty_rows}"
        )
    lines.append(f"  已保存：output/{result.output_name}")
    return "\n".join(lines)


def _summary_row(result: FileResult) -> dict[str, object]:
    if not result.success:
        return {
            "文件名": result.file_name,
            "状态": "失败",
            "原始行数": None,
            "清洗后行数": None,
            "缺失单元格数量": None,
            "重复行数": None,
            "删除空行数": None,
            "工作表数量": None,
            "输出文件": None,
            "说明": result.message,
        }
    return {
        "文件名": result.file_name,
        "状态": "成功",
        "原始行数": result.original_rows,
        "清洗后行数": result.cleaned_rows,
        "缺失单元格数量": result.missing_cells,
        "重复行数": result.duplicate_rows,
        "删除空行数": result.empty_rows,
        "工作表数量": len(result.sheets),
        "输出文件": result.output_name,
        "说明": result.message,
    }


def write_report(report_path: Path, results: list[FileResult]) -> None:
    """生成 report.xlsx，包含按文件汇总和按工作表明细。"""

    summary = pd.DataFrame([_summary_row(result) for result in results])
    success_results = [result for result in results if result.success]
    if success_results:
        total = {
            "文件名": "合计",
            "状态": "成功文件合计",
            "原始行数": sum(result.original_rows for result in success_results),
            "清洗后行数": sum(result.cleaned_rows for result in success_results),
            "缺失单元格数量": sum(result.missing_cells for result in success_results),
            "重复行数": sum(result.duplicate_rows for result in success_results),
            "删除空行数": sum(result.empty_rows for result in success_results),
            "工作表数量": sum(len(result.sheets) for result in success_results),
            "输出文件": None,
            "说明": "只合计处理成功的文件",
        }
        summary = pd.concat([summary, pd.DataFrame([total])], ignore_index=True)

    detail_rows: list[dict[str, object]] = []
    for result in success_results:
        for sheet in result.sheets:
            detail_rows.append(
                {
                    "文件名": result.file_name,
                    "工作表": sheet.sheet_name,
                    "原始行数": sheet.original_rows,
                    "清洗后行数": sheet.cleaned_rows,
                    "缺失单元格数量": sheet.missing_cells,
                    "重复行数": sheet.duplicate_rows,
                    "删除空行数": sheet.empty_rows,
                }
            )
    detail_columns = ["文件名", "工作表", "原始行数", "清洗后行数", "缺失单元格数量", "重复行数", "删除空行数"]
    detail = pd.DataFrame(detail_rows, columns=detail_columns)

    with pd.ExcelWriter(report_path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="汇总", index=False)
        detail.to_excel(writer, sheet_name="明细", index=False)

    _style_report(report_path)


def _style_report(report_path: Path) -> None:
    """给报告加粗表头、冻结首行，并按内容调整列宽。"""

    workbook = load_workbook(report_path)
    for sheet in workbook.worksheets:
        for cell in sheet[1]:
            cell.font = Font(bold=True)
        for column in sheet.columns:
            width = 12
            for cell in column:
                if cell.value is not None:
                    width = max(width, min(len(str(cell.value)) + 2, 48))
            letter = get_column_letter(column[0].column)
            sheet.column_dimensions[letter].width = width
        sheet.freeze_panes = "A2"
        if sheet.dimensions:
            sheet.auto_filter.ref = sheet.dimensions
    workbook.save(report_path)


def process_folder(folder: str | Path, on_log=None, on_error=None) -> list[FileResult]:
    """清洗文件夹中的全部 Excel，返回每个文件的结果。

    on_log(text) 用于输出进度；on_error(title, message) 用于通知界面弹窗。
    文件夹无法访问、output 无法创建、报告无法保存时，异常继续向外抛。
    单个文件失败不会中断其他文件。
    """

    folder_path = Path(folder)
    if not folder_path.is_dir():
        raise NotADirectoryError(f"找不到文件夹：{folder_path}")

    files = list_excel_files(folder_path)
    if not files:
        return []

    output_dir = folder_path / "output"
    output_dir.mkdir(exist_ok=True)

    results: list[FileResult] = []
    used_names: set[str] = set()
    for path in files:
        if on_log:
            on_log(f"正在处理：{path.name}")
        try:
            result = clean_file(path, output_dir, used_names)
        except Exception as exc:
            title, message = classify_error(exc, path)
            result = FileResult(file_name=path.name, success=False, message=message)
            if on_error:
                on_error(title, message)
        results.append(result)
        if on_log:
            on_log(format_result(result))

    report_path = output_dir / "report.xlsx"
    try:
        write_report(report_path, results)
    except PermissionError as exc:
        raise PermissionError(f"无法写入报告，请先关闭已打开的 report.xlsx。\n{exc}") from exc

    if on_log:
        success_count = sum(result.success for result in results)
        on_log(
            f"全部结束：成功 {success_count} 个，失败 {len(results) - success_count} 个。"
            f"报告已保存到 output/report.xlsx"
        )
    return results
