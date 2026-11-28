from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime, timedelta
from product_schema import validate_product_columns
from pathlib import Path
from typing import Any

from data_quality_protection import (
    COST_SOURCE_LOG_COLUMNS,
    COST_METADATA_FIELDS,
    COST_TABLE_MAX_ROWS,
    ORDER_SPEC_CODE_CANDIDATES,
    DataQualityError,
    cost_source_log,
    duplicate_identifier_warnings,
    find_product_cost_table,
    load_cost_table_records,
    marketing_price_warnings,
    optional_number,
    parse_number_strict,
    resolve_final_cost,
    unit_subsidy_amount,
)
from handoff_protection import (
    PRODUCT_ID_CANDIDATES,
    PROMOTION_ARCHIVE_TYPE_CANDIDATES,
    PROMOTION_DATE_CANDIDATES,
    PROMOTION_TMALL_BRAND,
    PROMOTION_TMALL_NEW,
    PROMOTION_TMALL_OLD,
    PROMOTION_TMALL_WANXIANG,
    SKU_ID_CANDIDATES,
    SPEC_CODE_CANDIDATES,
    ProductExportIndex,
    classify_promotion_headers,
    classify_promotion_row,
    find_header_row,
    has_promotion_amount_header,
    is_excluded_order_path,
    numbered_dict_rows,
    resolve_order_date,
)
from order_line_protection import classify_order_line
from portable_reports import read_workbook_sheets as read_portable_sheets
import tmall_v3
from product_cost_rules import TMALL_PLATFORM_COST_RATE, apply_product_cost_rules, product_output_row
from shipping_costs import load_database_shipping, capture_shipping_order, apply_shipping_cost
from parcel_shipping import prepare, tmall_child_shipment
from promotion_protection import (
    PromotionProtectionError,
    PromotionSnapshotRow,
    date_bounds_from_filename,
    deduplicate_exact_files,
    infer_path_dimensions,
    reconcile_promotion_costs,
    require_no_backup_promotion_inputs,
    require_single_day_value,
    select_latest_snapshots,
)

try:
    import win32com.client as win32
except Exception as exc:  # pragma: no cover - environment guard
    win32 = None
    WIN32_ERROR = exc
else:
    WIN32_ERROR = None


DEFAULT_USER_PROFILE = Path(os.environ.get("USERPROFILE", str(Path.home())))
DEFAULT_DESKTOP = DEFAULT_USER_PROFILE / "Desktop"
DEFAULT_DATABASE_ROOT = DEFAULT_DESKTOP / "运营数据库"
DEFAULT_TEMPLATE = DEFAULT_DESKTOP / "天猫店铺数据表（群内格式）.xls"
DEFAULT_MARKETING_DIR = DEFAULT_DATABASE_ROOT / "营销活动监控"
DEFAULT_MARKETING = DEFAULT_MARKETING_DIR / "营销活动.xls"
DEFAULT_COST_TABLE = DEFAULT_MARKETING_DIR / "成本表.xlsx"
DEFAULT_OUTPUT_DIR = DEFAULT_DATABASE_ROOT / "数据报表输出"
DEFAULT_OUTPUT = DEFAULT_OUTPUT_DIR / "天猫店铺数据报表.xlsx"
REFERENCE_TABLE_EXTENSIONS = {".xls", ".xlsx"}
PROMOTION_MECHANISM_COLUMN = "促销机制        (天猫参加活动填万人团\n淘宝参加活动填百亿补贴)"
TEMPLATE_SHEET = "每日销售数据"
BRAND_ENJOY_KEYWORDS = ("品牌新享", "品牌心享", "品牌心想")
ORDER_MAX_ROWS = 100_000
SMALL_RECEIPT_UPPER_BOUND = 1.0
COST_LOW_DEVIATION_THRESHOLD = 0.10
SMALL_RECEIPT_ACTIONS = ("confirm", "include", "exclude")
PROMOTION_SHOP_CANDIDATES = ("店铺名称", "店铺", "汇总_店铺名称", "店铺名")

SKILL_ROOT = Path(__file__).resolve().parents[1]
COLUMNS_CSV = SKILL_ROOT / "references" / "template_columns.csv"


@dataclass
class WorkbookData:
    path: Path
    sheet_name: str
    rows: list[list[Any]]
    total_rows: int = 0
    truncated: bool = False


class ReportError(RuntimeError):
    pass


def text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def order_output_rows(
    normal_rows: list[dict[str, Any]],
    empty_burn_rows: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Keep all empty-burn promotion rows at the absolute bottom."""
    sort_key = lambda row: (
        text(row.get("日期")),
        text(row.get("店铺名称")),
        text(row.get("商品ID")),
        text(row.get("SKU ID")),
        text(row.get("商品SKU")),
    )
    return sorted(normal_rows, key=sort_key) + sorted(empty_burn_rows, key=sort_key)


def number(value: Any) -> float:
    if value is None or value == "":
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    cleaned = str(value).replace(",", "").replace("￥", "").replace("元", "").strip()
    if cleaned in {"", "-", "--"}:
        return 0.0
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def parse_date(value: Any) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    raw = str(value).strip()
    if not raw:
        return ""
    raw = raw.replace("/", "-").replace(".", "-")
    match = re.search(r"(20\d{2})[-年](\d{1,2})[-月](\d{1,2})", raw)
    if match:
        return f"{int(match.group(1)):04d}-{int(match.group(2)):02d}-{int(match.group(3)):02d}"
    match = re.search(r"(20\d{2})(\d{2})(\d{2})", raw)
    if match:
        return f"{match.group(1)}-{match.group(2)}-{match.group(3)}"
    try:
        return datetime.fromisoformat(raw[:10]).strftime("%Y-%m-%d")
    except ValueError:
        return raw[:10]


def parse_requested_date(value: str) -> str:
    parsed = parse_date(value)
    if not re.fullmatch(r"20\d{2}-\d{2}-\d{2}", parsed):
        raise ReportError(f"日期格式不正确: {value}。请使用 YYYY-MM-DD，例如 2026-06-25。")
    return parsed


def requested_dates_from_args(args: argparse.Namespace) -> set[str]:
    dates: set[str] = set()
    for item in args.date or []:
        for part in re.split(r"[,，\s]+", item):
            if part.strip():
                dates.add(parse_requested_date(part.strip()))

    if args.start_date or args.end_date:
        if not args.start_date or not args.end_date:
            raise ReportError("--start-date 和 --end-date 必须同时填写。")
        start = datetime.strptime(parse_requested_date(args.start_date), "%Y-%m-%d")
        end = datetime.strptime(parse_requested_date(args.end_date), "%Y-%m-%d")
        if end < start:
            raise ReportError("--end-date 不能早于 --start-date。")
        current = start
        while current <= end:
            dates.add(current.strftime("%Y-%m-%d"))
            current += timedelta(days=1)

    if not dates:
        raise ReportError(
            "请先指定要统计的日期。示例: --date 2026-06-25；多天可重复写 --date，或使用 --start-date 2026-06-25 --end-date 2026-06-27。"
        )
    return dates


def normalize_header(value: Any) -> str:
    return re.sub(r"\s+", "", text(value)).lower()


def find_col(headers: list[str], candidates: list[str]) -> str | None:
    normalized = {normalize_header(header): header for header in headers}
    for candidate in candidates:
        key = normalize_header(candidate)
        if key in normalized:
            return normalized[key]
    for header in headers:
        h = normalize_header(header)
        if any(normalize_header(candidate) in h for candidate in candidates):
            return header
    return None


def is_tmall_order_headers(headers: list[str]) -> bool:
    normalized = {normalize_header(header) for header in headers}
    date_signals = {
        "订单支付时间",
        "支付时间",
        "订单付款时间",
        "付款时间",
        "订单成交时间",
        "订单创建时间",
    }
    tmall_signals = {
        "宝贝id",
        "交易状态",
        "子订单编号",
        "主订单编号",
    }
    tmall_sku_signals = {"skuid", "sku_id"}
    if tmall_v3.is_main_order(headers) or (
        '样式id' in normalized and normalized & {'商家实收金额(元)', '汇总_店铺名称', '团id'}
        and not normalized & {'宝贝id', '子订单编号', '主订单编号'}
    ):
        return False
    return bool(normalized & date_signals) and (
        bool(normalized & tmall_signals) or bool(normalized & tmall_sku_signals)
    )


def read_template_columns() -> list[str]:
    columns: list[str] = []
    with COLUMNS_CSV.open("r", encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        for row in reader:
            columns.append(row["column"].replace("\r\n", "\n").replace("\r", "\n"))
    try:
        validate_product_columns(columns)
    except ValueError as exc:
        raise ReportError(str(exc)) from exc
    return columns


def ensure_excel() -> Any:
    if win32 is None:
        raise ReportError(f"Cannot use Excel COM: {WIN32_ERROR}")
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    return excel


def read_workbook(
    path: Path, sheet_name: str | None = None, max_rows: int | None = None
) -> WorkbookData:
    excel = ensure_excel()
    try:
        wb = excel.Workbooks.Open(str(path), ReadOnly=True)
        try:
            ws = wb.Worksheets(sheet_name) if sheet_name else wb.Worksheets(1)
            used = ws.UsedRange
            first_row = used.Row
            first_col = used.Column
            total_rows = int(used.Rows.Count)
            row_count = min(total_rows, max_rows) if max_rows is not None else total_rows
            col_count = int(used.Columns.Count)
            end_row = first_row + row_count - 1
            end_col = first_col + col_count - 1
            values = ws.Range(ws.Cells(first_row, first_col), ws.Cells(end_row, end_col)).Value
            if values is None:
                rows: list[list[Any]] = []
            elif not isinstance(values, tuple):
                rows = [[values]]
            else:
                rows = [list(row if isinstance(row, tuple) else (row,)) for row in values]
            return WorkbookData(
                path=path,
                sheet_name=ws.Name,
                rows=rows,
                total_rows=total_rows,
                truncated=max_rows is not None and total_rows > max_rows,
            )
        finally:
            wb.Close(False)
    finally:
        excel.Quit()


def read_workbook_sheets(
    path: Path,
    max_rows: int | None = None,
    max_cols: int | None = None,
) -> list[WorkbookData]:
    excel = ensure_excel()
    try:
        wb = excel.Workbooks.Open(str(path), ReadOnly=True)
        try:
            result: list[WorkbookData] = []
            for ws in wb.Worksheets:
                used = ws.UsedRange
                first_row = used.Row
                first_col = used.Column
                total_rows = int(used.Rows.Count)
                row_count = (
                    min(total_rows, max_rows)
                    if max_rows is not None
                    else total_rows
                )
                col_count = (
                    min(int(used.Columns.Count), max_cols)
                    if max_cols is not None
                    else int(used.Columns.Count)
                )
                end_row = first_row + row_count - 1
                end_col = first_col + col_count - 1
                values = ws.Range(ws.Cells(first_row, first_col), ws.Cells(end_row, end_col)).Value
                if values is None:
                    raw_rows: list[list[Any]] = []
                elif not isinstance(values, tuple):
                    raw_rows = [[values]]
                else:
                    raw_rows = [list(row if isinstance(row, tuple) else (row,)) for row in values]
                result.append(
                    WorkbookData(
                        path=path,
                        sheet_name=ws.Name,
                        rows=raw_rows,
                        total_rows=total_rows,
                        truncated=max_rows is not None and total_rows > row_count,
                    )
                )
            return result
        finally:
            wb.Close(False)
    finally:
        excel.Quit()


def read_all_workbook_sheets(path: Path) -> list[WorkbookData]:
    return read_workbook_sheets(path, COST_TABLE_MAX_ROWS, 100)


def rows_to_dicts(rows: list[list[Any]]) -> list[dict[str, Any]]:
    if not rows:
        return []
    headers = [text(value) for value in rows[0]]
    result: list[dict[str, Any]] = []
    for raw in rows[1:]:
        if not any(text(v) for v in raw):
            continue
        item = {headers[i]: raw[i] if i < len(raw) else "" for i in range(len(headers)) if headers[i]}
        result.append(item)
    return result


def discover_files(root: Path, subdir: str) -> list[Path]:
    from jd_promotion import is_jd_archive

    defaults = {'订单数据': '2.订单数据库', '商品数据': '1.产品数据库', '推广数据': '4.推广数据库'}
    folders = {subdir, defaults.get(subdir, subdir)}
    return sorted({
        path
        for folder in folders
        for path in (root / folder).rglob('*')
        if path.is_file() and path.suffix.lower() in {'.xls', '.xlsx', '.csv'}
        and not path.name.startswith('~$')
        and '_合并前备份' not in str(path)
        and not (folder in {'订单数据', '2.订单数据库'} and is_excluded_order_path(path))
        and not any(part in {tmall_v3.ORDER, tmall_v3.PROMOTION} for part in path.parts)
        and (folder not in {'1.产品数据库', '4.推广数据库'}
             or any(part.endswith(('（天猫）', '(天猫)')) for part in path.parts[:-1]))
        and (folder != '2.订单数据库' or tmall_v3.archive_metadata(path).get('platform') in (None, '天猫'))
        and not is_jd_archive(path)
    })


def reference_workbooks(folder: Path) -> list[Path]:
    if not folder.exists():
        return []
    return sorted(
        [
            path
            for path in folder.iterdir()
            if path.is_file()
            and path.suffix.lower() in REFERENCE_TABLE_EXTENSIONS
            and not path.name.startswith("~$")
        ],
        key=lambda path: path.name.lower(),
    )


def resolve_marketing_path(argument: str | None, database_root: Path, allow_missing: bool = False) -> Path:
    if argument:
        return Path(argument)
    folder = database_root / "营销活动监控"
    candidates = reference_workbooks(folder)
    updated_candidates = [path for path in candidates if "营销活动_更新" in path.stem]
    if updated_candidates:
        return max(updated_candidates, key=lambda path: path.stat().st_mtime)
    for name in ("营销活动.xls", "营销活动.xlsx", "营销活动表.xlsx", "营销活动模板.xlsx"):
        preferred = folder / name
        if preferred in candidates:
            return preferred
    keyword_candidates = [path for path in candidates if "营销活动" in path.stem]
    if len(keyword_candidates) == 1:
        return keyword_candidates[0]
    if not keyword_candidates:
        if allow_missing:
            return folder / DEFAULT_MARKETING.name
        raise ReportError(f"营销活动表不存在: {folder}；请放入营销活动表，或使用 --marketing 指定文件。")
    names = "、".join(path.name for path in keyword_candidates)
    raise ReportError(f"检测到多个营销活动表候选: {names}；请使用 --marketing 指定本次使用的文件。")


def resolve_cost_table_path(argument: str | None, database_root: Path, marketing_path: Path, allow_missing: bool = False) -> Path:
    if argument:
        return Path(argument)
    try:
        product_cost = find_product_cost_table(database_root)
    except DataQualityError as exc:
        raise ReportError(str(exc)) from exc
    if product_cost is not None:
        return product_cost
    folder = database_root / "营销活动监控"
    candidates = [path for path in reference_workbooks(folder) if path != marketing_path]
    non_template = [path for path in candidates if "模板" not in path.stem and "营销活动" not in path.stem]
    named_costs = [path for path in non_template if "成本" in path.stem]
    if len(named_costs) == 1:
        return named_costs[0]
    if len(named_costs) > 1:
        names = "、".join(path.name for path in named_costs)
        raise ReportError(f"检测到多个成本表候选: {names}；请使用 --cost-table 指定本次使用的文件。")
    if len(non_template) == 1:
        return non_template[0]
    if len(non_template) > 1:
        names = "、".join(path.name for path in non_template)
        raise ReportError(f"无法自动判断成本表，候选文件为: {names}；请使用 --cost-table 指定文件。")
    template_candidates = [path for path in candidates if "成本" in path.stem and "模板" in path.stem]
    if len(template_candidates) == 1:
        return template_candidates[0]
    if not template_candidates:
        if allow_missing:
            return folder / DEFAULT_COST_TABLE.name
        raise ReportError(f"成本表不存在: {folder}；请放入实际成本表，或使用 --cost-table 指定文件。")
    names = "、".join(path.name for path in template_candidates)
    raise ReportError(f"检测到多个成本表模板: {names}；请使用 --cost-table 指定本次使用的文件。")


def marketing_promotion_mechanism(row: dict[str, Any]) -> Any:
    return row.get(PROMOTION_MECHANISM_COLUMN) or row.get("促销机制") or row.get("促销机制（官补）") or ""


def is_subsidy_activity(row: dict[str, Any]) -> bool:
    return unit_subsidy_amount(row) > 0.0


def load_template_products(template_path: Path) -> dict[tuple[str, str], dict[str, Any]]:
    data = read_workbook(template_path, TEMPLATE_SHEET)
    products: dict[tuple[str, str], dict[str, Any]] = {}
    for row in rows_to_dicts(data.rows):
        product_id = text(row.get("商品ID"))
        sku = text(row.get("商品SKU"))
        if not product_id and not sku:
            continue
        key = (product_id, sku)
        products[key] = {
            "品牌": row.get("品牌", ""),
            "所属运营": row.get("所属运营", ""),
            "平台": row.get("平台", ""),
            "店铺名称": row.get("店铺名称", ""),
            "大类": row.get("大类", ""),
            "商品ID": product_id,
            "商品SKU": sku,
            "产品成本": row.get("产品成本", ""),
            "活动价": row.get("活动价", ""),
            "报名价": row.get("报名价", ""),
            PROMOTION_MECHANISM_COLUMN: marketing_promotion_mechanism(row),
            "到手价": row.get("到手价", ""),
            "大类辅助列": row.get("大类辅助列", ""),
            "辅助": row.get("辅助", ""),
        }
    return products


def load_marketing_rows(marketing_path: Path) -> list[dict[str, Any]]:
    try:
        sheets = read_all_workbook_sheets(marketing_path)
    except Exception as exc:
        raise ReportError(f"营销活动表读取失败，已停止生成日报,{marketing_path},{exc}") from exc

    for data in sheets:
        rows = data.rows
        for header_row_index, header_row in enumerate(rows[:20]):
            headers = [text(value) for value in header_row]
            if not all(find_col(headers, [field]) for field in ("商品ID", "样式ID", "商品SKU")):
                continue
            if header_row_index:
                parent_headers = rows[header_row_index - 1]
                headers = [
                    header or (text(parent_headers[index]) if index < len(parent_headers) else "")
                    for index, header in enumerate(headers)
                ]
            marketing_rows = rows_to_dicts([headers, *rows[header_row_index + 1 :]])
            valid_rows = [
                row
                for row in marketing_rows
                if text(row.get("商品ID")) or text(row.get("样式ID")) or text(row.get("商品SKU"))
            ]
            if valid_rows:
                return valid_rows
            raise ReportError(f"营销活动表未读到有效商品记录，已停止生成日报,{marketing_path}")
    raise ReportError(
        f"营销活动表缺少商品ID、样式ID或商品SKU表头，已停止生成日报,{marketing_path}"
    )


def load_marketing_styles(marketing_rows: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    styles: dict[str, dict[str, Any]] = {}
    for row in marketing_rows:
        style_id = text(row.get("样式ID"))
        if not style_id:
            continue
        styles[style_id] = {
            "品牌": row.get("品牌", ""),
            "所属运营": row.get("所属运营", ""),
            "平台": row.get("平台", ""),
            "店铺名称": row.get("店铺名称", ""),
            "大类": row.get("大类", ""),
            "商品ID": text(row.get("商品ID")),
            "商品SKU": row.get("商品SKU", ""),
            "产品成本": row.get("产品成本", ""),
            "活动价": row.get("活动价", ""),
            "报名价": row.get("报名价", ""),
            PROMOTION_MECHANISM_COLUMN: marketing_promotion_mechanism(row),
        }
    return styles


def load_marketing_products(marketing_rows: list[dict[str, Any]]) -> dict[tuple[str, str], dict[str, Any]]:
    products: dict[tuple[str, str], dict[str, Any]] = {}
    for row in marketing_rows:
        product_id = text(row.get("商品ID"))
        sku = text(row.get("商品SKU"))
        if product_id or sku:
            products[(product_id, sku)] = {
                "品牌": row.get("品牌", ""),
                "所属运营": row.get("所属运营", ""),
                "平台": row.get("平台", ""),
                "店铺名称": row.get("店铺名称", ""),
                "大类": row.get("大类", ""),
                "商品ID": product_id,
                "商品SKU": sku,
                "产品成本": row.get("产品成本", ""),
                "活动价": row.get("活动价", ""),
                "报名价": row.get("报名价", ""),
                PROMOTION_MECHANISM_COLUMN: marketing_promotion_mechanism(row),
            }
    return products


def load_costs_by_merchant_code(cost_table_path: Path) -> tuple[dict[str, dict[str, Any]], list[str]]:
    try:
        return load_cost_table_records(
            cost_table_path,
            read_all_workbook_sheets(cost_table_path),
        )
    except DataQualityError as exc:
        raise ReportError(str(exc)) from exc
    except Exception as exc:
        raise ReportError(f"成本表读取失败，已停止生成日报,{cost_table_path},{exc}") from exc


def load_product_exports(
    root: Path,
) -> tuple[ProductExportIndex, list[str]]:
    products = ProductExportIndex()
    warnings: list[str] = []
    for path in discover_files(root, "商品数据"):
        is_v3_template = tmall_v3.PRODUCT in path.parts
        try:
            sheets = read_portable_sheets(path, max_rows=ORDER_MAX_ROWS, merge_duplicate_headers=False) if is_v3_template else read_workbook_sheets(path, max_rows=ORDER_MAX_ROWS)
        except Exception as exc:
            warnings.append(f"商品数据文件读取失败,{path},{exc}")
            continue
        if any(sheet.truncated for sheet in sheets):
            warnings.append(f"商品数据文件超过{ORDER_MAX_ROWS}行，仅读取前{ORDER_MAX_ROWS}行,{path}")
        for sheet in sheets:
            if is_v3_template:
                if sheet.sheet_name != '发布模板':
                    continue
                header_index = find_header_row(sheet.rows, lambda headers: {'商品id', 'skuid', '商家编码'} <= {normalize_header(h) for h in headers})
                if header_index is None:
                    raise ReportError(f'天猫商品发布模板缺少商品ID、SKU ID或商家编码: {path}')
                headers = [normalize_header(h) for h in sheet.rows[header_index]]
                item_col, sku_col = headers.index('商品id'), headers.index('skuid')
                spec_columns = [index for index, header in enumerate(headers) if header == '商家编码' and index > sku_col]
                if len(spec_columns) != 1:
                    raise ReportError(f'无法唯一识别天猫发布模板的SKU商家编码列: {path}')
                for row_number, values in enumerate(sheet.rows[header_index + 1:], header_index + 2):
                    if len(values) <= sku_col or not text(values[item_col]).strip("'").isdigit() or not text(values[sku_col]).strip("'").isdigit():
                        continue
                    code = text(values[spec_columns[0]]) if len(values) > spec_columns[0] else ''
                    products.add(text(values[item_col]).strip("'"), text(values[sku_col]).strip("'"),
                                 code, f'{path.name}/{sheet.sheet_name}/第{row_number}行')
                continue
            header_index = find_header_row(
                sheet.rows,
                lambda headers: bool(find_col(headers, list(PRODUCT_ID_CANDIDATES))),
            )
            if header_index is None:
                continue
            for row_number, row in numbered_dict_rows(sheet.rows, header_index):
                headers = list(row.keys())
                product_col = find_col(headers, list(PRODUCT_ID_CANDIDATES))
                sku_id_col = find_col(headers, list(SKU_ID_CANDIDATES))
                spec_code_col = find_col(headers, list(SPEC_CODE_CANDIDATES))
                product_id = text(row.get(product_col)) if product_col else ""
                if not product_id:
                    continue
                try:
                    products.add(
                        product_id,
                        text(row.get(sku_id_col)) if sku_id_col else "",
                        text(row.get(spec_code_col)) if spec_code_col else "",
                        f"{path.name}/{sheet.sheet_name}/第{row_number}行",
                    )
                except ValueError as exc:
                    raise ReportError(str(exc)) from exc
    return products, warnings


def is_valid_order(row: dict[str, Any]) -> bool:
    status = text(row.get("订单状态") or row.get("交易状态") or row.get("订单交易状态"))
    after_sale = text(row.get("售后状态") or row.get("退款状态") or row.get("售后/退款状态"))
    blocked_status = ["未成交", "关闭", "退款成功", "全额退款", "已退款"]
    blocked_after_sale = ["退款成功", "全额退款", "已退款"]
    return not any(word in status for word in blocked_status) and not any(
        word in after_sale for word in blocked_after_sale
    )


def is_small_actual_receipt(value: Any) -> bool:
    amount = number(value)
    return 0.0 < amount < SMALL_RECEIPT_UPPER_BOUND


def matching_marketing_row(
    style_id: str,
    product_id: str,
    sku: str,
    template_products: dict[tuple[str, str], dict[str, Any]],
    template_styles: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    style_record = template_styles.get(style_id, {}) if style_id else {}
    if style_record:
        return style_record
    exact_record = template_products.get((product_id, sku), {})
    if exact_record:
        return exact_record
    candidates = [
        value
        for (candidate_product_id, _sku), value in template_products.items()
        if candidate_product_id == product_id
    ]
    return candidates[0] if len(candidates) == 1 else {}


def marketing_cost_source(
    style_id: str,
    product_id: str,
    sku: str,
    template_products: dict[tuple[str, str], dict[str, Any]],
    template_styles: dict[str, dict[str, Any]],
) -> str:
    if style_id and style_id in template_styles:
        return f"样式ID={style_id}"
    if (product_id, sku) in template_products:
        return f"商品ID+商品SKU={product_id}+{sku}"
    if any(candidate_product_id == product_id for candidate_product_id, _sku in template_products):
        return f"商品ID兜底={product_id}"
    return "未匹配"


def resolve_order_unit_cost(
    style_id: str,
    product_id: str,
    sku: str,
    merchant_spec_code: str,
    template_products: dict[tuple[str, str], dict[str, Any]],
    template_styles: dict[str, dict[str, Any]],
    cost_by_merchant_code: dict[str, dict[str, Any]],
) -> float | None:
    resolution = resolve_final_cost(
        style_id=style_id,
        product_id=product_id,
        final_order_sku=merchant_spec_code or sku,
        cost_by_merchant_code=cost_by_merchant_code,
        template_products=template_products,
        template_styles=template_styles,
        marketing_source_prefix="营销活动表",
    )
    return resolution.cost


def effective_receipt_for_cost_review(
    merchant_receipt: Any,
    quantity: float,
    style_id: str,
    product_id: str,
    sku: str,
    template_products: dict[tuple[str, str], dict[str, Any]],
    template_styles: dict[str, dict[str, Any]],
) -> tuple[float, float]:
    actual_amount = number(merchant_receipt)
    marketing_row = matching_marketing_row(
        style_id, product_id, sku, template_products, template_styles
    )
    unit_subsidy = unit_subsidy_amount(marketing_row)
    if actual_amount != 0.0 or quantity <= 0.0:
        return actual_amount, unit_subsidy
    registration_price = text(marketing_row.get("报名价"))
    if unit_subsidy > 0.0 and registration_price:
        # Preserve the existing Tmall zero-receipt rule: registration price is
        # already the complete adjusted receipt, so do not add subsidy again.
        return quantity * number(registration_price), 0.0
    return actual_amount, 0.0


def below_cost_review_reason(
    actual_amount: float,
    quantity: float,
    unit_cost: float,
    unit_subsidy: float = 0.0,
) -> str:
    if quantity <= 0.0 or unit_cost <= 0.0:
        return ""
    actual_unit_receipt = actual_amount / quantity
    valid_unit_subsidy = max(unit_subsidy, 0.0)
    adjusted_unit_receipt = actual_unit_receipt + valid_unit_subsidy
    deviation = (unit_cost - adjusted_unit_receipt) / unit_cost
    if deviation <= COST_LOW_DEVIATION_THRESHOLD:
        return ""
    if valid_unit_subsidy:
        return (
            f"补贴后单件实收{adjusted_unit_receipt:.2f}"
            f"（实际实收{actual_unit_receipt:.2f}+每件补贴{valid_unit_subsidy:.2f}）"
            f"低于单位成本{unit_cost:.2f}超过10%（偏差{deviation:.2%}）"
        )
    return (
        f"单件实际实收{actual_unit_receipt:.2f}低于单位成本{unit_cost:.2f}超过10%"
        f"（偏差{deviation:.2%}）"
    )


def order_review_confirmation_error(details: list[str]) -> ReportError:
    preview = "\n".join(f"- {detail}" for detail in details[:20])
    remainder = "" if len(details) <= 20 else f"\n- 另有 {len(details) - 20} 条。"
    return ReportError(
        "发现需要人工确认的订单：单笔实收金额大于0且小于1元，"
        "或单件实际实收加有效补贴后仍低于单位成本超过10%；"
        "为避免误计入，尚未生成报表。请先询问用户是否计入这些订单；确认后以 "
        "--small-receipt-action include（计入）或 "
        "--small-receipt-action exclude（不计入）重新运行。\n"
        f"{preview}{remainder}"
    )


def load_order_aggregates(
    root: Path,
    target_dates: set[str],
    orders_dir: str,
    small_receipt_action: str = "confirm",
    template_products: dict[tuple[str, str], dict[str, Any]] | None = None,
    template_styles: dict[str, dict[str, Any]] | None = None,
    cost_by_merchant_code: dict[str, dict[str, Any]] | None = None,
    product_exports: ProductExportIndex | None = None,
    required_detail_dates: set[str] | None = None,
) -> tuple[dict[tuple[str, str, str, str], dict[str, Any]], list[str]]:
    if small_receipt_action not in SMALL_RECEIPT_ACTIONS:
        raise ReportError(f"Unsupported small receipt action: {small_receipt_action}")
    template_products = template_products or {}
    template_styles = template_styles or {}
    cost_by_merchant_code = cost_by_merchant_code or {}
    product_exports = product_exports or ProductExportIndex()
    aggregates: dict[tuple[str, str, str, str], dict[str, Any]] = {}
    warnings: list[str] = []
    review_details: list[str] = []
    covered_detail_dates: set[str] = set()
    small_receipt_count = 0
    below_cost_count = 0
    supplementary_price_lines = 0
    marked_non_sales_lines = 0
    missing_cost_rows: set[tuple[str, str, str, str, str]] = set()
    seen_order_lines: dict[tuple[str, str, str, str, str], Path] = {}
    order_paths, duplicate_file_warnings = deduplicate_exact_files(
        discover_files(root, orders_dir), "订单数据"
    )
    warnings.extend(duplicate_file_warnings)
    order_paths.sort(
        key=lambda path: (
            path.stat().st_mtime_ns if path.exists() else 0,
            str(path).casefold(),
        ),
        reverse=True,
    )
    for path in order_paths:
        try:
            sheets = read_workbook_sheets(path)
        except Exception as exc:
            raise ReportError(f"订单文件读取失败，已停止生成日报,{path},{exc}") from exc
        for sheet in sheets:
            header_index = find_header_row(sheet.rows, is_tmall_order_headers)
            if header_index is None:
                continue
            headers = [text(value) for value in sheet.rows[header_index]]
            merchant_code_col = find_col(headers, list(ORDER_SPEC_CODE_CANDIDATES))
            child_order_col = find_col(headers, ["子订单编号", "子订单号"])
            main_order_col = find_col(headers, ["主订单编号", "主订单号"])
            generic_order_col = find_col(headers, ["订单号", "订单编号", "订单ID"])
            merchant_receipt_col = find_col(
                headers, ["商家实收金额(元)", "商家实收金额", "订单实收金额"]
            )
            buyer_payable_col = find_col(
                headers, ["买家应付", "买家应付金额", "买家应付金额(元)", "买家应付款"]
            )
            amount_col = merchant_receipt_col or buyer_payable_col or find_col(
                headers,
                [
                    "商品实付金额",
                    "商品实际支付金额",
                    "买家实际支付金额",
                    "买家实付款",
                    "实付金额",
                    "用户实付金额(元)",
                    "商品总价(元)",
                ],
            )
            required = {
                "style_id": find_col(headers, list(SKU_ID_CANDIDATES)),
                "shop": find_col(headers, ["汇总_店铺名称", "店铺名称", "店铺", "店铺名"]),
                "product_id": find_col(headers, list(PRODUCT_ID_CANDIDATES)),
                "qty": find_col(headers, ["商品数量(件)", "商品数量", "购买数量", "数量"]),
                "amount": amount_col,
                "date": find_col(
                    headers,
                    [
                        "订单支付时间",
                        "支付时间",
                        "订单付款时间",
                        "付款时间",
                        "订单成交时间",
                        "订单创建时间",
                    ],
                ),
            }
            archived_shop = (tmall_v3.archive_shop(path) if any(
                part.endswith(('（天猫）', '(天猫)')) for part in path.parts[:-1]) else None)
            missing = [name for name, col in required.items() if not col and not (name == 'shop' and archived_shop)]
            if missing:
                raise ReportError(
                    f"订单文件缺字段，已停止生成日报,{path},{sheet.sheet_name},{'|'.join(missing)}"
                )
            if not merchant_receipt_col and buyer_payable_col:
                warnings.append(
                    f"天猫订单未提供商家实收，已用买家应付作为商家实收,{path},{sheet.sheet_name}"
                )
            for row_number, row in numbered_dict_rows(sheet.rows, header_index):
                order_id = (
                    text(row.get(child_order_col))
                    or text(row.get(main_order_col))
                    or text(row.get(generic_order_col))
                )
                date, raw_dates = resolve_order_date(row, "天猫", parse_date)
                if not date:
                    if not is_valid_order(row):
                        continue
                    raise ReportError(
                        "订单日期无法识别，已停止生成日报："
                        f"文件={path}，工作表={sheet.sheet_name}，行={row_number}，"
                        f"订单={order_id or '未提供'}，日期字段={raw_dates or '未找到'}"
                    )
                if date not in target_dates:
                    continue
                covered_detail_dates.add(date)
                if not is_valid_order(row):
                    continue
                sales_classification = classify_order_line(row)
                if sales_classification.sales_excluded:
                    if sales_classification.is_supplementary_price:
                        supplementary_price_lines += 1
                    else:
                        marked_non_sales_lines += 1
                    continue
                style_id = text(row.get(required["style_id"]))
                product_id = text(row.get(required["product_id"]))
                shop = text(row.get(required["shop"]))
                if archived_shop:
                    if shop and tmall_v3.shop_name(shop) != archived_shop:
                        raise ReportError(f'天猫子订单店铺与归档不符: {path}/{sheet.sheet_name}/{row_number}')
                    shop = archived_shop
                elif required_detail_dates:
                    shop = tmall_v3.shop_name(shop)
                merchant_spec_code = text(row.get(merchant_code_col)) if merchant_code_col else ""
                if not merchant_spec_code:
                    merchant_spec_code = text(
                        product_exports.resolve(product_id, style_id).get("商品SKU")
                    )
                if not merchant_spec_code and style_id in template_styles:
                    merchant_spec_code = text(template_styles[style_id].get("商品SKU"))
                if not style_id:
                    continue
                if order_id:
                    order_line_key = (
                        shop,
                        order_id,
                        style_id,
                        product_id,
                        merchant_spec_code,
                    )
                    selected_source = seen_order_lines.get(order_line_key)
                    if selected_source is not None:
                        warnings.append(
                            "订单跨文件或工作表重复，已保留最新读取记录；"
                            f"订单={order_id}，SKU ID={style_id}，保留={selected_source}，忽略={path}"
                        )
                        continue
                    seen_order_lines[order_line_key] = path
                numeric_context = (
                    f"文件={path}，工作表={sheet.sheet_name}，行={row_number}，"
                    f"订单={order_id or '未提供'}，日期={date}，"
                    f"SKU ID={style_id}，商品ID={product_id or '未提供'}"
                )
                try:
                    merchant_receipt = parse_number_strict(
                        row.get(required["amount"]),
                        field_name="订单实收金额",
                        context=numeric_context,
                    )
                    quantity = parse_number_strict(
                        row.get(required["qty"]),
                        field_name="订单数量",
                        context=numeric_context,
                    )
                except DataQualityError as exc:
                    raise ReportError(f"订单数字字段无效，已停止生成日报：{exc}") from exc
                if quantity < 0.0:
                    raise ReportError(
                        f"订单数量不能为负数，已停止生成日报：{numeric_context}，数量={quantity}"
                    )
                review_reasons: list[str] = []
                if is_small_actual_receipt(merchant_receipt):
                    small_receipt_count += 1
                    review_reasons.append(
                        f"单笔实收{number(merchant_receipt):.2f}大于0且小于1元"
                    )
                unit_cost = resolve_order_unit_cost(
                    style_id,
                    product_id,
                    merchant_spec_code,
                    merchant_spec_code,
                    template_products,
                    template_styles,
                    cost_by_merchant_code,
                )
                if quantity > 0.0 and unit_cost is None:
                    missing_cost_rows.add((date, shop, product_id, style_id, merchant_spec_code))
                elif unit_cost is not None:
                    effective_receipt, unit_subsidy = effective_receipt_for_cost_review(
                        merchant_receipt,
                        quantity,
                        style_id,
                        product_id,
                        merchant_spec_code,
                        template_products,
                        template_styles,
                    )
                    cost_reason = below_cost_review_reason(
                        effective_receipt, quantity, unit_cost, unit_subsidy
                    )
                    if cost_reason:
                        below_cost_count += 1
                        review_reasons.append(cost_reason)
                if review_reasons:
                    detail = (
                        f"文件={path.name}；工作表={sheet.sheet_name}；行={row_number}；日期={date}；"
                        f"订单={order_id or '未提供'}；店铺={shop or '未提供'}；"
                        f"商品ID={product_id or '未提供'}；SKU ID={style_id or '未提供'}；"
                        f"商品SKU={merchant_spec_code or '未提供'}；"
                        f"数量={text(row.get(required['qty'])) or '未提供'}；"
                        f"实收={number(merchant_receipt):.2f}；原因={'、'.join(review_reasons)}"
                    )
                    review_details.append(detail)
                    if small_receipt_action == "exclude":
                        continue
                key = (date, shop, product_id, style_id)
                current = aggregates.setdefault(
                    key,
                    {
                        "日期": date,
                        "样式ID": style_id,
                        "SKU ID": style_id,
                        "店铺名称": shop,
                        "商品ID": product_id,
                        "商品SKU": merchant_spec_code,
                        "商家编码-规格维度": merchant_spec_code,
                        "商家实收金额(元)": 0.0,
                        "实际成交数量（去退款去补单后）": 0.0,
                        "实际成交金额（去退款去补单后）": 0.0,
                        "实收金额为0数量": 0.0,
                    },
                )
                if merchant_spec_code and not current.get("商品SKU"):
                    current["商品SKU"] = merchant_spec_code
                    current["商家编码-规格维度"] = merchant_spec_code
                current["实际成交数量（去退款去补单后）"] += quantity
                current["商家实收金额(元)"] += number(merchant_receipt)
                current["实际成交金额（去退款去补单后）"] += number(merchant_receipt)
                shipment, confirmed = tmall_child_shipment(row, child_order_col, main_order_col)
                capture_shipping_order(current, shipment, quantity, merchant_spec_code,
                                       f"{path.name}/{sheet.sheet_name}/行{row_number}", confirmed_parcel=confirmed)
                if text(merchant_receipt) != "" and number(merchant_receipt) == 0:
                    current["实收金额为0数量"] += quantity
    missing_dates = (required_detail_dates or set()) - covered_detail_dates
    if missing_dates:
        raise ReportError(f"天猫商品、货品日报缺少以下日期的子订单明细: {', '.join(sorted(missing_dates))}。已生成的历史日报未覆盖。")
    if review_details:
        if small_receipt_action == "confirm":
            raise order_review_confirmation_error(review_details)
        decision = "计入" if small_receipt_action == "include" else "不计入"
        warnings.append(
            f"异常订单已按确认{decision},{len(review_details)}条,"
            f"小额实收{small_receipt_count}条,补贴后低于成本超过10%共{below_cost_count}条"
        )
    for date, shop, product_id, style_id, merchant_spec_code in sorted(missing_cost_rows):
        warnings.append(
            f"订单成本缺失，未执行低于成本10%检查,{date},{shop},{product_id},{style_id},{merchant_spec_code}"
        )
    if supplementary_price_lines:
        warnings.append(
            "已识别为补差价，不计销售；"
            f"已按订单明细从天猫经营统计中排除{supplementary_price_lines}条，"
            "混合订单中的正常商品仍照常计入。"
        )
    if marked_non_sales_lines:
        warnings.append(
            "订单已标记为不计销售；"
            f"已按订单明细从天猫经营统计中排除{marked_non_sales_lines}条。"
        )
    return aggregates, warnings


def promo_date_from_filename(path: Path) -> str:
    start_date, _end_date = date_bounds_from_filename(path)
    return start_date


def is_brand_enjoy(value: Any) -> bool:
    return any(keyword in text(value) for keyword in BRAND_ENJOY_KEYWORDS)


def promotion_files(root: Path, promotion_dir: str, is_brand_enjoy_channel: bool) -> list[Path]:
    files = discover_files(root, promotion_dir)
    if not is_brand_enjoy_channel:
        return files

    candidates = list(files)
    for folder_name in BRAND_ENJOY_KEYWORDS:
        if folder_name != promotion_dir:
            candidates.extend(discover_files(root, folder_name))
    candidates.extend(discover_files(root, "推广数据"))
    return sorted(set(candidates))


def load_promo_costs(
    root: Path,
    target_dates: set[str],
    promotion_dir: str,
    fee_name: str,
    is_brand_enjoy_channel: bool,
    product_candidates: list[str] | None = None,
    cost_candidates: list[str] | None = None,
    source_markers: list[str] | None = None,
) -> tuple[dict[tuple[str, str], float], list[str]]:
    warnings: list[str] = []
    snapshot_rows: list[PromotionSnapshotRow] = []
    expected_type = {
        "万相台费用": PROMOTION_TMALL_WANXIANG,
        "新客加速费用": PROMOTION_TMALL_NEW,
        "老客加速费用": PROMOTION_TMALL_OLD,
        "新客加速费用（旧版品牌新享）": PROMOTION_TMALL_BRAND,
    }[fee_name]
    try:
        promotion_candidates = require_no_backup_promotion_inputs(
            promotion_files(root, promotion_dir, is_brand_enjoy_channel),
            root,
            fee_name,
        )
    except PromotionProtectionError as exc:
        raise ReportError(str(exc)) from exc
    promotion_paths, duplicate_warnings = deduplicate_exact_files(
        promotion_candidates, fee_name
    )
    warnings.extend(duplicate_warnings)
    for path in promotion_paths:
        file_start_date, file_end_date = date_bounds_from_filename(path)
        try:
            sheets = read_workbook_sheets(path)
        except Exception as exc:
            raise ReportError(f"{fee_name}文件读取失败，已停止生成日报,{path},{exc}") from exc
        path_shop, _unused_legacy_dimension = infer_path_dimensions(root, promotion_dir, path)
        for sheet in sheets:
            header_index = find_header_row(
                sheet.rows,
                lambda headers: bool(classify_promotion_headers(headers))
                or has_promotion_amount_header(headers),
            )
            if header_index is None:
                continue
            headers = [text(value) for value in sheet.rows[header_index]]
            archive_type_col = find_col(headers, list(PROMOTION_ARCHIVE_TYPE_CANDIDATES))
            promotion_type = classify_promotion_headers(headers)
            if not archive_type_col and promotion_type and promotion_type != expected_type:
                continue
            if not archive_type_col and promotion_type is None:
                raise ReportError(
                    "推广文件含费用字段但无法识别平台或推广类型，已停止生成日报："
                    f"文件={path}，工作表={sheet.sheet_name}。"
                )
            product_col = find_col(
                headers, product_candidates or list(PRODUCT_ID_CANDIDATES)
            )
            cost_columns: list[str] = []
            for candidate in cost_candidates or [
                "总花费(元)",
                "成交花费(元)",
                "消耗",
                "花费",
                "总消耗",
                "预估老客加速费用",
                "预估新客加速费用",
                "预估抽佣金额",
            ]:
                column = find_col(headers, [candidate])
                if column and column not in cost_columns:
                    cost_columns.append(column)
            date_col = find_col(headers, list(PROMOTION_DATE_CANDIDATES))
            shop_col = find_col(headers, list(PROMOTION_SHOP_CANDIDATES))
            if not product_col or not cost_columns:
                raise ReportError(
                    f"{fee_name}文件缺字段，已停止生成日报,{path},{sheet.sheet_name},商品ID或花费"
                )
            if file_start_date and file_end_date and file_start_date != file_end_date and not date_col:
                raise ReportError(
                    f"{fee_name}区间推广文件没有逐行日期，无法生成准确日报，已停止：{path}。"
                    "请使用含日期列的逐日明细，或改为单日推广文件。"
                )
            if not date_col and not file_start_date:
                raise ReportError(
                    f"{fee_name}推广文件既没有日期列，文件名也没有单日日期，已停止：{path}。"
                )
            for row_number, row in numbered_dict_rows(sheet.rows, header_index):
                if archive_type_col:
                    promotion_type = classify_promotion_row(headers, row)
                    if promotion_type is None:
                        raise ReportError(
                            "推广归档行缺少或包含无效归档推广类型，已停止生成日报："
                            f"文件={path}，工作表={sheet.sheet_name}，行={row_number}。"
                        )
                    if promotion_type != expected_type:
                        continue
                    cost_col = next(
                        (column for column in cost_columns if text(row.get(column))),
                        cost_columns[0],
                    )
                else:
                    cost_col = cost_columns[0]
                try:
                    amount = parse_number_strict(
                        row.get(cost_col),
                        field_name=f"{fee_name}花费",
                        context=(
                            f"文件={path}，工作表={sheet.sheet_name}，行={row_number}，"
                            f"商品ID={text(row.get(product_col)) or '未提供'}"
                        ),
                        blank_as_zero=True,
                    )
                except DataQualityError as exc:
                    raise ReportError(f"推广数字字段无效，已停止生成日报：{exc}") from exc
                if abs(amount) <= 1e-12:
                    continue
                product_id = text(row.get(product_col))
                if not product_id or not product_id.isdigit():
                    raise ReportError(
                        f"{fee_name}推广行有非零花费但商品ID无效，已停止："
                        f"文件={path}，工作表={sheet.sheet_name}，行={row_number}，"
                        f"商品ID={product_id or '空'}，花费={amount:.2f}。"
                    )
                if date_col:
                    try:
                        require_single_day_value(row.get(date_col), path, date_col)
                    except PromotionProtectionError as exc:
                        raise ReportError(str(exc)) from exc
                    date = parse_date(row.get(date_col))
                else:
                    date = file_start_date
                if not re.fullmatch(r"20\d{2}-\d{2}-\d{2}", date):
                    raise ReportError(
                        f"{fee_name}推广行有非零花费但日期无效，已停止："
                        f"文件={path}，工作表={sheet.sheet_name}，行={row_number}，"
                        f"日期={date or '空'}，商品ID={product_id}。"
                    )
                if date not in target_dates:
                    continue
                snapshot_rows.append(
                    PromotionSnapshotRow(
                        platform="天猫",
                        shop=text(row.get(shop_col)) if shop_col else path_shop,
                        promotion_type=fee_name,
                        date=date,
                        product_id=product_id,
                        amount=amount,
                        source_path=path,
                    )
                )
    try:
        costs, snapshot_warnings = select_latest_snapshots(snapshot_rows)
    except PromotionProtectionError as exc:
        raise ReportError(str(exc)) from exc
    warnings.extend(snapshot_warnings)
    return costs, warnings


def merge_promo_cost_maps(*cost_maps: dict[tuple[str, str], float]) -> dict[tuple[str, str], float]:
    """Merge compatible promotion sources without losing their date/product keys."""
    merged: dict[tuple[str, str], float] = defaultdict(float)
    for costs in cost_maps:
        for key, amount in costs.items():
            merged[key] += amount
    return merged


def enrich_row(
    row: dict[str, Any],
    template_products: dict[tuple[str, str], dict[str, Any]],
    template_styles: dict[str, dict[str, Any]],
    product_exports: ProductExportIndex,
) -> dict[str, Any]:
    product_id = text(row.get("商品ID"))
    order_sku = text(row.get("商品SKU"))
    style_id = text(row.get("样式ID") or row.get("SKU ID"))
    export = product_exports.resolve(product_id, style_id)
    if not style_id:
        style_id = text(export.get("SKU ID"))
    if not style_id:
        marketing_style_ids = {
            candidate_style_id
            for candidate_style_id, value in template_styles.items()
            if text(value.get("商品ID")) == product_id
        }
        if len(marketing_style_ids) == 1:
            style_id = next(iter(marketing_style_ids))
    style_base = template_styles.get(style_id)
    export_sku = text(export.get("商品SKU"))
    product_base = template_products.get((product_id, order_sku or export_sku)) or next(
        (value for (pid, _sku), value in template_products.items() if pid == product_id),
        {},
    )
    if style_base:
        base = style_base
    else:
        base = product_base
    style_sku = text(style_base.get("商品SKU")) if style_base else ""
    marketing_skus = {
        text(value.get("商品SKU"))
        for (candidate_product_id, _sku), value in template_products.items()
        if candidate_product_id == product_id and text(value.get("商品SKU"))
    }
    unique_marketing_sku = next(iter(marketing_skus)) if len(marketing_skus) == 1 else ""
    result = dict(base)
    result.update({k: v for k, v in export.items() if v and not result.get(k)})
    result.update(row)
    result["样式ID"] = style_id
    result["SKU ID"] = style_id
    final_sku = order_sku or export_sku or style_sku or unique_marketing_sku
    result["商品SKU"] = final_sku
    result["商家编码-规格维度"] = final_sku
    if not result.get("平台"):
        result["平台"] = "天猫"
    return result


def adjusted_actual_receipt(row: dict[str, Any]) -> tuple[float, float]:
    actual_amount = number(row.get("实际成交金额（去退款去补单后）"))
    zero_receipt_quantity = number(row.get("实收金额为0数量"))
    registration_price = text(row.get("报名价"))
    if is_subsidy_activity(row) and registration_price and zero_receipt_quantity:
        subsidy_receipt = zero_receipt_quantity * number(registration_price)
        return actual_amount + subsidy_receipt, subsidy_receipt
    return actual_amount, 0.0


def build_empty_burn_promotion_row(
    date: str,
    product_id: str,
    component_fees: dict[str, float],
    template_products: dict[tuple[str, str], dict[str, Any]],
    template_styles: dict[str, dict[str, Any]],
    product_exports: ProductExportIndex,
) -> dict[str, Any]:
    """Build a product-level row for promotion spend with no effective sales."""
    row = enrich_row(
        {
            "日期": date,
            "商品ID": product_id,
            "实际成交数量（去退款去补单后）": 0.0,
            "实际成交金额（去退款去补单后）": 0.0,
        },
        template_products,
        template_styles,
        product_exports,
    )
    # Promotion exports are product-level.  Do not falsely attribute spend to
    # one SKU when the marketing table contains multiple SKUs for the product.
    marketing_skus = {
        text(value.get("商品SKU"))
        for (candidate_product_id, _sku), value in template_products.items()
        if candidate_product_id == product_id and text(value.get("商品SKU"))
    }
    product_style_ids = {
        style_id
        for style_id, value in template_styles.items()
        if text(value.get("商品ID")) == product_id
    }
    if len(marketing_skus) > 1 or len(product_style_ids) > 1 or product_exports.sku_count(product_id) > 1:
        row["样式ID"] = ""
        row["SKU ID"] = ""
        row["商品SKU"] = ""
        row["商家编码-规格维度"] = ""
    if not is_subsidy_activity(row):
        row["活动价"] = ""
        row["报名价"] = ""
        row[PROMOTION_MECHANISM_COLUMN] = ""
    promotion_fee = sum(component_fees.values())
    fee_remark = (
        f"万相台费用：{component_fees.get('万相台费用', 0.0):.2f}；"
        f"新客加速费用：{component_fees.get('新客加速费用', 0.0):.2f}；"
        f"老客加速费用：{component_fees.get('老客加速费用', 0.0):.2f}"
    )
    row.update(
        {
            "到手价": "",
            "每单补贴金额": "",
            "总补贴金额": "",
            "净销售额（实际成交+总补贴金额）": 0.0,
            "毛利": 0.0,
            "毛利率": "",
            "推广费用": promotion_fee,
            "净利润": -promotion_fee,
            "定价是否合理": "建议缩减推广",
            "备注": f"空烧推广费：无有效销售；{fee_remark}",
        }
    )
    apply_product_cost_rules(row, platform_fee_rate=TMALL_PLATFORM_COST_RATE)
    return row


def build_report(
    database_root: Path,
    marketing_path: Path,
    target_dates: set[str],
    cost_table_path: Path = DEFAULT_COST_TABLE,
    orders_dir: str = "订单数据",
    promotion_dir: str = "推广数据",
    brand_enjoy_dir: str = "品牌新享数据",
    small_receipt_action: str = "confirm",
    required_detail_dates: set[str] | None = None,
) -> tuple[list[str], list[dict[str, Any]], list[str], list[dict[str, str]]]:
    columns = read_template_columns()
    marketing_rows = load_marketing_rows(marketing_path) if marketing_path.exists() else []
    marketing_warnings = duplicate_identifier_warnings(
        marketing_rows, "样式ID", "营销活动表样式ID"
    ) + marketing_price_warnings(marketing_rows)
    template_products = load_marketing_products(marketing_rows)
    template_styles = load_marketing_styles(marketing_rows)
    known_marketing_product_ids = {
        text(row.get("商品ID")) for row in template_styles.values() if text(row.get("商品ID"))
    }
    if not marketing_path.exists():
        marketing_warnings.append(f'缺少营销活动表，未估算活动补贴,{marketing_path}')
    cost_by_merchant_code, cost_warnings = (load_costs_by_merchant_code(cost_table_path) if cost_table_path.exists()
                                          else ({}, [f'缺少成本表，无法核实的成本与利润留空,{cost_table_path}']))
    try:
        shipping_table, shipping_warnings = load_database_shipping(database_root)
    except DataQualityError as exc:
        raise ReportError(str(exc)) from exc
    product_exports, product_warnings = load_product_exports(database_root)
    order_rows, order_warnings = load_order_aggregates(
        database_root,
        target_dates,
        orders_dir,
        small_receipt_action,
        template_products,
        template_styles,
        cost_by_merchant_code,
        product_exports,
        required_detail_dates,
    )
    prepare(order_rows.values(), shipping_table)
    wanxiang_costs, wanxiang_warnings = load_promo_costs(
        database_root,
        target_dates,
        promotion_dir,
        "万相台费用",
        False,
        ["主体ID"],
        ["花费", "总花费(元)", "成交花费(元)", "消耗", "总消耗"],
        ["主体ID"],
    )
    scene_snapshots = tmall_v3.promotion(database_root, target_dates)
    scene_shops = {}
    for (date, shop), snapshot in scene_snapshots.items():
        for product_id, cost in snapshot['products'].items():
            key = (date, product_id)
            if scene_shops.setdefault(key, shop) != shop:
                raise ReportError(f'万相台商品同日归属多个店铺: {date}/{product_id}')
            # A daily scene snapshot replaces the legacy export for the same product and date.
            wanxiang_costs[key] = cost
    new_acceleration_costs, new_acceleration_warnings = load_promo_costs(
        database_root,
        target_dates,
        promotion_dir,
        "新客加速费用",
        False,
        ["商品ID", "商品id", "宝贝ID", "商品编号"],
        ["预估新客加速费用", "预估抽佣金额", "品牌新享费用"],
        ["预估新客加速费用"],
    )
    old_acceleration_costs, old_acceleration_warnings = load_promo_costs(
        database_root,
        target_dates,
        promotion_dir,
        "老客加速费用",
        False,
        ["商品ID", "商品id", "宝贝ID", "商品编号"],
        ["预估老客加速费用"],
        ["预估老客加速费用"],
    )
    legacy_brand_enjoy_costs, legacy_brand_enjoy_warnings = load_promo_costs(
        database_root,
        target_dates,
        brand_enjoy_dir,
        "新客加速费用（旧版品牌新享）",
        True,
        ["商品ID", "商品id", "宝贝ID", "商品编号"],
        ["预估抽佣金额", "品牌新享费用", "花费", "总花费(元)", "成交花费(元)", "消耗", "总消耗"],
    )
    # A legacy 品牌新享 export is retained as the new-customer component so
    # historical data remains included while the remark has exactly three items.
    new_acceleration_costs = merge_promo_cost_maps(
        new_acceleration_costs, legacy_brand_enjoy_costs
    )
    promotion_components: dict[str, dict[tuple[str, str], float]] = {
        "万相台费用": wanxiang_costs,
        "新客加速费用": new_acceleration_costs,
        "老客加速费用": old_acceleration_costs,
    }
    # Keep promotion costs keyed by (date, product ID).  Do not collapse the
    # three promotion sources into one grand total before matching them to the
    # order rows, which remain aggregated by style ID.
    product_sales: dict[tuple[str, str], float] = defaultdict(float)
    for aggregate in order_rows.values():
        sales_row = enrich_row(aggregate, template_products, template_styles, product_exports)
        date = text(sales_row.get("日期"))
        product_id = text(sales_row.get("商品ID"))
        adjusted_amount, _ = adjusted_actual_receipt(sales_row)
        scene_shop = scene_shops.get((date, product_id))
        if scene_shop and tmall_v3.shop_name(sales_row.get('店铺名称')) != scene_shop:
            raise ReportError(f'万相台归档店铺与子订单店铺不符: {date}/{product_id}')
        product_sales[(date, product_id)] += adjusted_amount

    promotion_keys = {
        key for component_costs in promotion_components.values() for key in component_costs
    }
    empty_burn_keys = sorted(
        key
        for key in promotion_keys
        if sum(component_costs.get(key, 0.0) for component_costs in promotion_components.values()) > 0.0
        and product_sales.get(key, 0.0) <= 0.0
    )

    output_rows: list[dict[str, Any]] = []
    unmatched_styles: dict[str, str] = {}
    unmatched_cost_merchant_codes: set[str] = set()
    negative_gross_missing_price_product_ids: set[str] = set()
    cost_data_warnings: list[str] = []
    cost_specification_conflicts: set[str] = set()
    cost_source_logs: list[dict[str, str]] = []
    for aggregate in order_rows.values():
        date = aggregate['日期']
        style_id = text(aggregate.get("样式ID"))
        if style_id and style_id not in template_styles:
            unmatched_styles[style_id] = text(aggregate.get("商品ID"))
        row = enrich_row(aggregate, template_products, template_styles, product_exports)
        qty = number(row.get("实际成交数量（去退款去补单后）"))
        amount, billion_subsidy_receipt = adjusted_actual_receipt(row)
        if billion_subsidy_receipt:
            row["实际成交金额（去退款去补单后）"] = amount
        has_subsidy = is_subsidy_activity(row)
        if not has_subsidy:
            row["活动价"] = ""
            row["报名价"] = ""
            row[PROMOTION_MECHANISM_COLUMN] = ""
        has_activity_price = has_subsidy and text(row.get("活动价")) != ""
        has_register_price = has_subsidy and text(row.get("报名价")) != ""
        per_order_subsidy = (
            number(row.get("报名价")) - number(row.get("活动价")) if has_activity_price and has_register_price else ""
        )
        row["每单补贴金额"] = per_order_subsidy
        subsidy_quantity = qty
        if billion_subsidy_receipt:
            subsidy_quantity = max(qty - number(row.get("实收金额为0数量")), 0.0)
        row["总补贴金额"] = subsidy_quantity * per_order_subsidy if per_order_subsidy != "" else ""
        subsidy = number(row.get("总补贴金额"))
        merchant_spec_code = text(row.get("商品SKU"))
        marketing_cost = row.get("产品成本", "")
        style_id = text(row.get("样式ID"))
        product_id = text(row.get("商品ID"))
        cost_resolution = resolve_final_cost(
            style_id=style_id,
            product_id=product_id,
            final_order_sku=merchant_spec_code,
            cost_by_merchant_code=cost_by_merchant_code,
            template_products=template_products,
            template_styles=template_styles,
            marketing_source_prefix=f"营销活动表:{marketing_path.name}",
        )
        cost_record = cost_resolution.cost_record
        if cost_resolution.cost is not None:
            row["产品成本"] = cost_resolution.cost
            selected_cost_source = cost_resolution.source
            if cost_resolution.specification_conflict_warning:
                cost_specification_conflicts.add(cost_resolution.specification_conflict_warning)
        else:
            row["产品成本"] = ""
            selected_cost_source = "未匹配"
            if text(marketing_cost) != "":
                cost_data_warnings.append(
                    "营销活动表产品成本无效，已留空；"
                    f"日期={date}，样式ID={style_id}，商品ID={text(row.get('商品ID')) or '未提供'}，"
                    f"值={text(marketing_cost)}"
                )
            if merchant_spec_code:
                unmatched_cost_merchant_codes.add(merchant_spec_code)
        for field in COST_METADATA_FIELDS:
            row[field] = cost_record.get(field, "")
        has_cost = text(row.get("产品成本")) != ""
        cost = number(row.get("产品成本"))
        cost_source_logs.append(
            cost_source_log(
                platform="天猫",
                row_type="正常销售",
                date=date,
                shop=text(row.get("店铺名称")),
                product_id=product_id,
                style_id=style_id,
                order_spec_code=merchant_spec_code,
                cost=row.get("产品成本"),
                source=selected_cost_source,
            )
        )
        product_amount = product_sales.get((date, product_id), 0.0)
        row["到手价"] = amount / qty if qty else ""
        # Preserve the existing allocation rule: for the same product and
        # date, split every component's product fee across style-ID order rows
        # by actual receipt amount. Components are never merged before this step.
        allocated_component_fees: dict[str, float] = {}
        for fee_name, component_costs in promotion_components.items():
            promo_total = component_costs.get((date, product_id), 0.0)
            allocated_fee = promo_total * amount / product_amount if promo_total and product_amount else 0.0
            allocated_component_fees[fee_name] = allocated_fee
        wanxiang_fee = allocated_component_fees["万相台费用"]
        new_acceleration_fee = allocated_component_fees["新客加速费用"]
        old_acceleration_fee = allocated_component_fees["老客加速费用"]
        combined_promo_fee = sum(allocated_component_fees.values())
        row["推广费用"] = combined_promo_fee if combined_promo_fee else ""
        existing_remark = text(row.get("备注"))
        receipt_remark = (
            f"百亿补贴实收为0，按报名价补算：{billion_subsidy_receipt:.2f}"
            if billion_subsidy_receipt
            else ""
        )
        fee_remark = (
            f"万相台费用：{wanxiang_fee:.2f}；"
            f"新客加速费用：{new_acceleration_fee:.2f}；"
            f"老客加速费用：{old_acceleration_fee:.2f}"
        )
        row["备注"] = "；".join(part for part in (existing_remark, receipt_remark, fee_remark) if part)
        net_sales = amount + subsidy if amount or subsidy else 0.0
        row["净销售额（实际成交+总补贴金额）"] = net_sales if net_sales else ""
        apply_shipping_cost(row, aggregate, shipping_table, shipping_warnings, cost_source_logs[-1])
        apply_product_cost_rules(row, platform_fee_rate=TMALL_PLATFORM_COST_RATE)
        output_rows.append(product_output_row(row, columns, cost_by_merchant_code))

    empty_burn_rows: list[dict[str, Any]] = []
    empty_burn_warnings: list[str] = []
    for date, product_id in empty_burn_keys:
        component_fees = {
            fee_name: component_costs.get((date, product_id), 0.0)
            for fee_name, component_costs in promotion_components.items()
        }
        empty_burn_row = build_empty_burn_promotion_row(
            date,
            product_id,
            component_fees,
            template_products,
            template_styles,
            product_exports,
        )
        if scene_shop := scene_shops.get((date, product_id)):
            empty_burn_row['店铺名称'] = scene_shop
        empty_burn_rows.append(product_output_row(empty_burn_row, columns, cost_by_merchant_code))
        empty_burn_cost = empty_burn_row.get("产品成本", "")
        cost_source_logs.append(
            cost_source_log(
                platform="天猫",
                row_type="空烧推广费",
                date=date,
                shop=text(empty_burn_row.get("店铺名称")),
                product_id=product_id,
                style_id=text(empty_burn_row.get("SKU ID")),
                order_spec_code=text(empty_burn_row.get("商品SKU")),
                cost=empty_burn_cost,
                source=(
                    f"营销活动表:{marketing_path.name}/"
                    + marketing_cost_source(
                        "",
                        product_id,
                        text(empty_burn_row.get("商品SKU")),
                        template_products,
                        template_styles,
                    )
                    if text(empty_burn_cost)
                    else "未匹配"
                ),
            )
        )
        empty_burn_warnings.append(
            f"空烧推广费已写入报表,无有效销售,{date},{product_id},{sum(component_fees.values()):.2f}"
        )

    output_rows = order_output_rows(output_rows, empty_burn_rows)
    expected_promotion_costs = merge_promo_cost_maps(*promotion_components.values())
    try:
        reconcile_promotion_costs(expected_promotion_costs, output_rows, "天猫")
    except PromotionProtectionError as exc:
        raise ReportError(str(exc)) from exc
    warnings = (
        order_warnings
        + marketing_warnings
        + wanxiang_warnings
        + new_acceleration_warnings
        + old_acceleration_warnings
        + legacy_brand_enjoy_warnings
        + cost_warnings
        + shipping_warnings
        + product_warnings
        + cost_data_warnings
        + sorted(cost_specification_conflicts)
        + empty_burn_warnings
    )
    for product_id in sorted(negative_gross_missing_price_product_ids):
        warnings.append(f"商品ID{product_id} 官补活动报名价活动价缺失")
    for merchant_spec_code in sorted(unmatched_cost_merchant_codes):
        warnings.append(f"成本表未匹配商家编码且营销活动表成本为空,{merchant_spec_code}")
    for style_id, product_id in sorted(unmatched_styles.items()):
        if product_id in known_marketing_product_ids:
            warnings.append(
                f"新样式ID未在营销活动表匹配到，商品ID已收录，通常是该商品链接近期编辑修改过SKU；已按商品ID兜底取营销活动信息，请补齐营销活动表中的样式ID和SKU,{style_id},{product_id}"
            )
        else:
            warnings.append(
                f"新样式ID未在营销活动表匹配到，商品ID未收录，通常是新上架商品；请新增商品ID、样式ID、SKU和成本等营销活动表信息；商品ID也未收录，无法兜底取营销活动信息,{style_id},{product_id}"
            )
    if not output_rows:
        warnings.append(f"没有生成明细行,请检查指定日期是否有有效订单: {','.join(sorted(target_dates))}")
    return columns, output_rows, warnings, cost_source_logs


def write_workbook(path: Path, columns: list[str], rows: list[dict[str, Any]]) -> None:
    if os.environ.get('DAILY_REPORT_ARCHIVE')=='1':
        import json
        from report_archive import product
        product(path,columns,rows,json.loads(os.environ['DAILY_REPORT_DATES']))
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists():
        try:
            path.unlink()
        except PermissionError as exc:
            raise ReportError(f"输出文件正在被占用，请先关闭后重试: {path}") from exc
    excel = ensure_excel()
    try:
        wb = excel.Workbooks.Add()
        ws = wb.Worksheets(1)
        ws.Name = "每日销售数据"
        column_numbers = {
            header: index
            for index, header in enumerate(columns, start=1)
            if header
        }
        text_columns = {
            "商品ID",
            "SKU ID",
            "商品SKU",
            "SKU编码",
            "SKU名称",
            PROMOTION_MECHANISM_COLUMN,
            "定价是否合理",
            "备注",
            "大类辅助列",
            "辅助",
            "项目组",
            "管理类型",
            "品种",
            "产线",
        }
        two_decimal_columns = {
            "产品成本",
            "活动价",
            "报名价",
            "到手价",
            "实际成交金额（去退款去补单后）",
            "每单补贴金额",
            "总补贴金额",
            "净销售额（实际成交+总补贴金额）",
            "毛利",
            "推广费用",
            "综合成本",
            "快递成本",
            "其他均摊成本",
            "平台费用",
            "净利润",
        }
        for header in text_columns:
            if header in column_numbers:
                ws.Columns(column_numbers[header]).NumberFormat = "@"
        for c, header in enumerate(columns, start=1):
            ws.Cells(1, c).Value = header
        for r, row in enumerate(rows, start=2):
            for c, header in enumerate(columns, start=1):
                value = row.get(header, "")
                if header == "日期" and isinstance(value, str) and value:
                    value = datetime.fromisoformat(value[:10])
                if header in text_columns:
                    value = text(value)
                ws.Cells(r, c).Value = value
        ws.Rows(1).Font.Bold = True
        ws.Rows(1).WrapText = True
        ws.Columns.AutoFit()
        if "日期" in column_numbers:
            ws.Columns(column_numbers["日期"]).NumberFormat = "yyyy-mm-dd"
        for header in two_decimal_columns:
            if header in column_numbers:
                ws.Columns(column_numbers[header]).NumberFormat = "#,##0.00"
        if "实际成交数量（去退款去补单后）" in column_numbers:
            ws.Columns(column_numbers["实际成交数量（去退款去补单后）"]).NumberFormat = "#,##0"
        if "毛利率" in column_numbers:
            ws.Columns(column_numbers["毛利率"]).NumberFormat = "0.00%"
        wb.SaveAs(str(path), FileFormat=51)
        wb.Close(False)
    finally:
        excel.Quit()


def write_log(path: Path, rows_count: int, warnings: list[str]) -> None:
    log_path = path.with_name(path.stem + "_生成日志.csv")
    with log_path.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(["time", "level", "message"])
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        writer.writerow([now, "info", f"generated_rows={rows_count}"])
        for warning in warnings:
            writer.writerow([now, "warning", warning])


def write_cost_log(path: Path, cost_source_logs: list[dict[str, str]]) -> Path:
    if os.environ.get('DAILY_REPORT_ARCHIVE')=='1':
        import json
        from report_archive import cost_log
        return cost_log(path,COST_SOURCE_LOG_COLUMNS,cost_source_logs,set(json.loads(os.environ['DAILY_REPORT_DATES'])))
    log_path = path.with_name(path.stem + "_成本获取日志.csv")
    with log_path.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=COST_SOURCE_LOG_COLUMNS)
        writer.writeheader()
        writer.writerows(cost_source_logs)
    return log_path


def print_cost_specification_dialogue_reminders(warnings: list[str]) -> None:
    reminders = [warning for warning in warnings if warning.startswith("订单SKU与营销表样式SKU冲突")]
    if not reminders:
        return
    print("规格冲突对话提醒（请直接发送给用户）:")
    for reminder in reminders:
        print(f"- {reminder}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate 天猫店铺数据报表.xlsx")
    parser.add_argument("--database-root", default=str(DEFAULT_DATABASE_ROOT))
    parser.add_argument("--template", default=str(DEFAULT_TEMPLATE))
    parser.add_argument("--marketing", help="营销活动表路径。省略时从<数据库根目录>\\营销活动监控自动识别。")
    parser.add_argument("--cost-table", help="成本表路径。省略时从<数据库根目录>\\营销活动监控自动识别。")
    parser.add_argument("--output", default=str(DEFAULT_OUTPUT))
    parser.add_argument("--orders-dir", default="订单数据", help="数据库根目录下的天猫订单目录。")
    parser.add_argument("--promotion-dir", default="推广数据", help="数据库根目录下的天猫推广数据目录。")
    parser.add_argument(
        "--brand-enjoy-dir",
        default="品牌新享数据",
        help="数据库根目录下的旧版品牌新享数据目录；该费用会并入新客加速项。默认会额外识别推广数据中的品牌新享子目录或文件。",
    )
    parser.add_argument("--date", action="append", help="要统计的日期，格式 YYYY-MM-DD。可重复填写，或用逗号分隔多天。")
    parser.add_argument("--start-date", help="连续日期范围的开始日期，格式 YYYY-MM-DD。")
    parser.add_argument("--end-date", help="连续日期范围的结束日期，格式 YYYY-MM-DD。")
    parser.add_argument(
        "--small-receipt-action",
        choices=SMALL_RECEIPT_ACTIONS,
        default="confirm",
        help="小额实收或单件实收加有效补贴后仍低于成本超过10%%时的处理：confirm（先停止并等待确认）、include（计入）、exclude（不计入）。",
    )
    parser.add_argument('--allow-missing-reference', action='store_true', help='允许缺少活动或成本表时生成可核实的商品字段')
    args = parser.parse_args()

    database_root = Path(args.database_root)
    target_dates = requested_dates_from_args(args)
    main_archives = tmall_v3.archive_files(database_root, '2.订单数据库', tmall_v3.ORDER)
    if main_archives:
        found_detail = False
        for path in discover_files(database_root, args.orders_dir):
            try:
                sheets = read_workbook_sheets(path, max_rows=20)
            except Exception as exc:
                raise ReportError(f'无法检查天猫子订单表头: {path}/{exc}') from exc
            if any(find_header_row(sheet.rows, lambda headers: is_tmall_order_headers(headers)
                                   and bool(find_col(headers, list(SKU_ID_CANDIDATES)))
                                   and bool(find_col(headers, list(PRODUCT_ID_CANDIDATES)))) is not None for sheet in sheets):
                found_detail = True
                break
        if not found_detail:
            raise ReportError('天猫商品、货品日报缺少子订单明细，请补导包含商品ID、SKU ID、数量和金额的订单明细。')
    marketing_path = resolve_marketing_path(args.marketing, database_root, args.allow_missing_reference)
    cost_table_path = resolve_cost_table_path(args.cost_table, database_root, marketing_path, args.allow_missing_reference)
    output_path = Path(args.output)
    if not database_root.exists():
        raise ReportError(f"Database root does not exist: {database_root}")
    if not marketing_path.exists() and not args.allow_missing_reference:
        raise ReportError(f"营销活动表不存在: {marketing_path}")
    if not cost_table_path.exists() and not args.allow_missing_reference:
        raise ReportError(f"成本表不存在: {cost_table_path}")
    columns, rows, warnings, cost_source_logs = build_report(
        database_root,
        marketing_path,
        target_dates,
        cost_table_path,
        args.orders_dir,
        args.promotion_dir,
        args.brand_enjoy_dir,
        args.small_receipt_action,
        target_dates if main_archives else None,
    )
    write_workbook(output_path, columns, rows)
    write_log(output_path, len(rows), warnings)
    cost_log_path = write_cost_log(output_path, cost_source_logs)
    print(f"输出文件: {output_path}")
    print(f"成本获取日志: {cost_log_path}")
    print(f"统计日期: {', '.join(sorted(target_dates))}")
    print(f"生成行数: {len(rows)}")
    visible_warnings = warnings
    if visible_warnings:
        print("提醒:")
        for warning in visible_warnings[:20]:
            print(f"- {warning}")
        if len(visible_warnings) > 20:
            print(f"- 还有 {len(visible_warnings) - 20} 条提醒，见生成日志。")
    print_cost_specification_dialogue_reminders(warnings)
    return 0


if __name__ == "__main__":
    read_workbook_sheets = read_portable_sheets
    from portable_reports import read_workbook
    try:
        raise SystemExit(main())
    except ReportError as exc:
        print(f"生成停止: {exc}", file=sys.stderr)
        raise SystemExit(2)
    except Exception as exc:
        print(f"生成失败: {exc}", file=sys.stderr)
        raise
