"""
麦安研+焙满香门店订购商品统计表 - 自动导出 & 格式化脚本
=====================================
依赖：pip install playwright openpyxl && playwright install chromium

自动登录后依次导出：
  1. 大客户订购商品统计表 (OrderProductReport)
  2. 订货商品汇总看板 (ProductRequestSummaryBoard)
  3. 订货商品明细看板 (ProductRequestItemBoard)
  4. 将下载数据填入格式模板，生成格式化统计表

生成的格式化文件：
  麦安研+焙满香门店订购商品统计表_格式化_全部_YYYY-MM-DD.xlsx
      → 唯一使用含金额模板（麦安研+焙满香门店订购商品统计表_格式化模板.xlsx）的文件
  麦安研+焙满香门店订购商品统计表_{面团|成品面包饼干|蛋糕|冻品慕斯|物料包材}_YYYY-MM-DD.xlsx
      → 全部使用无金额模板（麦安研+焙满香门店订购商品统计表_无金额_格式化模板.xlsx）
  其中「成品面包饼干」拆成两个 sheet：其余商品（sheet1）/ 指定商品（sheet2，见 SPLIT_SHEET_PRODUCTS）

用法：
    python mainyan_store_order_prod_statistics.py                    # 导出后天的数据
    python mainyan_store_order_prod_statistics.py --date 2026.05.30  # 指定日期
    python mainyan_store_order_prod_statistics.py --days 2           # N天后（默认2=后天）
    python mainyan_store_order_prod_statistics.py --headless         # 无头模式（不显示浏览器）
"""

import argparse
import copy
import logging
import logging.handlers
import re
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# ─── 日志配置 ───────────────────────────────────────────────────────────────────
LOG_DIR = Path(__file__).resolve().parent / "log"
LOG_DIR.mkdir(exist_ok=True)

_file_handler = logging.handlers.TimedRotatingFileHandler(
    LOG_DIR / "mainyan_store_order_prod_statistics.log",
    when="midnight",
    backupCount=30,
    encoding="utf-8",
)
_file_handler.suffix = "%Y-%m-%d"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[_file_handler, logging.StreamHandler()],
)
logger = logging.getLogger(__name__)

# ─── 配置区（按需修改）─────────────────────────────────────────────────────────
ACCOUNT = "huomimayzb"
WORKER_ID = "M006"
PASSWORD = "tusijia88"

LOGIN_URL = "https://beta69.pospal.cn/"
SUMMARY_BOARD_URL = "https://css69.pospal.cn/ChainStoreSupplySeller/ProductRequestSummaryBoard"
ITEM_BOARD_URL = "https://css69.pospal.cn/ChainStoreSupplySeller/ProductRequestItemBoard"
ORDER_PRODUCT_REPORT_URL = "https://beta69.pospal.cn/EnterpriseReport/OrderProductReport"

OUTPUT_DIR = Path(__file__).resolve().parent / "麦安研+焙满香门店订购商品统计表"

# 含金额汇总区的模板：只用于「格式化_全部」这一个文件
TEMPLATE_FILE = Path(__file__).resolve().parent / "麦安研+焙满香门店订购商品统计表_格式化模板.xlsx"
# 无金额汇总区的模板：除「全部」以外，所有分表都用它（比上面的模板少几行）
TEMPLATE_NO_AMOUNT_FILE = (
    Path(__file__).resolve().parent / "麦安研+焙满香门店订购商品统计表_无金额_格式化模板.xlsx"
)

STATUS_OPTIONS = [
    "待审核",
    "配货中",
    "已配货",
    "已收货",
    "已拒绝",
    "已拒绝出库",
    "已拒绝收货",
    "已作废",
]

TARGET_CATEGORIES = [
    "配送费",
    "包材耗材",
    "工衣模具",
    "慕斯+饼干+饮品+其他",
    "原料铺料",
    "冷冻面团",
    "蛋糕及面包成品及饼干类",
]

REPORT_ALLOWED_STORES = {"焙满香滨江店", "焙满香广钢店", "焙满香南州路店"}

STORE_TITLE_MAP = {
    "焙满香滨江店": "滨江店",
    "焙满香广钢店": "广钢店",
    "焙满香南州路店": "南州路店",
}

# ─── 格式化模板配置 ──────────────────────────────────────────────────────────
ROW_CATEGORY_MAP = {
    2: ["冷冻面团", "面团现烤类", "面团包装类", "面团丹麦类", "面团吐司类", "面团定制款类"],
    3: ["成品面包类", "饼干类", "蛋糕类", "冻品慕斯类"],
    4: ["热销类", "慕斯类/外", "冷冻肉类", "冷冻馅料类", "冷藏馅料类", "油脂类", "粉类", "糖类", "常温馅料类", "干果类",
        "饼干类/外", "饮品类/外", "其他/外", "专版包材类", "公版包材类", "工衣工帽围裙", "模具", "保洁用品"],
    5: ["配送费"],
}

# 大客户报表上级分类名 → ROW_CATEGORY_MAP 行号（报表 column 3 可能返回这些名称）
REPORT_CATEGORY_TO_ROW = {
    "蛋糕及面包成品及饼干类": 3,
    "原料铺料": 4,
    "包材耗材": 4,
    "工衣模具": 4,
    "慕斯+饼干+饮品+其他": 4,
}

EXPORT_CATEGORY_MAP = {
    "面团": ["冷冻面团", "面团现烤类", "面团包装类", "面团丹麦类", "面团吐司类", "面团定制款类"],
    "成品面包饼干": ["成品面包类", "饼干类"],
    "蛋糕": ["蛋糕类"],
    "冻品慕斯": ["冻品慕斯类"],
    "物料包材": ["热销类", "慕斯类/外", "冷冻肉类", "冷冻馅料类", "冷藏馅料类", "油脂类", "粉类", "糖类", "常温馅料类",
                 "干果类", "饼干类/外", "饮品类/外", "其他/外", "专版包材类", "公版包材类", "工衣工帽围裙", "模具",
                 "保洁用品", "配送费"],
}

# 「成品面包饼干」分表再按商品清单拆成两个 sheet：
#   sheet1 = 其余商品，sheet2 = 下面这十种商品
SPLIT_SHEET_EXPORT_NAME = "成品面包饼干"
SPLIT_SHEET_REST_TITLE = "Sheet1"
SPLIT_SHEET_TARGET_TITLE = "Sheet2"
SPLIT_SHEET_PRODUCTS = [
    "提子吐司",
    "皇后吐司",
    "北海道吐司",
    "全麦吐司",
    "泡芙(须自加工内陷)",
    "酸奶餐包-T",
    "肉松餐包-T",
    "椰蓉红豆餐包-T",
    "1.5cm薄切三文治咸方包片",
    "藜麦核桃包",
]

HEADER_FIRST_COLUMN = "序号"
HEADER_SECOND_COLUMN = "商品分类"

# 模板版式（表头行 / 示例行 / 金额汇总区）不写死行号，由 detect_template_layout() 从模板本身识别：
#   麦安研+焙满香门店订购商品统计表_格式化模板.xlsx       → 2-5行分类金额、6行合计下单金额、7行表头、8-9行示例
#   麦安研+焙满香门店订购商品统计表_无金额_格式化模板.xlsx → 2行下单/配送日期、3行表头、4-5行示例
TOTAL_ORDER_HEADER = "合计订货量"

# 「合计订货量」之后仍属于商品/单位信息、不是门店的列。
# 2026-11 网站改版后汇总看板新增「主单位」「合计订货量(主)」两列（原「单位」改名为「订货单位」），
# 若把它们当门店列，导出结果就会多出两列且数值错位。
NON_STORE_HEADERS = {
    "单位",
    "订货单位",
    "主单位",
    "合计订货量(主)",
    "合计订货量（主）",
}

FIXED_COLUMN_MAP = [
    (1, 2),  # 商品分类 -> B
    (3, 3),  # 商品名称 -> C
    (4, 4),  # 规格 -> D
    (5, 5),  # 单位 -> E
]


# ─── 格式化合并函数 ──────────────────────────────────────────────────────────


def copy_cell_style(src_cell, dst_cell):
    if src_cell.has_style:
        dst_cell.font = copy.copy(src_cell.font)
        dst_cell.fill = copy.copy(src_cell.fill)
        dst_cell.border = copy.copy(src_cell.border)
        dst_cell.alignment = copy.copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def read_report_data(report_file: Path):
    """读取大客户订购商品统计表（2行表头，数据从第3行开始，门店在J/L/N...每隔2列）"""
    wb = load_workbook(report_file, data_only=True)
    ws = wb.active

    stores = []
    for c in range(10, ws.max_column + 1, 2):
        name = ws.cell(row=1, column=c).value
        if name and str(name).strip():
            stores.append((c, str(name).strip()))
    stores = [(c, name) for c, name in stores if name in REPORT_ALLOWED_STORES]

    rows = []
    for r in range(3, ws.max_row + 1):
        first_col = ws.cell(row=r, column=1).value
        if first_col is not None and str(first_col).strip() == "合计":
            break
        name = ws.cell(row=r, column=2).value
        if name is None:
            continue
        quantities = {}
        amounts = {}
        for src_col, store_name in stores:
            val = ws.cell(row=r, column=src_col).value
            try:
                quantities[store_name] = float(val) if val else 0
            except (ValueError, TypeError):
                quantities[store_name] = 0
            amt_val = ws.cell(row=r, column=src_col + 1).value
            try:
                amounts[store_name] = float(amt_val) if amt_val else 0
            except (ValueError, TypeError):
                amounts[store_name] = 0
        rows.append({
            "name": ws.cell(row=r, column=2).value,
            "category": ws.cell(row=r, column=3).value,
            "barcode": ws.cell(row=r, column=4).value,
            "spec": ws.cell(row=r, column=6).value,
            "unit": ws.cell(row=r, column=7).value,
            "quantities": quantities,
            "amounts": amounts,
        })

    wb.close()
    logger.info(f"  大客户订购商品统计表: {len(rows)} 行, {len(stores)} 个门店")
    return [name for _, name in stores], rows


def locate_columns(ws, wanted: list[str]) -> dict[str, int]:
    """按表头名称定位明细表的列（0 基索引）。

    不写死列号：网站改版（如新增「拆单状态」、调整列顺序）时不会取错列。
    """
    headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    found: dict[str, int] = {}
    for name in wanted:
        found[name] = next(
            (i for i, h in enumerate(headers) if h is not None and str(h).strip() == name),
            None,
        )
    missing = [name for name, idx in found.items() if idx is None]
    if missing:
        raise ValueError(f"明细表缺少列: {', '.join(missing)}（当前表头: {headers}）")
    return found


def compute_category_sums(detail_file: Path, store_names: set[str]) -> dict:
    wb = load_workbook(detail_file, data_only=True)
    ws = wb.active

    cat_to_row = {}
    for row_num, categories in ROW_CATEGORY_MAP.items():
        for cat in categories:
            cat_to_row[cat] = row_num

    cols = locate_columns(ws, ["商品分类", "订货组织", "订货金额"])
    cat_idx, org_idx, amt_idx = cols["商品分类"], cols["订货组织"], cols["订货金额"]

    sums: dict[tuple[int, str], float] = {}
    for row in ws.iter_rows(min_row=2):
        category = row[cat_idx].value
        org = row[org_idx].value
        amount = row[amt_idx].value

        if category is None or org is None or amount is None:
            continue

        category_str = str(category).strip()
        org_str = str(org).strip()

        row_num = cat_to_row.get(category_str)
        if row_num is None:
            continue
        if org_str not in store_names:
            continue

        key = (row_num, org_str)
        sums[key] = sums.get(key, 0) + float(amount)

    wb.close()
    return sums


def compute_detail_sums_by_category(detail_file: Path, store_names: set[str]) -> dict:
    wb = load_workbook(detail_file, data_only=True)
    ws = wb.active
    cols = locate_columns(ws, ["商品分类", "订货组织", "订货金额"])
    cat_idx, org_idx, amt_idx = cols["商品分类"], cols["订货组织"], cols["订货金额"]

    sums: dict[tuple[str, str], float] = {}
    for row in ws.iter_rows(min_row=2):
        category = row[cat_idx].value
        org = row[org_idx].value
        amount = row[amt_idx].value
        if category is None or org is None or amount is None:
            continue
        cat_str = str(category).strip()
        org_str = str(org).strip()
        if org_str not in store_names:
            continue
        key = (cat_str, org_str)
        sums[key] = sums.get(key, 0) + float(amount)
    wb.close()
    return sums


def aggregate_to_row_sums(detail_sums: dict, allowed_categories: set[str] | None) -> dict:
    cat_to_row = {}
    for row_num, categories in ROW_CATEGORY_MAP.items():
        for cat in categories:
            cat_to_row[cat] = row_num
    sums: dict[tuple[int, str], float] = {}
    for (cat, store), amount in detail_sums.items():
        if allowed_categories is not None and cat not in allowed_categories:
            continue
        row_num = cat_to_row.get(cat)
        if row_num is None:
            continue
        key = (row_num, store)
        sums[key] = sums.get(key, 0) + amount
    return sums


def find_total_column(headers) -> int:
    """定位「合计订货量」列（0 基索引）。

    优先精确匹配「合计订货量」，避免命中改版后新增的「合计订货量(主)」，
    否则合计列会取到主单位口径，与各门店的订货单位数量对不上。
    """
    for i, h in enumerate(headers):
        if h is not None and str(h).strip() == TOTAL_ORDER_HEADER:
            return i
    for i, h in enumerate(headers):
        if h is not None and TOTAL_ORDER_HEADER in str(h) and "主" not in str(h):
            return i
    raise ValueError(f"数据源中找不到'{TOTAL_ORDER_HEADER}'列")


def is_store_column(header) -> bool:
    """判断表头是否为门店列（排除单位、合计等改版后新增的非门店列）"""
    if header is None:
        return False
    name = str(header).strip()
    if not name or name in NON_STORE_HEADERS:
        return False
    # 兜底：含「单位」或「合计订货量」的列一定不是门店
    if "单位" in name or TOTAL_ORDER_HEADER in name:
        return False
    return True


def read_data_file(data_file: Path):
    wb = load_workbook(data_file)
    ws = wb.active

    # 表头中可能有空列名（A 列序号列），逐列读取更稳妥
    headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]

    total_col_idx = find_total_column(headers)

    store_columns = []
    skipped = []
    for i in range(total_col_idx + 1, len(headers)):
        if is_store_column(headers[i]):
            store_columns.append((i, str(headers[i]).strip()))
        elif headers[i] is not None and str(headers[i]).strip():
            skipped.append(str(headers[i]).strip())
    if skipped:
        logger.info(f"  跳过非门店列: {', '.join(skipped)}")

    rows = []
    for row in ws.iter_rows(min_row=2):
        vals = [cell.value for cell in row]
        if any(v is not None and str(v).strip() != "" for v in vals):
            rows.append(vals)

    return total_col_idx, store_columns, rows


DATE_PATTERN = r"\d{4}[.\-/]\d{1,2}[.\-/]\d{1,2}"


def normalize_product_name(name) -> str:
    """商品名称归一化：统一中英文括号、去掉空白、统一大写，便于按清单匹配。"""
    text = "" if name is None else str(name)
    text = text.replace("（", "(").replace("）", ")").replace("　", " ")
    return re.sub(r"\s+", "", text).upper()


SPLIT_SHEET_PRODUCT_KEYS = {normalize_product_name(name) for name in SPLIT_SHEET_PRODUCTS}


def is_split_sheet_product(name) -> bool:
    """判断商品是否属于「成品面包饼干」分表中单独成表的那些商品。"""
    return normalize_product_name(name) in SPLIT_SHEET_PRODUCT_KEYS


def detect_template_layout(ws) -> dict:
    """识别模板版式：表头行、数据起始行、示例行、金额汇总区。

    「含金额」与「无金额」两种模板的行数不同，这里全部从模板内容识别，不再写死行号。
    """
    header_row = None
    for r in range(1, ws.max_row + 1):
        first = ws.cell(row=r, column=1).value
        second = ws.cell(row=r, column=2).value
        if (first is not None and str(first).strip() == HEADER_FIRST_COLUMN
                and second is not None and str(second).strip() == HEADER_SECOND_COLUMN):
            header_row = r
            break
    if header_row is None:
        raise ValueError(
            f"模板中找不到表头行（A列「{HEADER_FIRST_COLUMN}」+ B列「{HEADER_SECOND_COLUMN}」）"
        )

    # 示例数据行：表头下方 A 列为公式（=ROW()-N）的连续行
    sample_start = header_row + 1
    sample_count = 0
    while sample_start + sample_count <= ws.max_row:
        value = ws.cell(row=sample_start + sample_count, column=1).value
        if isinstance(value, str) and value.startswith("="):
            sample_count += 1
        else:
            break
    if sample_count == 0:
        sample_count = 1  # 至少留一行作为样式来源

    # 金额汇总区：表头上方存在「合计…金额」行，则该模板含金额汇总
    total_row = None
    for r in range(2, header_row):
        value = ws.cell(row=r, column=4).value
        if value is not None and "合计" in str(value) and "金额" in str(value):
            total_row = r
            break

    return {
        "header_row": header_row,
        "data_start_row": header_row + 1,
        "sample_start": sample_start,
        "sample_count": sample_count,
        "total_row": total_row,
        "has_amount_block": total_row is not None and total_row > 2,
    }


def snapshot_row_styles(ws, row: int) -> list[dict]:
    """先把一行的样式存下来，删除示例行之后再套用到数据行。"""
    snapshots = []
    for cell in ws[row]:
        snapshots.append({
            "font": copy.copy(cell.font),
            "fill": copy.copy(cell.fill),
            "border": copy.copy(cell.border),
            "alignment": copy.copy(cell.alignment),
            "number_format": cell.number_format,
        })
    return snapshots


def apply_style_snapshot(cell, snapshot: dict) -> None:
    cell.font = copy.copy(snapshot["font"])
    cell.fill = copy.copy(snapshot["fill"])
    cell.border = copy.copy(snapshot["border"])
    cell.alignment = copy.copy(snapshot["alignment"])
    cell.number_format = snapshot["number_format"]


def update_template_dates(ws, header_row: int, target_date: str | None) -> None:
    """把模板里「下单：…」「配送：…」的日期改成目标日期。

    不写死 A6/C6：含金额模板的日期在第 6 行、无金额模板在第 2 行，
    所以按表头以上的单元格内容识别。下单日期 = 配送日期 - 2 天（与模板示例一致）。
    """
    if not target_date:
        return
    target_dt = datetime.strptime(target_date, "%Y.%m.%d")
    order_date = (target_dt - timedelta(days=2)).strftime("%Y.%m.%d")

    for r in range(1, header_row):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            if not isinstance(cell.value, str) or not re.search(DATE_PATTERN, cell.value):
                continue
            if "下单" in cell.value:
                new_date = order_date
            elif "配送" in cell.value:
                new_date = target_date
            else:
                continue
            cell.value = re.sub(DATE_PATTERN, new_date, cell.value)


def fill_template_sheet(ws, data_rows, total_col_idx, store_columns,
                        category_sums=None, target_date=None) -> int:
    """把数据行填进模板工作表（就地修改），返回最后一行数据行号。"""
    layout = detect_template_layout(ws)
    header_row = layout["header_row"]
    data_start_row = layout["data_start_row"]

    store_count = len(store_columns)
    last_col = 6 + store_count
    template_max_col = ws.max_column

    column_map = list(FIXED_COLUMN_MAP)
    column_map.append((total_col_idx, 6))
    for offset, (src_idx, _) in enumerate(store_columns):
        column_map.append((src_idx, 7 + offset))

    for offset, (_, name) in enumerate(store_columns):
        ws.cell(row=header_row, column=7 + offset).value = name

    # 清空模板中超出实际门店数的多余列
    for col in range(last_col + 1, template_max_col + 1):
        for row in range(1, ws.max_row + 1):
            cell = ws.cell(row=row, column=col)
            cell.value = None
            cell.font = copy.copy(cell.font)
            cell.border = copy.copy(cell.border)

    if last_col > template_max_col:
        for row in range(1, ws.max_row + 1):
            src = ws.cell(row=row, column=template_max_col)
            for new_col in range(template_max_col + 1, last_col + 1):
                copy_cell_style(src, ws.cell(row=row, column=new_col))

    # 金额汇总区：只有含金额的模板才有（无金额模板整块跳过）
    if layout["has_amount_block"]:
        total_row = layout["total_row"]
        if store_count:
            first_store = get_column_letter(7)
            last_store = get_column_letter(last_col)
            for r in range(2, total_row + 1):
                ws.cell(row=r, column=6).value = f"=SUM({first_store}{r}:{last_store}{r})"
            for offset, (_, store_name) in enumerate(store_columns):
                col_num = 7 + offset
                for r in range(2, total_row):
                    ws.cell(row=r, column=col_num).value = (
                        (category_sums or {}).get((r, store_name), 0)
                    )
            for col_num in range(7, last_col + 1):
                letter = get_column_letter(col_num)
                ws[f"{letter}{total_row}"] = f"=SUM({letter}2:{letter}{total_row - 1})"
        else:
            logger.warning("未识别到任何门店列，合计列将写成 0")
            for r in range(2, total_row + 1):
                ws.cell(row=r, column=6).value = 0

    # 示例行样式快照（必须放在删除示例行之前）
    sample_start = layout["sample_start"]
    sample_styles = snapshot_row_styles(ws, sample_start)
    sample_row_height = ws.row_dimensions[sample_start].height

    # 分类优先级映射：按 ROW_CATEGORY_MAP 中定义的顺序排序
    category_priority = {}
    row_first_priority = {}
    priority = 0
    for row_num, categories in ROW_CATEGORY_MAP.items():
        row_first_priority[row_num] = priority
        for cat in categories:
            category_priority[cat] = priority
            priority += 1
    max_priority = priority

    for cat, rn in REPORT_CATEGORY_TO_ROW.items():
        if cat not in category_priority:
            category_priority[cat] = row_first_priority[rn]

    def get_category_priority(row_data):
        category = str(row_data[1]).strip() if row_data[1] is not None else ""
        return category_priority.get(category, max_priority)

    sorted_data_rows = sorted(data_rows, key=get_category_priority)

    ws.delete_rows(sample_start, layout["sample_count"])
    if sorted_data_rows:
        ws.insert_rows(data_start_row, len(sorted_data_rows))

    for i, row_data in enumerate(sorted_data_rows):
        excel_row = data_start_row + i
        ws.cell(row=excel_row, column=1).value = f"=ROW()-{header_row}"

        for src_idx, dst_col in column_map:
            value = row_data[src_idx] if src_idx < len(row_data) else None
            if dst_col >= 6 and value is not None:
                try:
                    value = float(value)
                    if value == 0:
                        value = None
                    elif value == int(value):
                        value = int(value)
                except (ValueError, TypeError):
                    pass
            ws.cell(row=excel_row, column=dst_col).value = value

        for col_idx in range(1, last_col + 1):
            snapshot = (
                sample_styles[col_idx - 1]
                if col_idx <= len(sample_styles)
                else sample_styles[-1]
            )
            apply_style_snapshot(ws.cell(row=excel_row, column=col_idx), snapshot)

        if sample_row_height is not None:
            ws.row_dimensions[excel_row].height = sample_row_height

    g_width = ws.column_dimensions["G"].width
    if g_width:
        for col_num in range(8, last_col + 1):
            ws.column_dimensions[get_column_letter(col_num)].width = g_width

    # 表头门店列替换为简短名称
    for col in range(7, last_col + 1):
        cell = ws.cell(row=header_row, column=col)
        if cell.value:
            name = str(cell.value).strip()
            if name in STORE_TITLE_MAP:
                cell.value = STORE_TITLE_MAP[name]
            else:
                m = re.search(r'[（(](.+?)[）)]', name)
                if m:
                    cell.value = m.group(1)

    update_template_dates(ws, header_row, target_date)

    return data_start_row + len(sorted_data_rows) - 1


def merge_into_template(data_rows, total_col_idx, store_columns, template_file, output_file,
                        category_sums=None, target_date=None):
    """单 sheet 输出：套用模板填数后保存。"""
    wb = load_workbook(template_file)
    ws = wb.active
    last_data_row = fill_template_sheet(
        ws, data_rows, total_col_idx, store_columns, category_sums, target_date
    )
    wb.save(output_file)
    return last_data_row


def merge_into_template_multi_sheet(sheet_specs, total_col_idx, store_columns, template_file,
                                    output_file, category_sums=None, target_date=None):
    """多 sheet 输出：一个文件里放多个 sheet，每个 sheet 都套用同一模板版式。

    sheet_specs: [(sheet 名称, 数据行列表), ...]，第一个 sheet 复用模板原有工作表。
    """
    wb = load_workbook(template_file)
    template_ws = wb.active

    # 先复制出全部 sheet（复制的是还没填数据的模板），再逐个填数，避免数据串到另一个 sheet
    sheets = []
    for idx, (title, rows) in enumerate(sheet_specs):
        ws = template_ws if idx == 0 else wb.copy_worksheet(template_ws)
        ws.title = title
        sheets.append((ws, rows))

    last_rows = []
    for ws, rows in sheets:
        last_rows.append(fill_template_sheet(
            ws, rows, total_col_idx, store_columns, category_sums, target_date
        ))
    wb.save(output_file)
    return last_rows


# ─── 浏览器自动化函数 ────────────────────────────────────────────────────────


def set_date(page, placeholder: str, value: str):
    """设置日期输入框的值并触发必要事件"""
    page.evaluate(f"""
        (function() {{
            var inp = document.querySelector('input.timeInput.hasDatepicker[placeholder="{placeholder}"]');
            if (!inp) return 'not found';
            inp.value = "{value}";
            inp.dispatchEvent(new Event('input',  {{bubbles: true}}));
            inp.dispatchEvent(new Event('change', {{bubbles: true}}));
            inp.dispatchEvent(new Event('blur',   {{bubbles: true}}));
            return inp.value;
        }})()
    """)


def verify_dates(page, expected_date: str) -> bool:
    """验证两个日期输入框的值是否都包含期望日期"""
    result = page.evaluate("""
        (function() {
            var r = [];
            document.querySelectorAll('input.timeInput.hasDatepicker').forEach(function(inp) {
                r.push(inp.placeholder + '=' + inp.value);
            });
            return r.join(' | ');
        })()
    """)
    logger.info(f"  [日期验证] {result}")
    return expected_date in result and result.count(expected_date) == 2


def click_by_text(page, text: str, desc: str = ""):
    """通过完整文本内容点击叶子节点元素"""
    result = page.evaluate(f"""
        (function() {{
            var els = document.querySelectorAll('*');
            for (var i = 0; i < els.length; i++) {{
                if (els[i].textContent.trim() === "{text}" && els[i].children.length === 0) {{
                    els[i].click();
                    return 'clicked tag=' + els[i].tagName + ' class=' + els[i].className;
                }}
            }}
            return 'not found';
        }})()
    """)
    tag = f"[{desc}] " if desc else ""
    logger.info(f"  {tag}→ {result}")
    return "clicked" in result


def login(page):
    """登录流程"""
    logger.info("[1/4] 打开登录页面...")
    page.goto(LOGIN_URL)
    page.wait_for_load_state("networkidle")

    logger.info("[2/4] 切换到工号登录模式...")
    page.evaluate("""
        (function() {
            var els = document.querySelectorAll('div,span,a,button');
            for (var i = 0; i < els.length; i++) {
                if (els[i].textContent.trim() === '工号登录' && els[i].children.length === 0) {
                    els[i].click();
                    return 'clicked';
                }
            }
            return 'not found';
        })()
    """)
    time.sleep(1.5)

    placeholder = page.evaluate("""
        (function() {
            var inputs = document.querySelectorAll('input');
            var r = [];
            for (var i = 0; i < inputs.length; i++) {
                if (inputs[i].placeholder) r.push(inputs[i].placeholder);
            }
            return r.join(' | ');
        })()
    """)
    if "员工工号" not in placeholder:
        raise RuntimeError(f"工号登录切换失败，当前输入框：{placeholder}")
    logger.info(f"  表单已切换 → {placeholder}")

    logger.info("[3/4] 填入账号/工号/密码...")
    page.evaluate(f"""
        (function() {{
            var inputs = document.querySelectorAll('input');
            for (var i = 0; i < inputs.length; i++) {{
                if (inputs[i].placeholder === '请输入账号')     inputs[i].value = "{ACCOUNT}";
                if (inputs[i].placeholder === '请输入员工工号') inputs[i].value = "{WORKER_ID}";
                if (inputs[i].placeholder === '请输入工号密码') inputs[i].value = "{PASSWORD}";
            }}
            inputs = document.querySelectorAll('input');
            for (var i = 0; i < inputs.length; i++) {{
                if (inputs[i].value) {{
                    inputs[i].dispatchEvent(new Event('input', {{bubbles: true}}));
                }}
            }}
        }})()
    """)

    time.sleep(1.5)

    logger.info("[4/4] 点击登录按钮...")
    click_by_text(page, "登 录", "登录")
    page.wait_for_load_state("networkidle", timeout=120_000)

    time.sleep(2)


def navigate_to_board(page, board_url: str, board_name: str):
    """导航到指定看板"""
    logger.info(f"  [导航] 前往{board_name}...")
    page.goto(board_url)
    page.wait_for_load_state("networkidle", timeout=120_000)
    logger.info(f"  已到达 → {page.url}")


def setup_filters(page, target_date: str, *, select_status: bool = False):
    """设置筛选条件：期望到货时间、商品分类、日期范围，可选单据状态"""
    logger.info("  [筛选] 设置筛选条件...")

    # ── 1. 切换日期类型标签 ──
    logger.info("  → 切换到「期望到货时间」标签...")
    result = page.evaluate("""
        (function() {
            var lis = document.querySelectorAll('li');
            for (var i = 0; i < lis.length; i++) {
                if (lis[i].textContent.trim() === '期望到货时间') {
                    lis[i].click();
                    return 'clicked li[' + i + ']';
                }
            }
            return 'not found';
        })()
    """)
    logger.info(f"    {result}")
    if result == "not found":
        raise RuntimeError("未找到「期望到货时间」标签")

    tab_status = page.evaluate("""
        (function() {
            var r = [];
            document.querySelectorAll('li').forEach(function(li) {
                var t = li.textContent.trim();
                if (t === '订货时间' || t === '期望到货时间') {
                    r.push(t + ':' + li.className);
                }
            });
            return r.join(' | ');
        })()
    """)
    logger.info(f"    标签状态: {tab_status}")

    # ── 2. 展开高级搜索，选择商品分类 ──
    logger.info("  → 展开高级搜索面板...")
    page.evaluate("document.getElementById('advancedBtn').click()")
    time.sleep(0.5)

    logger.info("  → 打开分类选择弹框...")
    page.evaluate("document.getElementById('selectCategory').click()")
    time.sleep(1.0)

    logger.info(f"  → 勾选 {len(TARGET_CATEGORIES)} 个分类...")
    categories_js = str(TARGET_CATEGORIES).replace("'", '"')
    page.evaluate(f"""
        (function() {{
            var targets = {categories_js};
            var divs = document.querySelectorAll('.checkBoxDiv');
            divs.forEach(function(d) {{
                var span = d.querySelector('span');
                if (span && targets.indexOf(span.textContent.trim()) >= 0) {{
                    d.click();
                }}
            }});
        }})()
    """)

    check_result = page.evaluate(f"""
        (function() {{
            var targets = {categories_js};
            var divs = document.querySelectorAll('.checkBoxDiv');
            var r = [];
            divs.forEach(function(d) {{
                var s = d.querySelector('span');
                if (s && targets.indexOf(s.textContent.trim()) >= 0) {{
                    r.push(s.textContent.trim() + ':' + d.classList.contains('on'));
                }}
            }});
            return r.join(' | ');
        }})()
    """)
    logger.info(f"    勾选验证: {check_result}")
    if "false" in check_result or check_result.count(":true") < len(TARGET_CATEGORIES):
        logger.warning("部分分类未勾选，尝试重试...")
        page.evaluate(f"""
            (function() {{
                var targets = {categories_js};
                var divs = document.querySelectorAll('.checkBoxDiv');
                divs.forEach(function(d) {{
                    var span = d.querySelector('span');
                    if (span && targets.indexOf(span.textContent.trim()) >= 0 && !d.classList.contains('on')) {{
                        d.click();
                    }}
                }});
            }})()
        """)

    logger.info("  → 点击「确定」关闭弹框...")
    click_by_text(page, "确定", "确定弹框")
    time.sleep(0.5)

    # ── 3. 选择单据状态（仅明细看板）──
    if select_status:
        logger.info("  → 选择单据状态...")
        page.evaluate("""
            (function() {
                var el = document.getElementById('ddl_productRequestStatus');
                if (el) el.click();
            })()
        """)
        time.sleep(1.0)

        page.evaluate("""
            (function(targets) {
                var items = document.querySelectorAll('#ddl_productRequestStatus .selectBox ul li');
                for (var i = 0; i < items.length; i++) {
                    var title = items[i].getAttribute('title');
                    if (title && targets.indexOf(title.trim()) >= 0 && !items[i].classList.contains('on')) {
                        items[i].click();
                    }
                }
                var closeBtn = document.querySelector('#ddl_productRequestStatus .selectBox .bottomBar .btnGrey14');
                if (closeBtn) closeBtn.click();
            })(%s)
        """ % str(STATUS_OPTIONS).replace("'", '"'))
        time.sleep(1.0)

    # ── 4. 设置日期范围 ──
    logger.info(f"  → 设置日期: {target_date}...")
    set_date(page, "开始日期", f"{target_date} 00:00")
    set_date(page, "结束日期", f"{target_date} 23:59")


def search_and_count_rows(page, target_date: str, btn_id: str = None, max_retries: int = 3) -> int:
    """点击查询按钮，验证日期未被重置，返回结果行数"""
    logger.info("  [查询] 执行查询...")

    for attempt in range(1, max_retries + 1):
        logger.info(f"  查询第 {attempt} 次...")
        if btn_id:
            page.evaluate(f"document.getElementById('{btn_id}').click()")
        else:
            click_by_text(page, "查询", "查询")
        page.wait_for_load_state("networkidle", timeout=150_000)

        result = page.evaluate("""
            (function() {
                var rows = document.querySelectorAll('table tbody tr');
                var r = 'rows:' + rows.length + ' | ';
                document.querySelectorAll('input.timeInput.hasDatepicker').forEach(function(inp) {
                    r += inp.placeholder + '=' + inp.value + ' | ';
                });
                return r;
            })()
        """)
        logger.info(f"    结果: {result}")

        if target_date in result:
            m = re.search(r"rows:(\d+)", result)
            row_count = int(m.group(1)) if m else 0
            logger.info(f"  ✅ 查询成功，共 {row_count} 行数据")
            return row_count
        else:
            logger.warning("日期被重置！重新设置日期...")
            set_date(page, "开始日期", f"{target_date} 00:00")
            set_date(page, "结束日期", f"{target_date} 23:59")
            if not verify_dates(page, target_date):
                logger.warning("日期验证失败")

    raise RuntimeError(f"查询 {max_retries} 次后日期仍然不正确，请手动检查")


def export_and_save(page, target_date: str, file_prefix: str, *, confirm_after_export: bool = False) -> Path:
    """点击导出，等待下载，保存到输出目录，返回文件路径"""
    logger.info("  [导出] 导出文件...")
    time.sleep(3)

    date_str = target_date.replace(".", "-")
    daily_output_dir = OUTPUT_DIR / date_str / "原始下载"
    daily_output_dir.mkdir(parents=True, exist_ok=True)
    logger.info(f"  → 输出至: {daily_output_dir}")

    with page.expect_download(timeout=180_000) as dl_info:
        result = page.evaluate("""
            (function() {
                var els = document.querySelectorAll('*');
                for (var i = 0; i < els.length; i++) {
                    if (els[i].textContent.trim() === '导出' && els[i].children.length === 0) {
                        els[i].click();
                        return 'ok';
                    }
                }
                return 'not found';
            })()
        """)
        logger.info(f"  点击导出: {result}")
        if result == "not found":
            raise RuntimeError("未找到「导出」按钮")

        if confirm_after_export:
            time.sleep(2)
            logger.info("  → 点击「确定」确认导出...")
            confirm_result = page.evaluate("""
                (function() {
                    var candidates = [];
                    var els = document.querySelectorAll('*');
                    for (var i = 0; i < els.length; i++) {
                        if (els[i].textContent.trim() === '确定' && els[i].children.length === 0 && els[i].offsetParent !== null) {
                            candidates.push(els[i]);
                        }
                    }
                    if (candidates.length > 0) {
                        var btn = candidates[candidates.length - 1];
                        btn.click();
                        return 'clicked last visible confirm tag=' + btn.tagName + ' class=' + btn.className;
                    }
                    return 'not found';
                })()
            """)
            logger.info(f"  [确定导出] → {confirm_result}")

    download = dl_info.value
    logger.info(f"  下载文件名: {download.suggested_filename}")

    dest = daily_output_dir / f"{file_prefix}_{date_str}.xlsx"
    download.save_as(dest)
    logger.info(f"  ✅ 已保存到: {dest}")
    return dest


def build_formatted_outputs(report_path: Path, summary_path: Path, item_path: Path,
                            target_date: str):
    """读取下载的报表，生成「全部」及按分类拆分的格式化统计表。

    - 「格式化_全部」用含金额模板（麦安研+焙满香门店订购商品统计表_格式化模板.xlsx）
    - 其余分表都用无金额模板（麦安研+焙满香门店订购商品统计表_无金额_格式化模板.xlsx）
    - 「成品面包饼干」拆成两个 sheet：sheet1 其余商品 / sheet2 指定商品
    """
    date_str = target_date.replace(".", "-")
    (OUTPUT_DIR / date_str).mkdir(parents=True, exist_ok=True)

    logger.info("读取大客户订购商品统计表（焙满香门店数据）...")
    report_stores, report_rows = read_report_data(report_path)

    logger.info("读取汇总数据源...")
    total_col_idx, store_columns, data_rows = read_data_file(summary_path)
    store_names = {name for _, name in store_columns}
    logger.info(f"  共 {len(data_rows)} 行，{len(store_columns)} 个门店")

    # 为焙满香门店分配新列索引，追加到 store_columns
    max_idx = max(max((idx for idx, _ in store_columns), default=0), total_col_idx)
    new_store_indices = {}
    for rpt_store in report_stores:
        if rpt_store not in store_names:
            max_idx += 1
            store_columns.append((max_idx, rpt_store))
            store_names.add(rpt_store)
            new_store_indices[rpt_store] = max_idx
    logger.info(f"  追加焙满香门店: {list(new_store_indices.keys())}")

    # 扩展现有数据行，为新门店列填 None
    required_len = max_idx + 1
    for i, row in enumerate(data_rows):
        if len(row) < required_len:
            data_rows[i] = list(row) + [None] * (required_len - len(row))

    # 建立(条码,单位)到行索引的映射，用于合并同商品
    key_to_row_idx = {}
    for i, row in enumerate(data_rows):
        barcode = str(row[2]).strip() if row[2] is not None else ""
        unit = str(row[5]).strip() if row[5] is not None else ""
        if barcode:
            key_to_row_idx[(barcode, unit)] = i

    # 将大客户数据合并到 data_rows（同条码+单位商品合并到已有行，否则新增行）
    merged_count = 0
    new_count = 0
    for rpt_row in report_rows:
        if not any(rpt_row["quantities"].values()):
            continue
        rpt_barcode = str(rpt_row["barcode"]).strip() if rpt_row["barcode"] else ""
        rpt_unit = str(rpt_row["unit"]).strip() if rpt_row["unit"] else ""
        rpt_key = (rpt_barcode, rpt_unit)
        existing_idx = key_to_row_idx.get(rpt_key) if rpt_barcode else None

        if existing_idx is not None:
            # 同名商品：在已有行的焙满香门店列填入数量
            existing = data_rows[existing_idx]
            for sname, col_idx in new_store_indices.items():
                qty = rpt_row["quantities"].get(sname, 0)
                existing[col_idx] = qty if qty else None
            # 更新合计订货量：加上焙满香的数量
            rpt_total = sum(rpt_row["quantities"].values())
            old_total = existing[total_col_idx] or 0
            try:
                old_total = float(old_total)
            except (ValueError, TypeError):
                old_total = 0
            existing[total_col_idx] = old_total + rpt_total
            merged_count += 1
        else:
            # 新商品：创建新行追加
            new_row = [None] * required_len
            new_row[1] = rpt_row["category"]
            new_row[2] = rpt_row["barcode"]
            new_row[3] = rpt_row["name"]
            new_row[4] = rpt_row["spec"]
            new_row[5] = rpt_row["unit"]
            total_qty = sum(rpt_row["quantities"].values())
            new_row[total_col_idx] = total_qty if total_qty else 0
            for sname, col_idx in new_store_indices.items():
                qty = rpt_row["quantities"].get(sname, 0)
                new_row[col_idx] = qty if qty else None
            data_rows.append(new_row)
            if rpt_barcode:
                key_to_row_idx[rpt_key] = len(data_rows) - 1
            new_count += 1

    logger.info(f"  焙满香数据: {merged_count} 行合并到已有商品, {new_count} 行为新增商品")
    logger.info(f"  合并后共 {len(data_rows)} 行，{len(store_columns)} 个门店")

    detail_sums = {}
    if item_path.exists():
        logger.info("读取明细数据，按分类汇总金额...")
        detail_sums = compute_detail_sums_by_category(item_path, store_names)

    all_category_sums = aggregate_to_row_sums(detail_sums, None)

    # 将大客户报表的金额累加到 rows 2-5 的分类汇总中（只有「全部」用得到）
    cat_to_row = {}
    for _rn, _cats in ROW_CATEGORY_MAP.items():
        for _c in _cats:
            cat_to_row[_c] = _rn
    for _c, _rn in REPORT_CATEGORY_TO_ROW.items():
        if _c not in cat_to_row:
            cat_to_row[_c] = _rn
    report_amt_total = 0
    for rpt_row in report_rows:
        cat = str(rpt_row["category"]).strip() if rpt_row["category"] else ""
        rn = cat_to_row.get(cat)
        if rn is None:
            continue
        for sname, amt in rpt_row.get("amounts", {}).items():
            if amt:
                key = (rn, sname)
                all_category_sums[key] = all_category_sums.get(key, 0) + amt
                report_amt_total += amt
    if report_amt_total:
        logger.info(f"  大客户报表金额汇总: {report_amt_total:.2f}")

    # ── 全部：仍然使用含金额的原模板 ──
    all_output = OUTPUT_DIR / date_str / f"麦安研+焙满香门店订购商品统计表_格式化_全部_{date_str}.xlsx"
    merge_into_template(
        data_rows, total_col_idx, store_columns,
        TEMPLATE_FILE, all_output, all_category_sums,
        target_date=target_date,
    )
    logger.info(f"  [全部] {len(data_rows)} 行 → {all_output}")

    # ── 各分类分表：统一使用无金额模板 ──
    for export_name, export_cats in EXPORT_CATEGORY_MAP.items():
        export_cat_set = set(export_cats)
        filtered_rows = [
            row for row in data_rows
            if row[1] is not None and str(row[1]).strip() in export_cat_set
        ]
        logger.info(f"  [{export_name}] 匹配 {len(filtered_rows)} 行")
        if not filtered_rows:
            logger.info(f"  [{export_name}] 无数据，跳过")
            continue

        output_file = OUTPUT_DIR / date_str / f"麦安研+焙满香门店订购商品统计表_{export_name}_{date_str}.xlsx"

        if export_name == SPLIT_SHEET_EXPORT_NAME:
            # 指定商品单独放 sheet2，其余放 sheet1
            target_rows = [row for row in filtered_rows if is_split_sheet_product(row[3])]
            rest_rows = [row for row in filtered_rows if not is_split_sheet_product(row[3])]
            present = {normalize_product_name(row[3]) for row in target_rows}
            missing = [name for name in SPLIT_SHEET_PRODUCTS
                       if normalize_product_name(name) not in present]
            if missing:
                logger.warning(f"  [{export_name}] 以下指定商品本期未出现: {', '.join(missing)}")
            logger.info(
                f"  [{export_name}] 拆分：{SPLIT_SHEET_REST_TITLE} {len(rest_rows)} 行 / "
                f"{SPLIT_SHEET_TARGET_TITLE} {len(target_rows)} 行"
            )
            merge_into_template_multi_sheet(
                [
                    (SPLIT_SHEET_REST_TITLE, rest_rows),
                    (SPLIT_SHEET_TARGET_TITLE, target_rows),
                ],
                total_col_idx, store_columns,
                TEMPLATE_NO_AMOUNT_FILE, output_file, all_category_sums,
                target_date=target_date,
            )
        else:
            merge_into_template(
                filtered_rows, total_col_idx, store_columns,
                TEMPLATE_NO_AMOUNT_FILE, output_file, all_category_sums,
                target_date=target_date,
            )

        if export_name == "面团":
            wb_tmp = load_workbook(output_file)
            ws_tmp = wb_tmp.active
            layout_tmp = detect_template_layout(ws_tmp)
            for r in range(layout_tmp["data_start_row"], ws_tmp.max_row + 1):
                cell = ws_tmp.cell(row=r, column=3)
                if cell.value is not None:
                    font = copy.copy(cell.font)
                    font.size = 12
                    cell.font = font
            wb_tmp.save(output_file)
            wb_tmp.close()

        logger.info(f"  [{export_name}] → {output_file}")


def main():
    parser = argparse.ArgumentParser(description="Pospal 麦安研+焙满香门店订购商品统计表自动导出")
    parser.add_argument("--date", type=str, help="指定日期，格式 YYYY.MM.DD，如 2026.05.30")
    parser.add_argument("--days", type=int, default=2, help="今天之后第N天（默认2=后天）")
    parser.add_argument("--headless", action="store_true", help="无头模式（不显示浏览器窗口）")
    args = parser.parse_args()

    if args.date:
        target_date = args.date
    else:
        target_dt = datetime.now() + timedelta(days=args.days)
        target_date = target_dt.strftime("%Y.%m.%d")

    logger.info(f"{'=' * 55}")
    logger.info(f"  Pospal 订货看板导出")
    logger.info(f"  目标日期：{target_date}")
    logger.info(f"  输出根目录：{OUTPUT_DIR}")
    logger.info(f"{'=' * 55}")

    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        logger.error("未安装 playwright，请先运行: pip install playwright && playwright install chromium")
        sys.exit(1)

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=args.headless,
            args=["--start-maximized"],
        )
        context = browser.new_context(
            viewport={"width": 1600, "height": 900},
            accept_downloads=True,
        )
        page = context.new_page()
        page.set_default_timeout(120000)
        page.set_default_navigation_timeout(120000)

        try:
            login(page)

            # ── 任务 1：大客户订购商品统计表 ──
            logger.info(f"{'─' * 55}")
            logger.info(f"  任务 1/3：大客户订购商品统计表")
            logger.info(f"{'─' * 55}")

            navigate_to_board(page, ORDER_PRODUCT_REPORT_URL, "大客户订购商品统计表")
            setup_filters(page, target_date)
            report_row_count = search_and_count_rows(page, target_date)
            report_path = export_and_save(page, target_date, "大客户订购商品统计表", confirm_after_export=True)

            # ── 任务 2：麦安研+焙满香门店订购商品统计表 ──
            logger.info(f"{'─' * 55}")
            logger.info(f"  任务 2/3：麦安研+焙满香门店订购商品统计表")
            logger.info(f"{'─' * 55}")

            navigate_to_board(page, SUMMARY_BOARD_URL, "麦安研+焙满香门店订购商品统计表")
            setup_filters(page, target_date)
            summary_row_count = search_and_count_rows(page, target_date, "btnLoadRequestList")
            summary_path = export_and_save(page, target_date, "订货商品汇总看板")

            # ── 任务 3：订货商品明细看板 ──
            logger.info(f"{'─' * 55}")
            logger.info(f"  任务 3/3：订货商品明细看板")
            logger.info(f"{'─' * 55}")

            navigate_to_board(page, ITEM_BOARD_URL, "订货商品明细看板")
            setup_filters(page, target_date, select_status=True)
            item_row_count = search_and_count_rows(page, target_date, "btnList")
            item_path = export_and_save(page, target_date, "订货商品明细看板")

            logger.info(f"{'=' * 55}")
            logger.info(f"  ✅ 下载完成！")
            logger.info(f"  大客户订购商品统计表：{report_row_count} 行 → {report_path}")
            logger.info(f"  麦安研+焙满香门店订购商品统计表：{summary_row_count} 行 → {summary_path}")
            logger.info(f"  订货商品明细看板：{item_row_count} 行 → {item_path}")
            logger.info(f"{'=' * 55}\n")

            # ── 任务 4：格式化输出（按分类分表）──
            logger.info(f"{'─' * 55}")
            logger.info(f"  任务 4/4：生成格式化统计表（全部 + {len(EXPORT_CATEGORY_MAP)} 个分表）")
            logger.info(f"{'─' * 55}\n")

            build_formatted_outputs(report_path, summary_path, item_path, target_date)

            logger.info(f"{'=' * 55}")
            logger.info(f"  ✅ 全部完成！")
            logger.info(f"{'=' * 55}\n")

        except Exception as e:
            logger.error(f"任务失败: {e}")
            try:
                screenshot = OUTPUT_DIR / "error_screenshot.png"
                page.screenshot(path=str(screenshot))
                logger.info(f"  错误截图已保存: {screenshot}")
            except Exception:
                pass
            raise
        finally:
            context.close()
            browser.close()


if __name__ == "__main__":
    main()
