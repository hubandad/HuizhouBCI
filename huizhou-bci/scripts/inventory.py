"""Read a Huizhou equipment workbook and emit a reviewable CSV on stdout."""

import argparse
import csv
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell


HEADINGS = ("适用科室/场景", "序号", "系统方案", "设备名称", "品牌", "型号",
            "市场价(万元)", "数量(台)", "总价(万元)")


def clean(value):
    return " ".join(str(value).split()) if value is not None else ""


def key(value):
    return "".join(unicodedata.normalize("NFKC", clean(value)).split())


def header(sheet):
    for row in sheet.iter_rows(max_row=min(50, sheet.max_row)):
        columns = {key(cell.value): cell.column for cell in row if cell.value is not None}
        if all(label in columns for label in HEADINGS):
            return row[0].row, columns
    return None


def cell_value(sheet, row, col):
    cell = sheet.cell(row, col)
    if isinstance(cell, MergedCell):
        for area in sheet.merged_cells.ranges:
            if cell.coordinate in area:
                return sheet.cell(area.min_row, area.min_col).value
    return cell.value


def scope(department, serial, product, model):
    departments = {part for part in re.split(r"[/、,;]", key(department)) if part}
    if departments == {"脑病中心"}:
        return "排除（脑病中心）"
    if key(serial) in {"7", "7.0"} and departments == {"神经内科", "神经外科", "康复科"}:
        return "排除（序号7指定科室组）"
    if (departments == {"ICU", "NCU"} and "事件相关电位" in product
            and re.search(r"(?<![A-Z0-9])NSM3(?![A-Z0-9])", key(model), re.I)):
        return "已有首份申请单"
    return "核对交接记录" if department else "待确认科室及范围"


def numeric(value):
    try:
        number = Decimal(key(value).replace(",", ""))
        return number if number.is_finite() else None
    except InvalidOperation:
        return None


def review(product, model, price, count, total):
    notes = []
    values = [numeric(value) for value in (price, count, total)]
    if any(v is None for v in values):
        notes.append("核对金额、数量或公式缓存")
    elif any(v <= 0 for v in values):
        notes.append("核对非正金额或数量")
    elif abs(values[0] * values[1] - values[2]) > Decimal("0.00005"):
        notes.append("单价乘数量与总价不符")
    pattern = r"(\d+)\s*通道"
    a, b = (set(re.findall(pattern, key(field))) for field in (product, model))
    if a and b and a != b:
        notes.append("核对名称与型号中的通道数及含义")
    return "；".join(notes)


def inventory(sheet, header_row, columns):
    for row in range(header_row + 1, sheet.max_row + 1):
        values = [clean(cell_value(sheet, row, columns[h])) for h in HEADINGS]
        department, serial, system, product, brand, model, price, count, total = values
        if not product or key(product) in {"合计", "小计", "总计", "设备名称"}:
            continue
        status = scope(department, serial, product, model)
        if not any((model, price, count, total)):
            status = "核对是否产品行及资料完整性"
        notes = "" if status.startswith("排除") else review(product, model, price, count, total)
        yield [sheet.title, row, status, *values, notes]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook")
    parser.add_argument("--sheet", help="只读取指定工作表")
    args = parser.parse_args()
    book = load_workbook(args.workbook, data_only=True)
    try:
        if args.sheet and args.sheet not in book.sheetnames:
            parser.error("找不到指定工作表，可选：" + "、".join(book.sheetnames))
        sheets = [book[args.sheet]] if args.sheet else book.worksheets
        matches = [(sheet, header(sheet)) for sheet in sheets]
        matches = [(sheet, layout) for sheet, layout in matches if layout is not None]
        if not matches:
            parser.error("没有匹配现行表头的工作表，请按实际表头人工核对。")
        if len(matches) > 1:
            parser.error("多张表符合条件，请用 --sheet 逐表读取：" +
                         "、".join(sheet.title for sheet, _ in matches))
        sheet, (row, columns) = matches[0]
        writer = csv.writer(sys.stdout)
        writer.writerow(["工作表", "Excel行", "范围及初始状态", *HEADINGS, "待核提示"])
        writer.writerows(inventory(sheet, row, columns))
    finally:
        book.close()


if __name__ == "__main__":
    main()
