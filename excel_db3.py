
import os
import sys
import platform
import time
import subprocess
import gc
import ctypes
import shutil

from datetime import datetime
from collections import OrderedDict
from contextlib import contextmanager

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.cell.cell import MergedCell


# ===============================================================
# BASE PATH
# ===============================================================

def _get_base_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(sys.argv[0]))


# ===============================================================
# PERMANENT APPDATA STORAGE
# ===============================================================

_LOCAL_APPDATA = os.environ.get("LOCALAPPDATA")

if not _LOCAL_APPDATA:
    _LOCAL_APPDATA = os.path.join(
        os.path.expanduser("~"),
        "AppData",
        "Local"
    )

_HIDDEN_DIR = os.path.join(
    _LOCAL_APPDATA,
    "KriscSoft",
    "BillSoftV2",
    ".KRISCBilldata"
)

INVENTORY_FILE = os.path.join(
    _HIDDEN_DIR,
    "BillSoft_inventory_data.xlsx"
)

SALES_FILE = os.path.join(
    _HIDDEN_DIR,
    "BillSoft_sales_report.xlsx"
)

LICENSE_FILE = os.path.join(
    _HIDDEN_DIR,
    "license.dat"
)


# ===============================================================
# MIGRATE OLD DATA TO APPDATA
# ===============================================================

def _migrate_existing_data():
    """
    Copy existing BillSoft data into AppData.

    Original folders and files are never deleted.
    Existing destination files are never overwritten.
    """

    os.makedirs(_HIDDEN_DIR, exist_ok=True)

    base_dir = os.path.abspath(_get_base_dir())

    old_folders = [
        os.path.join(base_dir, ".KRISCBilldata")
    ]

    if os.path.basename(base_dir).lower() == "dist":
        old_folders.append(
            os.path.join(
                os.path.dirname(base_dir),
                ".KRISCBilldata"
            )
        )
    else:
        old_folders.append(
            os.path.join(
                base_dir,
                "dist",
                ".KRISCBilldata"
            )
        )

    destination = os.path.normcase(
        os.path.abspath(_HIDDEN_DIR)
    )

    for old_folder in old_folders:

        if not os.path.isdir(old_folder):
            continue

        source_path = os.path.normcase(
            os.path.abspath(old_folder)
        )

        if source_path == destination:
            continue

        print("Checking old data folder:", old_folder)

        for current_root, folders, files in os.walk(old_folder):

            relative = os.path.relpath(
                current_root,
                old_folder
            )

            if relative == ".":
                target_root = _HIDDEN_DIR
            else:
                target_root = os.path.join(
                    _HIDDEN_DIR,
                    relative
                )

            os.makedirs(target_root, exist_ok=True)

            for filename in files:

                source_file = os.path.join(
                    current_root,
                    filename
                )

                target_file = os.path.join(
                    target_root,
                    filename
                )

                if os.path.exists(target_file):
                    print(
                        "Already exists, keeping AppData copy:",
                        filename
                    )
                    continue

                try:
                    shutil.copy2(
                        source_file,
                        target_file
                    )

                    print("Migrated:", filename)

                except Exception as e:
                    print(
                        "Migration error:",
                        filename,
                        str(e)
                    )

    print("BillSoft AppData folder:", _HIDDEN_DIR)


# Run migration when this module is imported.
_migrate_existing_data()


# ===============================================================
# WINDOWS ATTRIBUTE CONSTANTS
# ===============================================================

_ATTR_HIDDEN = 0x02
_ATTR_SYSTEM = 0x04
_ATTR_NORMAL = 0x80


# ===============================================================
# WINDOWS ATTRIBUTE FUNCTIONS
# ===============================================================

def _set_attrs(
    path: str,
    attrs_to_add: int,
    attrs_to_remove: int = 0
) -> bool:

    if platform.system() != "Windows":
        return True

    if not os.path.exists(path):
        return True

    path = os.path.normpath(path)

    try:
        current = ctypes.windll.kernel32.GetFileAttributesW(path)

        if current == -1:
            current = 0

        new_attrs = (
            current | attrs_to_add
        ) & ~attrs_to_remove

        if new_attrs == 0:
            new_attrs = _ATTR_NORMAL

        ctypes.windll.kernel32.SetFileAttributesW(
            path,
            new_attrs
        )

        return True

    except Exception as e:

        print(f"[Attrs/ctypes] {path}: {e}")

        try:
            flags = ""

            if attrs_to_add & _ATTR_HIDDEN:
                flags += " +h"

            if attrs_to_add & _ATTR_SYSTEM:
                flags += " +s"

            if attrs_to_remove & _ATTR_HIDDEN:
                flags += " -h"

            if attrs_to_remove & _ATTR_SYSTEM:
                flags += " -s"

            if flags:
                subprocess.run(
                    f'attrib{flags} "{path}"',
                    shell=True,
                    capture_output=True,
                    timeout=10
                )

            return True

        except Exception as e2:
            print(f"[Attrs/attrib] {path}: {e2}")
            return False


def _hide_folder(path: str):
    _set_attrs(
        path,
        attrs_to_add=_ATTR_HIDDEN | _ATTR_SYSTEM
    )


def _hide_file(path: str):
    _set_attrs(
        path,
        attrs_to_add=_ATTR_HIDDEN,
        attrs_to_remove=_ATTR_SYSTEM
    )


def _unhide_file(path: str):
    _set_attrs(
        path,
        attrs_to_add=0,
        attrs_to_remove=_ATTR_HIDDEN | _ATTR_SYSTEM
    )


def _unhide_folder(path: str):
    _set_attrs(
        path,
        attrs_to_add=0,
        attrs_to_remove=_ATTR_HIDDEN | _ATTR_SYSTEM
    )


def _force_release_handles():
    gc.collect()
    time.sleep(0.05)


# ===============================================================
# MANAGED FILE ACCESS
# ===============================================================

@contextmanager
def _managed_file_access():
    """
    Temporarily unhides the AppData folder and its files.

    Files are re-hidden after the operation.
    The folder is hidden and marked as a system folder.
    """

    _unhide_folder(_HIDDEN_DIR)

    if not os.path.exists(_HIDDEN_DIR):
        os.makedirs(_HIDDEN_DIR, exist_ok=True)

    if os.path.exists(_HIDDEN_DIR):

        for fname in os.listdir(_HIDDEN_DIR):

            fpath = os.path.join(
                _HIDDEN_DIR,
                fname
            )

            if os.path.isfile(fpath):
                _unhide_file(fpath)

    time.sleep(0.1)

    try:
        yield _HIDDEN_DIR

    finally:

        _force_release_handles()
        time.sleep(0.1)

        if os.path.exists(_HIDDEN_DIR):

            for fname in os.listdir(_HIDDEN_DIR):

                fpath = os.path.join(
                    _HIDDEN_DIR,
                    fname
                )

                if os.path.isfile(fpath):
                    _hide_file(fpath)

        _hide_folder(_HIDDEN_DIR)


# ===============================================================
# INITIALIZATION
# ===============================================================

def initialize_hidden_storage():
    os.makedirs(_HIDDEN_DIR, exist_ok=True)
    _hide_folder(_HIDDEN_DIR)
    return _HIDDEN_DIR


# ===============================================================
# STYLES
# ===============================================================

_thin = Side(style="thin", color="CCCCCC")

_bdr = Border(
    left=_thin,
    right=_thin,
    top=_thin,
    bottom=_thin
)

_center = Alignment(
    horizontal="center",
    vertical="center"
)

_left = Alignment(
    horizontal="left",
    vertical="center"
)

_right = Alignment(
    horizontal="right",
    vertical="center"
)

_curr_fmt = '₹#,##0.00'

_HDR_FONT = Font(
    name="Arial",
    bold=True,
    color="FFFFFF",
    size=11
)

_HDR_FILL = PatternFill(
    "solid",
    start_color="1F4E79"
)

_ALT_FILL = PatternFill(
    "solid",
    start_color="EBF3FB"
)

_FAST_FILL = PatternFill(
    "solid",
    start_color="FBE5D6"
)

_TOT_FONT = Font(
    name="Arial",
    bold=True,
    color="FFFFFF",
    size=12
)

_TOT_FILL = PatternFill(
    "solid",
    start_color="1F4E79"
)

_SUB_FONT = Font(
    name="Arial",
    bold=True,
    size=10
)

_SUB_FILL = PatternFill(
    "solid",
    start_color="E2EFDA"
)

_DATE_FONT = Font(
    name="Arial",
    bold=True,
    size=11,
    color="FFFFFF"
)

_DATE_FILL = PatternFill(
    "solid",
    start_color="2E75B6"
)

_DSUB_FONT = Font(
    name="Arial",
    bold=True,
    size=10,
    color="1F4E79"
)

_DSUB_FILL = PatternFill(
    "solid",
    start_color="D6E4F0"
)


# ===============================================================
# MERGED CELL UTILITIES
# ===============================================================

def _clear_all_merged_cells(ws):

    ranges = list(ws.merged_cells.ranges)

    for merged_range in ranges:

        try:
            ws.unmerge_cells(str(merged_range))
        except Exception:
            pass

    ws.merged_cells.ranges.clear()


def _safe_delete_rows(ws, start_row, count):

    end_row = start_row + count - 1

    ranges_to_unmerge = []

    for merged_range in list(ws.merged_cells.ranges):

        if (
            merged_range.min_row <= end_row
            and merged_range.max_row >= start_row
        ):
            ranges_to_unmerge.append(str(merged_range))

    for range_str in ranges_to_unmerge:

        try:
            ws.unmerge_cells(range_str)
        except Exception:
            pass

    ws.merged_cells.ranges.clear()

    if count > 0 and start_row <= ws.max_row:
        ws.delete_rows(start_row, count)


def _safe_write_cell(
    ws,
    row,
    col,
    value,
    font=None,
    fill=None,
    alignment=None,
    border=None,
    number_format=None
):

    try:

        cell = ws.cell(
            row=row,
            column=col
        )

        if isinstance(cell, MergedCell):

            for merged_range in ws.merged_cells.ranges:

                if (
                    merged_range.min_row <= row <= merged_range.max_row
                    and
                    merged_range.min_col <= col <= merged_range.max_col
                ):

                    cell = ws.cell(
                        merged_range.min_row,
                        merged_range.min_col
                    )

                    break

        cell.value = value

        if font:
            cell.font = font

        if fill:
            cell.fill = fill

        if alignment:
            cell.alignment = alignment

        if border:
            cell.border = border

        if number_format:
            cell.number_format = number_format

    except Exception as e:
        print(
            f"[CellWrite] Error at row={row} col={col}: {e}"
        )


# ===============================================================
# INVENTORY EXCEL
# ===============================================================

def save_inventory_excel(inventory: dict):

    with _managed_file_access():

        wb = Workbook()
        ws = wb.active
        ws.title = "Inventory"

        ws.merge_cells("A1:E1")

        ws["A1"] = (
            "ABU DHABI FOR MEN — Inventory Database"
        )

        ws["A1"].font = Font(
            name="Arial",
            bold=True,
            size=14,
            color="1F4E79"
        )

        ws["A1"].alignment = _center

        ws.merge_cells("A2:E2")

        ws["A2"] = (
            f"Last Updated: "
            f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        )

        ws["A2"].font = Font(
            name="Arial",
            size=10,
            color="595959"
        )

        ws["A2"].alignment = _center

        ws.append([])

        headers = [
            "#",
            "Item Name",
            "Price (₹)",
            "Stock",
            "Barcode"
        ]

        for col, header in enumerate(headers, 1):

            c = ws.cell(
                row=4,
                column=col,
                value=header
            )

            c.font = _HDR_FONT
            c.fill = _HDR_FILL
            c.alignment = _center
            c.border = _bdr

        for idx, (name, details) in enumerate(
            inventory.items(),
            1
        ):

            row_num = 4 + idx

            row_vals = [
                idx,
                name,
                details["price"],
                details["stock"],
                details.get("barcode") or ""
            ]

            aligns = [
                _center,
                _left,
                _right,
                _center,
                _center
            ]

            fmts = [
                None,
                None,
                _curr_fmt,
                None,
                None
            ]

            use_alt = idx % 2 == 0

            for col, (val, al, fmt) in enumerate(
                zip(row_vals, aligns, fmts),
                1
            ):

                c = ws.cell(
                    row=row_num,
                    column=col
                )

                c.value = val
                c.alignment = al
                c.border = _bdr

                if fmt:
                    c.number_format = fmt

                if use_alt:
                    c.fill = _ALT_FILL

        last = 4 + len(inventory) + 1

        ws.merge_cells(
            f"A{last}:C{last}"
        )

        ws.cell(
            last,
            1,
            f"Total Items: {len(inventory)}"
        ).font = _SUB_FONT

        ws.cell(last, 1).alignment = _left

        total_stock = sum(
            d["stock"] for d in inventory.values()
        )

        c = ws.cell(last, 4, total_stock)

        c.font = _SUB_FONT
        c.fill = _SUB_FILL
        c.alignment = _center

        for col, width in zip(
            "ABCDE",
            [5, 30, 14, 10, 18]
        ):
            ws.column_dimensions[col].width = width

        ws.row_dimensions[1].height = 26
        ws.freeze_panes = "A5"

        wb.save(INVENTORY_FILE)
        wb.close()

        del wb

        _force_release_handles()

    return INVENTORY_FILE


def load_inventory_excel():

    with _managed_file_access():

        if not os.path.exists(INVENTORY_FILE):
            return {}

        wb = load_workbook(
            INVENTORY_FILE,
            data_only=True,
            read_only=True
        )

        ws = wb.active

        inventory = {}

        for row in ws.iter_rows(
            min_row=5,
            values_only=True
        ):

            if not row or len(row) < 4:
                continue

            if (
                row[1]
                and str(row[1]).startswith("Total Items")
            ):
                break

            name = row[1]
            price = row[2]
            stock = row[3]

            barcode = (
                row[4]
                if len(row) > 4
                else ""
            )

            if name:

                inventory[str(name)] = {
                    "price": float(price) if price else 0.0,
                    "stock": int(stock) if stock else 0,
                    "barcode": str(barcode) if barcode else ""
                }

        wb.close()
        del wb

        _force_release_handles()

        return inventory


# ===============================================================
# SALES EXCEL HELPERS
# ===============================================================

def _write_date_separator(ws, row: int, date_str: str):

    _clear_all_merged_cells(ws)

    ws.merge_cells(
        start_row=row,
        start_column=1,
        end_row=row,
        end_column=7
    )

    c = ws.cell(row=row, column=1)

    c.value = f"📅  {date_str}"
    c.font = _DATE_FONT
    c.fill = _DATE_FILL
    c.alignment = _left
    c.border = _bdr

    ws.row_dimensions[row].height = 18


def _write_date_subtotal(
    ws,
    row: int,
    date_str: str,
    subtotal: float
):

    _clear_all_merged_cells(ws)

    ws.merge_cells(
        start_row=row,
        start_column=1,
        end_row=row,
        end_column=5
    )

    c1 = ws.cell(row=row, column=1)

    c1.value = f"Subtotal — {date_str}"
    c1.font = _DSUB_FONT
    c1.fill = _DSUB_FILL
    c1.alignment = _left
    c1.border = _bdr

    c6 = ws.cell(row=row, column=6)

    c6.value = subtotal
    c6.number_format = _curr_fmt
    c6.font = _DSUB_FONT
    c6.fill = _DSUB_FILL
    c6.alignment = _right
    c6.border = _bdr

    c7 = ws.cell(row=row, column=7)

    c7.fill = _DSUB_FILL
    c7.border = _bdr


def _write_grand_total(ws, row: int, grand: float):

    _clear_all_merged_cells(ws)

    ws.merge_cells(
        start_row=row,
        start_column=1,
        end_row=row,
        end_column=5
    )

    c1 = ws.cell(row=row, column=1)

    c1.value = "GRAND TOTAL"
    c1.font = _TOT_FONT
    c1.fill = _TOT_FILL
    c1.alignment = _center
    c1.border = _bdr

    c6 = ws.cell(row=row, column=6)

    c6.value = grand
    c6.number_format = _curr_fmt
    c6.font = _TOT_FONT
    c6.fill = _TOT_FILL
    c6.alignment = _right
    c6.border = _bdr

    c7 = ws.cell(row=row, column=7)

    c7.fill = _TOT_FILL
    c7.border = _bdr


def _write_sales_sheet_header(ws, sheet_name: str):

    _clear_all_merged_cells(ws)

    ws.merge_cells("A1:G1")

    c = ws.cell(row=1, column=1)

    c.value = (
        f"ABU DHABI FOR MEN — Sales Report  |  {sheet_name}"
    )

    c.font = Font(
        name="Arial",
        bold=True,
        size=14,
        color="1F4E79"
    )

    c.alignment = _center

    ws.merge_cells("A2:G2")

    c = ws.cell(row=2, column=1)

    c.value = (
        f"Created: "
        f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    )

    c.font = Font(
        name="Arial",
        size=10,
        color="595959"
    )

    c.alignment = _center

    ws.append([])

    headers = [
        "#",
        "Item Name",
        "Type",
        "Qty",
        "Unit Price (₹)",
        "Total (₹)",
        "Date & Time"
    ]

    for col, header in enumerate(headers, 1):

        c = ws.cell(
            row=4,
            column=col,
            value=header
        )

        c.font = _HDR_FONT
        c.fill = _HDR_FILL
        c.alignment = _center
        c.border = _bdr

    for col, width in zip(
        "ABCDEFG",
        [5, 30, 10, 7, 16, 16, 20]
    ):
        ws.column_dimensions[col].width = width

    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "A5"


# ===============================================================
# SALES REBUILD
# ===============================================================

def rebuild_sales_month(
    ws,
    sheet_name: str,
    rows: list
):

    _clear_all_merged_cells(ws)

    if ws.max_row > 4:
        _safe_delete_rows(
            ws,
            5,
            ws.max_row - 4
        )

    if not rows:
        return

    groups = OrderedDict()

    for row in rows:

        dt_str = row[4] or ""

        date_key = (
            dt_str[:10]
            if len(dt_str) >= 10
            else "Unknown"
        )

        groups.setdefault(
            date_key,
            []
        ).append(row)

    current_row = 5
    grand_total = 0.0
    global_sno = 1

    for date_key, date_rows in groups.items():

        _write_date_separator(
            ws,
            current_row,
            date_key
        )

        current_row += 1

        date_subtotal = 0.0
        local_sno = 1

        for (
            name,
            qty,
            price,
            total,
            dt_str,
            billing_type
        ) in date_rows:

            use_alt = local_sno % 2 == 0

            stripe = (
                _FAST_FILL
                if billing_type == "FAST"
                else (_ALT_FILL if use_alt else None)
            )

            label = (
                "Fast"
                if billing_type == "FAST"
                else "Regular"
            )

            row_vals = [
                global_sno,
                name,
                label,
                qty,
                price,
                total,
                dt_str
            ]

            aligns = [
                _center,
                _left,
                _center,
                _center,
                _right,
                _right,
                _center
            ]

            fmts = [
                None,
                None,
                None,
                None,
                _curr_fmt,
                _curr_fmt,
                None
            ]

            for col, (val, al, fmt) in enumerate(
                zip(row_vals, aligns, fmts),
                1
            ):

                _safe_write_cell(
                    ws,
                    current_row,
                    col,
                    val,
                    alignment=al,
                    border=_bdr,
                    number_format=fmt,
                    fill=stripe
                )

            date_subtotal += (
                total
                if isinstance(total, (int, float))
                else 0
            )

            current_row += 1
            global_sno += 1
            local_sno += 1

        _write_date_subtotal(
            ws,
            current_row,
            date_key,
            date_subtotal
        )

        grand_total += date_subtotal
        current_row += 1

    _write_grand_total(
        ws,
        current_row,
        grand_total
    )


# ===============================================================
# SALES APPEND
# ===============================================================

def _read_cell_value(ws, row: int, col: int):

    try:

        cell = ws.cell(row, col)

        if isinstance(cell, MergedCell):

            for merged_range in ws.merged_cells.ranges:

                if (
                    merged_range.min_row <= row <= merged_range.max_row
                    and
                    merged_range.min_col <= col <= merged_range.max_col
                ):

                    return ws.cell(
                        merged_range.min_row,
                        merged_range.min_col
                    ).value

            return None

        return cell.value

    except Exception:
        return None


def append_sale_to_excel(
    item_name: str,
    quantity: int,
    price: float,
    total: float,
    billing_type: str
):

    with _managed_file_access():

        sheet_name = datetime.now().strftime("%Y-%m")

        now_str = datetime.now().strftime(
            "%Y-%m-%d %H:%M:%S"
        )

        if os.path.exists(SALES_FILE):
            wb = load_workbook(
                SALES_FILE,
                data_only=False
            )
        else:
            wb = Workbook()

        if (
            "Sheet" in wb.sheetnames
            and len(wb.sheetnames) == 1
        ):
            wb.remove(wb["Sheet"])

        if sheet_name not in wb.sheetnames:

            ws = wb.create_sheet(
                title=sheet_name
            )

            _write_sales_sheet_header(
                ws,
                sheet_name
            )

            wb._sheets.sort(
                key=lambda s: s.title,
                reverse=True
            )

        else:
            ws = wb[sheet_name]

        rows = []

        for r in range(5, ws.max_row + 1):

            sno_val = _read_cell_value(ws, r, 1)
            name_val = _read_cell_value(ws, r, 2)

            if not name_val:
                continue

            if str(name_val).startswith(
                ("Subtotal", "GRAND TOTAL", "📅")
            ):
                continue

            if not isinstance(sno_val, (int, float)):
                continue

            label = _read_cell_value(ws, r, 3) or "Regular"
            qty = _read_cell_value(ws, r, 4)
            unit_price = _read_cell_value(ws, r, 5)
            total_val = _read_cell_value(ws, r, 6)
            dt_str = _read_cell_value(ws, r, 7)

            bill_type = (
                "FAST"
                if str(label).strip().lower() == "fast"
                else "REGULAR"
            )

            rows.append(
                (
                    name_val,
                    qty,
                    unit_price,
                    total_val,
                    dt_str,
                    bill_type
                )
            )

        rows.append(
            (
                item_name,
                quantity,
                price,
                total,
                now_str,
                billing_type
            )
        )

        rebuild_sales_month(
            ws,
            sheet_name,
            rows
        )

        wb.save(SALES_FILE)
        wb.close()

        del wb

        _force_release_handles()

    return SALES_FILE


# ===============================================================
# FULL MONTH REBUILD
# ===============================================================

def rebuild_sales_month_full(
    month_str: str,
    rows: list
):

    with _managed_file_access():

        if os.path.exists(SALES_FILE):
            wb = load_workbook(
                SALES_FILE,
                data_only=False
            )
        else:
            wb = Workbook()

        if (
            "Sheet" in wb.sheetnames
            and len(wb.sheetnames) == 1
        ):
            wb.remove(wb["Sheet"])

        if month_str in wb.sheetnames:
            del wb[month_str]

        ws = wb.create_sheet(
            title=month_str
        )

        _write_sales_sheet_header(
            ws,
            month_str
        )

        rebuild_sales_month(
            ws,
            month_str,
            rows
        )

        wb._sheets.sort(
            key=lambda s: s.title,
            reverse=True
        )

        wb.save(SALES_FILE)
        wb.close()

        del wb

        _force_release_handles()

    return SALES_FILE


# ===============================================================
# LICENSE FILE
# ===============================================================

def ensure_license():
    """
    Ensure the legacy license file exists in AppData.
    """

    with _managed_file_access():

        if not os.path.exists(LICENSE_FILE):

            with open(
                LICENSE_FILE,
                "w",
                encoding="utf-8"
            ) as f:

                f.write("LICENSE DATA")

            _hide_file(LICENSE_FILE)
