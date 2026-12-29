"""TMM Flag Summary Report - Python port of the VBA macro in TMM_Flag_Macro_Code.txt.

Usage: python tmm_flag_report.py
The history log and Excel export require openpyxl (pip install openpyxl).
"""
import csv
import html
import os
import re
import tkinter as tk
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP, ROUND_UP
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

IMPORT_SHEET = "Import_TMM_Flags_from_DOTS"
CALC_SHEET = "TMM_Calculations_Temp"
REPORT_SHEET = "TMM_Flag_Summary_Report"

# Source columns E:K, Y, AI, AK:AM (0-based) and the filter column L.
SOURCE_COLUMNS = [4, 5, 6, 7, 8, 9, 10, 24, 34, 36, 37, 38]
FILTER_COLUMN = 11
FILTER_VALUE = "1"

ERR = "#VALUE!"
NUMBER_RE = re.compile(r"^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$")

MEAN_UNSCALED = {"exhaustpress", "cc3h2o2flow", "cc3diwflow", "cc3conc1"}
WARNING_UNSCALED = {"exhaustpress", "cc3h2o2flow", "cc3diwflow"}

LEGEND = [
    (">2 Week Flag", "FF0000", "FFFFFF"),
    ("2 Week Flag", "FFFF00", None),
    ("New Flag", None, None),
    ("Flag Addressed", "99CC00", None),
]
HEADER_FILL = "0066CC"
HEADER_FONT = "FFFFFF"

OVER_TWO_WEEKS, ONE_TO_TWO_WEEKS, NEW_FLAG, ADDRESSED = (entry[0] for entry in LEGEND)
STATUS_COLORS = {text: (fill_color, font_color) for text, fill_color, font_color in LEGEND}

HISTORY_FILE = "TMM_Flag_History_Log.xlsx"
ACTIVE_SHEET = "Active"
ARCHIVED_SHEET = "Archived"
# CSV column headers that identify a flag, and the header holding its collection date.
KEY_COLUMNS = ["Entity", "Collection Name", "Context Group", "Window", "Variable", "Statistic"]
DATE_COLUMN = "Collection Date"
DAYS_COLUMN = "Days Flagging"
ACTIVE_COLUMNS = KEY_COLUMNS + [DATE_COLUMN, "First Logged", "Last Seen", DAYS_COLUMN, "Status"]
ARCHIVED_COLUMNS = ACTIVE_COLUMNS + ["Archived On"]
DATE_FORMATS = [
    "%m/%d/%Y %H:%M:%S", "%m/%d/%Y %H:%M", "%m/%d/%Y", "%m/%d/%Y %I:%M:%S %p", "%m/%d/%Y %I:%M %p",
    "%m/%d/%y %H:%M", "%m/%d/%y", "%d-%b-%Y %H:%M:%S", "%d-%b-%Y", "%d-%b-%y", "%Y/%m/%d",
]


class MacroError(Exception):
    pass


# ---------------------------------------------------------------------------
# Excel-like value helpers
# ---------------------------------------------------------------------------

def parse_cell(text):
    """Convert CSV text to a cell value the way Excel does (number, text or blank)."""
    if text == "":
        return None
    stripped = text.strip()
    if NUMBER_RE.match(stripped):
        return float(stripped)
    return text


def fmt(value):
    """Text of a cell value in Excel's General format."""
    if value is None:
        return ""
    if isinstance(value, float):
        if value == int(value) and abs(value) < 1e15:
            return str(int(value))
        return "%.15g" % value
    return str(value)


def num(value):
    """Numeric coercion used by Excel arithmetic; raises ValueError for #VALUE!."""
    if value is None:
        return 0.0
    if isinstance(value, float):
        return value
    raise ValueError(value)


def less_than_zero(value):
    if value == ERR:
        raise ValueError(value)
    return isinstance(value, float) and value < 0


def xl_round(value, digits, mode=ROUND_HALF_UP):
    """ROUND / ROUNDUP / ROUNDDOWN on a value normalised to 15 significant digits."""
    quantum = Decimal(1).scaleb(-digits)
    return float(Decimal("%.15g" % value).quantize(quantum, rounding=mode))


def is_name(value, names):
    return isinstance(value, str) and value.lower() in names


def sort_key(value):
    """Excel ascending order: numbers, then text (case-insensitive), blanks last."""
    if value is None:
        return (2, 0.0, "")
    if isinstance(value, float):
        return (0, value, "")
    return (1, 0.0, str(value).lower())


def cell(row, index):
    if index < 0:
        raise MacroError("A formula refers to a column left of column A; "
                         "the input layout does not match what the macro expects.")
    return row[index] if index < len(row) else None


def put(row, index, value):
    if index >= len(row):
        row.extend([None] * (index + 1 - len(row)))
    row[index] = value


# ---------------------------------------------------------------------------
# Macro logic
# ---------------------------------------------------------------------------

def read_csv(path):
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            with open(path, newline="", encoding=encoding) as handle:
                return [[parse_cell(text) for text in row] for row in csv.reader(handle)]
        except UnicodeDecodeError:
            continue
    raise MacroError("Unable to decode the CSV file.")


def find_header(header, text, after):
    """Cells.Find on the header row, searching by column after the given column."""
    count = len(header)
    order = list(range(after + 1, count)) + list(range(0, min(after + 1, count)))
    for index in order:
        if text.lower() in fmt(header[index]).lower():
            return index
    raise MacroError('Column header containing "%s" was not found.' % text)


def fill(grid, column, formula):
    for row in grid[1:]:
        try:
            value = formula(row)
        except ValueError:
            value = ERR
        put(row, column, value)


def build_calculations(import_rows, log):
    """Port of Sub TMM_Calculations_Temp.

    Returns the calculation sheet as a grid and the import row behind each data row.
    """
    if not import_rows:
        raise MacroError("The CSV file is empty.")

    data = import_rows[1:]
    kept = [row for row in data if fmt(cell(row, FILTER_COLUMN)).strip() == FILTER_VALUE]
    log("Filter column L = %s: kept %d of %d data rows." % (FILTER_VALUE, len(kept), len(data)))

    grid = [[cell(row, index) for index in SOURCE_COLUMNS] for row in [import_rows[0]] + kept]
    origin = {id(target): source for target, source in zip(grid, [import_rows[0]] + kept)}

    # table_rows: last row with a value in column A.
    last = max((i for i, row in enumerate(grid) if row[0] is not None), default=0)
    if last + 1 < len(grid):
        log("Dropped %d trailing row(s) with a blank first column." % (len(grid) - last - 1))
    grid = grid[:last + 1]
    if len(grid) < 2:
        log("No data rows to process.")

    grid[1:] = sorted(grid[1:], key=lambda row: (sort_key(row[0]), sort_key(row[2])))
    log("Sorted by columns A and C (ascending).")

    header = grid[0]
    set_range = max((i for i, value in enumerate(header) if value is not None), default=0)

    def insert_column(index):
        nonlocal set_range
        for row in grid:
            if len(row) < index:
                row.extend([None] * (index - len(row)))
            row.insert(index, None)
        if index <= set_range:
            set_range += 1

    insert_column(1)
    header[1] = "Chamber"

    def chamber(row):
        value = cell(row, 2)
        if value is None or value == "":
            return ""
        text = fmt(value)
        return text[-4:] if len(text) == 11 else text[-5:]

    fill(grid, 1, chamber)
    active = 1

    def add_scaled_column(find_text, temp_name, new_name, param_offset, formula):
        nonlocal active
        found = find_header(header, find_text, active)
        header[found] = temp_name
        column = found + 1
        insert_column(column)
        header[column] = new_name
        fill(grid, column, lambda row: formula(cell(row, column - param_offset), cell(row, column - 1)))
        active = column
        log('"%s" found in column %d; added "%s".' % (find_text, found + 1, new_name))

    def mean(param, value):
        if is_name(param, MEAN_UNSCALED):
            return xl_round(num(value), 1)
        return xl_round(num(value) / 10, 1)

    def warning(param, value):
        if is_name(param, WARNING_UNSCALED):
            return 0.0 if value is None else value
        return num(value) / 10

    add_scaled_column("Fleet Screened Mean", "FSM_Temp", "Fleet Mean", 3, mean)
    add_scaled_column("Tool Screened Mean", "TSM_Temp", "Tool Mean", 5, mean)
    add_scaled_column("Lower Warning", "LW_Temp", "Lower Warning", 7, warning)
    add_scaled_column("Upper Warning", "UW_Temp", "Upper Warning", 9, warning)

    low = set_range + 1
    put(header, low, "TMM1 Low")
    fill(grid, low, lambda row: xl_round(
        -1.5 * (num(cell(row, low - 2)) - num(cell(row, low - 4))) / 6 + num(cell(row, low - 8)),
        2, ROUND_UP))

    high = set_range + 2
    put(header, high, "TMM1 High")
    fill(grid, high, lambda row: xl_round(
        1.5 * (num(cell(row, high - 3)) - num(cell(row, high - 5))) / 6 + num(cell(row, high - 9)),
        2, ROUND_DOWN))

    limit = set_range + 3
    put(header, limit, "Tool Parameter Limit")

    def tool_limit(row):
        chosen = cell(row, limit - 2) if less_than_zero(cell(row, limit - 3)) else cell(row, limit - 1)
        return 0.0 if chosen is None else chosen

    fill(grid, limit, tool_limit)

    put(header, set_range + 4, "Test")
    for row in grid[1:]:
        name = fmt(cell(row, 6))
        if "Temp" in name:
            unit = "C"
        elif name == "ExhaustPress":
            unit = "kPa"
        elif name[-4:] == "Conc":
            unit = "ppm"
        else:
            unit = "mL/min"
        put(row, 20, unit)

    flag = set_range + 5
    put(header, flag, "Flag Elimination")

    def flag_elimination(row):
        subject, target, unit = cell(row, flag - 14), cell(row, flag - 2), cell(row, flag - 1)
        direction = "ABOVE " if less_than_zero(cell(row, flag - 5)) else "BELOW "
        if ERR in (subject, target, unit):
            raise ValueError(ERR)
        return fmt(subject) + " needs to be " + direction + fmt(target) + fmt(unit)

    fill(grid, flag, flag_elimination)

    width = max(len(row) for row in grid)
    for row in grid:
        row.extend([None] * (width - len(row)))

    errors = sum(1 for row in grid[1:] for value in row if value == ERR)
    if errors:
        log("Warning: %d cell(s) evaluated to %s (non-numeric input)." % (errors, ERR))
    return grid, [origin[id(row)] for row in grid[1:]]


def build_report(calc_grid, log):
    """Port of the data layout in Sub TMM_Flag_Report_Build. Returns (header, rows) for B:L."""
    rows = [[None] + list(row) + [None] * 52 for row in calc_grid]

    # Range("B:C,F:F,J:J,L:L,N:R,U:V").Delete
    deleted = {1, 2, 5, 9, 11, 13, 14, 15, 16, 17, 20, 21}
    rows = [[value for index, value in enumerate(row) if index not in deleted] for row in rows]

    for row in rows:
        row[8:8] = [None, None]          # Range("I:J").EntireColumn.Insert
        row[8], row[12] = row[12], None  # Range("M:M").Cut Range("I:I")

    rows[0][9] = "ECD / NOTES"
    rows[0][10] = "TMM Lower Limit"
    rows[0][11] = "TMM Upper Limit"

    table = [row[1:12] for row in rows]
    log("Report built: %d row(s), %d column(s)." % (len(table) - 1, len(table[0])))
    return table[0], table[1:]


# ---------------------------------------------------------------------------
# History log
# ---------------------------------------------------------------------------

def require_openpyxl():
    try:
        import openpyxl
    except ImportError:
        raise MacroError("The history log requires openpyxl. Install it with: pip install openpyxl")
    return openpyxl


def normalize(value):
    return re.sub(r"[^a-z0-9]", "", fmt(value).lower())


def find_source_column(header, name):
    """Index of the CSV column whose header matches name (ignoring case, spaces and punctuation)."""
    target = normalize(name)
    names = [normalize(value) for value in header]
    matches = ([i for i, text in enumerate(names) if text == target][:1]
               or [i for i, text in enumerate(names) if target in text])
    if len(matches) == 1:
        return matches[0]
    if matches:
        raise MacroError('More than one CSV column header contains "%s": %s.'
                         % (name, ", ".join(fmt(header[i]) for i in matches)))
    raise MacroError('CSV column "%s" (needed for the history log) was not found.' % name)


def parse_date(value):
    """Date from a CSV or workbook value, or None when it cannot be read as a date."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if 20000 <= value < 80000:  # Excel serial date
            return (datetime(1899, 12, 30) + timedelta(days=int(value))).date()
        value = fmt(float(value))
    text = "" if value is None else str(value).strip()
    if not text:
        return None
    try:
        return datetime.fromisoformat(text).date()
    except ValueError:
        pass
    for pattern in DATE_FORMATS:
        try:
            return datetime.strptime(text, pattern).date()
        except ValueError:
            continue
    return None


def key_text(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return fmt(float(value))
    return "" if value is None else str(value).strip()


def history_text(value):
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date):
        return value.isoformat()
    return key_text(value)


def history_key(row):
    return tuple(key_text(row.get(name)) for name in KEY_COLUMNS)


def flag_status(days):
    if days is not None and days >= 14:
        return OVER_TWO_WEEKS
    if days is not None and days >= 7:
        return ONE_TO_TWO_WEEKS
    return NEW_FLAG


def load_history(path, log):
    """Read the Active and Archived tabs of the history log, creating the file if needed."""
    openpyxl = require_openpyxl()
    exists = os.path.exists(path)
    if exists:
        book = openpyxl.load_workbook(path)
        log("History log found: %s" % path)
    else:
        book = openpyxl.Workbook()
        book.remove(book.active)
    history = {"book": book}
    for sheet_name, columns in ((ACTIVE_SHEET, ACTIVE_COLUMNS), (ARCHIVED_SHEET, ARCHIVED_COLUMNS)):
        rows = []
        values = list(book[sheet_name].iter_rows(values_only=True)) if sheet_name in book.sheetnames else []
        if values:
            names = ["" if value is None else str(value).strip() for value in values[0]]
            missing = [name for name in KEY_COLUMNS if name not in names]
            if missing:
                raise MacroError('History log tab "%s" is missing column(s): %s.'
                                 % (sheet_name, ", ".join(missing)))
            columns = columns + [name for name in names if name and name not in columns]
            for line in values[1:]:
                if any(value is not None for value in line):
                    row = {}
                    for name, value in zip(names, line):
                        if isinstance(value, datetime) and value == datetime.combine(value.date(), datetime.min.time()):
                            value = value.date()
                        if name:
                            row[name] = value
                    rows.append(row)
        history[sheet_name] = {"columns": columns, "rows": rows}
    if not exists:
        save_history(path, history)
        log("History log not found; created %s" % path)
    return history


def save_history(path, history):
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    book = history["book"]
    for index, sheet_name in enumerate((ACTIVE_SHEET, ARCHIVED_SHEET)):
        if sheet_name in book.sheetnames:
            del book[sheet_name]
        sheet = book.create_sheet(sheet_name, index)
        columns = history[sheet_name]["columns"]
        widths = [len(name) for name in columns]
        sheet.append(columns)
        for item in sheet[1]:
            item.font = Font(bold=True, color=HEADER_FONT)
            item.fill = PatternFill("solid", start_color=HEADER_FILL, end_color=HEADER_FILL)
        for row in history[sheet_name]["rows"]:
            values = [row.get(name) for name in columns]
            sheet.append(values)
            widths = [max(width, len(history_text(value))) for width, value in zip(widths, values)]
            fill_color, font_color = STATUS_COLORS.get(row.get("Status"), (None, None))
            if fill_color:
                for item in sheet[sheet.max_row]:
                    item.fill = PatternFill("solid", start_color=fill_color, end_color=fill_color)
                    if font_color:
                        item.font = Font(color=font_color)
        for column, width in enumerate(widths, start=1):
            sheet.column_dimensions[get_column_letter(column)].width = width + 2
    folder = os.path.dirname(path)
    if folder:
        os.makedirs(folder, exist_ok=True)
    try:
        book.save(path)
    except PermissionError:
        raise MacroError("Cannot write the history log (%s). Close it in Excel and run again." % path)


def extract_flags(header, sources, log):
    """Key values and collection date of each processed flag, read from its import row."""
    columns = [find_source_column(header, name) for name in KEY_COLUMNS]
    date_column = find_source_column(header, DATE_COLUMN)
    flags = [([cell(source, index) for index in columns], parse_date(cell(source, date_column)))
             for source in sources]
    undated = sum(1 for _, collected in flags if collected is None)
    if undated:
        log("Warning: %d flag(s) have a blank or unreadable %s; %s left blank."
            % (undated, DATE_COLUMN, DAYS_COLUMN))
    return flags


def update_history(history, flags, today, log):
    """Update the Active tab from the processed flags and archive flags that are gone.

    Returns the Active row of each flag, in the same order as flags.
    """
    active = {}
    for row in history[ACTIVE_SHEET]["rows"]:
        active.setdefault(history_key(row), row)
    current = {}
    tracked = []
    added = 0
    for values, collected in flags:
        key = tuple(key_text(value) for value in values)
        row = current.get(key)
        if row is None:
            row = active.get(key)
            if row is None:
                row = dict(zip(KEY_COLUMNS, values))
                row["First Logged"] = today
                added += 1
            row["Last Seen"] = today
            current[key] = row
        dates = [value for value in (parse_date(row.get(DATE_COLUMN)), collected) if value]
        row[DATE_COLUMN] = min(dates) if dates else None
        tracked.append(row)
    for row in current.values():
        days = (today - row[DATE_COLUMN]).days if row[DATE_COLUMN] else None
        row[DAYS_COLUMN] = days
        row["Status"] = flag_status(days)
    archived = [row for key, row in active.items() if key not in current]
    for row in archived:
        row["Status"] = ADDRESSED
        row["Archived On"] = today
    history[ACTIVE_SHEET]["rows"] = list(current.values())
    history[ARCHIVED_SHEET]["rows"].extend(archived)
    log("History log: %d active flag(s) (%d new), %d archived this run."
        % (len(current), added, len(archived)))
    return tracked


def run_macro(path, history_path, log, today=None):
    """Port of Sub TMM_Flag_Summary_Report, followed by the history log update."""
    today = today or date.today()
    history = load_history(history_path, log)
    log("Reading %s" % path)
    import_rows = read_csv(path)
    log("Imported %d row(s) including header." % len(import_rows))
    calc_grid, sources = build_calculations(import_rows, log)
    header, rows = build_report(calc_grid, log)

    tracked = update_history(history, extract_flags(import_rows[0], sources, log), today, log)
    header.append(DAYS_COLUMN)
    for row, entry in zip(rows, tracked):
        days = entry[DAYS_COLUMN]
        row.append(None if days is None else float(days))
    save_history(history_path, history)
    log("History log saved: %s" % history_path)
    return {"import": import_rows, "calc": calc_grid, "header": header, "rows": rows,
            "statuses": [entry["Status"] for entry in tracked], "history": history}


# ---------------------------------------------------------------------------
# Exports
# ---------------------------------------------------------------------------

def export_csv(path, result):
    with open(path, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow([fmt(value) for value in result["header"]])
        for row in result["rows"]:
            writer.writerow([fmt(value) for value in row])


def export_html(path, result):
    esc = html.escape
    parts = [
        "<!DOCTYPE html>", '<html lang="en">', "<head>", '<meta charset="utf-8">',
        "<title>%s</title>" % REPORT_SHEET,
        "<style>",
        "body{font-family:Calibri,Arial,sans-serif;font-size:11pt;}",
        "table{border-collapse:collapse;margin-bottom:1em;}",
        "td,th{border:1px solid #000;padding:2px 6px;}",
        ".legend td{text-align:center;}",
        ".report td,.report th{font-weight:bold;}",
        ".report th{background:#%s;color:#%s;text-align:center;}" % (HEADER_FILL, HEADER_FONT),
        "</style>", "</head>", "<body>", '<table class="legend">',
    ]
    for text, fill_color, font_color in LEGEND:
        style = ""
        if fill_color:
            style += "background:#%s;" % fill_color
        if font_color:
            style += "color:#%s;" % font_color
        parts.append('<tr><td style="%s">%s</td></tr>' % (style, esc(text)))
    parts.append("</table>")
    parts.append('<table class="report">')
    parts.append("<tr>%s</tr>" % "".join("<th>%s</th>" % esc(fmt(v)) for v in result["header"]))
    for row, status in zip(result["rows"], result["statuses"]):
        fill_color, font_color = STATUS_COLORS.get(status, (None, None))
        style = ""
        if fill_color:
            style += "background:#%s;" % fill_color
        if font_color:
            style += "color:#%s;" % font_color
        parts.append('<tr style="%s">%s</tr>'
                     % (style, "".join("<td>%s</td>" % esc(fmt(v)) for v in row)))
    parts += ["</table>", "</body>", "</html>"]
    with open(path, "w", encoding="utf-8") as handle:
        handle.write("\n".join(parts))


def export_excel(path, result):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        raise MacroError("Excel export requires openpyxl. Install it with: pip install openpyxl")

    def write_grid(sheet, grid, first_row=1, first_column=1):
        for r, row in enumerate(grid):
            for c, value in enumerate(row):
                if value is not None:
                    sheet.cell(row=first_row + r, column=first_column + c, value=value)

    def autofit(sheet):
        widths = {}
        for row in sheet.iter_rows():
            for item in row:
                if item.value is not None:
                    value = float(item.value) if isinstance(item.value, (int, float)) else item.value
                    widths[item.column] = max(widths.get(item.column, 0), len(fmt(value)))
        for column, width in widths.items():
            sheet.column_dimensions[get_column_letter(column)].width = width + 2
        return widths

    book = Workbook()
    import_sheet = book.active
    import_sheet.title = IMPORT_SHEET
    write_grid(import_sheet, result["import"])

    calc_sheet = book.create_sheet(CALC_SHEET)
    write_grid(calc_sheet, result["calc"])
    autofit(calc_sheet)

    report = book.create_sheet(REPORT_SHEET)
    table = [result["header"]] + result["rows"]
    write_grid(report, table, first_row=6, first_column=2)

    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center")

    styles = [(None, None)] + [STATUS_COLORS.get(status, (None, None)) for status in result["statuses"]]
    for r, (fill_color, font_color) in enumerate(styles, start=6):
        for c in range(2, 2 + len(result["header"])):
            item = report.cell(row=r, column=c)
            item.font = Font(bold=True, color=font_color)
            item.border = border
            if fill_color:
                item.fill = PatternFill("solid", start_color=fill_color, end_color=fill_color)

    for offset, (text, fill_color, font_color) in enumerate(LEGEND):
        item = report.cell(row=1 + offset, column=2, value=text)
        item.alignment = center
        item.border = border
        if fill_color:
            item.fill = PatternFill("solid", start_color=fill_color, end_color=fill_color)
        if font_color:
            item.font = Font(color=font_color)

    widths = autofit(report)
    report.column_dimensions["J"].width = (widths.get(10, 8) + 2) * 6

    for c in range(2, 2 + len(result["header"])):
        item = report.cell(row=6, column=c)
        item.alignment = center
        item.fill = PatternFill("solid", start_color=HEADER_FILL, end_color=HEADER_FILL)
        item.font = Font(bold=True, color=HEADER_FONT)

    book.active = book.index(report)
    book.save(path)


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("TMM Flag Summary Report")
        self.geometry("1100x650")
        self.result = None
        self.path = tk.StringVar()
        self.history_path = tk.StringVar(
            value=os.path.join(os.path.dirname(os.path.abspath(__file__)), HISTORY_FILE))
        self.status = tk.StringVar(value="Select a CSV file and click Run.")

        top = ttk.Frame(self, padding=8)
        top.pack(fill="x")
        top.columnconfigure(1, weight=1)
        ttk.Label(top, text="CSV file:").grid(row=0, column=0, sticky="w")
        ttk.Entry(top, textvariable=self.path).grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Button(top, text="Browse...", command=self.browse).grid(row=0, column=2)
        ttk.Button(top, text="Run", command=self.run).grid(row=0, column=3, padx=(6, 0))
        ttk.Label(top, text="History log:").grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Entry(top, textvariable=self.history_path).grid(row=1, column=1, sticky="ew", padx=6, pady=(6, 0))
        ttk.Button(top, text="Browse...", command=self.browse_history).grid(row=1, column=2, pady=(6, 0))

        self.tabs = ttk.Notebook(self)
        self.tabs.pack(fill="both", expand=True, padx=8)
        self.report_tree = self.add_table_tab("Report Preview")
        self.calc_tree = self.add_table_tab("Calculations")
        history_tabs = ttk.Notebook(self.tabs)
        self.tabs.add(history_tabs, text="History Log")
        self.history_trees = {name: self.add_table_tab(name, history_tabs)
                              for name in (ACTIVE_SHEET, ARCHIVED_SHEET)}
        self.log_box = ScrolledText(self.tabs, state="disabled", wrap="word")
        self.tabs.add(self.log_box, text="Log")

        bottom = ttk.Frame(self, padding=8)
        bottom.pack(fill="x")
        self.export_buttons = [
            ttk.Button(bottom, text="Export CSV", state="disabled",
                       command=lambda: self.export("CSV", ".csv", export_csv)),
            ttk.Button(bottom, text="Export Excel", state="disabled",
                       command=lambda: self.export("Excel", ".xlsx", export_excel)),
            ttk.Button(bottom, text="Export HTML", state="disabled",
                       command=lambda: self.export("HTML", ".html", export_html)),
        ]
        for button in self.export_buttons:
            button.pack(side="left", padx=(0, 6))
        ttk.Label(bottom, textvariable=self.status).pack(side="right")

    def add_table_tab(self, title, notebook=None):
        notebook = notebook or self.tabs
        frame = ttk.Frame(notebook)
        tree = ttk.Treeview(frame, show="headings")
        vertical = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        horizontal = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        notebook.add(frame, text=title)
        return tree

    def log(self, message):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", "[%s] %s\n" % (datetime.now().strftime("%H:%M:%S"), message))
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def fill_tree(self, tree, header, rows, statuses=None):
        tree.delete(*tree.get_children())
        for text, fill_color, font_color in LEGEND:
            if fill_color:
                tree.tag_configure(text, background="#" + fill_color,
                                   foreground="#" + (font_color or "000000"))
        columns = ["c%d" % index for index in range(len(header))]
        tree.configure(columns=columns)
        for column, title in zip(columns, header):
            text = fmt(title)
            longest = max([len(text)] + [len(fmt(row[int(column[1:])])) for row in rows[:200]])
            tree.heading(column, text=text)
            tree.column(column, width=min(max(longest * 8 + 20, 80), 400), stretch=False, anchor="w")
        for index, row in enumerate(rows):
            tags = (statuses[index],) if statuses and statuses[index] else ()
            tree.insert("", "end", values=[fmt(value) for value in row], tags=tags)

    def fill_history(self, history):
        for name, tree in self.history_trees.items():
            columns = history[name]["columns"]
            rows = history[name]["rows"]
            self.fill_tree(tree, columns,
                           [[history_text(row.get(column)) for column in columns] for row in rows],
                           [row.get("Status") for row in rows])

    def browse(self):
        path = filedialog.askopenfilename(
            title="Select CSV file", filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if path:
            self.path.set(path)

    def browse_history(self):
        path = filedialog.asksaveasfilename(
            title="Select or create history log", defaultextension=".xlsx", confirmoverwrite=False,
            initialfile=HISTORY_FILE, filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.history_path.set(path)

    def run(self):
        path = self.path.get().strip()
        if not path:
            messagebox.showwarning("TMM Flag Summary Report", "Select a CSV file first.")
            return
        history_path = self.history_path.get().strip()
        if not history_path:
            messagebox.showwarning("TMM Flag Summary Report", "Select a history log file first.")
            return
        try:
            self.result = run_macro(path, history_path, self.log)
        except (MacroError, OSError, csv.Error) as error:
            self.result = None
            self.log("ERROR: %s" % error)
            self.status.set("Run failed. See log.")
            self.tabs.select(self.log_box)
            for button in self.export_buttons:
                button.configure(state="disabled")
            messagebox.showerror("TMM Flag Summary Report", str(error))
            return
        self.fill_tree(self.report_tree, self.result["header"], self.result["rows"], self.result["statuses"])
        self.fill_history(self.result["history"])
        self.fill_tree(self.calc_tree, self.result["calc"][0], self.result["calc"][1:])
        for button in self.export_buttons:
            button.configure(state="normal")
        self.tabs.select(0)
        self.status.set("%d report row(s)." % len(self.result["rows"]))
        self.log("Run complete.")

    def export(self, label, extension, exporter):
        path = filedialog.asksaveasfilename(
            title="Export %s" % label, defaultextension=extension,
            initialfile=REPORT_SHEET + extension,
            filetypes=[("%s files" % label, "*" + extension)])
        if not path:
            return
        try:
            exporter(path, self.result)
        except (MacroError, OSError) as error:
            self.log("ERROR: %s export failed: %s" % (label, error))
            messagebox.showerror("TMM Flag Summary Report", str(error))
            return
        self.log("Exported %s: %s" % (label, path))
        self.status.set("Exported %s." % label)


if __name__ == "__main__":
    App().mainloop()
