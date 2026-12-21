import csv
import math
import re
import time
import os

from datetime import datetime
import tkinter as tk
from tkinter import filedialog
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name, xl_cell_to_rowcol
from xlsxwriter.utility import xl_rowcol_to_cell



def read_csv(path):
    """Return (header, rows). Rows are lists of converted values."""
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        header = next(reader)
        while 'ECU' in header[0]:
            print('header = ',header)
            header = next(reader)
        rows = [[convert(v) for v in row] for row in reader if any(v.strip() for v in row)]
    return header, rows


def convert(text):
    """CSV text -> int, float, or str. Empty cells and nan/inf become None."""
    text = text.strip()
    if text == "":
        return None
    try:
        return int(text)
    except ValueError:
        pass
    try:
        x = float(text)
        return x if math.isfinite(x) else None
    except ValueError:
        return text



def add_formula(ws, positions, name, formula, first_row, n_rows, fmt=None):
    col = positions[name]

    def resolve(excel_row):
        def sub(m):
            ref = m.group(1)
            if ref not in positions:
                raise KeyError(f"formula '{name}': column '{ref}' not found")
            return f"{xl_col_to_name(positions[ref])}{excel_row}"
        return re.sub(r"\[([^\]]+)\]", sub, formula)

    #ws.write_formula(f'{xl_col_to_name(col)}:{xl_col_to_name(col)}')
    for i in range(n_rows):
        ws.write_formula(first_row + i, col, resolve(first_row + i + 1), fmt)


def write_value(ws, r, c, v):
    if v is None:
        return
    if isinstance(v, (int, float)):
        ws.write_number(r, c, v)
    else:
        ws.write_string(r, c, str(v))     # CSV text is never treated as a formula


def highlight(ws, wb, positions, name, color, lrows, HEADER_ROW):
    if name in positions:
        c = positions[name]
        #ws.write
        ws.conditional_format(HEADER_ROW - 1, c, lrows, c, {
            "type": "formula", "criteria": "=TRUE",
            "format": wb.add_format({"bg_color": color})})

def unique_path(path):
    base, ext = os.path.splitext(path)
    path = f"{base}.xlsx"
    n = 1
    while os.path.isfile(path):
        path = f"{base} ({n}).xlsx"
        n += 1
    return path

def cell_str(c, row=1):
    return xl_rowcol_to_cell(row, c, True, True)


def update_line(text, width=80):
    print(f"\r{text:<{width}}", end="", flush=True)




def create_xlsx(CSV_PATH=None, out_path=None):
    if CSV_PATH is None:
        root = tk.Tk()
        root.withdraw()
        CSV_PATH = filedialog.askopenfilename(
            title="Select a File",
            filetypes=[("CSV files", "*.csv"), ("All Files", "*.*")])
    XLSX_OUT = unique_path(out_path or CSV_PATH)

    DATA_START_ROW = 4
    HEADER_ROW = 1
    default_width = 5

    data_bar = {"type": "data_bar", "data_bar_2010": True, "bar_solid": True,
                "bar_color": "#FFC0CB", "bar_negative_color": "#FF0000"}
    HIGHLIGHT = {"CTE": "#E7F0FA", "IMU CTE": "#A0F0FA"}

    a = 271.23
    const = {'a': (a, 'I2'), 'reverse': (a - 180, "J2")}

    # name: (conditional-format builder(c), width, formulas builder(c))
    rules = {
        "num": (lambda c: None, default_width, lambda c: None),
        "steer active": (
            lambda c: {"type": "cell", "criteria": "==", "value": 1,
                       "format": wb.add_format({"bg_color": "#00FF80", "font_color": "#000000"})},
            5, lambda c: None),
        "speed": (
            lambda c: {"type": "data_bar", "bar_solid": True, "bar_color": "#009000"},
            default_width, lambda c: None),
        "XTE": (
            lambda c: {**data_bar, "bar_axis_position": "middle",
                       "min_type": "num", "min_value": f'=-{ref(c, 1, 0.2)}',
                       "max_type": "num", "max_value": f'={ref(c, 1, 0.2)}'},
            30,
            lambda c: (
                {"name": "speed km/h", "formula": "=[speed]*3.6"},
                {"name": "XTE abs", "formula": f"=ABS([speed km/h]-{cell_str(c)} * 100)"},
            )),
        "direction": (
            lambda c: {"type": "3_color_scale",
                       "min_type": "min", "min_color": "#C6EFCE",
                       "mid_type": "percentile", "mid_value": 50, "mid_color": "#FFEB9C",
                       "max_type": "max", "max_color": "#FFC7CE"},
            default_width, lambda c: None),
        "direction": (
			lambda c: {"type": "icon_set",
						"icon_style": "3_arrows",
						"icons": [
							{"criteria": ">=", "type": "number", "value": 2},  # 1 -> middle icon
							{"criteria": ">=", "type": "number", "value": 1},  # 2 -> top icon
						],
								},
			default_width, lambda c: None),
        "PNT CTE":    (lambda c: data_bar, 15, lambda c: None),
        "BK IMU avg": (lambda c: data_bar, 15, lambda c: None),
        "COG":        (lambda c: data_bar, 15, lambda c: None),
        "CTE":        (lambda c: data_bar, 35, lambda c: None),
        "IMU CTE": (
            lambda c: {**data_bar, "bar_axis_position": "middle",
                       "min_type": "num", "min_value": f'=-{ref(c, 1, 51.99)}',
                       "max_type": "num", "max_value": f'={ref(c, 1, 51.99)}'},
            35, lambda c: None),
        "ALIGNED": (
            lambda c: None, 20,
            lambda c: (
                {"name": "CTE",
                 "formula": "=IF([ALIGNED]-$I$2<-90,[ALIGNED]-$I$2+180,[ALIGNED]-$I$2)"},
                {"name": "IMU CTE",
                 "formula": f"=IF([IMU]-$I$2+{cell_str(c+2)}<-90,[IMU]-$I$2+180+{cell_str(c+2)},[IMU]-$I$2+{cell_str(c+2)})"},
            )),
    }

    #direct = {'type': 'icon_set', 'icon_style': '3_arrows', 'icons': [{'value': 0}, {'value': 1}, {'value': 2}]}
    

    header, rows = read_csv(CSV_PATH)
    first = DATA_START_ROW - 1
    n = len(rows)
    last = first + max(n, 1) - 1

    wb = xlsxwriter.Workbook(XLSX_OUT)
    ws = wb.add_worksheet("Sheet1")
    bold = wb.add_format({"bold": True})

    def ref(c, excel_row=3, default=1):
        ws.write(excel_row, c, default)
        return xl_rowcol_to_cell(excel_row, c, row_abs=True, col_abs=True)

    for name, (val, pos) in const.items():
        ws.write(pos, val)

    
    
    # columns: ("csv", name, csv_index) or ("formula", name, formula_text)
    columns = [("csv", name, j) for j, name in enumerate(header)]
    positions = {}
    pending = []                                   # formula cells, written once all positions are known

    #print(columns[1], '   src')
    i = 0
    while i < len(columns):
        kind, name, src = columns[i]
        update_line(f'writing cells:  {i+1} / {len(columns)}')
        #print('writing cells: ', name)
        
        c = i                                      # final column index

        if name in positions:
            raise ValueError(f"duplicate column name: {name!r}")
        positions[name] = c

        ws.write_string(HEADER_ROW - 1, c, str(name), bold)
        

        if kind == "csv":                          # data goes straight in
            for r, row in enumerate(rows):
                if src < len(row):
                    #print(row)
                    #ws.write_row(first + r, c, row)
                    #ws.write_column(first + r, c, row)
                    write_value(ws, first + r, c, row[src])
                
                    
        else:                                      # formula text is resolved later
            pending.append((c, name, src))

        # rule for this column (csv or formula) + width
        build, width, get_formulas = rules.get(name, (None, default_width, None))
        ##############################################################################
        rule = build(c) if build else None
        if rule:
           # ws.conditional_format(f'{xl_col_to_name(c)}:{xl_col_to_name(c)}', rule)
            ws.conditional_format(first, c, last, c, rule)

        ws.set_column(c, c, width)


        # formulas that belong to this column: insert right after it, loop picks them up
        new = get_formulas(c) if get_formulas else None
        if new:
            columns[i + 1:i + 1] = [("formula", f["name"], f["formula"]) for f in new]

        i += 1

    print('')
    for name in rules:
        if name not in positions:
            update_line(f'column not found, skipped:  {name}')
            #print("column not found, skipped:", name)

    # ---- formulas (need the complete name -> column map) ------------------
    #start_time = time.perf_counter()
    print('')
    i = 1
    for c, name, formula in pending:
        #print('adding formula:  ', name)
        add_formula(ws, positions, name, formula, first, n)
        update_line(f'adding formula:  {i} / {len(pending)}')
        i += 1
    #end_time = time.perf_counter()
    #print((end_time - start_time) * 1000, "ms time to formulas")

    print('')
    i= 1
    for name, color in HIGHLIGHT.items():
        if name in positions:
            c = positions[name]
            format_cell = wb.add_format({'bg_color': color})
            if name in rules:
                ws.set_column(c, c, rules[name][1], format_cell)
            else:
                ws.set_column(c, c, default_width, format_cell)
            #highlight(ws, wb, positions, name, color, last, HEADER_ROW)
            update_line(f'highlighting  {i} / {len(HIGHLIGHT)}')
            i += 1

    print('')
    ws.freeze_panes(first, 0)
    update_line(f'saving file')
    #print('saving file')
    wb.close()
    update_line(f'saved:  {XLSX_OUT}')
    return XLSX_OUT
    #print("saved:", XLSX_OUT)


#if __name__ == "__main__":
#    main()