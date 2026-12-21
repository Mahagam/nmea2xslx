#!/usr/bin/env python3

import os
import re
import sys
from collections import defaultdict
import tkinter as tk
from tkinter import filedialog
import tempfile
import csv_to_xlsx_skip_ecu
import shutil

import argparse
from pathlib import Path

NMEA_LEN = 16
MAX_NMEA = 250
_ = None  
END = 1   


def rule():
    pass



class xlsx:
    def __init__(self, rules):
        self.rules = rules
        pass
    
    def row_to_xlsx():
        return



NMEAS = [
    ("$PFB0,",     [_, _, _, _, _, "flags", END]),
    ("$PFB1,",     ["engag", "st_mode", _, _, "reas", "flt", "pflt", END]),
    ("$PFB3,",     [_, _, _, _, "gyroX", "gyroY", "gyroZ", "go0", "go1", "go2", END]),
    ("$PFB10,",    ["sess", "xte", "cte", "o_angle", _, _, "dcog", "ref", "tlcog", "atl", "avXte", END]),
    ("$PFB11,",    [_, "sdu_mode", "kyst", _, "sdspd", "sdup"]),
    ("$PFB12,",    ["gsdu", "gdsdu", "gtail", "sdu_pos", "movdir", "k", "b", END]),
    ("$PFB22,",    ["Alat", "Alon", "Blat", "Blon", _, _, "algo", "buffree", END]),
    ("$PFB23,",    ["tsta", "kdd", _, "luft", END]),
    ("$PFB30,",    ["cal_a", "scgsdu", "scgtail", "sccl", "sccr", "sctime", "scsta", "scista", END]),
    ("$GPRMC,",    ["time", _, "lat_dd", _, "lon_dd", _, "knots", "ucog", "date", END]),
    ("$GPGGA,",    [_, "lat_tc", _, "lon_tc", _, "fix", END]),
    ("$PEFR0604,", ["tstamp", "cpitch", "croll", "tcog", "pitch", "roll", "imu_y", "imu_ay",
                    _, _, "fcog", "lattc", "lontc", _, _, "gyr_OK"]),
    ("$PEFR0605,", [_, _, "base_d", END]),
    ("$PEFR0614,", [_, "roll2", "pitch2", "yaw2", "eQual", "omeg2", END]),
    ("$PFB78,",    ["pnt_idx", "db_asm", "ccog", "desgam", "bk_dst", "impimp", "ahead",
                    "dticks", "uls_v", "tsta", "stra", END, END]),
    ("$PFB79,",    ["bk_phd", "bk_avg", "bk_hed", END]),
    ("$PTF08,",    [_, "was", END]),
    #("$PFB80,",    ["eTim0", "eTim1", "eTim2", "eTim3", END]),
    #("$PTF08,",    ["pwas", "pgsdu", "pdif", END]),
]


# CSV columns = header, decimals, field
LOG_FORMAT = [
    ("num",             0, "counter"),
    ("steer active",    0, "engag"),
    ("ts",              0, "tstamp"),
    # ("XTE",             3, "xte"),
    ("speed",           3, "speed"),
    ("ahead time",      3, "kdd"),
    ("luft",            1, "luft"),
    ("direction",       0, "movdir"),
    ("GPS cog",         2, "fcog"),
    ("imu error",       4, "ccog"),
    ("IMU",             3, "imu_y"),
    # ("BK heading",      4, "bk_hed"),
    # ("BK pnt heading",  3, "bk_phd"),
    # ("BK pnt dist",     3, "bk_dst"),
    # ("BK IMU avg",      4, "bk_avg"),
    ("Tractor_heading", 3, "tcog"),
    ("Tail COG",        3, "tlcog"),
    # ("ALIGNED",         3, "imu_ay"),
    ("OmegaIMU",        3, "gyroZ"),
    #("OmegaIMU2",       3, "omeg2"),
    #("Yaw2",            3, "yaw2"),
    ("delay",           0, "dticks"),
    ("SDU_angle",       2, "sdu_pos"),
    ("desired",         3, "ref"),
    ("Gsdu",            3, "gsdu"),
    ("Gtail",           2, "gtail"),
    ("WAS",             2, "was"),
    ("roll",            3, "croll"),
    ("pitch",           3, "cpitch"),
    ("Gdsdu",           2, "gdsdu"),
    ("SDU offset",      3, "b"),
]

_FLOAT_RE = re.compile(r"\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?")


def strtod(s):
    """C strtod(): numeric prefix, 0.0 if none."""
    m = _FLOAT_RE.match(s)
    return float(m.group()) if m else 0.0


class NmeaToCsv:
    def __init__(self, out):
        self.out = out
        self.N = defaultdict(float)  
        self.header_written = False

    def _save_log(self):
        N = self.N
        if not self.header_written:
            self.header_written = True
            N["counter"] = 0
            print("if not header ")
            print("".join(f"{h}," for h, _, _ in LOG_FORMAT) + "\n")
            self.out.write("".join(f"{h}," for h, _, _ in LOG_FORMAT) + "\n")
        #print('if header')
        #print("".join(f"{N[f]:.{p}f}," for _, p, f in LOG_FORMAT) + "\n")
        self.out.write("".join(f"{N[f]:.{p}f}," for _, p, f in LOG_FORMAT) + "\n")
        N["counter"] += 1

    def _parse_sentences(self, text, end):
        N = self.N
        for header, spec in NMEAS:
            pos = 0
            while True:
                fp = text.find(header, pos)
                if fp == -1 or fp > end:
                    break
                pos = fp + 1

                chunk = text[fp:fp + MAX_NMEA - 1]
                tokens = [t for t in re.split(r"[,*]", chunk) if t]
                for k, tok in enumerate(tokens[1:NMEA_LEN + 1]):
                    dst = spec[k] if k < len(spec) else None
                    if dst == END:
                        break
                    if dst:
                        N[dst] = strtod(tok)

                if header == "$PEFR0604,":     
                    N["speed"] = N["knots"] * 1.852
                    self._save_log()

    def feed_line(self, line):
        if line.startswith('{"'):   
            if "}}" in line:
                print(line)
                self.out.write(line)
            return
        star = line.find("*")
        if star == -1:
            return
        self._parse_sentences(line, star)


def unique_path(path):
    base, ext = os.path.splitext(path)
    path = f"{base}.csv"
    n = 1
    while os.path.isfile(path):
        path = f"{base} ({n}).csv"
        n += 1
    return path


def _tk_root():
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)  # keep dialog in front
    return root


def list_files(folder, ext):
    """All files with the given extension directly inside folder (case-insensitive)."""
    return sorted(
        str(p) for p in Path(folder).iterdir()
        if p.is_file() and p.suffix.lower() == f".{ext}"
    )

def select_file(ext):
    root = _tk_root()
    try:
        path = filedialog.askopenfilename(
            title="Select a File",
            filetypes=[(f"{ext} files", f"*.{ext}"), ("All Files", "*.*")],
        )
    finally:
        root.destroy()
    return path or None

def select_folder():
    root = _tk_root()
    try:
        folder = filedialog.askdirectory(title="Select a Folder")
    finally:
        root.destroy()
    return folder or None


def resolve_inputs(path, folder, ext):
    """Return a list of file paths to process (empty list if nothing chosen)."""
    if path:
        return [path]

    if folder:
        if folder == "1":
            folder = select_folder()
            if not folder:
                return []
        if not os.path.isdir(folder):
            raise NotADirectoryError(f"Folder not found: {folder}")
        return list_files(folder, ext)

    # no path and no folder -> file dialog filtered by ext
    selected = select_file(ext)
    return [selected] if selected else []

def parse_args():
    EXTENSIONS = ("nmea", "csv")
    parser = argparse.ArgumentParser(description="input args")
    parser.add_argument("-p", "--path", default=None, help="path to file")
    parser.add_argument("-f", "--folder", default=None, help="path to folder, 1 to choose the folder in a dialog")
    parser.add_argument(
        "-e", "--ext", default="nmea", choices=EXTENSIONS, type=str.lower,
        help="file extension: used for the file dialog and for folder scanning "
             "(default: nmea)",
    )
    return parser.parse_args()

def convert_file(path):
    """Convert a single file to xlsx. CSV files skip the NMEA step."""
    if Path(path).suffix.lower() == ".csv":
        return csv_to_xlsx_skip_ecu.create_xlsx(path, out_path=path)

    tmp_path = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w", suffix=".csv", delete=False, newline="", encoding="utf-8"
        ) as ntf:
            tmp_path = ntf.name
            conv = NmeaToCsv(ntf)
            with open(path, "r", encoding="latin-1", newline="") as src:
                for line in src:
                    conv.feed_line(line)
        # temp file is closed/flushed here
        return csv_to_xlsx_skip_ecu.create_xlsx(tmp_path, out_path=path)
    finally:
        if tmp_path and os.path.exists(tmp_path):
            os.remove(tmp_path)


def convert(path=None, folder=None, ext="nmea"):

    files = resolve_inputs(path, folder, ext)
    if not files:
        print("No files selected.")
        return []

    results = []
    for i, file in enumerate(files, 1):
        print(f"[{i}/{len(files)}] {file}")
        try:
            results.append(convert_file(file))
        except Exception as e:  # one bad file shouldn't stop the batch
            print(f"  FAILED: {e}")
    return results


def main():
    args = parse_args()
    convert(path=args.path, folder=args.folder, ext=args.ext)

if __name__ == "__main__":
    main()
    #print("written:", convert())