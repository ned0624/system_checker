# -*- coding: utf-8 -*-
"""CI: CSVs written for an explicit period - file date = end date (a period ending at 00:00 = the day before),
all TimeCreated inside the period.
Usage: python ci_period_check.py <csv folder> "<start yyyy-MM-dd HH:mm>" "<end yyyy-MM-dd HH:mm>"
"""
import glob
import os
import sys
from datetime import datetime, timedelta

import pandas as pd

folder, start, end = sys.argv[1], *(datetime.strptime(s, "%Y-%m-%d %H:%M") for s in sys.argv[2:4])
file_day = end - timedelta(days=1) if end.hour == 0 and end.minute == 0 else end
files = glob.glob(os.path.join(folder, "*.csv"))
print("CSV:", [os.path.basename(f) for f in files])
for f in files:
    assert os.path.basename(f).startswith(file_day.strftime("%Y%m%d") + "_"), f"file date must be {file_day:%Y%m%d}: {f}"
    df = pd.read_csv(f, dtype=str, encoding="utf-8-sig")
    times = pd.to_datetime(df["TimeCreated"])
    print(f"{os.path.basename(f)}: {len(df)} rows, {times.min()} .. {times.max()}")
    assert (times >= start).all() and (times <= end).all(), "TimeCreated outside the period"
print("PERIOD OK")
