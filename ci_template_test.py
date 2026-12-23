# -*- coding: utf-8 -*-
"""CI: fill_check template mode end to end.

Builds a template check sheet + tracking file + CSVs in a temp folder, runs fill_check.py --date 2026-10-16
(week W2642, events of the daily CSVs 2026-10-09 ~ 10-15) twice (second run must keep manual edits) and checks the generated weekly file.
Usage: python ci_template_test.py <empty temp folder>
"""
import json
import math
import glob
import os
import shutil
import subprocess
import sys

from datetime import date, datetime, timedelta

import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.styles.colors import Color
from openpyxl.worksheet.hyperlink import Hyperlink

tmp = os.path.abspath(sys.argv[1])
# mode: weekswap (no link_target) / rule (link_target, link_text null) / ruletext (link_target + link_text)
#       locked (file open by someone) / weekdir (paths.csv_dir contains {week})
#       monitor (Kettle monitor CSVs -> CPU/Memory/Disk 2 columns marked O in the template + notes)
#       serverlist (eventlog.server_list: rows not in the list are left unchanged, list servers missing in the sheet warned)
# weekdir 另外測：跨週的每日 CSV 資料夾、某天撈取失敗 / 某天沒有撈取紀錄 → O 留空白 + 備註
MODE = sys.argv[2] if len(sys.argv) > 2 else "weekswap"
os.makedirs(tmp, exist_ok=True)
app = os.path.join(tmp, "app")
os.makedirs(app, exist_ok=True)
shutil.copy("fill_check.py", app)
shutil.copy("monitor_check.py", app)

GRAY = PatternFill("solid", fgColor="FF808080")
BLACK = PatternFill("solid", fgColor="FF000000")
YELLOW = PatternFill("solid", fgColor="FFFFFF00")
THEME_GRAY = PatternFill("solid", fgColor=Color(theme=0, tint=-0.25))
WHITE = PatternFill("solid", fgColor="FFFFFFFF")
SHARE = r"\\xintec.com.tw\tsm\Supporting_Org\Dept\System Check"

# ---- template ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Server"
ws.append(["Host Name", "Checker", "事件檢視器\n系統錯誤", "事件檢視器\n警告事件", "防毒軟體", "CPU", "連結", "備註"]
          + (["Memory", "Disk 2\n(D槽、[/oradata])"] if MODE == "monitor" else []))   # 標題第一行 = Disk 2
for host in ("SRV-A", "SRV-B", "SRV-C", "SRV-D"):
    ws.append([host, "Ned"])
ws.append(["(季檢,下次 10/1, 2027/1/7)"])   # row 6: yellow merged separator
ws.append(["SRV-E", "Ned"])                  # row 7
for c in "CDE":
    ws[f"{c}4"].fill = GRAY                  # SRV-C: event + antivirus gray
ws["E5"].fill = THEME_GRAY                   # SRV-D: antivirus theme gray
ws["G5"].fill = GRAY                         # SRV-D: link cell gray -> no link
ws["C7"].fill = BLACK                        # SRV-E: error column black
ws["D2"].fill = WHITE                        # explicit white is still fillable
for c in "ABCDEFGH":
    ws[f"{c}6"].fill = YELLOW
ws.merge_cells("A6:H6")
ws["G2"] = "SRV-A_Evidence_W40"
ws["G2"].hyperlink = Hyperlink(ref="G2", target=f"file:///{SHARE}\\W2640\\Reference\\BOS - SRV-A_Evidence_W40.docx")
ws["G3"] = f'=HYPERLINK("{SHARE}\\W2640\\Reference\\BOS - SRV-B_Evidence_W40.docx","SRV-B_Evidence_W40")'
if MODE == "monitor":
    # 打 O = 要檢查的監控項目：SRV-A CPU/Memory/Disk 2、SRV-B CPU/Memory、SRV-D CPU；SRV-E 沒打 O
    for ref in ("F2", "I2", "J2", "F3", "I3", "F5"):
        ws[ref] = "O"
tpl = os.path.join(tmp, "template.xlsx")
wb.save(tpl)

# ---- tracking file ----
wb = openpyxl.Workbook()
ig = wb.active
ig.title = "可忽略事件ID"
ig.append(["可忽略事件ID"])
ig.append([10016])
tr = wb.create_sheet("事件檢視器_BOS")
# weekswap 模式的追蹤表沒有「來源」欄 → 提醒、其他欄照貼
tr.append(["Server Name", "周", "錯誤/警告", "事件識別碼", "記錄檔名稱"] + ([] if MODE == "weekswap" else ["來源"])
          + ["事件內容", "可能造成的影響", "Action", "可忽略"])
track = os.path.join(tmp, "track.xlsx")
wb.save(track)

# ---- 每日 CSV（填表日 2026-10-16 → 讀 10/09 ~ 10/15）：SRV-A 兩天（同一事件合併），SRV-B 只有範圍外的 10/08 ----
csv_dir = os.path.join(tmp, "csv")
csv_setting = csv_dir
if MODE == "weekdir":   # csv_dir with {week}: CSVs live in the week folder
    csv_setting = os.path.join(tmp, "{week}", "csv")
    csv_dir = os.path.join(tmp, "W2642", "csv")
os.makedirs(csv_dir, exist_ok=True)
# monitor_check 的報表放在同一個資料夾時不能當成事件 CSV 讀
open(os.path.join(csv_dir, "20261015_monitor_report.csv"), "w", encoding="utf-8-sig").write("host,result,metric\nX,OK,cpu\n")
hdr = "LevelDisplayName,Id,ProviderName,LogName,Message,TimeCreated,Count\n"
TPM = "Microsoft-Windows-TPM-WMI"
open(os.path.join(csv_dir, "20261015_SRV-A.csv"), "w", encoding="utf-8-sig").write(
    hdr + f"錯誤,1801,{TPM},System,boot cert,2026-10-15 10:00:00,1\n警告,10016,DCOM,System,DCOM,2026-10-15 10:00:00,3\n")
# 10/10 在 W2641：weekdir 模式放在 W2641 的資料夾（每一天到它所在週的資料夾找）
csv_dir_1010 = os.path.join(tmp, "W2641", "csv") if MODE == "weekdir" else csv_dir
os.makedirs(csv_dir_1010, exist_ok=True)
open(os.path.join(csv_dir_1010, "20261010_SRV-A.csv"), "w", encoding="utf-8-sig").write(
    hdr + f"錯誤,1801,{TPM},System,boot cert (old),2026-10-10 09:00:00,2\n")
open(os.path.join(csv_dir, "20261008_SRV-B.csv"), "w", encoding="utf-8-sig").write(
    hdr + "錯誤,999,X,System,last week error,2026-10-08 10:00:00,1\n")
open(os.path.join(csv_dir, "20261016_SRV-B.csv"), "w", encoding="utf-8-sig").write(   # 填表日當天：不讀
    hdr + "錯誤,998,X,System,today error,2026-10-16 01:00:00,1\n")
if MODE == "serverlist":   # SRV-Y 在清單也有 CSV，但檢核表沒有這台 → [SKIP]（不重複提醒）
    open(os.path.join(csv_dir, "20261015_SRV-Y.csv"), "w", encoding="utf-8-sig").write(
        hdr + f"錯誤,1801,{TPM},System,boot cert,2026-10-15 10:00:00,1\n")

out_pattern = os.path.join(tmp, "out", "{week}", "BOS_{week}.xlsx")
cfg = {
    "paths": {"csv_dir": csv_setting, "check_xlsx": tpl, "track_xlsx": track},
    "ignore_list": {"sheet": "可忽略事件ID", "id_column": "可忽略事件ID"},
    "csv": {"id_column": "Id", "level_column": "LevelDisplayName", "desc_column": "Message"},
    "check_sheet": {"sheet": None, "header_row": 1, "warn_header": "事件檢視器\n警告事件",
                    "error_header": "事件檢視器\n系統錯誤", "note_header": "備註", "output": out_pattern,
                    "template": tpl, "antivirus_header": "防毒軟體", "link_header": "連結"},
    "track": {"sheet": "事件檢視器_BOS", "header_row": 1, "host_header": "Server Name", "week_header": "周",
              "ignore_header": "可忽略", "output": None},
    # weekdir: config.json 放在 app 的上一層（共用設定檔位置），log_dir 用相對路徑 → 以設定檔資料夾為基準
    "log_dir": os.path.join("{week}", "logs") if MODE == "weekdir" else os.path.join(tmp, "logs"),
}
if MODE == "serverlist":
    # 撈取清單（MS950、註解、空白行、小寫）：沒有 SRV-C（事件欄灰底）、SRV-E；SRV-X / SRV-Y 不在檢核表
    open(os.path.join(tmp, "servers.txt"), "w", encoding="cp950").write(
        "# BOS 伺服器\nsrv-a\nSRV-B\n\nSRV-D\nSRV-X\nSRV-Y\n")
    cfg["eventlog"] = {"server_list": os.path.join(tmp, "servers.txt")}
    cfg["weekly"] = {"collector": "EventLogCheck.ps1"}
LINK_ROOT = os.path.join(tmp, "share")
if MODE in ("rule", "ruletext"):
    cfg["check_sheet"]["link_target"] = LINK_ROOT.replace("\\", "/") + "/{week}/Reference/BOS"
    cfg["check_sheet"]["link_text"] = "BOS - {host}_Evidence_W{ww}" if MODE == "ruletext" else None
KETTLE = os.path.join(tmp, "kettle", "2026-W42")   # Kettle 週資料夾 %x-W%v
if MODE == "monitor":
    cfg["monitor"] = {"csv_dir": os.path.join(tmp, "kettle", "{yyyy}-W{ww}")}
    os.makedirs(KETTLE)
    start = datetime(2026, 10, 11, 9, 0)
    DAY = 1440

    def kettle_csv(host, header, spec, rows):
        lines = [header, "upper_spec," + spec] + [
            f"{start + timedelta(minutes=i):%Y-%m-%d %H:%M}," + ",".join("" if x is None else f"{x:.2f}" for x in r)
            for i, r in enumerate(rows)]
        open(os.path.join(KETTLE, host + ".csv"), "w", encoding="utf-8").write("\n".join(lines) + "\n")

    # SRV-A: cpu 超標 30 分鐘 → X；memory 每天上升 → O + 備註；disk2 正常 → O
    kettle_csv("SRV-A", "time_min,cpu,memory,disk2", "60.00,25.60,420.00",
               [(75.0 if 3000 <= i < 3030 else 20 + 10 * math.sin(2 * math.pi * i / DAY), 15 + 0.0006 * i, 300.0)
                for i in range(7 * DAY)])
    # SRV-B: cpu 超標但最長只連續 4 分鐘（不到 5 分鐘）→ O + 備註，其餘時間是 0（0 也算有資料）；
    #        memory 打 O 但沒有數值 → 空白 + 備註；第 3 天起停了 26 小時（少一天以上）→ 資料量不足備註
    kettle_csv("SRV-B", "time_min,cpu,memory", "60.00,25.60",
               [(75.0 if 100 <= i < 104 or 500 <= i < 503 else 0.0 if not 2 * DAY <= i < 3 * DAY + 120 else None, None)
                for i in range(7 * DAY)])
    # SRV-D: 沒有 CSV → CPU 空白 + 備註


def day_run(day, failed=None, at="00:30:00", done=True):
    """run_daily.bat 在 day 隔天撈 day 那天的紀錄，寫進隔天的每日 log（log_dir 有 {week} 時是隔天所在週的資料夾）"""
    run_day = day + timedelta(days=1)
    folder = (os.path.join(tmp, f"W{run_day.isocalendar()[0] % 100:02d}{run_day.isocalendar()[1]:02d}", "logs")
              if MODE == "weekdir" else os.path.join(tmp, "logs"))
    os.makedirs(folder, exist_ok=True)
    lines = [f"===== EventLogCheck start {run_day:%Y-%m-%d} {at} =====",
             f"Period     : {day:%Y-%m-%d} 00:00 ~ {run_day:%Y-%m-%d} 00:00 (week W2642)"]
    for h, why in (failed or {}).items():
        lines += [h, f"  [ERROR] {h} cannot list event logs: {why}"]
    lines += [f"  FAILED: {h}" for h in (failed or {})]
    if done:
        lines.append("===== EventLogCheck done: 5 servers: 1 with CSV, 3 without events, 1 failed =====")
    open(os.path.join(folder, f"{run_day:%Y%m%d}.log"), "a", encoding="utf-8").write("\n".join(lines) + "\n")


# 每日 log：10/09 ~ 10/15 每天都有撈取紀錄
for i in range(7):
    d = date(2026, 10, 9) + timedelta(days=i)
    if MODE == "weekdir" and d == date(2026, 10, 15):
        # 10/15 撈兩次：第一次 SRV-B 失敗、第二次（較晚）只有 SRV-D 失敗 → 以最後一次為準
        day_run(d, {"SRV-B": "timeout"}, at="00:30:00")
        day_run(d, {"SRV-D": "RPC 伺服器無法使用。"}, at="09:00:00")
    elif MODE == "weekdir" and d == date(2026, 10, 12):
        day_run(d, done=False)   # 10/12 撈取中斷（沒有結束行）→ 這天算沒有撈取紀錄
    else:
        day_run(d)
json.dump(cfg, open(os.path.join(tmp if MODE == "weekdir" else app, "config.json"), "w", encoding="utf-8"),
          ensure_ascii=False, indent=2)


def run(*extra):
    r = subprocess.run([sys.executable, os.path.join(app, "fill_check.py"), "--date", "2026-10-16", *extra],
                       capture_output=True, text=True, encoding="utf-8", errors="replace",
                       env=dict(os.environ, PYTHONIOENCODING="utf-8"))
    print(r.stdout, r.stderr)
    assert r.returncode == 0, r.returncode
    assert "monitor_report" not in r.stdout, "monitor report read as an event CSV"
    if MODE == "weekdir":
        assert "Config: " + os.path.join(tmp, "config.json") in r.stdout, "config.json in parent folder not used"
    return r.stdout


first_out = run()
if MODE == "serverlist":
    assert "Server list: " + os.path.join(tmp, "servers.txt") + " (5 servers)" in first_out, first_out
    assert "Servers not in the server list, rows left unchanged: SRV-C, SRV-E" in first_out, first_out
    assert "SRV-C: WARN" not in first_out and "SRV-D: WARN" not in first_out and "SRV-E: WARN" not in first_out
    assert "SRV-E" not in first_out.split("===== Done")[1], first_out   # 不在清單：不列在彙總
    assert "SRV-X: WARN: in server list but not in check sheet" in first_out, first_out
    assert "[SKIP] SRV-Y" in first_out and "SRV-Y: WARN" not in first_out, first_out
assert "event CSVs of 2026-10-09 ~ 2026-10-15 (7 days): " in first_out, first_out
assert ("skipped 2 files of other days" in first_out) if MODE != "weekdir" else True, first_out
if MODE == "weekswap":
    assert "Tracking sheet has no column ['來源']" in first_out, first_out
if MODE == "weekdir":
    assert "2026-10-12: [WARN] no completed EventLogCheck run" in first_out, first_out
    assert "2026-10-15: OK, failed: SRV-D (RPC 伺服器無法使用。)" in first_out, first_out
if MODE == "weekdir":   # log_dir with {week}: log goes to the week folder, no literal {week} folder
    assert glob.glob(os.path.join(tmp, "W2642", "logs", "*.log")), "log not written to week folder"
    assert not os.path.exists(os.path.join(tmp, "{week}")), "literal {week} folder created"
out = os.path.join(tmp, "out", "W2642", "BOS_W2642.xlsx")
assert os.path.isfile(out), "weekly file not created in W2642 folder"
ws = openpyxl.load_workbook(out).active
v = lambda ref: ws[ref].value

GAP_1012 = "[事件] 未完整撈取：10/12 沒有撈取紀錄"
# SRV-A (row 2): error X (1801，兩天合併成一筆、說明取最新), warning O (10016 ignorable), note has 1801 only
# weekdir: 10/12 沒撈到 → 沒問題的警告欄不能填 O，留空白
assert (v("C2"), v("D2")) == ("X", None if MODE == "weekdir" else "O"), (v("C2"), v("D2"))
assert v("H2").split("\n")[0] == f"[錯誤] 1801 ({TPM}) boot cert" and "10016" not in v("H2"), v("H2")
assert v("H2").count("1801") == 1, v("H2")
if MODE == "weekdir":
    assert v("H2").split("\n")[1] == GAP_1012, v("H2")
# SRV-B (row 3): only last week's / today's CSV -> treated as no CSV -> O O
if MODE == "weekdir":
    assert (v("C3"), v("D3"), v("H3")) == (None, None, GAP_1012), (v("C3"), v("D3"), v("H3"))
else:
    assert (v("C3"), v("D3")) == ("O", "O") and (MODE == "monitor" or v("H3") is None), (v("C3"), v("D3"), v("H3"))
# SRV-C (row 4): gray cells untouched
assert (v("C4"), v("D4"), v("E4")) == (None, None, None), (v("C4"), v("D4"), v("E4"))
# SRV-D (row 5): theme-gray antivirus untouched, events O O
if MODE == "weekdir":   # log 記錄撈取失敗 → 不填 O O，留空白 + 備註原因（10/12 沒紀錄、10/15 最後一次撈取失敗）
    assert v("E5") is None and (v("C5"), v("D5")) == (None, None), (v("E5"), v("C5"), v("D5"))
    assert v("H5") == "[事件] 未完整撈取：10/12 沒有撈取紀錄；10/15 撈取失敗（RPC 伺服器無法使用。）", v("H5")
else:
    assert v("E5") is None and (v("C5"), v("D5")) == ("O", "O"), (v("E5"), v("C5"), v("D5"))
# separator row 6 untouched
assert all(v(f"{c}6") is None for c in "BCDEFGH"), [v(f"{c}6") for c in "BCDEFGH"]
# SRV-E (row 7): black error cell untouched, warning O, antivirus O
if MODE == "serverlist":   # 不在 server list → 整列不動：事件、防毒、連結、備註都和範本一樣
    tpl_ws = openpyxl.load_workbook(tpl).active
    for row in (4, 7):   # SRV-C、SRV-E
        assert [v(f"{c}{row}") for c in "BCDEFGH"] == [tpl_ws[f"{c}{row}"].value for c in "BCDEFGH"], row
elif MODE == "weekdir":
    assert v("C7") is None and v("D7") is None and v("E7") == "O" and v("H7") == GAP_1012, (v("D7"), v("H7"))
else:
    assert v("C7") is None and v("D7") == "O" and v("E7") == "O", (v("C7"), v("D7"), v("E7"))
# antivirus O on normal rows
assert [v(f"E{r}") for r in (2, 3)] == ["O", "O"]
# links
if MODE in ("weekswap", "locked", "weekdir", "monitor", "serverlist"):
    assert v("G2") == "SRV-A_Evidence_W42", v("G2")
    assert "\\W2642\\" in ws["G2"].hyperlink.target and "_W42.docx" in ws["G2"].hyperlink.target, ws["G2"].hyperlink.target
    assert "\\W2642\\" in v("G3") and "SRV-B_Evidence_W42" in v("G3") and "W2640" not in v("G3"), v("G3")
else:
    folder = (LINK_ROOT.replace("/", "\\") + "\\W2642\\Reference\\BOS")
    for ref, host in (("G2", "SRV-A"), ("G3", "SRV-B"), ("G4", "SRV-C"), ("G7", "SRV-E")):
        assert ws[ref].hyperlink is not None and ws[ref].hyperlink.target == folder, (ref, ws[ref].hyperlink and ws[ref].hyperlink.target)
    assert ws["G5"].hyperlink is None and v("G5") is None, "gray link cell must stay empty"
    if MODE == "rule":
        assert v("G2") == "SRV-A_Evidence_W42", v("G2")     # existing text, week updated
        assert v("G3") == "SRV-B_Evidence_W42", v("G3")     # HYPERLINK formula -> its text, week updated
        assert v("G4") == "BOS" and v("G7") == "BOS", (v("G4"), v("G7"))  # blank -> folder name
    else:
        assert v("G2") == "BOS - SRV-A_Evidence_W42" and v("G7") == "BOS - SRV-E_Evidence_W42", (v("G2"), v("G7"))
    assert ws["G4"].font.underline == "single", ws["G4"].font.underline
if MODE == "monitor":
    assert (v("F2"), v("I2"), v("J2")) == ("X", "O", "O"), (v("F2"), v("I2"), v("J2"))
    assert "1801" in v("H2") and "[監控] CPU 超過 spec 60.00 共 30 分鐘" in v("H2"), v("H2")
    assert "[監控] Memory 持續上升" in v("H2") and "Disk 2" not in v("H2"), v("H2")
    assert (v("F3"), v("I3"), v("J3")) == ("O", None, None), (v("F3"), v("I3"), v("J3"))
    assert v("H3").split("\n") == ["[監控] CPU 超過 spec 60.00 共 7 分鐘，最長連續 4 分鐘，最高 75.00（10/11 10:40）",
                                    "[監控] Memory 無監控資料",
                                    "[監控] 資料量不足：只有 5.9 天（應有 7 天，少 1.1 天），"
                                    "最長中斷 26.0 小時（10/13 08:59 ~ 10/14 11:00）"], v("H3")
    assert "資料量不足" not in v("H2"), v("H2")   # SRV-A 7 天完整
    assert v("F5") is None and v("H5") == "[監控] CPU 無監控資料", (v("F5"), v("H5"))
    assert v("F7") is None and v("I7") is None, (v("F7"), v("I7"))
    first_notes = (v("H2"), v("H3"), v("H5"))
# tracking sheet: only this week's CSV pasted
trs = openpyxl.load_workbook(track)["事件檢視器_BOS"]
pasted = [(r[0], r[1]) for r in trs.iter_rows(min_row=2, values_only=True) if r[0]]
expect_pasted = {("SRV-A", "W2642"), ("SRV-Y", "W2642")} if MODE == "serverlist" else {("SRV-A", "W2642")}
assert pasted and set(pasted) == expect_pasted, pasted
thead = [c.value for c in trs[1]]
rows_a = [dict(zip(thead, r)) for r in trs.iter_rows(min_row=2, values_only=True) if r[0] == "SRV-A"]
assert sorted(r["事件識別碼"] for r in rows_a) == [1801, 10016], rows_a   # 兩天的 1801 合併成一筆
r1801 = next(r for r in rows_a if r["事件識別碼"] == 1801)
assert r1801["事件內容"] == "boot cert", r1801   # 取最新那天的說明
if MODE != "weekswap":
    assert r1801["來源"] == TPM, r1801

# second run keeps manual edits made in the weekly file
wb = openpyxl.load_workbook(out)
MANUAL = "B2" if MODE == "monitor" else "F2"   # monitor 模式的 F2 是 CPU 結果
wb.active[MANUAL] = "manual 30%"
wb.save(out)
run()
ws = openpyxl.load_workbook(out).active
assert ws[MANUAL].value == "manual 30%", ws[MANUAL].value
if MODE == "monitor":   # 重跑：打 O 從範本讀，[監控] 備註不重複
    assert (ws["F2"].value, ws["I3"].value, ws["F5"].value) == ("X", None, None)
    assert (ws["H2"].value, ws["H3"].value, ws["H5"].value) == first_notes, (ws["H2"].value, first_notes)
    # --clear-monitor（run_weekly.bat：Kettle / monitor_check 失敗）：有 CSV 也清空，[監控] 備註移除，事件欄照常
    o = run("--clear-monitor")
    assert "monitor columns cleared" in o, o
    ws = openpyxl.load_workbook(out).active
    assert (ws["F2"].value, ws["I2"].value, ws["J2"].value, ws["F3"].value, ws["F5"].value) == (None,) * 5
    assert "[監控]" not in ws["H2"].value and "1801" in ws["H2"].value, ws["H2"].value
    assert ws["H3"].value is None and ws["C2"].value == "X", (ws["H3"].value, ws["C2"].value)
    # Kettle 資料夾不存在：WARN，監控欄同樣清空
    os.remove(out)
    shutil.rmtree(KETTLE)
    o = run()
    assert "Monitor CSV folder not found" in o and "monitor columns cleared" in o, o
    ws = openpyxl.load_workbook(out).active
    assert (ws["F2"].value, ws["I2"].value, ws["F5"].value) == (None, None, None), (ws["F2"].value, ws["F5"].value)
    assert "[監控]" not in ws["H2"].value, ws["H2"].value
assert ws["C2"].value == "X"
assert ws["G2"].value == ("BOS - SRV-A_Evidence_W42" if MODE == "ruletext" else "SRV-A_Evidence_W42"), ws["G2"].value
if MODE == "serverlist":
    # 清單讀不到 → 提醒，照舊填 O O（重跑以當週檔為底，空白與備註要恢復）
    os.remove(os.path.join(tmp, "servers.txt"))
    o = run()
    assert "[WARN] cannot read server list" in o and "server list: WARN" in o, o
    ws = openpyxl.load_workbook(out).active
    assert ws["D7"].value == "O" and ws["H7"].value is None and ws["E7"].value == "O", (ws["D7"].value, ws["H7"].value)
    # 撈取腳本是 EventLogCheck_Local.ps1（只撈本機）→ 不檢查清單
    open(os.path.join(tmp, "servers.txt"), "w").write("SRV-A\n")
    cfg["weekly"]["collector"] = "EventLogCheck_Local.ps1"
    json.dump(cfg, open(os.path.join(app, "config.json"), "w", encoding="utf-8"), ensure_ascii=False)
    o = run()
    assert "Server list" not in o and "server list" not in o, o
    ws = openpyxl.load_workbook(out).active
    assert (ws["D3"].value, ws["D7"].value) == ("O", "O"), (ws["D3"].value, ws["D7"].value)
print(f"TEMPLATE TEST OK ({MODE})")

if MODE != "locked":
    sys.exit(0)

# ===== locked: the weekly file is open by someone =====
import contextlib
import io
import time

owner = os.path.join(os.path.dirname(out), "~$" + os.path.basename(out))
open(owner, "wb").write(bytes([8]) + b"TestUser" + b" " * 46)   # Excel owner file format

# --- A. simulated lock (any OS): locked twice, another user saves an edit meanwhile -> edit kept ---
sys.path.insert(0, app)
import fill_check as fc   # noqa: E402  (reads app/config.json)
real_is_locked = fc.is_locked
calls = {"n": 0}


def fake_is_locked(path):
    if os.path.abspath(path) == os.path.abspath(out) and calls["n"] < 2:
        calls["n"] += 1
        if calls["n"] == 1:   # someone edits and saves while we wait
            wb2 = openpyxl.load_workbook(out)
            wb2.active["F4"] = "edited while waiting"
            wb2.save(out)
        return True
    return real_is_locked(path)


fc.is_locked = fake_is_locked
fc.time.sleep = lambda s: None
fc.RETRY_SECONDS, fc.MAX_WAIT_MINUTES = 1, 1
buf = io.StringIO()
sys.argv = ["fill_check.py", "--date", "2026-10-16"]
with contextlib.redirect_stdout(buf):
    try:
        fc.main()
        code = 0
    except SystemExit as e:
        code = e.code or 0
log = buf.getvalue()
print(log)
assert code == 0, code
assert log.count("[WAIT] Check sheet is open by TestUser") == 2, log
ws = openpyxl.load_workbook(out).active
assert ws["F4"].value == "edited while waiting", "edit saved during the wait was overwritten"
assert ws["F2"].value == "manual 30%" and ws["C2"].value == "X"

# --- B. simulated timeout: still locked -> exit 3, file untouched ---
fc.is_locked = lambda path: os.path.abspath(path) == os.path.abspath(out) or real_is_locked(path)
fc.MAX_WAIT_MINUTES = 0
before = open(out, "rb").read()
buf = io.StringIO()
with contextlib.redirect_stdout(buf):
    try:
        fc.main()
        code = 0
    except SystemExit as e:
        code = e.code or 0
print(buf.getvalue())
assert code == 3, code
assert "still open by TestUser" in buf.getvalue() and "NOT saved" in buf.getvalue()
assert open(out, "rb").read() == before, "locked file must not be modified"
print("SIMULATED LOCK OK")

# --- C. real exclusive lock held by another process (Windows only) ---
if os.name == "nt":
    import ctypes
    import threading
    from ctypes import wintypes

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                                wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    k32.CloseHandle.argtypes = [wintypes.HANDLE]

    def hold_lock(seconds):
        """Open the file like Excel does (others may read, nobody else may write); release after N s"""
        GENERIC_RW, FILE_SHARE_READ, OPEN_EXISTING = 0xC0000000, 1, 3
        h = k32.CreateFileW(out, GENERIC_RW, FILE_SHARE_READ, None, OPEN_EXISTING, 0x80, None)
        assert h not in (None, wintypes.HANDLE(-1).value), f"CreateFileW failed: {ctypes.get_last_error()}"
        assert real_is_locked(out), "file is held exclusively but is_locked() returned False"
        print("lock held, is_locked() = True")
        timer = threading.Timer(seconds, k32.CloseHandle, args=(h,))
        timer.start()
        return timer

    def run_with_wait(retry, max_min):
        cfg["wait_if_open"] = {"retry_seconds": retry, "max_wait_minutes": max_min}
        json.dump(cfg, open(os.path.join(app, "config.json"), "w", encoding="utf-8"), ensure_ascii=False)
        r = subprocess.run([sys.executable, os.path.join(app, "fill_check.py"), "--date", "2026-10-16"],
                           capture_output=True, text=True, encoding="utf-8", errors="replace",
                           env=dict(os.environ, PYTHONIOENCODING="utf-8"))
        print(r.stdout, r.stderr)
        return r

    timer = hold_lock(12)
    r = run_with_wait(3, 1)                       # waits ~12 s, then saves
    timer.join()
    assert r.returncode == 0 and "[WAIT] Check sheet is open by TestUser" in r.stdout and "Saved:" in r.stdout, r.returncode

    before = open(out, "rb").read()
    timer = hold_lock(15)
    r = run_with_wait(2, 0.1)                     # gives up after 6 s
    timer.join()
    assert open(out, "rb").read() == before, "locked file must not be modified"
    assert r.returncode == 3 and "NOT saved" in r.stdout, r.returncode
    print("REAL LOCK OK")

os.remove(owner)
print("LOCK TEST OK")
