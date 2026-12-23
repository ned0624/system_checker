# -*- coding: utf-8 -*-
"""CI（Windows）：用假的撈取腳本、Kitchen、monitor_check、fill_check 測 run_daily.bat / run_weekly.bat → run_weekly.ps1 的流程

每週（run_weekly.bat）：全部成功 / Kettle 失敗 / monitor_check 失敗 / 沒有 config.json；不撈 event log
每天（run_daily.bat）：撈昨天 00:00 ~ 今天 00:00 / 沒有事件 / 撈取失敗 / 沒有 config.json
另外用真的 EventLogCheck.ps1 / EventLogCheck_Local.ps1 經 run_weekly.ps1 -Mode daily 跑一次
（config.json 的中文 + {week} 路徑，CSV 檔名 = 昨天的日期）
用法: python ci_run_weekly_test.py <tmp資料夾>
"""
import json
import os
import shutil
import subprocess
import sys
from datetime import date, timedelta

tmp = os.path.abspath(sys.argv[1])


def iso(d):
    y, w, _ = d.isocalendar()
    return f"W{y % 100:02d}{w:02d}"


def scenario(name, collector=0, kitchen=0, monitor=0, config=True, bat="run_weekly.bat", args=()):
    base = os.path.join(tmp, name)
    shutil.rmtree(base, ignore_errors=True)
    os.makedirs(os.path.join(base, "kettle"))
    log = os.path.join(base, "calls.txt")
    shutil.copy(bat, base)                # bat 用 %~dp0 找同資料夾的 run_weekly.ps1
    shutil.copy("run_weekly.ps1", base)
    if config:   # log_dir 相對路徑 + {week} → <base>\W2645\logs；路徑從 config.json 傳給撈取腳本
        json.dump({"log_dir": "{week}/logs",
                   "weekly": {"collector": "EventLogCheck.ps1", "kitchen": "kettle_home/Kitchen.bat",
                              "kettle_job": "kettle/monitor.kjb"},
                   "paths": {"csv_dir": "//fileserver/中文資料夾/{week}/BOS"},
                   "eventlog": {"server_list": "serverlist.txt", "exclude_file": "D:/SystemCheck/excluded_ids.txt",
                                "days": 7, "start_time": "", "end_time": ""}},
                  open(os.path.join(base, "config.json"), "w", encoding="utf-8"), ensure_ascii=False)
    # 假的撈取腳本：把收到的參數寫成 UTF-8 JSON（中文路徑不會因主控台編碼變成 ?）
    open(os.path.join(base, "EventLogCheck.ps1"), "w").write(
        "param([string]$ServerList, [string]$OutDir, [string]$LogDir, [string]$StartTime, [string]$EndTime,"
        " [string]$Days, [string]$ExcludeFile)\n"
        f'Add-Content "{log}" "collector"\n'
        f'[IO.File]::WriteAllText("{base}\\collector_args.json", ($PSBoundParameters | ConvertTo-Json), '
        "(New-Object Text.UTF8Encoding($false)))\n"
        f"exit {collector}\n")
    os.makedirs(os.path.join(base, "kettle_home"))   # Kitchen 要在自己的資料夾執行（相對路徑 launcher\...）
    open(os.path.join(base, "kettle_home", "Kitchen.bat"), "w", newline="\r\n").write(
        f'@echo off\necho kitchen %*>>"{log}"\necho %CD%>"{base}\\kitchen_cwd.txt"\n'
        'set L=%~3\necho kettle-stub-line>"%L:~9%"\n'          # 寫進 /logfile: 指定的檔案
        f'exit /b {kitchen}\n')
    open(os.path.join(base, "kettle", "monitor.kjb"), "w").write("<job/>")
    stub = 'import sys\nopen(r"{log}", "a").write("{name} " + " ".join(sys.argv[1:]) + "\\n")\nsys.exit({code})\n'
    open(os.path.join(base, "monitor_check.py"), "w").write(stub.format(log=log, name="monitor", code=monitor))
    open(os.path.join(base, "fill_check.py"), "w").write(stub.format(log=log, name="fill", code=0))
    r = subprocess.run(["cmd", "/c", os.path.join(base, bat), *args], stdin=subprocess.DEVNULL,
                       capture_output=True, text=True, errors="replace")
    calls = open(log).read().split("\n") if os.path.exists(log) else []
    calls = [c.strip() for c in calls if c.strip()]
    print(f"--- {name} (exit {r.returncode})\n{r.stdout}\ncalls: {calls}")
    scenario.code = r.returncode
    return r.stdout, calls


today = date.today()
yesterday = today - timedelta(days=1)

# ===== 每週：Kettle → monitor_check → fill_check，不撈 event log =====
out, calls = scenario("all_ok", args=("/nopause",))
assert scenario.code == 0, scenario.code
assert calls[0].startswith("kitchen /file:") and calls[1] == "monitor" and calls[2] == "fill", calls
assert not os.path.exists(os.path.join(tmp, "all_ok", "collector_args.json")), "weekly run must not collect event logs"
log_dir = os.path.join(tmp, "all_ok", iso(today), "logs")
day_log = os.path.join(log_dir, f"{today:%Y%m%d}.log")   # 全部寫在同一個每日 log
assert os.path.isfile(day_log), "day log not created"
text = open(day_log, encoding="utf-8-sig").read()
for s_ in ("===== run_weekly start", "[1/3] Exporting", "----- Kettle log -----",
           "kettle-stub-line", "----- end of Kettle log -----", "[2/3] Checking", "[3/3] Filling", "Done."):
    assert s_ in text, (s_, text)
assert "Collecting event logs" not in text, text
tmp_log = calls[0].split("/logfile:")[1].strip()
assert not os.path.exists(tmp_log), "Kettle temp log not removed"
cwd = open(os.path.join(tmp, "all_ok", "kitchen_cwd.txt")).read().strip()
assert os.path.normcase(cwd) == os.path.normcase(os.path.join(tmp, "all_ok", "kettle_home")), cwd
assert "Failed steps" not in out and "Done." in out, out

out, calls = scenario("kettle_failed", kitchen=1)
assert [c.split()[0] for c in calls] == ["kitchen", "fill"], calls   # monitor_check skipped
assert calls[1] == "fill --clear-monitor", calls
assert "Failed steps: Kettle" in out, out

out, calls = scenario("monitor_failed", monitor=1)
assert [c.split()[0] for c in calls] == ["kitchen", "monitor", "fill"], calls
assert calls[2] == "fill", calls   # 報表失敗不清空監控欄（fill_check 自己讀 Kettle CSV）
assert "monitor_check failed (exit code 1)" in out and "Failed steps" not in out, out

out, calls = scenario("no_config", config=False)   # config.json 讀不到 → 整個停止
assert calls == [] and scenario.code == 1, (calls, scenario.code)
assert "Cannot read" in out and "[1/3]" not in out, out

# ===== 每天：只撈昨天的 event log =====
out, calls = scenario("daily_ok", bat="run_daily.bat", args=("/nopause",))
assert calls == ["collector"] and scenario.code == 0, (calls, scenario.code)
args = json.load(open(os.path.join(tmp, "daily_ok", "collector_args.json"), encoding="utf-8"))
base_ok = os.path.join(tmp, "daily_ok")
assert args == {"OutDir": r"\\fileserver\中文資料夾\{week}\BOS",           # {week} 由撈取腳本換成週別
                "LogDir": os.path.join(base_ok, "{week}", "logs"),
                "ServerList": os.path.join(base_ok, "serverlist.txt"),
                "ExcludeFile": r"D:\SystemCheck\excluded_ids.txt",
                "StartTime": f"{yesterday:%Y-%m-%d}",                       # 昨天 00:00 ~ 今天 00:00
                "EndTime": f"{today:%Y-%m-%d}"}, args                          # 不傳 Days
text = open(os.path.join(base_ok, iso(today), "logs", f"{today:%Y%m%d}.log"), encoding="utf-8-sig").read()
assert "===== run_daily start" in text and f"[1/1] Collecting event logs of {yesterday:%Y-%m-%d}" in text, text
assert "Kettle" not in text and "Filling" not in text, text

out, calls = scenario("daily_no_events", collector=2, bat="run_daily.bat")   # exit 2 = no CSV → 正常結束
assert calls == ["collector"] and scenario.code == 0, (calls, scenario.code)
assert "No error/warning events after exclusion" in out, out

out, calls = scenario("daily_failed", collector=1, bat="run_daily.bat")
assert calls == ["collector"] and scenario.code == 1, (calls, scenario.code)
assert "Event log collection of" in out and "failed" in out, out

out, calls = scenario("daily_no_config", config=False, bat="run_daily.bat")
assert calls == [] and scenario.code == 1, (calls, scenario.code)

# ===== 真的撈取腳本經 run_weekly.ps1：config.json 的中文 + {week} 路徑、相對路徑 =====
real = os.path.join(tmp, "real")
shutil.rmtree(real, ignore_errors=True)
os.makedirs(real)
for f in ("EventLogCheck.ps1", "EventLogCheck_Local.ps1", "run_weekly.ps1"):
    shutil.copy(f, real)
open(os.path.join(real, "servers.txt"), "w").write("localhost\n")
open(os.path.join(real, "ex.txt"), "w").write("# test\n11\n")
week = iso(yesterday)   # CSV 的 {week} = 撈取那一天（昨天）所在的週
for collector, host in (("EventLogCheck.ps1", "LOCALHOST"), ("EventLogCheck_Local.ps1", os.environ["COMPUTERNAME"].upper())):
    json.dump({"log_dir": "記錄檔", "paths": {"csv_dir": "中文資料夾/{week}/BOS"},
               "weekly": {"collector": collector, "kitchen": "no_kitchen.bat", "kettle_job": "no.kjb"},
               "eventlog": {"server_list": "servers.txt", "exclude_file": "ex.txt", "days": 7}},
              open(os.path.join(real, "config.json"), "w", encoding="utf-8"), ensure_ascii=False)
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        os.path.join(real, "run_weekly.ps1"), "-Mode", "daily"],
                       capture_output=True, text=True, errors="replace")
    print(f"--- real {collector} (exit {r.returncode})\n{r.stdout}\n{r.stderr}")
    assert r.returncode == 0 and "[ERROR] Event log collection" not in r.stdout, r.returncode
    assert f"Period     : {yesterday:%Y-%m-%d} 00:00 ~ {today:%Y-%m-%d} 00:00" in r.stdout, r.stdout
    csv_dir = os.path.join(real, "中文資料夾", week, "BOS")
    if "No error/warning events after exclusion" not in r.stdout:   # 撈到事件才有 CSV
        names = [n.upper() for n in os.listdir(csv_dir)]
        assert f"{yesterday:%Y%m%d}_{host}.CSV" in names, (collector, names)   # 檔名 = 昨天的日期
logs = os.listdir(os.path.join(real, "記錄檔"))
assert any(n.endswith(".log") for n in logs), logs
log_text = "".join(open(os.path.join(real, "記錄檔", n), encoding="utf-8-sig").read() for n in logs if n.endswith(".log"))
assert "Excluded event IDs: 1" in log_text, log_text
print("RUN_WEEKLY TEST OK")
