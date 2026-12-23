# -*- coding: utf-8 -*-
"""
週檢小幫手：依每日撈取的 event log CSV 填寫系統檢核表，並把事件貼到問題追蹤表（每週執行一次）

流程:
1. 讀取「系統檢核問題追蹤.xlsx」的「可忽略事件ID」清單
2. 讀取每日 CSV（run_daily.bat 每天撈前一天，檔名 = 撈取那一天_伺服器名，例: 20261015_P3-WFA-AP01V.csv）
   - 讀「填表日前 eventlog.days 天」（預設 7 天，不含填表日當天）的檔案，例: 12/23 填表 → 12/16 ~ 12/22
   - 同一台伺服器多天合併：同一等級 + 事件 ID + 來源 + 記錄檔只留一筆，Count 加總、說明取最新那天的
   - 只讀「錯誤」「警告」（以及「重大」，算錯誤）的事件，「資訊」等其他等級全部略過
3. 檢核表：到第一欄找到同名伺服器那一列
   - 事件 ID 全部都在可忽略清單 → 「警告」「錯誤」兩欄都寫 O
   - 有 ID 不在清單 → 依等級在對應欄打 X，另一欄若沒有問題則寫 O；不在清單的事件寫進「備註」
     （格式: [錯誤] 1801 (Microsoft-Windows-TPM-WMI) 說明）
   - 每日 log 中有哪幾天沒撈到（撈取失敗、沒有完成的撈取紀錄）→ 沒問題的欄不能填 O，留空白，
     備註寫「[事件] 未完整撈取：10/14 撈取失敗（RPC 伺服器無法使用。）；10/16 沒有撈取紀錄」；X 照填
4. 問題追蹤表（系統檢核問題追蹤.xlsx）：合併後的錯誤/警告事件（含可忽略的事件）接在最後一筆資料下面
   依標題找欄位（工作表要先有標題列）：
   - Server Name：檔名中的伺服器名
   - 周：填表日所在的 ISO 週，格式 W+年後兩碼+週次（2026-10-16 → W2642）
   - 錯誤/警告、事件識別碼、記錄檔名稱、來源、事件內容：依 track.columns 對應 CSV 欄位
     （預設 LevelDisplayName / Id / LogName / ProviderName / Message）；追蹤表沒有的標題（例: 來源）略過並提醒
   - 可忽略：填入 COUNTIF 公式，事件識別碼在「可忽略事件ID」清單就顯示 V
   - 可能造成的影響、Action 等其他欄不動
   - 同一台伺服器、同一週別的舊資料會先刪除再貼上，重跑不會重複

需求套件: pip install pandas openpyxl
範本模式（config.json 的 check_sheet.template 有設定時）:
   - 每週產生完整檢核表到 check_sheet.output（路徑可用 {week}=W2642、{yy}=26、{ww}=42，資料夾會自動建立）
   - 當週檔已存在（重跑）就以它為底更新，保留手動填的內容；否則從範本產生
   - 有底色的格子（灰、黑、黃…）與合併儲存格不填
   - 這幾天都撈到、又沒有事件的伺服器，事件檢視器兩欄填 O O；防毒軟體欄填 O
   - eventlog.server_list（撈取用的伺服器清單）有設定時：範本中不在清單的伺服器整列不動
     （事件、防毒、連結、監控、備註都保持範本 / 當週檔原樣）；清單中的伺服器在檢核表找不到會提醒
     （weekly.collector 是 EventLogCheck_Local.ps1 時不檢查清單與每日撈取紀錄；清單讀不到時提醒並全部照填）
   - 連結欄：有設定 check_sheet.link_target 時，每一列的超連結由程式產生
     （例: //server/share/System Check/{week}/Reference/BOS，可用 {week}/{yy}/{ww}/{host}）；
     link_text 設定顯示文字，null = 沿用範本原本文字並換週別（空白格顯示最後一層資料夾名稱）
     沒設定 link_target 時，只把範本既有連結的 W2640 → 本週 W2642、_W40 → _W42

用法:
    python fill_check.py [--date 2026-10-16 | --week W2642] [--clear-monitor]
    --date：當成在這一天填表（重跑過去某週用）；--week：那一週中與今天同一個星期幾；都沒給 = 今天
    --clear-monitor：Kettle 失敗時由 run_weekly.bat 加上，範本打 O 的監控格子清空
    python fill_check.py <csv資料夾> <檢核表xlsx> <追蹤表xlsx>   （有給的參數會取代設定檔的路徑）

設定檔: config.json，依序找本程式同資料夾、上一層（D:/SystemCheck/config.json，與 Kettle、monitor_check 共用）
    paths.csv_dir                             每日 CSV 資料夾（可用 {week}/{yy}/{ww}，例: .../System Check/{week}/Reference/BOS；
                                              {week} = 撈取那一天所在的週，跨週時兩個資料夾都會讀）
    eventlog.days                             每週填表讀幾天的每日 CSV（預設 7）
    eventlog.server_list                      撈取用的伺服器清單（與 EventLogCheck.ps1 共用），不在清單的列不動
    paths.check_xlsx                          要填寫 O/X 的檢核表（BOS_SystemCheck.xlsx）
                                              路徑中可寫 {week}，會換成 CSV 的週別（例: BOS_..._{week}.xlsx → _W2642.xlsx）
    paths.track_xlsx                          問題追蹤表（系統檢核問題追蹤.xlsx），可忽略清單也從這裡讀
    ignore_list.sheet / id_column             可忽略事件ID 的工作表與欄位
    csv.id_column / level_column / desc_column  CSV 的 ID、警告/錯誤分類、說明欄位
    csv.provider_column                       CSV 的事件來源欄位（預設 ProviderName，舊版 CSV 沒有也可以）
    check_sheet.sheet                         工作表名稱，null = 第一個工作表
    check_sheet.header_row                    標題列在第幾列
    check_sheet.warn/error/note_header        警告、錯誤、備註欄的標題
    check_sheet.output                        另存路徑，null = 直接覆寫檢核表
    track.sheet                               工作表名稱；null = 第一個工作表
    track.header_row                          標題列在第幾列
    track.host_header / week_header           伺服器、週別欄的標題
    track.columns                             追蹤表標題 → CSV 欄位名稱
    track.ignore_header                       可忽略欄的標題，null = 不填
    track.output                              另存路徑，null = 直接覆寫追蹤表
    wait_if_open.retry_seconds / max_wait_minutes
                                              Excel 被別人開著時，每幾秒重試、最多等幾分鐘（0 = 不等）；
                                              超時未存檔以結束碼 3 結束，重跑是安全的
    monitor.csv_dir                           Kettle 匯出的監控 CSV 資料夾（例: D:/SystemCheck/{yyyy}-W{ww}），沒設定就不填監控欄
    monitor.columns                           檢核表監控欄標題 → CSV 欄位（CPU→cpu、Memory→memory、Disk 2→disk2…）
    monitor.trend                             持續上升門檻，null = 用 monitor_check 的預設（每天平均）
    monitor.x_over_minutes                    連續超過 spec 幾分鐘以上才填 X（預設 5）
    monitor.days / max_missing_minutes        資料量比 days 天（預設 7）少了 max_missing_minutes 分鐘以上（預設 1440 = 一天）
                                              → O/X 照填，備註寫「[監控] 資料量不足…」並提醒
                                              只填範本中打 O 的格子：連續超過 spec ≥ 5 分鐘 → X，否則 O；打 O 但沒數據 → 空白；
                                              超標、持續上升、沒數據寫進備註（[監控] 開頭，重跑時先移除再寫）
    log_dir                                   log 資料夾，省略 = logs，可用 {week}/{yy}/{ww}（依日期命名，例: 20261016.log；同一天多次執行附加在同一檔）
    路徑可用絕對路徑（例: D:/週檢/BOS_SystemCheck.xlsx 或 \\\\server\\share\\週檢\\csv），
    JSON 裡的反斜線要寫兩次（\\），或改用正斜線 /
    相對路徑以 config.json 所在資料夾為基準
"""
import sys
import glob
import json
import os
import re
import time
import traceback
from datetime import date, datetime, timedelta
import pandas as pd
import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font

# ===== 讀取設定檔 =====
# 輸出被導向檔案或非中文系統時，顯示不了的字以 ? 代替，不讓程式中斷
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(errors="replace")
    except (AttributeError, ValueError):
        pass


def _base_dir():
    """程式所在資料夾；包成執行檔（PyInstaller）時是 exe 所在資料夾"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def find_config(app_dir):
    """config.json：程式同資料夾 → 上一層（D:\\SystemCheck\\config.json，Kettle / monitor_check / fill_check 共用）
    回傳 (找到的路徑或第一個候選, 所有候選)"""
    cands = [os.path.join(app_dir, "config.json"), os.path.join(os.path.dirname(app_dir), "config.json")]
    return next((p for p in cands if os.path.isfile(p)), cands[0]), cands


CONFIG_PATH, CONFIG_CANDIDATES = find_config(_base_dir())
BASE_DIR = os.path.dirname(CONFIG_PATH)  # 相對路徑以設定檔所在資料夾為基準


def _path(p):
    return os.path.join(BASE_DIR, p) if p else p


try:
    with open(CONFIG_PATH, encoding="utf-8-sig") as f:
        _cfg = json.load(f)
except Exception as _e:
    if __name__ != "__main__":
        raise
    # 設定檔讀不到時還不知道 log_dir，log 寫在預設的 logs 資料夾
    _msg = (f"[ERROR] Cannot read config file {CONFIG_PATH}: {type(_e).__name__}: {_e}"
            + ("" if os.path.isfile(CONFIG_PATH) else f"\n        (looked for: {', '.join(CONFIG_CANDIDATES)})"))
    print(_msg)
    os.makedirs(os.path.join(BASE_DIR, "logs"), exist_ok=True)
    with open(os.path.join(BASE_DIR, "logs", f"{datetime.now():%Y%m%d}.log"),
              "a", encoding="utf-8") as _f:
        _f.write(f"\n===== {datetime.now():%Y-%m-%d %H:%M:%S} =====\n" + _msg + "\n\n" + traceback.format_exc())
    sys.exit(1)

# 舊版設定檔沒有 paths 區段時，沿用 csv.dir / check_sheet.xlsx / track.xlsx
_paths = _cfg.get("paths", {})
CSV_DIR    = _path(_paths.get("csv_dir") or _cfg["csv"].get("dir"))
CHECK_XLSX = _path(_paths.get("check_xlsx") or _cfg["check_sheet"].get("xlsx"))
TRACK_XLSX = _path(_paths.get("track_xlsx") or _cfg["track"].get("xlsx"))

IGNORE_XLSX   = TRACK_XLSX
IGNORE_SHEET  = _cfg["ignore_list"]["sheet"]
IGNORE_COLUMN = _cfg["ignore_list"]["id_column"]

CSV_ID_COLUMN    = _cfg["csv"]["id_column"]
CSV_LEVEL_COLUMN = _cfg["csv"]["level_column"]
CSV_DESC_COLUMN  = _cfg["csv"]["desc_column"]
CSV_PROVIDER_COLUMN = _cfg["csv"].get("provider_column", "ProviderName")  # 事件來源（舊版 CSV 沒有這欄也可以）

CHECK_SHEET  = _cfg["check_sheet"]["sheet"]
HEADER_ROW   = _cfg["check_sheet"]["header_row"]
WARN_HEADER  = _cfg["check_sheet"]["warn_header"]
ERROR_HEADER = _cfg["check_sheet"]["error_header"]
NOTE_HEADER  = _cfg["check_sheet"]["note_header"]
OUTPUT_XLSX  = _path(_cfg["check_sheet"]["output"])
# 範本模式：有設定 template 時，每週從範本（或已存在的當週檔）產生完整檢核表存到 output
TEMPLATE_XLSX    = _path(_cfg["check_sheet"].get("template"))
ANTIVIRUS_HEADER = _cfg["check_sheet"].get("antivirus_header")
LINK_HEADER      = _cfg["check_sheet"].get("link_header")
# 連結規則：有設定 link_target 時，每一列的超連結由程式產生（可用 {week}/{yy}/{ww}/{host}）
LINK_TARGET      = _cfg["check_sheet"].get("link_target")
LINK_TEXT        = _cfg["check_sheet"].get("link_text")

TRACK_SHEET      = _cfg["track"]["sheet"]
TRACK_HEADER_ROW = _cfg["track"].get("header_row", 1)
HOST_HEADER      = _cfg["track"]["host_header"]
WEEK_HEADER      = _cfg["track"]["week_header"]
TRACK_COLUMNS    = _cfg["track"].get("columns") or {
    "錯誤/警告": CSV_LEVEL_COLUMN, "事件識別碼": CSV_ID_COLUMN,
    "記錄檔名稱": "LogName", "來源": CSV_PROVIDER_COLUMN, "事件內容": CSV_DESC_COLUMN}
IGNORE_HEADER    = _cfg["track"].get("ignore_header", "可忽略")
# 追蹤表中放事件 ID 的欄（可忽略公式用）
TRACK_ID_HEADER  = next((h for h, c in TRACK_COLUMNS.items() if c == CSV_ID_COLUMN), None)
TRACK_OUTPUT = _path(_cfg["track"]["output"])

LOG_DIR = _path(_cfg.get("log_dir") or "logs")

# 撈取用的伺服器清單（與 EventLogCheck.ps1 共用）：範本中不在清單的伺服器沒撈過，不能填 O O
# 撈取腳本是 EventLogCheck_Local.ps1（只撈本機，不用清單）或沒設定時不檢查
_collector = os.path.basename(str((_cfg.get("weekly") or {}).get("collector") or "EventLogCheck.ps1"))
IS_LOCAL_COLLECTOR = _collector.lower().startswith("eventlogcheck_local")
SERVER_LIST = None if IS_LOCAL_COLLECTOR else _path((_cfg.get("eventlog") or {}).get("server_list"))
# 每天撈一次 event log（run_daily.bat，檔名日期 = 撈取的那一天），每週填表時讀「填表日前 days 天」的每日 CSV
EVENT_DAYS = int((_cfg.get("eventlog") or {}).get("days") or 7)

# 監控數據（Kettle 匯出的每台主機 CSV）→ 檢核表 CPU/Memory/... 欄；沒有 monitor 設定就不做
_mon = _cfg.get("monitor") or {}
MONITOR_CSV_DIR = _path(_mon.get("csv_dir"))
MONITOR_COLUMNS = _mon.get("columns") or {"CPU": "cpu", "Memory": "memory", "SWAP": "swap",
                                          "Disk 1": "disk1", "Disk 2": "disk2", "Disk 3": "disk3"}
MONITOR_TREND   = _mon.get("trend")
MONITOR_X_MINUTES = int(_mon.get("x_over_minutes", 5))  # 連續超過 spec 幾分鐘以上才填 X
MONITOR_DAYS    = float(_mon.get("days") or 7)                    # Kettle 撈幾天，資料量檢查的基準
MONITOR_MAX_MISSING = int(_mon.get("max_missing_minutes") or 1440)  # 少了幾分鐘以上算資料量不足（預設一天）
MONITOR_NOTE    = "[監控]"  # 備註中監控的行以此開頭，重跑時先移除再寫

# Excel 被別人開著（鎖住）時：每 retry_seconds 秒重試，最多等 max_wait_minutes 分鐘（0 = 不等）
_wait = _cfg.get("wait_if_open") or {}
RETRY_SECONDS    = float(_wait.get("retry_seconds", 300))
MAX_WAIT_MINUTES = float(_wait.get("max_wait_minutes", 120))
EXIT_LOCKED = 3
# ======================

# 事件等級（CSV 等級欄位的值，不分大小寫）；不在這兩組的等級（例: 資訊）一律不讀
ERROR_LEVELS = {"錯誤", "重大", "error", "critical"}
WARN_LEVELS  = {"警告", "warning"}
# 確定可以略過的等級；其他沒見過的值（例如編碼錯誤的亂碼）會提出警告，避免錯誤被默默略過
SKIP_LEVELS  = {"資訊", "詳細資訊", "詳細", "information", "verbose", ""}


def level_kind(level):
    """回傳 "error" / "warn" / None（資訊等其他等級）"""
    lv = str(level).strip().lower() if pd.notna(level) else ""
    if lv in ERROR_LEVELS:
        return "error"
    if lv in WARN_LEVELS:
        return "warn"
    return None


def keep_warn_error(df):
    """只留下錯誤/警告的列，回傳 (過濾後的 df, 略過筆數, 無法辨識的等級值)"""
    if CSV_LEVEL_COLUMN not in df.columns:
        raise KeyError(f"Column '{CSV_LEVEL_COLUMN}' not found, columns: {list(df.columns)}")
    levels = df[CSV_LEVEL_COLUMN]
    mask = levels.map(level_kind).notna()
    unknown = sorted({str(v).strip() for v in levels[~mask].dropna()
                      if str(v).strip().lower() not in SKIP_LEVELS})
    return df[mask].reset_index(drop=True), int((~mask).sum()), unknown


def norm(v):
    """統一 ID 格式：去空白、去掉 Excel 讀成 float 的 .0"""
    if pd.isna(v):
        return None
    s = str(v).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s or None


def read_csv_any(path):
    """依序嘗試常見編碼（含 Big5/CP950）"""
    for enc in ("utf-8-sig", "cp950", "big5", "utf-8"):
        try:
            df = pd.read_csv(path, dtype=str, encoding=enc)
            df.columns = df.columns.str.strip()
            return df
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Cannot detect file encoding: {path}")


def load_ignore_ids(xlsx_path):
    df = pd.read_excel(xlsx_path, sheet_name=IGNORE_SHEET, dtype=str)
    df.columns = df.columns.str.strip()
    if IGNORE_COLUMN not in df.columns:
        raise KeyError(f"Ignore list: column '{IGNORE_COLUMN}' not found, columns: {list(df.columns)}")
    ids = set()
    for v in df[IGNORE_COLUMN]:
        # 若一格內有多個 ID（以逗號/換行分隔）也一併拆開
        if pd.isna(v):
            continue
        for part in str(v).replace("\n", ",").replace("、", ",").split(","):
            n = norm(part)
            if n:
                ids.add(n)
    return ids


# ---------- 檢核表 O/X ----------

def find_columns(ws, optional=()):
    """依標題文字找出 警告/錯誤/備註（以及 optional 中有設定的欄）的欄號"""
    headers = {str(c.value).strip(): c.column for c in ws[HEADER_ROW] if c.value is not None}
    cols = {}
    for h in (WARN_HEADER, ERROR_HEADER, NOTE_HEADER) + tuple(h for h in optional if h):
        if h not in headers:
            raise KeyError(f"Check sheet: header '{h}' not found, headers: {list(headers)}")
        cols[h] = headers[h]
    return cols


def is_shaded(cell):
    """有底色（灰、黑、黃…）或是合併儲存格 → True，這種格子不填"""
    if isinstance(cell, MergedCell):
        return True
    fill = cell.fill
    if fill is None or fill.fill_type in (None, "none"):
        return False
    if fill.fill_type != "solid":
        return True  # 花紋底色
    c = fill.fgColor
    if c is None:
        return False
    if c.type == "rgb":
        return str(c.rgb).upper()[-6:] != "FFFFFF"
    if c.type == "theme":
        return not (c.theme == 0 and not c.tint)  # theme 0 = 白色
    if c.type == "indexed":
        return c.indexed not in (9, 64)  # 9 = 白色, 64 = 系統預設
    return True


def set_cell(ws, row, col, value):
    """格子沒有底色才寫入，回傳是否有寫"""
    cell = ws.cell(row=row, column=col)
    if is_shaded(cell):
        return False
    cell.value = value
    return True


def update_week_tokens(text, week):
    """W2640 → W2642、_W40 → _W42（week 例: W2642）"""
    text = re.sub(r"W\d{4}(?!\d)", week, text)
    return re.sub(r"(?<!\d)W\d{2}(?!\d)", "W" + week[3:5], text)


def week_path(path, week):
    """路徑中的 {week}/{yyyy}/{yy}/{ww} 換成週別，例: W2642 / 2026 / 26 / 42
    Kettle 的週資料夾 %x-W%v（2026-W42）= {yyyy}-W{ww}"""
    return (path.replace("{week}", week).replace("{yyyy}", "20" + week[1:3])
            .replace("{yy}", week[1:3]).replace("{ww}", week[3:5]))


def find_host_rows(ws):
    """第一欄的伺服器名稱 → 列號（不分大小寫）"""
    rows = {}
    for r in range(HEADER_ROW + 1, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v is not None and str(v).strip():
            rows[str(v).strip().upper()] = r
    return rows


def load_server_list(week):
    """eventlog.server_list → {伺服器(大寫)}；沒設定 → (None, None)；讀不到 → (None, 警告訊息)
    格式同 EventLogCheck.ps1：一行一台，空白行與 # 開頭略過"""
    if not SERVER_LIST:
        return None, None
    path = week_path(SERVER_LIST, week)
    for enc in ("utf-8-sig", "cp950"):
        try:
            with open(path, encoding=enc) as f:
                lines = [ln.strip() for ln in f]
            break
        except UnicodeDecodeError:
            continue
        except OSError as e:
            return None, f"cannot read server list {path} ({e.strerror or e}), not checked against it"
    else:
        return None, f"cannot read server list {path} (unknown encoding), not checked against it"
    hosts = {ln.upper() for ln in lines if ln and not ln.startswith("#")}
    if not hosts:
        return None, f"server list {path} is empty, not checked against it"
    return hosts, None


def check_csv(df, ignore_ids):
    """回傳 (有警告, 有錯誤, 備註文字)；df 已只含錯誤/警告，只計算不在可忽略清單的事件"""
    for col in (CSV_ID_COLUMN, CSV_LEVEL_COLUMN, CSV_DESC_COLUMN):
        if col not in df.columns:
            raise KeyError(f"Column '{col}' not found, columns: {list(df.columns)}")

    has_warn = has_error = False
    notes = []
    seen = set()
    for _, row in df.iterrows():
        eid = norm(row[CSV_ID_COLUMN])
        if not eid or eid in ignore_ids:
            continue
        level = str(row[CSV_LEVEL_COLUMN]).strip() if pd.notna(row[CSV_LEVEL_COLUMN]) else ""
        desc = str(row[CSV_DESC_COLUMN]).strip() if pd.notna(row[CSV_DESC_COLUMN]) else ""
        prov = row.get(CSV_PROVIDER_COLUMN)
        prov = str(prov).strip() if prov is not None and pd.notna(prov) else ""
        if level_kind(level) == "error":
            has_error = True
        else:
            has_warn = True
        key = (level, eid, prov, desc)
        if key not in seen:  # 同一事件重複出現只記一次
            seen.add(key)
            notes.append(f"[{level}] {eid}" + (f" ({prov})" if prov else "") + f" {desc}".rstrip())
    return has_warn, has_error, "\n".join(notes)


def merge_events(dfs):
    """同一台伺服器多天的 CSV 合併成一份：同一等級 + 事件 ID + 來源 + 記錄檔只留一列，
    Count 加總、TimeCreated 取最新、說明取最新那天的"""
    dfs = [d for d in dfs if len(d)]
    if not dfs:
        return pd.DataFrame(columns=[CSV_LEVEL_COLUMN, CSV_ID_COLUMN, CSV_DESC_COLUMN])
    df = pd.concat(dfs, ignore_index=True)
    if len(dfs) == 1:
        return df
    keys = [c for c in (CSV_LEVEL_COLUMN, CSV_ID_COLUMN, CSV_PROVIDER_COLUMN, "LogName") if c in df.columns]
    order = "TimeCreated" if "TimeCreated" in df.columns else None
    rows, index = [], {}
    for _, row in df.iterrows():
        k = tuple("" if pd.isna(row[c]) else str(row[c]).strip() for c in keys)
        cnt = pd.to_numeric(row.get("Count"), errors="coerce") if "Count" in df.columns else 1
        cnt = 1 if pd.isna(cnt) else int(cnt)
        if k not in index:
            index[k] = len(rows)
            rows.append(dict(row) | ({"Count": cnt} if "Count" in df.columns else {}))
            continue
        cur = rows[index[k]]
        newer = order and str(row[order] if pd.notna(row[order]) else "") > str(cur[order] if pd.notna(cur[order]) else "")
        if newer:
            total = cur.get("Count", 0)
            rows[index[k]] = cur = dict(row)
            if "Count" in df.columns:
                cur["Count"] = total
        if "Count" in df.columns:
            cur["Count"] += cnt
    out = pd.DataFrame(rows, columns=df.columns)
    if "Count" in out.columns:
        out["Count"] = out["Count"].astype(str)
    return out


def write_check_row(ws, cols, r, has_warn, has_error, note, gaps=None):
    """把事件結果寫進檢核表一列（有底色的格子不寫）
    gaps = [(日期, 原因)]：有幾天沒撈到（撈取失敗 / 沒有撈取紀錄）→ 沒問題的欄不能填 O，留空白，備註寫哪幾天"""
    set_cell(ws, r, cols[WARN_HEADER], "X" if has_warn else (None if gaps else "O"))
    set_cell(ws, r, cols[ERROR_HEADER], "X" if has_error else (None if gaps else "O"))
    lines = [note] if note else []
    if gaps:
        lines.append(gap_note(gaps))
    text = "\n".join(lines)
    if set_cell(ws, r, cols[NOTE_HEADER], text or None) and text:
        ws.cell(row=r, column=cols[NOTE_HEADER]).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")


def gap_note(gaps):
    """[(日期, 原因)] → 「[事件] 未完整撈取：10/14、10/15 撈取失敗（RPC…）；10/16 沒有撈取紀錄」"""
    by_reason = {}
    for d, why in sorted(gaps):
        by_reason.setdefault(why, []).append(f"{d:%m/%d}")
    return f"{EVENT_NOTE} 未完整撈取：" + "；".join(f"{'、'.join(ds)} {why}" for why, ds in by_reason.items())


HOSTNAME_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]*$")
HYPERLINK_FORMULA_TEXT = re.compile(r',\s*"([^"]*)"\s*\)\s*$')


def set_link(cell, host, week):
    """依 link_target / link_text 規則設定超連結；link_text 為 null 時沿用格子原本文字（換週別）"""
    render = lambda s: week_path(s, week).replace("{host}", host)
    target = render(LINK_TARGET).replace("/", "\\")
    old = cell.value if isinstance(cell.value, str) else ""
    if LINK_TEXT:
        text = render(LINK_TEXT)
    elif old.upper().startswith("=HYPERLINK("):
        m = HYPERLINK_FORMULA_TEXT.search(old)  # =HYPERLINK("路徑","顯示文字") 取顯示文字
        text = update_week_tokens(m.group(1), week) if m else target.rstrip("\\").split("\\")[-1]
    elif old.strip():
        text = update_week_tokens(old, week)
    else:
        text = target.rstrip("\\").split("\\")[-1]  # 空白格顯示最後一層資料夾名稱，例: BOS
    cell.value = text
    cell.hyperlink = target
    f = cell.font
    if not f.underline:  # 沒有連結樣式時改成藍字底線，其他字型設定保留
        cell.font = Font(name=f.name, size=f.size, bold=f.bold, italic=f.italic,
                         underline="single", color="FF0563C1")


def finalize_row(ws, cols, r, host, week):
    """範本模式：防毒填 O、連結改成本週"""
    if ANTIVIRUS_HEADER:
        set_cell(ws, r, cols[ANTIVIRUS_HEADER], "O")
    if LINK_HEADER:
        cell = ws.cell(row=r, column=cols[LINK_HEADER])
        if is_shaded(cell):
            return
        if LINK_TARGET:
            set_link(cell, host, week)
            return
        if isinstance(cell.value, str):
            cell.value = update_week_tokens(cell.value, week)
        if cell.hyperlink is not None:
            if cell.hyperlink.target:
                cell.hyperlink.target = update_week_tokens(cell.hyperlink.target, week)
            if cell.hyperlink.display:
                cell.hyperlink.display = update_week_tokens(cell.hyperlink.display, week)


EVENT_NOTE = "[事件]"
FAIL_LINE = re.compile(r"^\s*FAILED:\s*(\S+)")
FAIL_REASON = re.compile(r"^\s*\[ERROR\]\s+(\S+)\s+(cannot list event logs: .*|cannot write CSV.*)$")
RUN_START = re.compile(r"^===== EventLogCheck start (\d{4}-\d\d-\d\d \d\d:\d\d:\d\d) =====")
RUN_PERIOD = re.compile(r"^Period\s*:\s*(\d{4}-\d\d-\d\d \d\d:\d\d) ~ (\d{4}-\d\d-\d\d \d\d:\d\d)")
NO_RUN = "沒有撈取紀錄"


def collect_coverage(days):
    """每日 log 中 EventLogCheck 的執行紀錄 → 每一天的撈取結果
    回傳 ({日期: None（沒有完成的撈取）或 {伺服器(大寫): 失敗原因}}, 讀過的 log 檔)
    - 一次執行 = "EventLogCheck start" 到 "EventLogCheck done/FAILED"；沒有結束行的（中斷、設定錯誤）不算
    - 執行的 Period 完整涵蓋那一天（00:00 ~ 隔天 00:00）才算撈過那一天；同一天撈過多次以最後一次為準"""
    first, last = min(days), max(days)
    folders = {week_path(LOG_DIR, week_label(first + timedelta(days=i))) for i in range((last - first).days + 2)}
    paths = []
    for folder in sorted(folders):
        for p in glob.glob(os.path.join(folder, "*.log")):
            m = re.fullmatch(r"(\d{8})\.log", os.path.basename(p))
            if m:
                try:
                    d = datetime.strptime(m.group(1), "%Y%m%d").date()
                except ValueError:
                    continue
                if d >= first:   # 撈取在隔天（或之後補撈）執行，log 日期 ≥ 第一天
                    paths.append(p)
    runs = []   # (開始時間, 期間起, 期間迄, {伺服器: 原因})
    for path in sorted(paths):
        try:
            lines = open(path, encoding="utf-8-sig", errors="replace").read().splitlines()
        except OSError:
            continue
        cur = None
        for line in lines:
            m = RUN_START.match(line)
            if m:
                cur = {"start": datetime.strptime(m.group(1), "%Y-%m-%d %H:%M:%S"), "period": None,
                       "reasons": {}, "failed": set()}
                continue
            if cur is None:
                continue
            m = RUN_PERIOD.match(line)
            if m:
                cur["period"] = tuple(datetime.strptime(x, "%Y-%m-%d %H:%M") for x in m.groups())
                continue
            m = FAIL_REASON.match(line)
            if m:
                msg = m.group(2)
                cur["reasons"][m.group(1).upper()] = msg.split(": ", 1)[1].strip() if ": " in msg else msg.strip()
                continue
            m = FAIL_LINE.match(line)
            if m:
                cur["failed"].add(m.group(1).upper())
                continue
            if line.startswith("===== EventLogCheck ") and "start" not in line:   # 這次撈取結束
                if cur["period"]:
                    runs.append((cur["start"], *cur["period"],
                                 {h: cur["reasons"].get(h) or "見 log" for h in cur["failed"]}))
                cur = None
    status = {}
    for d in days:
        d0 = datetime(d.year, d.month, d.day)
        cover = [r for r in runs if r[1] <= d0 and r[2] >= d0 + timedelta(days=1)]
        status[d] = max(cover, key=lambda r: r[0])[3] if cover else None
    return status, paths


def host_gaps(host, coverage):
    """這台伺服器沒撈到的日子 → [(日期, 原因)]；coverage 為 None（不檢查）時回傳 []"""
    if coverage is None:
        return []
    gaps = []
    for d, failed in coverage.items():
        if failed is None:
            gaps.append((d, NO_RUN))
        elif host.upper() in failed:
            gaps.append((d, f"撈取失敗（{failed[host.upper()]}）"))
    return gaps


# ---------- 監控數據 ----------

def monitor_marks(path):
    """template（或檢核表）中監控欄有打 O/X 的格子 → {伺服器(大寫): [欄位標題]}；
    範本模式一律讀範本：重跑時當週檔的 O 已換成結果，沒數據的格子也被清空"""
    wb = openpyxl.load_workbook(path)
    ws = wb[CHECK_SHEET] if CHECK_SHEET else wb.worksheets[0]
    cols = monitor_columns(ws)
    marks = {}
    for host, r in find_host_rows(ws).items():
        heads = [h for h, c in cols.items() if str(ws.cell(row=r, column=c).value or "").strip().upper() in ("O", "X")]
        if heads:
            marks[host] = heads
    return marks


def monitor_columns(ws):
    """監控欄標題 → 欄號（檢核表沒有的標題略過）
    標題整段相同或第一行相同都算，例: 「Disk 1\n(C槽、[/])」對應設定的「Disk 1」"""
    cols = {}
    for c in ws[HEADER_ROW]:
        if c.value is None:
            continue
        text = str(c.value).strip()
        for key in (text, text.splitlines()[0].strip()):
            if key in MONITOR_COLUMNS and key not in cols:
                cols[key] = c.column
    return cols


def clear_monitor(marks):
    """監控步驟失敗或沒有資料：打 O 的監控格子全部清空、不寫 [監控] 備註"""
    return {host: ({h: None for h in heads}, []) for host, heads in marks.items()}


def plan_monitor(week, marks, problems):
    """分析本週監控 CSV → {伺服器: ({欄位標題: "O"/"X"/None}, [備註])}；資料夾不存在 → 全部清空"""
    import monitor_check as mc
    csv_dir = week_path(MONITOR_CSV_DIR, week)
    if not os.path.isdir(csv_dir):
        print(f"\n[WARN] Monitor CSV folder not found: {csv_dir} - monitor columns cleared")
        problems.append(("monitor", f"WARN: monitor CSV folder not found ({csv_dir}), monitor columns cleared"))
        return clear_monitor(marks)
    hosts = mc.analyze_folder(csv_dir, mc.trend_config(MONITOR_TREND), MONITOR_X_MINUTES,
                              MONITOR_DAYS, MONITOR_MAX_MISSING)
    print(f"\nMonitor CSV folder: {csv_dir} ({len(hosts)} files)")
    for host, h in hosts.items():
        if h.get("error"):
            print(f"  [WARN] {host}: {h['error']}")
            problems.append((f"monitor {host}", f"WARN: {h['error']}"))
        elif h.get("low_data"):
            print(f"  [WARN] {host}: {mc.volume_text(h['low_data'])}")
            problems.append((f"monitor {host}", f"WARN: {mc.volume_text(h['low_data'])}"))
    plan = {}
    for host, heads in sorted(marks.items()):
        res = {r["metric"]: r for r in hosts.get(host, {}).get("rows", [])}
        values, notes = {}, []
        for head in heads:
            r = res.get(MONITOR_COLUMNS[head])
            if r is None or r["result"] == "NO DATA":
                values[head] = None  # 有打 O 但沒有數據：留空白，備註提醒
                notes.append(f"{MONITOR_NOTE} {head} 無監控資料")
                continue
            # 超過 spec 且連續 ≥ MONITOR_X_MINUTES 分鐘才填 X；較短的超標與持續上升只寫備註
            values[head] = "X" if r.get("longest_over_min", 0) >= MONITOR_X_MINUTES else "O"
            note = mc.note_text(r, head)
            if note:
                notes.append(note)
        low = hosts.get(host, {}).get("low_data")
        if low and any(v is not None for v in values.values()):
            notes.append(mc.volume_note(low))  # O/X 照填，備註提醒這週資料不完整
        plan[host] = (values, notes)
        print(f"  {host}: " + " ".join(f"{h}={v or '-'}" for h, v in values.items()))
        for n in notes:
            print(f"    {n}")
    return plan


def write_monitor(ws, host_rows, plan, note_col, skip=()):
    """把 plan_monitor 的結果寫進檢核表；備註先移除舊的 [監控] 行再附加；skip = 不動的伺服器（不在 server list）"""
    cols = monitor_columns(ws)
    for host, (values, notes) in plan.items():
        r = host_rows.get(host)
        if r is None or host in skip:
            continue
        for head, v in values.items():
            if head in cols:
                set_cell(ws, r, cols[head], v)
        cell = ws.cell(row=r, column=note_col)
        old = [ln for ln in str(cell.value or "").split("\n") if ln.strip() and not ln.startswith(MONITOR_NOTE)]
        text = "\n".join(old + notes)
        if set_cell(ws, r, note_col, text or None) and text:
            cell.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")


# ---------- 問題追蹤表 ----------

def parse_filename(path):
    """檔名拆出 (伺服器名, 日期)，例: 20261015_P3-WFA-AP01V.csv → (P3-WFA-AP01V, 2026-10-15)"""
    name = os.path.splitext(os.path.basename(path))[0].strip()
    m = re.match(r"^(\d{8})_(.+)$", name)
    if m:
        try:
            return m.group(2).strip(), datetime.strptime(m.group(1), "%Y%m%d").date()
        except ValueError:
            pass
    return re.sub(r"^\d+_", "", name), date.today()


def week_label(d):
    """ISO 週次，例: 2026-10-15 → W2642"""
    year, week, _ = d.isocalendar()
    return f"W{year % 100:02d}{week:02d}"


def get_track_sheet(wb):
    if not TRACK_SHEET:
        return wb.worksheets[0]
    if TRACK_SHEET not in wb.sheetnames:
        raise KeyError(f"Tracking file: sheet '{TRACK_SHEET}' not found, sheets: {wb.sheetnames}")
    return wb[TRACK_SHEET]


def track_columns(ws):
    """依標題找出追蹤表各欄欄號：伺服器、週別、事件識別碼必須有；其他 CSV 對應欄（例: 來源）沒有就略過並提醒；
    可忽略欄（可省略）。回傳 (欄號, 可忽略欄, 略過的標題)"""
    headers = {re.sub(r"\s+", "", str(c.value)): c.column
               for c in ws[TRACK_HEADER_ROW] if c.value is not None}
    need = [HOST_HEADER, WEEK_HEADER] + ([TRACK_ID_HEADER] if TRACK_ID_HEADER else [])
    missing = [h for h in need if re.sub(r"\s+", "", h) not in headers]
    if missing:
        raise KeyError(f"Tracking sheet: headers {missing} not found, headers: {list(headers)}")
    cols = {h: headers[re.sub(r"\s+", "", h)] for h in need + list(TRACK_COLUMNS) if re.sub(r"\s+", "", h) in headers}
    absent = [h for h in TRACK_COLUMNS if h not in cols]
    ignore_col = headers.get(re.sub(r"\s+", "", IGNORE_HEADER)) if IGNORE_HEADER else None
    return cols, ignore_col, absent


def delete_existing(ws, cols, host, week):
    """刪除同一伺服器、同一週別的舊資料（由下往上刪才不會錯位）"""
    removed = 0
    for r in range(ws.max_row, TRACK_HEADER_ROW, -1):
        h = ws.cell(row=r, column=cols[HOST_HEADER]).value
        w = ws.cell(row=r, column=cols[WEEK_HEADER]).value
        if h is not None and str(h).strip().upper() == host.upper() and str(w).strip() == week:
            ws.delete_rows(r)
            removed += 1
    return removed


def last_data_row(ws, cols):
    """伺服器欄最後一個有值的列號（可忽略欄預先拉好的公式不算資料）"""
    for r in range(ws.max_row, TRACK_HEADER_ROW, -1):
        if ws.cell(row=r, column=cols[HOST_HEADER]).value not in (None, ""):
            return r
    return TRACK_HEADER_ROW


def cell_value(v):
    """CSV 值轉成儲存格值；純數字（例: 事件 Id）存成數字，避免 Excel 顯示「以文字儲存的數字」"""
    if pd.isna(v):
        return None
    s = str(v)
    return int(s) if s.strip().isdigit() and len(s.strip()) < 15 else s


def paste_csv(ws, cols, df, host, week):
    removed = delete_existing(ws, cols, host, week)
    r = last_data_row(ws, cols) + 1
    for _, row in df.iterrows():
        ws.cell(row=r, column=cols[HOST_HEADER]).value = host
        ws.cell(row=r, column=cols[WEEK_HEADER]).value = week
        for header, csv_col in TRACK_COLUMNS.items():
            if header not in cols:
                continue   # 追蹤表沒有這個標題
            ws.cell(row=r, column=cols[header]).value = cell_value(row[csv_col]) if csv_col in df.columns else None
        r += 1
    print(f"  Tracking sheet: {week} pasted {len(df)} rows" + (f" (replaced {removed} old rows)" if removed else ""))


def fill_ignore_marks(ws, cols, ignore_col, ignore_ids):
    """可忽略欄：每筆資料填公式（追蹤表含可忽略清單時）或直接填 V；刪列後也一併校正"""
    if not ignore_col:
        return
    id_col = cols[TRACK_ID_HEADER]
    id_letter = openpyxl.utils.get_column_letter(id_col)
    src = None
    wb = ws.parent
    if IGNORE_SHEET in wb.sheetnames:
        ign = wb[IGNORE_SHEET]
        for c in ign[1]:
            if c.value is not None and str(c.value).strip() == IGNORE_COLUMN:
                L = openpyxl.utils.get_column_letter(c.column)
                src = f"'{IGNORE_SHEET}'!${L}$2:${L}$25555"
    for r in range(TRACK_HEADER_ROW + 1, last_data_row(ws, cols) + 1):
        cell = ws.cell(row=r, column=ignore_col)
        if src:
            cell.value = f'=IF(COUNTIF({src},"="&{id_letter}{r})>0,"V","")'
        else:
            cell.value = "V" if norm(ws.cell(row=r, column=id_col).value) in ignore_ids else None


# ---------- 主程式 ----------

def account():
    user = os.environ.get("USERNAME") or os.environ.get("USER") or "?"
    domain = os.environ.get("USERDOMAIN")
    return f"{domain}\\{user}" if domain else user


def save(wb, path):
    try:
        folder = os.path.dirname(path)
        if folder and not os.path.isdir(folder):
            os.makedirs(folder, exist_ok=True)
        wb.save(path)
    except PermissionError as e:
        if is_locked(path):
            raise _Locked(path)
        print(f"[ERROR] Cannot write {path}: {e}")
        print(f"        Close the file if it is open in Excel. Otherwise account {account()} needs Modify permission on the folder.")
        sys.exit(1)
    except OSError as e:
        print(f"[ERROR] Cannot write {path}: {e}")
        print(f"        Check the path and that account {account()} can access and write to the folder.")
        sys.exit(1)
    print(f"Saved: {path}")


def is_locked(path):
    """檔案被別的程式（例如 Excel）開著而無法寫入 → True；檔案不存在 → False"""
    if not os.path.isfile(path):
        return False
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


def lock_owner(path):
    """Excel 開檔時會建立 ~$檔名，裡面第 1 byte 是名字長度、接著是開啟者名字"""
    folder, name = os.path.split(path)
    for owner_file in ("~$" + name, "~$" + name[2:]):
        try:
            with open(os.path.join(folder, owner_file), "rb") as f:
                b = f.read(165)
        except OSError:
            continue
        if b and 0 < b[0] < len(b):
            raw = b[1:1 + b[0]]
            for enc in ("mbcs", "cp950", "latin-1"):
                try:
                    return raw.decode(enc).strip()
                except (LookupError, UnicodeDecodeError):
                    continue
    return None


def write_when_free(label, out_path, build):
    """等 out_path 沒被開著時，呼叫 build() 讀最新檔並套用變更，立刻存檔。
    回傳 True = 已存檔、False = 等到超時仍被開著（未存檔）"""
    waited = 0.0
    while True:
        if is_locked(out_path):
            who = lock_owner(out_path) or f"unknown user (or account {account()} has no write permission)"
            if waited >= MAX_WAIT_MINUTES * 60:
                print(f"[ERROR] {label} is still open by {who} after {MAX_WAIT_MINUTES:g} min - NOT saved: {out_path}")
                print("        Run again later (safe to re-run).")
                return False
            print(f"[WAIT] {label} is open by {who}, retry in {RETRY_SECONDS:g} s "
                  f"(waited {waited / 60:.0f}/{MAX_WAIT_MINUTES:g} min): {out_path}")
            time.sleep(RETRY_SECONDS)
            waited += RETRY_SECONDS
            continue
        wb = build()  # 每次都重新讀取最新的檔案，不會蓋掉別人在等待期間存的修改
        try:
            save(wb, out_path)
            return True
        except _Locked:
            continue  # 存檔前一刻被人打開 → 回到等待


class _Locked(Exception):
    pass


def anchor_date(argv, today=None):
    """--date 2026-10-16 / --week W2642 → 填表日（基準日）；有錯回傳 (None, 錯誤訊息)
    --week 沒給 --date 時取那一週中與今天同一個星期幾的日子；都沒給 = 今天"""
    today = today or date.today()
    if "--date" in argv:
        k = argv.index("--date")
        v = argv[k + 1] if k + 1 < len(argv) else ""
        for fmt in ("%Y-%m-%d", "%Y%m%d", "%Y/%m/%d"):
            try:
                return datetime.strptime(v, fmt).date(), None
            except ValueError:
                pass
        return None, f"--date must look like 2026-10-16, got '{v}'"
    if "--week" in argv:
        k = argv.index("--week")
        v = argv[k + 1].upper() if k + 1 < len(argv) else ""
        if not re.fullmatch(r"W\d{4}", v):
            return None, f"--week must look like W2642, got '{v}'"
        try:
            return date.fromisocalendar(2000 + int(v[1:3]), int(v[3:5]), today.isoweekday()), None
        except ValueError:
            return None, f"--week {v} is not a valid ISO week"
    return today, None


def parse_args(argv):
    """[--date 2026-10-16 | --week W2642] [--clear-monitor] [csv資料夾] [檢核表xlsx] [追蹤表xlsx]
    → (args, 基準日, clear_monitor)"""
    args = list(argv)
    clear = "--clear-monitor" in args  # run_weekly.bat：Kettle 失敗時加上，監控欄清空
    if clear:
        args.remove("--clear-monitor")
    anchor, err = anchor_date(args)
    if err:
        print(f"[ERROR] {err}")
        sys.exit(1)
    for opt in ("--date", "--week"):
        if opt in args:
            k = args.index(opt)
            del args[k:k + 2]
    return args, anchor, clear


def collect_csv_files(csv_setting, days):
    """days 這幾天的每日 CSV → ({伺服器(大寫): [(日期, 路徑)]}, 讀過的資料夾, 不存在的資料夾, 略過的檔數)
    csv_dir 可用 {week}：每一天到它所在週的資料夾找"""
    folders = sorted({week_path(csv_setting, week_label(d)) for d in days})
    found, missing_dirs, skipped = {}, [], 0
    for folder in folders:
        if not os.path.isdir(folder):
            missing_dirs.append(folder)
            continue
        # monitor_check 的報表（report_dir 與 csv_dir 設成同一個資料夾時）不是事件 CSV
        for p in sorted(glob.glob(os.path.join(folder, "*.csv"))):
            if p.lower().endswith("_monitor_report.csv"):
                continue
            host, d = parse_filename(p)
            if d in days:
                found.setdefault(host.upper(), []).append((d, p))
            else:
                skipped += 1
    return found, [f for f in folders if f not in missing_dirs], missing_dirs, skipped


def main():
    args, anchor, clear = parse_args(sys.argv[1:])
    csv_dir = args[0] if len(args) > 0 else CSV_DIR
    check_xlsx = args[1] if len(args) > 1 else CHECK_XLSX
    track_xlsx = args[2] if len(args) > 2 else TRACK_XLSX
    template_mode = bool(TEMPLATE_XLSX)
    # 報表週別 = 填表日所在的 ISO 週；事件 = 填表日前 EVENT_DAYS 天的每日 CSV（不含填表日當天）
    week = week_label(anchor)
    days = [anchor - timedelta(days=i) for i in range(EVENT_DAYS, 0, -1)]
    span = f"{days[0]:%Y-%m-%d} ~ {days[-1]:%Y-%m-%d}"

    found, dirs, missing_dirs, other = collect_csv_files(csv_dir, set(days))
    if not dirs:
        print(f"[ERROR] CSV folder not found: {', '.join(missing_dirs)}")
        print(f"        (paths.csv_dir in config.json = {csv_dir}, events of {span})")
        sys.exit(1)
    n_files = sum(len(v) for v in found.values())
    print(f"Week {week}: event CSVs of {span} ({EVENT_DAYS} days): {n_files} files, {len(found)} servers"
          + (f", skipped {other} files of other days" if other else ""))
    if not found and not template_mode:
        print(f"No CSV files of {span} in {', '.join(dirs)}")
        return

    track_xlsx = week_path(track_xlsx, week)
    track_output = week_path(TRACK_OUTPUT or track_xlsx, week)
    if template_mode:
        # 當週檔已存在（重跑）就以它為底，保留手動填的內容；否則從範本產生
        check_output = week_path(OUTPUT_XLSX or check_xlsx, week)
        check_src = check_output if os.path.isfile(check_output) else week_path(TEMPLATE_XLSX, week)
    else:
        check_src = week_path(check_xlsx, week)
        check_output = week_path(OUTPUT_XLSX or check_src, week)
    for label, key, p in (("check sheet", "check_sheet.template" if template_mode else "paths.check_xlsx", check_src),
                          ("tracking file", "paths.track_xlsx", track_xlsx)):
        if not os.path.isfile(p):
            print(f"[ERROR] {label} not found: {p} (check {key} in config.json)")
            sys.exit(1)
    for d_ in dirs:
        print(f"CSV folder   : {d_}")
    for d_ in missing_dirs:
        print(f"CSV folder   : {d_}  (not found)")
    if template_mode:
        print(f"Check sheet  : {check_src}" + ("  (existing file of this week)" if check_src == check_output else "  (template)"))
        print(f"Output       : {check_output}")
    else:
        print(f"Check sheet  : {check_src}")
    print(f"Tracking file: {track_xlsx}")

    ignore_ids = load_ignore_ids(track_xlsx)
    print(f"Ignorable event IDs: {len(ignore_ids)}")

    # ---- 1. 先讀 CSV（每台伺服器多天合併）、算出結果（不碰 Excel）----
    problems = []  # (檔名或伺服器, 狀況) 最後彙總
    results = []   # dict(host, fnames, df, check=(有警告, 有錯誤, 備註) 或 None)
    for key in sorted(found):
        files = sorted(found[key])
        host = parse_filename(files[-1][1])[0]
        fnames = [os.path.basename(p) for _, p in files]
        print(f"{host}  ({len(files)} days: {', '.join(f'{d:%m/%d}' for d, _ in files)})")
        dfs = []
        for d, path in files:
            fname = os.path.basename(path)
            try:
                df, skipped, unknown = keep_warn_error(read_csv_any(path))
            except Exception as e:
                print(f"  [ERROR] {fname}: {e}")
                problems.append((fname, f"ERROR: cannot read CSV, skipped ({e})"))
                continue
            if unknown:
                msg = (f"unknown level values {unknown} were skipped - the CSV may be garbled "
                       f"(re-collect with the latest EventLogCheck.ps1)")
                print(f"  [WARN] {fname}: {msg}")
                problems.append((fname, f"WARN: {msg}"))
            dfs.append(df)
        if not dfs:
            continue
        df = merge_events(dfs)
        print(f"  Errors/warnings: {len(df)} event types")
        try:
            check = check_csv(df, ignore_ids)
            has_warn, has_error, note = check
            print(f"  Check sheet: warning={'X' if has_warn else 'O'} error={'X' if has_error else 'O'}"
                  + (f"\n    {note.replace(chr(10), chr(10) + '    ')}" if note else ""))
        except Exception as e:
            check = None
            print(f"  [ERROR] Check sheet: {e}")
            problems.append((host, f"ERROR: O/X not filled ({e})"))
        results.append(dict(host=host, fnames=fnames, df=df, check=check))
    by_host = {r["host"].upper(): r for r in results}

    # ---- 1a. 每一天有沒有撈到（每日 log）：沒撈到的日子不能當成沒事件填 O ----
    coverage = None
    if IS_LOCAL_COLLECTOR:
        print("\nCollector is EventLogCheck_Local.ps1 - daily collection is not checked against the log")
    else:
        coverage, log_files = collect_coverage(days)
        print(f"\nEvent log collection per day (from {len(log_files)} log files in {LOG_DIR}):")
        for d, failed in coverage.items():
            if failed is None:
                print(f"  {d:%Y-%m-%d}: [WARN] no completed EventLogCheck run for this day")
                problems.append((f"{d:%Y-%m-%d}", "WARN: event logs of this day were not collected "
                                 "(run_daily.bat did not run or did not finish), event columns not filled with O"))
            else:
                print(f"  {d:%Y-%m-%d}: OK" + (f", failed: {', '.join(f'{h} ({w})' for h, w in sorted(failed.items()))}"
                                              if failed else ""))

    # ---- 1a'. server list：不在清單的伺服器整列不動；清單中的伺服器檢核表找不到要提醒 ----
    listed, list_warn = load_server_list(week)
    if list_warn:
        print(f"\n[WARN] {list_warn}")
        problems.append(("server list", f"WARN: {list_warn}"))
    elif listed is not None:
        print(f"\nServer list: {week_path(SERVER_LIST, week)} ({len(listed)} servers)")

    # ---- 1b. 監控數據：依範本打 O 的格子算出 O/X 與備註 ----
    monitor = None
    if MONITOR_CSV_DIR:
        marks = monitor_marks(week_path(TEMPLATE_XLSX, week) if template_mode else check_src)
        if marks and clear:
            print("\n[WARN] Monitor step failed (Kettle or monitor_check) - monitor columns cleared")
            problems.append(("monitor", "WARN: monitor step failed, monitor columns cleared"))
            monitor = clear_monitor(marks)
        elif marks:
            monitor = plan_monitor(week, marks, problems)
        else:
            print(f"\n[WARN] No monitor column ({', '.join(MONITOR_COLUMNS)}) marked O in the check sheet")

    # ---- 2. 檢核表：等沒人開著 → 讀最新檔 → 套用 → 立刻存檔 ----
    def build_check():
        src = check_output if template_mode and os.path.isfile(check_output) else check_src
        wb = openpyxl.load_workbook(src)
        ws = wb[CHECK_SHEET] if CHECK_SHEET else wb.worksheets[0]
        cols = find_columns(ws, (ANTIVIRUS_HEADER, LINK_HEADER) if template_mode else ())
        host_rows = find_host_rows(ws)
        unlisted, gap_rows, o_rows = [], [], []
        for key, r in sorted(host_rows.items(), key=lambda x: x[1]):
            host = str(ws.cell(row=r, column=1).value).strip()
            if not HOSTNAME_RE.match(host):
                continue  # 分隔列等非伺服器名稱
            if listed is not None and key not in listed:
                unlisted.append(host)   # 不在 server list：整列不動（事件、防毒、連結、監控）
                continue
            res = by_host.get(key)
            if res is None and not template_mode:
                continue   # 直接更新檢核表時只填有 CSV 的伺服器
            if res is not None and res["check"] is None:
                continue   # CSV 讀不到或欄位不對，已列在彙總
            # 事件兩欄都有底色 = 這台不檢查事件
            if not all(is_shaded(ws.cell(row=r, column=cols[h])) for h in (WARN_HEADER, ERROR_HEADER)):
                gaps = host_gaps(host, coverage)
                has_warn, has_error, note = res["check"] if res else (False, False, "")
                write_check_row(ws, cols, r, has_warn, has_error, note, gaps)
                if gaps:
                    gap_rows.append((host, gaps))
                elif not res:
                    o_rows.append(host)
            if template_mode:
                finalize_row(ws, cols, r, host, week)
        build_check.missing = [r for k, r in by_host.items() if k not in host_rows]
        build_check.not_in_sheet = sorted(h for h in (listed or ()) if h not in host_rows)
        build_check.unlisted = unlisted
        build_check.gap_rows = gap_rows
        if template_mode:
            print(f"Check sheet: antivirus = O, links updated to {week}")
            if o_rows:
                print(f"Servers without events in {span}, event columns set to O O: {', '.join(o_rows)}")
        if gap_rows:
            print(f"Servers not collected on some days, O left blank: {', '.join(h for h, _ in gap_rows)}")
        if unlisted:
            print(f"Servers not in the server list, rows left unchanged: {', '.join(unlisted)}")
        if monitor is not None:
            write_monitor(ws, host_rows, monitor, cols[NOTE_HEADER], {h.upper() for h in unlisted})
        return wb

    check_ok = write_when_free("Check sheet", check_output, build_check)
    for res in getattr(build_check, "missing", []):
        print(f"  [SKIP] {res['host']}: server not found in first column of check sheet")
        problems.append((res["host"], "SKIP: server not in check sheet, O/X not filled (tracking sheet still pasted)"))
    for h, gaps in getattr(build_check, "gap_rows", []):
        problems.append((h, "WARN: " + gap_note(gaps).replace(EVENT_NOTE + " ", "") + "，O 留空白"))
    skipped = {r["host"].upper() for r in getattr(build_check, "missing", [])}
    for h in getattr(build_check, "not_in_sheet", []):
        if h not in skipped:   # 有 CSV 的已在上面 [SKIP] 提醒
            print(f"  [WARN] {h}: in server list but not found in first column of check sheet")
            problems.append((h, "WARN: in server list but not in check sheet (check the server name)"))

    # ---- 3. 追蹤表：同樣等沒人開著再寫 ----
    def build_track():
        wb = openpyxl.load_workbook(track_xlsx)
        ws = get_track_sheet(wb)
        tcols, ignore_col, absent = track_columns(ws)
        if absent:
            print(f"[WARN] Tracking sheet has no column {absent}, not pasted (add the header to paste them)")
            build_track.absent = absent
        for res in results:
            print(res["host"])
            paste_csv(ws, tcols, res["df"], res["host"], week)
        if TRACK_ID_HEADER:
            fill_ignore_marks(ws, tcols, ignore_col, ignore_ids)
        return wb

    track_ok = write_when_free("Tracking file", track_output, build_track)
    if getattr(build_track, "absent", None):
        problems.append(("tracking file", f"WARN: no column {build_track.absent} in the tracking sheet, not pasted"))

    print(f"\n===== Done: {n_files} CSV files of {len(results)} servers ({span}), {len(problems)} with problems =====")
    for fname, msg in problems:
        print(f"  {fname}: {msg}")
    if not (check_ok and track_ok):
        not_saved = [n for n, ok in (("check sheet", check_ok), ("tracking file", track_ok)) if not ok]
        print(f"[ERROR] Not saved because the file was open: {', '.join(not_saved)}")
        sys.exit(EXIT_LOCKED)


class _Tee:
    """畫面輸出同時寫進 log 檔"""
    def __init__(self, *streams):
        self.streams = streams

    def write(self, s):
        for st in self.streams:
            try:
                st.write(s)
            except (UnicodeEncodeError, OSError, ValueError):
                # 畫面顯示不了的字（或視窗已關）不影響 log
                pass

    def flush(self):
        for st in self.streams:
            try:
                st.flush()
            except (OSError, ValueError):
                pass


def run():
    """執行 main，畫面輸出全部寫進 log；未預期的錯誤只在畫面顯示一行，完整錯誤內容記在 log"""
    # log_dir 也可用 {week}/{yy}/{ww}；週別同 main（--week 或今天），格式錯誤時先用今天，由 main 報錯
    anchor, _ = anchor_date(sys.argv[1:])
    log_dir = week_path(LOG_DIR, week_label(anchor or date.today()))
    os.makedirs(log_dir, exist_ok=True)
    log_path = os.path.join(log_dir, f"{datetime.now():%Y%m%d}.log")
    console = sys.stdout
    code = 0
    # 同一天執行多次都附加在同一個 log 檔
    # 新檔才寫 BOM，舊版記事本開啟中文才不會亂碼
    enc = "utf-8" if os.path.exists(log_path) else "utf-8-sig"
    with open(log_path, "a", encoding=enc) as log:
        sys.stdout = _Tee(console, log)
        try:
            print(f"\n===== fill_check start {datetime.now():%Y-%m-%d %H:%M:%S} =====")
            print(f"Config: {CONFIG_PATH}")
            main()
        except SystemExit as e:
            code = e.code or 0
        except Exception as e:
            code = 1
            print(f"[ERROR] Aborted, Excel files NOT saved: {type(e).__name__}: {e}")
            log.write("\n" + traceback.format_exc())
        finally:
            print(f"End {datetime.now():%Y-%m-%d %H:%M:%S}, log: {log_path}")
            sys.stdout = console
    sys.exit(code)


if __name__ == "__main__":
    run()
