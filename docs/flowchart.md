# 週檢小幫手 流程圖

簡報用的圖片：[整體流程](flow_overall.png)、[事件欄位](flow_event.png)、[監控欄位](flow_monitor.png)
（點進去後按 Download 下載 PNG）

## 整體流程（每天 run_daily.bat、每週 run_weekly.bat）

```mermaid
flowchart TD
    subgraph D["每天 run_daily.bat"]
        d1["EventLogCheck.ps1<br/>依 server list 遠端撈取每台 VM<br/>昨天 00:00 ~ 今天 00:00 的錯誤 / 警告事件"]
        d1 --> d1o[/"每台一份 CSV<br/>昨天日期_伺服器.csv<br/>含 ProviderName（來源）"/]
        d1 --> d1l[/"每日 log<br/>撈取區間、FAILED 伺服器"/]
    end

    d1o -.->|累積 7 天| s3
    d1l -.->|逐日檢查有沒有撈到| s3

    start(["每週 run_weekly.bat<br/>設定全部讀 config.json"]) --> s1

    subgraph S1["1/3 匯出監控數據"]
        s1["Kettle（Kitchen）<br/>撈每台主機 7 天、每分鐘一筆<br/>CPU / Memory / Swap / Disk"]
        s1 --> s1o[/"每台主機一份監控 CSV<br/>含 upper_spec"/]
    end

    s1 -->|Kettle 失敗| s3clear["監控欄清空<br/>（--clear-monitor）"]
    s1o --> s2

    subgraph S2["2/3 分析監控數據"]
        s2["monitor_check<br/>連續超過 spec ≥ 5 分鐘 → OVER SPEC<br/>每日平均持續上升 → RISING<br/>資料少一天以上 → low data"]
        s2 --> s2o[/"監控報表 CSV"/]
    end

    s2 -->|失敗：只警告，不影響填表| s3
    s2o --> s3
    s3clear --> s3

    subgraph S3["3/3 自動填寫報表"]
        s3["fill_check<br/>合併前 7 天的每日 CSV<br/>比對可忽略事件 ID 清單"]
        s3 --> chk[/"當週檢核表<br/>只填 server list 上的伺服器<br/>事件 / 監控 O X、備註、防毒、連結"/]
        s3 --> trk[/"問題追蹤表<br/>貼上這週事件（含來源）<br/>自動標示可忽略"/]
    end

    chk --> log
    trk --> log
    log[/"每日 log<br/>列出需人工確認的項目"/] --> review(["課會審核結果"])

    s3 -.->|Excel 被開著| wait["每 5 分鐘重試<br/>最多等 2 小時"]
    wait -.-> s3
```

## 檢核表事件欄位怎麼填（每台伺服器）

```mermaid
flowchart TD
    a(["檢核表第一欄的伺服器"]) --> listed{"在 server list？"}
    listed -->|否| keep["整列不動<br/>（事件、防毒、連結、監控、備註）"]
    listed -->|是| av["防毒 O、更新連結"]
    av --> shaded{"事件欄有底色？"}
    shaded -->|是| skip["事件不填（不檢查事件）"]
    shaded -->|否| ign{"7 天合併後的事件 ID<br/>都在可忽略清單？<br/>（沒有 CSV = 沒有事件）"}
    ign -->|否| x["依等級在警告 / 錯誤欄打 X<br/>事件寫進備註：[錯誤] ID (來源) 說明"]
    ign -->|是| full
    x --> full{"7 天都撈到？<br/>（每日 log 有完成的撈取、<br/>這台沒有 FAILED）"}
    full -->|是| oo["其餘欄填 O"]
    full -->|否| blank["X 照填、其餘欄留空白<br/>備註：[事件] 未完整撈取：<br/>10/14 撈取失敗（原因）；10/16 沒有撈取紀錄"]
```

## 監控欄位怎麼填（範本中打 O 的格子）

```mermaid
flowchart TD
    m(["範本中打 O 的監控格子<br/>CPU / Memory / Swap / Disk"]) --> kok{"Kettle 成功？"}
    kok -->|否| clr["清空"]
    kok -->|是| data{"有監控數據？"}
    data -->|否| nd["留空白<br/>備註：[監控] 無監控資料"]
    data -->|是| over{"連續超過 spec<br/>≥ 5 分鐘？"}
    over -->|是| mx["X<br/>備註：超標時間、最高值"]
    over -->|否| mo["O"]
    mx --> extra
    mo --> extra
    extra["另外寫進備註：<br/>持續上升（估算幾天達 spec）<br/>資料量不足（最長中斷時段）"]
```
