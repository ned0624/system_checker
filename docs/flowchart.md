# 週檢小幫手 流程圖

簡報用的圖片：[整體流程](flow_overall.png)、[事件欄位](flow_event.png)、[監控欄位](flow_monitor.png)
（點進去後按 Download 下載 PNG）

## 整體流程（run_weekly.bat）

```mermaid
flowchart TD
    start(["執行 run_weekly.bat<br/>設定全部讀 config.json"]) --> s1

    subgraph S1["1/4 收集事件記錄"]
        s1["EventLogCheck.ps1<br/>依 server list 遠端撈取每台 VM<br/>一週內的錯誤 / 警告事件"]
        s1 --> s1o[/"每台一份 CSV<br/>yyyyMMdd_伺服器.csv"/]
    end

    s1 -->|全部失敗 / 設定錯誤| stop(["停止<br/>不填任何報表"])
    s1o --> s2

    subgraph S2["2/4 匯出監控數據"]
        s2["Kettle（Kitchen）<br/>撈每台主機 7 天、每分鐘一筆<br/>CPU / Memory / Swap / Disk"]
        s2 --> s2o[/"每台主機一份監控 CSV<br/>含 upper_spec"/]
    end

    s2 -->|Kettle 失敗| s4clear["監控欄清空<br/>（--clear-monitor）"]
    s2o --> s3

    subgraph S3["3/4 分析監控數據"]
        s3["monitor_check<br/>連續超過 spec ≥ 5 分鐘 → OVER SPEC<br/>每日平均持續上升 → RISING<br/>資料少一天以上 → low data"]
        s3 --> s3o[/"監控報表 CSV"/]
    end

    s3 -->|失敗：只警告，不影響填表| s4
    s3o --> s4
    s4clear --> s4

    subgraph S4["4/4 自動填寫報表"]
        s4["fill_check<br/>比對可忽略事件 ID 清單"]
        s4 --> chk[/"當週檢核表<br/>事件 / 監控 O X、備註<br/>防毒、Evidence 連結"/]
        s4 --> trk[/"問題追蹤表<br/>貼上本週事件<br/>自動標示可忽略"/]
    end

    chk --> log
    trk --> log
    log[/"每日 log<br/>列出需人工確認的項目"/] --> review(["課會審核結果"])

    s4 -.->|Excel 被開著| wait["每 5 分鐘重試<br/>最多等 2 小時"]
    wait -.-> s4
```

## 檢核表事件欄位怎麼填（每台伺服器）

```mermaid
flowchart TD
    a(["檢核表第一欄的伺服器"]) --> shaded{"事件欄有底色？"}
    shaded -->|是| skip["不填（不檢查事件）"]
    shaded -->|否| csv{"有本週 CSV？"}
    csv -->|有| ign{"事件 ID 都在<br/>可忽略清單？"}
    ign -->|是| oo1["警告 O / 錯誤 O"]
    ign -->|否| x["依等級在警告 / 錯誤欄打 X<br/>事件說明寫進備註"]
    csv -->|沒有| fail{"log 記錄<br/>撈取失敗？"}
    fail -->|是| blank1["留空白<br/>備註：[事件] 撈取失敗：原因"]
    fail -->|否| listed{"在 server list？"}
    listed -->|否| blank2["留空白<br/>備註：[事件] 不在 server list，未撈取"]
    listed -->|是| oo2["O O<br/>（撈取成功、沒有需處理的事件）"]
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
