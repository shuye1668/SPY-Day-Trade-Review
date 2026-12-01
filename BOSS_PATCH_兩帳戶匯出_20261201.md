# BOSS_PATCH：每天兩個帳戶都匯出（SHUYE07 撰寫，2026-12-01，使用者指示）

> **給 Boss PC 上的 Claude**：套用 patch 是**使用者在場時**做的事；每日無人看管那一輪只在回報列出 `PENDING_PATCHES`，不要自己改 SKILL。
> 套用方式同 `BOSS_APPLY.md`：照下面「SKILL 文字修改」一次改好 `tos-daily-collector` 的 SKILL.md，加修訂紀錄一列，
> 複製到 `C:\TradeReview\BOSS_SKILL_current.md` 後 `sync_push.ps1 -Owner boss`。
> 若 `BOSS_指令_補匯出1130當沖帳戶_20261201.md` 還沒做，套用時可一起做（那份順便能實測切帳戶座標）。

## 為什麼

TOS 的 Account Statement 只匯出**畫面上目前選的帳戶**。同一位持有人有兩個帳戶、兩個都會交易：

| 帳戶 | 規模 | 檔名（新規則） |
|---|---|---|
| **58715520SCHW** | 現金約 238 萬 | `_inbox\<today>.csv`（主檔，維持原名） |
| **51489806SCHW** | 現金約 12 萬（當沖帳戶） | `_inbox\<today>_51489806.csv` |

2026-11-28 那輪匯出的是 51489806、12/1 那輪是 58715520 → **US 11/30 51489806 的當沖 500 股（+167.02）整筆漏抓**，
SHUYE07 當天回報「無新成交」是錯的。之後改成每天兩個帳戶都匯出。

## SKILL 文字修改

### A. 步驟 5 之後新增【步驟 5.6】第二帳戶匯出（插在「## 【步驟 5'】備援路徑：截圖」標題之前）

```
## 【步驟 5.6】兩個帳戶都匯出（2026-12-01 新增）

5.6.1 讀步驟 5 匯出檔第一行判斷帳戶，依帳戶改名（$today.csv 改名之後做）：
    $first = Get-Content "C:\TradeReview\_inbox\$today.csv" -TotalCount 1
    - 含 58715520SCHW → 維持 $today.csv（主檔）
    - 含 51489806SCHW → Move-Item 成 ${today}_51489806.csv
    - 其他帳號 → Move-Item 成 ${today}_<帳號數字>.csv，回報列出（不認得的帳戶不要猜）
    記下 $origAcct＝這個帳號（步驟 10 前要切回它）。

5.6.2 切到另一個帳戶：Account Statement 左上方帳戶下拉（顯示目前帳號）。
    Capture-Screen + view 找座標 → Verified Click-At 開下拉 → 選另一個帳號 → Start-Sleep 8 →
    Capture-Screen + view 確認畫面帳號已換。日期範圍不動（同一個 days back 設定，涵蓋即可；不夠才照 4.3）。
    找不到下拉／選不到 → 最多試 2 次；仍失敗 → log `SECOND_ACCOUNT: FAILED - <原因>`，
    截圖存 logs\dbg_acct_switch_$today.png，主檔流程照常（非致命），回報第一行改 🟡。

5.6.3 照 5.1～5.4 再匯出一次。對話框標題必須是 `Account Statement for <另一個帳號> ...`
    （跟 $origAcct 一樣 → 取消、不存，視為 5.6.2 失敗）。存檔後照 5.6.1 規則改名
    （這次一定是 $today.csv 或 ${today}_51489806.csv 中還沒有的那個；目標檔已存在 → 不覆蓋，回報）。

5.6.4 若當下帳戶的 CSV 有 TRD 列，順手照 9.0b 拍驗證截圖（帳戶切走後就拍不到了）：
    58715520 → TOS_verify_$today.png；51489806 → TOS_verify_${today}_51489806.png。
    第一個帳戶的截圖要在 5.6.2 切帳戶**之前**拍。

5.6.5 切回 $origAcct（Verified 點下拉 → 選回 → view 確認）。切不回 → 回報 🟡，不要亂點。
    （步驟 10 的切回原頁籤／還原畫面照舊，在這之後。）
```

### B. 步驟 6.5／7／7.5／8／9 改成「對每個帳戶檔各做一次」

在步驟 6.5 標題下加一段：

```
（2026-12-01 起）_inbox 有兩個檔：$today.csv（58715520）與 ${today}_51489806.csv（51489806）。
步驟 7、7.5、8、9 對**每個存在的檔**各做一次（$csv 換成該檔）。
步驟 6.5 本機 writer **只對 $today.csv 跑**：trades_all 沒有帳戶欄，51489806 的檔會跟 58715520 的留倉
錯配（本機帳僅供乾跑，SHUYE07 那邊有專門處理）。51489806 檔只跑引擎乾跑看輸出，不寫。
```

步驟 9 主旨：58715520 檔照舊 `[SPY-DayTrade-Autosend] $today`；51489806 檔用
`[SPY-DayTrade-Autosend] $today 51489806SCHW`（兩封分開寄，各自 `check_new_trades.py ... --mark` 只標自己那個檔）。
正文 `Source:` 下加一行 `Account: <CSV 第一行的帳號>`。

### C. 步驟 11 log／步驟 12 回報

log 行尾加 `accounts=<58715520:OK|FAILED>,<51489806:OK|FAILED>`；回報表加一列
`| 帳戶 | 58715520 ✓ <bytes>／51489806 ✓ <bytes>（原帳戶 X，已切回） |`。任一帳戶沒匯出 → 第一行 🟡。

### D. 禁止事項（TOS 操作）加一條

`- 切帳戶只用 Account Statement 的帳戶下拉；不點其他任何帳戶設定、不改帳戶名稱／群組。`

### E. 修訂紀錄（加在最上面）

| 2026-12-01 | **兩帳戶匯出**：TOS 只匯出目前選的帳戶，11/30 51489806 當沖漏抓 → 新增步驟 5.6：依 CSV 第一行帳號命名（58715520=`$today.csv`、51489806=`${today}_51489806.csv`）、切另一帳戶再匯出、各帳戶有 TRD 時拍驗證截圖、切回原帳戶；7～9 每檔各做（51489806 另寄一封，主旨加帳號）；本機 writer 只跑 58715520 檔 |

## 驗證（套用當下，使用者在場）

1. 手動跑一次步驟 5～5.6（不寄信）：`_inbox` 同時出現 `$today.csv`（第一行 58715520SCHW）與 `${today}_51489806.csv`（第一行 51489806SCHW），TOS 已切回原帳戶。
2. `sync_push -Owner boss`；SHUYE07 sync_pull 後兩檔都到。
3. 隔天 06:00 那輪回報表的「帳戶」列兩個都 ✓。
