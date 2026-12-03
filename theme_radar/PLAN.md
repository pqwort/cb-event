# 美股題材 → 台股對照監控程式：開發計畫（Theme Radar）

> 本文件寫給 Claude Code（或任何開發者）照著實作。請**依 Phase 順序**開發，每個 Phase 的驗收條件全部通過、測試綠燈後才進下一個。
> 這是個人研究工具，不是投資建議；不下單、不碰券商帳戶。

---

## 0. 目標與範圍

### 要解決的問題
台灣媒體報導美股題材有時間落差。這支程式每天自動：

1. 掃描美股「主題 ETF」與「主題代表股籃子」，找出**正在轉強、放量**的題材。
2. 把題材對應到使用者自己維護的**台股對照表**。
3. 標出「美股已轉強、台股相關股還沒跟上」的**落差候選**。
4. 附上相關新聞標題，幫助判斷「為什麼在漲」。
5. 推播摘要到手機（Telegram），並產生完整的每日報告。

### 不做的事（Out of scope）
- 不自動交易、不給買賣建議。
- MVP 不使用 Selenium（本 repo 的 CB 爬蟲已用，但這個專案優先用 API／CSV／RSS，比較穩）。
- 不爬需要登入或明確禁止爬取的網站（如 Finviz 網頁、X/Twitter 網頁）。

### 使用情境（時間軸，台灣時間）
| 時間 | 動作 |
|---|---|
| 06:30（週二～週六） | 美股收盤後跑「美股題材熱度報告」→ 推播 |
| 14:30（週一～週五） | 台股收盤後跑「台股跟漲檢查」→ 推播落差候選的當日表現 |

---

## 1. 技術選型

| 項目 | 選擇 | 理由 |
|---|---|---|
| 語言 | Python 3.11+ | 與現有 `main.py` 一致 |
| 套件管理 | `requirements.txt`（或 `uv`） | 簡單 |
| 美股行情 | `yfinance` | 免費、有 ETF 與個股日線；非官方，需做重試與快取 |
| 台股行情 | TWSE OpenAPI、TPEx OpenAPI；備援 `yfinance`（`.TW` / `.TWO`） | 官方免費 |
| 台股進階（選配） | FinMind API（需免費 token） | 法人買賣超、月營收 |
| 新聞 | RSS：Google News 搜尋 RSS、Yahoo Finance 個股 RSS、SEC EDGAR 8-K | 免費、不需登入 |
| 設定檔 | YAML（`themes.yaml`） | 方便使用者手改對照表 |
| 資料儲存 | CSV（`data/` 目錄，每日 append）；快取用本地檔案 | 小量資料，直接 commit 進 repo 可追蹤歷史 |
| 報告 | Markdown + 靜態 HTML（`reports/`），可選 GitHub Pages | 免伺服器 |
| 推播 | Telegram Bot（主）；Discord Webhook（選配） | LINE Notify 已於 2025/3 停止服務，不要用 |
| 排程 | GitHub Actions cron | 與現有 workflow 一致 |
| 測試 | `pytest`，網路呼叫一律用 fixture／mock | CI 不打外部 API |
| LLM 摘要（選配，Phase 4） | Claude API（`claude-haiku-5-5` 為預設，成本低） | 把新聞標題濃縮成「為什麼漲」一兩句 |

---

## 2. 專案結構

```
theme_radar/
├── PLAN.md                  # 本文件
├── README.md                # 安裝、設定、如何維護 themes.yaml
├── requirements.txt
├── config/
│   ├── themes.yaml          # ★ 題材 ↔ 美股 ↔ 台股 對照表（使用者主要維護的檔案）
│   └── settings.yaml        # 門檻值、權重、推播開關
├── radar/
│   ├── __init__.py
│   ├── cli.py               # 進入點：python -m radar.cli us-report / tw-check / validate-config
│   ├── config.py            # 讀取與驗證 YAML（用 pydantic 定義 schema）
│   ├── calendar.py          # 美股／台股交易日判斷（休市日跳過）
│   ├── fetchers/
│   │   ├── base.py          # 共用：重試、快取、rate limit
│   │   ├── us_prices.py     # yfinance
│   │   ├── tw_prices.py     # TWSE / TPEx OpenAPI，備援 yfinance
│   │   └── news.py          # RSS 抓取與去重
│   ├── signals/
│   │   ├── metrics.py       # 報酬、相對強弱、量比、廣度、z-score
│   │   ├── theme_score.py   # 題材熱度綜合分數
│   │   └── lag.py           # 美股熱、台股落後 的落差偵測
│   ├── report/
│   │   ├── markdown.py
│   │   ├── html.py          # Jinja2 模板
│   │   └── templates/
│   ├── notify/
│   │   ├── telegram.py
│   │   └── discord.py
│   └── storage.py           # CSV 讀寫、歷史資料
├── data/                    # 每日指標歷史（CSV）
├── reports/                 # 每日報告輸出
└── tests/
    ├── fixtures/            # 假的行情、RSS 範例
    └── test_*.py
.github/workflows/theme_radar.yml
```

---

## 3. 核心設定檔：`config/themes.yaml`

這是整個系統的靈魂，**程式只是幫使用者維護的對照表做計算**。Schema 如下：

```yaml
themes:
  - id: cybersecurity
    name_zh: 資安
    us_etfs: [CIBR, HACK, BUG]
    us_basket: [CRWD, PANW, ZS, FTNT, NET, S, OKTA]   # 自訂等權籃子，比 ETF 更敏感
    keywords_en: [cybersecurity, ransomware, data breach, zero trust]
    keywords_zh: [資安, 駭客, 勒索軟體]
    tw_stocks:
      - code: "7765"
        name: 中華資安
        market: TWSE          # TWSE（上市）或 TPEx（上櫃）
        relation: peer        # peer 同業 / supplier 供應商 / customer 客戶 / concept 概念
        strength: 3           # 1~3，關聯強度（使用者主觀判斷）
        revenue_exposure: null  # 相關營收占比（%），知道再填
        note: ""
      - { code: "3029", name: 零壹, market: TWSE, relation: peer, strength: 2 }
      - { code: "6214", name: 精誠, market: TWSE, relation: peer, strength: 2 }
      - { code: "6690", name: 安碁資訊, market: TPEx, relation: peer, strength: 3 }

  - id: space_leo
    name_zh: 太空／低軌衛星
    us_etfs: [UFO, ARKX, ROKT]
    us_basket: [RKLB, ASTS, LUNR, PL, IRDM]
    keywords_en: [SpaceX, satellite, Starlink, launch, low earth orbit]
    keywords_zh: [低軌衛星, 太空, 星鏈]
    tw_stocks:
      - { code: "3491", name: 昇達科, market: TPEx, relation: supplier, strength: 3 }
      - { code: "2313", name: 華通,   market: TWSE, relation: supplier, strength: 3 }
      - { code: "6285", name: 啟碁,   market: TWSE, relation: supplier, strength: 2 }
      - { code: "5222", name: 全訊,   market: TPEx, relation: supplier, strength: 2 }
      - { code: "3105", name: 穩懋,   market: TPEx, relation: supplier, strength: 2 }

  # 其他初始題材（先建骨架，由使用者補齊台股清單）：
  # ai_server, cpo_silicon_photonics, semiconductors, memory, power_grid,
  # nuclear_uranium, robotics, quantum, defense_drones, cloud_software
```

**要求：**
- 以上台股代號／市場別是起始範例，**程式第一次跑 `validate-config` 時要逐檔向 TWSE/TPEx 查證代號、名稱、市場別**，不符就報錯列出。
- 美股代號也要用 yfinance 驗證能抓到資料。
- 一檔台股可以出現在多個題材中。

`config/settings.yaml` 範例：

```yaml
benchmarks:
  us: SPY
  us_tech: QQQ
  tw: "^TWII"          # 加權指數；抓不到就用 0050
lookbacks: [1, 5, 20]   # 天
volume_avg_window: 20
thresholds:
  hot_score: 70         # 熱度分數 >= 70 列為「熱」
  lag_tw_rs_max: 0      # 台股籃子相對大盤 5 日報酬 <= 0 視為「還沒跟上」
  min_volume_ratio: 1.5
notify:
  telegram: true
  discord: false
  top_n: 5
news:
  max_items_per_theme: 5
  lookback_hours: 36
llm_summary: false      # Phase 4 才開
```

---

## 4. 指標與訊號邏輯

所有計算用**日線收盤資料**，在 `signals/` 內寫成純函式（輸入 DataFrame、輸出 DataFrame），方便測試。

### 4.1 單一標的指標（`metrics.py`）
| 指標 | 定義 |
|---|---|
| `ret_Nd` | N 日報酬（N = 1, 5, 20） |
| `rs_Nd` | 相對強弱 = `ret_Nd(標的) - ret_Nd(benchmark)` |
| `vol_ratio` | 當日成交量 ／ 過去 20 日平均量 |
| `z_1d` | 當日報酬 ／ 過去 60 日日報酬標準差 |
| `near_high` | 收盤價距 52 週高點的百分比 |

### 4.2 題材熱度分數（`theme_score.py`），0~100
針對每個題材，把 ETF 與 `us_basket` 合併計算：

| 成分 | 權重（預設，可在 settings 調） | 說明 |
|---|---|---|
| 5 日相對強弱 | 30% | 籃子等權平均 `rs_5d` |
| 1 日 z-score | 20% | 今天動得是不是「異常」 |
| 量比 | 20% | 籃子平均 `vol_ratio` |
| 廣度 | 15% | 籃子內 `ret_1d > 0` 的比例 |
| 加速度 | 15% | `rs_5d` 今天在所有題材中的排名 vs 5 日前的排名變化 |

每個成分先在「所有題材之間」做百分位排名（0~100），再加權。這樣分數是**相對**的，不受大盤漲跌影響。

### 4.3 落差偵測（`lag.py`）
條件同時成立 → 列為「落差候選」：
1. 美股題材熱度 ≥ `hot_score`。
2. 對應台股籃子（以 `strength` 加權）相對加權指數的 5 日報酬 ≤ `lag_tw_rs_max`。
3. 個股層級：列出 `strength >= 2` 且 5 日相對強弱最低的前幾檔，並附當日量比。

輸出欄位：題材、美股熱度、美股 5 日 RS、台股籃子 5 日 RS、落後檔清單。

### 4.4 歷史紀錄
每日把各題材分數 append 到 `data/theme_scores.csv`（欄位：date, theme_id, score, 各成分值）。報告要能顯示**連續幾天上榜**與「新上榜」標記，新上榜比已經熱很久的更重要。

---

## 5. 開發階段（Phases）

### Phase 0：專案骨架
- 建立目錄結構、`requirements.txt`、`pytest` 設定、`README.md`。
- `config.py` 用 pydantic 定義 themes／settings schema，寫好讀檔與驗證。
- `calendar.py`：判斷美股、台股是否為交易日（可用 `pandas_market_calendars` 處理美股；台股休市日從 TWSE 公告或手動維護 YAML）。

**驗收：** `pytest` 通過；`python -m radar.cli validate-config` 對範例 `themes.yaml` 做格式檢查（此時先不打網路）。

### Phase 1：美股題材熱度（MVP 核心）
- `fetchers/us_prices.py`：批次抓所有 ETF + 籃子 + benchmark 的近 300 日日線；本地快取（同一天不重抓）；失敗重試 3 次、指數退避。
- `signals/metrics.py`、`signals/theme_score.py` 實作 4.1、4.2。
- `report/markdown.py`：產出 `reports/YYYY-MM-DD-us.md`，內容：
  - 熱度排行表（全部題材）
  - 「新上榜」與「連續上榜天數」
  - 每個熱門題材內個股漲幅與量比明細
- `storage.py`：append `data/theme_scores.csv`。
- CLI：`python -m radar.cli us-report [--date YYYY-MM-DD]`。

**驗收：**
- 用 fixtures（假行情）測試：構造一個明顯放量大漲的題材，分數必須排第一。
- 實際跑一次能產出報告，且非交易日自動跳過並印出原因。

### Phase 2：台股對照與落差偵測
- `fetchers/tw_prices.py`：
  - 上市：TWSE OpenAPI 每日收盤行情（全部個股）。
  - 上櫃：TPEx OpenAPI 每日收盤行情。
  - 歷史日線不足時，用 yfinance（`XXXX.TW` / `XXXX.TWO`）補。
- `validate-config` 加上線上查證：台股代號、名稱、市場別是否正確；美股代號是否抓得到資料。
- `signals/lag.py` 實作 4.3。
- 報告新增「台股對照」區塊：每個熱門題材列出台股清單與其 1／5 日相對強弱，落差候選以醒目標記顯示。
- CLI：`python -m radar.cli tw-check`：台股收盤後，針對前一晚美股熱門題材，檢查台股相關股今日表現（有沒有跟漲、量有沒有出來）。

**驗收：**
- fixtures 測試：美股熱 + 台股平 → 被列為落差候選；美股熱 + 台股已大漲 → 不列入。
- `validate-config` 能抓出故意寫錯的代號。

### Phase 3：新聞與催化劑
- `fetchers/news.py`：
  - Google News RSS：用每個題材的 `keywords_en` 搜尋（`https://news.google.com/rss/search?q=...&hl=en-US&gl=US&ceid=US:en`），中文關鍵字另用 `hl=zh-TW&gl=TW&ceid=TW:zh-Hant` 抓台灣媒體。
  - Yahoo Finance 個股 RSS：熱門題材籃子內漲最多的 3 檔。
  - SEC EDGAR：熱門題材籃子公司近 2 日的 8-K（EDGAR 要求 User-Agent 帶聯絡資訊，**從環境變數讀取，不要寫死在程式碼**）。
  - 依標題相似度去重；只留 `lookback_hours` 內的新聞。
- 「新聞熱度」：每題材的新聞數量 vs 過去 20 日平均，做為報告參考欄位（**先不併入熱度分數**，避免雜訊）。
- 「台灣媒體落差」指標：英文新聞已爆量、但中文新聞數量仍低 → 標記「台灣媒體尚未跟上」。
- 報告每個熱門題材附 3~5 則新聞標題與連結。

**驗收：** RSS fixtures 測試去重與時間過濾；實際報告中熱門題材都有新聞連結。

### Phase 4：推播、排程、未知題材探索
- `notify/telegram.py`：發送精簡摘要（前 N 名題材、分數、新上榜標記、落差候選台股），附完整報告連結。Token 與 chat id 從環境變數讀取。
- `.github/workflows/theme_radar.yml`：
  - `cron: '30 22 * * 1-5'`（UTC，= 台灣 06:30 週二～週六）→ `us-report`
  - `cron: '30 6 * * 1-5'`（UTC，= 台灣 14:30 週一～週五）→ `tw-check`
  - 加 `workflow_dispatch` 可手動觸發。
  - 跑完把 `data/`、`reports/` commit 回 repo（使用 `GITHUB_TOKEN`，設定 `permissions: contents: write`）。
  - 注意 GitHub cron 可能延遲 5~30 分鐘，屬正常。
- **未知題材探索**（避免只看得到自己已經定義的題材）：
  - 維護一個較大的美股清單 `config/universe.csv`（例如 S&P 500 + 中小型熱門股，含 sector／industry 欄位，可由 yfinance `info` 一次性產生後存檔）。
  - 每日按 industry 分組計算等權報酬與量比，找出**不在 themes.yaml 裡、但排名前列**的產業 → 報告中列為「可能的新題材，請人工檢視」。
- （選配）LLM 摘要：`settings.yaml` 的 `llm_summary: true` 時，把熱門題材的新聞標題送 Claude API，產生「為什麼漲」的 2 句中文摘要。API key 用環境變數 `ANTHROPIC_API_KEY`；失敗時略過，不影響主流程。

**驗收：** 手動觸發 workflow 能收到 Telegram 訊息；repo 內出現當日報告與更新後的 CSV。

### Phase 5：回顧與檢討（讓工具越用越準）
- `python -m radar.cli review --days 60`：統計過去被列為「落差候選」的台股，在之後 1／3／5／10 個交易日相對大盤的表現。
- 依題材、`relation`、`strength` 分組比較，幫助使用者修正對照表（例如某些「概念股」根本不跟）。
- 靜態 HTML 儀表板（GitHub Pages）：題材熱度趨勢折線、落差候選歷史勝率。

**驗收：** 能產出回顧表；HTML 報告在瀏覽器正常顯示。

---

## 6. 報告格式範例（Markdown）

```markdown
# 美股題材雷達 2026-12-03（美股 12/02 收盤）

## 🔥 熱度排行
| 排名 | 題材 | 分數 | 5日RS | 量比 | 廣度 | 連續上榜 | 備註 |
|---|---|---|---|---|---|---|---|
| 1 | 太空／低軌衛星 | 92 | +11.3% | 2.4x | 5/5 | 🆕 | |
| 2 | 資安 | 81 | +6.1% | 1.9x | 6/7 | 3 天 | |

## 🇹🇼 台股落差候選
### 太空／低軌衛星（美股熱度 92）
| 代號 | 名稱 | 關係 | 強度 | 台股5日RS | 今日量比 |
|---|---|---|---|---|---|
| 3491 | 昇達科 | supplier | 3 | -1.2% | 0.8x |

**相關新聞**
- [標題](連結) — 來源，時間

## 🧭 可能的新題材（未在對照表中）
- Industry: Uranium（5日 +9.8%，量比 2.1x）

> 本報告由程式自動產生，僅供研究參考，不構成投資建議。
```

---

## 7. 工程要求（給實作者）

1. **所有網路請求**走 `fetchers/base.py` 的共用函式：timeout、重試、快取、適度延遲（TWSE/TPEx 每次請求間隔 ≥ 1 秒）。
2. **任一資料來源失敗不能讓整份報告失敗**：該區塊顯示「資料暫缺」，其他照常產出；最後在推播中附上錯誤摘要。
3. **秘密資訊**（Telegram token、API key、EDGAR User-Agent 聯絡資訊）只從環境變數／GitHub Secrets 讀取，不得寫入程式碼或 commit。
4. 計算邏輯為純函式，`tests/` 內對指標、分數、落差判斷都要有單元測試；CI 測試不打外部網路。
5. 日期一律明確區分「美股交易日」與「台股交易日」；時區用 `zoneinfo`（`America/New_York`、`Asia/Taipei`）。
6. 加上 `--dry-run`（不推播、不寫檔，只印出結果）方便本地測試。
7. 程式碼註解與 log 訊息可用中文；變數與函式命名用英文。
8. 不修改本 repo 既有的 `main.py` 與 `daily_cb_check.yml`。

---

## 8. GitHub Secrets 清單

| 名稱 | 用途 | 何時需要 |
|---|---|---|
| `TELEGRAM_BOT_TOKEN` | Telegram 推播 | Phase 4 |
| `TELEGRAM_CHAT_ID` | Telegram 推播對象 | Phase 4 |
| `DISCORD_WEBHOOK_URL` | Discord 推播（選配） | Phase 4 |
| `SEC_USER_AGENT` | EDGAR 要求的 User-Agent（名稱 + email） | Phase 3 |
| `FINMIND_TOKEN` | 台股進階資料（選配） | Phase 2 之後 |
| `ANTHROPIC_API_KEY` | LLM 新聞摘要（選配） | Phase 4 |

---

## 9. 風險與限制

| 風險 | 對策 |
|---|---|
| yfinance 為非官方、偶爾被限流或改版 | 快取 + 重試；`us_prices.py` 介面抽象化，日後可換成付費 API（Polygon、Tiingo 等） |
| TWSE/TPEx API 欄位變動 | 解析處集中在一個函式，並以 fixture 測試；解析失敗時明確報錯 |
| 對照表品質決定一切 | Phase 5 回顧功能量化每檔的「跟漲度」，定期汰換 |
| 題材訊號常常是「已經漲完」 | 報告強調「新上榜」與「加速度」，而非單純漲幅 |
| 概念股與題材實際營收關聯低 | `strength`、`revenue_exposure` 欄位，報告預設只列 `strength >= 2` |

---

## 10. 建議的第一個指令（給 Claude Code）

> 請閱讀 `theme_radar/PLAN.md`，從 Phase 0 開始實作。完成每個 Phase 後執行測試，回報驗收條件的達成狀況，等我確認後再進下一個 Phase。
