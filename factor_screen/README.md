# factor_screen：夜間假說/因子初篩

流程：**抓假說 → 存成 JSON → 實作因子 → 固定回測 → 記帳 → 多重檢驗校正 → 報告 → 人工複核 → holdout 只測一次**

## 檔案
| 檔案 | 作用 |
|---|---|
| `hypotheses/*.json` | 每個假說一檔（格式見 `hypothesis.py`） |
| `factors/__init__.py` | 因子函式註冊表，新因子加在這裡（不得用未來資訊） |
| `backtest.py` | 固定回測模板：5 分組多空、扣成本、Newey-West t |
| `stats.py` | NW t、BH-FDR、Bonferroni、Deflated Sharpe |
| `ledger.jsonl` | 試驗帳本（只增不改，N 由它計算） |
| `run_night.py` | 夜間入口；`--final ID` 對 holdout 測一次 |
| `reports/` | 每日報告 |

## 用法
```bash
python3 factor_screen/run_night.py --returns data/returns.csv --holdout-start 2022-01-01
python3 factor_screen/run_night.py --returns data/returns.csv --holdout-start 2022-01-01 --final mom_12_1
python3 -I factor_screen/tests/test_all.py
```
`returns.csv`：index=日期，columns=資產，值=該期報酬（需自備資料，含已下市股票以免存活者偏誤）。

## 篩選規則
- 通過 = 發現期淨報酬 t>3（方向正確）且 BH-FDR(q=0.05) 且 DSR>0.95。
- p<0.05 已被 t>3 蘊含，不另設。
- 來源宣稱的 `claimed_t` 只作紀錄，**不參與篩選**，一律用自己資料重算。
- holdout 每個假說只能用一次；用過再改參數視為新假說（新 id）。

## 給 Claude Code 夜間任務的 prompt
```
你在 factor_screen/ 工作。任務：
1. 搜尋論文(SSRN/arXiv)、論壇、部落格中的因子/異象假說，每個存成 hypotheses/<id>.json
   （欄位照 hypothesis.py；source_url 必填；不要複製來源的統計數字當結論）。
2. 為尚未實作的 factor 在 factors/__init__.py 新增函式，只能用 t 期以前的資料。
3. 執行 python3 factor_screen/run_night.py --returns data/returns.csv --holdout-start 2022-01-01
4. 只彙整 reports/ 最新報告；禁止：修改 ledger.jsonl、調參數讓 t 變大、讀取 holdout 期資料、
   跑 --final。調參數視為新試驗，必須用新 id。
5. 不要輸出「找到有效因子」的結論，只列通過者與其 N、換手、成本後績效，由人複核。
```
