"""夜間評估：讀 hypotheses/*.json → 發現期回測 → 記帳 → FDR/DSR 校正 → 寫報告。
樣本外（holdout）在這裡完全不碰；通過者隔天人工複核後才用 --final 對 holdout 測一次。
用法：python run_night.py --returns data/returns.csv --holdout-start 2022-01-01
"""
from __future__ import annotations
import argparse, datetime, json, sys
from pathlib import Path
import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).parent))
import ledger
from backtest import Data, evaluate
from factors import REGISTRY
from hypothesis import Hypothesis
from stats import benjamini_hochberg, deflated_sharpe

T_MIN = 3.0   # Harvey-Liu-Zhu 門檻；p<0.05 已被它蘊含，不另設


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--returns", required=True, help="CSV：index=日期, columns=資產, 值=該期報酬")
    ap.add_argument("--holdout-start", required=True)
    ap.add_argument("--hyp-dir", default=str(Path(__file__).parent / "hypotheses"))
    ap.add_argument("--cost-bps", type=float, default=20.0)
    ap.add_argument("--fdr", type=float, default=0.05)
    ap.add_argument("--final", metavar="ID", help="對單一假說跑 holdout（每個假說只能跑一次）")
    a = ap.parse_args()

    ret = pd.read_csv(a.returns, index_col=0, parse_dates=True).sort_index()
    cut = pd.Timestamp(a.holdout_start)

    if a.final:
        done = [r for r in ledger.read() if r.get("stage") == "holdout" and r["id"] == a.final]
        if done:
            sys.exit(f"{a.final} 已經用過 holdout，不可重複（結果：{done[0]['result']}）")
        h = Hypothesis.load(Path(a.hyp_dir) / f"{a.final}.json")
        d = Data(returns=ret)                       # 因子需要完整歷史，但只評估 holdout 期間
        fac = REGISTRY[h.factor](d, **h.params)
        res = evaluate(fac.loc[cut:], Data(returns=ret.loc[cut:]), h.direction, cost_bps=a.cost_bps)
        ledger.append({"stage": "holdout", "id": h.id, "params": h.params, "result": res})
        print(json.dumps(res, indent=2)); return

    disc = Data(returns=ret.loc[:cut - pd.Timedelta(days=1)])
    results, errors = [], []
    for path in sorted(Path(a.hyp_dir).glob("*.json")):
        try:
            h = Hypothesis.load(path)
            if h.factor not in REGISTRY:
                raise KeyError(f"factor '{h.factor}' 尚未實作於 factors/")
            fac = REGISTRY[h.factor](disc, **h.params)
            res = evaluate(fac, disc, h.direction, cost_bps=a.cost_bps)
        except Exception as e:                      # 失敗也記帳並回報，不吞掉
            errors.append((path.name, repr(e))); continue
        ledger.append({"stage": "discovery", "id": h.id, "params": h.params, "result": res})
        results.append((h, res))

    N = ledger.n_trials()
    srs = [r["sr_period"] for _, r in results if r["sr_period"] == r["sr_period"]]
    sr_var = float(np.var(srs, ddof=1)) if len(srs) > 1 else float("nan")
    fdr_ok = benjamini_hochberg([r["p"] for _, r in results], a.fdr)

    lines = [f"# 夜間篩選報告 {datetime.date.today()}", "",
             f"- 本次評估 {len(results)} 個，帳本累計試驗 N={N}；發現期截止 {cut.date()}（之後為 holdout，未使用）",
             f"- 門檻：|t|>{T_MIN}、BH-FDR q={a.fdr}、成本 {a.cost_bps}bps 單邊", "",
             "| id | t | p | 年化SR | 換手 | n | t>3 | FDR | DSR | 通過 |", "|---|---|---|---|---|---|---|---|---|---|"]
    for (h, r), ok in zip(results, fdr_ok):
        dsr = deflated_sharpe(r["sr_period"], r["n_obs"], N, sr_var) if sr_var == sr_var else float("nan")
        t_ok = abs(r["t"]) > T_MIN and np.sign(r["mean"]) > 0   # direction 已套用，淨報酬須為正
        passed = t_ok and ok and (dsr != dsr or dsr > 0.95)
        lines.append(f"| {h.id} | {r['t']:.2f} | {r['p']:.4f} | {r['sr_annual']:.2f} | {r['turnover']:.2f} | "
                     f"{r['n_obs']} | {'Y' if t_ok else '-'} | {'Y' if ok else '-'} | {dsr:.2f} | {'**Y**' if passed else '-'} |")
    if errors:
        lines += ["", "## 失敗（需人工處理）"] + [f"- {n}: {e}" for n, e in errors]
    out = Path(__file__).parent / "reports" / f"{datetime.date.today()}.md"
    out.write_text("\n".join(lines), encoding="utf-8")
    print("\n".join(lines))


if __name__ == "__main__":
    main()
