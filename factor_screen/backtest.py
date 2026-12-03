"""固定的回測模板：每期依因子分組，多空等權，扣單邊交易成本，輸出 Newey-West t。
所有假說都走同一條流程，避免因流程差異產生 p-hacking 自由度。"""
from __future__ import annotations
from dataclasses import dataclass
import numpy as np
import pandas as pd
from stats import newey_west_t


@dataclass
class Data:
    returns: pd.DataFrame        # 日期 x 資產，該期「持有期」報酬
    # 可在此擴充 prices/volume/fundamentals


def long_short(factor: pd.DataFrame, fwd_ret: pd.DataFrame, direction: int,
               n_groups: int = 5, cost_bps: float = 20.0, min_assets: int = 30):
    """因子在 t 期末形成，吃 t+1 期報酬。回傳 (淨報酬序列, 平均單邊換手率)。"""
    f = factor * direction
    rows, turn, prev = {}, [], None
    for t in f.index[:-1]:
        x = f.loc[t].dropna()
        nxt = fwd_ret.shift(-1).loc[t].reindex(x.index).dropna()
        x = x.reindex(nxt.index)
        if len(x) < min_assets:
            continue
        rank = x.rank(method="first")
        g = pd.qcut(rank, n_groups, labels=False)
        long, short = x.index[g == n_groups - 1], x.index[g == 0]
        w = pd.Series(0.0, index=x.index)
        w[long] = 1 / len(long)
        w[short] = -1 / len(short)
        gross = float((w * nxt).sum())
        if prev is not None:
            idx = w.index.union(prev.index)
            to = float((w.reindex(idx, fill_value=0) - prev.reindex(idx, fill_value=0)).abs().sum()) / 2
        else:
            to = 1.0
        turn.append(to)
        rows[f.index[f.index.get_loc(t) + 1]] = gross - to * 2 * cost_bps / 1e4
        prev = w
    return pd.Series(rows, dtype=float), float(np.mean(turn)) if turn else float("nan")


def evaluate(factor: pd.DataFrame, data: Data, direction: int, periods_per_year: int = 12, **kw) -> dict:
    ret, turnover = long_short(factor, data.returns, direction, **kw)
    t, p = newey_west_t(ret.values)
    sr = float(ret.mean() / ret.std()) if len(ret) > 2 and ret.std() > 0 else float("nan")
    return dict(n_obs=int(len(ret)), mean=float(ret.mean()) if len(ret) else float("nan"),
                sr_period=sr, sr_annual=sr * np.sqrt(periods_per_year) if sr == sr else sr,
                t=float(t), p=float(p), turnover=turnover)
