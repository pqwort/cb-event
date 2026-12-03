"""因子註冊表。每個因子是 f(data, **params) -> DataFrame(日期 x 資產)。
只能使用 t 時點以前的資訊（不得偷看未來）。夜間任務新增因子就在這裡加一個函式。"""
from __future__ import annotations
import numpy as np
import pandas as pd

REGISTRY: dict = {}


def register(fn):
    REGISTRY[fn.__name__] = fn
    return fn


@register
def momentum(data, lookback: int = 12, skip: int = 1) -> pd.DataFrame:
    """報酬動能：過去 lookback 期累積報酬，跳過最近 skip 期。data.returns 為月報酬。"""
    r = data.returns
    return (1 + r).rolling(lookback - skip).apply(np.prod, raw=True).shift(skip) - 1


@register
def short_term_reversal(data) -> pd.DataFrame:
    return data.returns.copy()
