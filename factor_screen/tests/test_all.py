import sys, subprocess, json, tempfile
from pathlib import Path
import numpy as np, pandas as pd
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from stats import newey_west_t, benjamini_hochberg, bonferroni, norm_ppf, norm_cdf, deflated_sharpe
from backtest import Data, long_short
import ledger


def test_ppf_roundtrip():
    for p in (0.001, 0.2, 0.5, 0.97):
        assert abs(norm_cdf(norm_ppf(p)) - p) < 1e-6


def test_nw_detects_and_rejects():
    rng = np.random.default_rng(0)
    t, _ = newey_west_t(rng.normal(0.5, 1, 400)); assert t > 5
    ts = [abs(newey_west_t(rng.normal(0, 1, 300))[0]) for _ in range(300)]
    assert np.mean(np.array(ts) > 3) < 0.02          # 純雜訊極少 t>3


def test_bh():
    assert benjamini_hochberg([0.001, 0.02, 0.9, 0.8], 0.05) == [True, True, False, False]
    assert benjamini_hochberg([0.03, 0.04, 0.05], 0.05) == [True, True, True]
    assert bonferroni([0.01, 0.04], 0.05) == [True, False]


def test_dsr_more_trials_lowers():
    a = deflated_sharpe(0.3, 200, 10, 0.01); b = deflated_sharpe(0.3, 200, 1000, 0.01)
    assert b < a


def test_longshort_no_lookahead():
    """因子 = 下一期報酬時應賺；因子 = 當期報酬（已知資訊）在隨機資料上不應賺。"""
    rng = np.random.default_rng(1)
    idx = pd.date_range("2000-01-31", periods=120, freq="ME")
    r = pd.DataFrame(rng.normal(0, .05, (120, 80)), idx, [f"a{i}" for i in range(80)])
    leak, _ = long_short(r.shift(-1), r, 1, cost_bps=0)
    ok, _ = long_short(r, r, 1, cost_bps=0)
    assert leak.mean() > 0.05 and abs(newey_west_t(ok.values)[0]) < 3


def test_ledger_counts_params_as_new_trial():
    p = Path(tempfile.mkdtemp()) / "l.jsonl"
    ledger.append({"id": "x", "params": {"a": 1}}, p); ledger.append({"id": "x", "params": {"a": 1}}, p)
    assert ledger.n_trials(p) == 1
    ledger.append({"id": "x", "params": {"a": 2}}, p)
    assert ledger.n_trials(p) == 2


def test_end_to_end_and_holdout_once():
    d = Path(tempfile.mkdtemp())
    rng = np.random.default_rng(2)
    idx = pd.date_range("1995-01-31", periods=360, freq="ME")
    pd.DataFrame(rng.normal(0, .06, (360, 60)), idx, [f"a{i}" for i in range(60)]).to_csv(d / "r.csv")
    # 用暫時帳本避免污染
    shutil_ledger = ROOT / "ledger.jsonl"; had = shutil_ledger.exists()
    before = shutil_ledger.read_text() if had else None
    try:
        base = [sys.executable, str(ROOT / "run_night.py"), "--returns", str(d / "r.csv"), "--holdout-start", "2015-01-01"]
        out = subprocess.run(base, capture_output=True, text=True); assert out.returncode == 0, out.stderr
        assert "mom_12_1" in out.stdout
        f1 = subprocess.run(base + ["--final", "mom_12_1"], capture_output=True, text=True); assert f1.returncode == 0, f1.stderr
        f2 = subprocess.run(base + ["--final", "mom_12_1"], capture_output=True, text=True)
        assert f2.returncode != 0 and "不可重複" in (f2.stderr + f2.stdout)
    finally:
        if had: shutil_ledger.write_text(before)
        elif shutil_ledger.exists(): shutil_ledger.unlink()
        for rp in (ROOT / "reports").glob("*.md"): rp.unlink()


if __name__ == "__main__":
    for k, v in list(globals().items()):
        if k.startswith("test_"):
            v(); print("ok", k)
