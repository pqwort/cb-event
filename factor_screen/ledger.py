"""試驗帳本：每評估一個假說就 append 一行。n_trials 決定多重檢驗校正力度，
所以「每次試驗都要記，包含失敗和參數微調」，不可刪改。"""
from __future__ import annotations
import json, datetime
from pathlib import Path

LEDGER = Path(__file__).parent / "ledger.jsonl"


def append(record: dict, path: Path = LEDGER) -> None:
    record = {"ts": datetime.datetime.now(datetime.timezone.utc).isoformat(), **record}
    with open(path, "a", encoding="utf-8") as f:
        f.write(json.dumps(record, ensure_ascii=False) + "\n")


def read(path: Path = LEDGER) -> list[dict]:
    if not Path(path).exists():
        return []
    return [json.loads(l) for l in Path(path).read_text(encoding="utf-8").splitlines() if l.strip()]


def n_trials(path: Path = LEDGER) -> int:
    """累計試驗數：同一 (id, params) 重跑不重複計，但改參數算新試驗。"""
    seen = {(r["id"], json.dumps(r.get("params", {}), sort_keys=True)) for r in read(path)}
    return len(seen)
