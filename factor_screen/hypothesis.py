"""假說的標準格式。夜間任務把每個抓到的假說存成 hypotheses/<id>.json。"""
from __future__ import annotations
import json
from dataclasses import dataclass, field, asdict
from pathlib import Path

REQUIRED = ("id", "title", "source_url", "factor", "direction")


@dataclass
class Hypothesis:
    id: str                      # 唯一代號，例如 "mom_12_1"
    title: str
    source_url: str              # 出處（論文/論壇連結）
    factor: str                  # factors/ 底下註冊的函式名稱
    direction: int               # +1：因子越大報酬越高；-1 相反
    params: dict = field(default_factory=dict)
    claimed_t: float | None = None   # 來源宣稱的 t 值，只作紀錄，不參與篩選
    notes: str = ""

    @staticmethod
    def load(path: Path) -> "Hypothesis":
        d = json.loads(Path(path).read_text(encoding="utf-8"))
        missing = [k for k in REQUIRED if k not in d]
        if missing:
            raise ValueError(f"{path}: 缺少欄位 {missing}")
        if d["direction"] not in (1, -1):
            raise ValueError(f"{path}: direction 必須是 1 或 -1")
        return Hypothesis(**{k: v for k, v in d.items() if k in Hypothesis.__dataclass_fields__})

    def dump(self, directory: Path) -> Path:
        p = Path(directory) / f"{self.id}.json"
        p.write_text(json.dumps(asdict(self), ensure_ascii=False, indent=2), encoding="utf-8")
        return p
