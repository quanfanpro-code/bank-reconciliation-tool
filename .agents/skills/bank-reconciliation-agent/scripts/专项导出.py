"""只读历史快照，独立生成专项清单。"""
import argparse
from datetime import date
from decimal import Decimal
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent / "engine"))
from 批次底稿 import 专项


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--session", type=Path, required=True)
    p.add_argument("--output", type=Path, required=True)
    p.add_argument("--side", choices=["银行", "账上"], required=True)
    p.add_argument("--direction", choices=["收入", "支出"], required=True)
    for key in ("percent", "minimum"):
        p.add_argument("--"+key, type=Decimal)
    for key in ("include", "exclude", "states"):
        p.add_argument("--"+key, action="append", default=[])
    for key in ("start", "end"):
        p.add_argument("--"+key, type=lambda value: date.fromisoformat(value).isoformat())
    p.add_argument("--field")
    p.add_argument("--account")
    p.add_argument("--value-first", action="store_true")
    p.add_argument("--strict", action="store_true")
    args = p.parse_args()
    if any(v is not None and not v.is_finite() for v in (args.minimum, args.percent)):
        p.error("比例和金额必须为有限数")
    print(专项(**vars(args)))


if __name__ == "__main__":
    main()
