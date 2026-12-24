"""Score finsheet against the known answers, figure by figure."""
from __future__ import annotations

import argparse
import json
import os
from collections import Counter
from pathlib import Path

from finsheet import Chart, ModelMapper, convert


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("split", choices=["dev", "test"])
    ap.add_argument("--data", default=str(Path(__file__).parent / "data"))
    ap.add_argument("--model-url")
    ap.add_argument("--model")
    ap.add_argument("--verbose", action="store_true")
    a = ap.parse_args()
    chart = Chart.load()
    mapper = ModelMapper(chart, a.model_url, a.model, os.getenv("FINSHEET_API_KEY")) if a.model_url else None
    n, wrong, model_failures = Counter(), Counter(), 0
    files = sorted((Path(a.data) / a.split).glob("*.xlsx"))
    for path in files:
        spec = json.loads(path.with_suffix(".truth.json").read_text())
        truth = {f["ref"]: f for f in spec["facts"]}
        r = convert(path, chart, mapper)
        model_failures += any("Model step failed" in i.message for i in r.issues)
        got = {f.ref: f for f in r.facts}
        clean = True
        for ref, t in truth.items():
            n["figures"] += 1
            f = got.get(ref)
            if f is None:
                n["missing"] += 1
                clean = False
                wrong[(t["label"], t["account"], "missing")] += 1
                continue
            period_ok = (str(f.period), f.scenario) == (t["period"], t["scenario"])
            value_ok = abs(f.value - t["value"]) < 0.01 + abs(t["value"]) * 1e-9
            n["read"] += period_ok and value_ok
            if period_ok and value_ok and f.account == t["account"]:
                n["right"] += 1
                continue
            clean = False
            n["wrong"] += 1
            n["wrong_unflagged"] += f.confidence >= 0.85
            what = f.account if f.account != t["account"] else f"period {f.period} {f.scenario}" if not period_ok else f"value {f.value}"
            wrong[(t["label"], t["account"], what)] += 1
            if a.verbose and not (period_ok and value_ok):
                print(path.name, ref, t, f.period, f.scenario, f.value, spec["options"])
        n["extra"] += len(set(got) - set(truth))
        n["clean"] += clean
        n["checks"] += len(r.checks)
        n["checks_ok"] += sum(c.ok for c in r.checks)
    tot = n["figures"]
    print(f"{a.split}: {len(files)} workbooks, {tot:,} figures")
    print(f"  fully right (account, period, sign, scale)  {n['right'] / tot:7.2%}")
    print(f"  number and period right, any account        {n['read'] / tot:7.2%}")
    print(f"  left out (reported to the user)             {n['missing'] / tot:7.2%}")
    print(f"  wrong, flagged for review                   {(n['wrong'] - n['wrong_unflagged']) / tot:7.2%}")
    print(f"  wrong, NOT flagged                          {n['wrong_unflagged'] / tot:7.2%}")
    print(f"  extra figures                               {n['extra']:7}")
    print(f"  workbooks with no mistakes                  {n['clean']:4}/{len(files)}")
    print(f"  arithmetic checks passing                   {n['checks_ok']}/{n['checks']}")
    if model_failures:
        print(f"  MODEL STEP FAILED on {model_failures} workbooks; those used rules only")
    if a.split == "dev" or a.verbose:
        for (label, want, have), k in wrong.most_common(25):
            print(f"    {k:4}  {label!r}: want {want}, got {have}")


if __name__ == "__main__":
    main()
