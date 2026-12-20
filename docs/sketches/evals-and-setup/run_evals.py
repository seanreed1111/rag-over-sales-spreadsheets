"""Run the eval harness, save results, compare to a baseline.
NOT part of the demo; written for the evals-first doc.

  uv run python run_evals.py                      # all slices
  uv run python run_evals.py --slice s4_search    # one slice while you work on it
  uv run python run_evals.py --set-baseline       # promote this run to the baseline
  uv run python run_evals.py --fail-on-regression --tolerance 0.02   # CI gate
"""
import argparse
import sys
from pathlib import Path

from evalkit.core import ResultStore, build_manifest, find_regressions
from evalkit.slices import EVALS, RAW, RECALC
from xlrag.config import Settings

ROOT = Path(__file__).resolve().parent


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--slice", action="append", help="run only these slices (repeatable)")
    ap.add_argument("--set-baseline", action="store_true")
    ap.add_argument("--fail-on-regression", action="store_true")
    ap.add_argument("--tolerance", type=float, default=0.0)
    ap.add_argument("--results-dir", default="eval_results")
    args = ap.parse_args()

    store = ResultStore(ROOT / args.results_dir)
    settings = Settings().model_dump(mode="json", exclude={"voyage_api_key", "cohere_api_key", "anthropic_api_key"})
    manifest = build_manifest(ROOT, [ROOT / RAW, ROOT / RECALC], settings)
    chosen = [e for e in EVALS if not args.slice or e.slice in args.slice]

    reports = []
    for ev in chosen:
        r = ev.run()
        reports.append(r)
        if r.skipped:
            print(f"SKIP  {r.slice:13} {r.eval_name:26} {r.skipped}")
            continue
        fails = [c.case_id for c in r.cases if not c.passed]
        metrics = "  ".join(f"{k}={v:g}" for k, v in r.metrics.items())
        print(f"{'ok  ' if not fails else 'FAIL'}  {r.slice:13} {r.eval_name:26} {metrics}"
              + (f"   failing: {', '.join(fails)}" if fails else ""))

    run_dir = store.save(manifest, reports)
    print(f"\nsaved {len(reports)} reports to {run_dir.relative_to(ROOT)}  (code {manifest.code_hash})")

    regressions = find_regressions(reports, store.load_baseline(), args.tolerance)
    for g in regressions:
        print(f"REGRESSION {g.key} {g.metric}: {g.baseline:g} -> {g.current:g}")
    if args.set_baseline:
        store.set_baseline(reports)
        print("baseline updated")
    return 1 if (args.fail_on_regression and regressions) else 0


if __name__ == "__main__":
    sys.exit(main())
