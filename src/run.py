"""
Pipeline entry point.

    python src/run.py                 # generate, reconcile, report
    python src/run.py --skip-generate # reconcile data already in data/
"""

from __future__ import annotations

import argparse
import subprocess
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from reconcile import reconcile, score_against_truth  # noqa: E402
from report import print_console_report, write_outputs  # noqa: E402


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--data-dir", type=Path, default=Path("data"))
    parser.add_argument("--out-dir", type=Path, default=Path("output"))
    parser.add_argument("--shipments", type=int, default=2400)
    parser.add_argument("--skip-generate", action="store_true")
    args = parser.parse_args()

    here = Path(__file__).resolve().parent

    if not args.skip_generate:
        subprocess.run(
            [
                sys.executable,
                str(here / "generate_data.py"),
                "--shipments",
                str(args.shipments),
                "--out-dir",
                str(args.data_dir),
            ],
            check=True,
        )

    t0 = time.perf_counter()
    results = reconcile(args.data_dir)
    detection = score_against_truth(results, args.data_dir)
    elapsed = time.perf_counter() - t0

    print_console_report(results, detection)
    write_outputs(results, detection, args.out_dir)

    print(f"  Reconciled {len(results):,} shipments in {elapsed:.2f}s")
    print(f"  Outputs written to {args.out_dir}/")
    print()


if __name__ == "__main__":
    main()
