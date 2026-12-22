"""
Reporting layer.

Three cuts of the same reconciliation, because three different people act on it:

  by root cause  - the process owner, who fixes the thing that caused it
  by customer    - the account manager, who has the conversation
  by mode/lane   - the operations lead, who knows which terminal is involved

The money column is signed throughout. Under-billing and over-billing are not the
same problem and should never be netted into one number: one is lost revenue, the
other is a credit note and a damaged relationship.
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd


def _fmt_money(v: float) -> str:
    return f"{v:,.2f}"


def summary_by_root_cause(results: pd.DataFrame) -> pd.DataFrame:
    df = results.copy()
    out = (
        df.groupby("root_cause")
        .agg(
            shipments=("shipment_id", "size"),
            under_billed=("variance", lambda s: s[s < 0].sum()),
            over_billed=("variance", lambda s: s[s > 0].sum()),
            net_variance=("variance", "sum"),
        )
        .reset_index()
    )
    out["pct_of_shipments"] = (out["shipments"] / len(df)).round(4)
    out["abs_exposure"] = (out["under_billed"].abs() + out["over_billed"]).round(2)
    for c in ["under_billed", "over_billed", "net_variance"]:
        out[c] = out[c].round(2)
    return out.sort_values("abs_exposure", ascending=False).reset_index(drop=True)


def summary_by_customer(results: pd.DataFrame) -> pd.DataFrame:
    findings = results[results["root_cause"] != "MATCHED"]
    out = (
        results.groupby(["customer_id", "customer_name"])
        .agg(
            shipments=("shipment_id", "size"),
            expected_revenue=("expected_amount", "sum"),
            billed_revenue=("billed_amount", "sum"),
        )
        .reset_index()
    )
    f = (
        findings.groupby(["customer_id", "customer_name"])
        .agg(
            findings=("shipment_id", "size"),
            abs_exposure=("variance", lambda s: s.abs().sum()),
        )
        .reset_index()
    )
    out = out.merge(f, on=["customer_id", "customer_name"], how="left")
    out[["findings", "abs_exposure"]] = out[["findings", "abs_exposure"]].fillna(0)
    out["findings"] = out["findings"].astype(int)
    out["finding_rate"] = (out["findings"] / out["shipments"]).round(4)
    out["exposure_pct_of_revenue"] = (
        out["abs_exposure"] / out["expected_revenue"].replace(0, pd.NA)
    ).round(4)
    for c in ["expected_revenue", "billed_revenue", "abs_exposure"]:
        out[c] = out[c].round(2)
    return out.sort_values("abs_exposure", ascending=False).reset_index(drop=True)


def summary_by_lane(results: pd.DataFrame) -> pd.DataFrame:
    findings = results[results["root_cause"] != "MATCHED"]
    out = (
        findings.groupby(["mode", "origin", "destination"])
        .agg(
            findings=("shipment_id", "size"),
            abs_exposure=("variance", lambda s: round(s.abs().sum(), 2)),
            dominant_cause=("root_cause", lambda s: s.value_counts().idxmax()),
        )
        .reset_index()
    )
    return out.sort_values("abs_exposure", ascending=False).reset_index(drop=True)


def print_console_report(results: pd.DataFrame, detection: pd.DataFrame | None) -> None:
    total = len(results)
    findings = results[results["root_cause"] != "MATCHED"]
    exposure = findings["variance"].abs().sum()
    expected_revenue = results["expected_amount"].sum()

    print()
    print("=" * 74)
    print("  VALIDATE - OPERATIONAL-TO-FINANCIAL RECONCILIATION")
    print("=" * 74)
    print(f"  Shipments reconciled      {total:>12,}")
    print(f"  Findings                  {len(findings):>12,}   ({len(findings)/total:.1%} of volume)")
    print(f"  Contracted revenue        {_fmt_money(expected_revenue):>12}")
    print(f"  Absolute exposure         {_fmt_money(exposure):>12}   ({exposure/expected_revenue:.2%} of revenue)")
    print(f"  Net variance              {_fmt_money(findings['variance'].sum()):>12}")

    print()
    print("-" * 74)
    print("  BY ROOT CAUSE")
    print("-" * 74)
    rc = summary_by_root_cause(results)
    print(f"  {'Root cause':<24}{'Count':>8}{'Under':>14}{'Over':>14}{'Exposure':>14}")
    for _, r in rc.iterrows():
        print(
            f"  {r['root_cause']:<24}{r['shipments']:>8,}"
            f"{_fmt_money(r['under_billed']):>14}"
            f"{_fmt_money(r['over_billed']):>14}"
            f"{_fmt_money(r['abs_exposure']):>14}"
        )

    print()
    print("-" * 74)
    print("  BY CUSTOMER  (top 5 by exposure)")
    print("-" * 74)
    cu = summary_by_customer(results).head(5)
    print(f"  {'Customer':<26}{'Shipments':>10}{'Findings':>10}{'Exposure':>14}{'% rev':>9}")
    for _, r in cu.iterrows():
        pct = "" if pd.isna(r["exposure_pct_of_revenue"]) else f"{r['exposure_pct_of_revenue']:.2%}"
        print(
            f"  {r['customer_name'][:25]:<26}{r['shipments']:>10,}{r['findings']:>10,}"
            f"{_fmt_money(r['abs_exposure']):>14}{pct:>9}"
        )

    print()
    print("-" * 74)
    print("  BY LANE  (top 5 by exposure)")
    print("-" * 74)
    ln = summary_by_lane(results).head(5)
    print(f"  {'Lane':<20}{'Findings':>10}{'Exposure':>14}   Dominant cause")
    for _, r in ln.iterrows():
        lane = f"{r['mode']} {r['origin']}>{r['destination']}"
        print(
            f"  {lane:<20}{r['findings']:>10,}{_fmt_money(r['abs_exposure']):>14}   {r['dominant_cause']}"
        )

    if detection is not None:
        print()
        print("-" * 74)
        print("  DETECTION ACCURACY  (synthetic data only - scored against injected faults)")
        print("-" * 74)
        print(f"  {'Injected fault':<24}{'Count':>8}{'Identified':>13}{'Rate':>9}")
        for _, r in detection.iterrows():
            print(
                f"  {r['injected_fault']:<24}{r['count']:>8,}"
                f"{r['correctly_identified']:>13,}{r['detection_rate']:>9.1%}"
            )

    print()
    print("=" * 74)
    print()


def write_outputs(results: pd.DataFrame, detection: pd.DataFrame | None, out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)

    results.to_csv(out_dir / "reconciliation_detail.csv", index=False)
    summary_by_root_cause(results).to_csv(out_dir / "summary_by_root_cause.csv", index=False)
    summary_by_customer(results).to_csv(out_dir / "summary_by_customer.csv", index=False)
    summary_by_lane(results).to_csv(out_dir / "summary_by_lane.csv", index=False)

    actionable = results[results["root_cause"] != "MATCHED"].copy()
    actionable = actionable.sort_values("variance", key=lambda s: s.abs(), ascending=False)
    actionable.to_csv(out_dir / "exceptions_worklist.csv", index=False)

    if detection is not None:
        detection.to_csv(out_dir / "detection_accuracy.csv", index=False)
