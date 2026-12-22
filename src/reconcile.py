"""
Reconciliation engine.

Takes the operational record, the financial record and the contracted rate card,
and answers one question for every shipment: does what was billed agree with what
the contract says should have been billed, and if not, why.

The "why" is the point. A variance report that says an invoice is wrong by R$ 412
tells you to issue a credit note. A variance report that says the invoice is wrong
because the origin terminal captured the weight in pounds tells you to fix the
terminal. The first is repeated every cycle; the second ends.

Root causes are tested in a fixed order, from the unambiguous to the inferred, and
the first match wins. That order is deliberate: a duplicate is a duplicate whatever
else is wrong with it.
"""

from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

# Below this, treat as rounding noise rather than a finding.
MATERIALITY_ABS = 0.05
MATERIALITY_PCT = 0.001

FINDING_ORDER = [
    "UNBILLED_EVENT",
    "DUPLICATE_BILLING",
    "MASTER_DATA_ERROR",
    "SURCHARGE_OMITTED",
    "RATE_MISAPPLIED",
    "UNEXPLAINED_VARIANCE",
]


def load(data_dir: Path) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    shipments = pd.read_csv(data_dir / "shipments.csv", parse_dates=["ship_date"])
    invoices = pd.read_csv(data_dir / "invoices.csv", parse_dates=["invoice_date"])
    rate_card = pd.read_csv(data_dir / "rate_card.csv")
    return shipments, invoices, rate_card


def expected_amounts(shipments: pd.DataFrame, rate_card: pd.DataFrame) -> pd.DataFrame:
    """Price every shipment against its own contract."""
    df = shipments.merge(
        rate_card,
        on=["customer_id", "customer_name", "mode", "origin", "destination"],
        how="left",
        validate="many_to_one",
    )
    missing = df["rate_per_kg"].isna().sum()
    if missing:
        raise ValueError(
            f"{missing} shipment(s) have no contracted rate. "
            "A shipment that cannot be priced is a contract gap, not a billing error."
        )

    linehaul = np.maximum(df["chargeable_weight_kg"] * df["rate_per_kg"], df["minimum_charge"])
    df["expected_amount"] = (linehaul * (1 + df["fuel_surcharge_pct"])).round(2)
    df["expected_amount_ex_surcharge"] = linehaul.round(2)
    return df


def collapse_invoices(invoices: pd.DataFrame) -> pd.DataFrame:
    """One row per shipment, carrying how many invoices referenced it."""
    agg = (
        invoices.groupby("shipment_id")
        .agg(
            invoice_count=("invoice_id", "size"),
            billed_amount=("billed_amount", "sum"),
            first_billed_amount=("billed_amount", "first"),
            billed_weight_kg=("billed_weight_kg", "first"),
            invoice_ids=("invoice_id", lambda s: "|".join(sorted(s))),
        )
        .reset_index()
    )
    return agg


def classify(row: pd.Series) -> str:
    """Assign a root cause to one shipment. Order matters; first match wins."""
    if row["invoice_count"] == 0:
        return "UNBILLED_EVENT"

    if row["invoice_count"] > 1:
        return "DUPLICATE_BILLING"

    if not _material(row["variance"], row["expected_amount"]):
        return "MATCHED"

    # Weight on the invoice disagrees with weight on the shipment record.
    if abs(row["billed_weight_kg"] - row["chargeable_weight_kg"]) > 0.05:
        return "MASTER_DATA_ERROR"

    # Billed amount equals the line haul with no surcharge on top.
    if abs(row["billed_amount"] - row["expected_amount_ex_surcharge"]) <= MATERIALITY_ABS:
        return "SURCHARGE_OMITTED"

    # Weight agrees, surcharge is present, amount still differs: the rate was wrong.
    return "RATE_MISAPPLIED"


def _material(variance: float, base: float) -> bool:
    if pd.isna(variance):
        return False
    return abs(variance) > max(MATERIALITY_ABS, abs(base) * MATERIALITY_PCT)


def reconcile(data_dir: Path) -> pd.DataFrame:
    shipments, invoices, rate_card = load(data_dir)

    expected = expected_amounts(shipments, rate_card)
    billed = collapse_invoices(invoices)

    df = expected.merge(billed, on="shipment_id", how="left")

    df["invoice_count"] = df["invoice_count"].fillna(0).astype(int)
    df["billed_amount"] = df["billed_amount"].fillna(0.0)
    df["billed_weight_kg"] = df["billed_weight_kg"].fillna(df["chargeable_weight_kg"])
    df["invoice_ids"] = df["invoice_ids"].fillna("")

    df["variance"] = (df["billed_amount"] - df["expected_amount"]).round(2)
    df["variance_pct"] = np.where(
        df["expected_amount"] != 0,
        (df["variance"] / df["expected_amount"]).round(4),
        np.nan,
    )

    df["root_cause"] = df.apply(classify, axis=1)

    cols = [
        "shipment_id",
        "ship_date",
        "customer_id",
        "customer_name",
        "mode",
        "origin",
        "destination",
        "chargeable_weight_kg",
        "billed_weight_kg",
        "rate_per_kg",
        "expected_amount",
        "billed_amount",
        "variance",
        "variance_pct",
        "invoice_count",
        "invoice_ids",
        "root_cause",
    ]
    return df[cols].sort_values("shipment_id").reset_index(drop=True)


def score_against_truth(results: pd.DataFrame, data_dir: Path) -> pd.DataFrame | None:
    """
    Compare what the engine found against the faults the generator injected.

    Only possible because the data is synthetic. On real data there is no ground
    truth, which is exactly why the classification has to be defensible on its own.
    """
    truth_path = data_dir / "ground_truth.csv"
    if not truth_path.exists():
        return None

    truth = pd.read_csv(truth_path)
    merged = results.merge(truth, on="shipment_id", how="left")
    merged["injected_fault"] = merged["injected_fault"].fillna("MATCHED")

    rows = []
    for fault in sorted(merged["injected_fault"].unique()):
        subset = merged[merged["injected_fault"] == fault]
        hit = (subset["root_cause"] == fault).sum()
        rows.append(
            {
                "injected_fault": fault,
                "count": len(subset),
                "correctly_identified": int(hit),
                "detection_rate": round(hit / len(subset), 4) if len(subset) else 0.0,
            }
        )
    return pd.DataFrame(rows)
