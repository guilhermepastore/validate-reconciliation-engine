"""
Synthetic data generator for a third-party logistics (3PL) billing environment.

Produces two datasets that, in a real operation, originate in different systems
and are owned by different teams:

  shipments.csv  - the operational record (what physically moved)
  invoices.csv   - the financial record (what was billed to the customer)

A contracted rate card sits between them. In a clean month the two records
reconcile exactly through the rate card. They rarely do, so this generator
injects discrepancies of known root-cause types at a configurable rate, which
lets the reconciliation engine be tested against ground truth.

All data is synthetic. See README.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd

RNG_SEED = 20261222

MODES = ["SEA", "AIR", "ROAD"]
MODE_WEIGHTS = [0.46, 0.18, 0.36]

CUSTOMERS = [
    ("C-1001", "Northwind Components"),
    ("C-1002", "Arroyo Foods"),
    ("C-1003", "Meridian Health"),
    ("C-1004", "Pelham Industrial"),
    ("C-1005", "Casa Verde Retail"),
    ("C-1006", "Tovar Electronics"),
    ("C-1007", "Blackriver Chemicals"),
    ("C-1008", "Lumiere Cosmetics"),
]

LANES = [
    ("BRSSZ", "USNYC"),
    ("BRSSZ", "NLRTM"),
    ("BRVIX", "USMIA"),
    ("BRGRU", "USORD"),
    ("BRGRU", "DEFRA"),
    ("BRPOA", "BRREC"),
    ("BRCPQ", "BRFOR"),
    ("BRSJP", "BRMAO"),
]

# Root-cause categories the engine is expected to separate.
DISCREPANCY_TYPES = [
    "RATE_MISAPPLIED",      # a valid rate, but not the one in this contract
    "MASTER_DATA_ERROR",    # chargeable weight or volume captured wrong
    "UNBILLED_EVENT",       # shipment moved, no invoice raised
    "DUPLICATE_BILLING",    # same shipment invoiced twice
    "SURCHARGE_OMITTED",    # contractual surcharge not applied
]


@dataclass(frozen=True)
class Config:
    n_shipments: int = 2400
    period_start: str = "2026-09-01"
    period_days: int = 30
    discrepancy_rate: float = 0.085
    out_dir: Path = Path("data")


def _modes_for_lane(origin: str, destination: str) -> list[str]:
    """
    Which modes can actually serve a lane.

    Both endpoints in Brazil: road or domestic air. Cross-border: sea or air.
    Without this the generator happily prices road freight from Sao Paulo to
    Chicago, which anyone who has worked a day in logistics spots immediately
    and which would make every number downstream unreadable.
    """
    domestic = origin.startswith("BR") and destination.startswith("BR")
    return ["ROAD", "AIR"] if domestic else ["SEA", "AIR"]


def build_rate_card(rng: np.random.Generator) -> pd.DataFrame:
    """One contracted rate per customer / mode / lane, plus a fuel surcharge."""
    rows = []
    for cust_id, cust_name in CUSTOMERS:
        for origin, dest in LANES:
            for mode in _modes_for_lane(origin, dest):
                if rng.random() > 0.62:
                    continue  # not every customer ships every lane in every mode
                base = {"SEA": 1.85, "AIR": 7.40, "ROAD": 2.95}[mode]
                rate = round(base * rng.uniform(0.82, 1.24), 4)
                rows.append(
                    {
                        "customer_id": cust_id,
                        "customer_name": cust_name,
                        "mode": mode,
                        "origin": origin,
                        "destination": dest,
                        "rate_per_kg": rate,
                        "fuel_surcharge_pct": round(rng.uniform(0.06, 0.19), 4),
                        "minimum_charge": round(base * rng.uniform(40, 120), 2),
                    }
                )
    return pd.DataFrame(rows)


def build_shipments(rng: np.random.Generator, rate_card: pd.DataFrame, cfg: Config) -> pd.DataFrame:
    """Operational records, drawn only from lanes that actually have a rate."""
    picks = rate_card.sample(n=cfg.n_shipments, replace=True, random_state=RNG_SEED)
    picks = picks.reset_index(drop=True)

    start = pd.Timestamp(cfg.period_start)
    offsets = rng.integers(0, cfg.period_days, size=cfg.n_shipments)

    weights = np.where(
        picks["mode"] == "AIR",
        rng.lognormal(mean=5.2, sigma=0.7, size=cfg.n_shipments),
        rng.lognormal(mean=7.1, sigma=0.9, size=cfg.n_shipments),
    )

    return pd.DataFrame(
        {
            "shipment_id": [f"SHP-{i:06d}" for i in range(1, cfg.n_shipments + 1)],
            "ship_date": [start + pd.Timedelta(days=int(d)) for d in offsets],
            "customer_id": picks["customer_id"],
            "customer_name": picks["customer_name"],
            "mode": picks["mode"],
            "origin": picks["origin"],
            "destination": picks["destination"],
            "chargeable_weight_kg": np.round(weights, 1),
        }
    )


def expected_charge(row: pd.Series) -> float:
    """What the contract says this shipment should cost."""
    linehaul = row["chargeable_weight_kg"] * row["rate_per_kg"]
    linehaul = max(linehaul, row["minimum_charge"])
    return round(linehaul * (1 + row["fuel_surcharge_pct"]), 2)


def build_invoices(
    rng: np.random.Generator, shipments: pd.DataFrame, rate_card: pd.DataFrame, cfg: Config
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Financial records, derived from the shipments but deliberately imperfect.

    Returns the invoice table and a ground-truth table naming the injected fault
    for each affected shipment, so detection can be scored.
    """
    joined = shipments.merge(
        rate_card,
        on=["customer_id", "customer_name", "mode", "origin", "destination"],
        how="left",
        validate="many_to_one",
    )
    joined["correct_amount"] = joined.apply(expected_charge, axis=1)

    n = len(joined)
    n_faulty = int(round(n * cfg.discrepancy_rate))
    faulty_idx = rng.choice(n, size=n_faulty, replace=False)
    fault_kind = rng.choice(DISCREPANCY_TYPES, size=n_faulty, p=[0.30, 0.26, 0.17, 0.11, 0.16])

    truth = dict(zip(faulty_idx.tolist(), fault_kind.tolist()))

    rows, extra_rows = [], []
    invoice_seq = 1

    for i, rec in joined.iterrows():
        kind = truth.get(i)
        amount = rec["correct_amount"]
        billed_weight = rec["chargeable_weight_kg"]

        if kind == "UNBILLED_EVENT":
            continue  # no invoice row is produced at all

        if kind == "RATE_MISAPPLIED":
            # another customer's rate for the same lane and mode got picked up
            alt = rate_card[
                (rate_card["mode"] == rec["mode"])
                & (rate_card["origin"] == rec["origin"])
                & (rate_card["customer_id"] != rec["customer_id"])
            ]
            if len(alt):
                wrong = alt.sample(1, random_state=int(i) % 10_000).iloc[0]
                linehaul = max(billed_weight * wrong["rate_per_kg"], wrong["minimum_charge"])
                amount = round(linehaul * (1 + wrong["fuel_surcharge_pct"]), 2)

        elif kind == "MASTER_DATA_ERROR":
            # weight captured wrong at origin: transposed digits or unit slip
            factor = rng.choice([0.1, 10.0, 0.45, 2.2])
            billed_weight = round(billed_weight * factor, 1)
            linehaul = max(billed_weight * rec["rate_per_kg"], rec["minimum_charge"])
            amount = round(linehaul * (1 + rec["fuel_surcharge_pct"]), 2)

        elif kind == "SURCHARGE_OMITTED":
            amount = round(max(billed_weight * rec["rate_per_kg"], rec["minimum_charge"]), 2)

        rows.append(
            {
                "invoice_id": f"INV-{invoice_seq:06d}",
                "shipment_id": rec["shipment_id"],
                "invoice_date": rec["ship_date"] + pd.Timedelta(days=int(rng.integers(1, 9))),
                "customer_id": rec["customer_id"],
                "billed_weight_kg": billed_weight,
                "billed_amount": amount,
            }
        )
        invoice_seq += 1

        if kind == "DUPLICATE_BILLING":
            extra_rows.append(
                {
                    "invoice_id": f"INV-{invoice_seq:06d}",
                    "shipment_id": rec["shipment_id"],
                    "invoice_date": rec["ship_date"] + pd.Timedelta(days=int(rng.integers(10, 25))),
                    "customer_id": rec["customer_id"],
                    "billed_weight_kg": billed_weight,
                    "billed_amount": amount,
                }
            )
            invoice_seq += 1

    invoices = pd.DataFrame(rows + extra_rows).sort_values("invoice_id").reset_index(drop=True)

    ground_truth = pd.DataFrame(
        {
            "shipment_id": [joined.loc[i, "shipment_id"] for i in truth],
            "injected_fault": list(truth.values()),
        }
    ).sort_values("shipment_id").reset_index(drop=True)

    return invoices, ground_truth


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--shipments", type=int, default=Config.n_shipments)
    parser.add_argument("--discrepancy-rate", type=float, default=Config.discrepancy_rate)
    parser.add_argument("--out-dir", type=Path, default=Config.out_dir)
    args = parser.parse_args()

    cfg = Config(
        n_shipments=args.shipments,
        discrepancy_rate=args.discrepancy_rate,
        out_dir=args.out_dir,
    )
    cfg.out_dir.mkdir(parents=True, exist_ok=True)

    rng = np.random.default_rng(RNG_SEED)

    rate_card = build_rate_card(rng)
    shipments = build_shipments(rng, rate_card, cfg)
    invoices, ground_truth = build_invoices(rng, shipments, rate_card, cfg)

    rate_card.to_csv(cfg.out_dir / "rate_card.csv", index=False)
    shipments.to_csv(cfg.out_dir / "shipments.csv", index=False)
    invoices.to_csv(cfg.out_dir / "invoices.csv", index=False)
    ground_truth.to_csv(cfg.out_dir / "ground_truth.csv", index=False)

    print(f"rate_card.csv     {len(rate_card):>6,} contracted rates")
    print(f"shipments.csv     {len(shipments):>6,} operational records")
    print(f"invoices.csv      {len(invoices):>6,} financial records")
    print(f"ground_truth.csv  {len(ground_truth):>6,} injected faults")


if __name__ == "__main__":
    main()
