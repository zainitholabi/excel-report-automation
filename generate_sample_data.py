"""Generate the synthetic daily-sales sample data used by the demo.

The data is fictional: four invented UMKM outlets selling through four
payment channels over 90 days. A fixed seed makes the output reproducible,
so the numbers quoted in the README can be verified by anyone.
"""

from __future__ import annotations

import csv
import random
from datetime import date, timedelta
from pathlib import Path

SEED = 42
START_DATE = date(2026, 1, 1)
DAYS = 90

# outlet -> (base transactions per day, average ticket in IDR)
OUTLETS: dict[str, tuple[int, int]] = {
    "Kedai Kopi Arunika": (85, 32_000),
    "Warung Sederhana Rasa": (140, 24_000),
    "Toko Roti Melati": (65, 41_000),
    "Kedai Mie Pelita": (110, 28_000),
}

# channel -> share of an outlet's daily transactions
CHANNEL_SHARE: dict[str, float] = {
    "Cash": 0.34,
    "QRIS": 0.38,
    "E-Wallet": 0.17,
    "Debit Card": 0.11,
}


def _round_to_500(value: float) -> int:
    return int(round(value / 500.0)) * 500


def generate_rows() -> list[dict[str, object]]:
    rng = random.Random(SEED)
    rows: list[dict[str, object]] = []

    for offset in range(DAYS):
        day = START_DATE + timedelta(days=offset)
        weekend_uplift = 1.35 if day.weekday() >= 5 else 1.0

        for outlet, (base_tx, avg_ticket) in OUTLETS.items():
            for channel, share in CHANNEL_SHARE.items():
                # Some outlet/channel combinations simply have no sales that day.
                if rng.random() < 0.12:
                    continue

                transactions = max(
                    1,
                    round(base_tx * share * weekend_uplift * rng.uniform(0.7, 1.3)),
                )
                gross = _round_to_500(
                    transactions * avg_ticket * rng.uniform(0.85, 1.15)
                )
                discount_rate = rng.choice([0.0, 0.0, 0.02, 0.05, 0.08])
                discount = _round_to_500(gross * discount_rate)
                net = gross - discount

                rows.append(
                    {
                        "date": day.isoformat(),
                        "outlet": outlet,
                        "channel": channel,
                        "transactions": transactions,
                        "gross_amount": gross,
                        "discount": discount,
                        "net_amount": net,
                    }
                )

    return rows


def main() -> None:
    output_path = Path(__file__).resolve().parent / "data" / "sample_sales.csv"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    rows = generate_rows()

    with output_path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(
            handle,
            fieldnames=[
                "date",
                "outlet",
                "channel",
                "transactions",
                "gross_amount",
                "discount",
                "net_amount",
            ],
        )
        writer.writeheader()
        writer.writerows(rows)

    print(f"Wrote {len(rows)} rows to {output_path}")


if __name__ == "__main__":
    main()
