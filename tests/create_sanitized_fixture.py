"""Regenerate the deliberately synthetic workbook used by local smoke tests."""
from pathlib import Path

import pandas as pd


FIXTURE = Path(__file__).parent / "fixtures" / "sanitized_movements.xlsx"


def main() -> None:
    rows = pd.DataFrame(
        {
            "Item date": ["2025-02-28"] * 4,
            "Item name": [
                "Paid Premium",
                "Acquisition cost deduction from regular premium",
                "NOVIS Loyalty Bonus",
                "NOVIS Special Bonus",
            ],
            "Item value": [100.0, 10.0, 7.0, 9.0],
        }
    )
    FIXTURE.parent.mkdir(exist_ok=True)
    rows.to_excel(FIXTURE, index=False)
    print(f"Wrote {FIXTURE} ({len(rows)} synthetic rows)")


if __name__ == "__main__":
    main()
