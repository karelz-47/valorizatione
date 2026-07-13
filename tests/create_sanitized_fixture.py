"""Regenerate the deliberately synthetic workbook used by local smoke tests."""
from pathlib import Path

import pandas as pd


FIXTURE = Path(__file__).parent / "fixtures" / "sanitized_movements.xlsx"


def main() -> None:
    # This intentionally mirrors the exported *layout* (aliases plus unrelated
    # export fields) without reproducing any customer or transaction data.
    rows = pd.DataFrame(
        {
            "RowNum": [1, 2, 3, 4],
            "EntryDate": ["2025-02-28"] * 4,
            "ValueDate": ["2025-02-28"] * 4,
            "PeriodCode": ["SYNTHETIC"] * 4,
            "ContractIdNum": [999999] * 4,
            "EntryType": [
                "Paid Premium",
                "Acquisition cost deduction from regular premium",
                "NOVIS Loyalty Bonus",
                "NOVIS Special Bonus",
            ],
            "AccountType": ["Synthetic"] * 4,
            "DCCode": ["Synthetic"] * 4,
            "Amount": [100.0, 10.0, 7.0, 9.0],
            "Currency": ["EUR"] * 4,
            "Note": ["Synthetic test data"] * 4,
            "ReferenceName": ["Synthetic"] * 4,
            "ReferenceId": ["Synthetic"] * 4,
            "SourceName": ["Synthetic"] * 4,
            "SourceId": ["Synthetic"] * 4,
            "TargetName": ["Synthetic"] * 4,
            "TargetId": ["Synthetic"] * 4,
            "ByUser": ["Synthetic"] * 4,
            "ByReason": ["Synthetic"] * 4,
            "CanceledAt": [None] * 4,
            "Id": ["Synthetic-1", "Synthetic-2", "Synthetic-3", "Synthetic-4"],
        }
    )
    FIXTURE.parent.mkdir(exist_ok=True)
    rows.to_excel(FIXTURE, index=False)
    print(f"Wrote {FIXTURE} ({len(rows)} synthetic rows)")


if __name__ == "__main__":
    main()
