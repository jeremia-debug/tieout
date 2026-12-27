"""Create config/mapping.xlsx from the GSheet workings. Run once, then edit the Excel file.

Usage: py extract_mapping.py "ledger export folder"
"""

import sys
from pathlib import Path

from engine import mapping
from engine.parser import ParseError, load_all

MAPPING = Path(__file__).parent / "config" / "mapping.xlsx"

if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    try:
        _, pnl, workings = load_all(sys.argv[1])
        if workings is None:
            sys.exit("STOPPED: no workbook with 'Main P&L' and 'Master Sheet' tabs in that folder")
        mapping.extract(workings, pnl, MAPPING)
    except (ParseError, mapping.MappingError) as error:
        sys.exit(f"STOPPED: {error}")
    print(f"Mapping written to {MAPPING}")
