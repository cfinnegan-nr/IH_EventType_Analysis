# IH Event Type Analysis

This project analyzes `IH_EventTypes.json` and produces reports that summarize
event type names and schema property counts. It outputs the report to the
console and also generates Excel and HTML versions.

## Outputs

- Console report (standard output)
- Excel report: `IH_EventTypes_Report.xlsx`
- HTML report: `IH_EventTypes_Report.html`

## Prerequisites

- Python 3.11+ (via the `venv` environment)
- `openpyxl` installed in the `venv`

## Quick Start

1. Ensure the virtual environment is active:
   - Windows PowerShell: `.\venv\Scripts\Activate.ps1`
2. Install dependencies:
   - `python -m pip install openpyxl`
3. Run the analysis:
   - `python IH_Json_File_Analysis.py`

## Notes

- The script reads `IH_EventTypes.json` from the project root.
- Schema size is computed as the total count of nested `properties` keys in the
  JSON schema for each event type name.
