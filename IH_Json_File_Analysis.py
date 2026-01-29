"""Analyze IH event type JSON and report schema size details.

This script reads the `IH_EventTypes.json` file from the project root and
produces a simple, alphabetical report of event type names along with basic
schema size information.
"""

from __future__ import annotations

import html
import json
import logging
from pathlib import Path
from typing import Any, Dict, List, Tuple

JSON_FILE_NAME = "IH_EventTypes.json"
OUTPUT_EXCEL_FILE = "IH_EventTypes_Report.xlsx"
OUTPUT_HTML_FILE = "IH_EventTypes_Report.html"
LOG_FORMAT = "%(asctime)s - %(levelname)s - %(message)s"

logger = logging.getLogger(__name__)


class JsonFileError(Exception):
    """Raised when the JSON file cannot be read or parsed."""


class JsonSchemaError(Exception):
    """Raised when the JSON structure is not in the expected format."""


class ReportOutputError(Exception):
    """Raised when report output files cannot be generated."""


def configure_logging() -> None:
    """Configure root logging for consistent output."""
    # Using basicConfig here keeps the script self-contained and predictable.
    logging.basicConfig(level=logging.INFO, format=LOG_FORMAT)


def load_json_file(file_path: Path) -> Dict[str, Any]:
    """Load JSON data from the provided file path.

    Args:
        file_path: Path to the JSON file.

    Returns:
        Parsed JSON object as a dictionary.

    Raises:
        JsonFileError: If the file cannot be read or JSON parsing fails.
    """
    try:
        with file_path.open("r", encoding="utf-8") as json_file:
            return json.load(json_file)
    except FileNotFoundError as exc:
        logger.error("JSON file not found at %s", file_path)
        raise JsonFileError(f"File not found: {file_path}") from exc
    except json.JSONDecodeError as exc:
        logger.error("JSON parsing failed for %s", file_path)
        raise JsonFileError(f"Invalid JSON in {file_path}") from exc
    except OSError as exc:
        logger.error("Unable to open JSON file at %s", file_path)
        raise JsonFileError(f"Unable to read file: {file_path}") from exc


def extract_event_records(payload: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Extract event records from the expected JSON structure.

    Args:
        payload: Parsed JSON payload.

    Returns:
        List of event records.

    Raises:
        JsonSchemaError: If the JSON does not contain the expected structure.
    """
    data = payload.get("data")
    if data is None:
        raise JsonSchemaError("Missing top-level 'data' field in JSON payload.")

    if not isinstance(data, list):
        raise JsonSchemaError("Top-level 'data' field is not a list.")

    # Defensive filtering ensures we only process dictionary-like records.
    return [record for record in data if isinstance(record, dict)]


def count_schema_properties(schema: Any) -> int:
    """Count nested property keys within a schema definition.

    This walks nested schemas and counts the number of keys under any
    `properties` object. It avoids double-counting by tracking object IDs.

    Args:
        schema: Schema node to inspect.

    Returns:
        Total count of nested properties.
    """
    visited: set[int] = set()

    def _count(node: Any) -> int:
        if node is None:
            return 0

        if isinstance(node, dict):
            node_id = id(node)
            if node_id in visited:
                return 0
            visited.add(node_id)

            total = 0
            properties = node.get("properties")
            if isinstance(properties, dict):
                total += len(properties)
                # Traverse each property to count nested schemas as well.
                for value in properties.values():
                    total += _count(value)

            # Walk the rest of the dict to capture nested schemas outside
            # `properties` (e.g., anyOf, allOf, $defs, items).
            for key, value in node.items():
                if key == "properties":
                    continue
                total += _count(value)

            return total

        if isinstance(node, list):
            return sum(_count(item) for item in node)

        # Primitive values do not contribute to schema property count.
        return 0

    return _count(schema)


def build_schema_summary(
    records: List[Dict[str, Any]],
) -> Dict[str, Dict[str, List[int]]]:
    """Aggregate schema property counts by event name.

    Args:
        records: List of event records.

    Returns:
        Mapping of event name to property count list.
    """
    summary: Dict[str, Dict[str, List[int]]] = {}

    for record in records:
        name = record.get("name")
        if not isinstance(name, str) or not name.strip():
            # Skip malformed entries but record a warning for traceability.
            logger.warning("Skipping record with missing or invalid name: %s", record)
            continue

        schema = record.get("schema", {})
        property_count = count_schema_properties(schema)

        entry = summary.setdefault(name, {"counts": []})
        entry["counts"].append(property_count)

    return summary


def format_report(summary: Dict[str, Dict[str, List[int]]]) -> str:
    """Format the analysis report in a readable, alphabetical layout.

    Args:
        summary: Aggregated schema property counts by event name.

    Returns:
        Rendered report string.
    """
    lines: List[str] = []
    lines.append("Event Type Report")
    lines.append("=" * 72)
    lines.append(f"Source file: {JSON_FILE_NAME}")
    lines.append("")

    header = (
        f"{'Event Name':<40}"
        f"{'Schema_Props_Min':>17}"
        f"{'Schema_Props_Max':>17}"
        f"{'Entries':>8}"
    )
    lines.append(header)
    lines.append("-" * 72)

    for name in sorted(summary.keys(), key=str.lower):
        counts = summary[name].get("counts", [])
        min_count = min(counts) if counts else 0
        max_count = max(counts) if counts else 0
        entries = len(counts)
        lines.append(
            f"{name:<40}{min_count:>17}{max_count:>17}{entries:>8}"
        )

    lines.append("")
    lines.append("Event Names (A-Z)")
    lines.append("-" * 72)
    for name in sorted(summary.keys(), key=str.lower):
        lines.append(f"- {name}")

    return "\n".join(lines)


def build_summary_rows(
    summary: Dict[str, Dict[str, List[int]]],
) -> List[Tuple[str, int, int, int]]:
    """Build summary rows used for report exports.

    Args:
        summary: Aggregated schema property counts by event name.

    Returns:
        List of tuples: (event name, min props, max props, entries).
    """
    rows: List[Tuple[str, int, int, int]] = []

    for name in sorted(summary.keys(), key=str.lower):
        counts = summary[name].get("counts", [])
        min_count = min(counts) if counts else 0
        max_count = max(counts) if counts else 0
        entries = len(counts)
        rows.append((name, min_count, max_count, entries))

    return rows


def write_excel_report(
    rows: List[Tuple[str, int, int, int]],
    names: List[str],
    output_path: Path,
) -> None:
    """Write the analysis report to an Excel workbook.

    Args:
        rows: Summary rows for the main report.
        names: Sorted list of event names.
        output_path: Destination file path for the Excel report.

    Raises:
        ReportOutputError: If the Excel file cannot be written.
    """
    try:
        # Import locally to keep dependency optional until export is requested.
        from openpyxl import Workbook
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        logger.error("Missing dependency 'openpyxl' for Excel export.")
        raise ReportOutputError("Excel export requires openpyxl.") from exc

    try:
        workbook = Workbook()
        summary_sheet = workbook.active
        summary_sheet.title = "Summary"

        headers = ["Event Name", "Schema Props Min", "Schema Props Max", "Entries"]
        summary_sheet.append(headers)
        for row in rows:
            summary_sheet.append(row)

        # Improve readability with simple column sizing.
        for idx, header in enumerate(headers, start=1):
            column = get_column_letter(idx)
            summary_sheet.column_dimensions[column].width = max(len(header) + 2, 20)

        names_sheet = workbook.create_sheet(title="Event Names")
        names_sheet.append(["Event Name"])
        for name in names:
            names_sheet.append([name])

        names_sheet.column_dimensions["A"].width = 40

        workbook.save(output_path)
    except OSError as exc:
        logger.error("Failed to write Excel report to %s", output_path)
        raise ReportOutputError(f"Unable to write Excel report: {output_path}") from exc


def write_html_report(
    rows: List[Tuple[str, int, int, int]],
    names: List[str],
    output_path: Path,
) -> None:
    """Write the analysis report to an HTML file.

    Args:
        rows: Summary rows for the main report.
        names: Sorted list of event names.
        output_path: Destination file path for the HTML report.

    Raises:
        ReportOutputError: If the HTML file cannot be written.
    """
    try:
        table_rows = "\n".join(
            [
                "<tr>"
                f"<td>{html.escape(name)}</td>"
                f"<td>{min_count}</td>"
                f"<td>{max_count}</td>"
                f"<td>{entries}</td>"
                "</tr>"
                for name, min_count, max_count, entries in rows
            ]
        )

        list_items = "\n".join(
            [f"<li>{html.escape(name)}</li>" for name in names]
        )

        html_content = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>IH Event Type Report</title>
  <style>
    body {{ font-family: Arial, sans-serif; margin: 24px; }}
    table {{ border-collapse: collapse; width: 100%; margin-bottom: 24px; }}
    th, td {{ border: 1px solid #ddd; padding: 8px; text-align: left; }}
    th {{ background-color: #f2f2f2; }}
  </style>
</head>
<body>
  <h1>Event Type Report</h1>
  <p><strong>Source file:</strong> {html.escape(JSON_FILE_NAME)}</p>

  <h2>Summary</h2>
  <table>
    <thead>
      <tr>
        <th>Event Name</th>
        <th>Schema Props Min</th>
        <th>Schema Props Max</th>
        <th>Entries</th>
      </tr>
    </thead>
    <tbody>
      {table_rows}
    </tbody>
  </table>

  <h2>Event Names (A-Z)</h2>
  <ul>
    {list_items}
  </ul>
</body>
</html>
"""

        output_path.write_text(html_content, encoding="utf-8")
    except OSError as exc:
        logger.error("Failed to write HTML report to %s", output_path)
        raise ReportOutputError(f"Unable to write HTML report: {output_path}") from exc


def main() -> int:
    """Run the JSON analysis and print the formatted report.

    Returns:
        Exit code (0 for success, 1 for failure).
    """
    configure_logging()
    file_path = Path(__file__).resolve().parent / JSON_FILE_NAME

    try:
        payload = load_json_file(file_path)
        records = extract_event_records(payload)
        summary = build_schema_summary(records)
        summary_rows = build_summary_rows(summary)
        report = format_report(summary)
        print(report)
        names_sorted = [row[0] for row in summary_rows]

        excel_path = file_path.parent / OUTPUT_EXCEL_FILE
        html_path = file_path.parent / OUTPUT_HTML_FILE

        write_excel_report(summary_rows, names_sorted, excel_path)
        write_html_report(summary_rows, names_sorted, html_path)

        logger.info("Excel report written to %s", excel_path)
        logger.info("HTML report written to %s", html_path)
        return 0
    except (JsonFileError, JsonSchemaError, ReportOutputError) as exc:
        logger.error("Analysis failed: %s", exc)
        return 1
    except Exception as exc:  # pragma: no cover - defensive guard
        logger.exception("Unexpected error during analysis: %s", exc)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
