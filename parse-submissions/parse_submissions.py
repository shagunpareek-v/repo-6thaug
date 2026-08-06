#!/usr/bin/env python3
"""CLI to parse the "Practice Case Submissions" Google Forms xlsx export
into normalized JSON or per-sheet CSV.

Usage:
    python parse_submissions.py <path-to-xlsx>
    python parse_submissions.py <path-to-xlsx> --list-sheets
    python parse_submissions.py <path-to-xlsx> --sheet "Trainer Feedback"
    python parse_submissions.py <path-to-xlsx> --format csv --output out_dir/
"""
import argparse
import csv
import datetime
import json
import re
import sys
from pathlib import Path

import openpyxl

# Known long-form Google Forms headers mapped to short snake_case field names.
# Any header not listed here falls back to an automatic slug (see slugify()),
# so sheets with extra/renamed columns still parse instead of failing.
HEADER_ALIASES = {
    "Timestamp": "timestamp",
    "Name": "name",
    "Submission Type": "submission_type",
    "Team Name - Name of your Team, regardless if an individual submission": "team_name",
    "Intercom Case Link": "intercom_case_link",
    "Case Topic": "case_topic",
    "Tools Used - Specific tools, i.e. Stripe and Forge": "tools_used",
    "Resources Accessed - Links to specific KB resources used to solve the problem (i.e. KnowBe4 module, Refund Outline documentation link) ": "resources_accessed",
    "Thought Process - How did you approach the case? Did you get stuck on anything? Did you learn something brand new?": "thought_process",
    "Final Draft Response - What you intend to send the user. Do not send to user in Intercom until marked YES in green on the submission sheet (Column O).": "final_draft_response",
    "Attributes to Apply - What case attributes do you intend to apply to this case?": "attributes_to_apply",
    "Alternate Answers Considered (Breakout Groups) - Did the group disagree? What was an alternative solution to the case and why? Ultimately the delegate will decide what to present.": "alternate_answers_considered",
    "Open Questions and Documentation Gaps - Do you feel you did not have enough information to resolve? Did you need to escalate? ": "open_questions_and_gaps",
    "Is the whole room aligned, not just your mini team? Do not submit until confirmed alignment, as this is a living reference doc for the team. ": "room_aligned",
    "Reviewer Name": "reviewer_name",
    "Lead/Ant Aligned": "lead_ant_aligned",
    "Lead/Ant Notes": "lead_ant_notes",
    "QA Quality %": "qa_quality_pct",
    "QA Compliance": "qa_compliance",
    "QA Spelling": "qa_spelling",
    "QA Policy": "qa_policy",
    "QA Feedback": "qa_feedback",
    "QA Send": "qa_send",
    "Sheet Row": "sheet_row",
    "Trainee": "trainee",
    "Intercom Link": "intercom_link",
    "Quality %": "quality_pct",
    "Compliance": "compliance",
    "Trainer Feedback (detailed reviewer notes — no macro/Intercom IDs)": "trainer_feedback",
}


def slugify(header):
    header = re.sub(r"\s*-.*$", "", header)  # drop " - explanation" suffixes
    header = re.sub(r"[^\w]+", "_", header.strip().lower())
    return header.strip("_") or "column"


def normalize_headers(raw_headers):
    fields = []
    seen = {}
    for i, header in enumerate(raw_headers):
        header = "" if header is None else str(header)
        field = HEADER_ALIASES.get(header) or slugify(header) if header else f"column_{i + 1}"
        count = seen.get(field, 0)
        seen[field] = count + 1
        if count:
            field = f"{field}_{count + 1}"
        fields.append(field)
    return fields


def json_safe(value):
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time)):
        return value.isoformat()
    return value


def row_is_blank(row):
    return not any(cell is not None and str(cell).strip() != "" for cell in row)


def parse_sheet(ws):
    rows = ws.iter_rows(values_only=True)
    try:
        header_row = next(rows)
    except StopIteration:
        return []
    fields = normalize_headers(header_row)
    records = []
    for row in rows:
        if row_is_blank(row):
            continue
        record = {field: json_safe(value) for field, value in zip(fields, row)}
        records.append(record)
    return records


def load_sheets(path, sheet_names=None):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    available = wb.sheetnames
    if sheet_names:
        missing = [s for s in sheet_names if s not in available]
        if missing:
            raise SystemExit(
                f"Sheet(s) not found: {missing!r}. Available sheets: {available!r}"
            )
        targets = sheet_names
    else:
        targets = available
    return {name: parse_sheet(wb[name]) for name in targets}


def write_json(data, output):
    text = json.dumps(data, indent=2, ensure_ascii=False)
    if output:
        Path(output).write_text(text, encoding="utf-8")
    else:
        print(text)


def write_csv(data, output_dir):
    out_dir = Path(output_dir or ".")
    out_dir.mkdir(parents=True, exist_ok=True)
    for sheet_name, records in data.items():
        filename = slugify(sheet_name) + ".csv"
        path = out_dir / filename
        fieldnames = []
        for record in records:
            for key in record:
                if key not in fieldnames:
                    fieldnames.append(key)
        with path.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(records)
        print(f"Wrote {len(records)} rows to {path}", file=sys.stderr)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("xlsx_path", help="Path to the .xlsx file to parse")
    parser.add_argument(
        "--sheet",
        action="append",
        dest="sheets",
        help="Sheet name to parse (repeatable). Defaults to all sheets.",
    )
    parser.add_argument(
        "--format", choices=["json", "csv"], default="json", help="Output format"
    )
    parser.add_argument(
        "--output",
        help="Output file (json) or directory (csv). Defaults to stdout for json, "
        "current directory for csv.",
    )
    parser.add_argument(
        "--list-sheets",
        action="store_true",
        help="List sheet names and row counts, then exit.",
    )
    args = parser.parse_args()

    if args.list_sheets:
        wb = openpyxl.load_workbook(args.xlsx_path, data_only=True, read_only=True)
        for name in wb.sheetnames:
            records = parse_sheet(wb[name])
            print(f"{name}: {len(records)} data rows")
        return

    data = load_sheets(args.xlsx_path, args.sheets)

    if args.format == "json":
        write_json(data, args.output)
    else:
        write_csv(data, args.output)


if __name__ == "__main__":
    main()
