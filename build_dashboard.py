"""Rebuild the Maclay dashboard from the saved Excel workbook."""

import argparse
import html
import json
import math
import re
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import load_workbook


DATA = re.compile(r"^const D = (.+);$", re.MULTILINE)


def read_rows(book, sheet, columns):
    worksheet = book[sheet]
    # Spreadsheet editors can save a range smaller than the actual worksheet.
    worksheet.reset_dimensions()
    rows = worksheet.values
    headers = next(rows, ())
    missing = [label for label in columns.values() if label not in headers]
    if missing:
        raise ValueError(f"{sheet} is missing column headers: {', '.join(missing)}")
    indexes = {field: headers.index(label) for field, label in columns.items()}
    key_index = next(iter(indexes.values()))

    for row in rows:
        if key_index >= len(row) or row[key_index] in ("", None):
            continue
        yield {field: row[index] if index < len(row) else None for field, index in indexes.items()}


def table(book, sheet, **columns):
    return list(read_rows(book, sheet, columns))


def display_date(value):
    if isinstance(value, (date, datetime)):
        return f"{value:%B} {value.day}, {value.year}"
    if not value:
        raise ValueError("Set the Status as of date in Settings.")
    return str(value)


def percent(value):
    return math.floor(value * 100 + 0.5)


def load_data(book, template_data):
    settings = {
        row["setting"]: row["value"]
        for row in table(book, "Settings", setting="Setting", value="Value")
    }
    priorities = table(book, "Priorities", id="Priority ID", name="Priority",
                       why="Why It Matters", goal="Head of School Goal 2026-27", order="Order")
    objectives = table(book, "Objectives", id="Objective ID", pid="Priority ID",
                       short="Short Name", text="Objective (from the plan)", order="Order")
    initiatives = table(book, "Initiatives", id="Initiative ID", oid="Objective ID",
                        title="Initiative (from the Implementation Guide)", fc="Floor / Ceiling",
                        seq="Sequenced", means="What It Means", order="Order")
    threads = table(book, "Threads", id="Thread ID", name="Thread",
                    why="Why these belong together", order="Order")
    mustwins = table(book, "Must-Wins", id="Must-Win ID", num="Board #", short="Short Name",
                     title="Must-Win", oid="Objective", inits="Initiatives", owner="Owner",
                     due="Target", finish="Finish Line", stands="Where It Stands", status="Status",
                     role="Role", thread="Thread", june1="June 1 Marker")
    work = table(book, "Year 1 Work", item="Item", iid="Initiative ID", owner="Owner",
                 june1="June 1 Marker", status="Status")

    for records in (priorities, objectives, initiatives, threads, mustwins):
        ids = [str(row["id"]).strip() for row in records]
        if not ids or len(ids) != len(set(ids)):
            raise ValueError("A dashboard tab is empty or contains duplicate IDs.")
        for row, identifier in zip(records, ids):
            row["id"] = identifier

    reported = {row["id"]: row.get("reported") for row in template_data["objectives"]}
    for objective in objectives:
        objective["reported"] = reported.get(objective["id"])

    milestones = defaultdict(list)
    valid_status = {"Done": 1, "In Progress": 0.5, "Not Started": 0}
    for row in table(book, "Milestones", mid="Must-Win ID", text="Milestone",
                     status="Status", override="% Override"):
        status = str(row["status"] or "").strip() or "Not Started"
        override = row["override"]
        if status not in valid_status:
            raise ValueError(f"Unknown milestone status {status!r} for {row['mid']}.")
        if isinstance(override, str) and override.strip().endswith("%"):
            override = float(override.strip()[:-1]) / 100
        fraction = valid_status[status] if override in ("", None) else float(override)
        if not 0 <= fraction <= 1:
            raise ValueError(f"Milestone override must be 0–100% for {row['mid']}.")
        milestones[str(row["mid"]).strip()].append((row["text"], status, fraction))

    for row in mustwins:
        entries = milestones.pop(row["id"], [])
        row["inits"] = [part.strip() for part in str(row["inits"] or "").split(",") if part.strip()]
        row["oid"] = str(row["oid"] or "").strip()
        row["milestones"] = [
            {"text": text, "status": status, "pct": percent(fraction)}
            for text, status, fraction in entries
        ]
        row["total"] = len(entries)
        row["done"] = sum(status == "Done" for _, status, _ in entries)
        row["pct"] = percent(sum(fraction for _, _, fraction in entries) / len(entries)) if entries else 0
    if milestones:
        raise ValueError(f"Milestones refer to unknown Must-Wins: {', '.join(milestones)}")

    priority_ids = {row["id"] for row in priorities}
    objective_ids = {row["id"] for row in objectives}
    initiative_ids = {row["id"] for row in initiatives}
    thread_ids = {row["id"] for row in threads}
    for records, key, valid in (
        (objectives, "pid", priority_ids), (initiatives, "oid", objective_ids),
        (mustwins, "oid", objective_ids), (work, "iid", initiative_ids),
    ):
        for row in records:
            row[key] = str(row[key] or "").strip()
            if row[key] not in valid:
                raise ValueError(f"Unknown {key} {row[key]!r} for {row.get('id', row.get('item'))}.")
    for row in mustwins:
        if set(row["inits"]) - initiative_ids or (row["thread"] and row["thread"] not in thread_ids):
            raise ValueError(f"Unknown initiative or thread for {row['id']}.")

    return {
        "year": settings["School year"],
        "asof": display_date(settings["Status as of"]),
        "plan": settings["Plan name"],
        "planYear": template_data["planYear"],
        "tagline": settings["Plan tagline"],
        "priorities": priorities, "objectives": objectives, "initiatives": initiatives,
        "threads": threads, "mustwins": mustwins, "work": work,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path)
    parser.add_argument("--template", type=Path, default=Path(__file__).with_name("index.html"))
    parser.add_argument("--output", type=Path, default=Path("index.html"))
    args = parser.parse_args()
    template = args.template.read_text(encoding="utf-8-sig")
    match = DATA.search(template)
    if not match:
        raise ValueError("The HTML template has no dashboard data block.")
    book = load_workbook(args.workbook, read_only=True, data_only=True)
    try:
        data = load_data(book, json.loads(match.group(1)))
    finally:
        book.close()
    payload = json.dumps(data, default=str, allow_nan=False).replace("<", r"\u003c")
    page = DATA.sub(lambda _: f"const D = {payload};", template, count=1)
    year = html.escape(str(data["year"]))
    page = re.sub(r"<title>Maclay .*? Strategic Map</title>",
                  lambda _: f"<title>Maclay {year} Strategic Map</title>", page, count=1)
    page = re.sub(r"<h1>.*? <b>Strategic Map</b></h1>",
                  lambda _: f"<h1>{year} <b>Strategic Map</b></h1>", page, count=1)

    with NamedTemporaryFile(mode="w", encoding="utf-8", dir=args.output.parent,
                            delete=False) as temporary:
        temp_path = Path(temporary.name)
        try:
            temporary.write(page)
            temporary.close()
            temp_path.replace(args.output)
        finally:
            temp_path.unlink(missing_ok=True)
    print(f"{args.output}: {data['asof']}, {len(data['mustwins'])} Must-Wins, "
          f"{sum(row['total'] for row in data['mustwins'])} milestones, {len(data['work'])} work items")


if __name__ == "__main__":
    main()
