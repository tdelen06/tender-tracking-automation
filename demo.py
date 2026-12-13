"""Reconcile synthetic bulletin snapshots in one transaction."""
import csv
import sqlite3
from datetime import date
from pathlib import Path


def tracker(path=":memory:"):
    db = sqlite3.connect(path)
    db.execute("CREATE TABLE IF NOT EXISTS notices (ref TEXT PRIMARY KEY, title TEXT, due TEXT,"
               "revision INTEGER, document TEXT)")
    return db


def ingest(db, paths):
    counts = dict(new=0, updated=0, skipped=0)
    with db:
        for path in paths:
            with open(path, encoding="utf8", newline="") as stream:
                for row in csv.DictReader(stream):
                    ref = row["ref"].strip().upper()
                    revision = int(row["revision"])
                    if not ref or revision < 1:
                        raise ValueError("Invalid notice")
                    due = date.fromisoformat(row["due"]).isoformat()
                    old = db.execute("SELECT revision FROM notices WHERE ref=?", (ref,)).fetchone()
                    if old and old[0] >= revision:
                        counts["skipped"] += 1
                        continue
                    db.execute("INSERT OR REPLACE INTO notices VALUES (?,?,?,?,?)",
                               (ref, row["title"], due, revision, row["document"].strip()))
                    counts["updated" if old else "new"] += 1
    return counts


def report(db, today):
    for ref, title, due, rev, doc in db.execute("SELECT * FROM notices ORDER BY due,ref"):
        days = (date.fromisoformat(due) - today).days
        state = "closed" if days < 0 else "urgent" if days <= 3 else "open"
        yield ref, title, days, state, f"v{rev}", doc or "MISSING"


def export_excel(db, today, path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    book = Workbook()
    sheet = book.active
    sheet.title = "Deadlines"
    sheet.append(["Reference", "Package", "Days left", "Status", "Revision", "Specification"])
    for row in report(db, today):
        sheet.append(row)
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="123451")
        cell.font = Font(color="FFFFFF", bold=True)
        sheet.column_dimensions[cell.column_letter].width = 21
    for row in list(sheet.rows)[1:]:
        for cell in row:
            if cell.data_type == "f":
                cell.data_type = "s"
        if row[3].value == "urgent" or row[5].value == "MISSING":
            row[0].fill = PatternFill("solid", fgColor="FFDC90")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    book.save(path)

if __name__ == "__main__":
    db = tracker("notices.sqlite")
    counts = ingest(db, sorted(Path("feeds").glob("*.csv")))
    print("Import | " + "   ".join(f"{n} {k}" for k, n in counts.items()))
    export_excel(db, date(2030, 5, 1), "deadlines.xlsx")
    with open("report.csv", "w", newline="", encoding="utf8") as out:
        writer = csv.writer(out)
        writer.writerow(["ref", "title", "days", "state", "revision", "document"])
        for record in report(db, date(2030, 5, 1)):
            writer.writerow(record)
            ref, title, days, state, version, doc = record
            print(f"{ref} | {title}   /   {days}d   /   {state.upper()}   /   {version}   /   {doc}")
