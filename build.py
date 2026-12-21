"""Export the monitoring workbook as a compact, public heatmap data file."""
import io
import json
import posixpath
import re
import sys
from datetime import date, datetime, timezone
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
WEEK = re.compile(r"Traffic Monitoring (\d{4}-\d{2}-\d{2})")
CLUB = re.compile(r"(?:\d+\)\s*)?Club:\s*(.+)", re.I)
LIMIT = re.compile(r"(NLH|PLO[56]?|NL|PL)\s*(DB\s+)?(?:BB\s+)?(?:\d+(?:\.\d+)?\s*/\s*)?(\d+(?:\.\d+)?)(\+)?", re.I)


def cells(row, strings):
    result = {}
    for cell in row:
        col = 0
        for char in cell.get("r", ""):
            if not char.isalpha():
                break
            col = col * 26 + ord(char) - 64
        if not 1 <= col <= 87:
            continue
        mode = cell.get("t", "n")
        value = cell.findtext(MAIN + "v")
        if mode == "s" and value is not None:
            result[col] = strings[int(value)]
        elif mode == "inlineStr":
            result[col] = "".join(t.text or "" for t in cell.iter(MAIN + "t"))
        elif mode == "str" and value is not None:
            result[col] = value
        elif mode == "n" and value is not None and re.fullmatch(r"\d+(?:\.0+)?", value):
            result[col] = int(value.split(".")[0])
    return result


def monitoring_rows(sheet, strings):
    clubs = {}
    current = None
    slots = {}
    windows = {f"{hour:02d}-{(hour + 2) % 24:02d}": hour // 2 for hour in range(0, 24, 2)}
    for row in sheet.iter(MAIN + "row"):
        values = cells(row, strings)
        title = CLUB.fullmatch(str(values.get(1, "")).strip())
        if title:
            current = clubs.setdefault(title[1].strip(), {})
            slots = {}
            continue
        if current is None:
            continue
        if isinstance(values.get(4), str) and values[4] in windows:
            slots = {col: windows[value] for col, value in values.items() if col >= 4 and value in windows}
            if len(slots) != 84:
                raise ValueError("A club block has incomplete two-hour headings")
            continue
        stake = LIMIT.fullmatch(str(values.get(3, "")).strip())
        if not stake or not slots:
            continue
        prefix, db, blind, plus = stake.groups()
        game = {"NL": "NLH", "PL": "PLO combined"}.get(prefix.upper(), prefix.upper())
        legacy = bool(plus) or str(values.get(2, "")).strip().endswith("+")
        key = (game, float(blind), "db" if db else "legacy" if legacy else "all")
        stats = [0] * 24
        for col, hour in slots.items():
            count = values.get(col)
            if type(count) is int:
                stats[2 * hour] += count
                stats[2 * hour + 1] += 1
        if any(stats[1::2]):
            if key in current:
                raise ValueError(f"Duplicate monitored stake row: {key}")
            current[key] = stats
    return [[name, [[*stake, stats] for stake, stats in stakes.items()]] for name, stakes in clubs.items()]


def read_workbook(contents):
    weeks = {}
    with ZipFile(io.BytesIO(contents)) as book:
        files = set(book.namelist())
        strings = []
        if "xl/sharedStrings.xml" in files:
            strings = ["".join(t.text or "" for t in item.iter(MAIN + "t"))
                       for item in ET.fromstring(book.read("xl/sharedStrings.xml"))]
        relationships = {r.get("Id"): r.get("Target") for r in ET.fromstring(book.read("xl/_rels/workbook.xml.rels"))}
        for tab in ET.fromstring(book.read("xl/workbook.xml")).iter(MAIN + "sheet"):
            name = tab.get("name", "")
            match = WEEK.fullmatch(name)
            if tab.get("state", "visible") != "visible" or (not match and name != "Traffic Monitoring"):
                continue
            week = match[1] if match else "2026-12-07"
            if date.fromisoformat(week).weekday() != 0 or week in weeks:
                raise ValueError(f"Unexpected week tab: {name}")
            target = relationships[tab.get(REL + "id")]
            member = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
            weeks[week] = monitoring_rows(ET.fromstring(book.read(member)), strings)
    if not weeks or not any(stakes for clubs in weeks.values() for _, stakes in clubs):
        raise ValueError("No monitored counts found in the workbook export")
    return {"updated": datetime.now(timezone.utc).isoformat(timespec="seconds"),
            "weeks": [[week, weeks[week]] for week in sorted(weeks)]}


if __name__ == "__main__":
    destination = Path(sys.argv[1])
    data = read_workbook(Path(sys.argv[2]).read_bytes())
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
