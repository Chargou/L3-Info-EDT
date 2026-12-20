#!/usr/bin/env python3
"""Parse the provisional L3 INFO semester PDF into planning.xlsx.

The source PDF is deliberately not tracked in git; its SHA-256 and metadata are
stored in planning-meta.json so any device can check whether the PDF changed.

Usage:
    python tools/update_planning.py path/to/maquette.pdf [--check] [--force]

Options:
    --check   only compare the PDF hash with planning-meta.json
    --force   regenerate even if the hash matches planning-meta.json
    --output  output workbook (default: planning.xlsx)
    --meta    manifest path (default: planning-meta.json)
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

import pymupdf
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
CONFIG_PATH = ROOT / "tools" / "choices.json"
PARSER_VERSION = 1

# ---------------------------------------------------------------------------
# PDF grid geometry (coordinates are in PDF points, origin top-left)
# ---------------------------------------------------------------------------

DAY_ORDER = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi"]

DAY_GEOMETRY = {
    "Lundi": {
        "x": (97.8, 237.9),
        "AM": {"x": (97.8, 160.7), "split": 129.2, "slots": [("08:15", "10:15"), ("10:30", "12:30")]},
        "PM": {"x": (163.2, 237.9), "split": 200.5, "slots": [("14:00", "15:30"), ("15:45", "17:45")]},
    },
    "Mardi": {
        "x": (242.9, 377.1),
        "AM": {"x": (242.9, 311.7), "split": 280.2, "slots": [("09:00", "10:30"), ("10:45", "12:45")]},
        "PM": {"x": (314.2, 377.1), "split": 345.7, "slots": [("14:00", "15:30"), ("15:45", "17:45")]},
    },
    "Mercredi": {
        "x": (382.1, 516.3),
        "AM": {"x": (382.1, 450.9), "split": 413.6, "slots": [("08:30", "10:30"), ("10:45", "12:45")]},
        "PM": {"x": (453.4, 516.3), "split": 484.9, "slots": [("14:00", "15:30"), ("15:45", "17:45")]},
    },
    "Jeudi": {
        "x": (521.4, 655.7),
        "AM": {"x": (521.4, 590.2), "split": 555.8, "slots": [("09:00", "10:30"), ("10:45", "12:45")]},
        # Header shows one 14:00-16:30 block, but when it is split into two
        # cells these are sequential (e.g. 1h30 cours + pause + 2h TD).
        "PM": {
            "x": (592.8, 655.7), "split": 623.7,
            "slots": [("14:00", "15:30"), ("15:45", "17:45")],
            "merged_slot": ("14:00", "16:30"),
        },
    },
    "Vendredi": {
        "x": (660.7, 789.1),
        "AM": {"x": (660.7, 723.7), "split": 692.2, "slots": [("09:00", "10:30"), ("10:45", "12:45")]},
        "PM": {"x": (726.1, 789.1), "split": 757.6, "slots": [("14:00", "15:30"), ("15:45", "17:45")]},
    },
}

SPECIAL_WEEKS = {
    "Vacances d'HIVER": ("Vacances", "Vacances d'HIVER"),
    "PARTIELS": ("PARTIELS", "PARTIELS"),
    "Vacances de PRINTEMPS": ("Vacances", "Vacances de PRINTEMPS"),
    "EXAMENS": ("EXAMENS", "EXAMENS"),
}

SPECIAL_DAYS = {
    "Réserve": "Réserve",
    "Soutiens semestre 5": "Soutien",
    "Soutiens semestre 6": "Soutien",
    "examens 2ème session": "Examens",
    "Lundi de Pâques": "Férié",
    "Jeudi de l'Ascension": "Férié",
    "Lundi Pentecôte": "Férié",
}


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def norm_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()


def hhmm_to_min(value: str) -> int:
    h, m = value.split(":")
    return int(h) * 60 + int(m)


def min_to_hhmm(minutes: int) -> str:
    return f"{minutes // 60:02d}:{minutes % 60:02d}"


def fmt_slot(slot: tuple[str, str]) -> str:
    return f"{slot[0]}-{slot[1]}"


def load_config() -> dict:
    return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def parse_pdf_date(raw: str | None) -> str | None:
    if not raw:
        return None
    m = re.match(r"^D:(\d{4})(\d{2})(\d{2})(\d{2})?(\d{2})?(\d{2})?(?:([+-])(\d{2})'?(\d{2})?)?", raw)
    if not m:
        return raw
    y, mo, d, hh, mm, ss, sign, oh, om = m.groups()
    hh = hh or "00"
    mm = mm or "00"
    ss = ss or "00"
    tz = "+00:00"
    if sign:
        tz = f"{sign}{oh}:{om or '00'}"
    return f"{y}-{mo}-{d}T{hh}:{mm}:{ss}{tz}"


def date_sort_key(date_str: str) -> tuple[int, int, int]:
    d, m, y = date_str.split("/")
    y = int(y)
    if y < 100:
        y += 2000
    return (y, int(m), int(d))


# ---------------------------------------------------------------------------
# PDF extraction
# ---------------------------------------------------------------------------

def extract_blocks(pdf_path: Path) -> list[dict]:
    doc = pymupdf.open(pdf_path)
    page = doc[0]
    drawings = page.get_drawings()
    fills: list[tuple[tuple[float, float, float, float], tuple[float, ...]]] = []
    hlines: list[tuple[float, float, float, float]] = []
    vlines: list[tuple[float, float, float, float]] = []

    for dr in drawings:
        rect = dr["rect"]
        fill = dr.get("fill")
        if fill is None:
            continue
        color = tuple(round(v, 3) for v in fill)
        rr = (rect.x0, rect.y0, rect.x1, rect.y1)
        if max(color) < 0.05:
            if rect.height < 2.5 and rect.width > 3:
                hlines.append(rr)
            elif rect.width < 2.5 and rect.height > 3:
                vlines.append(rr)
        elif min(color) <= 0.98 and max(color) > 0.05:
            fills.append((rr, color))

    # Week boundaries = horizontal lines spanning the whole timetable.
    ys = sorted((r[1] + r[3]) / 2 for r in hlines)
    clusters: list[list[float]] = []
    for y in ys:
        if clusters and y - clusters[-1][-1] < 1.2:
            clusters[-1].append(y)
        else:
            clusters.append([y])
    bounds: list[float] = []
    for cluster in clusters:
        ymid = sum(cluster) / len(cluster)
        segs = [r for r in hlines if abs((r[1] + r[3]) / 2 - ymid) < 1.5]
        if segs and min(r[0] for r in segs) < 80 and max(r[2] for r in segs) > 785 and ymid >= 85:
            bounds.append(round(ymid, 1))

    words = page.get_text("words")

    def cluster_coords(vals: list[float], tol: float = 0.8) -> list[float]:
        vals = sorted(vals)
        out: list[list[float]] = []
        for v in vals:
            if out and v - out[-1][-1] <= tol:
                out[-1].append(v)
            else:
                out.append([v])
        return [sum(g) / len(g) for g in out]

    def cell_text(bbox: tuple[float, float, float, float]) -> str:
        x0, y0, x1, y1 = bbox
        ws = [
            w for w in words
            if x0 - 0.6 <= (w[0] + w[2]) / 2 <= x1 + 0.6
            and y0 - 0.6 <= (w[1] + w[3]) / 2 <= y1 + 0.6
        ]
        if not ws:
            return ""
        ws.sort(key=lambda w: (w[1], w[0]))
        lines: list[list] = []
        for w in ws:
            cy = (w[1] + w[3]) / 2
            if lines and abs(cy - lines[-1][0]) < 1.6:
                lines[-1][1].append(w)
            else:
                lines.append([cy, [w]])
        out = []
        for _, line_words in lines:
            line_words.sort(key=lambda w: w[0])
            out.append(" ".join(w[4] for w in line_words))
        return " / ".join(out)

    def segment_week(y0: float, y1: float) -> list[tuple[tuple[float, float, float, float], str]]:
        fs = [(r, c) for r, c in fills if r[1] < y1 - 0.1 and r[3] > y0 + 0.1]
        xs_raw = [74.0, 97.8, 237.9, 242.9, 377.1, 382.1, 516.3, 521.4, 655.7, 660.7, 789.0, 790.0]
        for r, _ in fs:
            if 70 < r[0] < 792:
                xs_raw += [r[0], r[2]]
        for r in vlines:
            if r[1] < y1 - 0.5 and r[3] > y0 + 0.5 and 70 < r[0] < 792:
                xs_raw.append((r[0] + r[2]) / 2)
        xs = cluster_coords(xs_raw)

        yy_raw = [y0, y1]
        for r, _ in fs:
            yy_raw += [max(y0, r[1]), min(y1, r[3])]
        for r in hlines:
            if r[0] < 792 and r[2] > 74 and r[1] < y1 - 0.2 and r[3] > y0 + 0.2:
                yy_raw.append((r[1] + r[3]) / 2)
        yy = [y for y in cluster_coords(yy_raw) if y0 - 0.5 <= y <= y1 + 0.5]
        xs = [x for x in xs if 70 <= x <= 792]
        nx, ny = len(xs) - 1, len(yy) - 1
        col: list[list[tuple[float, ...] | None]] = [[None] * nx for _ in range(ny)]
        for j in range(ny):
            ya, yb = yy[j], yy[j + 1]
            if yb - ya < 0.4:
                continue
            for i in range(nx):
                xa, xb = xs[i], xs[i + 1]
                if xb - xa < 0.4:
                    continue
                cx, cy = (xa + xb) / 2, (ya + yb) / 2
                for r, c in fs:
                    if r[0] - 0.2 <= cx <= r[2] + 0.2 and r[1] - 0.2 <= cy <= r[3] + 0.2:
                        col[j][i] = c
                        break

        def vborder(x: float, ya: float, yb: float) -> bool:
            for r in vlines:
                xc = (r[0] + r[2]) / 2
                if abs(xc - x) < 2.0 and min(yb, r[3]) - max(ya, r[1]) > 0.4 * (yb - ya):
                    return True
            return False

        def hborder(y: float, xa: float, xb: float) -> bool:
            for r in hlines:
                yc = (r[1] + r[3]) / 2
                if abs(yc - y) < 1.6 and min(xb, r[2]) - max(xa, r[0]) > 0.4 * (xb - xa):
                    return True
            return False

        parent: dict[tuple[int, int], tuple[int, int]] = {}

        def find(a: tuple[int, int]) -> tuple[int, int]:
            while parent[a] != a:
                parent[a] = parent[parent[a]]
                a = parent[a]
            return a

        def union(a: tuple[int, int], b: tuple[int, int]) -> None:
            ra, rb = find(a), find(b)
            if ra != rb:
                parent[rb] = ra

        for j in range(ny):
            for i in range(nx):
                if col[j][i] is not None:
                    parent[(j, i)] = (j, i)
        for j in range(ny):
            for i in range(nx):
                if col[j][i] is None:
                    continue
                if i + 1 < nx and col[j][i + 1] == col[j][i] and not vborder(xs[i + 1], yy[j], yy[j + 1]):
                    union((j, i), (j, i + 1))
                if j + 1 < ny and col[j + 1][i] == col[j][i] and not hborder(yy[j + 1], xs[i], xs[i + 1]):
                    union((j, i), (j + 1, i))

        comps: dict[tuple[int, int], list[tuple[int, int]]] = {}
        for j in range(ny):
            for i in range(nx):
                if col[j][i] is not None:
                    comps.setdefault(find((j, i)), []).append((j, i))
        cells = []
        for atoms in comps.values():
            i0 = min(i for _, i in atoms)
            i1 = max(i for _, i in atoms) + 1
            j0 = min(j for j, _ in atoms)
            j1 = max(j for j, _ in atoms) + 1
            bbox = (round(xs[i0], 1), round(yy[j0], 1), round(xs[i1], 1), round(yy[j1], 1))
            text = cell_text(bbox)
            if 70 < bbox[0] < 790 and 70 < bbox[2] < 795 and text.strip():
                cells.append((bbox, text))
        cells.sort(key=lambda c: (c[0][0], c[0][1]))
        return cells

    dates = []
    for w in words:
        if 70 < w[0] < 98 and re.match(r"^\d\d/\d\d/\d\d$", w[4]):
            dates.append((w[4], (w[1] + w[3]) / 2))
    dates.sort(key=lambda x: x[1])

    blocks = []
    for idx in range(len(bounds) - 1):
        y0, y1 = bounds[idx], bounds[idx + 1]
        dt = [d for d, yc in dates if y0 < yc < y1]
        if not dt:
            continue
        blocks.append({
            "date": dt[0],
            "y0": y0,
            "y1": y1,
            "cells": segment_week(y0, y1),
        })
    return blocks


# ---------------------------------------------------------------------------
# Parsing cells into events
# ---------------------------------------------------------------------------

def map_day(x0: float, x1: float) -> str | None:
    cx = (x0 + x1) / 2
    for day, geom in DAY_GEOMETRY.items():
        dx0, dx1 = geom["x"]
        if dx0 - 2 <= cx <= dx1 + 2:
            return day
    return None


def map_time(bbox: tuple[float, float, float, float]) -> tuple[str, tuple[str, str]]:
    x0, _, x1, _ = bbox
    day = map_day(x0, x1)
    if day is None:
        raise ValueError(f"Cannot map x-range {x0}-{x1} to a day")
    geom = DAY_GEOMETRY[day]
    for half in ("AM", "PM"):
        hx0, hx1 = geom[half]["x"]
        if x0 >= hx0 - 1.6 and x1 <= hx1 + 1.6:
            slots = geom[half]["slots"]
            split = geom[half].get("split")
            if len(slots) == 1:
                return day, slots[0]
            if x0 <= hx0 + 2 and x1 >= hx1 - 2:
                if geom[half].get("merged_slot"):
                    return day, geom[half]["merged_slot"]
                return day, (slots[0][0], slots[1][1])
            if split is not None and x1 <= split + 2:
                return day, slots[0]
            return day, slots[-1]
    raise ValueError(f"Cannot map x-range {x0}-{x1} to a time slot on {day}")


def apply_explicit_times(text: str, slot: tuple[str, str]) -> tuple[str, str]:
    start, end = slot
    m = re.search(r"(\d{1,2})h(\d{2})\s*[-–]\s*(\d{1,2})h(\d{2})", text)
    if m:
        h1, m1, h2, m2 = (int(v) for v in m.groups())
        return f"{h1:02d}:{m1:02d}", f"{h2:02d}:{m2:02d}"
    m = re.search(r"(?<!\d)(\d{1,2})h(\d{2})(?!\d)", text)
    if m:
        h, mi = int(m.group(1)), int(m.group(2))
        return f"{h:02d}:{mi:02d}", end
    return start, end


def parse_group_room_pairs(text: str) -> list[tuple[str, str]]:
    # "G1 et G2/B108" means both groups use the same room.
    text = re.sub(
        r"\bG(\d+(?:bis)?)\s+et\s+G(\d+(?:bis)?)\s*/\s*([A-Za-z][A-Za-z0-9.]*)",
        lambda m: f"G{m.group(1)}/{m.group(3)} G{m.group(2)}/{m.group(3)}",
        text,
    )
    pairs = []
    for m in re.finditer(r"\bG(\d+(?:bis)?)\s*(?:/|\s)\s*([A-Za-z][A-Za-z0-9.]*)", text):
        pairs.append((f"G{m.group(1)}", m.group(2)))
    return pairs


def build_courses_lookup(config: dict) -> tuple[dict[str, str], dict[str, str]]:
    """Return (acronym -> full name, alias -> canonical id)."""
    names: dict[str, str] = {}
    aliases: dict[str, str] = {}
    for item in config.get("common_courses", []):
        names[item["id"]] = item["full_name"]
        for a in [item["id"], item.get("label"), *item.get("aliases", [])]:
            if a:
                aliases[norm_ws(a).lower()] = item["id"]
    for kind in ("projects", "options"):
        for item in config[kind]:
            names[item["id"]] = item["full_name"]
            for a in [item["id"], item.get("label"), *item.get("aliases", [])]:
                if a:
                    aliases[norm_ws(a).lower()] = item["id"]
    names["Anglais"] = "Anglais — Centre de Langues"
    aliases["anglais"] = "Anglais"
    return names, aliases


def make_event(
    *,
    date: str,
    day: str,
    slot: tuple[str, str] | None,
    etype: str,
    acronym: str | None,
    group: str,
    room: str | None,
    source: str,
    ref: str,
    category: str,
    choice: str,
    building: str = "",
) -> dict:
    creneau = fmt_slot(slot) if slot else None
    return {
        "Date du Lundi de début de semaine": date,
        "Jour": day,
        "Créneau": creneau,
        "Type": etype,
        "Acronyme": acronym,
        "Groupe": group,
        "Salle": room,
        "Texte source": source,
        "Réf. source": ref,
        "Categorie": category,
        "Choix": choice,
        "Batiment": building,
    }


def parse_blocks(blocks: list[dict], config: dict) -> tuple[list[dict], list[str]]:
    events: list[dict] = []
    warnings: list[str] = []
    english_groups = config["english_groups"]

    for block in blocks:
        date = block["date"]
        cells = block["cells"]
        if not cells:
            continue

        # Flatten cell texts for detection of special rows.
        flat_cells = [(bbox, text, norm_ws(text.replace(" / ", " "))) for bbox, text in cells]

        # Whole-week special (single cell across the week).
        if len(flat_cells) == 1:
            bbox, raw, flat = flat_cells[0]
            if flat in SPECIAL_WEEKS:
                etype, label = SPECIAL_WEEKS[flat]
                events.append(make_event(
                    date=date, day="SEMAINE", slot=None, etype=etype,
                    acronym=label, group="Tous", room=None, source=flat,
                    ref=f"pdf:{date}:week", category="Evenement", choice="",
                ))
                continue
            if flat in SPECIAL_DAYS:
                # Single special day across the week: e.g. not expected, keep as special week.
                events.append(make_event(
                    date=date, day="SEMAINE", slot=None, etype=SPECIAL_DAYS[flat],
                    acronym=flat, group="Tous", room=None, source=flat,
                    ref=f"pdf:{date}:week", category="Evenement", choice="",
                ))
                continue

        # Group special-day cells (whole week or mixed weeks).
        special_day_cells = [(bbox, raw, flat) for bbox, raw, flat in flat_cells if flat in SPECIAL_DAYS]
        regular_cells = [(bbox, text) for bbox, text, flat in flat_cells if flat not in SPECIAL_DAYS]

        if special_day_cells:
            by_day: dict[str, set[str]] = {}
            by_day_raw: dict[tuple[str, str], tuple[str, str, float, float]] = {}
            for bbox, raw, flat in special_day_cells:
                day = map_day(bbox[0], bbox[2])
                if day is None:
                    warnings.append(f"{date}: cannot map special day cell {flat} at x={bbox[0]}-{bbox[2]}")
                    continue
                etype = SPECIAL_DAYS[flat]
                by_day.setdefault(day, set()).add(flat)
                # Keep first raw cell for each day/label (half-day cells are duplicated).
                by_day_raw.setdefault((day, flat), (etype, flat, bbox[0], bbox[1]))

            # Homogeneous whole week (all five days have the same single label).
            if not regular_cells and set(by_day) == set(DAY_ORDER):
                labels = {next(iter(v)) for v in by_day.values() if len(v) == 1}
                if len(labels) == 1 and all(len(v) == 1 for v in by_day.values()):
                    label = next(iter(labels))
                    if label in SPECIAL_DAYS:
                        etype = SPECIAL_DAYS[label]
                        raw = by_day_raw[("Lundi", label)][1]
                        events.append(make_event(
                            date=date, day="SEMAINE", slot=None, etype=etype,
                            acronym=raw, group="Tous", room=None, source=raw,
                            ref=f"pdf:{date}:week", category="Evenement", choice="",
                        ))
                        continue

            for (day, label), (etype, raw, x0, y0) in sorted(
                by_day_raw.items(), key=lambda kv: (DAY_ORDER.index(kv[0][0]), kv[0][1])
            ):
                activity = raw
                events.append(make_event(
                    date=date, day=day, slot=None, etype=etype,
                    acronym=activity, group="Tous", room=None, source=raw,
                    ref=f"pdf:{date}:x{int(x0)}y{int(y0)}", category="Evenement", choice="",
                ))

        for bbox, raw in regular_cells:
            try:
                _parse_regular_cell(bbox, raw, date, config, english_groups, events)
            except Exception as exc:  # noqa: BLE001 - report context for unmapped cells
                flat = norm_ws(raw.replace(" / ", " "))
                warnings.append(f"{date}: failed to parse cell {flat!r}: {exc}")

    return events, warnings


def _parse_regular_cell(
    bbox: tuple[float, float, float, float],
    raw: str,
    date: str,
    config: dict,
    english_groups: list[dict],
    events: list[dict],
) -> None:
    x0, y0, x1, y1 = bbox
    ref = f"pdf:{date}:x{int(x0)}y{int(y0)}"
    lines = [norm_ws(line) for line in raw.split(" / ") if norm_ws(line)]
    flat = norm_ws(" ".join(lines))

    def add(day: str, slot: tuple[str, str], etype: str, acronym: str, group: str,
            room: str | None, category: str, choice: str, building: str = "",
            override_slot: tuple[str, str] | None = None) -> None:
        use_slot = override_slot or slot
        events.append(make_event(
            date=date, day=day, slot=use_slot, etype=etype, acronym=acronym,
            group=group, room=room, source=flat, ref=ref, category=category,
            choice=choice, building=building,
        ))

    # ---- English: expanded into the 6 letter groups -----------------------
    if flat.lower().startswith("anglais"):
        day, slot = map_time(bbox)
        for grp in english_groups:
            if not grp.get("active", True):
                continue
            add(
                day, slot, "Anglais", "Anglais", "Tous", grp["room"],
                "Anglais", grp["id"], building="Bâtiment Eiffel",
                override_slot=(grp["start"], grp["end"]),
            )
        return

    # ---- Projects (Monday afternoon) --------------------------------------
    if flat.startswith("Projets"):
        day, slot = map_time(bbox)
        override = ("14:00", "17:45")
        project_map = {"CMS": "CMS", "PCII": "PCII", "GLA": "GLA", "PFA": "PFA", "SD": "IBI", "IBI": "IBI"}
        for line in lines:
            if line == "Projets :" or line == "Projets:":
                continue
            if line.lower().startswith("prog web"):
                rest = line[len("Prog Web"):].strip()
                pairs = parse_group_room_pairs(rest)
                if not pairs:
                    raise ValueError(f"Prog Web groups not parsed: {line!r}")
                for group, room in pairs:
                    add(day, slot, "Projet", "WEB", group, room, "Projet", "WEB", override_slot=override)
                continue
            for part in re.split(r"\s*-\s*", line):
                m = re.match(r"^([A-Za-z]+)\s*/\s*([A-Za-z0-9.]+)$", part.strip())
                if not m:
                    raise ValueError(f"project entry not parsed: {part!r}")
                code, room = m.group(1), m.group(2)
                choice = project_map.get(code)
                if not choice:
                    raise ValueError(f"unknown project code: {code!r}")
                add(day, slot, "Projet", choice, "Tous", room, "Projet", choice, override_slot=override)
        return

    # ---- Common: LPC ------------------------------------------------------
    if flat.startswith("TD LPC"):
        day, slot = map_time(bbox)
        pairs = parse_group_room_pairs(flat[len("TD LPC"):])
        if not pairs:
            raise ValueError("TD LPC groups not parsed")
        for group, room in pairs:
            add(day, slot, "TD", "LPC", group, room, "Tronc commun", "")
        return
    if "Langage de programmation" in flat and "Compilation" in flat:
        day, slot = map_time(bbox)
        add(day, slot, "Cours", "LPC", "Tous", "G Amphi", "Tronc commun", "")
        return

    # ---- Common: BD2 ------------------------------------------------------
    if flat.startswith("TP BD2"):
        day, slot = map_time(bbox)
        pairs = parse_group_room_pairs(flat[len("TP BD2"):])
        if not pairs:
            raise ValueError("TP BD2 groups not parsed")
        for group, room in pairs:
            add(day, slot, "TP", "BD2", group, room, "Tronc commun", "")
        return
    if "BD 2 Cours" in flat or "BD2 Cours" in flat:
        day, slot = map_time(bbox)
        add(day, slot, "Cours", "BD2", "Tous", "G Amphi", "Tronc commun", "")
        return

    # ---- Option: IT -------------------------------------------------------
    if re.search(r"\bIT\b", flat) and flat.startswith("13h30"):
        day, slot = map_time(bbox)
        start, end = apply_explicit_times(flat, slot)
        add(day, slot, "Cours", "IT", "Tous", "B107", "Option", "IT", override_slot=(start, end))
        return

    # ---- Option: AIDB (Bio Info) -----------------------------------------
    if "Bio Info" in flat:
        day, slot = map_time(bbox)
        start, end = apply_explicit_times(flat, slot)
        tail = flat.split("Bio Info", 1)[1].strip()
        pairs = parse_group_room_pairs(tail)
        if not pairs:
            raise ValueError(f"Bio Info groups not parsed: {tail!r}")
        for group, room in pairs:
            add(day, slot, "Cours", "AIDB", group, room, "Option", "AIDB", override_slot=(start, end))
        return

    # ---- Option: Fairness -------------------------------------------------
    m = re.match(r"^Fairness\s+(G\d+(?:bis)?)\s*/\s*(\S+)$", flat)
    if m:
        day, slot = map_time(bbox)
        add(day, slot, "Cours", "FAI", m.group(1), m.group(2), "Option", "FAI")
        return

    # ---- Option: JV3D -----------------------------------------------------
    if "Programmation Jeux Vidéo 3D" in flat and "Cours" in flat and not flat.startswith("TP"):
        day, slot = map_time(bbox)
        add(day, slot, "Cours", "JV3D", "Tous", "C205", "Option", "JV3D")
        return
    if re.match(r"^TP\s+Program(?:mation)?\.?\s*Jeux Vidéo 3D", flat) or (
        flat.startswith("TP Programmation Jeux Vidéo 3D")
    ):
        day, slot = map_time(bbox)
        room = "D104"
        add(day, slot, "TP", "JV3D", "Tous", room, "Option", "JV3D")
        return

    # ---- Option: ISI ------------------------------------------------------
    if "Int. À la sécurité" in flat or flat.startswith("Int. À la"):
        day, slot = map_time(bbox)
        if "Cours" in flat:
            add(day, slot, "Cours", "ISI", "Tous", "G Amphi", "Option", "ISI")
        else:
            pairs = parse_group_room_pairs(flat)
            if not pairs:
                raise ValueError("ISI TP groups not parsed")
            for group, room in pairs:
                add(day, slot, "TP", "ISI", group, room, "Option", "ISI")
        return

    # ---- Option: IOC ------------------------------------------------------
    if "Optimisation Combinatoire" in flat or "TP IOC" in flat:
        day, slot = map_time(bbox)
        start, end = apply_explicit_times(flat, slot)
        etype = "TP" if "TP" in flat else "Cours"
        m = re.search(r"B107|D104", flat)
        room = m.group(0) if m else ("D104" if etype == "TP" else "B107")
        add(day, slot, etype, "IOC", "Tous", room, "Option", "IOC", override_slot=(start, end))
        return

    # ---- Option: ICH ------------------------------------------------------
    if flat.startswith("TP ICH"):
        day, slot = map_time(bbox)
        pairs = parse_group_room_pairs(flat)
        if not pairs:
            raise ValueError("TP ICH groups not parsed")
        for group, room in pairs:
            add(day, slot, "TP", "ICH", group, room, "Option", "ICH")
        return
    if "Interaction Centrée sur l'Humain" in flat or flat.startswith("ICH Cours"):
        day, slot = map_time(bbox)
        if flat.startswith("ICH Cours"):
            room = flat[len("ICH Cours"):].strip()
        else:
            room = flat.split("Cours", 1)[1].strip() if "Cours" in flat else ""
        room = "G Amphi" if room in ("G.Amphi", "G. Amphi") else room
        add(day, slot, "Cours", "ICH", "Tous", room, "Option", "ICH")
        return

    # ---- Option: IA -------------------------------------------------------
    if flat.startswith("TD IA"):
        day, slot = map_time(bbox)
        pairs = parse_group_room_pairs(flat)
        if not pairs:
            raise ValueError("TD IA groups not parsed")
        for group, room in pairs:
            add(day, slot, "TD", "IA", group, room, "Option", "IA")
        return
    if flat.startswith("TP IA"):
        day, slot = map_time(bbox)
        pairs = parse_group_room_pairs(flat)
        if not pairs:
            raise ValueError("TP IA groups not parsed")
        for group, room in pairs:
            add(day, slot, "TP", "IA", group, room, "Option", "IA")
        return
    if "IA Symbolique" in flat or flat.startswith("IA Cours"):
        day, slot = map_time(bbox)
        m = re.search(r"(P\.?\s?Amphi|G\.?\s?Amphi)", flat)
        room = m.group(1) if m else ""
        room = re.sub(r"\.\s*", " ", room).strip() if room else room
        if room.startswith("P Amphi"):
            room = "P.Amphi"
        elif room.startswith("G Amphi"):
            room = "G Amphi"
        add(day, slot, "Cours", "IA", "Tous", room, "Option", "IA")
        return

    # ---- Occasional exam ------------------------------------------------
    if "Examen de Systèmes" in flat:
        day, slot = map_time(bbox)
        start, end = apply_explicit_times(flat, slot)
        add(day, slot, "Examen", "Systèmes", "Tous", "3", "Evenement", "",
            building="Bât. 337", override_slot=(start, end))
        return

    raise ValueError(f"unrecognised cell text: {flat!r}")


# ---------------------------------------------------------------------------
# Workbook generation
# ---------------------------------------------------------------------------

HEADERS_EVENTS = [
    "Date du Lundi de début de semaine",
    "Jour",
    "Créneau",
    "Type",
    "Acronyme",
    "Groupe",
    "Salle",
    "Texte source",
    "Réf. source",
    "Categorie",
    "Choix",
    "Batiment",
]
HEADERS_COURSES = [
    "Small name",
    "Full name",
    "Aliases",
    "Ecampus link",
    "Website link",
    "Drive link",
]
HEADERS_CHOICES = ["ID", "Type", "Label", "Full name", "Actif", "Aliases"]


def build_courses_rows(config: dict) -> list[list]:
    rows = []

    def add(name: str, full: str, aliases: list[str]) -> None:
        rows.append([name, full, "; ".join(dict.fromkeys(a for a in aliases if a)) or None, None, None, None])

    for item in config["common_courses"]:
        add(item["id"], item["full_name"], [item["id"], item.get("label"), *item.get("aliases", [])])
    rows.append(["Anglais", "Anglais — Centre de Langues", "Anglais", None, None, None])
    for item in config["projects"]:
        add(item["id"], item["full_name"], [item["id"], item.get("label"), *item.get("aliases", [])])
    for item in config["options"]:
        add(item["id"], item["full_name"], [item["id"], item.get("label"), *item.get("aliases", [])])
    return rows


def build_choices_rows(config: dict) -> list[list]:
    rows = []
    for kind, key in (("Projet", "projects"), ("Option", "options"), ("Anglais", "english_groups")):
        for item in config[key]:
            aliases = [item.get("label"), *item.get("aliases", [])] if key != "english_groups" else []
            full = item.get("full_name", item.get("label", ""))
            rows.append([
                item["id"], kind, item.get("label", item["id"]), full,
                "oui" if item.get("active", True) else "non",
                "; ".join(dict.fromkeys(a for a in aliases if a)) or None,
            ])
    # Placeholder tronc commun groups (e.g. G4/G4bis for ISI1) are hidden from
    # the group selector and shown only for their associated option.
    for group, option_id in (config.get("placeholder_groups") or {}).items():
        rows.append([group, "Groupe factice", group, option_id, "oui", None])
    return rows


def group_suffix(group: str) -> str:
    m = re.match(r"^G(\d+(?:bis)?)$", str(group or ""), re.I)
    if m:
        return m.group(1)
    return re.sub(r"[^A-Za-z0-9]+", "", str(group))


def split_suffix_key(suffix: str) -> tuple[int, str]:
    m = re.match(r"(\d+)", suffix)
    return (int(m.group(1)) if m else 999, suffix)


def resolve_option_splits(events: list[dict], config: dict) -> tuple[list[dict], dict, dict]:
    """Turn grouped option/project entries into separate choices.

    Tronc commun group labels (G1, G2, ...) only apply to common courses.
    On option/project events, a group label instead means that the option or
    project is split into several parallel groups (e.g. ISI1 / ISI2).
    """
    split_suffixes: dict[tuple[str, str], set[str]] = {}
    for e in events:
        kind = (e.get("Categorie") or "").lower()
        if kind not in ("projet", "option"):
            continue
        group = e.get("Groupe") or "Tous"
        if group == "Tous":
            continue
        base = e.get("Choix") or e.get("Acronyme")
        if not base:
            continue
        split_suffixes.setdefault((kind, base), set()).add(group_suffix(group))

    split_map = {
        key: sorted(suffixes, key=split_suffix_key)
        for key, suffixes in split_suffixes.items()
    }

    new_events: list[dict] = []
    for e in events:
        kind = (e.get("Categorie") or "").lower()
        if kind not in ("projet", "option"):
            new_events.append(e)
            continue
        base = e.get("Choix") or e.get("Acronyme")
        suffixes = split_map.get((kind, base))
        if not suffixes:
            ne = dict(e)
            ne["Groupe"] = "Tous"
            new_events.append(ne)
            continue
        if (e.get("Groupe") or "Tous") == "Tous":
            # Shared part of a split option/project (e.g. the common lecture):
            # duplicate it for every split choice.
            for suffix in suffixes:
                sid = f"{base}{suffix}"
                ne = dict(e)
                ne["Choix"] = sid
                ne["Acronyme"] = sid
                ne["Groupe"] = "Tous"
                new_events.append(ne)
        else:
            sid = f"{base}{group_suffix(e['Groupe'])}"
            ne = dict(e)
            ne["Choix"] = sid
            ne["Acronyme"] = sid
            ne["Groupe"] = "Tous"
            new_events.append(ne)

    new_config = copy.deepcopy(config)
    for kind_key, cfg_key in (("projet", "projects"), ("option", "options")):
        entries = []
        for item in config[cfg_key]:
            base = item["id"]
            suffixes = split_map.get((kind_key, base))
            if not suffixes:
                entries.append(copy.deepcopy(item))
                continue
            for suffix in suffixes:
                sid = f"{base}{suffix}"
                ni = copy.deepcopy(item)
                ni["id"] = sid
                ni["label"] = f"{item.get('label', base)}{suffix}"
                ni["full_name"] = f"{item['full_name']} — groupe {suffix}"
                ni["aliases"] = [sid, base, f"{base} {suffix}", *item.get("aliases", [])]
                entries.append(ni)
        new_config[cfg_key] = entries

    split_info = {
        f"{kind}:{base}": [f"{base}{suffix}" for suffix in suffixes]
        for (kind, base), suffixes in split_map.items()
    }
    return new_events, new_config, split_info


def detect_inconsistencies(events: list[dict]) -> list[dict]:
    """Find recurring timetable clashes (common courses vs options, common vs common)."""
    regular = [
        e for e in events
        if e.get("Créneau") and e.get("Jour") in DAY_ORDER
    ]
    if not regular:
        return []
    groups = sorted(
        {e["Groupe"] for e in regular if e.get("Groupe") and e["Groupe"] != "Tous"},
        key=lambda g: (int(re.sub(r"\D", "", g) or 0), g),
    )
    if not groups:
        return []

    def applicable(e: dict, group: str) -> bool:
        return e.get("Groupe") in ("Tous", group)

    def interval(e: dict) -> tuple[int, int]:
        start, end = e["Créneau"].split("-", 1)
        return hhmm_to_min(start), hhmm_to_min(end)

    def brief(e: dict) -> dict:
        return {
            "time": e.get("Créneau"),
            "type": e.get("Type"),
            "acronym": e.get("Acronyme"),
            "group": e.get("Groupe"),
            "room": e.get("Salle"),
        }

    patterns: dict[tuple, dict] = {}
    for e1 in regular:
        cat1 = (e1.get("Categorie") or "").lower()
        if cat1 not in ("tronc commun", "option"):
            continue
        s1, f1 = interval(e1)
        for e2 in regular:
            if e1 is e2:
                continue
            cat2 = (e2.get("Categorie") or "").lower()
            if e1["Date du Lundi de début de semaine"] != e2["Date du Lundi de début de semaine"]:
                continue
            if e1["Jour"] != e2["Jour"]:
                continue
            s2, f2 = interval(e2)
            if not (s1 < f2 and s2 < f1):
                continue
            kind = None
            if cat1 == "tronc commun" and cat2 == "option":
                kind = "tronc_commun_option"
            elif cat1 == "tronc commun" and cat2 == "tronc commun":
                # Avoid reporting the same pair twice; unchanged events are deduped below.
                if (e1.get("Acronyme"), e1.get("Type"), e1.get("Groupe"), e1.get("Salle"), e1.get("Créneau")) > (
                    e2.get("Acronyme"), e2.get("Type"), e2.get("Groupe"), e2.get("Salle"), e2.get("Créneau")
                ):
                    continue
                kind = "tronc_commun_tronc_commun"
            if kind is None:
                continue
            for group in groups:
                if not (applicable(e1, group) and applicable(e2, group)):
                    continue
                key = (
                    kind, group, e1["Jour"],
                    e1.get("Créneau"), e1.get("Type"), e1.get("Acronyme"), e1.get("Groupe"), e1.get("Salle"),
                    e2.get("Choix") if kind == "tronc_commun_option" else "",
                    e2.get("Créneau"), e2.get("Type"), e2.get("Acronyme"), e2.get("Groupe"), e2.get("Salle"),
                )
                entry = patterns.setdefault(key, {
                    "kind": kind,
                    "group": group,
                    "day": e1["Jour"],
                    "common": brief(e1),
                    "option": ({
                        "choice": e2.get("Choix"),
                        **brief(e2),
                    } if kind == "tronc_commun_option" else None),

                    "other": brief(e2) if kind == "tronc_commun_tronc_commun" else None,
                    "weeks": set(),
                })
                entry["weeks"].add(e1["Date du Lundi de début de semaine"])
    result = []
    for entry in patterns.values():
        entry["weeks"] = sorted(entry["weeks"], key=date_sort_key)
        result.append(entry)
    result.sort(key=lambda c: (c["kind"], c["group"], DAY_ORDER.index(c["day"]), c["common"].get("time") or "", str(c.get("option") or c.get("other"))))
    return result


def separate_known_conflicts(inconsistencies: list[dict], config: dict) -> tuple[list[dict], list[dict]]:
    rules = config.get("known_conflict_resolutions") or []
    unresolved = []
    resolved = []
    for inc in inconsistencies:
        match = None
        if inc.get("kind") == "tronc_commun_option":
            common = inc["common"]
            option = inc["option"]
            for rule in rules:
                if (
                    rule.get("common_acronym") == common.get("acronym")
                    and rule.get("common_type") == common.get("type")
                    and rule.get("option_choice") == option.get("choice")
                ):
                    match = rule
                    break
        if match:
            entry = copy.deepcopy(inc)
            entry["resolution"] = match.get("note", "")
            resolved.append(entry)
        else:
            unresolved.append(inc)
    return unresolved, resolved


def format_inconsistency(c: dict) -> str:
    common = c["common"]
    common_txt = f"{common['type']} {common['acronym']} ({common['group']}, {common['time']}, salle {common['room']})"
    if c["kind"] == "tronc_commun_option":
        opt = c["option"]
        other_txt = f"option {opt['choice']} — {opt['type']} ({opt['time']}, salle {opt['room']})"
    else:
        other = c["other"]
        other_txt = f"{other['type']} {other['acronym']} ({other['group']}, {other['time']}, salle {other['room']})"
    return f"{c['group']} — {c['day']} : {common_txt} ⨯ {other_txt} [{len(c['weeks'])} semaine(s) : {', '.join(c['weeks'])}]"


def sort_events(events: list[dict]) -> list[dict]:
    day_idx = {d: i for i, d in enumerate(DAY_ORDER)}
    day_idx["SEMAINE"] = -1

    def key(e: dict):
        creneau = e.get("Créneau")
        if creneau and "-" in creneau:
            start = creneau.split("-")[0]
            h, m = map(int, start.split(":"))
            start_min = h * 60 + m
        else:
            start_min = -1
        return (
            date_sort_key(e["Date du Lundi de début de semaine"]),
            day_idx.get(e["Jour"], 99),
            start_min,
            e.get("Jour") or "",
            e.get("Type") or "",
            e.get("Acronyme") or "",
            e.get("Groupe") or "",
        )

    return sorted(events, key=key)


def write_workbook(events: list[dict], config: dict, output: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Evenements"

    ws.append(HEADERS_EVENTS)
    for event in events:
        ws.append([event.get(h) for h in HEADERS_EVENTS])
    _style_sheet(ws, HEADERS_EVENTS, [31, 11, 14, 12, 14, 10, 16, 44, 22, 15, 10, 16])

    ws2 = wb.create_sheet("Courses")
    for row in build_courses_rows(config):
        ws2.append(row)
    # add header at top
    ws2.insert_rows(1)
    for i, h in enumerate(HEADERS_COURSES, start=1):
        ws2.cell(row=1, column=i, value=h)
    _style_sheet(ws2, HEADERS_COURSES, [14, 46, 34, 24, 34, 24])

    ws3 = wb.create_sheet("Choices")
    ws3.append(HEADERS_CHOICES)
    for row in build_choices_rows(config):
        ws3.append(row)
    _style_sheet(ws3, HEADERS_CHOICES, [10, 12, 12, 50, 8, 36])

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


def _style_sheet(ws, headers: list[str], widths: list[int]) -> None:
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="2563EB")
    for idx, _ in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center", horizontal="center")
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> int:
    parser = argparse.ArgumentParser(description="Parse PDF maquette into planning.xlsx")
    parser.add_argument("pdf", type=Path, help="source PDF path")
    parser.add_argument("--check", action="store_true", help="only verify PDF hash against manifest")
    parser.add_argument("--force", action="store_true", help="regenerate even if PDF hash is unchanged")
    parser.add_argument("--output", type=Path, default=ROOT / "planning.xlsx")
    parser.add_argument("--meta", type=Path, default=ROOT / "planning-meta.json")
    args = parser.parse_args()

    pdf = args.pdf
    if not pdf.exists():
        print(f"PDF introuvable : {pdf}", file=sys.stderr)
        return 2
    digest = sha256_file(pdf)
    manifest = {}
    if args.meta.exists():
        try:
            manifest = json.loads(args.meta.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            manifest = {}
    recorded = manifest.get("source", {}).get("sha256")

    if args.check:
        if recorded == digest:
            print(f"OK : PDF inchangé ({digest})")
            known = manifest.get("inconsistencies") or []
            if known:
                print(f"({len(known)} incohérence(s) horaire(s) connue(s) dans planning-meta.json)")
            return 0
        print(f"MODIFIÉ : PDF {digest}")
        print(f"           attendu {recorded or '(aucune empreinte enregistrée)'}")
        return 1

    if not args.force and recorded == digest and args.output.exists():
        print(f"PDF inchangé ({digest[:16]}…) ; planning.xlsx déjà à jour (utilisez --force pour régénérer).")
        return 0

    config = load_config()
    blocks = extract_blocks(pdf)
    events, warnings = parse_blocks(blocks, config)
    events, output_config, split_info = resolve_option_splits(events, config)
    events = sort_events(events)
    inconsistencies, resolved_conflicts = separate_known_conflicts(
        detect_inconsistencies(events), output_config
    )
    if warnings:
        print("Avertissements de parsing :", file=sys.stderr)
        for w in warnings:
            print("  -", w, file=sys.stderr)
    write_workbook(events, output_config, args.output)

    doc = pymupdf.open(pdf)
    metadata = doc.metadata or {}
    meta = {
        "source": {
            "file": pdf.name,
            "sha256": digest,
            "pdf_created": parse_pdf_date(metadata.get("creationDate")),
            "pdf_modified": parse_pdf_date(metadata.get("modDate")),
        },
        "parsed_at": datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z"),
        "parser_version": PARSER_VERSION,
        "event_count": len(events),
        "weeks": {
            "first": events[0]["Date du Lundi de début de semaine"] if events else None,
            "last": events[-1]["Date du Lundi de début de semaine"] if events else None,
        },
        "split_choices": split_info,
        "placeholder_groups": output_config.get("placeholder_groups", {}),
        "inconsistencies": inconsistencies,
        "resolved_conflicts": resolved_conflicts,
    }
    args.meta.write_text(json.dumps(meta, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"planning.xlsx généré : {len(events)} événements, {len(blocks)} blocs.")
    print(f"Empreinte PDF : {digest}")
    if inconsistencies:
        print(f"Incohérences horaires détectées ({len(inconsistencies)}) :")
        for inc in inconsistencies:
            print("  -", format_inconsistency(inc))
    if resolved_conflicts:
        print(f"Conflits connus/résolus ({len(resolved_conflicts)}) :")
        for inc in resolved_conflicts:
            print("  -", format_inconsistency(inc), "→", inc.get("resolution", ""))
    if warnings:
        return 3
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
