"""Verwendungsnachweis: one row per finished Vorgang in its "Kosten" sheet.

The base file is the year's Verwendungsnachweis as filled so far (Raumkosten, rows typed by
hand, the Zuwendung). The app never changes it: it writes base + finished Vorgänge into a new
file and calculates the summary (app/formulas.py) (Übungen / Ausbildung / Verwaltung, 60 % check).

Kosten columns (unlocked, rows 82-559; rows 2-81 are linked to the Raumkosten sheet):
D Gliederungsnummer, E Art (Ausbildung/Übung/Verwaltung), F Thema, G Ort, H Datum,
I Gesamtkosten, J Anteil KatS. K = I*J is a formula.

The base file often already holds rows typed by hand for events that are also Vorgänge in the
app - with small differences (a typo in the Thema, a day off, another amount). Each Vorgang is
paired with at most one such row (proposed by date, Thema and amount; the user can change it);
the Vorgang then replaces that row instead of being added a second time.
"""

from __future__ import annotations

import datetime as dt
import difflib
import json
import re
import unicodedata
import os
from pathlib import Path
from typing import Any

import openpyxl

from . import config as C
from . import formulas as F
from . import jobs as J
from . import raumkosten as RK
from . import workbook as W

FIRST_ROW, LAST_ROW = 82, 559
ARTEN = ("Ausbildung", "Übung")
REQUIRED_SHEETS = ("Verwendungsnachweis", "Kosten", "Raumkosten")

# summary cells of the Verwendungsnachweis sheet
SUMMARY = {
    "zuwendung": "F20",
    "uebungen": "H37",
    "ausbildung": "H38",
    "verwaltung": "H39",
    "insgesamt": "H40",
    "eigenanteil": "K30",
    "anteil_ua": "L37",
    "anteil_verwaltung": "L39",
    "pruefung_summe": "J45",
    "pruefung_anteil": "J46",
}

# Vorgang status
FINAL = "final"


ABRECHNUNG_CELLS = {"thema": "B3", "art": "B4", "ort": "B5", "gliederungsnummer": "B6", "datum": "B8",
                    "gesamt": "G26", "anteil": "G27", "kats": "G28"}


def _plain(v: Any) -> Any:
    if isinstance(v, F.XLError) or v == "":
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def abrechnung_summen(xlsx: Path) -> dict[str, Any]:
    """Calculated key values of an exported Abrechnung (what goes into one Kosten row)."""
    refs = {k: f"Abrechnungsbogen!{c}" for k, c in ABRECHNUNG_CELLS.items()}
    v = W.calculate(xlsx, list(refs.values()))
    out = {k: _plain(v[r]) for k, r in refs.items()}
    datum = v[refs["datum"]]
    if isinstance(datum, (int, float)) and not isinstance(datum, bool):
        datum = F.from_serial(datum)
    out["datum"] = datum.date().isoformat() if isinstance(datum, dt.datetime) else None
    for k in ("gesamt", "anteil", "kats"):
        if out[k] is not None and not isinstance(out[k], (int, float)):
            out[k] = None
    for k in ("gesamt", "kats"):  # floating point noise: 6.800000000000001 -> 6.8
        if isinstance(out[k], float):
            out[k] = _plain(round(out[k], 6))
    return out


# the layout of "Anlage 3 - Verwendungsnachweis mit Raumkosten": checked on upload, so a changed
# form is rejected instead of being filled in the wrong cells
LAYOUT = {
    ("Verwendungsnachweis", "A37"): "Übungen",
    ("Verwendungsnachweis", "A38"): "Ausbildung",
    ("Verwendungsnachweis", "A39"): "Verwaltung",
    ("Verwendungsnachweis", "A40"): "Insgesamt",
    ("Verwendungsnachweis", "A46"): "Anteil der Ausbildungen",
    ("Kosten", "E1"): "Art",
    ("Kosten", "F1"): "Thema",
    ("Kosten", "I1"): "Gesamt",
    ("Kosten", "J1"): "Anteil",
}
LAYOUT.update(RK.LAYOUT)
DEFAULT_MINDESTANTEIL = 0.6


def settings() -> dict[str, Any]:
    """Zuwendung (share of the Gliederung after the Binnenverteilung; None = as in the uploaded
    file) and the minimum share of Ausbildung + Übung."""
    try:
        s = json.loads(C.VN_SETTINGS.read_text("utf-8"))
    except (OSError, json.JSONDecodeError):
        s = {}
    return {"zuwendung": s.get("zuwendung"), "mindestanteil": s.get("mindestanteil") or DEFAULT_MINDESTANTEIL}


def save_settings(zuwendung: float | None, mindestanteil: float) -> None:
    if zuwendung is not None and zuwendung <= 0:
        raise ValueError("Die Zuwendung muss größer als 0 sein")
    if not 0 < mindestanteil <= 1:
        raise ValueError("Der Mindestanteil muss zwischen 1 und 100 % liegen")
    C.VN_DIR.mkdir(parents=True, exist_ok=True)
    tmp = C.VN_SETTINGS.with_suffix(".tmp")
    tmp.write_text(json.dumps({"zuwendung": zuwendung, "mindestanteil": mindestanteil}, indent=1), "utf-8")
    os.replace(tmp, C.VN_SETTINGS)


def _apply_settings(wb: openpyxl.Workbook, st: dict[str, Any]) -> None:
    vn = wb["Verwendungsnachweis"]
    if st["zuwendung"] is not None:
        vn[SUMMARY["zuwendung"]].value = st["zuwendung"]
    if abs(st["mindestanteil"] - DEFAULT_MINDESTANTEIL) > 1e-9:
        pct = f"{st['mindestanteil'] * 100:g}"
        vn["J46"].value = f'=IF(L37>={st["mindestanteil"]:g},"i.O.","zu gering")'
        vn["A46"].value = f"Anteil der Ausbildungen und Übungen ≥ {pct}%"


def basis_info() -> dict[str, Any] | None:
    if not C.VN_BASIS.exists():
        return None
    wb = openpyxl.load_workbook(C.VN_BASIS, data_only=True)
    return {
        "jahr": wb["Raumkosten"]["B5"].value,
        "gliederung": wb["Verwendungsnachweis"]["F14"].value,
        "zuwendung": wb["Verwendungsnachweis"]["F20"].value,
        "zeilen": len(basis_rows(wb)),
        "geaendert": dt.datetime.fromtimestamp(C.VN_BASIS.stat().st_mtime).isoformat(timespec="seconds"),
    }


def check_basis(path: Path) -> None:
    wb = openpyxl.load_workbook(path)
    missing = [s for s in REQUIRED_SHEETS if s not in wb.sheetnames]
    if missing:
        raise ValueError(f"Blatt fehlt: {', '.join(missing)}")
    for (sheet, cell), text in LAYOUT.items():
        if not str(wb[sheet][cell].value or "").strip().startswith(text):
            raise ValueError(f"unerwarteter Aufbau – in {sheet}!{cell} steht nicht „{text}“ "
                             "(erwartet: Anlage 3 – Verwendungsnachweis mit Raumkosten)")


def _is_free(ws, row: int) -> bool:
    # Art and Anteil may be pre-filled in empty rows - a row is used once it has a Thema or an amount
    return ws.cell(row, 6).value in (None, "") and ws.cell(row, 9).value in (None, "")


def _iso(datum: Any) -> str:
    if isinstance(datum, dt.datetime):
        datum = datum.date()
    if isinstance(datum, dt.date):
        return datum.isoformat()
    return str(datum or "")


def _num(v: Any) -> float | None:
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def basis_rows(wb: openpyxl.Workbook | None = None) -> list[dict[str, Any]]:
    """The used rows of the Kosten sheet in the base file (typed by hand)."""
    if wb is None:
        if not C.VN_BASIS.exists():
            return []
        wb = openpyxl.load_workbook(C.VN_BASIS, data_only=True)
    ws = wb["Kosten"]
    out = []
    for r in range(FIRST_ROW, LAST_ROW + 1):
        if _is_free(ws, r):
            continue
        v = [ws.cell(r, c).value for c in range(4, 11)]
        out.append({"row": r, "gliederungsnummer": v[0], "art": v[1], "thema": str(v[2] or "").strip(), "ort": v[3],
                    "datum": _iso(v[4]), "gesamt": _plain(v[5]), "anteil": _plain(v[6])})
    return out


_STOP = {"kats", "dlrg", "und", "der", "die", "das", "bei", "am", "im", "mit", "von", "zur", "zum"}


def _words(text: str) -> list[str]:
    t = unicodedata.normalize("NFKD", text.casefold().replace("ß", "ss"))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return [w for w in re.findall(r"[a-z0-9]+", t) if w not in _STOP]


def similarity(a: str, b: str) -> float:
    """0..1: how alike two Themen are (typos, other word order, one being a shorter form)."""
    wa, wb = _words(a), _words(b)
    if not wa or not wb:
        return 0.0
    seq = difflib.SequenceMatcher(None, " ".join(wa), " ".join(wb)).ratio()
    common = len(set(wa) & set(wb)) / min(len(set(wa)), len(set(wb)))
    return max(seq, common)


def _days(a: str, b: str) -> int | None:
    try:
        return abs((dt.date.fromisoformat(a[:10]) - dt.date.fromisoformat(b[:10])).days)
    except ValueError:
        return None


def pair_score(e: dict[str, Any], b: dict[str, Any]) -> float | None:
    """How likely a Vorgang and a hand-typed row are the same event; None = not a candidate."""
    sim = similarity(e.get("thema") or "", b.get("thema") or "")
    days = _days(str(e.get("datum") or ""), b["datum"])
    ge, gb = _num(e.get("gesamt")), _num(b.get("gesamt"))
    same_amount = bool(ge and gb) and abs(ge - gb) < 0.005  # 0 € = 0 € says nothing
    if not ((days == 0 and (sim >= 0.5 or same_amount)) or (days is not None and days <= 3 and (sim >= 0.6 or same_amount))
            or (sim >= 0.8 and same_amount) or (sim >= 0.9 and days is not None and days <= 14)):
        return None
    return sim + (1.0 if days == 0 else 0.5 if days is not None and days <= 3 else 0) + (0.6 if same_amount else 0)


def propose(rows: list[dict[str, Any]], basis: list[dict[str, Any]],
            taken: set[int] = frozenset()) -> dict[str, int]:
    """Vorgang id -> base row, best pairs first, every row used once."""
    cands = []
    for e in rows:
        for b in basis:
            if b["row"] in taken:
                continue
            sc = pair_score(e, b)
            if sc is not None:
                cands.append((sc, e["id"], b["row"]))
    out: dict[str, int] = {}
    used = set(taken)
    for _sc, jid, r in sorted(cands, key=lambda c: -c[0]):
        if jid not in out and r not in used:
            out[jid] = r
            used.add(r)
    return out


NEU = "neu"


def choices() -> dict[str, Any]:
    """What the user chose (Vorgang id -> row number or "neu"), only for the current base file."""
    try:
        z = json.loads(C.VN_ZUORDNUNG.read_text("utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    info = basis_info()
    return z.get("wahl", {}) if info and z.get("basis") == info["geaendert"] else {}


def save_choices(wahl: dict[str, Any]) -> None:
    info = basis_info()
    if info is None:
        raise FileNotFoundError("Verwendungsnachweis fehlt")
    rows = [v for v in wahl.values() if v != NEU]
    if len(rows) != len(set(rows)):
        raise ValueError("Eine Zeile des Kostenblatts ist mehreren Vorgängen zugeordnet")
    C.VN_DIR.mkdir(parents=True, exist_ok=True)
    tmp = C.VN_ZUORDNUNG.with_suffix(".tmp")
    tmp.write_text(json.dumps({"basis": info["geaendert"], "wahl": wahl}, indent=1), "utf-8")
    os.replace(tmp, C.VN_ZUORDNUNG)


def pairing(rows: list[dict[str, Any]], basis: list[dict[str, Any]],
            wahl: dict[str, Any] | None = None) -> tuple[dict[str, int], set[str]]:
    """(Vorgang id -> base row it replaces, ids whose pair is only proposed). The user's choices
    come first; the remaining Vorgänge get proposals among the remaining rows."""
    wahl = choices() if wahl is None else wahl
    valid = {b["row"] for b in basis}
    ids = {e["id"] for e in rows}
    fixed: dict[str, int] = {}
    decided: set[str] = set()
    for jid, r in wahl.items():
        if jid not in ids:
            continue
        if r == NEU:
            decided.add(jid)
        elif isinstance(r, int) and r in valid and r not in fixed.values():
            fixed[jid] = r
            decided.add(jid)
    proposed = propose([e for e in rows if e["id"] not in decided], basis, set(fixed.values()))
    return {**fixed, **proposed}, set(proposed)


def differences(e: dict[str, Any], b: dict[str, Any]) -> list[str]:
    """Fields in which the Vorgang and the hand-typed row differ."""
    out = []
    if str(e.get("datum") or "") != b["datum"]:
        out.append("datum")
    if (e.get("thema") or "").strip().casefold() != (b.get("thema") or "").casefold():
        out.append("thema")
    if (e.get("art") or "") != (b.get("art") or ""):
        out.append("art")
    for k in ("gesamt", "anteil"):
        x, y = _num(e.get(k)), _num(b.get(k))
        if x is None or y is None or abs(x - y) > 0.005:
            out.append(k)
    return out


def duplicates(rows: list[dict[str, Any]]) -> set[str]:
    """Vorgänge with the same date and Thema as another one (scanned twice?)."""
    seen: dict[tuple[str, str], list[str]] = {}
    for e in rows:
        seen.setdefault((str(e.get("datum") or ""), (e.get("thema") or "").strip().casefold()), []).append(e["id"])
    return {i for ids in seen.values() if len(ids) > 1 for i in ids}


def entry(job: dict[str, Any], jahr: Any = None) -> dict[str, Any]:
    """One Vorgang as a Kosten row, with the reason if it cannot be taken over yet."""
    exp = job.get("export") or {}
    s = exp.get("summen") or {}
    assigned = {p["sheet"] for p in job["pages"] if p.get("sheet")}
    status = FINAL
    if not exp:
        status = "noch kein Excel erzeugt"
    elif exp.get("veraltet"):
        status = "nach dem Export geändert – Excel neu erzeugen"
    elif not s:
        status = "Summen fehlen – Excel neu erzeugen"
    elif not assigned <= set(job.get("reviewed") or []):
        status = "noch nicht alle Blätter geprüft"
    elif s.get("art") not in ARTEN:
        status = "Veranstaltungsart muss Ausbildung oder Übung sein"
    elif not s.get("datum"):
        status = "Datum fehlt"
    elif jahr and not str(s["datum"]).startswith(str(jahr)):
        status = f"nicht aus {jahr}"
    return {"id": job["id"], "title": J.title(job), "status": status, **s}


def entries(jahr: Any = None) -> list[dict[str, Any]]:
    return sorted((entry(j, jahr) for j in J.all_jobs()), key=lambda e: (e.get("datum") or "", e["title"]))


def output_name(jahr: Any) -> str:
    return f"Verwendungsnachweis {jahr or ''}".strip() + ".xlsx"


def generate(rows: list[dict[str, Any]], dst: Path, pairs: dict[str, int] | None = None) -> dict[str, Any]:
    """Base + rows -> dst; returns the recalculated summary and where each row went. A Vorgang
    paired with a hand-typed row (pairs: id -> row) replaces it, the others go into free rows."""
    pairs = pairs or {}
    wb = openpyxl.load_workbook(C.VN_BASIS)
    st = settings()
    _apply_settings(wb, st)
    raeume = RK.saved()
    if raeume is not None:
        RK.write(wb, raeume)
    ws = wb["Kosten"]
    written, replaced = [], []
    row = FIRST_ROW
    for e in rows:
        target = pairs.get(e["id"])
        if target is None:
            while row <= LAST_ROW and not _is_free(ws, row):
                row += 1
            if row > LAST_ROW:
                raise ValueError("Kostenblatt ist voll")
            target = row
            row += 1
            written.append({"id": e["id"], "row": target})
        else:
            replaced.append({"id": e["id"], "row": target})
        values = [e["gliederungsnummer"], e["art"], e["thema"], e["ort"],
                  dt.datetime.fromisoformat(e["datum"]), e["gesamt"], e["anteil"]]
        for col, value in zip(range(4, 11), values):
            ws.cell(target, col).value = value
    W._save(wb, dst, vorlage=False)
    v = W.calculate(dst, [f"Verwendungsnachweis!{c}" for c in SUMMARY.values()] + RK.refs())
    return {
        "summary": {k: _plain(v[f"Verwendungsnachweis!{c}"]) for k, c in SUMMARY.items()},
        "einstellungen": st,
        "raumkosten": raeume,
        "raumkosten_kosten": {r: _plain(v[r]) for r in RK.refs()},
        "written": written,
        "replaced": replaced,
    }


def calculate() -> dict[str, Any]:
    info = basis_info()
    if info is None:
        raise FileNotFoundError("Verwendungsnachweis fehlt")
    final = [e for e in entries(info["jahr"]) if e["status"] == FINAL]
    name = output_name(info["jahr"])
    pairs, _proposed = pairing(final, basis_rows())
    result = generate(final, C.AUSGANG / name, pairs)
    stand = {"at": J._now(), "file": name, "basis": info["geaendert"], "zuordnung": pairs,
             "exports": {e["id"]: J.load(e["id"])["export"]["at"] for e in final}, **result}
    C.VN_STAND.write_text(json.dumps(stand, ensure_ascii=False, indent=1, default=str), "utf-8")
    return stand


def stand() -> dict[str, Any] | None:
    try:
        return json.loads(C.VN_STAND.read_text("utf-8"))
    except (OSError, json.JSONDecodeError):
        return None


def is_outdated(st: dict[str, Any], info: dict[str, Any] | None, rows: list[dict[str, Any]]) -> bool:
    if not info or st.get("basis") != info["geaendert"] or st.get("einstellungen") != settings() \
            or st.get("raumkosten") != RK.saved():
        return True
    current = {e["id"]: (J.load(e["id"]).get("export") or {}).get("at") for e in rows if e["status"] == FINAL}
    if current != st.get("exports"):
        return True
    return pairing([e for e in rows if e["status"] == FINAL], basis_rows())[0] != st.get("zuordnung")
