"""Web UI for the home LAN: upload/scan intake, review each page next to its fields, export."""

from __future__ import annotations

import copy
import datetime as dt
import re
import platform
import urllib.parse
import json
import logging
import threading
import os
import shutil
import tempfile
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any

import httpx
from fastapi import FastAPI, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, RedirectResponse
from fastapi.templating import Jinja2Templates
from starlette.concurrency import run_in_threadpool
from starlette.datastructures import UploadFile as FormFile

from . import checks
from . import config as C
from . import fields as F
from . import jobs as J
from . import importer
from . import intake
from . import pages as P
from . import raumkosten as RK
from . import rules
from . import updates
from . import verwendungsnachweis as VN
from . import workbook as W
from .recognize import from_config
from .setup_template import prepare
from .worker import Worker

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(name)s %(levelname)s %(message)s")

state: dict[str, Any] = {}


@asynccontextmanager
async def lifespan(app: FastAPI):
    C.ensure_dirs()
    updates.start()
    rec = from_config()
    state["recognizer"] = rec
    if os.environ.get("WORKER", "1") == "1":
        w = Worker(rec)
        w.start()
        state["worker"] = w
    yield
    if "worker" in state:
        state["worker"].stop()


app = FastAPI(lifespan=lifespan)
templates = Jinja2Templates(directory=str(Path(__file__).parent / "templates"))
SHEET_CHOICES = [(s.key, s.name) for s in F.SHEETS]


def _eur(value: Any) -> str:
    """1234.5 -> "1.234,50 €" """
    if not isinstance(value, (int, float)):
        return "–"
    return f"{value:,.2f} €".replace(",", "_").replace(".", ",").replace("_", ".")


def _pct(value: Any) -> str:
    return f"{value * 100:.1f} %".replace(".", ",") if isinstance(value, (int, float)) else "–"


def _datum(value: Any) -> str:
    """2026-10-17 -> 17.10.2026"""
    y, m, d = (str(value or "").split("-") + ["", "", ""])[:3]
    return f"{d}.{m}.{y}" if y and m and d else "–"


templates.env.filters["datum"] = _datum
templates.env.filters["eur"] = _eur
templates.env.filters["pct"] = _pct
templates.env.globals["version"] = C.VERSION
# "Fehler melden": a GitHub issue with version and system filled in - no Abrechnung data
templates.env.globals["bug_url"] = C.BUG_PAGE + "?" + urllib.parse.urlencode({"body": (
    "**Was ist passiert?**\n\n\n**Was hätte passieren sollen?**\n\n\n**Schritte dorthin**\n1. \n\n"
    "_Bitte keine Namen, IBANs oder Abrechnungen anhängen._\n\n"
    f"Version {C.VERSION} · {platform.system()} {platform.release()} · {platform.machine()}")})


def _status() -> dict[str, Any]:
    w = state.get("worker")
    rec = state["recognizer"]
    ok, msg = w.status if w else rec.status()
    ollama = "ok" if ok else ("modell" if "fehlt" in msg else ("offline" if rec.enabled else "aus"))
    return {"template": C.VORLAGE_LEER.exists(), "recog_ok": ok, "recog_msg": msg,
            "recog_enabled": rec.enabled, "busy": w.busy if w else None,
            "soffice": C.soffice_available(), "ollama": ollama, "ollama_source": C.OLLAMA_SOURCE, "model": C.OLLAMA_MODEL, "pull": pull,
            "new_release": updates.info()}


# Download of the recognition model through Ollama (several GB, runs in the background)
pull: dict[str, Any] = {"running": False}


def _pull_run() -> None:
    try:
        with httpx.stream("POST", f"{C.OLLAMA_URL}/api/pull", json={"model": C.OLLAMA_MODEL, "stream": True},
                          timeout=httpx.Timeout(60, read=600)) as r:
            r.raise_for_status()
            for line in r.iter_lines():
                if not line:
                    continue
                msg = json.loads(line)
                if msg.get("error"):
                    raise RuntimeError(msg["error"])
                if msg.get("total"):
                    pull["percent"] = round(100 * (msg.get("completed") or 0) / msg["total"])
                pull["step"] = msg.get("status")
        pull["error"] = None
    except Exception as e:
        logging.getLogger("dotationslisten").exception("Modell laden fehlgeschlagen")
        pull["error"] = str(e)[:300]
    finally:
        pull["running"] = False
        w = state.get("worker")
        if w:
            w.status = state["recognizer"].status()


@app.post("/ollama/pull")
def ollama_pull(request: Request):
    if not pull.get("running"):
        pull.clear()
        pull.update(running=True, percent=0, step="startet", error=None)
        threading.Thread(target=_pull_run, daemon=True, name="pull").start()
    return RedirectResponse(request.headers.get("referer") or "/", 303)


@app.get("/health")
def health():
    """Lets a second start of the Mac app find the running one."""
    return {"app": "dotationslisten", "version": C.VERSION, "ollama": C.OLLAMA_SOURCE, "ollama_url": C.OLLAMA_URL}


def _job(job_id: str) -> dict[str, Any]:
    try:
        return J.load(job_id)
    except KeyError:
        raise HTTPException(404, "Vorgang nicht gefunden")


def _mark_stale(job: dict[str, Any]) -> None:
    """Values changed after the Excel export: its sums no longer count for the Verwendungsnachweis."""
    if job.get("export"):
        job["export"]["veraltet"] = True


def _strip_marks(sheet: F.Sheet, values: dict[str, Any] | None) -> dict[str, Any]:
    """Sheet values without the per-row checkboxes, trailing empty rows dropped."""
    values = values or {}
    out = {"fields": {k: v for k, v in (values.get("fields") or {}).items() if v not in (None, "")}, "tables": {}}
    for t in sheet.tables:
        rows = [{k: (r.get(k) or "") for k, *_ in t.columns} for r in (values.get("tables") or {}).get(t.key) or []]
        while rows and not any(rows[-1].values()):
            rows.pop()
        out["tables"][t.key] = rows
    return out


def _page(job: dict[str, Any], n: int) -> dict[str, Any]:
    for p in job["pages"]:
        if p["n"] == n:
            return p
    raise HTTPException(404, "Seite nicht gefunden")


JAHR_COOKIE = "abrechnungsjahr"


def _jahr(request: Request) -> str:
    """The chosen Abrechnungsjahr ("2026") or "" for all years."""
    j = request.cookies.get(JAHR_COOKIE) or ""
    return j if re.fullmatch(r"\d{4}", j) else ""


def _im_jahr(job: dict[str, Any], jahr: str) -> bool:
    """A Vorgang without a readable Veranstaltungsbeginn shows in every year - it still needs a date."""
    b = _beginn(job)
    return not jahr or not b or b.startswith(jahr)


def _jahre() -> list[str]:
    years = {_beginn(j)[:4] for j in J.all_jobs()} - {""}
    years.add(str(dt.date.today().year))
    return sorted(years, reverse=True)


def _jahr_auswahl(request: Request) -> dict[str, Any]:
    return {"jahr": _jahr(request), "jahre": _jahre()}


templates.env.globals["jahr_auswahl"] = _jahr_auswahl


@app.get("/jahr")
def set_year(wert: str = "", zurueck: str = "/"):
    if not zurueck.startswith("/") or zurueck.startswith("//"):
        zurueck = "/"
    resp = RedirectResponse(zurueck, 303)
    if re.fullmatch(r"\d{4}", wert):
        resp.set_cookie(JAHR_COOKIE, wert, max_age=365 * 86400, samesite="lax")
    else:
        resp.delete_cookie(JAHR_COOKIE)
    return resp


SORTS = {"beginn": "Beginn", "thema": "Veranstaltung", "eingang": "Eingang", "seiten": "Seiten", "stand": "Stand"}
SORT_COOKIE = "vorgaenge_sort"


def _beginn(job: dict[str, Any]) -> str:
    """Veranstaltungsbeginn as YYYY-MM-DD for sorting, "" when missing or unreadable."""
    raw = ((job.get("data", {}).get("abrechnung") or {}).get("fields") or {}).get("beginn_datum")
    try:
        d = W.parse_date(raw)
    except Exception:
        return ""
    return d.date().isoformat() if d else ""


def _sort_rows(rows: list[dict[str, Any]], sort: str, desc: bool) -> list[dict[str, Any]]:
    """Sort the overview; rows without a value (no date, no Thema) always go last."""
    keys = {
        "beginn": lambda r: r["beginn"],
        "thema": lambda r: r["thema"].casefold(),
        "eingang": lambda r: r["created"],
        "seiten": lambda r: r["pages"],
        # least finished first: open recognition, unchecked sheets, missing signatures
        "stand": lambda r: (-r["open"], r["reviewed"] - r["sheets"], -len((r["unterschriften"] or {}).get("fehlen", []))),
    }
    key = keys[sort]
    have = [r for r in rows if key(r) not in ("", None)]
    return sorted(have, key=key, reverse=desc) + [r for r in rows if key(r) in ("", None)]


@app.get("/")
def index(request: Request, sort: str = "", dir: str = ""):
    if sort not in SORTS:  # no choice in the URL: the last one used
        sort, _, dir = (request.cookies.get(SORT_COOKIE) or "").partition(":")
        if sort not in SORTS:
            sort, dir = "eingang", "desc"
    desc = dir != "asc"
    jahr = _jahr(request)
    jobs = [j for j in J.all_jobs() if _im_jahr(j, jahr)]
    rows = [{
        "id": j["id"], "title": J.title(j), "created": j["created"].replace("T", " ")[:16], "source": j["source"],
        "beginn": _beginn(j),
        "thema": ((j.get("data", {}).get("abrechnung") or {}).get("fields") or {}).get("thema") or "",
        "pages": len(j["pages"]),
        "open": sum(p.get("recog") == J.R_OPEN for p in j["pages"]),
        "reviewed": len(j["reviewed"]), "sheets": sum(1 for p in j["pages"] if p.get("sheet")),
        "export": (j.get("export") or {}).get("file"),
        "unterschriften": rules.unterschriften_liste(j["data"]),
    } for j in jobs]
    resp = templates.TemplateResponse(request, "index.html", {
        "jobs": _sort_rows(rows, sort, desc), "sort": sort, "desc": desc, "sorts": SORTS, "jahr": jahr,
        "msg": request.query_params.get("msg", ""), "busy": bool(bulk.get("running")),
        "status": _status(), "sheets": F.SHEETS, "default_sheets": DEFAULT_MANUAL_SHEETS,
        "bulk": bulk, "last_import": last_import, "missing": sum(1 for j in jobs if _needs_export(j) and any(p.get("sheet") for p in j["pages"]))})
    resp.set_cookie(SORT_COOKIE, f"{sort}:{'desc' if desc else 'asc'}", max_age=365 * 86400, samesite="lax")
    return resp


@app.get("/unterschriften")
def missing_signatures(request: Request):
    """Everyone who still has to sign a Teilnehmerliste, with the Vorgänge concerned."""
    people: dict[str, dict[str, Any]] = {}
    checked = unknown = 0
    jahr = _jahr(request)
    for j in J.all_jobs():
        if not _im_jahr(j, jahr):
            continue
        u = rules.unterschriften_liste(j["data"])
        if u is None:
            if ((j["data"].get("teilnehmer") or {}).get("tables") or {}).get("teilnehmer"):
                unknown += 1
            continue
        checked += 1
        n = next((p["n"] for p in j["pages"] if p.get("sheet") == "teilnehmer"), None)
        for person in u["fehlende"]:
            key = " ".join(person["name"].casefold().split()) + "|" + " ".join(person["vorname"].casefold().split())
            entry = people.setdefault(key, {"name": person["name"], "vorname": person["vorname"], "vorgaenge": []})
            thema = ((j["data"].get("abrechnung") or {}).get("fields") or {}).get("thema") or ""
            entry["vorgaenge"].append({"id": j["id"], "title": thema or J.title(j), "beginn": _beginn(j), "seite": n})
    rows = sorted(people.values(), key=lambda p: (p["name"].casefold(), p["vorname"].casefold()))
    for p in rows:
        p["vorgaenge"].sort(key=lambda v: v["beginn"] or "9999")
    return templates.TemplateResponse(request, "unterschriften.html", {
        "status": _status(), "people": rows, "checked": checked, "unknown": unknown, "jahr": jahr,
        "total": sum(len(p["vorgaenge"]) for p in rows)})


DEFAULT_MANUAL_SHEETS = ("abrechnung", "teilnehmer", "tagegeld")


@app.post("/neu")
async def new_manual(request: Request):
    """A complete Abrechnung without a scan: the chosen sheets are filled in by hand."""
    form = await request.form()
    chosen = [s.key for s in F.SHEETS if form.get(f"s:{s.key}")]
    if "abrechnung" not in chosen:
        chosen.insert(0, "abrechnung")  # the other sheets take their header from it
    job = J.new_manual_job(chosen)
    J.save(job)
    return RedirectResponse(f"/vorgang/{job['id']}/seite/1", 303)


@app.post("/vorgang/{job_id}/blatt")
async def add_sheet(request: Request, job_id: str):
    """Add a sheet to fill in by hand (also for a scanned Vorgang where a page is missing)."""
    sheet = str((await request.form()).get("sheet") or "")
    if sheet not in F.SHEETS_BY_KEY:
        raise HTTPException(400, "Unbekanntes Blatt")
    added = {}

    def apply(j):
        if sheet in {p.get("sheet") for p in j["pages"]}:
            raise HTTPException(400, "Blatt ist schon vorhanden")
        _mark_stale(j)
        n = max((p["n"] for p in j["pages"]), default=0) + 1
        j["pages"].append(J.manual_page(n, sheet))
        added["n"] = n

    J.update(job_id, apply)
    return RedirectResponse(f"/vorgang/{job_id}/seite/{added['n']}", 303)


@app.post("/upload")
async def upload(request: Request):
    form = await request.form()
    for f in form.getlist("files"):
        if not isinstance(f, FormFile) or not f.filename:
            continue
        name = Path(f.filename).name
        if Path(name).suffix.lower() not in C.SCAN_SUFFIXES:
            continue
        # write under a hidden name first, so the watcher never sees a half-written file
        tmp = C.EINGANG / f".upload-{name}"
        with tmp.open("wb") as out:
            shutil.copyfileobj(f.file, out)
        os.replace(tmp, C.EINGANG / name)
    return RedirectResponse("/", 303)


@app.post("/vorlage")
async def vorlage(file: UploadFile):
    suffix = Path(file.filename or "").suffix.lower()
    if suffix not in (".xls", ".xlsx"):
        raise HTTPException(400, "Bitte die Excel-Vorlage (.xls oder .xlsx) hochladen")
    if suffix == ".xls" and not C.soffice_available():
        raise HTTPException(409, "Für eine .xls-Vorlage wird LibreOffice benötigt (kostenlos: libreoffice.org) – "
                                 "oder die Vorlage in Excel als .xlsx speichern und diese hochladen")
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / f"vorlage{suffix}"
        with src.open("wb") as out:
            shutil.copyfileobj(file.file, out)
        try:
            prepare(src)
        except Exception as e:
            raise HTTPException(400, f"Vorlage passt nicht: {e}")
    checks.gliederungen.cache_clear()
    return RedirectResponse("/", 303)


@app.get("/vorgang/{job_id}")
def job_view(job_id: str):
    job = _job(job_id)
    first = next((p["n"] for p in job["pages"] if p.get("sheet")), job["pages"][0]["n"] if job["pages"] else 1)
    return RedirectResponse(f"/vorgang/{job_id}/seite/{first}", 302)


@app.get("/vorgang/{job_id}/seite/{n}")
def page_view(request: Request, job_id: str, n: int):
    job = _job(job_id)
    page = _page(job, n)
    sheet = F.SHEETS_BY_KEY.get(page.get("sheet") or "")
    values = (job["data"].get(sheet.key) if sheet else None) or {}
    hints = checks.check(job["data"])
    tables = []
    if sheet:
        for t in sheet.tables:
            rows = (values.get("tables") or {}).get(t.key) or []
            tables.append({"t": t, "rows": [rows[i] if i < len(rows) else {} for i in range(t.rows)]})
    assigned = {p["sheet"]: p["n"] for p in job["pages"] if p.get("sheet")}
    ctx = {
        "job": job, "page": page, "sheet": sheet, "fields": (values.get("fields") or {}), "tables": tables,
        "hints": hints.get(sheet.key, {}) if sheet else {}, "all_hints": hints, "status": _status(),
        "kind_labels": P.KIND_LABELS, "sheet_choices": SHEET_CHOICES, "assigned": assigned,
        "gliederung": checks.gliederung_name(job["data"]), "title": J.title(job),
        "reviewed": sheet is not None and sheet.key in job["reviewed"],
        "next_n": next((p["n"] for p in job["pages"] if p["n"] > n and p.get("sheet")), None),
        "sheets_by_key": F.SHEETS_BY_KEY, "free_sheets": J.free_sheets(job),
        "move_targets": _move_targets(job), "belegt": request.query_params.get("belegt"),
        "can_move": not J.is_import(job),
        "kept": P.KIND_LABELS.get(page["kept"]["base"], page["kept"]["base"]) if page.get("kept") else None,
        "unterschriften": rules.unterschriften_liste(job["data"]) if sheet and sheet.key == "teilnehmer" else None,
    }
    return templates.TemplateResponse(request, "page.html", ctx)


def _move_targets(job: dict[str, Any]) -> list[dict[str, Any]]:
    """Other Vorgänge a page can go to - those from the same scan first."""
    if J.is_import(job):
        return []
    out = []
    for j in J.all_jobs():
        if j["id"] == job["id"] or J.is_import(j):
            continue
        scan = sorted(p["source_page"] for p in j["pages"] if p.get("source_page"))
        same = bool(job.get("source_hash")) and j.get("source_hash") == job.get("source_hash")
        # right after scanning a stack all its Vorgänge are called like the file: the scan pages tell them apart
        detail = (f"Scan-Seite {scan[0]}" if len(scan) == 1 else f"Scan-Seiten {scan[0]}–{scan[-1]}") if scan else ""
        out.append({"id": j["id"], "title": J.title(j), "same": same, "pages": len(j["pages"]), "detail": detail,
                    "order": (not same, scan[0] if same and scan else 0)})
    return sorted(out, key=lambda t: t["order"])


@app.get("/vorgang/{job_id}/bild/{n}")
def page_image(job_id: str, n: int):
    job = _job(job_id)
    image = _page(job, n).get("image")
    if not image:
        raise HTTPException(404, "Kein Scan – von Hand erfasst")
    return FileResponse(J.job_dir(job_id) / image, media_type="image/png")


def _form_values(sheet: F.Sheet, form) -> dict[str, Any]:
    out: dict[str, Any] = {"fields": {}, "tables": {}}
    for f in sheet.fields + sheet.extras:
        out["fields"][f.key] = str(form.get(f"f:{f.key}", "")).strip()
    for t in sheet.tables:
        rows = []
        for i in range(t.rows):
            row = {k: str(form.get(f"t:{t.key}:{i}:{k}", "")).strip() for k, *_ in t.columns}
            for k, _lbl in t.marks:
                row[k] = "ja" if form.get(f"t:{t.key}:{i}:{k}") else ""
            rows.append(row)
        while rows and not any(rows[-1].get(k) for k, *_ in t.columns):
            rows.pop()
        out["tables"][t.key] = rows
    return out


@app.post("/vorgang/{job_id}/seite/{n}")
async def page_save(request: Request, job_id: str, n: int):
    form = await request.form()
    job = _job(job_id)
    sheet = F.SHEETS_BY_KEY.get(_page(job, n).get("sheet") or "")
    if not sheet:
        raise HTTPException(400, "Seite ist keinem Blatt zugeordnet")
    values = _form_values(sheet, form)

    def apply(j):
        if _strip_marks(sheet, j["data"].get(sheet.key)) != _strip_marks(sheet, values):
            _mark_stale(j)  # a signature tick alone never reaches the workbook
        j["data"][sheet.key] = values
        if sheet.key not in j["reviewed"]:
            j["reviewed"].append(sheet.key)
        pg = _page(j, n)
        if pg.get("recog") == J.R_OPEN:  # entered by hand: no need to spend minutes on the model
            pg["recog"] = J.R_SKIP

    J.update(job_id, apply)
    if form.get("export"):
        await _export(job_id)
        return RedirectResponse(f"/vorgang/{job_id}/seite/{n}#export", 303)
    target = form.get("next") or n
    return RedirectResponse(f"/vorgang/{job_id}/seite/{target}", 303)


@app.post("/vorgang/{job_id}/seite/{n}/zuordnung")
async def page_assign(request: Request, job_id: str, n: int):
    form = await request.form()
    new = str(form.get("sheet") or "") or None
    if new is not None and new not in F.SHEETS_BY_KEY:
        raise HTTPException(400, "Unbekanntes Blatt")
    rec_enabled = state["recognizer"].enabled

    def apply(j):
        p = _page(j, n)
        if p.get("sheet") == new:
            return
        _mark_stale(j)
        for other in j["pages"]:
            if new and other["n"] != n and other.get("sheet") == new:  # a sheet belongs to one page
                J.detach(j, other)
        J.detach(j, p)
        if new:
            J.attach(j, p, new, rec_enabled)

    J.update(job_id, apply)
    return RedirectResponse(f"/vorgang/{job_id}/seite/{n}", 303)


@app.post("/vorgang/{job_id}/seite/{n}/verschieben")
async def page_move(request: Request, job_id: str, n: int):
    """Move a page - optionally with all pages after it - into another or a new Vorgang
    (a stack was split at the wrong place, or a Veranstaltungsabrechnung was missing)."""
    form = await request.form()
    target = str(form.get("ziel") or "") or None
    job = _job(job_id)
    numbers = [p["n"] for p in job["pages"] if p["n"] == n or (form.get("folgende") and p["n"] > n)]
    try:
        new_id, first, taken = J.move_pages(job_id, numbers, target)
    except KeyError:
        raise HTTPException(404, "Vorgang nicht gefunden")
    except ValueError as e:
        raise HTTPException(400, str(e))
    for jid in (job_id, new_id):
        try:
            J.update(jid, lambda j: None if "tagegeld" in j["reviewed"] or J.is_import(j) else rules.apply_teilnehmeranzahl(j["data"]))
        except KeyError:  # the old Vorgang is gone (all its pages moved)
            pass
    url = f"/vorgang/{new_id}/seite/{first}"
    if taken:
        url += "?belegt=" + urllib.parse.quote(", ".join(taken))
    return RedirectResponse(url, 303)


@app.post("/vorgang/{job_id}/seite/{n}/erkennen")
def page_rerun(job_id: str, n: int):
    """Recognise again; the result replaces the values of this sheet (also checked ones)."""

    def apply(j):
        _mark_stale(j)
        p = _page(j, n)
        if p.get("sheet") and p.get("image"):
            p["recog"], p["recog_error"] = J.R_OPEN, None
            if p["sheet"] in j["reviewed"]:
                j["reviewed"].remove(p["sheet"])

    J.update(job_id, apply)
    return RedirectResponse(f"/vorgang/{job_id}/seite/{n}", 303)


@app.post("/vorgang/{job_id}/export")
async def export(request: Request, job_id: str):
    back = (await request.form()).get("back") or "1"
    await _export(job_id)
    return RedirectResponse(f"/vorgang/{job_id}/seite/{int(back)}#export", 303)


async def _export(job_id: str) -> None:
    try:
        await run_in_threadpool(_export_sync, job_id)
    except W.FileLocked as e:
        raise HTTPException(409, str(e))


def _export_sync(job_id: str) -> None:
    if not C.VORLAGE_LEER.exists():
        raise HTTPException(409, "Vorlage fehlt")
    job = _job(job_id)
    name = J.export_name(job)
    data = copy.deepcopy(job["data"])
    if not importer.is_import(job):  # imported: as in the file, an empty Teilnehmeranzahl stays empty
        rules.apply_teilnehmeranzahl(data, only_if_empty=True)
    problems = W.fill(C.VORLAGE_LEER, data, C.AUSGANG / name)
    try:
        summen = VN.abrechnung_summen(C.AUSGANG / name)
    except Exception:
        logging.getLogger("dotationslisten").exception("Summen berechnen fehlgeschlagen: %s", job_id)
        summen = None

    def apply(j):
        old = (j.get("export") or {}).get("file")
        if old and old != name and (C.AUSGANG / old).exists():
            (C.AUSGANG / old).unlink()  # renamed (e.g. Thema corrected): keep one file per Vorgang
        j["export"] = {"file": name, "problems": problems, "at": J._now(), "summen": summen}

    J.update(job_id, apply)


# "Excel erzeugen" for many Vorgänge at once, in the background (a few seconds per Vorgang)
bulk: dict[str, Any] = {"running": False}
_bulk_lock = threading.Lock()


def _needs_export(job: dict[str, Any]) -> bool:
    exp = job.get("export")
    return not exp or bool(exp.get("veraltet")) or not exp.get("summen")


def _bulk_run(ids: list[str]) -> None:
    try:
        for job_id in ids:
            bulk["current"] = job_id
            try:
                _export_sync(job_id)
                bulk["done"] += 1
            except Exception as e:
                logging.getLogger("dotationslisten").exception("Excel erzeugen fehlgeschlagen: %s", job_id)
                detail = e.detail if isinstance(e, HTTPException) else str(e)
                bulk["errors"].append(f"{job_id}: {detail}"[:300])
    finally:
        bulk.update(running=False, current=None, finished=J._now())


last_import: dict[str, Any] = {}


@app.post("/import")
async def import_excel(request: Request):
    """Existing Abrechnungen (filled template, .xlsx/.xls) -> Vorgänge."""
    form = await request.form()
    result: dict[str, Any] = {"ok": [], "duplicate": [], "errors": []}
    for f in form.getlist("files"):
        if not isinstance(f, FormFile) or not f.filename:
            continue
        name = Path(f.filename).name
        if Path(name).suffix.lower() not in importer.SUFFIXES:
            result["errors"].append(f"{name}: keine Excel-Datei")
            continue
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / ("upload" + Path(name).suffix.lower())
            with src.open("wb") as out:
                shutil.copyfileobj(f.file, out)
            try:
                job_id = await run_in_threadpool(importer.import_file, src, name)
            except Exception as e:
                logging.getLogger("dotationslisten").exception("Import fehlgeschlagen: %s", name)
                result["errors"].append(f"{name}: {e}"[:300])
                continue
        result["duplicate" if job_id is None else "ok"].append(name)
    last_import.clear()
    last_import.update(result, at=J._now())
    return RedirectResponse("/", 303)


@app.post("/excel")
async def export_many(request: Request):
    """mode=fehlende: Vorgänge without an up-to-date Excel; mode=alle: every Vorgang again.
    Vorgänge still waiting for recognition are left out."""
    mode = (await request.form()).get("mode")
    if not C.VORLAGE_LEER.exists():
        raise HTTPException(409, "Vorlage fehlt")
    with _bulk_lock:
        if bulk.get("running"):
            return RedirectResponse("/", 303)
        jahr = _jahr(request)
        jobs = [j for j in J.all_jobs() if any(p.get("sheet") for p in j["pages"]) and _im_jahr(j, jahr)]
        waiting = [j for j in jobs if any(p.get("recog") == J.R_OPEN for p in j["pages"])]
        # "alle" keeps the files of imported Vorgänge (still unchanged): they are the originals
        todo = [j["id"] for j in jobs if j not in waiting
                and (_needs_export(j) or (mode == "alle" and not (j.get("export") or {}).get("import")))]
        bulk.clear()
        bulk.update(running=bool(todo), mode=mode, total=len(todo), done=0, errors=[], current=None,
                    waiting=len(waiting), finished=None if todo else J._now())
        if todo:
            threading.Thread(target=_bulk_run, args=(todo,), daemon=True, name="excel").start()
    return RedirectResponse("/", 303)


def _delete_jobs(ids: list[str]) -> list[dict[str, Any]]:
    """Move Vorgänge into the Papierkorb. A scan none of whose Vorgänge is left can be read in again."""
    if bulk.get("running"):
        raise HTTPException(409, "Gerade werden Excel-Dateien erzeugt – bitte danach löschen")
    gone = []
    for job_id in ids:
        try:
            gone.append(J.trash(job_id))
        except KeyError:
            continue
    left = {j.get("source_hash") for j in J.all_jobs()}
    for h in {j.get("source_hash") for j in gone} - left - {None, ""}:
        intake.forget(h)
    return gone


def _deleted_note(gone: list[dict[str, Any]]) -> str:
    if not gone:
        return "Nichts gelöscht"
    what = f"„{J.title(gone[0])}“" if len(gone) == 1 else f"{len(gone)} Vorgänge"
    return f"{what} in den Papierkorb verschoben (Ordner „papierkorb“ im Datenordner)"


@app.post("/vorgang/{job_id}/loeschen")
async def delete_job(request: Request, job_id: str):
    form = await request.form()
    _job(job_id)
    if form.get("sicher") != "1":  # the form requires the tick: only reached without a browser
        return RedirectResponse(f"/vorgang/{job_id}", 303)
    gone = _delete_jobs([job_id])
    return RedirectResponse("/?msg=" + urllib.parse.quote(_deleted_note(gone)), 303)


@app.post("/vorgaenge/loeschen")
async def delete_jobs(request: Request):
    form = await request.form()
    ids = [str(i) for i in form.getlist("auswahl")]
    if not ids:
        note = "Nichts ausgewählt"
    elif form.get("sicher") != "1":
        note = "Zum Löschen bitte „wirklich löschen“ anhaken"
    else:
        note = _deleted_note(_delete_jobs(ids))
    return RedirectResponse("/?msg=" + urllib.parse.quote(note), 303)


@app.get("/vorgang/{job_id}/download")
def download(job_id: str):
    job = _job(job_id)
    name = (job.get("export") or {}).get("file")
    if not name or not (C.AUSGANG / name).exists():
        raise HTTPException(404, "Noch nicht exportiert")
    return FileResponse(C.AUSGANG / name, filename=name,
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


CHART_PARTS = (("uebungen", "Übungen", "var(--series-1)"), ("ausbildung", "Ausbildung", "var(--series-2)"),
               ("verwaltung", "Verwaltung", "var(--series-3)"))


def _vn_chart(s: dict[str, Any]) -> dict[str, Any] | None:
    """Split of the expenses as one stacked bar (positions in % of the bar width), with markers
    for the Zuwendung and the minimum share of Ausbildung + Übung."""
    values = {k: (s.get(k) if isinstance(s.get(k), (int, float)) else 0) for k, _, _ in CHART_PARTS}
    total = sum(values.values())
    zuwendung = s.get("zuwendung") if isinstance(s.get("zuwendung"), (int, float)) else 0
    mindest = (VN.stand() or {}).get("einstellungen", {}).get("mindestanteil", VN.DEFAULT_MINDESTANTEIL)
    scale = max(total, zuwendung)
    if scale <= 0:
        return None
    parts, x = [], 0.0
    for key, label, color in CHART_PARTS:
        w = 100 * values[key] / scale
        parts.append({"label": label, "color": color, "value": values[key], "x": x, "w": w,
                      "share": values[key] / total if total else 0})
        x += w
    marks = []
    if zuwendung:
        marks.append({"x": 100 * zuwendung / scale, "label": f"Zuwendung {_eur(zuwendung)}"})
        marks.append({"x": 100 * zuwendung * mindest / scale,
                      "label": f"Mindestanteil Ausbildung + Übung: {mindest * 100:g} % = {_eur(zuwendung * mindest)}"})
    for m in marks:  # keep the labels inside the chart
        m["shift"] = "-100%" if m["x"] > 75 else "0" if m["x"] < 25 else "-50%"
    return {"parts": parts, "marks": marks, "total": total}


@app.get("/verwendungsnachweis")
def vn_view(request: Request):
    return _vn_page(request)


def _vn_page(request: Request):
    info = VN.basis_info()
    rows = VN.entries(info["jahr"] if info else None)
    st = VN.stand()
    basis = VN.basis_rows() if info else []
    final = [e for e in rows if e["status"] == VN.FINAL]
    pairs, proposed = VN.pairing(final, basis) if info else ({}, set())
    bmap = {b["row"]: b for b in basis}
    ctx = {"status": _status(), "info": info, "rows": rows, "stand": st, "final": VN.FINAL,
           "settings": VN.settings(), "chart": _vn_chart(st["summary"]) if st else None,
           "outdated": st is not None and VN.is_outdated(st, info, rows),
           "written": {w["id"]: w["row"] for w in (st or {}).get("written", [])},
           "replaced": {w["id"]: w["row"] for w in (st or {}).get("replaced", [])},
           "basis": basis, "pairs": pairs, "proposed": proposed,
           "paired": {jid: bmap[r] for jid, r in pairs.items()},
           "diffs": {e["id"]: VN.differences(e, bmap[pairs[e["id"]]]) for e in final if e["id"] in pairs},
           "only_basis": [b for b in basis if b["row"] not in set(pairs.values())],
           "duplicates": VN.duplicates(final),
           "raumkosten_eigen": RK.saved() is not None}
    return templates.TemplateResponse(request, "verwendungsnachweis.html", ctx)


@app.get("/hilfe")
def help_view(request: Request):
    return templates.TemplateResponse(request, "hilfe.html", {"status": _status()})


@app.get("/raumkosten")
def rk_view(request: Request):
    return _rk_page(request)


def _rk_page(request: Request, rk_form: Any = None, rk_error: str | None = None):
    """Raum- und Verwaltungskosten: the Raumkosten sheet of the Verwendungsnachweis, editable."""
    info = VN.basis_info()
    st = VN.stand()
    raeume = RK.current() if info else None
    kosten = (st or {}).get("raumkosten_kosten") or {}
    ctx = {"status": _status(), "info": info, "stand": st, "rk_error": rk_error,
           "outdated": st is not None and VN.is_outdated(st, info, VN.entries(info["jahr"] if info else None)),
           "raumkosten": RK.form_view(raeume, kosten) if raeume else None,
           "raumkosten_eigen": RK.saved() is not None, "rk_nutzung": RK.NUTZUNG, "rk_besitz": RK.BESITZ,
           "anteile": RK.totals(raeume, kosten) if raeume and kosten else None}
    if rk_form is not None:  # input error: show what was typed, with the message
        ctx["raumkosten"] = RK.raw_view(rk_form)
    return templates.TemplateResponse(request, "raumkosten.html", ctx)


@app.post("/raumkosten")
async def rk_save(request: Request):
    """Save the Raumkosten edited in the app and recalculate (so the amounts are current)."""
    if not C.VN_BASIS.exists():
        raise HTTPException(409, "Erst den Verwendungsnachweis hochladen")
    form = await request.form()
    try:
        RK.save(RK.from_form(form))
    except ValueError as e:
        response = await run_in_threadpool(_rk_page, request, form, str(e))
        response.status_code = 400
        return response
    await run_in_threadpool(_vn_calculate)
    return RedirectResponse("/raumkosten", 303)


@app.post("/raumkosten/zuruecksetzen")
def rk_reset():
    RK.reset()
    if C.VN_BASIS.exists():
        _vn_calculate()
    return RedirectResponse("/raumkosten", 303)


@app.post("/verwendungsnachweis/basis")
async def vn_basis(file: UploadFile):
    if Path(file.filename or "").suffix.lower() != ".xlsx":
        raise HTTPException(400, "Bitte den Verwendungsnachweis als .xlsx hochladen")
    tmp = C.VN_DIR / ".upload-basis.xlsx"
    with tmp.open("wb") as out:
        shutil.copyfileobj(file.file, out)
    try:
        VN.check_basis(tmp)
    except Exception as e:
        tmp.unlink(missing_ok=True)
        raise HTTPException(400, f"Datei passt nicht: {e}")
    os.replace(tmp, C.VN_BASIS)
    RK.reset()  # the new file is the new starting point for the Raumkosten
    return RedirectResponse("/verwendungsnachweis", 303)


@app.post("/verwendungsnachweis/berechnen")
def vn_calculate():
    _vn_calculate()
    return RedirectResponse("/verwendungsnachweis", 303)


def _vn_calculate() -> None:
    try:
        VN.calculate()
    except FileNotFoundError:
        raise HTTPException(409, "Erst den Verwendungsnachweis hochladen")
    except (ValueError, RuntimeError) as e:
        raise HTTPException(400, str(e))


def _number(text: Any) -> float | None:
    t = str(text or "").strip().replace("€", "").replace("%", "").replace(" ", "")
    if not t:
        return None
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    try:
        return float(t)
    except ValueError:
        raise HTTPException(400, f"Keine Zahl: {text}")


@app.post("/verwendungsnachweis/zuordnung")
async def vn_pairing(request: Request):
    """Which hand-typed Kosten row each Vorgang replaces ("neu" = an extra row)."""
    form = await request.form()
    wahl: dict[str, Any] = {}
    for key, value in form.items():
        if key.startswith("z:"):
            v = str(value)
            wahl[key[2:]] = int(v) if v.isdigit() else VN.NEU
    try:
        VN.save_choices(wahl)
    except FileNotFoundError:
        raise HTTPException(409, "Erst den Verwendungsnachweis hochladen")
    except ValueError as e:
        raise HTTPException(400, str(e))
    _vn_calculate()
    return RedirectResponse("/verwendungsnachweis#abgleich", 303)


@app.post("/verwendungsnachweis/einstellungen")
async def vn_settings(request: Request):
    form = await request.form()
    anteil = _number(form.get("mindestanteil"))
    try:
        VN.save_settings(_number(form.get("zuwendung")),
                         VN.DEFAULT_MINDESTANTEIL if anteil is None else anteil / 100)
    except ValueError as e:
        raise HTTPException(400, str(e))
    return RedirectResponse("/verwendungsnachweis", 303)


@app.get("/verwendungsnachweis/download")
def vn_download():
    st = VN.stand()
    if not st or not (C.AUSGANG / st["file"]).exists():
        raise HTTPException(404, "Noch nicht berechnet")
    return FileResponse(C.AUSGANG / st["file"], filename=st["file"],
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
