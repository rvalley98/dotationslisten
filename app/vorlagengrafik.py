"""What openpyxl drops when it writes a workbook, put back from the template.

- The picture in the page header (the DLRG logo top right of every sheet). LibreOffice does not
  keep it either when it converts the .xls, so it is read once from the original template - logo,
  size and header text per sheet - and stored next to the template:

    vorlage/kopfzeile.json  {"bild": "kopfzeile.png", "blaetter": {"Abrechnungsbogen": {"kopf": "&R&G", "breite": 113.25, "hoehe": 18.75}}}
    vorlage/kopfzeile.png

- The text boxes on the sheets (hints such as "Die Veranstaltungsart darf nur Ausbildung oder
  Übung sein", "(je 12€)"): copied from the converted template (vorlage.xlsx).
"""

from __future__ import annotations

import json
import logging
import posixpath
import re
import struct
import zipfile
from html import escape
from pathlib import Path
from typing import Any

from . import config as C

log = logging.getLogger(__name__)

INFO = "kopfzeile.json"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_VML = R_NS + "/vmlDrawing"
REL_IMAGE = R_NS + "/image"
REL_ID = "rIdKopfzeile"
MIME = {"png": "image/png", "jpeg": "image/jpeg", "jpg": "image/jpeg"}


# --- reading an .xls (BIFF8 in an OLE compound file) ---------------------------------------------

def _ole_stream(data: bytes, name: str) -> bytes:
    """One stream of an OLE compound file (enough for the Workbook stream: no mini stream)."""
    if data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError("keine Excel-97-Datei")
    ssz = 1 << struct.unpack_from("<H", data, 30)[0]
    n_fat, dir_start = struct.unpack_from("<II", data, 44)[0], struct.unpack_from("<I", data, 48)[0]
    mini_cutoff = struct.unpack_from("<I", data, 56)[0]
    difat_start, n_difat = struct.unpack_from("<II", data, 68)
    sector = lambda i: data[512 + i * ssz: 512 + (i + 1) * ssz]  # noqa: E731
    fat_sectors = list(struct.unpack_from("<109I", data, 76))
    s = difat_start
    for _ in range(n_difat):
        entries = struct.unpack(f"<{ssz // 4}I", sector(s))
        fat_sectors += entries[:-1]
        s = entries[-1]
    fat: list[int] = []
    for s in fat_sectors[:n_fat]:
        fat += struct.unpack(f"<{ssz // 4}I", sector(s))

    def chain(start: int) -> bytes:
        out, s, seen = [], start, set()
        while s < 0xFFFFFFFA and s not in seen:
            seen.add(s)
            out.append(sector(s))
            s = fat[s]
        return b"".join(out)

    dirs = chain(dir_start)
    for off in range(0, len(dirs), 128):
        e = dirs[off:off + 128]
        n = struct.unpack_from("<H", e, 64)[0]
        if n >= 2 and e[:n - 2].decode("utf-16-le", "replace") == name:
            start, size = struct.unpack_from("<II", e, 116)
            if size < mini_cutoff:
                raise ValueError("Stream zu klein")
            return chain(start)[:size]
    raise ValueError(f"{name} fehlt")


def _xl_string(body: bytes) -> str:
    if len(body) < 3:
        return ""
    n, flags = struct.unpack_from("<H", body)[0], body[2]
    raw = body[3:3 + n * (2 if flags & 1 else 1)]
    return raw.decode("utf-16-le" if flags & 1 else "latin1")


def _picture(blob: bytes) -> tuple[bytes, str] | None:
    i = blob.find(b"\x89PNG\r\n\x1a\n")
    if i >= 0:
        e = blob.find(b"IEND", i)
        return (blob[i:e + 8], "png") if e > 0 else None
    i = blob.find(b"\xff\xd8\xff")
    if i >= 0:
        e = blob.rfind(b"\xff\xd9")
        return (blob[i:e + 2], "jpeg") if e > i else None
    return None


def from_xls(path: Path) -> tuple[dict[str, Any], bytes, str] | None:
    wb = _ole_stream(path.read_bytes(), "Workbook")
    names: dict[int, str] = {}
    pos, sheet, globals_ = 0, None, True
    group = b""  # the workbook's header/footer drawing group: holds the picture itself
    sheets: dict[str, dict[str, Any]] = {}
    in_view = False
    while pos + 4 <= len(wb):
        rt, ln = struct.unpack_from("<HH", wb, pos)
        body = wb[pos + 4:pos + 4 + ln]
        if rt == 0x0085:  # BoundSheet8: stream position -> name
            names[struct.unpack_from("<I", body)[0]] = _xl_string(body[6:7] + b"\x00" + body[7:])
        elif rt == 0x0809 and struct.unpack_from("<H", body, 2)[0] == 0x0010:  # BOF of a worksheet
            sheet, in_view, globals_ = names.get(pos), False, False
        elif rt == 0x01AA:  # UserSViewBegin: headers of custom views follow, not the sheet's own
            in_view = True
        elif rt == 0x01AB:
            in_view = False
        elif rt == 0x0014 and sheet and not in_view and "kopf" not in sheets.get(sheet, {}):
            sheets.setdefault(sheet, {})["kopf"] = _xl_string(body)
        elif rt == 0x0866:  # HFPicture
            if globals_:
                group += body[14:]
            elif sheet and not in_view:
                i = body.find(b"\x10\xf0\x08\x00\x00\x00")  # OfficeArtClientAnchorHF: width, height in px
                if i >= 0 and "breite" not in sheets.get(sheet, {}):
                    w, h = struct.unpack_from("<II", body, i + 6)
                    sheets.setdefault(sheet, {}).update(breite=w * 0.75, hoehe=h * 0.75)  # 96 dpi -> pt
        pos += 4 + ln
    pic = _picture(group)
    sheets = {k: v for k, v in sheets.items() if "&G" in v.get("kopf", "") and v.get("breite")}
    if not pic or not sheets:
        return None
    return {"blaetter": sheets}, pic[0], pic[1]


# --- reading an .xlsx ---------------------------------------------------------------------------

def _resolve(base: str, target: str) -> str:
    return target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(base), target))


def _rels(z: zipfile.ZipFile, part: str) -> dict[str, tuple[str, str]]:
    path = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    if path not in z.namelist():
        return {}
    xml = z.read(path).decode("utf-8")
    out = {}
    for m in re.finditer(r"<Relationship\b([^>]*)/?>", xml):
        a = dict(re.findall(r'(\w+)="([^"]*)"', m[1]))
        out[a.get("Id", "")] = (a.get("Type", ""), _resolve(part, a.get("Target", "")))
    return out


def _sheet_parts(z: zipfile.ZipFile) -> dict[str, str]:
    """Sheet name -> path of its XML part."""
    wb = z.read("xl/workbook.xml").decode("utf-8")
    rels = _rels(z, "xl/workbook.xml")
    out = {}
    for m in re.finditer(r"<sheet\b([^>]*)/?>", wb):
        name = re.search(r'\bname="([^"]*)"', m[1])
        rid = re.search(r'\br:id="([^"]*)"', m[1]) or re.search(r'\bid="([^"]*)"', m[1])
        if name and rid and rid[1] in rels:
            out[_unescape(name[1])] = rels[rid[1]][1]
    return out


def _unescape(s: str) -> str:
    return s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&")


def from_xlsx(path: Path) -> tuple[dict[str, Any], bytes, str] | None:
    sheets: dict[str, dict[str, Any]] = {}
    pic: tuple[bytes, str] | None = None
    with zipfile.ZipFile(path) as z:
        for name, part in _sheet_parts(z).items():
            xml = z.read(part).decode("utf-8")
            m = re.search(r'<legacyDrawingHF\b[^>]*\br:id="([^"]*)"', xml)
            head = re.search(r"<oddHeader>(.*?)</oddHeader>", xml, re.S)
            if not m or not head or "&amp;G" not in head[1]:
                continue
            rel = _rels(z, part).get(m[1])
            if not rel:
                continue
            vml = z.read(rel[1]).decode("utf-8", "replace")
            style = re.search(r"""<v:shape\b[^>]*\bstyle=['"]([^'"]*)""", vml)
            size = dict(re.findall(r"(width|height):\s*([\d.]+)pt", style[1] if style else ""))
            img = re.search(r"""<v:imagedata\b[^>]*\bo:relid=['"]([^'"]*)""", vml)
            if not size.get("width") or not img:
                continue
            target = _rels(z, rel[1]).get(img[1])
            if target and pic is None:
                ext = target[1].rsplit(".", 1)[-1].lower()
                if ext in MIME:
                    pic = (z.read(target[1]), ext)
            sheets[name] = {"kopf": _unescape(head[1]), "breite": float(size["width"]), "hoehe": float(size.get("height") or 0)}
    if not pic or not sheets:
        return None
    return {"blaetter": sheets}, pic[0], pic[1]


# --- stored next to the template ----------------------------------------------------------------

def extract(src: Path, dest_dir: Path | None = None) -> dict[str, Any] | None:
    """Read the header picture of a template and keep it in the template folder. Never fails:
    a template without one (or one that cannot be read) just gets none."""
    dest = dest_dir or C.VORLAGE_DIR
    try:
        found = from_xls(src) if src.suffix.lower() == ".xls" else from_xlsx(src)
    except Exception:  # noqa: BLE001 - a header picture is never worth a failed setup
        log.exception("Kopfzeilen-Logo nicht lesbar: %s", src)
        found = None
    info: dict[str, Any] = {"blaetter": {}}
    if found:
        info, picture, ext = found
        info["bild"] = f"kopfzeile.{ext}"
        (dest / info["bild"]).write_bytes(picture)
    (dest / INFO).write_text(json.dumps(info, ensure_ascii=False, indent=1), "utf-8")
    return info if found else None


def load() -> dict[str, Any] | None:
    """The stored header picture; read once from the original template of an older setup."""
    path = C.VORLAGE_DIR / INFO
    if not path.exists():
        original = next((p for p in sorted(C.VORLAGE_DIR.glob("vorlage-original.*"))), None)
        src = original or (C.VORLAGE if C.VORLAGE.exists() else None)
        if src is None:
            return None
        extract(src)
    try:
        info = json.loads(path.read_text("utf-8"))
    except (OSError, ValueError):
        return None
    if not info.get("blaetter") or not (C.VORLAGE_DIR / info.get("bild", "-")).exists():
        return None
    info["daten"] = (C.VORLAGE_DIR / info["bild"]).read_bytes()
    return info


# --- writing it into a workbook -----------------------------------------------------------------

VML = """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
 <o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="{idmap}"/></o:shapelayout>
 <v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">
  <v:stroke joinstyle="miter"/>
  <v:formulas>
   <v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/>
   <v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/>
   <v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/>
  </v:formulas>
  <v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>
  <o:lock v:ext="edit" aspectratio="t"/>
 </v:shapetype>
{shapes}</xml>"""
SHAPE = """ <v:shape id="{pos}H" o:spid="_x0000_s{spid}" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;width:{w}pt;height:{h}pt;z-index:{z}">
  <v:imagedata o:relid="rId1" o:title="Logo"/>
  <o:lock v:ext="edit" rotation="t"/>
 </v:shape>
"""
# elements that come after <headerFooter> resp. after <legacyDrawingHF> in a worksheet
AFTER_HF = ("rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
            "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems",
            "tableParts", "extLst")
AFTER_LDHF = ("drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst")


def _insert_before(xml: str, names: tuple[str, ...], text: str) -> str:
    hits = [m.start() for n in names if (m := re.search(rf"<{n}[\s/>]", xml))]
    at = min(hits) if hits else xml.rindex("</worksheet>")
    return xml[:at] + text + xml[at:]


def _header_xml(xml: str, header: str) -> str:
    value = f"<oddHeader>{escape(header, quote=False)}</oddHeader>"
    pat = re.compile(r"<oddHeader\s*/>|<oddHeader>.*?</oddHeader>", re.S)
    if re.search(r"<headerFooter\b[^>]*/>", xml):
        return re.sub(r"<headerFooter\b([^>]*)/>", lambda m: f"<headerFooter{m[1]}>{value}</headerFooter>", xml, count=1)
    if "<headerFooter" in xml:
        if pat.search(xml):
            return pat.sub(lambda m: value, xml, count=1)
        return re.sub(r"(<headerFooter\b[^>]*>)", lambda m: m[1] + value, xml, count=1)
    return _insert_before(xml, AFTER_HF, f"<headerFooter>{value}</headerFooter>")


REL_DRAWING = R_NS + "/drawing"
CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"
AFTER_DRAWING = ("legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls",
                 "webPublishItems", "tableParts", "extLst")


def _rels_xml(rels: str) -> bytes:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f"{rels}</Relationships>").encode("utf-8")


def _add_rel(files: dict[str, bytes], part: str, rel: str) -> None:
    path = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    if path in files:
        files[path] = files[path].decode("utf-8").replace("</Relationships>", rel + "</Relationships>").encode("utf-8")
    else:
        files[path] = _rels_xml(rel)


def _template_drawings(template: Path) -> tuple[dict[str, list[tuple[str, bytes]]], dict[str, dict[str, tuple[str, str]]]]:
    """Sheet name -> the files of its drawing in the template: [(path, data), ...], drawing first;
    and sheet name -> the drawing's relations."""
    out: dict[str, list[tuple[str, bytes]]] = {}
    out_rels: dict[str, dict[str, tuple[str, str]]] = {}
    with zipfile.ZipFile(template) as z:
        names = set(z.namelist())
        for name, part in _sheet_parts(z).items():
            m = re.search(r'<drawing\b[^>]*\br:id="([^"]*)"', z.read(part).decode("utf-8"))
            rel = _rels(z, part).get(m[1]) if m else None
            if not rel or rel[1] not in names:
                continue
            files = [(rel[1], z.read(rel[1]))]
            out_rels[name] = _rels(z, rel[1])
            files += [(t, z.read(t)) for _, t in out_rels[name].values() if t in names]
            out[name] = files
    return out, out_rels


def apply(xlsx: Path, info: dict[str, Any] | None = None, template: Path | None = None) -> bool:
    """Put header picture and text boxes of the template back into a workbook (in place).
    A sheet that already has them is left alone."""
    info = info if info is not None else load()
    template = template if template is not None else C.VORLAGE
    drawings, drawings_rels = _template_drawings(template) if template.exists() else ({}, {})
    if not info and not drawings:
        return False
    with zipfile.ZipFile(xlsx) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
        parts = _sheet_parts(z)
    files = {i.filename: data for i, data in items}
    order = [i.filename for i, _ in items]
    ct = files["[Content_Types].xml"].decode("utf-8")
    defaults: dict[str, str] = {}
    changed = False
    for n, (name, part) in enumerate(parts.items(), start=1):
        if part not in files:
            continue
        xml = files[part].decode("utf-8")
        before = xml
        spec = (info or {}).get("blaetter", {}).get(name)
        if spec and "<legacyDrawingHF" not in xml:
            xml = _header_xml(xml, spec["kopf"])
            xml = _insert_before(xml, AFTER_LDHF, f'<legacyDrawingHF xmlns:r="{R_NS}" r:id="{REL_ID}"/>')
            # positions with a picture: &L / &C / &R section that contains &G
            shapes, idmap = "", 900 + n
            for z_, (pos, sect) in enumerate(re.findall(r"&([LCR])((?:(?!&[LCR]).)*)", spec["kopf"]), start=1):
                if "&G" in sect:
                    shapes += SHAPE.format(pos=pos, spid=idmap * 1024 + z_, w=spec["breite"], h=spec["hoehe"], z=z_)
            if not shapes:  # "&G" without a section code: Excel puts it in the centre
                shapes = SHAPE.format(pos="C", spid=idmap * 1024 + 1, w=spec["breite"], h=spec["hoehe"], z=1)
            ext = info["bild"].rsplit(".", 1)[-1].lower()
            media = f"xl/media/kopfzeile.{ext}"
            files[media] = info["daten"]
            defaults[ext] = MIME[ext]
            defaults["vml"] = "application/vnd.openxmlformats-officedocument.vmlDrawing"
            vml = f"xl/drawings/vmlDrawingHF{n}.vml"
            files[vml] = VML.format(idmap=idmap, shapes=shapes).encode("utf-8")
            files[f"xl/drawings/_rels/vmlDrawingHF{n}.vml.rels"] = _rels_xml(
                f'<Relationship Id="rId1" Type="{REL_IMAGE}" Target="/{media}"/>')
            _add_rel(files, part, f'<Relationship Id="{REL_ID}" Type="{REL_VML}" Target="/{vml}"/>')
        if name in drawings and not re.search(r"<drawing[\s/>]", xml):
            (src, data), *extra = drawings[name]
            target = f"xl/drawings/vorlage{n}.xml"
            files[target] = data
            ct = ct.replace("</Types>", f'<Override PartName="/{target}" ContentType="{CT_DRAWING}"/></Types>')
            renamed: dict[str, str] = {}
            for path, blob in extra:
                if not path.endswith(".rels"):  # pictures inside a text box etc.
                    renamed[path] = f"xl/media/vorlage{n}_{posixpath.basename(path)}"
                    files[renamed[path]] = blob
                    e = path.rsplit(".", 1)[-1].lower()
                    defaults.setdefault(e, MIME.get(e, "application/octet-stream"))
            if renamed:
                rels = "".join(f'<Relationship Id="{rid}" Type="{typ}" Target="/{renamed[t]}"/>'
                               for rid, (typ, t) in drawings_rels[name].items() if t in renamed)
                files[f"xl/drawings/_rels/vorlage{n}.xml.rels"] = _rels_xml(rels)
            xml = _insert_before(xml, AFTER_DRAWING, f'<drawing xmlns:r="{R_NS}" r:id="rIdVorlageZeichnung"/>')
            _add_rel(files, part, f'<Relationship Id="rIdVorlageZeichnung" Type="{REL_DRAWING}" Target="/{target}"/>')
        if xml != before:
            files[part] = xml.encode("utf-8")
            changed = True
    if not changed:
        return False
    for e, mime in defaults.items():
        if not re.search(rf'<Default\b[^>]*Extension="{e}"', ct, re.I):
            ct = ct.replace("</Types>", f'<Default Extension="{e}" ContentType="{mime}"/></Types>')
    files["[Content_Types].xml"] = ct.encode("utf-8")
    tmp = xlsx.with_name(xlsx.name + ".grafik")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for name in order + [k for k in files if k not in set(order)]:
            out.writestr(name, files[name])
    tmp.replace(xlsx)
    return True
