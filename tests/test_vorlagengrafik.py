"""Logo in the page header and text boxes of the template survive the export (openpyxl drops both)."""
import zipfile

import openpyxl
import pytest
from PIL import Image

from app import vorlagengrafik as G
from tests.conftest import DATA

LOGO = {"blaetter": {"Abrechnungsbogen": {"kopf": "&R&G", "breite": 113.25, "hoehe": 18.75}}, "bild": "kopfzeile.png"}


def _png(tmp_path):
    p = tmp_path / "logo.png"
    Image.new("RGB", (60, 10), "red").save(p)
    return p.read_bytes()


def _workbook(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = "Abrechnungsbogen"
    wb.create_sheet("Teilnehmerliste")
    wb["Abrechnungsbogen"]["A1"] = "x"
    wb["Abrechnungsbogen"].oddFooter.left.text = "Fuß"
    path = tmp_path / "out.xlsx"
    wb.save(path)
    return path


def test_header_picture_is_written_and_read_back(tmp_path):
    path = _workbook(tmp_path)
    info = {**LOGO, "daten": _png(tmp_path)}
    assert G.apply(path, info, template=tmp_path / "keine.xlsx")
    assert not G.apply(path, info, template=tmp_path / "keine.xlsx")  # already there: unchanged
    with zipfile.ZipFile(path) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        assert "<oddHeader>&amp;R&amp;G</oddHeader>" in sheet and "<legacyDrawingHF" in sheet
        assert sheet.index("<headerFooter") < sheet.index("<legacyDrawingHF")
        assert "legacyDrawingHF" not in z.read("xl/worksheets/sheet2.xml").decode()
        assert 'Extension="png"' in z.read("[Content_Types].xml").decode()
        assert 'id="RH"' in z.read("xl/drawings/vmlDrawingHF1.vml").decode()
    openpyxl.load_workbook(path)  # still a valid workbook
    found, picture, ext = G.from_xlsx(path)
    assert found == {"blaetter": LOGO["blaetter"]} and picture == info["daten"] and ext == "png"


def test_nothing_stored_nothing_done(tmp_path, monkeypatch):
    monkeypatch.setattr(G.C, "VORLAGE_DIR", tmp_path)
    monkeypatch.setattr(G.C, "VORLAGE", tmp_path / "vorlage.xlsx")
    assert G.load() is None
    assert not G.apply(_workbook(tmp_path))


def test_text_boxes_of_the_template_come_back(tmp_path, template_xlsx):
    wb = openpyxl.load_workbook(template_xlsx)
    path = tmp_path / "out.xlsx"
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        assert "<drawing" not in z.read("xl/worksheets/sheet1.xml").decode()  # openpyxl dropped it
    assert G.apply(path, info={}, template=template_xlsx)
    with zipfile.ZipFile(path) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        assert "<drawing " in sheet and sheet.index("<drawing ") < sheet.index("<legacyDrawing ")
        drawing = next(n for n in z.namelist() if n.startswith("xl/drawings/vorlage"))
        assert "Veranstaltungsart" in z.read(drawing).decode()
        assert f'PartName="/{drawing}"' in z.read("[Content_Types].xml").decode()
    openpyxl.load_workbook(path)


def test_logo_from_the_original_xls(tmp_path):
    xls = DATA / "vorlage" / "vorlage-original.xls"
    if not xls.exists():
        pytest.skip("Original-Vorlage fehlt (data/vorlage/vorlage-original.xls)")
    info = G.extract(xls, tmp_path)
    assert info["blaetter"]["Abrechnungsbogen"] == {"kopf": "&R&G", "breite": 113.25, "hoehe": 18.75}
    assert Image.open(tmp_path / info["bild"]).size[0] > 100
