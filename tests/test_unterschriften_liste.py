"""Signatures per row on the Teilnehmerliste: detection on a drawn page, the summary, the review form."""
from PIL import Image, ImageDraw

from app import rules
from app import signatures as S

W, H = 1653, 2339
TOP, STEP = 632, 75
COLS = [195, 255, 548, 932, 1243, 1595]  # Nr | Name | Vorname | Wohnort | Unterschrift


def page(signed_rows, names=8, angle=0.0):
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)
    for y in range(TOP, TOP + 21 * STEP, 2):  # dotted grey shading of the printed table
        for x in range(COLS[0], COLS[-1], 3):
            d.point((x + (y // 2) % 3, y), fill=(90, 90, 90))
    d.rectangle((COLS[0], TOP, COLS[-1], TOP + 21 * STEP), outline="black", width=3)
    for i in range(1, 21):
        d.line((COLS[0], TOP + i * STEP, COLS[-1], TOP + i * STEP), fill=(110, 110, 110), width=2)
    for x in COLS[1:-1]:
        d.line((x, TOP, x, TOP + 21 * STEP), fill=(110, 110, 110), width=2)
    d.text((COLS[4] + 20, TOP + 25), "Unterschrift", fill="black")
    d.line((COLS[0], 175, COLS[-1], 175), fill="black", width=3)  # box above the table
    for r in range(1, names + 1):
        y = TOP + r * STEP + STEP // 2
        d.line((COLS[1] + 20, y, COLS[1] + 200, y + 8), fill=(30, 30, 160), width=4)  # a name
        if r in signed_rows:
            pts = [(COLS[4] + 30 + k * 18, y + (12 if k % 2 else -14)) for k in range(14)]
            d.line(pts, fill=(30, 30, 160), width=4)
    # a stroke of row 3's signature hanging down into row 4 must not count for row 4
    d.line((COLS[4] + 120, TOP + 3 * STEP + 40, COLS[4] + 124, TOP + 4 * STEP + 40), fill=(30, 30, 160), width=4)
    d.text((COLS[4], TOP + 21 * STEP + 40), "DLRG Westfalen - Fachbereich KatS", fill="black")
    return im.rotate(angle, resample=Image.BICUBIC, fillcolor="white") if angle else im


def _signed(im):
    res = S.list_signed(im)
    return res and [i + 1 for i, v in enumerate(res) if v]


def test_rows_signed_found():
    assert _signed(page({1, 2, 3, 7})) == [1, 2, 3, 7]


def test_slightly_skewed_scan():
    assert _signed(page({2, 5}, angle=0.8)) == [2, 5]
    assert _signed(page({2, 5}, angle=-0.8)) == [2, 5]


def test_lower_resolution_scan():
    im = page({2, 5})
    assert _signed(im.resize((im.width * 2 // 3, im.height * 2 // 3), Image.LANCZOS)) == [2, 5]


def test_not_a_list():
    assert S.list_signed(Image.new("RGB", (W, H), "white")) is None


def test_apply_to_recognised_rows():
    result = {"tables": {"teilnehmer": [{"name": "A"}, {"name": "B"}, {"name": "C"}]}}
    S.apply_list_signed(result, [True, False, True] + [False] * 17)
    assert [r["unterschrieben"] for r in result["tables"]["teilnehmer"]] == ["ja", "", "ja"]
    S.apply_list_signed(result, None)  # table not found: nothing ticked
    assert [r["unterschrieben"] for r in result["tables"]["teilnehmer"]] == ["", "", ""]


def test_summary_names_the_missing():
    data = {"teilnehmer": {"tables": {"teilnehmer": [
        {"name": "Frye", "vorname": "Lukas", "unterschrieben": "ja"},
        {"name": "Low", "vorname": "Thea", "unterschrieben": ""},
        {"name": "", "vorname": "", "wohnort": "Greven", "unterschrieben": ""},
    ]}}}
    assert rules.unterschriften_liste(data) == {"namen": 2, "unterschrieben": 1, "fehlen": ["Thea Low"],
                                              "fehlende": [{"name": "Low", "vorname": "Thea"}]}
    assert rules.unterschriften_liste({"teilnehmer": {"tables": {"teilnehmer": []}}}) is None
    imported = {"teilnehmer": {"tables": {"teilnehmer": [{"name": "Frye", "vorname": "Lukas"}]}}}
    assert rules.unterschriften_liste(imported) is None  # never recorded: no "0 von 1"


def test_review_form_ticks_and_shows_count(data_dir, monkeypatch):
    monkeypatch.setenv("WORKER", "0")
    from fastapi.testclient import TestClient

    from app import jobs as J
    from app import main
    with TestClient(main.app) as client:
        r = client.post("/neu", data={"s:abrechnung": "1", "s:teilnehmer": "1"}, follow_redirects=False)
        jid = r.headers["location"].split("/")[2]
        n = next(p["n"] for p in J.load(jid)["pages"] if p["sheet"] == "teilnehmer")
        client.post(f"/vorgang/{jid}/seite/{n}", data={
            "t:teilnehmer:0:name": "Frye", "t:teilnehmer:0:vorname": "Lukas", "t:teilnehmer:0:unterschrieben": "1",
            "t:teilnehmer:1:name": "Low", "t:teilnehmer:1:vorname": "Thea"})
        rows = J.load(jid)["data"]["teilnehmer"]["tables"]["teilnehmer"]
        assert [r["unterschrieben"] for r in rows] == ["ja", ""]
        text = client.get(f"/vorgang/{jid}/seite/{n}").text
        assert "1 von 2 unterschrieben" in text and "Fehlt noch: Thea Low" in text
        assert "1/2 unterschrieben" in client.get("/").text
        # ticking a signature after the export keeps the export current (nothing changes in Excel)
        J.update(jid, lambda j: j.__setitem__("export", {"at": "x", "file": "f.xlsx"}))
        client.post(f"/vorgang/{jid}/seite/{n}", data={
            "t:teilnehmer:0:name": "Frye", "t:teilnehmer:0:vorname": "Lukas", "t:teilnehmer:0:unterschrieben": "1",
            "t:teilnehmer:1:name": "Low", "t:teilnehmer:1:vorname": "Thea", "t:teilnehmer:1:unterschrieben": "1"})
        assert not J.load(jid)["export"].get("veraltet")
        client.post(f"/vorgang/{jid}/seite/{n}", data={"t:teilnehmer:0:name": "Frye"})
        assert J.load(jid)["export"].get("veraltet")


def test_old_vorgang_gets_ticks_from_its_scan(tmp_path, monkeypatch):
    from app import config as C
    from app import jobs as J
    from app import worker
    monkeypatch.setattr(C, "ARBEIT", tmp_path)
    jid = "20260101-000000-abcdef01-1"
    (tmp_path / jid / "pages").mkdir(parents=True)
    page({1, 3}).save(tmp_path / jid / "pages" / "002.png")
    names = [{"name": n, "vorname": "", "wohnort": ""} for n in ("A", "B", "C")]
    J.save({"id": jid, "created": "2026-01-01T00:00:00", "source": "x.pdf", "reviewed": ["teilnehmer"],
            "pages": [{"n": 2, "sheet": "teilnehmer", "image": "pages/002.png"}],
            "data": {"teilnehmer": {"fields": {}, "tables": {"teilnehmer": names}}}})
    assert worker.tick_signatures_once() == 1
    rows = J.load(jid)["data"]["teilnehmer"]["tables"]["teilnehmer"]
    assert [r["unterschrieben"] for r in rows] == ["ja", "", "ja"] and rows[0]["name"] == "A"
    assert worker.tick_signatures_once() == 0  # only once


def test_overview_sorts_and_lists_missing_signatures(data_dir, monkeypatch):
    monkeypatch.setenv("WORKER", "0")
    from fastapi.testclient import TestClient

    from app import jobs as J
    from app import main

    def vorgang(client, beginn, thema, people):
        r = client.post("/neu", data={"s:abrechnung": "1", "s:teilnehmer": "1"}, follow_redirects=False)
        jid = r.headers["location"].split("/")[2]
        n = next(p["n"] for p in J.load(jid)["pages"] if p["sheet"] == "teilnehmer")
        form = {}
        for i, (name, vorname, signed) in enumerate(people):
            form.update({f"t:teilnehmer:{i}:name": name, f"t:teilnehmer:{i}:vorname": vorname})
            if signed:
                form[f"t:teilnehmer:{i}:unterschrieben"] = "1"
        client.post(f"/vorgang/{jid}/seite/{n}", data=form)
        J.update(jid, lambda j: j["data"].setdefault("abrechnung", {}).setdefault("fields", {}).update(beginn_datum=beginn, thema=thema))
        return jid

    with TestClient(main.app) as client:
        vorgang(client, "14.03.2026", "Zweite", [("Frye", "Lukas", False), ("Low", "Thea", True)])
        vorgang(client, "02.01.2026", "Erste", [("Frye", "Lukas", False), ("Adler", "Ida", False)])
        vorgang(client, "", "Ohne Datum", [("Low", "Thea", True)])
        text = client.get("/?sort=beginn&dir=asc").text
        assert text.index("Erste") < text.index("Zweite") < text.index("Ohne Datum")
        text = client.get("/?sort=beginn&dir=desc").text
        assert text.index("Zweite") < text.index("Erste") < text.index("Ohne Datum")  # no date stays last
        assert client.get("/").text.index("Zweite") < client.get("/").text.index("Erste")  # choice remembered
        text = client.get("/?sort=thema&dir=asc").text
        assert text.index("Erste") < text.index("Ohne Datum") < text.index("Zweite")

        text = client.get("/unterschriften").text
        assert "2 Personen" in text and "3 fehlende Unterschriften" in text
        assert text.index("Adler") < text.index("Frye") and "Thea" not in text
        frye = text[text.index("Frye"):]
        assert frye.index("02.01.2026 Erste") < frye.index("14.03.2026 Zweite")
