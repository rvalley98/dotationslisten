"""Deleting Vorgänge (into the Papierkorb) and the Abrechnungsjahr switch."""
import json


def _client(monkeypatch):
    monkeypatch.setenv("WORKER", "0")
    from fastapi.testclient import TestClient

    from app import main
    return TestClient(main.app)


def _vorgang(client, beginn, thema):
    from app import jobs as J
    r = client.post("/neu", data={"s:abrechnung": "1"}, follow_redirects=False)
    jid = r.headers["location"].split("/")[2]
    J.update(jid, lambda j: j["data"].setdefault("abrechnung", {}).setdefault("fields", {}).update(beginn_datum=beginn, thema=thema))
    return jid


def test_delete_moves_vorgang_and_excel_to_trash(data_dir, monkeypatch):
    from app import config as C
    from app import intake
    from app import jobs as J
    with _client(monkeypatch) as client:
        a = _vorgang(client, "02.01.2026", "Erste")
        b = _vorgang(client, "03.01.2026", "Zweite")
        c = _vorgang(client, "04.01.2026", "Dritte")
        (C.AUSGANG / "a.xlsx").write_bytes(b"x")
        J.update(a, lambda j: j.update(export={"file": "a.xlsx", "at": "x"}, source_hash="h1"))
        (C.ARCHIV / "index.json").write_text(json.dumps({"h1": "2026-01/scan.pdf", "h2": "x.pdf"}))

        client.post(f"/vorgang/{a}/loeschen", data={})  # not confirmed: stays
        assert J.load(a)
        r = client.post(f"/vorgang/{a}/loeschen", data={"sicher": "1"}, follow_redirects=False)
        assert "Papierkorb" in __import__("urllib.parse").parse.unquote(r.headers["location"])
        trashed = next(C.PAPIERKORB.iterdir())
        assert (trashed / "job.json").exists() and (trashed / "a.xlsx").exists() and not (C.AUSGANG / "a.xlsx").exists()
        assert intake._index() == {"h2": "x.pdf"}  # the scan may be read in again

        client.post("/vorgaenge/loeschen", data={"auswahl": [b, c]})  # not confirmed
        assert len(J.all_jobs()) == 2
        client.post("/vorgaenge/loeschen", data={"auswahl": [b], "sicher": "1"})
        assert [j["id"] for j in J.all_jobs()] == [c]
        assert "Dritte" in client.get("/").text


def test_year_switch_filters_overview_and_signatures(data_dir, monkeypatch):
    with _client(monkeypatch) as client:
        _vorgang(client, "02.01.2025", "Altes Jahr")
        _vorgang(client, "02.01.2026", "Neues Jahr")
        _vorgang(client, "", "Ohne Datum")
        text = client.get("/").text
        assert "Altes Jahr" in text and "Neues Jahr" in text and '<option >2025</option>' in text.replace("<option>", "<option >")
        r = client.get("/jahr?wert=2026&zurueck=/", follow_redirects=False)
        assert r.headers["location"] == "/"
        text = client.get("/").text
        assert "Neues Jahr" in text and "Ohne Datum" in text and "Altes Jahr" not in text
        assert "Vorgänge 2026" in text and "<option selected>2026</option>" in text
        assert "Fehlende Unterschriften 2026" in client.get("/unterschriften").text
        client.get("/jahr?wert=&zurueck=/")
        assert "Altes Jahr" in client.get("/").text
        assert client.get("/jahr?wert=2025&zurueck=//evil.example", follow_redirects=False).headers["location"] == "/"
