"""Seitenmenü. Neue Berechnungen hier als weiteren Abschnitt bzw. Eintrag ergänzen –
das Menü erscheint automatisch auf allen Seiten."""
from __future__ import annotations

from . import auth, store
from .parser import TYPES


def menue(user: dict | None = None) -> list[dict]:
    listen = []
    for key in store.listen():
        typ, _, konto = key.partition("/")
        titel = TYPES[typ]["titel"] + (f" {konto}" if konto and konto != "-" else "")
        listen.append({"label": titel, "href": f"/#liste-{typ}-{konto}", "icon": "▤"})
    abschnitte = [
        {"titel": "Aufrollungsrechner", "recht": "aufrollung", "eintraege": [
            {"label": "Belege importieren", "href": "/#import", "icon": "⇪"},
            {"label": "Dienstnehmer auswählen", "href": "/auswahl", "icon": "☑"},
            {"label": "Leere Felder prüfen", "href": "/#felder", "icon": "⚠"},
            {"label": "Kontrollrechnung", "href": "/#kontrolle", "icon": "✔"},
            {"label": "Übersicht (alle Bereiche)", "href": "/#uebersicht", "icon": "☰"},
            {"label": "Auswertungen & Export", "href": "/#auswertungen", "icon": "⬇"},
        ]},
        {"titel": "Listen", "recht": "aufrollung", "eintraege": listen or [{"label": "noch keine Listen", "href": None, "icon": "–"}]},
        {"titel": "Weitere Berechnungen", "eintraege": [
            {"label": "Kostenstellenliste", "href": "/kostenstellen", "icon": "▦", "recht": "kostenstellen"},
            {"label": "Kostenstellenliste WB", "href": "/kostenstellen-wb", "icon": "▦", "recht": "kostenstellen_wb"},
            {"label": "Kostenstellenliste - Jährlich", "href": "/kostenstellen-jahr", "icon": "▦", "recht": "kostenstellen_jahr"},
        ]},
        {"titel": "Verwaltung", "eintraege": [
            {"label": "Neue Abrechnung", "href": "#neu", "icon": "＋", "id": "menuNeu", "recht": "abschliessen"},
            {"label": "Frühere Abrechnungen", "href": "/abrechnungen", "icon": "🗄", "recht": "archiv"},
            {"label": "Benutzerverwaltung", "href": "/benutzer", "icon": "👥", "recht": "admin"},
            {"label": "Update", "href": "/update", "icon": "⟳", "recht": "update"},
            {"label": "Mein Konto", "href": "/konto", "icon": "👤"},
        ]},
    ]
    # nur anzeigen, wofür der Benutzer Rechte hat
    out = []
    for a in abschnitte:
        if a.get("recht") and not auth.darf(user, a["recht"]):
            continue
        ein = [e for e in a["eintraege"] if not e.get("recht") or auth.darf(user, e["recht"])]
        if ein:
            out.append(dict(a, eintraege=ein))
    return out
