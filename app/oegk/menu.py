"""Seitenmenü. Neue Berechnungen hier als weiteren Abschnitt bzw. Eintrag ergänzen –
das Menü erscheint automatisch auf allen Seiten."""
from __future__ import annotations

from . import store
from .parser import TYPES


def menue() -> list[dict]:
    listen = []
    for key in store.listen():
        typ, _, konto = key.partition("/")
        titel = TYPES[typ]["titel"] + (f" {konto}" if konto and konto != "-" else "")
        listen.append({"label": titel, "href": f"/#liste-{typ}-{konto}", "icon": "▤"})
    return [
        {"titel": "Aufrollungsrechner", "eintraege": [
            {"label": "Belege importieren", "href": "/#import", "icon": "⇪"},
            {"label": "Dienstnehmer auswählen", "href": "/auswahl", "icon": "☑"},
            {"label": "Leere Felder prüfen", "href": "/#felder", "icon": "⚠"},
            {"label": "Kontrollrechnung", "href": "/#kontrolle", "icon": "✔"},
            {"label": "Auswertungen & Export", "href": "/#auswertungen", "icon": "⬇"},
        ]},
        {"titel": "Listen", "eintraege": listen or [{"label": "noch keine Listen", "href": None, "icon": "–"}]},
        {"titel": "Weitere Berechnungen", "eintraege": [
            {"label": "folgen …", "href": None, "icon": "＋"},
        ]},
        {"titel": "Verwaltung", "eintraege": [
            {"label": "Neue Abrechnung", "href": "#neu", "icon": "＋", "id": "menuNeu"},
            {"label": "Frühere Abrechnungen", "href": "/abrechnungen", "icon": "🗄"},
            {"label": "Update", "href": "/update", "icon": "⟳"},
        ]},
    ]
