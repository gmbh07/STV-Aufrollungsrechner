"""Vergleich zweier Versionen derselben ÖGK-Abrechnung (alt vs. neu)."""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from typing import Optional

from .parser import TYPES, Abrechnung, Row


def norm_name(n: str) -> str:
    n = unicodedata.normalize("NFKD", n).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z]", "", n)


def fmt(v: Optional[float]) -> str:
    """Deutsches Zahlenformat 1.234,56"""
    if v is None:
        return ""
    if abs(v) < 0.005:
        v = 0.0          # kein „-0,00“
    s = f"{v:,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


@dataclass
class DiffRow:
    dn: str
    name: str
    alt: dict      # col -> Wert
    neu: dict
    hinweis: str = ""

    def diff(self, col: str) -> float:
        return round(self.neu.get(col, 0.0) - self.alt.get(col, 0.0), 2)


@dataclass
class MonatsVergleich:
    monat: str
    alt: Abrechnung
    neu: Abrechnung
    zeilen: list[DiffRow] = field(default_factory=list)
    notizen: list[str] = field(default_factory=list)       # ohne Betragsauswirkung
    hinweise: list[str] = field(default_factory=list)      # Auffälligkeiten
    warnungen: list[str] = field(default_factory=list)     # Prüfungen fehlgeschlagen

    def summe(self, which: str, col: str) -> float:
        return round(sum(getattr(z, which).get(col, 0.0) for z in self.zeilen), 2)

    def summe_diff(self, col: str) -> float:
        return round(sum(z.diff(col) for z in self.zeilen), 2)

    @property
    def typ(self) -> str:
        return self.neu.typ

    @property
    def cols(self) -> list[str]:
        return self.neu.cols

    def liste(self, which: str, col: str) -> Optional[float]:
        return getattr(self, which).listensumme(self.monat).get(col)

    def kontroll_ok(self, col: str) -> Optional[bool]:
        a, n = self.liste("alt", col), self.liste("neu", col)
        if a is None or n is None:
            return None
        return abs(round(n - a, 2) - self.summe_diff(col)) < 0.011

    @property
    def geaendert(self) -> bool:
        return bool(self.zeilen)


def _vals(r: Row) -> dict:
    return {c: r.val(c) for c in r.werte}


def _rows_for(ab: Abrechnung, monat: str) -> list[Row]:
    return [r for r in ab.rows if r.monat == monat]


def vergleiche(alt: Abrechnung, neu: Abrechnung, monat: str) -> MonatsVergleich:
    if alt.typ != neu.typ:
        raise ValueError("Listen unterschiedlichen Typs können nicht verglichen werden.")
    mv = MonatsVergleich(monat=monat, alt=alt, neu=neu)
    a_rows = _rows_for(alt, monat)
    n_rows = _rows_for(neu, monat)

    a_by_dn = {r.dn: r for r in a_rows}
    n_by_dn = {r.dn: r for r in n_rows}
    nur_alt = [r for r in a_rows if r.dn not in n_by_dn]
    nur_neu = [r for r in n_rows if r.dn not in a_by_dn]

    # Gleiche DN-Nr -> direkter Vergleich
    for r_neu in n_rows:
        r_alt = a_by_dn.get(r_neu.dn)
        if r_alt is None:
            continue
        hinweis = ""
        if norm_name(r_alt.name) != norm_name(r_neu.name):
            hinweis = f"Name geändert: {r_alt.name} → {r_neu.name}"
        if _vals(r_alt) != _vals(r_neu):
            mv.zeilen.append(DiffRow(r_neu.dn, r_neu.name, _vals(r_alt), _vals(r_neu), hinweis))
        elif hinweis:
            mv.notizen.append(f"DN {r_neu.dn}: {hinweis}.")

    # Umnummerierungen: gleicher Name, andere DN-Nr
    for r_alt in list(nur_alt):
        match = next((r for r in nur_neu if norm_name(r.name) == norm_name(r_alt.name)), None)
        if match is None:
            continue
        nur_alt.remove(r_alt)
        nur_neu.remove(match)
        txt = f"{match.name} DN-Nr. {r_alt.dn} → {match.dn} umnummeriert"
        if _vals(r_alt) == _vals(match):
            mv.notizen.append(txt + ".")
        else:
            mv.zeilen.append(DiffRow(match.dn, match.name, _vals(r_alt), _vals(match), txt))

    for r in nur_neu:
        if r.is_zero():
            mv.notizen.append(f"Zusätzlich in neuer Liste: DN {r.dn} {r.name} mit 0,00.")
        else:
            mv.zeilen.append(DiffRow(r.dn, r.name, {}, _vals(r), "nur in neuer Liste"))
    for r in nur_alt:
        if r.is_zero():
            mv.notizen.append(f"Nicht mehr in neuer Liste: DN {r.dn} {r.name} (0,00).")
        else:
            mv.zeilen.append(DiffRow(r.dn, r.name, _vals(r), {}, "nur in alter Liste"))

    mv.zeilen.sort(key=lambda z: (int(z.dn) if z.dn.isdigit() else 10**9, z.name))

    # Auffälligkeiten: nur MV/BV-Beitrag, sonst nichts
    for label, rows in (("alter", a_rows), ("neuer", n_rows)):
        for r in rows:
            if mv.typ == "oegk" and r.val("bv") != 0 and r.get("betrag") is None and r.get("gesamt") is None:
                mv.hinweise.append(
                    f"{monat} – {r.name} (DN {r.dn}) in {label} Liste nur mit BV {fmt(r.get('bv'))}, ohne Betrag/Gesamt."
                )
            if mv.typ == "lohnarten" and r.val("mv_dg") != 0 and r.val("brutto") == 0:
                mv.hinweise.append(
                    f"{monat} – {r.name} (DN {r.dn}) in {label} Liste nur mit MV-DG {fmt(r.get('mv_dg'))}, ohne Brutto."
                )
    # doppelte Hinweise (alt+neu gleich) zusammenfassen
    zusammen = []
    for h in mv.hinweise:
        h2 = h.replace("in alter Liste", "in alter und neuer Liste")
        if "in alter Liste" in h and h.replace("alter", "neuer") in mv.hinweise:
            zusammen.append(h2)
        elif "in neuer Liste" in h and h.replace("neuer", "alter") in mv.hinweise:
            continue
        else:
            zusammen.append(h)
    mv.hinweise = zusammen

    labels = TYPES[mv.typ]["labels"]
    for c in mv.cols:
        if mv.kontroll_ok(c) is False:
            mv.warnungen.append(
                f"{monat}: Kontrolle Spalte {labels[c]} stimmt nicht – Differenz der Listensummen "
                f"{fmt(round(mv.liste('neu', c) - mv.liste('alt', c), 2))} ≠ Summe der Zeilen {fmt(mv.summe_diff(c))}."
            )
    for w in alt.warnungen:
        mv.warnungen.append(f"Alte Liste: {w}")
    for w in neu.warnungen:
        mv.warnungen.append(f"Neue Liste: {w}")
    return mv
