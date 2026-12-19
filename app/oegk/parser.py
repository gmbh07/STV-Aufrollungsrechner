"""Parser für ÖGK-Beitragsabrechnungen ("Abrechnung ÖGK") als PDF.

Erwartetes Layout (Export aus der Lohnverrechnung):
  Kopf:   Firmenbezeichnung / Versicherung / Beitragskontonummer / IBAN
  Spalten: Abrechnungs-Monat | DN-Nr | Name | BV-Beitrag | E-Card-Gebühr | Betrag | Gesamt
  Summe:  Zeile ohne Monat/DN mit den Listensummen
  Fußzeile: Druckdatum + Uhrzeit (z.B. "3 März 2026   09:15 AM") + Seitenzahl

Die Zuordnung der Beträge zu den Spalten erfolgt über die x-Position der
Spaltenüberschriften, damit auch Zeilen mit leeren Feldern richtig erkannt werden.
"""
from __future__ import annotations

import hashlib
import json
import re
from dataclasses import dataclass, field, asdict
from datetime import datetime
from typing import Optional

import pdfplumber

COLS = ("bv", "ecard", "betrag", "gesamt")   # ÖGK-Abrechnung (Kompatibilität)

# Listentypen: Spalten, Beschriftung, Hauptspalte (für Übersicht/Kurzsumme)
TYPES = {
    "oegk": {
        "titel": "ÖGK-Abrechnung",
        "titel_mehrzahl": "ÖGK-Abrechnungen",
        "datei": "OEGK",
        "cols": ["bv", "ecard", "betrag", "gesamt"],
        "labels": {"bv": "BV", "ecard": "E-Card", "betrag": "Betrag", "gesamt": "Gesamt"},
        "haupt": "gesamt",
    },
    "lohnarten": {
        "titel": "DN-Lohnartenliste",
        "titel_mehrzahl": "DN-Lohnartenlisten",
        "datei": "Lohnartenliste",
        "cols": ["brutto", "sv_dn", "sv_dg", "mv_dg", "kommst", "db", "dg_gesamt", "ueberweisung"],
        "labels": {"brutto": "Brutto", "sv_dn": "SV-DN-Anteil", "sv_dg": "SV-DG-Anteil", "mv_dg": "MV-DG",
                   "kommst": "KommSt", "db": "DB", "dg_gesamt": "Gesamt (DG-Anteile)",
                   "ueberweisung": "Überweisung ÖGK"},
        "haupt": "ueberweisung",
    },
}
# Überschriftswort (zweite Zeile) -> Spalte; rechte Kante dient als Anker
HEADER_WORDS = {"Beitrag": "bv", "Gebühr": "ecard", "Betrag": "betrag", "Gesamt": "gesamt"}
# Rückfall-Anker (rechte Kanten in pt), falls eine Seite keine Überschrift hat
DEFAULT_ANCHORS = {"bv": 376.0, "ecard": 465.0, "betrag": 518.0, "gesamt": 569.0}

MONTHS_DE = {
    "jänner": 1, "januar": 1, "jän": 1, "jan": 1,
    "februar": 2, "feber": 2, "feb": 2,
    "märz": 3, "mär": 3, "mrz": 3, "maerz": 3,
    "april": 4, "apr": 4,
    "mai": 5,
    "juni": 6, "jun": 6,
    "juli": 7, "jul": 7,
    "august": 8, "aug": 8,
    "september": 9, "sep": 9, "sept": 9,
    "oktober": 10, "okt": 10,
    "november": 11, "nov": 11,
    "dezember": 12, "dez": 12,
}

RE_MONTH = re.compile(r"^(0[1-9]|1[0-2])\.(20\d\d)$")
RE_NUM = re.compile(r"^-?\d{1,3}(?:\.\d{3})*,\d{2}-?$")
RE_DN = re.compile(r"^\d{1,6}$")
RE_FOOTER = re.compile(
    r"(\d{1,2})\.?\s+([A-Za-zÄÖÜäöü]+)\.?\s+(20\d\d)\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM|am|pm)?"
)


class ParseError(Exception):
    pass


def parse_amount(s: str) -> float:
    neg = s.startswith("-") or s.endswith("-")
    s = s.strip("-").replace(".", "").replace(",", ".")
    v = float(s)
    return -v if neg else v


@dataclass
class Row:
    monat: str          # "06.2026"
    dn: str             # Dienstnehmer-Nr als Text
    name: str
    werte: dict = field(default_factory=dict)   # Spalte -> Betrag (fehlende Felder fehlen)
    gruppe: str = ""    # z.B. Angestellte / Arbeiter (Lohnartenliste)
    korrigiert: list = field(default_factory=list)   # Spalten, die manuell ergänzt wurden (leer im PDF)

    def get(self, col: str) -> Optional[float]:
        return self.werte.get(col)

    def val(self, col: str) -> float:
        v = self.werte.get(col)
        return v if v is not None else 0.0

    def is_zero(self) -> bool:
        return all(v == 0 for v in self.werte.values())


@dataclass
class Abrechnung:
    typ: str = "oegk"
    firma: str = ""
    konto: str = ""
    druck: Optional[str] = None          # ISO-Zeitpunkt aus Fußzeile
    rows: list[Row] = field(default_factory=list)
    summe: dict = field(default_factory=dict)        # Listensumme laut PDF (gesamte Liste)
    summe_monat: dict = field(default_factory=dict)  # Monat -> Listensumme (falls je Monat ausgewiesen)
    warnungen: list[str] = field(default_factory=list)
    sha256: str = ""
    dateiname: str = ""

    @property
    def cols(self) -> list[str]:
        return TYPES[self.typ]["cols"]

    @property
    def monate(self) -> list[str]:
        return sorted({r.monat for r in self.rows}, key=month_key)

    def listensumme(self, monat: str) -> dict:
        if monat in self.summe_monat:
            return self.summe_monat[monat]
        if len(self.monate) == 1:
            return self.summe
        return {}

    def content_hash(self) -> str:
        """Hash über den Inhalt (ohne Druckzeit) – erkennt identische Listen."""
        payload = [(r.monat, r.dn, r.name, sorted(r.werte.items())) for r in self.rows]
        return hashlib.sha256(json.dumps([self.typ, payload], ensure_ascii=False).encode()).hexdigest()

    def to_json(self) -> dict:
        return asdict(self)

    @classmethod
    def from_json(cls, d: dict) -> "Abrechnung":
        d = dict(d)
        rows = []
        for r in d.pop("rows", []):
            if "werte" not in r:  # Format der ersten Version (ÖGK, feste Felder)
                r = dict(r)
                werte = {c: r.pop(c) for c in COLS if c in r and r[c] is not None}
                for c in COLS:
                    r.pop(c, None)
                r["werte"] = werte
            rows.append(Row(**r))
        a = cls(**{k: v for k, v in d.items() if k in cls.__dataclass_fields__})
        a.rows = rows
        return a


def month_key(m: str) -> tuple[int, int]:
    mm, yy = m.split(".")
    return int(yy), int(mm)


def parse_footer_datetime(text: str) -> Optional[datetime]:
    m = RE_FOOTER.search(text)
    if not m:
        return None
    day, mon, year, hh, mi, ss, ampm = m.groups()
    mon_n = MONTHS_DE.get(mon.lower())
    if not mon_n:
        return None
    hh = int(hh)
    if ampm:
        ampm = ampm.upper()
        if ampm == "PM" and hh != 12:
            hh += 12
        if ampm == "AM" and hh == 12:
            hh = 0
    return datetime(int(year), mon_n, int(day), hh, int(mi), int(ss or 0))


def _lines(words, tol=3.0):
    """Gruppiert Wörter zu Zeilen anhand der y-Position."""
    lines: list[list[dict]] = []
    for w in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if lines and abs(lines[-1][0]["top"] - w["top"]) <= tol:
            lines[-1].append(w)
        else:
            lines.append([w])
    return [sorted(l, key=lambda w: w["x0"]) for l in lines]


def _assign_col(x1: float, anchors: dict) -> str:
    return min(anchors, key=lambda c: abs(anchors[c] - x1))


def parse_pdf(path: str, dateiname: str = "") -> Abrechnung:
    """Erkennt den Listentyp und liest die PDF ein."""
    with open(path, "rb") as f:
        sha = hashlib.sha256(f.read()).hexdigest()
    try:
        pdf = pdfplumber.open(path)
        with pdf:
            pages = [p.extract_words(keep_blank_chars=False, use_text_flow=False) for p in pdf.pages]
            heights = [p.height for p in pdf.pages]
    except Exception as e:  # noqa: BLE001
        raise ParseError(f"PDF kann nicht gelesen werden: {e}") from e

    full_text = "\n".join(" ".join(w["text"] for w in l) for ws in pages for l in _lines(ws))
    if "DN-Lohnartenliste" in full_text[:300]:
        ab = Abrechnung(typ="lohnarten", sha256=sha, dateiname=dateiname or path)
        _parse_lohnarten(ab, pages, heights)
    elif "Abrechnung ÖGK" in full_text[:300] or ("Abrechnungs" in full_text and "Beitragskonto" in full_text):
        ab = Abrechnung(typ="oegk", sha256=sha, dateiname=dateiname or path)
        _parse_oegk(ab, pages, heights, full_text)
    else:
        raise ParseError("Unbekannte Liste – erwartet wird „Abrechnung ÖGK“ oder „DN-Lohnartenliste“.")
    _pruefen(ab)
    return ab


def _footer_time(ws, h) -> Optional[datetime]:
    footer = [w for w in ws if w["top"] >= h - 40]
    if not footer:
        return None
    return parse_footer_datetime(" ".join(w["text"] for w in sorted(footer, key=lambda w: w["x0"])))


def _parse_oegk(ab: Abrechnung, pages, heights, full_text) -> None:

    m = re.search(r"Firmenbezeichnung:\s*(.+)", full_text)
    if m:
        ab.firma = m.group(1).strip()
    m = re.search(r"Beitragskontonummer:\s*(\d+)", full_text)
    if m:
        ab.konto = m.group(1)

    # Anker aus der ersten Seite mit Überschrift ermitteln
    global_anchors = None
    for ws in pages:
        a = {HEADER_WORDS[w["text"]]: w["x1"] for w in ws if w["text"] in HEADER_WORDS}
        if len(a) == 4:
            global_anchors = a
            break
    if global_anchors is None:
        global_anchors = dict(DEFAULT_ANCHORS)
        ab.warnungen.append("Spaltenüberschriften nicht gefunden – Standardpositionen verwendet.")

    druck_times: list[datetime] = []
    summen: list[dict] = []

    for ws, h in zip(pages, heights):
        page_anchors = {HEADER_WORDS[w["text"]]: w["x1"] for w in ws if w["text"] in HEADER_WORDS}
        anchors = page_anchors if len(page_anchors) == 4 else global_anchors
        header_bottom = max((w["bottom"] for w in ws if w["text"] in HEADER_WORDS), default=0)
        footer_top = h - 25

        body = [w for w in ws if w["top"] < footer_top]
        footer = [w for w in ws if w["top"] >= footer_top]
        if footer:
            dt = parse_footer_datetime(" ".join(w["text"] for w in sorted(footer, key=lambda w: w["x0"])))
            if dt:
                druck_times.append(dt)

        # Zeilenanker: Monatsangabe ganz links
        anchors_rows = [w for w in body if RE_MONTH.match(w["text"]) and w["x0"] < 80]
        name_x0 = min((w["x0"] for w in ws if w["text"] == "Name"), default=200) - 10
        bv_left = anchors["bv"] - 70  # links davon: Name

        used = set()
        rows_page = []
        for a in sorted(anchors_rows, key=lambda w: w["top"]):
            rows_page.append({"anchor": a, "words": []})
        if rows_page:
            for i, w in enumerate(body):
                if w in [r["anchor"] for r in rows_page]:
                    continue
                if w["top"] <= header_bottom:
                    continue
                # nächstgelegene Datenzeile (vertikal)
                best = min(rows_page, key=lambda r: abs(r["anchor"]["top"] - w["top"]))
                if abs(best["anchor"]["top"] - w["top"]) <= 12:
                    best["words"].append(w)
                    used.add(id(w))

        for r in rows_page:
            a = r["anchor"]
            ws_row = sorted(r["words"], key=lambda w: (round(w["top"]), w["x0"]))
            dn = ""
            name_parts = []
            vals: dict = {}
            for w in sorted(ws_row, key=lambda w: (w["top"], w["x0"])):
                t = w["text"]
                if w["x1"] < name_x0 and RE_DN.match(t) and not dn:
                    dn = t
                elif RE_NUM.match(t) and w["x0"] >= bv_left:
                    col = _assign_col(w["x1"], anchors)
                    if col in vals:
                        ab.warnungen.append(f"{a['text']} DN {dn}: doppelter Wert in Spalte {col} ({t}).")
                    vals[col] = parse_amount(t)
                elif w["x0"] >= name_x0 - 5 and w["x1"] <= bv_left + 40:
                    name_parts.append(w)
            # Namensteile in Lesereihenfolge (Zeilenumbrüche im Namen)
            name = " ".join(w["text"] for w in sorted(name_parts, key=lambda w: (round(w["top"] / 4), w["x0"])))
            row = Row(monat=a["text"], dn=dn, name=name, werte=vals)
            if not dn:
                ab.warnungen.append(f"{row.monat} {name}: Dienstnehmer-Nr nicht erkannt.")
            ab.rows.append(row)

        # Summenzeile: Zahlen ohne Monatsanker unterhalb der Überschrift
        for line in _lines([w for w in body if id(w) not in used and w not in anchors_rows]):
            nums = [w for w in line if RE_NUM.match(w["text"])]
            if nums and len(nums) == len(line) and line[0]["top"] > header_bottom:
                s = {}
                for w in nums:
                    s[_assign_col(w["x1"], anchors)] = parse_amount(w["text"])
                summen.append(s)

    if not ab.rows:
        raise ParseError("Keine Dienstnehmerzeilen gefunden.")
    if summen:
        ab.summe = summen[-1]
        if len(ab.monate) == 1:
            ab.summe_monat = {ab.monate[0]: ab.summe}
    else:
        ab.warnungen.append("Listensumme nicht gefunden.")
    if druck_times:
        ab.druck = max(druck_times).isoformat(timespec="minutes")
    else:
        ab.warnungen.append("Druckzeitpunkt in der Fußzeile nicht gefunden.")


RE_MONAT_HEAD = re.compile(r"Abrechnungs-Monat\s*\*?:\s*((?:0[1-9]|1[0-2])\.20\d\d)")


def _parse_lohnarten(ab: Abrechnung, pages, heights) -> None:
    """DN-Lohnartenliste: oben Monatssumme, darunter je DN-Gruppe die Dienstnehmer + Zwischensumme.

    Beträge sind rechtsbündig; die Spaltenpositionen werden aus vollständigen Zeilen
    (8 Beträge) gelernt, damit Zeilen mit leeren Feldern richtig zugeordnet werden.
    """
    cols = TYPES["lohnarten"]["cols"]
    druck_times: list[datetime] = []
    monat = None
    gruppe = ""
    edges: Optional[list[float]] = None

    def assign(nums: list[dict]) -> dict:
        nonlocal edges
        if len(nums) == len(cols):
            edges = [w["x1"] for w in nums]
            return {c: parse_amount(w["text"]) for c, w in zip(cols, nums)}
        if edges is None:
            ab.warnungen.append("Zeile mit fehlenden Beträgen vor der ersten vollständigen Zeile – Zuordnung unsicher.")
            return {c: parse_amount(w["text"]) for c, w in zip(cols, nums)}
        out = {}
        for w in nums:
            i = min(range(len(edges)), key=lambda k: abs(edges[k] - w["x1"]))
            out[cols[i]] = parse_amount(w["text"])
        return out

    for ws, h in zip(pages, heights):
        dt = _footer_time(ws, h)
        if dt:
            druck_times.append(dt)
        body = [w for w in ws if w["top"] < h - 40]
        lines = _lines(body)
        # Zeilen mit DN-Nr ganz links und Beträgen = Datenzeilen
        anchors = []
        for line in lines:
            nums = [w for w in line if RE_NUM.match(w["text"])]
            if nums and RE_DN.match(line[0]["text"]) and line[0]["x0"] < 60:
                anchors.append(line[0])
        name_words = [w for w in body if not RE_NUM.match(w["text"]) and 100 <= w["x0"] < 215]

        for line in lines:
            txt = " ".join(w["text"] for w in line)
            m = RE_MONAT_HEAD.search(txt)
            if m:
                monat = m.group(1)
                continue
            if txt.startswith("DN Gruppe:"):
                gruppe = txt.split(":", 1)[1].strip()
                continue
            nums = [w for w in line if RE_NUM.match(w["text"])]
            if not nums:
                continue
            first = line[0]
            if RE_MONTH.match(first["text"]) and first["x0"] < 60:
                # Monatssumme ganz oben
                ab.summe_monat[first["text"]] = assign(nums)
                continue
            if first in anchors:
                if monat is None:
                    ab.warnungen.append("Abrechnungsmonat-Überschrift fehlt.")
                    continue
                parts = [w for w in name_words if abs(w["top"] - first["top"]) <= 12
                         and min(anchors, key=lambda a: abs(a["top"] - w["top"])) is first]
                name = " ".join(w["text"] for w in sorted(parts, key=lambda w: (round(w["top"] / 4), w["x0"])))
                ab.rows.append(Row(monat=monat, dn=first["text"], name=name, werte=assign(nums), gruppe=gruppe))
            elif len(nums) == len(line):
                pass  # Zwischensumme der DN-Gruppe
    if not ab.rows:
        raise ParseError("Keine Dienstnehmerzeilen gefunden.")
    if not ab.summe_monat:
        ab.warnungen.append("Monatssumme nicht gefunden.")
    if len(ab.summe_monat) == 1:
        ab.summe = next(iter(ab.summe_monat.values()))
    if druck_times:
        ab.druck = max(druck_times).isoformat(timespec="minutes")
    else:
        ab.warnungen.append("Druckzeitpunkt in der Fußzeile nicht gefunden.")


def _pruefen(ab: Abrechnung) -> None:
    """Plausibilitätsprüfungen: Zeilensummen und Listensummen."""
    for r in ab.rows:
        if ab.typ == "oegk" and r.get("gesamt") is not None:
            calc = round(r.val("bv") + r.val("ecard") + r.val("betrag"), 2)
            if abs(calc - r.val("gesamt")) > 0.011:
                ab.warnungen.append(f"{r.monat} DN {r.dn} {r.name}: BV+E-Card+Betrag = {calc:.2f} ≠ Gesamt {r.val('gesamt'):.2f}.")
        if ab.typ == "lohnarten" and r.get("dg_gesamt") is not None:
            calc = round(sum(r.val(c) for c in ("sv_dg", "mv_dg", "kommst", "db")), 2)
            if abs(calc - r.val("dg_gesamt")) > 0.011:
                ab.warnungen.append(f"{r.monat} DN {r.dn} {r.name}: Summe DG-Anteile {calc:.2f} ≠ {r.val('dg_gesamt'):.2f}.")
    for m in ab.monate:
        ls = ab.listensumme(m)
        for c in ab.cols:
            if c in ls:
                s = round(sum(r.val(c) for r in ab.rows if r.monat == m), 2)
                if abs(s - ls[c]) > 0.011:
                    ab.warnungen.append(f"{m} Spalte {TYPES[ab.typ]['labels'][c]}: Zeilen ergeben {s:.2f}, Listensumme {ls[c]:.2f}.")


if __name__ == "__main__":  # Testaufruf: python -m oegk.parser datei.pdf
    import sys

    for p in sys.argv[1:]:
        a = parse_pdf(p)
        print(json.dumps(a.to_json(), ensure_ascii=False, indent=1))
