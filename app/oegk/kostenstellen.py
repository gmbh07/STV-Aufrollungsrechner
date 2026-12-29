"""Kostenstellenliste: Sachbezug je Dienstnehmer und Kostenstelle ergänzen.

Eingabe: Excel-Export „Kostenstellenliste“ aus der Lohnverrechnung mit
  Blatt 1  „Kostenstellenliste“      – je Kostenstelle ein Block (Nummer, „Kostenstellen-Name: …“,
                                       Kopfzeile Dienstnehmer-Nr/Name/Betrag, DN-Zeilen, Summenzeile)
  Blatt 2  „Kostenstellen Sachbezug“ – Zeilen DN-Nr, Name, Lohnart, Kostenstellen-Nr, Betrag
  Blatt 3  „Kostenstellenliste Gesamt“ (optional, nur zur Kontrolle)
Ausgabe: dieselbe Arbeitsmappe, auf Blatt 1 rechts die Spalten „Sachbezug“ und „Summe“
(Betrag + Sachbezug) je DN und je Kostenstelle, darunter Gesamtsumme und Kontrolle. Feste Werte,
keine Formeln. Zusätzlich ein PDF (A4 hoch).
"""
from __future__ import annotations

import re
from copy import copy
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import Font


@dataclass
class DNZeile:
    zeile: int
    dn: str
    name: str
    betrag: float
    sachbezug: float = 0.0
    ergaenzt: bool = False       # nur durch Sachbezug entstanden (DN war in der KST nicht gelistet)
    bu: float = 0.0              # WB: Bezugsumwandlung (Abzug) in dieser Kostenstelle
    fr: float = 0.0              # WB: Firmenradl (Abzug) in dieser Kostenstelle


@dataclass
class Kostenstelle:
    nr: str
    name: str
    nr_zeile: int
    kopf_zeile: int
    summen_zeile: int
    dn: list = field(default_factory=list)
    summe_liste: float = 0.0
    neu: bool = False          # nicht in der Liste, nur wegen Sachbezug angelegt


@dataclass
class Ergebnis:
    kostenstellen: list
    sachbezug_summe: float
    sachbezug_liste: Optional[float]
    gesamt_liste: Optional[float]
    warnungen: list
    nicht_zugeordnet: list
    bezug: dict = field(default_factory=dict)   # Zellbezüge der Quellblätter für Formeln
    zusatz: Optional[list] = None                # WB: [{"dn","name","bu","fr"}] Bezugsumwandlung/Firmenradl

    @property
    def bu(self) -> float:
        return round(sum(z["bu"] for z in self.zusatz or []), 2)

    @property
    def fr(self) -> float:
        return round(sum(z["fr"] for z in self.zusatz or []), 2)

    @property
    def gesamt_inkl(self) -> float:
        return round(self.betrag + self.sachbezug - self.bu - self.fr, 2)

    @property
    def betrag(self) -> float:
        return round(sum(d.betrag for k in self.kostenstellen for d in k.dn), 2)

    @property
    def sachbezug(self) -> float:
        return round(sum(d.sachbezug for k in self.kostenstellen for d in k.dn), 2)


def _num(v) -> Optional[float]:
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(".", "").replace(",", ".") if "," in str(v) else str(v).strip()
    try:
        return float(s)
    except ValueError:
        return None


def _nr(v) -> str:
    f = _num(v)
    return str(int(f)) if f is not None and f == int(f) else (str(v).strip() if v is not None else "")


def _finde_blaetter(wb):
    liste = sach = gesamt = None
    for ws in wb.worksheets:
        texte = [str(c.value) for row in ws.iter_rows(max_row=12) for c in row if c.value is not None]
        t = " ".join(texte)
        if any(x.startswith("Kostenstellen-Nr") for x in texte):
            sach = sach or ws
        elif "Kostenstellen-Name:" in "".join(str(c.value) for row in ws.iter_rows() for c in row[:1] if c.value):
            liste = liste or ws
        elif "Gesamt" in t and any(x.startswith("Dienstnehmer-Nr") for x in texte):
            gesamt = gesamt or ws
    if liste is None:
        raise ValueError("Blatt „Kostenstellenliste“ (Blöcke mit „Kostenstellen-Name:“) nicht gefunden.")
    if sach is None:
        raise ValueError("Blatt „Kostenstellen Sachbezug“ (Spalte „Kostenstellen-Nr“) nicht gefunden.")
    return liste, sach, gesamt


def _lies_liste(ws) -> list[Kostenstelle]:
    kst, akt = [], None
    r, maxr = 1, ws.max_row
    while r <= maxr:
        a = ws.cell(r, 1).value
        if isinstance(a, str) and a.startswith("Kostenstellen-Name:"):
            nr_zeile = r - 1
            nr = _nr(ws.cell(nr_zeile, 1).value)
            akt = Kostenstelle(nr=nr, name=a.split(":", 1)[1].strip(), nr_zeile=nr_zeile, kopf_zeile=r + 1,
                               summen_zeile=0)
            kst.append(akt)
            r += 2
            continue
        if akt is not None and akt.summen_zeile == 0:
            dn, name, betrag = ws.cell(r, 1).value, ws.cell(r, 2).value, _num(ws.cell(r, 3).value)
            if (dn in (None, "") and name in (None, "")) and betrag is not None:
                akt.summen_zeile, akt.summe_liste = r, betrag
            elif dn not in (None, ""):
                akt.dn.append(DNZeile(r, _nr(dn), str(name or "").strip(), betrag or 0.0))
        r += 1
    for k in kst:
        if not k.summen_zeile:
            raise ValueError(f"Kostenstelle {k.nr}: Summenzeile nicht gefunden.")
    return kst


def _lies_sachbezug(ws):
    kopf = None
    for row in ws.iter_rows(max_row=15):
        texte = [str(c.value or "") for c in row]
        if any(t.startswith("Kostenstellen-Nr") for t in texte):
            kopf = (row[0].row, {t.split(" *")[0].strip(): i for i, t in enumerate(texte) if t})
            break
    r0, sp = kopf
    i_dn, i_name = sp.get("Dienstnehmer-Nr", 0), sp.get("Name vollständig", 1)
    i_la, i_kst, i_b = sp.get("Lohnart-Nr"), sp["Kostenstellen-Nr"], sp["Betrag"]
    posten, summe = [], None
    from openpyxl.utils import get_column_letter as gcl
    bezug = {"blatt": ws.title, "dn": gcl(i_dn + 1), "kst": gcl(i_kst + 1), "betrag": gcl(i_b + 1),
             "von": r0 + 1, "bis": r0 + 1, "summe": None}
    for row in ws.iter_rows(min_row=r0 + 1):
        dn, b = row[i_dn].value, _num(row[i_b].value)
        if dn in (None, ""):
            if b is not None:
                summe = b
                bezug["summe"] = row[i_b].coordinate
            continue
        bezug["bis"] = row[0].row
        posten.append({"dn": _nr(dn), "name": str(row[i_name].value or "").strip(), "kst": _nr(row[i_kst].value),
                       "lohnart": _nr(row[i_la].value) if i_la is not None else "", "betrag": b or 0.0})
    return posten, summe, bezug


def _lies_gesamt(ws):
    if ws is None:
        return None, None
    letzte = zelle = None
    for row in ws.iter_rows():
        if row[0].value in (None, "") and len(row) > 2 and _num(row[2].value) is not None:
            letzte, zelle = _num(row[2].value), row[2].coordinate
    return letzte, (ws.title, zelle) if zelle else None


def auswerten(pfad: Path):
    wb = openpyxl.load_workbook(pfad)
    ws_l, ws_s, ws_g = _finde_blaetter(wb)
    kst = _lies_liste(ws_l)
    posten, sach_summe, bezug = _lies_sachbezug(ws_s)
    warn, offen = [], []
    by_nr = {k.nr: k for k in kst}
    for p in posten:
        k = by_nr.get(p["kst"])
        if k is None:
            # Kostenstelle fehlt in der Liste -> eigener Block am Ende, damit der Sachbezug mitgezählt wird
            k = Kostenstelle(p["kst"], "nicht in der Kostenstellenliste – nur Sachbezug", 0, 0, 0, neu=True)
            kst.append(k)
            by_nr[k.nr] = k
            warn.append(f"Kostenstelle {k.nr} kommt in der Kostenstellenliste nicht vor – "
                        f"am Ende als eigener Block mit dem Sachbezug angelegt.")
        z = next((d for d in k.dn if d.dn == p["dn"]), None)
        if z is None:
            z = DNZeile(0, p["dn"], p["name"], 0.0, ergaenzt=True)
            k.dn.append(z)
            warn.append(f"Kostenstelle {k.nr}: DN {p['dn']} {p['name']} war nicht gelistet – Zeile mit Sachbezug ergänzt.")
        z.sachbezug = round(z.sachbezug + p["betrag"], 2)
    for k in kst:
        if abs(round(sum(d.betrag for d in k.dn), 2) - k.summe_liste) >= 0.005:
            warn.append(f"Kostenstelle {k.nr}: Summe der DN-Beträge weicht von der Summenzeile der Liste ab.")
    g_wert, g_zelle = _lies_gesamt(ws_g)
    e = Ergebnis(kst, round(sum(p["betrag"] for p in posten), 2), sach_summe, g_wert, warn, offen,
                 {"sach": bezug, "gesamt": g_zelle})
    if e.sachbezug_liste is not None and abs(e.sachbezug_summe - e.sachbezug_liste) >= 0.005:
        warn.append("Summe der Sachbezüge weicht von der Summenzeile auf dem Sachbezug-Blatt ab.")
    return wb, ws_l, e


def dienstnehmer(pfad: Path) -> list[dict]:
    """Alle Dienstnehmer der Datei (Liste, Sachbezug, Gesamt-Blatt) mit Betrag und Sachbezug – für die Auswahl."""
    wb, ws, e = auswerten(pfad)
    out: dict = {}
    for k in e.kostenstellen:
        for d in k.dn:
            x = out.setdefault(d.dn, {"dn": d.dn, "name": d.name, "betrag": 0.0, "sachbezug": 0.0, "kst": []})
            x["betrag"] = round(x["betrag"] + d.betrag, 2)
            x["sachbezug"] = round(x["sachbezug"] + d.sachbezug, 2)
            x["kst"].append(k.nr)
            x.setdefault("kst_betrag", {})[k.nr] = round(x.get("kst_betrag", {}).get(k.nr, 0.0) + d.betrag, 2)
    ws_g = _finde_blaetter(wb)[2]
    if ws_g is not None:
        for row in ws_g.iter_rows(values_only=True):
            if row and _num(row[0]) is not None and len(row) > 1 and row[1]:
                out.setdefault(_nr(row[0]), {"dn": _nr(row[0]), "name": str(row[1]).strip(), "betrag": 0.0,
                                             "sachbezug": 0.0, "kst": []})
    for x in out.values():
        kb = x.pop("kst_betrag", {})
        x["kst_vorschlag"] = max(kb, key=kb.get) if kb else ""     # Kostenstelle mit dem höchsten Betrag
    return sorted(out.values(), key=lambda x: (0, int(x["dn"])) if x["dn"].isdigit() else (1, x["dn"]))


def kostenstellen_liste(pfad: Path) -> list[dict]:
    wb, ws, e = auswerten(pfad)
    return [{"nr": k.nr, "name": k.name} for k in e.kostenstellen]


def ergaenzen(pfad: Path, xlsx: Path, pdf: Path, formeln: bool = True, zusatz: Optional[list] = None) -> Ergebnis:
    """formeln=True: Sachbezug (SUMMEWENNS auf das Sachbezug-Blatt), Summen und Kontrollen als Excel-Formeln;
    die berechneten Werte werden mitgespeichert, damit Vorschauen und Programme ohne Neuberechnung
    sie anzeigen (Excel rechnet beim Öffnen zusätzlich neu)."""
    wb, ws, e = auswerten(pfad)
    if zusatz is not None:
        e.zusatz = [{"dn": str(z["dn"]), "name": str(z.get("name", "")), "kst": _nr(z.get("kst")),
                     "bu": round(float(z.get("bu") or 0), 2), "fr": round(float(z.get("fr") or 0), 2)}
                    for z in zusatz]
        by_nr = {k.nr: k for k in e.kostenstellen}
        for z in e.zusatz:
            if not z["kst"]:
                raise ValueError(f"DN {z['dn']} {z['name']}: bitte eine Kostenstelle für Bezugsumwandlung/Firmenradl angeben.")
            k = by_nr.get(z["kst"])
            if k is None:
                k = Kostenstelle(z["kst"], "nicht in der Kostenstellenliste – Bezugsumwandlung/Firmenradl", 0, 0, 0, neu=True)
                e.kostenstellen.append(k)
                by_nr[k.nr] = k
                e.warnungen.append(f"Kostenstelle {k.nr} kommt in der Kostenstellenliste nicht vor – "
                                   f"am Ende als eigener Block angelegt (Bezugsumwandlung/Firmenradl DN {z['dn']}).")
            d = next((d for d in k.dn if d.dn == z["dn"]), None)
            if d is None:
                d = DNZeile(0, z["dn"], z["name"], 0.0, ergaenzt=True)
                k.dn.append(d)
                e.warnungen.append(f"Kostenstelle {k.nr}: DN {z['dn']} {z['name']} war nicht gelistet – "
                                   f"Zeile für Bezugsumwandlung/Firmenradl ergänzt.")
            d.bu = round(d.bu + z["bu"], 2)
            d.fr = round(d.fr + z["fr"], 2)
    wbm = e.zusatz is not None
    ncol = 8 if wbm else 5
    ws, cache = _schreiben(wb, ws, e, formeln)
    wb.active = wb.worksheets.index(ws)
    if formeln:
        from openpyxl.workbook.properties import CalcProperties
        wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(xlsx)
    if formeln and cache:
        _werte_einsetzen(xlsx, wb.worksheets.index(ws) + 1, cache)
    _pdf(e, pdf)
    return e


TITEL_WB = "Kostenstellenliste WB inkl. Sachbezug, Bezugsumwandlung und Firmenradl"


def _schreiben(wb, ws_alt, e: Ergebnis, formeln: bool):
    """Ergebnisblatt neu aufbauen – Layout wie das PDF (Blöcke je Kostenstelle, dunkler Tabellenkopf,
    graue Summenzeile, Hervorhebungen), mit Formeln und gespeicherten Werten."""
    from .xlstil import BLAU, GELB, GRAU_F, NUM, NUM0, ORANGE, ROT, XL, status_zeilen
    from openpyxl.styles import Side
    titel_blatt = ws_alt.title
    idx = wb.worksheets.index(ws_alt)
    wb.remove(ws_alt)
    ws = wb.create_sheet(titel_blatt, idx)
    wbm = e.zusatz is not None
    x = XL(ws, formeln, (6, 25, 11.5, 11, 11.5, 10, 10, 12) if wbm else (8, 38, 14, 14, 14))
    x.titel(TITEL_WB if wbm else "Kostenstellenliste inkl. Sachbezug",
            "Betrag je Dienstnehmer und Kostenstelle, Sachbezug aus Blatt „Kostenstellen Sachbezug“ zugeordnet über "
            "Kostenstellen-Nr und Dienstnehmer-Nr; Summe = Betrag + Sachbezug"
            + ("; Summe n. Abzug = Summe − Bezugsumwandlung − Firmenradl." if wbm else "."))
    sb = e.bezug.get("sach") or {}
    q = "'" + sb.get("blatt", "").replace("'", "''") + "'!" if sb else ""
    rng = lambda col: f"{q}${col}${sb['von']}:${col}${sb['bis']}"
    kopf = ["DN", "Name", "Betrag", "Sachbezug", "Summe"] + (["Bez.umw.", "Firmenradl", "n. Abzug"] if wbm else [])
    summen = []
    for k in e.kostenstellen:
        x.abschnitt(f"{k.nr} · {k.name}")
        x.kopf(kopf)
        r1 = x.r
        for d in k.dn:
            r = d.zeile = x.r
            x.c(r, 1, int(d.dn) if d.dn.isdigit() else d.dn, h="left")
            x.c(r, 2, d.name + (" (ergänzt)" if d.ergaenzt else ""))
            x.c(r, 3, d.betrag, fmt=NUM)
            f_sb = (f'SUMIFS({rng(sb["betrag"])},{rng(sb["dn"])},A{r},{rng(sb["kst"])},"{k.nr}")' if sb else None)
            x.c(r, 4, d.sachbezug, f=f_sb, fmt=NUM0, b=bool(d.sachbezug), fill=GELB if d.sachbezug else None)
            x.c(r, 5, round(d.betrag + d.sachbezug, 2), f=f"C{r}+D{r}", fmt=NUM)
            if wbm:
                x.c(r, 6, d.bu, fmt=NUM0, b=bool(d.bu), fill=BLAU if d.bu else None)
                x.c(r, 7, d.fr, fmt=NUM0, b=bool(d.fr), fill=BLAU if d.fr else None)
                x.c(r, 8, round(d.betrag + d.sachbezug - d.bu - d.fr, 2), f=f"E{r}-F{r}-G{r}", fmt=NUM)
            x.unten(r)
            x.r += 1
        r = k.summen_zeile = x.r
        r2 = r - 1
        x.c(r, 2, f"Summe {'KST' if wbm else 'Kostenstelle'} {k.nr}", b=True)
        b_, s_ = sum(d.betrag for d in k.dn), sum(d.sachbezug for d in k.dn)
        vals = [b_, s_, b_ + s_]
        if wbm:
            u_, f_ = sum(d.bu for d in k.dn), sum(d.fr for d in k.dn)
            vals += [u_, f_, b_ + s_ - u_ - f_]
        for c, v in enumerate(vals, 3):
            x.c(r, c, round(v, 2), f=f"SUM({'CDEFGH'[c - 3]}{r1}:{'CDEFGH'[c - 3]}{r2})" if r2 >= r1 else "0",
                fmt=NUM, b=True)
        x.fuellen(r, GRAU_F)
        summen.append(r)
        x.r += 2
    # Gesamt
    r = r_g = x.r
    x.c(r, 1, "Gesamt alle Kostenstellen", b=True, sz=10)
    x.verbinden(r, 1, 2)
    vals = [e.betrag, e.sachbezug, round(e.betrag + e.sachbezug, 2)]
    if wbm:
        vals += [e.bu, e.fr, e.gesamt_inkl]
    for c, v in enumerate(vals, 3):
        col = "CDEFGH"[c - 3]
        x.c(r, c, v, f="+".join(f"{col}{y}" for y in summen) or "0", fmt=NUM, b=True, sz=9.5 if wbm else 10)
    x.oben(r, Side(style="medium", color="000000"))
    ws.row_dimensions[r].height = 18
    x.r += 2
    zeilen = []
    if e.gesamt_liste is not None:
        gz = e.bezug.get("gesamt")
        ref = ("'" + gz[0].replace("'", "''") + "'!" + gz[1]) if gz else None
        zeilen.append(("Kontrolle Betrag lt. „Kostenstellenliste Gesamt“", e.gesamt_liste, e.betrag, ref, "C", r_g))
    if e.sachbezug_liste is not None:
        ref = (q + sb["summe"]) if sb.get("summe") else None
        zeilen.append(("Kontrolle Sachbezug lt. „Kostenstellen Sachbezug“", e.sachbezug_liste, e.sachbezug, ref, "D", r_g))
    status_zeilen(x, zeilen)
    if wbm:
        x.r += 1
        x.abschnitt("Bezugsumwandlung und Firmenradl")
        x.kopf(["DN", "Name", "Kostenstelle", "Bez.umw.", "Firmenradl", "Abzug"], rechts_ab=4)
        r1 = x.r
        for z in e.zusatz:
            r = x.r
            x.c(r, 1, int(z["dn"]) if z["dn"].isdigit() else z["dn"], h="left")
            x.c(r, 2, z["name"])
            x.c(r, 3, int(z["kst"]) if str(z.get("kst", "")).isdigit() else z.get("kst", ""), h="left")
            x.c(r, 4, z["bu"], fmt=NUM)
            x.c(r, 5, z["fr"], fmt=NUM)
            x.c(r, 6, round(z["bu"] + z["fr"], 2), f=f"D{r}+E{r}", fmt=NUM)
            x.unten(r, c2=6)
            x.r += 1
        r = x.r
        x.c(r, 2, "Summe", b=True)
        for c, v in ((4, e.bu), (5, e.fr), (6, round(e.bu + e.fr, 2))):
            col = "DEF"[c - 4]
            x.c(r, c, v, f=f"SUM({col}{r1}:{col}{r - 1})" if r > r1 else "0", fmt=NUM, b=True)
        x.fuellen(r, GRAU_F, 1, 6)
        x.r += 2
        for text, f, v, fett in (("Gesamt alle Kostenstellen (Betrag + Sachbezug)", f"E{r_g}", round(e.betrag + e.sachbezug, 2), False),
                                 ("− Bezugsumwandlung", f"F{r_g}", e.bu, False), ("− Firmenradl", f"G{r_g}", e.fr, False),
                                 ("Gesamtsumme nach Abzug Bezugsumwandlung und Firmenradl", f"H{r_g}", e.gesamt_inkl, True)):
            r = x.r
            x.c(r, 1, text, b=fett, sz=10 if fett else 9)
            x.verbinden(r, 1, 7)
            x.c(r, 8, v, f=f, fmt=NUM, b=fett, sz=10 if fett else 9)
            if fett:
                x.oben(r, Side(style="medium", color="000000"))
                ws.row_dimensions[r].height = 18
            else:
                x.unten(r)
            x.r += 1
    for p in e.nicht_zugeordnet:
        x.text(f"Nicht zugeordnet: DN {p['dn']} {p['name']}, Kostenstelle {p['kst']}: {p['betrag']:.2f}", color=ROT, b=True)
    if e.warnungen:
        x.r += 1
        for w in e.warnungen:
            x.text("⚠ " + w, color=ORANGE, hoehe=24 if len(w) > 110 else None)
    x.druck(titel_blatt)
    return ws, x.cache


def _werte_einsetzen(xlsx: Path, blatt_nr: int, cache: dict) -> None:
    """Berechnete Werte der Formelzellen in die gespeicherte Datei schreiben (<v>…</v>)."""
    import zipfile
    from xml.sax.saxutils import escape
    name = f"xl/worksheets/sheet{blatt_nr}.xml"
    with zipfile.ZipFile(xlsx) as z:
        teile = {n: z.read(n) for n in z.namelist()}
        infos = {i.filename: i for i in z.infolist()}
    xml = teile[name].decode("utf-8")

    def ersetze(m):
        ref, attr, formel = m.group(1), m.group(2), m.group(3)
        if ref not in cache:
            return m.group(0)
        v = cache[ref]
        attr = re.sub(r'\s+t="[^"]*"', "", attr)
        if isinstance(v, str):
            return f'<c r="{ref}"{attr} t="str"><f>{formel}</f><v>{escape(v)}</v></c>'
        return f'<c r="{ref}"{attr}><f>{formel}</f><v>{repr(float(v))}</v></c>'

    xml = re.sub(r'<c r="([A-Z]+\d+)"([^>]*)><f>(.*?)</f><v\s*/?>(?:</v>)?</c>', ersetze, xml)
    teile[name] = xml.encode("utf-8")
    tmp = xlsx.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in teile.items():
            z.writestr(infos[n], data)
    tmp.replace(xlsx)


def _pdf(e: Ergebnis, pdf: Path) -> None:
    from datetime import datetime

    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    from . import report
    from .compare import fmt
    report._fonts()
    F, FB = report._FONT, report._FONT_B
    st_t = ParagraphStyle("t", fontName=FB, fontSize=14, leading=17)
    st_s = ParagraphStyle("s", fontName=F, fontSize=8.5, leading=11, textColor=colors.HexColor("#555555"))
    st_k = ParagraphStyle("k", fontName=FB, fontSize=10, leading=13)
    avail = A4[0] - 24 * mm
    wbm = e.zusatz is not None
    w = [x * avail for x in (0.12, 0.40, 0.16, 0.16, 0.16)]
    wk = [x * avail for x in (0.06, 0.24, 0.11, 0.11, 0.11, 0.11, 0.12, 0.14)] if wbm else w
    titel = TITEL_WB if e.zusatz is not None else "Kostenstellenliste inkl. Sachbezug"
    story = [Paragraph(titel, st_t),
             Paragraph("Betrag je Dienstnehmer und Kostenstelle, Sachbezug aus Blatt „Kostenstellen Sachbezug“ "
                       "zugeordnet über Kostenstellen-Nr und Dienstnehmer-Nr; Summe = Betrag + Sachbezug.", st_s),
             Spacer(1, 4 * mm)]
    for k in e.kostenstellen:
        data = [["DN", "Name", "Betrag", "Sachbezug", "Summe"] + (["Bez.umw.", "Firmenradl", "n. Abzug"] if wbm else [])]
        for d in k.dn:
            zl = [d.dn, d.name + (" (ergänzt)" if d.ergaenzt else ""), fmt(d.betrag),
                  fmt(d.sachbezug) if d.sachbezug else "", fmt(d.betrag + d.sachbezug)]
            if wbm:
                zl += [fmt(d.bu) if d.bu else "", fmt(d.fr) if d.fr else "", fmt(d.betrag + d.sachbezug - d.bu - d.fr)]
            data.append(zl)
        sb, ss = sum(d.betrag for d in k.dn), sum(d.sachbezug for d in k.dn)
        zl = ["", f"Summe {'KST' if wbm else 'Kostenstelle'} {k.nr}", fmt(sb), fmt(ss), fmt(sb + ss)]
        if wbm:
            su, sf = sum(d.bu for d in k.dn), sum(d.fr for d in k.dn)
            zl += [fmt(su), fmt(sf), fmt(sb + ss - su - sf)]
        data.append(zl)
        t = Table(data, colWidths=wk, repeatRows=1)
        stl = [("FONT", (0, 0), (-1, -1), F, 8.5), ("FONT", (0, 0), (-1, 0), FB, 8.5),
               ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1C3550")),
               ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
               ("LINEBELOW", (0, 1), (-1, -2), 0.3, colors.HexColor("#cccccc")),
               ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F3F3F3")), ("FONT", (0, -1), (-1, -1), FB, 8.5),
               ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]
        for i, d in enumerate(k.dn, start=1):
            if d.sachbezug:
                stl.append(("FONT", (3, i), (3, i), FB, 8.5))
                stl.append(("BACKGROUND", (3, i), (3, i), colors.HexColor("#FFF6D6")))
            for c, v in ((5, d.bu), (6, d.fr)) if wbm else ():
                if v:
                    stl.append(("FONT", (c, i), (c, i), FB, 8.5))
                    stl.append(("BACKGROUND", (c, i), (c, i), colors.HexColor("#E3F0FB")))
        t.setStyle(TableStyle(stl))
        story.append(KeepTogether([Paragraph(f"{k.nr} · {k.name}", st_k), Spacer(1, 1 * mm), t, Spacer(1, 4 * mm)]))
    st_l = ParagraphStyle("l", fontName=F, fontSize=8, leading=10)
    st_lb = ParagraphStyle("lb", fontName=FB, fontSize=9.5, leading=12)
    tz = [Paragraph("Gesamt alle Kostenstellen", st_lb), "", fmt(e.betrag), fmt(e.sachbezug), fmt(e.betrag + e.sachbezug)]
    if wbm:
        tz += [fmt(e.bu), fmt(e.fr), fmt(e.gesamt_inkl)]
    tot = Table([tz], colWidths=wk)
    tot.setStyle(TableStyle([("FONT", (0, 0), (-1, -1), FB, 8.5 if wbm else 9.5), ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
                             ("SPAN", (0, 0), (1, 0)), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                             ("LINEABOVE", (0, 0), (-1, 0), 1.2, colors.black)]))
    story.append(tot)
    zeilen = []
    if e.gesamt_liste is not None:
        zeilen.append(("Kontrolle Betrag lt. „Kostenstellenliste Gesamt“", e.gesamt_liste, e.betrag))
    if e.sachbezug_liste is not None:
        zeilen.append(("Kontrolle Sachbezug lt. „Kostenstellen Sachbezug“", e.sachbezug_liste, e.sachbezug))
    if zeilen:
        leer = [""] * (len(wk) - 4)
        kt = Table([[Paragraph(t_, st_l), "", fmt(s), "OK" if abs(s - i) < 0.005 else f"Diff. {fmt(i - s)}"] + leer
                    for t_, s, i in zeilen], colWidths=wk)
        sty = [("FONT", (0, 0), (-1, -1), F, 8.5), ("ALIGN", (2, 0), (2, -1), "RIGHT"),
               ("ALIGN", (3, 0), (3, -1), "LEFT"), ("LEFTPADDING", (3, 0), (3, -1), 10),
               ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]
        for n, (_, s, i) in enumerate(zeilen):
            sty += [("SPAN", (0, n), (1, n)), ("SPAN", (3, n), (-1, n)),
                    ("TEXTCOLOR", (3, n), (3, n), colors.HexColor("#1E7B34" if abs(s - i) < 0.005 else "#B3261E")),
                    ("FONT", (3, n), (3, n), FB, 8.5)]
        kt.setStyle(TableStyle(sty))
        story += [Spacer(1, 2 * mm), kt]
    if e.zusatz is not None:
        data = [["DN", "Name", "Kostenstelle", "Bez.umw.", "Firmenradl", "Abzug"]]
        for z in e.zusatz:
            data.append([z["dn"], z["name"], z.get("kst", ""), fmt(z["bu"]), fmt(z["fr"]), fmt(z["bu"] + z["fr"])])
        data.append(["", "Summe", "", fmt(e.bu), fmt(e.fr), fmt(e.bu + e.fr)])
        w = [x * avail for x in (0.08, 0.36, 0.14, 0.14, 0.14, 0.14)]
        t = Table(data, colWidths=w, repeatRows=1)
        t.setStyle(TableStyle([("FONT", (0, 0), (-1, -1), F, 8.5), ("FONT", (0, 0), (-1, 0), FB, 8.5),
                               ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1C3550")),
                               ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("ALIGN", (3, 0), (-1, -1), "RIGHT"),
                               ("LINEBELOW", (0, 1), (-1, -2), 0.3, colors.HexColor("#cccccc")),
                               ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F3F3F3")),
                               ("FONT", (0, -1), (-1, -1), FB, 8.5),
                               ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]))
        g = Table([["Gesamt alle Kostenstellen (Betrag + Sachbezug)", "", "", "", "", fmt(e.betrag + e.sachbezug)],
                   ["− Bezugsumwandlung", "", "", "", "", fmt(e.bu)],
                   ["− Firmenradl", "", "", "", "", fmt(e.fr)],
                   ["Gesamtsumme nach Abzug Bezugsumwandlung und Firmenradl", "", "", "", "", fmt(e.gesamt_inkl)]], colWidths=w)
        g.setStyle(TableStyle([("FONT", (0, 0), (-1, -1), F, 9), ("ALIGN", (5, 0), (5, -1), "RIGHT"),
                               ("SPAN", (0, 0), (4, 0)), ("SPAN", (0, 1), (4, 1)), ("SPAN", (0, 2), (4, 2)),
                               ("SPAN", (0, 3), (4, 3)), ("FONT", (0, 3), (-1, 3), FB, 10),
                               ("LINEABOVE", (0, 3), (-1, 3), 1.2, colors.black)]))
        story.append(KeepTogether([Spacer(1, 5 * mm), Paragraph("Bezugsumwandlung und Firmenradl", st_k),
                                   Spacer(1, 1 * mm), t, Spacer(1, 3 * mm), g]))
    for wtxt in e.warnungen:
        story.append(Paragraph("⚠ " + wtxt, ParagraphStyle("w", parent=st_s, textColor=colors.HexColor("#A15C00"))))
    erstellt = f"Erstellt {datetime.now():%d.%m.%Y %H:%M}"

    def footer(canv, doc):
        canv.saveState()
        canv.setFont(F, 6.5)
        canv.drawCentredString(A4[0] / 2, 8 * mm, f"{erstellt} · Seite {doc.page}")
        canv.restoreState()

    SimpleDocTemplate(str(pdf), pagesize=A4, leftMargin=12 * mm, rightMargin=12 * mm, topMargin=12 * mm,
                      bottomMargin=14 * mm, title=titel).build(
        story, onFirstPage=footer, onLaterPages=footer)


def dateiname(original: str) -> str:
    stem = Path(original).stem
    stem = re.sub(r"[^\w\- .äöüÄÖÜß]", "_", stem).strip() or "Kostenstellenliste"
    return f"{stem} - inkl Sachbezug"
