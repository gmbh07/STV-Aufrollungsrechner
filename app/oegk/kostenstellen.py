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
    # verbundene Zellen vorher lösen: openpyxl verschiebt sie bei insert_rows nicht mit
    verbunden = []
    for rng in list(ws.merged_cells.ranges):
        verbunden.append([rng.min_row, rng.max_row, rng.min_col, rng.max_col])
        ws.merged_cells.remove(rng)
    # übrig gebliebene Platzhalterzellen (auch aus fehlerhaften Dateien) durch normale Zellen ersetzen
    from openpyxl.cell.cell import MergedCell
    for pos in [pos for pos, z in ws._cells.items() if isinstance(z, MergedCell)]:
        del ws._cells[pos]
    # ergänzte DN-Zeilen (nur Sachbezug) vor der Summenzeile einfügen – von unten nach oben
    for k in sorted((k for k in e.kostenstellen if not k.neu), key=lambda k: -k.summen_zeile):
        neue = [d for d in k.dn if d.ergaenzt]
        if not neue:
            continue
        ws.insert_rows(k.summen_zeile, len(neue))
        for v in verbunden:
            if v[0] >= k.summen_zeile:
                v[0] += len(neue); v[1] += len(neue)
        for k2 in e.kostenstellen:
            if k2.nr_zeile > k.summen_zeile:
                k2.nr_zeile += len(neue); k2.kopf_zeile += len(neue); k2.summen_zeile += len(neue)
                for d in k2.dn:
                    if d.zeile:
                        d.zeile += len(neue)
        vorlage = k.summen_zeile - 1
        for i, d in enumerate(neue):
            d.zeile = k.summen_zeile + i
            for c in (1, 2, 3):
                ws.cell(d.zeile, c)._style = copy(ws.cell(vorlage, c)._style)
            ws.cell(d.zeile, 1).value = int(d.dn) if d.dn.isdigit() else d.dn
            ws.cell(d.zeile, 2).value = d.name
            ws.cell(d.zeile, 3).value = 0.0
        k.summen_zeile += len(neue)
    # fehlende Kostenstellen (nur Sachbezug) als neue Blöcke am Ende anhängen, Formate vom ersten Block
    alt = [k for k in e.kostenstellen if not k.neu]
    if alt and any(k.neu for k in e.kostenstellen):
        v = alt[0]
        m_nr = v.nr_zeile; m_name = v.nr_zeile + 1; m_kopf = v.kopf_zeile
        m_dn = v.kopf_zeile + 1 if v.summen_zeile > v.kopf_zeile + 1 else v.kopf_zeile
        m_sum = v.summen_zeile
        r = ws.max_row + 2

        def zeile(ziel, muster, werte):
            for c in (1, 2, 3):
                ws.cell(ziel, c)._style = copy(ws.cell(muster, c)._style)
                ws.cell(ziel, c).value = werte[c - 1] if c - 1 < len(werte) else None
            ws.row_dimensions[ziel].height = ws.row_dimensions[muster].height

        def mitverbinden(ziel, muster):
            for r1, r2, c1, c2 in list(verbunden):
                if r1 == r2 == muster:
                    verbunden.append([ziel, ziel, c1, c2])

        for k in [k for k in e.kostenstellen if k.neu]:
            k.nr_zeile = r
            zeile(r, m_nr, [int(k.nr) if k.nr.isdigit() else k.nr]); mitverbinden(r, m_nr)
            zeile(r + 1, m_name, [f"Kostenstellen-Name: {k.name}"]); mitverbinden(r + 1, m_name)
            k.kopf_zeile = r + 2
            zeile(r + 2, m_kopf, [ws.cell(m_kopf, c).value for c in (1, 2, 3)])
            r += 3
            for d in k.dn:
                d.zeile = r
                zeile(r, m_dn, [int(d.dn) if d.dn.isdigit() else d.dn, d.name, 0.0])
                r += 1
            k.summen_zeile = r
            zeile(r, m_sum, ["", "", 0.0])
            r += 2
    # verbundene Zellen der Blockköpfe auf die neuen Spalten erweitern
    belegt = {(r, c) for k in e.kostenstellen
              for r in [k.kopf_zeile, k.summen_zeile] + [d.zeile for d in k.dn] for c in range(1, ncol + 1)}
    for r1, r2, c1, c2 in verbunden:
        if c1 == 1 and c2 == 3:
            c2 = ncol
        zellen = {(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
        # nur Bereiche verbinden, die sich nicht überschneiden und außer der ersten Zelle leer sind
        if zellen & belegt or any(ws.cell(r, c).value not in (None, "") for r, c in zellen if (r, c) != (r1, c1)):
            continue
        belegt |= zellen
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    cache: dict = {}                              # Zelle -> berechneter Wert (wird in die Datei geschrieben)

    def setze(zelle, formel, wert):
        if formeln:
            zelle.value = "=" + formel
            cache[zelle.coordinate] = wert
        else:
            zelle.value = wert

    sb = e.bezug.get("sach") or {}
    q = "'" + sb.get("blatt", "").replace("'", "''") + "'!" if sb else ""
    summen_zellen = []
    for k in e.kostenstellen:
        for c, titel in ((4, "Sachbezug"), (5, "Summe")) + (((6, "Bezugsumw."), (7, "Firmenradl"),
                                                             (8, "Summe n. Abzug")) if wbm else ()):
            z = ws.cell(k.kopf_zeile, c)
            z._style = copy(ws.cell(k.kopf_zeile, 3)._style)
            z.value = titel
        for d in k.dn:
            r = d.zeile
            for c in range(4, ncol + 1):
                ws.cell(r, c)._style = copy(ws.cell(r, 3)._style)
            if sb:
                # Sachbezug = Summe der Zeilen auf dem Sachbezug-Blatt mit gleicher DN-Nr und Kostenstellen-Nr
                rng = lambda col: f"{q}${col}${sb['von']}:${col}${sb['bis']}"
                setze(ws.cell(r, 4), f'SUMIFS({rng(sb["betrag"])},{rng(sb["dn"])},A{r},{rng(sb["kst"])},""&$A${k.nr_zeile})',
                      d.sachbezug)
            else:
                ws.cell(r, 4).value = d.sachbezug
            setze(ws.cell(r, 5), f"C{r}+D{r}", round(d.betrag + d.sachbezug, 2))
            if d.sachbezug:
                ws.cell(r, 4).font = Font(name=ws.cell(r, 3).font.name, sz=ws.cell(r, 3).font.sz, b=True)
            if wbm:
                ws.cell(r, 6).value = d.bu
                ws.cell(r, 7).value = d.fr
                setze(ws.cell(r, 8), f"E{r}-F{r}-G{r}", round(d.betrag + d.sachbezug - d.bu - d.fr, 2))
                for c in (6, 7):
                    if ws.cell(r, c).value:
                        ws.cell(r, c).font = Font(name=ws.cell(r, 3).font.name, sz=ws.cell(r, 3).font.sz, b=True)
        s_b = round(sum(d.betrag for d in k.dn), 2)
        s_s = round(sum(d.sachbezug for d in k.dn), 2)
        rs, r1, r2 = k.summen_zeile, k.kopf_zeile + 1, k.summen_zeile - 1
        werte = [(3, s_b), (4, s_s), (5, round(s_b + s_s, 2))]
        if wbm:
            s_bu = round(sum(d.bu for d in k.dn), 2)
            s_fr = round(sum(d.fr for d in k.dn), 2)
            werte += [(6, s_bu), (7, s_fr), (8, round(s_b + s_s - s_bu - s_fr, 2))]
        for c, v in werte:
            z = ws.cell(rs, c)
            z._style = copy(ws.cell(rs, 3)._style)
            col = "CDEFGH"[c - 3]
            setze(z, f"SUM({col}{r1}:{col}{r2})", v)
        ws.cell(rs, ncol).font = Font(name=ws.cell(rs, 3).font.name, sz=ws.cell(rs, 3).font.sz, b=True)
        summen_zellen.append(rs)
    # Gesamtsumme und Kontrolle
    r = ws.max_row + 2
    vorlage = e.kostenstellen[-1].summen_zeile if e.kostenstellen else 1
    ws.cell(r, 1).value = "Gesamt alle Kostenstellen"
    ws.cell(r, 1).font = Font(b=True, sz=12)
    r_gesamt = r
    werte = [(3, e.betrag), (4, e.sachbezug), (5, round(e.betrag + e.sachbezug, 2))]
    if wbm:
        werte += [(6, e.bu), (7, e.fr), (8, e.gesamt_inkl)]
    for c, v in werte:
        z = ws.cell(r, c)
        z._style = copy(ws.cell(vorlage, 3)._style)
        col = "CDEFGH"[c - 3]
        setze(z, "+".join(f"{col}{x}" for x in summen_zellen) or "0", v)
        z.font = Font(b=True, sz=12)
    r += 1
    kontrollen = []
    if e.gesamt_liste is not None:
        gz = e.bezug.get("gesamt")
        kontrollen.append(("Betrag lt. Blatt „Kostenstellenliste Gesamt“", e.gesamt_liste, e.betrag, "C",
                           ("'" + gz[0].replace("'", "''") + "'!" + gz[1]) if gz else None))
    if e.sachbezug_liste is not None:
        kontrollen.append(("Sachbezug lt. Blatt „Kostenstellen Sachbezug“", e.sachbezug_liste, e.sachbezug, "D",
                           (q + sb["summe"]) if sb.get("summe") else None))
    for text, soll, ist, col, ref in kontrollen:
        ok = abs(soll - ist) < 0.005
        ws.cell(r, 1).value = f"Kontrolle: {text}"
        if ref:
            setze(ws.cell(r, 3), ref, soll)
        else:
            ws.cell(r, 3).value = soll
        ws.cell(r, 3).number_format = "#,##0.00"
        diff_txt = "OK" if ok else "Differenz"
        setze(ws.cell(r, 4), f'IF(ROUND({col}{r_gesamt}-C{r},2)=0,"OK","Differenz")', diff_txt)
        ws.cell(r, 4).font = Font(b=True, color="1E7B34" if ok else "B3261E")
        r += 1
    for p in e.nicht_zugeordnet:
        ws.cell(r, 1).value = f"Nicht zugeordnet: DN {p['dn']} {p['name']}, Kostenstelle {p['kst']}"
        ws.cell(r, 4).value = p["betrag"]
        ws.cell(r, 4).number_format = "#,##0.00"
        ws.cell(r, 1).font = Font(color="B3261E", b=True)
        r += 1
    if e.zusatz is not None:
        r = _zusatz_schreiben(ws, e, r + 1, r_gesamt, setze)
    ws.cell(1, 1).value = TITEL_WB if e.zusatz is not None else "Kostenstellenliste inkl. Sachbezug"
    for col in "DEFGH"[:ncol - 3]:
        ws.column_dimensions[col].width = 16 if wbm else 18
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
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


def _zusatz_schreiben(ws, e: Ergebnis, r: int, r_gesamt: int, setze) -> int:
    """Übersicht Bezugsumwandlung/Firmenradl je ausgewähltem DN (mit Kostenstelle) und Gesamtsumme nach Abzug.
    Die Beträge stehen außerdem in den Spalten F/G der gewählten Kostenstelle und werden dort abgezogen."""
    k0 = next((k for k in e.kostenstellen if not k.neu and k.dn), e.kostenstellen[0] if e.kostenstellen else None)
    m_kopf = k0.kopf_zeile if k0 else 1
    m_dn = k0.dn[0].zeile if k0 and k0.dn else m_kopf
    m_sum = k0.summen_zeile if k0 else m_kopf

    def stil(ziel, muster):
        for c in range(1, 7):
            ws.cell(ziel, c)._style = copy(ws.cell(muster, min(c, 3))._style)

    ws.cell(r, 1).value = "Bezugsumwandlung und Firmenradl (Übersicht)"
    ws.cell(r, 1).font = Font(b=True, sz=12)
    r += 1
    stil(r, m_kopf)
    for c, t in enumerate(("Dienstnehmer-Nr", "Name vollständig", "Kostenstelle", "Bezugsumw.", "Firmenradl",
                           "Abzug gesamt"), 1):
        ws.cell(r, c).value = t
    r += 1
    r1 = r
    for z in e.zusatz:
        stil(r, m_dn)
        ws.cell(r, 1).value = int(z["dn"]) if z["dn"].isdigit() else z["dn"]
        ws.cell(r, 2).value = z["name"]
        ws.cell(r, 3).value = int(z["kst"]) if z["kst"].isdigit() else z["kst"]
        ws.cell(r, 3).number_format = "General"
        ws.cell(r, 4).value = z["bu"]
        ws.cell(r, 5).value = z["fr"]
        setze(ws.cell(r, 6), f"D{r}+E{r}", round(z["bu"] + z["fr"], 2))
        r += 1
    stil(r, m_sum)
    ws.cell(r, 1).value = ws.cell(r, 2).value = ws.cell(r, 3).value = None
    for c, v in ((4, e.bu), (5, e.fr), (6, round(e.bu + e.fr, 2))):
        col = "DEF"[c - 4]
        setze(ws.cell(r, c), f"SUM({col}{r1}:{col}{r - 1})" if e.zusatz else "0", v)
    ws.cell(r, 6).font = Font(name=ws.cell(r, 3).font.name, sz=ws.cell(r, 3).font.sz, b=True)
    r += 2
    fmt = ws.cell(r_gesamt, 5).number_format
    for text, formel, wert, fett in (
            ("Gesamt alle Kostenstellen (Betrag + Sachbezug)", f"E{r_gesamt}", round(e.betrag + e.sachbezug, 2), False),
            ("− Bezugsumwandlung", f"F{r_gesamt}", e.bu, False),
            ("− Firmenradl", f"G{r_gesamt}", e.fr, False),
            ("Gesamtsumme nach Abzug Bezugsumwandlung und Firmenradl", f"H{r_gesamt}", e.gesamt_inkl, True)):
        ws.cell(r, 1).value = text
        setze(ws.cell(r, 8), formel, wert)
        ws.cell(r, 8).number_format = fmt or "#,##0.00"
        if fett:
            ws.cell(r, 1).font = Font(b=True, sz=12)
            ws.cell(r, 8).font = Font(b=True, sz=12)
            from openpyxl.styles import Border, Side
            ws.cell(r, 8).border = Border(top=Side(style="thin"), bottom=Side(style="double"))
        r += 1
    return r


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
