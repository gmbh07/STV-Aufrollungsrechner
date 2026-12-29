"""Kostenstellenliste nach Dienstnehmer (jährlich).

Aufbau der Liste (Blatt 1): Kopfzeile „Dienstnehmer-Nr * | Name | DN-Gruppe-Kz * | Kostenstelle * |
Kostenstellenbezeichnung | Betrag“, darunter je Dienstnehmer eine Zeile je Kostenstelle und eine Summenzeile
(DN-Nr gefüllt, Name leer), ganz unten die Gesamtsumme (alles leer außer Betrag).

Der Sachbezug (Blatt „Kostenstellen Sachbezug“) wird über Dienstnehmer-Nr UND Kostenstellen-Nr zugeordnet.
Rechts kommen Sachbezug, Summe, Bezugsumwandlung, Firmenradl und Summe nach Abzug dazu. Zugeordnete
Sachbezüge können von Hand korrigiert werden (korrektur), der Handwert hat Vorrang.
"""
from __future__ import annotations

from copy import copy
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Border, Font, Side

from .kostenstellen import _lies_gesamt, _lies_sachbezug, _nr, _num, _werte_einsetzen, dateiname  # noqa: F401

TITEL = "Kostenstellenliste jährlich inkl. Sachbezug, Bezugsumwandlung und Firmenradl"


@dataclass
class Posten:
    zeile: int
    kst: str
    bez: str
    betrag: float
    sachbezug: float = 0.0          # automatisch zugeordnet
    hand: Optional[float] = None    # von Hand korrigierter Sachbezug
    bu: float = 0.0
    fr: float = 0.0
    ergaenzt: bool = False
    aus: bool = False               # Sachbezug nicht in die Berechnung einbeziehen

    @property
    def sb(self) -> float:
        return self.hand if self.hand is not None else self.sachbezug


@dataclass
class DN:
    dn: str
    name: str
    gruppe: str
    posten: list = field(default_factory=list)
    summen_zeile: int = 0
    summe_liste: float = 0.0
    neu: bool = False


@dataclass
class Ergebnis:
    dienstnehmer: list
    sachbezug_liste: Optional[float]
    gesamt_liste: Optional[float]
    warnungen: list
    bezug: dict
    zusatz: list = field(default_factory=list)
    ausgenommen: list = field(default_factory=list)   # [{"dn","name","betrag","sachbezug","zeilen"}]

    @property
    def aus_betrag(self) -> float:
        return round(sum(a["betrag"] for a in self.ausgenommen), 2)

    @property
    def aus_sachbezug(self) -> float:
        return round(sum(a["sachbezug"] for a in self.ausgenommen), 2)

    def _s(self, attr) -> float:
        return round(sum(getattr(p, attr) for d in self.dienstnehmer for p in d.posten), 2)

    @property
    def betrag(self) -> float:
        return self._s("betrag")

    @property
    def sachbezug(self) -> float:
        return self._s("sb")

    @property
    def sachbezug_auto(self) -> float:
        return self._s("sachbezug")

    @property
    def bu(self) -> float:
        return self._s("bu")

    @property
    def fr(self) -> float:
        return self._s("fr")

    @property
    def gesamt_inkl(self) -> float:
        return round(self.betrag + self.sachbezug - self.bu - self.fr, 2)


def _finde_blaetter(wb):
    liste = sach = gesamt = None
    for ws in wb.worksheets:
        texte = [str(c.value).strip() for row in ws.iter_rows(max_row=12) for c in row if c.value is not None]
        if any(t.startswith("Kostenstellen-Nr") for t in texte):
            sach = sach or ws
        elif any(t.startswith("Kostenstelle *") or t == "Kostenstelle" for t in texte) and \
                any(t.startswith("Dienstnehmer-Nr") for t in texte):
            liste = liste or ws
        elif "Gesamt" in " ".join(texte) and any(t.startswith("Dienstnehmer-Nr") for t in texte):
            gesamt = gesamt or ws
    if liste is None:
        raise ValueError("Blatt „Kostenstellenliste nach Dienstnehmer“ (Spalten Dienstnehmer-Nr und Kostenstelle) "
                         "nicht gefunden.")
    if sach is None:
        raise ValueError("Blatt „Kostenstellen Sachbezug“ (Spalte „Kostenstellen-Nr“) nicht gefunden.")
    return liste, sach, gesamt


def _spalten(ws):
    for row in ws.iter_rows(max_row=15):
        texte = [str(c.value or "").split(" *")[0].strip() for c in row]
        if "Dienstnehmer-Nr" in texte and "Kostenstelle" in texte:
            sp = {t: i for i, t in enumerate(texte) if t}
            return row[0].row, sp
    raise ValueError("Kopfzeile mit „Dienstnehmer-Nr“ und „Kostenstelle“ nicht gefunden.")


def _lies_liste(ws):
    kopf, sp = _spalten(ws)
    i_dn, i_kst, i_b = sp["Dienstnehmer-Nr"], sp["Kostenstelle"], sp.get("Betrag", ws.max_column - 1)
    i_name = sp.get("Name", sp.get("Name vollständig", 1))
    i_gr, i_bez = sp.get("DN-Gruppe-Kz"), sp.get("Kostenstellenbezeichnung")
    out, akt, total_zeile, total = [], None, None, None
    for row in ws.iter_rows(min_row=kopf + 1):
        dn = row[i_dn].value
        kst = row[i_kst].value
        b = _num(row[i_b].value)
        if dn in (None, ""):
            if b is not None and kst in (None, ""):
                total_zeile, total = row[0].row, b
            continue
        dn = _nr(dn)
        if kst in (None, ""):                         # Summenzeile des Dienstnehmers
            if akt is not None and akt.dn == dn:
                akt.summen_zeile, akt.summe_liste = row[0].row, b or 0.0
            akt = None
            continue
        if akt is None or akt.dn != dn:
            akt = DN(dn, str(row[i_name].value or "").strip(),
                     str(row[i_gr].value or "").strip() if i_gr is not None else "")
            out.append(akt)
        akt.posten.append(Posten(row[0].row, _nr(kst),
                                 str(row[i_bez].value or "").strip() if i_bez is not None else "", b or 0.0))
    for d in out:
        if not d.summen_zeile:
            raise ValueError(f"Dienstnehmer {d.dn}: Summenzeile nicht gefunden.")
    return out, {"kopf": kopf, "dn": i_dn, "kst": i_kst, "betrag": i_b, "name": i_name, "gruppe": i_gr,
                 "bez": i_bez, "total_zeile": total_zeile, "total": total}


def auswerten(pfad: Path, ausnehmen=()):
    wb = openpyxl.load_workbook(pfad)
    ws_l, ws_s, ws_g = _finde_blaetter(wb)
    dns, lay = _lies_liste(ws_l)
    posten, sach_summe, bezug = _lies_sachbezug(ws_s)
    warn = []
    aus = {str(x) for x in ausnehmen}
    ausgenommen = []
    if aus:
        for d in [d for d in dns if d.dn in aus]:
            ausgenommen.append({"dn": d.dn, "name": d.name, "betrag": round(sum(p.betrag for p in d.posten), 2),
                                "sachbezug": 0.0, "zeilen": [p.zeile for p in d.posten] + [d.summen_zeile]})
        dns = [d for d in dns if d.dn not in aus]
        for s in posten:
            if s["dn"] in aus:
                a = next((a for a in ausgenommen if a["dn"] == s["dn"]), None)
                if a is None:
                    a = {"dn": s["dn"], "name": s["name"], "betrag": 0.0, "sachbezug": 0.0, "zeilen": []}
                    ausgenommen.append(a)
                a["sachbezug"] = round(a["sachbezug"] + s["betrag"], 2)
        posten = [s for s in posten if s["dn"] not in aus]
    by_dn = {d.dn: d for d in dns}
    kst_namen = {p.kst: p.bez for d in dns for p in d.posten if p.bez}
    for s in posten:
        d = by_dn.get(s["dn"])
        if d is None:
            d = DN(s["dn"], s["name"], "", neu=True)
            dns.append(d)
            by_dn[d.dn] = d
            warn.append(f"DN {s['dn']} {s['name']} kommt in der Liste nicht vor – am Ende als eigener Block angelegt.")
        p = next((p for p in d.posten if p.kst == s["kst"]), None)
        if p is None:
            p = Posten(0, s["kst"], kst_namen.get(s["kst"], ""), 0.0, ergaenzt=True)
            d.posten.append(p)
            warn.append(f"DN {d.dn} {d.name}: Kostenstelle {s['kst']} war beim Dienstnehmer nicht gelistet – "
                        f"Zeile mit Sachbezug ergänzt.")
        p.sachbezug = round(p.sachbezug + s["betrag"], 2)
    for d in dns:
        if not d.neu and abs(round(sum(p.betrag for p in d.posten), 2) - d.summe_liste) >= 0.005:
            warn.append(f"DN {d.dn}: Summe der Kostenstellen-Beträge weicht von der Summenzeile der Liste ab.")
    g_wert, g_zelle = _lies_gesamt(ws_g)
    if g_wert is None and lay["total"] is not None:
        g_wert = lay["total"]
    e = Ergebnis(dns, sach_summe, g_wert, warn, {"sach": bezug, "gesamt": g_zelle, "layout": lay},
                 ausgenommen=sorted(ausgenommen, key=lambda a: (len(a["dn"]), a["dn"])))
    if sach_summe is not None and abs(e.sachbezug_auto + e.aus_sachbezug - sach_summe) >= 0.005:
        warn.append("Summe der Sachbezüge weicht von der Summenzeile auf dem Sachbezug-Blatt ab.")
    return wb, ws_l, e


def dienstnehmer(pfad: Path) -> list[dict]:
    wb, ws, e = auswerten(pfad)
    out = {}
    for d in e.dienstnehmer:
        out[d.dn] = {"dn": d.dn, "name": d.name, "betrag": round(sum(p.betrag for p in d.posten), 2),
                     "sachbezug": round(sum(p.sachbezug for p in d.posten), 2), "kst": [p.kst for p in d.posten]}
    ws_g = _finde_blaetter(wb)[2]
    if ws_g is not None:
        for row in ws_g.iter_rows(values_only=True):
            if row and _num(row[0]) is not None and len(row) > 1 and row[1]:
                out.setdefault(_nr(row[0]), {"dn": _nr(row[0]), "name": str(row[1]).strip(), "betrag": 0.0,
                                             "sachbezug": 0.0, "kst": []})
    return sorted(out.values(), key=lambda x: (0, int(x["dn"])) if x["dn"].isdigit() else (1, x["dn"]))


def zuordnungen(pfad: Path) -> list[dict]:
    """Automatisch zugeordnete Sachbezüge je DN und Kostenstelle – für die Handkorrektur."""
    wb, ws, e = auswerten(pfad)
    return [{"dn": d.dn, "name": d.name, "kst": p.kst, "bez": p.bez, "betrag": p.sachbezug}
            for d in e.dienstnehmer for p in d.posten if p.sachbezug]


def kostenstellen_liste(pfad: Path) -> list[dict]:
    wb, ws, e = auswerten(pfad)
    seen = {}
    for d in e.dienstnehmer:
        for p in d.posten:
            seen.setdefault(p.kst, p.bez)
    return [{"nr": k, "name": v} for k, v in sorted(seen.items(), key=lambda x: (len(x[0]), x[0]))]


def ergaenzen(pfad: Path, xlsx: Path, pdf: Path, formeln: bool = True, zusatz: Optional[list] = None,
              korrektur: Optional[list] = None, ausnehmen=()) -> Ergebnis:
    """zusatz: [{"dn","name","kst","bu","fr"}]; korrektur: [{"dn","kst","betrag"}] (Sachbezug von Hand);
    ausnehmen: DN-Nummern, die komplett herausfallen (Zeilen werden entfernt, Kontrollen bereinigt)."""
    wb, ws, e = auswerten(pfad, ausnehmen)
    lay = e.bezug["layout"]
    aus = {a["dn"] for a in e.ausgenommen}
    korrektur = [k for k in korrektur or [] if str(k["dn"]) not in aus]
    zusatz = [z for z in zusatz or [] if str(z["dn"]) not in aus]
    # Zeilen ausgenommener Dienstnehmer entfernen (von unten nach oben) und Zeilennummern nachziehen
    for r in sorted({z for a in e.ausgenommen for z in a["zeilen"] if z}, reverse=True):
        ws.delete_rows(r)
        for d in e.dienstnehmer:
            if d.summen_zeile > r:
                d.summen_zeile -= 1
            for p in d.posten:
                if p.zeile > r:
                    p.zeile -= 1
        if lay["total_zeile"] and lay["total_zeile"] > r:
            lay["total_zeile"] -= 1
    by_dn = {d.dn: d for d in e.dienstnehmer}
    kst_namen = {p.kst: p.bez for d in e.dienstnehmer for p in d.posten if p.bez}

    def posten_fuer(dn, name, kst, grund):
        d = by_dn.get(dn)
        if d is None:
            d = DN(dn, name, "", neu=True)
            e.dienstnehmer.append(d)
            by_dn[dn] = d
            e.warnungen.append(f"DN {dn} {name} kommt in der Liste nicht vor – am Ende als eigener Block angelegt.")
        p = next((p for p in d.posten if p.kst == kst), None)
        if p is None:
            p = Posten(0, kst, kst_namen.get(kst, ""), 0.0, ergaenzt=True)
            d.posten.append(p)
            e.warnungen.append(f"DN {dn} {d.name or name}: Kostenstelle {kst} war beim Dienstnehmer nicht gelistet – "
                               f"Zeile für {grund} ergänzt.")
        return p

    for k in korrektur or []:
        dn, kst = str(k["dn"]), _nr(k["kst"])
        if not kst:
            raise ValueError(f"DN {dn}: Kostenstelle für die Sachbezug-Korrektur fehlt.")
        p = posten_fuer(dn, str(k.get("name", "")), kst, "die Sachbezug-Korrektur")
        if k.get("aus"):
            p.aus, p.hand = True, 0.0
        else:
            p.hand = round(float(k.get("betrag") or 0), 2)
    for z in zusatz or []:
        dn, kst = str(z["dn"]), _nr(z.get("kst"))
        if not kst:
            raise ValueError(f"DN {dn} {z.get('name', '')}: bitte eine Kostenstelle für Bezugsumwandlung/Firmenradl angeben.")
        p = posten_fuer(dn, str(z.get("name", "")), kst, "Bezugsumwandlung/Firmenradl")
        p.bu = round(p.bu + float(z.get("bu") or 0), 2)
        p.fr = round(p.fr + float(z.get("fr") or 0), 2)
        e.zusatz.append({"dn": dn, "name": str(z.get("name", "")), "kst": kst,
                         "bu": round(float(z.get("bu") or 0), 2), "fr": round(float(z.get("fr") or 0), 2)})

    ncol0 = ws.max_column
    i_b = lay["betrag"] + 1                       # 1-basiert
    c_sb, c_sum, c_bu, c_fr, c_end = i_b + 1, i_b + 2, i_b + 3, i_b + 4, i_b + 5
    L = openpyxl.utils.get_column_letter
    cB, cS, cU, cBU, cFR, cE = (L(c) for c in (i_b, c_sb, c_sum, c_bu, c_fr, c_end))

    # ergänzte Kostenstellen-Zeilen vor der Summenzeile einfügen (von unten nach oben)
    for d in sorted((d for d in e.dienstnehmer if not d.neu), key=lambda d: -d.summen_zeile):
        neue = [p for p in d.posten if p.ergaenzt]
        if not neue:
            continue
        ws.insert_rows(d.summen_zeile, len(neue))
        for d2 in e.dienstnehmer:
            if not d2.neu and d2.summen_zeile > d.summen_zeile:
                d2.summen_zeile += len(neue)
                for p in d2.posten:
                    if p.zeile:
                        p.zeile += len(neue)
        if lay["total_zeile"] and lay["total_zeile"] >= d.summen_zeile:
            lay["total_zeile"] += len(neue)
        vorlage = next((p.zeile for p in reversed(d.posten) if p.zeile), d.summen_zeile - 1)
        for i, p in enumerate(neue):
            p.zeile = d.summen_zeile + i
            _zeile(ws, p.zeile, vorlage, ncol0, d, p, lay)
        d.summen_zeile += len(neue)
    # Gesamtzeile der Liste entfernen (wird neu gebildet) und neue DN-Blöcke anhängen
    if lay["total_zeile"]:
        for c in range(1, ncol0 + 1):
            ws.cell(lay["total_zeile"], c).value = None
        r = lay["total_zeile"]
    else:
        r = ws.max_row + 1
    alt = [d for d in e.dienstnehmer if not d.neu]
    m_pos = alt[0].posten[0].zeile if alt and alt[0].posten else lay["kopf"] + 1
    m_sum = alt[0].summen_zeile if alt else m_pos
    for d in [d for d in e.dienstnehmer if d.neu]:
        for p in d.posten:
            p.zeile = r
            _zeile(ws, r, m_pos, ncol0, d, p, lay)
            r += 1
        d.summen_zeile = r
        for c in range(1, ncol0 + 1):
            ws.cell(r, c)._style = copy(ws.cell(m_sum, c)._style)
            ws.cell(r, c).value = None
        ws.cell(r, lay["dn"] + 1).value = int(d.dn) if d.dn.isdigit() else d.dn
        ws.cell(r, i_b).value = 0.0
        r += 1

    cache: dict = {}

    def setze(z, formel, wert):
        if formeln:
            z.value = "=" + formel
            cache[z.coordinate] = wert
        else:
            z.value = wert

    sb = e.bezug["sach"]
    q = "'" + sb["blatt"].replace("'", "''") + "'!"
    rng = lambda col: f"{q}${col}${sb['von']}:${col}${sb['bis']}"
    c_dn, c_kst = L(lay["dn"] + 1), L(lay["kst"] + 1)
    kopf = lay["kopf"]
    for c, t in ((c_sb, "Sachbezug"), (c_sum, "Summe"), (c_bu, "Bezugsumw."), (c_fr, "Firmenradl"),
                 (c_end, "Summe n. Abzug")):
        ws.cell(kopf, c)._style = copy(ws.cell(kopf, i_b)._style)
        ws.cell(kopf, c).value = t
    summen = []
    for d in e.dienstnehmer:
        for p in d.posten:
            r = p.zeile
            for c in range(c_sb, c_end + 1):
                ws.cell(r, c)._style = copy(ws.cell(r, i_b)._style)
            z = ws.cell(r, c_sb)
            if p.aus:
                z.value = 0.0
                z.comment = Comment(f"Nicht einbezogen (zugeordnet wären: {p.sachbezug:.2f})", "STV")
                z.font = Font(name=ws.cell(r, i_b).font.name, sz=ws.cell(r, i_b).font.sz, i=True, color="808080",
                              strike=True)
            elif p.hand is not None:
                z.value = p.hand
                z.comment = Comment(f"Von Hand korrigiert (automatisch zugeordnet: {p.sachbezug:.2f})", "STV")
                z.font = Font(name=ws.cell(r, i_b).font.name, sz=ws.cell(r, i_b).font.sz, b=True, i=True,
                              color="B3261E")
            else:
                setze(z, f'SUMIFS({rng(sb["betrag"])},{rng(sb["dn"])},{c_dn}{r},{rng(sb["kst"])},""&{c_kst}{r})',
                      p.sachbezug)
                if p.sachbezug:
                    z.font = Font(name=ws.cell(r, i_b).font.name, sz=ws.cell(r, i_b).font.sz, b=True)
            setze(ws.cell(r, c_sum), f"{cB}{r}+{cS}{r}", round(p.betrag + p.sb, 2))
            ws.cell(r, c_bu).value = p.bu
            ws.cell(r, c_fr).value = p.fr
            for c, v in ((c_bu, p.bu), (c_fr, p.fr)):
                if v:
                    ws.cell(r, c).font = Font(name=ws.cell(r, i_b).font.name, sz=ws.cell(r, i_b).font.sz, b=True)
            setze(ws.cell(r, c_end), f"{cU}{r}-{cBU}{r}-{cFR}{r}", round(p.betrag + p.sb - p.bu - p.fr, 2))
        rs = d.summen_zeile
        r1 = min(p.zeile for p in d.posten)
        r2 = rs - 1
        vals = {i_b: sum(p.betrag for p in d.posten), c_sb: sum(p.sb for p in d.posten)}
        vals[c_sum] = vals[i_b] + vals[c_sb]
        vals[c_bu] = sum(p.bu for p in d.posten)
        vals[c_fr] = sum(p.fr for p in d.posten)
        vals[c_end] = vals[c_sum] - vals[c_bu] - vals[c_fr]
        for c in range(i_b, c_end + 1):
            ws.cell(rs, c)._style = copy(ws.cell(rs, i_b)._style)
            col = L(c)
            setze(ws.cell(rs, c), f"SUM({col}{r1}:{col}{r2})", round(vals[c], 2))
        ws.cell(rs, c_end).font = Font(name=ws.cell(rs, i_b).font.name, sz=ws.cell(rs, i_b).font.sz, b=True)
        summen.append(rs)
    # Gesamt
    r = max(d.summen_zeile for d in e.dienstnehmer) + 2 if e.dienstnehmer else ws.max_row + 2
    r_g = r
    ws.cell(r, 1).value = "Gesamt alle Dienstnehmer"
    ws.cell(r, 1).font = Font(b=True, sz=12)
    for c, v in ((i_b, e.betrag), (c_sb, e.sachbezug), (c_sum, round(e.betrag + e.sachbezug, 2)),
                 (c_bu, e.bu), (c_fr, e.fr), (c_end, e.gesamt_inkl)):
        z = ws.cell(r, c)
        z._style = copy(ws.cell(summen[-1] if summen else kopf, i_b)._style)
        setze(z, "+".join(f"{L(c)}{x}" for x in summen) or "0", v)
        z.font = Font(b=True, sz=12)
    r += 1
    kontr = []
    if e.gesamt_liste is not None:
        gz = e.bezug.get("gesamt")
        kontr.append(("Betrag lt. Blatt „Kostenstellenliste Gesamt“", e.gesamt_liste, cB,
                      ("'" + gz[0].replace("'", "''") + "'!" + gz[1]) if gz else None))
    if e.sachbezug_liste is not None:
        kontr.append(("Sachbezug lt. Blatt „Kostenstellen Sachbezug“", e.sachbezug_liste, cS,
                      (q + sb["summe"]) if sb.get("summe") else None))
    for text, soll, col, ref in kontr:
        ist = e.betrag if col == cB else e.sachbezug
        abzug = e.aus_betrag if col == cB else e.aus_sachbezug
        if e.ausgenommen and abzug:
            from .compare import fmt as _fmt
            text += f" abzüglich nicht einbezogene DN ({', '.join(a['dn'] for a in e.ausgenommen)}): {_fmt(abzug)}"
            soll = round(soll - abzug, 2)
            ref = f"{ref}-{abzug!r}" if ref else None
        ok = abs(soll - ist) < 0.005
        ws.cell(r, 1).value = f"Kontrolle: {text}" + (" (Sachbezug korrigiert/nicht einbezogen)" if col == cS and
                                                      abs(e.sachbezug - e.sachbezug_auto) >= 0.005 else "")
        if ref:
            setze(ws.cell(r, i_b), ref, soll)
        else:
            ws.cell(r, i_b).value = soll
        ws.cell(r, i_b).number_format = "#,##0.00"
        setze(ws.cell(r, c_sb), f'IF(ROUND({col}{r_g}-{cB}{r},2)=0,"OK","Differenz")', "OK" if ok else "Differenz")
        ws.cell(r, c_sb).font = Font(b=True, color="1E7B34" if ok else "B3261E")
        r += 1
    if e.ausgenommen:
        r += 1
        ws.cell(r, 1).value = "Nicht einbezogene Dienstnehmer (komplett herausgenommen)"
        ws.cell(r, 1).font = Font(b=True, color="808080")
        r += 1
        for a in e.ausgenommen:
            ws.cell(r, 1).value = int(a["dn"]) if a["dn"].isdigit() else a["dn"]
            ws.cell(r, 2).value = a["name"]
            ws.cell(r, i_b).value = a["betrag"]
            ws.cell(r, c_sb).value = a["sachbezug"]
            for c in (1, 2, i_b, c_sb):
                ws.cell(r, c).font = Font(i=True, color="808080")
            for c in (i_b, c_sb):
                ws.cell(r, c).number_format = "#,##0.00"
            r += 1
    # Übersicht Bezugsumwandlung/Firmenradl und Endsumme
    r += 1
    ws.cell(r, 1).value = "Bezugsumwandlung und Firmenradl (Übersicht)"
    ws.cell(r, 1).font = Font(b=True, sz=12)
    r += 1
    for c, t in enumerate(("Dienstnehmer-Nr", "Name", "Kostenstelle", "Bezugsumw.", "Firmenradl", "Abzug gesamt"), 1):
        ws.cell(r, c)._style = copy(ws.cell(kopf, min(c, i_b))._style)
        ws.cell(r, c).value = t
    r += 1
    r1 = r
    for z in e.zusatz:
        for c in range(1, 7):
            ws.cell(r, c)._style = copy(ws.cell(m_pos, min(c, i_b))._style)
        ws.cell(r, 1).value = int(z["dn"]) if z["dn"].isdigit() else z["dn"]
        ws.cell(r, 2).value = z["name"]
        ws.cell(r, 3).value = int(z["kst"]) if z["kst"].isdigit() else z["kst"]
        ws.cell(r, 3).number_format = "General"
        ws.cell(r, 4).value = z["bu"]
        ws.cell(r, 5).value = z["fr"]
        for c in (4, 5, 6):
            ws.cell(r, c).number_format = "#,##0.00"
        setze(ws.cell(r, 6), f"D{r}+E{r}", round(z["bu"] + z["fr"], 2))
        r += 1
    for c, col, v in ((4, "D", sum(z["bu"] for z in e.zusatz)), (5, "E", sum(z["fr"] for z in e.zusatz)),
                      (6, "F", sum(z["bu"] + z["fr"] for z in e.zusatz))):
        ws.cell(r, c)._style = copy(ws.cell(summen[-1] if summen else kopf, i_b)._style)
        setze(ws.cell(r, c), f"SUM({col}{r1}:{col}{r - 1})" if e.zusatz else "0", round(v, 2))
    r += 2
    for text, formel, wert, fett in (
            ("Gesamt alle Dienstnehmer (Betrag + Sachbezug)", f"{cU}{r_g}", round(e.betrag + e.sachbezug, 2), False),
            ("− Bezugsumwandlung", f"{cBU}{r_g}", e.bu, False),
            ("− Firmenradl", f"{cFR}{r_g}", e.fr, False),
            ("Gesamtsumme nach Abzug Bezugsumwandlung und Firmenradl", f"{cE}{r_g}", e.gesamt_inkl, True)):
        ws.cell(r, 1).value = text
        setze(ws.cell(r, c_end), formel, wert)
        ws.cell(r, c_end).number_format = "#,##0.00"
        if fett:
            ws.cell(r, 1).font = Font(b=True, sz=12)
            ws.cell(r, c_end).font = Font(b=True, sz=12)
            ws.cell(r, c_end).border = Border(top=Side(style="thin"), bottom=Side(style="double"))
        r += 1
    ws.cell(1, 1).value = TITEL
    for c in range(i_b, c_end + 1):
        ws.column_dimensions[L(c)].width = 14
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{kopf}:{kopf}"
    wb.active = wb.worksheets.index(ws)
    if formeln:
        from openpyxl.workbook.properties import CalcProperties
        wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(xlsx)
    if formeln and cache:
        _werte_einsetzen(xlsx, wb.worksheets.index(ws) + 1, cache)
    _pdf(e, pdf)
    return e


def _zeile(ws, r, vorlage, ncol, d, p, lay):
    for c in range(1, ncol + 1):
        ws.cell(r, c)._style = copy(ws.cell(vorlage, c)._style)
        ws.cell(r, c).value = None
    ws.cell(r, lay["dn"] + 1).value = int(d.dn) if d.dn.isdigit() else d.dn
    ws.cell(r, lay["name"] + 1).value = d.name
    if lay["gruppe"] is not None:
        ws.cell(r, lay["gruppe"] + 1).value = d.gruppe or None
    ws.cell(r, lay["kst"] + 1).value = p.kst
    if lay["bez"] is not None:
        ws.cell(r, lay["bez"] + 1).value = p.bez or None
    ws.cell(r, lay["betrag"] + 1).value = 0.0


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
    seite = A4
    avail = seite[0] - 24 * mm
    st_t = ParagraphStyle("t", fontName=FB, fontSize=14, leading=17)
    st_s = ParagraphStyle("s", fontName=F, fontSize=8.5, leading=11, textColor=colors.HexColor("#555555"))
    st_k = ParagraphStyle("k", fontName=FB, fontSize=10, leading=13)
    kopf = ["KST", "Bezeichnung", "Betrag", "Sachbezug", "Summe", "Bez.umw.", "Firmenradl", "n. Abzug"]
    w = [x * avail for x in (0.07, 0.27, 0.11, 0.11, 0.11, 0.10, 0.11, 0.12)]
    story = [Paragraph(TITEL, st_t),
             Paragraph("Je Dienstnehmer und Kostenstelle; Sachbezug über Dienstnehmer-Nr und Kostenstellen-Nr "
                       "zugeordnet (rot = von Hand korrigiert, grau = nicht einbezogen); Summe n. Abzug = Betrag + Sachbezug − "
                       "Bezugsumwandlung − Firmenradl.", st_s), Spacer(1, 4 * mm)]
    for d in e.dienstnehmer:
        data = [kopf]
        stl = [("FONT", (0, 0), (-1, -1), F, 8.5), ("FONT", (0, 0), (-1, 0), FB, 8.5),
               ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1C3550")),
               ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
               ("LINEBELOW", (0, 1), (-1, -2), 0.3, colors.HexColor("#cccccc")),
               ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F3F3F3")), ("FONT", (0, -1), (-1, -1), FB, 8.5),
               ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]
        for i, p in enumerate(d.posten, start=1):
            data.append([p.kst, p.bez + (" (ergänzt)" if p.ergaenzt else ""), fmt(p.betrag),
                         fmt(p.sb) if p.sb or p.hand is not None else "", fmt(p.betrag + p.sb),
                         fmt(p.bu) if p.bu else "", fmt(p.fr) if p.fr else "", fmt(p.betrag + p.sb - p.bu - p.fr)])
            if p.aus:
                data[-1][3] = f"({fmt(p.sachbezug)}) nicht einbez."
                stl += [("TEXTCOLOR", (3, i), (3, i), colors.HexColor("#808080")), ("FONT", (3, i), (3, i), F, 7)]
            elif p.hand is not None:
                stl += [("TEXTCOLOR", (3, i), (3, i), colors.HexColor("#B3261E")), ("FONT", (3, i), (3, i), FB, 8.5)]
            elif p.sachbezug:
                stl += [("FONT", (3, i), (3, i), FB, 8.5), ("BACKGROUND", (3, i), (3, i), colors.HexColor("#FFF6D6"))]
            for c, v in ((5, p.bu), (6, p.fr)):
                if v:
                    stl += [("FONT", (c, i), (c, i), FB, 8.5), ("BACKGROUND", (c, i), (c, i), colors.HexColor("#E3F0FB"))]
        b, s = sum(p.betrag for p in d.posten), sum(p.sb for p in d.posten)
        u, f = sum(p.bu for p in d.posten), sum(p.fr for p in d.posten)
        data.append(["", f"Summe DN {d.dn}", fmt(b), fmt(s), fmt(b + s), fmt(u), fmt(f), fmt(b + s - u - f)])
        t = Table(data, colWidths=w, repeatRows=1)
        t.setStyle(TableStyle(stl))
        story.append(KeepTogether([Paragraph(f"{d.dn} · {d.name}", st_k), Spacer(1, 1 * mm), t, Spacer(1, 4 * mm)]))
    st_l = ParagraphStyle("l", fontName=F, fontSize=8, leading=10)
    st_lb = ParagraphStyle("lb", fontName=FB, fontSize=9.5, leading=12)
    tot = Table([[Paragraph("Gesamt alle Dienstnehmer", st_lb), "", fmt(e.betrag), fmt(e.sachbezug),
                  fmt(e.betrag + e.sachbezug), fmt(e.bu), fmt(e.fr), fmt(e.gesamt_inkl)]], colWidths=w)
    tot.setStyle(TableStyle([("FONT", (0, 0), (-1, -1), FB, 8.5), ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
                             ("SPAN", (0, 0), (1, 0)), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                             ("LINEABOVE", (0, 0), (-1, 0), 1.2, colors.black)]))
    story.append(tot)
    zl = []
    zus = " abzgl. nicht einbez. DN" if e.ausgenommen else ""
    if e.gesamt_liste is not None:
        zl.append(("Kontrolle Betrag lt. „Kostenstellenliste Gesamt“" + zus, round(e.gesamt_liste - e.aus_betrag, 2), e.betrag))
    if e.sachbezug_liste is not None:
        korr = " (Sachbezug von Hand korrigiert)" if abs(e.sachbezug - e.sachbezug_auto) >= 0.005 else ""
        zl.append(("Kontrolle Sachbezug lt. „Kostenstellen Sachbezug“" + zus + korr,
                   round(e.sachbezug_liste - e.aus_sachbezug, 2), e.sachbezug))
    if zl:
        kt = Table([[Paragraph(t_, st_l), "", fmt(s), "OK" if abs(s - i) < 0.005 else f"Diff. {fmt(i - s)}", "", "", "", ""]
                    for t_, s, i in zl], colWidths=w)
        sty = [("FONT", (0, 0), (-1, -1), F, 8.5), ("ALIGN", (2, 0), (2, -1), "RIGHT"),
               ("ALIGN", (3, 0), (3, -1), "LEFT"), ("LEFTPADDING", (3, 0), (3, -1), 10),
               ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]
        for n, (_, s, i) in enumerate(zl):
            sty += [("SPAN", (0, n), (1, n)), ("SPAN", (3, n), (-1, n)),
                    ("TEXTCOLOR", (3, n), (3, n), colors.HexColor("#1E7B34" if abs(s - i) < 0.005 else "#B3261E")),
                    ("FONT", (3, n), (3, n), FB, 8.5)]
        kt.setStyle(TableStyle(sty))
        story += [Spacer(1, 2 * mm), kt]
    w6 = [x * avail for x in (0.08, 0.36, 0.14, 0.14, 0.14, 0.14)]
    data = [["DN", "Name", "Kostenstelle", "Bez.umw.", "Firmenradl", "Abzug"]]
    for z in e.zusatz:
        data.append([z["dn"], z["name"], z["kst"], fmt(z["bu"]), fmt(z["fr"]), fmt(z["bu"] + z["fr"])])
    su, sf = sum(z["bu"] for z in e.zusatz), sum(z["fr"] for z in e.zusatz)
    data.append(["", "Summe", "", fmt(su), fmt(sf), fmt(su + sf)])
    t = Table(data, colWidths=w6, repeatRows=1)
    t.setStyle(TableStyle([("FONT", (0, 0), (-1, -1), F, 8.5), ("FONT", (0, 0), (-1, 0), FB, 8.5),
                           ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1C3550")),
                           ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("ALIGN", (3, 0), (-1, -1), "RIGHT"),
                           ("LINEBELOW", (0, 1), (-1, -2), 0.3, colors.HexColor("#cccccc")),
                           ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F3F3F3")), ("FONT", (0, -1), (-1, -1), FB, 8.5)]))
    g = Table([["Gesamt alle Dienstnehmer (Betrag + Sachbezug)", "", "", "", "", fmt(e.betrag + e.sachbezug)],
               ["− Bezugsumwandlung", "", "", "", "", fmt(e.bu)],
               ["− Firmenradl", "", "", "", "", fmt(e.fr)],
               ["Gesamtsumme nach Abzug Bezugsumwandlung und Firmenradl", "", "", "", "", fmt(e.gesamt_inkl)]],
              colWidths=w6)
    g.setStyle(TableStyle([("FONT", (0, 0), (-1, -1), F, 9), ("ALIGN", (5, 0), (5, -1), "RIGHT"),
                           ("SPAN", (0, 0), (4, 0)), ("SPAN", (0, 1), (4, 1)), ("SPAN", (0, 2), (4, 2)),
                           ("SPAN", (0, 3), (4, 3)), ("FONT", (0, 3), (-1, 3), FB, 10),
                           ("LINEABOVE", (0, 3), (-1, 3), 1.2, colors.black)]))
    story.append(KeepTogether([Spacer(1, 5 * mm), Paragraph("Bezugsumwandlung und Firmenradl", st_k),
                               Spacer(1, 1 * mm), t, Spacer(1, 3 * mm), g]))
    if e.ausgenommen:
        story.append(Spacer(1, 2 * mm))
        story.append(Paragraph("Nicht einbezogene Dienstnehmer (komplett herausgenommen): " + "; ".join(
            f"DN {a['dn']} {a['name']} (Betrag {fmt(a['betrag'])}, Sachbezug {fmt(a['sachbezug'])})"
            for a in e.ausgenommen), ParagraphStyle("a", parent=st_s, textColor=colors.HexColor("#666666"))))
    for wtxt in e.warnungen:
        story.append(Paragraph("⚠ " + wtxt, ParagraphStyle("w", parent=st_s, textColor=colors.HexColor("#A15C00"))))
    erstellt = f"Erstellt {datetime.now():%d.%m.%Y %H:%M}"

    def footer(canv, doc):
        canv.saveState()
        canv.setFont(F, 6.5)
        canv.drawCentredString(seite[0] / 2, 8 * mm, f"{erstellt} · Seite {doc.page}")
        canv.restoreState()

    SimpleDocTemplate(str(pdf), pagesize=seite, leftMargin=12 * mm, rightMargin=12 * mm, topMargin=12 * mm,
                      bottomMargin=14 * mm, title=TITEL).build(story, onFirstPage=footer, onLaterPages=footer)
