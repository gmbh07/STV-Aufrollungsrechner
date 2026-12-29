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

    def nach_stellen(self) -> list[dict]:
        """Summen über alle Dienstnehmer, getrennt nach 4- und 5-stelligen Kostenstellennummern
        (andere Längen als eigene Zeile, damit die Teilsummen die Gesamtsumme ergeben)."""
        gruppen: dict = {}
        for d in self.dienstnehmer:
            for p in d.posten:
                n = len(p.kst) if p.kst.isdigit() else 0
                key = n if n in (4, 5) else "andere"
                g = gruppen.setdefault(key, {"betrag": 0.0, "sb": 0.0, "bu": 0.0, "fr": 0.0, "kst": set()})
                g["betrag"] += p.betrag; g["sb"] += p.sb; g["bu"] += p.bu; g["fr"] += p.fr
                g["kst"].add(p.kst)
        out = []
        for key in (4, 5, "andere"):
            if key == "andere" and key not in gruppen:
                continue
            g = gruppen.get(key, {"betrag": 0.0, "sb": 0.0, "bu": 0.0, "fr": 0.0, "kst": set()})
            b, sb, bu, fr = (round(g[x], 2) for x in ("betrag", "sb", "bu", "fr"))
            out.append({"stellen": key, "text": (f"Summe Kostenstellen {key}-stellig" if key != "andere"
                                                 else "Summe Kostenstellen mit anderer Nummer (" +
                                                 ", ".join(sorted(g["kst"])) + ")"),
                        "betrag": b, "sachbezug": sb, "summe": round(b + sb, 2), "bu": bu, "fr": fr,
                        "end": round(b + sb - bu - fr, 2), "anzahl": len(g["kst"])})
        return out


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


def _schreiben(wb, ws_alt, e: Ergebnis, formeln: bool):
    """Ergebnisblatt im Layout des PDFs: je Dienstnehmer ein Block mit Kostenstellen-Zeilen und Summenzeile."""
    from .xlstil import BLAU, GELB, GRAU_F, GRAU_T, NUM, NUM0, ORANGE, ROT, XL, status_zeilen
    from openpyxl.styles import Side
    from .compare import fmt
    titel_blatt = ws_alt.title
    idx = wb.worksheets.index(ws_alt)
    wb.remove(ws_alt)
    ws = wb.create_sheet(titel_blatt, idx)
    x = XL(ws, formeln, (7, 27, 11.5, 11, 11.5, 10, 10, 12))
    x.titel(TITEL, "Je Dienstnehmer und Kostenstelle; Sachbezug über Dienstnehmer-Nr und Kostenstellen-Nr zugeordnet "
                   "(rot = von Hand korrigiert); Summe n. Abzug = Betrag + Sachbezug − Bezugsumwandlung − Firmenradl.")
    sb = e.bezug["sach"]
    q = "'" + sb["blatt"].replace("'", "''") + "'!"
    rng = lambda col: f"{q}${col}${sb['von']}:${col}${sb['bis']}"
    kopf = ["KST", "Bezeichnung", "Betrag", "Sachbezug", "Summe", "Bez.umw.", "Firmenradl", "n. Abzug"]
    summen = []
    for d in e.dienstnehmer:
        x.abschnitt(f"{d.dn} · {d.name}")
        x.kopf(kopf)
        r1 = x.r
        dn_krit = d.dn if d.dn.isdigit() else f'"{d.dn}"'
        for p in d.posten:
            r = p.zeile = x.r
            x.c(r, 1, int(p.kst) if p.kst.isdigit() else p.kst, h="left")
            x.c(r, 2, p.bez + (" (ergänzt)" if p.ergaenzt else ""))
            x.c(r, 3, p.betrag, fmt=NUM)
            if p.aus:
                x.c(r, 4, 0.0, fmt=NUM, i=True, color=GRAU_T, strike=True,
                    comment=f"Nicht einbezogen (zugeordnet wären: {fmt(p.sachbezug)})")
            elif p.hand is not None:
                x.c(r, 4, p.hand, fmt=NUM, b=True, color=ROT,
                    comment=f"Von Hand korrigiert (automatisch zugeordnet: {fmt(p.sachbezug)})")
            else:
                x.c(r, 4, p.sachbezug, f=f'SUMIFS({rng(sb["betrag"])},{rng(sb["dn"])},{dn_krit},{rng(sb["kst"])},A{r}&"")',
                    fmt=NUM0, b=bool(p.sachbezug), fill=GELB if p.sachbezug else None)
            x.c(r, 5, round(p.betrag + p.sb, 2), f=f"C{r}+D{r}", fmt=NUM)
            x.c(r, 6, p.bu, fmt=NUM0, b=bool(p.bu), fill=BLAU if p.bu else None)
            x.c(r, 7, p.fr, fmt=NUM0, b=bool(p.fr), fill=BLAU if p.fr else None)
            x.c(r, 8, round(p.betrag + p.sb - p.bu - p.fr, 2), f=f"E{r}-F{r}-G{r}", fmt=NUM)
            x.unten(r)
            x.r += 1
        r = d.summen_zeile = x.r
        x.c(r, 2, f"Summe DN {d.dn}", b=True)
        b_, s_ = sum(p.betrag for p in d.posten), sum(p.sb for p in d.posten)
        u_, f_ = sum(p.bu for p in d.posten), sum(p.fr for p in d.posten)
        for c, v in enumerate((b_, s_, b_ + s_, u_, f_, b_ + s_ - u_ - f_), 3):
            col = "CDEFGH"[c - 3]
            x.c(r, c, round(v, 2), f=f"SUM({col}{r1}:{col}{r - 1})" if r > r1 else "0", fmt=NUM, b=True)
        x.fuellen(r, GRAU_F)
        summen.append(r)
        x.r += 2
    r = r_g = x.r
    x.c(r, 1, "Gesamt alle Dienstnehmer", b=True, sz=10)
    x.verbinden(r, 1, 2)
    for c, v in enumerate((e.betrag, e.sachbezug, round(e.betrag + e.sachbezug, 2), e.bu, e.fr, e.gesamt_inkl), 3):
        col = "CDEFGH"[c - 3]
        x.c(r, c, v, f="+".join(f"{col}{y}" for y in summen) or "0", fmt=NUM, b=True, sz=9.5)
    x.oben(r, Side(style="medium", color="000000"))
    ws.row_dimensions[r].height = 18
    x.r += 1
    # Teilsummen nach Länge der Kostenstellennummer (4-/5-stellig)
    erste = min((p.zeile for d in e.dienstnehmer for p in d.posten), default=r)
    letzte = max((p.zeile for d in e.dienstnehmer for p in d.posten), default=r)
    for g in e.nach_stellen():
        rr = x.r
        x.c(rr, 1, g["text"] + f" – {g['anzahl']} KST", sz=9, i=True)
        x.verbinden(rr, 1, 2)
        A = f"$A${erste}:$A${letzte}"
        for c, v in enumerate((g["betrag"], g["sachbezug"], g["summe"], g["bu"], g["fr"], g["end"]), 3):
            col = "CDEFGH"[c - 3]
            if g["stellen"] in (4, 5):
                f = f'SUMPRODUCT(--(LEN({A}&"")={g["stellen"]}),--ISNUMBER({A}),{col}${erste}:{col}${letzte})'
            else:
                f = None
            x.c(rr, c, v, f=f, fmt=NUM, sz=9, i=True)
        x.unten(rr)
        x.r += 1
    x.r += 1
    zus = " abzgl. nicht einbez. DN" if e.ausgenommen else ""
    zeilen = []
    if e.gesamt_liste is not None:
        gz = e.bezug.get("gesamt")
        ref = ("'" + gz[0].replace("'", "''") + "'!" + gz[1]) if gz else None
        if ref and e.aus_betrag:
            ref += f"-{e.aus_betrag!r}"
        zeilen.append(("Kontrolle Betrag lt. „Kostenstellenliste Gesamt“" + zus, round(e.gesamt_liste - e.aus_betrag, 2),
                       e.betrag, ref, "C", r_g))
    if e.sachbezug_liste is not None:
        ref = (q + sb["summe"]) if sb.get("summe") else None
        if ref and e.aus_sachbezug:
            ref += f"-{e.aus_sachbezug!r}"
        korr = " (Sachbezug von Hand korrigiert)" if abs(e.sachbezug - e.sachbezug_auto) >= 0.005 else ""
        zeilen.append(("Kontrolle Sachbezug lt. „Kostenstellen Sachbezug“" + zus + korr,
                       round(e.sachbezug_liste - e.aus_sachbezug, 2), e.sachbezug, ref, "D", r_g))
    status_zeilen(x, zeilen)
    x.r += 1
    x.abschnitt("Bezugsumwandlung und Firmenradl")
    x.kopf(["DN", "Name", "Kostenstelle", "Bez.umw.", "Firmenradl", "Abzug"], rechts_ab=4)
    r1 = x.r
    for z in e.zusatz:
        r = x.r
        x.c(r, 1, int(z["dn"]) if z["dn"].isdigit() else z["dn"], h="left")
        x.c(r, 2, z["name"])
        x.c(r, 3, int(z["kst"]) if z["kst"].isdigit() else z["kst"], h="left")
        x.c(r, 4, z["bu"], fmt=NUM)
        x.c(r, 5, z["fr"], fmt=NUM)
        x.c(r, 6, round(z["bu"] + z["fr"], 2), f=f"D{r}+E{r}", fmt=NUM)
        x.unten(r, c2=6)
        x.r += 1
    r = x.r
    x.c(r, 2, "Summe", b=True)
    su, sf = round(sum(z["bu"] for z in e.zusatz), 2), round(sum(z["fr"] for z in e.zusatz), 2)
    for c, v in ((4, su), (5, sf), (6, round(su + sf, 2))):
        col = "DEF"[c - 4]
        x.c(r, c, v, f=f"SUM({col}{r1}:{col}{r - 1})" if r > r1 else "0", fmt=NUM, b=True)
    x.fuellen(r, GRAU_F, 1, 6)
    x.r += 2
    for text, f, v, fett in (("Gesamt alle Dienstnehmer (Betrag + Sachbezug)", f"E{r_g}", round(e.betrag + e.sachbezug, 2), False),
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
    if e.ausgenommen:
        x.r += 1
        x.text("Nicht einbezogene Dienstnehmer (komplett herausgenommen): " + "; ".join(
            f"DN {a['dn']} {a['name']} (Betrag {fmt(a['betrag'])}, Sachbezug {fmt(a['sachbezug'])})"
            for a in e.ausgenommen), color="666666", hoehe=12 * (1 + len(e.ausgenommen) // 2))
    for w in e.warnungen:
        x.text("⚠ " + w, color=ORANGE, hoehe=24 if len(w) > 110 else None)
    x.druck(titel_blatt)
    return ws, x.cache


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
    teil = Table([[Paragraph(g["text"] + f" – {g['anzahl']} KST", st_l), "", fmt(g["betrag"]), fmt(g["sachbezug"]),
                   fmt(g["summe"]), fmt(g["bu"]), fmt(g["fr"]), fmt(g["end"])] for g in e.nach_stellen()], colWidths=w)
    teil.setStyle(TableStyle([("FONT", (0, 0), (-1, -1), F, 8.5), ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
                              ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                              ("LINEBELOW", (0, 0), (-1, -1), 0.3, colors.HexColor("#cccccc"))]
                             + [("SPAN", (0, i), (1, i)) for i in range(len(e.nach_stellen()))]))
    story.append(teil)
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
