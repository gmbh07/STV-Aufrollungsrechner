"""Ablage der importierten PDFs und Erzeugung der Auswertungen.

Struktur unter DATA_DIR:
  eingang/                 hier abgelegte PDFs werden automatisch importiert (Samba-Freigabe)
  fehler/                  nicht lesbare PDFs + .txt mit Fehlermeldung
  archiv/<typ>/<konto>/<JJJJ-MM>/  importierte PDFs + .json (typ: oegk | lohnarten; konto '-' wenn keins)
  auswertungen/            erzeugte Excel- und PDF-Auswertungen
"""
from __future__ import annotations

import json
import logging
import os
import re
import shutil
import threading
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Optional

from .compare import MonatsVergleich, fmt, vergleiche
from .parser import TYPES, Abrechnung, ParseError, month_key, parse_pdf
from . import report

log = logging.getLogger("oegk")

DATA_DIR = Path(os.environ.get("OEGK_DATA", "/srv/oegk/data"))
LOCK = threading.RLock()


def d(name: str) -> Path:
    p = DATA_DIR / name
    p.mkdir(parents=True, exist_ok=True)
    return p


def safe(s: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", s).strip("_") or "x"


@dataclass
class Version:
    pfad: Path          # PDF im Archiv
    ab: Abrechnung

    @property
    def id(self) -> str:
        return self.pfad.stem

    @property
    def druck_dt(self) -> Optional[datetime]:
        return datetime.fromisoformat(self.ab.druck) if self.ab.druck else None


def _version_sort_key(v: Version):
    # Ohne Druckzeitpunkt: Importzeit als Ersatz
    return v.druck_dt or datetime.fromtimestamp(v.pfad.stat().st_mtime)


def key_for(ab: Abrechnung) -> str:
    """Ablageschlüssel 'typ/konto' (Lohnartenliste hat kein Beitragskonto -> '-')."""
    return f"{ab.typ}/{safe(ab.konto) if ab.konto else '-'}"


def _kdir(key: str) -> Path:
    typ, _, konto = key.partition("/")
    return d("archiv") / safe(typ) / (safe(konto) if konto != "-" else "-")


def _mdir(key: str, monat: str) -> Path:
    return _kdir(key) / f"{monat[3:]}-{monat[:2]}"


def migrieren() -> None:
    """Ablage der ersten Version (archiv/<konto>/<JJJJ-MM>) nach archiv/oegk/<konto>/ verschieben."""
    base = d("archiv")
    for p in base.iterdir():
        if p.is_dir() and p.name not in TYPES and p.name.isdigit():
            ziel = base / "oegk" / p.name
            ziel.parent.mkdir(parents=True, exist_ok=True)
            if not ziel.exists():
                shutil.move(str(p), ziel)
                log.info("Ablage migriert: %s -> %s", p, ziel)


def import_pdf(src: Path, orig_name: str) -> dict:
    """Importiert ein PDF. Liefert Status-Dict für die Oberfläche."""
    with LOCK:
        try:
            ab = parse_pdf(str(src), dateiname=orig_name)
        except ParseError as e:
            return {"datei": orig_name, "status": "fehler", "text": str(e)}
        except Exception as e:  # noqa: BLE001
            log.exception("Parserfehler")
            return {"datei": orig_name, "status": "fehler", "text": f"Unerwarteter Fehler: {e}"}

        key = key_for(ab)
        res = {"datei": orig_name, "typ": TYPES[ab.typ]["titel"], "konto": ab.konto, "monate": ab.monate,
               "druck": ab.druck, "warnungen": ab.warnungen, "status": "ok"}
        neu_importiert = False
        for monat in ab.monate:
            mdir = _mdir(key, monat)
            mdir.mkdir(parents=True, exist_ok=True)
            dupe = None
            for j in mdir.glob("*.json"):
                other = Abrechnung.from_json(json.loads(j.read_text(encoding="utf-8")))
                if other.sha256 == ab.sha256:
                    dupe = f"identische Datei bereits vorhanden ({other.dateiname})"
                    break
                if other.content_hash() == ab.content_hash() and other.druck == ab.druck:
                    dupe = f"gleicher Inhalt und Druckzeitpunkt wie {other.dateiname}"
                    break
            if dupe:
                res["status"] = "duplikat"
                res["text"] = dupe
                continue
            stamp = (ab.druck or datetime.now().isoformat(timespec="minutes")).replace(":", "").replace("-", "")
            stem = f"{stamp}_{ab.sha256[:8]}"
            shutil.copy2(src, mdir / f"{stem}.pdf")
            (mdir / f"{stem}.json").write_text(json.dumps(ab.to_json(), ensure_ascii=False, indent=1),
                                               encoding="utf-8")
            neu_importiert = True
        if neu_importiert:
            res["status"] = "ok"
            res.pop("text", None)
            for jahr in {m[3:] for m in ab.monate}:
                try:
                    erzeuge_jahresauswertung(key, jahr)
                    erzeuge_inkl_aufrollungen(key)
                    erzeuge_kontrollrechnung()
                except Exception as e:  # noqa: BLE001
                    log.exception("Auswertung fehlgeschlagen")
                    res["warnungen"] = res["warnungen"] + [f"Auswertung konnte nicht erstellt werden: {e}"]
        return res


def listen() -> list[str]:
    """Alle Ablageschlüssel 'typ/konto', ÖGK zuerst."""
    out = []
    for typ in TYPES:
        tdir = d("archiv") / typ
        if tdir.is_dir():
            out += [f"{typ}/{p.name}" for p in sorted(tdir.iterdir()) if p.is_dir()]
    return out


def monate(key: str) -> list[str]:
    base = _kdir(key)
    if not base.exists():
        return []
    out = []
    for p in base.iterdir():
        if p.is_dir() and re.match(r"^\d{4}-\d{2}$", p.name) and any(p.glob("*.json")):
            out.append(f"{p.name[5:]}.{p.name[:4]}")
    return sorted(out, key=month_key)


def versionen(key: str, monat: str, roh: bool = False) -> list[Version]:
    """Versionen eines Monats; leere Felder werden mit bestätigten Korrekturen ergänzt
    (roh=True: Werte genau wie im PDF)."""
    vs = []
    korr = {} if roh else korrekturen()
    for j in _mdir(key, monat).glob("*.json"):
        ab = Abrechnung.from_json(json.loads(j.read_text(encoding="utf-8")))
        for r in ab.rows:
            for c in ab.cols:
                if r.get(c) is None:
                    k = (key, r.monat, r.dn, c)
                    if k in korr and korr[k] is not None:
                        r.werte[c] = korr[k]
                        r.korrigiert.append(c)
        vs.append(Version(j.with_suffix(".pdf"), ab))
    vs.sort(key=_version_sort_key)
    return vs


# ---------------------------------------------------------------- leere Felder: Abfrage + Eingabe
def _korr_datei() -> Path:
    return DATA_DIR / "korrekturen.json"


def korrekturen() -> dict:
    """(key, monat, dn, spalte) -> Wert (float) oder None (= Feld bleibt bewusst leer)."""
    p = _korr_datei()
    if not p.exists():
        return {}
    try:
        return {(e["key"], e["monat"], str(e["dn"]), e["spalte"]): e["wert"]
                for e in json.loads(p.read_text(encoding="utf-8"))}
    except (ValueError, KeyError, TypeError):
        log.warning("korrekturen.json unlesbar – wird ignoriert")
        return {}


def vorschlag(typ: str, r, col: str) -> float:
    """Rechnerischer Vorschlag für ein leeres Feld."""
    v = r.val
    if typ == "oegk":
        if col == "gesamt":
            return round(v("bv") + v("ecard") + v("betrag"), 2)
        if col == "betrag" and r.get("gesamt") is not None:
            return round(v("gesamt") - v("bv") - v("ecard"), 2)
    if typ == "lohnarten":
        if col == "dg_gesamt":
            return round(v("sv_dg") + v("mv_dg") + v("kommst") + v("db"), 2)
        if col == "ueberweisung":
            return round(v("sv_dn") + v("sv_dg") + v("mv_dg"), 2)
    return 0.0


def quellen(key: str, monat: str, dn: str, spalte: str) -> list[dict]:
    """In welchen Belegen (Datei, Druck, alt/neu) ist dieses Feld beim DN leer?"""
    vs = versionen(key, monat, roh=True)
    out = []
    for i, v in enumerate(vs):
        rolle = "einzige Version" if len(vs) == 1 else ("alt" if i == 0 else ("neu" if i == len(vs) - 1 else "Zwischenversion"))
        for r in v.ab.rows:
            if r.monat == monat and r.dn == dn and r.get(spalte) is None and not r.is_zero():
                out.append({"datei": v.ab.dateiname or v.id, "druck": v.ab.druck, "rolle": rolle})
                break
    return out


def gruppiere_felder(felder: list[dict]) -> list[dict]:
    """Felder je Beleg-Art + Monat + DN zusammenfassen (eine Gruppe = ein Dienstnehmer in einer Liste)."""
    gruppen: dict = {}
    for f in felder:
        g = gruppen.setdefault((f["key"], month_key(f["monat"]), f["dn"]), {
            "key": f["key"], "titel": f["titel"], "monat": f["monat"], "dn": f["dn"], "name": f["name"],
            "werte": f["werte"], "quellen": quellen(f["key"], f["monat"], f["dn"], f["spalte"]), "felder": []})
        g["felder"].append(f)
    return [gruppen[k] for k in sorted(gruppen)]


def offene_felder() -> list[dict]:
    """Leere Felder bei Dienstnehmern mit sonstigen Beträgen, die noch nicht bestätigt sind.
    Zeilen ganz ohne Beträge (alles 0/leer) werden nicht abgefragt."""
    korr = korrekturen()
    out, gesehen = [], set()
    for key in listen():
        typ = key.split("/")[0]
        for m in monate(key):
            for v in versionen(key, m, roh=True):
                for r in v.ab.rows:
                    if r.is_zero():
                        continue
                    leer = [c for c in v.ab.cols if r.get(c) is None]
                    for c in leer:
                        k = (key, r.monat, r.dn, c)
                        if k in korr or k in gesehen:
                            continue
                        gesehen.add(k)
                        # Vorschlag mit bereits ergänzten Nachbarfeldern rechnen (Betrag vor Gesamt)
                        tmp = type(r)(r.monat, r.dn, r.name, dict(r.werte))
                        for c2 in leer:
                            if c2 != c and (key, r.monat, r.dn, c2) in korr and korr[(key, r.monat, r.dn, c2)] is not None:
                                tmp.werte[c2] = korr[(key, r.monat, r.dn, c2)]
                        if c == "gesamt" and "betrag" in leer and "betrag" not in tmp.werte:
                            tmp.werte["betrag"] = vorschlag(typ, tmp, "betrag")
                        out.append({"key": key, "typ": typ, "titel": TYPES[typ]["titel"], "monat": r.monat,
                                    "dn": r.dn, "name": r.name, "spalte": c,
                                    "label": TYPES[typ]["labels"][c],
                                    "werte": {TYPES[typ]["labels"][x]: r.get(x) for x in v.ab.cols},
                                    "vorschlag": vorschlag(typ, tmp, c)})
    return out


def erledigte_felder() -> list[dict]:
    """Bereits beantwortete Abfragen zu leeren Feldern (zum erneuten Prüfen/Ändern)."""
    out = []
    for (key, monat, dn, spalte), wert in sorted(korrekturen().items()):
        typ = key.split("/")[0]
        if typ not in TYPES or key not in listen():
            continue
        name, werte = "", {}
        for v in versionen(key, monat, roh=True):
            for r in v.ab.rows:
                if r.monat == monat and r.dn == dn:
                    name = r.name
                    werte = {TYPES[typ]["labels"][x]: r.get(x) for x in v.ab.cols}
        out.append({"key": key, "typ": typ, "titel": TYPES[typ]["titel"], "monat": monat, "dn": dn, "name": name,
                    "spalte": spalte, "label": TYPES[typ]["labels"].get(spalte, spalte), "werte": werte,
                    "wert": wert})
    return out


def korrektur_setzen(key: str, monat: str, dn: str, spalte: str, wert: Optional[float],
                     entfernen: bool = False) -> None:
    """entfernen=True öffnet die Abfrage wieder (Feld gilt wieder als ungeprüft)."""
    with LOCK:
        korr = korrekturen()
        if entfernen:
            korr.pop((key, monat, str(dn), spalte), None)
        else:
            korr[(key, monat, str(dn), spalte)] = wert
        _korr_datei().write_text(json.dumps(
            [{"key": k[0], "monat": k[1], "dn": k[2], "spalte": k[3], "wert": w} for k, w in sorted(korr.items(),
             key=lambda x: (x[0][0], x[0][1], x[0][2], x[0][3]))], indent=1, ensure_ascii=False), encoding="utf-8")
    alle_neu_erzeugen()


def version_loeschen(key: str, monat: str, vid: str) -> bool:
    with LOCK:
        mdir = _mdir(key, monat)
        ok = False
        for ext in (".pdf", ".json"):
            p = mdir / f"{safe(vid)}{ext}"
            if p.exists():
                p.unlink()
                ok = True
        if mdir.exists() and not any(mdir.iterdir()):
            mdir.rmdir()
        if ok:
            erzeuge_jahresauswertung(key, monat[3:])
            erzeuge_inkl_aufrollungen(key)
        return ok


def monatsvergleich(key: str, monat: str, alt_id: str | None = None,
                    neu_id: str | None = None) -> Optional[MonatsVergleich]:
    vs = versionen(key, monat)
    if len(vs) < 2:
        return None
    by_id = {v.id: v for v in vs}
    alt = by_id.get(alt_id) if alt_id else vs[0]
    neu = by_id.get(neu_id) if neu_id else vs[-1]
    if alt is None or neu is None or alt.id == neu.id:
        return None
    if _version_sort_key(alt) > _version_sort_key(neu):
        alt, neu = neu, alt
    return vergleiche(alt.ab, neu.ab, monat)


def _stem(key: str) -> str:
    typ, _, konto = key.partition("/")
    return TYPES[typ]["datei"] + (f"_{konto}" if konto and konto != "-" else "")


def erzeuge_jahresauswertung(key: str, jahr: str) -> list[Path]:
    """Vergleicht je Monat älteste mit neuester Version und schreibt XLSX + PDF."""
    with LOCK:
        vgl = []
        for m in monate(key):
            if m.endswith(jahr):
                mv = monatsvergleich(key, m)
                if mv is not None:
                    vgl.append(mv)
        out = d("auswertungen")
        stem = f"{_stem(key)}_{jahr}_Differenzen_Aufrollung"
        xlsx, pdf = out / f"{stem}.xlsx", out / f"{stem}.pdf"
        if not vgl:
            for p in (xlsx, pdf):
                if p.exists():
                    p.unlink()
            return []
        report.write_xlsx(vgl, xlsx, jahr)
        report.write_pdf(vgl, pdf, jahr)
        log.info("Auswertung erzeugt: %s", stem)
        return [xlsx, pdf]


def erzeuge_monatsauswertung(key: str, monat: str, alt_id: str, neu_id: str) -> Optional[list[Path]]:
    mv = monatsvergleich(key, monat, alt_id, neu_id)
    if mv is None:
        return None
    out = d("auswertungen") / "einzeln"
    out.mkdir(parents=True, exist_ok=True)
    stem = f"{_stem(key)}_{monat[3:]}-{monat[:2]}_{safe(alt_id)}_vs_{safe(neu_id)}"
    xlsx, pdf = out / f"{stem}.xlsx", out / f"{stem}.pdf"
    report.write_xlsx([mv], xlsx, monat)
    report.write_pdf([mv], pdf, monat)
    return [xlsx, pdf]


# ---------------------------------------------------------------- bereits verrechnete Aufrollungen
def _verrechnet_datei() -> Path:
    return DATA_DIR / "bereits_verrechnet.json"


def verrechnet() -> set[tuple[str, str]]:
    """(Monat, DN) von Aufrollungsdifferenzen, die schon früher verrechnet wurden.
    Gilt für alle Listenarten und wird in der Abrechnung inkl. Aufrollungen weggelassen."""
    p = _verrechnet_datei()
    if not p.exists():
        return set()
    try:
        return {(e["monat"], str(e["dn"])) for e in json.loads(p.read_text(encoding="utf-8"))}
    except (ValueError, KeyError, TypeError):
        log.warning("bereits_verrechnet.json unlesbar – wird ignoriert")
        return set()


def verrechnet_umschalten(monat: str, dn: str) -> bool:
    with LOCK:
        v = verrechnet()
        k = (monat, str(dn))
        an = k not in v
        v = v | {k} if an else v - {k}
        _verrechnet_datei().write_text(json.dumps([{"monat": m, "dn": n} for m, n in sorted(v)], indent=1),
                                       encoding="utf-8")
        for key in listen():
            erzeuge_inkl_aufrollungen(key)
        erzeuge_kontrollrechnung()
        return an


def dn_auswahl() -> Optional[dict]:
    """Abfrage „Welche Dienstnehmer sollen berücksichtigt werden?“ über alle Listenarten:
    je aufgerolltem Monat + DN eine Zeile mit den Differenzen aus ÖGK und Lohnartenliste."""
    zeilen: dict = {}
    spalten, lauf = [], None
    for key in listen():
        pl = pruefliste(key)
        if not pl:
            continue
        typ = key.split("/")[0]
        label = f"{TYPES[typ]['titel']} {TYPES[typ]['labels'][TYPES[typ]['haupt']]}"
        if label not in spalten:
            spalten.append(label)
        lauf = pl["monat"]
        for e in pl["eintraege"]:
            z = zeilen.setdefault((int(e["dn"]) if e["dn"].isdigit() else 0, e["dn"], month_key(e["monat"])), {
                "monat": e["monat"], "dn": e["dn"], "name": e["name"], "diffs": {}, "verrechnet": e["verrechnet"]})
            z["diffs"][label] = e["diff"]
    # nur Dienstnehmer vorschlagen, bei denen sich durch die Aufrollung tatsächlich etwas geändert hat
    zeilen = {k: z for k, z in zeilen.items() if any(abs(v or 0) >= 0.005 for v in z["diffs"].values())}
    if not zeilen:
        return None
    liste = [zeilen[k] for k in sorted(zeilen)]
    summen = {s_: round(sum(z["diffs"].get(s_, 0) for z in liste if not z["verrechnet"]), 2) for s_ in spalten}
    monate_ = sorted({z["monat"] for z in liste}, key=month_key)
    return {"lauf": lauf, "spalten": spalten, "zeilen": liste, "summen": summen, "monate": monate_}


def dn_auswahl_setzen(beruecksichtigt: set[tuple[str, str]]) -> None:
    """Alle DN der Abfrage, die NICHT angehakt sind, gelten als „bereits verrechnet“."""
    a = dn_auswahl()
    if not a:
        return
    with LOCK:
        alle = {(z["monat"], z["dn"]) for z in a["zeilen"]}
        v = (verrechnet() - alle) | (alle - beruecksichtigt)
        _verrechnet_datei().write_text(json.dumps([{"monat": m, "dn": n} for m, n in sorted(v)], indent=1),
                                       encoding="utf-8")
        for key in listen():
            erzeuge_inkl_aufrollungen(key)
        erzeuge_kontrollrechnung()


def pruefliste(key: str) -> Optional[dict]:
    """Alle Aufrollungsdifferenzen des aktuellen Abrechnungslaufs mit Status (für die Abfrage)."""
    ms = monate(key)
    if not ms:
        return None
    vs_akt = versionen(key, ms[-1])
    if len(vs_akt) != 1 or not vs_akt[0].ab.druck:
        return None
    lauf, weg, haupt = vs_akt[0].ab.druck[:7], verrechnet(), TYPES[key.split("/")[0]]["haupt"]
    eintraege = []
    for m in ms[:-1]:
        mv = monatsvergleich(key, m)
        if mv is None or (mv.neu.druck or "")[:7] != lauf:
            continue
        for z in mv.zeilen:
            eintraege.append({"monat": m, "dn": z.dn, "name": z.name, "diff": z.diff(haupt),
                              "verrechnet": (m, z.dn) in weg})
    if not eintraege:
        return None
    return {"monat": ms[-1], "eintraege": eintraege,
            "summe": round(sum(e["diff"] for e in eintraege if not e["verrechnet"]), 2)}


def inkl_daten(key: str):
    """(basis_ab, aktueller Monat, Vergleiche, ausgelassen) für die Abrechnung inkl. Aufrollungen, sonst None."""
    ms = monate(key)
    if not ms:
        return None
    aktuell = ms[-1]
    vs_akt = versionen(key, aktuell)
    if len(vs_akt) != 1:   # neuester Monat ist selbst aufgerollt -> keine laufende Abrechnung vorhanden
        return None
    basis = vs_akt[0]
    if not basis.ab.druck:
        return None
    lauf = basis.ab.druck[:7]
    vgl, weg, ausgelassen = [], verrechnet(), []
    for m in ms[:-1]:
        mv = monatsvergleich(key, m)
        if mv is None or (mv.neu.druck or "")[:7] != lauf:
            continue
        for z in mv.zeilen:
            if (m, z.dn) in weg:
                ausgelassen.append((m, z))
        mv.zeilen = [z for z in mv.zeilen if (m, z.dn) not in weg]
        if mv.zeilen:
            vgl.append(mv)
    if not vgl:
        return None
    return basis.ab, aktuell, vgl, ausgelassen


def erzeuge_inkl_aufrollungen(key: str) -> list[Path]:
    """Aktuelle Abrechnung (neuester Monat) + Differenzen aller Aufrollungen, die im selben
    Kalendermonat neu gedruckt wurden wie die aktuelle Liste (gleicher Abrechnungslauf)."""
    with LOCK:
        out = d("auswertungen")
        for alt in out.glob(f"{_stem(key)}_*_inkl_Aufrollungen.*"):
            alt.unlink()
        dat = inkl_daten(key)
        if not dat:
            return []
        basis_ab, aktuell, vgl, ausgelassen = dat
        stem = f"{_stem(key)}_{aktuell[3:]}-{aktuell[:2]}_inkl_Aufrollungen"
        xlsx, pdf = out / f"{stem}.xlsx", out / f"{stem}.pdf"
        offen = [o for o in offene_felder() if o["key"] == key and o["monat"] == aktuell]
        report.write_inkl(basis_ab, aktuell, vgl, xlsx, pdf, ausgelassen, offen)
        log.info("Auswertung erzeugt: %s", stem)
        return [xlsx, pdf]


def alle_neu_erzeugen() -> None:
    for k in listen():
        for jahr in {m[3:] for m in monate(k)}:
            erzeuge_jahresauswertung(k, jahr)
        erzeuge_inkl_aufrollungen(k)
    erzeuge_kontrollrechnung()


def auswertungen() -> list[Path]:
    return sorted((p for p in d("auswertungen").glob("*.*") if p.suffix in (".xlsx", ".pdf")),
                  key=lambda p: p.name)


def berichte() -> list[dict]:
    """Auswertungen je Bericht gruppiert (Excel + PDF nebeneinander), mit lesbarem Titel."""
    gruppen: dict[str, dict] = {}
    for p in auswertungen():
        g = gruppen.setdefault(p.stem, {"stem": p.stem, "titel": _titel(p.stem), "xlsx": None, "pdf": None,
                                         "zeit": 0.0, "art": _art(p.stem)})
        g["xlsx" if p.suffix == ".xlsx" else "pdf"] = p.name
        g["zeit"] = max(g["zeit"], p.stat().st_mtime)
    reihenfolge = {"inkl": 0, "diff": 1, "kontrolle": 2, "": 3}
    return sorted(gruppen.values(), key=lambda g: (reihenfolge[g["art"]], g["titel"]))


def _art(stem: str) -> str:
    if "_inkl_Aufrollungen" in stem:
        return "inkl"
    if stem.endswith("_Differenzen_Aufrollung"):
        return "diff"
    if stem.startswith("Kontrollrechnung"):
        return "kontrolle"
    return ""


def _titel(stem: str) -> str:
    m = re.match(r"OEGK_(\w+?)_(\d{4})-(\d{2})_inkl_Aufrollungen$", stem)
    if m:
        return f"ÖGK-Abrechnung {m.group(3)}.{m.group(2)} inkl. Aufrollungen (Beitragskonto {m.group(1)})"
    m = re.match(r"Lohnartenliste_(\d{4})-(\d{2})_inkl_Aufrollungen$", stem)
    if m:
        return f"DN-Lohnartenliste {m.group(2)}.{m.group(1)} inkl. Aufrollungen"
    m = re.match(r"OEGK_(\w+?)_(\d{4})_Differenzen_Aufrollung$", stem)
    if m:
        return f"ÖGK-Abrechnung {m.group(2)} – Differenzen alt/neu (Beitragskonto {m.group(1)})"
    m = re.match(r"Lohnartenliste_(\d{4})_Differenzen_Aufrollung$", stem)
    if m:
        return f"DN-Lohnartenliste {m.group(1)} – Differenzen alt/neu"
    m = re.match(r"Kontrollrechnung_OEGK_Lohnarten_([\d-]+)$", stem)
    if m:
        return f"Kontrollrechnung ÖGK ↔ Lohnartenliste {m.group(1)}"
    return stem.replace("_", " ")


# ---------------------------------------------------------------- Neue Abrechnung / frühere Abrechnungen
ABLAGE = {"archiv": "abgeschlossen", "papierkorb": "papierkorb"}
PAPIERKORB_TAGE = int(os.environ.get("OEGK_PAPIERKORB_TAGE", "30"))
_ARBEITSDATEN = ("archiv", "auswertungen", "bereits_verrechnet.json", "korrekturen.json", "kostenstellen", "geladen.json")


def _hat_daten() -> bool:
    return any(p.is_file() for p in d("archiv").rglob("*.pdf")) or bool(auswertungen()) \
        or any((DATA_DIR / "kostenstellen").glob("*/meta.json"))


def neue_abrechnung(archivieren: bool = True) -> Optional[str]:
    """Aktuelle Abrechnung beiseitelegen und mit leerem Stand neu beginnen.
    archivieren=True  -> „Frühere Abrechnungen“ (dauerhaft, wiederherstellbar)
    archivieren=False -> Papierkorb (PAPIERKORB_TAGE lang wiederherstellbar, danach gelöscht)
    Es wird nichts sofort gelöscht."""
    with LOCK:
        if not _hat_daten():
            return None
        alle_monate = sorted({m for k in listen() for m in monate(k)}, key=month_key)
        stamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
        label = alle_monate[-1].replace(".", "-") if alle_monate else "leer"
        ziel = d(ABLAGE["archiv" if archivieren else "papierkorb"]) / f"{stamp}_{label}"
        n = 2
        while ziel.exists():                       # zwei Abschlüsse in derselben Sekunde
            ziel = ziel.with_name(f"{stamp}-{n}_{label}")
            n += 1
        ziel.mkdir(parents=True)
        for name in _ARBEITSDATEN:
            src = DATA_DIR / name
            if src.exists():
                shutil.move(str(src), str(ziel / name))
        gl = geladen(ziel)
        (ziel / "info.json").write_text(json.dumps({
            "erstellt": datetime.now().isoformat(timespec="seconds"), "monate": alle_monate,
            "archiviert": archivieren, "korrigiert_aus": gl}, ensure_ascii=False, indent=1), encoding="utf-8")
        d("archiv"), d("auswertungen")
        LETZTE_EINGANG.clear()
        log.info("Neue Abrechnung begonnen – bisherige nach %s", ziel)
        return ziel.name


def fruehere(art: str = "archiv") -> list[dict]:
    out = []
    base = d(ABLAGE[art])
    for p in sorted(base.iterdir(), reverse=True):
        if not p.is_dir():
            continue
        try:
            info = json.loads((p / "info.json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            info = {}
        dateien = sorted(x.name for x in (p / "auswertungen").glob("*.*") if x.suffix in (".xlsx", ".pdf")) \
            if (p / "auswertungen").is_dir() else []
        berichte = {}
        for n in dateien:
            stem, suf = n.rsplit(".", 1)
            berichte.setdefault(stem, {"titel": _titel(stem), "xlsx": None, "pdf": None})[suf] = n
        for meta in sorted((p / "kostenstellen").glob("*/meta.json")) if (p / "kostenstellen").is_dir() else []:
            try:
                mk = json.loads(meta.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                continue
            rel = meta.parent.relative_to(p).as_posix()          # kostenstellen/<id>
            if not mk.get("xlsx"):
                continue
            zus = {"wb": " WB", "jahr": " - Jährlich"}.get(mk.get("art", ""), "")
            berichte[rel] = {"titel": f"Kostenstellenliste{zus}: {mk.get('original', '')}",
                             "xlsx": f"{rel}/{mk['xlsx']}", "pdf": f"{rel}/{mk['pdf']}"}
        out.append({"name": p.name, "erstellt": info.get("erstellt", ""), "monate": info.get("monate", []),
                    "korrigiert_aus": info.get("korrigiert_aus"), "eingaben": eingaben(p),
                    "berichte": list(berichte.values()),
                    "belege": sum(1 for _ in (p / "archiv").rglob("*.pdf")) if (p / "archiv").is_dir() else 0})
    return out


def ablage_pfad(art: str, name: str) -> Optional[Path]:
    if art not in ABLAGE or not re.fullmatch(r"[\w.-]+", name):
        return None
    p = DATA_DIR / ABLAGE[art] / name
    return p if p.is_dir() else None


def wiederherstellen(art: str, name: str) -> bool:
    """Frühere Abrechnung wieder zur aktuellen machen (die aktuelle wird vorher archiviert)."""
    with LOCK:
        src = ablage_pfad(art, name)
        if not src:
            return False
        neue_abrechnung(archivieren=True)
        for n in _ARBEITSDATEN:
            ziel = DATA_DIR / n
            if (src / n).exists():
                if ziel.is_dir():
                    shutil.rmtree(ziel)        # leer – wurde gerade archiviert
                elif ziel.exists():
                    ziel.unlink()
                shutil.move(str(src / n), str(ziel))
        shutil.rmtree(src)
        d("archiv"), d("auswertungen")
    alle_neu_erzeugen()
    return True


def eingaben(basis: Path) -> dict:
    """Zählt die manuellen Eingaben eines Abrechnungsstands (aktuell = DATA_DIR oder ein Archivordner)."""
    def _json(p, leer):
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return leer
    k = _json(basis / "korrekturen.json", {})
    out = {"felder": len(k) if isinstance(k, (list, dict)) else 0,
           "verrechnet": len(_json(basis / "bereits_verrechnet.json", [])), "kst": []}
    for meta in sorted((basis / "kostenstellen").glob("*/meta.json")) if (basis / "kostenstellen").is_dir() else []:
        m = _json(meta, {})
        if m.get("art") in ("wb", "jahr"):
            out["kst"].append({"art": m["art"], "id": meta.parent.name, "original": m.get("original", ""),
                               "zusatz": len(m.get("zusatz") or []), "korrektur": len(m.get("korrektur") or []),
                               "ausgenommen": len(m.get("ausgenommen") or [])})
    return out


def geladen(basis: Optional[Path] = None) -> Optional[dict]:
    """Info, aus welchem Archiv der aktuelle Stand zum Korrigieren geladen wurde (sonst None)."""
    p = (basis or DATA_DIR) / "geladen.json"
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def laden(art: str, name: str) -> bool:
    """Archivierte Abrechnung als Kopie zur aktuellen machen, um sie samt manueller Eingaben zu korrigieren.
    Der Archivstand bleibt unverändert erhalten; eine gerade laufende Abrechnung wird vorher archiviert."""
    with LOCK:
        src = ablage_pfad(art, name)
        if not src:
            return False
        neue_abrechnung(archivieren=True)
        for n in _ARBEITSDATEN:
            ziel = DATA_DIR / n
            if ziel.is_dir():
                shutil.rmtree(ziel)
            elif ziel.exists():
                ziel.unlink()
            if n == "geladen.json":
                continue
            if (src / n).is_dir():
                shutil.copytree(src / n, ziel)
            elif (src / n).exists():
                shutil.copy2(src / n, ziel)
        try:
            info = json.loads((src / "info.json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            info = {}
        (DATA_DIR / "geladen.json").write_text(json.dumps({
            "art": art, "name": name, "monate": info.get("monate", []), "abgeschlossen": info.get("erstellt", ""),
            "geladen": datetime.now().isoformat(timespec="seconds")}, ensure_ascii=False, indent=1), encoding="utf-8")
        d("archiv"), d("auswertungen")
    alle_neu_erzeugen()
    return True


def papierkorb_aufraeumen() -> None:
    grenze = time.time() - PAPIERKORB_TAGE * 86400
    for p in d(ABLAGE["papierkorb"]).iterdir():
        if p.is_dir() and p.stat().st_mtime < grenze:
            shutil.rmtree(p, ignore_errors=True)
            log.info("Papierkorb: %s gelöscht (älter als %d Tage)", p.name, PAPIERKORB_TAGE)


# ---------------------------------------------------------------- Eingangsordner
def _stabil(p: Path, wartezeit: float = 3.0) -> bool:
    """Datei wird noch geschrieben? (Größe/Zeit seit letzter Änderung)"""
    try:
        st = p.stat()
    except FileNotFoundError:
        return False
    return time.time() - st.st_mtime >= wartezeit and st.st_size > 0


def eingang_verarbeiten() -> list[dict]:
    res = []
    for p in sorted(d("eingang").iterdir()):
        if not p.is_file() or p.name.startswith(".") or p.name.startswith("~"):
            continue
        if p.suffix.lower() != ".pdf":
            continue
        if not _stabil(p):
            continue
        r = import_pdf(p, p.name)
        res.append(r)
        if r["status"] == "fehler":
            ziel = d("fehler") / p.name
            shutil.move(str(p), ziel)
            ziel.with_suffix(".txt").write_text(r.get("text", ""), encoding="utf-8")
            log.warning("Import fehlgeschlagen: %s – %s", p.name, r.get("text"))
        else:
            p.unlink()
            log.info("Importiert aus Eingang: %s (%s)", p.name, r["status"])
    return res


LETZTE_EINGANG: list[dict] = []


def watcher(interval: float = 10.0) -> None:
    while True:
        try:
            r = eingang_verarbeiten()
            if r:
                LETZTE_EINGANG[:0] = [dict(x, zeit=datetime.now().strftime("%d.%m.%Y %H:%M")) for x in r]
                del LETZTE_EINGANG[50:]
        except Exception:  # noqa: BLE001
            log.exception("Fehler im Eingangsordner")
        time.sleep(interval)


def start_watcher() -> None:
    t = threading.Thread(target=watcher, name="eingang-watcher", daemon=True)
    t.start()


# ---------------------------------------------------------------- Kontrollrechnung ÖGK ↔ Lohnartenliste
ECARD_ABZIEHEN = os.environ.get("OEGK_ECARD_ABZIEHEN", "1") == "1"
LA_SUMME = ("sv_dn", "sv_dg", "mv_dg")
ECARD_MONAT = os.environ.get("OEGK_ECARD_MONAT", "11")  # E-Card-Gebühr nur in diesem Monat erlaubt


def kontrollrechnung() -> Optional[dict]:
    """Gesamt der ÖGK-Abrechnung muss SV-DN + SV-DG + MV-DG der DN-Lohnartenliste entsprechen
    (je Monat, neueste Version beider Listen, mit ergänzten leeren Feldern).
    E-Card-Gebühr gibt es nur in der ÖGK-Abrechnung -> wird (einstellbar) herausgerechnet."""
    oegk_keys = [k for k in listen() if k.startswith("oegk/")]
    la_keys = [k for k in listen() if k.startswith("lohnarten/")]
    if not oegk_keys or not la_keys:
        return None
    la_key = la_keys[0]
    out = {"ecard_abziehen": ECARD_ABZIEHEN, "monate": [], "fehler": 0}
    for ok in oegk_keys:
        for m in monate(ok):
            if m not in monate(la_key):
                continue
            o, l = versionen(ok, m)[-1], versionen(la_key, m)[-1]
            o_rows = {r.dn: r for r in o.ab.rows if r.monat == m}
            l_rows = {r.dn: r for r in l.ab.rows if r.monat == m}
            details = []
            for dn in sorted(set(o_rows) | set(l_rows), key=lambda x: int(x) if x.isdigit() else 10 ** 9):
                ro, rl = o_rows.get(dn), l_rows.get(dn)
                og = ro.val("gesamt") if ro else 0.0
                ec = ro.val("ecard") if ro else 0.0
                lw = round(sum(rl.val(c) for c in LA_SUMME), 2) if rl else 0.0
                diff = round(og - (ec if ECARD_ABZIEHEN else 0) - lw, 2) or 0.0
                ecard_falsch = m[:2] != ECARD_MONAT and abs(ec) >= 0.005
                if abs(diff) >= 0.005 or ecard_falsch:
                    hinweis = []
                    if ecard_falsch:
                        hinweis.append(f"E-Card {fmt(ec)} außerhalb November – sollte 0 sein")
                    if ro is None:
                        hinweis.append("nur in Lohnartenliste")
                    if rl is None:
                        hinweis.append("nur in ÖGK-Abrechnung")
                    if ro is not None and ro.get("gesamt") is None:
                        hinweis.append("Gesamt in ÖGK leer – siehe „Leere Felder prüfen“")
                    if not ECARD_ABZIEHEN and ec and abs(diff - ec) < 0.005:
                        hinweis.append("Differenz = E-Card-Gebühr")
                    details.append({"dn": dn, "name": (ro or rl).name, "oegk": og, "ecard": ec, "la": lw,
                                    "diff": diff, "hinweis": "; ".join(hinweis)})
            og = round(sum(r.val("gesamt") for r in o_rows.values()), 2)
            ec = round(sum(r.val("ecard") for r in o_rows.values()), 2)
            lw = round(sum(r.val(c) for r in l_rows.values() for c in LA_SUMME), 2)
            diff = round(og - (ec if ECARD_ABZIEHEN else 0) - lw, 2) or 0.0
            ecard_falsch = m[:2] != ECARD_MONAT and abs(ec) >= 0.005
            ok_ = abs(diff) < 0.005 and not details and not ecard_falsch
            out["fehler"] += 0 if ok_ else 1
            out["monate"].append({"monat": m, "konto": ok.split("/")[1], "druck_oegk": o.ab.druck,
                                  "druck_la": l.ab.druck, "oegk": og, "ecard": ec, "la": lw, "diff": diff,
                                  "ok": ok_, "ecard_falsch": ecard_falsch, "details": details})
    out["monate"].sort(key=lambda x: month_key(x["monat"]))
    # Ergebnis der Belege „inkl. Aufrollungen“ (beide Listen, gleicher Monat)
    out["inkl"] = []
    la = inkl_daten(la_key)
    for ok in oegk_keys:
        oe = inkl_daten(ok)
        if not oe or not la or oe[1] != la[1]:
            continue
        o_cols, o_rows = report.inkl_zeilen(oe[0], oe[1], oe[2])
        l_cols, l_rows = report.inkl_zeilen(la[0], la[1], la[2])
        o_tot = dict(zip(o_cols, o_rows[-1][2]))
        l_tot = dict(zip(l_cols, l_rows[-1][2]))
        og, ec = o_tot.get("gesamt") or 0.0, (o_tot.get("ecard") or 0.0)
        lw = round(sum(l_tot.get(c) or 0.0 for c in LA_SUMME), 2)
        diff = round(og - (ec if ECARD_ABZIEHEN else 0) - lw, 2) or 0.0
        okk = abs(diff) < 0.005
        out["fehler"] += 0 if okk else 1
        out["inkl"].append({"monat": oe[1], "konto": ok.split("/")[1], "oegk": og, "ecard": ec, "la": lw,
                            "diff": diff, "ok": okk})
    return out if out["monate"] else None


def erzeuge_kontrollrechnung() -> list[Path]:
    with LOCK:
        out = d("auswertungen")
        for alt in out.glob("Kontrollrechnung_OEGK_Lohnarten*.*"):
            alt.unlink()
        k = kontrollrechnung()
        if not k:
            return []
        jahre = sorted({m["monat"][3:] for m in k["monate"]})
        stem = f"Kontrollrechnung_OEGK_Lohnarten_{'-'.join(jahre)}"
        xlsx, pdf = out / f"{stem}.xlsx", out / f"{stem}.pdf"
        report.write_kontrolle(k, xlsx, pdf)
        return [xlsx, pdf]
