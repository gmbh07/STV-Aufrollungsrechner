"""Weboberfläche: PDF-Upload, Übersicht, Monatsvergleich, Downloads."""
from __future__ import annotations

import base64
import asyncio
import contextlib
import contextvars
import binascii
import json
import logging
import os
import re
import secrets
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Optional
from urllib.parse import quote

from jinja2 import Environment, FileSystemLoader, select_autoescape
from starlette.applications import Starlette
from starlette.middleware import Middleware
from starlette.middleware.base import BaseHTTPMiddleware
from starlette.requests import Request
from starlette.responses import FileResponse, HTMLResponse, RedirectResponse, Response
from starlette.routing import Route

from . import auth, kostenstellen, kostenstellen_dn, menu, store, update
from .compare import fmt
from .parser import TYPES

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("oegk")

TPL = Environment(loader=FileSystemLoader(Path(__file__).parent / "templates"),
                  autoescape=select_autoescape(["html"]))
TPL.filters["eur"] = fmt
TPL.filters["druck"] = lambda iso: datetime.fromisoformat(iso).strftime("%d.%m.%Y %H:%M") if iso else "–"
TPL.filters["zeit"] = lambda ts: datetime.fromtimestamp(ts).strftime("%d.%m.%Y %H:%M") if ts else "–"
MAX_UPLOAD = 20 * 1024 * 1024


def render(name: str, status: int = 200, **ctx) -> HTMLResponse:
    user = AKTUELL.get()
    ctx.setdefault("user", user)
    ctx.setdefault("darf", lambda r: auth.darf(user, r))
    ctx.setdefault("types", TYPES)
    ctx.setdefault("hat_daten", store._hat_daten())
    ctx.setdefault("menue", menu.menue(user) if user else [])
    ctx.setdefault("papierkorb_tage", store.PAPIERKORB_TAGE)
    gl = store.geladen() if user else None
    if gl:
        gl = dict(gl, eingaben=store.eingaben(store.DATA_DIR))
    ctx.setdefault("geladen", gl)
    return HTMLResponse(TPL.get_template(name).render(**ctx), status_code=status)


AKTUELL: contextvars.ContextVar = contextvars.ContextVar("benutzer", default=None)


class Anmeldung(BaseHTTPMiddleware):
    """Prüft Anmeldung (Sitzungs-Cookie) und Rechte je Pfad (auth.PFADE)."""
    async def dispatch(self, request, call_next):
        recht = auth.recht_fuer(request.url.path)
        user = auth.sitzung_lesen(request.cookies.get(auth.COOKIE))
        AKTUELL.set(user)
        request.state.user = user
        if recht is None:
            return await call_next(request)
        if user is None:
            if request.method == "GET":
                return RedirectResponse(f"/login?weiter={quote(request.url.path)}", 303)
            return Response("Anmeldung erforderlich", 401)
        if not auth.darf(user, recht):
            if request.url.path == "/" and auth.startseite(user) != "/":
                return RedirectResponse(auth.startseite(user), 303)
            return render("hinweis.html", titel="Keine Berechtigung",
                          text=f"Für diesen Bereich fehlt das Recht „{auth.RECHTE.get(recht, recht)}“. "
                               f"Bitte beim Administrator anfragen.", status=403)
        return await call_next(request)


def _uebersicht():
    out = []
    for key in store.listen():
        typ, _, konto = key.partition("/")
        haupt = TYPES[typ]["haupt"]
        monate = []
        for m in store.monate(key):
            vs = store.versionen(key, m)
            mv = store.monatsvergleich(key, m) if len(vs) >= 2 else None
            monate.append({
                "monat": m, "versionen": vs, "mv": mv,
                "diff": mv.summe_diff(haupt) if mv else None,
                "warn": bool(mv and mv.warnungen) or any(v.ab.warnungen for v in vs),
            })
        firma = next((mo["versionen"][-1].ab.firma for mo in reversed(monate) if mo["versionen"]), "")
        out.append({"key": key, "typ": typ, "konto": konto, "firma": firma, "monate": monate,
                    "pruef": store.pruefliste(key),
                    "titel": TYPES[typ]["titel"], "haupt_label": TYPES[typ]["labels"][haupt]})
    return out


async def index(request: Request):
    return render("index.html", konten=_uebersicht(), auswertungen=store.berichte(),
                  eingang=store.LETZTE_EINGANG[:15], ergebnisse=None, offen=store.gruppiere_felder(store.offene_felder()), erledigt=store.gruppiere_felder(store.erledigte_felder()),
                  neu=request.query_params.get("neu"),
                  kontrolle=store.kontrollrechnung())


async def upload(request: Request):
    """Assistent Schritt 1+2: alte und neue Belege getrennt hochladen, dann gemeinsam importieren."""
    form = await request.form(max_files=200)
    ergebnisse = []
    felder = {"oegk_alt": ("ÖGK-Abrechnung", "alt"), "oegk_neu": ("ÖGK-Abrechnung", "neu"),
              "la_alt": ("DN-Lohnartenliste", "alt"), "la_neu": ("DN-Lohnartenliste", "neu"),
              "alt": (None, "alt"), "neu": (None, "neu"), "dateien": (None, "")}
    for feld, (erwartet, rolle) in felder.items():
        for f in form.getlist(feld):
            if not getattr(f, "filename", None):
                continue
            data = await f.read()
            name = Path(f.filename).name
            r = {"datei": name, "rolle": rolle, "erwartet": erwartet}
            if len(data) > MAX_UPLOAD:
                ergebnisse.append(dict(r, status="fehler", text="Datei zu groß"))
                continue
            if not data.startswith(b"%PDF"):
                ergebnisse.append(dict(r, status="fehler", text="keine PDF-Datei"))
                continue
            with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
                tmp.write(data)
            try:
                ergebnisse.append(dict(store.import_pdf(Path(tmp.name), name), **r))
            finally:
                os.unlink(tmp.name)
    pruef = []
    for e in ergebnisse:
        if e.get("erwartet") and e.get("typ") and e["typ"] != e["erwartet"]:
            pruef.append(f"{e['datei']}: im Feld „{e['erwartet']}“ abgelegt, erkannt wurde aber „{e['typ']}“ "
                         f"– wurde als {e['typ']} eingelesen.")
    # Plausibilität: als „alt“ hochgeladene Belege müssen älter sein als die „neuen“ desselben Monats
    gruppen: dict = {}
    for e in ergebnisse:
        if e.get("druck") and e.get("rolle") in ("alt", "neu"):
            for m in e.get("monate") or []:
                gruppen.setdefault((e.get("typ"), m), {"alt": [], "neu": []})[e["rolle"]].append(e)
    for (typ, m), g in sorted(gruppen.items(), key=lambda x: (x[0][0] or "", x[0][1][3:], x[0][1][:2])):
        if g["alt"] and g["neu"]:
            a_max = max(x["druck"] for x in g["alt"])
            n_min = min(x["druck"] for x in g["neu"])
            if a_max >= n_min:
                pruef.append(f"{typ} {m}: Ein als ALT hochgeladener Beleg (Druck {a_max.replace('T', ' ')}) ist nicht "
                             f"älter als der NEUE (Druck {n_min.replace('T', ' ')}). Verglichen wird nach Druckzeitpunkt "
                             f"– bitte prüfen, ob die Belege vertauscht wurden.")
        elif g["alt"] and not g["neu"]:
            pruef.append(f"{typ} {m}: nur ein alter Beleg hochgeladen – der neue fehlt (oder ist schon im Archiv).")
        elif g["neu"] and not g["alt"]:
            pruef.append(f"{typ} {m}: nur ein neuer Beleg hochgeladen – der alte fehlt (oder ist schon im Archiv).")
    a = store.dn_auswahl()
    if a and any(e.get("status") == "ok" for e in ergebnisse):
        return render("auswahl.html", a=a, ergebnisse=ergebnisse, pruef=pruef)
    return render("index.html", konten=_uebersicht(), auswertungen=store.berichte(),
                  eingang=store.LETZTE_EINGANG[:15], ergebnisse=ergebnisse, pruef=pruef,
                  offen=store.gruppiere_felder(store.offene_felder()), erledigt=store.gruppiere_felder(store.erledigte_felder()), kontrolle=store.kontrollrechnung())


def _key(request: Request) -> str:
    typ = request.path_params["typ"]
    if typ not in TYPES:
        typ = "oegk"
    return f"{typ}/{store.safe(request.path_params['konto']) if request.path_params['konto'] != '-' else '-'}"


async def monat(request: Request):
    key, m = _key(request), request.path_params["monat"]
    typ, _, konto = key.partition("/")
    vs = store.versionen(key, m)
    alt_id = request.query_params.get("alt") or (vs[0].id if vs else None)
    neu_id = request.query_params.get("neu") or (vs[-1].id if vs else None)
    mv = store.monatsvergleich(key, m, alt_id, neu_id) if len(vs) >= 2 else None
    dateien = None
    if request.query_params.get("export") and mv:
        dateien = store.erzeuge_monatsauswertung(key, m, alt_id, neu_id)
    return render("monat.html", key=key, typ=typ, konto=konto, monat=m, versionen=vs, mv=mv,
                  verrechnet={dn for (mm, dn) in store.verrechnet() if mm == m},
                  alt_id=alt_id, neu_id=neu_id, dateien=dateien)


async def version_delete(request: Request):
    key, m, vid = _key(request), request.path_params["monat"], request.path_params["vid"]
    store.version_loeschen(key, m, vid)
    if store.versionen(key, m):
        return RedirectResponse(f"/monat/{key}/{m}", 303)
    return RedirectResponse("/", 303)


def _dispo(request: Request, p: Path | None = None) -> str:
    """?ansicht=1 -> PDF im Browser anzeigen (Vorschau) statt herunterladen."""
    if request.query_params.get("ansicht") == "1" and (p is None or p.suffix == ".pdf"):
        return "inline"
    return "attachment"


async def version_pdf(request: Request):
    key, m, vid = _key(request), request.path_params["monat"], request.path_params["vid"]
    for v in store.versionen(key, m):
        if v.id == vid and v.pfad.exists():
            return FileResponse(v.pfad, media_type="application/pdf",
                                filename=v.ab.dateiname if v.ab.dateiname.lower().endswith(".pdf") else f"{vid}.pdf",
                                content_disposition_type=_dispo(request))
    return Response("nicht gefunden", 404)


async def verrechnet_toggle(request: Request):
    key, m, dn = _key(request), request.path_params["monat"], request.path_params["dn"]
    store.verrechnet_umschalten(m, dn)
    if request.query_params.get("zurueck") == "start":
        return RedirectResponse("/#pruef", 303)
    return RedirectResponse(f"/monat/{key}/{m}", 303)


async def korrektur(request: Request):
    form = await request.form()
    key = f"{form['typ']}/{form['konto']}"
    if form.get("aktion") == "erneut":
        store.korrektur_setzen(key, form["monat"], form["dn"], form["spalte"], None, entfernen=True)
        return RedirectResponse("/#felder", 303)
    if form.get("aktion") == "leer":
        wert = None
    else:
        txt = str(form.get("wert", "")).strip().replace(".", "").replace(",", ".") if "," in str(form.get("wert", "")) \
            else str(form.get("wert", "")).strip()
        try:
            wert = round(float(txt), 2)
        except ValueError:
            return Response("Ungültiger Betrag", 400)
    store.korrektur_setzen(key, form["monat"], form["dn"], form["spalte"], wert)
    return RedirectResponse("/#felder", 303)


async def download(request: Request):
    name = Path(request.path_params["name"]).name
    for base in (store.d("auswertungen"), store.d("auswertungen") / "einzeln"):
        p = base / name
        if p.is_file():
            mt = "application/pdf" if p.suffix == ".pdf" else \
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            return FileResponse(p, media_type=mt, filename=p.name, content_disposition_type=_dispo(request, p))
    return Response("nicht gefunden", 404)


async def download_zip(request: Request):
    """Alle aktuellen Auswertungen (Excel + PDF) als ZIP."""
    import io
    import zipfile
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for p in store.auswertungen():
            z.write(p, p.name)
    name = f"Auswertungen_{datetime.now():%Y-%m-%d}.zip"
    return Response(buf.getvalue(), media_type="application/zip",
                    headers={"Content-Disposition": f'attachment; filename="{name}"'})


async def auswahl(request: Request):
    return render("auswahl.html", a=store.dn_auswahl(), ergebnisse=None, pruef=None)


async def auswahl_speichern(request: Request):
    form = await request.form()
    gewaehlt = set()
    for v in form.getlist("dn"):
        m, _, dn = str(v).partition("|")
        gewaehlt.add((m, dn))
    store.dn_auswahl_setzen(gewaehlt)
    return RedirectResponse("/?neu=auswahl#auswertungen", 303)


async def neue_abrechnung(request: Request):
    form = await request.form()
    archivieren = form.get("archivieren") != "nein"
    name = store.neue_abrechnung(archivieren=archivieren)
    if name is None:
        return RedirectResponse("/?neu=leer", 303)
    return RedirectResponse(f"/?neu={'archiviert' if archivieren else 'papierkorb'}", 303)


async def abrechnungen(request: Request):
    store.papierkorb_aufraeumen()
    return render("abrechnungen.html", archiv=store.fruehere("archiv"), papierkorb=store.fruehere("papierkorb"),
                  tage=store.PAPIERKORB_TAGE)


async def abrechnung_download(request: Request):
    base = store.ablage_pfad(request.path_params["art"], request.path_params["name"])
    datei = request.path_params["datei"]
    if re.fullmatch(r"kostenstellen/[\w-]+/[^/]+", datei):
        p = base / datei if base else None
    else:
        p = base / "auswertungen" / Path(datei).name if base else None
    if p and base and not p.resolve().is_relative_to(base.resolve()):
        p = None
    if not p or not p.is_file() or p.suffix not in (".pdf", ".xlsx"):
        return Response("nicht gefunden", 404)
    mt = "application/pdf" if p.suffix == ".pdf" else \
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return FileResponse(p, media_type=mt, filename=p.name, content_disposition_type=_dispo(request, p))


async def abrechnung_laden(request: Request):
    ok = store.laden(request.path_params["art"], request.path_params["name"])
    return RedirectResponse("/?neu=geladen#uebersicht" if ok else "/abrechnungen", 303)


async def abrechnung_wiederherstellen(request: Request):
    ok = store.wiederherstellen(request.path_params["art"], request.path_params["name"])
    return RedirectResponse("/?neu=wiederhergestellt" if ok else "/abrechnungen", 303)


async def neu_erzeugen(request: Request):
    store.alle_neu_erzeugen()
    form = await request.form()
    ziel = str(form.get("zurueck", ""))
    return RedirectResponse(f"/{ziel}" if ziel in ("#kontrolle", "#felder") else "/", 303)


def _update_seite(**ctx) -> HTMLResponse:
    return render("update.html", version=update.installiert(), st=update.status(), laeuft=update.laeuft(),
                  log=update.protokoll(), repo=update.REPO, branch=update.BRANCH, **ctx)


async def update_seite(request: Request):
    return _update_seite()


async def update_pruefen(request: Request):
    return _update_seite(pruefung=update.online_pruefen())


async def update_online(request: Request):
    if update.laeuft():
        return _update_seite(meldung="Es läuft bereits ein Update.", fehler=True)
    update.auftrag_online()
    return RedirectResponse("/update", 303)


async def update_offline(request: Request):
    if update.laeuft():
        return _update_seite(meldung="Es läuft bereits ein Update.", fehler=True)
    form = await request.form(max_files=1, max_part_size=update.MAX_MB * 1024 * 1024)
    f = form.get("paket")
    if not getattr(f, "filename", None):
        return _update_seite(meldung="Bitte ein Update-Paket auswählen.", fehler=True)
    fehler = update.auftrag_offline(await f.read())
    if fehler:
        return _update_seite(meldung=fehler, fehler=True)
    return RedirectResponse("/update", 303)


# ---------------------------------------------------------------- Weitere Berechnungen: Kostenstellenliste
def _ks_dir() -> Path:
    return store.d("kostenstellen")


def _ks_liste(art: str = "") -> list[dict]:
    out = []
    for meta in sorted(_ks_dir().glob("*/meta.json"), reverse=True):
        try:
            m = json.loads(meta.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        if m.get("art", "") != art:
            continue
        m["id"] = meta.parent.name
        out.append(m)
    return out


def _ks_meta(kid: str, art: str) -> Optional[dict]:
    if not re.fullmatch(r"[\w-]+", kid):
        return None
    try:
        m = json.loads((_ks_dir() / kid / "meta.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return m if m.get("art", "") == art else None


async def ks_seite(request: Request):
    return render("kostenstellen.html", liste=_ks_liste(), fehler=request.query_params.get("f"),
                  neu=request.query_params.get("neu"))


async def ks_upload(request: Request):
    form = await request.form(max_files=1)
    f = form.get("datei")
    if not getattr(f, "filename", None):
        return RedirectResponse("/kostenstellen?f=" + quote("Bitte eine Excel-Datei auswählen."), 303)
    data = await f.read()
    if len(data) > MAX_UPLOAD or not data.startswith(b"PK"):
        return RedirectResponse("/kostenstellen?f=" + quote("Das ist keine Excel-Datei (.xlsx)."), 303)
    kid = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + secrets.token_hex(3)
    ziel = _ks_dir() / kid
    ziel.mkdir(parents=True)
    original = Path(f.filename).name
    (ziel / "eingabe.xlsx").write_bytes(data)
    stem = kostenstellen.dateiname(original)
    try:
        formeln = form.get("formeln") == "1"
        e = kostenstellen.ergaenzen(ziel / "eingabe.xlsx", ziel / f"{stem}.xlsx", ziel / f"{stem}.pdf", formeln=formeln)
    except Exception as ex:  # noqa: BLE001 – Datei passt nicht zum erwarteten Aufbau
        log.warning("Kostenstellenliste %s: %s", original, ex)
        for x in ziel.iterdir():
            x.unlink()
        ziel.rmdir()
        msg = str(ex) if isinstance(ex, ValueError) else f"Datei konnte nicht gelesen werden ({ex.__class__.__name__})."
        return RedirectResponse("/kostenstellen?f=" + quote(msg), 303)
    kontrollen = []
    if e.gesamt_liste is not None:
        kontrollen.append({"text": "Betrag lt. „Kostenstellenliste Gesamt“", "soll": e.gesamt_liste, "ist": e.betrag})
    if e.sachbezug_liste is not None:
        kontrollen.append({"text": "Sachbezug lt. „Kostenstellen Sachbezug“", "soll": e.sachbezug_liste, "ist": e.sachbezug})
    meta = {"original": original, "erstellt": datetime.now().isoformat(timespec="seconds"),
            "benutzer": request.state.user["name"], "xlsx": f"{stem}.xlsx", "pdf": f"{stem}.pdf",
            "kostenstellen": len(e.kostenstellen), "betrag": e.betrag, "sachbezug": e.sachbezug,
            "summe": round(e.betrag + e.sachbezug, 2), "kontrollen": kontrollen, "formeln": formeln, "warnungen": e.warnungen,
            "zuordnung": [{"kst": k.nr, "name": k.name, "dn": d.dn, "dn_name": d.name, "betrag": d.sachbezug}
                          for k in e.kostenstellen for d in k.dn if d.sachbezug]}
    (ziel / "meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=1), encoding="utf-8")
    return RedirectResponse(f"/kostenstellen?neu={kid}", 303)


async def ks_datei(request: Request):
    kid, datei = request.path_params["kid"], Path(request.path_params["datei"]).name
    art = _art_von(request)
    if _ks_meta(kid, art) is None:
        return Response("nicht gefunden", 404)
    p = _ks_dir() / kid / datei
    if not p.is_file() or p.suffix not in (".pdf", ".xlsx") or p.name == "eingabe.xlsx":
        return Response("nicht gefunden", 404)
    mt = "application/pdf" if p.suffix == ".pdf" else \
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return FileResponse(p, media_type=mt, filename=p.name, content_disposition_type=_dispo(request, p))


async def ks_loeschen(request: Request):
    kid = request.path_params["kid"]
    art = _art_von(request)
    if _ks_meta(kid, art) is not None:
        import shutil
        shutil.rmtree(_ks_dir() / kid)
    return RedirectResponse(ARTEN[art]["pfad"] if art else "/kostenstellen", 303)


# ---------------------------------------------------------------- Weitere Berechnungen: Kostenstellenliste WB / jährlich
# Beide Varianten laufen gleich ab (Upload -> DN-Auswahl mit Bezugsumwandlung/Firmenradl/Kostenstelle -> Berechnung);
# „jahr“ ordnet nach Dienstnehmer + Kostenstellen-Nr zu und erlaubt zusätzlich die Handkorrektur des Sachbezugs.
ARTEN = {
    "wb": {"pfad": "/kostenstellen-wb", "modul": kostenstellen, "titel": "Kostenstellenliste WB",
           "zusatz_name": " - inkl Sachbezug BU FR", "korrektur": False},
    "jahr": {"pfad": "/kostenstellen-jahr", "modul": kostenstellen_dn, "titel": "Kostenstellenliste - Jährlich",
             "zusatz_name": " - inkl Sachbezug BU FR jaehrlich", "korrektur": True},
}


def _art_von(request: Request) -> str:
    for art, cfg in ARTEN.items():
        if request.url.path == cfg["pfad"] or request.url.path.startswith(cfg["pfad"] + "/"):
            return art
    return ""

def _betrag(v) -> Optional[float]:
    """Eingabe „1.234,56“, „50,5“ oder „50.5“ -> float; leer -> None."""
    t = str(v or "").strip().replace("€", "").replace(" ", "")
    if not t:
        return None
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    try:
        return round(float(t), 2)
    except ValueError:
        raise ValueError(f"„{v}“ ist kein gültiger Betrag.")


async def wb_seite(request: Request):
    art = _art_von(request)
    return render("kostenstellen_wb.html", liste=_ks_liste(art), fehler=request.query_params.get("f"),
                  neu=request.query_params.get("neu"), art=art, cfg=ARTEN[art])


async def wb_upload(request: Request):
    art = _art_von(request)
    cfg, mod = ARTEN[art], ARTEN[art]["modul"]
    form = await request.form(max_files=1)
    f = form.get("datei")
    zurueck = cfg["pfad"] + "?f="
    if not getattr(f, "filename", None):
        return RedirectResponse(zurueck + quote("Bitte eine Excel-Datei auswählen."), 303)
    data = await f.read()
    if len(data) > MAX_UPLOAD or not data.startswith(b"PK"):
        return RedirectResponse(zurueck + quote("Das ist keine Excel-Datei (.xlsx)."), 303)
    kid = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + secrets.token_hex(3)
    ziel = _ks_dir() / kid
    ziel.mkdir(parents=True)
    original = Path(f.filename).name
    (ziel / "eingabe.xlsx").write_bytes(data)
    try:
        dn = mod.dienstnehmer(ziel / "eingabe.xlsx")
        kst_liste = mod.kostenstellen_liste(ziel / "eingabe.xlsx")
        zuordnung_auto = mod.zuordnungen(ziel / "eingabe.xlsx") if cfg["korrektur"] else []
    except Exception as ex:  # noqa: BLE001
        log.warning("%s %s: %s", cfg["titel"], original, ex)
        import shutil
        shutil.rmtree(ziel)
        msg = str(ex) if isinstance(ex, ValueError) else f"Datei konnte nicht gelesen werden ({ex.__class__.__name__})."
        return RedirectResponse(zurueck + quote(msg), 303)
    meta = {"art": art, "status": "auswahl", "original": original, "zuordnung_auto": zuordnung_auto, "korrektur": [],
            "erstellt": datetime.now().isoformat(timespec="seconds"), "benutzer": request.state.user["name"],
            "formeln": form.get("formeln") == "1", "dienstnehmer": dn, "kst_liste": kst_liste, "bu_alle": None, "zusatz": []}
    (ziel / "meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=1), encoding="utf-8")
    return RedirectResponse(f"{cfg['pfad']}/{kid}", 303)


async def wb_auswahl(request: Request):
    art = _art_von(request)
    kid = request.path_params["kid"]
    m = _ks_meta(kid, art)
    if m is None:
        return Response("nicht gefunden", 404)
    m["id"] = kid
    gewaehlt = {z["dn"]: z for z in m.get("zusatz") or []}
    korr = {f'{k["dn"]}|{k["kst"]}': k["betrag"] for k in m.get("korrektur") or [] if not k.get("aus")}
    aus = {a["dn"] for a in m.get("ausgenommen") or []}
    return render("kostenstellen_wb_auswahl.html", k=m, gewaehlt=gewaehlt, korr=korr, aus=aus, art=art, cfg=ARTEN[art],
                  fehler=request.query_params.get("f"))


async def wb_berechnen(request: Request):
    art = _art_von(request)
    cfg, mod = ARTEN[art], ARTEN[art]["modul"]
    kid = request.path_params["kid"]
    m = _ks_meta(kid, art)
    if m is None:
        return Response("nicht gefunden", 404)
    form = await request.form()
    ziel = _ks_dir() / kid
    try:
        bu_alle = _betrag(form.get("bu_alle"))
        zusatz = []
        for d in m["dienstnehmer"]:
            if form.get(f"sel_{d['dn']}") != "1":
                continue
            bu_hand = _betrag(form.get(f"bu_{d['dn']}"))
            fr = _betrag(form.get(f"fr_{d['dn']}"))
            kst = str(form.get(f"kst_{d['dn']}") or "").strip().split(" ")[0]
            if not re.fullmatch(r"[\w.-]{1,20}", kst):
                raise ValueError(f"DN {d['dn']} {d['name']}: bitte die Kostenstelle für Bezugsumwandlung/Firmenradl angeben.")
            zusatz.append({"dn": d["dn"], "name": d["name"], "kst": kst,
                           "bu": bu_hand if bu_hand is not None else (bu_alle or 0.0),
                           "bu_hand": bu_hand is not None, "fr": fr or 0.0})
        korrektur = []
        ausnehmen = [d["dn"] for d in m["dienstnehmer"] if cfg["korrektur"] and form.get(f"dnaus_{d['dn']}") == "1"]
        zusatz = [z for z in zusatz if z["dn"] not in ausnehmen]
        if cfg["korrektur"]:
            for i, a in enumerate(m.get("zuordnung_auto") or []):
                if form.get(f"ksel_{i}") == "1":
                    v = _betrag(form.get(f"kwert_{i}"))
                    korrektur.append({"dn": a["dn"], "name": a["name"], "kst": a["kst"],
                                      "betrag": v if v is not None else 0.0, "auto": a["betrag"]})
    except ValueError as ex:
        return RedirectResponse(f"{cfg['pfad']}/{kid}?f=" + quote(str(ex)), 303)
    formeln = form.get("formeln") == "1"
    stem = kostenstellen.dateiname(m["original"]).replace(" - inkl Sachbezug", cfg["zusatz_name"])
    for alt in (m.get("xlsx"), m.get("pdf")):
        if alt and (ziel / alt).is_file():
            (ziel / alt).unlink()
    try:
        extra = {"korrektur": korrektur, "ausnehmen": ausnehmen} if cfg["korrektur"] else {}
        e = mod.ergaenzen(ziel / "eingabe.xlsx", ziel / f"{stem}.xlsx", ziel / f"{stem}.pdf",
                          formeln=formeln, zusatz=zusatz, **extra)
    except Exception as ex:  # noqa: BLE001
        log.warning("%s %s: %s", cfg["titel"], m["original"], ex)
        msg = str(ex) if isinstance(ex, ValueError) else f"Berechnung fehlgeschlagen ({ex.__class__.__name__})."
        return RedirectResponse(f"{cfg['pfad']}/{kid}?f=" + quote(msg), 303)
    kontrollen = []
    ab, asb = getattr(e, "aus_betrag", 0.0), getattr(e, "aus_sachbezug", 0.0)
    zus = " abzüglich nicht einbezogene DN" if getattr(e, "ausgenommen", None) else ""
    if e.gesamt_liste is not None:
        kontrollen.append({"text": "Betrag lt. „Kostenstellenliste Gesamt“" + zus, "soll": round(e.gesamt_liste - ab, 2),
                           "ist": e.betrag})
    if e.sachbezug_liste is not None:
        kontrollen.append({"text": "Sachbezug lt. „Kostenstellen Sachbezug“" + zus, "soll": round(e.sachbezug_liste - asb, 2),
                           "ist": e.sachbezug})
    m.update({"status": "fertig", "xlsx": f"{stem}.xlsx", "pdf": f"{stem}.pdf", "formeln": formeln,
              "berechnet": datetime.now().isoformat(timespec="seconds"), "benutzer": request.state.user["name"],
              "bu_alle": bu_alle, "zusatz": zusatz, "korrektur": korrektur,
              "ausgenommen": [{k: v for k, v in a.items() if k != "zeilen"} for a in getattr(e, "ausgenommen", [])],
              "kostenstellen": len(e.kostenstellen) if hasattr(e, "kostenstellen") else len(e.dienstnehmer),
              "betrag": e.betrag, "sachbezug": e.sachbezug, "summe": round(e.betrag + e.sachbezug, 2),
              "bu": e.bu, "fr": e.fr, "gesamt_inkl": e.gesamt_inkl, "kontrollen": kontrollen,
              "warnungen": e.warnungen,
              "nach_stellen": e.nach_stellen() if hasattr(e, "nach_stellen") else [],
              "zuordnung": [{"kst": k.nr, "name": k.name, "dn": d.dn, "dn_name": d.name, "betrag": d.sachbezug}
                            for k in e.kostenstellen for d in k.dn if d.sachbezug] if hasattr(e, "kostenstellen") else
                           [{"kst": p.kst, "name": p.bez, "dn": d.dn, "dn_name": d.name, "betrag": p.sb}
                            for d in e.dienstnehmer for p in d.posten if p.sb or p.hand is not None]})
    (ziel / "meta.json").write_text(json.dumps(m, ensure_ascii=False, indent=1), encoding="utf-8")
    return RedirectResponse(f"{cfg['pfad']}?neu={kid}", 303)


# ---------------------------------------------------------------- Anmeldung / Benutzer
def _weiter(w: str) -> str:
    return w if w.startswith("/") and not w.startswith("//") else "/"


async def login(request: Request):
    if request.method == "GET":
        return render("login.html", weiter=_weiter(request.query_params.get("weiter", "/")), fehler=None)
    form = await request.form()
    user = auth.anmelden(str(form.get("name", "")).strip().lower(), str(form.get("passwort", "")))
    weiter = _weiter(str(form.get("weiter", "/")))
    if not user:
        await asyncio.sleep(1.5)  # bremst Passwort-Raten
        log.warning("Anmeldung fehlgeschlagen: %s", str(form.get("name", ""))[:40])
        return render("login.html", weiter=weiter, fehler="Benutzername oder Passwort falsch.", status=401)
    log.info("Anmeldung: %s", user["name"])
    if weiter == "/" or not auth.darf(user, auth.recht_fuer(weiter)):
        weiter = auth.startseite(user)
    r = RedirectResponse(weiter, 303)
    r.set_cookie(auth.COOKIE, auth.sitzung_erstellen(user), max_age=auth.SITZUNG_STUNDEN * 3600,
                 httponly=True, samesite="strict", secure=request.url.scheme == "https")
    return r


async def logout(request: Request):
    r = RedirectResponse("/login", 303)
    r.delete_cookie(auth.COOKIE)
    return r


async def benutzer_seite(request: Request):
    return render("benutzer.html", liste=auth.benutzerliste(), rechte=auth.RECHTE,
                  meldung=request.query_params.get("m"), fehler=request.query_params.get("f"))


async def benutzer_speichern(request: Request):
    form = await request.form()
    name = str(form.get("name", "")).strip().lower()
    if form.get("aktion") == "loeschen":
        if name == request.state.user["name"]:
            return RedirectResponse("/benutzer?f=" + quote("Den eigenen Benutzer kann man nicht löschen."), 303)
        auth.loeschen(name)
        return RedirectResponse("/benutzer?m=" + quote(f"Benutzer „{name}“ gelöscht."), 303)
    rechte = form.getlist("rechte")
    if name == request.state.user["name"] and "admin" not in rechte:
        return RedirectResponse("/benutzer?f=" + quote("Das eigene Admin-Recht kann man nicht entfernen."), 303)
    fehler = auth.anlegen_oder_aendern(name, str(form.get("anzeige", "")), [str(r) for r in rechte],
                                       str(form.get("passwort", "")) or None, form.get("aktiv") == "1",
                                       neu=form.get("aktion") == "neu")
    if fehler:
        return RedirectResponse("/benutzer?f=" + quote(fehler), 303)
    return RedirectResponse("/benutzer?m=" + quote(f"Benutzer „{name}“ gespeichert."), 303)


async def konto(request: Request):
    meldung = fehler = None
    if request.method == "POST":
        form = await request.form()
        if form.get("neu") != form.get("neu2"):
            fehler = "Die beiden neuen Passwörter stimmen nicht überein."
        else:
            fehler = auth.passwort_aendern(request.state.user["name"], str(form.get("alt", "")), str(form.get("neu", "")))
        if not fehler:
            r = RedirectResponse("/login", 303)
            r.delete_cookie(auth.COOKIE)
            return r
    return render("konto.html", rechte=auth.RECHTE, meldung=meldung, fehler=fehler)


async def health(request: Request):
    return Response("ok")


@contextlib.asynccontextmanager
async def lifespan(app):
    store.migrieren()
    store.alle_neu_erzeugen()
    if os.environ.get("OEGK_WATCH", "1") == "1":
        store.start_watcher()
    yield


app = Starlette(
    routes=[
        Route("/", index),
        Route("/upload", upload, methods=["POST"]),
        Route("/monat/{typ}/{konto}/{monat}", monat),
        Route("/monat/{typ}/{konto}/{monat}/version/{vid}/loeschen", version_delete, methods=["POST"]),
        Route("/monat/{typ}/{konto}/{monat}/version/{vid}.pdf", version_pdf),
        Route("/monat/{typ}/{konto}/{monat}/verrechnet/{dn}", verrechnet_toggle, methods=["POST"]),
        Route("/korrektur", korrektur, methods=["POST"]),
        Route("/download-alle.zip", download_zip),
        Route("/neue-abrechnung", neue_abrechnung, methods=["POST"]),
        Route("/auswahl", auswahl),
        Route("/auswahl", auswahl_speichern, methods=["POST"]),
        Route("/abrechnungen", abrechnungen),
        Route("/abrechnungen/{art}/{name}/download/{datei:path}", abrechnung_download),
        Route("/abrechnungen/{art}/{name}/wiederherstellen", abrechnung_wiederherstellen, methods=["POST"]),
        Route("/abrechnungen/{art}/{name}/laden", abrechnung_laden, methods=["POST"]),
        Route("/download/{name}", download),
        Route("/neu-erzeugen", neu_erzeugen, methods=["POST"]),
        Route("/update", update_seite),
        Route("/update/pruefen", update_pruefen, methods=["POST"]),
        Route("/update/online", update_online, methods=["POST"]),
        Route("/update/offline", update_offline, methods=["POST"]),
        Route("/kostenstellen-wb", wb_seite),
        Route("/kostenstellen-wb", wb_upload, methods=["POST"]),
        Route("/kostenstellen-wb/{kid}", wb_auswahl),
        Route("/kostenstellen-wb/{kid}", wb_berechnen, methods=["POST"]),
        Route("/kostenstellen-wb/{kid}/loeschen", ks_loeschen, methods=["POST"]),
        Route("/kostenstellen-wb/{kid}/{datei}", ks_datei),
        Route("/kostenstellen-jahr", wb_seite),
        Route("/kostenstellen-jahr", wb_upload, methods=["POST"]),
        Route("/kostenstellen-jahr/{kid}", wb_auswahl),
        Route("/kostenstellen-jahr/{kid}", wb_berechnen, methods=["POST"]),
        Route("/kostenstellen-jahr/{kid}/loeschen", ks_loeschen, methods=["POST"]),
        Route("/kostenstellen-jahr/{kid}/{datei}", ks_datei),
        Route("/kostenstellen", ks_seite),
        Route("/kostenstellen", ks_upload, methods=["POST"]),
        Route("/kostenstellen/{kid}/loeschen", ks_loeschen, methods=["POST"]),
        Route("/kostenstellen/{kid}/{datei}", ks_datei),
        Route("/health", health),
        Route("/login", login, methods=["GET", "POST"]),
        Route("/logout", logout),
        Route("/konto", konto, methods=["GET", "POST"]),
        Route("/benutzer", benutzer_seite),
        Route("/benutzer", benutzer_speichern, methods=["POST"]),
    ],
    middleware=[Middleware(Anmeldung)],
    lifespan=lifespan,
)


def main():
    import uvicorn

    host = os.environ.get("OEGK_HOST", "0.0.0.0")
    port = int(os.environ.get("OEGK_PORT", "8080"))
    uvicorn.run(app, host=host, port=port, log_level="info")


if __name__ == "__main__":
    main()
