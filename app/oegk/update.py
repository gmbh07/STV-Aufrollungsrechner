"""Update-Funktion: Versionsanzeige, Online-Prüfung (GitHub) und Aufträge an den Update-Dienst.

Die eigentliche Installation braucht root-Rechte und läuft deshalb nicht im Webdienst, sondern im
systemd-Dienst oegk-update.service (/usr/local/sbin/oegk-update). Die Weboberfläche legt nur einen
Auftrag (und bei offline das Paket) in DATA/update/ ab; oegk-update.path startet dann den Dienst.
"""
from __future__ import annotations

import json
import os
import re
import urllib.request
from pathlib import Path

from . import store

REPO = os.environ.get("OEGK_UPDATE_REPO", "gmbh07/stv-aufrollungsrechner")
BRANCH = os.environ.get("OEGK_UPDATE_BRANCH", "main")
MAX_MB = int(os.environ.get("OEGK_UPDATE_MAX_MB", "50"))
VERSION_FILE = Path(__file__).parent / "VERSION"


def udir() -> Path:
    p = store.DATA_DIR / "update"
    p.mkdir(parents=True, exist_ok=True)
    return p


def installiert() -> dict:
    v = {"commit": "", "datum": "", "quelle": ""}
    if VERSION_FILE.is_file():
        for line in VERSION_FILE.read_text(encoding="utf-8").splitlines():
            k, _, w = line.partition("=")
            if k in v:
                v[k] = w.strip()
    v["kurz"] = v["commit"][:7] if len(v["commit"]) >= 7 else (v["commit"] or "unbekannt")
    return v


def status() -> dict:
    p = udir() / "status.json"
    st = {}
    if p.is_file():
        try:
            st = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            st = {}
    if (udir() / "auftrag").exists() and st.get("status") != "läuft":
        st = {"status": "wartet", "text": "Update-Auftrag erteilt – Update-Dienst startet …"}
    return st


def protokoll(n: int = 60) -> str:
    p = udir() / "update.log"
    if not p.is_file():
        return ""
    txt = re.sub(r"\x1b\[[0-9;]*m", "", p.read_text(encoding="utf-8", errors="replace"))
    return "\n".join(txt.splitlines()[-n:])


def online_pruefen() -> dict:
    """Neueste Version im GitHub-Repo abfragen (nur lesen, installiert nichts)."""
    req = urllib.request.Request(f"https://api.github.com/repos/{REPO}/commits/{BRANCH}",
                                 headers={"Accept": "application/vnd.github+json",
                                          "User-Agent": "oegk-update"})
    tok = os.environ.get("OEGK_GITHUB_TOKEN")
    if tok:
        req.add_header("Authorization", f"Bearer {tok}")
    try:
        with urllib.request.urlopen(req, timeout=15) as r:
            d = json.loads(r.read().decode("utf-8"))
    except Exception as e:  # noqa: BLE001 – Netzfehler verständlich melden
        return {"ok": False, "text": f"GitHub nicht erreichbar ({e.__class__.__name__}). Internetzugang der VM prüfen "
                                     f"oder offline mit Update-Paket aktualisieren."}
    sha = d.get("sha", "")
    msg = (d.get("commit", {}).get("message") or "").splitlines()[0:1]
    neu = sha != installiert()["commit"]
    return {"ok": True, "commit": sha, "kurz": sha[:7], "datum": d.get("commit", {}).get("committer", {}).get("date", ""),
            "nachricht": msg[0] if msg else "", "neu": neu}


def laeuft() -> bool:
    return status().get("status") in ("läuft", "wartet")


def auftrag_online() -> None:
    _auftrag("online")


def auftrag_offline(data: bytes) -> str | None:
    """Prüft das hochgeladene Paket grob und übergibt es dem Update-Dienst. Rückgabe: Fehlertext oder None."""
    if len(data) > MAX_MB * 1024 * 1024:
        return f"Paket größer als {MAX_MB} MB."
    if not data.startswith(b"\x1f\x8b"):
        return "Das ist keine tar.gz-Datei (z. B. oegk-tool.tar.gz aus build.sh oder der GitHub-Download)."
    tmp = udir() / "paket.tar.gz.part"
    tmp.write_bytes(data)
    tmp.replace(udir() / "paket.tar.gz")
    _auftrag("offline")
    return None


def _auftrag(art: str) -> None:
    (udir() / "status.json").write_text(json.dumps(
        {"status": "wartet", "text": "Update-Auftrag erteilt – Update-Dienst startet …", "art": art},
        ensure_ascii=False), encoding="utf-8")
    tmp = udir() / "auftrag.part"
    tmp.write_text(art, encoding="utf-8")
    tmp.replace(udir() / "auftrag")
