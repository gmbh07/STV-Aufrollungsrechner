"""Benutzerverwaltung mit Rechtevergabe.

- Benutzer liegen in DATA/benutzer.json, Passwörter nur als PBKDF2-SHA256-Hash.
- Der Benutzer aus /etc/oegk/oegk.env (OEGK_USER/OEGK_PASS) ist immer Administrator
  (Notfallzugang, damit man sich nicht aussperren kann; dieselben Daten wie die Netzwerkfreigabe).
- Anmeldung über Formular; die Sitzung steckt in einem signierten Cookie (HMAC, Geheimnis in DATA/.sitzung).
- Neue Berechnungen bekommen ein eigenes Recht in RECHTE und werden in PFADE eingetragen.
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import re
import secrets
import time
from typing import Optional

from . import store

# Recht -> Beschreibung (Reihenfolge = Anzeige in der Benutzerverwaltung)
RECHTE = {
    "aufrollung": "Aufrollungsrechner nutzen (Belege importieren, Dienstnehmer auswählen, leere Felder, "
                  "Kontrollrechnung, aktuelle Auswertungen herunterladen)",
    "abschliessen": "Neue Abrechnung beginnen (aktuelle Abrechnung archivieren bzw. in den Papierkorb legen)",
    "archiv": "Frühere (archivierte) Abrechnungen ansehen, herunterladen und wiederherstellen",
    "kostenstellen": "Kostenstellenliste: Sachbezug den Dienstnehmern je Kostenstelle zuordnen (Weitere Berechnungen)",
    "kostenstellen_wb": "Kostenstellenliste WB: wie Kostenstellenliste, zusätzlich Bezugsumwandlung und Firmenradl (Weitere Berechnungen)",
    "kostenstellen_jahr": "Kostenstellenliste - Jährlich: Zuordnung nach Dienstnehmer und Kostenstelle, Bezugsumwandlung, Firmenradl, Sachbezug-Korrektur (Weitere Berechnungen)",
    "update": "Programm-Updates einspielen",
    "admin": "Benutzerverwaltung (Benutzer anlegen, Rechte vergeben) – umfasst alle Rechte",
}

# Pfad-Präfix -> benötigtes Recht (erste passende Regel gilt); None = ohne Anmeldung
PFADE = [
    ("/health", None), ("/login", None), ("/logout", None),
    ("/konto", ""),                      # nur angemeldet
    ("/benutzer", "admin"),
    ("/update", "update"),
    ("/abrechnungen", "archiv"),
    ("/neue-abrechnung", "abschliessen"),
    ("/kostenstellen-wb", "kostenstellen_wb"),
    ("/kostenstellen-jahr", "kostenstellen_jahr"),
    ("/kostenstellen", "kostenstellen"),
    ("/", "aufrollung"),
]

SITZUNG_STUNDEN = int(os.environ.get("OEGK_SITZUNG_STUNDEN", "12"))
COOKIE = "stv_sitzung"
_NAME_RE = re.compile(r"^[a-z][a-z0-9._-]{1,30}$")


# ---------------------------------------------------------------- Passwörter
def hash_pw(pw: str) -> str:
    salt = secrets.token_bytes(16)
    h = hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), salt, 260_000)
    return "pbkdf2$260000$" + base64.b64encode(salt).decode() + "$" + base64.b64encode(h).decode()


def pruefe_pw(pw: str, gespeichert: str) -> bool:
    try:
        _, it, salt, h = gespeichert.split("$")
        neu = hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), base64.b64decode(salt), int(it))
        return hmac.compare_digest(neu, base64.b64decode(h))
    except (ValueError, TypeError):
        return False


def pw_ok(pw: str) -> Optional[str]:
    if len(pw) < 8:
        return "Passwort: mindestens 8 Zeichen."
    return None


# ---------------------------------------------------------------- Benutzer
def _datei():
    return store.DATA_DIR / "benutzer.json"


def _env_admin() -> tuple[str, str]:
    return os.environ.get("OEGK_USER", ""), os.environ.get("OEGK_PASS", "")


def laden() -> dict:
    p = _datei()
    if not p.exists():
        return {}
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def speichern(daten: dict) -> None:
    with store.LOCK:
        tmp = _datei().with_suffix(".tmp")
        tmp.write_text(json.dumps(daten, ensure_ascii=False, indent=1), encoding="utf-8")
        os.chmod(tmp, 0o600)
        tmp.replace(_datei())


def benutzerliste() -> list[dict]:
    env_u, _ = _env_admin()
    out = []
    if env_u:
        out.append({"name": env_u, "anzeige": "Administrator (Systemzugang)", "rechte": list(RECHTE), "aktiv": True,
                    "system": True})
    for n, b in sorted(laden().items()):
        if n == env_u:
            continue
        out.append({"name": n, "anzeige": b.get("anzeige", ""), "rechte": b.get("rechte", []),
                    "aktiv": b.get("aktiv", True), "system": False, "zuletzt": b.get("zuletzt", "")})
    return out


def anmelden(name: str, pw: str) -> Optional[dict]:
    env_u, env_p = _env_admin()
    if env_u and secrets.compare_digest(name, env_u) and env_p and secrets.compare_digest(pw, env_p):
        return {"name": env_u, "anzeige": "Administrator", "rechte": list(RECHTE), "system": True}
    b = laden().get(name)
    if not b or not b.get("aktiv", True) or not pruefe_pw(pw, b.get("hash", "")):
        return None
    daten = laden()
    daten[name]["zuletzt"] = time.strftime("%d.%m.%Y %H:%M")
    speichern(daten)
    return benutzer(name)


def benutzer(name: str) -> Optional[dict]:
    env_u, _ = _env_admin()
    if env_u and name == env_u:
        return {"name": env_u, "anzeige": "Administrator", "rechte": list(RECHTE), "system": True}
    b = laden().get(name)
    if not b or not b.get("aktiv", True):
        return None
    rechte = list(RECHTE) if "admin" in b.get("rechte", []) else [r for r in b.get("rechte", []) if r in RECHTE]
    return {"name": name, "anzeige": b.get("anzeige", "") or name, "rechte": rechte, "system": False,
            "pwv": b.get("hash", "")[-12:]}


def darf(user: Optional[dict], recht: Optional[str]) -> bool:
    if recht is None:
        return True
    if user is None:
        return False
    return recht == "" or recht in user["rechte"]


def recht_fuer(pfad: str) -> Optional[str]:
    for praefix, recht in PFADE:
        if pfad == praefix or pfad.startswith(praefix.rstrip("/") + "/") or praefix == "/":
            return recht
    return "admin"


def startseite(user: dict) -> str:
    for recht, ziel in (("aufrollung", "/"), ("kostenstellen", "/kostenstellen"), ("kostenstellen_wb", "/kostenstellen-wb"), ("kostenstellen_jahr", "/kostenstellen-jahr"), ("archiv", "/abrechnungen"),
                        ("update", "/update"),
                        ("admin", "/benutzer")):
        if recht in user["rechte"]:
            return ziel
    return "/konto"


def anlegen_oder_aendern(name: str, anzeige: str, rechte: list[str], pw: str | None, aktiv: bool,
                         neu: bool) -> Optional[str]:
    env_u, _ = _env_admin()
    name = name.strip().lower()
    if not _NAME_RE.match(name):
        return "Benutzername: 2–31 Zeichen, Kleinbuchstaben, Ziffern, . _ - (beginnt mit Buchstaben)."
    if name == env_u:
        return "Der Systemzugang wird in /etc/oegk/oegk.env verwaltet."
    daten = laden()
    if neu and name in daten:
        return f"Benutzer „{name}“ gibt es schon."
    if not neu and name not in daten:
        return "Benutzer nicht gefunden."
    if neu and not pw:
        return "Bitte ein Passwort vergeben."
    if pw:
        f = pw_ok(pw)
        if f:
            return f
    b = daten.get(name, {})
    b["anzeige"] = anzeige.strip()[:60]
    b["rechte"] = [r for r in rechte if r in RECHTE]
    b["aktiv"] = aktiv
    if pw:
        b["hash"] = hash_pw(pw)
    daten[name] = b
    speichern(daten)
    return None


def loeschen(name: str) -> None:
    daten = laden()
    daten.pop(name, None)
    speichern(daten)


def passwort_aendern(name: str, alt: str, neu: str) -> Optional[str]:
    env_u, _ = _env_admin()
    if name == env_u:
        return "Das Passwort des Systemzugangs wird in /etc/oegk/oegk.env geändert (gilt auch für die Netzwerkfreigabe)."
    daten = laden()
    if name not in daten or not pruefe_pw(alt, daten[name].get("hash", "")):
        return "Bisheriges Passwort stimmt nicht."
    f = pw_ok(neu)
    if f:
        return f
    daten[name]["hash"] = hash_pw(neu)
    speichern(daten)
    return None


# ---------------------------------------------------------------- Sitzung (signiertes Cookie)
def _geheimnis() -> bytes:
    p = store.DATA_DIR / ".sitzung"
    if not p.exists():
        p.write_bytes(secrets.token_bytes(32))
        os.chmod(p, 0o600)
    return p.read_bytes()


def sitzung_erstellen(user: dict) -> str:
    # pwv: Teil des Passwort-Hashes – nach Passwortänderung werden alte Sitzungen ungültig
    daten = json.dumps({"u": user["name"], "t": int(time.time()), "v": user.get("pwv", "")}, separators=(",", ":"))
    b = base64.urlsafe_b64encode(daten.encode()).decode()
    sig = hmac.new(_geheimnis(), b.encode(), hashlib.sha256).hexdigest()
    return f"{b}.{sig}"


def sitzung_lesen(wert: str | None) -> Optional[dict]:
    if not wert or "." not in wert:
        return None
    b, sig = wert.rsplit(".", 1)
    if not hmac.compare_digest(sig, hmac.new(_geheimnis(), b.encode(), hashlib.sha256).hexdigest()):
        return None
    try:
        d = json.loads(base64.urlsafe_b64decode(b.encode()))
    except (ValueError, TypeError):
        return None
    if time.time() - d.get("t", 0) > SITZUNG_STUNDEN * 3600:
        return None
    u = benutzer(d.get("u", ""))
    if u is None or u.get("pwv", "") != d.get("v", ""):
        return None
    return u
