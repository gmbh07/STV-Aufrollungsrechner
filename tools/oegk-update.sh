#!/usr/bin/env bash
# =============================================================================
#  ÖGK-Differenzauswertung – Update-Dienst (läuft als root über oegk-update.service)
#
#  Wird von der Weboberfläche über die Auftragsdatei $UPD/auftrag angestoßen
#  (systemd-Pfadeinheit oegk-update.path) oder manuell:
#     sudo oegk-update online            neueste Version aus GitHub
#     sudo oegk-update offline <datei>   Update-Paket (tar.gz) einspielen
#  Daten (/srv/oegk/data) und Einstellungen (/etc/oegk/oegk.env) bleiben erhalten.
#  Schlägt die Installation fehl, wird die vorherige Programmversion wiederhergestellt.
# =============================================================================
set -euo pipefail

ENV_FILE=/etc/oegk/oegk.env
APP_DIR=/opt/oegk
DATA_DIR=/srv/oegk/data
if [[ -f $ENV_FILE ]]; then
  set -a
  # shellcheck disable=SC1090
  . "$ENV_FILE"
  set +a
fi
DATA_DIR=${OEGK_DATA:-$DATA_DIR}
UPD=$DATA_DIR/update
REPO=${OEGK_UPDATE_REPO:-gmbh07/stv-aufrollungsrechner}
BRANCH=${OEGK_UPDATE_BRANCH:-main}
MAX_MB=${OEGK_UPDATE_MAX_MB:-50}
SVC_USER=oegk

mkdir -p "$UPD"
LOG=$UPD/update.log
WORK=""
cleanup() { [[ -n $WORK ]] && rm -rf "$WORK"; return 0; }
trap cleanup EXIT

version_von() { # liest commit=/datum= aus einer VERSION-Datei
  local f=$1/oegk/VERSION
  [[ -f $f ]] && awk -F= '$1=="commit"{c=$2} $1=="datum"{d=$2} END{d=substr(d,1,16); sub("T"," ",d); printf "%s (%s)", substr(c,1,7), d}' "$f" || echo "unbekannt"
}

status() { # status <läuft|ok|fehler> <text>
  local von nach
  von=${VON:-}; nach=${NACH:-}
  python3 - "$UPD/status.json" "$1" "$2" "$ART" "$von" "$nach" <<'PY'
import json, sys, datetime, os
p, st, txt, art, von, nach = sys.argv[1:7]
tmp = p + ".tmp"
json.dump({"status": st, "text": txt, "art": art, "von": von, "nach": nach,
           "zeit": datetime.datetime.now().isoformat(timespec="seconds")}, open(tmp, "w"), ensure_ascii=False)
os.replace(tmp, p)
PY
  chown "$SVC_USER:$SVC_USER" "$UPD/status.json" 2>/dev/null || true
}

fail() { echo "FEHLER: $*"; status fehler "$*"; exit 1; }

# ---------------------------------------------------------------- Auftrag lesen
ART=${1:-}
PAKET=${2:-}
if [[ -z $ART && -f $UPD/auftrag ]]; then
  ART=$(tr -cd 'a-z' <"$UPD/auftrag" | head -c 10)
  rm -f "$UPD/auftrag"
  [[ $ART == offline ]] && PAKET=$UPD/paket.tar.gz
fi
[[ $ART == online || $ART == offline ]] || { echo "Aufruf: oegk-update online | offline <paket.tar.gz>"; exit 2; }

exec > >(tee "$LOG") 2>&1
chown "$SVC_USER:$SVC_USER" "$LOG" 2>/dev/null || true
echo "Update ($ART) gestartet $(date '+%d.%m.%Y %H:%M:%S')"
VON=$(version_von "$APP_DIR/app")
status läuft "Update wird ausgeführt …"

WORK=$(mktemp -d)
ARCHIV=$WORK/paket.tar.gz

# ---------------------------------------------------------------- Paket holen
if [[ $ART == online ]]; then
  HDR=(-H "Accept: application/vnd.github+json")
  [[ -n ${OEGK_GITHUB_TOKEN:-} ]] && HDR+=(-H "Authorization: Bearer $OEGK_GITHUB_TOKEN")
  echo "Frage neueste Version von $REPO ($BRANCH) ab …"
  curl -fsS -m 30 "${HDR[@]}" "https://api.github.com/repos/$REPO/commits/$BRANCH" -o "$WORK/commit.json" \
    || fail "GitHub nicht erreichbar (Internetzugang der VM prüfen)."
  read -r SHA DATUM < <(python3 -c 'import json,sys; d=json.load(open(sys.argv[1])); print(d["sha"], d["commit"]["committer"]["date"])' "$WORK/commit.json") \
    || fail "Antwort von GitHub nicht lesbar."
  [[ $SHA =~ ^[0-9a-f]{40}$ ]] || fail "Ungültige Versionskennung von GitHub."
  echo "Lade Version ${SHA:0:7} ($DATUM) …"
  curl -fsSL -m 300 "${HDR[@]}" "https://api.github.com/repos/$REPO/tarball/$SHA" -o "$ARCHIV" \
    || fail "Download von GitHub fehlgeschlagen."
else
  [[ -n $PAKET && -f $PAKET ]] || fail "Update-Paket nicht gefunden."
  cp "$PAKET" "$ARCHIV"
  rm -f "$UPD/paket.tar.gz"
fi

# ---------------------------------------------------------------- Paket prüfen
SIZE=$(stat -c %s "$ARCHIV")
(( SIZE > 0 && SIZE <= MAX_MB * 1024 * 1024 )) || fail "Paket leer oder größer als $MAX_MB MB."
gzip -t "$ARCHIV" 2>/dev/null || fail "Paket ist keine gültige tar.gz-Datei."
LISTE=$(tar tzf "$ARCHIV") || fail "Paket ist keine gültige tar.gz-Datei."
if grep -qE '(^/|(^|/)\.\.(/|$))' <<<"$LISTE"; then fail "Paket enthält unzulässige Pfade."; fi
mkdir "$WORK/src"
tar xzf "$ARCHIV" -C "$WORK/src" --no-same-owner --no-same-permissions
SRC=""
for d in "$WORK/src" "$WORK/src"/*/; do
  d=${d%/}
  if [[ -f $d/install.sh && -f $d/app/oegk/web.py && -f $d/app/requirements.txt ]]; then SRC=$d; break; fi
done
[[ -n $SRC ]] || fail "Paket enthält kein Programm (install.sh / app/oegk fehlen)."
if [[ -n $(find "$SRC" -type l -print -quit) ]]; then fail "Paket enthält symbolische Links – abgelehnt."; fi
if [[ $ART == online ]]; then
  printf 'commit=%s\ndatum=%s\nquelle=%s\n' "$SHA" "$DATUM" "github:$REPO@$BRANCH" >"$SRC/app/oegk/VERSION"
fi
NACH=$(version_von "$SRC/app")
echo "Installierte Version: $VON  →  neue Version: $NACH"

# ---------------------------------------------------------------- installieren
BACKUP=$WORK/app.backup
[[ -d $APP_DIR/app ]] && cp -a "$APP_DIR/app" "$BACKUP"
status läuft "Installiere Version $NACH – die Weboberfläche ist kurz nicht erreichbar …"
if OEGK_UPDATE=1 bash "$SRC/install.sh"; then
  echo "Update erfolgreich."
  status ok "Update auf Version $NACH erfolgreich."
  exit 0
fi

echo "Installation fehlgeschlagen – stelle vorherige Version wieder her …"
if [[ -d $BACKUP ]]; then
  rm -rf "$APP_DIR/app.failed"
  [[ -d $APP_DIR/app ]] && mv "$APP_DIR/app" "$APP_DIR/app.failed"
  mv "$BACKUP" "$APP_DIR/app"
  "$APP_DIR/venv/bin/pip" install -q -r "$APP_DIR/app/requirements.txt" || true
  systemctl restart oegk.service || true
  fail "Installation fehlgeschlagen, vorherige Version $VON wiederhergestellt (Details im Protokoll)."
fi
fail "Installation fehlgeschlagen (Details im Protokoll)."
