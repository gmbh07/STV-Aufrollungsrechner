#!/usr/bin/env bash
# ÖGK-Differenzauswertung – Installation/Update auf Debian 12/13 oder Ubuntu 22.04+
# (läuft in der Proxmox-VM automatisch über cloud-init; kann auch manuell in einer
#  VM oder einem LXC-Container ausgeführt werden: sudo bash install.sh)
#
# Variablen (optional, sonst Standardwerte bzw. vorhandene Konfiguration):
#   OEGK_USER   Benutzername für Weboberfläche und Netzwerkfreigabe (Standard: oegk)
#   OEGK_PASS   Passwort (Standard: wird erzeugt; bei Update bleibt das alte)
#   OEGK_PORT   Port der Weboberfläche (Standard: 80)
#   OEGK_SAMBA  1 = Windows-Netzwerkfreigabe einrichten (Standard: 1)
set -euo pipefail

SRC_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
APP_DIR=/opt/oegk
DATA_DIR=/srv/oegk/data
ENV_FILE=/etc/oegk/oegk.env
SVC_USER=oegk

log() { echo -e "\e[1;34m[oegk]\e[0m $*"; }
die() { echo -e "\e[1;31m[oegk] FEHLER:\e[0m $*" >&2; exit 1; }

[[ $EUID -eq 0 ]] || die "Bitte als root ausführen (sudo bash install.sh)."
[[ -f "$SRC_DIR/tools/oegk-update.sh" ]] || die "Update-Dienst fehlt ($SRC_DIR/tools/oegk-update.sh)."
[[ -d "$SRC_DIR/app/oegk" ]] || die "Programmdateien nicht gefunden ($SRC_DIR/app/oegk)."
command -v apt-get >/dev/null || die "Nur Debian/Ubuntu wird unterstützt."

# vorhandene Konfiguration übernehmen (Update)
ENV_EXTRA=""
if [[ -f $ENV_FILE ]]; then
  # zusätzliche Einstellungen (z.B. OEGK_ECARD_*, OEGK_UPDATE_*) beim Neuschreiben behalten
  ENV_EXTRA=$(grep -E '^[A-Z_][A-Z0-9_]*=' "$ENV_FILE" \
    | grep -vE '^(OEGK_DATA|OEGK_HOST|OEGK_PORT|OEGK_USER|OEGK_PASS|OEGK_SAMBA|OEGK_WATCH)=' || true)
  log "Vorhandene Konfiguration gefunden – Update."
  set -a
  # shellcheck disable=SC1090
  . "$ENV_FILE"
  set +a
fi
OEGK_USER=${OEGK_USER:-oegk}
if [[ -z ${OEGK_PASS:-} ]]; then
  OEGK_PASS=$(head -c 3000 /dev/urandom | LC_ALL=C tr -dc 'A-HJ-NP-Za-km-z2-9'); OEGK_PASS=${OEGK_PASS:0:16}
fi
OEGK_PORT=${OEGK_PORT:-80}
OEGK_SAMBA=${OEGK_SAMBA:-1}
[[ $OEGK_USER =~ ^[a-z][a-z0-9_-]{1,30}$ ]] || die "Ungültiger Benutzername: $OEGK_USER"
[[ $OEGK_PASS =~ ^[A-Za-z0-9._+!@%=-]{8,64}$ ]] || die "Passwort: 8–64 Zeichen, erlaubt A-Z a-z 0-9 . _ + ! @ % = -"

log "Pakete installieren …"
export DEBIAN_FRONTEND=noninteractive
apt-get update -q
PKGS=(python3 python3-venv python3-pip fonts-dejavu-core ca-certificates curl)
[[ $OEGK_SAMBA == 1 ]] && PKGS+=(samba)
apt-get install -y -q "${PKGS[@]}"

log "Systembenutzer und Verzeichnisse …"
id "$SVC_USER" &>/dev/null || useradd --system --home-dir /var/lib/oegk --create-home --shell /usr/sbin/nologin "$SVC_USER"
mkdir -p "$APP_DIR" "$DATA_DIR"/{eingang,archiv,auswertungen,fehler,update} /etc/oegk
chown -R "$SVC_USER:$SVC_USER" /srv/oegk
chmod 0750 /srv/oegk "$DATA_DIR"

log "Programm kopieren …"
rm -rf "$APP_DIR/app.new"
cp -a "$SRC_DIR/app" "$APP_DIR/app.new"
rm -rf "$APP_DIR/app.old"
[[ -d $APP_DIR/app ]] && mv "$APP_DIR/app" "$APP_DIR/app.old"
mv "$APP_DIR/app.new" "$APP_DIR/app"
chown -R root:root "$APP_DIR/app"

log "Python-Umgebung einrichten (pip) …"
[[ -x $APP_DIR/venv/bin/python ]] || python3 -m venv "$APP_DIR/venv"
"$APP_DIR/venv/bin/pip" install -q --upgrade pip
"$APP_DIR/venv/bin/pip" install -q -r "$APP_DIR/app/requirements.txt"

log "Konfiguration schreiben ($ENV_FILE) …"
umask 077
cat >"$ENV_FILE" <<EOF
# ÖGK-Differenzauswertung – Konfiguration
OEGK_DATA=$DATA_DIR
OEGK_HOST=0.0.0.0
OEGK_PORT=$OEGK_PORT
OEGK_USER=$OEGK_USER
OEGK_PASS='$OEGK_PASS'
OEGK_SAMBA=$OEGK_SAMBA
OEGK_WATCH=1
EOF
[[ -n $ENV_EXTRA ]] && printf '%s\n' "$ENV_EXTRA" >>"$ENV_FILE"
chown root:"$SVC_USER" "$ENV_FILE"
chmod 0640 "$ENV_FILE"
umask 022

log "Dienst einrichten (systemd) …"
cat >/etc/systemd/system/oegk.service <<EOF
[Unit]
Description=ÖGK-Differenzauswertung (Weboberfläche + Eingangsordner)
After=network-online.target
Wants=network-online.target

[Service]
Type=simple
User=$SVC_USER
Group=$SVC_USER
EnvironmentFile=$ENV_FILE
WorkingDirectory=$APP_DIR/app
ExecStart=$APP_DIR/venv/bin/python -m oegk.web
Restart=on-failure
RestartSec=5
UMask=0027
AmbientCapabilities=CAP_NET_BIND_SERVICE
CapabilityBoundingSet=CAP_NET_BIND_SERVICE
NoNewPrivileges=true
ProtectSystem=strict
ProtectHome=true
PrivateTmp=true
ReadWritePaths=/srv/oegk

[Install]
WantedBy=multi-user.target
EOF
log "Update-Dienst einrichten …"
install -m 0755 -o root -g root "$SRC_DIR/tools/oegk-update.sh" /usr/local/sbin/oegk-update
cat >/etc/systemd/system/oegk-update.service <<EOF
[Unit]
Description=ÖGK-Differenzauswertung – Update (online/offline, aus der Weboberfläche angestoßen)

[Service]
Type=oneshot
ExecStart=/usr/local/sbin/oegk-update
TimeoutStartSec=1800
EOF
cat >/etc/systemd/system/oegk-update.path <<EOF
[Unit]
Description=ÖGK-Differenzauswertung – wartet auf Update-Auftrag aus der Weboberfläche

[Path]
PathExists=$DATA_DIR/update/auftrag

[Install]
WantedBy=multi-user.target
EOF

systemctl daemon-reload
systemctl enable oegk.service >/dev/null
systemctl enable oegk-update.path >/dev/null
systemctl start oegk-update.path
systemctl restart oegk.service

if [[ $OEGK_SAMBA == 1 ]]; then
  log "Netzwerkfreigaben einrichten (Samba) …"
  SMB=/etc/samba/smb.conf
  sed -i '/^# >>> oegk >>>$/,/^# <<< oegk <<<$/d' "$SMB"
  cat >>"$SMB" <<EOF
# >>> oegk >>>
[OEGK-Eingang]
   comment = ÖGK-Abrechnungen (PDF) hier ablegen
   path = $DATA_DIR/eingang
   valid users = $OEGK_USER
   force user = $SVC_USER
   force group = $SVC_USER
   read only = no
   create mask = 0640
   directory mask = 0750
   veto files = /*.exe/*.bat/*.cmd/*.js/*.vbs/
[OEGK-Auswertungen]
   comment = Erzeugte Differenz-Auswertungen
   path = $DATA_DIR/auswertungen
   valid users = $OEGK_USER
   force user = $SVC_USER
   read only = yes
[OEGK-Fehler]
   comment = PDFs, die nicht gelesen werden konnten
   path = $DATA_DIR/fehler
   valid users = $OEGK_USER
   force user = $SVC_USER
   read only = no
# <<< oegk <<<
EOF
  # Samba-Benutzer = Unix-Benutzer; bei anderem Namen eigenen Login-losen Benutzer anlegen
  if [[ $OEGK_USER != "$SVC_USER" ]] && ! id "$OEGK_USER" &>/dev/null; then
    useradd --system --no-create-home --shell /usr/sbin/nologin "$OEGK_USER"
  fi
  printf '%s\n%s\n' "$OEGK_PASS" "$OEGK_PASS" | smbpasswd -s -a "$OEGK_USER" >/dev/null
  smbpasswd -e "$OEGK_USER" >/dev/null
  testparm -s >/dev/null 2>&1 || die "Samba-Konfiguration fehlerhaft (testparm)."
  systemctl enable smbd >/dev/null 2>&1 || true
  systemctl restart smbd
fi

log "Warte auf Weboberfläche …"
for _ in $(seq 1 30); do
  curl -fsS "http://127.0.0.1:$OEGK_PORT/health" >/dev/null 2>&1 && break
  sleep 1
done
curl -fsS "http://127.0.0.1:$OEGK_PORT/health" >/dev/null || die "Dienst antwortet nicht – siehe: journalctl -u oegk"

if [[ ${OEGK_UPDATE:-0} == 1 ]]; then
  log "Update abgeschlossen (Daten und Einstellungen unverändert)."
  exit 0
fi
IP=$(hostname -I 2>/dev/null | awk '{print $1}')
PORTSUFFIX=""; [[ $OEGK_PORT != 80 ]] && PORTSUFFIX=":$OEGK_PORT"
cat <<EOF

============================================================
 ÖGK-Differenzauswertung ist installiert
------------------------------------------------------------
 Weboberfläche:   http://${IP}${PORTSUFFIX}/
 Benutzer:        $OEGK_USER
 Passwort:        $OEGK_PASS
EOF
[[ $OEGK_SAMBA == 1 ]] && cat <<EOF
 Ablage (PDF):    \\\\${IP}\\OEGK-Eingang
 Auswertungen:    \\\\${IP}\\OEGK-Auswertungen
EOF
cat <<EOF
 Daten:           $DATA_DIR
 Konfiguration:   $ENV_FILE
 Log:             journalctl -u oegk -f
============================================================
EOF
