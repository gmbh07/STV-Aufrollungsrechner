#!/usr/bin/env bash
# =============================================================================
#  STV-Aufrollungsrechner (ÖGK-Differenzauswertung) – Proxmox-VE-Installer für eine Ubuntu-VM
#
#  Legt auf einem Proxmox-VE-Host (7.2 oder neuer) eine Ubuntu-Server-VM (24.04 LTS) an und installiert
#  darin automatisch die Weboberfläche mit PDF-Import und Netzwerkfreigabe.
#
#  Schnellstart in der Proxmox-Shell (lädt das Programm direkt aus GitHub):
#     bash -c "$(curl -fsSL https://raw.githubusercontent.com/gmbh07/stv-aufrollungsrechner/main/proxmox/stv-vm.sh)"
#
#  Aufruf auf dem Proxmox-Host als root:
#     bash stv-vm.sh            (fragt die wichtigsten Werte ab)
#     bash stv-vm.sh -y         (alle Standardwerte, keine Rückfragen)
#
#  Werte lassen sich auch per Umgebungsvariable vorgeben, z.B.:
#     VMID=150 IP=192.168.1.50/24 GW=192.168.1.1 bash stv-vm.sh -y
#
#   VMID         VM-ID                          (Standard: nächste freie)
#   VM_NAME      Name der VM                    (oegk-auswertung)
#   STORAGE      Storage für die VM-Disk        (automatisch: local-lvm / local-zfs / erster passender)
#   BRIDGE       Netzwerk-Bridge                (vmbr0)
#   VLAN         VLAN-Tag                       (leer = keiner)
#   IP           dhcp oder IP/Präfix            (dhcp)
#   GW           Gateway bei fester IP
#   DNS          DNS-Server bei fester IP       (optional)
#   CORES        CPU-Kerne                      (2)
#   MEMORY       RAM in MB                      (2048)
#   DISK_SIZE    Plattengröße                   (16G)
#   UBUNTU       noble (24.04) oder jammy (22.04) (noble)
#   ADMIN_USER   Linux-Admin in der VM          (oegkadmin)
#   ADMIN_PASS   Passwort Linux-Admin           (wird erzeugt)
#   SSH_KEY_FILE öffentlicher SSH-Schlüssel     (optional, z.B. /root/.ssh/id_ed25519.pub)
#   WEB_USER     Benutzer Web + Freigabe        (oegk)
#   WEB_PASS     Passwort Web + Freigabe        (wird erzeugt)
#   SAMBA        1 = Windows-Freigabe           (1)
#   ONBOOT       1 = VM mit Host starten        (1)
# =============================================================================
set -euo pipefail

ASSUME_YES=0
[[ ${1:-} == "-y" || ${1:-} == "--yes" ]] && ASSUME_YES=1
[[ ${1:-} == "-h" || ${1:-} == "--help" ]] && { [[ -f $0 ]] && sed -n '2,45p' "$0"; exit 0; }

c_info() { echo -e "\e[1;34m==>\e[0m $*"; }
c_ok()   { echo -e "\e[1;32m✔\e[0m  $*"; }
c_warn() { echo -e "\e[1;33m!\e[0m  $*"; }
die()    { echo -e "\e[1;31m✘  $*\e[0m" >&2; exit 1; }
genpw()  { local p; p=$(head -c 3000 /dev/urandom | LC_ALL=C tr -dc 'A-HJ-NP-Za-km-z2-9'); echo "${p:0:${1:-16}}"; }

ask() { # ask VAR "Frage" default
  local var=$1 q=$2 def=$3 ans
  if [[ $ASSUME_YES == 1 || ! -t 0 ]]; then printf -v "$var" '%s' "${!var:-$def}"; return; fi
  read -r -p "$q [${!var:-$def}]: " ans
  printf -v "$var" '%s' "${ans:-${!var:-$def}}"
}

# ----------------------------------------------------------------- Prüfungen
[[ $EUID -eq 0 ]] || die "Bitte als root auf dem Proxmox-Host ausführen."
for c in qm pvesm pvesh curl openssl base64 sha256sum; do
  command -v "$c" >/dev/null || die "Befehl '$c' fehlt – läuft das Script auf einem Proxmox-VE-Host?"
done
# Programmpaket: eingebettet (fertige Datei aus build.sh) oder – beim Aufruf per curl aus GitHub –
# direkt aus dem Repository geladen.
REPO=${REPO:-gmbh07/stv-aufrollungsrechner}
BRANCH=${BRANCH:-main}
PAYLOAD_LINE=""
[[ -f $0 ]] && PAYLOAD_LINE=$(awk '/^__PAYLOAD_BELOW__$/ {print NR + 1; exit 0}' "$0")
if [[ -n $PAYLOAD_LINE ]] && [[ -n $(tail -n +"$PAYLOAD_LINE" "$0" | head -c 100 | tr -d '\n\r ') ]]; then
  PAYLOAD_B64=$(tail -n +"$PAYLOAD_LINE" "$0" | tr -d '\n\r ')
else
  c_info "Lade Programmpaket aus GitHub ($REPO, $BRANCH) …"
  PKG_TMP=$(mktemp -d)
  trap 'rm -rf "$PKG_TMP"' EXIT
  curl -fsS -m 30 -H "Accept: application/vnd.github+json" "https://api.github.com/repos/$REPO/commits/$BRANCH" \
    -o "$PKG_TMP/commit.json" || die "GitHub nicht erreichbar (api.github.com)."
  SHA=$(grep -m1 -oE '"sha": *"[0-9a-f]{40}"' "$PKG_TMP/commit.json" | grep -oE '[0-9a-f]{40}') || die "Version auf GitHub nicht lesbar."
  curl -fsSL -m 300 "https://codeload.github.com/$REPO/tar.gz/$SHA" -o "$PKG_TMP/src.tar.gz" || die "Download des Programms fehlgeschlagen."
  mkdir "$PKG_TMP/src"
  tar xzf "$PKG_TMP/src.tar.gz" -C "$PKG_TMP/src" --strip-components=1 --no-same-owner
  [[ -f $PKG_TMP/src/install.sh && -d $PKG_TMP/src/app/oegk ]] || die "Programmpaket aus GitHub unvollständig."
  printf 'commit=%s\ndatum=%s\nquelle=github:%s@%s\n' "$SHA" "$(date -Iseconds)" "$REPO" "$BRANCH" >"$PKG_TMP/src/app/oegk/VERSION"
  tar czf "$PKG_TMP/pkg.tar.gz" -C "$PKG_TMP/src" --owner=0 --group=0 app tools install.sh README.md
  PAYLOAD_B64=$(base64 -w0 "$PKG_TMP/pkg.tar.gz")
  c_ok "Programmversion ${SHA:0:7} geladen."
fi

echo
echo "  ÖGK-Differenzauswertung – Installation als Proxmox-VM"
echo "  ----------------------------------------------------"
echo

# ----------------------------------------------------------------- Parameter
DEF_VMID=$(pvesh get /cluster/nextid 2>/dev/null || echo 150)
ask VMID      "VM-ID"                         "$DEF_VMID"
ask VM_NAME   "VM-Name"                       "oegk-auswertung"

if [[ -z ${STORAGE:-} ]]; then
  mapfile -t STS < <(pvesm status -content images 2>/dev/null | awk 'NR>1 && $3=="active" {print $1}')
  for s in local-lvm local-zfs "${STS[@]}"; do
    if grep -qx -- "$s" <<<"$(printf '%s\n' "${STS[@]}")"; then DEF_STORAGE=$s; break; fi
  done
  [[ -n ${DEF_STORAGE:-} ]] || die "Kein Storage für VM-Disks gefunden (pvesm status -content images)."
fi
ask STORAGE   "Storage für VM-Disk"           "${DEF_STORAGE:-local-lvm}"
ask BRIDGE    "Netzwerk-Bridge"               "vmbr0"
ask VLAN      "VLAN-Tag (leer = keiner)"      ""
ask IP        "IP-Adresse (dhcp oder z.B. 192.168.1.50/24)" "dhcp"
if [[ $IP != dhcp ]]; then
  [[ $IP =~ ^[0-9]{1,3}(\.[0-9]{1,3}){3}/[0-9]{1,2}$ ]] || die "IP bitte als Adresse/Präfix angeben, z.B. 192.168.1.50/24"
  ask GW      "Gateway"                       ""
  [[ -n $GW ]] || die "Bei fester IP ist ein Gateway nötig."
  ask DNS     "DNS-Server (leer = wie Proxmox-Host)" ""
fi
ask CORES     "CPU-Kerne"                     "2"
ask MEMORY    "RAM (MB)"                      "2048"
ask DISK_SIZE "Plattengröße"                  "16G"
UBUNTU=${UBUNTU:-noble}
ADMIN_USER=${ADMIN_USER:-oegkadmin}
WEB_USER=${WEB_USER:-oegk}
SAMBA=${SAMBA:-1}
ONBOOT=${ONBOOT:-1}
ADMIN_PASS=${ADMIN_PASS:-$(genpw 16)}
WEB_PASS=${WEB_PASS:-$(genpw 16)}

[[ $VMID =~ ^[0-9]+$ ]] || die "VM-ID muss eine Zahl sein."
qm status "$VMID" &>/dev/null && die "VM-ID $VMID ist bereits vergeben."
pvesm status -storage "$STORAGE" &>/dev/null || die "Storage '$STORAGE' nicht gefunden."
ip link show "$BRIDGE" &>/dev/null || die "Bridge '$BRIDGE' nicht gefunden."
[[ $WEB_USER =~ ^[a-z][a-z0-9_-]{1,30}$ ]] || die "Ungültiger WEB_USER."
[[ $ADMIN_USER =~ ^[a-z][a-z0-9_-]{1,30}$ ]] || die "Ungültiger ADMIN_USER."
[[ $WEB_PASS =~ ^[A-Za-z0-9._+!@%=-]{8,64}$ ]] || die "WEB_PASS: 8–64 Zeichen aus A-Z a-z 0-9 . _ + ! @ % = -"
[[ ${#ADMIN_PASS} -ge 8 ]] || die "ADMIN_PASS muss mindestens 8 Zeichen haben."
case $UBUNTU in
  noble) UB_VER=24.04 ;;
  jammy) UB_VER=22.04 ;;
  *) die "UBUNTU muss noble (24.04) oder jammy (22.04) sein." ;;
esac
SSH_KEY=""
if [[ -n ${SSH_KEY_FILE:-} ]]; then
  [[ -r $SSH_KEY_FILE ]] || die "SSH_KEY_FILE nicht lesbar: $SSH_KEY_FILE"
  SSH_KEY=$(head -n1 "$SSH_KEY_FILE")
fi

echo
echo "  Dieses Script erstellt die komplette VM auf diesem Proxmox-Host:"
echo "    1. Ubuntu-$UB_VER-Cloud-Image laden und Prüfsumme kontrollieren"
echo "    2. neue VM anlegen (qm create, Disk importieren und vergrößern)"
echo "    3. cloud-init einrichten (Benutzer, Netzwerk, Programmpaket)"
echo "    4. VM starten – darin werden Ubuntu aktualisiert und das Tool samt Freigaben installiert"
echo "    5. warten, bis die Weboberfläche antwortet, und Zugangsdaten anzeigen"
echo
echo "  VM $VMID ($VM_NAME): $CORES Kerne, ${MEMORY} MB RAM, $DISK_SIZE auf $STORAGE"
echo "  Netz: $BRIDGE${VLAN:+ VLAN $VLAN}, IP $IP${GW:+, GW $GW}   ·   Ubuntu $UB_VER ($UBUNTU)"
echo
if [[ $ASSUME_YES != 1 && -t 0 ]]; then
  read -r -p "VM jetzt anlegen? [J/n] " yn
  [[ ${yn:-j} =~ ^[JjYy]$ ]] || die "Abgebrochen."
fi

# ----------------------------------------------------------------- Snippet-Storage
SNIP_STORE=$(pvesm status -content snippets 2>/dev/null | awk 'NR>1 && $3=="active" {print $1; exit}')
if [[ -z $SNIP_STORE ]]; then
  CUR=$(awk '/^dir: local$/ {f=1; next} f && /^[a-z]+:/ {f=0} f && $1=="content" {print $2}' /etc/pve/storage.cfg)
  [[ -n $CUR ]] || die "Kein Storage mit 'Snippets' gefunden. Bitte unter Datacenter → Storage bei einem Verzeichnis-Storage 'Snippets' aktivieren."
  c_info "Aktiviere Inhaltstyp 'snippets' auf Storage 'local' (für cloud-init) …"
  pvesm set local --content "${CUR},snippets"
  SNIP_STORE=local
fi
SNIP_NAME="oegk-${VMID}-user.yaml"
SNIP_PATH=$(pvesm path "${SNIP_STORE}:snippets/${SNIP_NAME}")
mkdir -p "$(dirname "$SNIP_PATH")"

# ----------------------------------------------------------------- Ubuntu-Image
IMG_DIR=/var/lib/vz/template/cache/oegk
IMG_NAME="${UBUNTU}-server-cloudimg-amd64.img"
IMG_URL="https://cloud-images.ubuntu.com/${UBUNTU}/current"
mkdir -p "$IMG_DIR"
c_info "Lade Ubuntu-${UB_VER}-Cloud-Image (wird zwischengespeichert) …"
curl -fsSL "$IMG_URL/SHA256SUMS" -o "$IMG_DIR/SHA256SUMS.$UBUNTU" || die "SHA256SUMS nicht ladbar ($IMG_URL)."
WANT=$(awk -v f="$IMG_NAME" '{n=$2; sub(/^\*/, "", n)} n==f {print $1}' "$IMG_DIR/SHA256SUMS.$UBUNTU")
[[ -n $WANT ]] || die "Prüfsumme für $IMG_NAME nicht gefunden."
if [[ ! -f $IMG_DIR/$IMG_NAME ]] || [[ $(sha256sum "$IMG_DIR/$IMG_NAME" | awk '{print $1}') != "$WANT" ]]; then
  curl -fL --progress-bar "$IMG_URL/$IMG_NAME" -o "$IMG_DIR/$IMG_NAME.part" || die "Download fehlgeschlagen."
  mv "$IMG_DIR/$IMG_NAME.part" "$IMG_DIR/$IMG_NAME"
  [[ $(sha256sum "$IMG_DIR/$IMG_NAME" | awk '{print $1}') == "$WANT" ]] || die "Prüfsumme des Images stimmt nicht."
fi
c_ok "Image bereit: $IMG_DIR/$IMG_NAME"

# ----------------------------------------------------------------- cloud-init
c_info "Erzeuge cloud-init-Konfiguration ($SNIP_PATH) …"
ADMIN_HASH=$(openssl passwd -6 "$ADMIN_PASS")
umask 077
{
  echo "#cloud-config"
  echo "hostname: ${VM_NAME}"
  echo "manage_etc_hosts: true"
  echo "timezone: Europe/Vienna"
  echo "users:"
  echo "  - name: ${ADMIN_USER}"
  echo "    groups: [sudo]"
  echo "    shell: /bin/bash"
  echo "    sudo: \"ALL=(ALL) ALL\""
  echo "    lock_passwd: false"
  echo "    passwd: '${ADMIN_HASH}'"
  if [[ -n $SSH_KEY ]]; then
    echo "    ssh_authorized_keys:"
    echo "      - '${SSH_KEY}'"
  fi
  echo "ssh_pwauth: true"
  echo "package_update: true"
  echo "package_upgrade: true"
  echo "packages: [qemu-guest-agent]"
  echo "write_files:"
  echo "  - path: /root/oegk-install/payload.tar.gz"
  echo "    encoding: b64"
  echo "    permissions: '0600'"
  echo "    content: ${PAYLOAD_B64}"
  echo "  - path: /root/oegk-install/install.env"
  echo "    permissions: '0600'"
  echo "    content: |"
  echo "      OEGK_USER=${WEB_USER}"
  echo "      OEGK_PASS='${WEB_PASS}'"
  echo "      OEGK_SAMBA=${SAMBA}"
  echo "      OEGK_PORT=80"
  echo "runcmd:"
  echo "  - [systemctl, enable, --now, qemu-guest-agent]"
  echo "  - [mkdir, -p, /root/oegk-install/src]"
  echo "  - [tar, xzf, /root/oegk-install/payload.tar.gz, -C, /root/oegk-install/src]"
  echo "  - [bash, -c, 'set -a; . /root/oegk-install/install.env; set +a; bash /root/oegk-install/src/install.sh > /var/log/oegk-install.log 2>&1 && touch /root/oegk-install/OK']"
  echo "  - [rm, -f, /root/oegk-install/install.env]"
} >"$SNIP_PATH"
chmod 600 "$SNIP_PATH"
umask 022

# ----------------------------------------------------------------- VM anlegen
c_info "Lege VM $VMID an …"
NET="virtio,bridge=${BRIDGE}"
[[ -n ${VLAN:-} ]] && NET+=",tag=${VLAN}"
qm create "$VMID" --name "$VM_NAME" --ostype l26 --machine q35 --cpu host \
  --cores "$CORES" --memory "$MEMORY" --net0 "$NET" \
  --scsihw virtio-scsi-single --agent enabled=1 --serial0 socket --vga serial0 \
  --onboot "$ONBOOT" --tags oegk --description "ÖGK-Differenzauswertung (Web + PDF-Import)"
qm set "$VMID" --scsi0 "${STORAGE}:0,import-from=${IMG_DIR}/${IMG_NAME},discard=on,ssd=1,iothread=1" >/dev/null
qm resize "$VMID" scsi0 "$DISK_SIZE" >/dev/null
qm set "$VMID" --ide2 "${STORAGE}:cloudinit" --boot order=scsi0 >/dev/null
if [[ $IP == dhcp ]]; then
  qm set "$VMID" --ipconfig0 ip=dhcp >/dev/null
else
  qm set "$VMID" --ipconfig0 "ip=${IP},gw=${GW}" >/dev/null
  [[ -n ${DNS:-} ]] && qm set "$VMID" --nameserver "$DNS" >/dev/null
fi
qm set "$VMID" --cicustom "user=${SNIP_STORE}:snippets/${SNIP_NAME}" >/dev/null
c_ok "VM angelegt."

c_info "Starte VM – Ubuntu wird eingerichtet und das Tool installiert (ca. 3–8 Minuten) …"
qm start "$VMID"

# ----------------------------------------------------------------- warten
VM_IP=""
if [[ $IP != dhcp ]]; then VM_IP=${IP%/*}; fi
for _ in $(seq 1 120); do
  if [[ -z $VM_IP ]]; then
    VM_IP=$(qm guest cmd "$VMID" network-get-interfaces 2>/dev/null \
      | grep -oE '"ip-address" *: *"[0-9.]+"' | grep -oE '[0-9]+(\.[0-9]+){3}' \
      | grep -vE '^127\.' | head -n1 || true)
  fi
  if [[ -n $VM_IP ]] && curl -fsS -m 3 "http://${VM_IP}/health" >/dev/null 2>&1; then
    READY=1; break
  fi
  printf '.'
  sleep 5
done
echo

CRED=/root/oegk-vm-${VMID}-zugang.txt
umask 077
cat >"$CRED" <<EOF
ÖGK-Differenzauswertung – VM ${VMID} (${VM_NAME})
Weboberfläche:  http://${VM_IP:-<IP der VM>}/
  Benutzer:     ${WEB_USER}
  Passwort:     ${WEB_PASS}
EOF
[[ $SAMBA == 1 ]] && cat >>"$CRED" <<EOF
Freigaben (gleiche Zugangsdaten):
  \\\\${VM_IP:-<IP>}\\OEGK-Eingang       PDFs hier ablegen
  \\\\${VM_IP:-<IP>}\\OEGK-Auswertungen  fertige Excel/PDF-Auswertungen
EOF
cat >>"$CRED" <<EOF
Linux-Admin (Konsole/SSH):
  Benutzer:     ${ADMIN_USER}
  Passwort:     ${ADMIN_PASS}
Installationslog in der VM: /var/log/oegk-install.log
EOF
umask 022

echo
if [[ ${READY:-0} == 1 ]]; then
  c_ok "Fertig! Das Tool läuft."
else
  c_warn "Die VM läuft, die Installation ist aber noch nicht fertig oder die IP ist unbekannt."
  c_warn "Fortschritt: Proxmox-Konsole der VM bzw. 'sudo tail -f /var/log/oegk-install.log' in der VM."
fi
echo
cat "$CRED"
echo
echo "Zugangsdaten gespeichert in: $CRED  (nur root lesbar)"
echo "Hinweis: Die cloud-init-Datei $SNIP_PATH wird von Proxmox beim VM-Start benötigt – nicht löschen."
exit 0

# Ab hier: Programmpaket (tar.gz, base64) – wird von build.sh angehängt
__PAYLOAD_BELOW__
