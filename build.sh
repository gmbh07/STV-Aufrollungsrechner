#!/usr/bin/env bash
# Baut dist/oegk-proxmox-install-ubuntu.sh bzw. dist/oegk-proxmox-install.sh (Debian) (Installer + eingebettetes Programmpaket)
# und dist/oegk-tool.tar.gz (für manuelle Installation/Updates: tar xzf … && sudo bash install.sh)
set -euo pipefail
cd "$(dirname "$0")"
mkdir -p dist
TMP=$(mktemp -d)
trap 'rm -rf "$TMP"' EXIT
mkdir -p "$TMP/pkg"
cp -a app tools install.sh README.md "$TMP/pkg/"
# Versionskennung (Git-Commit, falls vorhanden, sonst Bauzeitpunkt)
{ echo "commit=$(git rev-parse HEAD 2>/dev/null || echo lokal)"; echo "datum=$(date -Iseconds)"; echo "quelle=build"; } \
  > "$TMP/pkg/app/oegk/VERSION"
find "$TMP/pkg" -name '__pycache__' -prune -exec rm -rf {} +
tar czf dist/oegk-tool.tar.gz -C "$TMP/pkg" --owner=0 --group=0 .
for s in oegk-proxmox-install.sh oegk-proxmox-install-ubuntu.sh; do
  { cat "proxmox/$s"; base64 -w 76 dist/oegk-tool.tar.gz; } > "dist/$s"
  chmod +x "dist/$s"
done
ls -l dist/
