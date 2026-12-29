# STV-Aufrollungsrechner – ÖGK-Differenzauswertung (Proxmox-VM)

Vergleicht alte und neue Listen desselben Monats, z. B. nach einer Aufrollung, und erstellt
automatisch eine Differenzauswertung als **Excel und PDF (A4 hoch)**. Unterstützt werden:

- **Abrechnung ÖGK** (BV-Beitrag, E-Card, Betrag, Gesamt) – je Spalte alt | neu | Diff. nebeneinander
- **DN-Lohnartenliste** (Brutto, SV-DN, SV-DG, MV-DG, KommSt, DB, Gesamt DG-Anteile, Überweisung ÖGK)
  – wegen der 8 Spalten je Dienstnehmer drei Zeilen alt / neu / Diff.

Die Listenart wird beim Import automatisch erkannt; das Rechenschema (neu minus alt,
Kontrolle gegen die Listensumme im PDF) ist für beide gleich.

## Schnellstart: Installation auf Proxmox

In der Proxmox-Shell (Knoten → Shell) als root einfügen und Enter drücken:

```bash
bash -c "$(curl -fsSL https://raw.githubusercontent.com/gmbh07/stv-aufrollungsrechner/main/proxmox/stv-vm.sh)"
```

Das Script fragt VM-ID, Storage, Netzwerk usw. ab (Enter = Vorschlag) und erstellt danach die komplette
Ubuntu-VM mit installiertem Tool. Am Ende stehen Adresse und Zugangsdaten am Bildschirm.
Ohne Rückfragen mit Standardwerten: denselben Befehl mit ` -- -y` am Ende.

## Installation auf Proxmox (Ubuntu-VM)

Ein einziger Aufruf auf dem Proxmox-Host erstellt die **komplette, lauffähige VM**: Ubuntu-Image
laden, VM anlegen (`qm create`), Disk importieren, cloud-init einrichten, VM starten, darin das
Tool samt Windows-Freigaben installieren und warten, bis die Weboberfläche erreichbar ist.
Vorher muss keine VM angelegt werden.

Statt des Schnellstart-Befehls geht es auch mit einer fertigen Installer-Datei (z. B. für einen
Proxmox-Host ohne Zugriff auf GitHub, das Programm ist darin eingebettet):

1. Installer bauen (einmalig, auf einem Linux-Rechner oder direkt am Proxmox-Host):

   ```bash
   git clone https://github.com/gmbh07/stv-aufrollungsrechner.git
   cd stv-aufrollungsrechner && ./build.sh
   ```

   Das erzeugt `dist/stv-vm.sh` (Installer mit eingebettetem Programmpaket).
   Für eine Debian-VM gibt es `dist/oegk-proxmox-install.sh`.
2. Auf dem Proxmox-Host als root ausführen (Knoten → Shell):

   ```bash
   bash dist/stv-vm.sh
   ```

   Das Script fragt VM-ID, Storage, Bridge, IP (DHCP oder fest), Kerne, RAM und Plattengröße ab
   (Enter übernimmt den Vorschlag). Mit `-y` werden alle Standardwerte ohne Rückfrage verwendet.
3. Es lädt das offizielle Ubuntu-Server-Cloud-Image 24.04 LTS (Prüfsumme wird kontrolliert;
   `UBUNTU=jammy` für 22.04), legt die VM per cloud-init an, startet sie und wartet, bis das Tool
   läuft (ca. 3–8 Minuten).
4. Am Ende stehen Adresse und Zugangsdaten am Bildschirm, gespeichert in
   `/root/oegk-vm-<VMID>-zugang.txt` auf dem Proxmox-Host.

Voraussetzungen: Proxmox VE 7.2 oder neuer, Internetzugang für Host und VM (Ubuntu-Image,
Pakete, Python-Bibliotheken). Falls kein Storage den Inhaltstyp „Snippets“ hat, aktiviert das
Script ihn auf `local` (wird für cloud-init gebraucht).

Beispiel mit fester IP ohne Rückfragen:

```bash
VMID=150 IP=192.168.1.50/24 GW=192.168.1.1 bash dist/stv-vm.sh -y
```

Alle Optionen: `bash dist/stv-vm.sh --help`

## Datenschutz

Im Repository liegen keine Abrechnungsdaten. Importierte PDFs und Auswertungen liegen nur in
der VM unter `/srv/oegk/data` und gehören nicht ins Repository (siehe `.gitignore`).

## Verwendung

**Variante A – Weboberfläche (Assistent):** `http://<IP der VM>/` öffnen, anmelden, dann

1. ÖGK-Belege **alt** ablegen (Drag & Drop oder Klick)
2. ÖGK-Belege **neu** ablegen
3. **Weiter**
4. DN-Lohnartenliste **alt** ablegen
5. DN-Lohnartenliste **neu** ablegen
6. **Auswertung starten**
7. **Dienstnehmer auswählen:** Es werden nur DN vorgeschlagen, bei denen sich durch die Aufrollung
   etwas geändert hat. Angehakt = wird in der Abrechnung inkl. Aufrollungen berücksichtigt (Summe
   wird live mitgerechnet). Später jederzeit über „Dienstnehmer auswählen“ änderbar.

Felder dürfen leer bleiben. Das Tool prüft, ob die Belege im richtigen Feld liegen (Listenart) und ob
die alten wirklich älter sind als die neuen (Druckzeitpunkt), und meldet Abweichungen.

**Variante B – Netzwerkordner:** PDFs nach `\\<IP der VM>\OEGK-Eingang` kopieren
(Benutzer/Passwort des Administrator-Zugangs aus der Installation). Sie werden innerhalb von ca. 10 Sekunden importiert
und aus dem Eingang entfernt. Nicht lesbare Dateien landen mit Fehlerbeschreibung in `OEGK-Fehler`.

Die Auswertungen liegen danach in `\\<IP der VM>\OEGK-Auswertungen` bzw. in der Weboberfläche:

- `OEGK_<Beitragskonto>_<Jahr>_Differenzen_Aufrollung.xlsx` / `.pdf` – ÖGK-Abrechnungen
- `Lohnartenliste_<Jahr>_Differenzen_Aufrollung.xlsx` / `.pdf` – DN-Lohnartenlisten

  Je Jahr eine Datei, alle Monate mit mindestens zwei Versionen auf einem Blatt.
- `<Liste>_<JJJJ-MM>_inkl_Aufrollungen.xlsx` / `.pdf` – die **aktuelle Abrechnung** (neuester Monat
  mit nur einer Version) mit allen Dienstnehmern; bei aufgerollten DN darunter je Monat eine
  Differenzzeile und „inkl. Aufrollungen“, dann Gruppensummen, Listensumme, Summe der Differenzen
  und das Ergebnis „inkl. Aufrollungen“.
  Berücksichtigt werden Aufrollungen, deren neue Liste im selben Kalendermonat gedruckt wurde wie
  die aktuelle Abrechnung (gleicher Abrechnungslauf). Bei der ÖGK-Abrechnung wird für Zeilen mit
  BV-Beitrag, aber leerem Gesamt (z. B. nur BV) das Gesamt ergänzt und als eigene Zeile ausgewiesen.
- **Abfrage „schon verrechnet?“**: Auf der Startseite stehen alle Aufrollungsdifferenzen des
  aktuellen Laufs. Was bereits früher aufgerollt/verrechnet wurde, mit einem Klick markieren –
  es fällt aus der Liste „inkl. Aufrollungen“ heraus und wird dort als Fußnote angeführt.
  Die Auswahl wird gespeichert (`/srv/oegk/data/bereits_verrechnet.json`).
- Wird eine weitere Liste importiert, wird die Auswertung automatisch neu erzeugt.

### So wird verglichen

- **Alt/neu** ergibt sich aus dem **Druckzeitpunkt in der Fußzeile**, nicht aus dem Dateinamen.
- Pro Monat wird die **älteste mit der neuesten** Version verglichen. In der Weboberfläche
  (Monat anklicken) können beliebige zwei Versionen gewählt und einzeln exportiert werden.
- Identische Dateien bzw. Listen mit gleichem Inhalt und Druckzeitpunkt werden als Duplikat
  erkannt und nicht doppelt gezählt.
- Je Dienstnehmer alle Beträge jeweils alt, neu, Differenz (neu minus alt). Bei der ÖGK-Abrechnung
  erscheint die E-Card-Spalte nur, wenn sie sich irgendwo ändert.
- **Kontrollzeile** je Monat: Differenz der Listensummen aus dem PDF muss der Summe der
  Einzeldifferenzen entsprechen. Abweichungen werden rot als „Prüfung“ ausgewiesen.
- Umnummerierungen (gleicher Name, andere DN-Nr.), zusätzliche Dienstnehmer mit 0,00 und
  Auffälligkeiten (z. B. BV ohne Betrag/Gesamt) werden als Hinweis unter dem Monat angeführt.
- In der Excel-Datei stehen **feste Werte**, keine Formeln.

### Leere Felder

Ist bei einem Dienstnehmer ein Feld leer, obwohl andere Beträge vorhanden sind (z. B. nur BV,
kein Betrag/Gesamt), erscheint auf der Startseite die Abfrage **„Leere Felder prüfen“** mit
einem rechnerischen Vorschlag (z. B. Gesamt = BV + E-Card + Betrag). Man kann den Vorschlag
übernehmen, einen anderen Wert eingeben oder bestätigen, dass das Feld leer bleibt. Die Eingaben
werden gespeichert (`/srv/oegk/data/korrekturen.json`) und in allen Auswertungen verwendet; im Beleg
„inkl. Aufrollungen“ stehen ergänzte Werte in einer eigenen Zeile „Manuell ergänzt“. Solange eine
Abfrage offen ist, trägt der Beleg einen roten Vermerk „PRÜFUNG OFFEN“.

Bereits beantwortete Abfragen stehen darunter unter **„Bereits geprüfte Felder“**: Wert **ändern**
oder **„Erneut prüfen“** (Entscheidung zurücknehmen, das Feld erscheint wieder als offene Abfrage).
In der Kontrollrechnung führt jede fehlerhafte Zeile über „Feld prüfen“ bzw. „Liste prüfen“ zur
Ursache; „↻ Erneut prüfen“ rechnet alles neu (passiert nach jeder Korrektur auch automatisch).

### Kontrollrechnung ÖGK ↔ Lohnartenliste

Nach jeder Auswertung prüft das Tool je Monat (neueste Version beider Listen) und für den Beleg
„inkl. Aufrollungen“: **ÖGK Gesamt − E-Card = SV-DN-Anteil + SV-DG-Anteil + MV-DG** der
DN-Lohnartenliste. Jede Differenz ist ein Fehler und wird je Dienstnehmer mit Hinweis aufgelistet
(Startseite, Karte „Kontrollrechnung“, sowie `Kontrollrechnung_OEGK_Lohnarten_<Jahr>.pdf/.xlsx`).
Eine E-Card-Gebühr ist nur im November zulässig; ein Betrag ≠ 0 in einem anderen Monat wird als
Fehler gemeldet. Einstellbar in `/etc/oegk/oegk.env`: `OEGK_ECARD_ABZIEHEN=1`, `OEGK_ECARD_MONAT=11`.

### Neue Abrechnung

Oben rechts **„＋ Neue Abrechnung“** leert Felder, importierte Listen, Auswertungen, „schon verrechnet“
und ergänzte Felder für die nächste Abrechnung. Vorher kommt die Abfrage, ob archiviert werden soll:
**Ja** → dauerhaft unter „Frühere Abrechnungen“ (Excel/PDF abrufbar, wiederherstellbar);
**Nein** → Papierkorb, nach 30 Tagen gelöscht (`OEGK_PAPIERKORB_TAGE`), bis dahin wiederherstellbar.
Ablage in der VM: `/srv/oegk/data/abgeschlossen/` bzw. `/srv/oegk/data/papierkorb/`.

### Benutzer und Rechte

Anmeldung über die Anmeldeseite (Abmelden oben rechts). Der Zugang aus der Installation
(`OEGK_USER`/`OEGK_PASS` in `/etc/oegk/oegk.env`) ist immer Administrator und zugleich der
Zugang zur Netzwerkfreigabe. Weitere Benutzer legt man unter **Verwaltung → Benutzerverwaltung** an
und vergibt je Benutzer die Rechte:

| Recht | erlaubt |
|---|---|
| Aufrollungsrechner | Belege importieren, Dienstnehmer auswählen, leere Felder, Kontrollrechnung, aktuelle Auswertungen |
| Neue Abrechnung | aktuelle Abrechnung archivieren bzw. in den Papierkorb legen |
| Frühere Abrechnungen | archivierte Abrechnungen ansehen, herunterladen, wiederherstellen |
| Update | Programm-Updates |
| Admin | Benutzerverwaltung, umfasst alle Rechte |

Das Menü zeigt nur erlaubte Bereiche; direkte Aufrufe ohne Recht werden abgewiesen.
Passwörter werden nur als Hash gespeichert (`/srv/oegk/data/benutzer.json`), jeder kann sein
Passwort unter „Mein Konto“ ändern. Neue Berechnungen bekommen ein eigenes Recht (`app/oegk/auth.py`).

### Seitenmenü

Ein Klick im Menü zeigt nur diesen Bereich; **„Übersicht (alle Bereiche)“** zeigt alles auf einer Seite.

## Weitere Berechnungen

### Kostenstellenliste (Sachbezug zuordnen)

Menü **Weitere Berechnungen → Kostenstellenliste** (Recht „Kostenstellenliste“): Excel-Export der
Kostenstellenliste hochladen (Blatt 1 Kostenstellen mit Dienstnehmern und Beträgen, Blatt
„Kostenstellen Sachbezug“ mit DN-Nr, Lohnart, Kostenstellen-Nr, Betrag; optional Blatt
„Kostenstellenliste Gesamt“). Das Tool ordnet jeden Sachbezug über Kostenstellen-Nr + DN-Nr zu und
gibt die Originalmappe mit zwei zusätzlichen Spalten **Sachbezug** und **Summe** (Betrag + Sachbezug)
je Dienstnehmer und je Kostenstelle zurück, dazu Gesamtsumme und Kontrolle gegen die Blattsummen
(Excel mit festen Werten + PDF A4 hoch, mit Vorschau). Ist ein DN in der Kostenstelle nicht gelistet,
wird eine Zeile ergänzt; unbekannte Kostenstellen werden als „nicht zugeordnet“ gemeldet.
Die Ergebnisse werden bei „Neue Abrechnung“ mit archiviert.

## Update (online und offline)

In der Weboberfläche oben rechts **„Update“** öffnen:

- **Online-Update:** „Nach Updates suchen“ zeigt die neueste Version aus dem GitHub-Repo,
  „Online-Update jetzt installieren“ lädt und installiert sie (VM braucht Internetzugang).
- **Offline-Update:** Update-Paket hochladen – `dist/oegk-tool.tar.gz` aus `./build.sh` oder
  `https://github.com/gmbh07/stv-aufrollungsrechner/archive/refs/heads/main.tar.gz`.

Daten (`/srv/oegk/data`) und Einstellungen samt Passwort (`/etc/oegk/oegk.env`) bleiben erhalten.
Das Paket wird vorher geprüft (gültiges tar.gz, keine unzulässigen Pfade/Links, enthält das
Programm). Schlägt die Installation fehl, wird die bisherige Version automatisch wiederhergestellt.
Status und Protokoll stehen auf der Update-Seite.

Technik: Die Weboberfläche läuft ohne root-Rechte und legt nur einen Auftrag in
`/srv/oegk/data/update/` ab; `oegk-update.path` startet daraufhin `oegk-update.service`
(`/usr/local/sbin/oegk-update`, root), der `install.sh` im Update-Modus ausführt.
In der Konsole geht es auch direkt: `sudo oegk-update online` bzw.
`sudo oegk-update offline /pfad/oegk-tool.tar.gz`. Einstellbar in `/etc/oegk/oegk.env`:
`OEGK_UPDATE_REPO`, `OEGK_UPDATE_BRANCH`, `OEGK_GITHUB_TOKEN` (nur falls das Repo privat wird).

## Wartung

| Aufgabe | Befehl in der VM |
|---|---|
| Status / Log | `sudo systemctl status oegk` · `sudo journalctl -u oegk -f` |
| Passwort ändern | `/etc/oegk/oegk.env` bearbeiten, dann `sudo systemctl restart oegk` und `sudo smbpasswd oegk` |
| Update | Weboberfläche → „Update“ oder `sudo oegk-update online` (siehe oben) |
| Daten | `/srv/oegk/data` (archiv, auswertungen, eingang, fehler) – in Proxmox-Backup enthalten |

Manuelle Installation ohne Proxmox-Script (Debian 12/13, Ubuntu 22.04+, auch LXC):
`tar xzf oegk-tool.tar.gz && sudo bash install.sh`

## Grenzen

- Erkannt werden die Layouts „Abrechnung ÖGK“ und „DN-Lohnartenliste“ aus der Lohnverrechnung.
  Ändert sich das Layout des Exports, meldet die Kontrollzeile eine Abweichung.
- Gescannte PDFs (Bild statt Text) werden nicht unterstützt.
