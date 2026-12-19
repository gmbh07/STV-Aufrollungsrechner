"""Erzeugt die Differenz-Auswertung als Excel (feste Werte, A4 hoch) und PDF.

Zwei Darstellungen mit demselben Rechenschema (alt, neu, Differenz = neu minus alt):
  - quer:  je Spalte drei Spalten alt | neu | Diff.   (ÖGK-Abrechnung, wenige Spalten)
  - block: je Dienstnehmer drei Zeilen alt / neu / Diff. (DN-Lohnartenliste, 8 Spalten)
"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import registerFontFamily
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from .compare import MonatsVergleich, fmt
from .parser import TYPES

MONATSNAMEN = ["Jän", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]
NUMFMT = "#,##0.00;[Red]-#,##0.00"
# Kurzbeschriftung für Tabellenköpfe
KURZ = {"bv": "BV", "ecard": "E-Card", "betrag": "Betrag", "gesamt": "Gesamt",
        "brutto": "Brutto", "sv_dn": "SV-DN-Anteil", "sv_dg": "SV-DG-Anteil", "mv_dg": "MV-DG",
        "kommst": "KommSt", "db": "DB", "dg_gesamt": "Gesamt DG-Anteile", "ueberweisung": "Überweisung ÖGK"}


def _druck(iso: str | None) -> str:
    if not iso:
        return "unbekannt"
    return datetime.fromisoformat(iso).strftime("%d.%m.%Y %H:%M")


class Layout:
    """Gemeinsames Zeilenmodell für Excel und PDF."""

    def __init__(self, vgl: list[MonatsVergleich], zeitraum: str):
        self.vgl = vgl
        self.zeitraum = zeitraum
        self.typ = vgl[0].typ
        t = TYPES[self.typ]
        if self.typ == "oegk":
            ecard = any(z.diff("ecard") != 0 for mv in vgl for z in mv.zeilen)
            self.cols = ["bv", "ecard", "betrag", "gesamt"] if ecard else ["bv", "betrag", "gesamt"]
        else:
            self.cols = list(t["cols"])
        self.block = len(self.cols) > 4
        self.first_num = 3 if self.block else 2
        self.ncols = self.first_num + (len(self.cols) if self.block else 3 * len(self.cols))
        self.titel = f"{t['titel_mehrzahl']} {zeitraum} – Differenzen nach Aufrollung (neu minus alt)"
        ab = vgl[0].neu
        teile = [x for x in (ab.firma, f"Beitragskonto {ab.konto}" if ab.konto else "") if x]
        if self.typ == "oegk" and "ecard" not in self.cols:
            teile.append("E-Card-Gebühr in keinem Monat verändert")
        if self.block:
            teile.append("je Dienstnehmer drei Zeilen: alt / neu / Differenz")
        self.sub = " · ".join(teile)

    # Kopfzeile
    def head(self, sep: str = " ") -> list[str]:
        if self.block:
            umbruch = {"sv_dn": "SV-DN-\nAnteil", "sv_dg": "SV-DG-\nAnteil", "dg_gesamt": "Gesamt\nDG-Anteile",
                       "ueberweisung": "Überw.\nÖGK"}
            return ["DN", "Name", ""] + [umbruch.get(c, KURZ[c]) for c in self.cols]
        h = ["DN", "Name"]
        for c in self.cols:
            h += [f"{KURZ[c]}{sep}alt", f"{KURZ[c]}{sep}neu", f"Diff.{sep}{KURZ[c]}"]
        return h

    def gesamt_label(self) -> str:
        if len(self.vgl) == 1:
            return f"GESAMT {self.vgl[0].monat}"
        return "GESAMT " + " + ".join(MONATSNAMEN[int(mv.monat[:2]) - 1] for mv in self.vgl)

    @staticmethod
    def abschnitt_kopf(mv: MonatsVergleich) -> str:
        return f"{mv.monat}   (alt: Druck {_druck(mv.alt.druck)} · neu: Druck {_druck(mv.neu.druck)})"

    @staticmethod
    def notiz(mv: MonatsVergleich) -> str:
        if not mv.zeilen and not mv.notizen:
            return "Keine Differenzen – Listen inhaltlich identisch."
        if not mv.notizen:
            return "Keine weiteren Änderungen."
        zus = [n for n in mv.notizen if n.startswith("Zusätzlich in neuer Liste")]
        rest = [n for n in mv.notizen if n not in zus]
        if rest:
            txt = "Ohne Betragsauswirkung: " + "; ".join(n.rstrip(".") for n in rest)
            if zus:
                txt += "; zusätzlich " + "; ".join(n.replace("Zusätzlich in neuer Liste: ", "").rstrip(".") for n in zus)
            return txt + "."
        return " ".join(n.rstrip(".") + " (keine Betragsauswirkung)." for n in zus)

    def zeilen(self, mv: MonatsVergleich):
        """(art, werte, block_nr): art in row/rowd/sum/sumd/ctrl/ctrld/note."""
        cols, out = self.cols, []
        if self.block:
            for b, z in enumerate(mv.zeilen):
                dn = int(z.dn) if z.dn.isdigit() else z.dn
                out.append(("row", [dn, z.name, "alt"] + [z.alt.get(c) for c in cols], b))
                out.append(("row", ["", z.hinweis, "neu"] + [z.neu.get(c) for c in cols], b))
                out.append(("rowd", ["", "", "Diff."] + [z.diff(c) for c in cols], b))
            if mv.zeilen:
                out.append(("sum", ["", f"Summe {mv.monat}", "alt"] + [mv.summe("alt", c) for c in cols], -1))
                out.append(("sum2", ["", "", "neu"] + [mv.summe("neu", c) for c in cols], -1))
                out.append(("sumd", ["", "", "Diff."] + [mv.summe_diff(c) for c in cols], -1))
            a = [mv.liste("alt", c) for c in cols]
            n = [mv.liste("neu", c) for c in cols]
            if any(v is not None for v in a) and any(v is not None for v in n):
                out.append(("ctrl", ["", "Kontrolle Listensumme PDF", "alt"] + a, -1))
                out.append(("ctrl", ["", "", "neu"] + n, -1))
                out.append(("ctrl", ["", "", "Diff."] + [round(y - x, 2) if x is not None and y is not None else None
                                                         for x, y in zip(a, n)], -1))
        else:
            for z in mv.zeilen:
                vals = []
                for c in cols:
                    vals += [z.alt.get(c), z.neu.get(c), z.diff(c)]
                name = z.name + (f" ({z.hinweis})" if z.hinweis else "")
                out.append(("row", [int(z.dn) if z.dn.isdigit() else z.dn, name] + vals, 0))
            if mv.zeilen:
                vals = []
                for c in cols:
                    vals += [mv.summe("alt", c), mv.summe("neu", c), mv.summe_diff(c)]
                out.append(("sum", ["", f"Summe {mv.monat}"] + vals, -1))
            vals, kontrolle = [], False
            for c in cols:
                a, n = mv.liste("alt", c), mv.liste("neu", c)
                if a is not None and n is not None:
                    kontrolle = True
                    vals += [a, n, round(n - a, 2)]
                else:
                    vals += [None, None, None]
            if kontrolle:
                out.append(("ctrl", ["", "Kontrolle Listensumme PDF"] + vals, -1))
        out.append(("note", [self.notiz(mv)], -1))
        return out

    def gesamt_zeile(self) -> list:
        total = {c: round(sum(mv.summe_diff(c) for mv in self.vgl), 2) for c in self.cols}
        if self.block:
            return ["", self.gesamt_label(), "Diff."] + [total[c] for c in self.cols]
        row = ["", self.gesamt_label()] + [None] * (3 * len(self.cols))
        for k, c in enumerate(self.cols):
            row[2 + 3 * k + 2] = total[c]
        return row

    def hinweise(self) -> list[str]:
        return [h for mv in self.vgl for h in mv.hinweise]

    def warnungen(self) -> list[str]:
        return [w for mv in self.vgl for w in mv.warnungen]


# ------------------------------------------------------------------ Excel
def write_xlsx(vgl: list[MonatsVergleich], path: Path, zeitraum: str) -> None:
    L = Layout(vgl, zeitraum)
    ncols, fn = L.ncols, L.first_num
    last = get_column_letter(ncols)
    wb = Workbook()
    ws = wb.active
    ws.title = f"Differenzen {zeitraum}"[:31].replace(".", "-")

    f8, f8b = Font(size=8), Font(size=8, bold=True)
    thin = Side(style="thin")
    hdr_fill = PatternFill("solid", fgColor="D9D9D9")
    sec_fill = PatternFill("solid", fgColor="F2F2F2")
    blk_fill = PatternFill("solid", fgColor="F7F9FB")

    ws["A1"], ws["A1"].font = L.titel, Font(size=12, bold=True)
    ws["A2"], ws["A2"].font = L.sub, Font(size=8)
    for i, h in enumerate(L.head(), 1):
        cell = ws.cell(row=4, column=i, value=h)
        cell.font, cell.fill = f8b, hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=thin)
    ws.row_dimensions[4].height = 24
    ws.print_title_rows = "4:4"

    r = 5
    for mv in vgl:
        ws.cell(row=r, column=1, value=L.abschnitt_kopf(mv)).font = f8b
        for i in range(1, ncols + 1):
            ws.cell(row=r, column=i).fill = sec_fill
        ws.merge_cells(f"A{r}:{last}{r}")
        r += 1
        for art, vals, blk in L.zeilen(mv):
            if art == "note":
                cell = ws.cell(row=r, column=1, value=vals[0])
                cell.font = Font(size=7, italic=True)
                ws.merge_cells(f"A{r}:{last}{r}")
                r += 2
                continue
            for i, v in enumerate(vals, 1):
                cell = ws.cell(row=r, column=i, value=v if v != "" else None)
                cell.font = f8
                if i > fn:
                    cell.number_format = NUMFMT
                if L.block and i == fn:
                    cell.alignment = Alignment(horizontal="center")
                if L.block and blk >= 0 and blk % 2 == 1:
                    cell.fill = blk_fill
                if art in ("sum", "sum2", "sumd", "rowd"):
                    cell.font = f8b if art in ("sumd", "rowd") or not L.block else f8
                if art == "sum":
                    cell.border = Border(top=thin)
                if art == "rowd":
                    cell.border = Border(bottom=Side(style="hair"))
                if art == "ctrl":
                    cell.font = Font(size=8, italic=True, color="595959")
            r += 1

    for i, v in enumerate(L.gesamt_zeile(), 1):
        cell = ws.cell(row=r, column=i, value=v if v != "" else None)
        cell.font = f8b
        if i > fn:
            cell.number_format = NUMFMT
        cell.border = Border(top=thin, bottom=Side(style="double"))
    r += 2
    for h in L.hinweise():
        ws.cell(row=r, column=1, value="Hinweis: " + h).font = Font(size=7, italic=True)
        r += 1
    for w in L.warnungen():
        ws.cell(row=r, column=1, value="Prüfung: " + w).font = Font(size=7, italic=True, color="C00000")
        r += 1

    widths = {"A": 4.5, "B": 21.0}
    if L.block:
        widths["C"] = 5.0
        for i in range(4, ncols + 1):
            widths[get_column_letter(i)] = 10.0
    else:
        for i in range(3, ncols + 1):
            widths[get_column_letter(i)] = 7.5 if (i - 3) // 3 == 0 else 9.0
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = 0.6
    ws.print_options.horizontalCentered = True
    ws.oddFooter.center.text = f"Erstellt {datetime.now():%d.%m.%Y}"
    ws.oddFooter.center.size = 7
    wb.save(path)


# ------------------------------------------------------------------ PDF
_FONT = "Helvetica"
_FONT_B = "Helvetica-Bold"
_FONT_I = "Helvetica-Oblique"


def _fonts() -> None:
    """DejaVu verwenden, falls vorhanden (Umlaute/Pfeile sicher), sonst Helvetica."""
    global _FONT, _FONT_B, _FONT_I
    base = Path("/usr/share/fonts/truetype/dejavu")
    files = {"DejaVu": "DejaVuSans.ttf", "DejaVu-B": "DejaVuSans-Bold.ttf", "DejaVu-I": "DejaVuSans-Oblique.ttf"}
    try:
        if not (base / files["DejaVu"]).exists():
            return
        registered = pdfmetrics.getRegisteredFontNames()
        for name, fn in files.items():
            if name not in registered:
                src = base / fn if (base / fn).exists() else base / files["DejaVu"]
                pdfmetrics.registerFont(TTFont(name, str(src)))
        for fam in files:
            registerFontFamily(fam, normal=fam, bold="DejaVu-B", italic="DejaVu-I", boldItalic="DejaVu-B")
        _FONT, _FONT_B, _FONT_I = "DejaVu", "DejaVu-B", "DejaVu-I"
    except Exception:  # noqa: BLE001
        _FONT, _FONT_B, _FONT_I = "Helvetica", "Helvetica-Bold", "Helvetica-Oblique"


def write_pdf(vgl: list[MonatsVergleich], path: Path, zeitraum: str) -> None:
    _fonts()
    L = Layout(vgl, zeitraum)
    ncols, fn = L.ncols, L.first_num
    st_t = ParagraphStyle("t", fontName=_FONT_B, fontSize=12, leading=15)
    st_s = ParagraphStyle("s", fontName=_FONT, fontSize=7.5, leading=10)
    st_n = ParagraphStyle("n", fontName=_FONT_I, fontSize=6.5, leading=8)
    st_w = ParagraphStyle("w", parent=st_n, textColor=colors.HexColor("#C00000"))
    st_h = ParagraphStyle("h", fontName=_FONT_B, fontSize=6.5, leading=7.5, alignment=1)
    grey, red = colors.HexColor("#595959"), colors.HexColor("#C00000")

    data = [[Paragraph(h.replace("\n", "<br/>"), st_h) if L.block else h for h in L.head("\n")]]
    style = [
        ("FONT", (0, 0), (-1, -1), _FONT, 7),
        ("FONT", (0, 0), (-1, 0), _FONT_B, 7),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9D9D9")),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "MIDDLE"),
        ("LINEBELOW", (0, 0), (-1, 0), 0.5, colors.black),
        ("ALIGN", (fn, 1), (-1, -1), "RIGHT"),
        ("ALIGN", (0, 1), (0, -1), "RIGHT"),
        ("TOPPADDING", (0, 1), (-1, -1), 1.2),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 1.2),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
    ]
    if L.block:
        style.append(("ALIGN", (2, 1), (2, -1), "CENTER"))
        style.append(("TEXTCOLOR", (2, 1), (2, -1), grey))

    def numcell(v):
        return fmt(v) if isinstance(v, (int, float)) else (v or "")

    def neg_red(vals, i):
        for k, v in enumerate(vals[fn:]):
            if isinstance(v, (int, float)) and v < 0:
                style.append(("TEXTCOLOR", (fn + k, i), (fn + k, i), red))

    for mv in vgl:
        i = len(data)
        data.append([L.abschnitt_kopf(mv)] + [""] * (ncols - 1))
        style += [("SPAN", (0, i), (-1, i)), ("FONT", (0, i), (-1, i), _FONT_B, 7),
                  ("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F2F2F2")),
                  ("ALIGN", (0, i), (-1, i), "LEFT"), ("TOPPADDING", (0, i), (-1, i), 3)]
        for art, vals, blk in L.zeilen(mv):
            i = len(data)
            if art == "note":
                data.append([Paragraph(vals[0], st_n)] + [""] * (ncols - 1))
                style += [("SPAN", (0, i), (-1, i)), ("BOTTOMPADDING", (0, i), (-1, i), 6)]
                continue
            row = [str(v) if v not in (None, "") else "" for v in vals[:fn]] + [numcell(v) for v in vals[fn:]]
            data.append(row)
            if L.block and blk >= 0 and blk % 2 == 1:
                style.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F5F7FA")))
            if art == "sum":
                style.append(("LINEABOVE", (1, i), (-1, i), 0.4, colors.black))
                if not L.block:
                    style.append(("FONT", (0, i), (-1, i), _FONT_B, 7))
            if art in ("rowd", "sumd"):
                style.append(("FONT", (0, i), (-1, i), _FONT_B, 7))
            if art == "rowd":
                style.append(("LINEBELOW", (0, i), (-1, i), 0.25, colors.HexColor("#BBBBBB")))
            if art == "ctrl":
                style += [("FONT", (0, i), (-1, i), _FONT_I, 7), ("TEXTCOLOR", (0, i), (-1, i), grey)]
            if L.block and len(vals) > 1 and isinstance(vals[1], str) and art == "row" and vals[0] == "" and vals[1]:
                style.append(("FONT", (1, i), (1, i), _FONT_I, 6))   # Hinweis unter dem Namen
            neg_red(vals, i)

    i = len(data)
    gz = L.gesamt_zeile()
    data.append([str(v) if v not in (None, "") else "" for v in gz[:fn]] + [numcell(v) for v in gz[fn:]])
    neg_red(gz, i)
    style += [("FONT", (0, i), (-1, i), _FONT_B, 7.5), ("LINEABOVE", (0, i), (-1, i), 0.5, colors.black),
              ("LINEBELOW", (0, i), (-1, i), 1.2, colors.black), ("TOPPADDING", (0, i), (-1, i), 3)]

    avail = A4[0] - 24 * mm
    if L.block:
        fixed = [8 * mm, 36 * mm, 8 * mm]
    else:
        fixed = [8 * mm, 38 * mm]
    num_w = (avail - sum(fixed)) / (ncols - fn)
    t = Table(data, colWidths=fixed + [num_w] * (ncols - fn), repeatRows=1)
    t.setStyle(TableStyle(style))

    story = [Paragraph(L.titel, st_t), Paragraph(L.sub, st_s), Spacer(1, 4 * mm), t, Spacer(1, 4 * mm)]
    story += [Paragraph("Hinweis: " + h, st_n) for h in L.hinweise()]
    story += [Paragraph("Prüfung: " + w, st_w) for w in L.warnungen()]

    erstellt = f"Erstellt {datetime.now():%d.%m.%Y %H:%M}"

    def footer(canv, doc):
        canv.saveState()
        canv.setFont(_FONT, 6.5)
        canv.drawCentredString(A4[0] / 2, 8 * mm, f"{erstellt} · Seite {doc.page}")
        canv.restoreState()

    doc = SimpleDocTemplate(str(path), pagesize=A4, leftMargin=12 * mm, rightMargin=12 * mm,
                            topMargin=14 * mm, bottomMargin=14 * mm, title=L.titel)
    doc.build(story, onFirstPage=footer, onLaterPages=footer)


# ------------------------------------------------------------------ Aktuelle Abrechnung inkl. Aufrollungen
def inkl_zeilen(basis_ab, monat: str, vgl: list[MonatsVergleich]):
    """Komplette aktuelle Liste: alle DN mit ihren Werten; bei aufgerollten DN darunter je
    Aufrollungsmonat eine Differenzzeile und eine Zeile „inkl. Aufrollungen“.
    Danach je DN-Gruppe eine Summe und am Ende Liste / Differenzen / Ergebnis."""
    typ = basis_ab.typ
    cols = list(TYPES[typ]["cols"])
    basis_rows = [r for r in basis_ab.rows if r.monat == monat]
    if typ == "oegk" and all(r.val("ecard") == 0 for r in basis_rows) \
            and all(z.diff("ecard") == 0 for mv in vgl for z in mv.zeilen):
        cols.remove("ecard")

    # Differenzen je DN sammeln (Reihenfolge der Aufrollungsmonate)
    diffs: dict[str, list] = {}
    namen, gruppen = {}, {}
    for mv in vgl:
        for z in mv.zeilen:
            d = [z.diff(c) for c in cols]
            if not any(d):
                continue
            diffs.setdefault(z.dn, []).append((mv.monat, d))
            namen.setdefault(z.dn, z.name)
            g = next((r.gruppe for r in mv.neu.rows if r.dn == z.dn and r.monat == mv.monat), "")
            gruppen.setdefault(z.dn, g)

    # manuell ergänzte Felder (im PDF leer) – fehlen in der Listensumme und werden eigens ausgewiesen
    korrektur = [0.0] * len(cols)
    korr_txt = []
    eintraege = []
    for r in basis_rows:
        vals = [r.get(c) for c in cols]
        for c in r.korrigiert:
            if c in cols:
                korrektur[cols.index(c)] += r.val(c)
        if r.korrigiert:
            korr_txt.append(f"DN {r.dn} {r.name}")
        eintraege.append((r.gruppe, r.dn, r.name, vals))
    vorhanden = {r.dn for r in basis_rows}
    for dn in diffs:
        if dn not in vorhanden:
            eintraege.append((gruppen.get(dn, ""), dn, namen[dn] + f" (nicht in {monat})", [None] * len(cols)))
    reihenfolge = []
    for g, *_ in eintraege:
        if g not in reihenfolge:
            reihenfolge.append(g)

    def key(e):
        return int(e[1]) if e[1].isdigit() else 10 ** 9

    rows = []
    summe_diff = [0.0] * len(cols)
    for g in reihenfolge:
        if g:
            rows.append(("gruppe", f"DN Gruppe: {g}", [None] * len(cols)))
        gsum = [0.0] * len(cols)
        for _, dn, name, vals in sorted([e for e in eintraege if e[0] == g], key=key):
            rows.append(("dn" if dn not in diffs else "dnauf", f"{dn}  {name}", vals))
            inkl = [v or 0.0 for v in vals]
            for m, d in diffs.get(dn, []):
                rows.append(("diff", f"      Aufrollung {m}", d))
                inkl = [a + b for a, b in zip(inkl, d)]
                summe_diff = [a + b for a, b in zip(summe_diff, d)]
            inkl = [round(v, 2) for v in inkl]
            if dn in diffs:
                rows.append(("dninkl", "      inkl. Aufrollungen", inkl))
            gsum = [a + b for a, b in zip(gsum, inkl)]
        if g:  # ohne DN-Gruppen (ÖGK) wäre die Gruppensumme gleich dem Endergebnis
            rows.append(("gsum", f"Summe {g} inkl. Aufrollungen" if diffs else f"Summe {g}",
                         [round(v, 2) for v in gsum]))
    liste = basis_ab.listensumme(monat)
    lsum = [liste.get(c) if liste.get(c) is not None
            else round(sum(r.val(c) for r in basis_rows), 2) for c in cols]
    summe_diff = [round(v, 2) for v in summe_diff]
    rows.append(("basis", f"{monat} laut Liste", lsum))
    if korr_txt:
        korrektur = [round(v, 2) for v in korrektur]
        rows.append(("korr", "Manuell ergänzt (Feld im PDF leer): " + ", ".join(korr_txt),
                     [v if v else None for v in korrektur]))
        lsum = [round((a or 0) + k, 2) for a, k in zip(lsum, korrektur)]
    rows.append(("sum", "Summe Differenzen aller Aufrollungen", summe_diff))
    rows.append(("total", f"{monat} inkl. Aufrollungen", [round((a or 0) + b, 2) for a, b in zip(lsum, summe_diff)]))
    return cols, rows


def write_inkl(basis_ab, monat: str, vgl: list[MonatsVergleich], xlsx: Path, pdf: Path,
               ausgelassen: list | None = None, offen: list | None = None) -> None:
    typ, druck, firma, konto = basis_ab.typ, basis_ab.druck, basis_ab.firma, basis_ab.konto
    cols, rows = inkl_zeilen(basis_ab, monat, vgl)
    titel = f"{TYPES[typ]['titel']} {monat} – inkl. Differenzen aus Aufrollungen"
    teile = [x for x in (firma, f"Beitragskonto {konto}" if konto else "") if x]
    teile.append(f"Liste {monat}: Druck {_druck(druck)}")
    teile.append("Aufrollungen: " + ", ".join(
        f"{mv.monat} (alt {_druck(mv.alt.druck)} / neu {_druck(mv.neu.druck)})" for mv in vgl))
    sub = " · ".join(teile)
    umbruch = {"sv_dn": "SV-DN-\nAnteil", "sv_dg": "SV-DG-\nAnteil", "dg_gesamt": "Gesamt\nDG-Anteile",
               "ueberweisung": "Überw.\nÖGK"}
    head = ["Zeile"] + [umbruch.get(c, KURZ[c]) for c in cols]

    # Excel
    wb = Workbook()
    ws = wb.active
    ws.title = f"{monat} inkl. Aufrollung".replace(".", "-")[:31]
    thin = Side(style="thin")
    ws["A1"], ws["A1"].font = titel, Font(size=12, bold=True)
    ws["A2"], ws["A2"].font = sub, Font(size=8)
    for i, h in enumerate(head, 1):
        c = ws.cell(row=4, column=i, value=h)
        c.font, c.fill = Font(size=8, bold=True), PatternFill("solid", fgColor="D9D9D9")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(bottom=thin)
    ws.row_dimensions[4].height = 24
    r = 5
    for art, label, vals in rows:
        ws.cell(row=r, column=1, value=label)
        for k, v in enumerate(vals, 2):
            ws.cell(row=r, column=k, value=v).number_format = NUMFMT
        for k in range(1, len(head) + 1):
            cell = ws.cell(row=r, column=k)
            cell.font = Font(size=8, bold=art in ("basis", "sum", "total", "gsum", "dninkl", "gruppe"),
                             italic=art in ("diff", "korr"))
            if art == "gruppe":
                cell.fill = PatternFill("solid", fgColor="F2F2F2")
            if art in ("gsum", "basis"):
                cell.border = Border(top=thin)
            if art == "dninkl":
                cell.border = Border(bottom=Side(style="hair"))
            if art == "sum":
                cell.border = Border(top=thin)
            if art == "total":
                cell.border = Border(top=thin, bottom=Side(style="double"))
                cell.fill = PatternFill("solid", fgColor="F2F2F2")
        r += 1
    hinweis = ""
    if ausgelassen:
        hinweis = ("Nicht berücksichtigt (bereits früher aufgerollt/verrechnet): " + "; ".join(
            f"{m} DN {z.dn} {z.name} ({TYPES[typ]['labels'][TYPES[typ]['haupt']]} {fmt(z.diff(TYPES[typ]['haupt']))})" for m, z in ausgelassen) + ".")
        ws.cell(row=r + 1, column=1, value=hinweis).font = Font(size=7, italic=True)
    warn = ""
    if offen:
        warn = ("PRÜFUNG OFFEN – leere Felder noch nicht bestätigt: " + "; ".join(
            f"DN {o['dn']} {o['name']}: {o['label']} (Vorschlag {fmt(o['vorschlag'])})" for o in offen) +
            ". Bitte in der Weboberfläche bestätigen oder Wert eingeben.")
        ws.cell(row=r + 2, column=1, value=warn).font = Font(size=8, bold=True, color="C00000")
    ws.column_dimensions["A"].width = 40
    for k in range(2, len(head) + 1):
        ws.column_dimensions[get_column_letter(k)].width = 10.5
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.print_options.horizontalCentered = True
    ws.oddFooter.center.text = f"Erstellt {datetime.now():%d.%m.%Y}"
    wb.save(xlsx)

    # PDF
    _fonts()
    st_t = ParagraphStyle("t", fontName=_FONT_B, fontSize=12, leading=15)
    st_s = ParagraphStyle("s", fontName=_FONT, fontSize=7.5, leading=10)
    st_h = ParagraphStyle("h", fontName=_FONT_B, fontSize=6.5, leading=7.5, alignment=1)
    data = [[Paragraph(h.replace("\n", "<br/>"), st_h) for h in head]]
    style = [("FONT", (0, 0), (-1, -1), _FONT, 7),
             ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9D9D9")),
             ("VALIGN", (0, 0), (-1, 0), "MIDDLE"), ("LINEBELOW", (0, 0), (-1, 0), 0.5, colors.black),
             ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
             ("TOPPADDING", (0, 1), (-1, -1), 2), ("BOTTOMPADDING", (0, 1), (-1, -1), 2),
             ("LEFTPADDING", (0, 0), (-1, -1), 2), ("RIGHTPADDING", (0, 0), (-1, -1), 2)]
    for art, label, vals in rows:
        i = len(data)
        data.append([label] + [fmt(v) if v is not None else "" for v in vals])
        if art in ("basis", "sum", "total", "gsum", "dninkl", "gruppe"):
            style.append(("FONT", (0, i), (-1, i), _FONT_B, 7))
        if art == "gruppe":
            style += [("SPAN", (0, i), (-1, i)), ("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F2F2F2")),
                      ("TOPPADDING", (0, i), (-1, i), 3)]
        if art == "dnauf":
            style.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#FFF8E1")))
        if art in ("diff", "dninkl"):
            style.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#FFF8E1")))
        if art == "diff":
            style += [("FONT", (0, i), (-1, i), _FONT_I, 7), ("TEXTCOLOR", (0, i), (0, i), colors.HexColor("#555555"))]
        if art == "dninkl":
            style.append(("LINEABOVE", (1, i), (-1, i), 0.3, colors.HexColor("#999999")))
        if art in ("gsum", "basis"):
            style.append(("LINEABOVE", (0, i), (-1, i), 0.5, colors.black))
        if art == "sum":
            style.append(("LINEABOVE", (0, i), (-1, i), 0.4, colors.black))
        if art == "total":
            style += [("LINEABOVE", (0, i), (-1, i), 0.6, colors.black),
                      ("LINEBELOW", (0, i), (-1, i), 1.2, colors.black),
                      ("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F2F2F2"))]
        if art == "korr":
            style += [("FONT", (0, i), (-1, i), _FONT_I, 7), ("TEXTCOLOR", (0, i), (-1, i), colors.HexColor("#555555"))]
        if art in ("diff", "sum"):
            for k, v in enumerate(vals, 1):
                if isinstance(v, (int, float)) and v < 0:
                    style.append(("TEXTCOLOR", (k, i), (k, i), colors.HexColor("#C00000")))
    avail = A4[0] - 24 * mm
    lw = 56 * mm
    t = Table(data, colWidths=[lw] + [(avail - lw) / len(cols)] * len(cols), repeatRows=1)
    t.setStyle(TableStyle(style))
    erstellt = f"Erstellt {datetime.now():%d.%m.%Y %H:%M}"

    def footer(canv, doc):
        canv.saveState()
        canv.setFont(_FONT, 6.5)
        canv.drawCentredString(A4[0] / 2, 8 * mm, f"{erstellt} · Seite {doc.page}")
        canv.restoreState()

    doc = SimpleDocTemplate(str(pdf), pagesize=A4, leftMargin=12 * mm, rightMargin=12 * mm,
                            topMargin=14 * mm, bottomMargin=14 * mm, title=titel)
    story = [Paragraph(titel, st_t), Paragraph(sub, st_s), Spacer(1, 4 * mm), t]
    if hinweis:
        story += [Spacer(1, 3 * mm), Paragraph(hinweis, ParagraphStyle("n", fontName=_FONT_I, fontSize=6.5, leading=8))]
    if warn:
        story += [Spacer(1, 2 * mm), Paragraph(warn, ParagraphStyle("w", fontName=_FONT_B, fontSize=8, leading=10,
                                                                     textColor=colors.HexColor("#C00000")))]
    doc.build(story,
              onFirstPage=footer, onLaterPages=footer)


# ------------------------------------------------------------------ Kontrollrechnung ÖGK ↔ Lohnartenliste
def write_kontrolle(k: dict, xlsx: Path, pdf: Path) -> None:
    ab = k["ecard_abziehen"]
    titel = "Kontrollrechnung ÖGK-Abrechnung ↔ DN-Lohnartenliste"
    regel = ("ÖGK Gesamt" + (" − E-Card" if ab else "") + " = Lohnartenliste SV-DN-Anteil + SV-DG-Anteil + MV-DG"
             " · Differenz ≠ 0 bedeutet Fehler · E-Card nur im November, sonst muss sie 0 sein")
    status = "✔ Alle Kontrollen in Ordnung" if not k["fehler"] else f"✘ {k['fehler']} Kontrolle(n) mit Differenz – Fehler prüfen"
    head = ["Monat", "Druck ÖGK", "Druck Lohnarten", "ÖGK Gesamt", "E-Card", "Lohnarten SV-DN + SV-DG + MV-DG",
            "Differenz", "Ergebnis"]
    zeilen = []
    for m in k["monate"]:
        zeilen.append(("m", [m["monat"], _druck(m["druck_oegk"]), _druck(m["druck_la"]), m["oegk"], m["ecard"],
                             m["la"], m["diff"], "OK" if m["ok"] else ("FEHLER E-Card" if m.get("ecard_falsch") and abs(m["diff"]) < 0.005 else "FEHLER")], m["ok"]))
    for i in k.get("inkl", []):
        zeilen.append(("i", [f"{i['monat']} inkl. Aufrollungen", "", "", i["oegk"], i["ecard"], i["la"], i["diff"],
                             "OK" if i["ok"] else "FEHLER"], i["ok"]))
    det_head = ["Monat", "DN", "Name", "ÖGK Gesamt", "E-Card", "Lohnarten", "Differenz", "Hinweis"]
    details = [[m["monat"], d["dn"], d["name"], d["oegk"], d["ecard"], d["la"], d["diff"], d["hinweis"]]
               for m in k["monate"] for d in m["details"]]

    # Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "Kontrollrechnung"
    thin = Side(style="thin")
    green, redf = PatternFill("solid", fgColor="E3F3E6"), PatternFill("solid", fgColor="FBE5E3")
    ws["A1"], ws["A1"].font = titel, Font(size=12, bold=True)
    ws["A2"], ws["A2"].font = regel, Font(size=8)
    ws["A3"], ws["A3"].font = status, Font(size=10, bold=True, color="1E7B34" if not k["fehler"] else "C00000")
    r = 5

    def kopf(h):
        nonlocal r
        for i, t in enumerate(h, 1):
            c = ws.cell(row=r, column=i, value=t)
            c.font, c.fill = Font(size=8, bold=True), PatternFill("solid", fgColor="D9D9D9")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = Border(bottom=thin)
        ws.row_dimensions[r].height = 24
        r += 1

    kopf(head)
    for art, vals, okk in zeilen:
        for i, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=i, value=v)
            c.font = Font(size=8, bold=(art == "i" or i == 8))
            if 4 <= i <= 7:
                c.number_format = NUMFMT
            if i == 8:
                c.fill = green if okk else redf
            if art == "i":
                c.border = Border(top=thin)
        r += 1
    if details:
        r += 1
        ws.cell(row=r, column=1, value="Abweichungen je Dienstnehmer").font = Font(size=9, bold=True)
        r += 1
        kopf(det_head)
        for vals in details:
            for i, v in enumerate(vals, 1):
                c = ws.cell(row=r, column=i, value=v)
                c.font = Font(size=8)
                if 4 <= i <= 7:
                    c.number_format = NUMFMT
            r += 1
    for col, w in zip("ABCDEFGH", (18, 15, 15, 12, 9, 14, 11, 34)):
        ws.column_dimensions[col].width = w
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.oddFooter.center.text = f"Erstellt {datetime.now():%d.%m.%Y}"
    wb.save(xlsx)

    # PDF
    _fonts()
    st_t = ParagraphStyle("t", fontName=_FONT_B, fontSize=12, leading=15)
    st_s = ParagraphStyle("s", fontName=_FONT, fontSize=7.5, leading=10)
    st_st = ParagraphStyle("st", fontName=_FONT_B, fontSize=10, leading=13,
                           textColor=colors.HexColor("#1E7B34" if not k["fehler"] else "#C00000"))
    st_h = ParagraphStyle("h", fontName=_FONT_B, fontSize=6.5, leading=7.5, alignment=1)
    st_c = ParagraphStyle("c", fontName=_FONT, fontSize=6.5, leading=7.5)

    def tabelle(h, rows, widths, okcol=None, oks=None, bold_rows=()):
        data = [[Paragraph(x, st_h) for x in h]]
        style = [("FONT", (0, 0), (-1, -1), _FONT, 7),
                 ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9D9D9")),
                 ("LINEBELOW", (0, 0), (-1, 0), 0.5, colors.black), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                 ("ALIGN", (3, 1), (6, -1), "RIGHT"),
                 ("TOPPADDING", (0, 1), (-1, -1), 2), ("BOTTOMPADDING", (0, 1), (-1, -1), 2),
                 ("LEFTPADDING", (0, 0), (-1, -1), 2), ("RIGHTPADDING", (0, 0), (-1, -1), 2),
                 ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#CCCCCC"))]
        for ri, vals in enumerate(rows, 1):
            data.append([fmt(v) if isinstance(v, (int, float)) and not isinstance(v, bool) and ci >= 3 else
                         (Paragraph(str(v), st_c) if ci == len(vals) - 1 and okcol is None else str(v))
                         for ci, v in enumerate(vals)])
            if okcol is not None:
                style += [("BACKGROUND", (okcol, ri), (okcol, ri), colors.HexColor("#E3F3E6" if oks[ri - 1] else "#FBE5E3")),
                          ("FONT", (okcol, ri), (okcol, ri), _FONT_B, 7), ("ALIGN", (okcol, ri), (okcol, ri), "CENTER")]
            d = vals[6]
            if isinstance(d, (int, float)) and abs(d) >= 0.005:
                style.append(("TEXTCOLOR", (6, ri), (6, ri), colors.HexColor("#C00000")))
            if ri - 1 in bold_rows:
                style += [("FONT", (0, ri), (-2, ri), _FONT_B, 7), ("LINEABOVE", (0, ri), (-1, ri), 0.5, colors.black)]
        t = Table(data, colWidths=widths, repeatRows=1)
        t.setStyle(TableStyle(style))
        return t

    avail = A4[0] - 24 * mm
    story = [Paragraph(titel, st_t), Paragraph(regel, st_s), Spacer(1, 2 * mm), Paragraph(status, st_st),
             Spacer(1, 4 * mm),
             tabelle(head, [v for _, v, _ in zeilen],
                     [x * avail for x in (0.15, 0.13, 0.13, 0.12, 0.08, 0.15, 0.11, 0.13)],
                     okcol=7, oks=[o for _, _, o in zeilen],
                     bold_rows=[i for i, (a, _, _) in enumerate(zeilen) if a == "i"])]
    if details:
        story += [Spacer(1, 6 * mm), Paragraph("Abweichungen je Dienstnehmer", ParagraphStyle(
            "h2", fontName=_FONT_B, fontSize=9, leading=12)), Spacer(1, 2 * mm),
                  tabelle(det_head, details, [x * avail for x in (0.08, 0.05, 0.2, 0.1, 0.08, 0.1, 0.1, 0.29)])]
    erstellt = f"Erstellt {datetime.now():%d.%m.%Y %H:%M}"

    def footer(canv, doc):
        canv.saveState()
        canv.setFont(_FONT, 6.5)
        canv.drawCentredString(A4[0] / 2, 8 * mm, f"{erstellt} · Seite {doc.page}")
        canv.restoreState()

    SimpleDocTemplate(str(pdf), pagesize=A4, leftMargin=12 * mm, rightMargin=12 * mm, topMargin=14 * mm,
                      bottomMargin=14 * mm, title=titel).build(story, onFirstPage=footer, onLaterPages=footer)
