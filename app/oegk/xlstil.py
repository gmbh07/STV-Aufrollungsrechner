"""Excel-Ausgabe im Stil der PDF-Berichte (Kostenstellenlisten).

Kleine Hilfsklasse: schreibt Zellen mit Schrift/Füllung/Rahmen wie im PDF und merkt sich bei Formeln den
berechneten Wert (cache), damit er später als <v> in die Datei eingesetzt werden kann.
"""
from __future__ import annotations

from datetime import datetime

from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

FONT = "Calibri"
NUM = "#,##0.00"
NUM0 = '#,##0.00;-#,##0.00;""'          # Null wird nicht angezeigt (wie leere Zelle im PDF)
DUNKEL, WEISS, GRAU_F, LINIE = "1C3550", "FFFFFF", "F3F3F3", "CCCCCC"
GELB, BLAU, ROT, GRUEN, ORANGE, GRAU_T, UNTERT = "FFF6D6", "E3F0FB", "B3261E", "1E7B34", "A15C00", "808080", "555555"
_duenn = Side(style="thin", color=LINIE)


class XL:
    def __init__(self, ws, formeln: bool, breiten):
        self.ws, self.formeln, self.n = ws, formeln, len(breiten)
        self.cache: dict = {}
        self.r = 1
        for i, b in enumerate(breiten, 1):
            ws.column_dimensions[L(i)].width = b
        ws.sheet_view.showGridLines = False

    # ------------------------------------------------------------------ Zellen
    def c(self, r, c, v=None, f=None, fmt=None, b=False, color=None, fill=None, h=None, sz=9, i=False,
          strike=False, wrap=False, comment=None):
        z = self.ws.cell(r, c)
        if f is not None and self.formeln:
            z.value = "=" + f
            self.cache[z.coordinate] = v
        else:
            z.value = v
        z.font = Font(name=FONT, sz=sz, b=b, i=i, color=color, strike=strike)
        if fmt:
            z.number_format = fmt
        if fill:
            z.fill = PatternFill("solid", fgColor=fill)
        if h is None:
            h = "right" if fmt else "left"
        z.alignment = Alignment(horizontal=h, vertical="center", wrap_text=wrap)
        if comment:
            z.comment = Comment(comment, "STV")
        return z

    def fuellen(self, r, fill, c1=1, c2=None):
        for c in range(c1, (c2 or self.n) + 1):
            self.ws.cell(r, c).fill = PatternFill("solid", fgColor=fill)

    def unten(self, r, side=_duenn, c1=1, c2=None):
        for c in range(c1, (c2 or self.n) + 1):
            z = self.ws.cell(r, c)
            z.border = Border(top=z.border.top, bottom=side)

    def oben(self, r, side, c1=1, c2=None):
        for c in range(c1, (c2 or self.n) + 1):
            z = self.ws.cell(r, c)
            z.border = Border(top=side, bottom=z.border.bottom)

    def verbinden(self, r, c1, c2):
        if c2 > c1:
            self.ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)

    # ------------------------------------------------------------------ Bausteine
    def titel(self, text, untertitel=""):
        self.c(self.r, 1, text, b=True, sz=14)
        self.ws.row_dimensions[self.r].height = 22
        self.r += 1
        if untertitel:
            self.c(self.r, 1, untertitel, sz=8.5, color=UNTERT, wrap=True)
            self.verbinden(self.r, 1, self.n)
            self.ws.row_dimensions[self.r].height = 26
            self.r += 1
        self.r += 1

    def abschnitt(self, text):
        self.c(self.r, 1, text, b=True, sz=10)
        self.ws.row_dimensions[self.r].height = 17
        self.r += 1

    def kopf(self, titel, rechts_ab=3):
        for c, t in enumerate(titel, 1):
            self.c(self.r, c, t, b=True, color=WEISS, fill=DUNKEL, h="right" if c >= rechts_ab else "left")
        self.r += 1
        return self.r - 1

    def text(self, t, color=None, b=False, i=False, sz=8.5, hoehe=None):
        self.c(self.r, 1, t, color=color, b=b, i=i, sz=sz, wrap=True)
        self.verbinden(self.r, 1, self.n)
        if hoehe:
            self.ws.row_dimensions[self.r].height = hoehe
        self.r += 1

    def druck(self, titel: str):
        ws = self.ws
        ws.page_setup.orientation = "portrait"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_margins.left = ws.page_margins.right = 0.47
        ws.page_margins.top, ws.page_margins.bottom = 0.47, 0.6
        ws.oddFooter.center.text = f"Erstellt {datetime.now():%d.%m.%Y %H:%M} · Seite &P von &N"
        ws.oddFooter.center.size = 7
        ws.print_options.horizontalCentered = True
        ws.title = ws.title  # unverändert


def status_zeilen(x: XL, zeilen, c_soll=3):
    """Kontrollzeilen: Text (A:B, umbrechend), Sollwert, Status OK/Differenz (Formel) in den restlichen Spalten.
    zeilen: [(text, soll, ist, formel_soll, spalte_ist_gesamt, r_gesamt)]"""
    for text, soll, ist, f_soll, col_ist, r_g in zeilen:
        r = x.r
        ok = abs(soll - ist) < 0.005
        x.c(r, 1, text, sz=8, wrap=True)
        x.verbinden(r, 1, c_soll - 1)
        x.c(r, c_soll, soll, f=f_soll, fmt=NUM, sz=8.5)
        x.c(r, c_soll + 1, "OK" if ok else "Differenz",
            f=f'IF(ROUND({col_ist}{r_g}-{L(c_soll)}{r},2)=0,"OK","Differenz")',
            b=True, color=GRUEN if ok else ROT, h="left", sz=8.5)
        x.ws.cell(r, c_soll + 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        x.verbinden(r, c_soll + 1, x.n)
        x.ws.row_dimensions[r].height = 24 if len(text) > 55 else 15
        x.r += 1
