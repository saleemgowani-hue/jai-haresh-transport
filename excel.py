"""Excel ફાઈલો: રજીસ્ટર, રિપોર્ટ, ટ્રક રિપોર્ટ."""
import io, textwrap
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter as L

F = lambda **k: Font(name="Nirmala UI", **k)
_t = Side(style="thin", color="9E9E9E"); BOX = Border(left=_t, right=_t, top=_t, bottom=_t)
PINK, NAVY = "9E175C", "2B3878"


def book(cfg, sheets):
    """sheets: [(નામ, શીર્ષક, [(heading, પહોળાઈ, પ્રકાર)], rows, કુલ?)]. પ્રકાર: c=વચ્ચે, l=ડાબે, m=રકમ, n=સંખ્યા, d=તારીખ"""
    wb = Workbook(); wb.remove(wb.active)
    for name, title, cols, rows, total in sheets:
        ws = wb.create_sheet(name[:31]); n = len(cols); lc = L(n)
        for i, (_, w, _k) in enumerate(cols, 1):
            ws.column_dimensions[L(i)].width = w

        def band(r, text, size, color, fill=None, h=18, bold=True):
            ws.merge_cells(f"A{r}:{lc}{r}"); c = ws.cell(r, 1, text)
            c.font = F(size=size, bold=bold, color=color); c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if fill:
                for i in range(1, n + 1):
                    ws.cell(r, i).fill = PatternFill("solid", fgColor=fill)
            ws.row_dimensions[r].height = h
        band(1, cfg("COMPANY_NAME"), 18, PINK, h=32)
        band(2, "H.O. " + cfg("LR_ADDRESS") + "  " + cfg("LR_PHONE") + (f"   GSTIN: {cfg('GSTIN')}" if cfg("GSTIN") else ""), 10, "333333", bold=False)
        band(3, title, 12.5, "FFFFFF", NAVY, 24)
        for i, (h, _, _k) in enumerate(cols, 1):
            c = ws.cell(4, i, h); c.font = F(size=10.5, bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=PINK)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); c.border = BOX
        ws.row_dimensions[4].height = 30
        allr = list(rows)
        if total and rows:
            allr.append(["કુલ"] + [sum((r[i] or 0) for r in rows if isinstance(r[i], (int, float))) if cols[i][2] in "mn" else "" for i in range(1, n)])
        for k, row in enumerate(allr):
            r = 5 + k; tot = total and rows and k == len(allr) - 1; lines = 1
            for i, v in enumerate(row, 1):
                kind = cols[i - 1][2]
                c = ws.cell(r, i); c.value = v if v != "" else None
                if isinstance(v, str) and v[:1] in "=+-@" and v:      # લખાણ formula ન બની જાય
                    c.data_type = "s"
                c.border = BOX; c.font = F(size=10, bold=bool(tot))
                c.alignment = Alignment(horizontal={"c": "center", "d": "center", "l": "left"}.get(kind, "right"), vertical="center", wrap_text=True)
                c.number_format = {"m": "#,##0.00", "n": "#,##0.##", "d": "dd-mm-yyyy"}.get(kind, "@")
                if kind == "n" and isinstance(v, (int, float)) and float(v).is_integer():
                    c.number_format = "#,##0"
                if tot or k % 2:
                    c.fill = PatternFill("solid", fgColor="F3DCE8" if tot else "F8F9FC")
                if isinstance(v, str) and v:
                    lines = max(lines, len(textwrap.wrap(v, max(4, int(cols[i - 1][1] * 1.05)))))
            ws.row_dimensions[r].height = 6 + 15 * lines
        ws.freeze_panes = "A5"; ws.auto_filter.ref = f"A4:{lc}{4 + max(len(rows), 1)}"; ws.print_title_rows = "4:4"
        ws.page_setup.orientation = "landscape" if n > 7 else "portrait"; ws.page_setup.paperSize = 9
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_margins.left = ws.page_margins.right = 0.4; ws.sheet_view.showGridLines = False
        ws.oddFooter.center.text = "Page &P of &N"
    b = io.BytesIO(); wb.save(b)
    return b.getvalue()
