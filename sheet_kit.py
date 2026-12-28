"""Small layout helper on top of XlsxWriter: one look for every sheet."""
import json, os
from pathlib import Path
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell, xl_cell_to_rowcol

NAVY, TEAL, LIGHT, AMBER, TEXT = "#12263A", "#0F9D8A", "#F4F7F9", "#D9822B", "#1E2A35"
GREY, LINE, INPUT = "#5B6875", "#D9E1E7", "#1F4FBF"
LABEL = "Sample project - fictional data"


class Kit:
    def __init__(self, path, title):
        self.wb = xlsxwriter.Workbook(str(path), {"default_date_format": "yyyy-mm-dd"})
        self.wb.set_properties({"title": title, "author": "Mahmudul Alam", "comments": LABEL})
        self.wb.set_calc_mode("auto")
        self._f = {}
        # Optional: calculated results, so previews that cannot calculate still show numbers.
        c = os.environ.get("SHEET_CACHE")
        self.cache = json.loads(Path(c).read_text(encoding="utf8")) if c and Path(c).exists() else {}

    def fmt(self, **k):
        base = {"font_name": "Calibri", "font_size": 11, "font_color": TEXT, "valign": "vcenter"}
        base.update(k); key = json.dumps(base, sort_keys=True)
        if key not in self._f: self._f[key] = self.wb.add_format(base)
        return self._f[key]

    def sheet(self, name, widths=None, tab=None, zoom=100):
        ws = self.wb.add_worksheet(name); ws.hide_gridlines(2); ws.set_zoom(zoom)
        ws.set_default_row(18)
        for i, w in enumerate(widths or []): ws.set_column(i, i, w, self.fmt())
        if tab: ws.set_tab_color(tab)
        ws.set_landscape(); ws.set_paper(9); ws.set_margins(0.3, 0.3, 0.3, 0.3); ws.fit_to_pages(1, 0)
        return ws

    def f(self, ws, cell, formula, fmt=None):
        r, c = xl_cell_to_rowcol(cell) if isinstance(cell, str) else cell
        v = self.cache.get(ws.name, {}).get(xl_rowcol_to_cell(r, c), 0)
        ws.write_formula(r, c, formula, fmt or self.fmt(), v)

    def merged(self, ws, r1, c1, r2, c2, content, fmt):
        ws.merge_range(r1, c1, r2, c2, "", fmt)
        if isinstance(content, str) and content.startswith("="): self.f(ws, (r1, c1), content, fmt)
        else: ws.write(r1, c1, content, fmt)

    def title(self, ws, text, sub, last):
        """Navy band in rows 1-2, always with the sample label."""
        ws.set_row(0, 30); ws.set_row(1, 20)
        self.merged(ws, 0, 0, 0, last, "  " + text, self.fmt(bg_color=NAVY, font_color="white", bold=True, font_size=18))
        self.merged(ws, 1, 0, 1, last, "   " + sub + "   |   " + LABEL, self.fmt(bg_color=NAVY, font_color="#BFE5DF", font_size=10))

    def header(self, ws, r, c, names, **k):
        for i, n in enumerate(names):
            ws.write(r, c + i, n, self.fmt(bold=True, font_color="white", bg_color=k.get("bg", TEAL), text_wrap=True,
                                           align="left" if i == 0 else k.get("align", "center"), border=1, border_color=LINE))

    def cell(self, num=None, **k):
        d = dict(border=1, border_color=LINE)
        if num: d["num_format"] = num
        d.update(k); return self.fmt(**d)

    def card(self, ws, r, c, span, label, formula, num, sub=None, subnum=None):
        """KPI card over 3 rows."""
        ws.set_row(r, 18); ws.set_row(r + 1, 32); ws.set_row(r + 2, 18)
        e = c + span - 1
        self.merged(ws, r, c, r, e, " " + label, self.fmt(bg_color=LIGHT, font_color=GREY, font_size=10, top=5, top_color=TEAL))
        self.merged(ws, r + 1, c, r + 1, e, formula, self.fmt(bg_color=LIGHT, font_color=NAVY, bold=True, font_size=22, num_format=num, align="left", indent=1))
        self.merged(ws, r + 2, c, r + 2, e, sub or "", self.fmt(bg_color=LIGHT, font_color=GREY, font_size=10, num_format=subnum or "General", align="left", indent=1))

    def section(self, ws, r, c1, c2, text):
        self.merged(ws, r, c1, r, c2, text, self.fmt(bold=True, font_size=12, font_color=NAVY, bottom=2, bottom_color=TEAL))

    def chart(self, kind, title, series, w, h, num="#,##0", labels=False, overlay=None, legend=False, gap=60, vmin=None, vmax=None):
        """series: (name, categories, values, colour)."""
        ft = {"name": "Calibri", "size": 9, "color": GREY}
        def add(ch, k, s):
            n, cat, val, col = s
            o = {"name": n, "categories": cat, "values": val}
            if k == "line": o.update(line={"color": col, "width": 2.25}, marker={"type": "circle", "size": 6, "fill": {"color": col}, "border": {"color": "white"}})
            else: o.update(fill={"color": col}, border={"none": True}, gap=gap)
            if labels and k != "line": o["data_labels"] = {"value": True, "num_format": num, "font": dict(ft, color=TEXT)}
            ch.add_series(o)
        ch = self.wb.add_chart({"type": kind})
        for s in series: add(ch, kind, s)
        if overlay:
            l = self.wb.add_chart({"type": "line"}); add(l, "line", overlay); ch.combine(l)
        ch.set_title({"name": title, "name_font": {"name": "Calibri", "size": 12, "bold": True, "color": NAVY}, "overlay": False, "layout": {"x": 0.02, "y": 0.03}})
        val = {"num_font": ft, "num_format": num, "line": {"none": True}, "major_gridlines": {"visible": not labels, "line": {"color": "#E6ECF0", "width": 0.75}}, "visible": not labels}
        if vmin is not None: val["min"] = vmin
        if vmax is not None: val["max"] = vmax
        cat = {"num_font": ft, "line": {"color": LINE}, "major_tick_mark": "none"}
        if kind == "bar": cat["reverse"] = True; ch.set_x_axis(val); ch.set_y_axis(cat)
        else: cat["text_axis"] = True; ch.set_x_axis(cat); ch.set_y_axis(val)
        ch.set_legend({"position": "bottom", "font": ft} if legend else {"none": True})
        ch.set_chartarea({"border": {"color": LINE}, "fill": {"color": "white"}}); ch.set_size({"width": w, "height": h})
        return ch

    def guide(self, lines):
        ws = self.sheet("Guide", [3, 28, 95], tab=GREY); self.title(ws, "How to use this file", "Short guide", 2)
        r = 3
        for a, b in lines:
            ws.write(r, 1, a, self.fmt(bold=True, valign="top", font_color=NAVY)); ws.write(r, 2, b, self.fmt(text_wrap=True, valign="top"))
            ws.set_row(r, 18 * (1 + len(b) // 100) + 4); r += 1

    def close(self): self.wb.close()
