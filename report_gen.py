#!/usr/bin/env python3
"""
Excel/CSV report generator / Генератор отчётов.

Merges tables -> removes duplicates -> computes metrics -> charts -> Excel + PDF.

  python report_gen.py data/
  python report_gen.py jan.xlsx feb.xlsx mar.csv -o Report
  python report_gen.py data/ --group Region --value Amount --date Date
  python report_gen.py data/ --dedup-by "Order ID" --title "Q1 sales"
"""
import argparse
import sys
from datetime import datetime
from pathlib import Path

import i18n
from i18n import _

# thousands separator, decimal separator for each interface language
NUM_STYLE = {"en": (",", "."), "ru": ("\u00a0", ","), "uk": ("\u00a0", ","), "fr": ("\u00a0", ","),
             "de": (".", ","), "es": (".", ",")}


def num(v, decimals=2) -> str:
    """12345.6 -> '12 345,6' (ru), '12,345.6' (en), '12.345,6' (de). Trailing zeros are dropped."""
    if v is None or v != v:
        return "—"
    th, dec = NUM_STYLE.get(i18n.get_lang(), NUM_STYLE["en"])
    text = f"{v:,.{decimals}f}"
    if decimals:
        text = text.rstrip("0").rstrip(".")
    return text.replace(",", "\x00").replace(".", dec).replace("\x00", th)


COLORS = ["#2E5EAA", "#E07A2E", "#3A9B6B", "#C2453B", "#7B5EA7", "#8C6D4F", "#D4699E", "#6F7378"]


# ---------- 1. Load & merge ----------
def read_csv_smart(f):
    import pandas as pd
    for enc in ("utf-8-sig", "cp1251", "latin-1"):
        try:
            return pd.read_csv(f, sep=None, engine="python", encoding=enc)
        except UnicodeDecodeError:
            continue


def load_all(inputs, src_col):
    import pandas as pd
    files = []
    for i in inputs:
        p = Path(i).expanduser()
        if p.is_dir():
            files += sorted(f for f in p.iterdir()
                            if f.suffix.lower() in {".xlsx", ".xls", ".csv"} and not f.name.startswith(("~$", ".")))
        elif p.exists():
            files.append(p)
        else:
            print(_("rep.not_found", path=p))
    if not files:
        sys.exit(_("rep.no_files"))
    frames = []
    for f in files:
        try:
            if f.suffix.lower() == ".csv":
                sheets = {"": read_csv_smart(f)}
            else:
                sheets = pd.read_excel(f, sheet_name=None)
            for sheet, df in sheets.items():
                if df is None or df.dropna(how="all").empty:
                    continue
                df[src_col] = f"{f.name} / {sheet}" if len(sheets) > 1 else f.name
                frames.append(df)
            print(f"  + {f.name}")
        except Exception as e:
            print(_("rep.read_fail", name=f.name, err=e))
    if not frames:
        sys.exit(_("rep.no_files"))
    df = pd.concat(frames, ignore_index=True, sort=False)
    df.columns = [str(c).strip() for c in df.columns]
    return df.dropna(how="all"), [f.name for f in files]


# ---------- 2. Types & columns ----------
def is_text(series):
    """Works with pandas 1.x/2.x (object) and 3.x (str dtype)."""
    import pandas as pd
    return pd.api.types.is_object_dtype(series) or pd.api.types.is_string_dtype(series)


ID_HINTS = ("id", "№", "#", "no", "nr", "номер", "код", "code", "артикул", "sku", "number", "num", "номер", "zip", "индекс", "phone", "телефон")
VALUE_HINTS = ("сумм", "amount", "total", "выручк", "revenue", "sales", "продаж", "price", "цен", "стоим", "cost", "betrag",
               "umsatz", "preis", "importe", "precio", "ventas", "montant", "prix", "сум", "вартіст", "qty", "кол")


def looks_like_id(df, c):
    name = str(c).lower()
    if any(h == name or name.startswith(h + " ") or name.endswith(" " + h) or h in name.split() for h in ID_HINTS):
        return True
    s = df[c].dropna()
    return len(s) > 5 and s.is_unique and (s == s.round()).all() and (s.is_monotonic_increasing or s.is_monotonic_decreasing)


def coerce_types(df, src_col):
    import pandas as pd
    for c in df.columns:
        if c == src_col or not is_text(df[c]) or not df[c].notna().any():
            continue
        filled = df[c].notna().sum()
        s = (df[c].astype(str).str.replace("\u00a0", "", regex=False).str.replace(" ", "", regex=False)
             .str.replace(",", ".", regex=False))
        num = pd.to_numeric(s, errors="coerce")
        if num.notna().sum() >= 0.8 * filled:
            df[c] = num
            continue
        dt = pd.to_datetime(df[c], errors="coerce", dayfirst=True, format="mixed")
        if dt.notna().sum() >= 0.8 * filled:
            df[c] = dt
    return df


def detect_columns(df, a, src_col):
    num = [c for c in df.select_dtypes("number").columns if not looks_like_id(df, c)]
    dates = list(df.select_dtypes("datetime").columns)
    cats = [c for c in df.columns if is_text(df[c]) and c != src_col
            and 1 < df[c].nunique() <= max(30, len(df) // 5)]
    hinted = [c for c in num if any(h in str(c).lower() for h in VALUE_HINTS)]
    value = a.value or (hinted[0] if hinted else (max(num, key=lambda c: df[c].abs().sum()) if num else None))
    date = a.date or (dates[0] if dates else None)
    group = a.group or (min(cats, key=lambda c: abs(df[c].nunique() - 8)) if cats else None)
    for col in (value, date, group):
        if col and col not in df.columns:
            sys.exit(_("rep.no_column", col=col, cols=", ".join(df.columns)))
    return num, value, date, group


# ---------- 3. Metrics ----------
def compute(df, num, value, date, group):
    res = {}
    if num:
        st = df[num].agg(["sum", "mean", "min", "max", "count"]).T
        st.columns = [_("rep.sum"), _("rep.mean"), _("rep.min"), _("rep.max"), _("rep.count")]
        st.index.name = _("rep.indicator")
        res[_("rep.t_overall")] = st.round(2)
    if group and value:
        g = df.groupby(group)[value].agg(["sum", "mean", "count"]).sort_values("sum", ascending=False)
        g.columns = [_("rep.sum"), _("rep.mean"), _("rep.count")]
        g[_("rep.share")] = (g[_("rep.sum")] / g[_("rep.sum")].sum() * 100).round(1)
        res[_("rep.t_by", col=group)] = g.round(2)
    if date and value:
        d = df.dropna(subset=[date])
        m = d.groupby(d[date].dt.to_period("M"))[value].agg(["sum", "count"])
        m.index = m.index.astype(str)
        m.index.name = _("rep.month")
        m.columns = [_("rep.sum"), _("rep.count")]
        m[_("rep.change")] = (m[_("rep.sum")].pct_change() * 100).round(1)
        res[_("rep.t_monthly")] = m.round(2)
    return res


# ---------- 4. Charts ----------
def charts(df, value, date, group, outdir):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 10,
                         "axes.spines.top": False, "axes.spines.right": False})

    def save(fig, name):
        p = outdir / name
        fig.tight_layout(); fig.savefig(p, dpi=150); plt.close(fig)
        return p

    out = []
    if group and value:
        g = df.groupby(group)[value].sum().sort_values().iloc[-15:]
        fig, ax = plt.subplots(figsize=(8, max(3, 0.4 * len(g) + 1)))
        ax.barh(g.index.astype(str), g.values, color=COLORS[0])
        for i, v in enumerate(g.values):
            ax.text(v, i, " " + num(v, 0), va="center", fontsize=9)
        ax.set_title(_("rep.c_by", val=value, col=group), loc="left", fontweight="bold")
        ax.xaxis.set_visible(False); ax.spines["bottom"].set_visible(False)
        out.append(save(fig, "chart_groups.png"))
        share = df.groupby(group)[value].sum().sort_values(ascending=False)
        if 2 <= len(share) <= 8 and (share > 0).all():
            fig, ax = plt.subplots(figsize=(6, 4.5))
            ax.pie(share.values, labels=share.index.astype(str), autopct="%1.0f%%", startangle=90,
                   colors=COLORS[:len(share)], wedgeprops={"width": 0.45, "edgecolor": "white"})
            ax.set_title(_("rep.c_share", col=group), loc="left", fontweight="bold")
            out.append(save(fig, "chart_share.png"))
    if date and value:
        m = df.dropna(subset=[date]).set_index(date)[value].resample("MS").sum()
        if len(m) >= 2:
            fig, ax = plt.subplots(figsize=(8, 3.8))
            ax.plot(m.index, m.values, marker="o", color=COLORS[0], linewidth=2)
            ax.fill_between(m.index, m.values, alpha=0.1, color=COLORS[0])
            ax.set_title(_("rep.c_monthly", val=value), loc="left", fontweight="bold")
            ax.grid(axis="y", alpha=0.3)
            from matplotlib.ticker import FuncFormatter
            step = max(1, len(m) // 12)
            ax.set_xticks(m.index[::step])
            ax.set_xticklabels([d.strftime("%Y-%m") for d in m.index[::step]])
            ax.yaxis.set_major_formatter(FuncFormatter(lambda v, p: num(v, 0)))
            ax.set_ylim(bottom=0)
            fig.autofmt_xdate()
            out.append(save(fig, "chart_trend.png"))
    return out


# ---------- 5. Excel ----------
def write_excel(df, stats, imgs, path):
    import pandas as pd
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Font, PatternFill
    s_data, s_stats, s_charts = _("rep.s_data")[:31], _("rep.s_stats")[:31], _("rep.s_charts")[:31]
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, sheet_name=s_data, index=False)
        row = 0
        for name, t in stats.items():
            pd.DataFrame([[name]]).to_excel(w, sheet_name=s_stats, startrow=row, index=False, header=False)
            t.to_excel(w, sheet_name=s_stats, startrow=row + 1)
            row += len(t) + 4
        wb = w.book
        for ws in wb.worksheets:
            for col in ws.columns:
                width = max((len(str(c.value)) for c in col if c.value is not None), default=8)
                ws.column_dimensions[col[0].column_letter].width = min(45, width + 2)
        ws = wb[s_data]
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="2E5EAA")
        # dates without "00:00:00", in the local style of the interface language
        date_fmt = {"en": "yyyy-mm-dd", "fr": "dd/mm/yyyy", "es": "dd/mm/yyyy"}.get(i18n.get_lang(), "dd.mm.yyyy")
        for idx, col in enumerate(df.columns, 1):
            if pd.api.types.is_datetime64_any_dtype(df[col]):
                has_time = (df[col].dropna().dt.normalize() != df[col].dropna()).any()
                letter = ws.cell(row=1, column=idx).column_letter
                for cell in ws[letter][1:]:
                    cell.number_format = date_fmt + (" hh:mm" if has_time else "")
                ws.column_dimensions[letter].width = 17 if has_time else 12
        for idx, col in enumerate(df.columns, 1):  # 20500 -> 20 500 (Excel uses the regional separators)
            if pd.api.types.is_numeric_dtype(df[col]) and not pd.api.types.is_bool_dtype(df[col]) \
                    and not looks_like_id(df, col):
                whole = (df[col].dropna() == df[col].dropna().round()).all()
                letter = ws.cell(row=1, column=idx).column_letter
                for cell in ws[letter][1:]:
                    cell.number_format = "#,##0" if whole else "#,##0.00"
        if s_stats in wb.sheetnames:
            for row in wb[s_stats].iter_rows():
                for cell in row:
                    if isinstance(cell.value, float):
                        cell.number_format = "#,##0" if cell.value == int(cell.value) else "#,##0.00"
                    elif isinstance(cell.value, int) and not isinstance(cell.value, bool):
                        cell.number_format = "#,##0"
        for c in ws[1]:  # room for the filter arrow next to the header text
            letter = c.column_letter
            ws.column_dimensions[letter].width = max(ws.column_dimensions[letter].width or 8, len(str(c.value)) + 5)
        ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
        if s_stats in wb.sheetnames:
            for r in wb[s_stats].iter_rows():
                if r[0].value in stats:
                    r[0].font = Font(bold=True, size=12)
        if imgs:
            cs = wb.create_sheet(s_charts)
            y = 1
            for p in imgs:
                im = XLImage(str(p)); im.width, im.height = im.width * 0.6, im.height * 0.6
                cs.add_image(im, f"A{y}")
                y += int(im.height / 20) + 2
    print(_("rep.saved", kind="Excel", path=path))


# ---------- 6. PDF ----------
def write_pdf(df, stats, imgs, path, title, sources, removed):
    import matplotlib
    from PIL import Image as PI
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import Image, KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    from xml.sax.saxutils import escape

    fdir = Path(matplotlib.get_data_path()) / "fonts" / "ttf"  # Unicode font bundled with matplotlib
    pdfmetrics.registerFont(TTFont("DV", str(fdir / "DejaVuSans.ttf")))
    pdfmetrics.registerFont(TTFont("DVB", str(fdir / "DejaVuSans-Bold.ttf")))
    H1 = ParagraphStyle("h1", fontName="DVB", fontSize=18, leading=22, spaceAfter=6, textColor=colors.HexColor("#1F2A44"))
    H2 = ParagraphStyle("h2", fontName="DVB", fontSize=12.5, spaceBefore=12, spaceAfter=6, textColor=colors.HexColor("#2E5EAA"))
    P = ParagraphStyle("p", fontName="DV", fontSize=10, leading=14)
    S = ParagraphStyle("s", fontName="DV", fontSize=8.5, textColor=colors.grey)

    def fmt(v):
        if isinstance(v, float):
            return num(v, 2)
        if isinstance(v, int):
            return num(v, 0)
        return str(v)

    def table(t):
        data = [[t.index.name or ""] + list(map(str, t.columns))] + \
               [[str(i)] + [fmt(v) for v in r] for i, r in zip(t.index, t.values.tolist())]
        tb = Table(data, repeatRows=1, hAlign="LEFT")
        tb.setStyle(TableStyle([
            ("FONT", (0, 0), (-1, -1), "DV", 8.5), ("FONT", (0, 0), (-1, 0), "DVB", 8.5),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2E5EAA")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F1F4F9")]),
            ("ALIGN", (1, 0), (-1, -1), "RIGHT"), ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D0D6E0")),
            ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
        return tb

    story = [Paragraph(escape(title), H1),
             Paragraph(escape(_("rep.generated", t=f"{datetime.now():%Y-%m-%d %H:%M}")), S), Spacer(1, 8),
             Paragraph(escape(_("rep.sources", files=", ".join(sources))), P),
             Paragraph(escape(_("rep.rows", total=len(df) + removed, dup=removed, left=len(df))), P)]
    for name, t in stats.items():
        story += [Paragraph(escape(name), H2), table(t.head(40))]
    if imgs:
        story.append(Paragraph(escape(_("rep.s_charts")), H2))
        for p in imgs:
            w, h = PI.open(p).size
            width = 16 * cm
            story.append(KeepTogether([Image(str(p), width=width, height=width * h / w), Spacer(1, 10)]))

    def footer(c, d):
        c.setFont("DV", 8); c.setFillColor(colors.grey)
        c.drawRightString(A4[0] - 2 * cm, 1.2 * cm, _("rep.page", n=d.page))

    SimpleDocTemplate(str(path), pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm, topMargin=1.8 * cm,
                      bottomMargin=1.8 * cm, title=title).build(story, onFirstPage=footer, onLaterPages=footer)
    print(_("rep.saved", kind="PDF", path=path))


def main():
    ap = argparse.ArgumentParser(description=_("rep.desc"))
    ap.add_argument("inputs", nargs="+", help=_("rep.h_inputs"))
    ap.add_argument("-o", "--output", help=_("rep.h_output"))
    ap.add_argument("--title", help=_("rep.h_title"))
    ap.add_argument("--group", help=_("rep.h_group"))
    ap.add_argument("--value", help=_("rep.h_value"))
    ap.add_argument("--date", help=_("rep.h_date"))
    ap.add_argument("--dedup-by", nargs="*", help=_("rep.h_dedup"))
    i18n.add_lang_arg(ap)
    run(ap.parse_args())


def run(a):
    """a: inputs, output, title, group, value, date, dedup_by. Returns (xlsx, pdf) paths."""
    src_col = _("rep.source_col")
    print(_("rep.loading"))
    df, sources = load_all(a.inputs, src_col)
    df = coerce_types(df, src_col)
    before = len(df)
    subset = a.dedup_by or [c for c in df.columns if c != src_col]
    missing = [c for c in subset if c not in df.columns]
    if missing:
        sys.exit(_("rep.no_column", col=missing[0], cols=", ".join(df.columns)))
    df = df.drop_duplicates(subset=subset).reset_index(drop=True)
    removed = before - len(df)
    num, value, date, group = detect_columns(df, a, src_col)
    print(_("rep.summary", total=before, dup=removed))
    print(_("rep.cols", val=value or "—", grp=group or "—", date=date or "—"))

    out = Path(a.output or _("rep.default_name")).expanduser()
    out.parent.mkdir(parents=True, exist_ok=True)
    imgdir = out.parent / f"{out.name}_charts"
    imgdir.mkdir(exist_ok=True)
    stats = compute(df, num, value, date, group)
    imgs = charts(df, value, date, group, imgdir)
    write_excel(df, stats, imgs, out.with_suffix(".xlsx"))
    write_pdf(df, stats, imgs, out.with_suffix(".pdf"), a.title or _("rep.default_title"), sources, removed)
    return out.with_suffix(".xlsx"), out.with_suffix(".pdf")


if __name__ == "__main__":
    i18n.setup()
    main()
