"""Build brief.pptx from the tables in output/. Run fwd_extract.py, ojk_extract.py and analysis.py first."""
import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt

ORANGE, LIGHT_ORANGE, GREEN, YELLOW = "E87722", "F3BB90", "183028", "FED141"
GREY, MID, LINE, WHITE = "8B8E8F", "C6C8C9", "DBDDDE", "FFFFFF"
FONT = "Arial"
rgb = RGBColor.from_string

# data
F = pd.read_csv("output/fwd_summary.csv", index_col=0)
I = pd.read_csv("output/industry_summary.csv", index_col=0)
M = pd.read_csv("output/market.csv", index_col=0)
B = pd.read_csv("output/profit_bridge.csv", index_col=0).rp_bn
A = pd.read_csv("data/aaji_industry.csv")
AU = pd.read_csv("output/fwd_audit_changes.csv", index_col=0)
ITEMS = pd.read_csv("output/fwd_monthly_items.csv")
MS = pd.read_csv("output/fwd_monthly_series.csv")
RR = pd.read_csv("output/redemption_reserve.csv", index_col=0).redemption_to_reserve
FX = pd.read_csv("output/facts.csv", index_col=0).value
ULP = pd.read_csv("output/unit_link_parts.csv", index_col=0).rp_bn
from fwd_extract import CHECKS, ITEMS as EXTRACT_ITEMS  # noqa: E402  (for the data checks slide)


def identity_gap(g):
    v = g.set_index("item").value
    return max(abs(v[t] - (sum(v[k] for k in p) - sum(v[k] for k in m))) for _, t, p, m in CHECKS)


MAX_GAP = max(identity_gap(g) for _, g in ITEMS.groupby(["source", "year"]))

f = lambda k, p: float(F.at[k, p])
ind = lambda k, p: float(I.at[k, p])
aaji = lambda p, m: A[(A.period == p) & (A.metric == m)].iloc[0]
item = lambda k, y, m, st: ITEMS[(ITEMS.item == k) & (ITEMS.year == y) & (ITEMS.month == m) & (ITEMS.status == st)].value.iloc[0] / 1e3
mser = lambda col, y: MS[(MS.year == y) & (MS.month <= 11)].set_index("month")[col] / 1e3

P23, P24, P25, N25, N26 = "2023", "2024", "2025", "Jan-Nov 2025", "Jan-Nov 2026"
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov"]
prem25, prem26 = mser("premium_month", 2025), mser("premium_month", 2026)
acq26 = mser("total_acquisition_month", 2026)
g26 = f("premium_bn", N26) / f("premium_bn", N25) - 1
g_early = prem26.loc[1:8].sum() / prem25.loc[1:8].sum() - 1
g_late = prem26.loc[9:11].sum() / prem25.loc[9:11].sum() - 1
cost = lambda p: f("acquisition_pct", p) + f("opex_pct", p)
ind_cost = ind("acquisition_pct", "Jan-Oct 2026") + ind("opex_pct", "Jan-Oct 2026")





# helpers
def text(slide, x, y, w, h, paras, size=14, color=GREEN, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, bullets=False, space=8, name=None):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        shape.name = name
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, p in enumerate(paras if isinstance(paras, list) else [paras]):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        if i:
            para.space_before = Pt(space)
        if bullets:
            pPr = para._p.get_or_add_pPr()
            pPr.set("marL", "228600")
            pPr.set("indent", "-228600")
            pPr.append(parse_xml('<a:buClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:srgbClr val="%s"/></a:buClr>' % ORANGE))
            pPr.append(parse_xml('<a:buChar xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" char="&#8226;"/>'))
        runs = p if isinstance(p, tuple) else ((p, {}),)
        for t, o in runs:
            r = para.add_run()
            r.text = t
            r.font.name = FONT
            r.font.size = Pt(o.get("size", size))
            r.font.bold = o.get("bold", bold)
            r.font.color.rgb = rgb(o.get("color", color))
    return shape


def rect(slide, x, y, w, h, fill, name=None):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(fill)
    s.line.fill.background()
    st = s._element.find(qn("p:style"))
    if st is not None:
        s._element.remove(st)
    if name:
        s.name = name
    return s


def slide_with_title(title, note=None):
    note = note or SRC_FWD
    s = prs.slides.add_slide(BLANK)
    n = len(prs.slides)
    text(s, 0.6, 0.45, 12.1, 1.0, title, size=24, bold=True, anchor=MSO_ANCHOR.TOP, name="Title")
    text(s, 0.6, 6.95, 11.0, 0.4, note, size=9, color=GREY, name="Source")
    text(s, 12.23, 6.95, 0.5, 0.3, str(n), size=9, color=GREY, align=PP_ALIGN.RIGHT, name="Page")
    return s


def chart_label(slide, x, y, label, w=8.2):
    text(slide, x, y, w, 0.3, label, size=12, color=GREY, bold=True)


def comment(slide, paras, x=9.15, y=1.75, w=3.6, size=13):
    text(slide, x, y, w, 0.3, L("Comment", "Catatan"), size=12, color=GREY, bold=True)
    text(slide, x, y + 0.45, w, 4.6, paras, size=size, bullets=True, space=12)


def add_chart(slide, kind, cats, series, x, y, w, h, name):
    cd = CategoryChartData()
    cd.categories = cats
    for nm, vals in series:
        cd.add_series(nm, vals)
    gf = slide.shapes.add_chart(kind, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    gf.name = name
    return gf.chart


def style_chart(chart, colors, legend=False, labels=True, fmt='0"%"', size=11):
    chart.has_title = False
    chart.font.name, chart.font.size = FONT, Pt(size)
    chart.font.color.rgb = rgb(GREEN)
    chart.has_legend = legend
    if legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(size)
    plot = chart.plots[0]
    plot.gap_width = 60
    for ser, c in zip(plot.series, colors):
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = rgb(c)
        ser.invert_if_negative = False
    if labels:
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.number_format, dl.number_format_is_linked = fmt, False
        dl.font.size = Pt(size)
    va = chart.value_axis
    va.has_major_gridlines = False
    va.visible = False
    ca = chart.category_axis
    ca.format.line.color.rgb = rgb(MID)
    ca.tick_labels.font.size = Pt(size)
    ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    return chart


def custom_labels(chart, texts, size=11, color=GREEN, position=XL_LABEL_POSITION.OUTSIDE_END, colors=None):
    """Write each data label as text, so number formatting follows the deck language."""
    for j, (ser, vals) in enumerate(zip(chart.plots[0].series, texts)):
        color = colors[j] if colors else color
        for i, t in enumerate(vals):
            dl = ser.points[i].data_label
            if t == "":
                # hide this point's label instead of falling back to the value
                dLbl = dl._get_or_add_dLbl()
                for child in list(dLbl):
                    if child.tag != qn("c:idx"):
                        dLbl.remove(child)
                dLbl.append(parse_xml('<c:delete xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" val="1"/>'))
                continue
            tf = dl.text_frame
            tf.text = t
            for r in tf.paragraphs[0].runs:
                r.font.size, r.font.name = Pt(size), FONT
                r.font.color.rgb = rgb(color)
            if position is not None:
                dl.position = position


def color_point(series, idx, color):
    p = series.points[idx]
    p.format.fill.solid()
    p.format.fill.fore_color.rgb = rgb(color)


def cell_border(cell, color=LINE):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        ln = tcPr.find(qn(tag))
        if ln is not None:
            tcPr.remove(ln)
        tcPr.append(parse_xml(f'<{tag} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="9525">'
                              f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill></{tag}>'))


def table(slide, x, y, col_w, rows, name, size=12, row_h=0.6, head_h=0.45, first_col_bold=True, align_right_from=None, middle=False):
    shape = slide.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(sum(col_w)), Inches(head_h + row_h * (len(rows) - 1)))
    shape.name = name
    t = shape.table
    tblPr = t._tbl.tblPr
    tblPr.set("firstRow", "0")
    tblPr.set("bandRow", "0")
    for i, cw in enumerate(col_w):
        t.columns[i].width = Inches(cw)
    t.rows[0].height = Inches(head_h)
    for r in range(1, len(rows)):
        t.rows[r].height = Inches(row_h)
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell = t.cell(r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(GREEN if r == 0 else WHITE)
            cell_border(cell, GREEN if r == 0 else LINE)
            cell.margin_left = cell.margin_right = Inches(0.1)
            cell.margin_top = cell.margin_bottom = Inches(0.06)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE if (r == 0 or middle) else MSO_ANCHOR.TOP
            para = cell.text_frame.paragraphs[0]
            cell.text_frame.word_wrap = True
            if align_right_from is not None and c >= align_right_from:
                para.alignment = PP_ALIGN.RIGHT
            run = para.add_run()
            run.text = str(val)
            run.font.name, run.font.size = FONT, Pt(size)
            run.font.bold = r == 0 or (first_col_bold and c == 0)
            run.font.color.rgb = rgb(WHITE if r == 0 else GREEN)
    return t




def build(lang):
    global prs, BLANK, SRC_FWD, L
    L = (lambda en, id_: en) if lang == "en" else (lambda en, id_: id_)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    BLANK = prs.slide_layouts[6]

    def num(v, dec=0, sign=False):
        s = f"{v:+,.{dec}f}" if sign else f"{v:,.{dec}f}"
        s = s if lang == "en" else s.replace(",", "_").replace(".", ",").replace("_", ".")
        return s.replace("-", "\u2212")  # minus sign, so a line never breaks between the sign and the number

    bn = lambda v: ("\u2212" if v < 0 else "") + "Rp" + num(abs(v)) + L(" bn", " miliar")
    tn = lambda v: "Rp" + num(v / 1e3, 2) + L(" tn", " triliun")
    stn = lambda v: ("\u2212" if v < 0 else "+") + "Rp" + num(abs(v), 1) + L(" tn", " triliun")  # v in trillions, with sign
    pct = lambda v: num(v * 100) + "%"
    pct1 = lambda v, sign=False: num(v * 100, 1, sign) + "%"
    mon = MONTHS if lang == "en" else ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov"]
    jn = L("Jan–Nov", "Jan–Nov")

    SRC_FWD = L("Source: FWD Insurance Indonesia monthly financial reports (konvensional), Dec 2024, Dec 2025 and Jan–Nov 2026. 2023 and 2024 audited, 2025 and 2026 unaudited.",
                "Sumber: laporan keuangan bulanan FWD Insurance Indonesia (konvensional), Des 2024, Des 2025, dan Jan–Nov 2026. 2023 dan 2024 sudah diaudit, 2025 dan 2026 belum.")
    SRC_BOTH = SRC_FWD + L(" OJK insurance statistics (Excel for 2024 to Jul 2025, Portal Data for 2023 and after Jul 2025), conventional life insurers.",
                           " Statistik Asuransi OJK (Excel untuk 2024 sampai Jul 2025, Portal Data untuk 2023 dan setelah Jul 2025), asuransi jiwa konvensional.")

    # 1. title
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, 13.333, 7.5, ORANGE, name="Background")
    text(s, 0.8, 2.1, 11.5, 1.8, L("FWD Insurance Indonesia: back to profit, but can the growth last?",
                                   "FWD Insurance Indonesia: kembali untung, tapi apakah pertumbuhannya bisa bertahan?"), size=40, color=WHITE, bold=True, name="Title")
    text(s, 0.8, 4.6, 11.0, 0.5, L("A review of the conventional business, 2023 to November 2026", "Tinjauan bisnis konvensional, 2023 sampai November 2026"), size=20, color=WHITE)
    text(s, 0.8, 6.1, 11.0, 0.8, [L("Reza Luthfi Akbar  |  December 2026", "Reza Luthfi Akbar  |  Desember 2026"),
                                 L("Based on public data: FWD monthly financial reports, OJK insurance statistics and AAJI industry figures",
                                   "Berdasarkan data publik: laporan keuangan bulanan FWD, Statistik Asuransi OJK, dan data industri AAJI")],
         size=12, color=WHITE, space=4)

    # 2. summary
    s = slide_with_title(L("FWD is back to a pre-tax profit, but half of it came in one month and the total result is still a loss",
                           "FWD kembali laba sebelum pajak, tapi separuhnya dari satu bulan dan hasil totalnya masih rugi"), SRC_FWD)
    pbt = f("profit_before_tax_bn", N26)
    stats = [
        ((pct1(g26, True), ""), L("Premium growth, Jan–Nov 2026", "Pertumbuhan premi, Jan–Nov 2026"),
         L(f"Against Jan–Nov 2025. Most of it came in Sep–Nov (+{g_late * 100:.0f}%).",
           f"Dibanding Jan–Nov 2025. Sebagian besar datang di Sep–Nov (+{g_late * 100:.0f}%).")),
        (("Rp" + num(pbt), L(" bn", " miliar")), L("Profit before tax, Jan–Nov 2026", "Laba sebelum pajak, Jan–Nov 2026"),
         L(f"Up from {bn(f('profit_before_tax_bn', N25))} a year earlier. {pct(FX['may_profit_share'])} of it came in May. The total result is still {bn(f('total_comprehensive_bn', N26))}.",
           f"Naik dari {bn(f('profit_before_tax_bn', N25))} setahun sebelumnya. {pct(FX['may_profit_share'])} di antaranya dari Mei. Hasil totalnya masih {bn(f('total_comprehensive_bn', N26))}.")),
        ((pct(f("unit_redemption_pct", N26)), ""), L("Unit-link redemptions, % of premium", "Penebusan unit-link, % premi"),
         L(f"Down from {pct(f('unit_redemption_pct', N25))} in Jan–Nov 2025. For Jan–Oct 2026, FWD {pct(FX['fwd_redemption_pct_jan_oct_2026'])} and the industry {pct(ind('unit_redemption_pct', 'Jan-Oct 2026'))}.",
           f"Turun dari {pct(f('unit_redemption_pct', N25))} di Jan–Nov 2025. Untuk Jan–Okt 2026, FWD {pct(FX['fwd_redemption_pct_jan_oct_2026'])} dan industri {pct(ind('unit_redemption_pct', 'Jan-Oct 2026'))}.")),
        ((pct(f("rbc", N26)), ""), L("RBC solvency ratio, Nov 2026", "Rasio solvabilitas RBC, Nov 2026"),
         L(f"It was {pct(FX['rbc_oct_2026'])} a month earlier. The jump came with a {bn(FX['nov_equity_gap_bn'])} direct credit to equity (slide 9).",
           f"Sebulan sebelumnya {pct(FX['rbc_oct_2026'])}. Lonjakannya bersamaan dengan kredit langsung {bn(FX['nov_equity_gap_bn'])} ke ekuitas (slide 9).")),
    ]
    for i, ((big, unit), label, note) in enumerate(stats):
        x = 0.6 + i * 3.1
        rect(s, x, 1.7, 2.92, 2.35, "F2F3F3", name=f"Stat {i + 1}")
        text(s, x + 0.2, 1.88, 2.55, 0.65, ((big, {"size": 34}), (unit, {"size": 18})), color=ORANGE, bold=True, anchor=MSO_ANCHOR.BOTTOM)
        text(s, x + 0.2, 2.68, 2.55, 1.3, [((label, {"bold": True, "size": 12}),), ((note, {"color": "4A4F4D"}),)], size=11, space=6)
    n_reports = ITEMS.source.nunique()
    chart_label(s, 0.6, 4.4, L("How I built this", "Cara saya mengerjakannya"))
    steps = [
        (L("Collect", "Kumpulkan"), L(f"{n_reports} FWD monthly reports (PDF), OJK insurance statistics (Excel and Portal Data) and AAJI figures from news",
                                     f"{n_reports} laporan bulanan FWD (PDF), Statistik Asuransi OJK (Excel dan Portal Data), dan angka AAJI dari berita")),
        (L("Extract", "Ekstrak"), L(f"Python reads {len(EXTRACT_ITEMS)} line items from every report, including one with a different number format",
                                   f"Python membaca {len(EXTRACT_ITEMS)} pos dari setiap laporan, termasuk satu yang format angkanya berbeda")),
        (L("Validate", "Validasi"), L(f"{len(CHECKS) + 1} accounting identities per report. Largest gap Rp{MAX_GAP:.0f} million. The script stops if a check fails.",
                                     f"{len(CHECKS) + 1} identitas akuntansi per laporan. Selisih terbesar Rp{MAX_GAP:.0f} juta. Script berhenti kalau ada cek yang gagal.")),
        (L("Analyse", "Analisis"), L("FWD against the industry, 2023 to Nov 2026. Premium, costs, redemptions, profit and capital",
                                    "FWD dibanding industri, 2023 sampai Nov 2026. Premi, biaya, penebusan, laba, dan permodalan")),
        (L("Present", "Sajikan"), L("This brief in English and Indonesian. Code and all checks on GitHub (slide 12)",
                                   "Brief ini dalam bahasa Inggris dan Indonesia. Kode dan semua cek ada di GitHub (slide 12)")),
    ]
    for i, (head, body) in enumerate(steps):
        x = 0.6 + i * 2.48
        box = rect(s, x, 4.75, 2.2, 1.45, WHITE, name=f"Step {i + 1}")
        box.line.color.rgb = rgb(LINE)
        box.line.width = Pt(0.75)
        text(s, x + 0.15, 4.87, 1.95, 0.3, ((f"{i + 1}  ", {"color": ORANGE}), (head, {})), size=12, bold=True)
        text(s, x + 0.15, 5.22, 1.95, 0.95, body, size=10, color="4A4F4D")
        if i < len(steps) - 1:
            text(s, x + 2.2, 5.27, 0.28, 0.4, "\u203a", size=22, color=ORANGE, bold=True, align=PP_ALIGN.CENTER)
    text(s, 0.6, 6.35, 12.1, 0.3, "github.com/rezaluthfi/fwd-indonesia-review", size=10, color=GREY)

    # 3. market
    s = slide_with_title(L("The market recovered in 2026, led by bancassurance and unit-link sales",
                           "Pasar pulih di 2026, dipimpin bancassurance dan penjualan unit-link"),
                         L("Source: AAJI industry figures as reported by Kontan, Bisnis Indonesia and Investortrust (links in README). All life insurers, conventional and sharia.",
                           "Sumber: data industri AAJI dari pemberitaan Kontan, Bisnis Indonesia, dan Investortrust (link di README). Seluruh asuransi jiwa, konvensional dan syariah."))
    labels = [("total_premium", L("Total", "Total")), ("traditional_premium", L("Traditional", "Tradisional")), ("unit_link_premium", "Unit-link"),
              ("bancassurance", "Bancassurance"), ("agency", L("Agency", "Keagenan")), ("alternative", L("Alternative", "Alternatif"))]
    v25, v26 = [], []
    for m, _ in labels:
        r25 = aaji("2025", m)
        g = r25.growth_yoy
        if pd.isna(g):
            g = r25.value_tn / aaji("2024", m).value_tn - 1
        v25.append(round(g * 100, 1))
        v26.append(round(aaji("9M 2026", m).growth_yoy * 100, 1))
    chart_label(s, 0.6, 1.75, L("Industry premium growth, year on year", "Pertumbuhan premi industri, tahunan"))
    ch = add_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [l for _, l in labels], [("2025", v25), ("Jan–Sep 2026", v26)], 0.5, 2.1, 8.3, 4.6, "Market chart")
    style_chart(ch, [MID, ORANGE], legend=True)
    custom_labels(ch, [[num(v, 1, True) + "%" for v in v25], [num(v, 1, True) + "%" for v in v26]])
    banca_share = aaji("9M 2026", "bancassurance").value_tn / aaji("9M 2026", "total_premium").value_tn
    banca_g = aaji("9M 2026", "bancassurance").growth_yoy
    ul25, ul26 = aaji("2025", "unit_link_premium").growth_yoy, aaji("9M 2026", "unit_link_premium").growth_yoy
    surr = abs(aaji("9M 2026", "surrender_claims").growth_yoy)
    comment(s, [
        L(f"Banks sold {pct(banca_share)} of life premiums in Jan–Sep 2026, up {banca_g * 100:.0f}% after falling in 2025.",
          f"Bank menjual {pct(banca_share)} premi asuransi jiwa pada Jan–Sep 2026, naik {banca_g * 100:.0f}% setelah turun di 2025."),
        L(f"Unit-link premium went from {pct1(ul25)} in 2025 to {pct1(ul26, True)}.",
          f"Premi unit-link berbalik dari {pct1(ul25)} di 2025 menjadi {pct1(ul26, True)}."),
        L(f"Surrender claims across the industry fell {pct1(surr)}. Fewer customers are cashing out, which helps every unit-link insurer, not only FWD.",
          f"Klaim surrender di industri turun {pct1(surr)}. Makin sedikit nasabah yang mencairkan polis, dan ini membantu semua perusahaan unit-link, bukan hanya FWD."),
    ])

    # 4. premium by year
    s = slide_with_title(L(f"FWD lost a third of its premium in two years, then grew {g26 * 100:.0f}% in Jan–Nov 2026",
                           f"Premi FWD hilang sepertiga dalam dua tahun, lalu tumbuh {g26 * 100:.0f}% di Jan–Nov 2026"),
                         SRC_BOTH)
    chart_label(s, 0.6, 1.75, L("FWD premium income, Rp bn", "Pendapatan premi FWD, Rp miliar"))
    vals = [round(f("premium_bn", p)) for p in (P23, P24, P25, N25, N26)]
    ch = add_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["2023", "2024", "2025", f"{jn}\n2025", f"{jn}\n2026"], [("Premium", vals)], 0.5, 2.1, 7.4, 4.6, "Premium chart")
    style_chart(ch, [ORANGE])
    custom_labels(ch, [[num(v) for v in vals]])
    for i in range(4):
        color_point(ch.plots[0].series[0], i, MID)
    rows = [["", "FWD", L("Industry", "Industri"), L("FWD share", "Pangsa FWD")],
            ["2023", "", "", num(M.at["2023", "fwd_share"] * 100, 2) + "%"]]
    for p, lab in [("2024", "2024"), ("2025", "2025"), ("Jan-Oct 2026", "2026*")]:
        fg, ig, sh = M.at[p, "fwd_growth"], M.at[p, "industry_growth"], M.at[p, "fwd_share"]
        rows.append([lab, pct1(fg, True), pct1(ig, True), "" if pd.isna(sh) else num(sh * 100, 2) + "%"])
    chart_label(s, 8.5, 1.75, L("Growth and market share", "Pertumbuhan dan pangsa pasar"), w=4.3)
    table(s, 8.5, 2.15, [0.95, 1.05, 1.1, 1.15], rows, "Growth table", size=12, row_h=0.45, align_right_from=1, middle=True)
    text(s, 8.5, 4.75, 4.25, 1.9, [L("Share = FWD premium / conventional life premium (OJK).",
                                     "Pangsa = premi FWD / premi asuransi jiwa konvensional (OJK)."),
                                   L("*Jan–Oct 2026 vs Jan–Oct 2025, the latest month on the OJK portal. FWD's Jan–Nov growth is 24%.",
                                     "*Jan–Okt 2026 vs Jan–Okt 2025, bulan terbaru di portal OJK. Pertumbuhan FWD Jan–Nov 24%.")],
         size=10, color=GREY, space=6)

    # 5. premium by month
    s = slide_with_title(L(f"Most of the 2026 growth came after August: +{g_late * 100:.0f}% in Sep–Nov, against +{g_early * 100:.0f}% in Jan–Aug",
                           f"Sebagian besar pertumbuhan 2026 datang setelah Agustus: +{g_late * 100:.0f}% di Sep–Nov, dibanding +{g_early * 100:.0f}% di Jan–Agu"))
    chart_label(s, 0.6, 1.75, L("FWD premium per month, Rp bn", "Premi FWD per bulan, Rp miliar"))
    ch = add_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, mon, [("2025", [round(v) for v in prem25]), ("2026", [round(v) for v in prem26])], 0.5, 2.1, 8.3, 4.6, "Monthly premium chart")
    style_chart(ch, [MID, ORANGE], legend=True, fmt="0", size=10)
    ch.plots[0].gap_width = 50
    comment(s, [
        L(f"October 2026 was the biggest month since January 2025, where the monthly data starts ({bn(prem26.max())}).",
          f"Oktober 2026 adalah bulan terbesar sejak Januari 2025, awal data bulanan yang tersedia ({bn(prem26.max())})."),
        L(f"October also had the highest acquisition cost ({bn(acq26.max())}), or {pct(FX['acq_ratio_oct'])} of premium. Over Sep–Nov the rate was {pct(FX['acq_ratio_sep_nov'])}, close to Jan–Aug ({pct(FX['acq_ratio_jan_aug'])}). The growth did not come at a much higher cost rate.",
          f"Oktober juga punya biaya akuisisi tertinggi ({bn(acq26.max())}), atau {pct(FX['acq_ratio_oct'])} dari premi. Untuk Sep–Nov rasionya {pct(FX['acq_ratio_sep_nov'])}, mirip Jan–Agu ({pct(FX['acq_ratio_jan_aug'])}). Jadi pertumbuhannya tidak dibayar dengan rasio biaya yang jauh lebih tinggi."),
        L("Monthly figures are the year-to-date total minus the month before.",
          "Angka bulanan = total year-to-date dikurangi bulan sebelumnya."),
    ], size=12)

    # 6. redemptions
    s = slide_with_title(L(f"Redemptions used to take most of FWD's premium. In 2026 they fell to {pct(f('unit_redemption_pct', N26))}, much closer to the industry",
                           f"Dulu sebagian besar premi FWD habis untuk penebusan. Di 2026 turun ke {pct(f('unit_redemption_pct', N26))}, jauh lebih dekat ke industri"), SRC_BOTH)
    chart_label(s, 0.6, 1.75, L("Unit-link redemptions as % of premium (industry data ends in October 2026)", "Klaim penebusan unit-link, % premi (data industri sampai Oktober 2026)"))
    fv = [round(f("unit_redemption_pct", p) * 100) for p in (P23, P24, P25)] + [round(FX["fwd_redemption_pct_jan_oct_2026"] * 100), round(f("unit_redemption_pct", N26) * 100)]
    iv = [round(ind("unit_redemption_pct", p) * 100) for p in (P23, P24, P25, "Jan-Oct 2026")] + [None]
    ch = add_chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["2023", "2024", "2025", L("Jan–Oct\n2026", "Jan–Okt\n2026"), "Jan–Nov\n2026"],
                   [("FWD", fv), (L("Industry, conventional", "Industri, konvensional"), iv)], 0.5, 2.1, 8.3, 4.6, "Redemption chart")
    style_chart(ch, [ORANGE, MID], legend=True)
    comment(s, [
        L(f"In 2024, for every Rp100 of premium, Rp{f('unit_redemption_pct', P24) * 100:.0f} went back out as unit-link redemptions. The industry paid out Rp{ind('unit_redemption_pct', P24) * 100:.0f}.",
          f"Pada 2024, dari setiap Rp100 premi, Rp{f('unit_redemption_pct', P24) * 100:.0f} keluar lagi sebagai penebusan unit-link. Industri hanya Rp{ind('unit_redemption_pct', P24) * 100:.0f}."),
        L(f"From Jan–Nov 2025 to Jan–Nov 2026, redemptions fell from {pct(f('unit_redemption_pct', N25))} to {pct(f('unit_redemption_pct', N26))} of premium, and from {pct(RR['Jan-Nov 2025'])} to {pct(RR['Jan-Nov 2026'])} of the premium reserve (the reserves held for policyholders). It is not only a smaller book.",
          f"Dari Jan–Nov 2025 ke Jan–Nov 2026, penebusan turun dari {pct(f('unit_redemption_pct', N25))} ke {pct(f('unit_redemption_pct', N26))} dari premi, dan dari {pct(RR['Jan-Nov 2025'])} ke {pct(RR['Jan-Nov 2026'])} dari cadangan premi (dana yang dicadangkan untuk pemegang polis). Jadi bukan hanya karena portofolionya mengecil."),
        L("Redemptions are paid from customers' unit-link funds, so lower redemptions do not add to profit one for one (see slide 8).",
          "Penebusan dibayar dari dana unit-link nasabah, jadi penebusan yang turun tidak otomatis menambah laba sebesar itu (lihat slide 8)."),
    ], size=12)

    # 7. costs
    s = slide_with_title(L(f"Costs fell from {pct(cost(P23))} of premium to {pct(cost(N26))}. In 2026 the rupiah cost was flat: the ratio fell because premium grew",
                           f"Biaya turun dari {pct(cost(P23))} premi ke {pct(cost(N26))}. Di 2026 biaya dalam rupiah datar: rasionya turun karena premi naik"), SRC_BOTH)
    chart_label(s, 0.6, 1.75, L("Costs as % of premium", "Biaya, % premi"))
    acq = [f("acquisition_pct", p) * 100 for p in (P23, P24, P25, N26)] + [ind("acquisition_pct", "Jan-Oct 2026") * 100]
    opx = [f("opex_pct", p) * 100 for p in (P23, P24, P25, N26)] + [ind("opex_pct", "Jan-Oct 2026") * 100]
    ch = add_chart(s, XL_CHART_TYPE.COLUMN_STACKED, ["2023", "2024", "2025", f"{jn} 2026", L("Industry Jan–Oct 2026", "Industri Jan–Okt 2026")],
                   [(L("Acquisition", "Akuisisi"), [round(v, 1) for v in acq]), (L("Operating expenses", "Beban usaha"), [round(v, 1) for v in opx])], 0.5, 2.1, 8.3, 4.6, "Cost chart")
    style_chart(ch, [ORANGE, LIGHT_ORANGE], legend=True, labels=False)
    ch.plots[0].gap_width = 70
    custom_labels(ch, [[num(v, 1) + "%" for v in acq], [num(v, 1) + "%" for v in opx]], colors=[WHITE, GREEN], position=XL_LABEL_POSITION.CENTER)
    for ser, c in zip(ch.plots[0].series, [GREY, MID]):
        color_point(ser, 4, c)
    d_opx = (f("opex_pct", N26) * f("premium_bn", N26)) - (f("opex_pct", N25) * f("premium_bn", N25))
    d_acq = (f("acquisition_pct", N26) * f("premium_bn", N26)) - (f("acquisition_pct", N25) * f("premium_bn", N25))
    comment(s, [
        L(f"In rupiah, acquisition and operating costs fell from {tn(f('acq_opex_bn', P23))} in 2023 to {tn(f('acq_opex_bn', P24))} in 2024 and {bn(f('acq_opex_bn', P25))} in 2025. {tn(item('opex_other', 2023, 12, 'audited'))} of the 2023 figure was a single 'other operating expense' line.",
          f"Dalam rupiah, biaya akuisisi dan beban usaha turun dari {tn(f('acq_opex_bn', P23))} di 2023 ke {tn(f('acq_opex_bn', P24))} di 2024 dan {bn(f('acq_opex_bn', P25))} di 2025. {tn(item('opex_other', 2023, 12, 'audited'))} dari angka 2023 berasal dari satu pos 'beban usaha lainnya'."),
        L(f"Jan–Nov 2026: {bn(f('acq_opex_bn', N26))}, against {bn(f('acq_opex_bn', N25))} a year earlier. Operating costs fell {bn(abs(d_opx))}, acquisition costs rose {bn(d_acq)}.",
          f"Jan–Nov 2026: {bn(f('acq_opex_bn', N26))}, dibanding {bn(f('acq_opex_bn', N25))} setahun sebelumnya. Beban usaha turun {bn(abs(d_opx))}, biaya akuisisi naik {bn(d_acq)}."),
        L("Most of the gap to the industry is operating cost. As a smaller insurer, FWD spreads its fixed costs over less premium.",
          "Selisih dengan industri sebagian besar di beban usaha. Sebagai perusahaan yang lebih kecil, biaya tetap FWD dibagi ke premi yang lebih sedikit."),
    ], size=12)

    # 8. profit bridge
    s = slide_with_title(L(f"Pre-tax profit rose by {bn(B['Profit Jan-Nov 2026'] - B['Profit Jan-Nov 2025'])}, led by higher premium. The unit-link lines largely offset each other",
                           f"Laba sebelum pajak naik {bn(B['Profit Jan-Nov 2026'] - B['Profit Jan-Nov 2025'])}, terutama dari premi. Pos-pos unit-link sebagian besar saling mengimbangi"))
    chart_label(s, 0.6, 1.75, L("Change in profit before tax, Jan–Nov 2026 vs Jan–Nov 2025, Rp bn",
                                "Perubahan laba sebelum pajak, Jan–Nov 2026 vs Jan–Nov 2025, Rp miliar"))
    names = {"Net premium": "Premi neto", "Unit-link items, net": "Pos unit-link, bersih",
             "Claims paid, reinsurance and reserves": "Klaim, reasuransi, dan cadangan",
             "Acquisition costs": "Biaya akuisisi", "Operating costs": "Beban usaha", "Other income": "Pendapatan lain"}
    drivers = B.drop(["Profit Jan-Nov 2025", "Profit Jan-Nov 2026"]).sort_values()
    ch = add_chart(s, XL_CHART_TYPE.BAR_CLUSTERED, [L(k, names[k]) for k in drivers.index], [("Change", [round(v) for v in drivers])], 0.5, 2.1, 8.3, 4.6, "Bridge chart")
    style_chart(ch, [ORANGE], fmt='+0;-0')
    for i, v in enumerate(drivers):
        color_point(ch.plots[0].series[0], i, ORANGE if v >= 0 else GREEN)
    comment(s, [
        L(f"Profit before tax went from {bn(B['Profit Jan-Nov 2025'])} to {bn(B['Profit Jan-Nov 2026'])}. The biggest drag was other income, down from {bn(FX['other_income_jan_nov_2025_bn'])} to {bn(FX['other_income_jan_nov_2026_bn'])}. The report does not break it down.",
          f"Laba sebelum pajak berubah dari {bn(B['Profit Jan-Nov 2025'])} menjadi {bn(B['Profit Jan-Nov 2026'])}. Penahan terbesar adalah pendapatan lain, turun dari {bn(FX['other_income_jan_nov_2025_bn'])} ke {bn(FX['other_income_jan_nov_2026_bn'])}. Laporannya tidak merinci pos ini."),
        L(f"The unit-link bar combines redemptions ({num(ULP['Unit redemptions'], 0, True)}), investment result ({num(ULP['Investment result'], 0, True)}) and asset value change ({num(ULP['Asset value change'], 0, True)}). All three move with customers' unit-link funds, so they largely cancel out (checked on slide 12).",
          f"Batang unit-link menggabungkan penebusan ({num(ULP['Unit redemptions'], 0, True)}), hasil investasi ({num(ULP['Investment result'], 0, True)}), dan perubahan nilai aset ({num(ULP['Asset value change'], 0, True)}). Ketiganya mengikuti dana unit-link milik nasabah, jadi sebagian besar saling menghapus (dicek di slide 12)."),
        L(f"Profit is uneven: May 2026 alone gave {bn(FX['may_profit_bn'])}. That month, {bn(abs(FX['may_reserve_charge_bn']))} was released from the premium reserve, while in {FX['reserve_added_other_months']:.0f} of the other 10 months Rp{FX['reserve_added_min_bn']:.0f} to {FX['reserve_added_max_bn']:.0f} bn was added to it.",
          f"Labanya tidak merata: Mei 2026 saja menyumbang {bn(FX['may_profit_bn'])}. Di bulan itu cadangan premi dilepas {bn(abs(FX['may_reserve_charge_bn']))}, sedangkan di {FX['reserve_added_other_months']:.0f} dari 10 bulan lainnya cadangan premi ditambah Rp{FX['reserve_added_min_bn']:.0f} sampai {FX['reserve_added_max_bn']:.0f} miliar."),
    ], size=11)

    # 9. capital
    rb = ITEMS[ITEMS.item == "rbc"].assign(audited=lambda x: x.status == "audited")
    rb = rb.sort_values("audited").drop_duplicates(["year", "month"], keep="last")  # audited figure when there is one
    rb = rb[(rb.year * 100 + rb.month) >= 202412].sort_values(["year", "month"])
    s = slide_with_title(L(f"RBC is {pct(FX['rbc_nov_2026'])}, but it swung during the year and jumped {(FX['rbc_nov_2026'] - FX['rbc_oct_2026']) * 100:.0f} points in November 2026",
                           f"RBC {pct(FX['rbc_nov_2026'])}, tapi naik-turun sepanjang tahun dan melonjak {(FX['rbc_nov_2026'] - FX['rbc_oct_2026']) * 100:.0f} poin di November 2026"), SRC_BOTH)
    chart_label(s, 0.6, 1.75, L("RBC (solvency ratio) at the end of each month", "RBC (rasio solvabilitas) di akhir setiap bulan"))
    mlab = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"] if lang == "en" else \
           ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
    cats = [f"{mlab[m - 1]} {str(y)[2:]}" for y, m in zip(rb.year, rb.month)]
    vals = [round(v * 100) for v in rb.value]
    ch = add_chart(s, XL_CHART_TYPE.LINE_MARKERS, cats, [("RBC", vals), (L("Internal target", "Target internal"), [120] * len(vals))], 0.5, 2.1, 8.3, 4.6, "RBC chart")
    ch.has_title, ch.has_legend = False, False
    ch.font.name, ch.font.size = FONT, Pt(10)
    ch.font.color.rgb = rgb(GREEN)
    ch.value_axis.visible = False
    ch.value_axis.has_major_gridlines = False
    ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 360
    ca = ch.category_axis
    ca.format.line.color.rgb = rgb(MID)
    ca.tick_labels.font.size = Pt(10)
    # show every third month; these elements must come before c:noMultiLvlLbl in the axis XML
    nml = ca._element.find(qn("c:noMultiLvlLbl"))
    for tag in ("tickLblSkip", "tickMarkSkip"):
        el = parse_xml(f'<c:{tag} xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" val="3"/>')
        nml.addprevious(el) if nml is not None else ca._element.append(el)
    s1, s2 = ch.plots[0].series
    s1.format.line.color.rgb, s1.format.line.width = rgb(ORANGE), Pt(2.25)
    s1.marker.style, s1.marker.size = 8, 6  # circle
    s1.marker.format.fill.solid()
    s1.marker.format.fill.fore_color.rgb = rgb(ORANGE)
    s1.marker.format.line.color.rgb = rgb(ORANGE)
    s1.smooth = s2.smooth = False
    s2.format.line.color.rgb, s2.format.line.width = rgb(GREY), Pt(1)
    s2.format.line.dash_style = 4  # dash
    s2.marker.style = None
    s2._element.get_or_add_marker().get_or_add_symbol().set("val", "none")
    key = {(2024, 12), (2025, 10), (2025, 11), (2026, 4), (2026, 5), (2026, 10), (2026, 11)}
    lab1 = [f"{v}%" if (y, m) in key else "" for v, y, m in zip(vals, rb.year, rb.month)]
    lab2 = [""] * (len(vals) - 1) + [L("120% target", "target 120%")]
    custom_labels(ch, [lab1, lab2], size=10, position=XL_LABEL_POSITION.ABOVE, colors=[GREEN, GREY])
    # low points sit right before a rise, so put their labels under the line
    for i, (y, m) in enumerate(zip(rb.year, rb.month)):
        if (y, m) in {(2025, 10), (2026, 4), (2026, 10)}:
            s1.points[i].data_label.position = XL_LABEL_POSITION.BELOW
    comment(s, [
        L(f"Rp{num(f('paid_up_capital_bn', P25) - f('paid_up_capital_bn', P24))} bn of new capital in Nov 2025 lifted RBC from {pct(FX['rbc_oct_2025'])} to {pct(FX['rbc_nov_2025'])}. It fell to {pct(FX['rbc_apr_2026'])} by Apr 2026 and rose with the May profit. OJK's minimum is 100%.",
          f"Tambahan modal Rp{num(f('paid_up_capital_bn', P25) - f('paid_up_capital_bn', P24))} miliar di Nov 2025 menaikkan RBC dari {pct(FX['rbc_oct_2025'])} ke {pct(FX['rbc_nov_2025'])}. RBC turun ke {pct(FX['rbc_apr_2026'])} di Apr 2026, lalu naik bersama laba Mei. Batas minimum OJK 100%."),
        L(f"In Nov 2026, equity rose {bn(FX['nov_equity_gap_bn'])} more than comprehensive income, straight into retained earnings, and a {bn(f('direct_investment_bn', N26))} direct investment appeared. The report does not explain either.",
          f"Di Nov 2026, ekuitas naik {bn(FX['nov_equity_gap_bn'])} lebih besar dari laba komprehensif, langsung ke saldo laba, dan muncul penyertaan langsung {bn(f('direct_investment_bn', N26))}. Laporannya tidak menjelaskan keduanya."),
        L(f"Government bonds went from {pct(f('gov_bonds_share', N25))} to {pct(f('gov_bonds_share', N26))} of investments (industry {pct(ind('gov_bonds_share', 'Jan-Oct 2026'))}), and the capital needed for market risk from {bn(f('market_risk_bn', N25))} to {bn(f('market_risk_bn', N26))}.",
          f"SBN naik dari {pct(f('gov_bonds_share', N25))} ke {pct(f('gov_bonds_share', N26))} dari investasi (industri {pct(ind('gov_bonds_share', 'Jan-Oct 2026'))}), dan kebutuhan modal risiko pasar dari {bn(f('market_risk_bn', N25))} ke {bn(f('market_risk_bn', N26))}."),
        L(f"Other comprehensive income (gains and losses outside profit) was {bn(f('oci_bn', N26))}. Across the industry it went from {stn(FX['industry_oci_jan_oct_2025_tn'])} to {stn(FX['industry_oci_jan_oct_2026_tn'])} in Jan–Oct, so FWD was not alone.",
          f"Pendapatan komprehensif lain (untung rugi di luar laba) {bn(f('oci_bn', N26))}. Di industri angkanya berbalik dari {stn(FX['industry_oci_jan_oct_2025_tn'])} ke {stn(FX['industry_oci_jan_oct_2026_tn'])} di Jan–Okt, jadi FWD tidak sendirian."),
    ], size=11)

    # 10. will it last
    s = slide_with_title(L("Will it last? Costs and capital look durable, premium growth and redemptions are open, and the profit is uneven",
                           "Apakah bisa bertahan? Biaya dan modal tampak bertahan, premi dan penebusan belum pasti, dan labanya belum merata"),
                         SRC_BOTH)
    LIKELY, OPEN, UNEVEN = L("Likely to last", "Kemungkinan bertahan"), L("Uncertain", "Belum pasti"), L("Uneven", "Belum merata")
    rows = [[L("Driver", "Pendorong"), L("View", "Penilaian"), L("Evidence", "Bukti")],
            [L("Cost base", "Struktur biaya"), LIKELY,
             L(f"Rupiah cost fell from {tn(f('acq_opex_bn', P23))} (2023) to {bn(f('acq_opex_bn', P25))} (2025). In 2026 it is flat ({bn(f('acq_opex_bn', N26))} vs {bn(f('acq_opex_bn', N25))}), so further ratio gains need premium growth.",
               f"Biaya rupiah turun dari {tn(f('acq_opex_bn', P23))} (2023) ke {bn(f('acq_opex_bn', P25))} (2025). Di 2026 datar ({bn(f('acq_opex_bn', N26))} vs {bn(f('acq_opex_bn', N25))}), jadi rasio hanya bisa turun lagi kalau premi tumbuh.")],
            [L("Capital", "Permodalan"), LIKELY,
             L(f"RBC never went below {pct(FX['rbc_apr_2026'])} in 2026, well above the 100% minimum. But the jump to {pct(FX['rbc_nov_2026'])} came with a {bn(FX['nov_equity_gap_bn'])} entry the report does not explain, and the capital needed for market risk rose from {bn(f('market_risk_bn', N25))} to {bn(f('market_risk_bn', N26))}.",
               f"RBC tidak pernah di bawah {pct(FX['rbc_apr_2026'])} di 2026, jauh di atas batas 100%. Tapi lonjakan ke {pct(FX['rbc_nov_2026'])} bersamaan dengan pos {bn(FX['nov_equity_gap_bn'])} yang tidak dijelaskan laporan, dan kebutuhan modal risiko pasar naik dari {bn(f('market_risk_bn', N25))} ke {bn(f('market_risk_bn', N26))}.")],
            [L("Premium growth", "Pertumbuhan premi"), OPEN,
             L(f"+{g_early * 100:.0f}% in Jan–Aug, +{g_late * 100:.0f}% in Sep–Nov, at a similar acquisition cost rate ({pct(FX['acq_ratio_jan_aug'])} vs {pct(FX['acq_ratio_sep_nov'])}). The driver is not visible in public data.",
               f"+{g_early * 100:.0f}% di Jan–Agu, +{g_late * 100:.0f}% di Sep–Nov, dengan rasio biaya akuisisi yang mirip ({pct(FX['acq_ratio_jan_aug'])} vs {pct(FX['acq_ratio_sep_nov'])}). Pendorongnya tidak terlihat di data publik.")],
            [L("Fewer redemptions", "Penebusan lebih sedikit"), OPEN,
             L(f"Industry unit-link redemptions also fell ({pct1(FX['industry_redemption_change_jan_oct'])}, Jan–Oct), but FWD's fell more ({pct(FX['fwd_redemption_change_jan_oct'])}) and also relative to its book ({pct(RR['Jan-Nov 2025'])} to {pct(RR['Jan-Nov 2026'])} of the premium reserve).",
               f"Penebusan unit-link industri juga turun ({pct1(FX['industry_redemption_change_jan_oct'])}, Jan–Okt), tapi FWD turun lebih banyak ({pct(FX['fwd_redemption_change_jan_oct'])}) dan juga terhadap ukuran portofolionya ({pct(RR['Jan-Nov 2025'])} ke {pct(RR['Jan-Nov 2026'])} dari cadangan premi).")],
            [L("Profit", "Laba"), UNEVEN,
             L(f"{bn(f('profit_before_tax_bn', N26))} before tax, but {pct(FX['may_profit_share'])} of it from May, and the total comprehensive result (profit after tax plus other comprehensive income) is {bn(f('total_comprehensive_bn', N26))}.",
               f"{bn(f('profit_before_tax_bn', N26))} sebelum pajak, tapi {pct(FX['may_profit_share'])} dari Mei, dan total laba komprehensifnya (laba setelah pajak ditambah pendapatan komprehensif lain) {bn(f('total_comprehensive_bn', N26))}.")]]
    t = table(s, 0.6, 1.7, [2.3, 2.0, 7.8], rows, "Verdict table", size=11, row_h=0.64, middle=True)
    for r, c in [(1, GREEN), (2, GREEN), (3, ORANGE), (4, ORANGE), (5, ORANGE)]:
        run = t.cell(r, 1).text_frame.paragraphs[0].runs[0]
        run.font.bold, run.font.color.rgb = True, rgb(c)
    text(s, 0.6, 5.55, 12.1, 0.3, L("What I would watch, based on public data", "Yang akan saya pantau, berdasarkan data publik"), size=12, color=GREY, bold=True)
    text(s, 0.6, 5.85, 12.1, 0.95, L(f"I would plan 2027 around the Jan–Aug growth rate (about {g_early * 100:.0f}%) until the Sep–Nov jump is explained, and judge results on total comprehensive income, not pre-tax profit alone. Each month I would track additions to the premium reserve, other comprehensive income, and redemptions as a share of the premium reserve.",
                                    f"Saya akan menyusun rencana 2027 dengan laju pertumbuhan Jan–Agu (sekitar {g_early * 100:.0f}%) sampai lonjakan Sep–Nov bisa dijelaskan, dan menilai hasilnya dari total laba komprehensif, bukan laba sebelum pajak saja. Setiap bulan saya akan memantau penambahan cadangan premi, pendapatan komprehensif lain, dan penebusan terhadap cadangan premi."),
         size=12, bold=True)

    # 11. next steps
    s = slide_with_title(L("Questions I would want to answer with internal data", "Pertanyaan yang ingin saya jawab dengan data internal"),
                         L("Public reports do not split premium by channel or product, so these need FWD's own data.",
                           "Laporan publik tidak memisahkan premi per kanal atau produk, jadi pertanyaan ini butuh data internal FWD."))
    rows = [[L("Question", "Pertanyaan"), L("Data needed", "Data yang dibutuhkan"), L("Why it matters", "Kenapa penting")],
            [L("What changed from September?", "Apa yang berubah sejak September?"),
             L("Premium and new policies by channel and product, per month", "Premi dan polis baru per kanal dan produk, per bulan"),
             L(f"Growth went from {g_early * 100:.0f}% to {g_late * 100:.0f}%. A campaign, a new bank partner or single-premium sales would each mean something different.",
               f"Pertumbuhan naik dari {g_early * 100:.0f}% ke {g_late * 100:.0f}%. Kampanye, mitra bank baru, atau penjualan premi tunggal punya arti yang berbeda-beda.")],
            [L("What happened in May 2026?", "Apa yang terjadi di Mei 2026?"),
             L("Reserve movements by product for May", "Pergerakan cadangan per produk di bulan Mei"),
             L(f"May gave {pct(FX['may_profit_share'])} of the Jan–Nov pre-tax profit.", f"Mei menyumbang {pct(FX['may_profit_share'])} laba sebelum pajak Jan–Nov.")],
            [L("What happened in November 2026?", "Apa yang terjadi di November 2026?"),
             L("The entry behind the equity jump and the new direct investment", "Pos di balik lonjakan ekuitas dan penyertaan langsung yang baru"),
             L(f"{bn(FX['nov_equity_gap_bn'])} went straight to retained earnings, and RBC rose from {pct(FX['rbc_oct_2026'])} to {pct(FX['rbc_nov_2026'])} in one month.",
               f"{bn(FX['nov_equity_gap_bn'])} masuk langsung ke saldo laba, dan RBC naik dari {pct(FX['rbc_oct_2026'])} ke {pct(FX['rbc_nov_2026'])} dalam sebulan.")],
            [L("Is the new business profitable?", "Apakah bisnis barunya menguntungkan?"),
             L("New business volume and CSM (profit expected from policies but not yet earned, PSAK 117), by product", "Volume bisnis baru dan CSM (laba polis yang diharapkan tapi belum diakui, PSAK 117), per produk"),
             L("Premium can grow while margins shrink.", "Premi bisa naik sementara marginnya menyusut.")],
            [L("Will redemptions stay low?", "Apakah penebusan akan tetap rendah?"),
             L("Surrender and lapse rates by product and policy year", "Tingkat surrender dan lapse per produk dan tahun polis"),
             L("FWD's redemptions fell faster than the industry's.", "Penebusan FWD turun lebih cepat dari industri.")],
            [L("How exposed is capital to bond prices?", "Seberapa besar modal terpapar harga obligasi?"),
             L("Bond holdings by duration and accounting class", "Kepemilikan obligasi per durasi dan klasifikasi akuntansi"),
             L(f"Other comprehensive income was {bn(f('oci_bn', N26))} and the capital needed for market risk rose from {bn(f('market_risk_bn', N25))} to {bn(f('market_risk_bn', N26))}.",
               f"Pendapatan komprehensif lain {bn(f('oci_bn', N26))} dan kebutuhan modal risiko pasar naik dari {bn(f('market_risk_bn', N25))} ke {bn(f('market_risk_bn', N26))}.")],
            [L("Where can costs go next?", "Sampai mana biaya bisa ditekan?"),
             L("Expenses by function and cost per policy", "Biaya per fungsi dan biaya per polis"),
             L(f"Rupiah cost was flat in 2026. In Jan–Oct 2026, costs were {pct(FX['fwd_cost_pct_jan_oct_2026'])} of premium, against {pct(ind_cost)} for the industry.",
               f"Biaya rupiah datar di 2026. Di Jan–Okt 2026, biaya {pct(FX['fwd_cost_pct_jan_oct_2026'])} dari premi, industri {pct(ind_cost)}.")]]
    table(s, 0.6, 1.6, [3.4, 4.2, 4.5], rows, "Next steps table", size=11, row_h=0.64)

    # 12. data checks
    s = slide_with_title(L("What I checked before using the numbers", "Apa saja yang saya cek sebelum memakai angkanya"),
                         L("Own checks on the files listed in the README.", "Pengecekan sendiri atas file yang tercantum di README."))
    d24 = AU.loc["profit_before_tax"]
    mf_drop = item("mutual_funds", 2023, 12, "audited") - item("mutual_funds", 2024, 12, "audited")
    eq_up = item("equities", 2024, 12, "audited") - item("equities", 2023, 12, "audited")
    rows = [[L("Check", "Cek"), L("What I found", "Temuan"), L("How I handled it", "Penanganan")],
            [L("Extraction from PDF", "Ekstraksi dari PDF"),
             L(f"{len(EXTRACT_ITEMS)} line items per report, tested against {len(CHECKS) + 1} accounting identities (totals, balance sheet, RBC). Largest gap Rp{MAX_GAP:.0f} million. The Sep 2026 report uses commas as thousands separators.",
               f"{len(EXTRACT_ITEMS)} pos per laporan, diuji dengan {len(CHECKS) + 1} identitas akuntansi (total, neraca, RBC). Selisih terbesar Rp{MAX_GAP:.0f} juta. Laporan Sep 2026 memakai koma sebagai pemisah ribuan."),
             L("The script stops with an error if any item is missing or any check fails.", "Script berhenti dengan error kalau ada pos yang hilang atau cek yang gagal.")],
            [L("FWD 2024: unaudited vs audited", "FWD 2024: sebelum vs sesudah audit"),
             L(f"Loss before tax grew from {bn(abs(d24.unaudited) / 1e3)} to {bn(abs(d24.audited) / 1e3)} after audit, mostly {bn(AU.at['opex_other', 'change'] / 1e3)} of extra other operating expense.",
               f"Rugi sebelum pajak naik dari {bn(abs(d24.unaudited) / 1e3)} ke {bn(abs(d24.audited) / 1e3)} setelah audit, sebagian besar dari tambahan beban usaha lainnya {bn(AU.at['opex_other', 'change'] / 1e3)}."),
             L("Used audited figures for 2023 and 2024. 2025 and 2026 are treated as provisional.",
               "Pakai angka audit untuk 2023 dan 2024. Angka 2025 dan 2026 dianggap sementara.")],
            [L("Unit-link lines", "Pos unit-link"),
             L(f"Each month in 2026, the balance-sheet reserve change matched the reserve charge plus asset value change within Rp{FX['offset_max_gap_bn']:.0f} bn. Investment result and asset value change moved together in 2026 (correlation {num(FX['offset_corr'], 2)}).",
               f"Setiap bulan di 2026, perubahan cadangan di neraca sama dengan beban cadangan ditambah perubahan nilai aset, selisih paling besar Rp{FX['offset_max_gap_bn']:.0f} miliar. Hasil investasi dan perubahan nilai aset bergerak bersama di 2026 (korelasi {num(FX['offset_corr'], 2)})."),
             L("Redemptions, investment result and asset value change are one item in the profit bridge.", "Penebusan, hasil investasi, dan perubahan nilai aset digabung jadi satu pos di analisis perubahan laba.")],
            [L("Equity roll-forward", "Rekonsiliasi ekuitas"),
             L(f"Jan–Oct 2026: each month, the change in equity equals comprehensive income. Nov 2026: equity rose {bn(FX['nov_equity_gap_bn'])} more, booked in retained earnings.",
               f"Jan–Okt 2026: setiap bulan, perubahan ekuitas sama dengan laba komprehensif. Nov 2026: ekuitas naik {bn(FX['nov_equity_gap_bn'])} lebih besar, dicatat di saldo laba."),
             L("Kept as reported. Flagged on slides 9 and 11 as a question for internal data.", "Dipakai sesuai laporan. Ditandai di slide 9 dan 11 sebagai pertanyaan untuk data internal.")],
            [L("FWD 2025 annual report", "Laporan tahunan FWD 2025"),
             L("Uses the new standard PSAK 117 (insurance service result, CSM), so it cannot be compared with earlier years.",
               "Memakai standar baru PSAK 117 (hasil jasa asuransi, CSM), jadi tidak bisa dibandingkan dengan tahun sebelumnya."),
             L("Used the December 2025 monthly report, which keeps the old format.", "Pakai laporan bulanan Desember 2025 yang formatnya masih lama.")],
            [L("FWD 2024 investment mix", "Komposisi investasi FWD 2024"),
             L(f"Mutual funds fell {tn(mf_drop)} and shares rose {tn(eq_up)} in one year, likely a reclassification.",
               f"Reksa dana turun {tn(mf_drop)} dan saham naik {tn(eq_up)} dalam setahun, kemungkinan reklasifikasi."),
             L("Compared the investment mix from 2024 onwards only.", "Komposisi investasi hanya dibandingkan mulai 2024.")],
            [L("OJK industry data", "Data industri OJK"),
             L("The Excel files stop at Jul 2025, when OJK moved its statistics to the Portal Data. Dec 2024 and Jul 2025 match exactly. Dec 2023 on the portal is about 1% higher than the Excel file, a later revision.",
               "File Excel berhenti di Jul 2025, saat OJK memindahkan statistiknya ke Portal Data. Des 2024 dan Jul 2025 sama persis. Des 2023 di portal sekitar 1% lebih tinggi dari file Excel, hasil revisi."),
             L("Portal Data for 2023 and after Jul 2025, Excel for 2024 to Jul 2025. Conventional life insurers only.",
               "Portal Data untuk 2023 dan setelah Jul 2025, Excel untuk 2024 sampai Jul 2025. Hanya asuransi jiwa konvensional.")],
            [L("AAJI figures from news", "Angka AAJI dari berita"),
             L("Two articles give different 2025 numbers for bancassurance and alternative channels.",
               "Dua artikel memberi angka 2025 yang berbeda untuk bancassurance dan kanal alternatif."),
             L("Used the numbers that add up to the reported total of Rp181.27 tn.", "Pakai angka yang jumlahnya sama dengan total yang dilaporkan, Rp181,27 triliun.")]]
    table(s, 0.6, 1.45, [2.4, 5.9, 3.8], rows, "Checks table", size=10, row_h=0.56)

    out = "brief.pptx" if lang == "en" else "brief.id.pptx"
    prs.save(out)
    print("saved", out + ",", len(prs.slides), "slides")


if __name__ == "__main__":
    build("en")
    build("id")
