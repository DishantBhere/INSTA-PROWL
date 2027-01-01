"""INSTA PROWL workbook: a bento-style Dashboard and a Posts table."""
import base64
from io import BytesIO
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU as px
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

WHITE, VOLT, RED, GUN, BLACK = "F4F6F8", "FAFF00", "FF3D2E", "202835", "0A0B0F"
MIST, GREY = "E4E8ED", "8A94A6"
HEAD = "Impact"
KPI = '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0'
LOGO = Path(__file__).resolve().parents[2] / "assets" / "logo.png"
KINDS = {"video": "Reel", "image": "Photo", "carousel": "Carousel"}
# Instagram icon from Font Awesome Free 6.5.2 (CC BY 4.0)
IG_ICON = (
    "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"
    "IQAAAABJRU5ErkJggg=="
)
TAGS = {"Reel": (VOLT, BLACK), "Photo": (RED, BLACK), "Carousel": (GUN, WHITE)}


def solid(color):
    return PatternFill("solid", fgColor=color)


def put(ws, ref, value=None, size=10, color=BLACK, fill=None, font="Arial", bold=False,
        h="left", v="center", fmt=None, wrap=False):
    if fill:
        for row in (ws[ref] if ":" in ref else ((ws[ref],),)):
            for c in row:
                c.fill = solid(fill)
    first = ws[ref.split(":")[0]]
    if ":" in ref:
        ws.merge_cells(ref)
    first.value = value
    first.font = Font(font, size, bold=bold, color=color)
    first.alignment = Alignment(h, v, wrap_text=wrap, indent=1 if h == "left" else 0)
    if fmt:
        first.number_format = fmt
    return first


def canvas(ws, widths, rows, cols):
    ws.sheet_view.showGridLines = False
    for letter, width in widths.items():
        ws.column_dimensions[letter].width = width
    for row in ws.iter_rows(max_row=rows, max_col=cols):
        for c in row:
            c.fill = solid(BLACK)


def heights(ws, values):
    for row, height in values.items():
        ws.row_dimensions[row].height = height


def picture(ws, source, col, row, width, height, x=0, y=0):
    """Image with a fixed pixel size, x and y pixels inside the cell (col and row start at 0)."""
    img = Image(source)
    img.anchor = OneCellAnchor(_from=AnchorMarker(col=col, colOff=px(x), row=row, rowOff=px(y)),
                               ext=XDRPositiveSize2D(px(width), px(height)))
    ws.add_image(img)


def bar(ws, rng, color):
    ws.conditional_formatting.add(rng, DataBarRule(start_type="num", start_value=0, end_type="max", color=color))


def posts_sheet(wb, df):
    """One card per post, with space between cards."""
    ws = wb.create_sheet("Posts")
    ws.sheet_properties.tabColor = RED
    canvas(ws, dict(zip("ABCDEFGHIJKL", (3, 13, 2, 18, 18, 18, 18, 2, 15, 15, 15, 3))), len(df) * 4 + 30, 30)
    heights(ws, {1: 12, 2: 60, 3: 32, 4: 14})  # same 92 pt banner as the Dashboard
    put(ws, "B2:K2", "EVERY POST, NEWEST FIRST", 30, BLACK, VOLT, HEAD, v="bottom")
    put(ws, "B3:K3", f"{len(df)} posts. Likes, comments and views for each one.", 11, BLACK, VOLT, v="top")
    if LOGO.exists():
        # banner is 122 px high; J and K are about 110 px each, so the cat ends at column K
        picture(ws, str(LOGO), 9, 1, 122, 122, x=98)
    for i, r in enumerate(df.to_dict("records")):
        top = 5 + i * 4
        mid, low = top + 1, top + 2
        heights(ws, {top: 30, mid: 44, low: 30, top + 3: 12})
        kind = KINDS.get(r["type"], "Carousel")
        back, front = TAGS[kind]
        put(ws, f"B{top}:B{low}", f"{i + 1:02d}\n{kind.upper()}", 18, front, back, HEAD, h="center", wrap=True)
        caption = " ".join(r["caption"].split()) or "No caption"
        put(ws, f"D{top}:G{mid}", caption[:200] + ("…" if len(caption) > 200 else ""), 11, BLACK, WHITE,
            v="center", wrap=True).data_type = "s"
        tags = "  ".join("#" + t for t in str(r["hashtags"]).split(", ")[:3] if t)
        put(ws, f"D{low}:G{low}", f"{r['posted']:%d %b %Y, %I:%M %p}     {tags}", 9, "5B6577", WHITE).data_type = "s"
        for col, label, key, color in (("I", "Likes", "likes", RED), ("J", "Comments", "comments", BLACK),
                                       ("K", "Views", "views", BLACK)):
            value = int(r[key]) if pd.notna(r[key]) else "-"
            put(ws, f"{col}{top}", label, 10, "5B6577", WHITE, bold=True, h="center", v="bottom")
            put(ws, f"{col}{mid}", value, 24, color, WHITE, HEAD, h="center", fmt=KPI)
        link = put(ws, f"I{low}:K{low}", "Open on Instagram ↗", 10, VOLT, GUN, bold=True, h="center")
        link.hyperlink = r["link"]
    ws.freeze_panes = "A5"
    ws.print_area = f"A1:L{len(df) * 4 + 5}"


def card(chart, title, anchor, ws):
    """White chart card."""
    chart.title, chart.width, chart.height = title, 13.4, 7.2
    chart.roundedCorners, chart.title.overlay = False, False
    box = GraphicalProperties(solidFill=WHITE)
    box.line.noFill = True
    chart.graphical_properties = box
    chart.plot_area.graphicalProperties = GraphicalProperties(solidFill=WHITE)
    chart.visible_cells_only = False
    ws.add_chart(chart, anchor)


def bars(ws, source, title, col, last, anchor, color):
    ch = BarChart()
    ch.add_data(Reference(source, min_col=col, min_row=1, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(source, min_col=22, min_row=2, max_row=last))
    s = ch.series[0]
    s.graphicalProperties.solidFill = color
    s.graphicalProperties.line.solidFill = GUN if color == VOLT else color
    ch.legend, ch.gapWidth = None, 45
    ch.x_axis.delete = ch.y_axis.delete = False
    ch.y_axis.number_format = KPI
    ch.y_axis.majorGridlines = None
    card(ch, title, anchor, ws)


def to_excel(df, user, profile=None):
    profile = profile or {}
    df = df.reset_index(drop=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_properties.tabColor = VOLT
    widths = {x: 11.5 for x in "BCDFGHJKLNOP"}
    widths.update({x: 2 for x in "AEIMQ"})
    canvas(ws, widths, 90, 40)
    posts_sheet(wb, df)
    end_row = len(df) * 4 + 4
    rng = lambda c: f"Posts!{c}5:{c}{end_row}"
    last = len(df) + 1
    heights(ws, {1: 10, 2: 26, 3: 44, 4: 22, 5: 10, 6: 24, 7: 46, 8: 20, 9: 10, 10: 24, 11: 46, 12: 20,
                 13: 26, 14: 30, 15: 30, 16: 30, 17: 30, 18: 30, 19: 26, 20: 30, 21: 22, 28: 30})

    # hero
    put(ws, "B2:L2", "INSTA PROWL REPORT", 11, BLACK, VOLT, HEAD, v="bottom")
    put(ws, "B3:L3", f"@{user}".upper(), 36, BLACK, VOLT, HEAD)
    put(ws, "B4:L4", f"Latest {len(df)} posts, exported {pd.Timestamp.now(tz='Asia/Kolkata'):%d %b %Y, %I:%M %p} IST",
        10, BLACK, VOLT, v="top")
    if LOGO.exists():
        # rows 2-4 are 122 px high; columns are about 85 px wide, so the cat ends at column L
        picture(ws, str(LOGO), 10, 1, 122, 122, x=48)
    profile_url = f"https://www.instagram.com/{user}/"
    put(ws, "N2:P3", "", fill=WHITE)
    picture(ws, BytesIO(base64.b64decode(IG_ICON)), 14, 1, 56, 64, x=14, y=15)
    put(ws, "N4:P4", "Open profile ↗", 11, VOLT, GUN, bold=True, h="center").hyperlink = profile_url

    # KPI tiles
    followers = profile.get("followers")
    tiles = [("B", 6, "Followers", followers or "-", "account size", KPI, WHITE, BLACK),
             ("F", 6, "Total posts", profile.get("posts") or "-", "all time", KPI, GUN, WHITE),
             ("J", 6, "Likes", f"=SUM({rng('I')})", f"last {len(df)} posts", KPI, RED, BLACK),
             ("N", 6, "Comments", f"=SUM({rng('J')})", f"last {len(df)} posts", KPI, GUN, WHITE),
             ("B", 10, "Video views", f"=SUM({rng('K')})", f'=COUNT({rng("K")})&" videos counted"', KPI, GUN, VOLT),
             ("F", 10, "Engagement", f"=(SUM({rng('I')})+SUM({rng('J')}))/{len(df)}/{followers}" if followers else "-",
              "per post, of followers", "0.00%", VOLT, BLACK),
             ("J", 10, "Average likes", f"=AVERAGE({rng('I')})", "per post", KPI, WHITE, BLACK),
             ("N", 10, "Average comments", f"=AVERAGE({rng('J')})", "per post", KPI, GUN, WHITE)]
    for col, row, label, value, note, fmt, back, front in tiles:
        end = chr(ord(col) + 2)
        put(ws, f"{col}{row}:{end}{row}", label, 10, front, back, bold=True, v="bottom")
        put(ws, f"{col}{row + 1}:{end}{row + 1}", value, 34, front, back, HEAD, fmt=fmt)
        put(ws, f"{col}{row + 2}:{end}{row + 2}", note, 9, front, back, v="top")

    # spotlight: the most liked post
    order = df["likes"].fillna(0).sort_values(ascending=False, kind="stable").index
    best = df.loc[order[0]]
    put(ws, "B14:P14", "BEST POST", 18, VOLT, font=HEAD, v="bottom")
    text = " ".join(best["caption"].split()) or "No caption"
    put(ws, "B15:L17", text[:260] + ("…" if len(text) > 260 else ""), 13, BLACK, RED, bold=True, wrap=True).data_type = "s"
    put(ws, "B18:L18", f"{KINDS.get(best['type'], 'Carousel')} posted {best['posted']:%d %b %Y}. Open on Instagram ↗",
        10, BLACK, RED, v="top").hyperlink = best["link"]
    put(ws, "N15:P17", f"=MAX({rng('I')})", 40, BLACK, VOLT, HEAD, h="center", v="bottom", fmt=KPI)
    put(ws, "N18:P18", "likes", 11, BLACK, VOLT, bold=True, h="center", v="top")

    # leaderboard
    put(ws, "B20:P20", "TOP 5 BY LIKES", 18, VOLT, font=HEAD, v="bottom")
    cols = [("B", "B", "Rank"), ("C", "C", "Type"), ("D", "J", "Caption"), ("K", "L", "Likes"),
            ("M", "N", "Comments"), ("O", "O", "Views"), ("P", "P", "Date")]
    for a, b, head in cols:
        put(ws, f"{a}21:{b}21", head, 10, GREY, BLACK, bold=True, h="center")
    for k, idx in enumerate(order[:5], 1):
        n, top = 21 + k, 5 + idx * 4
        ws.row_dimensions[n].height = 58
        r = df.loc[idx]
        caption = " ".join(r["caption"].split()) or "No caption"
        values = (k, KINDS.get(r["type"], "Carousel"), caption[:110] + ("…" if len(caption) > 110 else ""),
                  f"=Posts!I{top + 1}", f"=Posts!J{top + 1}", f"=Posts!K{top + 1}", r["posted"].to_pydatetime())
        for (a, b, head), value in zip(cols, values):
            put(ws, f"{a}{n}:{b}{n}", value, 10, BLACK, WHITE, wrap=True, h="left" if a == "D" else "center",
                fmt="dd mmm" if a == "P" else "#,##0")
        ws[f"D{n}"].data_type = "s"
        ws[f"B{n}"].fill, ws[f"B{n}"].font = solid(VOLT), Font(HEAD, 18, color=BLACK)
        gap = Side("thick", color=BLACK)
        for row in ws[f"B{n}:P{n}"]:
            for c in row:
                c.border = Border(top=gap, bottom=gap)
    bar(ws, "K22:K26", "E3E800")

    # charts
    put(ws, "B28:P28", "TRENDS BY POST NUMBER (1 = NEWEST)", 18, VOLT, font=HEAD, v="bottom")
    for row, name in enumerate(("Post", "Likes", "Comments", "Video views")):
        ws.cell(1, 22 + row, name)
    for i in range(len(df)):
        src = 5 + i * 4 + 1
        ws.cell(i + 2, 22, i + 1)
        for col, letter in zip((23, 24, 25), "IJK"):
            ws.cell(i + 2, col, f"=Posts!{letter}{src}")
    bars(ws, ws, "Likes", 23, last, "B30", RED)
    bars(ws, ws, "Comments", 24, last, "J30", GUN)
    bars(ws, ws, "Video views", 25, last, "B45", VOLT)
    mix = df["type"].map(KINDS).fillna("Carousel").value_counts()
    for i, (name, count) in enumerate([("Type", "Posts"), *mix.items()], 1):
        put(ws, f"S{i}", name, color="FFFFFF")
        put(ws, f"T{i}", count if i == 1 else int(count), color="FFFFFF")
    donut = DoughnutChart(holeSize=60)
    donut.add_data(Reference(ws, min_col=20, min_row=1, max_row=len(mix) + 1), titles_from_data=True)
    donut.set_categories(Reference(ws, min_col=19, min_row=2, max_row=len(mix) + 1))
    for i, name in enumerate(mix.index):
        dot = DataPoint(idx=i)
        dot.graphicalProperties.solidFill = TAGS[name][0]
        donut.series[0].dPt.append(dot)
    donut.dataLabels = DataLabelList()
    donut.dataLabels.showPercent = True
    for flag in ("showVal", "showCatName", "showSerName", "showLegendKey"):
        setattr(donut.dataLabels, flag, False)
    donut.legend.position = "b"
    card(donut, "Content mix", "J45", ws)

    for letter in "STUVWXY":
        ws.column_dimensions[letter].hidden = True
    ws.print_area = "A1:Q61"
    for sheet in wb:
        sheet.page_setup.orientation, sheet.page_setup.fitToHeight = "landscape", 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
    out = BytesIO()
    wb.save(out)
    return out.getvalue()