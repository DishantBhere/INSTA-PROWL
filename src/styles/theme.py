"""Overrides for ui.py: fixed nav anchors, synced dashboard, chart animations, footer."""
from datetime import datetime, timedelta, timezone

import altair as alt
import streamlit as st

from src.components import ui

# Edit these
EMAIL = "bheredishant3@gmail.com"
UPDATED = "1 January 2027"

CSS = r"""<style>
.anchor {scroll-margin-top:120px; height:1px}
.stApp [class*="st-key-box_"] [data-testid="stVegaLiteChart"] {animation:fade .7s ease backwards}
.stApp .st-key-box_tags {background:var(--paper)}
@keyframes fade {from {opacity:0; transform:translateY(12px)}}
.foot {width:100vw; margin-left:calc(50% - 50vw); margin-top:60px; padding:40px 5vw 30px; background:var(--orange); border-top:4px solid var(--ink)}
.meta {display:flex; justify-content:space-between; gap:12px; flex-wrap:wrap; font-weight:800}
.note {max-width:620px; margin:30px auto 0; padding:26px 30px 50px; background:var(--ink); border-radius:12px; rotate:-2deg}
.stApp .site .note p {color:var(--paper); font-size:1.35rem; margin:0; padding:12px 0; border-bottom:2px solid #FFF3CC33}
.tiles {display:flex; justify-content:center; margin-top:-28px; position:relative}
.site .tiles a {display:grid; place-items:center; width:clamp(68px,12vw,130px); aspect-ratio:1; color:var(--paper); background:var(--orange); border:5px solid var(--paper); border-radius:26px; rotate:-7deg; transition:translate .25s,rotate .25s}
.site .tiles a:nth-child(even) {rotate:6deg}
.site .tiles a:hover {translate:0 -14px; rotate:0deg}
.tiles .ico {width:52%; height:52%}
.stApp:has(.stats) .howwrap {display:none}
.how {display:grid; grid-template-columns:repeat(3,1fr); gap:24px}
.how .box b {display:inline-block; font-size:1.6rem; background:var(--paper); border:3px solid var(--ink); border-radius:14px; padding:4px 14px; rotate:-6deg; transition:rotate .25s}
.how .box:hover b {rotate:6deg}
.stApp .how h3 {margin-top:16px}
.stApp .how p {margin:8px 0 0}
.how .box {animation:pop .5s backwards}
.how .box:nth-child(2) {animation-delay:.15s}
.how .box:nth-child(3) {animation-delay:.3s}
@media (max-width:800px) {.how {grid-template-columns:1fr}}
html,body,.stApp,[data-testid="stAppViewContainer"],[data-testid="stMain"],section.main {overflow-x:hidden!important}
.stApp .block-container,.stApp [data-testid="stMainBlockContainer"] {padding-bottom:0!important}
.stApp .foot {margin-bottom:0; background:#E4590C}
.stApp .site .tiles a {background:#E4590C}
.note {animation:sway 6s ease-in-out infinite}
.stApp .site .note p {animation:slide .7s backwards}
.stApp .site .note p:nth-child(2) {animation-delay:.15s}
.stApp .site .note p:nth-child(3) {animation-delay:.3s}
.stApp .site .note p:nth-child(4) {animation-delay:.45s}
.site .tiles a {animation:float 3s ease-in-out infinite}
.site .tiles a:nth-child(2) {animation-delay:.3s}
.site .tiles a:nth-child(3) {animation-delay:.6s}
.site .tiles a:nth-child(4) {animation-delay:.9s}
@keyframes sway {50% {transform:rotate(1.5deg)}}
@keyframes float {50% {transform:translateY(-10px)}}
@keyframes slide {from {opacity:0; transform:translateX(-30px)}}
@keyframes bob {50% {transform:translateY(5px)}}
.stApp [data-testid="stHorizontalBlock"]:has(.stDownloadButton) {display:grid; grid-template-columns:repeat(auto-fit,minmax(260px,1fr)); gap:18px}
.stApp [data-testid="stHorizontalBlock"]:has(.stDownloadButton) > div {width:100%!important; min-width:0!important}
.stApp [data-testid="stHorizontalBlock"]:has(.stDownloadButton) > div:not(:has(.stDownloadButton)) {display:none}
.stApp [data-testid="stHorizontalBlock"]:has(.stDownloadButton) [data-testid="stElementContainer"],.stApp [data-testid="stHorizontalBlock"]:has(.stDownloadButton) .stDownloadButton,.stApp [data-testid="stHorizontalBlock"]:has(.stDownloadButton) .stDownloadButton > div,.stApp [data-testid="stHorizontalBlock"]:has(.stDownloadButton) .stDownloadButton button {width:100%!important}
.stApp .stDownloadButton button {display:flex; flex-direction:column; align-items:flex-start; justify-content:center; gap:6px; min-height:110px; padding:20px; background:var(--green); border:3px solid var(--ink); border-radius:22px; box-shadow:6px 6px 0 var(--ink)}
.stApp [data-testid="stHorizontalBlock"]:has(.stDownloadButton) > div:nth-child(2) button {background:var(--violet)}
.stApp .stDownloadButton button p {color:var(--ink); font-size:1.6rem; font-weight:800}
.stApp .stDownloadButton button::after {content:"Spreadsheet (.xlsx)"; color:var(--ink); font-family:'Bricolage Grotesque',sans-serif; font-size:1rem}
.stApp [data-testid="stHorizontalBlock"]:has(.stDownloadButton) > div:nth-child(2) button::after {content:"SQLite file (.db)"}
.stApp .stDownloadButton button:hover {background:var(--green); border-color:var(--ink); translate:0 -6px; rotate:0deg; box-shadow:9px 12px 0 var(--ink)}
.stApp [data-testid="stHorizontalBlock"]:has(.stDownloadButton) > div:nth-child(2) button:hover {background:var(--violet)}
html,.stApp,.stApp [data-testid="stAppViewContainer"],.stApp [data-testid="stMain"] {scrollbar-width:none!important}
html::-webkit-scrollbar,.stApp::-webkit-scrollbar,.stApp [data-testid="stAppViewContainer"]::-webkit-scrollbar,.stApp [data-testid="stMain"]::-webkit-scrollbar {display:none!important; width:0!important}
.stApp .stDownloadButton button {position:relative; padding-right:88px!important}
.stApp .stDownloadButton button::before {content:""; position:absolute; right:24px; top:50%; translate:0 -50%; width:48px; height:48px; background:var(--ink); -webkit-mask:url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%2024%2024%27%20fill%3D%27none%27%20stroke%3D%27black%27%20stroke-width%3D%272%27%20stroke-linecap%3D%27round%27%20stroke-linejoin%3D%27round%27%3E%3Cpath%20d%3D%27M12%203v11M8%2010.5l4%204%204-4M4%2016v4h16v-4%27/%3E%3C/svg%3E") center/contain no-repeat; mask:url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%2024%2024%27%20fill%3D%27none%27%20stroke%3D%27black%27%20stroke-width%3D%272%27%20stroke-linecap%3D%27round%27%20stroke-linejoin%3D%27round%27%3E%3Cpath%20d%3D%27M12%203v11M8%2010.5l4%204%204-4M4%2016v4h16v-4%27/%3E%3C/svg%3E") center/contain no-repeat}
</style>"""


def apply():
    if getattr(ui, "_themed", False):  # Streamlit reruns: patch only once
        return
    nav = ui.nav

    def fixed_nav():
        html = nav()
        for n in ("overview", "graphs", "posts", "export"):
            html = html.replace(f"href='#{n}'", f"href='#sec-{n}'")
        return html

    ui.nav = fixed_nav
    ui.heading = lambda name: (f"<div class='site'><div class='anchor' id='sec-{name.lower()}'></div>"
                               f"<h2>{name}</h2></div>")
    ui.charts = charts
    # one single <style> block: a second one gets printed on the page as text
    ui.CSS = ui.CSS.replace("</style>", "") + CSS.replace("<style>", "")
    ui._themed = True


def _styled(chart, headline):
    font = "Bricolage Grotesque"
    return (chart.properties(height=280, background="transparent",
                             title=alt.TitleParams(headline, anchor="start", fontSize=14, fontWeight="normal",
                                                   color=ui.NAVY, offset=14))
            .configure(font=font)
            .configure_view(strokeWidth=0)
            .configure_axis(labelColor=ui.INK, titleColor=ui.INK, gridColor=ui.INK, gridOpacity=.08,
                            domain=False, ticks=False, labelPadding=8, labelFont=font, titleFont=font)
            .configure_legend(labelColor=ui.INK, orient="bottom", labelFont=font, symbolType="circle"))


def _short(n):
    for div, unit in ((1e6, "M"), (1e3, "K")):
        if n >= div:
            return f"{n / div:.1f}{unit}"
    return f"{n:.0f}"


def charts(df):
    data = df.sort_values("posted").assign(day=lambda d: d["posted"].dt.strftime("%d %b %H:%M"))
    x = alt.X("day:N", sort=None, title=None,
              axis=alt.Axis(labelAngle=-45, labelExpr="slice(datum.label, 0, 6)"))
    tip = ["day", "type", alt.Tooltip("likes:Q", format=","), alt.Tooltip("comments:Q", format=",")]
    y = lambda col: alt.Y(f"{col}:Q", title=None, axis=alt.Axis(format="~s", tickCount=5))
    base = alt.Chart(data)

    def average(col):
        return base.mark_rule(color=ui.INK, strokeDash=[6, 4], strokeWidth=2).encode(y=f"mean({col}):Q")

    likes = base.mark_line(color=ui.PINK, strokeWidth=3,
                           point={"color": ui.PINK, "size": 70, "filled": True}
                           ).encode(x=x, y=y("likes"), tooltip=tip)
    best = data.loc[data["likes"].idxmax()]
    likes_head = f"Best: {_short(best['likes'])} on {best['day'][:6]}. Dashed line = average {_short(data['likes'].mean())}"

    mix = data["type"].value_counts().rename_axis("type").reset_index(name="count")
    mix["label"] = mix.apply(lambda r: f"{r['type']} {r['count']}", axis=1)
    donut = alt.Chart(mix).mark_arc(innerRadius=70, outerRadius=105).encode(
        theta="count:Q", tooltip=["type", "count"],
        color=alt.Color("label:N", title=None,
                        scale=alt.Scale(domain=list(mix["label"]),
                                        range=[{"video": ui.VIOLET, "image": ui.ORANGE}.get(t, ui.GREEN)
                                               for t in mix["type"]])))
    top = mix.iloc[0]
    mix_head = f"{top['count'] / len(data):.0%} of posts are {top['type']}"

    bars = base.mark_bar(cornerRadiusEnd=5).encode(
        x=x, y=y("comments"), tooltip=tip,
        color=alt.condition(f"datum.comments == {int(data['comments'].max())}",
                            alt.value(ui.NAVY), alt.value(ui.GREEN)))
    most = data.loc[data["comments"].idxmax()]
    bar_head = f"Most: {_short(most['comments'])} on {most['day'][:6]}. Typical post: {_short(data['comments'].median())}"

    videos = data[(data["views"] > 0) & (data["likes"] > 0)]
    log = lambda col, name, kind: kind(f"{col}:Q", title=f"{name} (log scale)",
                                       scale=alt.Scale(type="log"), axis=alt.Axis(format="~s", tickCount=4))
    scatter = alt.Chart(videos).mark_circle(color=ui.VIOLET, size=160, opacity=.85).encode(
        x=log("views", "Views", alt.X), y=log("likes", "Likes", alt.Y), tooltip=tip + ["views"])
    rate = (videos["likes"] / videos["views"]).median()
    scatter_head = f"Typically {rate:.1%} of viewers like a video" if len(videos) else "No video view data"

    return [_styled(likes + average("likes"), likes_head), _styled(donut, mix_head),
            _styled(bars + average("comments"), bar_head), _styled(scatter, scatter_head)]


def footer():
    _steps()
    now = datetime.now(timezone(timedelta(hours=5, minutes=30)))
    links = (("Email", f"https://mail.google.com/mail/?view=cm&fs=1&to={EMAIL}", "solid/envelope"), ("LinkedIn", ui.LINKEDIN_URL, "brands/linkedin-in"),
             ("GitHub", ui.GITHUB_URL, "brands/github"),
             ("Portfolio", "https://dishantbhere.vercel.app", "solid/globe"))
    base = ui.ICONS.replace("brands/", "")
    tiles = "".join(f"<a href='{u}' target='_blank' rel='noopener' title='{t}' aria-label='{t}'>"
                    f"<i class='ico' style='--icon:url({base}{i}.svg)'></i></a>" for t, u, i in links)
    lines = ("Thanks for stopping by.", "INSTA PROWL turns a public profile into clear numbers.",
             "Found a bug or have an idea?", "Say hello using the links below.")
    note = "".join(f"<p>{s}</p>" for s in lines)
    st.markdown(f"<div class='site foot'><div class='meta'><span>Last updated: {UPDATED}</span>"
                f"<span>Mumbai, {now:%I:%M %p}</span></div><div class='note'>{note}</div>"
                f"<div class='tiles'>{tiles}</div></div>", unsafe_allow_html=True)


def how_it_works():
    pass  # kept so an existing call in app.py still works


def _steps():
    steps = (("01", "Enter username", "Enter a public Instagram username.", ui.PINK),
             ("02", "Analyze profile", "Analyze available public profile data.", ui.GREEN),
             ("03", "Explore insights", "View graphs, post performance and export reports.", ui.VIOLET))
    cards = "".join(f"<div class='box' style='--c:{c}'><b>{n}</b><h3>{t}</h3><p>{d}</p></div>"
                    for n, t, d, c in steps)
    st.markdown(f"<div class='site howwrap'><h2>How it works</h2><div class='how'>{cards}</div></div>",
                unsafe_allow_html=True)