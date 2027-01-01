"""INSTA PROWL look: palette, CSS, HTML blocks and charts."""
import base64
from html import escape
from pathlib import Path
import altair as alt
import pandas as pd

INK, NAVY, PAPER, POOL = "#23141F", "#1E477A", "#FFF3CC", "#AADDE8"
ORANGE, PINK, GREEN, VIOLET = "#FF731F", "#F0507A", "#2BAE85", "#8B6CF0"
LOGO = str(Path(__file__).resolve().parents[2] / "assets" / "logo.png")

CSS = """<style>
@import url('https://fonts.googleapis.com/css2?family=Bricolage+Grotesque:opsz,wght@12..96,500;12..96,800&display=swap');
:root {--ink:#23141F; --navy:#1E477A; --paper:#FFF3CC; --pool:#AADDE8; --orange:#FF731F; --pink:#F0507A; --green:#2BAE85; --violet:#8B6CF0}
header[data-testid="stHeader"],[data-testid="stToolbar"],[data-testid="stDecoration"],footer,[data-testid="stSidebar"],[data-testid="collapsedControl"] {display:none!important}
html {scroll-behavior:smooth}
.stApp {background:var(--pool); color:var(--ink); overflow-x:hidden}
.block-container {max-width:1240px; padding:68px 20px 60px}
.stApp h1,.stApp h2,.stApp h3,.stApp p,.stApp label,.stApp input,.site {font-family:'Bricolage Grotesque',sans-serif; color:var(--ink)}
.st-key-hero {width:100vw!important; max-width:100vw!important; margin-left:calc(50% - 50vw); background:var(--orange); border-bottom:4px solid var(--ink); padding:56px 5vw}
.stApp .site h1 {font-size:clamp(2.4rem,6vw,4.8rem); line-height:1; max-width:14ch; padding:0; margin-bottom:14px}
.st-key-hero [data-testid="stForm"] {max-width:640px; padding:0; border:0}
.stTextInput div[data-baseweb="input"] {background:var(--paper); border:3px solid var(--ink); border-radius:14px; min-height:54px}
.stTextInput div[data-baseweb="base-input"],.stTextInput input {background:var(--paper); color:var(--ink); caret-color:var(--ink)}
[data-testid="InputInstructions"] {display:none}
.stFormSubmitButton button,.stDownloadButton button {min-height:54px; width:100%; background:var(--navy); border:3px solid var(--ink); border-radius:14px; box-shadow:4px 4px 0 var(--ink)}
.stFormSubmitButton button p,.stDownloadButton button p {color:var(--paper); font-weight:800}
.stFormSubmitButton button:hover,.stDownloadButton button:hover {background:var(--ink); border-color:var(--ink)}
.stFormSubmitButton button:active,.stDownloadButton button:active {transform:translate(4px,4px); box-shadow:none}
.stApp .site h2 {font-size:2rem; padding:28px 0 6px; scroll-margin-top:120px}
.stats {display:grid; grid-template-columns:repeat(3,1fr); gap:18px}
.box {background:var(--c,#FFF3CC); border:3px solid var(--ink); border-radius:22px; box-shadow:6px 6px 0 var(--ink); padding:20px; min-width:0}
.box strong {display:block; font-size:clamp(2rem,4.5vw,3.6rem); line-height:1.1}
[class*="st-key-box_"] {background:var(--paper); border:3px solid var(--ink); border-radius:22px; box-shadow:6px 6px 0 var(--ink); padding:20px}
.stApp .site h3 {padding:0; font-size:1.25rem}
.tag {display:inline-block; border:2px solid var(--ink); border-radius:30px; padding:4px 12px; margin:4px; background:var(--pool)}
.feed {display:grid; grid-template-columns:repeat(3,1fr); gap:18px}
.feed p {margin:10px 0; overflow-wrap:anywhere; display:-webkit-box; -webkit-line-clamp:3; -webkit-box-orient:vertical; overflow:hidden}
.dot {display:inline-block; padding:2px 10px; border-radius:20px; border:2px solid var(--ink); margin:0 4px 4px 0; font-size:.9rem}
.box a {color:var(--navy); font-weight:800}
[data-testid="stSpinner"] p {color:var(--ink)}
a:focus-visible,button:focus-visible {outline:3px solid var(--violet); outline-offset:3px}
@media (max-width:800px) {.stats {grid-template-columns:repeat(2,1fr)} .feed {grid-template-columns:1fr}}
.top {position:fixed; top:0; left:0; right:0; z-index:999; display:flex; align-items:center; gap:14px; height:100px; padding:0 4vw; background:var(--navy); border-bottom:4px solid var(--ink); animation:drop .5s backwards}
.top b {margin-right:auto; font-size:1.7rem; color:var(--ink); background:var(--paper); border:3px solid var(--ink); border-radius:16px; box-shadow:4px 4px 0 var(--ink); padding:8px 22px; white-space:nowrap; animation:pop .5s .2s backwards}
.top a {font-size:1.1rem; font-weight:800; text-decoration:none!important; color:var(--ink)!important; background:var(--c); border:3px solid var(--ink); border-radius:14px; box-shadow:4px 4px 0 var(--ink); padding:10px 20px; animation:pop .5s backwards; transition:translate .2s,box-shadow .2s}
.top a:nth-of-type(1) {--c:#FF731F; animation-delay:.3s}
.top a:nth-of-type(2) {--c:#2BAE85; animation-delay:.4s}
.top a:nth-of-type(3) {--c:#F0507A; animation-delay:.5s}
.top a:nth-of-type(4) {--c:#8B6CF0; animation-delay:.6s}
.top a:hover {translate:0 -4px; box-shadow:4px 8px 0 var(--ink)}
.top a:active {translate:4px 4px; box-shadow:none}
.top b {animation-delay:.2s}
.st-key-hero {position:relative}
.st-key-hero::after {content:""; position:absolute; right:7vw; top:32px; bottom:32px; margin:auto 0; max-height:420px; max-width:32vw; aspect-ratio:1; border:4px solid var(--ink); border-radius:32px; box-shadow:10px 10px 0 var(--ink); animation:pop .7s .2s backwards}
.stApp .site h1 a,[data-testid="stHeaderActionElements"] {display:none!important}
.stTextInput input::placeholder {color:#1E477A; -webkit-text-fill-color:#1E477A; opacity:.8}
@media (max-width:1100px) {.st-key-hero::after {position:static; width:min(260px,80%); max-width:none; margin:12px auto 0; flex:none}}
@media (max-width:800px) {.top {gap:5px; padding:0 8px} .top b {font-size:.85rem; padding:6px 8px} .top a {font-size:.72rem; padding:6px 5px; box-shadow:2px 2px 0 var(--ink)}}
.ico {display:inline-block; flex:none; width:22px; height:22px; background:currentColor; -webkit-mask:var(--icon) center/contain no-repeat; mask:var(--icon) center/contain no-repeat}
.top a.ext {display:flex; align-items:center; gap:8px; white-space:nowrap}
.top a.ext:nth-of-type(5) {--c:#FFF3CC; animation-delay:.7s}
.top a.ext:nth-of-type(6) {--c:#AADDE8; animation-delay:.8s}
.site .box a.ig {display:flex; align-items:center; justify-content:center; gap:10px; margin-top:10px; padding:10px; color:var(--paper); text-decoration:none; background:linear-gradient(100deg,#1E477A,#8B6CF0,#F0507A,#FF731F,#1E477A); background-size:300% 100%; border:3px solid var(--ink); border-radius:14px; box-shadow:4px 4px 0 var(--ink); transition:translate .2s; animation:flow 6s linear infinite}
.site .box a.ig:hover {translate:0 -4px}
@keyframes flow {to {background-position:-300% 0}}
/* search box */
.stTextInput div[data-baseweb="input"],.stTextInput [data-testid="stTextInputRootElement"] {background:var(--paper)!important; border:3px solid var(--ink)!important; border-radius:40px!important; box-shadow:5px 5px 0 var(--navy); overflow:hidden; transition:translate .2s,box-shadow .2s}
.stTextInput div[data-baseweb="base-input"] {background:transparent!important; border:0!important; box-shadow:none!important}
.stTextInput div[data-baseweb="base-input"]::before {content:"@"; align-self:center; flex:none; margin-left:8px; width:36px; line-height:36px; text-align:center; border-radius:50%; background:var(--orange); border:2px solid var(--ink); color:var(--ink); font-weight:800}
.stTextInput input {background:transparent!important; color:var(--navy)!important; -webkit-text-fill-color:var(--navy)!important; caret-color:var(--pink)!important; font-weight:800; font-size:1.15rem; opacity:1!important}
.stTextInput:focus-within div[data-baseweb="input"],.stTextInput:focus-within [data-testid="stTextInputRootElement"] {translate:0 -3px; animation:glow 1.6s ease-in-out infinite}
@keyframes glow {0%,100% {box-shadow:5px 7px 0 var(--navy),0 0 0 0 #FFF3CCcc} 50% {box-shadow:5px 7px 0 var(--navy),0 0 0 9px #FFF3CC55}}
@media (max-width:1300px) {.top a.ext span {display:none} .top a {padding:10px 14px}}
@media (max-width:800px) {.top a:not(.ext) {display:none}}
/* loader */
[data-testid="stElementContainer"]:has([data-testid="stSpinner"]) {background:transparent!important}
[data-testid="stSpinner"] {position:relative; overflow:hidden; max-width:460px; margin:26px auto; padding:22px 24px 30px; background:var(--paper)!important; border:3px solid var(--ink); border-radius:22px; box-shadow:6px 6px 0 var(--ink); animation:pop .4s backwards}
[data-testid="stSpinner"] * {background-color:transparent!important}
[data-testid="stSpinner"] > div {justify-content:center}
[data-testid="stSpinner"] p {font-weight:800; font-size:1.1rem}
[data-testid="stSpinner"] p::selection {background:var(--orange)}
[data-testid="stSpinner"]::before {display:none}
[data-testid="stSpinner"]::after {content:""; position:absolute; left:0; top:auto; bottom:0; width:40%; height:9px; background:var(--orange)!important; animation:load 1.2s ease-in-out infinite}
/* action boxes */
.act {display:flex; align-items:center; justify-content:center; gap:10px; min-height:54px; padding:8px 12px; background:var(--navy); border:3px solid var(--ink); border-radius:14px; box-shadow:4px 4px 0 var(--ink); font-weight:800; text-align:center; text-decoration:none!important}
.site a.act {color:var(--paper)}
.act:hover {background:var(--ink)}
.act i {flex:none; width:22px; height:22px; background:var(--paper); -webkit-mask:var(--icon) center/contain no-repeat; mask:var(--icon) center/contain no-repeat}
.act,.stDownloadButton button,.stFormSubmitButton button {transition:translate .2s,rotate .2s,box-shadow .2s,background .2s}
.act:hover,.stDownloadButton button:hover,.stFormSubmitButton button:hover {translate:0 -5px; rotate:-1deg; box-shadow:6px 9px 0 var(--ink)}
/* motion */
@keyframes rise {from {opacity:0; transform:translateY(34px)}}
@keyframes pop {from {opacity:0; transform:scale(.8) rotate(-3deg)}}
@keyframes drop {from {transform:translateY(-100%)}}
@keyframes reveal {from {clip-path:inset(0 100% 0 0)} to {clip-path:inset(0)}}
@keyframes load {from {transform:translateX(-100%)} to {transform:translateX(260%)}}
.st-key-hero h1 {animation:rise .7s backwards}
.st-key-hero p {animation:rise .7s .15s backwards}
.st-key-hero [data-testid="stForm"] {animation:rise .7s .3s backwards}
.stApp .site h2 {animation:rise .6s backwards}
.stats .box {animation:pop .5s backwards}
.stats .box:nth-child(2) {animation-delay:.08s}
.stats .box:nth-child(3) {animation-delay:.16s}
.stats .box:nth-child(4) {animation-delay:.24s}
.stats .box:nth-child(5) {animation-delay:.32s}
.stats .box:nth-child(6) {animation-delay:.4s}
.stats .box:nth-child(7) {animation-delay:.48s}
.stats .box:nth-child(8) {animation-delay:.56s}
.stats .box:nth-child(9) {animation-delay:.64s}
.stats strong {animation:rise .6s .5s backwards}
.box,[class*="st-key-box_"],.tag {transition:translate .25s,box-shadow .25s}
.box:hover,[class*="st-key-box_"]:hover {translate:0 -6px; box-shadow:9px 12px 0 var(--ink)}
.tag:hover {translate:0 -4px}
[class*="st-key-box_"] {animation:rise .7s backwards}
.st-key-box_1,.st-key-box_3 {animation-delay:.2s}
[data-testid="stVegaLiteChart"] {animation:reveal 1.4s .35s ease backwards}
.tag {animation:pop .4s backwards}
.feed .box {animation:rise .6s backwards}
@supports (animation-timeline:view()) {
.feed .box,[class*="st-key-box_"],.stApp .site h2 {animation:rise linear backwards; animation-timeline:view(); animation-range:entry 0% entry 60%}
}
@media (prefers-reduced-motion:reduce) {*,*::before,*::after {animation:none!important; transition:none!important}}
</style>"""


def _safe(text):
    return escape(" ".join(str(text).split())).replace("$", "&#36;")


# Put your links here
GITHUB_URL = "https://github.com/DishantBhere"
LINKEDIN_URL = "https://www.linkedin.com/in/dishant-bhere/"
ICONS = "https://cdn.jsdelivr.net/npm/@fortawesome/fontawesome-free@6.5.2/svgs/brands/"


def _icon(name):
    return f"<i class='ico' style='--icon:url({ICONS}{name}.svg)'></i>"


def social(label, url, icon):
    return (f"<div class='site'><a class='act' href='{url}' target='_blank' rel='noopener'>"
            f"<i style='--icon:url({ICONS}{icon}.svg)'></i>{label}</a></div>")


def nav():
    data = base64.b64encode(Path(LOGO).read_bytes()).decode()
    links = "".join(f"<a href='#{n.lower()}' target='_self'>{n}</a>" for n in ("Overview", "Graphs", "Posts", "Export"))
    links += "".join(f"<a class='ext' href='{u}' target='_blank' rel='noopener' title='{t}'>{_icon(i)}<span>{t}</span></a>"
                     for t, u, i in (("Star on GitHub", GITHUB_URL, "https://github.com/DishantBhere/INSTA-PROWL"),))
    # cat box on the hero's right: image is pinned to the bottom right so its cut edges meet the box
    mascot = (f"<style>.st-key-hero::after {{background:var(--paper) url(data:image/png;base64,{data}) right bottom/100% no-repeat}}</style>")
    return f"{mascot}<div class='site top'><b>INSTA PROWL</b>{links}</div>"


def landing():
    return ("<div class='site'><h1>Know what a profile is really doing</h1>"
            "<p>Search a public Instagram account to see likes, comments, views and posting habits.</p></div>")


def hero(title, sub):
    return f"<div class='site'><h1>{_safe(title)}</h1><p>{_safe(sub)}</p></div>"


def heading(name):
    return f"<div class='site'><h2 id='{name.lower()}'>{name}</h2></div>"


def title(text):
    return f"<div class='site'><h3>{text}</h3></div>"


def overview(df, profile, kpi):
    n, followers = len(df), profile["followers"]
    likes, comments = df.likes.sum(), df.comments.sum()
    rate = f"{(likes + comments) / n / followers * 100:.2f}%" if n and followers else "-"
    items = [("Followers", kpi(followers), ORANGE), ("Following", kpi(profile["following"]), POOL),
             ("Total posts", kpi(profile["posts"]), PAPER), (f"Likes, last {n}", kpi(likes), PINK),
             ("Comments", kpi(comments), GREEN), ("Video views", kpi(df.views.sum(min_count=1)), VIOLET),
             ("Engagement rate per post", rate, PAPER), ("Average likes", kpi(df.likes.mean()), PINK),
             ("Best post", kpi(df.likes.max()), ORANGE)]
    return "<div class='site stats'>" + "".join(
        f"<div class='box' style='--c:{c}'>{label}<strong>{value}</strong></div>" for label, value, c in items) + "</div>"


def hashtags(df):
    count = pd.Series([t for row in df["hashtags"] for t in row.split(", ") if t], dtype=str).value_counts().head(12)
    tags = "".join(f"<span class='tag'>#{escape(t)} ({c})</span>" for t, c in count.items())
    return f"<div class='site'><h3>Top hashtags</h3>{tags or 'No hashtags in these posts.'}</div>"


def posts(df, kpi):
    out = []
    for r in df.to_dict("records"):
        views = f"<span class='dot' style='background:{VIOLET}'>{kpi(r['views'])} views</span>" if pd.notna(r["views"]) else ""
        out.append(f"<div class='box'><b>{r['posted']:%d %b, %I:%M %p}</b>, {r['type']}"
                   f"<p>{_safe(r['caption'][:220]) or 'No caption'}</p>"
                   f"<span class='dot' style='background:{PINK}'>{kpi(r['likes'])} likes</span>"
                   f"<span class='dot' style='background:{GREEN}'>{kpi(r['comments'])} comments</span>{views}"
                   f"<a class='ig' href='{r['link']}' target='_blank' rel='noopener'>{_icon('instagram')}Open on Instagram</a></div>")
    return f"<div class='site feed'>{''.join(out)}</div>"


def styled(chart):
    return (chart.properties(height=280, background=PAPER)
            .configure_view(strokeWidth=0)
            .configure_axis(labelColor=INK, titleColor=INK, gridColor="#23141F18", domainColor=INK, tickColor=INK)
            .configure_legend(labelColor=INK, titleColor=INK, orient="bottom"))


def charts(df):
    """Likes, content mix, comments, views: the order they sit on the page."""
    data = df.sort_values("posted").assign(day=lambda d: d["posted"].dt.strftime("%d %b %H:%M"))
    x = alt.X("day:N", sort=None, title=None, axis=alt.Axis(labelAngle=-45))
    tip = ["day", "type", alt.Tooltip("likes:Q", format=","), alt.Tooltip("comments:Q", format=",")]
    y = lambda col: alt.Y(f"{col}:Q", title=None, axis=alt.Axis(format="~s"))
    area = alt.Chart(data).mark_area(color=PINK, opacity=.25, interpolate="monotone",
                                     line={"color": PINK, "strokeWidth": 3},
                                     point={"color": PINK, "size": 90, "filled": True}).encode(x=x, y=y("likes"), tooltip=tip)
    donut = alt.Chart(data).mark_arc(innerRadius=60).encode(
        theta="count():Q", tooltip=["type", "count()"],
        color=alt.Color("type:N", title=None,
                        scale=alt.Scale(domain=["video", "image", "carousel"], range=[VIOLET, ORANGE, GREEN])))
    bar = alt.Chart(data).mark_bar(color=GREEN, cornerRadiusEnd=8).encode(x=x, y=y("comments"), tooltip=tip)
    scatter = alt.Chart(data[data["views"].notna()]).mark_circle(color=VIOLET, size=220, opacity=.9).encode(
        x=alt.X("views:Q", title="Views", axis=alt.Axis(format="~s")),
        y=alt.Y("likes:Q", title="Likes", axis=alt.Axis(format="~s")), tooltip=tip + ["views"])
    return [styled(c) for c in (area, donut, bar, scatter)]
