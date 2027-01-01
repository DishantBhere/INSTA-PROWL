import json, os, re, sqlite3, tempfile, time
from concurrent.futures import ThreadPoolExecutor
from datetime import timedelta
import pandas as pd
import requests
import streamlit as st
from dotenv import load_dotenv
from src.components import ui
from src.styles import theme
from src.services.excel_export import to_excel

load_dotenv()
BASE = "https://api.monid.ai/v1"
LINK = re.compile(r"instagram\.com/([A-Za-z0-9._]+)")
HANDLE = re.compile(r"@?([A-Za-z0-9._]{1,30})")
POSTS = 30  # Monid gives at most 36 in one call

# grey placeholder cards shown while data loads
SKELETON = (
    "<style>.sk{display:grid;grid-template-columns:repeat(3,1fr);gap:18px;margin-top:20px}"
    ".sk i{height:110px;border:3px solid #23141F;border-radius:22px;box-shadow:6px 6px 0 #23141F;"
    "background:linear-gradient(100deg,#FFF3CC 40%,#fff 50%,#FFF3CC 60%) 0 0/300% 100%;animation:shine 1.2s linear infinite}"
    ".sk i:nth-child(n+4){height:240px}@keyframes shine{to{background-position:-300% 0}}"
    ".howwrap{display:none}@media(max-width:800px){.sk{grid-template-columns:1fr}}</style>"
    "<div class='site'><h3>Fetching profile and posts...</h3><div class='sk'>" + "<i></i>" * 6 + "</div></div>"
)

# ---------- Monid: video views + total posts ----------
def api(method, path, **kw):
    r = requests.request(method, BASE + path, timeout=120,
                         headers={"Authorization": f"Bearer {os.getenv('MONID_API_KEY', '')}"}, **kw)
    if not r.ok:
        raise RuntimeError(f"Monid {r.status_code}: {r.text[:400]}")
    return r.json()


def run(provider, endpoint, data):
    res = api("POST", "/run", json={"provider": provider, "endpoint": endpoint, "input": data})
    end = time.time() + 180
    while str(res.get("status", "")).upper() in {"PENDING", "QUEUED", "RUNNING", "READY", "PROCESSING"}:
        if time.time() > end:
            raise RuntimeError("Run timed out")
        time.sleep(1)
        res = api("GET", f"/runs/{res['runId']}")
    if str(res.get("status", "")).upper() in {"FAILED", "TIMED_OUT", "STOPPED"}:
        raise RuntimeError(json.dumps(res)[:400])
    return res.get("output", res)


def walk(o):
    """Every dict inside a response, so we don't depend on its exact nesting."""
    if isinstance(o, dict):
        yield o
        o = list(o.values())
    if isinstance(o, list):
        for x in o:
            yield from walk(x)


def pick(d, *keys):
    for k in keys:
        if d.get(k) is not None:
            return d[k]


@st.cache_data(ttl=3600, show_spinner=False)
def input_key(endpoint):
    info = api("POST", "/inspect", json={"provider": "sft", "endpoint": endpoint})
    for d in walk(info):
        props = d.get("properties")
        if isinstance(props, dict):
            for k in ("handle", "username", "user", "url"):
                if k in props:
                    return k
    return "handle"


REEL_PAGES = 2  # 12 reels per call; each page costs one Monid call and a few seconds


def shortcode(url):
    m = re.search(r"/(?:p|reel|reels|tv)/([\w-]+)", url)
    return m.group(1) if m else url


def reel_views(user, key):
    """{shortcode: views}. The posts endpoint has no views, the reels endpoint does."""
    views, cursor = {}, None
    try:
        for _ in range(REEL_PAGES):
            data = {key: user, "limit": 12}
            if cursor:
                data["cursor"] = cursor
            res = run("sft", "/free/instagram/reels", data)
            for d in walk(res):
                if d.get("url") and d.get("views") is not None:
                    views[shortcode(d["url"])] = d["views"]
            cursor = next((d["nextCursor"] for d in walk(res) if d.get("nextCursor")), None)
            if not cursor:
                break
    except (RuntimeError, requests.RequestException) as e:
        print(f"Video views unavailable: {e}")
    return views


@st.cache_data(ttl=3600, show_spinner=False)
def fetch(user):
    """Profile and latest posts of every type from Monid. No Instagram login needed."""
    eps = ("/free/instagram/profile", "/free/instagram/posts")
    keys = [input_key(e) for e in eps]
    reel_key = input_key("/free/instagram/reels")
    with ThreadPoolExecutor(3) as pool:
        job = pool.submit(reel_views, user, reel_key)
        inputs = ({keys[0]: user}, {keys[1]: user, "limit": 36})
        info, posts = pool.map(lambda e, data: run("sft", e, data), eps, inputs)
    p = next((d for d in walk(info) if d.get("followers") is not None), None)
    if p is None:
        raise RuntimeError("No public account found with that username.")
    profile = {"name": p.get("displayName"), "bio": p.get("bio") or "", "followers": p["followers"],
               "following": p.get("following"), "posts": p.get("posts")}
    views = job.result()
    rows = []
    for r in walk(posts):
        if not (r.get("url") and r.get("postedAt") and "likes" in r):
            continue
        cap = r.get("text") or ""
        posted = pd.to_datetime(r["postedAt"], utc=True).tz_localize(None) + timedelta(hours=5, minutes=30)
        kind = str(pick(r, "type", "mediaType", "media_type", "productType") or "").lower()
        if any(w in kind for w in ("carousel", "sidecar", "album")):
            kind = "carousel"
        elif any(w in kind for w in ("image", "photo")):
            kind = "image"
        elif any(w in kind for w in ("video", "reel", "clip")) or "/reel/" in r["url"] or r.get("views") or shortcode(r["url"]) in views:
            kind = "video"
        else:
            kind = "image"
        rows.append({
            "posted": posted,
            "type": kind,
            "caption": cap,
            "likes": r.get("likes"),
            "comments": r.get("comments"),
            "views": views.get(shortcode(r["url"]), r.get("views")),
            "hashtags": ", ".join(re.findall(r"#(\w+)", cap)),
            "tagged": ", ".join(m.rstrip(".") for m in re.findall(r"@([\w.]+)", cap)),  # @mentions in caption
            "link": r["url"],
        })
    return profile, rows


def kpi(n):
    if n is None or pd.isna(n):
        return "-"
    n = float(n)
    for div, s in ((1e9, "B"), (1e6, "M"), (1e3, "K")):
        if n >= div:
            return f"{n / div:.1f}{s}"
    return f"{n:.0f}"


def to_db(df):
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "x.db")
        con = sqlite3.connect(path)
        df.to_sql("posts", con, index=False)
        con.close()
        with open(path, "rb") as f:
            return f.read()


def dashboard(user, head, loading):
    profile, rows = fetch(user)
    head.markdown(ui.hero(profile["name"] or user, f"@{user} {profile['bio']}"), unsafe_allow_html=True)
    if not rows:
        loading.empty()
        st.warning("No posts found.")
        return
    df = pd.DataFrame(rows).sort_values("posted", ascending=False).head(POSTS).reset_index(drop=True)
    for col in ("likes", "comments", "views"):
        df[col] = pd.to_numeric(df[col], errors="coerce")
    loading.empty()

    st.markdown(ui.heading("Overview"), unsafe_allow_html=True)
    st.markdown(ui.overview(df, profile, kpi), unsafe_allow_html=True)

    st.markdown(ui.heading("Graphs"), unsafe_allow_html=True)
    cols = st.columns([2, 1]) + st.columns(2)
    names = ("Likes over time", "Content mix", "Comments per post", "Views vs likes (videos)")
    for i, (col, name, chart) in enumerate(zip(cols, names, ui.charts(df))):
        with col.container(key=f"box_{i}"):
            st.markdown(ui.title(name), unsafe_allow_html=True)
            st.altair_chart(chart, use_container_width=True, theme=None)
    with st.container(key="box_tags"):
        st.markdown(ui.hashtags(df), unsafe_allow_html=True)

    st.markdown(ui.heading("Posts"), unsafe_allow_html=True)
    st.markdown(ui.posts(df, kpi), unsafe_allow_html=True)

    st.markdown(ui.heading("Export"), unsafe_allow_html=True)
    a, b, c, d = st.columns(4, gap="medium")
    a.download_button("Download Excel", to_excel(df, user, profile), f"{user}_insta_prowl.xlsx",
                      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    b.download_button("Download database", to_db(df), f"{user}.db")


def main():
    st.set_page_config("INSTA PROWL", ui.LOGO, layout="wide")
    st.markdown(ui.CSS, unsafe_allow_html=True)
    st.markdown(ui.nav(), unsafe_allow_html=True)
    with st.container(key="hero"):
        head = st.empty()
        with st.form("search", border=False):
            box, button = st.columns([5, 1])
            q = box.text_input("Search", placeholder="@username or profile link", label_visibility="collapsed").strip()
            button.form_submit_button("Search")
            head.markdown(ui.landing(), unsafe_allow_html=True)
    if not q:
        return
    loading = st.empty()
    loading.markdown(SKELETON, unsafe_allow_html=True)
    try:
        match = LINK.search(q) or HANDLE.fullmatch(q)
        if not match:
            loading.empty()
            st.warning("Enter an exact @username or profile link.")
            return
        dashboard(match.group(1).lower(), head, loading)
    except (RuntimeError, requests.RequestException) as e:
        loading.empty()
        st.error(str(e))


if __name__ == "__main__":
    theme.apply()
    main()
    theme.footer()