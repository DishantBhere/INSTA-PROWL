import json, os, re, sqlite3, tempfile, time
from datetime import timedelta
from itertools import islice
import instaloader
import pandas as pd
import requests
import streamlit as st
from dotenv import load_dotenv
import ui
import theme
from excel_export import to_excel

load_dotenv()
BASE = "https://api.monid.ai/v1"
LINK = re.compile(r"instagram\.com/([A-Za-z0-9._]+)")
HANDLE = re.compile(r"@?([A-Za-z0-9._]{1,30})")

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
        time.sleep(4)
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


@st.cache_data(ttl=3600, show_spinner="Fetching video views...")
def video_views(user):
    """{shortcode: views} from Monid reels."""
    ep = "/free/instagram/reels"
    found = {}
    for d in walk(run("sft", ep, {input_key(ep): user})):
        views = pick(d, "views", "viewCount", "playCount", "videoViewCount", "view_count", "plays",
                     "play_count", "ig_play_count", "videoPlayCount", "video_play_count")
        link = pick(d, "url", "permalink", "link")
        m = re.search(r"/(?:p|reel|reels|tv)/([\w-]+)", str(link))
        code = pick(d, "shortcode", "shortCode", "code") or (m and m.group(1))
        if code and views is not None:
            found[code] = views
    return found


@st.cache_data(ttl=3600, show_spinner="Counting posts...")
def total_posts(user):
    ep = "/free/instagram/profile"
    for d in walk(run("sft", ep, {input_key(ep): user})):
        n = pick(d, "posts", "postsCount", "mediaCount", "media_count", "post_count")
        if isinstance(n, (int, str)):
            return int(n) if str(n).isdigit() else None


# ---------- Instaloader: everything else ----------
@st.cache_resource
def loader():
    L = instaloader.Instaloader(quiet=True, max_connection_attempts=1, request_timeout=60)
    if os.getenv("IG_USER"):
        L.load_session_from_file(os.getenv("IG_USER"))
    return L


@st.cache_data(ttl=3600, show_spinner="Finding account...")
def find_accounts(q):
    """Exact handle or link gives that one account. A name gives a search, verified first."""
    ctx = loader().context
    link = LINK.search(q)
    handle = link or HANDLE.fullmatch(q)
    if handle:
        try:
            p = instaloader.Profile.from_username(ctx, handle.group(1).lower())
            return [(p.username, p.full_name, p.is_verified)]
        except instaloader.ProfileNotExistsException:
            if link or q.startswith("@"):
                return []
    if not ctx.is_logged_in:
        raise RuntimeError("Name search needs an Instagram login (set IG_USER). Or enter the exact @username.")
    found = [(p.username, p.full_name, p.is_verified)
             for p in islice(instaloader.TopSearchResults(ctx, q).get_profiles(), 10)]
    name = q.lower()
    return sorted(found, key=lambda a: (not a[2], a[1].lower() != name))


@st.cache_data(ttl=3600, show_spinner="Loading profile and posts...")
def fetch(user):
    p = instaloader.Profile.from_username(loader().context, user)
    profile = {"name": p.full_name, "bio": p.biography, "followers": p.followers,
               "following": p.followees, "posts": p.mediacount}
    rows = []
    # 18, not 15: pinned posts come first and may be old
    for post in islice(p.get_posts(), 18):
        cap = post.caption or ""
        rows.append({
            "posted": post.date_utc + timedelta(hours=5, minutes=30),
            "type": {"GraphVideo": "video", "GraphSidecar": "carousel"}.get(post.typename, "image"),
            "caption": cap,
            "likes": post.likes,
            "comments": post.comments,
            "views": None,
            "hashtags": ", ".join(re.findall(r"#(\w+)", cap)),
            "tagged": ", ".join(post.tagged_users),
            "link": f"https://www.instagram.com/p/{post.shortcode}/",
            "code": post.shortcode,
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


def dashboard(user, head):
    profile, rows = fetch(user)
    if profile["posts"] is None:
        try:
            profile["posts"] = total_posts(user)
        except (RuntimeError, requests.RequestException) as e:
            st.warning(f"Total posts unavailable: {e}")
    head.markdown(ui.hero(profile["name"] or user, f"@{user} {profile['bio']}"), unsafe_allow_html=True)
    if not rows:
        st.warning("No posts found.")
        return
    df = pd.DataFrame(rows).sort_values("posted", ascending=False).head(15).reset_index(drop=True)
    if (df["type"] == "video").any():
        try:
            df["views"] = df["code"].map(video_views(user))
        except (RuntimeError, requests.RequestException) as e:
            st.warning(f"Video views unavailable: {e}")
    df["views"] = pd.to_numeric(df["views"], errors="coerce")
    df = df.drop(columns="code")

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
    try:
        found = find_accounts(q)
        if not found:
            st.warning("No account with that username.")
            return
        if len(found) == 1:
            user = found[0][0]
        else:
            labels = {u: f"@{u} · {n}{' ✅' if v else ''}" for u, n, v in found}
            user = st.radio("Select account", list(labels), index=None, format_func=labels.get)
        if user:
            dashboard(user, head)
    except (instaloader.InstaloaderException, RuntimeError, requests.RequestException, FileNotFoundError) as e:
        st.error(str(e))


if __name__ == "__main__":
    theme.apply()
    main()
    theme.footer()