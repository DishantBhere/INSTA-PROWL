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
    a, b, _ = st.columns([1, 1, 2])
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
