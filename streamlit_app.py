"""YouTube Keyword & Channel Video Collector — Streamlit UI

A no-code-required front end for collecting YouTube videos around any topic
you define:
  - Track known accounts (channels mode): scan known channels' upload
    history and keep videos whose title/description match keywords you
    provide
  - Discover new accounts (search mode): keyword search across all of
    YouTube to find channels not already on your list

Each visit requires pasting in your own YouTube Data API key. The key only
ever lives in this browser session's memory (st.session_state) — it is never
written to a file, environment variable, or log, and disappears when you
close the tab or refresh the page.
"""

import csv
import html
import io
import re
import tempfile
import time
from datetime import date, datetime, timezone
from pathlib import Path

import pandas as pd
import requests
import streamlit as st

import export_xlsx

API = "https://www.googleapis.com/youtube/v3"

FIELDNAMES = [
    "video_id", "video_url", "video_title", "published_at",
    "channel_id", "channel_url", "channel_title", "channel_handle",
    "view_count", "like_count", "comment_count", "duration",
    "video_description", "channel_description", "channel_subscribers",
    "tags", "source", "query_or_seed", "collected_at",
    "stance_coding", "notes",
]

VIDEO_ID_RE = re.compile(
    r"(?:youtube\.com/(?:watch\?.*?v=|shorts/|embed/)|youtu\.be/)([\w-]{11})")
HANDLE_RE = re.compile(r"youtube\.com/(@[\w.\-]+)")
CHANNEL_ID_RE = re.compile(r"youtube\.com/channel/(UC[\w-]{22})")
BARE_CHANNEL_ID_RE = re.compile(r"^UC[\w-]{22}$")


class ApiError(Exception):
    """Raised for any non-recoverable API problem; caught at the UI layer."""


# ------------------------------------------------------------------ helpers --

def api_get(endpoint, api_key, **params):
    """requests.get wrapper. Never raises SystemExit — this is a web app, one
    bad call must not kill the server process for every other user's session."""
    params = dict(params)
    params["key"] = api_key
    for attempt in range(4):
        try:
            r = requests.get(f"{API}/{endpoint}", params=params, timeout=30)
        except requests.RequestException as e:
            raise ApiError(f"Network error: {e}")
        if r.status_code == 200:
            return r.json()
        if r.status_code in (400, 401, 403):
            body = r.text.lower()
            if "api key not valid" in body or "keyinvalid" in body:
                raise ApiError("API key is invalid. Please check the key you pasted in "
                                "(Google Cloud Console → Credentials → API key), and make "
                                "sure YouTube Data API v3 is enabled for it.")
            if "quota" in body:
                raise ApiError("Today's API quota is used up. Try again tomorrow, or "
                                "request a higher daily quota in Google Cloud Console.")
            raise ApiError(f"API rejected the request (HTTP {r.status_code}): {r.text[:300]}")
        if r.status_code in (500, 503):
            time.sleep(2 ** attempt)
            continue
        raise ApiError(f"API error (HTTP {r.status_code}) on {endpoint}: {r.text[:300]}")
    raise ApiError("API kept failing to respond. Please try again later.")


def chunks(seq, n=50):
    for i in range(0, len(seq), n):
        yield seq[i:i + n]


def build_keyword_matcher(keywords_text):
    """Splits user-entered keywords (one per line or comma-separated) into a
    list, and returns a function(text) -> bool for case-insensitive substring
    matching. Returns None if no keywords were given (caller decides what
    'no filter' means)."""
    raw = re.split(r"[\n,]+", keywords_text or "")
    keywords = [k.strip() for k in raw if k.strip()]
    if not keywords:
        return None, []
    lowered = [k.lower() for k in keywords]

    def matcher(text):
        t = (text or "").lower()
        return any(k in t for k in lowered)

    return matcher, keywords


def parse_seed_url(url):
    """Returns (kind, value) where kind in {'channel_id','handle','video', None}."""
    url = (url or "").strip()
    if not url:
        return None, None
    m = CHANNEL_ID_RE.search(url)
    if m:
        return "channel_id", m.group(1)
    if BARE_CHANNEL_ID_RE.match(url):
        return "channel_id", url
    m = HANDLE_RE.search(url)
    if m:
        return "handle", m.group(1)
    if url.startswith("@"):
        return "handle", url
    m = VIDEO_ID_RE.search(url)
    if m:
        return "video", m.group(1)
    return None, None


def fetch_videos(video_ids, api_key):
    out = {}
    ids = [v for v in video_ids if v]
    for batch in chunks(ids):
        data = api_get("videos", api_key, part="snippet,statistics,contentDetails",
                        id=",".join(batch), maxResults=50)
        for item in data.get("items", []):
            out[item["id"]] = item
    return out


def fetch_channels(channel_ids, api_key):
    out = {}
    ids = [c for c in channel_ids if c]
    for batch in chunks(ids):
        data = api_get("channels", api_key,
                        part="snippet,statistics,contentDetails",
                        id=",".join(batch), maxResults=50)
        for item in data.get("items", []):
            out[item["id"]] = item
    return out


def resolve_channel(kind, value, api_key, video_cache):
    """Returns a channel object (dict) or None."""
    if kind == "channel_id":
        return fetch_channels([value], api_key).get(value)
    if kind == "handle":
        data = api_get("channels", api_key, part="snippet,statistics,contentDetails",
                        forHandle=value.lstrip("@"))
        items = data.get("items", [])
        return items[0] if items else None
    if kind == "video":
        if value not in video_cache:
            video_cache.update(fetch_videos([value], api_key))
        v = video_cache.get(value)
        if not v:
            return None
        cid = v["snippet"]["channelId"]
        return fetch_channels([cid], api_key).get(cid)
    return None


def make_row(video, channel, source, query_or_seed):
    sn, st_ = video["snippet"], video.get("statistics", {})
    ch_sn = channel["snippet"] if channel else {}
    ch_st = channel.get("statistics", {}) if channel else {}
    handle = (ch_sn.get("customUrl") or "").strip()
    return {
        "video_id": video["id"],
        "video_url": f"https://www.youtube.com/watch?v={video['id']}",
        "video_title": html.unescape(sn.get("title", "")),
        "published_at": sn.get("publishedAt", ""),
        "channel_id": sn.get("channelId", ""),
        "channel_url": f"https://www.youtube.com/channel/{sn.get('channelId', '')}",
        "channel_title": sn.get("channelTitle", ""),
        "channel_handle": handle,
        "view_count": st_.get("viewCount", ""),
        "like_count": st_.get("likeCount", ""),
        "comment_count": st_.get("commentCount", ""),
        "duration": video.get("contentDetails", {}).get("duration", ""),
        "video_description": (sn.get("description") or "")[:2000],
        "channel_description": (ch_sn.get("description") or "")[:1000],
        "channel_subscribers": ch_st.get("subscriberCount", ""),
        "tags": "|".join(sn.get("tags", [])[:20]),
        "source": source,
        "query_or_seed": query_or_seed,
        "collected_at": datetime.now(timezone.utc).strftime("%Y-%m-%d"),
        "stance_coding": "",
        "notes": "",
    }


def rows_to_csv_bytes(rows):
    buf = io.StringIO()
    w = csv.DictWriter(buf, fieldnames=FIELDNAMES, extrasaction="ignore")
    w.writeheader()
    for r in sorted(rows, key=lambda r: r.get("published_at", ""), reverse=True):
        w.writerow(r)
    return buf.getvalue().encode("utf-8-sig")


def rows_to_xlsx_bytes(rows, seeds):
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        export_xlsx.build_workbook(rows, seeds, tmp.name)
        return Path(tmp.name).read_bytes()


# --------------------------------------------------------------------- UI --

st.set_page_config(page_title="YouTube Keyword Collector", page_icon="🔎", layout="wide")

st.session_state.setdefault("master", {})       # video_id -> row
st.session_state.setdefault("api_key", "")

st.title("🔎 YouTube Keyword & Channel Video Collector")
st.caption(
    "\"Track known accounts\" = channels mode (cheap); \"Discover new accounts\" = "
    "search mode (expensive, 100 quota units per query). Videos from both modes "
    "accumulate in the same list below, which you can download as CSV/Excel at any time. "
    "Works for any topic — just enter your own keywords."
)

with st.sidebar:
    st.header("🔑 API key")
    st.session_state.api_key = st.text_input(
        "YouTube Data API v3 key", type="password",
        value=st.session_state.api_key,
        help="Google Cloud Console → create a project → enable YouTube Data API v3 → "
             "Credentials → API key",
        placeholder="AIza...",
    )
    st.caption(
        "🔒 The key only lives in this browser session's memory, used to call the "
        "YouTube API directly. It is **never** written to a file, environment variable, "
        "or log. Refreshing the page or closing the tab clears it."
    )
    if st.button("Clear key", use_container_width=True):
        st.session_state.api_key = ""
        st.rerun()

    st.divider()
    st.header("📦 Collected so far")
    n = len(st.session_state.master)
    st.metric("Videos", n)
    if st.button("🗑️ Clear everything and start over", use_container_width=True, disabled=(n == 0)):
        st.session_state.master = {}
        st.rerun()

    st.divider()
    st.subheader("Resume from a previous file")
    resume_file = st.file_uploader("Upload a previously downloaded CSV to resume/dedupe",
                                   type=["csv"], key="resume_csv")
    if resume_file is not None:
        try:
            df_resume = pd.read_csv(resume_file, dtype=str).fillna("")
            added = 0
            for _, r in df_resume.iterrows():
                d = r.to_dict()
                vid = d.get("video_id", "").strip()
                if vid and vid not in st.session_state.master:
                    st.session_state.master[vid] = d
                    added += 1
            st.success(f"Imported — {added} new rows added (duplicates skipped automatically).")
        except Exception as e:
            st.error(f"Failed to read file: {e}")


def require_key():
    if not st.session_state.api_key.strip():
        st.warning("Please enter your API key in the sidebar first.")
        st.stop()
    return st.session_state.api_key.strip()


tab_channels, tab_search, tab_results = st.tabs(
    ["📡 Track known accounts (channels)", "🔍 Discover new accounts (search)", "📋 Results & download"]
)

# --------------------------------------------------------------- channels --
with tab_channels:
    st.markdown(
        "Scan channels you already know about, and pull out uploaded videos whose "
        "title/description match keywords you choose. **Cheap** (1 quota unit per "
        "50 videos) — safe to run a full scan on known accounts."
    )
    st.markdown(
        "One row per channel or video link (a `@handle` URL, a `/channel/UC...` URL, "
        "or any video URL from that channel all work). The \"Name\" column is just for "
        "your own reference and can be left blank."
    )

    default_seeds = pd.DataFrame(
        [{"Name": "", "URL": ""}] * 3
    )
    seeds_df = st.data_editor(
        default_seeds, num_rows="dynamic", use_container_width=True,
        key="seeds_editor",
        column_config={
            "Name": st.column_config.TextColumn(width="medium"),
            "URL": st.column_config.TextColumn(width="large"),
        },
    )

    seeds_upload = st.file_uploader(
        "…or upload a CSV (needs at least a `url` column, optionally `actor_name`)",
        type=["csv"], key="seeds_csv",
    )

    channel_keywords_text = st.text_area(
        "Match keywords (one per line, or comma-separated) — a video is kept if its "
        "title or description contains any of these (case-insensitive)",
        value="", height=100, key="channel_keywords",
        placeholder="e.g.\nkeyword one\nkeyword two, keyword three",
    )
    no_filter = st.checkbox(
        "No filter — keep every video scanned from these channels (ignores keywords above)",
        value=False,
    )

    max_per_channel = st.number_input(
        "Max videos to scan per channel (newest uploads first)", min_value=50, max_value=5000,
        value=300, step=50,
    )

    run_channels = st.button("▶️ Start scanning known accounts", type="primary")

    if run_channels:
        api_key = require_key()

        seed_rows = []
        for _, r in seeds_df.iterrows():
            url = (r.get("URL") or "").strip()
            if url:
                seed_rows.append({"actor_name": (r.get("Name") or "").strip() or url, "url": url})
        if seeds_upload is not None:
            df_up = pd.read_csv(seeds_upload, dtype=str).fillna("")
            for _, r in df_up.iterrows():
                url = (r.get("url") or "").strip()
                if url:
                    seed_rows.append({"actor_name": (r.get("actor_name") or "").strip() or url, "url": url})

        if not seed_rows:
            st.warning("Please fill in at least one URL, or upload a CSV.")
            st.stop()

        matcher, kw_list = build_keyword_matcher(channel_keywords_text)
        if not no_filter and matcher is None:
            st.warning("Please enter at least one match keyword, or tick \"No filter\" "
                      "to keep every video.")
            st.stop()

        video_cache = {}
        total_new = 0
        with st.status(f"Scanning {len(seed_rows)} account(s)...", expanded=True) as status:
            for seed in seed_rows:
                kind, value = parse_seed_url(seed["url"])
                if kind is None:
                    st.write(f"⚠️ {seed['actor_name']}: unrecognized URL, skipping ({seed['url']})")
                    continue
                try:
                    ch = resolve_channel(kind, value, api_key, video_cache)
                except ApiError as e:
                    st.error(f"{seed['actor_name']}: {e}")
                    st.stop()
                if not ch:
                    st.write(f"⚠️ {seed['actor_name']}: could not find a matching channel, skipping")
                    continue

                uploads = ch["contentDetails"]["relatedPlaylists"]["uploads"]
                matched, scanned, page = [], 0, None
                try:
                    while scanned < max_per_channel:
                        params = dict(part="snippet", playlistId=uploads, maxResults=50)
                        if page:
                            params["pageToken"] = page
                        data = api_get("playlistItems", api_key, **params)
                        for item in data.get("items", []):
                            scanned += 1
                            sn = item["snippet"]
                            text = f"{sn.get('title', '')}\n{sn.get('description', '')}"
                            if no_filter or matcher(text):
                                matched.append(sn["resourceId"]["videoId"])
                        page = data.get("nextPageToken")
                        if not page:
                            break
                except ApiError as e:
                    st.error(f"{seed['actor_name']}: {e}")
                    st.stop()

                new_ids = [v for v in matched if v not in st.session_state.master]
                if new_ids:
                    try:
                        full = fetch_videos(new_ids, api_key)
                    except ApiError as e:
                        st.error(f"{seed['actor_name']}: {e}")
                        st.stop()
                    for vid, video in full.items():
                        st.session_state.master[vid] = make_row(video, ch, "channel_scan", seed["actor_name"])
                    total_new += len(full)

                st.write(f"✅ {seed['actor_name']}: scanned {scanned}, matched {len(matched)}, "
                        f"new {len(new_ids)}")
            status.update(label=f"Done! {total_new} new video(s) added this run", state="complete")

        st.success(f"Added {total_new} new video(s) — {len(st.session_state.master)} total so far. "
                  f"Check the \"Results & download\" tab.")

# ------------------------------------------------------------------ search --
with tab_search:
    st.markdown(
        "Search **all of YouTube** by keyword to find new accounts/videos not already "
        "on your list. ⚠️ **More expensive**: 100 quota units per keyword per page "
        "(default daily quota is 10,000)."
    )
    st.markdown("One keyword per line; lines starting with `#` are treated as comments and skipped:")

    queries_text = st.text_area(
        "Keywords", value="", height=150, key="queries_text",
        placeholder="e.g.\nkeyword one\nkeyword two\n# this line is a comment and is ignored",
    )
    queries_upload = st.file_uploader("…or upload a .txt file of keywords", type=["txt"], key="queries_txt")

    col1, col2, col3 = st.columns(3)
    with col1:
        max_pages = st.number_input("Max pages per keyword (50 results/page)", min_value=1, max_value=10, value=1)
    with col2:
        published_after = st.date_input("Only videos published after this date (optional)", value=None,
                                        min_value=date(2005, 1, 1), max_value=date.today())
    with col3:
        order = st.selectbox("Sort order", ["relevance", "date", "viewCount"], index=0)

    with st.expander("Advanced settings"):
        region_code = st.text_input("Region code (optional — leave blank for no region bias)", value="")
        relevance_language = st.text_input("Language preference (optional)", value="")

    queries = [q.strip() for q in queries_text.splitlines() if q.strip() and not q.strip().startswith("#")]
    if queries_upload is not None:
        extra = queries_upload.read().decode("utf-8")
        queries += [q.strip() for q in extra.splitlines() if q.strip() and not q.strip().startswith("#")]

    est_units = len(queries) * max_pages * 100
    st.info(f"Estimated cost: {len(queries)} keyword(s) × up to {max_pages} page(s) ≈ "
            f"**{est_units:,} quota units** (default daily quota is 10,000).")

    confirm = st.checkbox(f"I understand this will cost about {est_units:,} quota units — proceed")
    run_search = st.button("▶️ Start discovering new accounts", type="primary", disabled=not confirm)

    if run_search:
        api_key = require_key()
        if not queries:
            st.warning("Please enter at least one keyword.")
            st.stop()

        total_new = 0
        with st.status(f"Searching {len(queries)} keyword(s)...", expanded=True) as status:
            for q in queries:
                found, page = [], None
                try:
                    for _ in range(max_pages):
                        params = dict(part="snippet", q=q, type="video", maxResults=50,
                                      order=order)
                        if region_code:
                            params["regionCode"] = region_code
                        if relevance_language:
                            params["relevanceLanguage"] = relevance_language
                        if published_after:
                            params["publishedAfter"] = f"{published_after.isoformat()}T00:00:00Z"
                        if page:
                            params["pageToken"] = page
                        data = api_get("search", api_key, **params)
                        found += [i["id"]["videoId"] for i in data.get("items", [])
                                  if "videoId" in i.get("id", {})]
                        page = data.get("nextPageToken")
                        if not page:
                            break
                except ApiError as e:
                    st.error(f"\"{q}\": {e}")
                    st.stop()

                new_ids = [v for v in found if v not in st.session_state.master]
                if new_ids:
                    try:
                        full = fetch_videos(new_ids, api_key)
                        chans = fetch_channels({v["snippet"]["channelId"] for v in full.values()}, api_key)
                    except ApiError as e:
                        st.error(f"\"{q}\": {e}")
                        st.stop()
                    for vid, video in full.items():
                        st.session_state.master[vid] = make_row(
                            video, chans.get(video["snippet"]["channelId"]), "keyword_search", q)
                    total_new += len(full)

                st.write(f"🔎 \"{q}\": {len(found)} result(s), {len(new_ids)} new")
            status.update(label=f"Done! {total_new} new video(s) added this run", state="complete")

        st.success(f"Added {total_new} new video(s) — {len(st.session_state.master)} total so far. "
                  f"Check the \"Results & download\" tab.")

# ----------------------------------------------------------------- results --
with tab_results:
    rows = list(st.session_state.master.values())
    if not rows:
        st.info("No videos collected yet. Run a scan or search from the previous two tabs first.")
    else:
        df = pd.DataFrame(rows)
        show_cols = ["video_title", "channel_title", "published_at",
                     "view_count", "source", "query_or_seed", "video_url"]
        show_cols = [c for c in show_cols if c in df.columns]
        st.dataframe(df[show_cols].sort_values("published_at", ascending=False),
                    use_container_width=True, height=420)

        c1, c2, c3 = st.columns(3)
        c1.metric("Total videos", len(df))
        n_channels = df["channel_id"].nunique() if "channel_id" in df.columns else 0
        c2.metric("Unique channels", n_channels)
        n_from_search = (df["source"] == "keyword_search").sum() if "source" in df.columns else 0
        c3.metric("From keyword search", int(n_from_search))

        st.divider()
        st.subheader("Download")
        col_a, col_b = st.columns(2)
        with col_a:
            st.download_button(
                "⬇️ Download CSV (master.csv format)",
                data=rows_to_csv_bytes(rows),
                file_name="master.csv",
                mime="text/csv",
                use_container_width=True,
            )
        with col_b:
            try:
                xlsx_bytes = rows_to_xlsx_bytes(rows, seeds=[])
                st.download_button(
                    "⬇️ Download Excel workbook (with organized sheets)",
                    data=xlsx_bytes,
                    file_name="videos.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            except Exception as e:
                st.error(f"Excel generation failed: {e}")

        st.caption(
            "\"source\" tells you how each row was found: channel_scan = matched while "
            "scanning a known channel's uploads; keyword_search = found via the search tab. "
            "\"query_or_seed\" records which keyword or seed account found it."
        )
