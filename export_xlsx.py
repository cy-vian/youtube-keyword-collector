"""Build the analysis workbook from collected rows + seed list."""

import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HDR_FILL = PatternFill("solid", start_color="1F4E79")
HDR_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
BODY_FONT = Font(name="Arial", size=10)
FLAG_FILL = PatternFill("solid", start_color="FFF2CC")

VIDEO_COLS = [
    ("video_title", "影片標題 Video title", 46),
    ("channel_title", "頻道 Channel", 22),
    ("actor_type_flag", "行為者類型旗標 Actor flag", 16),
    ("published_at", "發布日 Published", 12),
    ("view_count", "觀看數 Views", 11),
    ("like_count", "讚 Likes", 9),
    ("comment_count", "留言 Comments", 10),
    ("video_url", "連結 URL", 40),
    ("source", "來源 Source", 13),
    ("query_or_seed", "查詢/種子 Query", 20),
    ("stance_coding", "立場編碼 Stance", 14),
    ("notes", "備註 Notes", 26),
    ("flag_evidence", "旗標依據 Evidence", 22),
    ("channel_subscribers", "訂閱數 Subs", 10),
    ("channel_handle", "Handle", 16),
    ("video_description", "影片描述 Description", 60),
    ("transcript_status", "逐字稿狀態 Transcript status", 14),
    ("transcript", "逐字稿 Transcript", 80),
]

OWN_COLS = [
    ("channel_title", "頻道 Channel", 22),
    ("emails", "商務信箱 Emails", 30),
    ("registry_matches", "商工登記 Registry (名稱|統編|負責人|狀態)", 46),
    ("mcn_agency_mentions", "經紀/MCN 提及 Agency", 20),
    ("agency_lines", "合作窗口原文 Agency lines", 44),
    ("company_candidates", "公司名候選 Company candidates", 28),
    ("ubn_candidates", "統編候選 UBN", 12),
    ("external_urls", "外部連結 External URLs", 36),
    ("access_route", "接觸路徑 Access route", 26),
    ("outreach_status", "接洽狀態 Status", 14),
    ("notes", "備註 Notes", 26),
    ("channel_subscribers", "訂閱數 Subs", 10),
    ("twincn_search", "台灣公司網查詢 Registry search", 34),
    ("socialblade_url", "Social Blade", 34),
    ("playboard_url", "Playboard", 34),
    ("channel_url", "頻道連結 URL", 40),
]

ACTOR_COLS = [
    ("channel_title", "頻道 Channel", 26),
    ("channel_handle", "Handle", 18),
    ("actor_type_flag", "旗標 Flag", 18),
    ("channel_subscribers", "訂閱數 Subs", 12),
    ("n_videos", "影片數 Videos", 10),
    ("channel_url", "連結 URL", 44),
    ("channel_description", "頻道描述 Description", 60),
]


def style_sheet(ws, widths, n_data_rows):
    ws.freeze_panes = "A2"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for cell in ws[1]:
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2, max_row=n_data_rows + 1):
        for cell in row:
            cell.font = BODY_FONT
            cell.alignment = Alignment(vertical="top", wrap_text=False)
    ws.auto_filter.ref = ws.dimensions


def num(v):
    try:
        return int(v)
    except (TypeError, ValueError):
        return clean(v) or ""


# openpyxl rejects cell strings containing XML control characters (e.g. a
# stray ANSI escape byte leaking into a scraped/error text field), which
# otherwise aborts the whole workbook write partway through.
_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def clean(v):
    return _ILLEGAL_RE.sub("", v) if isinstance(v, str) else v


def build_workbook(rows, seeds, path, ownership_rows=None):
    wb = Workbook()

    # -------- Videos sheet
    ws = wb.active
    ws.title = "Videos"
    ws.append([h for _, h, _ in VIDEO_COLS])
    numeric = {"view_count", "like_count", "comment_count", "channel_subscribers"}
    rows = sorted(rows, key=lambda r: r.get("published_at", ""), reverse=True)
    for r in rows:
        ws.append([num(r.get(k, "")) if k in numeric else clean(r.get(k, ""))
                   for k, _, _ in VIDEO_COLS])
    style_sheet(ws, [w for _, _, w in VIDEO_COLS], len(rows))
    flag_col = [k for k, _, _ in VIDEO_COLS].index("actor_type_flag") + 1
    for i, r in enumerate(rows, start=2):
        if r.get("actor_type_flag") and r["actor_type_flag"] != "none":
            ws.cell(row=i, column=flag_col).fill = FLAG_FILL

    # -------- Actors sheet (aggregated from videos)
    actors = {}
    for r in rows:
        cid = r.get("channel_id") or r.get("channel_title")
        a = actors.setdefault(cid, dict(r, n_videos=0))
        a["n_videos"] += 1
    ws2 = wb.create_sheet("Actors")
    ws2.append([h for _, h, _ in ACTOR_COLS])
    alist = sorted(actors.values(), key=lambda a: -a["n_videos"])
    for a in alist:
        ws2.append([num(a.get(k, "")) if k in ("channel_subscribers", "n_videos")
                    else clean(a.get(k, "")) for k, _, _ in ACTOR_COLS])
    style_sheet(ws2, [w for _, _, w in ACTOR_COLS], len(alist))

    # -------- Ownership / access-mapping sheet
    own = ownership_rows or []
    ws_own = wb.create_sheet("Ownership")
    ws_own.append([h for _, h, _ in OWN_COLS])
    own = sorted(own, key=lambda r: (not r.get("registry_matches"),
                                     not r.get("emails"),
                                     r.get("channel_title", "")))
    for r in own:
        ws_own.append([num(r.get(k, "")) if k == "channel_subscribers"
                       else clean(r.get(k, "")) for k, _, _ in OWN_COLS])
    style_sheet(ws_own, [w for _, _, w in OWN_COLS], max(len(own), 1))
    reg_col = [k for k, _, _ in OWN_COLS].index("registry_matches") + 1
    for i, r in enumerate(own, start=2):
        if r.get("registry_matches"):
            ws_own.cell(row=i, column=reg_col).fill = FLAG_FILL

    # -------- Seed list sheet (as provided, incl. Facebook for manual work)
    ws3 = wb.create_sheet("Seed list")
    seed_hdr = ["actor_name", "platform", "url", "actor_category", "notes"]
    ws3.append(["行為者 Actor", "平台 Platform", "連結 URL",
                "類別 Category", "備註 Notes"])
    for s in seeds:
        ws3.append([s.get(k, "") for k in seed_hdr])
    style_sheet(ws3, [24, 12, 52, 20, 40], len(seeds))

    # -------- Facebook manual-entry sheet
    ws4 = wb.create_sheet("Facebook (manual)")
    fb_hdr = ["行為者 Actor", "貼文連結 Post URL", "日期 Date", "文字摘要 Text summary",
              "互動數 Reactions", "分享 Shares", "留言 Comments",
              "立場編碼 Stance", "備註 Notes"]
    ws4.append(fb_hdr)
    fb_seeds = [s for s in seeds if s.get("platform") == "Facebook"]
    for s in fb_seeds:
        ws4.append([s.get("actor_name", ""), s.get("url", ""),
                    "", "", "", "", "", "", ""])
    style_sheet(ws4, [22, 52, 12, 50, 12, 10, 10, 14, 30], max(len(fb_seeds), 1))

    # -------- Codebook
    ws5 = wb.create_sheet("Codebook")
    cb = [
        ["欄位 Field", "說明 Definition"],
        ["actor_type_flag", "自動旗標（僅供審核，未排除任何資料）: env_org = 疑似環保團體; developer_industry = 疑似光電/風電業者或系統商; gov_media = 政府或新聞媒體頻道; none = 未命中任何規則 → 較可能是一般行為者"],
        ["flag_evidence", "頻道名稱/簡介中觸發旗標的字串，用於人工覆核"],
        ["source", "seed = 你的原始清單; channel_scan = 種子頻道上傳清單掃描; keyword_search = 關鍵字搜尋發現"],
        ["stance_coding", "人工編碼欄（建議值: positive / negative / mixed / neutral / promotional）——工具不做立場判斷，由你分析"],
        ["query_or_seed", "來源查詢字串或種子行為者名稱"],
        ["duration", "ISO-8601 格式 (PT5M30S = 5分30秒)"],
        ["transcript_status", "ok = 已轉錄; skipped = 私人/已下架等無法下載; error = 下載或轉錄失敗（見 transcript 欄錯誤訊息）"],
        ["transcript", "本機 Whisper 轉錄逐字稿（見 youtube_collector.py transcribe 指令），status 非 ok 時顯示錯誤訊息"],
        ["注意 Note", "search.list 每頁 100 quota units；channel_scan 與 enrich 幾乎免費。發現新行為者後，把頻道加入 seeds.csv 用 channels 模式深挖。"],
        ["— Ownership 分頁 —", ""],
        ["emails / agency_lines", "從頻道簡介＋所有已蒐集影片描述中擷取的商務信箱與『合作邀約/經紀/窗口』原文行——這是創作者公開給合作方的接觸點"],
        ["registry_matches", "以公司名候選查詢經濟部商工登記開放資料 (data.gcis.nat.gov.tw) 的結果，格式：公司名稱|統編|負責人|狀態。負責人即法律上的 people in charge。需加 --registry 參數"],
        ["mcn_agency_mentions", "命中已知台灣 MCN/經紀公司/唱片公司清單（見 ownership.py KNOWN_AGENCIES，可自行擴充）——提及≠簽約，僅為線索"],
        ["access_route / outreach_status", "人工欄位：規劃接觸路徑（直接信箱/經紀公司/共同人脈）與接洽進度，重跑工具時會保留"],
        ["查證 Verify", "registry 為模糊比對，可能命中同名公司；用 twincn_search 連結或 findbiz.nat.gov.tw 覆核統編與負責人後再使用"],
    ]
    for row in cb:
        ws5.append(row)
    style_sheet(ws5, [20, 110], len(cb) - 1)
    for row in ws5.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)

    wb.save(path)
