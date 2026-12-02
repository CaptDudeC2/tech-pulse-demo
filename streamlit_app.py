"""Tech Pulse - DEMO build for Dark Shift.

Same reporting as the live Tech Pulse app, running on bundled fictional
example data (Anytown USA Auto Group - a made-up dealership) instead of a
live Google Sheet. Renders per-technician efficiency (clock vs flag
hours) plus MPVI and video performance: current pay week and
month-to-date.

All names, hours and RO counts in demo_data/ are invented. Nothing
in this app is real shop data.

Dark tech theme. Table header colors are sampled from the workbook so the
app matches the sheet.

This app is READ ONLY - all editing stays in the Google Sheet.
"""

import pathlib
import io
from datetime import datetime

import openpyxl
import pandas as pd
import streamlit as st

DEMO_DIR = pathlib.Path(__file__).parent / "demo_data"

# Demo build: no live audit pipeline. The Shop Videos tab shows
# the empty state; sample videos are not bundled.

EFFICIENCY_GOAL = 1.0  # 100% flag / clock
MEDIA_GOAL = 0.80      # 80% MPVI / video

# Both tabs share the same dark tech scheme (sampled from the workbook's
# Efficiency tab, with the pink headers swapped for dark steel).
EFF_STYLE = {"title_bg": "#17171A", "title_fg": "#C9CDD4",
             "head_bg": "#1E1E21", "head_fg": "#C9CDD4",
             "total_bg": "#26262A", "total_fg": "#F26B3A"}
MEDIA_STYLE = dict(EFF_STYLE)

TABLE_CSS = """
<style>
.tp-wrap{border:1px solid #2E2E33;border-radius:12px;overflow:hidden;
  margin:0 0 1.6rem 0;box-shadow:0 0 22px rgba(201,205,212,.08)}
table.tp{width:100%;border-collapse:collapse;font-variant-numeric:tabular-nums}
table.tp td.tp-title{font-weight:800;letter-spacing:.14em;text-transform:uppercase;
  font-size:.82rem;padding:.7rem .9rem}
table.tp th{font-weight:700;letter-spacing:.09em;text-transform:uppercase;
  font-size:.74rem;padding:.6rem .9rem;text-align:left}
table.tp tbody td{background:#101012;color:#EFE7D6;padding:.55rem .9rem;
  border-top:1px solid #232327;font-size:.92rem}
table.tp td.num{text-align:right;font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace}
table.tp tr.tp-total td{font-weight:800;border-top:1px solid #2c2c2c}
.tp-ok{color:#2fe07c;font-weight:700}
.tp-miss{color:#ff6161;font-weight:700}
</style>
"""


@st.cache_data(ttl=300)
def load_demo_csv(name):
    """Load one bundled example-data CSV as a dataframe of strings."""
    return pd.read_csv(DEMO_DIR / name, dtype=str).fillna("")


def load_video_manifest():
    """Demo build: no sample videos bundled, so the tab shows its
    empty state. The live app loads the RO audit video manifest."""
    return pd.DataFrame(columns=["date", "ro", "file_id", "filename"])


def load_ro_tech():
    """Demo build: no RO audit workbook, so no RO-to-tech map."""
    return {}


def _followed_by_header(rows, j):
    """True when the next non-blank row after rows[j] is a header row."""
    k = j + 1
    while k < len(rows) and not any(rows[k]):
        k += 1
    return k < len(rows) and (rows[k][0] if rows[k] else "").lower() == "technician"


def parse_sections(df):
    """Split a tab into labelled sections.

    Each section has a label row (e.g. 'Current Pay Week 09.23.2026'),
    a 'Technician' header row, data rows, and an optional 'Total ...' row.

    Roster-edit safe: a row left blank by a removed technician (name
    cleared instead of the row deleted) does NOT end the section —
    collection stops only at the section's Total row, the next
    section's header, or the end of the tab. A departed tech can
    therefore never take everyone listed below them down with them.
    """
    rows = [[str(c).strip() for c in r] for r in df.values.tolist()]
    sections = []
    label = ""
    i = 0
    n = len(rows)
    while i < n:
        cells = rows[i]
        first = cells[0] if cells else ""
        if first.lower() != "technician":
            if first:
                label = first
            i += 1
            continue
        columns = cells
        sec_label = label
        label = ""
        data, total = [], None
        i += 1
        while i < n:
            cells = rows[i]
            first = cells[0] if cells else ""
            if first.lower() == "technician":
                break  # next section's header; this one had no Total row
            if any(c.lower().startswith("total") for c in cells if c):
                total = cells
                i += 1
                break
            if not any(cells):
                # Fully blank row: either a cleared-out roster row inside
                # this section or the spacer before the next section.
                # Peek at the next non-blank row to tell them apart.
                j = i + 1
                while j < n and not any(rows[j]):
                    j += 1
                if j >= n:
                    i = n
                    break
                nxt_first = rows[j][0] if rows[j] else ""
                if nxt_first.lower() == "technician" or (
                        nxt_first and _followed_by_header(rows, j)):
                    i = j  # section ended; outer loop takes it from here
                    break
                i = j  # blank was inside the section; resume at rows[j]
                continue
            if not first:
                # Name cleared but values remain: skip the row, keep
                # collecting the rest of the section.
                i += 1
                continue
            data.append(cells)
            i += 1
        sections.append({"label": sec_label, "columns": columns,
                         "rows": data, "total": total})
    return sections


def to_num(s):
    """Parse '31.72' or '93%' into a float (percent -> fraction)."""
    t = str(s).replace(",", "").strip()
    try:
        if t.endswith("%"):
            return float(t[:-1]) / 100.0
        return float(t)
    except (ValueError, TypeError):
        return 0.0


def efficiency_frame(section):
    """Build the efficiency display frame; efficiency = flag / clock."""
    recs = []
    for cells in section["rows"]:
        tech = cells[0]
        clock = to_num(cells[1]) if len(cells) > 1 else 0.0
        flag = to_num(cells[2]) if len(cells) > 2 else 0.0
        eff = (flag / clock) if clock > 0 else 0.0
        recs.append({"Technician": tech, "Clock Hrs": clock,
                     "Flag Hrs": flag, "Efficiency": eff})
    return pd.DataFrame(recs)


def _count(s):
    """Parse a closed-RO count cell; blank/missing -> None (not tracked)."""
    t = str(s).strip() if s is not None else ""
    if not t:
        return None
    try:
        return int(float(t.replace(",", "")))
    except (ValueError, TypeError):
        return None


def media_frame(section):
    """Build the MPVI/video display frame (values already percentages).

    The MTD section also carries each tech's closed-RO count (sheet
    column D, 'Closed ROs - MTD'). A count of 0 means the percentage
    does not exist for that window - the display shows a dash, not 0%.
    Counts are None where the sheet does not track them (the pay-week
    block), and those sections keep the plain percentage rendering.
    """
    recs = []
    for cells in section["rows"]:
        recs.append({"Technician": cells[0],
                     "Video": to_num(cells[1]) if len(cells) > 1 else 0.0,
                     "MPVI": to_num(cells[2]) if len(cells) > 2 else 0.0,
                     "ClosedROs": _count(cells[3]) if len(cells) > 3 else None})
    return pd.DataFrame(recs)


DASH = "—"


def media_cell(value, count):
    """One MPVI/video cell: a dash when the tech closed no ROs."""
    if count is not None and count == 0:
        return DASH
    return colored(f"{value:.0%}", value >= MEDIA_GOAL)


def media_rollup(df, col):
    """Shop rollup for one media column.

    RO-weighted when closed-RO counts are tracked (the MTD block):
    sum of per-tech (pct x closed ROs) over total closed ROs, matching
    Tekion's headline figure - never an average of percentages. Falls
    back to the plain mean where counts are not tracked (pay week).
    Returns None when counts are tracked but the shop closed no ROs.
    """
    if len(df) and df["ClosedROs"].notna().any():
        total = df["ClosedROs"].sum()
        if not total:
            return None
        return float((df[col] * df["ClosedROs"].fillna(0)).sum() / total)
    return float(df[col].mean()) if len(df) else 0.0


def media_rollup_cell(value):
    """Render a media_rollup result (None = no closed ROs shop-wide)."""
    if value is None:
        return DASH
    return colored(f"{value:.0%}", value >= MEDIA_GOAL)


def colored(text, ok):
    """Wrap a value in a green/red span for the dark theme."""
    return f'<span class="{"tp-ok" if ok else "tp-miss"}">{text}</span>'


def styled_table(title, headers, body, total, pal):
    """Render a dark tech table with the sheet's header colors.

    body: list of rows; each row is a list of HTML cell strings
          (first column is the label, the rest render right-aligned).
    total: optional totals row in the same shape.
    pal: dict of title_bg/title_fg/head_bg/head_fg/total_bg/total_fg.
    """
    n = len(headers)
    head = "".join(
        f'<th style="background:{pal["head_bg"]};color:{pal["head_fg"]}">{h}</th>'
        for h in headers)
    body_html = ""
    for row in body:
        cells = "".join(
            f'<td class="num">{c}</td>' if i else f"<td>{c}</td>"
            for i, c in enumerate(row))
        body_html += f"<tr>{cells}</tr>"
    total_html = ""
    if total:
        cells = "".join(
            f'<td class="num" style="background:{pal["total_bg"]};'
            f'color:{pal["total_fg"]}">{c}</td>' if i else
            f'<td style="background:{pal["total_bg"]};'
            f'color:{pal["total_fg"]}">{c}</td>'
            for i, c in enumerate(total))
        total_html = f'<tr class="tp-total">{cells}</tr>'
    return (
        f'<div class="tp-wrap"><table class="tp"><thead>'
        f'<tr><td colspan="{n}" class="tp-title" '
        f'style="background:{pal["title_bg"]};color:{pal["title_fg"]}">'
        f'{title}</td></tr>'
        f'<tr>{head}</tr></thead>'
        f'<tbody>{body_html}{total_html}</tbody></table></div>'
    )


def show_efficiency(section, tech_filter):
    # Hours stay in the sheet and in the math below, but are never
    # displayed: the owner does not want technicians seeing hour figures.
    df = efficiency_frame(section)
    if tech_filter != "All technicians":
        df = df[df["Technician"] == tech_filter]
    if df.empty:
        st.info("No rows for this selection.")
        return
    clock_sum = df["Clock Hrs"].sum()
    flag_sum = df["Flag Hrs"].sum()
    shop_eff = (flag_sum / clock_sum) if clock_sum else 0.0
    st.metric("Shop efficiency" if tech_filter == "All technicians" else "Efficiency",
              f"{shop_eff:.1%}", help="Total flag hours ÷ total clock hours")
    body = [[r["Technician"],
             colored(f"{r['Efficiency']:.1%}", r["Efficiency"] >= EFFICIENCY_GOAL)]
            for _, r in df.iterrows()]
    total = None
    if tech_filter == "All technicians":
        total = ["Shop total",
                 colored(f"{shop_eff:.1%}", shop_eff >= EFFICIENCY_GOAL)]
    st.markdown(styled_table(
        section["label"] or "Pay week",
        ["Technician", "Efficiency"],
        body, total, EFF_STYLE), unsafe_allow_html=True)


def show_combined(eff_sections, media_sections, tech_filter):
    """One-page combined view: WTD efficiency % + MTD video/MPVI %.

    Hours are never displayed. Efficiency comes from the pay-week
    (WTD) efficiency section; video/MPVI come from the month-to-date
    media section. Sections are matched by label, not position.
    """
    eff_wtd = next(
        (s for s in eff_sections if "pay week" in (s["label"] or "").lower()),
        eff_sections[0] if eff_sections else None)
    media_mtd = next(
        (s for s in media_sections
         if s["label"] and "pay week" not in s["label"].lower()),
        media_sections[-1] if media_sections else None)
    if eff_wtd is None or media_mtd is None:
        st.info("Combined view needs both the pay-week efficiency and "
                "the MTD MPVI/video sections.")
        return

    eff_df = efficiency_frame(eff_wtd).set_index("Technician")
    media_df = media_frame(media_mtd).set_index("Technician")
    techs = [t for t in eff_df.index if t in media_df.index]
    if tech_filter != "All technicians":
        techs = [t for t in techs if t == tech_filter]
    if not techs:
        st.info("No rows for this selection.")
        return

    # Shop-level rollups for the metric row.
    eff_all = efficiency_frame(eff_wtd)
    clock_sum = eff_all["Clock Hrs"].sum()
    flag_sum = eff_all["Flag Hrs"].sum()
    shop_eff = (flag_sum / clock_sum) if clock_sum else 0.0
    media_all = media_frame(media_mtd)
    shop_vid = media_rollup(media_all, "Video")
    shop_mpvi = media_rollup(media_all, "MPVI")

    c1, c2, c3 = st.columns(3)
    c1.metric("Shop efficiency (pay week)", f"{shop_eff:.1%}")
    c2.metric("Shop video (MTD)", DASH if shop_vid is None else f"{shop_vid:.0%}")
    c3.metric("Shop MPVI (MTD)", DASH if shop_mpvi is None else f"{shop_mpvi:.0%}")

    body = []
    for t in techs:
        e = eff_df.loc[t, "Efficiency"]
        v = media_df.loc[t, "Video"]
        m = media_df.loc[t, "MPVI"]
        n = media_df.loc[t, "ClosedROs"]
        body.append([t,
                     colored(f"{e:.1%}", e >= EFFICIENCY_GOAL),
                     media_cell(v, n),
                     media_cell(m, n)])
    total = None
    if tech_filter == "All technicians":
        total = ["Shop total",
                 colored(f"{shop_eff:.1%}", shop_eff >= EFFICIENCY_GOAL),
                 media_rollup_cell(shop_vid),
                 media_rollup_cell(shop_mpvi)]
    title = (f"{eff_wtd['label'] or 'Pay week'} · "
             f"Video/MPVI {media_mtd['label'] or 'MTD'}")
    st.markdown(styled_table(
        title,
        ["Technician", "Efficiency (WTD)", "Video (MTD)", "MPVI (MTD)"],
        body, total, EFF_STYLE), unsafe_allow_html=True)


def load_attendance_today():
    """Demo build: sample attendance notes, so the card shows its
    populated state. The live app reads today's notes from the
    Attendance Calendar sheet."""
    date_label = datetime.now().strftime("%A, %B %-d")
    return date_label, ["Marcus Bell — PTO", "Sam Ortiz — Day off"]
    rows = df.values.tolist()
    day = str(today.day)
    for i, row in enumerate(rows):
        cells = [str(c).strip() for c in row]
        for col, val in enumerate(cells):
            if val == day and i + 4 < len(rows):
                # Day-number row found; the 4 note rows sit beneath it.
                notes = []
                for k in range(1, 5):
                    note = str(rows[i + k][col]).strip()
                    if note:
                        notes.append(note)
                return date_label, notes
    return date_label, []


def show_attendance():
    """Compact today's attendance card, live from the attendance sheet."""
    date_label, notes = load_attendance_today()
    if not notes:
        st.markdown(styled_table(
            f"Attendance — {date_label}",
            ["Status"],
            [["Everyone in — no callouts or time off posted"]],
            None, EFF_STYLE), unsafe_allow_html=True)
        return
    body = [[n] for n in notes]
    st.markdown(styled_table(
        f"Attendance — {date_label}",
        ["Who's out"],
        body, None, EFF_STYLE), unsafe_allow_html=True)


def show_media(section, tech_filter):
    df = media_frame(section)
    if tech_filter != "All technicians":
        df = df[df["Technician"] == tech_filter]
    if df.empty:
        st.info("No rows for this selection.")
        return
    shop_v = media_rollup(df, "Video")
    shop_m = media_rollup(df, "MPVI")
    c1, c2 = st.columns(2)
    c1.metric("Shop video", DASH if shop_v is None else f"{shop_v:.0%}")
    c2.metric("Shop MPVI", DASH if shop_m is None else f"{shop_m:.0%}")
    body = [[r["Technician"],
             media_cell(r["Video"], r["ClosedROs"]),
             media_cell(r["MPVI"], r["ClosedROs"])]
            for _, r in df.iterrows()]
    total = None
    if tech_filter == "All technicians":
        total = ["Shop total", media_rollup_cell(shop_v),
                 media_rollup_cell(shop_m)]
    st.markdown(styled_table(
        section["label"] or "Pay week",
        ["Technician", "Video", "MPVI"],
        body, total, MEDIA_STYLE), unsafe_allow_html=True)


st.set_page_config(page_title="Tech Pulse - Demo", page_icon="📈", layout="wide")
st.title("📈 Tech Pulse — Demo")
st.caption("Example data from a fictional dealership (Anytown USA Auto Group). All names, hours and RO counts are made up — nothing here is real shop data.")
st.markdown(TABLE_CSS, unsafe_allow_html=True)

top_col, _ = st.columns([1, 6])
if top_col.button("↻ Refresh now"):
    st.cache_data.clear()
    st.rerun()

try:
    eff_sections = parse_sections(load_demo_csv("efficiency.csv"))
    media_sections = parse_sections(load_demo_csv("mpvi_video.csv"))
except Exception as exc:
    st.error(f"Couldn't load the workbook (is the sheet shared 'Anyone with the link'?): {exc}")
    st.stop()

techs = []
for sec in eff_sections:
    techs += [r[0] for r in sec["rows"] if r and r[0] not in techs]

tech_filter = st.selectbox("Technician", ["All technicians"] + techs)

tab_combined, tab_eff, tab_media, tab_videos, tab_about = st.tabs(
    ["📊 Combined", "🎯 Efficiency", "🎥 MPVI / Videos", "🎬 Shop Videos", "❓ How It Works"])

with tab_combined:
    st.caption("Efficiency: pay week · Video/MPVI: month-to-date. "
               "Goals: 100% efficiency, 80% video/MPVI.")
    show_combined(eff_sections, media_sections, tech_filter)
    show_attendance()

with tab_eff:
    st.caption("Goal: 100% efficiency.")
    for sec in eff_sections:
        show_efficiency(sec, tech_filter)

with tab_media:
    st.caption("Goal: 80% or better on MPVI and videos.")
    for sec in media_sections:
        show_media(sec, tech_filter)

with tab_videos:
    st.caption("The whole shop's walkaround videos — watch and learn "
               "from each other's inspections.")
    st.caption("Pick one video from the list. Only one player loads at a "
               "time so the page stays light on phones.")
    if st.button("Refresh data", key="refresh_videos"):
        st.cache_data.clear()
        st.rerun()
    try:
        manifest = load_video_manifest()
        ro_tech = load_ro_tech()
    except Exception as exc:
        st.error(f"Couldn't load the videos: {exc}")
    else:
        if manifest.empty:
            st.info("No videos yet — they appear after the morning audit run.")
        else:
            manifest = manifest.sort_values(
                ["date", "ro"], ascending=[False, True]
            ).reset_index(drop=True)
            entries = []
            for date, group in manifest.groupby("date", sort=False):
                date_str = datetime.strptime(date, "%Y-%m-%d").strftime(
                    "%m/%d/%Y")
                for _, row in group.iterrows():
                    entries.append((date_str, row))
            labels = []
            for date_str, row in entries:
                tech = ro_tech.get(str(row["ro"]).strip(), "")
                text = f"{date_str} · RO {row['ro']}"
                if tech:
                    text += f" — {tech}"
                labels.append(text)
            choice = st.selectbox(
                "Video", range(len(labels)),
                format_func=lambda i: labels[i],
                key="shop_video_pick")
            date_str, row = entries[choice]
            tech = ro_tech.get(str(row["ro"]).strip(), "")
            header = f"**RO {row['ro']}**"
            if tech:
                header += f" — {tech}"
            st.markdown(f"{header} · {date_str}")
            st.components.v1.iframe(
                f"https://drive.google.com/file/d/{row['file_id']}/preview",
                height=420,
            )

with tab_about:
    st.markdown(
        """
- **Efficiency** = flag (billed) hours ÷ clock (worked) hours, per technician.
- **MPVI / Videos** = share of the tech's ROs with an MPVI and a customer-facing video.
- **—** next to a tech's Video/MPVI means they have no closed ROs in that
  window yet, so no percentage exists — it is not a missed video. Shop
  Video/MPVI (MTD) is weighted by closed ROs, matching Tekion.
- Each tab shows the **current pay week** on top and **month-to-date** below.
 - **Demo build:** the numbers here come from the bundled example files
  in `demo_data/` — a fictional shop (Anytown USA Auto Group) with eight
  invented technicians. The live app reads the same tables from the
  Service Pulse workbook and refreshes every 5 minutes. Use
  **↻ Refresh now** any time.
 - **Shop Videos** on the live app shows the actual walkaround videos
  from the daily RO audit. This demo has no sample videos bundled, so
  the tab shows its empty state.
- Everything here is read-only. Edits happen in the Google Sheet.
        """)
