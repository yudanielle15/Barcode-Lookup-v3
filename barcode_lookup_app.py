"""Biomarker Sample Barcode Scanner - v3

Changes from v2 (barcode_lookup_app.py):
1. Full-screen layout that fits the window with no page scrolling.
   Left panel: file, scanner, counts, unmatched list, download.
   Right panel: matched table, sized to the window height.
2. The matched table shows only Screen ID, Visit, Barcode, Sample Name, Sample Type.
3. Auto-submit. The scanner box buffers every scan in the browser.
   When scanning pauses, the whole batch is sent and processed at once.
   Python never clears the box mid-scan, so fast multi-scans are not lost.
   Turn "Auto-submit" off to get the old flow (bubbles + Process button).

Needs streamlit >= 1.52 (st.components.v2).
"""

from functools import partial
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title="Biomarker Barcode Scanner", layout="wide",
                   initial_sidebar_state="collapsed")

# Columns shown in the matched table, in this order.
DISPLAY_COLS = ["Screen ID", "Visit", "Barcode", "Sample Name", "Sample Type"]
HIGHLIGHT_COLS = ["Screen ID", "Visit", "Sample Name"]
IDLE_MS = 400  # pause after the last scan before a batch is sent

# -------------------------------
# Full-screen CSS: no header, tight padding, no page scroll
# -------------------------------
st.markdown("""
<style>
header[data-testid="stHeader"], footer, #MainMenu,
[data-testid="stToolbar"], [data-testid="stDecoration"] {display: none !important;}
html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"] {overflow: hidden !important;}
.block-container, [data-testid="stMainBlockContainer"] {
    padding: 1.6rem 1.2rem 0 1.2rem !important; max-width: 100% !important;}
[data-testid="stVerticalBlock"] {gap: 0.45rem;}
.app-title {font-size: 1.4rem; font-weight: 700; line-height: 1.8rem; margin: 0; padding-bottom: 0.6rem;}
.panel-title {font-size: 1.05rem; font-weight: 600; line-height: 1.6rem; margin: 0; padding-bottom: 0.5rem;}
[data-testid="stFileUploaderDropzone"] {padding: 0.5rem 0.8rem;}
[data-testid="stMetricValue"] {font-size: 1.6rem;}
.file-pill {background: #eef3fb; border-radius: 6px; padding: 0.4rem 0.6rem; font-size: 0.9rem;}
</style>
""", unsafe_allow_html=True)

# -------------------------------
# Scanner component: buffers scans in the browser, sends a batch after a pause.
# Also reports the window height so the table can fill the screen.
# -------------------------------
SCANNER_CSS = """
.scan-wrap {display: flex; flex-direction: column; gap: 4px; font-family: sans-serif;}
.scan-wrap input {font-size: 1.15rem; padding: 0.55rem 0.7rem; border-radius: 8px;
    border: 2px solid var(--st-primary-color, #ff4b4b); outline: none; width: 100%; box-sizing: border-box;}
.scan-wrap .hint {font-size: 0.8rem; color: #666;}
"""

SCANNER_JS = """
export default function(component) {
    const { parentElement, setTriggerValue, setStateValue, data } = component;
    const idle = (data && data.idle_ms) || 400;

    // Report window height (for sizing the table) now and on resize.
    const reportHeight = () => setStateValue('vh', window.innerHeight);
    reportHeight();
    window.addEventListener('resize', reportHeight);

    let wrap = parentElement.querySelector('.scan-wrap');
    if (!wrap) {
        wrap = document.createElement('div');
        wrap.className = 'scan-wrap';
        wrap.innerHTML = '<input type="text" autocomplete="off" spellcheck="false" ' +
            'placeholder="Click here, then scan (or type + Enter)" />' +
            '<div class="hint">Ready.</div>';
        parentElement.appendChild(wrap);
    }
    const input = wrap.querySelector('input');
    const hint = wrap.querySelector('.hint');

    let queue = [];
    let timer = null;
    let batchNo = 0;

    const flush = () => {
        timer = null;
        if (!queue.length) return;
        batchNo += 1;
        const batch = queue;
        queue = [];
        hint.textContent = 'Sent ' + batch.length + ' barcode(s).';
        setTriggerValue('batch', { id: Date.now() + '-' + batchNo, barcodes: batch });
    };

    const onKey = (e) => {
        if (e.key === 'Enter' || e.key === 'Tab') {
            e.preventDefault();
            const v = input.value.trim();
            input.value = '';
            if (v) {
                queue.push(v);
                hint.textContent = queue.length + ' scanned, waiting for pause...';
            }
            if (timer) clearTimeout(timer);
            timer = setTimeout(flush, idle);
        }
    };
    input.addEventListener('keydown', onKey);
    input.focus();

    return () => {
        input.removeEventListener('keydown', onKey);
        window.removeEventListener('resize', reportHeight);
        if (timer) { clearTimeout(timer); flush(); }
    };
}
"""

scanner = st.components.v2.component("barcode_scanner_v3", css=SCANNER_CSS, js=SCANNER_JS)

# -------------------------------
# Session state
# -------------------------------
defaults = {
    "df": None,                # full sample sheet
    "file_bytes": None,        # original upload, for the formatted download
    "file_name": None,
    "barcode_tags": [],        # queued barcodes (auto-submit off)
    "matched": [],             # matched barcodes, in scan order
    "unmatched": [],           # unmatched barcodes, in scan order
    "last_batch_id": None,
    "message": "",
    "change_file": False,
}
for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value


def norm_barcode(v) -> str:
    """Barcode as text; 12345.0 -> '12345'."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def find_col(df: pd.DataFrame, wanted: str):
    """Match a column name ignoring case, spaces and underscores."""
    key = wanted.lower().replace(" ", "").replace("_", "")
    for c in df.columns:
        if str(c).lower().replace(" ", "").replace("_", "") == key:
            return c
    return None


def load_file(name: str, data: bytes):
    try:
        df = pd.read_excel(BytesIO(data))
    except Exception as e:  # noqa: BLE001
        st.error(f"Failed to read Excel: {e}")
        return
    bc = find_col(df, "Barcode")
    if bc is None:
        st.error("Excel must contain a 'Barcode' column.")
        return
    if bc != "Barcode":
        df = df.rename(columns={bc: "Barcode"})
    df["Barcode"] = df["Barcode"].map(norm_barcode)
    if "Scan_Status" not in df.columns:
        df["Scan_Status"] = ""
    df["Scan_Status"] = df["Scan_Status"].fillna("")
    st.session_state.update(df=df, file_bytes=data, file_name=name, matched=[],
                            unmatched=[], message="File loaded. Ready to scan.",
                            change_file=False)


def process(barcodes):
    df = st.session_state.df
    if df is None:
        st.session_state.message = "Upload an Excel file first."
        return
    known = set(df["Barcode"])
    new_m, new_u, dup = 0, 0, 0
    for b in barcodes:
        b = norm_barcode(b)
        if not b:
            continue
        if b in st.session_state.matched or b in st.session_state.unmatched:
            dup += 1
            continue
        if b in known:
            st.session_state.matched.append(b)
            new_m += 1
        else:
            st.session_state.unmatched.append(b)
            new_u += 1
    df.loc[df["Barcode"].isin(st.session_state.matched), "Scan_Status"] = "Matched"
    msg = f"Last batch: {new_m} matched, {new_u} unmatched"
    if dup:
        msg += f", {dup} already scanned"
    st.session_state.message = msg + "."


def build_download(file_bytes: bytes, status_map: dict) -> bytes:
    """Runs only when Download is clicked (not on every scan)."""
    wb = load_workbook(BytesIO(file_bytes))
    ws = wb.active
    barcode_col = scan_status_col = None
    for idx, cell in enumerate(ws[1], 1):
        h = str(cell.value or "").lower().replace(" ", "").replace("_", "")
        if h == "barcode":
            barcode_col = idx
        elif h == "scanstatus":
            scan_status_col = idx
    if scan_status_col is None:
        scan_status_col = ws.max_column + 1
        ws.cell(row=1, column=scan_status_col, value="Scan_Status")
    for row in ws.iter_rows(min_row=2):
        b = norm_barcode(row[barcode_col - 1].value)
        if b in status_map and status_map[b]:
            row[scan_status_col - 1].value = status_map[b]
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def process_queue():
    process(st.session_state.barcode_tags)
    st.session_state.barcode_tags = []


def clear_results():
    if st.session_state.df is not None:
        st.session_state.df["Scan_Status"] = ""
    st.session_state.update(matched=[], unmatched=[], barcode_tags=[], message="Results cleared.")


# -------------------------------
# Layout: left = controls, right = matched table
# -------------------------------
left, right = st.columns([1, 2.3], gap="medium")

with left:
    st.markdown("<div class='app-title'>🔬 Biomarker Barcode Scanner</div>", unsafe_allow_html=True)

    # File: show the uploader only until a file is loaded.
    if st.session_state.df is None or st.session_state.change_file:
        up = st.file_uploader("Upload sample Excel", type=["xlsx"])
        if up is not None and up.name != st.session_state.file_name:
            load_file(up.name, up.getvalue())
            st.rerun()
    else:
        f1, f2 = st.columns([3, 1])
        f1.markdown(f"<div class='file-pill'>📁 {st.session_state.file_name} "
                    f"({len(st.session_state.df)} rows)</div>", unsafe_allow_html=True)
        if f2.button("Change", use_container_width=True):
            st.session_state.change_file = True
            st.rerun()

    auto = st.toggle("Auto-submit (process each scan batch automatically)", value=True)

    result = scanner(key="scanner", data={"idle_ms": IDLE_MS},
                     on_batch_change=lambda: None, on_vh_change=lambda: None)
    batch = result.batch if result is not None else None
    if batch and batch.get("id") != st.session_state.last_batch_id:
        st.session_state.last_batch_id = batch["id"]
        if auto:
            process(batch.get("barcodes", []))
        else:
            for b in batch.get("barcodes", []):
                b = norm_barcode(b)
                if b and b not in st.session_state.barcode_tags:
                    st.session_state.barcode_tags.append(b)

    if not auto:
        if st.session_state.barcode_tags:
            st.session_state.barcode_tags = st.multiselect(
                "Queued barcodes (click x to remove):",
                options=st.session_state.barcode_tags,
                default=st.session_state.barcode_tags)
        st.button("🚀 Process queued barcodes", on_click=process_queue,
                  use_container_width=True)

    m1, m2 = st.columns(2)
    m1.metric("✅ Matched", len(st.session_state.matched))
    m2.metric("❌ Unmatched", len(st.session_state.unmatched))
    if st.session_state.message:
        st.caption(st.session_state.message)

    if st.session_state.unmatched:
        st.markdown("**Unmatched barcodes** (scan order)")
        n = len(st.session_state.unmatched)
        st.code("\n".join(st.session_state.unmatched), language=None,
                height=min(40 + 24 * n, 170))

    b1, b2 = st.columns(2)
    if st.session_state.df is not None:
        b1.download_button(
            "💾 Download Excel",
            partial(build_download, st.session_state.file_bytes,
                    st.session_state.df.set_index("Barcode")["Scan_Status"].to_dict()),
            file_name=Path(st.session_state.file_name).stem + "_Scanned.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True)
    b2.button("🧹 Clear results", on_click=clear_results, use_container_width=True)

with right:
    vh = (result.vh if result is not None else None) or 900
    table_h = max(250, int(vh) - 95)
    st.markdown(f"<div class='panel-title'>🔹 Matched Samples ({len(st.session_state.matched)})</div>",
                unsafe_allow_html=True)
    df = st.session_state.df
    if df is None:
        st.info("⬅️ Upload an Excel file to begin.")
    else:
        cols = [c for c in (find_col(df, n) for n in DISPLAY_COLS) if c is not None]
        missing = [n for n in DISPLAY_COLS if find_col(df, n) is None]
        order = {b: i for i, b in enumerate(st.session_state.matched)}
        shown = df[df["Barcode"].isin(order)].copy()
        shown["_o"] = shown["Barcode"].map(order)
        shown = shown.sort_values("_o")[cols]  # same order as scanned
        hl = {find_col(df, n) for n in HIGHLIGHT_COLS}
        st.dataframe(
            shown.style.apply(lambda row: ["background-color: yellow" if c in hl else ""
                                           for c in row.index], axis=1),
            use_container_width=True, hide_index=True, height=table_h)
        if missing:
            st.caption("Not in this file: " + ", ".join(missing))
