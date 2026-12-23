"""
Karhutla Toxic Guard - Versi Streamlit Lengkap (4 Modul)
Menyelaraskan seluruh tampilan "Gambut & Asap" dan 4 modul aplikasi lokal Flask:
1. Uji Komentar MNB
2. Eksplorasi & Pelabelan (2.791 komentar)
3. Batch CSV & YouTube
4. Evaluasi & Latih Ulang Model MNB
"""
from __future__ import annotations

import csv
import html
import io
import math
import os
import re
import sys
import tempfile

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from filter_dan_prelabel import filter_dataset
from ml.modeling import DEFAULT_MODEL_DIR, MNBClassifierService, train_and_evaluate
from scrape_komentar_youtube import (
    extract_video_id,
    fetch_via_downloader,
    fetch_via_youtube_api,
)

DATASET_CSV = os.path.join(BASE_DIR, "dataset_tahap1_filtered.csv")

st.set_page_config(
    page_title="Klasifikasi Komentar Toxic Karhutla - Multinomial Naive Bayes",
    layout="wide",
    initial_sidebar_state="expanded",
)

PRESETS = {
    "Serangan personal": "Ferry dungu sang provokator",
    "Kemarahan isu karhutla": "Memang biadab., mari kita terus angkat dan usut soal karhutla",
    "Kesaksian relawan Kalteng": (
        "Main ke Kalteng bang, di sinilah titik api terbanyak sekalimantan, "
        "kami sebagai relawan udah mulai kelelahan memadamkan api siang malam"
    ),
    "Negasi (gak bodoh)": "Komentar warga Kalimantan ini gak bodoh dan jangan diabaikan oleh pemerintah",
}

COMMENT_COLS = (
    "komentar_asli", "komentar", "comment", "text",
    "isi_komentar", "isi", "content", "ulasan",
)
AUTHOR_COLS = ("author", "penulis", "username", "akun", "user", "nama")

CM_TEXT = {
    "tp": "True Positive (TP): Komentar toxic yang berhasil ditangkap model sebagai Toxic.",
    "fn": "False Negative (FN): Komentar toxic yang lolos dan salah diklasifikasikan sebagai Non-Toxic.",
    "fp": "False Positive (FP): Komentar non-toxic (misalnya kritik pedas soal asap) yang ikut ditandai Toxic.",
    "tn": "True Negative (TN): Komentar aman yang tepat diklasifikasikan sebagai Non-Toxic.",
}

# ---------- Gaya Visual "Gambut & Asap" (identik dengan versi lokal Flask) ----------
st.markdown(
    """
    <style>
      @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;600&display=swap');

      html, body, [class*="css"] {
        font-family: "Plus Jakarta Sans", "Segoe UI", system-ui, sans-serif;
        color: #16241d;
      }
      .stApp {
        background-color: #edf0ea;
      }
      [data-testid="stSidebar"] {
        background-color: #0f2a20;
        border-right: 1px solid rgba(255, 255, 255, 0.08);
      }
      [data-testid="stSidebar"] * {
        color: #dfe8e1 !important;
      }
      [data-testid="stSidebar"] .stRadio label {
        padding: 8px 10px;
        border-radius: 8px;
        transition: background-color 140ms ease;
      }
      [data-testid="stSidebar"] .stRadio label:hover {
        background-color: rgba(159, 210, 122, 0.12);
      }
      .sidebar-pill {
        display: inline-block;
        padding: 4px 10px;
        border-radius: 6px;
        background: rgba(159, 210, 122, 0.16);
        border: 1px solid rgba(159, 210, 122, 0.4);
        color: #d6f0c2 !important;
        font-family: "IBM Plex Mono", monospace;
        font-size: 12px;
        font-weight: 600;
        margin-top: 6px;
      }
      .sidebar-meta {
        background: rgba(255, 255, 255, 0.06);
        border: 1px solid rgba(255, 255, 255, 0.12);
        border-radius: 10px;
        padding: 12px;
        font-size: 12.5px;
        line-height: 1.55;
      }
      .kpi-card {
        background: #ffffff;
        border: 1px solid #dce2d9;
        border-radius: 12px;
        padding: 14px 16px;
        height: 100%;
      }
      .kpi-lbl {
        font-size: 12.5px;
        color: #5e6b63;
        font-weight: 500;
      }
      .kpi-val {
        font-size: 22px;
        font-weight: 700;
        color: #16241d;
        margin-top: 4px;
        font-variant-numeric: tabular-nums;
      }
      .kpi-sub {
        font-size: 12px;
        color: #5e6b63;
        margin-top: 2px;
      }
      .kpi-bar-track {
        width: 100%;
        height: 6px;
        background: #edf0ea;
        border-radius: 999px;
        margin-top: 8px;
        overflow: hidden;
      }
      .kpi-bar-fill {
        height: 100%;
        background: #23774a;
        border-radius: 999px;
      }
      .panel-card {
        background: #ffffff;
        border: 1px solid #dce2d9;
        border-radius: 14px;
        padding: 18px 20px;
      }
      .verdict-box {
        border-radius: 12px;
        padding: 16px 18px;
        margin-bottom: 14px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        gap: 12px;
        flex-wrap: wrap;
      }
      .verdict-toxic {
        background: #fdefe9;
        border: 1px solid #f4c2ad;
        color: #c2330b;
      }
      .verdict-safe {
        background: #e9f5ec;
        border: 1px solid #b3dbc1;
        color: #23774a;
      }
      .verdict-neutral {
        background: #f4f6f2;
        border: 1px solid #dce2d9;
        color: #5e6b63;
      }
      .verdict-main {
        font-size: 22px;
        font-weight: 700;
        letter-spacing: -0.01em;
      }
      .verdict-log {
        font-family: "IBM Plex Mono", monospace;
        font-size: 18px;
        font-weight: 700;
      }
      .prob-row {
        margin-bottom: 12px;
      }
      .prob-head {
        display: flex;
        justify-content: space-between;
        font-size: 13px;
        margin-bottom: 4px;
      }
      .prob-track {
        width: 100%;
        height: 9px;
        background: #edf0ea;
        border-radius: 999px;
        overflow: hidden;
      }
      .prob-fill-tox {
        height: 100%;
        background: #e0481b;
        border-radius: 999px;
      }
      .prob-fill-safe {
        height: 100%;
        background: #2f9a60;
        border-radius: 999px;
      }
      .prep-step {
        display: flex;
        gap: 10px;
        align-items: flex-start;
        margin-bottom: 8px;
        font-size: 13px;
      }
      .prep-num {
        width: 22px;
        height: 22px;
        border-radius: 999px;
        border: 1px solid #c3ccc0;
        background: #f4f6f2;
        color: #5e6b63;
        font-size: 11.5px;
        font-weight: 600;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        flex-shrink: 0;
        margin-top: 2px;
      }
      .mono-val {
        font-family: "IBM Plex Mono", monospace;
        font-size: 12.5px;
        color: #415148;
        word-break: break-word;
      }
      .tok-chip {
        display: inline-block;
        padding: 4px 10px;
        margin: 0 6px 6px 0;
        border-radius: 7px;
        font-family: "IBM Plex Mono", monospace;
        font-size: 12.5px;
        font-weight: 600;
        border: 1px solid;
      }
      .tok-t { color: #c2330b; background: #fdefe9; border-color: #f4c2ad; }
      .tok-s { color: #23774a; background: #e9f5ec; border-color: #b3dbc1; }
      .tok-n { color: #5e6b63; background: #f4f6f2; border-color: #dce2d9; }
      .cm-grid {
        display: grid;
        grid-template-columns: 115px 1fr 1fr;
        gap: 8px;
        align-items: center;
        margin-top: 8px;
      }
      .cm-box {
        border-radius: 10px;
        padding: 14px 10px;
        text-align: center;
        border: 1px solid #dce2d9;
        background: #f4f6f2;
      }
      .cm-tp { background: #fdefe9; border-color: #f4c2ad; color: #c2330b; }
      .cm-tn { background: #e9f5ec; border-color: #b3dbc1; color: #23774a; }
      .cm-num {
        font-family: "IBM Plex Mono", monospace;
        font-size: 22px;
        font-weight: 700;
        margin-top: 2px;
      }
      .waffle-grid {
        display: grid;
        grid-template-columns: repeat(20, minmax(0, 1fr));
        gap: 3px;
        margin-top: 8px;
      }
      .waffle-cell {
        height: 12px;
        border-radius: 2px;
      }
      .feat-row {
        margin-bottom: 8px;
      }
      .feat-head {
        display: flex;
        justify-content: space-between;
        font-family: "IBM Plex Mono", monospace;
        font-size: 12.5px;
        margin-bottom: 3px;
      }
      .stButton > button[kind="primary"] {
        background-color: #16241d;
        border-color: #16241d;
        color: #ffffff;
      }
      .stButton > button[kind="primary"]:hover {
        background-color: #26392f;
        border-color: #26392f;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


def fmt_pct(x: float) -> str:
    return f"{float(x) * 100:.1f}".replace(".", ",") + "%"


def fmt_int(n: int) -> str:
    return f"{int(n):,}".replace(",", ".")


@st.cache_resource(show_spinner="Memuat model Multinomial Naive Bayes...")
def load_base_classifier() -> MNBClassifierService:
    svc = MNBClassifierService(model_dir=DEFAULT_MODEL_DIR)
    if svc.get_report() is None:
        st.error("Berkas model tidak ditemukan di folder models/.")
        st.stop()
    return svc


@st.cache_data(show_spinner=False)
def load_initial_dataset() -> list[dict]:
    if not os.path.exists(DATASET_CSV):
        return []
    rows: list[dict] = []
    with open(DATASET_CSV, "r", encoding="utf-8-sig", newline="") as f:
        for raw in csv.DictReader(f):
            row = dict(raw)
            row["no"] = int(raw.get("no") or 0)
            row["no_mentah"] = int(raw.get("no_mentah") or 0)
            row["like_count"] = int(float(raw.get("like_count") or 0))
            lbl = (raw.get("label") or "").strip().lower()
            row["label"] = lbl if lbl in ("toxic", "non_toxic") else ""
            rows.append(row)
    return rows


def get_classifier() -> MNBClassifierService:
    if "active_classifier" not in st.session_state:
        st.session_state.active_classifier = load_base_classifier()
    return st.session_state.active_classifier


def get_dataset_rows() -> list[dict]:
    if "dataset_rows" not in st.session_state:
        st.session_state.dataset_rows = [dict(r) for r in load_initial_dataset()]
    return st.session_state.dataset_rows


def build_export_xlsx(records: list[dict], is_dataset: bool = False) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Dataset & Prediksi MNB" if is_dataset else "Hasil Klasifikasi MNB"
    cols = (
        [
            "no", "no_mentah", "video_id", "comment_id", "author", "published_at",
            "like_count", "is_reply", "komentar_asli", "saran_awal", "label",
            "kata_pemicu", "pred_label", "prob_toxic", "prob_non_toxic",
        ]
        if is_dataset
        else [
            "no", "author", "published_at", "like_count", "komentar_asli",
            "pred_label", "prob_toxic", "prob_non_toxic",
        ]
    )
    ws.append(cols)

    hdr_fill = PatternFill(start_color="0F2A20", end_color="0F2A20", fill_type="solid")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    tox_fill = PatternFill(start_color="FDEFE9", end_color="FDEFE9", fill_type="solid")
    safe_fill = PatternFill(start_color="E9F5EC", end_color="E9F5EC", fill_type="solid")

    for cell in ws[1]:
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    pred_col_idx = cols.index("pred_label") + 1
    for idx, r in enumerate(records, start=1):
        row_num = idx + 1
        pred = r.get("pred_label", "")
        for col_i, col_name in enumerate(cols, start=1):
            val = r.get(col_name, idx if col_name == "no" else "")
            c = ws.cell(row=row_num, column=col_i)
            c.value = val
            if isinstance(val, str):
                c.data_type = "s"
        pcell = ws.cell(row=row_num, column=pred_col_idx)
        if pred == "toxic":
            pcell.fill = tox_fill
        elif pred == "non_toxic":
            pcell.fill = safe_fill

    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_export_csv(records: list[dict], is_dataset: bool = False) -> bytes:
    cols = (
        [
            "no", "no_mentah", "video_id", "comment_id", "author", "published_at",
            "like_count", "is_reply", "komentar_asli", "saran_awal", "label",
            "kata_pemicu", "pred_label", "prob_toxic", "prob_non_toxic",
        ]
        if is_dataset
        else [
            "no", "author", "published_at", "like_count", "komentar_asli",
            "pred_label", "prob_toxic", "prob_non_toxic",
        ]
    )
    buf = io.StringIO()
    writer = csv.DictWriter(buf, fieldnames=cols)
    writer.writeheader()
    for idx, r in enumerate(records, start=1):
        writer.writerow({c: r.get(c, idx if c == "no" else "") for c in cols})
    return buf.getvalue().encode("utf-8-sig")


def read_upload(file, text_col: str) -> tuple[list[dict], str]:
    name = file.name.lower()
    if name.endswith(".xlsx"):
        df = pd.read_excel(file, dtype=str).fillna("")
    else:
        raw = file.getvalue()
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                df = pd.read_csv(io.StringIO(raw.decode(enc)), sep=None, engine="python", dtype=str).fillna("")
                break
            except UnicodeDecodeError:
                continue
        else:
            raise ValueError("Pengodean berkas CSV tidak dapat dibaca.")

    lower = {str(c).lower().strip(): c for c in df.columns}
    if text_col.strip():
        col = lower.get(text_col.lower().strip())
        if not col:
            raise ValueError(
                f"Kolom '{text_col.strip()}' tidak ditemukan. Kolom tersedia: {', '.join(map(str, df.columns))}"
            )
    else:
        col = next((lower[c] for c in COMMENT_COLS if c in lower), None)
        if not col:
            raise ValueError(
                f"Kolom komentar tidak ditemukan otomatis. Kolom tersedia: {', '.join(map(str, df.columns))}"
            )

    author_col = next((lower[c] for c in AUTHOR_COLS if c in lower), None)
    rows = [
        {
            "no": i,
            "author": str(r[author_col]).strip() if author_col else "",
            "published_at": "",
            "like_count": 0,
            "is_reply": False,
            "komentar_asli": str(r[col]).strip(),
        }
        for i, (_, r) in enumerate(df.iterrows(), start=1)
    ]
    return rows, str(col)


def parse_video_id(url_or_id: str) -> str:
    s = (url_or_id or "").strip()
    if not s:
        raise ValueError("URL atau ID video YouTube tidak boleh kosong.")
    try:
        return extract_video_id(s)
    except ValueError:
        m = re.search(r"youtube\.com/(?:shorts|live)/([A-Za-z0-9_-]{11})", s)
        if m:
            return m.group(1)
        if re.fullmatch(r"[A-Za-z0-9_-]{11}", s):
            return s
        raise ValueError(f"ID video YouTube tidak dikenali dari masukan: {s}")


def _set_single_text(val: str) -> None:
    st.session_state.single_text = val


def _open_in_single_tester(text: str) -> None:
    st.session_state.single_text = text
    st.session_state.nav_page = "Uji Komentar MNB"


# ---------- Inisialisasi Status Aplikasi ----------
clf = get_classifier()
report = clf.get_report()
cfg = report["config"]
ds_stats = report["dataset"]
active_scen = report["scenarios"][cfg["active_scenario"]]
dataset_rows = get_dataset_rows()

manual_tox = sum(1 for r in dataset_rows if r["label"] == "toxic")
manual_non = sum(1 for r in dataset_rows if r["label"] == "non_toxic")
manual_tot = manual_tox + manual_non
total_clean = len(dataset_rows) or ds_stats["total_used"]
manual_pct = (manual_tot / total_clean * 100) if total_clean else 0.0

if "nav_page" not in st.session_state:
    st.session_state.nav_page = "Uji Komentar MNB"

# ---------- Bilah Sisi (Sidebar) ----------
with st.sidebar:
    st.markdown("### Karhutla Toxic Guard")
    st.caption("Multinomial Naive Bayes")
    pill_txt = (
        f"MNB + SMOTE (a={cfg['alpha_opt']})"
        if cfg["active_scenario"] == "smote"
        else "MNB Standar (a=1.0)"
    )
    st.markdown(f'<div class="sidebar-pill">{html.escape(pill_txt)}</div>', unsafe_allow_html=True)
    st.write("")

    nav_options = [
        "Uji Komentar MNB",
        "Eksplorasi & Pelabelan",
        "Batch CSV & YouTube",
        "Evaluasi Model MNB",
    ]
    page = st.radio(
        "Navigasi Utama",
        nav_options,
        key="nav_page",
        label_visibility="collapsed",
    )

    st.divider()
    st.markdown(
        """
        <div class="sidebar-meta">
          <strong>Studi Kasus Skripsi</strong><br/>
          Kanal: <strong>Ferry Irwandi</strong><br/>
          Video: <code>-W8l4tLeLwY</code><br/>
          Tema: Isu Karhutla Indonesia
        </div>
        """,
        unsafe_allow_html=True,
    )

# ---------- Strip 4 Kartu KPI Atas (Identik dengan Versi Lokal) ----------
k1, k2, k3, k4 = st.columns(4)
with k1:
    st.markdown(
        f"""
        <div class="kpi-card">
          <div class="kpi-lbl">Total Data Bersih</div>
          <div class="kpi-val">{fmt_int(total_clean)}</div>
          <div class="kpi-sub">dari 3.000 mentah</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with k2:
    src_lbl = "Label Manual" if cfg["label_mode"] == "manual_only" else "Campuran"
    st.markdown(
        f"""
        <div class="kpi-card">
          <div class="kpi-lbl">Distribusi Label Aktif</div>
          <div class="kpi-val" style="font-size:18px;">{fmt_int(ds_stats['toxic_count'])} Toxic / {fmt_int(ds_stats['non_toxic_count'])} Aman</div>
          <div class="kpi-sub">{src_lbl}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with k3:
    st.markdown(
        f"""
        <div class="kpi-card">
          <div class="kpi-lbl">Verifikasi Label Manual</div>
          <div class="kpi-val">{fmt_int(manual_tot)} / {fmt_int(total_clean)}</div>
          <div class="kpi-sub">{manual_pct:.1f}% terverifikasi</div>
          <div class="kpi-bar-track"><div class="kpi-bar-fill" style="width:{min(100.0, manual_pct):.1f}%;"></div></div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with k4:
    st.markdown(
        f"""
        <div class="kpi-card">
          <div class="kpi-lbl">Recall kelas toxic</div>
          <div class="kpi-val">{fmt_pct(active_scen['recall_toxic'])}</div>
          <div class="kpi-sub">F1 {fmt_pct(active_scen['f1_toxic'])}, {fmt_int(cfg['vocab_size'])} fitur</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

st.write("")

# =========================================================================
# MODUL 1: UJI KOMENTAR MNB
# =========================================================================
if page == "Uji Komentar MNB":
    st.subheader("Uji satu komentar")
    st.caption(
        "Tempel komentar YouTube, lalu lihat keputusan model Multinomial Naive Bayes, "
        "tahapan prapemrosesan, dan kata yang paling memengaruhi hasilnya."
    )
    st.session_state.setdefault("single_text", PRESETS["Serangan personal"])

    left, right = st.columns([1.05, 1.0], gap="large")
    with left:
        c_top1, c_top2 = st.columns([3, 1])
        c_top1.markdown("**Teks komentar YouTube**")
        c_top2.button("Kosongkan", width="stretch", on_click=_set_single_text, args=("",))

        st.text_area(
            "Teks komentar",
            key="single_text",
            height=175,
            label_visibility="collapsed",
            placeholder="Ketik atau tempel komentar bahasa Indonesia di sini...",
        )

        st.caption("Coba contoh nyata dari komentar video karhutla (-W8l4tLeLwY):")
        pcols = st.columns(2)
        for idx, (lbl, sample_txt) in enumerate(PRESETS.items()):
            pcols[idx % 2].button(
                lbl,
                width="stretch",
                key=f"preset_{idx}",
                on_click=_set_single_text,
                args=(sample_txt,),
            )

        st.button("Klasifikasikan komentar", type="primary", width="content")

    res = clf.predict_single(st.session_state.single_text)
    with right:
        p_tox = float(res["prob_toxic"])
        p_safe = float(res["prob_non_toxic"])
        log_diff = float(res["log_diff"])

        if res.get("empty_tokens"):
            v_cls = "verdict-neutral"
            v_txt = "TIDAK ADA TOKEN BERMAKNA (NON-TOXIC)"
        elif res["label"] == "toxic":
            v_cls = "verdict-toxic"
            v_txt = f"TOXIC ({fmt_pct(p_tox)})"
        else:
            v_cls = "verdict-safe"
            v_txt = f"NON-TOXIC ({fmt_pct(p_safe)})"

        prep = res["preprocess"]
        cleaned_txt = html.escape(prep.get("cleaned") or "(kosong)")
        norm_txt = html.escape(" ".join(prep.get("normalized_tokens") or []) or "(kosong)")
        final_txt = html.escape(prep.get("final_text") or "(kosong)")

        chips_html = ""
        if res.get("empty_tokens"):
            chips_html = f'<div class="kpi-sub">{html.escape(res.get("explanation") or "Tidak ada token kata bermakna tersisa.")}</div>'
        else:
            parts = []
            for tk in res.get("token_contributions") or []:
                t_esc = html.escape(tk["token"])
                if not tk["in_vocab"]:
                    parts.append(f'<span class="tok-chip tok-n">{t_esc} (OOV)</span>')
                else:
                    lo = float(tk["log_odds"])
                    cls = "tok-t" if lo > 0.15 else ("tok-s" if lo < -0.15 else "tok-n")
                    parts.append(f'<span class="tok-chip {cls}">{t_esc} ({lo:+.2f})</span>')
            chips_html = "".join(parts) or '<span class="kpi-sub">Tidak ada fitur kata yang dievaluasi.</span>'

        st.markdown(
            f"""
            <div class="panel-card">
              <div class="verdict-box {v_cls}">
                <div>
                  <div style="font-size:12px; opacity:0.85;">Keputusan model</div>
                  <div class="verdict-main">{v_txt}</div>
                </div>
                <div style="text-align:right;">
                  <div style="font-size:12px; opacity:0.85;">Selisih log-likelihood</div>
                  <div class="verdict-log">{log_diff:+.3f}</div>
                </div>
              </div>

              <div class="prob-row">
                <div class="prob-head">
                  <span><strong>Toxic</strong> <span class="mono-val">P(Toxic | X)</span></span>
                  <strong class="mono-val">{fmt_pct(p_tox)}</strong>
                </div>
                <div class="prob-track"><div class="prob-fill-tox" style="width:{p_tox*100:.1f}%;"></div></div>
              </div>

              <div class="prob-row">
                <div class="prob-head">
                  <span><strong>Non-toxic</strong> <span class="mono-val">P(Non-Toxic | X)</span></span>
                  <strong class="mono-val">{fmt_pct(p_safe)}</strong>
                </div>
                <div class="prob-track"><div class="prob-fill-safe" style="width:{p_safe*100:.1f}%;"></div></div>
              </div>

              <div style="margin-top:16px; padding-top:12px; border-top:1px solid #dce2d9;">
                <div style="font-weight:600; font-size:13.5px; margin-bottom:8px;">Tahapan prapemrosesan</div>
                <div class="prep-step">
                  <span class="prep-num">1</span>
                  <div><strong>Pembersihan &amp; case folding</strong><div class="mono-val">{cleaned_txt}</div></div>
                </div>
                <div class="prep-step">
                  <span class="prep-num">2</span>
                  <div><strong>Normalisasi slang</strong><div class="mono-val">{norm_txt}</div></div>
                </div>
                <div class="prep-step">
                  <span class="prep-num">3</span>
                  <div><strong>Token akhir ke TF-IDF</strong><div class="mono-val">{final_txt}</div></div>
                </div>
              </div>

              <div style="margin-top:14px; padding-top:12px; border-top:1px solid #dce2d9;">
                <div style="font-weight:600; font-size:13.5px; margin-bottom:8px;">Pengaruh tiap kata <span class="mono-val">ln(P(w|Toxic) / P(w|Non))</span></div>
                <div>{chips_html}</div>
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

# =========================================================================
# MODUL 2: EKSPLORASI & PELABELAN DATASET (2.791 KOMENTAR)
# =========================================================================
elif page == "Eksplorasi & Pelabelan":
    st.subheader("Eksplorasi Dataset & Verifikasi Label Manual")
    st.caption(
        "Telusuri 2.791 komentar bersih dari video Ferry Irwandi (-W8l4tLeLwY). Perubahan label pada mode cloud "
        "disimpan di sesi aktif dan dapat langsung diunduh ke berkas Excel (.xlsx) atau CSV (.csv)."
    )

    if not dataset_rows:
        st.warning("Berkas dataset_tahap1_filtered.csv tidak ditemukan di repositori.")
    else:
        f_col1, f_col2, f_col3 = st.columns([2.2, 2.0, 1.3])
        filter_mode = f_col1.selectbox(
            "Filter kategori",
            [
                "Semua",
                "Belum Dilabeli",
                "Kandidat Toxic",
                "Kandidat Non-Toxic",
                "Label: Toxic",
                "Label: Non-Toxic",
            ],
        )
        search_q = f_col2.text_input("Cari kata, penulis, atau pemicu", placeholder="mis. dungu, kalimantan, @arfankt")
        per_page = f_col3.selectbox("Baris per halaman", [25, 50, 100], index=0)

        q = search_q.strip().lower()
        filtered = []
        for r in dataset_rows:
            lbl = r["label"]
            saran = r.get("saran_awal", "")
            if filter_mode == "Belum Dilabeli" and lbl != "":
                continue
            if filter_mode == "Kandidat Toxic" and saran != "kandidat_toxic":
                continue
            if filter_mode == "Kandidat Non-Toxic" and saran != "kandidat_non_toxic":
                continue
            if filter_mode == "Label: Toxic" and lbl != "toxic":
                continue
            if filter_mode == "Label: Non-Toxic" and lbl != "non_toxic":
                continue
            if q:
                hay = f"{r.get('author', '')} {r.get('komentar_asli', '')} {r.get('kata_pemicu', '')}".lower()
                if q not in hay:
                    continue
            filtered.append(r)

        total_pages = max(1, math.ceil(len(filtered) / per_page))
        st.session_state.setdefault("ds_page", 1)
        if st.session_state.ds_page > total_pages:
            st.session_state.ds_page = total_pages

        a1, a2, a3, a4 = st.columns([1.4, 1.4, 1.6, 1.4])
        cur_page = a1.number_input("Halaman", min_value=1, max_value=total_pages, value=st.session_state.ds_page, step=1)
        st.session_state.ds_page = int(cur_page)
        start_i = (st.session_state.ds_page - 1) * per_page
        page_rows = filtered[start_i : start_i + per_page]

        if a2.button("Setujui saran halaman ini", width="stretch"):
            updated = 0
            for pr in page_rows:
                if not pr["label"]:
                    pr["label"] = "toxic" if pr.get("saran_awal") == "kandidat_toxic" else "non_toxic"
                    updated += 1
            st.success(f"Menetapkan {updated} label manual dari saran awal pada halaman ini.")
            st.rerun()

        if a3.button("Siapkan unduhan Excel (.xlsx)", width="stretch"):
            enriched_all = clf.predict_batch(dataset_rows, text_key="komentar_asli")
            st.session_state.ds_export_xlsx = build_export_xlsx(enriched_all, is_dataset=True)
            st.session_state.ds_export_csv = build_export_csv(enriched_all, is_dataset=True)

        if st.session_state.get("ds_export_xlsx"):
            a4.download_button(
                "Unduh Dataset (.xlsx)",
                st.session_state.ds_export_xlsx,
                "dataset_karhutla_mnb.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                type="primary",
            )

        st.caption(f"Menampilkan {len(page_rows)} dari {fmt_int(len(filtered))} komentar (Halaman {st.session_state.ds_page} / {total_pages}).")

        if not page_rows:
            st.info("Tidak ada baris yang cocok dengan filter atau pencarian ini.")
        else:
            enriched_page = clf.predict_batch(page_rows, text_key="komentar_asli")
            m_left, m_right = st.columns([1.45, 1.0], gap="large")

            with m_left:
                tbl_df = pd.DataFrame(
                    [
                        {
                            "No": r["no"],
                            "Penulis": r.get("author", ""),
                            "Komentar": r.get("komentar_asli", ""),
                            "Saran Awal": "Kandidat Toxic" if r.get("saran_awal") == "kandidat_toxic" else "Kandidat Aman",
                            "Prediksi MNB": (
                                f"Toxic ({fmt_pct(r['prob_toxic'])})"
                                if r["pred_label"] == "toxic"
                                else f"Aman ({fmt_pct(r['prob_non_toxic'])})"
                            ),
                            "Label Final": r["label"] if r["label"] else "Belum diisi",
                        }
                        for r in enriched_page
                    ]
                )
                st.dataframe(tbl_df, width="stretch", hide_index=True, height=470)

            with m_right:
                row_choices = [f"#{r['no']} - {r.get('author', '')}" for r in enriched_page]
                sel_idx = st.selectbox(
                    "Pilih baris untuk inspeksi & pelabelan",
                    range(len(enriched_page)),
                    format_func=lambda i: row_choices[i],
                )
                sel_row = enriched_page[sel_idx]
                orig_ref = next(r for r in dataset_rows if r["no"] == sel_row["no"])

                pemicu_str = sel_row.get("kata_pemicu") or "Tidak ada kata pemicu di kamus awal"
                lbl_now = orig_ref["label"] or "Belum diverifikasi"
                pred_badge = (
                    f'<span class="tok-chip tok-t">Prediksi MNB: Toxic ({fmt_pct(sel_row["prob_toxic"])})</span>'
                    if sel_row["pred_label"] == "toxic"
                    else f'<span class="tok-chip tok-s">Prediksi MNB: Non-Toxic ({fmt_pct(sel_row["prob_non_toxic"])})</span>'
                )

                st.markdown(
                    f"""
                    <div class="panel-card">
                      <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
                        <strong>{html.escape(sel_row.get('author', ''))}</strong>
                        <span class="mono-val">Baris #{sel_row['no']} | {sel_row.get('like_count', 0)} suka</span>
                      </div>
                      <div style="background:#f4f6f2; border:1px solid #dce2d9; border-radius:8px; padding:12px; font-size:13.5px; line-height:1.55; margin-bottom:10px;">
                        {html.escape(sel_row.get('komentar_asli', ''))}
                      </div>
                      <div style="margin-bottom:8px;">{pred_badge}</div>
                      <div class="kpi-sub"><strong>Kata pemicu:</strong> {html.escape(pemicu_str)}</div>
                      <div class="kpi-sub"><strong>Label manual saat ini:</strong> <code>{html.escape(lbl_now)}</code></div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

                st.write("")
                b1, b2, b3 = st.columns(3)
                if b1.button("Tandai Toxic", width="stretch", key="btn_mark_tox"):
                    orig_ref["label"] = "toxic"
                    st.rerun()
                if b2.button("Tandai Non-Toxic", width="stretch", key="btn_mark_safe"):
                    orig_ref["label"] = "non_toxic"
                    st.rerun()
                if b3.button("Kosongkan", width="stretch", key="btn_mark_clear"):
                    orig_ref["label"] = ""
                    st.rerun()

                st.button(
                    "Buka di Uji Komentar MNB",
                    width="stretch",
                    on_click=_open_in_single_tester,
                    args=(sel_row.get("komentar_asli", ""),),
                )

# =========================================================================
# MODUL 3: BATCH CSV & YOUTUBE
# =========================================================================
elif page == "Batch CSV & YouTube":
    st.subheader("Klasifikasi Massal Berkas CSV/Excel & Tautan YouTube")
    st.caption(
        "Unggah dataset komentar atau ambil langsung dari URL video YouTube untuk disaring "
        "dan diklasifikasikan menggunakan model Multinomial Naive Bayes aktif."
    )

    b_left, b_right = st.columns([1.0, 1.35], gap="large")
    rows_input, raw_count, source_info = None, 0, ""

    with b_left:
        src_mode = st.radio("Sumber data", ["Unggah CSV / Excel", "Ambil dari URL YouTube"], horizontal=True)
        apply_filter = st.checkbox(
            "Terapkan penyaringan Tahap 1 (hapus spam, tautan, emoji murni, duplikat)",
            value=True,
        )

        if src_mode == "Unggah CSV / Excel":
            up_file = st.file_uploader("Berkas komentar (.csv atau .xlsx)", type=["csv", "xlsx", "txt"])
            custom_col = st.text_input("Nama kolom komentar (opsional)", placeholder="komentar_asli")
            if up_file and st.button("Proses & Klasifikasikan Batch", type="primary", width="stretch"):
                try:
                    rows_input, used_col = read_upload(up_file, custom_col)
                    source_info = f"Berkas: `{up_file.name}` (kolom: `{used_col}`)"
                except Exception as exc:
                    st.error(str(exc))
        else:
            yt_url = st.text_input("Tautan atau ID Video YouTube", value="https://www.youtube.com/watch?v=-W8l4tLeLwY")
            yt_limit = st.selectbox("Batas maksimum komentar", [100, 300, 1000], index=1)
            if st.button("Ambil & Klasifikasikan Batch", type="primary", width="stretch"):
                try:
                    vid = parse_video_id(yt_url)
                    api_key = os.environ.get("YOUTUBE_API_KEY", "")
                    if not api_key:
                        try:
                            api_key = st.secrets.get("YOUTUBE_API_KEY", "")
                        except Exception:
                            api_key = ""
                    with st.spinner("Mengambil komentar dari YouTube..."):
                        rows_input = (
                            fetch_via_youtube_api(vid, api_key=api_key, limit=yt_limit)
                            if api_key
                            else fetch_via_downloader(vid, limit=yt_limit)
                        )
                    for i, r in enumerate(rows_input, start=1):
                        r["no"] = i
                    source_info = f"Video YouTube `{vid}`"
                except Exception as exc:
                    st.error(f"Gagal mengambil komentar YouTube: {exc}")

    if rows_input is not None:
        raw_count = len(rows_input)
        if apply_filter:
            clean_rows, dropped = filter_dataset(rows_input)
            dropped_count = len(dropped)
            for i, cr in enumerate(clean_rows, start=1):
                cr["no"] = i
            target_rows = clean_rows
        else:
            dropped_count = 0
            target_rows = [r for r in rows_input if r.get("komentar_asli")]

        predicted = clf.predict_batch(target_rows, text_key="komentar_asli")
        st.session_state.batch_results = predicted
        st.session_state.batch_meta = {
            "info": source_info,
            "raw": raw_count,
            "dropped": dropped_count,
            "processed": len(predicted),
        }

    with b_right:
        if not st.session_state.get("batch_results"):
            st.info("Belum ada proses batch yang dijalankan pada sesi ini.")
        else:
            batch_res = st.session_state.batch_results
            meta = st.session_state.batch_meta
            tox_cnt = sum(1 for r in batch_res if r["pred_label"] == "toxic")
            non_cnt = len(batch_res) - tox_cnt

            st.success(
                f"{meta['info']} | Mentah: {fmt_int(meta['raw'])} | Tersaring: -{fmt_int(meta['dropped'])} | "
                f"Diklasifikasi: {fmt_int(meta['processed'])}"
            )

            m1, m2, m3 = st.columns(3)
            m1.metric("Diproses", fmt_int(len(batch_res)))
            m2.metric("Terdeteksi Toxic", fmt_int(tox_cnt))
            m3.metric("Terdeteksi Non-Toxic", fmt_int(non_cnt))

            d1, d2 = st.columns(2)
            d1.download_button(
                "Unduh Hasil (.xlsx)",
                build_export_xlsx(batch_res, is_dataset=False),
                "hasil_klasifikasi_mnb.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                type="primary",
            )
            d2.download_button(
                "Unduh Hasil (.csv)",
                build_export_csv(batch_res, is_dataset=False),
                "hasil_klasifikasi_mnb.csv",
                "text/csv",
                width="stretch",
            )

            b_view = st.radio("Filter pratinjau", ["Semua", "Toxic", "Non-Toxic"], horizontal=True)
            df_batch = pd.DataFrame(
                [
                    {
                        "No": r.get("no", i),
                        "Penulis": r.get("author", ""),
                        "Komentar": r.get("komentar_asli", ""),
                        "Prediksi": "Toxic" if r["pred_label"] == "toxic" else "Non-Toxic",
                        "P(Toxic)": float(r["prob_toxic"]),
                    }
                    for i, r in enumerate(batch_res, start=1)
                ]
            )
            if b_view != "Semua":
                df_batch = df_batch[df_batch["Prediksi"] == b_view]
            st.dataframe(
                df_batch,
                width="stretch",
                hide_index=True,
                height=380,
                column_config={
                    "P(Toxic)": st.column_config.ProgressColumn(format="%.2f", min_value=0.0, max_value=1.0)
                },
            )

# =========================================================================
# MODUL 4: EVALUASI & LATIH ULANG MODEL MNB
# =========================================================================
else:
    st.subheader("Evaluasi Kinerja & Eksperimen Multinomial Naive Bayes")
    st.caption(
        "Perbandingan empiris pada data uji terstratifikasi antara MNB Standar dan MNB + TF-IDF + SMOTE "
        "(bebas kebocoran data uji)."
    )

    scen_keys = ["smote", "standard"]
    scen_labels = {k: report["scenarios"][k]["title"] for k in scen_keys}
    sel_scen = st.radio(
        "Pilih skenario tampilan evaluasi",
        scen_keys,
        index=scen_keys.index(cfg["active_scenario"]) if cfg["active_scenario"] in scen_keys else 0,
        format_func=scen_labels.get,
        horizontal=True,
    )
    sc = report["scenarios"][sel_scen]
    cm = sc["confusion_matrix"]

    e_left, e_right = st.columns(2, gap="large")
    with e_left:
        st.markdown(
            f"""
            <div class="panel-card">
              <div style="display:flex; justify-content:space-between; align-items:center;">
                <strong>Confusion Matrix: {html.escape(sc['title'])}</strong>
                <span class="tok-chip tok-n">{fmt_int(cm['total_test'])} data uji</span>
              </div>
              <div class="cm-grid">
                <div></div>
                <div class="kpi-sub" style="text-align:center; font-weight:600;">Prediksi: Toxic</div>
                <div class="kpi-sub" style="text-align:center; font-weight:600;">Prediksi: Non-Toxic</div>
                <div class="kpi-sub" style="text-align:right; font-weight:600;">Aktual: Toxic</div>
                <div class="cm-box cm-tp">
                  <div style="font-size:11.5px;">True Positive (TP)</div>
                  <div class="cm-num">{fmt_int(cm['tp'])}</div>
                </div>
                <div class="cm-box">
                  <div class="kpi-sub" style="font-size:11.5px;">False Negative (FN)</div>
                  <div class="cm-num">{fmt_int(cm['fn'])}</div>
                </div>
                <div class="kpi-sub" style="text-align:right; font-weight:600;">Aktual: Non-Toxic</div>
                <div class="cm-box">
                  <div class="kpi-sub" style="font-size:11.5px;">False Positive (FP)</div>
                  <div class="cm-num">{fmt_int(cm['fp'])}</div>
                </div>
                <div class="cm-box cm-tn">
                  <div style="font-size:11.5px;">True Negative (TN)</div>
                  <div class="cm-num">{fmt_int(cm['tn'])}</div>
                </div>
              </div>
              <div style="margin-top:12px; font-size:12px; color:#5e6b63; line-height:1.55;">
                <strong>TP:</strong> {CM_TEXT['tp']}<br/>
                <strong>FN:</strong> {CM_TEXT['fn']}<br/>
                <strong>FP:</strong> {CM_TEXT['fp']}<br/>
                <strong>TN:</strong> {CM_TEXT['tn']}
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with e_right:
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Akurasi", fmt_pct(sc["accuracy"]))
        m2.metric("Presisi Toxic", fmt_pct(sc["precision_toxic"]))
        m3.metric("Recall Toxic", fmt_pct(sc["recall_toxic"]))
        m4.metric("F1 Toxic", fmt_pct(sc["f1_toxic"]))

        comp_df = pd.DataFrame(
            [
                {
                    "Skenario": ("★ " if cfg["active_scenario"] == k else "") + report["scenarios"][k]["title"],
                    "Sampel Latih": fmt_int(report["scenarios"][k]["train_samples"]),
                    "Akurasi": fmt_pct(report["scenarios"][k]["accuracy"]),
                    "Recall Toxic": fmt_pct(report["scenarios"][k]["recall_toxic"]),
                    "F1 Toxic": fmt_pct(report["scenarios"][k]["f1_toxic"]),
                    "Macro F1": fmt_pct(report["scenarios"][k]["macro_f1"]),
                }
                for k in ("standard", "smote")
            ]
        )
        st.dataframe(comp_df, width="stretch", hide_index=True)

        total_u = max(1, ds_stats["total_used"])
        tox_cells = max(1, round((ds_stats["toxic_count"] / total_u) * 100))
        waffle_cells = "".join(
            f'<div class="waffle-cell" style="background:{"#e0481b" if i < tox_cells else "#2f9a60"};"></div>'
            for i in range(100)
        )
        st.markdown(
            f"""
            <div class="panel-card" style="padding:12px 14px;">
              <div class="kpi-lbl">Proporsi Dataset Terpakai (100 sel = 100%: {tox_cells}% Toxic, {100 - tox_cells}% Non-Toxic)</div>
              <div class="waffle-grid">{waffle_cells}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.write("")
    tf = report.get("top_features", {})
    f1, f2 = st.columns(2, gap="large")
    for col_box, key, title, bar_hex in (
        (f1, "top_toxic", "12 Fitur Kata/Frasa Penciri Kelas Toxic Terkuat", "#e0481b"),
        (f2, "top_non_toxic", "12 Fitur Kata/Frasa Penciri Kelas Non-Toxic Terkuat", "#2f9a60"),
    ):
        items = tf.get(key) or []
        max_lo = max([float(it["log_odds"]) for it in items] or [1.0])
        rows_html = "".join(
            f"""
            <div class="feat-row">
              <div class="feat-head">
                <span>{html.escape(it['feature'])}</span>
                <span style="color:#5e6b63;">+{float(it['log_odds']):.2f} ({it['doc_freq']} dok)</span>
              </div>
              <div class="prob-track" style="height:7px;">
                <div style="height:100%; width:{min(100, round(float(it['log_odds'])/max_lo*100))}%; background:{bar_hex};"></div>
              </div>
            </div>
            """
            for it in items
        )
        col_box.markdown(
            f'<div class="panel-card"><strong>{title}</strong><div style="margin-top:10px;">{rows_html}</div></div>',
            unsafe_allow_html=True,
        )

    st.write("")
    st.markdown("### Konfigurasi Eksperimen & Latih Ulang Model MNB")
    st.caption(
        "Uji rasio pembagian data, parameter Laplace smoothing (alpha), efek stopword/stemming Sastrawi, "
        "atau kunci pelatihan hanya pada label manual yang sudah diverifikasi."
    )
    r1, r2, r3, r4 = st.columns(4)
    tr_label_mode = r1.selectbox(
        "Sumber Label Pelatihan",
        ["mixed", "manual_only"],
        index=0 if cfg["label_mode"] == "mixed" else 1,
        format_func=lambda v: "Campuran (Manual + Pra-label)" if v == "mixed" else "Hanya Label Manual",
    )
    tr_test_size = r2.selectbox(
        "Rasio Data Latih : Uji",
        [0.2, 0.3, 0.1],
        index=[0.2, 0.3, 0.1].index(cfg["test_size"]) if cfg["test_size"] in (0.2, 0.3, 0.1) else 0,
        format_func=lambda v: {0.2: "80 : 20 (Standar)", 0.3: "70 : 30", 0.1: "90 : 10"}[v],
    )
    tr_alpha = r3.number_input("Laplace Smoothing (alpha)", min_value=0.05, max_value=3.0, value=float(cfg["alpha_opt"]), step=0.05)
    tr_active = r4.selectbox(
        "Model Aktif untuk Prediksi",
        ["smote", "standard"],
        index=0 if cfg["active_scenario"] == "smote" else 1,
        format_func=lambda v: "MNB + TF-IDF & SMOTE" if v == "smote" else "MNB Standar (Tanpa SMOTE)",
    )

    c_opt1, c_opt2, c_opt3 = st.columns([1.4, 1.1, 1.3])
    tr_stop = c_opt1.checkbox("Stopword Removal Sastrawi (Jaga Negasi)", value=bool(cfg["use_stopwords"]))
    tr_stem = c_opt2.checkbox("Stemming Sastrawi", value=bool(cfg["use_stemming"]))
    if c_opt3.button("Latih & Perbarui Model", type="primary", width="stretch"):
        if not dataset_rows:
            st.error("Dataset tidak tersedia untuk pelatihan ulang.")
        else:
            try:
                tmp_dir = st.session_state.setdefault("retrain_dir", tempfile.mkdtemp(prefix="mnb_st_"))
                with st.spinner("Melatih ulang model Multinomial Naive Bayes..."):
                    train_and_evaluate(
                        dataset_rows,
                        label_mode=tr_label_mode,
                        test_size=float(tr_test_size),
                        alpha_opt=float(tr_alpha),
                        use_stopwords=bool(tr_stop),
                        use_stemming=bool(tr_stem),
                        active_scenario=tr_active,
                        model_dir=tmp_dir,
                    )
                    st.session_state.active_classifier = MNBClassifierService(model_dir=tmp_dir)
                st.success("Model berhasil dilatih ulang dan diaktifkan pada sesi ini.")
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))
