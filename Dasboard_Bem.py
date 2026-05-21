"""
Dashboard Monitoring BEM — Elegan & Estetik dengan Animasi 3D
=============================================================
Install : pip install pandas plotly streamlit openpyxl groq
Jalankan: streamlit run dashboard_bem_v2.py

Simpan API key Groq di .streamlit/secrets.toml:
    GROQ_API_KEY = "gsk_..."

Letakkan file kabinet.xlsx di folder yang sama.
Letakkan file logo.png di folder yang sama.
"""

import re
import time
import base64
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from pathlib import Path
from groq import Groq

# ─────────────────────────────────────────────────────
# HELPER - ENCODE IMAGE
# ─────────────────────────────────────────────────────
def get_image_base64(image_path):
    """Convert image to base64 string"""
    try:
        with open(image_path, "rb") as img_file:
            return base64.b64encode(img_file.read()).decode()
    except Exception as e:
        st.error(f"Error loading image: {e}")
        return ""

# ─────────────────────────────────────────────────────
# KONFIGURASI
# ─────────────────────────────────────────────────────
EXCEL_FILE = "kabinet.xlsx"

WARNA_UTAMA   = "#1a1a2e"
WARNA_AKSEN   = "#e94560"
WARNA_BIRU    = "#0f3460"
WARNA_EMAS    = "#f5a623"

STATUS_WARNA = {
    "Terealisasi": "#27ae60",
    "On Proses":   "#f5a623",
    "Belum":       "#4a4a6a",
}

PLOTLY_TEMA = dict(
    plot_bgcolor="rgba(0,0,0,0)",
    paper_bgcolor="rgba(0,0,0,0)",
    font=dict(family="'DM Sans', sans-serif", color="#e0e0f0"),
    legend=dict(bgcolor="rgba(255,255,255,0.05)", bordercolor="rgba(255,255,255,0.1)", borderwidth=1),
)

# ─────────────────────────────────────────────────────
# CSS KUSTOM - DENGAN ANIMASI 3D KEREN
# ─────────────────────────────────────────────────────
CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600&family=Playfair+Display:wght@700&display=swap');

html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
}

/* ===== ANIMASI 3D LOGO KEREN ===== */
@keyframes fadeInDown {
    from {
        opacity: 0;
        transform: translateY(-40px) scale(0.7);
    }
    to {
        opacity: 1;
        transform: translateY(0) scale(1);
    }
}

@keyframes rotate3D {
    0% {
        transform: rotateX(0deg) rotateY(0deg) rotateZ(0deg) translateY(0px);
    }
    25% {
        transform: rotateX(5deg) rotateY(8deg) rotateZ(2deg) translateY(-8px);
    }
    50% {
        transform: rotateX(0deg) rotateY(15deg) rotateZ(0deg) translateY(-12px);
    }
    75% {
        transform: rotateX(-5deg) rotateY(8deg) rotateZ(-2deg) translateY(-8px);
    }
    100% {
        transform: rotateX(0deg) rotateY(0deg) rotateZ(0deg) translateY(0px);
    }
}

@keyframes pulseGlowIntense {
    0%, 100% {
        filter: drop-shadow(0 0 8px rgba(233, 69, 96, 0.5)) 
                drop-shadow(0 0 16px rgba(245, 166, 35, 0.2))
                brightness(1);
    }
    50% {
        filter: drop-shadow(0 0 16px rgba(233, 69, 96, 1)) 
                drop-shadow(0 0 30px rgba(245, 166, 35, 0.6))
                brightness(1.1);
    }
}

@keyframes shimmer {
    0%, 100% {
        background-position: -1000px 0;
    }
    50% {
        background-position: 1000px 0;
    }
}

@keyframes hoverScale {
    0% {
        transform: scale(1);
    }
    50% {
        transform: scale(1.1);
    }
    100% {
        transform: scale(1.08);
    }
}

.logo-container {
    perspective: 1000px;
    position: relative;
}

.logo-header {
    animation: fadeInDown 1.2s cubic-bezier(0.34, 1.56, 0.64, 1);
    display: flex;
    align-items: center;
    gap: 20px;
    margin-bottom: 30px;
    padding: 15px;
    background: linear-gradient(135deg, rgba(233, 69, 96, 0.08), rgba(245, 166, 35, 0.05));
    border-radius: 16px;
    border: 1px solid rgba(233, 69, 96, 0.15);
}

.logo-img {
    width: 100px;
    height: auto;
    animation: rotate3D 5s ease-in-out infinite, pulseGlowIntense 3s ease-in-out infinite;
    filter: drop-shadow(0 0 12px rgba(233, 69, 96, 0.6));
    transition: all 0.4s cubic-bezier(0.34, 1.56, 0.64, 1);
    cursor: pointer;
    transform-style: preserve-3d;
    will-change: transform;
}

.logo-img:hover {
    animation: hoverScale 0.6s ease-in-out forwards, pulseGlowIntense 2s ease-in-out infinite;
    filter: drop-shadow(0 0 20px rgba(233, 69, 96, 1)) 
            drop-shadow(0 0 35px rgba(245, 166, 35, 0.8))
            drop-shadow(0 0 50px rgba(233, 69, 96, 0.6));
    text-shadow: 0 0 20px rgba(233, 69, 96, 0.8);
}

.logo-text {
    display: flex;
    flex-direction: column;
    gap: 4px;
}

.logo-text h1 {
    margin: 0;
    font-size: 1.8rem;
    font-weight: 700;
    background: linear-gradient(90deg, #e94560 0%, #f5a623 100%);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    background-clip: text;
    letter-spacing: 1px;
}

.logo-text p {
    margin: 0;
    font-size: 0.65rem;
    color: #8080a0;
    letter-spacing: 0.2em;
    text-transform: uppercase;
    font-weight: 500;
}

/* ===== WATERMARK BACKGROUND ===== */
@keyframes floatWatermark {
    0% {
        transform: translateY(0px) translateX(0px) rotate(0deg) scale(1);
    }
    25% {
        transform: translateY(30px) translateX(-15px) rotate(2deg) scale(1.03);
    }
    50% {
        transform: translateY(50px) translateX(0px) rotate(4deg) scale(1);
    }
    75% {
        transform: translateY(30px) translateX(15px) rotate(2deg) scale(1.03);
    }
    100% {
        transform: translateY(0px) translateX(0px) rotate(0deg) scale(1);
    }
}

.logo-watermark {
    position: fixed;
    bottom: -150px;
    right: -150px;
    width: 500px;
    height: 500px;
    opacity: 0.03;
    z-index: -1;
    pointer-events: none;
    animation: floatWatermark 10s ease-in-out infinite;
}

/* ===== BACKGROUND & STYLING ===== */
.stApp {
    background: linear-gradient(135deg, #0d0d1a 0%, #1a1a2e 50%, #16213e 100%);
    background-attachment: fixed;
}

[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #0d0d1a 0%, #1a1a2e 100%) !important;
    border-right: 1px solid rgba(233,69,96,0.2);
}

[data-testid="stSidebar"] * { color: #c0c0d8 !important; }
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 { color: #e94560 !important; }

h1 {
    font-family: 'Playfair Display', serif !important;
    background: linear-gradient(90deg, #e94560, #f5a623);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    font-size: 2.4rem !important;
}

h2, h3 {
    color: #c8c8e8 !important;
    font-weight: 500 !important;
    letter-spacing: 0.02em;
}

[data-testid="metric-container"] {
    background: linear-gradient(135deg, rgba(233,69,96,0.08), rgba(15,52,96,0.15));
    border: 1px solid rgba(233,69,96,0.2);
    border-radius: 12px;
    padding: 1rem;
    transition: transform 0.2s, box-shadow 0.2s;
}

[data-testid="metric-container"]:hover {
    transform: translateY(-2px);
    box-shadow: 0 8px 24px rgba(233,69,96,0.15);
}

[data-testid="stMetricLabel"] { color: #9090b0 !important; font-size: 0.78rem !important; letter-spacing: 0.08em; text-transform: uppercase; }
[data-testid="stMetricValue"] { color: #ffffff !important; font-size: 1.8rem !important; font-weight: 600 !important; }
[data-testid="stMetricDelta"] { color: #27ae60 !important; }

[data-testid="stTabs"] button {
    color: #8080a0 !important;
    font-size: 0.9rem !important;
    font-weight: 500 !important;
    border-radius: 8px 8px 0 0 !important;
    transition: color 0.2s !important;
}

[data-testid="stTabs"] button[aria-selected="true"] {
    color: #e94560 !important;
    border-bottom: 2px solid #e94560 !important;
    background: rgba(233,69,96,0.06) !important;
}

[data-testid="stDataFrame"] {
    border: 1px solid rgba(233,69,96,0.15);
    border-radius: 10px;
    overflow: hidden;
}

[data-testid="stChatInput"] textarea {
    background: rgba(255,255,255,0.05) !important;
    border: 1px solid rgba(233,69,96,0.3) !important;
    border-radius: 12px !important;
    color: #e0e0f0 !important;
}

[data-testid="stChatInput"] textarea:focus {
    border-color: #e94560 !important;
    box-shadow: 0 0 0 2px rgba(233,69,96,0.2) !important;
}

[data-testid="stChatMessage"] {
    background: rgba(255,255,255,0.03) !important;
    border: 1px solid rgba(255,255,255,0.07) !important;
    border-radius: 12px !important;
    margin-bottom: 0.5rem !important;
}

.stButton > button {
    background: linear-gradient(135deg, #e94560, #c0392b) !important;
    color: white !important;
    border: none !important;
    border-radius: 8px !important;
    font-weight: 500 !important;
    transition: all 0.2s !important;
}

.stButton > button:hover {
    transform: translateY(-1px) !important;
    box-shadow: 0 6px 20px rgba(233,69,96,0.35) !important;
}

hr { border-color: rgba(233,69,96,0.15) !important; }

.stCaption { color: #6060a0 !important; font-size: 0.78rem !important; letter-spacing: 0.04em; }

[data-testid="stToggle"] span { background-color: #e94560 !important; }

::-webkit-scrollbar { width: 6px; height: 6px; }
::-webkit-scrollbar-track { background: #0d0d1a; }
::-webkit-scrollbar-thumb { background: #e94560; border-radius: 3px; }

[data-testid="stAlert"] {
    background: rgba(233,69,96,0.08) !important;
    border: 1px solid rgba(233,69,96,0.2) !important;
    border-radius: 10px !important;
    color: #c0c0d8 !important;
}
</style>
"""

# ─────────────────────────────────────────────────────
# HELPER NORMALISASI
# ─────────────────────────────────────────────────────
def norm_status(raw):
    if pd.isna(raw):
        return "Belum"
    s = str(raw).strip().lower()
    if "realisasi" in s or "sudah" in s:
        return "Terealisasi"
    if "proses" in s or "on" in s:
        return "On Proses"
    return "Belum"

# ─────────────────────────────────────────────────────
# PARSER EXCEL
# ─────────────────────────────────────────────────────
@st.cache_data(ttl=30)
def parse_kabinet(path):
    df_raw = pd.read_excel(path, sheet_name="Struktur Kabinet", header=None)
    df_raw.columns = ["jabatan", "nama", "nim", "prodi"]

    SKIP_ROWS = {0, 1, 2, 3}

    UNIT_KEYWORDS = [
        "badan pengurus harian", "fungsionaris khusus",
        "menko internal", "menko eksternal",
        "kementerian", "adkesham"
    ]

    def is_unit_header(jabatan_val, nama_val):
        nama_str = str(nama_val).strip() if not pd.isna(nama_val) else ""
        if nama_str:
            return False
        if pd.isna(jabatan_val):
            return False
        j = str(jabatan_val).strip().lower()
        return any(k in j for k in UNIT_KEYWORDS)

    rows = []
    current_unit = "Badan Pengurus Harian"
    current_jabatan = ""

    for idx, row in df_raw.iterrows():
        if idx in SKIP_ROWS:
            continue

        jab   = str(row["jabatan"]).strip() if not pd.isna(row["jabatan"]) else ""
        nama  = str(row["nama"]).strip()    if not pd.isna(row["nama"])    else ""
        nim   = str(row["nim"])             if not pd.isna(row["nim"])     else ""
        prodi = str(row["prodi"]).strip()   if not pd.isna(row["prodi"])   else ""

        if is_unit_header(row["jabatan"], row["nama"]):
            current_unit = jab
            current_jabatan = ""
            continue

        if not nama:
            continue

        if jab:
            current_jabatan = jab

        try:
            nim_clean = str(int(float(nim))) if nim else ""
        except Exception:
            nim_clean = nim

        rows.append({
            "unit":    current_unit.strip(),
            "jabatan": current_jabatan.strip() if current_jabatan else "Anggota",
            "nama":    nama,
            "nim":     nim_clean,
            "prodi":   prodi,
        })

    return pd.DataFrame(rows)


@st.cache_data(ttl=30)
def parse_proker(path):
    df_raw = pd.read_excel(path, sheet_name="Schedule Program Kerja ", header=None)
    df_raw.columns = range(df_raw.shape[1])
    rows = []

    for _, row in df_raw.iterrows():
        waktu    = row[0]
        kegiatan = row[1]
        pj       = row[2]
        status   = row[3]

        if pd.isna(kegiatan) or str(kegiatan).strip() in ("", "Rencana Kegiatan"):
            continue
        if str(kegiatan).strip().startswith(("SCHEDULE", "PROGRAM")):
            continue

        tanggal = None
        if isinstance(waktu, pd.Timestamp):
            tanggal = waktu
        elif isinstance(waktu, str):
            m = re.search(r"(\d{4})", str(waktu))
            if m:
                try:
                    tanggal = pd.to_datetime(str(waktu), dayfirst=True, errors="coerce")
                except Exception:
                    pass
        elif isinstance(waktu, (int, float)) and not pd.isna(waktu):
            try:
                tanggal = pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(waktu))
            except Exception:
                pass

        rows.append({
            "tanggal":     tanggal if tanggal and not pd.isna(tanggal) else pd.NaT,
            "waktu_teks":  str(waktu).strip() if not pd.isna(waktu) else "—",
            "kegiatan":    str(kegiatan).strip(),
            "kementerian": str(pj).strip() if not pd.isna(pj) else "—",
            "status":      norm_status(status),
            "jenis":       "Utama",
        })

    for _, row in df_raw.iterrows():
        waktu    = row[6] if df_raw.shape[1] > 6 else None
        kegiatan = row[7] if df_raw.shape[1] > 7 else None
        pj       = row[8] if df_raw.shape[1] > 8 else None

        if pd.isna(kegiatan) or str(kegiatan).strip() in ("", "Rencana Kegiatan"):
            continue
        if str(kegiatan).strip().startswith(("SCHEDULE", "PROGRAM")):
            continue

        rows.append({
            "tanggal":     pd.NaT,
            "waktu_teks":  str(waktu).strip() if not pd.isna(waktu) else "—",
            "kegiatan":    str(kegiatan).strip(),
            "kementerian": str(pj).strip() if not pd.isna(pj) else "—",
            "status":      "Belum",
            "jenis":       "Berkelanjutan",
        })

    df = pd.DataFrame(rows)
    df = df.drop_duplicates(subset=["kegiatan", "kementerian"])
    return df


# ─────────────────────────────────────────────────────
# STREAMLIT APP
# ─────────────────────────────────────────────────────
st.set_page_config(
    page_title="Dashboard BEM Nusa Putra",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(CSS, unsafe_allow_html=True)

# ── HEADER DENGAN LOGO 3D ──
logo_path = Path("logo.png")

st.markdown("<div class='logo-container'>", unsafe_allow_html=True)

col_logo, col_text = st.columns([1.2, 4])

with col_logo:
    if logo_path.exists():
        logo_b64 = get_image_base64(str(logo_path))
        st.markdown(
            f'''<div class="logo-header">
                <img src="data:image/png;base64,{logo_b64}" class="logo-img" alt="Logo Nawasena">
            </div>''',
            unsafe_allow_html=True
        )
    else:
        st.warning("📁 Logo belum ada! Simpan `logo.png` di folder ini.")

with col_text:
    st.markdown("""
        <div class="logo-text">
            <h1>DASHBOARD MONITORING BEM</h1>
            <p>Universitas Nusa Putra · Kabinet Nawasena 2025–2026</p>
        </div>
    """, unsafe_allow_html=True)

st.markdown("</div>", unsafe_allow_html=True)

# Background watermark
if logo_path.exists():
    logo_b64 = get_image_base64(str(logo_path))
    st.markdown(
        f'''<div class="logo-watermark">
            <img src="data:image/png;base64,{logo_b64}" style="width:100%;height:auto;" alt="Watermark">
        </div>''',
        unsafe_allow_html=True
    )

st.markdown("---")

# ── Cek file Excel ──
excel_path = Path(EXCEL_FILE)
if not excel_path.exists():
    st.error(f"File **{EXCEL_FILE}** tidak ditemukan. Pastikan file ada di folder yang sama.")
    st.stop()

# ── Sidebar ──
with st.sidebar:
    st.markdown("## ⚙️ Pengaturan")
    st.markdown("---")

    if st.button("🔄 Refresh Data", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

    auto = st.toggle("Auto-refresh (30 detik)", value=False)
    st.markdown("---")

    mtime = excel_path.stat().st_mtime
    st.markdown(f"**📁 File:** `{EXCEL_FILE}`")
    st.markdown(f"**🕐 Update:** {time.strftime('%d %b %Y %H:%M', time.localtime(mtime))}")
    st.markdown("---")
    st.markdown(
        "<div style='font-size:0.72rem;color:#505070;text-align:center;'>BEM Nusa Putra · 2025–2026</div>",
        unsafe_allow_html=True
    )

# ── Load data ──
try:
    df_kabinet = parse_kabinet(EXCEL_FILE)
    df_proker  = parse_proker(EXCEL_FILE)
except Exception as e:
    st.error(f"Gagal membaca file Excel: {e}")
    st.stop()

# ── Tabs ──
tab1, tab2, tab3, tab4 = st.tabs([
    "📋  Program Kerja",
    "👥  Struktur Kabinet",
    "📅  Timeline",
    "🤖  Asisten AI",
])

# ═══════════════════════════════════════════════
# TAB 1 — PROGRAM KERJA
# ═══════════════════════════════════════════════
with tab1:
    st.markdown("")

    col_f1, col_f2 = st.columns([2, 3])
    with col_f1:
        semua_kem = ["Semua"] + sorted(df_proker["kementerian"].unique().tolist())
        pilih_kem = st.selectbox("🏛️ Filter Kementerian", semua_kem)
    with col_f2:
        pilih_status = st.multiselect(
            "📌 Filter Status",
            options=["Terealisasi", "On Proses", "Belum"],
            default=["Terealisasi", "On Proses", "Belum"],
        )

    df_f = df_proker.copy()
    if pilih_kem != "Semua":
        df_f = df_f[df_f["kementerian"] == pilih_kem]
    df_f = df_f[df_f["status"].isin(pilih_status)]

    total     = len(df_proker)
    realisasi = len(df_proker[df_proker["status"] == "Terealisasi"])
    on_proses = len(df_proker[df_proker["status"] == "On Proses"])
    belum     = len(df_proker[df_proker["status"] == "Belum"])
    pct       = round(realisasi / total * 100, 1) if total else 0

    st.markdown("")
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Total Proker",    total)
    k2.metric("✅ Terealisasi",  realisasi, f"{pct}%")
    k3.metric("🔄 On Proses",    on_proses)
    k4.metric("⏳ Belum",        belum)
    k5.metric("📊 Progres",      f"{pct}%")

    st.markdown("")
    st.progress(pct / 100, text=f"Realisasi {pct}% dari {total} program kerja")
    st.markdown("---")

    c1, c2 = st.columns(2)

    with c1:
        st.subheader("Realisasi per Kementerian")
        grp = df_proker.groupby(["kementerian", "status"]).size().reset_index(name="jumlah")
        fig1 = px.bar(
            grp, x="jumlah", y="kementerian", color="status",
            color_discrete_map=STATUS_WARNA,
            orientation="h", text="jumlah", height=400,
            category_orders={"status": ["Terealisasi", "On Proses", "Belum"]},
        )
        fig1.update_traces(textfont_size=11, marker_line_width=0)
        fig1.update_layout(
            **PLOTLY_TEMA,
            xaxis_title="Jumlah", yaxis_title="",
            legend_title="Status",
            margin=dict(l=0, r=10, t=10, b=10),
            xaxis=dict(gridcolor="rgba(255,255,255,0.06)"),
            yaxis=dict(gridcolor="rgba(255,255,255,0.06)"),
        )
        st.plotly_chart(fig1, use_container_width=True)

    with c2:
        st.subheader("Proporsi Status Proker")
        sc = df_proker["status"].value_counts().reset_index()
        sc.columns = ["status", "jumlah"]
        fig2 = go.Figure(go.Pie(
            labels=sc["status"],
            values=sc["jumlah"],
            hole=0.55,
            marker=dict(
                colors=[STATUS_WARNA.get(s, "#888") for s in sc["status"]],
                line=dict(color="#1a1a2e", width=2)
            ),
            textinfo="label+percent",
            textfont=dict(size=12, color="#e0e0f0"),
        ))
        fig2.update_layout(
            **PLOTLY_TEMA,
            height=400,
            margin=dict(l=0, r=0, t=10, b=10),
            annotations=[dict(
                text=f"<b>{total}</b><br>Proker",
                x=0.5, y=0.5, font_size=16,
                font_color="#e0e0f0",
                showarrow=False
            )]
        )
        st.plotly_chart(fig2, use_container_width=True)

    st.subheader("📋 Daftar Program Kerja")
    df_tampil = df_f[["waktu_teks", "kegiatan", "kementerian", "status", "jenis"]].copy()
    df_tampil.columns = ["Waktu", "Kegiatan", "Kementerian", "Status", "Jenis"]
    st.dataframe(df_tampil, use_container_width=True, hide_index=True)

# ═══════════════════════════════════════════════
# TAB 2 — STRUKTUR KABINET
# ═══════════════════════════════════════════════
with tab2:
    st.markdown("")

    col_s1, _ = st.columns([2, 3])
    with col_s1:
        unit_list  = ["Semua"] + sorted(df_kabinet["unit"].unique().tolist())
        pilih_unit = st.selectbox("🏛️ Filter Unit/Kementerian", unit_list)

    df_kab_f = df_kabinet if pilih_unit == "Semua" else df_kabinet[df_kabinet["unit"] == pilih_unit]

    st.markdown("")
    j1, j2, j3 = st.columns(3)
    j1.metric("👥 Total Anggota",      len(df_kabinet))
    j2.metric("🏛️ Kementerian / Unit", df_kabinet["unit"].nunique())
    j3.metric("🎓 Prodi Berbeda",       df_kabinet["prodi"].nunique())

    st.markdown("---")
    c3, c4 = st.columns(2)

    with c3:
        st.subheader("Anggota per Unit")
        unit_count = df_kabinet["unit"].value_counts().reset_index()
        unit_count.columns = ["unit", "jumlah"]
        fig3 = px.bar(
            unit_count, x="jumlah", y="unit", orientation="h",
            text="jumlah", height=400,
            color="jumlah",
            color_continuous_scale=[[0, "#0f3460"], [0.5, "#e94560"], [1, "#f5a623"]],
        )
        fig3.update_traces(textfont_size=11, marker_line_width=0)
        fig3.update_layout(
            **PLOTLY_TEMA,
            xaxis_title="Jumlah Anggota", yaxis_title="",
            coloraxis_showscale=False,
            margin=dict(l=0, r=10, t=10, b=10),
            xaxis=dict(gridcolor="rgba(255,255,255,0.06)"),
        )
        st.plotly_chart(fig3, use_container_width=True)

    with c4:
        st.subheader("Distribusi Prodi")
        prodi_count = df_kabinet["prodi"].value_counts().reset_index()
        prodi_count.columns = ["prodi", "jumlah"]
        colors_prodi = px.colors.qualitative.Pastel
        fig4 = go.Figure(go.Pie(
            labels=prodi_count["prodi"],
            values=prodi_count["jumlah"],
            hole=0.5,
            marker=dict(colors=colors_prodi, line=dict(color="#1a1a2e", width=2)),
            textinfo="label+percent",
            textfont=dict(size=11, color="#e0e0f0"),
        ))
        fig4.update_layout(
            **PLOTLY_TEMA,
            height=400,
            margin=dict(l=0, r=0, t=10, b=10),
        )
        st.plotly_chart(fig4, use_container_width=True)

    st.subheader("👥 Daftar Anggota Kabinet")
    st.dataframe(
        df_kab_f[["unit", "jabatan", "nama", "prodi"]].rename(
            columns={"unit": "Unit", "jabatan": "Jabatan", "nama": "Nama", "prodi": "Prodi"}
        ),
        use_container_width=True, hide_index=True,
    )

# ═══════════════════════════════════════════════
# TAB 3 — TIMELINE
# ═══════════════════════════════════════════════
with tab3:
    st.subheader("📅 Timeline Program Kerja")
    st.markdown("")

    df_gantt = df_proker.dropna(subset=["tanggal"]).copy()

    if df_gantt.empty:
        st.info("Tidak ada proker dengan tanggal spesifik untuk ditampilkan di Gantt chart.")
    else:
        df_gantt["selesai"] = df_gantt["tanggal"] + pd.Timedelta(days=7)
        fig5 = px.timeline(
            df_gantt,
            x_start="tanggal", x_end="selesai",
            y="kementerian", color="status",
            color_discrete_map=STATUS_WARNA,
            hover_name="kegiatan",
            hover_data={"kementerian": True, "status": True, "jenis": True},
            height=500,
        )
        fig5.update_yaxes(autorange="reversed")
        fig5.update_layout(
            **PLOTLY_TEMA,
            xaxis_title="Waktu", yaxis_title="",
            legend_title="Status",
            margin=dict(l=0, r=10, t=10, b=10),
            xaxis=dict(gridcolor="rgba(255,255,255,0.06)"),
        )
        st.plotly_chart(fig5, use_container_width=True)

    st.subheader("📌 Proker Tanpa Tanggal Spesifik")
    df_no_date = df_proker[df_proker["tanggal"].isna()][["waktu_teks", "kegiatan", "kementerian", "status"]]
    df_no_date.columns = ["Waktu (teks)", "Kegiatan", "Kementerian", "Status"]
    st.dataframe(df_no_date, use_container_width=True, hide_index=True)

# ═══════════════════════════════════════════════
# TAB 4 — CHATBOT AI
# ═══════════════════════════════════════════════
with tab4:
    st.subheader("🤖 Asisten BEM — Tanya Seputar Data Kabinet")
    st.caption("Powered by Groq · Model llama-3.1-8b-instant · Data langsung dari Excel")
    st.markdown("---")

    if "chat_history" not in st.session_state:
        st.session_state.chat_history = []

    for msg in st.session_state.chat_history:
        with st.chat_message(msg["role"], avatar="🎓" if msg["role"] == "assistant" else "👤"):
            st.markdown(msg["content"])

    ringkasan_proker  = df_proker.groupby("status").size().to_dict()
    total_proker      = len(df_proker)
    pct_real          = round(ringkasan_proker.get("Terealisasi", 0) / total_proker * 100, 1) if total_proker else 0
    daftar_proker     = df_proker[["kegiatan", "kementerian", "status", "waktu_teks"]].to_string(index=False)
    daftar_kabinet    = df_kabinet[["unit", "jabatan", "nama", "prodi"]].to_string(index=False)
    unit_summary      = df_kabinet.groupby("unit").size().to_dict()

    system_prompt = f"""Kamu adalah Asisten BEM Universitas Nusa Putra yang cerdas dan ramah.
Tugasmu membantu menjawab pertanyaan seputar program kerja dan struktur kabinet BEM.
Jawab dalam Bahasa Indonesia yang sopan, jelas, dan informatif.
Jika data tidak tersedia, sampaikan dengan jujur.

=== DATA PROGRAM KERJA ===
Ringkasan status: {ringkasan_proker}
Total proker: {total_proker}
Persentase realisasi: {pct_real}%

Detail lengkap:
{daftar_proker}

=== DATA KABINET ===
Jumlah anggota per unit: {unit_summary}

Detail anggota:
{daftar_kabinet}
"""

    if prompt := st.chat_input("Tanya sesuatu... contoh: 'Siapa saja anggota KOMINFO?' atau 'Berapa proker yang belum berjalan?'"):
        st.session_state.chat_history.append({"role": "user", "content": prompt})
        with st.chat_message("user", avatar="👤"):
            st.markdown(prompt)

        with st.chat_message("assistant", avatar="🎓"):
            with st.spinner("Sedang memproses..."):
                try:
                    client = Groq(api_key=st.secrets["GROQ_API_KEY"])
                    response = client.chat.completions.create(
                        model="llama-3.1-8b-instant",
                        max_tokens=1024,
                        messages=[
                            {"role": "system", "content": system_prompt},
                            *[{"role": m["role"], "content": m["content"]}
                              for m in st.session_state.chat_history]
                        ]
                    )
                    reply = response.choices[0].message.content
                except Exception as e:
                    reply = f"⚠️ Gagal terhubung ke AI: {str(e)}\n\nPastikan `GROQ_API_KEY` sudah diatur di `.streamlit/secrets.toml`."

                st.markdown(reply)

        st.session_state.chat_history.append({"role": "assistant", "content": reply})

    if st.session_state.chat_history:
        st.markdown("")
        if st.button("🗑️ Hapus Riwayat Chat"):
            st.session_state.chat_history = []
            st.rerun()

# ── Footer ──
st.markdown("---")
st.caption("Dashboard BEM Nusa Putra · Refresh otomatis dari Excel · Tekan 🔄 Refresh untuk memuat perubahan terbaru")

# ── Auto-refresh ──
if auto:
    time.sleep(30)
    st.cache_data.clear()
    st.rerun()