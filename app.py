"""TobaLens — Dashboard Analisis Kunjungan Wisata Kawasan Danau Toba.

Seluruh angka dibaca langsung dari data/TobaLens_Dataset.xlsx.
"""

from pathlib import Path
import pandas as pd
import plotly.graph_objects as go
import streamlit as st


DATA_PATH = Path(__file__).resolve().parent / "data" / "TobaLens_Dataset.xlsx"

PALETTE = {
    "lumut_tua": "#4A5D23",
    "lumut": "#6B7F3A",
    "sage": "#A9B98A",
    "latar": "#F1F3EA",
    "permukaan": "#FAFBF7",
    "garis_batas": "#C8D1B4",
    "merah_ulos": "#A63A2B",
    "biru_danau": "#2F6F8F",
    "teks": "#1F2617",
    "teks_redup": "#4A5240",
}

HIGHLIGHT_KAB = "Toba"


st.set_page_config(
    page_title="TobaLens — Analisis Kunjungan Wisata Danau Toba",
    page_icon="🌿",
    layout="wide",
    initial_sidebar_state="expanded",
)


def inject_css() -> None:
    """Apply flat moss-green theme, Plus Jakarta Sans font, and responsive layout rules."""
    st.markdown(
        f"""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap');

        html, body, [class*="css"], .stApp {{
            font-family: 'Plus Jakarta Sans', sans-serif;
            color: {PALETTE['teks']};
            background-color: {PALETTE['latar']};
        }}

        /* Top alignment for main content & sidebar */
        [data-testid="stHeader"] {{
            background: transparent !important;
        }}
        [data-testid="stMainBlockContainer"],
        .block-container {{
            padding-top: 2.5rem !important;
        }}
        [data-testid="stMainBlockContainer"] h1,
        .block-container h1 {{
            margin-top: 0 !important;
            padding-top: 0.25rem !important;
            line-height: 1.25 !important;
        }}

        /* Sidebar lumut tua */
        [data-testid="stSidebar"] {{
            background-color: {PALETTE['lumut_tua']};
            border-right: 1px solid #3A4A1B;
        }}
        [data-testid="stSidebarHeader"] {{
            height: auto !important;
            min-height: 0 !important;
            padding-top: 0.75rem !important;
            padding-bottom: 0 !important;
            margin-bottom: 0 !important;
        }}
        [data-testid="stSidebarUserContent"] {{
            padding-top: 1.25rem !important;
        }}
        [data-testid="stSidebar"] h2 {{
            margin-top: 0 !important;
            padding-top: 0 !important;
        }}
        [data-testid="stSidebar"] * {{
            color: {PALETTE['latar']} !important;
        }}
        [data-testid="stSidebar"] .stButton button,
        [data-testid="stSidebar"] .stButton button[data-testid="stBaseButton-secondary"],
        [data-testid="stSidebar"] .stButton button[data-testid="stBaseButton-primary"] {{
            width: 100% !important;
            display: flex !important;
            justify-content: flex-start !important;
            align-items: center !important;
            text-align: left !important;
            padding: 0.55rem 0.85rem !important;
            border-radius: 8px !important;
            border: 1px solid transparent !important;
            box-shadow: none !important;
            transition: background-color 0.15s ease, color 0.15s ease;
        }}
        [data-testid="stSidebar"] .stButton button > div,
        [data-testid="stSidebar"] .stButton button [data-testid="stMarkdownContainer"],
        [data-testid="stSidebar"] .stButton button p {{
            width: 100% !important;
            text-align: left !important;
            justify-content: flex-start !important;
            margin: 0 !important;
        }}
        [data-testid="stSidebar"] .stButton button[kind="secondary"],
        [data-testid="stSidebar"] .stButton button[data-testid="stBaseButton-secondary"] {{
            background-color: transparent !important;
            font-weight: 500 !important;
        }}
        [data-testid="stSidebar"] .stButton button[kind="secondary"]:hover,
        [data-testid="stSidebar"] .stButton button[data-testid="stBaseButton-secondary"]:hover {{
            background-color: rgba(241, 243, 234, 0.14) !important;
        }}
        [data-testid="stSidebar"] .stButton button[kind="primary"],
        [data-testid="stSidebar"] .stButton button[data-testid="stBaseButton-primary"] {{
            background-color: #FFFFFF !important;
            font-weight: 700 !important;
        }}
        [data-testid="stSidebar"] .stButton button[kind="primary"] *,
        [data-testid="stSidebar"] .stButton button[data-testid="stBaseButton-primary"] *,
        [data-testid="stSidebar"] .stButton button[kind="primary"],
        [data-testid="stSidebar"] .stButton button[data-testid="stBaseButton-primary"] {{
            color: {PALETTE['lumut_tua']} !important;
        }}
        [data-testid="stSidebar"] .stButton button[kind="primary"]:hover,
        [data-testid="stSidebar"] .stButton button[data-testid="stBaseButton-primary"]:hover {{
            background-color: #FFFFFF !important;
        }}

        /* Headings */
        h1, h2, h3 {{
            color: {PALETTE['lumut_tua']};
            font-weight: 700;
            letter-spacing: -0.01em;
        }}

        /* Flat cards */
        .tl-card {{
            background-color: {PALETTE['permukaan']};
            border: 1px solid {PALETTE['garis_batas']};
            border-radius: 8px;
            padding: 1.1rem 1.25rem;
            margin-bottom: 0.9rem;
        }}
        .tl-card-accent {{
            background-color: {PALETTE['permukaan']};
            border: 1px solid {PALETTE['garis_batas']};
            border-left: 4px solid {PALETTE['lumut_tua']};
            border-radius: 8px;
            padding: 1rem 1.2rem;
            margin-bottom: 0.9rem;
        }}
        .tl-card-toba {{
            background-color: {PALETTE['permukaan']};
            border: 1px solid {PALETTE['garis_batas']};
            border-left: 4px solid {PALETTE['merah_ulos']};
            border-radius: 8px;
            padding: 1rem 1.2rem;
            margin-bottom: 0.9rem;
        }}
        .tl-metric-label {{
            font-size: 0.85rem;
            font-weight: 600;
            color: {PALETTE['teks_redup']};
            margin-bottom: 0.25rem;
        }}
        .tl-metric-value {{
            font-size: 1.75rem;
            font-weight: 700;
            color: {PALETTE['teks']};
            line-height: 1.2;
        }}
        .tl-metric-delta {{
            font-size: 0.85rem;
            font-weight: 600;
            margin-top: 0.35rem;
            color: {PALETTE['lumut_tua']};
        }}
        .tl-metric-delta-warn {{
            font-size: 0.85rem;
            font-weight: 600;
            margin-top: 0.35rem;
            color: {PALETTE['merah_ulos']};
        }}
        .tl-tag {{
            display: inline-block;
            font-size: 0.78rem;
            font-weight: 600;
            padding: 0.18rem 0.55rem;
            border-radius: 4px;
            background-color: #E3E8D5;
            color: {PALETTE['lumut_tua']};
            margin-bottom: 0.5rem;
        }}

        /* Clickable month range selector in main area */
        .tl-month-header {{
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 0.6rem;
            margin-bottom: 0.45rem;
            font-size: 0.92rem;
            font-weight: 600;
            color: {PALETTE['teks']};
        }}
        .tl-month-range-pill {{
            font-size: 0.82rem;
            font-weight: 600;
            color: {PALETTE['lumut_tua']};
            background-color: #E3E8D5;
            padding: 0.18rem 0.65rem;
            border-radius: 999px;
        }}
        .tl-month-hint {{
            font-size: 0.8rem;
            font-weight: 400;
            color: {PALETTE['teks_redup']};
        }}
        [data-testid="stMainBlockContainer"] .stButton button {{
            border-radius: 8px !important;
            padding: 0.45rem 0.35rem !important;
            font-size: 0.84rem !important;
            font-weight: 600 !important;
            white-space: nowrap !important;
            box-shadow: none !important;
            transition: background-color 0.15s ease, border-color 0.15s ease;
        }}
        [data-testid="stMainBlockContainer"] .stButton button[kind="secondary"],
        [data-testid="stMainBlockContainer"] .stButton button[data-testid="stBaseButton-secondary"] {{
            background-color: {PALETTE['permukaan']} !important;
            color: {PALETTE['teks']} !important;
            border: 1px solid {PALETTE['garis_batas']} !important;
        }}
        [data-testid="stMainBlockContainer"] .stButton button[kind="secondary"]:hover,
        [data-testid="stMainBlockContainer"] .stButton button[data-testid="stBaseButton-secondary"]:hover {{
            background-color: #E3E8D5 !important;
            border-color: {PALETTE['lumut']} !important;
        }}
        [data-testid="stMainBlockContainer"] .stButton button[kind="primary"],
        [data-testid="stMainBlockContainer"] .stButton button[data-testid="stBaseButton-primary"],
        [data-testid="stMainBlockContainer"] .stButton button[kind="primary"] *,
        [data-testid="stMainBlockContainer"] .stButton button[data-testid="stBaseButton-primary"] * {{
            background-color: {PALETTE['lumut_tua']} !important;
            color: #FFFFFF !important;
            border-color: {PALETTE['lumut_tua']} !important;
        }}
        [data-testid="stMainBlockContainer"] .stButton button[kind="primary"]:hover,
        [data-testid="stMainBlockContainer"] .stButton button[data-testid="stBaseButton-primary"]:hover,
        [data-testid="stMainBlockContainer"] .stButton button[kind="primary"]:hover *,
        [data-testid="stMainBlockContainer"] .stButton button[data-testid="stBaseButton-primary"]:hover * {{
            background-color: #3E4F1D !important;
            border-color: #3E4F1D !important;
        }}

        /* Responsive adjustments for mobile */
        @media (max-width: 768px) {{
            .block-container {{
                padding-left: 1rem !important;
                padding-right: 1rem !important;
                padding-top: 1.25rem !important;
            }}
            .tl-metric-value {{
                font-size: 1.45rem;
            }}
            h1 {{
                font-size: 1.55rem !important;
            }}
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def fmt_int(value: float | int) -> str:
    """Format integer with Indonesian dot thousand separator."""
    return f"{int(round(value)):,}".replace(",", ".")


def fmt_pct(ratio: float, decimals: int = 1, signed: bool = False) -> str:
    """Format ratio (e.g. 0.194) into Indonesian percentage string (19,4%)."""
    pct = ratio * 100
    sign = "+" if signed and pct > 0 else ""
    formatted = f"{pct:.{decimals}f}".replace(".", ",")
    return f"{sign}{formatted}%"


def fmt_pp(diff_ratio: float, decimals: int = 1) -> str:
    """Format percentage-point difference in Indonesian."""
    pp = diff_ratio * 100
    sign = "+" if pp > 0 else ""
    formatted = f"{pp:.{decimals}f}".replace(".", ",")
    return f"{sign}{formatted} poin persentase"


@st.cache_data
def load_wisnus() -> pd.DataFrame:
    return pd.read_excel(DATA_PATH, sheet_name="Wisnus_Kab")


@st.cache_data
def load_wisman() -> pd.DataFrame:
    return pd.read_excel(DATA_PATH, sheet_name="Wisman_Sumut")


@st.cache_data
def load_dalam_angka() -> pd.DataFrame:
    return pd.read_excel(DATA_PATH, sheet_name="Dalam_Angka")


@st.cache_data
def load_sumber() -> pd.DataFrame:
    return pd.read_excel(DATA_PATH, sheet_name="Sumber")


@st.cache_data
def prepare_wisnus_summary(df_wisnus: pd.DataFrame) -> pd.DataFrame:
    """Compute 2024 vs 2025 comparison metrics per kabupaten from Wisnus_Kab."""
    pivoted = df_wisnus.pivot(
        index="kabupaten", columns="tahun", values="jumlah_perjalanan"
    ).reset_index()
    pivoted.columns.name = None
    pivoted = pivoted.rename(columns={2024: "jumlah_2024", 2025: "jumlah_2025"})

    total_2024 = pivoted["jumlah_2024"].sum()
    total_2025 = pivoted["jumlah_2025"].sum()

    pivoted["selisih"] = pivoted["jumlah_2025"] - pivoted["jumlah_2024"]
    pivoted["pertumbuhan"] = pivoted["selisih"] / pivoted["jumlah_2024"]
    pivoted["pangsa_2024"] = pivoted["jumlah_2024"] / total_2024
    pivoted["pangsa_2025"] = pivoted["jumlah_2025"] / total_2025
    pivoted["perubahan_pangsa"] = pivoted["pangsa_2025"] - pivoted["pangsa_2024"]
    pivoted["peringkat_2025"] = (
        pivoted["jumlah_2025"].rank(ascending=False, method="min").astype(int)
    )
    pivoted["peringkat_pertumbuhan"] = (
        pivoted["pertumbuhan"].rank(ascending=False, method="min").astype(int)
    )
    return pivoted.sort_values("jumlah_2025", ascending=False).reset_index(drop=True)


def apply_plotly_theme(fig: go.Figure, height: int = 420) -> go.Figure:
    """Apply consistent flat moss-green layout to Plotly figures."""
    fig.update_layout(
        font=dict(family="Plus Jakarta Sans, sans-serif", color=PALETTE["teks"], size=13),
        paper_bgcolor=PALETTE["permukaan"],
        plot_bgcolor=PALETTE["permukaan"],
        height=height,
        margin=dict(l=16, r=24, t=44, b=24),
        hoverlabel=dict(bgcolor=PALETTE["permukaan"], font_color=PALETTE["teks"]),
    )
    fig.update_xaxes(gridcolor=PALETTE["sage"], gridwidth=0.6, zerolinecolor=PALETTE["sage"])
    fig.update_yaxes(gridcolor=PALETTE["sage"], gridwidth=0.6, zerolinecolor=PALETTE["sage"])
    return fig


def render_ringkasan(df_summary: pd.DataFrame, df_wisnus: pd.DataFrame) -> None:
    st.title("Ringkasan analisis kunjungan wisata Danau Toba")
    st.caption(
        "Pemantauan pemerataan perjalanan wisatawan nusantara (Januari–Mei 2024 & 2025) "
        "dan pola musiman wisatawan mancanegara Provinsi Sumatera Utara (2026)."
    )

    total_2024 = df_summary["jumlah_2024"].sum()
    total_2025 = df_summary["jumlah_2025"].sum()
    selisih_kawasan = total_2025 - total_2024
    pertumbuhan_kawasan = selisih_kawasan / total_2024

    top_row = df_summary.loc[df_summary["jumlah_2025"].idxmax()]
    toba_row = df_summary.loc[df_summary["kabupaten"] == HIGHLIGHT_KAB].iloc[0]

    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.markdown(
            f"""
            <div class="tl-card">
                <div class="tl-metric-label">Total perjalanan 2025 (Jan–Mei)</div>
                <div class="tl-metric-value">{fmt_int(total_2025)}</div>
                <div class="tl-metric-delta">{fmt_pct(pertumbuhan_kawasan, 1, signed=True)} dibanding 2024</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col2:
        st.markdown(
            f"""
            <div class="tl-card">
                <div class="tl-metric-label">Pertumbuhan kawasan</div>
                <div class="tl-metric-value">{fmt_pct(pertumbuhan_kawasan, 1)}</div>
                <div class="tl-metric-delta">+{fmt_int(selisih_kawasan)} perjalanan</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col3:
        st.markdown(
            f"""
            <div class="tl-card">
                <div class="tl-metric-label">Kabupaten terbanyak (2025)</div>
                <div class="tl-metric-value">{top_row['kabupaten']}</div>
                <div class="tl-metric-delta">{fmt_int(top_row['jumlah_2025'])} perjalanan ({fmt_pct(top_row['pangsa_2025'], 1)})</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col4:
        st.markdown(
            f"""
            <div class="tl-card-toba">
                <div class="tl-metric-label">Pertumbuhan Kabupaten {HIGHLIGHT_KAB}</div>
                <div class="tl-metric-value">{fmt_pct(toba_row['pertumbuhan'], 1)}</div>
                <div class="tl-metric-delta-warn">+{fmt_int(toba_row['selisih'])} perjalanan (terendah di kawasan)</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("---")
    left, right = st.columns([1.05, 1])
    with left:
        st.subheader("Latar belakang masalah")
        st.markdown(
            """
            <div class="tl-card-accent">
                Kawasan Destinasi Pariwisata Super Prioritas (DPSP) Danau Toba mencakup delapan kabupaten.
                Meskipun total perjalanan wisatawan nusantara meningkat pada awal 2025, arus kunjungan masih
                terkonsentrasi di kabupaten penyangga bagian utara seperti Simalungun dan Karo.
                Ketimpangan pertumbuhan membuat kabupaten inti di tepi danau—terutama Kabupaten Toba—tumbuh
                jauh lebih lambat dibandingkan rata-rata kawasan.
            </div>
            """,
            unsafe_allow_html=True,
        )
    with right:
        st.subheader("Tiga pertanyaan analisis")
        st.markdown(
            """
            <div class="tl-card">
                <ol style="margin:0; padding-left:1.2rem; line-height:1.65;">
                    <li>Bagaimana pemerataan perjalanan wisatawan nusantara di 8 kabupaten kawasan Danau Toba pada Januari–Mei 2024 dan 2025?</li>
                    <li>Bagaimana pola musiman kunjungan wisatawan mancanegara tingkat Provinsi Sumatera Utara sepanjang tahun 2026?</li>
                    <li>Bagaimana tren kunjungan tahunan antar kabupaten (2019–2025) berdasarkan publikasi BPS Dalam Angka?</li>
                </ol>
            </div>
            """,
            unsafe_allow_html=True,
        )

    periode_label = df_wisnus["periode"].iloc[0]
    st.info(
        f"Catatan cakupan: Metrik di atas menghitung perjalanan wisatawan nusantara pada periode {periode_label} "
        f"untuk {df_summary['kabupaten'].nunique()} kabupaten DPSP Danau Toba. Satuannya adalah jumlah perjalanan, bukan orang unik."
    )


def render_pemerataan(df_summary: pd.DataFrame, df_wisnus: pd.DataFrame) -> None:
    st.title("Pemerataan antar kabupaten")
    st.caption(
        "Perbandingan volume perjalanan wisatawan nusantara (Januari–Mei) dan laju pertumbuhan 2024 ke 2025. "
        "Kabupaten Toba disorot dengan warna merah ulos."
    )

    fcol1, fcol2 = st.columns([1, 2.2])
    with fcol1:
        tahun_opsi = sorted(df_wisnus["tahun"].unique().tolist(), reverse=True)
        tahun_pilih = st.selectbox("Pilih tahun peringkat", tahun_opsi, index=0)
    with fcol2:
        semua_kab = df_summary["kabupaten"].tolist()
        kab_pilih = st.multiselect(
            "Pilih kabupaten",
            options=semua_kab,
            default=semua_kab,
            placeholder="Pilih minimal satu kabupaten",
        )

    if not kab_pilih:
        st.warning("Silakan pilih minimal satu kabupaten untuk menampilkan grafik dan tabel.")
        return

    df_filt = df_summary[df_summary["kabupaten"].isin(kab_pilih)].copy()
    kolom_tahun = f"jumlah_{tahun_pilih}"

    # 1. Horizontal bar peringkat
    df_rank = df_filt.sort_values(kolom_tahun, ascending=True)
    colors_rank = [
        PALETTE["merah_ulos"] if kab == HIGHLIGHT_KAB else PALETTE["lumut"]
        for kab in df_rank["kabupaten"]
    ]
    fig_rank = go.Figure(
        go.Bar(
            x=df_rank[kolom_tahun],
            y=df_rank["kabupaten"],
            orientation="h",
            marker_color=colors_rank,
            text=[fmt_int(v) for v in df_rank[kolom_tahun]],
            textposition="outside",
            cliponaxis=False,
            hovertemplate="<b>%{y}</b><br>Perjalanan " + str(tahun_pilih) + ": %{x:,.0f}<extra></extra>",
        )
    )
    fig_rank.update_layout(
        title=f"Peringkat jumlah perjalanan wisatawan nusantara (Jan–Mei {tahun_pilih})",
        xaxis_title="Jumlah perjalanan",
        yaxis_title="",
        showlegend=False,
    )
    apply_plotly_theme(fig_rank, height=400)
    st.plotly_chart(fig_rank, width="stretch")

    # 2. Bar pertumbuhan 2024 -> 2025 dengan garis rata-rata kawasan
    avg_growth_pct = (
        (df_summary["jumlah_2025"].sum() - df_summary["jumlah_2024"].sum())
        / df_summary["jumlah_2024"].sum()
    ) * 100

    df_growth = df_filt.sort_values("pertumbuhan", ascending=False)
    colors_growth = [
        PALETTE["merah_ulos"] if kab == HIGHLIGHT_KAB else PALETTE["lumut"]
        for kab in df_growth["kabupaten"]
    ]
    fig_growth = go.Figure(
        go.Bar(
            x=df_growth["kabupaten"],
            y=df_growth["pertumbuhan"] * 100,
            marker_color=colors_growth,
            text=[fmt_pct(v, 1) for v in df_growth["pertumbuhan"]],
            textposition="outside",
            cliponaxis=False,
            hovertemplate="<b>%{x}</b><br>Pertumbuhan: %{y:.1f}%<extra></extra>",
        )
    )
    fig_growth.add_hline(
        y=avg_growth_pct,
        line_dash="dash",
        line_color=PALETTE["lumut_tua"],
        line_width=2,
        annotation_text=f"Rata-rata kawasan: {f'{avg_growth_pct:.1f}'.replace('.', ',')}%",
        annotation_position="top right",
        annotation_font_color=PALETTE["lumut_tua"],
    )
    fig_growth.update_layout(
        title="Pertumbuhan perjalanan 2024 ke 2025 (%) dibanding rata-rata kawasan",
        xaxis_title="",
        yaxis_title="Pertumbuhan (%)",
        showlegend=False,
    )
    apply_plotly_theme(fig_growth, height=400)
    st.plotly_chart(fig_growth, width="stretch")

    # 3. Tabel pangsa
    st.subheader("Tabel pangsa dan pertumbuhan per kabupaten")
    tabel_tampil = pd.DataFrame(
        {
            "Kabupaten": df_filt["kabupaten"],
            "Peringkat 2025": df_filt["peringkat_2025"],
            "Jan–Mei 2024": df_filt["jumlah_2024"].map(fmt_int),
            "Jan–Mei 2025": df_filt["jumlah_2025"].map(fmt_int),
            "Selisih": df_filt["selisih"].map(lambda x: f"+{fmt_int(x)}" if x > 0 else fmt_int(x)),
            "Pertumbuhan": df_filt["pertumbuhan"].map(lambda x: fmt_pct(x, 1, signed=True)),
            "Pangsa 2024": df_filt["pangsa_2024"].map(lambda x: fmt_pct(x, 1)),
            "Pangsa 2025": df_filt["pangsa_2025"].map(lambda x: fmt_pct(x, 1)),
            "Perubahan pangsa": df_filt["perubahan_pangsa"].map(lambda x: fmt_pp(x, 1)),
        }
    )
    st.dataframe(tabel_tampil, width="stretch", hide_index=True)


def render_pola_musiman(df_wisman: pd.DataFrame) -> None:
    st.title("Pola musiman wisatawan mancanegara")
    st.caption("Perkembangan bulanan kunjungan wisatawan mancanegara (wisman) tahun 2026.")

    st.warning(
        "Catatan cakupan wilayah: Data wisman di bawah ini adalah data tingkat **Provinsi Sumatera Utara**, "
        "bukan khusus Kabupaten Toba atau kawasan Danau Toba. Data ini tidak digabungkan dengan data wisnus kabupaten."
    )

    df_w = df_wisman.sort_values("bulan_ke").reset_index(drop=True)
    bulan_list = df_w["bulan"].tolist()
    n_bulan = len(bulan_list)

    if "wisman_idx_start" not in st.session_state:
        st.session_state.wisman_idx_start = 0
    if "wisman_idx_end" not in st.session_state:
        st.session_state.wisman_idx_end = n_bulan - 1
    if "wisman_picking_end" not in st.session_state:
        st.session_state.wisman_picking_end = False

    idx_start = max(0, min(st.session_state.wisman_idx_start, n_bulan - 1))
    idx_end = max(idx_start, min(st.session_state.wisman_idx_end, n_bulan - 1))
    start_bulan = bulan_list[idx_start]
    end_bulan = bulan_list[idx_end]
    range_label = start_bulan if start_bulan == end_bulan else f"{start_bulan} – {end_bulan}"
    hint_text = (
        "Klik bulan akhir untuk melengkapi rentang"
        if st.session_state.wisman_picking_end
        else "Klik bulan awal lalu bulan akhir untuk memilih rentang"
    )

    h_col, reset_col = st.columns([6, 1], vertical_alignment="center")
    with h_col:
        st.markdown(
            f"""
            <div class="tl-month-header">
                <span>Pilih rentang bulan (2026)</span>
                <span class="tl-month-range-pill">{range_label}</span>
                <span class="tl-month-hint">{hint_text}</span>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with reset_col:
        if st.button(
            "Semua",
            key="wisman_reset_bulan",
            type="secondary",
            width="stretch",
            disabled=(idx_start == 0 and idx_end == n_bulan - 1 and not st.session_state.wisman_picking_end),
        ):
            st.session_state.wisman_idx_start = 0
            st.session_state.wisman_idx_end = n_bulan - 1
            st.session_state.wisman_picking_end = False
            st.rerun()

    month_cols = st.columns(n_bulan, gap="small")
    for i, b in enumerate(bulan_list):
        is_active = idx_start <= i <= idx_end
        with month_cols[i]:
            if st.button(
                b,
                key=f"wisman_bulan_{i}",
                type="primary" if is_active else "secondary",
                width="stretch",
            ):
                if not st.session_state.wisman_picking_end:
                    st.session_state.wisman_idx_start = i
                    st.session_state.wisman_idx_end = i
                    st.session_state.wisman_picking_end = True
                else:
                    s = st.session_state.wisman_idx_start
                    st.session_state.wisman_idx_start = min(s, i)
                    st.session_state.wisman_idx_end = max(s, i)
                    st.session_state.wisman_picking_end = False
                st.rerun()

    df_slice = df_w.iloc[idx_start : idx_end + 1].copy()

    # Handle missing months safely
    valid_df = df_slice.dropna(subset=["jumlah_wisman"])
    missing_months = df_slice.loc[df_slice["jumlah_wisman"].isna(), "bulan"].tolist()

    if not valid_df.empty:
        peak_row = valid_df.loc[valid_df["jumlah_wisman"].idxmax()]
        low_row = valid_df.loc[valid_df["jumlah_wisman"].idxmin()]
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown(
                f"""
                <div class="tl-card">
                    <div class="tl-metric-label">Puncak kunjungan (rentang terpilih)</div>
                    <div class="tl-metric-value">{fmt_int(peak_row['jumlah_wisman'])}</div>
                    <div class="tl-metric-delta">Bulan {peak_row['bulan']} 2026</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
        with c2:
            st.markdown(
                f"""
                <div class="tl-card">
                    <div class="tl-metric-label">Kunjungan terendah (rentang terpilih)</div>
                    <div class="tl-metric-value">{fmt_int(low_row['jumlah_wisman'])}</div>
                    <div class="tl-metric-delta">Bulan {low_row['bulan']} 2026</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
        with c3:
            missing_text = ", ".join(missing_months) if missing_months else "Tidak ada"
            st.markdown(
                f"""
                <div class="tl-card">
                    <div class="tl-metric-label">Bulan tanpa data (kosong)</div>
                    <div class="tl-metric-value">{len(missing_months)}</div>
                    <div class="tl-metric-delta">{missing_text}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    fig_line = go.Figure(
        go.Scatter(
            x=df_slice["bulan"],
            y=df_slice["jumlah_wisman"],
            mode="lines+markers",
            connectgaps=False,
            line=dict(color=PALETTE["biru_danau"], width=3),
            marker=dict(size=9, color=PALETTE["biru_danau"]),
            hovertemplate="<b>%{x} 2026</b><br>Wisman Sumut: %{y:,.0f} kunjungan<extra></extra>",
        )
    )
    fig_line.update_layout(
        title="Kunjungan wisatawan mancanegara Provinsi Sumatera Utara (2026)",
        xaxis_title="Bulan",
        yaxis_title="Jumlah kunjungan wisman",
    )
    apply_plotly_theme(fig_line, height=410)
    st.plotly_chart(fig_line, width="stretch")

    if missing_months:
        st.info(
            f"Bulan **{', '.join(missing_months)}** sengaja dibiarkan kosong sesuai dataset karena angka resmi "
            "dari rilis BPS Provinsi Sumatera Utara belum tersedia. Garis grafik tidak disambung (tanpa interpolasi)."
        )

    tabel_wisman = pd.DataFrame(
        {
            "Bulan": df_slice["bulan"],
            "Jumlah wisman": df_slice["jumlah_wisman"].apply(
                lambda x: fmt_int(x) if pd.notna(x) else "Kosong (belum diisi)"
            ),
            "Perubahan resmi (MtM)": df_slice["perubahan_resmi_mtm"].apply(
                lambda x: fmt_pct(x, 2, signed=True) if pd.notna(x) else "Kosong"
            ),
            "Status verifikasi": df_slice["status_verifikasi"],
        }
    )
    st.dataframe(tabel_wisman, width="stretch", hide_index=True)


def render_tren_tahunan(df_dalam_angka: pd.DataFrame) -> None:
    st.title("Tren tahunan antar kabupaten (2019–2025)")
    st.caption("Pembacaan otomatis dari sheet Dalam_Angka pada data/TobaLens_Dataset.xlsx.")

    terisi = df_dalam_angka.dropna(subset=["jumlah_kunjungan"]).copy()
    if terisi.empty:
        st.warning(
            "Data tahunan pada sheet **Dalam_Angka** (2019–2025) saat ini masih kosong. "
            "Kolom `jumlah_kunjungan` sengaja dibiarkan kosong (sel kuning) menunggu pengisian manual "
            "dari publikasi resmi BPS *Kabupaten Dalam Angka* masing-masing daerah."
        )
        st.subheader("Kerangka publikasi rujukan yang tersedia")
        ringkas_pub = (
            df_dalam_angka[["kabupaten", "sumber_publikasi"]]
            .drop_duplicates()
            .rename(
                columns={
                    "kabupaten": "Kabupaten",
                    "sumber_publikasi": "Sumber publikasi BPS rujukan",
                }
            )
        )
        st.dataframe(ringkas_pub, width="stretch", hide_index=True)
        return

    semua_kab = sorted(terisi["kabupaten"].unique().tolist())
    kab_pilih = st.multiselect("Pilih kabupaten", options=semua_kab, default=semua_kab)
    df_plot = terisi[terisi["kabupaten"].isin(kab_pilih)].sort_values("tahun")

    fig = go.Figure()
    for kab in kab_pilih:
        sub = df_plot[df_plot["kabupaten"] == kab]
        is_toba = kab == HIGHLIGHT_KAB
        fig.add_trace(
            go.Scatter(
                x=sub["tahun"],
                y=sub["jumlah_kunjungan"],
                mode="lines+markers",
                name=kab,
                line=dict(
                    color=PALETTE["merah_ulos"] if is_toba else PALETTE["lumut"],
                    width=3 if is_toba else 2,
                ),
            )
        )
    fig.update_layout(
        title="Tren jumlah kunjungan tahunan per kabupaten",
        xaxis_title="Tahun",
        yaxis_title="Jumlah kunjungan",
    )
    apply_plotly_theme(fig, height=430)
    st.plotly_chart(fig, width="stretch")


def render_insight_rekomendasi(df_summary: pd.DataFrame, df_wisman: pd.DataFrame) -> None:
    st.title("Insight dan rekomendasi")
    st.caption("Seluruh temuan dihitung otomatis dari dataset tanpa angka yang ditulis manual.")

    # Compute 4 dynamic insights from df_summary
    total_2025 = df_summary["jumlah_2025"].sum()
    total_2024 = df_summary["jumlah_2024"].sum()
    pertumbuhan_kawasan = (total_2025 - total_2024) / total_2024

    sim_karo = df_summary[df_summary["kabupaten"].isin(["Simalungun", "Karo"])]
    sim_karo_2025 = sim_karo["jumlah_2025"].sum()
    sim_karo_pangsa_2025 = sim_karo["pangsa_2025"].sum()
    sim_karo_pangsa_2024 = sim_karo["pangsa_2024"].sum()

    lowest_row = df_summary.loc[df_summary["pertumbuhan"].idxmin()]
    toba_row = df_summary.loc[df_summary["kabupaten"] == HIGHLIGHT_KAB].iloc[0]
    samosir_row = df_summary.loc[df_summary["kabupaten"] == "Samosir"].iloc[0]
    top_growth_row = df_summary.loc[df_summary["pertumbuhan"].idxmax()]

    st.subheader("Empat temuan utama")

    c1, c2 = st.columns(2)
    with c1:
        st.markdown(
            f"""
            <div class="tl-card-accent">
                <span class="tl-tag">Temuan 1 · Konsentrasi wilayah penyangga</span>
                <p style="margin:0;">
                    Simalungun dan Karo menyerap <strong>{fmt_pct(sim_karo_pangsa_2025, 1)}</strong> dari seluruh perjalanan
                    wisatawan nusantara kawasan Danau Toba pada Januari–Mei 2025
                    (<strong>{fmt_int(sim_karo_2025)}</strong> dari {fmt_int(total_2025)} perjalanan),
                    meningkat dari {fmt_pct(sim_karo_pangsa_2024, 1)} pada periode yang sama tahun 2024.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown(
            f"""
            <div class="tl-card-toba">
                <span class="tl-tag">Temuan 3 · Penurunan pangsa Kabupaten {HIGHLIGHT_KAB}</span>
                <p style="margin:0;">
                    Akibat laju pertumbuhan yang tertinggal, pangsa Kabupaten {HIGHLIGHT_KAB} menyusut dari
                    <strong>{fmt_pct(toba_row['pangsa_2024'], 1)}</strong> pada 2024 menjadi
                    <strong>{fmt_pct(toba_row['pangsa_2025'], 1)}</strong> pada 2025
                    (turun <strong>{fmt_pp(toba_row['perubahan_pangsa'], 1)}</strong>).
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f"""
            <div class="tl-card-toba">
                <span class="tl-tag">Temuan 2 · Pertumbuhan {lowest_row['kabupaten']} terendah</span>
                <p style="margin:0;">
                    Kabupaten {lowest_row['kabupaten']} mencatat pertumbuhan terendah di antara delapan kabupaten,
                    yakni <strong>{fmt_pct(lowest_row['pertumbuhan'], 1)}</strong>
                    (dari {fmt_int(lowest_row['jumlah_2024'])} menjadi {fmt_int(lowest_row['jumlah_2025'])} perjalanan),
                    jauh di bawah rata-rata kawasan sebesar <strong>{fmt_pct(pertumbuhan_kawasan, 1)}</strong>.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown(
            f"""
            <div class="tl-card-accent">
                <span class="tl-tag">Temuan 4 · Peringkat pertumbuhan Samosir</span>
                <p style="margin:0;">
                    Berdasarkan pemeringkatan laju pertumbuhan 2024–2025, Kabupaten Samosir menempati
                    <strong>peringkat ke-{int(samosir_row['peringkat_pertumbuhan'])}</strong> dari 8 kabupaten
                    dengan pertumbuhan <strong>{fmt_pct(samosir_row['pertumbuhan'], 1)}</strong>
                    (+{fmt_int(samosir_row['selisih'])} perjalanan), tepat di bawah {top_growth_row['kabupaten']}
                    ({fmt_pct(top_growth_row['pertumbuhan'], 1)}) dan Simalungun.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.subheader("Dua rekomendasi berbasis temuan")
    r1, r2 = st.columns(2)
    with r1:
        st.markdown(
            f"""
            <div class="tl-card">
                <span class="tl-tag">Rekomendasi 1 · Paket wisata lintas penyangga–inti</span>
                <p style="margin:0;">
                    Mengingat <strong>{fmt_pct(sim_karo_pangsa_2025, 1)}</strong> perjalanan masih terpusat di Simalungun dan Karo,
                    pengelola destinasi perlu mengemas rute terpadu (transportasi wisata dan tiket terusan) yang
                    mengarahkan wisatawan dari pintu masuk Simalungun menuju destinasi inti di Kabupaten {HIGHLIGHT_KAB}
                    dan Samosir agar sebaran kunjungan lebih merata.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with r2:
        st.markdown(
            f"""
            <div class="tl-card">
                <span class="tl-tag">Rekomendasi 2 · Akselerasi daya tarik & kalender data Kabupaten {HIGHLIGHT_KAB}</span>
                <p style="margin:0;">
                    Untuk mengejar ketertinggalan pertumbuhan Kabupaten {HIGHLIGHT_KAB} ({fmt_pct(toba_row['pertumbuhan'], 1)} vs
                    Samosir {fmt_pct(samosir_row['pertumbuhan'], 1)}), pemerintah daerah disarankan memusatkan kalender acara
                    budaya dan olahraga air pada periode paruh pertama tahun (Januari–Mei) serta melengkapi pelaporan
                    kunjungan bulanan dan tahunan pada kerangka <em>Dalam Angka</em>.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    valid_wisman = df_wisman.dropna(subset=["jumlah_wisman"])
    if not valid_wisman.empty:
        peak_w = valid_wisman.loc[valid_wisman["jumlah_wisman"].idxmax()]
        st.caption(
            f"Konteks tambahan tingkat provinsi: Puncak wisman Sumatera Utara tahun 2026 sejauh ini tercatat pada "
            f"bulan {peak_w['bulan']} ({fmt_int(peak_w['jumlah_wisman'])} kunjungan)."
        )


def render_tentang_data(
    df_wisnus: pd.DataFrame, df_wisman: pd.DataFrame, df_sumber: pd.DataFrame
) -> None:
    st.title("Tentang data dan metodologi")
    st.caption("Transparansi variabel, periode cakupan, keterbatasan data, dan daftar sumber resmi.")

    c1, c2 = st.columns(2)
    with c1:
        st.markdown(
            f"""
            <div class="tl-card">
                <h3 style="margin-top:0;">Variabel dan periode</h3>
                <ul style="margin-bottom:0; padding-left:1.2rem; line-height:1.65;">
                    <li><strong>Wisnus_Kab ({len(df_wisnus)} baris):</strong> Jumlah perjalanan wisatawan nusantara pada 8 kabupaten kawasan DPSP Danau Toba, periode {df_wisnus['periode'].iloc[0]} tahun 2024 dan 2025.</li>
                    <li><strong>Wisman_Sumut ({len(df_wisman)} baris):</strong> Jumlah kunjungan wisatawan mancanegara tingkat Provinsi Sumatera Utara dan perubahan bulan ke bulan (MtM), Januari–September 2026.</li>
                    <li><strong>Dalam_Angka (56 baris kerangka):</strong> Kerangka tahunan 2019–2025 untuk 8 kabupaten dari publikasi BPS Dalam Angka (belum terisi).</li>
                </ul>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            """
            <div class="tl-card-toba">
                <h3 style="margin-top:0;">Keterbatasan data</h3>
                <ul style="margin-bottom:0; padding-left:1.2rem; line-height:1.65;">
                    <li><strong>Satuan perjalanan:</strong> Angka wisnus menghitung jumlah perjalanan wisatawan nusantara, bukan jumlah orang unik.</li>
                    <li><strong>Periode terbatas:</strong> Data wisnus kabupaten hanya mencakup Januari–Mei (2024 & 2025), belum tersedia deret bulanan per kabupaten.</li>
                    <li><strong>Perbedaan tingkat wilayah:</strong> Data wisman berada pada level Provinsi Sumatera Utara, sehingga tidak dicampur dengan angka wisnus kabupaten.</li>
                    <li><strong>Sel kosong & status verifikasi:</strong> Bulan Agustus 2026 (wisman) dan sheet Dalam_Angka dibiarkan kosong tanpa estimasi. Angka wisnus dikutip dari GoodStats (merujuk tabel Kemenpar) dan berstatus belum dicocokkan langsung dengan tabel asli Kemenpar.</li>
                </ul>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.subheader("Daftar sumber data")
    tabel_sumber = df_sumber.rename(
        columns={
            "id": "ID",
            "nama_sumber": "Nama sumber",
            "penerbit": "Penerbit",
            "tautan": "Tautan",
            "jenis": "Jenis",
            "status_akses_saat_dikumpulkan": "Status akses",
            "tanggal_akses": "Tanggal akses",
        }
    )
    st.dataframe(tabel_sumber, width="stretch", hide_index=True)


def main() -> None:
    inject_css()

    if not DATA_PATH.exists():
        st.error(f"Berkas dataset tidak ditemukan di: {DATA_PATH}")
        st.stop()

    df_wisnus = load_wisnus()
    df_wisman = load_wisman()
    df_dalam_angka = load_dalam_angka()
    df_sumber = load_sumber()
    df_summary = prepare_wisnus_summary(df_wisnus)

    pages = [
        "Ringkasan",
        "Pemerataan antar kabupaten",
        "Pola musiman",
        "Tren tahunan",
        "Insight dan rekomendasi",
        "Tentang data",
    ]
    if "halaman" not in st.session_state:
        st.session_state.halaman = pages[0]

    with st.sidebar:
        st.markdown("## TobaLens")
        st.markdown(
            "<p style='font-size:0.88rem; opacity:0.9; margin-top:-0.4rem;'>"
            "Analisis Kunjungan Wisata Kawasan Danau Toba</p>",
            unsafe_allow_html=True,
        )
        st.markdown("---")
        for page in pages:
            is_active = st.session_state.halaman == page
            if st.button(
                page,
                key=f"nav_{page}",
                type="primary" if is_active else "secondary",
                width="stretch",
            ):
                if not is_active:
                    st.session_state.halaman = page
                    st.rerun()
        halaman = st.session_state.halaman

    if halaman == "Ringkasan":
        render_ringkasan(df_summary, df_wisnus)
    elif halaman == "Pemerataan antar kabupaten":
        render_pemerataan(df_summary, df_wisnus)
    elif halaman == "Pola musiman":
        render_pola_musiman(df_wisman)
    elif halaman == "Tren tahunan":
        render_tren_tahunan(df_dalam_angka)
    elif halaman == "Insight dan rekomendasi":
        render_insight_rekomendasi(df_summary, df_wisman)
    elif halaman == "Tentang data":
        render_tentang_data(df_wisnus, df_wisman, df_sumber)


if __name__ == "__main__":
    main()
