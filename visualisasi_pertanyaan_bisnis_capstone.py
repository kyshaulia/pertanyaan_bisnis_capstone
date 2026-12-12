# -*- coding: utf-8 -*-
"""Dashboard Analitik Penjualan UMKM (Net Revenue & Refund-Aware)"""

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go

# ==============================================================================
# 1. KONFIGURASI HALAMAN
# ==============================================================================
st.set_page_config(
    page_title="Dashboard Analitik Penjualan UMKM",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Pemetaan nama bulan Indonesia -> Inggris untuk parsing tanggal campuran (2025 & 2026)
BULAN_MAP = {
    'januari': 'January', 'februari': 'February', 'maret': 'March',
    'april': 'April', 'mei': 'May', 'juni': 'June',
    'juli': 'July', 'agustus': 'August', 'september': 'September',
    'oktober': 'October', 'november': 'November', 'desember': 'December'
}

def parse_tanggal_campuran(val):
    s = str(val).strip()
    parts = s.split(' ')
    if len(parts) >= 3:
        b_low = parts[1].lower()
        if b_low in BULAN_MAP:
            parts[1] = BULAN_MAP[b_low]
        s = ' '.join(parts)
    return pd.to_datetime(s, dayfirst=True, errors='coerce')

def format_rupiah(angka):
    return f"Rp{angka:,.0f}".replace(",", ".")

def klasifikasi_harga(harga):
    if harga < 50000:
        return "< Rp50.000 (Ekonomis)"
    elif harga <= 100000:
        return "Rp50.000 – Rp100.000 (Menengah)"
    else:
        return "> Rp100.000 (Premium)"

# ==============================================================================
# 2. LOAD & DATA CLEANING (DENGAN PERHITUNGAN NET / REFUND)
# ==============================================================================
@st.cache_data
def load_data(file_path):
    df = pd.read_excel(file_path, sheet_name="Sheet1")

    # Parsing tanggal campuran (ID & EN)
    df['Tanggal'] = df['Tanggal Disimpan'].apply(parse_tanggal_campuran)
    df['Date'] = df['Tanggal'].dt.date
    df['Tahun'] = df['Tanggal'].dt.year
    df['Bulan_Num'] = df['Tanggal'].dt.month
    df['Periode_Bulan'] = df['Tanggal'].dt.to_period('M').astype(str)
    df['Periode_Minggu'] = df['Tanggal'].dt.to_period('W').apply(lambda r: str(r.start_time.date()))
    df['Periode_Kuartal'] = df['Tanggal'].dt.to_period('Q').astype(str)

    # Normalisasi kapitalisasi kategori (misal: 'jas pria' & 'Jas Pria' -> 'Jas Pria')
    df['Kategori_Clean'] = df['Kategori'].astype(str).str.strip().str.title()

    # Segmentasi rentang harga
    df['Kelompok_Harga'] = df['Harga Jual'].apply(klasifikasi_harga)

    # Pastikan kolom numerik aman dari NaN
    df['Total Item'] = pd.to_numeric(df['Total Item'], errors='coerce').fillna(0)
    df['Jumlah Refund'] = pd.to_numeric(df['Jumlah Refund'], errors='coerce').fillna(0)
    df['Harga Jual'] = pd.to_numeric(df['Harga Jual'], errors='coerce').fillna(0)
    df['Total Harga'] = pd.to_numeric(df['Total Harga'], errors='coerce').fillna(0)

    # Perhitungan Nilai Bersih (Net) setelah dikurangi Refund
    df['Unit_Bersih'] = (df['Total Item'] - df['Jumlah Refund']).clip(lower=0)
    df['Nominal_Refund'] = df['Jumlah Refund'] * df['Harga Jual']
    df['Omzet_Bersih'] = (df['Total Harga'] - df['Nominal_Refund']).clip(lower=0)

    return df

FILE_DEFAULT = "Transaksi_Item_2025_2026_Gabungan.xlsx"

st.sidebar.header("⚙️ Pengaturan & Filter Data")
uploaded_file = st.sidebar.file_uploader("Upload Dataset Excel (Opsional)", type=["xlsx"])

try:
    df_raw = load_data(uploaded_file if uploaded_file is not None else FILE_DEFAULT)
except Exception as e:
    st.error(f"Gagal memuat file `{FILE_DEFAULT}`. Pastikan file berada di folder yang sama dengan `app.py`. Detail: {e}")
    st.stop()

# Filter Sidebar
tahun_opsi = ["Semua Tahun (2025–2026)"] + sorted(df_raw['Tahun'].dropna().unique().tolist())
pilih_tahun = st.sidebar.selectbox("Pilih Tahun:", tahun_opsi)

if pilih_tahun != "Semua Tahun (2025–2026)":
    df_filtered = df_raw[df_raw['Tahun'] == pilih_tahun].copy()
else:
    df_filtered = df_raw.copy()

min_date = df_filtered['Date'].min()
max_date = df_filtered['Date'].max()
rentang_tgl = st.sidebar.date_input(
    "Filter Rentang Tanggal:",
    value=(min_date, max_date),
    min_value=min_date,
    max_value=max_date
)

if isinstance(rentang_tgl, tuple) and len(rentang_tgl) == 2:
    df_filtered = df_filtered[(df_filtered['Date'] >= rentang_tgl[0]) & (df_filtered['Date'] <= rentang_tgl[1])]

semua_kategori = sorted(df_filtered['Kategori_Clean'].unique().tolist())
pilih_kategori = st.sidebar.multiselect("Filter Kategori Produk:", semua_kategori, default=semua_kategori)
df_filtered = df_filtered[df_filtered['Kategori_Clean'].isin(pilih_kategori)]

# Default False: mengecualikan baris refund penuh agar transaksi & omzet benar-benar bersih
opsi_refund = st.sidebar.checkbox(
    "Tampilkan baris riwayat Refund di log (Omzet tetap dihitung bersih)",
    value=False
)
if not opsi_refund:
    df_filtered = df_filtered[df_filtered['Jumlah Refund'] == 0]

st.sidebar.markdown("---")
st.sidebar.info(
    f"**Info Dataset Aktif:**\n"
    f"- Total Baris: **{len(df_filtered):,}**\n"
    f"- Rentang: **{df_filtered['Date'].min()}** s.d. **{df_filtered['Date'].max()}**\n"
    f"- Perhitungan Omzet: **Net (Sudah dikurangi Refund)**"
)

# ==============================================================================
# 3. HEADER UTAMA
# ==============================================================================
st.title("📊 Dashboard Analitik Penjualan UMKM (2025–2026)")
st.markdown(
    "Visualisasi interaktif berbasis **5 Pertanyaan Bisnis (Scope)** menggunakan **Omzet & Unit Bersih (Net)** "
    "yang telah mengecualikan transaksi pengembalian barang (*refund*)."
)

if df_filtered.empty:
    st.warning("Data kosong untuk kombinasi filter yang dipilih. Silakan ubah filter di sidebar.")
    st.stop()

# ==============================================================================
# 4. NAVIGASI TAB UNTUK 5 PERTANYAAN BISNIS
# ==============================================================================
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "1️⃣ Kinerja Omzet & Volume",
    "2️⃣ Kategori Terlaris (Pareto)",
    "3️⃣ Tren & Pola Penjualan",
    "4️⃣ Perbandingan Antarperiode",
    "5️⃣ Kontribusi Kategori & Harga"
])

# ------------------------------------------------------------------------------
# TAB 1: EVALUASI KINERJA OMZET & VOLUME PENJUALAN
# ------------------------------------------------------------------------------
with tab1:
    st.subheader("1. Evaluasi Kinerja Omzet Bersih, Volume Unit Terjual & Frekuensi Transaksi")
    st.info(
        "**Pertanyaan Bisnis:** *Bagaimana capaian total omzet bersih, volume unit terjual, dan frekuensi transaksi harian, "
        "mingguan, bulanan, hingga tahunan (YTD) yang dihasilkan UMKM selama periode berjalan?*\n\n"
        "**Tujuan Keputusan:** Memantau kesehatan arus pemasukan bersih toko secara akurat tanpa terdistorsi oleh transaksi yang di-*refund*."
    )

    total_omzet = df_filtered['Omzet_Bersih'].sum()
    total_unit = int(df_filtered['Unit_Bersih'].sum())
    # Hanya hitung Nomor Transaksi yang memiliki unit terjual bersih > 0
    df_valid_trx = df_filtered[df_filtered['Unit_Bersih'] > 0]
    total_trx = df_valid_trx['Nomor Transaksi'].nunique()
    aov = total_omzet / total_trx if total_trx > 0 else 0
    jml_hari_aktif = df_valid_trx['Date'].nunique()
    avg_omzet_harian = total_omzet / jml_hari_aktif if jml_hari_aktif > 0 else 0

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Omzet Bersih", format_rupiah(total_omzet))
    c2.metric("Total Unit Terjual (Net)", f"{total_unit:,} pcs")
    c3.metric("Frekuensi Transaksi Valid", f"{total_trx:,} transaksi")
    c4.metric("Rata-rata Nilai Transaksi (AOV)", format_rupiah(aov))

    st.markdown("#### Rekapitulasi Kinerja Berdasarkan Granularitas Waktu")
    gran_waktu = st.radio(
        "Pilih tampilan rekapitulasi waktu:",
        ["Bulanan", "Kuartalan", "Tahunan (YTD)", "Mingguan", "Harian"],
        horizontal=True
    )

    kolom_grup = {
        "Bulanan": "Periode_Bulan",
        "Kuartalan": "Periode_Kuartal",
        "Tahunan (YTD)": "Tahun",
        "Mingguan": "Periode_Minggu",
        "Harian": "Date"
    }[gran_waktu]

    rekap_df = df_filtered.groupby(kolom_grup, as_index=False).agg(
        Total_Omzet=('Omzet_Bersih', 'sum'),
        Total_Unit=('Unit_Bersih', 'sum'),
        Total_Refund_Rp=('Nominal_Refund', 'sum')
    ).sort_values(kolom_grup)

    # Hitung transaksi valid per periode
    trx_per_periode = df_valid_trx.groupby(kolom_grup)['Nomor Transaksi'].nunique().reset_index(name='Jumlah_Transaksi')
    rekap_df = rekap_df.merge(trx_per_periode, on=kolom_grup, how='left').fillna({'Jumlah_Transaksi': 0})
    rekap_df['Jumlah_Transaksi'] = rekap_df['Jumlah_Transaksi'].astype(int)

    fig1 = px.bar(
        rekap_df, x=kolom_grup, y='Total_Omzet',
        text_auto='.2s',
        title=f"Capaian Total Omzet Bersih per Periode ({gran_waktu})",
        labels={kolom_grup: f"Periode ({gran_waktu})", "Total_Omzet": "Total Omzet Bersih (Rp)"},
        color_discrete_sequence=["#1f77b4"]
    )
    fig1.update_layout(xaxis_type='category')
    st.plotly_chart(fig1, use_container_width=True)

    # KETERANGAN / INSIGHT OTOMATIS TAB 1
    periode_tertinggi = rekap_df.loc[rekap_df['Total_Omzet'].idxmax()]
    periode_terendah = rekap_df.loc[rekap_df['Total_Omzet'].idxmin()]

    st.success(
        f"**📌 Keterangan & Ringkasan Kinerja (Net Revenue):**\n"
        f"- Selama rentang data terpilih (**{jml_hari_aktif} hari aktif transaksi**), UMKM membukukan total omzet bersih sebesar **{format_rupiah(total_omzet)}** "
        f"dari **{total_trx:,} transaksi valid** (**{total_unit:,} unit terjual bersih**), dengan rata-rata pemasukan harian sebesar **{format_rupiah(avg_omzet_harian)}/hari**.\n"
        f"- **Capaian Tertinggi ({gran_waktu}):** Terjadi pada periode **{periode_tertinggi[kolom_grup]}** dengan omzet bersih **{format_rupiah(periode_tertinggi['Total_Omzet'])}** ({int(periode_tertinggi['Total_Unit']):,} unit).\n"
        f"- **Capaian Terendah ({gran_waktu}):** Terjadi pada periode **{periode_terendah[kolom_grup]}** dengan omzet bersih **{format_rupiah(periode_terendah['Total_Omzet'])}** ({int(periode_terendah['Total_Unit']):,} unit)."
    )

    with st.expander("Lihat Tabel Rincian Angka"):
        st.dataframe(rekap_df, use_container_width=True)

# ------------------------------------------------------------------------------
# TAB 2: IDENTIFIKASI PRODUK UNGGULAN & PERINGKAT KATEGORI (ANALISIS PARETO)
# ------------------------------------------------------------------------------
with tab2:
    st.subheader("2. Identifikasi Produk Unggulan & Peringkat Kategori (Analisis Pareto)")
    st.info(
        "**Pertanyaan Bisnis:** *Kategori produk fashion mana yang menempati peringkat teratas dalam menyumbang volume penjualan bersih tertinggi pada setiap periode?*\n\n"
        "**Tujuan Keputusan:** Menentukan prioritas pengadaan stok (*restock*) berdasarkan penjualan nyata setelah dikurangi barang retur (*refund*)."
    )

    metrik_pareto = st.radio(
        "Urutkan peringkat kategori berdasarkan:",
        ["Volume Unit Terjual Bersih (Qty)", "Total Omzet Bersih (Rp)"],
        horizontal=True
    )
    kol_sort = "Total_Unit" if "Volume" in metrik_pareto else "Total_Omzet"

    kat_df = df_filtered.groupby('Kategori_Clean', as_index=False).agg(
        Total_Unit=('Unit_Bersih', 'sum'),
        Total_Omzet=('Omzet_Bersih', 'sum')
    )
    trx_per_kat = df_valid_trx.groupby('Kategori_Clean')['Nomor Transaksi'].nunique().reset_index(name='Frekuensi_Transaksi')
    kat_df = kat_df.merge(trx_per_kat, on='Kategori_Clean', how='left').fillna({'Frekuensi_Transaksi': 0})
    kat_df = kat_df.sort_values(kol_sort, ascending=False).reset_index(drop=True)

    total_metrik_pareto = kat_df[kol_sort].sum()
    kat_df['Persentase (%)'] = (kat_df[kol_sort] / total_metrik_pareto * 100) if total_metrik_pareto > 0 else 0
    kat_df['Kumulatif (%)'] = kat_df['Persentase (%)'].cumsum()
    kat_df['Peringkat'] = kat_df.index + 1

    # Grafik Pareto (Bar + Cumulative Line)
    fig2 = go.Figure()
    fig2.add_trace(go.Bar(
        x=kat_df['Kategori_Clean'],
        y=kat_df[kol_sort],
        name=metrik_pareto,
        marker_color="#2b8cbe"
    ))
    fig2.add_trace(go.Scatter(
        x=kat_df['Kategori_Clean'],
        y=kat_df['Kumulatif (%)'],
        name="Persentase Kumulatif (%)",
        yaxis="y2",
        mode="lines+markers",
        marker=dict(color="#e34a33", size=8),
        line=dict(width=2.5)
    ))
    fig2.add_hline(y=80, line_dash="dash", line_color="green", yref="y2", annotation_text="Batas Pareto 80%")
    fig2.update_layout(
        title=f"Diagram Pareto Peringkat Kategori Berdasarkan {metrik_pareto}",
        xaxis_title="Kategori Produk",
        yaxis_title=metrik_pareto,
        yaxis2=dict(title="Kumulatif (%)", overlaying="y", side="right", range=[0, 105]),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
    )
    st.plotly_chart(fig2, use_container_width=True)

    pareto_80 = kat_df[kat_df['Kumulatif (%)'] <= 80]
    if pareto_80.empty:
        pareto_80 = kat_df.head(1)
    top_3_kat = kat_df.head(3)['Kategori_Clean'].tolist()

    st.success(
        f"**📌 Keterangan Analisis Pareto & Prioritas Restock:**\n"
        f"- **3 Kategori Terlaris Utama:** **{', '.join(top_3_kat)}** menempati posisi puncak permintaan bersih pada periode terpilih.\n"
        f"- **Prinsip Pareto (80/20):** Sebanyak **{len(pareto_80)} kategori** ({', '.join(pareto_80['Kategori_Clean'].tolist())}) "
        f"sudah menyumbang sekitar **80% dari total {metrik_pareto.lower()}**. Kategori-kategori ini wajib menjadi prioritas utama pengadaan stok (*restock*) berkala.\n"
        f"- **Catatan Klasifikasi:** Kategori `'Lainnya'` dan `'Warna'` mencakup item umum/variasi warna yang belum masuk ke sub-kategori spesifik—dapat dievaluasi lebih lanjut untuk pemecahan stok."
    )

    with st.expander("Lihat Tabel Peringkat & Kumulatif Pareto"):
        st.dataframe(kat_df[['Peringkat', 'Kategori_Clean', 'Total_Unit', 'Total_Omzet', 'Persentase (%)', 'Kumulatif (%)']], use_container_width=True)

# ------------------------------------------------------------------------------
# TAB 3: ANALISIS TREN & POLA PERGERAKAN PENJUALAN (TIME-SERIES)
# ------------------------------------------------------------------------------
with tab3:
    st.subheader("3. Analisis Tren & Pola Pergerakan Penjualan (Time-Series)")
    st.info(
        "**Pertanyaan Bisnis:** *Bagaimana pola fluktuasi (kenaikan atau penurunan) omzet bersih dan unit terjual dari hari ke hari, minggu ke minggu, maupun bulan ke bulan sepanjang periode pencatatan?*\n\n"
        "**Tujuan Keputusan:** Mengidentifikasi musim ramai (*peak season*) dan musim sepi (*low season*) untuk menjadwalkan waktu promosi atau sesi *live selling* secara tepat."
    )

    interval_tren = st.selectbox("Pilih Interval Waktu Tren:", ["Bulanan", "Mingguan", "Harian"])
    kol_tren = {"Bulanan": "Periode_Bulan", "Mingguan": "Periode_Minggu", "Harian": "Date"}[interval_tren]

    tren_df = df_filtered.groupby(kol_tren, as_index=False).agg(
        Total_Omzet=('Omzet_Bersih', 'sum'),
        Total_Unit=('Unit_Bersih', 'sum')
    ).sort_values(kol_tren)

    tren_df['Moving_Avg_3'] = tren_df['Total_Omzet'].rolling(window=3, min_periods=1).mean()

    fig3 = go.Figure()
    fig3.add_trace(go.Scatter(
        x=tren_df[kol_tren].astype(str), y=tren_df['Total_Omzet'],
        mode='lines+markers', name='Omzet Bersih Aktual (Rp)',
        line=dict(color='#1f77b4', width=2.5)
    ))
    fig3.add_trace(go.Scatter(
        x=tren_df[kol_tren].astype(str), y=tren_df['Moving_Avg_3'],
        mode='lines', name='Tren Rata-rata Bergerak (3 Periode)',
        line=dict(color='#ff7f0e', width=2, dash='dash')
    ))
    fig3.update_layout(
        title=f"Pola Fluktuasi & Tren Omzet Bersih Penjualan ({interval_tren})",
        xaxis_title=f"Periode ({interval_tren})",
        yaxis_title="Omzet Bersih (Rp)",
        xaxis_type='category'
    )
    st.plotly_chart(fig3, use_container_width=True)

    # Pola hari dalam seminggu (hanya dari transaksi valid agar tidak tertarik nilai 0 dari refund)
    df_hari = df_valid_trx.copy()
    df_hari['Hari_Nama'] = df_hari['Tanggal'].dt.day_name()
    hari_map = {
        'Monday': '1. Senin', 'Tuesday': '2. Selasa', 'Wednesday': '3. Rabu',
        'Thursday': '4. Kamis', 'Friday': '5. Jumat', 'Saturday': '6. Sabtu', 'Sunday': '7. Minggu'
    }
    df_hari['Hari_ID'] = df_hari['Hari_Nama'].map(hari_map)
    hari_df = df_hari.groupby('Hari_ID', as_index=False)['Omzet_Bersih'].mean().sort_values('Hari_ID')

    peak_row = tren_df.loc[tren_df['Total_Omzet'].idxmax()]
    low_row = tren_df.loc[tren_df['Total_Omzet'].idxmin()]
    hari_ramai = hari_df.loc[hari_df['Omzet_Bersih'].idxmax(), 'Hari_ID'].split('. ')[1]
    hari_sepi = hari_df.loc[hari_df['Omzet_Bersih'].idxmin(), 'Hari_ID'].split('. ')[1]

    st.success(
        f"**📌 Keterangan Pola Musiman & Rekomendasi Jadwal Promosi:**\n"
        f"- **Puncak Penjualan (Peak Season):** Tercatat pada **{peak_row[kol_tren]}** dengan omzet bersih **{format_rupiah(peak_row['Total_Omzet'])}** ({int(peak_row['Total_Unit']):,} unit).\n"
        f"- **Titik Terendah (Low Season):** Tercatat pada **{low_row[kol_tren]}** dengan omzet bersih **{format_rupiah(low_row['Total_Omzet'])}** ({int(low_row['Total_Unit']):,} unit).\n"
        f"- **Pola Harian Mingguan:** Rata-rata nilai item terjual tertinggi jatuh pada hari **{hari_ramai}**, sedangkan hari paling landai adalah **{hari_sepi}**.\n"
        f"- **Rekomendasi Aksi:** Fokuskan kampanye *Live Selling* atau *flash sale* pada hari **{hari_sepi}** untuk mendongkrak trafik di hari sepi, serta siapkan stok ekstra menjelang periode puncak."
    )

# ------------------------------------------------------------------------------
# TAB 4: KOMPARASI PERTUMBUHAN ANTARPERIODE (PERIOD-OVER-PERIOD GROWTH)
# ------------------------------------------------------------------------------
with tab4:
    st.subheader("4. Komparasi Pertumbuhan Antarperiode (Period-over-Period Growth)")
    st.info(
        "**Pertanyaan Bisnis:** *Seberapa besar selisih dan persentase pertumbuhan (growth) omzet bersih maupun unit terjual pada periode berjalan dibandingkan periode sebelumnya (MoM, QoQ, YoY)?*\n\n"
        "**Tujuan Keputusan:** Mengukur efektivitas strategi penjualan atau kampanye promosi secara objektif berdasarkan pendapatan bersih."
    )

    mode_komparasi = st.radio(
        "Pilih Mode Perbandingan:",
        ["Month-over-Month (Bulan ke Bulan)", "Year-over-Year (2025 vs 2026 - Apple-to-Apple Jan–Nov)", "Bandingkan Dua Bulan Spesifik"],
        horizontal=True
    )

    if mode_komparasi == "Month-over-Month (Bulan ke Bulan)":
        mom_df = df_filtered.groupby('Periode_Bulan', as_index=False).agg(
            Total_Omzet=('Omzet_Bersih', 'sum'),
            Total_Unit=('Unit_Bersih', 'sum')
        ).sort_values('Periode_Bulan')
        mom_df['Omzet_Sebelumnya'] = mom_df['Total_Omzet'].shift(1)
        mom_df['Selisih_Omzet'] = mom_df['Total_Omzet'] - mom_df['Omzet_Sebelumnya']
        mom_df['Growth_Omzet (%)'] = (mom_df['Selisih_Omzet'] / mom_df['Omzet_Sebelumnya']) * 100
        mom_df['Warna_Growth'] = np.where(mom_df['Growth_Omzet (%)'] >= 0, 'Naik (+)', 'Turun (-)')

        mom_plot = mom_df.dropna(subset=['Growth_Omzet (%)']).copy()
        urutan_bulan = mom_plot['Periode_Bulan'].tolist()

        fig4 = px.bar(
            mom_plot,
            x='Periode_Bulan', y='Growth_Omzet (%)',
            color='Warna_Growth',
            color_discrete_map={'Naik (+)': '#2ca02c', 'Turun (-)': '#d62728'},
            category_orders={'Periode_Bulan': urutan_bulan},
            text_auto='.1f',
            title="Persentase Pertumbuhan Omzet Bersih Bulanan (MoM Growth %)",
            labels={'Periode_Bulan': 'Bulan', 'Growth_Omzet (%)': 'Pertumbuhan (%)'}
        )
        fig4.update_layout(xaxis_type='category')
        st.plotly_chart(fig4, use_container_width=True)
        
        if len(mom_df) >= 2:
            last_m = mom_df.iloc[-1]
            prev_m = mom_df.iloc[-2]
            arah = "meningkat" if last_m['Selisih_Omzet'] >= 0 else "menurun"
            st.success(
                f"**📌 Keterangan Perbandingan Bulan Terakhir ({prev_m['Periode_Bulan']} vs {last_m['Periode_Bulan']}):**\n"
                f"- Omzet bersih bulan **{last_m['Periode_Bulan']}** tercatat sebesar **{format_rupiah(last_m['Total_Omzet'])}**, "
                f"**{arah} sebesar {format_rupiah(abs(last_m['Selisih_Omzet']))} ({last_m['Growth_Omzet (%)']:+.2f}%)** dibandingkan bulan **{prev_m['Periode_Bulan']}** ({format_rupiah(prev_m['Total_Omzet'])}).\n"
                f"- *Catatan Data:* Periode **2026-11** hanya mencakup transaksi hingga tanggal **15 November 2026**, sehingga secara nominal lebih rendah daripada bulan penuh Oktober 2026."
            )
        st.dataframe(mom_df.drop(columns=['Warna_Growth']), use_container_width=True)

    elif mode_komparasi == "Year-over-Year (2025 vs 2026 - Apple-to-Apple Jan–Nov)":
        df_yoy = df_raw[
            ((df_raw['Tahun'] == 2025) & (df_raw['Tanggal'] <= '2025-11-15 23:59:59')) |
            ((df_raw['Tahun'] == 2026) & (df_raw['Tanggal'] <= '2026-11-15 23:59:59'))
        ].copy()
        df_yoy = df_yoy[df_yoy['Kategori_Clean'].isin(pilih_kategori)]

        yoy_bulanan = df_yoy.groupby(['Bulan_Num', 'Tahun'], as_index=False)['Omzet_Bersih'].sum()
        fig4_yoy = px.bar(
            yoy_bulanan, x='Bulan_Num', y='Omzet_Bersih', color=yoy_bulanan['Tahun'].astype(str),
            barmode='group',
            title="Perbandingan Omzet Bersih Bulanan Year-over-Year (1 Jan – 15 Nov: 2025 vs 2026)",
            labels={'Bulan_Num': 'Bulan Ke-', 'Omzet_Bersih': 'Total Omzet Bersih (Rp)', 'color': 'Tahun'},
            color_discrete_sequence=['#7f7f7f', '#1f77b4']
        )
        st.plotly_chart(fig4_yoy, use_container_width=True)

        omzet_25 = df_yoy[df_yoy['Tahun'] == 2025]['Omzet_Bersih'].sum()
        omzet_26 = df_yoy[df_yoy['Tahun'] == 2026]['Omzet_Bersih'].sum()
        selisih_yoy = omzet_26 - omzet_25
        pct_yoy = (selisih_yoy / omzet_25 * 100) if omzet_25 > 0 else 0

        st.success(
            f"**📌 Keterangan Perbandingan Year-over-Year (Periode Setara 1 Jan – 15 Nov):**\n"
            f"- **Omzet Bersih 2025 (1 Jan – 15 Nov):** {format_rupiah(omzet_25)}\n"
            f"- **Omzet Bersih 2026 (1 Jan – 15 Nov):** {format_rupiah(omzet_26)}\n"
            f"- **Selisih & Pertumbuhan YoY:** **{format_rupiah(selisih_yoy)} ({pct_yoy:+.2f}%)**. "
            f"Perbandingan ini dipotong pada tanggal 15 November di kedua tahun agar evaluasi kinerja bersifat *apple-to-apple*."
        )

    else:
        daftar_bulan = sorted(df_raw['Periode_Bulan'].unique().tolist())
        col_b1, col_b2 = st.columns(2)
        b_awal = col_b1.selectbox("Periode Pembanding (Awal):", daftar_bulan, index=max(0, len(daftar_bulan)-3))
        b_akhir = col_b2.selectbox("Periode Berjalan (Akhir):", daftar_bulan, index=max(0, len(daftar_bulan)-2))

        d1 = df_raw[(df_raw['Periode_Bulan'] == b_awal) & (df_raw['Kategori_Clean'].isin(pilih_kategori))]
        d2 = df_raw[(df_raw['Periode_Bulan'] == b_akhir) & (df_raw['Kategori_Clean'].isin(pilih_kategori))]

        o1, o2 = d1['Omzet_Bersih'].sum(), d2['Omzet_Bersih'].sum()
        u1, u2 = int(d1['Unit_Bersih'].sum()), int(d2['Unit_Bersih'].sum())
        diff_o = o2 - o1
        pct_o = (diff_o / o1 * 100) if o1 > 0 else 0
        diff_u = u2 - u1
        pct_u = (diff_u / u1 * 100) if u1 > 0 else 0

        m1, m2, m3 = st.columns(3)
        m1.metric(f"Omzet Bersih {b_awal}", format_rupiah(o1))
        m2.metric(f"Omzet Bersih {b_akhir}", format_rupiah(o2), delta=f"{format_rupiah(diff_o)} ({pct_o:+.1f}%)")
        m3.metric(f"Unit Terjual {b_akhir}", f"{u2:,} pcs", delta=f"{diff_u:+,} pcs ({pct_u:+.1f}%)")

        st.success(
            f"**📌 Keterangan Komparasi ({b_awal} vs {b_akhir}):**\n"
            f"- Terjadi perubahan omzet bersih sebesar **{format_rupiah(diff_o)} ({pct_o:+.2f}%)** dan perubahan volume penjualan bersih sebesar **{diff_u:+,} unit ({pct_u:+.2f}%)**."
        )

# ------------------------------------------------------------------------------
# TAB 5: SEGMENTASI KONTRIBUSI KATEGORI & RENTANG HARGA (BREAKDOWN ANALYSIS)
# ------------------------------------------------------------------------------
with tab5:
    st.subheader("5. Segmentasi Kontribusi Kategori & Rentang Harga (Breakdown Analysis)")
    st.info(
        "**Pertanyaan Bisnis:** *Bagaimana pembagian kontribusi omzet bersih dan distribusi jumlah unit terjual berdasarkan masing-masing kategori produk serta kelompok rentang harga (<Rp50.000, Rp50.000–Rp100.000, >Rp100.000)?*\n\n"
        "**Tujuan Keputusan:** Memahami segmen harga yang paling diminati pasar dan mengetahui kategori mana yang menjadi penopang utama pendapatan bersih bisnis."
    )

    col_left, col_right = st.columns(2)

    with col_left:
        harga_df = df_filtered.groupby('Kelompok_Harga', as_index=False).agg(
            Total_Omzet=('Omzet_Bersih', 'sum'),
            Total_Unit=('Unit_Bersih', 'sum')
        )
        trx_per_harga = df_valid_trx.groupby('Kelompok_Harga')['Nomor Transaksi'].nunique().reset_index(name='Jumlah_Transaksi')
        harga_df = harga_df.merge(trx_per_harga, on='Kelompok_Harga', how='left').fillna({'Jumlah_Transaksi': 0})

        fig5_pie = px.pie(
            harga_df, names='Kelompok_Harga', values='Total_Omzet',
            hole=0.45,
            title="Proporsi Kontribusi Omzet Bersih per Rentang Harga",
            color_discrete_sequence=['#66c2a5', '#fc8d62', '#8da0cb']
        )
        st.plotly_chart(fig5_pie, use_container_width=True)

    with col_right:
        cross_df = df_filtered.groupby(['Kategori_Clean', 'Kelompok_Harga'], as_index=False).agg(
            Total_Omzet=('Omzet_Bersih', 'sum'),
            Total_Unit=('Unit_Bersih', 'sum')
        )
        fig5_bar = px.bar(
            cross_df, x='Kategori_Clean', y='Total_Omzet', color='Kelompok_Harga',
            title="Rincian Silang: Omzet Bersih per Kategori × Kelompok Harga",
            labels={'Kategori_Clean': 'Kategori', 'Total_Omzet': 'Omzet Bersih (Rp)', 'Kelompok_Harga': 'Segmen Harga'},
            color_discrete_sequence=['#66c2a5', '#fc8d62', '#8da0cb']
        )
        st.plotly_chart(fig5_bar, use_container_width=True)

    segmen_omzet_max = harga_df.loc[harga_df['Total_Omzet'].idxmax()]
    segmen_unit_max = harga_df.loc[harga_df['Total_Unit'].idxmax()]
    kat_omzet_max = df_filtered.groupby('Kategori_Clean')['Omzet_Bersih'].sum().idxmax()
    kat_omzet_val = df_filtered.groupby('Kategori_Clean')['Omzet_Bersih'].sum().max()
    porsi_kat_max = (kat_omzet_val / total_omzet * 100) if total_omzet > 0 else 0

    st.success(
        f"**📌 Keterangan Segmentasi Pasar & Strategi Pricing:**\n"
        f"- **Penopang Pendapatan Terbesar (Segmen Harga):** Kelompok **{segmen_omzet_max['Kelompok_Harga']}** menyumbang omzet bersih tertinggi sebesar **{format_rupiah(segmen_omzet_max['Total_Omzet'])}** "
        f"({segmen_omzet_max['Total_Omzet']/total_omzet*100:.1f}% dari total omzet bersih).\n"
        f"- **Segmen Harga Paling Laris (Volume Unit):** Kelompok **{segmen_unit_max['Kelompok_Harga']}** mencatat volume terjual bersih terbanyak sebesar **{int(segmen_unit_max['Total_Unit']):,} unit**.\n"
        f"- **Kategori Penopang Utama Pendapatan:** Kategori **{kat_omzet_max}** menjadi penyumbang omzet bersih terbesar yaitu **{format_rupiah(kat_omzet_val)}** (**{porsi_kat_max:.1f}%** dari keseluruhan omzet bersih)."
    )

    with st.expander("Lihat Tabel Rincian Silang Kategori × Rentang Harga"):
        pivot_tbl = pd.pivot_table(
            df_filtered,
            values=['Unit_Bersih', 'Omzet_Bersih'],
            index='Kategori_Clean',
            columns='Kelompok_Harga',
            aggfunc='sum',
            fill_value=0
        )
        st.dataframe(pivot_tbl, use_container_width=True)
