from pathlib import Path
from datetime import datetime, timedelta
import io
import pandas as pd
import streamlit as st
import altair as alt

from processing import (
    ROOT, ensure_dirs, process_upload,
    get_history, get_history_detail, validate_djp_file
)

st.set_page_config(
    page_title="DJP Letter Automation",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded"
)
ensure_dirs()

# BSI-inspired visual theme: green, teal, and white.
st.markdown("""
<style>
:root {
    --bsi-green: #00A651;
    --bsi-dark: #006B45;
    --bsi-teal: #00A89D;
    --bsi-light: #EAF7F1;
    --bsi-ink: #173B32;
    --bsi-muted: #6B8179;
}
.stApp { background: #F7FAF8; color: var(--bsi-ink); }
.block-container { padding-top: 1.35rem; padding-bottom: 2.2rem; max-width: 1450px; }
[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #064E3B 0%, #087A52 100%);
}
[data-testid="stSidebar"] * { color: #FFFFFF !important; }
[data-testid="stSidebar"] [data-testid="stRadio"] label {
    background: rgba(255,255,255,.07);
    border-radius: 9px;
    padding: 7px 10px;
    margin-bottom: 4px;
}
[data-testid="stSidebar"] [data-testid="stRadio"] label:hover {
    background: rgba(255,255,255,.16);
}
.hero {
    background: linear-gradient(110deg, #006B45 0%, #00A89D 100%);
    padding: 1.45rem 1.7rem;
    border-radius: 18px;
    color: white;
    margin-bottom: 1.2rem;
    box-shadow: 0 8px 22px rgba(0,107,69,.12);
}
.hero h2 { color: white !important; margin: 0 0 .35rem 0; }
.hero p { color: #E7FFF5 !important; margin: 0; }
.section-kicker {
    color: #00875A; font-size: .78rem; font-weight: 750;
    letter-spacing: .09em; text-transform: uppercase;
}
div[data-testid="stMetric"] {
    background: white; border: 1px solid #DDEBE4;
    padding: 15px 17px; border-radius: 14px;
    box-shadow: 0 3px 12px rgba(14,70,48,.045);
}
div[data-testid="stMetric"] label { color: #60786E !important; }
div[data-testid="stMetric"] [data-testid="stMetricValue"] {
    color: #006B45; font-weight: 750;
}
.stButton > button[kind="primary"] {
    background: #009B61; border: 0; border-radius: 10px;
}
.stButton > button[kind="primary"]:hover { background: #007E50; }
div[data-testid="stFileUploader"] {
    background: white; border: 1px dashed #91CBB0;
    border-radius: 14px; padding: 10px;
}
div[data-testid="stDataFrame"] {
    border: 1px solid #E1ECE6; border-radius: 12px; overflow: hidden;
}
.small-muted { color: #6B8179; font-size: .88rem; }
.demo-note {
    background: #EFF8F3; border-left: 4px solid #00A651;
    padding: .8rem 1rem; border-radius: 8px; color: #315D4B;
    font-size: .88rem; margin: .5rem 0 1rem 0;
}
</style>
""", unsafe_allow_html=True)

st.sidebar.markdown(
    "<div style='padding:8px 4px 16px 4px;'>"
    "<div style='font-size:1.45rem;font-weight:800;letter-spacing:.02em;'>DJP AUTOMATION</div>"
    "<div style='font-size:.78rem;opacity:.85;'>LETTER PROCESSING SYSTEM</div>"
    "</div>",
    unsafe_allow_html=True
)
st.sidebar.caption("PORTFOLIO DEMONSTRATION")
page = st.sidebar.radio("MENU UTAMA", ["Upload", "History", "Dashboard"], index=0)
st.sidebar.divider()
st.sidebar.caption("Gunakan hanya data fiktif. Jangan unggah data nasabah atau dokumen operasional.")

def dataframe_excel_bytes(df):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Hasil Matching")
    buffer.seek(0)
    return buffer.getvalue()

def make_demo_trend():
    """Synthetic historical series for portfolio visualization only."""
    dates = pd.date_range(end=pd.Timestamp.today().normalize() - pd.Timedelta(days=1), periods=14, freq="D")
    processed_files = [3, 4, 5, 3, 6, 7, 4, 5, 8, 6, 7, 9, 8, 10]
    processed_subjects = [12, 16, 19, 13, 22, 25, 17, 20, 29, 24, 27, 33, 30, 38]
    return pd.DataFrame({
        "Tanggal": dates,
        "Jumlah File": processed_files,
        "Jumlah Subjek": processed_subjects
    })

def make_demo_composition():
    # Deliberately illustrative counts, not actual customer records.
    return pd.DataFrame({
        "Status": ["Nasabah", "Bukan Nasabah"],
        "Jumlah": [86, 214]
    })

if page == "Upload":
    st.markdown(
        '<div class="hero"><h2>📄 DJP Letter Automation</h2>'
        '<p>Validasi data, identifikasi nasabah, klasifikasi surat, dan pembuatan SKBN secara otomatis.</p></div>',
        unsafe_allow_html=True
    )
    st.markdown('<div class="section-kicker">DOCUMENT PROCESSING</div>', unsafe_allow_html=True)
    st.subheader("Upload Dokumen DJP")
    uploaded_excel = st.file_uploader(
        "Unggah satu file Excel surat DJP", type=["xlsx", "xls"], key="djp"
    )
    st.caption("Database nasabah dummy sudah tersedia di dalam kode aplikasi dan diproses otomatis.")
    if uploaded_excel:
        try:
            preview, issues = validate_djp_file(uploaded_excel)
            st.success(f"File berhasil dibaca: {len(preview):,} baris data.")
            if issues:
                for issue in issues:
                    st.warning(issue)
            st.write("Preview Data DJP")
            st.dataframe(preview, use_container_width=True, hide_index=True)
            if st.button("Proses Matching & Generate Word", type="primary", use_container_width=True):
                uploaded_excel.seek(0)
                try:
                    result = process_upload(uploaded_excel, uploaded_excel.name)
                    st.session_state["last_result"] = result["data"]
                    st.session_state["last_classification"] = result["classification"]
                    st.session_state["last_output"] = result["output_path"]
                    st.session_state["last_history_id"] = result["history_id"]
                    st.success(f"Pemrosesan selesai. Kategori terdeteksi: {result['classification']['case_label']}")
                    if result["warnings"]:
                        for w in result["warnings"]:
                            st.warning(w)
                except Exception as e:
                    st.error(f"Pemrosesan gagal: {e}")
        except Exception as e:
            st.error(f"File tidak dapat divalidasi: {e}")
    if "last_result" in st.session_state:
        df = st.session_state["last_result"]
        cls = st.session_state["last_classification"]
        st.divider()
        st.subheader("Hasil Pemrosesan")
        a, b, c = st.columns(3)
        a.metric("Total Subjek", len(df))
        b.metric("Nasabah", int((df["Status Nasabah"] == "Nasabah").sum()))
        c.metric("Bukan Nasabah", int((df["Status Nasabah"] == "Bukan Nasabah").sum()))
        st.caption(f"Kategori: {cls['case_label']} • History ID: {st.session_state['last_history_id']}")
        st.dataframe(df, use_container_width=True, hide_index=True)
        st.download_button("Download Hasil Matching (Excel)", dataframe_excel_bytes(df),
                           file_name="hasil_matching_djp.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        output = st.session_state.get("last_output", "")
        if output and Path(output).exists():
            with open(output, "rb") as f:
                st.download_button("Download SKBN (Word)", f.read(),
                                   file_name=Path(output).name,
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        else:
            st.info(
                "SKBN tidak dibuat karena terdapat minimal satu subjek yang teridentifikasi "
                "sebagai nasabah dalam file Excel ini."
            )

elif page == "History":
    st.markdown('<div class="section-kicker">PROCESS LOG</div>', unsafe_allow_html=True)
    st.title("🕘 History Pemrosesan")
    history = get_history()
    if history.empty:
        st.info("Belum ada riwayat pemrosesan. Silakan unggah file pada halaman Upload.")
    else:
        st.metric("Total File Diproses", len(history))
        st.dataframe(history[["id","filename","uploaded_at","case_label","total_data","total_nasabah","total_bukan_nasabah"]],
                     use_container_width=True, hide_index=True)
        ids = history["id"].tolist()
        selected_id = st.selectbox("Pilih riwayat untuk melihat detail", ids,
                                   format_func=lambda x: f"ID {x} • {history.loc[history.id==x, 'filename'].iloc[0]}")
        detail = get_history_detail(int(selected_id))
        if not detail.empty:
            st.subheader("Detail Hasil Matching")
            st.dataframe(detail, use_container_width=True, hide_index=True)
            st.download_button("Download Detail Hasil (Excel)", dataframe_excel_bytes(detail),
                               file_name=f"history_{selected_id}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        selected = history[history["id"] == selected_id].iloc[0]
        op = selected.get("output_path", "")
        if op and Path(op).exists():
            with open(op, "rb") as f:
                st.download_button("Download SKBN Word dari History", f.read(),
                                   file_name=Path(op).name,
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

elif page == "Dashboard":
    st.markdown('<div class="section-kicker">BUSINESS MONITORING</div>', unsafe_allow_html=True)
    st.title("📊 Dashboard Monitoring")
    st.markdown(
        '<div class="demo-note"><b>Portfolio demo:</b> Grafik tren dan komposisi menggunakan data simulasi '
        '14 hari untuk memperlihatkan contoh dashboard ketika riwayat pemrosesan sudah terbentuk. '
        'Data ini bukan catatan operasional aktual. Riwayat upload aktual dapat dilihat pada menu History.</div>',
        unsafe_allow_html=True
    )

    history = get_history()
    trend = make_demo_trend()
    composition = make_demo_composition()

    # Append actual upload dates to the trend only when there are real history records.
    if not history.empty:
        actual = history.copy()
        actual["uploaded_at"] = pd.to_datetime(actual["uploaded_at"], errors="coerce")
        actual = actual.dropna(subset=["uploaded_at"])
        if not actual.empty:
            actual_daily = (
                actual.assign(Tanggal=actual["uploaded_at"].dt.normalize())
                .groupby("Tanggal", as_index=False)
                .agg(**{
                    "Jumlah File": ("id", "count"),
                    "Jumlah Subjek": ("total_data", "sum")
                })
            )
            trend = pd.concat([trend, actual_daily], ignore_index=True)
            trend = trend.groupby("Tanggal", as_index=False)[["Jumlah File", "Jumlah Subjek"]].sum()
            actual_customers = int(actual["total_nasabah"].sum())
            actual_non = int(actual["total_bukan_nasabah"].sum())
            composition.loc[composition["Status"] == "Nasabah", "Jumlah"] += actual_customers
            composition.loc[composition["Status"] == "Bukan Nasabah", "Jumlah"] += actual_non

    total_files = int(trend["Jumlah File"].sum())
    total_subjects = int(trend["Jumlah Subjek"].sum())
    total_customers = int(composition.loc[composition["Status"] == "Nasabah", "Jumlah"].iloc[0])
    total_non = int(composition.loc[composition["Status"] == "Bukan Nasabah", "Jumlah"].iloc[0])
    customer_rate = total_customers / (total_customers + total_non) * 100 if total_customers + total_non else 0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("File Diproses", f"{total_files:,}", "Simulasi + aktual")
    k2.metric("Total Subjek", f"{total_subjects:,}")
    k3.metric("Nasabah", f"{total_customers:,}")
    k4.metric("Bukan Nasabah", f"{total_non:,}")

    st.markdown("### Tren Aktivitas Pemrosesan")
    trend_long = trend.melt("Tanggal", var_name="Metrik", value_name="Jumlah")
    trend_chart = (
        alt.Chart(trend_long)
        .mark_line(point=alt.OverlayMarkDef(filled=True, size=65), strokeWidth=3)
        .encode(
            x=alt.X("Tanggal:T", title="Tanggal", axis=alt.Axis(format="%d %b", labelAngle=0)),
            y=alt.Y("Jumlah:Q", title="Jumlah"),
            color=alt.Color(
                "Metrik:N", title="Indikator",
                scale=alt.Scale(domain=["Jumlah File", "Jumlah Subjek"],
                                range=["#00A651", "#00A89D"])
            ),
            tooltip=[
                alt.Tooltip("Tanggal:T", title="Tanggal", format="%d %B %Y"),
                alt.Tooltip("Metrik:N", title="Indikator"),
                alt.Tooltip("Jumlah:Q", title="Jumlah", format=",")
            ]
        )
        .properties(height=310)
        .interactive()
    )
    st.altair_chart(trend_chart, use_container_width=True)

    left, right = st.columns([1.05, 1])
    with left:
        st.markdown("### Komposisi Status Nasabah")
        composition["Proporsi"] = composition["Jumlah"] / composition["Jumlah"].sum()
        pie = (
            alt.Chart(composition)
            .mark_arc(outerRadius=125, innerRadius=0, stroke="white", strokeWidth=3)
            .encode(
                theta=alt.Theta("Jumlah:Q", stack=True),
                color=alt.Color(
                    "Status:N", title="Status",
                    scale=alt.Scale(domain=["Nasabah", "Bukan Nasabah"],
                                    range=["#00A651", "#B9DCCB"])
                ),
                tooltip=[
                    alt.Tooltip("Status:N", title="Status"),
                    alt.Tooltip("Jumlah:Q", title="Jumlah", format=","),
                    alt.Tooltip("Proporsi:Q", title="Proporsi", format=".1%")
                ]
            )
            .properties(height=300)
        )
        st.altair_chart(pie, use_container_width=True)
        st.caption(f"Proporsi nasabah: {customer_rate:.1f}%")
    with right:
        st.markdown("### Ringkasan Kategori Surat")
        if not history.empty:
            category = history.groupby("case_label", as_index=False).agg(Jumlah=("id", "count"))
            cat_chart = (
                alt.Chart(category)
                .mark_bar(cornerRadiusEnd=7, color="#00875A")
                .encode(
                    x=alt.X("Jumlah:Q", title="Jumlah file"),
                    y=alt.Y("case_label:N", sort="-x", title="Kategori"),
                    tooltip=["case_label", "Jumlah"]
                )
                .properties(height=300)
            )
            st.altair_chart(cat_chart, use_container_width=True)
        else:
            st.info("Kategori surat aktual akan muncul setelah file pertama diproses.")
    st.markdown("### Riwayat Upload Aktual")
    if history.empty:
        st.caption("Belum ada upload aktual. Data simulasi hanya digunakan untuk mengisi visual tren dan komposisi.")
    else:
        actual_view = history.copy()
        actual_view["uploaded_at"] = pd.to_datetime(actual_view["uploaded_at"], errors="coerce")
        st.dataframe(
            actual_view[["filename","uploaded_at","case_label","total_data","total_nasabah","total_bukan_nasabah"]],
            use_container_width=True, hide_index=True
        )
