import streamlit as st
import pandas as pd
import numpy as np
import altair as alt
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from datetime import datetime
from io import BytesIO

import importlib
import report_export
importlib.reload(report_export)

from report_export import (
    perform_reconciliation,
    suggest_category,
    build_all_units,
    build_summary,
    generate_insights,
    to_excel_report,
    to_pdf_report,
    chart_parity,
    chart_diff_per_equipment,
    chart_sync_summary,
    chart_status_bar,
    chart_top_mismatch,
    chart_category_breakdown,
)

BULAN_ID = {
    1: "Januari", 2: "Februari", 3: "Maret", 4: "April",
    5: "Mei", 6: "Juni", 7: "Juli", 8: "Agustus",
    9: "September", 10: "Oktober", 11: "November", 12: "Desember"
}


def format_indo_date(d):
    """Format tanggal ke string Indonesia, misal: 01 Oktober 2026."""
    if d is None:
        return ""
    if hasattr(d, "day") and hasattr(d, "month") and hasattr(d, "year"):
        return f"{d.day:02d} {BULAN_ID.get(d.month, str(d.month))} {d.year}"
    return str(d)


def format_period_str(start_date, end_date):
    """Format periode tanggal ke teks Indonesia."""
    if not start_date and not end_date:
        return "-"
    if start_date and (not end_date or start_date == end_date):
        return format_indo_date(start_date)
    return f"{format_indo_date(start_date)} s/d {format_indo_date(end_date)}"


def detect_date_range(sap_df, excel_df):
    """Deteksi tanggal otomatis dari dataset SAP dan Manual."""
    dates = []
    if sap_df is not None:
        priority_cols = ["Post Date", "Posting Date", "Doc Date", "Document Date"]
        found = False
        for p in priority_cols:
            if p in sap_df.columns:
                s = pd.to_datetime(sap_df[p], errors="coerce").dropna()
                if len(s) > 0:
                    dates.extend([s.min(), s.max()])
                    found = True
                    break
        if not found:
            for col in sap_df.columns:
                if any(k in str(col).lower() for k in ["date", "tgl", "tanggal"]):
                    s = pd.to_datetime(sap_df[col], errors="coerce").dropna()
                    if len(s) > 0:
                        dates.extend([s.min(), s.max()])
                        break

    if excel_df is not None:
        priority_cols = ["Date", "Tanggal", "Tgl", "Posting Date"]
        found = False
        for p in priority_cols:
            if p in excel_df.columns:
                s = pd.to_datetime(excel_df[p], dayfirst=True, errors="coerce").dropna()
                if len(s) > 0:
                    dates.extend([s.min(), s.max()])
                    found = True
                    break
        if not found:
            for col in excel_df.columns:
                if any(k in str(col).lower() for k in ["date", "tgl", "tanggal"]):
                    s = pd.to_datetime(excel_df[col], dayfirst=True, errors="coerce").dropna()
                    if len(s) > 0:
                        dates.extend([s.min(), s.max()])
                        break

    if dates:
        d_min = min(dates).date() if hasattr(min(dates), "date") else min(dates)
        d_max = max(dates).date() if hasattr(max(dates), "date") else max(dates)
        return d_min, d_max
    return None, None

# Warna chrome/branding (judul, header tabel) — bukan warna data/series.
NAVY = "#1F3864"

# Palet kategorikal (identitas tetap, urutan tidak diputar/dicycle).
CAT_BLUE = "#2a78d6"     # slot 1 — SAP
CAT_ORANGE = "#eb6834"   # slot 2 — Manual

# Pasangan diverging (polaritas selisih: SAP lebih besar <-> Manual lebih besar).
DIV_POS = "#2a78d6"      # SAP > Manual
DIV_NEG = "#e34948"      # Manual > SAP
DIV_MID = "#f0efec"      # netral

# Palet status (tetap, hanya untuk makna status — selalu disertai ikon + label, bukan warna saja).
STATUS_GOOD = "#0ca30c"      # Match sempurna
STATUS_WARNING = "#fab219"   # Hanya di Excel Manual
STATUS_SERIOUS = "#ec835a"   # Hanya di SAP
STATUS_CRITICAL = "#d03b3b"  # Mismatch

# Ink/chrome netral.
MUTED = "#898781"
GREY = "#898781"

# Alias lama (dipertahankan sementara agar kompatibel dgn kode lain yg belum diupdate)
BLUE = CAT_BLUE
RED = STATUS_CRITICAL
GREEN = STATUS_GOOD
AMBER = STATUS_WARNING

# ============================================================================
# KONSTANTA
# ============================================================================

KATEGORI_PENYEBAB = [
    "-",
    "Transaksi belum diinput di SAP",
    "Transaksi belum dicatat di Manual",
    "Kemungkinan salah input flowmeter",
    "Perbedaan periode cut-off tanggal",
    "Pembulatan satuan",
    "Transaksi di-split berbeda (jumlah trx beda, total sama)",
    "Lainnya (isi catatan manual)",
]

STATUS_ADJUSTMENT = [
    "Masih Open",
    "Sudah di-Adjust",
    "Confirmed Difference - Accepted",
]

st.set_page_config(page_title="Rekonsiliasi SAP vs Manual (Excel)", layout="wide")

# ============================================================================
# SESSION STATE
# ============================================================================

for key in ["df_matched", "df_mismatch", "df_only_excel", "df_only_sap", "df_all_units", "summary_stats", "sap_raw", "excel_raw"]:
    if key not in st.session_state:
        st.session_state[key] = None


def safe_image(image, caption=None):
    try:
        st.image(image, caption=caption, use_column_width=True)
    except TypeError:
        st.image(image, caption=caption, use_container_width=True)









# ============================================================================
# HEADER
# ============================================================================

st.title("Rekonsiliasi Data SAP vs Manual (Excel)")
st.caption("Bandingkan jumlah transaksi & consume per equipment antara SAP dan pencatatan manual, lacak selisih, dan export evidence ke stakeholder.")

# ============================================================================
# SIDEBAR - UPLOAD & MAPPING
# ============================================================================

with st.sidebar:
    st.header("1. Upload File")
    sap_file = st.file_uploader("File SAP (.xlsx / .csv)", type=["xlsx", "xls", "csv"], key="sap_upload")
    excel_file = st.file_uploader("File Manual (.xlsx)", type=["xlsx", "xls"], key="excel_upload")

    sap_df = None
    excel_df = None

    if sap_file is not None:
        if sap_file.name.lower().endswith(".csv"):
            sap_df = pd.read_csv(sap_file)
        else:
            xls = pd.ExcelFile(sap_file)
            sheet = st.selectbox("Sheet SAP", xls.sheet_names, key="sap_sheet")
            sap_df = xls.parse(sheet)

    if excel_file is not None:
        xls2 = pd.ExcelFile(excel_file)
        sheet2 = st.selectbox("Sheet Manual", xls2.sheet_names, key="excel_sheet")
        excel_df = xls2.parse(sheet2)

    st.divider()
    st.header("2. Mapping Kolom")

    sap_key = sap_qty_col = excel_key = excel_consume_col = None
    excel_tech_col = sap_tech_col = None
    use_abs_sap = True

    if sap_df is not None:
        st.subheader("SAP")
        cols = sap_df.columns.tolist()
        default_key = cols.index("Equipment") if "Equipment" in cols else 0
        default_qty = cols.index("Qty") if "Qty" in cols else 0
        sap_key = st.selectbox("Kolom Equipment/No SAP", cols, index=default_key, key="map_sap_key")
        sap_qty_col = st.selectbox("Kolom Qty/Consume SAP", cols, index=default_qty, key="map_sap_qty")
        use_abs_sap = st.checkbox("Gunakan nilai absolut (Qty issue biasanya negatif)", value=True, key="map_sap_abs")

        sap_tech_candidates = [c for c in cols if any(k in str(c).lower() for k in ["tech", "lambung", "tid"])]
        default_sap_tech = (cols.index(sap_tech_candidates[0]) + 1) if sap_tech_candidates else 0
        sap_tech_col = st.selectbox(
            "Kolom Tech ID SAP (Opsional)",
            ["- (Tidak ada)"] + cols,
            index=default_sap_tech,
            key="map_sap_tech",
        )
        sap_tech_col = None if sap_tech_col == "- (Tidak ada)" else sap_tech_col

    if excel_df is not None:
        st.subheader("Manual (Excel)")
        cols2 = excel_df.columns.tolist()
        default_key2 = cols2.index("No Unit SAP") if "No Unit SAP" in cols2 else 0
        default_consume = cols2.index("Consumed Qty") if "Consumed Qty" in cols2 else 0
        excel_key = st.selectbox("Kolom Equipment/No SAP", cols2, index=default_key2, key="map_excel_key")
        excel_consume_col = st.selectbox("Kolom Consume (sudah jadi)", cols2, index=default_consume, key="map_excel_consume")

        tech_candidates = [c for c in cols2 if any(k in str(c).lower() for k in ["tech", "lambung", "tid"])]
        default_tech = (cols2.index(tech_candidates[0]) + 1) if tech_candidates else 0
        excel_tech_col = st.selectbox(
            "Kolom Tech ID (Manual)",
            ["- (Tidak ada)"] + cols2,
            index=default_tech,
            key="map_excel_tech",
        )
        excel_tech_col = None if excel_tech_col == "- (Tidak ada)" else excel_tech_col

    st.divider()
    run_btn = st.button("Jalankan Rekonsiliasi", use_container_width=True, type="primary",
                         disabled=(sap_df is None or excel_df is None))

if run_btn:
    with st.spinner("Memproses rekonsiliasi..."):
        matched, mismatch, only_excel, only_sap = perform_reconciliation(
            sap_df, excel_df, sap_key, sap_qty_col, use_abs_sap, excel_key, excel_consume_col,
            excel_tech_col=excel_tech_col, sap_tech_col=sap_tech_col
        )
        st.session_state.df_matched = matched
        st.session_state.df_mismatch = mismatch
        st.session_state.df_only_excel = only_excel
        st.session_state.df_only_sap = only_sap
        st.session_state.df_all_units = build_all_units(matched, mismatch, only_excel, only_sap)
        st.session_state.sap_raw = sap_df
        st.session_state.excel_raw = excel_df
        st.success("Rekonsiliasi selesai.")

# ============================================================================
# TABS
# ============================================================================

tab1, tab2, tab3, tab4 = st.tabs(["Preview Data", "Komparasi & Adjustment", "Summary & Visualisasi", "Export"])

with tab1:
    st.subheader("Preview Data Mentah")
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Data SAP**")
        if sap_df is not None:
            st.success(f"{sap_df.shape[0]} baris, {sap_df.shape[1]} kolom")
            st.dataframe(sap_df.head(20), use_container_width=True, height=350)
        else:
            st.info("Upload file SAP terlebih dahulu.")
    with c2:
        st.markdown("**Data Manual (Excel)**")
        if excel_df is not None:
            st.success(f"{excel_df.shape[0]} baris, {excel_df.shape[1]} kolom")
            st.dataframe(excel_df.head(20), use_container_width=True, height=350)
        else:
            st.info("Upload file Manual terlebih dahulu.")

with tab2:
    st.subheader("Hasil Komparasi per Equipment")

    if st.session_state.df_mismatch is None:
        st.warning("Jalankan rekonsiliasi dulu di sidebar.")
    else:
        mismatch = st.session_state.df_mismatch
        only_excel = st.session_state.df_only_excel
        only_sap = st.session_state.df_only_sap
        matched = st.session_state.df_matched

        st.markdown("#### Ada Selisih — isi/ubah kategori penyebab & catatan adjustment")
        if len(mismatch) == 0:
            st.success("Tidak ada selisih. Semua equipment match sempurna.")
        else:
            edited = st.data_editor(
                mismatch,
                use_container_width=True,
                height=420,
                num_rows="fixed",
                column_config={
                    "Kategori_Penyebab": st.column_config.SelectboxColumn(
                        "Kategori Penyebab", options=KATEGORI_PENYEBAB, required=True
                    ),
                    "Catatan_Adjustment": st.column_config.TextColumn("Catatan Adjustment"),
                    "Status_Adjustment": st.column_config.SelectboxColumn(
                        "Status Adjustment", options=STATUS_ADJUSTMENT, required=True
                    ),
                },
                key="mismatch_editor",
            )
            st.session_state.df_mismatch = edited

        st.markdown("#### Match Sempurna")
        st.dataframe(matched, use_container_width=True, height=250)

        c1, c2 = st.columns(2)
        with c1:
            st.markdown("#### Hanya ada di Excel Manual (tidak ada di SAP)")
            st.dataframe(only_excel, use_container_width=True, height=300)
        with c2:
            st.markdown("#### Hanya ada di SAP (tidak ada di Excel Manual)")
            st.dataframe(only_sap, use_container_width=True, height=300)

with tab3:
    st.subheader("Ringkasan & Visualisasi")

    if st.session_state.df_mismatch is None:
        st.warning("Jalankan rekonsiliasi dulu di sidebar.")
    else:
        matched = st.session_state.df_matched
        mismatch = st.session_state.df_mismatch
        only_excel = st.session_state.df_only_excel
        only_sap = st.session_state.df_only_sap

        all_units = st.session_state.df_all_units
        summary = build_summary(matched, mismatch, only_excel, only_sap)
        st.session_state.summary_stats = summary
        sync_rate = (summary["Match Sempurna"] / summary["Total Equipment Dibandingkan"] * 100) if summary["Total Equipment Dibandingkan"] else 0

        # ====================================================================
        # 1. KESIMPULAN UTAMA — "berita dulu, baru rincian" (inverted pyramid):
        #    pembaca dapat mengambil keputusan dari paragraf ini saja, chart di
        #    bawah adalah pembuktian/drill-down-nya.
        # ====================================================================
        insights = generate_insights(summary, matched, mismatch, only_excel, only_sap, all_units)
        st.markdown("#### 🔎 Kesimpulan Utama")
        st.markdown("\n".join([f"- {txt}" for txt in insights]))

        st.divider()

        # ====================================================================
        # 2. STAT TILES — status selalu ikon + label + warna (tidak pernah
        #    warna saja), warna status dipakai konsisten di seluruh halaman.
        # ====================================================================
        st.markdown("#### Ringkasan Jumlah Equipment")
        cols = st.columns(5)
        tile_specs = [
            ("📋 Total Equipment", summary["Total Equipment Dibandingkan"], MUTED),
            ("✅ Match", summary["Match Sempurna"], STATUS_GOOD),
            ("❌ Mismatch", summary["Ada Selisih (Mismatch)"], STATUS_CRITICAL),
            ("⚠️ Hanya Excel", summary["Hanya di Excel Manual"], STATUS_WARNING),
            ("🟠 Hanya SAP", summary["Hanya di SAP"], STATUS_SERIOUS),
        ]
        for c, (label, value, color) in zip(cols, tile_specs):
            c.markdown(
                f"""<div style="border:1px solid #E3E3E0;border-radius:8px;padding:10px 12px;text-align:center;">
                <div style="font-size:12.5px;color:#52514E;">{label}</div>
                <div style="font-size:26px;font-weight:700;color:{color};">{value}</div>
                </div>""",
                unsafe_allow_html=True,
            )

        sync_icon = "✅" if sync_rate >= 95 else ("⚠️" if sync_rate >= 80 else "❌")
        sync_color = STATUS_GOOD if sync_rate >= 95 else (STATUS_WARNING if sync_rate >= 80 else STATUS_CRITICAL)
        st.markdown(
            f"""
            <div style="background:#F5F6F8;border-radius:8px;padding:14px 18px;margin-top:10px;">
                <span style="font-size:14px;color:#52514E;">{sync_icon} Sync Rate (Equipment Match Sempurna / Total)</span><br>
                <span style="font-size:28px;font-weight:700;color:{sync_color};">{sync_rate:.1f}%</span>
                <span style="font-size:12.5px;color:#898781;"> &nbsp;(≥95% baik · 80–95% perlu perhatian · &lt;80% kritis)</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.divider()
        st.markdown("#### ⚖️ Sinkronisasi Summary Report (SAP vs Manual)")
        st.caption("Pemeriksaan langsung keselarasan antara SAP dan Manual untuk 3 parameter utama: Jumlah Equipment, Total Qty Konsumsi, dan Jumlah Transaksi.")

        sync_summary_data = [
            {
                "Parameter": "Jumlah Equipment",
                "SAP": f"{summary['Jumlah Equipment SAP']:,} unit",
                "Manual": f"{summary['Jumlah Equipment Manual']:,} unit",
                "Selisih (SAP − Manual)": f"{summary['Jumlah Equipment SAP'] - summary['Jumlah Equipment Manual']:+d} unit",
                "Status": "✅ SAMA" if summary['Jumlah Equipment SAP'] == summary['Jumlah Equipment Manual'] else "⚠️ BERBEDA",
            },
            {
                "Parameter": "Total Qty Konsumsi",
                "SAP": f"{summary['Total Consume SAP (Keseluruhan)']:,.0f} L",
                "Manual": f"{summary['Total Consume Manual (Keseluruhan)']:,.0f} L",
                "Selisih (SAP − Manual)": (
                    f"{summary['Selisih Total Consume (SAP - Manual)']:+,.0f} L"
                    + (f" ({summary['Persentase Selisih thd Total Manual (%)']:+.2f}%)" if summary['Persentase Selisih thd Total Manual (%)'] is not None else "")
                ),
                "Status": "✅ SAMA" if abs(summary['Selisih Total Consume (SAP - Manual)']) < 1e-6 else "❌ BERBEDA",
            },
            {
                "Parameter": "Jumlah Transaksi",
                "SAP": f"{summary['Total Transaksi SAP (Keseluruhan)']:,} trx",
                "Manual": f"{summary['Total Transaksi Manual (Keseluruhan)']:,} trx",
                "Selisih (SAP − Manual)": f"{summary['Total Transaksi SAP (Keseluruhan)'] - summary['Total Transaksi Manual (Keseluruhan)']:+d} trx",
                "Status": "✅ SAMA" if summary['Total Transaksi SAP (Keseluruhan)'] == summary['Total Transaksi Manual (Keseluruhan)'] else "⚠️ BERBEDA",
            },
        ]
        st.table(pd.DataFrame(sync_summary_data))
        safe_image(chart_sync_summary(summary))

        st.divider()
        st.markdown("#### 🎯 Pembuktian Visual Match per Equipment")
        st.caption("Visualisasi komparasi setiap unit equipment berbasis prinsip integritas data, membuktikan match individual secara transparan kepada stakeholder.")

        pv_c1, pv_c2 = st.columns(2)
        with pv_c1:
            st.markdown("**1. Paritas Konsumsi per Unit ($y = x$)**")
            st.caption("Titik pada garis diagonal putus-putus menunjukkan unit match 100% identik antara SAP dan Manual.")
            safe_image(chart_parity(all_units))
        with pv_c2:
            st.markdown("**2. Deviasi Konsumsi per Unit (Lollipop Chart)**")
            st.caption("Batang tepat di baseline 0 membuktikan keselarasan total. Unit dengan selisih mencuat keluar dari baseline dan terlabel.")
            safe_image(chart_diff_per_equipment(all_units))

        st.divider()
        st.markdown("#### Proporsi Status Equipment")
        status_data = pd.DataFrame({
            "Status": ["Match", "Mismatch", "Hanya di Excel", "Hanya di SAP"],
            "Jumlah": [len(matched), len(mismatch), len(only_excel), len(only_sap)],
        })
        total_eq_all = status_data["Jumlah"].sum()
        status_data["Persen"] = (status_data["Jumlah"] / total_eq_all * 100).round(1) if total_eq_all else 0
        status_data_nz = status_data[status_data["Jumlah"] > 0]

        if len(status_data_nz) > 0:
            status_color_scale = alt.Scale(
                domain=["Match", "Mismatch", "Hanya di Excel", "Hanya di SAP"],
                range=[STATUS_GOOD, STATUS_CRITICAL, STATUS_WARNING, STATUS_SERIOUS],
            )
            stacked = alt.Chart(status_data_nz).mark_bar(height=42).encode(
                x=alt.X("Jumlah", stack="normalize", axis=alt.Axis(format="%", title=None)),
                color=alt.Color("Status", scale=status_color_scale, legend=alt.Legend(title=None, orient="bottom")),
                order=alt.Order("Status"),
                tooltip=["Status", "Jumlah", alt.Tooltip("Persen", title="Persen (%)")],
            ).properties(height=70)
            st.altair_chart(stacked, use_container_width=True)
            st.dataframe(status_data_nz, use_container_width=True, hide_index=True)
        else:
            st.info("Belum ada data untuk ditampilkan.")

        st.divider()

        # ====================================================================
        # 4. ANALISIS SELISIH — filter (top-N) satu baris di atas, menaungi
        #    kedua chart di bawahnya (bukan filter per-chart).
        # ====================================================================
        st.markdown("#### Analisis Selisih (Mismatch)")
        if len(mismatch) == 0:
            st.success("✅ Tidak ada mismatch — seluruh equipment match sempurna, tidak ada yang perlu dianalisis di bagian ini.")
        else:
            if len(mismatch) > 5:
                top_n_mismatch = st.slider(
                    "Tampilkan Top-N equipment dengan selisih terbesar",
                    min_value=5, max_value=len(mismatch), value=min(10, len(mismatch)), step=1,
                    key="slider_top_mismatch",
                )
            else:
                top_n_mismatch = len(mismatch)
            c1, c2 = st.columns(2)
            with c1:
                st.markdown("**Top Equipment — Selisih Consume Terbesar**")
                top = mismatch.copy()
                top["Abs_Selisih"] = top["Selisih_Consume"].abs()
                top = top.sort_values("Abs_Selisih", ascending=False).head(top_n_mismatch)
                top["Arah"] = np.where(top["Selisih_Consume"] > 0, "SAP > Manual", "Manual > SAP")
                div_scale = alt.Scale(domain=["SAP > Manual", "Manual > SAP"], range=[DIV_POS, DIV_NEG])
                bar = alt.Chart(top).mark_bar().encode(
                    x=alt.X("Selisih_Consume", title="Selisih Consume (SAP - Manual)"),
                    y=alt.Y("Equipment", sort="-x", title=None),
                    color=alt.Color("Arah", scale=div_scale, legend=alt.Legend(title=None, orient="bottom")),
                    tooltip=["Equipment", "Selisih_Consume", "Selisih_Jumlah_Transaksi", "Arah"],
                ).properties(height=max(260, 28 * len(top)))
                st.altair_chart(bar, use_container_width=True)

            with c2:
                st.markdown("**Breakdown Kategori Penyebab Selisih**")
                if "Kategori_Penyebab" in mismatch.columns:
                    cat_count = mismatch["Kategori_Penyebab"].value_counts().reset_index()
                    cat_count.columns = ["Kategori_Penyebab", "Jumlah"]
                    cat_count["Persen"] = (cat_count["Jumlah"] / cat_count["Jumlah"].sum() * 100).round(1)
                    bar2 = alt.Chart(cat_count).mark_bar(color=CAT_BLUE).encode(
                        x=alt.X("Jumlah", title="Jumlah Kasus"),
                        y=alt.Y("Kategori_Penyebab", sort="-x", title=None),
                        tooltip=["Kategori_Penyebab", "Jumlah", alt.Tooltip("Persen", title="Persen (%)")],
                    )
                    labels2 = alt.Chart(cat_count).mark_text(align="left", dx=4, color="#333").encode(
                        x="Jumlah", y=alt.Y("Kategori_Penyebab", sort="-x"), text="Jumlah",
                    )
                    st.altair_chart((bar2 + labels2).properties(height=max(260, 36 * len(cat_count))), use_container_width=True)
                    top_cat = cat_count.iloc[0]
                    st.caption(
                        f"Penyebab paling dominan: **{top_cat['Kategori_Penyebab']}** "
                        f"({int(top_cat['Jumlah'])} kasus, {top_cat['Persen']:.0f}% dari total mismatch) — prioritaskan investigasi di sini."
                    )

        st.divider()

        # ====================================================================
        # 5. PERBANDINGAN PER UNIT — identitas kategorikal (SAP=biru, Manual=
        #    oranye), bukan warna status/diverging, supaya tidak tertukar makna
        #    dengan chart selisih di atas.
        # ====================================================================
        st.markdown("#### Perbandingan Consume SAP vs Manual per Unit")
        compare_data = all_units.dropna(subset=["Consume_SAP", "Consume_Manual"]).copy()
        if len(compare_data) > 0:
            if len(compare_data) > 5:
                top_n_compare = st.slider(
                    "Tampilkan Top-N unit berdasarkan total consume (SAP + Manual)",
                    min_value=5, max_value=len(compare_data), value=min(12, len(compare_data)), step=1,
                    key="slider_top_compare",
                )
            else:
                top_n_compare = len(compare_data)
            compare_data["Total"] = compare_data["Consume_SAP"] + compare_data["Consume_Manual"]
            top_compare = compare_data.sort_values("Total", ascending=False).head(top_n_compare)
            long_df = top_compare.melt(
                id_vars=["Equipment"], value_vars=["Consume_SAP", "Consume_Manual"],
                var_name="Sumber", value_name="Consume",
            )
            long_df["Sumber"] = long_df["Sumber"].map({"Consume_SAP": "SAP", "Consume_Manual": "Manual"})
            grouped = alt.Chart(long_df).mark_bar().encode(
                x=alt.X("Consume", title="Consume"),
                y=alt.Y("Equipment", sort=alt.EncodingSortField(field="Consume", op="sum", order="descending"), title=None),
                color=alt.Color("Sumber", scale=alt.Scale(domain=["SAP", "Manual"], range=[CAT_BLUE, CAT_ORANGE]), legend=alt.Legend(orient="top")),
                yOffset="Sumber",
                tooltip=["Equipment", "Sumber", "Consume"],
            ).properties(height=max(320, 28 * len(top_compare)))
            st.altair_chart(grouped, use_container_width=True)
            top_unit = top_compare.iloc[0]
            st.caption(
                f"Unit dengan consume tertinggi: **{top_unit['Equipment']}** "
                f"(SAP {top_unit['Consume_SAP']:,.0f} vs Manual {top_unit['Consume_Manual']:,.0f})."
            )
        else:
            st.info("Tidak ada data yang bisa dibandingkan (perlu data di kedua sisi).")

        st.divider()

        # ====================================================================
        # 6. TABEL DETAIL — table-view twin dari semua chart di atas, dengan
        #    pencarian + filter status (satu baris kontrol di atas tabel).
        # ====================================================================
        st.markdown("#### Summary per Unit — Consume SAP vs Manual (Semua Equipment)")
        st.caption("Tabel lengkap semua unit. Gunakan pencarian & filter status di bawah untuk mempersempit, lalu klik header kolom untuk sort.")

        fc1, fc2 = st.columns([2, 1])
        with fc1:
            search_eq = st.text_input("Cari Equipment / Tech ID", "", placeholder="Ketik nama/nomor equipment atau Tech ID...", key="search_equipment")
        with fc2:
            status_options = sorted(all_units["Status"].dropna().unique().tolist())
            status_filter = st.multiselect("Filter Status", status_options, default=status_options, key="filter_status")

        filtered_units = all_units[all_units["Status"].isin(status_filter)]
        if search_eq:
            eq_m = filtered_units["Equipment"].astype(str).str.contains(search_eq, case=False, na=False)
            tech_m = (
                filtered_units["Tech_ID"].astype(str).str.contains(search_eq, case=False, na=False)
                if "Tech_ID" in filtered_units.columns else False
            )
            filtered_units = filtered_units[eq_m | tech_m]

        st.caption(f"Menampilkan {len(filtered_units)} dari {len(all_units)} equipment.")
        st.dataframe(
            filtered_units.style.format({
                "Consume_SAP": "{:,.0f}",
                "Consume_Manual": "{:,.0f}",
                "Selisih_Consume": "{:,.0f}",
                "Selisih_Consume_Persen": "{:.2f}%",
            }, na_rep="-"),
            use_container_width=True,
            height=450,
        )

with tab4:
    st.subheader("Export Laporan Evidence")

    if st.session_state.df_mismatch is None:
        st.warning("Jalankan rekonsiliasi dulu di sidebar.")
    else:
        matched = st.session_state.df_matched
        mismatch = st.session_state.df_mismatch
        only_excel = st.session_state.df_only_excel
        only_sap = st.session_state.df_only_sap
        all_units = st.session_state.df_all_units
        summary = build_summary(matched, mismatch, only_excel, only_sap)

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")

        # --------------------------------------------------------------------
        # 1. PENGATURAN PERIODE DATA (PILIH TANGGAL)
        # --------------------------------------------------------------------
        st.markdown("#### 📅 1. Periode Data Rekonsiliasi")
        st.caption(
            "Tentukan tanggal atau rentang tanggal periode rekonsiliasi untuk dicantumkan secara resmi pada header dokumen laporan Excel dan PDF."
        )

        # Deteksi otomatis tanggal dari dataset SAP dan Manual
        d_min, d_max = detect_date_range(st.session_state.sap_raw, st.session_state.excel_raw)
        today = datetime.now().date()
        default_start = d_min if d_min else today
        default_end = d_max if d_max else today

        dt_c1, dt_c2 = st.columns([1, 2])
        with dt_c1:
            tipe_periode = st.radio(
                "Pilihan Input Tanggal:",
                ["Rentang Tanggal (Start - End)", "Tanggal Tunggal (Single Date)"],
                index=0 if default_start != default_end else 1,
                key="tipe_periode_radio"
            )

        with dt_c2:
            if tipe_periode == "Rentang Tanggal (Start - End)":
                dp1, dp2 = st.columns(2)
                with dp1:
                    tgl_mulai = st.date_input("Tanggal Mulai", value=default_start, key="tgl_mulai_input")
                with dp2:
                    tgl_selesai = st.date_input("Tanggal Selesai", value=default_end, key="tgl_selesai_input")
                suggested_str = format_period_str(tgl_mulai, tgl_selesai)
            else:
                tgl_tunggal = st.date_input("Tanggal Data", value=default_start, key="tgl_tunggal_input")
                suggested_str = format_period_str(tgl_tunggal, tgl_tunggal)

        period_str = st.text_input(
            "Teks Periode pada Dokumen (Dapat diedit bebas jika perlu):",
            value=suggested_str,
            key="custom_period_str",
            help="Teks ini akan dicetak langsung pada header laporan Excel dan PDF."
        )

        st.divider()

        # --------------------------------------------------------------------
        # 2. PENGATURAN FORMAT DOKUMEN & TABEL
        # --------------------------------------------------------------------
        st.markdown("#### ⚙️ 2. Pengaturan Format Laporan")
        opt_c1, opt_c2 = st.columns(2)
        with opt_c1:
            pdf_mode_choice = st.radio(
                "Format Tabel Equipment pada Laporan PDF:",
                [
                    "Ringkas (Unit Bermasalah + Top 10 Match & Ringkasan - Style Asli)",
                    "Lengkap (Seluruh 146 Unit Baris-demi-Baris - Style Asli)"
                ],
                index=0,
                key="pdf_table_mode_choice",
                help="Kedua pilihan mempertahankan format dan style tabel asli (kolom No, Equipment, Tech ID, Status badge, Trx SAP/Manual, Qty SAP/Manual, Selisih, dan Total). Mode Ringkas menampilkan unit bermasalah dan sampel 10 unit match sehingga laporan PDF pas dalam 2 halaman."
            )
            table_mode_arg = "Ringkas" if "Ringkas" in pdf_mode_choice else "Lengkap"
        with opt_c2:
            st.info(
                f"**Informasi Laporan yang Akan Dibuat:**\n\n"
                f"- **Periode Data:** {period_str}\n"
                f"- **Format PDF:** {'Ringkas (Pas 2 Halaman)' if table_mode_arg == 'Ringkas' else 'Lengkap (Seluruh 146 Unit)'}\n"
                f"- **Kesimpulan:** Lolos rekonsiliasi agregat, verifikasi lanjutan tetap diperlukan."
            )

        st.divider()

        # --------------------------------------------------------------------
        # 3. DOWNLOAD BUTTONS
        # --------------------------------------------------------------------
        st.markdown("#### 📥 3. Unduh Dokumen Evidence")

        ec1, ec2 = st.columns(2)
        with ec1:
            st.markdown("### 📊 Laporan Excel (.xlsx)")
            st.markdown("""
            **Workbook Audit Komprehensif:**
            - **Header**: Tercantum **Periode Data** resmi & waktu pembuatan.
            - **Sheet Ringkasan**: Banner status lolos rekonsiliasi agregat, tabel sinkronisasi summary (Eqp, Qty, Trx), KPI cards, serta 5 poin analisis komprehensif.
            - **Sheet Komparasi per Equipment**: Verifikasi seluruh equipment lengkap dengan kolom **Tech ID**, status (*MATCH, MISMATCH, HANYA DI MANUAL, HANYA DI SAP*), selisih angka & persen, status Trx & Qty, dan formula `SUM` dinamis.
            - **Sheet Grafik**: Chart visual beresolusi tinggi tertanam langsung (Small multiples sinkronisasi, Proporsi status equipment, dan Top selisih jika ada).
            - **Sheet Rincian Data**: *Mismatch* (lengkap dengan kategori & status adjustment), *Hanya di Manual*, *Hanya di SAP*, dan *Matched*.
            """)
            with st.spinner("Menyiapkan file Excel..."):
                try:
                    excel_buffer = to_excel_report(summary, matched, mismatch, only_excel, only_sap, all_units, period_str=period_str)
                except TypeError:
                    excel_buffer = to_excel_report(summary, matched, mismatch, only_excel, only_sap, all_units)
            st.download_button(
                label="📥 Download Laporan Excel (.xlsx)",
                data=excel_buffer.getvalue(),
                file_name=f"Rekonsiliasi_SAP_vs_Manual_{ts}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )
        with ec2:
            st.markdown("### 📑 Laporan PDF (.pdf)")
            st.markdown("""
            **Laporan Eksekutif Siap Kirim Stakeholder:**
            - **Header Resmi**: Mencantumkan **Periode Data** pilihan Anda.
            - **Halaman 1 (Eksekutif)**: Banner vonis, 5 KPI cards, Tabel Sinkronisasi Summary, dan Temuan Utama & Rekomendasi (Kesimpulan: lolos rekonsiliasi agregat, verifikasi lanjutan tetap diperlukan).
            - **Halaman 2 (Visual & Tabel Verifikasi Equipment)**: Grafik komposisi status equipment dan Tabel Verifikasi Equipment dengan styling asli (No, Equipment, Tech ID, Status badge, Qty SAP vs Manual, Selisih, dan Total).
            - Format cetak A4 formal: Running header, running footer dengan periode data, nomor halaman otomatis, dan styling korporat modern.
            """)
            with st.spinner("Menyiapkan dokumen PDF..."):
                try:
                    pdf_buffer = to_pdf_report(summary, matched, mismatch, only_excel, only_sap, all_units, period_str=period_str, table_mode=table_mode_arg)
                except TypeError:
                    try:
                        pdf_buffer = to_pdf_report(summary, matched, mismatch, only_excel, only_sap, all_units, period_str=period_str)
                    except TypeError:
                        pdf_buffer = to_pdf_report(summary, matched, mismatch, only_excel, only_sap, all_units)
            st.download_button(
                label="📥 Download Laporan PDF (.pdf)",
                data=pdf_buffer.getvalue(),
                file_name=f"Rekonsiliasi_SAP_vs_Manual_{ts}.pdf",
                mime="application/pdf",
                use_container_width=True,
                type="primary",
            )
