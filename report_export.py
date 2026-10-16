"""
Modul export laporan rekonsiliasi SAP vs Manual (Excel & PDF).

Isi laporan:
1. Sinkronisasi summary SAP vs Manual (jumlah equipment, total qty, jumlah transaksi).
2. Verifikasi match per equipment (tabel lengkap + grafik paritas & selisih per unit).
3. Analisis ringkas namun komprehensif (kesimpulan, sumber selisih, tindak lanjut).

Modul ini sengaja tidak meng-import streamlit agar bisa dites/dipakai mandiri.
"""
from datetime import datetime
from io import BytesIO
from xml.sax.saxutils import escape

import numpy as np
import pandas as pd
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D
from matplotlib.ticker import FuncFormatter

from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from reportlab.lib import colors as rl_colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (
    Image as RLImage, KeepTogether, ListFlowable, ListItem, PageBreak,
    Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle,
)

# ============================================================================
# PALET & LABEL (konsisten dengan app.py)
# ============================================================================

NAVY = "#1F3864"          # chrome / judul
INK = "#1F2937"           # teks utama
MUTED = "#6B7280"         # teks sekunder
GRID = "#E5E7EB"          # garis bantu
BORDER = "#D1D5DB"
CAT_BLUE = "#2a78d6"      # SAP
CAT_ORANGE = "#eb6834"    # Manual

STATUS_GOOD = "#0ca30c"
STATUS_WARNING = "#fab219"
STATUS_SERIOUS = "#ec835a"
STATUS_CRITICAL = "#d03b3b"

STATUS_KEYS = ["Match", "Mismatch", "Hanya di Excel", "Hanya di SAP"]
STATUS_LABEL = {"Match": "MATCH", "Mismatch": "MISMATCH",
                "Hanya di Excel": "HANYA DI MANUAL", "Hanya di SAP": "HANYA DI SAP"}
STATUS_NICE = {"Match": "Match", "Mismatch": "Mismatch",
               "Hanya di Excel": "Hanya di Manual", "Hanya di SAP": "Hanya di SAP"}
STATUS_SYMBOL = {"Match": "✔", "Mismatch": "✘", "Hanya di Excel": "⚠", "Hanya di SAP": "⚠"}
STATUS_COLOR = {"Match": STATUS_GOOD, "Mismatch": STATUS_CRITICAL,
                "Hanya di Excel": STATUS_WARNING, "Hanya di SAP": STATUS_SERIOUS}
STATUS_TINT = {"Match": "#E7F5E7", "Mismatch": "#FBE5E5",
               "Hanya di Excel": "#FEF4D8", "Hanya di SAP": "#FDEBE3"}
STATUS_ORDER = {"Mismatch": 0, "Hanya di SAP": 1, "Hanya di Excel": 2, "Match": 3}

EPS = 1e-6


def _is_zero(v):
    return v is None or (pd.notna(v) and abs(float(v)) < EPS)


def _names(series, k=5):
    names = [str(x) for x in series.tolist()]
    if not names:
        return "-"
    out = ", ".join(names[:k])
    if len(names) > k:
        out += f" (+{len(names) - k} lainnya)"
    return out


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


# ============================================================================
# DATA: REKONSILIASI, SUMMARY, TABEL KOMPARASI, INSIGHT
# ============================================================================

def suggest_category(diff_trx, diff_consume):
    if diff_trx != 0 and diff_consume != 0:
        return "Transaksi belum diinput di SAP" if diff_trx > 0 else "Transaksi belum dicatat di Manual"
    if diff_trx == 0 and diff_consume != 0:
        return "Kemungkinan salah input flowmeter"
    if diff_trx != 0 and diff_consume == 0:
        return "Transaksi di-split berbeda (jumlah trx beda, total sama)"
    return "-"


def perform_reconciliation(
    sap_df, excel_df, sap_key, sap_qty_col, use_abs_sap, excel_key, excel_consume_col,
    excel_tech_col=None, sap_tech_col=None
):
    def _first_valid(series):
        valid = [str(x).strip() for x in series.dropna() if str(x).strip() not in ("", "nan", "None", "-")]
        return valid[0] if valid else "-"

    sap_agg = {
        "Jumlah_Transaksi_SAP": (sap_qty_col, "count"),
        "Consume_SAP": (sap_qty_col, lambda s: s.abs().sum() if use_abs_sap else s.sum()),
    }
    if sap_tech_col and sap_tech_col in sap_df.columns:
        sap_agg["Tech_ID_SAP"] = (sap_tech_col, _first_valid)

    sap_g = sap_df.groupby(sap_key).agg(**sap_agg).reset_index().rename(columns={sap_key: "Equipment"})

    excel_agg = {
        "Jumlah_Transaksi_Manual": (excel_consume_col, "count"),
        "Consume_Manual": (excel_consume_col, "sum"),
    }
    if excel_tech_col and excel_tech_col in excel_df.columns:
        excel_agg["Tech_ID_Manual"] = (excel_tech_col, _first_valid)

    excel_g = excel_df.groupby(excel_key).agg(**excel_agg).reset_index().rename(columns={excel_key: "Equipment"})

    merged = pd.merge(sap_g, excel_g, on="Equipment", how="outer", indicator=True)

    has_m = "Tech_ID_Manual" in merged.columns
    has_s = "Tech_ID_SAP" in merged.columns
    if has_m and has_s:
        merged["Tech_ID"] = np.where(
            merged["Tech_ID_Manual"].notna() & (merged["Tech_ID_Manual"] != "-"),
            merged["Tech_ID_Manual"],
            merged["Tech_ID_SAP"].fillna("-")
        )
    elif has_m:
        merged["Tech_ID"] = merged["Tech_ID_Manual"].fillna("-")
    elif has_s:
        merged["Tech_ID"] = merged["Tech_ID_SAP"].fillna("-")
    else:
        merged["Tech_ID"] = "-"

    drop_temp = [c for c in ["Tech_ID_SAP", "Tech_ID_Manual"] if c in merged.columns]
    if drop_temp:
        merged = merged.drop(columns=drop_temp)

    only_sap = merged[merged["_merge"] == "left_only"].copy()
    only_excel = merged[merged["_merge"] == "right_only"].copy()
    both = merged[merged["_merge"] == "both"].copy()

    both["Selisih_Jumlah_Transaksi"] = both["Jumlah_Transaksi_SAP"] - both["Jumlah_Transaksi_Manual"]
    both["Selisih_Consume"] = both["Consume_SAP"] - both["Consume_Manual"]
    both["Selisih_Consume_Persen"] = np.where(
        both["Consume_Manual"] != 0,
        (both["Selisih_Consume"] / both["Consume_Manual"] * 100).round(2),
        np.nan,
    )

    both["Status"] = np.where(
        (both["Selisih_Jumlah_Transaksi"] == 0) & (both["Selisih_Consume"] == 0), "Match", "Mismatch"
    )

    matched = both[both["Status"] == "Match"].drop(columns=["_merge"]).reset_index(drop=True)

    mismatch = both[both["Status"] == "Mismatch"].drop(columns=["_merge"]).reset_index(drop=True)
    if len(mismatch) > 0:
        mismatch["Kategori_Penyebab"] = mismatch.apply(
            lambda r: suggest_category(r["Selisih_Jumlah_Transaksi"], r["Selisih_Consume"]), axis=1
        )
        mismatch["Catatan_Adjustment"] = ""
        mismatch["Status_Adjustment"] = "Masih Open"

    only_excel = only_excel.drop(columns=["_merge", "Jumlah_Transaksi_SAP", "Consume_SAP"]).reset_index(drop=True)
    only_sap = only_sap.drop(columns=["_merge", "Jumlah_Transaksi_Manual", "Consume_Manual"]).reset_index(drop=True)

    return matched, mismatch, only_excel, only_sap


def build_all_units(matched, mismatch, only_excel, only_sap):
    """Tabel ringkasan per unit: consume SAP vs Manual berdampingan untuk SEMUA equipment."""
    core_cols = ["Equipment", "Tech_ID", "Jumlah_Transaksi_SAP", "Jumlah_Transaksi_Manual",
                 "Consume_SAP", "Consume_Manual", "Selisih_Jumlah_Transaksi",
                 "Selisih_Consume", "Selisih_Consume_Persen", "Status"]

    for df in [matched, mismatch, only_excel, only_sap]:
        if df is not None and len(df) > 0 and "Tech_ID" not in df.columns:
            df["Tech_ID"] = "-"

    parts = []

    if len(matched) > 0:
        parts.append(matched[[c for c in core_cols if c in matched.columns]])
    if len(mismatch) > 0:
        parts.append(mismatch[[c for c in core_cols if c in mismatch.columns]])

    if len(only_sap) > 0:
        os_ = only_sap.copy()
        os_["Jumlah_Transaksi_Manual"] = np.nan
        os_["Consume_Manual"] = np.nan
        os_["Selisih_Jumlah_Transaksi"] = np.nan
        os_["Selisih_Consume"] = np.nan
        os_["Selisih_Consume_Persen"] = np.nan
        os_["Status"] = "Hanya di SAP"
        parts.append(os_[[c for c in core_cols if c in os_.columns]])

    if len(only_excel) > 0:
        oe_ = only_excel.copy()
        oe_["Jumlah_Transaksi_SAP"] = np.nan
        oe_["Consume_SAP"] = np.nan
        oe_["Selisih_Jumlah_Transaksi"] = np.nan
        oe_["Selisih_Consume"] = np.nan
        oe_["Selisih_Consume_Persen"] = np.nan
        oe_["Status"] = "Hanya di Excel"
        parts.append(oe_[[c for c in core_cols if c in oe_.columns]])

    if not parts:
        return pd.DataFrame(columns=core_cols)

    res = pd.concat(parts, ignore_index=True).sort_values("Equipment").reset_index(drop=True)
    if "Tech_ID" not in res.columns:
        res["Tech_ID"] = "-"
    return res


def build_summary(matched, mismatch, only_excel, only_sap):
    total_equipment = len(matched) + len(mismatch) + len(only_excel) + len(only_sap)

    def _sum(df, col):
        return df[col].sum() if len(df) else 0

    total_consume_sap = _sum(matched, "Consume_SAP") + _sum(mismatch, "Consume_SAP") + _sum(only_sap, "Consume_SAP")
    total_consume_manual = (_sum(matched, "Consume_Manual") + _sum(mismatch, "Consume_Manual")
                            + _sum(only_excel, "Consume_Manual"))
    total_trx_sap = (_sum(matched, "Jumlah_Transaksi_SAP") + _sum(mismatch, "Jumlah_Transaksi_SAP")
                     + _sum(only_sap, "Jumlah_Transaksi_SAP"))
    total_trx_manual = (_sum(matched, "Jumlah_Transaksi_Manual") + _sum(mismatch, "Jumlah_Transaksi_Manual")
                        + _sum(only_excel, "Jumlah_Transaksi_Manual"))

    selisih_total_consume = total_consume_sap - total_consume_manual
    pct_selisih = (selisih_total_consume / total_consume_manual * 100) if total_consume_manual else np.nan

    return {
        "Total Equipment Dibandingkan": total_equipment,
        "Jumlah Equipment SAP": int(len(matched) + len(mismatch) + len(only_sap)),
        "Jumlah Equipment Manual": int(len(matched) + len(mismatch) + len(only_excel)),
        "Match Sempurna": len(matched),
        "Ada Selisih (Mismatch)": len(mismatch),
        "Hanya di Excel Manual": len(only_excel),
        "Hanya di SAP": len(only_sap),
        "Total Selisih Consume (Mismatch)": float(mismatch["Selisih_Consume"].sum()) if len(mismatch) else 0.0,
        "Total Consume SAP (Keseluruhan)": float(total_consume_sap),
        "Total Consume Manual (Keseluruhan)": float(total_consume_manual),
        "Selisih Total Consume (SAP - Manual)": float(selisih_total_consume),
        "Persentase Selisih thd Total Manual (%)": round(float(pct_selisih), 2) if pd.notna(pct_selisih) else None,
        "Total Transaksi SAP (Keseluruhan)": int(total_trx_sap),
        "Total Transaksi Manual (Keseluruhan)": int(total_trx_manual),
    }


def _sync_rows(summary):
    """Baris tabel sinkronisasi summary: (parameter, SAP, Manual, selisih, %, sama?, satuan)."""
    specs = [
        ("Jumlah Equipment", summary["Jumlah Equipment SAP"], summary["Jumlah Equipment Manual"], "unit"),
        ("Total Qty Consume", summary["Total Consume SAP (Keseluruhan)"],
         summary["Total Consume Manual (Keseluruhan)"], "L"),
        ("Jumlah Transaksi", summary["Total Transaksi SAP (Keseluruhan)"],
         summary["Total Transaksi Manual (Keseluruhan)"], "trx"),
    ]
    rows = []
    for label, sap, man, unit in specs:
        diff = sap - man
        rows.append({
            "label": label, "sap": sap, "man": man, "diff": diff,
            "pct": (diff / man * 100) if man else None,
            "same": _is_zero(diff), "unit": unit,
        })
    return rows


def _verdict(summary):
    """(teks, warna latar, warna teks) untuk banner kesimpulan."""
    total = summary["Total Equipment Dibandingkan"]
    n_mis = summary["Ada Selisih (Mismatch)"]
    n_unm = summary["Hanya di Excel Manual"] + summary["Hanya di SAP"]
    if total == 0:
        return "TIDAK ADA DATA UNTUK DIBANDINGKAN", MUTED, "#FFFFFF"
    if n_mis == 0 and n_unm == 0:
        return "LOLOS REKONSILIASI AGREGAT — verifikasi lanjutan tetap diperlukan", STATUS_GOOD, "#FFFFFF"
    if n_mis == 0:
        return (f"HAMPIR SINKRON (AGREGAT) — unit di kedua sumber match; {n_unm} unit hanya di satu sumber (verifikasi lanjutan tetap diperlukan)",
                STATUS_WARNING, INK)
    return f"BELUM SINKRON — {n_mis} equipment berselisih, {n_unm} unit hanya di satu sumber (verifikasi lanjutan diperlukan)", STATUS_CRITICAL, "#FFFFFF"


def build_comparison_table(all_units):
    """Tabel verifikasi per equipment (semua unit). Unit bermasalah di atas, lalu abjad."""
    cols = ["No", "Equipment", "Tech ID", "Status Akhir", "Trx SAP", "Trx Manual", "Selisih Trx",
            "Qty SAP (L)", "Qty Manual (L)", "Selisih Qty (L)", "Selisih Qty (%)",
            "Status Trx", "Status Qty", "_status"]
    if all_units is None or len(all_units) == 0:
        return pd.DataFrame(columns=cols)

    d = all_units.copy()
    if "Tech_ID" not in d.columns:
        d["Tech_ID"] = "-"
    d["_ord"] = d["Status"].map(STATUS_ORDER).fillna(9)
    d["_eq"] = d["Equipment"].astype(str)
    d = d.sort_values(["_ord", "_eq"]).reset_index(drop=True)

    both = d["Consume_SAP"].notna() & d["Consume_Manual"].notna()
    d_trx = d["Jumlah_Transaksi_SAP"].fillna(0) - d["Jumlah_Transaksi_Manual"].fillna(0)
    d_qty = d["Consume_SAP"].fillna(0) - d["Consume_Manual"].fillna(0)
    man = d["Consume_Manual"]

    return pd.DataFrame({
        "No": np.arange(1, len(d) + 1),
        "Equipment": d["_eq"],
        "Tech ID": d["Tech_ID"].fillna("-").replace("", "-"),
        "Status Akhir": d["Status"].map(STATUS_LABEL),
        "Trx SAP": d["Jumlah_Transaksi_SAP"],
        "Trx Manual": d["Jumlah_Transaksi_Manual"],
        "Selisih Trx": d_trx,
        "Qty SAP (L)": d["Consume_SAP"],
        "Qty Manual (L)": man,
        "Selisih Qty (L)": d_qty,
        "Selisih Qty (%)": np.where(man.fillna(0) != 0, d_qty / man.replace(0, np.nan), np.nan),
        "Status Trx": np.where(both, np.where(d_trx.abs() < EPS, "Sama", "Beda"), "-"),
        "Status Qty": np.where(both, np.where(d_qty.abs() < EPS, "Sama", "Beda"), "-"),
        "_status": d["Status"],
    })


def generate_insights(summary, matched, mismatch, only_excel, only_sap, all_units):
    """Analisis ringkas (markdown **bold**) — dipakai di UI, Excel, dan PDF."""
    total_eq = summary["Total Equipment Dibandingkan"]
    if total_eq == 0:
        return ["Tidak ada equipment yang bisa dibandingkan pada data ini."]

    n_match = summary["Match Sempurna"]
    n_mis = summary["Ada Selisih (Mismatch)"]
    n_oe = summary["Hanya di Excel Manual"]
    n_os = summary["Hanya di SAP"]
    common = n_match + n_mis
    eq_sap = summary.get("Jumlah Equipment SAP", common + n_os)
    eq_man = summary.get("Jumlah Equipment Manual", common + n_oe)
    q_sap = summary["Total Consume SAP (Keseluruhan)"]
    q_man = summary["Total Consume Manual (Keseluruhan)"]
    q_diff = summary["Selisih Total Consume (SAP - Manual)"]
    q_pct = summary["Persentase Selisih thd Total Manual (%)"]
    t_sap = summary["Total Transaksi SAP (Keseluruhan)"]
    t_man = summary["Total Transaksi Manual (Keseluruhan)"]
    t_diff = t_sap - t_man

    ins = []

    # 1. Kesimpulan utama
    if n_mis == 0 and n_oe == 0 and n_os == 0:
        ins.append(
            f"**Kesimpulan: lolos rekonsiliasi agregat.** Seluruh {total_eq} equipment match pada agregat kuantitas "
            f"({q_sap:,.0f} L) dan jumlah transaksi ({t_sap:,} trx). Catatan: data cocok pada level agregat "
            f"belum tentu benar; verifikasi lanjutan tetap diperlukan."
        )
    elif n_mis == 0:
        ins.append(
            f"**Kesimpulan: hampir sinkron (level agregat).** Seluruh {common} equipment yang tercatat di kedua sumber "
            f"match kuantitas ({q_sap:,.0f} L) dan transaksi identik. Selisih berasal dari {n_oe + n_os} equipment "
            f"yang hanya tercatat di satu sumber saja; verifikasi lanjutan tetap diperlukan."
        )
    else:
        rate = n_match / common * 100 if common else 0
        tail = f" dan {n_oe + n_os} equipment hanya tercatat di satu sumber." if (n_oe + n_os) else "."
        ins.append(
            f"**Kesimpulan: belum sinkron.** {n_match} dari {common} equipment yang ada di kedua sumber "
            f"match ({rate:.1f}%); **{n_mis} equipment masih berselisih**{tail} Verifikasi lanjutan diperlukan."
        )

    # 2. Jumlah equipment
    if n_oe == 0 and n_os == 0:
        ins.append(f"**Jumlah equipment sama:** SAP {eq_sap} unit = Manual {eq_man} unit, daftar unit identik.")
    else:
        head = (f"**Jumlah equipment sama ({eq_sap} unit) tetapi daftar unitnya berbeda.**" if eq_sap == eq_man
                else f"**Jumlah equipment berbeda:** SAP {eq_sap} vs Manual {eq_man} unit "
                     f"(selisih {eq_sap - eq_man:+d}).")
        det = []
        if n_oe:
            det.append(f"hanya di Manual: {_names(only_excel['Equipment'])}")
        if n_os:
            det.append(f"hanya di SAP: {_names(only_sap['Equipment'])}")
        ins.append(head + " Unit " + "; ".join(det) + ".")

    # 3. Total qty + dekomposisi sumber selisih
    if _is_zero(q_diff):
        ins.append(f"**Total qty sama:** {q_sap:,.0f} L di SAP maupun Manual.")
    else:
        pct = f" ({q_pct:+.2f}%)" if q_pct is not None else ""
        mis_sum = float(mismatch["Selisih_Consume"].sum()) if n_mis else 0.0
        oe_sum = float(only_excel["Consume_Manual"].sum()) if n_oe else 0.0
        os_sum = float(only_sap["Consume_SAP"].sum()) if n_os else 0.0
        parts = []
        if not _is_zero(mis_sum):
            parts.append(f"{mis_sum:+,.0f} L dari {n_mis} unit mismatch")
        if not _is_zero(os_sum):
            parts.append(f"{os_sum:+,.0f} L dari unit yang hanya di SAP")
        if not _is_zero(oe_sum):
            parts.append(f"{-oe_sum:+,.0f} L dari unit yang hanya di Manual")
        ins.append(f"**Total qty berbeda {q_diff:+,.0f} L{pct}:** SAP {q_sap:,.0f} L vs Manual {q_man:,.0f} L. "
                   f"Sumber selisih: " + "; ".join(parts) + ".")

    # 4. Jumlah transaksi
    if t_diff == 0:
        ins.append(f"**Jumlah transaksi sama:** {t_sap:,} transaksi di kedua sumber.")
    else:
        ins.append(f"**Jumlah transaksi berbeda {t_diff:+,}:** SAP {t_sap:,} vs Manual {t_man:,} transaksi.")

    # 5. Profil mismatch (hanya jika ada)
    if n_mis:
        m = mismatch.copy()
        m["_abs"] = m["Selisih_Consume"].abs()
        m = m.sort_values("_abs", ascending=False)
        tot_abs = m["_abs"].sum()
        top = m.iloc[0]
        txt = (f"**Selisih terbesar: {top['Equipment']}** ({top['Selisih_Consume']:+,.0f} L; "
               f"SAP {top['Consume_SAP']:,.0f} vs Manual {top['Consume_Manual']:,.0f}).")
        if len(m) > 1 and tot_abs:
            k = min(3, len(m))
            txt += f" {k} unit teratas menyumbang {m['_abs'].head(k).sum() / tot_abs * 100:.0f}% total selisih absolut."
        txt += (f" Arah: {int((m['Selisih_Consume'] > 0).sum())} unit SAP > Manual, "
                f"{int((m['Selisih_Consume'] < 0).sum())} unit Manual > SAP.")
        if "Kategori_Penyebab" in m.columns:
            cc = m["Kategori_Penyebab"].value_counts()
            if len(cc):
                txt += f" Penyebab dominan: {cc.index[0]} ({int(cc.iloc[0])} kasus)."
        if "Status_Adjustment" in m.columns:
            n_open = int((m["Status_Adjustment"] == "Masih Open").sum())
            txt += f" Status: {n_open} dari {n_mis} masih Open."
        ins.append(txt)

    # 6. Tindak lanjut
    acts = []
    if n_oe:
        acts.append(f"konfirmasi/posting di SAP untuk {n_oe} unit yang hanya ada di Manual")
    if n_os:
        acts.append(f"lengkapi pencatatan Manual untuk {n_os} unit yang hanya ada di SAP")
    if n_mis:
        acts.append(f"investigasi {n_mis} unit mismatch, mulai dari selisih terbesar")
    if acts:
        ins.append(f"**Tindak lanjut:** {'; '.join(acts)}. Untuk unit yang cocok: lolos rekonsiliasi agregat, verifikasi lanjutan tetap diperlukan.")
    else:
        ins.append("**Tindak lanjut:** lolos rekonsiliasi agregat, verifikasi lanjutan tetap diperlukan.")

    return ins


# ============================================================================
# GRAFIK (matplotlib) — gaya modern: minim garis, label langsung, warna bermakna
# ============================================================================

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 9,
    "axes.edgecolor": BORDER,
    "axes.linewidth": 0.8,
    "axes.labelcolor": MUTED,
    "axes.labelsize": 8.5,
    "axes.titlesize": 11.5,
    "axes.titleweight": "bold",
    "axes.titlecolor": INK,
    "axes.titlelocation": "left",
    "axes.titlepad": 12,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "xtick.color": MUTED,
    "ytick.color": MUTED,
    "xtick.labelsize": 8,
    "ytick.labelsize": 8,
    "legend.frameon": False,
    "legend.fontsize": 8,
    "figure.facecolor": "white",
})

_THOUSANDS = FuncFormatter(lambda v, _: f"{v:,.0f}")


def _png(fig):
    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf


def _empty_chart(msg, figsize=(9, 2.2)):
    fig, ax = plt.subplots(figsize=figsize)
    ax.text(0.5, 0.5, msg, ha="center", va="center", fontsize=11, color=MUTED)
    ax.axis("off")
    return _png(fig)


def chart_sync_summary(summary):
    """3 panel kecil (small multiples): SAP vs Manual untuk jumlah eqp, total qty, jumlah transaksi."""
    fig, axes = plt.subplots(1, 3, figsize=(9.6, 2.9))
    for ax, r in zip(axes, _sync_rows(summary)):
        vals = [r["sap"], r["man"]]
        bars = ax.bar(["SAP", "Manual"], vals, color=[CAT_BLUE, CAT_ORANGE], width=0.56, zorder=2)
        top = max(vals) or 1
        ax.set_ylim(0, top * 1.22)
        for b, v in zip(bars, vals):
            ax.text(b.get_x() + b.get_width() / 2, v + top * 0.025, f"{v:,.0f}",
                    ha="center", va="bottom", fontsize=10, fontweight="bold", color=INK)
        ax.set_yticks([])
        ax.spines["left"].set_visible(False)
        ax.tick_params(axis="x", length=0, labelsize=9, colors=INK)
        ax.set_title(f"{r['label']} ({r['unit']})", pad=26, fontsize=10.5)
        badge = "SAMA" if r["same"] else f"SELISIH {r['diff']:+,.0f} {r['unit']}"
        ax.text(0.0, 1.03, badge, transform=ax.transAxes, va="bottom", ha="left",
                fontsize=7.8, fontweight="bold", color="white",
                bbox=dict(boxstyle="round,pad=0.32", fc=STATUS_GOOD if r["same"] else STATUS_CRITICAL, ec="none"))
    fig.subplots_adjust(wspace=0.32)
    return _png(fig)


def chart_status_bar(summary):
    """100%-stacked bar komposisi status equipment (panjang segmen > sudut donut)."""
    items = [("Match", summary["Match Sempurna"]), ("Mismatch", summary["Ada Selisih (Mismatch)"]),
             ("Hanya di Excel", summary["Hanya di Excel Manual"]), ("Hanya di SAP", summary["Hanya di SAP"])]
    total = sum(v for _, v in items)
    if total == 0:
        return _empty_chart("Belum ada data equipment")

    fig, ax = plt.subplots(figsize=(9.6, 1.5))
    left = 0
    for key, val in items:
        if val <= 0:
            continue
        ax.barh(0, val, left=left, color=STATUS_COLOR[key], height=0.55, edgecolor="white", linewidth=2)
        pct = val / total * 100
        if pct >= 8:
            ax.text(left + val / 2, 0, f"{val}  ({pct:.1f}%)", ha="center", va="center",
                    fontsize=9, fontweight="bold", color="white" if key != "Hanya di Excel" else INK)
        left += val
    ax.set_xlim(0, total)
    ax.axis("off")
    ax.set_title(f"Komposisi Status {total} Equipment", pad=8)
    present = [(k, v) for k, v in items if v > 0]
    handles = [plt.Rectangle((0, 0), 1, 1, color=STATUS_COLOR[k]) for k, _ in present]
    labels = [f"{STATUS_NICE[k]}: {v} ({v / total * 100:.1f}%)" for k, v in present]
    ax.legend(handles, labels, loc="upper center", bbox_to_anchor=(0.5, 0.02), ncol=4,
              handlelength=1.0, handleheight=1.0, columnspacing=1.6)
    return _png(fig)


def chart_parity(all_units):
    """Scatter paritas Qty SAP vs Manual per equipment. Titik di garis y=x berarti match."""
    if all_units is None or len(all_units) == 0:
        return _empty_chart("Belum ada data equipment", figsize=(6, 5))

    d = all_units.copy()
    d["x"] = d["Consume_Manual"].fillna(0)
    d["y"] = d["Consume_SAP"].fillna(0)
    lim = max(d["x"].max(), d["y"].max(), 1) * 1.07

    fig, ax = plt.subplots(figsize=(6.4, 5.6))
    ax.plot([0, lim], [0, lim], color=MUTED, lw=1, ls=(0, (4, 3)), zorder=1)
    ax.text(lim * 0.97, lim * 0.97, "SAP = Manual", rotation=45, ha="right", va="bottom",
            fontsize=8, color=MUTED, rotation_mode="anchor")

    for key in STATUS_KEYS:
        s = d[d["Status"] == key]
        if len(s) == 0:
            continue
        is_match = key == "Match"
        ax.scatter(s["x"], s["y"], s=30 if is_match else 70, marker="o" if is_match else "D",
                   color=STATUS_COLOR[key], alpha=0.7 if is_match else 0.95,
                   edgecolor="white", linewidth=0.6, zorder=3 if is_match else 4,
                   label=f"{STATUS_NICE[key]} ({len(s)})")

    issues = d[d["Status"] != "Match"].copy()
    issues["_abs"] = (issues["y"] - issues["x"]).abs()
    for _, r in issues.sort_values("_abs", ascending=False).head(8).iterrows():
        ax.annotate(str(r["Equipment"]), (r["x"], r["y"]), xytext=(7, 7), textcoords="offset points",
                    fontsize=7.8, color=INK, fontweight="bold",
                    arrowprops=dict(arrowstyle="-", color=MUTED, lw=0.6))

    ax.set_xlim(0, lim)
    ax.set_ylim(0, lim)
    ax.set_aspect("equal")
    ax.xaxis.set_major_formatter(_THOUSANDS)
    ax.yaxis.set_major_formatter(_THOUSANDS)
    ax.grid(color=GRID, lw=0.6)
    ax.set_axisbelow(True)
    ax.set_xlabel("Qty Consume Manual (L)")
    ax.set_ylabel("Qty Consume SAP (L)")
    ax.set_title("Paritas Qty per Equipment: SAP vs Manual")
    ax.legend(loc="upper left", markerscale=0.9, handletextpad=0.4)
    return _png(fig)


def chart_diff_per_equipment(all_units):
    """Lollipop selisih qty (SAP − Manual) untuk SETIAP equipment; garis datar di nol = match."""
    if all_units is None or len(all_units) == 0:
        return _empty_chart("Belum ada data equipment")

    d = all_units.copy()
    d["_eq"] = d["Equipment"].astype(str)
    d = d.sort_values("_eq").reset_index(drop=True)
    d["diff"] = d["Consume_SAP"].fillna(0) - d["Consume_Manual"].fillna(0)
    n = len(d)
    x = np.arange(n)
    colors = [STATUS_COLOR.get(s, MUTED) for s in d["Status"]]
    nonzero = d[(d["diff"].abs() > EPS) | (d["Status"] != "Match")]

    fig, ax = plt.subplots(figsize=(9.6, 3.0))
    ax.axhline(0, color=INK, lw=0.9, zorder=2)
    ax.vlines(x, 0, d["diff"], colors=colors, lw=1.6, zorder=3)
    ax.scatter(x, d["diff"], c=colors, s=13, zorder=4, linewidths=0)

    maxabs = float(d["diff"].abs().max())
    pad = maxabs * 1.7 if maxabs > 0 else 1
    ax.set_ylim(-pad, pad)
    ax.set_xlim(-1.5, n + 0.5)
    ax.set_xticks([])
    ax.spines["bottom"].set_visible(False)
    ax.yaxis.set_major_formatter(_THOUSANDS)
    ax.grid(axis="y", color=GRID, lw=0.6)
    ax.set_axisbelow(True)
    ax.set_xlabel(f"{n} equipment (diurutkan A–Z)")
    ax.set_ylabel("Selisih Qty (L)\nSAP − Manual")

    nonzero_idx = nonzero.assign(_abs=nonzero["diff"].abs()).sort_values("_abs", ascending=False).head(8)
    for i, r in nonzero_idx.iterrows():
        up = r["diff"] >= 0
        ax.annotate(f"{r['_eq']}\n{r['diff']:+,.0f} L", (i, r["diff"]), xytext=(0, 7 if up else -7),
                    textcoords="offset points", ha="center", va="bottom" if up else "top",
                    fontsize=7.5, fontweight="bold", color=STATUS_COLOR.get(r["Status"], INK))

    n_zero = int((d["diff"].abs() <= EPS).sum() - ((d["diff"].abs() <= EPS) & (d["Status"] != "Match")).sum())
    ax.set_title(f"Selisih Qty per Equipment — {n_zero} dari {n} unit tepat nol")

    present = [k for k in STATUS_KEYS if (d["Status"] == k).any()]
    handles = [Line2D([0], [0], marker="o", color="w", markerfacecolor=STATUS_COLOR[k], markersize=7) for k in present]
    ax.legend(handles, [STATUS_NICE[k] for k in present], loc="upper right", ncol=len(present),
              bbox_to_anchor=(1, 1.16), handletextpad=0.2, columnspacing=1.2)
    return _png(fig)


def chart_top_mismatch(mismatch, n=10):
    if len(mismatch) == 0:
        return _empty_chart("Tidak ada mismatch")
    top = mismatch.copy()
    top["_abs"] = top["Selisih_Consume"].abs()
    top = top.sort_values("_abs", ascending=False).head(n).sort_values("_abs")
    fig, ax = plt.subplots(figsize=(9.6, 0.42 * len(top) + 1.2))
    colors = [CAT_BLUE if v > 0 else STATUS_CRITICAL for v in top["Selisih_Consume"]]
    bars = ax.barh(top["Equipment"].astype(str), top["Selisih_Consume"], color=colors, height=0.6, zorder=2)
    ax.bar_label(bars, labels=[f"{v:+,.0f}" for v in top["Selisih_Consume"]], padding=4, fontsize=8, color=INK)
    ax.axvline(0, color=INK, lw=0.8)
    lim = top["_abs"].max() * 1.25 or 1
    ax.set_xlim(-lim if (top["Selisih_Consume"] < 0).any() else 0, lim if (top["Selisih_Consume"] > 0).any() else 0)
    ax.xaxis.set_major_formatter(_THOUSANDS)
    ax.grid(axis="x", color=GRID, lw=0.6)
    ax.set_axisbelow(True)
    ax.tick_params(axis="y", length=0, colors=INK)
    ax.set_xlabel("Selisih Qty (SAP − Manual, L)")
    ax.set_title(f"Top {len(top)} Equipment dengan Selisih Qty Terbesar")
    handles = [plt.Rectangle((0, 0), 1, 1, color=CAT_BLUE), plt.Rectangle((0, 0), 1, 1, color=STATUS_CRITICAL)]
    ax.legend(handles, ["SAP > Manual", "Manual > SAP"], loc="lower right")
    return _png(fig)


def chart_category_breakdown(mismatch):
    if len(mismatch) == 0 or "Kategori_Penyebab" not in mismatch.columns:
        return _empty_chart("Tidak ada data kategori")
    cc = mismatch["Kategori_Penyebab"].value_counts().sort_values()
    fig, ax = plt.subplots(figsize=(9.6, 0.45 * len(cc) + 1.1))
    bars = ax.barh(cc.index.astype(str), cc.values, color=NAVY, height=0.6, zorder=2)
    ax.bar_label(bars, labels=[f"{v} ({v / cc.sum() * 100:.0f}%)" for v in cc.values], padding=4, fontsize=8, color=INK)
    ax.set_xlim(0, cc.max() * 1.3)
    ax.set_xticks([])
    ax.spines["bottom"].set_visible(False)
    ax.tick_params(axis="y", length=0, colors=INK)
    ax.set_title("Kategori Penyebab Selisih")
    return _png(fig)


# ============================================================================
# EXCEL
# ============================================================================

def _fill(hex_color):
    c = hex_color.lstrip("#")
    return PatternFill(start_color=c, end_color=c, fill_type="solid")


def _font(color=INK, bold=False, size=10, italic=False):
    return Font(color=color.lstrip("#"), bold=bold, size=size, italic=italic)


_THIN = Side(style="thin", color=BORDER.lstrip("#"))
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_NUM = "#,##0"
_SIGNED = "+#,##0;-#,##0;0"
_PCT = "+0.00%;-0.00%;0.00%"


def _header_row(ws, row, ncols, start_col=1):
    for c in range(start_col, start_col + ncols):
        cell = ws.cell(row=row, column=c)
        cell.fill = _fill(NAVY)
        cell.font = _font("#FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BOX
    ws.row_dimensions[row].height = 30


def _write_summary_sheet(ws, summary, insights, generated, period_str=""):
    ws.sheet_view.showGridLines = False
    widths = {"A": 34, "B": 16, "C": 16, "D": 18, "E": 13, "F": 22}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    ws["A1"] = "Laporan Rekonsiliasi SAP vs Manual (Fuel)"
    ws["A1"].font = _font(NAVY, bold=True, size=16)
    if period_str:
        ws["A2"] = f"Periode Data: {period_str}   |   Dibuat otomatis: {generated}"
    else:
        ws["A2"] = f"Dibuat otomatis: {generated}"
    ws["A2"].font = _font(MUTED, size=9, italic=True)

    vtext, vbg, vfg = _verdict(summary)
    ws.merge_cells("A4:F4")
    ws["A4"] = vtext
    ws["A4"].fill = _fill(vbg)
    ws["A4"].font = _font(vfg, bold=True, size=12)
    ws["A4"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[4].height = 30

    # --- 1. Sinkronisasi summary
    ws["A6"] = "1. Sinkronisasi Summary SAP vs Manual"
    ws["A6"].font = _font(NAVY, bold=True, size=12)
    heads = ["Parameter", "SAP", "Manual", "Selisih (SAP − Manual)", "Selisih %", "Status"]
    for i, h in enumerate(heads, start=1):
        ws.cell(row=7, column=i, value=h)
    _header_row(ws, 7, len(heads))
    r = 8
    for row in _sync_rows(summary):
        vals = [f"{row['label']} ({row['unit']})", row["sap"], row["man"], row["diff"],
                (row["pct"] / 100) if row["pct"] is not None else None,
                "✔ SAMA" if row["same"] else "✘ BERBEDA"]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.border = _BOX
            cell.font = _font()
            cell.alignment = Alignment(horizontal="left" if c == 1 else "right", vertical="center")
        ws.cell(row=r, column=2).number_format = _NUM
        ws.cell(row=r, column=3).number_format = _NUM
        ws.cell(row=r, column=4).number_format = _SIGNED
        ws.cell(row=r, column=5).number_format = _PCT
        st = ws.cell(row=r, column=6)
        st.fill = _fill(STATUS_TINT["Match"] if row["same"] else STATUS_TINT["Mismatch"])
        st.font = _font(STATUS_GOOD if row["same"] else STATUS_CRITICAL, bold=True)
        st.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[r].height = 20
        r += 1

    # --- 2. Status per equipment
    r += 1
    ws.cell(row=r, column=1, value="2. Status Pencocokan per Equipment").font = _font(NAVY, bold=True, size=12)
    r += 1
    for i, h in enumerate(["Status", "Jumlah Equipment", "Persentase"], start=1):
        ws.cell(row=r, column=i, value=h)
    _header_row(ws, r, 3)
    r += 1
    total = summary["Total Equipment Dibandingkan"] or 1
    counts = {"Match": summary["Match Sempurna"], "Mismatch": summary["Ada Selisih (Mismatch)"],
              "Hanya di Excel": summary["Hanya di Excel Manual"], "Hanya di SAP": summary["Hanya di SAP"]}
    for k in STATUS_KEYS:
        cells = [ws.cell(row=r, column=1, value=f"{STATUS_SYMBOL[k]} {STATUS_NICE[k]}"),
                 ws.cell(row=r, column=2, value=counts[k]),
                 ws.cell(row=r, column=3, value=counts[k] / total)]
        for cell in cells:
            cell.border = _BOX
            cell.font = _font()
        cells[0].fill = _fill(STATUS_TINT[k])
        cells[0].font = _font(STATUS_COLOR[k] if k != "Hanya di Excel" else "#9A6B00", bold=True)
        cells[2].number_format = "0.0%"
        r += 1
    for c, v in enumerate(["Total", summary["Total Equipment Dibandingkan"], 1.0], start=1):
        cell = ws.cell(row=r, column=c, value=v)
        cell.font = _font(bold=True)
        cell.border = _BOX
        cell.fill = _fill("#F3F4F6")
    ws.cell(row=r, column=3).number_format = "0.0%"

    # --- 3. Analisis
    r += 2
    ws.cell(row=r, column=1, value="3. Analisis & Kesimpulan").font = _font(NAVY, bold=True, size=12)
    r += 1
    for i, txt in enumerate(insights, start=1):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        cell = ws.cell(row=r, column=1, value=f"{i}. {txt.replace('**', '')}")
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cell.font = _font(size=10)
        cell.fill = _fill("#F9FAFB")
        ws.row_dimensions[r].height = 15 * max(1, int(np.ceil(len(txt) / 110))) + 6
        r += 1

    # --- Metodologi
    r += 1
    ws.cell(row=r, column=1, value="Metodologi").font = _font(NAVY, bold=True, size=11)
    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    note = ws.cell(row=r, column=1, value=(
        "Kunci pencocokan = kode equipment. Per equipment, data SAP & Manual diagregasi (jumlah transaksi dan total qty). "
        "MATCH = jumlah transaksi DAN total qty sama persis (toleransi 0). Detail seluruh unit ada di sheet "
        "'Komparasi per Equipment'; grafik pembuktian di sheet 'Grafik'."))
    note.alignment = Alignment(wrap_text=True, vertical="top")
    note.font = _font(MUTED, size=9, italic=True)
    ws.row_dimensions[r].height = 42


def _write_comparison_sheet(ws, comp_cols, comp_status, generated, period_str=""):
    n = len(comp_status)
    ncol = len(comp_cols)
    idx = {c: i + 1 for i, c in enumerate(comp_cols)}
    last_col = get_column_letter(ncol)
    first, last = 4, 3 + n

    ws.sheet_view.showGridLines = False
    ws["A1"] = "Komparasi per Equipment — SAP vs Manual"
    ws["A1"].font = _font(NAVY, bold=True, size=14)
    p_info = f"Periode Data: {period_str} · " if period_str else ""
    ws["A2"] = (f"{p_info}Dibuat {generated} · Urutan: unit bermasalah di atas, lalu abjad · "
                f"Gunakan filter pada header untuk menyaring/mengurutkan.")
    ws["A2"].font = _font(MUTED, size=9, italic=True)
    _header_row(ws, 3, ncol)

    num_cols = {"Trx SAP": _NUM, "Trx Manual": _NUM, "Selisih Trx": _SIGNED, "Qty SAP (L)": _NUM,
                "Qty Manual (L)": _NUM, "Selisih Qty (L)": _SIGNED, "Selisih Qty (%)": _PCT}
    for i, status in enumerate(comp_status):
        r = first + i
        for c in range(1, ncol + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = _BOX
            cell.font = _font(size=9.5)
        for name, fmt in num_cols.items():
            ws.cell(row=r, column=idx[name]).number_format = fmt
        st = ws.cell(row=r, column=idx["Status Akhir"])
        st.fill = _fill(STATUS_TINT[status])
        st.font = _font(STATUS_COLOR[status] if status != "Hanya di Excel" else "#9A6B00", bold=True, size=9.5)
        st.alignment = Alignment(horizontal="center")
        if "Tech ID" in idx:
            ws.cell(row=r, column=idx["Tech ID"]).alignment = Alignment(horizontal="center")
        for name in ("Status Trx", "Status Qty"):
            if name in idx:
                cell = ws.cell(row=r, column=idx[name])
                cell.alignment = Alignment(horizontal="center")
                if cell.value == "Beda":
                    cell.font = _font(STATUS_CRITICAL, bold=True, size=9.5)
                elif cell.value == "Sama":
                    cell.font = _font(STATUS_GOOD, size=9.5)
        if status != "Match":
            for name in ("Selisih Trx", "Selisih Qty (L)"):
                if name in idx:
                    ws.cell(row=r, column=idx[name]).font = _font(STATUS_CRITICAL, bold=True, size=9.5)

    # Baris total dengan rumus (bisa diaudit di Excel)
    tr = last + 1
    ws.cell(row=tr, column=idx["Equipment"], value=f"TOTAL ({n} equipment)")
    for name in ("Trx SAP", "Trx Manual", "Selisih Trx", "Qty SAP (L)", "Qty Manual (L)", "Selisih Qty (L)"):
        if name in idx:
            col = get_column_letter(idx[name])
            ws.cell(row=tr, column=idx[name], value=f"=SUM({col}{first}:{col}{last})" if n else 0)
            ws.cell(row=tr, column=idx[name]).number_format = num_cols[name]
    for c in range(1, ncol + 1):
        cell = ws.cell(row=tr, column=c)
        cell.font = _font(bold=True)
        cell.fill = _fill("#E5E7EB")
        cell.border = _BOX

    widths = {"No": 6, "Equipment": 20, "Tech ID": 16, "Status Akhir": 18, "Trx SAP": 10, "Trx Manual": 11, "Selisih Trx": 11,
              "Qty SAP (L)": 13, "Qty Manual (L)": 14, "Selisih Qty (L)": 14, "Selisih Qty (%)": 14,
              "Status Trx": 11, "Status Qty": 11}
    for name, w in widths.items():
        if name in idx:
            ws.column_dimensions[get_column_letter(idx[name])].width = w
    ws.freeze_panes = "D4"
    ws.auto_filter.ref = f"A3:{last_col}{max(last, 3)}"


def _write_plain_sheet(ws, df, mismatch_mode=False):
    ncol = max(len(df.columns), 1)
    _header_row(ws, 1, ncol)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.border = _BOX
            if isinstance(cell.value, (int, float)):
                cell.number_format = _NUM
    if mismatch_mode and "Status_Adjustment" in df.columns:
        sidx = df.columns.get_loc("Status_Adjustment")
        fills = {"Sudah di-Adjust": STATUS_TINT["Match"], "Confirmed Difference - Accepted": STATUS_TINT["Mismatch"]}
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            f = _fill(fills.get(row[sidx].value, STATUS_TINT["Hanya di Excel"]))
            for cell in row:
                cell.fill = f
    for i, col in enumerate(df.columns, start=1):
        max_len = max([len(str(col))] + [len(str(v)) for v in df[col].tolist()])
        ws.column_dimensions[get_column_letter(i)].width = min(max_len + 3, 45)
    ws.freeze_panes = "A2"


def _xl_image(buf, width_px):
    img = XLImage(buf)
    ratio = img.height / img.width
    img.width = width_px
    img.height = int(width_px * ratio)
    return img


def to_excel_report(summary, matched, mismatch, only_excel, only_sap, all_units, period_str=""):
    buffer = BytesIO()
    insights = generate_insights(summary, matched, mismatch, only_excel, only_sap, all_units)
    generated = datetime.now().strftime("%d %B %Y, %H:%M")
    comp = build_comparison_table(all_units)
    comp_x = comp.drop(columns=["_status"]).copy()
    comp_x["Status Akhir"] = [f"{STATUS_SYMBOL[s]} {STATUS_LABEL[s]}" for s in comp["_status"]]

    charts = [
        ("Sinkronisasi Summary SAP vs Manual", chart_sync_summary(summary), 900),
        ("Komposisi Status Equipment", chart_status_bar(summary), 900),
    ]
    if len(mismatch):
        charts.append(("Top Selisih Qty", chart_top_mismatch(mismatch), 900))

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        wb = writer.book
        _write_summary_sheet(wb.create_sheet("Ringkasan"), summary, insights, generated, period_str=period_str)

        comp_x.to_excel(writer, sheet_name="Komparasi per Equipment", index=False, startrow=2)
        _write_comparison_sheet(wb["Komparasi per Equipment"], list(comp_x.columns), comp["_status"].tolist(), generated, period_str=period_str)

        wsg = wb.create_sheet("Grafik")
        wsg.sheet_view.showGridLines = False
        wsg["B1"] = "Grafik Pembuktian Rekonsiliasi"
        wsg["B1"].font = _font(NAVY, bold=True, size=14)
        row = 3
        for title, buf, wpx in charts:
            wsg.cell(row=row, column=2, value=title).font = _font(INK, bold=True, size=11)
            img = _xl_image(buf, wpx)
            wsg.add_image(img, f"B{row + 1}")
            row += int(img.height / 20) + 4

        for name, df in [("Mismatch", mismatch), ("Hanya di Manual", only_excel),
                         ("Hanya di SAP", only_sap), ("Matched", matched)]:
            df.to_excel(writer, sheet_name=name, index=False)
            _write_plain_sheet(wb[name], df, mismatch_mode=(name == "Mismatch"))

        if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
            wb.remove(wb["Sheet"])
        wb.active = 0

    buffer.seek(0)
    return buffer


# ============================================================================
# PDF
# ============================================================================

def _rl_img(buf, width):
    iw, ih = ImageReader(buf).getSize()
    buf.seek(0)
    return RLImage(buf, width=width, height=width * ih / iw)


def _md_to_rl(text):
    parts = escape(text).split("**")
    return "".join(f"<b>{p}</b>" if i % 2 else p for i, p in enumerate(parts))


def to_pdf_report(summary, matched, mismatch, only_excel, only_sap, all_units, period_str="", table_mode="Ringkas"):
    buffer = BytesIO()
    generated = datetime.now().strftime("%d %B %Y, %H:%M")
    page_w = A4[0] - 3 * cm
    doc = SimpleDocTemplate(buffer, pagesize=A4, topMargin=1.3 * cm, bottomMargin=1.3 * cm,
                            leftMargin=1.5 * cm, rightMargin=1.5 * cm,
                            title="Laporan Rekonsiliasi SAP vs Manual", author="Aplikasi Rekonsiliasi")

    ss = getSampleStyleSheet()
    title_st = ParagraphStyle("T", parent=ss["Title"], fontSize=17, leading=20, textColor=rl_colors.HexColor(NAVY),
                              alignment=0, spaceAfter=2)
    sub_st = ParagraphStyle("S", parent=ss["Normal"], fontSize=8.5, leading=11, textColor=rl_colors.HexColor(MUTED), spaceAfter=8)
    h2 = ParagraphStyle("H2", parent=ss["Heading2"], fontSize=11.5, leading=14, textColor=rl_colors.HexColor(NAVY),
                        spaceBefore=6, spaceAfter=4)
    body = ParagraphStyle("B", parent=ss["Normal"], fontSize=8.8, leading=12, textColor=rl_colors.HexColor(INK))
    cap = ParagraphStyle("C", parent=body, fontSize=8, leading=10.5, textColor=rl_colors.HexColor(MUTED),
                         spaceBefore=2, spaceAfter=6)
    cell_st = ParagraphStyle("Cell", parent=body, fontSize=7.4, leading=9)
    kpi_st = ParagraphStyle("K", parent=body, alignment=TA_CENTER, leading=16)

    p_header = f" · Periode: {period_str}" if period_str else ""

    def on_page(canvas, _doc):
        canvas.saveState()
        canvas.setStrokeColor(rl_colors.HexColor(BORDER))
        canvas.setLineWidth(0.5)
        canvas.line(1.5 * cm, 1.0 * cm, A4[0] - 1.5 * cm, 1.0 * cm)
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(rl_colors.HexColor(MUTED))
        canvas.drawString(1.5 * cm, 0.65 * cm, f"Rekonsiliasi SAP vs Manual (Fuel){p_header} · dibuat {generated}")
        canvas.drawRightString(A4[0] - 1.5 * cm, 0.65 * cm, f"Halaman {canvas.getPageNumber()}")
        canvas.restoreState()

    insights = generate_insights(summary, matched, mismatch, only_excel, only_sap, all_units)

    p_sub = f"Periode Data: <b>{escape(period_str)}</b> &nbsp;·&nbsp; " if period_str else ""
    story = [
        Paragraph("Laporan Rekonsiliasi SAP vs Manual (Fuel)", title_st),
        Paragraph(f"{p_sub}Evidence Rekonsiliasi Konsumsi BBM &nbsp;·&nbsp; Dibuat otomatis {generated}", sub_st),
    ]

    # --- Banner kesimpulan
    vtext, vbg, vfg = _verdict(summary)
    banner = Table([[Paragraph(f'<font color="{vfg}" size="10.5"><b>{escape(vtext)}</b></font>', body)]],
                   colWidths=[page_w])
    banner.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), rl_colors.HexColor(vbg)),
        ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
    ]))
    story += [banner, Spacer(1, 6)]

    # --- KPI cards (Halaman 1)
    kpis = [("Total Equipment", summary["Total Equipment Dibandingkan"], NAVY),
            ("Match Sempurna", summary["Match Sempurna"], STATUS_GOOD),
            ("Mismatch", summary["Ada Selisih (Mismatch)"], STATUS_CRITICAL),
            ("Hanya di Manual", summary["Hanya di Excel Manual"], "#C48A00"),
            ("Hanya di SAP", summary["Hanya di SAP"], STATUS_SERIOUS)]
    kpi_cells = [Paragraph(f'<font size="15" color="{c}"><b>{v:,}</b></font><br/>'
                           f'<font size="7.2" color="{MUTED}">{escape(lbl)}</font>', kpi_st) for lbl, v, c in kpis]
    kpi_tbl = Table([kpi_cells], colWidths=[page_w / 5] * 5)
    kpi_tbl.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.5, rl_colors.HexColor(BORDER)),
        ("LINEBEFORE", (1, 0), (-1, -1), 0.5, rl_colors.HexColor(BORDER)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story += [kpi_tbl, Spacer(1, 6)]

    # --- 1. Sinkronisasi summary (Halaman 1)
    story.append(Paragraph("1. Sinkronisasi Agregat Summary SAP vs Manual", h2))
    sync = _sync_rows(summary)
    rows = [["Parameter", "SAP", "Manual", "Selisih (SAP − Manual)", "Selisih %", "Status"]]
    for r in sync:
        rows.append([f"{r['label']} ({r['unit']})", f"{r['sap']:,.0f}", f"{r['man']:,.0f}", f"{r['diff']:+,.0f}",
                     f"{r['pct']:+.2f}%" if r["pct"] is not None else "-", "SAMA" if r["same"] else "BERBEDA"])
    sync_tbl = Table(rows, colWidths=[4.4 * cm, 2.6 * cm, 2.6 * cm, 3.6 * cm, 2.2 * cm, 2.6 * cm])
    st_cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor(NAVY)),
        ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8.2),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"), ("ALIGN", (-1, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LINEBELOW", (0, 1), (-1, -1), 0.4, rl_colors.HexColor(GRID)),
        ("TOPPADDING", (0, 0), (-1, -1), 4.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
    ]
    for i, r in enumerate(sync, start=1):
        key = "Match" if r["same"] else "Mismatch"
        st_cmds += [("BACKGROUND", (-1, i), (-1, i), rl_colors.HexColor(STATUS_TINT[key])),
                    ("TEXTCOLOR", (-1, i), (-1, i), rl_colors.HexColor(STATUS_COLOR[key])),
                    ("FONTNAME", (-1, i), (-1, i), "Helvetica-Bold")]
        if not r["same"]:
            st_cmds.append(("TEXTCOLOR", (3, i), (3, i), rl_colors.HexColor(STATUS_CRITICAL)))
    sync_tbl.setStyle(TableStyle(st_cmds))
    story += [sync_tbl, Spacer(1, 6)]

    # --- 2. Temuan Utama & Rekomendasi (Halaman 1)
    story.append(Paragraph("2. Temuan Utama &amp; Rekomendasi Tindak Lanjut", h2))
    story.append(ListFlowable(
        [ListItem(Paragraph(_md_to_rl(t), body), leftIndent=12, value=i) for i, t in enumerate(insights, start=1)],
        bulletType="1", bulletFontSize=8, bulletColor=rl_colors.HexColor(NAVY), leftIndent=14, spaceBefore=2,
    ))

    # Halaman Pertama selesai! Memastikan KPI dan Temuan Utama tampil di Halaman 1.
    story.append(PageBreak())

    # --- HALAMAN 2: VISUALISASI & RINGKASAN 146 UNIT ---
    story.append(Paragraph("3. Komposisi Status Equipment", h2))
    story.append(_rl_img(chart_status_bar(summary), page_w))
    story.append(Spacer(1, 6))

    tot_eq = len(all_units)
    story.append(Paragraph(f"4. Ringkasan Verifikasi Equipment ({tot_eq} Unit)", h2))
    story.append(Paragraph(
        "Rekapitulasi seluruh unit equipment yang dibandingkan berdasarkan status pencocokan kuantitas dan transaksi:", cap
    ))

    # 4A. Rekapitulasi Table
    rekap_rows = [["Status Equipment", "Jumlah Unit", "% Total", "Qty SAP (L)", "Qty Manual (L)", "Selisih Qty (L)", "Selisih Trx", "Status Agregat"]]
    for key in STATUS_KEYS:
        subset = all_units[all_units["Status"] == key]
        n = len(subset)
        if n == 0:
            continue
        pct = (n / tot_eq * 100) if tot_eq else 0.0
        q_s = subset["Consume_SAP"].fillna(0).sum()
        q_m = subset["Consume_Manual"].fillna(0).sum()
        t_s = subset["Jumlah_Transaksi_SAP"].fillna(0).sum()
        t_m = subset["Jumlah_Transaksi_Manual"].fillna(0).sum()
        diff_q = q_s - q_m
        diff_t = t_s - t_m
        st_agr = "Lolos Agregat" if key == "Match" else ("Selisih" if key == "Mismatch" else "Hanya 1 Sumber")
        rekap_rows.append([
            f"{STATUS_SYMBOL[key]} {STATUS_NICE[key]}",
            f"{n:,} unit",
            f"{pct:.1f}%",
            f"{q_s:,.0f}",
            f"{q_m:,.0f}",
            f"{diff_q:+,.0f}" if diff_q != 0 else "0",
            f"{int(diff_t):+d}" if int(diff_t) != 0 else "0",
            st_agr
        ])
    # Total row
    tot_qs = all_units["Consume_SAP"].fillna(0).sum()
    tot_qm = all_units["Consume_Manual"].fillna(0).sum()
    tot_ts = all_units["Jumlah_Transaksi_SAP"].fillna(0).sum()
    tot_tm = all_units["Jumlah_Transaksi_Manual"].fillna(0).sum()
    rekap_rows.append([
        "TOTAL",
        f"{tot_eq:,} unit",
        "100.0%",
        f"{tot_qs:,.0f}",
        f"{tot_qm:,.0f}",
        f"{tot_qs - tot_qm:+,.0f}" if (tot_qs - tot_qm) != 0 else "0",
        f"{int(tot_ts - tot_tm):+d}" if int(tot_ts - tot_tm) != 0 else "0",
        "Verifikasi Diperlukan"
    ])

    rekap_tbl = Table(rekap_rows, colWidths=[3.2 * cm, 2.0 * cm, 1.6 * cm, 2.4 * cm, 2.4 * cm, 2.4 * cm, 1.8 * cm, 2.2 * cm])
    rekap_cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor(NAVY)),
        ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7.6),
        ("ALIGN", (1, 0), (6, -1), "RIGHT"),
        ("ALIGN", (0, 0), (0, -1), "LEFT"),
        ("ALIGN", (-1, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LINEBELOW", (0, 1), (-1, -1), 0.3, rl_colors.HexColor(GRID)),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ("BACKGROUND", (0, -1), (-1, -1), rl_colors.HexColor("#E5E7EB")),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
    ]
    for i in range(1, len(rekap_rows) - 1):
        for k in STATUS_KEYS:
            if STATUS_NICE[k] in rekap_rows[i][0]:
                rekap_cmds.append(("BACKGROUND", (0, i), (0, i), rl_colors.HexColor(STATUS_TINT[k])))
                rekap_cmds.append(("TEXTCOLOR", (0, i), (0, i), rl_colors.HexColor(STATUS_COLOR[k] if k != "Hanya di Excel" else "#9A6B00")))
                rekap_cmds.append(("FONTNAME", (0, i), (0, i), "Helvetica-Bold"))
    rekap_tbl.setStyle(TableStyle(rekap_cmds))
    story += [rekap_tbl, Spacer(1, 6)]

    # 4B. Exception Table (Unit yang bermasalah / hanya satu sumber)
    exceptions = all_units[all_units["Status"] != "Match"].copy()
    if len(exceptions) > 0:
        story.append(Paragraph(f"<b>Daftar Unit Perhatian Khusus / Exception ({len(exceptions)} unit):</b>",
                               ParagraphStyle("SubH", parent=body, fontSize=8.5, spaceBefore=4, spaceAfter=2)))
        exc_rows = [["No", "Equipment", "Tech ID", "Status", "Trx SAP", "Trx Manual", "Qty SAP (L)", "Qty Manual (L)", "Selisih Qty (L)", "Catatan / Tindak Lanjut"]]
        for idx, (_, r) in enumerate(exceptions.iterrows(), start=1):
            qs = f"{r['Consume_SAP']:,.0f}" if pd.notna(r['Consume_SAP']) else "-"
            qm = f"{r['Consume_Manual']:,.0f}" if pd.notna(r['Consume_Manual']) else "-"
            ts = f"{int(r['Jumlah_Transaksi_SAP'])}" if pd.notna(r['Jumlah_Transaksi_SAP']) else "-"
            tm = f"{int(r['Jumlah_Transaksi_Manual'])}" if pd.notna(r['Jumlah_Transaksi_Manual']) else "-"
            diff_q = f"{r['Selisih_Consume']:+,.0f}" if pd.notna(r['Selisih_Consume']) else "-"
            status_k = r["Status"]
            catatan = ("Belum terinput di SAP" if status_k == "Hanya di Excel"
                       else ("Belum tercatat di Manual" if status_k == "Hanya di SAP"
                             else str(r.get("Kategori_Penyebab", "Mismatch Qty/Trx"))))
            exc_rows.append([
                str(idx),
                Paragraph(escape(str(r["Equipment"])), cell_st),
                Paragraph(escape(str(r.get("Tech_ID", "-"))), cell_st),
                STATUS_NICE.get(status_k, status_k),
                ts, tm, qs, qm, diff_q,
                Paragraph(escape(catatan), cell_st)
            ])
        exc_tbl = Table(exc_rows, colWidths=[0.8 * cm, 2.5 * cm, 2.2 * cm, 2.4 * cm, 1.4 * cm, 1.6 * cm, 1.9 * cm, 1.9 * cm, 1.8 * cm, 1.5 * cm])
        exc_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor(NAVY)),
            ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 7.2),
            ("ALIGN", (0, 0), (0, -1), "CENTER"),
            ("ALIGN", (3, 0), (3, -1), "CENTER"),
            ("ALIGN", (4, 0), (8, -1), "RIGHT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LINEBELOW", (0, 1), (-1, -1), 0.3, rl_colors.HexColor(GRID)),
            ("TOPPADDING", (0, 0), (-1, -1), 2.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
            ("BACKGROUND", (0, 1), (-1, -1), rl_colors.HexColor(STATUS_TINT["Hanya di Excel"])),
        ]))
        story += [exc_tbl, Spacer(1, 6)]
    else:
        ok_tbl = Table([[Paragraph(
            "✔ <b>Seluruh equipment match 100% identik</b> pada level transaksi dan kuantitas. Tidak ditemukan unit berselisih atau unit yang hanya tercatat di satu sumber data.",
            cell_st
        )]], colWidths=[page_w])
        ok_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), rl_colors.HexColor(STATUS_TINT["Match"])),
            ("TEXTCOLOR", (0, 0), (-1, -1), rl_colors.HexColor(STATUS_GOOD)),
            ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ]))
        story += [ok_tbl, Spacer(1, 6)]

    # 4C. Top 10 Matched Equipment (Audit Sample)
    matched_df = all_units[all_units["Status"] == "Match"].copy()
    if len(matched_df) > 0:
        story.append(Paragraph("<b>Sampel Audit: Top 10 Unit Konsumsi Terbesar (Status MATCH):</b>",
                               ParagraphStyle("SubH", parent=body, fontSize=8.5, spaceBefore=4, spaceAfter=2)))
        top10 = matched_df.sort_values("Consume_SAP", ascending=False).head(10)
        top_rows = [["No", "Equipment", "Tech ID", "Status", "Trx SAP", "Trx Manual", "Qty SAP (L)", "Qty Manual (L)", "Selisih Qty"]]
        for idx, (_, r) in enumerate(top10.iterrows(), start=1):
            top_rows.append([
                str(idx),
                Paragraph(escape(str(r["Equipment"])), cell_st),
                Paragraph(escape(str(r.get("Tech_ID", "-"))), cell_st),
                "MATCH",
                f"{int(r['Jumlah_Transaksi_SAP'])}",
                f"{int(r['Jumlah_Transaksi_Manual'])}",
                f"{r['Consume_SAP']:,.0f}",
                f"{r['Consume_Manual']:,.0f}",
                "0"
            ])
        top_tbl = Table(top_rows, colWidths=[0.8 * cm, 2.7 * cm, 2.5 * cm, 2.2 * cm, 2.0 * cm, 2.0 * cm, 2.5 * cm, 2.5 * cm, 1.8 * cm])
        top_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor(NAVY)),
            ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 7.2),
            ("ALIGN", (0, 0), (0, -1), "CENTER"),
            ("ALIGN", (3, 0), (3, -1), "CENTER"),
            ("ALIGN", (4, 0), (-1, -1), "RIGHT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LINEBELOW", (0, 1), (-1, -1), 0.3, rl_colors.HexColor(GRID)),
            ("TOPPADDING", (0, 0), (-1, -1), 2.2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.2),
            ("TEXTCOLOR", (3, 1), (3, -1), rl_colors.HexColor(STATUS_GOOD)),
            ("FONTNAME", (3, 1), (3, -1), "Helvetica-Bold"),
        ]))
        story += [top_tbl, Spacer(1, 6)]

    # Audit Note Box
    note_tbl = Table([[Paragraph(
        "<b>Catatan Audit Trail:</b> Ringkasan di atas mewakili verifikasi rekonsiliasi level agregat. "
        "Lolos rekonsiliasi agregat belum tentu menjamin data benar secara operasional di lapangan; verifikasi lanjutan tetap diperlukan. "
        f"Rincian lengkap {tot_eq} equipment baris-demi-baris dengan formula dinamis tersedia pada file lampiran Excel (.xlsx) di sheet \"Komparasi per Equipment\".",
        ParagraphStyle("Note", parent=body, fontSize=7.5, leading=10, textColor=rl_colors.HexColor(MUTED))
    )]], colWidths=[page_w])
    note_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), rl_colors.HexColor("#F9FAFB")),
        ("BOX", (0, 0), (-1, -1), 0.5, rl_colors.HexColor(BORDER)),
        ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8),
    ]))
    story.append(note_tbl)

    # --- 5. Detail selisih (jika ada mismatch banyak)
    if len(mismatch) > 0 and len(mismatch) > 5:
        story.append(PageBreak())
        story.append(Paragraph("5. Detail Selisih &amp; Breakdown Penyebab", h2))
        story.append(_rl_img(chart_top_mismatch(mismatch), page_w))
        if "Kategori_Penyebab" in mismatch.columns:
            story += [Spacer(1, 6), _rl_img(chart_category_breakdown(mismatch), page_w)]
        top = mismatch.copy()
        top["_abs"] = top["Selisih_Consume"].abs()
        top = top.sort_values("_abs", ascending=False).head(15)
        d_rows = [["Equipment", "Qty SAP", "Qty Manual", "Selisih", "Kategori Penyebab", "Status Adjustment"]]
        for _, r in top.iterrows():
            d_rows.append([Paragraph(escape(str(r["Equipment"])), cell_st), f"{r['Consume_SAP']:,.0f}",
                           f"{r['Consume_Manual']:,.0f}", f"{r['Selisih_Consume']:+,.0f}",
                           Paragraph(escape(str(r.get("Kategori_Penyebab", "-"))), cell_st),
                           Paragraph(escape(str(r.get("Status_Adjustment", "-"))), cell_st)])
        d_tbl = Table(d_rows, colWidths=[3.2 * cm, 2.0 * cm, 2.0 * cm, 1.8 * cm, 5.2 * cm, 3.8 * cm], repeatRows=1)
        d_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor(NAVY)),
            ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 7.8),
            ("ALIGN", (1, 0), (3, -1), "RIGHT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LINEBELOW", (0, 1), (-1, -1), 0.3, rl_colors.HexColor(GRID)),
            ("TEXTCOLOR", (3, 1), (3, -1), rl_colors.HexColor(STATUS_CRITICAL)),
        ]))
        story += [Spacer(1, 8), Paragraph("Top 15 selisih terbesar beserta status tindak lanjut:", cap), d_tbl]

    # --- Mode Lengkap (Lampiran Cetak Semua Unit jika diminta)
    if table_mode == "Lengkap":
        story.append(PageBreak())
        story.append(Paragraph(f"Lampiran: Verifikasi Lengkap Seluruh Equipment ({tot_eq} Unit)", h2))
        story.append(Paragraph(
            "Daftar lengkap seluruh unit equipment. Catatan: Unit bermasalah ditampilkan paling atas, sisanya urut abjad.", cap
        ))
        comp = build_comparison_table(all_units)
        def _n(v, signed=False):
            if pd.isna(v):
                return "-"
            return f"{v:+,.0f}" if signed else f"{v:,.0f}"

        t_rows = [["No", "Equipment", "Tech ID", "Status", "Trx SAP", "Trx Manual", "Qty SAP (L)", "Qty Manual (L)", "Selisih Qty"]]
        for _, r in comp.iterrows():
            t_rows.append([str(r["No"]),
                           Paragraph(escape(str(r["Equipment"])), cell_st),
                           Paragraph(escape(str(r.get("Tech ID", "-"))), cell_st),
                           r["Status Akhir"],
                           _n(r["Trx SAP"]), _n(r["Trx Manual"]), _n(r["Qty SAP (L)"]), _n(r["Qty Manual (L)"]),
                           _n(r["Selisih Qty (L)"], signed=True)])
        t_rows.append(["", Paragraph(f"<b>TOTAL ({len(comp)} unit)</b>", cell_st), "", "",
                       _n(comp["Trx SAP"].sum()), _n(comp["Trx Manual"].sum()),
                       _n(comp["Qty SAP (L)"].sum()), _n(comp["Qty Manual (L)"].sum()),
                       _n(comp["Selisih Qty (L)"].sum(), signed=True)])
        eq_tbl = Table(t_rows, colWidths=[0.9 * cm, 3.1 * cm, 2.5 * cm, 2.3 * cm, 1.5 * cm, 1.7 * cm, 2.1 * cm, 2.2 * cm, 1.7 * cm],
                       repeatRows=1)
        cmds = [
            ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor(NAVY)),
            ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 7.4),
            ("ALIGN", (4, 0), (-1, -1), "RIGHT"),
            ("ALIGN", (3, 0), (3, -1), "CENTER"),
            ("ALIGN", (2, 0), (2, -1), "CENTER"),
            ("ALIGN", (0, 0), (0, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LINEBELOW", (0, 1), (-1, -1), 0.3, rl_colors.HexColor(GRID)),
            ("TOPPADDING", (0, 0), (-1, -1), 2.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
            ("BACKGROUND", (0, -1), (-1, -1), rl_colors.HexColor("#E5E7EB")),
            ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ]
        for i, s in enumerate(comp["_status"].tolist(), start=1):
            cmds += [("BACKGROUND", (3, i), (3, i), rl_colors.HexColor(STATUS_TINT[s])),
                     ("TEXTCOLOR", (3, i), (3, i), rl_colors.HexColor(STATUS_COLOR[s] if s != "Hanya di Excel" else "#9A6B00")),
                     ("FONTNAME", (3, i), (3, i), "Helvetica-Bold")]
            if s != "Match":
                cmds += [("BACKGROUND", (0, i), (2, i), rl_colors.HexColor(STATUS_TINT[s])),
                         ("BACKGROUND", (4, i), (-1, i), rl_colors.HexColor(STATUS_TINT[s])),
                         ("TEXTCOLOR", (-1, i), (-1, i), rl_colors.HexColor(STATUS_CRITICAL)),
                         ("FONTNAME", (-1, i), (-1, i), "Helvetica-Bold")]
        eq_tbl.setStyle(TableStyle(cmds))
        story.append(eq_tbl)

    doc.build(story, onFirstPage=on_page, onLaterPages=on_page)
    buffer.seek(0)
    return buffer
