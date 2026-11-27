"""
Sky1MAS Converter
Upload data posisi kapal -> centang Departure & Arrival -> salin hasil ke Excel.
Dipanggil dari app.py lewat sky1mas_converter.render() (sama seperti modul lain).
Semua key widget diawali "sky_" supaya tidak bentrok dengan tab lain.
"""
import hashlib
from io import BytesIO, StringIO

import numpy as np
import pandas as pd
import streamlit as st

TIME_FMT = "%d/%m/%Y %H:%M:%S"
REQUIRED_COLS = ["Event Time", "Latitude", "Longitude", "Speed"]


# ----------------------------------------------------------------------------
# LOGIKA PERHITUNGAN
# ----------------------------------------------------------------------------
def read_upload(file_bytes: bytes, filename: str) -> pd.DataFrame:
    """Baca xls/xlsx/csv. File .xls dari web sering ternyata HTML, jadi isinya dicek dulu."""
    head = file_bytes[:2000].lstrip().lower()
    name = filename.lower()
    if head.startswith(b"<html") or head.startswith(b"<!doctype") or b"<table" in head:
        df = pd.read_html(StringIO(file_bytes.decode("utf-8", errors="ignore")))[0]
    elif name.endswith(".csv"):
        df = pd.read_csv(BytesIO(file_bytes))
    elif name.endswith(".xlsx"):
        df = pd.read_excel(BytesIO(file_bytes), engine="openpyxl")
    else:  # .xls biner asli
        df = pd.read_excel(BytesIO(file_bytes), engine="xlrd")
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        raise ValueError(f"Kolom tidak ditemukan: {', '.join(missing)}")
    return df


def convert_event_time(series: pd.Series) -> pd.Series:
    """'27.11.2026 00:38:47' -> waktu (tampil 27/11/2026 00:38:47)."""
    if pd.api.types.is_datetime64_any_dtype(series):
        return series
    s = series.astype(str).str.strip().str.replace(".", "/", regex=False)
    out = pd.to_datetime(s, format=TIME_FMT, errors="coerce")
    if out.isna().any():
        out = pd.to_datetime(s, dayfirst=True, errors="coerce")
    if out.isna().any():
        raise ValueError(f"Event Time tidak bisa dibaca, contoh: {series[out.isna()].head(3).tolist()}")
    return out


def add_distance(df: pd.DataFrame) -> pd.DataFrame:
    """SQRT(((E4-E3)*60)^2+(((F4-F3)*60)*COS(RADIANS(ABS((E4+E3)/2))))^2) per baris, hasil NM."""
    lat, lon = df["Latitude"], df["Longitude"]
    dlat = (lat - lat.shift()) * 60
    dlon = (lon - lon.shift()) * 60 * np.cos(np.radians(((lat + lat.shift()) / 2).abs()))
    df = df.copy()
    df["Distance (NM)"] = np.sqrt(dlat**2 + dlon**2).fillna(0.0)
    return df


def prepare(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["Event Time"] = convert_event_time(df["Event Time"])
    for c in ["Latitude", "Longitude", "Speed"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df = df.dropna(subset=["Event Time", "Latitude", "Longitude", "Speed"])
    df = df.sort_values("Event Time").reset_index(drop=True)
    return add_distance(df)


def default_departure(df: pd.DataFrame) -> int:
    moving = df.index[df["Speed"] > 0]
    return int(moving[0]) if len(moving) else 0


def compute_result(df: pd.DataFrame, dep: int, arr: int, comma: bool = False) -> list:
    """Urutan: average speed, total distance, kosong, arrival, departure, kosong, kosong, sailing time (hari)."""
    seg = df.iloc[dep : arr + 1].copy()
    seg.iloc[0, seg.columns.get_loc("Distance (NM)")] = 0.0  # jarak dihitung mulai dari departure
    avg = seg["Speed"].mean()
    total = seg["Distance (NM)"].sum()
    days = (seg["Event Time"].iloc[-1] - seg["Event Time"].iloc[0]).total_seconds() / 86400
    return [
        fmt_num(avg, comma), fmt_num(total, comma), "",
        seg["Event Time"].iloc[-1].strftime(TIME_FMT),
        seg["Event Time"].iloc[0].strftime(TIME_FMT),
        "", "", fmt_num(days, comma),
    ]


def fmt_num(x: float, comma: bool = False) -> str:
    """Angka apa adanya (tanpa pembulatan); hanya membuang noise floating point di digit ke-16."""
    s = format(float(x), ".15g")
    return s.replace(".", ",") if comma else s


# ----------------------------------------------------------------------------
# PILIHAN BARIS (centang Departure -> centang Arrival -> baris di antaranya ikut)
# ----------------------------------------------------------------------------
def _sync(n: int):
    dep, arr = st.session_state["sky_sel"]
    last = arr if arr is not None else dep
    for j in range(n):
        st.session_state[f"sky_cb_{j}"] = dep is not None and dep <= j <= last


def _on_click(i: int, n: int):
    ss = st.session_state
    dep, arr = ss["sky_sel"]
    if not ss[f"sky_cb_{i}"]:          # centang dilepas -> hapus pilihan
        dep, arr = None, None
    elif dep is None or arr is not None:  # mulai pilihan baru
        dep, arr = i, None
    elif i > dep:
        arr = i
    else:                               # baris lebih awal dari Departure -> tukar
        dep, arr = i, dep
    ss["sky_sel"] = (dep, arr)
    _sync(n)


def _clear(n: int):
    st.session_state["sky_sel"] = (None, None)
    _sync(n)


# ----------------------------------------------------------------------------
# UI
# ----------------------------------------------------------------------------
def render():
    """Dipanggil dari app.py di dalam tab Sky1MAS Converter."""
    ss = st.session_state
    st.header("**Sky1MAS Converter**")
    st.caption("Upload data posisi kapal, centang baris Departure dan Arrival, lalu salin hasilnya ke Excel.")

    uploaded = st.file_uploader("Upload file (.xls, .xlsx, .csv)", type=["xls", "xlsx", "csv"], key="sky_file")
    if uploaded is None:
        st.info("Kolom yang dibutuhkan: Event Time, Latitude, Longitude, Speed.")
        return  # jangan pakai st.stop() di sini, nanti tab lain ikut berhenti

    data = uploaded.getvalue()
    ship = None
    try:
        raw = read_upload(data, uploaded.name)
        if "Ship Name" in raw.columns and raw["Ship Name"].nunique() > 1:
            ship = st.selectbox("Pilih kapal", sorted(raw["Ship Name"].dropna().unique()), key="sky_ship")
            raw = raw[raw["Ship Name"] == ship]
        df = prepare(raw)
    except Exception as e:  # noqa: BLE001
        st.error(f"Gagal membaca file: {e}")
        return
    n = len(df)
    if n < 2:
        st.warning("Data kurang dari 2 baris.")
        return

    # file / kapal baru -> pilihan default: baris pertama Speed > 0 sampai baris terakhir
    sig = f"{hashlib.md5(data).hexdigest()}_{ship}"
    if ss.get("sky_sig") != sig:
        ss["sky_sig"] = sig
        ss["sky_sel"] = (min(default_departure(df), n - 2), n - 1)
        _sync(n)
    dep, arr = ss["sky_sel"]
    last = arr if arr is not None else dep

    st.subheader("Pilih Departure dan Arrival")
    if arr is not None:
        st.caption("Baris tercentang dipakai untuk perhitungan. Klik centang lagi untuk memulai pilihan baru.")
    elif dep is not None:
        st.caption(f"Departure: baris {dep + 1}. Sekarang centang baris Arrival.")
    else:
        st.caption("Centang baris Departure, lalu baris Arrival. Baris di antaranya ikut tercentang.")
    st.button("Hapus pilihan", key="sky_reset", on_click=_clear, args=(n,))
    st.caption("Urutan kolom: No · Event Time · Latitude · Longitude · Speed · Peran · Distance (NM)")

    times = df["Event Time"].dt.strftime(TIME_FMT)
    with st.container(height=360):
        for i in range(n):
            on = dep is not None and dep <= i <= last
            parts = [f"**{i + 1}**", times[i], str(df["Latitude"][i]), str(df["Longitude"][i]), str(df["Speed"][i])]
            if i == dep:
                parts.append("**Departure**")
            elif i == arr:
                parts.append("**Arrival**")
            if on and arr is not None:
                parts.append(fmt_num(0.0 if i == dep else df["Distance (NM)"][i]))
            st.checkbox(" · ".join(parts), key=f"sky_cb_{i}", on_change=_on_click, args=(i, n))

    if arr is None:
        return

    if dep > 0 and df["Speed"][dep - 1] == 0 and df["Speed"][dep] > 0:
        st.info("Jarak dihitung mulai dari baris Departure. Kalau kapal sebenarnya berangkat sebelum baris ini, "
                "pilih baris sebelumnya (kapal masih diam).")

    st.subheader("Hasil")
    comma = st.checkbox("Desimal pakai koma (Excel Indonesia)", key="sky_comma")
    vals = compute_result(df, dep, arr, comma)
    labels = ["Average speed", "Total distance", " ", "Arrival time", "Departure time", "  ", "   ", "Sailing time (hari)"]
    st.dataframe(pd.DataFrame([vals], columns=labels), hide_index=True)
    st.caption("Klik ikon salin di pojok kanan atas kotak, lalu tempel ke Excel (Ctrl+V). "
               "Yang tersalin hanya barisan nilai, tanpa judul kolom.")
    st.code("\t".join(vals), language=None)
