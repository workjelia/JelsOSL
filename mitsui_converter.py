"""
Mitsui Converter
Upload vessel report Mitsui -> centang Departure & Arrival -> salin hasil ke Excel.
Beda dengan Sky1MAS: jarak tidak dihitung dari lat/long, tapi memakai kolom
"Distance Moving (NM)" yang sudah ada di file, lalu dijumlahkan.
Dipanggil dari app.py lewat mitsui_converter.render().
Semua key widget diawali "mit_" supaya tidak bentrok dengan tab lain.
"""
import hashlib
import re
import struct
from io import BytesIO, StringIO

import pandas as pd
import streamlit as st

TIME_FMT = "%d/%m/%Y %H:%M:%S"
MOVING_KN = 1.0  # baris dianggap "berlayar" kalau Speed >= 1 knot (Speed 0.1-0.2 itu cuma drift/noise GPS)
OLE_SIG = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


# ----------------------------------------------------------------------------
# BACA FILE
# ----------------------------------------------------------------------------
def _decode(raw: bytes) -> str:
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("cp1252", errors="replace")


def _rk(v: int) -> float:
    if v & 2:
        x = float(struct.unpack("<i", struct.pack("<I", v))[0] >> 2)
    else:
        x = struct.unpack("<d", struct.pack("<Q", (v & 0xFFFFFFFC) << 32))[0]
    return x / 100 if v & 1 else x


def read_raw_biff(b: bytes) -> pd.DataFrame:
    """Pembaca sederhana untuk .xls 'mentah' (tanpa kontainer OLE) yang dihasilkan aplikasi Mitsui.
    Mendukung teks (LABEL), angka (NUMBER) dan RK. Xlrd tidak dipakai karena versi header file ini tidak standar."""
    cells, pos = {}, 0
    while pos + 4 <= len(b):
        op, ln = struct.unpack_from("<HH", b, pos)
        d = b[pos + 4 : pos + 4 + ln]
        pos += 4 + ln
        if op == 0x0204 and len(d) >= 8:  # LABEL
            r, c = struct.unpack_from("<HH", d, 0)
            n = struct.unpack_from("<H", d, 6)[0]
            cells[(r, c)] = _decode(d[8 : 8 + n])
        elif op == 0x0203 and len(d) >= 14:  # NUMBER
            r, c = struct.unpack_from("<HH", d, 0)
            cells[(r, c)] = struct.unpack_from("<d", d, 6)[0]
        elif op == 0x027E and len(d) >= 10:  # RK
            r, c = struct.unpack_from("<HH", d, 0)
            cells[(r, c)] = _rk(struct.unpack_from("<I", d, 6)[0])
    if not cells:
        raise ValueError("Isi file .xls tidak bisa dibaca. Coba buka di Excel lalu Save As .xlsx.")
    nr, nc = max(r for r, _ in cells) + 1, max(c for _, c in cells) + 1
    grid = [[cells.get((r, c)) for c in range(nc)] for r in range(nr)]
    return pd.DataFrame(grid, dtype=object)


def read_grid(file_bytes: bytes, filename: str) -> pd.DataFrame:
    """Kembalikan isi file apa adanya (tanpa header), apapun format filenya."""
    head = file_bytes[:2000].lstrip().lower()
    name = filename.lower()
    if file_bytes[:8] == OLE_SIG:  # .xls standar
        return pd.read_excel(BytesIO(file_bytes), header=None, engine="xlrd")
    if file_bytes[:2] == b"PK":  # .xlsx
        return pd.read_excel(BytesIO(file_bytes), header=None, engine="openpyxl")
    if file_bytes[:2] == b"\x09\x08":  # .xls mentah
        return read_raw_biff(file_bytes)
    if head.startswith(b"<html") or head.startswith(b"<!doctype") or b"<table" in head:
        return pd.read_html(StringIO(_decode(file_bytes)), header=None)[0]
    if name.endswith(".csv"):
        return pd.read_csv(BytesIO(file_bytes), header=None, dtype=object)
    raise ValueError("Format file tidak dikenali. Gunakan .xls, .xlsx, atau .csv.")


# ----------------------------------------------------------------------------
# OLAH DATA
# ----------------------------------------------------------------------------
def parse_report(grid: pd.DataFrame):
    """Cari baris header, ambil kolom Date, Proximity, Speed, Distance Moving. Return (df, info)."""
    info = ""
    hdr = None
    for i in range(min(len(grid), 40)):
        cells = [str(x).strip() for x in grid.iloc[i].tolist() if pd.notna(x)]
        if cells and cells[0].lower().startswith("vessel name"):
            info = cells[0].split(":", 1)[-1].strip()
        low = [c.lower() for c in cells]
        if any(c.startswith("date") for c in low) and any(c.startswith("distance") for c in low):
            hdr = i
            break
    if hdr is None:
        raise ValueError("Header tidak ditemukan. File harus punya kolom Date, Speed, dan Distance Moving.")

    names = [str(x).strip() if pd.notna(x) else "" for x in grid.iloc[hdr].tolist()]
    body = grid.iloc[hdr + 1 :].copy()
    body.columns = names

    def find(prefix):
        for c in names:
            if c.lower().startswith(prefix):
                return c
        raise ValueError(f"Kolom '{prefix}' tidak ditemukan.")

    c_date, c_prox, c_speed, c_dist = find("date"), find("proximity"), find("speed"), find("distance")
    out = pd.DataFrame({
        "Date": pd.to_datetime(body[c_date], errors="coerce"),
        "Proximity": body[c_prox].astype(str).str.replace(r"[\t\r\n]+", " ", regex=True).str.strip(),
        "Speed": pd.to_numeric(body[c_speed], errors="coerce"),
        "Distance": pd.to_numeric(body[c_dist], errors="coerce"),
    })
    out = out.dropna(subset=["Date", "Speed", "Distance"])  # baris "Total Distance Moving" ikut terbuang
    out = out.sort_values("Date").reset_index(drop=True)
    return out, info


def default_departure(df: pd.DataFrame) -> int:
    moving = df.index[df["Speed"] >= MOVING_KN]
    return int(moving[0]) if len(moving) else 0


def fmt_num(x: float, comma: bool = False) -> str:
    """Angka apa adanya (tanpa pembulatan); hanya membuang noise floating point di digit ke-16."""
    s = format(float(x), ".15g")
    return s.replace(".", ",") if comma else s


def compute_result(df: pd.DataFrame, dep: int, arr: int, comma: bool = False) -> list:
    """Urutan: average speed, total distance, kosong, arrival time, departure time,
    arrival position, departure position, sailing time (hari)."""
    seg = df.iloc[dep : arr + 1].copy()
    seg.iloc[0, seg.columns.get_loc("Distance")] = 0.0  # jarak baris Departure = jarak dari titik sebelumnya, tidak dihitung
    days = (seg["Date"].iloc[-1] - seg["Date"].iloc[0]).total_seconds() / 86400
    return [
        fmt_num(seg["Speed"].mean(), comma),
        fmt_num(seg["Distance"].sum(), comma),
        "",
        seg["Date"].iloc[-1].strftime(TIME_FMT),
        seg["Date"].iloc[0].strftime(TIME_FMT),
        seg["Proximity"].iloc[-1],
        seg["Proximity"].iloc[0],
        fmt_num(days, comma),
    ]


# ----------------------------------------------------------------------------
# PILIHAN BARIS (centang Departure -> centang Arrival -> baris di antaranya ikut)
# ----------------------------------------------------------------------------
def _sync(n: int):
    dep, arr = st.session_state["mit_sel"]
    last = arr if arr is not None else dep
    for j in range(n):
        st.session_state[f"mit_cb_{j}"] = dep is not None and dep <= j <= last


def _on_click(i: int, n: int):
    ss = st.session_state
    dep, arr = ss["mit_sel"]
    if not ss[f"mit_cb_{i}"]:             # centang dilepas -> hapus pilihan
        dep, arr = None, None
    elif dep is None or arr is not None:  # mulai pilihan baru
        dep, arr = i, None
    elif i > dep:
        arr = i
    else:                                 # baris lebih awal dari Departure -> tukar
        dep, arr = i, dep
    ss["mit_sel"] = (dep, arr)
    _sync(n)


def _clear(n: int):
    st.session_state["mit_sel"] = (None, None)
    _sync(n)


# ----------------------------------------------------------------------------
# UI
# ----------------------------------------------------------------------------
def render():
    """Dipanggil dari app.py di dalam tab Mitsui Converter."""
    ss = st.session_state
    st.header("Mitsui Converter")
    st.caption("Upload vessel report Mitsui, centang baris Departure dan Arrival, lalu salin hasilnya ke Excel.")

    uploaded = st.file_uploader("Upload file (.xls, .xlsx, .csv)", type=["xls", "xlsx", "csv"], key="mit_file")
    if uploaded is None:
        st.info("Kolom yang dibutuhkan: Date, Proximity, Speed, Distance Moving.")
        return  # jangan pakai st.stop() di sini, nanti tab lain ikut berhenti

    data = uploaded.getvalue()
    try:
        df, vessel = parse_report(read_grid(data, uploaded.name))
    except Exception as e:  # noqa: BLE001
        st.error(f"Gagal membaca file: {e}")
        return
    n = len(df)
    if n < 2:
        st.warning("Data kurang dari 2 baris.")
        return
    if vessel:
        st.caption(f"Kapal: {vessel}")

    # file baru -> pilihan default: baris pertama Speed >= 1 knot sampai baris terakhir
    sig = hashlib.md5(data).hexdigest()
    if ss.get("mit_sig") != sig:
        ss["mit_sig"] = sig
        ss["mit_sel"] = (min(default_departure(df), n - 2), n - 1)
        _sync(n)
    dep, arr = ss["mit_sel"]
    last = arr if arr is not None else dep

    st.subheader("Pilih Departure dan Arrival")
    if arr is not None:
        st.caption("Baris tercentang dipakai untuk perhitungan. Klik centang lagi untuk memulai pilihan baru.")
    elif dep is not None:
        st.caption(f"Departure: baris {dep + 1}. Sekarang centang baris Arrival.")
    else:
        st.caption("Centang baris Departure, lalu baris Arrival. Baris di antaranya ikut tercentang.")
    st.button("Hapus pilihan", key="mit_reset", on_click=_clear, args=(n,))
    st.caption("Urutan kolom: No · Date · Proximity · Speed · Peran · Distance Moving (NM)")

    times = df["Date"].dt.strftime(TIME_FMT)
    with st.container(height=360):
        for i in range(n):
            on = dep is not None and dep <= i <= last
            parts = [f"**{i + 1}**", times[i], df["Proximity"][i], fmt_num(df["Speed"][i])]
            if i == dep:
                parts.append("**Departure**")
            elif i == arr:
                parts.append("**Arrival**")
            if on and arr is not None:
                parts.append(fmt_num(0.0 if i == dep else df["Distance"][i]))
            st.checkbox(" · ".join(parts), key=f"mit_cb_{i}", on_change=_on_click, args=(i, n))

    if arr is None:
        return

    if dep > 0 and df["Speed"][dep - 1] < MOVING_KN <= df["Speed"][dep]:
        st.info("Jarak baris Departure tidak dihitung (itu jarak dari titik sebelumnya). Kalau kapal sebenarnya "
                "berangkat sebelum baris ini, pilih baris sebelumnya (kapal masih diam).")

    st.subheader("Hasil")
    comma = st.checkbox("Desimal pakai koma (Excel Indonesia)", key="mit_comma")
    vals = compute_result(df, dep, arr, comma)
    labels = ["Average speed", "Total distance", " ", "Arrival time", "Departure time",
              "Arrival position", "Departure position", "Sailing time (hari)"]
    st.dataframe(pd.DataFrame([vals], columns=labels), hide_index=True)
    st.caption("Klik ikon salin di pojok kanan atas kotak, lalu tempel ke Excel (Ctrl+V). "
               "Yang tersalin hanya barisan nilai, tanpa judul kolom.")
    st.code("\t".join(vals), language=None)
