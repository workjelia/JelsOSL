"""Tab EWS Converter: Early Warning System -> format database (2 baris header)."""
import hashlib
import io
import re

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

COLUMN_SPECS = [
 ("VESSEL","Kapal","hasil",["kapal","vessel"]),
 ("DATE","Noon (WIB)","hasil",["noon (wib)","noon wib","date","tanggal"]),
 ("SPEED GPS","Speed GPS Tracker (kn)","input",["speed gps tracker (kn)","speed gps tracker","speed gps"]),
 ("RPM READER","RPM Reader","input",["rpm reader"]),
 ("BUNKER CONS (STEAMING ONLY)","Konsumsi Sea Passage Seharusnya (MT)","hasil",["konsumsi sea passage seharusnya (mt)","konsumsi sea passage seharusnya"]),
 ("STEAMING TIME (VMS)","Jam Sea Passage RPM Reader (Hari)","input",["jam sea passage rpm reader (hari)","jam sea passage rpm reader"]),
 ("BUNKER CONS CALC","Konsumsi Noon Seharusnya (MT)","hasil",["konsumsi noon seharusnya (mt)","konsumsi noon seharusnya"]),
 ("ROB SEHARUSNYA","ROB Noon Seharusnya (MT)","hasil",["rob noon seharusnya (mt)","rob noon seharusnya"]),
 ("BUNKER CONS TCP (MT/DAY)","TCP Sea Passage (MT)","hasil",["tcp sea passage (mt)","tcp sea passage"]),
 ("POTENSI KLAIM","Potensi Klaim","hasil",["potensi klaim"]),
 ("ANGIN (BEAUFORT SCALE)","Catatan","input",["catatan","note","notes"]),
 ("ARAHAN KE DEPAN","Arahan ke Depan","input",["arahan ke depan","arahan"]),
]

def normalize_text(t):
    return "" if pd.isna(t) else re.sub(r"\s+"," ",str(t).strip().lower())
def find_sheet_name(names, kws):
    for s in names:
        if any(k in normalize_text(s) for k in kws): return s
def detect_header_row(b, sheet, kws, n=20):
    p = pd.read_excel(io.BytesIO(b), sheet_name=sheet, header=None, nrows=n)
    best, score_best = 0, -1
    for i in range(len(p)):
        vals=[normalize_text(v) for v in p.iloc[i].tolist()]
        sc=sum(1 for k in kws if any(k in c for c in vals if c))
        if sc>score_best: best,score_best=i,sc
    return best
def find_column(cols, cands):
    m={normalize_text(c):c for c in cols}
    for c in cands:
        if normalize_text(c) in m: return m[normalize_text(c)]
    for c in cands:
        for k,o in m.items():
            if normalize_text(c) in k: return o
def is_blank(v):
    if pd.isna(v): return True
    s=str(v).strip(); return s=="" or s.lower()=="nan"
def has_bf_scale(v):
    return not is_blank(v) and bool(re.search(r"\bbf\b",str(v),flags=re.I))
def is_sungai(v):
    return not is_blank(v) and bool(re.search(r"sungai|river",str(v),flags=re.I))
DB = [s[0] for s in COLUMN_SPECS]
RAW = [s[1] for s in COLUMN_SPECS]
BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
         "Agustus", "September", "Oktober", "November", "Desember"]
# kolom bunker dan ROB: angka 0 dikosongkan
KOSONG_JIKA_NOL = [RAW[4], RAW[6], RAW[7], RAW[8]]


def parse_date(v):
    """Tanggal Excel, teks tahun-bulan-hari, atau teks hari/bulan/tahun."""
    if pd.isna(v):
        return None
    iso = isinstance(v, str) and re.match(r"\s*\d{4}-", v)
    d = pd.to_datetime(v, dayfirst=isinstance(v, str) and not iso, errors="coerce")
    return None if pd.isna(d) else d.date()


@st.cache_data(show_spinner="Membaca file...")
def process(data: bytes) -> pd.DataFrame:
    names = pd.ExcelFile(io.BytesIO(data)).sheet_names
    found = {
        "hasil": find_sheet_name(names, ["hasil per jendela", "jendela noon", "hasil"]),
        "input": find_sheet_name(names, ["input_noon", "input noon"]),
    }
    if not all(found.values()):
        raise ValueError("Tab Hasil Per Jendela Noon atau Input_Noon tidak ditemukan.")
    kws = {"hasil": ["kapal", "noon", "konsumsi", "rob", "tcp", "klaim"],
           "input": ["kapal", "noon", "rpm reader", "speed gps", "catatan"]}
    parts = []
    for source, sheet in found.items():
        header = detect_header_row(data, sheet, kws[source])
        df = pd.read_excel(io.BytesIO(data), sheet_name=sheet, header=header)
        kapal = find_column(df.columns, ["kapal", "vessel"])
        tanggal = find_column(df.columns, ["noon (wib)", "noon wib", "date"])
        if not kapal or not tanggal:
            raise ValueError(f"Kolom Kapal atau Noon (WIB) tidak ditemukan di tab {sheet}.")
        out = pd.DataFrame({"Kapal": df[kapal].map(lambda v: "" if is_blank(v) else str(v).strip()),
                            "Noon (WIB)": df[tanggal].map(parse_date)})
        for db, raw, src, cands in COLUMN_SPECS:
            if src == source and db not in ("VESSEL", "DATE"):
                col = find_column(df.columns, cands)
                out[raw] = df[col] if col else None
        # baris tanpa kapal/tanggal (mis. tanda tangan) dibuang
        out = out[(out["Kapal"] != "") & out["Noon (WIB)"].notna()].copy()
        out["_n"] = out.groupby(["Kapal", "Noon (WIB)"]).cumcount()
        parts.append(out)
    df = parts[0].merge(parts[1], on=["Kapal", "Noon (WIB)", "_n"], how="outer")
    df = df.sort_values(["Kapal", "Noon (WIB)", "_n"])[RAW].astype(object)
    df = df.where(df.notna(), None)

    rows = df.to_dict("records")
    for r in rows:
        for c in KOSONG_JIKA_NOL:
            if not is_blank(r[c]) and pd.to_numeric(r[c], errors="coerce") == 0:
                r[c] = None
        albatross = "ALBATROSS" in r["Kapal"].upper()
        cat, rpm, gps = r["Catatan"], r["RPM Reader"], r["Speed GPS Tracker (kn)"]
        if albatross:
            r["RPM Reader"] = "(BELUM DIPASANG)"
        elif is_blank(rpm):
            r["RPM Reader"] = "(RPM ERROR)" if has_bf_scale(cat) else "IDLE"
        else:
            r["RPM Reader"] = re.sub(r"\s*/\s*", "/", str(rpm).strip())
        if is_blank(gps):
            r["Speed GPS Tracker (kn)"] = ("SUNGAI" if albatross and is_sungai(cat)
                                           else "(GPS ERROR)" if has_bf_scale(cat) else "IDLE")
    return pd.DataFrame(rows, columns=RAW, dtype=object)


def cell_text(v, koma=False):
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return ""
    if isinstance(v, float):
        s = str(int(v)) if v.is_integer() else str(v)
        return s.replace(".", ",") if koma else s
    return re.sub(r"[\t\r\n]+", " ", str(v))


def to_excel(df: pd.DataFrame) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Converter"
    side = Side(style="thin", color="E2D5DC")
    border = Border(left=side, right=side, top=side, bottom=side)
    for r, (names, color, font) in enumerate(
            [(DB, "8E3B61", Font(bold=True, color="FFFFFF")),
             (RAW, "F0DDE6", Font(italic=True, color="4A2034"))], start=1):
        for c, name in enumerate(names, start=1):
            cell = ws.cell(r, c, name)
            cell.fill = PatternFill("solid", fgColor=color)
            cell.font = font
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r, row in enumerate(df.itertuples(index=False), start=3):
        for c, v in enumerate(row, start=1):
            cell = ws.cell(r, c, v)
            cell.border = border
            if c == 2:
                cell.number_format = "yyyy-mm-dd"
            elif isinstance(v, float):
                cell.number_format = "#,##0.00" if c == 3 else "#,##0.000"
    for c in range(1, len(RAW) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 36 if c >= 11 else 20
    ws.freeze_panes = "C3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(RAW))}{len(df) + 2}"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------- filter tanggal ala Excel ----------
def _set(key, days):
    sel = st.session_state.ews_sel
    if st.session_state[key]:
        sel.update(days)
    else:
        sel.difference_update(days)


def _check(container, label, key, days):
    n = sum(d in st.session_state.ews_sel for d in days)
    st.session_state[key] = bool(days) and n == len(days)
    if len(days) > 1:
        label = f"{label} ({n}/{len(days)})"
    container.checkbox(label, key=key, disabled=not days, on_change=_set, args=(key, days))


def date_filter(dates):
    for year in sorted({d.year for d in dates}):
        with st.expander(f"Tahun {year}", expanded=True):
            _check(st, f"Semua {year}", f"ews_y{year}", [d for d in dates if d.year == year])
            for month, name in enumerate(BULAN, start=1):
                days = [d for d in dates if d.year == year and d.month == month]
                left, right = st.columns([3, 1])
                _check(left, name, f"ews_m{year}_{month}", days)
                if right.toggle("Buka", key=f"ews_o{year}_{month}", disabled=not days):
                    cols = st.columns(7)
                    for i, d in enumerate(days):
                        _check(cols[i % 7], f"{d.day:02d}", f"ews_d{d.isoformat()}", [d])


def render():
    """Dipanggil dari app.py di dalam tab EWS Converter."""
    st.header("EWS Converter")
    uploaded = st.file_uploader("Upload file Early Warning System (.xlsx)",
                                type=["xlsx"], key="ews_file")
    if uploaded is None:
        st.info("Belum ada file")
        return
    data = uploaded.getvalue()
    try:
        df = process(data)
    except Exception as e:  # noqa: BLE001
        st.error(f"Gagal memproses file: {e}")
        return
    if df.empty:
        st.warning("Tidak ada baris yang punya nama kapal dan tanggal.")
        return

    kapal = st.selectbox("Pilih kapal", sorted(df["Kapal"].unique()), key="ews_kapal")
    df = df[df["Kapal"] == kapal]
    dates = sorted(set(df["Noon (WIB)"]))
    current = (hashlib.md5(data).hexdigest(), kapal)
    if st.session_state.get("ews_current") != current:  # file/kapal baru: pilih semua
        st.session_state.ews_current = current
        st.session_state.ews_sel = set(dates)

    st.subheader("Pilih tanggal")
    date_filter(dates)
    df = df[df["Noon (WIB)"].isin(st.session_state.ews_sel)]
    if df.empty:
        st.info("Belum ada tanggal yang dipilih")
        return

    st.subheader(f"Hasil: {len(df)} baris")
    view = pd.DataFrame([[cell_text(v) for v in row] for row in df.itertuples(index=False)],
                        columns=pd.MultiIndex.from_arrays([DB, RAW]))
    st.dataframe(view, hide_index=True)

    st.subheader("Salin hasil")
    c1, c2 = st.columns(2)
    header = c1.checkbox("Sertakan 2 baris header", key="ews_header")
    koma = c2.checkbox("Desimal pakai koma", key="ews_koma")
    st.caption("Klik ikon salin di pojok kanan atas tiap kotak, lalu tempel ke Excel.")
    rows = list(df.itertuples(index=False, name=None))
    # Kapal dan Noon (WIB) tidak ikut disalin; blok 2 mulai dari Potensi Klaim
    batas = RAW.index("Potensi Klaim")
    for judul, awal, akhir in [("Blok 1", 2, batas), ("Blok 2", batas, len(RAW))]:
        lines = [DB[awal:akhir], RAW[awal:akhir]] if header else []
        lines += [[cell_text(v, koma) for v in row[awal:akhir]] for row in rows]
        st.markdown(f"**{judul}: {DB[awal]} sampai {DB[akhir - 1]}**")
        st.code("\n".join("\t".join(x) for x in lines), language=None)
    st.download_button("Download Excel", to_excel(df), f"EWS_{kapal}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="ews_download")
