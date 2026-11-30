import io
import datetime

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ============================================================
# KONFIGURASI HALAMAN
# ============================================================
st.set_page_config(
    page_title="Aplikasi Delta Parameter Jaringan",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
    <style>
    .stApp { background-color: #FFF0F3; }
    [data-testid="stSidebar"] { background-color: #FFE0E6; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("📊 Aplikasi Penghitung Delta Parameter RETU & CONCHEK")
st.markdown(
    "Unggah file di sidebar kiri, atur opsi, lalu klik **Proses Laporan Sekarang**."
)

DATE_FORMAT = "%m/%d/%Y"
KOLOM_KUNCI_CONCHEK = {"oss", "xdate", "date", "distName", "MRBTS", "LNCEL", "Site_ID"}
KOLOM_RETU_DIKENAL = {
    "oss", "xdate", "distName", "MRBTS", "ALD", "RETU", "baseStationID",
    "sectorID", "minAngle", "maxAngle", "eqm", "apeqm", "version",
    "antModel", "antSerial", "angle", "site_id",
}

# Warna Excel
BIRU = PatternFill("solid", fgColor="1F4E78")
ABU = PatternFill("solid", fgColor="D9E1F2")
HIJAU = PatternFill("solid", fgColor="C6EFCE")   # delta naik
MERAH = PatternFill("solid", fgColor="FFC7CE")   # delta turun
MERAH_TUA = PatternFill("solid", fgColor="C00000")
TEBAL_PUTIH = Font(bold=True, color="FFFFFF")
TEBAL = Font(bold=True)
TENGAH = Alignment(horizontal="center", vertical="center")
SISI = Side(style="thin", color="999999")
GARIS = Border(left=SISI, right=SISI, top=SISI, bottom=SISI)


# ============================================================
# FUNGSI PEMBACA DATA
# ============================================================
@st.cache_data(show_spinner=False)
def baca_csv_bytes(raw: bytes) -> pd.DataFrame:
    """Baca CSV (pemisah ; atau ,) dan samakan kolom tanggal menjadi 'xdate'."""
    teks = raw.decode("utf-8-sig", errors="ignore")
    lines = [ln.strip() for ln in teks.splitlines() if ln.strip()]
    if not lines:
        raise ValueError("File kosong.")

    sep = ";" if ";" in lines[0] else ","

    def bersihkan(ln):
        return [v.strip().strip('"').strip("'") for v in ln.split(sep)]

    header = bersihkan(lines[0])
    n = len(header)
    data = []
    for ln in lines[1:]:
        row = bersihkan(ln)
        row = row[:n] + [""] * (n - len(row))  # samakan panjang baris
        data.append(row)

    df = pd.DataFrame(data, columns=header)

    kolom_lower = {c.lower(): c for c in df.columns}
    if "xdate" not in df.columns:
        if "xdate" in kolom_lower:
            df = df.rename(columns={kolom_lower["xdate"]: "xdate"})
        elif "date" in kolom_lower:
            df = df.rename(columns={kolom_lower["date"]: "xdate"})
        else:
            raise KeyError(
                f"Kolom 'xdate' atau 'date' tidak ditemukan. Kolom yang ada: {list(df.columns)}"
            )

    df["xdate"] = pd.to_datetime(df["xdate"], format="mixed", errors="coerce").dt.normalize()
    df = df.dropna(subset=["xdate"]).reset_index(drop=True)
    return df


def baca_sitelist(uploaded_file):
    if uploaded_file is None:
        return []
    df = pd.read_excel(uploaded_file)
    kolom_site = [c for c in df.columns if "site" in str(c).lower()]
    kolom = kolom_site[0] if kolom_site else df.columns[0]
    return df[kolom].dropna().astype(str).str.strip().unique().tolist()


def validasi_kolom(df, wajib, nama):
    hilang = [c for c in wajib if c not in df.columns]
    if hilang:
        st.error(
            f"❌ File **{nama}** tidak memiliki kolom wajib: `{', '.join(hilang)}`. "
            f"Kolom yang ada: `{', '.join(map(str, df.columns))}`"
        )
        st.stop()


# ============================================================
# FUNGSI PENGOLAH DATA
# ============================================================
def proses_retu(retu_df, conchek_df):
    retu_df = retu_df.copy()

    if "MRBTS" in conchek_df.columns and "Site_ID" in conchek_df.columns and "MRBTS" in retu_df.columns:
        peta = conchek_df.drop_duplicates("MRBTS").set_index("MRBTS")["Site_ID"]
        retu_df["site_id"] = retu_df["MRBTS"].map(peta)
    else:
        retu_df["site_id"] = None

    kolom_aneh = [c for c in retu_df.columns if c not in KOLOM_RETU_DIKENAL]
    if kolom_aneh:
        retu_df["site_id"] = retu_df["site_id"].fillna(retu_df[kolom_aneh[0]])

    retu_df["site_id"] = retu_df["site_id"].fillna("-").astype(str).str.strip()

    retu_df["angle"] = pd.to_numeric(retu_df["angle"], errors="coerce")
    retu_df = retu_df.sort_values(["distName", "xdate"])
    retu_df["delta"] = retu_df.groupby("distName")["angle"].diff()

    if "sectorID" not in retu_df.columns:
        retu_df["sectorID"] = "-"
    if "RETU" not in retu_df.columns:
        retu_df["RETU"] = "-"

    out = retu_df[["xdate", "distName", "sectorID", "RETU", "site_id", "angle", "delta"]].copy()
    out.columns = ["date", "distname", "sector_id", "retu", "site_id", "angle", "delta"]
    return out


def proses_conchek(conchek_df, parameter_list):
    conchek_df = conchek_df.copy()
    conchek_df["Site_ID"] = conchek_df["Site_ID"].astype(str).str.strip()
    conchek_df = conchek_df.sort_values(["Site_ID", "LNCEL", "xdate"])

    hasil = []
    for p in parameter_list:
        if p not in conchek_df.columns:
            continue
        conchek_df[p] = pd.to_numeric(conchek_df[p], errors="coerce")
        d = conchek_df[["xdate", "distName", "LNCEL", "Site_ID", p]].copy()
        d["delta"] = d.groupby(["Site_ID", "LNCEL"])[p].diff()
        d = d.rename(
            columns={"xdate": "date", "distName": "distname", "LNCEL": "lncel",
                     "Site_ID": "site_id", p: "nilai"}
        )
        d.insert(4, "parameter", p)
        hasil.append(d)

    if hasil:
        return pd.concat(hasil, ignore_index=True)
    return pd.DataFrame()


def tandai_berubah(df, ambang):
    """True jika |delta| lebih besar dari ambang (NaN dianggap tidak berubah)."""
    if df.empty:
        return pd.Series(dtype=bool)
    return df["delta"].abs() > ambang


# ============================================================
# FUNGSI PEMBUAT EXCEL
# ============================================================
def label_h(tanggal, tanggal_h):
    selisih = (tanggal_h - tanggal).days
    return "H" if selisih == 0 else f"H-{selisih}"


def buat_mendatar(df, kolom_kunci, kolom_nilai, tanggal_h):
    df = df[df["date"] <= tanggal_h].copy()
    if df.empty:
        return pd.DataFrame(), kolom_kunci, kolom_nilai, [], []

    for k in kolom_kunci:
        df[k] = df[k].fillna("-")

    df["hari"] = df["date"].apply(lambda t: label_h(t, tanggal_h))
    tanggal_urut = [pd.Timestamp(t) for t in sorted(df["date"].unique())]
    label_urut = [label_h(t, tanggal_h) for t in tanggal_urut]

    lebar = df.pivot_table(index=kolom_kunci, columns="hari", values=kolom_nilai, aggfunc="first")
    urutan = [(v, h) for h in label_urut for v in kolom_nilai]
    lebar = lebar.reindex(columns=pd.MultiIndex.from_tuples(urutan))
    lebar = lebar.reset_index().sort_values(kolom_kunci)
    return lebar, kolom_kunci, kolom_nilai, label_urut, tanggal_urut


def warna_delta(val, ambang):
    """Hijau jika naik, merah jika turun, None jika tidak berubah."""
    if val is None or isinstance(val, str):
        return None
    if val > ambang:
        return HIJAU
    if val < -ambang:
        return MERAH
    return None


def tulis_sheet(ws, lebar, kolom_kunci, kolom_nilai, label_urut, tanggal_urut, ambang):
    if lebar.empty:
        ws.append(["Data kosong atau tidak ditemukan"])
        return

    n_kunci, n_nilai = len(kolom_kunci), len(kolom_nilai)

    # Header kolom kunci (gabung 3 baris)
    for i, nama in enumerate(kolom_kunci, start=1):
        ws.cell(row=1, column=i, value=nama)
        ws.merge_cells(start_row=1, start_column=i, end_row=3, end_column=i)
        c = ws.cell(row=1, column=i)
        c.fill, c.font, c.alignment = BIRU, TEBAL_PUTIH, TENGAH

    # Header per tanggal
    for j, (h, t) in enumerate(zip(label_urut, tanggal_urut)):
        c0 = n_kunci + 1 + j * n_nilai
        ws.cell(row=1, column=c0, value=h)
        ws.cell(row=2, column=c0, value=t.strftime(DATE_FORMAT))
        ws.merge_cells(start_row=1, start_column=c0, end_row=1, end_column=c0 + n_nilai - 1)
        ws.merge_cells(start_row=2, start_column=c0, end_row=2, end_column=c0 + n_nilai - 1)
        warna = BIRU if h == "H" else ABU
        for k, v in enumerate(kolom_nilai):
            ws.cell(row=3, column=c0 + k, value=v)
        for r in (1, 2, 3):
            for k in range(n_nilai):
                c = ws.cell(row=r, column=c0 + k)
                c.fill, c.alignment = warna, TENGAH
                c.font = TEBAL_PUTIH if h == "H" else TEBAL

    for r in (1, 2, 3):
        for c in range(1, n_kunci + n_nilai * len(label_urut) + 1):
            ws.cell(row=r, column=c).border = GARIS

    # Isi data + pewarnaan delta
    row_idx = 4
    for baris in lebar.itertuples(index=False):
        val_list = []
        for x in baris:
            if pd.isna(x):
                val_list.append(None)
            else:
                val_list.append(x.item() if hasattr(x, "item") else x)
        ws.append(val_list)

        for col_idx, val in enumerate(val_list, start=1):
            if col_idx > n_kunci:
                rel = (col_idx - n_kunci - 1) % n_nilai
                if kolom_nilai[rel] == "delta":
                    fill = warna_delta(val, ambang)
                    if fill is not None:
                        ws.cell(row=row_idx, column=col_idx).fill = fill
        row_idx += 1

    ws.freeze_panes = ws.cell(row=4, column=n_kunci + 1)
    ws.auto_filter.ref = f"A3:{get_column_letter(ws.max_column)}{ws.max_row}"

    for i in range(1, ws.max_column + 1):
        huruf = get_column_letter(i)
        maks = max(
            len(str(ws.cell(row=r, column=i).value or ""))
            for r in range(3, min(ws.max_row, 60) + 1)
        )
        ws.column_dimensions[huruf].width = min(max(10, maks + 2), 60) if i <= n_kunci else 11


def tulis_tabel_datar(ws, df, ambang):
    """Tulis tabel biasa (satu header) untuk sheet 'Berubah di H'."""
    if df.empty:
        ws.append(["Tidak ada perubahan pada tanggal H"])
        return
    ws.append(list(df.columns))
    for c in range(1, len(df.columns) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill, cell.font, cell.alignment, cell.border = BIRU, TEBAL_PUTIH, TENGAH, GARIS

    idx_delta = list(df.columns).index("delta") + 1
    for r, baris in enumerate(df.itertuples(index=False), start=2):
        vals = [None if pd.isna(x) else (x.item() if hasattr(x, "item") else x) for x in baris]
        ws.append(vals)
        fill = warna_delta(vals[idx_delta - 1], ambang)
        if fill is not None:
            ws.cell(row=r, column=idx_delta).fill = fill

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    for i, kol in enumerate(df.columns, start=1):
        maks = max([len(str(kol))] + [len(str(v)) for v in df.iloc[:60, i - 1]])
        ws.column_dimensions[get_column_letter(i)].width = min(max(10, maks + 2), 60)


def buat_excel(out_retu, out_conchek, parameter_list, tanggal_h, ambang,
               site_tanpa_retu, df_berubah):
    wb = Workbook()
    wb.remove(wb.active)

    # Sheet 1: hanya yang berubah di H
    ws_b = wb.create_sheet("Berubah di H")
    tulis_tabel_datar(ws_b, df_berubah, ambang)

    # Sheet RETU
    specs = [("retu", out_retu, ["site_id", "distname", "sector_id", "retu"], ["angle", "delta"])]

    # Sheet CONCHEK per parameter
    if not out_conchek.empty:
        for p in parameter_list:
            df_p = out_conchek[out_conchek["parameter"] == p]
            if not df_p.empty:
                specs.append((f"conchek_{p}"[:31], df_p, ["site_id", "distname", "lncel"], ["nilai", "delta"]))

    for nama, df, kunci, nilai in specs:
        ws = wb.create_sheet(nama)
        if df.empty:
            ws.append(["Data kosong atau tidak ditemukan"])
        else:
            tulis_sheet(ws, *buat_mendatar(df, kunci, nilai, tanggal_h), ambang)

    # Sheet site tanpa RETU
    if site_tanpa_retu:
        ws_m = wb.create_sheet("Tidak Ada RETU")
        ws_m.append(["Site_ID yang Tidak Ada di RETU"])
        c = ws_m.cell(row=1, column=1)
        c.fill, c.font = MERAH_TUA, TEBAL_PUTIH
        ws_m.column_dimensions["A"].width = 35
        for site in sorted(site_tanpa_retu):
            ws_m.append([site])

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# ============================================================
# TAMPILAN HASIL
# ============================================================
def tampilkan_hasil(h):
    tanggal_h = h["tanggal_h"]
    st.success(f"✅ Proses berhasil! Tanggal H: **{tanggal_h.strftime(DATE_FORMAT)}**")

    st.download_button(
        label=f"📥 Unduh File Excel ({h['nama_file']})",
        data=h["excel"],
        file_name=h["nama_file"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    # Ringkasan
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Baris RETU", f"{len(h['out_retu']):,}")
    k2.metric("Baris CONCHEK", f"{len(h['out_conchek']):,}")
    k3.metric("Site berubah di H", len(h["site_berubah"]))
    k4.metric("Site tanpa RETU", len(h["site_tanpa_retu"]))

    if h["site_tanpa_retu"]:
        with st.expander("Daftar site yang tidak ada di RETU"):
            st.dataframe(
                pd.DataFrame({"Site_ID": sorted(h["site_tanpa_retu"])}),
                use_container_width=True,
                hide_index=True,
            )

    # Pratinjau tabel
    st.subheader("🔍 Pratinjau Data")
    nama_tab = ["Berubah di H", "RETU"] + [f"conchek_{p}" for p in h["parameter_list"]]
    tabs = st.tabs(nama_tab)

    with tabs[0]:
        if h["df_berubah"].empty:
            st.info("Tidak ada perubahan pada tanggal H.")
        else:
            st.dataframe(h["df_berubah"], use_container_width=True, hide_index=True)

    with tabs[1]:
        st.dataframe(h["out_retu"], use_container_width=True, hide_index=True)

    for i, p in enumerate(h["parameter_list"], start=2):
        with tabs[i]:
            if h["out_conchek"].empty:
                st.info("Data kosong.")
            else:
                df_p = h["out_conchek"][h["out_conchek"]["parameter"] == p]
                st.dataframe(df_p, use_container_width=True, hide_index=True)

    # Grafik tren
    st.subheader("📈 Grafik Tren per Site")
    semua_site = sorted(
        set(h["out_retu"]["site_id"].dropna().unique())
        | (set(h["out_conchek"]["site_id"].dropna().unique()) if not h["out_conchek"].empty else set())
    )
    if semua_site:
        c1, c2 = st.columns(2)
        site_pilih = c1.selectbox("Pilih site", semua_site)
        sumber_pilih = c2.selectbox("Pilih data", ["retu (angle)"] + h["parameter_list"])

        if sumber_pilih.startswith("retu"):
            d = h["out_retu"][h["out_retu"]["site_id"] == site_pilih]
            pv = d.pivot_table(index="date", columns="distname", values="angle", aggfunc="first")
        else:
            d = h["out_conchek"][
                (h["out_conchek"]["site_id"] == site_pilih)
                & (h["out_conchek"]["parameter"] == sumber_pilih)
            ]
            pv = d.pivot_table(index="date", columns="lncel", values="nilai", aggfunc="first")

        if pv.empty:
            st.info("Tidak ada data untuk pilihan ini.")
        else:
            st.line_chart(pv)


# ============================================================
# SIDEBAR
# ============================================================
st.sidebar.header("📁 Unggah Berkas Data")
uploaded_retu = st.sidebar.file_uploader("Upload file `retu.csv`", type=["csv"])
uploaded_conchek = st.sidebar.file_uploader("Upload file `conchek.csv`", type=["csv"])
uploaded_sitelist = st.sidebar.file_uploader(
    "Upload file `site list.xlsx` (opsional)", type=["xlsx", "xls"]
)

st.sidebar.header("⚙️ Pengaturan")

# Fitur 1: tanggal H manual / otomatis
pakai_tanggal_terbaru = st.sidebar.checkbox("Pakai tanggal terbaru di data sebagai H", value=True)
tanggal_manual = st.sidebar.date_input(
    "Tanggal H (manual)",
    value=datetime.date.today(),
    disabled=pakai_tanggal_terbaru,
)

# Fitur 8: parameter conchek bisa dipilih
parameter_terpilih = ["pMax", "dlRsBoost"]
if uploaded_conchek is not None:
    try:
        _prev = baca_csv_bytes(uploaded_conchek.getvalue())
        opsi_param = [c for c in _prev.columns if c not in KOLOM_KUNCI_CONCHEK]
        default_param = [p for p in ["pMax", "dlRsBoost"] if p in opsi_param]
        parameter_terpilih = st.sidebar.multiselect(
            "Parameter CONCHEK yang dihitung", opsi_param, default=default_param
        )
    except Exception as e:
        st.sidebar.error(f"Gagal membaca conchek.csv: {e}")

# Fitur 9: ambang batas delta
ambang = st.sidebar.number_input(
    "Ambang perubahan (|delta| lebih dari)",
    min_value=0.0,
    value=0.0,
    step=0.5,
    help="Delta dengan nilai absolut di atas ambang ini ditandai warna dan dihitung sebagai 'berubah'.",
)

proses = st.sidebar.button("🚀 Proses Laporan Sekarang", type="primary")


# ============================================================
# PROSES UTAMA
# ============================================================
if proses:
    if uploaded_retu is None or uploaded_conchek is None:
        st.warning("⚠️ Mohon unggah file `retu.csv` dan `conchek.csv` terlebih dahulu.")
    elif not parameter_terpilih:
        st.warning("⚠️ Pilih minimal satu parameter CONCHEK di sidebar.")
    else:
        with st.spinner("Sedang memproses data dan menghitung delta... Mohon tunggu."):
            try:
                conchek = baca_csv_bytes(uploaded_conchek.getvalue())
                retu = baca_csv_bytes(uploaded_retu.getvalue())
                sitelist = baca_sitelist(uploaded_sitelist)
            except Exception as e:
                st.error(f"❌ Gagal membaca file: {e}")
                st.stop()

            # Fitur 7: validasi kolom
            validasi_kolom(retu, ["distName", "angle"], "retu.csv")
            validasi_kolom(conchek, ["distName", "LNCEL", "Site_ID"], "conchek.csv")

            kurang = [p for p in parameter_terpilih if p not in conchek.columns]
            if kurang:
                st.warning(f"Parameter tidak ditemukan di conchek.csv dan dilewati: {', '.join(kurang)}")
            parameter_ada = [p for p in parameter_terpilih if p in conchek.columns]

            out_retu = proses_retu(retu, conchek)
            out_conchek = proses_conchek(conchek, parameter_ada)

            # Filter site list
            if sitelist:
                out_retu = out_retu[out_retu["site_id"].isin(sitelist)]
                if not out_conchek.empty:
                    out_conchek = out_conchek[out_conchek["site_id"].isin(sitelist)]
                site_di_retu = set(out_retu["site_id"].dropna().unique())
                site_tanpa_retu = [s for s in sitelist if s not in site_di_retu]
            else:
                site_tanpa_retu = []

            # Tentukan tanggal H
            if pakai_tanggal_terbaru:
                kandidat = [out_retu["date"].max()]
                if not out_conchek.empty:
                    kandidat.append(out_conchek["date"].max())
                tanggal_h = pd.Timestamp(max(d for d in kandidat if pd.notna(d)))
            else:
                tanggal_h = pd.Timestamp(tanggal_manual)

            # Fitur 4: data yang berubah di H
            potongan = []
            r_h = out_retu[out_retu["date"] == tanggal_h]
            r_h = r_h[tandai_berubah(r_h, ambang)] if not r_h.empty else r_h
            if not r_h.empty:
                potongan.append(pd.DataFrame({
                    "sumber": "retu",
                    "parameter": "angle",
                    "site_id": r_h["site_id"],
                    "distname": r_h["distname"],
                    "unit": r_h["sector_id"],
                    "nilai": r_h["angle"],
                    "delta": r_h["delta"],
                }))

            c_h = pd.DataFrame()
            if not out_conchek.empty:
                c_h = out_conchek[out_conchek["date"] == tanggal_h]
                c_h = c_h[tandai_berubah(c_h, ambang)] if not c_h.empty else c_h
                if not c_h.empty:
                    potongan.append(pd.DataFrame({
                        "sumber": "conchek",
                        "parameter": c_h["parameter"],
                        "site_id": c_h["site_id"],
                        "distname": c_h["distname"],
                        "unit": c_h["lncel"],
                        "nilai": c_h["nilai"],
                        "delta": c_h["delta"],
                    }))

            df_berubah = (
                pd.concat(potongan, ignore_index=True).sort_values(["site_id", "sumber", "parameter"])
                if potongan else pd.DataFrame()
            )
            site_berubah = set(df_berubah["site_id"].unique()) if not df_berubah.empty else set()

            # Fitur 6: Excel di memori, nama file memakai tanggal
            nama_file = f"Hasil_ChonCheck_{tanggal_h.strftime('%Y-%m-%d')}.xlsx"
            excel_bytes = buat_excel(
                out_retu, out_conchek, parameter_ada, tanggal_h, ambang,
                site_tanpa_retu, df_berubah,
            )

            # Fitur 12: simpan di session_state agar tidak hilang saat klik unduh
            st.session_state["hasil"] = {
                "tanggal_h": tanggal_h,
                "nama_file": nama_file,
                "excel": excel_bytes,
                "out_retu": out_retu,
                "out_conchek": out_conchek,
                "parameter_list": parameter_ada,
                "site_tanpa_retu": site_tanpa_retu,
                "site_berubah": site_berubah,
                "df_berubah": df_berubah,
            }

# Tampilkan hasil tersimpan (tetap muncul setelah interaksi widget)
if "hasil" in st.session_state:
    tampilkan_hasil(st.session_state["hasil"])
