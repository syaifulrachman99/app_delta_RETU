import streamlit as st
import pandas as pd
import datetime
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Konfigurasi halaman web Streamlit
st.set_page_config(
    page_title="Aplikasi Delta Parameter Jaringan", 
    page_icon="📊", 
    layout="wide"
)

# --- KODE CSS UNTUK MENGUBAH BACKGROUND MENJADI SOFT PINK ---
st.markdown("""
    <style>
    /* Mengubah warna background halaman utama menjadi soft pink */
    .stApp {
        background-color: #FFF0F3; 
    }
    
    /* Mengubah warna background sidebar menjadi soft pink yang sedikit lebih gelap agar kontras */
    [data-testid="stSidebar"] {
        background-color: #FFE0E6; 
    }
    </style>
""", unsafe_allow_html=True)

st.title("📊 Aplikasi Penghitung Delta Parameter RETU & CONCHEK")
st.markdown("Unggah file CSV Anda di sidebar sebelah kiri, lalu klik tombol **Proses Laporan Sekarang**.")

# Sidebar untuk upload file
st.sidebar.header("📁 Unggah Berkas Data")
uploaded_retu = st.sidebar.file_uploader("Upload file `retu.csv`", type=["csv"])
uploaded_conchek = st.sidebar.file_uploader("Upload file `conchek.csv`", type=["csv"])
uploaded_sitelist = st.sidebar.file_uploader("Upload file `site list.xlsx`", type=["xlsx", "xls"])

# Tombol proses utama
if st.sidebar.button("🚀 Proses Laporan Sekarang", type="primary"):
    if uploaded_retu is not None and uploaded_conchek is not None:
        with st.spinner("Sedang memproses data dan menghitung delta... Mohon tunggu."):
            
            # --- LOGIKA SCRIPT UTAMA ---
            DATE_FORMAT = "%m/%d/%Y"
            CONCHEK_PARAMS = ["pMax", "dlRsBoost"]

            # Warna naik / turun (fitur 10)
            FILL_NAIK = PatternFill("solid", fgColor="C6EFCE")   # hijau
            FILL_TURUN = PatternFill("solid", fgColor="FFC7CE")  # merah

            def warna_delta(val):
                """Hijau jika delta positif, merah jika negatif, None jika nol/kosong."""
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    if val > 0:
                        return FILL_NAIK
                    if val < 0:
                        return FILL_TURUN
                return None

            def baca_csv_uploaded(uploaded_file):
                lines = []
                for line in uploaded_file.getvalue().decode("utf-8-sig", errors="ignore").splitlines():
                    lines.append(line.strip())
                if not lines:
                    raise ValueError("File kosong.")
                
                sep = ';' if ';' in lines[0] else ','
                parsed_data = []
                for line in lines:
                    if not line:
                        continue
                    row = [val.strip().strip('"').strip("'") for val in line.split(sep)]
                    parsed_data.append(row)
                    
                header = parsed_data[0]
                data = parsed_data[1:]
                
                df = pd.DataFrame(data, columns=header)
                df.columns = df.columns.str.strip().str.strip('"').str.strip("'")
                
                kolom_lower = {c.lower(): c for c in df.columns}
                if "xdate" not in df.columns:
                    if "xdate" in kolom_lower:
                        df = df.rename(columns={kolom_lower["xdate"]: "xdate"})
                    elif "date" in kolom_lower:
                        df = df.rename(columns={kolom_lower["date"]: "xdate"})
                    else:
                        raise KeyError(f"Kolom 'xdate' atau 'date' tidak ditemukan. Kolom yang ada: {list(df.columns)}")
                
                df["xdate"] = pd.to_datetime(df["xdate"], format="mixed", errors="coerce")
                return df

            def baca_sitelist_uploaded(uploaded_file):
                if uploaded_file is None:
                    return []
                df = pd.read_excel(uploaded_file)
                kolom_site = [c for c in df.columns if 'site' in str(c).lower()]
                kolom = kolom_site[0] if kolom_site else df.columns[0]
                return df[kolom].dropna().astype(str).str.strip().unique().tolist()

            # Membaca data dari ulasan web
            conchek = baca_csv_uploaded(uploaded_conchek)
            retu = baca_csv_uploaded(uploaded_retu)
            sitelist = baca_sitelist_uploaded(uploaded_sitelist)

            def proses_retu(retu_df, conchek_df=None):
                if conchek_df is not None and "MRBTS" in conchek_df.columns and "Site_ID" in conchek_df.columns:
                    peta = conchek_df.drop_duplicates("MRBTS").set_index("MRBTS")["Site_ID"]
                    retu_df["site_id"] = retu_df["MRBTS"].map(peta) if "MRBTS" in retu_df.columns else None
                else:
                    retu_df["site_id"] = None
                    
                kolom_dikenal = {"oss", "xdate", "distName", "MRBTS", "ALD", "RETU", "baseStationID",
                                 "sectorID", "minAngle", "maxAngle", "eqm", "apeqm", "version",
                                 "antModel", "antSerial", "angle", "site_id"}
                kolom_aneh = [c for c in retu_df.columns if c not in kolom_dikenal]
                if kolom_aneh and "site_id" in retu_df.columns:
                    retu_df["site_id"] = retu_df["site_id"].fillna(retu_df[kolom_aneh[0]])

                retu_df["angle"] = pd.to_numeric(retu_df["angle"], errors="coerce")
                retu_df = retu_df.sort_values(["distName", "xdate"]) if "distName" in retu_df.columns else retu_df
                retu_df["delta"] = retu_df.groupby("distName")["angle"].diff() if "distName" in retu_df.columns else 0

                if "sectorID" not in retu_df.columns:
                    retu_df["sectorID"] = "-"

                out = retu_df[["xdate", "distName", "sectorID", "RETU", "site_id", "angle", "delta"]].copy()
                out.columns = ["date", "distname", "sector_id", "retu", "site_id", "angle", "delta"]
                return out

            def proses_conchek(conchek_df):
                conchek_df = conchek_df.sort_values(["Site_ID", "LNCEL", "xdate"])
                hasil = []
                for p in CONCHEK_PARAMS:
                    if p in conchek_df.columns:
                        conchek_df[p] = pd.to_numeric(conchek_df[p], errors="coerce")
                        d = conchek_df[["xdate", "distName", "LNCEL", "Site_ID", p]].copy()
                        d["delta"] = d.groupby(["Site_ID", "LNCEL"])[p].diff()
                        d = d.rename(columns={"xdate": "date", "distName": "distname", "LNCEL": "lncel",
                                              "Site_ID": "site_id", p: "nilai"})
                        d.insert(4, "parameter", p)
                        hasil.append(d)
                if hasil:
                    return pd.concat(hasil, ignore_index=True)
                return pd.DataFrame()

            out_retu = proses_retu(retu, conchek)
            out_conchek = proses_conchek(conchek)

            if sitelist:
                out_retu = out_retu[out_retu["site_id"].isin(sitelist)]
                if not out_conchek.empty:
                    out_conchek = out_conchek[out_conchek["site_id"].isin(sitelist)]
                site_di_retu = set(out_retu["site_id"].dropna().unique())
                site_tanpa_retu = [site for site in sitelist if site not in site_di_retu]
            else:
                site_tanpa_retu = []

            wb = Workbook()
            wb.remove(wb.active)

            def label_h(tanggal, tanggal_h):
                selisih = (tanggal_h - tanggal).days
                return "H" if selisih == 0 else f"H-{selisih}"

            def buat_mendatar(df, kolom_kunci, kolom_nilai, tanggal_h):
                if df.empty:
                    return pd.DataFrame(), kolom_kunci, kolom_nilai, [], []
                
                df = df[df["date"] <= tanggal_h].copy()
                df["hari"] = df["date"].apply(lambda t: label_h(t, tanggal_h))
                tanggal_urut = sorted(df["date"].unique())
                label_urut = [label_h(t, tanggal_h) for t in tanggal_urut]

                lebar = df.pivot_table(index=kolom_kunci, columns="hari", values=kolom_nilai, aggfunc="first")
                urutan = [(v, h) for h in label_urut for v in kolom_nilai]
                lebar = lebar.reindex(columns=pd.MultiIndex.from_tuples(urutan))
                lebar = lebar.reset_index().sort_values(kolom_kunci)
                return lebar, kolom_kunci, kolom_nilai, label_urut, tanggal_urut

            def tulis_sheet(ws, lebar, kolom_kunci, kolom_nilai, label_urut, tanggal_urut):
                if lebar.empty:
                    ws.append(["Data kosong atau tidak ditemukan"])
                    return
                    
                biru = PatternFill("solid", fgColor="1F4E78")
                abu = PatternFill("solid", fgColor="D9E1F2")
                
                tebal_putih = Font(bold=True, color="FFFFFF")
                tengah = Alignment(horizontal="center", vertical="center")
                sisi = Side(style="thin", color="999999")
                garis = Border(left=sisi, right=sisi, top=sisi, bottom=sisi)

                n_kunci, n_nilai = len(kolom_kunci), len(kolom_nilai)
                for i, nama in enumerate(kolom_kunci, start=1):
                    ws.cell(row=1, column=i, value=nama)
                    ws.merge_cells(start_row=1, start_column=i, end_row=3, end_column=i)
                    c = ws.cell(row=1, column=i)
                    c.fill, c.font, c.alignment = biru, tebal_putih, tengah

                for j, (h, t) in enumerate(zip(label_urut, tanggal_urut)):
                    c0 = n_kunci + 1 + j * n_nilai
                    ws.cell(row=1, column=c0, value=h)
                    ws.cell(row=2, column=c0, value=pd.Timestamp(t).strftime(DATE_FORMAT))
                    ws.merge_cells(start_row=1, start_column=c0, end_row=1, end_column=c0 + n_nilai - 1)
                    ws.merge_cells(start_row=2, start_column=c0, end_row=2, end_column=c0 + n_nilai - 1)
                    warna = biru if h == "H" else abu
                    for k, v in enumerate(kolom_nilai):
                        ws.cell(row=3, column=c0 + k, value=v)
                    for r in (1, 2, 3):
                        for k in range(n_nilai):
                            c = ws.cell(row=r, column=c0 + k)
                            c.fill, c.font, c.alignment = warna, (tebal_putih if h == "H" else Font(bold=True)), tengah
                            
                for r in (1, 2, 3):
                    for c in range(1, n_kunci + n_nilai * len(label_urut) + 1):
                        ws.cell(row=r, column=c).border = garis

                row_idx = 4
                for baris in lebar.itertuples(index=False):
                    val_list = []
                    for x in baris:
                        if pd.isna(x):
                            val_list.append(None)
                        else:
                            val_list.append(x.item() if hasattr(x, "item") else x)
                    
                    ws.append(val_list)
                    
                    for col_idx_1based, val in enumerate(val_list, start=1):
                        if col_idx_1based > n_kunci:
                            rel_idx = (col_idx_1based - n_kunci - 1) % n_nilai
                            nama_kolom_nilai = kolom_nilai[rel_idx]
                            
                            # Fitur 10: hijau jika naik, merah jika turun
                            if nama_kolom_nilai == "delta":
                                fill = warna_delta(val)
                                if fill is not None:
                                    ws.cell(row=row_idx, column=col_idx_1based).fill = fill

                    row_idx += 1

                ws.freeze_panes = ws.cell(row=4, column=n_kunci + 1)
                ws.auto_filter.ref = f"A3:{get_column_letter(ws.max_column)}{ws.max_row}"
                
                for i in range(1, ws.max_column + 1):
                    huruf = get_column_letter(i)
                    maks = max(len(str(ws.cell(row=r, column=i).value or "")) for r in range(3, min(ws.max_row, 60) + 1))
                    ws.column_dimensions[huruf].width = min(max(10, maks + 2), 60) if i <= n_kunci else 11

            # Menggunakan tanggal aktual hari ini (Today Actual) untuk semua sheet
            tanggal_h_aktual = pd.to_datetime(datetime.date.today())

            specs = [
                ("retu", out_retu, ["site_id", "distname", "sector_id", "retu"], ["angle", "delta"])
            ]
            
            if not out_conchek.empty:
                for p in CONCHEK_PARAMS:
                    df_param = out_conchek[out_conchek["parameter"] == p].copy()
                    if not df_param.empty:
                        nama_sheet = f"conchek_{p}"
                        specs.append((nama_sheet, df_param, ["site_id", "distname", "lncel"], ["nilai", "delta"]))
            
            for nama, df, kunci, nilai in specs:
                hasil = buat_mendatar(df, kunci, nilai, tanggal_h_aktual)
                ws = wb.create_sheet(nama)
                if not df.empty:
                    tulis_sheet(ws, *hasil)
                else:
                    ws.append(["Data kosong atau tidak ditemukan"])

            if site_tanpa_retu:
                ws_missing = wb.create_sheet("Tidak Ada RETU")
                ws_missing.append(["Site_ID yang Tidak Ada di RETU"])
                c = ws_missing.cell(row=1, column=1)
                c.fill = PatternFill("solid", fgColor="C00000")
                c.font = Font(bold=True, color="FFFFFF")
                ws_missing.column_dimensions['A'].width = 35
                
                for site in sorted(site_tanpa_retu):
                    ws_missing.append([site])

            output_path = "Hasil_ChonCheck.xlsx"
            wb.save(output_path)
            
            st.success("✅ Proses Berhasil! Laporan Excel Anda sudah siap.")

            # ============================================================
            # FITUR 2: RINGKASAN DI LAYAR
            # ============================================================
            def site_berubah(df):
                """Site yang punya delta tidak nol pada tanggal <= H."""
                if df.empty:
                    return set()
                d = df[(df["date"] <= tanggal_h_aktual) & (df["delta"].fillna(0) != 0)]
                return set(d["site_id"].dropna().unique())

            semua_berubah = site_berubah(out_retu) | site_berubah(out_conchek)

            st.subheader("📋 Ringkasan")
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Baris RETU", f"{len(out_retu):,}")
            k2.metric("Baris CONCHEK", f"{len(out_conchek):,}")
            k3.metric("Site dengan perubahan", len(semua_berubah))
            k4.metric("Site tanpa RETU", len(site_tanpa_retu))

            if site_tanpa_retu:
                with st.expander("Lihat daftar site yang tidak ada di RETU"):
                    st.dataframe(
                        pd.DataFrame({"Site_ID": sorted(site_tanpa_retu)}),
                        use_container_width=True,
                        hide_index=True,
                    )

            # ============================================================
            # FITUR 3: PRATINJAU TABEL DI WEB (dengan warna naik/turun)
            # ============================================================
            def warna_sel(v):
                if pd.isna(v):
                    return ""
                if v > 0:
                    return "background-color: #C6EFCE; color: #006100"
                if v < 0:
                    return "background-color: #FFC7CE; color: #9C0006"
                return ""

            def tampilkan_tabel(df):
                if df.empty:
                    st.info("Data kosong atau tidak ditemukan.")
                    return
                tampil = df[df["date"] <= tanggal_h_aktual].copy()
                tampil["date"] = tampil["date"].dt.strftime(DATE_FORMAT)
                # Styler dibatasi ukurannya agar halaman tetap ringan
                if tampil.size <= 200000:
                    styler = tampil.style
                    fungsi_warna = getattr(styler, "map", None) or styler.applymap
                    st.dataframe(
                        fungsi_warna(warna_sel, subset=["delta"]),
                        use_container_width=True,
                        hide_index=True,
                    )
                else:
                    st.caption("Data besar, warna naik/turun hanya tampil di file Excel.")
                    st.dataframe(tampil, use_container_width=True, hide_index=True)

            st.subheader("🔍 Pratinjau Data")
            nama_tab = ["RETU"]
            if not out_conchek.empty:
                nama_tab += [f"conchek_{p}" for p in CONCHEK_PARAMS
                             if not out_conchek[out_conchek["parameter"] == p].empty]
            tabs = st.tabs(nama_tab)

            with tabs[0]:
                tampilkan_tabel(out_retu)

            for tab, nama in zip(tabs[1:], nama_tab[1:]):
                with tab:
                    p = nama.replace("conchek_", "", 1)
                    tampilkan_tabel(out_conchek[out_conchek["parameter"] == p])

            st.caption("🟩 hijau = delta naik   |   🟥 merah = delta turun")
            
            with open(output_path, "rb") as f:
                st.download_button(
                    label="📥 Unduh File Excel (Hasil_ChonCheck.xlsx)",
                    data=f,
                    file_name="Hasil_ChonCheck.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
    else:
        st.warning("⚠️ Mohon unggah file `retu.csv` dan `conchek.csv` terlebih dahulu melalui panel di sebelah kiri.")
