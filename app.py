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

            # ============================================================
            # RINGKASAN (dipakai untuk tampilan layar dan sheet Excel "summary")
            # ============================================================
            retu_sd_h = out_retu[out_retu["date"] <= tanggal_h_aktual]
            kunci_baris = ["site_id", "distname"]

            # Baris RETU yang punya delta tidak nol
            baris_berubah = (
                retu_sd_h[retu_sd_h["delta"].fillna(0) != 0][kunci_baris].drop_duplicates()
            )
            site_retu_berubah = set(baris_berubah["site_id"].dropna().unique())

            # Baris RETU dengan angle di atas 60 pada hari terakhir data
            tgl_terakhir = retu_sd_h["date"].max() if not retu_sd_h.empty else None
            if tgl_terakhir is not None:
                baris_60 = retu_sd_h[
                    (retu_sd_h["date"] == tgl_terakhir) & (retu_sd_h["angle"] > 60)
                ][kunci_baris].drop_duplicates()
            else:
                baris_60 = pd.DataFrame(columns=kunci_baris)
            site_angle_60 = set(baris_60["site_id"].dropna().unique())

            total_site_retu = retu_sd_h["site_id"].dropna().nunique()
            label_tgl = tgl_terakhir.strftime(DATE_FORMAT) if tgl_terakhir is not None else "-"

            ringkasan = [
                ("Jumlah site Tuning", total_site_retu),
                ("Site dengan DELTA RETU", len(site_retu_berubah)),
                (f"Site angle > 60 ({label_tgl})", len(site_angle_60)),
                ("Site tidak ada di dump RETU", len(site_tanpa_retu)),
            ]

            ws_sum = wb.create_sheet("summary", 0)  # sheet pertama
            ws_sum.append(["Keterangan", "Jumlah"])
            for label, nilai_ringkas in ringkasan:
                ws_sum.append([label, nilai_ringkas])
            ws_sum.append([])
            ws_sum.append(["Tanggal H", tanggal_h_aktual.strftime(DATE_FORMAT)])
            ws_sum.append(["Hari terakhir data", label_tgl])

            for c in (1, 2):
                cell = ws_sum.cell(row=1, column=c)
                cell.fill = PatternFill("solid", fgColor="1F4E78")
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            sisi_sum = Side(style="thin", color="999999")
            for r in range(1, ws_sum.max_row + 1):
                if ws_sum.cell(row=r, column=1).value is None:
                    continue
                for c in (1, 2):
                    ws_sum.cell(row=r, column=c).border = Border(
                        left=sisi_sum, right=sisi_sum, top=sisi_sum, bottom=sisi_sum
                    )
                ws_sum.cell(row=r, column=2).alignment = Alignment(horizontal="center")
            ws_sum.column_dimensions["A"].width = 38
            ws_sum.column_dimensions["B"].width = 16

            # --- Daftar detail di sheet summary (di sebelah kanan, mulai kolom D) ---
            kolom_daftar = ["site_id", "distname", "sector_id", "retu", "date", "angle", "delta"]
            judul_kolom = ["Site_ID", "distname", "sector_id", "retu", "tanggal", "angle", "delta"]

            df_daftar_delta = (
                retu_sd_h[retu_sd_h["delta"].fillna(0) != 0][kolom_daftar]
                .sort_values(["site_id", "distname", "date"])
            )
            if tgl_terakhir is not None:
                df_daftar_60 = (
                    retu_sd_h[(retu_sd_h["date"] == tgl_terakhir) & (retu_sd_h["angle"] > 60)][kolom_daftar]
                    .sort_values(["site_id", "distname"])
                )
            else:
                df_daftar_60 = pd.DataFrame(columns=kolom_daftar)

            def tulis_daftar(judul, df, baris_awal, kolom_awal=4):
                biru_d = PatternFill("solid", fgColor="1F4E78")
                garis_d = Border(left=sisi_sum, right=sisi_sum, top=sisi_sum, bottom=sisi_sum)
                ws_sum.cell(row=baris_awal, column=kolom_awal, value=judul).font = Font(bold=True, size=12)
                r = baris_awal + 1
                for i, nama in enumerate(judul_kolom):
                    c = ws_sum.cell(row=r, column=kolom_awal + i, value=nama)
                    c.fill, c.font, c.border = biru_d, Font(bold=True, color="FFFFFF"), garis_d
                    c.alignment = Alignment(horizontal="center")
                r += 1
                if df.empty:
                    ws_sum.cell(row=r, column=kolom_awal, value="(tidak ada)")
                    return r + 2
                for baris in df.itertuples(index=False):
                    for i, x in enumerate(baris):
                        if pd.isna(x):
                            x = None
                        elif kolom_daftar[i] == "date":
                            x = pd.Timestamp(x).strftime(DATE_FORMAT)
                        elif hasattr(x, "item"):
                            x = x.item()
                        c = ws_sum.cell(row=r, column=kolom_awal + i, value=x)
                        c.border = garis_d
                        if kolom_daftar[i] == "delta":
                            fill = warna_delta(x)
                            if fill is not None:
                                c.fill = fill
                    r += 1
                return r + 2

            baris_berikut = tulis_daftar("Site dengan DELTA RETU", df_daftar_delta, 1)
            tulis_daftar(f"Site angle > 60 pada hari terakhir ({label_tgl})", df_daftar_60, baris_berikut)

            for huruf, lebar_kol in zip("CDEFGHIJ", [3, 14, 58, 24, 8, 12, 8, 8]):
                ws_sum.column_dimensions[huruf].width = lebar_kol

            output_path = "Hasil_ChonCheck.xlsx"
            wb.save(output_path)
            
            st.success("✅ Proses Berhasil! Laporan Excel Anda sudah siap.")

            # ============================================================
            # RINGKASAN DI LAYAR (hanya jumlah site)
            # ============================================================
            st.subheader("📋 Ringkasan")
            for kolom, (label, nilai_ringkas) in zip(st.columns(len(ringkasan)), ringkasan):
                kolom.metric(label, nilai_ringkas)

            # ============================================================
            # TABEL BERTANGGAL (dipakai untuk kedua pratinjau)
            # ============================================================
            def warna_sel(v):
                if pd.isna(v):
                    return ""
                if v > 0:
                    return "background-color: #C6EFCE; color: #006100"
                if v < 0:
                    return "background-color: #FFC7CE; color: #9C0006"
                return ""

            def format_sel(v):
                if pd.isna(v):
                    return ""
                if isinstance(v, (int, float)):
                    return f"{v:g}"
                return str(v)

            def pewarna_delta(data):
                gaya = pd.DataFrame("", index=data.index, columns=data.columns)
                for col in data.columns:
                    if col[1] == "delta":
                        gaya[col] = data[col].map(warna_sel)
                return gaya

            def tampilkan_tabel_tanggal(df):
                lebar, kunci, nilai, label_urut, tanggal_urut = buat_mendatar(
                    df, ["site_id", "distname", "sector_id", "retu"], ["angle", "delta"], tanggal_h_aktual
                )
                if lebar.empty:
                    st.info("Data kosong atau tidak ditemukan.")
                    return

                # Header dua tingkat: H-n (tanggal) di atas, angle/delta di bawah
                peta_tanggal = {h: pd.Timestamp(t).strftime(DATE_FORMAT)
                                for h, t in zip(label_urut, tanggal_urut)}
                kolom_baru = []
                for nama_nilai, hari in lebar.columns:
                    if hari == "":
                        kolom_baru.append((nama_nilai, ""))
                    else:
                        kolom_baru.append((f"{hari} ({peta_tanggal[hari]})", nama_nilai))
                tampil = lebar.copy()
                tampil.columns = pd.MultiIndex.from_tuples(kolom_baru)

                st.dataframe(
                    tampil.style.apply(pewarna_delta, axis=None).format(format_sel),
                    use_container_width=True,
                    hide_index=True,
                )

            # ============================================================
            # PRATINJAU 1: RETU yang ada perubahan (delta)
            # ============================================================
            st.subheader("🔍 RETU dengan Perubahan (Delta)")
            if baris_berubah.empty:
                st.info("Tidak ada RETU dengan perubahan (delta).")
            else:
                tampilkan_tabel_tanggal(out_retu.merge(baris_berubah, on=kunci_baris))
                st.caption("🟩 hijau = delta naik   |   🟥 merah = delta turun")

            # ============================================================
            # PRATINJAU 2: RETU dengan angle di atas 60 pada hari terakhir
            # ============================================================
            st.subheader(f"📐 RETU dengan Angle di Atas 60 (hari terakhir: {label_tgl})")
            if baris_60.empty:
                st.info("Tidak ada RETU dengan angle di atas 60 pada hari terakhir.")
            else:
                tampilkan_tabel_tanggal(out_retu.merge(baris_60, on=kunci_baris))

            with open(output_path, "rb") as f:
                st.download_button(
                    label="📥 Unduh File Excel (Hasil_ChonCheck.xlsx)",
                    data=f,
                    file_name="Hasil_ChonCheck.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
    else:
        st.warning("⚠️ Mohon unggah file `retu.csv` dan `conchek.csv` terlebih dahulu melalui panel di sebelah kiri.")
