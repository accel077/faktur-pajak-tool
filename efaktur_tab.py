"""Isi tab 'e-Faktur → Coretax': CSV e-Faktur menjadi Excel upload Coretax."""
from decimal import Decimal

import pandas as pd
import streamlit as st

import converter as cv

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def render(k):
    """k = nomor uploader (efk_uploader_key) supaya tombol Clear All ikut mereset input."""
    with st.expander("Pengaturan lanjutan (opsional)"):
        threshold = st.number_input(
            "Batas harga satuan untuk konversi karton (Rp)", min_value=0, value=120000, step=1000,
            key=f"efk_thr_{k}",
            help="Harga CSV di atas batas ini dibagi QTY/KARTON dan jumlahnya dikali QTY/KARTON.",
        )
        master_file = st.file_uploader(
            "Master pembeli (CSV kolom: nama,npwp)", type=["csv"], key=f"efk_master_{k}",
            help="Dipakai bila NPWP di CSV e-Faktur rusak (mis. 5.38009E+14).",
        )

    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown("**1. Rekap kode barang**")
        barang_file = st.file_uploader(
            "Excel (.xlsx): NAMA BARANG, Kode Barang Jasa, QTY/KARTON", type=["xlsx"],
            key=f"efk_barang_{k}",
        )
    with c2:
        st.markdown("**2. NPWP penjual**")
        seller_in = st.text_input("NPWP penjual (16 digit)", placeholder="0020167250046000",
                                  max_chars=24, key=f"efk_npwp_{k}")
    with c3:
        st.markdown("**3. CSV e-Faktur**")
        csv_file = st.file_uploader("File CSV e-Faktur", type=["csv"], key=f"efk_csv_{k}")

    if not (barang_file and seller_in.strip() and csv_file):
        st.info("Lengkapi ketiga input di atas untuk memulai konversi.")
        return

    try:
        seller = cv.normalize_npwp(seller_in)
    except ValueError as e:
        st.error(f"NPWP penjual tidak valid: {e}")
        return
    try:
        barang_bytes = barang_file.getvalue()
        barang = cv.read_barang(barang_bytes)
    except Exception as e:
        st.error(f"Rekap kode barang tidak bisa dibaca: {e}")
        return
    master = {}
    if master_file is not None:
        try:
            master = cv.read_master(master_file.getvalue())
        except Exception as e:
            st.error(f"Master pembeli tidak bisa dibaca: {e}")
            return

    args = dict(csv_bytes=csv_file.getvalue(), barang=barang, seller_npwp=seller,
                master=master, threshold=Decimal(threshold))
    try:
        res = cv.convert(**args)
    except Exception as e:
        st.error(f"Gagal membaca CSV e-Faktur: {e}")
        return

    barang_extra, npwp_extra, added_rows = {}, {}, []

    if res.missing_barang:
        st.warning(f"{len(res.missing_barang)} nama barang belum ada di rekap kode barang. "
                   "Isi kode dan QTY/KARTON di tabel ini.")
        df = pd.DataFrame({
            "Nama barang": list(res.missing_barang.values()),
            "Kode Barang Jasa": [""] * len(res.missing_barang),
            "QTY/KARTON": [None] * len(res.missing_barang),
        })
        edited = st.data_editor(
            df, key=f"efk_ed_barang_{k}", hide_index=True, disabled=["Nama barang"],
            column_config={
                "Kode Barang Jasa": st.column_config.TextColumn(help="Tulis apa adanya, mis. 000000"),
                "QTY/KARTON": st.column_config.NumberColumn(min_value=1, step=1),
            },
        )
        for _, r in edited.iterrows():
            kode = str(r["Kode Barang Jasa"] or "").strip()
            qty = r["QTY/KARTON"]
            if kode and pd.notna(qty) and int(qty) >= 1:
                barang_extra[cv.norm(r["Nama barang"])] = (kode, int(qty))
                added_rows.append((r["Nama barang"], kode, int(qty)))

    if res.bad_npwp:
        st.warning(f"NPWP di CSV rusak untuk {len(res.bad_npwp)} pembeli (biasanya akibat Excel). "
                   "Isi NPWP 16 digit di tabel ini.")
        dfn = pd.DataFrame({"Nama pembeli": list(res.bad_npwp.values()),
                            "NPWP (16 digit)": [""] * len(res.bad_npwp)})
        edn = st.data_editor(dfn, key=f"efk_ed_npwp_{k}", hide_index=True, disabled=["Nama pembeli"])
        for _, r in edn.iterrows():
            v = str(r["NPWP (16 digit)"] or "").strip()
            if v:
                try:
                    npwp_extra[cv.norm(r["Nama pembeli"])] = cv.normalize_npwp(v)
                except ValueError:
                    st.error(f"NPWP untuk {r['Nama pembeli']} harus 16 digit.")

    if barang_extra or npwp_extra:
        res = cv.convert(**args, barang_extra=barang_extra, npwp_extra=npwp_extra)

    if not res.ok:
        return

    st.success(f"Selesai: {res.n_faktur} faktur, {len(res.report)} baris barang.")
    for n in res.notes:
        st.info(n)
    rep = pd.DataFrame(res.report)
    if rep["Selisih DPP"].any():
        st.warning("Ada baris dengan selisih DPP lebih dari Rp0,01 dibanding CSV "
                   "(ditandai di kolom Selisih DPP).")
    st.dataframe(rep, hide_index=True)

    d1, d2 = st.columns(2)
    with d1:
        st.download_button("⬇️ Unduh Excel Coretax", data=res.xlsx, file_name=res.filename,
                           mime=XLSX_MIME, type="primary", key=f"efk_dl_{k}")
    with d2:
        if added_rows:
            st.download_button(
                "⬇️ Unduh rekap kode barang yang diperbarui",
                data=cv.append_barang(barang_bytes, added_rows),
                file_name=barang_file.name, mime=XLSX_MIME, key=f"efk_dl_barang_{k}",
                help="Berisi barang baru yang barusan Anda isi, supaya tidak perlu mengisi ulang.",
            )
