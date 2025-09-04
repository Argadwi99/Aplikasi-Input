import streamlit as st
from datetime import datetime
from logic import process_spj_full, process_spd_only, get_base_path
import tempfile
import os

st.set_page_config(page_title="Aplikasi SPJ & SPD", layout="wide")

st.title("📑 Aplikasi Pembuatan Dokumen SPJ & SPD")
st.write("Aplikasi ini membantu Anda menghasilkan dokumen **SPJ Lengkap** dan **SPD (Belakang & Isi)** otomatis dari template Excel.")

st.markdown("---")

# ======================
# PENJELASAN ALUR
# ======================
st.subheader("🔄 Alur Penggunaan")
with st.expander("Lihat Penjelasan Alur", expanded=True):
    st.markdown("""
    1. **Isi Data Umum**  
       Masukkan informasi kegiatan: deskripsi pembayaran, nomor bukti, akun, sumber dana, program, lokasi, tempat berangkat, tempat tujuan, dan alat angkut.

    2. **Tambahkan Data Pegawai**  
       Input data pegawai: nama, NIP, pangkat/golongan, jabatan, instansi, nomor surat tugas, kota tujuan, tanggal berangkat, tiba, kembali, serta biaya transportasi/penginapan.  
       - Sistem otomatis menghitung **lama perjalanan** dan **uang harian**.
       - Total per pegawai akan dijumlahkan otomatis.

    3. **Pilih Mode Output**  
       - **Gabungan** → menghasilkan 1 file Excel berisi SPJ lengkap + SPD.  
       - **Terpisah** → menghasilkan 2 file: SPJ Lengkap dan SPD Only.

    4. **Download File**  
       Klik tombol **Generate & Download** untuk mengunduh hasil Excel.
    """)

st.markdown("---")

# ======================
# INPUT FORM
# ======================
st.header("📝 Input Data")

# Tab untuk SPJ dan SPD
tab1, tab2 = st.tabs(["SPJ Lengkap", "SPD (Belakang & Isi)"])

# ------------------
# Tab SPJ
# ------------------
with tab1:
    st.subheader("📋 Data Umum SPJ")
    col1, col2 = st.columns(2)

    with col1:
        deskripsi = st.text_input("Deskripsi Pembayaran", "Perjalanan Dinas dalam rangka ...")
        no_bukti = st.text_input("Nomor Bukti (Kwitansi)")
        akun = st.text_input("Mata Anggaran / Akun")
        sumber_dana = st.text_input("Sumber Dana")
        program = st.text_input("Program, Kegiatan, Output")

    with col2:
        lokasi = st.text_input("Lokasi Dokumen", "Semarang")
        tempat_berangkat = st.text_input("Tempat Berangkat", "Semarang")
        tempat_tujuan = st.text_input("Tempat Tujuan")
        keterangan_lain = st.text_input("Keterangan Lain", "-")
        alat_angkut = st.selectbox("Alat Angkut", ["Kendaraan Dinas", "Angkutan Umum"])

    st.subheader("👥 Data Pegawai SPJ")
    spj_participants = []
    with st.form("form_spj"):
        nama = st.text_input("Nama")
        nip = st.text_input("NIP")
        gol = st.text_input("Pangkat/Golongan")
        jab = st.text_input("Jabatan")
        inst = st.text_input("Instansi")
        no_st = st.text_input("No. Surat Tugas")
        kota = st.text_input("Kota Tujuan")
        tgl_brgkt = st.date_input("Tanggal Berangkat", datetime.today())
        tgl_tiba = st.date_input("Tanggal Tiba", datetime.today())
        tgl_kembali = st.date_input("Tanggal Kembali", datetime.today())
        penginapan = st.number_input("Biaya Penginapan", 0)
        transport = st.number_input("Biaya Transportasi", 0)

        submitted = st.form_submit_button("➕ Tambahkan Pegawai ke SPJ")
        if submitted:
            lama_hari = (tgl_kembali - tgl_brgkt).days + 1
            harian = lama_hari * 100000
            total_person = harian + penginapan + transport
            spj_participants.append({
                "nama": nama, "nip": nip, "golongan": gol, "jabatan": jab, "instansi": inst,
                "no_surat_tugas": no_st, "tujuan": kota,
                "tgl_berangkat": datetime.combine(tgl_brgkt, datetime.min.time()),
                "tgl_tiba": datetime.combine(tgl_tiba, datetime.min.time()),
                "tgl_kembali": datetime.combine(tgl_kembali, datetime.min.time()),
                "lama_hari": lama_hari, "harian": harian,
                "penginapan": penginapan, "transport": transport,
                "total_person": total_person
            })
            st.success(f"Pegawai {nama} ditambahkan.")

# ------------------
# Tab SPD
# ------------------
with tab2:
    st.subheader("📋 Data Umum SPD")
    col1, col2 = st.columns(2)

    with col1:
        deskripsi_spd = st.text_input("Deskripsi Pembayaran SPD")
        no_bukti_spd = st.text_input("Nomor SPD")
        akun_spd = st.text_input("Mata Anggaran / Akun SPD")
        sumber_dana_spd = st.text_input("Sumber Dana SPD")
        program_spd = st.text_input("Program, Kegiatan, Output SPD")

    with col2:
        lokasi_spd = st.text_input("Lokasi Dokumen SPD", "Semarang")
        tempat_berangkat_spd = st.text_input("Tempat Berangkat SPD", "Semarang")
        tempat_tujuan_spd = st.text_input("Tempat Tujuan SPD")
        keterangan_lain_spd = st.text_input("Keterangan Lain SPD", "-")
        alat_angkut_spd = st.selectbox("Alat Angkut SPD", ["Kendaraan Dinas", "Angkutan Umum"])

    st.subheader("👥 Data Pegawai SPD")
    spd_participants = []
    with st.form("form_spd"):
        nama = st.text_input("Nama SPD")
        nip = st.text_input("NIP SPD")
        gol = st.text_input("Pangkat/Golongan SPD")
        jab = st.text_input("Jabatan SPD")
        inst = st.text_input("Instansi SPD")
        no_st = st.text_input("No. Surat Tugas SPD")
        kota = st.text_input("Kota Tujuan SPD")
        tgl_brgkt = st.date_input("Tanggal Berangkat SPD", datetime.today())
        tgl_tiba = st.date_input("Tanggal Tiba SPD", datetime.today())
        tgl_kembali = st.date_input("Tanggal Kembali SPD", datetime.today())
        penginapan = st.number_input("Biaya Penginapan SPD", 0)
        transport = st.number_input("Biaya Transportasi SPD", 0)

        submitted = st.form_submit_button("➕ Tambahkan Pegawai ke SPD")
        if submitted:
            lama_hari = (tgl_kembali - tgl_brgkt).days + 1
            harian = lama_hari * 100000
            total_person = harian + penginapan + transport
            spd_participants.append({
                "nama": nama, "nip": nip, "golongan": gol, "jabatan": jab, "instansi": inst,
                "no_surat_tugas": no_st, "tujuan": kota,
                "tgl_berangkat": datetime.combine(tgl_brgkt, datetime.min.time()),
                "tgl_tiba": datetime.combine(tgl_tiba, datetime.min.time()),
                "tgl_kembali": datetime.combine(tgl_kembali, datetime.min.time()),
                "lama_hari": lama_hari, "harian": harian,
                "penginapan": penginapan, "transport": transport,
                "total_person": total_person
            })
            st.success(f"Pegawai {nama} ditambahkan.")

st.markdown("---")

# ======================
# OUTPUT FILE
# ======================
st.header("📤 Generate Dokumen")

col1, col2 = st.columns(2)

with col1:
    if st.button("📦 Generate Gabungan (SPJ + SPD)"):
        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
            ok = process_spj_full(
                tmp.name,
                {"deskripsi": deskripsi, "no_bukti": no_bukti, "akun": akun, "sumber_dana": sumber_dana,
                 "program": program, "lokasi": lokasi, "tempat_berangkat": tempat_berangkat,
                 "tempat_tujuan": tempat_tujuan, "keterangan_lain": keterangan_lain, "alat_angkut": alat_angkut},
                spj_participants,
                get_base_path(),
                spd_general={"deskripsi": deskripsi_spd, "no_bukti": no_bukti_spd, "akun": akun_spd,
                             "sumber_dana": sumber_dana_spd, "program": program_spd, "lokasi": lokasi_spd,
                             "tempat_berangkat": tempat_berangkat_spd, "tempat_tujuan": tempat_tujuan_spd,
                             "keterangan_lain": keterangan_lain_spd, "alat_angkut": alat_angkut_spd},
                spd_participants=spd_participants
            )
            if ok:
                st.success("File gabungan berhasil dibuat!")
                st.download_button("⬇️ Download Gabungan", data=open(tmp.name, "rb").read(),
                                   file_name="SPJ_Lengkap_Perjalanan_Dinas.xlsx")

with col2:
    if st.button("📑 Generate SPD Only"):
        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
            ok = process_spd_only(
                tmp.name,
                {"deskripsi": deskripsi_spd, "no_bukti": no_bukti_spd, "akun": akun_spd,
                 "sumber_dana": sumber_dana_spd, "program": program_spd, "lokasi": lokasi_spd,
                 "tempat_berangkat": tempat_berangkat_spd, "tempat_tujuan": tempat_tujuan_spd,
                 "keterangan_lain": keterangan_lain_spd, "alat_angkut": alat_angkut_spd},
                spd_participants,
                get_base_path()
            )
            if ok:
                st.success("File SPD Only berhasil dibuat!")
                st.download_button("⬇️ Download SPD Only", data=open(tmp.name, "rb").read(),
                                   file_name="SPD_Belakang_Isi.xlsx")
