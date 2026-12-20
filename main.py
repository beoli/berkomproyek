import os
import json
import pandas as pd
import streamlit as st
from streamlit_js_eval import streamlit_js_eval
from functions import (CariUrutan, BuatKelompok, NomorSudahAda, CariKelompok, AmbilDaftarTemplate,
                       AmbilTemplate, DurasiKeTeks, BuatBarisAnggota, BuatTabelPreview,
                       BuatNamaLogbook, NamaFileRekap, BuatXlsx, BuatPdf, JudulKelompok,
                       AmbilLogbookKelompok, BuatRekapPdf, AmbilDaftarMatkul, NimValid)

st.set_page_config(page_title="Sistem Logbook Kerja Kelompok", layout="wide")

#semua data (kelompok, logbook, dosen) disimpan di localStorage browser masing-masing user
NAMA_PENYIMPANAN = "logbook_data"
JENIS_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


# Penyimpanan di browser
#baca data dari browser, dijalankan sekali di awal tiap kali halaman dibuka
def MuatDataBrowser():
    if "data_dimuat" in st.session_state:
        return

    perintah = ("(function() { try { return localStorage.getItem('" + NAMA_PENYIMPANAN + "') || 'kosong'; } "
                "catch (e) { return 'error'; } })()")
    isi = streamlit_js_eval(js_expressions=perintah, key="muat_data")

    #isi masih None artinya browser belum membalas, tunggu dulu
    if isi == None:
        st.info("Memuat data dari browser...")
        st.stop()

    st.session_state["kelompok"] = []
    st.session_state["logbook"] = []
    st.session_state["dosen"] = []
    st.session_state["penyimpanan_error"] = False

    if isi == "error":
        st.session_state["penyimpanan_error"] = True
    elif isi != "kosong":
        data = json.loads(isi)
        st.session_state["kelompok"] = data["kelompok"]
        st.session_state["logbook"] = data["logbook"]
        st.session_state["dosen"] = data["dosen"]

    st.session_state["data_dimuat"] = True


#tulis semua data ke browser, dijalankan di akhir setiap halaman
def SimpanDataBrowser():
    data = {"kelompok": st.session_state["kelompok"],
            "logbook": st.session_state["logbook"],
            "dosen": st.session_state["dosen"]}
    teks = json.dumps(data)
    perintah = "try { localStorage.setItem('" + NAMA_PENYIMPANAN + "', " + json.dumps(teks) + "); } catch (e) { }"
    streamlit_js_eval(js_expressions=perintah, want_output=False, key="simpan_data")


#tampilkan list berisi dict sebagai tabel, kolom No jadi nomor barisnya
def TampilkanTabel(isi_tabel):
    tabel = pd.DataFrame(isi_tabel)
    tabel = tabel.set_index("No")
    st.table(tabel)


def TombolDownload(isi_file, nama_file, jenis, kunci):
    st.download_button("Download " + nama_file, isi_file, file_name=nama_file, mime=jenis, key=kunci)


#tombol download logbook, file dibuat langsung dari data yang tersimpan
def TombolLogbook(logbook, format_export, kunci):
    kelompok = CariKelompok(st.session_state["kelompok"], logbook["nomor"])
    template = AmbilTemplate(logbook["template"])

    if format_export == "xlsx" or format_export == "both":
        isi_xlsx = BuatXlsx(kelompok, logbook["tanggal"], template, logbook["baris"])
        TombolDownload(isi_xlsx, logbook["nama_file"] + ".xlsx", JENIS_XLSX, kunci + "_xlsx")

    if format_export == "pdf" or format_export == "both":
        isi_pdf = BuatPdf(kelompok, logbook["tanggal"], template, logbook["baris"])
        TombolDownload(isi_pdf, logbook["nama_file"] + ".pdf", "application/pdf", kunci + "_pdf")


#dropdown pilih kelompok, hasilnya dict kelompok (atau None kalau belum ada kelompok)
def PilihKelompok(kunci):
    daftar = st.session_state["kelompok"]
    if len(daftar) == 0:
        st.info("Belum ada kelompok tersimpan. Input kelompok baru dulu.")
        return None

    nama_kelompok = []
    for kelompok in daftar:
        nama_kelompok.append(JudulKelompok(kelompok))

    pilihan = st.selectbox("Pilih kelompok", nama_kelompok, key=kunci)
    return daftar[CariUrutan(nama_kelompok, pilihan)]


# Menu 1: Input Kelompok Baru
def ProsesSimpanKelompok(nomor, nama, anggota):
    if nomor == "":
        st.error("Nomor kelompok harus diisi.")
        return

    if NomorSudahAda(st.session_state["kelompok"], nomor):
        st.error("Nomor kelompok " + nomor + " sudah dipakai.")
        return

    daftar_nim = []
    for orang in anggota:
        if orang["nama"] == "" or orang["nim"] == "":
            st.error("Nama dan NIM semua anggota harus diisi.")
            return

        if not NimValid(orang["nim"]):
            st.error("NIM " + orang["nim"] + " tidak valid, NIM harus 8 angka.")
            return

        if orang["nim"] in daftar_nim:
            st.error("NIM " + orang["nim"] + " dobel, tiap anggota harus punya NIM berbeda.")
            return

        daftar_nim.append(orang["nim"])

    st.session_state["kelompok"].append(BuatKelompok(nomor, nama, anggota))
    st.success("Data kelompok tersimpan.")


def MenuInputKelompok():
    st.header("Input Kelompok Baru")

    #jumlah anggota ada di luar form supaya kolom anggota langsung menyesuaikan
    jumlah = st.number_input("Jumlah anggota", min_value=1, max_value=15, value=4, step=1)

    with st.form("form_kelompok"):
        nomor = st.text_input("Nomor kelompok")
        nama = st.text_input("Nama kelompok (opsional)")

        anggota = []
        for i in range(jumlah):
            st.write("Anggota ke-" + str(i + 1))
            kotak_nama, kotak_nim = st.columns(2)
            nama_anggota = kotak_nama.text_input("Nama", key="nama_anggota_" + str(i))
            nim = kotak_nim.text_input("NIM", key="nim_anggota_" + str(i), max_chars=8)
            anggota.append({"nama": nama_anggota.strip(), "nim": nim.strip()})

        simpan = st.form_submit_button("Simpan Kelompok")

    if simpan:
        ProsesSimpanKelompok(nomor.strip(), nama.strip(), anggota)


# Menu 2: Buat Logbook
#form isian untuk 1 anggota, hasilnya dict isi kolom yang diketik
def FormAnggota(kelompok, template, i):
    anggota = kelompok["anggota"][i]
    st.write(str(i + 1) + ". " + anggota["nama"] + " (" + anggota["nim"] + ")")

    isian = {}
    kotak = st.columns(len(template["kolom_diketik"]))
    for j in range(len(template["kolom_diketik"])):
        kolom = template["kolom_diketik"][j]
        kunci = kelompok["nomor"] + "_" + template["nama"] + "_" + str(i) + "_" + kolom
        if kolom == "Durasi (jam)":
            jam = kotak[j].number_input(kolom, min_value=0.0, step=0.5, key=kunci)
            isian[kolom] = DurasiKeTeks(jam)
        else:
            isian[kolom] = kotak[j].text_input(kolom, key=kunci).strip()
    return isian


def ProsesBuatLogbook(kelompok, tanggal, template, semua_isian, format_export):
    baris_data = []
    for i in range(len(kelompok["anggota"])):
        baris = BuatBarisAnggota(kelompok["anggota"][i], template, semua_isian[i])
        baris_data.append(baris)

    # data disimpan untuk keperluan rekap (menu Rekap Logbook)
    logbook_baru = {"nomor": kelompok["nomor"], "tanggal": tanggal, "template": template["nama"],
                    "baris": baris_data,
                    "nama_file": BuatNamaLogbook(st.session_state["logbook"], kelompok, tanggal)}
    st.session_state["logbook"].append(logbook_baru)

    #hasil disimpan di session_state supaya tidak hilang waktu tombol download ditekan
    st.session_state["hasil_logbook"] = {"logbook": logbook_baru, "format": format_export}


def TampilkanHasilLogbook():
    if "hasil_logbook" not in st.session_state:
        return

    logbook = st.session_state["hasil_logbook"]["logbook"]
    format_export = st.session_state["hasil_logbook"]["format"]
    kelompok = CariKelompok(st.session_state["kelompok"], logbook["nomor"])
    template = AmbilTemplate(logbook["template"])

    st.divider()
    st.success("Logbook berhasil dibuat.")
    st.write("Kelompok : " + kelompok["nama"])
    st.write("Tanggal : " + logbook["tanggal"])
    st.write("Template : " + template["nama"])
    TampilkanTabel(BuatTabelPreview(template, logbook["baris"]))
    TombolLogbook(logbook, format_export, "unduh_hasil_" + logbook["nama_file"])


def MenuBuatLogbook():
    st.header("Buat Logbook")

    kelompok = PilihKelompok("kelompok_logbook")
    if kelompok == None:
        return

    tanggal = str(st.date_input("Tanggal", format="YYYY-MM-DD"))

    daftar_template = AmbilDaftarTemplate()
    nama_template = []
    for template in daftar_template:
        nama_template.append(template["nama"])
    pilihan_template = st.selectbox("Template", nama_template)
    template = daftar_template[CariUrutan(nama_template, pilihan_template)]

    format_export = st.radio("Format export", ["xlsx", "pdf", "both"], horizontal=True)

    st.subheader("Kontribusi anggota")
    st.caption('Ketik "-" di kolom Kontribusi kalau anggota tidak ada kontribusi, kolom lainnya otomatis diisi "-".')

    with st.form("form_logbook"):
        semua_isian = []
        for i in range(len(kelompok["anggota"])):
            semua_isian.append(FormAnggota(kelompok, template, i))
        buat = st.form_submit_button("Buat Logbook")

    if buat:
        ProsesBuatLogbook(kelompok, tanggal, template, semua_isian, format_export)

    TampilkanHasilLogbook()


# Menu 3: Lihat Logbook
def MenuLihatLogbook():
    st.header("Lihat Logbook")

    daftar = st.session_state["logbook"]
    if len(daftar) == 0:
        st.info("Belum ada logbook tersimpan.")
        return

    nama_logbook = []
    for logbook in daftar:
        nama_logbook.append(logbook["nama_file"])

    pilihan = st.selectbox("Pilih logbook", nama_logbook)
    logbook = daftar[CariUrutan(nama_logbook, pilihan)]
    kelompok = CariKelompok(st.session_state["kelompok"], logbook["nomor"])
    template = AmbilTemplate(logbook["template"])

    st.subheader(JudulKelompok(kelompok))
    st.write("Tanggal: " + logbook["tanggal"])
    TampilkanTabel(BuatTabelPreview(template, logbook["baris"]))
    TombolLogbook(logbook, "both", "unduh_lihat_" + logbook["nama_file"])


# Menu 4: Rekap Logbook
#dropdown mata kuliah TPB, atau pilih "Lainnya" untuk ketik nama dan kode sendiri
#hasilnya diisi ke info["matkul"] dan info["kode_matkul"]
def InputMatkul(info):
    daftar = AmbilDaftarMatkul()

    label = []
    for matkul in daftar:
        label.append(matkul[0] + " - " + matkul[1])
    label.append("Lainnya (ketik sendiri)")

    pilihan = st.selectbox("Mata kuliah", label)

    if pilihan == "Lainnya (ketik sendiri)":
        info["matkul"] = st.text_input("Nama mata kuliah").strip()
        info["kode_matkul"] = st.text_input("Kode mata kuliah").strip()
    else:
        matkul = daftar[CariUrutan(label, pilihan)]
        info["matkul"] = matkul[1]
        info["kode_matkul"] = matkul[0]


#dropdown dosen: pilih dari yang tersimpan, atau input nama baru
#kalau belum ada dosen tersimpan, langsung muncul input nama baru
def InputDosen():
    daftar = st.session_state["dosen"]
    if len(daftar) == 0:
        return st.text_input("Nama dosen").strip()

    pilihan = st.selectbox("Dosen", daftar + ["Input nama baru"])
    if pilihan == "Input nama baru":
        return st.text_input("Nama dosen baru").strip()
    return pilihan


def ProsesBuatRekap(kelompok, daftar_logbook, urutan_dari, urutan_sampai, info):
    if urutan_sampai < urutan_dari:
        st.error("Pilihan Sampai tidak boleh sebelum Dari.")
        return

    for nama_isian in info:
        if info[nama_isian] == "":
            st.error("Semua info mata kuliah harus diisi.")
            return

    if not os.path.exists("logo_itb.png"):
        st.error("File logo_itb.png tidak ditemukan di folder program.")
        return

    logbook_terpilih = []
    for i in range(urutan_dari, urutan_sampai + 1):
        logbook_terpilih.append(daftar_logbook[i])

    #nama dosen baru otomatis disimpan untuk pilihan berikutnya
    if info["dosen"] not in st.session_state["dosen"]:
        st.session_state["dosen"].append(info["dosen"])

    isi_pdf = BuatRekapPdf(kelompok, logbook_terpilih, info)
    st.session_state["hasil_rekap"] = {"isi": isi_pdf, "nama": NamaFileRekap(kelompok, logbook_terpilih) + ".pdf"}


def MenuRekap():
    st.header("Rekap Logbook")

    kelompok = PilihKelompok("kelompok_rekap")
    if kelompok == None:
        return

    daftar_logbook = AmbilLogbookKelompok(st.session_state["logbook"], kelompok)
    if len(daftar_logbook) == 0:
        st.info("Belum ada logbook untuk kelompok ini. Buat logbook dulu.")
        return

    nama_logbook = []
    for i in range(len(daftar_logbook)):
        nama_logbook.append(str(i + 1) + ". " + daftar_logbook[i]["tanggal"] + " (" + daftar_logbook[i]["template"] + ")")

    kotak_dari, kotak_sampai = st.columns(2)
    dari = kotak_dari.selectbox("Dari", nama_logbook)
    sampai = kotak_sampai.selectbox("Sampai", nama_logbook, index=len(nama_logbook) - 1)

    st.subheader("Info mata kuliah")
    info = {}
    InputMatkul(info)
    info["kode_kelas"] = st.text_input("Kode kelas").strip()
    info["dosen"] = InputDosen()
    info["tugas"] = st.text_input("Nama tugas").strip()

    if st.button("Buat Rekap"):
        urutan_dari = CariUrutan(nama_logbook, dari)
        urutan_sampai = CariUrutan(nama_logbook, sampai)
        ProsesBuatRekap(kelompok, daftar_logbook, urutan_dari, urutan_sampai, info)

    if "hasil_rekap" in st.session_state:
        st.divider()
        st.success("Rekap berhasil dibuat.")
        hasil = st.session_state["hasil_rekap"]
        TombolDownload(hasil["isi"], hasil["nama"], "application/pdf", "unduh_rekap")


# Halaman utama
MuatDataBrowser()

st.title("Sistem Logbook Otomatis untuk Kerja Kelompok")

if st.session_state["penyimpanan_error"]:
    st.warning("Browser ini tidak mengizinkan penyimpanan data, jadi data hilang kalau halaman ditutup.")

menu = st.sidebar.radio("Menu", ["Input Kelompok Baru", "Buat Logbook", "Lihat Logbook", "Rekap Logbook"])
st.sidebar.caption("Data tersimpan di browser ini.")

if menu == "Input Kelompok Baru":
    MenuInputKelompok()
elif menu == "Buat Logbook":
    MenuBuatLogbook()
elif menu == "Lihat Logbook":
    MenuLihatLogbook()
else:
    MenuRekap()

SimpanDataBrowser()