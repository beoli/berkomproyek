import os
import json
import pandas as pd
import streamlit as st
from streamlit_js_eval import streamlit_js_eval
from functions import (CariUrutan, BuatKelompok, NomorSudahAda, CariKelompok, AmbilDaftarTemplate,
                       AmbilTemplate, DurasiKeTeks, BuatSemuaBaris, BuatNamaLogbook, NamaFileRekap,
                       BuatXlsx, BuatPdf, JudulKelompok, AmbilLogbookKelompok, AmbilRentangLogbook,
                       BuatRekapPdf, AmbilDaftarMatkul, NimValid, PdfKeGambar, BacaGridXlsx)

st.set_page_config(page_title="Sistem Logbook Kerja Kelompok", layout="wide")

#semua data (kelompok, logbook, dosen) disimpan di localStorage browser masing-masing user
NAMA_PENYIMPANAN = "logbook_data"
JENIS_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DAFTAR_MENU = ["Input Kelompok Baru", "Buat Logbook", "Lihat Logbook", "Rekap Logbook"]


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


# Bagian tampilan yang dipakai banyak menu
#tampilkan pdf sebagai gambar per halaman (arahkan mouse ke gambar, klik ikon di pojok untuk memperbesar)
#lebar = 0 artinya ikut lebar kolom
def TampilkanPreviewPdf(isi_pdf, lebar):
    for gambar in PdfKeGambar(isi_pdf):
        with st.container(border=True):
            if lebar == 0:
                st.image(gambar)
            else:
                st.image(gambar, width=lebar)


#warnai kolom NIM yang salah: merah tua = NIM dobel, merah muda = NIM bukan 8 angka
#isi kedua list = urutan anggota (mulai dari 0)
def WarnaiKolomNim(nim_merah_tua, nim_merah_muda):
    css = ""

    for i in nim_merah_muda:
        css = css + ".st-key-nim_anggota_" + str(i) + " [data-testid='stTextInputRootElement'], "
        css = css + ".st-key-nim_anggota_" + str(i) + " input "
        css = css + "{ background-color: #FFCDD2 !important; color: #000000 !important; } "

    #merah tua ditulis setelah merah muda supaya menang kalau NIM-nya dobel dan juga tidak valid
    for i in nim_merah_tua:
        css = css + ".st-key-nim_anggota_" + str(i) + " [data-testid='stTextInputRootElement'], "
        css = css + ".st-key-nim_anggota_" + str(i) + " input "
        css = css + "{ background-color: #8B0000 !important; color: #FFFFFF !important; } "

    if css != "":
        st.markdown("<style>" + css + "</style>", unsafe_allow_html=True)

#tampilan seperti Excel: kolom diberi huruf A, B, C dan baris diberi nomor 1, 2, 3
def TampilkanGridExcel(grid):
    huruf = []
    for i in range(len(grid[0])):
        huruf.append(chr(65 + i))

    tabel = pd.DataFrame(grid, columns=huruf, index=range(1, len(grid) + 1))
    st.dataframe(tabel)


def TombolDownload(isi_file, nama_file, jenis, kunci):
    st.download_button("Unduh " + nama_file, isi_file, file_name=nama_file, mime=jenis, key=kunci)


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
    daftar_error = []
    nim_merah_tua = []
    nim_merah_muda = []

    if nomor == "":
        daftar_error.append("Nomor kelompok harus diisi.")
    elif NomorSudahAda(st.session_state["kelompok"], nomor):
        daftar_error.append("Nomor kelompok " + nomor + " sudah dipakai.")

    for i in range(len(anggota)):
        if anggota[i]["nama"] == "":
            daftar_error.append("Anggota ke-" + str(i + 1) + ": nama harus diisi.")

        if not NimValid(anggota[i]["nim"]):
            nim_merah_muda.append(i)
            daftar_error.append("Anggota ke-" + str(i + 1) + ": NIM harus 8 angka.")

    # cek NIM dobel, tiap pasangan anggota dicek satu kali
    for i in range(len(anggota)):
        for j in range(i + 1, len(anggota)):
            if anggota[i]["nim"] != "" and anggota[i]["nim"] == anggota[j]["nim"]:
                daftar_error.append("Anggota ke-" + str(i + 1) + " dan ke-" + str(j + 1) + ": NIM " + anggota[i]["nim"] + " dobel.")
                if i not in nim_merah_tua:
                    nim_merah_tua.append(i)
                if j not in nim_merah_tua:
                    nim_merah_tua.append(j)

    # ada error: tampilkan semuanya (1 kotak per error) dan warnai kolom NIM yang salah
    if len(daftar_error) > 0:
        for pesan in daftar_error:
            st.error(pesan)
        WarnaiKolomNim(nim_merah_tua, nim_merah_muda)
        return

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
#isian untuk 1 anggota, hasilnya dict isi kolom yang diketik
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


def ProsesBuatLogbook(kelompok, tanggal, template, baris_data, format_export):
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
    kunci = "unduh_hasil_" + logbook["nama_file"]

    st.divider()
    st.success("Logbook tersimpan: " + logbook["nama_file"])

    if format_export == "xlsx" or format_export == "both":
        isi_xlsx = BuatXlsx(kelompok, logbook["tanggal"], template, logbook["baris"])
        TombolDownload(isi_xlsx, logbook["nama_file"] + ".xlsx", JENIS_XLSX, kunci + "_xlsx")

    if format_export == "pdf" or format_export == "both":
        isi_pdf = BuatPdf(kelompok, logbook["tanggal"], template, logbook["baris"])
        TombolDownload(isi_pdf, logbook["nama_file"] + ".pdf", "application/pdf", kunci + "_pdf")


#kolom_preview = kiri (preview pdf), kolom_input = tengah (isian)
def MenuBuatLogbook(kolom_preview, kolom_input):
    with kolom_input:
        st.header("Buat Logbook")
        kelompok = PilihKelompok("kelompok_logbook")

    if kelompok == None:
        with kolom_preview:
            st.info("Preview PDF muncul di sini setelah ada kelompok.")
        return

    with kolom_input:
        tanggal = str(st.date_input("Tanggal", format="YYYY-MM-DD"))

        daftar_template = AmbilDaftarTemplate()
        nama_template = []
        for template in daftar_template:
            nama_template.append(template["nama"])
        pilihan_template = st.selectbox("Template", nama_template)
        template = daftar_template[CariUrutan(nama_template, pilihan_template)]

        st.subheader("Kontribusi anggota")
        st.caption('Ketik "-" di kolom Kontribusi kalau anggota tidak ada kontribusi, kolom lainnya otomatis diisi "-".')

        semua_isian = []
        for i in range(len(kelompok["anggota"])):
            semua_isian.append(FormAnggota(kelompok, template, i))
        baris_data = BuatSemuaBaris(kelompok, template, semua_isian)

        format_export = st.radio("Format export", ["xlsx", "pdf", "both"], horizontal=True)
        if st.button("Simpan Logbook"):
            ProsesBuatLogbook(kelompok, tanggal, template, baris_data, format_export)

        TampilkanHasilLogbook()

    with kolom_preview:
        st.subheader("Preview PDF")
        TampilkanPreviewPdf(BuatPdf(kelompok, tanggal, template, baris_data), 0)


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
    st.caption(JudulKelompok(kelompok) + " | " + logbook["tanggal"] + " | " + template["nama"])

    isi_pdf = BuatPdf(kelompok, logbook["tanggal"], template, logbook["baris"])
    isi_xlsx = BuatXlsx(kelompok, logbook["tanggal"], template, logbook["baris"])

    tab_pdf, tab_excel = st.tabs(["Tampilan PDF", "Tampilan Excel"])

    with tab_pdf:
        TombolDownload(isi_pdf, logbook["nama_file"] + ".pdf", "application/pdf", "unduh_lihat_pdf")
        TampilkanPreviewPdf(isi_pdf, 650)

    with tab_excel:
        TombolDownload(isi_xlsx, logbook["nama_file"] + ".xlsx", JENIS_XLSX, "unduh_lihat_xlsx")
        TampilkanGridExcel(BacaGridXlsx(isi_xlsx))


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

    logbook_terpilih = AmbilRentangLogbook(daftar_logbook, urutan_dari, urutan_sampai)

    #nama dosen baru otomatis disimpan untuk pilihan berikutnya
    if info["dosen"] not in st.session_state["dosen"]:
        st.session_state["dosen"].append(info["dosen"])

    isi_pdf = BuatRekapPdf(kelompok, logbook_terpilih, info)
    st.session_state["hasil_rekap"] = {"isi": isi_pdf, "nama": NamaFileRekap(kelompok, logbook_terpilih) + ".pdf"}


def TampilkanHasilRekap():
    if "hasil_rekap" not in st.session_state:
        return

    hasil = st.session_state["hasil_rekap"]
    st.divider()
    st.success("Rekap berhasil dibuat.")
    TombolDownload(hasil["isi"], hasil["nama"], "application/pdf", "unduh_rekap")


#preview rekap, langsung berubah waktu pilihan atau isian diubah
def TampilkanPreviewRekap(kelompok, daftar_logbook, urutan_dari, urutan_sampai, info):
    if urutan_sampai < urutan_dari:
        st.warning("Pilihan Sampai tidak boleh sebelum Dari.")
        return

    if not os.path.exists("logo_itb.png"):
        st.error("File logo_itb.png tidak ditemukan di folder program.")
        return

    logbook_terpilih = AmbilRentangLogbook(daftar_logbook, urutan_dari, urutan_sampai)
    TampilkanPreviewPdf(BuatRekapPdf(kelompok, logbook_terpilih, info), 0)


def MenuRekap(kolom_preview, kolom_input):
    with kolom_input:
        st.header("Rekap Logbook")
        kelompok = PilihKelompok("kelompok_rekap")

    if kelompok == None:
        with kolom_preview:
            st.info("Preview PDF muncul di sini setelah ada kelompok.")
        return

    daftar_logbook = AmbilLogbookKelompok(st.session_state["logbook"], kelompok)
    if len(daftar_logbook) == 0:
        with kolom_input:
            st.info("Belum ada logbook untuk kelompok ini. Buat logbook dulu.")
        with kolom_preview:
            st.info("Preview PDF muncul di sini setelah ada logbook.")
        return

    nama_logbook = []
    for i in range(len(daftar_logbook)):
        nama_logbook.append(str(i + 1) + ". " + daftar_logbook[i]["tanggal"] + " (" + daftar_logbook[i]["template"] + ")")

    with kolom_input:
        kotak_dari, kotak_sampai = st.columns(2)
        dari = kotak_dari.selectbox("Dari", nama_logbook)
        sampai = kotak_sampai.selectbox("Sampai", nama_logbook, index=len(nama_logbook) - 1)
        urutan_dari = CariUrutan(nama_logbook, dari)
        urutan_sampai = CariUrutan(nama_logbook, sampai)

        st.subheader("Info mata kuliah")
        info = {}
        InputMatkul(info)
        info["dosen"] = InputDosen()
        info["tugas"] = st.text_input("Nama tugas").strip()

        if st.button("Buat Rekap"):
            ProsesBuatRekap(kelompok, daftar_logbook, urutan_dari, urutan_sampai, info)

        TampilkanHasilRekap()

    with kolom_preview:
        st.subheader("Preview PDF")
        TampilkanPreviewRekap(kelompok, daftar_logbook, urutan_dari, urutan_sampai, info)


# Halaman utama
MuatDataBrowser()

st.title("Sistem Logbook Otomatis untuk Kerja Kelompok")

if st.session_state["penyimpanan_error"]:
    st.warning("Browser ini tidak mengizinkan penyimpanan data, jadi data hilang kalau halaman ditutup.")

#menu yang dipilih dibaca dulu supaya susunan kolomnya bisa disesuaikan
menu = DAFTAR_MENU[0]
if "menu" in st.session_state:
    menu = st.session_state["menu"]

#menu selalu di kolom paling kanan
#Buat Logbook dan Rekap Logbook punya kolom preview di kiri, menu lain cuma 1 kolom isi
if menu == "Buat Logbook":
    kolom_preview, kolom_input, kolom_menu = st.columns([8, 9, 3])
elif menu == "Rekap Logbook":
    kolom_preview, kolom_input, kolom_menu = st.columns([10, 7, 3])
else:
    kolom_utama, kolom_menu = st.columns([17, 3])

with kolom_menu:
    st.radio("Menu", DAFTAR_MENU, key="menu")
    st.caption("Data tersimpan di browser ini.")

if menu == "Input Kelompok Baru":
    with kolom_utama:
        MenuInputKelompok()
elif menu == "Buat Logbook":
    MenuBuatLogbook(kolom_preview, kolom_input)
elif menu == "Lihat Logbook":
    with kolom_utama:
        MenuLihatLogbook()
else:
    MenuRekap(kolom_preview, kolom_input)

SimpanDataBrowser()
