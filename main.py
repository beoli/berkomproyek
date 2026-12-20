import os
import json
import pandas as pd
import streamlit as st
from streamlit_js_eval import streamlit_js_eval
from functions import (CariUrutan, BuatKelompok, NomorSudahAda, CariKelompok, AmbilDaftarTemplate,AmbilTemplate, DurasiKeTeks, BuatSemuaBaris, BuatNamaLogbook, NamaFileRekap,BuatXlsx, BuatPdf, JudulKelompok, AmbilLogbookKelompok, AmbilRentangLogbook,BuatRekapPdf, AmbilDaftarMatkul, NimValid, PdfKeGambar, BacaGridXlsx)

st.set_page_config(page_title="Sistem Logbook Kerja Kelompok", layout="wide")

#semua data (kelompok, logbook, dosen) disimpan di localStorage browser masing-masing user
NAMA_PENYIMPANAN = "logbook_data"
JENIS_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DAFTAR_MENU = ["Input Kelompok Baru", "Buat Logbook", "Lihat Logbook", "Rekap Logbook"]

#tempat = kolom / tab / container tujuan widget, jadi nulisnya tempat.header(...) bukan st.header(...)


#penyimpanan di browser
#baca data dari browser, dijalankan sekali di awal tiap kali halaman dibuka
def MuatDataBrowser():
    if "data_dimuat" in st.session_state:
        return
    perintah = ("(function() { try { return localStorage.getItem('" + NAMA_PENYIMPANAN + "') || 'kosong'; } "
                "catch (e) { return 'error'; } })()")
    isi = streamlit_js_eval(js_expressions=perintah, key="muat_data")
    if isi == None:
        st.info("Memuat data dari browser...")
        st.stop()
    st.session_state["kelompok"] = []
    st.session_state["logbook"] = []
    st.session_state["dosen"] = []
    st.session_state["penyimpanan_error"] = (isi == "error")

    if isi != "error" and isi != "kosong":
        data = json.loads(isi)
        st.session_state["kelompok"] = data["kelompok"]
        st.session_state["logbook"] = data["logbook"]
        st.session_state["dosen"] = data["dosen"]

    st.session_state["data_dimuat"] = True


def SimpanDataBrowser():
    data = {"kelompok": st.session_state["kelompok"], "logbook": st.session_state["logbook"], "dosen": st.session_state["dosen"]}
    perintah = "try { localStorage.setItem('" + NAMA_PENYIMPANAN + "', JSON.stringify(" + json.dumps(data) + ")); } catch (e) { }"
    streamlit_js_eval(js_expressions=perintah, want_output=False, key="simpan_data")


#display pdf
def TampilkanPreviewPdf(tempat, isi_pdf, lebar):
    for gambar in PdfKeGambar(isi_pdf):
        kotak = tempat.container(border=True)
        if lebar == 0:
            kotak.image(gambar)
        else:
            kotak.image(gambar, width=lebar)


#biar jd beda warna (request an nya zen)
def WarnaiKolomNim(tempat, nim_merah_tua, nim_merah_muda):
    css = ""
    for i in nim_merah_muda: #error normal
        css = css + ".st-key-nim_anggota_" + str(i) + " [data-testid='stTextInputRootElement'], "
        css = css + ".st-key-nim_anggota_" + str(i) + " input "
        css = css + "{ background-color: #FFCDD2 !important; color: #000000 !important; } "
    for i in nim_merah_tua: #error duplicates NIM (double)
        css = css + ".st-key-nim_anggota_" + str(i) + " [data-testid='stTextInputRootElement'], "
        css = css + ".st-key-nim_anggota_" + str(i) + " input "
        css = css + "{ background-color: #8B0000 !important; color: #FFFFFF !important; } "
    if css != "":
        tempat.markdown("<style>" + css + "</style>", unsafe_allow_html=True)

#display grid excel
def TampilkanGridExcel(tempat, grid):
    huruf = []
    for i in range(len(grid[0])):
        huruf.append(chr(65 + i))
    tabel = pd.DataFrame(grid, columns=huruf, index=range(1, len(grid) + 1))
    tempat.dataframe(tabel)

def TombolDownload(tempat, isi_file, nama_file, jenis, kunci):
    tempat.download_button("Unduh " + nama_file, isi_file, file_name=nama_file, mime=jenis, key=kunci)

#dropdown select kelompok
def PilihKelompok(tempat, kunci):
    daftar = st.session_state["kelompok"]
    if len(daftar) == 0:
        tempat.info("Belum ada kelompok tersimpan. Input kelompok baru dulu.")
        return None

    nama_kelompok = []
    for kelompok in daftar:
        nama_kelompok.append(JudulKelompok(kelompok))

    pilihan = tempat.selectbox("Pilih kelompok", nama_kelompok, key=kunci)
    return daftar[CariUrutan(nama_kelompok, pilihan)]


# Menu 1: Input Kelompok Baru
def ProsesSimpanKelompok(tempat, nomor, nama, anggota):
    daftar_error = []
    nim_merah_tua = []
    nim_merah_muda = []

    #if else branches disini buat ngecek mana mana aja yg invalid, nanti daftar error nya ditampilin (yg request zen terbaru)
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

    #loop buat ngecek nim double yg mana aja
    for i in range(len(anggota)):
        for j in range(i + 1, len(anggota)):
            if anggota[i]["nim"] != "" and anggota[i]["nim"] == anggota[j]["nim"]:
                daftar_error.append("Anggota ke-" + str(i + 1) + " dan ke-" + str(j + 1) + ": NIM " + anggota[i]["nim"] + " dobel.")
                if i not in nim_merah_tua:
                    nim_merah_tua.append(i)
                if j not in nim_merah_tua:
                    nim_merah_tua.append(j)

    #display semua list errror yang ada
    if len(daftar_error) > 0:
        for pesan in daftar_error:
            tempat.error(pesan)
        WarnaiKolomNim(tempat, nim_merah_tua, nim_merah_muda)
        return

    st.session_state["kelompok"].append(BuatKelompok(nomor, nama, anggota))
    tempat.success("Data kelompok tersimpan.")


def MenuInputKelompok(tempat):
    tempat.header("Input Kelompok Baru")

    #jumlah anggota ada di luar form supaya kolom anggota langsung menyesuaikan
    jumlah = tempat.number_input("Jumlah anggota", min_value=1, max_value=15, value=4, step=1)

    form = tempat.form("form_kelompok")
    nomor = form.text_input("Nomor kelompok")
    nama = form.text_input("Nama kelompok (opsional)")

    anggota = []
    for i in range(jumlah):
        form.write("Anggota ke-" + str(i + 1))
        kotak_nama, kotak_nim = form.columns(2)
        nama_anggota = kotak_nama.text_input("Nama", key="nama_anggota_" + str(i))
        nim = kotak_nim.text_input("NIM", key="nim_anggota_" + str(i), max_chars=8)
        anggota.append({"nama": nama_anggota.strip(), "nim": nim.strip()})

    simpan = form.form_submit_button("Simpan Kelompok")

    if simpan:
        ProsesSimpanKelompok(tempat, nomor.strip(), nama.strip(), anggota)


# Menu 2: Buat Logbook
#isian untuk 1 anggota, hasilnya dict isi kolom yang diketik
def FormAnggota(tempat, kelompok, template, i):
    anggota = kelompok["anggota"][i]
    tempat.write(str(i + 1) + ". " + anggota["nama"] + " (" + anggota["nim"] + ")")

    isian = {}
    kotak = tempat.columns(len(template["kolom_diketik"]))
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


def TampilkanHasilLogbook(tempat):
    if "hasil_logbook" not in st.session_state:
        return

    logbook = st.session_state["hasil_logbook"]["logbook"]
    format_export = st.session_state["hasil_logbook"]["format"]
    kelompok = CariKelompok(st.session_state["kelompok"], logbook["nomor"])
    template = AmbilTemplate(logbook["template"])
    kunci = "unduh_hasil_" + logbook["nama_file"]

    tempat.divider()
    tempat.success("Logbook tersimpan: " + logbook["nama_file"])

    if format_export == "xlsx" or format_export == "both":
        isi_xlsx = BuatXlsx(kelompok, logbook["tanggal"], template, logbook["baris"])
        TombolDownload(tempat, isi_xlsx, logbook["nama_file"] + ".xlsx", JENIS_XLSX, kunci + "_xlsx")

    if format_export == "pdf" or format_export == "both":
        isi_pdf = BuatPdf(kelompok, logbook["tanggal"], template, logbook["baris"])
        TombolDownload(tempat, isi_pdf, logbook["nama_file"] + ".pdf", "application/pdf", kunci + "_pdf")


#kolom_preview = kiri (preview pdf), kolom_input = tengah (isian)
def MenuBuatLogbook(kolom_preview, kolom_input):
    kolom_input.header("Buat Logbook")
    kelompok = PilihKelompok(kolom_input, "kelompok_logbook")

    if kelompok == None:
        kolom_preview.info("Preview PDF muncul di sini setelah ada kelompok.")
        return

    tanggal = str(kolom_input.date_input("Tanggal", format="YYYY-MM-DD"))

    daftar_template = AmbilDaftarTemplate()
    nama_template = []
    for template in daftar_template:
        nama_template.append(template["nama"])
    pilihan_template = kolom_input.selectbox("Template", nama_template)
    template = daftar_template[CariUrutan(nama_template, pilihan_template)]

    kolom_input.subheader("Kontribusi anggota")
    kolom_input.caption('Ketik "-" di kolom Kontribusi kalau anggota tidak ada kontribusi, kolom lainnya otomatis diisi "-".')

    semua_isian = []
    for i in range(len(kelompok["anggota"])):
        semua_isian.append(FormAnggota(kolom_input, kelompok, template, i))
    baris_data = BuatSemuaBaris(kelompok, template, semua_isian)

    format_export = kolom_input.radio("Format export", ["xlsx", "pdf", "both"], horizontal=True)
    if kolom_input.button("Simpan Logbook"):
        ProsesBuatLogbook(kelompok, tanggal, template, baris_data, format_export)

    TampilkanHasilLogbook(kolom_input)

    kolom_preview.subheader("Preview PDF")
    TampilkanPreviewPdf(kolom_preview, BuatPdf(kelompok, tanggal, template, baris_data), 0)


# Menu 3: Lihat Logbook
def MenuLihatLogbook(tempat):
    tempat.header("Lihat Logbook")

    daftar = st.session_state["logbook"]
    if len(daftar) == 0:
        tempat.info("Belum ada logbook tersimpan.")
        return

    nama_logbook = []
    for logbook in daftar:
        nama_logbook.append(logbook["nama_file"])

    pilihan = tempat.selectbox("Pilih logbook", nama_logbook)
    logbook = daftar[CariUrutan(nama_logbook, pilihan)]
    kelompok = CariKelompok(st.session_state["kelompok"], logbook["nomor"])
    template = AmbilTemplate(logbook["template"])
    tempat.caption(JudulKelompok(kelompok) + " | " + logbook["tanggal"] + " | " + template["nama"])

    isi_pdf = BuatPdf(kelompok, logbook["tanggal"], template, logbook["baris"])
    isi_xlsx = BuatXlsx(kelompok, logbook["tanggal"], template, logbook["baris"])

    tab_pdf, tab_excel = tempat.tabs(["Tampilan PDF", "Tampilan Excel"])

    TombolDownload(tab_pdf, isi_pdf, logbook["nama_file"] + ".pdf", "application/pdf", "unduh_lihat_pdf")
    TampilkanPreviewPdf(tab_pdf, isi_pdf, 650)

    TombolDownload(tab_excel, isi_xlsx, logbook["nama_file"] + ".xlsx", JENIS_XLSX, "unduh_lihat_xlsx")
    TampilkanGridExcel(tab_excel, BacaGridXlsx(isi_xlsx))


# Menu 4: Rekap Logbook
#dropdown mata kuliah TPB, atau pilih "Lainnya" untuk ketik nama dan kode sendiri
#hasilnya diisi ke info["matkul"] dan info["kode_matkul"]
def InputMatkul(tempat, info):
    daftar = AmbilDaftarMatkul()

    label = []
    for matkul in daftar:
        label.append(matkul[0] + " - " + matkul[1])
    label.append("Lainnya (ketik sendiri)")

    pilihan = tempat.selectbox("Mata kuliah", label)

    if pilihan == "Lainnya (ketik sendiri)":
        info["matkul"] = tempat.text_input("Nama mata kuliah").strip()
        info["kode_matkul"] = tempat.text_input("Kode mata kuliah").strip()
    else:
        matkul = daftar[CariUrutan(label, pilihan)]
        info["matkul"] = matkul[1]
        info["kode_matkul"] = matkul[0]


#dropdown dosen: pilih dari yang tersimpan, atau input nama baru
#kalau belum ada dosen tersimpan, langsung muncul input nama baru
def InputDosen(tempat):
    daftar = st.session_state["dosen"]
    if len(daftar) == 0:
        return tempat.text_input("Nama dosen").strip()

    pilihan = tempat.selectbox("Dosen", daftar + ["Input nama baru"])
    if pilihan == "Input nama baru":
        return tempat.text_input("Nama dosen baru").strip()
    return pilihan


def ProsesBuatRekap(tempat, kelompok, daftar_logbook, urutan_dari, urutan_sampai, info):
    if urutan_sampai < urutan_dari:
        tempat.error("Pilihan Sampai tidak boleh sebelum Dari.")
        return

    for nama_isian in info:
        if info[nama_isian] == "":
            tempat.error("Semua info mata kuliah harus diisi.")
            return

    if not os.path.exists("logo_itb.png"):
        tempat.error("File logo_itb.png tidak ditemukan di folder program.")
        return

    logbook_terpilih = AmbilRentangLogbook(daftar_logbook, urutan_dari, urutan_sampai)

    #nama dosen baru otomatis disimpan untuk pilihan berikutnya
    if info["dosen"] not in st.session_state["dosen"]:
        st.session_state["dosen"].append(info["dosen"])

    isi_pdf = BuatRekapPdf(kelompok, logbook_terpilih, info)
    st.session_state["hasil_rekap"] = {"isi": isi_pdf, "nama": NamaFileRekap(kelompok, logbook_terpilih) + ".pdf"}


def TampilkanHasilRekap(tempat):
    if "hasil_rekap" not in st.session_state:
        return

    hasil = st.session_state["hasil_rekap"]
    tempat.divider()
    tempat.success("Rekap berhasil dibuat.")
    TombolDownload(tempat, hasil["isi"], hasil["nama"], "application/pdf", "unduh_rekap")


#preview rekap, langsung berubah waktu pilihan atau isian diubah
def TampilkanPreviewRekap(tempat, kelompok, daftar_logbook, urutan_dari, urutan_sampai, info):
    if urutan_sampai < urutan_dari:
        tempat.warning("Pilihan Sampai tidak boleh sebelum Dari.")
        return

    if not os.path.exists("logo_itb.png"):
        tempat.error("File logo_itb.png tidak ditemukan di folder program.")
        return

    logbook_terpilih = AmbilRentangLogbook(daftar_logbook, urutan_dari, urutan_sampai)
    TampilkanPreviewPdf(tempat, BuatRekapPdf(kelompok, logbook_terpilih, info), 0)


def MenuRekap(kolom_preview, kolom_input):
    kolom_input.header("Rekap Logbook")
    kelompok = PilihKelompok(kolom_input, "kelompok_rekap")

    if kelompok == None:
        kolom_preview.info("Preview PDF muncul di sini setelah ada kelompok.")
        return

    daftar_logbook = AmbilLogbookKelompok(st.session_state["logbook"], kelompok)
    if len(daftar_logbook) == 0:
        kolom_input.info("Belum ada logbook untuk kelompok ini. Buat logbook dulu.")
        kolom_preview.info("Preview PDF muncul di sini setelah ada logbook.")
        return

    nama_logbook = []
    for i in range(len(daftar_logbook)):
        nama_logbook.append(str(i + 1) + ". " + daftar_logbook[i]["tanggal"] + " (" + daftar_logbook[i]["template"] + ")")

    kotak_dari, kotak_sampai = kolom_input.columns(2)
    dari = kotak_dari.selectbox("Dari", nama_logbook)
    sampai = kotak_sampai.selectbox("Sampai", nama_logbook, index=len(nama_logbook) - 1)
    urutan_dari = CariUrutan(nama_logbook, dari)
    urutan_sampai = CariUrutan(nama_logbook, sampai)
    kolom_input.subheader("Info mata kuliah")
    info = {}
    InputMatkul(kolom_input, info)
    info["dosen"] = InputDosen(kolom_input)
    info["tugas"] = kolom_input.text_input("Nama tugas").strip()
    if kolom_input.button("Buat Rekap"):
        ProsesBuatRekap(kolom_input, kelompok, daftar_logbook, urutan_dari, urutan_sampai, info)

    TampilkanHasilRekap(kolom_input)

    kolom_preview.subheader("Preview PDF")
    TampilkanPreviewRekap(kolom_preview, kelompok, daftar_logbook, urutan_dari, urutan_sampai, info)


#main page
MuatDataBrowser()

st.title("Sistem Logbook Otomatis untuk Kerja Kelompok") #title

if st.session_state["penyimpanan_error"]: #in case kalo ada error di browser storage nya
    st.warning("Browser ini tidak mengizinkan penyimpanan data, jadi data akan hilang kalau halaman ditutup.")

menu = DAFTAR_MENU[0]
if "menu" in st.session_state:
    menu = st.session_state["menu"]

if menu == "Buat Logbook": #pakek menu yg baru
    kolom_preview, kolom_input, kolom_menu = st.columns([8, 9, 3])
elif menu == "Rekap Logbook": #pakek menu yg baru
    kolom_preview, kolom_input, kolom_menu = st.columns([10, 7, 3])
else: #pakek menu yg lama
    kolom_utama, kolom_menu = st.columns([17, 3])

kolom_menu.radio("Menu", DAFTAR_MENU, key="menu")
kolom_menu.caption("Data tersimpan di browser ini.")

if menu == "Input Kelompok Baru":
    MenuInputKelompok(kolom_utama)
elif menu == "Buat Logbook":
    MenuBuatLogbook(kolom_preview, kolom_input)
elif menu == "Lihat Logbook":
    MenuLihatLogbook(kolom_utama)
else:
    MenuRekap(kolom_preview, kolom_input)

SimpanDataBrowser()
