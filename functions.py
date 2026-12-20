#import part!!!
from io import BytesIO
from datetime import date
import pymupdf
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Side, Alignment
from openpyxl.styles import Border as BorderExcel

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable, Image


#cari posisi sebuah isi di dalam list, kalau tidak ketemu hasilnya 0
def CariUrutan(daftar, isi):
    for i in range(len(daftar)):
        if daftar[i] == isi:
            return i
    return 0


# Bentuk 1 kelompok (dict):
# {"nomor": "13", "nama": "Kelompok 13",
#  "anggota": [{"nama": "Andi", "nim": "16725001"}, ...]}
def BuatKelompok(nomor, nama, anggota):
    #nama kelompok default adalah Kelompok [Nomor], contoh : Kelompok 13
    if nama == "":
        nama = "Kelompok " + nomor
    return {"nomor": nomor, "nama": nama, "anggota": anggota}


def NomorSudahAda(daftar_kelompok, nomor):
    for kelompok in daftar_kelompok:
        if kelompok["nomor"] == nomor:
            return True
    return False


#NIM valid = tepat 8 karakter dan semuanya angka
def NimValid(nim):
    if len(nim) != 8:
        return False

    for karakter in nim:
        if karakter < "0" or karakter > "9":
            return False

    return True


def CariKelompok(daftar_kelompok, nomor):
    for kelompok in daftar_kelompok:
        if kelompok["nomor"] == nomor:
            return kelompok
    return None


# Bentuk 1 template (dict):
# {"nama": "Kontribusi Anggota",
#  "kolom": ["No", "Nama", "NIM", "Kontribusi"],
#  "kolom_diketik": ["Kontribusi"]}
# Kolom Nama dan NIM diisi otomatis dari data kelompok,
# kolom_diketik = kolom yang diketik user untuk tiap anggota.
def AmbilDaftarTemplate():
    template1 = {"nama": "Kontribusi Anggota", "kolom": ["No", "Nama", "NIM", "Kontribusi"], "kolom_diketik": ["Kontribusi"]}
    template2 = {"nama": "Kontribusi dan Durasi", "kolom": ["No", "Nama", "NIM", "Kontribusi", "Durasi (jam)"], "kolom_diketik": ["Kontribusi", "Durasi (jam)"]}
    template3 = {"nama": "Kontribusi dan Status", "kolom": ["No", "Nama", "NIM", "Kontribusi", "Status", "Catatan"], "kolom_diketik": ["Kontribusi", "Status", "Catatan"]}
    return [template1, template2, template3]


def AmbilTemplate(nama):
    for template in AmbilDaftarTemplate():
        if template["nama"] == nama:
            return template
    return None


# Daftar mata kuliah TPB untuk dropdown, bentuk 1 matkul: ["kode", "nama"]
# Sumber: halaman kurikulum 2024 ITB. Mau nambah matkul? tinggal tambah 1 baris di bawah.
def AmbilDaftarMatkul():
    return [
        ["MA1101", "Matematika I"],
        ["FI1101", "Fisika Dasar I"],
        ["KI1101", "Kimia Dasar I"],
        ["WI1101", "Pancasila"],
        ["WI1102", "Berpikir Komputasional"],
        ["WI1103", "Pengantar Prinsip Keberlanjutan"],
        ["WI1111", "Laboratorium Fisika Dasar"],
        ["WI1112", "Laboratorium Kimia Dasar"],
        ["MA1201", "Matematika IIA (Sains dan Rekayasa)"],
        ["FI1201", "Fisika Dasar IIA"],
        ["KI1201", "Kimia Dasar IIA"],
        ["WI2001", "Pengenalan Rekayasa dan Desain"],
        ["WI2002", "Literasi Data dan Inteligensi Artifisial"],
        ["WI2003", "Olah Raga"],
        ["WI2004", "Bahasa Inggris"],
        ["WI2005", "Bahasa Indonesia"],
        ["WI2006", "Kewarganegaraan"],
        ["BI1202", "Konsep Biologi B"],
    ]


#durasi 2.0 ditulis "2", durasi 1.5 ditulis "1.5"
def DurasiKeTeks(jam):
    if jam == int(jam):
        return str(int(jam))
    return str(jam)


#isian = isi kolom yang diketik user untuk 1 anggota
def BuatBarisAnggota(anggota, template, isian):
    baris = {"Nama": anggota["nama"], "NIM": anggota["nim"]}

    if isian["Kontribusi"] == "-":
        # tidak ada kontribusi: semua kolom diisi "-"
        for kolom in template["kolom_diketik"]:
            baris[kolom] = "-"
    else:
        for kolom in template["kolom_diketik"]:
            baris[kolom] = isian[kolom]

    return baris


#semua baris data logbook, 1 baris untuk 1 anggota
def BuatSemuaBaris(kelompok, template, semua_isian):
    baris_data = []
    for i in range(len(kelompok["anggota"])):
        baris = BuatBarisAnggota(kelompok["anggota"][i], template, semua_isian[i])
        baris_data.append(baris)
    return baris_data


#ambil logbook dari urutan_dari sampai urutan_sampai (keduanya ikut)
def AmbilRentangLogbook(daftar_logbook, urutan_dari, urutan_sampai):
    terpilih = []
    for i in range(urutan_dari, urutan_sampai + 1):
        terpilih.append(daftar_logbook[i])
    return terpilih


#ubah isi pdf jadi list gambar png (1 gambar = 1 halaman) untuk preview
def PdfKeGambar(isi_pdf):
    dokumen = pymupdf.open(stream=isi_pdf, filetype="pdf")

    daftar_gambar = []
    for halaman in dokumen:
        gambar = halaman.get_pixmap(matrix=pymupdf.Matrix(1.6, 1.6))
        daftar_gambar.append(gambar.tobytes("png"))

    dokumen.close()
    return daftar_gambar


#baca semua isi sel xlsx, hasilnya list baris (tiap baris = list teks) untuk tampilan Excel
def BacaGridXlsx(isi_xlsx):
    wb = load_workbook(BytesIO(isi_xlsx))
    ws = wb.active

    grid = []
    for baris in range(1, ws.max_row + 1):
        satu_baris = []
        for kolom in range(1, ws.max_column + 1):
            isi = ws.cell(row=baris, column=kolom).value
            if isi == None:
                isi = ""
            satu_baris.append(str(isi))
        grid.append(satu_baris)

    return grid


#nama file logbook, kalau kelompok dan tanggalnya sudah pernah dipakai ditambah (2), (3), dst
def BuatNamaLogbook(semua_logbook, kelompok, tanggal):
    nama_dasar = "logbook_K" + kelompok["nomor"] + "_" + tanggal

    jumlah = 0
    for logbook in semua_logbook:
        if logbook["nomor"] == kelompok["nomor"] and logbook["tanggal"] == tanggal:
            jumlah = jumlah + 1

    if jumlah == 0:
        return nama_dasar
    return nama_dasar + " (" + str(jumlah + 1) + ")"


def NamaFileRekap(kelompok, logbook_terpilih):
    tanggal_awal = logbook_terpilih[0]["tanggal"]
    tanggal_akhir = logbook_terpilih[len(logbook_terpilih) - 1]["tanggal"]
    return "rekap_K" + kelompok["nomor"] + "_" + tanggal_awal + "_sd_" + tanggal_akhir


#!!! EXECUTION PART !!!
#hasil BuatXlsx, BuatPdf, dan BuatRekapPdf adalah isi file (bytes), bukan lokasi file


#PROSES MEMBUAT FILE XSLX DENGAN TEMPLATE YG DIPILIH, FILE SUDAH RAPIH DAN ENAK DILIHAT
def BuatXlsx(kelompok, tanggal, template, baris_data):
    wb = Workbook()
    ws = wb.active
    ws.title = "Logbook"

    tipis = Side(style="thin")
    tebal = Side(style="medium")
    warna_header = PatternFill("solid", start_color="4472C4")
    huruf_kolom = "BCDEFGH"

    ws["A1"] = "Kelompok: " + kelompok["nama"]
    ws["A2"] = "Tanggal: " + tanggal
    ws["A1"].font = Font(bold=True, size=14)

    jumlah_kolom = len(template["kolom"])
    baris_terakhir = 4 + len(baris_data)

    # header di baris 4, mulai kolom B (kolom ke-2)
    kolom_ke = 2
    for nama_kolom in template["kolom"]:
        sel = ws.cell(row=4, column=kolom_ke)
        sel.value = nama_kolom
        sel.font = Font(bold=True)
        sel.fill = warna_header
        sel.alignment = Alignment(horizontal="center")
        kolom_ke = kolom_ke + 1

    # isi tabel mulai baris 5
    baris_ke = 5
    nomor = 1
    for baris in baris_data:
        kolom_ke = 2
        for nama_kolom in template["kolom"]:
            sel = ws.cell(row=baris_ke, column=kolom_ke)
            if nama_kolom == "No":
                sel.value = nomor
                sel.alignment = Alignment(horizontal="center", vertical="top")
            elif nama_kolom == "NIM":
                sel.value = baris["NIM"]
                sel.alignment = Alignment(horizontal="center", vertical="top")
            elif nama_kolom == "Nama":
                sel.value = baris["Nama"]
                sel.alignment = Alignment(vertical="top")
            else:
                sel.value = baris[nama_kolom]
                sel.alignment = Alignment(wrap_text=True, vertical="top")
            kolom_ke = kolom_ke + 1
        baris_ke = baris_ke + 1
        nomor = nomor + 1

    # lebar kolom
    for i in range(jumlah_kolom):
        nama_kolom = template["kolom"][i]
        huruf = huruf_kolom[i]
        if nama_kolom == "No":
            ws.column_dimensions[huruf].width = 6
        elif nama_kolom == "Nama" or nama_kolom == "NIM":
            terpanjang = len(nama_kolom)
            for baris in baris_data:
                if len(baris[nama_kolom]) > terpanjang:
                    terpanjang = len(baris[nama_kolom])
            ws.column_dimensions[huruf].width = terpanjang + 4
        else:
            ws.column_dimensions[huruf].width = 40

    # border: tebal di sisi luar tabel, tipis di dalam
    for baris_ke in range(4, baris_terakhir + 1):
        for kolom_ke in range(2, jumlah_kolom + 2):
            kiri = tipis
            kanan = tipis
            atas = tipis
            bawah = tipis
            if kolom_ke == 2:
                kiri = tebal
            if kolom_ke == jumlah_kolom + 1:
                kanan = tebal
            if baris_ke == 4:
                atas = tebal
            if baris_ke == baris_terakhir:
                bawah = tebal
            ws.cell(row=baris_ke, column=kolom_ke).border = BorderExcel(left=kiri, right=kanan, top=atas, bottom=bawah)

    hasil = BytesIO()
    wb.save(hasil)
    return hasil.getvalue()

def JudulKelompok(kelompok):
    judul = "Kelompok " + kelompok["nomor"]
    if kelompok["nama"] != judul:
        judul = judul + ' "' + kelompok["nama"] + '"'
    return judul


def BuatPdf(kelompok, tanggal, template, baris_data):
    hasil = BytesIO()
    pdf = SimpleDocTemplate(hasil, pagesize=A4)

    gaya_judul = ParagraphStyle("judul", fontName="Times-Bold", fontSize=20, leading=24, alignment=1)
    gaya_tanggal = ParagraphStyle("tanggal", fontName="Times-Roman", fontSize=13, leading=16, alignment=1)
    gaya_isi = ParagraphStyle("isi", fontName="Times-Roman", fontSize=11, leading=14)

    # lebar kolom (satuan poin)
    lebar_typed = 220
    if len(template["kolom_diketik"]) > 1:
        lebar_typed = 120

    terpanjang_nama = len("Nama")
    terpanjang_nim = len("NIM")
    for baris in baris_data:
        if len(baris["Nama"]) > terpanjang_nama:
            terpanjang_nama = len(baris["Nama"])
        if len(baris["NIM"]) > terpanjang_nim:
            terpanjang_nim = len(baris["NIM"])

    lebar = [30, terpanjang_nama * 6 + 20, terpanjang_nim * 6 + 20]
    for kolom in template["kolom_diketik"]:
        lebar.append(lebar_typed)

    # isi tabel: baris pertama = header
    data = [template["kolom"]]
    nomor = 1
    for baris in baris_data:
        satu_baris = []
        for nama_kolom in template["kolom"]:
            if nama_kolom == "No":
                satu_baris.append(str(nomor))
            elif nama_kolom == "Nama" or nama_kolom == "NIM":
                satu_baris.append(baris[nama_kolom])
            else:
                satu_baris.append(Paragraph(baris[nama_kolom], gaya_isi))
        data.append(satu_baris)
        nomor = nomor + 1

    tabel = Table(data, colWidths=lebar)
    tabel.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), "Times-Roman"),
        ("FONTNAME", (0, 0), (-1, 0), "Times-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 11),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4472C4")),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("ALIGN", (2, 0), (2, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BOX", (0, 0), (-1, -1), 1.5, colors.black),
    ]))

    isi_halaman = []
    isi_halaman.append(Paragraph(JudulKelompok(kelompok), gaya_judul))
    isi_halaman.append(Spacer(1, 6))
    isi_halaman.append(Paragraph(tanggal, gaya_tanggal))
    isi_halaman.append(Spacer(1, 20))
    isi_halaman.append(tabel)

    pdf.build(isi_halaman)
    return hasil.getvalue()

#ambil logbook milik 1 kelompok, diurutkan dari tanggal paling awal (bubble sort)
def AmbilLogbookKelompok(semua_logbook, kelompok):
    milik_kelompok = []
    for logbook in semua_logbook:
        if logbook["nomor"] == kelompok["nomor"]:
            milik_kelompok.append(logbook)

    jumlah = len(milik_kelompok)
    for i in range(jumlah):
        for j in range(jumlah - 1 - i):
            if milik_kelompok[j]["tanggal"] > milik_kelompok[j + 1]["tanggal"]:
                sementara = milik_kelompok[j]
                milik_kelompok[j] = milik_kelompok[j + 1]
                milik_kelompok[j + 1] = sementara

    return milik_kelompok


#cari anggota berurutan yang kontribusinya sama, lalu buat perintah SPAN (gabung sel) untuk tiap grup
#isi_minggu: [nama, nim, kontribusi, durasi, status, catatan] tiap anggota
#baris_awal: nomor baris pertama minggu ini di dalam tabel
def BuatPerintahGabung(isi_minggu, baris_awal):
    perintah = []

    awal_grup = 0
    for i in range(1, len(isi_minggu) + 1):
        grup_selesai = False
        if i == len(isi_minggu):
            grup_selesai = True
        elif isi_minggu[i][2] != isi_minggu[awal_grup][2]:
            grup_selesai = True

        if grup_selesai:
            # grup yang anggotanya cuma 1 tidak perlu digabung
            if i - 1 > awal_grup:
                perintah = perintah + BuatGabungGrup(isi_minggu, baris_awal, awal_grup, i - 1)
            awal_grup = i

    return perintah


#gabung 1 grup: kontribusi selalu digabung
#durasi, status, dan catatan ikut digabung kalau isinya sama semua di grup itu
def BuatGabungGrup(isi_minggu, baris_awal, awal_grup, akhir_grup):
    perintah = []
    baris_atas = baris_awal + awal_grup
    baris_bawah = baris_awal + akhir_grup

    # kolom tabel 4 = Kontribusi
    perintah.append(("SPAN", (4, baris_atas), (4, baris_bawah)))

    # kolom tabel 5, 6, 7 = Durasi, Status, Catatan (posisinya di isi_minggu = 3, 4, 5)
    for k in range(3):
        sama = True
        for i in range(awal_grup, akhir_grup + 1):
            if isi_minggu[i][3 + k] != isi_minggu[awal_grup][3 + k]:
                sama = False
        if sama:
            perintah.append(("SPAN", (5 + k, baris_atas), (5 + k, baris_bawah)))

    return perintah


def BuatRekapPdf(kelompok, logbook_terpilih, info):
    tanggal_awal = logbook_terpilih[0]["tanggal"]
    tanggal_akhir = logbook_terpilih[len(logbook_terpilih) - 1]["tanggal"]
    hasil = BytesIO()
    pdf = SimpleDocTemplate(hasil, pagesize=landscape(A4), leftMargin=40, rightMargin=40)

    gaya_instansi = ParagraphStyle("instansi", fontName="Times-Bold", fontSize=20, leading=24, alignment=1)
    gaya_matkul = ParagraphStyle("matkul", fontName="Times-Roman", fontSize=14, leading=18, alignment=1)
    gaya_kiri = ParagraphStyle("kiri", fontName="Times-Roman", fontSize=12, leading=16)
    gaya_isi = ParagraphStyle("isi", fontName="Times-Roman", fontSize=11, leading=14)

    awal = date.fromisoformat(tanggal_awal)

    # teks terpanjang untuk lebar kolom Nama dan NIM (dari semua anggota)
    terpanjang_nama = len("Nama")
    terpanjang_nim = len("NIM")
    for anggota in kelompok["anggota"]:
        if len(anggota["nama"]) > terpanjang_nama:
            terpanjang_nama = len(anggota["nama"])
        if len(anggota["nim"]) > terpanjang_nim:
            terpanjang_nim = len(anggota["nim"])

    #TABEL 1: rekap kontribusi per minggu
    data = [["Minggu", "Tanggal", "Nama", "NIM", "Kontribusi", "Durasi (jam)", "Status", "Catatan"]]
    perintah_gabung = []

    for logbook in logbook_terpilih:
        selisih_hari = (date.fromisoformat(logbook["tanggal"]) - awal).days
        minggu = selisih_hari // 7 + 1

        # kumpulkan isi semua anggota minggu ini: [nama, nim, kontribusi, durasi, status, catatan]
        isi_minggu = []
        for baris in logbook["baris"]:
            # ambil data, kalau tidak ada atau kosong diganti "-"
            kontribusi = baris["Kontribusi"]
            if kontribusi == "":
                kontribusi = "-"

            durasi = "-"
            if "Durasi (jam)" in baris:
                durasi = baris["Durasi (jam)"]
            if durasi == "":
                durasi = "-"

            status = "-"
            if "Status" in baris:
                status = baris["Status"]
            if status == "":
                status = "-"

            catatan = "-"
            if "Catatan" in baris:
                catatan = baris["Catatan"]
            if catatan == "":
                catatan = "-"

            isi_minggu.append([baris["Nama"], baris["NIM"], kontribusi, durasi, status, catatan])

            if len(baris["Nama"]) > terpanjang_nama:
                terpanjang_nama = len(baris["Nama"])
            if len(baris["NIM"]) > terpanjang_nim:
                terpanjang_nim = len(baris["NIM"])

        # nomor baris pertama dan terakhir minggu ini di dalam tabel
        baris_awal = len(data)

        for isi in isi_minggu:
            satu_baris = ["", "", isi[0], isi[1], Paragraph(isi[2], gaya_isi), isi[3],
                          Paragraph(isi[4], gaya_isi), Paragraph(isi[5], gaya_isi)]
            data.append(satu_baris)

        baris_akhir = len(data) - 1

        # minggu dan tanggal ditulis di baris pertama, lalu digabung ke semua baris minggu ini
        data[baris_awal][0] = str(minggu)
        data[baris_awal][1] = logbook["tanggal"]
        if baris_akhir > baris_awal:
            perintah_gabung.append(("SPAN", (0, baris_awal), (0, baris_akhir)))
            perintah_gabung.append(("SPAN", (1, baris_awal), (1, baris_akhir)))

        # anggota berurutan yang kontribusinya sama digabung juga
        perintah_gabung = perintah_gabung + BuatPerintahGabung(isi_minggu, baris_awal)

    # sel yang ikut tergabung (selain sel paling atas) dikosongkan
    for perintah in perintah_gabung:
        kolom = perintah[1][0]
        for nomor_baris in range(perintah[1][1] + 1, perintah[2][1] + 1):
            data[nomor_baris][kolom] = ""

    # lebar kolom tabel 1 (total 760 poin untuk A4 horizontal)
    lebar_nama = terpanjang_nama * 6 + 20
    lebar_nim = terpanjang_nim * 6 + 20
    lebar_kontribusi = 760 - 50 - 75 - lebar_nama - lebar_nim - 70 - 80 - 120
    lebar = [50, 75, lebar_nama, lebar_nim, lebar_kontribusi, 70, 80, 120]

    gaya_tabel = [
        ("FONTNAME", (0, 0), (-1, -1), "Times-Roman"),
        ("FONTNAME", (0, 0), (-1, 0), "Times-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 11),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4472C4")),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("ALIGN", (0, 0), (1, -1), "CENTER"),
        ("ALIGN", (3, 0), (3, -1), "CENTER"),
        ("ALIGN", (5, 0), (5, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BOX", (0, 0), (-1, -1), 1.5, colors.black),
    ]

    tabel = Table(data, colWidths=lebar, repeatRows=1)
    tabel.setStyle(TableStyle(gaya_tabel + perintah_gabung))

    #TABEL 2: ringkasan kontribusi anggota
    data2 = [["No", "Nama", "NIM", "Minggu aktif", "Total durasi (jam)"]]

    nomor = 1
    for anggota in kelompok["anggota"]:
        daftar_minggu = []
        total_durasi = 0

        for logbook in logbook_terpilih:
            selisih_hari = (date.fromisoformat(logbook["tanggal"]) - awal).days
            minggu = selisih_hari // 7 + 1

            for baris in logbook["baris"]:
                if baris["NIM"] == anggota["nim"]:
                    # minggu aktif: kontribusi bukan "-", tiap minggu dicatat sekali saja
                    if baris["Kontribusi"] != "-" and baris["Kontribusi"] != "":
                        if minggu not in daftar_minggu:
                            daftar_minggu.append(minggu)

                    # jumlahkan durasi kalau ada angkanya
                    if "Durasi (jam)" in baris:
                        durasi = baris["Durasi (jam)"]
                        if durasi != "-" and durasi != "":
                            total_durasi = total_durasi + float(durasi.replace(",", "."))

        total_durasi = round(total_durasi, 2)
        if total_durasi == 0:
            teks_durasi = "-"
        else:
            if total_durasi == int(total_durasi):
                total_durasi = int(total_durasi)
            teks_durasi = str(total_durasi)

        data2.append([str(nomor), anggota["nama"], anggota["nim"], str(len(daftar_minggu)), teks_durasi])
        nomor = nomor + 1

    tabel2 = Table(data2, colWidths=[40, lebar_nama, lebar_nim, 90, 130])
    tabel2.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), "Times-Roman"),
        ("FONTNAME", (0, 0), (-1, 0), "Times-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 11),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4472C4")),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("ALIGN", (2, 0), (4, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BOX", (0, 0), (-1, -1), 1.5, colors.black),
    ]))


    isi_halaman = []
    logo = Image("logo_itb.png", width=70, height=70)

    teks_kop = [
        Paragraph("INSTITUT TEKNOLOGI BANDUNG", gaya_instansi),
        Spacer(1, 4),
        Paragraph(info["matkul"] + " (" + info["kode_matkul"] + ")", gaya_matkul),
        Spacer(1, 4),
        Paragraph("Dosen pengampu : " + info["dosen"], gaya_matkul),
    ]

    kop = Table([["", teks_kop, logo]], colWidths=[80, 600, 80])
    kop.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (2, 0), (2, 0), "RIGHT"),
    ]))
    isi_halaman.append(kop)
    isi_halaman.append(Spacer(1, 8))
    isi_halaman.append(HRFlowable(width="100%", thickness=2, color=colors.black))
    isi_halaman.append(Spacer(1, 10))
    isi_halaman.append(Paragraph("Tugas : " + info["tugas"], gaya_kiri))
    isi_halaman.append(Paragraph("Kelompok : " + kelompok["nama"], gaya_kiri))
    isi_halaman.append(Paragraph("Periode : " + tanggal_awal + " - " + tanggal_akhir, gaya_kiri))
    isi_halaman.append(Spacer(1, 12))
    isi_halaman.append(Paragraph("Tabel 1. Rekap kontribusi per minggu", gaya_kiri))
    isi_halaman.append(Spacer(1, 6))
    isi_halaman.append(tabel)
    isi_halaman.append(Spacer(1, 20))
    isi_halaman.append(Paragraph("Tabel 2. Ringkasan kontribusi anggota", gaya_kiri))
    isi_halaman.append(Spacer(1, 6))
    isi_halaman.append(tabel2)

    pdf.build(isi_halaman)
    return hasil.getvalue()
