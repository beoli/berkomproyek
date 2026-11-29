#import part!!!
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Side, Alignment
from openpyxl.styles import Border as BorderExcel
import json
from datetime import date, timedelta
from openpyxl import Workbook, load_workbook

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

def Border():
    print("\n", "=" * 40, "\n")

# Data kelompok disimpan di data/kelompok.json
# Bentuk 1 kelompok (dict):
# {"nomor": "13", "nama": "Kelompok 13",
#  "anggota": [{"nama": "Andi", "nim": "16725001"}, ...]}
# Isi file = list berisi dict kelompok seperti di atas.


def InputKelompokBaru():
    
    #input nomor kelompok
    nomor = input("Nomor kelompok: ")
    
    #input nama kelompok (opsional)
    nama = input("Nama kelompok (opsional): ")
    
    #check if nama kelompok tidak ada
    if nama == "": 
        nama = "Kelompok " + nomor #nama kelompok default adalah Kelompok [Nomor], contoh : Kelompok 13

    #input jumlah anggota
    jumlah = int(input("Jumlah anggota: "))

    anggota = [] #anggota awalnya kosong, lalu di looping sebanyak jumlah anggota yang di input
    for i in range(jumlah):
        #Input identitas anggota
        print("Anggota ke-" + str(i + 1))
        nama_anggota = input("Nama: ")
        nim = input("NIM: ")
        identitas_anggota = {"nama": nama_anggota, "nim": nim}
        anggota.append(identitas_anggota)

    #Identitas Anggota yang akan dimasukkan ke file json yg berisi list anggota
    kelompok_baru = {"nomor": nomor, "nama": nama, "anggota": anggota}

    #ambil data lama dari file json berisi list anggota kelompok, lalu setelah itu diload ke dalam program python
    file = open("kelompok.json", "r")
    daftar = json.load(file) #data lama diubah jadi variabel daftar
    file.close()

    #update data lama yg sudah di load
    daftar.append(kelompok_baru)

    #overwrite file json lama pakai variabel daftar
    file = open("kelompok.json", "w")
    json.dump(daftar, file)
    file.close()

def PilihKelompok():
    # TODO: baca data/kelompok.json, tampilkan daftar kelompok bernomor,
    #       minta user memilih satu
    # Keluar: dict kelompok yang dipilih, atau None kalau belum ada kelompok
    return None

# Bentuk 1 template (dict):
# {"nama": "Kontribusi Anggota",
#  "kolom": ["No", "Nama", "NIM", "Kontribusi"],
#  "kolom_diketik": ["Kontribusi"]}
# Kolom Nama dan NIM diisi otomatis dari data kelompok,
# kolom_diketik = kolom yang diketik user untuk tiap anggota.
#
# Template 1: Kontribusi Anggota      -> Kontribusi
# Template 2: Kontribusi dan Durasi   -> Kontribusi, Durasi (jam)
# Template 3: Kontribusi dan Status   -> Kontribusi, Status, Catatan


def PilihKelompok():
    file = open("kelompok.json", "r")
    daftar = json.load(file)
    file.close()

    if len(daftar) == 0:
        return None

    print("Daftar kelompok:")
    for i in range(len(daftar)):
        print(str(i + 1) + ". " + daftar[i]["nama"])

    pilihan = int(input("Pilih kelompok: "))
    while pilihan < 1 or pilihan > len(daftar):
        print("Pilihan tidak valid.")
        pilihan = int(input("Pilih kelompok: "))

    return daftar[pilihan - 1]


def PilihTemplate():
    
    #template bawaan dari program
    template1 = {"nama": "Kontribusi Anggota", "kolom": ["No", "Nama", "NIM", "Kontribusi"], "kolom_diketik": ["Kontribusi"]}
    template2 = {"nama": "Kontribusi dan Durasi", "kolom": ["No", "Nama", "NIM", "Kontribusi", "Durasi (jam)"], "kolom_diketik": ["Kontribusi", "Durasi (jam)"]}
    template3 = {"nama": "Kontribusi dan Status", "kolom": ["No", "Nama", "NIM", "Kontribusi", "Status", "Catatan"], "kolom_diketik": ["Kontribusi", "Status", "Catatan"]}

    print("Pilih template:")
    print("1. " + template1["nama"])
    print("2. " + template2["nama"])
    print("3. " + template3["nama"])

    #cek validity pilihan
    pilihan = input("Pilih (1-3): ")
    while pilihan != "1" and pilihan != "2" and pilihan != "3":
        print("Pilihan tidak valid. Input pilihan dengan benar!")
        pilihan = input("Pilih (1-3): ")

    if pilihan == "1":
        return template1
    elif pilihan == "2":
        return template2
    else:
        return template3


def PilihTanggal():
    #tanggal default hari ini, atau bisa input tanggal sendiri
    hari_ini = date.today()
    
    print("Pilih tanggal:")
    print("1. Hari ini")
    print("2. Tanggal lain")

    pilihan = input("Pilih (1-2): ")
    while pilihan not in ["1","2"]:
        print("Pilihan tidak valid.")
        pilihan = input("Pilih (1-2): ")

    if pilihan == "2":
        return input("Masukkan tanggal (YYYY-MM-DD): ")
    else:
        return str(hari_ini) 


def IsiKontribusiAnggota(kelompok, template):
    baris_data = []

    for anggota in kelompok["anggota"]:
        print("Anggota: " + anggota["nama"])
        baris = {"Nama": anggota["nama"], "NIM": anggota["nim"]}

        for kolom in template["kolom_diketik"]:
            baris[kolom] = input(kolom + ": ")

        baris_data.append(baris)

    return baris_data


def TampilkanPreview(kelompok, tanggal, template, baris_data):
    print("Kelompok : " + kelompok["nama"])
    print("Tanggal  : " + tanggal)
    print("Template : " + template["nama"])
    print()

    # header
    for kolom in template["kolom"]:
        print(kolom.ljust(20), end="")
    print()
    print("-" * 20 * len(template["kolom"]))

    # isi tabel
    nomor = 1
    for baris in baris_data:
        for kolom in template["kolom"]:
            if kolom == "No":
                print(str(nomor).ljust(20), end="")
            else:
                print(baris[kolom].ljust(20), end="")
        print()
        nomor = nomor + 1


#memilih format export logbook, apakah ke excel, pdf, atau keduanya (langsung tersimpan ke Documents di komputer)
def PilihFormatExport():
    print("Pilih format export:")
    print("1. xlsx")
    print("2. pdf")
    print("3. both")

    pilihan = input("Pilih (1-3): ")
    while pilihan != "1" and pilihan != "2" and pilihan != "3":
        print("Pilihan tidak valid.")
        pilihan = input("Pilih (1-3): ")

    if pilihan == "1":
        return "xlsx"
    elif pilihan == "2":
        return "pdf"
    else:
        return "both"
    
    
    
    
#!!! EXECUTION PART !!!
#!!! EXECUTION PART !!!
#!!! EXECUTION PART !!!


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

    lokasi = "output/logbook_K" + kelompok["nomor"] + "_" + tanggal + ".xlsx"
    wb.save(lokasi)
    return lokasi

def JudulKelompok(kelompok):
    judul = "Kelompok " + kelompok["nomor"]
    if kelompok["nama"] != judul:
        judul = judul + ' "' + kelompok["nama"] + '"'
    return judul


def BuatPdf(kelompok, tanggal, template, baris_data):
    lokasi = "output/logbook_K" + kelompok["nomor"] + "_" + tanggal + ".pdf"
    pdf = SimpleDocTemplate(lokasi, pagesize=A4)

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
    return lokasi

def PilihFileLogbook():
    semua_file = os.listdir("output")

    daftar = []
    for nama_file in semua_file:
        if nama_file.endswith(".xlsx"):
            daftar.append(nama_file)

    if len(daftar) == 0:
        return ""

    print("Daftar logbook:")
    nomor = 1
    for nama_file in daftar:
        print(str(nomor) + ". " + nama_file)
        nomor = nomor + 1

    pilihan = int(input("Pilih logbook: "))
    return "output/" + daftar[pilihan - 1]


def TampilkanLogbook(lokasi_file):
    wb = load_workbook(lokasi_file)
    ws = wb.active

    print(ws["A1"].value)
    print(ws["A2"].value)
    print()

    for baris in range(4, ws.max_row + 1):
        teks = ""
        for kolom in range(2, ws.max_column + 1):
            isi = ws.cell(row=baris, column=kolom).value
            if isi == None:
                isi = ""
            teks = teks + str(isi) + " | "
        print(teks)














