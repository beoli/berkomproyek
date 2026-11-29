from functions import (Border, InputKelompokBaru, PilihKelompok, PilihTemplate,PilihTanggal, IsiKontribusiAnggota, TampilkanPreview, PilihFormatExport,BuatXlsx, BuatPdf, PilihFileLogbook, TampilkanLogbook)

#Display menu utama
def TampilkanMenuUtama():
    Border()
    print("SISTEM LOGBOOK OTOMATIS UNTUK KERJA KELOMPOK")
    print("1. Input Kelompok Baru")
    print("2. Buat Logbook")
    print("3. Lihat Logbook")
    print("0. Keluar")


# Menu 1: Input Kelompok Baru
def MenuInputKelompok():
    InputKelompokBaru()
    print("Data kelompok tersimpan.")

# Menu 2: Buat Logbook
def MenuBuatLogbook():
    kelompok = PilihKelompok()
    if kelompok == None:
        print("Belum ada kelompok tersimpan. Input kelompok baru dulu (menu 1).")
        return

    tanggal = PilihTanggal()
    template = PilihTemplate()
    baris_data = IsiKontribusiAnggota(kelompok, template)
    TampilkanPreview(kelompok, tanggal, template, baris_data)

    format_export = PilihFormatExport()

    if format_export == "xlsx" or format_export == "both":
        lokasi_xlsx = BuatXlsx(kelompok, tanggal, template, baris_data)
        print("File xlsx tersimpan di: " + lokasi_xlsx)

    if format_export == "pdf" or format_export == "both":
        lokasi_pdf = BuatPdf(kelompok, tanggal, template, baris_data)
        print("File pdf tersimpan di: " + lokasi_pdf)

# Menu 3: Lihat Logbook (fitur terakhir)
def MenuLihatLogbook():
    lokasi_file = PilihFileLogbook()
    if lokasi_file == "":
        print("Belum ada logbook di folder output.")
        return
    TampilkanLogbook(lokasi_file)

print("Selamat datang di sistem logbook kerja kelompok")

while True:

    #User diberikan pilihan
    TampilkanMenuUtama()

    #Mengecek pilihan yang dipilih user dari menu utama
    pilihan = input("Pilih (0-3): ").strip()
    if pilihan == "1":
        MenuInputKelompok()
    elif pilihan == "2":
        MenuBuatLogbook()
    elif pilihan == "3":
        MenuLihatLogbook()
    elif pilihan == "0":
        print("Terima kasih karena telah menggunakan sistem ini")
        break
    else:
        print("Pilihan tidak valid, silahkan masukkan ulang pilihan yang benar")