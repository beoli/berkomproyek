from functions import (Border, InputKelompokBaru, PilihKelompok, PilihTemplate,PilihTanggal, IsiKontribusiAnggota, TampilkanPreview, PilihFormatExport,BuatXlsx, BuatPdf, PilihFileLogbook, TampilkanLogbook,SimpanLogbook, AmbilLogbookKelompok, PilihRentangLogbook,InputInfoMatkul, BuatRekapPdf)

#Display menu utama
def TampilkanMenuUtama():
    Border()
    print("SISTEM LOGBOOK OTOMATIS UNTUK KERJA KELOMPOK")
    print("1. Input Kelompok Baru")
    print("2. Buat Logbook")
    print("3. Lihat Logbook")
    print("4. Rekap Logbook")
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

    # data disimpan untuk keperluan rekap (menu 4)
    SimpanLogbook(kelompok, tanggal, template, baris_data)

    if format_export == "xlsx" or format_export == "both":
        lokasi_xlsx = BuatXlsx(kelompok, tanggal, template, baris_data)
        print("File xlsx tersimpan di: " + lokasi_xlsx)

    if format_export == "pdf" or format_export == "both":
        lokasi_pdf = BuatPdf(kelompok, tanggal, template, baris_data)
        print("File pdf tersimpan di: " + lokasi_pdf)

# Menu 3: Lihat Logbook
def MenuLihatLogbook():
    lokasi_file = PilihFileLogbook()
    if lokasi_file == "":
        print("Belum ada logbook di folder output.")
        return
    TampilkanLogbook(lokasi_file)

# Menu 4: Rekap Logbook
def MenuRekap():
    kelompok = PilihKelompok()
    if kelompok == None:
        print("Belum ada kelompok tersimpan. Input kelompok baru dulu (menu 1).")
        return

    daftar_logbook = AmbilLogbookKelompok(kelompok)
    if len(daftar_logbook) == 0:
        print("Belum ada logbook untuk kelompok ini. Buat logbook dulu (menu 2).")
        return

    logbook_terpilih = PilihRentangLogbook(daftar_logbook)
    info = InputInfoMatkul()
    lokasi_pdf = BuatRekapPdf(kelompok, logbook_terpilih, info)
    print("File rekap tersimpan di: " + lokasi_pdf)

print("Selamat datang di sistem logbook kerja kelompok")

while True:

    #User diberikan pilihan
    TampilkanMenuUtama()

    #Mengecek pilihan yang dipilih user dari menu utama
    pilihan = input("Pilih (0-4): ").strip()
    if pilihan == "1":
        MenuInputKelompok()
    elif pilihan == "2":
        MenuBuatLogbook()
    elif pilihan == "3":
        MenuLihatLogbook()
    elif pilihan == "4":
        MenuRekap()
    elif pilihan == "0":
        print("Terima kasih karena telah menggunakan sistem ini")
        break
    else:
        print("Pilihan tidak valid, silahkan masukkan ulang pilihan yang benar")