# Berisi fungsi bantu: perhitungan, file Excel, dan tampilan terminal
import os
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

NAMA_FILE = "peminjaman_buku.xlsx"
TARIF_PER_HARI = 2000
BATAS_HARI = 7
FORMAT_RUPIAH = '"Rp"#,##0'
HEADER = ["No", "Kode Buku", "Judul Buku", "Peminjam",
          "Lama Pinjam", "Total Biaya", "Status"]


# Menghitung total biaya sewa
def hitung_biaya(lama_pinjam):
    return lama_pinjam * TARIF_PER_HARI


# Menentukan status keterlambatan
def hitung_status(lama_pinjam):
    if lama_pinjam > BATAS_HARI:
        return "TERLAMBAT"
    return "TEPAT WAKTU"


# Menghitung total biaya, rata-rata lama pinjam, dan jumlah terlambat
def hitung_ringkasan(data_peminjaman):
    total_biaya = 0
    total_hari = 0
    jumlah_terlambat = 0

    for data in data_peminjaman:
        total_biaya += hitung_biaya(data["lama"])
        total_hari += data["lama"]
        if hitung_status(data["lama"]) == "TERLAMBAT":
            jumlah_terlambat += 1

    rata_rata = 0
    if len(data_peminjaman) > 0:
        rata_rata = round(total_hari / len(data_peminjaman), 2)

    return total_biaya, rata_rata, jumlah_terlambat


# Membaca data dari Excel, mengembalikan list kosong jika file belum ada
def muat_data():
    data_peminjaman = []
    if not os.path.exists(NAMA_FILE):
        return data_peminjaman

    sheet = load_workbook(NAMA_FILE).active
    for baris in sheet.iter_rows(min_row=2, values_only=True):
        # baris kosong menandakan data sudah habis (di bawahnya ringkasan)
        if baris[0] is None:
            break
        data_peminjaman.append({
            "kode": str(baris[1]),
            "judul": str(baris[2]),
            "peminjam": str(baris[3]),
            "lama": int(baris[4]),
        })
    return data_peminjaman


# Menulis ulang header, data, dan ringkasan ke Excel beserta formatnya
def simpan_data(data_peminjaman):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Peminjaman"
    garis = Side(style="thin")
    border_tipis = Border(left=garis, right=garis, top=garis, bottom=garis)

    # Header
    sheet.append(HEADER)
    for sel in sheet[1]:
        sel.font = Font(bold=True, color="0000FF")
        sel.fill = PatternFill(fill_type="solid", start_color="FFFF00")
        sel.alignment = Alignment(horizontal="center", vertical="center")
        sel.border = border_tipis

    # Data (No selalu dibuat urut mulai dari 1)
    for nomor, data in enumerate(data_peminjaman, start=1):
        sheet.append([nomor, data["kode"], data["judul"], data["peminjam"],
                      data["lama"], hitung_biaya(data["lama"]),
                      hitung_status(data["lama"])])
        for sel in sheet[sheet.max_row]:
            sel.border = border_tipis
        sheet.cell(sheet.max_row, 6).number_format = FORMAT_RUPIAH

    # Ringkasan, diletakkan setelah 1 baris kosong
    total_biaya, rata_rata, jumlah_terlambat = hitung_ringkasan(data_peminjaman)
    ringkasan = [
        ("Total Biaya Peminjaman", total_biaya, FORMAT_RUPIAH),
        ("Rata-rata Lama Pinjam", rata_rata, "0.00"),
        ("Jumlah Peminjaman Terlambat", jumlah_terlambat, "0"),
    ]
    baris = len(data_peminjaman) + 3
    for label, nilai, format_angka in ringkasan:
        sheet.cell(baris, 1, label).font = Font(bold=True)
        sheet.cell(baris, 6, nilai).number_format = format_angka
        for kolom in range(1, 7):
            sheet.cell(baris, kolom).border = border_tipis
        sheet.merge_cells(start_row=baris, start_column=1,
                          end_row=baris, end_column=5)
        baris += 1

    # Ukuran kolom, baris header, dan freeze panes
    lebar_kolom = {"A": 5, "B": 15, "C": 30, "D": 22,
                   "E": 15, "F": 18, "G": 16}
    for huruf, lebar in lebar_kolom.items():
        sheet.column_dimensions[huruf].width = lebar
    sheet.row_dimensions[1].height = 25
    sheet.freeze_panes = "A2"

    try:
        workbook.save(NAMA_FILE)
    except PermissionError:
        print("Gagal menyimpan. Tutup dulu file", NAMA_FILE, "di Excel.")
        return False
    return True


# Menampilkan menu utama
def tampilkan_menu():
    print("\n" + "=" * 45)
    print("   APLIKASI PEMINJAMAN BUKU PERPUSTAKAAN")
    print("=" * 45)
    print("  1. Tambah Peminjaman (Create)")
    print("  2. Lihat Data Peminjaman (Read)")
    print("  3. Ubah Data Peminjaman (Update)")
    print("  4. Hapus Data Peminjaman (Delete)")
    print("  5. Keluar")
    print("=" * 45)


# Menampilkan seluruh data dalam bentuk tabel beserta ringkasan
def tampilkan_tabel(data_peminjaman):
    semua_baris = [HEADER]
    for nomor, data in enumerate(data_peminjaman, start=1):
        semua_baris.append([
            str(nomor), data["kode"], data["judul"], data["peminjam"],
            str(data["lama"]), "Rp" + format(hitung_biaya(data["lama"]), ","),
            hitung_status(data["lama"]),
        ])

    # lebar tiap kolom mengikuti teks yang paling panjang
    lebar_kolom = []
    for kolom in range(len(HEADER)):
        lebar_kolom.append(max(len(baris[kolom]) for baris in semua_baris))

    garis = "+"
    for lebar in lebar_kolom:
        garis += "-" * (lebar + 2) + "+"

    print("\n" + garis)
    for indeks, baris in enumerate(semua_baris):
        teks = "|"
        for isi, lebar in zip(baris, lebar_kolom):
            teks += " " + isi.ljust(lebar) + " |"
        print(teks)
        if indeks == 0:
            print(garis)
    print(garis)

    total_biaya, rata_rata, jumlah_terlambat = hitung_ringkasan(data_peminjaman)
    print("Total Biaya Peminjaman      : Rp" + format(total_biaya, ","))
    print("Rata-rata Lama Pinjam       : " + format(rata_rata, ".2f") + " hari")
    print("Jumlah Peminjaman Terlambat :", jumlah_terlambat)


# Menampilkan daftar No dan Kode Buku untuk Update dan Delete
def tampilkan_daftar(data_peminjaman):
    print("\nNo  | Kode Buku")
    print("----+-----------")
    for nomor, data in enumerate(data_peminjaman, start=1):
        print(str(nomor).ljust(3), "|", data["kode"])
