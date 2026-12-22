# Program utama Aplikasi Peminjaman Buku Perpustakaan
from crud import tambah_data, lihat_data, ubah_data, hapus_data
from utils import tampilkan_menu


# Menjalankan menu utama sampai pengguna memilih keluar
def main():
    while True:
        tampilkan_menu()
        pilihan = input("Pilih menu [1-5]: ").strip()

        if pilihan == "1":
            tambah_data()
        elif pilihan == "2":
            lihat_data()
        elif pilihan == "3":
            ubah_data()
        elif pilihan == "4":
            hapus_data()
        elif pilihan == "5":
            print("Terima kasih, sampai jumpa!")
            break
        else:
            print("Pilihan tidak valid. Masukkan angka 1 sampai 5.")


if __name__ == "__main__":
    main()
