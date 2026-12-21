import os
import shutil

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
BACKUP_DIR = os.path.join(BASE_DIR, "Backup_Soal_Kosong")

def main():
    if not os.path.isdir(BACKUP_DIR):
        print("Folder Backup_Soal_Kosong tidak ditemukan!")
        return
    restored = 0
    for fn in sorted(os.listdir(BACKUP_DIR)):
        src = os.path.join(BACKUP_DIR, fn)
        dst = os.path.join(BASE_DIR, fn)
        if os.path.isfile(src):
            try:
                shutil.copy2(src, dst)
                restored += 1
                print(f"  [RESET] {fn}")
            except PermissionError:
                print(f"  [GAGAL] {fn} sedang terbuka di Excel! Tutup Excel dulu lalu coba lagi.")
    print(f"\nSelesai! {restored} file berhasil dikembalikan ke kondisi awal (kosong/bersih).")

if __name__ == "__main__":
    main()
