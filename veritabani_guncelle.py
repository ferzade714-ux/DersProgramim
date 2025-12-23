import sqlite3
import glob
import os

print("--- Veritabanı Güncelleme Aracı ---")

# Klasördeki tüm .db dosyalarını bul
db_files = glob.glob("*.db")

if not db_files:
    print("❌ HATA: Bulunduğunuz klasörde hiç .db uzantılı dosya yok!")
    print("Lütfen bu dosyayı 'main.py' ile aynı klasörde çalıştırın.")
    input("Çıkmak için Enter'a basın...")
    exit()

print(f"Bulunan veritabanları: {db_files}\n")

for db_path in db_files:
    print(f"📂 '{db_path}' işleniyor...")
    
    try:
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        
        # 1. 'dersler' tablosunun varlığını kontrol et (Küçük harf hassasiyeti)
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='dersler'")
        if not cursor.fetchone():
            print(f"   ⚠️ Bu dosyada 'dersler' tablosu bulunamadı. Atlanıyor.")
            conn.close()
            continue

        # 2. Mevcut kolonları al
        cursor.execute("PRAGMA table_info(dersler)")
        columns = [col[1] for col in cursor.fetchall()]
        
        # --- GÜNCELLEME 1: blok_butunlugu_sart ---
        if 'blok_butunlugu_sart' not in columns:
            try:
                cursor.execute("ALTER TABLE dersler ADD COLUMN blok_butunlugu_sart INTEGER DEFAULT 0")
                print("   ✅ 'blok_butunlugu_sart' kolonu eklendi.")
            except Exception as e:
                print(f"   ❌ Kolon eklenirken hata: {e}")
        else:
            print("   ℹ️ 'blok_butunlugu_sart' zaten mevcut.")

        # --- GÜNCELLEME 2: zorluk_seviyesi ---
        if 'zorluk_seviyesi' not in columns:
            try:
                cursor.execute("ALTER TABLE dersler ADD COLUMN zorluk_seviyesi INTEGER DEFAULT 1")
                print("   ✅ 'zorluk_seviyesi' kolonu eklendi (Varsayılan: 1).")
            except Exception as e:
                print(f"   ❌ Kolon eklenirken hata: {e}")
        else:
            print("   ℹ️ 'zorluk_seviyesi' zaten mevcut.")
            
        conn.commit()
        conn.close()
        print(f"   ✓ '{db_path}' başarıyla güncellendi.\n")
        
    except Exception as e:
        print(f"   ❌ '{db_path}' açılırken kritik hata: {e}\n")

print("="*40)
print("✅ Tüm işlemler tamamlandı.")
input("Çıkmak için Enter'a basın...")