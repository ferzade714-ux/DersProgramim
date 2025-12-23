# renew_license.py
"""
LİSANS YENİLEME ARACI (SADECE SATICI KULLANIR!)

Kullanım:
1. Müşterinin lisans dosyalarını al (lisans.dat ve lisans_exp.dat)
2. Bu programı çalıştır
3. Yeni dosyaları müşteriye gönder
"""
import base64
from datetime import datetime, timedelta
import sys
import os

def simple_encrypt(text):
    """Basit XOR şifreleme."""
    key = "DESTOSOFT_LISANS_KEY_v2_2025_SECRET"
    encrypted = ''.join(chr(ord(c) ^ ord(key[i % len(key)])) for i, c in enumerate(text))
    return base64.b64encode(encrypted.encode('latin1')).decode()

def simple_decrypt(encrypted_text):
    """XOR şifre çözme."""
    try:
        key = "DESTOSOFT_LISANS_KEY_v2_2025_SECRET"
        decoded = base64.b64decode(encrypted_text).decode('latin1')
        return ''.join(chr(ord(c) ^ ord(key[i % len(key)])) for i, c in enumerate(decoded))
    except:
        return None

def renew_license(expiry_file_path, days=365):
    """
    Lisans bitiş tarihini yeniler.
    
    Args:
        expiry_file_path: lisans_exp.dat dosyasının yolu
        days: Kaç gün eklenecek (varsayılan: 365)
    """
    print("=" * 70)
    print("LİSANS YENİLEME ARACI")
    print("=" * 70)
    
    if not os.path.exists(expiry_file_path):
        print(f"\n❌ Hata: Dosya bulunamadı: {expiry_file_path}")
        return False
    
    try:
        # Mevcut tarihi oku
        with open(expiry_file_path, "r", encoding="utf-8") as f:
            encrypted_date = f.read().strip()
        
        old_date_iso = simple_decrypt(encrypted_date)
        if not old_date_iso:
            print("\n❌ Hata: Lisans dosyası şifresi çözülemedi!")
            return False
        
        old_date = datetime.fromisoformat(old_date_iso)
        print(f"\n📅 Mevcut Bitiş Tarihi: {old_date.strftime('%d.%m.%Y')}")
        
        # Yeni tarih hesapla
        # NOT: Bugünden itibaren değil, eski tarihten itibaren ekle
        new_date = old_date + timedelta(days=days)
        new_date_iso = new_date.isoformat()
        
        print(f"📅 Yeni Bitiş Tarihi: {new_date.strftime('%d.%m.%Y')}")
        print(f"📊 Eklenen Süre: {days} gün")
        
        # Yeni tarihi şifrele ve kaydet
        encrypted_new = simple_encrypt(new_date_iso)
        
        # Yedek oluştur
        backup_path = expiry_file_path + ".backup"
        with open(backup_path, "w", encoding="utf-8") as f:
            f.write(encrypted_date)
        print(f"\n💾 Yedek oluşturuldu: {backup_path}")
        
        # Yeni tarihi kaydet
        with open(expiry_file_path, "w", encoding="utf-8") as f:
            f.write(encrypted_new)
        
        print(f"✅ Lisans başarıyla yenilendi!")
        print(f"\n📁 Güncellenmiş dosya: {expiry_file_path}")
        print(f"📧 Bu dosyayı müşteriye gönder!")
        print("=" * 70)
        
        return True
        
    except Exception as e:
        print(f"\n❌ Hata: {e}")
        return False

def main():
    if len(sys.argv) < 2:
        print("\n❌ Hatalı kullanım!")
        print("\nKullanım:")
        print('  python renew_license.py "lisans_exp.dat_yolu" [gün_sayısı]')
        print("\nÖrnek:")
        print('  python renew_license.py "C:/Temp/lisans_exp.dat" 365')
        print('  python renew_license.py "lisans_exp.dat" 180')
        return
    
    file_path = sys.argv[1]
    days = int(sys.argv[2]) if len(sys.argv) > 2 else 365
    
    renew_license(file_path, days)

if __name__ == "__main__":
    main()
