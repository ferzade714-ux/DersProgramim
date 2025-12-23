# utils.py
import sys
import os
import xml.etree.ElementTree as ET
from xml.dom import minidom
from models import AyarlarModel, StajyerOgrenci
from typing import List, Optional
import re
import locale

def turkish_upper(text: str) -> str:
    """
    Türkçe karakterleri doğru şekilde büyük harfe çevirir.
    Python'ın standart upper() metodu Türkçe karakterlerde hata verebilir.
    """
    if not text:
        return ""
    turkish_map = str.maketrans("iıçğöşü", "İIÇĞÖŞÜ")
    return text.translate(turkish_map).upper()

def parse_ggaa(ggaa_str: str) -> tuple:
    """
    GG/AA formatını parse eder (örn: "01/11").
    Geçersiz formatta ise ('0', '0') döndürür.
    """
    if not ggaa_str or len(ggaa_str) != 5 or ggaa_str[2] != '/':
        return ('0', '0')
    
    gun = ggaa_str[:2]
    ay = ggaa_str[3:]
    
    if not (gun.isdigit() and ay.isdigit()):
        return ('0', '0')
    
    # Gün ve ay aralık kontrolü
    gun_int = int(gun)
    ay_int = int(ay)
    
    if not (1 <= gun_int <= 31 and 1 <= ay_int <= 12):
        return ('0', '0')
    
    return (gun, ay)

def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)

# SGK XML OLUŞTURMA ---
def _format_xml(elem: ET.Element) -> str:
    """Oluşturulan XML'i düzgün, okunabilir bir formata (girintili) getirir."""
    rough_string = ET.tostring(elem, encoding='utf-8', method='xml')
    reparsed = minidom.parseString(rough_string)
    pretty_xml = reparsed.toprettyxml(indent="  ", encoding="ISO-8859-9")
    return pretty_xml.decode('ISO-8859-9')

def create_sgk_xml(ayarlar: AyarlarModel, stajyer_listesi: List[StajyerOgrenci], yil: int, ay: int) -> str:
    """
    Verilen ayarlar ve stajyer listesi ile SGK e-Bildirge XML'ini oluşturur.
    (3308 Sayılı Kanun Kapsamındaki Stajyerler için - Belge Türü 07, Kanun No 00000)
    """
    
    # Ana XML kök elementini (Namespace olmadan) oluştur
    root = ET.Element("ISVEREN")
    
    # 1. ISYERI Bilgileri (Ayarlar'dan)
    isyeri = ET.SubElement(root, "ISYERI")
    ET.SubElement(isyeri, "ISYERI_SICIL").text = ayarlar.sgk_sicil_no
    ET.SubElement(isyeri, "ARACI_NO").text = ayarlar.sgk_araci_no
    ET.SubElement(isyeri, "KONTROL_NO").text = ayarlar.sgk_kontrol_no or ""
    
    # 2. BORDRO Bilgileri
    bordro = ET.SubElement(root, "BORDRO")
    ET.SubElement(bordro, "BORDRO_YIL").text = str(yil)
    ET.SubElement(bordro, "BORDRO_AY").text = str(ay)
    ET.SubElement(bordro, "MAHIYET").text = "A" # Asıl Belge
    
    # 3. BILDIRGE
    bildirge = ET.SubElement(bordro, "BILDIRGE")
    belge_bilgileri = ET.SubElement(bildirge, "BILDIRGE_BELGE_BILGILERI")
    ET.SubElement(belge_bilgileri, "BELGE_CESIDI").text = "A"
    ET.SubElement(belge_bilgileri, "BELGE_TURU").text = "07"
    ET.SubElement(belge_bilgileri, "KANUN_NO").text = "00000"
    ET.SubElement(belge_bilgileri, "DONEM_YIL").text = str(yil)
    ET.SubElement(belge_bilgileri, "DONEM_AY").text = str(ay)
    
    sigortalilar = ET.SubElement(bildirge, "SIGORTALILAR")
    
    for stajyer in stajyer_listesi:
        # Meslek kodu kontrolü
        if not stajyer.meslek_kodu or stajyer.meslek_kodu.strip() == "":
            raise ValueError(f"HATA: {stajyer.ad} {stajyer.soyad} için meslek kodu eksik! XML oluşturulamaz.")
        
        sigortali = ET.SubElement(sigortalilar, "SIGORTALI")
        
        ET.SubElement(sigortali, "TC_KIMLIK_NO").text = stajyer.tck_no
        ET.SubElement(sigortali, "AD").text = turkish_upper(stajyer.ad)
        ET.SubElement(sigortali, "SOYAD").text = turkish_upper(stajyer.soyad)
        ET.SubElement(sigortali, "ILK_SOYAD").text = ""
        ET.SubElement(sigortali, "UCRETI").text = f"{stajyer.ucret:.2f}"
        ET.SubElement(sigortali, "IKRAMIYESI").text = "0.00"
        ET.SubElement(sigortali, "GUNU").text = str(stajyer.prim_gunu)
        
        # GG/AA formatı parse et
        giris_gun, giris_ay = parse_ggaa(stajyer.ise_giris_ggaa)
        cikis_gun, cikis_ay = parse_ggaa(stajyer.isten_cikis_ggaa)
        
        ET.SubElement(sigortali, "ISE_GIRIS_GUNU").text = giris_gun
        ET.SubElement(sigortali, "ISE_GIRIS_AYI").text = giris_ay
        ET.SubElement(sigortali, "ISTEN_CIKIS_GUNU").text = cikis_gun
        ET.SubElement(sigortali, "ISTEN_CIKIS_AYI").text = cikis_ay
        
        ET.SubElement(sigortali, "EKSİK_GUN_SAYISI").text = str(stajyer.eksik_gun)
        ET.SubElement(sigortali, "EKSİK_GUN_NEDENI").text = stajyer.eksik_gun_nedeni
        ET.SubElement(sigortali, "ISTEN_CIKIS_NEDENI").text = stajyer.isten_cikis_nedeni
        
        ET.SubElement(sigortali, "MESLEK_KODU").text = stajyer.meslek_kodu
        ET.SubElement(sigortali, "CALISMADIGI_SURE_RAPORLU").text = "H"
        ET.SubElement(sigortali, "GSS_KAPSAMINDA_SIGORTALI").text = "H"

    # XML'i güzel formatlı bir string'e çevir
    return _format_xml(root)

def natural_sort_key(text):
    """
    Türkçe karakter destekli (locale) ve sayısal (doğal) sıralama anahtarı.
    Örn: "Derslik 2" < "Derslik 10" ve "Can" < "Çan"
    """
    if text is None:
        return []
    
    # Metni string'e çevir
    text_str = str(text)
    
    # Metni sayı ve metin parçalarına ayır (örn: "Derslik 10" -> ["Derslik ", "10", ""])
    parts = re.split(r'(\d+)', text_str)
    
    # Parçaları dönüştür:
    # - Sayı ise integer'a çevir (Böylece 10 > 2 olur)
    # - Metin ise locale.strxfrm ile Türkçe sıralama koduna çevir
    return [int(c) if c.isdigit() else locale.strxfrm(c) for c in parts]