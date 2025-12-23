from typing import List, Set, Optional, Dict, Tuple
# ==============================================================================
# 1. FET MİMARİSİ: TEMEL YAPI TAŞLARI (YENİ)
# ==============================================================================
class Activity:
    """
    FET'teki 'Activity' sınıfına karşılık gelir.
    Bir dersin zaman çizelgesine yerleştirilecek en küçük parçasıdır.
    """
    def __init__(self, id: int, subject_id: int, teacher_ids: List[int], group_id: int,
                 duration: int, total_duration: int, activity_group_id: int = 0):
        self.id = id                        
        self.subject_id = subject_id        
        self.teacher_ids = teacher_ids      
        self.group_id = group_id            
        self.duration = duration            
        self.total_duration = total_duration
        self.activity_group_id = activity_group_id
        # Scheduler Tarafından Kullanılacak Alanlar
        self.assigned_day: Optional[int] = None
        self.assigned_period: Optional[int] = None
        self.is_fixed: bool = False        
        self.weight: float = 0.0            
        # Raporlama için metin alanları
        self.lesson_name: str = ""
        self.teacher_names: List[str] = []
        self.class_name: str = ""
    def __repr__(self):
        return f"Act(id={self.id}, dur={self.duration}, grp={self.group_id})"
class Constraint:
    """
    Tüm kısıtlamalar için temel soyut sınıf.
    """
    def __init__(self, weight_percentage: int = 100):
        self.weight_percentage = weight_percentage
        self.is_active = True
    def check(self, schedule_matrix, activity: Activity, day: int, period: int) -> bool:
        raise NotImplementedError
# --- YENİ EKLENEN SOMUT KISITLAMA SINIFLARI ---
class TeacherNotAvailableTimesConstraint(Constraint):
    """
    Bir öğretmenin belirli zamanlarda (Müsait Değil / Koordinatörlük) ders almasını engeller.
    """
    def __init__(self, teacher_id: int, busy_slots: Set[Tuple[int, int]]):
        super().__init__(100) # %100 Zorunlu
        self.teacher_id = teacher_id
        self.busy_slots = busy_slots # set((gun, saat), ...)
    def check(self, schedule_matrix, activity: Activity, day: int, period: int) -> bool:
        # Eğer aktivite bu öğretmene ait değilse kontrol etme
        if self.teacher_id not in activity.teacher_ids:
            return True
        # Aktivitenin süresi boyunca kontrol et
        for i in range(activity.duration):
            current_period = period + i
            if (day, current_period) in self.busy_slots:
                return False # Çakışma var
        return True
class GroupNotAvailableTimesConstraint(Constraint):
    """
    Bir sınıfın/grubun belirli zamanlarda (Kapalı / Staj) ders almasını engeller.
    """
    def __init__(self, group_id: int, busy_slots: Set[Tuple[int, int]]):
        super().__init__(100)
        self.group_id = group_id
        self.busy_slots = busy_slots
    def check(self, schedule_matrix, activity: Activity, day: int, period: int) -> bool:
        if activity.group_id != self.group_id:
            return True
        for i in range(activity.duration):
            current_period = period + i
            if (day, current_period) in self.busy_slots:
                return False
        return True
# ==============================================================================
# 2. MEVCUT VERİ MODELLERİ (GÜNCELLENMİŞ)
# ==============================================================================
class Ogretmen:
    def __init__(self, ogretmen_id, ad_soyad, brans, musait_degil="", nobet_gunleri="", belletmen_mi=0, koordinatorluk_saatleri=""):
        self.ogretmen_id = ogretmen_id
        self.ad_soyad = ad_soyad
        self.brans = brans
        self.musait_degil = musait_degil
        self.nobet_gunleri = nobet_gunleri
        self.belletmen_mi = belletmen_mi
        self.koordinatorluk_saatleri = koordinatorluk_saatleri
    def __str__(self):
        return f"{self.ad_soyad} ({self.brans})"
    def get_allowed_duty_days(self) -> Optional[Set[int]]:
        if not self.nobet_gunleri: return None
        try:
            parts = self.nobet_gunleri.split(',')
            return {int(day.strip()) for day in parts if day.strip().isdigit() and 0 <= int(day.strip()) < 5}
        except: return None
    def get_koordinatorluk_unavailable_slots(self) -> Set[tuple]:
        unavailable = set()
        if not self.koordinatorluk_saatleri: return unavailable
        try:
            for part in self.koordinatorluk_saatleri.split(';'):
                if ':' in part:
                    d, slots = part.split(':')
                    if d.strip().isdigit():
                        day_idx = int(d.strip())
                        for s in slots.split(','):
                            if s.strip().isdigit():
                                unavailable.add((day_idx, int(s.strip())))
        except: pass
        return unavailable
class Ders:
    def __init__(self, ders_id, ders_adi, kisaltma, haftalik_saat, brans,
                 kultur_dersi_mi=0, gereken_derslik_tipi="",
                 blok_butunlugu_sart=0, atolye=0, zorluk_seviyesi=1,
                 blok_formati=""):
        self.ders_id = ders_id
        self.ders_adi = ders_adi
        self.kisaltma = kisaltma
        self.haftalik_saat = haftalik_saat
        self.brans = brans
        self.kultur_dersi_mi = kultur_dersi_mi
        self.gereken_derslik_tipi = gereken_derslik_tipi
        self.blok_butunlugu_sart = blok_butunlugu_sart
        self.atolye = atolye
        self.zorluk_seviyesi = zorluk_seviyesi
        self.blok_formati = blok_formati
    def __str__(self):
        return f"{self.ders_adi} ({self.kisaltma})"
class Sinif:
    def __init__(self, sinif_id, seviye, sube, kapali_saatler="", staj_gunleri="", ogrenci_sayisi=30):
        self.sinif_id = sinif_id
        self.seviye = seviye
        self.sube = sube
        self.kapali_saatler = kapali_saatler
        self.staj_gunleri = staj_gunleri
        self.ogrenci_sayisi = ogrenci_sayisi
    def __str__(self):
        return f"{self.seviye}/{self.sube}"
    def get_staj_unavailable_slots(self) -> Set[tuple]:
        unavailable = set()
        if not self.staj_gunleri: return unavailable
        try:
            if ';' in self.staj_gunleri or ':' in self.staj_gunleri:
                for part in self.staj_gunleri.split(';'):
                    if ':' in part:
                        d, slots = part.split(':')
                        if d.strip().isdigit():
                            day_idx = int(d.strip())
                            for s in slots.split(','):
                                if s.strip().isdigit(): unavailable.add((day_idx, int(s.strip())))
                    elif part.strip().isdigit():
                         day_idx = int(part.strip())
                         for i in range(15): unavailable.add((day_idx, i))
            else:
                for part in self.staj_gunleri.split(','):
                    if part.strip().isdigit():
                        day_idx = int(part.strip())
                        for i in range(15): unavailable.add((day_idx, i))
        except: pass
        return unavailable
class Derslik:
    def __init__(self, derslik_id, derslik_adi, kapasite=1, derslik_tipi="NORMAL"):
        self.derslik_id = derslik_id
        self.derslik_adi = derslik_adi
        self.kapasite = kapasite
        self.derslik_tipi = derslik_tipi
class Idareci:
    def __init__(self, idareci_id, unvan, ad_soyad):
        self.idareci_id = idareci_id
        self.unvan = unvan
        self.ad_soyad = ad_soyad
class AyarlarModel:
    def __init__(self, row):
        self.okul_adi = row['okul_adi'] if 'okul_adi' in row.keys() else ""
        self.mudur_adi = row['mudur_adi'] if 'mudur_adi' in row.keys() else ""
        self.mudur_yardimcisi_adi = row['mudur_yardimcisi_adi'] if 'mudur_yardimcisi_adi' in row.keys() else ""
        self.is_meslek_lisesi = bool(row['is_meslek_lisesi']) if 'is_meslek_lisesi' in row.keys() else False
        self.sgk_sicil_no = row['sgk_sicil_no'] if 'sgk_sicil_no' in row.keys() else ""
        self.sgk_vergi_no = row['sgk_vergi_no'] if 'sgk_vergi_no' in row.keys() else ""
        self.sgk_isyeri_sifresi = row['sgk_isyeri_sifresi'] if 'sgk_isyeri_sifresi' in row.keys() else ""
        self.sgk_sistem_sifresi = row['sgk_sistem_sifresi'] if 'sgk_sistem_sifresi' in row.keys() else ""
        self.sgk_araci_no = row['sgk_araci_no'] if 'sgk_araci_no' in row.keys() else "000"
        self.sgk_kontrol_no = row['sgk_kontrol_no'] if 'sgk_kontrol_no' in row.keys() else ""
    def to_dict(self): return self.__dict__
class StajyerOgrenci:
    def __init__(self, stajyer_id, ad, soyad, tck_no, meslek_kodu="", ucret=0.0, prim_gunu=0,
                 ise_giris_ggaa="", isten_cikis_ggaa="", eksik_gun=0, eksik_gun_nedeni="", isten_cikis_nedeni=""):
        self.stajyer_id = stajyer_id
        self.ad = ad
        self.soyad = soyad
        self.tck_no = tck_no
        self.meslek_kodu = meslek_kodu
        self.ucret = ucret
        self.prim_gunu = prim_gunu
        self.ise_giris_ggaa = ise_giris_ggaa
        self.isten_cikis_ggaa = isten_cikis_ggaa
        self.eksik_gun = eksik_gun
        self.eksik_gun_nedeni = eksik_gun_nedeni
        self.isten_cikis_nedeni = isten_cikis_nedeni
class Ogrenci:
    def __init__(self, ogrenci_id: int, ogrenci_no: str, ad_soyad: str, sinif_id: int):
        self.ogrenci_id = ogrenci_id
        self.ogrenci_no = ogrenci_no
        self.ad_soyad = ad_soyad
        self.sinif_id = sinif_id
    def to_dict(self):
        return {"ogrenci_id": self.ogrenci_id, "ogrenci_no": self.ogrenci_no, "ad_soyad": self.ad_soyad, "sinif_id": self.sinif_id}