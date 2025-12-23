from dataclasses import dataclass, field
from typing import List, Dict, Optional
from datetime import datetime, timedelta
from enum import Enum
from typing import Set
import database
import random
import sys
import os
from collections import defaultdict
import json
from copy import deepcopy
from utils import resource_path
class RotationPeriod(Enum):
    WEEKLY = "Haftalık"
    MONTHLY = "Aylık"

@dataclass
class DutyLocation:
    """Nöbet yeri"""
    id: str
    name: str  # Örn: "Bahçe", "Bodrum", "Zemin Kat", "1. Kat"
    teacher_count: int  # Kaç öğretmen görevlendirileceği
    order: int  # Sıralama için
    
# Teacher dataclass'ını Ogretmen ID'si ile uyumlu hale getirelim
@dataclass
class Teacher:
    """Öğretmen (Nöbet için)"""
    import database
    id: int # Ogretmen.ogretmen_id ile eşleşmesi için int yapıldı
    name: str
    email: Optional[str] = None
    phone: Optional[str] = None

# DutyAssignment dataclass'ını da int ID kullanacak şekilde güncelleyelim
@dataclass
class DutyAssignment:
    """Nöbet ataması"""
    location_id: str
    location_name: str
    teacher_ids: List[int] # int listesi
    teacher_names: List[str]
    week_number: int
    start_date: str
@dataclass
class WeeklyDutySchedule:
    """Haftalık nöbet programı"""
    week_number: int
    start_date: str
    end_date: str
    assignments: List[DutyAssignment]
# DutyScheduleManager sınıfındaki ilgili yerleri int ID'ye göre ayarlayalım
# (Özellikle create_initial_assignment ve rotate_assignments içindeki ID listeleri)
# ... DutyScheduleManager sınıfının içindeki kodlar ...
# (Bu sınıf içindeki Teacher ID ile ilgili kısımlar zaten int listesi bekliyor gibi görünüyor,
#  ancak JSON kaydetme/yükleme ve öğretmen ayarlama kısımları etkilenebilir.)

class DutyScheduleManager:
    def __init__(self):
        self.locations: List[DutyLocation] = []
        self.teachers: List[Teacher] = []
        self.schedules: List[WeeklyDutySchedule] = []
        self.rotation_period = RotationPeriod.WEEKLY
        self.weekly_daily_schedules: List[Dict[int, Dict[str, List[str]]]] = []
        self.excluded_teacher_ids: Set[int] = set() # Nöbet tutmayacakların ID'leri
        self.current_rotation_mode: str = "Haftalık Rotasyon"
    def add_location(self, name: str, teacher_count: int) -> DutyLocation:
        """Nöbet yeri ekle"""
        location_id = f"loc_{len(self.locations) + 1}"
        location = DutyLocation(
            id=location_id,
            name=name,
            teacher_count=teacher_count,
            order=len(self.locations)
        )
        self.locations.append(location)
        return location
    def update_location(self, location_id: str, name: str, teacher_count: int) -> bool:
        """Nöbet yeri güncelle"""
        for loc in self.locations:
            if loc.id == location_id:
                loc.name = name
                loc.teacher_count = teacher_count
                return True
        return False
    def remove_location(self, location_id: str) -> bool:
        """Nöbet yeri sil"""
        self.locations = [loc for loc in self.locations if loc.id != location_id]
        # Sıralamaları yeniden düzenle
        for idx, loc in enumerate(self.locations):
            loc.order = idx
        return True
    
    def update_location(self, location_id: str, name: str, teacher_count: int) -> bool:
        """Nöbet yeri güncelle"""
        for loc in self.locations:
            if loc.id == location_id:
                loc.name = name
                loc.teacher_count = teacher_count
                return True
        return False
    
    def reorder_locations(self, new_order: List[str]):
        """Nöbet yerlerini yeniden sırala"""
        location_map = {loc.id: loc for loc in self.locations}
        self.locations = []
        for idx, loc_id in enumerate(new_order):
            if loc_id in location_map:
                loc = location_map[loc_id]
                loc.order = idx
                self.locations.append(loc)


    def get_available_teachers(self) -> List[Teacher]:
        """Veri yönetiminden öğretmenleri çek"""
        # Bu fonksiyon veri yönetimi modülünden öğretmenleri alır
        return self.teachers
    
    def set_teachers(self, teachers: List[Teacher]):
        """Öğretmenleri ayarla"""
        self.teachers = teachers
    
    def calculate_total_teachers_needed(self) -> int:
        """Toplam kaç öğretmen gerektiğini hesapla"""
        return sum(loc.teacher_count for loc in self.locations)
    def get_max_teachers_per_location(self) -> int:
        """Nöbet yerleri arasında en fazla öğretmen gerektiren sayıyı döndürür."""
        if not self.locations:
            return 0
        return max(loc.teacher_count for loc in self.locations)

    def create_initial_assignment(self, start_date: datetime) -> WeeklyDutySchedule:
        # ... (kontroller aynı) ...
        assignments = []
        teacher_index = 0
        sorted_locations = sorted(self.locations, key=lambda x: x.order)

        for location in sorted_locations:
            assigned_teachers = []
            assigned_teacher_ids: List[int] = [] # int listesi olacak

            for _ in range(location.teacher_count):
                if teacher_index < len(self.teachers):
                    teacher = self.teachers[teacher_index]
                    assigned_teachers.append(teacher.name)
                    assigned_teacher_ids.append(teacher.id) # Zaten int olmalı
                    teacher_index += 1

            assignment = DutyAssignment( # DutyAssignment artık int ID listesi bekliyor
                location_id=location.id,
                location_name=location.name,
                teacher_ids=assigned_teacher_ids,
                teacher_names=assigned_teachers,
                week_number=1,
                start_date=start_date.strftime("%d/%m/%Y")
            )
            assignments.append(assignment)

        # ... (schedule oluşturma aynı) ...
        end_date = start_date + timedelta(days=6)
        schedule = WeeklyDutySchedule(
             week_number=1,
             start_date=start_date.strftime("%d/%m/%Y"),
             end_date=end_date.strftime("%d/%m/%Y"),
             assignments=assignments
        )
        return schedule

    def rotate_assignments(self, previous_schedule: WeeklyDutySchedule,
                           week_number: int) -> WeeklyDutySchedule:
        """
        Bir önceki haftanın atamasını kullanarak rotasyon yap
        Her lokasyondaki öğretmenler bir sonraki lokasyona geçer (döngüsel)
        """
        if not previous_schedule.assignments:
            raise ValueError("Önceki program boş")
        if not self.locations:
         raise ValueError("Rotasyon için tanımlanmış nöbet yeri yok.") # Ek kontrol
        # Yeni başlangıç tarihini hesapla
        prev_start = datetime.strptime(previous_schedule.start_date, "%d/%m/%Y")
        
        if self.rotation_period == RotationPeriod.WEEKLY:
            new_start = prev_start + timedelta(days=7)
        else:  # MONTHLY
            # Bir ay ekle (yaklaşık 30 gün)
            new_start = prev_start + timedelta(days=30)
        
        new_end = new_start + timedelta(days=6)
        
        # Tüm öğretmenleri düz bir listeye çıkar (sırayla) (Mevcut kod aynı kalabilir)
        all_teachers: List[str] = [] # İsim listesi
        all_teacher_ids: List[int] = [] # ID listesi (int)
        sorted_assignments = sorted(previous_schedule.assignments,
                            key=lambda x: next(
                                (loc.order for loc in self.locations
                                if loc.id == x.location_id), float('inf')
                            ))
        for assignment in sorted_assignments:
            all_teachers.extend(assignment.teacher_names)
            all_teacher_ids.extend(assignment.teacher_ids)

        # --- DEĞİŞİKLİK BURADA: Rotasyon Miktarı ---
        # Rotasyon yap (Listenin başından 'shift_amount' kadarını alıp sona ekle)
        if all_teachers:
            shift_amount = self.get_max_teachers_per_location() # En kalabalık yerdeki öğretmen sayısını al
            if shift_amount <= 0:
                raise ValueError("Nöbet yerlerinde öğretmen sayısı tanımlanmamış.") # Hata kontrolü
            if shift_amount >= len(all_teacher_ids):
                # Eğer kaydırma miktarı listenin tamamı veya daha fazlaysa,
                # mod alarak etkin kaydırmayı bul (veya 0 yap, liste aynı kalır)
                shift_amount = shift_amount % len(all_teacher_ids) if len(all_teacher_ids) > 0 else 0


            if shift_amount > 0: # Sadece 0'dan büyükse kaydırma yap
                # Dairesel kaydırma: baştaki 'shift_amount' elemanı sona taşı
                all_teachers = all_teachers[shift_amount:] + all_teachers[:shift_amount]
                all_teacher_ids = all_teacher_ids[shift_amount:] + all_teacher_ids[:shift_amount]
        new_assignments = []
        teacher_index = 0
        sorted_locations = sorted(self.locations, key=lambda x: x.order)
        for location in sorted_locations:
            assigned_teachers = []
            assigned_teacher_ids: List[int] = []
            for _ in range(location.teacher_count):
                if teacher_index < len(all_teachers):
                    assigned_teachers.append(all_teachers[teacher_index])
                    assigned_teacher_ids.append(all_teacher_ids[teacher_index])
                    teacher_index += 1
            assignment = DutyAssignment(
                location_id=location.id,
                location_name=location.name,
                teacher_ids=assigned_teacher_ids,
                teacher_names=assigned_teachers,
                week_number=week_number,
                start_date=new_start.strftime("%d/%m/%Y")
            )
            new_assignments.append(assignment)

        # Schedule oluştur (Mevcut kod aynı kalabilir)
        schedule = WeeklyDutySchedule(
            week_number=week_number,
            sstart_date=new_start.strftime("%d/%m/%Y"),
            end_date=new_end.strftime("%d/%m/%Y"),
            assignments=new_assignments
        )
        return schedule

    def generate_school_year_schedule(self, start_date: datetime, 
                                      months: int = 9) -> List[WeeklyDutySchedule]:
        """
        Okul yılı boyunca (varsayılan 9 ay) tüm programı oluştur
        """
        schedules = []
        
        # İlk haftayı oluştur
        first_schedule = self.create_initial_assignment(start_date)
        schedules.append(first_schedule)
        
        # Kaç hafta/periyot gerekiyor hesapla
        if self.rotation_period == RotationPeriod.WEEKLY:
            total_periods = months * 4  # Ayda yaklaşık 4 hafta
        else:  # MONTHLY
            total_periods = months
        
        # Rotasyon yaparak devam et
        for week_num in range(2, total_periods + 1):
            new_schedule = self.rotate_assignments(schedules[-1], week_num)
            schedules.append(new_schedule)
        
        self.schedules = schedules
        return schedules

    def save_to_json(self, filepath: str):
         # Kaydederken Teacher ID'ler int olarak kaydedilecek (JSON int destekler)
         # ... (kod aynı kalabilir) ...
         data = {
             "locations": [loc.__dict__ for loc in self.locations], # Basit dataclass için bu yeterli
             "teachers": [t.__dict__ for t in self.teachers], # Basit dataclass için bu yeterli
             "rotation_period": self.rotation_period.value,
             "schedules": []
         }
         for sch in self.schedules:
             sch_data = {
                 "week_number": sch.week_number,
                 "start_date": sch.start_date,
                 "end_date": sch.end_date,
                 "assignments": [asg.__dict__ for asg in sch.assignments] # Basit dataclass
             }
             data["schedules"].append(sch_data)

         # JSON kaydetme kısmı
         try: # resource_path eklendi
              full_path = resource_path(filepath)
              with open(full_path, 'w', encoding='utf-8') as f:
                   json.dump(data, f, ensure_ascii=False, indent=2)
              print(f"Nöbet verisi şuraya kaydedildi: {full_path}") # Log eklendi
         except Exception as e:
              print(f"JSON kaydetme hatası: {e}") # Hata logu eklendi


    def load_from_json(self, filepath: str):
         # Yüklerken ID'lerin int olduğundan emin olalım
         try: # resource_path eklendi
              full_path = resource_path(filepath)
              if not os.path.exists(full_path): # Dosya yoksa hata verme
                   print(f"Nöbet veri dosyası bulunamadı: {full_path}")
                   return # Yükleme yapmadan çık

              with open(full_path, 'r', encoding='utf-8') as f:
                   data = json.load(f)

              self.locations = [DutyLocation(**loc) for loc in data.get("locations", [])]

              # Teacher ID'lerini int'e çevirerek yükle
              self.teachers = []
              for t_data in data.get("teachers", []):
                   try:
                        # 'id' alanını int'e çevir
                        t_data['id'] = int(t_data['id'])
                        self.teachers.append(Teacher(**t_data))
                   except (ValueError, KeyError) as e:
                        print(f"Öğretmen verisi yüklenirken hata (atlandı): {t_data}, Hata: {e}")


              period_value = data.get("rotation_period", "Haftalık")
              self.rotation_period = RotationPeriod.WEEKLY if period_value == "Haftalık" else RotationPeriod.MONTHLY

              self.schedules = []
              for sch_data in data.get("schedules", []):
                   assignments = []
                   for asg_data in sch_data.get("assignments", []):
                        try:
                            # Teacher ID listesini int'e çevir
                            asg_data['teacher_ids'] = [int(tid) for tid in asg_data.get('teacher_ids', [])]
                            assignments.append(DutyAssignment(**asg_data))
                        except (ValueError, KeyError) as e:
                             print(f"Atama verisi yüklenirken hata (atlandı): {asg_data}, Hata: {e}")

                   if assignments: # Sadece geçerli atamaları olan programları ekle
                        schedule = WeeklyDutySchedule(
                            week_number=sch_data["week_number"],
                            start_date=sch_data["start_date"],
                            end_date=sch_data["end_date"],
                            assignments=assignments
                        )
                        self.schedules.append(schedule)
              print(f"Nöbet verisi şuradan yüklendi: {full_path}") # Log eklendi

         except FileNotFoundError:
              print(f"Nöbet veri dosyası bulunamadı: {filepath}") # Log eklendi
         except json.JSONDecodeError:
              print(f"Nöbet JSON dosyası bozuk: {filepath}") # Log eklendi
         except Exception as e:
              print(f"JSON yükleme hatası: {e}") # Genel hata logu
    
    def generate_single_week_daily_schedule(self, start_date: datetime) -> Dict[int, Dict[str, List[str]]]:
        """
        Belirtilen hafta için, her öğretmenin haftada en fazla bir kez görev alacağı
        şekilde günlük nöbet ataması yapar.

        Returns:
            Dict[int, Dict[str, List[str]]]: {gün_indeksi: {lokasyon_adı: [öğretmen_adları]}}
            Örn: {0: {"Bahçe": ["Ali Veli"], "Zemin": ["Ayşe Fatma", "Hayriye"]}, 1: {...}}
        """
        if not self.locations:
            raise ValueError("Atama yapılacak nöbet yeri tanımlanmamış.")
        if not self.teachers:
            raise ValueError("Atama yapılacak öğretmen listesi boş.")

        # Günlük gereken toplam slot sayısı
        slots_per_day = self.calculate_total_teachers_needed()
        if slots_per_day <= 0:
            raise ValueError("Nöbet yerleri için öğretmen sayısı belirtilmemiş.")

        # Haftalık gereken toplam slot sayısı
        total_slots_needed = slots_per_day * 5 # 5 iş günü

        # Yeterli öğretmen var mı?
        if len(self.teachers) < total_slots_needed:
            raise ValueError(f"Yetersiz öğretmen! Haftalık {total_slots_needed} nöbet görevi için en az {total_slots_needed} öğretmen gerekli. Mevcut: {len(self.teachers)}")

        # --- Atama Mantığı ---
        # 1. Öğretmen listesini karıştır
        available_teachers = random.sample(self.teachers, len(self.teachers))

        # 2. Haftalık programı tutacak sözlüğü oluştur
        weekly_schedule: Dict[int, Dict[str, List[str]]] = {i: {} for i in range(5)} # 0=Pzt, 1=Salı...

        # 3. Gün gün ata
        teacher_idx = 0
        sorted_locations = sorted(self.locations, key=lambda loc: loc.order)

        for day_index in range(5): # Pazartesi'den Cuma'ya
            daily_assignments: Dict[str, List[str]] = {}
            for location in sorted_locations:
                assigned_teachers_for_loc: List[str] = []
                for _ in range(location.teacher_count):
                    if teacher_idx < len(available_teachers):
                        assigned_teachers_for_loc.append(available_teachers[teacher_idx].name)
                        teacher_idx += 1
                    else:
                        # Bu durum normalde yetersiz öğretmen kontrolü nedeniyle oluşmaz
                        # ama garanti olması açısından bir uyarı verilebilir.
                        print(f"Uyarı: {day_index}. gün {location.name} için yeterli öğretmen kalmadı!")
                        assigned_teachers_for_loc.append("[Eksik Öğrt.]")

                daily_assignments[location.name] = assigned_teachers_for_loc
            weekly_schedule[day_index] = daily_assignments

        # Oluşturulan haftalık programı döndür
        return weekly_schedule
    
    def generate_multi_week_schedule(self, start_datetime: datetime, end_datetime: datetime, rotation_period: str):
        """
        (GÜNCELLENDİ - Takvim ve Çarşamba Kuralı)
        Belirtilen başlangıç tarihinden (dahil) bitiş tarihine (hariç) kadar,
        seçilen rotasyon moduna ve "Çarşamba Kuralı"na göre program oluşturur.
        """
        self.weekly_daily_schedules = [] # Önceki programı temizle
        if not self.locations:
            raise ValueError("Program oluşturmak için nöbet yeri tanımlanmamış.")

        current_locations = sorted(self.locations, key=lambda loc: loc.order)
        current_date = start_datetime
        week_num = 0
        is_monthly_rotation = "Aylık" in rotation_period
        cached_monthly_schedule = None # Aylık mod için (o aya ait) görevlendirme listesini tutar

        print(f"Program üretimi başlıyor. Mod: {rotation_period}. Başlangıç: {start_datetime.date()}, Bitiş (Hariç): {end_datetime.date()}")

        while current_date < end_datetime:
            needs_new_assignments = False # Bu hafta için yeni görevlendirme listesi gerekiyor mu?

            # 1. Rotasyon ihtiyacını belirle
            if is_monthly_rotation:
                # Ayın 1'i bu haftanın içinde mi (Pazartesi'den Pazar'a)?
                sunday_of_this_week = current_date + timedelta(days=6)
                next_month_date = (current_date.replace(day=1) + timedelta(days=32)).replace(day=1)
                
                if sunday_of_this_week >= next_month_date:
                    # Evet, ayın 1'i bu hafta. Hangi güne geliyor?
                    next_month_weekday = next_month_date.weekday() # 0=Pzt, 2=Çar, 4=Cuma
                    
                    if next_month_weekday >= 2: # Çarşamba, Perşembe veya Cuma
                        # KURAL UYGULANDI: Bu haftayı bir önceki ayın nöbetine dahil et.
                        # Yani, yeni görevlendirme YAPMA.
                        needs_new_assignments = False
                        print(f"  -> Hafta {week_num + 1} ({current_date.date()}): Gelecek ayın 1'i Çarşamba veya sonrasına denk geliyor. Önceki ayın görevleri kullanılıyor.")
                    else: # Pazartesi veya Salı
                        # KURAL UYGULANMADI: Yeni ayın programı bu hafta başlar.
                        needs_new_assignments = True
                        print(f"  -> Hafta {week_num + 1} ({current_date.date()}): Gelecek ayın 1'i Pzt/Salı. Yeni görevler oluşturuluyor.")
                else:
                    # Hayır, ayın 1'i bu hafta değil (ayın ortasındayız).
                    # Eğer ayın ilk haftası değilsek (week_num > 0) ve cache varsa, onu kullan.
                    if week_num > 0 and cached_monthly_schedule:
                         needs_new_assignments = False
                         print(f"  -> Hafta {week_num + 1} ({current_date.date()}): Ay ortası. Önceki görevler kullanılıyor.")
                    else:
                         # Ya ayın ilk haftasıyız ya da cache boş.
                         needs_new_assignments = True
                         print(f"  -> Hafta {week_num + 1} ({current_date.date()}): Ayın ilk haftası. Yeni görevler oluşturuluyor.")
            else:
                # Haftalık Rotasyon: Her hafta yeni görev.
                needs_new_assignments = True

            # 2. Görevlendirmeleri yap
            if needs_new_assignments:
                # İlk hafta hariç (week_num > 0), her "yeni" görevlendirmede lokasyonları döndür
                if week_num > 0: 
                    current_locations = [current_locations[-1]] + current_locations[:-1]
                
                # Yeni haftalık programı (lokasyonlara öğretmen atayarak) oluştur
                weekly_schedule = self._generate_single_week_with_locations(current_date, current_locations)
                
                # Eğer aylık moddaysak, bu yeni programı bir sonraki ay başına kadar önbelleğe al
                if is_monthly_rotation:
                    cached_monthly_schedule = weekly_schedule
            else:
                # 'needs_new_assignments = False' ise (Aylık rotasyon ve ay ortası/kuralı)
                # Önbellekteki programı kullanmalıyız.
                if cached_monthly_schedule is None:
                     # Bu nadir durum (örn. ilk hafta ve kural tetiklenmesi) için güvenli kod
                     print("  -> UYARI: Cache boştu, (needs_new_assignments=False olmasına rağmen) yeni görevler oluşturuluyor.")
                     weekly_schedule = self._generate_single_week_with_locations(current_date, current_locations)
                     cached_monthly_schedule = weekly_schedule
                else:
                    weekly_schedule = cached_monthly_schedule # Önbellekteki (geçen haftanın) programını kullan

            # 3. Sonucu listeye ekle ve tarihi ilerlet
            self.weekly_daily_schedules.append(weekly_schedule)
            current_date += timedelta(days=7)
            week_num += 1

        print(f"Program üretimi tamamlandı. Toplam {len(self.weekly_daily_schedules)} hafta oluşturuldu.")
        return self.weekly_daily_schedules
    
# duty_schedule.py dosyasında, _generate_single_week_with_locations fonksiyonunun tamamını değiştirin:
    def _generate_single_week_with_locations(self, start_date: datetime, location_list: List[DutyLocation]) -> Dict[int, Dict[str, List[str]]]:
        """
        [YENİ TASARIM] Kısıtlı öğretmenlere (allowed_count <= 4) haftalık atama garantisi verir 
        ve atama yapılacağı güne göre önceliklendirir.
        """
        if not location_list: raise ValueError("Lokasyon listesi boş olamaz.")
        if not self.teachers: raise ValueError("Atama yapılacak öğretmen listesi boş.")
        
        all_ogretmen_objects = {t.ogretmen_id: t for t in database.get_all_teachers()}
        assignable_teachers = [t for t in self.teachers if t.id not in self.excluded_teacher_ids]
        random.shuffle(assignable_teachers)
        daily_assignments: Dict[int, Dict[str, List[str]]] = {i: {} for i in range(5)}
        
        slots_per_day = sum(loc.teacher_count for loc in location_list)
        if slots_per_day <= 0: raise ValueError("Nöbet yerleri için öğretmen sayısı belirtilmemiş.")
        total_slots_needed = slots_per_day * 5

        if len(assignable_teachers) < total_slots_needed:
            raise ValueError(f"Yetersiz atanabilir öğretmen! Haftalık {total_slots_needed} görev için {len(assignable_teachers)} öğretmen uygun.")

        # 1. HAFTALIK PLANLAMA YAPISI VE ÖNCELİK LİSTESİ OLUŞTURMA
        # Priority Map: {allowed_count: List[Teacher]}
        priority_map: Dict[int, List[Teacher]] = defaultdict(list)
        
        for teacher in assignable_teachers:
            ogretmen_obj = all_ogretmen_objects.get(teacher.id)
            if not ogretmen_obj: continue
            
            allowed_days_set = ogretmen_obj.get_allowed_duty_days()
            allowed_count = len(allowed_days_set) if allowed_days_set is not None else 5
            
            priority_map[allowed_count].append(teacher)
            
        # 2. ÖNCELİKLİ ÖĞRETMENLERİ ZORLA YERLEŞTİR (Rezerve Et)
        assigned_teachers_by_day: Dict[int, List[Teacher]] = {i: [] for i in range(5)}
        assigned_teacher_ids: Set[int] = set()
        
        sorted_priority_levels = sorted(priority_map.keys()) # 1, 2, 3, 4, 5
        
        # En kısıtlı olandan (count=1) başlayarak atama yap
        for count in sorted_priority_levels:
            current_priority_group = priority_map[count]
            random.shuffle(current_priority_group) # Aynı öncelikte adil olsun
            
            for teacher in current_priority_group:
                if teacher.id in assigned_teacher_ids: continue # Zaten atanmışsa atla
                
                ogretmen_obj = all_ogretmen_objects.get(teacher.id)
                allowed_days_set = ogretmen_obj.get_allowed_duty_days()
                
                # Aday günleri bul (Eğer kısıtlıysa sadece kısıtlı günler, değilse Pzt-Cuma)
                candidate_days = list(allowed_days_set) if allowed_days_set is not None else list(range(5))
                random.shuffle(candidate_days) # Kısıtlı günler arasında rastgelelik
                
                # En az dolu olan, uygun günü bul ve oraya ata (greedy approach)
                best_day = -1
                min_teachers_on_day = float('inf')

                for day_index in candidate_days:
                    current_teachers_on_day = len(assigned_teachers_by_day[day_index])
                    
                    # Görev slotu dolmamışsa ve o gün en az öğretmen atanmışsa seç
                    if current_teachers_on_day < slots_per_day and current_teachers_on_day < min_teachers_on_day:
                        min_teachers_on_day = current_teachers_on_day
                        best_day = day_index

                # En uygun günü bulursak atama yap
                if best_day != -1:
                    assigned_teachers_by_day[best_day].append(teacher)
                    assigned_teacher_ids.add(teacher.id)
                else:
                    # Bu, kısıtlı öğretmenin atanamadığı anlamına gelir (gerekli görev slotu yok)
                    # Öncelik 1/2 ise, bu bir planlama hatasıdır ve uyarı verilmelidir.
                    if count <= 2:
                        print(f"UYARI: Öncelikli öğretmen {teacher.name} (Öncelik: {count}) atanamadı. Slotlar dolu.")
                    pass # Öğretmen atlanıyor ve diğer günlere atanamayacak.
        
        # 3. KALAN SLOTLARI DOLDURMA (Kısıtlamasız Dağıtım)
        
        # Kalan atanmamış öğretmenleri (en az kısıtlı olanlar dahil) bul
        unassigned_teachers = [t for t in assignable_teachers if t.id not in assigned_teacher_ids]
        random.shuffle(unassigned_teachers)

        unassigned_index = 0
        
        # Günlük slot yükünü takip et (kısıtlamasızların atanması için)
        daily_slot_load = {day: len(assigned_teachers_by_day[day]) for day in range(5)}
        
        # Kalan tüm boş slotları doldurana kadar devam et
        while unassigned_index < len(unassigned_teachers):
            
            # En az dolu olan günü bul (slots_per_day limitini aşmamak şartıyla)
            best_day_for_fill = -1
            min_load = float('inf')
            
            # Tüm günleri kontrol et
            for day_index in range(5):
                current_load = daily_slot_load[day_index]
                if current_load < slots_per_day and current_load < min_load:
                    min_load = current_load
                    best_day_for_fill = day_index
            
            if best_day_for_fill == -1:
                # Tüm slotlar doldu veya atama yapılamadı
                break
                
            # Öğretmeni ata
            teacher_to_assign = unassigned_teachers[unassigned_index]
            
            # Ek kural: Kalan öğretmen atanırken, kısıtlamasına aykırı bir güne atanmasın.
            # Zaten bu noktada kısıtlaması olanların hepsini atamış olmalıyız,
            # ancak kalan öğretmenlerin de allowed_days_set'i olabilir.
            ogretmen_obj = all_ogretmen_objects.get(teacher_to_assign.id)
            allowed_days_set = ogretmen_obj.get_allowed_duty_days()

            if allowed_days_set is None or best_day_for_fill in allowed_days_set:
                 # Kısıtlaması yoksa VEYA kısıtlamasına uyuyorsa ata
                assigned_teachers_by_day[best_day_for_fill].append(teacher_to_assign)
                # assigned_teacher_ids.add(teacher_to_assign.id) # Gerek yok, zaten burada ID'si eklenmiş sayılıyor
                
                # Yükü güncelle
                daily_slot_load[best_day_for_fill] += 1
                unassigned_index += 1
            else:
                 # Kısıtlaması var ve o güne atanamaz. (Bu çok nadir olmalı, genelde kısıtlama 1'ler zaten atanmış olur)
                 # Bu durumda, bu öğretmeni atlayıp bir sonrakini denemeliyiz.
                 # Ancak unassigned_teachers listesinden sadece index'i ilerletirsek,
                 # bu öğretmen bir daha atanamaz. Bu yüzden HATA verelim.
                 raise ValueError(f"Haftalık planlama hatası: Kalan öğretmen {teacher_to_assign.name}, {best_day_for_fill} gününe atanamaz.")


        # 4. LOKASYONLARA SON ATAMA VE ÇIKTI
        for day_index in range(5):
            
            teachers_on_day = assigned_teachers_by_day[day_index]
            
            # Atanan öğretmen sayısının günlük slot sayısına eşit olduğundan emin ol
            if len(teachers_on_day) != slots_per_day:
                raise ValueError(f"Kritik Hata: Gün {day_index} için atanan öğretmen sayısı ({len(teachers_on_day)}) günlük slot sayısına ({slots_per_day}) eşit değil.")

            # Lokasyonlara dağıtım için listeyi karıştır
            random.shuffle(teachers_on_day)
            
            teacher_list_index = 0
            
            for location in location_list:
                assigned_names: List[str] = []
                for _ in range(location.teacher_count):
                    assigned_names.append(teachers_on_day[teacher_list_index].name)
                    teacher_list_index += 1

                daily_assignments[day_index][location.name] = assigned_names
                
        return daily_assignments    
    def set_excluded_teachers(self, teacher_ids: List[int]):
        """ Nöbet tutmayacak öğretmen ID'lerini ayarlar. """
        self.excluded_teacher_ids = set(teacher_ids)
        print(f"Nöbetten hariç tutulan öğretmen ID'leri: {self.excluded_teacher_ids}")

    def get_excluded_teacher_ids(self) -> List[int]:
        """ Nöbet tutmayacak öğretmen ID'lerinin listesini döndürür. """
        return sorted(list(self.excluded_teacher_ids))