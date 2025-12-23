import time
import random
import copy
import concurrent.futures
import multiprocessing
import ctypes
import os
from collections import defaultdict
from typing import List, Set, Dict, Any, Tuple
# Kendi modülleriniz
from scheduler_ortools import OrToolsScheduler
from scheduler_logic import ScheduleEntry
import database
from models import Activity
# --- AYARLAR ---
MAX_CHAIN_DEPTH = 15     
PARALLEL_MODE = True     
TIMEOUT_PER_WORKER = 300 
class ScheduleOptions:
    def __init__(self, **kwargs):
        self.max_time_seconds = 300
        self.num_days = 5
        self.num_periods = 10
        self.teacher_max_daily_hours = 10
        self.check_teacher_conflict = True
        for key, value in kwargs.items():
            setattr(self, key, value)
class Scheduler:
    def __init__(self, options=None, data=None, seed=None):
        if seed is not None:
            random.seed(seed)
        if isinstance(options, dict):
            temp = options; options = data; data = temp
        if not options: options = ScheduleOptions()
        self.options = options
        self.num_days = getattr(options, 'num_days', 5)
        self.num_periods = getattr(options, 'num_periods', 10)
        self.activities = []
        self.teachers_data = {}
        self.groups_data = {}
        self.matrix_groups = {} 
        self.matrix_teachers = {}
        if data and isinstance(data, dict) and data.get('groups'):
            self.teachers_data = data.get('teachers', {})
            self.groups_data = data.get('groups', {})
        else:
            self._load_data_from_db()
        self._init_matrices()
        self._prepare_activities()
        # Kısıtlamaları uygula
        self._apply_hard_constraints()
    def _load_data_from_db(self):
        try:
            data = database.get_scheduler_data()
            self.teachers_data = data.get("teachers", {})
            self.groups_data = data.get("groups", {})
        except Exception as e:
            print(f"❌ HATA: Veri yüklenirken sorun oluştu: {e}")
    def _init_matrices(self):
        self.matrix_groups = {gid: [[None]*self.num_periods for _ in range(self.num_days)] for gid in self.groups_data}
        self.matrix_teachers = {tid: [[None]*self.num_periods for _ in range(self.num_days)] for tid in self.teachers_data}
    def _parse_slots(self, slot_str: str, entity_name: str = "Bilinmiyor") -> Set[Tuple[int, int]]:
        """
        Veritabanı formatı: 'Gün:Saat,Saat;Gün:Saat'
        DEBUG: Ayrıştırma işlemini raporlar.
        """
        slots = set()
        if not slot_str or not isinstance(slot_str, str): return slots
        # print(f"   🔍 DEBUG: '{entity_name}' için kısıtlama metni ayrıştırılıyor: '{slot_str}'")
        day_parts = slot_str.split(';')
        for part in day_parts:
            part = part.strip()
            if not part: continue
            if ':' in part:
                try:
                    d_str, p_list_str = part.split(':', 1)
                    d = int(d_str)
                    for p_str in p_list_str.split(','):
                        if p_str.strip().isdigit():
                            p = int(p_str.strip())
                            # Sınır kontrolü
                            if p >= self.num_periods: 
                                print(f"      ⚠️ UYARI: Saat {p}, maksimum {self.num_periods-1} sınırını aşıyor, sınırlandı.")
                                p = self.num_periods - 1
                            if 0 <= d < self.num_days and 0 <= p < self.num_periods:
                                slots.add((d, p))
                except ValueError as e:
                    print(f"      ❌ HATA: Ayrıştırma hatası ('{part}'): {e}")
        return slots
    def _split_lesson_duration(self, total: int, fmt: str) -> List[int]:
        if fmt:
            try:
                parts = [int(x) for x in fmt.replace(",", "+").split("+") if x.isdigit()]
                if sum(parts) == total: return parts
            except: pass
        if total == 5: return [2, 2, 1]
        parts = []
        remaining = total
        while remaining > 0:
            if remaining >= 2:
                parts.append(2); remaining -= 2
            else:
                parts.append(1); remaining -= 1
        return parts
    def _prepare_activities(self):
        # ... (Geçen seferki düzeltilmiş versiyonun aynısı) ...
        self.activities = []
        act_id_counter = 1
        pre_locks = defaultdict(list)
        try:
            conn = database.get_db_connection()
            rows = conn.execute("SELECT sinif_id, ders_id, gun_idx, saat_idx FROM kilitli_dersler").fetchall()
            conn.close()
            for r in rows:
                pre_locks[(r['sinif_id'], r['ders_id'])].append((r['gun_idx'], r['saat_idx']))
        except: pass
        print("\n🔨 Dersler Hazırlanıyor (Parçalama Modu)...")
        for gid, group in self.groups_data.items():
            if not hasattr(group, 'lessons'): continue
            unique_class_course_map = {}
            for lesson in group.lessons:
                unique_key = (gid, lesson.ders_id)
                if unique_key not in unique_class_course_map:
                    unique_class_course_map[unique_key] = {'base_lesson': lesson, 'teacher_ids': set()}
                current_teachers = getattr(lesson, 'ogretmenler', [])
                for t in current_teachers:
                    unique_class_course_map[unique_key]['teacher_ids'].add(t.ogretmen_id)
            for (gid_key, lid), data in unique_class_course_map.items():
                lesson = data['base_lesson']
                t_ids = list(data['teacher_ids'])
                total_dur = getattr(lesson, 'haftalik_saat', 2)
                if total_dur <= 0: continue
                force_block = getattr(lesson, 'blok_butunlugu_sart', 0) == 1
                parts = []
                this_locks = pre_locks.get((gid, lid), [])
                if this_locks:
                    this_locks.sort()
                    curr_len = 1
                    for i in range(1, len(this_locks)):
                        prev = this_locks[i-1]; curr = this_locks[i]
                        if curr[0] == prev[0] and curr[1] == prev[1] + 1: curr_len += 1
                        else: parts.append(curr_len); curr_len = 1
                    parts.append(curr_len)
                    remaining = total_dur - sum(parts)
                    if remaining > 0:
                        if force_block: parts.append(remaining)
                        else: parts.extend(self._split_lesson_duration(remaining, getattr(lesson, 'blok_formati', "")))
                else:
                    if force_block: parts = [total_dur]
                    else: parts = self._split_lesson_duration(total_dur, getattr(lesson, 'blok_formati', ""))
                if sum(parts) != total_dur:
                    diff = total_dur - sum(parts)
                    if diff > 0: parts.extend([1] * diff)
                    elif diff < 0: parts = self._split_lesson_duration(total_dur, "")
                for dur in parts:
                    act = Activity(act_id_counter, lid, t_ids, gid, dur, total_dur, lid)
                    act.lesson_name = getattr(lesson, 'ders_adi', 'Ders')
                    act.force_block = force_block
                    act.teacher_names = []
                    act.teachers = []
                    for tid in t_ids:
                        if tid in self.teachers_data:
                            t_obj = self.teachers_data[tid]
                            act.teachers.append(t_obj)
                            act.teacher_names.append(t_obj.ad_soyad)
                    act.original_id = lid
                    self.activities.append(act)
                    act_id_counter += 1
        print(f"📊 Toplam Aktivite: {len(self.activities)}")
    def _apply_hard_constraints(self):
        """Kısıtlamaları Matrislere İşler ve DEBUG Yapar"""
        print("\n🔒 KISITLAMA DEBUG BAŞLIYOR...")
        # Öğretmen Kısıtlamaları
        blocked_teacher_slots = 0
        for tid, teacher in self.teachers_data.items():
            busy = set()
            if teacher.musait_degil: busy.update(self._parse_slots(teacher.musait_degil, f"Öğrt {teacher.ad_soyad}"))
            if teacher.koordinatorluk_saatleri: busy.update(self._parse_slots(teacher.koordinatorluk_saatleri, f"Öğrt {teacher.ad_soyad} (Koor)"))
            for d, p in busy:
                self.matrix_teachers[tid][d][p] = "BLOCKED"
                blocked_teacher_slots += 1
        # Sınıf Kısıtlamaları
        blocked_class_slots = 0
        for gid, group in self.groups_data.items():
            busy = set()
            # Debug: Sınıfın ham verisini gör
            if group.kapali_saatler or group.staj_gunleri:
                pass # print(f"   ℹ️ Grup {gid} Ham Veri -> Kapalı: '{group.kapali_saatler}', Staj: '{group.staj_gunleri}'")
            if group.kapali_saatler: busy.update(self._parse_slots(group.kapali_saatler, f"Sınıf {gid}"))
            if group.staj_gunleri: busy.update(self._parse_slots(group.staj_gunleri, f"Sınıf {gid} (Staj)"))
            for d, p in busy:
                self.matrix_groups[gid][d][p] = "BLOCKED"
                blocked_class_slots += 1
            if busy:
                print(f"   🔒 Grup {gid} için TOPLAM {len(busy)} slot kapatıldı.")
        print(f"🔒 TOPLAM BLOKE EDİLEN SLOT: {blocked_class_slots} (Sınıf) + {blocked_teacher_slots} (Öğretmen)")
        # Aktivite Sıralama
        self.activities.sort(key=lambda x: (-x.duration, random.random()))
    def _inject_constraints_to_activities(self):
        """
        'BLOCKED' bilgilerini Activity.forbidden_slots özelliğine yükler.
        """
        blocked_count = 0
        total_forbidden = 0
        for act in self.activities:
            forbidden = set()
            # Sınıf Kısıtlamaları (Matristen Oku)
            for d in range(self.num_days):
                for p in range(self.num_periods):
                    if self.matrix_groups[act.group_id][d][p] == "BLOCKED":
                        forbidden.add((d, p))
            # Öğretmen Kısıtlamaları
            for tid in act.teacher_ids:
                for d in range(self.num_days):
                    for p in range(self.num_periods):
                        if self.matrix_teachers[tid][d][p] == "BLOCKED":
                            forbidden.add((d, p))
            # Aktiviteye ata
            act.forbidden_slots = list(forbidden)
            if forbidden:
                blocked_count += 1
                total_forbidden += len(forbidden)
        print(f"🔒 CONSTRAINT ENJEKSİYONU: {blocked_count} derse toplam {total_forbidden} yasak slot eklendi.")
        print("   (Eğer bu sayı 0 ise, OrTools kısıtlamaları göremez!)")
    def solve(self):
        print("\n" + "="*50)
        print("🔍 DEBUG MODU: solve() çalışıyor")
        if not self.activities:
            print("❌ DEBUG HATASI: self.activities BOŞ!")
            return {}, 0, 0
        # --- KRİTİK ADIM: Kısıtlamaları Enjekte Et ---
        self._inject_constraints_to_activities()
        # Motoru Başlat
        engine = OrToolsScheduler(
            activities=self.activities, 
            num_days=self.options.num_days, 
            num_periods=self.options.num_periods
        )
        print("⚙️ DEBUG: OR-Tools Motoru Kuruluyor...")
        success, msg = engine.solve(time_limit_seconds=self.options.max_time_seconds)
        if success:
            total_lessons = len(self.activities)
            organized_data = {'by_class': {}, 'by_teacher': {}}
            placed_count = 0
            for act in self.activities:
                if act.assigned_day is not None and act.assigned_period is not None:
                    placed_count += 1
                    entry_obj = ScheduleEntry(
                        id=str(act.id),
                        teacher_id=act.teacher_ids[0] if act.teacher_ids else 0,
                        class_id=act.group_id,
                        course_id=act.subject_id,
                        day_idx=act.assigned_day,
                        period_idx=act.assigned_period,
                        teacher_name="", 
                        class_name="",
                        course_abbr="",
                        course_weekly_hours=act.duration # Süreyi doğru ata
                    )
                    if hasattr(entry_obj, 'teacher_ids'):
                         entry_obj.teacher_ids = act.teacher_ids
                    # Sınıf Paketi
                    c_id = act.group_id
                    if c_id not in organized_data['by_class']: organized_data['by_class'][c_id] = []
                    organized_data['by_class'][c_id].append(entry_obj)
                    # Öğretmen Paketi
                    for t_id in act.teacher_ids:
                        if t_id not in organized_data['by_teacher']: organized_data['by_teacher'][t_id] = []
                        organized_data['by_teacher'][t_id].append(entry_obj)
            print(f"📣 DEBUG: Motor Sonucu: Başarı={success}, Yerleşen={placed_count}/{total_lessons}")
            return organized_data, 0, total_lessons
        else:
            print("📣 DEBUG: Motor Sonucu: Başarısız (Tam Çözüm Bulunamadı)")
            # --- TEŞHİS RAPORU (Hangi dersler dışarıda kaldı?) ---
            temp_placed_count = 0
            unassigned_lessons = []
            # Bellekteki activity nesnelerini kontrol et
            for act in self.activities:
                if act.assigned_day is not None and act.assigned_period is not None:
                    temp_placed_count += 1
                else:
                    # Yerleşemeyen dersin bilgilerini al
                    t_name = act.teacher_names[0] if act.teacher_names else "Bilinmiyor"
                    unassigned_lessons.append(f"Ders ID: {act.id} | {act.lesson_name} ({t_name}) - Grup: {act.group_id}")
            print(f"📊 GİZLİ ANALİZ: Motor aslında {temp_placed_count}/{len(self.activities)} dersi yerleştirebildi.")
            if unassigned_lessons:
                print("\n❌ KRİTİK: AŞAĞIDAKİ DERSLER YÜZÜNDEN %100 BAŞARI SAĞLANAMADI:")
                for item in unassigned_lessons:
                    print(f"   🛑 {item}")
                print("   (İPUCU: Bu derslerin öğretmeninin 'Kapalı' saatlerini veya sınıfın kısıtlamalarını kontrol et.)\n")
            return {}, len(self.activities), len(self.activities)
# --- PARALEL İŞLEM YÖNETİCİSİ ---
def run_worker(seed, data, options_dict):
    opts = ScheduleOptions(**options_dict)
    worker_id = os.getpid()
    motor = Scheduler(options=opts, data=data, seed=seed)
    solution, missing, total = motor.solve()
    return {'solution': solution, 'missing': missing, 'total': total, 'worker_id': worker_id}
def get_system_memory_gb():
    try:
        kernel32 = ctypes.windll.kernel32
        c_ulonglong = ctypes.c_ulonglong
        class MEMORYSTATUSEX(ctypes.Structure):
            _fields_ = [("dwLength", ctypes.c_ulong), ("dwMemoryLoad", ctypes.c_ulong), ("ullTotalPhys", c_ulonglong), ("ullAvailPhys", c_ulonglong), ("ullTotalPageFile", c_ulonglong), ("ullAvailPageFile", c_ulonglong), ("ullTotalVirtual", c_ulonglong), ("ullAvailVirtual", c_ulonglong), ("ullAvailExtendedVirtual", c_ulonglong)]
        memoryStatus = MEMORYSTATUSEX()
        memoryStatus.dwLength = ctypes.sizeof(MEMORYSTATUSEX)
        kernel32.GlobalMemoryStatusEx(ctypes.byref(memoryStatus))
        return memoryStatus.ullTotalPhys / (1024 ** 3)
    except:
        return 4 
def create_schedule_with_assignments(*args, **kwargs):
    print("🚀 Garson Ordusu Hazırlanıyor (Paralel İşlem)...")
    try:
        raw_data = database.get_scheduler_data()
    except:
        raw_data = {"teachers": {}, "groups": {}}
    opts = None
    for arg in args:
        if hasattr(arg, 'num_days'): opts = arg; break
    if not opts: opts = ScheduleOptions()
    opts_dict = vars(opts)
    total_ram = get_system_memory_gb()
    cpu_count = os.cpu_count() or 4
    safe_worker_count_by_ram = int(total_ram - 2) 
    if safe_worker_count_by_ram < 1: safe_worker_count_by_ram = 1
    max_workers = min(cpu_count, safe_worker_count_by_ram)
    print(f"   🖥️ Sistem Analizi: {total_ram:.1f} GB RAM | {cpu_count} Çekirdek")
    print(f"   🛡️ Güvenli Mod: {max_workers} adet 'Garson' (İşçi) görevlendirildi.")
    with concurrent.futures.ProcessPoolExecutor(max_workers=max_workers) as executor:
        futures = []
        for i in range(max_workers):
            seed = random.randint(0, 999999)
            futures.append(executor.submit(run_worker, seed, raw_data, opts_dict))
        print(f"   🏁 Yarış başladı! İlk bitiren (veya en iyi çözen) kazanır...")
        results = []
        for future in concurrent.futures.as_completed(futures):
            try:
                res = future.result()
                missing = res['missing']
                total = res['total']
                worker_id = res['worker_id']
                print(f"      ✅ İşçi #{worker_id} rapor verdi: {total - missing}/{total} ders yerleşti.")
                if missing == 0:
                    print(f"      🏆 MÜKEMMEL ÇÖZÜM BULUNDU! Diğer işçiler paydos edebilir.")
                    executor.shutdown(wait=False, cancel_futures=True)
                    return res['solution'], f"Tamamlandı: {total}/{total}"
                results.append(res)
            except Exception as e:
                print(f"      ❌ Bir işçi hata verdi: {e}")
    if results:
        best_res = min(results, key=lambda x: x['missing'])
        missing = best_res['missing']
        total = best_res['total']
        print(f"   ℹ️ En iyi sonucu İşçi #{best_res['worker_id']} getirdi. ({missing} eksik)")
        return best_res['solution'], f"Yerleşen: {total - missing}/{total}"
    return None, "Çözüm Bulunamadı"