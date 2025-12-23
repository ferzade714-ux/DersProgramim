import sys
from ortools.sat.python import cp_model
from typing import List, Dict, Tuple, Optional, Set
from models import Activity, TeacherNotAvailableTimesConstraint, GroupNotAvailableTimesConstraint
class OrToolsScheduler:
    """
    Meydanbaşı Okul Dağıtım Sistemi - V3 (Kısıtlama Enjeksiyonlu)
    """
    def __init__(self, activities: List[Activity], num_days: int = 5, num_periods: int = 8, 
                 constraints: List = None, classroom_capacities: Dict[str, int] = None,
                 course_requirements: Dict[int, str] = None):
        self.activities = activities
        self.num_days = num_days
        self.num_periods = num_periods
        self.constraints = constraints if constraints else []
        self.classroom_capacities = classroom_capacities if classroom_capacities else {}
        self.course_requirements = course_requirements if course_requirements else {}
        self.debug_logs = []
    def log(self, message: str):
        print(message)
        self.debug_logs.append(message)
    def solve(self, time_limit_seconds: int = 60) -> Tuple[bool, str]:
        self.debug_logs = []
        self.log(f"🔍 ANALİZ BAŞLIYOR: {len(self.activities)} ders, {self.num_days} gün, {self.num_periods} periyot.")
        # ----------------------------------------------------------------------
        # AŞAMA 2: STRICT SOLVE (%100 Başarı Hedefi)
        # ----------------------------------------------------------------------
        self.log("\n🚀 MOD 1: KESİN ÇÖZÜM ARANIYOR (Tüm dersler zorunlu)...")
        model = cp_model.CpModel()
        vars_store = self._create_model(model, strict_mode=True)
        solver = cp_model.CpSolver()
        solver.parameters.max_time_in_seconds = time_limit_seconds
        solver.parameters.num_search_workers = 8 # Paralel arama
        status = solver.Solve(model)
        if status == cp_model.OPTIMAL or status == cp_model.FEASIBLE:
            self._apply_solution(solver, vars_store)
            return True, "✅ Çözüm Başarıyla Bulundu! Tüm kurallar sağlandı."
        # ----------------------------------------------------------------------
        # AŞAMA 3: DIAGNOSTIC SOLVE (Hata Ayıklama Modu)
        # ----------------------------------------------------------------------
        self.log(f"\n❌ KESİN ÇÖZÜM BULUNAMADI (Durum: {solver.StatusName(status)})")
        # Gevşek Mod
        model_diag = cp_model.CpModel()
        vars_diag = self._create_model(model_diag, strict_mode=False)
        # Hedef: Maximize
        total_assigned = sum(v['is_assigned'] for v in vars_diag.values())
        model_diag.Maximize(total_assigned)
        status_diag = solver.Solve(model_diag)
        if status_diag == cp_model.OPTIMAL or status_diag == cp_model.FEASIBLE:
            self._apply_solution(solver, vars_diag) # En iyi sonucu uygula
            return False, "Kısmi çözüm bulundu (Bazı dersler yerleşemedi)."
        else:
            return False, "Sistem tamamen kilitlenmiş durumda."
    def _perform_sanity_checks(self) -> bool:
        """Basit kapasite kontrolü."""
        return True # Şimdilik atla
    def _create_model(self, model: cp_model.CpModel, strict_mode: bool):
        """Modeli kurar."""
        vars_store = {} 
        # 1. Değişken Tanımları
        for act in self.activities:
            duration = act.duration
            valid_starts = self.num_periods - duration + 1
            possible_starts = []
            # Start Variables
            for d in range(self.num_days):
                for p in range(valid_starts):
                    v_name = f"x_{act.id}_{d}_{p}"
                    possible_starts.append(model.NewBoolVar(v_name))
            # Assignment Variable
            is_assigned = model.NewBoolVar(f"assigned_{act.id}")
            vars_store[act.id] = {
                'starts': possible_starts,
                'is_assigned': is_assigned,
                'act': act,
                'start_map': {} 
            }
            # Mapping
            idx = 0
            for d in range(self.num_days):
                for p in range(valid_starts):
                    vars_store[act.id]['start_map'][(d, p)] = possible_starts[idx]
                    idx += 1
            # KISIT: is_assigned <-> sum(starts)
            model.Add(sum(possible_starts) == is_assigned)
            if strict_mode:
                model.Add(is_assigned == 1)
        # 2. Çakışma ve Yasaklı Alan Kısıtları
        self._add_constraints(model, vars_store)
        return vars_store
    def _add_constraints(self, model, vars_store):
        """
        Çakışma ve Müsaitlik kurallarını ekler.
        **YENİ: Activity.forbidden_slots özelliğini de okur!**
        """
        # Slot Haritası: (d, p) -> [var1, var2...]
        slot_allocations = {} 
        for d in range(self.num_days):
            for p in range(self.num_periods):
                slot_allocations[(d, p)] = []
        for act_data in vars_store.values():
            act = act_data['act']
            # --- YENİ: Yasaklı Saatleri Engelle (Enjekte Edilmiş Kısıtlar) ---
            forbidden_slots = getattr(act, 'forbidden_slots', [])
            for (start_d, start_p), var in act_data['start_map'].items():
                # Eğer bu başlangıç noktası veya dersin süresi boyunca herhangi bir an
                # yasaklı bir slota denk geliyorsa, bu değişkeni 0'a zorla.
                is_forbidden = False
                for duration_i in range(act.duration):
                    current_p = start_p + duration_i
                    if (start_d, current_p) in forbidden_slots:
                        is_forbidden = True
                        break
                if is_forbidden:
                    model.Add(var == 0) # Bu pozisyona başlamayı yasakla
                    continue # Diğer işlemlere gerek yok, zaten yasaklandı
                # Yasak değilse haritaya ekle (Çakışma kontrolü için)
                for duration_i in range(act.duration):
                    current_p = start_p + duration_i
                    if current_p < self.num_periods:
                        slot_allocations[(start_d, current_p)].append((act, var))
        # --- Temel Çakışmalar (Aynı slotta birden fazla ders olamaz) ---
        for (d, p), potential_assignments in slot_allocations.items():
            if not potential_assignments: continue
            # Öğretmen Çakışması
            teacher_vars = {}
            # Sınıf Çakışması
            group_vars = {}
            for act, var in potential_assignments:
                # Öğretmen
                for tid in act.teacher_ids:
                    if tid not in teacher_vars: teacher_vars[tid] = []
                    teacher_vars[tid].append(var)
                # Grup
                if act.group_id != 0:
                    if act.group_id not in group_vars: group_vars[act.group_id] = []
                    group_vars[act.group_id].append(var)
            # Constraint: Sum <= 1
            for t_list in teacher_vars.values():
                if len(t_list) > 1: model.Add(sum(t_list) <= 1)
            for g_list in group_vars.values():
                if len(g_list) > 1: model.Add(sum(g_list) <= 1)
        # --- Eski Tip Kısıtlamalar (Hala varsa destekle) ---
        for constr in self.constraints:
            if isinstance(constr, TeacherNotAvailableTimesConstraint):
                tid = constr.teacher_id
                for d, p in constr.busy_slots:
                    if (d, p) in slot_allocations:
                        for act, var in slot_allocations[(d, p)]:
                            if tid in act.teacher_ids:
                                model.Add(var == 0)
            elif isinstance(constr, GroupNotAvailableTimesConstraint):
                gid = constr.group_id
                for d, p in constr.busy_slots:
                    if (d, p) in slot_allocations:
                        for act, var in slot_allocations[(d, p)]:
                            if act.group_id == gid:
                                model.Add(var == 0)
    def _apply_solution(self, solver, vars_store):
        """Çözümü Activity nesnelerine yansıtır."""
        count = 0
        for act_data in vars_store.values():
            act = act_data['act']
            # Sıfırla
            act.assigned_day = None
            act.assigned_period = None
            if solver.Value(act_data['is_assigned']) == 1:
                for (d, p), var in act_data['start_map'].items():
                    if solver.Value(var) == 1:
                        act.assigned_day = d
                        act.assigned_period = p
                        count += 1
                        break
        print(f"Toplam {count} ders başarıyla güncellendi.")
    def _analyze_failures(self, solver, vars_diag):
        pass # Gerekirse eklenebilir