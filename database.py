import sqlite3
import json
from models import Ogretmen, Ders, Sinif, Derslik, Idareci, Ogrenci, AyarlarModel, StajyerOgrenci, Activity
from utils import resource_path, natural_sort_key
from typing import Set, Optional
DB_NAME = "meydanbasi_okul.db"
CURRENT_DB_PATH = None
def set_active_database(db_path: str):
    global CURRENT_DB_PATH
    CURRENT_DB_PATH = db_path
def get_db_connection():
    path = CURRENT_DB_PATH if CURRENT_DB_PATH else DB_NAME
    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row
    return conn
def init_db():
    with get_db_connection() as conn:
        cursor = conn.cursor()
        # Tabloları oluştur... (Mevcut kodunuzdaki create table kısımları buraya gelecek)
        try:
            cursor.execute("ALTER TABLE dersler ADD COLUMN blok_formati TEXT DEFAULT ''")
        except sqlite3.OperationalError: pass
def get_scheduler_data():
    """
    Scheduler için verileri çeker ve MERGE işlemini yapar.
    Çoklu öğretmenli dersleri tekilleştirir.
    """
    conn = get_db_connection()
    cursor = conn.cursor()
    data = {
        "teachers": {},
        "groups": {}
    }
    # 1. ÖĞRETMENLERİ YÜKLE
    try:
        t_rows = cursor.execute("SELECT * FROM ogretmenler").fetchall()
        for row in t_rows:
            t = Ogretmen(
                row['ogretmen_id'],
                row['ad_soyad'],
                row['brans'],
                row['musait_degil'] if 'musait_degil' in row.keys() else "",
                row['nobet_gunleri'] if 'nobet_gunleri' in row.keys() else "",
                row['belletmen_mi'] if 'belletmen_mi' in row.keys() else 0,
                row['koordinatorluk_saatleri'] if 'koordinatorluk_saatleri' in row.keys() else ""
            )
            data["teachers"][t.ogretmen_id] = t
    except Exception as e:
        print(f"❌ Veritabanı Hatası (Öğretmenler): {e}")
    # 2. SINIFLARI YÜKLE
    try:
        g_rows = cursor.execute("SELECT * FROM siniflar").fetchall()
        for row in g_rows:
            g = Sinif(
                row['sinif_id'],
                row['seviye'],
                row['sube'],
                row['kapali_saatler'] if 'kapali_saatler' in row.keys() else "",
                row['staj_gunleri'] if 'staj_gunleri' in row.keys() else "",
                row['ogrenci_sayisi'] if 'ogrenci_sayisi' in row.keys() else 30
            )
            g.lessons = [] # Ders listesi temiz başlar
            data["groups"][g.sinif_id] = g
    except Exception as e:
        print(f"❌ Veritabanı Hatası (Sınıflar): {e}")
    # 3. DERSLERİ VE ATAMALARI YÜKLE (ZOMBİ KAYIT TEMİZLİĞİ VE MERGE)
    sql = """
        SELECT a.sinif_id, a.ders_id, a.ogretmen_id,
               d.ders_adi, d.kisaltma, d.haftalik_saat, d.brans,
               d.kultur_dersi_mi, d.gereken_derslik_tipi,
               d.blok_butunlugu_sart, d.atolye, d.zorluk_seviyesi, d.blok_formati
        FROM atamalar a
        JOIN dersler d ON a.ders_id = d.ders_id
        ORDER BY a.sinif_id, a.ders_id, a.ogretmen_id DESC
    """
    # NOT: 'ORDER BY ... ogretmen_id DESC' çok önemli.
    # Bu sayede gerçek öğretmen (ID > 0) önce gelir, boş kayıt (ID = 0) sonra gelir.
    try:
        rows = cursor.execute(sql).fetchall()
        # Merge Haritası
        created_lessons_map = {}
        for row in rows:
            gid = row['sinif_id']
            did = row['ders_id']
            tid = row['ogretmen_id']
            if gid not in data["groups"]: continue
            # --- ZOMBİ KAYIT KORUMASI ---
            # Anahtar: (Sınıf, Ders)
            unique_key = (gid, did)
            # Eğer bu ders zaten oluşturulmuşsa ve içindeki öğretmenler listesi doluysa (ID > 0),
            # ama şu an gelen satırın öğretmeni 0 (Boş) ise, bu satırı ZOMBİ kabul et ve ATLA.
            if unique_key in created_lessons_map:
                existing_lesson = created_lessons_map[unique_key]
                if existing_lesson.ogretmenler and tid == 0:
                    continue # ÇÖPE AT (Zombi Kayıt)
            teacher_obj = data["teachers"].get(tid)
            if unique_key not in created_lessons_map:
                # YENİ DERS OLUŞTUR
                blok_fmt = row['blok_formati'] if 'blok_formati' in row.keys() else ""
                new_lesson = Ders(
                    did, row['ders_adi'], row['kisaltma'], row['haftalik_saat'], row['brans'],
                    row['kultur_dersi_mi'],
                    row['gereken_derslik_tipi'] if 'gereken_derslik_tipi' in row.keys() else "",
                    row['blok_butunlugu_sart'] if 'blok_butunlugu_sart' in row.keys() else 0,
                    row['atolye'] if 'atolye' in row.keys() else 0,
                    row['zorluk_seviyesi'] if 'zorluk_seviyesi' in row.keys() else 1,
                    blok_fmt
                )
                new_lesson.ogretmenler = []
                if teacher_obj and tid > 0: # Sadece gerçek öğretmeni ekle
                    new_lesson.ogretmenler.append(teacher_obj)
                created_lessons_map[unique_key] = new_lesson
                data["groups"][gid].lessons.append(new_lesson)
            else:
                # MEVCUT DERSE EKLE
                existing_lesson = created_lessons_map[unique_key]
                if teacher_obj and tid > 0 and teacher_obj not in existing_lesson.ogretmenler:
                    existing_lesson.ogretmenler.append(teacher_obj)
    except Exception as e:
        print(f"❌ Veritabanı Hatası (Atamalar): {e}")
    conn.close()
    return data
def get_last_id(table_name, id_column_name):
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute(f"SELECT MAX({id_column_name}) FROM {table_name}")
    last_id = cursor.fetchone()[0]
    conn.close()
    return last_id if last_id is not None else 0
def get_all_teachers():
    conn = get_db_connection()
    rows = conn.execute("SELECT * FROM ogretmenler").fetchall()
    conn.close()
    ogretmen_list = [Ogretmen(row['ogretmen_id'], row['ad_soyad'], row['brans'], row['musait_degil'],
                             row['nobet_gunleri'] if 'nobet_gunleri' in row.keys() else '',
                             row['belletmen_mi'] if 'belletmen_mi' in row.keys() else 0,
                             row['koordinatorluk_saatleri'] if 'koordinatorluk_saatleri' in row.keys() else '')
                     for row in rows]
    # GÜNCELLEME: natural_sort_key kullanımı
    ogretmen_list.sort(key=lambda t: natural_sort_key(t.ad_soyad))
    return ogretmen_list
def update_teacher(ogretmen):
    conn = get_db_connection()
    conn.execute("UPDATE ogretmenler SET ad_soyad = ?, brans = ?, musait_degil = ?, nobet_gunleri = ?, belletmen_mi = ?, koordinatorluk_saatleri = ? WHERE ogretmen_id = ?",
             (ogretmen.ad_soyad, ogretmen.brans, ogretmen.musait_degil, ogretmen.nobet_gunleri, ogretmen.belletmen_mi, ogretmen.koordinatorluk_saatleri, ogretmen.ogretmen_id))
    conn.commit()
    conn.close()
def add_teacher(teacher):
    conn = get_db_connection()
    cursor = conn.cursor()
    # ID gönderilmiyor, otomatik üretiliyor.
    cursor.execute('INSERT INTO ogretmenler (ad_soyad, brans, musait_degil, nobet_gunleri, belletmen_mi, koordinatorluk_saatleri) VALUES (?, ?, ?, ?, ?, ?)',
             (teacher.ad_soyad, teacher.brans, teacher.musait_degil, teacher.nobet_gunleri, teacher.belletmen_mi, teacher.koordinatorluk_saatleri))
    new_id = cursor.lastrowid
    conn.commit()
    conn.close()
    return new_id
def delete_teacher(teacher_id):
    conn = get_db_connection()
    conn.execute("DELETE FROM ogretmenler WHERE ogretmen_id = ?", (teacher_id,))
    conn.commit()
    conn.close()
def get_all_courses():
    conn = get_db_connection()
    rows = conn.execute('SELECT * FROM dersler').fetchall()
    conn.close()
    ders_list = [Ders(
                    row['ders_id'],
                    row['ders_adi'],
                    row['kisaltma'],
                    row['haftalik_saat'],
                    row['brans'],
                    row['kultur_dersi_mi'],
                    row['gereken_derslik_tipi'] if 'gereken_derslik_tipi' in row.keys() else "",
                    row['blok_butunlugu_sart'] if 'blok_butunlugu_sart' in row.keys() else 0,
                    row['atolye'] if 'atolye' in row.keys() else 0,
                    row['zorluk_seviyesi'] if 'zorluk_seviyesi' in row.keys() else 1,
                    # YENİ ALAN:
                    row['blok_formati'] if 'blok_formati' in row.keys() else ""
                ) for row in rows]    
    from utils import natural_sort_key
    ders_list.sort(key=lambda d: natural_sort_key(d.ders_adi))
    return ders_list
def add_course(course):
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("PRAGMA table_info(dersler)")
    columns = [col[1] for col in cursor.fetchall()]
    query_cols = ["ders_adi", "kisaltma", "haftalik_saat", "brans", "kultur_dersi_mi", "gereken_derslik_tipi"]
    query_vals = [course.ders_adi, course.kisaltma, course.haftalik_saat, course.brans, course.kultur_dersi_mi, course.gereken_derslik_tipi]
    # İsteğe bağlı kolonlar
    if 'blok_butunlugu_sart' in columns:
        query_cols.append("blok_butunlugu_sart"); query_vals.append(getattr(course, 'blok_butunlugu_sart', 0))
    if 'atolye' in columns:
        query_cols.append("atolye"); query_vals.append(getattr(course, 'atolye', 0))
    if 'zorluk_seviyesi' in columns:
        query_cols.append("zorluk_seviyesi"); query_vals.append(getattr(course, 'zorluk_seviyesi', 1))
    # YENİ KOLON
    if 'blok_formati' in columns:
        query_cols.append("blok_formati")
        query_vals.append(getattr(course, 'blok_formati', ""))
    placeholders = ", ".join(["?"] * len(query_cols))
    col_names = ", ".join(query_cols)
    sql = f"INSERT INTO dersler ({col_names}) VALUES ({placeholders})"
    cursor.execute(sql, tuple(query_vals))
    new_id = cursor.lastrowid
    conn.commit()
    conn.close()
    return new_id
def update_course(course):
    conn = get_db_connection()
    try:
        # Dinamik update yerine, yeni kolonu da içeren statik update daha güvenli
        conn.execute('''
            UPDATE dersler SET
                ders_adi = ?,
                kisaltma = ?,
                haftalik_saat = ?,
                brans = ?,
                kultur_dersi_mi = ?,
                gereken_derslik_tipi = ?,
                blok_butunlugu_sart = ?,
                atolye = ?,
                zorluk_seviyesi = ?,
                blok_formati = ?
            WHERE ders_id = ?
        ''', (
            course.ders_adi,
            course.kisaltma,
            course.haftalik_saat,
            course.brans,
            course.kultur_dersi_mi,
            course.gereken_derslik_tipi,
            getattr(course, 'blok_butunlugu_sart', 0),
            getattr(course, 'atolye', 0),
            getattr(course, 'zorluk_seviyesi', 1),
            getattr(course, 'blok_formati', ""), # YENİ DEĞER
            course.ders_id
        ))
    except Exception as e:
        print(f"Update uyarısı: {e}")
    conn.commit()
    conn.close()
def delete_course(ders_id):
    conn = get_db_connection()
    conn.execute("DELETE FROM dersler WHERE ders_id = ?", (ders_id,))
    conn.commit()
    conn.close()
def add_common_course(seviye, ders_id):
    """Ortak dersler tablosuna yeni bir şablon kaydı ekler."""
    conn = get_db_connection()
    # Aynı kayıt zaten varsa hata vermemesi için OR IGNORE kullanıyoruz.
    conn.execute("INSERT OR IGNORE INTO ortak_dersler (seviye, ders_id) VALUES (?, ?)", (seviye, ders_id))
    conn.commit()
    conn.close()
def get_common_course_ids_for_level(seviye):
    """Belirli bir sınıf seviyesi için tanımlanmış tüm ortak derslerin ID'lerini döndürür."""
    conn = get_db_connection()
    rows = conn.execute("SELECT ders_id FROM ortak_dersler WHERE seviye = ?", (seviye,)).fetchall()
    conn.close()
    return [row['ders_id'] for row in rows]
def get_all_classes():
    conn = get_db_connection()
    rows = conn.execute('SELECT * FROM siniflar').fetchall()
    conn.close()
    # --- DÜZELTME: Hatalı olan yeniden tanımlama kaldırıldı ---
    sinif_list = [Sinif(row['sinif_id'], row['seviye'], row['sube'], row['kapali_saatler'],
                         row['staj_gunleri'] if 'staj_gunleri' in row.keys() else '',
                         row['ogrenci_sayisi'] if 'ogrenci_sayisi' in row.keys() else 30) # <<< YENİ ALAN
                  for row in rows]
    import locale
    sinif_list.sort(key=lambda s: (s.seviye, locale.strxfrm(s.sube)))
    return sinif_list
def add_class(class_obj):
    conn = get_db_connection()
    cursor = conn.cursor()
    # ID gönderilmiyor, otomatik üretiliyor.
    cursor.execute('INSERT INTO siniflar (seviye, sube, kapali_saatler, staj_gunleri, ogrenci_sayisi) VALUES (?, ?, ?, ?, ?)',
                 (class_obj.seviye, class_obj.sube, class_obj.kapali_saatler, class_obj.staj_gunleri, class_obj.ogrenci_sayisi))
    new_id = cursor.lastrowid
    conn.commit()
    conn.close()
    return new_id
def update_class(sinif):
    conn = get_db_connection()
    conn.execute("UPDATE siniflar SET seviye = ?, sube = ?, kapali_saatler = ?, staj_gunleri = ?, ogrenci_sayisi = ? WHERE sinif_id = ?",
                 (sinif.seviye, sinif.sube, sinif.kapali_saatler, sinif.staj_gunleri, sinif.ogrenci_sayisi, sinif.sinif_id))
    conn.commit()
    conn.close()
def save_class_constraints(class_id, kapali_saatler_str, staj_gunleri_str):
    conn = get_db_connection()
    conn.execute("UPDATE siniflar SET kapali_saatler = ?, staj_gunleri = ? WHERE sinif_id = ?",
                 (kapali_saatler_str, staj_gunleri_str, class_id))
    conn.commit()
    conn.close()
def delete_class(sinif_id):
    conn = get_db_connection()
    conn.execute("DELETE FROM siniflar WHERE sinif_id = ?", (sinif_id,))
    conn.commit()
    conn.close()
def get_all_classrooms():
    """Tüm derslikleri veritabanından çeker."""
    conn = get_db_connection()
    rows = conn.execute('SELECT * FROM derslikler').fetchall()
    conn.close()
    derslik_list = [Derslik(row['derslik_id'], row['derslik_adi'], row['kapasite'], row['derslik_tipi'])
                    for row in rows]
    # GÜNCELLEME: natural_sort_key kullanımı (Örn: Derslik 2 < Derslik 10)
    derslik_list.sort(key=lambda d: natural_sort_key(d.derslik_adi))
    return derslik_list
def add_classroom(classroom):
    conn = get_db_connection()
    cursor = conn.cursor()
    # ID gönderilmiyor, otomatik üretiliyor.
    cursor.execute('INSERT INTO derslikler (derslik_adi, kapasite, derslik_tipi) VALUES (?, ?, ?)',
                 (classroom.derslik_adi, classroom.kapasite, classroom.derslik_tipi))
    new_id = cursor.lastrowid
    conn.commit()
    conn.close()
    return new_id
def update_classroom(classroom: Derslik):
    """Mevcut bir derslik kaydını günceller."""
    conn = get_db_connection()
    conn.execute('UPDATE derslikler SET derslik_adi = ?, kapasite = ?, derslik_tipi = ? WHERE derslik_id = ?',
                 (classroom.derslik_adi, classroom.kapasite, classroom.derslik_tipi, classroom.derslik_id))
    conn.commit()
    conn.close()
def delete_classroom(derslik_id: int):
    """Bir derslik kaydını siler."""
    conn = get_db_connection()
    conn.execute("DELETE FROM derslikler WHERE derslik_id = ?", (derslik_id,))
    conn.commit()
    conn.close()
def get_courses_for_class(class_id):
    conn = get_db_connection()
    rows = conn.execute("""
        SELECT DISTINCT d.* FROM dersler d
        JOIN atamalar a ON d.ders_id = a.ders_id
        WHERE a.sinif_id = ?
    """, (class_id,)).fetchall()
    conn.close()
    ders_list = []
    for row in rows:
        row_keys = row.keys()
        ders = Ders(
            row['ders_id'],
            row['ders_adi'],
            row['kisaltma'],
            row['haftalik_saat'],
            row['brans'],
            row['kultur_dersi_mi'],
            row['gereken_derslik_tipi'] if 'gereken_derslik_tipi' in row_keys else "",
            row['blok_butunlugu_sart'] if 'blok_butunlugu_sart' in row_keys else 0,
            row['atolye'] if 'atolye' in row_keys else 0,
            row['zorluk_seviyesi'] if 'zorluk_seviyesi' in row_keys else 1
        )
        ders_list.append(ders)
    from utils import natural_sort_key
    ders_list.sort(key=lambda d: natural_sort_key(d.ders_adi))
    return ders_list
def add_course_to_class(class_id, course_id):
    conn = get_db_connection()
    conn.execute("INSERT OR IGNORE INTO atamalar (sinif_id, ders_id, ogretmen_id) VALUES (?, ?, ?)", (class_id, course_id, 0))
    conn.commit()
    conn.close()
def remove_course_from_class(class_id, course_id):
    conn = get_db_connection()
    # Bu derse atanmış tüm öğretmenleri sil
    conn.execute("DELETE FROM atamalar WHERE sinif_id = ? AND ders_id = ?", (class_id, course_id))
    conn.commit()
    conn.close()
def get_all_assignments():
    """
    Tüm atamaları (sınıf_id, ders_id, ogretmen_id) tuple listesi olarak döndürür.
    Scheduler.py bu fonksiyon ismini kullanır.
    """
    conn = get_db_connection()
    # Sütunları isimleriyle seçerek sırayı garanti altına alalım
    rows = conn.execute("SELECT sinif_id, ders_id, ogretmen_id FROM atamalar").fetchall()
    conn.close()
    # Her bir sqlite3.Row nesnesini basit bir tuple'a çeviriyoruz.
    return [tuple(row) for row in rows]
# Geriye dönük uyumluluk (Main.py hala bu ismi kullanıyorsa hata vermesin)
get_assignments = get_all_assignments
def update_teacher_assignments(class_id, course_id, teacher_ids):
    """Bir sınıf/ders için öğretmen atamalarını günceller."""
    conn = get_db_connection()
    # Önce mevcut atamaları sil
    conn.execute("DELETE FROM atamalar WHERE sinif_id = ? AND ders_id = ?", (class_id, course_id))
    # Sonra yeni atamaları ekle
    for teacher_id in teacher_ids:
        conn.execute("INSERT INTO atamalar (sinif_id, ders_id, ogretmen_id) VALUES (?, ?, ?)", (class_id, course_id, teacher_id))
    conn.commit()
    conn.close()
def get_teachers_for_class_course(class_id, course_id):
    """Belirli bir sınıf ve ders için atanan öğretmenlerin ID'lerini döndürür."""
    conn = get_db_connection()
    rows = conn.execute("SELECT ogretmen_id FROM atamalar WHERE sinif_id = ? AND ders_id = ?", (class_id, course_id)).fetchall()
    conn.close()
    return [row['ogretmen_id'] for row in rows]
def save_locked_lessons_for_class(class_id, locked_lessons):
    """Bir sınıfın kilitli derslerini kaydeder. locked_lessons = [(ders_id, gun_idx, saat_idx), ...]"""
    conn = get_db_connection()
    # Önce o sınıfa ait tüm kilitleri sil
    conn.execute("DELETE FROM kilitli_dersler WHERE sinif_id = ?", (class_id,))
    # Sonra yenilerini ekle
    if locked_lessons:
        conn.executemany("INSERT INTO kilitli_dersler (sinif_id, ders_id, gun_idx, saat_idx) VALUES (?, ?, ?, ?)",
                         [(class_id, d_id, g_idx, s_idx) for d_id, g_idx, s_idx in locked_lessons])
    conn.commit()
    conn.close()
def get_locked_lessons_for_class(class_id):
    """Bir sınıfa ait kilitli dersleri getirir."""
    conn = get_db_connection()
    rows = conn.execute("SELECT ders_id, gun_idx, saat_idx FROM kilitli_dersler WHERE sinif_id = ?", (class_id,)).fetchall()
    conn.close()
    return [tuple(row) for row in rows]
def get_all_locked_lessons():
    """Tüm kilitli dersleri çözücü için getirir."""
    conn = get_db_connection()
    rows = conn.execute("SELECT sinif_id, ders_id, gun_idx, saat_idx FROM kilitli_dersler").fetchall()
    conn.close()
    return [tuple(row) for row in rows]
def clear_courses_for_class(class_id):
    """Belirli bir sınıfa atanmış tüm dersleri ve öğretmen atamalarını temizler."""
    conn = get_db_connection()
    # Hem ders-sınıf ilişkisini hem de öğretmen atamasını temizle
    conn.execute("DELETE FROM atamalar WHERE sinif_id = ?", (class_id,))
    conn.commit()
    conn.close()
def clear_all_course_assignments():
    """Tüm sınıflar için yapılmış tüm ders ve öğretmen atamalarını temizler."""
    conn = get_db_connection()
    conn.execute("DELETE FROM atamalar")
    conn.commit()
    conn.close()
def clear_all_teacher_busy_slots():
    """TÜM öğretmenlerin 'musait_degil' VE 'koordinatorluk_saatleri' alanlarını temizler."""
    conn = get_db_connection()
    # Tüm öğretmenlerin musait_degil VE koordinatorluk_saatleri sütunlarını boş bir string ile güncelle
    conn.execute("UPDATE ogretmenler SET musait_degil = ?, koordinatorluk_saatleri = ?", ("", ""))
    conn.commit()
    conn.close()
    print("Tüm öğretmen meşguliyet ve koordinatörlük kısıtlamaları veritabanından temizlendi.")
def clear_all_class_constraints_and_locks():
    """TÜM sınıfların 'kapali_saatler' VE 'staj_gunleri' alanlarını ve TÜM 'kilitli_dersler' kayıtlarını temizler."""
    conn = get_db_connection()
    # 1. Tüm kapalı saatleri temizle
    conn.execute("UPDATE siniflar SET kapali_saatler = ?, staj_gunleri = ?", ("", "")) # <<< DEĞİŞİKLİK
    # 2. Tüm kilitli ders kayıtlarını sil
    conn.execute("DELETE FROM kilitli_dersler")
    conn.commit()
    conn.close()
    print("Tüm sınıf kapalı saatleri ve kilitli dersler veritabanından temizlendi.")
def get_guidance_teacher_for_class(class_id):
    """
    Belirli bir sınıf için 'REHBERLİK' dersine atanan öğretmenin adını döndürür.
    Bulamazsa None döndürür.
    """
    conn = get_db_connection()
    # Dersler, atamalar ve öğretmenler tablolarını birleştirerek arama yap
    row = conn.execute("""
        SELECT o.ad_soyad
        FROM atamalar a
        JOIN dersler d ON a.ders_id = d.ders_id
        JOIN ogretmenler o ON a.ogretmen_id = o.ogretmen_id
        WHERE a.sinif_id = ? AND d.ders_adi = 'REHBERLİK' AND a.ogretmen_id != 0
    """, (class_id,)).fetchone()
    conn.close()
    # Eğer bir sonuç bulunduysa, sadece 'ad_soyad' sütununu döndür
    return row['ad_soyad'] if row else None
def get_all_admins():
    conn = get_db_connection()
    rows = conn.execute("SELECT * FROM idareciler ORDER BY idareci_id").fetchall()
    conn.close()
    return [Idareci(row['idareci_id'], row['unvan'], row['ad_soyad']) for row in rows]
def add_admin(admin):
    conn = get_db_connection()
    cursor = conn.cursor()
    # ID gönderilmiyor, otomatik üretiliyor.
    cursor.execute('INSERT INTO idareciler (unvan, ad_soyad) VALUES (?, ?)',
                 (admin.unvan, admin.ad_soyad))
    new_id = cursor.lastrowid
    conn.commit()
    conn.close()
    return new_id
def update_admin(admin):
    conn = get_db_connection()
    conn.execute("UPDATE idareciler SET unvan = ?, ad_soyad = ? WHERE idareci_id = ?",
                 (admin.unvan, admin.ad_soyad, admin.idareci_id))
    conn.commit()
    conn.close()
def delete_admin(admin_id):
    conn = get_db_connection()
    conn.execute("DELETE FROM idareciler WHERE idareci_id = ?", (admin_id,))
    conn.commit()
    conn.close()
def get_guidance_class_for_teacher(teacher_id):
    """
    Belirli bir öğretmenin 'REHBERLİK' dersine atandığı sınıfı döndürür.
    Birden fazla varsa ilkini döndürür, yoksa None döndürür.
    """
    conn = get_db_connection()
    # Dersler, atamalar ve sınıflar tablolarını birleştirerek arama yap
    row = conn.execute("""
        SELECT s.seviye, s.sube
        FROM atamalar a
        JOIN dersler d ON a.ders_id = d.ders_id
        JOIN siniflar s ON a.sinif_id = s.sinif_id
        WHERE a.ogretmen_id = ? AND d.ders_adi = 'REHBERLİK' AND a.sinif_id != 0
        LIMIT 1
    """, (teacher_id,)).fetchone()
    conn.close()
    # Eğer bir sonuç bulunduysa, sınıf adını "Seviye/Şube" formatında döndür
    return f"{row['seviye']}/{row['sube']}" if row else None
def add_student_batch(student_data_list):
    """
    Toplu öğrenci ekleme.
    student_data_list = [(ogrenci_no, ad_soyad, sinif_id), ...]
    """
    if not student_data_list:
        return 0
    conn = get_db_connection()
    cursor = conn.cursor()
    try:
        # executemany ile toplu INSERT yap (çok daha hızlı)
        cursor.executemany(
            'INSERT INTO ogrenciler (ogrenci_no, ad_soyad, sinif_id) VALUES (?, ?, ?)',
            student_data_list
        )
        conn.commit()
        added_count = cursor.rowcount
        print(f"Veritabanına {added_count} öğrenci eklendi.")
        return added_count
    except sqlite3.Error as e:
        print(f"HATA: Toplu öğrenci eklenirken: {e}")
        conn.rollback()
        return 0
    finally:
        conn.close()
def clear_all_students():
    """TÜM öğrencileri veritabanından siler."""
    conn = get_db_connection()
    try:
        conn.execute("DELETE FROM ogrenciler")
        conn.commit()
        print("BİLGİ: 'ogrenciler' tablosundaki tüm kayıtlar silindi.")
    except Exception as e:
        print(f"HATA: Öğrenciler silinirken: {e}")
        conn.rollback()
    finally:
        conn.close()
def clear_students_for_class(sinif_id):
    """SADECE belirli bir sınıftaki öğrencileri siler."""
    conn = get_db_connection()
    try:
        conn.execute("DELETE FROM ogrenciler WHERE sinif_id = ?", (sinif_id,))
        conn.commit()
        print(f"BİLGİ: Sınıf ID {sinif_id} için öğrenciler silindi.")
    except Exception as e:
        print(f"HATA: Sınıfa özel öğrenciler silinirken: {e}")
        conn.rollback()
    finally:
        conn.close()
def get_students_by_class_id(sinif_id):
    """Belirli bir sınıftaki öğrencileri çeker."""
    conn = get_db_connection()
    rows = conn.execute("SELECT * FROM ogrenciler WHERE sinif_id = ? ORDER BY ad_soyad", (sinif_id,)).fetchall()
    conn.close()
    return [
        Ogrenci(row['ogrenci_id'], row['ogrenci_no'], row['ad_soyad'], row['sinif_id'])
        for row in rows
    ]
# --- Ayarlar Fonksiyonları ---
def get_settings():
    """
    Uygulama ayarlarını (okul bilgileri ve SGK) veritabanından çeker.
    'ayarlar' tablosunda her zaman id=1 olan tek bir satır olmalıdır.
    """
    conn = get_db_connection()
    try:
        row = conn.execute("SELECT * FROM ayarlar WHERE id = 1").fetchone()
        # Eğer veritabanı yeni oluşturulduysa ve satır yoksa (teorik olarak olmamalı)
        if row is None:
            print("HATA: Ayarlar tablosu boş! Varsayılan satır ekleniyor.")
            conn.execute("INSERT OR IGNORE INTO ayarlar (id) VALUES (1)")
            conn.commit()
            # Tekrar oku
            row = conn.execute("SELECT * FROM ayarlar WHERE id = 1").fetchone()
        # models.py'deki yeni sınıfı kullanarak bir nesne oluştur
        return AyarlarModel(row)
    except Exception as e:
        print(f"HATA: Ayarlar okunurken: {e}")
        # Hata durumunda, veritabanı yapısını yansıtan boş bir dict oluştur
        # Bu, AyarlarModel'in __init__ metodunun beklemediği bir durum
        # Bu yüzden programın çökmemesi için manuel bir sahte 'row' oluşturabiliriz
        # Veya daha iyisi, hatayı yükseltip programın başında fark edilmesini sağlarız.
        raise e
    finally:
        conn.close()
def update_settings(ayarlar_dict):
    """
    Gelen sözlük (dict) formatındaki ayarları veritabanına kaydeder.
    ayarlar_dict = {"okul_adi": "...", "sgk_sicil_no": "...", ...}
    """
    conn = get_db_connection()
    try:
        # Sorguyu ve parametreleri dinamik olarak oluşturmak yerine
        # tüm alanların güncellendiği sabit bir sorgu kullanmak daha güvenlidir.
        sql = """
            UPDATE ayarlar SET
                okul_adi = ?,
                mudur_adi = ?,
                mudur_yardimcisi_adi = ?,
                is_meslek_lisesi = ?,
                sgk_sicil_no = ?,
                sgk_vergi_no = ?,
                sgk_isyeri_sifresi = ?,
                sgk_sistem_sifresi = ?,
                sgk_araci_no = ?,
                sgk_kontrol_no = ?
            WHERE id = 1
        """
        # Sözlükten (dict) değerleri doğru sırayla al
        params = (
            ayarlar_dict.get('okul_adi', ''),
            ayarlar_dict.get('mudur_adi', ''),
            ayarlar_dict.get('mudur_yardimcisi_adi', ''),
            bool(ayarlar_dict.get('is_meslek_lisesi', False)),
            ayarlar_dict.get('sgk_sicil_no', ''),
            ayarlar_dict.get('sgk_vergi_no', ''),
            ayarlar_dict.get('sgk_isyeri_sifresi', ''),
            ayarlar_dict.get('sgk_sistem_sifresi', ''),
            ayarlar_dict.get('sgk_araci_no', '000'),
            ayarlar_dict.get('sgk_kontrol_no', '')
        )
        conn.execute(sql, params)
        conn.commit()
        print("Bilgi: Ayarlar veritabanında güncellendi.")
    except Exception as e:
        print(f"HATA: Ayarlar güncellenirken: {e}")
        conn.rollback()
    finally:
        conn.close()
# --- Stajyer Öğrenci Fonksiyonları ---
def validate_tck_no(tck_no: str) -> bool:
    """
    TCK No'nun geçerliliğini kontrol eder.
    - 11 haneli olmalı
    - Sadece rakamlardan oluşmalı
    - İlk hane 0 olamaz
    """
    if not tck_no or len(tck_no) != 11:
        return False
    if not tck_no.isdigit():
        return False
    if tck_no[0] == '0':
        return False
    # TCK No algoritması kontrolü (opsiyonel ama önerilen)
    try:
        digits = [int(d) for d in tck_no]
        # 10. hane kontrolü
        odd_sum = sum(digits[0:9:2])  # 1,3,5,7,9. haneler
        even_sum = sum(digits[1:9:2])  # 2,4,6,8. haneler
        tenth_digit = (odd_sum * 7 - even_sum) % 10
        if tenth_digit != digits[9]:
            return False
        # 11. hane kontrolü
        sum_first_ten = sum(digits[0:10])
        eleventh_digit = sum_first_ten % 10
        if eleventh_digit != digits[10]:
            return False
        return True
    except:
        return False
def get_all_stajyerler():
    """Tüm stajyer öğrencileri veritabanından çeker."""
    conn = get_db_connection()
    try:
        rows = conn.execute("SELECT * FROM stajyer_ogrenciler ORDER BY ad, soyad").fetchall()
        # models.py'deki StajyerOgrenci sınıfını kullanarak nesneleri oluştur
        stajyer_list = [
            StajyerOgrenci(
                stajyer_id=row['stajyer_id'],
                ad=row['ad'],
                soyad=row['soyad'],
                tck_no=row['tck_no'],
                meslek_kodu=row['meslek_kodu'],
                ucret=row['ucret'],
                prim_gunu=row['prim_gunu'],
                ise_giris_ggaa=row['ise_giris_ggaa'],
                isten_cikis_ggaa=row['isten_cikis_ggaa'],
                eksik_gun=row['eksik_gun'],
                eksik_gun_nedeni=row['eksik_gun_nedeni'],
                isten_cikis_nedeni=row['isten_cikis_nedeni']
            ) for row in rows
        ]
        return stajyer_list
    except Exception as e:
        print(f"HATA: Stajyerler okunurken: {e}")
        return []
    finally:
        conn.close()
def add_stajyer(stajyer: StajyerOgrenci):
    """Yeni bir stajyer kaydı ekler ve yeni ID'yi döndürür."""
    # TCK No validasyonu
    if not validate_tck_no(stajyer.tck_no):
        raise ValueError(f"Geçersiz TCK No: {stajyer.tck_no}. TCK No 11 haneli ve geçerli bir numara olmalıdır.")
    conn = get_db_connection()
    try:
        cursor = conn.cursor()
        cursor.execute('''
            INSERT INTO stajyer_ogrenciler (
                ad, soyad, tck_no, meslek_kodu, ucret, prim_gunu,
                ise_giris_ggaa, isten_cikis_ggaa, eksik_gun, eksik_gun_nedeni, isten_cikis_nedeni
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (
            stajyer.ad, stajyer.soyad, stajyer.tck_no, stajyer.meslek_kodu, stajyer.ucret, stajyer.prim_gunu,
            stajyer.ise_giris_ggaa, stajyer.isten_cikis_ggaa, stajyer.eksik_gun,
            stajyer.eksik_gun_nedeni, stajyer.isten_cikis_nedeni
        ))
        new_id = cursor.lastrowid
        conn.commit()
        return new_id
    except sqlite3.IntegrityError as e:
        # TCK No unique hatası
        print(f"HATA: Stajyer eklenemedi (TCK No): {e}")
        return None
    except Exception as e:
        print(f"HATA: Stajyer eklenirken: {e}")
        conn.rollback()
        return None
    finally:
        conn.close()
def update_stajyer(stajyer: StajyerOgrenci):
    """Mevcut bir stajyer kaydını günceller."""
    # TCK No validasyonu
    if not validate_tck_no(stajyer.tck_no):
        raise ValueError(f"Geçersiz TCK No: {stajyer.tck_no}. TCK No 11 haneli ve geçerli bir numara olmalıdır.")
    conn = get_db_connection()
    try:
        conn.execute('''
            UPDATE stajyer_ogrenciler SET
                ad = ?, soyad = ?, tck_no = ?, meslek_kodu = ?, ucret = ?, prim_gunu = ?,
                ise_giris_ggaa = ?, isten_cikis_ggaa = ?, eksik_gun = ?,
                eksik_gun_nedeni = ?, isten_cikis_nedeni = ?
            WHERE stajyer_id = ?
        ''', (
            stajyer.ad, stajyer.soyad, stajyer.tck_no, stajyer.meslek_kodu, stajyer.ucret, stajyer.prim_gunu,
            stajyer.ise_giris_ggaa, stajyer.isten_cikis_ggaa, stajyer.eksik_gun,
            stajyer.eksik_gun_nedeni, stajyer.isten_cikis_nedeni,
            stajyer.stajyer_id
        ))
        conn.commit()
        return True
    except sqlite3.IntegrityError as e:
        print(f"HATA: Stajyer güncellenemedi (TCK No): {e}")
        return False
    except Exception as e:
        print(f"HATA: Stajyer güncellenirken: {e}")
        conn.rollback()
        return False
    finally:
        conn.close()
def delete_stajyer(stajyer_id: int):
    """Bir stajyer kaydını siler."""
    conn = get_db_connection()
    try:
        conn.execute("DELETE FROM stajyer_ogrenciler WHERE stajyer_id = ?", (stajyer_id,))
        conn.commit()
        return True
    except Exception as e:
        print(f"HATA: Stajyer silinirken: {e}")
        conn.rollback()
        return False
    finally:
        conn.close()
# ============================================
# DERS PROGRAMI KAYDETME / YÜKLEME
# ============================================
def save_schedule(solution_data: dict):
    """
    Ders programını 'ders_programi' tablosuna kaydeder.
    Veritabanı Şeması: sinif_id, gun_idx, saat_idx, ders_id, ogretmen_ids
    """
    if not solution_data:
        print("Uyarı: Kaydedilecek program verisi boş.")
        return False

    # Modül seviyesinde bağlantı alıyoruz (Class içinde değil)
    conn = get_db_connection()
    cursor = conn.cursor()
    
    try:
        # 1. Mevcut programı temizle
        cursor.execute('DELETE FROM ders_programi')
        
        kayit_sayisi = 0
        
        # solution_data genellikle {class_id: [ScheduleEntry, ...]} formatındadır.
        for key, val in solution_data.items():
            # Key (Sınıf ID) kontrolü
            try:
                sinif_id = int(key)
            except ValueError:
                continue 

            # --- DURUM A: Scheduler Nesne Listesi (ScheduleEntry) ---
            if isinstance(val, list) and len(val) > 0 and hasattr(val[0], 'course_id'):
                for entry in val:
                    # Öğretmen ID'lerini listeye al
                    t_ids = getattr(entry, 'teacher_ids', [])
                    if not t_ids and hasattr(entry, 'teacher_id'):
                        t_ids = [entry.teacher_id]
                    
                    # Liste içindeki 0 veya boş değerleri temizle ve string yap
                    # Örnek: [1, 5] -> "1,5"
                    valid_ids = [str(t) for t in t_ids if t != 0 and t is not None]
                    ogretmen_str = ",".join(valid_ids)

                    cursor.execute('''
                        INSERT INTO ders_programi (sinif_id, gun_idx, saat_idx, ders_id, ogretmen_ids)
                        VALUES (?, ?, ?, ?, ?)
                    ''', (entry.class_id, entry.day_idx, entry.period_idx, entry.course_id, ogretmen_str))
                    
                    kayit_sayisi += 1

            # --- DURUM B: Eski Grid Formatı (Liste içinde Liste) ---
            elif isinstance(val, list):
                for period_idx, row_data in enumerate(val):
                    if not isinstance(row_data, list): continue
                    for day_idx, cell in enumerate(row_data):
                        # cell formatı: [ders_id, [ogretmen_ids]]
                        if isinstance(cell, (list, tuple)) and len(cell) >= 2:
                            ders_id = cell[0]
                            raw_teachers = cell[1]
                            
                            # Öğretmen verisini string'e çevir
                            if isinstance(raw_teachers, list):
                                ogretmen_str = ",".join(str(t) for t in raw_teachers)
                            else:
                                ogretmen_str = str(raw_teachers)

                            if ders_id:
                                cursor.execute('''
                                    INSERT INTO ders_programi (sinif_id, gun_idx, saat_idx, ders_id, ogretmen_ids)
                                    VALUES (?, ?, ?, ?, ?)
                                ''', (sinif_id, day_idx, period_idx, ders_id, ogretmen_str))
                                kayit_sayisi += 1

        # 2. DEĞİŞİKLİKLERİ KALICI YAP
        conn.commit()
        print(f"Veritabanı güncelleme başarılı. Toplam {kayit_sayisi} ders atandı.")
        conn.close()
        return True

    except Exception as e:
        print(f"Veritabanı Kayıt Hatası: {e}")
        conn.rollback()
        conn.close()
        return False
        
def _insert_cell(cursor, sinif_id, day_idx, period_idx, cell):
    """Yardımcı fonksiyon: Tek bir hücreyi DB'ye yazar."""
    try:
        # Cell formatı: [ders_id, [hoca_id, ...]] veya (ders_id, hoca_id)
        if isinstance(cell, (list, tuple)) and len(cell) >= 2:
            ders_id = cell[0]
            raw_teachers = cell[1]
            # Öğretmen listesini string'e çevir
            if isinstance(raw_teachers, list):
                ogretmen_str = ','.join(str(o) for o in raw_teachers)
            else:
                ogretmen_str = str(raw_teachers)
            cursor.execute('''
                INSERT INTO ders_programi
                (sinif_id, gun_idx, saat_idx, ders_id, ogretmen_ids)
                VALUES (?, ?, ?, ?, ?)
            ''', (sinif_id, day_idx, period_idx, ders_id, ogretmen_str))
    except Exception as e:
        print(f"Hücre yazma hatası: {e}")
def load_schedule():
    """Programı veritabanından yükler."""
    conn = get_db_connection()
    try:
        cursor = conn.cursor()
        cursor.execute('SELECT sinif_id, gun_idx, saat_idx, ders_id, ogretmen_ids FROM ders_programi')
        rows = cursor.fetchall()
        if not rows:
            return {}
        # Boyutları bul
        max_period = 0
        max_day = 0
        for r in rows:
            if r['saat_idx'] > max_period: max_period = r['saat_idx']
            if r['gun_idx'] > max_day: max_day = r['gun_idx']
        max_period += 1
        max_day += 1
        sinif_ids = set(r['sinif_id'] for r in rows)
        # Boş yapı
        result = {}
        for sid in sinif_ids:
            result[sid] = [[None for _ in range(max_day)] for _ in range(max_period)]
        # Doldur
        for row in rows:
            sid = row['sinif_id']
            period = row['saat_idx']
            day = row['gun_idx']
            ders_id = row['ders_id']
            # Öğretmen ID'lerini parse et
            try:
                if isinstance(row['ogretmen_ids'], str):
                    ogr_ids = [int(x) for x in row['ogretmen_ids'].split(',') if x.strip()]
                else:
                    ogr_ids = [row['ogretmen_ids']] # Tekil int gelirse
            except:
                ogr_ids = []
            # Veriyi TUPLE değil LIST olarak döndürüyoruz [ders_id, [hoca_idleri]]
            # Arayüz (GUI) genelde List bekler.
            result[sid][period][day] = [ders_id, ogr_ids]
        print(f"✓ Program veritabanından yüklendi ({len(rows)} kayıt)")
        return result
    except Exception as e:
        print(f"✗ Yükleme hatası: {e}")
        return {}
    finally:
        conn.close()
def has_saved_schedule():
    """Kayıtlı program var mı?"""
    conn = get_db_connection()
    try:
        cursor = conn.cursor()
        cursor.execute('SELECT COUNT(*) as cnt FROM ders_programi')
        return cursor.fetchone()['cnt'] > 0
    except:
        return False
    finally:
        conn.close()