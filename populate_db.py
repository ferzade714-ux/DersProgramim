# populate_db.py

import database
from models import Ogretmen, Ders, Sinif
import os

# Meydanbasi kullanıcısının veritabanını hedefle
database.set_active_database("C:/Users/90530/Desktop/DersProgramiV2/meydanbasi_okul.db")

def populate():
    # Eski veritabanını sil ve yeniden oluştur
    db_path = "C:/Users/90530/Desktop/DersProgramiV2/meydanbasi_okul.db"
    if os.path.exists(db_path):
        os.remove(db_path)
        print(f"✅ Eski veritabanı silindi: {db_path}")
    
    database.init_db()
    print("✅ Temiz veritabanı ve tablolar oluşturuldu.")
    
    ortak_dersler_sablonu = {
        '9': [
            "TÜRK DİLİ VE EDEBİYATI", "MATEMATİK", "FİZİK", "KİMYA", "BİYOLOJİ", "TARİH", 
            "COĞRAFYA", "DİN KÜLTÜRÜ VE AHLAK BİLGİSİ", "İNGİLİZCE", "BEDEN EĞİTİMİ", 
            "ADABI MUAŞERET", "MESLEKİ GELİŞİM ATÖLYESİ", "PROJE TASARIMI VE UYGULAMALAR", 
            "KURAN-I KERİM (SEC)",
        ],
        '10': [
            "TÜRK DİLİ VE EDEBİYATI", "MATEMATİK", "FİZİK", "KİMYA", "BİYOLOJİ", "TARİH", 
            "COĞRAFYA", "DİN KÜLTÜRÜ VE AHLAK BİLGİSİ", "İNGİLİZCE", "BEDEN EĞİTİMİ", 
            "FELSEFE", "TEMEL DİNİ BİLGİLER", "ORTAK TÜRK TARİHİ", "REHBERLİK", "SPOR EĞİTİMİ",
        ],
        '11': [
            "TÜRK DİLİ VE EDEBİYATI 4", "TARİH", "DİN KÜLTÜRÜ VE AHLAK BİLGİSİ", "İNGİLİZCE", 
            "BEDEN EĞİTİMİ", "FELSEFE", "SAĞLIK BİLGİSİ VE TRAFİK KÜLTÜRÜ", 
            "İSLAM BİLİM TARİHİ", "REHBERLİK", "COĞRAFYA (SEC)", "MATEMATİK (SEC)", 
            "HZ.MUH.HAYATI (SEÇ1)",
        ],
        '12': [
            "TÜRK DİLİ VE EDEBİYATI", "T.C.İNKILAP TARİHİ", "DİN KÜLTÜRÜ VE AHLAK BİLGİSİ", 
            "İNGİLİZCE", "REHBERLİK",
        ]
    }

    ogretmenler_verisi = {
        "ABDULHAKİM KAYA": "MUHASEBE VE FİNANSMAN", "ABDULLAH DÖLEK": "MUHASEBE VE FİNANSMAN",
        "ABDURRAHMAN AŞAM": "ADALET", "ABDULSELAM ÇEÇAN": "BEDEN EĞİTİMİ", "ADNAN DİNÇ": "BEDEN EĞİTİMİ",
        "AHMET ARİ": "TARİH", "ALİ AKTUĞ": "MATEMATİK", "AYŞE DEMİRKOL": "ULAŞTIRMA HİZMETLERİ",
        "BAHAR IŞIK": "KİMYA", "BİLAL YILDIRIM": "MUHASEBE VE FİNANSMAN", "BÜLENT ÖZGÜR AYKAÇ": "İNGİLİZCE",
        "CİHAT BAŞHAN": "COĞRAFYA", "CÜNEYT DENİZ": "FİZİK", "DİNÇER DİNÇ": "TÜRK DİLİ VE EDEBİYATI",
        "EMİNE ÇAKMAKÇI": "TÜRK DİLİ VE EDEBİYATI", "EMRULLAH KURT": "ADALET", "ERKAN CUKAZ": "MUHASEBE VE FİNANSMAN",
        "FATİMA GÜMÜŞ": "MUHASEBE VE FİNANSMAN", "FATMA ATMACA": "DİN KÜLTÜRÜ", "FERHAT GÜNGÖR": "ULAŞTIRMA HİZMETLERİ",
        "FUAT DAĞ": "MUHASEBE VE FİNANSMAN", "GİZEMNUR ELÇİÇEK": "ULAŞTIRMA HİZMETLERİ", "GÖNÜL ELÇİ": "MATEMATİK",
        "GÜL ALKAN": "MATEMATİK", "GÜLAY AVCIDAĞDELEN": "EL SANATLARI TEKNOLOJİSİ", "HARUN HİLMİ AYAZ": "TÜRK DİLİ VE EDEBİYATI",
        "HAYRİYE AYDIN": "BÜRO YÖNETİMİ", "HİLAL ARAS": "İNGİLİZCE", "HÜSEYİN MAT": "MESLEKİ MATEMATİK",
        "İDRİS ERKUŞ": "PAZARLAMA VE PERAKENDE", "İSA TUGAY KARAKAYA": "İNGİLİZCE", "İSMAİL CİHAN": "DİN KÜLTÜRÜ",
        "İSMET ÖZPERÇİN": "FELSEFE GRUBU", "KEMAL ADAM": "TARİH", "LATİFE TÜMKAYA": "KİMYA",
        "LEYLA OĞUZSOY YILDIRIM": "EL SANATLARI TEKNOLOJİSİ", "MAHİR HAN": "FİZİK", "MEDİNE ÇOBANOĞLU": "ADALET",
        "MELEK ÖZTOP": "DİN KÜLTÜRÜ", "MELİKE YILMAZ": "İNGİLİZCE", "MURAT ARSLAN": "TÜRK DİLİ VE EDEBİYATI",
        "MUSA ECER": "PAZARLAMA VE PERAKENDE", "NEVAL ARAS CEYLAN": "BİYOLOJİ", "NURSEL ERKAN": "COĞRAFYA",
        "ORHAN GÜL": "MUHASEBE VE FİNANSMAN", "RABIA KOLCU": "DİN KÜLTÜRÜ", "SARA AKSEL": "ADALET",
        "SEDA ÇİFTÇİ": "TÜRK DİLİ VE EDEBİYATI", "SERDAL ARSLAN": "TÜRK DİLİ VE EDEBİYATI", "SEVDA ASLAN": "COĞRAFYA", "SEVGİ KART": "BÜRO YÖNETİMİ",
        "SEYFETTİN DEĞER": "MUHASEBE VE FİNANSMAN", "SEYRAN GÜNEY": "DİN KÜLTÜRÜ", "SONGÜL AKKUŞ": "PAZARLAMA VE PERAKENDE",
        "ŞEYHMUS GÜREL": "MUHASEBE VE FİNANSMAN", "ÜNAL ÖZEL": "TARİH", "YASEMİN GÖKTÜRK": "BİYOLOJİ",
        "YUNUS DAL": "TÜRK DİLİ VE EDEBİYATI", "ZEHRA KALKAN": "EL SANATLARI TEKNOLOJİSİ", "ZEYCAN CELALOĞLU": "MATEMATİK",
        "ZEYNEL VURAL": "TARİH", "ZİYNET ORHAN": "ADALET", "FATİME AKAR": "TÜRK DİLİ VE EDEBİYATI"
    }
    
    dersler_verisi = [
        ("ADABI MUAŞERET", "ADAB", 1, "FELSEFE GRUBU", 1), ("ADABI MUASERET VE PROTOKOL", "ADAP", 2, "ADALET", 0), ("ADLİ KATİPLİK", "ADKA", 3, "ADALET", 0),
        ("AFET LOJİSTİĞİ", "AFLO", 3, "ULAŞTIRMA HİZMETLERİ", 0),
        ("BANKACILIK", "BANK", 3, "MUHASEBE VE FİNANSMAN", 0), ("BEDEN EĞİTİMİ", "BDE", 2, "BEDEN EĞİTİMİ", 1), ("BİLG. KLAVYE KULLANIMI", "BKV", 2, "BİLG. KLAVYE", 0),
        ("BİLG.HIZLI KLVY. KUL.", "BKV", 2, "BİLG. H. KLAVYE", 0), ("BİLGİSAYARLI MUHASEBE (*)", "BİLM", 7, "MUHASEBE VE FİNANSMAN", 0),
        ("BİYOLOJİ", "BİO", 2, "BİYOLOJİ", 1), ("BÜRO HİZMETLERİ", "BÜHZ", 3, "BÜRO YÖNETİMİ", 0), ("BÜRO TEKNOLOJİLERİ", "BRTK", 4, "BÜRO YÖNETİMİ", 0),
        ("CAN SİGORTALARI VE BİREYSEL EM", "CSBE", 3, "PAZARLAMA VE PERAKENDE", 0), ("CEZA İNFAZ HUK.UYGULAMALARI", "CİHU", 3, "ADALET", 0),
        ("CEZA İNFAZ KUR. GÜVENLİĞİ", "CİKG", 3, "ADALET", 0), ("CEZA İNFAZ KUR. MÜD. YÖNTEM", "CİKM", 3, "ADALET", 0),
        ("CEZA MAHKEMESİ HUKUKU UYGULAMA", "CMHK", 3, "ADALET", 0), ("COĞRAFYA", "COG", 2, "COĞRAFYA", 1), ("COĞRAFYA (SEC)", "COG", 2, "COĞRAFYA", 1),
        ("CUM.BASS.KALEM HİZ", "CBKH", 5, "ADALET", 0), ("DENETİMLİ SERBESTLİK", "DNTM", 2, "ADALET", 0),
        ("DEPO PROGRAMI", "DEPR", 2, "ULAŞTIRMA HİZMETLERİ", 0), ("DEPO YÖNETİMİ", "DEYÖ", 4, "ULAŞTIRMA HİZMETLERİ", 0), ("DESEN TASARIMI", "DESA", 2, "EL SANATLARI TEKNOLOJİSİ", 0),
        ("DİJİTAL OFİS UYGULAMALARI", "DİOU", 2, "BÜRO YÖNETİMİ", 0), ("DİJİTAL TASARIM", "DİTA", 2, "EL SANATLARI TEKNOLOJİSİ", 0),
        ("DİKSİYON VE ETKİLİ İLETİŞİM", "DİKS", 4, "TÜRK DİLİ VE EDEBİYATI", 1), ("DİN KÜLTÜRÜ VE AHLAK BİLGİSİ", "DKAB", 2, "DİN KÜLTÜRÜ", 1),
        ("EKONOMİ", "EKO", 2, "MUHASEBE VE FİNANSMAN", 0), ("EMLAKÇILIK", "EMLK", 7, "PAZARLAMA VE PERAKENDE", 0),
        ("EV TEKSTİLİ ÜRETİMİ ATÖLYESİ", "ETÜA", 8, "EL SANATLARI TEKNOLOJİSİ", 0), ("EV TEKSTİLİ ÜRETİMİ ATÖLYESİ 11", "ETÜA", 11, "EL SANATLARI TEKNOLOJİSİ", 0),
        ("FELSEFE", "FEL", 2, "FELSEFE GRUBU", 1), ("FİNANSAL OKUR YAZARLIK", "FOY", 4, "MUHASEBE VE FİNANSMAN", 0), ("FİZİK", "FİZ", 2, "FİZİK", 1),
        ("GELENEKSEL ELSANATLARI", "GELS", 2, "EL SANATLARI TEKNOLOJİSİ", 0), ("GENEL MUH.", "GMUH", 7, "MUHASEBE VE FİNANSMAN", 0),
        ("GİRİŞİMCİLİK VE İŞLETME YÖNETİ", "GİRİ", 2, "MUHASEBE VE FİNANSMAN", 0), ("GÜMRÜK", "GÜM", 4, "ULAŞTIRMA HİZMETLERİ", 0), ("GÜMRÜK PROGRAMI", "GÜPR", 3, "ULAŞTIRMA HİZMETLERİ", 0),
        ("HAYAT DIŞI SİGORTALAR", "HDS", 4, "PAZARLAMA VE PERAKENDE", 0), ("HUKUK", "HKK", 2, "ADALET", 0), ("HUKUK DİLİ TERMİNOLOJİSİ", "HKDT", 5, "ADALET", 0),
        ("HUKUKİ DOSYALAMA VE EVRAK İŞLE", "HUD", 2, "ADALET", 0), ("HUKUKİ KLAVYE TEKNİKLERİ", "HUKL", 2, "ADALET", 0), ("HÜKÜMLÜ VE TUTUKLU PSİ.", "HÜTU", 5, "ADALET", 0),
        ("HZ.MUH.HAYATI (SEC2)", "HZM", 2, "DİN KÜLTÜRÜ", 1), ("HZ.MUH.HAYATI (SEÇ1)", "HZM", 1, "DİN KÜLTÜRÜ", 1),
        ("IDARE HKUKU UYGULAMALARI", "İHU", 2, "ADALET", 0), ("İSLAM BİLİM TARİHİ", "İSBT", 1, "TARİH", 1), ("İDARE HKUKU UYGULAMALARI", "İDHU", 2, "ADALET", 0),
        ("İLERİ OFİS UYGULAMALARI", "İOFU", 3, "BÜRO YÖNETİMİ", 0), ("İNGİLİZCE", "İNG", 4, "İNGİLİZCE", 1), ("İNGİLİZCE 2", "İNG2", 2, "İNGİLİZCE", 1), ("İNSAN KAYNAKLARI", "İNKA", 2, "BÜRO YÖNETİMİ", 0),
        ("İŞ VE SOSYAL GÜVENLİK HUKUKU", "İŞSG", 2, "MUHASEBE VE FİNANSMAN", 0), ("KALEM HİZMETLERİ", "KLHZ", 7, "ADALET", 0), ("KARGO VE KURYE", "KAKU", 3, "ULAŞTIRMA HİZMETLERİ", 0),
        ("KİMYA", "KİM", 2, "KİMYA", 1), ("KLAVYE TEKNİKLERİ 4", "KLTK", 4, "ADALET", 0), ("KLAVYE TEKN. BÜRO", "KLTK", 3, "BÜRO YÖNETİMİ", 0),
        ("KLAVYE TEKNİKLERİ 2", "KLTK", 2, "BÜRO YÖNETİMİ", 0), ("KOOPERATİFÇİLİK", "KPRT", 2, "MUHASEBE VE FİNANSMAN", 0), ("KURAN-I KERİM (SEC)", "KRN", 2, "DİN KÜLTÜRÜ", 1),
        ("LOJİSTİK BELGELER", "LOBE", 3, "ULAŞTIRMA HİZMETLERİ", 0), ("LOJİSTİK HESAPLAMALAR", "LOHE", 3, "ULAŞTIRMA HİZMETLERİ", 0),
        ("LOJİSTİK SATIN ALMA", "LOSA", 2, "ULAŞTIRMA HİZMETLERİ", 0), ("MAĞAZA ATMOSFERİ VE GÖRSELLİK", "MAĞA", 2, "PAZARLAMA VE PERAKANDE", 0),
        ("MALİYET MUHASEBESİ (SEC)", "MLY", 2, "MUHASEBE VE FİNANSMAN", 0), ("MATEMATİK", "MAT", 5, "MATEMATİK", 1), ("MATEMATİK (SEC)", "MAT", 2, "MATEMATİK", 1),
        ("MEDENİ HUKUK VE MEDENİ USUL", "MHMU", 4, "ADALET", 0), ("MES.İNGİLİZCE BÜRO", "M.İN", 2, "İNGİLİZCE", 1), ("MESLEKİ GELİŞİM ATÖLYESİ", "MGA", 2, "MESLEKİ GELİŞİM", 0),
        ("MESLEKİ MATEMATİK", "MEMA", 2, "MUHASEBE VE FİNANSMAN", 0), ("MESLEKİ YABANCI DİL", "M.İNG", 3, "İNGİLİZCE", 1), ("NAKIŞ TASARIMLARI", "NATA", 4, "EL SANATLARI TEKNOLOJİSİ", 0),
        ("NOTER VE AVUKAT KATİPLİĞİ", "NAK", 2, "ADALET", 0), ("NÖBET İŞLEMLERİ", "NÖB", 4, "ADALET", 0), ("OFİS UYGULAMALARI", "OFUY", 4, "OFİS", 0), ("OFİS UYGULAMALARI 2", "OFUY2", 2, "OFİS", 0),
        ("ORTAK TÜRK TARİHİ", "OTT", 2, "TARİH", 1), ("PAZARLAMA İLKELERİ", "PAİL", 2, "PAZARLAMA VE PERAKENDE", 0), ("PAZARLAMA MEVZUATI", "PAME", 2, "PAZARLAMA VE PERAKENDE", 0),
        ("PAZARLAMADA YENİ YAKLAŞIMLAR", "PAYY", 4, "PAZARLAMA VE PERAKENDE", 0), ("PERAKENDE MATEMATİĞİ", "PEMA", 3, "PAZARLAMA VE PERAKENDE", 0),
        ("PERAKENDE PAKET PROGRAMI", "PPP", 3, "PAZARLAMA VE PERAKENDE", 0), ("PERAKENDECİLİK", "PER", 3, "PAZARLAMA VE PERAKENDE", 0), ("PERSONEL HUKUKU", "PRHK", 3, "ADALET", 0),
        ("PROGRAMLAMA", "PROG", 3, "BİLİŞİM TEKNOLOJİLERİ", 0), ("PROJE TASARIMI VE UYGULAMALAR", "PROJE", 2, "BİLİŞİM TEKNOLOJİLERİ", 0),
        ("PROTOTİP ÜRÜNLER VE ORGANİZAS", "PÜOA", 4, "EL SANATLARI TEKNOLOJİSİ", 0), ("REHBERLİK", "REH", 1, "REHBERLİK", 0),
        ("RİSK VE HASAR YÖNETİMİ", "RHY", 3, "PAZARLAMA VE PERAKENDE", 0), ("SAĞLIK BİLGİSİ VE TRAFİK KÜLTÜRÜ", "SAĞ", 1, "BİYOLOJİ", 1),
        ("SATIŞ TEKNİKLERİ", "STEK", 4, "PAZARLAMA VE PERAKENDE", 0), ("SATIŞTA İLETİŞİM TEKNİKLERİ", "SAİT", 2, "PAZARLAMA VE PERAKENDE", 0),
        ("SİGORTA HUKUKU", "SİHU", 2, "MUHASEBE VE FİNANSMAN", 0), ("SİGORTA PAKET PROGRAMLARI", "SPP", 2, "PAZARLAMA VE PERAKENDE", 0),
        ("SOSYAL MEDYA", "SOME", 2, "ADALET", 0), ("SPOR EĞİTİMİ", "SPEĞ", 1, "BEDEN EĞİTİMİ", 1), ("SÜSLEME TEKNİKLERİ ATÖLYESİ", "STA", 3, "EL SANATLARI TEKNOLOJİSİ", 0),
        ("ŞİRKETLER MUH.", "ŞİRK", 2, "MUHASEBE VE FİNANSMAN", 0), ("TARİH", "TRH", 2, "TARİH", 1), ("T.C.İNKILAP TARİHİ", "İNK", 2, "TARİH", 1),
        ("TASARIM PROG", "TSR", 4, "BÜRO YÖNETİMİ", 0), ("TAŞIMA MODELLERİ", "TAMO", 5, "ULAŞTIRMA HİZMETLERİ", 0), ("TEMEL HUKUK", "TMHU", 2, "PAZARLAMA VE PERAKENDE", 0),
        ("TEMEL MUHASEBE", "TMUH", 5, "MUHASEBE VE FİNANSMAN", 0), ("TEMEL TEKNİKLER ATÖLYESİ", "TETA", 9, "EL SANATLARI TEKNOLOJİSİ", 0),
        ("TEMEL DİNİ BİLGİLER", "TDİN", 1, "DİN KÜLTÜRÜ", 1), ("TEMEL ULAŞTIRMA", "TULA", 5, "ULAŞTIRMA HİZMETLERİ", 0), ("TESLİM VE ÖDEME ŞEKİLLERİ", "TEÖŞ", 2, "ULAŞTIRMA HİZMETLERİ", 0),
        ("TÜKETİCİ DAVRANIŞLARI", "TÜDA", 3, "PAZARLAMA VE PERAKENDE", 0), ("TÜRK DİLİ VE EDEBİYATI", "TDE", 5, "TÜRK DİLİ VE EDEBİYATI", 1),
        ("TÜRK DİLİ VE EDEBİYATI 4", "TDE", 4, "TÜRK DİLİ VE EDEBİYATI", 1), ("ÜRÜN BİLGİSİ", "ÜRBİ", 4, "PAZARLAMA VE PERAKENDE", 0),
        ("VERGİ VE BEYANNAMELER", "VEBE", 2, "MUHASEBE VE FİNANSMAN", 0), ("WEB UYGULAMALARI", "WEB", 2, "BÜRO YÖNETİMİ", 0),
        ("YAZIŞMA VE DOSYALAMA", "YZŞM", 4, "BÜRO YÖNETİMİ", 0), ("YÜKSEK YARGI VE KALEM HİZ.", "YYKH", 2, "ADALET", 0),
    ]
    
    siniflar_verisi = [
        (10, "F ELS"), (9, "C BÜR"), (10, "E ULA"), (10, "D MUH"), (9, "E ULA"),
        (9, "D MUH"), (9, "F ELS"), (9, "B PAZ"), (10, "B PAZ"), (10, "C BUR"),
        (11, "B PAZ"), (10, "H ADA"), (9, "G ADA"), (11, "B ADA"), (12, "A ADA"),
        (11, "A ULA"), (11, "A MUH"), (12, "A PAZ"), (12, "A BÜR"), (12, "A MUH"),
        (10, "A ADA"), (9, "A ADA"), (11, "A ELS"), (11, "A PAZ"), (11, "A ADA"),
        (12, "B ADA"), (12, "A ULA"), (10, "G MUH"), (11, "A BÜR")
    ]

    try:
        print("\n📊 Öğretmenler ekleniyor...")
        for isim, brans in ogretmenler_verisi.items():
            ogretmen = Ogretmen(
                ogretmen_id=None,
                ad_soyad=isim, 
                brans=brans,
                musait_degil="",
                nobet_gunleri="",
                belletmen_mi=0,
                koordinatorluk_saatleri=""
            )
            database.add_teacher(ogretmen)
        print(f"✅ {len(ogretmenler_verisi)} öğretmen eklendi!")

        print("\n📚 Dersler ekleniyor...")
        for ad, kisaltma, saat, brans, kultur_dersi in dersler_verisi:
            ders = Ders(
                ders_id=None,
                ders_adi=ad, 
                kisaltma=kisaltma, 
                haftalik_saat=saat, 
                brans=brans, 
                kultur_dersi_mi=kultur_dersi,
                gereken_derslik_tipi=""
            )
            database.add_course(ders)
        print(f"✅ {len(dersler_verisi)} ders eklendi!")

        print("\n🏫 Sınıflar ekleniyor...")
        for seviye, sube in siniflar_verisi:
            sinif = Sinif(
                sinif_id=None,
                seviye=seviye, 
                sube=sube,
                kapali_saatler="",
                staj_gunleri="",
                ogrenci_sayisi=30
            )
            database.add_class(sinif)
        print(f"✅ {len(siniflar_verisi)} sınıf eklendi!")
        
        print("\n📖 Ortak ders şablonları ekleniyor...")
        all_courses_from_db = database.get_all_courses()
        course_name_to_id = {c.ders_adi: c.ders_id for c in all_courses_from_db}
        
        ortak_ders_sayisi = 0
        for seviye_str, ders_adlari in ortak_dersler_sablonu.items():
            seviye_int = int(seviye_str)
            for ders_adi in ders_adlari:
                ders_id = course_name_to_id.get(ders_adi)
                if ders_id:
                    database.add_common_course(seviye_int, ders_id)
                    ortak_ders_sayisi += 1
                else:
                    print(f"⚠️ UYARI: Ortak ders '{ders_adi}' veritabanında bulunamadı!")
        
        print(f"✅ {ortak_ders_sayisi} ortak ders ataması yapıldı!")
        print("\n🎉 Veritabanı başarıyla dolduruldu!")
        print(f"📂 Veritabanı: {db_path}")

    except Exception as e:
        import traceback
        traceback.print_exc()
        print(f"\n❌ Hata oluştu: {e}")

if __name__ == '__main__':
    populate()