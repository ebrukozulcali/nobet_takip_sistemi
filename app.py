from flask import Flask, render_template, request, redirect, url_for, session

app = Flask(__name__)
app.secret_key = "gizli_bir_anahtar"  # Oturum için gerekli


import pandas as pd
from flask import send_file
import io
from datetime import datetime, date
from flask import Flask, render_template, request, redirect, url_for, session
from datetime import datetime, date
import sqlite3
import json





import sqlite3

def ay_str_to_num(ay_ad):
    aylar = {
        "Ocak": 1, "Şubat": 2, "Mart": 3, "Nisan": 4,
        "Mayıs": 5, "Haziran": 6, "Temmuz": 7, "Ağustos": 8,
        "Eylül": 9, "Ekim": 10, "Kasım": 11, "Aralık": 12
    }
    return aylar.get(ay_ad, 1)

def tablo_olustur():
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS nobetler (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kullanici_adi TEXT,
            tarih TEXT,
            gorev TEXT,
            departman TEXT
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS duyurular (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            baslik TEXT NOT NULL,
            icerik TEXT NOT NULL,
            tarih DATE DEFAULT (DATE('now')),
            birim TEXT NOT NULL,
            guncellendi_mi INTEGER DEFAULT 0
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS izin_talepleri (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            hemsire_adi TEXT,
            baslangic_tarihi TEXT,
            bitis_tarihi TEXT,
            vardiya TEXT,
            durum TEXT DEFAULT 'Beklemede',
            yanitlayan TEXT,
            gonderim_tarihi TEXT,
            bildirim_goruldu INTEGER DEFAULT 0
        )
    """)

    conn.commit()
    conn.close()

@app.route("/excel-indir")
def excel_indir():
    import io
    import pandas as pd
    from flask import send_file, request, session
    import sqlite3

    secili_ay = request.args.get("ay", "Mart")  # ← burada düzeltme yaptık
    birim = session.get("birim", "")  # Başhemşire kendi birimi için

    ay_map = {
        "Ocak": "01", "Şubat": "02", "Mart": "03", "Nisan": "04", "Mayıs": "05",
        "Haziran": "06", "Temmuz": "07", "Ağustos": "08", "Eylül": "09",
        "Ekim": "10", "Kasım": "11", "Aralık": "12"
    }
    ay_num = ay_map.get(secili_ay, "03")  # varsayılan Mart

    # Veritabanından filtrelenmiş veri çek
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("""
        SELECT tarih, kullanici_adi, departman, gorev
        FROM nobetler
        WHERE strftime('%m', tarih) = ?
        AND departman = ?
        ORDER BY tarih ASC
    """, (ay_num, birim))
    veriler = cursor.fetchall()
    conn.close()

    # Listeyi Excel'e uygun hale getir
    liste = []
    for v in veriler:
        liste.append({
            "Tarih": v[0],
            "Ad Soyad": v[1].replace("-", " ").title(),
            "Departman": v[2],
            "Görev": v[3]
        })

    # Excel dosyasını oluştur
    df = pd.DataFrame(liste)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name="NobetListesi", index=False)
    output.seek(0)

    return send_file(
        output,
        download_name=f"nobet_listesi_{secili_ay}.xlsx",
        as_attachment=True,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

'''@app.route("/", methods=["GET", "POST"])
def home():
    hata = None
    if request.method == "POST":
        kullanici = request.form.get("fake_username")
        sifre = request.form.get("fake_password")

        if kullanici in kullanicilar and sifre == kullanicilar[kullanici]["sifre"]:
            session["isim"] = kullanici
            rol = kullanicilar[kullanici]["rol"]
            session["rol"] = rol  # ✅ EKLENDİ

            if rol == "bashemsire":
                return redirect(url_for("bashemsire_panel"))
            elif rol == "hemsire":
                return redirect(url_for("hemsire_panel"))
        else:
            hata = "Kullanıcı adı veya şifre hatalı!"
    return render_template("index.html", hata=hata, request=request)'''
@app.route("/", methods=["GET", "POST"])
def home():
    hata = None
    if request.method == "POST":
        kullanici = request.form.get("fake_username")
        sifre = request.form.get("fake_password")

        conn = sqlite3.connect("veritabani.db")
        cursor = conn.cursor()
        cursor.execute("SELECT sifre, rol, birim FROM kullanicilar WHERE isim = ?", (kullanici,))

        sonuc = cursor.fetchone()
        conn.close()


        if sonuc and sifre == sonuc[0]:
            session["isim"] = kullanici               # Veritabanındaki 'isim' sütunu (görselde gösterilebilir)
            session["kullanici_adi"] = kullanici      # Nöbet tablosundaki 'kullanici_adi' ile eşleşsin diye

            session["rol"] = sonuc[1]
            session["birim"] = sonuc[2]   # ✅ BU SATIRI EKLE
            if sonuc[1] == "başhemşire":
                return redirect(url_for("bashemsire_panel"))
            elif sonuc[1] == "hemşire":
                return redirect(url_for("hemsire_panel"))

        else:
            hata = "Kullanıcı adı veya şifre hatalı!"
    return render_template("index.html", hata=hata, request=request)



from datetime import date

from datetime import datetime, date

from datetime import date

@app.route("/bashemsire")
def bashemsire_panel():
    if "kullanici_adi" not in session or session.get("rol") != "başhemşire":
        return redirect(url_for("index"))

    kullanici_adi = session["kullanici_adi"]
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # Birimi al
    cursor.execute("SELECT birim FROM kullanicilar WHERE isim = ?", (kullanici_adi,))
    birim = cursor.fetchone()[0]

    # Bugün
    bugun = date.today().strftime("%Y-%m-%d")

    # ✅ Onay bekleyen nöbet değişim talepleri
    cursor.execute("""
        SELECT COUNT(*) FROM degisim_talepleri
        WHERE birim = ? AND hemse_onay = 'Kabul' AND bashemsire_onay = 'Yok'
    """, (birim,))
    bekleyen_degisim = cursor.fetchone()[0]

    # ✅ Bugünkü yeni gelen değişim talepleri
    cursor.execute("""
        SELECT COUNT(*) FROM degisim_talepleri
        WHERE birim = ? AND DATE(gonderim_tarihi) = ? AND hemse_onay = 'Kabul'
    """, (birim, bugun))
    bugunku_degisim = cursor.fetchone()[0]

    # ✅ GÜNCELLENEN: Bugünkü gelen izin talepleri → gönderim_tarihi kullanıldı
    cursor.execute("""
        SELECT COUNT(*) FROM izin_talepleri
        WHERE yanitlayan = ? AND DATE(gonderim_tarihi) = ?
    """, (kullanici_adi, bugun))
    bugunku_izin = cursor.fetchone()[0]

    # 🔔 Bildirim: Bekleyen izin talepleri
    cursor.execute("""
        SELECT COUNT(*) FROM izin_talepleri
        WHERE yanitlayan = ? AND (durum IS NULL OR durum = 'Beklemede')
    """, (session.get("isim"),))
    izin_bildirim = cursor.fetchone()[0]

    conn.close()

    return render_template(
        "bashemsire_panel.html",
        isim=session.get("isim"),
        bekleyen_degisim=bekleyen_degisim,
        bugunku_degisim=bugunku_degisim,
        izin_bildirim=izin_bildirim,
        bugunku_izin=bugunku_izin
    )

'''@app.route("/hemsire")
def hemsire_panel():
    kullanici = session.get("isim")
    bugun = datetime.now().date()

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    cursor.execute("""
        SELECT tarih, departman, gorev FROM nobetler
        WHERE kullanici_adi = ?
        ORDER BY date(tarih) ASC
    """, (kullanici,))
    tum_nobetler = cursor.fetchall()
    conn.close()

    en_yakin_nobet = None
    for tarih_str, departman, gorev in tum_nobetler:
        tarih = datetime.strptime(tarih_str, "%Y-%m-%d").date()
        if tarih >= bugun:
            en_yakin_nobet = (tarih, departman, gorev)
            break

    return render_template("hemsire_panel.html", isim=kullanici, nobet=en_yakin_nobet)'''


@app.route("/yeni-talep")
def yeni_talep():
    return render_template("yeni_talep.html")

@app.route("/gelen-talep")
def gelen_talep():
    return render_template("gelen_talep.html")

@app.route("/nobet-liste-secim")
def nobet_liste_secim():
    return redirect(url_for("bashemsire_panel"))

# ✅ Burayı sadece HTML sayfasına yönlendirme yapacak şekilde BIRAK
@app.route("/nobet-listesi")
def nobet_listesi_secim():
    return render_template("nobet_listesi_bashemsire.html")

'''@app.route("/nobet-liste-gorunum")
def nobet_liste_gorunum():
    secili_ay = request.args.get("month", "Ocak")

    tum_veri = {
        "Ocak": [
            {"tarih": "01.01.2025", "ad_soyad": "Fatma Yılmaz", "departman": "Yoğun Bakım", "gorev": "Gündüz"},
            {"tarih": "02.01.2025", "ad_soyad": "Ayşe Demir", "departman": "Servis", "gorev": "Gece"}
        ],
        "Şubat": [
            {"tarih": "01.02.2025", "ad_soyad": "Zeynep Arslan", "departman": "Ameliyathane", "gorev": "Gündüz"},
            {"tarih": "02.02.2025", "ad_soyad": "Elif Can", "departman": "Servis", "gorev": "Gece"}
        ]
    }

    aylar = list(tum_veri.keys())
    liste = tum_veri.get(secili_ay, [])

    return render_template("liste_gorunum_bashemsire.html", aylar=aylar, secili_ay=secili_ay, liste=liste)'''

@app.route("/nobet-liste-gorunum")
def nobet_liste_gorunum():
    secili_ay = request.args.get("month", "Ocak")
    birim = session.get("birim", "")  # 👈 başhemşirenin birimi

    # Ayı sayıya çevir (örnek: "Ocak" -> "01")
    ay_map = {
        "Ocak": "01", "Şubat": "02", "Mart": "03", "Nisan": "04", "Mayıs": "05",
        "Haziran": "06", "Temmuz": "07", "Ağustos": "08", "Eylül": "09",
        "Ekim": "10", "Kasım": "11", "Aralık": "12"
    }
    ay_num = ay_map.get(secili_ay, "01")

    # Veritabanından veri çek
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("""
        SELECT tarih, kullanici_adi, departman, gorev
        FROM nobetler
        WHERE strftime('%m', tarih) = ?
        AND departman = ?
        ORDER BY tarih ASC
    """, (ay_num, birim))
    veriler = cursor.fetchall()
    conn.close()

    # Şekillendir
    liste = []
    for v in veriler:
        liste.append({
            "tarih": v[0],
            "ad_soyad": v[1].replace("-", " ").title(),
            "departman": v[2],
            "gorev": v[3]
        })

    aylar = list(ay_map.keys())  # dropdown listesi için

    return render_template("liste_gorunum_bashemsire.html", aylar=aylar, secili_ay=secili_ay, liste=liste)


from flask import render_template, request, session
import sqlite3
from datetime import datetime
import calendar

@app.route("/nobet-takvim-gorunum")
def nobet_takvim_gorunum():
    secili_ay = request.args.get("month", "Haziran")
    birim = "servis"  # test için sabit; normalde: session.get("birim", "")

    ay_map = {
        "Ocak": "01", "Şubat": "02", "Mart": "03", "Nisan": "04", "Mayıs": "05",
        "Haziran": "06", "Temmuz": "07", "Ağustos": "08", "Eylül": "09",
        "Ekim": "10", "Kasım": "11", "Aralık": "12"
    }
    ay_num = ay_map.get(secili_ay, "06")  # varsayılan Haziran
    yil = "2025"
    like_pattern = f"{yil}-{ay_num}-%"

    # Veritabanından veriyi al
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("""
        SELECT tarih, kullanici_adi, gorev, departman
        FROM nobetler
        WHERE tarih LIKE ? AND departman = ?
        ORDER BY tarih ASC
    """, (like_pattern, birim))
    veriler = cursor.fetchall()
    conn.close()

    # Günleri grupla
    takvim_dict = {}
    for tarih, kullanici_adi, gorev, departman in veriler:
        if tarih not in takvim_dict:
            takvim_dict[tarih] = []
        saat_araligi = {
            "Gündüz": "08:00–16:00",
            "Gece": "00:00–08:00",
            "Akşam": "16:00–00:00"
        }.get(gorev, "–")
        takvim_dict[tarih].append({
            "ad_soyad": kullanici_adi.replace("-", " ").title(),
            "gorev": gorev,
            "saat": saat_araligi,
            "departman": departman
        })

    # Takvim kutuları oluştur
    ay_int = int(ay_num)
    days_in_month = calendar.monthrange(int(yil), ay_int)[1]
    first_day = datetime(int(yil), ay_int, 1).weekday()

    takvim_gunleri = [""] * first_day
    for day in range(1, days_in_month + 1):
        tarih_str = f"{yil}-{ay_num}-{day:02d}"
        takvim_gunleri.append(tarih_str)

    takvim = []
    for tarih in takvim_gunleri:
        if tarih == "":
            takvim.append({"tarih": "", "nobetciler": []})
        else:
            takvim.append({
                "tarih": tarih,
                "nobetciler": takvim_dict.get(tarih, [])
            })

    return render_template("takvim_gorunum_bashemsire.html",
                           secili_ay=secili_ay,
                           takvim=takvim)  # sonra bu


from datetime import datetime, timedelta

from flask import session, redirect, url_for, request, render_template
import sqlite3
from datetime import datetime, timedelta  # BU ÖNEMLİ

@app.route("/nobet-takvimi-hazirla", methods=["GET", "POST"])
def nobet_takvimi_hazirla():
    if "kullanici_adi" not in session or session.get("rol") != "başhemşire":
        return redirect(url_for("index"))

    if request.method == "POST":
        baslangic = request.form.get("baslangic_tarihi")
        bitis = request.form.get("bitis_tarihi")
        kac_kisi = request.form.get("kac_kisi")
        ustuste = request.form.get("ustuste_max")
        izin = request.form.get("nobet_arasi_izin")
        hafta_sonu = "hafta_sonu_ayri" in request.form
        print("Gelen veriler:", baslangic, bitis, kac_kisi, ustuste, izin, hafta_sonu)

    birim = session.get("birim", "")

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    cursor.execute("SELECT isim FROM kullanicilar WHERE rol='hemşire' AND birim=?", (birim,))
    hemsireler = [row[0] for row in cursor.fetchall()]
    cursor.execute("SELECT isim FROM kullanicilar WHERE rol='başhemşire' AND birim=?", (birim,))
    bashemsireler = [row[0] for row in cursor.fetchall()]

    cursor.execute("""
    SELECT hemsire_adi, baslangic_tarihi, bitis_tarihi
    FROM izin_talepleri
    WHERE durum = 'Onaylandı'
    """)
    izin_verileri = cursor.fetchall()

    izin_dict = {}
    for ad, bas, bit in izin_verileri:
        bas_date = datetime.strptime(bas, "%Y-%m-%d")
        bit_date = datetime.strptime(bit, "%Y-%m-%d")
        gunler = [(bas_date + timedelta(days=i)).strftime("%Y-%m-%d") for i in range((bit_date - bas_date).days + 1)]
        if ad not in izin_dict:
            izin_dict[ad] = []
        izin_dict[ad].extend(gunler)

    conn.close()

    return render_template("nobet_takvimi_hazirla.html",
                       hemsireler=hemsireler,
                       izinler=izin_dict,
                       bashemsireler=bashemsireler)


# ⬇️ JSON ile nöbetleri kaydeden yeni rota
@app.route("/nobet-kaydet", methods=["POST"])
def nobet_kaydet():
    from flask import request, session, redirect, url_for
    import sqlite3
    import json
    from datetime import datetime

    data_raw = request.form.get("nobetler", "[]")
    try:
        data = json.loads(data_raw)
    except Exception as e:
        return "Veri formatı hatalı", 400

    birim = session.get("birim", "")
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # 🔍 Silinecek ayı belirle
    if data:
        secili_ay = data[0]["tarih"][:7]  # örn: "2025-06"
    else:
        secili_ay = datetime.now().strftime("%Y-%m")

    # 🔥 Sadece bu ayın kayıtlarını sil
    cursor.execute("""
        DELETE FROM nobetler
        WHERE departman = ? AND strftime('%Y-%m', tarih) = ?
    """, (birim, secili_ay))

    try:
        for item in data:
            tarih = item.get("tarih", "").strip()
            isim = item.get("ad", "").strip().lower().replace(" ", "-")
            tip = item.get("tip", "").strip()

            if tarih and isim and tip:
                cursor.execute("""
                    INSERT INTO nobetler (tarih, kullanici_adi, gorev, departman)
                    VALUES (?, ?, ?, ?)
                """, (tarih, isim, tip, birim))

        conn.commit()
        nobet_bildirimi_ekle(birim)

    except Exception as e:
        return f"Hata oluştu: {e}", 500
    finally:
        conn.close()

    return redirect(url_for("nobet_takvimi_hazirla"))

@app.route("/nobet-listesi-hemsire")
def nobet_listesi_hemsire():
    return render_template("nobet_listesi_hemsire.html")

@app.route("/nobet_listesi")
def nobet_listesi():
    # Giriş yapan kişinin rolüne göre ayarla
    kullanici_rolu = session.get("rol")  # 'hemşire' ya da 'başhemşire'
    return render_template("nobet_listesi.html", rol=kullanici_rolu)

@app.route("/nobet-liste-gorunum-hemsire")
def nobet_liste_gorunum_hemsire():
    secili_ay = request.args.get("month", "Mart")
    sadece_kendi = request.args.get("kendi") == "1"
    kullanici = session.get("isim", "")

    import sqlite3
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    cursor.execute("""
        SELECT tarih, kullanici_adi, departman, gorev
        FROM nobetler
        WHERE strftime('%m', tarih) = ?
        ORDER BY tarih ASC
    """, (f"{ay_str_to_num(secili_ay):02d}",))  # '03' gibi

    veriler = cursor.fetchall()
    conn.close()

    liste = []
    for v in veriler:
        liste.append({
            "tarih": v[0],
            "ad_soyad": v[1].replace("-", " ").title(),  # görünüm için
            "departman": v[2],
            "gorev": v[3]
        })

    if sadece_kendi:
        liste = [k for k in liste if kullanici.replace("-", " ").lower() in k["ad_soyad"].lower()]

    return render_template("liste_gorunum_hemsire.html", secili_ay=secili_ay, liste=liste)




@app.route("/nobet-takvim-gorunum-hemsire")
def nobet_takvim_gorunum_hemsire():
    secili_ay = request.args.get("month", "Mart")
    kullanici = session.get("isim", "")

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("SELECT tarih, kullanici_adi, departman, gorev FROM nobetler")
    satirlar = cursor.fetchall()
    conn.close()

    # Ay isimlerini sayıya çevir
    ay_map = {
        "Ocak": "01", "Şubat": "02", "Mart": "03", "Nisan": "04", "Mayıs": "05",
        "Haziran": "06", "Temmuz": "07", "Ağustos": "08", "Eylül": "09",
        "Ekim": "10", "Kasım": "11", "Aralık": "12"
    }
    ay_numara = ay_map.get(secili_ay, "03")  # varsayılan Mart

    # Tarihlere göre grupla (sadece seçili ay)
    takvim_dict = {}
    for tarih, kullanici_adi, departman, gorev in satirlar:
        try:
            ay = tarih.split("-")[1]  # YYYY-MM-DD formatında ortadaki kısım
        except:
            continue

        if ay == ay_numara:
            if tarih not in takvim_dict:
                takvim_dict[tarih] = []
            takvim_dict[tarih].append({
                "ad_soyad": kullanici_adi.replace("-", " ").title(),
                "departman": departman,
                "gorev": gorev,
                "kullanici_adi": kullanici_adi
            })

    # Tarihe göre sırala
    takvim = [{"tarih": t, "nobetciler": nobetciler} for t, nobetciler in sorted(takvim_dict.items())]

    return render_template("takvim_gorunum_hemsire.html", takvim=takvim, secili_ay=secili_ay, isim=kullanici)



#VERİTABANI
import sqlite3

def tablo_olustur():
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # nöbetler tablosu
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS nobetler (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kullanici_adi TEXT,
            tarih TEXT,
            gorev TEXT,
            departman TEXT
        )
    """)

    # duyurular tablosu
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS duyurular (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            baslik TEXT NOT NULL,
            icerik TEXT NOT NULL,
            tarih DATE DEFAULT (DATE('now')),
            birim TEXT NOT NULL,
            guncellendi_mi INTEGER DEFAULT 0
        )
    """)

    # ✅ izin_talepleri tablosu (yeni ekle)
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS izin_talepleri (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        hemsire_adi TEXT,
        baslangic_tarihi TEXT,
        bitis_tarihi TEXT,
        vardiya TEXT,
        durum TEXT DEFAULT 'Beklemede',
        yanitlayan TEXT,
        gonderim_tarihi TEXT,                -- 🆕 EKLENDİ
        bildirim_goruldu INTEGER DEFAULT 0   -- 🆕 EKLENDİ
    )
""")


    conn.commit()
    conn.close()




@app.route("/hemsire") 
def hemsire_panel():
    kullanici = session.get("isim", "")
    bugun = date.today()

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # En yakın nöbeti çek
    cursor.execute("""
        SELECT tarih, departman, gorev 
        FROM nobetler 
        WHERE kullanici_adi = ? 
        ORDER BY tarih ASC
    """, (kullanici,))
    kayitlar = cursor.fetchall()

    # 🔔 Genel okunmamış bildirim sayısı
    cursor.execute("""
        SELECT COUNT(*) 
        FROM bildirimler 
        WHERE kullanici = ? AND durum = 'Okunmadı'
    """, (kullanici,))
    bildirim_sayisi = cursor.fetchone()[0]

    # 📄 Nöbet listesi bildirimi sayısı
    cursor.execute("""
        SELECT COUNT(*) 
        FROM bildirimler 
        WHERE kullanici = ? 
        AND mesaj LIKE '%nöbet listesi%' 
        AND durum = 'Okunmadı'
    """, (kullanici,))
    nobet_bildirim = cursor.fetchone()[0]

    # 📢 Duyuru bildirimi sayısı
    cursor.execute("""
        SELECT COUNT(*) 
        FROM bildirimler 
        WHERE kullanici = ? 
        AND mesaj LIKE '%duyuru%' 
        AND durum = 'Okunmadı'
    """, (kullanici,))
    duyuru_bildirim = cursor.fetchone()[0]

    # ✅ İzin bildirimi sayısı
    cursor.execute("""
        SELECT COUNT(*) FROM izin_talepleri
        WHERE hemsire_adi = ? AND durum IN ('Onaylandı', 'Reddedildi') AND bildirim_goruldu = 0
    """, (kullanici,))
    izin_bildirim = cursor.fetchone()[0]

    # ✅ Gönderici bildirimi (başhemşire onayladı ama hemşire henüz görmedi)
    cursor.execute("""
        SELECT COUNT(*) FROM degisim_talepleri
        WHERE gonderen_kullanici = ?
          AND hemse_onay != 'Beklemede'
          AND bashemsire_onay IS NOT NULL
          AND gonderen_bildirim_goruldu = 0
    """, (kullanici,))
    degisim_bildirim_gonderen = cursor.fetchone()[0]

    # ✅ Hedef hemşire bildirimi (yeni gelen talep henüz görülmediyse)
    cursor.execute("""
        SELECT COUNT(*) FROM degisim_talepleri
        WHERE alan_kullanici = ?
          AND hemse_onay = 'Beklemede'
          AND hedef_bildirim_goruldu = 0
    """, (kullanici,))
    degisim_bildirim_hedef = cursor.fetchone()[0]

    conn.close()

    # 🔍 En yakın nöbeti belirle
    en_yakin_nobet = None
    for tarih_str, departman, gorev in kayitlar:
        try:
            tarih = datetime.strptime(tarih_str, "%Y-%m-%d").date()
        except ValueError:
            continue

        if tarih >= bugun:
            en_yakin_nobet = {
                "tarih": tarih_str,
                "departman": departman,
                "gorev": gorev,
                "bugun_var": (tarih == bugun)
            }
            break

    return render_template("hemsire_panel.html", 
                           isim=kullanici, 
                           nobet=en_yakin_nobet,
                           bildirim_sayisi=bildirim_sayisi,
                           nobet_bildirim=nobet_bildirim,
                           duyuru_bildirim=duyuru_bildirim,
                           izin_bildirim=izin_bildirim,
                           degisim_bildirim_gonderen=degisim_bildirim_gonderen,
                           degisim_bildirim_hedef=degisim_bildirim_hedef)


@app.route("/hemsireler")
def hemsire_listele():
    if "kullanici_adi" not in session:
        return redirect(url_for("index"))

    birim = session.get("birim", "")

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("""
        SELECT isim FROM kullanicilar
        WHERE rol = 'hemşire' AND birim = ?
        ORDER BY isim ASC
    """, (birim,))
    hemsireler = [row[0] for row in cursor.fetchall()]
    conn.close()

    return render_template("hemsireler.html", hemsireler=hemsireler, birim=birim)




@app.template_filter("vardiya_saati")
def vardiya_saati(vardiya):
    saatler = {
        "08-16": "08:00–16:00 (Gündüz)",
        "16-00": "16:00–00:00 (Akşam)",
        "00-08": "00:00–08:00 (Gece)"
    }
    return saatler.get(vardiya, vardiya)





@app.route("/profilim")
def profilim():
    kullanici_adi = session.get("kullanici_adi")  # ✅ DÜZELTİLDİ
    if not kullanici_adi:
        return redirect("/")

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # Ad soyad ve departman bilgisini veritabanından çekiyoruz
    cursor.execute("SELECT isim, birim FROM kullanicilar WHERE isim = ?", (kullanici_adi,))

    sonuc = cursor.fetchone()

    if sonuc:
        ad_soyad, departman = sonuc
    else:
        ad_soyad, departman = "Bilinmiyor", "Bilinmiyor"

    # Bugünkü veya en yakın nöbet
    cursor.execute("""
        SELECT tarih, gorev FROM nobetler
        WHERE kullanici_adi = ? AND DATE(tarih) >= DATE('now')
        ORDER BY tarih ASC LIMIT 1
    """, (kullanici_adi,))
    yaklasan_nobet = cursor.fetchone()

    # Toplam nöbet sayısı
    cursor.execute("SELECT COUNT(*) FROM nobetler WHERE kullanici_adi = ?", (kullanici_adi,))
    toplam_nobet = cursor.fetchone()[0]

    # Geçmiş nöbetler
    cursor.execute("""
        SELECT tarih, gorev, departman FROM nobetler
        WHERE kullanici_adi = ? AND DATE(tarih) < DATE('now')
        ORDER BY tarih DESC
    """, (kullanici_adi,))
    gecmis_nobetler = cursor.fetchall()

    conn.close()

    return render_template("profilim.html",
                           isim=ad_soyad,
                           departman=departman,
                           yaklasan_nobet=yaklasan_nobet,
                           toplam_nobet=toplam_nobet,
                           gecmis_nobetler=gecmis_nobetler)


from flask import Flask, render_template, request, redirect, session, flash
from datetime import datetime, date
import sqlite3

#app = Flask(__name__)
#app.secret_key = "gizli"  # Flash için gerekli

'''@app.route("/izin-talep", methods=["GET", "POST"])
def izin_talep():
    #session["isim"] = "ayse-koc"  # Geçici olarak sabit isim

    #kullanici_adi = session.get("isim")
    kullanici = session.get("kullanici_adi")


    if not kullanici_adi:
        return redirect("/")

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()'''



from datetime import datetime, date

from datetime import datetime


@app.route("/izin-talep", methods=["GET", "POST"])
def izin_talep():
    kullanici_adi = session.get("kullanici_adi")
    if not kullanici_adi:
        return redirect("/")

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # Bildirimleri göründü olarak işaretle
    cursor.execute("""
        UPDATE izin_talepleri
        SET bildirim_goruldu = 1
        WHERE hemsire_adi = ? AND durum IN ('Onaylandı', 'Reddedildi') AND bildirim_goruldu = 0
    """, (kullanici_adi,))
    conn.commit()

    if request.method == "POST":
        baslangic = request.form.get("baslangic")
        bitis = request.form.get("bitis")
        izin_turu = request.form.get("izin_turu")  # yeni alan
        vardiya = request.form.get("vardiya") if izin_turu == "vardiya" else ""  # sadece vardiya seçildiyse al

        gonderim_tarihi = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        if not baslangic or not bitis or not izin_turu:
            flash("Lütfen tüm alanları doldurun.")
            return redirect("/izin-talep")

        if izin_turu == "vardiya" and not vardiya:
            flash("Vardiya seçmediniz.")
            return redirect("/izin-talep")

        cursor.execute("SELECT birim FROM kullanicilar WHERE isim = ?", (kullanici_adi,))
        birim_sonuc = cursor.fetchone()
        birim = birim_sonuc[0] if birim_sonuc else None

        cursor.execute("""
            SELECT isim FROM kullanicilar
            WHERE rol = 'başhemşire' AND birim = ?
        """, (birim,))
        yanitlayan_sonuc = cursor.fetchone()
        yanitlayan = yanitlayan_sonuc[0] if yanitlayan_sonuc else None

        cursor.execute("""
            INSERT INTO izin_talepleri 
            (hemsire_adi, baslangic_tarihi, bitis_tarihi, vardiya, durum, yanitlayan, bildirim_goruldu, gonderim_tarihi)
            VALUES (?, ?, ?, ?, 'Beklemede', ?, 1, ?)
        """, (kullanici_adi, baslangic, bitis, vardiya, yanitlayan, gonderim_tarihi))

        conn.commit()
        flash("İzin talebiniz gönderildi.")

    # Geçmiş izinleri çek
    cursor.execute("""
        SELECT baslangic_tarihi, bitis_tarihi, vardiya, durum
        FROM izin_talepleri
        WHERE hemsire_adi = ?
        ORDER BY strftime('%Y-%m-%d %H:%M:%S', gonderim_tarihi) DESC
    """, (kullanici_adi,))
    izinler = cursor.fetchall()

    conn.close()
    return render_template("izin_talep.html", gecmis_izinler=izinler, date=date)

@app.route("/gelen-izinler")
def gelen_izinler():
    kullanici_adi = session.get("kullanici_adi")

    if not kullanici_adi:
        return redirect("/")  # Giriş yapılmamışsa yönlendir

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    cursor.execute("""
    SELECT id, hemsire_adi, baslangic_tarihi, bitis_tarihi, vardiya, durum
    FROM izin_talepleri
    WHERE yanitlayan = ?
    ORDER BY baslangic_tarihi ASC
""", (kullanici_adi,))


    talepler = cursor.fetchall()
    conn.close()

    return render_template("gelen_izin_talepleri.html", talepler=talepler)

@app.route("/nobet-kontrol")
def nobet_kontrol():
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM nobetler ORDER BY tarih DESC")
    veri = cursor.fetchall()
    conn.close()
    return {"nobetler": veri}

@app.route("/izin-yanitla", methods=["POST"])
def izin_yanitla():
    izin_id = request.form.get("izin_id")
    yanit = request.form.get("yanit")  # 'onay' ya da 'red'
    kullanici_adi = session.get("kullanici_adi")  # 👈 Başhemşire kimse onu alıyoruz

    if not izin_id or not yanit or not kullanici_adi:
        flash("Talep yanıtlanamadı. Eksik bilgi.")
        return redirect("/gelen-izinler")

    yeni_durum = "Onaylandı" if yanit == "onay" else "Reddedildi"

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # 🔄 GÜNCELLENEN SORGU:
    cursor.execute("""
        UPDATE izin_talepleri
        SET durum = ?, yanitlayan = ?
        WHERE id = ?
    """, (yeni_durum, kullanici_adi, izin_id))

    conn.commit()
    conn.close()

    if yanit == "onay":
        flash("İzin talebi onaylandı ✅", "success")
    else:
        flash("İzin talebi reddedildi ❌", "danger")
        
    return redirect("/gelen-izinler")


@app.route('/bashemsire_duyurular', methods=['GET', 'POST'])
def bashemsire_duyurular():
    if 'kullanici_adi' not in session or session.get('rol') != 'başhemşire':
        return redirect('/')
    
    birim = session.get('birim')
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    duyuru_eklendi = False

    if request.method == 'POST':
        icerik = request.form['icerik']
        ekleyen = session.get("kullanici_adi")
        
        # 📢 Duyuruyu ekle
        cursor.execute("""
            INSERT INTO duyurular (baslik, icerik, birim, ekleyen) 
            VALUES (?, ?, ?, ?)
        """, ("📢", icerik, birim, ekleyen))
        
        conn.commit()

        # 🔔 Bildirimi aynı birimdeki tüm hemşirelere gönder
        duyuru_bildirimi_ekle(birim)

        duyuru_eklendi = True

    # 👀 Var olan duyuruları getir
    cursor.execute("""
        SELECT id, baslik, icerik, tarih, ekleyen, guncellendi_mi 
        FROM duyurular 
        WHERE birim = ? 
        ORDER BY tarih DESC
    """, (birim,))

    duyurular = cursor.fetchall()
    conn.close()

    return render_template("duyurular_bashemsire.html", 
                           duyurular=duyurular, 
                           duyuru_eklendi=duyuru_eklendi)

#@app.route("/bashemsire")
#def bashemsire_panel():
    #return render_template("bashemsire_panel.html", isim=session.get("isim"))

@app.route('/duyuru_guncelle/<int:duyuru_id>', methods=['GET', 'POST'])
def duyuru_guncelle(duyuru_id):
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    if request.method == 'POST':
        yeni_icerik = request.form['icerik']
        cursor.execute("UPDATE duyurular SET icerik = ?, guncellendi_mi = 1 WHERE id = ?", (yeni_icerik, duyuru_id))
        conn.commit()
        conn.close()
        return redirect('/bashemsire_duyurular')

    cursor.execute("SELECT * FROM duyurular WHERE id = ?", (duyuru_id,))
    duyuru = cursor.fetchone()
    conn.close()

    if not duyuru:
        return "Duyuru bulunamadı", 404

    return render_template("duyuru_guncelle.html", duyuru=duyuru)

@app.route('/duyuru_sil/<int:duyuru_id>', methods=['POST'])
def duyuru_sil(duyuru_id):
    if 'kullanici_adi' not in session or session.get('rol') != 'başhemşire':
        return redirect('/')

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # Sadece kendi eklediği duyuruyu silebilir
    cursor.execute("DELETE FROM duyurular WHERE id = ? AND ekleyen = ?", (duyuru_id, session.get("kullanici_adi")))
    
    conn.commit()
    conn.close()

    return redirect("/bashemsire_duyurular")

@app.route('/duyurular_hemsire')
def duyurular_hemsire():
    # Kullanıcı giriş kontrolü
    if 'kullanici_adi' not in session or session.get('rol') != 'hemşire':
        return redirect('/')

    birim = session.get('birim')  # Hemşirenin birimini alıyoruz

    conn = sqlite3.connect('veritabani.db')
    cursor = conn.cursor()

    # Sadece hemşirenin birimindeki duyuruları çek
    cursor.execute("""
        SELECT id, baslik, icerik, tarih, ekleyen, guncellendi_mi 
        FROM duyurular 
        WHERE birim = ? 
        ORDER BY tarih DESC
    """, (birim,))
    duyurular = cursor.fetchall()
    conn.close()

    return render_template('duyurular_hemsire.html', duyurular=duyurular)


#hemşire için değişim talebi gönderme 
# hemşire için değişim talebi gönderme 
@app.route("/degisim_talebi", methods=["GET", "POST"])
def degisim_talebi():
    if "kullanici_adi" not in session:
        return redirect(url_for("index"))

    kullanici_adi = session["kullanici_adi"]

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # Kullanıcının birimini bul
    cursor.execute("SELECT birim FROM kullanicilar WHERE isim = ?", (kullanici_adi,))
    birim = cursor.fetchone()[0]

    # ✅ Eğer sayfa GET olarak açıldıysa, gönderici bildirimi okundu kabul edilir
    cursor.execute("""
        UPDATE degisim_talepleri
        SET gonderen_bildirim_goruldu = 1
        WHERE gonderen_kullanici = ?
          AND hemse_onay != 'Beklemede'
          AND bashemsire_onay IS NOT NULL
          AND gonderen_bildirim_goruldu = 0
    """, (kullanici_adi,))
    conn.commit()

    if request.method == "POST":
        alan_kullanici = request.form["alan_kullanici"]
        eski_tarih = request.form["eski_tarih"]
        yeni_tarih = request.form["yeni_tarih"]
        gonderim_tarihi = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # 🆕 hedef_bildirim_goruldu = 0 olarak ayarla
        cursor.execute("""
            INSERT INTO degisim_talepleri 
            (gonderen_kullanici, alan_kullanici, eski_tarih, yeni_tarih, birim, gonderim_tarihi, hedef_bildirim_goruldu, gonderen_bildirim_goruldu)
            VALUES (?, ?, ?, ?, ?, ?, 0, 1)
        """, (kullanici_adi, alan_kullanici, eski_tarih, yeni_tarih, birim, gonderim_tarihi))

        conn.commit()
        return redirect(url_for("degisim_talebi", talep_gonderildi=1))

    # Daha önce gönderdiği talepleri al
    talep_gonderildi = request.args.get("talep_gonderildi")

    cursor.execute("SELECT isim FROM kullanicilar WHERE birim = ? AND isim != ?", (birim, kullanici_adi))
    diger_hemsireler = cursor.fetchall()

    cursor.execute("""
        SELECT alan_kullanici, eski_tarih, yeni_tarih, hemse_onay, bashemsire_onay, gonderim_tarihi
        FROM degisim_talepleri
        WHERE gonderen_kullanici = ?
        ORDER BY id DESC
    """, (kullanici_adi,))
    gonderilen_talepler = cursor.fetchall()

    conn.close()

    return render_template("degisim_talebi_hemsire.html", 
                           diger_hemsireler=diger_hemsireler, 
                           birim=birim,
                           gonderilen_talepler=gonderilen_talepler,
                           talep_gonderildi=talep_gonderildi)



#hemşire için gelen değişim talepleri
@app.route("/gelen_talepler", methods=["GET"])
def gelen_talepler():
    if "kullanici_adi" not in session:
        return redirect(url_for("index"))

    kullanici_adi = session["kullanici_adi"]
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # ✅ Yeni gelen bildirimleri okundu olarak işaretle
    cursor.execute("""
    UPDATE degisim_talepleri
    SET hedef_bildirim_goruldu = 1
    WHERE alan_kullanici = ? AND bashemsire_onay IN ('Onaylandı', 'Reddedildi') AND hedef_bildirim_goruldu = 0
""", (kullanici_adi,))

    conn.commit()

    # 📨 Bekleyen talepler (henüz yanıt verilmemiş)
    cursor.execute("""
        SELECT id, gonderen_kullanici, eski_tarih, yeni_tarih, birim, hemse_onay, bashemsire_onay, gonderim_tarihi
        FROM degisim_talepleri
        WHERE alan_kullanici = ? AND hemse_onay = 'Beklemede'
        ORDER BY id DESC
    """, (kullanici_adi,))
    gelen_talepler = cursor.fetchall()

    # 📜 Geçmiş talepler (cevaplanmış)
    cursor.execute("""
        SELECT gonderen_kullanici, eski_tarih, yeni_tarih, birim, hemse_onay, bashemsire_onay, gonderim_tarihi
        FROM degisim_talepleri
        WHERE alan_kullanici = ? AND hemse_onay != 'Beklemede'
        ORDER BY id DESC
    """, (kullanici_adi,))
    gecmis_talepler = cursor.fetchall()

    conn.close()

    return render_template(
        "gelen_degisim_hemsire.html",
        gelen_talepler=gelen_talepler,
        gecmis_talepler=gecmis_talepler
    )


from flask import flash

@app.route("/talep_onayla", methods=["POST"])
def talep_onayla():
    talep_id = request.form.get("talep_id")
    aksiyon = request.form.get("aksiyon")  # "Kabul" veya "Red"
    kullanici_adi = session.get("kullanici_adi")

    if not talep_id or not aksiyon:
        flash("Eksik bilgi gönderildi.", "danger")
        return redirect("/gelen_talepler")

    # Onay bilgisini güncelle
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("""
    UPDATE degisim_talepleri
    SET hemse_onay = ?
    WHERE id = ?
""", (aksiyon, talep_id))

    # Gönderen kişiyi bul ve ona bildirim ekle
    cursor.execute("SELECT gonderen_kullanici FROM degisim_talepleri WHERE id = ?", (talep_id,))
    sonuc = cursor.fetchone()
    if sonuc:
        gonderen = sonuc[0]
        mesaj = f"Nöbet değişim talebiniz hemşire tarafından '{aksiyon}' edildi."
        cursor.execute("""
            INSERT INTO bildirimler (kullanici, mesaj, durum)
            VALUES (?, ?, 'Okunmadı')
        """, (gonderen, mesaj))

    conn.commit()
    conn.close()

    flash(f"Talep başarıyla {aksiyon.lower()} edildi.", "success" if aksiyon == "Kabul" else "danger")
    return redirect("/gelen_talepler")


@app.route("/degisim_onayla", methods=["GET", "POST"])
def degisim_onayla_bashemsire():
    if request.method == "GET":
        return redirect(url_for("gelen_talepler"))

    if "kullanici_adi" not in session or session.get("rol") != "başhemşire":
        return redirect(url_for("index"))

    talep_id = request.form.get("talep_id")
    aksiyon = request.form.get("aksiyon")  # 'Kabul' veya 'Red'

    if not talep_id or not aksiyon:
        return "Eksik veri gönderildi.", 400

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # 🧠 GÜNCELLENDİ: Tüm gerekli bilgileri alıyoruz
    cursor.execute("""
        SELECT gonderen_kullanici, alan_kullanici, eski_tarih, yeni_tarih, birim, hemse_onay, degisim_yansitildi
        FROM degisim_talepleri
        WHERE id = ?
    """, (talep_id,))
    talep = cursor.fetchone()

    if not talep:
        conn.close()
        return "Talep bulunamadı.", 404

    gonderen, alan, eski_tarih, yeni_tarih, birim, hemse_onay, yansitildi = talep

    # 🔁 Başhemşire onayı ver
    cursor.execute("""
        UPDATE degisim_talepleri
        SET bashemsire_onay = ?, hemsire_bildirim_goruldu = 0, gonderen_bildirim_goruldu = 0
        WHERE id = ?
    """, (aksiyon, talep_id))

    # ✅ Eklenen kısım: Eğer her iki taraf da kabul ettiyse ve henüz yansıtılmadıysa → nöbetleri değiştir
    if aksiyon == "Kabul" and hemse_onay == "Kabul" and yansitildi == 0:
        # gonderen → eski_tarih nöbetini alan'a ver
        cursor.execute("""
            UPDATE nobetler
            SET kullanici_adi = ?
            WHERE kullanici_adi = ? AND tarih = ? AND departman = ?
        """, (alan, gonderen, eski_tarih, birim))

        # alan → yeni_tarih nöbetini gonderen'e ver
        cursor.execute("""
            UPDATE nobetler
            SET kullanici_adi = ?
            WHERE kullanici_adi = ? AND tarih = ? AND departman = ?
        """, (gonderen, alan, yeni_tarih, birim))

        # ✅ Bir daha yapılmaması için işaretle
        cursor.execute("""
            UPDATE degisim_talepleri
            SET degisim_yansitildi = 1
            WHERE id = ?
        """, (talep_id,))

    # 🔔 Bildirim ekle
    mesaj = f"Nöbet değişim talebiniz başhemşire tarafından '{aksiyon}' edildi."
    for kullanici in [gonderen, alan]:
        cursor.execute("""
            INSERT INTO bildirimler (kullanici, mesaj, durum)
            VALUES (?, ?, 'Okunmadı')
        """, (kullanici, mesaj))

    conn.commit()
    conn.close()

    return redirect(url_for("gelen_degisim_bashemsire"))



#bashemsire için gelen nöbet değişim talepleri
@app.route("/gelen-degisim-bashemsire")
def gelen_degisim_bashemsire():
    if "kullanici_adi" not in session or session.get("rol") != "başhemşire":
        return redirect(url_for("index"))

    kullanici_adi = session["kullanici_adi"]

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # Başhemşirenin birimini bul
    cursor.execute("SELECT birim FROM kullanicilar WHERE isim = ?", (kullanici_adi,))
    birim = cursor.fetchone()[0]

    # ✅ Bekleyen talepler (hemşire kabul etti ama başhemşire henüz yanıtlamadı)
    cursor.execute("""
        SELECT id, gonderen_kullanici, eski_tarih, yeni_tarih, birim, hemse_onay, bashemsire_onay, gonderim_tarihi, alan_kullanici
        FROM degisim_talepleri
        WHERE birim = ? AND hemse_onay = 'Kabul' AND bashemsire_onay = 'Yok'
        ORDER BY gonderim_tarihi DESC
    """, (birim,))
    gelen_talepler = cursor.fetchall()

    # ✅ Geçmiş talepler (başhemşire tarafından yanıtlanmış)
    cursor.execute("""
        SELECT id, gonderen_kullanici, eski_tarih, yeni_tarih, birim, hemse_onay, bashemsire_onay, gonderim_tarihi, alan_kullanici
        FROM degisim_talepleri
        WHERE birim = ? AND bashemsire_onay != 'Yok'
        ORDER BY gonderim_tarihi DESC
    """, (birim,))
    gecmis_talepler = cursor.fetchall()

    conn.close()

    return render_template("gelen_degisim_bashemsire.html",
                           gelen_talepler=gelen_talepler,
                           gecmis_talepler=gecmis_talepler)

@app.route("/bildirim_kontrol", methods=["POST"])
def bildirim_kontrol():
    talep_id = request.form.get("talep_id")

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("UPDATE degisim_talepleri SET bildirim_okundu = 1 WHERE id = ?", (talep_id,))
    conn.commit()
    conn.close()

    return "ok", 200


@app.route('/degisim-talep-gonder', methods=['GET', 'POST'])
def degisim_talep_gonder():
    if "kullanici_adi" not in session or session.get("rol") != "hemşire":
        return redirect(url_for("index"))

    kullanici_adi = session["kullanici_adi"]
    talep_gonderildi = False

    conn = sqlite3.connect('veritabani.db')
    cursor = conn.cursor()

    # Giriş yapan hemşirenin birimini al
    cursor.execute("SELECT birim FROM kullanicilar WHERE isim = ?", (kullanici_adi,))
    birim_row = cursor.fetchone()
    birim = birim_row[0] if birim_row else ""

    # Aynı birimdeki diğer hemşireleri getir
    cursor.execute("SELECT isim FROM kullanicilar WHERE birim = ? AND rol = 'hemşire' AND isim != ?", (birim, kullanici_adi))
    diger_hemsireler = cursor.fetchall()

    if request.method == 'POST':
        eski_tarih = request.form.get('eski_tarih')
        yeni_tarih = request.form.get('yeni_tarih')
        alan_kullanici = request.form.get('alan_kullanici')

        cursor.execute("""
            INSERT INTO degisim_talepleri 
            (gonderen_kullanici, alan_kullanici, eski_tarih, yeni_tarih, birim)
            VALUES (?, ?, ?, ?, ?)
        """, (kullanici_adi, alan_kullanici, eski_tarih, yeni_tarih, birim))

        conn.commit()
        talep_gonderildi = True

    # Gönderilen talepleri getir
    cursor.execute("""
        SELECT alan_kullanici, eski_tarih, yeni_tarih, hemse_onay, bashemsire_onay, birim, gonderim_tarihi
        FROM degisim_talepleri
        WHERE gonderen_kullanici = ?
        ORDER BY gonderim_tarihi DESC
    """, (kullanici_adi,))
    gonderilen_talepler = cursor.fetchall()

    conn.close()

    return render_template('degisim_talep_gonder.html',
                           diger_hemsireler=diger_hemsireler,
                           gonderilen_talepler=gonderilen_talepler,
                           birim=birim,
                           talep_gonderildi=talep_gonderildi)

import sqlite3

def nobet_bildirimi_ekle(birim):
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # Hedef: o birimdeki tüm hemşirelerin kullanıcı adlarını almak
    cursor.execute("SELECT isim FROM kullanicilar WHERE rol='hemşire' AND birim=?", (birim,))
    hemsireler = cursor.fetchall()

    for h in hemsireler:
        kullanici = h[0]
        mesaj = "Yeni nöbet listesi yayınlandı."
        cursor.execute("INSERT INTO bildirimler (kullanici, mesaj, durum) VALUES (?, ?, 'Okunmadı')", (kullanici, mesaj))

    conn.commit()
    conn.close()


from flask import jsonify

@app.route("/nobet_bildirim_sayisi/<kullanici_adi>")
def nobet_bildirim_sayisi(kullanici_adi):
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    cursor.execute("""
        SELECT COUNT(*) FROM bildirimler 
        WHERE kullanici = ? 
        AND mesaj LIKE '%nöbet listesi%' 
        AND durum = 'Okunmadı'
    """, (kullanici_adi,))
    
    sayi = cursor.fetchone()[0]
    conn.close()

    return jsonify({"sayi": sayi})


@app.route("/nobet_bildirimi_okundu")
def nobet_bildirimi_okundu():
    kullanici = session.get("isim", "")

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    cursor.execute("""
        UPDATE bildirimler 
        SET durum = 'Okundu' 
        WHERE kullanici = ? AND mesaj LIKE '%nöbet listesi%'
    """, (kullanici,))

    conn.commit()
    conn.close()

    return redirect(url_for("nobet_listesi_hemsire"))


#hemsireler için 

def duyuru_bildirimi_ekle(birim):
    print("🔔 Fonksiyon çalıştı! (duyuru_bildirimi_ekle)")

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("SELECT isim FROM kullanicilar WHERE rol='hemşire' AND birim=?", (birim,))
    hemsireler = cursor.fetchall()

    print(f"👥 Hedef hemşire sayısı: {len(hemsireler)}")  # 👈 bunu da yaz

    for h in hemsireler:
        print(f"➕ Bildirim eklendi: {h[0]}")
        cursor.execute("""
            INSERT INTO bildirimler (kullanici, mesaj, durum)
            VALUES (?, ?, 'Okunmadı')
        """, (h[0], "Yeni duyuru yayınlandı."))

    conn.commit()
    conn.close()


@app.route("/duyuru_bildirimi_okundu")
def duyuru_bildirimi_okundu():
    kullanici = session.get("isim", "")
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # Tüm 'duyuru' mesajlarını okundu olarak işaretle
    cursor.execute("""
        UPDATE bildirimler 
        SET durum = 'Okundu' 
        WHERE kullanici = ? 
        AND mesaj LIKE '%duyuru%'
    """, (kullanici,))

    conn.commit()
    conn.close()

    # 👉 Yönlendirme tam senin duyurular sayfana:
    return redirect(url_for("duyurular_hemsire"))


@app.route("/excel-indir-takvim")
def excel_indir_takvim():
    import io
    import pandas as pd
    import sqlite3
    from datetime import datetime
    import calendar
    from flask import request, session, send_file

    secili_ay = request.args.get("ay", "Mart")
    birim = session.get("birim", "")

    ay_map = {
        "Ocak": "01", "Şubat": "02", "Mart": "03", "Nisan": "04", "Mayıs": "05",
        "Haziran": "06", "Temmuz": "07", "Ağustos": "08", "Eylül": "09",
        "Ekim": "10", "Kasım": "11", "Aralık": "12"
    }
    ay_num = ay_map.get(secili_ay, "03")

    vardiya_saatleri = {
        "Gündüz": "08:00–16:00",
        "Gece": "00:00–08:00",
        "Akşam": "16:00–00:00"
    }

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("""
        SELECT tarih, kullanici_adi, departman, gorev
        FROM nobetler
        WHERE strftime('%m', tarih) = ?
        AND departman = ?
        ORDER BY tarih ASC
    """, (ay_num, birim))
    veriler = cursor.fetchall()
    conn.close()

    liste = []
    for v in veriler:
        tarih = v[0]
        gun = calendar.day_name[datetime.strptime(tarih, "%Y-%m-%d").weekday()]
        gun_tr = {
            "Monday": "Pzt", "Tuesday": "Sal", "Wednesday": "Çar", "Thursday": "Per",
            "Friday": "Cum", "Saturday": "Cmt", "Sunday": "Paz"
        }[gun]
        tarih_label = f"{tarih} ({gun_tr})"

        isim = v[1].replace("-", " ").title()
        departman = v[2]
        gorev = v[3]
        saat = vardiya_saatleri.get(gorev, "")

        liste.append({
            "Tarih": tarih_label,
            "Ad Soyad": isim,
            "Departman": departman,
            "Görev": gorev,
            "Saat": saat
        })

    df = pd.DataFrame(liste)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name="Nobet Takvim", index=False)
    output.seek(0)

    return send_file(
        output,
        download_name=f"nobet_takvim_{secili_ay}.xlsx",
        as_attachment=True,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )



@app.route("/excel-indir-bashemsire")
def excel_indir_bashemsire():
    import io
    import pandas as pd
    import sqlite3
    from datetime import datetime
    import calendar
    from flask import request, session, send_file

    # Yalnızca başhemşire erişebilsin (isteğe bağlı)
    print("ROL:", session.get("rol"))

    if session.get("rol", "").lower() not in ["bashemsire", "başhemşire"]:
        return "Yetkisiz erişim", 403


    secili_ay = request.args.get("ay", "Mart")

    ay_map = {
        "Ocak": "01", "Şubat": "02", "Mart": "03", "Nisan": "04", "Mayıs": "05",
        "Haziran": "06", "Temmuz": "07", "Ağustos": "08", "Eylül": "09",
        "Ekim": "10", "Kasım": "11", "Aralık": "12"
    }
    ay_num = ay_map.get(secili_ay, "03")

    vardiya_saatleri = {
        "Gündüz": "08:00–16:00",
        "Gece": "00:00–08:00",
        "Akşam": "16:00–00:00"
    }

    # Tüm departmanlardan veri çek
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("""
        SELECT tarih, kullanici_adi, departman, gorev
        FROM nobetler
        WHERE strftime('%m', tarih) = ?
        ORDER BY tarih ASC
    """, (ay_num,))
    veriler = cursor.fetchall()
    conn.close()

    liste = []
    for v in veriler:
        tarih = v[0]
        gun = calendar.day_name[datetime.strptime(tarih, "%Y-%m-%d").weekday()]
        gun_tr = {
            "Monday": "Pzt", "Tuesday": "Sal", "Wednesday": "Çar", "Thursday": "Per",
            "Friday": "Cum", "Saturday": "Cmt", "Sunday": "Paz"
        }[gun]
        tarih_label = f"{tarih} ({gun_tr})"

        isim = v[1].replace("-", " ").title()
        departman = v[2]
        gorev = v[3]
        saat = vardiya_saatleri.get(gorev, "")

        liste.append({
            "Tarih": tarih_label,
            "Ad Soyad": isim,
            "Departman": departman,
            "Görev": gorev,
            "Saat": saat
        })

    df = pd.DataFrame(liste)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name="Nöbet Listesi", index=False)
    output.seek(0)

    return send_file(
        output,
        download_name=f"nobet_bashemsire_{secili_ay}.xlsx",
        as_attachment=True,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


from flask import jsonify

@app.route("/hemsire-istatistik/<isim>")
def hemsire_istatistik_ajax(isim):
    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()

    # Toplam nöbet
    cursor.execute("SELECT COUNT(*) FROM nobetler WHERE kullanici_adi = ?", (isim,))
    toplam_nobet = cursor.fetchone()[0]

    # Vardiya türleri
    cursor.execute("SELECT gorev FROM nobetler WHERE kullanici_adi = ?", (isim,))
    vardiyalar = [v[0] for v in cursor.fetchall()]
    gunduz = vardiyalar.count("Gündüz")
    gece = vardiyalar.count("Gece")
    aksam = vardiyalar.count("Akşam")

    # İzin sayısı
    cursor.execute("SELECT COUNT(*) FROM izin_talepleri WHERE hemsire_adi = ?", (isim,))
    izin = cursor.fetchone()[0]

    # Değişim sayısı
    cursor.execute("SELECT COUNT(*) FROM degisim_talepleri WHERE gonderen_kullanici = ?", (isim,))
    degisim = cursor.fetchone()[0]

    conn.close()

    return jsonify({
        "isim": isim.replace("-", " ").title(),
        "toplam_nobet": toplam_nobet,
        "gunduz": gunduz,
        "gece": gece,
        "aksam": aksam,
        "izin": izin,
        "degisim": degisim
    })



from flask import request, redirect, url_for
import sqlite3

@app.route('/hemsire-ekle', methods=['POST'])
def hemsire_ekle():
    kullanici_adi = request.form['kullanici_adi'].strip().lower().replace(" ", "-")
    sifre = request.form['sifre']
    birim = request.form['birim'].strip().lower()

    conn = sqlite3.connect('veritabani.db')
    cursor = conn.cursor()

    # Zaten varsa ekleme
    cursor.execute("SELECT * FROM kullanicilar WHERE isim = ?", (kullanici_adi,))
    if cursor.fetchone():
        conn.close()
        return "❌ Bu kullanıcı adı zaten mevcut.", 400

    # Yeni hemşire ekle
    cursor.execute("""
        INSERT INTO kullanicilar (isim, sifre, rol, birim)
        VALUES (?, ?, 'hemşire', ?)
    """, (kullanici_adi, sifre, birim))

    conn.commit()
    conn.close()

    return redirect(url_for('hemsire_listele'))

@app.route("/hemsire-sil", methods=["POST"])
def hemsire_sil():
    if "kullanici_adi" not in session:
        return redirect(url_for("index"))

    isim = request.form.get("isim")
    birim = session.get("birim")

    conn = sqlite3.connect("veritabani.db")
    cursor = conn.cursor()
    cursor.execute("DELETE FROM kullanicilar WHERE isim = ? AND birim = ?", (isim, birim))
    conn.commit()
    conn.close()

    return redirect(url_for("hemsire_listele"))


if __name__ == "__main__":
    tablo_olustur()
    app.run(debug=True)


