import sqlite3
from datetime import datetime, timedelta

conn = sqlite3.connect("veritabani.db")
cursor = conn.cursor()

# 🧹 Eski tabloları sil
cursor.execute("DROP TABLE IF EXISTS izin_talepleri")
cursor.execute("DROP TABLE IF EXISTS duyurular")
cursor.execute("DROP TABLE IF EXISTS nobetler")
cursor.execute("DROP TABLE IF EXISTS degisim_talepleri")
cursor.execute("DROP TABLE IF EXISTS bildirimler")

# ✅ izin_talepleri tablosu
cursor.execute("""
CREATE TABLE izin_talepleri (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    hemsire_adi TEXT NOT NULL,
    baslangic_tarihi DATE NOT NULL,
    bitis_tarihi DATE NOT NULL,
    vardiya TEXT,
    durum TEXT DEFAULT 'Beklemede',
    yanitlayan TEXT,
    gonderim_tarihi TEXT DEFAULT (datetime('now')),
    bildirim_goruldu INTEGER DEFAULT 0
)
""")

# ✅ duyurular tablosu
cursor.execute("""
CREATE TABLE duyurular (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    baslik TEXT NOT NULL,
    icerik TEXT NOT NULL,
    tarih DATE DEFAULT (DATE('now')),
    birim TEXT NOT NULL,
    guncellendi_mi INTEGER DEFAULT 0,
    ekleyen TEXT NOT NULL
)
""")

# ✅ degisim_talepleri tablosu
cursor.execute("""
CREATE TABLE degisim_talepleri (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    gonderen_kullanici TEXT NOT NULL,
    alan_kullanici TEXT NOT NULL,
    eski_tarih TEXT NOT NULL,
    yeni_tarih TEXT NOT NULL,
    birim TEXT NOT NULL,
    durum TEXT DEFAULT 'Beklemede',
    hemse_onay TEXT DEFAULT 'Beklemede',
    bashemsire_onay TEXT DEFAULT 'Yok',
    gonderim_tarihi TEXT DEFAULT (datetime('now')),
    bildirim_okundu INTEGER DEFAULT 0,
    hedef_bildirim_goruldu INTEGER DEFAULT 0,
    gonderen_bildirim_goruldu INTEGER DEFAULT 0,
    hemsire_bildirim_goruldu INTEGER DEFAULT 0
)
""")

# ✅ bildirimler tablosu
cursor.execute("""
CREATE TABLE bildirimler (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    kullanici TEXT,
    mesaj TEXT,
    durum TEXT DEFAULT 'Okunmadı'
)
""")

# ✅ nobetler tablosu
cursor.execute("""
CREATE TABLE nobetler (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    kullanici_adi TEXT NOT NULL,
    tarih DATE NOT NULL,
    gorev TEXT NOT NULL,
    departman TEXT NOT NULL
)
""")

# ➕ Kullanıcılar tablosu varsa örnek hemşireleri çek
try:
    cursor.execute("SELECT isim FROM kullanicilar WHERE rol = 'hemşire' AND birim = 'servis' LIMIT 10")
    servis = [k[0] for k in cursor.fetchall()]

    cursor.execute("SELECT isim FROM kullanicilar WHERE rol = 'hemşire' AND birim = 'yoğun bakım' LIMIT 10")
    yogun_bakim = [k[0] for k in cursor.fetchall()]

    cursor.execute("SELECT isim FROM kullanicilar WHERE rol = 'hemşire' AND birim = 'acil' LIMIT 10")
    acil = [k[0] for k in cursor.fetchall()]
except:
    servis = ["ayse-koc", "fatma-demir"]
    yogun_bakim = ["hatice-polat", "merve-sahin"]
    acil = ["zeynep-yalcin", "gul-celik"]

# 🗓 Örnek nöbet verisi ekle
gorevler = ["Gündüz", "Gece", "Akşam"]
baslangic = datetime(2025, 6, 1)
veriler = []

for i in range(10):
    tarih = (baslangic + timedelta(days=i)).strftime("%Y-%m-%d")
    if i < len(servis):
        veriler.append((servis[i], tarih, gorevler[i % 3], "servis"))
    if i < len(yogun_bakim):
        veriler.append((yogun_bakim[i], tarih, gorevler[(i + 1) % 3], "yoğun bakım"))
    if i < len(acil):
        veriler.append((acil[i], tarih, gorevler[(i + 2) % 3], "acil"))

cursor.executemany("""
    INSERT INTO nobetler (kullanici_adi, tarih, gorev, departman)
    VALUES (?, ?, ?, ?)
""", veriler)


 
conn.commit()
conn.close()

print("✅ Tüm tablolar oluşturuldu ve örnek veriler başarıyla eklendi.")
