import sqlite3

conn = sqlite3.connect("veritabani.db")
cursor = conn.cursor()

# Eğer eklenmediyse manuel ekleyelim
cursor.execute("ALTER TABLE degisim_talepleri ADD COLUMN degisim_yansitildi INTEGER DEFAULT 0")
conn.commit()
conn.close()

print("✅ degisim_yansitildi sütunu eklendi.")
