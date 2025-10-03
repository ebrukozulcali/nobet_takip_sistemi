import sqlite3

conn = sqlite3.connect("veritabani.db")
cursor = conn.cursor()

print("🔍 Kayıtlı nöbetler:")
for row in cursor.execute("SELECT * FROM nobetler ORDER BY tarih DESC"):
    print(row)

conn.close()
