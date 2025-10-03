import sqlite3

conn = sqlite3.connect("veritabani.db")
cursor = conn.cursor()

cursor.execute("DELETE FROM izin_talepleri")
conn.commit()
conn.close()

print("İzin talepleri temizlendi.")
