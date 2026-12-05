import sqlite3
from werkzeug.security import generate_password_hash

db = sqlite3.connect('placement.db')
cur = db.cursor()

new_password_hash = generate_password_hash('admin123')

cur.execute("SELECT id, email, role FROM users WHERE role='admin'")
admins = cur.fetchall()
print("Admin accounts found:", admins)

if admins:
    cur.execute("UPDATE users SET password=? WHERE role='admin'", (new_password_hash,))
    db.commit()
    print("Admin password reset to 'admin123' for all admin accounts above.")
else:
    cur.execute(
        "INSERT INTO users (name, email, password, role) VALUES (?, ?, ?, ?)",
        ('Administrator', 'admin@college.edu', new_password_hash, 'admin')
    )
    db.commit()
    print("No admin existed. Created admin@college.edu / admin123")

db.close()