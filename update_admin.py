import sqlite3
from werkzeug.security import generate_password_hash

def update_admin():
    email = input("Enter new Admin Email: ").strip()
    password = input("Enter new Admin Password: ").strip()
    
    if not email or not password:
        print("Error: Email and Password cannot be empty.")
        return

    db = sqlite3.connect('placement.db')
    cur = db.cursor()

    hashed_password = generate_password_hash(password)

    # Check if admin exists
    cur.execute("SELECT id FROM users WHERE role='admin'")
    admin = cur.fetchone()

    if admin:
        cur.execute("UPDATE users SET email=?, password=? WHERE role='admin'", (email, hashed_password))
        print(f"\nSUCCESS: Admin credentials updated to:")
        print(f"Email: {email}")
        print(f"Password: {password}")
    else:
        cur.execute("INSERT INTO users (name, email, password, role) VALUES (?, ?, ?, ?)",
                    ('Administrator', email, hashed_password, 'admin'))
        print(f"\nSUCCESS: New Admin account created:")
        print(f"Email: {email}")
        print(f"Password: {password}")

    db.commit()
    db.close()

if __name__ == "__main__":
    update_admin()
