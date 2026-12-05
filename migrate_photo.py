"""
One-time migration script.
Run this ONCE in the same folder as your placement.db to add the
'photo_url' column needed for the profile photo upload feature.

Usage:
    python migrate_photo.py
"""
import sqlite3

db = sqlite3.connect('placement.db')
cur = db.cursor()

cur.execute("PRAGMA table_info(students)")
existing_columns = {row[1] for row in cur.fetchall()}

if 'photo_url' not in existing_columns:
    cur.execute('ALTER TABLE students ADD COLUMN photo_url TEXT')
    db.commit()
    print("Added 'photo_url' column to students table.")
else:
    print("'photo_url' column already exists. Nothing to do.")

db.close()
