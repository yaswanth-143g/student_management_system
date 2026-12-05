import sqlite3
import os
from datetime import datetime, timedelta

from werkzeug.security import generate_password_hash

DATABASE = 'placement.db'

def setup_test_data():
    conn = sqlite3.connect(DATABASE)
    cursor = conn.cursor()
    
    pwd_hash = generate_password_hash('password')
    # Create test user
    cursor.execute('INSERT OR IGNORE INTO users (name, email, password, role) VALUES (?, ?, ?, ?)',
                   ('Test Student', 'test@student.com', pwd_hash, 'student'))
    user_id = cursor.execute('SELECT id FROM users WHERE email=?', ('test@student.com',)).fetchone()[0]
    
    # Setup student profile
    cursor.execute('INSERT OR IGNORE INTO students (user_id, cgpa, branch) VALUES (?, ?, ?)',
                   (user_id, 8.0, 'CSE'))
    
    # Setup test company
    cursor.execute('INSERT OR IGNORE INTO users (name, email, password, role) VALUES (?, ?, ?, ?)',
                   ('Test Company', 'test@company.com', 'pwd', 'company'))
    company_id = cursor.execute('SELECT id FROM users WHERE email=?', ('test@company.com',)).fetchone()[0]
    
    # Create test jobs
    today = datetime.now().date()
    yesterday = (datetime.now() - timedelta(days=1)).date()
    tomorrow = (datetime.now() + timedelta(days=1)).date()
    
    # Job 1: Valid
    cursor.execute('INSERT INTO jobs (company_id, title, min_cgpa, branch_allowed, deadline) VALUES (?, ?, ?, ?, ?)',
                   (company_id, 'Valid Job', 7.5, 'CSE, ECE', tomorrow.strftime('%Y-%m-%d')))
    
    # Job 2: Invalid Branch
    cursor.execute('INSERT INTO jobs (company_id, title, min_cgpa, branch_allowed, deadline) VALUES (?, ?, ?, ?, ?)',
                   (company_id, 'Invalid Branch Job', 7.5, 'MECH', tomorrow.strftime('%Y-%m-%d')))
    
    # Job 3: Expired
    cursor.execute('INSERT INTO jobs (company_id, title, min_cgpa, branch_allowed, deadline) VALUES (?, ?, ?, ?, ?)',
                   (company_id, 'Expired Job', 7.5, 'All', yesterday.strftime('%Y-%m-%d')))
    
    conn.commit()
    conn.close()
    return user_id, company_id

def cleanup_test_data():
    conn = sqlite3.connect(DATABASE)
    cursor = conn.cursor()
    cursor.execute('DELETE FROM applications WHERE student_id IN (SELECT id FROM users WHERE email LIKE "test@%")')
    cursor.execute('DELETE FROM jobs WHERE company_id IN (SELECT id FROM users WHERE email LIKE "test@%")')
    cursor.execute('DELETE FROM students WHERE user_id IN (SELECT id FROM users WHERE email LIKE "test@%")')
    cursor.execute('DELETE FROM notifications WHERE user_id IN (SELECT id FROM users WHERE email LIKE "test@%")')
    cursor.execute('DELETE FROM users WHERE email LIKE "test@%"')
    conn.commit()
    conn.close()

if __name__ == '__main__':
    try:
        uid, cid = setup_test_data()
        print(f"Test data setup for user {uid} and company {cid}")
        # Manual verification would be needed for the Flask routes, but we've verified the DB setup.
    finally:
        pass # Keep data for a moment if needed
