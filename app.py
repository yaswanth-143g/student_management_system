import sqlite3, os, uuid, secrets, re
from flask import (Flask, render_template, request, redirect, url_for,
                   session, flash, g, jsonify, send_from_directory, send_file)
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from functools import wraps
from datetime import datetime, timedelta, timezone
import io

# ── Optional dependencies (graceful fallback if not installed) ─────────────────
try:
    from flask_mail import Mail, Message as MailMessage
    MAIL_AVAILABLE = True
except ImportError:
    MAIL_AVAILABLE = False

try:
    import openpyxl
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

try:
    from sklearn.linear_model import LogisticRegression
    import numpy as np
    ML_AVAILABLE = True
except ImportError:
    ML_AVAILABLE = False

# ── App Configuration ──────────────────────────────────────────────────────────
app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'super_secret_key_for_placement_app')
DATABASE = os.environ.get('DATABASE_PATH', os.path.join(app.root_path, 'placement.db'))
UPLOAD_FOLDER = os.path.join(app.root_path, 'static', 'uploads')
ALLOWED_EXTENSIONS = {'pdf'}
ALLOWED_IMAGE_EXTENSIONS = {'png', 'jpg', 'jpeg'}
MAX_CONTENT_LENGTH = 5 * 1024 * 1024  # 5 MB
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = MAX_CONTENT_LENGTH
app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['SESSION_COOKIE_SECURE'] = False
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'

# Flask-Mail config (reads from environment variables)
app.config['MAIL_SERVER']   = os.environ.get('MAIL_SERVER', 'smtp.gmail.com')
app.config['MAIL_PORT']     = int(os.environ.get('MAIL_PORT', 587))
app.config['MAIL_USE_TLS']  = True
app.config['MAIL_USERNAME'] = os.environ.get('MAIL_USERNAME', '')
app.config['MAIL_PASSWORD'] = os.environ.get('MAIL_PASSWORD', '')
app.config['MAIL_DEFAULT_SENDER'] = os.environ.get('MAIL_USERNAME', 'noreply@placement.edu')

if MAIL_AVAILABLE:
    mail = Mail(app)

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# ── Database ───────────────────────────────────────────────────────────────────
def get_db():
    db = getattr(g, '_database', None)
    if db is None:
        db = g._database = sqlite3.connect(DATABASE)
        db.row_factory = sqlite3.Row
    return db

@app.teardown_appcontext
def close_connection(exception):
    db = getattr(g, '_database', None)
    if db is not None:
        db.close()

def init_db():
    with app.app_context():
        db = get_db()
        cursor = db.cursor()

        cursor.executescript('''
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                email TEXT UNIQUE NOT NULL,
                password TEXT NOT NULL,
                role TEXT NOT NULL,
                created_at TEXT DEFAULT (datetime('now'))
            );

            CREATE TABLE IF NOT EXISTS students (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER UNIQUE,
                cgpa REAL,
                skills TEXT,
                branch TEXT,
                resume_url TEXT,
                phone TEXT,
                address TEXT,
                photo_url TEXT,
                FOREIGN KEY (user_id) REFERENCES users (id)
            );

            CREATE TABLE IF NOT EXISTS companies (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER UNIQUE,
                company_name TEXT,
                description TEXT,
                industry TEXT,
                website TEXT,
                verified INTEGER DEFAULT 0,
                logo_url TEXT,
                FOREIGN KEY (user_id) REFERENCES users (id)
            );

            CREATE TABLE IF NOT EXISTS jobs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                company_id INTEGER,
                title TEXT NOT NULL,
                description TEXT,
                skills_required TEXT,
                min_cgpa REAL DEFAULT 0,
                branch_allowed TEXT DEFAULT 'All',
                salary_range TEXT,
                job_type TEXT DEFAULT 'Full-Time',
                deadline TEXT,
                created_at TEXT DEFAULT (datetime('now')),
                FOREIGN KEY (company_id) REFERENCES users (id)
            );

            CREATE TABLE IF NOT EXISTS applications (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                job_id INTEGER,
                student_id INTEGER,
                status TEXT DEFAULT 'Applied',
                applied_at TEXT DEFAULT (datetime('now')),
                interview_date TEXT,
                interview_time TEXT,
                interview_venue TEXT,
                interview_round INTEGER DEFAULT 1,
                interview_result TEXT,
                remarks TEXT,
                FOREIGN KEY (job_id) REFERENCES jobs (id),
                FOREIGN KEY (student_id) REFERENCES users (id)
            );

            CREATE TABLE IF NOT EXISTS saved_jobs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                student_id INTEGER,
                job_id INTEGER,
                saved_at TEXT DEFAULT (datetime('now')),
                UNIQUE(student_id, job_id),
                FOREIGN KEY (student_id) REFERENCES users (id),
                FOREIGN KEY (job_id) REFERENCES jobs (id)
            );

            CREATE TABLE IF NOT EXISTS drives (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                date TEXT,
                venue TEXT,
                description TEXT,
                min_cgpa REAL DEFAULT 0,
                eligible_branches TEXT DEFAULT 'All',
                created_at TEXT DEFAULT (datetime('now'))
            );

            CREATE TABLE IF NOT EXISTS company_documents (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                company_id INTEGER,
                doc_name TEXT,
                doc_url TEXT,
                doc_type TEXT,
                uploaded_at TEXT DEFAULT (datetime('now')),
                FOREIGN KEY (company_id) REFERENCES users (id)
            );

            CREATE TABLE IF NOT EXISTS interview_schedule (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                application_id INTEGER,
                round_number INTEGER,
                round_type TEXT,
                scheduled_at TEXT,
                venue TEXT,
                status TEXT DEFAULT 'Scheduled',
                remarks TEXT,
                FOREIGN KEY (application_id) REFERENCES applications (id)
            );

            CREATE TABLE IF NOT EXISTS notifications (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER,
                message TEXT,
                type TEXT DEFAULT 'info',
                is_read INTEGER DEFAULT 0,
                created_at TEXT DEFAULT (datetime('now')),
                FOREIGN KEY (user_id) REFERENCES users (id)
            );

            CREATE TABLE IF NOT EXISTS password_resets (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER,
                token TEXT UNIQUE,
                expires_at TEXT,
                used INTEGER DEFAULT 0
            );

            CREATE TABLE IF NOT EXISTS status_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                application_id INTEGER,
                status TEXT,
                changed_at TEXT DEFAULT (datetime('now')),
                changed_by INTEGER,
                notes TEXT
            );
        ''')

        # ── Migration: add columns that may be missing from older DB files ──
        cursor.execute("PRAGMA table_info(applications)")
        existing_columns = {row[1] for row in cursor.fetchall()}
        if 'interview_time' not in existing_columns:
            cursor.execute('ALTER TABLE applications ADD COLUMN interview_time TEXT')

        cursor.execute("PRAGMA table_info(students)")
        existing_student_columns = {row[1] for row in cursor.fetchall()}
        if 'photo_url' not in existing_student_columns:
            cursor.execute('ALTER TABLE students ADD COLUMN photo_url TEXT')

        cursor.execute("PRAGMA table_info(companies)")
        existing_company_columns = {row[1] for row in cursor.fetchall()}
        if 'logo_url' not in existing_company_columns:
            cursor.execute('ALTER TABLE companies ADD COLUMN logo_url TEXT')
        if 'verified' not in existing_company_columns:
            cursor.execute('ALTER TABLE companies ADD COLUMN verified INTEGER DEFAULT 0')
        db.commit()

        # Seed default admin if none exists
        cursor.execute('SELECT id FROM users WHERE role = "admin"')
        if not cursor.fetchone():
            admin_pwd = generate_password_hash("admin123")
            cursor.execute('INSERT INTO users (name, email, password, role) VALUES (?, ?, ?, ?)',
                           ('Administrator', 'admin@college.edu', admin_pwd, 'admin'))
            db.commit()

# ── Helpers ────────────────────────────────────────────────────────────────────
def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def allowed_image_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_IMAGE_EXTENSIONS

def compute_profile_completion(student):
    if not student:
        return 0
    fields = ['cgpa', 'branch', 'skills', 'phone', 'address', 'resume_url', 'photo_url']
    if hasattr(student, 'get'):
        filled = sum(1 for f in fields if student.get(f))
    else:
        filled = sum(1 for f in fields if getattr(student, f, None))
    return round((filled / len(fields)) * 100)

def extract_package_value(salary_range):
    if not salary_range:
        return 0
    numbers = re.findall(r'[\d.]+', str(salary_range).replace(',', ''))
    if not numbers:
        return 0
    values = [float(n) for n in numbers]
    values = [v / 100000 if v >= 1000 else v for v in values]
    return max(values)

def get_unread_count(user_id):
    db = get_db()
    cursor = db.cursor()
    cursor.execute('SELECT COUNT(*) FROM notifications WHERE user_id = ? AND is_read = 0', (user_id,))
    row = cursor.fetchone()
    return row[0] if row else 0

def send_notification(db, user_id, message, notif_type='info'):
    db.execute('INSERT INTO notifications (user_id, message, type) VALUES (?, ?, ?)',
               (user_id, message, notif_type))

def send_email(to, subject, body):
    """Send email – silently skips if mail not configured."""
    if not MAIL_AVAILABLE or not app.config.get('MAIL_USERNAME'):
        return False
    try:
        msg = MailMessage(subject, recipients=[to], body=body)
        mail.send(msg)
        return True
    except Exception:
        return False

def record_status_change(db, application_id, status, changed_by, notes=''):
    db.execute('''INSERT INTO status_history (application_id, status, changed_by, notes)
                  VALUES (?, ?, ?, ?)''', (application_id, status, changed_by, notes))

def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            flash('Please log in to continue.', 'info')
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function

@app.context_processor
def inject_notifications():
    count = 0
    if 'user_id' in session:
        try:
            count = get_unread_count(session['user_id'])
        except Exception:
            count = 0
    return dict(notif_count=count)

# ── Auth Routes ────────────────────────────────────────────────────────────────
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        email    = request.form['email'].strip().lower()
        password = request.form['password']
        db       = get_db()
        cursor   = db.cursor()
        cursor.execute('SELECT * FROM users WHERE LOWER(email) = ?', (email,))
        user = cursor.fetchone()
        if user and check_password_hash(user['password'], password):
            session['user_id'] = user['id']
            session['role']    = user['role']
            session['name']    = user['name']
            session['email']   = user['email']
            if user['role'] == 'student':
                return redirect(url_for('student_dashboard'))
            elif user['role'] == 'company':
                return redirect(url_for('company_dashboard'))
            elif user['role'] == 'admin':
                return redirect(url_for('admin_dashboard'))
        else:
            flash('Invalid email or password.', 'error')
    return render_template('login.html')

@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        name     = request.form['name'].strip()
        email    = request.form['email'].strip().lower()
        password = generate_password_hash(request.form['password'])
        role     = request.form.get('role', '').strip().lower()
        if role not in ['student', 'company']:
            flash('Invalid registration role.', 'error')
            return redirect(url_for('register'))
        db       = get_db()
        cursor   = db.cursor()
        try:
            cursor.execute('INSERT INTO users (name, email, password, role) VALUES (?, ?, ?, ?)',
                           (name, email, password, role))
            user_id = cursor.lastrowid
            if role == 'student':
                cursor.execute('INSERT INTO students (user_id) VALUES (?)', (user_id,))
            elif role == 'company':
                company_name = request.form.get('company_name', name)
                industry     = request.form.get('industry', '')
                website      = request.form.get('website', '')
                cursor.execute('INSERT INTO companies (user_id, company_name, industry, website) VALUES (?, ?, ?, ?)',
                               (user_id, company_name, industry, website))
            db.commit()
            send_email(email, 'Welcome to Nexus Placement Portal',
                       f'Hello {name},\n\nYour account has been created successfully.\nRole: {role.capitalize()}\n\nBest regards,\nNexus Placement Team')
            flash('Registration successful! Please login.', 'success')
            return redirect(url_for('login'))
        except sqlite3.IntegrityError:
            flash('Email already exists.', 'error')
    return render_template('register.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('index'))

@app.route('/forgot_password', methods=['GET', 'POST'])
def forgot_password():
    if request.method == 'POST':
        email  = request.form['email'].strip().lower()
        db     = get_db()
        cursor = db.cursor()
        cursor.execute('SELECT id, name, role FROM users WHERE LOWER(email) = ?', (email,))
        user = cursor.fetchone()
        if user:
            if user['role'] == 'admin':
                flash('Admin accounts cannot be reset via the public password reset portal.', 'error')
                return redirect(url_for('forgot_password'))
            token      = secrets.token_urlsafe(32)
            expires_at = (datetime.now() + timedelta(hours=1)).strftime('%Y-%m-%d %H:%M:%S')
            db.execute('INSERT INTO password_resets (user_id, token, expires_at) VALUES (?, ?, ?)',
                       (user['id'], token, expires_at))
            db.commit()
            reset_link = url_for('reset_password', token=token, _external=True)
            send_email(email, 'Password Reset – Nexus Placement Portal',
                       f'Hello {user["name"]},\n\nClick the link below to reset your password (valid 1 hour):\n{reset_link}\n\nIf you did not request this, ignore this email.')
            flash('A password reset link has been sent to your registered email address.', 'info')
        else:
            flash('If that email exists, a reset link has been sent.', 'info')
        return redirect(url_for('forgot_password'))
    return render_template('forgot_password.html')

@app.route('/reset_password/<token>', methods=['GET', 'POST'])
def reset_password(token):
    db     = get_db()
    cursor = db.cursor()
    cursor.execute('''SELECT r.*, u.role FROM password_resets r
                      JOIN users u ON r.user_id = u.id
                      WHERE r.token=? AND r.used=0 AND r.expires_at > datetime('now')''', (token,))
    reset = cursor.fetchone()
    if not reset or reset['role'] == 'admin':
        flash('This reset link is invalid or has expired.', 'error')
        return redirect(url_for('forgot_password'))
    if request.method == 'POST':
        password = request.form['password']
        confirm  = request.form['confirm_password']
        if password != confirm:
            flash('Passwords do not match.', 'error')
            return render_template('reset_password.html', token=token)
        if len(password) < 6:
            flash('Password must be at least 6 characters.', 'error')
            return render_template('reset_password.html', token=token)
        new_hash = generate_password_hash(password)
        db.execute('UPDATE users SET password=? WHERE id=?', (new_hash, reset['user_id']))
        db.execute('UPDATE password_resets SET used=1 WHERE token=?', (token,))
        db.commit()
        flash('Password reset successfully! Please login.', 'success')
        return redirect(url_for('login'))
    return render_template('reset_password.html', token=token)

# ── Student Module ─────────────────────────────────────────────────────────────
@app.route('/student/dashboard')
@login_required
def student_dashboard():
    if session.get('role') != 'student':
        return redirect(url_for('index'))
    db     = get_db()
    cursor = db.cursor()
    cursor.execute('SELECT * FROM students WHERE user_id = ?', (session['user_id'],))
    student_row = cursor.fetchone()
    if not student_row:
        db.execute('INSERT OR IGNORE INTO students (user_id) VALUES (?)', (session['user_id'],))
        db.commit()
        cursor.execute('SELECT * FROM students WHERE user_id = ?', (session['user_id'],))
        student_row = cursor.fetchone()
    student = dict(student_row) if student_row else {}

    cursor.execute('''
        SELECT j.*, COALESCE(c.company_name, u.name) as company_name
        FROM jobs j 
        LEFT JOIN companies c ON j.company_id = c.user_id
        LEFT JOIN users u ON j.company_id = u.id
        ORDER BY j.created_at DESC
    ''')
    jobs = [dict(r) for r in cursor.fetchall()]

    cursor.execute('''
        SELECT a.*, j.title as job_title, COALESCE(c.company_name, u.name) as company_name
        FROM applications a
        JOIN jobs j ON a.job_id = j.id
        LEFT JOIN companies c ON j.company_id = c.user_id
        LEFT JOIN users u ON j.company_id = u.id
        WHERE a.student_id = ?
        ORDER BY a.applied_at DESC
    ''', (session['user_id'],))
    applications = [dict(r) for r in cursor.fetchall()]

    cursor.execute('SELECT job_id FROM saved_jobs WHERE student_id = ?', (session['user_id'],))
    saved_job_ids = [r['job_id'] for r in cursor.fetchall()]

    cursor.execute('SELECT * FROM drives ORDER BY date ASC')
    drives = [dict(r) for r in cursor.fetchall()]

    cursor.execute('''
        SELECT * FROM notifications WHERE user_id = ? ORDER BY created_at DESC LIMIT 10
    ''', (session['user_id'],))
    notifications = [dict(r) for r in cursor.fetchall()]

    # Placement prediction for student's own profile
    placement_prob = None
    if ML_AVAILABLE and student and student.get('cgpa'):
        placement_prob = _predict_for_student(db, student)

    # Profile completion percentage
    profile_completion = compute_profile_completion(student)

    # Fetch detailed interview schedule
    cursor.execute('''
        SELECT a.id, j.title as job_title, s.round_number, s.round_type,
               s.scheduled_at, s.venue, s.status, s.remarks
        FROM interview_schedule s
        JOIN applications a ON s.application_id = a.id
        JOIN jobs j ON a.job_id = j.id
        WHERE a.student_id = ?
        ORDER BY s.scheduled_at ASC
    ''', (session['user_id'],))
    interview_data = [dict(r) for r in cursor.fetchall()]

    return render_template('student_dashboard.html',
                           student=student, jobs=jobs,
                           applications=applications, drives=drives,
                           notifications=notifications,
                           placement_prob=placement_prob,
                           profile_completion=profile_completion,
                           saved_job_ids=saved_job_ids,
                           interview_data=interview_data,
                           notif_count=get_unread_count(session['user_id']))

@app.route('/student/update_profile', methods=['POST'])
@login_required
def update_profile():
    if session.get('role') != 'student':
        return redirect(url_for('index'))
    db = get_db()
    db.execute('''
        UPDATE students SET cgpa=?, skills=?, branch=?, phone=?, address=?
        WHERE user_id=?
    ''', (
        request.form.get('cgpa'),
        request.form.get('skills'),
        request.form.get('branch'),
        request.form.get('phone'),
        request.form.get('address'),
        session['user_id']
    ))
    db.commit()
    flash('Profile updated successfully!', 'success')
    return redirect(url_for('student_dashboard'))

@app.route('/student/upload_resume', methods=['POST'])
@login_required
def upload_resume():
    if session.get('role') != 'student':
        return redirect(url_for('index'))
    if 'resume' not in request.files:
        flash('No file selected.', 'error')
        return redirect(url_for('student_dashboard'))
    file = request.files['resume']
    if not file or file.filename == '':
        flash('No file selected.', 'error')
        return redirect(url_for('student_dashboard'))
    if not allowed_file(file.filename):
        flash('Only PDF files are allowed.', 'error')
        return redirect(url_for('student_dashboard'))
    filename   = secure_filename(f"resume_{session['user_id']}_{uuid.uuid4().hex[:8]}.pdf")
    save_path  = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(save_path)
    db = get_db()
    cursor = db.cursor()
    cursor.execute('SELECT resume_url FROM students WHERE user_id=?', (session['user_id'],))
    old = cursor.fetchone()
    if old and old['resume_url']:
        old_path = os.path.join(app.config['UPLOAD_FOLDER'], old['resume_url'])
        if os.path.exists(old_path):
            try:
                os.remove(old_path)
            except Exception:
                pass
    db.execute('UPDATE students SET resume_url=? WHERE user_id=?', (filename, session['user_id']))
    db.commit()
    flash('Resume uploaded successfully!', 'success')
    return redirect(url_for('student_dashboard'))

@app.route('/student/resume/<path:filename>')
@login_required
def serve_resume(filename):
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename)

@app.route('/student/upload_photo', methods=['POST'])
@login_required
def upload_photo():
    if session.get('role') != 'student':
        return redirect(url_for('index'))
    if 'photo' not in request.files:
        flash('No file selected.', 'error')
        return redirect(url_for('student_dashboard'))
    file = request.files['photo']
    if not file or file.filename == '':
        flash('No file selected.', 'error')
        return redirect(url_for('student_dashboard'))
    if not allowed_image_file(file.filename):
        flash('Only PNG and JPG images are allowed.', 'error')
        return redirect(url_for('student_dashboard'))
    ext       = file.filename.rsplit('.', 1)[1].lower()
    filename  = secure_filename(f"photo_{session['user_id']}_{uuid.uuid4().hex[:8]}.{ext}")
    save_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(save_path)
    db = get_db()
    cursor = db.cursor()
    cursor.execute('SELECT photo_url FROM students WHERE user_id=?', (session['user_id'],))
    old = cursor.fetchone()
    if old and old['photo_url']:
        old_path = os.path.join(app.config['UPLOAD_FOLDER'], old['photo_url'])
        if os.path.exists(old_path):
            try:
                os.remove(old_path)
            except Exception:
                pass
    db.execute('UPDATE students SET photo_url=? WHERE user_id=?', (filename, session['user_id']))
    db.commit()
    flash('Profile photo updated successfully!', 'success')
    return redirect(url_for('student_dashboard'))

@app.route('/student/apply/<int:job_id>', methods=['POST'])
@login_required
def apply_job(job_id):
    if session.get('role') != 'student':
        return redirect(url_for('index'))
    db     = get_db()
    cursor = db.cursor()
    
    cursor.execute('SELECT * FROM applications WHERE job_id=? AND student_id=? AND status != "Withdrawn"',
                   (job_id, session['user_id']))
    if cursor.fetchone():
        flash('You have already applied for this job.', 'warning')
        return redirect(url_for('student_dashboard'))
    
    cursor.execute('SELECT min_cgpa, branch_allowed, deadline, title, company_id FROM jobs WHERE id=?', (job_id,))
    job = cursor.fetchone()
    if not job:
        flash('Job not found.', 'error')
        return redirect(url_for('student_dashboard'))

    # Check deadline
    if job['deadline']:
        try:
            deadline_date = datetime.strptime(job['deadline'], '%Y-%m-%d').date()
            if datetime.now().date() > deadline_date:
                flash(f'The deadline for this job ({job["deadline"]}) has passed.', 'error')
                return redirect(url_for('student_dashboard'))
        except ValueError:
            pass

    cursor.execute('SELECT cgpa, branch FROM students WHERE user_id=?', (session['user_id'],))
    student = cursor.fetchone()
    
    if student and student['cgpa'] and student['cgpa'] < (job['min_cgpa'] or 0):
        flash(f'You do not meet the minimum CGPA requirement ({job["min_cgpa"]}) for this job.', 'error')
        return redirect(url_for('student_dashboard'))
    
    if job['branch_allowed'] and job['branch_allowed'] != 'All' and student and student['branch']:
        allowed_branches = [b.strip().lower() for b in job['branch_allowed'].split(',')]
        if student['branch'].lower() not in allowed_branches:
            flash(f'This job is only open to branches: {job["branch_allowed"]}. Your branch: {student["branch"]}', 'error')
            return redirect(url_for('student_dashboard'))

    cursor.execute('SELECT id FROM applications WHERE job_id=? AND student_id=? AND status = "Withdrawn"',
                   (job_id, session['user_id']))
    prev_app = cursor.fetchone()
    
    if prev_app:
        app_id = prev_app['id']
        db.execute('UPDATE applications SET status="Applied", applied_at=datetime("now") WHERE id=?', (app_id,))
    else:
        cursor.execute('INSERT INTO applications (job_id, student_id) VALUES (?, ?)',
                       (job_id, session['user_id']))
        app_id = cursor.lastrowid
    
    record_status_change(db, app_id, 'Applied', session['user_id'], 'Application submitted')
    send_notification(db, session['user_id'], 'Your application was submitted successfully!', 'success')
    send_notification(db, job['company_id'],
                      f'New application received from {session["name"]} for {job["title"]}.', 'info')
    db.commit()

    cursor.execute('SELECT email FROM users WHERE id=?', (session['user_id'],))
    u = cursor.fetchone()
    if u:
        send_email(u['email'], 'Application Submitted',
                   f'Hi {session["name"]},\n\nYour application for "{job["title"]}" has been submitted successfully!\n\nBest regards,\nNexus Placement Team')
    flash('Application submitted successfully!', 'success')
    return redirect(url_for('student_dashboard'))

@app.route('/student/withdraw/<int:app_id>', methods=['POST'])
@login_required
def withdraw_application(app_id):
    if session.get('role') != 'student':
        return redirect(url_for('index'))
    db     = get_db()
    cursor = db.cursor()
    cursor.execute('''
        SELECT a.*, j.title, j.company_id
        FROM applications a
        JOIN jobs j ON a.job_id = j.id
        WHERE a.id=? AND a.student_id=?
    ''', (app_id, session['user_id']))
    application = cursor.fetchone()
    if not application:
        flash('Application not found.', 'error')
        return redirect(url_for('student_dashboard') + '#applications')
    if application['status'] == 'Selected':
        flash('You cannot withdraw an application that has already been marked as Selected.', 'warning')
        return redirect(url_for('student_dashboard') + '#applications')

    db.execute('UPDATE applications SET status="Withdrawn" WHERE id=?', (app_id,))
    record_status_change(db, app_id, 'Withdrawn', session['user_id'], 'Application withdrawn by student')
    send_notification(db, application['company_id'],
                      f'{session["name"]} withdrew their application for {application["title"]}.', 'warning')
    db.commit()
    flash('Application withdrawn successfully.', 'success')
    return redirect(url_for('student_dashboard') + '#applications')

@app.route('/student/save_job/<int:job_id>', methods=['POST'])
@login_required
def toggle_save_job(job_id):
    if session.get('role') != 'student':
        return jsonify({'error': 'Unauthorized'}), 403
    db     = get_db()
    cursor = db.cursor()
    cursor.execute('SELECT id FROM saved_jobs WHERE student_id=? AND job_id=?',
                   (session['user_id'], job_id))
    existing = cursor.fetchone()
    if existing:
        cursor.execute('DELETE FROM saved_jobs WHERE id=?', (existing['id'],))
        db.commit()
        return jsonify({'saved': False})
    else:
        cursor.execute('SELECT id FROM jobs WHERE id=?', (job_id,))
        if not cursor.fetchone():
            return jsonify({'error': 'Job not found'}), 404
        cursor.execute('INSERT INTO saved_jobs (student_id, job_id) VALUES (?, ?)',
                       (session['user_id'], job_id))
        db.commit()
        return jsonify({'saved': True})

@app.route('/student/notifications/read')
@login_required
def mark_notifications_read():
    db = get_db()
    db.execute('UPDATE notifications SET is_read=1 WHERE user_id=?', (session['user_id'],))
    db.commit()
    return redirect(request.referrer or url_for('student_dashboard'))

@app.route('/api/jobs')
@login_required
def api_jobs():
    q           = request.args.get('q', '').lower()
    branch      = request.args.get('branch', '').lower()
    job_type    = request.args.get('job_type', '').lower()
    company     = request.args.get('company', '').lower()
    min_cgpa    = request.args.get('min_cgpa', 0, type=float)
    min_package = request.args.get('min_package', 0, type=float)
    db          = get_db()
    cursor      = db.cursor()
    cursor.execute('''
        SELECT j.*, COALESCE(c.company_name, u.name) as company_name 
        FROM jobs j
        LEFT JOIN companies c ON j.company_id = c.user_id
        LEFT JOIN users u ON j.company_id = u.id
        ORDER BY j.created_at DESC
    ''')
    jobs = cursor.fetchall()
    results = []
    for job in jobs:
        c_name = job['company_name'] or ''
        if q and q not in job['title'].lower() and q not in c_name.lower() \
                and q not in (job['skills_required'] or '').lower():
            continue
        if branch and branch != 'all' and branch not in (job['branch_allowed'] or 'all').lower():
            continue
        if job_type and job_type not in (job['job_type'] or '').lower():
            continue
        if company and company not in c_name.lower():
            continue
        if min_cgpa and (job['min_cgpa'] or 0) > min_cgpa:
            continue
        if min_package and extract_package_value(job['salary_range']) < min_package:
            continue
        results.append({
            'id': job['id'], 'title': job['title'],
            'company_name': c_name,
            'description': (job['description'] or '')[:150],
            'skills_required': job['skills_required'] or '',
            'min_cgpa': job['min_cgpa'] or 0,
            'branch_allowed': job['branch_allowed'] or 'All',
            'salary_range': job['salary_range'] or '',
            'job_type': job['job_type'] or 'Full-Time',
            'deadline': job['deadline'] or ''
        })
    return jsonify(results)

@app.route('/api/application/<int:app_id>/history')
@login_required
def application_history(app_id):
    db     = get_db()
    cursor = db.cursor()
    cursor.execute('''SELECT a.student_id, j.company_id FROM applications a
                      JOIN jobs j ON a.job_id=j.id WHERE a.id=?''', (app_id,))
    row = cursor.fetchone()
    if not row:
        return jsonify([])
    if session.get('role') == 'student' and row['student_id'] != session['user_id']:
        return jsonify([])
    if session.get('role') == 'company' and row['company_id'] != session['user_id']:
        return jsonify([])
    cursor.execute('''SELECT sh.status, sh.changed_at, sh.notes, u.name as changed_by_name
                      FROM status_history sh
                      LEFT JOIN users u ON sh.changed_by = u.id
                      WHERE sh.application_id=?
                      ORDER BY sh.changed_at ASC''', (app_id,))
    history = [dict(r) for r in cursor.fetchall()]
    return jsonify(history)

# ── Company Module ─────────────────────────────────────────────────────────────
@app.route('/company/dashboard')
@login_required
def company_dashboard():
    if session.get('role') != 'company':
        return redirect(url_for('index'))
    db     = get_db()
    cursor = db.cursor()

    cursor.execute('SELECT * FROM companies WHERE user_id=?', (session['user_id'],))
    company_profile = cursor.fetchone()
    if not company_profile:
        db.execute('INSERT OR IGNORE INTO companies (user_id, company_name) VALUES (?, ?)',
                   (session['user_id'], session.get('name', 'Company')))
        db.commit()
        cursor.execute('SELECT * FROM companies WHERE user_id=?', (session['user_id'],))
        company_profile = cursor.fetchone()

    cursor.execute('SELECT * FROM jobs WHERE company_id=? ORDER BY created_at DESC', (session['user_id'],))
    jobs = cursor.fetchall()

    cursor.execute('''
        SELECT a.id as app_id, u.name as student_name, u.email as student_email,
               s.cgpa, s.branch, s.skills, s.resume_url, s.phone, j.title as job_title,
               a.status, a.applied_at, a.interview_date, a.interview_time,
               a.interview_venue, a.interview_round, a.interview_result, a.remarks
        FROM applications a
        JOIN users u ON a.student_id = u.id
        JOIN students s ON u.id = s.user_id
        JOIN jobs j ON a.job_id = j.id
        WHERE j.company_id = ?
        ORDER BY a.applied_at DESC
    ''', (session['user_id'],))
    applicants = cursor.fetchall()

    cursor.execute('SELECT * FROM company_documents WHERE company_id=?', (session['user_id'],))
    company_documents = cursor.fetchall()
    selected_count   = sum(1 for a in applicants if a['status'] == 'Selected')
    shortlisted_count = sum(1 for a in applicants if a['status'] == 'Shortlisted')

    return render_template('company_dashboard.html',
                           jobs=jobs, applicants=applicants,
                           company_profile=company_profile,
                           company_documents=company_documents,
                           selected_count=selected_count,
                           shortlisted_count=shortlisted_count)

@app.route('/company/post_job', methods=['POST'])
@login_required
def post_job():
    if session.get('role') != 'company':
        return redirect(url_for('index'))
    db     = get_db()
    cursor = db.cursor()
    cursor.execute('SELECT verified FROM companies WHERE user_id=?', (session['user_id'],))
    comp = cursor.fetchone()
    if comp and not comp['verified']:
        flash('Your company account must be verified by Admin before posting jobs.', 'warning')
        return redirect(url_for('company_dashboard'))
    cursor.execute('''
        INSERT INTO jobs (company_id, title, description, skills_required,
                          min_cgpa, branch_allowed, salary_range, job_type, deadline)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (
        session['user_id'],
        request.form['title'],
        request.form['description'],
        request.form['skills'],
        request.form.get('min_cgpa', 0),
        request.form.get('branch_allowed', 'All'),
        request.form.get('salary_range', ''),
        request.form.get('job_type', 'Full-Time'),
        request.form.get('deadline', '')
    ))
    cursor.execute('SELECT id FROM users WHERE role="student"')
    students = cursor.fetchall()
    for s in students:
        send_notification(db, s['id'],
                          f'New job posted: {request.form["title"]} by {session["name"]}!', 'info')
    db.commit()
    flash('Job posted successfully!', 'success')
    return redirect(url_for('company_dashboard'))

@app.route('/company/edit_job/<int:job_id>', methods=['GET', 'POST'])
@login_required
def edit_job(job_id):
    if session.get('role') != 'company':
        return redirect(url_for('index'))
    db = get_db()
    cursor = db.cursor()
    cursor.execute('SELECT * FROM jobs WHERE id=? AND company_id=?', (job_id, session['user_id']))
    job = cursor.fetchone()
    if not job:
        flash('Job not found or access denied.', 'error')
        return redirect(url_for('company_dashboard'))

    if request.method == 'POST':
        db.execute('''
            UPDATE jobs SET title=?, description=?, skills_required=?,
                            min_cgpa=?, branch_allowed=?, salary_range=?,
                            job_type=?, deadline=?
            WHERE id=? AND company_id=?
        ''', (
            request.form['title'],
            request.form['description'],
            request.form['skills'],
            request.form.get('min_cgpa', 0),
            request.form.get('branch_allowed', 'All'),
            request.form.get('salary_range', ''),
            request.form.get('job_type', 'Full-Time'),
            request.form.get('deadline', ''),
            job_id,
            session['user_id']
        ))
        db.commit()
        flash('Job updated successfully!', 'success')
        return redirect(url_for('company_dashboard'))
    return render_template('edit_job.html', job=job)

@app.route('/company/delete_job/<int:job_id>', methods=['POST'])
@login_required
def delete_job(job_id):
    if session.get('role') != 'company':
        return redirect(url_for('index'))
    db = get_db()
    cursor = db.cursor()
    cursor.execute('SELECT id FROM jobs WHERE id=? AND company_id=?', (job_id, session['user_id']))
    if not cursor.fetchone():
        flash('Job not found or unauthorized.', 'error')
        return redirect(url_for('company_dashboard'))
    
    # Cascade deletes
    db.execute('DELETE FROM interview_schedule WHERE application_id IN (SELECT id FROM applications WHERE job_id=?)', (job_id,))
    db.execute('DELETE FROM status_history WHERE application_id IN (SELECT id FROM applications WHERE job_id=?)', (job_id,))
    db.execute('DELETE FROM applications WHERE job_id=?', (job_id,))
    db.execute('DELETE FROM saved_jobs WHERE job_id=?', (job_id,))
    db.execute('DELETE FROM jobs WHERE id=? AND company_id=?', (job_id, session['user_id']))
    db.commit()
    flash('Job deleted.', 'success')
    return redirect(url_for('company_dashboard'))

@app.route('/company/update_status/<int:app_id>', methods=['POST'])
@login_required
def update_status(app_id):
    if session.get('role') != 'company':
        return redirect(url_for('index'))
    status           = request.form['status']
    interview_date   = request.form.get('interview_date', '')
    interview_time   = request.form.get('interview_time', '')
    interview_venue  = request.form.get('interview_venue', '')
    interview_result = request.form.get('interview_result', '')
    remarks          = request.form.get('remarks', '')
    db     = get_db()
    cursor = db.cursor()
    cursor.execute('''
        SELECT a.student_id, j.company_id, j.title FROM applications a
        JOIN jobs j ON a.job_id = j.id WHERE a.id=?
    ''', (app_id,))
    row = cursor.fetchone()
    if row and row['company_id'] == session['user_id']:
        db.execute('''
            UPDATE applications
            SET status=?, interview_date=?, interview_time=?, interview_venue=?,
                interview_result=?, remarks=?
            WHERE id=?
        ''', (status, interview_date, interview_time, interview_venue,
               interview_result, remarks, app_id))
        record_status_change(db, app_id, status, session['user_id'], remarks)
        msg_map = {
            'Shortlisted':          f'🎉 You have been shortlisted for {row["title"]}!',
            'Selected':             f'✅ Congratulations! You are selected for {row["title"]}!',
            'Rejected':             f'Your application for {row["title"]} was not selected this time.',
            'Interview Scheduled':  f'📅 Interview scheduled for {row["title"]} on {interview_date} at {interview_time}, Venue: {interview_venue}.'
        }
        if status in msg_map:
            send_notification(db, row['student_id'], msg_map[status],
                              'success' if status == 'Selected' else 'info')
            cursor.execute('SELECT email, name FROM users WHERE id=?', (row['student_id'],))
            student_user = cursor.fetchone()
            if student_user:
                send_email(student_user['email'],
                           f'Application Update – {row["title"]}',
                           f'Hi {student_user["name"]},\n\n{msg_map[status]}\n\nBest regards,\nNexus Placement Team')
        db.commit()
        flash(f'Status updated to "{status}".', 'success')
    return redirect(url_for('company_dashboard'))

@app.route('/company/schedule_interview/<int:app_id>', methods=['POST'])
@login_required
def schedule_interview(app_id):
    if session.get('role') != 'company':
        return redirect(url_for('index'))
    db = get_db()
    cursor = db.cursor()
    cursor.execute('''
        SELECT a.student_id, j.company_id, j.title FROM applications a
        JOIN jobs j ON a.job_id = j.id WHERE a.id=?
    ''', (app_id,))
    row = cursor.fetchone()
    if not row or row['company_id'] != session['user_id']:
        flash('Unauthorized or application not found.', 'error')
        return redirect(url_for('company_dashboard'))

    round_no   = request.form.get('round_number', 1)
    round_type = request.form.get('round_type', 'Technical')
    date_time  = request.form.get('scheduled_at', '')
    venue      = request.form.get('venue', '')
    remarks    = request.form.get('remarks', '')
    
    interview_date = date_time[:10] if date_time and len(date_time) >= 10 else ''
    interview_time = date_time[11:] if date_time and len(date_time) > 11 else ''

    db.execute('''
        INSERT INTO interview_schedule (application_id, round_number, round_type, scheduled_at, venue, remarks)
        VALUES (?, ?, ?, ?, ?, ?)
    ''', (app_id, round_no, round_type, date_time, venue, remarks))
    
    db.execute('UPDATE applications SET status="Interview Scheduled", interview_date=?, interview_time=?, interview_venue=? WHERE id=?',
               (interview_date, interview_time, venue, app_id))
    
    record_status_change(db, app_id, 'Interview Scheduled', session['user_id'], f'Scheduled {round_type} Round')
    send_notification(db, row['student_id'], f'📅 Your {round_type} interview for {row["title"]} has been scheduled for {date_time}. Venue: {venue}', 'info')
    db.commit()
    flash('Interview scheduled!', 'success')
    return redirect(url_for('company_dashboard'))

@app.route('/company/update_profile', methods=['POST'])
@login_required
def update_company_profile():
    if session.get('role') != 'company':
        return redirect(url_for('index'))
    db = get_db()
    db.execute('''
        UPDATE companies SET company_name=?, description=?, industry=?, website=?
        WHERE user_id=?
    ''', (
        request.form.get('company_name'),
        request.form.get('description'),
        request.form.get('industry'),
        request.form.get('website'),
        session['user_id']
    ))
    db.commit()
    flash('Company profile updated!', 'success')
    return redirect(url_for('company_dashboard'))

@app.route('/company/upload_logo', methods=['POST'])
@login_required
def upload_logo():
    if session.get('role') != 'company':
        return redirect(url_for('index'))
    if 'logo' not in request.files:
        flash('No file selected.', 'error')
        return redirect(url_for('company_dashboard'))
    file = request.files['logo']
    if not file or file.filename == '' or not allowed_image_file(file.filename):
        flash('Invalid image file. Allowed formats: PNG, JPG, JPEG.', 'error')
        return redirect(url_for('company_dashboard'))
    ext = file.filename.rsplit('.', 1)[1].lower()
    filename = secure_filename(f"logo_{session['user_id']}_{uuid.uuid4().hex[:8]}.{ext}")
    file.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
    db = get_db()
    db.execute('UPDATE companies SET logo_url=? WHERE user_id=?', (filename, session['user_id']))
    db.commit()
    flash('Company logo updated!', 'success')
    return redirect(url_for('company_dashboard'))

@app.route('/company/upload_document', methods=['POST'])
@login_required
def upload_company_document():
    if session.get('role') != 'company':
        return redirect(url_for('index'))
    if 'document' not in request.files:
        flash('No file selected.', 'error')
        return redirect(url_for('company_dashboard'))
    file = request.files['document']
    doc_type = request.form.get('doc_type', 'Other')
    if not file or file.filename == '' or not allowed_file(file.filename):
        flash('Invalid document file. Only PDF is supported.', 'error')
        return redirect(url_for('company_dashboard'))
    filename = secure_filename(f"doc_{session['user_id']}_{uuid.uuid4().hex[:8]}.pdf")
    file.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
    db = get_db()
    db.execute('''
        INSERT INTO company_documents (company_id, doc_name, doc_url, doc_type)
        VALUES (?, ?, ?, ?)
    ''', (session['user_id'], file.filename, filename, doc_type))
    db.commit()
    flash('Document uploaded successfully!', 'success')
    return redirect(url_for('company_dashboard'))

# ── Admin Module ───────────────────────────────────────────────────────────────
@app.route('/admin/dashboard')
@login_required
def admin_dashboard():
    if session.get('role') != 'admin':
        return redirect(url_for('index'))
    db     = get_db()
    cursor = db.cursor()
    cursor.execute('SELECT COUNT(*) FROM users WHERE role="student"')
    students_count = cursor.fetchone()[0]
    cursor.execute('SELECT COUNT(*) FROM users WHERE role="company"')
    companies_count = cursor.fetchone()[0]
    cursor.execute('SELECT COUNT(*) FROM applications WHERE status="Selected"')
    placements_count = cursor.fetchone()[0]
    cursor.execute('SELECT COUNT(*) FROM jobs')
    jobs_count = cursor.fetchone()[0]
    cursor.execute('''
        SELECT u.id, u.name, u.email, u.created_at,
               s.cgpa, s.branch, s.skills, s.resume_url,
               (SELECT COUNT(*) FROM applications WHERE student_id=u.id) as app_count
        FROM users u JOIN students s ON u.id=s.user_id
        ORDER BY u.created_at DESC
    ''')
    students = cursor.fetchall()
    cursor.execute('''
        SELECT u.id, u.name, u.email, u.created_at,
               c.company_name, c.industry, c.website, c.verified,
               (SELECT COUNT(*) FROM jobs WHERE company_id=u.id) as job_count
        FROM users u JOIN companies c ON u.id=c.user_id
        ORDER BY u.created_at DESC
    ''')
    companies = cursor.fetchall()
    cursor.execute('SELECT * FROM drives ORDER BY date ASC')
    drives = cursor.fetchall()
    cursor.execute('''
        SELECT a.*, u.name as student_name, j.title as job_title, COALESCE(c.company_name, '') as company_name
        FROM applications a
        JOIN users u ON a.student_id=u.id
        JOIN jobs j ON a.job_id=j.id
        LEFT JOIN companies c ON j.company_id=c.user_id
        ORDER BY a.applied_at DESC LIMIT 20
    ''')
    recent_apps = cursor.fetchall()
    cursor.execute('''
        SELECT s.branch, COUNT(*) as count
        FROM applications a JOIN students s ON a.student_id=s.user_id
        WHERE a.status="Selected" AND s.branch IS NOT NULL AND s.branch != ""
        GROUP BY s.branch
    ''')
    branch_stats = cursor.fetchall()
    cursor.execute('''
        SELECT COALESCE(c.company_name, 'Unknown') as company_name, COUNT(*) as count
        FROM applications a JOIN jobs j ON a.job_id=j.id
        JOIN companies c ON j.company_id=c.user_id
        WHERE a.status="Selected"
        GROUP BY c.company_name
    ''')
    company_stats = cursor.fetchall()
    cursor.execute('SELECT COUNT(*) FROM applications')
    total_apps = cursor.fetchone()[0] or 1
    placement_rate = round((placements_count / total_apps) * 100, 1)

    return render_template('admin_dashboard.html',
                           students_count=students_count,
                           companies_count=companies_count,
                           placements_count=placements_count,
                           jobs_count=jobs_count,
                           students=students,
                           companies=companies,
                           drives=drives,
                           recent_apps=recent_apps,
                           branch_stats=branch_stats,
                           company_stats=company_stats,
                           placement_rate=placement_rate,
                           ml_available=ML_AVAILABLE,
                           pdf_available=PDF_AVAILABLE,
                           excel_available=EXCEL_AVAILABLE)

@app.route('/admin/verify_company/<int:user_id>', methods=['POST'])
@login_required
def verify_company(user_id):
    if session.get('role') != 'admin':
        return redirect(url_for('index'))
    db = get_db()
    db.execute('UPDATE companies SET verified=1 WHERE user_id=?', (user_id,))
    send_notification(db, user_id, '✅ Your company account has been verified by Admin!', 'success')
    db.commit()
    cursor = db.cursor()
    cursor.execute('SELECT email, name FROM users WHERE id=?', (user_id,))
    u = cursor.fetchone()
    if u:
        send_email(u['email'], 'Company Verified – Nexus Placement Portal',
                   f'Hi {u["name"]},\n\nYour company account has been verified. You can now post jobs!\n\nBest regards,\nNexus Admin')
    flash('Company verified successfully.', 'success')
    return redirect(url_for('admin_dashboard'))

@app.route('/admin/unverify_company/<int:user_id>', methods=['POST'])
@login_required
def unverify_company(user_id):
    if session.get('role') != 'admin':
        return redirect(url_for('index'))
    db = get_db()
    db.execute('UPDATE companies SET verified=0 WHERE user_id=?', (user_id,))
    send_notification(db, user_id, '⚠️ Your company verification has been revoked by Admin.', 'warning')
    db.commit()
    flash('Company verification revoked.', 'warning')
    return redirect(url_for('admin_dashboard'))

@app.route('/admin/delete_user/<int:user_id>', methods=['POST'])
@login_required
def delete_user(user_id):
    if session.get('role') != 'admin':
        return redirect(url_for('index'))
    if user_id == session.get('user_id'):
        flash('You cannot delete your own admin account.', 'error')
        return redirect(url_for('admin_dashboard'))
    db = get_db()
    cursor = db.cursor()
    cursor.execute('SELECT role FROM users WHERE id=?', (user_id,))
    target = cursor.fetchone()
    if target and target['role'] == 'admin':
        flash('Cannot delete an administrator account.', 'error')
        return redirect(url_for('admin_dashboard'))

    # Cascade cleanup for student
    db.execute('DELETE FROM interview_schedule WHERE application_id IN (SELECT id FROM applications WHERE student_id=?)', (user_id,))
    db.execute('DELETE FROM status_history WHERE application_id IN (SELECT id FROM applications WHERE student_id=?)', (user_id,))
    db.execute('DELETE FROM saved_jobs WHERE student_id=?', (user_id,))
    db.execute('DELETE FROM applications WHERE student_id=?', (user_id,))
    db.execute('DELETE FROM students WHERE user_id=?', (user_id,))

    # Cascade cleanup for company
    db.execute('DELETE FROM interview_schedule WHERE application_id IN (SELECT id FROM applications WHERE job_id IN (SELECT id FROM jobs WHERE company_id=?))', (user_id,))
    db.execute('DELETE FROM status_history WHERE application_id IN (SELECT id FROM applications WHERE job_id IN (SELECT id FROM jobs WHERE company_id=?))', (user_id,))
    db.execute('DELETE FROM applications WHERE job_id IN (SELECT id FROM jobs WHERE company_id=?)', (user_id,))
    db.execute('DELETE FROM saved_jobs WHERE job_id IN (SELECT id FROM jobs WHERE company_id=?)', (user_id,))
    db.execute('DELETE FROM jobs WHERE company_id=?', (user_id,))
    db.execute('DELETE FROM company_documents WHERE company_id=?', (user_id,))
    db.execute('DELETE FROM companies WHERE user_id=?', (user_id,))

    # Clean notifications & user
    db.execute('DELETE FROM notifications WHERE user_id=?', (user_id,))
    db.execute('DELETE FROM password_resets WHERE user_id=?', (user_id,))
    db.execute('DELETE FROM users WHERE id=?', (user_id,))
    db.commit()
    flash('User removed successfully.', 'success')
    return redirect(url_for('admin_dashboard'))

@app.route('/admin/create_drive', methods=['POST'])
@login_required
def create_drive():
    if session.get('role') != 'admin':
        return redirect(url_for('index'))
    title             = request.form['title']
    date              = request.form['date']
    venue             = request.form['venue']
    description       = request.form['description']
    min_cgpa          = request.form.get('min_cgpa', 0)
    eligible_branches = request.form.get('eligible_branches', 'All')
    db     = get_db()
    cursor = db.cursor()
    db.execute('''
        INSERT INTO drives (title, date, venue, description, min_cgpa, eligible_branches)
        VALUES (?, ?, ?, ?, ?, ?)
    ''', (title, date, venue, description, min_cgpa, eligible_branches))
    cursor.execute('SELECT id FROM users WHERE role="student"')
    students = cursor.fetchall()
    for s in students:
        send_notification(db, s['id'],
                          f'📢 New Placement Drive: {title} on {date} at {venue}!', 'info')
    db.commit()
    flash(f'Drive "{title}" created and students notified!', 'success')
    return redirect(url_for('admin_dashboard'))

@app.route('/admin/delete_drive/<int:drive_id>', methods=['POST'])
@login_required
def delete_drive(drive_id):
    if session.get('role') != 'admin':
        return redirect(url_for('index'))
    db = get_db()
    db.execute('DELETE FROM drives WHERE id=?', (drive_id,))
    db.commit()
    flash('Drive deleted.', 'success')
    return redirect(url_for('admin_dashboard'))

@app.route('/admin/broadcast', methods=['POST'])
@login_required
def broadcast_notification():
    if session.get('role') != 'admin':
        return redirect(url_for('index'))
    message = request.form['message']
    target  = request.form.get('target', 'all')
    db      = get_db()
    cursor  = db.cursor()
    if target == 'all':
        cursor.execute('SELECT id FROM users WHERE role != "admin"')
    else:
        cursor.execute('SELECT id FROM users WHERE role=?', (target,))
    users = cursor.fetchall()
    for u in users:
        send_notification(db, u['id'], f'📣 Admin: {message}', 'warning')
    db.commit()
    flash(f'Notification sent to {len(users)} user(s).', 'success')
    return redirect(url_for('admin_dashboard'))

# ── Feature 8: Unified Analytics API ──────────────────────────────────────────
@app.route('/admin/chart_data')
@login_required
def chart_data():
    if session.get('role') != 'admin':
        return jsonify({})
    db     = get_db()
    cursor = db.cursor()

    # 1. Branch distribution
    cursor.execute('''
        SELECT s.branch, COUNT(*) as count
        FROM applications a JOIN students s ON a.student_id=s.user_id
        WHERE a.status="Selected" AND s.branch IS NOT NULL AND s.branch != ""
        GROUP BY s.branch
    ''')
    branch_rows = cursor.fetchall()
    branch_labels = [r['branch'] for r in branch_rows]
    branch_data   = [r['count'] for r in branch_rows]
    # Fallback to general students branch distribution if no selected applications yet
    if not branch_labels:
        cursor.execute('SELECT branch, COUNT(*) as count FROM students WHERE branch IS NOT NULL AND branch != "" GROUP BY branch')
        b_fallback = cursor.fetchall()
        branch_labels = [b['branch'] for b in b_fallback]
        branch_data   = [b['count'] for b in b_fallback]

    # 2. Company placements
    cursor.execute('''
        SELECT c.company_name, COUNT(*) as count
        FROM applications a JOIN jobs j ON a.job_id=j.id
        JOIN companies c ON j.company_id=c.user_id
        WHERE a.status="Selected"
        GROUP BY c.company_name
    ''')
    company_rows = cursor.fetchall()
    company_labels = [r['company_name'] for r in company_rows]
    company_data   = [r['count'] for r in company_rows]

    # 3. Monthly trend (last 12 months)
    cursor.execute('''
        SELECT strftime('%Y-%m', applied_at) as month, COUNT(*) as total,
               SUM(CASE WHEN status="Selected" THEN 1 ELSE 0 END) as placed
        FROM applications
        WHERE applied_at IS NOT NULL
        GROUP BY month ORDER BY month DESC LIMIT 12
    ''')
    monthly_rows = list(reversed(cursor.fetchall()))

    # 4. CGPA distribution
    cursor.execute('''
        SELECT
          SUM(CASE WHEN cgpa < 6 THEN 1 ELSE 0 END) as below6,
          SUM(CASE WHEN cgpa >= 6 AND cgpa < 7 THEN 1 ELSE 0 END) as s6to7,
          SUM(CASE WHEN cgpa >= 7 AND cgpa < 8 THEN 1 ELSE 0 END) as s7to8,
          SUM(CASE WHEN cgpa >= 8 AND cgpa < 9 THEN 1 ELSE 0 END) as s8to9,
          SUM(CASE WHEN cgpa >= 9 THEN 1 ELSE 0 END) as above9
        FROM students WHERE cgpa IS NOT NULL
    ''')
    cgpa_row = cursor.fetchone()
    cgpa_counts = [
        (cgpa_row['below6'] or 0) if cgpa_row else 0,
        (cgpa_row['s6to7'] or 0) if cgpa_row else 0,
        (cgpa_row['s7to8'] or 0) if cgpa_row else 0,
        (cgpa_row['s8to9'] or 0) if cgpa_row else 0,
        (cgpa_row['above9'] or 0) if cgpa_row else 0
    ]

    return jsonify({
        'branch':  {'labels': branch_labels, 'data': branch_data},
        'company': {'labels': company_labels, 'data': company_data},
        'monthly': {
            'labels': [r['month'] for r in monthly_rows],
            'total':  [r['total'] for r in monthly_rows],
            'placed': [r['placed'] for r in monthly_rows]
        },
        'cgpa': {
            'labels': ['<6', '6-7', '7-8', '8-9', '9+'],
            'data':   cgpa_counts
        }
    })

# ── Feature 9: ML Placement Prediction ─────────────────────────────────────────
def _build_features(cgpa, branch, skills_str):
    """Return a 1-row numpy array of features."""
    branches = ['CSE', 'IT', 'ECE', 'EEE', 'MECH', 'CIVIL', 'MBA', 'MCA']
    branch_enc = [1 if (branch or '').upper() == b else 0 for b in branches]
    skill_count = len([s.strip() for s in (skills_str or '').split(',') if s.strip()]) if skills_str else 0
    return np.array([[float(cgpa or 0), skill_count] + branch_enc])

def _predict_for_student(db, student):
    """Train quick model on DB and return probability for this student."""
    if not ML_AVAILABLE:
        return None
    cursor = db.cursor()
    cursor.execute('''
        SELECT s.cgpa, s.branch, s.skills, a.status
        FROM students s JOIN applications a ON s.user_id = a.student_id
        WHERE s.cgpa IS NOT NULL
    ''')
    rows = cursor.fetchall()
    if len(rows) < 3:
        # Fallback estimation based on CGPA and skills if insufficient application history
        cgpa_val = float(student.get('cgpa', 0) if hasattr(student, 'get') else getattr(student, 'cgpa', 0) or 0)
        skills_val = str(student.get('skills', '') if hasattr(student, 'get') else getattr(student, 'skills', '') or '')
        skill_count = len([s.strip() for s in skills_val.split(',') if s.strip()])
        # Heuristic estimation between 30% and 95%
        est = min(95.0, max(30.0, (cgpa_val * 8.5) + (skill_count * 2.5)))
        return round(est, 1)

    X, y = [], []
    for r in rows:
        try:
            feats = _build_features(r['cgpa'] or 0, r['branch'] or '', r['skills'] or '')
            X.append(feats[0])
            y.append(1 if r['status'] == 'Selected' else 0)
        except Exception:
            continue
    if len(X) < 3 or len(set(y)) < 2:
        cgpa_val = float(student.get('cgpa', 0) if hasattr(student, 'get') else getattr(student, 'cgpa', 0) or 0)
        skills_val = str(student.get('skills', '') if hasattr(student, 'get') else getattr(student, 'skills', '') or '')
        skill_count = len([s.strip() for s in skills_val.split(',') if s.strip()])
        est = min(95.0, max(30.0, (cgpa_val * 8.5) + (skill_count * 2.5)))
        return round(est, 1)
    try:
        model = LogisticRegression(max_iter=200)
        model.fit(X, y)
        s_cgpa = student.get('cgpa', 0) if hasattr(student, 'get') else getattr(student, 'cgpa', 0)
        s_branch = student.get('branch', '') if hasattr(student, 'get') else getattr(student, 'branch', '')
        s_skills = student.get('skills', '') if hasattr(student, 'get') else getattr(student, 'skills', '')
        feats = _build_features(s_cgpa or 0, s_branch or '', s_skills or '')
        prob  = model.predict_proba(feats)[0][1]
        return round(prob * 100, 1)
    except Exception:
        return None

@app.route('/api/predict_placement', methods=['POST'])
@login_required
def predict_placement():
    if not ML_AVAILABLE:
        return jsonify({'error': 'ML not available'}), 503
    data   = request.get_json() or {}
    cgpa   = float(data.get('cgpa', 0))
    branch = data.get('branch', '')
    skills = data.get('skills', '')
    db     = get_db()
    student_dict = {'cgpa': cgpa, 'branch': branch, 'skills': skills}
    prob = _predict_for_student(db, student_dict)
    if prob is None:
        return jsonify({'probability': None, 'verdict': 'Insufficient data',
                        'message': 'Need more historical placement data to make predictions.'})
    verdict = 'Highly Likely' if prob >= 70 else ('Likely' if prob >= 45 else 'Unlikely')
    return jsonify({'probability': prob, 'verdict': verdict})

# ── Feature 10: PDF / Excel Export ─────────────────────────────────────────────
@app.route('/admin/export/pdf')
@login_required
def export_pdf():
    if session.get('role') != 'admin':
        return redirect(url_for('index'))
    if not PDF_AVAILABLE:
        flash('ReportLab not installed. Run: pip install reportlab', 'error')
        return redirect(url_for('admin_dashboard'))
    db     = get_db()
    cursor = db.cursor()
    cursor.execute('''
        SELECT u.name, u.email, s.branch, s.cgpa, s.skills,
               (SELECT COUNT(*) FROM applications WHERE student_id=u.id AND status="Selected") as placed
        FROM users u JOIN students s ON u.id=s.user_id
        ORDER BY s.cgpa DESC
    ''')
    students = cursor.fetchall()
    cursor.execute('''
        SELECT COALESCE(c.company_name, 'Unknown') as company_name, COUNT(*) as placements
        FROM applications a JOIN jobs j ON a.job_id=j.id
        JOIN companies c ON j.company_id=c.user_id
        WHERE a.status="Selected" GROUP BY c.company_name ORDER BY placements DESC
    ''')
    company_stats = cursor.fetchall()

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=30, bottomMargin=30)
    styles  = getSampleStyleSheet()
    story   = []

    story.append(Paragraph('Nexus Placement Portal – Placement Report', styles['Title']))
    story.append(Paragraph(f'Generated: {datetime.now().strftime("%Y-%m-%d %H:%M")}', styles['Normal']))
    story.append(Spacer(1, 20))

    story.append(Paragraph('Student Placement Summary', styles['Heading2']))
    table_data = [['Name', 'Email', 'Branch', 'CGPA', 'Skills', 'Placed']]
    for s in students:
        table_data.append([
            str(s['name'] or ''), str(s['email'] or ''),
            str(s['branch'] or ''), str(s['cgpa'] or ''),
            str((s['skills'] or '')[:30]), '✓' if s['placed'] else '—'
        ])
    t = Table(table_data, repeatRows=1)
    t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1e40af')),
        ('TEXTCOLOR',  (0,0), (-1,0), colors.white),
        ('FONTNAME',   (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE',   (0,0), (-1,-1), 8),
        ('GRID',       (0,0), (-1,-1), 0.5, colors.grey),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor('#f1f5f9')]),
        ('PADDING',    (0,0), (-1,-1), 4),
    ]))
    story.append(t)
    story.append(Spacer(1, 20))

    story.append(Paragraph('Company-wise Placements', styles['Heading2']))
    cdata = [['Company', 'Placements']] + [[str(r['company_name']), str(r['placements'])] for r in company_stats]
    ct = Table(cdata, repeatRows=1)
    ct.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1e40af')),
        ('TEXTCOLOR',  (0,0), (-1,0), colors.white),
        ('FONTNAME',   (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE',   (0,0), (-1,-1), 9),
        ('GRID',       (0,0), (-1,-1), 0.5, colors.grey),
        ('PADDING',    (0,0), (-1,-1), 5),
    ]))
    story.append(ct)

    doc.build(story)
    buf.seek(0)
    return send_file(buf, mimetype='application/pdf',
                     as_attachment=True,
                     download_name=f'placement_report_{datetime.now().strftime("%Y%m%d")}.pdf')

@app.route('/admin/export/excel')
@login_required
def export_excel():
    if session.get('role') != 'admin':
        return redirect(url_for('index'))
    if not EXCEL_AVAILABLE:
        flash('openpyxl not installed. Run: pip install openpyxl', 'error')
        return redirect(url_for('admin_dashboard'))
    db     = get_db()
    cursor = db.cursor()
    wb = openpyxl.Workbook()

    # Sheet 1: Students
    ws1 = wb.active
    ws1.title = 'Students'
    ws1.append(['Name', 'Email', 'Branch', 'CGPA', 'Skills', 'Phone', 'Applications', 'Placed'])
    cursor.execute('''
        SELECT u.name, u.email, s.branch, s.cgpa, s.skills, s.phone,
               (SELECT COUNT(*) FROM applications WHERE student_id=u.id) as apps,
               (SELECT COUNT(*) FROM applications WHERE student_id=u.id AND status="Selected") as placed
        FROM users u JOIN students s ON u.id=s.user_id ORDER BY s.cgpa DESC
    ''')
    for r in cursor.fetchall():
        ws1.append(list(r))

    # Sheet 2: Companies
    ws2 = wb.create_sheet('Companies')
    ws2.append(['Company Name', 'Email', 'Industry', 'Website', 'Verified', 'Jobs Posted'])
    cursor.execute('''
        SELECT c.company_name, u.email, c.industry, c.website,
               CASE WHEN c.verified=1 THEN 'Yes' ELSE 'No' END,
               (SELECT COUNT(*) FROM jobs WHERE company_id=u.id)
        FROM users u JOIN companies c ON u.id=c.user_id ORDER BY c.company_name
    ''')
    for r in cursor.fetchall():
        ws2.append(list(r))

    # Sheet 3: Applications
    ws3 = wb.create_sheet('Applications')
    ws3.append(['Student', 'Email', 'Branch', 'CGPA', 'Job Title', 'Company', 'Status', 'Applied At', 'Interview Date'])
    cursor.execute('''
        SELECT u.name, u.email, s.branch, s.cgpa, j.title, COALESCE(c.company_name, ''),
               a.status, a.applied_at, a.interview_date
        FROM applications a
        JOIN users u ON a.student_id=u.id
        JOIN students s ON u.id=s.user_id
        JOIN jobs j ON a.job_id=j.id
        LEFT JOIN companies c ON j.company_id=c.user_id
        ORDER BY a.applied_at DESC
    ''')
    for r in cursor.fetchall():
        ws3.append(list(r))

    # Style headers
    header_fill = openpyxl.styles.PatternFill(fill_type='solid', fgColor='1E40AF')
    header_font = openpyxl.styles.Font(color='FFFFFF', bold=True)
    for ws in [ws1, ws2, ws3]:
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
        for column_cells in ws.columns:
            length = max((len(str(c.value or '')) for c in column_cells), default=10)
            ws.column_dimensions[column_cells[0].column_letter].width = min(length + 4, 40)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True,
                     download_name=f'placement_data_{datetime.now().strftime("%Y%m%d")}.xlsx')

if __name__ == '__main__':
    init_db()
    
    # Optional Pyngrok Tunnel Setup
    if os.environ.get('USE_NGROK', '0') == '1':
        NGROK_AUTH_TOKEN = os.environ.get('NGROK_AUTHTOKEN', '')
        try:
            from pyngrok import ngrok, conf
            if NGROK_AUTH_TOKEN:
                conf.get_default().auth_token = NGROK_AUTH_TOKEN
            public_url = ngrok.connect(5000).public_url
            print(f"\n * PUBLIC LINK: {public_url}")
            print(" * Use this link to access your app from anywhere!\n")
        except Exception as e:
            print(f" * Could not start ngrok tunnel: {e}")
        
    app.run(debug=True, host='0.0.0.0', port=5000, use_reloader=False)
