import sqlite3
from flask import g, current_app

DATABASE = 'placement.db'

def get_db():
    db = getattr(g, '_database', None)
    if db is None:
        db = g._database = sqlite3.connect(DATABASE)
        db.row_factory = sqlite3.Row
    return db

def init_db(app=None):
    from app import init_db as app_init_db
    app_init_db()
