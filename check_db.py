import sqlite3

def check_jobs():
    try:
        conn = sqlite3.connect('placement.db')
        conn.row_factory = sqlite3.Row
        cursor = conn.cursor()
        cursor.execute('SELECT * FROM jobs')
        jobs = cursor.fetchall()
        print(f"Total jobs in DB: {len(jobs)}")
        for job in jobs:
            print(dict(job))
        conn.close()
    except Exception as e:
        print(f"Error: {e}")

if __name__ == "__main__":
    check_jobs()
