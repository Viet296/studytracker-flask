from flask import Flask, render_template, request, jsonify, send_file
import sqlite3
from datetime import datetime, date
import io
from openpyxl import Workbook

DB = 'study_reports.db'
app = Flask(__name__)

def init_db():
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS reports (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT,
            date TEXT,
            count INTEGER
        )
    ''')
    conn.commit()
    conn.close()

def query_db(query, args=(), one=False):
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute(query, args)
    rv = cur.fetchall()
    conn.commit()
    conn.close()
    return (rv[0] if rv else None) if one else rv

init_db()

def iso_year_week(d):
    return d.isocalendar()[0], d.isocalendar()[1]

def get_year_month(d):
    return d.year, d.month

@app.route('/')
def index():
    today = date.today().isoformat()
    return render_template('index.html', today=today)

@app.route('/submit', methods=['POST'])
def submit():
    name = request.form.get('name', '').strip()
    try:
        count = int(request.form.get('count', '0'))
    except ValueError:
        return jsonify({'status': 'error', 'message': 'Số lần học không hợp lệ.'}), 400
    if not name:
        return jsonify({'status': 'error', 'message': 'Vui lòng nhập tên.'}), 400
    d = date.today().isoformat()
    row = query_db('SELECT id, count FROM reports WHERE name = ? AND date = ?', (name, d), one=True)
    if row:
        new_count = (row['count'] or 0) + count
        conn = sqlite3.connect(DB)
        c = conn.cursor()
        c.execute('UPDATE reports SET count = ? WHERE id = ?', (new_count, row['id']))
        conn.commit()
        conn.close()
    else:
        conn = sqlite3.connect(DB)
        c = conn.cursor()
        c.execute('INSERT INTO reports (name, date, count) VALUES (?, ?, ?)', (name, d, count))
        conn.commit()
        conn.close()
    return jsonify({'status': 'ok', 'message': 'Đã lưu.'})

@app.route('/report')
def report():
    mode = request.args.get('mode', 'day')
    date_str = request.args.get('date', date.today().isoformat())
    name_filter = request.args.get('name', '').strip()
    try:
        ref_date = datetime.strptime(date_str, '%Y-%m-%d').date()
    except Exception:
        ref_date = date.today()
    sessions = []
    if mode == 'day':
        sessions = [dict(r) for r in query_db('SELECT * FROM reports WHERE date = ?', (ref_date.isoformat(),))]
        if name_filter:
            sessions = [s for s in sessions if s['name'] == name_filter]
    elif mode == 'week':
        y, w = iso_year_week(ref_date)
        rows = [dict(r) for r in query_db('SELECT * FROM reports')]
        for r in rows:
            d = datetime.strptime(r['date'], '%Y-%m-%d').date()
            if iso_year_week(d) == (y, w):
                if name_filter and r['name'] != name_filter:
                    continue
                sessions.append(r)
    elif mode == 'month':
        y, m = get_year_month(ref_date)
        rows = [dict(r) for r in query_db('SELECT * FROM reports')]
        for r in rows:
            d = datetime.strptime(r['date'], '%Y-%m-%d').date()
            if (d.year, d.month) == (y, m):
                if name_filter and r['name'] != name_filter:
                    continue
                sessions.append(r)
    by_day = {}
    for s in sessions:
        by_day.setdefault(s['date'], 0)
        by_day[s['date']] += s['count'] or 0
    total = sum(s['count'] or 0 for s in sessions)
    names = sorted({s['name'] for s in query_db('SELECT name FROM reports')})
    return render_template('report.html', mode=mode, ref_date=ref_date, by_day=by_day, sessions=sessions, total=total, name_filter=name_filter, names=names)

@app.route('/export', methods=['GET'])
def export():
    mode = request.args.get('mode', 'day')
    date_str = request.args.get('date', date.today().isoformat())
    name_filter = request.args.get('name', '').strip()
    try:
        ref_date = datetime.strptime(date_str, '%Y-%m-%d').date()
    except Exception:
        ref_date = date.today()
    sessions = []
    if mode == 'day':
        sessions = [dict(r) for r in query_db('SELECT * FROM reports WHERE date = ?', (ref_date.isoformat(),))]
        if name_filter:
            sessions = [s for s in sessions if s['name'] == name_filter]
    elif mode == 'week':
        y, w = iso_year_week(ref_date)
        rows = [dict(r) for r in query_db('SELECT * FROM reports')]
        for r in rows:
            d = datetime.strptime(r['date'], '%Y-%m-%d').date()
            if iso_year_week(d) == (y, w):
                if name_filter and r['name'] != name_filter:
                    continue
                sessions.append(r)
    elif mode == 'month':
        y, m = get_year_month(ref_date)
        rows = [dict(r) for r in query_db('SELECT * FROM reports')]
        for r in rows:
            d = datetime.strptime(r['date'], '%Y-%m-%d').date()
            if (d.year, d.month) == (y, m):
                if name_filter and r['name'] != name_filter:
                    continue
                sessions.append(r)
    wb = Workbook()
    ws = wb.active
    ws.title = 'Dữ liệu'
    ws.append(['Tên', 'Ngày', 'Số lần học'])
    for s in sorted(sessions, key=lambda x: (x['date'], x['name'])):
        ws.append([s['name'], s['date'], s['count'] or 0])
    totals = {}
    for s in sessions:
        totals[s['name']] = totals.get(s['name'], 0) + (s['count'] or 0)
    ws2 = wb.create_sheet('Tổng theo người')
    ws2.append(['Tên', 'Tổng số lần học'])
    for name, tot in sorted(totals.items(), key=lambda x: x[0]):
        ws2.append([name, tot])
    if mode == 'day':
        filename = f'BaoCao_{ref_date.isoformat()}.xlsx'
    elif mode == 'week':
        y, w = iso_year_week(ref_date)
        filename = f'BaoCao_{y}_Tuan{w:02d}.xlsx'
    else:
        y, m = get_year_month(ref_date)
        filename = f'BaoCao_{y}_{m:02d}.xlsx'
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return send_file(bio, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', as_attachment=True, download_name=filename)

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
