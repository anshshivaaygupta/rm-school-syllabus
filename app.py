from flask import Flask, render_template, request, jsonify, send_file, redirect, url_for
import json, os, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

# ─── Database: MongoDB (cloud) OR JSON (local fallback) ───────────────────────
MONGO_URI = os.environ.get('MONGO_URI', '')   # set this in Render env vars

if MONGO_URI:
    from pymongo import MongoClient
    client = MongoClient(MONGO_URI)
    db     = client['rmschool']
    col    = db['syllabus']
    USE_MONGO = True
    print("[DB] Using MongoDB Atlas")
else:
    DATA_FILE = os.path.join(os.path.dirname(__file__), 'data', 'submissions.json')
    os.makedirs(os.path.dirname(DATA_FILE), exist_ok=True)
    if not os.path.exists(DATA_FILE):
        json.dump([], open(DATA_FILE, 'w'))
    USE_MONGO = False
    print("[DB] Using local JSON file")

# ─── Subject mapping ──────────────────────────────────────────────────────────
SUBJECTS = {
    'primary':   ['English', 'Hindi', 'Mathematics', 'E.V.S.',
                  'Sanskrit / Urdu', 'A.I.', 'G.K.'],
    'middle':    ['English', 'Hindi', 'Mathematics',
                  'Science (Phy + Che + Bio)',
                  'S.St. (His + Pol + Geo + Eco)',
                  'Sanskrit / Urdu', 'A.I.', 'G.K.'],
    'secondary': ['English', 'Hindi', 'Mathematics',
                  'Science (Phy + Che + Bio)',
                  'S.St. (His + Pol + Geo + Eco)', 'A.I.'],
}

def get_group(cls):
    if cls in ['I','II','III','IV','V']:    return 'primary'
    elif cls in ['VI','VII','VIII']:         return 'middle'
    else:                                    return 'secondary'

# ─── DB helpers ───────────────────────────────────────────────────────────────
def load_data():
    if USE_MONGO:
        docs = list(col.find({}, {'_id': 0}))
        return docs
    with open(DATA_FILE) as f:
        return json.load(f)

def save_entry(entry):
    if USE_MONGO:
        # upsert: same class+section+exam+subject → overwrite
        col.replace_one(
            {'class': entry['class'], 'section': entry['section'],
             'exam':  entry['exam'],  'subject': entry['subject']},
            entry, upsert=True)
    else:
        data = load_data()
        data = [d for d in data
                if not (d['class']   == entry['class']   and
                        d['section'] == entry['section']  and
                        d['exam']    == entry['exam']     and
                        d.get('subject') == entry.get('subject'))]
        data.append(entry)
        with open(DATA_FILE, 'w') as f:
            json.dump(data, f, indent=2)

def delete_entry_by_idx(idx):
    data = load_data()
    if USE_MONGO:
        if 0 <= idx < len(data):
            e = data[idx]
            col.delete_one({'class': e['class'], 'section': e['section'],
                            'exam':  e['exam'],  'subject': e.get('subject','')})
    else:
        if 0 <= idx < len(data):
            data.pop(idx)
            with open(DATA_FILE, 'w') as f:
                json.dump(data, f, indent=2)

# ─── Routes ───────────────────────────────────────────────────────────────────
@app.route('/')
def index():
    return render_template('form.html')

@app.route('/subjects/<cls>')
def get_subjects(cls):
    group = get_group(cls)
    return jsonify(SUBJECTS[group])

@app.route('/submit', methods=['POST'])
def submit():
    payload = request.get_json()
    payload['submitted_at'] = datetime.datetime.now().strftime('%d-%b-%Y %H:%M')
    save_entry(payload)
    return jsonify({'status': 'ok'})

@app.route('/admin')
def admin():
    data = load_data()
    return render_template('admin.html', submissions=data)

@app.route('/admin/download')
def download_excel():
    data     = load_data()
    exam_filter = request.args.get('exam', '')
    if exam_filter:
        data = [d for d in data if d.get('exam') == exam_filter]

    wb = Workbook()
    ws = wb.active
    ws.title = "Syllabus Submissions"

    thin = Side(style='thin', color='AAAAAA')
    brd  = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr  = Alignment(horizontal='center', vertical='center', wrap_text=True)
    lft  = Alignment(horizontal='left',   vertical='top',    wrap_text=True)

    ws.merge_cells('A1:G1')
    t = ws['A1']
    t.value = f'R M PUBLIC SCHOOL — Syllabus Report  {exam_filter or "(All Exams)"}'
    t.font  = Font(bold=True, size=13, name='Calibri', color='FFFFFF')
    t.fill  = PatternFill(start_color='1F3864', end_color='1F3864', fill_type='solid')
    t.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 28

    headers = ['CLASS','SECTION','EXAM','SUBJECT',
               'SYLLABUS / CHAPTERS','ADDITIONAL TOPICS','SUBMITTED AT']
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=c)
        cell.value = h
        cell.font  = Font(bold=True, size=10, name='Calibri', color='FFFFFF')
        cell.fill  = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
        cell.alignment = ctr; cell.border = brd
    ws.row_dimensions[2].height = 22

    COLORS = ['F5F8FF', 'FFFFFF']
    for r, row in enumerate(data, 3):
        ws.row_dimensions[r].height = 50
        vals = [row.get('class',''), row.get('section',''), row.get('exam',''),
                row.get('subject',''), row.get('syllabus',''),
                row.get('additional',''), row.get('submitted_at','')]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c)
            cell.value = v; cell.border = brd
            cell.fill = PatternFill(start_color=COLORS[r%2],
                                    end_color=COLORS[r%2], fill_type='solid')
            cell.alignment = lft if c >= 5 else ctr
            cell.font = Font(name='Calibri', size=10)

    for c, w in enumerate([8,9,14,22,45,35,18], 1):
        ws.column_dimensions[get_column_letter(c)].width = w

    import tempfile
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
    wb.save(tmp.name)
    return send_file(tmp.name, as_attachment=True,
                     download_name='Syllabus_Report.xlsx')

@app.route('/admin/delete/<int:idx>', methods=['POST'])
def delete_entry(idx):
    delete_entry_by_idx(idx)
    return redirect(url_for('admin'))

if __name__ == '__main__':
    import socket
    try:
        local_ip = socket.gethostbyname(socket.gethostname())
    except:
        local_ip = '127.0.0.1'
    print(f"\n{'='*55}")
    print(f"  R M PUBLIC SCHOOL -- Syllabus Collection App")
    print(f"{'='*55}")
    print(f"  Local  : http://127.0.0.1:5000")
    print(f"  Network: http://{local_ip}:5000")
    print(f"  Admin  : http://{local_ip}:5000/admin")
    print(f"{'='*55}\n")
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
