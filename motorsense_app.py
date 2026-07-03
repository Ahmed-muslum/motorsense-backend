"""
MotorSense - Backend لإدارة طلبات الزبائن (ملف واحد فقط)
=========================================================
التشغيل:
    pip install Flask Flask-SQLAlchemy Flask-Cors openpyxl --break-system-packages
    python3 motorsense_app.py

ثم افتح: http://localhost:5000
كلمة المرور الافتراضية: motorsense2026  (غيّرها بالأسفل في ADMIN_PASSWORD)
"""

import os
import json
import io
from functools import wraps
from datetime import datetime

from flask import Flask, request, jsonify, render_template_string, session, redirect, send_file
from flask_sqlalchemy import SQLAlchemy
from flask_cors import CORS
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# ═══════════════════════════════════════════════════════
# الإعدادات — عدّل هذين السطرين
# ═══════════════════════════════════════════════════════
ADMIN_PASSWORD = os.environ.get('ADMIN_PASSWORD', 'motorsense2026')
SECRET_KEY = os.environ.get('SECRET_KEY', 'change-this-secret-key-in-production')

# ═══════════════════════════════════════════════════════
# إعداد التطبيق وقاعدة البيانات
# ═══════════════════════════════════════════════════════
app = Flask(__name__)
app.secret_key = SECRET_KEY

# يستخدم PostgreSQL تلقائياً إذا وُجد متغير DATABASE_URL (على Render)،
# وإلا يستخدم SQLite محلياً (للاختبار على جهازك).
db_url = os.environ.get('DATABASE_URL', 'sqlite:///motorsense.db')
if db_url.startswith('postgres://'):
    # Render يعطي رابطاً بصيغة قديمة، SQLAlchemy يحتاج الصيغة الجديدة
    db_url = db_url.replace('postgres://', 'postgresql://', 1)
app.config['SQLALCHEMY_DATABASE_URI'] = db_url
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)
CORS(app)


class ServiceRequest(db.Model):
    __tablename__ = 'requests'
    id = db.Column(db.Integer, primary_key=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    request_type = db.Column(db.String(20), nullable=False)
    status = db.Column(db.String(20), default='new')
    data = db.Column(db.Text, nullable=False)
    company = db.Column(db.String(200))
    phone = db.Column(db.String(50))
    email = db.Column(db.String(200))
    wilaya = db.Column(db.String(100))

    def to_dict(self):
        return {
            'id': self.id,
            'created_at': self.created_at.strftime('%Y-%m-%d %H:%M'),
            'request_type': self.request_type,
            'status': self.status,
            'company': self.company,
            'phone': self.phone,
            'email': self.email,
            'wilaya': self.wilaya,
            'data': json.loads(self.data),
        }


with app.app_context():
    db.create_all()


# ═══════════════════════════════════════════════════════
# حماية لوحة التحكم
# ═══════════════════════════════════════════════════════
def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('logged_in'):
            return redirect('/login')
        return f(*args, **kwargs)
    return decorated


# ═══════════════════════════════════════════════════════
# القوالب (HTML) — مضمّنة داخل نفس الملف
# ═══════════════════════════════════════════════════════
LOGIN_HTML = """
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<title>تسجيل الدخول — MotorSense</title>
<style>
  *{margin:0;padding:0;box-sizing:border-box;font-family:'Segoe UI',Tahoma,sans-serif}
  body{background:#0a1128;color:#fff;min-height:100vh;display:flex;align-items:center;justify-content:center}
  .box{background:rgba(255,255,255,0.05);border:1px solid rgba(255,255,255,0.1);
    border-radius:16px;padding:2.5rem;width:340px;backdrop-filter:blur(10px)}
  h1{font-size:1.3rem;margin-bottom:.4rem;text-align:center}
  p{color:#8a93a8;font-size:.85rem;text-align:center;margin-bottom:1.5rem}
  input{width:100%;padding:.75rem 1rem;border-radius:10px;border:1px solid rgba(255,255,255,0.15);
    background:rgba(255,255,255,0.05);color:#fff;font-size:.95rem;margin-bottom:1rem}
  input:focus{outline:none;border-color:#2be0c4}
  button{width:100%;padding:.8rem;border:none;border-radius:10px;
    background:linear-gradient(135deg,#2be0c4,#7c7cff);color:#04101f;font-weight:700;
    cursor:pointer;font-size:.95rem}
  .error{background:rgba(239,68,68,0.15);color:#f87171;padding:.6rem;border-radius:8px;
    font-size:.82rem;margin-bottom:1rem;text-align:center}
</style>
</head>
<body>
  <div class="box">
    <h1>لوحة تحكم MotorSense</h1>
    <p>سجّل الدخول لعرض طلبات الزبائن</p>
    {% if error %}<div class="error">{{ error }}</div>{% endif %}
    <form method="POST">
      <input type="password" name="password" placeholder="كلمة المرور" required autofocus>
      <button type="submit">دخول</button>
    </form>
  </div>
</body>
</html>
"""

ADMIN_HTML = """
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<title>لوحة تحكم MotorSense</title>
<style>
  *{margin:0;padding:0;box-sizing:border-box;font-family:'Segoe UI',Tahoma,sans-serif}
  :root{--navy:#0a1128;--card:rgba(255,255,255,0.05);--border:rgba(255,255,255,0.1);
    --cyan:#2be0c4;--muted:#8a93a8;--white:#fff}
  body{background:var(--navy);color:var(--white);min-height:100vh}
  header{display:flex;align-items:center;justify-content:space-between;padding:1.2rem 2rem;
    border-bottom:1px solid var(--border);position:sticky;top:0;background:var(--navy);z-index:10}
  header h1{font-size:1.15rem}
  header h1 span{color:var(--cyan)}
  .logout{color:var(--muted);text-decoration:none;font-size:.85rem;border:1px solid var(--border);
    padding:.4rem 1rem;border-radius:8px}
  .logout:hover{color:#f87171;border-color:#f87171}
  main{padding:1.5rem 2rem}
  .toolbar{display:flex;gap:.75rem;flex-wrap:wrap;align-items:center;margin-bottom:1.25rem}
  .toolbar select, .toolbar input{background:var(--card);border:1px solid var(--border);color:#fff;
    padding:.55rem .9rem;border-radius:9px;font-size:.85rem}
  .toolbar input{flex:1;min-width:180px}
  .btn{background:linear-gradient(135deg,var(--cyan),#7c7cff);color:#04101f;border:none;
    padding:.55rem 1.2rem;border-radius:9px;font-weight:700;font-size:.85rem;cursor:pointer;
    text-decoration:none;display:inline-flex;align-items:center;gap:6px}
  .stats{display:grid;grid-template-columns:repeat(4,1fr);gap:1rem;margin-bottom:1.5rem}
  .stat{background:var(--card);border:1px solid var(--border);border-radius:12px;padding:1rem;text-align:center}
  .stat .num{font-size:1.6rem;font-weight:700;color:var(--cyan)}
  .stat .lbl{font-size:.78rem;color:var(--muted);margin-top:.2rem}
  table{width:100%;border-collapse:collapse;background:var(--card);border-radius:12px;overflow:hidden}
  th,td{padding:.8rem 1rem;text-align:right;font-size:.85rem;border-bottom:1px solid var(--border)}
  th{background:rgba(255,255,255,0.04);color:var(--muted);font-weight:600;font-size:.78rem}
  tr:hover td{background:rgba(255,255,255,0.02)}
  .status-select{background:var(--navy);border:1px solid var(--border);color:#fff;
    padding:.3rem .5rem;border-radius:6px;font-size:.78rem}
  .detail-btn{color:var(--cyan);background:none;border:none;cursor:pointer;font-size:.8rem;text-decoration:underline}
  .del-btn{color:#f87171;background:none;border:none;cursor:pointer;font-size:.8rem;margin-right:.5rem}
  .empty{text-align:center;padding:3rem;color:var(--muted)}
  .modal-bg{display:none;position:fixed;inset:0;background:rgba(0,0,0,0.6);z-index:50;
    align-items:center;justify-content:center}
  .modal{background:#0f1a3a;border:1px solid var(--border);border-radius:14px;padding:1.5rem;
    max-width:500px;width:90%;max-height:80vh;overflow-y:auto}
  .modal h3{margin-bottom:1rem;color:var(--cyan)}
  .modal .row{display:flex;justify-content:space-between;padding:.5rem 0;border-bottom:1px solid var(--border);font-size:.85rem;gap:1rem}
  .modal .row b{color:var(--muted);font-weight:400}
  .modal-close{margin-top:1rem;width:100%}
</style>
</head>
<body>
  <header>
    <h1>لوحة تحكم <span>MotorSense</span></h1>
    <a href="/logout" class="logout">تسجيل خروج</a>
  </header>
  <main>
    <div class="stats" id="stats"></div>
    <div class="toolbar">
      <select id="f-status" onchange="load()">
        <option value="all">كل الحالات</option>
        <option value="new">جديد</option>
        <option value="in_progress">قيد المعالجة</option>
        <option value="done">منتهي</option>
        <option value="cancelled">ملغى</option>
      </select>
      <select id="f-type" onchange="load()">
        <option value="all">كل الأنواع</option>
        <option value="field">زيارة ميدانية</option>
        <option value="csv">إرسال CSV</option>
      </select>
      <input id="f-search" type="text" placeholder="بحث بالشركة / الهاتف / الإيميل..." oninput="debouncedLoad()">
      <a class="btn" id="export-btn" href="#">⬇ تصدير Excel</a>
    </div>
    <table>
      <thead>
        <tr><th>التاريخ</th><th>النوع</th><th>الشركة</th><th>الهاتف</th><th>الولاية</th><th>الحالة</th><th></th></tr>
      </thead>
      <tbody id="tbody"></tbody>
    </table>
    <div id="empty" class="empty" style="display:none">لا توجد طلبات مطابقة</div>
  </main>
  <div class="modal-bg" id="modal-bg">
    <div class="modal" id="modal-content"></div>
  </div>
<script>
const statusLabels = {new:'جديد', in_progress:'قيد المعالجة', done:'منتهي', cancelled:'ملغى'};
const typeLabels = {field:'زيارة ميدانية', csv:'إرسال CSV'};
let allData = [];

async function load() {
  const status = document.getElementById('f-status').value;
  const type = document.getElementById('f-type').value;
  const search = document.getElementById('f-search').value;
  const params = new URLSearchParams({status, type, search});
  document.getElementById('export-btn').href = '/api/export?' + params.toString();
  const res = await fetch('/api/requests?' + params.toString());
  allData = await res.json();
  render();
}

let debounceTimer;
function debouncedLoad() { clearTimeout(debounceTimer); debounceTimer = setTimeout(load, 350); }

function render() {
  const tbody = document.getElementById('tbody');
  const empty = document.getElementById('empty');
  tbody.innerHTML = '';
  empty.style.display = allData.length === 0 ? 'block' : 'none';

  const counts = {new:0, in_progress:0, done:0, cancelled:0};
  allData.forEach(r => counts[r.status] = (counts[r.status]||0) + 1);
  document.getElementById('stats').innerHTML = `
    <div class="stat"><div class="num">${allData.length}</div><div class="lbl">الإجمالي</div></div>
    <div class="stat"><div class="num">${counts.new}</div><div class="lbl">جديد</div></div>
    <div class="stat"><div class="num">${counts.in_progress}</div><div class="lbl">قيد المعالجة</div></div>
    <div class="stat"><div class="num">${counts.done}</div><div class="lbl">منتهي</div></div>
  `;

  allData.forEach(r => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${r.created_at}</td>
      <td>${typeLabels[r.request_type]||r.request_type}</td>
      <td>${r.company||'—'}</td>
      <td>${r.phone||'—'}</td>
      <td>${r.wilaya||'—'}</td>
      <td>
        <select class="status-select" onchange="updateStatus(${r.id}, this.value)">
          ${Object.keys(statusLabels).map(s=>`<option value="${s}" ${s===r.status?'selected':''}>${statusLabels[s]}</option>`).join('')}
        </select>
      </td>
      <td>
        <button class="detail-btn" onclick="showDetail(${r.id})">تفاصيل</button>
        <button class="del-btn" onclick="deleteReq(${r.id})">حذف</button>
      </td>
    `;
    tbody.appendChild(tr);
  });
}

async function updateStatus(id, status) {
  await fetch(`/api/requests/${id}/status`, {
    method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({status})
  });
  load();
}

async function deleteReq(id) {
  if (!confirm('هل تريد حذف هذا الطلب نهائياً؟')) return;
  await fetch(`/api/requests/${id}`, {method:'DELETE'});
  load();
}

function showDetail(id) {
  const r = allData.find(x => x.id === id);
  if (!r) return;
  const rows = Object.entries(r.data).map(([k,v]) => `<div class="row"><b>${k}</b><span>${v}</span></div>`).join('');
  document.getElementById('modal-content').innerHTML = `
    <h3>تفاصيل الطلب #${r.id}</h3>${rows}
    <button class="btn modal-close" onclick="closeModal()">إغلاق</button>
  `;
  document.getElementById('modal-bg').style.display = 'flex';
}
function closeModal() { document.getElementById('modal-bg').style.display = 'none'; }
document.getElementById('modal-bg').addEventListener('click', e => { if (e.target.id === 'modal-bg') closeModal(); });

load();
setInterval(load, 30000);
</script>
</body>
</html>
"""


# ═══════════════════════════════════════════════════════
# المسارات (Routes)
# ═══════════════════════════════════════════════════════
@app.route('/login', methods=['GET', 'POST'])
def login():
    error = None
    if request.method == 'POST':
        pwd = request.form.get('password', '')
        if pwd == ADMIN_PASSWORD:
            session['logged_in'] = True
            return redirect('/admin')
        error = 'كلمة المرور غير صحيحة'
    return render_template_string(LOGIN_HTML, error=error)


@app.route('/logout')
def logout():
    session.pop('logged_in', None)
    return redirect('/login')


@app.route('/api/submit', methods=['POST'])
def submit_request():
    payload = request.get_json(force=True, silent=True)
    if not payload:
        return jsonify({'ok': False, 'error': 'بيانات غير صالحة'}), 400

    req_type = 'field' if 'زيارة ميدانية' in str(payload.get('🔧 نوع الخدمة / Service', '')) else 'csv'

    new_req = ServiceRequest(
        request_type=req_type,
        data=json.dumps(payload, ensure_ascii=False),
        company=payload.get('🏢 الشركة / Société', ''),
        phone=payload.get('📞 الهاتف / Téléphone', ''),
        email=payload.get('📧 الإيميل / Email', ''),
        wilaya=payload.get('📍 الولاية / Wilaya', ''),
    )
    db.session.add(new_req)
    db.session.commit()
    return jsonify({'ok': True, 'id': new_req.id}), 200


@app.route('/api/requests', methods=['GET'])
@login_required
def get_requests():
    query = ServiceRequest.query

    status = request.args.get('status')
    if status and status != 'all':
        query = query.filter_by(status=status)

    req_type = request.args.get('type')
    if req_type and req_type != 'all':
        query = query.filter_by(request_type=req_type)

    search = request.args.get('search')
    if search:
        like = f'%{search}%'
        query = query.filter(
            (ServiceRequest.company.like(like)) |
            (ServiceRequest.phone.like(like)) |
            (ServiceRequest.email.like(like)) |
            (ServiceRequest.wilaya.like(like))
        )

    items = query.order_by(ServiceRequest.created_at.desc()).all()
    return jsonify([r.to_dict() for r in items])


@app.route('/api/requests/<int:req_id>/status', methods=['POST'])
@login_required
def update_status(req_id):
    r = ServiceRequest.query.get_or_404(req_id)
    new_status = request.get_json().get('status')
    if new_status not in ['new', 'in_progress', 'done', 'cancelled']:
        return jsonify({'ok': False, 'error': 'حالة غير صالحة'}), 400
    r.status = new_status
    db.session.commit()
    return jsonify({'ok': True})


@app.route('/api/requests/<int:req_id>', methods=['DELETE'])
@login_required
def delete_request(req_id):
    r = ServiceRequest.query.get_or_404(req_id)
    db.session.delete(r)
    db.session.commit()
    return jsonify({'ok': True})


@app.route('/api/export', methods=['GET'])
@login_required
def export_excel():
    query = ServiceRequest.query

    status = request.args.get('status')
    if status and status != 'all':
        query = query.filter_by(status=status)

    req_type = request.args.get('type')
    if req_type and req_type != 'all':
        query = query.filter_by(request_type=req_type)

    items = query.order_by(ServiceRequest.created_at.desc()).all()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'الطلبات'
    ws.sheet_view.rightToLeft = True

    status_labels = {'new': 'جديد', 'in_progress': 'قيد المعالجة', 'done': 'منتهي', 'cancelled': 'ملغى'}
    type_labels = {'field': 'زيارة ميدانية', 'csv': 'إرسال CSV'}

    headers = ['التاريخ', 'النوع', 'الحالة', 'الشركة', 'الهاتف', 'الإيميل', 'الولاية']
    ws.append(headers)
    header_fill = PatternFill(start_color='1e3a8a', end_color='1e3a8a', fill_type='solid')
    for cell in ws[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')

    for r in items:
        ws.append([
            r.created_at.strftime('%Y-%m-%d %H:%M'),
            type_labels.get(r.request_type, r.request_type),
            status_labels.get(r.status, r.status),
            r.company or '',
            r.phone or '',
            r.email or '',
            r.wilaya or '',
        ])

    for col in ws.columns:
        max_len = max(len(str(c.value)) if c.value else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = max(12, max_len + 4)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    return send_file(
        buf, as_attachment=True, download_name='motorsense_requests.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/admin')
@login_required
def admin():
    return render_template_string(ADMIN_HTML)


@app.route('/')
def index():
    return redirect('/admin')


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
