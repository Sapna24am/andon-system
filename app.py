from config import ProductionConfig, ShiftConfig, QualityConfig, AIConfig, ChartConfig, NotificationConfig, UploadConfig
from flask import Flask, render_template, request, redirect, url_for, session, jsonify, flash
from flask_socketio import SocketIO, emit
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from datetime import datetime, timedelta
from flask import send_from_directory
from flask import flash
from flask import Response
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io
import csv
import os
import pytz 

# ==================== TIMEZONE CONFIG (DEFINISI SATU KALI SAJA) ====================
WIB_TIMEZONE = pytz.timezone('Asia/Jakarta')

def get_wib_now():
    """Helper function to get current time in WIB"""
    return datetime.now(WIB_TIMEZONE)

def format_wib(utc_datetime, format_str='%Y-%m-%d %H:%M:%S'):
    """Format datetime to WIB string"""
    if utc_datetime is None:
        return '-'
    # If datetime is naive (no timezone), assume it's already WIB
    if utc_datetime.tzinfo is None:
        # Datetime sudah dalam WIB, langsung format saja
        return utc_datetime.strftime(format_str)
    wib_time = utc_datetime.astimezone(WIB_TIMEZONE)
    return wib_time.strftime(format_str)

# ==================== APP CONFIGURATION ====================
app = Flask(__name__)
app.config['SECRET_KEY'] = os.getenv('SECRET_KEY', 'andon_super_secret_2026_production_2026')
basedir = os.path.abspath(os.path.dirname(__file__))
instance_dir = os.path.join(basedir, 'instance')
os.makedirs(instance_dir, exist_ok=True)

# ==================== UPLOAD PROOF ====================
UPLOAD_FOLDER = os.path.join(basedir, 'uploads')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max

def allowed_file(filename):
    return filename and '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in {'png', 'jpg', 'jpeg', 'gif', 'webp', 'mp4'}

app.config['SQLALCHEMY_DATABASE_URI'] = f'sqlite:///{os.path.join(instance_dir, "andon.db")}'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)
socketio = SocketIO(app, cors_allowed_origins="*", async_mode='eventlet')

# ==================== CONTEXT PROCESSOR FOR BASE TEMPLATE ====================
@app.context_processor
def inject_maintenance_status():
    """Inject maintenance line status for sidebar lights"""
    from datetime import date
    from sqlalchemy import func
    
    def get_line_status_count(line_name):
        """Return status and count for a line"""
        open_count = Report.query.filter_by(line=line_name, status='open').count()
        in_progress_count = Report.query.filter_by(line=line_name, status='in_progress').count()
        
        if open_count > 0:
            return 'red', open_count
        elif in_progress_count > 0:
            return 'yellow', in_progress_count
        return 'green', 0
    
    # Maintenance lines
    prep_status, prep_count = get_line_status_count('Preparation')
    rf_status, rf_count = get_line_status_count('RF')
    finish_status, finish_count = get_line_status_count('Finish')
    support_status, support_count = get_line_status_count('Support Production Line')
    
    # ==================== TAMBAHKAN UNTUK QC ====================
    qc_open = QCReport.query.filter(QCReport.status == 'open').count()
    qc_corrected = QCReport.query.filter(QCReport.status == 'corrected').count()
    qc_count = qc_open + qc_corrected
    qc_status = 'red' if qc_open > 0 else ('yellow' if qc_corrected > 0 else 'green')
    
    # ==================== TAMBAHKAN UNTUK R&D ====================
    rnd_open = Report.query.filter(Report.line == 'RnD', Report.status == 'open').count()
    rnd_progress = Report.query.filter(Report.line == 'RnD', Report.status == 'in_progress').count()
    rnd_count = rnd_open + rnd_progress
    rnd_status = 'red' if rnd_open > 0 else ('yellow' if rnd_progress > 0 else 'green')
    
    # ==================== TAMBAHKAN UNTUK SAFETY ====================
    safety_open = Report.query.filter(Report.line == 'Safety', Report.status == 'open').count()
    safety_progress = Report.query.filter(Report.line == 'Safety', Report.status == 'in_progress').count()
    safety_count = safety_open + safety_progress
    safety_status = 'red' if safety_open > 0 else ('yellow' if safety_progress > 0 else 'green')
    
    # Preventive stats
    today = date.today()
    tasks = PreventiveTask.query.all()
    preventive_overdue = sum(1 for t in tasks if t.next_due_date and t.next_due_date < today and t.status != 'completed')
    preventive_today = sum(1 for t in tasks if t.next_due_date and t.next_due_date == today and t.status != 'completed')
    
    # ==================== TOTAL SUPPORT CENTER BADGE ====================
    total_support_badges = prep_count + rf_count + finish_count + support_count + qc_count + rnd_count + safety_count
    
    return {
        # Maintenance lines
        'prep_status': prep_status,
        'prep_count': prep_count,
        'rf_status': rf_status,
        'rf_count': rf_count,
        'finish_status': finish_status,
        'finish_count': finish_count,
        'support_status': support_status,
        'support_count': support_count,
        # QC
        'qc_status': qc_status,
        'qc_count': qc_count,
        # R&D
        'rnd_status': rnd_status,
        'rnd_count': rnd_count,
        # Safety
        'safety_status': safety_status,
        'safety_count': safety_count,
        # Preventive
        'preventive_overdue': preventive_overdue,
        'preventive_today': preventive_today,
        # Total for Support Center
        'total_support_badges': total_support_badges
    }

# ==================== SERVE UPLOADS (FINAL FIXED) ====================
@app.route('/uploads/<filename>')
def uploaded_file(filename):
    if not filename:
        return "No file", 404
    try:
        return send_from_directory(app.config['UPLOAD_FOLDER'], filename)
    except:
        return "Image not found", 404

# ==================== MODELS ====================

class User(db.Model):
    """Tabel untuk menyimpan data user / akun login"""
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password_hash = db.Column(db.String(256), nullable=False)
    role = db.Column(db.String(20), default='production')   # production, maintenance, rnd, qc, top_management


class Division(db.Model):
    """Tabel untuk divisi (Maintenance, QC, R&D, Safety, Production)"""
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(50), unique=True, nullable=False)
    icon = db.Column(db.String(10), nullable=False)
    current_status = db.Column(db.String(20), default='green')  # green, yellow, red


class Machine(db.Model):
    """Tabel mesin-mesin produksi"""
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    code = db.Column(db.String(50), unique=True, nullable=False)
    location = db.Column(db.String(100), nullable=True)
    status = db.Column(db.String(20), default='green')   # green, yellow, red


class Report(db.Model):
    """Tabel utama untuk semua tiket Andon (Maintenance, R&D, Safety, dll)"""
    
    id = db.Column(db.Integer, primary_key=True)
    division_id = db.Column(db.Integer, db.ForeignKey('division.id'), nullable=False)
    ticket_code = db.Column(db.String(30), unique=True, nullable=True)

    # ==================== FIELD UMUM (Digunakan oleh semua divisi) ====================
    title = db.Column(db.String(200), nullable=False)
    description = db.Column(db.Text, nullable=True)
    reporter_name = db.Column(db.String(100), nullable=True)
    reporter_nik = db.Column(db.String(20), nullable=True)
    status = db.Column(db.String(20), default='open')          # open, in_progress, resolved
    timestamp = db.Column(db.DateTime, default=lambda: datetime.now(WIB_TIMEZONE))
    line = db.Column(db.String(50), nullable=True)             # Contoh: Preparation, RF, Finish, Safety
    machine_code = db.Column(db.String(50), nullable=True)
    location = db.Column(db.String(200), nullable=True)        # Lokasi kejadian (penting untuk Safety)
    photo = db.Column(db.String(255), nullable=True)           # Bukti foto

    # ==================== FIELD KHUSUS MAINTENANCE ====================
    assigned_to = db.Column(db.String(100), nullable=True)
    assigned_nik = db.Column(db.String(20), nullable=True)
    assigned_at = db.Column(db.DateTime, nullable=True)
    completed_by = db.Column(db.String(100), nullable=True)
    completed_nik = db.Column(db.String(20), nullable=True)
    completed_at = db.Column(db.DateTime, nullable=True)
    resolution_notes = db.Column(db.Text, nullable=True)

    # ==================== FIELD KHUSUS R&D ====================
    claimed_by = db.Column(db.String(100), nullable=True)
    claimed_nik = db.Column(db.String(20), nullable=True)
    claimed_at = db.Column(db.DateTime, nullable=True)
    action_title = db.Column(db.String(200), nullable=True)      # Judul tindakan/solusi
    solution_description = db.Column(db.Text, nullable=True)     # Deskripsi solusi lengkap
    response_notes = db.Column(db.Text, nullable=True)

    # ==================== FIELD KHUSUS SAFETY ====================
    severity = db.Column(db.String(20), nullable=True)            # Low, Medium, High, Critical
    corrective_action = db.Column(db.Text, nullable=True)
    follow_up_date = db.Column(db.DateTime, nullable=True)
    is_sensitive = db.Column(db.Boolean, default=False)
    corrective_document = db.Column(db.String(255), nullable=True)

    # ==================== FIELD KHUSUS QC ====================
    target_department = db.Column(db.String(50), nullable=True)
    correction_notes = db.Column(db.Text, nullable=True)
    corrected_by = db.Column(db.String(100), nullable=True)
    corrected_by_nik = db.Column(db.String(20), nullable=True)
    corrected_at = db.Column(db.DateTime, nullable=True)


# ==================== MODEL KHUSUS QC (Terpisah) ====================
class QCReport(db.Model):
    """Tabel khusus untuk laporan QC (karena workflownya berbeda)"""
    id = db.Column(db.Integer, primary_key=True)
    ticket_code = db.Column(db.String(30), unique=True, nullable=False)
    qc_name = db.Column(db.String(100), nullable=False)
    qc_nik = db.Column(db.String(20), nullable=False)
    target_department = db.Column(db.String(50), nullable=False)
    issue_type = db.Column(db.String(100), nullable=False)
    description = db.Column(db.Text, nullable=False)
    photo = db.Column(db.String(255), nullable=True)
    status = db.Column(db.String(30), default='open')
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    corrected_by = db.Column(db.String(100), nullable=True)
    corrected_by_nik = db.Column(db.String(20), nullable=True)
    correction_notes = db.Column(db.Text, nullable=True)
    corrected_at = db.Column(db.DateTime, nullable=True)
    approved_by = db.Column(db.String(100), nullable=True)
    approved_by_nik = db.Column(db.String(20), nullable=True)
    approved_at = db.Column(db.DateTime, nullable=True)
    approval_notes = db.Column(db.Text, nullable=True)

# ==================== PRODUCTION MW4 MODEL ====================
class ProductionRecord(db.Model):
    __tablename__ = 'production_records'
    id = db.Column(db.Integer, primary_key=True)
    date = db.Column(db.String(20), nullable=False)
    shift = db.Column(db.String(10), nullable=False)
    hour = db.Column(db.String(20), nullable=False)
    
    # Operator & Buyer
    operator_name = db.Column(db.String(100), nullable=True)
    operator_nik = db.Column(db.String(50), nullable=True)
    buyer = db.Column(db.String(50), nullable=True)
    
    # Dimensi Produk
    length_feet = db.Column(db.Float, default=0)
    width_mm = db.Column(db.Float, default=300)
    thickness_mm = db.Column(db.Float, default=0)
    
    # Produksi
    target_container = db.Column(db.Float, default=0)
    quantity_ok = db.Column(db.Float, default=0)
    quantity_ng = db.Column(db.Float, default=0)
    
    # Hasil Perhitungan
    volume_per_pcs = db.Column(db.Float, default=0)
    input_cubic = db.Column(db.Float, default=0)
    output_cubic = db.Column(db.Float, default=0)
    scrap = db.Column(db.Float, default=0)
    yield_percent = db.Column(db.Float, default=0)
    
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

# ==================== PREVENTIVE MAINTENANCE MODEL ====================
class PreventiveTask(db.Model):
    __tablename__ = 'preventive_tasks'
    id = db.Column(db.Integer, primary_key=True)
    machine_code = db.Column(db.String(50), nullable=False)
    machine_line = db.Column(db.String(50))
    task_name = db.Column(db.String(200), nullable=False)
    description = db.Column(db.Text)
    category = db.Column(db.String(50), default='Inspection')
    interval_type = db.Column(db.String(20), default='monthly')
    estimated_duration = db.Column(db.Integer, default=30)
    status = db.Column(db.String(20), default='open')
    assigned_to = db.Column(db.String(100))
    assigned_nik = db.Column(db.String(20))
    next_due_date = db.Column(db.Date, nullable=False)  # Gunakan DATE
    last_completed = db.Column(db.Date)
    completed_at = db.Column(db.DateTime)
    completed_by = db.Column(db.String(100))
    completed_nik = db.Column(db.String(20))
    completion_notes = db.Column(db.Text)
    completion_photo = db.Column(db.String(255))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

def generate_qc_ticket_code():
    today = datetime.now(WIB_TIMEZONE).strftime('%Y%m%d')
    last = QCReport.query.filter(QCReport.ticket_code.like(f'QC-{today}-%')).order_by(QCReport.id.desc()).first()
    seq = 1
    if last:
        try:
            seq = int(last.ticket_code.split('-')[-1]) + 1
        except:
            seq = 1
    return f'QC-{today}-{seq:03d}'      

# ==================== HELPER TICKET CODE ====================
def generate_ticket_code(prefix="MTN"):
    today = datetime.now(WIB_TIMEZONE).strftime('%Y%m%d')
    last = Report.query.filter(Report.ticket_code.like(f'{prefix}-{today}-%')).order_by(Report.id.desc()).first()
    seq = 1
    if last and last.ticket_code:
        try:
            seq = int(last.ticket_code.split('-')[-1]) + 1
        except:
            seq = 1
    return f'{prefix}-{today}-{seq:03d}'

# ==================== INIT DB + SEED ====================
with app.app_context():
    db.create_all()

    # SEED DIVISIONS (pastikan tidak kosong)
    if Division.query.count() == 0:
        print("⚠️ Seeding divisions...")
        divisions_data = [
            {"name": "Maintenance", "icon": "🔧"},
            {"name": "QC", "icon": "🔍"},
            {"name": "RnD", "icon": "🧪"},
            {"name": "Safety", "icon": "🛡️"},
        ]
        for d in divisions_data:
            db.session.add(Division(name=d["name"], icon=d["icon"]))
        db.session.commit()
        print(f"✅ {Division.query.count()} divisions seeded!")
    else:
        print(f"✅ Divisions already exist: {Division.query.count()}")

    # SEED USERS (optional - bisa dikomentari jika sudah ada)
    if not User.query.filter_by(username='executive').first():
        executive = User(username='executive', password_hash=generate_password_hash('exe123'), role='top_management')
        db.session.add(executive)
    if not User.query.filter_by(username='maintenance').first():
        maint = User(username='maintenance', password_hash=generate_password_hash('mai123'), role='maintenance')
        db.session.add(maint)
    if not User.query.filter_by(username='production').first():
        prod = User(username='production', password_hash=generate_password_hash('pro123'), role='production')
        db.session.add(prod)
    if not User.query.filter_by(username='qc').first():
        qc = User(username='qc', password_hash=generate_password_hash('qc123'), role='qc')
        db.session.add(qc)
    if not User.query.filter_by(username='rnd').first():
        rnd = User(username='rnd', password_hash=generate_password_hash('rnd123'), role='rnd')
        db.session.add(rnd)
    if not User.query.filter_by(username='safety').first():
        safety = User(username='safety', password_hash=generate_password_hash('saf123'), role='safety')
        db.session.add(safety)

    db.session.commit()
    print("✅ Database initialization complete!")

# ==================== ROUTES ====================
@app.route('/')
def index():
    return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        # Cek apakah ini dari form login atau register
        if 'username' in request.form and 'password' in request.form:
            username = request.form['username']
            password = request.form['password']
            user = User.query.filter_by(username=username).first()
            
            if user and check_password_hash(user.password_hash, password):
                session['user_id'] = user.id
                session['username'] = username
                session['role'] = user.role
                
                return redirect(url_for('division_select'))
            
            return render_template('login.html', error='Username atau password salah!')
    
    return render_template('login.html')

@app.route('/logout')
def logout():

    session.clear()
    return redirect(url_for('login'))

# ==================== DIVISION STATS API ====================
@app.route('/api/division_stats')
def api_division_stats():
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    from sqlalchemy import func
    
    # Mapping division name ke line di Report
    division_mapping = {
        'maintenance': ['Preparation', 'RF', 'Finish', 'Support Production Line'],
        'qc': ['QC'],  # QC pakai QCReport
        'rnd': ['RnD'],
        'safety': ['Safety']
    }
    
    stats = {}
    
    # Maintenance stats (dari Report dengan line maintenance)
    maintenance_reports = Report.query.filter(Report.line.in_(division_mapping['maintenance'])).all()
    stats['maintenance'] = {
        'total': len(maintenance_reports),
        'open': len([r for r in maintenance_reports if r.status == 'open']),
        'resolved': len([r for r in maintenance_reports if r.status == 'resolved'])
    }
    
    # QC stats (dari QCReport)
    qc_reports = QCReport.query.all()
    stats['qc'] = {
        'total': len(qc_reports),
        'open': len([r for r in qc_reports if r.status == 'open']),
        'resolved': len([r for r in qc_reports if r.status == 'approved'])
    }
    
    # R&D stats
    rnd_reports = Report.query.filter(Report.line == 'RnD').all()
    stats['rnd'] = {
        'total': len(rnd_reports),
        'open': len([r for r in rnd_reports if r.status == 'open']),
        'resolved': len([r for r in rnd_reports if r.status == 'resolved'])
    }
    
    # Safety stats
    safety_reports = Report.query.filter(Report.line == 'Safety').all()
    stats['safety'] = {
        'total': len(safety_reports),
        'open': len([r for r in safety_reports if r.status == 'open']),
        'resolved': len([r for r in safety_reports if r.status == 'resolved'])
    }
    
    return jsonify({
            'success': True, 
            'stats': stats,
            'last_update': format_wib(datetime.utcnow(), '%Y-%m-%d %H:%M:%S')
        })

# ==================== MAINTENANCE API  ====================
@app.route('/api/maintenance_status')
def api_maintenance_status():
    """API untuk mendapatkan status maintenance lines untuk sidebar"""
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    from datetime import date
    
    def get_line_status(line_name):
        reports = Report.query.filter_by(line=line_name).all()
        if any(r.status == 'open' for r in reports):
            return 'red'
        elif any(r.status == 'in_progress' for r in reports):
            return 'yellow'
        return 'green'
    
    today = date.today()
    tasks = PreventiveTask.query.all()
    preventive_overdue = sum(1 for t in tasks if t.next_due_date and t.next_due_date < today and t.status != 'completed')
    preventive_today = sum(1 for t in tasks if t.next_due_date and t.next_due_date == today and t.status != 'completed')
    
    return jsonify({
        'success': True,
        'prep_status': get_line_status('Preparation'),
        'rf_status': get_line_status('RF'),
        'finish_status': get_line_status('Finish'),
        'support_status': get_line_status('Support Production Line'),
        'preventive': {
            'overdue': preventive_overdue,
            'today': preventive_today
        }
    })

# ==================== PRODUCTION HISTORY API ====================
@app.route('/api/production/history')
def api_production_history():
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    days = request.args.get('days', 30, type=int)
    start_date = (datetime.now(WIB_TIMEZONE) - timedelta(days=days)).strftime('%Y-%m-%d')
    records = ProductionRecord.query.filter(ProductionRecord.date >= start_date).order_by(ProductionRecord.date).all()
    
    return jsonify({
        'success': True,
        'records': [{
            'date': r.date,
            'output_cubic': r.output_cubic or 0,
            'shift': r.shift
        } for r in records]
    })

# ==================== PRODUCTION HISTORY API (UNTUK CHART) ====================
@app.route('/api/production/history_chart')
def api_production_history_chart():
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    days = request.args.get('days', 30, type=int)
    shift = request.args.get('shift', 'PAGI')
    
    records = []
    for i in range(days):
        date_str = (get_wib_now() - timedelta(days=days-1-i)).strftime('%Y-%m-%d')
        
        day_records = ProductionRecord.query.filter_by(date=date_str, shift=shift).all()
        
        total_output = sum(r.output_cubic or 0 for r in day_records)
        total_scrap = sum(r.scrap or 0 for r in day_records)
        avg_yield = sum(r.yield_percent or 0 for r in day_records) / len(day_records) if day_records else 0
        
        records.append({
            'date': date_str,
            'output_cubic': total_output,
            'scrap': total_scrap,
            'yield_percent': round(avg_yield, 1)
        })
    
    return jsonify({'success': True, 'records': records})

# ==================== OVERSIGHT ===================
@app.route('/oversight')
def oversight():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    # Ambil data untuk KPI (sementara pakai dummy)
    return render_template('oversight.html', session=session)

@app.route('/api/critical_tickets')
def api_critical_tickets():
    if 'user_id' not in session:
        return jsonify([])
    
    # Ambil tickets yang open atau in_progress
    tickets = Report.query.filter(Report.status.in_(['open', 'in_progress']))\
                         .order_by(Report.timestamp.desc()).limit(10).all()
    
    # PERBAIKAN: Gunakan format_wib dengan format yang benar
    result = []
    for t in tickets:
        # timestamp sudah dalam WIB (karena default menggunakan WIB)
        # Tapi jika masih naive datetime, langsung format saja
        if t.timestamp:
            if t.timestamp.tzinfo is None:
                # Sudah WIB (naive), langsung format
                timestamp_str = t.timestamp.strftime('%d/%m %H:%M')
            else:
                # Ada timezone, konversi ke WIB
                wib_time = t.timestamp.astimezone(WIB_TIMEZONE)
                timestamp_str = wib_time.strftime('%d/%m %H:%M')
        else:
            timestamp_str = ''
        
        result.append({
            'ticket_code': t.ticket_code,
            'title': t.title,
            'status': t.status,
            'line': t.line,
            'timestamp': timestamp_str
        })
    
    return jsonify(result)

# ==================== DIVISION SELECTION PAGE ====================
@app.route('/division_select')
def division_select():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    divisions = Division.query.all()
    
    # Update status berdasarkan open tickets (penting untuk lampu Andon)
    for div in divisions:
        reports = Report.query.filter_by(division_id=div.id).all()
        if any(r.status == 'open' for r in reports):
            div.current_status = 'red'
        elif any(r.status == 'in_progress' for r in reports):
            div.current_status = 'yellow'
        else:
            div.current_status = 'green'
    
    return render_template('division.html', divisions=divisions, session=session)

# Tambahkan setelah route /division_select
@app.route('/asset-fleet')
def asset_fleet():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    return redirect(url_for('division_select'))

@app.route('/division/<int:div_id>')
def division_detail(div_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    division = Division.query.get_or_404(div_id)
    
    # Redirect ke halaman yang sesuai
    if division.name == 'Maintenance':
        return redirect(url_for('division_maintenance'))
    
    elif division.name == 'Production':
        return redirect(url_for('division_production'))
    
    elif division.name == 'QC':
        return redirect(url_for('division_qc'))   # sekarang sudah ada
    
    elif division.name == 'RnD':
        return redirect(url_for('division_rnd'))
    
    elif division.name == 'Safety':
        return redirect(url_for('division_safety'))
    
    elif division.name in ['Support', 'Support Production Line']:
        return redirect(url_for('division_maintenance_Support'))
    
    else:
        return redirect(url_for('division_select'))

@app.route('/create-ticket')
def create_ticket():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    if session.get('role') != 'production':
        return "Access Denied: Only Production can create tickets.", 403
    
    machine_id = request.args.get('machine_id', type=int)
    machine = Machine.query.get(machine_id) if machine_id else None
    machines = Machine.query.all()
    
    return render_template('create_ticket.html', machine=machine, machines=machines)

# ==================== MAINTENANCE LINE SELECTION ====================
@app.route('/division_maintenance')
def division_maintenance():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    def get_line_status(line_name):
        reports = Report.query.filter_by(line=line_name).all()
        if any(r.status == 'open' for r in reports):
            return 'red'
        elif any(r.status == 'in_progress' for r in reports):
            return 'yellow'
        return 'green'
    
    # ==================== PREVENTIVE STATS ====================
    from datetime import date
    today = date.today()
    tasks = PreventiveTask.query.all()
    
    # Overdue: next_due_date < hari ini
    preventive_overdue = sum(1 for t in tasks if t.next_due_date and t.next_due_date < today and t.status != 'completed')
    
    # Today: next_due_date == hari ini (perbaikan: hapus .date())
    preventive_today = sum(1 for t in tasks if t.next_due_date and t.next_due_date == today and t.status != 'completed')
    
    # Upcoming: next_due_date > hari ini
    preventive_upcoming = sum(1 for t in tasks if t.next_due_date and t.next_due_date > today and t.status != 'completed')
    
    total = len(tasks)
    completed = sum(1 for t in tasks if t.status == 'completed')
    preventive_completion = int((completed / total) * 100) if total > 0 else 0

    return render_template('division_maintenance.html',
                           prep_status=get_line_status('Preparation'),
                           rf_status=get_line_status('RF'),
                           finish_status=get_line_status('Finish'),
                           support_status=get_line_status('Support Production Line'),
                           preventive_overdue=preventive_overdue,
                           preventive_today=preventive_today,
                           preventive_upcoming=preventive_upcoming,
                           preventive_completion=preventive_completion)     

@app.route('/division_maintenance_Prep')
def division_maintenance_Prep():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    reports = Report.query.filter(Report.line == 'Preparation')\
                         .order_by(Report.timestamp.desc()).all()
    
    # ==================== CONVERT REPORTS TO SERIALIZABLE DICTIONARY ====================
    serializable_reports = []
    for r in reports:
        serializable_reports.append({
            'id': r.id,
            'ticket_code': r.ticket_code,
            'title': r.title,
            'description': r.description,
            'status': r.status,
            'machine_code': r.machine_code,
            'reporter_name': r.reporter_name,
            'reporter_nik': r.reporter_nik,
            'assigned_to': r.assigned_to,
            'assigned_nik': r.assigned_nik,
            'assigned_at': r.assigned_at.isoformat() if r.assigned_at else None,
            'completed_by': r.completed_by,
            'completed_nik': r.completed_nik,
            'completed_at': r.completed_at.isoformat() if r.completed_at else None,
            'resolution_notes': r.resolution_notes,
            'timestamp': r.timestamp.isoformat() if r.timestamp else None
            
        })
    
    # ==================== MACHINE DATA ====================
    base_machines = [
        {"code": "DP-01", "name": "Double Planner"},
        {"code": "DP-02", "name": "Double Planner"},
        {"code": "JS-01", "name": "Jump Saw"},
        {"code": "JS-02", "name": "Jump Saw"},
        {"code": "JS-03", "name": "Jump Saw"},
        {"code": "JS-04", "name": "Jump Saw"},
        {"code": "JS-05", "name": "Jump Saw"},
        {"code": "JS-06", "name": "Jump Saw"},
        {"code": "JS-07", "name": "Jump Saw"},
        {"code": "JS-08", "name": "Jump Saw"},
        {"code": "JS-09", "name": "Jump Saw"},
        {"code": "MD-01", "name": "Moulding"},
        {"code": "MD-02", "name": "Moulding"},
        {"code": "MD-03", "name": "Moulding"},
        {"code": "MD-04", "name": "Moulding"},
        {"code": "MR-01", "name": "Multi Rip"},
        {"code": "MR-02", "name": "Multi Rip"},
        {"code": "MR-03", "name": "Multi Rip"},
    ]

    machines_data = []
    for m in base_machines:
        # Cek status berdasarkan ticket
        open_ticket = any(r.machine_code == m["code"] and r.status == 'open' for r in reports)
        in_progress = any(r.machine_code == m["code"] and r.status == 'in_progress' for r in reports)

        if open_ticket:
            status = 'red'
        elif in_progress:
            status = 'yellow'
        else:
            status = 'green'

        machines_data.append({
            "code": m["code"],
            "name": m["name"],
            "status": status
        })

    return render_template('division_maintenance_Prep.html', 
                           division={'name': 'Preparation Line', 'icon': '🏭'},
                           current_role=session.get('role'),
                           reports=serializable_reports,  # <-- INI YANG DIKIRIM (sudah dictionary)
                           machines_data=machines_data,
                           show_create_button=session.get('role') == 'production')
                       
@app.route('/create_andon_ticket')
def create_andon_ticket_page():
    if 'user_id' not in session or session.get('role') != 'production':
        return redirect(url_for('login'))

    machine_code = request.args.get('code')
    machine_name = request.args.get('name')
    line = request.args.get('line', 'Preparation')

    # PERBAIKAN BACK MAP - tambahkan Support Production Line
    back_map = {
        'Preparation': '/division_maintenance_Prep',
        'RF': '/division_maintenance_RF',
        'RF Line': '/division_maintenance_RF',
        'Finish': '/division_maintenance_Finish',
        'Finish Line': '/division_maintenance_Finish',
        'Finishing': '/division_maintenance_Finish',
        'Support': '/division_maintenance_Support',
        'Support Production Line': '/division_maintenance_Support',  # <-- TAMBAHKAN
        'Support and utility': '/division_maintenance_Support'
    }

    return render_template('create_andon_ticket.html',
                           machine_code=machine_code or '',
                           machine_name=machine_name or '',
                           line_name=line,
                           back_url=back_map.get(line, '/division_maintenance'))

@app.route('/api/export_tickets')
def api_export_tickets():
    """Export tickets to CSV/Excel format"""
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    # Ambil parameter filter
    status_filter = request.args.get('status', 'all')
    date_from = request.args.get('date_from')
    date_to = request.args.get('date_to')
    search = request.args.get('search', '')
    
    # Query tickets
    query = Report.query
    
    if status_filter != 'all':
        query = query.filter(Report.status == status_filter)
    
    if date_from:
        query = query.filter(Report.timestamp >= datetime.strptime(date_from, '%Y-%m-%d'))
    if date_to:
        query = query.filter(Report.timestamp <= datetime.strptime(date_to + ' 23:59:59', '%Y-%m-%d %H:%M:%S'))
    
    tickets = query.order_by(Report.timestamp.desc()).all()
    
    # Filter by search if needed
    if search:
        tickets = [t for t in tickets if 
                   search.lower() in (t.ticket_code or '').lower() or
                   search.lower() in (t.title or '').lower() or
                   search.lower() in (t.machine_code or '').lower() or
                   search.lower() in (t.reporter_name or '').lower()]
    
    # Prepare data for export
    export_data = []
    for t in tickets:
        # Hitung duration
        duration = ''
        if t.assigned_at:
            end = t.completed_at if t.completed_at else datetime.utcnow()
            diff = end - t.assigned_at
            hours = int(diff.total_seconds() / 3600)
            days = hours // 24
            if days > 0:
                duration = f"{days}d {hours % 24}h"
            else:
                duration = f"{hours}h"
        
        export_data.append({
            'Ticket Code': t.ticket_code,
            'Status': t.status.upper(),
            'Title': t.title,
            'Description': t.description,
            'Machine Code': t.machine_code or '-',
            'Line': t.line or '-',
            'Reported By': t.reporter_name or '-',
            'Reported NIK': t.reporter_nik or '-',
            'Created At': t.timestamp.strftime('%Y-%m-%d %H:%M:%S') if t.timestamp else '-',
            'Assigned To': t.assigned_to or '-',
            'Assigned NIK': t.assigned_nik or '-',
            'Assigned At': t.assigned_at.strftime('%Y-%m-%d %H:%M:%S') if t.assigned_at else '-',
            'Duration': duration,
            'Completed By': t.completed_by or '-',
            'Completed NIK': t.completed_nik or '-',
            'Completed At': t.completed_at.strftime('%Y-%m-%d %H:%M:%S') if t.completed_at else '-',
            'Resolution Notes': t.resolution_notes or '-'
        })
    
    # Create CSV output
    output = io.StringIO()
    if export_data:
        writer = csv.DictWriter(output, fieldnames=export_data[0].keys())
        writer.writeheader()
        writer.writerows(export_data)
    
    # Return as CSV (Excel can open CSV)
    filename = f"tickets_export_{datetime.now(WIB_TIMEZONE).strftime('%Y%m%d_%H%M%S')}.csv"
    return Response(
        output.getvalue(),
        mimetype='text/csv',
        headers={'Content-Disposition': f'attachment; filename={filename}'}
    )

@app.route('/api/export_tickets_excel')
def api_export_tickets_excel():
    """Export tickets to EXCEL format (rapi)"""
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    # Ambil parameter filter
    status_filter = request.args.get('status', 'all')
    date_from = request.args.get('date_from')
    date_to = request.args.get('date_to')
    search = request.args.get('search', '')
    
    # Query tickets
    query = Report.query
    
    if status_filter and status_filter != 'all':
        if ',' in status_filter:
            statuses = status_filter.split(',')
            query = query.filter(Report.status.in_(statuses))
        else:
            query = query.filter(Report.status == status_filter)
    
    if date_from:
        try:
            from_date = datetime.strptime(date_from, '%Y-%m-%d')
            query = query.filter(Report.timestamp >= from_date)
        except:
            pass
    
    if date_to:
        try:
            to_date = datetime.strptime(date_to, '%Y-%m-%d')
            to_date = to_date.replace(hour=23, minute=59, second=59)
            query = query.filter(Report.timestamp <= to_date)
        except:
            pass
    
    tickets = query.order_by(Report.timestamp.desc()).all()
    
    # Filter by search
    if search:
        search_lower = search.lower()
        tickets = [t for t in tickets if 
                   (t.ticket_code and search_lower in t.ticket_code.lower()) or
                   (t.title and search_lower in t.title.lower()) or
                   (t.machine_code and search_lower in t.machine_code.lower()) or
                   (t.reporter_name and search_lower in t.reporter_name.lower())]
    
    # Create Excel workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Maintenance Tickets"
    
    # Styles
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="1B5E20", end_color="1B5E20", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    thin_border = Border(
        left=Side(style='thin', color="CCCCCC"),
        right=Side(style='thin', color="CCCCCC"),
        top=Side(style='thin', color="CCCCCC"),
        bottom=Side(style='thin', color="CCCCCC")
    )
    
    # Headers
    headers = [
        'No', 'Ticket Code', 'Status', 'Title', 'Description',
        'Machine Code', 'Line', 'Reported By', 'Reported NIK',
        'Created At (WIB)', 'Assigned To', 'Assigned NIK', 'Assigned At (WIB)',
        'Completed By', 'Completed NIK', 'Completed At (WIB)', 'Duration', 'Resolution Notes'
    ]
    
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    
    # Data rows
    for row_idx, ticket in enumerate(tickets, 2):
        # Hitung duration
        duration = ''
        if ticket.assigned_at:
            end = ticket.completed_at if ticket.completed_at else datetime.now(WIB_TIMEZONE)
            diff = end - ticket.assigned_at
            hours = int(diff.total_seconds() / 3600)
            days = hours // 24
            if days > 0:
                duration = f"{days}d {hours % 24}h"
            elif hours > 0:
                duration = f"{hours}h"
            else:
                duration = f"{int(diff.total_seconds() / 60)}m"
        
        row_data = [
            row_idx - 1,
            ticket.ticket_code or '-',
            ticket.status.upper() if ticket.status else '-',
            ticket.title or '-',
            (ticket.description or '-')[:500],
            ticket.machine_code or '-',
            ticket.line or '-',
            ticket.reporter_name or '-',
            ticket.reporter_nik or '-',
            format_wib(ticket.timestamp),
            ticket.assigned_to or '-',
            ticket.assigned_nik or '-',
            format_wib(ticket.assigned_at),
            ticket.completed_by or '-',
            ticket.completed_nik or '-',
            format_wib(ticket.completed_at),
            duration or '-',
            (ticket.resolution_notes or '-')[:300]
        ]
        
        for col, value in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col, value=value)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            
            # Color based on status
            if ticket.status == 'resolved':
                cell.fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
            elif ticket.status == 'in_progress':
                cell.fill = PatternFill(start_color="FFF8E1", end_color="FFF8E1", fill_type="solid")
            elif ticket.status == 'open':
                cell.fill = PatternFill(start_color="FFEBEE", end_color="FFEBEE", fill_type="solid")
    
    # Set column widths
    column_widths = [5, 18, 12, 30, 40, 15, 15, 20, 15, 20, 20, 15, 20, 20, 15, 20, 12, 40]
    for i, width in enumerate(column_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    
    # Freeze header row
    ws.freeze_panes = 'A2'
    
    # Add summary sheet
    summary_ws = wb.create_sheet("Summary")
    summary_ws.column_dimensions['A'].width = 25
    summary_ws.column_dimensions['B'].width = 20
    
    total_tickets = len(tickets)
    open_tickets = len([t for t in tickets if t.status == 'open'])
    in_progress_tickets = len([t for t in tickets if t.status == 'in_progress'])
    resolved_tickets = len([t for t in tickets if t.status == 'resolved'])
    
    summary_data = [
        ['Report Generated', format_wib(datetime.now(WIB_TIMEZONE), '%Y-%m-%d %H:%M:%S WIB')],
        [''],
        ['SUMMARY STATISTICS', ''],
        ['Total Tickets', total_tickets],
        ['Open Tickets', open_tickets],
        ['In Progress', in_progress_tickets],
        ['Resolved / Closed', resolved_tickets],
        [''],
        ['Resolution Rate', f"{(resolved_tickets/total_tickets*100):.1f}%" if total_tickets > 0 else '0%'],
        [''],
        ['Filter Applied:', ''],
        ['Status Filter', status_filter],
        ['Date From', date_from or 'All'],
        ['Date To', date_to or 'All'],
        ['Search Keyword', search or 'None']
    ]
    
    for row_idx, (label, value) in enumerate(summary_data, 1):
        label_cell = summary_ws.cell(row=row_idx, column=1, value=label)
        value_cell = summary_ws.cell(row=row_idx, column=2, value=value)
        
        if label == 'SUMMARY STATISTICS':
            label_cell.font = Font(bold=True, size=14, color="1B5E20")
        elif label and label != '':
            label_cell.font = Font(bold=True)
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    filename = f"Maintenance_Tickets_{datetime.now(WIB_TIMEZONE).strftime('%Y%m%d_%H%M%S')}.xlsx"
    return Response(
        output.getvalue(),
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        headers={'Content-Disposition': f'attachment; filename={filename}'}
    )

@app.route('/division_maintenance_RF')
def division_maintenance_RF():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    reports = Report.query.filter(Report.line == 'RF')\
                         .order_by(Report.timestamp.desc()).all()
    
    # TAMBAHKAN KONVERSI KE DICTIONARY
    serializable_reports = []
    for r in reports:
        serializable_reports.append({
            'id': r.id,
            'ticket_code': r.ticket_code,
            'title': r.title,
            'description': r.description,
            'status': r.status,
            'machine_code': r.machine_code,
            'reporter_name': r.reporter_name,
            'reporter_nik': r.reporter_nik,
            'assigned_to': r.assigned_to,
            'assigned_nik': r.assigned_nik,
            'assigned_at': r.assigned_at.isoformat() if r.assigned_at else None,
            'completed_by': r.completed_by,
            'completed_nik': r.completed_nik,
            'completed_at': r.completed_at.isoformat() if r.completed_at else None,
            'resolution_notes': r.resolution_notes,
            'timestamp': r.timestamp.isoformat() if r.timestamp else None
        })
    
    # ==================== MACHINE DATA ====================
    base_machines = [
        {"code": "FJ-01", "name": "Finger Joint Auto"},
        {"code": "FJ-02", "name": "Finger Joint Auto"},
        {"code": "RF-01", "name": "RF Machine"},
        {"code": "RF-02", "name": "RF Machine"},
        {"code": "RF-03", "name": "RF Machine"},
        {"code": "MF-01", "name": "Moulding Finish"},
        {"code": "SP-01", "name": "Paint Sprayer"},
        {"code": "OV-01", "name": "Oven"},
    ]

    machines_data = []
    for m in base_machines:
        open_ticket = any(r.machine_code == m["code"] and r.status == 'open' for r in reports)
        in_progress = any(r.machine_code == m["code"] and r.status == 'in_progress' for r in reports)

        if open_ticket:
            status = 'red'
        elif in_progress:
            status = 'yellow'
        else:
            status = 'green'

        machines_data.append({
            "code": m["code"],
            "name": m["name"],
            "status": status
        })

    return render_template('division_maintenance_RF.html', 
                           division={'name': 'RF Line', 'icon': '🏭'},
                           current_role=session.get('role'),
                           reports=serializable_reports,  # <-- PERUBAHAN
                           machines_data=machines_data,
                           show_create_button=session.get('role') == 'production')

@app.route('/division_maintenance_Finish')
def division_maintenance_Finish():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    reports = Report.query.filter(Report.line == 'Finish')\
                         .order_by(Report.timestamp.desc()).all()
    
    # ==================== CONVERT REPORTS TO SERIALIZABLE DICTIONARY ====================
    # TAMBAHKAN KODE INI!
    serializable_reports = []
    for r in reports:
        serializable_reports.append({
            'id': r.id,
            'ticket_code': r.ticket_code,
            'title': r.title,
            'description': r.description,
            'status': r.status,
            'machine_code': r.machine_code,
            'reporter_name': r.reporter_name,
            'reporter_nik': r.reporter_nik,
            'assigned_to': r.assigned_to,
            'assigned_nik': r.assigned_nik,
            'assigned_at': r.assigned_at.isoformat() if r.assigned_at else None,
            'completed_by': r.completed_by,
            'completed_nik': r.completed_nik,
            'completed_at': r.completed_at.isoformat() if r.completed_at else None,
            'resolution_notes': r.resolution_notes,
            'timestamp': r.timestamp.isoformat() if r.timestamp else None
        })
    
    # ==================== MACHINE DATA ====================
    base_machines = [
        {"code": "WBS-01", "name": "Wide Belt Sander"},
    ]

    machines_data = []
    for m in base_machines:
        open_ticket = any(r.machine_code == m["code"] and r.status == 'open' for r in reports)
        in_progress = any(r.machine_code == m["code"] and r.status == 'in_progress' for r in reports)

        if open_ticket:
            status = 'red'
        elif in_progress:
            status = 'yellow'
        else:
            status = 'green'

        machines_data.append({
            "code": m["code"],
            "name": m["name"],
            "status": status
        })

    # PERUBAHAN: kirim serializable_reports, BUKAN reports
    return render_template('division_maintenance_Finish.html', 
                           division={'name': 'Finish Line', 'icon': '🏭'},
                           current_role=session.get('role'),
                           reports=serializable_reports,  # <-- INI YANG DIUBAH
                           machines_data=machines_data,
                           show_create_button=session.get('role') == 'production')

# ==================== SUPPORT PRODUCTION LINE ====================
@app.route('/division_maintenance_Support')
def division_maintenance_Support():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    reports = Report.query.filter(Report.line == 'Support Production Line')\
                         .order_by(Report.timestamp.desc()).all()
    
    # TAMBAHKAN KONVERSI KE DICTIONARY
    serializable_reports = []
    for r in reports:
        serializable_reports.append({
            'id': r.id,
            'ticket_code': r.ticket_code,
            'title': r.title,
            'description': r.description,
            'status': r.status,
            'machine_code': r.machine_code,
            'reporter_name': r.reporter_name,
            'reporter_nik': r.reporter_nik,
            'assigned_to': r.assigned_to,
            'assigned_nik': r.assigned_nik,
            'assigned_at': r.assigned_at.isoformat() if r.assigned_at else None,
            'completed_by': r.completed_by,
            'completed_nik': r.completed_nik,
            'completed_at': r.completed_at.isoformat() if r.completed_at else None,
            'resolution_notes': r.resolution_notes,
            'timestamp': r.timestamp.isoformat() if r.timestamp else None
        })
    
    # ==================== MESIN SUPPORT ====================
    base_machines = [
        {"code": "WBS-01", "name": "White Belt Sander"},
        {"code": "WBS-02", "name": "White Belt Sander"},
        {"code": "WS-01",  "name": "Whip Shaper"},
        {"code": "FS-01",  "name": "Finger Shaper"},
        {"code": "FS-02",  "name": "Finger Shaper"},
        {"code": "FS-03",  "name": "Finger Shaper"},
        {"code": "FS-04",  "name": "Finger Shaper"},
        {"code": "FJ-01",  "name": "Finger Joint"},
        {"code": "FJ-02",  "name": "Finger Joint"},
        {"code": "FJ-03",  "name": "Finger Joint"},
        {"code": "FJ-04",  "name": "Finger Joint"},
        {"code": "MD-01",  "name": "Moulding"},
        {"code": "MD-02",  "name": "Moulding"},
        {"code": "CP-01",  "name": "Cool Press"},
        {"code": "CP-02",  "name": "Cool Press"},
    ]

    machines_data = []
    for m in base_machines:
        open_ticket = any(r.machine_code == m["code"] and r.status == 'open' for r in reports)
        in_progress = any(r.machine_code == m["code"] and r.status == 'in_progress' for r in reports)

        status = 'red' if open_ticket else 'yellow' if in_progress else 'green'

        machines_data.append({
            "code": m["code"],
            "name": m["name"],
            "status": status
        })

    return render_template('division_maintenance_Support.html', 
                           current_role=session.get('role'),
                           reports=serializable_reports,  # <-- PERUBAHAN
                           machines_data=machines_data,
                           show_create_button=session.get('role') == 'production')

# ==================== API CREATE ANDON TICKET ====================
@app.route('/api/create_andon_ticket', methods=['POST'])
def api_create_andon_ticket():
    if 'user_id' not in session or session.get('role') != 'production':
        return jsonify({'success': False, 'message': 'Only Production can create ticket'}), 403

    data = request.get_json() or {}

    if not data.get('title') or not data.get('description'):
        return jsonify({'success': False, 'message': 'Title and description required'}), 400

    raw_line = data.get('line', 'Preparation')

    # NORMALIZE LINE NAME
    line_map = {
        'Preparation': 'Preparation',
        'RF': 'RF',
        'RF Line': 'RF',
        'Finish': 'Finish',
        'Finish Line': 'Finish',
        'Finishing': 'Finish',
        'Support': 'Support Production Line',  # <-- PERBAIKAN
        'Support Production Line': 'Support Production Line',  # <-- TAMBAHKAN
        'Support and utility': 'Support Production Line'
    }
    line = line_map.get(raw_line, 'Preparation')

    # PERBAIKAN PREFIX MAP - TAMBAHKAN Support Production Line
    prefix_map = {
        'Preparation': 'PRE',
        'RF': 'RF',
        'Finish': 'FIN',
        'Support Production Line': 'SUP',  # <-- TAMBAHKAN INI
        'Support': 'SUP'  # <-- TAMBAHKAN JUGA
    }
    prefix = prefix_map.get(line, 'MTN')  # 'MTN' hanya untuk line yang tidak dikenal

    report = Report(
        division_id=1,
        ticket_code=generate_ticket_code(prefix),
        title=data.get('title'),
        description=data.get('description'),
        machine_code=data.get('machine_code'),
        reporter_name=data.get('reporter_name'),
        reporter_nik=data.get('reporter_nik'),
        status='open',
        line=line,
        timestamp=datetime.now(WIB_TIMEZONE)
    )
    
    db.session.add(report)
    db.session.commit()

    socketio.emit('new_report', {
        'ticket_code': report.ticket_code,
        'line': report.line,
        'machine_code': report.machine_code or '',
        'title': report.title,
        'status': 'open'
    })

    return jsonify({
        'success': True, 
        'ticket_code': report.ticket_code,
        'message': 'Ticket berhasil dibuat'
    })

@app.route('/api/update_ticket/<int:report_id>', methods=['POST'])
def update_ticket(report_id):
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Not logged in'}), 401

    report = Report.query.get_or_404(report_id)
    
    # Ambil data dari FormData
    data = request.form.to_dict() if request.form else {}
    
    role = session.get('role')
    
    print(f"[DEBUG] update_ticket - ID: {report_id}, Role: {role}, Data: {data}")
    print(f"[DEBUG] Report line: {report.line}, Status: {report.status}")

    try:
        # ==================== SAFETY SPECIFIC HANDLING (TAMBAHKAN INI) ====================
        if report.line == 'Safety' or role == 'safety':
            # Claim tiket (open -> in_progress) - untuk safety
            if data.get('status') == 'in_progress' and report.status == 'open':
                report.status = 'in_progress'
                report.claimed_by = data.get('claimed_by', session.get('username'))
                report.claimed_nik = data.get('claimed_nik')
                report.claimed_at = datetime.now(WIB_TIMEZONE)
                print(f"[DEBUG] Safety Claim success: claimed_by={report.claimed_by}, claimed_nik={report.claimed_nik}")
            
            # Complete tiket (in_progress -> resolved)
            elif data.get('status') == 'resolved' and report.status == 'in_progress':
                report.status = 'resolved'
                report.completed_by = data.get('completed_by', session.get('username'))
                report.completed_nik = data.get('completed_nik')
                report.completed_at = datetime.now(WIB_TIMEZONE)
                report.solution_description = data.get('solution_description') or data.get('resolution_notes')
                print(f"[DEBUG] Safety Complete success: completed_by={report.completed_by}, completed_nik={report.completed_nik}")

        # ==================== R&D SPECIFIC HANDLING ====================
        elif report.line == 'RnD' or role == 'rnd':
            # Claim tiket (open -> in_progress)
            if data.get('status') == 'in_progress' and report.status == 'open':
                report.status = 'in_progress'
                report.claimed_by = data.get('claimed_by', session.get('username'))
                report.claimed_nik = data.get('claimed_nik')
                report.claimed_at = datetime.now(WIB_TIMEZONE)
                print(f"[DEBUG] R&D Claim success: {report.claimed_by}")

            # Complete tiket (in_progress -> resolved)
            elif data.get('status') == 'resolved' and report.status == 'in_progress':
                report.status = 'resolved'
                report.completed_by = data.get('completed_by', session.get('username'))
                report.completed_nik = data.get('completed_nik')
                report.completed_at = datetime.now(WIB_TIMEZONE)
                report.solution_description = data.get('solution_description') or data.get('resolution_notes')
                print(f"[DEBUG] R&D Complete success: {report.completed_by}")

        # ==================== MAINTENANCE SPECIFIC HANDLING ====================
        elif role == 'maintenance' or report.line in ['Preparation', 'RF', 'Finish', 'Support Production Line']:
            if data.get('status') == 'in_progress' and report.status == 'open':
                report.status = 'in_progress'
                report.assigned_to = data.get('assigned_to', session.get('username'))
                report.assigned_nik = data.get('assigned_nik')
                report.assigned_at = datetime.now(WIB_TIMEZONE)

            elif data.get('status') == 'resolved' and report.status == 'in_progress':
                report.status = 'resolved'
                report.completed_by = data.get('completed_by', session.get('username'))
                report.completed_nik = data.get('completed_nik')
                report.completed_at = datetime.now(WIB_TIMEZONE)
                report.resolution_notes = data.get('resolution_notes')

        # ==================== GENERAL HANDLING ====================
        else:
            if data.get('status') in ['in_progress', 'resolved']:
                report.status = data.get('status')

        db.session.commit()
        
        # Verifikasi setelah commit
        print(f"[DEBUG] After commit - claimed_by: {report.claimed_by}, claimed_nik: {report.claimed_nik}")
        print(f"[DEBUG] After commit - completed_by: {report.completed_by}, completed_nik: {report.completed_nik}")

        socketio.emit('ticket_updated', {
            'report_id': report.id,
            'ticket_code': report.ticket_code,
            'status': report.status,
            'line': report.line,
            'updated_by': session.get('username')
        })

        return jsonify({
            'success': True,
            'message': f'Ticket updated to {report.status}',
            'status': report.status
        })

    except Exception as e:
        db.session.rollback()
        print(f"[ERROR] update_ticket failed: {str(e)}")
        return jsonify({
            'success': False, 
            'message': str(e)
        }), 500
# ==================== QC LINE SELECTION ====================
@app.route('/division_qc')
def division_qc():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    reports = QCReport.query.order_by(QCReport.created_at.desc()).all()
    
    # ==================== CONVERT QCReport ke dictionary dengan format datetime yang sudah diformat ====================
    serializable_reports = []
    for report in reports:
        # Format datetime ke string yang siap tampil
        created_at_str = report.created_at.strftime('%d %b %Y %H:%M') if report.created_at else ''
        corrected_at_str = report.corrected_at.strftime('%d %b %Y %H:%M') if report.corrected_at else ''
        approved_at_str = report.approved_at.strftime('%d %b %Y %H:%M') if report.approved_at else ''
        
        serializable_reports.append({
            'id': report.id,
            'ticket_code': report.ticket_code,
            'qc_name': report.qc_name,
            'qc_nik': report.qc_nik,
            'target_department': report.target_department,
            'issue_type': report.issue_type,
            'description': report.description,
            'photo': report.photo,
            'status': report.status,
            'created_at': created_at_str,  # sudah dalam format '13 May 2025 14:30'
            'created_at_iso': report.created_at.isoformat() if report.created_at else None,  # backup ISO
            'corrected_by': report.corrected_by,
            'corrected_by_nik': report.corrected_by_nik,
            'correction_notes': report.correction_notes,
            'corrected_at': corrected_at_str,
            'approved_by': report.approved_by,
            'approved_by_nik': report.approved_by_nik,
            'approved_at': approved_at_str,
            'approval_notes': report.approval_notes
        })
    
    return render_template('division_qc.html', 
                           reports=serializable_reports,
                           session=session)


@app.route('/qc/ticket/create', methods=['POST'])
def qc_create_ticket_api():
    """API endpoint untuk membuat tiket QC via AJAX (modal)"""
    if 'user_id' not in session or session.get('role') != 'qc':
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    try:
        target_department = request.form.get('target_department')
        issue_type = request.form.get('issue_type')
        description = request.form.get('description')
        qc_name = request.form.get('qc_name', session.get('username'))
        qc_nik = request.form.get('qc_nik')
        
        if not all([target_department, issue_type, description, qc_nik]):
            return jsonify({'success': False, 'message': 'Semua field wajib diisi!'})
        
        # Handle file upload
        photo_filename = None
        if 'photo' in request.files:
            photo = request.files['photo']
            if photo and photo.filename:
                if allowed_file(photo.filename):
                    filename = secure_filename(f"{datetime.now(WIB_TIMEZONE).strftime('%Y%m%d_%H%M%S')}_{photo.filename}")
                    photo.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
                    photo_filename = filename
        
        # Generate ticket code
        ticket_code = generate_qc_ticket_code()
        
        new_report = QCReport(
            ticket_code=ticket_code,
            qc_name=qc_name,
            qc_nik=qc_nik,
            target_department=target_department,
            issue_type=issue_type,
            description=description,
            photo=photo_filename,
            status='open',
            created_at=datetime.now(WIB_TIMEZONE)
        )
        
        db.session.add(new_report)
        db.session.commit()
        
        # SocketIO emit
        socketio.emit('new_qc_report', {
            'report_id': new_report.id,
            'ticket_code': ticket_code,
            'target_department': target_department,
            'issue_type': issue_type
        })
        
        return jsonify({'success': True, 'message': f'Tiket {ticket_code} berhasil dibuat!', 'ticket_id': new_report.id})
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500


@app.route('/qc/ticket/<int:ticket_id>/correct', methods=['POST'])
def qc_correct_ticket_api(ticket_id):
    """API untuk submit perbaikan dari departemen terkait"""
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    report = QCReport.query.get_or_404(ticket_id)
    
    if report.status != 'open':
        return jsonify({'success': False, 'message': 'Tiket sudah diproses!'})
    
    corrected_by = request.form.get('corrected_by')
    corrected_by_nik = request.form.get('corrected_by_nik')
    correction_notes = request.form.get('correction_notes')
    
    if not all([correction_notes, corrected_by_nik]):
        return jsonify({'success': False, 'message': 'Semua field wajib diisi!'})
    
    report.correction_notes = correction_notes
    report.corrected_by = corrected_by or session.get('username')
    report.corrected_by_nik = corrected_by_nik
    report.corrected_at = datetime.now(WIB_TIMEZONE)
    report.status = 'corrected'
    
    db.session.commit()
    
    # Emit socket event
    socketio.emit('qc_ticket_updated', {
        'ticket_id': ticket_id,
        'ticket_code': report.ticket_code,
        'status': 'corrected',
        'updated_by': session.get('username')
    })
    
    return jsonify({'success': True, 'message': 'Perbaikan berhasil dikirim! Menunggu approve QC.'})


@app.route('/qc/ticket/<int:ticket_id>/approve', methods=['POST'])
def qc_approve_ticket_api(ticket_id):
    """API untuk approve tiket oleh QC"""
    if 'user_id' not in session or session.get('role') != 'qc':
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    report = QCReport.query.get_or_404(ticket_id)
    
    if report.status != 'corrected':
        return jsonify({'success': False, 'message': 'Tiket belum diperbaiki!'})
    
    qc_nik = request.form.get('qc_nik')
    approval_notes = request.form.get('approval_notes')
    
    if not qc_nik:
        return jsonify({'success': False, 'message': 'NIK QC wajib diisi!'})
    
    report.approved_by = session.get('username')
    report.approved_by_nik = qc_nik
    report.approval_notes = approval_notes
    report.approved_at = datetime.now(WIB_TIMEZONE)
    report.status = 'approved'
    
    db.session.commit()
    
    # Emit socket event
    socketio.emit('qc_ticket_updated', {
        'ticket_id': ticket_id,
        'ticket_code': report.ticket_code,
        'status': 'approved',
        'approved_by': session.get('username')
    })
    
    return jsonify({'success': True, 'message': 'Tiket berhasil di-approve!'})


@app.route('/qc/count')
def qc_count_api():
    """API untuk mendapatkan jumlah tiket QC yang belum approved"""
    if 'user_id' not in session:
        return jsonify({'count': 0})
    count = QCReport.query.filter(QCReport.status != 'approved').count()
    return jsonify({'count': count})


# ==================== QC CREATE REPORT PAGE (REDIRECT) ====================
@app.route('/qc/create_report', methods=['GET'])
def qc_create_report_page():
    """Redirect ke halaman utama QC (semua fungsi sudah di modal)"""
    if 'user_id' not in session or session.get('role') != 'qc':
        return redirect(url_for('login'))
    
    # Redirect ke division_qc karena create sudah via modal
    return redirect(url_for('division_qc'))


# ==================== QC DETAIL TICKET (REDIRECT) ====================
@app.route('/qc/ticket/<int:ticket_id>')
def qc_ticket_detail_page(ticket_id):
    """Detail ticket - sekarang via modal, redirect ke halaman utama"""
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    # Redirect ke division_qc (detail via modal)
    return redirect(url_for('division_qc'))

# ==================== R&D ROUTES ====================

@app.route('/division_rnd')
def division_rnd():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    reports = Report.query.filter(Report.line == 'RnD').order_by(Report.timestamp.desc()).all()
    
    serializable_reports = []
    for r in reports:
        serializable_reports.append({
            'id': r.id,
            'ticket_code': r.ticket_code,
            'title': r.title,
            'description': r.description,
            'photo': r.photo,
            'status': r.status,
            'reporter_name': r.reporter_name,
            'reporter_nik': r.reporter_nik,
            'claimed_by': r.claimed_by,
            'claimed_nik': r.claimed_nik,
            'response_notes': r.response_notes,
            'solution_description': r.solution_description,
            'resolution_notes': r.resolution_notes,
            'completed_by': r.completed_by,
            'completed_nik': r.completed_nik,
            'timestamp': r.timestamp.isoformat() if r.timestamp else None
        })
    
    return render_template('division_rnd.html', reports=serializable_reports, session=session)


@app.route('/rnd/ticket/create', methods=['POST'])
def rnd_create_ticket_api():
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    try:
        reporter_name = request.form.get('reporter_name', session.get('username'))
        reporter_nik = request.form.get('reporter_nik')
        title = request.form.get('title')
        description = request.form.get('description')
        
        if not all([reporter_nik, title, description]):
            return jsonify({'success': False, 'message': 'Semua field wajib diisi!'})
        
        photo_filename = None
        if 'photo' in request.files:
            photo = request.files['photo']
            if photo and photo.filename and allowed_file(photo.filename):
                filename = secure_filename(f"rnd_{datetime.now(WIB_TIMEZONE).strftime('%Y%m%d_%H%M%S')}_{photo.filename}")
                photo.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
                photo_filename = filename
        
        ticket_code = generate_ticket_code('RND')
        
        new_report = Report(
            ticket_code=ticket_code,
            division_id=3,
            title=title,
            description=description,
            photo=photo_filename,
            reporter_name=reporter_name,
            reporter_nik=reporter_nik,
            line='RnD',
            status='open',
            timestamp=datetime.now(WIB_TIMEZONE)
        )
        
        db.session.add(new_report)
        db.session.commit()
        
        socketio.emit('new_rnd_report', {
            'ticket_code': ticket_code,
            'title': title,
            'reporter_name': reporter_name
        })
        
        return jsonify({'success': True, 'message': f'Tiket {ticket_code} berhasil dibuat!'})
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

# ==================== DETEKSI SENSITIVITAS GAMBAR ====================
def detect_image_sensitivity(image_path):
    """Deteksi apakah gambar mengandung konten sensitif (luka/darah)"""
    try:
        # Coba import PIL, jika gagal return False
        try:
            from PIL import Image
            import numpy as np
        except ImportError:
            print("[WARNING] PIL or numpy not installed. Sensitivity detection disabled.")
            return False
        
        img = Image.open(image_path)
        # Konversi ke RGB
        img = img.convert('RGB')
        pixels = np.array(img)
        
        # Deteksi warna merah (darah)
        # Warna merah darah memiliki komponen R > G dan R > B dengan intensitas tinggi
        r = pixels[:,:,0]
        g = pixels[:,:,1]
        b = pixels[:,:,2]
        
        # Kondisi untuk deteksi darah/merah intensif
        red_mask = (r > 150) & (r > g * 1.5) & (r > b * 1.5)
        red_pixel_count = np.sum(red_mask)
        total_pixels = pixels.shape[0] * pixels.shape[1]
        red_ratio = red_pixel_count / total_pixels
        
        print(f"[DEBUG] Red ratio: {red_ratio}")
        
        # Jika lebih dari 0.5% area gambar berwarna merah intensif, anggap sensitif
        return red_ratio > 0.005
    except Exception as e:
        print(f"[ERROR] Error detecting sensitivity: {e}")
        return False

# ==================== SAFETY ROUTES ====================
@app.route('/division_safety')
def division_safety():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    reports = Report.query.filter(Report.line == 'Safety').order_by(Report.timestamp.desc()).all()
    
    serializable_reports = []
    for r in reports:
        serializable_reports.append({
            'id': r.id,
            'ticket_code': r.ticket_code,
            'title': r.title,
            'description': r.description,
            'photo': r.photo,
            'status': r.status,
            'location': r.location,
            'claimed_by': r.claimed_by,
            'claimed_nik': r.claimed_nik,
            'claimed_at': r.claimed_at.isoformat() if r.claimed_at else None,
            'solution_description': r.solution_description,
            'resolution_notes': r.resolution_notes,
            'completed_by': r.completed_by,
            'completed_nik': r.completed_nik,
            'completed_at': r.completed_at.isoformat() if r.completed_at else None,
            'timestamp': r.timestamp.isoformat() if r.timestamp else None,
            'is_sensitive': True if r.is_sensitive else False,
            'corrective_document': getattr(r, 'corrective_document', None)
        })
    
    return render_template('division_safety.html', reports=serializable_reports, session=session)

@app.route('/safety/ticket/create', methods=['POST'])
def safety_create_ticket():
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    try:
        reporter_name = request.form.get('reporter_name', session.get('username'))
        reporter_nik = request.form.get('reporter_nik')
        title = request.form.get('title')
        description = request.form.get('description')
        location = request.form.get('location')
        
        print(f"[DEBUG] Creating safety ticket - Title: {title}, Location: {location}")
        
        if not all([title, description, location, reporter_nik]):
            return jsonify({'success': False, 'message': 'Semua field wajib diisi!'})
        
        photo_filename = None
        is_sensitive = False
        
        # Handle file upload
        if 'photo' in request.files:
            photo = request.files['photo']
            
            if photo and photo.filename:
                if allowed_file(photo.filename):
                    file_ext = photo.filename.rsplit('.', 1)[1].lower()
                    filename = secure_filename(f"safety_{datetime.now(WIB_TIMEZONE).strftime('%Y%m%d_%H%M%S')}.{file_ext}")
                    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                    photo.save(filepath)
                    photo_filename = filename
                    
                    # Deteksi sensitivitas
                    sensitive_keywords = ['injury', 'accident', 'luka', 'kecelakaan', 'darah', 'blood', 'cedera']
                    if any(keyword in title.lower() for keyword in sensitive_keywords):
                        is_sensitive = True
                    else:
                        try:
                            full_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                            is_sensitive = detect_image_sensitivity(full_path)
                        except Exception as e:
                            print(f"[WARNING] Sensitivity detection failed: {e}")
                else:
                    return jsonify({'success': False, 'message': 'Format file tidak didukung. Gunakan PNG, JPG, JPEG, GIF, WEBP'})
        
        ticket_code = generate_ticket_code('SAF')
        
        # ==================== PERBAIKAN: PASTIKAN is_sensitive adalah BOOLEAN PYTHON ====================
        # Gunakan bool() untuk memastikan tipe data boolean
        is_sensitive_bool = bool(is_sensitive)
        
        new_report = Report(
            ticket_code=ticket_code,
            division_id=4,
            title=title,
            description=description,
            photo=photo_filename,
            location=location,
            reporter_name=reporter_name,
            reporter_nik=reporter_nik,
            line='Safety',
            status='open',
            timestamp=datetime.now(WIB_TIMEZONE),
            is_sensitive=is_sensitive_bool  # <-- PASTIKAN BOOLEAN
        )
        
        db.session.add(new_report)
        db.session.commit()
        
        print(f"[INFO] Safety ticket {ticket_code} created successfully. Sensitive: {is_sensitive_bool}")
        
        # ==================== PERBAIKAN: SOCKET EMIT JUGA PAKAI BOOLEAN ====================
        socketio.emit('new_safety_report', {
            'ticket_code': ticket_code,
            'title': title,
            'location': location,
            'is_sensitive': is_sensitive_bool  # <-- BOOLEAN
        })
        
        return jsonify({'success': True, 'message': f'Tiket {ticket_code} berhasil dibuat!'})
        
    except Exception as e:
        db.session.rollback()
        print(f"[ERROR] Safety create: {str(e)}")
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'message': str(e)}), 500

# ==================== PRODUCTION MW4 ROUTES ====================
@app.route('/production_mw4')
def production_mw4():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    now = datetime.now(WIB_TIMEZONE)  
    
    current_shift = "PAGI" if 7 <= now.hour < 16 else "MALAM"
    current_date = now.strftime('%Y-%m-%d')
    
    return render_template('production_mw4.html', session=session, current_date=current_date, current_shift=current_shift)

@app.route('/api/production/data')
def api_production_data():
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    date = request.args.get('date', get_wib_now().strftime('%Y-%m-%d'))
    shift = request.args.get('shift', 'PAGI')
    
    try:
        records = ProductionRecord.query.filter_by(date=date, shift=shift).order_by(ProductionRecord.hour).all()
        
        return jsonify({
            'success': True,
            'records': [{
                'id': r.id,
                'hour': r.hour,
                'operator_name': r.operator_name,
                'operator_nik': r.operator_nik,
                'buyer': r.buyer,
                'length_feet': r.length_feet,
                'width_mm': r.width_mm,
                'thickness_mm': r.thickness_mm,
                'target_container': r.target_container,
                'quantity_ok': r.quantity_ok,
                'quantity_ng': r.quantity_ng,
                'volume_per_pcs': r.volume_per_pcs,
                'input_cubic': r.input_cubic,
                'output_cubic': r.output_cubic,
                'scrap': r.scrap,
                'yield_percent': r.yield_percent
            } for r in records]
        })
    except Exception as e:
        print(f"[ERROR] api_production_data: {str(e)}")
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/production/create', methods=['POST'])
def api_production_create():
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    try:
        data = request.get_json()
        
        # Validasi
        required_fields = ['hour', 'operator_name', 'operator_nik', 'buyer', 'length_feet', 'thickness_mm', 'target_container', 'quantity_ok']
        for field in required_fields:
            if not data.get(field):
                return jsonify({'success': False, 'message': f'Field {field} wajib diisi!'}), 400
        
        # Cek duplikasi
        existing = ProductionRecord.query.filter_by(
            date=data['date'], 
            shift=data['shift'], 
            hour=data['hour']
        ).first()
        
        if existing:
            return jsonify({'success': False, 'message': f'Data untuk jam {data["hour"]} sudah ada!'}), 400
        
        record = ProductionRecord(
            date=data['date'],
            shift=data['shift'],
            hour=data['hour'],
            operator_name=data['operator_name'],
            operator_nik=data['operator_nik'],
            buyer=data['buyer'],
            length_feet=float(data['length_feet']),
            width_mm=float(data.get('width_mm', 300)),
            thickness_mm=float(data['thickness_mm']),
            target_container=float(data['target_container']),
            quantity_ok=float(data['quantity_ok']),
            quantity_ng=float(data.get('quantity_ng', 0)),
            volume_per_pcs=float(data.get('volume_per_pcs', 0)),
            input_cubic=float(data.get('input_cubic', 0)),
            output_cubic=float(data.get('output_cubic', 0)),
            scrap=float(data.get('scrap', 0)),
            yield_percent=float(data.get('yield_percent', 0))
        )
        db.session.add(record)
        db.session.commit()
        
        return jsonify({'success': True, 'message': 'Data berhasil disimpan'})
        
    except Exception as e:
        db.session.rollback()
        print(f"[ERROR] Production create: {str(e)}")
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'message': str(e)}), 500
    
@app.route('/api/production/update/<int:record_id>', methods=['PUT'])
def api_production_update(record_id):
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    record = ProductionRecord.query.get_or_404(record_id)
    data = request.get_json()
    
    # Update field yang sesuai dengan model baru
    if 'input_cubic' in data:
        record.input_cubic = data['input_cubic']
    if 'output_cubic' in data:
        record.output_cubic = data['output_cubic']
    if 'recoverable' in data:
        record.recoverable = data['recoverable']
    if 'scrap' in data:
        record.scrap = data['scrap']
    if 'target_container' in data:
        record.target_container = data['target_container']
    
    record.updated_at = datetime.now(WIB_TIMEZONE)
    db.session.commit()
    
    return jsonify({'success': True, 'message': 'Data berhasil diupdate'})

@app.route('/api/production/delete/<int:record_id>', methods=['DELETE'])
def api_production_delete(record_id):
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    record = ProductionRecord.query.get_or_404(record_id)
    db.session.delete(record)
    db.session.commit()
    
    return jsonify({'success': True, 'message': 'Data berhasil dihapus'})

# ==================== PREVENTIVE MAINTENANCE ROUTES ====================
@app.route('/division_maintenance_preventive')
def division_maintenance_preventive():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    return render_template('division_maintenance_preventive.html', session=session)

@app.route('/api/preventive/tasks')
def api_preventive_tasks():
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    tasks = PreventiveTask.query.order_by(PreventiveTask.next_due_date).all()
    
    result = []
    for t in tasks:
        result.append({
            'id': t.id,
            'machine_code': t.machine_code,
            'machine_line': t.machine_line,
            'task_name': t.task_name,
            'description': t.description,
            'category': t.category,
            'interval_type': t.interval_type,
            'estimated_duration': t.estimated_duration,
            'status': t.status,
            'assigned_to': t.assigned_to,
            'assigned_nik': t.assigned_nik,
            'next_due_date': t.next_due_date.strftime('%Y-%m-%d') if t.next_due_date else None,
            'completed_at': t.completed_at.isoformat() if t.completed_at else None,
            'completion_notes': t.completion_notes,
            'completion_photo': getattr(t, 'completion_photo', None)
        })
    
    return jsonify({'success': True, 'tasks': result})

@app.route('/api/preventive/task/create', methods=['POST'])
def api_preventive_task_create():
    if 'user_id' not in session or session.get('role') != 'maintenance':
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    data = request.get_json()
    
    from datetime import datetime, date, timedelta
    
    # Parse due date dari frontend (format YYYY-MM-DD)
    due_date_str = data.get('next_due_date')
    if due_date_str:
        # Langsung gunakan sebagai date, tanpa konversi timezone
        due_date = datetime.strptime(due_date_str, '%Y-%m-%d').date()
    else:
        due_date = date.today() + timedelta(days=1)
    
    task = PreventiveTask(
        machine_code=data['machine_code'],
        machine_line=data.get('machine_line', ''),
        task_name=data['task_name'],
        description=data.get('description', ''),
        category=data.get('category', 'Inspection'),
        interval_type=data.get('interval_type', 'monthly'),
        estimated_duration=data.get('estimated_duration', 30),
        next_due_date=due_date,
        status='open'
    )
    
    db.session.add(task)
    db.session.commit()
    
    print(f"[DEBUG] Task created: due_date={due_date}")
    
    return jsonify({'success': True, 'message': 'Task created'})

@app.route('/api/preventive/task/<int:task_id>/claim', methods=['POST'])
def api_preventive_task_claim(task_id):
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    task = PreventiveTask.query.get_or_404(task_id)
    data = request.get_json()
    task.status = 'in_progress'
    task.assigned_to = data.get('assigned_to')
    task.assigned_nik = data.get('assigned_nik')
    db.session.commit()
    return jsonify({'success': True, 'message': 'Task claimed'})

@app.route('/api/preventive/task/<int:task_id>/complete', methods=['POST'])
def api_preventive_task_complete(task_id):
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    task = PreventiveTask.query.get_or_404(task_id)
    
    # Handle file upload
    photo_filename = None
    if 'completion_photo' in request.files:
        photo = request.files['completion_photo']
        if photo and photo.filename:
            ext = photo.filename.rsplit('.', 1)[1].lower()
            if ext in {'png', 'jpg', 'jpeg', 'gif', 'mp4', 'webp'}:
                filename = secure_filename(f"preventive_{datetime.now(WIB_TIMEZONE).strftime('%Y%m%d_%H%M%S')}_{photo.filename}")
                photo.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
                photo_filename = filename
    
    from datetime import datetime, date, timedelta
    
    # Waktu sekarang untuk completed_at
    now = datetime.now(WIB_TIMEZONE)
    
    # ==================== PERHITUNGAN INTERVAL YANG BENAR ====================
    # Gunakan due_date (jadwal) sebagai basis, BUKAN tanggal sekarang
    interval_map = {'daily': 1, 'weekly': 7, 'monthly': 30, 'quarterly': 90, 'yearly': 365}
    days = interval_map.get(task.interval_type, 30)
    
    # Hitung next due date BERDASARKAN DUE DATE LAMA
    # Contoh: due_date = 16 Mei, days = 7 -> next_due = 23 Mei
    # BUKAN: tanggal sekarang (15 Mei) + 7 = 22 Mei (SALAH!)
    next_due = task.next_due_date + timedelta(days=days)
    
    # Update task
    task.status = 'completed'
    task.completed_by = request.form.get('completed_by')
    task.completed_nik = request.form.get('completed_nik')
    task.completion_notes = request.form.get('completion_notes')
    task.completion_photo = photo_filename
    task.completed_at = now
    task.last_completed = date.today()
    task.next_due_date = next_due
    task.status = 'open'
    task.assigned_to = None
    task.assigned_nik = None
    
    db.session.commit()
    
    print(f"[DEBUG] Task {task.id} completed:")
    print(f"  - Previous due date: {task.next_due_date - timedelta(days=days)}")
    print(f"  - Completed at: {now.strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"  - Next due date: {next_due.strftime('%Y-%m-%d')} (based on previous due date)")
    print(f"  - Interval: {task.interval_type} (+{days} days)")
    
    return jsonify({
        'success': True, 
        'message': f'Task completed! Next schedule: {next_due.strftime("%Y-%m-%d")}'
    })

@app.route('/api/machines/all')
def api_machines_all():
    machines_data = []
    lines = [
        ('Preparation', [
            {"code": "DP-01", "name": "Double Planner"}, {"code": "DP-02", "name": "Double Planner"},
            {"code": "JS-01", "name": "Jump Saw"}, {"code": "JS-02", "name": "Jump Saw"},
            {"code": "JS-03", "name": "Jump Saw"}, {"code": "JS-04", "name": "Jump Saw"},
            {"code": "JS-05", "name": "Jump Saw"}, {"code": "JS-06", "name": "Jump Saw"},
            {"code": "JS-07", "name": "Jump Saw"}, {"code": "JS-08", "name": "Jump Saw"},
            {"code": "JS-09", "name": "Jump Saw"}, {"code": "MD-01", "name": "Moulding"},
            {"code": "MD-02", "name": "Moulding"}, {"code": "MD-03", "name": "Moulding"},
            {"code": "MD-04", "name": "Moulding"}, {"code": "MR-01", "name": "Multi Rip"},
            {"code": "MR-02", "name": "Multi Rip"}, {"code": "MR-03", "name": "Multi Rip"}
        ]),
        ('RF', [
            {"code": "FJ-01", "name": "Finger Joint Auto"}, {"code": "FJ-02", "name": "Finger Joint Auto"},
            {"code": "RF-01", "name": "RF Machine"}, {"code": "RF-02", "name": "RF Machine"},
            {"code": "RF-03", "name": "RF Machine"}, {"code": "MF-01", "name": "Moulding Finish"},
            {"code": "SP-01", "name": "Paint Sprayer"}, {"code": "OV-01", "name": "Oven"}
        ]),
        ('Finish', [{"code": "WBS-01", "name": "Wide Belt Sander"}]),
        ('Support', [
            {"code": "WBS-01", "name": "Wide Belt Sander"}, {"code": "WBS-02", "name": "Wide Belt Sander"},
            {"code": "WS-01", "name": "Whip Shaper"}, {"code": "FS-01", "name": "Finger Shaper"},
            {"code": "FS-02", "name": "Finger Shaper"}, {"code": "FS-03", "name": "Finger Shaper"},
            {"code": "FS-04", "name": "Finger Shaper"}, {"code": "FJ-01", "name": "Finger Joint"},
            {"code": "FJ-02", "name": "Finger Joint"}, {"code": "FJ-03", "name": "Finger Joint"},
            {"code": "FJ-04", "name": "Finger Joint"}, {"code": "MD-01", "name": "Moulding"},
            {"code": "MD-02", "name": "Moulding"}, {"code": "CP-01", "name": "Cool Press"},
            {"code": "CP-02", "name": "Cool Press"}
        ])
    ]
    for line, machines in lines:
        for m in machines:
            machines_data.append({"code": m["code"], "name": m["name"], "line": line})
    return jsonify({'success': True, 'machines': machines_data})

# ==================== PREVENTIVE REPORT ROUTES ====================

@app.route('/preventive_report')
def preventive_report():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    return render_template('preventive_report.html', session=session)

@app.route('/api/preventive/report')
def api_preventive_report():
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    
    local_tz = pytz.timezone('Asia/Jakarta')
    
    # Ambil semua task yang sudah completed
    completed_tasks = PreventiveTask.query.filter(
        PreventiveTask.status == 'completed',
        PreventiveTask.completed_at.isnot(None)
    ).order_by(PreventiveTask.completed_at.desc()).all()
    
    records = []
    for t in completed_tasks:
        completed_at_local = t.completed_at.astimezone(local_tz).isoformat() if t.completed_at else None
        
        records.append({
            'id': t.id,
            'machine_code': t.machine_code,
            'machine_line': t.machine_line,
            'task_name': t.task_name,
            'category': t.category,
            'interval_type': t.interval_type,
            'estimated_duration': t.estimated_duration,
            'completed_by': t.completed_by,
            'completed_nik': t.completed_nik,
            'completion_notes': t.completion_notes,
            'completion_photo': t.completion_photo,
            'completed_at': completed_at_local
        })
    
    return jsonify({'success': True, 'records': records})

# ==================== EXECUTIVE ROUTES ====================
@app.route('/executive')
def executive():
    if 'user_id' not in session or session.get('role') != 'top_management':
        flash('Akses ditolak. Hanya Top Management yang boleh masuk.', 'error')
        return redirect(url_for('login'))

    # Ambil semua data
    all_reports = Report.query.all()
    qc_reports = QCReport.query.all()

    # KPI Global
    total_tickets = len(all_reports) + len(qc_reports)
    open_tickets = (
        Report.query.filter_by(status='open').count() +
        QCReport.query.filter_by(status='open').count()
    )
    in_progress = Report.query.filter_by(status='in_progress').count()
    resolved = (
        Report.query.filter_by(status='resolved').count() +
        QCReport.query.filter_by(status='approved').count()
    )

    # Data per divisi + OEE contoh
    divisions_data = []
    for div in Division.query.all():
        reports_in_div = [r for r in all_reports if r.division_id == div.id]
        
        open_count = len([r for r in reports_in_div if r.status == 'open'])
        progress_count = len([r for r in reports_in_div if r.status == 'in_progress'])
        resolved_count = len([r for r in reports_in_div if r.status == 'resolved'])

        divisions_data.append({
            'name': div.name,
            'icon': div.icon,
            'route': f'/division/{div.id}' if div.name != 'Safety' else '/division_safety',
            'open': open_count,
            'in_progress': progress_count,
            'resolved': resolved_count,
            'oee': 88 if div.name == 'Maintenance' else 85
        })

    return render_template('executive.html',
                           total_tickets=total_tickets,
                           open_tickets=open_tickets,
                           in_progress=in_progress,
                           resolved=resolved,
                           divisions=divisions_data)

# ==================== SOCKET.IO EVENTS ====================
@socketio.on('connect')
def handle_connect():
    emit('connected', {'message': 'Terhubung ke Smart Andon System'})

# Optional: Broadcast status change
@socketio.on('status_change')
def handle_status_change(data):
    emit('status_update', data, broadcast=True)

print("=" * 50)
print("Registered Routes:")
for rule in app.url_map.iter_rules():
    print(f"  {rule.endpoint} -> {rule}")
print("=" * 50)

if __name__ == '__main__':
    socketio.run(app, debug=True, port=5000, allow_unsafe_werkzeug=True)