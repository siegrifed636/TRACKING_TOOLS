import os
import io
from flask import Flask, render_template, request, redirect, url_for, flash
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import BigInteger
from datetime import datetime, time, timedelta
import openpyxl
from openpyxl.chart import PieChart, Reference
from openpyxl.styles import Font, Border, Side, Alignment, PatternFill
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from flask_bcrypt import Bcrypt
import pytz
from collections import defaultdict

# --- KONFIGURASI APLIKASI DAN DATABASE ---
app = Flask(__name__)
app.config['SECRET_KEY'] = 'kunci-rahasia-final-yang-sangat-aman-dan-unik'
basedir = os.path.abspath(os.path.dirname(__file__))
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///' + os.path.join(basedir, 'database.db')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
db = SQLAlchemy(app)
bcrypt = Bcrypt(app)
login_manager = LoginManager(app)
login_manager.login_view = 'login'
login_manager.login_message_category = 'info'

# --- MODEL DATABASE ---
@login_manager.user_loader
def load_user(user_id):
    return User.query.get(int(user_id))

class User(db.Model, UserMixin):
    id = db.Column(db.Integer, primary_key=True)
    nama_lengkap = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(120), unique=True, nullable=False)
    password_hash = db.Column(db.String(60), nullable=False)
    role = db.Column(db.String(50), nullable=False)

class Tool(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    id_tool = db.Column(db.String(50), unique=True, nullable=False)
    tipe_tool = db.Column(db.String(100), nullable=False)
    stasiun = db.Column(db.String(50), nullable=False)
    proses = db.Column(db.String(50), nullable=False)
    jumlah_shot_per_baut = db.Column(db.Integer, nullable=False, default=1)
    max_shot = db.Column(db.BigInteger, nullable=False)
    current_shot = db.Column(db.BigInteger, default=0)
    status = db.Column(db.String(20), default='Aktif')
    last_update = db.Column(db.DateTime, default=datetime.utcnow)
    riwayat_servis = db.relationship('MaintenanceHistory', backref='tool', lazy=True, cascade="all, delete-orphan")
    
    @property
    def performance_status(self):
        if self.max_shot == 0: return {'status': 'UNKNOWN', 'color': 'secondary'}
        percentage = (self.current_shot / self.max_shot) * 100
        if percentage > 95: return {'status': 'CRITICAL', 'color': 'danger'}
        if percentage > 75: return {'status': 'WARNING', 'color': 'warning'}
        if percentage > 50: return {'status': 'DECENT', 'color': 'info'}
        return {'status': 'GOOD', 'color': 'success'}

class SukuCadang(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nama_barang = db.Column(db.String(100), unique=True, nullable=False)
    jumlah = db.Column(db.Integer, default=0, nullable=False)
    riwayat = db.relationship('RiwayatStok', backref='suku_cadang', lazy=True, cascade="all, delete-orphan")

class RiwayatStok(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    tipe_transaksi = db.Column(db.String(10), nullable=False)
    jumlah = db.Column(db.Integer, nullable=False)
    nama_pengambil = db.Column(db.String(100), nullable=True)
    timestamp = db.Column(db.DateTime, nullable=False)
    suku_cadang_id = db.Column(db.Integer, db.ForeignKey('suku_cadang.id'), nullable=False)
    tujuan = db.Column(db.String(100), nullable=True)

class MaintenanceHistory(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    kerusakan = db.Column(db.String(255), nullable=False)
    tanggal_mulai = db.Column(db.DateTime, nullable=False)
    tanggal_selesai = db.Column(db.DateTime, nullable=True)
    tool_id = db.Column(db.Integer, db.ForeignKey('tool.id'), nullable=False)

class AppSettings(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    key = db.Column(db.String(50), unique=True, nullable=False)
    value = db.Column(db.String(255), nullable=False)

# --- FUNGSI HELPER & LOGIKA INTI ---
PROSES_LIST = ['PBS', 'TRIMMING 1', 'CHASIS 1', 'TRIMMING 2', 'CHASIS 2', 'FINAL']

def get_wib_time():
    tz_wib = pytz.timezone('Asia/Jakarta')
    now_utc = datetime.utcnow()
    return now_utc.replace(tzinfo=pytz.utc).astimezone(tz_wib)

def get_app_status():
    settings = {s.key: s.value for s in AppSettings.query.all()}
    now_wib = get_wib_time()
    time_str = now_wib.strftime('%A, %d %B %Y - %H:%M:%S WIB')
    status = "OFF TIME"; color = "secondary"
    start_time_str = settings.get('jam_kerja_mulai', '07:30')
    end_time_str = settings.get('jam_kerja_selesai', '16:30')
    lunch_start_str = settings.get('jam_istirahat_mulai', '12:00')
    try:
        start_time = datetime.strptime(start_time_str, '%H:%M').time()
        end_time = datetime.strptime(end_time_str, '%H:%M').time()
        lunch_start = datetime.strptime(lunch_start_str, '%H:%M').time()
        lunch_end = (datetime.combine(datetime.today(), lunch_start) + timedelta(minutes=40)).time()
        break1_start, break1_end = time(10, 0), time(10, 5)
        break2_start, break2_end = time(15, 0), time(15, 5)
        current_time = now_wib.time()
        is_work_hours = start_time <= current_time < end_time
        is_break1 = break1_start <= current_time < break1_end
        is_break2 = break2_start <= current_time < break2_end
        is_lunch = lunch_start <= current_time < lunch_end
        prod_status = settings.get('status_produksi', 'Berjalan')
        if prod_status == 'Berhenti':
            return {'status': 'PRODUCTION STOPPED', 'color': 'danger', 'time_str': time_str, 'is_on_time': False}
        if is_work_hours:
            if is_break1 or is_break2 or is_lunch:
                status, color = "BREAK TIME", "warning"
            else:
                status, color = "ON TIME", "success"
    except (ValueError, TypeError):
        status, color = "CONFIG ERROR", "danger"
    return {'status': status, 'color': color, 'time_str': time_str, 'is_on_time': status == 'ON TIME'}

def update_tool_shots(tool):
    app_status = get_app_status()
    if not app_status['is_on_time']:
        tool.last_update = datetime.utcnow()
        db.session.commit()
        return
    time_since_last_update = datetime.utcnow() - tool.last_update
    minutes_passed = time_since_last_update.total_seconds() / 60
    if minutes_passed >= 3:
        num_intervals = int(minutes_passed // 3)
        shots_to_add = num_intervals * tool.jumlah_shot_per_baut
        if tool.current_shot + shots_to_add > tool.max_shot:
            tool.current_shot = tool.max_shot
        else:
            tool.current_shot += shots_to_add
        tool.last_update = datetime.utcnow()
        db.session.commit()

@app.context_processor
def inject_global_vars():
    return dict(app_status=get_app_status(), proses_list=PROSES_LIST)

# --- RUTE AUTENTIKASI ---
@app.route('/login', methods=['GET', 'POST'])
def login():
    if current_user.is_authenticated: return redirect(url_for('home'))
    if request.method == 'POST':
        user = User.query.filter_by(email=request.form.get('email')).first()
        if user and bcrypt.check_password_hash(user.password_hash, request.form.get('password')):
            login_user(user)
            flash(f'Login berhasil! Selamat datang kembali, {user.nama_lengkap}.', 'success')
            return redirect(url_for('home'))
        else:
            flash('Login gagal. Periksa kembali email dan password Anda.', 'danger')
    return render_template('login.html')

@app.route('/register', methods=['GET', 'POST'])
def register():
    if current_user.is_authenticated: return redirect(url_for('home'))
    if request.method == 'POST':
        if User.query.filter_by(email=request.form.get('email')).first():
            flash('Email tersebut sudah terdaftar.', 'warning')
            return redirect(url_for('register'))
        hashed_password = bcrypt.generate_password_hash(request.form.get('password')).decode('utf-8')
        new_user = User(nama_lengkap=request.form.get('nama_lengkap'), email=request.form.get('email'), password_hash=hashed_password, role=request.form.get('role'))
        db.session.add(new_user)
        db.session.commit()
        flash('Akun Anda berhasil dibuat! Silakan login.', 'success')
        return redirect(url_for('login'))
    return render_template('register.html')

@app.route('/logout')
@login_required
def logout():
    logout_user()
    flash('Anda telah berhasil logout.', 'info')
    return redirect(url_for('login'))

# --- RUTE-RUTE APLIKASI ---
@app.route('/')
@app.route('/home')
@login_required
def home():
    return render_template('home.html')

@app.route('/proses')
@login_required
def proses_redirect():
    if 'Leader' in current_user.role:
        proses_leader = current_user.role.replace('Leader ', '')
        return redirect(url_for('proses', nama_proses=proses_leader))
    return redirect(url_for('proses', nama_proses='PBS'))

@app.route('/proses/<string:nama_proses>')
@login_required
def proses(nama_proses):
    if 'Leader' in current_user.role and current_user.role.replace('Leader ', '') != nama_proses:
        flash('Anda tidak memiliki akses ke proses ini.', 'danger')
        return redirect(url_for('proses_redirect'))
    tools_in_proses = Tool.query.filter_by(proses=nama_proses, status='Aktif').order_by(Tool.id_tool).all()
    for tool in tools_in_proses:
        update_tool_shots(tool)
    return render_template('proses.html', tools_list=tools_in_proses, proses_aktif=nama_proses)

@app.route('/manajemen_tool')
@login_required
def manajemen_tool():
    tools_list = []
    if current_user.role == 'Supervisor':
        tools_list = Tool.query.order_by(Tool.proses, Tool.id_tool).all()
    elif 'Leader' in current_user.role:
        proses_leader = current_user.role.replace('Leader ', '')
        tools_list = Tool.query.filter_by(proses=proses_leader).order_by(Tool.id_tool).all()
    return render_template('manajemen_tool.html', tools_list=tools_list)

@app.route('/tambah_tool', methods=['POST'])
@login_required
def tambah_tool():
    if 'Leader' not in current_user.role: return redirect(url_for('home'))
    proses_leader = current_user.role.replace('Leader ', '')
    id_tool = request.form['id_tool']
    if Tool.query.filter_by(id_tool=id_tool).first():
        flash(f'ID Tool "{id_tool}" sudah ada. Gunakan ID lain.', 'danger')
        return redirect(url_for('manajemen_tool'))
    tool_baru = Tool(
        id_tool=id_tool, tipe_tool=request.form['tipe_tool'], stasiun=request.form['stasiun'],
        jumlah_shot_per_baut=int(request.form['jumlah_shot_per_baut']),
        max_shot=int(request.form['max_shot']), proses=proses_leader )
    db.session.add(tool_baru)
    db.session.commit()
    flash(f'Tool {id_tool} berhasil ditambahkan.', 'success')
    return redirect(url_for('manajemen_tool'))

@app.route('/edit_tool/<int:tool_id>', methods=['POST'])
@login_required
def edit_tool(tool_id):
    if 'Leader' not in current_user.role: return redirect(url_for('home'))
    tool = db.session.get(Tool, tool_id)
    if not tool or tool.proses != current_user.role.replace('Leader ', ''):
        flash('Akses tidak diizinkan atau tool tidak ditemukan.', 'danger')
        return redirect(url_for('manajemen_tool'))
    tool.tipe_tool = request.form['tipe_tool']
    tool.stasiun = request.form['stasiun']
    tool.jumlah_shot_per_baut = int(request.form['jumlah_shot_per_baut'])
    tool.max_shot = int(request.form['max_shot'])
    db.session.commit()
    flash(f'Data tool {tool.id_tool} berhasil diperbarui.', 'success')
    return redirect(url_for('manajemen_tool'))

@app.route('/hapus_tool/<int:tool_id>', methods=['POST'])
@login_required
def hapus_tool(tool_id):
    if 'Leader' not in current_user.role: return redirect(url_for('home'))
    tool = db.session.get(Tool, tool_id)
    if not tool or tool.proses != current_user.role.replace('Leader ', ''):
        flash('Akses tidak diizinkan atau tool tidak ditemukan.', 'danger')
        return redirect(url_for('manajemen_tool'))
    db.session.delete(tool)
    db.session.commit()
    flash(f'Tool {tool.id_tool} berhasil dihapus.', 'info')
    return redirect(url_for('manajemen_tool'))

@app.route('/lab_maintenance')
@login_required
def lab_maintenance():
    maintenance_list = []
    if current_user.role == 'Supervisor':
        maintenance_list = MaintenanceHistory.query.filter_by(tanggal_selesai=None).order_by(MaintenanceHistory.tanggal_mulai.desc()).all()
    elif 'Leader' in current_user.role:
        proses_leader = current_user.role.replace('Leader ', '')
        maintenance_list = MaintenanceHistory.query.join(Tool).filter(
            Tool.proses == proses_leader,
            MaintenanceHistory.tanggal_selesai == None
        ).order_by(MaintenanceHistory.tanggal_mulai.desc()).all()
    return render_template('lab_maintenance.html', maintenance_list=maintenance_list)

@app.route('/kirim_ke_lab/<int:tool_id>', methods=['POST'])
@login_required
def kirim_ke_lab(tool_id):
    if 'Leader' not in current_user.role: return redirect(url_for('home'))
    tool = db.session.get(Tool, tool_id)
    if tool:
        tool.status = 'Dalam Perbaikan'
        new_maintenance = MaintenanceHistory(kerusakan=request.form['kerusakan'], tool_id=tool.id, tanggal_mulai=get_wib_time())
        db.session.add(new_maintenance)
        db.session.commit()
        flash(f'Tool {tool.id_tool} telah dikirim ke lab.', 'warning')
        return redirect(url_for('proses', nama_proses=tool.proses))
    return redirect(url_for('proses_redirect'))

@app.route('/selesaikan_servis/<int:history_id>', methods=['POST'])
@login_required
def selesaikan_servis(history_id):
    if 'Leader' not in current_user.role: return redirect(url_for('home'))
    maintenance_record = db.session.get(MaintenanceHistory, history_id)
    if maintenance_record:
        maintenance_record.tanggal_selesai = get_wib_time()
        tool = maintenance_record.tool
        tool.status = 'Aktif'
        tool.current_shot = 0
        tool.last_update = datetime.utcnow()
        db.session.commit()
        flash(f'Servis untuk {tool.id_tool} telah selesai. Shot direset.', 'success')
    return redirect(url_for('lab_maintenance'))

@app.route('/tool_history/<int:tool_id>')
@login_required
def tool_history(tool_id):
    tool = db.session.get(Tool, tool_id)
    return render_template('tool_history.html', tool=tool)

@app.route('/stok_suku_cadang')
@login_required
def stok_suku_cadang():
    suku_cadang_list = SukuCadang.query.order_by(SukuCadang.nama_barang).all()
    riwayat_list = RiwayatStok.query.order_by(RiwayatStok.timestamp.desc()).all()
    return render_template('stok_suku_cadang.html', suku_cadang_list=suku_cadang_list, riwayat_list=riwayat_list)

@app.route('/tambah_stok', methods=['POST'])
@login_required
def tambah_stok():
    if current_user.role != 'Staf Gudang': return redirect(url_for('home'))
    nama_barang = request.form['nama_barang'].strip().title()
    try:
        jumlah = int(request.form['jumlah'])
        if jumlah <= 0: raise ValueError
    except ValueError:
        flash('Jumlah harus angka positif.', 'danger')
        return redirect(url_for('stok_suku_cadang'))
    barang = SukuCadang.query.filter_by(nama_barang=nama_barang).first()
    if barang: barang.jumlah += jumlah
    else:
        barang = SukuCadang(nama_barang=nama_barang, jumlah=jumlah)
        db.session.add(barang)
    riwayat = RiwayatStok(tipe_transaksi='TAMBAH', jumlah=jumlah, suku_cadang=barang, nama_pengambil=current_user.nama_lengkap, timestamp=get_wib_time())
    db.session.add(riwayat)
    db.session.commit()
    flash(f'Berhasil menambahkan {jumlah} {nama_barang}.', 'success')
    return redirect(url_for('stok_suku_cadang'))

@app.route('/ambil_stok', methods=['POST'])
@login_required
def ambil_stok():
    if current_user.role != 'Staf Gudang': return redirect(url_for('home'))
    id_barang = request.form['id_barang']
    tujuan = request.form['tujuan']
    try:
        jumlah_ambil = int(request.form['jumlah'])
        if jumlah_ambil <= 0: raise ValueError
    except ValueError:
        flash('Jumlah harus angka positif.', 'danger')
        return redirect(url_for('stok_suku_cadang'))
    barang = db.session.get(SukuCadang, int(id_barang))
    if not barang or barang.jumlah < jumlah_ambil:
        flash(f'Stok tidak mencukupi atau barang tidak ditemukan.', 'warning')
        return redirect(url_for('stok_suku_cadang'))
    barang.jumlah -= jumlah_ambil
    riwayat = RiwayatStok(tipe_transaksi='AMBIL', jumlah=jumlah_ambil, nama_pengambil=current_user.nama_lengkap, suku_cadang=barang, tujuan=tujuan, timestamp=get_wib_time())
    db.session.add(riwayat)
    db.session.commit()
    flash(f'Berhasil mengambil {jumlah_ambil} {barang.nama_barang}.', 'success')
    return redirect(url_for('stok_suku_cadang'))

@app.route('/pengaturan', methods=['GET', 'POST'])
@login_required
def pengaturan():
    if current_user.role != 'Supervisor': return redirect(url_for('home'))
    if request.method == 'POST':
        settings_keys = ['jam_kerja_mulai', 'jam_kerja_selesai', 'jam_istirahat_mulai', 'status_produksi']
        for key in settings_keys:
            setting = AppSettings.query.filter_by(key=key).first()
            if setting:
                setting.value = request.form.get(key)
            else:
                new_setting = AppSettings(key=key, value=request.form.get(key))
                db.session.add(new_setting)
        db.session.commit()
        flash('Pengaturan berhasil disimpan.', 'success')
        return redirect(url_for('pengaturan'))
    settings = {s.key: s.value for s in AppSettings.query.all()}
    return render_template('pengaturan.html', settings=settings)

@app.route('/history')
@login_required
def history():
    if current_user.role != 'Supervisor': return redirect(url_for('home'))
    proses_filter = request.args.get('proses', '')
    query = Tool.query
    if proses_filter:
        query = query.filter(Tool.proses == proses_filter)
    tools = query.order_by(Tool.proses).all()
    status_counts = {'GOOD': 0, 'DECENT': 0, 'WARNING': 0, 'CRITICAL': 0, 'UNKNOWN': 0}
    for tool in tools:
        status_counts[tool.performance_status['status']] += 1
    chart_data = {"labels": list(status_counts.keys()), "data": list(status_counts.values())}
    return render_template('history.html', tools=tools, chart_data=chart_data, filters={'proses': proses_filter})

def apply_styles_and_widths(ws, col_widths):
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width
    for row in ws.iter_rows():
        for cell in row:
            cell.border = thin_border
            if cell.row == 1:
                cell.font = header_font; cell.fill = header_fill; cell.alignment = Alignment(horizontal='center', vertical='center')

@app.route('/download_laporan/<string:jenis_laporan>')
@login_required
def download_laporan(jenis_laporan):
    if current_user.role != 'Supervisor': return redirect(url_for('home'))
    
    wb = openpyxl.Workbook()
    ws = wb.active
    
    proses_filter = request.args.get('proses', '')

    if jenis_laporan == 'status_tool':
        ws.title = "Laporan Status Tool"
        headers = ["ID Tool", "Tipe Tool", "Proses", "Status Performa", "Shot Terpakai", "Max Shot", "Sisa Shot"]
        ws.append(headers)
        
        query = Tool.query
        if proses_filter:
            query = query.filter(Tool.proses == proses_filter)
        tools = query.all()
        
        for tool in tools:
            ws.append([
                tool.id_tool, tool.tipe_tool, tool.proses, tool.performance_status['status'],
                tool.current_shot, tool.max_shot, (tool.max_shot - tool.current_shot)
            ])
        apply_styles_and_widths(ws, [20, 25, 15, 20, 15, 15, 15])
        
    elif jenis_laporan == 'riwayat_stok':
        ws.title = "Riwayat Transaksi Stok"
        headers = ["Waktu (WIB)", "Tipe", "Barang", "Jumlah", "Oleh", "Tujuan"]
        ws.append(headers)
        
        query = RiwayatStok.query
        # Note: Filtering stock history by tool process is complex, so we'll skip it for now.
        # Add date filtering if needed in the future.
        
        for riwayat in query.order_by(RiwayatStok.timestamp.desc()).all():
            wib_time = pytz.utc.localize(riwayat.timestamp).astimezone(pytz.timezone('Asia/Jakarta'))
            ws.append([
                wib_time.strftime('%Y-%m-%d %H:%M'), riwayat.tipe_transaksi, riwayat.suku_cadang.nama_barang,
                riwayat.jumlah, riwayat.nama_pengambil, riwayat.tujuan or '-'
            ])
        apply_styles_and_widths(ws, [20, 15, 25, 10, 25, 15])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name=f'laporan_{jenis_laporan}.xlsx')

if __name__ == '__main__':
    with app.app_context():
        db.create_all()
    app.run(debug=True)