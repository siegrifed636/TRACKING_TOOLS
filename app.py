# app.py (VERSI FINAL YANG SUDAH DIPERBAIKI)

import os
import io
from flask import Flask, render_template, request, redirect, url_for, session, flash, send_file
from flask_sqlalchemy import SQLAlchemy
from datetime import datetime
import openpyxl

# --- KONFIGURASI APLIKASI DAN DATABASE ---
app = Flask(__name__)
app.config['SECRET_KEY'] = 'kunci-rahasia-final-yang-lebih-aman'
basedir = os.path.abspath(os.path.dirname(__file__))
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///' + os.path.join(basedir, 'database.db')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
db = SQLAlchemy(app)


# --- MODEL DATABASE FINAL ---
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
    timestamp = db.Column(db.DateTime, default=datetime.utcnow)
    suku_cadang_id = db.Column(db.Integer, db.ForeignKey('suku_cadang.id'), nullable=False)

class Tool(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    id_tool = db.Column(db.String(50), unique=True, nullable=False)
    tipe_tool = db.Column(db.String(100), nullable=False)
    stasiun = db.Column(db.String(50), nullable=False)
    proses = db.Column(db.String(50), nullable=False)
    jumlah_shot_per_baut = db.Column(db.Integer, nullable=False)
    max_shot = db.Column(db.Integer, nullable=False)
    current_shot = db.Column(db.Integer, default=0)
    status = db.Column(db.String(20), default='Aktif') # 'Aktif', 'Dalam Perbaikan'
    riwayat_servis = db.relationship('MaintenanceHistory', backref='tool', lazy=True, cascade="all, delete-orphan")

class MaintenanceHistory(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    kerusakan = db.Column(db.String(255), nullable=False)
    tanggal_mulai = db.Column(db.DateTime, default=datetime.utcnow)
    tanggal_selesai = db.Column(db.DateTime, nullable=True)
    tool_id = db.Column(db.Integer, db.ForeignKey('tool.id'), nullable=False)

class AppSettings(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    key = db.Column(db.String(50), unique=True, nullable=False)
    value = db.Column(db.String(255), nullable=False)

# Data password peran
ROLE_PASSWORDS = {
    'Supervisor': 'pass_supervisor', 'Leader PBS': 'pass_pbs', 'Leader TRIMMING 1': 'pass_trim1',
    'Leader CHASIS 1': 'pass_chas1', 'Leader TRIMMING 2': 'pass_trim2', 'Leader CHASIS 2': 'pass_chas2',
    'Leader FINAL': 'pass_final', 'Staf Gudang': 'pass_gudang'
}

# --- RUTE-RUTE APLIKASI ---
@app.route('/', methods=['GET', 'POST'])
def login():
    if 'role' in session: return redirect(url_for('home'))
    if request.method == 'POST':
        nama_lengkap = request.form['nama_lengkap']
        role = request.form['role']
        password = request.form['password']
        if role in ROLE_PASSWORDS and password == ROLE_PASSWORDS[role]:
            session['nama_lengkap'] = nama_lengkap
            session['role'] = role
            flash(f'Login berhasil! Selamat datang, {nama_lengkap}.', 'success')
            return redirect(url_for('home'))
        else:
            flash('Role atau Password salah.', 'danger')
            return redirect(url_for('login'))
    return render_template('login.html')

@app.route('/home')
def home():
    if 'role' not in session: return redirect(url_for('login'))
    return render_template('home.html')

@app.route('/logout')
def logout():
    session.clear()
    flash('Anda telah berhasil logout.', 'info')
    return redirect(url_for('login'))

@app.route('/proses')
def proses():
    if 'role' not in session: return redirect(url_for('login'))
    is_supervisor = session['role'] == 'Supervisor'
    tools_list = []
    if is_supervisor:
        tools_list = Tool.query.filter_by(status='Aktif').order_by(Tool.proses, Tool.id_tool).all()
    elif 'Leader' in session['role']:
        proses_leader = session['role'].replace('Leader ', '')
        tools_list = Tool.query.filter_by(proses=proses_leader, status='Aktif').order_by(Tool.id_tool).all()
    return render_template('proses.html', tools_list=tools_list, is_supervisor=is_supervisor)

@app.route('/gunakan_tool/<int:tool_id>', methods=['POST'])
def gunakan_tool(tool_id):
    if 'Leader' not in session.get('role', ''): return redirect(url_for('login'))
    tool = db.session.get(Tool, tool_id)
    if tool:
        tool.current_shot += tool.jumlah_shot_per_baut
        db.session.commit()
        flash(f'Shot untuk {tool.id_tool} ditambahkan.', 'success')
    return redirect(url_for('proses'))

@app.route('/lab_maintenance')
def lab_maintenance():
    if 'role' not in session: return redirect(url_for('login'))
    is_supervisor = session['role'] == 'Supervisor'
    maintenance_list = []
    if is_supervisor:
        maintenance_list = MaintenanceHistory.query.filter_by(tanggal_selesai=None).order_by(MaintenanceHistory.tanggal_mulai.desc()).all()
    elif 'Leader' in session['role']:
        proses_leader = session['role'].replace('Leader ', '')
        maintenance_list = MaintenanceHistory.query.join(Tool).filter(
            Tool.proses == proses_leader,
            MaintenanceHistory.tanggal_selesai == None
        ).order_by(MaintenanceHistory.tanggal_mulai.desc()).all()
    return render_template('lab_maintenance.html', maintenance_list=maintenance_list, is_supervisor=is_supervisor)

@app.route('/kirim_ke_lab/<int:tool_id>', methods=['POST'])
def kirim_ke_lab(tool_id):
    if 'Leader' not in session.get('role', ''): return redirect(url_for('login'))
    tool = db.session.get(Tool, tool_id)
    if tool:
        tool.status = 'Dalam Perbaikan'
        kerusakan = request.form['kerusakan']
        new_maintenance = MaintenanceHistory(kerusakan=kerusakan, tool_id=tool.id)
        db.session.add(new_maintenance)
        db.session.commit()
        flash(f'Tool {tool.id_tool} telah dikirim ke lab maintenance.', 'warning')
    return redirect(url_for('proses'))

@app.route('/selesaikan_servis/<int:history_id>', methods=['POST'])
def selesaikan_servis(history_id):
    if 'Leader' not in session.get('role', ''): return redirect(url_for('login'))
    maintenance_record = db.session.get(MaintenanceHistory, history_id)
    if maintenance_record:
        maintenance_record.tanggal_selesai = datetime.utcnow()
        tool = maintenance_record.tool
        tool.status = 'Aktif'
        tool.current_shot = 0
        db.session.commit()
        flash(f'Servis untuk {tool.id_tool} telah selesai. Shot direset.', 'success')
    return redirect(url_for('lab_maintenance'))

@app.route('/tool_history/<int:tool_id>')
def tool_history(tool_id):
    if 'role' not in session: return redirect(url_for('login'))
    tool = db.session.get(Tool, tool_id)
    return render_template('tool_history.html', tool=tool)

@app.route('/manajemen_tool')
def manajemen_tool():
    if 'role' not in session: return redirect(url_for('login'))
    is_supervisor = session['role'] == 'Supervisor'
    tools_list = []
    if is_supervisor:
        tools_list = Tool.query.order_by(Tool.proses, Tool.id_tool).all()
    elif 'Leader' in session['role']:
        proses_leader = session['role'].replace('Leader ', '')
        tools_list = Tool.query.filter_by(proses=proses_leader).order_by(Tool.id_tool).all()
    return render_template('manajemen_tool.html', tools_list=tools_list, is_supervisor=is_supervisor)

@app.route('/tambah_tool', methods=['POST'])
def tambah_tool():
    if 'Leader' not in session.get('role', ''): return redirect(url_for('login'))
    proses_leader = session['role'].replace('Leader ', '')
    id_tool = request.form['id_tool']
    existing_tool = Tool.query.filter_by(id_tool=id_tool).first()
    if existing_tool:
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
def edit_tool(tool_id):
    if 'Leader' not in session.get('role', ''): return redirect(url_for('login'))
    tool = db.session.get(Tool, tool_id)
    if not tool: return redirect(url_for('manajemen_tool'))
    proses_leader = session['role'].replace('Leader ', '')
    if tool.proses != proses_leader:
        flash('Akses tidak diizinkan.', 'danger')
        return redirect(url_for('manajemen_tool'))
    tool.tipe_tool = request.form['tipe_tool']
    tool.stasiun = request.form['stasiun']
    tool.jumlah_shot_per_baut = int(request.form['jumlah_shot_per_baut'])
    tool.max_shot = int(request.form['max_shot'])
    db.session.commit()
    flash(f'Data tool {tool.id_tool} berhasil diperbarui.', 'success')
    return redirect(url_for('manajemen_tool'))

@app.route('/hapus_tool/<int:tool_id>', methods=['POST'])
def hapus_tool(tool_id):
    if 'Leader' not in session.get('role', ''): return redirect(url_for('login'))
    tool = db.session.get(Tool, tool_id)
    if not tool: return redirect(url_for('manajemen_tool'))
    proses_leader = session['role'].replace('Leader ', '')
    if tool.proses != proses_leader:
        flash('Akses tidak diizinkan.', 'danger')
        return redirect(url_for('manajemen_tool'))
    db.session.delete(tool)
    db.session.commit()
    flash(f'Tool {tool.id_tool} berhasil dihapus.', 'info')
    return redirect(url_for('manajemen_tool'))

@app.route('/stok_suku_cadang')
def stok_suku_cadang():
    if 'role' not in session: return redirect(url_for('login'))
    is_supervisor = session['role'] == 'Supervisor'
    semua_suku_cadang = SukuCadang.query.order_by(SukuCadang.nama_barang).all()
    semua_riwayat = RiwayatStok.query.order_by(RiwayatStok.timestamp.desc()).all()
    return render_template('stok_suku_cadang.html', suku_cadang_list=semua_suku_cadang, riwayat_list=semua_riwayat, is_supervisor=is_supervisor)

@app.route('/tambah_stok', methods=['POST'])
def tambah_stok():
    if 'Staf Gudang' not in session.get('role', ''): return redirect(url_for('login'))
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
    riwayat = RiwayatStok(tipe_transaksi='TAMBAH', jumlah=jumlah, suku_cadang=barang)
    db.session.add(riwayat)
    db.session.commit()
    flash(f'Berhasil menambahkan {jumlah} {nama_barang}.', 'success')
    return redirect(url_for('stok_suku_cadang'))

@app.route('/ambil_stok', methods=['POST'])
def ambil_stok():
    if 'Staf Gudang' not in session.get('role', ''): return redirect(url_for('login'))
    id_barang = request.form['id_barang']
    nama_pengambil = request.form['nama_pengambil'].strip().title()
    try:
        jumlah_ambil = int(request.form['jumlah'])
        if jumlah_ambil <= 0: raise ValueError
    except ValueError:
        flash('Jumlah harus angka positif.', 'danger')
        return redirect(url_for('stok_suku_cadang'))
    barang = db.session.get(SukuCadang, id_barang)
    if not barang:
        flash('Barang tidak ditemukan.', 'danger')
        return redirect(url_for('stok_suku_cadang'))
    if barang.jumlah < jumlah_ambil:
        flash(f'Stok {barang.nama_barang} tidak mencukupi (tersisa {barang.jumlah}).', 'warning')
        return redirect(url_for('stok_suku_cadang'))
    barang.jumlah -= jumlah_ambil
    riwayat = RiwayatStok(tipe_transaksi='AMBIL', jumlah=jumlah_ambil, nama_pengambil=nama_pengambil, suku_cadang=barang)
    db.session.add(riwayat)
    db.session.commit()
    flash(f'Berhasil mengambil {jumlah_ambil} {barang.nama_barang}.', 'success')
    return redirect(url_for('stok_suku_cadang'))

@app.route('/pengaturan', methods=['GET', 'POST'])
def pengaturan():
    if session.get('role') != 'Supervisor':
        flash('Anda tidak memiliki akses.', 'danger')
        return redirect(url_for('home'))
    if request.method == 'POST':
        settings_keys = ['jam_kerja_mulai', 'jam_kerja_selesai', 'status_produksi']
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

@app.route('/download_laporan/<string:jenis_laporan>')
def download_laporan(jenis_laporan):
    if session.get('role') != 'Supervisor': return redirect(url_for('home'))
    wb = openpyxl.Workbook()
    ws = wb.active
    if jenis_laporan == 'stok':
        ws.title = "Laporan Stok Suku Cadang"
        headers = ["ID", "Nama Barang", "Jumlah Tersedia"]
        ws.append(headers)
        for barang in SukuCadang.query.all():
            ws.append([barang.id, barang.nama_barang, barang.jumlah])
    elif jenis_laporan == 'riwayat_stok':
        ws.title = "Riwayat Transaksi Stok"
        headers = ["Waktu", "Tipe", "Barang", "Jumlah", "Pengambil"]
        ws.append(headers)
        for riwayat in RiwayatStok.query.order_by(RiwayatStok.timestamp.desc()).all():
            ws.append([riwayat.timestamp.strftime('%Y-%m-%d %H:%M:%S'), riwayat.tipe_transaksi, riwayat.suku_cadang.nama_barang, riwayat.jumlah, riwayat.nama_pengambil or '-'])
    elif jenis_laporan == 'riwayat_servis':
        ws.title = "Riwayat Servis Tool"
        headers = ["ID Tool", "Tipe Tool", "Proses", "Kerusakan", "Mulai Servis", "Selesai Servis"]
        ws.append(headers)
        for history in MaintenanceHistory.query.order_by(MaintenanceHistory.tanggal_mulai.desc()).all():
            ws.append([
                history.tool.id_tool, history.tool.tipe_tool, history.tool.proses,
                history.kerusakan, history.tanggal_mulai.strftime('%Y-%m-%d %H:%M:%S'),
                history.tanggal_selesai.strftime('%Y-%m-%d %H:%M:%S') if history.tanggal_selesai else 'Masih diperbaiki'
            ])
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name=f'laporan_{jenis_laporan}.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/history')
def history():
    if session.get('role') != 'Supervisor': return redirect(url_for('home'))
    riwayat_stok = RiwayatStok.query.order_by(RiwayatStok.timestamp.desc()).limit(20).all()
    riwayat_servis = MaintenanceHistory.query.order_by(MaintenanceHistory.tanggal_mulai.desc()).limit(20).all()
    return render_template('history.html', riwayat_stok=riwayat_stok, riwayat_servis=riwayat_servis)

# --- MENJALANKAN APLIKASI ---
if __name__ == '__main__':
    with app.app_context():
        db.create_all()
    app.run(debug=True)