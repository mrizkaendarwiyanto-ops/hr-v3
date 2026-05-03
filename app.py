#!/usr/bin/env python3
"""
HRD Karyawan Management System - Complete HR Application
Requirements: pip install flask flask-sqlalchemy openpyxl flask-mail
"""

import os, sys, json, csv, io, base64, hashlib, secrets, string, random, datetime, time, uuid, difflib
from functools import wraps
from decimal import Decimal

from flask import (Flask, request, redirect, url_for, session, render_template_string,
                   jsonify, flash, send_file, make_response, abort, get_flashed_messages)
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from sqlalchemy.exc import SQLAlchemyError
import warnings
warnings.filterwarnings("ignore", category=DeprecationWarning, module="sqlalchemy")
import os, sys, json, csv, io, base64, hashlib, secrets, string, random, datetime, time, uuid, difflib
from functools import wraps
from decimal import Decimal

try:
    import openpyxl
    HAS_XLS = True
except ImportError:
    HAS_XLS = False

try:
    from flask_mail import Mail, Message
    HAS_MAIL = True
except ImportError:
    HAS_MAIL = False

# ====================== CONFIG ======================
app = Flask(__name__)
app.secret_key = secrets.token_hex(32)
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///' + os.path.join(BASE_DIR, 'hrd_data.db')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024
app.config['UPLOAD_FOLDER'] = os.path.join(BASE_DIR, 'uploads')
app.config['MAIL_SERVER'] = 'smtp.gmail.com'
app.config['MAIL_PORT'] = 587
app.config['MAIL_USE_TLS'] = True
app.config['MAIL_USERNAME'] = ''
app.config['MAIL_PASSWORD'] = ''
app.config['MAIL_DEFAULT_SENDER'] = ''

for d in ['uploads', 'uploads/photos', 'uploads/docs', 'uploads/assets', 'uploads/tickets', 'uploads/nama_foto', 'uploads/asset_holder']:
    os.makedirs(os.path.join(BASE_DIR, d), exist_ok=True)

db = SQLAlchemy(app)
mail = Mail(app) if HAS_MAIL else None

# Konstanta untuk onerror agar tidak pakai backslash di f-string
ONERR_HIDE = 'onerror="this.style.display=&#39;none&#39;"'
ONERR_PIC = 'onerror="this.src=&#39;https://picsum.photos/seed/default/36/36.jpg&#39;"'

# ====================== LICENSE ======================
LICENSE_PACKAGES = {
    'basic': {'name': 'Basic', 'menus': ['dashboard', 'employees', 'payroll'], 'max_emp': 50, 'root': False},
    'pro': {'name': 'Pro', 'menus': ['dashboard', 'employees', 'payroll', 'finance', 'inventory'], 'max_emp': 200, 'root': False},
    'premium': {'name': 'Premium', 'menus': ['dashboard', 'employees', 'applications', 'attendance', 'leaves', 'payroll', 'finance', 'inventory', 'ticketing', 'aux', 'settings', 'logs'], 'max_emp': 99999, 'root': False},
}
FREE_MENUS = ['dashboard', 'employees', 'applications', 'job_positions', 'attendance', 'leaves', 'payroll', 'finance', 'inventory', 'asset_holder', 'documents', 'ticketing', 'aux', 'settings', 'logs']
DOC_PREFIXES = {
    'SOP': 'SOP', 'PKS': 'PKS', 'Kontrak': 'KTR', 'Kontrak Perjanjian': 'KTR',
    'MoU': 'MoU', 'Surat': 'SR', 'SK': 'SK', 'Surat Keputusan': 'SK',
    'Surat Perintah': 'SP', 'Instruksi Kerja': 'IN', 'Berita Acara': 'BA',
    'Nota Dinas': 'ND', 'Memo': 'MM', 'Perjanjian': 'PJR', 'Addendum': 'ADM',
    'Laporan': 'LAP', 'Proposal': 'PRO', 'Klaim': 'KLM', 'Undangan': 'UDG',
}
DEPT_CODES = {
    'IT': 'IT', 'GA': 'GA', 'HR': 'HR', 'HRD': 'HR', 'Finance': 'FIN', 'FIN': 'FIN',
    'Management': 'MGT', 'MGT': 'MGT', 'Administrasi': 'ADM', 'ADM': 'ADM',
    'Operational': 'OPS', 'OPS': 'OPS', 'Marketing': 'MKT', 'MKT': 'MKT',
    'Legal': 'LEG', 'Umum': 'UMM', 'Direksi': 'DIR', 'Akuntansi': 'AKT',
}
DOC_FIELDS = [
    ('nomor_surat', 'Nomor Surat'), ('jenis_dokumen', 'Jenis Dokumen'),
    ('departemen', 'Departemen'), ('perihal', 'Perihal'),
    ('tanggal', 'Tanggal'), ('tanggal_berlaku', 'Tgl Berlaku'),
    ('tanggal_berakhir', 'Tgl Berakhir'), ('pihak_pertama', 'Pihak Pertama'),
    ('pihak_kedua', 'Pihak Kedua'), ('nominal', 'Nominal'),
    ('deskripsi', 'Deskripsi'), ('status', 'Status'),
]
FREE_MAX = 99999

# ====================== MODELS ======================
class License(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    code = db.Column(db.String(30), unique=True, nullable=False)
    package = db.Column(db.String(20), nullable=False)
    is_active = db.Column(db.Boolean, default=True)
    activated_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)

class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password = db.Column(db.String(256), nullable=False)
    email = db.Column(db.String(120))
    role = db.Column(db.String(20), default='user')
    employee_id = db.Column(db.Integer, db.ForeignKey('employee.id'), nullable=True)
    is_active = db.Column(db.Boolean, default=True)
    reset_token = db.Column(db.String(100))
    reset_expires = db.Column(db.DateTime)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)
    last_login = db.Column(db.DateTime)
    employee = db.relationship('Employee', backref='user_account', uselist=False)
    menu_access = db.Column(db.Text)  # JSON array of allowed menu keys

class Employee(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    no_masuk = db.Column(db.String(20))
    nik = db.Column(db.String(20), unique=True)
    nik_hyundai = db.Column(db.String(50)) # <--- TAMBAHAN BARU
    wilayah = db.Column(db.String(100))
    nama = db.Column(db.String(100), nullable=False)
    foto = db.Column(db.String(255))
    project = db.Column(db.String(100))
    departement = db.Column(db.String(100)) # <--- TAMBAHAN BARU
    level_karyawan = db.Column(db.String(50)) # <--- TAMBAHKAN BARIS INI
    jabatan = db.Column(db.String(100))
    join_date_psg = db.Column(db.Date)
    masa_kerja = db.Column(db.String(50))
    status_approve = db.Column(db.String(20), default='APPROVE')
    rekrut_baru = db.Column(db.String(20))
    jenis_karyawan = db.Column(db.String(30))
    gender = db.Column(db.String(2))
    pendidikan_terakhir = db.Column(db.String(50))
    status_tk = db.Column(db.String(5))
    status_nikah = db.Column(db.String(20))
    jumlah_anak = db.Column(db.Integer, default=0)
    email_pribadi = db.Column(db.String(120))
    tempat_lahir = db.Column(db.String(100))
    tanggal_lahir = db.Column(db.Date)
    npwp = db.Column(db.String(30))
    no_ktp = db.Column(db.String(30))
    no_kk = db.Column(db.String(30))
    nama_ibu = db.Column(db.String(100))
    alamat_ktp = db.Column(db.Text)
    alamat_domisili = db.Column(db.Text)
    no_rek = db.Column(db.String(30))
    agama = db.Column(db.String(20))
    gol_darah = db.Column(db.String(5))
    no_bpjs_tk = db.Column(db.String(30))
    no_bpjs_kes = db.Column(db.String(30))
    no_hp = db.Column(db.String(20))
    emergency_contact = db.Column(db.String(20))
    nama_emergency = db.Column(db.String(100))
    kontrak_lama = db.Column(db.String(50))
    kontrak_baru = db.Column(db.String(50))
    status_pkwt = db.Column(db.String(20))
    end_date_contract = db.Column(db.Date)
    resign_date = db.Column(db.Date)
    periode_pkwt = db.Column(db.String(50))
    ket = db.Column(db.Text)
    emp_status = db.Column(db.String(20), default='Aktif')
    keterangan_mutasi = db.Column(db.Text)
    is_pending = db.Column(db.Boolean, default=False)
    pending_data = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.datetime.utcnow, onupdate=datetime.datetime.utcnow)

class Application(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    email = db.Column(db.String(120), nullable=False)
    nama_lengkap = db.Column(db.String(100), nullable=False)
    tempat_lahir = db.Column(db.String(100))
    tanggal_lahir = db.Column(db.Date)
    jenis_kelamin = db.Column(db.String(10))
    alamat = db.Column(db.Text)
    kabupaten = db.Column(db.String(100))
    provinsi = db.Column(db.String(100))
    pendidikan = db.Column(db.String(50))
    prodi = db.Column(db.String(100))
    no_telepon = db.Column(db.String(20))
    pekerjaan = db.Column(db.String(100))
    cv = db.Column(db.String(255))
    ijazah = db.Column(db.String(255))
    foto = db.Column(db.String(255))
    ktp = db.Column(db.String(255))
    kk = db.Column(db.String(255))
    skck = db.Column(db.String(255))
    ijazah_file = db.Column(db.String(255))
    transkip = db.Column(db.String(255))
    file_pendukung = db.Column(db.String(255))
    lv1_status = db.Column(db.String(20), default='pending')
    lv2_status = db.Column(db.String(20), default='pending')
    lv3_status = db.Column(db.String(20), default='pending')
    lv1_user = db.Column(db.Integer)
    lv2_user = db.Column(db.Integer)
    lv3_user = db.Column(db.Integer)
    lv1_note = db.Column(db.Text)
    lv2_note = db.Column(db.Text)
    lv3_note = db.Column(db.Text)
    status = db.Column(db.String(20), default='pending')
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)

class Attendance(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    employee_id = db.Column(db.Integer, db.ForeignKey('employee.id'), nullable=False)
    tanggal = db.Column(db.Date, default=datetime.date.today)
    jam_masuk = db.Column(db.Time)
    jam_keluar = db.Column(db.Time)
    ip_address = db.Column(db.String(50))
    lokasi = db.Column(db.String(255))
    lat = db.Column(db.Float)
    lng = db.Column(db.Float)
    status = db.Column(db.String(20), default='hadir')
    foto = db.Column(db.String(255))
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)
    employee = db.relationship('Employee', backref='attendances')

class LeaveRequest(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    employee_id = db.Column(db.Integer, db.ForeignKey('employee.id'), nullable=False)
    jenis = db.Column(db.String(30))
    tanggal_mulai = db.Column(db.Date)
    tanggal_selesai = db.Column(db.Date)
    jam_mulai = db.Column(db.Time)
    jam_selesai = db.Column(db.Time)
    keterangan = db.Column(db.Text)
    status = db.Column(db.String(20), default='pending')
    approved_by = db.Column(db.Integer)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)
    employee = db.relationship('Employee', backref='leave_requests')

class Payroll(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    no = db.Column(db.Integer)
    nik = db.Column(db.String(20))
    nama = db.Column(db.String(100))
    posisi = db.Column(db.String(100))
    perusahaan = db.Column(db.String(100))
    lokasi = db.Column(db.String(100))
    join_date = db.Column(db.Date)
    resign_date = db.Column(db.Date)
    ptkp = db.Column(db.String(10))
    gaji_pokok = db.Column(db.Float, default=0)
    gaji_pokok_harian = db.Column(db.Float, default=0)
    hari_kerja = db.Column(db.Integer, default=0)
    gaji = db.Column(db.Float, default=0)
    tunjangan = db.Column(db.Float, default=0)
    lembur = db.Column(db.Float, default=0)
    insentif = db.Column(db.Float, default=0)
    uang_makan = db.Column(db.Float, default=0)
    uang_bensin = db.Column(db.Float, default=0)
    thp = db.Column(db.Float, default=0)
    rapel = db.Column(db.Float, default=0)
    kompensasi_pkwt = db.Column(db.Float, default=0)
    pph21 = db.Column(db.Float, default=0)
    bpjs_kes_k = db.Column(db.Float, default=0)
    bpjs_tk_jht_k = db.Column(db.Float, default=0)
    bpjs_tk_jp_k = db.Column(db.Float, default=0)
    total_bpjs_tk_k = db.Column(db.Float, default=0)
    total_pot_bpjs = db.Column(db.Float, default=0)
    bpjs_kes_p = db.Column(db.Float, default=0)
    bpjs_tk_jht_p = db.Column(db.Float, default=0)
    bpjs_tk_jkk_p = db.Column(db.Float, default=0)
    bpjs_tk_jkm_p = db.Column(db.Float, default=0)
    bpjs_tk_jp_p = db.Column(db.Float, default=0)
    total_bpjs_tk_p = db.Column(db.Float, default=0)
    total_beban_p = db.Column(db.Float, default=0)
    total_bpjs_kes_all = db.Column(db.Float, default=0)
    total_bpjs_tk_all = db.Column(db.Float, default=0)
    total_pot_beban = db.Column(db.Float, default=0)
    bpjs_kes_tag = db.Column(db.Float, default=0)
    bpjs_tk_tag = db.Column(db.Float, default=0)
    total_tagihan = db.Column(db.Float, default=0)
    denda_fraud = db.Column(db.Float, default=0)
    deposit = db.Column(db.Float, default=0)
    denda_presensi = db.Column(db.Float, default=0)
    total_potongan = db.Column(db.Float, default=0)
    gaji_diterima = db.Column(db.Float, default=0)
    hold_gaji = db.Column(db.Float, default=0)
    gaji_transfer = db.Column(db.Float, default=0)
    no_rek = db.Column(db.String(30))
    bank = db.Column(db.String(50))
    nama_rekening = db.Column(db.String(100))
    email = db.Column(db.String(120))
    periode = db.Column(db.String(20))
    slip_sent = db.Column(db.DateTime)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)

class FinanceTransaction(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    tanggal = db.Column(db.Date)
    kategori = db.Column(db.String(50))
    jenis = db.Column(db.String(20))
    deskripsi = db.Column(db.Text)
    jumlah = db.Column(db.Float, default=0)
    bukti = db.Column(db.String(255))
    created_by = db.Column(db.Integer)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)

class Asset(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    scope = db.Column(db.String(50))
    jenis = db.Column(db.String(100))
    merk = db.Column(db.String(100))
    type_barang = db.Column(db.String(100))
    foto_barang = db.Column(db.String(255))
    tanggal_pembelian = db.Column(db.Date)
    foto_nota = db.Column(db.String(255))
    code_number = db.Column(db.String(100))
    serial_number = db.Column(db.String(100))
    sn_charger = db.Column(db.String(100))
    imei_1 = db.Column(db.String(50))
    imei_2 = db.Column(db.String(50))
    warna = db.Column(db.String(30))
    status = db.Column(db.String(20), default='available')
    tanggal_penyerahan = db.Column(db.Date)
    ruangan = db.Column(db.String(50))
    project = db.Column(db.String(100))
    jabatan = db.Column(db.String(100))
    pengguna = db.Column(db.String(100))
    lain_lain = db.Column(db.Text)
    foto_lain = db.Column(db.String(255))
    keterangan = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.datetime.utcnow, onupdate=datetime.datetime.utcnow)

class AssetHandover(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    asset_id = db.Column(db.Integer, db.ForeignKey('asset.id'))
    scope = db.Column(db.String(50))
    pengguna = db.Column(db.String(100))
    jabatan = db.Column(db.String(100))
    project = db.Column(db.String(100))
    ruangan = db.Column(db.String(50))
    asset_condition = db.Column(db.String(20), default='baik')
    catatan = db.Column(db.Text)
    admin_signed = db.Column(db.Boolean, default=False)
    admin_name = db.Column(db.String(100))
    admin_signature = db.Column(db.Text)
    it_signed = db.Column(db.Boolean, default=False)
    it_name = db.Column(db.String(100))
    it_signature = db.Column(db.Text)
    manager_signed = db.Column(db.Boolean, default=False)
    manager_name = db.Column(db.String(100))
    manager_signature = db.Column(db.Text)
    user_signed = db.Column(db.Boolean, default=False)
    user_name = db.Column(db.String(100))
    user_signature = db.Column(db.Text)
    email_sent = db.Column(db.Boolean, default=False)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)
    asset = db.relationship('Asset', backref='handovers')

class AssetHolder(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    employee_id = db.Column(db.Integer, db.ForeignKey('employee.id'), nullable=True)
    nama_karyawan = db.Column(db.String(100))
    project = db.Column(db.String(100))
    jabatan = db.Column(db.String(100))
    no_loker = db.Column(db.String(50))
    ruangan = db.Column(db.String(100))
    merk_type_smartphone = db.Column(db.String(100))
    sn_smartphone = db.Column(db.String(100))
    foto_smartphone = db.Column(db.String(255))
    type_pc_laptop = db.Column(db.String(100))
    sn_pc_laptop = db.Column(db.String(100))
    foto_pc_laptop = db.Column(db.String(255))
    sn_charger_pc_laptop = db.Column(db.String(100))
    foto_charger_pc_laptop = db.Column(db.String(255))
    type_headset = db.Column(db.String(100))
    sn_headset = db.Column(db.String(100))
    foto_headset = db.Column(db.String(255))
    type_mouse = db.Column(db.String(100))
    sn_mouse = db.Column(db.String(100))
    foto_mouse = db.Column(db.String(255))
    type_converter_lan = db.Column(db.String(100))
    sn_converter_lan = db.Column(db.String(100))
    foto_converter_lan = db.Column(db.String(255))
    type_eksternal = db.Column(db.String(100))
    sn_hdd_eksternal = db.Column(db.String(100))
    foto_hdd_eksternal = db.Column(db.String(255))
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.datetime.utcnow, onupdate=datetime.datetime.utcnow)
    employee = db.relationship('Employee', backref='asset_holders')    

class Ticket(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    tanggal = db.Column(db.DateTime, default=datetime.datetime.utcnow)
    pelapor = db.Column(db.String(100))
    project = db.Column(db.String(100))
    jabatan = db.Column(db.String(100))
    ruangan = db.Column(db.String(50))
    nama_kendala = db.Column(db.String(100))
    detail_kendala = db.Column(db.Text)
    foto_bukti = db.Column(db.String(255))
    kategori = db.Column(db.String(50))
    status = db.Column(db.String(20), default='open')
    assigned_to = db.Column(db.Integer)
    activity_cat = db.Column(db.String(100))
    case_cat = db.Column(db.String(100))
    detail_cat = db.Column(db.String(100))
    detail_req = db.Column(db.Text)
    root_cause = db.Column(db.Text)
    closed_by = db.Column(db.Integer)
    closed_at = db.Column(db.DateTime)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)

class AuxRecord(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    employee_id = db.Column(db.Integer, db.ForeignKey('employee.id'), nullable=False)
    tipe = db.Column(db.String(30))
    clock_in = db.Column(db.DateTime)
    clock_out = db.Column(db.DateTime)
    ip_address = db.Column(db.String(50))
    lokasi = db.Column(db.String(255))
    created_by = db.Column(db.Integer)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)
    employee = db.relationship('Employee', backref='aux_records')

class ActivityLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer)
    username = db.Column(db.String(80))
    action = db.Column(db.String(100))
    detail = db.Column(db.Text)
    ip_address = db.Column(db.String(50))
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)

class Setting(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    key = db.Column(db.String(100), unique=True, nullable=False)
    value = db.Column(db.Text)

class OptionList(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    category = db.Column(db.String(50), nullable=False)
    value = db.Column(db.String(100), nullable=False)

class ChangeRequest(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    employee_id = db.Column(db.Integer, db.ForeignKey('employee.id'), nullable=False)
    changed_fields = db.Column(db.Text)
    status = db.Column(db.String(20), default='pending')
    approved_by = db.Column(db.Integer)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)
    employee = db.relationship('Employee', backref='change_requests')

class JobPosition(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nama = db.Column(db.String(150), nullable=False)
    deskripsi = db.Column(db.Text)
    kualifikasi = db.Column(db.Text)
    is_active = db.Column(db.Boolean, default=True)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)    

class CompanyDocument(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nomor_surat = db.Column(db.String(60))
    jenis_dokumen = db.Column(db.String(50))
    departemen = db.Column(db.String(50))
    perihal = db.Column(db.String(255))
    tanggal = db.Column(db.Date)
    tanggal_berlaku = db.Column(db.Date)
    tanggal_berakhir = db.Column(db.Date)
    pihak_pertama = db.Column(db.String(200))
    pihak_kedua = db.Column(db.String(200))
    nominal = db.Column(db.Float, default=0)
    deskripsi = db.Column(db.Text)
    file_path = db.Column(db.String(255))
    status = db.Column(db.String(20), default='Aktif')
    created_by = db.Column(db.Integer)
    created_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.datetime.utcnow, onupdate=datetime.datetime.utcnow)

class Trash(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    model_name = db.Column(db.String(50))  # Nama tabel asal (e.g., 'Employee', 'Application')
    original_id = db.Column(db.Integer)    # ID asli data sebelum dihapus
    data = db.Column(db.Text)              # JSON data lengkap hasil serialisasi
    deleted_by = db.Column(db.Integer)
    deleted_at = db.Column(db.DateTime, default=datetime.datetime.utcnow)

# ====================== HELPERS ======================
# Mapping menu untuk akses per-user (role superadmin & root)
MENU_ACCESS_LIST = [
    ('dashboard',            'Dashboard',              'fa-tachometer-alt', ''),
    ('employees',            'Data Karyawan',          'fa-users',           ''),
    ('employees_rekap',      'Rekap Karyawan',        'fa-table',           'employees'),
    ('employees_grafik',     'Grafik Karyawan',       'fa-chart-bar',       'employees'),
    ('employees_bulk_photo', 'Upload Foto Karyawan',  'fa-images',          'employees'),
    ('applications',         'Lamaran Pekerjaan',     'fa-briefcase',       ''),
    ('job_positions',        'Pekerjaan',             'fa-tags',            ''),
    ('attendance',           'Absensi',               'fa-fingerprint',     ''),
    ('leaves',               'Pengajuan',             'fa-clipboard-list',  ''),
    ('payroll',              'Penggajian',            'fa-money-bill-wave', ''),
    ('finance',              'Transaksi Keuangan',    'fa-exchange-alt',    ''),
    ('inventory',            'Aset Persediaan',       'fa-boxes',           ''),
    ('asset_holder',         'Pemegang/Pembawa Asset','fa-hand-holding',    ''),
    ('documents',            'Dokumen Perusahaan',    'fa-file-contract',   ''),
    ('ticketing',            'Tiket',                 'fa-ticket-alt',       ''),
    ('aux',                  'AUX Karyawan',          'fa-clock',           ''),
    ('leveling',             'Level Karyawan',        'fa-layer-group',     ''), # <--- TAMBAHKAN BARIS INI
    ('settings',             'Pengaturan',            'fa-cog',             ''),
]

# ====================== HELPERS ======================

def get_user_permissions(user_obj):
    """
    Ambil dictionary permission user.
    Format lama (list): ['employees', 'settings'] -> dianggap full access (edit) agar backward compatible.
    Format baru (dict): {'employees': 'edit', 'payroll': 'view'}.
    Return: dict {'menu_key': 'level'} atau {} jika kosong/superadmin.
    """
    if not user_obj:
        return {}
    # Superadmin & Root selalu punya akses penuh
    if user_obj.role in ('root', 'superadmin'):
        # Return semua menu dengan level edit
        return {k: 'edit' for k, l, i, p in MENU_ACCESS_LIST}
    
    if not user_obj.menu_access:
        return {}
    
    try:
        data = json.loads(user_obj.menu_access)
        # Deteksi format lama (list of strings)
        if isinstance(data, list):
            # Konversi format lama ke format baru (dianggap edit)
            return {k: 'edit' for k in data}
        elif isinstance(data, dict):
            return data
        return {}
    except Exception:
        return {}

def user_menu_allowed(menu_key, user_obj, min_level='view'):
    """
    Cek apakah user boleh mengakses menu tertentu.
    min_level: 'view' (hanya lihat) atau 'edit' (bisa ubah).
    """
    perms = get_user_permissions(user_obj)
    
    # Jika superadmin/root, helper get_user_permissions sudah handle, tapi double check
    if user_obj and user_obj.role in ('root', 'superadmin'):
        return True

    level = perms.get(menu_key)
    if not level:
        return False
    
    # Hierarki: edit > view
    levels = {'view': 1, 'edit': 2}
    current_level = levels.get(level, 0)
    required_level = levels.get(min_level, 0)
    
    return current_level >= required_level

def menu_access_required(menu_key, min_level='view'):
    """
    Decorator untuk melindungi route berdasarkan hak akses menu.
    Usage: @menu_access_required('employees', 'edit')
    """
    def decorator(f):
        @wraps(f)
        def wrapped(*args, **kwargs):
            if 'user_id' not in session:
                flash('Silakan login kembali.', 'warning')
                return redirect(url_for('login'))
            
            u = User.query.get(session['user_id'])
            if not u:
                session.clear()
                return redirect(url_for('login'))
            
            if not user_menu_allowed(menu_key, u, min_level):
                flash(f'Akses ditolak. Anda tidak memiliki izin "{min_level}" untuk menu ini.', 'danger')
                return redirect(url_for('dashboard'))
            
            return f(*args, **kwargs)
        return wrapped
    return decorator

def get_user_permissions(user_obj):
    """
    Ambil dictionary permission user.
    Format lama (list): ['employees', 'settings'] -> dianggap full access (edit) agar backward compatible.
    Format baru (dict): {'employees': 'edit', 'payroll': 'view'}.
    Return: dict {'menu_key': 'level'} atau {} jika kosong/superadmin.
    """
    if not user_obj:
        return {}
    # Superadmin & Root selalu punya akses penuh
    if user_obj.role in ('root', 'superadmin'):
        # Return semua menu dengan level edit
        return {k: 'edit' for k, l, i, p in MENU_ACCESS_LIST}
    
    if not user_obj.menu_access:
        return {}
    
    try:
        data = json.loads(user_obj.menu_access)
        # Deteksi format lama (list of strings)
        if isinstance(data, list):
            # Konversi format lama ke format baru (dianggap edit)
            return {k: 'edit' for k in data}
        elif isinstance(data, dict):
            return data
        return {}
    except Exception:
        return {}

def user_menu_allowed(menu_key, user_obj, min_level='view'):
    """
    Cek apakah user boleh mengakses menu tertentu.
    min_level: 'view' (hanya lihat) atau 'edit' (bisa ubah).
    """
    perms = get_user_permissions(user_obj)
    
    # Jika superadmin/root, helper get_user_permissions sudah handle, tapi double check
    if user_obj and user_obj.role in ('root', 'superadmin'):
        return True

    level = perms.get(menu_key)
    if not level:
        return False
    
    # Hierarki: edit > view
    levels = {'view': 1, 'edit': 2}
    current_level = levels.get(level, 0)
    required_level = levels.get(min_level, 0)
    
    return current_level >= required_level

def menu_access_required(menu_key, min_level='view'):
    """
    Decorator untuk melindungi route berdasarkan hak akses menu.
    Usage: @menu_access_required('employees', 'edit')
    """
    def decorator(f):
        @wraps(f)
        def wrapped(*args, **kwargs):
            if 'user_id' not in session:
                flash('Silakan login kembali.', 'warning')
                return redirect(url_for('login'))
            
            u = User.query.get(session['user_id'])
            if not u:
                session.clear()
                return redirect(url_for('login'))
            
            if not user_menu_allowed(menu_key, u, min_level):
                flash(f'Akses ditolak. Anda tidak memiliki izin "{min_level}" untuk menu ini.', 'danger')
                return redirect(url_for('dashboard'))
            
            return f(*args, **kwargs)
        return wrapped
    return decorator

def get_lic():
    l = License.query.filter_by(is_active=True).first()
    return LICENSE_PACKAGES.get(l.package, {}) if l else {}

def menu_ok(m):
    li = get_lic()
    return m in (li.get('menus', []) if li else FREE_MENUS)

def max_emp():
    li = get_lic()
    return li.get('max_emp', FREE_MAX) if li else FREE_MAX

def log_act(uid, uname, action, detail='', changes=None):
    """Catat log aktifitas dengan detail lengkap.
    Format detail bisa string (legacy) atau dict (baru, direkomendas).
    Untuk operasi import/export/upload/download, gunakan format dict."""
    log_data = {
        'msg': detail or '',
        'method': request.method,
        'url': request.full_path if request.full_path else request.path,
        'user_agent': (request.headers.get('User-Agent', '-') or '-')[:200],
        'referrer': (request.headers.get('Referer', '-') or '-')[:200],
        'content_type': request.content_type or '',
    }
    if changes:
        log_data['changes'] = changes
    db.session.add(ActivityLog(
        user_id=uid,
        username=uname,
        action=action,
        detail=json.dumps(log_data, ensure_ascii=False, default=str),
        ip_address=request.remote_addr
    ))
    try:
        db.session.commit()
    except Exception:
        db.session.rollback()


def log_act_batch(uid, uname, action, detail='', items=None):
    """Log untuk operasi batch (import, hapus banyak, dll).
    items = list of dict, setiap dict berisi minimal {'id', 'nama', 'nik'}."""
    log_data = {
        'msg': detail or '',
        'method': request.method,
        'url': request.full_path if request.full_path else request.path,
        'user_agent': (request.headers.get('User-Agent', '-') or '-')[:200],
        'count': len(items) if items else 0,
        'items': items if items else [],
    }
    db.session.add(ActivityLog(
        user_id=uid,
        username=uname,
        action=action,
        detail=json.dumps(log_data, ensure_ascii=False, default=str),
        ip_address=request.remote_addr
    ))
    try:
        db.session.commit()
    except Exception:
        db.session.rollback()


def log_io(uid, uname, action, io_type, io_source, io_target, filename='', file_size=0, extra=None):
    """Helper khusus untuk log Import/Export/Upload/Download.
    
    io_type: 'IMPORT' | 'EXPORT' | 'UPLOAD' | 'DOWNLOAD'
    io_source: dari mana (nama file, filter, dll)
    io_target: ke mana (database tabel, file format, dll)
    filename: nama file yang diupload/diunduh
    file_size: ukuran file dalam bytes
    extra: dict tambahan (row_count, skip_count, items, errors, dll)
    """
    detail_data = {
        'io_type': io_type,
        'source': io_source,
        'target': io_target,
        'filename': filename or '-',
        'file_size': file_size,
        'file_size_human': _fmt_size(file_size) if file_size else '-',
    }
    if extra:
        detail_data.update(extra)
    log_act(uid, uname, action, 
             detail='{} {} dari {} ke {}'.format(
                 io_type, filename or '-', io_source, io_target),
             changes=detail_data)


def _fmt_size(size_bytes):
    """Format ukuran file ke human-readable."""
    if not size_bytes or size_bytes == 0:
        return '-'
    for unit in ['B', 'KB', 'MB', 'GB']:
        if size_bytes < 1024:
            return f"{size_bytes:.1f} {unit}"
        size_bytes /= 1024
    return f"{size_bytes:.1f} TB"

def gen_lic():
    return ''.join(random.choices(string.ascii_uppercase + string.digits, k=30))

def role_req(*roles):
    def w(f):
        @wraps(f)
        def d(*a, **kw):
            if 'user_id' not in session:
                return redirect(url_for('login'))
            u = User.query.get(session['user_id'])
            if not u or (u.role not in roles):
                flash('Akses ditolak!', 'danger')
                return redirect(url_for('dashboard'))
            return f(*a, **kw)
        return d
    return w

def get_set(k, d=''):
    s = Setting.query.filter_by(key=k).first()
    return s.value if s else d

def set_set(k, v):
    s = Setting.query.filter_by(key=k).first()
    if s:
        s.value = v
    else:
        db.session.add(Setting(key=k, value=v))
    db.session.commit()

def fd(d):
    return d.strftime('%Y-%m-%d') if d else ''

def utc_to_wib(dt, fmt='%Y-%m-%d %H:%M:%S'):
    """Konversi UTC ke WIB (Jakarta, UTC+7)."""
    if not dt:
        return '-'
    try:
        from datetime import timedelta
        return (dt + timedelta(hours=7)).strftime(fmt)
    except Exception:
        return dt.strftime(fmt) if hasattr(dt, 'strftime') else str(dt)
    try:
        n = float(n)
    except (ValueError, TypeError):
        return ""
    if n == 0:
        return ""
    formatted = "{:,.0f}".format(n)
    formatted = formatted.replace(",", "X").replace(".", ",").replace("X", ".")
    return formatted

def get_next_no_masuk():
    """Ambil no_masuk terbesar dari SEMUA karyawan (aktif, mutasi, resign),
    lalu return nomor berikutnya dengan format 4 digit (0001, 0002, ...)."""
    all_no_masuk = db.session.query(Employee.no_masuk).filter(
        Employee.no_masuk != None,
        Employee.no_masuk != ''
    ).all()

    max_num = 0
    for (nm,) in all_no_masuk:
        try:
            num = int(str(nm).strip())
            if num > max_num:
                max_num = num
        except (ValueError, TypeError):
            continue

    return str(max_num + 1).zfill(4)

def generate_doc_number(jenis_dokumen, departemen):
    """Generate nomor surat otomatis: PREFIX/DEPT/SEQ/YEAR
    Contoh: SOP/IT/001/2025, PKS/GA/012/2025"""
    prefix = DOC_PREFIXES.get(jenis_dokumen, jenis_dokumen[:3].upper() if jenis_dokumen else 'DOC')
    dept = DEPT_CODES.get(departemen, departemen[:3].upper() if departemen else 'UMM')
    year = str(datetime.date.today().year)
    base = prefix + '/' + dept + '/'

    last_doc = CompanyDocument.query.filter(
        CompanyDocument.nomor_surat.like(base + '%/' + year),
        CompanyDocument.nomor_surat != None,
        CompanyDocument.nomor_surat != ''
    ).order_by(CompanyDocument.nomor_surat.desc()).first()

    next_seq = 1
    if last_doc:
        try:
            parts = last_doc.nomor_surat.split('/')
            if len(parts) == 4:
                next_seq = int(parts[2]) + 1
        except (ValueError, IndexError):
            pass

    return base + str(next_seq).zfill(3) + '/' + year

def parse_date_flex(val):
    if not val:
        return None
    val = str(val).strip()
    if not val:
        return None
    try:
        num = float(val)
        if 30000 < num < 60000:
            return (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(num))).date()
    except ValueError:
        pass
    indo_bulan = {
        'januari': 1, 'februari': 2, 'maret': 3, 'april': 4, 'mei': 5, 'juni': 6,
        'juli': 7, 'agustus': 8, 'september': 9, 'oktober': 10, 'november': 11, 'desember': 12,
        'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6,
        'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12
    }
    for fmt in ['%Y-%m-%d', '%Y-%m-%d %H:%M:%S', '%d/%m/%Y', '%d-%m-%Y', '%m/%d/%Y', '%Y/%m/%d', '%d %b %Y', '%d %B %Y', '%b %d, %Y']:
        try:
            return datetime.datetime.strptime(val, fmt).date()
        except ValueError:
            continue
    parts = val.lower().replace(',', '').split()
    if len(parts) == 3:
        try:
            d = int(parts[0])
            m = indo_bulan.get(parts[1])
            y = int(parts[2])
            if m and 1 <= d <= 31 and 1900 <= y <= 2100:
                return datetime.date(y, m, d)
        except (ValueError, TypeError, IndexError):
            pass
    return None

def up_file(f, sub='', old_path=''):
    """Upload file ke subfolder. Selalu tambah UUID prefix agar tidak cache browser. Hapus file lama jika old_path diberikan."""
    if not f:
        return ''
    fn_sec = secure_filename(f.filename)
    if not fn_sec:
        return ''
    # Hapus file lama jika ada
    if old_path:
        old_full = os.path.join(app.config['UPLOAD_FOLDER'], old_path)
        if os.path.exists(old_full):
            try:
                os.remove(old_full)
            except Exception:
                pass
    # Selalu tambah UUID prefix agar nama file unik dan browser tidak cache
    fn_sec = uuid.uuid4().hex[:8] + '_' + fn_sec
    # Pastikan subfolder ada
    full_sub = os.path.join(app.config['UPLOAD_FOLDER'], sub)
    if not os.path.exists(full_sub):
        os.makedirs(full_sub, exist_ok=True)
    path = os.path.join(full_sub, fn_sec)
    f.save(path)
    return os.path.join(sub, fn_sec)


def del_file(rel_path):
    """Hapus file berdasarkan relative path dari UPLOAD_FOLDER."""
    if not rel_path:
        return
    full_path = os.path.join(app.config['UPLOAD_FOLDER'], rel_path)
    if os.path.exists(full_path):
        try:
            os.remove(full_path)
        except Exception:
            pass

def hesc(s):
    """Escape karakter HTML untuk aman dimasukkan ke atribut value"""
    return str(s or '').replace('&', '&amp;').replace('"', '&quot;').replace('<', '&lt;').replace('>', '&gt;')

_foto_name_cache = {}

def serialize_model(obj):
    """Ubah object SQLAlchemy menjadi JSON string untuk disimpan di Trash."""
    d = {}
    for col in obj.__table__.columns:
        val = getattr(obj, col.name)
        if isinstance(val, (datetime.datetime, datetime.date)):
            val = val.isoformat()
        elif isinstance(val, Decimal):
            val = float(val)
        d[col.name] = val
    return json.dumps(d, ensure_ascii=False)

def move_to_trash(model_name, obj):
    """Pindahkan data ke Trash sebelum dihapus permanen."""
    t = Trash(
        model_name=model_name,
        original_id=obj.id,
        data=serialize_model(obj),
        deleted_by=session.get('user_id')
    )
    db.session.add(t)
    # Catatan: File fisik (foto/dokumen) TIDAK dihapus di sini agar bisa di-restore.
    # Hanya record database yang dihapus di fungsi pemanggil.

def match_foto_by_name(nama):
    """Cari file foto di folder uploads/nama_foto/ berdasarkan kesamaan nama karyawan (>=70%)."""
    if not nama:
        return None
    nama_clean = nama.strip().upper()
    if nama_clean in _foto_name_cache:
        return _foto_name_cache[nama_clean]
    foto_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'nama_foto')
    if not os.path.exists(foto_dir):
        _foto_name_cache[nama_clean] = None
        return None
    best_file = None
    best_ratio = 0
    for f in os.listdir(foto_dir):
        if not f.lower().endswith(('.jpg', '.jpeg', '.png')):
            continue
        name_only = os.path.splitext(f)[0].strip().upper()
        ratio = difflib.SequenceMatcher(None, nama_clean, name_only).ratio()
        if ratio >= 0.7 and ratio > best_ratio:
            best_ratio = ratio
            best_file = f
    result = 'nama_foto/' + best_file if best_file else None
    _foto_name_cache[nama_clean] = result
    return result

def generate_slip_html(p):
    comp_name = get_set('comp_name', 'HRD System')
    html = '<div style="font-family:Arial,sans-serif;max-width:700px;margin:0 auto;border:1px solid #ccc;border-radius:10px;overflow:hidden">'
    html += '<div style="background:linear-gradient(135deg,#0984E3,#0652DD);color:#fff;padding:20px;text-align:center">'
    html += '<h2 style="margin:0;font-size:22px">SLIP GAJI</h2>'
    html += '<p style="margin:4px 0 0;opacity:.8;font-size:13px">' + comp_name + '</p>'
    html += '<p style="margin:2px 0 0;opacity:.7;font-size:12px">Periode: ' + (p.periode or '-') + '</p></div>'
    html += '<div style="padding:20px">'
    html += '<table style="width:100%;font-size:13px;margin-bottom:15px;border-collapse:collapse">'
    html += '<tr><td style="padding:4px 8px;background:#f8f9fa;border:1px solid #eee;font-weight:600;width:35%">Nama</td><td style="padding:4px 8px;border:1px solid #eee">' + (p.nama or '-') + '</td><td style="padding:4px 8px;background:#f8f9fa;border:1px solid #eee;font-weight:600;width:25%">NIK</td><td style="padding:4px 8px;border:1px solid #eee">' + (p.nik or '-') + '</td></tr>'
    html += '<tr><td style="padding:4px 8px;background:#f8f9fa;border:1px solid #eee;font-weight:600">Posisi</td><td style="padding:4px 8px;border:1px solid #eee">' + (p.posisi or '-') + '</td><td style="padding:4px 8px;background:#f8f9fa;border:1px solid #eee;font-weight:600">Perusahaan</td><td style="padding:4px 8px;border:1px solid #eee">' + (p.perusahaan or '-') + '</td></tr>'
    html += '<tr><td style="padding:4px 8px;background:#f8f9fa;border:1px solid #eee;font-weight:600">Lokasi</td><td style="padding:4px 8px;border:1px solid #eee">' + (p.lokasi or '-') + '</td><td style="padding:4px 8px;background:#f8f9fa;border:1px solid #eee;font-weight:600">Hari Kerja</td><td style="padding:4px 8px;border:1px solid #eee">' + str(p.hari_kerja or 0) + '</td></tr>'
    html += '</table>'
    def sect(title, items, color='#0984E3'):
        h = '<table style="width:100%;border-collapse:collapse;font-size:12px;margin-bottom:12px">'
        h += '<tr style="background:' + color + ';color:#fff"><td style="padding:8px 10px;font-weight:700" colspan="2">' + title + '</td></tr>'
        for lb, val in items:
            h += '<tr><td style="padding:5px 10px;border:1px solid #eee">' + lb + '</td><td style="padding:5px 10px;border:1px solid #eee;text-align:right;font-weight:600">' + val + '</td></tr>'
        h += '</table>'
        return h
    html += sect('PENDAPATAN', [('Gaji Pokok', fn(p.gaji_pokok)), ('Gaji Pokok/Hari', fn(p.gaji_pokok_harian)), ('Gaji', fn(p.gaji)), ('Tunjangan', fn(p.tunjangan)), ('Lembur', fn(p.lembur)), ('Insentif', fn(p.insentif)), ('Uang Makan', fn(p.uang_makan)), ('Uang Bensin', fn(p.uang_bensin)), ('THP', fn(p.thp)), ('Rapel', fn(p.rapel)), ('Kompensasi PKWT', fn(p.kompensasi_pkwt))])
    html += sect('POTONGAN', [('PPh 21', fn(p.pph21)), ('BPJS Kes (1%)', fn(p.bpjs_kes_k)), ('BPJS TK JHT (2%)', fn(p.bpjs_tk_jht_k)), ('BPJS TK JP (1%)', fn(p.bpjs_tk_jp_k)), ('Total Potongan BPJS', fn(p.total_pot_bpjs)), ('Denda Fraud', fn(p.denda_fraud)), ('Deposit', fn(p.deposit)), ('Denda Presensi', fn(p.denda_presensi)), ('Total Potongan', fn(p.total_potongan))], '#E74C3C')
    html += '<table style="width:100%;border-collapse:collapse;font-size:15px;margin-bottom:12px">'
    html += '<tr style="background:#27AE60;color:#fff;font-weight:bold"><td style="padding:10px">GAJI DITERIMA</td><td style="padding:10px;text-align:right">' + fn(p.gaji_diterima) + '</td></tr>'
    html += '<tr style="background:#f0f0f0"><td style="padding:8px">Hold Gaji</td><td style="padding:8px;text-align:right">' + fn(p.hold_gaji) + '</td></tr>'
    html += '<tr style="background:#0984E3;color:#fff;font-weight:bold"><td style="padding:10px">GAJI TRANSFER</td><td style="padding:10px;text-align:right">' + fn(p.gaji_transfer) + '</td></tr></table>'
    html += '<div style="border-top:2px solid #0984E3;padding-top:10px;font-size:12px;color:#666">'
    html += '<p style="margin:0 0 4px"><strong>Transfer ke:</strong> ' + (p.bank or '-') + '</p>'
    html += '<p style="margin:0 0 4px"><strong>No. Rekening:</strong> ' + (p.no_rek or '-') + '</p>'
    html += '<p style="margin:0"><strong>a/n:</strong> ' + (p.nama_rekening or '-') + '</p></div></div></div>'
    return html

def foto_url(foto_field, updated_at=None, nama=None):
    """Generate URL foto dengan cache-busting agar selalu fresh setelah edit.
    Jika foto_field kosong, coba cocokkan dari folder nama_foto/."""
    if foto_field:
        url = '/uploads/' + foto_field
        if updated_at:
            try:
                ts = int(updated_at.timestamp())
                url += '?v=' + str(ts)
            except Exception:
                pass
        return url
    if nama:
        matched = match_foto_by_name(nama)
        if matched:
            return '/uploads/' + matched
    return ''

EMP_FIELDS = [
    ('no_masuk', 'NO MASUK'), ('nik', 'NIK'), ('nik_hyundai', 'NIK HYUNDAI'), 
    ('wilayah', 'WILAYAH'), ('nama', 'NAMA'),
    ('project', 'PROJECT'), ('departement', 'DEPARTEMENT'), ('jabatan', 'JABATAN'), ('level_karyawan', 'LEVEL KARYAWAN'),
    ('join_date_psg', 'JOIN DATE PSG'),
    ('masa_kerja', 'MASA KERJA'), ('emp_status', 'STATUS KARYAWAN'),
    ('rekrut_baru', 'REKRUT BARU'), ('jenis_karyawan', 'JENIS KARYAWAN'),
    ('gender', 'GENDER (L/P)'), ('pendidikan_terakhir', 'PENDIDIKAN TERAKHIR'),
    ('status_tk', 'STATUS (TK/K/K2/K3)'), ('status_nikah', 'STATUS (NIKAH)'),
    ('jumlah_anak', 'JUMLAH ANAK'), ('email_pribadi', 'ALAMAT EMAIL'),
    ('tempat_lahir', 'TEMPAT LAHIR'), ('tanggal_lahir', 'TANGGAL LAHIR'),
    ('npwp', 'NPWP'), ('no_ktp', 'NO. KTP'), ('no_kk', 'NO. KK'),
    ('nama_ibu', 'NAMA IBU KANDUNG'), ('alamat_ktp', 'ALAMAT KTP'),
    ('alamat_domisili', 'ALAMAT DOMISILI'), ('no_rek', 'NO. REK'), ('agama', 'AGAMA'),
    ('gol_darah', 'GOL. DARAH'), ('no_bpjs_tk', 'NO. BPJS TK'),
    ('no_bpjs_kes', 'NO. BPJS KESEHATAN'), ('no_hp', 'NO. HP'),
    ('emergency_contact', 'EMERGENCY CONTACT'), ('nama_emergency', 'NAMA EMERGENCY'),
    ('kontrak_lama', 'KONTRAK LAMA'), ('kontrak_baru', 'KONTRAK BARU'),
    ('status_pkwt', 'STATUS PKWT'), ('end_date_contract', 'END DATE CONTRACT'), ('resign_date', 'RESIGN DATE'),
    ('periode_pkwt', 'PERIODE PKWT'), ('ket', 'KET')
]

# ====================== BASE TEMPLATE ======================
def base(title, content, active=''):
    role = session.get('role', '')
    uname = session.get('username', '')
    lic_name = get_lic().get('name', 'Free')

    # Ambil setting logo dan nama perusahaan
    comp_name = get_set('comp_name', 'HRD System')
    comp_logo = get_set('comp_logo', '')

    # Ambil data user yang sedang login untuk cek menu_access
    current_user = None
    if 'user_id' in session:
        current_user = User.query.get(session['user_id'])

    mns = []
    # === LOGIKA MENU BARU DENGAN CEK HAK AKSES ===
    if menu_ok('dashboard'):
        if user_menu_allowed('dashboard', current_user):
            mns.append(('Dashboard', 'dashboard', 'fa-tachometer-alt'))
    if menu_ok('employees'):
        if user_menu_allowed('employees', current_user):
            mns.append(('Data Karyawan', 'employees', 'fa-users', ''))
        if user_menu_allowed('employees_rekap', current_user):
            mns.append(('Rekap Karyawan', 'employees/rekap', 'fa-table', 'employees'))
        if user_menu_allowed('employees_grafik', current_user):
            mns.append(('Grafik Karyawan', 'employees/grafik', 'fa-chart-bar', 'employees'))
        if user_menu_allowed('employees_bulk_photo', current_user):
            mns.append(('Upload Foto Karyawan', 'employees/bulk_photo', 'fa-images', 'employees'))
    if menu_ok('applications'):
        if user_menu_allowed('applications', current_user):
            mns.append(('Lamaran Pekerjaan', 'applications', 'fa-briefcase'))
    if menu_ok('job_positions'):
        if user_menu_allowed('job_positions', current_user):
            mns.append(('Pekerjaan', 'job_positions', 'fa-tags'))
    if menu_ok('inventory'):
        if user_menu_allowed('inventory', current_user):
            mns.append(('Inventory Asset', 'inventory', 'fa-boxes'))
    if menu_ok('asset_holder'):
        if user_menu_allowed('asset_holder', current_user):
            mns.append(('Pemegang / Pembawa Asset', 'asset_holder', 'fa-hand-holding'))
    if menu_ok('documents'):
        if user_menu_allowed('documents', current_user):
            mns.append(('Dokumen Perusahaan', 'documents', 'fa-file-contract'))
    if menu_ok('leveling'):
        if user_menu_allowed('leveling', current_user):
            mns.append(('Level Karyawan', 'leveling', 'fa-layer-group'))
    if menu_ok('settings'):
        if user_menu_allowed('settings', current_user):
            mns.append(('Setting', 'settings', 'fa-cog'))
    if menu_ok('logs') and role in ('superadmin', 'admin', 'root'):
        mns.append(('Log Aktifitas', 'logs', 'fa-history'))
    if session.get('role') in ('root', 'superadmin'):
        mns.append(('Sampah', 'trash', 'fa-trash-alt'))

    nav_items = ''
    for item in mns:
        l, r, i = item[0], item[1], item[2]
        p = item[3] if len(item) > 3 else ''
        is_sub = bool(p)
        if not is_sub:
            cls = 'active' if active == r else ''
            nav_items += '<a href="/' + r + '" class="nl ' + cls + '"><i class="fas ' + i + '"></i><span>' + l + '</span></a>'
        else:
            cls = 'active' if request.path.startswith('/' + p) else ''
            nav_items += '<a href="/' + r + '" class="nl nl-sub ' + cls + '"><i class="fas ' + i + '" style="font-size:11px"></i><span>' + l + '</span></a>'

    # Render Logo atau Icon default
    logo_html = ''
    if comp_logo:
        logo_html = '<img src="/uploads/' + comp_logo + '" style="max-height:40px; max-width:100%; margin-bottom:6px; object-fit:contain" alt="Logo">'
    else:
        logo_html = '<i class="fas fa-building" style="font-size:28px; color:#fff; margin-bottom:6px"></i>'

    html = '''<!DOCTYPE html><html lang="id"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>''' + title + ''' - ''' + comp_name + '''</title>
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
<link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css" rel="stylesheet">
<link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@300;400;500;600;700;800&display=swap" rel="stylesheet">
<style>
:root{--p:#0984E3;--pl:#74B9FF;--pd:#0652DD;--ac:#00CEC9;--sc:#00B894;--wa:#FDCB6E;--da:#FF7675;--dk:#2D3436;--g1:#F8F9FA;--g2:#E9ECEF;--g3:#DEE2E6;--g5:#ADB5BD;--g7:#495057;--sb:linear-gradient(180deg,#0652DD,#0984E3 50%,#00CEC9);--cs:0 2px 12px rgba(0,0,0,.06);--ch:0 8px 30px rgba(0,0,0,.1)}
*{margin:0;padding:0;box-sizing:border-box}body{font-family:'Plus Jakarta Sans',sans-serif;background:var(--g1);color:var(--dk);min-height:100vh}
#loadingOverlay{position:fixed;top:0;left:0;width:100%;height:100%;background:rgba(0,0,0,0.6);z-index:99999;display:none;justify-content:center;align-items:center;flex-direction:column;backdrop-filter:blur(2px)}
.spinner{width:50px;height:50px;border:5px solid rgba(255,255,255,0.3);border-top-color:#fff;border-radius:50%;animation:spin 1s linear infinite}
.loading-text{color:#fff;margin-top:15px;font-size:14px;font-weight:600;letter-spacing:1px}
@keyframes spin{to{transform:rotate(360deg)}}
.sb{position:fixed;left:0;top:0;width:240px;height:100vh;background:var(--sb);z-index:1000;overflow-y:auto;transition:transform .3s}
.sb-hd{position:sticky;top:0;z-index:2;background:var(--sb);padding:16px 16px;text-align:center;border-bottom:1px solid rgba(255,255,255,.15)}
.sb-hd h3{color:#fff;font-weight:800;font-size:16px;letter-spacing:-.5px}.sb-hd small{color:rgba(255,255,255,.7);font-size:10px;text-transform:uppercase;letter-spacing:2px}
.nl{display:flex;align-items:center;gap:8px;padding:9px 16px;color:rgba(255,255,255,.8);text-decoration:none;font-size:12px;font-weight:500;transition:all .2s;border-left:3px solid transparent}
.nl:hover{background:rgba(255,255,255,.1);color:#fff;border-left-color:rgba(255,255,255,.5)}
.nl.active{background:rgba(255,255,255,.15);color:#fff;border-left-color:var(--wa);font-weight:600}
.nl i{width:18px;text-align:center;font-size:13px}.mc{margin-left:240px;min-height:100vh}
.ng{cursor:pointer;user-select:none}
.ng-hd{display:flex;align-items:center;gap:8px;padding:9px 16px;color:rgba(255,255,255,.95);font-size:11px;font-weight:700;transition:all .25s;border-left:3px solid transparent;text-transform:uppercase;letter-spacing:.3px}
.ng-hd:hover{background:rgba(255,255,255,.08)}
.ng-hd.open{background:rgba(255,255,255,.13);border-left-color:var(--wa)}
.ng-chv{transition:transform .3s ease;font-size:7px;width:14px;height:14px;line-height:14px;text-align:center;flex-shrink:0;border:1px solid rgba(255,255,255,.35);border-radius:3px;position:relative}
.ng-chv::after{content:"";position:absolute;left:3px;top:1px;width:4px;height:4px;border-right:1px solid rgba(255,255,255,.5);border-bottom:1px solid rgba(255,255,255,.5);transform:rotate(-45deg)}
.ng-hd.open .ng-chv{transform:rotate(90deg);background:rgba(255,255,255,.15);border-color:rgba(255,255,255,.7)}
.ng-hd.open .ng-chv::after{border-color:rgba(255,255,255,.9)}
.ng-items{max-height:0;overflow:hidden;transition:max-height .4s cubic-bezier(.4,0,.2,1)}
.ng-items.open{max-height:600px}
.ng-sub{padding:8px 16px 8px 40px;color:rgba(255,255,255,.6);font-size:11px;font-weight:500;display:flex;align-items:center;gap:8px;text-decoration:none;transition:all .2s;border-left:3px solid transparent}
.ng-sub:hover{background:rgba(255,255,255,.06);color:rgba(255,255,255,.9)}
.ng-sub.active{background:rgba(255,255,255,.15);color:#fff;border-left-color:var(--wa);font-weight:600}
.ng-sub i{width:16px;text-align:center;font-size:10px;opacity:.7}
.ng-sub.active i{opacity:1}
.ng-lbl{font-size:8px;text-transform:uppercase;letter-spacing:1.5px;opacity:.4;font-weight:700;margin-bottom:2px;padding:4px 16px 0}
.tb{background:#fff;padding:10px 20px;display:flex;justify-content:space-between;align-items:center;box-shadow:0 1px 3px rgba(0,0,0,.05);position:sticky;top:0;z-index:999}
.tb h4{font-weight:700;font-size:16px;color:var(--dk)}.ui{display:flex;align-items:center;gap:8px}
.ub{background:var(--p);color:#fff;padding:2px 8px;border-radius:20px;font-size:10px;font-weight:600;text-transform:uppercase}
.lb{background:linear-gradient(135deg,#FDCB6E,#F39C12);color:var(--dk);padding:2px 6px;border-radius:12px;font-size:9px;font-weight:700;text-transform:uppercase;letter-spacing:.5px}
.pc{padding:16px 20px}.cd{background:#fff;border:none;border-radius:10px;box-shadow:var(--cs);transition:box-shadow .3s;margin-bottom:16px}
.cd:hover{box-shadow:var(--ch)}
.ch{background:#fff;border-bottom:1px solid var(--g2);padding:10px 16px;border-radius:10px 10px 0 0!important;font-weight:700;font-size:13px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px}
.cb{padding:16px}.sc{background:#fff;border:none;border-radius:10px;padding:16px;box-shadow:var(--cs);transition:all .3s;position:relative;overflow:hidden}
.sc:hover{transform:translateY(-2px);box-shadow:var(--ch)}.si{width:40px;height:40px;border-radius:10px;display:flex;align-items:center;justify-content:center;font-size:18px;margin-bottom:12px}
.sv{font-size:24px;font-weight:800;line-height:1;margin-bottom:2px}.sl{font-size:11px;color:var(--g5);font-weight:500;text-transform:uppercase;letter-spacing:.5px}
.btn{border-radius:6px;font-size:12px}
.btn-sm{padding:3px 8px;font-size:11px}
.dropdown-menu{z-index:1060;border-radius:8px;box-shadow:0 8px 30px rgba(0,0,0,.15)}
.dropdown-item{font-size:12px;border-radius:4px}
.btn-primary{background:var(--p)}.btn-primary:hover{background:var(--pd);transform:translateY(-1px)}
.btn-accent{background:var(--ac);color:#fff}.btn-accent:hover{background:#00B5B2;color:#fff}.btn-success{background:var(--sc)}.btn-warning{background:var(--wa);color:var(--dk)}.btn-danger{background:var(--da)}
.btn-outline-primary{color:var(--p);border:1px solid var(--p)}.btn-outline-primary:hover{background:var(--p);color:#fff}
.tbl{font-size:11px;margin-bottom:0;width:100%}.tbl thead th{background:linear-gradient(135deg,#0984E3,#0652DD);color:#fff;font-weight:600;font-size:10px;text-transform:uppercase;letter-spacing:.5px;padding:6px 5px;border:none;white-space:nowrap;position:sticky;top:0}
.tbl tbody td{padding:4px 5px;vertical-align:middle;border-color:var(--g2);font-size:11px}.tbl tbody tr:hover{background:rgba(9,132,227,.03)}
.trw{max-height:65vh;overflow:auto;border-radius:0 0 10px 10px}
.badge{font-weight:600;font-size:10px;padding:3px 6px;border-radius:4px}.badge-s{background:#D5F5E3;color:#1E8449}.badge-w{background:#FEF9E7;color:#B7950B}.badge-d{background:#FDEDED;color:#C0392B}.badge-i{background:#D6EAF8;color:#2471A3}.badge-p{background:#D4E6F1;color:#1A5276}.badge-g{background:#EAECEE;color:#566573}
.badge-teal{background:#D1F2EB;color:#0E6655}
.fc,.fs{border-radius:6px;border:1px solid var(--g3);padding:6px 10px;font-size:12px;transition:border-color .2s,box-shadow .2s;width:100%}.fc:focus,.fs:focus{border-color:var(--p);box-shadow:0 0 0 2px rgba(9,132,227,.1)}.fl{font-weight:600;font-size:11px;color:var(--g7);margin-bottom:4px}
.mo{border:none;border-radius:12px;overflow:hidden}.mh{background:linear-gradient(135deg,#0984E3,#0652DD);color:#fff;border:none;padding:12px 16px}.mh .btn-close{filter:brightness(0) invert(1)}
.al{border-radius:8px;border:none;font-size:12px;font-weight:500}.al-s{background:#D5F5E3;color:#1E8449}.al-d{background:#FDEDED;color:#C0392B}.al-w{background:#FEF9E7;color:#B7950B}.al-i{background:#D6EAF8;color:#2471A3}
.dm{border:none;box-shadow:var(--ch);border-radius:8px;padding:6px}.di{border-radius:4px;font-size:12px;padding:6px 12px}.di:hover{background:var(--g1)}
.pg .page-link{border-radius:6px;margin:0 2px;font-size:11px;font-weight:600;color:var(--p);border:1px solid var(--g3)}.pg .page-item.active .page-link{background:var(--p);border-color:var(--p)}
.fm{position:fixed;top:16px;right:16px;z-index:9999;max-width:320px}
.avt{width:32px;height:32px;border-radius:50%;object-fit:cover;border:2px solid var(--pl)}.avt-lg{width:70px;height:70px}
.nt{border-bottom:2px solid var(--g2)}.nt .nav-link{border:none;color:var(--g5);font-weight:600;font-size:12px;padding:10px 16px;border-bottom:2px solid transparent;margin-bottom:-2px}
.nt .nav-link.active{color:var(--p);border-bottom-color:var(--p);background:transparent}.fci:checked{background-color:var(--p);border-color:var(--p)}
.sbx{position:relative}.sbx input{padding-left:32px}.sbx i{position:absolute;left:10px;top:50%;transform:translateY(-50%);color:var(--g5);font-size:12px}
.mtg{display:none}@media(max-width:768px){.sb{transform:translateX(-100%)}.sb.sh{transform:translateX(0)}.mc{margin-left:0}.pc{padding:12px}.tb{padding:10px 12px}.mtg{display:block!important}}
.sov{display:none;position:fixed;top:0;left:0;width:100%;height:100%;background:rgba(0,0,0,.4);z-index:999}.sov.sh{display:block}
::-webkit-scrollbar{width:5px;height:5px}::-webkit-scrollbar-track{background:transparent}::-webkit-scrollbar-thumb{background:var(--g3);border-radius:3px}
@keyframes fi{from{opacity:0;transform:translateY(10px)}to{opacity:1;transform:translateY(0)}}.fi{animation:fi .3s ease-out}
</style></head><body>

<div id="loadingOverlay">
    <div class="spinner"></div>
    <div class="loading-text">Memproses data...</div>
</div>

<div class="sov" id="ov" onclick="tsb()"></div>
<aside class="sb" id="sb"><div class="sb-hd">''' + logo_html + '''<h3>''' + comp_name + '''</h3><small>Human Resource Management</small><div style="margin-top:8px"><span class="lb">''' + lic_name + '''</span></div></div><nav>''' + nav_items + '''</nav><div style="padding:16px"><a href="/logout" class="nl" style="border-top:1px solid rgba(255,255,255,.15);margin-top:8px;padding-top:12px"><i class="fas fa-sign-out-alt"></i><span>Logout</span></a></div></aside>
<div class="mc"><div class="tb"><div style="display:flex;align-items:center;gap:10px"><button class="mtg" onclick="tsb()" style="display:none;background:none;border:none;font-size:20px;color:var(--dk);cursor:pointer"><i class="fas fa-bars"></i></button><h4>''' + title + '''</h4></div><div class="ui"><span class="ub">''' + role + '''</span><span style="font-weight:600;font-size:12px">''' + uname + '''</span><img src="https://picsum.photos/seed/''' + uname + '''/36/36.jpg" class="avt"></div></div>
<div class="pc fi"><div class="fm">'''

    flash_msgs = get_flashed_messages(with_categories=True)
    for cat, msg in flash_msgs:
        cls = 'al-s' if cat == 'success' else 'al-d' if cat == 'danger' else 'al-w' if cat == 'warning' else 'al-i'
        html += '<div class="al ' + cls + '">' + str(msg) + '</div>'

    html += '''</div>''' + content + '''</div></div>
<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/js/bootstrap.bundle.min.js"></script>
<script>
function tsb(){document.getElementById('sb').classList.toggle('sh');document.getElementById('ov').classList.toggle('sh');}
function showLoading(){ try { document.getElementById('loadingOverlay').style.display='flex'; } catch(e){} }
function hideLoading(){ try { document.getElementById('loadingOverlay').style.display='none'; } catch(e){} }
var originalCfd = window.cfd;
window.cfd = function(u){ if(confirm('Yakin ingin menghapus?')){ showLoading(); if(typeof originalCfd==='function') originalCfd(u); else window.location.href=u; } };
const originalFetch = window.fetch;
window.fetch = function(...args) {
    let isWrite = false;
    if(args[1] && args[1].method && args[1].method.toLowerCase() === 'post') isWrite = true;
    if(isWrite) showLoading();
    return originalFetch.apply(this, args)
        .then(response => {
            if(isWrite) {
                response.clone().json().then(data => {
                    if(data.ok === false || data.error) hideLoading();
                }).catch(() => hideLoading());
            }
            return response;
        })
        .catch(error => {
            if(isWrite) hideLoading();
            throw error;
        });
};
document.addEventListener('submit', function(e){
    var form = e.target;
    if(form && form.method && form.method.toLowerCase() === 'post'){
        showLoading();
    }
});
function toggleGroup(el){var items=el.nextElementSibling;if(!items||!items.classList.contains('ng-items'))return;el.classList.toggle('open');items.classList.toggle('open');var gid=el.getAttribute('data-group');if(gid){try{localStorage.setItem('grp_'+gid,el.classList.contains('open')?'1':'0')}catch(e){}}}
(function(){document.querySelectorAll('.ng-hd').forEach(function(h){var gid=h.getAttribute('data-group');if(!gid)return;try{if(localStorage.getItem('grp_'+gid)==='1'){h.classList.add('open');var items=h.nextElementSibling;if(items)items.classList.add('open')}}catch(e){}})})();
setTimeout(function(){document.querySelectorAll('.al').forEach(function(e){e.style.transition='opacity .5s';e.style.opacity='0';setTimeout(function(){e.remove()},500)})},4000);
function tga(s,n){document.querySelectorAll('input[name="'+n+'"]').forEach(function(c){c.checked=s.checked})}
function fmtNum(el){var v=el.value.replace(/[^0-9]/g,'');el.value=Number(v).toLocaleString('id-ID')}
function searchTable(id){var q=document.getElementById(id).value.toLowerCase();var tb=document.getElementById(id).closest('.cd').querySelector('tbody');if(!tb)return;tb.querySelectorAll('tr').forEach(function(r){r.style.display=r.textContent.toLowerCase().includes(q)?'':'none'})}
</script></body></html>'''
    return html

def auth_page(title, icon, content):
    return '''<!DOCTYPE html><html lang="id"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>''' + title + '''</title><link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
<link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css" rel="stylesheet">
<link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;600;700;800&display=swap" rel="stylesheet">
<style>*{margin:0;padding:0;box-sizing:border-box}body{font-family:'Plus Jakarta Sans',sans-serif;min-height:100vh;display:flex;align-items:center;justify-content:center;background:linear-gradient(135deg,#0984E3,#00CEC9);padding:20px}
.bc{background:#fff;border-radius:20px;padding:48px 40px;width:100%;max-width:420px;box-shadow:0 20px 60px rgba(0,0,0,.15)}
.bc h2{font-weight:800;color:#2D3436;margin-bottom:4px}.bc p{color:#ADB5BD;font-size:13px}
.ii{width:70px;height:70px;background:linear-gradient(135deg,#0984E3,#00CEC9);border-radius:18px;display:flex;align-items:center;justify-content:center;margin:0 auto 16px}.ii i{color:#fff;font-size:28px}
.fc{border-radius:8px;border:1.5px solid #DEE2E6;padding:10px 14px;font-size:13px;width:100%}.fc:focus{border-color:#0984E3;box-shadow:0 0 0 3px rgba(9,132,227,.1)}.fl{font-weight:600;font-size:13px;color:#495057;margin-bottom:6px}
.btn{border-radius:8px;font-weight:600;font-size:13px;padding:10px 18px;border:none}.btn-primary{background:#0984E3}.btn-primary:hover{background:#0652DD}.btn-warning{background:#FDCB6E;color:#2D3436}
.sbx{position:relative}.sbx input{padding-left:38px}.sbx i{position:absolute;left:13px;top:50%;transform:translateY(-50%);color:#ADB5BD;font-size:14px}
</style></head><body><div class="bc"><div style="text-align:center;margin-bottom:32px"><div class="ii"><i class="fas ''' + icon + '''"></i></div><h2>''' + title + '''</h2><p>HRD System</p></div>''' + content + '''</div></body></html>'''

@app.route('/api/add_option', methods=['POST'])
def add_option():
    if 'user_id' not in session:
        return jsonify({'ok': False, 'msg': 'Unauthorized'})
    cat = request.json.get('category', '').strip()
    val = request.json.get('value', '').strip()
    if not cat or not val:
        return jsonify({'ok': False, 'msg': 'Kosong'})
    if OptionList.query.filter_by(category=cat, value=val).first():
        return jsonify({'ok': True, 'id': 0})
    o = OptionList(category=cat, value=val)
    db.session.add(o)
    try:
        db.session.commit()
        return jsonify({'ok': True, 'id': o.id})
    except Exception:
        return jsonify({'ok': False, 'msg': 'Gagal'})

@app.route('/api/get_options/<cat>')
def get_options(cat):
    opts = OptionList.query.filter_by(category=cat).order_by(OptionList.value).all()
    return jsonify([{'id': o.id, 'value': o.value} for o in opts])

@app.route('/api/asset_jenis')
def api_asset_jenis():
    if 'user_id' not in session: return jsonify([])
    vals = db.session.query(Asset.jenis).filter(Asset.jenis != None, Asset.jenis != '').distinct().order_by(Asset.jenis).all()
    return jsonify([v[0] for v in vals])

@app.route('/api/asset_merk')
def api_asset_merk():
    if 'user_id' not in session: return jsonify([])
    j = request.args.get('jenis', '').strip()
    q = db.session.query(Asset.merk).filter(Asset.merk != None, Asset.merk != '')
    if j: q = q.filter(Asset.jenis == j)
    vals = q.distinct().order_by(Asset.merk).all()
    return jsonify([v[0] for v in vals])

@app.route('/api/asset_type')
def api_asset_type():
    if 'user_id' not in session: return jsonify([])
    j = request.args.get('jenis', '').strip()
    m = request.args.get('merk', '').strip()
    q = db.session.query(Asset.type_barang).filter(Asset.type_barang != None, Asset.type_barang != '')
    if j: q = q.filter(Asset.jenis == j)
    if m: q = q.filter(Asset.merk == m)
    vals = q.distinct().order_by(Asset.type_barang).all()
    return jsonify([v[0] for v in vals])



@app.route('/api/asset_add_opt', methods=['POST'])
def api_asset_add_opt():
    if 'user_id' not in session: return jsonify({'ok': False})
    f = request.json.get('field', '').strip()
    v = request.json.get('value', '').strip()
    if not f or not v: return jsonify({'ok': False, 'msg': 'Kosong'})
    if f == 'jenis':
        if Asset.query.filter_by(jenis=v).first(): return jsonify({'ok': True})
        a = Asset(jenis=v); db.session.add(a); db.session.commit(); db.session.delete(a); db.session.commit()
    elif f == 'merk':
        j = request.json.get('jenis', '').strip()
        if Asset.query.filter_by(merk=v, jenis=j).first(): return jsonify({'ok': True})
        a = Asset(merk=v, jenis=j); db.session.add(a); db.session.commit(); db.session.delete(a); db.session.commit()
    elif f == 'type_barang':
        j = request.json.get('jenis', '').strip()
        m = request.json.get('merk', '').strip()
        if Asset.query.filter_by(type_barang=v, jenis=j, merk=m).first(): return jsonify({'ok': True})
        a = Asset(type_barang=v, jenis=j, merk=m); db.session.add(a); db.session.commit(); db.session.delete(a); db.session.commit()
    else: return jsonify({'ok': False, 'msg': 'Field invalid'})
    return jsonify({'ok': True})

@app.route('/api/asset_next_code')
def api_asset_next_code():
    if 'user_id' not in session:
        return jsonify({'code': ''})
    jenis = request.args.get('jenis', '').strip()
    code = generate_asset_code(jenis)
    return jsonify({'code': code})

@app.route('/api/ah_opt_smartphone')
def api_ah_opt_smartphone():
    if 'user_id' not in session: return jsonify([])
    vals = db.session.query(Asset.merk, Asset.type_barang).filter(
        db.or_(
            Asset.jenis.ilike('%smartphone%'),
            Asset.jenis.ilike('%hp%'),
            Asset.jenis.ilike('%handphone%')
        ),
        db.or_(Asset.merk != None, Asset.merk != ''),
        db.or_(Asset.type_barang != None, Asset.type_barang != '')
    ).distinct().order_by(Asset.merk, Asset.type_barang).all()
    result = []
    for m, t in vals:
        combined = ((m.strip() + ' ' + t.strip()) if m and t else (m.strip() if m else t.strip() if t else '')).strip()
        if combined and combined not in result:
            result.append(combined)
    return jsonify(result)

@app.route('/api/ah_opt_pclaptop')
def api_ah_opt_pclaptop():
    if 'user_id' not in session: return jsonify([])
    vals = db.session.query(Asset.merk, Asset.type_barang).filter(
        db.or_(
            Asset.jenis.ilike('%laptop%'),
            Asset.jenis.ilike('%pc%'),
            Asset.jenis.ilike('%notebook%'),
            Asset.jenis.ilike('%komputer%')
        ),
        db.or_(Asset.merk != None, Asset.merk != ''),
        db.or_(Asset.type_barang != None, Asset.type_barang != '')
    ).distinct().order_by(Asset.merk, Asset.type_barang).all()
    result = []
    for m, t in vals:
        combined = ((m.strip() + ' ' + t.strip()) if m and t else (m.strip() if m else t.strip() if t else '')).strip()
        if combined and combined not in result:
            result.append(combined)
    return jsonify(result)

@app.route('/api/ah_opt_headset')
def api_ah_opt_headset():
    if 'user_id' not in session: return jsonify([])
    vals = db.session.query(Asset.merk, Asset.type_barang).filter(
        db.or_(
            Asset.jenis.ilike('%headset%'),
            Asset.jenis.ilike('%earphone%'),
            Asset.jenis.ilike('%earbuds%'),
            Asset.jenis.ilike('%headphone%')
        ),
        db.or_(Asset.merk != None, Asset.merk != ''),
        db.or_(Asset.type_barang != None, Asset.type_barang != '')
    ).distinct().order_by(Asset.merk, Asset.type_barang).all()
    result = []
    for m, t in vals:
        combined = ((m.strip() + ' ' + t.strip()) if m and t else (m.strip() if m else t.strip() if t else '')).strip()
        if combined and combined not in result:
            result.append(combined)
    return jsonify(result)

@app.route('/api/ah_opt_mouse')
def api_ah_opt_mouse():
    if 'user_id' not in session: return jsonify([])
    vals = db.session.query(Asset.merk, Asset.type_barang).filter(
        Asset.jenis.ilike('%mouse%'),
        db.or_(Asset.merk != None, Asset.merk != ''),
        db.or_(Asset.type_barang != None, Asset.type_barang != '')
    ).distinct().order_by(Asset.merk, Asset.type_barang).all()
    result = []
    for m, t in vals:
        combined = ((m.strip() + ' ' + t.strip()) if m and t else (m.strip() if m else t.strip() if t else '')).strip()
        if combined and combined not in result:
            result.append(combined)
    return jsonify(result)

@app.route('/api/ah_opt_converter')
def api_ah_opt_converter():
    if 'user_id' not in session: return jsonify([])
    vals = db.session.query(Asset.merk, Asset.type_barang).filter(
        db.or_(
            Asset.jenis.ilike('%converter%'),
            Asset.jenis.ilike('%lan%'),
            Asset.jenis.ilike('%ethernet%'),
            Asset.jenis.ilike('%adapter%'),
            Asset.jenis.ilike('%usb lan%'),
            Asset.jenis.ilike('%usb to lan%'),
            Asset.jenis.ilike('%rj45%')
        ),
        db.or_(Asset.merk != None, Asset.merk != ''),
        db.or_(Asset.type_barang != None, Asset.type_barang != '')
    ).distinct().order_by(Asset.merk, Asset.type_barang).all()
    result = []
    for m, t in vals:
        combined = ((m.strip() + ' ' + t.strip()) if m and t else (m.strip() if m else t.strip() if t else '')).strip()
        if combined and combined not in result:
            result.append(combined)
    return jsonify(result)

@app.route('/api/ah_opt_eksternal')
def api_ah_opt_eksternal():
    if 'user_id' not in session: return jsonify([])
    vals = db.session.query(Asset.merk, Asset.type_barang).filter(
        db.or_(
            Asset.jenis.ilike('%hdd%'),
            Asset.jenis.ilike('%eksternal%'),
            Asset.jenis.ilike('%external%'),
            Asset.jenis.ilike('%harddisk%'),
            Asset.jenis.ilike('%ssd external%'),
            Asset.jenis.ilike('%ssd eksternal%'),
            Asset.jenis.ilike('%flashdisk%'),
            Asset.jenis.ilike('%usb drive%')
        ),
        db.or_(Asset.merk != None, Asset.merk != ''),
        db.or_(Asset.type_barang != None, Asset.type_barang != '')
    ).distinct().order_by(Asset.merk, Asset.type_barang).all()
    result = []
    for m, t in vals:
        combined = ((m.strip() + ' ' + t.strip()) if m and t else (m.strip() if m else t.strip() if t else '')).strip()
        if combined and combined not in result:
            result.append(combined)
    return jsonify(result)

@app.route('/api/emp_search')
def api_emp_search():
    if 'user_id' not in session: return jsonify([])
    q = request.args.get('q', '').strip()
    if len(q) < 2: return jsonify([])
    results = []
    # 1. Cari di data Employee (prioritas)
    emps = Employee.query.filter(
        Employee.emp_status == 'Aktif',
        db.or_(Employee.nama.ilike('%' + q + '%'), Employee.nik.ilike('%' + q + '%'))
    ).limit(10).all()
    emp_names = set()
    for e in emps:
        emp_names.add(e.nama)
        # TAMBAHKAN 'id' dan 'email' di response
        results.append({
            'id': e.id, 
            'nama': e.nama, 
            'email': e.email_pribadi or '', 
            'project': e.project or '', 
            'jabatan': e.jabatan or '', 
            'ruangan': '', 
            'nik': e.nik or ''
        })
    # 2. Cari di data Pemegang Asset (jika belum ketemu di Employee)
    if len(results) < 10:
        holders = AssetHolder.query.filter(AssetHolder.nama_karyawan.ilike('%' + q + '%')).limit(10).all()
        for h in holders:
            if h.nama_karyawan not in emp_names:
                # Pemegang asset tidak punya ID employee sistem, set id = null
                results.append({
                    'id': None,
                    'nama': h.nama_karyawan, 
                    'email': '', 
                    'project': h.project or '', 
                    'jabatan': h.jabatan or '', 
                    'ruangan': h.ruangan or '', 
                    'nik': ''
                })
    return jsonify(results[:10]) 

@app.route('/api/get_approvers')
def api_get_approvers():
    if 'user_id' not in session: return jsonify([])
    
    # Ambil parameter filter
    level = request.args.get('level', '').strip()
    project = request.args.get('project', '').strip()
    dept = request.args.get('departement', '').strip()
    jabatan = request.args.get('jabatan', '').strip()
    q = request.args.get('q', '').strip()

    # Query dasar: User aktif yang punya data karyawan
    q_base = User.query.join(Employee, User.employee_id == Employee.id)\
        .filter(User.is_active == True)

    # Terapkan filter
    if level:
        q_base = q_base.filter(Employee.level_karyawan == level)
    if project:
        q_base = q_base.filter(Employee.project == project)
    if dept:
        q_base = q_base.filter(Employee.departement == dept)
    if jabatan:
        q_base = q_base.filter(Employee.jabatan == jabatan)
    if q:
        q_base = q_base.filter(db.or_(
            Employee.nama.ilike('%' + q + '%'),
            User.username.ilike('%' + q + '%')
        ))

    users = q_base.order_by(Employee.nama).limit(50).all()
    
    result = []
    for u in users:
        emp = u.employee
        result.append({
            'id': u.id,
            'nama': emp.nama if emp else u.username,
            'username': u.username,
            'level': emp.level_karyawan if emp else '-',
            'project': emp.project if emp else '-',
            'departement': emp.departement if emp else '-',
            'jabatan': emp.jabatan if emp else '-'
        })
    return jsonify(result)

@app.route('/api/next_no_masuk')
def next_no_masuk():
    if 'user_id' not in session:
        return jsonify({'no_masuk': '0001'})
    return jsonify({'no_masuk': get_next_no_masuk()})

# ====================== AUTH ROUTES ======================
@app.route('/login', methods=['GET', 'POST'])
def login():
    if 'user_id' in session:
        return redirect(url_for('dashboard'))
    if request.method == 'POST':
        u = User.query.filter_by(username=request.form.get('username', '').strip()).first()
        if u and check_password_hash(u.password, request.form.get('password', '')):
            if not u.is_active:
                flash('Akun dinonaktifkan!', 'danger')
                return redirect(url_for('login'))
            session['user_id'] = u.id
            session['username'] = u.username
            session['role'] = u.role
            u.last_login = datetime.datetime.utcnow()
            db.session.commit()
            log_act(u.id, u.username, 'LOGIN', 'Login berhasil')
            return redirect(url_for('dashboard'))
        flash('Username atau password salah!', 'danger')
    c = '<form method="POST"><div class="mb-3"><label class="fl">Username</label><div class="sbx"><i class="fas fa-user"></i><input type="text" name="username" class="fc" required></div></div><div class="mb-4"><label class="fl">Password</label><div class="sbx"><i class="fas fa-lock"></i><input type="password" name="password" class="fc" required></div></div><button type="submit" class="btn btn-primary w-100" style="padding:12px;font-size:15px"><i class="fas fa-sign-in-alt me-2"></i>Masuk</button></form><div style="text-align:center;margin-top:20px"><a href="/reset_password" style="color:#0984E3;font-size:13px;text-decoration:none;font-weight:500">Lupa Password?</a></div>'
    c += '<div style="margin-top:24px;padding-top:20px;border-top:1px solid #E9ECEF;text-align:center"><p style="font-size:12px;color:#ADB5BD;margin-bottom:8px">Ingin melamar kerja?</p><a href="/apply" class="btn btn-accent w-100" style="padding:10px;font-size:14px;color:#fff;text-decoration:none;display:inline-block"><i class="fas fa-briefcase me-2"></i>Form Lamaran Pekerjaan</a></div>'
    return render_template_string(auth_page('Login', 'fa-building', c))

@app.route('/logout')
def logout():
    log_act(session.get('user_id'), session.get('username'), 'LOGOUT', 'Logout')
    session.clear()
    flash('Berhasil logout!', 'success')
    return redirect(url_for('login'))

@app.route('/reset_password', methods=['GET', 'POST'])
def reset_password():
    if request.method == 'POST':
        em = request.form.get('email', '').strip()
        emp = Employee.query.filter_by(email_pribadi=em).first()
        if emp and emp.user_account:
            tok = secrets.token_urlsafe(32)
            emp.user_account.reset_token = tok
            emp.user_account.reset_expires = datetime.datetime.utcnow() + datetime.timedelta(hours=1)
            db.session.commit()
            if HAS_MAIL and get_set('mail_username'):
                try:
                    ru = url_for('do_reset', token=tok, _external=True)
                    m = Message('Reset Password - HRD System', sender=get_set('mail_default_sender'), recipients=[em])
                    m.body = 'Klik: ' + ru + '\nLink berlaku 1 jam.'
                    mail.send(m)
                    flash('Link reset password dikirim ke email!', 'success')
                except Exception:
                    flash('Gagal mengirim email.', 'danger')
            else:
                flash('Email belum dikonfigurasi. Hubungi admin.', 'warning')
        else:
            flash('Email tidak ditemukan!', 'danger')
    c = '<form method="POST"><div class="mb-4"><label class="fl">Email Pribadi</label><input type="email" name="email" class="fc" required></div><button type="submit" class="btn btn-warning w-100" style="padding:12px;font-size:15px"><i class="fas fa-paper-plane me-2"></i>Kirim Link Reset</button></form><div style="text-align:center;margin-top:20px"><a href="/login" style="color:#0984E3;font-size:13px;text-decoration:none"><i class="fas fa-arrow-left me-1"></i>Kembali</a></div>'
    return render_template_string(auth_page('Reset Password', 'fa-key', c))

@app.route('/reset_password/<token>', methods=['GET', 'POST'])
def do_reset(token):
    u = User.query.filter_by(reset_token=token).first()
    if not u or u.reset_expires < datetime.datetime.utcnow():
        flash('Link tidak valid atau expired!', 'danger')
        return redirect(url_for('login'))
    if request.method == 'POST':
        np2 = request.form.get('new_password', '')
        cp = request.form.get('confirm_password', '')
        if np2 != cp:
            flash('Password tidak cocok!', 'danger')
        elif len(np2) < 6:
            flash('Password min 6 karakter!', 'danger')
        else:
            u.password = generate_password_hash(np2)
            u.reset_token = None
            u.reset_expires = None
            db.session.commit()
            flash('Password berhasil diubah!', 'success')
            return redirect(url_for('login'))
    c = '<form method="POST"><div class="mb-3"><label class="fl">Password Baru</label><input type="password" name="new_password" class="fc" required minlength="6"></div><div class="mb-4"><label class="fl">Konfirmasi</label><input type="password" name="confirm_password" class="fc" required minlength="6"></div><button type="submit" class="btn btn-primary w-100" style="padding:12px;font-size:15px"><i class="fas fa-save me-2"></i>Simpan</button></form>'
    return render_template_string(auth_page('Password Baru', 'fa-lock', c))

# ====================== DASHBOARD ======================
@app.route('/dashboard')
def dashboard():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    # === HOTFIX: MIGRASI SEMUA KOLOM BARU JIKA BELUM ADA ===
    try:
        db_uri = app.config['SQLALCHEMY_DATABASE_URI']
        if db_uri.startswith('sqlite:///'):
            import sqlite3
            db_path = db_uri.replace('sqlite:///', '')
            conn = sqlite3.connect(db_path)
            cursor = conn.cursor()
            
            # Cek dan tambah kolom NIK Hyundai
            cursor.execute("PRAGMA table_info(employee)")
            columns = [info[1] for info in cursor.fetchall()]
            
            if 'nik_hyundai' not in columns:
                cursor.execute('ALTER TABLE employee ADD COLUMN nik_hyundai VARCHAR(50)')
            
            if 'departement' not in columns:
                cursor.execute('ALTER TABLE employee ADD COLUMN departement VARCHAR(100)')
                
            if 'level_karyawan' not in columns:
                cursor.execute('ALTER TABLE employee ADD COLUMN level_karyawan VARCHAR(50)')
                
            conn.commit()
            conn.close()
    except Exception as e:
        print(f"Hotfix migrasi error: {e}")
    # ===========================================================

    role = session.get('role')
    
    # === LOGIKA REDIRECT UNTUK USER TANPA AKSES DASHBOARD ===
    current_user = User.query.get(session['user_id'])
    
    if not user_menu_allowed('dashboard', current_user, 'view'):
        if current_user.employee_id:
            return redirect(url_for('emp_view', eid=current_user.employee_id))
        else:
            flash('Akun Anda belum terhubung ke data karyawan atau tidak memiliki akses dashboard.', 'warning')
            return redirect(url_for('logout'))
    # ========================================================

    # Hitung Statistik
    ec = Employee.query.count()
    ac = Employee.query.filter_by(emp_status='Aktif').count()
    mc = Employee.query.filter_by(emp_status='Mutasi').count()
    rc = Employee.query.filter_by(emp_status='Resign').count()
    tc = Employee.query.filter(
        Employee.end_date_contract != None,
        Employee.end_date_contract <= datetime.date.today() + datetime.timedelta(days=30),
        Employee.emp_status == 'Aktif'
    ).count()
    lc = LeaveRequest.query.filter_by(status='pending').count()
    tkc = Ticket.query.filter_by(status='open').count()
    apc = Application.query.filter_by(status='pending').count()

    stats = '<div class="row g-3 mb-4">'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D6EAF8;color:#2471A3"><i class="fas fa-users"></i></div><div class="sv">' + str(ec) + '</div><div class="sl">Total Karyawan</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D5F5E3;color:#1E8449"><i class="fas fa-user-check"></i></div><div class="sv">' + str(ac) + '</div><div class="sl">Aktif</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#FEF9E7;color:#B7950B"><i class="fas fa-exchange-alt"></i></div><div class="sv">' + str(mc) + '</div><div class="sl">Mutasi</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#FDEDEC;color:#C0392B"><i class="fas fa-user-times"></i></div><div class="sv">' + str(rc) + '</div><div class="sl">Resign</div></div></div></div>'
    stats += '<div class="row g-3 mb-4">'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#F5EEF8;color:#7D3C98"><i class="fas fa-file-contract"></i></div><div class="sv">' + str(tc) + '</div><div class="sl">Habis Kontrak</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#FDEBD0;color:#CA6F1E"><i class="fas fa-clipboard-list"></i></div><div class="sv">' + str(lc) + '</div><div class="sl">Pengajuan Pending</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D6EAF8;color:#2471A3"><i class="fas fa-briefcase"></i></div><div class="sv">' + str(apc) + '</div><div class="sl">Lamaran Pending</div></div></div></div>'

    if role == 'user':
        emp = None
        eid = session.get('employee_id')
        if eid:
            emp = Employee.query.get(eid)
        if emp:
            foto_src = foto_url(emp.foto, emp.updated_at)
            fallback = 'https://picsum.photos/seed/' + str(emp.id) + '/80/80.jpg'
            stats += '<div class="cd"><div class="ch">Data Saya</div><div class="cb"><div class="row"><div class="col-md-4 text-center mb-3"><img src="' + foto_src + '" class="avt-lg rounded" style="width:80px;height:80px;object-fit:cover" ' + ONERR_PIC.replace('36/36', '80/80').replace('default', str(emp.id)) + '></div>'
            stats += '<div class="col-md-8"><table class="tbl"><tr><td width="140"><strong>NIK</strong></td><td>: ' + (emp.nik or '-') + '</td></tr>'
            stats += '<tr><td><strong>Nama</strong></td><td>: ' + emp.nama + '</td></tr><tr><td><strong>Project</strong></td><td>: ' + (emp.project or '-') + '</td></tr>'
            stats += '<tr><td><strong>Jabatan</strong></td><td>: ' + (emp.jabatan or '-') + '</td></tr><tr><td><strong>Status</strong></td><td>: <span class="badge badge-s">' + emp.emp_status + '</span></td></tr>'
            stats += '<tr><td><strong>Kontrak</strong></td><td>: ' + (fd(emp.end_date_contract) or '-') + '</td></tr></table></div></div></div></div>'

    if tc > 0 and role in ('root', 'superadmin', 'admin'):
        exp_emps = Employee.query.filter(
            Employee.end_date_contract != None,
            Employee.end_date_contract <= datetime.date.today() + datetime.timedelta(days=30),
            Employee.emp_status == 'Aktif'
        ).all()
        rows = ''
        for e in exp_emps:
            rows += '<tr><td>' + (e.no_masuk or '') + '</td><td>' + e.nik + '</td><td>' + e.nama + '</td><td>' + (e.project or '') + '</td><td>' + (e.jabatan or '') + '</td><td>' + fd(e.end_date_contract) + '</td><td><span class="badge badge-d">Segera</span></td></tr>'
        stats += '<div class="cd"><div class="ch"><span><i class="fas fa-exclamation-triangle text-danger me-2"></i>Kontrak Habis dalam 30 Hari</span></div><div class="trw"><table class="tbl"><thead><tr><th>NO MASUK</th><th>NIK</th><th>NAMA</th><th>PROJECT</th><th>JABATAN</th><th>END DATE</th><th>STATUS</th></tr></thead><tbody>' + rows + '</tbody></table></div></div>'

    return render_template_string(base('Dashboard', stats, 'dashboard'))

# ====================== EMPLOYEE REKAP & GRAFIK ======================
@app.route('/employees/rekap')
def employees_rekap():
    if 'user_id' not in session: return redirect(url_for('login'))
    role = session.get('role')
    if role == 'user': return redirect(url_for('dashboard'))

    status_list = request.args.getlist('status') or ['Aktif']
    row_dims = request.args.getlist('row_dims') or ['project']
    col_dim = 'gender'

    q = Employee.query.filter(Employee.is_pending != True)
    if status_list: q = q.filter(Employee.emp_status.in_(status_list))
    emps = q.all()

    all_emps = Employee.query.filter(Employee.is_pending != True).all()
    all_proj = sorted(set(e.project for e in all_emps if e.project), key=str.lower)
    all_jab = sorted(set(e.jabatan for e in all_emps if e.jabatan), key=str.lower)

    pivot = _build_pivot(emps, row_dims, col_dim)
    content = _render_rekap(pivot, row_dims, status_list, all_proj, all_jab, len(emps))
    return render_template_string(base('Rekap Karyawan', content, 'employees'))


@app.route('/employees/rekap/export')
def employees_rekap_export():
    if 'user_id' not in session: return redirect(url_for('login'))
    role = session.get('role')
    if role == 'user': return redirect(url_for('dashboard'))
    if not HAS_XLS:
        flash('openpyxl tidak terinstall!', 'danger')
        return redirect(url_for('employees_rekap'))

    status_list = request.args.getlist('status') or ['Aktif']
    row_dims = request.args.getlist('row_dims') or ['project']
    col_dim = 'gender'

    q = Employee.query.filter(Employee.is_pending != True)
    if status_list: q = q.filter(Employee.emp_status.in_(status_list))
    emps = q.all()

    pivot = _build_pivot(emps, row_dims, col_dim)
    dim_labels = {'project': 'Project', 'jabatan': 'Jabatan', 'gender': 'Gender', 'wilayah': 'Wilayah', 'status': 'Status', 'jenis_karyawan': 'Jenis Karyawan'}

    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    hd_font = Font(bold=True, color='FFFFFF', size=11, name='Calibri')
    hd_fill = PatternFill(start_color='0652DD')
    sub_fill = PatternFill(start_color='FFF3CD')
    sub_font = Font(bold=True, color='856404', size=11, name='Calibri')
    gt_fill = PatternFill(start_color='0984E3')
    gt_font = Font(bold=True, color='FFFFFF', size=13, name='Calibri')
    st_font = Font(bold=True, color='FFFFFF', size=11, name='Calibri')
    st_fill = PatternFill(start_color='F39C12')
    ca = Alignment(horizontal='center', vertical='center')
    la = Alignment(horizontal='left', vertical='center')
    bd = Border(left=Side(style='thin', color='D5D8DC'), right=Side(style='thin', color='D5D8DC'), top=Side(style='thin', color='D5D8DC'), bottom=Side(style='thin', color='D5D8DC'))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Rekap Karyawan'
    ws.sheet_properties.tabColor = '0652DD'

    rd = pivot['row_dims']
    cv_list = pivot['col_vals']
    rows_data = pivot['rows']
    has_sub = len(rd) > 1
    ncd = len(rd)
    cs = ncd + 1
    gt = cs + len(cv_list)

    # Header
    for i, d in enumerate(rd):
        c = ws.cell(row=1, column=i+1, value=dim_labels.get(d, d))
        c.font = hd_font; c.fill = hd_fill; c.alignment = ca; c.border = bd
    for j, cv in enumerate(cv_list):
        c = ws.cell(row=1, column=cs+j, value=cv)
        c.font = hd_font; c.fill = hd_fill; c.alignment = ca; c.border = bd
    c = ws.cell(row=1, column=gt, value='Grand Total')
    c.font = hd_font; c.fill = hd_fill; c.alignment = ca; c.border = bd

    rn = 2
    prev_grp = None
    rendered = set()
    grp_start = {}

    for r in rows_data:
        cg = r['key'][0] if ncd > 1 else None

        if has_sub and prev_grp is not None and cg != prev_grp:
            sub = pivot['subtotals'].get(prev_grp, {})
            c = ws.cell(row=rn, column=1, value='Subtotal ' + str(prev_grp))
            c.font = sub_font; c.fill = sub_fill; c.border = bd
            for x in range(1, ncd):
                ws.cell(row=rn, column=x+1).fill = sub_fill; ws.cell(row=rn, column=x+1).border = bd
            for j, cv in enumerate(cv_list):
                c = ws.cell(row=rn, column=cs+j, value=sub.get(cv, 0))
                c.font = sub_font; c.fill = sub_fill; c.alignment = ca; c.border = bd
            c = ws.cell(row=rn, column=gt, value=sub.get('_count', 0))
            c.font = st_font; c.fill = st_fill; c.alignment = ca; c.border = bd
            rn += 1

        prev_grp = cg

        for i, kv in enumerate(r['key']):
            if i == 0 and ncd > 1:
                if cg not in rendered:
                    grp_start[cg] = rn
                    c = ws.cell(row=rn, column=i+1, value=kv)
                    c.font = Font(bold=True, size=11, name='Calibri')
                    c.alignment = la; c.border = bd
                    rendered.add(cg)
            else:
                c = ws.cell(row=rn, column=i+1, value=kv)
                c.font = Font(size=11, name='Calibri'); c.alignment = la; c.border = bd
        for j, cv in enumerate(cv_list):
            c = ws.cell(row=rn, column=cs+j, value=r['counts'].get(cv, 0))
            c.alignment = ca; c.border = bd
        c = ws.cell(row=rn, column=gt, value=r['total'])
        c.font = Font(bold=True, size=11, name='Calibri'); c.alignment = ca; c.border = bd
        rn += 1

    if has_sub and prev_grp:
        sub = pivot['subtotals'].get(prev_grp, {})
        c = ws.cell(row=rn, column=1, value='Subtotal ' + str(prev_grp))
        c.font = sub_font; c.fill = sub_fill; c.border = bd
        for x in range(1, ncd):
            ws.cell(row=rn, column=x+1).fill = sub_fill; ws.cell(row=rn, column=x+1).border = bd
        for j, cv in enumerate(cv_list):
            c = ws.cell(row=rn, column=cs+j, value=sub.get(cv, 0))
            c.font = sub_font; c.fill = sub_fill; c.alignment = ca; c.border = bd
        c = ws.cell(row=rn, column=gt, value=sub.get('_count', 0))
        c.font = st_font; c.fill = st_fill; c.alignment = ca; c.border = bd
        rn += 1

    ct = pivot['col_totals']
    c = ws.cell(row=rn, column=1, value='GRAND TOTAL')
    c.font = gt_font; c.fill = gt_fill; c.alignment = la; c.border = bd
    for x in range(1, ncd):
        ws.cell(row=rn, column=x+1).fill = gt_fill; ws.cell(row=rn, column=x+1).border = bd
    for j, cv in enumerate(cv_list):
        c = ws.cell(row=rn, column=cs+j, value=ct.get(cv, 0))
        c.font = gt_font; c.fill = gt_fill; c.alignment = ca; c.border = bd
    c = ws.cell(row=rn, column=gt, value=ct.get('total', 0))
    c.font = Font(bold=True, color='FFFFFF', size=15, name='Calibri')
    c.fill = PatternFill(start_color='0652DD'); c.alignment = ca; c.border = bd

    # Merge cells untuk kolom pertama
    if ncd > 1:
        for grp, sr in grp_start.items():
            span = pivot['group_spans'].get(grp, 1)
            if span > 1:
                ws.merge_cells(start_row=sr, start_column=1, end_row=sr+span-1, end_column=1)

    # Auto-width
    for col_cells in ws.columns:
        mx = 0
        for cell in col_cells:
            if cell.value:
                mx = max(mx, len(str(cell.value)))
        ws.column_dimensions[col_cells[0].column_letter].width = min(mx + 5, 40)

    # Freeze header
    ws.freeze_panes = 'A2'

    si = io.BytesIO()
    wb.save(si)
    si.seek(0)
    log_io(
        uid=session['user_id'], uname=session['username'],
        action='EXPORT_REKAP',
        io_type='EXPORT',
        io_source='Rekap Karyawan (dimensi: [{}], status: [{}], total: {})'.format(
            ', '.join(request.args.getlist('row_dims') or ['project']),
            ', '.join(request.args.getlist('status') or ['Aktif']),
            total_count
        ),
        io_target='File XLSX (rekap_karyawan_{}.xlsx)'.format('_'.join(request.args.getlist('status') or ['Aktif'])),
        extra={'format': 'XLSX', 'row_dims': request.args.getlist('row_dims') or ['project'],
                'status': request.args.getlist('status') or ['Aktif']}
    )
    return send_file(si, as_attachment=True, download_name='rekap_karyawan_{}.xlsx'.format('_'.join(request.args.getlist('status') or ['Aktif'])),
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/employees/rekap/export/csv')
def employees_rekap_export_csv():
    if 'user_id' not in session: return redirect(url_for('login'))
    role = session.get('role')
    if role == 'user': return redirect(url_for('dashboard'))

    status_list = request.args.getlist('status') or ['Aktif']
    row_dims = request.args.getlist('row_dims') or ['project']
    col_dim = 'gender'

    q = Employee.query.filter(Employee.is_pending != True)
    if status_list: q = q.filter(Employee.emp_status.in_(status_list))
    emps = q.all()

    pivot = _build_pivot(emps, row_dims, col_dim)
    dim_labels = {'project': 'Project', 'jabatan': 'Jabatan', 'gender': 'Gender', 'wilayah': 'Wilayah', 'status': 'Status', 'jenis_karyawan': 'Jenis Karyawan'}

    rd = pivot['row_dims']
    cv_list = pivot['col_vals']
    rows_data = pivot['rows']
    has_sub = len(rd) > 1
    ncd = len(rd)

    cols = [dim_labels.get(d, d) for d in rd] + cv_list + ['Grand Total']

    si = io.StringIO()
    w = csv.DictWriter(si, fieldnames=cols)
    w.writeheader()

    prev_group = None
    for r in rows_data:
        cg = r['key'][0] if ncd > 1 else None
        if has_sub and prev_group is not None and cg != prev_group:
            sub = pivot['subtotals'].get(prev_group, {})
            row = {}
            for i, d in enumerate(rd):
                row[dim_labels.get(d, d)] = 'Subtotal ' + str(prev_group) if i == 0 else ''
            for j, cv in enumerate(cv_list):
                row[cv] = sub.get(cv, 0)
            row['Grand Total'] = sub.get('_count', 0)
            w.writerow(row)

        prev_group = cg
        row = {}
        for i, kv in enumerate(r['key']):
            row[dim_labels.get(rd[i], rd[i])] = kv
        for j, cv in enumerate(cv_list):
            row[cv] = r['counts'].get(cv, 0)
        row['Grand Total'] = r['total']
        w.writerow(row)

    if has_sub and prev_group:
        sub = pivot['subtotals'].get(prev_group, {})
        row = {}
        for i, d in enumerate(rd):
            row[dim_labels.get(d, d)] = 'Subtotal ' + str(prev_group) if i == 0 else ''
        for j, cv in enumerate(cv_list):
            row[cv] = sub.get(cv, 0)
        row['Grand Total'] = sub.get('_count', 0)
        w.writerow(row)

    ct = pivot['col_totals']
    row = {}
    for i, d in enumerate(rd):
        row[dim_labels.get(d, d)] = 'GRAND TOTAL' if i == 0 else ''
    for j, cv in enumerate(cv_list):
        row[cv] = ct.get(cv, 0)
    row['Grand Total'] = ct.get('total', 0)
    w.writerow(row)

    output = make_response(si.getvalue())
    output.headers['Content-Disposition'] = 'attachment; filename=rekap_karyawan.csv'
    output.headers['Content-type'] = 'text/csv'
    log_io(
        uid=session['user_id'], uname=session['username'],
        action='EXPORT_REKAP',
        io_type='EXPORT',
        io_source='Rekap Karyawan (dimensi: [{}], status: [{}], total: {})'.format(
            ', '.join(request.args.getlist('row_dims') or ['project']),
            ', '.join(request.args.getlist('status') or ['Aktif']),
            total_count
        ),
        io_target='File CSV (rekap_karyawan.csv)',
        extra={'format': 'CSV', 'row_dims': request.args.getlist('row_dims') or ['project'],
                'status': request.args.getlist('status') or ['Aktif']}
    )
    return output

@app.route('/employees/grafik')
def employees_grafik():
    if 'user_id' not in session: return redirect(url_for('login'))
    role = session.get('role')
    if role == 'user': return redirect(url_for('dashboard'))

    all_emps = Employee.query.filter(Employee.is_pending != True).all()
    all_proj = sorted(set(e.project for e in all_emps if e.project), key=str.lower)
    all_jab = sorted(set(e.jabatan for e in all_emps if e.jabatan), key=str.lower)

    content = _render_grafik(all_proj, all_jab, len(all_emps))
    return render_template_string(base('Grafik Karyawan', content, 'employees'))


@app.route('/api/emp_grafik_data')
def api_emp_grafik_data():
    if 'user_id' not in session: return jsonify({})
    status_list = request.args.getlist('status')
    proj_list = request.args.getlist('project')
    jab_list = request.args.getlist('jabatan')
    gender_list = request.args.getlist('gender')
    dim = request.args.get('dimension', 'project')
    start_date = request.args.get('start_date', '')
    end_date = request.args.get('end_date', '')
    year = request.args.get('year', '')

    def apply_common(q):
        if proj_list: q = q.filter(Employee.project.in_(proj_list))
        if jab_list: q = q.filter(Employee.jabatan.in_(jab_list))
        if gender_list: q = q.filter(Employee.gender.in_(gender_list))
        return q

    sd = None; ed = None; yr = None
    if start_date:
        try: sd = datetime.datetime.strptime(start_date, '%Y-%m-%d').date()
        except: pass
    if end_date:
        try: ed = datetime.datetime.strptime(end_date, '%Y-%m-%d').date()
        except: pass
    if year:
        try: yr = int(year)
        except: pass

    def apply_range(q, fld):
        if yr: q = q.filter(db.extract('year', fld) == yr)
        if sd: q = q.filter(fld >= sd)
        if ed: q = q.filter(fld <= ed)
        return q

    # === Query utama: Status, Dimensi, Gender (menggunakan filter status yang dipilih) ===
    q = Employee.query.filter(Employee.is_pending != True)
    if status_list: q = q.filter(Employee.emp_status.in_(status_list))
    q = apply_common(q)
    q = apply_range(q, Employee.join_date_psg)
    emps = q.all()

    # Status counts
    status_counts = {}
    for e in emps:
        s = e.emp_status or '-'
        status_counts[s] = status_counts.get(s, 0) + 1

    # Dimension counts
    dim_field = {'project': 'project', 'jabatan': 'jabatan', 'wilayah': 'wilayah', 'jenis_karyawan': 'jenis_karyawan'}.get(dim, 'project')
    dim_counts = {}
    for e in emps:
        v = getattr(e, dim_field, '') or '-'
        dim_counts[v] = dim_counts.get(v, 0) + 1

    # Gender counts
    gender_counts = {}
    for e in emps:
        g = e.gender or '-'
        gender_counts[g] = gender_counts.get(g, 0) + 1

    # === Trend Masuk: join_date_psg dari karyawan AKTIF ===
    q_masuk = Employee.query.filter(Employee.is_pending != True, Employee.emp_status == 'Aktif')
    q_masuk = apply_common(q_masuk)
    q_masuk = apply_range(q_masuk, Employee.join_date_psg)
    masuk_emps = q_masuk.all()

    join_trend = {}
    for e in masuk_emps:
        if e.join_date_psg:
            mk = e.join_date_psg.strftime('%Y-%m')
            join_trend[mk] = join_trend.get(mk, 0) + 1
    sorted_join = sorted(join_trend.items())
    if not sd and not ed and not yr:
        sorted_join = sorted_join[-36:]

    # === Trend Keluar: resign_date dari karyawan RESIGN ===
    q_keluar = Employee.query.filter(Employee.is_pending != True, Employee.emp_status == 'Resign')
    q_keluar = apply_common(q_keluar)
    q_keluar = apply_range(q_keluar, Employee.resign_date)
    keluar_emps = q_keluar.all()

    exit_trend = {}
    for e in keluar_emps:
        if e.resign_date:
            mk = e.resign_date.strftime('%Y-%m')
            exit_trend[mk] = exit_trend.get(mk, 0) + 1
    sorted_exit = sorted(exit_trend.items())
    if not sd and not ed and not yr:
        sorted_exit = sorted_exit[-36:]

    # Gabungkan bulan dari kedua trend untuk axis label
    all_months = set()
    for k, v in sorted_join: all_months.add(k)
    for k, v in sorted_exit: all_months.add(k)
    month_labels = sorted(all_months)
    if not sd and not ed and not yr:
        month_labels = month_labels[-36:]

    join_arr = {k: v for k, v in sorted_join}
    exit_arr = {k: v for k, v in sorted_exit}

    return jsonify({
        'status': status_counts,
        'dimension': dim_counts,
        'gender': gender_counts,
        'join_trend': [{'month': m, 'count': join_arr.get(m, 0)} for m in month_labels],
        'exit_trend': [{'month': m, 'count': exit_arr.get(m, 0)} for m in month_labels],
        'total': len(emps),
        'total_masuk': len(masuk_emps),
        'total_exit': len(keluar_emps),
        'filter_info': {
            'year': year or '',
            'start_date': start_date or '',
            'end_date': end_date or '',
            'status': status_list,
            'project': proj_list,
            'jabatan': jab_list,
            'gender': gender_list,
            'dimension': dim
        }
    })


def _build_pivot(emps, row_dims, col_dim):
    field_map = {'project': 'project', 'jabatan': 'jabatan', 'gender': 'gender', 'wilayah': 'wilayah', 'status': 'emp_status', 'jenis_karyawan': 'jenis_karyawan'}
    col_f = field_map.get(col_dim, col_dim)

    col_vals = []
    seen_cv = set()
    
    # === PERBAIKAN: Normalisasi data kolom (Gender) ===
    for e in emps:
        # Ambil nilai asli
        raw_val = getattr(e, col_f, '') if col_f else None
        
        # 1. Ubah ke string
        v = str(raw_val) if raw_val is not None else '-'
        
        # 2. Hapus spasi di awal/akhir (strip)
        v = v.strip()
        
        # 3. Jika kosong, jadi '-'
        if not v:
            v = '-'
            
        # 4. (Opsional) Jika kolom gender, pakai Uppercase agar 'p' dan 'P' jadi sama
        if col_dim == 'gender':
            v = v.upper()
            
        # Masukkan ke list jika belum ada
        if v not in seen_cv:
            col_vals.append(v)
            seen_cv.add(v)
            
    # Urutkan kolom (L, P, -)
    col_vals.sort()
    # ================================================

    row_map = {}
    row_order = []
    for e in emps:
        # Lakukan hal serupa untuk dimensi baris jika perlu (opsional, tapi bagus untuk konsistensi)
        rk = tuple((str(getattr(e, field_map.get(d, d), '') or '-').strip().upper() if d == 'gender' else str(getattr(e, field_map.get(d, d), '') or '-').strip()) if field_map.get(d, d) else '-' for d in row_dims)
        
        # Normalisasi col_val untuk counting (pastikan sesuai dengan header)
        raw_cv = getattr(e, col_f, '') if col_f else None
        cv = str(raw_cv).strip() if raw_cv is not None else '-'
        if col_dim == 'gender': cv = cv.upper()
        if not cv: cv = '-'
        
        if rk not in row_map:
            row_map[rk] = {c: 0 for c in col_vals}
            row_order.append(rk)
        row_map[rk][cv] = row_map[rk].get(cv, 0) + 1

    def sort_key(rk_tuple):
        parts = list(rk_tuple)
        result = []
        for p in parts:
            result.append((0, p.lower()) if p != '-' else (1, ''))
        return result

    row_order.sort(key=sort_key)

    rows = []
    for rk in row_order:
        counts = row_map[rk]
        total = sum(counts.values())
        rows.append({'key': rk, 'counts': counts, 'total': total})

    col_totals = {c: 0 for c in col_vals}
    grand_total = 0
    for r in rows:
        grand_total += r['total']
        for c in col_vals:
            col_totals[c] += r['counts'].get(c, 0)
    col_totals['total'] = grand_total

    # Subtotal & rowspan per grup pertama
    subtotals = {}
    group_spans = {}
    if len(row_dims) > 1:
        for r in rows:
            fv = r['key'][0]
            if fv not in subtotals:
                subtotals[fv] = {c: 0 for c in col_vals}
                subtotals[fv]['_count'] = 0
            for c in col_vals:
                subtotals[fv][c] += r['counts'].get(c, 0)
            subtotals[fv]['_count'] += 1
            group_spans[fv] = group_spans.get(fv, 0) + 1

    return {
        'row_dims': row_dims, 'col_dim': col_dim, 'col_vals': col_vals,
        'rows': rows, 'col_totals': col_totals, 'grand_total': grand_total,
        'subtotals': subtotals, 'group_spans': group_spans
    }


def _render_rekap(pivot, row_dims, status_list, all_proj, all_jab, total_emp):
    dim_labels = {'project': 'Project', 'jabatan': 'Jabatan', 'gender': 'Gender', 'wilayah': 'Wilayah', 'status': 'Status', 'jenis_karyawan': 'Jenis Karyawan'}
    dim_options = [('project', 'Project'), ('jabatan', 'Jabatan'), ('gender', 'Gender'), ('wilayah', 'Wilayah'), ('jenis_karyawan', 'Jenis')]

    rd = pivot['row_dims']
    cv_list = pivot['col_vals']
    rows_data = pivot['rows']
    has_sub = len(rd) > 1
    num_col_dims = len(rd)

    def opt_sel(val, selected_list):
        return 'selected' if val in selected_list else ''

    # ============ FILTER FORM ============
    h = '<div class="cd"><div class="ch">'
    h += '<span><i class="fas fa-table me-2"></i>Rekap Karyawan</span>'
    h += '<span class="badge badge-i" style="font-size:13px;padding:6px 14px"><i class="fas fa-users me-1"></i>' + str(total_emp) + ' karyawan</span>'
    h += '</div><div class="cb">'

    h += '<div class="row g-3 mb-3 align-items-end">'

    # Row dimensions - MULTIPLE SELECT (auto submit on change)
    h += '<div class="col-lg-4"><label class="fl"><i class="fas fa-rows me-1"></i>Baris (dimensi) <small class="text-muted">Ctrl+Click</small></label>'
    h += '<select name="row_dims" multiple class="fs" style="min-height:130px;font-size:13px" id="selRowDims" onchange="submitRekap()">'
    for d, lb in dim_options:
        h += '<option value="' + d + '" ' + opt_sel(d, row_dims) + '>' + lb + '</option>'
    h += '</select></div>'

    # Status filter - MULTIPLE SELECT (auto submit on change)
    h += '<div class="col-lg-2"><label class="fl"><i class="fas fa-filter me-1"></i>Status <small class="text-muted">Ctrl+Click</small></label>'
    h += '<select name="status" multiple class="fs" style="min-height:130px;font-size:13px" id="selStatus" onchange="submitRekap()">'
    for st in ['Aktif', 'Mutasi', 'Resign']:
        h += '<option value="' + st + '" ' + opt_sel(st, status_list) + '>' + st + '</option>'
    h += '</select></div>'

    # Quick presets
    h += '<div class="col-lg-3"><label class="fl"><i class="fas fa-bolt me-1"></i>Preset Cepat</label>'
    h += '<button type="button" class="btn btn-outline-primary btn-sm w-100 mb-1" onclick="applyPreset(\'project,jabatan\')"><i class="fas fa-building me-1"></i>Project + Jabatan</button>'
    h += '<button type="button" class="btn btn-outline-primary btn-sm w-100 mb-1" onclick="applyPreset(\'jabatan\')"><i class="fas fa-id-badge me-1"></i>Jabatan</button>'
    h += '<button type="button" class="btn btn-outline-primary btn-sm w-100 mb-1" onclick="applyPreset(\'project\')"><i class="fas fa-folder me-1"></i>Project</button>'
    h += '<button type="button" class="btn btn-outline-primary btn-sm w-100" onclick="applyPreset(\'gender,jabatan\')"><i class="fas fa-venus-mars me-1"></i>Gender + Jabatan</button>'
    h += '</div>'

    # Export button
    h += '<div class="col-lg-3"><label class="fl"><i class="fas fa-download me-1"></i>Export</label>'
    h += '<button type="button" class="btn btn-success w-100 mb-1" style="font-size:13px" onclick="exportXLS()"><i class="fas fa-file-excel me-1"></i>Export Excel (.xlsx)</button>'
    h += '<button type="button" class="btn btn-outline-success w-100" style="font-size:13px" onclick="exportCSV()"><i class="fas fa-file-csv me-1"></i>Export CSV</button>'
    h += '</div>'

    h += '</div>'

    # ============ TABLE ============
    h += '<div style="overflow:auto;max-height:75vh;border:1px solid var(--g2);border-radius:12px">'
    h += '<table style="width:100%;border-collapse:collapse;font-size:13px;min-width:600px">'

    # --- HEADER ---
    h += '<thead><tr>'
    for i, d in enumerate(rd):
        # === PERBAIKAN: Lebar kolom & No Wrap untuk Project & Jabatan ===
        base_style = 'background:#0652DD;color:#fff;padding:12px 10px;text-align:left;font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;border-bottom:3px solid #044078;position:sticky;top:0;z-index:2;'
        
        if d == 'project':
            style = base_style + 'min-width:200px;white-space:nowrap;'
        elif d == 'jabatan':
            style = base_style + 'min-width:220px;white-space:nowrap;'
        else:
            style = base_style + 'width:150px;'
            
        h += '<th style="' + style + '">' + dim_labels.get(d, d) + '</th>'
        
    for cv in cv_list:
        h += '<th style="background:#0652DD;color:#fff;padding:12px 10px;text-align:center;font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;border-bottom:3px solid #044078;position:sticky;top:0;z-index:2;min-width:70px">' + cv + '</th>'
    h += '<th style="background:#0652DD;color:#fff;padding:12px 10px;text-align:center;font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;border-bottom:3px solid #044078;position:sticky;top:0;z-index:2;min-width:95px">Grand Total</th>'
    h += '</tr></thead>'

    # --- BODY ---
    h += '<tbody>'
    row_idx = 0
    prev_group = None
    rowspan_rendered = set()

    for r in rows_data:
        current_group = r['key'][0] if num_col_dims > 1 else None

        # Subtotal: sebelum baris pertama grup BARU
        if has_sub and prev_group is not None and current_group != prev_group:
            sub = pivot['subtotals'].get(prev_group, {})
            h += '<tr style="background:#FFF3CD;border-top:3px solid #F39C12;border-bottom:2px solid #F39C12">'
            h += '<td colspan="' + str(num_col_dims) + '" style="padding:9px 14px;font-weight:700;font-size:12px;color:#856404"><i class="fas fa-layer-group me-1"></i>Subtotal ' + hesc(str(prev_group)) + ' <span style="font-weight:400;opacity:.7">(' + str(sub.get('_count', 0)) + ' item)</span></td>'
            for cv in cv_list:
                h += '<td style="padding:9px 10px;text-align:center;font-weight:700;color:#856404;font-size:13px">' + str(sub.get(cv, 0)) + '</td>'
            h += '<td style="padding:9px 10px;text-align:center;font-weight:800;color:#fff;background:#F39C12;font-size:14px">' + str(sub.get('_count', 0)) + '</td>'
            h += '</tr>'

        prev_group = current_group

        # Data row
        is_odd = row_idx % 2 == 0
        bg = '#F8F9FA' if is_odd else '#FFFFFF'
        sep = ''
        if num_col_dims > 1 and row_idx > 0:
            prev_key_0 = rows_data[row_idx - 1]['key'][0]
            if r['key'][0] != prev_key_0:
                sep = 'border-top:3px solid var(--g3);'

        h += '<tr style="background:' + bg + ';' + sep + '">'
        for i, kv in enumerate(r['key']):
            # === PERBAIKAN: Style Cell untuk Project & Jabatan ===
            dim_name = rd[i] # Nama dimensi (project/jabatan/gender)
            
            # Base style
            cell_style = "padding:8px 12px;font-size:12px;"
            
            # Jika Project atau Jabatan: tambahkan nowrap dan ellipsis
            if dim_name in ('project', 'jabatan'):
                cell_style += "white-space:nowrap;max-width:300px;overflow:hidden;text-overflow:ellipsis;"
            
            if i == 0 and num_col_dims > 1:
                if current_group not in rowspan_rendered:
                    span = pivot['group_spans'].get(current_group, 1)
                    # Style untuk cell utama (rowspan)
                    rowspan_style = cell_style + "font-weight:700;font-size:13px;vertical-align:middle;border-right:2px solid var(--g2);background:rgba(9,132,227,.04);letter-spacing:.2px"
                    h += '<td rowspan="' + str(span) + '" style="' + rowspan_style + '" title="' + hesc(str(kv)) + '">' + hesc(str(kv)) + '</td>'
                    rowspan_rendered.add(current_group)
            else:
                indent = '&nbsp;&nbsp;&nbsp;' if i == 1 and num_col_dims > 1 else ''
                fw = 'font-weight:500;' if i == 1 and num_col_dims > 1 else ''
                # Apply style
                final_style = cell_style + fw
                h += '<td style="' + final_style + '" title="' + hesc(str(kv)) + '">' + indent + hesc(str(kv)) + '</td>'
                
        for cv in cv_list:
            v = r['counts'].get(cv, 0)
            vc = '#2D3436' if v > 0 else '#CED4DA'
            fw = 'font-weight:600;' if v > 0 else ''
            h += '<td style="padding:8px 10px;text-align:center;color:' + vc + ';' + fw + 'font-size:13px">' + str(v) + '</td>'
        h += '<td style="padding:8px 10px;text-align:center;font-weight:700;font-size:14px;color:#0652DD;background:rgba(9,132,227,.06)">' + str(r['total']) + '</td>'
        h += '</tr>'
        row_idx += 1

    # Subtotal terakhir
    if has_sub and prev_group:
        sub = pivot['subtotals'].get(prev_group, {})
        h += '<tr style="background:#FFF3CD;border-top:3px solid #F39C12;border-bottom:2px solid #F39C12">'
        h += '<td colspan="' + str(num_col_dims) + '" style="padding:9px 14px;font-weight:700;font-size:12px;color:#856404"><i class="fas fa-layer-group me-1"></i>Subtotal ' + hesc(str(prev_group)) + ' <span style="font-weight:400;opacity:.7">(' + str(sub.get('_count', 0)) + ' item)</span></td>'
        for cv in cv_list:
            h += '<td style="padding:9px 10px;text-align:center;font-weight:700;color:#856404;font-size:13px">' + str(sub.get(cv, 0)) + '</td>'
        h += '<td style="padding:9px 10px;text-align:center;font-weight:800;color:#fff;background:#F39C12;font-size:14px">' + str(sub.get('_count', 0)) + '</td>'
        h += '</tr>'

    # Grand total
    ct = pivot['col_totals']
    h += '<tr style="background:linear-gradient(135deg,#0652DD,#0984E3);color:#fff;border-top:4px solid #044078">'
    h += '<td colspan="' + str(num_col_dims) + '" style="padding:14px 12px;font-weight:800;font-size:14px;letter-spacing:1px">GRAND TOTAL</td>'
    for cv in cv_list:
        h += '<td style="padding:14px 10px;text-align:center;font-weight:800;font-size:15px">' + str(ct.get(cv, 0)) + '</td>'
    h += '<td style="padding:14px 10px;text-align:center;font-weight:900;font-size:17px;background:rgba(255,255,255,.15)">' + str(ct.get('total', 0)) + '</td>'
    h += '</tr>'

    h += '</tbody></table></div>'

    h += '<div class="d-flex justify-content-between align-items-center mt-2" style="font-size:11px;color:var(--g5)">'
    h += '<span><i class="fas fa-info-circle me-1"></i>Hold <kbd>Ctrl</kbd> + Click untuk pilih beberapa dimensi. Subtotal otomatis tampil saat 2+ dimensi baris.</span>'
    h += '<span>Diperbarui: ' + datetime.datetime.now().strftime('%d/%m/%Y %H:%M') + '</span>'
    h += '</div>'

    h += '</div></div>'

    # ============ JAVASCRIPT ============
    h += '''<script>
    function getSelected(selId){
        var sel=document.getElementById(selId);
        var vals=[];
        for(var i=0;i<sel.options.length;i++){
            if(sel.options[i].selected) vals.push(sel.options[i].value);
        }
        return vals;
    }
    function buildParams(){
        var params=[];
        var rd=getSelected("selRowDims");
        for(var i=0;i<rd.length;i++) params.push("row_dims="+encodeURIComponent(rd[i]));
        var st=getSelected("selStatus");
        for(var i=0;i<st.length;i++) params.push("status="+encodeURIComponent(st[i]));
        params.push("sub=1");
        return params.join("&");
    }
    function submitRekap(){
        window.location.href="/employees/rekap?"+buildParams();
        return false;
    }
    function applyPreset(dims){
        var sel=document.getElementById("selRowDims");
        var target=dims.split(",");
        for(var i=0;i<sel.options.length;i++){
            sel.options[i].selected=target.indexOf(sel.options[i].value)>=0;
        }
        submitRekap();
    }
    function exportXLS(){
        window.location.href="/employees/rekap/export?"+buildParams();
    }
    function exportCSV(){
        window.location.href="/employees/rekap/export/csv?"+buildParams();
    }
    </script>'''
    return h


def _render_grafik(all_proj, all_jab, total_all):
    # Generate year list (2015 s.d tahun sekarang)
    current_year = datetime.date.today().year
    year_list = list(range(current_year, current_year - 8, -1))

    h = '<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>'

    # ============ FILTER FORM ============
    h += '<div class="cd"><div class="ch">'
    h += '<span><i class="fas fa-chart-bar me-2"></i>Grafik Karyawan</span>'
    h += '<span class="badge badge-i" style="font-size:12px;padding:6px 14px"><i class="fas fa-database me-1"></i>Database: ' + str(total_all) + '</span>'
    h += '</div><div class="cb">'

    h += '<div class="row g-3">'
    # Status
    h += '<div class="col-lg-2"><label class="fl"><i class="fas fa-filter me-1"></i>Status</label><div class="d-flex flex-column gap-1">'
    for st in ['Aktif', 'Mutasi', 'Resign']:
        h += '<div class="form-check"><input type="checkbox" class="form-check-input fci grafik-filter" data-filter="status" value="' + st + '" checked onchange="loadCharts()"><label class="form-check-label" style="font-size:12px">' + st + '</label></div>'
    h += '</div></div>'
    # Gender
    h += '<div class="col-lg-2"><label class="fl"><i class="fas fa-venus-mars me-1"></i>Gender</label><div class="d-flex flex-column gap-1">'
    for g in ['L', 'P']:
        h += '<div class="form-check"><input type="checkbox" class="form-check-input fci grafik-filter" data-filter="gender" value="' + g + '" onchange="loadCharts()"><label class="form-check-label" style="font-size:12px">' + g + '</label></div>'
    h += '</div></div>'
    # Project
    h += '<div class="col-lg-4"><label class="fl"><i class="fas fa-building me-1"></i>Project</label><div style="max-height:120px;overflow:auto;border:1px solid var(--g3);border-radius:8px;padding:6px;background:#fff">'
    for p in all_proj:
        h += '<div class="form-check"><input type="checkbox" class="form-check-input fci grafik-filter" data-filter="project" value="' + hesc(p) + '" onchange="loadCharts()"><label class="form-check-label" style="font-size:11px">' + hesc(p) + '</label></div>'
    h += '</div></div>'
    # Jabatan
    h += '<div class="col-lg-4"><label class="fl"><i class="fas fa-id-badge me-1"></i>Jabatan</label><div style="max-height:120px;overflow:auto;border:1px solid var(--g3);border-radius:8px;padding:6px;background:#fff">'
    for j in all_jab:
        h += '<div class="form-check"><input type="checkbox" class="form-check-input fci grafik-filter" data-filter="jabatan" value="' + hesc(j) + '" onchange="loadCharts()"><label class="form-check-label" style="font-size:11px">' + hesc(j) + '</label></div>'
    h += '</div></div>'
    h += '</div>'

    # Baris ke-2: Rentang Waktu + Dimensi + Reset
    h += '<div class="row g-3 mt-1">'
    # Tahun
    h += '<div class="col-lg-2"><label class="fl"><i class="fas fa-calendar me-1"></i>Tahun</label><select id="selYear" class="fs" onchange="onYearChange();loadCharts()">'
    h += '<option value="">Semua Tahun</option>'
    for y in year_list:
        if y == current_year:
            h += '<option value="' + str(y) + '" selected>' + str(y) + '</option>'
        else:
            h += '<option value="' + str(y) + '">' + str(y) + '</option>'
    h += '</select></div>'
    # Rentang tanggal
    h += '<div class="col-lg-4"><label class="fl"><i class="fas fa-calendar-day me-1"></i>Rentang Tanggal</label><div class="input-group">'
    h += '<input type="date" class="fc" id="dtStart" onchange="onDateChange();loadCharts()" style="font-size:12px">'
    h += '<span class="input-group-text" style="font-size:11px;background:var(--g1);border-color:var(--g3)">s/d</span>'
    h += '<input type="date" class="fc" id="dtEnd" onchange="onDateChange();loadCharts()" style="font-size:12px">'
    h += '</div></div>'
    # Dimensi grafik batang
    h += '<div class="col-lg-3"><label class="fl"><i class="fas fa-chart-bar me-1"></i>Dimensi Batang</label><select id="dimSelect" class="fs" onchange="loadCharts()">'
    for dv, dl in [('project', 'Project'), ('jabatan', 'Jabatan'), ('wilayah', 'Wilayah'), ('jenis_karyawan', 'Jenis Karyawan')]:
        h += '<option value="' + dv + '">' + dl + '</option>'
    h += '</select></div>'
    # Reset
    h += '<div class="col-lg-3 d-flex align-items-end"><button class="btn btn-outline-secondary btn-sm" onclick="resetFilters()"><i class="fas fa-undo me-1"></i>Reset Semua Filter</button></div>'
    h += '</div>'

    # Info bar filter aktif
    h += '<div id="filterInfo" class="mt-2" style="font-size:11px;color:var(--g5);display:none"><i class="fas fa-info-circle me-1"></i><span id="filterText"></span></div>'

    h += '</div></div>'

    # ============ CHARTS ============
    h += '<div class="row g-3 mt-3">'
    # Status Doughnut
    h += '<div class="col-lg-3"><div class="sc"><div class="si" style="background:#D6EAF8;color:#2471A3"><i class="fas fa-chart-pie"></i></div><div class="sl">Status Karyawan</div><div style="height:260px"><canvas id="chartStatus"></canvas></div><div class="text-center mt-2"><span class="badge badge-i" id="statusTotal" style="font-size:13px">0</span></div></div></div>'
    # Dimension Bar
    h += '<div class="col-lg-5"><div class="sc"><div class="si" style="background:#D5F5E3;color:#1E8449"><i class="fas fa-chart-bar"></i></div><div class="sl" id="barLabel">Per Project</div><div style="height:260px"><canvas id="chartDim"></canvas></div><div class="text-center mt-2"><span class="badge badge-s" id="dimTotal" style="font-size:13px">0</span></div></div></div>'
    # Gender Doughnut
    h += '<div class="col-lg-4"><div class="sc"><div class="si" style="background:#FDEBD0;color:#CA6F1E"><i class="fas fa-venus-mars"></i></div><div class="sl">Gender</div><div style="height:260px"><canvas id="chartGender"></canvas></div><div class="text-center mt-2"><span class="badge badge-w" id="genderTotal" style="font-size:13px">0</span></div></div></div>'
    # Trend Line (full width)
    h += '<div class="col-12"><div class="sc"><div class="si" style="background:#D4E6F1;color:#1A5276"><i class="fas fa-chart-line"></i></div><div class="sl">Trend Masuk &amp; Keluar Karyawan (Bulanan)</div><div style="height:320px"><canvas id="chartTrend"></canvas></div></div></div>'
    h += '</div>'

    # ============ JAVASCRIPT ============
    h += '''<script>
    var chartStatus=null,chartDim=null,chartGender=null,chartTrend=null;
    var chartColors=["#0984E3","#00CEC9","#E74C3C","#F39C12","#6C5CE7","#00B894","#FD79A8","#FDCB6E","#74B9FF","#A29BFE","#55EFC4","#FF7675","#636E72","#2D3436","#DFE6E9","#B2BEC3"];

    function getFilters(){
        var f={status:[],project:[],jabatan:[],gender:[]};
        document.querySelectorAll(".grafik-filter").forEach(function(cb){
            if(cb.checked) f[cb.dataset.filter].push(cb.value);
        });
        return f;
    }

    function loadCharts(){
        var f=getFilters();
        var dim=document.getElementById("dimSelect").value;
        var year=document.getElementById("selYear").value;
        var sd=document.getElementById("dtStart").value;
        var ed=document.getElementById("dtEnd").value;

        var params=new URLSearchParams();
        f.status.forEach(function(v){params.append("status",v)});
        f.project.forEach(function(v){params.append("project",v)});
        f.jabatan.forEach(function(v){params.append("jabatan",v)});
        f.gender.forEach(function(v){params.append("gender",v)});
        params.set("dimension",dim);
        if(year) params.set("year",year);
        if(sd) params.set("start_date",sd);
        if(ed) params.set("end_date",ed);

        fetch("/api/emp_grafik_data?"+params.toString()).then(function(r){return r.json()}).then(function(d){
            renderStatus(d.status,d.total);
            renderDim(d.dimension,d.total,dim);
            renderGender(d.gender,d.total);
            renderTrend(d.join_trend,d.exit_trend);
            document.getElementById("statusTotal").textContent=d.total+" karyawan";
            document.getElementById("dimTotal").textContent=d.total+" karyawan";
            document.getElementById("genderTotal").textContent=d.total+" karyawan";
            showFilterInfo(d.filter_info,d.total,d.total_masuk,d.total_exit);
        });
    }

    function showFilterInfo(fi,total,total_masuk,total_exit){
        var el=document.getElementById("filterInfo");
        var parts=[];
        if(fi.year) parts.push("Tahun: "+fi.year);
        if(fi.start_date&&fi.end_date) parts.push("Rentang: "+fi.start_date+" s/d "+fi.end_date);
        else if(fi.start_date) parts.push("Mulai: "+fi.start_date);
        else if(fi.end_date) parts.push("Sampai: "+fi.end_date);
        if(fi.status.length>0&&fi.status.length<3) parts.push("Status: "+fi.status.join(", "));
        if(fi.project.length>0) parts.push("Project: "+fi.project.length+" dipilih");
        if(fi.jabatan.length>0) parts.push("Jabatan: "+fi.jabatan.length+" dipilih");
        if(fi.gender.length>0) parts.push("Gender: "+fi.gender.join(", "));
        if(parts.length>0){
            el.style.display="block";
            document.getElementById("filterText").textContent=parts.join(" | ")+" — Chart: "+total+" | Masuk: "+total_masuk+" (Aktif) | Keluar: "+total_exit+" (Resign)";
        } else {
            el.style.display="none";
        }
    }

    function onYearChange(){
        if(document.getElementById("selYear").value){
            document.getElementById("dtStart").value="";
            document.getElementById("dtEnd").value="";
        }
    }

    function onDateChange(){
        if(document.getElementById("dtStart").value||document.getElementById("dtEnd").value){
            document.getElementById("selYear").value="";
        }
    }

    function renderStatus(data,total){
        var labels=Object.keys(data);var values=Object.values(data);
        if(chartStatus)chartStatus.destroy();
        chartStatus=new Chart(document.getElementById("chartStatus"),{type:"doughnut",data:{labels:labels,datasets:[{data:values,backgroundColor:chartColors.slice(0,labels.length),borderWidth:2,borderColor:"#fff"}]},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:"bottom",labels:{font:{size:11},padding:8}},tooltip:{callbacks:{label:function(ctx){var pct=total>0?((ctx.parsed/total)*100).toFixed(1):0;return ctx.label+": "+ctx.parsed+" ("+pct+"%)"}}}}}});
    }

    function renderDim(data,total,dim){
        var entries=Object.entries(data).sort(function(a,b){return b[1]-a[1]}).slice(0,20);
        var labels=entries.map(function(e){return e[0]});var values=entries.map(function(e){return e[1]});
        var dimNames={project:"Per Project",jabatan:"Per Jabatan",wilayah:"Per Wilayah",jenis_karyawan:"Per Jenis"};
        document.getElementById("barLabel").textContent=dimNames[dim]||"Per Dimensi";
        if(chartDim)chartDim.destroy();
        chartDim=new Chart(document.getElementById("chartDim"),{type:"bar",data:{labels:labels,datasets:[{label:"Jumlah",data:values,backgroundColor:"rgba(9,132,227,0.7)",borderColor:"#0984E3",borderWidth:1,borderRadius:4}]},options:{indexAxis:"y",responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false},tooltip:{callbacks:{label:function(ctx){return ctx.parsed.x+" karyawan"}}}},scales:{x:{beginAtZero:true,grid:{color:"rgba(0,0,0,.05)"}},y:{grid:{display:false},ticks:{font:{size:10}}}}}});
    }

    function renderGender(data,total){
        var labels=Object.keys(data);var values=Object.values(data);
        var colors={"L":"#0984E3","P":"#E74C3C"};
        var bg=labels.map(function(l){return colors[l]||"#636E72"});
        if(chartGender)chartGender.destroy();
        chartGender=new Chart(document.getElementById("chartGender"),{type:"doughnut",data:{labels:labels,datasets:[{data:values,backgroundColor:bg,borderWidth:2,borderColor:"#fff"}]},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:"bottom",labels:{font:{size:12},padding:10}},tooltip:{callbacks:{label:function(ctx){var pct=total>0?((ctx.parsed/total)*100).toFixed(1):0;return ctx.label+": "+ctx.parsed+" ("+pct+"%)"}}}}}});
    }

    function renderTrend(joinData,exitData){
        var labels=joinData.map(function(d){return d.month});
        var joinVals=joinData.map(function(d){return d.count});
        var exitVals=exitData.map(function(d){return d.count});

        if(chartTrend)chartTrend.destroy();
        chartTrend=new Chart(document.getElementById("chartTrend"),{
            type:"line",
            data:{
                labels:labels,
                datasets:[
                    {
                        label:"Masuk",
                        data:joinVals,
                        borderColor:"#00B894",
                        backgroundColor:"rgba(0,184,148,0.1)",
                        fill:true,
                        tension:0.3,
                        pointRadius:3,
                        pointBackgroundColor:"#00B894",
                        borderWidth:2.5,
                        order:2
                    },
                    {
                        label:"Keluar (Resign)",
                        data:exitVals,
                        borderColor:"#E74C3C",
                        backgroundColor:"rgba(231,76,60,0.08)",
                        fill:true,
                        tension:0.3,
                        pointRadius:3,
                        pointBackgroundColor:"#E74C3C",
                        borderWidth:2.5,
                        borderDash:[5,3],
                        order:1
                    }
                ]
            },
            options:{
                responsive:true,
                maintainAspectRatio:false,
                interaction:{mode:"index",intersect:false},
                plugins:{
                    legend:{position:"top",labels:{font:{size:12},padding:15,usePointStyle:true,pointStyle:"circle"}},
                    tooltip:{
                        backgroundColor:"rgba(45,52,54,0.9)",
                        titleFont:{size:12},
                        bodyFont:{size:11},
                        padding:10,
                        callbacks:{
                            title:function(items){return items[0].label},
                            label:function(ctx){
                                return " "+ctx.dataset.label+": "+ctx.parsed.y+" orang";
                            },
                            afterBody:function(items){
                                var masuk=items[0].parsed.y;
                                var keluar=items[1].parsed.y;
                                var net=masuk-keluar;
                                var sign=net>=0?"+":"";
                                return ["","──────────"," Net: "+sign+Math.abs(net)+" orang"];
                            }
                        }
                    }
                },
                scales:{
                    x:{grid:{display:false},ticks:{font:{size:10},maxRotation:45,minRotation:0,autoSkip:true,maxTicksLimit:18}},
                    y:{beginAtZero:true,grid:{color:"rgba(0,0,0,.05)"},ticks:{stepSize:1,precision:0}}
                }
            }
        });
    }

    function resetFilters(){
        document.querySelectorAll(".grafik-filter").forEach(function(cb){cb.checked=false});
        document.querySelectorAll('.grafik-filter[data-filter="status"]').forEach(function(cb){cb.checked=true});
        document.getElementById("selYear").value="";
        document.getElementById("dtStart").value="";
        document.getElementById("dtEnd").value="";
        loadCharts();
    }

    loadCharts();
    </script>'''
    return h

# ====================== EMPLOYEE ROUTES ======================
@app.route('/employees')
@app.route('/employees/<subtab>')
def employees(subtab='aktif'):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    role = session.get('role')
    
    # === LOGIKA HAK AKSES ===
    current_user = User.query.get(session['user_id'])
    can_edit = user_menu_allowed('employees', current_user, 'edit')
    # ========================

    if subtab not in ('aktif', 'mutasi', 'resign', 'kontrak', 'pending'):
        subtab = 'aktif'
    if role == 'user':
        eid = session.get('employee_id')
        if not eid:
            flash('Data karyawan tidak ditemukan', 'warning')
            return redirect(url_for('dashboard'))
        emps = Employee.query.filter_by(id=eid).all()
    else:
        if subtab == 'aktif':
            emps = Employee.query.filter_by(emp_status='Aktif', is_pending=False).all()
        elif subtab == 'mutasi':
            emps = Employee.query.filter_by(emp_status='Mutasi').all()
        elif subtab == 'resign':
            emps = Employee.query.filter_by(emp_status='Resign').all()
        elif subtab == 'kontrak':
            emps = Employee.query.filter(Employee.end_date_contract != None, Employee.end_date_contract <= datetime.date.today() + datetime.timedelta(days=30), Employee.emp_status == 'Aktif').all()
        elif subtab == 'pending':
            emps = Employee.query.filter_by(is_pending=True).all()
        else:
            emps = []
            
    mut_col = '<th>KET. MUTASI</th>' if subtab == 'mutasi' else ''
    resign_col = '<th>RESIGN DATE</th>' if subtab == 'resign' else ''
    
    # === TOMBOL AKSI (DENGAN CEK can_edit) ===
    btns_left = ''
    btns_right = ''
    
    # Tombol Tambah Hanya jika bisa Edit
    if can_edit:
        btns_left += '<a href="/employees/add" class="btn btn-primary btn-sm"><i class="fas fa-plus me-1"></i>Tambah</a>'
    
    btns_left += '<a href="/employees/rekap" class="btn btn-accent btn-sm"><i class="fas fa-table me-1"></i>Rekap</a>'
    btns_left += '<a href="/employees/grafik" class="btn btn-outline-info btn-sm"><i class="fas fa-chart-bar me-1"></i>Grafik</a>'
    
    # Tombol Import/Hapus Hanya jika bisa Edit
    if can_edit:
        btns_right += '<button class="btn btn-outline-success btn-sm" onclick="document.getElementById(\'importForm\').click()"><i class="fas fa-file-import me-1"></i>Import</button>'
        btns_right += '<a href="/employees/export/csv" class="btn btn-outline-primary btn-sm"><i class="fas fa-file-csv me-1"></i>CSV</a>'
        btns_right += '<a href="/employees/export/xls" class="btn btn-outline-primary btn-sm"><i class="fas fa-file-excel me-1"></i>XLS</a>'
        btns_right += '<a href="/employees/template" class="btn btn-outline-secondary btn-sm"><i class="fas fa-download me-1"></i>Template</a>'
        btns_right += '<button class="btn btn-outline-danger btn-sm" onclick="batchDelete()"><i class="fas fa-trash me-1"></i>Hapus</button>'
        btns_right += '<input type="file" id="importForm" accept=".csv,.xlsx" style="display:none" onchange="importFile(this)">'
    else:
        # Jika hanya View, tetap boleh Export
        btns_right += '<a href="/employees/export/csv" class="btn btn-outline-primary btn-sm"><i class="fas fa-file-csv me-1"></i>CSV</a>'
        btns_right += '<a href="/employees/export/xls" class="btn btn-outline-primary btn-sm"><i class="fas fa-file-excel me-1"></i>XLS</a>'

    # === BANGUN BARIS TABEL (LENGKAP) ===
    rows = ''
    for i, e in enumerate(emps, 1):
        foto = foto_url(e.foto, e.updated_at)
        onerr = ONERR_PIC.replace('default', str(e.nik or i))
        mut_info = '<td style="max-width:200px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + (e.keterangan_mutasi or '-') + '</td>' if subtab == 'mutasi' else ''
        resign_info = '<td>' + fd(e.resign_date) + '</td>' if subtab == 'resign' else ''
        
        # Checkbox hanya jika bisa Edit
        chk = '<input type="checkbox" class="form-check-input fci" name="emp_sel" value="' + str(e.id) + '">' if can_edit else ''
        
        stbadge = 'badge-s' if e.emp_status == 'Aktif' else 'badge-w' if e.emp_status == 'Mutasi' else 'badge-d'
        pendbadge = ' <span class="badge badge-w ms-1">Pending</span>' if e.is_pending else ''
        
        eb = ''
        # Tombol Edit/Status hanya jika bisa Edit
        if can_edit:
            eb = '<div class="btn-group btn-group-sm"><a href="/employees/edit/' + str(e.id) + '" class="btn btn-outline-primary"><i class="fas fa-edit"></i></a><a href="/employees/status/' + str(e.id) + '" class="btn btn-outline-warning"><i class="fas fa-exchange-alt"></i></a></div>'
        else:
            # Jika user biasa, bisa ajukan perubahan (opsional)
            # eb = '<a href="/employees/request_change/' + str(e.id) + '" class="btn btn-outline-primary btn-sm"><i class="fas fa-edit me-1"></i>Ajukan</a>'
            pass
            
        # Tombol View selalu ada
        eb = '<a href="/employees/view/' + str(e.id) + '" class="btn btn-outline-info btn-sm me-1"><i class="fas fa-eye"></i></a>' + eb
        
        # Susun baris tabel sesuai urutan asli
        rows += '<tr><td>' + chk + ' ' + str(i) + '</td><td>' + (e.no_masuk or '') + '</td><td>' + (e.nik or '') + '</td>'
        rows += '<td>' + (e.nik_hyundai or '') + '</td>' # NIK HYUNDAI
        rows += '<td>' + (e.wilayah or '') + '</td>'
        rows += '<td><div style="display:flex;align-items:center;gap:8px"><img src="' + foto + '" class="avt" ' + onerr + '>' + e.nama + pendbadge + '</div></td>'
        rows += '<td>' + (e.project or '') + '</td>'
        rows += '<td>' + (e.departement or '') + '</td>' # DEPARTEMENT
        rows += '<td>' + (e.level_karyawan or '') + '</td>' # <--- TAMBAHKAN BARIS INI SETELAH DEPARTEMENT
        rows += '<td>' + (e.jabatan or '') + '</td><td>' + fd(e.join_date_psg) + '</td><td>' + (e.masa_kerja or '') + '</td>'
        rows += '<td><span class="badge ' + stbadge + '">' + e.emp_status + '</span></td><td>' + (e.jenis_karyawan or '') + '</td><td>' + (e.gender or '') + '</td>'
        rows += '<td>' + (e.pendidikan_terakhir or '') + '</td><td>' + (e.status_tk or '') + '</td><td>' + (e.status_nikah or '') + '</td><td>' + str(e.jumlah_anak or 0) + '</td>'
        rows += '<td>' + (e.email_pribadi or '') + '</td><td>' + (e.tempat_lahir or '') + '</td><td>' + fd(e.tanggal_lahir) + '</td>'
        rows += '<td>' + (e.npwp or '') + '</td><td>' + (e.no_ktp or '') + '</td><td>' + (e.no_kk or '') + '</td><td>' + (e.nama_ibu or '') + '</td>'
        rows += '<td style="max-width:120px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + (e.alamat_ktp or '') + '</td>'
        rows += '<td style="max-width:120px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + (e.alamat_domisili or '') + '</td>'
        rows += '<td>' + (e.no_rek or '') + '</td><td>' + (e.agama or '') + '</td><td>' + (e.gol_darah or '') + '</td>'
        rows += '<td>' + (e.no_bpjs_tk or '') + '</td><td>' + (e.no_bpjs_kes or '') + '</td><td>' + (e.no_hp or '') + '</td>'
        rows += '<td>' + (e.emergency_contact or '') + '</td><td>' + (e.nama_emergency or '') + '</td>'
        rows += '<td>' + (e.kontrak_lama or '') + '</td><td>' + (e.kontrak_baru or '') + '</td><td>' + (e.status_pkwt or '') + '</td>'
        rows += '<td>' + fd(e.end_date_contract) + '</td><td>' + (e.periode_pkwt or '') + '</td><td style="max-width:100px">' + (e.ket or '') + '</td>'
        rows += mut_info + resign_info + '<td>' + eb + '</td></tr>'

    # === TABS ===
    tabs = '<ul class="nav nav-tabs mb-2">'
    for t, lbl in [('aktif', 'Aktif'), ('mutasi', 'Mutasi'), ('resign', 'Resign'), ('kontrak', 'Habis Kontrak')]:
        cls = 'active' if subtab == t else ''
        tabs += '<li class="nav-item"><a class="nav-link ' + cls + '" href="/employees/' + t + '">' + lbl + '</a></li>'
    if can_edit: # Tab Pending hanya untuk yang bisa edit
        cls = 'active' if subtab == 'pending' else ''
        tabs += '<li class="nav-item"><a class="nav-link ' + cls + '" href="/employees/pending">Pending</a></li>'
    tabs += '</ul>'

    # === HEADER CARD ===
    header_left = '<div class="d-flex align-items-center gap-2"><h4 style="margin:0">Data Karyawan</h4><span class="badge bg-secondary" style="font-size:12px;padding:5px 10px">' + str(len(emps)) + '</span></div>'
    header_right = '<div class="d-flex gap-1 flex-wrap">' + btns_left + btns_right + '</div>'

    # === TABLE HEADER (LENGKAP) ===
    ths = '<th style="width:30px">' + ('<input type="checkbox" class="form-check-input fci" onclick="tga(this,\'emp_sel\')">' if can_edit else '') + '</th><th>NO MASUK</th><th>NIK</th><th>NIK HYUNDAI</th><th>WILAYAH</th><th>NAMA</th><th>PROJECT</th><th>DEPARTEMENT</th><th>LEVEL KARYAWAN</th><th>JABATAN</th><th>JOIN DATE</th><th>MASA KERJA</th><th>STATUS KARYAWAN</th><th>JENIS KARYAWAN</th><th>GENDER</th><th>PENDIDIKAN</th><th>STATUS (TK/K/K2/K3)</th><th>STATUS PERNIKAHAN</th><th>ANAK</th><th>EMAIL</th><th>TEMPAT LAHIR</th><th>TGL LAHIR</th><th>NO. NPWP</th><th>NO. KTP</th><th>NO. KK</th><th>NAMA IBU</th><th>ALAMAT KTP</th><th>ALAMAT DOMISILI</th><th>NO REK</th><th>AGAMA</th><th>GOL DARAH</th><th>BPJS TK</th><th>BPJS KES</th><th>NO HP</th><th>EMERGENCY</th><th>NAMA EMER</th><th>KONTRAK LAMA</th><th>KONTRAK BARU</th><th>PKWT</th><th>END DATE</th><th>PERIODE</th><th>KET</th>' + mut_col + resign_col + '<th>AKSI</th>'
    
    # === FINAL CONTENT ===
    content = tabs
    content += '<div class="cd"><div class="ch">' + header_left + header_right + '</div>'
    content += '<div class="p-2 border-bottom"><div class="sbx" style="max-width:300px"><i class="fas fa-search"></i><input type="text" class="fc" placeholder="Cari karyawan..." id="srcEmp" onkeyup="searchTable(\'srcEmp\')"></div></div>'
    content += '<div class="trw"><table class="tbl"><thead><tr>' + ths + '</tr></thead><tbody>' + rows + '</tbody></table></div></div>'
    
    # Script JS
    sc = 'function importFile(el){var f=el.files[0];if(!f)return;var fd=new FormData();fd.append("file",f);fd.append("subtab","' + subtab + '");fetch("/employees/import",{method:"POST",body:fd}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}'
    sc += 'function batchDelete(){var ids=[];document.querySelectorAll("input[name=emp_sel]:checked").forEach(function(c){ids.push(c.value)});if(!ids.length){alert("Pilih data dulu!");return}if(confirm("Hapus "+ids.length+" data?"))fetch("/employees/batch_delete",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({ids:ids})}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}'
    content += '<script>' + sc + '</script>'
    
    return render_template_string(base('Data Karyawan', content, 'employees'))

@app.route('/employees/bulk_photo', methods=['GET'])
@role_req('root', 'superadmin', 'admin')
def emp_bulk_photo():
    # Ambil daftar karyawan aktif
    employees = Employee.query.filter_by(emp_status='Aktif', is_pending=False).order_by(Employee.nama).all()
    
    # Ambil daftar file foto yang sudah ada di folder nama_foto
    foto_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'nama_foto')
    existing_photos = []
    if os.path.exists(foto_dir):
        for f in os.listdir(foto_dir):
            if f.lower().endswith(('.jpg', '.jpeg', '.png', '.gif')):
                # Cek apakah foto ini sudah terpakai oleh karyawan
                used_by = Employee.query.filter(Employee.foto == 'nama_foto/' + f).first()
                existing_photos.append({
                    'filename': f,
                    'url': '/uploads/nama_foto/' + f,
                    'used': bool(used_by),
                    'used_by_name': used_by.nama if used_by else ''
                })

    content = '''
    <div class="cd">
        <div class="ch">
            <span><i class="fas fa-images me-2"></i>Upload Foto Karyawan (Batch)</span>
            <div class="d-flex gap-2">
                <button class="btn btn-outline-danger btn-sm" onclick="deleteUnmatched()"><i class="fas fa-trash me-1"></i>Hapus Foto Tidak Cocok</button>
                <button class="btn btn-accent btn-sm" onclick="saveAllMatched()"><i class="fas fa-magic me-1"></i>Auto-Match Semua</button>
            </div>
        </div>
        <div class="cb">
            <div class="alert al-i mb-3">
                <i class="fas fa-info-circle me-2"></i>
                <strong>Cara Penggunaan:</strong><br>
                1. Upload banyak foto sekaligus (nama file harus mengandung nama karyawan).<br>
                2. Klik tombol <strong>Simpan</strong> di samping foto untuk memasang ke karyawan yang cocok.<br>
                3. Atau klik <strong>Auto-Match Semua</strong> untuk mencocokkan seluruh foto secara otomatis.
            </div>
            
            <!-- Area Upload -->
            <div class="mb-4">
                <label class="fl">Upload Foto Baru (Bisa Pilih Banyak)</label>
                <div class="dropzone" id="photoDropzone" style="border:2px dashed var(--g3); border-radius:10px; padding:30px; text-align:center; cursor:pointer; background:#FAFBFC">
                    <i class="fas fa-cloud-upload-alt fa-2x mb-2" style="color:var(--p)"></i>
                    <p class="mb-0" style="color:var(--g7)">Seret & Lepas foto di sini, atau klik untuk pilih file</p>
                    <input type="file" id="photoInput" multiple accept="image/*" style="display:none">
                </div>
                <div id="uploadProgress" class="mt-2" style="display:none">
                    <div class="progress"><div class="progress-bar bg-primary progress-bar-striped progress-bar-animated" style="width:0%"></div></div>
                </div>
            </div>

            <!-- Daftar Foto -->
            <h6 class="fw-bold mb-3">Daftar Foto di Server (uploads/nama_foto/)</h6>
            <div class="table-responsive">
                <table class="tbl">
                    <thead>
                        <tr>
                            <th style="width:80px">Foto</th>
                            <th>Nama File</th>
                            <th>Status</th>
                            <th>Karyawan Cocok</th>
                            <th style="width:200px">Aksi</th>
                        </tr>
                    </thead>
                    <tbody id="photoList">
    '''

    for p in existing_photos:
        badge = '<span class="badge badge-s">Terpakai</span>' if p['used'] else '<span class="badge badge-w">Belum Terpakai</span>'
        assign_btn = ''
        if not p['used']:
            # Tombol untuk assign manual atau auto
            assign_btn = f'''<button class="btn btn-success btn-sm" onclick="savePhoto('{p['filename']}")"><i class="fas fa-link me-1"></i>Simpan</button>'''
        
        delete_btn = f'''<button class="btn btn-outline-danger btn-sm" onclick="deletePhoto('{p['filename']}')"><i class="fas fa-trash"></i></button>'''

        # Cari kemungkinan nama karyawan yang cocok dari nama file (sederhana)
        potential_match = ""
        if not p['used']:
            # Logika sederhana: cari nama depan di nama file
            fname_lower = os.path.splitext(p['filename'])[0].lower()
            found_emp = next((e for e in employees if fname_lower in e.nama.lower()), None)
            if found_emp:
                potential_match = f'<span class="text-success small"><i class="fas fa-check-circle me-1"></i>{found_emp.nama}</span>'

        content += f'''
        <tr id="row_{os.path.splitext(p['filename'])[0]}">
            <td><img src="{p['url']}" style="width:60px;height:60px;object-fit:cover;border-radius:6px" onerror="this.style.display='none'"></td>
            <td style="font-family:monospace; font-size:12px">{p['filename']}</td>
            <td>{badge}</td>
            <td>{p['used_by_name'] if p['used'] else potential_match}</td>
            <td>
                {assign_btn}
                {delete_btn}
            </td>
        </tr>
        '''

    content += '''
                    </tbody>
                </table>
            </div>
        </div>
    </div>

    <script>
    // Drag and Drop & Click Upload
    var dropzone = document.getElementById('photoDropzone');
    var input = document.getElementById('photoInput');
    
    dropzone.addEventListener('click', () => input.click());
    
    dropzone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropzone.style.borderColor = 'var(--p)';
        dropzone.style.background = '#F0F7FF';
    });
    dropzone.addEventListener('dragleave', (e) => {
        e.preventDefault();
        dropzone.style.borderColor = 'var(--g3)';
        dropzone.style.background = '#FAFBFC';
    });
    dropzone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropzone.style.borderColor = 'var(--g3)';
        dropzone.style.background = '#FAFBFC';
        handleFiles(e.dataTransfer.files);
    });
    input.addEventListener('change', (e) => {
        handleFiles(e.target.files);
    });

    function handleFiles(files){
        if(files.length === 0) return;
        var formData = new FormData();
        for (var i = 0; i < files.length; i++) {
            formData.append('photos', files[i]);
        }
        
        var prog = document.getElementById('uploadProgress');
        prog.style.display = 'block';
        
        fetch('/employees/bulk_photo/upload', {
            method: 'POST',
            body: formData
        })
        .then(r => r.json())
        .then(d => {
            prog.style.display = 'none';
            if(d.ok){
                alert(d.msg);
                location.reload();
            } else {
                alert('Gagal: ' + d.msg);
            }
        })
        .catch(err => {
            prog.style.display = 'none';
            alert('Error upload: ' + err);
        });
    }

    function savePhoto(filename){
        // Untuk simplisitas, auto-match satu-satu via API save_all
        // Atau buat API khusus jika ingin pilih manual.
        // Di sini kita pakai logika: jika user klik simpan, kita asumsikan auto-match nama file.
        fetch('/employees/bulk_photo/save_all', { method: 'POST' })
        .then(r => r.json())
        .then(d => {
            if(d.ok){ location.reload(); }
            else { alert(d.msg); }
        });
    }

    function deletePhoto(filename){
        if(!confirm('Hapus foto ini?')) return;
        fetch('/employees/bulk_photo/delete', {
            method: 'POST',
            headers: {'Content-Type': 'application/json'},
            body: JSON.stringify({filename: filename})
        })
        .then(r => r.json())
        .then(d => {
            if(d.ok) location.reload();
            else alert(d.msg);
        });
    }

    function saveAllMatched(){
        if(!confirm('Cocokkan dan simpan SEMUA foto yang belum terpakai?')) return;
        fetch('/employees/bulk_photo/save_all', { method: 'POST' })
        .then(r => r.json())
        .then(d => {
            if(d.ok){
                alert(d.msg);
                location.reload();
            } else {
                alert(d.msg);
            }
        });
    }

    function deleteUnmatched(){
        if(!confirm('Hapus SEMUA foto yang tidak cocok dengan nama karyawan mana pun?')) return;
        fetch('/employees/bulk_photo/delete_unmatched', { method: 'POST' })
        .then(r => r.json())
        .then(d => {
            if(d.ok){
                alert(d.msg);
                location.reload();
            }
        });
    }
    </script>
    '''
    
    return render_template_string(base('Upload Foto Karyawan', content, 'employees'))

@app.route('/employees/add', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def emp_add():
    if request.method == 'POST':
        e = Employee()
        date_fields = ('join_date_psg', 'tanggal_lahir', 'end_date_contract', 'resign_date')
        protect_clear = ('nik', 'no_masuk', 'nama')
        errors = []

        # Loop menyimpan data dari form
        for f2, _ in EMP_FIELDS:
            v = request.form.get(f2, '')
            if f2 in date_fields:
                parsed = parse_date_flex(v)
                if parsed is not None:
                    setattr(e, f2, parsed)
            elif f2 == 'jumlah_anak':
                if v and v.isdigit():
                    setattr(e, f2, int(v))
            elif f2 in protect_clear:
                if v.strip():
                    setattr(e, f2, v.strip())
                else:
                    errors.append(f2 + ' tidak boleh kosong')
            else:
                # Termasuk level_karyawan, departement, nik_hyundai, dll akan tertangkap di sini
                setattr(e, f2, v)

        # Handle status dan keterangan mutasi
        emp_st = request.form.get('emp_status', '')
        if emp_st:
            e.emp_status = emp_st
        else:
            e.emp_status = 'Aktif' # Default

        mut_ket = request.form.get('keterangan_mutasi', '')
        e.keterangan_mutasi = mut_ket

        # Upload foto
        nf = request.files.get('foto')
        if nf:
            e.foto = up_file(nf, 'photos')

        if errors:
            for err in errors:
                flash(err, 'danger')
            return redirect(url_for('emp_add'))

        try:
            db.session.add(e)
            db.session.commit()
            flash('Data karyawan berhasil ditambahkan!', 'success')
            # === BARIS INI YANG DIPERBAIKI ===
            log_act(session['user_id'], session['username'], 'ADD_EMPLOYEE', 'Tambah: ' + e.nama)
            # =================================
            return redirect(url_for('employees'))
        except Exception as ex:
            db.session.rollback()
            flash('Gagal menyimpan data: ' + str(ex), 'danger')
            
    return render_template_string(base('Tambah Karyawan', emp_form(None), 'employees'))

@app.route('/employees/edit/<eid>', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def emp_edit(eid):
    e = Employee.query.get_or_404(eid)
    if request.method == 'POST':
        date_fields = ('join_date_psg', 'tanggal_lahir', 'end_date_contract', 'resign_date')
        protect_clear = ('nik', 'no_masuk', 'nama')
        errors = []

        for f2, _ in EMP_FIELDS:
            v = request.form.get(f2, '')
            if f2 in date_fields:
                parsed = parse_date_flex(v)
                if parsed is not None:
                    setattr(e, f2, parsed)
            elif f2 == 'jumlah_anak':
                if v and v.isdigit():
                    setattr(e, f2, int(v))
            elif f2 in protect_clear:
                if v.strip():
                    setattr(e, f2, v.strip())
                else:
                    errors.append(f2 + ' tidak boleh kosong')
            else:
                setattr(e, f2, v)

        emp_st = request.form.get('emp_status', '')
        if emp_st:
            e.emp_status = emp_st

        mut_ket = request.form.get('keterangan_mutasi', '')
        e.keterangan_mutasi = mut_ket

        # Upload foto baru → hapus foto lama
        nf = request.files.get('foto')
        if nf:
            old_foto = e.foto or ''
            e.foto = up_file(nf, 'photos', old_foto)

        if errors:
            for err in errors:
                flash(err, 'danger')
            return redirect(url_for('emp_edit', eid=eid))

        try:
            db.session.commit()
            flash('Data ' + e.nama + ' berhasil diupdate!', 'success')
            log_act(session['user_id'], session['username'], 'EDIT_EMPLOYEE', 'Edit: ' + e.nama)
            return redirect(url_for('employees'))
        except Exception as ex:
            db.session.rollback()
            flash('Gagal menyimpan: ' + str(ex), 'danger')
    return render_template_string(base('Edit Karyawan', emp_form(e), 'employees'))

@app.route('/employees/status/<eid>', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def emp_status(eid):
    e = Employee.query.get_or_404(eid)
    if request.method == 'POST':
        old = e.emp_status
        new_status = request.form.get('new_status', e.emp_status)
        e.emp_status = new_status
        e.keterangan_mutasi = request.form.get('keterangan_mutasi', '')
        if new_status == 'Resign' and not e.resign_date:
            e.resign_date = datetime.date.today()
        if old == 'Resign' and new_status != 'Resign':
            e.resign_date = None
        db.session.commit()
        log_act(session['user_id'], session['username'], 'CHANGE_STATUS', e.nama + ': ' + old + ' -> ' + e.emp_status)
        flash('Status berhasil diubah!', 'success')
        return redirect(url_for('employees'))
    mut_display = 'block' if e.emp_status == 'Mutasi' else 'none'
    sel_aktif = 'selected' if e.emp_status == 'Aktif' else ''
    sel_mut = 'selected' if e.emp_status == 'Mutasi' else ''
    sel_res = 'selected' if e.emp_status == 'Resign' else ''
    content = '<div class="cd"><div class="ch">Ubah Status Karyawan</div><div class="cb">'
    content += '<p class="mb-3"><strong>' + e.nama + '</strong> - ' + (e.nik or '') + ' | Status saat ini: <span class="badge badge-s">' + e.emp_status + '</span></p>'
    content += '<form method="POST"><div class="mb-3"><label class="fl">Status Baru</label><select name="new_status" class="fs" onchange="toggleMut(this.value)">'
    content += '<option value="Aktif" ' + sel_aktif + '>Aktif</option><option value="Mutasi" ' + sel_mut + '>Mutasi</option><option value="Resign" ' + sel_res + '>Resign</option></select></div>'
    content += '<div id="mutBox" class="mb-3" style="display:' + mut_display + '"><label class="fl">Keterangan Mutasi</label>'
    content += '<textarea name="keterangan_mutasi" class="fc" rows="4" placeholder="Project lama, project baru, jabatan lama, jabatan baru, dll...">' + (e.keterangan_mutasi or '') + '</textarea></div>'
    content += '<button type="submit" class="btn btn-primary"><i class="fas fa-save me-1"></i>Simpan</button><a href="/employees" class="btn btn-outline-secondary ms-2">Batal</a></form></div></div>'
    content += '<script>function toggleMut(v){document.getElementById("mutBox").style.display=v==="Mutasi"?"block":"none"}</script>'
    return render_template_string(base('Ubah Status', content, 'employees'))

@app.route('/employees/request_change/<eid>', methods=['GET', 'POST'])
@role_req('user')
def emp_request_change(eid):
    e = Employee.query.get_or_404(eid)
    if e.id != session.get('employee_id'):
        abort(403)
    if request.method == 'POST':
        fields = {}
        for f, label in EMP_FIELDS:
            v = request.form.get(f, '')
            old_v = str(getattr(e, f) or '')
            if str(v) != old_v and v:
                fields[f] = {'label': label, 'old': old_v, 'new': v}
        if fields:
            cr = ChangeRequest(employee_id=e.id, changed_fields=json.dumps(fields))
            db.session.add(cr)
            db.session.commit()
            log_act(session['user_id'], session['username'], 'REQUEST_CHANGE', 'Ajukan perubahan: ' + e.nama)
            flash('Pengajuan perubahan data berhasil dikirim!', 'success')
            return redirect(url_for('employees'))
        flash('Tidak ada perubahan data.', 'warning')
    return render_template_string(base('Ajukan Perubahan', emp_form(e, readonly=True, request_mode=True), 'employees'))

@app.route('/employees/approve_change/<cid>/<act>')
@role_req('root', 'superadmin', 'admin')
def approve_change(cid, act):
    cr = ChangeRequest.query.get_or_404(cid)
    if act == 'approve':
        e = cr.employee
        fields = json.loads(cr.changed_fields)
        for f, v in fields.items():
            val = v['new']
            if f in ('join_date_psg', 'tanggal_lahir', 'end_date_contract'):
                val = datetime.datetime.strptime(val, '%Y-%m-%d').date() if val else None
            elif f == 'jumlah_anak':
                val = int(val) if val else 0
            setattr(e, f, val)
        cr.status = 'approved'
        cr.approved_by = session['user_id']
        log_act(session['user_id'], session['username'], 'APPROVE_CHANGE', 'Approve: ' + e.nama)
        flash('Perubahan disetujui!', 'success')
    else:
        cr.status = 'rejected'
        flash('Perubahan ditolak.', 'warning')
    db.session.commit()
    return redirect(url_for('employees', subtab='pending'))

@app.route('/employees/import', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def emp_import():
    f = request.files.get('file')
    if not f:
        return jsonify({'ok': False, 'msg': 'No file'})
    subtab = request.form.get('subtab', 'aktif')
    subtab_status = {
        'aktif': 'Aktif', 'active': 'Aktif', 'kerja': 'Aktif', 'masuk': 'Aktif',
        'mutasi': 'Mutasi', 'mutation': 'Mutasi', 'pindah': 'Mutasi',
        'resign': 'Resign', 'keluar': 'Resign', 'berhenti': 'Resign', 'out': 'Resign'
    }
    status_map = {
        'aktif': 'Aktif', 'active': 'Aktif', 'kerja': 'Aktif', 'masuk': 'Aktif',
        'mutasi': 'Mutasi', 'mutation': 'Mutasi', 'pindah': 'Mutasi',
        'resign': 'Resign', 'keluar': 'Resign', 'berhenti': 'Resign', 'out': 'Resign'
    }
    indo_bulan = {
        'januari': 1, 'februari': 2, 'maret': 3, 'april': 4, 'mei': 5, 'juni': 6,
        'juli': 7, 'agustus': 8, 'september': 9, 'oktober': 10, 'november': 11, 'desember': 12,
        'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6,
        'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12
    }
    import re
    
    # Simpan info file untuk logging
    import_filename = f.filename or ''
    import_filesize = f.content_length or 0
    import_format = 'CSV' if f.filename.endswith('.csv') else ('XLSX' if f.filename.endswith('.xlsx') else 'UNKNOWN')
    
    try:
        if f.filename.endswith('.csv'):
            reader = csv.DictReader(io.StringIO(f.read().decode('utf-8')))
            rows = []
            for row in reader:
                rows.append({k.strip(): str(v or '') for k, v in row.items()})
            is_xlsx = False
        elif f.filename.endswith('.xlsx') and HAS_XLS:
            wb = openpyxl.load_workbook(f)
            ws = wb.active
            headers = [str(c.value or '').strip() for c in ws[1]]
            rows = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                rd = {}
                for i, v in enumerate(row):
                    if i < len(headers):
                        rd[headers[i]] = v
                rows.append(rd)
            is_xlsx = True
        else:
            return jsonify({'ok': False, 'msg': 'Format tidak didukung'})

        hdr_map = {}
        for f2, label in EMP_FIELDS:
            hdr_map[label.lower()] = f2
            hdr_map[label.lower().replace(' ', '_')] = f2
            hdr_map[f2] = f2
        hdr_map['status_karyawan'] = 'emp_status'
        hdr_map['tgl_resign'] = 'resign_date'
        hdr_map['tanggal_resign'] = 'resign_date'
        hdr_map['tanggal_resignasi'] = 'resign_date'

        date_fields = ('join_date_psg', 'tanggal_lahir', 'end_date_contract', 'resign_date')
        cnt = 0
        skip_dup = 0
        extracted_date = 0
        imported_niks = []  # <-- TAMBAH: track NIK yang berhasil diimport
        imported_names = []  # <-- TAMBAH: track nama yang berhasil diimport
        
        for r in rows:
            if Employee.query.count() >= max_emp():
                break
            if is_xlsx:
                r_norm = {k.strip().lower(): v for k, v in r.items()}
            else:
                r_norm = {k.strip().lower(): str(v or '') for k, v in r.items()}

            raw_nik = r_norm.get('nik')
            if raw_nik is None:
                raw_nik = ''
            if isinstance(raw_nik, float):
                if raw_nik == int(raw_nik):
                    nik_val = str(int(raw_nik))
                else:
                    nik_val = str(raw_nik)
            elif isinstance(raw_nik, int):
                nik_val = str(raw_nik)
            else:
                nik_val = str(raw_nik).strip()

            if nik_val:
                existing = Employee.query.filter_by(nik=nik_val).first()
                if existing:
                    skip_dup += 1
                    continue

            e = Employee()
            emp_name = None  # <-- TAMBAH: track nama untuk logging
            for f2, label in EMP_FIELDS:
                v = None
                for candidate in [label.lower(), label.lower().replace(' ', '_'), f2]:
                    if candidate in r_norm:
                        v = r_norm[candidate]
                        break
                if v is None:
                    continue
                if f2 in date_fields:
                    if isinstance(v, datetime.datetime):
                        v = v.date()
                    elif isinstance(v, datetime.date):
                        v = v
                    elif isinstance(v, (int, float)):
                        num = float(v)
                        if 30000 < num < 60000:
                            v = (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(num))).date()
                        else:
                            v = None
                    elif isinstance(v, str) and v.strip():
                        v = parse_date_flex(v)
                    else:
                        v = None
                elif f2 == 'jumlah_anak':
                    if isinstance(v, (int, float)):
                        v = int(v) if v == int(v) else 0
                    elif isinstance(v, str) and v.strip() and v.strip().isdigit():
                        v = int(v.strip())
                    else:
                        v = 0
                elif f2 == 'nama':
                    emp_name = str(v).strip() if v else None  # <-- TAMBAH
                setattr(e, f2, v)

            e.nik = nik_val if nik_val else None

            if not e.resign_date and e.emp_status == 'Resign':
                ket_val = e.ket
                if ket_val:
                    ket_str = str(ket_val).lower()
                    m = re.search(r'resign\s+(?:tanggal\s+)?(\d{1,2})\s+(\w+)\s+(\d{4})', ket_str)
                    if not m:
                        m = re.search(r'(\d{1,2})\s+(\w+)\s+(\d{4})', ket_str)
                    if m:
                        try:
                            d = int(m.group(1))
                            mo = indo_bulan.get(m.group(2).lower())
                            y = int(m.group(3))
                            if mo and 1 <= d <= 31 and 1900 <= y <= 2100:
                                e.resign_date = datetime.date(y, mo, d)
                                extracted_date += 1
                        except (ValueError, TypeError):
                            pass

            raw_st = r_norm.get('status_karyawan') or ''
            if isinstance(raw_st, str) and raw_st.strip():
                e.emp_status = status_map.get(raw_st.strip().lower(), None)
            if not e.emp_status:
                e.emp_status = subtab_status
            e.nama = e.nama or r_norm.get('nama') or 'Unknown'
            db.session.add(e)
            cnt += 1
            if nik_val:
                imported_niks.append(nik_val)  # <-- TAMBAH
            if emp_name:
                imported_names.append(emp_name)  # <-- TAMBAH
        
        db.session.commit()
        
        # === PERBAIKAN LOG: detail dari mana ke mana, siapa yang berubah ===
        log_io(
            uid=session['user_id'], uname=session['username'],
            action='IMPORT_EMPLOYEES',
            io_type='IMPORT',
            io_source='File {} ({})'.format(import_filename, import_format),
            io_target='Tabel Employee (status={})'.format(subtab),
            filename=import_filename,
            file_size=import_filesize,
            extra={
                'row_count': len(rows),
                'imported_count': cnt,
                'skip_dup_count': skip_dup,
                'extracted_resign_date': extracted_date,
                'imported_niks': imported_niks[:50],  # max 50 NIK untuk log
                'imported_names': imported_names[:50],  # max 50 nama untuk log
            }
        )
        
        msg = str(cnt) + ' data diimport ke ' + subtab
        if skip_dup > 0:
            msg += ' (' + str(skip_dup) + ' duplikat NIK dilewati)'
        if extracted_date > 0:
            msg += ' [' + str(extracted_date) + ' resign date diekstrak dari kolom KET]'
        return jsonify({'ok': True, 'msg': msg})
    except Exception as ex:
        db.session.rollback()
        # Log error juga
        log_act(session['user_id'], session['username'], 'IMPORT_EMPLOYEES_ERROR',
                 detail='Gagal import file {} ({}): {}'.format(import_filename, import_format, str(ex)))
        return jsonify({'ok': False, 'msg': str(ex)})

@app.route('/employees/export/<fmt>')
@role_req('root', 'superadmin', 'admin')
def emp_export(fmt):
    emps = Employee.query.all()
    cols = [l for _, l in EMP_FIELDS] + ['Ket Mutasi']
    total_count = len(emps)
    export_format = fmt.upper()
    
    if fmt == 'csv':
        si = io.StringIO()
        w = csv.DictWriter(si, fieldnames=cols)
        w.writeheader()
        for e in emps:
            row = {}
            for f2, l in EMP_FIELDS:
                if f2 in ('join_date_psg', 'tanggal_lahir', 'end_date_contract', 'resign_date'):
                    row[l] = fd(getattr(e, f2))
                else:
                    row[l] = str(getattr(e, f2) or '')
            row['Ket Mutasi'] = e.keterangan_mutasi or ''
            w.writerow(row)
        output = make_response(si.getvalue())
        output.headers['Content-Disposition'] = 'attachment; filename=karyawan.csv'
        output.headers['Content-type'] = 'text/csv'
        # === TAMBAH LOG ===
        log_io(
            uid=session['user_id'], uname=session['username'],
            action='EXPORT_EMPLOYEES',
            io_type='EXPORT',
            io_source='Tabel Employee ({} record)'.format(total_count),
            io_target='File CSV (karyawan.csv)',
            extra={'row_count': total_count, 'format': export_format}
        )
        return output
    elif fmt == 'xls' and HAS_XLS:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(cols)
        for e in emps:
            row = []
            for f2, l in EMP_FIELDS:
                if f2 in ('join_date_psg', 'tanggal_lahir', 'end_date_contract'):
                    row.append(fd(getattr(e, f2)))
                else:
                    row.append(str(getattr(e, f2) or ''))
            row.append(e.emp_status or '')
            row.append(e.keterangan_mutasi or '')
            ws.append(row)
        si = io.BytesIO()
        wb.save(si)
        si.seek(0)
        # === TAMBAH LOG ===
        log_io(
            uid=session['user_id'], uname=session['username'],
            action='EXPORT_EMPLOYEES',
            io_type='EXPORT',
            io_source='Tabel Employee ({} record)'.format(total_count),
            io_target='File XLSX (karyawan.xlsx)',
            extra={'row_count': total_count, 'format': export_format}
        )
        return send_file(si, as_attachment=True, download_name='karyawan.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    flash('Format tidak didukung', 'danger')
    return redirect(url_for('employees'))

@app.route('/employees/template')
@role_req('root', 'superadmin', 'admin')
def emp_template():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([l for _, l in EMP_FIELDS] + ['Status Karyawan', 'Ket Mutasi'])
    si = io.BytesIO()
    wb.save(si)
    si.seek(0)
    # === TAMBAH LOG ===
    log_io(
        uid=session['user_id'], uname=session['username'],
        action='DOWNLOAD_EMPLOYEE_TEMPLATE',
        io_type='DOWNLOAD',
        io_source='Template kosong ({} kolom)'.format(len(EMP_FIELDS) + 2),
        io_target='File XLSX (template_karyawan.xlsx)',
        extra={'format': 'XLSX', 'columns': [l for _, l in EMP_FIELDS] + ['Status Karyawan', 'Ket Mutasi']}
    )
    return send_file(si, as_attachment=True, download_name='template_karyawan.xlsx')

@app.route('/employees/batch_delete', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def emp_batch_delete():
    ids = request.json.get('ids', [])
    deleted_names = []
    deleted_photos = []
    for eid in ids:
        e = Employee.query.get(eid)
        if e:
            deleted_names.append({'id': eid, 'nama': e.nama, 'nik': e.nik or '', 'status': e.emp_status})
            if e.foto:
                deleted_photos.append(e.foto)
                del_file(e.foto)
            move_to_trash('Employee', e)    
            db.session.delete(e)
    try:
        db.session.commit()
        nama_list = ', '.join([n['nama'] for n in deleted_names[:30]]) + ('...' if len(deleted_names) > 30 else '')
        log_act_batch(session['user_id'], session['username'], 'BATCH_DELETE_EMPLOYEE',
                      'Hapus ' + str(len(deleted_names)) + ' karyawan dari Tabel Employee. Nama: ' + nama_list,
                      items=deleted_names)
        if deleted_photos:
            log_io(
                uid=session['user_id'], uname=session['username'],
                action='DELETE_EMPLOYEE_PHOTOS',
                io_type='UPLOAD_DELETE',
                io_source='Tabel Employee ({} record dihapus)'.format(len(deleted_names)),
                io_target='Folder uploads/photos/ ({} file foto dihapus)'.format(len(deleted_photos)),
                extra={'deleted_photos': deleted_photos}
            )
        return jsonify({'ok': True})
    except Exception:
        return jsonify({'ok': False, 'msg': 'Gagal menghapus'})

@app.route('/employees/view/<eid>')
def emp_view(eid):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    current_user = User.query.get(session['user_id'])
    e = Employee.query.get_or_404(eid)
    
    # === LOGIKA AKSES ===
    is_own_profile = (current_user.employee_id == e.id)
    has_perm = user_menu_allowed('employees', current_user, 'view')
    
    if not is_own_profile and not has_perm:
        flash('Anda tidak memiliki akses untuk melihat data karyawan lain.', 'danger')
        return redirect(url_for('dashboard'))
    
    if current_user.role == 'user' and not is_own_profile:
         flash('Anda hanya boleh melihat data diri sendiri.', 'warning')
         return redirect(url_for('dashboard'))

    # Cek tombol edit
    can_edit = user_menu_allowed('employees', current_user, 'edit')

    foto = foto_url(e.foto, e.updated_at, e.nama)
    
    # Helper format
    def fmt_val(val):
        return str(val) if val else '-'
    
    def fmt_date(val):
        return fd(val) if val else '-'
    
    # Badge Status
    st_map = {'Aktif': 'badge-s', 'Mutasi': 'badge-w', 'Resign': 'badge-d'}
    st_badge = st_map.get(e.emp_status, 'badge-g')
    
    # === 1. PROFILE HEADER ===
    header = f'''
    <div class="cd mb-4" style="border:none;overflow:hidden">
        <div style="background:linear-gradient(135deg, #0984E3 0%, #00CEC9 100%); padding: 30px 30px 70px 30px; position: relative;">
            <div style="position:absolute; top:20px; right:20px; opacity:0.2;">
                <i class="fas fa-user-tie" style="font-size:120px; color:#fff"></i>
            </div>
        </div>
        <div class="cb" style="margin-top:-60px; position:relative; z-index:10; background:transparent; border:none;">
            <div style="display:flex; flex-wrap:wrap; gap:25px; align-items:flex-end;">
                <div style="flex-shrink:0;">
                    <img src="{foto}" onerror="this.src='https://picsum.photos/seed/default/200/200.jpg'" 
                         style="width:160px; height:160px; border-radius:15px; border:5px solid #fff; box-shadow:0 10px 30px rgba(0,0,0,0.15); object-fit:cover; background:#fff;">
                </div>
                <div style="flex-grow:1; padding-bottom:10px;">
                    <div class="d-flex align-items:center gap-2 mb-2">
                        <span class="badge {st_badge}" style="font-size:12px; padding:6px 12px; box-shadow:0 2px 5px rgba(0,0,0,0.1)">{e.emp_status}</span>
                        <span style="font-size:12px; color:var(--g5)"><i class="fas fa-id-badge me-1"></i>{fmt_val(e.jenis_karyawan)}</span>
                    </div>
                    <h2 style="font-weight:800; margin:0; font-size:26px; color:var(--dk)">{fmt_val(e.nama)}</h2>
                    <p style="font-size:16px; color:var(--g7); margin:5px 0 0;">
                        <i class="fas fa-briefcase me-2" style="color:var(--p)"></i>{fmt_val(e.jabatan)}
                        <span style="margin:0 10px; color:var(--g3)">|</span>
                        <i class="fas fa-building me-2" style="color:var(--p)"></i>{fmt_val(e.project)}
                    </p>
                </div>
                <div style="margin-left:auto; margin-bottom:10px;">
                    <a href="/employees" class="btn btn-light btn-sm me-2"><i class="fas fa-arrow-left me-1"></i>Kembali</a>
                    {'<a href="/employees/edit/' + str(e.id) + '" class="btn btn-primary btn-sm"><i class="fas fa-edit me-1"></i>Edit Data</a>' if can_edit else ''}
                </div>
            </div>
        </div>
    </div>
    '''

    # === HELPER FUNCTIONS ===
    def section_card(title, icon, color, content):
        return f'''
        <div class="cd h-100">
            <div class="ch" style="border-left:4px solid {color}">
                <i class="fas {icon} me-2" style="color:{color}"></i>{title}
            </div>
            <div class="cb">
                <div style="display:grid; gap:12px;">
                    {content}
                </div>
            </div>
        </div>
        '''

    def info_row(label, value, icon=''):
        return f'''
        <div style="display:flex; align-items:flex-start; gap:12px;">
            <div style="width:28px; color:var(--g5); text-align:center;"><i class="fas {icon}" style="font-size:12px"></i></div>
            <div style="flex:1;">
                <div style="font-size:11px; color:var(--g5); text-transform:uppercase; letter-spacing:.5px;">{label}</div>
                <div style="font-size:14px; font-weight:600; color:var(--dk); margin-top:2px;">{value}</div>
            </div>
        </div>
        '''

    # === 2. BUILDING CARDS ===
    
    # Card 1: Kepegawaian
    c1 = info_row('NIK / No. Masuk', f"{fmt_val(e.nik)} / {fmt_val(e.no_masuk)}", 'fa-id-card')
    c1 += info_row('Departemen', fmt_val(e.departement), 'fa-sitemap')
    c1 += info_row('Level Karyawan', fmt_val(e.level_karyawan), 'fa-layer-group') # <--- TAMBAHKAN BARIS INI
    c1 += info_row('Tanggal Masuk', fmt_date(e.join_date_psg), 'fa-calendar-check')
    c1 += info_row('Masa Kerja', fmt_val(e.masa_kerja), 'fa-clock')
    c1 += info_row('Akhir Kontrak', fmt_date(e.end_date_contract), 'fa-calendar-times')
    card_emp = section_card('Data Kepegawaian', 'fa-user-tie', '#0984E3', c1)

    # Card 2: Pribadi
    c2 = info_row('Tempat, Tgl Lahir', f"{fmt_val(e.tempat_lahir)}, {fmt_date(e.tanggal_lahir)}", 'fa-birthday-cake')
    c2 += info_row('Jenis Kelamin / Agama', f"{fmt_val(e.gender)} / {fmt_val(e.agama)}", 'fa-venus-mars')
    c2 += info_row('Status Pernikahan', f"{fmt_val(e.status_nikah)} ({fmt_val(e.jumlah_anak)} Anak)", 'fa-ring')
    c2 += info_row('Pendidikan Terakhir', fmt_val(e.pendidikan_terakhir), 'fa-graduation-cap')
    c2 += info_row('NIK Hyundai', fmt_val(e.nik_hyundai), 'fa-car')
    card_pribadi = section_card('Data Pribadi', 'fa-user', '#00B894', c2)

    # Card 3: Kontak
    c3 = info_row('No. HP', fmt_val(e.no_hp), 'fa-mobile-alt')
    c3 += info_row('Email Pribadi', fmt_val(e.email_pribadi), 'fa-envelope')
    c3 += info_row('Emergency Contact', f"{fmt_val(e.nama_emergency)} ({fmt_val(e.emergency_contact)})", 'fa-phone-volume')
    c3 += info_row('Alamat Domisili', fmt_val(e.alamat_domisili), 'fa-home')
    c3 += info_row('Alamat KTP', fmt_val(e.alamat_ktp), 'fa-map-marked-alt')
    card_kontak = section_card('Kontak & Alamat', 'fa-address-book', '#E17055', c3)

    # Card 4: Dokumen & Keuangan
    c4 = info_row('No. KTP', fmt_val(e.no_ktp), 'fa-address-card')
    c4 += info_row('No. KK', fmt_val(e.no_kk), 'fa-users')
    c4 += info_row('NPWP', fmt_val(e.npwp), 'fa-file-invoice-dollar')
    c4 += info_row('No. Rekening', fmt_val(e.no_rek), 'fa-university')
    c4 += info_row('BPJS Kesehatan / TK', f"{fmt_val(e.no_bpjs_kes)} / {fmt_val(e.no_bpjs_tk)}", 'fa-hospital')
    card_dokumen = section_card('Dokumen & Keuangan', 'fa-folder-open', '#6C5CE7', c4)

    # Card 5: Kontrak (Jika ada)
    card_kontrak = ''
    if e.status_pkwt or e.kontrak_lama or e.kontrak_baru:
        c5 = info_row('Kontrak Lama', fmt_val(e.kontrak_lama), 'fa-file-contract')
        c5 += info_row('Kontrak Baru', fmt_val(e.kontrak_baru), 'fa-file-signature')
        c5 += info_row('Status PKWT', fmt_val(e.status_pkwt), 'fa-stamp')
        c5 += info_row('Periode PKWT', fmt_val(e.periode_pkwt), 'fa-calendar-alt')
        card_kontrak = section_card('Kontrak & PKWT', 'fa-file-alt', '#FDCB6E', c5)

    # Card 6: Status (Jika Resign/Mutasi)
    card_status = ''
    if e.emp_status == 'Mutasi' or e.emp_status == 'Resign':
        c6 = info_row('Tanggal Resign/Mutasi', fmt_date(e.resign_date), 'fa-calendar-day')
        keterangan = e.keterangan_mutasi if e.emp_status == 'Mutasi' else e.ket
        c6 += info_row('Keterangan', fmt_val(keterangan), 'fa-comment-dots')
        card_status = section_card(f'Keterangan {e.emp_status}', 'fa-info-circle', '#d63031', c6)

    # === 3. ASSET YANG DIBAWA (DARI ASSETHOLDER) ===
    holders = AssetHolder.query.filter(
        db.or_(AssetHolder.employee_id == eid, AssetHolder.nama_karyawan == e.nama)
    ).all()
    
    asset_content = ''
    if holders:
        asset_content += '<div class="cd mt-4"><div class="ch" style="background:var(--g1)"><span><i class="fas fa-boxes me-2" style="color:var(--p)"></i>Aset yang Dibawa</span></div><div class="cb" style="padding:0">'
        asset_content += '<table class="tbl" style="margin-bottom:0"><thead><tr><th style="width:40px">No</th><th>Jenis Aset</th><th>Merk / Type</th><th>Serial Number</th><th style="width:80px">Foto</th></tr></thead><tbody>'
        
        no = 1
        for h in holders:
            # Daftar field aset
            asset_items = [
                ('Smartphone', h.merk_type_smartphone, h.sn_smartphone, h.foto_smartphone),
                ('PC / Laptop', h.type_pc_laptop, h.sn_pc_laptop, h.foto_pc_laptop),
                ('Charger PC/Laptop', '', h.sn_charger_pc_laptop, h.foto_charger_pc_laptop),
                ('Headset', h.type_headset, h.sn_headset, h.foto_headset),
                ('Mouse', h.type_mouse, h.sn_mouse, h.foto_mouse),
                ('Converter LAN', h.type_converter_lan, h.sn_converter_lan, h.foto_converter_lan),
                ('HDD Eksternal', h.type_eksternal, h.sn_hdd_eksternal, h.foto_hdd_eksternal),
            ]
            
            for label, merk, sn, foto in asset_items:
                if merk or sn:
                    img_thumb = ''
                    if foto:
                        img_thumb = '<a href="/uploads/' + foto + '" target="_blank"><img src="/uploads/' + foto + '" style="width:40px;height:40px;object-fit:cover;border-radius:6px;border:1px solid var(--g3)" onerror="this.style.display=\'none\'"></a>'
                    else:
                        img_thumb = '<span style="color:var(--g5);font-size:10px">-</span>'
                    
                    asset_content += f'<tr><td class="text-center">{str(no)}</td><td>{label}</td><td>{merk or "-"}</td><td style="font-family:monospace;font-size:11px">{sn or "-"}</td><td class="text-center">{img_thumb}</td></tr>'
                    no += 1
        
        asset_content += '</tbody></table></div></div>'
    else:
        asset_content += '''
        <div class="cd mt-4">
            <div class="ch" style="background:var(--g1)"><span><i class="fas fa-boxes me-2" style="color:var(--p)"></i>Aset yang Dibawa</span></div>
            <div class="cb text-center py-5">
                <i class="fas fa-inbox" style="font-size:40px; color:var(--g3); margin-bottom:10px; display:block"></i>
                <span style="color:var(--g5); font-size:13px">Karyawan ini tidak tercatat memegang aset.</span>
            </div>
        </div>
        '''

    # === SUSUN LAYOUT AKHIR ===
    content = header
    content += '<div class="row g-4">' 
    
    content += '<div class="col-lg-12">'
    content += '<div class="row g-4">'
    content += f'<div class="col-md-6">{card_emp}</div>'
    content += f'<div class="col-md-6">{card_pribadi}</div>'
    content += f'<div class="col-md-6">{card_kontak}</div>'
    content += f'<div class="col-md-6">{card_dokumen}</div>'
    
    if card_kontrak:
        content += f'<div class="col-md-6">{card_kontrak}</div>'
    if card_status:
        content += f'<div class="col-md-6">{card_status}</div>'
        
    content += '</div></div>' 
    content += '</div>' 
    
    # Tambahkan Asset Content di sini
    content += asset_content
    
    return render_template_string(base('Detail Karyawan', content, 'employees'))


@app.route('/employees/bulk_photo/upload', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def bulk_photo_upload():
    files = request.files.getlist('photos')
    if not files:
        return jsonify({'ok': False, 'msg': 'Tidak ada file yang dipilih'})

    foto_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'nama_foto')
    if not os.path.exists(foto_dir):
        os.makedirs(foto_dir, exist_ok=True)

    uploaded = 0
    skipped = 0
    uploaded_files = []  # <-- TAMBAH: track files untuk log
    
    for f in files:
        if not f or not f.filename:
            continue
        ext = os.path.splitext(f.filename)[1].lower()
        if ext not in ('.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp'):
            skipped += 1
            continue
        safe_name = secure_filename(f.filename)
        if not safe_name:
            skipped += 1
            continue
        dest = os.path.join(foto_dir, safe_name)
        f.save(dest)
        uploaded += 1
        uploaded_files.append({  # <-- TAMBAH
            'filename': safe_name,
            'size': f.content_length or 0
        })

    _foto_name_cache.clear()

    log_io(
        uid=session['user_id'], uname=session['username'],
        action='BULK_PHOTO_UPLOAD',
        io_type='UPLOAD',
        io_source='Browser ({} file dipilih)'.format(len(files)),
        io_target='Folder uploads/nama_foto/ ({} file tersimpan)'.format(uploaded),
        extra={
            'uploaded_count': uploaded,
            'skipped_count': skipped,
            'skipped_reason': 'Format tidak didukung',
            'files': uploaded_files[:30]  # max 30 file untuk log
        }
    )
    
    msg = str(uploaded) + ' foto berhasil diupload'
    if skipped > 0:
        msg += ' (' + str(skipped) + ' file dilewati - format tidak didukung)'
    return jsonify({'ok': True, 'msg': msg})


@app.route('/employees/bulk_photo/save', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def bulk_photo_save():
    data = request.json
    emp_id = data.get('emp_id')
    filename = data.get('filename', '')

    if not emp_id or not filename:
        return jsonify({'ok': False, 'msg': 'Data tidak lengkap'})

    emp = Employee.query.get(int(emp_id))
    if not emp:
        return jsonify({'ok': False, 'msg': 'Karyawan tidak ditemukan'})

    # Path relatif untuk disimpan di DB
    rel_path = 'nama_foto/' + secure_filename(filename)

    # Hapus foto lama jika ada dan beda dengan yang baru
    if emp.foto and emp.foto != rel_path:
        del_file(emp.foto)

    emp.foto = rel_path
    emp.updated_at = datetime.datetime.utcnow()

    try:
        db.session.commit()
        log_io(
            uid=session['user_id'], uname=session['username'],
            action='SAVE_PHOTO_TO_EMPLOYEE',
            io_type='UPLOAD_LINK',
            io_source='Folder uploads/nama_foto/ (file: {})'.format(filename),
            io_target='Tabel Employee, field foto (karyawan: {}, NIK: {})'.format(emp.nama, emp.nik or '-'),
            filename=filename,
            extra={'employee_id': emp.id, 'employee_name': emp.nama, 'employee_nik': emp.nik or ''}
        )
        return jsonify({'ok': True, 'msg': 'Foto berhasil disimpan ke data ' + emp.nama + '!'})
    except Exception as ex:
        db.session.rollback()
        return jsonify({'ok': False, 'msg': 'Gagal: ' + str(ex)})


@app.route('/employees/bulk_photo/save_all', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def bulk_photo_save_all():
    foto_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'nama_foto')
    if not os.path.exists(foto_dir):
        return jsonify({'ok': False, 'msg': 'Folder foto tidak ditemukan'})

    saved = 0
    skipped = 0
    errors = 0

    for f in os.listdir(foto_dir):
        if not f.lower().endswith(('.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp')):
            continue

        name_only = os.path.splitext(f)[0].strip()
        best_emp = None
        best_ratio = 0

        for e in Employee.query.all():
            ratio = difflib.SequenceMatcher(None, name_only.upper(), (e.nama or '').upper()).ratio()
            if ratio >= 0.85 and ratio > best_ratio:
                best_ratio = ratio
                best_emp = e

        if best_emp:
            rel_path = 'nama_foto/' + f
            # Hapus foto lama jika beda
            if best_emp.foto and best_emp.foto != rel_path:
                del_file(best_emp.foto)
            best_emp.foto = rel_path
            best_emp.updated_at = datetime.datetime.utcnow()
            saved += 1
        else:
            skipped += 1

    try:
        db.session.commit()
        _foto_name_cache.clear()
        log_act(session['user_id'], session['username'], 'BULK_PHOTO_SAVE', 'Simpan ' + str(saved) + ' foto ke data karyawan')
        msg = str(saved) + ' foto berhasil disimpan ke data karyawan.'
        if skipped > 0:
            msg += ' ' + str(skipped) + ' foto dilewati (tidak ada kecocokan >=85%).'
        if errors > 0:
            msg += ' ' + str(errors) + ' gagal.'
        return jsonify({'ok': True, 'msg': msg})
    except Exception as ex:
        db.session.rollback()
        return jsonify({'ok': False, 'msg': 'Gagal: ' + str(ex)})


@app.route('/employees/bulk_photo/delete', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def bulk_photo_delete():
    data = request.json
    filename = data.get('filename', '')

    if not filename:
        return jsonify({'ok': False, 'msg': 'Filename kosong'})

    safe_name = secure_filename(filename)
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], 'nama_foto', safe_name)

    if not os.path.exists(file_path):
        return jsonify({'ok': False, 'msg': 'File tidak ditemukan'})

    try:
        os.remove(file_path)
        # Jika ada karyawan yang fotonya mengarah ke file ini, kosongkan
        rel_path = 'nama_foto/' + safe_name
        emps = Employee.query.filter(Employee.foto == rel_path).all()
        for e in emps:
            e.foto = None
            e.updated_at = datetime.datetime.utcnow()

        db.session.commit()
        _foto_name_cache.clear()
        log_act(session['user_id'], session['username'], 'DELETE_PHOTO', 'Hapus foto: ' + filename)
        return jsonify({'ok': True, 'msg': 'Foto berhasil dihapus!'})
    except Exception as ex:
        return jsonify({'ok': False, 'msg': 'Gagal menghapus: ' + str(ex)})


@app.route('/employees/bulk_photo/delete_unmatched', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def bulk_photo_delete_unmatched():
    foto_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'nama_foto')
    if not os.path.exists(foto_dir):
        return jsonify({'ok': False, 'msg': 'Folder tidak ditemukan'})

    deleted = 0
    kept = 0

    for f in os.listdir(foto_dir):
        if not f.lower().endswith(('.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp')):
            continue

        name_only = os.path.splitext(f)[0].strip()
        best_ratio = 0

        for e in Employee.query.all():
            ratio = difflib.SequenceMatcher(None, name_only.upper(), (e.nama or '').upper()).ratio()
            if ratio > best_ratio:
                best_ratio = ratio

        if best_ratio < 0.5:
            file_path = os.path.join(foto_dir, f)
            try:
                os.remove(file_path)
                deleted += 1
            except Exception:
                pass
        else:
            kept += 1

    _foto_name_cache.clear()
    log_act(session['user_id'], session['username'], 'DELETE_UNMATCHED_PHOTOS', 'Hapus ' + str(deleted) + ' foto tidak cocok')
    msg = str(deleted) + ' foto tidak cocok berhasil dihapus.'
    if kept > 0:
        msg += ' ' + str(kept) + ' foto dipertahankan (cocok >=50%).'
    return jsonify({'ok': True, 'msg': msg})


@app.route('/employees/bulk_photo/preview/<filename>')
@role_req('root', 'superadmin', 'admin')
def bulk_photo_preview(filename):
    """Preview foto dalam ukuran besar via modal."""
    safe_name = secure_filename(filename)
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], 'nama_foto', safe_name)
    if not os.path.exists(file_path):
        abort(404)
    return send_file(file_path)

# ====================== EMPLOYEE FORM HELPER ======================
def emp_form(e=None, readonly=False, request_mode=False):
    vals = {}
    if e:
        for f2, _ in EMP_FIELDS:
            v = getattr(e, f2)
            if f2 in ('join_date_psg', 'tanggal_lahir', 'end_date_contract', 'resign_date'):
                vals[f2] = fd(v)
            elif f2 == 'jumlah_anak':
                vals[f2] = str(int(v)) if v else '0'
            else:
                vals[f2] = str(v or '')
        vals['emp_status'] = e.emp_status or 'Aktif'
        vals['keterangan_mutasi'] = e.keterangan_mutasi or ''
    else:
        for f2, _ in EMP_FIELDS:
            vals[f2] = ''
        vals['emp_status'] = 'Aktif'

    ro = 'readonly' if readonly else ''
    dis = 'disabled' if readonly else ''
    
    # Helper untuk dropdown standar (menggunakan OptionList / Settings)
    def dd(cat, name, cur_val, placeholder='Pilih'):
        opts = OptionList.query.filter_by(category=cat).order_by(OptionList.value).all()
        html = '<div class="col-md-4"><label class="fl">' + placeholder + '</label><div class="input-group">'
        html += '<select name="' + name + '" class="fs" ' + dis + ' id="sel_' + name + '">'
        html += '<option value="">- ' + placeholder + ' -</option>'
        for o in opts:
            sel = 'selected' if cur_val == o.value else ''
            html += '<option value="' + hesc(o.value) + '" ' + sel + '>' + hesc(o.value) + '</option>'
        html += '</select>'
        if not readonly:
            html += '<button type="button" class="btn btn-outline-primary" onclick="showAddOpt(\'' + cat + '\',\'' + name + '\',\'' + placeholder + '\')"><i class="fas fa-plus"></i></button>'
        html += '</div></div>'
        return html

    # Helper baru untuk Dropdown Otomatis dari Data Karyawan (Project, Dept, Jabatan)
    # Menggunakan <datalist> agar bisa pilih dari daftar DAN ketik manual
    def dd_auto(field_name, label, cur_val):
        # Query distinct values dari tabel Employee
        if field_name == 'project':
            rows = db.session.query(Employee.project).distinct().order_by(Employee.project).all()
        elif field_name == 'departement':
            rows = db.session.query(Employee.departement).distinct().order_by(Employee.departement).all()
        elif field_name == 'jabatan':
            rows = db.session.query(Employee.jabatan).distinct().order_by(Employee.jabatan).all()
        else:
            rows = []
        
        # Bersihkan data kosong
        options = [str(r[0]).strip() for r in rows if r[0] and str(r[0]).strip()]
        
        html = '<div class="col-md-4"><label class="fl">' + label + '</label>'
        # Input text dengan datalist
        html += '<input type="text" name="' + field_name + '" list="list_' + field_name + '" class="fc" value="' + hesc(cur_val) + '" placeholder="Pilih atau ketik manual..." ' + ro + '>'
        # Datalist berisi opsi otomatis
        html += '<datalist id="list_' + field_name + '">'
        for opt in options:
            html += '<option value="' + hesc(opt) + '">'
        html += '</datalist>'
        html += '</div>'
        return html

    # Definisi grup field
    groups = [
        ('Data Umum', [
            ('no_masuk', 'NO MASUK', 'text_ro'), 
            ('nik', 'NIK', 'text_ro'), 
            ('nik_hyundai', 'NIK HYUNDAI', 'text'),
            ('nama', 'NAMA', 'text'),
            ('wilayah', 'WILAYAH', 'text'),
            # Field berikut akan ditangani khusus di loop
            ('project', 'PROJECT', 'autocomplete'),
            ('departement', 'DEPARTEMENT', 'autocomplete'),
            ('jabatan', 'JABATAN', 'autocomplete'),
            ('join_date_psg', 'JOIN DATE PSG', 'date'), 
            ('masa_kerja', 'MASA KERJA', 'text')
        ]),
        ('Status & Jenis', [
            ('rekrut_baru', 'REKRUT BARU', 'text'),
            ('jenis_karyawan', 'JENIS KARYAWAN', 'select:Struktural,Non Struktural'),
            ('gender', 'GENDER', 'select:L,P'),
            ('emp_status', 'STATUS KARYAWAN', 'select:Aktif,Mutasi,Resign'),
            ('resign_date', 'RESIGN DATE', 'date')
        ]),
        ('Pribadi', [
            ('pendidikan_terakhir', 'PENDIDIKAN TERAKHIR', 'dropdown:pendidikan'),
            ('status_tk', 'STATUS TK', 'select:TK,K,K2,K3'),
            ('status_nikah', 'STATUS NIKAH', 'select:Menikah,Belum Menikah,Cerai'),
            ('jumlah_anak', 'JUMLAH ANAK', 'number'),
            ('email_pribadi', 'EMAIL PRIBADI', 'email'),
            ('tempat_lahir', 'TEMPAT LAHIR', 'text'),
            ('tanggal_lahir', 'TANGGAL LAHIR', 'date'),
            ('agama', 'AGAMA', 'dropdown:agama'),
            ('gol_darah', 'GOL. DARAH', 'dropdown:gol_darah')
        ]),
        ('Approval', [
            # Menggunakan dropdown standar (dari Settings/OptionList)
            ('level_karyawan', 'LEVEL KARYAWAN', 'dropdown:level_karyawan'),
        ]),
        ('Dokumen', [
            ('npwp', 'NPWP', 'text'), ('no_ktp', 'NO. KTP', 'text'), ('no_kk', 'NO. KK', 'text'),
            ('nama_ibu', 'NAMA IBU KANDUNG', 'text'),
            ('no_bpjs_tk', 'NO. BPJS TK', 'text'), ('no_bpjs_kes', 'NO. BPJS KESEHATAN', 'text')
        ]),
        ('Alamat & Kontak', [
            ('alamat_ktp', 'ALAMAT KTP', 'textarea'), ('alamat_domisili', 'ALAMAT DOMISILI', 'textarea'),
            ('no_hp', 'NO. HP', 'text'), ('emergency_contact', 'EMERGENCY CONTACT', 'text'),
            ('nama_emergency', 'NAMA EMERGENCY', 'text'), ('no_rek', 'NO. REK', 'text')
        ]),
        ('Kontrak', [
            ('kontrak_lama', 'KONTRAK LAMA', 'text'), ('kontrak_baru', 'KONTRAK BARU', 'text'),
            ('status_pkwt', 'STATUS PKWT', 'text'), ('end_date_contract', 'END DATE CONTRACT', 'date'),
            ('periode_pkwt', 'PERIODE PKWT', 'text'), ('ket', 'KET', 'textarea')
        ]),
    ]
    
    html = '<form method="POST" enctype="multipart/form-data" class="fi">'
    
    for gname, fields in groups:
        html += '<div class="cd"><div class="ch"><span><i class="fas fa-folder-open me-2"></i>' + gname + '</span></div><div class="cb"><div class="row g-3">'
        for f2, l, t in fields:
            v = vals.get(f2, '')
            
            # Logika render berdasarkan tipe
            if t == 'text_ro':
                ro_attr = 'readonly style="background:#f0f0f0;cursor:not-allowed" '
                html += '<div class="col-md-4"><label class="fl">' + l + '</label><input type="text" name="' + f2 + '" class="fc" value="' + hesc(v) + '" ' + ro_attr + '></div>'
            
            elif t == 'autocomplete':
                # Gunakan helper dd_auto untuk Project, Dept, Jabatan
                html += dd_auto(f2, l, v)

            elif t.startswith('dropdown:'):
                cat = t.split(':')[1]
                html += dd(cat, f2, v, l)
            
            elif t.startswith('select:'):
                opts = t.split(':')[1].split(',')
                html += '<div class="col-md-4"><label class="fl">' + l + '</label><select name="' + f2 + '" class="fs" ' + dis + '>'
                for o in opts:
                    sel = 'selected' if v == o else ''
                    html += '<option value="' + hesc(o) + '" ' + sel + '>' + hesc(o) + '</option>'
                html += '</select></div>'
            
            else:
                inp_type = t
                html += '<div class="col-md-4"><label class="fl">' + l + '</label><input type="' + inp_type + '" name="' + f2 + '" class="fc" value="' + hesc(v) + '" ' + ro + '></div>'
        
        html += '</div></div></div>'

    # Bagian Keterangan Mutasi & Foto (tidak berubah)
    mut_display = 'block' if vals.get('emp_status') == 'Mutasi' else 'none'
    resign_display = 'block' if vals.get('emp_status') == 'Resign' else 'none'
    html += '<div class="cd"><div class="ch"><span><i class="fas fa-exchange-alt me-2"></i>Keterangan Mutasi</span></div><div class="cb">'
    html += '<div class="mb-3" id="mutBox" style="display:' + mut_display + '">'
    html += '<label class="fl">Detail Mutasi (Project, Jabatan, dll)</label>'
    html += '<textarea name="keterangan_mutasi" class="fc" rows="4" ' + ro + ' placeholder="Contoh: Mutasi dari Project A ke Project B...">' + hesc(vals.get('keterangan_mutasi', '')) + '</textarea></div>'
    html += '<div class="mb-3" id="resignBox" style="display:' + resign_display + '"><label class="fl">Tanggal Resign</label>'
    html += '<input type="date" name="resign_date" class="fc" value="' + vals.get('resign_date', '') + '" ' + ro + '></div>'
    html += '<div class="mb-3"><label class="fl">Foto Karyawan</label><input type="file" name="foto" class="fc" accept="image/*" ' + dis + '>'
    if e and e.foto:
        img_src = foto_url(e.foto, e.updated_at, e.nama)
        html += '<img src="' + img_src + '" class="mt-2 rounded" style="width:80px;height:80px;object-fit:cover" ' + ONERR_HIDE + '>'
    html += '</div></div></div>'
    
    if not readonly:
        html += '<div class="text-end"><button type="submit" class="btn btn-primary"><i class="fas fa-save me-1"></i>Simpan</button><a href="/employees" class="btn btn-outline-secondary ms-2">Batal</a></div>'
    elif request_mode:
        html += '<div class="text-end"><button type="submit" class="btn btn-warning"><i class="fas fa-paper-plane me-1"></i>Ajukan Perubahan</button><a href="/employees" class="btn btn-outline-secondary ms-2">Batal</a></div>'
    else:
        html += '<div class="text-end"><a href="/employees" class="btn btn-outline-secondary">Kembali</a></div>'
    html += '</form>'
    
    # Script JS (tidak berubah)
    if not readonly:
        html += '''<script>
        var es=document.querySelector("select[name=emp_status]");if(es)es.addEventListener("change",function(){document.getElementById("mutBox").style.display=this.value==="Mutasi"?"block":"none";document.getElementById("resignBox").style.display=this.value==="Resign"?"block":"none";if(this.value==="Resign"&&!document.querySelector("input[name=resign_date]").value){document.querySelector("input[name=resign_date]").value=new Date().toISOString().split("T")[0]}});
        function calcNIK(){
            var jd=document.querySelector("input[name=join_date_psg]").value;
            var nm=document.getElementById("no_masuk").value;
            if(!jd||!nm){document.getElementById("nik").value="";return;}
            var p=jd.split("-");
            var y=p[0].slice(-2);
            var m=("0"+p[1]).slice(-2);
            document.getElementById("nik").value=y+m+nm;
        }
        document.querySelector("input[name=join_date_psg]").addEventListener("change",calcNIK);
        fetch("/api/next_no_masuk").then(function(r){return r.json()}).then(function(d){
            document.getElementById("no_masuk").value=d.no_masuk;calcNIK();
        });
        function showAddOpt(cat,sid,pl){var v=prompt("Tambah "+pl+":");if(!v)return;fetch("/api/add_option",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({category:cat,value:v})}).then(function(r){return r.json()}).then(function(d){if(d.ok){var s=document.getElementById(sid);var o=document.createElement("option");o.value=v;o.textContent=v;s.appendChild(o);s.value=v}else{alert(d.msg)}})}
        </script>'''
    else:
        html += '''<script>
        document.getElementById("no_masuk").readOnly=true;
        document.getElementById("nik").readOnly=true;
        </script>'''
    return html

# ====================== APPLICATIONS (LAMARAN) ======================
APP_FIELDS = [
    ('email', 'Email'), ('nama_lengkap', 'Nama Lengkap'), ('tempat_lahir', 'Tempat Lahir'),
    ('tanggal_lahir', 'Tanggal Lahir'), ('jenis_kelamin', 'Jenis Kelamin'), ('alamat', 'Alamat Lengkap'),
    ('kabupaten', 'Kabupaten/Kota'), ('provinsi', 'Provinsi'), ('pendidikan', 'Pendidikan Terakhir'),
    ('prodi', 'Fakultas/Prodi'), ('no_telepon', 'No Telepon'), ('pekerjaan', 'Pekerjaan yang Dilamar'),
]
APP_DOC_FIELDS = [
    ('cv', 'CV'), ('ijazah', 'Ijazah Terakhir'), ('foto', 'Foto Terbaru'), ('ktp', 'KTP'),
    ('kk', 'Kartu Keluarga'), ('skck', 'SKCK'), ('ijazah_file', 'Ijazah'), ('transkip', 'Transkip Nilai'),
    ('file_pendukung', 'File Pendukung'),
]

@app.route('/applications')
@role_req('root', 'superadmin', 'admin')
def applications():
    apps = Application.query.order_by(Application.created_at.desc()).all()
    domain = get_set('domain', '')
    if not domain:
        domain = request.host_url
    if not domain.endswith('/'):
        domain += '/'
    apply_url = domain + 'apply'

    act_btns = '<div class="d-flex gap-1 flex-wrap">'
    act_btns += '<button class="btn btn-accent btn-sm" data-bs-toggle="modal" data-bs-target="#linkModal"><i class="fas fa-link me-1"></i>Link Pendaftaran</button>'
    act_btns += '<button class="btn btn-outline-success btn-sm" onclick="document.getElementById(\'impApp\').click()"><i class="fas fa-file-import me-1"></i>Import</button>'
    act_btns += '<a href="/applications/export/csv" class="btn btn-outline-primary btn-sm"><i class="fas fa-file-csv me-1"></i>CSV</a>'
    act_btns += '<a href="/applications/export/xls" class="btn btn-outline-primary btn-sm"><i class="fas fa-file-excel me-1"></i>XLS</a>'
    act_btns += '<a href="/applications/template" class="btn btn-outline-secondary btn-sm"><i class="fas fa-download me-1"></i>Template</a>'
    act_btns += '<button class="btn btn-outline-danger btn-sm" onclick="batchDelApp()"><i class="fas fa-trash me-1"></i>Hapus</button>'
    act_btns += '</div><input type="file" id="impApp" accept=".csv,.xlsx" style="display:none" onchange="impAppFile(this)">'

    # Modal link pendaftaran
    link_modal = '''<div class="modal fade" id="linkModal" tabindex="-1"><div class="modal-dialog"><div class="modal-content mo"><div class="modal-header mh"><h6 class="modal-title"><i class="fas fa-link me-2"></i>Link Pendaftaran Pelamar</h6><button type="button" class="btn-close" data-bs-dismiss="modal"></button></div><div class="modal-body" style="padding:24px"><p class="mb-2" style="font-size:13px;color:var(--g7)">Bagikan link berikut kepada pelamar untuk mengisi lamaran secara online:</p><div class="input-group mb-3"><input type="text" class="fc" id="applyLinkInput" value="''' + apply_url + '''" readonly style="font-size:13px;font-weight:600"><button class="btn btn-primary" onclick="copyLink()" type="button"><i class="fas fa-copy me-1"></i>Salin</button></div><div id="copyFeedback" style="display:none" class="al al-s" style="margin-top:8px"><i class="fas fa-check me-1"></i>Link berhasil disalin!</div><hr><div class="d-flex gap-2 flex-wrap"><a href="/apply" target="_blank" class="btn btn-outline-primary btn-sm"><i class="fas fa-external-link-alt me-1"></i>Buka Form</a><a href="https://api.whatsapp.com/send?text=''' + apply_url.replace(':', '%3A').replace('/', '%2F') + '''" target="_blank" class="btn btn-outline-success btn-sm"><i class="fab fa-whatsapp me-1"></i>Share WhatsApp</a><a href="mailto:?subject=Lamaran%20Pekerjaan&body=''' + apply_url.replace(':', '%3A').replace('/', '%2F') + '''" class="btn btn-outline-danger btn-sm"><i class="fas fa-envelope me-1"></i>Share Email</a></div></div></div></div></div>'''

    # Statistik singkat
    total = len(apps)
    pending = sum(1 for a in apps if a.status == 'pending')
    accepted = sum(1 for a in apps if a.status == 'accepted')
    rejected = sum(1 for a in apps if a.status == 'rejected')
    to_ga = sum(1 for a in apps if a.status == 'to_ga')

    stats = '<div class="row g-3 mb-3">'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D6EAF8;color:#2471A3"><i class="fas fa-inbox"></i></div><div class="sv">' + str(total) + '</div><div class="sl">Total Lamaran</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#FEF9E7;color:#B7950B"><i class="fas fa-clock"></i></div><div class="sv">' + str(pending) + '</div><div class="sl">Pending</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D5F5E3;color:#1E8449"><i class="fas fa-check-circle"></i></div><div class="sv">' + str(accepted) + '</div><div class="sl">Diterima</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#FDEDED;color:#C0392B"><i class="fas fa-times-circle"></i></div><div class="sv">' + str(rejected) + '</div><div class="sl">Ditolak</div></div></div>'
    stats += '</div>'

    # === PERUBAHAN HEADER: HAPUS LV1/LV2/LV3, GANTI DENGAM PROGRESS ===
    ths = '<th><input type="checkbox" class="form-check-input fci" onclick="tga(this,\'app_sel\')"></th>'
    ths += '<th>#</th><th>EMAIL</th><th>NAMA LENGKAP</th><th>TPT LAHIR</th><th>TGL LAHIR</th><th>JK</th>'
    ths += '<th>PENDIDIKAN</th><th>PRODI</th><th>NO TELPON</th><th>PEKERJAAN</th><th>DOKUMEN</th>'
    # Kolom Status Proses digabung
    ths += '<th>STATUS PROSES</th>'
    ths += '<th>STATUS</th><th>AKSI</th>'

    rows = ''
    for i, a in enumerate(apps, 1):
        def lv_badge(st):
            if st == 'approved': return 'badge-s'
            if st == 'rejected': return 'badge-d'
            return 'badge-w'
        doc_count = sum(1 for df, _ in APP_DOC_FIELDS if getattr(a, df))
        doc_badge = '<span class="badge badge-i">' + str(doc_count) + '/9</span>' if doc_count else '<span class="badge badge-g">0/9</span>'
        
        # Tentukan badge status final
        sb = 'badge-s' if a.status == 'accepted' else 'badge-d' if a.status == 'rejected' else 'badge-teal' if a.status == 'to_ga' else 'badge-p'
        
        chk = '<input type="checkbox" class="form-check-input fci" name="app_sel" value="' + str(a.id) + '">'
        
        # === PERUBAHAN BARIS: HAPUS KOLOM LV1/2/3, GABUNGKAN DIKOLOM STATUS PROSES ===
        # Logika: Jika ada yang reject, tampilkan reject. Kalau semua approved, tampilkan approved. Kalau masih pending, proses.
        process_status_html = ''
        if a.lv1_status == 'rejected' or a.lv2_status == 'rejected' or a.lv3_status == 'rejected':
            process_status_html = '<span class="badge badge-d"><i class="fas fa-times me-1"></i>Ditolak</span>'
        elif a.lv1_status == 'approved' and a.lv2_status == 'approved' and a.lv3_status == 'approved':
             process_status_html = '<span class="badge badge-s"><i class="fas fa-check-double me-1"></i>Lolos Semua Level</span>'
        elif a.lv1_status == 'approved' and a.lv2_status == 'approved':
             process_status_html = '<span class="badge badge-teal"><i class="fas fa-check me-1"></i>Lolos Lv 2</span>'
        elif a.lv1_status == 'approved':
             process_status_html = '<span class="badge badge-teal"><i class="fas fa-check me-1"></i>Lolos Lv 1</span>'
        else:
             process_status_html = '<span class="badge badge-w">Menunggu Proses</span>'

        rows += '<tr><td>' + chk + '</td><td>' + str(i) + '</td>'
        rows += '<td>' + (a.email or '') + '</td>'
        rows += '<td><strong>' + a.nama_lengkap + '</strong></td>'
        rows += '<td>' + (a.tempat_lahir or '') + '</td>'
        rows += '<td>' + fd(a.tanggal_lahir) + '</td>'
        rows += '<td>' + (a.jenis_kelamin or '') + '</td>'
        rows += '<td>' + (a.pendidikan or '') + '</td>'
        rows += '<td>' + (a.prodi or '') + '</td>'
        rows += '<td>' + (a.no_telepon or '') + '</td>'
        rows += '<td>' + (a.pekerjaan or '') + '</td>'
        rows += '<td class="text-center">' + doc_badge + '</td>'
        # Kolom baru
        rows += '<td class="text-center">' + process_status_html + '</td>'
        
        rows += '<td class="text-center"><span class="badge ' + sb + '">' + a.status + '</span></td>'
        rows += '<td><div class="btn-group btn-group-sm"><a href="/applications/review/' + str(a.id) + '" class="btn btn-outline-primary" title="Review"><i class="fas fa-eye"></i></a>'
        rows += '<a href="#" onclick="cfd(\'/applications/delete/' + str(a.id) + '\')" class="btn btn-outline-danger" title="Hapus"><i class="fas fa-trash"></i></a></div></td></tr>'

    content = stats
    content += '<div class="cd"><div class="ch"><span><i class="fas fa-briefcase me-2"></i>Lamaran Pekerjaan (' + str(total) + ')</span><div class="d-flex gap-2 flex-wrap">' + act_btns + '</div></div>'
    content += '<div class="p-2 border-bottom"><div class="sbx" style="max-width:300px"><i class="fas fa-search"></i><input type="text" class="fc" placeholder="Cari lamaran..." id="srcApp" onkeyup="searchTable(\'srcApp\')"></div></div>'
    content += '<div class="trw"><table class="tbl"><thead><tr>' + ths + '</tr></thead><tbody>' + rows + '</tbody></table></div></div>'
    content += link_modal
    content += '<script>function impAppFile(el){var f=el.files[0];if(!f)return;var fd=new FormData();fd.append("file",f);fetch("/applications/import",{method:"POST",body:fd}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}'
    content += 'function batchDelApp(){var ids=[];document.querySelectorAll("input[name=app_sel]:checked").forEach(function(c){ids.push(c.value)});if(!ids.length){alert("Pilih data dulu!");return}if(confirm("Hapus "+ids.length+" lamaran?"))fetch("/applications/batch_delete",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({ids:ids})}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}'
    content += 'function copyLink(){var inp=document.getElementById("applyLinkInput");inp.select();navigator.clipboard.writeText(inp.value).then(function(){document.getElementById("copyFeedback").style.display="block";setTimeout(function(){document.getElementById("copyFeedback").style.display="none"},2000)})}</script>'
    return render_template_string(base('Lamaran Pekerjaan', content, 'applications'))


@app.route('/apply', methods=['GET', 'POST'])
def apply_form():
    if request.method == 'POST':
        tgl = request.form.get('tanggal_lahir', '')
        a = Application(
            email=request.form.get('email', '').strip(),
            nama_lengkap=request.form.get('nama_lengkap', '').strip(),
            tempat_lahir=request.form.get('tempat_lahir', '').strip(),
            tanggal_lahir=datetime.datetime.strptime(tgl, '%Y-%m-%d').date() if tgl else None,
            jenis_kelamin=request.form.get('jenis_kelamin', ''),
            alamat=request.form.get('alamat', '').strip(),
            kabupaten=request.form.get('kabupaten', '').strip(),
            provinsi=request.form.get('provinsi', '').strip(),
            pendidikan=request.form.get('pendidikan', '').strip(),
            prodi=request.form.get('prodi', '').strip(),
            no_telepon=request.form.get('no_telepon', '').strip(),
            pekerjaan=request.form.get('pekerjaan', '').strip())
        for ff, _ in APP_DOC_FIELDS:
            setattr(a, ff, up_file(request.files.get(ff), 'docs'))
        db.session.add(a)
        try:
            db.session.commit()
            # === TAMBAH LOG UPLOAD DOKUMEN LAMARAN ===
            uploaded_docs = []
            for ff, dl in APP_DOC_FIELDS:
                f_file = request.files.get(ff)
                if f_file and f_file.filename:
                    uploaded_docs.append({'field': ff, 'label': dl, 'filename': f_file.filename, 'size': f_file.content_length or 0})
            log_io(
                uid=None, uname=a.nama_lengkap,
                action='APPLY_UPLOAD_DOCS',
                io_type='UPLOAD',
                io_source='Form Lamaran - Browser (pelamar: {})'.format(a.nama_lengkap),
                io_target='Folder uploads/docs/ ({} file diupload)'.format(len(uploaded_docs)),
                extra={'email': a.email, 'uploaded_docs': uploaded_docs}
            )
            flash('Lamaran berhasil dikirim!', 'success')
            return redirect(url_for('apply_form'))
        except Exception:
            db.session.rollback()
            flash('Gagal mengirim lamaran', 'danger')

    if 'user_id' in session:
        return redirect(url_for('dashboard'))

    comp_name = get_set('comp_name', 'HRD System')

    # Ambil data pekerjaan aktif untuk dropdown
    job_opts = ''
    active_jobs = JobPosition.query.filter_by(is_active=True).order_by(JobPosition.nama).all()
    for jj in active_jobs:
        job_opts += '<option value="' + jj.nama + '">' + jj.nama + '</option>'
    if not active_jobs:
        job_opts = '<option value="">-- Tidak ada lowongan tersedia --</option>'

    page = '''<!DOCTYPE html><html lang="id"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Lamaran Pekerjaan - ''' + comp_name + '''</title>
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
<link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css" rel="stylesheet">
<link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Plus Jakarta Sans',sans-serif;background:linear-gradient(135deg,#0984E3 0%,#0652DD 40%,#00CEC9 100%);min-height:100vh;padding:0}
.top-bar{background:rgba(0,0,0,.15);padding:16px 0;backdrop-filter:blur(10px);border-bottom:1px solid rgba(255,255,255,.1)}
.top-bar h4{color:#fff;font-weight:800;font-size:18px;margin:0;letter-spacing:-.3px}
.top-bar small{color:rgba(255,255,255,.7);font-size:11px;text-transform:uppercase;letter-spacing:1.5px}
.main-wrap{max-width:900px;margin:0 auto;padding:30px 20px 60px}
.card-section{background:#fff;border-radius:16px;box-shadow:0 10px 40px rgba(0,0,0,.12);margin-bottom:20px;overflow:hidden;border:none}
.card-header{background:linear-gradient(135deg,#0984E3,#0652DD);color:#fff;padding:16px 24px;font-weight:700;font-size:15px;display:flex;align-items:center;gap:10px;border:none}
.card-header i{font-size:16px;opacity:.9}
.card-body{padding:24px}
.form-label{font-weight:600;font-size:13px;color:#2D3436;margin-bottom:6px}
.form-label .req{color:#E74C3C;margin-left:2px}
.form-control,.form-select{border-radius:10px;border:1.5px solid #DEE2E6;padding:11px 14px;font-size:13.5px;transition:all .2s;background:#fff}
.form-control:focus,.form-select:focus{border-color:#0984E3;box-shadow:0 0 0 3px rgba(9,132,227,.1)}
.form-control::placeholder{color:#ADB5BD}
.input-group-text{border-radius:10px 0 0 10px;border:1.5px solid #DEE2E6;background:#F8F9FA;color:#636E72;font-size:13px}
.input-group .form-control{border-left:0;border-radius:0 10px 10px 0}
.file-zone{position:relative;border:2px dashed #DEE2E6;border-radius:12px;padding:20px;text-align:center;transition:all .2s;cursor:pointer;background:#FAFBFC}
.file-zone:hover{border-color:#0984E3;background:#F0F7FF}
.file-zone input[type=file]{position:absolute;inset:0;opacity:0;cursor:pointer}
.file-zone i{font-size:28px;color:#0984E3;margin-bottom:8px}
.file-zone small{color:#636E72;font-size:12px}
.file-zone .file-name{font-size:11px;color:#0984E3;font-weight:600;margin-top:4px;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.btn-submit{background:linear-gradient(135deg,#0984E3,#0652DD);color:#fff;border:none;border-radius:12px;padding:14px 50px;font-size:15px;font-weight:700;letter-spacing:.3px;transition:all .2s;box-shadow:0 4px 15px rgba(9,132,227,.3)}
.btn-submit:hover{transform:translateY(-2px);box-shadow:0 8px 25px rgba(9,132,227,.4);background:linear-gradient(135deg,#0652DD,#0984E3)}
.back-link{color:rgba(255,255,255,.8);font-size:13px;text-decoration:none;font-weight:500;transition:color .2s}
.back-link:hover{color:#fff}
.alert{border-radius:10px;border:none;font-size:13px;font-weight:500}
.alert-success{background:#D5F5E3;color:#1E8449}
.alert-danger{background:#FDEDEC;color:#C0392B}
@keyframes fadeUp{from{opacity:0;transform:translateY(15px)}to{opacity:1;transform:translateY(0)}}
.fade-up{animation:fadeUp .4s ease-out}
@media(max-width:768px){.main-wrap{padding:16px 12px 40px}.card-body{padding:16px}.row>div{margin-bottom:4px}}
</style></head><body>
<div class="top-bar">
<div class="container"><div class="d-flex justify-content-between align-items-center"><div><h4><i class="fas fa-building me-2"></i>''' + comp_name + '''</h4><small>Human Resource Management</small></div><a href="/login" class="back-link"><i class="fas fa-arrow-left me-1"></i>Login</a></div></div>
</div>
<div class="main-wrap">'''

    flash_msgs = get_flashed_messages(with_categories=True)
    for cat, msg in flash_msgs:
        cls = 'alert-success' if cat == 'success' else 'alert-danger' if cat == 'danger' else 'alert-warning'
        page += '<div class="alert ' + cls + ' mb-3 fade-up"><i class="fas fa-' + ('check-circle' if cat == 'success' else 'times-circle') + ' me-2"></i>' + str(msg) + '</div>'

    page += '''<div class="text-center mb-4 fade-up"><h2 style="color:#fff;font-weight:800;font-size:26px;margin-bottom:4px"><i class="fas fa-briefcase me-2"></i>Lamaran Pekerjaan</h2><p style="color:rgba(255,255,255,.8);font-size:13px">Isi form di bawah ini dengan data yang lengkap dan benar</p></div>
<form method="POST" enctype="multipart/form-data">
<div class="card-section fade-up"><div class="card-header"><i class="fas fa-user-circle"></i>Data Pribadi</div><div class="card-body"><div class="row g-3">
<div class="col-md-6"><label class="form-label">Email <span class="req">*</span></label><div class="input-group"><span class="input-group-text"><i class="fas fa-envelope"></i></span><input type="email" name="email" class="form-control" required placeholder="email@contoh.com"></div></div>
<div class="col-md-6"><label class="form-label">Nama Lengkap <span class="req">*</span></label><div class="input-group"><span class="input-group-text"><i class="fas fa-user"></i></span><input type="text" name="nama_lengkap" class="form-control" required placeholder="Masukkan nama lengkap"></div></div>
<div class="col-md-4"><label class="form-label">Tempat Lahir</label><input type="text" name="tempat_lahir" class="form-control" placeholder="Kota"></div>
<div class="col-md-4"><label class="form-label">Tanggal Lahir</label><input type="date" name="tanggal_lahir" class="form-control"></div>
<div class="col-md-4"><label class="form-label">Jenis Kelamin</label><select name="jenis_kelamin" class="form-select"><option value="">Pilih</option><option>Laki-laki</option><option>Perempuan</option></select></div>
<div class="col-12"><label class="form-label">Alamat Lengkap</label><textarea name="alamat" class="form-control" rows="2" placeholder="Jalan, RT/RW, Kelurahan, Kecamatan"></textarea></div>
<div class="col-md-6"><label class="form-label">Kabupaten/Kota</label><input type="text" name="kabupaten" class="form-control" placeholder="Kabupaten/Kota"></div>
<div class="col-md-6"><label class="form-label">Provinsi</label><input type="text" name="provinsi" class="form-control" placeholder="Provinsi"></div>
</div></div></div>

<div class="card-section fade-up"><div class="card-header"><i class="fas fa-graduation-cap"></i>Pendidikan & Pekerjaan</div><div class="card-body"><div class="row g-3">
<div class="col-md-4"><label class="form-label">Pendidikan Terakhir</label><select name="pendidikan" class="form-select"><option value="">Pilih</option><option>SD</option><option>SMP</option><option>SMA/SMK</option><option>D3</option><option>S1</option><option>S2</option><option>S3</option></select></div>
<div class="col-md-4"><label class="form-label">Fakultas / Prodi</label><input type="text" name="prodi" class="form-control" placeholder="Contoh: Teknik Informatika"></div>
<div class="col-md-4"><label class="form-label">No Telepon <span class="req">*</span></label><div class="input-group"><span class="input-group-text"><i class="fas fa-phone"></i></span><input type="text" name="no_telepon" class="form-control" required placeholder="08xxxxxxxxxx"></div></div>
<div class="col-12"><label class="form-label">Pekerjaan yang Dilamar <span class="req">*</span></label><select name="pekerjaan" class="form-select" required><option value="">-- Pilih Pekerjaan --</option>'''

    # Inject dropdown options di sini (di antara <option> pembuka dan </select>)
    page += job_opts

    page += '''</select></div>
</div></div></div>

<div class="card-section fade-up"><div class="card-header"><i class="fas fa-cloud-upload-alt"></i>Unggah Dokumen</div><div class="card-body"><div class="row g-3">'''

    for ff, fl in APP_DOC_FIELDS:
        page += '<div class="col-md-4"><label class="form-label">' + fl + '</label>'
        page += '<div class="file-zone" id="zone_' + ff + '"><i class="fas fa-cloud-upload-alt d-block"></i><small>Klik atau seret file ke sini</small>'
        page += '<div class="file-name" id="name_' + ff + '"></div>'
        page += '<input type="file" name="' + ff + '" accept=".pdf,.jpg,.jpeg,.png,.doc,.docx" onchange="showName(\'' + ff + '\',this)">'
        page += '</div></div>'

    page += '''</div></div></div>

<div class="text-center mt-4 fade-up">
<button type="submit" class="btn btn-submit"><i class="fas fa-paper-plane me-2"></i>Kirim Lamaran</button>
<p class="mt-3" style="color:rgba(255,255,255,.6);font-size:12px">Data Anda akan tersimpan dan ditinjau oleh tim HRD</p>
</div>
</form>
</div>
<script>
function showName(id,el){var n=el.files[0];var zone=document.getElementById("zone_"+id);var nameEl=document.getElementById("name_"+id);if(n){nameEl.textContent=n.name;zone.style.borderColor="#00B894";zone.style.background="#D5F5E3"}else{nameEl.textContent="";zone.style.borderColor="#DEE2E6";zone.style.background="#FAFBFC"}}
document.querySelectorAll(".file-zone").forEach(function(z){z.addEventListener("dragover",function(e){e.preventDefault();z.style.borderColor="#0984E3";z.style.background="#F0F7FF"});z.addEventListener("dragleave",function(e){e.preventDefault();var fid=z.querySelector("input").name;var ne=document.getElementById("name_"+fid);if(!ne.textContent){z.style.borderColor="#DEE2E6";z.style.background="#FAFBFC"}});z.addEventListener("drop",function(e){e.preventDefault();var inp=z.querySelector("input");inp.files=e.dataTransfer.files;showName(inp.name,inp)})});
setTimeout(function(){document.querySelectorAll(".alert").forEach(function(e){e.style.transition="opacity .5s";e.style.opacity="0";setTimeout(function(){e.remove()},500)})},5000);
</script></body></html>'''
    return page
    


@app.route('/applications/review/<aid>', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def app_review(aid):
    a = Application.query.get_or_404(aid)
    
    if request.method == 'POST':
        lv = request.form.get('level', '')
        st = request.form.get('status', '')
        note = request.form.get('note', '')
        next_user = request.form.get('next_user', '')
        
        if lv == '1':
            a.lv1_status = st; a.lv1_note = note; a.lv1_user = session['user_id']
            if st == 'approved' and next_user: a.lv2_user = int(next_user)
            elif st == 'approved': a.lv2_user = None
        elif lv == '2':
            a.lv2_status = st; a.lv2_note = note; a.lv2_user = a.lv2_user or session['user_id']
            if st == 'approved' and next_user: a.lv3_user = int(next_user)
            elif st == 'approved': a.lv3_user = None
        elif lv == '3':
            a.lv3_status = st; a.lv3_note = note; a.lv3_user = a.lv3_user or session['user_id']
            if st == 'approved': a.status = 'accepted'
        if st == 'rejected': a.status = 'rejected'
        
        db.session.commit()
        log_act(session['user_id'], session['username'], 'REVIEW_APP', 'Review lamaran: ' + a.nama_lengkap + ' - Level ' + lv)
        flash('Leveling ' + lv + ' berhasil diupdate!', 'success')
        if a.status == 'accepted':
            flash('Pelamar DITERIMA! Silakan ajukan ke Divisi GA.', 'success')
        return redirect(url_for('app_review', aid=aid))

    def lv_badge_cls(st):
        if st == 'approved': return 'badge-s'
        if st == 'rejected': return 'badge-d'
        return 'badge-w'

    def lv_user_name(uid):
        if uid:
            uu = User.query.get(uid)
            if uu:
                emp_name = uu.employee.nama if uu.employee else uu.username
                return emp_name + ' (' + uu.role + ')'
        return '-'

    doc_links = '<div class="row g-2">'
    for df, dl in APP_DOC_FIELDS:
        fv = getattr(a, df)
        if fv:
            doc_links += '<div class="col-md-4"><div class="d-flex align-items-center gap-2 p-2" style="background:var(--g1);border-radius:8px"><i class="fas fa-file-alt text-primary"></i><div><small class="d-block" style="font-weight:600">' + dl + '</small><a href="/uploads/docs/' + fv + '" target="_blank" class="text-primary" style="font-size:11px"><i class="fas fa-download me-1"></i>Lihat File</a></div></div></div>'
        else:
            doc_links += '<div class="col-md-4"><div class="d-flex align-items-center gap-2 p-2" style="background:#fdecec;border-radius:8px"><i class="fas fa-times-circle text-danger"></i><div><small style="font-weight:600">' + dl + '</small><br><small class="text-danger" style="font-size:11px">Tidak diunggah</small></div></div></div>'
    doc_links += '</div>'

    info_rows = ''
    for f2, l in APP_FIELDS:
        v = getattr(a, f2)
        if f2 == 'tanggal_lahir': v = fd(v)
        else: v = str(v or '-')
        info_rows += '<tr><td width="200" style="background:var(--g1);font-weight:600">' + l + '</td><td>' + v + '</td></tr>'

    # Helper untuk generate dropdown filter
    def filter_dd(field_name, placeholder, options_list):
        html = '<select class="fs form-select-sm filter-approver" data-field="' + field_name + '" style="font-size:11px; padding:4px 8px">'
        html += '<option value="">' + placeholder + '</option>'
        for opt in options_list:
            html += '<option value="' + hesc(opt) + '">' + hesc(opt) + '</option>'
        html += '</select> '
        return html

    def lv_box(lv, status, note, user_id, assigned_next_id, title_default):
        un = lv_user_name(user_id)
        next_name = lv_user_name(assigned_next_id)
        bc = lv_badge_cls(status)
        
        level_name = get_set('lv' + lv + '_level')
        display_title = level_name if level_name else title_default
        
        # Tentukan level target
        next_level_val = ''
        if int(lv) < 3:
            next_level_val = get_set('lv' + str(int(lv) + 1) + '_level')

        # Data untuk dropdown filter
        projs = sorted(list(set([e.project for e in Employee.query.filter(Employee.project != None, Employee.project != '').all()])))
        depts = sorted(list(set([e.departement for e in Employee.query.filter(Employee.departement != None, Employee.departement != '').all()])))
        jbts = sorted(list(set([e.jabatan for e in Employee.query.filter(Employee.jabatan != None, Employee.jabatan != '').all()])))
        
        h = '<div class="cd" style="border-left:4px solid '
        if status == 'approved': h += '#1E8449'
        elif status == 'rejected': h += '#C0392B'
        else: h += '#B7950B'
        
        h += '"><div class="ch"><span><i class="fas fa-layer-group me-2"></i>Leveling ' + lv + ' - ' + display_title + '</span>'
        h += '<span class="badge ' + bc + '">' + status + '</span></div><div class="cb">'
        h += '<div class="row mb-2"><div class="col-6"><p class="mb-0 text-muted" style="font-size:12px"><i class="fas fa-user-check me-1"></i>Diproses: <strong>' + un + '</strong></p></div>'
        if int(lv) < 3:
            h += '<div class="col-6 text-end"><p class="mb-0 text-muted" style="font-size:12px"><i class="fas fa-arrow-right me-1"></i>Diteruskan ke: <strong>' + next_name + '</strong></p></div>'
        h += '</div>'
        if note:
            h += '<div class="p-2 mb-2" style="background:var(--g1);border-radius:8px;font-size:13px"><i class="fas fa-comment me-1"></i>' + note + '</div>'
        
        if status == 'pending':
            h += '<form method="POST" class="d-flex gap-2 align-items-start flex-wrap">'
            h += '<input type="hidden" name="level" value="' + str(lv) + '">'
            h += '<div style="flex:1; min-width:300px">'
            
            # Tombol Aksi
            h += '<div class="d-flex gap-2 mb-2"><button name="status" value="approved" class="btn btn-success btn-sm"><i class="fas fa-check me-1"></i>Approve</button>'
            h += '<button name="status" value="rejected" class="btn btn-danger btn-sm"><i class="fas fa-times me-1"></i>Reject</button></div>'
            
            if int(lv) < 3:
                # === BAGIAN FILTER BARU ===
                # Tanamkan data-target-level di sini
                h += '<div class="p-2 mb-2 filter-container" data-target-level="' + hesc(next_level_val) + '" style="background:#f8f9fa; border-radius:6px; border:1px solid #eee">'
                h += '<label class="fl" style="font-size:11px; margin-bottom:4px"><i class="fas fa-filter me-1"></i>Filter Karyawan Approver (' + (next_level_val or 'Level ' + str(int(lv)+1)) + ')</label>'
                h += '<div class="row g-1">'
                h += '<div class="col-md-4">' + filter_dd('project', 'Semua Project', [''] + projs) + '</div>'
                h += '<div class="col-md-4">' + filter_dd('departement', 'Semua Dept', [''] + depts) + '</div>'
                h += '<div class="col-md-4">' + filter_dd('jabatan', 'Semua Jabatan', [''] + jbts) + '</div>'
                h += '</div>'
                h += '<div class="row g-1 mt-1 align-items-center">'
                h += '<div class="col-md-8"><input type="text" class="fc form-control-sm filter-approver" data-field="q" placeholder="Cari nama..." style="font-size:11px"></div>'
                h += '<div class="col-md-4"><span class="badge badge-i" id="approver-count-' + lv + '">0 user ditemukan</span></div>'
                h += '</div></div>'
                # ==========================

                # Dropdown Approver
                h += '<div class="mb-2"><label class="fl" style="font-size:11px;margin-bottom:3px">Pilih Approver:</label>'
                h += '<select name="next_user" class="fs select-approver" id="sel-approver-' + lv + '" style="font-size:12px;max-width:100%" required>'
                h += '<option value="">-- Filter terlebih dahulu --</option>'
                h += '</select></div>'

            h += '<input type="text" name="note" class="fc" style="width:100%;font-size:12px" placeholder="Catatan (opsional)...">'
            h += '</div></form>'
        else:
            h += '<span class="badge badge-g"><i class="fas fa-check-double me-1"></i>Sudah diproses</span>'
        h += '</div></div>'
        return h

    ga_btn = ''
    if a.status == 'accepted':
        ga_btn = '<div class="cd" style="border:2px solid var(--sc)"><div class="ch" style="background:var(--sc);color:#fff"><span><i class="fas fa-check-circle me-2"></i>Pelamar DITERIMA - Ajukan ke Divisi GA</span></div><div class="cb">'
        ga_btn += '<p class="mb-3">Klik tombol di bawah untuk mengirim data pelamar ke Divisi GA.</p>'
        ga_btn += '<form method="POST" action="/applications/to_ga/' + str(a.id) + '"><button type="submit" class="btn btn-accent" style="padding:10px 30px;font-size:14px"><i class="fas fa-arrow-right me-2"></i>Ajukan ke Divisi GA</button></form></div></div>'
    elif a.status == 'to_ga':
        ga_btn = '<div class="cd" style="border:2px solid var(--p)"><div class="ch" style="background:var(--p);color:#fff"><span><i class="fas fa-paper-plane me-2"></i>Sudah Diajukan ke GA</span></div><div class="cb"><p class="mb-0">Data pelamar sudah dikirim ke Divisi GA.</p></div></div>'

    content = '<div class="row g-3">'
    content += '<div class="col-lg-6"><div class="cd"><div class="ch"><span><i class="fas fa-user me-2"></i>Data Pelamar</span>'
    final_sb = 'badge-s' if a.status == 'accepted' else 'badge-d' if a.status == 'rejected' else 'badge-teal' if a.status == 'to_ga' else 'badge-p'
    content += '<span class="badge ' + final_sb + '" style="font-size:13px;padding:6px 14px">Status: ' + a.status.upper() + '</span></div>'
    content += '<div class="trw"><table class="tbl">' + info_rows + '</table></div></div></div>'
    content += '<div class="col-lg-6"><div class="cd"><div class="ch"><span><i class="fas fa-file-alt me-2"></i>Dokumen Unggahan</span></div><div class="cb">' + doc_links + '</div></div></div>'
    content += '</div>'

    content += '<div class="row g-3 mt-0">'
    content += '<div class="col-lg-4">' + lv_box('1', a.lv1_status, a.lv1_note, a.lv1_user, a.lv2_user, 'Level 1') + '</div>'
    content += '<div class="col-lg-4">' + lv_box('2', a.lv2_status, a.lv2_note, a.lv2_user, a.lv3_user, 'Level 2') + '</div>'
    content += '<div class="col-lg-4">' + lv_box('3', a.lv3_status, a.lv3_note, a.lv3_user, None, 'Level 3') + '</div>'
    content += '</div>'

    if ga_btn: content += '<div class="mt-3">' + ga_btn + '</div>'
    content += '<div class="mt-3 text-end"><a href="/applications" class="btn btn-outline-secondary"><i class="fas fa-arrow-left me-1"></i>Kembali</a></div>'

    # Script untuk dynamic filter (Tidak lagi pakai variabel python next_level_setting)
    content += '''
    <script>
    $(document).ready(function() {
        // Event handler untuk filter
        $('.filter-approver').on('change input', function() {
            var card = $(this).closest('form');
            var lvl = card.find('input[name="level"]').val();
            var container = card.find('.filter-container');
            
            // Ambil target level dari data attribute
            var targetLevel = container.data('target-level');
            
            // Ambil nilai filter
            var filters = {
                level: targetLevel, 
                project: card.find('[data-field="project"]').val(),
                departement: card.find('[data-field="departement"]').val(),
                jabatan: card.find('[data-field="jabatan"]').val(),
                q: card.find('[data-field="q"]').val()
            };
            
            // Panggil API
            $.get('/api/get_approvers', filters, function(data) {
                var sel = $('#sel-approver-' + lvl);
                sel.empty();
                sel.append('<option value="">-- Pilih Karyawan --</option>');
                if(data.length > 0){
                    $.each(data, function(i, u){
                        var txt = u.nama + ' (' + u.jabatan + ' - ' + u.project + ')';
                        sel.append('<option value="' + u.id + '">' + txt + '</option>');
                    });
                    $('#approver-count-' + lvl).text(data.length + ' user ditemukan').removeClass('badge-d').addClass('badge-i');
                } else {
                    $('#approver-count-' + lvl).text('0 user ditemukan').removeClass('badge-i').addClass('badge-d');
                }
            });
        });
    });
    </script>
    '''
    
    return render_template_string(base('Review Lamaran', content, 'applications'))


@app.route('/applications/to_ga/<aid>', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def app_to_ga(aid):
    a = Application.query.get_or_404(aid)
    if a.status != 'accepted':
        flash('Pelamar belum diterima (semua leveling harus approved)!', 'danger')
        return redirect(url_for('app_review', aid=aid))
    if Employee.query.count() >= max_emp():
        flash('Max karyawan tercapai! Upgrade lisensi.', 'danger')
        return redirect(url_for('app_review', aid=aid))

    gender_val = 'L'
    if a.jenis_kelamin:
        if 'Perempuan' in str(a.jenis_kelamin) or 'P' == str(a.jenis_kelamin).strip().upper():
            gender_val = 'P'

    e = Employee(
        nama=a.nama_lengkap, email_pribadi=a.email, tempat_lahir=a.tempat_lahir,
        tanggal_lahir=a.tanggal_lahir, gender=gender_val,
        alamat_ktp=a.alamat, pendidikan_terakhir=a.pendidikan,
        no_hp=a.no_telepon, jabatan=a.pekerjaan,
        status_approve='APPROVE', emp_status='Aktif')

    # Copy foto dari docs ke photos
    if a.foto:
        src = os.path.join(app.config['UPLOAD_FOLDER'], 'docs', a.foto)
        dst_folder = os.path.join(app.config['UPLOAD_FOLDER'], 'photos')
        if not os.path.exists(dst_folder):
            os.makedirs(dst_folder, exist_ok=True)
        if os.path.exists(src):
            dst = os.path.join(dst_folder, a.foto)
            import shutil
            shutil.copy2(src, dst)
            e.foto = a.foto

        e.no_masuk = get_next_no_masuk()
    e.join_date_psg = datetime.date.today()
    if e.join_date_psg and e.no_masuk:
        thn = str(e.join_date_psg.year)[-2:]
        bln = str(e.join_date_psg.month).zfill(2)
        e.nik = thn + bln + e.no_masuk

    if a.kabupaten:
        e.wilayah = a.kabupaten
    if a.provinsi:
        e.wilayah = (e.wilayah or '') + ', ' + a.provinsi

        db.session.add(e)
        a.status = 'to_ga'
    db.session.commit()
    log_io(
        uid=session['user_id'], uname=session['username'],
        action='APPLICANT_TO_GA',
        io_type='DATA_TRANSFER',
        io_source='Tabel Application (ID: {}) - pelamar: {}'.format(aid, a.nama_lengkap),
        io_target='Tabel Employee (NIK: {}, NO MASUK: {}, jabatan: {})'.format(e.nik, e.no_masuk, e.jabatan),
        extra={
            'application_id': a.id, 'pelamar': a.nama_lengkap, 'pelamar_email': a.email,
            'employee_id': e.id, 'employee_nik': e.nik, 'employee_no_masuk': e.no_masuk,
            'employee_jabatan': e.jabatan, 'employee_project': e.project
        }
    )
    log_act(session['user_id'], session['username'], 'TO_GA', 'Ajukan ' + a.nama_lengkap + ' ke GA -> NIK: ' + e.nik)
    flash('Data berhasil dikirim ke Divisi GA! NIK: ' + e.nik + ' | NO MASUK: ' + e.no_masuk, 'success')
    return redirect(url_for('app_review', aid=aid))


@app.route('/applications/delete/<aid>')
@role_req('root', 'superadmin', 'admin')
def app_delete(aid):
    a = Application.query.get_or_404(aid)
    deleted_files = []
    for df, _ in APP_DOC_FIELDS:
        fp = getattr(a, df)
        if fp:
            deleted_files.append({'field': df, 'path': fp, 'filename': os.path.basename(fp)})
            del_file(fp)
    log_io(
        uid=session['user_id'], uname=session['username'],
        action='DELETE_APP_FILES',
        io_type='UPLOAD_DELETE',
        io_source='Tabel Application (ID: {}) - pelamar: {}, lamaran dihapus'.format(a.id, a.nama_lengkap),
        io_target='Folder uploads/docs/ ({} file dokumen dihapus)'.format(len(deleted_files)),
        extra={'deleted_files': deleted_files}
    )
    log_act(session['user_id'], session['username'], 'DEL_APP', 'Hapus lamaran: ' + a.nama_lengkap)
    db.session.delete(a)
    db.session.commit()
    flash('Lamaran dan semua dokumen dihapus!', 'success')
    return redirect(url_for('applications'))


@app.route('/applications/batch_delete', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def app_batch_delete():
    ids = request.json.get('ids', [])
    deleted_items = []
    deleted_files = []
    for aid in ids:
        a = Application.query.get(aid)
        if a:
            deleted_items.append({'id': aid, 'nama': a.nama_lengkap, 'email': a.email or ''})
            for df, _ in APP_DOC_FIELDS:
                fp = getattr(a, df)
                if fp:
                    deleted_files.append(fp)
                    del_file(fp)
            log_act(session['user_id'], session['username'], 'DELETE_APP',
                     'Hapus lamaran: ' + a.nama_lengkap)
            db.session.delete(a)
    try:
        db.session.commit()
        log_act_batch(session['user_id'], session['username'], 'BATCH_DELETE_APP',
                      'Hapus ' + str(len(deleted_items)) + ' lamaran dari Tabel Application',
                      items=deleted_items)
        if deleted_files:
            log_io(uid=session['user_id'], uname=session['username'],
                     action='DELETE_APP_FILES',
                     io_type='UPLOAD_DELETE',
                     io_source='Tabel Application ({} record dihapus)'.format(len(deleted_items)),
                     io_target='Folder uploads/docs/ ({} file dokumen dihapus)'.format(len(deleted_files)),
                     extra={'deleted_files': deleted_files})
        return jsonify({'ok': True})
    except Exception:
        return jsonify({'ok': False, 'msg': 'Gagal menghapus'})


@app.route('/applications/import', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def app_import():
    f = request.files.get('file')
    if not f:
        return jsonify({'ok': False, 'msg': 'No file'})
    
    import_filename = f.filename or ''
    import_filesize = f.content_length or 0
    import_format = 'CSV' if f.filename.endswith('.csv') else ('XLSX' if f.filename.endswith('.xlsx') else 'UNKNOWN')
    
    try:
        if f.filename.endswith('.csv'):
            reader = csv.DictReader(io.StringIO(f.read().decode('utf-8')))
            rows = [{k.strip().lower(): str(v or '') for k, v in row.items()} for row in reader]
        elif f.filename.endswith('.xlsx') and HAS_XLS:
            wb = openpyxl.load_workbook(f)
            ws = wb.active
            headers = [str(c.value or '').strip().lower() for c in ws[1]]
            rows = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                rd = {}
                for i, v in enumerate(row):
                    if i < len(headers):
                        if isinstance(v, datetime.datetime):
                            rd[headers[i]] = v.strftime('%Y-%m-%d')
                        elif isinstance(v, datetime.date):
                            rd[headers[i]] = v.strftime('%Y-%m-%d')
                        else:
                            rd[headers[i]] = str(v or '')
                rows.append(rd)
        else:
            return jsonify({'ok': False, 'msg': 'Format tidak didukung'})

        hdr_map = {}
        for f2, label in APP_FIELDS:
            hdr_map[f2] = f2
            hdr_map[label.lower()] = f2
            hdr_map[label.lower().replace(' ', '_')] = f2
            hdr_map[label.lower().replace('/', '')] = f2

        cnt = 0
        imported_names = []  # <-- TAMBAH
        for r in rows:
            a = Application()
            for f2, label in APP_FIELDS:
                v = None
                for candidate in [f2, label.lower(), label.lower().replace(' ', '_'), label.lower().replace('/', '')]:
                    if candidate in r:
                        v = r[candidate]
                        break
                if v is None:
                    continue
                if f2 == 'tanggal_lahir':
                    v = parse_date_flex(v)
                setattr(a, f2, v)
            a.nama_lengkap = a.nama_lengkap or r.get('nama_lengkap') or 'Unknown'
            db.session.add(a)
            cnt += 1
            imported_names.append(a.nama_lengkap)  # <-- TAMBAH
        db.session.commit()
        
        log_io(
            uid=session['user_id'], uname=session['username'],
            action='IMPORT_APPLICATIONS',
            io_type='IMPORT',
            io_source='File {} ({})'.format(import_filename, import_format),
            io_target='Tabel Application ({} record)'.format(cnt),
            filename=import_filename,
            file_size=import_filesize,
            extra={'row_count': len(rows), 'imported_count': cnt, 'imported_names': imported_names[:50]}
        )
        return jsonify({'ok': True, 'msg': str(cnt) + ' lamaran diimport'})
    except Exception as ex:
        db.session.rollback()
        log_act(session['user_id'], session['username'], 'IMPORT_APPLICATIONS_ERROR',
                 detail='Gagal import file {} ({}): {}'.format(import_filename, import_format, str(ex)))
        return jsonify({'ok': False, 'msg': str(ex)})


@app.route('/applications/export/<fmt>')
@role_req('root', 'superadmin', 'admin')
def app_export(fmt):
    apps = Application.query.order_by(Application.created_at.desc()).all()
    data_cols = [l for _, l in APP_FIELDS]
    doc_cols = [dl for _, dl in APP_DOC_FIELDS]
    lv_cols = ['LV1 Dok/HR', 'LV1 Catatan', 'LV2 Interview', 'LV2 Catatan', 'LV3 Manager', 'LV3 Catatan', 'Status Final']
    all_cols = data_cols + doc_cols + lv_cols
    total_count = len(apps)

    if fmt == 'csv':
        si = io.StringIO()
        w = csv.DictWriter(si, fieldnames=all_cols)
        w.writeheader()
        for a in apps:
            row = {}
            for f2, l in APP_FIELDS:
                v = getattr(a, f2)
                if f2 == 'tanggal_lahir':
                    row[l] = fd(v)
                else:
                    row[l] = str(v or '')
            for df, dl in APP_DOC_FIELDS:
                row[dl] = 'Ada' if getattr(a, df) else '-'
            row['LV1 Dok/HR'] = a.lv1_status or ''
            row['LV1 Catatan'] = a.lv1_note or ''
            row['LV2 Interview'] = a.lv2_status or ''
            row['LV2 Catatan'] = a.lv2_note or ''
            row['LV3 Manager'] = a.lv3_status or ''
            row['LV3 Catatan'] = a.lv3_note or ''
            row['Status Final'] = a.status or ''
            w.writerow(row)
        output = make_response(si.getvalue())
        output.headers['Content-Disposition'] = 'attachment; filename=lamaran_pekerjaan.csv'
        output.headers['Content-type'] = 'text/csv'
        log_io(uid=session['user_id'], uname=session['username'], action='EXPORT_APPLICATIONS',
                 io_type='EXPORT', io_source='Tabel Application ({} record)'.format(total_count),
                 io_target='File CSV (lamaran_pekerjaan.csv)', extra={'row_count': total_count, 'format': 'CSV'})
        return output
    elif fmt == 'xls' and HAS_XLS:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(all_cols)
        for a in apps:
            row = []
            for f2, _ in APP_FIELDS:
                v = getattr(a, f2)
                if f2 == 'tanggal_lahir':
                    row.append(fd(v))
                else:
                    row.append(str(v or ''))
            for df, _ in APP_DOC_FIELDS:
                row.append('Ada' if getattr(a, df) else '-')
            row.extend([a.lv1_status or '', a.lv1_note or '', a.lv2_status or '', a.lv2_note or '',
                        a.lv3_status or '', a.lv3_note or '', a.status or ''])
            ws.append(row)
        si = io.BytesIO()
        wb.save(si)
        si.seek(0)
        log_io(uid=session['user_id'], uname=session['username'], action='EXPORT_APPLICATIONS',
                 io_type='EXPORT', io_source='Tabel Application ({} record)'.format(total_count),
                 io_target='File XLSX (lamaran_pekerjaan.xlsx)', extra={'row_count': total_count, 'format': 'XLSX'})
        return send_file(si, as_attachment=True, download_name='lamaran_pekerjaan.xlsx',
                         mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    flash('Format tidak didukung', 'danger')
    return redirect(url_for('applications'))


@app.route('/applications/template')
@role_req('root', 'superadmin', 'admin')
def app_template():
    wb = openpyxl.Workbook()
    ws = wb.active
    data_headers = [l for _, l in APP_FIELDS]
    doc_headers = [dl for _, dl in APP_DOC_FIELDS]
    all_headers = data_headers + doc_headers
    ws.append(all_headers)
    si = io.BytesIO()
    wb.save(si)
    si.seek(0)
    log_io(uid=session['user_id'], uname=session['username'], action='DOWNLOAD_APP_TEMPLATE',
             io_type='DOWNLOAD', io_source='Template kosong ({} kolom)'.format(len(all_headers)),
             io_target='File XLSX (template_lamaran_pekerjaan.xlsx)',
             extra={'format': 'XLSX', 'columns': all_headers})
    return send_file(si, as_attachment=True, download_name='template_lamaran_pekerjaan.xlsx')

# ====================== JOB POSITIONS ======================
@app.route('/job_positions')
@role_req('root', 'superadmin', 'admin')
def job_positions():
    positions = JobPosition.query.order_by(JobPosition.created_at.desc()).all()
    active_cnt = JobPosition.query.filter_by(is_active=True).count()
    inactive_cnt = JobPosition.query.filter_by(is_active=False).count()

    rows = ''
    for i, p in enumerate(positions, 1):
        sb = 'badge-s' if p.is_active else 'badge-g'
        used_cnt = Application.query.filter_by(pekerjaan=p.nama).count()
        rows += '<tr>'
        rows += '<td>' + str(i) + '</td>'
        rows += '<td><strong>' + p.nama + '</strong></td>'
        rows += '<td style="max-width:250px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + (p.deskripsi or '-') + '</td>'
        rows += '<td style="max-width:200px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + (p.kualifikasi or '-') + '</td>'
        rows += '<td class="text-center"><span class="badge badge-i">' + str(used_cnt) + '</span></td>'
        rows += '<td class="text-center"><span class="badge ' + sb + '">' + ('Aktif' if p.is_active else 'Nonaktif') + '</span></td>'
        rows += '<td><div class="btn-group btn-group-sm">'
        rows += '<a href="/job_positions/toggle/' + str(p.id) + '" class="btn btn-outline-warning" title="' + ('Nonaktifkan' if p.is_active else 'Aktifkan') + '"><i class="fas fa-' + ('eye-slash' if p.is_active else 'eye') + '"></i></a>'
        rows += '<a href="/job_positions/edit/' + str(p.id) + '" class="btn btn-outline-primary" title="Edit"><i class="fas fa-edit"></i></a>'
        rows += '<a href="#" onclick="cfd(\'/job_positions/delete/' + str(p.id) + '\')" class="btn btn-outline-danger" title="Hapus"><i class="fas fa-trash"></i></a>'
        rows += '</div></td></tr>'

    stats = '<div class="row g-3 mb-3">'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D6EAF8;color:#2471A3"><i class="fas fa-tags"></i></div><div class="sv">' + str(len(positions)) + '</div><div class="sl">Total Pekerjaan</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D5F5E3;color:#1E8449"><i class="fas fa-check-circle"></i></div><div class="sv">' + str(active_cnt) + '</div><div class="sl">Aktif</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#EAECEE;color:#566573"><i class="fas fa-pause-circle"></i></div><div class="sv">' + str(inactive_cnt) + '</div><div class="sl">Nonaktif</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D4E6F1;color:#1A5276"><i class="fas fa-file-alt"></i></div><div class="sv">' + str(Application.query.count()) + '</div><div class="sl">Total Lamaran</div></div></div>'
    stats += '</div>'

    content = stats
    content += '<div class="cd"><div class="ch"><span><i class="fas fa-tags me-2"></i>Data Pekerjaan yang Dilamar (' + str(len(positions)) + ')</span>'
    content += '<a href="/job_positions/add" class="btn btn-primary btn-sm"><i class="fas fa-plus me-1"></i>Tambah Pekerjaan</a></div>'
    content += '<div class="p-2 border-bottom"><div class="sbx" style="max-width:300px"><i class="fas fa-search"></i><input type="text" class="fc" placeholder="Cari pekerjaan..." id="srcJob" onkeyup="searchTable(\'srcJob\')"></div></div>'
    content += '<div class="trw"><table class="tbl"><thead><tr><th>#</th><th>NAMA PEKERJAAN</th><th>DESKRIPSI</th><th>KUALIFIKASI</th><th class="text-center">DILAMAR</th><th class="text-center">STATUS</th><th>AKSI</th></tr></thead><tbody>' + rows + '</tbody></table></div></div>'
    return render_template_string(base('Pekerjaan', content, 'job_positions'))


@app.route('/job_positions/add', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def job_add():
    if request.method == 'POST':
        nama = request.form.get('nama', '').strip()
        if not nama:
            flash('Nama pekerjaan wajib diisi!', 'danger')
            return redirect(url_for('job_add'))
        if JobPosition.query.filter_by(nama=nama).first():
            flash('Nama pekerjaan sudah ada!', 'warning')
            return redirect(url_for('job_add'))
        jp = JobPosition(
            nama=nama,
            deskripsi=request.form.get('deskripsi', '').strip(),
            kualifikasi=request.form.get('kualifikasi', '').strip())
        db.session.add(jp)
        try:
            db.session.commit()
            log_act(session['user_id'], session['username'], 'ADD_JOB', 'Tambah: ' + nama)
            flash('Pekerjaan berhasil ditambahkan!', 'success')
            return redirect(url_for('job_positions'))
        except Exception as ex:
            db.session.rollback()
            flash('Error: ' + str(ex), 'danger')
    content = job_form(None)
    return render_template_string(base('Tambah Pekerjaan', content, 'job_positions'))


@app.route('/job_positions/edit/<jid>', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def job_edit(jid):
    jp = JobPosition.query.get_or_404(jid)
    if request.method == 'POST':
        new_nama = request.form.get('nama', '').strip()
        if not new_nama:
            flash('Nama pekerjaan wajib diisi!', 'danger')
            return redirect(url_for('job_edit', jid=jid))
        dup = JobPosition.query.filter_by(nama=new_nama).first()
        if dup and dup.id != jp.id:
            flash('Nama pekerjaan sudah digunakan!', 'warning')
            return redirect(url_for('job_edit', jid=jid))
        old = jp.nama
        jp.nama = new_nama
        jp.deskripsi = request.form.get('deskripsi', '').strip()
        jp.kualifikasi = request.form.get('kualifikasi', '').strip()
        try:
            db.session.commit()
            log_act(session['user_id'], session['username'], 'EDIT_JOB', 'Edit: ' + old + ' -> ' + new_nama)
            flash('Pekerjaan berhasil diupdate!', 'success')
            return redirect(url_for('job_positions'))
        except Exception as ex:
            db.session.rollback()
            flash('Error: ' + str(ex), 'danger')
    content = job_form(jp)
    return render_template_string(base('Edit Pekerjaan', content, 'job_positions'))


@app.route('/job_positions/toggle/<jid>')
@role_req('root', 'superadmin', 'admin')
def job_toggle(jid):
    jp = JobPosition.query.get_or_404(jid)
    jp.is_active = not jp.is_active
    db.session.commit()
    log_act(session['user_id'], session['username'], 'TOGGLE_JOB', ('Aktifkan' if jp.is_active else 'Nonaktifkan') + ': ' + jp.nama)
    flash('Status pekerjaan diubah!', 'success')
    return redirect(url_for('job_positions'))


@app.route('/job_positions/delete/<jid>')
@role_req('root', 'superadmin', 'admin')
def job_delete(jid):
    jp = JobPosition.query.get_or_404(jid)
    used = Application.query.filter_by(pekerjaan=jp.nama).count()
    if used > 0:
        flash('Tidak bisa dihapus! Sudah digunakan oleh ' + str(used) + ' lamaran.', 'danger')
        return redirect(url_for('job_positions'))
    log_act(session['user_id'], session['username'], 'DELETE_JOB', 'Hapus: ' + jp.nama)
    db.session.delete(jp)
    db.session.commit()
    flash('Pekerjaan dihapus!', 'success')
    return redirect(url_for('job_positions'))


def job_form(jp=None):
    vals = {'nama': '', 'deskripsi': '', 'kualifikasi': ''}
    if jp:
        vals['nama'] = jp.nama or ''
        vals['deskripsi'] = jp.deskripsi or ''
        vals['kualifikasi'] = jp.kualifikasi or ''

    html = '<form method="POST" class="fi">'
    html += '<div class="cd"><div class="ch"><span><i class="fas fa-tags me-2"></i>Detail Pekerjaan</span></div><div class="cb"><div class="row g-3">'
    html += '<div class="col-12"><label class="fl">Nama Pekerjaan *</label><input type="text" name="nama" class="fc" value="' + vals['nama'] + '" required placeholder="Contoh: Staff Customer Service, Supervisor, Manager IT"></div>'
    html += '<div class="col-12"><label class="fl">Deskripsi Pekerjaan</label><textarea name="deskripsi" class="fc" rows="4" placeholder="Jelaskan tugas dan tanggung jawab utama...">' + vals['deskripsi'] + '</textarea></div>'
    html += '<div class="col-12"><label class="fl">Kualifikasi</label><textarea name="kualifikasi" class="fc" rows="4" placeholder="Persyaratan kandidat: pendidikan minimal, pengalaman, skill wajib, dll...">' + vals['kualifikasi'] + '</textarea></div>'
    html += '</div></div></div>'

    if jp:
        apps = Application.query.filter_by(pekerjaan=jp.nama).order_by(Application.created_at.desc()).limit(20).all()
        total_used = Application.query.filter_by(pekerjaan=jp.nama).count()
        html += '<div class="cd"><div class="ch"><span><i class="fas fa-users me-2"></i>Pelamar untuk posisi ini (' + str(total_used) + ')</span></div>'
        if apps:
            html += '<div class="trw"><table class="tbl"><thead><tr><th>#</th><th>NAMA</th><th>EMAIL</th><th>TELPON</th><th>TANGGAL</th><th>STATUS</th></tr></thead><tbody>'
            for idx, a in enumerate(apps, 1):
                sb = 'badge-s' if a.status == 'accepted' else 'badge-d' if a.status == 'rejected' else 'badge-teal' if a.status == 'to_ga' else 'badge-p'
                html += '<tr><td>' + str(idx) + '</td><td><a href="/applications/review/' + str(a.id) + '">' + a.nama_lengkap + '</a></td><td>' + (a.email or '-') + '</td><td>' + (a.no_telepon or '-') + '</td><td>' + fd(a.created_at.date()) + '</td><td><span class="badge ' + sb + '">' + a.status + '</span></td></tr>'
            html += '</tbody></table></div>'
        else:
            html += '<div class="cb text-center text-muted py-4"><i class="fas fa-inbox fa-2x mb-2 d-block" style="color:#DEE2E6"></i><small>Belum ada pelamar untuk posisi ini</small></div>'
        html += '</div>'

    html += '<div class="text-end"><button type="submit" class="btn btn-primary"><i class="fas fa-save me-1"></i>Simpan</button><a href="/job_positions" class="btn btn-outline-secondary ms-2">Batal</a></div></form>'
    return html

# ====================== INVENTORY ======================
ASSET_TBL = [
    ('scope', 'Scope'), ('jenis', 'Jenis'), ('merk', 'Merk'), ('type_barang', 'Type Barang'),
    ('foto_barang', 'Foto Barang'), ('tanggal_pembelian', 'Tgl Pembelian'), ('foto_nota', 'Foto Nota Pembelian'),
    ('code_number', 'Code Number'), ('serial_number', 'Serial Number'), ('sn_charger', 'SN Charger'),
    ('imei_1', 'IMEI 1'), ('imei_2', 'IMEI 2'), ('warna', 'Warna'), ('status', 'Status'),
    ('tanggal_penyerahan', 'Tgl Penyerahan'), ('ruangan', 'Ruangan'), ('project', 'Project'),
    ('jabatan', 'Jabatan'), ('pengguna', 'Pengguna'), ('updated_at', 'Last Update'),
    ('lain_lain', 'Lain-lain'), ('foto_lain', 'Foto Lain-lain'), ('keterangan', 'Keterangan')
]
ASSET_DATE_F = ('tanggal_pembelian', 'tanggal_penyerahan')
ASSET_STR_F = ('jenis', 'merk', 'type_barang', 'code_number', 'serial_number',
               'sn_charger', 'imei_1', 'imei_2', 'warna', 'status', 'ruangan', 'project', 'jabatan', 'pengguna')
ASSET_TXT_F = ('lain_lain', 'keterangan')
ASSET_IMG_F = ('foto_barang', 'foto_nota', 'foto_lain')

# ====================== CODE NUMBER AUTO-GENERATE ======================
ASSET_CODE_PREFIX = {
    'laptop': 'LP', 'notebook': 'LP', 'macbook': 'LP',
    'pc': 'PC', 'desktop': 'PC', 'komputer': 'PC',
    'hdd eksternal': 'HD', 'hdd external': 'HD', 'external hdd': 'HD',
    'harddisk': 'HD', 'hard disk': 'HD', 'ssd external': 'HD', 'ssd eksternal': 'HD',
    'loker': 'LK', 'locker': 'LK',
    'ethernet adapter': 'CL', 'converter lan': 'CL', 'usb lan': 'CL',
    'usb to lan': 'CL', 'lan adapter': 'CL', 'rj45': 'CL', 'usb to rj45': 'CL',
    'headset': 'HS', 'earphone': 'HS', 'earbuds': 'HS', 'headphone': 'HS',
    'mouse': 'MS',
    'smartphone': 'HP', 'handphone': 'HP',
    'flashdisk': 'FD', 'flash drive': 'FD', 'usb drive': 'FD',
    'keyboard': 'KB',
    'monitor': 'MN', 'lcd monitor': 'MN',
    'printer': 'PR',
    'scanner': 'SC',
    'speaker': 'SP',
    'webcam': 'WC',
    'projector': 'PJ', 'proyektor': 'PJ',
    'router': 'RT',
    'switch': 'SW', 'hub': 'SW',
    'access point': 'AP',
    'ups': 'UP', 'stavolt': 'UP', 'stabilizer': 'UP',
    'modem': 'MD',
    'kabel': 'CB', 'cable': 'CB',
    'charger': 'CH',
    'tablet': 'TB',
    'memory ram': 'RM', 'ram': 'RM',
    'ssd': 'SD',
    'gpu': 'GP', 'vga': 'GP',
    'motherboard': 'MB',
    'power supply': 'PS', 'psu': 'PS',
    'casing': 'CS',
}

def scope_list():
    return [o.value for o in OptionList.query.filter_by(category='scope').order_by(OptionList.value).all()]

def generate_asset_code(jenis):
    """Generate Code Number otomatis berdasarkan Jenis asset.
    Contoh: Laptop → PSGLP0001, PC → PSGPC0001, HDD Eksternal → PSGHD0001
    Logic: PSG + 2 huruf kode jenis + 4 digit urutan terakhir."""
    if not jenis:
        return ''
    jenis_lower = jenis.strip().lower()

    # 1. Exact match
    prefix = ASSET_CODE_PREFIX.get(jenis_lower)

    # 2. Partial/keyword match (cari key terpanjang yang cocok)
    if not prefix:
        best_match = ''
        best_len = 0
        for key, val in ASSET_CODE_PREFIX.items():
            if key in jenis_lower or jenis_lower in key:
                if len(key) > best_len:
                    best_match = val
                    best_len = len(key)
        prefix = best_match

    # 3. Fallback: ambil 2 huruf pertama jenis (hilangkan spasi)
    if not prefix:
        cleaned = jenis_lower.replace(' ', '').replace('-', '').replace('_', '')
        prefix = cleaned[:2].upper() if len(cleaned) >= 2 else 'XX'

    code_prefix = 'PSG' + prefix

    # Cari code_number terakhir dengan prefix yang sama
    last_asset = Asset.query.filter(
        Asset.code_number.like(code_prefix + '%'),
        Asset.code_number != None,
        Asset.code_number != ''
    ).order_by(Asset.code_number.desc()).first()

    next_num = 1
    if last_asset and last_asset.code_number:
        try:
            last_num = int(last_asset.code_number[-4:])
            next_num = last_num + 1
        except (ValueError, IndexError):
            next_num = 1

    return code_prefix + str(next_num).zfill(4)

def _sf(q, scope):
    if not scope or scope == 'all': return q
    return q.filter(db.or_(
        Asset.scope == scope,
        Asset.scope.startswith(scope + ','),
        Asset.scope.endswith(',' + scope),
        Asset.scope.contains(',' + scope + ',')
    ))

@app.route('/inventory')
@app.route('/inventory/scope/<sf>')
def inventory(sf='all'):
    if 'user_id' not in session: return redirect(url_for('login'))
    role = session.get('role')
    sl = scope_list()
    if sf == 'all':
        assets = Asset.query.order_by(Asset.created_at.desc()).all()
    elif sf in sl:
        assets = _sf(Asset.query.order_by(Asset.created_at.desc()), sf).all()
    else:
        assets = Asset.query.order_by(Asset.created_at.desc()).all(); sf = 'all'
    ce = role in ('root', 'superadmin', 'admin')

    # === TABS ===
    tabs = '<ul class="nav nav-tabs mb-3" style="flex-wrap:wrap;gap:2px">'
    tabs += '<li class="nav-item"><a class="nav-link ' + ('active' if sf == 'all' else '') + '" href="/inventory"><i class="fas fa-th-list me-1"></i>Semua (' + str(Asset.query.count()) + ')</a></li>'
    for s in sl:
        ic = {'IT': 'fa-laptop', 'GA': 'fa-building', 'HR': 'fa-users', 'FINANCE': 'fa-coins', 'OPERATIONAL': 'fa-cogs', 'MARKETING': 'fa-bullhorn'}.get(s.upper(), 'fa-folder')
        c = _sf(Asset.query, s).count()
        tabs += '<li class="nav-item"><a class="nav-link ' + ('active' if sf == s else '') + '" href="/inventory/scope/' + s + '"><i class="fas ' + ic + ' me-1"></i>' + s + ' <span class="badge bg-secondary ms-1" style="font-size:9px">' + str(c) + '</span></a></li>'
    tabs += '</ul>'

    # === BUTTONS ===
    btns = ''
    if ce:
        btns = '<div class="d-flex gap-1 flex-wrap">'
        btns += '<a href="/inventory/add" class="btn btn-primary btn-sm"><i class="fas fa-plus me-1"></i>Tambah</a>'
        btns += '<button class="btn btn-outline-success btn-sm" onclick="document.getElementById(\'impA\').click()"><i class="fas fa-file-import me-1"></i>Import</button>'
        btns += '<a href="/inventory/export/csv' + ('?scope=' + sf if sf != 'all' else '') + '" class="btn btn-outline-primary btn-sm"><i class="fas fa-file-csv me-1"></i>CSV</a>'
        btns += '<a href="/inventory/export/xls' + ('?scope=' + sf if sf != 'all' else '') + '" class="btn btn-outline-primary btn-sm"><i class="fas fa-file-excel me-1"></i>XLS</a>'
        btns += '<a href="/inventory/template" class="btn btn-outline-secondary btn-sm"><i class="fas fa-download me-1"></i>Template</a>'
        btns += '<button class="btn btn-outline-danger btn-sm" onclick="batchDel()"><i class="fas fa-trash me-1"></i>Hapus</button>'
        btns += '<a href="/inventory/manage_scope" class="btn btn-outline-info btn-sm"><i class="fas fa-cogs me-1"></i>Scope</a>'
        btns += '<a href="/inventory/match_holder" class="btn btn-accent btn-sm"><i class="fas fa-link me-1"></i>Sinkron Pemegang</a>'
        btns += '</div><input type="file" id="impA" accept=".csv,.xlsx" style="display:none" onchange="impF(this)">'

    # === TABLE ===
    rows = ''
    for i, a in enumerate(assets, 1):
        chk = '<input type="checkbox" class="form-check-input fci" name="as" value="' + str(a.id) + '">' if ce else ''
        # Logika warna badge untuk status baru
        if a.status == 'USED':
            sb = 'badge-s' # Hijau (Terpakai)
        elif a.status == 'RISK':
            sb = 'badge-d' # Merah (Rusak)
        elif a.status == 'BORROWED':
            sb = 'badge-i' # Biru (Dipinjam)
        else: # UNUSED atau lainnya
            sb = 'badge-g' # Abu-abu
        # Scope badges (multi)
        scopes = [s.strip() for s in (a.scope or '').split(',') if s.strip()]
        sc_badges = ''.join('<span class="badge badge-teal me-1" style="font-size:10px">' + s + '</span>' for s in scopes) or '<span style="color:var(--g5)">-</span>'
        def fth(fp):
            if fp: return '<a href="/uploads/' + fp + '" target="_blank"><img src="/uploads/' + fp + '" style="width:34px;height:34px;object-fit:cover;border-radius:6px;border:1px solid var(--g3)" ' + ONERR_HIDE + '></a>'
            return '<span style="color:var(--g5);font-size:11px">-</span>'
        def mono(v):
            s = str(v or ''); return '<span title="' + hesc(s) + '" style="font-family:monospace;font-size:11px">' + (s[:18] + '...' if len(s) > 18 else s) + '</span>'
        lu = a.updated_at.strftime('%d/%m/%Y %H:%M') if a.updated_at else '-'
        eb = ''
        if ce:
            eb = '<div class="btn-group btn-group-sm">'
            eb += '<a href="/inventory/view/' + str(a.id) + '" class="btn btn-outline-info" title="Lihat"><i class="fas fa-eye"></i></a>'
            eb += '<a href="/inventory/edit/' + str(a.id) + '" class="btn btn-outline-primary" title="Edit"><i class="fas fa-edit"></i></a>'
            # Tombol Serah Terima dipindah ke menu Pemegang Asset
            eb += '<a href="#" onclick="cfd(\'/inventory/delete/' + str(a.id) + '\')" class="btn btn-outline-danger" title="Hapus"><i class="fas fa-trash"></i></a>'
            eb += '</div>'
        rows += '<tr><td>' + chk + '</td><td class="text-center">' + str(i) + '</td>'
        rows += '<td>' + sc_badges + '</td>'
        rows += '<td>' + (a.jenis or '') + '</td><td>' + (a.merk or '') + '</td><td>' + (a.type_barang or '') + '</td>'
        rows += '<td class="text-center">' + fth(a.foto_barang) + '</td>'
        rows += '<td>' + fd(a.tanggal_pembelian) + '</td>'
        rows += '<td class="text-center">' + fth(a.foto_nota) + '</td>'
        rows += '<td>' + mono(a.code_number) + '</td><td>' + mono(a.serial_number) + '</td><td>' + mono(a.sn_charger) + '</td>'
        rows += '<td style="font-family:monospace;font-size:11px">' + (a.imei_1 or '') + '</td>'
        rows += '<td style="font-family:monospace;font-size:11px">' + (a.imei_2 or '') + '</td>'
        rows += '<td>' + (a.warna or '') + '</td>'
        rows += '<td><span class="badge ' + sb + '">' + (a.status or '') + '</span></td>'
        rows += '<td>' + fd(a.tanggal_penyerahan) + '</td>'
        rows += '<td>' + (a.ruangan or '') + '</td><td>' + (a.project or '') + '</td>'
        rows += '<td>' + (a.jabatan or '') + '</td><td>' + (a.pengguna or '') + '</td>'
        rows += '<td style="font-size:11px;color:var(--g5);white-space:nowrap">' + lu + '</td>'
        rows += '<td style="max-width:70px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="' + hesc(a.lain_lain) + '">' + (a.lain_lain or '') + '</td>'
        rows += '<td class="text-center">' + fth(a.foto_lain) + '</td>'
        rows += '<td style="max-width:90px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="' + hesc(a.keterangan) + '">' + (a.keterangan or '') + '</td>'
        rows += '<td><div style="min-width:120px">' + eb + '</div></td></tr>'

    ths = '<th style="width:28px"><input type="checkbox" class="form-check-input fci" onclick="tga(this,\'as\')"></th><th class="text-center" style="width:35px">No</th>'
    for f2, l in ASSET_TBL: ths += '<th>' + l + '</th>'
    ths += '<th>Aksi</th>'

    content = tabs
    content += '<div class="cd"><div class="ch"><span><i class="fas fa-boxes me-2"></i>Inventory Asset (' + str(len(assets)) + ')</span><div class="d-flex gap-2 flex-wrap">' + btns + '</div></div>'
    content += '<div class="p-2 border-bottom"><div class="sbx" style="max-width:300px"><i class="fas fa-search"></i><input type="text" class="fc" placeholder="Cari asset..." id="sI" onkeyup="searchTable(\'sI\')"></div></div>'
    content += '<div class="trw" style="max-height:72vh"><table class="tbl"><thead><tr>' + ths + '</tr></thead><tbody>' + rows + '</tbody></table></div></div>'
    content += '<div class="modal fade" id="bcMod" tabindex="-1"><div class="modal-dialog"><div class="modal-content mo"><div class="modal-header mh"><h6 class="modal-title"><i class="fas fa-qrcode me-2"></i>Scan Barcode</h6><button type="button" class="btn-close" data-bs-dismiss="modal"></button></div><div class="modal-body text-center"><div id="bcRdr" style="width:100%"></div><input type="text" id="bcRes" class="fc mt-2" placeholder="Hasil scan..." readonly></div><div class="modal-footer"><button type="button" class="btn btn-outline-secondary btn-sm" data-bs-dismiss="modal">Tutup</button><button type="button" class="btn btn-primary btn-sm" onclick="applyBc()">Terapkan</button></div></div></div></div>'
    content += '''<script src="https://unpkg.com/html5-qrcode@2.3.8/html5-qrcode.min.js"></script>
    <script>
    var bcT=null,bcI=null;
    function openBc(tid){bcT=tid;document.getElementById("bcRes").value="";new bootstrap.Modal(document.getElementById("bcMod")).show();setTimeout(startBc,400)}
    function startBc(){if(bcI)try{bcI.stop()}catch(e){}bcI=new Html5Qrcode("bcRdr");bcI.start({facingMode:"environment"},{fps:10,qrbox:{width:250,height:100},formatsToSupport:[0,1,2,3,4,5,6,7,8,9,10,11,12,13,14]},function(d){document.getElementById("bcRes").value=d;try{bcI.stop()}catch(e){}},function(){})}
    function applyBc(){if(!bcT||!document.getElementById("bcRes").value)return;var el=document.getElementById(bcT);if(el)el.value=document.getElementById("bcRes").value;bootstrap.Modal.getInstance(document.getElementById("bcMod")).hide();try{bcI.stop()}catch(e){}}
    document.getElementById("bcMod").addEventListener("hidden.bs.modal",function(){try{if(bcI)bcI.stop()}catch(e){}});
    function impF(el){var f=el.files[0];if(!f)return;var fd=new FormData();fd.append("file",f);fetch("/inventory/import",{method:"POST",body:fd}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}
    function batchDel(){var ids=[];document.querySelectorAll("input[name=as]:checked").forEach(function(c){ids.push(c.value)});if(!ids.length){alert("Pilih data dulu!");return}if(confirm("Hapus "+ids.length+" data?"))fetch("/inventory/batch_delete",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({ids:ids})}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}
    </script>'''
    return render_template_string(base('Inventory Asset', content, 'inventory'))


# ---------- VIEW ----------
@app.route('/inventory/view/<aid>')
def asset_view(aid):
    if 'user_id' not in session: return redirect(url_for('login'))
    a = Asset.query.get_or_404(aid)
    def fimg(fp):
        if fp: return '<a href="/uploads/' + fp + '" target="_blank"><img src="/uploads/' + fp + '" style="max-width:200px;max-height:200px;object-fit:cover;border-radius:10px;border:1px solid var(--g3)" ' + ONERR_HIDE + '></a>'
        return '<span class="text-muted">Tidak ada</span>'
    info = ''
    for f2, l in ASSET_TBL:
        if f2 in ASSET_IMG_F: val = fimg(getattr(a, f2))
        elif f2 == 'updated_at': val = a.updated_at.strftime('%d/%m/%Y %H:%M:%S') if a.updated_at else '-'
        elif f2 == 'scope':
            scopes = [s.strip() for s in (a.scope or '').split(',') if s.strip()]
            val = ''.join('<span class="badge badge-teal me-1">' + s + '</span>' for s in scopes) or '-'
        elif f2 in ASSET_DATE_F: val = fd(getattr(a, f2))
        else: val = str(getattr(a, f2) or '-')
        info += '<tr><td width="200" style="background:var(--g1);font-weight:600;font-size:12px;white-space:nowrap">' + l + '</td><td style="font-size:13px">' + val + '</td></tr>'
    content = '<div class="row g-3"><div class="col-lg-8"><div class="cd"><div class="ch"><span><i class="fas fa-boxes me-2"></i>Detail Asset</span><a href="/inventory" class="btn btn-outline-secondary btn-sm"><i class="fas fa-arrow-left me-1"></i>Kembali</a></div>'
    content += '<div class="trw"><table class="tbl">' + info + '</table></div></div></div>'
    hos = AssetHandover.query.filter_by(asset_id=a.id).order_by(AssetHandover.created_at.desc()).all()
    if hos:
        content += '<div class="col-lg-4"><div class="cd"><div class="ch">Riwayat Serah Terima</div><div class="trw"><table class="tbl"><thead><tr><th>Tanggal</th><th>Status</th><th>Aksi</th></tr></thead><tbody>'
        for h in hos:
            ok = h.admin_signed and h.it_signed and h.manager_signed and h.user_signed
            content += '<tr><td style="font-size:11px">' + (h.created_at.strftime('%d/%m/%Y') if h.created_at else '-') + '</td><td>' + ('<span class="badge badge-s">Lengkap</span>' if ok else '<span class="badge badge-w">Sebagian</span>') + '</td><td><a href="/inventory/print_handover/' + str(h.id) + '" target="_blank" class="btn btn-outline-primary btn-sm" style="padding:2px 8px"><i class="fas fa-print"></i></a></td></tr>'
        content += '</tbody></table></div></div></div>'
    content += '</div>'
    return render_template_string(base('Detail Asset', content, 'inventory'))


# ---------- MANAGE SCOPE ----------
@app.route('/inventory/manage_scope')
@role_req('root', 'superadmin', 'admin')
def manage_scope():
    scopes = OptionList.query.filter_by(category='scope').order_by(OptionList.value).all()
    rows = ''
    for i, s in enumerate(scopes, 1):
        c = _sf(Asset.query, s.value).count()
        rows += '<tr><td>' + str(i) + '</td><td><strong>' + s.value + '</strong></td><td class="text-center"><span class="badge badge-i">' + str(c) + '</span></td>'
        rows += '<td><div class="btn-group btn-group-sm"><button class="btn btn-outline-primary btn-sm" onclick="editSc(' + str(s.id) + ',\'' + hesc(s.value) + '\')"><i class="fas fa-edit"></i></button><a href="#" onclick="cfd(\'/inventory/delete_scope/' + str(s.id) + '\')" class="btn btn-outline-danger btn-sm"><i class="fas fa-trash"></i></a></div></td></tr>'
    content = '<div class="cd"><div class="ch"><span><i class="fas fa-cogs me-2"></i>Kelola Scope</span></div><div class="cb">'
    content += '<div class="alert al-i mb-3"><i class="fas fa-info-circle me-2"></i>Scope bisa dipilih lebih dari satu saat add/edit asset. Satu asset bisa muncul di beberapa sub-menu sekaligus tanpa duplikasi data.</div>'
    content += '<form method="POST" action="/inventory/add_scope" class="d-flex gap-2 mb-3"><input type="text" name="sn" class="fc" placeholder="Nama scope baru..." style="max-width:350px" required><button type="submit" class="btn btn-primary btn-sm"><i class="fas fa-plus me-1"></i>Tambah</button></form>'
    content += '<div class="trw"><table class="tbl"><thead><tr><th>#</th><th>NAMA</th><th class="text-center">JUMLAH ASSET</th><th>AKSI</th></tr></thead><tbody>' + rows + '</tbody></table></div></div></div>'
    content += '<script>function editSc(id,old){var n=prompt("Edit scope:",old);if(n&&n!==old)fetch("/inventory/edit_scope",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({id:id,value:n})}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}</script>'
    return render_template_string(base('Kelola Scope', content, 'inventory'))

@app.route('/inventory/add_scope', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def add_scope():
    n = request.form.get('sn', '').strip()
    if not n: flash('Kosong!', 'danger'); return redirect(url_for('manage_scope'))
    if OptionList.query.filter_by(category='scope', value=n).first(): flash('Sudah ada!', 'warning'); return redirect(url_for('manage_scope'))
    db.session.add(OptionList(category='scope', value=n)); db.session.commit()
    log_act(session['user_id'], session['username'], 'ADD_SCOPE', n); flash('Scope "' + n + '" ditambahkan!', 'success')
    return redirect(url_for('manage_scope'))

@app.route('/inventory/edit_scope', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def edit_scope():
    d = request.json; s = OptionList.query.get(d.get('id')); nv = d.get('value', '').strip()
    if not s or not nv: return jsonify({'ok': False, 'msg': 'Invalid'})
    if OptionList.query.filter_by(category='scope', value=nv).first(): return jsonify({'ok': False, 'msg': 'Sudah ada'})
    old = s.value
    # Update scope field di semua asset yang mengandung scope lama
    all_assets = Asset.query.filter(Asset.scope.contains(old)).all()
    for a in all_assets:
        parts = [p.strip() for p in (a.scope or '').split(',') if p.strip()]
        parts = [nv if p == old else p for p in parts]
        a.scope = ','.join(parts)
    s.value = nv; db.session.commit()
    log_act(session['user_id'], session['username'], 'EDIT_SCOPE', old + ' -> ' + nv)
    return jsonify({'ok': True})

@app.route('/inventory/delete_scope/<sid>')
@role_req('root', 'superadmin', 'admin')
def delete_scope(sid):
    s = OptionList.query.get_or_404(sid)
    # Hapus scope dari semua asset yang mengandungnya
    all_assets = Asset.query.filter(Asset.scope.contains(s.value)).all()
    for a in all_assets:
        parts = [p.strip() for p in (a.scope or '').split(',') if p.strip() and p.strip() != s.value]
        a.scope = ','.join(parts)
    log_act(session['user_id'], session['username'], 'DEL_SCOPE', s.value)
    db.session.delete(s); db.session.commit()
    flash('Scope dihapus!', 'success'); return redirect(url_for('manage_scope'))


# ---------- ADD / EDIT ----------
@app.route('/inventory/add', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def asset_add():
    if request.method == 'POST':
        a = Asset()
        for f2 in ASSET_STR_F + ASSET_TXT_F: setattr(a, f2, request.form.get(f2, ''))
        for f2 in ASSET_DATE_F:
            v = request.form.get(f2, '')
            setattr(a, f2, datetime.datetime.strptime(v, '%Y-%m-%d').date() if v else None)
        # Scope: gabungkan checkbox yang dicentang
        scopes = request.form.getlist('scopes')
        a.scope = ','.join([s.strip() for s in scopes if s.strip()])
        for ff in ASSET_IMG_F: setattr(a, ff, up_file(request.files.get(ff), 'assets'))
        db.session.add(a)
        try:
            db.session.commit(); flash('Asset ditambahkan!', 'success')
            log_act(session['user_id'], session['username'], 'ADD_ASSET', a.merk + ' ' + a.type_barang)
            return redirect(url_for('inventory'))
        except Exception as ex: db.session.rollback(); flash('Error: ' + str(ex), 'danger')
    return render_template_string(base('Tambah Asset', _asset_form(None), 'inventory'))

@app.route('/inventory/edit/<aid>', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def asset_edit(aid):
    a = Asset.query.get_or_404(aid)
    if request.method == 'POST':
        # Simpan data lama sebelum update
        old_pengguna = a.pengguna
        
        # Update field string & text
        for f2 in ASSET_STR_F + ASSET_TXT_F: 
            setattr(a, f2, request.form.get(f2, ''))
        
        # Update field tanggal
        for f2 in ASSET_DATE_F:
            v = request.form.get(f2, '')
            setattr(a, f2, datetime.datetime.strptime(v, '%Y-%m-%d').date() if v else None)
        
        # Update Scope (checkbox)
        scopes = request.form.getlist('scopes')
        a.scope = ','.join([s.strip() for s in scopes if s.strip()])
        
        # Upload file baru (jika ada)
        for ff in ASSET_IMG_F:
            nf = request.files.get(ff)
            if nf: 
                setattr(a, ff, up_file(nf, 'assets', getattr(a, ff) or ''))
        
        a.updated_at = datetime.datetime.utcnow()
        
        try:
            db.session.commit()
            
            # Logika sync ke Pemegang Asset jika pengguna kosong
            if old_pengguna and not a.pengguna:
                _release_asset_from_holder(a)
                db.session.commit()
                flash('Asset diupdate! Data SN di Pemegang Asset otomatis dilepas.', 'success')
            else:
                flash('Asset diupdate!', 'success')
            
            log_io(
                uid=session['user_id'], uname=session['username'],
                action='EDIT_ASSET',
                io_type='DATA_TRANSFER',
                io_source='Form Edit Inventory (ID: {}, code: {}, SN: {})'.format(
                    aid, a.code_number or '-', a.serial_number or '-'),
                io_target='Tabel Asset',
                extra={'asset_id': aid, 'code_number': a.code_number or '-', 'serial_number': a.serial_number or '-'}
            )
            log_act(session['user_id'], session['username'], 'EDIT_ASSET', 'Edit: ' + (a.merk or '') + ' ' + (a.type_barang or ''))
            
            return redirect(url_for('inventory'))
            
        except Exception as ex:
            db.session.rollback()
            flash('Error: ' + str(ex), 'danger')
            return redirect(url_for('inventory'))

    # Jika request GET, tampilkan form
    return render_template_string(base('Edit Asset', _asset_form(a), 'inventory'))

@app.route('/inventory/delete/<aid>')
@role_req('root', 'superadmin', 'admin')
def asset_delete(aid):
    # Menggunakan db.session.get() untuk menghilangkan LegacyWarning (SQLAlchemy 2.0 style)
    a = db.session.get(Asset, aid)
    if not a:
        flash('Asset tidak ditemukan!', 'danger')
        return redirect(url_for('inventory'))
    
    asset_info = (a.merk or '') + ' ' + (a.type_barang or '')
    
    try:
        # 1. Hapus file fisik foto
        for ff in ASSET_IMG_F:
            fp_val = getattr(a, ff)
            if fp_val:
                del_file(fp_val)
        
        # 2. Hapus Riwayat Serah Terima (Wajib agar tidak error FK)
        AssetHandover.query.filter_by(asset_id=a.id).delete()
        
        # 3. Lepaskan SN dari Pemegang Asset (Sinkronisasi)
        _release_asset_from_holder(a)
        
        # 4. Hapus Asset dari Database
        db.session.delete(a)
        db.session.commit()
        
        flash('Asset berhasil dihapus!', 'success')
        log_act(session['user_id'], session['username'], 'DEL_ASSET', 'Hapus: ' + asset_info)
        
    except Exception as ex:
        db.session.rollback()
        flash('GAGAL HAPUS: ' + str(ex), 'danger')
        print("ERROR DELETE ASSET:", str(ex))
    
    return redirect(url_for('inventory'))


def _asset_form(a=None):
    v = {}
    if a:
        for c in Asset.__table__.columns:
            val = getattr(a, c.name)
            if isinstance(val, datetime.date): val = fd(val)
            elif isinstance(val, datetime.datetime): val = val.strftime('%d/%m/%Y %H:%M') if val else ''
            else: val = str(val or '')
            v[c.name] = val
    else:
        for f2 in ASSET_STR_F + ASSET_TXT_F + ASSET_DATE_F: v[f2] = ''

    # Parse scope yang sudah tersimpan
    current_scopes = [s.strip() for s in (v.get('scope', '') or '').split(',') if s.strip()]

    sl = scope_list()
    st_map = {
        'USED': 'USED (Terpakai)', 
        'UNUSED': 'UNUSED (Tidak Terpakai)', 
        'RISK': 'RISK (Rusak)', 
        'BORROWED': 'BORROWED (Dipinjam)'
    }
    sto = '<option value="">- Pilih Status -</option>'
    for k, l in st_map.items():
        sel = 'selected' if v.get('status') == k else ''
        sto += '<option value="' + k + '" ' + sel + '>' + l + '</option>'

    def bc_btn(fid):
        return '<button type="button" class="btn btn-outline-primary" onclick="openBc(\'' + fid + '\')" title="Scan Barcode"><i class="fas fa-qrcode"></i></button>'
    def fpv(ff, fl):
        h = '<div class="col-md-4"><label class="fl">' + fl + '</label><input type="file" name="' + ff + '" class="fc" accept="image/*,.pdf">'
        if a and getattr(a, ff):
            fp = getattr(a, ff)
            if fp.lower().endswith('.pdf'): h += '<a href="/uploads/' + fp + '" target="_blank" class="btn btn-sm btn-outline-primary mt-1"><i class="fas fa-file-pdf me-1"></i>Lihat PDF</a>'
            else: h += '<div class="mt-2"><img src="/uploads/' + fp + '" style="max-height:90px;border-radius:8px;border:1px solid var(--g3)" ' + ONERR_HIDE + '></div>'
        h += '</div>'; return h

    h = '<form method="POST" enctype="multipart/form-data" class="fi" id="aForm">'

    # === INFO ASSET ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-info-circle me-2"></i>Info Asset</span></div><div class="cb"><div class="row g-3">'

    # --- SCOPE MULTI-SELECT CHECKBOXES ---
    h += '<div class="col-md-12"><label class="fl">Scope * <small class="text-muted">(pilih lebih dari satu)</small></label>'
    h += '<div class="d-flex flex-wrap gap-3 align-items-center" id="scopeChecks">'
    for s in sl:
        chk = 'checked' if s in current_scopes else ''
        h += '<div class="form-check mb-0"><input type="checkbox" name="scopes" value="' + hesc(s) + '" class="form-check-input fci" id="sc_' + s.replace(' ', '_') + '" ' + chk + '><label class="form-check-label" for="sc_' + s.replace(' ', '_') + '">' + hesc(s) + '</label></div>'
    h += '</div>'
    h += '<div class="input-group mt-1" style="max-width:280px"><input type="text" id="newScope" class="fc" placeholder="Tambah scope baru...">'
    h += '<button type="button" class="btn btn-outline-primary" onclick="addNewScope()"><i class="fas fa-plus"></i></button></div></div>'

    # --- JENIS DROPDOWN ---
    h += '<div class="col-md-3"><label class="fl">Jenis *</label><div class="input-group"><select name="jenis" class="fs" id="selJenis" onchange="loadMerk();loadNextCode()"><option value="">- Pilih Jenis -</option></select><button type="button" class="btn btn-outline-primary" onclick="addOpt(\'jenis\')"><i class="fas fa-plus"></i></button></div></div>'
    # --- MERK DROPDOWN ---
    h += '<div class="col-md-3"><label class="fl">Merk</label><div class="input-group"><select name="merk" class="fs" id="selMerk" onchange="loadType()"><option value="">- Pilih Merk -</option></select><button type="button" class="btn btn-outline-primary" onclick="addOpt(\'merk\')"><i class="fas fa-plus"></i></button></div></div>'
    # --- TYPE DROPDOWN ---
    h += '<div class="col-md-3"><label class="fl">Type Barang</label><div class="input-group"><select name="type_barang" class="fs" id="selType"><option value="">- Pilih Type -</option></select><button type="button" class="btn btn-outline-primary" onclick="addOpt(\'type_barang\')"><i class="fas fa-plus"></i></button></div></div>'

    h += '<div class="col-md-3"><label class="fl">Warna</label><input type="text" name="warna" class="fc" value="' + hesc(v.get('warna', '')) + '"></div>'
    h += '<div class="col-md-3"><label class="fl">Status</label><select name="status" class="fs">' + sto + '</select></div>'
    h += '<div class="col-md-3"><label class="fl">Tgl Pembelian</label><input type="date" name="tanggal_pembelian" class="fc" value="' + v.get('tanggal_pembelian', '') + '"></div>'
    h += '<div class="col-md-3"><label class="fl">Tgl Penyerahan</label><input type="date" name="tanggal_penyerahan" class="fc" value="' + v.get('tanggal_penyerahan', '') + '"></div>'
    h += '</div></div></div>'

    # === BARCODE ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-barcode me-2"></i>Identifikasi & Barcode</span></div><div class="cb"><div class="row g-3">'
    for bf, bl in [('code_number', 'Code Number'), ('serial_number', 'Serial Number'), ('sn_charger', 'SN Charger'), ('imei_1', 'IMEI 1'), ('imei_2', 'IMEI 2')]:
        fid = 'f_' + bf
        if bf == 'code_number':
            is_edit = bool(v.get('code_number', '').strip())
            bg = '' if is_edit else 'background:var(--g1)'
            ph = '' if is_edit else ' placeholder="Otomatis saat pilih Jenis..."'
            auto_icon = ' <i class="fas fa-magic text-warning" style="font-size:10px" title="Otomatis dari Jenis"></i>' if not is_edit else ''
            h += '<div class="col-md-6"><label class="fl">' + auto_icon + bl + '</label><div class="input-group"><input type="text" name="' + bf + '" class="fc" id="' + fid + '" value="' + hesc(v.get(bf, '')) + '" style="font-family:monospace;' + bg + '"' + ph + '>' + bc_btn(fid) + '</div></div>'
        else:
            h += '<div class="col-md-6"><label class="fl">' + bl + '</label><div class="input-group"><input type="text" name="' + bf + '" class="fc" id="' + fid + '" value="' + hesc(v.get(bf, '')) + '" style="font-family:monospace">' + bc_btn(fid) + '</div></div>'
    h += '</div></div></div>'

    # === PENGGUNA ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-user me-2"></i>Pengguna</span><small class="text-muted" style="font-size:11px">Ketik nama karyawan, Project & Jabatan auto-isi</small></div><div class="cb"><div class="row g-3">'
    h += '<div class="col-md-3"><label class="fl">Pengguna</label><div class="input-group"><input type="text" name="pengguna" class="fc" id="fPengguna" value="' + hesc(v.get('pengguna', '')) + '" placeholder="Ketik nama..." oninput="searchEmp(this.value)" onblur="setTimeout(function(){document.getElementById(\'empList\').style.display=\'none\'},300)" autocomplete="off"><div class="position-relative" style="flex:1;min-width:250px"><div id="empList" class="dm" style="display:none;position:absolute;top:100%;left:0;right:0;z-index:1070;max-height:200px;overflow:auto;background:#fff;border:1px solid var(--g3);border-radius:8px;box-shadow:var(--ch)"></div></div></div></div>'
    h += '<div class="col-md-3"><label class="fl">Ruangan</label><input type="text" name="ruangan" class="fc" id="fRuangan" value="' + hesc(v.get('ruangan', '')) + '" placeholder="Auto dari Pemegang / ketik manual"></div>'
    h += '<div class="col-md-3"><label class="fl">Project</label><input type="text" name="project" class="fc" id="fProject" value="' + hesc(v.get('project', '')) + '" style="background:var(--g1)"></div>'
    h += '<div class="col-md-3"><label class="fl">Jabatan</label><input type="text" name="jabatan" class="fc" id="fJabatan" value="' + hesc(v.get('jabatan', '')) + '" style="background:var(--g1)" readonly></div>'
    h += '</div></div></div>'

    # === LAIN-LAIN ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-sticky-note me-2"></i>Lain-lain & Keterangan</span></div><div class="cb"><div class="row g-3">'
    h += '<div class="col-12"><label class="fl">Lain-lain</label><textarea name="lain_lain" class="fc" rows="2">' + hesc(v.get('lain_lain', '')) + '</textarea></div>'
    h += '<div class="col-12"><label class="fl">Keterangan</label><textarea name="keterangan" class="fc" rows="2">' + hesc(v.get('keterangan', '')) + '</textarea></div>'
    h += '</div></div></div>'

    # === UPLOAD ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-image me-2"></i>Upload File</span></div><div class="cb"><div class="row g-3">'
    h += fpv('foto_barang', 'Foto Barang') + fpv('foto_nota', 'Foto Nota Pembelian') + fpv('foto_lain', 'Foto Lain-lain')
    h += '</div></div></div>'

    h += '<div class="text-end"><button type="submit" class="btn btn-primary"><i class="fas fa-save me-1"></i>Simpan</button><a href="/inventory" class="btn btn-outline-secondary ms-2">Batal</a></div></form>'

    # === JS ===
    h += '''<script>
    function loadJenis(sel){fetch("/api/asset_jenis").then(function(r){return r.json()}).then(function(d){var s=document.getElementById("selJenis");s.innerHTML='<option value="">- Pilih Jenis -</option>';d.forEach(function(v){s.innerHTML+='<option value="'+v+'">'+v+'</option>'});if(sel)s.value=sel;loadMerk()})}
    function loadMerk(){var j=document.getElementById("selJenis").value;var sel=document.getElementById("selMerk").getAttribute("data-sel")||"";fetch("/api/asset_merk?jenis="+encodeURIComponent(j)).then(function(r){return r.json()}).then(function(d){var s=document.getElementById("selMerk");s.innerHTML='<option value="">- Pilih Merk -</option>';d.forEach(function(v){s.innerHTML+='<option value="'+v+'">'+v+'</option>'});if(sel)s.value=sel;loadType()})}
    function loadType(){var j=document.getElementById("selJenis").value;var m=document.getElementById("selMerk").value;var sel=document.getElementById("selType").getAttribute("data-sel")||"";fetch("/api/asset_type?jenis="+encodeURIComponent(j)+"&merk="+encodeURIComponent(m)).then(function(r){return r.json()}).then(function(d){var s=document.getElementById("selType");s.innerHTML='<option value="">- Pilih Type -</option>';d.forEach(function(v){s.innerHTML+='<option value="'+v+'">'+v+'</option>'});if(sel)s.value=sel})}
    function addOpt(field){var lbl={'jenis':'Jenis','merk':'Merk','type_barang':'Type Barang'};var val=prompt("Tambah "+lbl[field]+":");if(!val)return;var body={field:field,value:val};if(field==='merk')body.jenis=document.getElementById("selJenis").value;if(field==='type_barang'){body.jenis=document.getElementById("selJenis").value;body.merk=document.getElementById("selMerk").value}fetch("/api/asset_add_opt",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(body)}).then(function(r){return r.json()}).then(function(d){if(d.ok){if(field==='jenis'){loadJenis(val);setTimeout(function(){loadNextCode()},300)}else if(field==='merk')loadMerk();else loadType()}else alert(d.msg||"Gagal")})}
    function loadNextCode(){var existing=document.getElementById("f_code_number").value.trim();if(existing){return}var j=document.getElementById("selJenis").value;if(!j){document.getElementById("f_code_number").value="";return}fetch("/api/asset_next_code?jenis="+encodeURIComponent(j)).then(function(r){return r.json()}).then(function(d){if(d.code){document.getElementById("f_code_number").value=d.code}}).catch(function(){});}
    function addNewScope(){var val=document.getElementById("newScope").value.trim();if(!val)return;fetch("/api/add_option",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({category:"scope",value:val})}).then(function(r){return r.json()}).then(function(d){if(d.ok){var box=document.getElementById("scopeChecks");var chk=document.createElement("div");chk.className="form-check mb-0";chk.innerHTML='<input type="checkbox" name="scopes" value="'+val+'" class="form-check-input fci" checked id="sc_'+val.replace(/ /g,'_')+'"><label class="form-check-label" for="sc_'+val.replace(/ /g,'_')+'">'+val+'</label>';box.appendChild(chk);document.getElementById("newScope").value=""}else alert("Gagal")})}
    var empTimer=null;function searchEmp(q){clearTimeout(empTimer);if(q.length<2){document.getElementById("empList").style.display="none";return}empTimer=setTimeout(function(){fetch("/api/emp_search?q="+encodeURIComponent(q)).then(function(r){return r.json()}).then(function(d){var el=document.getElementById("empList");if(!d.length){el.style.display="none";return}el.innerHTML="";d.forEach(function(e){var item=document.createElement("div");item.style.cssText="padding:8px 12px;cursor:pointer;font-size:13px;border-bottom:1px solid var(--g2)";var ruInfo=e.ruangan?' - '+e.ruangan:'';item.innerHTML='<strong>'+e.nama+'</strong> <span style="color:var(--g5);font-size:11px">('+(e.nik||'-')+')</span><br><span style="color:var(--g7);font-size:11px">'+e.project+' - '+e.jabatan+ruInfo+'</span>';item.onmousedown=function(ev){ev.preventDefault();document.getElementById("fPengguna").value=e.nama;document.getElementById("fProject").value=e.project;document.getElementById("fJabatan").value=e.jabatan;if(e.ruangan)document.getElementById("fRuangan").value=e.ruangan;document.getElementById("empList").style.display="none"};item.onmouseover=function(){this.style.background="var(--g1)"};item.onmouseout=function(){this.style.background="#fff"};el.appendChild(item)});el.style.display="block"})},300)}
    loadJenis(''' + ("'" + v.get('jenis', '') + "'" if v.get('jenis') else '') + ''');
    ''' + ('document.getElementById("selMerk").setAttribute("data-sel","' + v.get('merk', '') + '");' if v.get('merk') else '') + '''
    ''' + ('document.getElementById("selType").setAttribute("data-sel","' + v.get('type_barang', '') + '");' if v.get('type_barang') else '') + '''
    </script>'''
    return h


# ---------- HANDOVER ----------
@app.route('/inventory/handover/<aid>', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def asset_handover(aid):
    a = Asset.query.get_or_404(aid)
    if request.method == 'POST':
        h = AssetHandover(
            asset_id=a.id, scope=a.scope,
            pengguna=a.pengguna or request.form.get('pengguna', ''),
            jabatan=request.form.get('jabatan', ''),
            project=a.project or '', ruangan=a.ruangan or '',
            asset_condition=request.form.get('cond', 'baik'),
            catatan=request.form.get('catatan', ''),
            admin_signed='adm_s' in request.form, admin_name=request.form.get('adm_n', ''),
            admin_signature=request.form.get('adm_sig', ''),
            it_signed='it_s' in request.form, it_name=request.form.get('it_n', ''),
            it_signature=request.form.get('it_sig', ''),
            manager_signed='mgr_s' in request.form, manager_name=request.form.get('mgr_n', ''),
            manager_signature=request.form.get('mgr_sig', ''),
            user_signed='usr_s' in request.form, user_name=request.form.get('usr_n', ''),
            user_signature=request.form.get('usr_sig', ''),
            email_sent=False)
        db.session.add(h)
        if h.admin_signed and h.it_signed and h.manager_signed and h.user_signed:
            a.status = 'assigned'; a.tanggal_penyerahan = datetime.date.today(); a.updated_at = datetime.datetime.utcnow()
        db.session.commit()
        log_act(session['user_id'], session['username'], 'HANDOVER', a.merk + ' -> ' + h.pengguna)
        if 'send_em' in request.form and h.pengguna:
            emp = Employee.query.filter_by(nama=h.pengguna).first()
            em_to = None
            if emp: em_to = emp.email_pribadi or (emp.user_account.email if emp.user_account else None)
            if em_to and HAS_MAIL and get_set('mail_username'):
                try:
                    comp = get_set('comp_name', 'HRD System')
                    m = Message('Tanda Serah Terima Asset - ' + comp, sender=get_set('mail_default_sender'), recipients=[em_to])
                    m.html = _ho_email(a, h, comp); mail.send(m); h.email_sent = True; db.session.commit()
                    flash('Disimpan & email dikirim ke ' + em_to + '!', 'success')
                except Exception as ex: flash('Disimpan, gagal kirim email: ' + str(ex), 'warning')
            else: flash('Disimpan!', 'success')
        else: flash('Disimpan!', 'success')
        return redirect(url_for('asset_handover', aid=aid))

    hos = AssetHandover.query.filter_by(asset_id=a.id).order_by(AssetHandover.created_at.desc()).all()
    ho_rows = ''
    for ho in hos:
        def sb(s, n): return '<span class="badge badge-s"><i class="fas fa-check me-1"></i>' + (n or '-') + '</span>' if s else '<span class="badge badge-g">Belum</span>'
        emb = '<span class="badge badge-s"><i class="fas fa-envelope me-1"></i>Terkirim</span>' if ho.email_sent else '<span class="badge badge-g">-</span>'
        ho_rows += '<tr><td>' + (ho.created_at.strftime('%d/%m/%Y %H:%M') if ho.created_at else '-') + '</td><td>' + sb(ho.admin_signed, ho.admin_name) + '</td><td>' + sb(ho.it_signed, ho.it_name) + '</td><td>' + sb(ho.manager_signed, ho.manager_name) + '</td><td>' + sb(ho.user_signed, ho.user_name) + '</td><td>' + emb + '</td><td><a href="/inventory/print_handover/' + str(ho.id) + '" target="_blank" class="btn btn-outline-primary btn-sm" style="padding:2px 8px"><i class="fas fa-print"></i></a></td></tr>'

    # Scope badges untuk display
    scopes = [s.strip() for s in (a.scope or '').split(',') if s.strip()]
    sc_disp = ''.join('<span class="badge badge-teal me-1">' + s + '</span>' for s in scopes) or '-'

    c = '<div class="cd"><div class="ch"><span><i class="fas fa-file-signature me-2"></i>Tanda Serah Terima</span></div><div class="cb">'
    c += '<div class="row g-2 mb-3 p-3" style="background:var(--g1);border-radius:10px;font-size:13px">'
    c += '<div class="col-md-3"><strong>Asset:</strong> ' + a.merk + ' ' + (a.type_barang or '') + '</div>'
    c += '<div class="col-md-3"><strong>Scope:</strong> ' + sc_disp + '</div>'
    c += '<div class="col-md-3"><strong>Code:</strong> <span style="font-family:monospace">' + (a.code_number or '-') + '</span></div>'
    c += '<div class="col-md-3"><strong>SN:</strong> <span style="font-family:monospace">' + (a.serial_number or '-') + '</span></div>'
    if a.sn_charger: c += '<div class="col-md-3"><strong>SN Charger:</strong> <span style="font-family:monospace">' + a.sn_charger + '</span></div>'
    if a.imei_1: c += '<div class="col-md-3"><strong>IMEI 1:</strong> <span style="font-family:monospace">' + a.imei_1 + '</span></div>'
    if a.imei_2: c += '<div class="col-md-3"><strong>IMEI 2:</strong> <span style="font-family:monospace">' + a.imei_2 + '</span></div>'
    c += '</div>'
    c += '<form method="POST" id="hoF"><div class="row g-3">'
    c += '<div class="col-md-3"><label class="fl">Pengguna</label><input type="text" name="pengguna" class="fc" value="' + hesc(a.pengguna or '') + '"></div>'
    c += '<div class="col-md-3"><label class="fl">Jabatan</label><input type="text" name="jabatan" class="fc" value="' + hesc(a.jabatan or '') + '"></div>'
    c += '<div class="col-md-2"><label class="fl">Kondisi</label><select name="cond" class="fs"><option>Baik</option><option>Cukup Baik</option><option>Kurang Baik</option></select></div>'
    c += '<div class="col-md-2"><label class="fl">&nbsp;</label><div class="form-check mt-2"><input type="checkbox" name="send_em" class="form-check-input" checked><label class="form-check-label" style="font-size:12px">Kirim Email</label></div></div>'
    c += '<div class="col-md-2"><label class="fl">&nbsp;</label><button type="button" class="btn btn-outline-primary btn-sm w-100" onclick="printHO()"><i class="fas fa-print me-1"></i>Cetak</button></div>'
    c += '<div class="col-12"><label class="fl">Catatan</label><textarea name="catatan" class="fc" rows="1"></textarea></div></div>'
    c += '<hr class="my-3"><h6 class="fw-bold mb-3"><i class="fas fa-pen-fancy me-2"></i>Tanda Tangan Digital</h6><div class="row g-3">'
    for key, lbl, icon in [('adm', 'Admin', 'fa-user-shield'), ('it', 'IT', 'fa-laptop-code'), ('mgr', 'Manager', 'fa-user-tie'), ('usr', 'User / Pengguna', 'fa-user')]:
        c += '<div class="col-md-3"><div class="p-3" style="border:2px solid var(--g2);border-radius:12px"><div class="d-flex align-items-center gap-2 mb-2"><i class="fas ' + icon + '" style="color:var(--p)"></i><strong style="font-size:13px">' + lbl + '</strong></div><input type="text" name="' + key + '_n" class="fc mb-2" placeholder="Nama" style="font-size:12px"><canvas id="sig_' + key + '" width="230" height="80" style="border:1px dashed var(--g3);border-radius:6px;cursor:crosshair;width:100%;background:#fff"></canvas><div class="d-flex gap-1 mt-1"><button type="button" class="btn btn-outline-secondary btn-sm" style="font-size:10px;padding:2px 6px" onclick="clrSig(\'' + key + '\')"><i class="fas fa-eraser"></i></button><div class="form-check ms-auto"><input type="checkbox" name="' + key + '_s" class="form-check-input"><label class="form-check-label" style="font-size:11px">Sahkan</label></div></div><input type="hidden" name="' + key + '_sig" id="sigd_' + key + '"></div></div>'
    c += '</div><div class="text-end mt-3"><button type="submit" class="btn btn-primary" onclick="colSigs()"><i class="fas fa-save me-1"></i>Simpan</button><a href="/inventory" class="btn btn-outline-secondary ms-2">Kembali</a></div></form></div></div>'
    if hos:
        c += '<div class="cd mt-3"><div class="ch">Riwayat (' + str(len(hos)) + ')</div><div class="trw"><table class="tbl"><thead><tr><th>Tanggal</th><th>Admin</th><th>IT</th><th>Manager</th><th>User</th><th>Email</th><th>Cetak</th></tr></thead><tbody>' + ho_rows + '</tbody></table></div></div>'
    c += _ho_print_html(a)
    c += '''<script>
    var sC={},sX={},sD={};['adm','it','mgr','usr'].forEach(function(k){var c=document.getElementById("sig_"+k);if(!c)return;sC[k]=c;sX[k]=c.getContext("2d");sD[k]=false;function gp(e){var r=c.getBoundingClientRect();if(e.touches)return{x:e.touches[0].clientX-r.left,y:e.touches[0].clientY-r.top};return{x:e.offsetX,y:e.offsetY}}function dn(e){e.preventDefault();sD[k]=true;var p=gp(e);sX[k].beginPath();sX[k].moveTo(p.x,p.y)}function mv(e){e.preventDefault();if(!sD[k])return;var p=gp(e);sX[k].lineTo(p.x,p.y);sX[k].strokeStyle="#000";sX[k].lineWidth=2;sX[k].lineCap="round";sX[k].stroke()}function up(){sD[k]=false}c.addEventListener("mousedown",dn);c.addEventListener("mousemove",mv);c.addEventListener("mouseup",up);c.addEventListener("mouseleave",up);c.addEventListener("touchstart",dn,{passive:false});c.addEventListener("touchmove",mv,{passive:false});c.addEventListener("touchend",up)});
    function clrSig(k){if(sX[k])sX[k].clearRect(0,0,sC[k].width,sC[k].height);document.getElementById("sigd_"+k).value=""}
    function colSigs(){['adm','it','mgr','usr'].forEach(function(k){var c=sC[k];if(c)document.getElementById("sigd_"+k).value=c.toDataURL()})}
    function printHO(){colSigs();var w=window.open("","","width=900,height=750");w.document.write(document.getElementById("hoPrint").innerHTML);w.document.close();setTimeout(function(){w.print()},500)}
    </script>'''
    return render_template_string(base('Serah Terima', c, 'inventory'))


def _ho_print_html(a):
    comp = get_set('comp_name', 'HRD System')
    scopes = [s.strip() for s in (a.scope or '').split(',') if s.strip()]
    today = datetime.date.today()
    bulan = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember']
    tgl_text = str(today.day) + ' ' + bulan[today.month - 1] + ' ' + str(today.year)
    h = '<div id="hoPrint" style="display:none"><!DOCTYPE html><html><head><meta charset="UTF-8">'
    h += '<style>'
    h += '@page{size:A4;margin:15mm 15mm 20mm 15mm}'
    h += '*{margin:0;padding:0;box-sizing:border-box}'
    h += 'body{font-family:Arial,sans-serif;font-size:11px;color:#222;line-height:1.4;padding:0}'
    h += '.doc{max-width:210mm;margin:0 auto;padding:0 5mm}'
    h += '.header{text-align:center;border-bottom:3px double #000;padding-bottom:10px;margin-bottom:12px}'
    h += '.header h1{font-size:16px;font-weight:bold;letter-spacing:1px;margin-bottom:2px;text-transform:uppercase}'
    h += '.header h2{font-size:13px;font-weight:bold;margin-bottom:2px}'
    h += '.header p{font-size:10px;color:#555;margin:0}'
    h += '.title{text-align:center;font-size:14px;font-weight:bold;text-decoration:underline;margin-bottom:8px;padding:5px 0}'
    h += '.info-row{display:flex;justify-content:space-between;margin-bottom:10px;font-size:11px}'
    h += '.info-row span{flex:1}'
    h += 'table.main{width:100%;border-collapse:collapse;margin-bottom:15px}'
    h += 'table.main th{background:#e8e8e8;border:1px solid #000;padding:5px 8px;text-align:center;font-size:11px;font-weight:bold;text-transform:uppercase}'
    h += 'table.main td{border:1px solid #000;padding:5px 8px;font-size:11px;vertical-align:top}'
    h += 'table.main tr:nth-child(even) td{background:#fafafa}'
    h += '.sig-box{text-align:center;width:30%;display:inline-block;vertical-align:top}'
    h += '.sig-box p{font-size:11px;font-weight:bold;margin-bottom:2px}'
    h += '.sig-box .sig-line{border-top:1px solid #000;margin-top:70px;padding-top:3px;font-size:10px}'
    h += '.sig-box .sig-img{max-width:140px;max-height:55px;margin:0 auto 3px}'
    h += '.sig-container{text-align:center;margin-top:15px;padding-top:5px}'
    h += '.footer{margin-top:20px;padding-top:8px;border-top:1px solid #ccc;text-align:center;font-size:9px;color:#777}'
    h += '.footer p{margin:1px 0}'
    h += '.no-col{width:35px;text-align:center}'
    h += '.item-col{width:120px}'
    h += '.sn-col{width:150px;font-family:Courier New,monospace;font-size:10px}'
    h += '.ket-col{width:auto}'
    h += '</style></head><body>'
    h += '<div class="doc">'

    # === HEADER ===
    h += '<div class="header">'
    h += '<h1>' + comp.upper() + '</h1>'
    h += '<p style="font-size:10px;color:#555">Jl. Raya Solo - Baki, Sukoharjo, Jawa Tengah</p>'
    h += '</div>'

    # === JUDUL ===
    h += '<div class="title">DAFTAR PERALATAN KANTOR</div>'

    # === INFO BARIS ===
    h += '<div class="info-row">'
    h += '<span><strong>Tanggal</strong> : ' + tgl_text + '</span>'
    h += '<span><strong>Lokasi</strong> : Sukoharjo</span>'
    h += '</div>'
    h += '<div class="info-row">'
    h += '<span><strong>Scope</strong> : ' + (', '.join(scopes) if scopes else '-') + '</span>'
    h += '<span><strong>Pengguna</strong> : ' + (a.pengguna or '-') + '</span>'
    h += '</div>'

    # === TABEL UTAMA ===
    h += '<table class="main">'
    h += '<thead><tr>'
    h += '<th class="no-col">No</th>'
    h += '<th class="item-col">Nama Barang</th>'
    h += '<th>Merk / Type</th>'
    h += '<th class="sn-col">Serial Number</th>'
    h += '<th class="sn-col">SN Charger</th>'
    h += '<th>Warna</th>'
    h += '<th class="ket-col">Keterangan</th>'
    h += '</tr></thead>'
    h += '<tbody>'

    # Baris 1: Kode / Code Number
    h += '<tr>'
    h += '<td style="text-align:center;font-weight:bold">1</td>'
    h += '<td style="font-weight:bold">Code Number</td>'
    h += '<td colspan="4" style="font-family:Courier New,monospace;font-size:11px;font-weight:bold">' + (a.code_number or '-') + '</td>'
    h += '<td></td>'
    h += '</tr>'

    # Baris 2: Jenis Barang
    h += '<tr>'
    h += '<td style="text-align:center;font-weight:bold">2</td>'
    h += '<td style="font-weight:bold">Jenis Barang</td>'
    h += '<td colspan="4">' + (a.jenis or '-') + '</td>'
    h += '<td></td>'
    h += '</tr>'

    # Baris 3: Merk / Type
    h += '<tr>'
    h += '<td style="text-align:center;font-weight:bold">3</td>'
    h += '<td style="font-weight:bold">Merk / Type Barang</td>'
    h += '<td colspan="4">' + (a.merk or '') + ' ' + (a.type_barang or '-') + '</td>'
    h += '<td></td>'
    h += '</tr>'

    # Baris 4: Serial Number
    h += '<tr>'
    h += '<td style="text-align:center;font-weight:bold">4</td>'
    h += '<td style="font-weight:bold">Serial Number</td>'
    h += '<td colspan="4" style="font-family:Courier New,monospace;font-size:11px">' + (a.serial_number or '-') + '</td>'
    h += '<td></td>'
    h += '</tr>'

    # Baris 5: SN Charger (jika ada)
    if a.sn_charger:
        h += '<tr>'
        h += '<td style="text-align:center;font-weight:bold">5</td>'
        h += '<td style="font-weight:bold">SN Charger</td>'
        h += '<td colspan="4" style="font-family:Courier New,monospace;font-size:11px">' + a.sn_charger + '</td>'
        h += '<td></td>'
        h += '</tr>'

    # Baris 6: IMEI (jika ada)
    if a.imei_1:
        h += '<tr>'
        h += '<td style="text-align:center;font-weight:bold">6</td>'
        h += '<td style="font-weight:bold">IMEI 1</td>'
        h += '<td colspan="4" style="font-family:Courier New,monospace;font-size:11px">' + a.imei_1 + '</td>'
        h += '<td></td>'
        h += '</tr>'
    if a.imei_2:
        h += '<tr>'
        h += '<td style="text-align:center;font-weight:bold">7</td>'
        h += '<td style="font-weight:bold">IMEI 2</td>'
        h += '<td colspan="4" style="font-family:Courier New,monospace;font-size:11px">' + a.imei_2 + '</td>'
        h += '<td></td>'
        h += '</tr>'

    # Baris akhir: Warna + Keterangan
    h += '<tr>'
    h += '<td style="text-align:center;font-weight:bold">' + ('8' if a.imei_2 else ('7' if a.imei_1 else ('6' if a.sn_charger else '5'))) + '</td>'
    h += '<td style="font-weight:bold">Warna / Keterangan</td>'
    h += '<td>' + (a.warna or '-') + '</td>'
    h += '<td colspan="4">' + (a.keterangan or a.lain_lain or '-') + '</td>'
    h += '</tr>'

    h += '</tbody></table>'

    # === INFO TAMBAHAN ===
    h += '<div style="margin-bottom:10px;font-size:10px;color:#555">'
    h += '<strong>Ruangan</strong> : ' + (a.ruangan or '-') + ' &nbsp;&nbsp;|&nbsp;&nbsp; '
    h += '<strong>Project</strong> : ' + (a.project or '-') + ' &nbsp;&nbsp;|&nbsp;&nbsp; '
    h += '<strong>Jabatan</strong> : ' + (a.jabatan or '-') + ' &nbsp;&nbsp;|&nbsp;&nbsp; '
    h += '<strong>Tgl Pembelian</strong> : ' + fd(a.tanggal_pembelian)
    h += '</div>'

    # === CATATAN ===
    h += '<p style="margin-bottom:15px;font-size:10px;color:#333;font-style:italic">'
    h += 'Peralatan tersebut di atas telah diterima dalam kondisi baik dan lengkap. '
    h += 'Penerima bertanggung jawab penuh atas perawatan dan keamanan peralatan selama masa pemakaian.</p>'

    # === TANDA TANGAN ===
    h += '<div class="sig-container">'
    h += '<div class="sig-box">'
    h += '<p>GA</p>'
    h += '<div class="sig-line" id="psig_adm">Hesti Purnamasari</div>'
    h += '</div>'
    h += '<div class="sig-box">'
    h += '<p>IT</p>'
    h += '<div class="sig-line" id="psig_it">M. Riska Endarwiyanto</div>'
    h += '</div>'
    h += '<div class="sig-box">'
    h += '<p>Manager</p>'
    h += '<div class="sig-line" id="psig_mgr">Puguh Haryakusuma</div>'
    h += '</div>'
    h += '</div>'

    # === FOOTER ===
    h += '<div class="footer">'
    h += '<p><strong>' + comp + '</strong></p>'
    h += '<p>Jl. Raya Solo - Baki, Sukoharjo, Jawa Tengah</p>'
    h += '<p>Email: info@polarissemesta.com | Telp: (0271) 123456</p>'
    h += '</div>'

    h += '</div></body></html></div>'
    return h

# ================= FUNGSI HELPER PRINT (YANG BARU - SESUAI GAMBAR) =================
def _ho_batch_print_html(holder):
    """Generate HTML Print untuk form Tanda Terima sesuai gambar."""
    # Ambil data perusahaan
    comp_name = get_set('comp_name', 'PT. POLARIS SEMESTA GLOBAL')
    comp_email = get_set('mail_default_sender', 'admin.support@pt-psg.com') # Ambil dari setting, atau default
    
    today = datetime.date.today()
    bulan = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember']
    tgl_text = str(today.day) + ' ' + bulan[today.month - 1] + ' ' + str(today.year)

    # Helper untuk menampilkan nilai
    def fld(val):
        return str(val) if val else '______________________________'

    h = '''<div id="hoPrint" style="display:none">
    <!DOCTYPE html>
    <html><head><meta charset="UTF-8">
    <title>Tanda Terima</title>
    <style>
        /* CSS untuk tampilan cetak */
        @media print {
            body { margin: 0; padding: 0; }
            #hoPrint { display: block !important; }
        }
        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; font-size: 12px; color: #000; line-height: 1.4; }
        
        .container { width: 100%; max-width: 800px; margin: 0 auto; padding: 40px 20px; }
        
        .header { text-align: center; margin-bottom: 30px; border-bottom: 2px solid #000; padding-bottom: 15px; }
        .header h1 { font-size: 16px; font-weight: bold; margin: 0; text-transform: uppercase; }
        .header h2 { font-size: 14px; font-weight: bold; margin: 5px 0 0; text-decoration: underline; }
        
        .info-penerima { margin-bottom: 20px; }
        .info-row { margin-bottom: 5px; display: flex; }
        .info-label { width: 100px; font-weight: 600; }
        .info-val { flex: 1; border-bottom: 1px dotted #999; margin-left: 5px; padding-left: 5px; }
        
        table.main-table { width: 100%; border-collapse: collapse; margin-top: 10px; }
        table.main-table td { padding: 8px 5px; vertical-align: top; }
        
        /* Kolom Label */
        .lbl { font-weight: bold; font-size: 11px; text-transform: uppercase; width: 40%; }
        
        /* Kolom Isi (Garis Bawah) */
        .val { width: 60%; border-bottom: 1px solid #000; text-align: left; font-family: 'Courier New', monospace; font-size: 11px; }
        
        /* Penanda Spasi antar kolom */
        .spacer { width: 5%; }
        
        .signatures { margin-top: 60px; width: 100%; text-align: center; }
        .signatures table { width: 100%; }
        .signatures td { width: 33%; vertical-align: top; font-size: 11px; font-weight: bold; }
        .sign-line { margin-top: 70px; border-top: 1px solid #000; padding-top: 5px; font-weight: normal; }
        
        .footer { margin-top: 50px; text-align: center; font-size: 10px; color: #444; border-top: 1px solid #ccc; padding-top: 10px; }
        .footer p { margin: 2px 0; }
    </style>
    </head><body>
    <div class="container">
    '''

    # Header
    h += '<div class="header">'
    h += '<h1>' + comp_name.upper() + '</h1>'
    h += '<h2>TANDA TERIMA</h2>'
    h += '</div>'

    # Info Penerima (Sesuai Gambar: Nama, Jabatan, Project)
    h += '<div class="info-penerima">'
    h += '<div class="info-row"><div class="info-label">Nama</div><div class="info-val">: ' + (holder.nama_karyawan or '-') + '</div></div>'
    h += '<div class="info-row"><div class="info-label">Jabatan</div><div class="info-val">: ' + (holder.jabatan or '-') + '</div></div>'
    h += '<div class="info-row"><div class="info-label">Project</div><div class="info-val">: ' + (holder.project or '-') + '</div></div>'
    h += '</div>'

    # Tabel Aset (Layout 2 Kolom: Kiri & Kanan)
    # Kolom Kiri: Kunci Loker, PC, Merk HP, SN HP
    # Kolom Kanan: Headset, Mouse, Charger, HDD
    
    h += '<table class="main-table">'
    
    # Baris 1
    h += '<tr>'
    # Kiri: Kunci Loker
    h += '<td class="lbl">KUNCI LOKER</td><td class="val">' + fld(holder.no_loker) + '</td>'
    # Kanan: SN Headset
    h += '<td class="spacer"></td>'
    h += '<td class="lbl">SN HEADSET</td><td class="val">' + fld(holder.sn_headset) + '</td>'
    h += '</tr>'
    
    # Baris 2
    h += '<tr>'
    # Kiri: Type PC / Laptop
    h += '<td class="lbl">TYPE PC / LAPTOP</td><td class="val">' + fld(holder.type_pc_laptop) + '</td>'
    # Kanan: SN Mouse
    h += '<td class="spacer"></td>'
    h += '<td class="lbl">SN MOUSE</td><td class="val">' + fld(holder.sn_mouse) + '</td>'
    h += '</tr>'
    
    # Baris 3
    h += '<tr>'
    # Kiri: Merk / Type Smartphone
    h += '<td class="lbl">MERK / TYPE SMARTPHONE</td><td class="val">' + fld(holder.merk_type_smartphone) + '</td>'
    # Kanan: SN Charger PC / Laptop
    h += '<td class="spacer"></td>'
    h += '<td class="lbl">SN CHARGER PC/LAPTOP</td><td class="val">' + fld(holder.sn_charger_pc_laptop) + '</td>'
    h += '</tr>'
    
    # Baris 4
    h += '<tr>'
    # Kiri: Serial Number Smartphone
    h += '<td class="lbl">SERIAL NUMBER SMARTPHONE</td><td class="val">' + fld(holder.sn_smartphone) + '</td>'
    # Kanan: SN HDD External
    h += '<td class="spacer"></td>'
    h += '<td class="lbl">SN HDD EXTERNAL</td><td class="val">' + fld(holder.sn_hdd_eksternal) + '</td>'
    h += '</tr>'
    
    h += '</table>'

    # Tanda Tangan
    h += '<div class="signatures">'
    h += '<p>Sukoharjo, ' + tgl_text + '</p>'
    h += '<table><tr>'
    
    # GA
    h += '<td><strong>GA</strong><div class="sign-line">' + (holder.nama_karyawan or '-') + '</div></td>'
    
    # IT
    h += '<td><strong>IT</strong><div class="sign-line">M. Riska Endarwiyanto</div></td>'
    
    # Manager
    h += '<td><strong>Manager</strong><div class="sign-line">Puguh Haryakusuma</div></td>'
    
    h += '</tr></table></div>'

    # Footer
    h += '<div class="footer">'
    h += '<p><strong>' + comp_name + '</strong></p>'
    h += '<p>Jl. Raya Solo - Baki, Sukoharjo, Jawa Tengah</p>'
    h += '<p>Email: ' + comp_email + '</p>'
    h += '</div>'

    h += '</div></body></html></div>'
    return h
# ===================================================================================

def _ho_email(a, h, comp):
    scopes = [s.strip() for s in (a.scope or '').split(',') if s.strip()]
    em = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto;border:1px solid #ddd;border-radius:10px;overflow:hidden">'
    em += '<div style="background:linear-gradient(135deg,#0984E3,#0652DD);color:#fff;padding:20px;text-align:center">'
    em += '<h3 style="margin:0;font-size:16px;letter-spacing:1px">' + comp.upper() + '</h3>'
    em += '<p style="margin:4px 0 0;opacity:.8;font-size:11px">Jl. Raya Solo - Baki, Sukoharjo, Jawa Tengah</p></div>'
    em += '<div style="padding:20px">'
    em += '<h4 style="text-align:center;text-decoration:underline;margin-bottom:12px">DAFTAR PERALATAN KANTOR</h4>'
    em += '<p style="font-size:12px"><strong>Pengguna:</strong> ' + (h.pengguna or '') + ' &nbsp;|&nbsp; <strong>Scope:</strong> ' + (', '.join(scopes)) + '</p>'
    em += '<table style="width:100%;border-collapse:collapse;font-size:12px;margin:12px 0;border:1px solid #ddd">'
    em += '<tr style="background:#f0f0f0"><th style="border:1px solid #ddd;padding:6px;text-align:left">Item</th><th style="border:1px solid #ddd;padding:6px;text-align:left">Keterangan</th></tr>'
    for lb, vl in [('Jenis', a.jenis), ('Merk/Type', a.merk + ' ' + (a.type_barang or '')), ('Code Number', a.code_number), ('Serial Number', a.serial_number)]:
        em += '<tr><td style="border:1px solid #ddd;padding:6px;font-weight:bold">' + lb + '</td><td style="border:1px solid #ddd;padding:6px;font-family:monospace">' + (vl or '-') + '</td></tr>'
    if a.sn_charger: em += '<tr><td style="border:1px solid #ddd;padding:6px;font-weight:bold">SN Charger</td><td style="border:1px solid #ddd;padding:6px;font-family:monospace">' + a.sn_charger + '</td></tr>'
    if a.imei_1: em += '<tr><td style="border:1px solid #ddd;padding:6px;font-weight:bold">IMEI 1</td><td style="border:1px solid #ddd;padding:6px;font-family:monospace">' + a.imei_1 + '</td></tr>'
    em += '</table>'
    em += '<p style="font-size:11px;color:#555;margin-top:10px">Dokumen ini telah ditandatangani oleh GA, IT, dan Manager.</p>'
    em += '<p style="font-size:11px;color:#555">Penerima bertanggung jawab atas perawatan peralatan.</p>'
    em += '</div>'
    em += '<div style="text-align:center;padding:10px;font-size:9px;color:#999;border-top:1px solid #eee">&copy; ' + comp + ' - ' + str(datetime.date.today().year) + '</div></div>'
    return em


@app.route('/inventory/print_handover/<hid>')
@role_req('root', 'superadmin', 'admin')
def print_handover(hid):
    ho = AssetHandover.query.get_or_404(hid)
    a = ho.asset
    comp = get_set('comp_name', 'HRD System')
    scopes = [s.strip() for s in (a.scope or '').split(',') if s.strip()]
    today = ho.created_at.date() if ho.created_at else datetime.date.today()
    bulan = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember']
    tgl_text = str(today.day) + ' ' + bulan[today.month - 1] + ' ' + str(today.year)

    html = '<!DOCTYPE html><html><head><meta charset="UTF-8"><title>Tanda Terima - ' + a.merk + '</title>'
    html += '<style>'
    html += '@page{size:A4;margin:15mm 15mm 20mm 15mm}'
    html += '*{margin:0;padding:0;box-sizing:border-box}'
    html += 'body{font-family:Arial,sans-serif;font-size:11px;color:#222;line-height:1.4}'
    html += '.doc{max-width:210mm;margin:0 auto;padding:0 5mm}'
    html += '.header{text-align:center;border-bottom:3px double #000;padding-bottom:10px;margin-bottom:12px}'
    html += '.header h1{font-size:16px;font-weight:bold;letter-spacing:1px;margin-bottom:2px;text-transform:uppercase}'
    html += '.header h2{font-size:13px;font-weight:bold;margin-bottom:2px}'
    html += '.header p{font-size:10px;color:#555;margin:0}'
    html += '.title{text-align:center;font-size:14px;font-weight:bold;text-decoration:underline;margin-bottom:8px;padding:5px 0}'
    html += '.info-row{display:flex;justify-content:space-between;margin-bottom:10px;font-size:11px}'
    html += '.info-row span{flex:1}'
    html += 'table.main{width:100%;border-collapse:collapse;margin-bottom:15px}'
    html += 'table.main th{background:#e8e8e8;border:1px solid #000;padding:5px 8px;text-align:center;font-size:11px;font-weight:bold;text-transform:uppercase}'
    html += 'table.main td{border:1px solid #000;padding:5px 8px;font-size:11px;vertical-align:top}'
    html += 'table.main tr:nth-child(even) td{background:#fafafa}'
    html += '.sig-box{text-align:center;width:30%;display:inline-block;vertical-align:top}'
    html += '.sig-box p{font-size:11px;font-weight:bold;margin-bottom:2px}'
    html += '.sig-box .sig-line{border-top:1px solid #000;margin-top:70px;padding-top:3px;font-size:10px}'
    html += '.sig-box .sig-img{max-width:140px;max-height:55px;margin:0 auto 3px}'
    html += '.sig-container{text-align:center;margin-top:15px;padding-top:5px}'
    html += '.footer{margin-top:20px;padding-top:8px;border-top:1px solid #ccc;text-align:center;font-size:9px;color:#777}'
    html += '.footer p{margin:1px 0}'
    html += '</style></head><body>'
    html += '<div class="doc">'

    # Header
    html += '<div class="header">'
    html += '<h1>' + comp.upper() + '</h1>'
    html += '<p style="font-size:10px;color:#555">Jl. Raya Solo - Baki, Sukoharjo, Jawa Tengah</p>'
    html += '</div>'

    # Judul
    html += '<div class="title">DAFTAR PERALATAN KANTOR</div>'

    # Info
    html += '<div class="info-row"><span><strong>Tanggal</strong> : ' + tgl_text + '</span><span><strong>Lokasi</strong> : Sukoharjo</span></div>'
    html += '<div class="info-row"><span><strong>Scope</strong> : ' + (', '.join(scopes) if scopes else '-') + '</span><span><strong>Pengguna</strong> : ' + (ho.pengguna or '-') + '</span></div>'

    # Tabel
    html += '<table class="main"><thead><tr>'
    html += '<th style="width:35px">No</th><th style="width:120px">Nama Barang</th><th>Merk / Type</th><th style="width:150px;font-family:Courier New">Serial Number</th><th style="width:150px;font-family:Courier New">SN Charger</th><th>Warna</th><th>Keterangan</th>'
    html += '</tr></thead><tbody>'

    row_num = 0
    items = [
        ('Code Number', '<span style="font-family:Courier New;font-weight:bold">' + (a.code_number or '-') + '</span>', ''),
        ('Jenis Barang', (a.jenis or '-'), ''),
        ('Merk / Type Barang', (a.merk or '') + ' ' + (a.type_barang or '-'), ''),
        ('Serial Number', '<span style="font-family:Courier New">' + (a.serial_number or '-') + '</span>', ''),
    ]
    if a.sn_charger:
        items.append(('SN Charger', '<span style="font-family:Courier New">' + a.sn_charger + '</span>', ''))
    if a.imei_1:
        items.append(('IMEI 1', '<span style="font-family:Courier New">' + a.imei_1 + '</span>', ''))
    if a.imei_2:
        items.append(('IMEI 2', '<span style="font-family:Courier New">' + a.imei_2 + '</span>', ''))
    items.append(('Warna / Keterangan', (a.warna or '-'), (a.keterangan or a.lain_lain or '-')))

    for label, val, extra in items:
        row_num += 1
        html += '<tr><td style="text-align:center;font-weight:bold">' + str(row_num) + '</td>'
        html += '<td style="font-weight:bold">' + label + '</td>'
        html += '<td>' + val + '</td>'
        html += '<td colspan="2">' + extra + '</td>'
        html += '</tr>'

    html += '</tbody></table>'

    # Info tambahan
    html += '<div style="margin-bottom:10px;font-size:10px;color:#555">'
    html += '<strong>Ruangan</strong> : ' + (a.ruangan or '-') + ' &nbsp;&nbsp;|&nbsp;&nbsp; '
    html += '<strong>Project</strong> : ' + (a.project or '-') + ' &nbsp;&nbsp;|&nbsp;&nbsp; '
    html += '<strong>Jabatan</strong> : ' + (ho.jabatan or a.jabatan or '-') + ' &nbsp;&nbsp;|&nbsp;&nbsp; '
    html += '<strong>Kondisi</strong> : ' + (ho.asset_condition or 'baik').capitalize() + ' &nbsp;&nbsp;|&nbsp;&nbsp; '
    html += '<strong>Tgl Pembelian</strong> : ' + fd(a.tanggal_pembelian)
    html += '</div>'

    if ho.catatan:
        html += '<div style="margin-bottom:10px;font-size:10px"><strong>Catatan:</strong> ' + ho.catatan + '</div>'

    # Catatan
    html += '<p style="margin-bottom:15px;font-size:10px;color:#333;font-style:italic">Peralatan tersebut di atas telah diterima dalam kondisi baik dan lengkap. Penerima bertanggung jawab penuh atas perawatan dan keamanan peralatan selama masa pemakaian.</p>'

    # Tanda tangan dengan gambar jika ada
    signers = [
        ('GA', ho.admin_name, ho.admin_signed, ho.admin_signature),
        ('IT', ho.it_name, ho.it_signed, ho.it_signature),
        ('Manager', ho.manager_name, ho.manager_signed, ho.manager_signature),
    ]
    html += '<div class="sig-container">'
    for lbl, nm, sd, sg in signers:
        html += '<div class="sig-box"><p>' + lbl + '</p>'
        if sd and sg: html += '<img src="' + sg + '" class="sig-img"><br>'
        html += '<div class="sig-line">' + (nm or '') + '</div></div>'
    html += '</div>'

    # Footer
    html += '<div class="footer">'
    html += '<p><strong>' + comp + '</strong></p>'
    html += '<p>Jl. Raya Solo - Baki, Sukoharjo, Jawa Tengah</p>'
    html += '<p>Email: info@polarissemesta.com | Telp: (0271) 123456</p>'
    html += '</div>'

    html += '</div>'
    html += '<script>window.onload=function(){window.print()}</script></body></html>'
    return make_response(html)


# ---------- IMPORT / EXPORT / TEMPLATE ----------
@app.route('/inventory/import', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def asset_import():
    f = request.files.get('file')
    if not f:
        return jsonify({'ok': False, 'msg': 'No file'})
    
    import_filename = f.filename or ''
    import_filesize = f.content_length or 0
    import_format = 'CSV' if f.filename.endswith('.csv') else ('XLSX' if f.filename.endswith('.xlsx') else 'UNKNOWN')
    
    try:
        # 1. Parsing File
        if f.filename.endswith('.csv'):
            rows = [{k.strip().lower(): str(v or '') for k, v in r.items()} for r in csv.DictReader(io.StringIO(f.read().decode('utf-8')))]
        elif f.filename.endswith('.xlsx') and HAS_XLS:
            wb = openpyxl.load_workbook(f)
            ws = wb.active
            hdrs = [str(c.value or '').strip().lower() for c in ws[1]]
            rows = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                rd = {}
                for i, v in enumerate(row):
                    if i < len(hdrs):
                        # Handle date objects from Excel
                        if isinstance(v, (datetime.datetime, datetime.date)):
                            rd[hdrs[i]] = v.strftime('%Y-%m-%d')
                        else:
                            rd[hdrs[i]] = str(v or '')
                rows.append(rd)
        else:
            return jsonify({'ok': False, 'msg': 'Format tidak didukung'})

        cnt = 0
        imported_items = []
        
        # 2. Loop Proses Data
        for r in rows:
            a = Asset()
            
            # Mapping Field String (menggunakan konstanta ASSET_STR_F dan ASSET_TXT_F)
            # Juga menambahkan 'scope' yang mungkin tidak ada di ASSET_STR_F
            str_fields = ASSET_STR_F + ASSET_TXT_F + ('scope',)
            
            for field in str_fields:
                # Cek key di Excel: bisa 'field_name' atau 'field name' (tanpa underscore)
                val = r.get(field) or r.get(field.replace('_', ' '))
                if val is not None:
                    setattr(a, field, str(val).strip())
            
            # Mapping Field Tanggal
            for field in ASSET_DATE_F:
                val = r.get(field) or r.get(field.replace('_', ' '))
                if val:
                    setattr(a, field, parse_date_flex(val))
            
            # Auto-generate Code Number jika kosong saat ini
            if not a.code_number and a.jenis:
                a.code_number = generate_asset_code(a.jenis)
            
            # Set status default jika kosong
            if not a.status:
                a.status = 'UNUSED'
                
            db.session.add(a)
            cnt += 1
            imported_items.append({
                'merk': a.merk or '', 'type': a.type_barang or '',
                'code_number': a.code_number or '', 'serial_number': a.serial_number or ''
            })
        
        db.session.commit()
        
        # 3. Logging
        log_io(
            uid=session['user_id'], uname=session['username'],
            action='IMPORT_INVENTORY',
            io_type='IMPORT',
            io_source='File {} ({})'.format(import_filename, import_format),
            io_target='Tabel Asset ({} record ditambahkan)'.format(cnt),
            filename=import_filename, file_size=import_filesize,
            extra={'row_count': len(rows), 'imported_count': cnt, 'imported_items': imported_items[:30]}
        )
        return jsonify({'ok': True, 'msg': str(cnt) + ' data diimport'})
        
    except Exception as ex:
        db.session.rollback()
        log_act(session['user_id'], session['username'], 'IMPORT_INVENTORY_ERROR',
                 detail='Gagal import file {} ({}): {}'.format(import_filename, import_format, str(ex)))
        return jsonify({'ok': False, 'msg': str(ex)})

@app.route('/inventory/export/<fmt>')
@role_req('root', 'superadmin', 'admin')
def asset_export(fmt):
    sf = request.args.get('scope', 'all')
    assets = _sf(Asset.query.order_by(Asset.created_at.desc()), sf).all() if sf != 'all' else Asset.query.order_by(Asset.created_at.desc()).all()
    ecols = [l for f2, l in ASSET_TBL if f2 not in ASSET_IMG_F]
    total_count = len(assets)
    scope_label = 'scope={}'.format(sf) if sf != 'all' else 'semua scope'

    if fmt == 'csv':
        si = io.StringIO()
        w = csv.DictWriter(si, fieldnames=ecols)
        w.writeheader()
        for a in assets:
            row = {}
            for f2, l in ASSET_TBL:
                if f2 in ASSET_IMG_F: continue
                if f2 == 'updated_at': row[l] = a.updated_at.strftime('%d/%m/%Y %H:%M') if a.updated_at else '-'
                elif f2 in ASSET_DATE_F: row[l] = fd(getattr(a, f2))
                else: row[l] = str(getattr(a, f2) or '')
            w.writerow(row)
        out = make_response(si.getvalue())
        out.headers['Content-Disposition'] = 'attachment; filename=inventory.csv'
        out.headers['Content-type'] = 'text/csv'
        log_io(uid=session['user_id'], uname=session['username'], action='EXPORT_INVENTORY',
                 io_type='EXPORT', io_source='Tabel Asset ({} record, {})'.format(total_count, scope_label),
                 io_target='File CSV (inventory.csv)', extra={'row_count': total_count, 'format': 'CSV', 'scope': sf})
        return out
    elif fmt == 'xls' and HAS_XLS:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(ecols)
        for a in assets:
            row = []
            for f2, _ in ASSET_TBL:
                if f2 in ASSET_IMG_F: continue
                if f2 == 'updated_at': row.append(a.updated_at.strftime('%d/%m/%Y %H:%M') if a.updated_at else '-')
                elif f2 in ASSET_DATE_F: row.append(fd(getattr(a, f2)))
                else: row.append(str(getattr(a, f2) or ''))
            ws.append(row)
        si = io.BytesIO()
        wb.save(si)
        si.seek(0)
        log_io(uid=session['user_id'], uname=session['username'], action='EXPORT_INVENTORY',
                 io_type='EXPORT', io_source='Tabel Asset ({} record, {})'.format(total_count, scope_label),
                 io_target='File XLSX (inventory.xlsx)', extra={'row_count': total_count, 'format': 'XLSX', 'scope': sf})
        return send_file(si, as_attachment=True, download_name='inventory.xlsx',
                         mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    flash('Format tidak didukung', 'danger')
    return redirect(url_for('inventory'))

@app.route('/inventory/template')
@role_req('root', 'superadmin', 'admin')
def asset_template():
    wb = openpyxl.Workbook()
    ws = wb.active
    cols = [l for f2, l in ASSET_TBL if f2 not in ASSET_IMG_F]
    ws.append(cols)
    ws.append(['IT,GA', 'Laptop', 'Lenovo', 'ThinkPad T14', '', '2024-01-15', '', 'PSGLP0001', 'SN-LP-001', 'CHG-001', '', '', '', 'Hitam', 'assigned', '2024-01-20', 'Ruang IT', 'Project A', 'Staff IT', 'Budi', '', '', 'Dibeli kerja'])
    ws.append(['HR', 'Smartphone', 'Samsung', 'Galaxy A54', '', '2024-02-10', '', 'PSGHP0002', '351234567890123', '351234567890124', 'Putih', 'assigned', '2024-02-15', 'Ruang HR', 'Project B', 'Admin HR', 'Siti', '', '', 'Komunikasi'])
    ws.append(['HR', 'Smartphone', 'Samsung Galaxy A33', '359876543210987', '', '', 'PSGHP0003', '359876543210987', '', '', '', 'Laptop', '', '', '', 'Seagate 2TB', 'STG20001122', ''])
    for i, col in ws.columns:
        mx = max([len(str(c.value or '')) for c in col] + [len(str(ws.cell(row=1, column=i).value or ''))])
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = min(mx + 4, 30)
    si = io.BytesIO()
    wb.save(si)
    si.seek(0)
    log_io(uid=session['user_id'], uname=session['username'], action='DOWNLOAD_INVENTORY_TEMPLATE',
             io_type='DOWNLOAD', io_source='Template kosong ({} kolom + 2 baris contoh)'.format(len(cols) + 2),
             io_target='File XLSX (template_inventory_asset.xlsx)',
             extra={'format': 'XLSX', 'columns': cols})
    return send_file(si, as_attachment=True, download_name='template_inventory_asset.xlsx')

@app.route('/inventory/batch_delete', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def asset_batch_delete():
    ids = request.json.get('ids', [])
    deleted_items = []
    deleted_photos = []
    for aid in ids:
        a = Asset.query.get(aid)
        if a:
            deleted_items.append({
                'id': aid, 'jenis': a.jenis or '', 'merk': a.merk or '',
                'type': a.type_barang or '', 'code_number': a.code_number or '',
                'serial_number': a.serial_number or '', 'pengguna': a.pengguna or ''
            })
            for ff in ASSET_IMG_F:
                fp_val = getattr(a, ff)
                if fp_val:
                    del_file(fp_val)
                    deleted_photos.append(fp_val)
                log_act(session['user_id'], session['username'], 'DEL_ASSET',
                     'Hapus: ' + (a.merk or '') + ' ' + (a.type_barang or ''))
            db.session.delete(a)
    try:
        db.session.commit()
        log_act_batch(session['user_id'], session['username'], 'BATCH_DELETE_ASSET',
                      'Hapus ' + str(len(deleted_items)) + ' asset dari Tabel Inventory',
                      items=deleted_items)
        if deleted_photos:
            log_io(uid=session['user_id'], uname=session['username'], action='DELETE_ASSET_PHOTOS',
                     io_type='UPLOAD_DELETE',
                     io_source='Tabel Inventory ({} asset dihapus)'.format(len(deleted_items)),
                     io_target='Folder uploads/assets/ ({} file foto dihapus)'.format(len(deleted_photos)),
                     extra={'deleted_photos': deleted_photos[:30]})
        return jsonify({'ok': True})
    except Exception:
        return jsonify({'ok': False, 'msg': 'Gagal'})

# ====================== ASSET HOLDER / PEMEGANG ASSET ======================
AH_FIELDS = [
    ('nama_karyawan', 'Nama Karyawan'), ('project', 'Project'), ('jabatan', 'Jabatan'),
    ('ruangan', 'Ruangan / Posisi'), ('no_loker', 'No Loker'), ('merk_type_smartphone', 'Merk/Type Smartphone'),
    ('sn_smartphone', 'SN Smartphone'), ('foto_smartphone', 'Foto SN Smartphone'),
    ('type_pc_laptop', 'Type PC/Laptop'), ('sn_pc_laptop', 'SN PC/Laptop'),
    ('foto_pc_laptop', 'Foto SN PC/Laptop'), ('sn_charger_pc_laptop', 'SN Charger PC/Laptop'),
    ('foto_charger_pc_laptop', 'Foto SN Charger PC/Laptop'), ('type_headset', 'Type Headset'),
    ('sn_headset', 'SN Headset'), ('foto_headset', 'Foto SN Headset'),
    ('type_mouse', 'Type Mouse'), ('sn_mouse', 'SN Mouse'), ('foto_mouse', 'Foto SN Mouse'),
    ('type_converter_lan', 'Type Converter LAN'), ('sn_converter_lan', 'SN Converter LAN'),
    ('foto_converter_lan', 'Foto SN Converter LAN'), ('type_eksternal', 'Type Eksternal'),
    ('sn_hdd_eksternal', 'SN HDD Eksternal'), ('foto_hdd_eksternal', 'Foto SN HDD Eksternal'),
]
AH_SN_FIELDS = ['sn_smartphone', 'sn_pc_laptop', 'sn_charger_pc_laptop', 'sn_headset', 'sn_mouse', 'sn_converter_lan', 'sn_hdd_eksternal']
AH_FOTO_FIELDS = ['foto_smartphone', 'foto_pc_laptop', 'foto_charger_pc_laptop', 'foto_headset', 'foto_mouse', 'foto_converter_lan', 'foto_hdd_eksternal']
AH_STR_FIELDS = ['no_loker', 'merk_type_smartphone', 'type_pc_laptop', 'type_headset', 'type_mouse', 'type_converter_lan', 'type_eksternal']

def _ah_bc_modal():
    return '<div class="modal fade" id="bcModAH" tabindex="-1"><div class="modal-dialog"><div class="modal-content mo"><div class="modal-header mh"><h6 class="modal-title"><i class="fas fa-qrcode me-2"></i>Scan Barcode</h6><button type="button" class="btn-close" data-bs-dismiss="modal"></button></div><div class="modal-body text-center"><div id="bcRdrAH" style="width:100%"></div><input type="text" id="bcResAH" class="fc mt-2" placeholder="Hasil scan..." readonly></div><div class="modal-footer"><button type="button" class="btn btn-outline-secondary btn-sm" data-bs-dismiss="modal">Tutup</button><button type="button" class="btn btn-primary btn-sm" onclick="applyBcAH()">Terapkan</button></div></div></div></div>'

def _ah_bc_js():
    return '''<script src="https://unpkg.com/html5-qrcode@2.3.8/html5-qrcode.min.js"></script>
<script>
var bcTAH=null,bcIAH=null;
function openBcAH(tid){bcTAH=tid;document.getElementById("bcResAH").value="";new bootstrap.Modal(document.getElementById("bcModAH")).show();setTimeout(startBcAH,400)}
function startBcAH(){if(bcIAH)try{bcIAH.stop()}catch(e){}bcIAH=new Html5Qrcode("bcRdrAH");bcIAH.start({facingMode:"environment"},{fps:10,qrbox:{width:250,height:100},formatsToSupport:[0,1,2,3,4,5,6,7,8,9,10,11,12,13,14]},function(d){document.getElementById("bcResAH").value=d;try{bcIAH.stop()}catch(e){}},function(){})}
function applyBcAH(){if(!bcTAH||!document.getElementById("bcResAH").value)return;var el=document.getElementById(bcTAH);if(el)el.value=document.getElementById("bcResAH").value;bootstrap.Modal.getInstance(document.getElementById("bcModAH")).hide();try{bcIAH.stop()}catch(e){}}
document.getElementById("bcModAH").addEventListener("hidden.bs.modal",function(){try{if(bcIAH)bcIAH.stop()}catch(e){}});
</script>'''

def _ah_foto_thumb(fp, size=34):
    if fp:
        return '<a href="/uploads/' + fp + '" target="_blank"><img src="/uploads/' + fp + '" style="width:' + str(size) + 'px;height:' + str(size) + 'px;object-fit:cover;border-radius:6px;border:1px solid var(--g3)" ' + ONERR_HIDE + '></a>'
    return '<span style="color:var(--g5);font-size:10px">-</span>'

def _ah_foto_preview(ah, ff, label):
    h = '<div class="col-md-4"><label class="fl">' + label + '</label><input type="file" name="' + ff + '" class="fc" accept="image/*">'
    if ah and getattr(ah, ff):
        fpath = getattr(ah, ff)
        h += '<div class="mt-2" id="prev_' + ff + '"><a href="/uploads/' + fpath + '" target="_blank"><img src="/uploads/' + fpath + '" style="max-height:80px;border-radius:8px;border:1px solid var(--g3)" ' + ONERR_HIDE + '></a>'
        h += '<a href="#" class="btn btn-outline-danger btn-sm mt-1 d-block text-center" onclick="deleteFotoAH(' + str(ah.id) + ',\'' + ff + '\')" title="Hapus foto"><i class="fas fa-trash me-1"></i>Hapus Foto</a></div>'
    h += '</div>'
    return h

def _auto_sync_assets(holder, old_nama=None):
    """Sinkronkan 2 arah: link SN baru, lepas SN yang sudah tidak dipakai."""
    updated = 0

    # 1. Kumpulkan semua SN yang SAAT INI dipegang
    current_sn_set = set()
    if holder.sn_smartphone: current_sn_set.add(holder.sn_smartphone.strip())
    if holder.sn_pc_laptop: current_sn_set.add(holder.sn_pc_laptop.strip())
    if holder.sn_charger_pc_laptop: current_sn_set.add(holder.sn_charger_pc_laptop.strip())
    if holder.sn_headset: current_sn_set.add(holder.sn_headset.strip())
    if holder.sn_mouse: current_sn_set.add(holder.sn_mouse.strip())
    if holder.sn_converter_lan: current_sn_set.add(holder.sn_converter_lan.strip())
    if holder.sn_hdd_eksternal: current_sn_set.add(holder.sn_hdd_eksternal.strip())

    # 2. Cek semua asset yang saat ini terlink ke pemegang ini
    # Jika SN asset TIDAK ADA di data pemegang saat ini → LEPAS (available)
    if holder.nama_karyawan:
        linked_assets = Asset.query.filter(Asset.pengguna == holder.nama_karyawan).all()
        for a in linked_assets:
            a_sn = (a.serial_number or '').strip()
            if a_sn and a_sn not in current_sn_set:
                # SN ini sudah tidak dipegang lagi → lepas
                a.pengguna = ''
                a.ruangan = ''
                a.project = ''
                a.jabatan = ''
                a.status = 'UNUSED' # Saat dilepas
                a.updated_at = datetime.datetime.utcnow()
                updated += 1

    # 3. Link asset berdasarkan SN yang saat ini dipegang
    for sn in current_sn_set:
        assets = Asset.query.filter(Asset.serial_number == sn).all()
        for a in assets:
            a.pengguna = holder.nama_karyawan
            a.ruangan = holder.ruangan or ''
            a.project = holder.project or ''
            a.jabatan = holder.jabatan or ''
            a.status = 'USED' # Saat ter-link
            a.updated_at = datetime.datetime.utcnow()
            updated += 1

    # 4. Link asset berdasarkan Merk+Type (untuk asset yang tidak punya SN)
    all_types = [
        holder.merk_type_smartphone or '', holder.type_pc_laptop or '',
        holder.type_headset or '', holder.type_mouse or '',
        holder.type_converter_lan or '', holder.type_eksternal or ''
    ]
    for t in all_types:
        if not t.strip(): continue
        assets = Asset.query.filter(
            Asset.serial_number == None,
            db.or_(
                Asset.code_number == t.strip(),
                db.and_(Asset.merk != None, Asset.type_barang != None,
                        (Asset.merk + ' ' + Asset.type_barang) == t.strip())
            )
        ).all()
        for a in assets:
            a.pengguna = holder.nama_karyawan
            a.ruangan = holder.ruangan or ''
            a.project = holder.project or ''
            a.jabatan = holder.jabatan or ''
            a.status = 'assigned'
            a.updated_at = datetime.datetime.utcnow()
            updated += 1

    # 5. Jika edit nama: update asset lama yang masih terlink ke nama lama
    if old_nama and old_nama != holder.nama_karyawan:
        old_assets = Asset.query.filter(Asset.pengguna == old_nama).all()
        for a in old_assets:
            a.pengguna = holder.nama_karyawan
            a.ruangan = holder.ruangan or ''
            a.project = holder.project or ''
            a.jabatan = holder.jabatan or ''
            a.updated_at = datetime.datetime.utcnow()
            updated += 1

    return updated


def _release_asset_from_holder(asset):
    """Lepaskan SN asset dari data Pemegang Asset saat asset dikosongkan."""
    sn = (asset.serial_number or '').strip()
    cn = (asset.code_number or '').strip()
    merk_type = ((asset.merk or '') + ' ' + (asset.type_barang or '')).strip().lower()
    freed = False

    holders = AssetHolder.query.all()
    for h in holders:
        changed = False
        # Cek semua field SN
        sn_fields = [
            ('sn_smartphone', sn), ('sn_pc_laptop', sn), ('sn_charger_pc_laptop', sn),
            ('sn_headset', sn), ('sn_mouse', sn), ('sn_converter_lan', sn), ('sn_hdd_eksternal', sn)
        ]
        for fld, val in sn_fields:
            if val and getattr(h, fld, '').strip() == val:
                setattr(h, fld, '')
                changed = True

        # Cek Code Number
        if not changed and cn:
            if h.sn_smartphone and h.sn_smartphone.strip() == cn:
                h.sn_smartphone = ''; changed = True
            elif h.sn_pc_laptop and h.sn_pc_laptop.strip() == cn:
                h.sn_pc_laptop = ''; changed = True

        # Cek Merk + Type (jika SN kosong)
        if not changed and merk_type and not sn:
            type_fields = [
                ('merk_type_smartphone', h.merk_type_smartphone),
                ('type_pc_laptop', h.type_pc_laptop),
                ('type_headset', h.type_headset),
                ('type_mouse', h.type_mouse),
                ('type_converter_lan', h.type_converter_lan),
                ('type_eksternal', h.type_eksternal)
            ]
            for fld, val in type_fields:
                if val and val.strip().lower() == merk_type:
                    setattr(h, fld, '')
                    changed = True
                    break

        if changed:
            h.updated_at = datetime.datetime.utcnow()
            freed = True

    return freed


def _ah_sn_input(fid, val):
    return '<div class="input-group"><input type="text" name="' + fid + '" class="fc" id="ah_' + fid + '" value="' + hesc(val) + '" placeholder="Scan atau ketik SN..." style="font-family:monospace"><button type="button" class="btn btn-outline-primary" onclick="openBcAH(\'ah_' + fid + '\')" title="Scan Barcode"><i class="fas fa-qrcode"></i></button></div>'


@app.route('/asset_holder')
def asset_holder_list():
    if 'user_id' not in session: return redirect(url_for('login'))
    role = session.get('role')
    holders = AssetHolder.query.order_by(AssetHolder.created_at.desc()).all()
    ce = role in ('root', 'superadmin', 'admin')

    act_btns = ''
    if ce:
        act_btns = '<div class="d-flex gap-1 flex-wrap">'
        act_btns += '<a href="/asset_holder/add" class="btn btn-primary btn-sm"><i class="fas fa-plus me-1"></i>Tambah</a>'
        act_btns += '<button class="btn btn-outline-success btn-sm" onclick="document.getElementById(\'impAH\').click()"><i class="fas fa-file-import me-1"></i>Import</button>'
        act_btns += '<a href="/asset_holder/export/csv" class="btn btn-outline-success btn-sm"><i class="fas fa-file-csv me-1"></i>CSV</a>'
        act_btns += '<a href="/asset_holder/export/xls" class="btn btn-outline-primary btn-sm"><i class="fas fa-file-excel me-1"></i>XLS</a>'
        act_btns += '<a href="/asset_holder/template" class="btn btn-outline-secondary btn-sm"><i class="fas fa-download me-1"></i>Template</a>'
        act_btns += '<button class="btn btn-outline-danger btn-sm" onclick="batchDelAH()"><i class="fas fa-trash me-1"></i>Hapus</button>'
        act_btns += '</div><input type="file" id="impAH" accept=".csv,.xlsx" style="display:none" onchange="impAHFile(this)">'
        act_btns += '</div>'

    rows = ''
    for i, ah in enumerate(holders, 1):
        chk = '<input type="checkbox" class="form-check-input fci" name="ah_sel" value="' + str(ah.id) + '">' if ce else ''
        def mono(v):
            s = str(v or '')
            return '<span title="' + hesc(s) + '" style="font-family:monospace;font-size:11px">' + (s[:16] + '...' if len(s) > 16 else s) + '</span>'

        eb = ''
        if ce:
            eb = '<div class="btn-group btn-group-sm">'
            eb += '<a href="/asset_holder/view/' + str(ah.id) + '" class="btn btn-outline-info" title="Lihat"><i class="fas fa-eye"></i></a>'
            eb += '<a href="/asset_holder/edit/' + str(ah.id) + '" class="btn btn-outline-primary" title="Edit"><i class="fas fa-edit"></i></a>'
            # Tombol Serah Terima Baru
            eb += '<a href="/asset_holder/handover/' + str(ah.id) + '" class="btn btn-outline-warning" title="Serah Terima"><i class="fas fa-file-signature"></i></a>'
            eb += '<a href="#" onclick="cfd(\'/asset_holder/delete/' + str(ah.id) + '\')" class="btn btn-outline-danger" title="Hapus"><i class="fas fa-trash"></i></a>'
            eb += '</div>'

        rows += '<tr><td>' + chk + '</td><td class="text-center">' + str(i) + '</td>'
        rows += '<td><strong>' + (ah.nama_karyawan or '-') + '</strong></td>'
        rows += '<td>' + (ah.project or '-') + '</td>'
        rows += '<td>' + (ah.jabatan or '-') + '</td>'
        rows += '<td>' + (ah.ruangan or '-') + '</td>'
        rows += '<td>' + (ah.no_loker or '-') + '</td>'
        rows += '<td>' + (ah.merk_type_smartphone or '-') + '</td>'
        rows += '<td>' + mono(ah.sn_smartphone) + '</td>'
        rows += '<td class="text-center">' + _ah_foto_thumb(ah.foto_smartphone) + '</td>'
        rows += '<td>' + (ah.type_pc_laptop or '-') + '</td>'
        rows += '<td>' + mono(ah.sn_pc_laptop) + '</td>'
        rows += '<td class="text-center">' + _ah_foto_thumb(ah.foto_pc_laptop) + '</td>'
        rows += '<td>' + mono(ah.sn_charger_pc_laptop) + '</td>'
        rows += '<td class="text-center">' + _ah_foto_thumb(ah.foto_charger_pc_laptop) + '</td>'
        rows += '<td>' + (ah.type_headset or '-') + '</td>'
        rows += '<td>' + mono(ah.sn_headset) + '</td>'
        rows += '<td class="text-center">' + _ah_foto_thumb(ah.foto_headset) + '</td>'
        rows += '<td>' + (ah.type_mouse or '-') + '</td>'
        rows += '<td>' + mono(ah.sn_mouse) + '</td>'
        rows += '<td class="text-center">' + _ah_foto_thumb(ah.foto_mouse) + '</td>'
        rows += '<td>' + (ah.type_converter_lan or '-') + '</td>'
        rows += '<td>' + mono(ah.sn_converter_lan) + '</td>'
        rows += '<td class="text-center">' + _ah_foto_thumb(ah.foto_converter_lan) + '</td>'
        rows += '<td>' + (ah.type_eksternal or '-') + '</td>'
        rows += '<td>' + mono(ah.sn_hdd_eksternal) + '</td>'
        rows += '<td class="text-center">' + _ah_foto_thumb(ah.foto_hdd_eksternal) + '</td>'
        lu = ah.updated_at.strftime('%d/%m/%Y %H:%M') if ah.updated_at else '-'
        rows += '<td style="font-size:11px;color:var(--g5);white-space:nowrap">' + lu + '</td>'
        rows += '<td><div style="min-width:100px">' + eb + '</div></td></tr>'

    ths = '<th style="width:28px"><input type="checkbox" class="form-check-input fci" onclick="tga(this,\'ah_sel\')"></th><th class="text-center" style="width:35px">No</th>'
    for f2, l in AH_FIELDS:
        ths += '<th>' + l + '</th>'
    ths += '<th>Last Update</th><th>Aksi</th>'

    content = '<div class="cd"><div class="ch"><span><i class="fas fa-hand-holding me-2"></i>Pemegang / Pembawa Asset (' + str(len(holders)) + ')</span><div class="d-flex gap-2 flex-wrap">' + act_btns + '</div></div>'
    content += '<div class="p-2 border-bottom"><div class="sbx" style="max-width:300px"><i class="fas fa-search"></i><input type="text" class="fc" placeholder="Cari pemegang asset..." id="srcAH" onkeyup="searchTable(\'srcAH\')"></div></div>'
    content += '<div class="trw" style="max-height:75vh"><table class="tbl"><thead><tr>' + ths + '</tr></thead><tbody>' + rows + '</tbody></table></div></div>'
    content += _ah_bc_modal()
    content += '<script>function batchDelAH(){var ids=[];document.querySelectorAll("input[name=ah_sel]:checked").forEach(function(c){ids.push(c.value)});if(!ids.length){alert("Pilih data dulu!");return}if(confirm("Hapus "+ids.length+" data?"))fetch("/asset_holder/batch_delete",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({ids:ids})}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}function impAHFile(el){var f=el.files[0];if(!f)return;var fd=new FormData();fd.append("file",f);fetch("/asset_holder/import",{method:"POST",body:fd}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}</script>'
    return render_template_string(base('Pemegang / Pembawa Asset', content, 'asset_holder'))


@app.route('/asset_holder/add', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def asset_holder_add():
    if request.method == 'POST':
        ah = AssetHolder()
        # Auto-sync dari karyawan
        nama = request.form.get('nama_karyawan', '').strip()
        ah.nama_karyawan = nama
        if nama:
            emp = Employee.query.filter(Employee.nama.ilike('%' + nama + '%'), Employee.emp_status == 'Aktif').first()
            if emp:
                ah.employee_id = emp.id
                ah.project = request.form.get('project', '').strip() or emp.project or ''
                ah.jabatan = request.form.get('jabatan', '').strip() or emp.jabatan or ''
            else:
                ah.project = request.form.get('project', '').strip()
                ah.jabatan = request.form.get('jabatan', '').strip()
        else:
            ah.project = request.form.get('project', '').strip()
            ah.jabatan = request.form.get('jabatan', '').strip()

        for f2 in AH_STR_FIELDS:
            setattr(ah, f2, request.form.get(f2, ''))
        # Dropdown Ruangan: cek dropdown dulu, kalau kosong cek manual
        ah.ruangan = request.form.get('ruangan', '').strip() or request.form.get('ruangan_manual', '').strip()
        # Dropdown: cek dropdown dulu, kalau kosong cek manual
        ah.merk_type_smartphone = request.form.get('merk_type_smartphone', '').strip() or request.form.get('merk_type_smartphone_manual', '').strip()
        ah.type_pc_laptop = request.form.get('type_pc_laptop', '').strip() or request.form.get('type_pc_laptop_manual', '').strip()
        ah.type_headset = request.form.get('type_headset', '').strip() or request.form.get('type_headset_manual', '').strip()
        ah.type_mouse = request.form.get('type_mouse', '').strip() or request.form.get('type_mouse_manual', '').strip()
        ah.type_converter_lan = request.form.get('type_converter_lan', '').strip() or request.form.get('type_converter_lan_manual', '').strip()
        ah.type_eksternal = request.form.get('type_eksternal', '').strip() or request.form.get('type_eksternal_manual', '').strip()

        for f2 in AH_SN_FIELDS:
            setattr(ah, f2, request.form.get(f2, ''))
        for ff in AH_FOTO_FIELDS:
            setattr(ah, ff, up_file(request.files.get(ff), 'asset_holder'))

        db.session.add(ah)
        try:
            db.session.commit()
            # Auto-sync ke Inventory Asset
            synced = _auto_sync_assets(ah)
            if synced > 0:
                db.session.commit()
                flash('Data pemegang asset berhasil ditambahkan! ' + str(synced) + ' asset diperbarui otomatis.', 'success')
            else:
                flash('Data pemegang asset berhasil ditambahkan!', 'success')
            log_act(session['user_id'], session['username'], 'ADD_ASSET_HOLDER', 'Tambah: ' + ah.nama_karyawan + ' (sync ' + str(synced) + ' asset)')
            return redirect(url_for('asset_holder_list'))
        except Exception as ex:
            db.session.rollback()
            flash('Error: ' + str(ex), 'danger')
    return render_template_string(base('Tambah Pemegang Asset', _ah_form(None), 'asset_holder'))


@app.route('/asset_holder/edit/<ahid>', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def asset_holder_edit(ahid):
    ah = AssetHolder.query.get_or_404(ahid)
    if request.method == 'POST':
        ah.nama_karyawan = request.form.get('nama_karyawan', '').strip()
        nama = ah.nama_karyawan
        if nama:
            emp = Employee.query.filter(Employee.nama.ilike('%' + nama + '%'), Employee.emp_status == 'Aktif').first()
            if emp:
                ah.employee_id = emp.id
                ah.project = request.form.get('project', '').strip() or emp.project or ''
                ah.jabatan = request.form.get('jabatan', '').strip() or emp.jabatan or ''
            else:
                ah.project = request.form.get('project', '').strip()
                ah.jabatan = request.form.get('jabatan', '').strip()
        else:
            ah.project = request.form.get('project', '').strip()
            ah.jabatan = request.form.get('jabatan', '').strip()

        # Dropdown Ruangan: cek dropdown dulu, kalau kosong cek manual
        ah.ruangan = request.form.get('ruangan', '').strip() or request.form.get('ruangan_manual', '').strip()
        # Dropdown: cek dropdown dulu, kalau kosong cek manual
        ah.merk_type_smartphone = request.form.get('merk_type_smartphone', '').strip() or request.form.get('merk_type_smartphone_manual', '').strip()
        ah.type_pc_laptop = request.form.get('type_pc_laptop', '').strip() or request.form.get('type_pc_laptop_manual', '').strip()
        ah.type_headset = request.form.get('type_headset', '').strip() or request.form.get('type_headset_manual', '').strip()
        ah.type_mouse = request.form.get('type_mouse', '').strip() or request.form.get('type_mouse_manual', '').strip()
        ah.type_converter_lan = request.form.get('type_converter_lan', '').strip() or request.form.get('type_converter_lan_manual', '').strip()
        ah.type_eksternal = request.form.get('type_eksternal', '').strip() or request.form.get('type_eksternal_manual', '').strip()

        for f2 in AH_SN_FIELDS:
            setattr(ah, f2, request.form.get(f2, ''))
        for ff in AH_FOTO_FIELDS:
            nf = request.files.get(ff)
            if nf:
                setattr(ah, ff, up_file(nf, 'asset_holder', getattr(ah, ff) or ''))

        ah.updated_at = datetime.datetime.utcnow()
        try:
            old_nama = ah.nama_karyawan  # Simpan nama lama sebelum commit
            db.session.commit()
            # Auto-sync ke Inventory Asset (update data pemegang di semua asset terkait)
            synced = _auto_sync_assets(ah, old_nama=old_nama)
            if synced > 0:
                db.session.commit()
                flash('Data pemegang asset berhasil diupdate! ' + str(synced) + ' asset diperbarui otomatis.', 'success')
            else:
                flash('Data pemegang asset berhasil diupdate!', 'success')
            log_act(session['user_id'], session['username'], 'EDIT_ASSET_HOLDER', 'Edit: ' + ah.nama_karyawan + ' (sync ' + str(synced) + ' asset)')
            return redirect(url_for('asset_holder_list'))
        except Exception as ex:
            db.session.rollback()
            flash('Error: ' + str(ex), 'danger')
    return render_template_string(base('Edit Pemegang Asset', _ah_form(ah), 'asset_holder'))


@app.route('/asset_holder/view/<ahid>')
def asset_holder_view(ahid):
    if 'user_id' not in session: return redirect(url_for('login'))
    ah = AssetHolder.query.get_or_404(ahid)
    info = ''
    for f2, l in AH_FIELDS:
        if f2 in AH_FOTO_FIELDS:
            fp = getattr(ah, f2)
            if fp:
                val = '<a href="/uploads/' + fp + '" target="_blank"><img src="/uploads/' + fp + '" style="max-width:180px;max-height:180px;object-fit:cover;border-radius:10px;border:1px solid var(--g3)" ' + ONERR_HIDE + '></a>'
            else:
                val = '<span class="text-muted" style="font-size:12px">Tidak ada foto</span>'
        elif f2 in AH_SN_FIELDS:
            val = '<span style="font-family:monospace;font-size:13px;font-weight:600;background:var(--g1);padding:4px 10px;border-radius:6px;display:inline-block">' + (getattr(ah, f2) or '-') + '</span>'
        else:
            val = str(getattr(ah, f2) or '-')
        info += '<tr><td width="220" style="background:var(--g1);font-weight:600;font-size:12px;white-space:nowrap">' + l + '</td><td style="font-size:13px">' + val + '</td></tr>'

    content = '<div class="row g-3"><div class="col-lg-8"><div class="cd"><div class="ch"><span><i class="fas fa-hand-holding me-2"></i>Detail Pemegang Asset</span><a href="/asset_holder" class="btn btn-outline-secondary btn-sm"><i class="fas fa-arrow-left me-1"></i>Kembali</a></div>'
    content += '<div class="trw"><table class="tbl">' + info + '</table></div></div></div>'
    content += '<div class="col-lg-4"><div class="cd"><div class="ch">Info Waktu</div><div class="cb" style="font-size:13px">'
    content += '<p class="mb-1"><strong>Dibuat:</strong> ' + (ah.created_at.strftime('%d/%m/%Y %H:%M:%S') if ah.created_at else '-') + '</p>'
    content += '<p class="mb-0"><strong>Diupdate:</strong> ' + (ah.updated_at.strftime('%d/%m/%Y %H:%M:%S') if ah.updated_at else '-') + '</p>'
    content += '</div></div></div></div>'
    return render_template_string(base('Detail Pemegang Asset', content, 'asset_holder'))

@app.route('/asset_holder/handover/<ah_id>', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def asset_holder_handover(ah_id):
    holder = AssetHolder.query.get_or_404(ah_id)
    
    # Cari semua asset yang terhubung ke pemegang ini
    # Pastikan fungsi helper _find_assets_for_holder sudah didefinisikan
    assets = _find_assets_for_holder(holder)
    
    if not assets:
        flash('Tidak ada aset yang tercatat untuk pemegang ini!', 'warning')
        return redirect(url_for('asset_holder_list'))

    if request.method == 'POST':
        # Ambil data tanda tangan & info
        admin_sig = request.form.get('adm_sig', '')
        it_sig = request.form.get('it_sig', '')
        mgr_sig = request.form.get('mgr_sig', '')
        user_sig = request.form.get('usr_sig', '')
        admin_name = request.form.get('adm_n', '')
        it_name = request.form.get('it_n', '')
        mgr_name = request.form.get('mgr_n', '')
        user_name = request.form.get('usr_n', '')
        
        # Simpan Handover untuk setiap Asset
        for a in assets:
            h = AssetHandover(
                asset_id=a.id,
                scope=', '.join([s.strip() for s in (a.scope or '').split(',') if s.strip()]),
                pengguna=holder.nama_karyawan,
                jabatan=holder.jabatan,
                project=holder.project,
                ruangan=holder.ruangan,
                asset_condition='baik',
                catatan=request.form.get('catatan', ''),
                admin_signed='adm_s' in request.form,
                admin_name=admin_name,
                admin_signature=admin_sig,
                it_signed='it_s' in request.form,
                it_name=it_name,
                it_signature=it_sig,
                manager_signed='mgr_s' in request.form,
                manager_name=mgr_name,
                manager_signature=mgr_sig,
                user_signed='usr_s' in request.form,
                user_name=user_name,
                user_signature=user_sig,
                email_sent=False
            )
            db.session.add(h)
            
            # Update status asset jadi USED
            a.status = 'USED'
            a.pengguna = holder.nama_karyawan
            a.updated_at = datetime.datetime.utcnow()
            
        db.session.commit()
        log_act(session['user_id'], session['username'], 'BATCH_HANDOVER', 'Serah terima untuk: ' + holder.nama_karyawan + ' (' + str(len(assets)) + ' asset)')
        flash('Dokumen Serah Terima berhasil disimpan untuk ' + str(len(assets)) + ' aset!', 'success')
        return redirect(url_for('asset_holder_list'))

    # --- FORM GET ---
    # Tampilkan form dengan daftar aset
    asset_rows = ''
    for a in assets:
        asset_rows += '<tr><td>' + (a.jenis or '-') + '</td><td>' + (a.merk or '') + ' ' + (a.type_barang or '') + '</td><td style="font-family:monospace">' + (a.serial_number or '-') + '</td><td>' + (a.code_number or '-') + '</td></tr>'

    # Inisialisasi variabel content (PENTING: Pastikan indentasi ini sejajar dengan 'if request.method...')
    content = '<div class="cd"><div class="ch"><span><i class="fas fa-file-signature me-2"></i>Serah Terima Aset: ' + holder.nama_karyawan + '</span></div><div class="cb">'
    
    # Info Pemegang
    content += '<div class="row mb-3 p-3" style="background:var(--g1);border-radius:8px"><div class="col-md-4"><strong>Nama:</strong> ' + holder.nama_karyawan + '</div><div class="col-md-4"><strong>Jabatan:</strong> ' + (holder.jabatan or '-') + '</div><div class="col-md-4"><strong>Project:</strong> ' + (holder.project or '-') + '</div></div>'
    
    # Tabel Aset
    content += '<h6 style="font-weight:700;margin-bottom:8px">Daftar Aset yang Diserahkan:</h6>'
    content += '<div class="trw" style="max-height:200px;margin-bottom:15px"><table class="tbl"><thead><tr><th>Jenis</th><th>Merk/Type</th><th>Serial Number</th><th>Code</th></tr></thead><tbody>' + asset_rows + '</tbody></table></div>'
    
    # Form Tanda Tangan
    content += '<form method="POST" id="hoF"><div class="row g-3">'
    content += '<div class="col-12"><label class="fl">Catatan</label><textarea name="catatan" class="fc" rows="1"></textarea></div>'
    
    # Tanda Tangan
    signers = [('adm', 'Admin', 'fa-user-shield'), ('it', 'IT', 'fa-laptop-code'), ('mgr', 'Manager', 'fa-user-tie'), ('usr', 'User/Penerima', 'fa-user')]
    for key, lbl, icon in signers:
        content += '<div class="col-md-3"><div class="p-3" style="border:2px solid var(--g2);border-radius:12px"><div class="d-flex align-items-center gap-2 mb-2"><i class="fas ' + icon + '" style="color:var(--p)"></i><strong style="font-size:13px">' + lbl + '</strong></div><input type="text" name="' + key + '_n" class="fc mb-2" placeholder="Nama" style="font-size:12px"><canvas id="sig_' + key + '" width="230" height="80" style="border:1px dashed var(--g3);border-radius:6px;cursor:crosshair;width:100%;background:#fff"></canvas><div class="d-flex gap-1 mt-1"><button type="button" class="btn btn-outline-secondary btn-sm" style="font-size:10px;padding:2px 6px" onclick="clrSig(\'' + key + '\')"><i class="fas fa-eraser"></i></button><div class="form-check ms-auto"><input type="checkbox" name="' + key + '_s" class="form-check-input"><label class="form-check-label" style="font-size:11px">Sahkan</label></div></div><input type="hidden" name="' + key + '_sig" id="sigd_' + key + '"></div></div>'

    content += '</div>'
    content += '<div class="text-end mt-3"><button type="button" class="btn btn-outline-primary me-2" onclick="printBatchHO()"><i class="fas fa-print me-1"></i>Cetak</button><button type="submit" class="btn btn-primary" onclick="colSigs()"><i class="fas fa-save me-1"></i>Simpan</button></div>'
    content += '</form></div></div>'
    
    # Sertakan HTML Print & JS
    # Pastikan fungsi helper _ho_batch_print_html sudah ada
    content += _ho_batch_print_html(holder)
    # Pastikan fungsi helper _ah_bc_js sudah ada (copy dari jawaban sebelumnya)
    content += _ah_bc_js() 
    
    content += '''<script>
    // Init Canvas Signature
    var sC={},sX={},sD={};['adm','it','mgr','usr'].forEach(function(k){var c=document.getElementById("sig_"+k);if(!c)return;sC[k]=c;sX[k]=c.getContext("2d");sD[k]=false;function gp(e){var r=c.getBoundingClientRect();if(e.touches)return{x:e.touches[0].clientX-r.left,y:e.touches[0].clientY-r.top};return{x:e.offsetX,y:e.offsetY}}function dn(e){e.preventDefault();sD[k]=true;var p=gp(e);sX[k].beginPath();sX[k].moveTo(p.x,p.y)}function mv(e){e.preventDefault();if(!sD[k])return;var p=gp(e);sX[k].lineTo(p.x,p.y);sX[k].strokeStyle="#000";sX[k].lineWidth=2;sX[k].lineCap="round";sX[k].stroke()}function up(){sD[k]=false}c.addEventListener("mousedown",dn);c.addEventListener("mousemove",mv);c.addEventListener("mouseup",up);c.addEventListener("mouseleave",up);c.addEventListener("touchstart",dn,{passive:false});c.addEventListener("touchmove",mv,{passive:false});c.addEventListener("touchend",up)});
    function clrSig(k){if(sX[k])sX[k].clearRect(0,0,sC[k].width,sC[k].height);document.getElementById("sigd_"+k).value=""}
    function colSigs(){['adm','it','mgr','usr'].forEach(function(k){var c=sC[k];if(c)document.getElementById("sigd_"+k).value=c.toDataURL()})}
    function printBatchHO(){colSigs();var w=window.open("","","width=900,height=750");w.document.write(document.getElementById("hoPrint").innerHTML);w.document.close();setTimeout(function(){w.print()},500)}
    </script>'''

    return render_template_string(base('Serah Terima Aset', content, 'asset_holder'))

@app.route('/asset_holder/delete/<ahid>')
@role_req('root', 'superadmin', 'admin')
def asset_holder_delete(ahid):
    ah = AssetHolder.query.get_or_404(ahid)
    for ff in AH_FOTO_FIELDS:
        del_file(getattr(ah, ff))
    # Auto-unlink: kembalikan semua asset yang terhubung ke pemegang ini
    freed = 0
    linked_assets = Asset.query.filter(Asset.pengguna == ah.nama_karyawan).all()
    for a in linked_assets:
        a.pengguna = ''
        a.ruangan = ''
        a.project = ''
        a.jabatan = ''
        a.status = 'available'
        a.updated_at = datetime.datetime.utcnow()
        freed += 1
    log_act(session['user_id'], session['username'], 'DEL_ASSET_HOLDER', 'Hapus: ' + ah.nama_karyawan + ' (freed ' + str(freed) + ' asset)')
    db.session.delete(ah)
    db.session.commit()
    msg = 'Data pemegang asset dihapus!'
    if freed > 0:
        msg += ' ' + str(freed) + ' asset dikembalikan ke Available.'
    flash(msg, 'success')
    return redirect(url_for('asset_holder_list'))


@app.route('/asset_holder/batch_delete', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def asset_holder_batch_delete():
    ids = request.json.get('ids', [])
    freed = 0
    deleted_items = []
    deleted_photos = []
    for ahid in ids:
        ah = AssetHolder.query.get(ahid)
        if ah:
            deleted_items.append({
                'id': ahid, 'nama': ah.nama_karyawan or '-',
                'project': ah.project or '', 'jabatan': ah.jabatan or ''
            })
            for ff in AH_FOTO_FIELDS:
                fp = getattr(ah, ff)
                if fp:
                    deleted_photos.append(fp)
                    del_file(fp)
            # Auto-unlink
            linked = Asset.query.filter(Asset.pengguna == ah.nama_karyawan).all()
            for a in linked:
                a.pengguna = ''
                a.ruangan = ''
                a.project = ''
                a.jabatan = ''
                a.status = 'available'
                a.updated_at = datetime.datetime.utcnow()
                freed += 1
            log_act(session['user_id'], session['username'], 'DEL_ASSET_HOLDER',
                     'Hapus: ' + ah.nama_karyawan)
            db.session.delete(ah)
    try:
        db.session.commit()
        log_act_batch(session['user_id'], session['username'], 'BATCH_DELETE_ASSET_HOLDER',
                      'Hapus ' + str(len(deleted_items)) + ' data pemegang asset dari Tabel AssetHolder, ' + str(freed) + ' asset dikembalikan ke Available',
                      items=deleted_items)
        if deleted_photos:
            log_io(uid=session['user_id'], uname=session['username'], action='DELETE_AH_PHOTOS',
                     io_type='UPLOAD_DELETE',
                     io_source='Tabel AssetHolder ({} record dihapus)'.format(len(deleted_items)),
                     io_target='Folder uploads/asset_holder/ ({} file foto dihapus)'.format(len(deleted_photos)),
                     extra={'deleted_photos': deleted_photos[:30]})
        return jsonify({'ok': True, 'freed': freed})
    except Exception:
        return jsonify({'ok': False, 'msg': 'Gagal menghapus'})


@app.route('/asset_holder/export/<fmt>')
@role_req('root', 'superadmin', 'admin')
def asset_holder_export(fmt):
    holders = AssetHolder.query.order_by(AssetHolder.created_at.desc()).all()
    cols = [l for _, l in AH_FIELDS]
    total_count = len(holders)

    if fmt == 'csv':
        si = io.StringIO()
        w = csv.DictWriter(si, fieldnames=cols)
        w.writeheader()
        for ah in holders:
            row = {}
            for f2, l in AH_FIELDS:
                if f2 in AH_FOTO_FIELDS:
                    row[l] = 'Ada' if getattr(ah, f2) else '-'
                else:
                    row[l] = str(getattr(ah, f2) or '')
            w.writerow(row)
        output = make_response(si.getvalue())
        output.headers['Content-Disposition'] = 'attachment; filename=pemegang_asset.csv'
        output.headers['Content-type'] = 'text/csv'
        log_io(uid=session['user_id'], uname=session['username'], action='EXPORT_ASSET_HOLDER',
                 io_type='EXPORT', io_source='Tabel AssetHolder ({} record)'.format(total_count),
                 io_target='File CSV (pemegang_asset.csv)',
                 extra={'row_count': total_count, 'format': 'CSV', 'columns': cols})
        return output
    elif fmt == 'xls' and HAS_XLS:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(cols)
        for ah in holders:
            row = []
            for f2, _ in AH_FIELDS:
                if f2 in AH_FOTO_FIELDS:
                    row.append('Ada' if getattr(ah, f2) else '-')
                else:
                    row.append(str(getattr(ah, f2) or ''))
            ws.append(row)
        si = io.BytesIO()
        wb.save(si)
        si.seek(0)
        log_io(uid=session['user_id'], uname=session['username'], action='EXPORT_ASSET_HOLDER',
                 io_type='EXPORT', io_source='Tabel AssetHolder ({} record)'.format(total_count),
                 io_target='File XLSX (pemegang_asset.xlsx)',
                 extra={'row_count': total_count, 'format': 'XLSX', 'columns': cols})
        return send_file(si, as_attachment=True, download_name='pemegang_asset.xlsx',
                         mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    flash('Format tidak didukung', 'danger')
    return redirect(url_for('asset_holder_list'))


@app.route('/asset_holder/delete_foto/<ahid>/<field>', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def asset_holder_delete_foto(ahid, field):
    ah = AssetHolder.query.get_or_404(ahid)
    if field not in AH_FOTO_FIELDS:
        return jsonify({'ok': False, 'msg': 'Field tidak valid'})
    old_path = getattr(ah, field, '')
    old_filename = os.path.basename(old_path) if old_path else '-'
    if old_path:
        full_path = os.path.join(app.config['UPLOAD_FOLDER'], old_path)
        if os.path.exists(full_path):
            try:
                os.remove(full_path)
            except Exception:
                pass
    setattr(ah, field, '')
    ah.updated_at = datetime.datetime.utcnow()
    try:
        db.session.commit()
        log_io(
            uid=session['user_id'], uname=session['username'],
            action='DELETE_AH_FOTO',
            io_type='UPLOAD_DELETE',
            io_source='Tabel AssetHolder, field {} (karyawan: {}, ID: {})'.format(field, ah.nama_karyawan, ahid),
            io_target='File dihapus: uploads/{} ({} KB)'.format(old_path, os.path.getsize(old_path, 0) / 1024 if old_path else 0),
            filename=old_filename
        )
        return jsonify({'ok': True})
    except Exception as ex:
        return jsonify({'ok': False, 'msg': str(ex)})


@app.route('/asset_holder/import', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def asset_holder_import():
    f = request.files.get('file')
    if not f:
        return jsonify({'ok': False, 'msg': 'No file'})
    
    import_filename = f.filename or ''
    import_filesize = f.content_length or 0
    import_format = 'CSV' if f.filename.endswith('.csv') else ('XLSX' if f.filename.endswith('.xlsx') else 'UNKNOWN')
    
    try:
        if f.filename.endswith('.csv'):
            rows = [{k.strip().lower(): str(v or '') for k, v in r.items()} for r in csv.DictReader(io.StringIO(f.read().decode('utf-8')))]
        elif f.filename.endswith('.xlsx') and HAS_XLS:
            wb = openpyxl.load_workbook(f)
            ws = wb.active
            hdrs = [str(c.value or '').strip().lower() for c in ws[1]]
            rows = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                rd = {}
                for i, v in enumerate(row):
                    if i < len(hdrs):
                        if isinstance(v, (datetime.datetime, datetime.date)):
                            rd[hdrs[i]] = v.strftime('%Y-%m-%d')
                        else:
                            rd[hdrs[i]] = str(v or '')
                rows.append(rd)
        else:
            return jsonify({'ok': False, 'msg': 'Format tidak didukung (hanya .csv atau .xlsx)'})

        # Mapping header variasi ke nama field DB
        hdr_map = {}
        for f2, label in AH_FIELDS:
            hdr_map[label.lower()] = f2
            hdr_map[label.lower().replace(' ', '_')] = f2
            hdr_map[f2] = f2
            # Variasi tambahan yang sering dipakai
            if f2 == 'nama_karyawan':
                hdr_map['nama'] = f2
                hdr_map['name'] = f2
                hdr_map['karyawan'] = f2
            elif f2 == 'sn_smartphone':
                hdr_map['sn hp'] = f2
                hdr_map['sn smartphone'] = f2
            elif f2 == 'sn_pc_laptop':
                hdr_map['sn pc/laptop'] = f2
                hdr_map['sn pc'] = f2
                hdr_map['sn laptop'] = f2
            elif f2 == 'sn_charger_pc_laptop':
                hdr_map['sn charger'] = f2
                hdr_map['sn charger pc/laptop'] = f2
                hdr_map['sn charger pc'] = f2
            elif f2 == 'sn_hdd_eksternal':
                hdr_map['sn hdd'] = f2
                hdr_map['sn hdd external'] = f2
                hdr_map['sn hdd eksternal'] = f2
            elif f2 == 'type_eksternal':
                hdr_map['type hdd eksternal'] = f2
                hdr_map['type hdd external'] = f2
                hdr_map['type hdd'] = f2

        # Kolom foto tidak bisa diimport via file, abaikan
        foto_fields = AH_FOTO_FIELDS

        cnt = 0
        skipped_dup = 0
        imported_names = []  # <-- TAMBAH
        for r in rows:
            # ... existing row processing code ...
            db.session.add(ah)
            cnt += 1
            imported_names.append(ah.nama_karyawan or 'Unknown')  # <-- TAMBAH
        
        db.session.commit()
        
        log_io(
            uid=session['user_id'], uname=session['username'],
            action='IMPORT_ASSET_HOLDER',
            io_type='IMPORT',
            io_source='File {} ({})'.format(import_filename, import_format),
            io_target='Tabel AssetHolder ({} record ditambahkan, {} duplik dilewati)'.format(cnt, skipped_dup),
            filename=import_filename, file_size=import_filesize,
            extra={'row_count': len(rows), 'imported_count': cnt, 'skip_dup_count': skipped_dup,
                   'imported_names': imported_names[:50]}
        )
        msg = str(cnt) + ' data berhasil diimport.'
        if skipped_dup > 0:
            msg += ' (' + str(skipped_dup) + ' duplikat dilewati)'
        return jsonify({'ok': True, 'msg': msg})
    except Exception as ex:
        return jsonify({'ok': False, 'msg': str(ex)})


@app.route('/asset_holder/template')
@role_req('root', 'superadmin', 'admin')
def asset_holder_template():
    wb = openpyxl.Workbook()
    ws = wb.active
    headers = [l for _, l in AH_FIELDS]
    ws.append(headers)
    ws.append([
        'YOGA DIOIKA', 'TRAVELOKA', 'Team Leader', 'LK-001', 'Ruang IT',
        'Samsung Galaxy A54', '351234567890123', '',  # Smartphone
        'ASUS A1400EA - FHD353', 'R5N0CV105747208', '',  # PC/Laptop
        'DELTA 65W', 'DN65A19H200245', '',  # Charger
        'Logitech H390', '2211034567', '',  # Headset
        'Logitech M170', '2211039876', '',  # Mouse
        'USB to RJ45', 'CNV-002345', '',  # Converter LAN
        'WD Elements 1TB', 'STG20001122', '',  # HDD Eksternal
    ])
    ws.append([
        'FITRIA SARI', 'ID EXPRESS', 'Staff CS', 'LK-002', 'Lobby',
        'Samsung Galaxy A33', '359876543210987', '',
        'Lenovo ThinkPad T14', 'MP1A2B3C4D5E6', '',
        'Lenovo 65W', 'LNV65W789012', '',
        'Sony WH-1000XM4', 'SNY001122334', '',
        'Logitech M331', 'LOG331556677', '',
        '', '', '',  # Converter LAN
        'Seagate 2TB', 'STG20001122', '',
    ])
    col_widths = {
        'A': 25, 'B': 18, 'C': 18, 'D': 12, 'E': 16,
        'F': 28, 'G': 22, 'H': 10, 'I': 22, 'J': 22,
        'K': 22, 'L': 22, 'M': 22, 'N': 22, 'O': 22,
        'P': 22, 'Q': 22, 'R': 22, 'S': 22, 'T': 22,
        'U': 28, 'V': 22, 'W': 22, 'X': 22, 'Y': 28,
        'Z': 28, 'AA': 22, 'AB': 10,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    header_font = Font(bold=True, color='FFFFFF', size=11)
    header_fill = PatternFill(start_color='0984E3')
    header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                     top=Side(style='thin'), bottom=Side(style='thin'))
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border
    si = io.BytesIO()
    wb.save(si)
    si.seek(0)
    log_io(uid=session['user_id'], uname=session['username'], action='DOWNLOAD_AH_TEMPLATE',
             io_type='DOWNLOAD', io_source='Template kosong ({} kolom + 2 baris contoh)'.format(len(headers) + 2),
             io_target='File XLSX (template_pemegang_asset.xlsx)',
             extra={'format': 'XLSX', 'columns': headers})
    return send_file(si, as_attachment=True, download_name='template_pemegang_asset.xlsx')

def _ah_form(ah=None):
    v = {}
    if ah:
        for f2, _ in AH_FIELDS:
            v[f2] = str(getattr(ah, f2) or '')
    else:
        for f2, _ in AH_FIELDS:
            v[f2] = ''

    def dd_ah(api_url, field_name, field_label, cur_val, ph='Pilih...'):
        """Generate dropdown + tombol input manual. Data dari Inventory Asset."""
        h = '<div class="col-md-4"><label class="fl">' + field_label + '</label><div class="input-group">'
        h += '<select name="' + field_name + '" class="fs" id="dd_' + field_name + '">'
        h += '<option value="">- ' + ph + ' -</option>'
        h += '</select>'
        h += '<button type="button" class="btn btn-outline-secondary" onclick="toggleManual_' + field_name + '()" title="Input manual"><i class="fas fa-keyboard"></i></button>'
        h += '</div>'
        h += '<input type="text" name="' + field_name + '_manual" class="fc mt-1" id="manual_' + field_name + '" value="' + hesc(cur_val) + '" placeholder="Ketik manual jika tidak ada di daftar..." style="display:none;font-size:12px">'
        h += '</div>'
        return h

    h = '<form method="POST" enctype="multipart/form-data" class="fi">'

    # === SECTION 1: DATA KARYAWAN ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-user-circle me-2"></i>Data Karyawan <small class="text-muted" style="font-size:10px">(otomatis tersinkron)</small></span></div><div class="cb"><div class="row g-3">'
    h += '<div class="col-md-4"><label class="fl">Nama Karyawan *</label>'
    h += '<div class="position-relative"><input type="text" name="nama_karyawan" class="fc" id="ahNama" value="' + hesc(v.get('nama_karyawan', '')) + '" placeholder="Ketik nama karyawan..." oninput="searchEmpAH(this.value)" onblur="setTimeout(function(){document.getElementById(\'empListAH\').style.display=\'none\'},300)" autocomplete="off" required>'
    h += '<div id="empListAH" class="dm" style="display:none;position:absolute;top:100%;left:0;right:0;z-index:1070;max-height:220px;overflow:auto;background:#fff;border:1px solid var(--g3);border-radius:8px;box-shadow:var(--ch)"></div></div></div>'
    h += '<div class="col-md-4"><label class="fl">Project <small class="text-muted">(auto)</small></label><input type="text" name="project" class="fc" id="ahProject" value="' + hesc(v.get('project', '')) + '" style="background:var(--g1)" readonly></div>'
    h += '<div class="col-md-4"><label class="fl">Jabatan <small class="text-muted">(auto)</small></label><input type="text" name="jabatan" class="fc" id="ahJabatan" value="' + hesc(v.get('jabatan', '')) + '" style="background:var(--g1)" readonly></div>'
    h += '<div class="col-md-4"><label class="fl">Ruangan / Posisi</label><div class="input-group"><select name="ruangan" class="fs" id="dd_ruangan"><option value="">- Pilih Ruangan -</option></select><button type="button" class="btn btn-outline-secondary" onclick="toggleManual_ruangan()" title="Input manual"><i class="fas fa-keyboard"></i></button></div><input type="text" name="ruangan_manual" class="fc mt-1" id="manual_ruangan" value="' + hesc(v.get('ruangan', '')) + '" placeholder="Ketik manual jika tidak ada di daftar..." style="display:none;font-size:12px"></div>'
    h += '<div class="col-md-4"><label class="fl">No Loker</label><input type="text" name="no_loker" class="fc" value="' + hesc(v.get('no_loker', '')) + '" placeholder="Nomor loker karyawan"></div>'
    h += '</div></div></div>'

    # === SECTION 2: SMARTPHONE ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-mobile-alt me-2"></i>Smartphone</span></div><div class="cb"><div class="row g-3">'
    h += dd_ah('/api/ah_opt_smartphone', 'merk_type_smartphone', 'Merk / Type Smartphone', v.get('merk_type_smartphone', ''), 'Pilih dari Inventory')
    h += '<div class="col-md-4"><label class="fl">SN Smartphone <i class="fas fa-qrcode text-primary" style="font-size:11px"></i></label>' + _ah_sn_input('sn_smartphone', v.get('sn_smartphone', '')) + '</div>'
    h += _ah_foto_preview(ah, 'foto_smartphone', 'Foto Smartphone') if ah else '<div class="col-md-4"><label class="fl">Foto Smartphone</label><input type="file" name="foto_smartphone" class="fc" accept="image/*"></div>'
    h += '</div></div></div>'

    # === SECTION 3: PC / LAPTOP ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-laptop me-2"></i>PC / Laptop</span></div><div class="cb"><div class="row g-3">'
    h += dd_ah('/api/ah_opt_pclaptop', 'type_pc_laptop', 'Type PC / Laptop', v.get('type_pc_laptop', ''), 'Pilih dari Inventory')
    h += '<div class="col-md-4"><label class="fl">SN PC / Laptop <i class="fas fa-qrcode text-primary" style="font-size:11px"></i></label>' + _ah_sn_input('sn_pc_laptop', v.get('sn_pc_laptop', '')) + '</div>'
    h += _ah_foto_preview(ah, 'foto_pc_laptop', 'Foto PC / Laptop') if ah else '<div class="col-md-4"><label class="fl">Foto PC / Laptop</label><input type="file" name="foto_pc_laptop" class="fc" accept="image/*"></div>'
    h += '</div></div></div>'

    # === SECTION 4: CHARGER PC / LAPTOP ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-plug me-2"></i>Charger PC / Laptop</span></div><div class="cb"><div class="row g-3">'
    h += '<div class="col-md-6"><label class="fl">SN Charger PC / Laptop <i class="fas fa-qrcode text-primary" style="font-size:11px"></i></label>' + _ah_sn_input('sn_charger_pc_laptop', v.get('sn_charger_pc_laptop', '')) + '</div>'
    h += _ah_foto_preview(ah, 'foto_charger_pc_laptop', 'Foto Charger PC / Laptop') if ah else '<div class="col-md-6"><label class="fl">Foto Charger PC / Laptop</label><input type="file" name="foto_charger_pc_laptop" class="fc" accept="image/*"></div>'
    h += '</div></div></div>'

    # === SECTION 5: HEADSET ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-headphones me-2"></i>Headset</span></div><div class="cb"><div class="row g-3">'
    h += dd_ah('/api/ah_opt_headset', 'type_headset', 'Type Headset', v.get('type_headset', ''), 'Pilih dari Inventory')
    h += '<div class="col-md-4"><label class="fl">SN Headset <i class="fas fa-qrcode text-primary" style="font-size:11px"></i></label>' + _ah_sn_input('sn_headset', v.get('sn_headset', '')) + '</div>'
    h += _ah_foto_preview(ah, 'foto_headset', 'Foto Headset') if ah else '<div class="col-md-4"><label class="fl">Foto Headset</label><input type="file" name="foto_headset" class="fc" accept="image/*"></div>'
    h += '</div></div></div>'

    # === SECTION 6: MOUSE ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-mouse-pointer me-2"></i>Mouse</span></div><div class="cb"><div class="row g-3">'
    h += dd_ah('/api/ah_opt_mouse', 'type_mouse', 'Type Mouse', v.get('type_mouse', ''), 'Pilih dari Inventory')
    h += '<div class="col-md-4"><label class="fl">SN Mouse <i class="fas fa-qrcode text-primary" style="font-size:11px"></i></label>' + _ah_sn_input('sn_mouse', v.get('sn_mouse', '')) + '</div>'
    h += _ah_foto_preview(ah, 'foto_mouse', 'Foto Mouse') if ah else '<div class="col-md-4"><label class="fl">Foto Mouse</label><input type="file" name="foto_mouse" class="fc" accept="image/*"></div>'
    h += '</div></div></div>'

    # === SECTION 7: CONVERTER LAN ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-ethernet me-2"></i>Converter LAN</span></div><div class="cb"><div class="row g-3">'
    h += dd_ah('/api/ah_opt_converter', 'type_converter_lan', 'Type Converter LAN', v.get('type_converter_lan', ''), 'Pilih dari Inventory')
    h += '<div class="col-md-4"><label class="fl">SN Converter LAN <i class="fas fa-qrcode text-primary" style="font-size:11px"></i></label>' + _ah_sn_input('sn_converter_lan', v.get('sn_converter_lan', '')) + '</div>'
    h += _ah_foto_preview(ah, 'foto_converter_lan', 'Foto Converter LAN') if ah else '<div class="col-md-4"><label class="fl">Foto Converter LAN</label><input type="file" name="foto_converter_lan" class="fc" accept="image/*"></div>'
    h += '</div></div></div>'

    # === SECTION 8: HDD EKSTERNAL ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-hdd me-2"></i>HDD Eksternal</span></div><div class="cb"><div class="row g-3">'
    h += dd_ah('/api/ah_opt_eksternal', 'type_eksternal', 'Type Eksternal', v.get('type_eksternal', ''), 'Pilih dari Inventory')
    h += '<div class="col-md-4"><label class="fl">SN HDD Eksternal <i class="fas fa-qrcode text-primary" style="font-size:11px"></i></label>' + _ah_sn_input('sn_hdd_eksternal', v.get('sn_hdd_eksternal', '')) + '</div>'
    h += _ah_foto_preview(ah, 'foto_hdd_eksternal', 'Foto HDD Eksternal') if ah else '<div class="col-md-4"><label class="fl">Foto HDD Eksternal</label><input type="file" name="foto_hdd_eksternal" class="fc" accept="image/*"></div>'
    h += '</div></div></div>'

    # === BUTTONS ===
    h += '<div class="text-end mt-3"><button type="submit" class="btn btn-primary" id="ahSubmitBtn"><i class="fas fa-save me-1"></i>Simpan</button><a href="/asset_holder" class="btn btn-outline-secondary ms-2">Batal</a></div>'
    h += '</form>'

    # === MODAL BARCODE + JS ===
    h += _ah_bc_modal()
    h += _ah_bc_js()

    # === JAVASCRIPT: Load dropdowns + toggle manual + submit handler ===
    h += '''<script>
// --- Load dropdown dari Inventory Asset ---
var ddConfigs = [
    {url: '/api/get_options/ruangan', field: 'ruangan', cur: "''' + hesc(v.get('ruangan', '')) + '''", isOptList: true},
    {url: '/api/ah_opt_smartphone', field: 'merk_type_smartphone', cur: "''' + hesc(v.get('merk_type_smartphone', '')) + '''"},
    {url: '/api/ah_opt_pclaptop', field: 'type_pc_laptop', cur: "''' + hesc(v.get('type_pc_laptop', '')) + '''"},
    {url: '/api/ah_opt_headset', field: 'type_headset', cur: "''' + hesc(v.get('type_headset', '')) + '''"},
    {url: '/api/ah_opt_mouse', field: 'type_mouse', cur: "''' + hesc(v.get('type_mouse', '')) + '''"},
    {url: '/api/ah_opt_converter', field: 'type_converter_lan', cur: "''' + hesc(v.get('type_converter_lan', '')) + '''"},
    {url: '/api/ah_opt_eksternal', field: 'type_eksternal', cur: "''' + hesc(v.get('type_eksternal', '')) + '''"}
];

function loadDropdown(cfg, callback) {
    fetch(cfg.url).then(function(r){return r.json()}).then(function(data){
        var sel = document.getElementById('dd_' + cfg.field);
        if(!sel) { if(callback) callback(); return; }
        var phText = cfg.isOptList ? '- Pilih Ruangan -' : '- Pilih dari Inventory -';
        sel.innerHTML = '<option value="">' + phText + '</option>';
        var found = false;
        data.forEach(function(item){
            var opt = document.createElement('option');
            // Support format OptionList [{id, value}] atau format array string biasa
            var val = (typeof item === 'object' && item.value) ? item.value : item;
            opt.value = val;
            opt.textContent = val;
            if(val === cfg.cur){ opt.selected = true; found = true; }
            sel.appendChild(opt);
        });
        // Jika nilai saat ini tidak ada di dropdown, tampilkan manual
        if(cfg.cur && !found){
            var manEl = document.getElementById('manual_' + cfg.field);
            if(manEl){ manEl.style.display = 'block'; manEl.value = cfg.cur; }
        }
        if(callback) callback();
    }).catch(function(){ if(callback) callback(); });
}

// Load semua dropdown berurutan
function loadAllDropdowns(index){
    if(index >= ddConfigs.length) return;
    loadDropdown(ddConfigs[index], function(){
        loadAllDropdowns(index + 1);
    });
}
loadAllDropdowns(0);

function toggleManual_ruangan(){
    var dd = document.getElementById('dd_ruangan');
    var man = document.getElementById('manual_ruangan');
    if(man.style.display === 'none'){
        man.style.display = 'block'; dd.style.display = 'none';
    } else {
        man.style.display = 'none'; dd.style.display = '';
    }
}

// --- Toggle manual input ---
function toggleManual_merk_type_smartphone(){
    var dd = document.getElementById('dd_merk_type_smartphone');
    var man = document.getElementById('manual_merk_type_smartphone');
    if(man.style.display === 'none'){
        man.style.display = 'block'; dd.style.display = 'none';
    } else {
        man.style.display = 'none'; dd.style.display = '';
    }
}
function toggleManual_type_pc_laptop(){
    var dd = document.getElementById('dd_type_pc_laptop');
    var man = document.getElementById('manual_type_pc_laptop');
    if(man.style.display === 'none'){
        man.style.display = 'block'; dd.style.display = 'none';
    } else {
        man.style.display = 'none'; dd.style.display = '';
    }
}
function toggleManual_type_headset(){
    var dd = document.getElementById('dd_type_headset');
    var man = document.getElementById('manual_type_headset');
    if(man.style.display === 'none'){
        man.style.display = 'block'; dd.style.display = 'none';
    } else {
        man.style.display = 'none'; dd.style.display = '';
    }
}
function toggleManual_type_mouse(){
    var dd = document.getElementById('dd_type_mouse');
    var man = document.getElementById('manual_type_mouse');
    if(man.style.display === 'none'){
        man.style.display = 'block'; dd.style.display = 'none';
    } else {
        man.style.display = 'none'; dd.style.display = '';
    }
}
function toggleManual_type_converter_lan(){
    var dd = document.getElementById('dd_type_converter_lan');
    var man = document.getElementById('manual_type_converter_lan');
    if(man.style.display === 'none'){
        man.style.display = 'block'; dd.style.display = 'none';
    } else {
        man.style.display = 'none'; dd.style.display = '';
    }
}
function toggleManual_type_eksternal(){
    var dd = document.getElementById('dd_type_eksternal');
    var man = document.getElementById('manual_type_eksternal');
    if(man.style.display === 'none'){
        man.style.display = 'block'; dd.style.display = 'none';
    } else {
        man.style.display = 'none'; dd.style.display = '';
    }
}

// --- Submit handler: pastikan tidak ada nilai duplikat dari manual ---
document.getElementById("ahSubmitBtn").addEventListener('click', function(){
    var ddFields = ['ruangan','merk_type_smartphone','type_pc_laptop','type_headset','type_mouse','type_converter_lan','type_eksternal'];
    ddFields.forEach(function(f){
        var dd = document.getElementById('dd_' + f);
        var man = document.getElementById('manual_' + f);
        if(dd && man){
            if(dd.style.display === 'none'){
                // Dropdown tersembunyi → pakai nilai manual
                dd.value = man.value;
            } else {
                // Dropdown tampil → kosongkan manual agar tidak ikut terkirim
                man.value = '';
            }
        }
    });
});


// --- Delete Foto ---
function deleteFotoAH(ahid,field){if(!confirm('Hapus foto ini?'))return false;fetch('/asset_holder/delete_foto/'+ahid+'/'+field,{method:'POST',headers:{'Content-Type':'application/json'}}).then(function(r){return r.json()}).then(function(d){if(d.ok){var prev=document.getElementById('prev_'+field);if(prev)prev.remove();location.reload()}else{alert(d.msg)}}).catch(function(err){alert('Gagal: '+err.message)})}
// --- Employee search ---
var empTimerAH=null;
function searchEmpAH(q){clearTimeout(empTimerAH);if(q.length<2){document.getElementById("empListAH").style.display="none";return}empTimerAH=setTimeout(function(){fetch("/api/emp_search?q="+encodeURIComponent(q)).then(function(r){return r.json()}).then(function(d){var el=document.getElementById("empListAH");if(!d.length){el.style.display="none";return}el.innerHTML="";d.forEach(function(e){var item=document.createElement("div");item.style.cssText="padding:8px 12px;cursor:pointer;font-size:13px;border-bottom:1px solid var(--g2)";item.innerHTML='<strong>'+e.nama+'</strong> <span style="color:var(--g5);font-size:11px">('+e.nik+')</span><br><span style="color:var(--p);font-size:11px">'+e.project+' &bull; '+e.jabatan+'</span>';item.onmousedown=function(ev){ev.preventDefault();document.getElementById("ahNama").value=e.nama;document.getElementById("ahProject").value=e.project;document.getElementById("ahJabatan").value=e.jabatan;document.getElementById("empListAH").style.display="none"};item.onmouseover=function(){this.style.background="var(--g1)"};item.onmouseout=function(){this.style.background="#fff"};el.appendChild(item)});el.style.display="block"})},300)}
</script>'''

    return h

# ====================== INVENTORY - SINKRON PEMEGANG ======================
def _fmt_size(size_bytes):
    """Format ukuran file ke human-readable."""
    if not size_bytes or size_bytes == 0:
        return '-'
    for unit in ['B', 'KB', 'MB', 'GB']:
        if size_bytes < 1024:
            return f"{size_bytes:.1f} {unit}"
        size_bytes /= 1024
    return f"{size_bytes:.1f} TB"

def _find_holder_match(asset):
    """Cocokkan asset dengan data pemegang berdasarkan SN, Code Number, dan Merk/Type."""
    holders = AssetHolder.query.all()
    if not holders:
        return None, ''

    asset_sn = (asset.serial_number or '').strip()
    asset_cn = (asset.code_number or '').strip()
    asset_full_type = ((asset.merk or '') + ' ' + (asset.type_barang or '')).strip()

    best = None
    best_score = 0
    best_method = ''

    for ah in holders:
        score = 0
        method = ''

        all_sn = [
            ah.sn_smartphone or '', ah.sn_pc_laptop or '', ah.sn_charger_pc_laptop or '',
            ah.sn_headset or '', ah.sn_mouse or '', ah.sn_converter_lan or '', ah.sn_hdd_eksternal or ''
        ]

        # Prioritas 1: Serial Number exact match
        if asset_sn:
            for idx, sn in enumerate(all_sn):
                if sn.strip() == asset_sn:
                    score = 100
                    method = 'SN'
                    if idx == 2: method = 'SN Charger'
                    break

        # Prioritas 2: Code Number match
        if score == 0 and asset_cn:
            for sn in all_sn:
                if sn.strip() == asset_cn:
                    score = 80
                    method = 'Code'
                    break

        # Prioritas 3: Merk + Type Barang match
        if score == 0 and asset_full_type:
            all_types = [
                ah.merk_type_smartphone or '', ah.type_pc_laptop or '', ah.type_headset or '',
                ah.type_mouse or '', ah.type_converter_lan or '', ah.type_eksternal or ''
            ]
            for t in all_types:
                t_c = t.strip().lower()
                a_c = asset_full_type.lower()
                if t_c and a_c and (t_c == a_c or a_c in t_c or t_c in a_c):
                    score = 50
                    method = 'Type'
                    break

        if score > best_score:
            best_score = score
            best = ah
            best_method = method

    if best and best_score >= 50:
        return best, best_method
    return None, ''


@app.route('/inventory/match_holder')
@role_req('root', 'superadmin', 'admin')
def inventory_match_holder():
    if 'user_id' not in session: return redirect(url_for('login'))

    show = request.args.get('show', 'pending')
    assets = Asset.query.order_by(Asset.created_at.desc()).all()

    rows_pending = ''
    rows_linked = ''
    rows_unmatched = ''
    cnt_pending = 0
    cnt_linked = 0
    cnt_unmatched = 0

    for a in assets:
        match, method = _find_holder_match(a)
        is_linked = a.status in ('assigned', 'used') and a.pengguna

        def mono(v):
            s = str(v or '')
            return '<span style="font-family:monospace;font-size:11px">' + (s[:14] + '..' if len(s) > 14 else s) + '</span>'

        def mbadge(m):
            colors = {'SN': 'badge-s', 'SN Charger': 'badge-teal', 'Code': 'badge-i', 'Type': 'badge-w'}
            return '<span class="badge ' + colors.get(m, 'badge-g') + '">' + m + '</span>'

        asset_info = '<td>' + (a.jenis or '-') + '</td><td style="max-width:120px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + (a.merk or '') + ' ' + (a.type_barang or '') + '</td><td>' + mono(a.code_number) + '</td><td>' + mono(a.serial_number) + '</td>'

        if match and not is_linked:
            cnt_pending += 1
            rows_pending += '<tr><td><input type="checkbox" class="form-check-input fci" name="msel" value="' + str(a.id) + '"></td>'
            rows_pending += asset_info
            rows_pending += '<td><span class="badge badge-g">' + (a.status or '-') + '</span></td><td>' + (a.pengguna or '-') + '</td>'
            rows_pending += '<td><strong>' + match.nama_karyawan + '</strong></td><td>' + (match.ruangan or '-') + '</td><td>' + (match.project or '-') + '</td><td>' + (match.jabatan or '-') + '</td>'
            rows_pending += '<td class="text-center">' + mbadge(method) + '</td>'
            rows_pending += '<td><div class="btn-group btn-group-sm"><button class="btn btn-success btn-sm" onclick="applyM(' + str(a.id) + ',' + str(match.id) + ')" title="Terapkan"><i class="fas fa-check"></i></button><button class="btn btn-outline-primary btn-sm" onclick="manualM(' + str(a.id) + ')" title="Pilih Manual"><i class="fas fa-user-check"></i></button></div></td></tr>'
        elif is_linked:
            cnt_linked += 1
            rows_linked += '<tr><td>-</td>'
            rows_linked += asset_info
            rows_linked += '<td><span class="badge badge-s">' + a.status + '</span></td><td><strong>' + (a.pengguna or '-') + '</strong></td><td>' + (a.ruangan or '-') + '</td><td>' + (a.project or '-') + '</td><td>' + (a.jabatan or '-') + '</td><td>-</td>'
            rows_linked += '<td><button class="btn btn-outline-danger btn-sm" onclick="unlinkM(' + str(a.id) + ')" title="Lepas Tautan"><i class="fas fa-unlink"></i></button></td></tr>'
        else:
            cnt_unmatched += 1
            rows_unmatched += '<tr><td>-</td>'
            rows_unmatched += asset_info
            rows_unmatched += '<td><span class="badge badge-g">' + (a.status or '-') + '</span></td><td>-</td>'
            rows_unmatched += '<td colspan="5" class="text-center text-muted" style="font-size:11px">Tidak ada kecocokan</td><td>-</td>'
            rows_unmatched += '<td><button class="btn btn-outline-primary btn-sm" onclick="manualM(' + str(a.id) + ')" title="Pilih Manual"><i class="fas fa-user-check"></i></button></td></tr>'

    # Stats
    stats = '<div class="row g-3 mb-3">'
    stats += '<div class="col-4"><div class="sc"><div class="si" style="background:#FEF9E7;color:#B7950B"><i class="fas fa-link"></i></div><div class="sv">' + str(cnt_pending) + '</div><div class="sl">Cocok (Pending)</div></div></div>'
    stats += '<div class="col-4"><div class="sc"><div class="si" style="background:#D5F5E3;color:#1E8449"><i class="fas fa-check-double"></i></div><div class="sv">' + str(cnt_linked) + '</div><div class="sl">Terpasang</div></div></div>'
    stats += '<div class="col-4"><div class="sc"><div class="si" style="background:#EAECEE;color:#566573"><i class="fas fa-times-circle"></i></div><div class="sv">' + str(cnt_unmatched) + '</div><div class="sl">Tidak Cocok</div></div></div></div>'

    # Tabs
    tabs = '<ul class="nav nav-tabs mb-3">'
    for tid, tl, tc in [('pending', 'Cocok (Pending)', cnt_pending), ('linked', 'Terpasang', cnt_linked), ('unmatched', 'Tidak Cocok', cnt_unmatched)]:
        cls = 'active' if show == tid else ''
        tabs += '<li class="nav-item"><a class="nav-link ' + cls + '" href="/inventory/match_holder?show=' + tid + '"><i class="fas fa-' + ('link' if tid == 'pending' else 'check-double' if tid == 'linked' else 'times-circle') + ' me-1"></i>' + tl + ' <span class="badge bg-secondary ms-1" style="font-size:9px">' + str(tc) + '</span></a></li>'
    tabs += '</ul>'

    # Info box
    info = '<div class="alert al-i mb-3"><i class="fas fa-info-circle me-2"></i><strong>Logika Pencocokan:</strong> Prioritas 1 = Serial Number (100%), Prioritas 2 = Code Number (80%), Prioritas 3 = Merk + Type Barang (50%). Asset yang cocok akan otomatis berubah status menjadi <strong>Assigned</strong> dan data Pengguna, Ruangan, Project, Jabatan terisi dari Pemegang Asset.</div>'

    # Tables
    th_p = '<th><input type="checkbox" class="form-check-input fci" onclick="tga(this,\'msel\')"></th><th>Jenis</th><th>Merk / Type</th><th>Code</th><th>SN</th><th>Status</th><th>Pengguna</th><th>Pemegang</th><th>Ruangan</th><th>Project</th><th>Jabatan</th><th>Metode</th><th>Aksi</th>'
    th_l = '<th>-</th><th>Jenis</th><th>Merk / Type</th><th>Code</th><th>SN</th><th>Status</th><th>Pengguna</th><th>Ruangan</th><th>Project</th><th>Jabatan</th><th colspan="2">-</th><th>Aksi</th>'
    th_u = '<th>-</th><th>Jenis</th><th>Merk / Type</th><th>Code</th><th>SN</th><th>Status</th><th>-</th><th colspan="5" class="text-center">Keterangan</th><th>Aksi</th>'

    table_html = ''
    if show == 'pending':
        btn = '<button class="btn btn-success btn-sm" onclick="applyAll()" ' + ('disabled' if cnt_pending == 0 else '') + '><i class="fas fa-check-double me-1"></i>Terapkan Semua</button>'
        table_html = '<div class="cd"><div class="ch"><span><i class="fas fa-link me-2"></i>Asset Cocok - Belum Dipasang</span>' + btn + '</div>'
        if rows_pending:
            table_html += '<div class="trw" style="max-height:68vh"><table class="tbl"><thead><tr>' + th_p + '</tr></thead><tbody>' + rows_pending + '</tbody></table></div>'
        else:
            table_html += '<div class="cb text-center text-muted py-4"><i class="fas fa-check-circle fa-2x mb-2 d-block" style="color:#1E8449"></i><strong>Semua asset sudah dipasang!</strong></div>'
        table_html += '</div>'
    elif show == 'linked':
        table_html = '<div class="cd"><div class="ch"><span><i class="fas fa-check-double me-2"></i>Asset Sudah Terpasang (' + str(cnt_linked) + ')</span></div>'
        if rows_linked:
            table_html += '<div class="trw" style="max-height:68vh"><table class="tbl"><thead><tr>' + th_l + '</tr></thead><tbody>' + rows_linked + '</tbody></table></div>'
        else:
            table_html += '<div class="cb text-center text-muted py-4"><i class="fas fa-inbox fa-2x mb-2 d-block" style="color:#DEE2E6"></i><small>Belum ada asset terpasang</small></div>'
        table_html += '</div>'
    else:
        table_html = '<div class="cd"><div class="ch"><span><i class="fas fa-times-circle me-2"></i>Asset Tidak Cocok (' + str(cnt_unmatched) + ')</span></div>'
        if rows_unmatched:
            table_html += '<div class="trw" style="max-height:68vh"><table class="tbl"><thead><tr>' + th_u + '</tr></thead><tbody>' + rows_unmatched + '</tbody></table></div>'
        else:
            table_html += '<div class="cb text-center text-muted py-4"><i class="fas fa-check-circle fa-2x mb-2 d-block" style="color:#1E8449"></i><strong>Semua asset memiliki kecocokan!</strong></div>'
        table_html += '</div>'

    # Manual match modal
    modal = '<div class="modal fade" id="mMod" tabindex="-1"><div class="modal-dialog modal-lg"><div class="modal-content mo"><div class="modal-header mh"><h6 class="modal-title"><i class="fas fa-user-check me-2"></i>Pilih Pemegang Manual</h6><button type="button" class="btn-close" data-bs-dismiss="modal"></button></div><div class="modal-body"><input type="hidden" id="mAid"><div class="mb-3"><div class="sbx"><i class="fas fa-search"></i><input type="text" class="fc" placeholder="Cari nama pemegang..." id="srcM" onkeyup="filterM()"></div></div><div class="trw" style="max-height:400px" id="mList"></div></div><div class="modal-footer"><button type="button" class="btn btn-outline-secondary btn-sm" data-bs-dismiss="modal">Batal</button><button type="button" class="btn btn-primary btn-sm" onclick="confirmM()">Terapkan</button></div></div></div></div>'

    content = stats + info + tabs + table_html + modal
    content += '''<script>
    function applyM(aid,hid){if(!confirm('Terapkan kecocokan? Status asset akan berubah menjadi Assigned.'))return;fetch('/inventory/apply_match/'+aid+'/'+hid,{method:'POST'}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}
    function unlinkM(aid){if(!confirm('Lepas tautan? Status asset akan kembali ke Available.'))return;fetch('/inventory/unlink_match/'+aid,{method:'POST'}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}
    function applyAll(){var ids=[];document.querySelectorAll('input[name=msel]:checked').forEach(function(c){ids.push(c.value)});if(!ids.length){alert('Pilih asset dulu!');return}if(!confirm('Terapkan '+ids.length+' kecocokan sekaligus?'))return;fetch('/inventory/apply_all_matches',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({ids:ids})}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}
    function manualM(aid){document.getElementById('mAid').value=aid;fetch('/api/all_holders').then(function(r){return r.json()}).then(function(data){var el=document.getElementById('mList');el.innerHTML='<table class="tbl"><thead><tr><th>Nama</th><th>Project</th><th>Jabatan</th><th>Ruangan</th><th>Aksi</th></tr></thead><tbody>';data.forEach(function(h){el.innerHTML+='<tr><td><strong>'+h.nama+'</strong></td><td>'+h.project+'</td><td>'+h.jabatan+'</td><td>'+h.ruangan+'</td><td><button class="btn btn-sm btn-success" onclick="selectM('+h.id+')"><i class="fas fa-check"></i></button></td></tr>'});el.innerHTML+='</tbody></table>'});new bootstrap.Modal(document.getElementById('mMod')).show()}
    function selectM(hid){var aid=document.getElementById('mAid').value;bootstrap.Modal.getInstance(document.getElementById('mMod')).hide();applyM(aid,hid)}
    function filterM(){var q=document.getElementById('srcM').value.toLowerCase();var tb=document.getElementById('mList').querySelector('tbody');if(!tb)return;tb.querySelectorAll('tr').forEach(function(r){r.style.display=r.textContent.toLowerCase().includes(q)?'':'none'})}
    </script>'''
    return render_template_string(base('Sinkron Pemegang Asset', content, 'inventory'))


@app.route('/api/all_holders')
def api_all_holders():
    if 'user_id' not in session: return jsonify([])
    holders = AssetHolder.query.order_by(AssetHolder.nama_karyawan).all()
    return jsonify([{'id': h.id, 'nama': h.nama_karyawan or '', 'project': h.project or '', 'jabatan': h.jabatan or '', 'ruangan': h.ruangan or ''} for h in holders])


@app.route('/inventory/apply_match/<aid>/<hid>', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def inventory_apply_match(aid, hid):
    a = Asset.query.get_or_404(aid)
    h = AssetHolder.query.get_or_404(hid)
    a.status = 'assigned'
    a.pengguna = h.nama_karyawan
    a.ruangan = h.ruangan or ''
    a.project = h.project or ''
    a.jabatan = h.jabatan or ''
    a.updated_at = datetime.datetime.utcnow()
    db.session.commit()
    log_io(
        uid=session['user_id'], uname=session['username'],
        action='SYNC_ASSET_FROM_HOLDER',
        io_type='DATA_TRANSFER',
        io_source='Sinkron Pemegang Asset (ID holder: {}, nama: {}) - match manual'.format(hid, h.nama_karyawan),
        io_target='Tabel Asset (ID: {}, code: {}, SN: {}) - status: assigned, pengguna: {}'.format(
            aid, a.code_number or '-', a.serial_number or '-', h.nama_karyawan),
        extra={'asset_id': aid, 'holder_id': hid, 'code_number': a.code_number or '-',
               'serial_number': a.serial_number or '-', 'holder_name': h.nama_karyawan}
    )
    log_act(session['user_id'], session['username'], 'MATCH_ASSET', 'Pasang: ' + (a.merk or '') + ' -> ' + h.nama_karyawan)
    return jsonify({'ok': True})


@app.route('/inventory/unlink_match/<aid>', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def inventory_unlink_match(aid):
    a = Asset.query.get_or_404(aid)
    old_pengguna = a.pengguna or '' # Simpan nama lama
    
    a.status = 'UNUSED' # Kembali ke status Tidak Terpakai
    a.pengguna = ''
    a.ruangan = ''
    a.project = ''
    a.jabatan = ''
    a.updated_at = datetime.datetime.utcnow()
    
    # Lepas SN dari Pemegang Asset
    _release_asset_from_holder(a)
    
    db.session.commit()
    
    log_io(
        uid=session['user_id'], uname=session['username'],
        action='UNLINK_ASSET_HOLDER',
        io_type='DATA_TRANSFER',
        io_source='Sinkron Pemegang Asset - Unlink manual (ID: {}, code: {})'.format(aid, a.code_number or '-'),
        io_target='Tabel Asset (status: UNUSED), dilepas dari: ' + old_pengguna
    )
    log_act(session['user_id'], session['username'], 'UNLINK_ASSET', 'Lepas: ' + (a.merk or '') + ' dari ' + old_pengguna)
    
    return jsonify({'ok': True})


@app.route('/inventory/apply_all_matches', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def inventory_apply_all_matches():
    ids = request.json.get('ids', [])
    cnt = 0
    for aid in ids:
        a = Asset.query.get(int(aid))
        if not a or a.status in ('assigned', 'used'): continue
        match, method = _find_holder_match(a)
        if match:
            a.status = 'assigned'
            a.pengguna = match.nama_karyawan
            a.ruangan = match.ruangan or ''
            a.project = match.project or ''
            a.jabatan = match.jabatan or ''
            a.updated_at = datetime.datetime.utcnow()
            cnt += 1
    try:
        db.session.commit()
        log_act(session['user_id'], session['username'], 'BATCH_MATCH', 'Pasang ' + str(cnt) + ' asset')
        log_io(
            uid=session['user_id'], uname=session['username'],
            action='BATCH_SYNC_ASSET_FROM_HOLDER',
            io_type='DATA_TRANSFER',
            io_source='Sinkron Pemegang Asset - apply all match ({} dipilih, {} berhasil dipasang)'.format(
                len(ids), cnt),
            io_target='Tabel Asset ({} asset status diubah ke assigned + Tabel AssetHolder SN dilepas jika tidak cocok)'.format(cnt),
            extra={'selected_ids': ids[:30], 'matched_count': cnt, 'fail_count': len(ids) - cnt}
        )
        return jsonify({'ok': True, 'cnt': cnt})
    except Exception as ex:
        return jsonify({'ok': False, 'msg': str(ex)})

# ====================== COMPANY DOCUMENTS ======================
@app.route('/documents')
def documents():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    role = session.get('role')
    can_edit = role in ('root', 'superadmin', 'admin')

    # Filters
    f_jenis = request.args.get('jenis', '').strip()
    f_dept = request.args.get('departemen', '').strip()
    f_status = request.args.get('status', '').strip()
    f_search = request.args.get('q', '').strip()

    q = CompanyDocument.query
    if f_jenis:
        q = q.filter(CompanyDocument.jenis_dokumen == f_jenis)
    if f_dept:
        q = q.filter(CompanyDocument.departemen == f_dept)
    if f_status:
        q = q.filter(CompanyDocument.status == f_status)
    if f_search:
        q = q.filter(db.or_(
            CompanyDocument.perihal.ilike('%' + f_search + '%'),
            CompanyDocument.nomor_surat.ilike('%' + f_search + '%'),
            CompanyDocument.pihak_kedua.ilike('%' + f_search + '%'),
            CompanyDocument.deskripsi.ilike('%' + f_search + '%')
        ))
    docs = q.order_by(CompanyDocument.created_at.desc()).all()

    # Stats
    total = len(docs)
    aktif = sum(1 for d in docs if d.status == 'Aktif')
    kadaluarsa = sum(1 for d in docs if d.status == 'Kadaluarsa')
    draf = sum(1 for d in docs if d.status == 'Draf')

    # Jenis & Dept options
    jenis_opts = OptionList.query.filter_by(category='jenis_dokumen').order_by(OptionList.value).all()
    dept_opts = OptionList.query.filter_by(category='departemen').order_by(OptionList.value).all()

    # Build filter params for pagination
    params = []
    if f_jenis: params.append('jenis=' + f_jenis)
    if f_dept: params.append('departemen=' + f_dept)
    if f_status: params.append('status=' + f_status)
    if f_search: params.append('q=' + f_search)
    pstr = '&'.join(params) if params else ''

    # --- STATS CARDS ---
    stats = '<div class="row g-3 mb-3">'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D6EAF8;color:#2471A3"><i class="fas fa-file-alt"></i></div><div class="sv">' + str(total) + '</div><div class="sl">Total Dokumen</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D5F5E3;color:#1E8449"><i class="fas fa-check-circle"></i></div><div class="sv">' + str(aktif) + '</div><div class="sl">Aktif</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#FDEDEC;color:#C0392B"><i class="fas fa-clock"></i></div><div class="sv">' + str(kadaluarsa) + '</div><div class="sl">Kadaluarsa</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#FEF9E7;color:#B7950B"><i class="fas fa-edit"></i></div><div class="sv">' + str(draf) + '</div><div class="sl">Draf</div></div></div>'
    stats += '</div>'

    # --- ACTION BUTTONS ---
    act_btns = ''
    if can_edit:
        act_btns = '<div class="d-flex gap-1 flex-wrap">'
        act_btns += '<a href="/documents/add" class="btn btn-primary btn-sm"><i class="fas fa-plus me-1"></i>Tambah</a>'
        act_btns += '<button class="btn btn-outline-success btn-sm" onclick="document.getElementById(\'impDoc\').click()"><i class="fas fa-file-import me-1"></i>Import</button>'
        act_btns += '<a href="/documents/export/csv' + ('?' + pstr if pstr else '') + '" class="btn btn-outline-primary btn-sm"><i class="fas fa-file-csv me-1"></i>CSV</a>'
        act_btns += '<a href="/documents/export/xls' + ('?' + pstr if pstr else '') + '" class="btn btn-outline-primary btn-sm"><i class="fas fa-file-excel me-1"></i>XLS</a>'
        act_btns += '<a href="/documents/template" class="btn btn-outline-secondary btn-sm"><i class="fas fa-download me-1"></i>Template</a>'
        act_btns += '<button class="btn btn-outline-danger btn-sm" onclick="batchDelDoc()"><i class="fas fa-trash me-1"></i>Hapus</button>'
        act_btns += '</div><input type="file" id="impDoc" accept=".csv,.xlsx" style="display:none" onchange="impDocFile(this)">'

    # --- FILTER FORM ---
    filt = '<form method="GET" class="mb-0"><div class="row g-2 align-items-end">'
    filt += '<div class="col-lg-3"><label class="fl" style="font-size:11px;margin-bottom:2px">Jenis</label><select name="jenis" class="fs" style="font-size:12px" onchange="this.form.submit()"><option value="">Semua Jenis</option>'
    for jo in jenis_opts:
        sel = 'selected' if f_jenis == jo.value else ''
        filt += '<option value="' + hesc(jo.value) + '" ' + sel + '>' + hesc(jo.value) + '</option>'
    filt += '</select></div>'
    filt += '<div class="col-lg-2"><label class="fl" style="font-size:11px;margin-bottom:2px">Departemen</label><select name="departemen" class="fs" style="font-size:12px" onchange="this.form.submit()"><option value="">Semua</option>'
    for do in dept_opts:
        sel = 'selected' if f_dept == do.value else ''
        filt += '<option value="' + hesc(do.value) + '" ' + sel + '>' + hesc(do.value) + '</option>'
    filt += '</select></div>'
    filt += '<div class="col-lg-2"><label class="fl" style="font-size:11px;margin-bottom:2px">Status</label><select name="status" class="fs" style="font-size:12px" onchange="this.form.submit()"><option value="">Semua</option>'
    for st in ['Aktif', 'Kadaluarsa', 'Draf']:
        sel = 'selected' if f_status == st else ''
        filt += '<option value="' + st + '" ' + sel + '>' + st + '</option>'
    filt += '</select></div>'
    filt += '<div class="col-lg-3"><label class="fl" style="font-size:11px;margin-bottom:2px">Cari</label><div class="sbx"><i class="fas fa-search"></i><input type="text" name="q" class="fc" value="' + hesc(f_search) + '" placeholder="Nomor surat, perihal..." style="font-size:12px"></div></div>'
    filt += '<div class="col-lg-2"><button type="submit" class="btn btn-outline-primary btn-sm w-100" style="font-size:12px"><i class="fas fa-filter me-1"></i>Filter</button>'
    if pstr:
        filt += '<a href="/documents" class="btn btn-outline-secondary btn-sm w-100 mt-1" style="font-size:11px"><i class="fas fa-times me-1"></i>Reset</a>'
    filt += '</div></div></form>'

    # --- TABLE ROWS ---
    rows = ''
    for i, d in enumerate(docs, 1):
        chk = '<input type="checkbox" class="form-check-input fci" name="doc_sel" value="' + str(d.id) + '">' if can_edit else ''

        # Nomor surat dengan styling khusus
        no_badge = '<span style="font-family:monospace;font-size:13px;font-weight:700;background:linear-gradient(135deg,#D6EAF8,#EBF5FB);padding:4px 10px;border-radius:6px;letter-spacing:.5px;white-space:nowrap;border:1px solid #AED6F1">' + hesc(d.nomor_surat or '-') + '</span>'

        # Jenis badge warna
        jc = {'SOP': '#0984E3', 'PKS': '#E74C3C', 'Kontrak Perjanjian': '#E74C3C', 'Kontrak': '#E74C3C',
              'MoU': '#8E44AD', 'Surat': '#27AE60', 'SK': '#F39C12', 'Surat Keputusan': '#F39C12',
              'Surat Perintah': '#D35400', 'Berita Acara': '#2C3E50', 'Nota Dinas': '#16A085',
              'Memo': '#7F8C8D', 'Perjanjian': '#C0392B', 'Laporan': '#2980B9',
              'Proposal': '#1ABC9C', 'Klaim': '#E67E22', 'Undangan': '#9B59B6',
              'Addendum': '#34495E', 'Instruksi Kerja': '#2E86C1'}
        jcolor = jc.get(d.jenis_dokumen, '#636E72')

        sb = 'badge-s' if d.status == 'Aktif' else 'badge-d' if d.status == 'Kadaluarsa' else 'badge-w'

        # Cek tanggal berakhir
        end_warn = ''
        if d.tanggal_berakhir:
            today = datetime.date.today()
            days_left = (d.tanggal_berakhir - today).days
            if d.status == 'Aktif' and days_left <= 30 and days_left >= 0:
                end_warn = '<br><span class="badge badge-d" style="font-size:9px"><i class="fas fa-exclamation-triangle me-1"></i>' + str(days_left) + ' hari lagi</span>'
            elif d.status == 'Aktif' and days_left < 0:
                end_warn = '<br><span class="badge badge-d" style="font-size:9px"><i class="fas fa-times-circle me-1"></i>Expired ' + str(abs(days_left)) + ' hari</span>'

        file_link = ''
        if d.file_path:
            fname = os.path.basename(d.file_path)
            file_link = '<a href="/uploads/' + d.file_path + '" target="_blank" class="btn btn-outline-primary btn-sm" style="font-size:10px;padding:2px 6px" title="' + hesc(fname) + '"><i class="fas fa-download me-1"></i>File</a>'
        else:
            file_link = '<span style="color:var(--g5);font-size:10px">-</span>'

        eb = ''
        if can_edit:
            eb = '<div class="btn-group btn-group-sm">'
            eb += '<a href="/documents/view/' + str(d.id) + '" class="btn btn-outline-info" title="Lihat"><i class="fas fa-eye"></i></a>'
            eb += '<a href="/documents/edit/' + str(d.id) + '" class="btn btn-outline-primary" title="Edit"><i class="fas fa-edit"></i></a>'
            eb += '<a href="#" onclick="cfd(\'/documents/delete/' + str(d.id) + '\')" class="btn btn-outline-danger" title="Hapus"><i class="fas fa-trash"></i></a>'
            eb += '</div>'

        rows += '<tr><td>' + chk + '</td><td class="text-center">' + str(i) + '</td>'
        rows += '<td>' + no_badge + '</td>'
        rows += '<td><span class="badge" style="background:' + jcolor + ';color:#fff;font-size:11px">' + hesc(d.jenis_dokumen or '-') + '</span></td>'
        rows += '<td>' + hesc(d.departemen or '-') + '</td>'
        rows += '<td style="max-width:200px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="' + hesc(d.perihal or '') + '">' + hesc(d.perihal or '-') + '</td>'
        rows += '<td>' + fd(d.tanggal) + '</td>'
        rows += '<td>' + fd(d.tanggal_berlaku) + '</td>'
        rows += '<td>' + fd(d.tanggal_berakhir) + end_warn + '</td>'
        rows += '<td style="max-width:130px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-size:11px" title="' + hesc(d.pihak_kedua or '') + '">' + hesc(d.pihak_kedua or '-') + '</td>'
        rows += '<td class="text-end" style="font-size:12px">' + fn(d.nominal) + '</td>'
        rows += '<td><span class="badge ' + sb + '">' + (d.status or '-') + '</span></td>'
        rows += '<td>' + file_link + '</td>'
        rows += '<td><div style="min-width:110px">' + eb + '</div></td></tr>'

    ths = '<th style="width:28px"><input type="checkbox" class="form-check-input fci" onclick="tga(this,\'doc_sel\')" ' + ('' if not can_edit else '') + '></th>'
    ths += '<th class="text-center" style="width:35px">No</th><th>Nomor Surat</th><th>Jenis</th><th>Dept</th><th>Perihal</th><th>Tanggal</th><th>Berlaku</th><th>Berakhir</th><th>Pihak Kedua</th><th class="text-end">Nominal</th><th>Status</th><th>File</th><th>Aksi</th>'

    content = stats
    content += '<div class="cd"><div class="ch"><span><i class="fas fa-file-contract me-2"></i>Dokumen Perusahaan (' + str(total) + ')</span><div class="d-flex gap-2 flex-wrap">' + act_btns + '</div></div>'
    content += '<div class="p-3 border-bottom" style="background:var(--g1);border-radius:0 0 0 0">' + filt + '</div>'
    content += '<div class="trw" style="max-height:72vh"><table class="tbl"><thead><tr>' + ths + '</tr></thead><tbody>' + rows + '</tbody></table></div></div>'

    content += '''<script>
    function impDocFile(el){var f=el.files[0];if(!f)return;var fd=new FormData();fd.append("file",f);fetch("/documents/import",{method:"POST",body:fd}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}
    function batchDelDoc(){var ids=[];document.querySelectorAll("input[name=doc_sel]:checked").forEach(function(c){ids.push(c.value)});if(!ids.length){alert("Pilih data dulu!");return}if(confirm("Hapus "+ids.length+" dokumen?"))fetch("/documents/batch_delete",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({ids:ids})}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}
    </script>'''
    return render_template_string(base('Dokumen Perusahaan', content, 'documents'))


@app.route('/documents/add', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def doc_add():
    if request.method == 'POST':
        jenis = request.form.get('jenis_dokumen', '').strip()
        dept = request.form.get('departemen', '').strip()
        d = CompanyDocument()
        d.nomor_surat = generate_doc_number(jenis, dept)
        d.jenis_dokumen = jenis
        d.departemen = dept
        d.perihal = request.form.get('perihal', '').strip()
        for fld in ('tanggal', 'tanggal_berlaku', 'tanggal_berakhir'):
            v = request.form.get(fld, '')
            setattr(d, fld, datetime.datetime.strptime(v, '%Y-%m-%d').date() if v else None)
        d.pihak_pertama = request.form.get('pihak_pertama', '').strip()
        d.pihak_kedua = request.form.get('pihak_kedua', '').strip()
        nom_str = request.form.get('nominal', '0').replace('.', '').replace(',', '.') or '0'
        d.nominal = float(nom_str) if nom_str else 0
        d.deskripsi = request.form.get('deskripsi', '').strip()
        d.status = request.form.get('status', 'Aktif')
        d.file_path = up_file(request.files.get('file_doc'), 'docs')
        d.created_by = session['user_id']
        db.session.add(d)
    try:
        db.session.commit()
        if d.file_path:
            log_io(
                uid=session['user_id'], uname=session['username'],
                action='UPLOAD_DOCUMENT',
                io_type='UPLOAD',
                io_source='Form Tambah Dokumen - nomor surat: {}, jenis: {}'.format(d.nomor_surat or '-', d.jenis_dokumen or '-'),
                io_target='Folder uploads/docs/ (file: {})'.format(d.file_path),
                filename=os.path.basename(d.file_path),
                extra={'document_id': d.id, 'nomor_surat': d.nomor_surat, 'jenis': d.jenis_dokumen,
                       'perihal': d.perihal}
            )
        flash('Dokumen berhasil ditambahkan! Nomor: ' + d.nomor_surat, 'success')
        log_act(session['user_id'], session['username'], 'ADD_DOC', 'Tambah: ' + d.nomor_surat + ' - ' + d.perihal)
        return redirect(url_for('documents'))
    except Exception as ex:
        db.session.rollback()
        flash('Error: ' + str(ex), 'danger')
    return render_template_string(base('Tambah Dokumen', _doc_form(None), 'documents'))


@app.route('/documents/edit/<did>', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def doc_edit(did):
    d = CompanyDocument.query.get_or_404(did)
    if request.method == 'POST':
        d.jenis_dokumen = request.form.get('jenis_dokumen', '').strip()
        d.departemen = request.form.get('departemen', '').strip()
        d.perihal = request.form.get('perihal', '').strip()
        for fld in ('tanggal', 'tanggal_berlaku', 'tanggal_berakhir'):
            v = request.form.get(fld, '')
            setattr(d, fld, datetime.datetime.strptime(v, '%Y-%m-%d').date() if v else None)
        d.pihak_pertama = request.form.get('pihak_pertama', '').strip()
        d.pihak_kedua = request.form.get('pihak_kedua', '').strip()
        nom_str = request.form.get('nominal', '0').replace('.', '').replace(',', '.') or '0'
        d.nominal = float(nom_str) if nom_str else 0
        d.deskripsi = request.form.get('deskripsi', '').strip()
        d.status = request.form.get('status', 'Aktif')
        nf = request.files.get('file_doc')
        if nf:
            d.file_path = up_file(nf, 'docs', d.file_path or '')
    try:
        db.session.commit()
        if d.file_path:
            log_io(
                uid=session['user_id'], uname=session['username'],
                action='UPDATE_DOCUMENT_FILE',
                io_type='UPLOAD_UPDATE',
                io_source='Form Edit Dokumen - nomor surat: {}'.format(d.nomor_surat),
                io_target='Folder uploads/docs/ - file lama dihapus, file baru: {} (ID: {})'.format(
                    os.path.basename(d.file_path), d.id),
                filename=os.path.basename(d.file_path)
            )
        flash('Dokumen berhasil diupdate!', 'success')
        log_act(session['user_id'], session['username'], 'EDIT_DOC', 'Edit: ' + d.nomor_surat)
        return redirect(url_for('documents'))
    except Exception as ex:
        db.session.rollback()
        flash('Error: ' + str(ex), 'danger')
    return render_template_string(base('Edit Dokumen', _doc_form(d), 'documents'))


@app.route('/documents/view/<did>')
def doc_view(did):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    d = CompanyDocument.query.get_or_404(did)

    jc = {'SOP': '#0984E3', 'PKS': '#E74C3C', 'Kontrak Perjanjian': '#E74C3C', 'Kontrak': '#E74C3C',
          'MoU': '#8E44AD', 'Surat': '#27AE60', 'SK': '#F39C12', 'Surat Keputusan': '#F39C12',
          'Surat Perintah': '#D35400', 'Berita Acara': '#2C3E50', 'Nota Dinas': '#16A085',
          'Memo': '#7F8C8D', 'Perjanjian': '#C0392B', 'Laporan': '#2980B9'}
    jcolor = jc.get(d.jenis_dokumen, '#636E72')

    sb = 'badge-s' if d.status == 'Aktif' else 'badge-d' if d.status == 'Kadaluarsa' else 'badge-w'

    info_rows = ''
    for f2, l in DOC_FIELDS:
        v = getattr(d, f2)
        if f2 in ('tanggal', 'tanggal_berlaku', 'tanggal_berakhir'):
            v = fd(v)
        elif f2 == 'nominal':
            v = fn(v)
        elif f2 == 'nomor_surat':
            v = '<span style="font-family:monospace;font-size:16px;font-weight:800;background:linear-gradient(135deg,#D6EAF8,#EBF5FB);padding:8px 16px;border-radius:8px;letter-spacing:1px;display:inline-block;border:2px solid #AED6F1">' + hesc(str(v or '-')) + '</span>'
        elif f2 == 'jenis_dokumen':
            v = '<span class="badge" style="background:' + jcolor + ';color:#fff;font-size:13px;padding:6px 14px">' + hesc(str(v or '-')) + '</span>'
        elif f2 == 'status':
            v = '<span class="badge ' + sb + '" style="font-size:13px;padding:6px 14px">' + hesc(str(v or '-')) + '</span>'
        else:
            v = str(v or '-')
        info_rows += '<tr><td width="200" style="background:var(--g1);font-weight:600;font-size:13px;white-space:nowrap">' + l + '</td><td style="font-size:13px">' + v + '</td></tr>'

    # File preview
    file_section = ''
    if d.file_path:
        fname = os.path.basename(d.file_path)
        ext = fname.lower().split('.')[-1] if '.' in fname else ''
        if ext in ('pdf',):
            file_section = '<div class="mb-3"><a href="/uploads/' + d.file_path + '" target="_blank" class="btn btn-outline-danger"><i class="fas fa-file-pdf me-2"></i>Lihat / Download ' + hesc(fname) + '</a></div>'
        elif ext in ('jpg', 'jpeg', 'png', 'gif'):
            file_section = '<div class="mb-3"><a href="/uploads/' + d.file_path + '" target="_blank"><img src="/uploads/' + d.file_path + '" style="max-width:100%;max-height:400px;border-radius:10px;border:1px solid var(--g3)" ' + ONERR_HIDE + '></a><br><a href="/uploads/' + d.file_path + '" target="_blank" class="btn btn-outline-primary btn-sm mt-2"><i class="fas fa-download me-1"></i>Download</a></div>'
        else:
            file_section = '<div class="mb-3"><a href="/uploads/' + d.file_path + '" target="_blank" class="btn btn-outline-primary"><i class="fas fa-download me-2"></i>Download ' + hesc(fname) + '</a></div>'

    # Creator info
    creator_name = '-'
    if d.created_by:
        u = User.query.get(d.created_by)
        if u:
            creator_name = u.username

    content = '<div class="row g-3">'
    content += '<div class="col-lg-8"><div class="cd"><div class="ch"><span><i class="fas fa-file-contract me-2"></i>Detail Dokumen</span>'
    content += '<div class="d-flex gap-2"><a href="/documents" class="btn btn-outline-secondary btn-sm"><i class="fas fa-arrow-left me-1"></i>Kembali</a>'
    if session['role'] in ('root', 'superadmin', 'admin'):
        content += '<a href="/documents/edit/' + str(d.id) + '" class="btn btn-outline-primary btn-sm"><i class="fas fa-edit me-1"></i>Edit</a>'
    content += '</div></div>'
    content += file_section
    content += '<div class="trw"><table class="tbl">' + info_rows + '</table></div></div></div>'

    content += '<div class="col-lg-4"><div class="cd"><div class="ch">Info</div><div class="cb" style="font-size:13px">'
    content += '<p class="mb-1"><strong>Dibuat:</strong> ' + (d.created_at.strftime('%d/%m/%Y %H:%M:%S') if d.created_at else '-') + '</p>'
    content += '<p class="mb-1"><strong>Diupdate:</strong> ' + (d.updated_at.strftime('%d/%m/%Y %H:%M:%S') if d.updated_at else '-') + '</p>'
    content += '<p class="mb-0"><strong>Oleh:</strong> ' + creator_name + '</p>'
    content += '</div></div>'

    # Related docs (same jenis & dept)
    related = CompanyDocument.query.filter(
        CompanyDocument.jenis_dokumen == d.jenis_dokumen,
        CompanyDocument.departemen == d.departemen,
        CompanyDocument.id != d.id
    ).order_by(CompanyDocument.created_at.desc()).limit(10).all()
    if related:
        content += '<div class="cd"><div class="ch">Dokumen Terkait</div><div class="trw"><table class="tbl"><thead><tr><th>Nomor</th><th>Perihal</th><th>Status</th></tr></thead><tbody>'
        for rd in related:
            rsb = 'badge-s' if rd.status == 'Aktif' else 'badge-d' if rd.status == 'Kadaluarsa' else 'badge-w'
            content += '<tr><td><span style="font-family:monospace;font-size:11px">' + hesc(rd.nomor_surat or '-') + '</span></td><td style="font-size:12px">' + hesc(rd.perihal or '-') + '</td><td><span class="badge ' + rsb + '">' + rd.status + '</span></td></tr>'
        content += '</tbody></table></div></div>'

    content += '</div></div>'
    return render_template_string(base('Detail Dokumen', content, 'documents'))


@app.route('/documents/delete/<did>')
@role_req('root', 'superadmin', 'admin')
def doc_delete(did):
    d = CompanyDocument.query.get_or_404(did)
    del_file(d.file_path)
    log_act(session['user_id'], session['username'], 'DEL_DOC', 'Hapus: ' + d.nomor_surat)
    db.session.delete(d)
    db.session.commit()
    flash('Dokumen dihapus!', 'success')
    return redirect(url_for('documents'))


@app.route('/documents/batch_delete', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def doc_batch_delete():
    ids = request.json.get('ids', [])
    deleted_items = []
    deleted_files = []
    for did in ids:
        d = CompanyDocument.query.get(did)
        if d:
            deleted_items.append({
                'id': did, 'nomor_surat': d.nomor_surat or '-',
                'jenis': d.jenis_dokumen or '-', 'perihal': d.perihal or '-'
            })
            del_file(d.file_path)
            if d.file_path:
                deleted_files.append(d.file_path)
            log_act(session['user_id'], session['username'], 'DEL_DOC', 'Hapus: ' + d.nomor_surat)
            db.session.delete(d)
    try:
        db.session.commit()
        log_act_batch(session['user_id'], session['username'], 'BATCH_DELETE_DOC',
                      'Hapus ' + str(len(deleted_items)) + ' dokumen dari Tabel CompanyDocument',
                      items=deleted_items)
        if deleted_files:
            log_io(uid=session['user_id'], uname=session['username'], action='DELETE_DOC_FILES',
                     io_type='UPLOAD_DELETE',
                     io_source='Tabel CompanyDocument ({} dokumen dihapus)'.format(len(deleted_items)),
                     io_target='Folder uploads/docs/ ({} file dihapus)'.format(len(deleted_files)),
                     extra={'deleted_files': deleted_files[:30]})
        return jsonify({'ok': True})
    except Exception:
        return jsonify({'ok': False, 'msg': 'Gagal menghapus'})


@app.route('/documents/import', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def doc_import():
    f = request.files.get('file')
    if not f:
        return jsonify({'ok': False, 'msg': 'No file'})
    
    import_filename = f.filename or ''
    import_filesize = f.content_length or 0
    import_format = 'CSV' if f.filename.endswith('.csv') else ('XLSX' if f.filename.endswith('.xlsx') else 'UNKNOWN')
    
    try:
        if f.filename.endswith('.csv'):
            rows = [{k.strip().lower(): str(v or '') for k, v in r.items()} for r in csv.DictReader(io.StringIO(f.read().decode('utf-8')))]
        elif f.filename.endswith('.xlsx') and HAS_XLS:
            wb = openpyxl.load_workbook(f)
            ws = wb.active
            hdrs = [str(c.value or '').strip().lower() for c in ws[1]]
            rows = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                rd = {}
                for i, v in enumerate(row):
                    if i < len(hdrs):
                        if isinstance(v, (datetime.datetime, datetime.date)):
                            rd[hdrs[i]] = v.strftime('%Y-%m-%d')
                        else:
                            rd[hdrs[i]] = str(v or '')
                rows.append(rd)
        else:
            return jsonify({'ok': False, 'msg': 'Format tidak didukung'})

        hdr_map = {}
        for f2, label in DOC_FIELDS:
            hdr_map[f2] = f2
            hdr_map[label.lower()] = f2
            hdr_map[label.lower().replace(' ', '_')] = f2

        cnt = 0
        imported_docs = []  # <-- TAMBAH
        for r in rows:
            d = CompanyDocument()
            # ... existing field assignment code ...
            if not d.nomor_surat:
                d.nomor_surat = generate_doc_number(d.jenis_dokumen, d.departemen)
            d.nama = d.perihal or '-'
            db.session.add(d)
            cnt += 1
            imported_docs.append({  # <-- TAMBAH
                'nomor_surat': d.nomor_surat or '-', 'jenis': d.jenis_dokumen or '-'
            })
        
        db.session.commit()
        
        log_io(
            uid=session['user_id'], uname=session['username'],
            action='IMPORT_DOCUMENTS',
            io_type='IMPORT',
            io_source='File {} ({})'.format(import_filename, import_format),
            io_target='Tabel CompanyDocument ({} dokumen ditambahkan, nomor surat auto-generate)'.format(cnt),
            filename=import_filename, file_size=import_filesize,
            extra={'row_count': len(rows), 'imported_count': cnt, 'imported_docs': imported_docs[:50]}
        )
        return jsonify({'ok': True, 'msg': str(cnt) + ' dokumen diimport'})
    except Exception as ex:
        db.session.rollback()
        log_act(session['user_id'], session['username'], 'IMPORT_DOCUMENTS_ERROR',
                 detail='Gagal import file {} ({}): {}'.format(import_filename, import_format, str(ex)))
        return jsonify({'ok': False, 'msg': str(ex)})


@app.route('/documents/export/<fmt>')
@role_req('root', 'superadmin', 'admin')
def doc_export(fmt):
    f_jenis = request.args.get('jenis', '').strip()
    f_dept = request.args.get('departemen', '').strip()
    f_status = request.args.get('status', '').strip()
    f_search = request.args.get('q', '').strip()

    q = CompanyDocument.query
    if f_jenis: q = q.filter(CompanyDocument.jenis_dokumen == f_jenis)
    if f_dept: q = q.filter(CompanyDocument.departemen == f_dept)
    if f_status: q = q.filter(CompanyDocument.status == f_status)
    if f_search:
        q = q.filter(db.or_(
            CompanyDocument.perihal.ilike('%' + f_search + '%'),
            CompanyDocument.nomor_surat.ilike('%' + f_search + '%'),
            CompanyDocument.pihak_kedua.ilike('%' + f_search + '%')
        ))
    docs = q.order_by(CompanyDocument.created_at.desc()).all()

    cols = [l for _, l in DOC_FIELDS]
    if fmt == 'csv':
        si = io.StringIO()
        w = csv.DictWriter(si, fieldnames=cols)
        w.writeheader()
        for d in docs:
            row = {}
            for f2, l in DOC_FIELDS:
                v = getattr(d, f2)
                if f2 in ('tanggal', 'tanggal_berlaku', 'tanggal_berakhir'):
                    row[l] = fd(v)
                elif f2 == 'nominal':
                    row[l] = v or 0
                else:
                    row[l] = str(v or '')
            w.writerow(row)
        output = make_response(si.getvalue())
        output.headers['Content-Disposition'] = 'attachment; filename=dokumen_perusahaan.csv'
        output.headers['Content-type'] = 'text/csv'
        log_io(uid=session['user_id'], uname=session['username'], action='EXPORT_DOCUMENTS',
                 io_type='EXPORT', io_source='Tabel CompanyDocument ({} record, filter: jenis={}, dept={}, status={}, cari={})'.format(
                     total_count, f_jenis or '-', f_dept or '-', f_status or '-', f_search or '-'),
                 io_target='File {} (dokumen_perusahaan.{})'.format(fmt),
                 extra={'row_count': total_count, 'format': fmt.upper(), 'filter_jenis': f_jenis,
                        'filter_dept': f_dept, 'filter_status': f_status, 'filter_search': f_search})
        return output
    elif fmt == 'xls' and HAS_XLS:
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'Dokumen Perusahaan'
        ws.sheet_properties.tabColor = '0984E3'

        # Styling
        hd_font = Font(bold=True, color='FFFFFF', size=11, name='Calibri')
        hd_fill = PatternFill(start_color='0984E3')
        bd = Border(left=Side(style='thin', color='D5D8DC'), right=Side(style='thin', color='D5D8DC'),
                     top=Side(style='thin', color='D5D8DC'), bottom=Side(style='thin', color='D5D8DC'))
        ca = Alignment(horizontal='center', vertical='center', wrap_text=True)
        la = Alignment(horizontal='left', vertical='center', wrap_text=True)

        ws.append(cols)
        for cell in ws[1]:
            cell.font = hd_font
            cell.fill = hd_fill
            cell.alignment = ca
            cell.border = bd

        for d in docs:
            row = []
            for f2, _ in DOC_FIELDS:
                v = getattr(d, f2)
                if f2 in ('tanggal', 'tanggal_berlaku', 'tanggal_berakhir'):
                    row.append(fd(v))
                elif f2 == 'nominal':
                    row.append(v or 0)
                else:
                    row.append(str(v or ''))
            ws.append(row)
            for cell in ws[ws.max_row]:
                cell.border = bd
                cell.alignment = la

        # Auto-width
        for col_cells in ws.columns:
            mx = 0
            for cell in col_cells:
                if cell.value:
                    mx = max(mx, len(str(cell.value)))
            ws.column_dimensions[col_cells[0].column_letter].width = min(mx + 4, 35)

        # Nomor surat column monospace
        ws.column_dimensions['A'].width = 25

        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions

        si = io.BytesIO()
        wb.save(si)
        si.seek(0)
        return send_file(si, as_attachment=True, download_name='dokumen_perusahaan.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    flash('Format tidak didukung', 'danger')
    return redirect(url_for('documents'))


@app.route('/documents/template')
@role_req('root', 'superadmin', 'admin')
def doc_template():
    wb = openpyxl.Workbook()
    ws = wb.active
    cols = [l for _, l in DOC_FIELDS]
    ws.append(cols)
    # Contoh data
    ws.append(['SOP/IT/001/2025', 'SOP', 'IT', 'SOP Penggunaan Aset IT', '2025-01-15', '2025-01-15', '', 'PT. Perusahaan', '', 0, 'Prosedur penggunaan aset IT perusahaan', 'Aktif'])
    ws.append(['PKS/GA/001/2025', 'PKS', 'GA', 'PKS Kebersihan Gedung', '2025-02-01', '2025-02-01', '2026-01-31', 'PT. Perusahaan', 'PT. Bersih Jaya', 150000000, 'Perjanjian kerja sama kebersihan', 'Aktif'])
    ws.append(['KTR/HR/001/2025', 'Kontrak Perjanjian', 'HRD', 'Kontrak Kerja Karyawan', '2025-03-01', '2025-03-01', '2026-02-28', 'PT. Perusahaan', 'Budi Santoso', 0, 'Kontrak kerja karyawan baru', 'Aktif'])

    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    hd_font = Font(bold=True, color='FFFFFF', size=11)
    hd_fill = PatternFill(start_color='0984E3')
    for cell in ws[1]:
        cell.font = hd_font
        cell.fill = hd_fill

    si = io.BytesIO()
    wb.save(si)
    si.seek(0)
    log_io(uid=session['user_id'], uname=session['username'], action='DOWNLOAD_DOC_TEMPLATE',
             io_type='DOWNLOAD', io_source='Template kosong ({} kolom + 3 baris contoh)'.format(len(cols) + 3),
             io_target='File XLSX (template_dokumen_perusahaan.xlsx)',
             extra={'format': 'XLSX', 'columns': cols})
    return send_file(si, as_attachment=True, download_name='template_dokumen_perusahaan.xlsx')


@app.route('/api/next_doc_number')
def api_next_doc_number():
    if 'user_id' not in session:
        return jsonify({'nomor': ''})
    jenis = request.args.get('jenis', '').strip()
    dept = request.args.get('departemen', '').strip()
    nomor = generate_doc_number(jenis, dept)
    return jsonify({'nomor': nomor})


def _doc_form(d=None):
    vals = {}
    if d:
        for f2, _ in DOC_FIELDS:
            v = getattr(d, f2)
            if f2 in ('tanggal', 'tanggal_berlaku', 'tanggal_berakhir'):
                vals[f2] = fd(v)
            elif f2 == 'nominal':
                vals[f2] = str(int(v)) if v and v == int(v) else str(v or 0)
            else:
                vals[f2] = str(v or '')
        vals['status'] = d.status or 'Aktif'
    else:
        for f2, _ in DOC_FIELDS:
            vals[f2] = '0' if f2 == 'nominal' else ''
        vals['status'] = 'Aktif'

    is_edit = bool(d)
    jenis_opts = OptionList.query.filter_by(category='jenis_dokumen').order_by(OptionList.value).all()
    dept_opts = OptionList.query.filter_by(category='departemen').order_by(OptionList.value).all()

    def dd_opt(cat, name, cur_val, placeholder='Pilih'):
        opts = OptionList.query.filter_by(category=cat).order_by(OptionList.value).all()
        h = '<div class="col-md-4"><label class="fl">' + placeholder + '</label><div class="input-group">'
        h += '<select name="' + name + '" class="fs" id="sel_' + name + '" ' + ('onchange="updateNomor()" ' if name in ('jenis_dokumen', 'departemen') else '') + '>'
        h += '<option value="">- ' + placeholder + ' -</option>'
        for o in opts:
            sel = 'selected' if cur_val == o.value else ''
            h += '<option value="' + hesc(o.value) + '" ' + sel + '>' + hesc(o.value) + '</option>'
        h += '</select>'
        h += '<button type="button" class="btn btn-outline-primary" onclick="showAddOpt(\'' + cat + '\',\'' + name + '\',\'' + placeholder + '\')"><i class="fas fa-plus"></i></button>'
        h += '</div></div>'
        return h

    h = '<form method="POST" enctype="multipart/form-data" class="fi">'

    # === SECTION: NOMOR SURAT (prominent) ===
    h += '<div class="cd" style="border:2px solid var(--p)"><div class="ch" style="background:linear-gradient(135deg,#0984E3,#0652DD)"><span><i class="fas fa-hashtag me-2"></i>Nomor Surat (Otomatis)</span></div><div class="cb text-center py-3">'
    h += '<div id="nomorDisplay" style="font-family:monospace;font-size:28px;font-weight:900;letter-spacing:2px;color:var(--p);background:linear-gradient(135deg,#D6EAF8,#EBF5FB);padding:16px 32px;border-radius:12px;display:inline-block;border:2px dashed #AED6F1">' + hesc(vals.get('nomor_surat', '...')) + '</div>'
    h += '<p class="text-muted mt-2" style="font-size:11px">Format: JENIS/DEPT/URUTAN/TAHUN — Nomor dibuat otomatis saat simpan</p>'
    h += '</div></div>'

    # === SECTION: INFO DOKUMEN ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-info-circle me-2"></i>Informasi Dokumen</span></div><div class="cb"><div class="row g-3">'
    h += dd_opt('jenis_dokumen', 'jenis_dokumen', vals.get('jenis_dokumen', ''), 'Jenis Dokumen')
    h += dd_opt('departemen', 'departemen', vals.get('departemen', ''), 'Departemen')
    h += '<div class="col-md-4"><label class="fl">Perihal *</label><input type="text" name="perihal" class="fc" value="' + hesc(vals.get('perihal', '')) + '" required placeholder="Judul / perihal dokumen"></div>'
    h += '</div></div></div>'

    # === SECTION: TANGGAL ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-calendar-alt me-2"></i>Tanggal</span></div><div class="cb"><div class="row g-3">'
    h += '<div class="col-md-4"><label class="fl">Tanggal</label><input type="date" name="tanggal" class="fc" value="' + vals.get('tanggal', '') + '"></div>'
    h += '<div class="col-md-4"><label class="fl">Tanggal Berlaku</label><input type="date" name="tanggal_berlaku" class="fc" value="' + vals.get('tanggal_berlaku', '') + '"></div>'
    h += '<div class="col-md-4"><label class="fl">Tanggal Berakhir</label><input type="date" name="tanggal_berakhir" class="fc" value="' + vals.get('tanggal_berakhir', '') + '"></div>'
    h += '</div></div></div>'

    # === SECTION: PIHAK ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-handshake me-2"></i>Pihak-Pihak</span></div><div class="cb"><div class="row g-3">'
    h += '<div class="col-md-6"><label class="fl">Pihak Pertama</label><input type="text" name="pihak_pertama" class="fc" value="' + hesc(vals.get('pihak_pertama', '')) + '" placeholder="Nama perusahaan / pihak pertama"></div>'
    h += '<div class="col-md-6"><label class="fl">Pihak Kedua</label><input type="text" name="pihak_kedua" class="fc" value="' + hesc(vals.get('pihak_kedua', '')) + '" placeholder="Nama vendor / pihak kedua"></div>'
    h += '<div class="col-md-4"><label class="fl">Nominal (Rp)</label><input type="text" name="nominal" class="fc" value="' + vals.get('nominal', '0') + '" onkeyup="fmtNum(this)" placeholder="0" style="text-align:right;font-family:monospace"></div>'
    h += '<div class="col-md-4"><label class="fl">Status</label><select name="status" class="fs">'
    for st in ['Aktif', 'Kadaluarsa', 'Draf']:
        sel = 'selected' if vals.get('status') == st else ''
        h += '<option value="' + st + '" ' + sel + '>' + st + '</option>'
    h += '</select></div>'
    h += '</div></div></div>'

    # === SECTION: DESKRIPSI ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-align-left me-2"></i>Deskripsi</span></div><div class="cb">'
    h += '<textarea name="deskripsi" class="fc" rows="4" placeholder="Deskripsi singkat isi dokumen...">' + hesc(vals.get('deskripsi', '')) + '</textarea>'
    h += '</div></div>'

    # === SECTION: FILE UPLOAD ===
    h += '<div class="cd"><div class="ch"><span><i class="fas fa-cloud-upload-alt me-2"></i>Upload File Dokumen</span></div><div class="cb">'
    h += '<div style="border:2px dashed var(--g3);border-radius:12px;padding:30px;text-align:center;background:#FAFBFC;transition:all .2s" id="dropZone">'
    h += '<i class="fas fa-file-upload d-block mb-2" style="font-size:36px;color:var(--p)"></i>'
    h += '<p class="mb-2" style="font-size:13px;color:var(--g7)">Seret & lepas file di sini, atau klik untuk pilih</p>'
    h += '<p style="font-size:11px;color:var(--g5)">Format: PDF, DOC, DOCX, JPG, PNG (Maks 50MB)</p>'
    h += '<input type="file" name="file_doc" class="fc" accept=".pdf,.doc,.docx,.jpg,.jpeg,.png" style="max-width:350px;margin:0 auto">'
    if d and d.file_path:
        fname = os.path.basename(d.file_path)
        h += '<div class="mt-3"><p class="mb-1" style="font-size:12px"><i class="fas fa-paperclip me-1"></i>File saat ini: <strong>' + hesc(fname) + '</strong></p>'
        h += '<a href="/uploads/' + d.file_path + '" target="_blank" class="btn btn-outline-primary btn-sm"><i class="fas fa-eye me-1"></i>Lihat File</a></div>'
    h += '</div></div></div>'

    # === BUTTONS ===
    h += '<div class="text-end mt-3"><button type="submit" class="btn btn-primary" style="padding:10px 30px"><i class="fas fa-save me-2"></i>Simpan Dokumen</button><a href="/documents" class="btn btn-outline-secondary ms-2">Batal</a></div>'
    h += '</form>'

    # === JAVASCRIPT ===
    h += '''<script>
    function updateNomor(){
        var jenis = document.getElementById("sel_jenis_dokumen").value;
        var dept = document.getElementById("sel_departemen").value;
        if(!jenis && !dept){
            document.getElementById("nomorDisplay").textContent = "...";
            return;
        }
        fetch("/api/next_doc_number?jenis="+encodeURIComponent(jenis)+"&departemen="+encodeURIComponent(dept))
        .then(function(r){return r.json()})
        .then(function(d){
            document.getElementById("nomorDisplay").textContent = d.nomor || "...";
        })
        .catch(function(){});
    }
    // Init preview nomor
    updateNomor();

    // Drag & drop
    var dz = document.getElementById("dropZone");
    if(dz){
        dz.addEventListener("dragover",function(e){e.preventDefault();dz.style.borderColor="var(--p)";dz.style.background="#F0F7FF"});
        dz.addEventListener("dragleave",function(e){e.preventDefault();dz.style.borderColor="var(--g3)";dz.style.background="#FAFBFC"});
        dz.addEventListener("drop",function(e){e.preventDefault();var inp=dz.querySelector("input[type=file]");inp.files=e.dataTransfer.files});
    }

    function showAddOpt(cat,sid,pl){var v=prompt("Tambah "+pl+":");if(!v)return;fetch("/api/add_option",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({category:cat,value:v})}).then(function(r){return r.json()}).then(function(d){if(d.ok){var s=document.getElementById(sid);var o=document.createElement("option");o.value=v;o.textContent=v;s.appendChild(o);s.value=v;updateNomor()}else{alert(d.msg)}})}
    </script>'''
    return h

# ====================== SETTINGS ======================
@app.route('/settings')
@role_req('root', 'superadmin', 'admin')
def settings():
    tabs_active = request.args.get('tab', 'accounts')
    ta = tabs_active
    content = '<ul class="nav nav-tabs mb-3">'
    # Tambah tab 'company' di urutan pertama atau kedua
    for tab_id, tab_lbl in [('company', 'Profil Perusahaan'), ('accounts', 'Manajemen Akun'), ('leveling', 'Leveling User'), ('email', 'Setting Email'), ('license', 'Lisensi'), ('location', 'Koordinate & Radius'), ('ruangan', 'Data Ruangan'), ('database', 'Database'), ('domain', 'Domain')]:
        cls = 'active' if ta == tab_id else ''
        content += '<li class="nav-item"><a class="nav-link ' + cls + '" href="/settings?tab=' + tab_id + '">' + tab_lbl + '</a></li>'
    content += '</ul>'

    # ====================== TAB COMPANY (NEW) ======================
    if ta == 'company':
        content += '<div class="cd"><div class="ch"><span><i class="fas fa-building me-2"></i>Profil Perusahaan & Branding</span></div><div class="cb">'
        content += '<div class="alert al-i"><i class="fas fa-info-circle me-2"></i>Logo dan Nama Perusahaan akan tampil di Sidebar aplikasi.</div>'
        content += '<form method="POST" action="/settings/save_company" enctype="multipart/form-data"><div class="row g-3">'
        content += '<div class="col-md-6"><label class="fl">Nama Perusahaan</label><input type="text" name="comp_name" class="fc" value="' + get_set('comp_name', 'HRD System') + '" placeholder="Nama yang tampil di sidebar"></div>'
        content += '<div class="col-md-6"><label class="fl">Logo Perusahaan</label><input type="file" name="comp_logo" class="fc" accept="image/*">'
        current_logo = get_set('comp_logo', '')
        if current_logo:
            content += '<div class="mt-2"><img src="/uploads/' + current_logo + '" style="max-height:60px; border-radius:8px; border:1px solid var(--g3)"><br><small class="text-muted">Logo saat ini: ' + current_logo + '</small></div>'
        content += '</div>'
        content += '<div class="col-12 text-end"><button type="submit" class="btn btn-primary"><i class="fas fa-save me-1"></i>Simpan Perubahan</button></div>'
        content += '</div></form></div></div>'

    # ====================== TAB ACCOUNTS ======================
    elif ta == 'accounts':
        users = User.query.all()
        rows = ''
        for u in users:
            if u.role == 'root':
                rb = 'badge-d'
            elif u.role == 'superadmin':
                rb = 'badge-i'
            elif u.role == 'admin':
                rb = 'badge-w'
            else:
                rb = 'badge-g'
            act_st = '<i class="fas fa-check text-success"></i>' if u.is_active else '<i class="fas fa-times text-danger"></i>'
            eb = '<div class="btn-group btn-group-sm"><a href="/settings/edit_user/' + str(u.id) + '" class="btn btn-outline-primary"><i class="fas fa-edit"></i></a>'
            if u.role != 'root':
                eb += '<a href="/settings/delete_user/' + str(u.id) + '" class="btn btn-outline-danger" onclick="return confirm(\'Yakin?\')"><i class="fas fa-trash"></i></a>'
            eb += '</div>'
            rows += '<tr><td>' + str(u.id) + '</td><td>' + u.username + '</td><td>' + (u.email or '-') + '</td><td><span class="badge ' + rb + '">' + u.role + '</span></td><td>' + act_st + '</td><td>' + eb + '</td></tr>'
        content += '<div class="cd"><div class="ch"><span><i class="fas fa-users-cog me-2"></i>Manajemen Akun</span><a href="/settings/add_user" class="btn btn-primary btn-sm"><i class="fas fa-plus me-1"></i>Tambah User</a></div>'
        content += '<div class="trw"><table class="tbl"><thead><tr><th>ID</th><th>USERNAME</th><th>EMAIL</th><th>ROLE</th><th>AKTIF</th><th>AKSI</th></tr></thead><tbody>' + rows + '</tbody></table></div></div>'

    # ====================== TAB LEVELING ======================
    elif ta == 'leveling':
        # Ambil daftar Level Karyawan dari OptionList
        level_opts = OptionList.query.filter_by(category='level_karyawan').order_by(OptionList.value).all()
        
        content += '<div class="cd"><div class="ch"><span><i class="fas fa-layer-group me-2"></i>Leveling Approval Lamaran</span></div><div class="cb">'
        content += '<div class="alert al-i"><i class="fas fa-info-circle me-2"></i>Pilih "Level Karyawan" yang berhak melakukan approval pada setiap tahapan. Sistem akan otomatis menampilkan user dengan level tersebut saat proses approval.</div>'
        content += '<form method="POST" action="/settings/save_leveling"><div class="row g-3">'
        
        for lv_key, lv_label in [('lv1', 'Leveling 1 (Dokumen/HR)'), ('lv2', 'Leveling 2 (Interview HR)'), ('lv3', 'Leveling 3 (Manager)')]:
            cur_val = get_set(lv_key + '_level')
            content += '<div class="col-md-6"><label class="fl">' + lv_label + '</label><select name="' + lv_key + '" class="fs">'
            content += '<option value="">- Pilih Level Karyawan -</option>'
            for opt in level_opts:
                sel = 'selected' if cur_val == opt.value else ''
                content += '<option value="' + hesc(opt.value) + '" ' + sel + '>' + hesc(opt.value) + '</option>'
            content += '</select></div>'
            
        content += '<div class="col-12 text-end"><button type="submit" class="btn btn-primary"><i class="fas fa-save me-1"></i>Simpan Konfigurasi</button></div></div></form></div></div>'

    # ====================== TAB EMAIL ======================
    elif ta == 'email':
        content += '<div class="cd"><div class="ch">Setting Email Pengirim</div><div class="cb">'
        content += '<form method="POST" action="/settings/save_email"><div class="row g-3">'
        content += '<div class="col-md-6"><label class="fl">Mail Server</label><input type="text" name="mail_server" class="fc" value="' + get_set('mail_server', app.config['MAIL_SERVER']) + '"></div>'
        content += '<div class="col-md-3"><label class="fl">Port</label><input type="number" name="mail_port" class="fc" value="' + get_set('mail_port', str(app.config['MAIL_PORT'])) + '"></div>'
        tls1 = 'selected' if get_set('mail_tls', '1') == '1' else ''
        tls0 = 'selected' if get_set('mail_tls', '1') == '0' else ''
        content += '<div class="col-md-3"><label class="fl">Use TLS</label><select name="mail_tls" class="fs"><option value="1" ' + tls1 + '>Ya</option><option value="0" ' + tls0 + '>Tidak</option></select></div>'
        content += '<div class="col-md-6"><label class="fl">Username/Email</label><input type="text" name="mail_username" class="fc" value="' + get_set('mail_username', '') + '"></div>'
        content += '<div class="col-md-6"><label class="fl">Password</label><input type="password" name="mail_password" class="fc" value="' + get_set('mail_password', '') + '"></div>'
        content += '<div class="col-md-6"><label class="fl">Default Sender</label><input type="text" name="mail_default_sender" class="fc" value="' + get_set('mail_default_sender', '') + '"></div>'
        content += '<div class="col-12 text-end"><button type="submit" class="btn btn-primary"><i class="fas fa-save me-1"></i>Simpan</button>'
        content += '<button type="button" class="btn btn-outline-primary ms-2" onclick="testEmail()"><i class="fas fa-paper-plane me-1"></i>Test Email</button></div></div></form></div></div>'
        content += '<script>function testEmail(){fetch("/settings/test_email",{method:"POST"}).then(function(r){return r.json()}).then(function(d){alert(d.msg)})}</script>'

    # ====================== TAB LICENSE ======================
    elif ta == 'license':
        cur_lic = License.query.filter_by(is_active=True).first()
        lic_info = ''
        if cur_lic:
            pk = LICENSE_PACKAGES.get(cur_lic.package, {})
            lic_info = '<div class="alert al-s"><strong>Lisensi Aktif</strong><br>Paket: ' + pk.get('name', '') + '<br>Kode: ' + cur_lic.code + '<br>Diaktifkan: ' + (fd(cur_lic.activated_at.date()) if cur_lic.activated_at else '-') + '<br>Max Karyawan: ' + str(pk.get('max_emp', 'Unlimited')) + '</div>'
        else:
            lic_info = '<div class="alert al-w">Tidak ada lisensi aktif. Mode Free.</div>'
        gen_btn = ''
        if session['role'] == 'root':
            gen_btn = '<div class="mt-3"><button class="btn btn-accent" onclick="genLic()"><i class="fas fa-key me-1"></i>Generate Kode Lisensi</button><div id="licResult" class="mt-2"></div>'
            gen_btn += '<div class="mt-3"><h6>Aktivasi Manual</h6><form method="POST" action="/settings/activate_lic"><div class="row g-2"><div class="col-md-6"><input type="text" name="lic_code" class="fc" placeholder="Masukkan kode lisensi" maxlength="30" style="text-transform:uppercase"></div>'
            gen_btn += '<div class="col-md-3"><select name="lic_pkg" class="fs"><option value="basic">Basic</option><option value="pro">Pro</option><option value="premium">Premium</option></select></div>'
            gen_btn += '<div class="col-md-3"><button type="submit" class="btn btn-primary w-100">Aktifkan</button></div></div></form></div></div>'
            gen_btn += '<script>function genLic(){fetch("/settings/gen_license").then(function(r){return r.json()}).then(function(d){document.getElementById("licResult").innerHTML=d.code?"<div class=\"al al-s\"><strong>Kode:</strong> "+d.code+"</div>":"<div class=\"al al-d\">Gagal</div>"})}</script>'
        elif session['role'] in ('superadmin', 'admin'):
            gen_btn = '<div class="mt-3"><h6>Aktivasi Lisensi</h6><form method="POST" action="/settings/activate_lic"><div class="row g-2"><div class="col-md-6"><input type="text" name="lic_code" class="fc" placeholder="Masukkan kode lisensi" maxlength="30" style="text-transform:uppercase"></div>'
            gen_btn += '<div class="col-md-6"><button type="submit" class="btn btn-primary w-100">Aktifkan</button></div></div></form></div>'
        pk_info = '<div class="row g-3 mt-2">'
        for pk_key, pk_val in LICENSE_PACKAGES.items():
            menus_str = ', '.join(pk_val['menus'])
            pk_info += '<div class="col-md-4"><div class="cd"><div class="ch">' + pk_val['name'] + '</div><div class="cb"><small>Max Karyawan: ' + str(pk_val['max_emp']) + '<br>Menu: ' + menus_str + '</small></div></div></div>'
        pk_info += '</div>'
        content += '<div class="cd"><div class="ch"><span><i class="fas fa-key me-2"></i>Manajemen Lisensi</span></div><div class="cb">' + lic_info + gen_btn + '</div></div>'
        content += '<div class="cd"><div class="ch">Paket Lisensi</div><div class="cb">' + pk_info + '</div></div>'

    # ====================== TAB LOCATION ======================
    elif ta == 'location':
        content += '<div class="cd"><div class="ch">Koordinate Kantor & Radius</div><div class="cb">'
        content += '<form method="POST" action="/settings/save_location"><div class="row g-3">'
        content += '<div class="col-md-6"><label class="fl">Latitude</label><input type="text" name="office_lat" class="fc" value="' + get_set('office_lat', '-6.2088') + '"></div>'
        content += '<div class="col-md-6"><label class="fl">Longitude</label><input type="text" name="office_lng" class="fc" value="' + get_set('office_lng', '106.8456') + '"></div>'
        content += '<div class="col-md-6"><label class="fl">Radius (meter)</label><input type="number" name="office_radius" class="fc" value="' + get_set('office_radius', '100') + '"></div>'
        content += '<div class="col-md-6"><label class="fl">Nonaktifkan Radius (NIK)</label><textarea name="radius_exempt" class="fc" rows="2" placeholder="NIK1, NIK2, ...">' + get_set('radius_exempt', '') + '</textarea></div>'
        content += '<div class="col-12 text-end"><button type="submit" class="btn btn-primary"><i class="fas fa-save me-1"></i>Simpan</button></div></div></form></div></div>'

    # ====================== TAB RUANGAN ======================
    elif ta == 'ruangan':
        ruangan_list = OptionList.query.filter_by(category='ruangan').order_by(OptionList.value).all()
        rows = ''
        for i, r in enumerate(ruangan_list, 1):
            used_asset = Asset.query.filter(Asset.ruangan.contains(r.value)).count()
            used_ah = AssetHolder.query.filter(AssetHolder.ruangan.contains(r.value)).count()
            total_used = used_asset + used_ah
            rows += '<tr><td class="text-center">' + str(i) + '</td><td><strong>' + r.value + '</strong></td>'
            rows += '<td class="text-center"><span class="badge badge-i">' + str(used_asset) + '</span></td>'
            rows += '<td class="text-center"><span class="badge badge-teal">' + str(used_ah) + '</span></td>'
            rows += '<td class="text-center"><span class="badge ' + ('badge-s' if total_used > 0 else 'badge-g') + '">' + str(total_used) + '</span></td>'
            rows += '<td><div class="btn-group btn-group-sm">'
            rows += '<button class="btn btn-outline-primary btn-sm" onclick="editRuangan(' + str(r.id) + ',\'' + r.value + '\')"><i class="fas fa-edit"></i></button>'
            rows += '<a href="#" onclick="cfd(\'/settings/delete_ruangan/' + str(r.id) + '\')" class="btn btn-outline-danger btn-sm"><i class="fas fa-trash"></i></a>'
            rows += '</div></td></tr>'
        content += '<div class="cd"><div class="ch"><span><i class="fas fa-door-open me-2"></i>Data Ruangan</span></div><div class="cb">'
        content += '<form method="POST" action="/settings/add_ruangan" class="d-flex gap-2 mb-3 align-items-center">'
        content += '<input type="text" name="ruangan_name" class="fc" placeholder="Nama ruangan baru..." style="max-width:350px" required>'
        content += '<button type="submit" class="btn btn-primary btn-sm"><i class="fas fa-plus me-1"></i>Tambah</button>'
        content += '</form>'
        if rows:
            content += '<div class="trw"><table class="tbl"><thead><tr><th class="text-center" style="width:50px">No</th><th>Nama Ruangan</th><th class="text-center" style="width:100px">Dipakai Asset</th><th class="text-center" style="width:100px">Dipakai Pemegang</th><th class="text-center" style="width:80px">Total</th><th style="width:100px">Aksi</th></tr></thead><tbody>' + rows + '</tbody></table></div>'
        else:
            content += '<div class="text-center text-muted py-4"><i class="fas fa-inbox fa-2x mb-2 d-block"></i><small>Belum ada data ruangan</small></div>'
        content += '</div></div>'
        content += '<script>function editRuangan(id,old){var n=prompt("Edit ruangan:",old);if(n&&n!==old){if(!n.trim()){alert("Nama tidak boleh kosong!");return}fetch("/settings/edit_ruangan",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({id:id,value:n.trim()})}).then(function(r){return r.json()}).then(function(d){if(d.ok)location.reload();else alert(d.msg)})}}</script>'

    # ====================== TAB DOMAIN ======================
    elif ta == 'domain':
        domain_val = get_set('domain', '')
        content += '<div class="cd"><div class="ch">Setting Domain</div><div class="cb">'
        content += '<form method="POST" action="/settings/save_domain"><div class="row g-3">'
        content += '<div class="col-md-6"><label class="fl">Domain</label><input type="text" name="domain" class="fc" value="' + domain_val + '" placeholder="https://hrd.yourcompany.com"></div>'
        ssl_le = 'selected' if get_set('ssl', 'letsencrypt') == 'letsencrypt' else ''
        ssl_cu = 'selected' if get_set('ssl', 'letsencrypt') == 'custom' else ''
        content += '<div class="col-md-6"><label class="fl">SSL Certificate</label><select name="ssl" class="fs"><option value="letsencrypt" ' + ssl_le + '>Let\'s Encrypt (Gratis)</option><option value="custom" ' + ssl_cu + '>Custom SSL</option></select></div>'
        content += '<div class="col-12 text-end"><button type="submit" class="btn btn-primary"><i class="fas fa-save me-1"></i>Simpan</button></div></div></form></div></div>'

    # ====================== TAB DATABASE ======================
    elif ta == 'database':
        db_path = app.config['SQLALCHEMY_DATABASE_URI'].replace('sqlite:///', '')
        db_size = os.path.getsize(db_path) if os.path.exists(db_path) else 0
        content += '<div class="cd"><div class="ch">Database</div><div class="cb">'
        content += '<p>Path: <code>' + db_path + '</code></p><p>Ukuran: <strong>' + "{:.2f}".format(db_size / 1024 / 1024) + ' MB</strong></p>'
        content += '<div class="d-flex gap-2 flex-wrap">'
        content += '<a href="/settings/export_db" class="btn btn-primary btn-sm"><i class="fas fa-download me-1"></i>Export Database</a>'
        content += '<form method="POST" action="/settings/import_db" enctype="multipart/form-data" class="d-inline"><input type="file" name="db_file" accept=".db" class="form-control form-control-sm d-inline" style="width:200px"><button type="submit" class="btn btn-warning btn-sm ms-1"><i class="fas fa-upload me-1"></i>Import Database</button></form>'
        content += '<button class="btn btn-danger btn-sm" onclick="if(confirm(\'RESET semua data? TIDAK BISA DIKEMBALIKAN!\'))location.href=\'/settings/reset_db\'"><i class="fas fa-exclamation-triangle me-1"></i>Reset Database</button>'
        content += '</div></div></div>'

    return render_template_string(base('Setting', content, 'settings'))

@app.route('/settings/add_user', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def settings_add_user():
    if request.method == 'POST':
        un = request.form.get('username', '').strip()
        em = request.form.get('email', '').strip()
        rl = request.form.get('role', 'user')
        pw = request.form.get('password', '').strip()
        eid = request.form.get('employee_id', '')

        # Validasi Username
        if not un:
            flash('Username wajib diisi!', 'danger')
            return redirect(url_for('settings_add_user'))
        if User.query.filter_by(username=un).first():
            flash('Username sudah ada!', 'danger')
            return redirect(url_for('settings_add_user'))

        # Validasi Password
        # Jika kosong, generate random 8 karakter
        if not pw:
            pw = secrets.token_urlsafe(6)
            # Opsional: Tampilkan password generated di flash agar admin tahu
            # flash(f'Password otomatis dibuat: {pw}', 'info') 

        u = User(username=un, password=generate_password_hash(pw), email=em, role=rl)
        
        if eid and eid.isdigit():
            u.employee_id = int(eid)
        
        # Hak Akses Menu (Format Baru)
        if rl in ('admin', 'user'):
            perms = {}
            for key, label, icon, parent in MENU_ACCESS_LIST:
                val = request.form.get(f'perm_{key}')
                if val and val != 'none':
                    perms[key] = val
            u.menu_access = json.dumps(perms)
        
        db.session.add(u)
        try:
            db.session.commit()
            flash('User berhasil ditambahkan!', 'success')
            return redirect(url_for('settings', tab='accounts'))
        except Exception as ex:
            flash('Gagal: ' + str(ex), 'danger')

    # GET Request
    role_opts = ''
    role_html = ''
    if session['role'] == 'root':
        role_opts = '<option value="root">Root</option><option value="superadmin">Superadmin</option><option value="admin">Admin</option><option value="user">User</option>'
        role_html = f'<div class="col-md-4"><label class="fl">Role *</label><select name="role" class="fs" id="selRoleAdd">{role_opts}</select></div>'
    else:
        role_html = '<input type="hidden" name="role" value="user">'
        role_html += '<div class="col-md-4"><label class="fl">Role</label><input type="text" class="fc" value="User" readonly style="background:var(--g1)"></div>'

    # Hak Akses Menu HTML
    mc = '<div class="cd" id="menuAccessCard"><div class="ch"><span><i class="fas fa-lock me-2"></i>Hak Akses Menu</span></div><div class="cb">'
    mc += '<div class="alert al-i mb-3"><i class="fas fa-info-circle me-2"></i>Pilih level akses. <strong>Edit</strong> = Bisa ubah. <strong>View</strong> = Hanya lihat.</div>'
    mc += '<div class="table-responsive"><table class="tbl"><thead><tr><th>Menu</th><th style="width:150px">Akses</th></tr></thead><tbody>'
    for key, label, icon, parent in MENU_ACCESS_LIST:
        indent = 'style="padding-left:20px"' if parent else ''
        icon_html = f'<i class="fas {icon} me-1" style="opacity:.6"></i>'
        select_html = f'''
        <select name="perm_{key}" class="fs form-select-sm">
            <option value="none" selected>Tidak Ada</option>
            <option value="view">Lihat (View)</option>
            <option value="edit">Ubah (Edit)</option>
        </select>
        '''
        mc += f'<tr><td {indent}>{icon_html} {label}</td><td>{select_html}</td></tr>'
    mc += '</tbody></table></div></div></div>'

    content = '''
    <div class="cd">
        <div class="ch">Tambah User</div>
        <div class="cb">
            <form method="POST">
                <div class="row g-3">
                    <!-- Pencarian Karyawan -->
                    <div class="col-md-6">
                        <label class="fl"><i class="fas fa-search me-1"></i>Cari Karyawan (Opsional)</label>
                        <div class="position-relative">
                            <input type="text" id="searchEmp" class="fc" placeholder="Ketik Nama / NIK..." autocomplete="off">
                            <input type="hidden" name="employee_id" id="selectedEmpId">
                            <div id="empList" class="dm" style="display:none;position:absolute;top:100%;left:0;right:0;z-index:1000;max-height:250px;overflow:auto;background:#fff;border:1px solid var(--g3);border-radius:8px;box-shadow:var(--ch)"></div>
                        </div>
                        <small class="text-muted">Pilih karyawan untuk auto-fill data. Kosongkan jika input manual.</small>
                    </div>
                    
                    <!-- Username -->
                    <div class="col-md-6">
                        <label class="fl">Username *</label>
                        <input type="text" name="username" id="inpUsername" class="fc" required>
                    </div>
                    
                    <!-- Password -->
                    <div class="col-md-4">
                        <label class="fl">Password</label>
                        <input type="text" name="password" id="inpPassword" class="fc" placeholder="Kosongkan -> auto generate">
                    </div>
                    
                    <!-- Email -->
                    <div class="col-md-4">
                        <label class="fl">Email</label>
                        <input type="email" name="email" id="inpEmail" class="fc">
                    </div>
                    
                    ''' + role_html + '''
                    
                </div>
                
                <div id="menuAccessWrap" style="display:none">
                    ''' + mc + '''
                </div>
                
                <div class="text-end mt-3">
                    <button type="submit" class="btn btn-primary"><i class="fas fa-save me-1"></i>Simpan</button>
                </div>
            </form>
        </div>
    </div>

    <script>
    var timer = null;
    document.getElementById('searchEmp').addEventListener('input', function(e){
        var q = e.target.value;
        clearTimeout(timer);
        if(q.length < 2) { document.getElementById('empList').style.display='none'; return; }
        timer = setTimeout(function(){
            fetch('/api/emp_search?q='+encodeURIComponent(q))
            .then(r => r.json())
            .then(data => {
                var el = document.getElementById('empList');
                el.innerHTML = '';
                if(data.length==0){ el.style.display='none'; return; }
                data.forEach(emp => {
                    var div = document.createElement('div');
                    div.className = 'p-2 border-bottom';
                    div.style.cursor = 'pointer';
                    div.innerHTML = '<strong>'+emp.nama+'</strong> <small class="text-muted">('+emp.nik+')</small><br><small class="text-primary">'+emp.project+' - '+emp.jabatan+'</small>';
                    div.onmousedown = function(){
                        // Fill Form
                        document.getElementById('searchEmp').value = emp.nama;
                        document.getElementById('selectedEmpId').value = emp.id;
                        document.getElementById('inpEmail').value = emp.email || '';
                        
                        // Generate Username: nama.depan + nama.belakang
                        var parts = emp.nama.trim().split(/\s+/);
                        var uname = "";
                        if(parts.length == 1) uname = parts[0].toLowerCase();
                        else uname = parts[0].toLowerCase() + '.' + parts[parts.length-1].toLowerCase();
                        
                        // Clean username
                        uname = uname.replace(/[^a-z0-9.]/g, '');
                        document.getElementById('inpUsername').value = uname;
                        
                        // Clear password field (biarkan kosong/isi manual)
                        document.getElementById('inpPassword').value = '';
                        
                        el.style.display='none';
                    };
                    el.appendChild(div);
                });
                el.style.display='block';
            });
        }, 300);
    });

    // Hide dropdown on blur
    document.getElementById('searchEmp').addEventListener('blur', function(){
        setTimeout(() => { document.getElementById('empList').style.display='none'; }, 200);
    });

    // Show/Hide Menu Access
    function checkRole(){
        var r = document.getElementById('selRoleAdd');
        if(r){
            var w = document.getElementById('menuAccessWrap');
            w.style.display = (r.value === 'admin' || r.value === 'user') ? 'block' : 'none';
        }
    }
    document.getElementById('selRoleAdd').addEventListener('change', checkRole);
    checkRole();
    </script>
    '''
    return render_template_string(base('Tambah User', content, 'settings'))

@app.route('/settings/edit_user/<uid>', methods=['GET', 'POST'])
@role_req('root', 'superadmin', 'admin')
def settings_edit_user(uid):
    u = User.query.get_or_404(uid) # <--- PERBAIKAN TYPO
    
    if request.method == 'POST':
        u.email = request.form.get('email', '')
        u.is_active = 'is_active' in request.form
        
        # Update Password jika diisi
        pw = request.form.get('password', '').strip()
        if pw:
            u.password = generate_password_hash(pw)
        
        # Update Employee ID (bisa di-clear)
        eid = request.form.get('employee_id', '')
        u.employee_id = int(eid) if eid and eid.isdigit() else None
        
        if session['role'] == 'root':
            u.role = request.form.get('role', u.role)
        
        # Update Hak Akses Menu
        if u.role in ('admin', 'user'):
            perms = {}
            for key, label, icon, parent in MENU_ACCESS_LIST:
                val = request.form.get(f'perm_{key}')
                if val and val != 'none':
                    perms[key] = val
            u.menu_access = json.dumps(perms)
        else:
            u.menu_access = None
            
        db.session.commit()
        flash('User diupdate!', 'success')
        return redirect(url_for('settings', tab='accounts'))

    # GET Request
    existing_perms = get_user_permissions(u)
    
    # Ambil data karyawan jika terhubung
    emp_name = ''
    if u.employee_id:
        emp = Employee.query.get(u.employee_id)
        if emp: emp_name = emp.nama

    role_html = ''
    if session['role'] == 'root':
        opts = ''.join([f'<option value="{r}" {"selected" if u.role == r else ""}>{r}</option>' for r in ['root', 'superadmin', 'admin', 'user']])
        role_html = f'<div class="col-md-4"><label class="fl">Role</label><select name="role" class="fs" id="selRoleEdit">{opts}</select></div>'
    else:
        role_html = '<input type="hidden" name="role" value="' + u.role + '">'
        role_html += '<div class="col-md-4"><label class="fl">Role</label><input type="text" class="fc" value="' + u.role + '" readonly style="background:var(--g1)"></div>'

    chked = 'checked' if u.is_active else ''
    show_menu = 'block' if u.role in ('admin', 'user') else 'none'

    # Hak Akses Menu HTML
    mc = '<div class="cd" id="menuAccessCard"><div class="ch"><span><i class="fas fa-lock me-2"></i>Hak Akses Menu</span></div><div class="cb">'
    mc += '<div class="alert al-i mb-3"><i class="fas fa-info-circle me-2"></i>Pilih level akses.</div>'
    mc += '<div class="table-responsive"><table class="tbl"><thead><tr><th>Menu</th><th style="width:150px">Akses</th></tr></thead><tbody>'
    
    for key, label, icon, parent in MENU_ACCESS_LIST:
        indent = 'style="padding-left:20px"' if parent else ''
        icon_html = f'<i class="fas {icon} me-1" style="opacity:.6"></i>'
        current_val = existing_perms.get(key, 'none')
        
        select_html = f'''
        <select name="perm_{key}" class="fs form-select-sm">
            <option value="none" {"selected" if current_val == "none" else ""}>Tidak Ada</option>
            <option value="view" {"selected" if current_val == "view" else ""}>Lihat (View)</option>
            <option value="edit" {"selected" if current_val == "edit" else ""}>Ubah (Edit)</option>
        </select>
        '''
        mc += f'<tr><td {indent}>{icon_html} {label}</td><td>{select_html}</td></tr>'
    mc += '</tbody></table></div></div></div>'

    # Gunakan string biasa (bukan f-string) untuk menghindari error kurung kurawal di Javascript
    content = '''
    <div class="cd">
        <div class="ch">Edit User: ''' + u.username + '''</div>
        <div class="cb">
            <form method="POST">
                <div class="row g-3">
                    <!-- Pencarian Karyawan -->
                    <div class="col-md-6">
                        <label class="fl"><i class="fas fa-search me-1"></i>Cari Karyawan (Opsional)</label>
                        <div class="position-relative">
                            <input type="text" id="searchEmp" class="fc" placeholder="Ketik Nama / NIK..." autocomplete="off" value="''' + emp_name + '''">
                            <input type="hidden" name="employee_id" id="selectedEmpId" value="''' + str(u.employee_id or '') + '''">
                            <div id="empList" class="dm" style="display:none;position:absolute;top:100%;left:0;right:0;z-index:1000;max-height:250px;overflow:auto;background:#fff;border:1px solid var(--g3);border-radius:8px;box-shadow:var(--ch)"></div>
                        </div>
                        <small class="text-muted">Pilih karyawan untuk update relasi.</small>
                    </div>
                    
                    <!-- Username -->
                    <div class="col-md-6">
                        <label class="fl">Username *</label>
                        <input type="text" name="username" id="inpUsername" class="fc" value="''' + (u.username or '') + '''" required>
                    </div>
                    
                    <!-- Password -->
                    <div class="col-md-4">
                        <label class="fl">Password Baru</label>
                        <input type="text" name="password" id="inpPassword" class="fc" placeholder="Kosongkan jika tidak diubah">
                    </div>
                    
                    <!-- Email -->
                    <div class="col-md-4">
                        <label class="fl">Email</label>
                        <input type="email" name="email" id="inpEmail" class="fc" value="''' + (u.email or '') + '''">
                    </div>
                    
                    ''' + role_html + '''
                    
                    <div class="col-md-4">
                        <label class="fl">Status</label>
                        <div class="form-check"><input type="checkbox" name="is_active" class="form-check-input" ''' + chked + '''><label class="form-check-label">Aktif</label></div>
                    </div>
                </div>
                
                <div id="menuAccessWrap" style="display:''' + show_menu + '''">
                    ''' + mc + '''
                </div>
                
                <div class="text-end mt-3">
                    <button type="submit" class="btn btn-primary"><i class="fas fa-save me-1"></i>Simpan</button>
                </div>
            </form>
        </div>
    </div>

    <script>
    var timer = null;
    document.getElementById('searchEmp').addEventListener('input', function(e){
        var q = e.target.value;
        clearTimeout(timer);
        if(q.length < 2) { document.getElementById('empList').style.display='none'; return; }
        timer = setTimeout(function(){
            fetch('/api/emp_search?q='+encodeURIComponent(q))
            .then(r => r.json())
            .then(data => {
                var el = document.getElementById('empList');
                el.innerHTML = '';
                if(data.length==0){ el.style.display='none'; return; }
                data.forEach(emp => {
                    var div = document.createElement('div');
                    div.className = 'p-2 border-bottom';
                    div.style.cursor = 'pointer';
                    div.innerHTML = '<strong>'+emp.nama+'</strong> <small class="text-muted">('+emp.nik+')</small><br><small class="text-primary">'+emp.project+' - '+emp.jabatan+'</small>';
                    div.onmousedown = function(){
                        document.getElementById('searchEmp').value = emp.nama;
                        document.getElementById('selectedEmpId').value = emp.id;
                        document.getElementById('inpEmail').value = emp.email || '';
                        
                        // Update Username otomatis
                        var parts = emp.nama.trim().split(/\s+/);
                        var uname = "";
                        if(parts.length == 1) uname = parts[0].toLowerCase();
                        else uname = parts[0].toLowerCase() + '.' + parts[parts.length-1].toLowerCase();
                        uname = uname.replace(/[^a-z0-9.]/g, '');
                        document.getElementById('inpUsername').value = uname;
                        
                        el.style.display='none';
                    };
                    el.appendChild(div);
                });
                el.style.display='block';
            });
        }, 300);
    });

    document.getElementById('searchEmp').addEventListener('blur', function(){
        setTimeout(function(){ document.getElementById('empList').style.display='none'; }, 200);
    });

    function checkRoleEdit(){
        var r = document.getElementById('selRoleEdit');
        if(r){
            var w = document.getElementById('menuAccessWrap');
            w.style.display = (r.value === 'admin' || r.value === 'user') ? 'block' : 'none';
        }
    }
    var rEdit = document.getElementById('selRoleEdit');
    if(rEdit){ rEdit.addEventListener('change', checkRoleEdit); checkRoleEdit(); }
    </script>
    '''
    return render_template_string(base('Edit User', content, 'settings'))

@app.route('/settings/delete_user/<uid>')
@role_req('root', 'superadmin')
def settings_delete_user(uid):
    u = User.query.get_or_404(uid)
    if u.role == 'root':
        flash('Tidak bisa hapus root!', 'danger')
        return redirect(url_for('settings', tab='accounts'))
    # Hapus foto karyawan terkait jika user tidak punya employee lain
    if u.employee_id:
        emp = Employee.query.get(u.employee_id)
        if emp and emp.foto:
            del_file(emp.foto)
    db.session.delete(u)
    db.session.commit()
    flash('User dihapus!', 'success')
    return redirect(url_for('settings', tab='accounts'))

@app.route('/settings/save_leveling', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def settings_save_leveling():
    # Simpan nama level karyawan (string) untuk setiap tingkat
    for k in ['lv1', 'lv2', 'lv3']:
        val = request.form.get(k, '').strip()
        set_set(k + '_level', val)
        
    flash('Konfigurasi Leveling Approval berhasil disimpan!', 'success')
    return redirect(url_for('settings', tab='leveling'))

@app.route('/settings/save_email', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def settings_save_email():
    for k in ['mail_server', 'mail_port', 'mail_tls', 'mail_username', 'mail_password', 'mail_default_sender']:
        set_set(k, request.form.get(k, ''))
    app.config['MAIL_SERVER'] = request.form.get('mail_server', app.config['MAIL_SERVER'])
    app.config['MAIL_PORT'] = int(request.form.get('mail_port', app.config['MAIL_PORT']))
    app.config['MAIL_USE_TLS'] = request.form.get('mail_tls', '1') == '1'
    app.config['MAIL_USERNAME'] = request.form.get('mail_username', '')
    app.config['MAIL_PASSWORD'] = request.form.get('mail_password', '')
    app.config['MAIL_DEFAULT_SENDER'] = request.form.get('mail_default_sender', '')
    flash('Setting email disimpan!', 'success')
    return redirect(url_for('settings', tab='email'))

@app.route('/settings/test_email', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def settings_test_email():
    if not HAS_MAIL:
        return jsonify({'msg': 'Flask-Mail tidak terinstall'})
    try:
        m = Message('Test Email - HRD System', sender=get_set('mail_default_sender'), recipients=[get_set('mail_username')])
        m.body = 'Test email berhasil! HRD System aktif.'
        mail.send(m)
        return jsonify({'msg': 'Email test berhasil dikirim!'})
    except Exception as ex:
        return jsonify({'msg': 'Gagal: ' + str(ex)})

@app.route('/settings/gen_license')
@role_req('root')
def settings_gen_license():
    return jsonify({'code': gen_lic()})

@app.route('/settings/activate_lic', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def settings_activate_lic():
    code = request.form.get('lic_code', '').strip().upper()
    pkg = request.form.get('lic_pkg', 'basic')
    if len(code) != 30:
        flash('Kode lisensi harus 30 karakter!', 'danger')
        return redirect(url_for('settings', tab='license'))
    if pkg not in LICENSE_PACKAGES:
        flash('Paket tidak valid!', 'danger')
        return redirect(url_for('settings', tab='license'))
    existing = License.query.filter_by(code=code).first()
    if existing:
        if existing.is_active:
            flash('Lisensi sudah aktif!', 'warning')
        else:
            existing.is_active = True
            existing.package = pkg
            db.session.commit()
            flash('Lisensi berhasil diaktifkan kembali!', 'success')
    else:
        l = License(code=code, package=pkg)
        db.session.add(l)
        db.session.commit()
        flash('Lisensi berhasil diaktifkan!', 'success')
    return redirect(url_for('settings', tab='license'))

@app.route('/settings/save_location', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def settings_save_location():
    for k in ['office_lat', 'office_lng', 'office_radius', 'radius_exempt']:
        set_set(k, request.form.get(k, ''))
    flash('Setting lokasi disimpan!', 'success')
    return redirect(url_for('settings', tab='location'))

@app.route('/settings/save_company', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def settings_save_company():
    # Simpan Nama Perusahaan
    comp_name = request.form.get('comp_name', 'HRD System').strip()
    set_set('comp_name', comp_name)
    
    # Handle Upload Logo
    if 'comp_logo' in request.files:
        f = request.files['comp_logo']
        if f and f.filename:
            # Gunakan helper up_file yang sudah ada di script asli
            rel_path = up_file(f, 'assets') 
            set_set('comp_logo', rel_path)
            
    flash('Profil perusahaan berhasil disimpan! Refresh halaman jika logo belum berubah.', 'success')
    return redirect(url_for('settings', tab='company'))

@app.route('/settings/add_ruangan', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def settings_add_ruangan():
    n = request.form.get('ruangan_name', '').strip()
    if not n:
        flash('Nama ruangan tidak boleh kosong!', 'danger')
        return redirect(url_for('settings', tab='ruangan'))
    if OptionList.query.filter_by(category='ruangan', value=n).first():
        flash('Ruangan "' + n + '" sudah ada!', 'warning')
        return redirect(url_for('settings', tab='ruangan'))
    db.session.add(OptionList(category='ruangan', value=n))
    db.session.commit()
    log_act(session['user_id'], session['username'], 'ADD_RUANGAN', 'Tambah ruangan: ' + n)
    flash('Ruangan "' + n + '" berhasil ditambahkan!', 'success')
    return redirect(url_for('settings', tab='ruangan'))


@app.route('/settings/edit_ruangan', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def settings_edit_ruangan():
    d = request.json
    s = OptionList.query.get(d.get('id'))
    nv = d.get('value', '').strip()
    if not s or not nv:
        return jsonify({'ok': False, 'msg': 'Data tidak valid'})
    if OptionList.query.filter_by(category='ruangan', value=nv).first():
        return jsonify({'ok': False, 'msg': 'Nama ruangan sudah ada!'})
    old = s.value
    # Update nilai di tabel Asset yang memakai ruangan lama
    assets = Asset.query.filter(Asset.ruangan == old).all()
    for a in assets:
        a.ruangan = nv
    # Update nilai di tabel AssetHolder yang memakai ruangan lama
    holders = AssetHolder.query.filter(AssetHolder.ruangan == old).all()
    for ah in holders:
        ah.ruangan = nv
    s.value = nv
    db.session.commit()
    log_act(session['user_id'], session['username'], 'EDIT_RUANGAN', 'Edit ruangan: ' + old + ' -> ' + nv)
    return jsonify({'ok': True})


@app.route('/settings/delete_ruangan/<rid>')
@role_req('root', 'superadmin', 'admin')
def settings_delete_ruangan(rid):
    s = OptionList.query.get_or_404(rid)
    if s.category != 'ruangan':
        flash('Bukan data ruangan!', 'danger')
        return redirect(url_for('settings', tab='ruangan'))
    # Cek penggunaan
    used_asset = Asset.query.filter(Asset.ruangan.contains(s.value)).count()
    used_ah = AssetHolder.query.filter(AssetHolder.ruangan.contains(s.value)).count()
    if used_asset > 0 or used_ah > 0:
        flash('Tidak bisa dihapus! Ruangan "' + s.value + '" masih digunakan di ' + str(used_asset) + ' asset dan ' + str(used_ah) + ' data pemegang.', 'danger')
        return redirect(url_for('settings', tab='ruangan'))
    log_act(session['user_id'], session['username'], 'DEL_RUANGAN', 'Hapus ruangan: ' + s.value)
    db.session.delete(s)
    db.session.commit()
    flash('Ruangan "' + s.value + '" berhasil dihapus!', 'success')
    return redirect(url_for('settings', tab='ruangan'))


@app.route('/settings/save_domain', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def settings_save_domain():
    for k in ['domain', 'ssl']:
        set_set(k, request.form.get(k, ''))
    flash('Setting domain disimpan!', 'success')
    return redirect(url_for('settings', tab='domain'))

@app.route('/settings/export_db')
@role_req('root', 'superadmin')
def settings_export_db():
    db_path = app.config['SQLALCHEMY_DATABASE_URI'].replace('sqlite:///', '')
    if os.path.exists(db_path):
        db_size = os.path.getsize(db_path) or 0
        log_io(
            uid=session['user_id'], uname=session['username'],
            action='EXPORT_DATABASE',
            io_type='DOWNLOAD',
            io_source='File Database SQLite (ukuran: {})'.format(_fmt_size(db_size)),
            io_target='File DB (hrd_backup_{}.db)'.format(str(datetime.date.today())),
            extra={'format': 'SQLite', 'db_path': db_path}
        )
        return send_file(db_path, as_attachment=True, download_name='hrd_backup_' + str(datetime.date.today()) + '.db')
    flash('Database tidak ditemukan!', 'danger')
    return redirect(url_for('settings', tab='database'))

@app.route('/settings/import_db', methods=['POST'])
@role_req('root', 'superadmin')
def settings_import_db():
    f = request.files.get('db_file')
    if not f or not f.filename.endswith('.db'):
        flash('File harus format .db!', 'danger')
        return redirect(url_for('settings', tab='database'))
    db_path = app.config['SQLALCHEMY_DATABASE_URI'].replace('sqlite:///', '')
    
    backup_path = db_path + '.backup_' + datetime.datetime.now().strftime('%Y%m%d_%H%M%S') + '.bak'
    import shutil
    try:
        shutil.copy2(f_path, backup_path)  # Backup dulu
    except Exception:
        backup_path = None
    
    f.save(db_path)
    
    log_io(
        uid=session['user_id'], uname=session['username'],
        action='IMPORT_DATABASE',
        io_type='UPLOAD_OVERWRITE',
        io_source='File DB dari browser: {} (ukuran: {})'.format(f.filename, _fmt_size(f.content_length or 0)),
        io_target='File Database: {} (menimpa file lama ke {})'.format(db_path, backup_path or '-'),
        filename=f.filename,
        extra={'format': 'SQLite', 'db_path': db_path,
               'backup_path': backup_path}
    )
    flash('Database berhasil diimport! Restart aplikasi.', 'success')
    return redirect(url_for('settings', tab='database'))

@app.route('/settings/reset_db')
@role_req('root')
def settings_reset_db():
    db_path = app.config['SQLALCHEMY_DATABASE_URI'].replace('sqlite:///', '')
    backup_path = db_path + '.backup_' + datetime.datetime.now().strftime('%Y%m%d_%H%M%S') + '.bak'
    import shutil
    try:
        if os.path.exists(db_path):
            shutil.copy2(db_path, backup_path)  # Backup dulu
    except Exception:
        backup_path = None
    
    if os.path.exists(db_path):
        os.remove(db_path)
    db.create_all()
    init_root()
    init_settings()
    
    log_io(
        uid=session['user_id'], uname=session['username'],
        action='RESET_DATABASE',
        io_type='DELETE_ALL',
        io_source='File Database: {} (ukuran: {}) - DIHAPUS'.format(
            db_path, _fmt_size(os.path.getsize(db_path) if os.path.exists(db_path) else 0)
        ),
        io_target='Database direset (baru), backup disimpan di: {}'.format(backup_path or '-'),
        extra={'format': 'SQLite', 'db_path': db_path, 'backup_path': backup_path}
    )
    flash('Database berhasil direset!', 'success')
    return redirect(url_for('login'))

# ====================== LOGS ======================
@app.route('/logs')
@role_req('superadmin', 'admin', 'root')
def logs():
    page = request.args.get('page', 1, type=int)
    per_page = 50

    # Filter parameters
    f_user = request.args.get('user', '').strip()
    f_action = request.args.get('action', '').strip()
    f_search = request.args.get('q', '').strip()
    f_date_from = request.args.get('date_from', '').strip()
    f_date_to = request.args.get('date_to', '').strip()

    q = ActivityLog.query

    if f_user:
        q = q.filter(db.or_(
            ActivityLog.username.ilike('%' + f_user + '%'),
            ActivityLog.user_id == (int(f_user) if f_user.isdigit() else None)
        ))
    if f_action:
        q = q.filter(ActivityLog.action.ilike('%' + f_action + '%'))
    if f_search:
        q = q.filter(db.or_(
            ActivityLog.detail.ilike('%' + f_search + '%'),
            ActivityLog.username.ilike('%' + f_search + '%'),
            ActivityLog.action.ilike('%' + f_search + '%'),
            ActivityLog.ip_address.ilike('%' + f_search + '%'),
        ))
    from datetime import timedelta
    if f_date_from:
        try:
            df = datetime.datetime.strptime(f_date_from, '%Y-%m-%d') - timedelta(hours=7)
            q = q.filter(ActivityLog.created_at >= df)
        except ValueError:
            pass
    if f_date_to:
        try:
            dt = datetime.datetime.strptime(f_date_to, '%Y-%m-%d') - timedelta(hours=7) + timedelta(days=1)
            q = q.filter(ActivityLog.created_at < dt)
        except ValueError:
            pass

    # Sembunyikan aktifitas root dari user non-root
    current_user = User.query.get(session['user_id'])
    root_user = User.query.filter_by(role='root').first()
    if root_user and current_user and current_user.role != 'root':
        q = q.filter(ActivityLog.user_id != root_user.id)

    q = q.order_by(ActivityLog.created_at.desc())
    total = q.count()
    pagination = q.paginate(page=page, per_page=per_page, error_out=False)
    log_items = pagination.items

    def parse_detail(raw):
        if not raw:
            return {'msg': '', 'method': '-', 'url': '-', 'user_agent': '-', 'changes': None}
        try:
            d = json.loads(raw)
            if isinstance(d, dict):
                return d
            return {'msg': str(raw), 'method': '-', 'url': '-', 'user_agent': '-', 'changes': None}
        except (json.JSONDecodeError, TypeError):
            return {'msg': str(raw), 'method': '-', 'url': '-', 'user_agent': '-', 'changes': None}

    def format_changes(changes):
        if not changes:
            return ''
        if isinstance(changes, list):
            h = '<table style="width:100%;font-size:11px;border-collapse:collapse;margin:4px 0">'
            h += '<tr style="background:#f0f0f0"><th style="padding:3px 6px;text-align:left;border:1px solid #ddd">Field</th><th style="padding:3px 6px;text-align:left;border:1px solid #ddd">Sebelum</th><th style="padding:3px 6px;text-align:left;border:1px solid #ddd">Sesudah</th></tr>'
            for c in changes:
                if isinstance(c, dict):
                    field = c.get('field', '?')
                    before = str(c.get('before', '-'))
                    after = str(c.get('after', '-'))
                    if len(before) > 80: before = before[:80] + '...'
                    if len(after) > 80: after = after[:80] + '...'
                    bg = '#fff3cd' if before != after else '#ffffff'
                    h += '<tr style="background:' + bg + '"><td style="padding:3px 6px;border:1px solid #ddd;font-weight:600;white-space:nowrap">' + hesc(field) + '</td><td style="padding:3px 6px;border:1px solid #ddd;font-family:monospace;word-break:break-all">' + hesc(before) + '</td><td style="padding:3px 6px;border:1px solid #ddd;font-family:monospace;word-break:break-all">' + hesc(after) + '</td></tr>'
            h += '</table>'
            return h
        return ''

    def action_badge(action):
        colors = {
            'LOGIN': 'badge-s', 'LOGOUT': 'badge-g',
            'ADD_': 'badge-teal', 'EDIT_': 'badge-w', 'DELETE_': 'badge-d', 'DEL_': 'badge-d',
            'IMPORT_': 'badge-i', 'EXPORT_': 'badge-i',
        }
        for prefix, cls in colors.items():
            if action.startswith(prefix):
                return '<span class="badge ' + cls + '">' + action + '</span>'
        return '<span class="badge badge-g">' + action + '</span>'

    def method_badge(method):
        m = str(method).upper()
        if m == 'GET':
            return '<span style="font-size:10px;padding:1px 5px;border-radius:4px;background:#E8F8F5;color:#1E8449;font-weight:600">GET</span>'
        elif m == 'POST':
            return '<span style="font-size:10px;padding:1px 5px;border-radius:4px;background:#FDEBD0;color:#B7950B;font-weight:600">POST</span>'
        return '<span style="font-size:10px;color:#999">' + m + '</span>'

    rows = ''
    for idx, l in enumerate(log_items, 1):
        pd = parse_detail(l.detail)
        dt_str = utc_to_wib(l.created_at) if l.created_at else '-'
        msg_short = (pd.get('msg') or '-')[:100]
        ua_short = (pd.get('user_agent') or '-')[:60]
        changes_html = format_changes(pd.get('changes'))
        has_changes = bool(pd.get('changes'))

        expand_id = 'log_' + str(l.id)
        expand_icon = '<i class="fas fa-chevron-right" style="font-size:10px;transition:transform .2s" id="icon_' + expand_id + '"></i>' if has_changes else ''

        # === TAMBAHKAN CHECKBOX DI BARIS INI ===
        chk = '<input type="checkbox" class="form-check-input fci" name="log_sel" value="' + str(l.id) + '">'
        
        rows += '<tr style="cursor:pointer" onclick="toggleLogDetail(\'' + expand_id + '\')">'
        rows += '<td style="width:28px">' + chk + '</td>' # Kolom Checkbox
        rows += '<td class="text-center" style="width:40px;font-size:11px;color:var(--g5)">' + str(idx) + '</td>'
        rows += '<td style="width:100px;font-weight:600;font-size:12px">' + hesc(l.username or '-') + '</td>'
        rows += '<td style="width:140px">' + action_badge(l.action) + '</td>'
        rows += '<td style="max-width:250px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-size:12px" title="' + hesc(msg_short) + '">' + hesc(msg_short) + expand_icon + '</td>'
        rows += '<td style="width:70px;font-size:11px;font-family:monospace">' + method_badge(pd.get('method', '-')) + '</td>'
        rows += '<td style="width:120px;font-size:11px;font-family:monospace">' + hesc(l.ip_address or '-') + '</td>'
        rows += '<td style="width:140px;font-size:11px;color:var(--g5)">' + dt_str + '</td>'
        rows += '</tr>'

        # Expanded detail row
        rows += '<tr id="' + expand_id + '" style="display:none;background:#FAFBFC">'
        rows += '<td colspan="8" style="padding:12px 16px 12px 52px;border-bottom:1px solid var(--g2)">' # Colspan disesuaikan
        rows += '<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px 24px;font-size:12px">'
        rows += '<div><strong style="color:var(--g5)">Pesan:</strong><div style="margin-top:2px">' + hesc(pd.get('msg') or '-') + '</div></div>'
        rows += '<div><strong style="color:var(--g5)">URL:</strong><div style="margin-top:2px;font-family:monospace;font-size:11px;word-break:break-all">' + hesc(pd.get('url') or '-') + '</div></div>'
        rows += '<div><strong style="color:var(--g5)">User-Agent:</strong><div style="margin-top:2px;font-size:11px;word-break:break-all;color:var(--g7)">' + hesc(ua_short) + '</div></div>'
        rows += '<div><strong style="color:var(--g5)">IP Address:</strong><div style="margin-top:2px">' + hesc(l.ip_address or '-') + '</div></div>'
        if has_changes:
            rows += '<div style="grid-column:1/-1"><strong style="color:var(--p)">Perubahan Data:</strong><div style="margin-top:4px">' + changes_html + '</div></div>'
        rows += '</div></td></tr>'

    # Pagination
    pg_html = ''
    if pagination.pages > 1:
        pg_html = '<nav class="mt-3"><ul class="pagination pg justify-content-center">'
        if pagination.has_prev:
            pg_html += '<li class="page-item"><a class="page-link" href="/logs?page=' + str(pagination.prev_num) + '&user=' + f_user + '&action=' + f_action + '&q=' + f_search + '&date_from=' + f_date_from + '&date_to=' + f_date_to + '">&laquo;</a></li>'
        for p in pagination.iter_pages():
            if p:
                cls = 'active' if p == page else ''
                pg_html += '<li class="page-item ' + cls + '"><a class="page-link" href="/logs?page=' + str(p) + '&user=' + f_user + '&action=' + f_action + '&q=' + f_search + '&date_from=' + f_date_from + '&date_to=' + f_date_to + '">' + str(p) + '</a></li>'
        if pagination.has_next:
            pg_html += '<li class="page-item"><a class="page-link" href="/logs?page=' + str(pagination.next_num) + '&user=' + f_user + '&action=' + f_action + '&q=' + f_search + '&date_from=' + f_date_from + '&date_to=' + f_date_to + '">&raquo;</a></li>'
        pg_html += '</ul></nav>'

    def fp(key, val):
        return key + '=' + val if val else ''
    filter_params = '&'.join(filter(None, [fp('user', f_user), fp('action', f_action), fp('q', f_search), fp('date_from', f_date_from), fp('date_to', f_date_to)]))

    # Stats
    total_login = ActivityLog.query.filter(ActivityLog.action == 'LOGIN').count()
    today_wib = datetime.datetime.utcnow() + timedelta(hours=7)
    total_today = ActivityLog.query.filter(
        db.func.date(ActivityLog.created_at) == today_wib.date()
    ).count()
    unique_users = db.session.query(db.func.count(db.distinct(ActivityLog.username))).scalar() or 0

    stats = '<div class="row g-3 mb-3">'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D6EAF8;color:#2471A3"><i class="fas fa-database"></i></div><div class="sv">' + str(total) + '</div><div class="sl">Total Log</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#D5F5E3;color:#1E8449"><i class="fas fa-calendar-day"></i></div><div class="sv">' + str(total_today) + '</div><div class="sl">Hari Ini</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#FEF9E7;color:#B7950B"><i class="fas fa-sign-in-alt"></i></div><div class="sv">' + str(total_login) + '</div><div class="sl">Total Login</div></div></div>'
    stats += '<div class="col-6 col-lg-3"><div class="sc"><div class="si" style="background:#FDEBD0;color:#CA6F1E"><i class="fas fa-users"></i></div><div class="sv">' + str(unique_users) + '</div><div class="sl">User Unik</div></div></div>'
    stats += '</div>'

    content = stats
    # === UBAH TOMBOL ACTION: Hapus link biasa, gunakan button dengan JS ===
    content += '<div class="cd"><div class="ch"><span><i class="fas fa-history me-2"></i>Log Aktifitas</span><div class="d-flex gap-2 flex-wrap align-items-center">'
    content += '<span class="badge badge-i" style="font-size:12px;padding:6px 12px">' + str(total) + ' record</span>'
    content += '<a href="/logs/export?' + filter_params + '" class="btn btn-outline-success btn-sm"><i class="fas fa-file-csv me-1"></i>Export CSV</a>'
    content += '<button class="btn btn-outline-danger btn-sm" onclick="batchDelLog()"><i class="fas fa-trash me-1"></i>Hapus Terpilih</button>'
    content += '<button class="btn btn-danger btn-sm" onclick="clearAllLogs()"><i class="fas fa-bomb me-1"></i>Hapus Semua</button>'
    content += '</div></div>'

    # Filter form (tidak berubah)
    content += '<div class="p-3 border-bottom" style="background:var(--g1)">'
    content += '<form method="GET" class="fi"><div class="row g-2 align-items-end">'
    content += '<div class="col-lg-2"><label class="fl" style="font-size:11px;margin-bottom:2px">User</label><input type="text" name="user" class="fc" value="' + hesc(f_user) + '" placeholder="Username/ID" style="font-size:12px"></div>'
    content += '<div class="col-lg-2"><label class="fl" style="font-size:11px;margin-bottom:2px">Aksi</label><input type="text" name="action" class="fc" value="' + hesc(f_action) + '" placeholder="LOGIN, EDIT_..." style="font-size:12px"></div>'
    content += '<div class="col-lg-2"><label class="fl" style="font-size:11px;margin-bottom:2px">Cari</label><input type="text" name="q" class="fc" value="' + hesc(f_search) + '" placeholder="Teks bebas..." style="font-size:12px"></div>'
    content += '<div class="col-lg-2"><label class="fl" style="font-size:11px;margin-bottom:2px">Dari</label><input type="date" name="date_from" class="fc" value="' + hesc(f_date_from) + '" style="font-size:12px"></div>'
    content += '<div class="col-lg-2"><label class="fl" style="font-size:11px;margin-bottom:2px">Sampai</label><input type="date" name="date_to" class="fc" value="' + hesc(f_date_to) + '" style="font-size:12px"></div>'
    content += '<div class="col-lg-2 d-flex gap-1"><button type="submit" class="btn btn-primary btn-sm" style="font-size:12px"><i class="fas fa-filter me-1"></i>Filter</button>'
    if filter_params:
        content += '<a href="/logs" class="btn btn-outline-secondary btn-sm" style="font-size:12px"><i class="fas fa-times me-1"></i>Reset</a>'
    content += '</div></div></form></div>'

    # Table
    # === UBAH HEADER: Tambah kolom checkbox ===
    ths = '<th style="width:28px"><input type="checkbox" class="form-check-input fci" onclick="tga(this,\'log_sel\')"></th>'
    ths += '<th class="text-center" style="width:40px">#</th>'
    ths += '<th style="width:100px">User</th>'
    ths += '<th style="width:140px">Aksi</th>'
    ths += '<th>Detail</th>'
    ths += '<th style="width:70px">Method</th>'
    ths += '<th style="width:120px">IP</th>'
    ths += '<th style="width:140px">Waktu</th>'

    content += '<div class="trw" style="max-height:75vh"><table class="tbl"><thead><tr>' + ths + '</tr></thead><tbody>' + rows + '</tbody></table></div></div>'
    content += pg_html

    # === TAMBAHKAN FUNGSI JS BARU ===
    content += '''<script>
    function toggleLogDetail(id){
        var row=document.getElementById(id);
        var icon=document.getElementById("icon_"+id);
        if(!row)return;
        if(row.style.display==="none"){
            row.style.display="table-row";
            if(icon)icon.style.transform="rotate(90deg)";
        }else{
            row.style.display="none";
            if(icon)icon.style.transform="rotate(0deg)";
        }
    }
    
    // Fungsi Hapus Terpilih
    function batchDelLog(){
        var ids=[];
        document.querySelectorAll("input[name=log_sel]:checked").forEach(function(c){ids.push(c.value)});
        if(!ids.length){alert("Pilih data dulu!"); return;}
        if(!confirm("Hapus "+ids.length+" log terpilih?")) return;
        fetch("/logs/batch_delete",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({ids:ids})})
        .then(r=>r.json()).then(d=>{if(d.ok)location.reload(); else alert(d.msg)});
    }

    // Fungsi Hapus Semua (Perbaikan: gunakan POST)
    function clearAllLogs(){
        if(!confirm("Hapus SEMUA log? Tindakan ini tidak bisa dibatalkan!")) return;
        fetch("/logs/clear",{method:"POST"})
        .then(r=>r.json()).then(d=>{if(d.ok)location.reload(); else alert(d.msg)});
    }
    </script>'''

    return render_template_string(base('Log Aktifitas', content, 'logs'))

@app.route('/logs/clear', methods=['POST'])
@role_req('superadmin', 'admin', 'root')
def logs_clear():
    try:
        count = ActivityLog.query.count()
        ActivityLog.query.delete()
        db.session.commit()
        # Ubah menjadi JSON response agar bisa ditangani JS
        return jsonify({'ok': True, 'msg': 'Semua log (' + str(count) + ' record) berhasil dihapus!'})
    except Exception as ex:
        db.session.rollback()
        return jsonify({'ok': False, 'msg': 'Gagal menghapus: ' + str(ex)})

@app.route('/logs/batch_delete', methods=['POST'])
@role_req('superadmin', 'admin', 'root')
def logs_batch_delete():
    ids = request.json.get('ids', [])
    if not ids:
        return jsonify({'ok': False, 'msg': 'Tidak ada data dipilih'})
    try:
        # Hapus berdasarkan list ID
        deleted = ActivityLog.query.filter(ActivityLog.id.in_(ids)).delete(synchronize_session='fetch')
        db.session.commit()
        return jsonify({'ok': True, 'msg': str(deleted) + ' log berhasil dihapus'})
    except Exception as ex:
        db.session.rollback()
        return jsonify({'ok': False, 'msg': str(ex)})

@app.route('/logs/export')
@role_req('superadmin', 'admin', 'root')
def logs_export():
    logs = ActivityLog.query.order_by(ActivityLog.created_at.desc()).all()
    si = io.StringIO()
    w = csv.DictWriter(si, fieldnames=['id', 'username', 'action', 'detail', 'ip_address', 'created_at'])
    w.writeheader()
    for l in logs:
        dt_str = l.created_at.strftime('%Y-%m-%d %H:%M:%S') if l.created_at else ''
        w.writerow({'id': l.id, 'username': l.username, 'action': l.action, 'detail': l.detail, 'ip_address': l.ip_address, 'created_at': dt_str})
    output = make_response(si.getvalue())
    output.headers['Content-Disposition'] = 'attachment; filename=activity_logs.csv'
    output.headers['Content-type'] = 'text/csv'
    log_io(uid=session['user_id'], uname=session['username'], action='EXPORT_LOGS',
             io_type='EXPORT', io_source='Tabel ActivityLog ({} record)'.format(len(logs)),
             io_target='File CSV (activity_logs.csv)',
             extra={'row_count': len(logs), 'format': 'CSV'})
    return output

# ====================== ERROR HANDLERS ======================
@app.errorhandler(403)
def forbidden(e):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    flash('Akses ditolak!', 'danger')
    return redirect(url_for('dashboard'))

@app.errorhandler(404)
def not_found(e):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    content = '<div class="text-center py-5"><i class="fas fa-exclamation-triangle" style="font-size:80px;color:#FDCB6E"></i><h2 class="mt-4">Halaman Tidak Ditemukan</h2><p class="text-muted">URL yang Anda minta tidak tersedia.</p><a href="/dashboard" class="btn btn-primary mt-3"><i class="fas fa-home me-1"></i>Kembali ke Dashboard</a></div>'
    return render_template_string(base('404', content, 'dashboard')), 404

@app.errorhandler(500)
def server_error(e):
    content = '<div class="text-center py-5"><i class="fas fa-server" style="font-size:80px;color:#FF7675"></i><h2 class="mt-4">Terjadi Kesalahan Server</h2><p class="text-muted">Silakan coba lagi nanti.</p><a href="/dashboard" class="btn btn-primary mt-3"><i class="fas fa-home me-1"></i>Kembali ke Dashboard</a></div>'
    return render_template_string(base('500', content, 'dashboard')), 500

# ====================== SERVE UPLOADS ======================
@app.route('/uploads/<path:filename>')
def serve_upload(filename):
    path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    if os.path.exists(path):
        return send_file(path)
    abort(404)

def migrate_db():
    import sqlite3
    db_path = app.config['SQLALCHEMY_DATABASE_URI'].replace('sqlite:///', '')
    try:
        conn = sqlite3.connect(db_path)
        conn.execute('ALTER TABLE payroll ADD COLUMN slip_sent DATETIME')
        conn.commit()
        ah_cols = [
            ('employee_id', 'INTEGER'),
            ('nama_karyawan', 'VARCHAR(100)'),
            ('ruangan', 'VARCHAR(100)'),
            ('project', 'VARCHAR(100)'),
            ('jabatan', 'VARCHAR(100)'),
            ('no_loker', 'VARCHAR(50)'),
            ('merk_type_smartphone', 'VARCHAR(100)'),
            ('sn_smartphone', 'VARCHAR(100)'),
            ('foto_smartphone', 'VARCHAR(255)'),
            ('type_pc_laptop', 'VARCHAR(100)'),
            ('sn_pc_laptop', 'VARCHAR(100)'),
            ('foto_pc_laptop', 'VARCHAR(255)'),
            ('sn_charger_pc_laptop', 'VARCHAR(100)'),
            ('foto_charger_pc_laptop', 'VARCHAR(255)'),
            ('type_headset', 'VARCHAR(100)'),
            ('sn_headset', 'VARCHAR(100)'),
            ('foto_headset', 'VARCHAR(255)'),
            ('type_mouse', 'VARCHAR(100)'),
            ('sn_mouse', 'VARCHAR(100)'),
            ('foto_mouse', 'VARCHAR(255)'),
            ('type_converter_lan', 'VARCHAR(100)'),
            ('sn_converter_lan', 'VARCHAR(100)'),
            ('foto_converter_lan', 'VARCHAR(255)'),
            ('type_eksternal', 'VARCHAR(100)'),
            ('sn_hdd_eksternal', 'VARCHAR(100)'),
            ('foto_hdd_eksternal', 'VARCHAR(255)'),
            ('created_at', 'DATETIME'),
            ('updated_at', 'DATETIME'),
        ]
        for col_name, col_type in ah_cols:
            try:
                conn.execute('ALTER TABLE asset_holder ADD COLUMN ' + col_name + ' ' + col_type)
                conn.commit()
            except Exception:
                pass
        conn.close()
    except Exception:
        pass
    try:
        conn = sqlite3.connect(db_path)
        try:
            conn.execute('ALTER TABLE asset ADD COLUMN updated_at DATETIME')
            conn.execute("UPDATE asset SET updated_at = created_at WHERE updated_at IS NULL")
            conn.commit()
        except Exception:
            pass
        try:
            conn.execute('ALTER TABLE asset ADD COLUMN sn_charger_smartphone VARCHAR(100)')
            conn.execute("UPDATE asset SET sn_charger_smartphone = sn_charger_pc WHERE sn_charger_pc IS NOT NULL AND LOWER(jenis) LIKE '%smartphone%'")
            conn.commit()
        except Exception:
            pass
        ho_new_cols = [
            ('scope', 'VARCHAR(50)'),
            ('project', 'VARCHAR(100)'),
            ('ruangan', 'VARCHAR(50)'),
            ('asset_condition', 'VARCHAR(20)'),
            ('catatan', 'TEXT'),
            ('admin_signature', 'TEXT'),
            ('it_signature', 'TEXT'),
            ('manager_signature', 'TEXT'),
            ('user_signature', 'TEXT'),
            ('user_name', 'VARCHAR(100)'),
            ('email_sent', 'BOOLEAN'),
        ]
        for col_name, col_type in ho_new_cols:
            try:
                conn.execute('ALTER TABLE asset_handover ADD COLUMN ' + col_name + ' ' + col_type)
                conn.commit()
            except Exception:
                pass
        new_asset_cols = [
            ('sn_charger', 'VARCHAR(100)'),
        ]
        for col_name, col_type in new_asset_cols:
            try:
                conn.execute('ALTER TABLE asset ADD COLUMN ' + col_name + ' ' + col_type)
                conn.commit()
            except Exception:
                pass
        new_ho_cols = [
            ('department', 'VARCHAR(100)'),
        ]
        for col_name, col_type in new_ho_cols:
            try:
                conn.execute('ALTER TABLE asset_handover ADD COLUMN ' + col_name + ' ' + col_type)
                conn.commit()
            except Exception:
                pass
            
                # Tabel company_document
        try:
            conn.execute('''CREATE TABLE IF NOT EXISTS company_document (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nomor_surat VARCHAR(60),
                jenis_dokumen VARCHAR(50),
                departemen VARCHAR(50),
                perihal VARCHAR(255),
                tanggal DATE,
                tanggal_berlaku DATE,
                tanggal_berakhir DATE,
                pihak_pertama VARCHAR(200),
                pihak_kedua VARCHAR(200),
                nominal FLOAT DEFAULT 0,
                deskripsi TEXT,
                file_path VARCHAR(255),
                status VARCHAR(20) DEFAULT 'Aktif',
                created_by INTEGER,
                created_at DATETIME,
                updated_at DATETIME
            )''')
            conn.commit()
        except Exception:
            pass

        try:
            conn.execute('ALTER TABLE employee ADD COLUMN resign_date DATE')
            conn.commit()
        except Exception:
            pass
        
        try:
            conn.execute('ALTER TABLE user ADD COLUMN menu_access TEXT')
            conn.commit()
        except Exception:
            pass

        try:
            conn = sqlite3.connect(db_path)
            # SQLite tidak support ALTER COLUMN, tapi kita bisa cek dan log jika perlu
            # Kolom detail sudah TEXT yang bisa menampung JSON panjang, jadi tidak perlu alter
            conn.close()
        except Exception:
            pass

        try:
            conn.execute('ALTER TABLE employee ADD COLUMN nik_hyundai VARCHAR(50)')
            conn.commit()
        except Exception:
            pass # Kolom sudah ada
        try:
            conn.execute('ALTER TABLE employee ADD COLUMN departement VARCHAR(100)')
            conn.commit()
        except Exception:
            pass # Kolom sudah ada

        try:
            conn.execute('ALTER TABLE employee ADD COLUMN level_karyawan VARCHAR(50)')
            conn.commit()
        except Exception:
            pass # Kolom sudah ada

        conn.close()
    except Exception:
        pass
    
    # ====== TAMBAHKAN BARIS INI ======
    try:
        conn = sqlite3.connect(db_path)
        # Tambah kolom updated_at ke asset jika belum ada
        try:
            conn.execute('ALTER TABLE asset ADD COLUMN updated_at DATETIME')
            conn.execute("UPDATE asset SET updated_at = created_at WHERE updated_at IS NULL")
            conn.commit()
        except Exception:
            pass
        # Tambah kolom sn_charger_smartphone jika belum ada (migrate dari sn_charger_hp)
        try:
            conn.execute('ALTER TABLE asset ADD COLUMN sn_charger_smartphone VARCHAR(100)')
            conn.execute("UPDATE asset SET sn_charger_smartphone = sn_charger_pc WHERE sn_charger_pc IS NOT NULL AND LOWER(jenis) LIKE '%smartphone%'")
            conn.commit()
        except Exception:
            pass
        # Kolom baru untuk asset_handover
        ho_new_cols = [
            ('scope', 'VARCHAR(50)'),
            ('project', 'VARCHAR(100)'),
            ('ruangan', 'VARCHAR(50)'),
            ('asset_condition', 'VARCHAR(20)'),
            ('catatan', 'TEXT'),
            ('admin_signature', 'TEXT'),
            ('it_signature', 'TEXT'),
            ('manager_signature', 'TEXT'),
            ('user_signature', 'TEXT'),
            ('user_name', 'VARCHAR(100)'),
            ('email_sent', 'BOOLEAN'),
        ]
        for col_name, col_type in ho_new_cols:
            try:
                conn.execute('ALTER TABLE asset_handover ADD COLUMN ' + col_name + ' ' + col_type)
                conn.commit()
            except Exception:
                pass
            # Kolom baru untuk Asset
        new_asset_cols = [
            ('updated_at', 'DATETIME'),
            ('sn_charger', 'VARCHAR(100)'),
        ]
        for col_name, col_type in new_asset_cols:
            try:
                conn.execute('ALTER TABLE asset ADD COLUMN ' + col_name + ' ' + col_type)
                if col_name == 'updated_at':
                    conn.execute("UPDATE asset SET updated_at = created_at WHERE updated_at IS NULL")
                conn.commit()
            except Exception:
                pass

    # Kolom baru untuk AssetHandover
        new_ho_cols = [
            ('scope', 'VARCHAR(50)'),
            ('project', 'VARCHAR(100)'),
            ('department', 'VARCHAR(100)'),
            ('ruangan', 'VARCHAR(50)'),
            ('asset_condition', 'VARCHAR(20)'),
            ('catatan', 'TEXT'),
            ('admin_signature', 'TEXT'),
            ('it_signature', 'TEXT'),
            ('manager_signature', 'TEXT'),
            ('user_signature', 'TEXT'),
            ('user_name', 'VARCHAR(100)'),
            ('email_sent', 'BOOLEAN'),
        ]
        for col_name, col_type in new_ho_cols:
            try:
                conn.execute('ALTER TABLE asset_handover ADD COLUMN ' + col_name + ' ' + col_type)
                conn.commit()
            except Exception:
                pass        
        conn.close()
    except Exception:
        pass

# ====================== INIT FUNCTIONS ======================
def init_root():
    if not User.query.filter_by(username='root').first():
        root = User(username='root', password=generate_password_hash('root123'), role='root', is_active=True)
        db.session.add(root)
        try:
            db.session.commit()
            print('=' * 50)
            print('=' * 50)
        except Exception as ex:
            print('Error creating root: ' + str(ex))
            db.session.rollback()

def init_settings():
    defaults = {
        'comp_name': 'HRD System',
        'office_lat': '-6.2088', 'office_lng': '106.8456', 'office_radius': '100', 'radius_exempt': '',
        'mail_server': 'smtp.gmail.com', 'mail_port': '587', 'mail_tls': '1',
        'mail_username': '', 'mail_password': '', 'mail_default_sender': '',
        'domain': '', 'ssl': 'letsencrypt',
        # Setting Default untuk Approval
        'lv1_level': 'HRD',        
        'lv2_level': 'HR Manager', 
        'lv3_level': 'Direktur',   
    }
    for k, v in defaults.items():
        if not Setting.query.filter_by(key=k).first():
            db.session.add(Setting(key=k, value=v))
            
    # Seed dropdown options
    seed_opts = {
        'project': ['Project A', 'Project B', 'Project C', 'Project D', 'Project E'],
        'jabatan': ['Staff', 'Supervisor', 'Manager', 'Senior Manager', 'General Manager', 'Direktur', 'Admin', 'HRD', 'Finance', 'IT Support', 'Accounting', 'Operator', 'Driver', 'Security'],
        'pendidikan': ['SD', 'SMP', 'SMA/SMK', 'D3', 'S1', 'S2', 'S3'],
        'agama': ['Islam', 'Kristen Protestan', 'Katolik', 'Hindu', 'Buddha', 'Konghucu'],
        'gol_darah': ['A', 'B', 'AB', 'O'],
        'scope': ['IT', 'GA', 'HR', 'Finance', 'Operational', 'Marketing'],
        'ruangan': ['Ruang IT', 'Ruang Admin', 'Ruang Manager', 'Ruang Meeting 1', 'Ruang Meeting 2', 'Ruang Server', 'Lobby', 'Gudang IT', 'Ruang GA'],
        'jenis_dokumen': ['SOP', 'PKS', 'Kontrak Perjanjian', 'MoU', 'Surat', 'Surat Keputusan', 'Surat Perintah', 'Instruksi Kerja', 'Berita Acara', 'Nota Dinas', 'Memo', 'Perjanjian', 'Addendum', 'Laporan', 'Proposal', 'Klaim', 'Undangan'],
        'departemen': ['IT', 'GA', 'HRD', 'Finance', 'Management', 'Administrasi', 'Operational', 'Marketing', 'Legal', 'Direksi'],
        'departement': ['HRD', 'Finance', 'IT', 'GA', 'Produksi', 'Marketing'],
        # --- UBAH INI: Sesuaikan dengan Default Setting di atas ---
        'level_karyawan': ['HRD', 'HR Manager', 'Direktur', 'Staff', 'Supervisor'], 
    }
    for cat, vals in seed_opts.items():
        for val in vals:
            if not OptionList.query.filter_by(category=cat, value=val).first():
                db.session.add(OptionList(category=cat, value=val))
    db.session.commit()

def migrate_db():
    """Cek dan tambah kolom baru jika belum ada (untuk update database lama)."""
    import sqlite3
    db_uri = app.config['SQLALCHEMY_DATABASE_URI']
    db_path = db_uri.replace('sqlite:///', '')
    
    # Jika path relatif (misal: hrd_data.db), gunakan BASE_DIR
    if not os.path.isabs(db_path):
        db_path = os.path.join(BASE_DIR, db_path)

    if not os.path.exists(db_path):
        print("Database belum ada, akan dibuat baru.")
        return

    try:
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()

        # Fungsi helper untuk cek dan tambah kolom
        def add_col_if_missing(table, col, col_type):
            cursor.execute(f"PRAGMA table_info({table})")
            cols = [info[1] for info in cursor.fetchall()]
            if col not in cols:
                print(f" -> Menambahkan kolom baru: {col}")
                try:
                    cursor.execute(f'ALTER TABLE {table} ADD COLUMN {col} {col_type}')
                    conn.commit()
                except Exception as ex:
                    print(f"Error migrasi {col}: {ex}")

        # Jalankan migrasi untuk kolom baru
        add_col_if_missing('employee', 'nik_hyundai', 'VARCHAR(50)')
        add_col_if_missing('employee', 'departement', 'VARCHAR(100)')
        
        # Tambahkan migrasi lain jika diperlukan (misal di tabel lain)
        
        conn.close()
        print("Migrasi database selesai.")
    except Exception as e:
        print(f"Gagal migrasi: {e}")

def _find_assets_for_holder(holder):
    """Cari semua Asset yang terhubung ke AssetHolder ini via SN atau Nama Pengguna."""
    sns = []
    # Kumpulkan semua SN dari field yang ada
    for f in AH_SN_FIELDS:
        val = getattr(holder, f)
        if val: sns.append(val.strip())
    
    assets = []
    
    # 1. Cari berdasarkan Serial Number
    if sns:
        found_assets = Asset.query.filter(Asset.serial_number.in_(sns)).all()
        assets.extend(found_assets)
    
    # 2. Cari berdasarkan Nama Pengguna (jika sudah disinkron sebelumnya)
    if holder.nama_karyawan:
        found_by_name = Asset.query.filter_by(pengguna=holder.nama_karyawan).all()
        assets.extend(found_by_name)
    
    # Deduplikasi berdasarkan ID agar tidak dobel
    unique_assets = {a.id: a for a in assets}
    return list(unique_assets.values())

def create_app():
    with app.app_context():
        # 1. Migrasi dulu (tambah kolom ke DB lama jika perlu)
        migrate_db()
        
        # 2. Baru buat tabel baru jika belum ada
        db.create_all()
        
        # 3. Inisialisasi data default
        init_root()
        init_settings()
    return app

# ====================== MAIN ======================
def create_app():
    with app.app_context():
        db.create_all()
        migrate_db()    # ← PINDAH KE ATAS (tambah kolom dulu)
        init_root()     # ← Baru query user
        init_settings()
    return app

@app.before_request
def check_license_and_menu():
    skip = ['login', 'logout', 'reset_password', 'static', 'uploads', 'apply']
    if any(s in request.path for s in skip):
        return
    if 'user_id' not in session:
        if request.path == '/apply':
            return
        return None
    route_menu = {
        'dashboard': 'dashboard', 'employees': 'employees', 'applications': 'applications',
        'job_positions': 'job_positions',
        'inventory': 'inventory', 'asset_holder': 'asset_holder', 'documents': 'documents',
        'settings': 'settings', 'logs': 'logs',
    }
    for route, menu in route_menu.items():
        if request.path.startswith('/' + route):
            if not menu_ok(menu):
                flash('Menu tidak tersedia dalam paket lisensi Anda.', 'warning')
                return redirect(url_for('dashboard'))
            break
    if request.path == '/employees/add' and Employee.query.count() >= max_emp():
        flash('Max ' + str(max_emp()) + ' karyawan. Upgrade lisensi.', 'warning')
        return redirect(url_for('employees'))

@app.cli.command('create-root')
def create_root_cmd():
    with app.app_context():
        db.create_all()
        init_root()
        init_settings()

@app.cli.command('gen-license')
def gen_license_cmd():
    print('License Code: ' + gen_lic())

# ====================== RECYCLE BIN / TRASH ======================
@app.route('/trash')
@role_req('root', 'superadmin')
def trash_list():
    items = Trash.query.order_by(Trash.deleted_at.desc()).all()
    
    rows = ''
    for t in items:
        # Badge warna sesuai model
        color = {'Employee': '#3498db', 'Application': '#e67e22', 'Asset': '#2ecc71', 'AssetHolder': '#9b59b6'}.get(t.model_name, '#95a5a6')
        
        # Ambil info penting dari JSON
        try:
            data = json.loads(t.data)
            info = data.get('nama', data.get('nama_lengkap', data.get('merk', data.get('nama_karyawan', '-'))))
        except:
            info = '-'
            
        deleter = User.query.get(t.deleted_by)
        deleter_name = deleter.username if deleter else '-'
        
        rows += f'''
        <tr>
            <td><span class="badge" style="background:{color};color:#fff">{t.model_name}</span></td>
            <td><strong>{info}</strong><br><small class="text-muted">ID: {t.original_id}</small></td>
            <td>{deleter_name}</td>
            <td>{t.deleted_at.strftime('%d/%m/%Y %H:%M') if t.deleted_at else '-'}</td>
            <td>
                <div class="btn-group btn-group-sm">
                    <button onclick="restoreItem({t.id})" class="btn btn-outline-success" title="Restore"><i class="fas fa-undo"></i></button>
                    <button onclick="permanentDelete({t.id})" class="btn btn-outline-danger" title="Hapus Permanen"><i class="fas fa-times"></i></button>
                </div>
            </td>
        </tr>
        '''

    content = f'''
    <div class="cd">
        <div class="ch">
            <span><i class="fas fa-trash-alt me-2"></i>Recycle Bin (Sampah)</span>
            <button class="btn btn-outline-danger btn-sm" onclick="emptyTrash()"><i class="fas fa-trash me-1"></i>Kosongkan Sampah</button>
        </div>
        <div class="trw">
            <table class="tbl">
                <thead>
                    <tr>
                        <th>Tipe Data</th>
                        <th>Info Data</th>
                        <th>Dihapus Oleh</th>
                        <th>Waktu Hapus</th>
                        <th>Aksi</th>
                    </tr>
                </thead>
                <tbody>{rows}</tbody>
            </table>
        </div>
    </div>
    <script>
    function restoreItem(tid){{
        if(!confirm('Restore data ini? Data akan dikembalikan ke daftar utama.')) return;
        fetch('/trash/restore/'+tid, {{method: 'POST'}})
        .then(r=>r.json())
        .then(d=>{{ if(d.ok) location.reload(); else alert(d.msg); }});
    }}
    function permanentDelete(tid){{
        if(!confirm('Hapus PERMANEN? Data dan file terkait akan dihapus selamanya.')) return;
        fetch('/trash/delete/'+tid, {{method: 'POST'}})
        .then(r=>r.json())
        .then(d=>{{ if(d.ok) location.reload(); else alert(d.msg); }});
    }}
    function emptyTrash(){{
        if(!confirm('Kosongkan SEMUA sampah? Tindakan ini tidak bisa dibatalkan.')) return;
        fetch('/trash/empty', {{method: 'POST'}})
        .then(r=>r.json())
        .then(d=>{{ if(d.ok) location.reload(); else alert(d.msg); }});
    }}
    </script>
    '''
    return render_template_string(base('Recycle Bin', content, 'trash'))

@app.route('/trash/restore/<tid>', methods=['POST'])
@role_req('root', 'superadmin')
def trash_restore(tid):
    t = Trash.query.get_or_404(tid)
    try:
        data = json.loads(t.data)
        
        # Mapping model
        model_map = {
            'Employee': Employee, 'Application': Application, 'Asset': Asset, 
            'AssetHolder': AssetHolder, 'CompanyDocument': CompanyDocument
        }
        ModelClass = model_map.get(t.model_name)
        if not ModelClass:
            return jsonify({'ok': False, 'msg': 'Model tidak dikenali'})

        # Cek duplikat ID (jika pakai ID lama) atau buat baru
        # Kita buat objek baru agar aman dari constraint duplikat ID
        obj = ModelClass()
        for k, v in data.items():
            if k == 'id': continue # Lewati ID lama, biarkan DB generate baru
            if hasattr(obj, k):
                # Handle konversi tanggal
                if k in ('tanggal_lahir', 'join_date_psg', 'end_date_contract', 'tanggal', 'created_at', 'updated_at', 'deleted_at'):
                    if v: 
                        try: v = datetime.datetime.fromisoformat(v)
                        except: pass
                setattr(obj, k, v)
        
        db.session.add(obj)
        db.session.delete(t) # Hapus dari trash
        db.session.commit()
        flash(f'Data berhasil di-restore!', 'success')
        return jsonify({'ok': True})
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'msg': str(e)})

@app.route('/trash/delete/<tid>', methods=['POST'])
@role_req('root', 'superadmin')
def trash_delete_permanent(tid):
    t = Trash.query.get_or_404(tid)
    try:
        data = json.loads(t.data)
        
        # Hapus file fisik jika ada field foto/dokumen
        # Daftar field yang biasanya berisi path file
        file_fields = ['foto', 'cv', 'ijazah', 'ktp', 'kk', 'skck', 'file_path', 
                       'foto_barang', 'foto_nota', 'foto_lain', 
                       'foto_smartphone', 'foto_pc_laptop', 'foto_charger_pc_laptop']
        
        for field in file_fields:
            path = data.get(field)
            if path:
                del_file(path) # Fungsi helper hapus file fisik yang sudah ada
        
        db.session.delete(t)
        db.session.commit()
        return jsonify({'ok': True})
    except Exception as e:
        return jsonify({'ok': False, 'msg': str(e)})

@app.route('/trash/empty', methods=['POST'])
@role_req('root', 'superadmin')
def trash_empty():
    try:
        # Ambil semua data untuk hapus file
        all_trash = Trash.query.all()
        for t in all_trash:
            data = json.loads(t.data)
            file_fields = ['foto', 'cv', 'file_path', 'foto_barang', 'foto_nota', 'foto_lain', 'foto_smartphone', 'foto_pc_laptop']
            for field in file_fields:
                path = data.get(field)
                if path: del_file(path)
            db.session.delete(t)
        db.session.commit()
        return jsonify({'ok': True})
    except Exception as e:
        return jsonify({'ok': False, 'msg': str(e)})

# ====================== LEVELING KARYAWAN ======================
@app.route('/leveling')
@role_req('root', 'superadmin', 'admin')
def leveling_list():
    levels = OptionList.query.filter_by(category='level_karyawan').order_by(OptionList.value).all()
    
    rows = ''
    for i, lv in enumerate(levels, 1):
        # Cek penggunaan level ini di data karyawan
        used_count = Employee.query.filter_by(level_karyawan=lv.value).count()
        
        rows += '<tr>'
        rows += '<td class="text-center">' + str(i) + '</td>'
        rows += '<td><strong>' + lv.value + '</strong></td>'
        rows += '<td class="text-center"><span class="badge badge-i">' + str(used_count) + ' karyawan</span></td>'
        rows += '<td>'
        rows += '<div class="btn-group btn-group-sm">'
        rows += '<button class="btn btn-outline-primary btn-sm" onclick="editLevel(' + str(lv.id) + ', \'' + hesc(lv.value) + '\')"><i class="fas fa-edit"></i></button>'
        if used_count == 0:
            rows += '<a href="#" onclick="cfd(\'/leveling/delete/' + str(lv.id) + '\')" class="btn btn-outline-danger btn-sm"><i class="fas fa-trash"></i></a>'
        rows += '</div>'
        rows += '</td>'
        rows += '</tr>'

    content = '<div class="cd"><div class="ch"><span><i class="fas fa-layer-group me-2"></i>Manajemen Level Karyawan</span></div><div class="cb">'
    content += '<div class="alert al-i mb-3"><i class="fas fa-info-circle me-2"></i>Tambahkan daftar level (contoh: "Staff", "Supervisor", "Manager") yang akan digunakan pada form Data Karyawan.</div>'
    
    # Form Tambah
    content += '<form method="POST" action="/leveling/add" class="d-flex gap-2 mb-3 align-items-end">'
    content += '<div style="flex:1"><label class="fl">Nama Level Baru</label><input type="text" name="level_name" class="fc" placeholder="Contoh: Senior Manager" required></div>'
    content += '<button type="submit" class="btn btn-primary btn-sm"><i class="fas fa-plus me-1"></i>Tambah</button>'
    content += '</form>'

    # Tabel
    if levels:
        content += '<div class="trw"><table class="tbl"><thead><tr><th class="text-center" style="width:50px">#</th><th>Nama Level</th><th class="text-center" style="width:120px">Digunakan</th><th style="width:100px">Aksi</th></tr></thead><tbody>' + rows + '</tbody></table></div>'
    else:
        content += '<div class="text-center text-muted py-4"><i class="fas fa-inbox fa-2x mb-2 d-block"></i><small>Belum ada data level. Silakan tambahkan di atas.</small></div>'

    content += '</div></div>'

    # Script Edit
    content += '''
    <script>
    function editLevel(id, oldName){
        var newName = prompt("Edit Nama Level:", oldName);
        if(newName && newName !== oldName){
            if(!newName.trim()){ alert("Nama tidak boleh kosong!"); return; }
            fetch("/leveling/edit", {
                method: "POST",
                headers: {"Content-Type": "application/json"},
                body: JSON.stringify({id: id, value: newName.trim()})
            })
            .then(r => r.json())
            .then(d => {
                if(d.ok) location.reload();
                else alert(d.msg);
            });
        }
    }
    </script>
    '''
    return render_template_string(base('Level Karyawan', content, 'leveling'))

@app.route('/leveling/add', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def leveling_add():
    name = request.form.get('level_name', '').strip()
    if not name:
        flash('Nama level tidak boleh kosong!', 'danger')
        return redirect(url_for('leveling_list'))
    
    # Cek duplikat
    if OptionList.query.filter_by(category='level_karyawan', value=name).first():
        flash('Level "' + name + '" sudah ada!', 'warning')
        return redirect(url_for('leveling_list'))
    
    db.session.add(OptionList(category='level_karyawan', value=name))
    db.session.commit()
    log_act(session['user_id'], session['username'], 'ADD_LEVEL', 'Tambah level: ' + name)
    flash('Level "' + name + '" berhasil ditambahkan!', 'success')
    return redirect(url_for('leveling_list'))

@app.route('/leveling/edit', methods=['POST'])
@role_req('root', 'superadmin', 'admin')
def leveling_edit():
    data = request.json
    lid = data.get('id')
    new_val = data.get('value', '').strip()
    
    if not lid or not new_val:
        return jsonify({'ok': False, 'msg': 'Data tidak valid'})

    opt = OptionList.query.get(lid)
    if not opt:
        return jsonify({'ok': False, 'msg': 'Level tidak ditemukan'})
    
    # Cek duplikat nama baru
    exists = OptionList.query.filter(OptionList.category == 'level_karyawan', OptionList.value == new_val, OptionList.id != lid).first()
    if exists:
        return jsonify({'ok': False, 'msg': 'Nama level sudah digunakan!'})

    old_name = opt.value
    opt.value = new_val
    
    # Update data karyawan yang pakai level lama
    Employee.query.filter_by(level_karyawan=old_name).update({'level_karyawan': new_val})
    
    db.session.commit()
    log_act(session['user_id'], session['username'], 'EDIT_LEVEL', 'Edit level: ' + old_name + ' -> ' + new_val)
    return jsonify({'ok': True})

@app.route('/leveling/delete/<int:lid>')
@role_req('root', 'superadmin', 'admin')
def leveling_delete(lid):
    opt = OptionList.query.get_or_404(lid)
    if opt.category != 'level_karyawan':
        flash('Data tidak valid!', 'danger')
        return redirect(url_for('leveling_list'))
        
    # Cek penggunaan
    used = Employee.query.filter_by(level_karyawan=opt.value).count()
    if used > 0:
        flash('Tidak bisa hapus! Level digunakan oleh ' + str(used) + ' karyawan.', 'danger')
        return redirect(url_for('leveling_list'))
        
    name = opt.value
    db.session.delete(opt)
    db.session.commit()
    log_act(session['user_id'], session['username'], 'DEL_LEVEL', 'Hapus level: ' + name)
    flash('Level berhasil dihapus!', 'success')
    return redirect(url_for('leveling_list'))

# ====================== START ======================
if __name__ == '__main__':
    print("""""")
    create_app()
    app.run(debug=True, host='0.0.0.0', port=5004)