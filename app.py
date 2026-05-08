"""
ScreenPlant Pro — Flask Backend
ID Card Generation System for Tariq Printing Solutions
"""

import os, json, uuid, zipfile, io, base64, binascii, csv, re, tempfile, difflib, shutil, sqlite3, threading, time, hmac, hashlib, logging
from datetime import datetime
from functools import wraps
from contextlib import closing
from flask import Flask, request, jsonify, send_file, send_from_directory, session, g
from flask_cors import CORS
from werkzeug.utils import secure_filename
from PIL import Image, ImageDraw, ImageFont, ImageFilter
import reportlab
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.lib.pagesizes import A4, A3
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate
try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    OPENPYXL_OK = True
except ImportError:
    openpyxl = None
    Font = Alignment = PatternFill = Border = Side = None
    OPENPYXL_OK = False
try:
    import fitz  # PyMuPDF — for reading CorelDraw PDFs
    PYMUPDF_OK = True
except ImportError:
    PYMUPDF_OK = False
try:
    import qrcode
    QRCODE_OK = True
except ImportError:
    qrcode = None
    QRCODE_OK = False

app = Flask(__name__, static_folder='../frontend', static_url_path='')
app.config.update(
    SECRET_KEY=os.environ.get('SCREENPLANT_SECRET_KEY', 'change-this-secret-before-production'),
    MAX_CONTENT_LENGTH=int(os.environ.get('SCREENPLANT_MAX_UPLOAD_MB', '25')) * 1024 * 1024,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE='Lax',
)
CORS(app, origins=os.environ.get('SCREENPLANT_CORS_ORIGINS', 'http://localhost:5000,http://127.0.0.1:5000').split(','), supports_credentials=True)

logging.basicConfig(
    level=os.environ.get('SCREENPLANT_LOG_LEVEL', 'INFO'),
    format='%(asctime)s %(levelname)s %(name)s: %(message)s'
)
logger = logging.getLogger('screenplant')

# ── Paths ─────────────────────────────────────────────────────────────────────
BASE_DIR        = os.path.dirname(os.path.abspath(__file__))
FRONTEND_DIR    = os.path.join(BASE_DIR, '../frontend')
UPLOADS_DIR     = os.path.join(BASE_DIR, 'uploads')
GENERATED_DIR   = os.path.join(BASE_DIR, 'generated')
TEMPLATES_DIR   = os.path.join(BASE_DIR, 'templates_store')
DB_FILE         = os.path.join(BASE_DIR, 'database.json')
SQLITE_FILE     = os.path.join(BASE_DIR, 'screenplant.sqlite3')
BACKUPS_DIR     = os.path.join(BASE_DIR, 'backups')
FONTS_DIR       = os.path.join(BASE_DIR, 'fonts')

for d in [UPLOADS_DIR, GENERATED_DIR, TEMPLATES_DIR, FONTS_DIR, BACKUPS_DIR]:
    os.makedirs(d, exist_ok=True)

# ── Database (JSON file — simple, portable) ────────────────────────────────────
DEFAULT_DB = {"schools": [], "submissions": [], "templates": [], "orders": [], "settings": {
    "biz_name": "Tariq Printing Solutions",
    "owner": "Tariq Bhaiya",
    "phone": "+91 98765 43210",
    "email": "",
    "price_per_card": 25
}, "deleted_items": []}

db_lock = threading.RLock()
rate_bucket = {}

def db_conn():
    conn = sqlite3.connect(SQLITE_FILE, timeout=30)
    conn.execute('PRAGMA journal_mode=WAL')
    conn.execute('PRAGMA busy_timeout=30000')
    return conn

def init_db():
    with closing(db_conn()) as conn:
        conn.execute('''
            CREATE TABLE IF NOT EXISTS data_state (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                payload TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
        ''')
        row = conn.execute('SELECT payload FROM data_state WHERE id = 1').fetchone()
        if row:
            return
        payload = DEFAULT_DB.copy()
        if os.path.exists(DB_FILE):
            try:
                with open(DB_FILE, 'r', encoding='utf-8') as f:
                    payload = ensure_db_shape(json.load(f))
                logger.info("Migrated database.json into SQLite")
            except (OSError, json.JSONDecodeError) as e:
                logger.exception("Could not read database.json; starting fresh: %s", e)
        conn.execute(
            'INSERT INTO data_state (id, payload, updated_at) VALUES (1, ?, ?)',
            (json.dumps(ensure_db_shape(payload), default=str), datetime.now().isoformat())
        )
        conn.commit()

def recover_from_json_backup():
    backups = sorted(
        [os.path.join(BACKUPS_DIR, f) for f in os.listdir(BACKUPS_DIR) if f.endswith('.json')],
        key=os.path.getmtime,
        reverse=True
    )
    for path in backups:
        try:
            with open(path, 'r', encoding='utf-8') as f:
                return ensure_db_shape(json.load(f))
        except (OSError, json.JSONDecodeError):
            logger.warning("Skipping corrupted backup %s", path)
    return ensure_db_shape(DEFAULT_DB.copy())

def load_db():
    init_db()
    try:
        with closing(db_conn()) as conn:
            row = conn.execute('SELECT payload FROM data_state WHERE id = 1').fetchone()
            return ensure_db_shape(json.loads(row[0])) if row else ensure_db_shape(DEFAULT_DB.copy())
    except (sqlite3.DatabaseError, json.JSONDecodeError) as e:
        logger.exception("SQLite state is corrupted; recovering from latest JSON backup: %s", e)
        db = recover_from_json_backup()
        save_db(db)
        return db

def save_db(db):
    init_db()
    payload = json.dumps(ensure_db_shape(db), indent=2, default=str)
    with closing(db_conn()) as conn:
        conn.execute(
            'INSERT INTO data_state (id, payload, updated_at) VALUES (1, ?, ?) '
            'ON CONFLICT(id) DO UPDATE SET payload=excluded.payload, updated_at=excluded.updated_at',
            (payload, datetime.now().isoformat())
        )
        conn.commit()

def create_backup(label='manual'):
    db = load_db()
    safe_label = re.sub(r'[^a-zA-Z0-9_-]+', '_', label)[:30] or 'manual'
    fname = f"screenplant_{safe_label}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
    path = os.path.join(BACKUPS_DIR, fname)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(db, f, indent=2, default=str)
    return fname, path

def gen_id(prefix=""):
    return prefix + str(uuid.uuid4())[:8]

ALLOWED_FORM_FIELD_TYPES = {
    'text', 'textarea', 'number', 'email', 'tel', 'date',
    'select', 'radio', 'checkbox', 'photo', 'signature', 'heading'
}
ALLOWED_SUBMISSION_STATUSES = {'pending', 'generated', 'printed', 'paid', 'partial', 'pending_pay'}
MAX_SCHEMA_FIELDS = 60
MAX_IMAGE_BYTES = 8 * 1024 * 1024
MAX_DOC_BYTES = 25 * 1024 * 1024
MAX_ZIP_BYTES = 30 * 1024 * 1024
MAX_ZIP_UNCOMPRESSED = 150 * 1024 * 1024
MAX_ZIP_FILES = 1000
IMAGE_EXTS = {'.jpg', '.jpeg', '.png', '.webp'}
IMAGE_MIMES = {'image/jpeg', 'image/png', 'image/webp'}
DOC_EXTS = IMAGE_EXTS | {'.pdf'}
DOC_MIMES = IMAGE_MIMES | {'application/pdf'}

def ensure_db_shape(db):
    db.setdefault("schools", [])
    db.setdefault("submissions", [])
    db.setdefault("templates", [])
    db.setdefault("orders", [])
    db.setdefault("settings", {})
    db.setdefault("deleted_items", [])
    normalize_submission_display_fields(db)
    return db

def normalize_submission_display_fields(db):
    school_map = {s.get('id'): s for s in db.get('schools', [])}
    name_hints = ('name', 'student name', 'employee name')
    for sub in db.get('submissions', []):
        extra = sub.setdefault('extra_fields', {})
        schema = school_map.get(sub.get('school_id'), {}).get('form_schema', [])
        data_fields = [f for f in schema if f.get('type') not in {'photo', 'signature', 'heading'}]
        has_name_field = any(any(h in str(f.get('label', '')).lower() for h in name_hints) and 'father' not in str(f.get('label', '')).lower() for f in data_fields)
        if sub.get('roll_no') and sub.get('id') and str(sub.get('roll_no')).upper() == str(sub.get('id'))[-6:].upper():
            sub['roll_no'] = ''
        if sub.get('name') and not has_name_field:
            if not extra and len(data_fields) == 1:
                extra[clean_text(data_fields[0].get('label') or 'Text', 120)] = clean_text(sub.get('name'), 1000)
                sub['name'] = ''
            elif extra and any(str(v).strip() == str(sub.get('name')).strip() for v in extra.values()):
                sub['name'] = ''
        if not sub.get('unique_id'):
            sub['unique_id'] = sub.get('roll_no') or sub.get('name') or next((v for v in extra.values() if v), '') or sub.get('id')

def clean_text(value, max_len=250):
    value = '' if value is None else str(value)
    value = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', value)
    value = re.sub(r'<[^>]*?>', '', value)
    return value.strip()[:max_len]

def parse_float(value, default, min_value=None, max_value=None):
    try:
        parsed = float(value)
    except (TypeError, ValueError):
        return default
    if min_value is not None:
        parsed = max(min_value, parsed)
    if max_value is not None:
        parsed = min(max_value, parsed)
    return parsed

def parse_int(value, default, min_value=None, max_value=None):
    try:
        parsed = int(value)
    except (TypeError, ValueError):
        return default
    if min_value is not None:
        parsed = max(min_value, parsed)
    if max_value is not None:
        parsed = min(max_value, parsed)
    return parsed

def file_size(file_storage):
    pos = file_storage.stream.tell()
    file_storage.stream.seek(0, os.SEEK_END)
    size = file_storage.stream.tell()
    file_storage.stream.seek(pos)
    return size

def validate_upload(file_storage, allowed_exts, allowed_mimes, max_bytes):
    if not file_storage or not file_storage.filename:
        return None
    size = file_size(file_storage)
    if size > max_bytes:
        raise ValueError(f"File is too large. Max allowed is {max_bytes // (1024 * 1024)} MB.")
    ext = os.path.splitext(secure_filename(file_storage.filename))[1].lower()
    if ext not in allowed_exts:
        raise ValueError("Unsupported file type")
    mime = file_storage.mimetype or ''
    if allowed_mimes and mime and mime not in allowed_mimes:
        raise ValueError("Unsupported MIME type")
    if ext in IMAGE_EXTS:
        try:
            img = Image.open(file_storage.stream)
            img.verify()
            file_storage.stream.seek(0)
        except Exception as e:
            file_storage.stream.seek(0)
            raise ValueError("Invalid or corrupted image") from e
    return ext or os.path.splitext(file_storage.filename)[1].lower()

def validate_zip_bytes(raw):
    if len(raw) > MAX_ZIP_BYTES:
        raise ValueError("ZIP file is too large")
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        infos = zf.infolist()
        if len(infos) > MAX_ZIP_FILES:
            raise ValueError("ZIP has too many files")
        total = sum(i.file_size for i in infos)
        if total > MAX_ZIP_UNCOMPRESSED:
            raise ValueError("ZIP expands to too much data")
        for info in infos:
            if os.path.isabs(info.filename) or '..' in info.filename.replace('\\', '/').split('/'):
                raise ValueError("Unsafe ZIP entry path")
    return True

def deleted_record(item_type, item):
    return {
        "id": gen_id("del_"),
        "type": item_type,
        "item_id": item.get('id'),
        "data": item,
        "deleted_at": datetime.now().isoformat()
    }

def sanitize_form_schema(fields):
    if not isinstance(fields, list):
        return []
    cleaned = []
    seen_ids = set()
    for raw in fields[:MAX_SCHEMA_FIELDS]:
        if not isinstance(raw, dict):
            continue
        field_type = clean_text(raw.get('type'), 30).lower()
        if field_type not in ALLOWED_FORM_FIELD_TYPES:
            continue
        field_id = clean_text(raw.get('id'), 40) or gen_id('f_')
        if field_id in seen_ids:
            field_id = gen_id('f_')
        seen_ids.add(field_id)
        label = clean_text(raw.get('label') or raw.get('headingText') or field_type.title(), 120)
        item = {
            "id": field_id,
            "type": field_type,
            "label": label,
            "placeholder": clean_text(raw.get('placeholder'), 160),
            "required": bool(raw.get('required')),
            "width": "full" if raw.get('width') == 'full' or field_type in {'photo', 'signature', 'textarea', 'heading'} else "half"
        }
        if field_type in {'select', 'radio'}:
            opts = [clean_text(x, 80) for x in str(raw.get('options', '')).split(',')]
            item["options"] = ','.join([x for x in opts if x][:80])
        if field_type == 'heading':
            item["headingText"] = clean_text(raw.get('headingText') or label, 140)
            item["required"] = False
        cleaned.append(item)
    return cleaned

def unique_upload_path(stem, ext):
    path = os.path.join(UPLOADS_DIR, stem + ext)
    if not os.path.exists(path):
        return path
    for i in range(2, 1000):
        candidate = os.path.join(UPLOADS_DIR, f"{stem}_{i}{ext}")
        if not os.path.exists(candidate):
            return candidate
    return os.path.join(UPLOADS_DIR, f"{stem}_{gen_id()}{ext}")

def is_admin():
    return bool(session.get('admin'))

def csrf_token():
    token = session.get('csrf_token')
    if not token:
        token = hashlib.sha256(os.urandom(32)).hexdigest()
        session['csrf_token'] = token
    return token

def admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not is_admin():
            return jsonify({"error": "Authentication required"}), 401
        if request.method in {'POST', 'PUT', 'PATCH', 'DELETE'}:
            sent = request.headers.get('X-CSRF-Token', '')
            if not sent or not hmac.compare_digest(sent, csrf_token()):
                return jsonify({"error": "Invalid CSRF token"}), 403
        return fn(*args, **kwargs)
    return wrapper

def rate_limited(key, limit, window_seconds):
    now = time.time()
    bucket = rate_bucket.setdefault(key, [])
    bucket[:] = [t for t in bucket if now - t < window_seconds]
    if len(bucket) >= limit:
        return True
    bucket.append(now)
    return False

@app.before_request
def before_request_hardening():
    client_ip = request.headers.get('X-Forwarded-For', request.remote_addr or 'local').split(',')[0].strip()
    if request.endpoint in {'auth_login', 'submit_form'} and rate_limited(f"{request.endpoint}:{client_ip}", 20, 60):
        return jsonify({"error": "Too many requests. Please wait and try again."}), 429
    if request.method in {'POST', 'PUT', 'PATCH', 'DELETE'}:
        db_lock.acquire()
        g.db_lock_acquired = True

@app.after_request
def after_request_hardening(response):
    response.headers['X-Content-Type-Options'] = 'nosniff'
    response.headers['X-Frame-Options'] = 'SAMEORIGIN'
    response.headers['Referrer-Policy'] = 'strict-origin-when-cross-origin'
    if getattr(g, 'db_lock_acquired', False):
        db_lock.release()
    return response

@app.errorhandler(413)
def payload_too_large(_err):
    return jsonify({"error": "Uploaded data is too large"}), 413

@app.route('/api/auth/login', methods=['POST'])
def auth_login():
    data = request.json or {}
    configured_user = os.environ.get('SCREENPLANT_ADMIN_USER', 'admin')
    configured_pass = os.environ.get('SCREENPLANT_ADMIN_PASSWORD', 'admin123')
    if hmac.compare_digest(str(data.get('username', '')), configured_user) and hmac.compare_digest(str(data.get('password', '')), configured_pass):
        session.clear()
        session['admin'] = True
        token = csrf_token()
        logger.info("Admin logged in from %s", request.remote_addr)
        return jsonify({"ok": True, "csrf_token": token})
    logger.warning("Failed admin login from %s", request.remote_addr)
    return jsonify({"error": "Invalid credentials"}), 401

@app.route('/api/auth/logout', methods=['POST'])
def auth_logout():
    session.clear()
    return jsonify({"ok": True})

@app.route('/api/auth/me', methods=['GET'])
def auth_me():
    return jsonify({"admin": is_admin(), "csrf_token": csrf_token() if is_admin() else ""})

# ── Serve Frontend ─────────────────────────────────────────────────────────────
@app.route('/')
def index():
    return send_from_directory(FRONTEND_DIR, 'index.html')

@app.route('/<path:path>')
def static_files(path):
    return send_from_directory(FRONTEND_DIR, path)

# ── Serve uploaded files (photos, signatures) ──────────────────────────────────
@app.route('/uploads/<filename>')
def serve_upload(filename):
    filename = secure_filename(filename)
    if not filename:
        return jsonify({"error": "File not found"}), 404
    # Try uploads dir first, then templates dir
    if os.path.exists(os.path.join(UPLOADS_DIR, filename)):
        return send_from_directory(UPLOADS_DIR, filename)
    if os.path.exists(os.path.join(TEMPLATES_DIR, filename)):
        return send_from_directory(TEMPLATES_DIR, filename)
    return jsonify({"error": "File not found"}), 404

# ══════════════════════════════════════════════════════════════════════════════
#  SCHOOLS API
# ══════════════════════════════════════════════════════════════════════════════
@app.route('/api/schools', methods=['GET'])
def get_schools():
    db = load_db()
    schools = db['schools']
    if not is_admin():
        return jsonify([{
            "id": s.get("id"),
            "name": s.get("name", ""),
            "type": s.get("type", "School"),
            "color": s.get("color", "#1a73e8"),
            "form_schema": s.get("form_schema", [])
        } for s in schools])
    # Enrich with submission count
    for s in schools:
        s['submission_count'] = sum(1 for sub in db['submissions'] if sub.get('school_id') == s['id'])
    return jsonify(schools)

@app.route('/api/schools', methods=['POST'])
@admin_required
def add_school():
    db = load_db()
    data = request.json or {}
    school = {
        "id": gen_id("sch_"),
        "name": clean_text(data.get("name"), 140),
        "type": clean_text(data.get("type") or "School", 40),
        "contact": clean_text(data.get("contact"), 120),
        "phone": clean_text(data.get("phone"), 60),
        "email": clean_text(data.get("email"), 120),
        "address": clean_text(data.get("address"), 300),
        "color": clean_text(data.get("color") or "#1a73e8", 20),
        "notes": clean_text(data.get("notes"), 500),
        "created_at": datetime.now().isoformat()
    }
    if not school["name"]:
        return jsonify({"error": "School name is required"}), 400
    db["schools"].append(school)
    save_db(db)
    return jsonify(school), 201

@app.route('/api/schools/<school_id>', methods=['PUT'])
@admin_required
def update_school(school_id):
    db = load_db()
    school = next((s for s in db['schools'] if s['id'] == school_id), None)
    if not school:
        return jsonify({"error": "School not found"}), 404
    data = request.json or {}
    for k in ['name','type','contact','phone','email','address','color','notes']:
        if k in data:
            school[k] = clean_text(data[k], 500 if k == 'notes' else 300)
    save_db(db)
    return jsonify(school)

@app.route('/api/schools/<school_id>', methods=['DELETE'])
@admin_required
def delete_school(school_id):
    db = load_db()
    school = next((s for s in db['schools'] if s['id'] == school_id), None)
    if school:
        db.setdefault('deleted_items', []).append(deleted_record('school', school))
    deleted_subs = [s for s in db['submissions'] if s.get('school_id') == school_id]
    for sub in deleted_subs:
        db.setdefault('deleted_items', []).append(deleted_record('submission', sub))
    db['schools'] = [s for s in db['schools'] if s['id'] != school_id]
    db['submissions'] = [s for s in db['submissions'] if s.get('school_id') != school_id]
    save_db(db)
    return jsonify({"ok": True})

# ══════════════════════════════════════════════════════════════════════════════
#  TEMPLATE UPLOAD API
# ══════════════════════════════════════════════════════════════════════════════
@app.route('/api/templates', methods=['GET'])
@admin_required
def get_templates():
    db = load_db()
    return jsonify(db.get('templates', []))

@app.route('/api/templates', methods=['POST'])
@admin_required
def upload_template():
    """
    Accepts:
      - file: the CorelDraw-exported PNG/JPG/PDF template
      - school_id, name, card_w_mm, card_h_mm,
        fields JSON: {name:{x,y,size,color}, rollno:{...}, ...}
    """
    db = load_db()
    school_id  = request.form.get('school_id', '')
    tpl_name   = clean_text(request.form.get('name', 'Template'), 140)
    card_w_mm  = parse_float(request.form.get('card_w_mm', 85.6), 85.6, 20, 300)
    card_h_mm  = parse_float(request.form.get('card_h_mm', 54), 54, 20, 300)
    style      = clean_text(request.form.get('style', 'classic'), 40)
    color1     = clean_text(request.form.get('color1', '#1a73e8'), 20)
    color2     = clean_text(request.form.get('color2', '#ffffff'), 20)
    fields_raw = request.form.get('fields', '{}')
    try:
        fields = json.loads(fields_raw)
    except json.JSONDecodeError:
        fields = {}

    file = request.files.get('file')
    file_path = None
    if file and file.filename:
        try:
            ext = validate_upload(file, DOC_EXTS, DOC_MIMES, MAX_DOC_BYTES)
        except ValueError as e:
            return jsonify({"error": str(e)}), 400
        fname = gen_id("tpl_") + ext
        file_path = os.path.join(TEMPLATES_DIR, fname)
        file.save(file_path)

    template = {
        "id": gen_id("tpl_"),
        "name": tpl_name,
        "school_id": school_id,
        "file": file_path,
        "card_w_mm": card_w_mm,
        "card_h_mm": card_h_mm,
        "style":  style,
        "color1": color1,
        "color2": color2,
        "fields": fields,        # field layout positions
        "created_at": datetime.now().isoformat()
    }
    db.setdefault('templates', []).append(template)
    save_db(db)
    return jsonify(template), 201

@app.route('/api/templates/<tpl_id>', methods=['DELETE'])
@admin_required
def delete_template(tpl_id):
    db = load_db()
    tpl = next((t for t in db.get('templates',[]) if t['id'] == tpl_id), None)
    if tpl and tpl.get('file') and os.path.exists(tpl['file']):
        os.remove(tpl['file'])
    db['templates'] = [t for t in db.get('templates',[]) if t['id'] != tpl_id]
    save_db(db)
    return jsonify({"ok": True})

@app.route('/api/templates/<tpl_id>', methods=['PUT'])
@admin_required
def update_template(tpl_id):
    db = load_db()
    tpl = next((t for t in db.get('templates', []) if t['id'] == tpl_id), None)
    if not tpl:
        return jsonify({"error": "Template not found"}), 404
    # Update via multipart form (same shape as upload)
    for k in ['name', 'school_id', 'style', 'color1', 'color2']:
        v = request.form.get(k)
        if v is not None:
            tpl[k] = clean_text(v, 200)
    for k in ['card_w_mm', 'card_h_mm']:
        v = request.form.get(k)
        if v is not None:
            tpl[k] = parse_float(v, tpl.get(k, 85.6 if k == 'card_w_mm' else 54), 20, 300)
    fields_raw = request.form.get('fields')
    if fields_raw:
        try:
            tpl['fields'] = json.loads(fields_raw)
        except json.JSONDecodeError:
            pass
    file = request.files.get('file')
    if file and file.filename:
        # Remove old file
        if tpl.get('file') and os.path.exists(tpl['file']):
            os.remove(tpl['file'])
        try:
            ext = validate_upload(file, DOC_EXTS, DOC_MIMES, MAX_DOC_BYTES)
        except ValueError as e:
            return jsonify({"error": str(e)}), 400
        fname = gen_id("tpl_") + ext
        file_path = os.path.join(TEMPLATES_DIR, fname)
        file.save(file_path)
        tpl['file'] = file_path
    save_db(db)
    return jsonify(tpl)

# ══════════════════════════════════════════════════════════════════════════════
#  FORM SCHEMA API
# ══════════════════════════════════════════════════════════════════════════════
@app.route('/api/form-schema/<school_id>', methods=['GET'])
def get_form_schema(school_id):
    db = load_db()
    school = next((s for s in db['schools'] if s['id'] == school_id), None)
    if not school:
        return jsonify({"error": "Not found"}), 404
    return jsonify({"fields": school.get('form_schema', [])})

@app.route('/api/form-schema/<school_id>', methods=['PUT'])
@admin_required
def save_form_schema(school_id):
    db = load_db()
    school = next((s for s in db['schools'] if s['id'] == school_id), None)
    if not school:
        return jsonify({"error": "Not found"}), 404
    data = request.json or {}
    school['form_schema'] = sanitize_form_schema(data.get('fields', []))
    save_db(db)
    return jsonify({"fields": school['form_schema']})

# ══════════════════════════════════════════════════════════════════════════════
#  SUBMISSIONS API
# ══════════════════════════════════════════════════════════════════════════════
@app.route('/api/submissions', methods=['GET'])
@admin_required
def get_submissions():
    db = load_db()
    school_id = request.args.get('school_id', '')
    status    = request.args.get('status', '')
    subs = db.get('submissions', [])
    if school_id:
        subs = [s for s in subs if s.get('school_id') == school_id]
    if status:
        subs = [s for s in subs if s.get('status') == status]
    subs = sorted(subs, key=lambda x: x.get('submitted_at',''), reverse=True)
    if 'page' in request.args or 'per_page' in request.args:
        page = parse_int(request.args.get('page'), 1, 1, 100000)
        per_page = parse_int(request.args.get('per_page'), 50, 1, 200)
        start = (page - 1) * per_page
        return jsonify({"items": subs[start:start + per_page], "total": len(subs), "page": page, "per_page": per_page})
    return jsonify(subs)

@app.route('/api/submissions', methods=['POST'])
def submit_form():
    """
    Multipart form:
      - Fields: name, roll_no (optional), class_dept, dob, blood, phone,
                father, address, email, validity, school_id
      - Files:  photo, signature (optional canvas PNG)

    Photo naming strategy:
      1. If roll_no / id / admission number is in the form → use it:  roll_{rollno}_{name}.jpg
      2. If no ID field but name exists                   → use name: {name}.jpg
      3. Last resort                                      → use sub_id (random)

    The unique_id field is always set to whichever identifier is used —
    this is what the photo injector uses to match photos to cards.
    """
    db = load_db()
    sub_id = gen_id("sub_")
    school_id = request.form.get('school_id', '')
    if not next((s for s in db.get('schools', []) if s.get('id') == school_id), None):
        return jsonify({"error": "Please select a valid school"}), 400

    # Helper: find a form value by a list of possible key names (fixed + dynamic label)
    def fget(fixed_key, *label_hints):
        v = request.form.get(fixed_key, '')
        if v:
            return v
        for key in request.form:
            kl = key.lower()
            for hint in label_hints:
                if hint in kl:
                    return request.form[key]
        return ''

    # ── Extract all standard fields first ─────────────────────────────────────
    name       = fget('name', 'name').strip()
    roll_no    = fget('roll_no', 'roll', 'id number', 'admission', 'reg no', 'emp id', 'student id').strip()
    class_dept = fget('class_dept', 'class', 'dept', 'department', 'section', 'grade', 'branch').strip()
    dob        = fget('dob', 'date of birth', 'birth').strip()
    blood      = fget('blood', 'blood').strip()
    phone      = fget('phone', 'phone', 'mobile', 'contact').strip()
    father     = fget('father', 'father', 'parent', 'guardian').strip()
    address    = fget('address', 'address').strip()
    email      = fget('email', 'email').strip()
    validity   = fget('validity', 'valid', 'expiry', 'expire', 'session').strip()

    # Resolve name — dynamic submit sends label-keyed fields
    system_keys = {'school_id', 'name', 'roll_no', 'class_dept', 'dob', 'blood',
                   'phone', 'father', 'address', 'email', 'validity', 'signature_data'}
    extra_fields = {}
    for key in request.form:
        if key not in system_keys:
            safe_key = clean_text(key, 120)
            safe_val = clean_text(request.form[key], 1000)
            if safe_key and safe_val != '':
                extra_fields[safe_key] = safe_val
    first_extra_value = next((v for v in extra_fields.values() if v), '')

    # ── Determine the unique identifier for this student ──────────────────────
    # Priority: roll_no > name > sub_id fragment
    # This identifier is used to name the photo file AND for injection matching.
    def safe_filename_part(s):
        """Strip characters unsafe for filenames."""
        return secure_filename(re.sub(r'[^\w\-]', '_', s.strip()))[:40] or gen_id('file_')

    if roll_no:
        unique_id = roll_no
        photo_label = f"{safe_filename_part(roll_no)}_{safe_filename_part(name or roll_no)}"
    elif name:
        unique_id = name
        photo_label = safe_filename_part(name)
    elif first_extra_value:
        unique_id = first_extra_value
        photo_label = safe_filename_part(first_extra_value)
    else:
        unique_id = sub_id
        photo_label = sub_id

    # ── Save photo (named after the student's identifier) ─────────────────────
    photo_path = None
    photo_file = request.files.get('photo')
    if photo_file and photo_file.filename:
        try:
            ext = validate_upload(photo_file, IMAGE_EXTS, IMAGE_MIMES, MAX_IMAGE_BYTES) or '.jpg'
        except ValueError as e:
            return jsonify({"error": str(e)}), 400
        photo_path = unique_upload_path(photo_label, ext)
        photo_file.save(photo_path)

    # ── Save signature ─────────────────────────────────────────────────────────
    sig_path = None
    sig_data = request.form.get('signature_data', '')
    if sig_data and sig_data.startswith('data:image'):
        try:
            _header, b64 = sig_data.split(',', 1)
            sig_bytes = base64.b64decode(b64, validate=True)
        except (ValueError, binascii.Error):
            return jsonify({"error": "Invalid signature image"}), 400
        if len(sig_bytes) > MAX_IMAGE_BYTES:
            return jsonify({"error": "Signature is too large"}), 400
        sig_path = unique_upload_path(photo_label + '_sig', '.png')
        with open(sig_path, 'wb') as f:
            f.write(sig_bytes)

    # ── Store all raw dynamic fields so nothing is lost ────────────────────────
    # Every key the frontend sent (excluding system keys and files) is stored in
    # extra_fields dict. This means custom labels like "Employee Code" are preserved.
    sub = {
        "id":           sub_id,
        "school_id":    school_id,
        "name":         name,
        "roll_no":      roll_no,          # Empty string if not in form — NO auto-generation
        "unique_id":    unique_id,        # What to use for matching and display
        "class_dept":   class_dept,
        "dob":          dob,
        "blood":        blood,
        "phone":        phone,
        "father":       father,
        "address":      address,
        "email":        email,
        "validity":     validity,
        "extra_fields": extra_fields,     # All custom dynamic labels preserved
        "photo_path":   photo_path,
        "photo_label":  photo_label,      # The actual filename stem used
        "sig_path":     sig_path,
        "status":       "pending",
        "submitted_at": datetime.now().isoformat()
    }

    dup_basis = {
        "school_id": school_id,
        "name": name,
        "roll_no": roll_no,
        "class_dept": class_dept,
        "phone": phone,
        "email": email,
        "extra_fields": extra_fields,
    }
    sub["duplicate_hash"] = hashlib.sha256(json.dumps(dup_basis, sort_keys=True).encode('utf-8')).hexdigest()
    if any(s.get('school_id') == school_id and s.get('duplicate_hash') == sub["duplicate_hash"] for s in db.get('submissions', [])):
        return jsonify({"error": "This submission already exists"}), 409

    db.setdefault('submissions', []).append(sub)
    save_db(db)
    return jsonify({"ok": True, "id": sub_id, "unique_id": unique_id}), 201

@app.route('/api/submissions/<sub_id>', methods=['GET'])
@admin_required
def get_submission(sub_id):
    db = load_db()
    sub = next((s for s in db['submissions'] if s['id'] == sub_id), None)
    if not sub:
        return jsonify({"error": "Not found"}), 404
    return jsonify(sub)

@app.route('/api/submissions/<sub_id>', methods=['DELETE'])
@admin_required
def delete_submission(sub_id):
    db = load_db()
    sub = next((s for s in db['submissions'] if s['id'] == sub_id), None)
    if sub:
        db.setdefault('deleted_items', []).append(deleted_record('submission', sub))
    db['submissions'] = [s for s in db['submissions'] if s['id'] != sub_id]
    save_db(db)
    return jsonify({"ok": True})

@app.route('/api/submissions/<sub_id>/status', methods=['PATCH'])
@admin_required
def update_status(sub_id):
    db = load_db()
    sub = next((s for s in db['submissions'] if s['id'] == sub_id), None)
    if not sub:
        return jsonify({"error": "Not found"}), 404
    data = request.json or {}
    status = data.get('status', sub['status'])
    if status not in ALLOWED_SUBMISSION_STATUSES:
        return jsonify({"error": "Invalid status"}), 400
    sub['status'] = status
    save_db(db)
    return jsonify(sub)

@app.route('/api/deleted', methods=['GET'])
@admin_required
def get_deleted_items():
    db = load_db()
    item_type = request.args.get('type', '')
    items = db.get('deleted_items', [])
    if item_type:
        items = [x for x in items if x.get('type') == item_type]
    return jsonify(sorted(items, key=lambda x: x.get('deleted_at', ''), reverse=True))

@app.route('/api/deleted/<deleted_id>/restore', methods=['POST'])
@admin_required
def restore_deleted_item(deleted_id):
    db = load_db()
    item = next((x for x in db.get('deleted_items', []) if x.get('id') == deleted_id), None)
    if not item:
        return jsonify({"error": "Deleted item not found"}), 404
    item_type = item.get('type')
    data = item.get('data') or {}
    if item_type == 'submission':
        if any(s.get('id') == data.get('id') for s in db.get('submissions', [])):
            return jsonify({"error": "Submission already exists"}), 409
        db.setdefault('submissions', []).append(data)
    elif item_type == 'school':
        if any(s.get('id') == data.get('id') for s in db.get('schools', [])):
            return jsonify({"error": "School already exists"}), 409
        db.setdefault('schools', []).append(data)
    elif item_type == 'order':
        db.setdefault('orders', []).append(data)
    else:
        return jsonify({"error": "This item type cannot be restored"}), 400
    db['deleted_items'] = [x for x in db.get('deleted_items', []) if x.get('id') != deleted_id]
    save_db(db)
    return jsonify({"ok": True, "restored": data})

@app.route('/api/deleted/<deleted_id>', methods=['DELETE'])
@admin_required
def purge_deleted_item(deleted_id):
    db = load_db()
    before = len(db.get('deleted_items', []))
    db['deleted_items'] = [x for x in db.get('deleted_items', []) if x.get('id') != deleted_id]
    save_db(db)
    return jsonify({"ok": len(db.get('deleted_items', [])) < before})

# ══════════════════════════════════════════════════════════════════════════════
#  CARD GENERATION ENGINE
# ══════════════════════════════════════════════════════════════════════════════

# Card dimensions in pixels at 300 DPI
CARD_DPI    = 300
MM_TO_PX    = CARD_DPI / 25.4   # 1mm = 11.81px at 300dpi

def mm_to_px(mm_val):
    return int(mm_val * MM_TO_PX)

def load_font(size=12, bold=False):
    """Try to load a system font, fall back to default."""
    font_names = [
        '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf' if bold else
        '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
        '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf' if bold else
        '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
        '/System/Library/Fonts/Helvetica.ttc',
        'C:/Windows/Fonts/arial.ttf',
    ]
    for fn in font_names:
        if os.path.exists(fn):
            try:
                return ImageFont.truetype(fn, size)
            except OSError:
                continue
    return ImageFont.load_default()

def hex_to_rgb(hex_color):
    h = hex_color.lstrip('#')
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))

def draw_text_fitted(draw, text, x, y, max_w, font, color=(255,255,255)):
    """Draw text, shrink font size if too wide."""
    draw.text((x, y), str(text), font=font, fill=color)

def generate_card_image(sub, school, style_cfg):
    """
    Generate a single ID card as a PIL Image.
    style_cfg keys:
      template_path, color1, color2, text_color,
      card_w_mm, card_h_mm, style,
      logo_text, fields
    """
    W = mm_to_px(style_cfg.get('card_w_mm', 85.6))
    H = mm_to_px(style_cfg.get('card_h_mm', 54))
    color1     = hex_to_rgb(style_cfg.get('color1', '#1a73e8'))
    color2     = hex_to_rgb(style_cfg.get('color2', '#ffffff'))
    text_color = hex_to_rgb(style_cfg.get('text_color', '#ffffff'))
    style      = style_cfg.get('style', 'classic')
    school_name = school.get('name', '') if school else ''

    # ── Base: use uploaded template image if exists ───────────────────────────
    tpl_path = style_cfg.get('template_path')
    if tpl_path and os.path.exists(tpl_path):
        card = Image.open(tpl_path).convert('RGBA').resize((W, H), Image.LANCZOS)
        draw = ImageDraw.Draw(card)
        # Overlay text fields from template field config
        fields_cfg = style_cfg.get('fields', {})
        field_map = {
            'name':       sub.get('name',''),
            'roll_no':    sub.get('roll_no',''),
            'class_dept': sub.get('class_dept',''),
            'dob':        sub.get('dob',''),
            'blood':      sub.get('blood',''),
            'phone':      sub.get('phone',''),
            'validity':   sub.get('validity',''),
            'father':     sub.get('father',''),
        }
        for field_key, cfg in fields_cfg.items():
            value = field_map.get(field_key, '')
            if not value:
                continue
            fx = mm_to_px(cfg.get('x', 10))
            fy = mm_to_px(cfg.get('y', 10))
            fs = int(cfg.get('size', 10) * MM_TO_PX / 4)
            fc = hex_to_rgb(cfg.get('color', '#000000'))
            bold = cfg.get('bold', False)
            font = load_font(fs, bold)
            draw.text((fx, fy), str(value), font=font, fill=fc)
        # Paste photo
        photo_cfg = fields_cfg.get('photo', {})
        if sub.get('photo_path') and os.path.exists(sub['photo_path']):
            px = mm_to_px(photo_cfg.get('x', 55))
            py = mm_to_px(photo_cfg.get('y', 8))
            pw = mm_to_px(photo_cfg.get('w', 20))
            ph = mm_to_px(photo_cfg.get('h', 25))
            photo = Image.open(sub['photo_path']).convert('RGBA').resize((pw, ph), Image.LANCZOS)
            card.paste(photo, (px, py), photo)
    else:
        # ── Built-in styles (no template uploaded) ────────────────────────────
        card = Image.new('RGBA', (W, H), (255,255,255,255))
        draw = ImageDraw.Draw(card)
        if style == 'modern':
            card = _draw_modern(card, draw, sub, school_name, W, H, color1, color2, text_color)
        elif style == 'corporate':
            card = _draw_corporate(card, draw, sub, school_name, W, H, color1, color2, text_color)
        elif style == 'minimal':
            card = _draw_minimal(card, draw, sub, school_name, W, H, color1, color2, text_color)
        else:
            card = _draw_classic(card, draw, sub, school_name, W, H, color1, color2, text_color)

    return card.convert('RGB')


def _draw_classic(card, draw, sub, school_name, W, H, color1, color2, text_color):
    # Header bar
    header_h = int(H * 0.30)
    draw.rectangle([0, 0, W, header_h], fill=color1)
    # School name
    font_school = load_font(int(H * 0.058), bold=True)
    font_small  = load_font(int(H * 0.042))
    font_name   = load_font(int(H * 0.075), bold=True)
    font_field  = load_font(int(H * 0.048))
    draw.text((int(W*0.04), int(header_h*0.18)), school_name, font=font_school, fill=text_color)
    draw.text((int(W*0.04), int(header_h*0.62)), "IDENTITY CARD", font=font_small, fill=(*text_color[:3], 180))
    # Body bg
    draw.rectangle([0, header_h, W, H], fill=color2 if color2 != (255,255,255) else (250,250,250))
    # Photo placeholder / actual
    photo_x, photo_y = int(W*0.62), header_h + int(H*0.05)
    photo_w, photo_h = int(W*0.32), int(H*0.50)
    _paste_photo(card, sub.get('photo_path'), photo_x, photo_y, photo_w, photo_h)
    draw.rectangle([photo_x, photo_y, photo_x+photo_w, photo_y+photo_h],
                   outline=color1, width=2)
    # Text fields
    tx, ty = int(W*0.04), header_h + int(H*0.05)
    body_color = (30,30,30)
    draw.text((tx, ty), sub.get('name',''), font=font_name, fill=color1)
    ty += int(H*0.11)
    for label, val in [("Roll No", sub.get('roll_no','')),
                       ("Class",   sub.get('class_dept','')),
                       ("DOB",     sub.get('dob','')),
                       ("Blood",   sub.get('blood',''))]:
        if val:
            draw.text((tx, ty), f"{label}: ", font=font_field, fill=(120,120,120))
            lw = draw.textlength(f"{label}: ", font=font_field)
            draw.text((tx + int(lw), ty), val, font=font_field, fill=body_color)
            ty += int(H * 0.095)
    # Footer bar
    footer_h = int(H * 0.12)
    draw.rectangle([0, H - footer_h, W, H], fill=color1)
    draw.text((int(W*0.04), H - footer_h + int(footer_h*0.2)),
              f"Valid: {sub.get('validity','')}",
              font=font_small, fill=(*text_color[:3], 200))
    return card


def _draw_modern(card, draw, sub, school_name, W, H, color1, color2, text_color):
    draw.rectangle([0, 0, W, H], fill=(18, 18, 20))
    # Gradient bar top
    bar_h = int(H * 0.38)
    for i in range(bar_h):
        alpha = int(255 * (1 - i / bar_h * 0.3))
        draw.line([0, i, W, i], fill=(*color1, alpha))
    font_school = load_font(int(H * 0.055), bold=True)
    font_name   = load_font(int(H * 0.08), bold=True)
    font_field  = load_font(int(H * 0.048))
    font_tiny   = load_font(int(H * 0.038))
    # Photo circle
    pw = int(H * 0.38); ph = int(H * 0.47)
    px, py = int(W * 0.62), int(H * 0.06)
    _paste_photo(card, sub.get('photo_path'), px, py, pw, ph, circle=True)
    # School
    draw.text((int(W*0.04), int(H*0.06)), school_name, font=font_school, fill=text_color)
    draw.text((int(W*0.04), int(H*0.17)), "IDENTITY CARD", font=font_tiny, fill=(*text_color[:3], 160))
    # Divider
    draw.line([0, bar_h, W, bar_h], fill=(*color1, 80), width=1)
    # Name
    draw.text((int(W*0.04), bar_h + int(H*0.04)), sub.get('name',''), font=font_name, fill=(255,255,255))
    ty = bar_h + int(H*0.16)
    for label, val in [("ID", sub.get('roll_no','')),
                       ("Dept", sub.get('class_dept','')),
                       ("Blood", sub.get('blood',''))]:
        if val:
            draw.text((int(W*0.04), ty), label, font=font_tiny, fill=(150,150,160))
            draw.text((int(W*0.18), ty), val, font=font_field, fill=(220,220,230))
            ty += int(H*0.1)
    # Footer
    draw.rectangle([0, H-int(H*0.10), W, H], fill=(*color1, 60))
    draw.text((int(W*0.04), H-int(H*0.085)),
              f"Valid: {sub.get('validity','')}  |  {school_name}",
              font=font_tiny, fill=(*text_color[:3],150))
    return card


def _draw_corporate(card, draw, sub, school_name, W, H, color1, color2, text_color):
    # Full gradient bg
    for i in range(H):
        r = int(color1[0] + (color2[0]-color1[0]) * i / H)
        g = int(color1[1] + (color2[1]-color1[1]) * i / H)
        b = int(color1[2] + (color2[2]-color1[2]) * i / H)
        draw.line([0, i, W, i], fill=(r,g,b))
    font_large  = load_font(int(H * 0.10), bold=True)
    font_school = load_font(int(H * 0.055), bold=True)
    font_field  = load_font(int(H * 0.048))
    font_tiny   = load_font(int(H * 0.038))
    # Left stripe
    draw.rectangle([0, 0, int(W*0.06), H], fill=(*text_color[:3], 30))
    # Photo
    pw = int(H*0.45); ph = int(H*0.56)
    px, py = int(W*0.63), int(H*0.08)
    _paste_photo(card, sub.get('photo_path'), px, py, pw, ph)
    draw.rectangle([px-2, py-2, px+pw+2, py+ph+2], outline=(255,255,255,120), width=2)
    # Text
    draw.text((int(W*0.10), int(H*0.08)), school_name, font=font_school, fill=text_color)
    draw.text((int(W*0.10), int(H*0.20)), "OFFICIAL ID", font=font_tiny, fill=(*text_color[:3],180))
    draw.line([int(W*0.10), int(H*0.33), int(W*0.55), int(H*0.33)], fill=(*text_color[:3],80), width=1)
    draw.text((int(W*0.10), int(H*0.37)), sub.get('name',''), font=font_large, fill=text_color)
    ty = int(H * 0.54)
    for val in [sub.get('class_dept',''), sub.get('roll_no','')]:
        if val:
            draw.text((int(W*0.10), ty), val, font=font_field, fill=(*text_color[:3],200))
            ty += int(H * 0.11)
    # Bottom strip
    draw.rectangle([0, H-int(H*0.12), W, H], fill=(0,0,0,50))
    if sub.get('blood'):
        draw.text((int(W*0.10), H-int(H*0.10)),
                  f"Blood: {sub['blood']}   Valid: {sub.get('validity','')}",
                  font=font_tiny, fill=(*text_color[:3],200))
    return card


def _draw_minimal(card, draw, sub, school_name, W, H, color1, color2, text_color):
    draw.rectangle([0, 0, W, H], fill=(255,255,255))
    # Top accent line
    draw.rectangle([0, 0, W, int(H*0.06)], fill=color1)
    font_school = load_font(int(H * 0.050), bold=True)
    font_name   = load_font(int(H * 0.080), bold=True)
    font_field  = load_font(int(H * 0.046))
    font_tiny   = load_font(int(H * 0.036))
    body_text   = (30, 30, 30)
    muted       = (120, 120, 130)
    # Photo
    pw = int(H*0.44); ph = int(H*0.56)
    px, py = int(W*0.64), int(H*0.10)
    _paste_photo(card, sub.get('photo_path'), px, py, pw, ph)
    draw.rectangle([px, py, px+pw, py+ph], outline=(*color1, 80), width=2)
    # School name
    draw.text((int(W*0.04), int(H*0.10)), school_name, font=font_school, fill=color1)
    draw.text((int(W*0.04), int(H*0.22)), sub.get('name',''), font=font_name, fill=body_text)
    ty = int(H*0.40)
    draw.line([int(W*0.04), ty, int(W*0.56), ty], fill=(220,220,230), width=1)
    ty += int(H*0.05)
    for label, val in [("Roll No.", sub.get('roll_no','')),
                       ("Class", sub.get('class_dept','')),
                       ("Blood", sub.get('blood',''))]:
        if val:
            draw.text((int(W*0.04), ty), label, font=font_tiny, fill=muted)
            draw.text((int(W*0.24), ty), val, font=font_field, fill=body_text)
            ty += int(H*0.10)
    draw.rectangle([0, H-int(H*0.09), W, H], fill=(*color1, 20))
    draw.text((int(W*0.04), H-int(H*0.075)),
              f"Valid: {sub.get('validity','')}",
              font=font_tiny, fill=muted)
    return card


def _paste_photo(card, photo_path, x, y, w, h, circle=False):
    """Paste a photo (or placeholder) onto the card."""
    if photo_path and os.path.exists(photo_path):
        try:
            photo = Image.open(photo_path).convert('RGBA').resize((w, h), Image.LANCZOS)
            if circle:
                mask = Image.new('L', (w, h), 0)
                md   = ImageDraw.Draw(mask)
                md.ellipse([0, 0, w, h], fill=255)
                photo.putalpha(mask)
            card.paste(photo, (x, y), photo)
            return
        except (OSError, ValueError) as e:
            logger.warning("Photo render failed for %s: %s", photo_path, e)
    # Placeholder
    draw_c = ImageDraw.Draw(card)
    draw_c.rectangle([x, y, x+w, y+h], fill=(60, 60, 70), outline=(100,100,110), width=1)
    font = load_font(max(8, int(h*0.25)))
    draw_c.text((x + w//2 - int(w*0.25), y + h//2 - int(h*0.15)), "👤", font=font, fill=(150,150,160))


def card_to_bytes(img, fmt='JPEG', dpi=300):
    buf = io.BytesIO()
    if fmt == 'JPEG':
        img.convert('RGB').save(buf, format='JPEG', quality=95, dpi=(dpi, dpi))
    else:
        img.save(buf, format='PNG', dpi=(dpi, dpi))
    buf.seek(0)
    return buf


# ── Single card preview ────────────────────────────────────────────────────────
@app.route('/api/generate/preview/<sub_id>', methods=['GET'])
@admin_required
def preview_card(sub_id):
    db    = load_db()
    sub   = next((s for s in db['submissions'] if s['id'] == sub_id), None)
    if not sub:
        return jsonify({"error": "Submission not found"}), 404
    school = next((s for s in db['schools'] if s['id'] == sub.get('school_id')), {})
    tpl    = next((t for t in db.get('templates',[]) if t.get('school_id') == sub.get('school_id')), {})
    style_cfg = {
        'template_path': tpl.get('file'),
        'color1':   tpl.get('color1') or school.get('color', '#1a73e8'),
        'color2':   tpl.get('color2', '#ffffff'),
        'text_color': '#ffffff',
        'card_w_mm': tpl.get('card_w_mm', 85.6),
        'card_h_mm': tpl.get('card_h_mm', 54),
        'style':    tpl.get('style') or request.args.get('style', 'classic'),
        'fields':   tpl.get('fields', {})
    }
    img = generate_card_image(sub, school, style_cfg)
    buf = card_to_bytes(img)
    return send_file(buf, mimetype='image/jpeg')


# ── Bulk generation: returns ZIP of JPEGs ─────────────────────────────────────
@app.route('/api/generate/bulk', methods=['POST'])
@admin_required
def bulk_generate():
    """
    Body: { school_id, style, format: "jpeg"|"pdf", sub_ids: [] (optional) }
    Returns: ZIP file with one image per card (or one PDF)
    """
    data      = request.json or {}
    school_id = data.get('school_id','')
    style     = data.get('style', 'classic')
    fmt       = data.get('format', 'jpeg').lower()
    sub_ids   = data.get('sub_ids', None)
    db        = load_db()

    subs = [s for s in db['submissions'] if s.get('school_id') == school_id]
    if sub_ids:
        subs = [s for s in subs if s['id'] in sub_ids]
    if not subs:
        return jsonify({"error": "No submissions found"}), 404

    school = next((s for s in db['schools'] if s['id'] == school_id), {})
    tpl    = next((t for t in db.get('templates',[]) if t.get('school_id') == school_id), {})
    style_cfg = {
        'template_path': tpl.get('file'),
        'color1':   tpl.get('color1') or school.get('color', '#1a73e8'),
        'color2':   tpl.get('color2', '#ffffff'),
        'text_color': '#ffffff',
        'card_w_mm': tpl.get('card_w_mm', 85.6),
        'card_h_mm': tpl.get('card_h_mm', 54),
        'style':    tpl.get('style') or style,
        'fields':   tpl.get('fields', {})
    }

    if fmt == 'pdf':
        # Build a PDF with one card per page
        buf = _generate_pdf(subs, school, style_cfg)
        # Mark all as generated
        for sub in subs:
            sub['status'] = 'generated'
        save_db(db)
        return send_file(buf, mimetype='application/pdf',
                         download_name=f"{school.get('name','cards')}_{datetime.now().strftime('%Y%m%d')}.pdf")
    else:
        # ZIP of JPEGs
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
            for sub in subs:
                img  = generate_card_image(sub, school, style_cfg)
                ibuf = card_to_bytes(img)
                fname = f"{sub.get('roll_no','unknown')}_{sub.get('name','').replace(' ','_')}.jpg"
                zf.writestr(fname, ibuf.read())
                sub['status'] = 'generated'
        save_db(db)
        zip_buf.seek(0)
        return send_file(zip_buf, mimetype='application/zip',
                         download_name=f"{school.get('name','cards')}_{datetime.now().strftime('%Y%m%d')}.zip")


def _generate_pdf(subs, school, style_cfg):
    """
    Generate a print-ready PDF.
    Layout: 2 cards per row, with crop marks.
    """
    buf = io.BytesIO()
    c   = rl_canvas.Canvas(buf, pagesize=A4)
    page_w, page_h = A4
    card_w = style_cfg.get('card_w_mm', 85.6) * mm
    card_h = style_cfg.get('card_h_mm', 54)   * mm
    margin = 10 * mm
    gap    = 5  * mm
    cols   = int((page_w - 2*margin + gap) / (card_w + gap))
    rows_per_page = int((page_h - 2*margin + gap) / (card_h + gap))
    cards_per_page = cols * rows_per_page

    for idx, sub in enumerate(subs):
        page_idx = idx // cards_per_page
        pos_in_page = idx % cards_per_page
        col = pos_in_page % cols
        row = pos_in_page // cols

        if pos_in_page == 0 and idx > 0:
            c.showPage()

        x = margin + col * (card_w + gap)
        y = page_h - margin - (row + 1) * card_h - row * gap

        # Generate card image, convert to temp file for ReportLab
        img  = generate_card_image(sub, school, style_cfg)
        ibuf = card_to_bytes(img)
        tmp_path = os.path.join(GENERATED_DIR, f"tmp_{sub['id']}.jpg")
        with open(tmp_path, 'wb') as f:
            f.write(ibuf.read())

        c.drawImage(tmp_path, x, y, width=card_w, height=card_h)

        # Crop marks (optional, helpful for cutting)
        c.setStrokeColorRGB(0.7, 0.7, 0.7)
        c.setLineWidth(0.3)
        mark = 3 * mm
        # TL
        c.line(x - mark, y + card_h, x, y + card_h)
        c.line(x, y + card_h + mark, x, y + card_h)
        # TR
        c.line(x + card_w, y + card_h, x + card_w + mark, y + card_h)
        c.line(x + card_w, y + card_h + mark, x + card_w, y + card_h)
        # BL
        c.line(x - mark, y, x, y)
        c.line(x, y - mark, x, y)
        # BR
        c.line(x + card_w, y, x + card_w + mark, y)
        c.line(x + card_w, y - mark, x + card_w, y)

    c.save()
    buf.seek(0)
    # Cleanup temp files
    for sub in subs:
        p = os.path.join(GENERATED_DIR, f"tmp_{sub['id']}.jpg")
        if os.path.exists(p):
            os.remove(p)
    return buf


# ── PDF with printed sheet (multiple cards per A4) ────────────────────────────
@app.route('/api/generate/sheet', methods=['POST'])
@admin_required
def generate_sheet():
    """Same as bulk PDF but returns single A4 sheet layout."""
    return bulk_generate()


# ══════════════════════════════════════════════════════════════════════════════
#  EXPORT / ORDERS
# ══════════════════════════════════════════════════════════════════════════════
@app.route('/api/export/csv', methods=['GET'])
@admin_required
def export_csv():
    """
    Dynamic CSV — only includes columns that actually have data.
    Standard fields come first, then any custom extra_fields from the form builder.
    """
    db = load_db()
    school_id = request.args.get('school_id','')
    subs = db.get('submissions', [])
    if school_id:
        subs = [s for s in subs if s.get('school_id') == school_id]

    if not subs:
        return send_file(io.BytesIO(b'No data'), mimetype='text/csv', download_name='submissions.csv')

    # Standard fields — only include if ANY submission has a non-empty value
    standard_fields = [
        ('Name',        'name'),
        ('Roll / ID No','roll_no'),
        ('Class/Dept',  'class_dept'),
        ('Date of Birth','dob'),
        ('Blood Group', 'blood'),
        ('Phone',       'phone'),
        ('Father/Guardian','father'),
        ('Address',     'address'),
        ('Email',       'email'),
        ('Valid Until', 'validity'),
    ]
    # Filter out roll_no if it's always the same as name (no real ID field)
    active_standard = []
    for label, key in standard_fields:
        vals = [s.get(key,'') for s in subs]
        if key == 'roll_no':
            # Only include if there's a roll_no that is genuinely different from the name
            has_real_id = any(v and v != s.get('name','') for v, s in zip(vals, subs))
            if not has_real_id:
                continue
        if any(v for v in vals):
            active_standard.append((label, key))

    # Extra dynamic fields — collect all unique keys across all submissions
    extra_keys = []
    seen = set()
    for s in subs:
        for k in (s.get('extra_fields') or {}).keys():
            if k not in seen:
                seen.add(k)
                extra_keys.append(k)

    # Build headers
    headers = [label for label, _ in active_standard] + extra_keys + ['Status', 'Submitted']

    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(headers)
    for s in subs:
        row = [s.get(key, '') for _, key in active_standard]
        row += [(s.get('extra_fields') or {}).get(k, '') for k in extra_keys]
        row += [s.get('status',''), s.get('submitted_at','')]
        w.writerow(row)

    buf.seek(0)
    sc = next((x for x in db['schools'] if x['id'] == school_id), {})
    fname = f"{sc.get('name','submissions').replace(' ','_')}_data.csv"
    return send_file(
        io.BytesIO(buf.getvalue().encode()),
        mimetype='text/csv',
        download_name=fname
    )

@app.route('/api/orders', methods=['GET'])
@admin_required
def get_orders():
    db = load_db()
    return jsonify(db.get('orders', []))

@app.route('/api/orders', methods=['POST'])
@admin_required
def add_order():
    db = load_db()
    data = request.json or {}
    school = next((s for s in db['schools'] if s['id'] == data.get('school_id')), {})
    qty = parse_int(data.get('qty'), 0, 0, 1000000)
    price_per = parse_float(data.get('price_per'), 25, 0, 100000)
    order = {
        "id": gen_id("ord_"),
        "school_id":    clean_text(data.get('school_id',''), 60),
        "client_name":  clean_text(school.get('name', data.get('client_name','')), 160),
        "qty":          qty,
        "price_per":    price_per,
        "total":        qty * price_per,
        "status":       clean_text(data.get('status','pending'), 40),
        "notes":        clean_text(data.get('notes',''), 1000),
        "date":         datetime.now().isoformat()
    }
    db.setdefault('orders',[]).append(order)
    save_db(db)
    return jsonify(order), 201

@app.route('/api/orders/<order_id>', methods=['PATCH'])
@admin_required
def update_order(order_id):
    db = load_db()
    order = next((o for o in db.get('orders',[]) if o['id'] == order_id), None)
    if not order:
        return jsonify({"error": "Not found"}), 404
    data = request.json or {}
    for k in ['status','notes']:
        if k in data:
            order[k] = clean_text(data[k], 1000 if k == 'notes' else 40)
    save_db(db)
    return jsonify(order)

@app.route('/api/orders/<order_id>', methods=['DELETE'])
@admin_required
def delete_order(order_id):
    db = load_db()
    order = next((o for o in db.get('orders', []) if o.get('id') == order_id), None)
    if order:
        db.setdefault('deleted_items', []).append(deleted_record('order', order))
    db['orders'] = [o for o in db.get('orders',[]) if o['id'] != order_id]
    save_db(db)
    return jsonify({"ok": True})

@app.route('/api/stats', methods=['GET'])
@admin_required
def get_stats():
    db = load_db()
    subs = db.get('submissions', [])
    orders = db.get('orders', [])
    schools = db.get('schools', [])
    by_school = []
    for school in schools:
        school_subs = [s for s in subs if s.get('school_id') == school.get('id')]
        by_school.append({
            "id": school.get('id'),
            "name": school.get('name'),
            "color": school.get('color', '#1a73e8'),
            "submissions": len(school_subs),
            "pending": sum(1 for s in school_subs if s.get('status') == 'pending'),
            "with_photo": sum(1 for s in school_subs if s.get('photo_path'))
        })
    by_school.sort(key=lambda s: s["submissions"], reverse=True)
    return jsonify({
        "schools":     len(schools),
        "submissions": len(subs),
        "pending":     sum(1 for s in subs if s.get('status') == 'pending'),
        "generated":   sum(1 for s in subs if s.get('status') == 'generated'),
        "printed":     sum(1 for s in subs if s.get('status') == 'printed'),
        "with_photo":  sum(1 for s in subs if s.get('photo_path')),
        "missing_photo": sum(1 for s in subs if not s.get('photo_path')),
        "revenue":     sum(o.get('total',0) for o in orders if o.get('status') == 'paid'),
        "templates":   len(db.get('templates',[])),
        "top_schools": by_school[:5]
    })

@app.route('/api/share-links', methods=['GET'])
@admin_required
def get_share_links():
    db = load_db()
    base_url = request.args.get('base_url', request.host_url.rstrip('/'))
    links = []
    for school in db.get('schools', []):
        sid = school.get('id')
        count = sum(1 for sub in db.get('submissions', []) if sub.get('school_id') == sid)
        links.append({
            "school_id": sid,
            "name": school.get('name', ''),
            "type": school.get('type', 'School'),
            "color": school.get('color', '#1a73e8'),
            "url": f"{base_url}/?school={sid}",
            "submission_count": count,
            "schema_fields": len(school.get('form_schema', []))
        })
    return jsonify(links)

@app.route('/api/settings', methods=['GET'])
@admin_required
def get_settings():
    return jsonify(load_db().get('settings', {}))

@app.route('/api/settings', methods=['PUT'])
@admin_required
def save_settings():
    db = load_db()
    data = request.json or {}
    settings = db.setdefault('settings', {})
    for key in ['biz_name', 'owner', 'phone', 'email']:
        if key in data:
            settings[key] = clean_text(data[key], 200)
    if 'price_per_card' in data:
        settings['price_per_card'] = parse_float(data.get('price_per_card'), settings.get('price_per_card', 25), 0, 100000)
    save_db(db)
    return jsonify(db['settings'])

@app.route('/api/backups', methods=['GET'])
@admin_required
def list_backups():
    files = []
    for name in sorted(os.listdir(BACKUPS_DIR), reverse=True):
        if not name.endswith('.json'):
            continue
        path = os.path.join(BACKUPS_DIR, name)
        files.append({"name": name, "size": os.path.getsize(path), "created_at": datetime.fromtimestamp(os.path.getmtime(path)).isoformat()})
    return jsonify(files)

@app.route('/api/backups', methods=['POST'])
@admin_required
def make_backup():
    name, _path = create_backup('manual')
    return jsonify({"ok": True, "name": name}), 201

@app.route('/api/backups/<name>', methods=['GET'])
@admin_required
def download_backup(name):
    safe = secure_filename(name)
    path = os.path.join(BACKUPS_DIR, safe)
    if not safe.endswith('.json') or not os.path.exists(path):
        return jsonify({"error": "Backup not found"}), 404
    return send_from_directory(BACKUPS_DIR, safe, as_attachment=True)

@app.route('/api/backups/restore', methods=['POST'])
@admin_required
def restore_backup():
    create_backup('before_restore')
    backup_name = clean_text((request.json or {}).get('name') if request.is_json else '', 120)
    uploaded = request.files.get('file')
    try:
        if uploaded and uploaded.filename:
            validate_upload(uploaded, {'.json'}, set(), MAX_DOC_BYTES)
            db = ensure_db_shape(json.load(uploaded.stream))
        else:
            safe = secure_filename(backup_name)
            path = os.path.join(BACKUPS_DIR, safe)
            if not safe.endswith('.json') or not os.path.exists(path):
                return jsonify({"error": "Backup not found"}), 404
            with open(path, 'r', encoding='utf-8') as f:
                db = ensure_db_shape(json.load(f))
    except (ValueError, json.JSONDecodeError, OSError) as e:
        return jsonify({"error": f"Could not restore backup: {e}"}), 400
    save_db(db)
    return jsonify({"ok": True})


# ══════════════════════════════════════════════════════════════════════════════
#  PHOTO INJECTOR ENGINE
#  Tariq's core workflow: CorelDraw PDF (text filled, empty photo boxes)
#  + student photos from DB → final print-ready PDF with photos injected
# ══════════════════════════════════════════════════════════════════════════════

def detect_cards_on_sheet(sheet_img):
    """
    Auto-detect individual ID cards on a printed sheet.
    Finds the repeating card grid by looking for crop marks or
    regular rectangular boundaries.
    Returns: list of (x, y, w, h) tuples for each card in pixels.
    """
    W, H = sheet_img.size
    gray = sheet_img.convert('L')
    import numpy as np

    arr = np.array(gray)

    # Strategy 1: Look for crop marks — thin lines at regular intervals
    # near the edges of the image (crop marks are usually within 8px of card corners)
    # Strategy 2: Find large white/light rectangular regions separated by dark borders

    # We use edge detection: find rows/cols that are mostly dark (card borders)
    row_mean = arr.mean(axis=1)   # mean brightness per row
    col_mean = arr.mean(axis=0)   # mean brightness per col

    # Find "dark" dividing lines between cards (brightness < 180)
    dark_rows = np.where(row_mean < 160)[0]
    dark_cols = np.where(col_mean < 160)[0]

    # Cluster consecutive dark rows/cols into single dividers
    def cluster(indices, gap=10):
        if len(indices) == 0:
            return []
        clusters = []
        start = indices[0]
        prev  = indices[0]
        for i in indices[1:]:
            if i - prev > gap:
                clusters.append((start + prev) // 2)
                start = i
            prev = i
        clusters.append((start + prev) // 2)
        return clusters

    h_dividers = [0] + cluster(dark_rows) + [H]
    v_dividers = [0] + cluster(dark_cols) + [W]

    # Build card bounding boxes from the grid formed by dividers
    cards = []
    min_card_w = W * 0.10  # cards must be at least 10% of sheet width
    min_card_h = H * 0.08

    for i in range(len(h_dividers) - 1):
        for j in range(len(v_dividers) - 1):
            y1, y2 = h_dividers[i], h_dividers[i+1]
            x1, x2 = v_dividers[j], v_dividers[j+1]
            cw, ch = x2 - x1, y2 - y1
            if cw >= min_card_w and ch >= min_card_h:
                # Add small inset to skip border pixels
                pad = 4
                cards.append((int(x1+pad), int(y1+pad), int(cw-pad*2), int(ch-pad*2)))

    # If detection failed, fall back to uniform grid estimation
    if len(cards) < 1:
        cards = _fallback_grid(W, H)

    return cards


def _fallback_grid(W, H, card_w_mm=85.6, card_h_mm=54, sheet_w_mm=210, sheet_h_mm=297):
    """Fallback: assume standard A4 with standard ID cards, 10mm margin."""
    scale = W / (sheet_w_mm * 3.7795)  # px per mm at screen res
    cw = int(card_w_mm * scale * 3.7795)
    ch = int(card_h_mm * scale * 3.7795)
    margin = int(10 * scale * 3.7795)
    gap    = int(3  * scale * 3.7795)
    cols = max(1, (W - margin*2 + gap) // (cw + gap))
    rows = max(1, (H - margin*2 + gap) // (ch + gap))
    cards = []
    for r in range(rows):
        for c in range(cols):
            x = margin + c * (cw + gap)
            y = margin + r * (ch + gap)
            if x + cw <= W and y + ch <= H:
                cards.append((x, y, cw, ch))
    return cards


def detect_photo_box(card_img):
    """
    Find the empty photo placeholder inside a single card image.
    Looks for: a light-colored (white/near-white) rectangle
    surrounded by darker design elements — that's the photo box.
    Returns: (x, y, w, h) relative to card, or None.
    """
    W, H = card_img.size
    gray = card_img.convert('L')

    import numpy as np
    arr = np.array(gray)

    # Find the brightest rectangular region (empty photo box is white/light)
    best = None
    best_score = -1

    # Scan candidate boxes using a sliding window approach
    # Check boxes that are roughly photo-sized: 25-50% of card width, 40-70% of card height
    min_w = int(W * 0.18)
    max_w = int(W * 0.55)
    min_h = int(H * 0.35)
    max_h = int(H * 0.85)

    step = max(4, W // 30)

    for bx in range(2, W - min_w, step):
        for by in range(2, H - min_h, step):
            for bw in range(min_w, min(max_w, W - bx), step*2):
                for bh in range(min_h, min(max_h, H - by), step*2):
                    region = arr[by:by+bh, bx:bx+bw]
                    brightness = region.mean()
                    # Also check that the area AROUND this box is darker
                    border_brightness = _border_brightness(arr, bx, by, bw, bh, W, H)
                    contrast = brightness - border_brightness
                    score = brightness * 0.4 + contrast * 0.6
                    if score > best_score:
                        best_score = score
                        best = (bx, by, bw, bh)

    # Sanity check: minimum brightness threshold
    if best and best_score > 50:
        return best

    # Last resort: assume photo box is top-right or top-left (common layouts)
    box_w = int(W * 0.30)
    box_h = int(H * 0.55)
    # Try top-right
    return (W - box_w - int(W*0.04), int(H*0.08), box_w, box_h)


def _border_brightness(arr, bx, by, bw, bh, W, H, pad=8):
    """Average brightness of the border area around a rectangle."""
    import numpy as np
    regions = []
    if by - pad >= 0:
        regions.append(arr[max(0,by-pad):by, bx:bx+bw])
    if by + bh + pad <= H:
        regions.append(arr[by+bh:min(H,by+bh+pad), bx:bx+bw])
    if bx - pad >= 0:
        regions.append(arr[by:by+bh, max(0,bx-pad):bx])
    if bx + bw + pad <= W:
        regions.append(arr[by:by+bh, bx+bw:min(W,bx+bw+pad)])
    if not regions:
        return 128
    return float(np.concatenate([r.flatten() for r in regions]).mean())


def extract_id_from_card(card_img, db):
    """
    Try to find a student's roll number by matching card image visually
    or by OCR-like approach. Since we don't have OCR, we return None
    and let the caller match by position (order on sheet = order in DB).
    """
    return None  # position-based matching is used instead


def inject_photos_into_sheet(sheet_img, card_boxes, photo_box_rel, photo_map, card_order):
    """
    Core injection function.
    sheet_img:     PIL Image of the full CorelDraw sheet
    card_boxes:    list of (x,y,w,h) for each card on the sheet
    photo_box_rel: (rx,ry,rw,rh) — photo box position RELATIVE to card (0..1 floats)
    photo_map:     dict of index→photo_path (or roll_no→photo_path)
    card_order:    list of roll_nos or indices matching card_boxes order
    Returns: PIL Image with photos injected
    """
    result = sheet_img.copy().convert('RGBA')

    for idx, (cx, cy, cw, ch) in enumerate(card_boxes):
        # Find photo for this card
        photo_path = None
        if idx < len(card_order):
            key = card_order[idx]
            photo_path = photo_map.get(str(key)) or photo_map.get(key)

        if not photo_path or not os.path.exists(photo_path):
            continue

        # Calculate absolute photo box position on sheet
        rx, ry, rw, rh = photo_box_rel
        px = cx + int(rx * cw)
        py = cy + int(ry * ch)
        pw = int(rw * cw)
        ph = int(rh * ch)

        # Load and resize photo
        try:
            photo = Image.open(photo_path).convert('RGBA')
            # Smart crop: crop to same aspect ratio first, then resize
            photo = _smart_crop(photo, pw, ph)
            photo = photo.resize((pw, ph), Image.LANCZOS)

            # Paste photo onto sheet
            result.paste(photo, (px, py), photo)
        except Exception as e:
            print(f"Photo inject error for card {idx}: {e}")
            continue

    return result.convert('RGB')


def _smart_crop(img, target_w, target_h):
    """Crop image to target aspect ratio, centered."""
    iw, ih = img.size
    target_ratio = target_w / target_h
    current_ratio = iw / ih

    if current_ratio > target_ratio:
        # Too wide — crop sides
        new_w = int(ih * target_ratio)
        left = (iw - new_w) // 2
        img = img.crop((left, 0, left + new_w, ih))
    else:
        # Too tall — crop top/bottom (keep top — passport photos are top-heavy)
        new_h = int(iw / target_ratio)
        img = img.crop((0, 0, iw, new_h))
    return img


IMAGE_EXTS = {'.jpg', '.jpeg', '.png', '.webp', '.bmp', '.tif', '.tiff'}
ID_FIELD_HINTS = (
    'unique', 'uid', 'id no', 'id_no', 'roll', 'roll no', 'roll_no',
    'admission', 'admission no', 'reg', 'register', 'registration',
    'student id', 'employee id', 'emp id', 'person id', 'code', 'sr no'
)
NAME_FIELD_HINTS = (
    'name', 'student name', 'full name', 'person name', 'employee name',
    'first name', 'last name', 'surname'
)


def match_key(value):
    """Normalize names/IDs so Excel rows and photo filenames match reliably."""
    value = '' if value is None else str(value)
    value = os.path.splitext(value.strip().lower())[0]
    value = re.sub(r'[_\-]+', ' ', value)
    value = re.sub(r'[^a-z0-9]+', '', value)
    return value


def split_filename_tokens(filename):
    base = os.path.splitext(os.path.basename(filename))[0].lower()
    parts = re.split(r'[\s_\-().\[\]]+', base)
    return [match_key(p) for p in parts if match_key(p)]


def label_has_hint(label, hints):
    label = f" {str(label).strip().lower().replace('_', ' ')} "
    for hint in hints:
        h = f" {hint.strip().lower().replace('_', ' ')} "
        if h in label:
            return True
    return False


def best_row_name(row):
    name_values = []
    for key, value in row.items():
        if value in (None, ''):
            continue
        if label_has_hint(key, NAME_FIELD_HINTS):
            name_values.append(str(value).strip())
    if name_values:
        return ' '.join(name_values)
    return next((str(v).strip() for k, v in row.items() if v and label_has_hint(k, ('name',))), '')


def row_aliases(row):
    aliases = set()
    name_parts = []
    for key, value in row.items():
        if value in (None, ''):
            continue
        if label_has_hint(key, ID_FIELD_HINTS) or str(key).strip().lower() in {'id', 'uid'}:
            mk = match_key(value)
            if mk:
                aliases.add(mk)
        if label_has_hint(key, NAME_FIELD_HINTS):
            name_parts.append(str(value).strip())
            mk = match_key(value)
            if mk:
                aliases.add(mk)
    if name_parts:
        full_name = match_key(' '.join(name_parts))
        if full_name:
            aliases.add(full_name)
    if not aliases:
        for value in row.values():
            mk = match_key(value)
            if mk:
                aliases.add(mk)
    return aliases


def choose_best_photo(aliases, photo_tokens):
    """
    Pick the safest matching photo for a person row.
    Exact normalized ID/name matches win. Short loose matches are rejected to
    avoid accidentally matching "1" to many filenames.
    """
    best = None
    best_score = 0.0
    best_reason = ''
    aliases = {a for a in aliases if a}
    for alias in aliases:
        for base_key, tokens, path, original in photo_tokens:
            if not base_key:
                continue
            score = 0.0
            reason = ''
            if alias == base_key:
                score, reason = 1.0, 'exact filename'
            elif len(alias) >= 4 and alias in tokens:
                score, reason = 0.96, 'filename token'
            elif len(alias) >= 5 and (alias in base_key or base_key in alias):
                overlap = min(len(alias), len(base_key)) / max(len(alias), len(base_key))
                score, reason = 0.88 + (0.08 * overlap), 'contains'
            elif len(alias) >= 5:
                ratio = difflib.SequenceMatcher(None, alias, base_key).ratio()
                if ratio >= 0.86:
                    score, reason = ratio, 'fuzzy'
            if score > best_score:
                best = (path, original)
                best_score = score
                best_reason = reason
    if not best:
        return None, 0.0, ''
    return best, best_score, best_reason


def submission_aliases(sub):
    aliases = set()
    for key in ['unique_id', 'roll_no', 'name', 'phone', 'email']:
        mk = match_key(sub.get(key, ''))
        if mk:
            aliases.add(mk)
    for value in (sub.get('extra_fields') or {}).values():
        mk = match_key(value)
        if mk:
            aliases.add(mk)
    return aliases


def extract_card_texts_from_pdf(pdf_bytes, page_num, dpi, card_boxes):
    """Return normalized text found inside each detected card box."""
    if not PYMUPDF_OK:
        return ['' for _ in card_boxes]
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        page = doc[page_num]
        scale = dpi / 72
        words = page.get_text("words") or []
        card_texts = []
        for cx, cy, cw, ch in card_boxes:
            parts = []
            for x0, y0, x1, y1, word, *_rest in words:
                wx = ((x0 + x1) / 2) * scale
                wy = ((y0 + y1) / 2) * scale
                if cx <= wx <= cx + cw and cy <= wy <= cy + ch:
                    parts.append(str(word))
            card_texts.append(' '.join(parts))
        return card_texts
    finally:
        doc.close()


def auto_order_from_card_text(card_texts, aliases_by_key, fallback_order):
    """
    Match each card to the person whose alias appears in that card's printed text.
    Falls back to sheet order for low-confidence or image-only sheets.
    """
    resolved = []
    used = set()
    hits = 0
    details = []

    for idx, text in enumerate(card_texts):
        normalized_text = match_key(text)
        best_key = None
        best_score = 0
        best_alias = ''

        if normalized_text:
            for key, aliases in aliases_by_key.items():
                if key in used:
                    continue
                for alias in aliases:
                    if len(alias) < 3:
                        continue
                    score = 0
                    if alias in normalized_text:
                        score = 100 + len(alias)
                    elif len(alias) >= 6:
                        ratio = difflib.SequenceMatcher(None, alias, normalized_text).ratio()
                        if ratio >= 0.72:
                            score = int(ratio * 80)
                    if score > best_score:
                        best_key, best_score, best_alias = key, score, alias

        if best_key and best_score >= 80:
            resolved.append(best_key)
            used.add(best_key)
            hits += 1
            details.append({"card": idx + 1, "matched": True, "key": best_key, "alias": best_alias})
        else:
            fallback = fallback_order[idx] if idx < len(fallback_order) else ''
            resolved.append(fallback)
            if fallback:
                used.add(fallback)
            details.append({"card": idx + 1, "matched": False, "key": fallback, "alias": ""})

    return resolved, {"cards": len(card_texts), "text_matched": hits, "details": details[:80]}


def parse_external_rows(file_storage):
    if not file_storage:
        return []
    if file_size(file_storage) > MAX_DOC_BYTES:
        raise RuntimeError("Data file is too large")
    raw = file_storage.read()
    name = file_storage.filename or ''
    ext = os.path.splitext(name)[1].lower()
    rows = []

    if ext in {'.xlsx', '.xlsm', '.xltx', '.xltm'}:
        if not OPENPYXL_OK:
            raise RuntimeError("Excel import requires openpyxl")
        wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
        ws = wb.active
        values = list(ws.iter_rows(values_only=True))
        if not values:
            return []
        headers = [clean_text(h or f"Column_{i+1}", 120) for i, h in enumerate(values[0])]
        for vals in values[1:]:
            if not vals or not any(v not in (None, '') for v in vals):
                continue
            rows.append({headers[i]: vals[i] if i < len(vals) else '' for i in range(len(headers))})
        return rows

    if ext == '.csv':
        text = raw.decode('utf-8-sig', errors='replace')
        return [dict(r) for r in csv.DictReader(io.StringIO(text)) if any((v or '').strip() for v in r.values())]

    raise RuntimeError("Upload .xlsx or .csv data")


def collect_external_photos(request_files, temp_dir):
    photos = []

    zip_file = request_files.get('photos_zip')
    if zip_file and zip_file.filename:
        raw = zip_file.read()
        validate_zip_bytes(raw)
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                ext = os.path.splitext(info.filename)[1].lower()
                if ext not in IMAGE_EXTS:
                    continue
                if info.file_size > MAX_IMAGE_BYTES:
                    continue
                safe_name = secure_filename(os.path.basename(info.filename))
                if not safe_name:
                    continue
                out_path = unique_temp_path(temp_dir, safe_name)
                with zf.open(info) as src, open(out_path, 'wb') as dst:
                    dst.write(src.read())
                photos.append((info.filename, out_path))

    for fs in request_files.getlist('photos'):
        if not fs or not fs.filename:
            continue
        ext = os.path.splitext(fs.filename)[1].lower()
        if ext not in IMAGE_EXTS:
            continue
        try:
            validate_upload(fs, IMAGE_EXTS, IMAGE_MIMES, MAX_IMAGE_BYTES)
        except ValueError:
            continue
        safe_name = secure_filename(os.path.basename(fs.filename))
        if not safe_name:
            continue
        out_path = unique_temp_path(temp_dir, safe_name)
        fs.save(out_path)
        photos.append((fs.filename, out_path))

    return photos


def unique_temp_path(folder, filename):
    stem, ext = os.path.splitext(filename)
    path = os.path.join(folder, filename)
    if not os.path.exists(path):
        return path
    for i in range(2, 1000):
        candidate = os.path.join(folder, f"{stem}_{i}{ext}")
        if not os.path.exists(candidate):
            return candidate
    return os.path.join(folder, f"{stem}_{gen_id()}{ext}")


def build_external_injection_source(data_file, request_files):
    rows = parse_external_rows(data_file)
    if not rows:
        raise RuntimeError("No people found in the uploaded data sheet")

    temp_dir = tempfile.mkdtemp(prefix='screenplant_inject_')
    photos = collect_external_photos(request_files, temp_dir)
    if not photos:
        raise RuntimeError("Upload a photos ZIP or select a photo folder")

    photo_exact = {}
    photo_tokens = []
    for original, path in photos:
        base_key = match_key(os.path.basename(original))
        if base_key:
            photo_exact[base_key] = path
        tokens = split_filename_tokens(original)
        for token in tokens:
            photo_exact.setdefault(token, path)
        photo_tokens.append((base_key, tokens, path, original))

    photo_map = {}
    card_order = []
    aliases_by_order = {}
    matched = 0
    fuzzy = 0
    missing = []
    match_details = []

    all_photo_keys = [k for k in photo_exact.keys() if k]
    for idx, row in enumerate(rows):
        aliases = row_aliases(row)
        order_key = f"row_{idx}"
        card_order.append(order_key)
        aliases_by_order[order_key] = aliases
        photo_path = None

        for alias in aliases:
            if alias in photo_exact:
                photo_path = photo_exact[alias]
                break

        if not photo_path:
            for alias in aliases:
                for base_key, tokens, path, _original in photo_tokens:
                    if alias and (alias in base_key or base_key in alias or alias in tokens):
                        photo_path = path
                        break
                if photo_path:
                    break

        if not photo_path and all_photo_keys:
            best = None
            best_score = 0.0
            for alias in aliases:
                close = difflib.get_close_matches(alias, all_photo_keys, n=1, cutoff=0.86)
                if close:
                    score = difflib.SequenceMatcher(None, alias, close[0]).ratio()
                    if score > best_score:
                        best = close[0]
                        best_score = score
            if best:
                photo_path = photo_exact[best]
                fuzzy += 1

        if photo_path:
            photo_map[order_key] = photo_path
            matched += 1
            match_details.append({
                "row": idx + 2,
                "name": best_row_name(row) or order_key,
                "matched": True,
                "photo": os.path.basename(photo_path),
                "aliases": sorted(list(aliases))[:8]
            })
        else:
            name = best_row_name(row)
            missing.append(name or f"Row {idx + 2}")
            match_details.append({
                "row": idx + 2,
                "name": name or f"Row {idx + 2}",
                "matched": False,
                "photo": "",
                "aliases": sorted(list(aliases))[:8]
            })

    return {
        "rows": rows,
        "photo_map": photo_map,
        "card_order": card_order,
        "aliases_by_order": aliases_by_order,
        "temp_dir": temp_dir,
        "report": {
            "rows": len(rows),
            "photos": len(photos),
            "matched": matched,
            "fuzzy": fuzzy,
            "missing": missing[:30],
            "details": match_details[:80]
        }
    }


@app.route('/api/injector/match-preview', methods=['POST'])
@admin_required
def injector_match_preview():
    try:
        source = build_external_injection_source(request.files.get('data_file'), request.files)
        report = source["report"]
        temp_dir = source.get("temp_dir")
        if temp_dir and os.path.isdir(temp_dir):
            shutil.rmtree(temp_dir, ignore_errors=True)
        return jsonify({"ok": True, "report": report})
    except Exception as e:
        return jsonify({"error": str(e)}), 400


def pdf_page_to_image(pdf_bytes, page_num=0, dpi=200):
    """Convert a PDF page to PIL Image using PyMuPDF."""
    if not PYMUPDF_OK:
        raise RuntimeError("PyMuPDF (fitz) not installed. Run: pip install pymupdf")
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    page = doc[page_num]
    mat = fitz.Matrix(dpi/72, dpi/72)
    pix = page.get_pixmap(matrix=mat, alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    return img, len(doc)


def images_to_pdf(images, output_path=None):
    """Convert list of PIL Images to a single PDF."""
    buf = io.BytesIO()
    if len(images) == 1:
        images[0].convert('RGB').save(buf, format='PDF', resolution=200)
    else:
        images[0].convert('RGB').save(
            buf, format='PDF', save_all=True,
            append_images=[i.convert('RGB') for i in images[1:]],
            resolution=200
        )
    buf.seek(0)
    return buf


# ── API: Analyse uploaded sheet (detect cards + photo box) ────────────────────
@app.route('/api/injector/analyse', methods=['POST'])
@admin_required
def injector_analyse():
    """
    Upload one sheet image (PNG/JPG) or PDF page.
    Returns detected card grid and photo box position.
    """
    file = request.files.get('file')
    if not file:
        return jsonify({"error": "No file uploaded"}), 400

    try:
        validate_upload(file, DOC_EXTS, DOC_MIMES, MAX_DOC_BYTES)
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    raw = file.read()
    ext = os.path.splitext(file.filename)[1].lower()

    try:
        if ext == '.pdf':
            if not PYMUPDF_OK:
                return jsonify({"error": "PDF support requires: pip install pymupdf"}), 400
            sheet_img, total_pages = pdf_page_to_image(raw, page_num=0)
        else:
            sheet_img = Image.open(io.BytesIO(raw)).convert('RGB')
            total_pages = 1

        W, H = sheet_img.size

        card_boxes = detect_cards_on_sheet(sheet_img)
        num_cards = len(card_boxes)

        # Detect photo box from first card
        photo_box_abs = None
        photo_box_rel = None
        if card_boxes:
            cx, cy, cw, ch = card_boxes[0]
            card_crop = sheet_img.crop((cx, cy, cx+cw, cy+ch))
            pb = detect_photo_box(card_crop)
            if pb:
                bx, by, bw, bh = pb
                photo_box_abs = {"x": bx, "y": by, "w": bw, "h": bh}
                photo_box_rel = {
                    "x": round(bx/cw, 4), "y": round(by/ch, 4),
                    "w": round(bw/cw, 4), "h": round(bh/ch, 4)
                }

        # Save sheet temporarily for preview
        preview_id = gen_id("prev_")
        prev_path = os.path.join(UPLOADS_DIR, preview_id + '.jpg')

        # Draw detected boxes on a preview copy
        preview = sheet_img.copy()
        draw = ImageDraw.Draw(preview)
        for i, (cx, cy, cw, ch) in enumerate(card_boxes):
            draw.rectangle([cx, cy, cx+cw, cy+ch], outline=(0,200,100), width=3)
            if photo_box_rel:
                px = cx + int(photo_box_rel['x'] * cw)
                py = cy + int(photo_box_rel['y'] * ch)
                pw = int(photo_box_rel['w'] * cw)
                ph = int(photo_box_rel['h'] * ch)
                draw.rectangle([px, py, px+pw, py+ph], outline=(255,80,80), width=2)
            draw.text((cx+6, cy+6), str(i+1), fill=(0,200,100))
        preview.save(prev_path, quality=85)

        return jsonify({
            "ok": True,
            "sheet_size": {"w": W, "h": H},
            "total_pages": total_pages,
            "num_cards": num_cards,
            "card_boxes": [{"x":x,"y":y,"w":w,"h":h} for x,y,w,h in card_boxes],
            "photo_box_rel": photo_box_rel,
            "photo_box_abs": photo_box_abs,
            "preview_url": f"/uploads/{preview_id}.jpg"
        })

    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ── API: Inject photos into CorelDraw PDF ─────────────────────────────────────
@app.route('/api/injector/inject', methods=['POST'])
@admin_required
def injector_inject():
    """
    Multipart form:
      - file:          The CorelDraw PDF (text-filled, empty photo boxes)
      - school_id:     Which school's submissions to use
      - photo_box:     JSON {x,y,w,h} relative (0..1) — from analyse step
      - card_order:    JSON array of roll_nos in sheet order (optional)
      - match_mode:    "position" (default) or "id" (future OCR)
      - dpi:           Render DPI (default 200)
    Returns: print-ready PDF with photos injected
    """
    file        = request.files.get('file')
    source_mode = request.form.get('source_mode', 'saved')
    school_id   = request.form.get('school_id', '')
    pb_json     = request.form.get('photo_box', '{}')
    order_json  = request.form.get('card_order', '[]')
    match_mode  = request.form.get('match_mode', 'auto')
    dpi         = parse_int(request.form.get('dpi', 200), 200, 72, 300)

    if not file:
        return jsonify({"error": "No PDF/image file uploaded"}), 400
    try:
        validate_upload(file, DOC_EXTS, DOC_MIMES, MAX_DOC_BYTES)
    except ValueError as e:
        return jsonify({"error": str(e)}), 400

    try:
        photo_box_rel = json.loads(pb_json)
        card_order_input = json.loads(order_json)
    except json.JSONDecodeError:
        photo_box_rel = {}
        card_order_input = []

    db = load_db()
    external_report = None
    external_temp_dir = None
    aliases_by_key = {}
    try:
        if source_mode == 'external':
            source = build_external_injection_source(request.files.get('data_file'), request.files)
            photo_map = source["photo_map"]
            card_order_input = card_order_input or source["card_order"]
            aliases_by_key = source.get("aliases_by_order", {})
            external_temp_dir = source.get("temp_dir")
            subs = [
                {
                    "unique_id": source["card_order"][i],
                    "roll_no": source["card_order"][i],
                    "name": best_row_name(row) or source["card_order"][i]
                }
                for i, row in enumerate(source["rows"])
            ]
            external_report = source["report"]
        else:
            subs = [s for s in db['submissions'] if s.get('school_id') == school_id]
            if not subs and not school_id:
                subs = db['submissions']  # fallback: all submissions
            if not subs:
                return jsonify({"error": "No submissions found for this school"}), 404

            # Build photo map: exact and normalized unique_id/name/roll_no fallbacks.
            photo_map = {}
            for sub in subs:
                p = sub.get('photo_path')
                if not p or not os.path.exists(p):
                    continue
                for key in [sub.get('unique_id',''), sub.get('roll_no',''), sub.get('name','')]:
                    k = str(key).strip()
                    nk = match_key(k)
                    if k:
                        photo_map[k] = p
                    if nk:
                        photo_map[nk] = p
            for sub in subs:
                key = match_key(sub.get('unique_id') or sub.get('roll_no') or sub.get('name', ''))
                if key:
                    aliases_by_key[key] = submission_aliases(sub)
    except Exception as e:
        return jsonify({"error": str(e)}), 400

    raw = file.read()
    ext = os.path.splitext(file.filename)[1].lower()

    output_images = []

    try:
        if ext == '.pdf':
            if not PYMUPDF_OK:
                return jsonify({"error": "PDF support requires: pip install pymupdf"}), 400
            doc = fitz.open(stream=raw, filetype="pdf")
            total_pages = len(doc)
            doc.close()
        else:
            total_pages = 1

        # Track which submission index we're on across all pages
        sub_offset = 0

        for page_num in range(total_pages):
            if ext == '.pdf':
                sheet_img, _ = pdf_page_to_image(raw, page_num=page_num, dpi=dpi)
            else:
                sheet_img = Image.open(io.BytesIO(raw)).convert('RGB')

            W, H = sheet_img.size
            card_boxes = detect_cards_on_sheet(sheet_img)

            # Use provided photo_box or detect it
            if photo_box_rel and all(k in photo_box_rel for k in ['x','y','w','h']):
                pb = (
                    float(photo_box_rel['x']),
                    float(photo_box_rel['y']),
                    float(photo_box_rel['w']),
                    float(photo_box_rel['h'])
                )
            else:
                # Auto-detect from first card of this page
                if card_boxes:
                    cx, cy, cw, ch = card_boxes[0]
                    card_crop = sheet_img.crop((cx, cy, cx+cw, cy+ch))
                    detected = detect_photo_box(card_crop)
                    if detected:
                        bx, by, bw, bh = detected
                        pb = (bx/cw, by/ch, bw/cw, bh/ch)
                    else:
                        pb = (0.62, 0.08, 0.30, 0.55)  # safe default
                else:
                    pb = (0.62, 0.08, 0.30, 0.55)

            # Build card order for this page: auto text-match first, then positional fallback.
            if card_order_input:
                page_order = card_order_input[sub_offset:sub_offset+len(card_boxes)]
                if source_mode != 'external':
                    page_order = [match_key(x) for x in page_order]
            else:
                # Positional: match subs in order they appear in DB
                page_order = [
                    match_key(subs[sub_offset + i].get('unique_id') or subs[sub_offset + i].get('roll_no') or subs[sub_offset + i].get('name', ''))
                    for i in range(min(len(card_boxes), len(subs) - sub_offset))
                ]

            if match_mode == 'auto' and ext == '.pdf' and aliases_by_key:
                card_texts = extract_card_texts_from_pdf(raw, page_num, dpi, card_boxes)
                page_order, text_report = auto_order_from_card_text(card_texts, aliases_by_key, page_order)
                if external_report is not None:
                    external_report.setdefault("text_match", {"cards": 0, "text_matched": 0})
                    external_report["text_match"]["cards"] += text_report["cards"]
                    external_report["text_match"]["text_matched"] += text_report["text_matched"]

            injected = inject_photos_into_sheet(sheet_img, card_boxes, pb, photo_map, page_order)
            output_images.append(injected)
            sub_offset += len(card_boxes)

        # Output as PDF
        out_buf = images_to_pdf(output_images)
        if external_temp_dir and os.path.isdir(external_temp_dir):
            shutil.rmtree(external_temp_dir, ignore_errors=True)
        school = next((s for s in db['schools'] if s['id'] == school_id), {})
        label = school.get('name') if source_mode != 'external' else 'external_data'
        fname = f"{label or 'cards'}_with_photos_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
        response = send_file(out_buf, mimetype='application/pdf', download_name=fname)
        if external_report:
            response.headers['X-Injection-Report'] = json.dumps(external_report)
            response.headers['Access-Control-Expose-Headers'] = 'X-Injection-Report'
        return response

    except Exception as e:
        if external_temp_dir and os.path.isdir(external_temp_dir):
            shutil.rmtree(external_temp_dir, ignore_errors=True)
        import traceback
        return jsonify({"error": str(e), "trace": traceback.format_exc()}), 500


# ── API: Export Excel for CorelDraw mail merge ────────────────────────────────
def safe_archive_name(value, fallback='item', max_len=80):
    value = clean_text(value or fallback, 160)
    value = re.sub(r'[^\w\s\-().]+', '', value).strip()
    value = re.sub(r'\s+', '_', value)
    return (value or fallback)[:max_len]


def unique_zip_name(used, name):
    base, ext = os.path.splitext(name)
    candidate = name
    i = 2
    while candidate.lower() in used:
        candidate = f"{base}_{i}{ext}"
        i += 1
    used.add(candidate.lower())
    return candidate


@app.route('/api/export/excel', methods=['GET'])
@admin_required
def export_excel():
    """
    Dynamic Excel export — only includes columns that actually have data.
    Standard fields first, then custom extra_fields from the form builder.
    CorelDraw mail merge reads column headers as field names.
    """
    if not OPENPYXL_OK:
        return jsonify({"error": "Excel export requires openpyxl. Install it with: pip install openpyxl"}), 503
    school_id = request.args.get('school_id', '')
    db = load_db()
    subs = [s for s in db['submissions'] if s.get('school_id') == school_id] if school_id else db['submissions']

    if not subs:
        return jsonify({"error": "No submissions found"}), 404

    school = next((s for s in db['schools'] if s['id'] == school_id), {})

    # Standard fields — only include if any submission has a real value
    standard_fields = [
        ('Name',            'name'),
        ('Roll_No',         'roll_no'),
        ('Class_Dept',      'class_dept'),
        ('DOB',             'dob'),
        ('Blood_Group',     'blood'),
        ('Phone',           'phone'),
        ('Father_Name',     'father'),
        ('Address',         'address'),
        ('Email',           'email'),
        ('Valid_Until',     'validity'),
    ]
    active_standard = []
    for label, key in standard_fields:
        vals = [s.get(key, '') for s in subs]
        if key == 'roll_no':
            has_real_id = any(v and v != s.get('name', '') for v, s in zip(vals, subs))
            if not has_real_id:
                continue
        if any(v for v in vals):
            active_standard.append((label, key))

    # Extra dynamic fields from form builder
    extra_keys = []
    seen = set()
    for s in subs:
        for k in (s.get('extra_fields') or {}).keys():
            if k not in seen:
                seen.add(k)
                extra_keys.append(k)

    # Always add School_Name at end
    headers = [label for label, _ in active_standard] + extra_keys + ['School_Name']

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ID Card Data"

    header_fill  = PatternFill("solid", fgColor="1A1A2E")
    header_font  = Font(color="F5A623", bold=True, name="Calibri", size=11)
    header_align = Alignment(horizontal="center", vertical="center")
    thin_border  = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font      = header_font
        cell.fill      = header_fill
        cell.alignment = header_align
        cell.border    = thin_border
        ws.column_dimensions[cell.column_letter].width = max(14, len(h) + 4)
    ws.row_dimensions[1].height = 22

    row_fill_alt = PatternFill("solid", fgColor="F8F8F8")
    data_font    = Font(name="Calibri", size=10)
    data_align   = Alignment(horizontal="left", vertical="center")

    for row_idx, sub in enumerate(subs, 2):
        row_data = [sub.get(key, '') for _, key in active_standard]
        row_data += [(sub.get('extra_fields') or {}).get(k, '') for k in extra_keys]
        row_data += [school.get('name', '')]

        for col, val in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col, value=str(val) if val else '')
            cell.font      = data_font
            cell.alignment = data_align
            cell.border    = thin_border
            if row_idx % 2 == 0:
                cell.fill = row_fill_alt
        ws.row_dimensions[row_idx].height = 18

    ws.freeze_panes = "A2"

    # Instructions sheet
    ws2 = wb.create_sheet("CorelDraw Instructions")
    ws2['A1'].value = "HOW TO USE THIS FILE WITH CORELDRAW"
    ws2['A1'].font = Font(bold=True, size=13, color="1A73E8")
    ws2.merge_cells('A1:B1')
    steps = [
        ("1", "Open CorelDraw and your ID card template"),
        ("2", "Go to: File → Print Merge → Create/Load Merge Fields"),
        ("3", "Select 'From a file' and browse to this Excel file"),
        ("4", "Map each field: <<Name>> → Name column, etc."),
        ("5", "Click 'Perform Merge' — all cards fill automatically"),
        ("6", "Export/Print to PDF (leave photo boxes empty)"),
        ("7", "Upload that PDF to ScreenPlant → Photo Injector tab"),
        ("8", "ScreenPlant adds all photos automatically → download final PDF"),
    ]
    for r, (step, action) in enumerate(steps, 3):
        ws2.cell(row=r, column=1, value=step).font = Font(bold=True)
        ws2.cell(row=r, column=2, value=action)
    ws2.column_dimensions['A'].width = 8
    ws2.column_dimensions['B'].width = 72

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    fname = f"{school.get('name', 'screenplant').replace(' ','_')}_merge_data_{datetime.now().strftime('%Y%m%d')}.xlsx"
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     download_name=fname)


@app.route('/api/export/photos-zip', methods=['GET'])
@admin_required
def export_photos_zip():
    """
    Download all student photos for a school, renamed as Roll_No.jpg.
    Useful as a backup or for manual CorelDraw workflows.
    """
    school_id = request.args.get('school_id', '')
    db = load_db()
    subs = [s for s in db['submissions'] if s.get('school_id') == school_id] if school_id else db['submissions']
    school = next((s for s in db['schools'] if s['id'] == school_id), {})

    zip_buf = io.BytesIO()
    count = 0
    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for sub in subs:
            p = sub.get('photo_path')
            if p and os.path.exists(p):
                ext  = os.path.splitext(p)[1] or '.jpg'
                uid = sub.get('unique_id') or sub.get('roll_no') or sub.get('name','unknown')
                safe = re.sub(r'[^\w\-]','_', str(uid))[:40]
                name = f"{safe}_{sub.get('name','').replace(' ','_')}{ext}"
                zf.write(p, name)
                count += 1

    if count == 0:
        return jsonify({"error": "No photos found"}), 404

    zip_buf.seek(0)
    fname = f"{school.get('name','photos')}_{datetime.now().strftime('%Y%m%d')}_photos.zip"
    return send_file(zip_buf, mimetype='application/zip', download_name=fname)


@app.route('/api/export/school-bundle', methods=['GET'])
@admin_required
def export_school_bundle():
    """
    Download one selected school as a ZIP containing an Excel sheet and a photos folder.
    """
    if not OPENPYXL_OK:
        return jsonify({"error": "School bundle requires openpyxl. Install it with: pip install openpyxl"}), 503

    school_id = request.args.get('school_id', '')
    if not school_id:
        return jsonify({"error": "Select a school first"}), 400

    db = load_db()
    school = next((s for s in db['schools'] if s['id'] == school_id), None)
    if not school:
        return jsonify({"error": "School not found"}), 404

    subs = [s for s in db['submissions'] if s.get('school_id') == school_id]
    if not subs:
        return jsonify({"error": "No submissions found for this school"}), 404

    folder = safe_archive_name(school.get('name'), 'School')

    standard_fields = [
        ('Name', 'name'), ('Roll_No', 'roll_no'), ('Class_Dept', 'class_dept'),
        ('DOB', 'dob'), ('Blood_Group', 'blood'), ('Phone', 'phone'),
        ('Father_Name', 'father'), ('Address', 'address'), ('Email', 'email'),
        ('Valid_Until', 'validity'), ('Status', 'status'), ('Submitted', 'submitted_at'),
    ]
    active_standard = []
    for label, key in standard_fields:
        vals = [s.get(key, '') for s in subs]
        if key == 'roll_no':
            has_real_id = any(v and v != s.get('name', '') for v, s in zip(vals, subs))
            if not has_real_id:
                continue
        if any(vals):
            active_standard.append((label, key))

    extra_keys = []
    seen = set()
    for sub in subs:
        for key in (sub.get('extra_fields') or {}).keys():
            if key not in seen:
                seen.add(key)
                extra_keys.append(key)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "School Data"
    headers = [label for label, _ in active_standard] + extra_keys + ['School_Name', 'Photo_File']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
        ws.column_dimensions[cell.column_letter].width = max(14, len(header) + 3)

    photo_names_by_id = {}
    used_photo_names = set()
    for sub in subs:
        p = sub.get('photo_path')
        if not p or not os.path.exists(p):
            continue
        ext = os.path.splitext(p)[1] or '.jpg'
        uid = sub.get('unique_id') or sub.get('roll_no') or ''
        nm = sub.get('name') or next(iter((sub.get('extra_fields') or {}).values()), '') or 'student'
        safe_uid = safe_archive_name(uid, '', 35)
        safe_nm = safe_archive_name(nm, 'student', 45)
        raw_name = f"{safe_uid}_{safe_nm}{ext}" if safe_uid and safe_uid.lower() != safe_nm.lower() else f"{safe_nm}{ext}"
        photo_names_by_id[sub.get('id')] = unique_zip_name(used_photo_names, raw_name)

    for row_idx, sub in enumerate(subs, 2):
        row = [sub.get(key, '') for _, key in active_standard]
        row += [(sub.get('extra_fields') or {}).get(key, '') for key in extra_keys]
        row += [school.get('name', ''), photo_names_by_id.get(sub.get('id'), '')]
        for col, value in enumerate(row, 1):
            ws.cell(row=row_idx, column=col, value=str(value) if value else '')
    ws.freeze_panes = "A2"

    excel_buf = io.BytesIO()
    wb.save(excel_buf)

    zip_buf = io.BytesIO()
    photo_count = 0
    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"{folder}/data.xlsx", excel_buf.getvalue())
        for sub in subs:
            p = sub.get('photo_path')
            photo_name = photo_names_by_id.get(sub.get('id'))
            if p and photo_name and os.path.exists(p):
                zf.write(p, f"{folder}/photos/{photo_name}")
                photo_count += 1
        summary = [
            f"School: {school.get('name', '')}",
            f"Submissions: {len(subs)}",
            f"Photos included: {photo_count}",
            f"Exported: {datetime.now().isoformat(timespec='seconds')}",
            "",
            "Open data.xlsx for the complete school data sheet.",
            "Photos are inside the photos folder.",
        ]
        zf.writestr(f"{folder}/README.txt", "\n".join(summary))

    zip_buf.seek(0)
    fname = f"{folder}_complete_bundle_{datetime.now().strftime('%Y%m%d_%H%M')}.zip"
    return send_file(zip_buf, mimetype='application/zip', download_name=fname)



@app.route('/api/export/photos-zip-all', methods=['GET'])
@admin_required
def export_photos_zip_all():
    """
    One ZIP with all schools, each in its own folder.
    Structure:
      ScreenPlant_All_Photos_YYYYMMDD_HHMM.zip
        LTM_School/
          A001_Rayan.jpg
        Rayan_College/
          B001_Student.jpg
        No_School/
          Name_Only.jpg
    """
    db = load_db()
    school_map = {s['id']: s for s in db['schools']}
    zip_buf = io.BytesIO()
    total = 0

    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for sub in db.get('submissions', []):
            p = sub.get('photo_path')
            if not p or not os.path.exists(p):
                continue
            sc = school_map.get(sub.get('school_id', ''), {})
            folder = re.sub(r'[^\w\s\-]', '', sc.get('name', 'No_School')).strip().replace(' ', '_') or 'No_School'
            ext = os.path.splitext(p)[1] or '.jpg'
            uid = sub.get('unique_id') or sub.get('roll_no') or ''
            nm  = sub.get('name', 'unknown').replace(' ', '_')
            safe_uid = re.sub(r'[^\w\-]', '_', str(uid))[:30]
            # Don't repeat name if uid IS the name
            if safe_uid.lower() == nm.lower().replace(' ', '_'):
                file_name = f"{nm}{ext}"
            else:
                file_name = f"{safe_uid}_{nm}{ext}" if safe_uid else f"{nm}{ext}"
            zf.write(p, f"{folder}/{file_name}")
            total += 1

    if total == 0:
        return jsonify({"error": "No photos found"}), 404

    zip_buf.seek(0)
    fname = f"ScreenPlant_All_Photos_{datetime.now().strftime('%Y%m%d_%H%M')}.zip"
    return send_file(zip_buf, mimetype='application/zip', download_name=fname)

if __name__ == '__main__':
    print("\n" + "="*50)
    print("  ScreenPlant Pro — Backend Running")
    print("  URL: http://localhost:5000")
    print("  Admin: http://localhost:5000")
    print("="*50 + "\n")
    app.run(debug=os.environ.get('FLASK_DEBUG') == '1', port=parse_int(os.environ.get('PORT'), 5000, 1, 65535), use_reloader=False)
