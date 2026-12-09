from datetime import datetime, timedelta, timezone
import io
import threading
import time
import os
from dotenv import load_dotenv
load_dotenv(os.environ.get("XOJI_ENV_FILE", os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")))
import sqlite3
import logging
import hmac
import hashlib
import base64
import shutil
import uuid
import re
import urllib.request
import urllib.error
from html import escape as html_escape
from imagekitio import ImageKit
from werkzeug.utils import secure_filename
from markupsafe import escape as _markup_escape
def escape(value):
    return str(_markup_escape(value))
from werkzeug.security import generate_password_hash, check_password_hash
from flask import has_request_context
from urllib.parse import urlencode
from logging.handlers import RotatingFileHandler
from flask import (
    Flask,
    redirect,
    render_template_string,
    request,
    send_file,
    session,
    url_for,
    send_from_directory,
)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import telebot
from telebot import types

# --- SOZLAMALAR ---
# Xavfsizlik: bot tokeni va maxfiy kalitlarni kodga yozmang.
# Windows PowerShell: $env:BOT_TOKEN="BotFather bergan yangi token"
BOT_TOKEN = ""  # Xoji Aka web-only build: eski Telegram bot tokenlari ishlatilmaydi.
ADMIN_ID = int(os.environ.get("ADMIN_ID", "0"))  # eski umumiy admin ID ishlatilmaydi
SEX_GROUP_ID = 0  # har bir tenant o‘z guruh ID sini alohida sozlaydi
CATALOG_GROUP_ID = 0

# Telegram handlerlari avval dekorator registriga yig‘iladi. Har bir mijoz uchun
# alohida TeleBot yaratiladi va handlerlar tenant konteksti bilan nusxalanadi.
_telegram_decorators = telebot.TeleBot("000000:DISABLED_TOKEN")
_bot_context = threading.local()
_bot_manager_lock = threading.RLock()
_tenant_bots = {}
_tenant_bot_threads = {}
_tenant_bot_stop_events = {}

class TenantTelegramBotProxy:
    """Handler ichida chaqirilgan Telegram metodini aynan shu tenant botiga yo‘naltiradi."""
    def message_handler(self, *args, **kwargs):
        return _telegram_decorators.message_handler(*args, **kwargs)

    def callback_query_handler(self, *args, **kwargs):
        return _telegram_decorators.callback_query_handler(*args, **kwargs)

    def __getattr__(self, name):
        active = getattr(_bot_context, 'bot', None)
        if active is None:
            try:
                if has_request_context():
                    tid=str(session.get('tenant_id') or '')
                    active = _tenant_bots.get(tid)
                    if active is None and tid==XOJI_TENANT:
                        row=_tenant_telegram_row(tid)
                        if row and row['enabled'] and row['bot_token_enc']:
                            active=telebot.TeleBot(_decrypt_bot_token(row['bot_token_enc']),threaded=False)
                            _register_tenant_bot_handlers(active,tid)
                            _tenant_bots[tid]=active
            except Exception:
                active = None
        if active is None:
            return lambda *args, **kwargs: None
        method = getattr(active, name)
        if name in {'send_message', 'send_photo', 'send_document', 'send_video', 'send_media_group'}:
            def safe_send(*args, **kwargs):
                target = args[0] if args else kwargs.get('chat_id')
                if target in (None, 0, '0', ''):
                    return None
                return method(*args, **kwargs)
            return safe_send
        if name == 'register_next_step_handler':
            def register_next_step(message, callback, *args, **kwargs):
                tenant_id = getattr(_bot_context, 'tenant_id', None)
                real_bot = active
                def scoped_callback(*cb_args, **cb_kwargs):
                    old_bot = getattr(_bot_context, 'bot', None)
                    old_tenant = getattr(_bot_context, 'tenant_id', None)
                    _bot_context.bot = real_bot
                    _bot_context.tenant_id = tenant_id
                    try:
                        return callback(*cb_args, **cb_kwargs)
                    finally:
                        _bot_context.bot = old_bot
                        _bot_context.tenant_id = old_tenant
                return method(message, scoped_callback, *args, **kwargs)
            return register_next_step
        return method

bot = TenantTelegramBotProxy()
app = Flask(__name__)
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
XOJI_TENANT = 'xoji-aka'
DATA_DIR = os.path.abspath(os.environ.get('XOJI_DATA_DIR', os.path.join(BASE_DIR, 'data')))
os.makedirs(DATA_DIR, exist_ok=True)
DB_NAME = os.path.join(DATA_DIR, 'schema.db')
PLATFORM_DB_NAME = os.path.join(DATA_DIR, 'platform.db')
TENANT_DB_DIR = os.path.join(DATA_DIR, 'tenants')
os.makedirs(TENANT_DB_DIR, exist_ok=True)
XA_OWNER_LOGIN = os.environ.get('XOJI_OWNER_LOGIN', 'xoji-owner').strip()
XA_OWNER_PASSWORD = os.environ.get('XOJI_OWNER_PASSWORD', '').strip()
# Render productionida FLASK_SECRET_KEY doimiy Environment Variable bo‘lishi shart.
_v8_health = {'backup':'Tekshirilmagan','backup_at':'—','startup':'Tekshirilmagan'}
app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE='Lax', SESSION_COOKIE_SECURE=WEB_BASE_URL.startswith('https://') if 'WEB_BASE_URL' in globals() else True)
app.secret_key = os.environ.get('FLASK_SECRET_KEY')
if not app.secret_key:
    raise RuntimeError('FLASK_SECRET_KEY PythonAnywhere .env sozlamasida majburiy')
if not os.environ.get('FLASK_SECRET_KEY'):
  app.logger.warning('FLASK_SECRET_KEY sozlanmagan: restartdan keyin sessiyalar bekor bo‘lishi mumkin.')
# Xatolar jurnali: fayl hajmi 2 MB dan oshsa aylantiriladi.
LOG_FILE = os.path.join(DATA_DIR, 'xoji_errors.log')
_file_logger = RotatingFileHandler(LOG_FILE, maxBytes=2 * 1024 * 1024, backupCount=5, encoding='utf-8')
_file_logger.setLevel(logging.INFO)
_file_logger.setFormatter(logging.Formatter('%(asctime)s | %(levelname)s | %(message)s'))
app.logger.addHandler(_file_logger)
app.logger.setLevel(logging.INFO)
BACKUP_DIR = os.path.join(DATA_DIR, 'db_backups')
WEB_BASE_URL = (os.environ.get('WEB_BASE_URL') or 'https://xojiaka.pythonanywhere.com').rstrip('/')

app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'
app.config['MAX_CONTENT_LENGTH'] = 10 * 1024 * 1024
UPLOAD_FOLDER = os.path.join(DATA_DIR, 'uploads')
CATALOG_UPLOAD_FOLDER = os.path.join(UPLOAD_FOLDER, 'catalog')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(CATALOG_UPLOAD_FOLDER, exist_ok=True)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
ALLOWED_CATALOG_EXTENSIONS = {'jpg', 'jpeg', 'png', 'webp'}
# ===== IMAGEKIT SOZLAMALARI =====
IMAGEKIT_PRIVATE_KEY = os.environ.get('IMAGEKIT_PRIVATE_KEY')
IMAGEKIT_URL_ENDPOINT = os.environ.get('IMAGEKIT_URL_ENDPOINT')

imagekit = None

if IMAGEKIT_PRIVATE_KEY:
    imagekit = ImageKit(
        private_key=IMAGEKIT_PRIVATE_KEY
    )
app.logger.info(
    "ImageKit private key mavjud: %s",
    bool(IMAGEKIT_PRIVATE_KEY)
)

def xa_image_bytes(file_obj):
    from PIL import Image, ImageOps
    with Image.open(file_obj.stream) as original:
        if original.width * original.height > 25_000_000:
            raise ValueError("Rasm o‘lchami juda katta (25 megapikseldan oshmasin).")
        image = ImageOps.exif_transpose(original)
        image.thumbnail((800, 800), Image.Resampling.LANCZOS)
        image = image.convert('RGBA' if 'A' in image.getbands() or 'transparency' in image.info else 'RGB')
        for size in (800, 640, 480, 320):
            image.thumbnail((size, size), Image.Resampling.LANCZOS)
            for quality in (80, 70, 60, 50):
                out = io.BytesIO()
                image.save(out, format='WEBP', quality=quality, method=4)
                if out.tell() <= 100 * 1024:
                    return out.getvalue()
        raise ValueError("Rasmni 100 KB gacha siqib bo‘lmadi.")


def xa_catalog_image_url(url):
    from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode
    try:
        u = urlsplit(url)
        endpoint = urlsplit(IMAGEKIT_URL_ENDPOINT or '')
        if u.scheme != 'https' or not (u.hostname == 'ik.imagekit.io' or (endpoint.hostname and u.hostname == endpoint.hostname)):
            return url
        params = parse_qsl(u.query, keep_blank_values=True)
        if any(k in ('tr', 'ik-s', 'ik-t') for k, v in params):
            return url
        params.append(('tr', 'w-640,h-640,c-at_max,q-75,f-webp'))
        return urlunsplit((u.scheme, u.netloc, u.path, urlencode(params), u.fragment))
    except ValueError:
        return url


def imagekitga_yuklash(file_obj):
    """Rasmni ImageKit'ga yuklaydi va URL manzilini qaytaradi."""
    if imagekit is None:
        raise RuntimeError(
            "ImageKit sozlanmagan. PythonAnywhere .env sozlamalarini tekshiring."
        )

    if not file_obj or not file_obj.filename:
        raise ValueError("Rasm tanlanmagan.")

    filename = secure_filename(file_obj.filename)
    extension = os.path.splitext(filename)[1].lower()

    if extension not in {'.jpg', '.jpeg', '.png', '.webp'}:
        raise ValueError("Faqat JPG, JPEG, PNG yoki WEBP rasmlar mumkin.")

    result = imagekit.files.upload(
        file=xa_image_bytes(file_obj),
        file_name=f"{uuid.uuid4().hex}.webp",
        folder="/xa-sales-products"
    )

    if not result.url:
        raise RuntimeError("ImageKit rasm manzilini qaytarmadi.")

    return result.url


# ===== IMAGEKIT KODI TUGADI =====
user_steps = {}
# Slayd uchun foydalanuvchining turgan joyi (index)
catalog_indexes = {}

def tenant_db_path(tenant_id):
  # DB_NAME faqat bo'sh sxema shabloni; mijoz ma'lumotlari hech qachon unda saqlanmaydi.
  slug = re.sub(r'[^a-zA-Z0-9_-]', '', str(tenant_id or ''))[:64]
  if not slug:
    raise ValueError('Kompaniya identifikatori bo‘sh bo‘lishi mumkin emas.')
  return os.path.join(TENANT_DB_DIR, f'{slug}.db')


def get_db_connection():
  # Web sessiyasi tenant bazasini tanlaydi; bot/background avvalgidek Xoji Aka bazasida qoladi.
  db_path = DB_NAME
  try:
    if has_request_context() and getattr(__import__('flask').g,'xa_public_tenant',None):
      db_path = tenant_db_path(__import__('flask').g.xa_public_tenant)
    elif has_request_context() and session.get('tenant_id'):
      db_path = tenant_db_path(session.get('tenant_id'))
    elif getattr(_bot_context, 'tenant_id', None):
      db_path = tenant_db_path(_bot_context.tenant_id)
  except Exception:
    raise RuntimeError("Tenant bazasini aniqlab bo‘lmadi")
  if db_path != DB_NAME and not os.path.isfile(db_path):
    raise RuntimeError("Tenant bazasi mavjud emas; tiklash zarur")
  conn = sqlite3.connect(db_path, timeout=30)
  conn.row_factory = sqlite3.Row
  conn.execute('PRAGMA foreign_keys=ON')
  if 'warehouse_audit_connection' in globals(): warehouse_audit_connection(conn)
  return conn


def get_platform_connection():
  conn = sqlite3.connect(PLATFORM_DB_NAME, timeout=30)
  conn.row_factory = sqlite3.Row
  return conn


def init_platform_db():
  os.makedirs(os.path.dirname(os.path.abspath(PLATFORM_DB_NAME)), exist_ok=True)
  conn = get_platform_connection()
  conn.executescript('''
    CREATE TABLE IF NOT EXISTS tenants (
      id TEXT PRIMARY KEY, name TEXT NOT NULL, db_file TEXT NOT NULL,
      admin_login TEXT NOT NULL, admin_password_hash TEXT NOT NULL,
      status TEXT NOT NULL DEFAULT 'active', plan_name TEXT NOT NULL DEFAULT 'Standart',
      base_price INTEGER NOT NULL DEFAULT 350000, included_agents INTEGER NOT NULL DEFAULT 3,
      extra_agent_price INTEGER NOT NULL DEFAULT 70000, agent_count INTEGER NOT NULL DEFAULT 3,
      grace_days INTEGER NOT NULL DEFAULT 3, created_at TEXT NOT NULL, notes TEXT DEFAULT '',
      subscription_expires_at TEXT NOT NULL DEFAULT ''
    );
    CREATE TABLE IF NOT EXISTS platform_payments (
      id INTEGER PRIMARY KEY AUTOINCREMENT, tenant_id TEXT NOT NULL, amount INTEGER NOT NULL,
      provider TEXT DEFAULT '', provider_payment_id TEXT DEFAULT '', status TEXT NOT NULL DEFAULT 'pending',
      period TEXT NOT NULL, created_at TEXT NOT NULL, confirmed_at TEXT DEFAULT '',
      receipt_blob BLOB, receipt_name TEXT DEFAULT '', receipt_mime TEXT DEFAULT '', customer_note TEXT DEFAULT '',
      UNIQUE(provider, provider_payment_id)
    );
    CREATE TABLE IF NOT EXISTS platform_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS tenant_telegram (
      tenant_id TEXT PRIMARY KEY, bot_token_enc TEXT NOT NULL DEFAULT '', bot_username TEXT NOT NULL DEFAULT '',
      admin_tg_id INTEGER NOT NULL DEFAULT 0, sex_group_id INTEGER NOT NULL DEFAULT 0,
      catalog_group_id INTEGER NOT NULL DEFAULT 0, enabled INTEGER NOT NULL DEFAULT 0, updated_at TEXT NOT NULL DEFAULT ''
    );
  ''')
  # Eski platforma bazalarini ma'lumotni o'chirmasdan kengaytirish.
  tenant_cols = {r['name'] for r in conn.execute('PRAGMA table_info(tenants)').fetchall()}
  if 'subscription_expires_at' not in tenant_cols:
    conn.execute("ALTER TABLE tenants ADD COLUMN subscription_expires_at TEXT NOT NULL DEFAULT ''")
  payment_cols = {r['name'] for r in conn.execute('PRAGMA table_info(platform_payments)').fetchall()}
  for col, definition in [('receipt_blob','BLOB'), ('receipt_name',"TEXT DEFAULT ''"),
                          ('receipt_mime',"TEXT DEFAULT ''"), ('customer_note',"TEXT DEFAULT ''")]:
    if col not in payment_cols:
      conn.execute(f'ALTER TABLE platform_payments ADD COLUMN {col} {definition}')
  for key,value in [('base_price','350000'),('included_agents','3'),('extra_agent_price','70000'),
                    ('grace_days','3'),('bank_card',''),('bank_holder',''),('payment_note','')]:
    conn.execute('INSERT OR IGNORE INTO platform_settings(key,value) VALUES(?,?)',(key,value))
  # Mijoz kompaniya avtomatik yaratilmaydi; Xoji Aka egasi paneldan qo‘shadi.
  conn.commit(); conn.close()


def create_empty_tenant_database(tenant_id):
  target=tenant_db_path(tenant_id)
  if os.path.exists(target) and os.path.getsize(target)>0: raise FileExistsError('Bu kompaniya bazasi allaqachon mavjud.')
  if not os.path.exists(DB_NAME) or os.path.getsize(DB_NAME)==0: raise RuntimeError('Asosiy sxema bazasi tayyor emas.')
  src=sqlite3.connect(DB_NAME); dst=sqlite3.connect(target)
  try:
    objects=src.execute("SELECT type,name,sql FROM sqlite_master WHERE sql IS NOT NULL AND name NOT LIKE 'sqlite_%' ORDER BY CASE type WHEN 'table' THEN 0 WHEN 'index' THEN 1 WHEN 'trigger' THEN 2 ELSE 3 END").fetchall()
    for typ,name,sql in objects: dst.execute(sql)
    dst.commit()
    if dst.execute('PRAGMA integrity_check').fetchone()[0]!='ok': raise RuntimeError('Yangi DB tekshiruvdan o‘tmadi.')
  finally: dst.close(); src.close()
  return target


def ensure_catalog_weight_column(conn):
  """Eski katalog bazalariga og‘irlik ustunini xavfsiz qo‘shadi."""
  try:
    columns = {row['name'] for row in conn.execute('PRAGMA table_info(catalog_items)').fetchall()}
    if 'weight' not in columns:
      conn.execute("ALTER TABLE catalog_items ADD COLUMN weight TEXT DEFAULT ''")
    if 'category' not in columns:
      conn.execute("ALTER TABLE catalog_items ADD COLUMN category TEXT DEFAULT 'Boshqa'")
    if 'sort_order' not in columns:
      conn.execute("ALTER TABLE catalog_items ADD COLUMN sort_order INTEGER DEFAULT 0")
    if 'product_id' not in columns:
      conn.execute("ALTER TABLE catalog_items ADD COLUMN product_id INTEGER")
    conn.execute("UPDATE catalog_items SET sort_order=id WHERE sort_order IS NULL OR sort_order=0")
    conn.execute("INSERT OR IGNORE INTO catalog_categories(name, sort_order) SELECT category, COALESCE(MIN(sort_order),0) FROM catalog_items WHERE TRIM(COALESCE(category,''))<>'' GROUP BY category")
    conn.commit()
  except Exception:
    app.logger.exception('Katalog og‘irligi ustunini tekshirishda xato')


def bot_state_key(user_id):
  return (_current_tenant_id(), int(user_id))

def _current_tenant_id():
  try:
    if has_request_context() and session.get('tenant_id'):
      return str(session.get('tenant_id'))
  except Exception:
    pass
  return str(getattr(_bot_context, 'tenant_id', '') or '')

def _tenant_telegram_row(tenant_id=None):
  tid = tenant_id or _current_tenant_id()
  if not tid:
    return None
  try:
    pc = get_platform_connection()
    row = pc.execute('SELECT * FROM tenant_telegram WHERE tenant_id=?', (tid,)).fetchone()
    pc.close()
    return row
  except Exception:
    return None

def get_tenant_admin_id():
  row = _tenant_telegram_row()
  try:
    value = int(row['admin_tg_id'] or 0) if row else 0
    return value or ADMIN_ID
  except Exception:
    return ADMIN_ID

def get_tenant_group_id(which='sex'):
  row = _tenant_telegram_row()
  if not row:
    return 0
  try:
    return int(row['catalog_group_id'] or 0) if which == 'catalog' else int(row['sex_group_id'] or 0)
  except Exception:
    return 0

def _telegram_fernet():
  from cryptography.fernet import Fernet
  secret = (os.environ.get('XOJI_BOT_ENCRYPTION_KEY') or os.environ.get('FLASK_SECRET_KEY') or '').encode('utf-8')
  if len(secret) < 16:
    raise RuntimeError('Bot tokenini saqlash uchun Render’da doimiy FLASK_SECRET_KEY (yoki XA_SALES_BOT_ENCRYPTION_KEY) kiriting.')
  key = base64.urlsafe_b64encode(hashlib.sha256(b'XA-SALES-TENANT-BOT-v1:' + secret).digest())
  return Fernet(key)

def _encrypt_bot_token(token):
  return _telegram_fernet().encrypt(token.encode('utf-8')).decode('ascii')

def _decrypt_bot_token(ciphertext):
  return _telegram_fernet().decrypt(ciphertext.encode('ascii')).decode('utf-8')

def _scoped_telegram_handler(callback, tenant_id, real_bot):
  def wrapped(*args, **kwargs):
    old_bot = getattr(_bot_context, 'bot', None)
    old_tenant = getattr(_bot_context, 'tenant_id', None)
    _bot_context.bot = real_bot
    _bot_context.tenant_id = tenant_id
    try:
      if not xa_active(xa_tenant(tenant_id)) or 'telegram' not in xa_modules(xa_tenant(tenant_id)): return None
      return callback(*args, **kwargs)
    finally:
      _bot_context.bot = old_bot
      _bot_context.tenant_id = old_tenant
  wrapped.__name__ = getattr(callback, '__name__', 'tenant_handler')
  return wrapped

def _register_tenant_bot_handlers(real_bot, tenant_id):
  for item in list(getattr(_telegram_decorators, 'message_handlers', []) or []):
    callback = item.get('function')
    filters = dict(item.get('filters') or {})
    if callable(filters.get('func')):
      filters['func'] = _scoped_telegram_handler(filters['func'], tenant_id, real_bot)
    if callback:
      real_bot.register_message_handler(_scoped_telegram_handler(callback, tenant_id, real_bot), **filters)
  for item in list(getattr(_telegram_decorators, 'callback_query_handlers', []) or []):
    callback = item.get('function')
    filters = dict(item.get('filters') or {})
    if callable(filters.get('func')):
      filters['func'] = _scoped_telegram_handler(filters['func'], tenant_id, real_bot)
    if callback:
      real_bot.register_callback_query_handler(_scoped_telegram_handler(callback, tenant_id, real_bot), **filters)

def stop_tenant_bot(tenant_id):
  with _bot_manager_lock:
    event = _tenant_bot_stop_events.get(tenant_id)
    real_bot = _tenant_bots.get(tenant_id)
    thread = _tenant_bot_threads.get(tenant_id)
    if event:
      event.set()
    if real_bot:
      try: real_bot.stop_polling()
      except Exception: pass
    _tenant_bots.pop(tenant_id, None)
    _tenant_bot_stop_events.pop(tenant_id, None)
    if thread and thread.is_alive() and thread is not threading.current_thread():
      thread.join(timeout=3)
    _tenant_bot_threads.pop(tenant_id, None)

def _xoji_webhook_secret():
  secret=os.environ.get('XOJI_WEBHOOK_SECRET','')
  if not re.fullmatch(r'[A-Za-z0-9_-]{32,256}',secret):
    raise RuntimeError('XOJI_WEBHOOK_SECRET 32–256 ta harf/raqam bo‘lishi kerak')
  return secret

def start_tenant_bot(tenant_id, token):
  if tenant_id!=XOJI_TENANT: raise ValueError('Tenant')
  secret=_xoji_webhook_secret()
  real_bot=telebot.TeleBot(token,threaded=False)
  _register_tenant_bot_handlers(real_bot,tenant_id)
  _xa_settings_telegram_call(token,'setWebhook',{'url':WEB_BASE_URL+'/telegram-webhook','secret_token':secret,'max_connections':1})
  with _bot_manager_lock: _tenant_bots[tenant_id]=real_bot
  return real_bot

def start_saved_tenant_bots():
  try:
    pc = get_platform_connection()
    rows = pc.execute("SELECT tenant_id,bot_token_enc FROM tenant_telegram WHERE enabled=1 AND LENGTH(bot_token_enc)>0").fetchall()
    pc.close()
    for row in rows:
      try: start_tenant_bot(row['tenant_id'], _decrypt_bot_token(row['bot_token_enc']))
      except Exception: app.logger.exception('Tenant botni tiklashda xato: %s', row['tenant_id'])
  except Exception:
    app.logger.exception('Saqlangan tenant botlarini ishga tushirishda xato')

def is_admin_tg(tg_id):
  try:
    if int(tg_id) == get_tenant_admin_id():
      return True
    conn = get_db_connection()
    row = conn.execute('SELECT role FROM users WHERE tg_id = ?', (int(tg_id),)).fetchone()
    conn.close()
    return bool(row and 'admin' in (row['role'] or '').lower())
  except Exception:
    return False


def allowed_catalog_file(filename):
  return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_CATALOG_EXTENSIONS


def safe_number(value, default=0.0, minimum=None, maximum=None):
  """Forma qiymatini xavfsiz son qiladi; vergulli o'nlikni ham qabul qiladi."""
  try:
    number = float(str(value if value is not None else default).strip().replace(' ', '').replace(',', '.'))
    if number != number or number in (float('inf'), float('-inf')):
      return default
  except (TypeError, ValueError):
    return default
  if minimum is not None:
    number = max(minimum, number)
  if maximum is not None:
    number = min(maximum, number)
  return number



def shop_credit_used(conn, shop_name):
  """Qarzga qo‘shimcha ravishda hali yetkazilmagan buyurtmalarni ham limitga qo‘shadi."""
  shop = conn.execute('SELECT debt FROM shops WHERE name=?', (shop_name,)).fetchone()
  if not shop:
    return 0.0
  pending = conn.execute("SELECT COALESCE(SUM(total_sum),0) s FROM orders WHERE shop_name=? AND status IN ('Yangi','Otgruzka','Tasdiqlandi','Tayyorlanmoqda')", (shop_name,)).fetchone()
  return safe_number(shop['debt']) + safe_number(pending['s'] if pending else 0)


def normalize_visit_day(value):
    """Tashrif kunlaridagi to'liq nom va qisqa kodlarni yagona hafta kuniga aylantiradi."""
    raw = (value or '').strip().casefold()
    aliases = {
        'd': 'dushanba', 'du': 'dushanba', 'dush': 'dushanba', 'dushanba': 'dushanba',
        's': 'seshanba', 'se': 'seshanba', 'sesh': 'seshanba', 'seshanba': 'seshanba',
        'ch': 'chorshanba', 'chor': 'chorshanba', 'chorshanba': 'chorshanba',
        'p': 'payshanba', 'pay': 'payshanba', 'payshanba': 'payshanba',
        'j': 'juma', 'ju': 'juma', 'juma': 'juma',
        'sh': 'shanba', 'shan': 'shanba', 'shanba': 'shanba',
        'ya': 'yakshanba', 'yak': 'yakshanba', 'yakshanba': 'yakshanba',
    }
    return aliases.get(raw, raw)


def parse_order_item_lines(items_text):
    """Buyurtma matnidan mahsulot, miqdor, jami va dona narxini ajratadi."""
    parsed = []
    for raw_line in (items_text or '').splitlines():
        line = raw_line.strip()
        if not line:
            continue
        match = re.match(r"^(.+?)\s*-\s*([0-9]+(?:[.,][0-9]+)?)\s*x\s*=\s*([0-9][0-9, .]*)", line, re.I)
        if not match:
            continue
        name = match.group(1).strip()
        qty = safe_number(match.group(2).replace(',', '.'))
        amount_text = match.group(3).replace(' ', '').replace(',', '').replace('.', '')
        amount = safe_number(amount_text)
        price = amount / qty if qty else 0
        parsed.append({'name': name, 'qty': qty, 'price': price, 'amount': amount})
    return parsed


def current_actor():
  try:
    return str(session.get('username') or 'Tizim')
  except Exception:
    return 'Telegram bot'


def log_audit(conn, action, entity='', entity_id='', details=''):
  try:
    actor = current_actor()
    conn.execute('INSERT INTO audit_log (actor, action, entity, entity_id, details, date) VALUES (?, ?, ?, ?, ?, ?)',
      (actor, str(action), str(entity), str(entity_id), str(details)[:1000], datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
  except Exception as exc:
    print('Audit jurnaliga yozish xatosi:', exc)


def record_stock_movement(conn, product_name, qty_change, reason, reference=''):
  conn.execute('INSERT INTO stock_movements (product_name, qty_change, reason, reference, date, actor) VALUES (?, ?, ?, ?, ?, ?)',
    (product_name, qty_change, reason, str(reference), datetime.now().strftime('%Y-%m-%d %H:%M:%S'), current_actor()))


def _web_link_secret():
  return (os.environ.get('WEB_LINK_SECRET') or BOT_TOKEN or os.environ.get('FLASK_SECRET_KEY') or str(app.secret_key)).encode('utf-8')


def make_staff_web_url(tg_id):
  """Tenant va Telegram ID ga bog‘langan, 15 daqiqalik imzolangan xodim havolasi."""
  ts = int(time.time())
  tenant_id = _current_tenant_id()
  raw = f'{tenant_id}:{int(tg_id)}:{ts}'.encode('utf-8')
  sig = hmac.new(_web_link_secret(), raw, hashlib.sha256).hexdigest()
  try:
    _c = get_db_connection()
    _u = _c.execute('SELECT role FROM users WHERE tg_id = ?', (int(tg_id),)).fetchone()
    _c.close()
    _role = ((_u['role'] or '').strip().casefold()) if _u else ''
  except Exception:
    _role = ''
  _path = 'agent_app' if ('agent' in _role and 'admin' not in _role) else 'staff_app'
  return f'{WEB_BASE_URL}/{_path}/{int(tg_id)}?{urlencode({"tenant": tenant_id, "ts": ts, "sig": sig})}'


def make_agent_catalog_url(tg_id):
  """Agent katalogi uchun tenantga bog‘langan qisqa muddatli Web App havolasi."""
  ts = int(time.time())
  tenant_id = _current_tenant_id()
  raw = f'{tenant_id}:{int(tg_id)}:{ts}'.encode('utf-8')
  sig = hmac.new(_web_link_secret(), raw, hashlib.sha256).hexdigest()
  return f'{WEB_BASE_URL}/agent_catalog/{int(tg_id)}?{urlencode({"tenant": tenant_id, "ts": ts, "sig": sig})}'


def verify_staff_link(tg_id):
  """Havolani tekshiradi va shu so‘rov uchun tegishli tenant sessiyasini o‘rnatadi."""
  try:
    tenant_id = (request.args.get('tenant') or '').strip()
    ts = int(request.args.get('ts', '0'))
    sig = request.args.get('sig', '')
    if not tenant_id or not sig or abs(int(time.time()) - ts) > 900:
      return False
    expected = hmac.new(_web_link_secret(), f'{tenant_id}:{int(tg_id)}:{ts}'.encode('utf-8'), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(sig, expected):
      return False
    pc = get_platform_connection()
    tenant = pc.execute('SELECT status,subscription_expires_at FROM tenants WHERE id=?', (tenant_id,)).fetchone()
    pc.close()
    if not tenant or tenant['status'] != 'active':
      return False
    expiry = (tenant['subscription_expires_at'] or '').strip()
    if expiry and expiry < datetime.now().strftime('%Y-%m-%d'):
      return False
    if session.get('logged_in') and session.get('tenant_id') != tenant_id:
      session.clear()
    if session.get('xa_owner') and session.get('tenant_id') != tenant_id:
      session.clear()
    session['tenant_id'] = tenant_id
    return True
  except Exception:
    return False


# ===== BULUTGA AVTOMATIK DB ZAXIRASI (SUPABASE STORAGE) =====
# Render diski vaqtinchalik. Shu sabab SQLite bazasi Supabase Storage'ga
# har 5 daqiqada yuklanadi va yangi deployda avtomatik qayta tiklanadi.
SUPABASE_URL = (os.environ.get('SUPABASE_URL') or '').strip().rstrip('/')
SUPABASE_SERVICE_ROLE_KEY = (os.environ.get('SUPABASE_SERVICE_ROLE_KEY') or '').strip()
SUPABASE_BUCKET = (os.environ.get('SUPABASE_BUCKET') or 'xoji-aka-backups').strip()
SUPABASE_DB_OBJECT = 'xoji-aka-clone-v1/schema-template.db'
_db_backup_lock = threading.Lock()


def _supabase_storage_url():
  from urllib.parse import quote
  return f"{SUPABASE_URL}/storage/v1/object/{quote(SUPABASE_BUCKET, safe='')}/{quote(SUPABASE_DB_OBJECT, safe='/')}"


def _supabase_headers(content_type='application/octet-stream'):
  return {
    'apikey': SUPABASE_SERVICE_ROLE_KEY,
    'Authorization': f'Bearer {SUPABASE_SERVICE_ROLE_KEY}',
    'Content-Type': content_type,
    'x-upsert': 'true',
  }


def _supabase_object_url(object_name):
  from urllib.parse import quote
  return f"{SUPABASE_URL}/storage/v1/object/{quote(SUPABASE_BUCKET, safe='')}/{quote(object_name, safe='/')}"


def _cloud_object_missing(exc):
  import json
  try:
    body=json.loads(exc.read(16384).decode('utf-8'))
    message=str(body.get('message','')).strip().lower()
    error=str(body.get('error','')).strip().lower()
    app.logger.warning('Supabase GET HTTP %s; error=%s; message=%s', exc.code, error[:100], message[:250])
    return exc.code in (400,404) and (message in ('object not found','the object was not found') or error in ('nosuchkey','objectnotfound'))
  except Exception:
    return False


def _cloud_platform_absent():
  # GET 400 alone is not proof of absence. Verify through authenticated Storage list.
  import json
  from urllib.parse import quote
  url=f"{SUPABASE_URL}/storage/v1/object/list/{quote(SUPABASE_BUCKET,safe='')}"
  headers=_supabase_headers('application/json'); headers.pop('x-upsert',None)
  payload=json.dumps({'prefix':'xoji-aka-clone-v1','search':'platform.db','limit':100,'offset':0}).encode()
  req=urllib.request.Request(url,data=payload,headers=headers,method='POST')
  try:
    with urllib.request.urlopen(req,timeout=30) as response:
      rows=json.loads(response.read())
  except urllib.error.HTTPError as exc:
    _cloud_object_missing(exc)
    raise RuntimeError('Supabase Storage list failed; check URL, key and bucket') from exc
  if not isinstance(rows,list) or any(not isinstance(r,dict) or 'name' not in r for r in rows) or len(rows)>=100:
    raise RuntimeError('Supabase Storage list response could not be verified')
  return not any(r['name']=='platform.db' for r in rows)

def _restore_named_database(object_name, target_path):
  if not (SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY) or (os.path.exists(target_path) and os.path.getsize(target_path)>0):
    return False
  os.makedirs(os.path.dirname(os.path.abspath(target_path)),exist_ok=True)
  tmp=target_path+'.restore.tmp'
  try:
    req=urllib.request.Request(_supabase_object_url(object_name),headers=_supabase_headers(),method='GET')
    with urllib.request.urlopen(req,timeout=60) as response: data=response.read()
    if not data: raise RuntimeError('Cloud DB is empty')
    with open(tmp,'wb') as f: f.write(data)
    check=sqlite3.connect(tmp)
    try:
      if check.execute('PRAGMA integrity_check').fetchone()[0]!='ok': raise RuntimeError('Cloud DB integrity check failed')
    finally: check.close()
    os.replace(tmp,target_path); app.logger.info('Cloud DB restored: %s',object_name); return True
  except urllib.error.HTTPError as exc:
    missing=_cloud_object_missing(exc)
    if object_name=='xoji-aka-clone-v1/platform.db' and exc.code in (400,404):
      missing=_cloud_platform_absent()
    if missing:
      app.logger.info('Cloud object not found: %s',object_name)
      return False
    app.logger.error('Cloud restore HTTP %s: %s; check Supabase URL, bucket and permissions',exc.code,object_name)
    raise
  except Exception: app.logger.exception('Cloud restore failed: %s',object_name); raise
  finally:
    try:
      if os.path.exists(tmp): os.remove(tmp)
    except OSError: pass


def restore_platform_and_tenants_from_cloud():
  # Avval markaziy reyestr, keyin uning ro‘yxatidagi tenant bazalari tiklanadi.
  _restore_named_database('xoji-aka-clone-v1/platform.db',PLATFORM_DB_NAME)
  if os.path.exists(PLATFORM_DB_NAME):
    try:
      pc=get_platform_connection(); tenants=pc.execute('SELECT id FROM tenants').fetchall(); pc.close()
      for row in tenants:
        tid=row['id']
        path=tenant_db_path(tid)
        _restore_named_database(f'xoji-aka-clone-v1/tenants/{tid}.db',path)
        if not os.path.isfile(path) or os.path.getsize(path)==0:
          raise RuntimeError(f'Registered tenant database missing: {tid}; backup blocked')
    except Exception: app.logger.exception('Tenant bazalarini cloud restore qilishda xato'); raise


_xa_cloud_lock = threading.Lock()
# Fingerprints belong to the last successful upload, not the last attempt.
_xa_backup_hashes = {}
def _xoji_load_hashes():
  import json
  try:
    with open(os.path.join(DATA_DIR, 'uploaded-hashes.json')) as f: return json.load(f)
  except (OSError, ValueError): return {}

def _xoji_save_hashes(values):
  import json
  path=os.path.join(DATA_DIR,'uploaded-hashes.json')
  tmp=path+'.tmp'
  with open(tmp,'w') as f: json.dump(values,f)
  os.replace(tmp,path)


def business_backup_signature(path):
  """Hash logical business data, not SQLite page bytes or audit-only writes."""
  from pathlib import Path
  digest=hashlib.sha256()
  conn=sqlite3.connect(Path(path).resolve().as_uri()+'?mode=ro',uri=True,timeout=30)
  try:
    schema=conn.execute("SELECT type,name,tbl_name,sql FROM sqlite_master WHERE name NOT LIKE 'sqlite_%' ORDER BY type,name").fetchall()
    digest.update(repr(schema).encode('utf-8'))
    for kind,name,_,_ in schema:
      if kind!='table' or name in ('audit_log','sqlite_sequence'):
        continue
      table='"'+name.replace('"','""')+'"'
      digest.update(repr(name).encode('utf-8'))
      for row in sorted(repr(tuple(r)) for r in conn.execute('SELECT * FROM '+table)):
        digest.update(row.encode('utf-8'))
        digest.update(b'\n')
    return 'business-v1:'+digest.hexdigest()
  finally:
    conn.close()


def _xa_snapshot_payload(source_path):
  import tempfile
  if not os.path.isfile(source_path) or os.path.getsize(source_path)==0:
    raise RuntimeError('Backup source missing: '+source_path)
  fd,tmp=tempfile.mkstemp(suffix='.db')
  os.close(fd)
  try:
    src=sqlite3.connect(source_path,timeout=30)
    try:
      dst=sqlite3.connect(tmp,timeout=30)
      try: src.backup(dst)
      finally: dst.close()
    finally: src.close()
    check=sqlite3.connect(tmp)
    try:
      if check.execute('PRAGMA integrity_check').fetchone()[0]!='ok':
        raise RuntimeError('Backup integrity check failed')
    finally: check.close()
    signature=business_backup_signature(tmp)
    with open(tmp,'rb') as f: return f.read(),signature
  finally:
    try: os.remove(tmp)
    except OSError: pass


def _xa_upload_changed(object_name, source_path, force=False):
  payload,digest=_xa_snapshot_payload(source_path)
  if not force and _xa_backup_hashes.get(object_name)==digest:
    return 0
  req=urllib.request.Request(_supabase_object_url(object_name),data=payload,headers=_supabase_headers(),method='POST')
  with urllib.request.urlopen(req,timeout=90) as response: response.read()
  _xa_backup_hashes[object_name]=digest
  _xoji_save_hashes(_xa_backup_hashes)
  app.logger.info('Cloud backup uploaded: %s (%d bayt)',object_name,len(payload))
  return len(payload)


def backup_platform_and_tenants(force=False):
  import fcntl
  with _xa_cloud_lock, open(os.path.join(DATA_DIR,'backup.lock'),'a') as lock:
    fcntl.flock(lock, fcntl.LOCK_EX)
    _xa_backup_hashes.clear()
    _xa_backup_hashes.update(_xoji_load_hashes())
    return _backup_platform_and_tenants_locked(force)


def _backup_platform_and_tenants_locked(force=False):
  if not (SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY): return False
  ok=True
  uploaded=0
  files=[]
  try:
    pc=get_platform_connection()
    try: ids=[r['id'] for r in pc.execute('SELECT id FROM tenants').fetchall()]
    finally: pc.close()
    files=[(f'xoji-aka-clone-v1/tenants/{tid}.db',tenant_db_path(tid)) for tid in ids]
  except Exception:
    app.logger.exception('Tenant backup list failed'); ok=False
  # Tenant files first, registry last; do not publish a registry with missing tenant backups.
  files.append((SUPABASE_DB_OBJECT,DB_NAME))
  for object_name,source_path in files:
    try: uploaded+=_xa_upload_changed(object_name,source_path,force)
    except Exception:
      app.logger.exception('Cloud backup failed: %s',object_name); ok=False
  if ok:
    try: uploaded+=_xa_upload_changed('xoji-aka-clone-v1/platform.db',PLATFORM_DB_NAME,force)
    except Exception:
      app.logger.exception('Platform cloud backup failed'); ok=False
  _v8_health['backup']='OK' if ok else 'XATO'
  if ok and uploaded: _v8_health['backup_at']=datetime.now().isoformat(timespec='seconds')
  if uploaded: app.logger.info('Cloud backup cycle: %d bayt uploaded',uploaded)
  return ok

def restore_database_from_cloud():
  """Mahalliy DB yo‘q bo‘lsa, oxirgi bulut nusxasini xavfsiz tiklaydi."""
  if not (SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY):
    app.logger.warning('Bulut DB zaxirasi sozlanmagan: SUPABASE_URL yoki SUPABASE_SERVICE_ROLE_KEY yo‘q.')
    return False
  if os.path.exists(DB_NAME) and os.path.getsize(DB_NAME) > 0:
    app.logger.info('Mahalliy DB mavjud; bulut nusxasi ustidan yozilmadi.')
    return False
  temp_path = DB_NAME + '.restore.tmp'
  try:
    os.makedirs(os.path.dirname(os.path.abspath(DB_NAME)), exist_ok=True)
    req = urllib.request.Request(_supabase_storage_url(), headers=_supabase_headers(), method='GET')
    with urllib.request.urlopen(req, timeout=60) as response:
      data = response.read()
    if not data:
      raise RuntimeError('Bulutdagi DB fayli bo‘sh.')
    with open(temp_path, 'wb') as f:
      f.write(data)
    check = sqlite3.connect(temp_path)
    try:
      result = check.execute('PRAGMA integrity_check').fetchone()
      if not result or result[0] != 'ok':
        raise RuntimeError(f"Tiklanayotgan DB tekshiruvdan o‘tmadi: {result}")
    finally:
      check.close()
    os.replace(temp_path, DB_NAME)
    app.logger.info('DB Supabase bulut zaxirasidan tiklandi (%s bayt).', len(data))
    return True
  except urllib.error.HTTPError as e:
    if e.code == 404:
      app.logger.info('Supabase bucketda hali DB nusxasi yo‘q; yangi baza yaratiladi.')
    else:
      app.logger.exception('Bulut DB nusxasini olishda HTTP xato: %s', e.code)
    return False
  except Exception:
    app.logger.exception('Bulut DB nusxasini tiklashda xato')
    return False
  finally:
    try:
      if os.path.exists(temp_path): os.remove(temp_path)
    except OSError: pass


def create_database_backup():
  """Check consistent snapshots; upload only changed databases."""
  if not _db_backup_lock.acquire(blocking=False): return False
  try:
    return backup_platform_and_tenants()
  except Exception:
    app.logger.exception('Avtomatik bulut DB zaxirasida xato')
    return False
  finally:
    _db_backup_lock.release()


_backup_scheduler_lock = threading.Lock()
_backup_scheduler_started = False

def backup_scheduler():
  # Gunicorn ostida ham har 5 daqiqada sxema, platforma va tenant nusxasi.
  while True:
    time.sleep(60)
    try:
      create_database_backup()
    except Exception:
      app.logger.exception('Rejali backup siklida xato')

def start_backup_scheduler():
  global _backup_scheduler_started
  with _backup_scheduler_lock:
    if _backup_scheduler_started:
      return
    _backup_scheduler_started = True
    threading.Thread(target=backup_scheduler, daemon=True, name='xa-sales-cloud-backup').start()
# ===== BULUT DB ZAXIRASI TUGADI =====


def init_web_db():
  conn = get_db_connection()
  cursor = conn.cursor()

  cursor.execute('''CREATE TABLE IF NOT EXISTS catalog_items (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      category TEXT DEFAULT 'Boshqa',
      price REAL NOT NULL DEFAULT 0,
      weight TEXT DEFAULT '',
      description TEXT DEFAULT '',
      image_filename TEXT DEFAULT '',
      active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL)''')

  # Aytaylik, agar bu jadval sizda oldinroq boshqacharoq yaratilgan bo'lsa 
  # (category ustuni yo'q bo'lsa), xatolik bermasligi uchun migration ham qo'shib qo'yish mumkin:
  try:
      cursor.execute("ALTER TABLE catalog_items ADD COLUMN category TEXT DEFAULT 'Boshqa'")
  except Exception:
      pass
  try:
      cursor.execute("ALTER TABLE catalog_items ADD COLUMN weight TEXT DEFAULT ''")
  except Exception:
      pass

    
  cursor.execute(
      '''CREATE TABLE IF NOT EXISTS users (tg_id INTEGER PRIMARY KEY, name TEXT, phone TEXT, role TEXT DEFAULT 'pending', territory TEXT DEFAULT '', salary_percent REAL DEFAULT 5)'''
  )
  cursor.execute(
      '''CREATE TABLE IF NOT EXISTS expenses 
                      (id INTEGER PRIMARY KEY AUTOINCREMENT, reason TEXT, amount REAL, date TEXT)'''
  )
  cursor.execute(
      '''CREATE TABLE IF NOT EXISTS incomes 
                      (id INTEGER PRIMARY KEY AUTOINCREMENT, source TEXT, amount REAL, date TEXT)'''
  )
  cursor.execute(
      '''CREATE TABLE IF NOT EXISTS advances 
                      (id INTEGER PRIMARY KEY AUTOINCREMENT, worker_name TEXT, amount REAL, date TEXT)'''
  )
  # Kengaytirilgan xodim va tashrif jadvallari
  cursor.execute('''CREATE TABLE IF NOT EXISTS shop_visits (
      id INTEGER PRIMARY KEY AUTOINCREMENT, shop_id INTEGER NOT NULL,
      shop_name TEXT NOT NULL, agent_name TEXT DEFAULT '', visit_date TEXT NOT NULL,
      next_visit_date TEXT DEFAULT '', note TEXT DEFAULT '', source TEXT DEFAULT 'manual')''')
  cursor.execute('''CREATE TABLE IF NOT EXISTS staff_attendance (
      id INTEGER PRIMARY KEY AUTOINCREMENT, worker_name TEXT NOT NULL,
      work_date TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'Keldi',
      daily_pay REAL DEFAULT 0, note TEXT DEFAULT '', UNIQUE(worker_name, work_date))''')
  cursor.execute('''CREATE TABLE IF NOT EXISTS staff_payments (
      id INTEGER PRIMARY KEY AUTOINCREMENT, worker_name TEXT NOT NULL,
      amount REAL NOT NULL, payment_type TEXT NOT NULL DEFAULT 'Kunlik',
      payment_date TEXT NOT NULL, note TEXT DEFAULT '')''')
  try: cursor.execute("ALTER TABLE advances ADD COLUMN reason TEXT DEFAULT ''")
  except Exception: pass

  cursor.execute(
      '''CREATE TABLE IF NOT EXISTS product_incomes 
                      (id INTEGER PRIMARY KEY AUTOINCREMENT, product_name TEXT, qty REAL, cost_price REAL, date TEXT)'''
  )
  cursor.execute(
      '''CREATE TABLE IF NOT EXISTS orders 
                      (id INTEGER PRIMARY KEY AUTOINCREMENT, shop_name TEXT, agent_name TEXT, items_text TEXT, total_sum REAL, discount REAL DEFAULT 0, status TEXT, date TEXT, price_type TEXT, comment TEXT DEFAULT '', cost_total REAL)'''
  )
  cursor.execute("""CREATE TABLE IF NOT EXISTS stock_movements (
      id INTEGER PRIMARY KEY AUTOINCREMENT, product_name TEXT NOT NULL,
      qty_change REAL NOT NULL, reason TEXT NOT NULL, reference TEXT DEFAULT '',
      date TEXT NOT NULL, actor TEXT DEFAULT 'Tizim')""")
  cursor.execute("""CREATE TABLE IF NOT EXISTS audit_log (
      id INTEGER PRIMARY KEY AUTOINCREMENT, actor TEXT, action TEXT NOT NULL,
      entity TEXT, entity_id TEXT, details TEXT, date TEXT NOT NULL)""")
  cursor.execute(
      '''CREATE TABLE IF NOT EXISTS order_status_history 
                      (id INTEGER PRIMARY KEY AUTOINCREMENT, order_id INTEGER, status TEXT, changed_at TEXT)'''
  )
  cursor.execute(
      '''CREATE TABLE IF NOT EXISTS products 
                      (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE, category TEXT DEFAULT 'Boshqa', stock REAL DEFAULT 0, cost_price REAL DEFAULT 0, optom_price REAL DEFAULT 0, chakana_price REAL DEFAULT 0, agent_percent REAL DEFAULT 5)'''
  )
  cursor.execute(
      '''CREATE TABLE IF NOT EXISTS shops 
                      (id INTEGER PRIMARY KEY AUTOINCREMENT, firm TEXT DEFAULT '', name TEXT UNIQUE, phone TEXT, debt REAL DEFAULT 0, visit_days TEXT, region TEXT DEFAULT '', landmark TEXT DEFAULT '', inventory TEXT DEFAULT '', territory TEXT DEFAULT '')'''
  )
  cursor.execute('''CREATE TABLE IF NOT EXISTS catalog_items (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      price REAL NOT NULL DEFAULT 0,
      description TEXT DEFAULT '',
      image_filename TEXT DEFAULT '',
      active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL)''')
  cursor.execute('''CREATE TABLE IF NOT EXISTS catalog_categories (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL UNIQUE,
      sort_order INTEGER NOT NULL DEFAULT 0)''')
  cursor.execute('''CREATE TABLE IF NOT EXISTS order_payments (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      order_id INTEGER NOT NULL,
      shop_name TEXT NOT NULL,
      amount REAL NOT NULL,
      payment_date TEXT NOT NULL,
      actor TEXT DEFAULT 'Tizim',
      note TEXT DEFAULT '')''')
  cursor.execute(
      '''CREATE TABLE IF NOT EXISTS payment_requests 
                      (id INTEGER PRIMARY KEY AUTOINCREMENT, shop_name TEXT, ekspeditor_name TEXT, amount REAL, status TEXT DEFAULT 'pending', date TEXT)'''
  )

  migrations = [
      (
          "ALTER TABLE products ADD COLUMN category TEXT DEFAULT 'Boshqa'",
          "category",
      ),
      ("ALTER TABLE products ADD COLUMN cost_price REAL DEFAULT 0", "cost_price"),
      (
          "ALTER TABLE products ADD COLUMN optom_price REAL DEFAULT 0",
          "optom_price",
      ),
      (
          "ALTER TABLE products ADD COLUMN chakana_price REAL DEFAULT 0",
          "chakana_price",
      ),
      ("ALTER TABLE products ADD COLUMN stock REAL DEFAULT 0", "stock"),
      ("ALTER TABLE products ADD COLUMN agent_percent REAL DEFAULT 5", "agent_percent"),
      ("ALTER TABLE shops ADD COLUMN visit_days TEXT DEFAULT ''", "visit_days"),
      ("ALTER TABLE shops ADD COLUMN region TEXT DEFAULT ''", "region"),
      ("ALTER TABLE shops ADD COLUMN landmark TEXT DEFAULT ''", "landmark"),
      ("ALTER TABLE shops ADD COLUMN inventory TEXT DEFAULT ''", "inventory"),
      ("ALTER TABLE shops ADD COLUMN territory TEXT DEFAULT ''", "territory"),
      ("ALTER TABLE shops ADD COLUMN firm TEXT DEFAULT ''", "firm"),
      ("ALTER TABLE shops ADD COLUMN last_visit TEXT DEFAULT ''", "last_visit"),
      ("ALTER TABLE shops ADD COLUMN next_visit_date TEXT DEFAULT ''", "next_visit_date"),
      ("ALTER TABLE users ADD COLUMN can_add_shop INTEGER NOT NULL DEFAULT 0", "can_add_shop"),
      ("ALTER TABLE users ADD COLUMN territory TEXT DEFAULT ''", "territory"),
      ("ALTER TABLE users ADD COLUMN salary_percent REAL DEFAULT 5", "salary_percent"),
      ("ALTER TABLE orders ADD COLUMN discount REAL DEFAULT 0", "discount"),
      ("ALTER TABLE orders ADD COLUMN price_type TEXT", "price_type"),
      ("ALTER TABLE orders ADD COLUMN comment TEXT DEFAULT ''", "comment"),
      ("ALTER TABLE orders ADD COLUMN cost_total REAL", "cost_total"),
  ]

  for query, col in migrations:
    try:
      cursor.execute(query)
    except:
      pass

  # Yangi kompaniya bo'sh ochiladi: admin, xodim, do'kon va mahsulotlar
  # faqat kompaniya egasi/admini web dastur ichidan qo'shadi.
  ensure_business_plus_schema(conn)
  conn.commit()
  conn.close()

def create_excel_invoice(
    order_id, shop_name, agent_name, date_str, price_type, cart_items, comment='', discount=0, output_dir=None
):
  """A4 portretda yonma-yon joylashgan ikki bir xil nakladnoy nusxasi."""
  wb = Workbook()
  ws = wb.active
  ws.title = f'Nakladnoy_{order_id}'
  ws.sheet_view.showGridLines = False

  title_font = Font(name='Arial', size=9, bold=True)
  header_font = Font(name='Arial', size=7, bold=True, color='FFFFFF')
  body_font = Font(name='Arial', size=7)
  bold_font = Font(name='Arial', size=7, bold=True)
  header_fill = PatternFill(start_color='1F497D', end_color='1F497D', fill_type='solid')
  total_fill = PatternFill(start_color='DCE6F1', end_color='DCE6F1', fill_type='solid')
  thin_border = Border(
      left=Side(style='thin', color='808080'),
      right=Side(style='thin', color='808080'),
      top=Side(style='thin', color='808080'),
      bottom=Side(style='thin', color='808080'),
  )

  copies = [(1, 5, '1-NUSXA'), (7, 11, '2-NUSXA')]
  max_row = 1
  for start_col, end_col, copy_label in copies:
    ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
    title = ws.cell(row=1, column=start_col, value=f'Xoji Aka — NAKLADNOY #{order_id} ({copy_label})')
    title.font = title_font
    title.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=end_col)
    meta = ws.cell(row=2, column=start_col,
      value=f"Do‘kon: {shop_name} | Agent: {agent_name}\\nSana: {date_str} | Narx turi: {price_type}")
    meta.font = body_font
    meta.alignment = Alignment(vertical='center', wrap_text=True)

    if comment:
      ws.merge_cells(start_row=3, start_column=start_col, end_row=3, end_column=end_col)
      c = ws.cell(row=3, column=start_col, value=f'Izoh: {comment}')
      c.font = body_font
      c.alignment = Alignment(wrap_text=True, vertical='center')
    header_row = 4 if comment else 3
    headers = ['№', 'Mahsulot', 'Soni', 'Narxi', 'Jami']
    for offset, heading in enumerate(headers):
      cell = ws.cell(row=header_row, column=start_col + offset, value=heading)
      cell.font = header_font
      cell.fill = header_fill
      cell.alignment = Alignment(horizontal='center', vertical='center')
      cell.border = thin_border

    row_num = header_row + 1
    total_sum = 0.0
    for idx, item in enumerate(cart_items, 1):
      qty = safe_number(item.get('qty', 0))
      price = safe_number(item.get('price', 0))
      amount = qty * price
      total_sum += amount
      values = [idx, item.get('name', ''), qty, price, amount]
      for offset, value in enumerate(values):
        cell = ws.cell(row=row_num, column=start_col + offset, value=value)
        cell.font = body_font
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='right' if offset in (0,2,3,4) else 'left',
                                   vertical='center', wrap_text=True)
        if offset in (3,4):
          cell.number_format = '#,##0'
      row_num += 1

    if discount:
      ws.cell(row=row_num,column=start_col+1,value='Chegirma')
      ws.cell(row=row_num,column=start_col+4,value=discount)
      row_num += 1
      total_sum -= discount
    ws.merge_cells(start_row=row_num, start_column=start_col, end_row=row_num, end_column=start_col+3)
    total_label = ws.cell(row=row_num, column=start_col, value='ITOGO:')
    total_label.font = bold_font
    total_label.fill = total_fill
    total_label.alignment = Alignment(horizontal='right')
    total_val = ws.cell(row=row_num, column=start_col+4, value=total_sum)
    total_val.font = bold_font
    total_val.fill = total_fill
    total_val.number_format = '#,##0'
    total_val.alignment = Alignment(horizontal='right')
    for col in range(start_col, end_col+1):
      ws.cell(row=row_num, column=col).border = thin_border
      ws.cell(row=row_num, column=col).fill = total_fill

    row_num += 2
    ws.merge_cells(start_row=row_num, start_column=start_col, end_row=row_num, end_column=start_col+1)
    ws.cell(row=row_num, column=start_col, value='Topshirdim: ______').font = body_font
    ws.merge_cells(start_row=row_num, start_column=start_col+2, end_row=row_num, end_column=end_col)
    ws.cell(row=row_num, column=start_col+2, value='Qabul qildim: ______').font = body_font
    max_row = max(max_row, row_num)

  # Har bir nusxa sahifaning yarmiga sig‘ishi uchun ikki nusxa yonma-yon.
  widths = [4, 17, 7, 9, 10]
  for start_col, _, _ in copies:
    for offset, width in enumerate(widths):
      ws.column_dimensions[get_column_letter(start_col + offset)].width = width
  ws.column_dimensions['F'].width = 2
  ws.row_dimensions[1].height = 20
  ws.row_dimensions[2].height = 28
  if comment:
    ws.row_dimensions[3].height = 20
  ws.page_setup.paperSize = ws.PAPERSIZE_A4
  ws.page_setup.orientation = 'portrait'
  ws.page_setup.fitToWidth = 1
  ws.page_setup.fitToHeight = 0
  ws.sheet_properties.pageSetUpPr.fitToPage = True
  ws.page_margins.left = 0.12
  ws.page_margins.right = 0.12
  ws.page_margins.top = 0.18
  ws.page_margins.bottom = 0.18
  ws.print_area = f'A1:K{max_row}'
  ws.sheet_properties.pageSetUpPr.autoPageBreaks = False

  file_name = f'Nakladnoy_{order_id}.xlsx'
  if output_dir:
    file_name = os.path.join(output_dir, file_name)
  wb.save(file_name)
  return file_name


def _v8_queue_conn(tid):
    path=tenant_db_path(tid)
    if not os.path.isfile(path): raise RuntimeError('Tenant DB missing')
    c=sqlite3.connect(path,timeout=30)
    c.row_factory=sqlite3.Row
    c.execute("CREATE TABLE IF NOT EXISTS xa_notify_queue (id INTEGER PRIMARY KEY, order_id INTEGER, payload TEXT NOT NULL, target INTEGER NOT NULL DEFAULT 0, part TEXT NOT NULL, status TEXT DEFAULT 'pending', attempts INTEGER DEFAULT 0, next_at REAL DEFAULT 0, error TEXT DEFAULT '', UNIQUE(order_id,target,part))")
    return c

_v8_notify_lock=threading.Lock()

def notify_new_order(order_id, shop_name, agent_name, date_str, price_type, items, comment, total, discount=0, shop_info=None):
    import json
    tid=_current_tenant_id()
    if not tid: app.logger.error('Notification tenant missing'); return
    payload=json.dumps(dict(order_id=order_id,shop_name=shop_name,agent_name=agent_name,date_str=date_str,price_type=price_type,items=items,comment=comment,total=total,discount=discount,shop_info=shop_info or {}),ensure_ascii=False,default=str)
    try:
        with _v8_queue_conn(tid) as c:
            c.execute("INSERT OR IGNORE INTO xa_notify_queue(order_id,payload,part) VALUES(?,?,'setup')",(order_id,payload))
    except Exception: app.logger.exception('Notification queue write failed')

def _v8_process_notifications(tid):
    import json, tempfile
    row=_tenant_telegram_row(tid)
    with _v8_queue_conn(tid) as c:
        jobs=c.execute("SELECT * FROM xa_notify_queue WHERE status='pending' AND next_at<=? ORDER BY id LIMIT 30",(time.time(),)).fetchall()
        for j in jobs:
            try:
                if not row or not row['enabled']: raise RuntimeError('Bot sozlanmagan')
                targets=list(dict.fromkeys(int(row[k]) for k in ('admin_tg_id','sex_group_id') if row[k]))
                if not targets: raise RuntimeError('Chat ID sozlanmagan')
                p=json.loads(j['payload']); oid=j['order_id']
                if j['part']=='setup':
                    info=p['shop_info']; msg='\n'.join([f'📝 YANGI BUYURTMA #{oid}',f"Do‘kon: {p['shop_name']}",f"Agent: {p['agent_name']}",f"Sana: {p['date_str']}",f"Orientir: {info.get('landmark') or '—'}",f"Telefon: {info.get('phone') or '—'}",f"Izoh: {p['comment']}",f"Jami: {p['total']}"]+[f"{i['name']} — {i['qty']} x {i['price']}" for i in p['items']])
                    for target in targets:
                        for pos in range(0,len(msg),3500):
                            c.execute('INSERT OR IGNORE INTO xa_notify_queue(order_id,payload,target,part) VALUES(?,?,?,?)',(oid,json.dumps({'text':msg[pos:pos+3500]},ensure_ascii=False),target,'text:'+str(pos)))
                        c.execute('INSERT OR IGNORE INTO xa_notify_queue(order_id,payload,target,part) VALUES(?,?,?,?)',(oid,j['payload'],target,'excel'))
                else:
                    real=_tenant_bots.get(tid) or telebot.TeleBot(_decrypt_bot_token(row['bot_token_enc']),threaded=False)
                    if j['part'].startswith('text:'): real.send_message(j['target'],p['text'],parse_mode=None)
                    else:
                        with tempfile.TemporaryDirectory() as tmp:
                            path=create_excel_invoice(oid,p['shop_name'],p['agent_name'],p['date_str'],p['price_type'],p['items'],p['comment'],discount=p['discount'],output_dir=tmp)
                            with open(path,'rb') as doc: real.send_document(j['target'],doc,caption=f'📄 Nakladnoy #{oid}')
                c.execute("UPDATE xa_notify_queue SET status='sent',error='' WHERE id=?",(j['id'],))
            except Exception as exc:
                c.execute('UPDATE xa_notify_queue SET attempts=attempts+1,next_at=?,error=? WHERE id=?',(time.time()+min(900,15*2**min(j['attempts'],6)),type(exc).__name__,j['id']))
            c.commit()

def _v8_notification_worker():
    while True:
        try:
            with get_platform_connection() as c: ids=[r['id'] for r in c.execute('SELECT id FROM tenants')]
            for tid in ids:
                try: _v8_process_notifications(tid)
                except Exception: app.logger.exception('Notification worker tenant failed: %s',tid)
        except Exception: app.logger.exception('Notification worker failed')
        time.sleep(10)


def create_excel_sex_income(income_id, staff_name, date_str, cart_items):
  wb = Workbook()
  ws = wb.active
  ws.title = f'Sex_Kirim_{income_id}'
  ws.sheet_view.showGridLines = True

  title_font = Font(name='Arial', size=16, bold=True)
  header_font = Font(name='Arial', size=11, bold=True, color='FFFFFF')
  bold_font = Font(name='Arial', size=11, bold=True)
  header_fill = PatternFill(
      start_color='006100', end_color='006100', fill_type='solid'
  )
  total_fill = PatternFill(
      start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'
  )
  thin_border = Border(
      left=Side(style='thin', color='B0B0B0'),
      right=Side(style='thin', color='B0B0B0'),
      top=Side(style='thin', color='B0B0B0'),
      bottom=Side(style='thin', color='B0B0B0'),
  )

  ws.merge_cells('A1:D1')
  ws['A1'] = '🏭 SEXGA MAHSULOT KIRIM (SKLAD)'
  ws['A1'].font = title_font
  ws['A1'].alignment = Alignment(horizontal='center')

  ws['A3'] = f'Kirim ID: #{income_id}'
  ws['A3'].font = bold_font
  ws['C3'] = f'Sana: {date_str}'
  ws['A4'] = f'Mas’ul xodim: {staff_name}'

  headers = ['№', 'Mahsulot nomi', "Miqdori (Soni/Kg)"]
  for col_num, header_title in enumerate(headers, 1):
    cell = ws.cell(row=6, column=col_num, value=header_title)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = thin_border

  row_num = 7
  total_qty = 0
  for idx, item in enumerate(cart_items, 1):
    ws.cell(row=row_num, column=1, value=idx).alignment = Alignment(
        horizontal='center'
    )
    ws.cell(row=row_num, column=2, value=item['name']).alignment = Alignment(
        horizontal='left'
    )
    ws.cell(row=row_num, column=3, value=item['qty']).alignment = Alignment(
        horizontal='right'
    )
    total_qty += item['qty']
    ws.cell(row=row_num, column=3).number_format = '#,##0.##'
    for col in range(1, 4):
      ws.cell(row=row_num, column=col).border = thin_border
    row_num += 1

  ws.merge_cells(
      start_row=row_num, start_column=1, end_row=row_num, end_column=2
  )
  ws.cell(row=row_num, column=1, value='JAMI QO\'SHILGAN MIQDOR:').alignment = (
      Alignment(horizontal='right')
  )
  ws.cell(row=row_num, column=1).font = bold_font
  total_val = ws.cell(row=row_num, column=3, value=total_qty)
  total_val.font = bold_font
  total_val.number_format = '#,##0.##'
  for col in range(1, 4):
    ws.cell(row=row_num, column=col).fill = total_fill
    ws.cell(row=row_num, column=col).border = thin_border

  file_name = f'Sex_Kirim_{income_id}.xlsx'
  wb.save(file_name)
  return file_name


def get_main_menu(role):
  markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
  if role == 'admin' or 'admin' in (role or '').lower():
    markup.row(
        types.KeyboardButton('📦 Sklad & Mahsulotlar'),
        types.KeyboardButton('📊 Kunlik Hisobot'),
    )
    markup.row(
        types.KeyboardButton('👥 Agentlar boshqaruvi'),
        types.KeyboardButton("🏪 AKB (Do'konlar & Qarz)"),
    )
    markup.row(types.KeyboardButton('💳 Qarzdorlik boshqaruvi'), types.KeyboardButton('📥 Kirim qo‘shish'))
  elif role == 'agent':
    markup.row(
        types.KeyboardButton('🛒 Yangi Buyurtma Urish'),
        types.KeyboardButton('📊 Oylik hisobim'),
    )
    markup.row(
        types.KeyboardButton('📜 Mening Buyurtmalarim'),
        types.KeyboardButton("📊 Do'konlar qarzi"),
    )
    markup.row(
        types.KeyboardButton("📋 Status (Yetkazilmaganlar)"),
    )
    markup.row(types.KeyboardButton('🌐 Web kabinetim'), types.KeyboardButton('🖼 Mahsulotlar katalogi'))
    markup.row(types.KeyboardButton('🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)'))
  elif role == 'sex':
    markup.row(
        types.KeyboardButton('📦 Skladga Mahsulot Kirim Qilish'),
        types.KeyboardButton('📋 Ombordagi Qoldiqlar'),
    )
    markup.row(types.KeyboardButton('🌐 Web kabinetim'))
    markup.row(types.KeyboardButton('🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)'))
  elif role == 'zavsklad':
    markup.row(
        types.KeyboardButton('📦 Yig‘ilgan Yaxlit Buyurtmalar'),
        types.KeyboardButton('📋 Ombordagi Qoldiqlar'),
    )
    markup.row(types.KeyboardButton('🌐 Web kabinetim'))
    markup.row(types.KeyboardButton('🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)'))
  elif role == 'ekspeditor':
    markup.row(
        types.KeyboardButton('🚚 Yetkazilishi Kerak Buyurtmalar'),
        types.KeyboardButton('📜 Yetkazilgan Buyurtmalar Tarixi'),
    )
    markup.row(
        types.KeyboardButton("💰 Qarz/To'lov yozish (Ekspeditor)"),
        types.KeyboardButton("📊 Do'konlar qarzi"),
    )
    markup.row(types.KeyboardButton('🌐 Web kabinetim'))
    markup.row(
        types.KeyboardButton("📋 Status (Yetkazilmaganlar)"),
    )
    markup.row(types.KeyboardButton('🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)'))
  else:
    markup.add(types.KeyboardButton("📝 Ro'yxatdan o'tish"), types.KeyboardButton("🏪 Men do‘konchiman"))
  return markup


# Telegram-only customer ordering (tenant scoped)
def xa_shop_schema(c):
    c.execute('CREATE TABLE IF NOT EXISTS xa_tg_shops(tg_id INTEGER PRIMARY KEY,name TEXT,phone TEXT,shop_label TEXT,shop_id INTEGER,agent_id INTEGER,status TEXT NOT NULL DEFAULT "pending")')
    c.execute('CREATE TABLE IF NOT EXISTS xa_tg_cart(tg_id INTEGER,pid INTEGER,qty REAL,PRIMARY KEY(tg_id,pid))')
    c.execute('CREATE TABLE IF NOT EXISTS xa_tg_requests(id INTEGER PRIMARY KEY,tg_id INTEGER,shop_id INTEGER,agent_id INTEGER,items TEXT,status TEXT DEFAULT "pending",order_id INTEGER,created TEXT)')
    c.commit()

def xa_shop_menu():
    k=types.ReplyKeyboardMarkup(resize_keyboard=True)
    for x in ['🛍 Do‘kon katalogi','🧺 Savatcham','📨 Buyurtmani yuborish','📋 Do‘kon buyurtmalarim','💰 Qarzdorligim','☎️ Agentim']:
        k.add(types.KeyboardButton(x))
    return k

def xa_shop_start(m):
    if m.chat.type!='private': return False
    c=get_db_connection()
    try:
        xa_shop_schema(c)
        r=c.execute('SELECT * FROM xa_tg_shops WHERE tg_id=?',(m.from_user.id,)).fetchone()
        if r:
            bot.send_message(m.chat.id,'Do‘konchi kabineti' if r['status']=='active' else 'Holat: '+r['status'],reply_markup=xa_shop_menu() if r['status']=='active' else types.ReplyKeyboardRemove()); return True
        return False
    finally: c.close()

@bot.message_handler(func=lambda m: m.text=='🏪 Men do‘konchiman')
def xa_shop_register(m):
    if m.chat.type!='private': return
    if xa_shop_start(m): return
    c=get_db_connection()
    try:
        if c.execute('SELECT 1 FROM users WHERE tg_id=?',(m.from_user.id,)).fetchone(): return bot.send_message(m.chat.id,'Xodim hisobi mavjud. Admin bilan bog‘laning.')
    finally: c.close()
    msg=bot.send_message(m.chat.id,'Ism, telefon va do‘kon nomini | bilan ajratib yozing. Masalan: Ali | +998901234567 | Market')
    bot.register_next_step_handler(msg,xa_shop_register_save)

def xa_shop_register_save(m):
    if m.chat.type!='private': return
    parts=(m.text or '').split('|')
    if len(parts)!=3 or not all(x.strip() for x in parts) or not xa_phone_key(parts[1]): return bot.send_message(m.chat.id,'Ma’lumot xato. /start orqali qayta urinib ko‘ring.')
    c=get_db_connection()
    try:
        xa_shop_schema(c)
        if c.execute('SELECT 1 FROM users WHERE tg_id=?',(m.from_user.id,)).fetchone(): return
        c.execute('INSERT OR IGNORE INTO xa_tg_shops(tg_id,name,phone,shop_label) VALUES(?,?,?,?)',(m.from_user.id,*[x.strip()[:150] for x in parts])); c.commit()
    finally: c.close()
    bot.send_message(m.chat.id,'So‘rov web adminga yuborildi. Tasdiqdan keyin /start bosing.')

@bot.message_handler(func=lambda m: bool(m.text) and (m.text.startswith('/savatcha ') or m.text in ['🛍 Do‘kon katalogi','🧺 Savatcham','📨 Buyurtmani yuborish','📋 Do‘kon buyurtmalarim','💰 Qarzdorligim','☎️ Agentim']))
def xa_shop_action(m):
    if m.chat.type!='private': return
    tid=getattr(_bot_context,'tenant_id',None)
    if not tid or not {'clients','catalog','orders','inventory'}.issubset(xa_modules(xa_tenant(tid))): return
    c=get_db_connection(); uid=m.from_user.id
    try:
        xa_shop_schema(c); c.execute('BEGIN IMMEDIATE')
        a=c.execute('SELECT * FROM xa_tg_shops WHERE tg_id=? AND status="active"',(uid,)).fetchone()
        if not a: return bot.send_message(m.chat.id,'Avval admin tasdig‘i kerak.')
        sh=c.execute('SELECT * FROM shops WHERE id=?',(a['shop_id'],)).fetchone()
        if not sh: return bot.send_message(m.chat.id,'Do‘kon biriktirilmagan.')
        t=m.text
        if t in ['🛍 Do‘kon katalogi','🧺 Savatcham','📨 Buyurtmani yuborish']:
            mode='catalog' if t=='🛍 Do‘kon katalogi' else 'cart'
            k=types.InlineKeyboardMarkup()
            k.add(types.InlineKeyboardButton('🛒 Ochish',web_app=types.WebAppInfo(url=WEB_BASE_URL+'/tg-shop-catalog/'+tid+'?mode='+mode)))
            c.commit()
            return bot.send_message(m.chat.id,'Rasmli katalog yoki savatchani oching:',reply_markup=k)
        elif t.startswith('/savatcha '):
            try:
                _,pid,q=t.split(); pid=int(pid); q=float(q)
                if not math.isfinite(q) or not 0<=q<=1000000: raise ValueError()
                p=c.execute('SELECT * FROM products WHERE id=?',(pid,)).fetchone()
                if not p or q>p['stock']: raise ValueError()
            except (ValueError,TypeError): return bot.send_message(m.chat.id,'Mahsulot yoki miqdor xato.')
            if q: c.execute('INSERT INTO xa_tg_cart VALUES(?,?,?) ON CONFLICT(tg_id,pid) DO UPDATE SET qty=excluded.qty',(uid,pid,q))
            else: c.execute('DELETE FROM xa_tg_cart WHERE tg_id=? AND pid=?',(uid,pid))
            out='Savatcha yangilandi.'
        elif t in ['🧺 Savatcham','📨 Buyurtmani yuborish']:
            rows=c.execute('SELECT k.pid,k.qty,p.name,p.optom_price,p.stock FROM xa_tg_cart k LEFT JOIN products p ON p.id=k.pid WHERE k.tg_id=?',(uid,)).fetchall()
            if not rows: return bot.send_message(m.chat.id,'Savatcha bo‘sh.')
            if any(not p['name'] or p['qty']>p['stock'] for p in rows): return bot.send_message(m.chat.id,'Qoldiq o‘zgargan. Savatchani yangilang.')
            if t=='🧺 Savatcham': out='\n'.join(f"{p['name']} × {p['qty']:g} = {p['qty']*p['optom_price']:,.0f}" for p in rows)+'\nJami: '+format(sum(p['qty']*p['optom_price'] for p in rows),',.0f')
            else:
                oid=c.execute('INSERT INTO xa_tg_requests(tg_id,shop_id,agent_id,items,created) VALUES(?,?,?,?,?)',(uid,sh['id'],a['agent_id'],json.dumps([dict(p) for p in rows]),datetime.now().isoformat(timespec='minutes'))).lastrowid
                c.execute('DELETE FROM xa_tg_cart WHERE tg_id=?',(uid,)); out=f'So‘rov #{oid} yuborildi. Admin tasdig‘i kutilmoqda.'
        elif t=='💰 Qarzdorligim': out=f"Qarzdorlik: {sh['debt']:,.0f} so‘m"
        elif t=='☎️ Agentim':
            u=c.execute('SELECT name,phone FROM users WHERE tg_id=?',(a['agent_id'],)).fetchone(); out=f"{u['name']} — {u['phone']}" if u else 'Agent biriktirilmagan.'
        else:
            rows=c.execute('SELECT r.id,r.status,o.status AS order_status FROM xa_tg_requests r LEFT JOIN orders o ON o.id=r.order_id WHERE r.tg_id=? ORDER BY r.id DESC LIMIT 20',(uid,)).fetchall(); out='\n'.join(f"#{r['id']} — {r['order_status'] or r['status']}" for r in rows) or 'Buyurtma yo‘q.'
        c.commit(); bot.send_message(m.chat.id,out[:4000])
    finally: c.close()

import json


@app.route('/tg-shop-catalog/<tid>', methods=['GET','POST'])
def xa_shop_catalog(tid):
    from flask import g, jsonify
    from urllib.parse import parse_qsl
    t=xa_tenant(tid)
    if not xa_active(t) or not {'clients','catalog','orders','inventory','telegram'}.issubset(xa_modules(t)): abort(403)
    if request.method=='GET':
        return render_template_string(XA_SHOP_CATALOG_HTML)
    data=request.get_json(silent=True) or {}
    try:
        pairs=dict(parse_qsl(data.get('initData',''),strict_parsing=True))
        supplied=pairs.pop('hash'); row=_tenant_telegram_row(tid)
        if not row or not row['enabled']: abort(403)
        key=hmac.new(b'WebAppData',_decrypt_bot_token(row['bot_token_enc']).encode(),hashlib.sha256).digest()
        expected=hmac.new(key,'\n'.join(k+'='+v for k,v in sorted(pairs.items())).encode(),hashlib.sha256).hexdigest()
        if not hmac.compare_digest(supplied,expected) or abs(time.time()-int(pairs['auth_date']))>86400: abort(403)
        uid=int(json.loads(pairs['user'])['id'])
    except (ValueError,KeyError,TypeError): abort(403)
    g.xa_public_tenant=tid
    c=get_db_connection()
    try:
        xa_shop_schema(c); c.execute('BEGIN IMMEDIATE')
        a=c.execute('SELECT * FROM xa_tg_shops WHERE tg_id=? AND status="active"',(uid,)).fetchone()
        if not a or not c.execute('SELECT 1 FROM shops WHERE id=?',(a['shop_id'],)).fetchone(): abort(403)
        products=[]
        for r in c.execute('SELECT p.id,p.name,p.optom_price,p.stock,k.image_filename,k.category,k.weight FROM products p LEFT JOIN catalog_items k ON k.id=(SELECT MIN(id) FROM catalog_items WHERE active=1 AND product_id=p.id) ORDER BY k.category,p.name'):
            d=dict(r); im=d.pop('image_filename') or ''; d['image']=im if im.startswith('https://') else (url_for('catalog_image',filename=os.path.basename(im)) if im else ''); products.append(d)
        if data.get('action') in ('submit','save'):
            cart=data.get('cart'); items=[]; lookup={p['id']:p for p in products}
            if not isinstance(cart,dict) or (not cart and data.get('action')=='submit'): return jsonify(error='Savatcha bo‘sh'),400
            for pid,q in cart.items():
                try: p=lookup[int(pid)]; q=float(q)
                except (KeyError,ValueError,TypeError): return jsonify(error='Mahsulot mavjud emas'),400
                if not math.isfinite(q) or not 0<q<=min(p['stock'],1000000): return jsonify(error='Miqdor yoki qoldiq xato'),400
                items.append(dict(pid=p['id'],qty=q,name=p['name'],optom_price=p['optom_price'],stock=p['stock']))
            if data.get('action')=='save':
                c.execute('DELETE FROM xa_tg_cart WHERE tg_id=?',(uid,))
                c.executemany('INSERT INTO xa_tg_cart VALUES(?,?,?)',[(uid,p['pid'],p['qty']) for p in items]); c.commit(); return jsonify(ok=True)
            oid=c.execute('INSERT INTO xa_tg_requests(tg_id,shop_id,agent_id,items,created) VALUES(?,?,?,?,?)',(uid,a['shop_id'],a['agent_id'],json.dumps(items),datetime.now().isoformat(timespec='minutes'))).lastrowid
            c.execute('DELETE FROM xa_tg_cart WHERE tg_id=?',(uid,)); c.commit(); return jsonify(order_id=oid)
        cart={str(r['pid']):r['qty'] for r in c.execute('SELECT pid,qty FROM xa_tg_cart WHERE tg_id=?',(uid,))}
        return jsonify(products=products,cart=cart)
    finally: c.close()

XA_SHOP_CATALOG_HTML = r"""<!doctype html><html lang="uz"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><script src="https://telegram.org/js/telegram-web-app.js"></script><style>body{font:15px system-ui;background:#f1f5f4;color:#16372e;margin:0;padding:14px 14px 165px}h2{margin:8px 0}input,button{font:inherit;padding:10px;border:1px solid #ccc;border-radius:9px}button{background:#17634e;color:white;border:0}#grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}.item{background:white;border-radius:12px;padding:10px;overflow:hidden}.item img{width:100%;aspect-ratio:1;object-fit:contain;background:#fafafa}.qty{display:flex;justify-content:space-between;align-items:center;margin-top:10px}footer{position:fixed;bottom:0;left:0;right:0;background:white;padding:12px;box-shadow:0 -2px 12px #0002}footer button{width:100%;margin-top:6px}#search{box-sizing:border-box;width:100%;margin:12px 0}</style><h2>Xoji Aka · Katalog</h2><input id="search" placeholder="Mahsulot qidirish"><button id="toggle">Savatchani ko‘rish</button><p id="msg"></p><div id="grid"></div><footer><strong id="total"></strong><button id="save">Savatchani saqlash</button><button id="send">Buyurtmani yuborish</button></footer><script>
const tg=window.Telegram?.WebApp; tg?.ready();tg?.expand();let products=[],cart={},only=new URLSearchParams(location.search).get("mode")==="cart",busy=false;const $=id=>document.getElementById(id);const money=n=>n.toLocaleString('uz-UZ')+' so‘m';async function api(action){let r=await fetch(location.pathname,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({initData:tg?.initData||'',action,cart})});if(!r.ok){let d=await r.json().catch(()=>({}));throw Error(d.error||'Telegram botdan qayta oching.');}return r.json()}
function draw(){let grid=$('grid');grid.replaceChildren();for(const p of products){let q=cart[p.id]||0;if(only?!q:!p.name.toLowerCase().includes($('search').value.toLowerCase()))continue;let el=document.createElement('div');el.className='item';if(p.image){let im=document.createElement('img');im.src=p.image;im.alt=p.name;el.append(im)}let name=document.createElement('strong');name.textContent=p.name;el.append(name);let price=document.createElement('div');price.textContent=money(p.optom_price)+(p.weight?' · '+p.weight:'');el.append(price);let bar=document.createElement('div');bar.className='qty';for(const delta of [-1,0,1]){let b=document.createElement(delta?'button':'input');if(!delta){b.type='number';b.min=0;b.max=p.stock;b.step='any';b.value=q;b.style.width='55px';b.onchange=()=>{let n=Number(b.value);if(!Number.isFinite(n)||n<0||n>p.stock){b.value=q;return}if(n)cart[p.id]=n;else delete cart[p.id];draw()}}else b.textContent=delta<0?'−':'+';if(delta)b.onclick=()=>{if(busy)return;let n=Math.max(0,Math.min(p.stock,q+delta));if(n)cart[p.id]=n;else delete cart[p.id];draw()};bar.append(b)}el.append(bar);grid.append(el)}$('total').textContent='Jami: '+money(products.reduce((n,p)=>n+(cart[p.id]||0)*p.optom_price,0));$('save').disabled=busy;$('send').disabled=busy||!Object.keys(cart).length}
$('save').onclick=async()=>{if(busy)return;busy=true;try{await api('save');$('msg').textContent='Savatcha saqlandi.'}catch(e){$('msg').textContent=e.message}finally{busy=false;draw()}};$('toggle').textContent=only?'Katalogga qaytish':'Savatchani ko‘rish';$('search').oninput=draw;$('toggle').onclick=()=>{only=!only;$('toggle').textContent=only?'Katalogga qaytish':'Savatchani ko‘rish';draw()};$('send').onclick=async()=>{if(busy||!confirm('Buyurtmani yuborasizmi?'))return;busy=true;draw();try{let d=await api('submit');cart={};$('msg').textContent='Buyurtma #'+d.order_id+' yuborildi. Admin tasdig‘i kutilmoqda.'}catch(e){$('msg').textContent=e.message}finally{busy=false;draw()}};api('load').then(d=>{products=d.products;cart=d.cart;if(!products.length)$('msg').textContent='Mahsulotlar bazasi bo‘sh.';draw()}).catch(e=>{$('msg').textContent=e.message;$('send').disabled=true;$('save').disabled=true});</script></html>"""

@app.route('/tg-shop-admin',methods=['GET','POST'])
def xa_tg_shop_admin():
    if not session.get('logged_in') or session.get('role')!='admin' or not session.get('tenant_id'): abort(403)
    tid=session['tenant_id']; t=xa_tenant(tid)
    if not xa_active(t) or not {'clients','orders','catalog','inventory','telegram'}.issubset(xa_modules(t)): abort(403)
    c=get_db_connection()
    try:
        xa_shop_schema(c)
        if request.method=='POST':
            xa_pro_post(); c.execute('BEGIN IMMEDIATE'); action=request.form.get('action'); rid=int(request.form['id'])
            if action=='bind':
                sid=int(request.form['shop']); aid=int(request.form['agent']); sh=c.execute('SELECT * FROM shops WHERE id=?',(sid,)).fetchone(); u=c.execute("SELECT * FROM users WHERE tg_id=? AND role='agent'",(aid,)).fetchone()
                if not sh or not u or (u['territory'] and sh['territory'] and u['territory']!=sh['territory']): return 'Do‘kon yoki agent mos emas',400
                c.execute("UPDATE xa_tg_shops SET shop_id=?,agent_id=?,status='active' WHERE tg_id=?",(sid,aid,rid))
            elif action=='block': c.execute("UPDATE xa_tg_shops SET status='blocked' WHERE tg_id=?",(rid,))
            elif action=='reject': c.execute("UPDATE xa_tg_requests SET status='rejected' WHERE id=? AND status='pending'",(rid,))
            elif action=='approve':
                r=c.execute("SELECT * FROM xa_tg_requests WHERE id=? AND status='pending'",(rid,)).fetchone()
                if not r: return 'So‘rov allaqachon ko‘rib chiqilgan',409
                a=c.execute("SELECT * FROM xa_tg_shops WHERE tg_id=? AND status='active'",(r['tg_id'],)).fetchone()
                if not a or a['shop_id']!=r['shop_id'] or a['agent_id']!=r['agent_id']: return 'Biriktirish o‘zgargan',409
                sh=c.execute('SELECT * FROM shops WHERE id=?',(r['shop_id'],)).fetchone(); u=c.execute("SELECT * FROM users WHERE tg_id=? AND role='agent'",(r['agent_id'],)).fetchone()
                if not sh or not u: return 'Do‘kon yoki agent topilmadi',409
                items=[]; lines=[]; total=cost=0
                for i in json.loads(r['items']):
                    p=c.execute('SELECT * FROM products WHERE id=?',(i['pid'],)).fetchone(); q=i['qty']
                    if not p or p['stock']<q or p['optom_price']!=i['optom_price']: return 'Qoldiq yoki narx o‘zgargan. So‘rovni rad etib qayta yuborishni so‘rang.',409
                    price=p['optom_price']; total+=price*q; cost+=safe_number(p['cost_price'])*q; items.append(dict(name=p['name'],qty=q,price=price)); lines.append(f"{p['name']} - {q}x = {price*q:,.0f} so'm")
                    c.execute('UPDATE products SET stock=stock-? WHERE id=?',(q,p['id'])); record_stock_movement(c,p['name'],-q,'Buyurtma','Telegram do‘konchi')
                if 'credit_limit' in sh.keys() and safe_number(sh['credit_limit'])>0 and shop_credit_used(c,sh['name'])+total>safe_number(sh['credit_limit']): return 'Kredit limiti oshdi',409
                stamp=datetime.now().strftime('%Y-%m-%d %H:%M'); comment='Telegram do‘konchi'
                oid=c.execute("INSERT INTO orders(shop_name,agent_name,total_sum,items_text,status,date,price_type,discount,comment,cost_total) VALUES(?,?,?,?,'Yangi',?,'optom',0,?,?)",(sh['name'],u['name'],total,'\n'.join(lines),stamp,comment,cost)).lastrowid
                c.execute('UPDATE xa_tg_requests SET status="approved",order_id=? WHERE id=?',(oid,rid))
                c.execute("CREATE TABLE IF NOT EXISTS xa_notify_queue (id INTEGER PRIMARY KEY, order_id INTEGER, payload TEXT NOT NULL, target INTEGER NOT NULL DEFAULT 0, part TEXT NOT NULL, status TEXT DEFAULT 'pending', attempts INTEGER DEFAULT 0, next_at REAL DEFAULT 0, error TEXT DEFAULT '', UNIQUE(order_id,target,part))")
                payload=dict(order_id=oid,shop_name=sh['name'],agent_name=u['name'],date_str=stamp,price_type='optom',items=items,comment=comment,total=total,discount=0,shop_info=dict(phone=sh['phone'],landmark=sh['landmark']))
                c.execute("INSERT OR IGNORE INTO xa_notify_queue(order_id,payload,part) VALUES(?,?,'setup')",(oid,json.dumps(payload,ensure_ascii=False)))
            else: abort(400)
            c.commit(); return redirect('/tg-shop-admin')
        return xa_page('''<section><a href="/workspace">← Bosh panel</a><h2>Telegram do‘konchilar</h2>{% for a in accounts %}<form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="id" value="{{a.tg_id}}"><p>{{a.name}} · {{a.phone}} · {{a.shop_label}} · {{a.status}}</p><select name="shop">{% for s in shops %}<option value="{{s.id}}" {% if s.id==a.shop_id %}selected{% endif %}>{{s.name}}</option>{% endfor %}</select><select name="agent">{% for u in agents %}<option value="{{u.tg_id}}" {% if u.tg_id==a.agent_id %}selected{% endif %}>{{u.name}}</option>{% endfor %}</select><button name="action" value="bind">Biriktirish / tasdiqlash</button><button name="action" value="block">Bloklash</button></form>{% endfor %}</section><section><h2>Buyurtma so‘rovlari</h2>{% for r,items in rows %}<form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="id" value="{{r.id}}"><p>#{{r.id}} · {{r.shop}} · {{r.created}} · {{r.status}}</p>{% for i in items %}<p>{{i.name}} × {{i.qty}} — {{i.optom_price}}</p>{% endfor %}{% if r.status=='pending' %}<button name="action" value="approve">Tasdiqlash</button><button name="action" value="reject">Rad etish</button>{% endif %}</form>{% endfor %}</section>''',csrf=xa_pro_token(),accounts=c.execute('SELECT * FROM xa_tg_shops ORDER BY status,name').fetchall(),shops=c.execute('SELECT id,name FROM shops ORDER BY name').fetchall(),agents=c.execute("SELECT tg_id,name FROM users WHERE role='agent' ORDER BY name").fetchall(),rows=[(r,json.loads(r['items'])) for r in c.execute('SELECT r.*,s.name AS shop FROM xa_tg_requests r LEFT JOIN shops s ON s.id=r.shop_id ORDER BY r.id DESC LIMIT 200')])
    finally: c.close()


@bot.message_handler(commands=['start'])
def start_command(message):
  if xa_shop_start(message): return
  tg_id = message.from_user.id
  if is_admin_tg(tg_id):
    bot.send_message(
        message.chat.id,
        'Xoji aka, xush kelibsiz! Boshqaruv paneli tayyor.',
        reply_markup=get_main_menu('admin'),
    )
    return
  conn = get_db_connection()
  user = conn.execute(
      'SELECT role, name FROM users WHERE tg_id = ?', (tg_id,)
  ).fetchone()
  conn.close()
  if user:
    role, name = user['role'], user['name']
    if role == 'pending':
      bot.send_message(
          message.chat.id,
          f"Salom {name}. So'rovingiz admin tasdig'ini kutyapti.",
      )
    elif ',' in role or len(role.split(',')) > 1 or role in ['agent,sex', 'zavsklad', 'ekspeditor']:
      markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
      if 'agent' in role:
        markup.add(types.KeyboardButton('👤 Agent rejimi'))
      if 'sex' in role:
        markup.add(types.KeyboardButton('🏭 Sex rejimi'))
      if 'zavsklad' in role or role == 'zavsklad':
        markup.add(types.KeyboardButton('📦 Zavsklad rejimi'))
      if 'ekspeditor' in role or role == 'ekspeditor':
        markup.add(types.KeyboardButton('🚚 Ekspeditor rejimi'))
      bot.send_message(
          message.chat.id,
          f'Salom {name}! Iltimos, ish rejimini tanlang:',
          reply_markup=markup,
      )
    else:
      bot.send_message(
          message.chat.id,
          f'Salom {name}! Ishni boshlashimiz mumkin.',
          reply_markup=get_main_menu(role),
      )
  else:
    bot.send_message(
        message.chat.id,
        "Assalomu alaykum! Tizimga xush kelibsiz. Davom etish uchun"
        " ro'yxatdan o'ting.",
        reply_markup=get_main_menu('guest'),
    )


def apk_shared_salary(conn, agent_name, month=None):
    if month:
        agent_orders = conn.execute("SELECT items_text, total_sum FROM orders WHERE agent_name = ? AND status != 'Bekor' AND substr(date,1,7)=?", (agent_name,month)).fetchall()
    else:
        agent_orders = conn.execute("SELECT items_text, total_sum FROM orders WHERE agent_name = ? AND status != 'Bekor'", (agent_name,)).fetchall()
    calculated_salary = 0
    for ao in agent_orders:
        for line in ao['items_text'].split('\n'):
            if line.strip():
                try:
                    parts = line.split(' - ')
                    p_name = parts[0].strip()
                    qty_part = parts[1].split('x')[0].strip()
                    qty = float(qty_part)
                    prod_info = conn.execute("SELECT optom_price, agent_percent FROM products WHERE name = ?", (p_name,)).fetchone()
                    if prod_info:
                        p_price = prod_info['optom_price'] or 0
                        p_perc = prod_info['agent_percent'] or 5
                        item_total = p_price * qty
                        calculated_salary += (item_total * p_perc / 100)
                except:
                    pass
    
    if month:
        adv_res = conn.execute("SELECT SUM(amount) as s FROM advances WHERE worker_name = ? AND substr(date,1,7)=?", (agent_name,month)).fetchone()
    else:
        adv_res = conn.execute("SELECT SUM(amount) as s FROM advances WHERE worker_name = ?", (agent_name,)).fetchone()
    total_adv = adv_res['s'] if adv_res and adv_res['s'] else 0
    final_salary = calculated_salary - total_adv
    return dict(earned=calculated_salary, advances=total_adv, balance=final_salary)

@bot.message_handler(func=lambda message: message.text == "📊 Oylik hisobim")
def agent_salary_report_bot(message):
    tg_id = message.from_user.id
    conn = get_db_connection()
    user = conn.execute("SELECT name FROM users WHERE tg_id = ?", (tg_id,)).fetchone()
    if not user:
        conn.close()
        bot.send_message(message.chat.id, "Foydalanuvchi topilmadi.")
        return
    agent_name = user['name']
    
    salary = apk_shared_salary(conn, agent_name)
    calculated_salary, total_adv, final_salary = salary['earned'], salary['advances'], salary['balance']
    monthly = xa_pay_monthly(conn,tg_id,xa_kpi_month())
    conn.commit()
    conn.close()
    
    text = (
        f"📊 **Sizning oylik hisobotingiz:**\n\n"
        f"👤 Agent: {agent_name}\n"
        f"💰 Hisoblangan foiz oylik: **{calculated_salary:,.0f} so'm**\n"
        f"📤 Olingan avanslar: **{total_adv:,.0f} so'm**\n"
        f"💵 **Yakuniy oylik (Qoldiq): {final_salary:,.0f} so'm**"
    )
    if monthly:
        if monthly['duplicate']:
            text = 'Bir xil ismli agentlar mavjud. Oylik hisobini ajratish uchun administratorga murojaat qiling.'
        else:
            text = (f"📊 Oylik: {monthly['month']}\n"
                    f"Foiz: {monthly['commission']:,.0f} so‘m\n"
                    f"Qo‘shimcha oylik: {monthly['fixed']:,.0f} so‘m\n"
                    f"KPI mukofoti: {monthly['kpi']:,.0f} so‘m\n"
                    f"Bir martalik mukofot: {monthly['manual_bonus']:,.0f} so‘m\n"
                    f"Avans: {monthly['advances']:,.0f} so‘m\n"
                    f"Qoldiq: {monthly['balance']:,.0f} so‘m")
        bot.send_message(message.chat.id, text)
        return
    bot.send_message(message.chat.id, text, parse_mode="Markdown")


@bot.message_handler(func=lambda message: message.text == "📊 Do'konlar qarzi")
def view_shops_debt_only(message):
    conn = get_db_connection()
    shops = conn.execute("SELECT name, debt, region FROM shops WHERE debt > 0 ORDER BY debt DESC").fetchall()
    conn.close()
    
    if not shops:
        bot.send_message(message.chat.id, "✅ Hozirda qarzi bor do'konlar mavjud emas (Barchaning qarzi 0).")
        return
        
    text = "🏪 **Qarzi bor do'konlar ro'yxati:**\n\n"
    for s in shops:
        text += f"🔹 {s['name']} ({s['region']}) — **{s['debt']:,.0f} so'm**\n"
    bot.send_message(message.chat.id, text, parse_mode="Markdown")


@bot.message_handler(func=lambda message: message.text == "📋 Status (Yetkazilmaganlar)")
def view_undelivered_orders_only(message):
    conn = get_db_connection()
    orders = conn.execute("SELECT id, shop_name, total_sum, status, date FROM orders WHERE status != 'Yetkazildi' ORDER BY id DESC").fetchall()
    conn.close()
    
    if not orders:
        bot.send_message(message.chat.id, "✅ Hozirda yetkazilmagan ochiq buyurtmalar yo'q.")
        return
        
    text = "📋 **Hali yetkazilmagan buyurtmalar (Statuslar):**\n\n"
    for o in orders:
        text += f"🆔 **#{o['id']}** | 🏪 {o['shop_name']}\nStatus: **{o['status']}** | Summa: {o['total_sum']:,.0f} so'm\nSana: {o['date']}\n-------------------\n"
    bot.send_message(message.chat.id, text, parse_mode="Markdown")


@bot.message_handler(func=lambda message: message.text == "💰 Qarz/To'lov yozish (Ekspeditor)")
def ekspeditor_pay_debt_start(message):
  conn = get_db_connection()
  ensure_business_plus_schema(conn)
  shops = conn.execute('SELECT name FROM shops').fetchall()
  conn.close()
  if not shops:
    bot.send_message(message.chat.id, "❌ Do'konlar yo'q.")
    return
  markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
  for s in shops:
    markup.add(types.KeyboardButton(s['name']))
  markup.add(types.KeyboardButton('🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)'))
  msg = bot.send_message(message.chat.id, 'Do\'konni tanlang:', reply_markup=markup)
  bot.register_next_step_handler(msg, ekspeditor_ask_payment_amount)


def ekspeditor_ask_payment_amount(message):
  if message.text == '🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)':
    switch_role_menu(message)
    return
  shop_name = message.text
  user_steps[bot_state_key(message.from_user.id)] = {'pay_shop': shop_name}
  msg = bot.send_message(
      message.chat.id,
      f"'{shop_name}' uchun qancha to'lov kirdi (summa):",
      reply_markup=types.ReplyKeyboardRemove(),
  )
  bot.register_next_step_handler(msg, ekspeditor_process_payment_request)


def ekspeditor_process_payment_request(message):
  uid = message.from_user.id
  try:
    amount = float(message.text)
    shop_name = user_steps.get(bot_state_key(uid), {}).get('pay_shop', 'Nomalum')
    
    conn = get_db_connection()
    user_res = conn.execute('SELECT name FROM users WHERE tg_id = ?', (uid,)).fetchone()
    ekspeditor_name = user_res['name'] if user_res else 'Ekspeditor'
    bugun = datetime.now().strftime('%Y-%m-%d %H:%M')

    cursor = conn.cursor()
    cursor.execute(
        "INSERT INTO payment_requests (shop_name, ekspeditor_name, amount, status, date) VALUES (?, ?, ?, 'pending', ?)",
        (shop_name, ekspeditor_name, amount, bugun)
    )
    req_id = cursor.lastrowid
    conn.commit()
    conn.close()

    bot.send_message(
        message.chat.id,
        f"✅ To'lov so'rovi (#{req_id}) adminga yuborildi. Admin tasdiqlagach do'kon qarzidan ayriladi.",
        reply_markup=get_main_menu('ekspeditor'),
    )

    admin_markup = types.InlineKeyboardMarkup()
    admin_markup.row(
        types.InlineKeyboardButton("✅ Tasdiqlash", callback_data=f"approve_pay_{req_id}"),
        types.InlineKeyboardButton("❌ Bekor qilish", callback_data=f"reject_pay_{req_id}")
    )
    bot.send_message(
        get_tenant_admin_id(),
        f"💰 **YANGI TO'LOV SO'ROVI (#{req_id})**\n\n"
        f"🏪 Do'kon: {shop_name}\n"
        f"👤 Ekspeditor: {ekspeditor_name}\n"
        f"💵 Summa: **{amount:,.0f} so'm**\n"
        f"📅 Sana: {bugun}",
        parse_mode="Markdown",
        reply_markup=admin_markup
    )
  except Exception as e:
    print("To'lov yozish xatosi:", e)
    bot.send_message(message.chat.id, "❌ Xatolik! Faqat raqam kiriting.", reply_markup=get_main_menu('ekspeditor'))


@bot.callback_query_handler(func=lambda call: call.data.startswith(('approve_pay_', 'reject_pay_')))
def admin_handle_payment_request(call):
    action, _, req_id_str = call.data.split('_', 2)
    req_id = int(req_id_str)

    conn = get_db_connection()
    req = conn.execute("SELECT * FROM payment_requests WHERE id = ?", (req_id,)).fetchone()
    
    if not req:
        bot.answer_callback_query(call.id, "So'rov topilmadi yoki allaqachon ko'rib chiqilgan!")
        conn.close()
        return

    if req['status'] != 'pending':
        bot.answer_callback_query(call.id, "Bu so'rov allaqachon bajarilgan!")
        conn.close()
        return

    shop_name = req['shop_name']
    amount = req['amount']
    today = datetime.now().strftime('%Y-%m-%d %H:%M')

    if action == 'approve':
        s_res = conn.execute("SELECT debt FROM shops WHERE name = ?", (shop_name,)).fetchone()
        curr_debt = s_res['debt'] if s_res and s_res['debt'] is not None else 0

        conn.execute("UPDATE shops SET debt = ? WHERE name = ?", (curr_debt - amount, shop_name))
        conn.execute("INSERT INTO incomes (source, amount, date) VALUES (?, ?, ?)", (f"Qarz to'lovi ({shop_name})", amount, today))
        conn.execute("UPDATE payment_requests SET status = 'approved' WHERE id = ?", (req_id,))
        conn.commit()
        
        bot.answer_callback_query(call.id, "To'lov tasdiqlandi, qarz chegirildi va kassaga yozildi!")
        bot.edit_message_text(f"✅ **Tasdiqlandi va bajarildi!** (#{req_id})\n🏪 Do'kon: {shop_name}\n💵 Summa: {amount:,.0f} so'm", call.message.chat.id, call.message.message_id, parse_mode="Markdown")
    else:
        conn.execute("UPDATE payment_requests SET status = 'rejected' WHERE id = ?", (req_id,))
        conn.commit()
        bot.answer_callback_query(call.id, "To'lov so'rovi rad etildi!")
        bot.edit_message_text(f"❌ **Rad etildi!** (#{req_id})\n🏪 Do'kon: {shop_name}\n💵 Summa: {amount:,.0f} so'm", call.message.chat.id, call.message.message_id, parse_mode="Markdown")

    conn.close()


@bot.message_handler(
    func=lambda message: message.text
    in ['👤 Agent rejimi', '🏭 Sex rejimi', '📦 Zavsklad rejimi', '🚚 Ekspeditor rejimi', '🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)']
)
def switch_role_menu(message):
  tg_id = message.from_user.id
  conn = get_db_connection()
  user = conn.execute(
      'SELECT role, name FROM users WHERE tg_id = ?', (tg_id,)
  ).fetchone()
  conn.close()

  if not user:
    return

  if message.text == '🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)':
      markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
      markup.add(
          types.KeyboardButton('👤 Agent rejimi'),
          types.KeyboardButton('🏭 Sex rejimi'),
          types.KeyboardButton('📦 Zavsklad rejimi'),
          types.KeyboardButton('🚚 Ekspeditor rejimi'),
      )
      bot.send_message(
          message.chat.id, 'Qaysi rejimga oʻtmoqchisiz?', reply_markup=markup
      )
      return

  if message.text == '👤 Agent rejimi':
    bot.send_message(message.chat.id, '🛒 Agent rejimiga oʻtdingiz.', reply_markup=get_main_menu('agent'))
  elif message.text == '🏭 Sex rejimi':
    bot.send_message(message.chat.id, '🏭 Sex rejimiga oʻtdingiz.', reply_markup=get_main_menu('sex'))
  elif message.text == '📦 Zavsklad rejimi':
    bot.send_message(message.chat.id, '📦 Zavsklad rejimiga oʻtdingiz.', reply_markup=get_main_menu('zavsklad'))
  elif message.text == '🚚 Ekspeditor rejimi':
    bot.send_message(message.chat.id, '🚚 Ekspeditor rejimiga oʻtdingiz.', reply_markup=get_main_menu('ekspeditor'))


@bot.message_handler(func=lambda message: message.text == '📦 Yig‘ilgan Yaxlit Buyurtmalar')
def zavsklad_view_orders(message):
    conn = get_db_connection()
    orders = conn.execute("SELECT id, shop_name, total_sum, status, items_text, date FROM orders WHERE TRIM(COALESCE(status,'')) = 'Yangi' ORDER BY date ASC, id ASC").fetchall()
    conn.close()
    if not orders:
        bot.send_message(message.chat.id, "Hozirda yig'ish uchun Yangi buyurtmalar mavjud emas.")
        return
    
    text = "📦 **Yangi tushgan buyurtmalar (Yig'ish uchun):**\n\n"
    for o in orders:
        text += f"🆔 **#{o['id']}** | {o['date']} | Do'kon: {o['shop_name']} | Jami: {safe_number(o['total_sum']):,.0f} so'm\n"
    
    markup = types.InlineKeyboardMarkup()
    markup.add(types.InlineKeyboardButton("🔗 Barcha yangi buyurtmalarni bitta yaxlit qilish va guruhga yuborish", callback_data="zav_combine_orders"))
    bot.send_message(message.chat.id, text, parse_mode="Markdown", reply_markup=markup)

@bot.callback_query_handler(func=lambda call: call.data == "zav_combine_orders")
def zavsklad_combine_and_send(call):
    conn = get_db_connection()
    orders = conn.execute("SELECT * FROM orders WHERE TRIM(COALESCE(status,'')) = 'Yangi' ORDER BY date ASC, id ASC").fetchall()
    if not orders:
        bot.answer_callback_query(call.id, "Yig'ish uchun buyurtmalar yo'q!")
        conn.close()
        return
    
    combined_items = {}
    total_general_sum = 0
    order_ids = []
    
    for o in orders:
        order_ids.append(str(o['id']))
        total_general_sum += safe_number(o['total_sum'])
        for line in (o['items_text'] or '').split('\n'):
            if line.strip():
                parts = line.split(' - ')
                p_name = parts[0]
                try:
                    qty_str = parts[1].split('x')[0].strip()
                    qty = float(qty_str)
                    combined_items[p_name] = combined_items.get(p_name, 0) + qty
                except:
                    pass

    cart_items_list = [{'name': k, 'qty': v, 'price': 0} for k, v in combined_items.items()]
    bugun = datetime.now().strftime('%Y-%m-%d %H:%M')
    
    excel_file = create_excel_invoice("Yaxlit_" + "_".join(order_ids), "Barcha Do'konlar", "Zavsklad", bugun, "optom", cart_items_list, "Yaxlit yig'ma buyurtma")
    
    items_text_str = ""
    for k, v in combined_items.items():
        items_text_str += f"🔹 {k} — {v} ta/kg\n"
        
    group_text = (
        f"📦 **YAXLIT YIG'MA BUYURTMA (Zavsklad tomonidan)**\n"
        f"📅 **Sana:** {bugun}\n"
        f"🔖 **Buyurtma ID lari:** {', '.join(order_ids)}\n\n"
        f"**Umumiy yig'ilgan mahsulotlar:**\n{items_text_str}\n"
        f"💰 **Jami umumiy summa:** {total_general_sum:,.0f} so'm"
    )
    
    try:
        bot.send_message(get_tenant_group_id('sex'), group_text, parse_mode="Markdown")
        with open(excel_file, 'rb') as doc_group:
            bot.send_document(get_tenant_group_id('sex'), doc_group, caption="📄 Yaxlit Yig'ma Nakladnoy (Excel)")
        bot.answer_callback_query(call.id, "Yaxlit buyurtma muvaffaqiyatli guruhga yuborildi!")
        bot.send_message(call.message.chat.id, "✅ Yaxlit buyurtma matn va Excel ko'rinishida guruhga yuborildi!")
        # Faqat yuborish muvaffaqiyatli bo‘lgandan keyin barcha qatnashgan buyurtmalarni yig‘ildi holatiga o‘tkazamiz.
        changed_at = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        for _oid in order_ids:
            conn.execute("UPDATE orders SET status = 'Otgruzka' WHERE id = ? AND TRIM(COALESCE(status,'')) = 'Yangi'", (int(_oid),))
            conn.execute('INSERT INTO order_status_history (order_id, status, changed_at) VALUES (?, ?, ?)', (int(_oid), 'Otgruzka', changed_at))
        log_audit(conn, 'Yaxlit buyurtmalar yuborildi', 'orders', ','.join(order_ids), f'soni={len(order_ids)}; sana_filteri=yo‘q')
        conn.commit()
    except Exception as e:
        print("Zavsklad yuborish xatosi:", e)
        bot.answer_callback_query(call.id, "Xatolik yuz berdi!")
        
    if os.path.exists(excel_file):
        os.remove(excel_file)
    conn.close()


@bot.message_handler(func=lambda message: message.text == '🚚 Yetkazilishi Kerak Buyurtmalar')
def ekspeditor_view_orders(message):
    conn = get_db_connection()
    # Ekspeditor ham "Yangi", ham "Otgruzka" statusidagi buyurtmalarni ko'ra oladi
    orders = conn.execute("SELECT id, shop_name, total_sum, items_text, status FROM orders WHERE status IN ('Yangi', 'Otgruzka') ORDER BY id DESC").fetchall()
    conn.close()
    if not orders:
        bot.send_message(message.chat.id, "Hozirda yetkazishga tayyor buyurtmalar yo'q.")
        return
    
    for o in orders:
        markup = types.InlineKeyboardMarkup()
        markup.add(types.InlineKeyboardButton("✅ Yetkazilganini Tasdiqlash", callback_data=f"eksp_deliver_{o['id']}"))
        text = (
            f"🚚 **Buyurtma ID: #{o['id']}**\n"
            f"🏪 Do'kon: {o['shop_name']}\n"
            f"📌 Status: **{o['status']}**\n"
            f"💰 Summa: {o['total_sum']:,.0f} so'm\n\n"
            f"Tafsilot:\n{o['items_text']}"
        )
        bot.send_message(message.chat.id, text, parse_mode="Markdown", reply_markup=markup)

@bot.callback_query_handler(func=lambda call: call.data.startswith('eksp_deliver_'))
def ekspeditor_confirm_delivery(call):
    order_id = int(call.data.split('_')[-1])
    conn = get_db_connection()
    order = conn.execute("SELECT shop_name, total_sum, status FROM orders WHERE id = ?", (order_id,)).fetchone()
    
    if not order:
        bot.answer_callback_query(call.id, "Buyurtma topilmadi!")
        conn.close()
        return
        
    if order['status'] == 'Yetkazildi':
        bot.answer_callback_query(call.id, "Bu buyurtma allaqachon yetkazilgan!")
        conn.close()
        return
        
    shop_name = order['shop_name']
    order_sum = order['total_sum']
    
    conn.execute("UPDATE orders SET status = 'Yetkazildi' WHERE id = ?", (order_id,))
    
    shop_res = conn.execute("SELECT debt FROM shops WHERE name = ?", (shop_name,)).fetchone()
    curr_debt = shop_res['debt'] if shop_res and shop_res['debt'] is not None else 0
    new_debt = curr_debt + order_sum
    
    conn.execute("UPDATE shops SET debt = ? WHERE name = ?", (new_debt, shop_name))
    
    bugun = datetime.now().strftime('%Y-%m-%d %H:%M')
    conn.execute("INSERT INTO order_status_history (order_id, status, changed_at) VALUES (?, 'Yetkazildi', ?)", (order_id, bugun))
    conn.commit()
    conn.close()
    
    pay_markup = types.InlineKeyboardMarkup()
    pay_markup.add(types.InlineKeyboardButton("💳 To‘lov kiritish", callback_data=f"order_pay_{order_id}"))
    bot.answer_callback_query(call.id, "Buyurtma yetkazildi. To‘lovni to‘liq yoki qisman kiritishingiz mumkin.")
    bot.edit_message_text(
        f"✅ <b>Yetkazildi va tasdiqlandi!</b> (#{order_id})\n"
        f"Do‘kon qarzdorligiga {safe_number(order_sum):,.0f} so‘m qo‘shildi. "
        "Agar do‘kon pul bergan bo‘lsa, quyidagi tugmani bosing.",
        call.message.chat.id, call.message.message_id, parse_mode="HTML", reply_markup=pay_markup
    )


@bot.callback_query_handler(func=lambda call: call.data.startswith('order_pay_'))
def order_payment_start(call):
    try:
        order_id=int(call.data.rsplit('_',1)[1])
    except Exception:
        bot.answer_callback_query(call.id,'Buyurtma raqami noto‘g‘ri.')
        return
    conn=get_db_connection()
    order=conn.execute("SELECT id,shop_name,total_sum,status FROM orders WHERE id=?",(order_id,)).fetchone()
    paid=conn.execute("SELECT COALESCE(SUM(amount),0) AS s FROM order_payments WHERE order_id=?",(order_id,)).fetchone()
    conn.close()
    if not order or order['status']!='Yetkazildi':
        bot.answer_callback_query(call.id,'Avval buyurtma yetkazilgan bo‘lishi kerak.')
        return
    remaining=max(0,safe_number(order['total_sum'])-safe_number(paid['s'] if paid else 0))
    if remaining<=0:
        bot.answer_callback_query(call.id,'Bu nakladnoy to‘liq to‘langan.')
        return
    user_steps[bot_state_key(call.from_user.id)]={'pending_order_payment':order_id,'payment_remaining':remaining}
    bot.answer_callback_query(call.id)
    msg=bot.send_message(call.message.chat.id,
        f"💳 <b>#{order_id} nakladnoy to‘lovi</b>\\n"
        f"Do‘kon: {order['shop_name']}\\n"
        f"Qolgan summa: {remaining:,.0f} so‘m\\n\\n"
        "Qabul qilingan to‘lov miqdorini kiriting (qisman yoki to‘liq):",
        parse_mode='HTML')
    bot.register_next_step_handler(msg, order_payment_amount_received)

def order_payment_amount_received(message):
    state=user_steps.get(bot_state_key(message.from_user.id),{})
    order_id=state.get('pending_order_payment')
    remaining=safe_number(state.get('payment_remaining'))
    if not order_id:
        bot.send_message(message.chat.id,'To‘lov amali topilmadi. Nakladnoydagi tugmani qayta bosing.')
        return
    try:
        amount=float(str(message.text or '').replace(' ','').replace(',','.'))
        if amount<=0 or amount>remaining:
            raise ValueError()
    except Exception:
        msg=bot.send_message(message.chat.id,f"0 dan katta va {remaining:,.0f} so‘mdan oshmaydigan summani kiriting.")
        bot.register_next_step_handler(msg,order_payment_amount_received)
        return
    conn=get_db_connection()
    order=conn.execute("SELECT shop_name,total_sum,status FROM orders WHERE id=?",(order_id,)).fetchone()
    if not order or order['status']!='Yetkazildi':
        conn.close()
        user_steps.pop(bot_state_key(message.from_user.id),None)
        bot.send_message(message.chat.id,'Buyurtma topilmadi yoki yetkazilgan holatda emas.')
        return
    shop=conn.execute('SELECT debt FROM shops WHERE name=?',(order['shop_name'],)).fetchone()
    if not shop:
        conn.close()
        bot.send_message(message.chat.id,'Do‘kon topilmadi.')
        return
    current_debt=safe_number(shop['debt'])
    paid_now=min(amount,current_debt)
    if paid_now<=0:
        conn.close()
        bot.send_message(message.chat.id,'Do‘konda kamaytirish uchun qarzdorlik yo‘q.')
        return
    now=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn.execute('UPDATE shops SET debt=? WHERE name=?',(max(0,current_debt-paid_now),order['shop_name']))
    conn.execute('INSERT INTO incomes(source,amount,date) VALUES(?,?,?)',
        (f"#{order_id} nakladnoy to‘lovi ({order['shop_name']})",paid_now,now))
    conn.execute('INSERT INTO order_payments(order_id,shop_name,amount,payment_date,actor,note) VALUES(?,?,?,?,?,?)',
        (order_id,order['shop_name'],paid_now,now,str(message.from_user.id),'Nakladnoy bo‘yicha to‘lov'))
    log_audit(conn,'Nakladnoy bo‘yicha to‘lov kiritildi','order',order_id,
        f"do‘kon={order['shop_name']}; to‘lov={paid_now}; qarz {current_debt}->{max(0,current_debt-paid_now)}")
    conn.commit()
    total_paid=conn.execute('SELECT COALESCE(SUM(amount),0) AS s FROM order_payments WHERE order_id=?',(order_id,)).fetchone()['s']
    conn.close()
    user_steps.pop(bot_state_key(message.from_user.id),None)
    remaining=max(0,safe_number(order['total_sum'])-safe_number(total_paid))
    bot.send_message(message.chat.id,
        f"✅ #{order_id} nakladnoy uchun {paid_now:,.0f} so‘m to‘lov kassaga kirim qilindi.\\n"
        f"Ushbu nakladnoy bo‘yicha qolgan to‘lov: {remaining:,.0f} so‘m.",
        reply_markup=get_main_menu('ekspeditor'))


@bot.message_handler(func=lambda message: message.text == '📜 Yetkazilgan Buyurtmalar Tarixi')
def ekspeditor_history(message):
    conn = get_db_connection()
    orders = conn.execute("SELECT id, shop_name, total_sum, date FROM orders WHERE status = 'Yetkazildi' ORDER BY id DESC LIMIT 10").fetchall()
    conn.close()
    text = "📜 **Oxirgi yetkazilgan buyurtmalar:**\n\n"
    for o in orders:
        text += f"🆔 #{o['id']} | {o['shop_name']} | {o['total_sum']:,.0f} so'm | {o['date']}\n"
    bot.send_message(message.chat.id, text, parse_mode="Markdown")


@bot.message_handler(
    func=lambda message: message.text == '📦 Skladga Mahsulot Kirim Qilish'
)
def sex_income_start(message):
  conn = get_db_connection()
  prods = conn.execute('SELECT name FROM products').fetchall()
  conn.close()
  if not prods:
    bot.send_message(message.chat.id, '❌ Mahsulotlar topilmadi.')
    return

  user_steps[bot_state_key(message.from_user.id)] = {'sex_cart': {}}
  send_sex_product_menu(message)


def send_sex_product_menu(message):
  conn = get_db_connection()
  prods = conn.execute('SELECT name, stock FROM products').fetchall()
  conn.close()
  markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
  for p in prods:
    markup.add(types.KeyboardButton(p['name']))
  markup.add(types.KeyboardButton('✅ Kirimni yakunlash'))
  markup.add(types.KeyboardButton('🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)'))
  msg = bot.send_message(
      message.chat.id,
      '🏭 Kirim qilinadigan mahsulotni tanlang:',
      reply_markup=markup,
  )
  bot.register_next_step_handler(msg, sex_income_choose_product)


def sex_income_choose_product(message):
  if message.text == '🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)':
    switch_role_menu(message)
    return
  if message.text == '✅ Kirimni yakunlash':
    finish_sex_income(message)
    return

  conn = get_db_connection()
  p_check = conn.execute(
      'SELECT id FROM products WHERE name = ?', (message.text,)
  ).fetchone()
  conn.close()

  if not p_check:
    bot.send_message(
        message.chat.id, "❌ Bunday mahsulot topilmadi. Ro'yxatdan tanlang:"
    )
    send_sex_product_menu(message)
    return

  user_steps[bot_state_key(message.from_user.id)]['current_product'] = message.text
  msg = bot.send_message(
      message.chat.id,
      f"🔢 <b>{message.text}</b> uchun miqdorni (kg / dona) kiriting:",
      parse_mode='HTML',
      reply_markup=types.ReplyKeyboardRemove(),
  )
  bot.register_next_step_handler(msg, sex_income_add_to_cart)


def sex_income_add_to_cart(message):
  uid = message.from_user.id
  try:
    qty = float(message.text)
    p_name = user_steps[bot_state_key(uid)]['current_product']
    user_steps[bot_state_key(uid)]['sex_cart'][p_name] = qty
    bot.send_message(
        message.chat.id, f"📥 Qo'shildi: <b>{p_name}</b> — <b>{qty}</b>"
    )
    send_sex_product_menu(message)
  except:
    bot.send_message(message.chat.id, '❌ Xatolik! Faqat raqam kiriting.')
    send_sex_product_menu(message)


def finish_sex_income(message):
  uid = message.from_user.id
  data = user_steps.get(bot_state_key(uid))
  if not data or not data.get('sex_cart'):
    bot.send_message(
        message.chat.id, "Savat bo'sh!", reply_markup=get_main_menu('sex')
    )
    return

  conn = get_db_connection()
  cursor = conn.cursor()
  items_text = ''
  cart_items = []

  for p_name, qty in data['sex_cart'].items():
    cursor.execute(
        'UPDATE products SET stock = stock + ? WHERE name = ?', (qty, p_name)
    )
    items_text += f'🔹 {p_name}: +{qty}\n'
    cart_items.append({'name': p_name, 'qty': qty})
    
    # Bazaga product_incomes tarixiga yozish
    bugun_str = datetime.now().strftime('%Y-%m-%d %H:%M')
    cursor.execute(
        'INSERT INTO product_incomes (product_name, qty, cost_price, date) VALUES (?, ?, 0, ?)',
        (p_name, qty, bugun_str)
    )

  staff_res = cursor.execute(
      'SELECT name FROM users WHERE tg_id = ?', (uid,)
  ).fetchone()
  staff_name = staff_res['name'] if staff_res else 'Nomalum'
  bugun = datetime.now().strftime('%Y-%m-%d %H:%M')

  income_id = cursor.lastrowid
  conn.commit()
  conn.close()

  excel_file = create_excel_sex_income(
      income_id, staff_name, bugun, cart_items
  )

  bot.send_message(
      message.chat.id,
      f'✅ <b>Skladga mahsulotlar muvaffaqiyatli kirim qilindi!</b>\n\n{items_text}',
      parse_mode='HTML',
      reply_markup=get_main_menu('sex'),
  )
  with open(excel_file, 'rb') as doc:
    bot.send_document(
        message.chat.id, doc, caption=f'📄 Kirim Nakladnoy (#{income_id})'
    )

  try:
    group_text = (
        f"🏭 <b>YANGI SKLAD KIRIMI (#{income_id})</b>\n"
        f"👤 <b>Mas’ul:</b> {staff_name}\n"
        f"📅 <b>Sana:</b> {bugun}\n\n"
        f"<b>Kirim qilingan mahsulotlar:</b>\n{items_text}"
    )
    bot.send_message(get_tenant_group_id('sex'), group_text, parse_mode='HTML')
    with open(excel_file, 'rb') as doc_group:
      bot.send_document(
          get_tenant_group_id('sex'), doc_group, caption=f'📄 Kirim Nakladnoy (#{income_id})'
      )
  except Exception as e:
    print('Sex guruhiga yuborish xatosi:', e)

  if os.path.exists(excel_file):
    os.remove(excel_file)
  if bot_state_key(uid) in user_steps:
    del user_steps[bot_state_key(uid)]


@bot.message_handler(func=lambda message: message.text == '📋 Ombordagi Qoldiqlar')
def sex_view_stock(message):
  conn = get_db_connection()
  prods = conn.execute('SELECT name, stock FROM products').fetchall()
  conn.close()
  text = '📦 <b>Ombordagi qoldiqlar:</b>\n\n'
  for p in prods:
    stk = p['stock'] if p['stock'] is not None else 0
    text += f"🔹 {p['name']}: <b>{int(stk)}</b>\n"
  bot.send_message(
      message.chat.id, text, parse_mode='HTML', reply_markup=get_main_menu('sex')
  )


@bot.message_handler(func=lambda message: message.text == '📦 Sklad & Mahsulotlar')
def admin_sklad_menu(message):
  if not is_admin_tg(message.from_user.id):
    return
  conn = get_db_connection()
  prods = conn.execute('SELECT id, name, stock FROM products').fetchall()
  conn.close()

  inline_kb = types.InlineKeyboardMarkup(row_width=1)
  if not prods:
    bot.send_message(message.chat.id, '📦 Omborxonada mahsulotlar qolmagan.')
    return
  for p in prods:
    stock_val = p['stock'] if p['stock'] is not None else 0
    inline_kb.add(
        types.InlineKeyboardButton(
            f"🔹 {p['name']} ({int(stock_val)} kg/dona)",
            callback_data=f"adm_prod_{p['id']}",
        )
    )
  inline_kb.add(
      types.InlineKeyboardButton(
          "🆕 ✨ YANGI MAHSULOT QO'SHISH", callback_data='adm_create_product'
      )
  )
  bot.send_message(
      message.chat.id,
      '<b>📦 Sklad nazorati:</b>',
      parse_mode='HTML',
      reply_markup=inline_kb,
  )


@bot.callback_query_handler(func=lambda call: call.data.startswith('adm_prod_'))
def admin_product_detail(call):
  p_id = int(call.data.split('_')[-1])
  conn = get_db_connection()
  p = conn.execute(
      'SELECT name, optom_price, chakana_price, stock, agent_percent FROM products WHERE id ='
      ' ?',
      (p_id,),
  ).fetchone()
  conn.close()
  if p:
    optom = p['optom_price'] if p['optom_price'] is not None else 0
    chakana = p['chakana_price'] if p['chakana_price'] is not None else 0
    stock = p['stock'] if p['stock'] is not None else 0
    percent = p['agent_percent'] if p['agent_percent'] is not None else 5
    text = (
        f"📦 <b>Mahsulot:</b> {p['name']}\n💰 Optom: {optom:,.0f} so'm\n🛍"
        f" Chakana: {chakana:,.0f} so'm\n🔢 <b>Qoldiq:</b> {int(stock)}\n📊 Agent foizi: <b>{percent}%</b>"
    )
    markup = types.InlineKeyboardMarkup()
    markup.row(
        types.InlineKeyboardButton(
            "➕ Qoldiq Qo'shish", callback_data=f'stk_plus_{p_id}'
        ),
        types.InlineKeyboardButton(
            '➖ Qoldiq Ayirish', callback_data=f'stk_minus_{p_id}'
        ),
    )
    markup.row(
        types.InlineKeyboardButton(
            '💵 Optom Narx', callback_data=f'prc_optom_{p_id}'
        ),
        types.InlineKeyboardButton(
            '💵 Chakana Narx', callback_data=f'prc_chakana_{p_id}'
        ),
    )
    markup.row(
        types.InlineKeyboardButton(
            '📊 Agent Foizi (%)', callback_data=f'prc_percent_{p_id}'
        ),
    )
    markup.row(
        types.InlineKeyboardButton("🗑 O'chirish", callback_data=f'stk_del_{p_id}')
    )
    bot.edit_message_text(
        text,
        call.message.chat.id,
        call.message.message_id,
        parse_mode='HTML',
        reply_markup=markup,
    )


@bot.callback_query_handler(func=lambda call: call.data.startswith(('stk_', 'prc_')))
def admin_stock_price_actions(call):
  prefix, action, p_id = call.data.split('_', 2)
  p_id = int(p_id)
  conn = get_db_connection()
  res = conn.execute('SELECT name FROM products WHERE id = ?', (p_id,)).fetchone()
  p_name = res['name'] if res else 'Nomalum'
  conn.close()

  if action == 'del':
    conn = get_db_connection()
    conn.execute('DELETE FROM products WHERE id = ?', (p_id,))
    conn.commit()
    conn.close()
    bot.send_message(
        call.message.chat.id, f"🗑 <b>{p_name}</b> o'chirildi.", parse_mode='HTML'
    )
    return

  msg = bot.send_message(
      call.message.chat.id,
      f"🔢 <b>{p_name}</b> uchun qiymat kiriting:",
      parse_mode='HTML',
  )
  bot.register_next_step_handler(msg, save_product_edits, prefix, action, p_id)


def save_product_edits(message, prefix, action, p_id):
  try:
    val = float(message.text)
    conn = get_db_connection()
    if action == 'plus':
      conn.execute(
          'UPDATE products SET stock = stock + ? WHERE id = ?', (val, p_id)
      )
    elif action == 'minus':
      conn.execute(
          'UPDATE products SET stock = stock - ? WHERE id = ?', (val, p_id)
      )
    elif action == 'optom':
      conn.execute(
          'UPDATE products SET optom_price = ? WHERE id = ?', (val, p_id)
      )
    elif action == 'chakana':
      conn.execute(
          'UPDATE products SET chakana_price = ? WHERE id = ?', (val, p_id)
      )
    elif action == 'percent':
      conn.execute(
          'UPDATE products SET agent_percent = ? WHERE id = ?', (val, p_id)
      )
    conn.commit()
    conn.close()
    bot.send_message(message.chat.id, "✅ O'zgarish saqlandi!")
  except:
    bot.send_message(message.chat.id, '❌ Faqat raqam kiriting.')


@bot.callback_query_handler(func=lambda call: call.data == 'adm_create_product')
def admin_create_product_start(call):
  msg = bot.send_message(
      call.message.chat.id, '📝 Yangi mahsulot NOMINI kiriting:'
  )
  bot.register_next_step_handler(msg, process_new_p_name)


def process_new_p_name(message):
  name = message.text
  msg = bot.send_message(
      message.chat.id, f"💰 '{name}' uchun Optom narxini kiriting:"
  )
  bot.register_next_step_handler(msg, process_new_p_optom, name)


def process_new_p_optom(message, name):
  try:
    optom = float(message.text)
    msg = bot.send_message(
        message.chat.id, f"🛍 '{name}' uchun Chakana narxini kiriting:"
    )
    bot.register_next_step_handler(msg, process_new_p_final, name, optom)
  except:
    bot.send_message(message.chat.id, 'Xato! Faqat raqam kiriting.')


def process_new_p_final(message, name, optom):
  try:
    chakana = float(message.text)
    conn = get_db_connection()
    conn.execute(
        'INSERT INTO products (name, optom_price, chakana_price, stock)'
        ' VALUES (?, ?, ?, 0)',
        (name, optom, chakana),
    )
    conn.commit()
    conn.close()
    bot.send_message(message.chat.id, f'✅ Yangi mahsulot qo\'shildi: {name}')
  except:
    bot.send_message(message.chat.id, 'Xato! Bu nom allaqachon mavjud.')


@bot.message_handler(func=lambda message: message.text == '💳 Qarzdorlik boshqaruvi')
def admin_debt_menu(message):
    if not is_admin_tg(message.from_user.id):
        bot.send_message(message.chat.id, 'Bu bo‘lim faqat admin uchun.')
        return
    conn = get_db_connection()
    shops = conn.execute('SELECT id, name, debt FROM shops ORDER BY name').fetchall()
    conn.close()
    if not shops:
        bot.send_message(message.chat.id, 'Do‘konlar ro‘yxati bo‘sh.')
        return
    markup = types.InlineKeyboardMarkup()
    text = '<b>💳 Do‘konlar qarzdorligi</b>\n\nDo‘konni tanlang:'
    for sh in shops:
        debt = safe_number(sh['debt'])
        text += f"\n• {sh['name']}: {debt:,.0f} so‘m"
        markup.add(types.InlineKeyboardButton(f"{sh['name']} ({debt:,.0f})", callback_data=f"admdebt_{sh['id']}"))
    bot.send_message(message.chat.id, text, parse_mode='HTML', reply_markup=markup)


@bot.callback_query_handler(func=lambda call: call.data.startswith('admdebt_'))
def admin_debt_shop_selected(call):
    if not is_admin_tg(call.from_user.id):
        bot.answer_callback_query(call.id, 'Faqat admin uchun.', show_alert=True)
        return
    try:
        shop_id = int(call.data.split('_')[-1])
    except ValueError:
        bot.answer_callback_query(call.id, 'Do‘kon ID noto‘g‘ri.')
        return
    conn = get_db_connection()
    shop = conn.execute('SELECT id, name, debt FROM shops WHERE id = ?', (shop_id,)).fetchone()
    conn.close()
    if not shop:
        bot.answer_callback_query(call.id, 'Do‘kon topilmadi.')
        return
    user_steps[bot_state_key(call.from_user.id)] = {'admin_debt_shop_id': shop_id, 'admin_debt_shop_name': shop['name']}
    bot.answer_callback_query(call.id)
    msg = bot.send_message(call.message.chat.id, f"🏪 {shop['name']}\nHozirgi qarz: {safe_number(shop['debt']):,.0f} so‘m\n\nQarzga qo‘shish uchun manfiy summa kiriting (masalan -510000), to‘lovni ayirish uchun musbat summa kiriting (masalan 100000):")
    bot.register_next_step_handler(msg, admin_debt_amount_received)


def admin_debt_amount_received(message):
    state = user_steps.get(bot_state_key(message.from_user.id), {})
    shop_id = state.get('admin_debt_shop_id')
    if not shop_id:
        bot.send_message(message.chat.id, 'Amal muddati tugadi. Qarzdorlik bo‘limini qayta oching.')
        return
    try:
        raw = float(str(message.text).replace(' ', '').replace(',', '.'))
        if raw == 0:
            raise ValueError()
    except Exception:
        msg = bot.send_message(message.chat.id, 'Nol bo‘lmagan summa kiriting. Masalan -510000 yoki 100000.')
        bot.register_next_step_handler(msg, admin_debt_amount_received)
        return
    conn = get_db_connection()
    shop = conn.execute('SELECT name, debt FROM shops WHERE id = ?', (shop_id,)).fetchone()
    if not shop:
        conn.close()
        user_steps.pop(bot_state_key(message.from_user.id), None)
        bot.send_message(message.chat.id, 'Do‘kon topilmadi.')
        return
    # Manfiy qiymat eski qarzni qo‘shadi; musbat qiymat qarz to‘lovini ayiradi.
    delta_debt = abs(raw) if raw < 0 else -raw
    new_debt = safe_number(shop['debt']) + delta_debt
    conn.execute('UPDATE shops SET debt = ? WHERE name = ?', (new_debt, shop['name']))
    if raw > 0:
        conn.execute('INSERT INTO incomes (source, amount, date) VALUES (?, ?, ?)', (f"Qarz to‘lovi ({shop['name']})", raw, datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
    log_audit(conn, 'Telegram admin qarzdorlikni o‘zgartirdi', 'shop', shop_id, f"do‘kon={shop['name']}; kiritilgan={raw}; yangi_qoldiq={new_debt}")
    conn.commit()
    conn.close()
    user_steps.pop(bot_state_key(message.from_user.id), None)
    bot.send_message(message.chat.id, f"✅ {shop['name']} qarzdorligi yangilandi.\nYangi qarz: {new_debt:,.0f} so‘m", reply_markup=get_main_menu('admin'))


@bot.message_handler(func=lambda message: message.text == '📥 Kirim qo‘shish')
def admin_income_start(message):
    if not is_admin_tg(message.from_user.id):
        bot.send_message(message.chat.id, 'Bu bo‘lim faqat admin uchun.')
        return
    msg = bot.send_message(message.chat.id, 'Kirim manbasini yozing (masalan: naqd tushum, boshqa kirim):')
    bot.register_next_step_handler(msg, admin_income_source_received)


def admin_income_source_received(message):
    if not is_admin_tg(message.from_user.id):
        return
    source = (message.text or '').strip()
    if not source or source.startswith('/'):
        bot.send_message(message.chat.id, 'Kirim manbasini matn bilan kiriting.')
        return
    user_steps[bot_state_key(message.from_user.id)] = {'admin_income_source': source}
    msg = bot.send_message(message.chat.id, 'Kirim summasini so‘mda kiriting:')
    bot.register_next_step_handler(msg, admin_income_amount_received)


def admin_income_amount_received(message):
    if not is_admin_tg(message.from_user.id):
        return
    state = user_steps.get(bot_state_key(message.from_user.id), {})
    source = state.get('admin_income_source')
    try:
        amount = float(str(message.text).replace(' ', '').replace(',', '.'))
        if amount <= 0:
            raise ValueError()
    except Exception:
        msg = bot.send_message(message.chat.id, 'Musbat summani kiriting, masalan 250000.')
        bot.register_next_step_handler(msg, admin_income_amount_received)
        return
    conn = get_db_connection()
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn.execute('INSERT INTO incomes (source, amount, date) VALUES (?, ?, ?)', (source, amount, now))
    log_audit(conn, 'Telegram admin kirim kiritdi', 'income', '', f'manba={source}; summa={amount}')
    conn.commit()
    conn.close()
    user_steps.pop(bot_state_key(message.from_user.id), None)
    bot.send_message(message.chat.id, f'✅ Kirim saqlandi: {source} — {amount:,.0f} so‘m', reply_markup=get_main_menu('admin'))


# Foydalanuvchining joriy katalog holatini saqlash uchun
catalog_sessions = {}

@bot.message_handler(func=lambda message: message.text == '🖼 Mahsulotlar katalogi')
def send_catalog_categories_to_agent(message):
    """Agent katalogini Telegram ichidagi bitta Web App sahifasida ochadi."""
    tg_id = message.from_user.id
    conn = get_db_connection()
    role_row = conn.execute('SELECT role FROM users WHERE tg_id = ?', (tg_id,)).fetchone()
    count_row = conn.execute('SELECT COUNT(*) AS n FROM catalog_items WHERE active = 1').fetchone()
    conn.close()
    if not role_row or not any(r in (role_row['role'] or '').casefold() for r in ('agent', 'admin')):
        bot.send_message(message.chat.id, 'Katalogni ko‘rish uchun agent roli kerak.')
        return
    if not count_row or not count_row['n']:
        bot.send_message(message.chat.id, 'Hozircha katalogga mahsulot joylanmagan.')
        return
    catalog_url = make_agent_catalog_url(tg_id)
    markup = types.InlineKeyboardMarkup()
    markup.add(types.InlineKeyboardButton(
        '🖼 Katalogni ochish',
        web_app=types.WebAppInfo(url=catalog_url)
    ))
    bot.send_message(
        message.chat.id,
        '🖼 <b>Xoji Aka — MAHSULOTLAR KATALOGI</b>\n\n'
        'Barcha mahsulotlar bitta sahifada ochiladi. Rasmlarni slayd qilib ko‘rishingiz mumkin; '
        'har bir mahsulot yonida nomi, og‘irligi va narxi ko‘rsatiladi.',
        parse_mode='HTML',
        reply_markup=markup
    )


# Kategoriyalardan biri tanlanganda ishlaydi
@bot.message_handler(func=lambda message: message.text and message.text.startswith('📁 '))
def show_category_catalog_slide(message):
    cat_name = message.text.replace('📁 ', '').strip()
    chat_id = message.chat.id
    
    conn = get_db_connection()
    # Avval catalog_items jadvalidan, agar u bo'sh bo'lsa products jadvalidan qidiramiz
    items = conn.execute('SELECT id, name, price, description, image_filename FROM catalog_items WHERE active = 1 ORDER BY id DESC').fetchall()
    conn.close()
    
    # Agar catalog_items'da kategoriya ustuni bo'lmasa, uni nom bo'yicha yoki barchasini chiqaramiz
    # Keling, foydalanuvchiga o'sha kategoriya bo'yicha filtrlangan ro'yxatni tuzamiz:
    filtered_items = []
    for item in items:
        filtered_items.append(item)
        
    if not filtered_items:
        bot.send_message(chat_id, f"❌ '{cat_name}' kategoriyasida hozircha mahsulotlar yo'q.")
        return

    # Sessiyaga saqlaymiz
    catalog_sessions[chat_id] = {
        'category': cat_name,
        'index': 0,
        'items': filtered_items
    }
    
    send_filtered_catalog_slide(chat_id, 0)


def send_filtered_catalog_slide(chat_id, index):
    session_data = catalog_sessions.get(chat_id)
    if not session_data or not session_data['items']:
        return
        
    items_list = session_data['items']
    index = index % len(items_list)
    session_data['index'] = index
    
    item = items_list[index]
    image_url = item['image_filename']
    
    caption = (
        f"📂 <b>Kategoriya:</b> {session_data['category']}\n"
        f"📦 <b>Mahsulot:</b> {item['name']}\n"
        f"💰 <b>Narxi:</b> {safe_number(item['price']):,.0f} so‘m\n"
    )
    if item['description']:
        caption += f"📝 {item['description']}\n"
    
    caption += f"\n📄 Sahifa: {index + 1} / {len(items_list)}"

    # Slayd tugmalari
    markup = types.InlineKeyboardMarkup(row_width=3)
    prev_btn = types.InlineKeyboardButton("⬅️ Orqaga", callback_data="fcat_prev")
    counter_btn = types.InlineKeyboardButton(f"{index + 1}/{len(items_list)}", callback_data="fcat_noop")
    next_btn = types.InlineKeyboardButton("Keyingi ➡️", callback_data="fcat_next")
    
    if len(items_list) > 1:
        markup.add(prev_btn, counter_btn, next_btn)

    try:
        if image_url and (image_url.startswith('http://') or image_url.startswith('https://')):
            bot.send_photo(chat_id=chat_id, photo=image_url, caption=caption, parse_mode='HTML', reply_markup=markup)
        else:
            image_path = os.path.join(CATALOG_UPLOAD_FOLDER, os.path.basename(image_url or ''))
            if image_url and os.path.isfile(image_path):
                with open(image_path, 'rb') as photo:
                    bot.send_photo(chat_id=chat_id, photo=photo, caption=caption, parse_mode='HTML', reply_markup=markup)
            else:
                bot.send_message(chat_id, caption, parse_mode='HTML', reply_markup=markup)
    except Exception as exc:
        app.logger.exception('Katalog slayd xatosi: %s', exc)
        bot.send_message(chat_id, caption, parse_mode='HTML', reply_markup=markup)


# Kategoriya ichidagi slayd tugmalari (Oldinga / Orqaga)
@bot.callback_query_handler(func=lambda call: call.data.startswith('fcat_'))
def filtered_catalog_callback(call):
    chat_id = call.message.chat.id
    session_data = catalog_sessions.get(chat_id)
    
    if not session_data:
        bot.answer_callback_query(call.id, "Katalog sessiyasi tugagan, qaytadan tanlang.")
        return
        
    current_index = session_data['index']
    items_list = session_data['items']

    if call.data == 'fcat_next':
        current_index += 1
    elif call.data == 'fcat_prev':
        current_index -= 1
    elif call.data == 'fcat_noop':
        bot.answer_callback_query(call.id)
        return

    session_data['index'] = current_index % len(items_list)
    
    try:
        bot.delete_message(chat_id, call.message.message_id)
    except:
        pass
        
    send_filtered_catalog_slide(chat_id, session_data['index'])
    bot.answer_callback_query(call.id)


@bot.message_handler(
    func=lambda message: message.text
    in [
        '📊 Kunlik Hisobot',
        "🏪 AKB (Do'konlar & Qarz)",
        '👥 Agentlar boshqaruvi',
    ]
)
def admin_other_sections(message):
  if message.from_user.id != get_tenant_admin_id():
    return
  conn = get_db_connection()

  if message.text == '📊 Kunlik Hisobot':
    bugun = datetime.now().strftime('%Y-%m-%d')
    orders = conn.execute(
        'SELECT id, shop_name, total_sum, status FROM orders WHERE date LIKE ?',
        (f'{bugun}%',),
    ).fetchall()
    text = f'📊 <b>Bugungi buyurtmalar ({bugun}):</b>\n\n'
    inline_kb = types.InlineKeyboardMarkup()
    if not orders:
      text += "Hali buyurtma yo'q."
    for o in orders:
      t_sum = o['total_sum'] if o['total_sum'] is not None else 0
      text += (
          f"🆔 #{o['id']} | {o['shop_name']} | {t_sum:,.0f} so'm |"
          f" <b>{o['status']}</b>\n"
      )
      inline_kb.add(
          types.InlineKeyboardButton(
              f"⚙️ #{o['id']} Statusi", callback_data=f"mng_ord_{o['id']}"
          )
      )
    bot.send_message(
        message.chat.id, text, parse_mode='HTML', reply_markup=inline_kb
    )

  elif message.text == "🏪 AKB (Do'konlar & Qarz)":
    shops = conn.execute(
        'SELECT name, phone, debt, region FROM shops'
    ).fetchall()
    text = "<b>🏪 Do'konlar qarzlari:</b>\n\n"
    for s in shops:
      debt_val = s['debt'] if s['debt'] is not None else 0
      text += (
          f"🏢 {s['name']} ({s['region']}) — Qarz: {debt_val:,.0f} so'm\n"
      )
    bot.send_message(message.chat.id, text, parse_mode='HTML')

  elif message.text == '👥 Agentlar boshqaruvi':
    agents = conn.execute(
        "SELECT name, phone, role, tg_id FROM users WHERE role != 'admin'"
    ).fetchall()
    inline_kb = types.InlineKeyboardMarkup()
    text = '<b>👥 Agentlar va Sex xodimlari:</b>\n\n'
    for a in agents:
      status = (
          '✅ Faol'
          if any(r in a['role'] for r in ['agent', 'sex', 'zavsklad', 'ekspeditor'])
          else '⏳ Kutilmoqda'
      )
      text += f"👤 {a['name']} ({a['phone']}) - [{a['role']}] - {status}\n"
      if a['role'] == 'pending':
        inline_kb.add(
            types.InlineKeyboardButton(
                f"👍 {a['name']}ni tasdiqlash",
                callback_data=f"approve_{a['tg_id']}",
            )
        )
    bot.send_message(
        message.chat.id, text, parse_mode='HTML', reply_markup=inline_kb
    )
  conn.close()


@bot.callback_query_handler(func=lambda call: call.data.startswith('mng_ord_'))
def manage_order_status_menu(call):
  order_id = int(call.data.split('_')[-1])
  markup = types.InlineKeyboardMarkup()
  markup.row(
      types.InlineKeyboardButton(
          '🔄 Yangi', callback_data=f'st_yangi_{order_id}'
      ),
      types.InlineKeyboardButton(
          '🚚 Otgruzka', callback_data=f'st_otgruzka_{order_id}'
      ),
  )
  markup.row(
      types.InlineKeyboardButton(
          '✅ Yetkazildi', callback_data=f'st_done_{order_id}'
      ),
      types.InlineKeyboardButton(
          '❌ Bekor', callback_data=f'st_otmen_{order_id}'
      ),
  )
  bot.send_message(
      call.message.chat.id,
      f'🆔 #{order_id} - Statusni tanlang:',
      reply_markup=markup,
  )


@bot.callback_query_handler(func=lambda call: call.data.startswith('st_'))
def change_status_logic(call):
  _, mode, order_id = call.data.split('_')
  order_id = int(order_id)
  status_map = {
      'yangi': 'Yangi',
      'otgruzka': 'Otgruzka',
      'done': 'Yetkazildi',
      'otmen': 'Bekor',
  }
  new_status = status_map[mode]
  conn = get_db_connection()
  
  try:
      conn.execute('BEGIN IMMEDIATE')
      ord_data=conn.execute('SELECT id FROM orders WHERE id=?',(order_id,)).fetchone()
      v6_change_status(conn,order_id,new_status,'Telegram status')
      conn.commit()
  except Exception as exc:
      conn.rollback(); bot.answer_callback_query(call.id,str(exc)[:180],show_alert=True); return
  finally: conn.close()
  if new_status == 'Yetkazildi' and ord_data:
      pay_markup=types.InlineKeyboardMarkup()
      pay_markup.add(types.InlineKeyboardButton('💳 To‘lov kiritish',callback_data=f"order_pay_{order_id}"))
      bot.send_message(call.message.chat.id,
          f'✅ Status: <b>{new_status}</b> (#{order_id})\n'
          'Do‘kon pul to‘lagan bo‘lsa, to‘liq yoki qisman to‘lovni shu nakladnoyga kiriting.',
          parse_mode='HTML',reply_markup=pay_markup)
  else:
      bot.send_message(call.message.chat.id, f'✅ Status: <b>{new_status}</b>', parse_mode='HTML')


@bot.callback_query_handler(func=lambda call: call.data.startswith('approve_'))
def approve_agent_cb(call):
  agent_id = int(call.data.split('_')[-1])
  conn = get_db_connection()
  conn.execute(
      "UPDATE users SET role = 'agent' WHERE tg_id = ?", (agent_id,)
  )
  conn.commit()
  conn.close()
  bot.answer_callback_query(call.id, 'Foydalanuvchi tasdiqlandi!')
  try:
    bot.send_message(
        agent_id,
        "🎉 Sizning so'rovingiz tasdiqlandi! /start bosing",
        reply_markup=get_main_menu('agent'),
    )
  except:
    pass


@app.route('/add_shop', methods=['POST'])
def add_shop():
  name, phone, visit_days, region, landmark, inventory, territory = (
      request.form['name'],
      request.form['phone'],
      request.form.get('visit_days', ''),
      request.form.get('region', ''),
      request.form.get('landmark', ''),
      request.form.get('inventory', ''),
      request.form.get('territory', ''),
  )
  conn = get_db_connection()
  try:
    conn.execute(
        'INSERT INTO shops (name, phone, debt, visit_days, region, landmark, inventory, territory) VALUES (?, ?, 0, ?, ?, ?, ?, ?)',
        (name, phone, visit_days, region, landmark, inventory, territory),
    )
    conn.commit()
  except:
    pass
  conn.close()
  return redirect(url_for('index'))

@app.route('/update_order/<int:order_id>', methods=['POST'])
def update_order(order_id):
    shop_name = (request.form.get('shop_name') or '').strip()
    comment = request.form.get('comment', '').strip()
    price_type = request.form.get('price_type', 'optom')
    if price_type not in ('optom', 'chakana'):
        price_type = 'optom'
    try:
        discount = max(0.0, float((request.form.get('discount', '0') or '0').replace(',', '.')))
    except (TypeError, ValueError):
        return 'Chegirma summasi noto‘g‘ri kiritilgan.', 400
    if not shop_name:
        return 'Do‘kon nomini tanlang.', 400

    product_names = request.form.getlist('product_name')
    qtys = request.form.getlist('qty')
    conn = get_db_connection()
    try:
        old_order = conn.execute('SELECT * FROM orders WHERE id = ?', (order_id,)).fetchone()
        if not old_order:
            return 'Buyurtma topilmadi.', 404
        if old_order['status'] == 'Yetkazildi' and old_order['shop_name'] != shop_name:
            return 'Yetkazilgan buyurtmaning do‘konini almashtirishdan oldin holatini qaytaring.', 400

        conn.execute('BEGIN IMMEDIATE')
        if old_order['items_text']:
            for line in old_order['items_text'].splitlines():
                if not line.strip():
                    continue
                parts = line.split(' - ', 1)
                if len(parts) != 2:
                    continue
                old_name = parts[0].strip()
                try:
                    old_qty = float(parts[1].split('x', 1)[0].strip().replace(',', '.'))
                except (ValueError, TypeError):
                    continue
                if old_qty > 0:
                    conn.execute('UPDATE products SET stock = stock + ? WHERE name = ?', (old_qty, old_name))
                    if conn.execute('SELECT changes()').fetchone()[0]:
                        record_stock_movement(conn, old_name, old_qty, 'Buyurtma tahriri — eski qoldiq qaytarildi', str(order_id))

        total_sum = 0.0
        cost_total = 0.0
        items = []
        for i, p_name in enumerate(product_names):
            p_name = (p_name or '').strip()
            if not p_name:
                continue
            if i >= len(qtys):
                raise ValueError(f'{p_name}: miqdor kiritilmagan.')
            try:
                qty = float((qtys[i] or '0').replace(',', '.'))
            except (ValueError, TypeError):
                raise ValueError(f'{p_name}: miqdor noto‘g‘ri.')
            if qty <= 0:
                raise ValueError(f'{p_name}: miqdor noldan katta bo‘lishi kerak.')
            prod = conn.execute('SELECT id, name, optom_price, chakana_price, cost_price, stock FROM products WHERE name = ?', (p_name,)).fetchone()
            if not prod:
                raise ValueError(f'{p_name}: mahsulot topilmadi.')
            stock = safe_number(prod['stock'])
            if stock < qty:
                raise ValueError(f'Omborda {p_name} yetarli emas. Qoldiq: {stock:g}')
            price = safe_number(prod['optom_price']) if price_type == 'optom' else safe_number(prod['chakana_price'] or prod['optom_price'])
            subtotal = price * qty
            total_sum += subtotal
            cost_total += safe_number(prod['cost_price']) * qty
            items.append(f"{p_name} - {qty:g}x = {subtotal:,.0f} so'm")
            conn.execute('UPDATE products SET stock = stock - ? WHERE id = ?', (qty, prod['id']))
            record_stock_movement(conn, p_name, -qty, 'Buyurtma tahriri', str(order_id))

        discount = min(discount, total_sum)
        final_sum = max(0.0, total_sum - discount)
        if old_order['status'] == 'Yetkazildi':
            delta = final_sum - safe_number(old_order['total_sum'])
            if abs(delta) > 0.000001:
                shop = conn.execute('SELECT debt FROM shops WHERE name = ?', (shop_name,)).fetchone()
                if shop:
                    conn.execute('UPDATE shops SET debt = ? WHERE name = ?',
                                 (max(0.0, safe_number(shop['debt']) + delta), shop_name))

        conn.execute("""UPDATE orders SET shop_name = ?, total_sum = ?, items_text = ?, price_type = ?,
                        discount = ?, comment = ?, cost_total = ? WHERE id = ?""",
                     (shop_name, final_sum, '\n'.join(items), price_type, discount, comment, cost_total, order_id))
        log_audit(conn, 'Buyurtma tahrirlandi', 'order', order_id,
                  f"Eski: do‘kon={old_order['shop_name']}; jami={safe_number(old_order['total_sum']):.2f}; holat={old_order['status']}; mahsulotlar={(old_order['items_text'] or '')[:350]}. Yangi: do‘kon={shop_name}; jami={final_sum:.2f}; chegirma={discount:.2f}; narx_turi={price_type}; mahsulotlar={' | '.join(items)[:350]}")
        conn.commit()
    except ValueError as exc:
        conn.rollback()
        return str(exc), 400
    except Exception as exc:
        conn.rollback()
        print('Buyurtmani tahrirlash xatosi:', exc)
        return 'Buyurtmani saqlashda xato yuz berdi. O‘zgarishlar saqlanmadi.', 500
    finally:
        conn.close()
    return redirect(url_for('index'))

@app.route('/update_shop/<int:shop_id>', methods=['POST'])
def update_shop(shop_id):
  name = request.form.get('name', '').strip()
  phone = request.form.get('phone', '').strip()
  region = request.form.get('region', '')
  landmark = request.form.get('landmark', '')
  visit_days = request.form.get('visit_days', '')
  inventory = request.form.get('inventory', '')
  territory = request.form.get('territory', '')

  if not name:
    return 'Do‘kon nomini kiriting.', 400
  conn = get_db_connection()
  try:
    old_shop = conn.execute('SELECT * FROM shops WHERE id=?',(shop_id,)).fetchone()
    if not old_shop:
      conn.close(); return 'Do‘kon topilmadi.',404
    conn.execute(
        'UPDATE shops SET name = ?, phone = ?, region = ?, landmark = ?, visit_days = ?, inventory = ?, territory = ? WHERE id = ?',
        (name, phone, region, landmark, visit_days, inventory, territory, shop_id),
    )
    log_audit(conn, 'Do‘kon tahrirlandi', 'shop', shop_id, f"Eski: nomi={old_shop['name']}; telefon={old_shop['phone']}; hudud={old_shop['territory'] or old_shop['region']}. Yangi: nomi={name}; telefon={phone}; hudud={territory or region}")
    conn.commit()
  except sqlite3.IntegrityError:
    conn.rollback()
    return 'Bunday nomdagi do‘kon allaqachon mavjud.', 400
  except Exception as e:
    conn.rollback()
    print('Do‘konni tahrirlash xatosi:', e)
    return 'Do‘konni saqlashda xato yuz berdi.', 500
  finally:
    conn.close()
  return redirect(url_for('index'))


@app.route('/update_product/<int:prod_id>', methods=['POST'])
def update_product(prod_id):
  # XOJI_PRICE_ONLY_V1
  raw_name = request.form.get('name', '')
  name = raw_name.strip()
  price_only = request.form.get('save_mode') == 'prices'
  category = request.form.get('category', 'Boshqa').strip() or 'Boshqa'
  stock = safe_number(request.form.get('stock', 0), minimum=0)
  cost_price = safe_number(request.form.get('cost_price', 0), minimum=0)
  optom_price = safe_number(request.form.get('optom_price', 0), minimum=0)
  chakana_price = safe_number(request.form.get('chakana_price', optom_price), minimum=0)
  agent_percent = safe_number(request.form.get('agent_percent', 5), minimum=0, maximum=100)

  if not price_only and not name:
    return 'Mahsulot nomini kiriting.', 400
  conn = get_db_connection()
  try:
    if not conn.in_transaction: conn.execute('BEGIN IMMEDIATE')
    old_product = conn.execute('SELECT * FROM products WHERE id=?',(prod_id,)).fetchone()
    if not old_product:
      conn.close(); return 'Mahsulot topilmadi.',404
    if price_only:
      import math
      try:
        prices = [float(request.form[k]) for k in ('cost_price','optom_price','chakana_price')]
        if not all(math.isfinite(v) and v >= 0 for v in prices): raise ValueError()
      except (KeyError, ValueError, TypeError):
        return 'Narxlarni to‘g‘ri kiriting.', 400
      conn.execute('UPDATE products SET cost_price=?, optom_price=?, chakana_price=? WHERE id=?', (*prices, prod_id))
      log_audit(conn, 'Mahsulot narxlari tahrirlandi', 'product', prod_id, str(prices))
      conn.commit()
      return redirect(url_for('index')+'#tab-inventory')
    if name == str(old_product['name']).strip():
      name = old_product['name']
    elif conn.execute('SELECT 1 FROM products WHERE id<>? AND lower(trim(name))=lower(trim(?))', (prod_id,name)).fetchone():
      return 'Bu nomdagi mahsulot mavjud. Faqat narxlarni saqlash tugmasidan foydalaning.', 409
    conn.execute(
        'UPDATE products SET name = ?, category = ?, stock = ?, cost_price ='
        ' ?, optom_price = ?, chakana_price = ?, agent_percent = ? WHERE id = ?',
        (
            name,
            category,
            stock,
            cost_price,
            optom_price,
            chakana_price,
            agent_percent,
            prod_id,
        ),
    )
    log_audit(conn, 'Mahsulot tahrirlandi', 'product', prod_id, f"Eski: nomi={old_product['name']}; qoldiq={safe_number(old_product['stock'])}; tannarx={safe_number(old_product['cost_price'])}; optom={safe_number(old_product['optom_price'])}; chakana={safe_number(old_product['chakana_price'])}. Yangi: nomi={name}; qoldiq={stock}; tannarx={cost_price}; optom={optom_price}; chakana={chakana_price}")
    conn.commit()
  except Exception as e:
    conn.rollback()
    print('Mahsulotni tahrirlash xatosi:', e)
    return 'Mahsulotni saqlashda xato yuz berdi. O‘zgarishlar saqlanmadi.', 500
  finally:
    conn.close()
  return redirect(url_for('index')+'#tab-inventory')


@app.route('/adjust_stock_web', methods=['POST'])
def adjust_stock_web():
  if not request.form.get('correction_reason','').strip(): return 'Korrektirovka sababini kiriting.',400
  prod_id = request.form.get('prod_id')
  action = request.form.get('action')
  qty = safe_number(request.form.get('qty', 0), minimum=0)
  if qty <= 0:
    return 'Miqdor noldan katta bo‘lishi kerak.', 400

  conn = get_db_connection()
  product = conn.execute('SELECT name, stock FROM products WHERE id = ?', (prod_id,)).fetchone()
  if not product:
    conn.close()
    return 'Mahsulot topilmadi.', 404
  if action == 'minus' and safe_number(product['stock']) < qty:
    conn.close()
    return 'Omborda yetarli mahsulot yo‘q.', 400
  if action == 'plus':
    conn.execute(
        'UPDATE products SET stock = stock + ? WHERE id = ?', (qty, prod_id)
    )
  elif action == 'minus':
    conn.execute(
        'UPDATE products SET stock = stock - ? WHERE id = ?', (qty, prod_id)
    )
  else:
    conn.close()
    return 'Noto‘g‘ri amal.', 400
  record_stock_movement(conn, product['name'], qty if action == 'plus' else -qty, 'Qo‘lda tuzatish', 'Web panel')
  log_audit(conn, 'Ombor qoldig‘i o‘zgartirildi', 'product', prod_id, f'{action}:{qty}')
  conn.commit()
  conn.close()
  return redirect(url_for('index'))


@app.route('/add_agent_web', methods=['POST'])
def add_agent_web():
  from flask import flash
  if not session.get('logged_in') or session.get('role') != 'admin' or not session.get('tenant_id'):
    abort(403)
  target = url_for('index') + '#tab-agents'
  name = (request.form.get('name') or '').strip()
  phone = (request.form.get('phone') or '').strip()
  raw_id = (request.form.get('tg_id') or '').strip()
  role = request.form.get('role', 'agent')
  territory = request.form.get('territory', '')
  salary_percent = safe_number(request.form.get('salary_percent', '5'), default=5.0, minimum=0, maximum=100)
  if not name or role not in ('agent','sex','zavsklad','ekspeditor','agent,sex'):
    flash('Ism va rolni tekshiring.', 'danger')
    return redirect(target)
  try:
    tg_id = int(raw_id) if raw_id else None
    if tg_id is not None and not 0 < tg_id < 8000000000000000000:
      raise ValueError()
  except ValueError:
    flash('Telegram ID noto‘g‘ri.', 'danger')
    return redirect(target)
  conn = None
  try:
    conn = get_db_connection()
    conn.execute('BEGIN IMMEDIATE')
    if tg_id is None:
      m = conn.execute('SELECT MAX(tg_id) FROM users WHERE tg_id >= 8000000000000000000').fetchone()[0]
      tg_id = m + 1 if m is not None else 8000000000000000000
    conn.execute('INSERT INTO users (tg_id,name,phone,role,territory,salary_percent) VALUES (?,?,?,?,?,?)', (tg_id,name,phone,role,territory,salary_percent))
    conn.commit()
    flash('Xodim muvaffaqiyatli qo‘shildi: ' + name, 'success')
  except sqlite3.IntegrityError:
    if conn: conn.rollback()
    flash('Xodim saqlanmadi: ID band yoki baza cheklovi mavjud.', 'danger')
    app.logger.exception('Xodim qo‘shish xatosi')
  except Exception:
    if conn: conn.rollback()
    flash('Xodim saqlanmadi. Render Logs bo‘limini tekshiring.', 'danger')
    app.logger.exception('Xodim qo‘shish xatosi')
  finally:
    if conn: conn.close()
  return redirect(target)


@app.route('/import_shops_excel', methods=['POST'])
def import_shops_excel():
  if 'excel_file' not in request.files:
    return redirect(url_for('index'))
  file = request.files['excel_file']
  if file.filename == '':
    return redirect(url_for('index'))

  try:
    df = pd.read_excel(file, engine='openpyxl')
    conn = get_db_connection()
    cursor = conn.cursor()

    for _, row in df.iterrows():
      name = str(
          row.get('name', row.get("Do'kon nomi", row.get('Magazin', '')))
      ).strip()
      if not name or name == 'nan':
        continue
      phone = str(row.get('phone', row.get('Telefon', row.get('Tel', '')))).strip()
      region = str(row.get('region', row.get('Hudud', row.get('Rayon', '')))).strip()
      landmark = str(
          row.get('landmark', row.get('Orienter', row.get("Mo'ljal", '')))
      ).strip()
      visit_days = str(
          row.get(
              'visit_days', row.get('Tashrif kunlari', row.get('Kunlar', ''))
          )
      ).strip()
      inventory = str(
          row.get(
              'inventory', row.get('Inventar', row.get('Jihoz', ''))
          )
      ).strip()

      debt_val = 0
      for d_key in ['debt', 'Qarz', 'Balans', 'Borg']:
        if d_key in row and pd.notna(row[d_key]):
          try:
            debt_val = float(row[d_key])
            break
          except:
            pass

      cursor.execute(
          '''INSERT INTO shops (name, phone, debt, visit_days, region, landmark, inventory) 
                       VALUES (?, ?, ?, ?, ?, ?, ?)
                       ON CONFLICT(name) DO UPDATE SET 
                       phone=excluded.phone, region=excluded.region, landmark=excluded.landmark, 
                       visit_days=excluded.visit_days, inventory=excluded.inventory''',
          (
              name,
              phone if phone != 'nan' else '',
              debt_val,
              visit_days if visit_days != 'nan' else '',
              region if region != 'nan' else '',
              landmark if landmark != 'nan' else '',
              inventory if inventory != 'nan' else '',
          ),
      )

    conn.commit()
    conn.close()
  except Exception as e:
    app.logger.exception('Excel import xatosi'); return 'Excel import bajarilmadi. XLSX fayl va ustunlarni tekshiring.',400

  return redirect(url_for('index'))


@app.route('/import_products_excel', methods=['POST'])
def import_products_excel():
  if 'excel_file' not in request.files:
    return redirect(url_for('index'))
  file = request.files['excel_file']
  if file.filename == '':
    return redirect(url_for('index'))

  try:
    df = pd.read_excel(file, engine='openpyxl')
    conn = get_db_connection()
    cursor = conn.cursor()

    for _, row in df.iterrows():
      name = str(
          row.get('name', row.get('Mahsulot', row.get('Tovar nomi', '')))
      ).strip()
      if not name or name == 'nan':
        continue
      category = str(
          row.get('category', row.get('Kategoriya', 'Boshqa'))
      ).strip()
      if not category or category == 'nan':
        category = 'Boshqa'

      stock_val = 0
      for s_key in ['stock', 'Qoldiq', 'Soni', 'Miqdor']:
        if s_key in row and pd.notna(row[s_key]):
          try:
            stock_val = float(row[s_key])
            break
          except:
            pass

      cost_val = 0
      for c_key in ['cost_price', 'Tannarx', 'Tan narx']:
        if c_key in row and pd.notna(row[c_key]):
          try:
            cost_val = float(row[c_key])
            break
          except:
            pass

      optom_val = 0
      for o_key in ['optom_price', 'Optom', 'Optom narx']:
        if o_key in row and pd.notna(row[o_key]):
          try:
            optom_val = float(row[o_key])
            break
          except:
            pass

      chakana_val = optom_val
      for ch_key in ['chakana_price', 'Chakana', 'Chakana narx']:
        if ch_key in row and pd.notna(row[ch_key]):
          try:
            chakana_val = float(row[ch_key])
            break
          except:
            pass

      cursor.execute(
          '''INSERT INTO products (name, category, stock, cost_price, optom_price, chakana_price) 
                       VALUES (?, ?, ?, ?, ?, ?)
                       ON CONFLICT(name) DO UPDATE SET 
                       category=excluded.category, stock=excluded.stock, 
                       cost_price=excluded.cost_price, optom_price=excluded.optom_price, 
                       chakana_price=excluded.chakana_price''',
          (name, category, stock_val, cost_val, optom_val, chakana_val),
      )

    conn.commit()
    conn.close()
  except Exception as e:
    print('Sklad Excel import xatosi:', e)

  return redirect(url_for('index'))


@app.route('/approve_agent/<int:tg_id>', methods=['POST'])
def web_approve_agent(tg_id):
  conn = get_db_connection()
  pending = conn.execute("SELECT phone FROM users WHERE tg_id=? AND role='pending'",(tg_id,)).fetchone()
  if not pending or any(xa_phone_key(pending['phone']) and xa_phone_key(pending['phone'])==xa_phone_key(a['phone']) for a in conn.execute("SELECT phone FROM users WHERE role!='pending'")):
    conn.close(); return 'Agentlar bo‘limida registratsiya so‘rovini biriktiring.', 409
  conn.execute("UPDATE users SET role = 'agent' WHERE tg_id = ? AND role='pending'", (tg_id,))
  conn.commit()
  conn.close()
  try:
    bot.send_message(
        tg_id,
        "🎉 Sizning so'rovingiz tasdiqlandi! /start bosing",
        reply_markup=get_main_menu('agent'),
    )
  except:
    pass
  return redirect(url_for('index'))


@app.route('/delete_agent/<int:tg_id>', methods=['POST'])
def web_delete_agent(tg_id):
  conn = get_db_connection()
  conn.execute('DELETE FROM users WHERE tg_id = ?', (tg_id,))
  conn.commit()
  conn.close()
  return redirect(url_for('index'))


@app.route('/update_agent/<int:tg_id>', methods=['POST'])
def update_agent(tg_id):
  name = request.form.get('name', '').strip()
  phone = request.form.get('phone', '').strip()
  role = request.form.get('role', 'agent').strip()
  territory = request.form.get('territory', '')
  try:
    salary_percent = float((request.form.get('salary_percent', '5') or '5').replace(',', '.'))
    salary_percent = min(100.0, max(0.0, salary_percent))
  except (TypeError, ValueError):
    salary_percent = 5.0

  if not name:
    return 'Agent nomini kiriting.', 400
  if not session.get('logged_in') or session.get('role') != 'admin' or not session.get('tenant_id'):
    return 'Ruxsat yo‘q', 403
  conn = apk_db(session['tenant_id'])
  try:
    conn.execute('BEGIN IMMEDIATE')
    old = conn.execute('SELECT * FROM users WHERE tg_id=?', (tg_id,)).fetchone()
    if not old: raise ValueError('Agent topilmadi')
    new_id = tg_id
    if 'telegram_id' in request.form:
      raw = request.form['telegram_id'].strip()
      if raw:
        if not raw.isascii() or not raw.isdigit() or not 0 < int(raw) < 2**52: raise ValueError('Telegram ID noto‘g‘ri')
        new_id = int(raw)
        if new_id == get_tenant_admin_id(): raise ValueError('Bu Telegram ID administratorga tegishli')
      elif tg_id < 8000000000000000000:
        m = conn.execute('SELECT MAX(tg_id) FROM users WHERE tg_id>=8000000000000000000').fetchone()[0]
        new_id = (m+1) if m is not None else 8000000000000000000
    if new_id != tg_id:
      if conn.execute('SELECT 1 FROM users WHERE tg_id=?',(new_id,)).fetchone(): raise ValueError('Telegram ID boshqa xodimga biriktirilgan')
      for table,col in [('xa_pay_rates','agent_id'),('xa_pay_awards','agent_id'),('xa_pay_goal_rewards','agent_id'),('agent_kpi','agent_id'),('xa_agent_categories','agent_id'),('xa_agent_category_mode','agent_id'),('apk_accounts','agent_id'),('apk_orders','agent_id'),('staff_locations','tg_id')]:
        if conn.execute('SELECT 1 FROM sqlite_master WHERE type=\'table\' AND name=?',(table,)).fetchone():
          conn.execute(f'UPDATE {table} SET {col}=? WHERE {col}=?',(new_id,tg_id))
    conn.execute('UPDATE users SET tg_id=?,name=?,phone=?,role=?,territory=?,salary_percent=? WHERE tg_id=?',(new_id,name,phone,role,territory,salary_percent,tg_id))
    conn.execute('UPDATE users SET can_add_shop=? WHERE tg_id=?',(int(request.form.get('can_add_shop')=='1'),new_id))
    action=request.form.get('apk_action','keep')
    if action=='block': conn.execute('DELETE FROM apk_accounts WHERE agent_id=?',(new_id,))
    elif action=='save':
      if role!='agent' or not apk_allowed(xa_tenant(session['tenant_id'])): raise ValueError('APK moduli yoki agent roli faol emas')
      login=request.form.get('apk_login','').strip(); pw=request.form.get('apk_password','')
      acc=conn.execute('SELECT pw FROM apk_accounts WHERE agent_id=?',(new_id,)).fetchone()
      if not login or len(login)>100 or (pw and not 8<=len(pw)<=256) or (not pw and not acc): raise ValueError('Login va kamida 8 belgili parol kiriting')
      conn.execute('INSERT INTO apk_accounts VALUES(?,?,?) ON CONFLICT(agent_id) DO UPDATE SET login=excluded.login,pw=excluded.pw',(new_id,login,generate_password_hash(pw) if pw else acc['pw']))
    log_audit(conn,'Agent tahrirlandi','agent',new_id,'Telegram / APK sozlamalari')
    conn.commit()
  except (ValueError,sqlite3.IntegrityError) as e:
    conn.rollback(); return escape(str(e)),400
  except Exception:
    conn.rollback(); app.logger.exception('Agent tahrirlash'); return 'Saqlashda xato',500
  finally: conn.close()
  return redirect('/workspace#tab-agents')


@bot.message_handler(func=lambda message: message.text == '🌐 Web kabinetim')
def send_staff_web_cabinet(message):
    tg_id = message.from_user.id
    conn = get_db_connection()
    user = conn.execute('SELECT role, name FROM users WHERE tg_id = ?', (tg_id,)).fetchone()
    conn.close()
    if not user or not user['role'] or user['role'] == 'pending':
        bot.send_message(message.chat.id, 'Kabinet ochilmadi: Telegram ID hali tasdiqlanmagan.')
        return
    markup = types.InlineKeyboardMarkup()
    markup.add(types.InlineKeyboardButton('🌐 Shaxsiy web kabinetni ochish', web_app=types.WebAppInfo(url=make_staff_web_url(tg_id))))
    bot.send_message(message.chat.id, f"Salom, {user['name']}! Sizning rolingiz: {user['role']}. Havola 15 daqiqa amal qiladi.", reply_markup=markup)


STAFF_WEB_TEMPLATE = """
<!doctype html><html lang="uz"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>Xoji Aka — Xodim kabineti</title><link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet"><style>body{background:#f4f6fa}.wrap{max-width:850px;margin:20px auto;padding:12px}.card{border:0;border-radius:15px;box-shadow:0 3px 14px #0000000b;margin-bottom:14px}.muted{color:#64748b}</style></head><body><main class="wrap">
<div class="card p-3 text-white" style="background:#173b69"><h4 class="mb-1">Xoji Aka — {{ role_label }}</h4><div>{{ name }} · Telegram ID: {{ tg_id }}</div><small>Hudud: {{ territory or 'Barcha hududlar' }}</small></div>
{% if error %}<div class="alert alert-warning">{{ error }}</div>{% endif %}
{% if role_has_agent %}<div class="card p-3"><h5>📦 Mening buyurtmalarim</h5><div class="table-responsive"><table class="table table-sm"><thead><tr><th>ID</th><th>Do‘kon</th><th>Summa</th><th>Holat</th><th>Sana</th></tr></thead><tbody>{% for o in orders %}<tr><td>#{{o['id']}}</td><td>{{o['shop_name']}}</td><td>{{'{:,.0f}'.format(o['total_sum'] or 0)}} so‘m</td><td>{{o['status']}}</td><td>{{o['date']}}</td></tr>{% else %}<tr><td colspan="5">Buyurtmalar yo‘q</td></tr>{% endfor %}</tbody></table></div></div><div class="card p-3"><h5>🏪 Hududimdagi do‘konlar va qarzdorlik</h5><div class="table-responsive"><table class="table table-sm"><thead><tr><th>Do‘kon</th><th>Hudud</th><th>Qarz</th></tr></thead><tbody>{% for sh in shops %}<tr><td>{{sh['name']}}</td><td>{{sh['territory'] or sh['region'] or '—'}}</td><td>{{'{:,.0f}'.format(sh['debt'] or 0)}} so‘m</td></tr>{% else %}<tr><td colspan="3">Do‘konlar yo‘q</td></tr>{% endfor %}</tbody></table></div></div>{% endif %}
{% if role_key == 'zavsklad' or role_key == 'sex' %}<div class="card p-3"><h5>📋 Ombor qoldiqlari</h5><div class="table-responsive"><table class="table table-sm"><thead><tr><th>Mahsulot</th><th>Qoldiq</th><th>Kategoriya</th></tr></thead><tbody>{% for p in products %}<tr><td>{{p['name']}}</td><td>{{p['stock']}}</td><td>{{p['category']}}</td></tr>{% endfor %}</tbody></table></div></div>{% endif %}
{% if role_key == 'zavsklad' %}<div class="card p-3"><h5>🧾 Yig‘ish kutilayotgan buyurtmalar</h5>{% for o in orders %}<div class="border rounded p-2 mb-2"><b>#{{o['id']}} — {{o['shop_name']}}</b><div>{{o['items_text']}}</div><div>Jami: {{'{:,.0f}'.format(o['total_sum'] or 0)}} so‘m · {{o['status']}}</div>{% if o['status'] == 'Yangi' %}<form method="post" class="mt-2"><input type="hidden" name="action" value="status"><input type="hidden" name="order_id" value="{{o['id']}}"><input type="hidden" name="new_status" value="Otgruzka"><button class="btn btn-primary btn-sm">Yig‘ildi — ekspeditorga berish</button></form>{% endif %}</div>{% else %}<p>Yangi buyurtmalar yo‘q.</p>{% endfor %}</div>{% endif %}
{% if role_key == 'ekspeditor' %}<div class="card p-3"><h5>🚚 Yetkazilishi kerak buyurtmalar</h5>{% for o in orders %}<div class="border rounded p-2 mb-2"><b>#{{o['id']}} — {{o['shop_name']}}</b><div>{{o['items_text']}}</div><div>Jami: {{'{:,.0f}'.format(o['total_sum'] or 0)}} so‘m · {{o['status']}}</div>{% if o['status'] in ['Yangi','Otgruzka'] %}<form method="post" class="mt-2"><input type="hidden" name="action" value="status"><input type="hidden" name="order_id" value="{{o['id']}}"><input type="hidden" name="new_status" value="Yetkazildi"><button class="btn btn-success btn-sm">Yetkazildi deb tasdiqlash</button></form>{% endif %}</div>{% else %}<p>Yetkaziladigan buyurtmalar yo‘q.</p>{% endfor %}</div><div class="card p-3"><h5>💰 To‘lov so‘rovlari</h5><p class="muted">To‘lovni rasmiylashtirish va tasdiqlashning mavjud botdagi tartibi saqlanadi.</p>{% for r in payments %}<div class="border-bottom py-2">{{r['shop_name']}} — {{'{:,.0f}'.format(r['amount'] or 0)}} so‘m · {{r['status']}} <small class="muted">{{r['date']}}</small></div>{% else %}<p>To‘lov so‘rovlari yo‘q.</p>{% endfor %}</div>{% endif %}
<div class="text-center muted small mb-4">Xodim kabineti · Ma’lumotlar Telegram ID bo‘yicha filtrlanadi</div></main></body></html>
"""

@app.route('/staff_app/<int:tg_id>', methods=['GET', 'POST'])
@app.route('/staff_app/<int:tg_id>/', methods=['GET', 'POST'])
def staff_webapp(tg_id):
    if not verify_staff_link(tg_id):
        return "Havola yaroqsiz yoki muddati tugagan. Telegram botga qaytib, '🌐 Web kabinetim' tugmasini qayta bosing.", 403
    conn = get_db_connection()
    user = conn.execute('SELECT * FROM users WHERE tg_id = ?', (tg_id,)).fetchone()
    if not user or not user['role'] or user['role'] == 'pending':
        conn.close()
        return 'Telegram foydalanuvchisi tasdiqlanmagan.', 403
    role = user['role'] or ''
    role_lower = role.casefold()
    role_key = 'admin' if 'admin' in role_lower else ('agent' if 'agent' in role_lower else ('sex' if 'sex' in role_lower else ('zavsklad' if 'zavsklad' in role_lower else ('ekspeditor' if 'ekspeditor' in role_lower else 'unknown'))))
    if role_key not in ('agent', 'sex', 'zavsklad', 'ekspeditor'):
        conn.close()
        return 'Bu xodim uchun web kabinet ruxsati yoqilmagan.', 403
    error = ''
    if request.method == 'POST':
        action = request.form.get('action')
        order_id = safe_number(request.form.get('order_id'), 0, minimum=1)
        new_status = request.form.get('new_status', '')
        allowed = (role_key == 'zavsklad' and new_status == 'Otgruzka') or (role_key == 'ekspeditor' and new_status == 'Yetkazildi')
        order = conn.execute('SELECT * FROM orders WHERE id = ?', (int(order_id),)).fetchone() if order_id else None
        if action == 'status' and allowed and order:
            if role_key == 'zavsklad' and order['status'] != 'Yangi':
                error = 'Faqat Yangi holatdagi buyurtmani ekspeditorga berish mumkin.'
            elif role_key == 'ekspeditor' and order['status'] not in ('Yangi', 'Otgruzka'):
                error = 'Bu buyurtma yetkazish uchun mavjud emas.'
            else:
                old_status = order['status']
                conn.execute('UPDATE orders SET status = ? WHERE id = ?', (new_status, int(order_id)))
                conn.execute('INSERT INTO order_status_history (order_id, status, changed_at) VALUES (?, ?, ?)', (int(order_id), new_status, datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
                log_audit(conn, 'Buyurtma holati web kabinetdan o‘zgartirildi', 'order', int(order_id), f'{old_status} -> {new_status}; xodim={user["name"]}; tg_id={tg_id}')
                if new_status == 'Yetkazildi':
                    shop = conn.execute('SELECT debt FROM shops WHERE name = ?', (order['shop_name'],)).fetchone()
                    if shop:
                        conn.execute('UPDATE shops SET debt = COALESCE(debt,0) + ? WHERE name = ?', (safe_number(order['total_sum']), order['shop_name']))
                conn.commit()
        else:
            error = 'Bu amal sizning rolingizga ruxsat etilmagan yoki buyurtma topilmadi.'
    # Xodimlar faqat vazifasiga kerakli doiradagi buyurtmalarni ko‘radi.
    if role_key == 'agent':
        orders = conn.execute('SELECT * FROM orders WHERE agent_name = ? ORDER BY id DESC LIMIT 50', (user['name'],)).fetchall()
        territory = user['territory'] or ''
        if territory:
            shops = conn.execute("SELECT * FROM shops WHERE territory = ? OR territory = '' ORDER BY name", (territory,)).fetchall()
        else:
            shops = conn.execute('SELECT * FROM shops ORDER BY name').fetchall()
    elif role_key == 'zavsklad':
        orders = conn.execute("SELECT * FROM orders WHERE status = 'Yangi' ORDER BY id DESC LIMIT 100").fetchall()
        shops = []
        territory = user['territory'] or ''
    elif role_key == 'ekspeditor':
        orders = conn.execute("SELECT * FROM orders WHERE status IN ('Yangi','Otgruzka') ORDER BY id DESC LIMIT 100").fetchall()
        shops = []
        territory = user['territory'] or ''
    elif role_key == 'sex':
        orders = []
        shops = []
        territory = user['territory'] or ''
    elif role_key == 'admin':
        orders = conn.execute('SELECT * FROM orders ORDER BY id DESC LIMIT 50').fetchall()
        shops = conn.execute('SELECT * FROM shops ORDER BY name').fetchall()
        territory = user['territory'] or ''
    else:
        # Noma'lum yoki hali belgilanmagan rolga umumiy ma'lumotlar ochilmaydi.
        orders = []
        shops = []
        territory = user['territory'] or ''
    products = conn.execute('SELECT * FROM products ORDER BY name').fetchall() if role_key in ('zavsklad','sex','admin') else []
    payments = conn.execute('SELECT * FROM payment_requests WHERE ekspeditor_name = ? ORDER BY id DESC LIMIT 30', (user['name'],)).fetchall() if role_key == 'ekspeditor' else []
    conn.close()
    role_labels = {'agent':'Agent kabineti','zavsklad':'Zavsklad kabineti','ekspeditor':'Ekspeditor kabineti','sex':'Sex xodimi kabineti','admin':'Admin kabineti'}
    return render_template_string(STAFF_WEB_TEMPLATE, name=user['name'], tg_id=tg_id, role_key=role_key, role_label=role_labels.get(role_key, 'Xodim kabineti'), territory=territory, orders=orders, shops=shops, products=products, payments=payments, error=error, role_has_agent=(role_key == 'agent'))


AGENT_WEBAPP_TEMPLATE = """
<!DOCTYPE html>
<html lang="uz">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Agent Kabineti — {{ agent_name }}</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.0/font/bootstrap-icons.css">
    <style>
        body { background: #f8fafc; font-family: 'Inter', sans-serif; padding-bottom: 40px; }
        .mobile-container { max-width: 600px; margin: auto; padding: 15px; }
        .card-mobile { background: #fff; border-radius: 14px; padding: 16px; margin-bottom: 15px; box-shadow: 0 2px 6px rgba(0,0,0,0.04); border: 1px solid #e2e8f0; }
    </style>
</head>
<body>
<div class="mobile-container">
    <div class="d-flex justify-content-between align-items-center mb-3 bg-primary text-white p-3 rounded-4 shadow-sm">
        <div>
            <h5 class="fw-bold mb-0">👤 {{ agent_name }}</h5>
            <small>Hudud: <b>{{ agent_territory or 'Barchasi' }}</b></small>
        </div>
        <a href="https://t.me/" class="btn btn-sm btn-light text-primary fw-bold">Botga qaytish</a>
    </div>

    <div class="card-mobile">
        <h6 class="fw-bold mb-2">📍 Do‘konga tashrifni GPS bilan qayd etish</h6>
        <form method="POST" id="agentGpsForm">
            <input type="hidden" name="action" value="mark_visit">
            <select name="shop_id" class="form-select mb-2" required><option value="">Do‘konni tanlang</option>{% for s in shops %}<option value="{{s['id']}}">{{s['name']}}</option>{% endfor %}</select>
            <input type="hidden" name="latitude" id="agentLat"><input type="hidden" name="longitude" id="agentLon">
            <input type="number" name="interval_days" class="form-control mb-2" min="1" max="60" value="7" placeholder="Keyingi tashrif (kun)">
            <button type="button" class="btn btn-outline-primary w-100 mb-2" onclick="agentGPS()">GPS joylashuvni olish</button>
            <button class="btn btn-success w-100">Tashrifni tasdiqlash</button><small id="agentGpsStatus" class="text-muted d-block mt-2">GPS olish uchun ruxsat bering.</small>
        </form>
    </div>
    <script>function agentGPS(){let s=document.getElementById('agentGpsStatus');if(!navigator.geolocation){s.textContent='GPS qo‘llanmaydi';return;}s.textContent='GPS olinmoqda...';navigator.geolocation.getCurrentPosition(p=>{document.getElementById('agentLat').value=p.coords.latitude;document.getElementById('agentLon').value=p.coords.longitude;s.textContent='GPS olindi';},e=>s.textContent='GPS xatosi: '+e.message,{enableHighAccuracy:true,timeout:15000});}</script>
    <div class="card-mobile">
        <h6 class="fw-bold text-primary mb-3"><i class="bi bi-cart-plus me-1"></i>Yangi Buyurtma Kiritish</h6>
        <form method="POST">
            <div class="mb-3">
                <label class="form-label small fw-bold">Do'konni tanlang:</label>
                <select name="shop_name" class="form-select" required>
                    <option value="">-- Do'kon tanlang --</option>
                    {% for s in shops if s.xa_active_flag %}<option value="{{ s['name'] }}">{{ s['name'] }} ({{ s['region'] }})</option>{% endfor %}
                </select>
            </div>
            <div class="mb-3">
                <label class="form-label small fw-bold">Narx turi:</label>
                <select name="price_type" class="form-select">
                    <option value="optom">Optom (Ulgurji)</option>
                    <option value="chakana">Chakana</option>
                </select>
            </div>
            <div class="mb-3">
                <label class="form-label small fw-bold">Izoh:</label>
                <input type="text" name="comment" class="form-control" placeholder="Buyurtma izohi...">
            </div>
            <hr>
            <div class="mb-2 fw-bold text-secondary small">Mahsulotlar:</div>
            <div id="mini-items">
                <div class="row g-2 mb-2 align-items-center item-row">
                    <div class="col-7">
                        <select name="product_name" class="form-select form-select-sm" required>
                            <option value="">-- Tovar --</option>
                            {% for p in products if p.xa_active_flag %}<option value="{{ p['name'] }}">{{ p['name'] }} ({{ "{:,.0f}".format(p['optom_price']) }})</option>{% endfor %}
                        </select>
                    </div>
                    <div class="col-4">
                        <input type="number" step="any" name="qty" class="form-control form-control-sm" placeholder="Miqdor" value="1" required>
                    </div>
                    <div class="col-1 text-center">
                        <button type="button" class="btn btn-sm text-danger p-0" onclick="this.closest('.item-row').remove()"><i class="bi bi-trash"></i></button>
                    </div>
                </div>
            </div>
            <button type="button" class="btn btn-sm btn-outline-secondary w-100 mb-3" onclick="addMiniRow()">+ Yana mahsulot qo'shish</button>
            <button type="submit" class="btn btn-primary w-100 py-2 fw-bold">Buyurtmani Yuborish</button>
        </form>
    </div>

    <div class="card-mobile">
        <h6 class="fw-bold mb-3">🖼 Do‘konchiga ko‘rsatish uchun katalog</h6>
        <div class="row g-2">{% for c in catalog_items %}<div class="col-6"><div class="card h-100">{% if c['image_filename'] %}<img src="/catalog-image/{{ c['image_filename'] }}" class="card-img-top" style="height:130px;object-fit:cover" alt="{{ c['name'] }}">{% endif %}<div class="card-body p-2"><b>{{ c['name'] }}</b><div class="text-success fw-bold">{{ '{:,.0f}'.format(c['price'] or 0) }} so‘m</div><small>{{ c['weight'] or '' }} {{ c['description'] or '' }}</small><button type="button" class="btn btn-sm btn-success w-100 mt-2" onclick='addCatalogItem({{ (c['order_product_name'] or c['name'])|tojson }})'>🛒 Savatchaga qo‘shish</button></div></div></div>{% else %}<div class="col-12 text-muted">Katalog hali joylanmagan.</div>{% endfor %}</div>
    </div>

    <div class="card-mobile">
        <h6 class="fw-bold mb-3"><i class="bi bi-list-check me-1"></i>Mening oxirgi buyurtmalarim</h6>
        <div class="table-responsive">
            <table class="table table-sm align-middle" style="font-size: 12px;">
                <thead><tr><th>ID/Sana</th><th>Do'kon</th><th>Summa</th><th>Status</th></tr></thead>
                <tbody>
                    {% for o in my_orders %}
                    <tr>
                        <td><b>#{{ o['id'] }}</b><br><small class="text-muted">{{ o['date'] }}</small></td>
                        <td>{{ o['shop_name'] }}</td>
                        <td><b>{{ "{:,.0f}".format(o['total_sum']) }}</b></td>
                        <td><span class="badge bg-secondary">{{ o['status'] }}</span></td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
        </div>
    </div>

    <div class="card-mobile">
        <h6 class="fw-bold mb-3">🏪 Hududimdagi do‘konlar, qarz va tashrif rejasi</h6>
        
        <!-- 🔍 Qidirish inputi shu yerga qo'shiladi -->
        <div class="mb-3">
            <input type="text" id="agentShopSearch" class="form-control form-control-sm" placeholder="Do‘kon nomi, orienter (mo‘ljal) yoki firma bo‘yicha qidirish..." onkeyup="filterAgentShops()">
        </div>

        <div class="table-responsive">
            <table class="table table-sm align-middle" id="agentShopsTable" style="font-size:12px">
                <thead>
                    <tr><th>Do‘kon / Tashrif kuni</th><th>Qarz</th><th>Keyingi tashrif</th><th>Amal</th></tr>
                </thead>
                <tbody>
                {% for s in shops %}
                <tr>
                    <td>
                        <b>{{ s['name'] }}</b><br>
                        <small class="text-primary">{{ s['firm'] or '' }}</small> <small class="text-muted">({{ s['territory'] or s['region'] or '—' }})</small><br>
                        <small class="text-secondary"><i class="bi bi-geo-alt"></i> Orienter: {{ s['landmark'] or 'yo‘q' }}</small><br>
                        <small class="text-muted">Oxirgi: {{ s['last_visit'] or 'qayd yo‘q' }}</small>
                    </td>
                    <td><b>{{ "{:,.0f}".format(s['debt'] or 0) }} so‘m</b></td>
                    <td>
                        {% if s['next_visit_date'] %}
                            <span class="badge {% if s['next_visit_date'] < today_iso %}bg-danger{% elif s['next_visit_date'] == today_iso %}bg-warning text-dark{% else %}bg-success{% endif %}">{{ s['next_visit_date'] }}</span>
                        {% else %}
                            <span class="badge bg-secondary">Reja yo‘q</span>
                        {% endif %}
                    </td>
                    <td>
                        <form method="POST" class="d-flex gap-1 align-items-center">
                            <input type="hidden" name="action" value="mark_visit">
                            <input type="hidden" name="shop_id" value="{{ s['id'] }}">
                            <select name="interval_days" class="form-select form-select-sm" style="min-width:82px">
                                <option value="1">1 kun</option>
                                <option value="3">3 kun</option>
                                <option value="7" selected>7 kun</option>
                                <option value="14">14 kun</option>
                            </select>
                            <button class="btn btn-sm btn-success text-nowrap" type="submit">Tashrif</button>
                        </form>
                    </td>
                </tr>
                {% else %}
                <tr><td colspan="4">Do‘konlar yo‘q</td></tr>
                {% endfor %}
                </tbody>
            </table>
        </div>
    </div>
<script>
    function addCatalogItem(productName) {
        const rows = document.querySelectorAll('#mini-items .item-row');
        for (const row of rows) {
            const select = row.querySelector('select[name="product_name"]');
            if (select && [...select.options].some(o => o.value === productName)) {
                if (select.value === productName) {
                    const q = row.querySelector('input[name="qty"]');
                    q.value = String((parseFloat(q.value) || 0) + 1);
                } else {
                    select.value = productName;
                }
                document.getElementById('mini-items').scrollIntoView({behavior:'smooth',block:'center'});
                return;
            }
        }
        const first = document.querySelector('#mini-items .item-row');
        if (!first) return;
        const row = first.cloneNode(true);
        row.querySelector('select').selectedIndex = 0;
        row.querySelector('input[name="qty"]').value = '1';
        const select = row.querySelector('select[name="product_name"]');
        if (![...select.options].some(o => o.value === productName)) {
            alert('Bu katalog mahsuloti ombordagi mahsulotlar ro‘yxatiga nomi bo‘yicha bog‘lanmagan. Admin mahsulot nomini tekshirsin.');
            return;
        }
        select.value = productName;
        document.getElementById('mini-items').appendChild(row);
        document.getElementById('mini-items').scrollIntoView({behavior:'smooth',block:'center'});
    }

    function addMiniRow() {
        let container = document.getElementById('mini-items');
        let row = container.querySelector('.item-row').cloneNode(true);
        row.querySelector('select').selectedIndex = 0;
        row.querySelector('input[name="qty"]').value = '1';
        container.appendChild(row);
    }

    // 🔍 Agent uchun do'konlarni qidirish funksiyasi (Nom, Orienter va Firma bo'yicha)
    function filterAgentShops() {
        let input = document.getElementById('agentShopSearch').value.toLowerCase();
        let rows = document.querySelectorAll('#agentShopsTable tbody tr');
        
        rows.forEach(row => {
            let text = row.innerText.toLowerCase();
            if (text.includes(input)) {
                row.style.display = '';
            } else {
                row.style.display = 'none';
            }
        });
    }
</script>
</body>
</html>
"""


@app.route('/agent_app/<int:tg_id>', methods=['GET', 'POST'])
@app.route('/agent_app/<int:tg_id>/', methods=['GET', 'POST'])
def agent_webapp(tg_id):
    if not verify_staff_link(tg_id):
        return "Havola eskirgan yoki imzosi mos emas. Telegram botga qayting va '🌐 Web kabinetim' tugmasini qayta bosing.", 403
    conn = get_db_connection()
    ensure_business_plus_schema(conn)
    ensure_catalog_weight_column(conn)
    user = conn.execute("SELECT * FROM users WHERE tg_id = ?", (tg_id,)).fetchone()
    if not user:
        conn.close()
        return "Foydalanuvchi topilmadi yoki ro'yxatdan o'tmagan.", 403
    role_text = (user['role'] or '').casefold()
    if 'agent' not in role_text or 'admin' in role_text:
        conn.close()
        return 'Bu kabinet faqat agentlar uchun. Sizning rolingizga mos kabinetni Telegram botdan oching.', 403
    
    agent_name = user['name']
    agent_territory = user['territory'] or ''
    
    if request.method == 'POST':
        action = request.form.get('action', '')
        if action == 'mark_visit':
            shop_id = int(safe_number(request.form.get('shop_id'), 0, minimum=1))
            interval_days = int(safe_number(request.form.get('interval_days', 7), 7, minimum=1, maximum=60))
            shop = conn.execute('SELECT * FROM shops WHERE xa_active_flag=1 AND id = ?', (shop_id,)).fetchone()
            allowed_shop = bool(shop) and bool(shop['xa_active_flag']) and (not agent_territory or not shop['territory'] or shop['territory'] == agent_territory)
            if not allowed_shop:
                conn.close()
                return 'Bu do‘kon sizning hududingizga biriktirilmagan.', 403
            now_dt = datetime.now()
            last_visit = now_dt.strftime('%Y-%m-%d %H:%M')
            next_visit = (now_dt + timedelta(days=interval_days)).strftime('%Y-%m-%d')
            lat=safe_number(request.form.get('latitude'),None); lon=safe_number(request.form.get('longitude'),None)
            if lat is None or lon is None or not(-90<=lat<=90 and -180<=lon<=180):
                conn.close(); return 'GPS joylashuv olinmadi. Avval GPS tugmasini bosing.',400
            conn.execute('UPDATE shops SET last_visit = ?, next_visit_date = ?, latitude=?, longitude=? WHERE id = ?', (last_visit, next_visit, lat, lon, shop_id))
            conn.execute('INSERT INTO shop_visits (shop_id, shop_name, agent_name, visit_date, next_visit_date, source, latitude, longitude) VALUES (?,?,?,?,?,?,?,?)',
                         (shop_id, shop['name'], agent_name, last_visit, next_visit, 'agent GPS', lat, lon))
            conn.execute('INSERT INTO staff_locations (tg_id,staff_name,latitude,longitude,recorded_at,purpose) VALUES (?,?,?,?,?,?)',(tg_id,agent_name,lat,lon,last_visit,'Do‘kon tashrifi'))
            log_audit(conn, 'Agent GPS tashrifini qayd etdi', 'shop', shop_id, f"agent={agent_name}; tg_id={tg_id}; gps={lat},{lon}; keyingi_tashrif={next_visit}")
            conn.commit()
            conn.close()
            return redirect(make_staff_web_url(tg_id))
        shop_name = request.form.get('shop_name')
        if not conn.execute('SELECT 1 FROM shops WHERE name=? AND xa_active_flag=1',(shop_name,)).fetchone():
            conn.close(); return 'Do‘kon nofaol yoki mavjud emas',403
        price_type = request.form.get('price_type', 'optom')
        comment = request.form.get('comment', '')
        product_names = request.form.getlist('product_name')
        qtys = request.form.getlist('qty')
        
        total_sum = 0
        cost_total = 0
        items_text = ''
        excel_cart_items = []
        found_items = 0
        
        for i in range(len(product_names)):
            p_name = product_names[i]
            if not p_name: continue
            try:
                qty = float(qtys[i])
            except:
                qty = 1
                
            prod = conn.execute('SELECT optom_price, chakana_price, cost_price, stock, id FROM products WHERE xa_active_flag=1 AND name = ?', (p_name,)).fetchone()
            if prod:
                found_items += 1
                price = prod['optom_price'] if price_type == 'optom' else (prod['chakana_price'] or prod['optom_price'])
                stock_p = prod['stock'] or 0
                if qty <= 0:
                    continue
                if stock_p < qty:
                    conn.rollback()
                    conn.close()
                    return 'Omborda mahsulot yetarli emas: ' + str(p_name), 400
                summa = price * qty
                total_sum += summa
                cost_total += safe_number(prod['cost_price']) * qty
                items_text += f'{p_name} - {qty}x = {summa:,.0f} so\'m\n'
                conn.execute('UPDATE products SET stock = ? WHERE id = ?', (stock_p - qty, prod['id']))
                record_stock_movement(conn, p_name, -qty, 'Buyurtma', 'Agent webapp')
                excel_cart_items.append({'name': p_name, 'qty': qty, 'price': price})
            else:
                conn.rollback()
                conn.close()
                return 'Ombor mahsuloti topilmadi yoki katalog mahsuloti ombor mahsulotiga bog‘lanmagan: ' + str(p_name), 400

        if found_items == 0:
            conn.close()
            return 'Savatchada ombor mahsulotlariga mos keladigan mahsulot yo‘q. Katalog nomini ombor mahsuloti bilan bir xil qiling.', 400
        shop_credit=conn.execute('SELECT debt,credit_limit FROM shops WHERE xa_active_flag=1 AND name=?',(shop_name,)).fetchone()
        if shop_credit and safe_number(shop_credit['credit_limit'])>0 and shop_credit_used(conn, shop_name)+total_sum>safe_number(shop_credit['credit_limit']):
            used_credit=shop_credit_used(conn, shop_name); limit_value=safe_number(shop_credit['credit_limit'])
            conn.rollback(); conn.close()
            return f"Do‘kon kredit limitidan oshib ketadi. Qarz va kutilayotgan buyurtmalar: {used_credit:,.0f} so‘m; limit: {limit_value:,.0f} so‘m.",400
        bugun = datetime.now().strftime('%Y-%m-%d %H:%M')
        cursor = conn.cursor()
        cursor.execute(
            'INSERT INTO orders (shop_name, agent_name, total_sum, items_text, status, date, price_type, discount, comment, cost_total) VALUES (?, ?, ?, ?, "Yangi", ?, ?, 0, ?, ?)',
            (shop_name, agent_name, total_sum, items_text, bugun, price_type, comment, cost_total),
        )
        order_id = cursor.lastrowid
        # Buyurtma do‘konga berilgan bo‘lsa, tashrif ham avtomatik qayd etiladi.
        ordered_shop = conn.execute('SELECT id FROM shops WHERE xa_active_flag=1 AND name = ?', (shop_name,)).fetchone()
        if ordered_shop:
            visit_now = datetime.now()
            visit_stamp = visit_now.strftime('%Y-%m-%d %H:%M')
            visit_next = (visit_now + timedelta(days=7)).strftime('%Y-%m-%d')
            conn.execute('UPDATE shops SET last_visit=?, next_visit_date=? WHERE id=?', (visit_stamp, visit_next, ordered_shop['id']))
            conn.execute('INSERT INTO shop_visits (shop_id, shop_name, agent_name, visit_date, next_visit_date, source) VALUES (?,?,?,?,?,?)',
                         (ordered_shop['id'], shop_name, agent_name, visit_stamp, visit_next, 'order'))
        log_audit(conn, 'Agent web kabinetidan buyurtma yaratildi', 'order', order_id, f'agent={agent_name}; do‘kon={shop_name}; summa={total_sum}; telegram_id={tg_id}')
        conn.commit()
        
        shop_info = conn.execute('SELECT phone, region, landmark FROM shops WHERE xa_active_flag=1 AND name=?',(shop_name,)).fetchone()
        notify_new_order(order_id,shop_name,agent_name,bugun,price_type,excel_cart_items,comment,total_sum,shop_info=dict(shop_info) if shop_info else {})

        conn.close()
        return redirect(make_staff_web_url(tg_id))

    if agent_territory:
        shops = conn.execute("SELECT * FROM shops WHERE xa_active_flag=1 AND (territory = ? OR territory = '') ORDER BY name", (agent_territory,)).fetchall()
    else:
        shops = conn.execute("SELECT * FROM shops WHERE xa_active_flag=1 ORDER BY name").fetchall()
        
    products = conn.execute("SELECT * FROM products WHERE xa_active_flag=1 ORDER BY name").fetchall()
    catalog_items = conn.execute('''SELECT ci.*, p.name AS order_product_name
        FROM catalog_items ci LEFT JOIN products p ON p.id=ci.product_id
        WHERE ci.active=1
        ORDER BY (SELECT sort_order FROM catalog_categories WHERE name=ci.category),
                 COALESCE(ci.sort_order,ci.id), ci.id''').fetchall()
    my_orders = conn.execute("SELECT * FROM orders WHERE agent_name = ? ORDER BY id DESC LIMIT 20", (agent_name,)).fetchall()
    conn.close()
    
    return render_template_string(
        AGENT_WEBAPP_TEMPLATE,
        agent_name=agent_name,
        agent_territory=agent_territory,
        shops=shops,
        products=products,
        catalog_items=catalog_items,
        my_orders=my_orders,
        today_iso=datetime.now().strftime('%Y-%m-%d')
    )


@bot.message_handler(func=lambda message: message.text == '🛒 Yangi Buyurtma Urish')
def start_order_choice(message):
    tg_id = message.from_user.id
    markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
    markup.row(types.KeyboardButton('📅 Posesheniya (Tashrif kunlari)'), types.KeyboardButton('🌐 Obshiy zakaz (Barcha do\'konlar)'))
    
    web_markup = types.InlineKeyboardMarkup()
    web_markup.add(types.InlineKeyboardButton("🌐 Web App orqali buyurtma berish (Qulay)", web_app=types.WebAppInfo(url=make_staff_web_url(tg_id))))
    
    markup.add(types.KeyboardButton('🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)'))
    bot.send_message(message.chat.id, "Buyurtma berish turini tanlang (yoki quyidagi Mini App orqali o'ting):", reply_markup=markup)
    bot.send_message(message.chat.id, "📱 **Telefon uchun veb ilova (Mini App):**", reply_markup=web_markup, parse_mode="Markdown")


@bot.message_handler(func=lambda message: message.text in ['📅 Posesheniya (Tashrif kunlari)', '🌐 Obshiy zakaz (Barcha do\'konlar)'])
def start_order(message):
  tg_id = message.from_user.id
  order_type = message.text
  conn = get_db_connection()
  
  user = conn.execute('SELECT territory, role, name FROM users WHERE tg_id = ?', (tg_id,)).fetchone()
  agent_territory = user['territory'] if user and user['territory'] else ''
  agent_name = user['name'] if user else ''
  is_admin = (tg_id == get_tenant_admin_id() or (user and 'admin' in user['role']))
  
  if 'Posesheniya' in order_type:
      shops = conn.execute('SELECT id, name, visit_days, region, territory FROM shops WHERE xa_active_flag=1 ORDER BY name').fetchall()
      weekday_names = ['Dushanba','Seshanba','Chorshanba','Payshanba','Juma','Shanba','Yakshanba']
      today_day = weekday_names[datetime.now().weekday()]
      markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
      text = f"📋 **Bugungi posesheniya — {today_day}:**\n\n"
      visible_count = 0
      for sh in shops:
          if not is_admin and agent_territory and sh['territory'] and sh['territory'] != agent_territory:
              continue
          planned = [normalize_visit_day(d) for d in re.split(r'[,;|/]+', (sh['visit_days'] or '')) if d.strip()]
          # Posesheniya — faqat bugungi kunga belgilangan do‘konlar.
          if not planned or normalize_visit_day(today_day) not in planned:
              continue
          visible_count += 1
          ordered_today = conn.execute("SELECT id FROM orders WHERE shop_name=? AND agent_name=? AND substr(date,1,10)=?", (sh['name'], agent_name, datetime.now().strftime('%Y-%m-%d'))).fetchone()
          visited_today = conn.execute("SELECT id FROM shop_visits WHERE shop_id=? AND substr(visit_date,1,10)=?", (sh['id'], datetime.now().strftime('%Y-%m-%d'))).fetchone()
          status_icon = "✅ Zakaz qilingan" if ordered_today else ("☑️ Tashrif qayd etilgan" if visited_today else "❌ Hali borilmagan")
          markup.add(types.KeyboardButton(sh['name']))
          text += f"🏢 {sh['name']} — {status_icon} (Kunlar: _{sh['visit_days'] or 'har kuni'}_)\n"
      conn.close()
      if not visible_count:
          text += "Bugun tashrif rejalashtirilgan do‘kon topilmadi."
      markup.add(types.KeyboardButton('🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)'))
      bot.send_message(message.chat.id, text, parse_mode="Markdown")
      msg = bot.send_message(message.chat.id, "Do'konni tanlang:", reply_markup=markup)
  else:
      if not is_admin and agent_territory:
        shops = conn.execute('SELECT name FROM shops WHERE xa_active_flag=1 AND territory = ?', (agent_territory,)).fetchall()
      else:
        shops = conn.execute('SELECT name FROM shops WHERE xa_active_flag=1').fetchall()
      conn.close()
      
      markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
      for s in shops: markup.add(types.KeyboardButton(s['name']))
      markup.add(types.KeyboardButton('🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)'))
      msg = bot.send_message(message.chat.id, 'Do\'konni tanlang (Obshiy):', reply_markup=markup)

  bot.register_next_step_handler(msg, choose_price_type)


def choose_price_type(message):
  if message.text == '🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)':
    switch_role_menu(message)
    return
  user_steps[bot_state_key(message.from_user.id)] = {
      'shop_name': message.text,
      'cart': {},
      'price_type': None,
  }
  markup = types.ReplyKeyboardMarkup(resize_keyboard=True).row(
      types.KeyboardButton('💰 Ulgurji (Optom)'),
      types.KeyboardButton('🛍 Chakana'),
  )
  markup.add(types.KeyboardButton('🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)'))
  msg = bot.send_message(
      message.chat.id, 'Narx turini tanlang:', reply_markup=markup
  )
  bot.register_next_step_handler(msg, show_categories_to_agent)


def show_categories_to_agent(message):
  if message.text == '🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)':
    switch_role_menu(message)
    return
  p_type = 'optom' if 'Ulgurji' in message.text else 'chakana'
  user_steps[bot_state_key(message.from_user.id)]['price_type'] = p_type

  conn = get_db_connection()
  categories = conn.execute(
      'SELECT DISTINCT category FROM products WHERE xa_active_flag=1'
  ).fetchall()
  conn.close()

  markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
  for c in categories:
    cat_name = c['category'] if c['category'] else 'Boshqa'
    markup.add(types.KeyboardButton(f'📁 {cat_name}'))
  markup.add(types.KeyboardButton('✅ Buyurtmani yakunlash'))
  markup.add(types.KeyboardButton('🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)'))

  msg = bot.send_message(
      message.chat.id,
      '📁 Mahsulot kategoriyasini tanlang yoki buyurtmani yakunlang:',
      reply_markup=markup,
  )
  bot.register_next_step_handler(msg, choose_product_category)


def choose_product_category(message):
  if message.text == '🔄 Rolni almashtirish (Sex / Agent / Zavsklad / Ekspeditor)':
    switch_role_menu(message)
    return
  if message.text == '✅ Buyurtmani yakunlash':
    ask_order_comment(message)
    return

  cat_name = message.text.replace('📁 ', '').strip()
  user_steps[bot_state_key(message.from_user.id)]['current_category'] = cat_name

  conn = get_db_connection()
  prods = conn.execute(
      'SELECT name FROM products WHERE xa_active_flag=1 AND category = ?', (cat_name,)
  ).fetchall()
  conn.close()

  if not prods:
    conn = get_db_connection()
    prods = conn.execute('SELECT name FROM products WHERE xa_active_flag=1').fetchall()
    conn.close()

  markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
  for p in prods:
    markup.add(types.KeyboardButton(p['name']))
  markup.add(types.KeyboardButton('🔙 Kategoriyalarga qaytish'))
  markup.add(types.KeyboardButton('✅ Buyurtmani yakunlash'))

  msg = bot.send_message(
      message.chat.id,
      f'📦 <b>{cat_name}</b> kategoriyasidagi mahsulotni tanlang:',
      parse_mode='HTML',
      reply_markup=markup,
  )
  bot.register_next_step_handler(msg, ask_quantity_or_navigation)


def ask_quantity_or_navigation(message):
  if message.text == '🔙 Kategoriyalarga qaytish':
    show_categories_to_agent_again(message)
    return
  if message.text == '✅ Buyurtmani yakunlash':
    ask_order_comment(message)
    return

  conn = get_db_connection()
  p_check = conn.execute(
      'SELECT id FROM products WHERE xa_active_flag=1 AND name = ?', (message.text,)
  ).fetchone()
  conn.close()

  if not p_check:
    bot.send_message(
        message.chat.id,
        "❌ Bunday mahsulot topilmadi. Iltimos, tugmalardan tanlang:",
    )
    choose_product_category(message)
    return

  user_steps[bot_state_key(message.from_user.id)]['current_product'] = message.text
  msg = bot.send_message(
      message.chat.id,
      f"🔢 <b>{message.text}</b> miqdorini kiriting:",
      parse_mode='HTML',
      reply_markup=types.ReplyKeyboardRemove(),
  )
  bot.register_next_step_handler(msg, add_to_cart)


def show_categories_to_agent_again(message):
  uid = message.from_user.id
  conn = get_db_connection()
  categories = conn.execute(
      'SELECT DISTINCT category FROM products WHERE xa_active_flag=1'
  ).fetchall()
  conn.close()

  markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
  for c in categories:
    cat_name = c['category'] if c['category'] else 'Boshqa'
    markup.add(types.KeyboardButton(f'📁 {cat_name}'))
  markup.add(types.KeyboardButton('✅ Buyurtmani yakunlash'))

  msg = bot.send_message(
      message.chat.id, '📁 Kategoriyani tanlang:', reply_markup=markup
  )
  bot.register_next_step_handler(msg, choose_product_category)


def add_to_cart(message):
  uid = message.from_user.id
  try:
    qty = float(message.text)
    p_name = user_steps[bot_state_key(uid)]['current_product']
    user_steps[bot_state_key(uid)]['cart'][p_name] = qty
    bot.send_message(message.chat.id, f'📥 Qo\'shildi: {p_name} - {qty}')

    cat_name = user_steps[bot_state_key(uid)].get('current_category', 'Boshqa')
    conn = get_db_connection()
    prods = conn.execute(
        'SELECT name FROM products WHERE xa_active_flag=1 AND category = ?', (cat_name,)
    ).fetchall()
    conn.close()

    markup = types.ReplyKeyboardMarkup(resize_keyboard=True)
    for p in prods:
      markup.add(types.KeyboardButton(p['name']))
    markup.add(types.KeyboardButton('🔙 Kategoriyalarga qaytish'))
    markup.add(types.KeyboardButton('✅ Buyurtmani yakunlash'))

    msg = bot.send_message(
        message.chat.id,
        'Yana mahsulot qo\'shasizmi yoki buyurtmani yakunlaysizmi?',
        reply_markup=markup,
    )
    bot.register_next_step_handler(msg, ask_quantity_or_navigation)
  except:
    bot.send_message(message.chat.id, '❌ Xatolik! Faqat raqam kiriting.')
    show_categories_to_agent_again(message)


def ask_order_comment(message):
  uid = message.from_user.id
  data = user_steps.get(bot_state_key(uid))
  if not data or not data.get('cart'):
    bot.send_message(
        message.chat.id, "Savat bo'sh!", reply_markup=get_main_menu('agent')
    )
    return

  msg = bot.send_message(
      message.chat.id,
      "📝 Buyurtma uchun **kommentariya (izoh)** yozing (masalan: <i>'Ertalabga yetkazilsin'</i>):",
      parse_mode='HTML',
      reply_markup=types.ReplyKeyboardRemove(),
  )
  bot.register_next_step_handler(msg, finish_order_with_comment)


def finish_order_with_comment(message):
  uid = message.from_user.id
  comment = message.text if message.text else ''
  data = user_steps.get(bot_state_key(uid))

  if not data or not data['cart']:
    bot.send_message(
        message.chat.id, "Savat bo'sh!", reply_markup=get_main_menu('agent')
    )
    return

  conn = get_db_connection()
  ensure_business_plus_schema(conn)
  total_sum, cost_total, items_text, p_type = 0, 0, '', data['price_type']
  excel_cart_items = []

  for p_name, qty in data['cart'].items():
    prod = conn.execute(
        'SELECT optom_price, chakana_price, cost_price, stock, id FROM products WHERE xa_active_flag=1 AND name ='
        ' ?',
        (p_name,),
    ).fetchone()
    if not prod:
      conn.rollback(); conn.close()
      bot.send_message(message.chat.id, f'❌ Mahsulot topilmadi: {p_name}. Savatni yangilang va qayta urinib ko‘ring.')
      return
    optom_p = prod['optom_price'] if prod['optom_price'] is not None else 0
    chakana_p = (
        prod['chakana_price'] if prod['chakana_price'] is not None else 0
    )
    stock_p = prod['stock'] if prod['stock'] is not None else 0

    price = optom_p if p_type == 'optom' else chakana_p
    if qty <= 0 or stock_p < qty:
      conn.close()
      bot.send_message(message.chat.id, f'❌ Omborda {p_name} yetarli emas yoki miqdor noto‘g‘ri.')
      return
    summa = price * qty
    total_sum += summa
    cost_total += safe_number(prod['cost_price']) * qty
    items_text += f'{p_name} - {qty}x = {summa:,.0f} so\'m\n'
    conn.execute(
        'UPDATE products SET stock = ? WHERE id = ?',
        (stock_p - qty, prod['id']),
    )
    record_stock_movement(conn, p_name, -qty, 'Buyurtma', 'Telegram bot')
    excel_cart_items.append({'name': p_name, 'qty': qty, 'price': price})

  shop_name = data['shop_name']
  shop_credit = conn.execute('SELECT debt, credit_limit FROM shops WHERE xa_active_flag=1 AND name=?', (shop_name,)).fetchone()
  if not shop_credit:
    conn.rollback(); conn.close(); bot.send_message(message.chat.id,'Do‘kon nofaol yoki mavjud emas'); return
  if shop_credit and safe_number(shop_credit['credit_limit']) > 0 and shop_credit_used(conn, shop_name) + total_sum > safe_number(shop_credit['credit_limit']):
    used_credit = shop_credit_used(conn, shop_name)
    limit_value = safe_number(shop_credit['credit_limit'])
    conn.rollback(); conn.close()
    bot.send_message(message.chat.id, f"❌ Do‘kon kredit limitidan oshib ketadi. Qarz va kutilayotgan buyurtmalar: {used_credit:,.0f} so‘m; limit: {limit_value:,.0f} so‘m. Avval to‘lov qabul qiling.")
    return

  agent_res = conn.execute(
      'SELECT name FROM users WHERE tg_id = ?', (uid,)
  ).fetchone()
  agent_name = agent_res['name'] if agent_res else 'Nomalum'
  bugun = datetime.now().strftime('%Y-%m-%d %H:%M')

  cursor = conn.cursor()
  cursor.execute(
      'INSERT INTO orders (shop_name, agent_name, total_sum, items_text,'
      " status, date, price_type, comment, cost_total) VALUES (?, ?, ?, ?, 'Yangi', ?, ?, ?, ?)",
      (shop_name, agent_name, total_sum, items_text, bugun, p_type, comment, cost_total),
  )
  order_id = cursor.lastrowid
  ordered_shop = conn.execute('SELECT id, phone, region, landmark FROM shops WHERE xa_active_flag=1 AND name=?', (shop_name,)).fetchone()
  shop_phone = (ordered_shop['phone'] or '').strip() if ordered_shop else ''
  shop_region = (ordered_shop['region'] or '').strip() if ordered_shop else ''
  shop_landmark = (ordered_shop['landmark'] or '').strip() if ordered_shop else ''
  if ordered_shop:
    visit_stamp = datetime.now().strftime('%Y-%m-%d %H:%M')
    visit_next = (datetime.now() + timedelta(days=7)).strftime('%Y-%m-%d')
    conn.execute('UPDATE shops SET last_visit=?, next_visit_date=? WHERE id=?', (visit_stamp, visit_next, ordered_shop['id']))
    conn.execute('INSERT INTO shop_visits (shop_id, shop_name, agent_name, visit_date, next_visit_date, source) VALUES (?,?,?,?,?,?)',
                 (ordered_shop['id'], shop_name, agent_name, visit_stamp, visit_next, 'order'))
  conn.commit()
  conn.close()

  try:
    bot.send_message(message.chat.id, f'✅ Buyurtma qabul qilindi! Jami: {total_sum:,.0f} so‘m', reply_markup=get_main_menu('agent'))
  except Exception:
    app.logger.warning('Agent order confirmation failed: %s',order_id)
  notify_new_order(order_id,shop_name,agent_name,bugun,p_type,excel_cart_items,comment,total_sum,shop_info={'phone':shop_phone,'region':shop_region,'landmark':shop_landmark})

  if bot_state_key(uid) in user_steps:
    del user_steps[bot_state_key(uid)]


@bot.message_handler(func=lambda message: message.text == "📝 Ro'yxatdan o'tish")
def register_start(message):
  if xa_shop_start(message): return
  msg = bot.send_message(message.chat.id, 'Ismingizni kiriting:')
  bot.register_next_step_handler(msg, process_register_name)


def process_register_name(message):
  name = message.text
  msg = bot.send_message(message.chat.id, 'Telefon raqamingizni kiriting:')
  bot.register_next_step_handler(msg, lambda m: save_pending_user(m, name))


def xa_phone_key(value):
  digits = re.sub(r'[^0-9]', '', str(value or ''))
  if len(digits) == 12 and digits.startswith('998'): return digits[3:]
  return digits if len(digits) == 9 else ''


def save_pending_user(message, name):
  if message.chat.type != 'private': return
  phone = str(message.text or '').strip()
  if not xa_phone_key(phone):
    msg = bot.send_message(message.chat.id, 'Telefon raqamini +998901234567 shaklida kiriting:')
    bot.register_next_step_handler(msg, lambda m: save_pending_user(m, name))
    return
  conn = get_db_connection()
  try:
    conn.execute("INSERT INTO users (tg_id,name,phone,role) VALUES (?,?,?,'pending') ON CONFLICT(tg_id) DO UPDATE SET name=excluded.name,phone=excluded.phone WHERE users.role='pending'", (message.from_user.id, str(name or '')[:150], phone))
    conn.commit()
  finally: conn.close()
  bot.send_message(message.chat.id, "So‘rov yuborildi. Web paneldagi Agentlar bo‘limida admin tasdiqlaydi. Keyin /start bosing.")


def xa_move_agent_id(conn, old_id, new_id):
  for table,col in [('apk_accounts','agent_id'),('apk_orders','agent_id'),('staff_locations','tg_id'),('agent_kpi','agent_id'),('xa_pay_rates','agent_id'),('xa_pay_awards','agent_id'),('xa_pay_goal_rewards','agent_id'),('xa_visit_evidence','agent_id'),('xa_delivery_accounts','staff_id'),('xa_delivery_assign','staff_id'),('xa_delivery_receipts','staff_id'),('xa_delivery_events','staff_id')]:
    if conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table,)).fetchone():
      conn.execute(f'UPDATE {table} SET {col}=? WHERE {col}=?', (new_id,old_id))
  conn.execute('CREATE TABLE IF NOT EXISTS xa_agent_id_alias(old_id INTEGER PRIMARY KEY,new_id INTEGER NOT NULL)')
  conn.execute('UPDATE xa_agent_id_alias SET new_id=? WHERE new_id=?',(new_id,old_id))
  conn.execute('INSERT OR REPLACE INTO xa_agent_id_alias VALUES (?,?)',(old_id,new_id))


@app.context_processor
def xa_registration_panel():
  if request.endpoint != 'index' or not session.get('logged_in') or session.get('role') != 'admin' or not session.get('tenant_id'):
    return {'xa_registration': None}
  c = get_db_connection()
  try:
    pending = c.execute("SELECT * FROM users WHERE role='pending' ORDER BY name").fetchall()
    agents = c.execute("SELECT * FROM users WHERE role='agent' AND tg_id>=8000000000000000000 ORDER BY name").fetchall()
    return {'xa_registration': {'rows': [(r,[a for a in agents if xa_phone_key(r['phone']) and xa_phone_key(r['phone'])==xa_phone_key(a['phone'])]) for r in pending], 'csrf':session.setdefault('xa_reg_csrf',uuid.uuid4().hex)}}
  finally: c.close()


@app.post('/approve_agent_request')
def xa_approve_registration():
  from flask import flash
  if not session.get('logged_in') or session.get('role')!='admin' or not session.get('tenant_id'): abort(403)
  if not session.get('xa_reg_csrf') or not hmac.compare_digest(session['xa_reg_csrf'],request.form.get('csrf','')): abort(403)
  c=apk_db(session['tenant_id'])
  try:
    c.execute('BEGIN IMMEDIATE')
    uid=int(request.form['uid']); action=request.form.get('action')
    r=c.execute("SELECT * FROM users WHERE tg_id=? AND role='pending'",(uid,)).fetchone()
    if not r or uid==get_tenant_admin_id(): raise ValueError('So‘rov mavjud emas')
    if action=='reject': c.execute('DELETE FROM users WHERE tg_id=?',(uid,))
    elif action=='link':
      aid=int(request.form['agent']); a=c.execute("SELECT * FROM users WHERE tg_id=? AND role='agent'",(aid,)).fetchone()
      if not a or aid<8000000000000000000 or not xa_phone_key(r['phone']) or xa_phone_key(r['phone'])!=xa_phone_key(a['phone']): raise ValueError('Agent yoki telefon mos emas')
      c.execute('DELETE FROM users WHERE tg_id=?',(uid,))
      xa_move_agent_id(c,aid,uid)
      c.execute('UPDATE users SET tg_id=? WHERE tg_id=?',(uid,aid))
    elif action=='new':
      if any(xa_phone_key(r['phone']) and xa_phone_key(r['phone'])==xa_phone_key(a['phone']) for a in c.execute("SELECT phone FROM users WHERE role!='pending'")): raise ValueError('Telefon mavjud. Avval mavjud agentga biriktiring.')
      c.execute("UPDATE users SET role='agent' WHERE tg_id=?",(uid,))
    else: raise ValueError('Amal noto‘g‘ri')
    log_audit(c,'Telegram registratsiya','agent',uid,action)
    c.commit(); flash('So‘rov bajarildi.', 'success')
  except (ValueError,KeyError,sqlite3.IntegrityError) as e:
    c.rollback(); flash(str(e),'danger')
  finally: c.close()
  return redirect('/workspace#tab-agents')


@bot.message_handler(func=lambda message: message.text == '📜 Mening Buyurtmalarim')
def my_orders(message):
  conn = get_db_connection()
  res = conn.execute(
      'SELECT name FROM users WHERE tg_id = ?', (message.from_user.id,)
  ).fetchone()
  agent_name = res['name'] if res else ''
  orders = conn.execute(
      'SELECT shop_name, total_sum, status, date FROM orders WHERE agent_name ='
      ' ? ORDER BY id DESC LIMIT 5',
      (agent_name,),
  ).fetchall()
  conn.close()
  text = '<b>📜 Oxirgi buyurtmalar:</b>\n\n'
  for o in orders:
    t_sum = o['total_sum'] if o['total_sum'] is not None else 0
    text += f"🏪 {o['shop_name']} | {t_sum:,.0f} so'm | {o['status']} | {o['date']}\n\n"
  bot.send_message(message.chat.id, text, parse_mode='HTML')


# --- FLASK HTML SHABLONLARI ---
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="uz">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Xoji Aka ERP — Premium Boshqaruv</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.0/font/bootstrap-icons.css">
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <style>
        :root { --bg-main: #f8fafc; --sidebar-bg: #0f172a; --primary-color: #3b82f6; }
        body { background-color: var(--bg-main); font-family: 'Inter', system-ui, sans-serif; color: #1e293b; }
        .sidebar { width: 150px; background: var(--sidebar-bg); min-height: 100vh; box-shadow: 4px 0 20px rgba(0,0,0,0.05); }
        .sidebar .nav-link { text-align: center; padding: 12px 6px; color: #94a3b8; font-size: 12px; font-weight: 500; border-radius: 10px; margin: 6px 8px; transition: all 0.25s ease; }
        .sidebar .nav-link:hover { background: rgba(255, 255, 255, 0.08); color: #ffffff; }
        .sidebar .nav-link.active { background: var(--primary-color); color: #ffffff; font-weight: 600; }
        .sidebar .nav-link i { font-size: 20px; display: block; margin-bottom: 4px; }
        .brand-logo-container { text-align: center; padding: 16px 5px 12px 5px; border-bottom: 1px solid rgba(255, 255, 255, 0.1); margin-bottom: 10px; }
        .brand-xa { font-family: 'Georgia', serif; font-weight: 900; font-size: 34px; line-height: 0.8; color: #ffffff; font-style: italic; }
        .brand-line { height: 3px; background-color: #ef4444; width: 60px; margin: 6px auto; border-radius: 2px; }
        .brand-name { font-weight: 800; font-size: 9px; letter-spacing: 2px; text-transform: uppercase; color: #cbd5e1; }
        .top-bar { background: #ffffff; border-bottom: 1px solid #e2e8f0; padding: 12px 25px; }
        .card-glass { background: #ffffff; border-radius: 16px; border: 1px solid #e2e8f0; box-shadow: 0 4px 6px -1px rgba(0,0,0,0.02); }
        .stat-box { border-radius: 14px; padding: 22px; color: white; position: relative; overflow: hidden; }
        .stat-blue { background: linear-gradient(135deg, #3b82f6, #1d4ed8); }
        .stat-green { background: linear-gradient(135deg, #10b981, #047857); }
        .stat-red { background: linear-gradient(135deg, #ef4444, #b91c1c); }
        .table-custom th { font-weight: 600; font-size: 13px; background: #f8fafc; color: #475569; }
        .table-custom td { font-size: 13px; vertical-align: middle; }
        .day-badge { display: inline-block; padding: 5px 8px; margin: 2px; border-radius: 6px; font-size: 11px; font-weight: bold; background: #e2e8f0; color: #475569; cursor: pointer; border: 1px solid #cbd5e1; user-select: none; }
        .day-badge.selected { background: #3b82f6; color: white; border-color: #2563eb; }
        .shop-row { cursor: pointer; }
        .shop-row:hover { background-color: #f1f5f9 !important; }
        .product-row { cursor: pointer; }
        .product-row:hover { background-color: #f1f5f9 !important; }
        @media (max-width: 768px) {
        .app-shell { flex-direction: column !important; }
        .sidebar { width: 100% !important; min-height: auto !important; flex-direction: row !important; align-items: center; overflow-x: auto; white-space: nowrap; padding: 4px; }
        .sidebar .nav-link { flex: 0 0 auto; font-size: 10px; padding: 8px 10px; margin: 2px; }
        .sidebar .nav-link i { font-size: 16px; margin-bottom: 0; }
        .brand-logo-container { display: none; }
        .top-bar { flex-direction: column; gap: 10px; align-items: stretch !important; padding: 12px; }
        .top-bar > div:last-child { flex-direction: row !important; flex-wrap: wrap; align-items: center; }
        .top-bar form { width: auto; max-width: 100%; flex-wrap: wrap; }
        .top-bar input[type="date"] { width: 125px !important; }
        .top-bar form input[name="q"] { width: min(58vw, 260px) !important; }
        .p-4 { padding: 1rem !important; }
        .table-custom th,.table-custom td { font-size: 12px !important; padding: .45rem !important; }
        .sidebar .nav-link { min-width: 72px; }
        .stat-box { margin-bottom: 10px; }
        .card-glass { padding-left: 12px !important; padding-right: 12px !important; }
    }
    .table-responsive { width: 100%; overflow-x: auto; -webkit-overflow-scrolling: touch; }
    table.table { white-space: nowrap; }
    
    /* XA workspace V7: presentation only */
    :root{--bg-main:#f1f5f9;--sidebar-bg:#12243b;--primary-color:#2563eb}
    .app-shell>.flex-grow-1{min-width:0}
    .sidebar{width:220px;position:sticky;top:0;height:100vh;min-height:0;overflow-y:auto;flex-wrap:nowrap;background:linear-gradient(165deg,#12243b,#203b58)}
    .sidebar .nav-link{text-align:left;display:flex;align-items:center;gap:12px;font-size:13px;padding:12px 14px;margin:3px 12px;color:#d0dcea;white-space:normal}
    .sidebar .nav-link i{display:inline-block;font-size:18px;margin:0;flex-shrink:0}
    .sidebar .nav-link.active{background:#2563eb;box-shadow:0 4px 12px #0002}
    .brand-logo-container{padding:25px 12px 20px}.brand-xa{font-family:system-ui;font-style:normal;letter-spacing:-2px;font-size:40px}.brand-line{background:#e6b968}.brand-name{font-size:11px;letter-spacing:3px}
    .top-bar{flex-wrap:wrap;gap:14px;padding:18px 24px;background:#fff}.top-bar>div:last-child{flex-wrap:wrap;max-width:100%}
    .xa-hero{background:linear-gradient(115deg,#142b46,#244e76);color:white;padding:26px;border-radius:20px;margin-bottom:22px;box-shadow:0 8px 24px #142b461a}
    .xa-hero h1{font-size:clamp(22px,3vw,32px);font-weight:750;margin:6px 0}.xa-hero p{color:#d9e6f4;margin:0}.xa-eyebrow{font-size:11px;letter-spacing:2px;color:#f3ce88;font-weight:700}
    .xa-quick{display:grid;grid-template-columns:repeat(auto-fit,minmax(135px,1fr));gap:12px;margin-bottom:24px}.xa-quick button,.xa-quick a{display:flex;align-items:center;gap:10px;text-align:left;padding:14px;background:white;border:1px solid #dce5ef;border-radius:12px;color:#244363;text-decoration:none;font-weight:650;font-size:13px}.xa-quick i{font-size:19px;color:#2563eb}.xa-quick button:hover,.xa-quick a:hover{border-color:#2563eb;background:#eff6ff}
    .card-glass,.card{border-radius:16px;box-shadow:0 5px 18px #142b4609;border-color:#e0e7ef}.stat-box{background:white!important;color:#172b45;border:1px solid #e0e7ef;border-top:4px solid #2563eb;min-height:112px}.stat-green{border-top-color:#059669}.stat-red{border-top-color:#dc2626}.stat-box .text-white-50{color:#52647a!important}.stat-box h2{font-size:clamp(20px,2.3vw,29px);overflow-wrap:anywhere}.table-custom th{background:#edf3f9;color:#344b65}.table td,.table th{padding:.75rem}.btn,.form-control,.form-select{border-radius:9px}.btn-primary{background:#2563eb;border-color:#2563eb}.form-control:focus,.form-select:focus{box-shadow:0 0 0 3px #2563eb22}.tab-pane h6{letter-spacing:.1px}
    @media(max-width:768px){.sidebar{position:sticky;top:0;z-index:1020;height:auto;overflow-x:auto;overflow-y:hidden;flex-wrap:nowrap!important}.sidebar .nav-link{flex-direction:column;gap:4px;text-align:center;white-space:nowrap;font-size:11px;margin:2px;padding:9px 10px}.sidebar .nav-link i{font-size:18px}.xa-hero{padding:18px}.xa-quick{grid-template-columns:repeat(2,minmax(0,1fr))}.top-bar{padding:12px}.stat-box{min-height:0}.card-glass canvas{max-width:100%}}
    @media(prefers-reduced-motion:reduce){.sidebar .nav-link{transition:none}}

/* Xoji Aka corporate web theme */
:root{--xa-navy:#12243b;--xa-gold:#e6b968;--xa-ink:#203b58;--xa-bg:#f0f4f9}
body{background:var(--xa-bg);color:var(--xa-navy)}
.sidebar{background:linear-gradient(170deg,#12243b,#203b58);scrollbar-width:thin}
.sidebar .nav-link.active{background:#304d6b;color:#fff;box-shadow:inset 3px 0 #e6b968}
.sidebar .nav-link:hover{background:#ffffff14;color:white}
.top-bar{border-bottom:1px solid #dce5ef;box-shadow:0 3px 12px #12243b08}
.xa-hero{background:linear-gradient(120deg,#12243b,#203b58);border-bottom:3px solid #e6b968}
.xa-quick button:hover,.xa-quick a:hover{border-color:#b68a43;background:#fffaf0}
.btn-primary{background:#203b58;border-color:#203b58}.btn-primary:hover{background:#12243b;border-color:#12243b}
.card-glass,.card{border-radius:18px;box-shadow:0 6px 24px #12243b0a}
.stat-box{border-top-color:#b68a43}.stat-green{border-top-color:#059669}.stat-red{border-top-color:#dc2626}
.table-custom th{background:#e8eef5;color:#203b58}.table tbody tr:hover{background:#f6f9fc}
button:focus-visible,a:focus-visible{outline:3px solid #b68a43;outline-offset:2px}
@media(max-width:768px){.app-shell{flex-direction:column}.sidebar{width:100%;max-width:100%;flex-direction:row!important;align-items:center}.sidebar .brand-logo-container{padding:8px 12px;flex-shrink:0}.sidebar .brand-xa{font-size:24px}.sidebar .brand-line{width:35px}.sidebar .brand-name{font-size:8px}.sidebar .nav-link{flex-shrink:0}.top-bar form{max-width:100%}.top-bar form input{max-width:65vw}.xa-quick{gap:8px}}
</style>
</head>
<body>
<div class="app-shell d-flex">
    <div class="sidebar d-flex flex-column flex-shrink-0 nav nav-pills" id="v-pills-tab" role="tablist">
        <div class="brand-logo-container">
            <div class="brand-xa">XA</div>
            <div class="brand-line"></div>
            <div class="brand-name">Xoji Aka</div>
        </div>
        <button class="nav-link active" data-bs-toggle="pill" data-bs-target="#tab-dashboard" type="button"><i class="bi bi-grid-fill"></i>Bosh Panel</button>
        {% if "orders" in xa_enabled %}<button class="nav-link" data-bs-toggle="pill" data-bs-target="#tab-orders" type="button"><i class="bi bi-cart-fill"></i>Buyurtmalar</button>{% endif %}
        {% if "inventory" in xa_enabled %}<button class="nav-link" data-bs-toggle="pill" data-bs-target="#tab-inventory" type="button"><i class="bi bi-boxes"></i>Sklad</button>{% endif %}
        {% if "clients" in xa_enabled %}<button class="nav-link" data-bs-toggle="pill" data-bs-target="#tab-clients" type="button"><i class="bi bi-shop"></i>Do'konlar</button>{% endif %}
        {% if "agents" in xa_enabled %}<button class="nav-link" data-bs-toggle="pill" data-bs-target="#tab-agents" type="button"><i class="bi bi-people-fill"></i>Agentlar</button>{% endif %}
        {% if "kassa" in xa_enabled %}<button class="nav-link" data-bs-toggle="pill" data-bs-target="#tab-kassa" type="button"><i class="bi bi-wallet2"></i>Kassa</button>{% endif %}
        {% if "reports" in xa_enabled %}<button class="nav-link" data-bs-toggle="pill" data-bs-target="#tab-reports" type="button"><i class="bi bi-file-earmark-bar-graph"></i>Hisobot</button>{% endif %}
        {% if "catalog" in xa_enabled %}<button class="nav-link" data-bs-toggle="pill" data-bs-target="#tab-catalog" type="button"><i class="bi bi-images"></i>Katalog</button>{% endif %}
        {% if "kassa" in xa_enabled %}<a class="nav-link text-decoration-none" href="/business_plus?section=finance"><i class="bi bi-cash-stack"></i>Moliyaviy</a>{% endif %}
        {% if "telegram" in xa_enabled %}<a class="nav-link text-decoration-none" href="/telegram-bot"><i class="bi bi-telegram"></i>Telegram bot</a>{% endif %}
    </div>
    <div class="flex-grow-1">
        <div class="top-bar d-flex justify-content-between align-items-center">
            <div class="fw-bold text-dark fs-6"><i class="bi bi-shield-check text-primary me-2"></i>{{ xa_company_name }} — Boshqaruv Markazi</div>
            <div class="d-flex align-items-center gap-2">
                <a href="/telegram-bot" class="btn btn-sm btn-outline-primary fw-bold">🤖 Bot sozlamasi</a>
                <a href="/logout" class="btn btn-sm btn-outline-danger fw-bold"><i class="bi bi-box-arrow-right me-1"></i>Chiqish</a>
                <form method="GET" action="/global_search" class="d-flex gap-1 m-0"><input class="form-control form-control-sm" name="q" placeholder="Do‘kon, mahsulot, buyurtma..." style="width:210px" required><button class="btn btn-sm btn-outline-primary">Qidirish</button></form>
                <a href="/audit_history" class="btn btn-sm btn-outline-dark">📜 Harakatlar tarixi</a><a href="/rahbar_mobile" class="btn btn-sm btn-outline-primary">📱 Rahbar mobil paneli</a>
                <a id="exportCurrentPage" href="/export_excel" class="btn btn-sm btn-success fw-bold"><i class="bi bi-file-earmark-excel me-1"></i>Shu sahifani Excelga olish</a>
                
                <form method="GET" action="/workspace" class="d-flex align-items-center gap-1 m-0 bg-light p-1 rounded border">
                    <span class="text-muted small px-1">Dan:</span>
                    <input type="date" name="start_date" value="{{ start_date }}" class="form-control form-control-sm" style="width: 130px;">
                    <span class="text-muted small px-1">Gacha:</span>
                    <input type="date" name="end_date" value="{{ end_date }}" class="form-control form-control-sm" style="width: 130px;">
                    <button type="submit" class="btn btn-sm btn-primary">Saralash</button>
                    <a href="/workspace#tab-dashboard" class="btn btn-sm btn-light border" title="Tozalash">✕</a>
                </form>
            </div>
        </div>
        <div class="p-4">
            <div class="tab-content">
                <div class="tab-pane fade" id="tab-subscription">{{ xa_billing|safe }}</div>
                <div class="tab-pane fade show active" id="tab-dashboard">{% if xa_insights %}<details class="card p-3 mb-3"><summary>Aqlli ogohlantirishlar</summary><p>Bugun yetkazilgan buyurtmalar: {{'{:,.0f}'.format(xa_insights.sales)}} so‘m</p><b>Qoldig‘i 5 yoki kam mahsulotlar</b>{% for p in xa_insights.low %}<p>{{p.name}} — {{p.stock}}</p>{% endfor %}<b>Eng katta qarzdorliklar</b>{% for d in xa_insights.debts %}<p>{{d.name}} — {{d.debt}} so‘m</p>{% endfor %}</details>{% endif %}
                    <div class="xa-hero"><div class="xa-eyebrow">Xoji Aka · WORKSPACE V7</div><h1>{{ xa_company_name }}</h1><p>Biznesingizning yagona boshqaruv markazi · {{ start_date }} — {{ end_date }}</p></div>
                    <div class="xa-quick">
                    {% if 'orders' in xa_enabled %}<button type="button" onclick="document.querySelector('[data-bs-target=&quot;#tab-orders&quot;]').click()"><i class="bi bi-cart-plus"></i>Buyurtmalar</button>{% endif %}
                    {% if 'inventory' in xa_enabled %}<button type="button" onclick="document.querySelector('[data-bs-target=&quot;#tab-inventory&quot;]').click()"><i class="bi bi-box-seam"></i>Ombor</button>{% endif %}
                    {% if 'clients' in xa_enabled %}<button type="button" onclick="document.querySelector('[data-bs-target=&quot;#tab-clients&quot;]').click()"><i class="bi bi-shop"></i>Do‘konlar</button>{% endif %}
                    </div>
                    <div class="row g-4 mb-4">
                        <div class="col-md-4">
                            <div class="stat-box stat-blue shadow-sm">
                                <div class="small text-white-50">Tanlangan Davr Tushumi</div>
                                <h2 class="fw-bold mt-1 mb-0">{{ "{:,.0f}".format(daily_sum) }} <span class="fs-6">so'm</span></h2>
                            </div>
                        </div>
                        <div class="col-md-4">
                            <div class="stat-box stat-green shadow-sm">
                                <div class="small text-white-50">Kassadagi Naqd Pul</div>
                                <h2 class="fw-bold mt-1 mb-0">{{ "{:,.0f}".format(kassa_balance) }} <span class="fs-6">so'm</span></h2>
                            </div>
                        </div>
                        <div class="col-md-4">
                            <div class="stat-box stat-red shadow-sm">
                                <div class="small text-white-50">Umumiy Nasiya (Qarzlar)</div>
                                <h2 class="fw-bold mt-1 mb-0">{{ "{:,.0f}".format(total_debt) }} <span class="fs-6">so'm</span></h2>
                            </div>
                        </div>
                    </div>
                    <div class="row g-3 mb-4">
                        <div class="col-md-3 col-6"><div class="card-glass p-3 h-100"><div class="small text-muted">Joriy oy AKB — tashrif buyurilgan do‘konlar</div><div class="fs-2 fw-bold text-primary">{{ month_akb_count }} <small class="fs-6">ta</small></div></div></div>
                        <div class="col-md-3 col-6"><div class="card-glass p-3 h-100"><div class="small text-muted">OKB — jami do‘konlar bazasi</div><div class="fs-2 fw-bold text-success">{{ total_okb_count }} <small class="fs-6">ta</small></div></div></div>
                        <div class="col-md-6"><div class="card-glass p-3 h-100"><div class="small text-muted">Joriy oy agentlar buyurtmalari</div><div class="fs-5 fw-bold">{{ month_agent_orders_total }} ta buyurtma · {{ '{:,.0f}'.format(month_agent_revenue_total) }} so‘m</div><div class="small text-muted">Bekor qilingan buyurtmalar hisobga olinmaydi</div></div></div>
                    </div>
                    <div class="card-glass p-3 mb-4">
                        <div class="d-flex justify-content-between align-items-center flex-wrap gap-2"><h6 class="fw-bold mb-0">📊 Joriy oy — agentlar olgan buyurtmalari</h6><span class="small text-muted">Buyurtmalar soni va jami summa</span></div>
                        <div class="table-responsive mt-2"><table class="table table-sm table-custom table-hover mb-0"><thead><tr><th>#</th><th>Agent</th><th>Buyurtmalar soni</th><th class="text-end">Jami buyurtma summasi</th></tr></thead><tbody>
                        {% for a in month_agent_rank_rows %}<tr><td>{{ loop.index }}</td><td class="fw-semibold">{{ a.agent }}</td><td>{{ a.orders_count }} ta</td><td class="text-end fw-bold">{{ '{:,.0f}'.format(a.revenue) }} so‘m</td></tr>{% else %}<tr><td colspan="4" class="text-center text-muted">Joriy oyda agent buyurtmalari yo‘q.</td></tr>{% endfor %}
                        </tbody></table></div>
                    </div>
                    <div class="card-glass p-3 mb-4 border-start border-4 border-warning"><div class="d-flex justify-content-between align-items-center flex-wrap gap-2"><h6 class="fw-bold mb-0">🔔 Boshqaruv ogohlantirishlari</h6><span class="badge bg-warning text-dark">{{ dashboard_alert_count }} ta e’tibor talab qiladi</span></div><div class="row g-2 mt-1"><div class="col-md-4"><a class="text-decoration-none" href="/workspace#tab-inventory">📦 Kam qoldiq: <b>{{dashboard_low_products|length}}</b></a></div><div class="col-md-4">⏳ 30 kun ichida muddati tugaydigan partiyalar: <b>{{dashboard_batches|length}}</b></div><div class="col-md-3">🏪 Kechikkan do‘kon tashriflari: <b>{{overdue_visits_count}}</b></div><div class="col-md-3">💳 Katta qarzdor do‘konlar: <b>{{dashboard_large_debts|length}}</b></div></div>{% if dashboard_large_debts %}<div class="mt-2 small"><b>Qarz chegarasi: {{"{:,.0f}".format(large_debt_threshold)}} so‘m</b>{% for d in dashboard_large_debts[:5] %}<div class="text-danger">{{d.name}} — {{"{:,.0f}".format(d.debt)}} so‘m</div>{% endfor %}</div>{% endif %}</div>
                    <div class="row g-4">
                        <div class="col-md-5">
                            <div class="card-glass p-4 h-100 d-flex flex-column align-items-center justify-content-center">
                                <h6 class="fw-bold mb-3 text-secondary w-100"><i class="bi bi-pie-chart-fill text-primary me-2"></i>Mahsulot Kategoriyalari Ulushi</h6>
                                <div style="width: 260px; height: 260px;"><canvas id="categoryDonutChart"></canvas></div>
                            </div>
                        </div>
                        <div class="col-md-7">
                            <div class="card-glass p-4 h-100">
                                <h6 class="fw-bold mb-3 text-secondary"><i class="bi bi-table me-2"></i>Kategoriyalar bo'yicha hisobot jadvali</h6>
                                <div class="table-responsive">
                                    <table class="table table-custom table-hover align-middle">
                                        <thead><tr><th>Kategoriya</th><th>Ulush (%)</th><th>Summa (so'm)</th></tr></thead>
                                        <tbody>
                                            {% for row in cat_table_data %}
                                            <tr>
                                                <td><span class="d-inline-block rounded-circle me-2" style="width: 10px; height: 10px; background-color: {{ row['color'] }};"></span><b>{{ row['name'] }}</b></td>
                                                <td><span class="badge bg-light text-dark border">{{ row['percent'] }}%</span></td>
                                                <td><b>{{ "{:,.0f}".format(row['amount']) }}</b></td>
                                            </tr>
                                            {% else %}
                                            <tr><td colspan="3" class="text-center py-4 text-muted">Ma'lumotlar mavjud emas</td></tr>
                                            {% endfor %}
                                        </tbody>
                                    </table>
                                </div>
                            </div>
                        </div>
                    </div>
                    <div class="row g-4 mt-1">
                        <div class="col-lg-7"><div class="card-glass p-4">
                            <h6 class="fw-bold mb-3">Bugungi savdo tushumi — mahsulotlar bo‘yicha (so‘m)</h6>
                            <canvas id="todayProductChart" height="150"></canvas>
                            <div class="table-responsive mt-3"><table class="table table-sm table-striped mb-0"><thead><tr><th>Mahsulot</th><th class="text-end">Tushum (so‘m)</th></tr></thead><tbody>
                            {% for r in today_sales_rows %}<tr><td>{{ r.product }}</td><td class="text-end fw-bold">{{ '{:,.0f}'.format(r.amount) }}</td></tr>{% else %}<tr><td colspan="2" class="text-center text-muted">Bugun hali savdo tushumi yo‘q.</td></tr>{% endfor %}
                            </tbody></table></div>
                        </div></div>
                        <div class="col-lg-5"><div class="card-glass p-4">
                            <h6 class="fw-bold mb-3">Agentlar bugungi olgan mahsuloti</h6>
                            <canvas id="todayAgentChart" height="150"></canvas>
                        </div></div>
                    </div>
                    <div class="card-glass p-3 mt-3">
                        <h6 class="fw-bold mb-2">Bugungi agentlar kesimida mahsulotlar</h6>
                        <div class="table-responsive"><table class="table table-sm table-striped align-middle mb-0"><thead><tr><th>Agent</th><th>Mahsulot</th><th class="text-end">Miqdor</th></tr></thead><tbody>
                        {% for r in today_agent_product_rows %}<tr><td>{{ r.agent }}</td><td>{{ r.product }}</td><td class="text-end fw-bold">{{ '{:,.2f}'.format(r.qty).rstrip('0').rstrip('.') }}</td></tr>{% else %}<tr><td colspan="3" class="text-center text-muted">Bugun hali buyurtma yo‘q.</td></tr>{% endfor %}
                        </tbody></table></div>
                    </div>
                </div>
                <div class="tab-pane fade" id="tab-orders">
                    <div class="alert alert-info py-2"><a href="/business_plus?section=delivery" class="fw-bold">🚚 Ekspeditor uchun yetkazib berish marshruti</a></div>
                    <div class="row g-4">
                        <div class="col-md-4">
                            <div class="card-glass p-4">
                                <h5 class="fw-bold text-primary mb-3"><i class="bi bi-cart-plus me-2"></i>Yangi Buyurtma Kiritish</h5>
                                <form action="/add_order" method="POST">
                                    <div class="mb-3">
                                        <label class="form-label small fw-bold">Do'kon qidirish va tanlash:</label>
                                        <input type="text" id="orderShopSearchInput" class="form-control form-control-sm mb-2" placeholder="Do'kon nomidan qidirish..." onkeyup="filterShopDropdown()">
                                        <select name="shop_name" id="orderShopSelect" class="form-select" required>
                                            <option value="">-- Do'konni tanlang --</option>
                                            {% for s in shops if s.xa_active_flag %}<option value="{{ s['name'] }}">{{ s['name'] }} ({{ s['region'] }})</option>{% endfor %}
                                        </select>
                                    </div>
                                    <div class="mb-3">
                                        <label class="form-label small fw-bold">Operator / Agent:</label>
                                        <input type="text" name="agent_name" class="form-control" value="Admin (Web)" required>
                                    </div>
                                    <div class="mb-3">
                                        <label class="form-label small fw-bold">Chegirma (Skidka so'mda):</label>
                                        <input type="number" step="any" name="discount" class="form-control" value="0">
                                    </div>
                                    <div class="mb-3">
                                        <label class="form-label small fw-bold">Izoh (Kommentariya):</label>
                                        <input type="text" name="comment" class="form-control" placeholder="Buyurtma uchun izoh...">
                                    </div>
                                    <hr>
                                    <label class="form-label small fw-bold text-secondary mb-2"><i class="bi bi-basket me-1"></i>Mahsulotlar Savatchasi:</label>
                                    <div id="order-items-container">
                                        <div class="row g-2 mb-2 order-item-row align-items-center">
                                            <div class="col-7">
                                                <input type="text" class="form-control form-control-sm mb-1 product-search-input" placeholder="Tovar qidirish..." onkeyup="filterProductDropdown(this)">
                                                <select name="product_name" class="form-select form-select-sm product-select-dropdown" required>
                                                    <option value="">-- Tovar tanlang --</option>
                                                    {% for p in products if p.xa_active_flag %}<option value="{{ p['name'] }}">{{ p['name'] }} (Sklad: {{ p['stock'] }}) - {{ "{:,.0f}".format(p['optom_price']) }} so'm</option>{% endfor %}
                                                </select>
                                            </div>
                                            <div class="col-4"><input type="number" step="any" name="qty" class="form-control form-control-sm" placeholder="Miqdor" value="1" required></div>
                                            <div class="col-1 text-center"><button type="button" class="btn btn-sm text-danger p-0" onclick="removeRow(this)"><i class="bi bi-trash fs-6"></i></button></div>
                                        </div>
                                    </div>
                                    <button type="button" class="btn btn-sm btn-outline-secondary w-100 mb-3 border-dashed" onclick="addItemRow()"><i class="bi bi-plus-circle me-1"></i> Yana mahsulot qo'shish</button>
                                    <button type="submit" class="btn btn-primary w-100 py-2 fw-bold shadow-sm">Buyurtmani Tasdiqlash</button>
                                </form>
                            </div>
                        </div>
                        <div class="col-md-8">
                            <div class="card-glass p-4 mb-3">
                                <h6 class="fw-bold mb-2"><i class="bi bi-printer me-1"></i>Tanlangan zakazlarni chop etish</h6>
                                <form action="/print_nakladnoy" method="GET" target="_blank" class="d-flex gap-2 align-items-center flex-wrap">
                                    <input type="text" id="selectedIdsInput" name="ids" class="form-control form-control-sm" placeholder="Tanlangan buyurtmalar" required readonly style="min-width:150px;flex:1">
                                    <select name="kind" class="form-select form-select-sm" style="max-width:220px"><option value="shops">Do‘konlar bo‘yicha alohida</option><option value="warehouse">Zavsklad uchun yig‘indi</option></select>
                                    <button type="submit" class="btn btn-sm btn-dark text-nowrap">Nakladnoy chop etish</button>
                                </form>
                                <form action="/update_status/0" method="POST" class="d-flex flex-wrap gap-2 mt-2" onsubmit="return confirm('Tanlangan buyurtmalar statusi o‘zgartirilsinmi?')">
                                  <input type="hidden" name="ids" id="v6StatusIds"><select name="status" class="form-select form-select-sm w-auto"><option>Otgruzka</option><option>Yetkazildi</option><option>Yangi</option><option>Bekor</option></select><input name="reason" required placeholder="Sabab" class="form-control form-control-sm w-auto"><button class="btn btn-sm btn-primary">Tanlangan statuslarni saqlash</button>
                                </form>
                                <form action="/bulk_order_payments" method="POST" id="bulkPaymentForm" class="d-flex gap-2 align-items-center mt-2 flex-wrap" onsubmit="return confirm('Tanlangan buyurtmalar bo‘yicha kiritilgan to‘lovlarni kassaga yozamizmi?')">
                                    <input type="hidden" name="ids" id="paymentSelectedIds">
                                    <span class="small text-muted">Yetkazilgan buyurtmalarga yuqoridagi summalarni yozing, keyin:</span>
                                    <button type="submit" class="btn btn-sm btn-success text-nowrap"><i class="bi bi-cash-coin me-1"></i>Tanlangan to‘lovlarni kassaga kirim qilish</button>
                                </form>
                            </div>
                            <div class="card-glass p-4">
                                <div class="d-flex justify-content-between align-items-center mb-3 flex-wrap gap-2">
                                    <h5 class="fw-bold mb-0"><i class="bi bi-list-check me-2"></i>Barcha Buyurtmalar</h5>
                                    <div class="d-flex gap-2">
                                        <select id="statusFilter" class="form-select form-select-sm" style="width: 140px;" onchange="filterOrdersTable()">
                                            <option value="">Barcha statuslar</option>
                                            <option value="Yangi">Yangi</option>
                                            <option value="Otgruzka">Otgruzka</option>
                                            <option value="Yetkazildi">Yetkazildi</option>
                                            <option value="Bekor">Bekor</option>
                                        </select>
                                        <input type="text" id="orderSearch" class="form-control form-control-sm" placeholder="Buyurtma qidirish..." style="width: 180px;" onkeyup="filterOrdersTable()">
                                    </div>
                                </div>
                                <div class="table-responsive">
                                    <table class="table table-custom table-hover align-middle" id="ordersTable">
                                        <thead>
                                            <tr>
                                                <th style="width: 30px;"><input type="checkbox" id="selectAllOrders" onclick="toggleSelectAllOrders(this)"></th>
                                                <th>ID / Vaqt</th>
                                                <th>Do'kon</th>
                                                <th>Summa & Tafsilot</th>
                                                <th>Status & Tarix</th>
                                                <th>Amallar</th>
                                            </tr>
                                        </thead>
                                        <tbody>
                                            {% for o in orders %}
                                            <tr data-status="{{ o['status'] }}">
                                                <td><input type="checkbox" class="order-checkbox" value="{{ o['id'] }}" onclick="updateSelectedIds()"></td>
                                                <td><b>#{{ o['id'] }}</b><br><small class="text-muted">{{ o['date'] }}</small></td>
                                                <td><b>{{ o['shop_name'] }}</b><br><small class="text-muted">Agent: {{ o['agent_name'] }}</small></td>
                                                <td>
                                                    <div class="fw-bold text-primary mb-1">Jami: {{ "{:,.0f}".format(o['total_sum']) }} so'm</div>
                                                    {% if o['status'] == 'Yetkazildi' %}
                                                    <div class="small text-success">Kirim: {{ "{:,.0f}".format(o['paid_amount']) }} | Qoldiq: {{ "{:,.0f}".format(o['remaining_amount']) }}</div>
                                                    <input type="number" min="0" max="{{ o['remaining_amount'] }}" step="any" name="payment_{{ o['id'] }}" form="bulkPaymentForm" class="form-control form-control-sm mt-1 order-payment-input" data-order-id="{{ o['id'] }}" placeholder="Kassaga kirim summasi" style="max-width:190px"><button type="button" class="btn btn-sm btn-outline-secondary" title="Qoldiqni to‘ldirish" onclick="this.previousElementSibling.value=this.previousElementSibling.max">▾</button> <button form="bulkPaymentForm" name="single_id" value="{{o.id}}" class="btn btn-sm btn-success">Kirim</button>
                                                    {% endif %}
                                                    <details>
                                                        <summary class="text-secondary small" style="cursor: pointer;">Tafsilotni ko'rish</summary>
                                                        <code style="font-size: 11px; white-space: pre-line;" class="text-dark d-block mt-1 bg-light p-1 rounded">{{ o['items_text'] }}</code>
                                                    </details>
                                                    {% if o['comment'] %}<small class="text-info fw-bold d-block mt-1"><i class="bi bi-chat-left-text me-1"></i>Izoh: {{ o['comment'] }}</small>{% endif %}
                                                    {% if o['discount'] and o['discount'] > 0 %}<small class="text-danger">Skidka: -{{ "{:,.0f}".format(o['discount']) }} so'm</small><br>{% endif %}
                                                </td>
                                                <td>
                                                    <span class="badge {% if o['status'] == 'Bekor' %}bg-danger{% elif o['status'] == 'Yetkazildi' %}bg-success{% else %}bg-secondary{% endif %} mb-1">{{ o['status'] }}</span>
                                                    <div style="font-size: 11px; color: #64748b;" class="mt-1">
                                                        {% if o['history'] %}
                                                            {% for h in o['history'] %}<div><b>{{ h['status'] }}:</b> {{ h['changed_at'] }}</div>{% endfor %}
                                                        {% else %}
                                                            <div>Yaratildi: {{ o['date'] }}</div>
                                                        {% endif %}
                                                    </div>
                                                </td>
                                                <td>
                                                    {% if o['status'] == 'Yangi' %}
                                                    <button type="button" class="btn btn-sm btn-outline-primary py-0 px-2 mb-1 w-100" style="font-size: 11px;" onclick='openEditOrderModal({{ o["id"]|tojson }}, {{ o["shop_name"]|tojson }}, {{ (o["discount"] or 0)|tojson }}, {{ o["comment"]|tojson }}, {{ (o["price_type"] or "optom")|tojson }}, {{ o["items_text"]|tojson }})'> <i class="bi bi-pencil"></i> Tahrir </button>
                                                    {% endif %}
                                                    <form action="/update_status/{{ o['id'] }}" method="POST" class="d-flex gap-1 mb-1 flex-wrap" onsubmit="return confirm('Status o‘zgartirilsinmi?')">
                                                        <input name="reason" required placeholder="Sabab" class="form-control form-control-sm">
                                                        <select name="status" class="form-select form-select-sm" style="font-size: 11px; width: 90px;">
                                                            <option value="Yangi" {% if o['status'] == 'Yangi' %}selected{% endif %}>Yangi</option>
                                                            <option value="Otgruzka" {% if o['status'] == 'Otgruzka' %}selected{% endif %}>Otgruzka</option>
                                                            <option value="Yetkazildi" {% if o['status'] == 'Yetkazildi' %}selected{% endif %}>Yetkazildi</option>
                                                            <option value="Bekor" {% if o['status'] == 'Bekor' %}selected{% endif %}>Bekor</option>
                                                        </select>
                                                        <button type="submit" class="btn btn-sm btn-success px-2"><i class="bi bi-check"></i></button>
                                                    </form>
                                                    <a href="/nakladnoy_print/{{ o['id'] }}" target="_blank" class="btn btn-sm btn-outline-dark py-0 w-100" style="font-size: 11px;"><i class="bi bi-printer me-1"></i>A4 nakladnoy (2 nusxa)</a><a href="/print_nakladnoy/{{ o['id'] }}" target="_blank" class="btn btn-sm btn-outline-secondary py-0 w-100 mt-1" style="font-size: 10px;">Excel nakladnoy</a>
                                                </td>
                                            </tr>
                                            {% else %}
                                            <tr><td colspan="6" class="text-center text-muted py-4">Buyurtmalar yo'q</td></tr>
                                            {% endfor %}
                                        </tbody>
                                    </table>
                                </div>
                            </div>
                        </div>
                    </div>
                </div>
                <div class="tab-pane fade" id="tab-inventory">{% if xa_returns_panel %}<div class="card p-3 mb-3"><h5>Vozvrat va brak nazorati</h5><p>Bu oy tannarx bo‘yicha yo‘qotish: <strong>{{ '{:,.0f}'.format(xa_returns_panel.loss) }} so‘m</strong></p>{% if xa_returns_panel.message %}<div class="alert alert-info">{{ xa_returns_panel.message }}</div>{% endif %}<details><summary class="btn btn-outline-primary">Vozvrat yoki brak kiritish</summary><form method="post" action="/warehouse/returns/save" class="row g-2 mt-2"><input type="hidden" name="csrf" value="{{ xa_returns_panel.csrf }}"><input type="hidden" name="token" value="{{ xa_returns_panel.token }}"><div class="col-md-4"><label>Mahsulot</label><select name="product_id" class="form-select" required>{% for p in xa_returns_panel.products %}<option value="{{p.id}}">{{p.name}} ({{p.stock}})</option>{% endfor %}</select></div><div class="col-md-4"><label>Amal</label><select name="kind" class="form-select"><option value="return_good">Yaroqli vozvrat (+ ombor)</option><option value="return_bad">Yaroqsiz vozvrat (omborga kirmaydi)</option><option value="brak">Ombordagi brak (- ombor)</option><option value="expired">Muddati o‘tgan (- ombor)</option></select></div><div class="col-md-4"><label>Miqdor</label><input class="form-control" name="qty" type="number" min="0.000001" step="any" required></div><div class="col-md-6"><label>Do‘kon / nakladnoy</label><input class="form-control" name="source" maxlength="200"></div><div class="col-md-6"><label>Sabab</label><input class="form-control" name="reason" maxlength="500" required></div><p class="small text-muted">Faqat jismoniy qoldiq va tannarx nazorati. Qarz, kassa va partiyalar avtomatik o‘zgarmaydi.</p><button class="btn btn-success" type="submit">Saqlash</button></form></details><details class="mt-3"><summary>Oxirgi 100 ta hujjat</summary><div class="table-responsive"><table class="table table-sm"><thead><tr><th>Sana / №</th><th>Mahsulot</th><th>Amal</th><th>Miqdor</th><th>Tannarx jami</th><th>Manba / sabab</th><th>Xodim</th></tr></thead><tbody>{% for r in xa_returns_panel.rows %}<tr><td>{{r.created_at}} / VR-{{r.id}}</td><td>{{r.product_name}}</td><td>{{ {'return_good':'Yaroqli vozvrat','return_bad':'Yaroqsiz vozvrat','brak':'Brak','expired':'Muddati o‘tgan'}[r.kind] }}</td><td>{{r.qty}}</td><td>{{ '{:,.0f}'.format(r.qty*r.cost) }}</td><td>{{r.source}} / {{r.reason}}</td><td>{{r.actor}}</td></tr>{% endfor %}</tbody></table></div></details></div>{% endif %}<form action="/excel-center/stock" method="post" enctype="multipart/form-data" class="xa-inline-import d-flex flex-wrap gap-2 align-items-center mb-2"><input type="hidden" name="csrf" value="{{ xa_inline_csrf }}"><input type="hidden" name="apply" value="1"><input type="hidden" name="correction_reason" value="Excel import"><input type="file" name="file" accept=".xlsx" required class="form-control form-control-sm" style="max-width:280px"><button class="btn btn-sm btn-success">Qoldiq import</button><a class="btn btn-sm btn-outline-secondary" href="/excel-center/stock?download=template">Excel namuna</a><a class="btn btn-sm btn-outline-secondary" href="/excel-center/stock?download=export">Eksport</a><span class="xa-result small" role="status"></span></form><form action="/excel-center/prices" method="post" enctype="multipart/form-data" class="xa-inline-import d-flex flex-wrap gap-2 align-items-center mb-2"><input type="hidden" name="csrf" value="{{ xa_inline_csrf }}"><input type="hidden" name="apply" value="1"><input type="hidden" name="correction_reason" value="Excel import"><input type="file" name="file" accept=".xlsx" required class="form-control form-control-sm" style="max-width:280px"><button class="btn btn-sm btn-success">Narx import</button><a class="btn btn-sm btn-outline-secondary" href="/excel-center/prices?download=template">Excel namuna</a><a class="btn btn-sm btn-outline-secondary" href="/excel-center/prices?download=export">Eksport</a><span class="xa-result small" role="status"></span></form><form action="/excel-center/suppliers" method="post" enctype="multipart/form-data" class="xa-inline-import d-flex flex-wrap gap-2 align-items-center mb-2"><input type="hidden" name="csrf" value="{{ xa_inline_csrf }}"><input type="hidden" name="apply" value="1"><input type="hidden" name="correction_reason" value="Excel import"><input type="file" name="file" accept=".xlsx" required class="form-control form-control-sm" style="max-width:280px"><button class="btn btn-sm btn-success">Postavshik import</button><a class="btn btn-sm btn-outline-secondary" href="/excel-center/suppliers?download=template">Excel namuna</a><a class="btn btn-sm btn-outline-secondary" href="/excel-center/suppliers?download=export">Eksport</a><span class="xa-result small" role="status"></span></form>
                    <div class="card-glass p-3 mb-3"><div class="d-flex justify-content-between flex-wrap gap-2"><h6 class="fw-bold">📦 Sklad nazorati</h6><a href="/business_plus?section=warehouse">Shtrix-kod va partiyalarni boshqarish</a></div><h6 class="mt-2">Kam qolgan mahsulotlar</h6>{% for p in dashboard_low_products %}<span class="badge bg-danger me-1 mb-1">{{p.name}}: {{p.stock}} / min {{p.min_stock}}</span>{% else %}<small class="text-muted">Kam qoldiq aniqlanmadi yoki minimum belgilanmagan.</small>{% endfor %}<hr><h6>Yaqin 30 kunda muddati tugaydigan partiyalar</h6>{% for b in dashboard_batches %}<div class="small text-danger">{{b.product_name}} — {{b.expiry_date}} — {{b.qty}}</div>{% else %}<small class="text-muted">Yaqin muddatli partiya yo‘q.</small>{% endfor %}</div>
                    <div class="card-glass p-3 mb-3"><div class="d-flex justify-content-between"><h6 class="fw-bold">🏭 Ishlab chiqarish rejasi</h6><a href="/business_plus?section=production">Batafsil</a></div><div class="table-responsive"><table class="table table-sm table-custom"><thead><tr><th>Mahsulot</th><th>Kerak</th><th>Qoldiq</th><th>Yetishmaydi</th></tr></thead><tbody>{% for name,qty in dashboard_production.items() %}{% set pr=dashboard_product_map.get(name) %}<tr><td>{{name}}</td><td>{{'%.2f'|format(qty)}}</td><td>{{pr.stock if pr else 0}}</td><td class="text-danger fw-bold">{{[qty-(pr.stock if pr else 0),0]|max}}</td></tr>{% else %}<tr><td colspan="4">Faol buyurtma yo‘q.</td></tr>{% endfor %}</tbody></table></div></div>
                    <div class="row g-4 mb-4">
                        <div class="col-md-12">
                            <div class="card-glass p-3 bg-light border">
                                <h6 class="fw-bold mb-2"><i class="bi bi-file-earmark-excel text-success me-2"></i>Exceldan Mahsulotlar Bazasini Yuklash (Import)</h6>
                                <form action="/excel-center/catalog" method="post" enctype="multipart/form-data" class="xa-inline-import d-flex flex-wrap gap-2 align-items-center mb-2"><input type="hidden" name="csrf" value="{{ xa_inline_csrf }}"><input type="hidden" name="apply" value="1"><input type="hidden" name="correction_reason" value="Excel import"><input type="file" name="file" accept=".xlsx" required class="form-control form-control-sm" style="max-width:280px"><button class="btn btn-sm btn-success">Excelni Skladga Yuklash</button><a class="btn btn-sm btn-outline-secondary" href="/excel-center/catalog?download=template">Excel namuna</a><a class="btn btn-sm btn-outline-secondary" href="/excel-center/catalog?download=export">Eksport</a><span class="xa-result small" role="status"></span></form>
                            </div>
                        </div>
                    </div>
                    <div class="row g-4">
                        <div class="col-md-5">
                            <div class="card-glass p-4">
                                <div class="d-flex justify-content-between align-items-center flex-wrap gap-2 mb-2">
                                    <h5 class="fw-bold mb-0"><i class="bi bi-truck me-2 text-primary"></i>Postavshikdan partiyaviy kirim</h5>
                                    <span class="badge bg-success">Asosiy kirim</span>
                                </div>
                                <p class="text-muted small mb-3">Bitta postavshik yuborgan bir nechta mahsulotni bitta kirim hujjatida kiriting. Miqdor, kelish narxi, partiya va yaroqlilik muddatini yozing. Saqlangandan keyin hujjatni tahrirlash ham mumkin.</p>
                                <a href="/stock_receipts" class="btn btn-primary btn-lg w-100"><i class="bi bi-box-arrow-in-down me-2"></i>📥 Yangi partiyaviy kirim</a>
                                <details class="mt-3 border rounded p-3">
                                    <summary class="fw-bold" style="cursor:pointer">Tezkor kirim — faqat bitta mahsulot</summary>
                                    <div class="pt-3">
                                <form action="/add_stock" method="POST">
                                    <div class="mb-3">
                                        <label class="form-label small fw-bold">Mahsulot:</label>
                                        <select name="product_select" id="p_sel" class="form-select" onchange="toggleNewProd()" required>
                                            <option value="">-- Tanlang --</option>
                                            <option value="NEW" class="fw-bold text-primary">+ Yangi mahsulot qo'shish</option>
                                            {% for p in products if p.xa_active_flag %}<option value="{{ p['name'] }}">{{ p['name'] }}</option>{% endfor %}
                                        </select>
                                    </div>
                                    <div id="new_prod_div" class="d-none bg-light p-3 rounded mb-3 border">
                                        <div class="mb-2"><label class="form-label small text-primary fw-bold">Yangi nom:</label><input type="text" name="new_product_name" id="new_p_name" class="form-control"></div>
                                        <div><label class="form-label small text-primary fw-bold">Kategoriya:</label><input type="text" name="new_product_category" class="form-control" placeholder="Masalan: Ichimliklar"></div>
                                    </div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Miqdor:</label><input type="number" step="any" name="qty" class="form-control" required></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Tan narxi:</label><input type="number" step="any" name="cost_price" class="form-control" required></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Optom narxi:</label><input type="number" step="any" name="optom_price" class="form-control" required></div>
                                    <button type="submit" class="btn btn-outline-primary w-100">Bitta mahsulotni tezkor kirim qilish</button>
                                </form>
                                    </div>
                                </details>
                            </div>
                        </div>
                        <div class="col-md-7">
                            <div class="card-glass p-4 mb-4">
                                <div class="d-flex justify-content-between align-items-center mb-3">
                                    <h5 class="fw-bold mb-0"><i class="bi bi-boxes me-2"></i>Ombordagi Qoldiqlar va Narxlar</h5>
                                    <input type="text" id="productSearchInput" class="form-control form-control-sm" placeholder="Mahsulot qidirish..." style="width: 200px;" onkeyup="filterProductsTable()">
                                </div>
                                <div class="table-responsive">
                                    <script>
document.addEventListener('submit',async function(e){const f=e.target;if(!f.matches('.xa-inline-import,#xaBulkAdjust'))return;e.preventDefault();const bulk=f.id==='xaBulkAdjust';const status=bulk?document.getElementById('xaBulkResult'):f.querySelector('.xa-result');if(bulk){const reason=prompt('Barcha korrektirovkalar uchun sabab:');if(!reason||!reason.trim())return;document.getElementById('xaBulkReason').value=reason.trim();}else if(!confirm('Excel ma’lumotlarini bazaga kiritishni tasdiqlaysizmi?'))return;const btn=f.querySelector('button');btn.disabled=true;status.textContent='Saqlanmoqda...';try{const r=await fetch(f.action,{method:'POST',body:new FormData(f),headers:{'X-XA-Inline':'1'}});const j=await r.json();status.textContent=j.message;if(r.ok){sessionStorage.setItem('xa_inline_message',j.message);location.reload();}}catch(err){status.textContent='Natijani tekshirib ko‘ring. Aloqa xatosi.';}finally{btn.disabled=false;}});
document.addEventListener('DOMContentLoaded',()=>{const m=sessionStorage.getItem('xa_inline_message');if(m){sessionStorage.removeItem('xa_inline_message');alert(m);}});
</script><form id="xaBulkAdjust" action="/adjust_stock_bulk" method="post" class="mb-2"><input type="hidden" name="csrf" value="{{xa_inline_csrf}}"><input type="hidden" name="correction_reason" id="xaBulkReason"><button class="btn btn-primary">Korrektirovat</button> <a class="btn btn-outline-secondary" href="/warehouse_history">Tarix</a><span id="xaBulkResult" role="status" class="ms-2"></span></form><table class="table table-custom table-hover align-middle" id="productsTable">
                                        <thead><tr><th>Mahsulot</th><th>Qoldiq</th><th>Tannarx</th><th>Optom narx</th><th>Chakana narx</th><th>Sklad +-</th></tr></thead>
                                        <tbody>
                                            {% for p in products %}
                                            <tr>
                                                <td class="product-row" onclick='openEditProductModal({{ p["id"]|tojson }}, {{ p["name"]|tojson }}, {{ p["category"]|tojson }}, {{ p["stock"]|tojson }}, {{ p["cost_price"]|tojson }}, {{ p["optom_price"]|tojson }}, {{ p["chakana_price"]|tojson }}, {{ p["agent_percent"]|tojson }})'>
                                                    <b>{{ p['name'] }}</b><br><small class="text-muted">{{ p['category'] }}</small> {% if not p.xa_active_flag %}<small class="text-danger">Arxiv</small>{% endif %}<form method="post" action="/update_product/{{p.id}}/active" onclick="event.stopPropagation()"><input type="hidden" name="csrf" value="{{xa_inline_csrf}}"><button class="btn btn-sm btn-outline-danger" name="active" value="{{0 if p.xa_active_flag else 1}}">{{'Arxivlash' if p.xa_active_flag else 'Tiklash'}}</button></form>
                                                </td>
                                                <td><span class="badge bg-success fs-6">{{ p['stock'] }}</span></td>
                                                <td>{{ "{:,.0f}".format(p['cost_price']) }}</td>
                                                <td>{{ "{:,.0f}".format(p['optom_price']) }}</td>
                                                <td>{{ "{:,.0f}".format(p['chakana_price']) }}</td>
                                                <td>
                                                    <input form="xaBulkAdjust" type="number" step="any" name="delta_{{p.id}}" class="form-control form-control-sm" placeholder="+5 / -5" style="width:110px">
                                                </td>
                                            </tr>
                                            {% endfor %}
                                        </tbody>
                                    </table>
                                </div>
                            </div>
                            
                            <!-- Skladga kirim qilingan mahsulotlar tarixi (Product incomes history) -->
                            <div class="card-glass p-4">
                                <h5 class="fw-bold mb-3"><i class="bi bi-clock-history me-2 text-primary"></i>Skladga Tovar Kirim Tarixi (Product Incomes History)</h5>
                                <div class="table-responsive" style="max-height: 250px;">
                                    <table class="table table-sm table-bordered">
                                        <thead><tr><th>Sana</th><th>Mahsulot / Tafsilot</th><th>Miqdor</th></tr></thead>
                                        <tbody>
                                            {% for inc in product_incomes_history %}
                                            <tr>
                                                <td><small>{{ inc['date'] }}</small></td>
                                                <td>{{ inc['product_name'] }}</td>
                                                <td class="text-success fw-bold">+{{ inc['qty'] }}</td>
                                            </tr>
                                            {% else %}
                                            <tr><td colspan="3" class="text-center text-muted">Kirim tarixi mavjud emas</td></tr>
                                            {% endfor %}
                                        </tbody>
                                    </table>
                                </div>
                            </div>
                        </div>
                    </div>
                </div>
                <div class="tab-pane fade" id="tab-clients"><a class="btn btn-success mb-3" href="/tg-shop-admin">Telegram do‘konchilar va buyurtmalar</a><form action="/excel-center/debt" method="post" enctype="multipart/form-data" class="xa-inline-import d-flex flex-wrap gap-2 align-items-center mb-2"><input type="hidden" name="csrf" value="{{ xa_inline_csrf }}"><input type="hidden" name="apply" value="1"><input type="hidden" name="correction_reason" value="Excel import"><input type="file" name="file" accept=".xlsx" required class="form-control form-control-sm" style="max-width:280px"><button class="btn btn-sm btn-success">Qarz import</button><a class="btn btn-sm btn-outline-secondary" href="/excel-center/debt?download=template">Excel namuna</a><a class="btn btn-sm btn-outline-secondary" href="/excel-center/debt?download=export">Eksport</a><span class="xa-result small" role="status"></span></form><form action="/excel-center/visits" method="post" enctype="multipart/form-data" class="xa-inline-import d-flex flex-wrap gap-2 align-items-center mb-2"><input type="hidden" name="csrf" value="{{ xa_inline_csrf }}"><input type="hidden" name="apply" value="1"><input type="hidden" name="correction_reason" value="Excel import"><input type="file" name="file" accept=".xlsx" required class="form-control form-control-sm" style="max-width:280px"><button class="btn btn-sm btn-success">Tashrif import</button><a class="btn btn-sm btn-outline-secondary" href="/excel-center/visits?download=template">Excel namuna</a><a class="btn btn-sm btn-outline-secondary" href="/excel-center/visits?download=export">Eksport</a><span class="xa-result small" role="status"></span></form>
                    <details class="card-glass p-3 mb-3"><summary class="fw-bold d-flex align-items-center justify-content-between flex-wrap gap-2" style="cursor:pointer;list-style:none"><span>🏪 Do‘konlar CRM — oborot va qarzdorlik</span><span class="btn btn-sm btn-outline-secondary">Bosib ko‘rish / yopish</span></summary><div class="d-flex justify-content-end mt-2"><a href="/business_plus?section=shops">To‘liq CRM</a></div><div class="table-responsive mt-2"><table class="table table-sm table-custom"><thead><tr><th>Do‘kon</th><th>Buyurtma</th><th>Oborot</th><th>Qarz</th><th></th></tr></thead><tbody>{% for c in dashboard_shop_crm %}<tr><td>{{c.shop.name}}</td><td>{{c.count}}</td><td>{{"{:,.0f}".format(c.turnover)}} so‘m</td><td>{{"{:,.0f}".format(c.shop.debt or 0)}} so‘m</td><td><a href="/shop_turnover/{{c.shop.id}}">Tarix</a></td></tr>{% endfor %}</tbody></table></div><h6 class="fw-bold mt-3">So‘nggi tashriflar</h6>{% for v in dashboard_shop_visits %}<div class="border-bottom py-1 small">{{v.shop_name}} · {{v.agent_name}} · {{v.visit_date}}</div>{% else %}<small class="text-muted">Tashriflar yo‘q.</small>{% endfor %}</details>
                    <div class="row g-4 mb-4">
                        <div class="col-md-12">
                            <div class="card-glass p-3 bg-light border">
                                <h6 class="fw-bold mb-2"><i class="bi bi-file-earmark-excel text-success me-2"></i>Exceldan Do'konlar Bazasini Yuklash (Import)</h6>
                                <form action="/excel-center/shops" method="post" enctype="multipart/form-data" class="xa-inline-import d-flex flex-wrap gap-2 align-items-center mb-2"><input type="hidden" name="csrf" value="{{ xa_inline_csrf }}"><input type="hidden" name="apply" value="1"><input type="hidden" name="correction_reason" value="Excel import"><input type="file" name="file" accept=".xlsx" required class="form-control form-control-sm" style="max-width:280px"><button class="btn btn-sm btn-success">Excelni Yuklash</button><a class="btn btn-sm btn-outline-secondary" href="/excel-center/shops?download=template">Excel namuna</a><a class="btn btn-sm btn-outline-secondary" href="/excel-center/shops?download=export">Eksport</a><span class="xa-result small" role="status"></span></form>
                            </div>
                        </div>
                    </div>
                    <div class="row g-4">
                        <div class="col-md-4">
                            <div class="card-glass p-4">
                                <h5 class="fw-bold mb-3"><i class="bi bi-shop-window me-2 text-success"></i>Yangi Do'kon Qo'shish</h5>
                                <form action="/add_shop" method="POST">
                                    <div class="mb-3"><label class="form-label small fw-bold">Nomi:</label><input type="text" name="name" class="form-control" required></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Telefon:</label><input type="text" name="phone" class="form-control" required></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Territoriya (Hudud / Zona):</label><input type="text" name="territory" class="form-control" placeholder="Masalan: Chilonzor-1" required></div>
    
                                    <div class="mb-3"><label class="form-label small fw-bold">Hududi (Tarif):</label><input type="text" name="region" class="form-control" placeholder="Masalan: Chilonzor"></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Orienteri:</label><input type="text" name="landmark" class="form-control" placeholder="Masalan: Makro yonida"></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Berilgan inventarlar:</label><input type="text" name="inventory" class="form-control" placeholder="Masalan: 1 ta Xolodilnik"></div>
                                    <div class="mb-3">
                                        <label class="form-label small fw-bold">Tashrif kunlari:</label>
                                        <div class="d-flex flex-wrap gap-1">
                                            <span class="day-badge" onclick="toggleDay(this, 'D')">D</span>
                                            <span class="day-badge" onclick="toggleDay(this, 'S')">S</span>
                                            <span class="day-badge" onclick="toggleDay(this, 'Ch')">Ch</span>
                                            <span class="day-badge" onclick="toggleDay(this, 'P')">P</span>
                                            <span class="day-badge" onclick="toggleDay(this, 'J')">J</span>
                                            <span class="day-badge" onclick="toggleDay(this, 'Sh')">Sh</span>
                                            <span class="day-badge" onclick="toggleDay(this, 'Ya')">Ya</span>
                                        </div>
                                        <input type="hidden" name="visit_days" id="visit_days_input">
                                    </div>
                                    <button type="submit" class="btn btn-success w-100">Saqlash</button>
                                </form>
                            </div>
                        </div>
                        <div class="col-12">
                            <div class="card-glass p-4">
                                <div class="d-flex justify-content-between align-items-center mb-3">
                                    <h5 class="fw-bold mb-0"><i class="bi bi-people me-2"></i>Do'konlar Ro'yxati</h5>
                                    <input type="text" id="shopSearchInput" class="form-control form-control-sm" placeholder="Do‘kon yoki tashrif kunini qidirish..." style="width: 200px;" onkeyup="filterShopsTable()">
                                </div>
                                <style>#shopsTable{width:100%;table-layout:auto;min-width:680px} #shopsTable td,#shopsTable th{padding:6px!important;white-space:normal;overflow-wrap:anywhere} #shopsTable td:first-child,#shopsTable th:first-child{position:sticky;left:0;background:#fff;z-index:2;min-width:115px} #shopsTable tbody tr:nth-child(even) td{background:#f1f5f9} #shopsTable .xa-money{width:112px;min-width:90px} #shopsTable .badge{white-space:normal}</style>
<form id="xaSingleShop" action="/pay_debt" method="post"><input type="hidden" name="shop_id"><input type="hidden" name="amount"><input type="hidden" name="csrf" value="{{xa_inline_csrf}}"></form><form id="xaShopBulk" action="/pay_debt_bulk" method="post" class="mb-2" onsubmit="return xaShopConfirm(event)"><input type="hidden" name="csrf" value="{{xa_inline_csrf}}"><input type="hidden" name="token" id="xaShopToken" value="{{ xa_shop_bulk_token() }}"><label>Amal: <select name="mode" id="xaShopMode" onchange="xaShopSum()"><option value="payment">Kassaga kirim</option><option value="opening">Qarz qo‘shish (kassasiz)</option><option value="set">Qarz qoldig‘ini belgilash (kassasiz)</option></select></label> <strong id="xaShopTotal">Jami: 0 so‘m</strong> <button class="btn btn-success" id="xaShopSubmit">Hammasini kirim qilish</button></form>
<script>function xaShopSum(){var n=0,d=0,c=0,m=document.getElementById('xaShopMode').value;document.querySelectorAll('.xa-money').forEach(function(x){x.min=m==='payment'?'-1000000000000':'0';if(x.value!==''){var v=Number(x.value);if(v>0)n+=v;if(v<0)d-=v;if(v!==0||m==='set')c++;}});document.getElementById('xaShopTotal').textContent=m==='payment'?'Kirim: '+n.toLocaleString('ru-RU')+' / Eski qarz: '+d.toLocaleString('ru-RU')+' so‘m / '+c+' ta':'Jami: '+n.toLocaleString('ru-RU')+' so‘m / '+c+' ta';document.getElementById('xaShopSubmit').textContent=document.getElementById('xaShopMode').value==='payment'?'Hammasini kirim qilish':'Qarzlarni saqlash';} function xaShopConfirm(e){xaShopSum();if(!confirm(document.getElementById('xaShopMode').selectedOptions[0].text+' — '+document.getElementById('xaShopTotal').textContent+'?'))return false;document.getElementById('xaShopSubmit').disabled=true;return true;} </script>
<div class="table-responsive">
                                    <table class="table table-custom table-hover align-middle" id="shopsTable">
                                        <thead><tr><th>Do'kon / Tel</th><th>Hudud & Orienter</th><th>Tashrif kuni</th><th>Inventar</th><th>Qarz</th><th>Summa</th><th>Amallar</th></tr></thead>
                                        <tbody>
                                            {% for s in shops %}
                                            <tr class="shop-row" onclick='openEditShopModal({{ s["id"]|tojson }}, {{ s["name"]|tojson }}, {{ s["phone"]|tojson }}, {{ s["region"]|tojson }}, {{ s["landmark"]|tojson }}, {{ s["visit_days"]|tojson }}, {{ s["inventory"]|tojson }}, {{ s["territory"]|tojson }})'>
                                                <td><b>{{ s['name'] }}</b> {% if not s.xa_active_flag %}<small class="text-danger">Nofaol</small>{% endif %}<br><small class="text-muted">{{ s['phone'] }}</small></td>
                                                <td><b>{{ s['region'] }}</b><br><small class="text-muted">{{ s['landmark'] }}</small></td>
                                                <td><span class="badge bg-light text-dark border">{{ s['visit_days'] }}</span></td>
                                                <td><small class="text-primary fw-bold">{{ s['inventory'] }}</small></td>
                                                <td><b class="text-danger">{{ "{:,.0f}".format(s['debt']) }} so'm</b></td>
                                                <td onclick="event.stopPropagation()"><input form="xaShopBulk" class="form-control form-control-sm xa-money" type="number" min="-1000000000000" max="1000000000000" step="1" name="amount_{{s['id']}}" placeholder="So‘m" oninput="xaShopSum()"><button type="button" class="btn btn-sm btn-outline-secondary" onclick="this.previousElementSibling.value={{ [s.debt,0]|max }};xaShopSum()">▾</button><button type="button" class="btn btn-sm btn-success" onclick="var f=document.getElementById('xaSingleShop');f.elements.shop_id.value='{{s.id}}';f.elements.amount.value=this.parentElement.querySelector('input').value;if(Number(f.elements.amount.value)>0 &amp;&amp; confirm('Kassaga kirim qilinsinmi?')) f.submit()">Kirim</button></td>
<td onclick="event.stopPropagation();" class="text-nowrap">
                                                    <button type="button" class="btn btn-sm btn-outline-primary py-0 px-2 me-1" onclick='openEditShopModal({{ s["id"]|tojson }}, {{ s["name"]|tojson }}, {{ s["phone"]|tojson }}, {{ s["region"]|tojson }}, {{ s["landmark"]|tojson }}, {{ s["visit_days"]|tojson }}, {{ s["inventory"]|tojson }}, {{ s["territory"]|tojson }})'><i class="bi bi-pencil"></i> Tahrir</button><a class="btn btn-sm btn-outline-success py-0 px-2 me-1" href="/shop_turnover/{{ s['id'] }}" onclick="event.stopPropagation()">Oborot</a><form method="post" action="/update_shop/{{s.id}}/active" class="d-inline"><input type="hidden" name="csrf" value="{{xa_inline_csrf}}"><button class="btn btn-sm btn-outline-secondary" name="active" value="{{0 if s.xa_active_flag else 1}}">{{'Nofaol qilish' if s.xa_active_flag else 'Faollashtirish'}}</button></form>
                                                    
                                                </td>
                                            </tr>
                                            {% endfor %}
                                        </tbody>
                                    </table>
                                </div>
                            </div>
                        </div>
                    </div>
                </div>
                <div class="tab-pane fade" id="tab-agents">{% if xa_category_panel %}<details class="card p-3 mb-3"><summary>Agentlarga kategoriyalar biriktirish</summary>{% for a in xa_category_panel.agents %}<form method="post" action="/agent-categories" class="border rounded p-2 mb-2"><b>{{a.name}}</b><input type="hidden" name="csrf" value="{{xa_category_panel.csrf}}"><input type="hidden" name="aid" value="{{a.tg_id}}"><label class="d-block"><input type="checkbox" name="all" value="1" {% if a.all %}checked{% endif %}> Barcha kategoriyalar (belgilansa pastdagi tanlovlar hisobga olinmaydi)</label>{% for cat in xa_category_panel.cats %}<label class="d-block"><input type="checkbox" name="cats" value="{{cat}}" {% if cat in a.cats %}checked{% endif %}> {{cat}}</label>{% endfor %}<button class="btn btn-success btn-sm">Saqlash</button></form>{% endfor %}</details>{% endif %}{% if xa_registration %}<div class="card-glass p-3 mb-3"><h5>Telegram registratsiya so‘rovlari ({{xa_registration.rows|length}})</h5>{% for r,matches in xa_registration.rows %}<form method="post" action="/approve_agent_request" class="border rounded p-2 mb-2"><input type="hidden" name="csrf" value="{{xa_registration.csrf}}"><input type="hidden" name="uid" value="{{r.tg_id}}"><b>{{r.name}}</b> · {{r.phone}} · ID {{r.tg_id}}{% if matches %}<select name="agent" class="form-select">{% for a in matches %}<option value="{{a.tg_id}}">{{a.name}} — {{a.phone}}</option>{% endfor %}</select><button name="action" value="link" class="btn btn-success">Mavjud agentga biriktirish</button>{% else %}<button name="action" value="new" class="btn btn-primary">Yangi agent sifatida tasdiqlash</button>{% endif %}<button name="action" value="reject" class="btn btn-outline-danger">Rad etish</button></form>{% else %}<p>Yangi so‘rov yo‘q.</p>{% endfor %}</div>{% endif %}{% if xa_delivery_panel %}<details class="card p-3 mb-3"><summary>Ekspeditor APK hisoblari</summary>{% for u in xa_delivery_panel.rows %}<form method="post" action="/delivery/accounts" class="border p-2"><b>{{u.name}}</b><input type="hidden" name="csrf" value="{{xa_delivery_panel.csrf}}"><input type="hidden" name="uid" value="{{u.tg_id}}"><input name="login" value="{{u.login or ''}}" placeholder="Login" required><input name="password" type="password" minlength="10" placeholder="Yangi parol (ixtiyoriy)"><div>Hududlar: <label><input type="checkbox" name="areas" value="*" {% if '*' in (u.territory or '').split(',') %}checked{% endif %}> Barcha hududlar</label>{% for area in xa_delivery_panel.areas %}<label class="ms-2"><input type="checkbox" name="areas" value="{{area}}" {% if area in (u.territory or '').split(',') %}checked{% endif %}> {{area}}</label>{% endfor %}</div><button class="btn btn-success">Saqlash</button><button name="action" value="delete" formnovalidate class="btn btn-outline-danger">Bloklash</button></form>{% endfor %}<h5>Buyurtmalarni biriktirish</h5>{% for o in xa_delivery_panel.orders %}<form method="post" action="/delivery/assign" class="border p-2"><input type="hidden" name="csrf" value="{{xa_delivery_panel.csrf}}"><input type="hidden" name="oid" value="{{o.id}}">#{{o.id}} {{o.shop_name}} {{o.failure or ''}} <select name="uid" required>{% for u in xa_delivery_panel.rows %}<option value="{{u.tg_id}}" {% if u.tg_id==o.staff_id %}selected{% endif %}>{{u.name}}</option>{% endfor %}</select><button>Biriktirish</button></form>{% endfor %}</details>{% endif %}
{% if xa_kpi_panel %}
<details class="card-glass p-3 mb-3" open><summary class="fw-bold">🏆 Agentlar KPI va oylik reja</summary>
<form method="get" action="/workspace#tab-agents" class="d-flex gap-2 my-3"><input class="form-control" type="month" name="kpi_month" value="{{xa_kpi_panel.month}}" required><button class="btn btn-success">Ko‘rish</button></form>
{% if xa_kpi_panel.error %}<div class="alert alert-warning">{{xa_kpi_panel.error}}</div>{% endif %}
{% if xa_kpi_panel.message %}<div class="alert alert-info">{{xa_kpi_panel.message}}</div>{% endif %}
<div class="row g-3">{% for k in xa_kpi_panel.rows %}<div class="col-12 col-lg-6"><div class="border rounded-3 p-3 h-100">
<strong>{{loop.index}}. {{k.name}}</strong><h3 class="text-success">{{k.score}}%</h3>
{% if k.duplicate %}<div class="alert alert-warning">Bir xil ismli agentlar mavjud. Bonus hisoblanmaydi; ko‘rsatkichlar umumiy bo‘lishi mumkin.</div>{% endif %}
{% for label in ['Yetkazilgan savdo (so‘m)','AKB — tashrif buyurilgan do‘konlar','Tashriflar'] %}{% set i=loop.index0 %}<div class="d-flex justify-content-between mt-2"><small>{{label}}</small><strong>{{k.pct[i]}}%</strong></div><div class="progress" style="height:8px"><div class="progress-bar bg-success" style="width:{{[k.pct[i],100]|min}}%"></div></div><small>{{'{:,.0f}'.format(k.actual[i])}} / {{'{:,.0f}'.format(k.targets[i])}}</small>{% endfor %}
<p class="mt-3">Bonus: {{'{:,.0f}'.format(k.earned)}} / {{'{:,.0f}'.format(k.bonus)}} so‘m</p>
<details><summary class="btn btn-outline-success w-100">Rejani belgilash</summary><form method="post" action="/agents/kpi/save" class="mt-2"><input type="hidden" name="csrf" value="{{xa_kpi_panel.csrf}}"><input type="hidden" name="agent_id" value="{{k.id}}"><input type="hidden" name="month" value="{{xa_kpi_panel.month}}">
{% for field,label in [('sales_target','Savdo rejasi'),('akb_target','AKB rejasi'),('visit_target','Tashrif rejasi'),('bonus','Bonus summasi')] %}<label class="form-label">{{label}}</label><input class="form-control mb-2" type="number" min="0" step="1" required name="{{field}}" value="{{(k.targets[loop.index0] if loop.index0<3 else k.bonus)|int}}">{% endfor %}<button class="btn btn-success w-100">Saqlash</button></form></details></div></div>{% else %}<p>Agentlar mavjud emas.</p>{% endfor %}</div></details>
{% endif %}
<form action="/excel-center/agents" method="post" enctype="multipart/form-data" class="xa-inline-import d-flex flex-wrap gap-2 align-items-center mb-2"><input type="hidden" name="csrf" value="{{ xa_inline_csrf }}"><input type="hidden" name="apply" value="1"><input type="hidden" name="correction_reason" value="Excel import"><input type="file" name="file" accept=".xlsx" required class="form-control form-control-sm" style="max-width:280px"><button class="btn btn-sm btn-success">Agent import</button><a class="btn btn-sm btn-outline-secondary" href="/excel-center/agents?download=template">Excel namuna</a><a class="btn btn-sm btn-outline-secondary" href="/excel-center/agents?download=export">Eksport</a><span class="xa-result small" role="status"></span></form>
{% if xa_pay_panel %}
<details class="card-glass p-3 mb-3" open>
<summary class="fw-bold">💰 Agentlar oyligi va mukofotlari</summary>
<form method="get" action="/workspace#tab-agents" class="d-flex gap-2 my-3">
<input class="form-control" type="month" name="kpi_month" value="{{xa_pay_panel.month}}" required><button class="btn btn-success">Oyni ko‘rish</button></form>
{% if xa_pay_panel.message %}<div class="alert alert-info">{{xa_pay_panel.message}}</div>{% endif %}
<small>Foiz oyligi va avans tanlangan oy bo‘yicha. Doimiy qo‘shimcha oylik tanlangan oydan keyingi oylarga ham amal qiladi (0 yozib to‘xtatiladi). KPI uchun yuqoridagi rejalardan foydalaniladi; barcha reja bonusi va alohida reja bonuslari ikkalasi ham belgilansa qo‘shiladi. Bu hisob-kitob kassa chiqimini avtomatik yaratmaydi.</small>
{% for p in xa_pay_panel.rows %}
<details class="border rounded-3 p-3 mt-3" open>
<summary class="fw-bold">{{p.name}} — {{xa_pay_panel.month}}</summary>
{% if p.duplicate %}<div class="alert alert-warning">Bir xil ismli agentlar bor. Savdo foizi, avans va KPI hisobini ajratib bo‘lmaydi. Ismlarni farqlang; yakuniy qoldiq hisoblanmadi.</div>{% endif %}
<div class="table-responsive"><table class="table table-sm mt-3">
<tr><td>Foiz oyligi</td><td>{{'{:,.0f}'.format(p.commission)}}</td></tr>
<tr><td>Doimiy qo‘shimcha oylik</td><td>{{'{:,.0f}'.format(p.fixed)}}</td></tr>
<tr><td>Barcha KPI rejalari bonusi</td><td>{{'{:,.0f}'.format(p.combined_kpi)}}</td></tr>
<tr><td>Savdo rejasi / AKB / tashrif bonuslari</td><td>{{'{:,.0f}'.format(p.goal_earned|sum)}}</td></tr>
<tr><td>Bir martalik mukofotlar</td><td>{{'{:,.0f}'.format(p.manual_bonus)}}</td></tr>
<tr><td>Olingan avanslar</td><td>{{'{:,.0f}'.format(p.advances)}}</td></tr>
<tr class="fw-bold text-success"><td>To‘lanadigan oylik qoldig‘i</td><td>{% if p.balance is not none %}{{'{:,.0f}'.format(p.balance)}} so‘m{% else %}—{% endif %}</td></tr>
</table></div>
<div class="row g-3">
<div class="col-md-4">
<form method="post" action="/agents/pay/save" class="border rounded p-2">
<input type="hidden" name="csrf" value="{{xa_pay_panel.csrf}}"><input type="hidden" name="agent_id" value="{{p.agent_id}}"><input type="hidden" name="month" value="{{xa_pay_panel.month}}"><input type="hidden" name="action" value="fixed">
<label class="fw-bold">Doimiy qo‘shimcha oylik</label>
<input class="form-control my-2" type="number" name="amount" min="0" max="1000000000000" step="1" value="{{p.fixed}}" required>
<small>Amaldagi boshlanish oyi: {{p.fixed_since or 'Belgilanmagan'}}</small><button class="btn btn-success w-100 mt-2">Saqlash</button></form></div>
<div class="col-md-4">
<form method="post" action="/agents/pay/save" class="border rounded p-2">
<input type="hidden" name="csrf" value="{{xa_pay_panel.csrf}}"><input type="hidden" name="agent_id" value="{{p.agent_id}}"><input type="hidden" name="month" value="{{xa_pay_panel.month}}"><input type="hidden" name="action" value="goals">
<label class="fw-bold">Alohida KPI mukofotlari</label>
{% for key,label in [('sales','Savdo rejasi'),('akb','AKB rejasi'),('visits','Tashrif rejasi')] %}<label class="form-label mt-1">{{label}}</label><input class="form-control" type="number" min="0" max="1000000000000" step="1" name="{{key}}" value="{{p.goal_amounts[loop.index0]}}" required>{% endfor %}
<button class="btn btn-success w-100 mt-2">Saqlash</button></form></div>
<div class="col-md-4">
<form method="post" action="/agents/pay/save" class="border rounded p-2">
<input type="hidden" name="csrf" value="{{xa_pay_panel.csrf}}"><input type="hidden" name="agent_id" value="{{p.agent_id}}"><input type="hidden" name="month" value="{{xa_pay_panel.month}}"><input type="hidden" name="action" value="award"><input type="hidden" name="request_id" value="{{p.request_id}}">
<label class="fw-bold">Bir martalik mukofot</label><input class="form-control my-2" type="date" name="award_date" value="{{xa_pay_panel.month}}-01" required><input type="number" class="form-control my-2" name="amount" min="1" max="1000000000000" step="1" placeholder="Summa (so‘m)" required><input class="form-control my-2" name="reason" maxlength="250" placeholder="Mukofot sababi" required><button class="btn btn-success w-100">Mukofot qo‘shish</button></form></div>
</div>
{% if p.bonus_items %}<h6 class="mt-3">Mukofotlar tarixi</h6>{% for award in p.bonus_items %}<div class="border-bottom py-2">{{award.award_date}} · {{'{:,.0f}'.format(award.amount)}} so‘m · {{award.reason}} {% if award.voided %}<span class="badge bg-secondary">Bekor qilingan</span>{% else %}<form method="post" action="/agents/pay/save" class="d-inline"><input type="hidden" name="csrf" value="{{xa_pay_panel.csrf}}"><input type="hidden" name="agent_id" value="{{p.agent_id}}"><input type="hidden" name="month" value="{{xa_pay_panel.month}}"><input type="hidden" name="action" value="void"><input type="hidden" name="award_id" value="{{award.id}}"><button class="btn btn-sm btn-outline-danger" onclick="return confirm('Mukofot bekor qilinsinmi?')">Bekor qilish</button></form>{% endif %}</div>{% endfor %}{% endif %}
</details>
{% else %}<p>Agentlar mavjud emas.</p>{% endfor %}
</details>
{% endif %}

                    {% if apk_panel %}
                    <div class="card-glass p-4 mb-3">
                      <h5 class="fw-bold">📱 APK agent hisoblari</h5>
                      <p>Korxona kodi: <strong>{{ apk_panel.tid }}</strong></p>
                      <a class="btn btn-outline-primary mb-3" href="/xa-sales/apk-versions" target="_blank" rel="noopener">APK versiyalari (tizim egasi)</a>
                      {% if apk_panel.message %}<div class="alert alert-info">{{ apk_panel.message }}</div>{% endif %}
                      <div class="table-responsive"><table class="table align-middle"><thead><tr><th>Agent</th><th>APK login</th><th>Holat</th><th>Amallar</th></tr></thead><tbody>
                      {% for a in apk_panel.agents %}<tr><td>{{ a.name }}</td><td colspan="3">
                        <form method="post" action="/apk/accounts" class="row g-2 align-items-center">
                          <input type="hidden" name="csrf" value="{{ apk_panel.csrf }}"><input type="hidden" name="agent" value="{{ a.tg_id }}">
                          <div class="col-md-3"><input class="form-control" name="login" id="apk-login-{{ a.tg_id }}" value="{{ a.login or '' }}" placeholder="Login" maxlength="100"></div>
                          <div class="col-md-2">{% if a.login %}<span class="badge bg-success">Faol</span>{% else %}<span class="badge bg-secondary">Faol emas</span>{% endif %}</div>
                          <div class="col-md-3"><input class="form-control" name="password" type="password" minlength="8" maxlength="256" placeholder="Yangi parol (kamida 8 belgi)" autocomplete="new-password"></div>
                          <div class="col-md-4"><button class="btn btn-primary btn-sm" name="action" value="save">Saqlash / parol yangilash</button> {% if a.login %}<button class="btn btn-outline-danger btn-sm" name="action" value="block" formnovalidate onclick="return confirm('APK hisobi bloklansinmi?')">Bloklash</button>{% endif %}</div>
                        </form></td></tr>{% else %}<tr><td colspan="4">Avval agent qo‘shing.</td></tr>{% endfor %}
                      </tbody></table></div><small>Parol kamida 8 belgi. Bloklangan hisobni yangi login va parol bilan qayta faollashtirish mumkin. Bloklash Telegram hisobiga ta’sir qilmaydi.</small>
                    </div>
                    {% endif %}

                    <div class="card-glass p-3 mb-3"><div class="d-flex justify-content-between flex-wrap gap-2"><h6 class="fw-bold mb-0">📈 Agentlar reytingi — bugungi savdo</h6><a href="/business_plus?section=agents">Batafsil agent moduli</a></div><div class="table-responsive mt-2"><table class="table table-sm table-custom"><thead><tr><th>#</th><th>Agent</th><th>Bugungi savdo</th></tr></thead><tbody>{% for a in today_agent_rank_rows %}<tr><td>{{loop.index}}</td><td>{{a.agent}}</td><td>{{"{:,.0f}".format(a.revenue)}} so‘m</td></tr>{% else %}<tr><td colspan="3">Bugun savdo yo‘q</td></tr>{% endfor %}</tbody></table></div></div>
                    <div class="card-glass p-3 mb-3"><h6 class="fw-bold">📍 Agent tashrifini GPS orqali qayd etish</h6><form method="post" action="/business_plus/gps_visit" class="row g-2" id="agentGpsForm"><div class="col-md-5"><select name="shop_id" class="form-select" required><option value="">Do‘kon tanlang</option>{% for sh in shops %}<option value="{{sh.id}}">{{sh.name}}</option>{% endfor %}</select></div><div class="col-md-2"><input class="form-control" type="number" name="interval_days" value="7" min="1" max="60" title="Keyingi tashrif oralig‘i"></div><input type="hidden" name="latitude" id="agentGpsLat"><input type="hidden" name="longitude" id="agentGpsLon"><div class="col-md-3"><button type="button" class="btn btn-outline-primary w-100" onclick="if(navigator.geolocation){navigator.geolocation.getCurrentPosition(p=>{document.getElementById('agentGpsLat').value=p.coords.latitude;document.getElementById('agentGpsLon').value=p.coords.longitude;document.getElementById('agentGpsStatus').innerText='GPS olindi';},e=>document.getElementById('agentGpsStatus').innerText=e.message,{enableHighAccuracy:true,timeout:15000});}else{document.getElementById('agentGpsStatus').innerText='GPS qo‘llanmaydi';}">📍 GPS olish</button></div><div class="col-md-2"><button class="btn btn-success w-100">Saqlash</button></div><small id="agentGpsStatus" class="text-muted">GPS faqat tugma bosilganda olinadi.</small></form></div>
                    <div class="row g-4">
                        <div class="col-md-4">
                            <div class="card-glass p-4">
                                <h5 class="fw-bold mb-3"><i class="bi bi-person-plus-fill me-2 text-primary"></i>Yangi Xodim Qo'shish</h5>
                                {% for category, message in get_flashed_messages(with_categories=true) %}<div class="alert alert-{{category}}">{{message}}</div>{% endfor %}
                                <form action="{{url_for('add_agent_web')}}" method="POST">
                                    <div class="mb-3"><label class="form-label small fw-bold">F.I.O (Ismi):</label><input type="text" name="name" class="form-control" required></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Telefon Raqam:</label><input type="text" name="phone" class="form-control"></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Telegram ID:</label><input type="number" name="tg_id" class="form-control" placeholder="Ixtiyoriy — faqat Telegram kabineti uchun"></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Biriktirilgan Territoriya (Hudud):</label><input type="text" name="territory" class="form-control" placeholder="Masalan: Chilonzor-1"></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Oylik bazaviy foizi (%):</label><input type="number" step="any" name="salary_percent" class="form-control" value="5"></div>
                                    <div class="mb-3">
                                        <label class="form-label small fw-bold">Rolini tanlang:</label>
                                        <select name="role" class="form-select">
                                            <option value="agent">Agent</option>
                                            <option value="sex">Sex xodimi</option>
                                            <option value="zavsklad">Zavsklad</option>
                                            <option value="ekspeditor">Ekspeditor</option>
                                            <option value="agent,sex">Agent va Sex xodimi</option>
                                        </select>
                                    </div>
                                    <button type="submit" class="btn btn-primary w-100">Foydalanuvchini Saqlash</button>
                                </form>
                            </div>
                        </div>
                        <div class="col-md-8">
                            <div class="card-glass p-4">
                                <h5 class="fw-bold mb-3"><i class="bi bi-people-fill me-2 text-primary"></i>Xodimlar Nazorati va Oyliklar</h5>
                                <div class="table-responsive">
                                    <table class="table table-custom table-hover align-middle">
                                        <thead><tr><th>F.I.O</th><th>Roli / Territoriya</th><th>Olingan Avans</th><th>Barcha davr oylik balansi (+ / -)</th><th>Amallar</th></tr></thead>
                                        <tbody>
                                            {% for a in agents_salary_data %}
                                            <tr>
                                                <td><b>{{ a['name'] }}</b><br><small class="text-muted">{{ a['phone'] }}</small></td>
                                                <td><span class="badge bg-dark">{{ a['role'] }}</span><br><small class="text-primary">{{ a['territory'] or 'Barchasi' }}</small></td>
                                                <td><b class="text-danger">{{ "{:,.0f}".format(a['advance_sum']) }} so'm</b></td>
                                                <td>
                                                    <b class="text-success">{{ "{:,.0f}".format(a['calculated_salary']) }} so'm</b><br>
                                                    <small class="text-muted">Oylik qoldig‘i (+/-): <b>{{ "{:,.0f}".format(a['final_salary']) }} so'm</b></small>
                                                </td>
                                                <td>
                                                    <button type="button" class="btn btn-sm btn-outline-primary py-0 px-2 me-1" onclick='openEditAgentModal({{ a["tg_id"]|string|tojson }}, {{ a["name"]|tojson }}, {{ a["phone"]|tojson }}, {{ a["role"]|tojson }}, {{ a["territory"]|tojson }}, {{ a["salary_percent"]|tojson }}, {{ a["can_add_shop"]|default(0)|int }})'><i class="bi bi-pencil"></i> Tahrir</button>
                                                    <form action="/delete_agent/{{ a['tg_id'] }}" method="POST" class="d-inline" onsubmit="return confirm('O\'chirmoqchimisiz?');">
                                                        <button type="submit" class="btn btn-sm btn-outline-danger py-0 px-2"><i class="bi bi-trash"></i></button>
                                                    </form>
                                                </td>
                                            </tr>
                                            {% endfor %}
                                        </tbody>
                                    </table>
                                </div>
                            </div>
                        </div>
                    </div>
                    <div class="card-glass p-4 mt-4">
                        <h5 class="fw-bold mb-3">🏭 Sex xodimlari — davomat, kunlik va oylik</h5>
                        <form action="/attendance" method="POST" class="mb-3">
                            <div class="row g-2 align-items-end mb-2">
                                <div class="col-md-3"><label class="form-label">Davomat sanasi</label><input type="date" name="work_date" class="form-control" value="{{ today_iso }}" required></div>
                                <div class="col-md-5"><label class="form-label">Umumiy izoh (ixtiyoriy)</label><input name="note" class="form-control" placeholder="Masalan: kunduzgi smena"></div>
                                <div class="col-md-4 text-md-end"><small class="text-muted">Belgilangani — Keldi, belgilanmagani — Kelmadi</small></div>
                            </div>
                            <div class="table-responsive">
                                <table class="table table-sm table-bordered align-middle mb-2">
                                    <thead><tr><th style="width:55px">Keldi</th><th>Xodim</th><th style="width:190px">Kunlik haq (so‘m)</th></tr></thead>
                                    <tbody>
                                    {% for w in sex_workers %}
                                    <tr>
                                        <td class="text-center"><input class="form-check-input" type="checkbox" name="present_workers" value="{{ w['name'] }}" {% if attendance_status_map.get(w['name']) == 'Keldi' %}checked{% endif %}></td>
                                        <td><input type="hidden" name="worker_names" value="{{ w['name'] }}"><b>{{ w['name'] }}</b></td>
                                        <td><input type="number" name="daily_pay_{{ loop.index0 }}" class="form-control form-control-sm" min="0" step="any" placeholder="Ixtiyoriy"></td>
                                    </tr>
                                    {% else %}
                                    <tr><td colspan="3" class="text-center text-muted">Xodimlar ro‘yxati bo‘sh. Avval Agentlar bo‘limida xodim qo‘shing va rolini “Sex xodimi” qiling.</td></tr>
                                    {% endfor %}
                                    </tbody>
                                </table>
                            </div>
                            <button class="btn btn-primary" {% if not sex_workers %}disabled{% endif %}>Barcha xodimlar davomatini saqlash</button>
                        </form>
                        <form action="/staff_payment" method="POST" class="row g-2 mb-3">
                            <div class="col-md-3"><select name="worker_name" class="form-select" required><option value="">Xodim</option>{% for w in sex_workers %}<option>{{ w['name'] }}</option>{% endfor %}</select></div>
                            <div class="col-md-2"><select name="payment_type" class="form-select"><option>Oylik</option><option>Avans</option><option>Kunlik</option></select></div>
                            <div class="col-md-2"><input type="number" name="amount" class="form-control" placeholder="Summa" min="1" required></div>
                            <div class="col-md-2"><input type="date" name="payment_date" class="form-control" value="{{ today_iso }}"></div>
                            <div class="col-md-2"><input name="note" class="form-control" placeholder="Sababi"></div>
                            <div class="col-md-1"><button class="btn btn-success">To‘lash</button></div>
                        </form>
                        <div class="row g-3"><div class="col-md-6"><h6>Davomat tarixi</h6><div class="table-responsive"><table class="table table-sm"><tr><th>Sana</th><th>Xodim</th><th>Holat</th><th>Kunlik</th></tr>{% for a in staff_attendance_list %}<tr><td>{{ a['work_date'] }}</td><td>{{ a['worker_name'] }}</td><td>{{ a['status'] }}</td><td>{{ "{:,.0f}".format(a['daily_pay'] or 0) }}</td></tr>{% else %}<tr><td colspan="4">Davomat yo‘q</td></tr>{% endfor %}</table></div></div>
                        <div class="col-md-6"><h6>Sex xodimlariga to‘lovlar</h6><div class="table-responsive"><table class="table table-sm"><tr><th>Sana</th><th>Xodim</th><th>Turi</th><th>Summa</th><th>Izoh</th></tr>{% for p in staff_payment_list %}<tr><td>{{ p['payment_date'] }}</td><td>{{ p['worker_name'] }}</td><td>{{ p['payment_type'] }}</td><td>{{ "{:,.0f}".format(p['amount']) }}</td><td>{{ p['note'] }}</td></tr>{% else %}<tr><td colspan="5">To‘lov yo‘q</td></tr>{% endfor %}</table></div></div></div>
                    </div>
                </div>
                <div class="tab-pane fade" id="tab-kassa">
                    <div class="alert alert-info py-2"><a href="/business_plus?section=finance" class="fw-bold">💰 Kredit limitlari, xarajatlar va moliyaviy nazorat</a></div>
                    <div class="row g-4 mb-4">
                        <div class="col-md-4">
                            <div class="card-glass p-4 border-start border-success border-4">
                                <h5 class="fw-bold text-success mb-3">Kirim qilish</h5>
                                <form action="/add_income" method="POST">
                                    <div class="mb-3"><label class="form-label small fw-bold">Manba:</label><input type="text" name="source" class="form-control" required></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Summa:</label><input type="number" name="amount" class="form-control" required></div>
                                    <button type="submit" class="btn btn-success w-100">Kirim</button>
                                </form>
                            </div>
                        </div>
                        <div class="col-md-4">
                            <div class="card-glass p-4 border-start border-danger border-4">
                                <h5 class="fw-bold text-danger mb-3">Chiqim (Rasxod)</h5>
                                <form action="/add_expense" method="POST">
                                    <div class="mb-3"><label class="form-label small fw-bold">Sabab:</label><input type="text" name="reason" class="form-control" required></div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Summa:</label><input type="number" name="amount" class="form-control" required></div>
                                    <button type="submit" class="btn btn-danger w-100">Chiqim</button>
                                </form>
                            </div>
                        </div>
                        <div class="col-md-4">
                            <div class="card-glass p-4 border-start border-warning border-4">
                                <h5 class="fw-bold text-warning mb-3">Xodimga Avans Berish</h5>
                                <form action="/add_advance" method="POST">
                                    <div class="mb-3">
                                        <label class="form-label small fw-bold">Xodim ismi:</label>
                                        <select name="worker_name" class="form-select" required>
                                            <option value="">-- Xodimni tanlang --</option>
                                            {% for u in users %}{% if u['role'] != 'admin' %}<option value="{{ u['name'] }}">{{ u['name'] }}</option>{% endif %}{% endfor %}
                                        </select>
                                    </div>
                                    <div class="mb-3"><label class="form-label small fw-bold">Avans Summasi:</label><input type="number" name="amount" class="form-control" required></div><div class="mb-3"><label class="form-label small fw-bold">Avans sababi:</label><input type="text" name="reason" class="form-control" placeholder="Masalan: oilaviy ehtiyoj, yo‘l haqi..."></div>
                                    <button type="submit" class="btn btn-warning w-100 text-dark fw-bold">Avans yozish</button>
                                </form>
                            </div>
                        </div>
                    </div>
                    <div class="card-glass p-4">
                        <h5 class="fw-bold mb-3"><i class="bi bi-clock-history me-2 text-primary"></i>Kassa Tarixi (Kirim / Chiqim / Avanslar)</h5><div class="row g-2 mb-3"><div class="col-md-4"><div class="p-3 bg-success bg-opacity-10 rounded"><small>Jami kirim</small><h5 class="text-success mb-0">{{ "{:,.0f}".format(total_income) }} so‘m</h5></div></div><div class="col-md-4"><div class="p-3 bg-danger bg-opacity-10 rounded"><small>Jami chiqim</small><h5 class="text-danger mb-0">{{ "{:,.0f}".format(total_expense) }} so‘m</h5></div></div><div class="col-md-4"><div class="p-3 bg-warning bg-opacity-10 rounded"><small>Jami avans</small><h5 class="text-warning mb-0">{{ "{:,.0f}".format(adv_sum) }} so‘m</h5></div></div></div>
                        <div class="border rounded p-3 mb-3" id="v6CashTools">
<div class="d-flex flex-wrap gap-2"><input id="v6CashSearch" class="form-control w-auto" placeholder="Benzin, izoh..." oninput="v6CashFilter()"><input id="v6CashFrom" type="date" onchange="v6CashFilter()"><input id="v6CashTo" type="date" onchange="v6CashFilter()"><select id="v6CashKind" onchange="v6CashFilter()"><option value="">Hammasi</option><option value="in">Kirim</option><option value="out">Chiqim</option><option value="advance">Avans</option></select><button type="button" class="btn btn-outline-primary" onclick="v6CashSelect(true)">Ko‘ringanlarni belgilash</button><button type="button" class="btn btn-outline-secondary" onclick="v6CashSelect(false)">Tozalash</button><button type="button" class="btn btn-primary" onclick="v6CashTotal()">∑ ITOGO</button></div><div id="v6CashResult" class="fw-bold mt-2" aria-live="polite"></div></div>
<script>
function v6CashBoxes(){return [...document.querySelectorAll('.v6-cash')];}
function v6CashFilter(){const q=document.getElementById('v6CashSearch').value.toLowerCase(),f=document.getElementById('v6CashFrom').value,t=document.getElementById('v6CashTo').value,k=document.getElementById('v6CashKind').value;v6CashBoxes().forEach(c=>{let d=c.dataset.date.slice(0,10),r=c.closest('tr');let ok=(!q||c.dataset.label.toLowerCase().includes(q))&&(!f||d>=f)&&(!t||d<=t)&&(!k||c.dataset.kind===k);r.hidden=!ok;if(!ok)c.checked=false;});v6CashTotal();}
function v6CashSelect(v){v6CashBoxes().forEach(c=>{c.checked=v&&!c.closest('tr').hidden;});v6CashTotal();}
function v6CashTotal(){let a=0,b=0,c=0,n=0;v6CashBoxes().filter(x=>x.checked).forEach(x=>{n++;let v=Number(x.dataset.amount)||0;if(x.dataset.kind==='in')a+=v;else if(x.dataset.kind==='out')b+=v;else c+=v;});let fmt=x=>x.toLocaleString('ru-RU')+' so‘m';document.getElementById('v6CashResult').textContent=`${n} ta | Kirim: ${fmt(a)} | Chiqim: ${fmt(b)} | Avans: ${fmt(c)} | Farq (avans bilan): ${fmt(a-b-c)}`;}
</script>
<div class="row">
                            <div class="col-md-6">
                                <h6 class="fw-bold text-success">📥 Kirimlar Tarixi:</h6>
                                <div class="table-responsive" style="max-height: 250px;">
                                    <table class="table table-sm table-bordered">
                                        <thead><tr><th>Sana</th><th>Manba</th><th>Summa</th></tr></thead>
                                        <tbody>
                                            {% for i in incomes_list %}
                                            <tr><td><input type="checkbox" class="v6-cash" aria-label="Belgilash" onchange="v6CashTotal()" data-kind="in" data-amount="{{ i['amount'] }}" data-date="{{ i['date'] }}" data-label="{{ i['source'] }}"> <small>{{ i['date'] }}</small></td><td><form action="/edit_income/{{ i['id'] }}" method="POST" class="d-flex gap-1"><input name="source" value="{{ i['source'] }}" class="form-control form-control-sm" style="min-width:100px"><input name="amount" type="number" step="any" value="{{ i['amount'] }}" class="form-control form-control-sm" style="width:110px"><button class="btn btn-sm btn-outline-primary">Saqlash</button></form><form action="/delete_income/{{ i['id'] }}" method="POST" onsubmit="return confirm('Kirim yozuvi o‘chirilsinmi?')"><button class="btn btn-sm btn-outline-danger mt-1">O‘chirish</button></form></td><td class="text-success fw-bold">{{ "{:,.0f}".format(i['amount']) }}</td></tr>
                                            {% endfor %}
                                        </tbody>
                                    </table>
                                </div>
                            </div>
                            <div class="col-md-6">
                                <h6 class="fw-bold text-danger">📤 Chiqim va Avanslar Tarixi:</h6>
                                <div class="table-responsive" style="max-height: 250px;">
                                    <table class="table table-sm table-bordered">
                                        <thead><tr><th>Sana</th><th>Sabab / Xodim</th><th>Summa</th></tr></thead>
                                        <tbody>
                                            {% for e in expenses_list %}
                                            <tr><td><input type="checkbox" class="v6-cash" aria-label="Belgilash" onchange="v6CashTotal()" data-kind="out" data-amount="{{ e['amount'] }}" data-date="{{ e['date'] }}" data-label="{{ e['reason'] }}"> <small>{{ e['date'] }}</small></td><td><form action="/edit_expense/{{ e['id'] }}" method="POST" class="d-flex gap-1"><input name="reason" value="{{ e['reason'] }}" class="form-control form-control-sm" style="min-width:100px"><input name="amount" type="number" step="any" value="{{ e['amount'] }}" class="form-control form-control-sm" style="width:110px"><button class="btn btn-sm btn-outline-primary">Saqlash</button></form><form action="/delete_expense/{{ e['id'] }}" method="POST" onsubmit="return confirm('Chiqim yozuvi o‘chirilsinmi?')"><button class="btn btn-sm btn-outline-danger mt-1">O‘chirish</button></form></td><td class="text-danger fw-bold">{{ "{:,.0f}".format(e['amount']) }}</td></tr>
                                            {% endfor %}
                                            {% for a in advances_list %}
                                            <tr><td><input type="checkbox" class="v6-cash" aria-label="Belgilash" onchange="v6CashTotal()" data-kind="advance" data-amount="{{ a['amount'] }}" data-date="{{ a['date'] }}" data-label="{{ a['worker_name'] }}"> <small>{{ a['date'] }}</small></td><td>[Avans] {{ a['worker_name'] }} — {{ a['reason'] or 'Sabab ko‘rsatilmagan' }}</td><td class="text-warning fw-bold">{{ "{:,.0f}".format(a['amount']) }}</td></tr>
                                            {% endfor %}
                                        </tbody>
                                    </table>
                                </div>
                            </div>
                        </div>
                    </div>
                </div>
                <div class="tab-pane fade" id="tab-catalog">{% if xa_product_links %}<details class="card p-3 mb-3"><summary>Mahsulotning ochiq havolalari (QR uchun)</summary>{% for p in xa_product_links %}<p>{{p.name}}: <a href="{{p.url}}">{{p.url}}</a></p>{% endfor %}</details>{% endif %}{% if xa_promo %}<div class="card p-3 mb-3"><details><summary class="fw-bold">Aksiyalar va chegirmalar</summary><p class="small text-muted">Web orqali yangi buyurtmalarga avtomatik chegirma. Bir mahsulot uchun bitta aksiya.</p><p>{{xa_promo.message}}</p>{% for p in xa_promo.rows %}<form method="post" action="/catalog/promo/save" class="border rounded p-2 mb-2"><strong>{{p.name}}</strong><input type="hidden" name="csrf" value="{{xa_promo.csrf}}"><input type="hidden" name="pid" value="{{p.id}}"><div class="row g-2"><div class="col-6 col-md-3"><label>Minimal miqdor</label><input class="form-control" type="number" name="qty" min="0.001" step="any" value="{{p.min_qty or 1}}" required></div><div class="col-6 col-md-3"><label>Chegirma %</label><input class="form-control" type="number" name="pct" min="0.01" max="100" step="any" value="{{p.percent or 5}}" required></div><div class="col-6 col-md-3"><label>Boshlanish</label><input class="form-control" type="date" name="start" value="{{p.start_day or ''}}" required></div><div class="col-6 col-md-3"><label>Tugash</label><input class="form-control" type="date" name="end" value="{{p.end_day or ''}}" required></div></div><button class="btn btn-success btn-sm mt-2">Saqlash</button>{% if p.percent %}<button name="action" value="delete" formnovalidate class="btn btn-outline-danger btn-sm mt-2">Bekor qilish</button>{% endif %}</form>{% endfor %}</details></div>{% endif %}
<form action="/excel-center/catalog_cards" method="post" enctype="multipart/form-data" class="xa-inline-import d-flex flex-wrap gap-2 align-items-center mb-2"><input type="hidden" name="csrf" value="{{ xa_inline_csrf }}"><input type="hidden" name="apply" value="1"><input type="hidden" name="correction_reason" value="Excel import"><input type="file" name="file" accept=".xlsx" required class="form-control form-control-sm" style="max-width:280px"><button class="btn btn-sm btn-success">Mahsulot import</button><a class="btn btn-sm btn-outline-secondary" href="/excel-center/catalog_cards?download=template">Excel namuna</a><a class="btn btn-sm btn-outline-secondary" href="/excel-center/catalog_cards?download=export">Eksport</a><span class="xa-result small" role="status"></span></form>
                    <div class="card-glass p-4 mb-4">
                        <h5 class="fw-bold mb-3">🖼 Agentlar uchun mahsulotlar katalogi</h5>
                        <p class="text-muted small">Bu yerga mahsulot rasmi, do‘konga ko‘rsatish uchun narxi va izohini joylashtiring. Faol katalog agent web kabineti va Telegram botida ko‘rinadi.</p>
                        <form action="/catalog_add" method="POST" enctype="multipart/form-data" class="row g-3">
    <div class="col-md-3"><label class="form-label">Mahsulot nomi</label><input class="form-control" name="name" required maxlength="120"></div>
    
    <!-- 📌 KATEGORIYA INPUTINI SHU YERGA QO'SHASIZ -->
    <div class="col-md-2">
        <label class="form-label">Kategoriya</label>
        <input type="text" name="category" class="form-control" list="catalogCategoryOptions" placeholder="Masalan: Yarim tayyor mahsulotlar" required>
        <datalist id="catalogCategoryOptions">{% for cc in catalog_categories %}<option value="{{ cc['name'] }}">{% endfor %}</datalist>
    </div>

    <div class="col-md-1"><label class="form-label">Tartib №</label><input class="form-control" type="number" name="sort_order" min="0" value="0"></div>
    <div class="col-md-3"><label class="form-label">Ombor mahsulotiga bog‘lash</label><select class="form-select" name="product_id"><option value="">Bog‘lanmagan</option>{% for p in products %}<option value="{{ p['id'] }}">{{ p['name'] }}</option>{% endfor %}</select></div>
    <div class="col-md-2"><label class="form-label">Narxi (so‘m)</label><input class="form-control" type="number" min="0" step="any" name="price" required></div>
    <div class="col-md-2"><label class="form-label">Og‘irligi</label><input class="form-control" name="weight" maxlength="40" placeholder="Masalan: 500 g"></div>
    <div class="col-md-3"><label class="form-label">Rasm (JPG/PNG/WEBP)</label><input class="form-control" type="file" name="image" accept=".jpg,.jpeg,.png,.webp" required></div>
    <div class="col-md-3"><label class="form-label">Izoh</label><input class="form-control" name="description" maxlength="500" placeholder="Og‘irligi, tarkibi va h.k."></div>
    <div class="col-md-1 d-flex align-items-end"><button class="btn btn-primary w-100" type="submit">Qo‘shish</button></div>
</form>
                    </div>
                    <div class="mb-3 p-3 rounded border bg-light">
                        <div class="fw-bold mb-2">📂 Kategoriyalar ketma-ketligi</div>
                        <div class="d-flex flex-wrap gap-2">{% for cc in catalog_categories %}
                          <div class="badge bg-secondary p-2">{{ cc['name'] }}
                            <form method="POST" action="/catalog_category_move" class="d-inline"><input type="hidden" name="category" value="{{ cc['name'] }}"><input type="hidden" name="direction" value="up"><button class="btn btn-sm btn-light py-0 px-1">↑</button></form>
                            <form method="POST" action="/catalog_category_move" class="d-inline"><input type="hidden" name="category" value="{{ cc['name'] }}"><input type="hidden" name="direction" value="down"><button class="btn btn-sm btn-light py-0 px-1">↓</button></form>
                          </div>{% endfor %}
                        </div>
                    </div>
                    <div class="d-flex flex-wrap gap-2 mb-3">
                        <a class="btn btn-outline-success btn-sm" href="/catalog" target="_blank">🌐 Ommaviy katalog havolasini ochish</a>
                        <form method="POST" action="/catalog_publish_group" class="m-0"><button class="btn btn-outline-primary btn-sm">📣 Katalog havolasini guruhga yuborish</button></form>
                    </div>
                    <div class="row g-3">
                    {% for c in catalog_items %}<div class="col-12 col-md-6 col-xl-4"><div class="card h-100 shadow-sm border-0">{% if c['image_filename'] %}<img src="/catalog-image/{{ c['image_filename'] }}" class="card-img-top" style="height:190px;object-fit:contain;background:#f4f6f8" alt="{{ c['name'] }}">{% endif %}<div class="card-body">
                    <form action="/catalog_update/{{ c['id'] }}" method="POST" enctype="multipart/form-data">
                      <div class="row g-2"><div class="col-8"><label class="form-label small">Mahsulot nomi</label><input class="form-control form-control-sm" name="name" value="{{ c['name'] }}" required></div><div class="col-4"><label class="form-label small">Tartib №</label><input class="form-control form-control-sm" type="number" min="0" name="sort_order" value="{{ c['sort_order'] or c['id'] }}"></div>
                      <div class="col-6"><label class="form-label small">Kategoriya</label><input class="form-control form-control-sm" name="category" list="catalogCategoryOptions" value="{{ c['category'] or 'Boshqa' }}" required></div><div class="col-6"><label class="form-label small">Narxi</label><input class="form-control form-control-sm" type="number" min="0" step="any" name="price" value="{{ c['price'] or 0 }}" required></div>
                      <div class="col-6"><label class="form-label small">Og‘irligi</label><input class="form-control form-control-sm" name="weight" value="{{ c['weight'] or '' }}"></div>
                      <div class="col-12"><label class="form-label small">Ombor mahsulotiga bog‘lash</label><select class="form-select form-select-sm" name="product_id"><option value="">Bog‘lanmagan</option>{% for p in products %}<option value="{{ p['id'] }}" {% if c['product_id']==p['id'] %}selected{% endif %}>{{ p['name'] }}</option>{% endfor %}</select></div>
                      <div class="col-6"><label class="form-label small">Yangi rasm (ixtiyoriy)</label><input class="form-control form-control-sm" type="file" name="image" accept=".jpg,.jpeg,.png,.webp"></div>
                      <div class="col-12"><label class="form-label small">Izoh</label><input class="form-control form-control-sm" name="description" value="{{ c['description'] or '' }}"></div>
                      </div><button class="btn btn-sm btn-primary w-100 mt-2">💾 O‘zgarishlarni saqlash</button>
                    </form>
                    <div class="d-flex gap-1 mt-2"><form action="/catalog_move/{{ c['id'] }}" method="POST" class="flex-fill"><input type="hidden" name="direction" value="up"><button class="btn btn-sm btn-outline-secondary w-100">⬆️ Yuqoriga</button></form><form action="/catalog_move/{{ c['id'] }}" method="POST" class="flex-fill"><input type="hidden" name="direction" value="down"><button class="btn btn-sm btn-outline-secondary w-100">⬇️ Pastga</button></form><form action="/catalog_delete/{{ c['id'] }}" method="POST" onsubmit="return confirm('Katalogdan o‘chirilsinmi?')"><button class="btn btn-sm btn-outline-danger">🗑</button></form></div>
                    </div></div></div>{% else %}<p class="text-muted">Katalog hali bo‘sh.</p>{% endfor %}
                    </div>
                </div>
                <div class="tab-pane fade" id="tab-reports">
                    <div class="alert alert-info py-2"><a href="/business_plus?section=finance" class="fw-bold">📊 Kengaytirilgan moliya, kunlik Telegram hisoboti va yordamchi</a></div>
                    <div class="card-glass p-4 mb-4">
                        <h5 class="fw-bold mb-3"><i class="bi bi-file-earmark-bar-graph me-2 text-primary"></i>Moliyaviy Hisobot (To'liq)</h5>
                        <div class="row g-3">
                            <div class="col-md-3 bg-light p-3 rounded"><small class="text-muted">Umumiy Savdo Tushumi</small><h4 class="fw-bold text-primary mb-0">{{ "{:,.0f}".format(total_revenue) }} so'm</h4></div>
                            <div class="col-md-3 bg-light p-3 rounded"><small class="text-muted">Sotilgan Tovarlar Tannarxi</small><h4 class="fw-bold text-secondary mb-0">{{ "{:,.0f}".format(total_cost) }} so'm</h4></div>
                            <div class="col-md-3 bg-light p-3 rounded"><small class="text-muted">Umumiy Rasxodlar (Chiqim)</small><h4 class="fw-bold text-danger mb-0">{{ "{:,.0f}".format(total_expense) }} so'm</h4></div>
                            <div class="col-md-3 bg-success bg-opacity-10 p-3 rounded border border-success"><small class="text-success fw-bold">Sof Foyda</small><h4 class="fw-bold text-success mb-0">{{ "{:,.0f}".format(net_profit) }} so'm</h4></div>
                        </div>
                    </div>
                    <div class="card-glass p-4 mb-4">
                        <h5 class="fw-bold mb-3"><i class="bi bi-box-seam me-2 text-primary"></i>Ombordagi Tovarlarning Umumiy Qiymati</h5>
                        <div class="row g-3 mb-3">
                            <div class="col-md-3"><div class="p-3 rounded bg-light h-100"><small class="text-muted">Kirim narxida (tannarx)</small><h4 class="fw-bold text-secondary mb-0">{{ "{:,.0f}".format(stock_cost_value) }} so'm</h4></div></div>
                            <div class="col-md-3"><div class="p-3 rounded bg-primary bg-opacity-10 h-100"><small class="text-primary">Sotish narxida (optom)</small><h4 class="fw-bold text-primary mb-0">{{ "{:,.0f}".format(stock_sale_value) }} so'm</h4></div></div>
                            <div class="col-md-3"><div class="p-3 rounded bg-info bg-opacity-10 h-100"><small class="text-info">Sotish narxida (chakana)</small><h4 class="fw-bold text-info mb-0">{{ "{:,.0f}".format(stock_retail_value) }} so'm</h4></div></div>
                            <div class="col-md-3"><div class="p-3 rounded bg-success bg-opacity-10 h-100"><small class="text-success">Taxminiy yalpi foyda (optom)</small><h4 class="fw-bold text-success mb-0">{{ "{:,.0f}".format(stock_sale_value - stock_cost_value) }} so'm</h4></div></div>
                        </div>
                        <p class="small text-muted mb-0">Qiymat amaldagi qoldiq × tannarx yoki optom narxi bo‘yicha hisoblanadi.</p>
                    </div>
                    <div class="card-glass p-4 mb-4">
                        <h5 class="fw-bold mb-3"><i class="bi bi-percent me-2 text-warning"></i>Har Bir Tovarning Ustama Foizi</h5>
                        <div class="table-responsive"><table class="table table-sm table-hover align-middle"><thead><tr><th>Mahsulot</th><th>Qoldiq</th><th>Tannarx</th><th>Optom</th><th>Chakana</th><th>Ustama optom</th><th>Ustama chakana</th></tr></thead><tbody>
                        {% for p in product_margin_rows %}<tr><td class="fw-bold">{{ p.name }}</td><td>{{ "{:,.2f}".format(p.stock) }}</td><td>{{ "{:,.0f}".format(p.cost) }}</td><td>{{ "{:,.0f}".format(p.optom) }}</td><td>{{ "{:,.0f}".format(p.chakana) }}</td><td><span class="badge {% if p.optom_percent < 0 %}bg-danger{% elif p.optom_percent < 10 %}bg-warning text-dark{% else %}bg-success{% endif %}">{{ "{:.1f}".format(p.optom_percent) }}%</span></td><td><span class="badge {% if p.chakana_percent < 0 %}bg-danger{% elif p.chakana_percent < 10 %}bg-warning text-dark{% else %}bg-success{% endif %}">{{ "{:.1f}".format(p.chakana_percent) }}%</span></td></tr>{% else %}<tr><td colspan="7">Mahsulotlar yo‘q.</td></tr>{% endfor %}
                        </tbody></table></div><small class="text-muted">Ustama = (sotish narxi − tannarx) ÷ tannarx × 100. Tannarx 0 bo‘lsa foiz 0% ko‘rsatiladi.</small>
                    </div>
                    <div class="card-glass p-4 mb-4">
                        <div class="d-flex justify-content-between align-items-center flex-wrap gap-2 mb-3"><h5 class="fw-bold mb-0"><i class="bi bi-calendar-check me-2 text-danger"></i>AKB / Do‘konlarga Tashrif Nazorati</h5><span class="badge bg-danger">Kechikkan: {{ overdue_visits_count }}</span></div>
                        <p class="small text-muted">Agent tashrifdan so‘ng Telegram web-kabinetida “Tashrif qildim” tugmasini bosadi. Admin ham shu jadvaldan tashrifni qayd qilishi mumkin.</p>
                        <div class="mb-2"><input id="visitSearch" class="form-control form-control-sm" placeholder="Do‘kon bo‘yicha tashrif qidirish..." oninput="filterVisitRows()"></div>
                        <div class="table-responsive"><table id="visitTable" class="table table-sm table-hover align-middle"><thead><tr><th>Do‘kon</th><th>Hudud</th><th>Reja kunlari</th><th>Oxirgi tashrif</th><th>Keyingi tashrif</th><th>Holat</th><th>Admin qaydi</th></tr></thead><tbody>
                        {% for v in visit_alerts %}<tr><td class="fw-bold">{{ v.name }}</td><td>{{ v.territory or v.region or '—' }}</td><td>{{ v.visit_days or '—' }}</td><td>{{ v.last_visit or 'Hali qayd yo‘q' }}</td><td>{{ v.next_visit_date or 'Belgilanmagan' }}</td><td>{% if v.visit_status == 'Kechikkan' %}<span class="badge bg-danger">Kechikkan</span>{% elif v.visit_status == 'Bugun' %}<span class="badge bg-warning text-dark">Bugun borish kerak</span>{% elif v.visit_status == 'Reja yo‘q' %}<span class="badge bg-secondary">Reja yo‘q</span>{% else %}<span class="badge bg-success">Rejada</span>{% endif %}</td><td><form method="POST" action="/admin_mark_visit" class="d-flex gap-1"><input type="hidden" name="shop_id" value="{{ v.id }}"><input type="number" name="interval_days" value="7" min="1" max="60" class="form-control form-control-sm" style="width:65px"><button class="btn btn-sm btn-success">Qayd</button></form></td></tr>{% else %}<tr><td colspan="7">Do‘konlar ro‘yxati bo‘sh.</td></tr>{% endfor %}
                        </tbody></table></div>
                    </div>
                </div>
            </div>
        </div>
    </div>
</div>

<!-- Modal oynalar -->
<div class="modal fade" id="editShopModal" tabindex="-1">
    <div class="modal-dialog">
        <div class="modal-content">
            <form id="editShopForm" method="POST">
                <div class="modal-header">
                    <h5 class="modal-title fw-bold"><i class="bi bi-pencil-square text-primary me-2"></i>Do'konni Tahrirlash</h5>
                    <button type="button" class="btn-close" data-bs-dismiss="modal"></button>
                </div>
                <div class="modal-body">
                    <div class="mb-3"><label class="form-label small fw-bold">Nomi:</label><input type="text" name="name" id="edit_shop_name" class="form-control" required></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Telefon:</label><input type="text" name="phone" id="edit_shop_phone" class="form-control" required></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Territoriya (Hudud):</label><input type="text" name="territory" id="edit_shop_territory" class="form-control"></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Hududi:</label><input type="text" name="region" id="edit_shop_region" class="form-control"></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Orienteri:</label><input type="text" name="landmark" id="edit_shop_landmark" class="form-control"></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Tashrif kunlari:</label><input type="text" name="visit_days" id="edit_shop_visit_days" class="form-control"></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Inventarlar:</label><input type="text" name="inventory" id="edit_shop_inventory" class="form-control"></div>
                </div>
                <div class="modal-footer"><button type="submit" class="btn btn-primary btn-sm">Saqlash</button></div>
            </form>
        </div>
    </div>
</div>

<div class="modal fade" id="editProductModal" tabindex="-1">
    <div class="modal-dialog">
        <div class="modal-content">
            <form id="editProductForm" method="POST">
                <div class="modal-header">
                    <h5 class="modal-title fw-bold"><i class="bi bi-pencil-square text-primary me-2"></i>Mahsulotni Tahrirlash</h5>
                    <button type="button" class="btn-close" data-bs-dismiss="modal"></button>
                </div>
                <div class="modal-body">
                    <div class="mb-3"><label class="form-label small fw-bold">Nomi:</label><input type="text" name="name" id="edit_prod_name" class="form-control" required></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Kategoriya:</label><input type="text" name="category" id="edit_prod_category" class="form-control" required></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Qoldiq:</label><input type="number" step="any" name="stock" id="edit_prod_stock" class="form-control" required></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Tan narx:</label><input type="number" step="any" name="cost_price" id="edit_prod_cost" class="form-control" required></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Optom narx:</label><input type="number" step="any" name="optom_price" id="edit_prod_optom" class="form-control" required></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Chakana narx:</label><input type="number" step="any" name="chakana_price" id="edit_prod_chakana" class="form-control" required></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Agent Foizi (%):</label><input type="number" step="any" name="agent_percent" id="edit_prod_percent" class="form-control" required></div>
                </div>
                <div class="modal-footer"><button type="submit" name="save_mode" value="prices" class="btn btn-success btn-sm" formnovalidate>Faqat narxlarni saqlash</button> <button type="submit" name="save_mode" value="all" class="btn btn-primary btn-sm">Barchasini saqlash</button></div>
            </form>
        </div>
    </div>
</div>

<div class="modal fade" id="editAgentModal" tabindex="-1">
    <div class="modal-dialog">
        <div class="modal-content">
            <form id="editAgentForm" method="POST">
                <div class="modal-header">
                    <h5 class="modal-title fw-bold"><i class="bi bi-pencil-square text-primary me-2"></i>Xodimni Tahrirlash</h5>
                    <button type="button" class="btn-close" data-bs-dismiss="modal"></button>
                </div>
                <div class="modal-body">
                    <div class="mb-3"><label class="form-label small fw-bold">F.I.O (Ismi):</label><input type="text" name="name" id="edit_agent_name" class="form-control" required></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Telefon Raqam:</label><input type="text" name="phone" id="edit_agent_phone" class="form-control"></div><div class="mb-3"><label class="form-label">Telegram ID (ixtiyoriy)</label><input name="telegram_id" id="edit_agent_tg" inputmode="numeric" pattern="[0-9]*" class="form-control"><small>Bo‘sh qoldirilsa bot ulanmaydi.</small></div>
<div class="form-check mb-3"><input class="form-check-input" type="checkbox" name="can_add_shop" id="edit_can_add_shop" value="1"><label for="edit_can_add_shop">Yangi do‘kon qo‘shish huquqi</label></div><div class="mb-3"><label>APK hisobi</label><select name="apk_action" id="edit_apk_action" class="form-select"><option value="keep">O‘zgarishsiz qoldirish</option><option value="save">Ulash / yangilash</option><option value="block">Bloklash</option></select><input name="apk_login" id="edit_apk_login" class="form-control mt-2" placeholder="APK login"><input name="apk_password" id="edit_apk_password" type="password" autocomplete="new-password" class="form-control mt-2" placeholder="Yangi parol (kamida 8 belgi)"><small>Eski login va parolni saqlash uchun parolni bo‘sh qoldiring.</small></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Territoriya (Hudud):</label><input type="text" name="territory" id="edit_agent_territory" class="form-control"></div>
                    <div class="mb-3"><label class="form-label small fw-bold">Bazaviy Oylik Foizi (%):</label><input type="number" step="any" name="salary_percent" id="edit_agent_salary_percent" class="form-control"></div>
                    <div class="mb-3">
                        <label class="form-label small fw-bold">Roli:</label>
                        <select name="role" id="edit_agent_role" class="form-select">
                            <option value="agent">Agent</option>
                            <option value="sex">Sex xodimi</option>
                            <option value="zavsklad">Zavsklad</option>
                            <option value="ekspeditor">Ekspeditor</option>
                            <option value="agent,sex">Agent va Sex xodimi</option>
                        </select>
                    </div>
                </div>
                <div class="modal-footer"><button type="submit" class="btn btn-primary btn-sm">Saqlash</button></div>
            </form>
        </div>
    </div>
</div>
<div class="modal fade" id="editOrderModal" tabindex="-1">
    <div class="modal-dialog modal-lg">
        <div class="modal-content">
            <form id="editOrderForm" method="POST">
                <div class="modal-header">
                    <h5 class="modal-title fw-bold"><i class="bi bi-pencil-square text-primary me-2"></i>Buyurtma ichini tahrirlash</h5>
                    <button type="button" class="btn-close" data-bs-dismiss="modal"></button>
                </div>
                <div class="modal-body">
                    <div class="row mb-3">
                        <div class="col-md-6">
                            <label class="form-label small fw-bold">Do'kon nomi:</label>
                            <input type="text" name="shop_name" id="edit_order_shop" class="form-control" required>
                        </div>
                        <div class="col-md-3">
                            <label class="form-label small fw-bold">Narx turi:</label>
                            <select name="price_type" id="edit_order_price_type" class="form-select">
                                <option value="optom">Optom</option>
                                <option value="chakana">Chakana</option>
                            </select>
                        </div>
                        <div class="col-md-3">
                            <label class="form-label small fw-bold">Skidka (so'm):</label>
                            <input type="number" step="any" name="discount" id="edit_order_discount" class="form-control" value="0">
                        </div>
                    </div>
                    <div class="mb-3">
                        <label class="form-label small fw-bold">Izoh:</label>
                        <input type="text" name="comment" id="edit_order_comment" class="form-control">
                    </div>
                    <hr>
                    <label class="form-label small fw-bold text-secondary mb-2">Mahsulotlar ro'yxati:</label>
                    <div id="edit-modal-items-container">
                        <!-- Dinamik qatorlar shu yerga tushadi -->
                    </div>
                    <button type="button" class="btn btn-sm btn-outline-secondary w-100 mt-2" onclick="addEditModalRow()">+ Yana mahsulot qo'shish</button>
                </div>
                <div class="modal-footer"><button type="submit" class="btn btn-primary btn-sm">O'zgarishlarni Saqlash</button></div>
            </form>
        </div>
    </div>
</div>

<script>
(function(){
  const link=document.getElementById('exportCurrentPage');
  if(!link)return;
  function updateExportHref(){
    const params=new URLSearchParams(window.location.search);
    let view='dashboard';
    if(window.location.pathname==='/business_plus') view='section:'+((params.get('section')||'finance'));
    else {
      const active=document.querySelector('.tab-pane.active');
      if(active && active.id) view=active.id.replace(/^tab-/,'');
      else if(window.location.hash) view=window.location.hash.replace(/^#tab-/,'');
      else { const saved=sessionStorage.getItem(('xoji_active_tab_'+{{ session.get('tenant_id','')|tojson }})); if(saved)view=saved.replace(/^#tab-/,''); }
    }
    const start=document.querySelector('input[name="start_date"]')?.value||params.get('start_date')||'';
    const end=document.querySelector('input[name="end_date"]')?.value||params.get('end_date')||'';
    const q=new URLSearchParams({view:view, start_date:start, end_date:end});
    link.href='/export_excel?'+q.toString();
  }
  updateExportHref();
  document.addEventListener('shown.bs.tab',updateExportHref);
  window.addEventListener('hashchange',updateExportHref);
  link.addEventListener('click',updateExportHref);
})();
</script>
<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/js/bootstrap.bundle.min.js"></script>
<script>
let allProductsList = [
    {% for p in products %}
    {name: {{ p['name'] | tojson }}, price: {{ p['optom_price'] | tojson }}},
    {% endfor %}
];

function openEditOrderModal(id, shopName, discount, comment, priceType, itemsText) {
    document.getElementById('editOrderForm').action = '/update_order/' + id;
    document.getElementById('edit_order_shop').value = shopName;
    document.getElementById('edit_order_discount').value = discount;
    document.getElementById('edit_order_comment').value = comment;
    document.getElementById('edit_order_price_type').value = priceType || 'optom';

    let container = document.getElementById('edit-modal-items-container');
    container.innerHTML = '';

    let lines = itemsText.split('\\n');
    let hasItems = false;

    lines.forEach(line => {
        if (line.trim()) {
            hasItems = true;
            let parts = line.split(' - ');
            let pName = parts[0].trim();
            let qtyPart = '1';
            if (parts[1]) {
                let subParts = parts[1].split('x');
                if (subParts[0]) {
                    qtyPart = subParts[0].trim().replace(',', '.');
                }
            }
            
            addEditModalRow(pName, qtyPart);
        }
    });

    if (!hasItems) {
        addEditModalRow('', '1');
    }

    new bootstrap.Modal(document.getElementById('editOrderModal')).show();
}

function addEditModalRow(selectedProd = '', qtyVal = '1') {
    let container = document.getElementById('edit-modal-items-container');
    let row = document.createElement('div');
    row.className = 'row g-2 mb-2 align-items-center edit-item-row';
    
    let optionsHtml = '<option value="">-- Tovar tanlang --</option>';
    allProductsList.forEach(p => {
        let sel = (p.name === selectedProd) ? 'selected' : '';
        optionsHtml += `<option value="${p.name}" ${sel}>${p.name}</option>`;
    });

    row.innerHTML = `
        <div class="col-7">
            <select name="product_name" class="form-select form-select-sm" required>
                ${optionsHtml}
            </select>
        </div>
        <div class="col-4">
            <input type="number" step="any" name="qty" class="form-control form-control-sm" value="${qtyVal}" placeholder="Miqdor" required>
        </div>
        <div class="col-1 text-center">
            <button type="button" class="btn btn-sm text-danger p-0" onclick="this.closest('.edit-item-row').remove()"><i class="bi bi-trash"></i></button>
        </div>
    `;
    container.appendChild(row);
}
    function toggleNewProd() {
        let sel = document.getElementById('p_sel');
        let div = document.getElementById('new_prod_div');
        let nameInp = document.getElementById('new_p_name');
        if (sel.value === 'NEW') { div.classList.remove('d-none'); nameInp.required = true; }
        else { div.classList.add('d-none'); nameInp.required = false; }
    }
    function toggleDay(el, day) {
        el.classList.toggle('selected');
        let badges = document.querySelectorAll('.day-badge.selected');
        let days = Array.from(badges).map(b => b.innerText);
        document.getElementById('visit_days_input').value = days.join(', ');
    }
    function openEditShopModal(id, name, phone, region, landmark, visitDays, inventory, territory) {
        document.getElementById('editShopForm').action = '/update_shop/' + id;
        document.getElementById('edit_shop_name').value = name;
        document.getElementById('edit_shop_phone').value = phone;
        document.getElementById('edit_shop_region').value = region;
        document.getElementById('edit_shop_landmark').value = landmark;
        document.getElementById('edit_shop_visit_days').value = visitDays;
        document.getElementById('edit_shop_inventory').value = inventory ?? '';
        document.getElementById('edit_shop_territory').value = territory ?? '';
        new bootstrap.Modal(document.getElementById('editShopModal')).show();
    }
    function openEditProductModal(id, name, category, stock, cost, optom, chakana, percent) {
        document.getElementById('editProductForm').action = '/update_product/' + id;
        document.getElementById('edit_prod_name').value = name;
        document.getElementById('edit_prod_category').value = category;
        document.getElementById('edit_prod_stock').value = stock;
        document.getElementById('edit_prod_cost').value = cost;
        document.getElementById('edit_prod_optom').value = optom;
        document.getElementById('edit_prod_chakana').value = chakana;
        document.getElementById('edit_prod_percent').value = percent;
        new bootstrap.Modal(document.getElementById('editProductModal')).show();
    }
    function openEditAgentModal(tgId, name, phone, role, territory, salaryPercent, canAddShop) {
        document.getElementById("edit_can_add_shop").checked = Number(canAddShop) === 1;
        document.getElementById('editAgentForm').action = '/update_agent/' + tgId;
        document.getElementById('edit_agent_tg').value = tgId.length >= 19 ? '' : tgId;
        const account = document.getElementById('apk-login-' + tgId);
        document.getElementById('edit_apk_login').value = account ? account.value : '';
        document.getElementById('edit_apk_password').value = '';
        document.getElementById('edit_apk_action').value = 'keep';
        document.getElementById('edit_agent_name').value = name;
        document.getElementById('edit_agent_phone').value = phone;
        document.getElementById('edit_agent_role').value = role;
        document.getElementById('edit_agent_territory').value = territory;
        document.getElementById('edit_agent_salary_percent').value = salaryPercent;
        new bootstrap.Modal(document.getElementById('editAgentModal')).show();
    }
    function filterShopsTable() {
        let input = document.getElementById('shopSearchInput').value.toLowerCase();
        document.querySelectorAll('#shopsTable tbody tr').forEach(row => {
            row.style.display = row.innerText.toLowerCase().includes(input) ? '' : 'none';
        });
    }
    function filterProductsTable() {
        let input = document.getElementById('productSearchInput').value.toLowerCase();
        document.querySelectorAll('#productsTable tbody tr').forEach(row => {
            row.style.display = row.innerText.toLowerCase().includes(input) ? '' : 'none';
        });
    }
    function filterOrdersTable() {
        let statusFilter = document.getElementById('statusFilter').value;
        let search = document.getElementById('orderSearch').value.toLowerCase();
        document.querySelectorAll('#ordersTable tbody tr').forEach(row => {
            let status = row.getAttribute('data-status');
            let text = row.innerText.toLowerCase();
            row.style.display = ((!statusFilter || status === statusFilter) && (!search || text.includes(search))) ? '' : 'none';
        });
    }
    function updateSelectedIds() {
        const ids = [...document.querySelectorAll('.order-checkbox:checked')].map(x => x.value);
        const csv = ids.join(',');
        const printInput = document.getElementById('selectedIdsInput');
        const paymentInput = document.getElementById('paymentSelectedIds');
        if (printInput) printInput.value = csv;
        if (paymentInput) paymentInput.value = csv;
        document.getElementById("v6StatusIds").value=csv;
    }
    function toggleSelectAllOrders(master) {
        document.querySelectorAll('.order-checkbox').forEach(x => {
            if (x.closest('tr').style.display !== 'none') x.checked = master.checked;
        });
        updateSelectedIds();
    }
    function filterShopDropdown() {
        let input = document.getElementById('orderShopSearchInput').value.toLowerCase();
        for (let option of document.getElementById('orderShopSelect').options) {
            if (option.value === "") continue;
            option.style.display = option.text.toLowerCase().includes(input) ? '' : 'none';
        }
    }
    function filterProductDropdown(inputElem) {
        let inputVal = inputElem.value.toLowerCase();
        let select = inputElem.closest('.order-item-row').querySelector('.product-select-dropdown');
        for (let option of select.options) {
            if (option.value === "") continue;
            option.style.display = option.text.toLowerCase().includes(inputVal) ? '' : 'none';
        }
    }
    function addItemRow() {
        let container = document.getElementById('order-items-container');
        let newRow = container.querySelector('.order-item-row').cloneNode(true);
        newRow.querySelector('.product-search-input').value = '';
        newRow.querySelector('select').selectedIndex = 0;
        newRow.querySelector('input[name="qty"]').value = '1';
        container.appendChild(newRow);
    }
    function removeRow(btn) {
        if (document.querySelectorAll('.order-item-row').length > 1) {
            btn.closest('.order-item-row').remove();
        } else { alert("Kamida bitta mahsulot bo'lishi kerak!"); }
    }
    function filterVisitRows() {
        const q=(document.getElementById('visitSearch')?.value || '').toLowerCase();
        document.querySelectorAll('#visitTable tbody tr').forEach(r=>r.style.display=r.innerText.toLowerCase().includes(q)?'':'none');
    }
    // Sahifa va sana tanlovlarini qayta yuklanganda saqlash.
    document.addEventListener('DOMContentLoaded', function() {
        const tabs = document.querySelectorAll('#v-pills-tab [data-bs-toggle="pill"]');
        const savedTab = window.location.hash && document.querySelector('#v-pills-tab [data-bs-target="' + window.location.hash + '"]')
            ? window.location.hash : (sessionStorage.getItem(('xoji_active_tab_'+{{ session.get('tenant_id','')|tojson }})) || '#tab-dashboard');
        if (savedTab) {
            const trigger = document.querySelector('#v-pills-tab [data-bs-target="' + savedTab + '"]');
            if (trigger) bootstrap.Tab.getOrCreateInstance(trigger).show();
        }
        tabs.forEach(t => t.addEventListener('shown.bs.tab', e => {
            const tab = e.target.getAttribute('data-bs-target');
            sessionStorage.setItem(('xoji_active_tab_'+{{ session.get('tenant_id','')|tojson }}), tab);
            history.replaceState(null, '', tab);
        }));
        document.querySelectorAll('form[method="POST"]').forEach(form => {
            form.addEventListener('submit', () => {
                const active = document.querySelector('#v-pills-tab .nav-link.active');
                if (!active) return;
                let hidden = form.querySelector('input[name="_return_tab"]');
                if (!hidden) { hidden = document.createElement('input'); hidden.type='hidden'; hidden.name='_return_tab'; form.appendChild(hidden); }
                hidden.value = active.getAttribute('data-bs-target') || '#tab-dashboard';
                sessionStorage.setItem(('xoji_active_tab_'+{{ session.get('tenant_id','')|tojson }}), hidden.value);
            });
        });
        document.querySelectorAll('input[name="start_date"], input[name="end_date"]').forEach(el => {
            const k='xoji_'+el.name;
            if (!el.value && sessionStorage.getItem(k)) el.value=sessionStorage.getItem(k);
            el.addEventListener('change',()=>sessionStorage.setItem(k,el.value));
        });
        if (typeof Chart !== 'undefined') {
            const pctx=document.getElementById('todayProductChart');
            if (pctx) new Chart(pctx,{type:'bar',data:{labels:{{ today_sales_labels|tojson }},datasets:[{label:'Tushum (so‘m)',data:{{ today_sales_values|tojson }},backgroundColor:'#3b82f6'}]},options:{responsive:true,plugins:{legend:{display:false}},scales:{y:{beginAtZero:true}}}});
            const actx=document.getElementById('todayAgentChart');
            if (actx) new Chart(actx,{type:'doughnut',data:{labels:{{ today_agent_labels|tojson }},datasets:[{data:{{ today_agent_values|tojson }}}]},options:{responsive:true}});
            const cctx=document.getElementById('categoryDonutChart');
            if (cctx) new Chart(cctx,{type:'doughnut',data:{labels:{{ cat_chart_labels|tojson }},datasets:[{data:{{ cat_chart_data|tojson }},backgroundColor:{{ cat_chart_colors|tojson }}}]},options:{responsive:true,maintainAspectRatio:false}});
        } else {
            document.querySelectorAll('#todayProductChart,#todayAgentChart,#categoryDonutChart').forEach(c => {
                if (c) c.insertAdjacentHTML('afterend','<div class="small text-muted mt-2">Diagramma kutubxonasi yuklanmadi. Jadvaldagi raqamlar saqlangan.</div>');
            });
        }
    });
</script>
</body>
</html>
"""

# XA_NAVIGATION_V1_UI_ONLY
_XA_NAVIGATION_V1 = '<style>\n/* XA NAVIGATION V1 - all business data remains in the original DOM. */\n.xa-nav-hidden{display:none!important}\n.xa-nav-wide{flex:0 0 100%!important;width:100%!important;max-width:100%!important}\n.xa-nav-toolbar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;background:#fff;border:1px solid #dce5ef;border-radius:14px;padding:12px 15px;margin:0 0 18px;color:#243b55}\n.xa-nav-toolbar strong{font-size:14px;margin-right:5px}\n.xa-nav-chip{font:inherit;font-size:13px;border:1px solid #dce5ef;border-radius:8px;padding:7px 11px;background:#fff;color:#27425e;text-decoration:none;cursor:pointer;white-space:normal}\n.xa-nav-chip:hover,.xa-nav-chip:focus-visible{border-color:#2563eb;color:#1746a5}\n.xa-nav-chip[aria-current="page"]{background:#e9f1ff;border-color:#2563eb;color:#1746a5;font-weight:650}\n.xa-nav-flyout{position:fixed;z-index:1085;min-width:225px;max-width:min(290px,calc(100vw - 16px));max-height:calc(100dvh - 16px);overflow:auto;background:#fff;color:#18314d;border:1px solid #dce5ef;border-radius:12px;padding:8px;box-shadow:0 12px 36px #11243b30}\n.xa-nav-flyout[hidden]{display:none!important}\n.xa-nav-flyout .xa-nav-heading{font-size:12px;font-weight:700;color:#64748b;padding:6px 10px;text-transform:uppercase;letter-spacing:.04em}\n.xa-nav-flyout .xa-nav-chip{display:block;width:100%;text-align:left;border:0;margin:2px 0;padding:10px;border-radius:7px;white-space:normal}\n.xa-nav-flyout .xa-nav-chip:hover,.xa-nav-flyout .xa-nav-chip:focus-visible{background:#edf4ff}\n.xa-nav-arrow{margin-left:auto;font-size:13px;opacity:.7}\n.sidebar .xa-nav-staff{cursor:pointer}.sidebar.xa-nav-staff-active [data-bs-target="#tab-agents"].active{background:transparent;color:#d0dcea;box-shadow:none}\n.sidebar .xa-nav-staff.xa-nav-selected{background:#304d6b;color:white;box-shadow:inset 3px 0 #e6b968}\n@media(max-width:768px){.xa-nav-toolbar{padding:10px;gap:6px}.xa-nav-toolbar strong{width:100%}.xa-nav-chip{font-size:12px}.xa-nav-arrow{margin-left:0}.xa-nav-flyout{min-width:210px;max-height:65vh}}\n@media print{.xa-nav-toolbar,.xa-nav-flyout{display:none!important}}\n</style>\n<script>\n(function(){\n\'use strict\';\nif(window.__xaNavigationV1)return;\nwindow.__xaNavigationV1=true;\nconst q=(r,s)=>r.querySelector(s), qa=(r,s)=>Array.from(r.querySelectorAll(s));\nconst norm=s=>String(s||\'\').toLowerCase().replace(/[‘’ʻʼ`]/g,"\'").replace(/\\s+/g,\' \').trim();\nconst heading=e=>norm((e.matches(\'h1,h2,h3,h4,h5,h6,summary\')?e:q(e,\'h1,h2,h3,h4,h5,h6,summary\'))?.textContent||e.textContent);\nconst action=(e,s)=>e.matches(\'form[action^="\'+s+\'"]\')||!!q(e,\'form[action^="\'+s+\'"]\');\nconst groups={\n dashboard:[[\'overview\',\'Umumiy ko‘rsatkichlar\'],[\'alerts\',\'Ogohlantirishlar\'],[\'agents\',\'Agentlar ko‘rsatkichlari\'],[\'sales\',\'Bugungi savdo\'],[\'categories\',\'Kategoriyalar hisoboti\']],\n orders:[[\'list\',\'Buyurtmalar ro‘yxati\'],[\'new\',\'Yangi buyurtma\'],[\'delivery\',\'Yetkazish marshruti\']],\n inventory:[[\'stock\',\'Qoldiq va narxlar\'],[\'receive\',\'Kirim qilish\'],[\'history\',\'Kirim tarixi\'],[\'control\',\'Sklad nazorati\'],[\'returns\',\'Vozvrat va brak\'],[\'production\',\'Ishlab chiqarish rejasi\'],[\'import\',\'Excel import\']],\n clients:[[\'list\',\'Do‘konlar ro‘yxati / qarz\'],[\'new\',\'Yangi do‘kon\'],[\'crm\',\'CRM va tashriflar\'],[\'telegram\',\'Telegram do‘konchilar\'],[\'import\',\'Excel import\']],\n agents:[[\'list\',\'Xodimlar ro‘yxati va balans\'],[\'new\',\'Xodim qo‘shish\'],[\'pay\',\'Oylik va mukofotlar\'],[\'kpi\',\'KPI va savdo rejalari\'],[\'ranking\',\'Agentlar reytingi\'],[\'visits\',\'GPS tashriflar\'],[\'apk\',\'APK agent hisoblari\'],[\'delivery\',\'Ekspeditor APK\'],[\'categories\',\'Kategoriyalar biriktirish\'],[\'registration\',\'Registratsiya so‘rovlari\'],[\'import\',\'Excel import\'],[\'staff\',\'Sex xodimlari: davomat va oylik\']],\n kassa:[[\'history\',\'Kassa tarixi\'],[\'income\',\'Kirim\'],[\'expense\',\'Chiqim\'],[\'advance\',\'Avans berish\'],[\'finance\',\'Moliyaviy nazorat\']],\n catalog:[[\'list\',\'Katalog mahsulotlari\'],[\'new\',\'Mahsulot qo‘shish\'],[\'categories\',\'Kategoriyalar tartibi\'],[\'publish\',\'Katalogni ulashish\'],[\'promo\',\'Aksiyalar va chegirmalar\'],[\'qr\',\'QR havolalar\'],[\'import\',\'Excel import\']],\n reports:[[\'finance\',\'Moliyaviy hisobot\'],[\'stock\',\'Ombor qiymati\'],[\'margin\',\'Ustama foizlari\'],[\'visits\',\'AKB va tashrif nazorati\'],[\'advanced\',\'Kengaytirilgan moliya\']],\n \'plus-finance\':[[\'overview\',\'Umumiy moliya\'],[\'credit\',\'Kredit limitlari\'],[\'expenses\',\'Xarajatlar\'],[\'telegram\',\'Telegram hisoboti\'],[\'assistant\',\'Yordamchi\']],\n \'plus-agents\':[[\'ranking\',\'Reyting\'],[\'visits\',\'GPS tashrif\']],\n \'plus-shops\':[[\'crm\',\'CRM\']],\n \'plus-warehouse\':[[\'receive\',\'Kirim va postavshiklar\'],[\'barcode\',\'Shtrix-kod va minimal qoldiq\'],[\'batch\',\'Partiya va yaroqlilik\']],\n \'plus-production\':[[\'raw\',\'Xomashyo\'],[\'recipe\',\'Retseptlar\'],[\'produce\',\'Ishlab chiqarish\'],[\'history\',\'Retsept va ishlab chiqarish tarixi\'],[\'plan\',\'Ishlab chiqarish rejasi\']],\n \'plus-delivery\':[[\'route\',\'Marshrut\']],\n receipts:[[\'receive\',\'Kirim hujjati\'],[\'suppliers\',\'Postavshiklar\'],[\'history\',\'Kirim tarixi\']]\n};\nconst titles={dashboard:\'Bosh panel\',orders:\'Buyurtmalar\',inventory:\'Sklad\',clients:\'Do‘konlar\',agents:\'Agentlar\',kassa:\'Kassa\',catalog:\'Katalog\',reports:\'Hisobot\',receipts:\'Kirim va postavshiklar\'};\nfunction classify(tab,e){\n const h=heading(e), t=norm(e.textContent), has=(...parts)=>parts.some(p=>h.includes(p)), a=s=>action(e,s);\n if(e.matches(\'form.xa-inline-import\')||has(\'exceldan\',\'excel import\'))return \'import\';\n if(tab===\'dashboard\'){\n  if(e.matches(\'.xa-hero,.xa-quick\')||q(e,\'.stat-box\'))return \'overview\';\n  if(has(\'ogohlantirish\'))return \'alerts\';\n  if(has(\'kategoriyalari ulushi\',\'kategoriyalar bo\'))return \'categories\';\n  if(has(\'bugungi\'))return \'sales\';\n  if(has(\'joriy oy\')||t.startsWith(\'joriy oy\'))return \'agents\';\n  return \'overview\';\n }\n if(tab===\'orders\'){\n  if(a(\'/add_order\')||has(\'yangi buyurtma kiritish\'))return \'new\';\n  if(has(\'yetkazib berish marshruti\'))return \'delivery\';\n  if(has(\'zakazlarni chop\',\'barcha buyurtmalar\')||a(\'/print_nakladnoy\'))return \'list\';\n }\n if(tab===\'inventory\'){\n  if(has(\'vozvrat\',\'brak nazorati\')||a(\'/warehouse/returns/save\'))return \'returns\';\n  if(has(\'sklad nazorati\'))return \'control\';\n  if(has(\'ishlab chiqarish rejasi\'))return \'production\';\n  if(has(\'partiyaviy kirim\')||a(\'/add_stock\'))return \'receive\';\n  if(has(\'ombordagi qoldiqlar\',\'qoldiqlar va narxlar\')||q(e,\'#xaBulkAdjust\'))return \'stock\';\n  if(has(\'kirim tarixi\',\'kirim hujjatlari tarixi\'))return \'history\';\n }\n if(tab===\'clients\'){\n  if(e.matches(\'a\')&&has(\'telegram\'))return \'telegram\';\n  if(has(\'do‘konlar crm\',"do\'konlar crm"))return \'crm\';\n  if(a(\'/add_shop\')||has("yangi do\'kon"))return \'new\';\n  if(has("do\'konlar ro\'yxati")||q(e,\'#xaShopBulk\'))return \'list\';\n }\n if(tab===\'agents\'){\n  if(has(\'sex xodimlari\')||a(\'/attendance\')||a(\'/staff_payment\'))return \'staff\';\n  if(has(\'oyligi va mukofot\',\'oylik va mukofot\')||a(\'/agents/pay/save\'))return \'pay\';\n  if(has(\'kpi va oylik reja\')||a(\'/agents/kpi/save\'))return \'kpi\';\n  if(has(\'ekspeditor apk\')||a(\'/delivery/accounts\'))return \'delivery\';\n  if(has(\'apk agent\')||a(\'/apk/accounts\'))return \'apk\';\n  if(has(\'kategoriyalar biriktirish\')||a(\'/agent-categories\'))return \'categories\';\n  if(has(\'registratsiya\')||a(\'/approve_agent_request\'))return \'registration\';\n  if(has(\'reyting\'))return \'ranking\';\n  if(has(\'gps\')||a(\'/business_plus/gps_visit\'))return \'visits\';\n  if(has("yangi xodim qo\'shish")||a(\'/add_agent\'))return \'new\';\n  if(has(\'xodimlar nazorati\',\'oylik balansi\')||a(\'/delete_agent/\'))return \'list\';\n }\n if(tab===\'kassa\'){\n  if(has(\'kassa tarixi\'))return \'history\';\n  if(a(\'/add_income\'))return \'income\';\n  if(a(\'/add_expense\'))return \'expense\';\n  if(a(\'/add_advance\'))return \'advance\';\n  if(has(\'moliyaviy nazorat\',\'kredit limit\'))return \'finance\';\n }\n if(tab===\'catalog\'){\n  if(has(\'ochiq havolalari\')||has(\'qr uchun\'))return \'qr\';\n  if(has(\'aksiyalar\')||a(\'/catalog/promo/save\'))return \'promo\';\n  if(a(\'/catalog_add\'))return \'new\';\n  if(a(\'/catalog_category_move\')||has(\'kategoriyalar ketma-ketligi\'))return \'categories\';\n  if(a(\'/catalog_publish_group\'))return \'publish\';\n  if(e.matches(\'.row\')||a(\'/catalog_update/\'))return \'list\';\n }\n if(tab===\'reports\'){\n  if(has(\'kengaytirilgan moliya\'))return \'advanced\';\n  if(has(\'moliyaviy hisobot\'))return \'finance\';\n  if(has(\'umumiy qiymati\'))return \'stock\';\n  if(has(\'ustama foizi\'))return \'margin\';\n  if(has(\'tashrif nazorati\')||q(e,\'#visitTable\'))return \'visits\';\n }\n if(tab===\'plus-finance\'){\n  if(has(\'kredit limiti\'))return \'credit\';\n  if(has(\'joriy oy xarajatlari\'))return \'expenses\';\n  if(has(\'telegram kunlik\'))return \'telegram\';\n  if(has(\'yordamchisi\'))return \'assistant\';\n  return \'overview\';\n }\n if(tab===\'plus-agents\')return has(\'gps\')?\'visits\':\'ranking\';\n if(tab===\'plus-shops\')return \'crm\';\n if(tab===\'plus-warehouse\'){\n  if(has(\'partiyaviy kirim\'))return \'receive\';\n  if(has(\'shtrix-kod\'))return \'barcode\';\n  if(has(\'partiya va yaroqlilik\'))return \'batch\';\n }\n if(tab===\'plus-production\'){\n  if(has("xomashyo qo\'shish",\'xomashyo qoldiqlari\'))return \'raw\';\n  if(has(\'retsept yaratish\'))return \'recipe\';\n  if(has(\'ishlab chiqarishni qayd\'))return \'produce\';\n  if(has(\'retseptlar va oxirgi\'))return \'history\';\n  if(has(\'ishlab chiqarish rejasi\'))return \'plan\';\n }\n if(tab===\'plus-delivery\')return \'route\';\n if(tab===\'receipts\'){\n  if(has(\'kirim hujjatlari tarixi\'))return \'history\';\n  if(has(\'postavshiklar\')&&!a(\'/stock_receipt\'))return \'suppliers\';\n  return \'receive\';\n }\n return \'other\';\n}\nconst col=e=>Array.from(e.classList).some(c=>/^col(?:-|$)/.test(c));\nconst ignore=e=>e.matches(\'script,style,template,.xa-nav-toolbar,.modal\');\nfunction collect(tab,root,excluded=[]){\n const units=[],wrappers=[];\n function walk(e){\n  if(ignore(e)||excluded.includes(e))return;\n  const layout=e.matches(\'.row\')||col(e);\n  const keepRow=tab===\'catalog\'||(tab===\'dashboard\'&&e.matches(\'.row\')&&!q(e,\'h6\'))||(tab===\'plus-finance\'&&e.matches(\'.row\')&&!q(e,\'h5\'));\n  if(layout&&!keepRow&&!e.matches(\'.card,.card-glass,.stat-box\')&&e.children.length){\n   wrappers.push(e);Array.from(e.children).forEach(walk);\n  }else units.push({el:e,group:classify(tab,e)});\n }\n Array.from(root.children).forEach(walk);\n return {tab,root,units,wrappers,items:(groups[tab]||[]).filter(([id])=>units.some(u=>u.group===id))};\n}\nfunction storageKey(tab){return \'xa_nav_v1:\'+tenant+\':\'+tab;}\nlet tenant=\'\'; // existing workspace storage key identifies the current tenant\nconst storeGet=k=>{try{return sessionStorage.getItem(k)}catch{return null}};\nconst storeSet=(k,v)=>{try{sessionStorage.setItem(k,v)}catch{}};\nconst sidebar=document.getElementById(\'v-pills-tab\');\nif(sidebar){const name=q(document,\'.top-bar .fw-bold\');tenant=(name?.textContent||location.pathname).trim();}\nelse tenant=\'\'; \nfunction initState(state){\n if(state.units.some(u=>u.group===\'other\'))state.items.push([\'other\',\'Qo‘shimcha bo‘limlar\']);\n if(!state.items.length)return false;\n state.toolbar=document.createElement(\'div\');state.toolbar.className=\'xa-nav-toolbar\';state.toolbar.setAttribute(\'aria-label\',\'Ichki bo‘limlar\');\n state.title=document.createElement(\'strong\');state.toolbar.append(state.title);\n state.buttons=new Map();\n state.items.forEach(([id,label])=>{\n  const b=document.createElement(\'button\');b.type=\'button\';b.className=\'xa-nav-chip\';b.textContent=label;\n  b.addEventListener(\'click\',()=>select(state,id,true));state.toolbar.append(b);state.buttons.set(id,b);\n });\n if(state.tab.startsWith(\'plus-\')||state.tab===\'receipts\'){\n  const ref=state.units[0].el;let first=ref;while(first.parentElement&&first.parentElement!==state.root)first=first.parentElement;\n  state.root.insertBefore(state.toolbar,first);\n }else state.root.prepend(state.toolbar);\n state.selected=storeGet(storageKey(state.tab));\n if(!state.items.some(([id])=>id===state.selected))state.selected=state.items[0][0];\n return true;\n}\nfunction select(state,id,scroll=false){\n if(!state.items.some(([key])=>key===id))return;\n state.selected=id;storeSet(storageKey(state.tab),id);\n const label=state.items.find(([key])=>key===id)[1];\n state.title.textContent=(state.tab===\'agents\'&&id===\'staff\')?\'Sex xodimlari / Davomat va oylik\':(titles[state.tab]||\'Bo‘lim\')+\' / \'+label;\n state.buttons.forEach((b,key)=>{if(state.tab===\'agents\')b.classList.toggle(\'xa-nav-hidden\',id===\'staff\'||key===\'staff\');if(key===id)b.setAttribute(\'aria-current\',\'page\');else b.removeAttribute(\'aria-current\')});\n state.units.forEach(u=>{\n  u.el.classList.toggle(\'xa-nav-hidden\',u.group!==id);\n  if(u.group===id&&u.el.matches(\'details\'))u.el.open=true;\n });\n // Collapse structural rows/columns only when every underlying unit is hidden.\n [...state.wrappers].reverse().forEach(e=>{\n  const active=state.units.some(u=>e.contains(u.el)&&u.group===id);\n  e.classList.toggle(\'xa-nav-hidden\',!active);\n  e.classList.remove(\'xa-nav-wide\');\n });\n state.wrappers.filter(e=>e.matches(\'.row\')).forEach(row=>{\n  const visible=Array.from(row.children).filter(e=>col(e)&&!e.classList.contains(\'xa-nav-hidden\'));\n  if(visible.length===1)visible[0].classList.add(\'xa-nav-wide\');\n });\n if(state.tab===\'agents\'&&sidebar)updateStaff();\n if(scroll) window.scrollTo({top:0,behavior:\'auto\'});\n // Resize charts when a previously hidden section becomes visible.\n requestAnimationFrame(()=>window.dispatchEvent(new Event(\'resize\')));\n}\nconst states=new Map();\nlet staffBtn=null, agentBtn=null;\nfunction updateStaff(){\n const chosen=states.get(\'agents\')?.selected===\'staff\'&&agentBtn?.classList.contains(\'active\');\n if(sidebar)sidebar.classList.toggle(\'xa-nav-staff-active\',!!chosen);\n if(staffBtn)staffBtn.classList.toggle(\'xa-nav-selected\',!!chosen);\n}\nlet flyout=null,anchor=null,hideTimer=0;\nfunction closeMenu(){clearTimeout(hideTimer);if(anchor)anchor.setAttribute(\'aria-expanded\',\'false\');anchor=null;if(flyout)flyout.hidden=true;}\nfunction delayClose(){clearTimeout(hideTimer);hideTimer=setTimeout(closeMenu,240);}\nfunction positionMenu(){\n if(!anchor||!flyout||flyout.hidden)return;\n const r=anchor.getBoundingClientRect(),small=window.matchMedia(\'(max-width:768px)\').matches;\n let left=small?r.left:r.right-2, top=small?r.bottom-1:r.top;\n if(left+flyout.offsetWidth>innerWidth-8)left=small?innerWidth-flyout.offsetWidth-8:Math.max(8,r.left-flyout.offsetWidth+2);\n top=Math.max(8,Math.min(top,innerHeight-flyout.offsetHeight-8));\n flyout.style.left=Math.max(8,left)+\'px\';flyout.style.top=top+\'px\';\n}\nfunction openMenu(btn,title,items){\n clearTimeout(hideTimer);if(anchor&&anchor!==btn)anchor.setAttribute(\'aria-expanded\',\'false\');\n anchor=btn;btn.setAttribute(\'aria-expanded\',\'true\');flyout.replaceChildren();\n const h=document.createElement(\'div\');h.className=\'xa-nav-heading\';h.textContent=title;flyout.append(h);\n items.forEach(item=>{\n  const b=document.createElement(item.href?\'a\':\'button\');\n  if(item.href)b.href=item.href;else b.type=\'button\';\n  b.className=\'xa-nav-chip\';b.textContent=item.label;\n  if(item.current)b.setAttribute(\'aria-current\',\'page\');\n  if(!item.href)b.addEventListener(\'click\',()=>{item.run();closeMenu()});else b.addEventListener(\'click\',closeMenu);\n  flyout.append(b);\n });\n flyout.hidden=false;positionMenu();\n}\nfunction registerFlyout(btn,title,getItems,activateOnClick=false){\n btn.setAttribute(\'aria-haspopup\',\'true\');btn.setAttribute(\'aria-expanded\',\'false\');\n const arrow=document.createElement(\'span\');arrow.className=\'xa-nav-arrow\';arrow.textContent=\'›\';arrow.setAttribute(\'aria-hidden\',\'true\');btn.append(arrow);\n const open=()=>openMenu(btn,title,getItems());\n btn.addEventListener(\'pointerenter\',e=>{if(e.pointerType===\'mouse\')open()});\n btn.addEventListener(\'pointerleave\',delayClose);\n // Existing Bootstrap tab behavior remains intact; touch users choose from this menu.\n btn.addEventListener(\'click\',e=>{if(activateOnClick)e.preventDefault();open()});\n btn.addEventListener(\'keydown\',e=>{if(e.key===\'ArrowRight\'||e.key===\'ArrowDown\'){e.preventDefault();open();q(flyout,\'.xa-nav-chip\')?.focus()}});\n}\nfunction itemsFor(state,trigger,staffOnly=false){\n const items=state.items.filter(([id])=>staffOnly?id===\'staff\':id!==\'staff\').map(([id,label])=>({label,current:state.selected===id,run:()=>{\n  select(state,id,true);\n  if(trigger&&!trigger.classList.contains(\'active\')){if(window.bootstrap?.Tab)window.bootstrap.Tab.getOrCreateInstance(trigger).show();else trigger.click();}\n  updateStaff();\n }}));\n if(!staffOnly&&state.tab===\'agents\'){\n  if(states.get(\'reports\')?.items.some(([id])=>id===\'visits\'))items.push({label:\'AKB / tashrif nazorati\',run:()=>jump(\'reports\',\'visits\')});\n  if(states.get(\'kassa\')?.items.some(([id])=>id===\'advance\'))items.push({label:\'Avans berish\',run:()=>jump(\'kassa\',\'advance\')});\n }\n if(state.tab===\'inventory\'){\n  const receipt=state.root.querySelector(\'a[href="/stock_receipts"]\');if(receipt)items.push({label:\'Kirim hujjatlari / postavshiklar\',href:receipt.getAttribute(\'href\')});\n  const prod=state.root.querySelector(\'a[href="/business_plus?section=production"]\');if(prod)items.push({label:\'Ishlab chiqarish / xomashyo\',href:prod.getAttribute(\'href\')});\n }\n return items;\n}\nfunction jump(tab,id){const s=states.get(tab), b=q(sidebar,\'[data-bs-target="#tab-\'+tab+\'"]\');if(s&&b){select(s,id,true);if(!b.classList.contains(\'active\'))window.bootstrap?.Tab.getOrCreateInstance(b).show();}}\nfunction init(){\n if(sidebar){\n  qa(sidebar,\'[data-bs-target^="#tab-"]\').forEach(b=>{\n   const tab=b.dataset.bsTarget.slice(5),root=document.getElementById(\'tab-\'+tab);\n   if(!root||!groups[tab])return;\n   const s=collect(tab,root);\n   if(!initState(s))return;\n   states.set(tab,s);\n   select(s,s.selected);\n  });\n  flyout=document.createElement(\'div\');flyout.className=\'xa-nav-flyout\';flyout.hidden=true;flyout.setAttribute(\'aria-label\',\'Ichki bo‘limlar\');document.body.append(flyout);\n  flyout.addEventListener(\'pointerenter\',()=>clearTimeout(hideTimer));flyout.addEventListener(\'pointerleave\',delayClose);\n  qa(sidebar,\'[data-bs-target^="#tab-"]\').forEach(b=>{\n   const tab=b.dataset.bsTarget.slice(5),s=states.get(tab);if(!s)return;\n   registerFlyout(b,s.tab===\'agents\'?\'Agentlar\':titles[tab],()=>itemsFor(s,b));\n   b.addEventListener(\'shown.bs.tab\',()=>{select(s,s.selected);updateStaff()});\n   if(tab===\'agents\')agentBtn=b;\n  });\n  const s=states.get(\'agents\');\n  if(s?.items.some(([id])=>id===\'staff\')&&agentBtn){\n   staffBtn=document.createElement(\'button\');staffBtn.type=\'button\';staffBtn.className=\'nav-link xa-nav-staff\';staffBtn.innerHTML=\'<i class="bi bi-person-badge"></i>Sex xodimlari\';\n   agentBtn.after(staffBtn);\n   registerFlyout(staffBtn,\'Sex xodimlari\',()=>itemsFor(s,agentBtn,true));\n   staffBtn.addEventListener(\'click\',()=>jump(\'agents\',\'staff\'));\n   agentBtn.addEventListener(\'click\',()=>{if(s.selected===\'staff\')select(s,\'list\');});\n   // In the agents toolbar, staff remains reachable via its separate sidebar item.\n   s.buttons.get(\'staff\')?.classList.add(\'xa-nav-hidden\');\n   updateStaff();\n  }\n  const finance=q(sidebar,\'a[href="/business_plus?section=finance"]\');\n  if(finance)registerFlyout(finance,\'Moliyaviy\',()=>groups[\'plus-finance\'].map(([id,label])=>({label,href:finance.getAttribute(\'href\')+\'#xa-sub-\'+id})),true);\n  const prod=states.get(\'inventory\')?.root.querySelector(\'a[href="/business_plus?section=production"]\');\n  if(prod){\n   const b=document.createElement(\'a\');b.href=prod.getAttribute(\'href\');b.className=\'nav-link text-decoration-none\';b.innerHTML=\'<i class="bi bi-building"></i>Ishlab chiqarish\';\n   const inv=q(sidebar,\'[data-bs-target="#tab-inventory"]\');inv.after(b);\n   registerFlyout(b,\'Ishlab chiqarish\',()=>groups[\'plus-production\'].map(([id,label])=>({label,href:b.getAttribute(\'href\')+\'#xa-sub-\'+id})),true);\n  }\n  document.addEventListener(\'pointerdown\',e=>{if(anchor&&!anchor.contains(e.target)&&!flyout.contains(e.target))closeMenu()});\n  document.addEventListener(\'keydown\',e=>{if(e.key===\'Escape\'&&anchor){const b=anchor;closeMenu();b.focus()}});\n  window.addEventListener(\'resize\',positionMenu);window.addEventListener(\'scroll\',positionMenu,true);\n }else{\n  const main=q(document,\'main\');if(!main)return;\n  const params=new URLSearchParams(location.search);\n  const tab=location.pathname.includes(\'stock_receipt\')?\'receipts\':\'plus-\'+(params.get(\'section\')||\'finance\');\n  if(!groups[tab])return;\n  // Existing header and module navigation are not content sections.\n  const excluded=Array.from(main.children).filter((e,i)=>i===0||e.matches(\'.module-nav\'));\n  const s=collect(tab,main,excluded);if(!initState(s))return;\n  const hash=location.hash.startsWith(\'#xa-sub-\')?location.hash.slice(8):null;\n  select(s,tab===\'receipts\'&&location.pathname.startsWith(\'/stock_receipt/\')?\'receive\':s.items.some(([id])=>id===hash)?hash:s.selected);\n  window.addEventListener(\'hashchange\',()=>{const id=location.hash.slice(8);if(location.hash.startsWith(\'#xa-sub-\'))select(s,id,true)});\n  flyout=document.createElement(\'div\');flyout.className=\'xa-nav-flyout\';flyout.hidden=true;document.body.append(flyout);\n  flyout.addEventListener(\'pointerenter\',()=>clearTimeout(hideTimer));flyout.addEventListener(\'pointerleave\',delayClose);\n  qa(main,\'.module-nav a[href*="section="]\').forEach(b=>{\n   const key=\'plus-\'+new URL(b.href,location.href).searchParams.get(\'section\');\n   if(groups[key]?.length>1)registerFlyout(b,b.textContent.trim(),()=>groups[key].map(([id,label])=>({label,href:b.getAttribute(\'href\')+\'#xa-sub-\'+id})),true);\n  });\n  document.addEventListener(\'pointerdown\',e=>{if(anchor&&!anchor.contains(e.target)&&!flyout.contains(e.target))closeMenu()});\n  document.addEventListener(\'keydown\',e=>{if(e.key===\'Escape\'&&anchor){const b=anchor;closeMenu();b.focus()}});\n  window.addEventListener(\'resize\',positionMenu);window.addEventListener(\'scroll\',positionMenu,true);\n }\n}\nif(document.readyState===\'loading\')document.addEventListener(\'DOMContentLoaded\',init,{once:true});else init();\n})();\n</script>\n'
HTML_TEMPLATE = HTML_TEMPLATE.replace("</body>", _XA_NAVIGATION_V1 + "</body>", 1)


@app.after_request
def xa_sales_modern_pages(response):
    if request.endpoint not in {'login','xa_sales_login','xa_sales_dashboard','xa_sales_payment_settings','xa_sales_payments','tenant_subscription'} or response.status_code != 200 or response.mimetype != 'text/html' or response.is_streamed:
        return response
    content = response.get_data(as_text=True)
    if '<html' in content.lower():
        return response
    content = content.replace('<meta charset="utf-8">','')
    css = """<style>
    *{box-sizing:border-box}body{margin:0;background:#eef2f7;color:#17243a;font:15px system-ui,Arial,sans-serif}header{background:#10233e;color:white;padding:22px 6%;font-size:23px;font-weight:800;letter-spacing:1px}header span{color:#e8bd68}article{max-width:1200px;margin:32px auto;padding:30px;background:white;border-radius:20px;box-shadow:0 12px 40px #10233e15;overflow:auto}body.login article{max-width:440px;margin:8vh auto}h1,h2,h3{color:#10233e;line-height:1.3}a{color:#215da9;text-decoration:none;font-weight:600}input:not([type=hidden]),textarea,select{padding:12px;border:1px solid #cbd5e1;border-radius:9px;margin:6px 8px 10px 0;max-width:100%;font:inherit}body.login input,body.login button{width:100%}button{background:#173b66;color:white;border:0;border-radius:9px;padding:12px 18px;font:inherit;font-weight:600;cursor:pointer;margin:4px 0}button:hover{background:#215da9}table{width:100%;border-collapse:collapse;border:0}td,th{border:0;border-bottom:1px solid #e2e8f0;padding:14px;text-align:left}th{background:#edf2f8}tr:hover td{background:#f8fafc}main{max-width:100%!important;margin:0!important;border-radius:12px}footer{text-align:center;color:#64748b;padding:20px}@media(max-width:700px){article{margin:16px;padding:18px}body.login article{margin:30px 16px}table{min-width:650px}}
    </style>"""
    mode = 'login' if request.endpoint in {'login','xa_sales_login'} else 'dashboard'
    response.set_data('<!doctype html><html lang="uz"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Xoji Aka — Biznes boshqaruv platformasi</title>'+css+'</head><body class="'+mode+'"><header><span>XA</span> XOJI AKA</header><article>'+content+'</article><footer>Xoji Aka · Biznes boshqaruv platformasi</footer></body></html>')
    return response

@app.after_request
def audit_web_post(response):
    # Muhim web amallari uchun umumiy iz: endpoint, natija va parolsiz forma maydonlari.
    try:
        if request.method == 'POST' and session.get('logged_in') and session.get('tenant_id') == XOJI_TENANT and request.endpoint not in ('login','xa_registration','xa_company','xa_sales_login','tenant_telegram_settings') and 200 <= response.status_code < 400:
            fields = {}
            for key in request.form.keys():
                if any(secret in key.lower() for secret in ('password', 'token', 'secret', 'sig')):
                    continue
                values = request.form.getlist(key)
                fields[key] = ','.join(values)[:160]
            conn = get_db_connection()
            conn.execute('INSERT INTO audit_log (actor, action, entity, entity_id, details, date) VALUES (?, ?, ?, ?, ?, ?)',
                (current_actor(), 'Web POST amali', request.endpoint or request.path, '', str(fields)[:1000] + f'; HTTP={response.status_code}', datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
            conn.commit()
            conn.close()
            # Cloud backups run on the protected scheduled endpoint, not every POST.
    except Exception:
        app.logger.exception('Web amalini audit jurnaliga yozib bo‘lmadi')
    try:
        return_tab = request.form.get('_return_tab', '')
        if response.status_code in (301, 302, 303, 307, 308) and return_tab.startswith('#tab-'):
            location = response.headers.get('Location', '')
            if (location in ('/','/workspace') or location.startswith(('/?','/workspace?'))) and '#' not in location:
                response.headers['Location'] = location + return_tab
    except Exception:
        pass
    return response


@app.before_request
def restrict_access():
    if request.endpoint in ('xoji_telegram_webhook','xoji_scheduled_tasks'): return None
    if request.endpoint in ('xa_shop_catalog','xa_market_login','xa_market_home','xa_delivery_login','xa_delivery_data','xa_delivery_done','xa_delivery_version','xa_product_public'): return None
    allowed_routes={'xa_demo','xa_backup_now','xa_delivery_versions','apk_version','xa_apk_versions','apk_add_shop','apk_visit','apk_login','apk_data','apk_order','xa_v8_system','login','logout','tenant_subscription','xa_sales_login','xa_sales_logout','xa_sales_dashboard','xa_sales_enter_tenant','xa_sales_payment_settings','xa_sales_create_invoice','xa_sales_payments','xa_sales_confirm_payment','xa_sales_payment_receipt','static','agent_webapp','staff_webapp','agent_catalog_webapp','public_catalog','catalog_image','healthz'}
    mini=request.path.startswith(('/agent_app/','/staff_app/','/agent_catalog/'))
    if request.endpoint in allowed_routes or mini or request.endpoint in ('xa_public_home','xa_company','xa_registration','xa_manage','xa_content'): return None
    if request.environ.get('xa.tenant') and session.get('tenant_id') != request.environ['xa.tenant']:
        return redirect(request.environ.get('xa.cookie_path','/'))
    if session.get('xa_owner') and session.get('tenant_id'): return None
    if not session.get('logged_in'): return redirect(url_for('login'))
    tid=session.get('tenant_id')
    if tid:
      try:
        pc=get_platform_connection()
        t=pc.execute('SELECT status,subscription_expires_at FROM tenants WHERE id=?',(tid,)).fetchone()
        if not t:
          pc.close(); session.clear(); return redirect(url_for('login'))
        pc.close()
      except Exception:
        app.logger.exception('Tenant obunasini tekshirishda xato')
        return 'Obuna holatini tekshirib bo‘lmadi.',503
    return None

def _xa_settings_telegram_call(token, method, data):
    # Alohida HTTP sessiyasi: netrc va muhit proksilarini avtomatik o'qimaydi.
    import requests
    if not re.fullmatch(r'[0-9]+:[A-Za-z0-9_-]+', token):
        raise ValueError('Token formati noto‘g‘ri')
    with requests.Session() as client:
        client.trust_env = True
        response = client.post('https://api.telegram.org/bot' + token + '/' + method, data=data, timeout=(4, 8), allow_redirects=False)
        payload = response.json()
        if not response.ok or not payload.get('ok'):
            raise ValueError('Telegram so‘rovi bajarilmadi')
        return payload['result']

@app.route('/telegram-bot', methods=['GET', 'POST'])
def tenant_telegram_settings():
    tenant_id = session.get('tenant_id')
    if not tenant_id or not session.get('logged_in'):
        return redirect(url_for('login'))
    pc = get_platform_connection()
    tenant = pc.execute('SELECT name FROM tenants WHERE id=?', (tenant_id,)).fetchone()
    if not tenant:
        pc.close(); return 'Kompaniya topilmadi.', 404
    saved = pc.execute('SELECT * FROM tenant_telegram WHERE tenant_id=?', (tenant_id,)).fetchone()
    if request.method == 'POST':
        action = (request.form.get('action') or 'connect').strip()
        if action == 'disconnect':
            if saved and saved['bot_token_enc']:
                try: _xa_settings_telegram_call(_decrypt_bot_token(saved['bot_token_enc']),'deleteWebhook',{})
                except Exception: pc.close(); return 'Telegram webhook uzilmadi; qayta urinib ko‘ring',503
            pc.execute("UPDATE tenant_telegram SET enabled=0, bot_token_enc='', bot_username='', updated_at=? WHERE tenant_id=?", (datetime.now().strftime('%Y-%m-%d %H:%M:%S'), tenant_id))
            pc.commit(); pc.close(); stop_tenant_bot(tenant_id)
            return redirect(url_for('tenant_telegram_settings'))
        token = (request.form.get('bot_token') or '').strip()
        if action in ('check', 'test_catalog', 'test_orders'):
            pc.close()
            if not saved or not saved['enabled'] or not saved['bot_token_enc']:
                return 'Avval botni ulang.', 400
            try:
                result = _xa_settings_telegram_call(_decrypt_bot_token(saved['bot_token_enc']), 'getMe' if action == 'check' else 'sendMessage', {} if action == 'check' else {'chat_id': saved['catalog_group_id' if action == 'test_catalog' else 'sex_group_id'], 'text': 'Xoji Aka — sinov xabari'})
                return redirect(url_for('tenant_telegram_settings', notice='Telegram sinovi muvaffaqiyatli.'))
            except Exception:
                return redirect(url_for('tenant_telegram_settings', notice='Telegram sinovi bajarilmadi. Bot huquqlari, ID va aloqani tekshiring.'))
        try:
            admin_tg_id = int(request.form.get('admin_tg_id') or 0)
            sex_group_id = int(request.form.get('sex_group_id') or 0)
            catalog_group_id = int(request.form.get('catalog_group_id') or 0)
        except ValueError:
            pc.close(); return 'Telegram ID maydonlariga faqat raqam kiriting.', 400
        if action == 'save':
            if not saved or not saved['enabled'] or not saved['bot_token_enc']:
                pc.close(); return 'Avval botni ulang.', 400
            if admin_tg_id <= 0:
                pc.close(); return 'Administrator ID sini kiriting.', 400
            pc.execute('UPDATE tenant_telegram SET admin_tg_id=?,sex_group_id=?,catalog_group_id=?,updated_at=? WHERE tenant_id=?', (admin_tg_id, sex_group_id, catalog_group_id, datetime.now().strftime('%Y-%m-%d %H:%M:%S'), tenant_id))
            pc.commit(); pc.close()
            return redirect(url_for('tenant_telegram_settings', notice='Sozlamalar saqlandi.'))
        if not token or not re.fullmatch(r'[0-9]+:[A-Za-z0-9_-]+', token) or len(token) < 30:
            pc.close(); return 'BotFather bergan to‘liq bot tokenini kiriting.', 400
        if admin_tg_id <= 0:
            pc.close(); return 'Bot administratori uchun shaxsiy Telegram ID kiriting.', 400
        try:
            # Tokenni saqlashdan oldin Telegram serverida tekshiramiz.
            me = _xa_settings_telegram_call(token, 'getMe', {})
            encrypted = _encrypt_bot_token(token)
            existing_bots = pc.execute('SELECT tenant_id,bot_token_enc FROM tenant_telegram WHERE enabled=1').fetchall()
            for existing in existing_bots:
                if existing['tenant_id'] != tenant_id and existing['bot_token_enc']:
                    try:
                        if hmac.compare_digest(_decrypt_bot_token(existing['bot_token_enc']), token):
                            pc.close(); return 'Bu Telegram bot boshqa kompaniyaga ulangan. Har bir kompaniya alohida bot ishlatishi kerak.', 409
                    except Exception:
                        continue
            start_tenant_bot(tenant_id, token)
            now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            pc.execute('''INSERT INTO tenant_telegram(tenant_id,bot_token_enc,bot_username,admin_tg_id,sex_group_id,catalog_group_id,enabled,updated_at)
              VALUES(?,?,?,?,?,?,1,?) ON CONFLICT(tenant_id) DO UPDATE SET bot_token_enc=excluded.bot_token_enc,bot_username=excluded.bot_username,
              admin_tg_id=excluded.admin_tg_id,sex_group_id=excluded.sex_group_id,catalog_group_id=excluded.catalog_group_id,enabled=1,updated_at=excluded.updated_at''',
              (tenant_id, encrypted, me.get('username') or '', admin_tg_id, sex_group_id, catalog_group_id, now))
            pc.commit(); pc.close()
            return redirect(url_for('tenant_telegram_settings'))
        except Exception as exc:
            pc.close()
            app.logger.warning('Telegram bot ulash xatosi (%s): %s', tenant_id, type(exc).__name__)
            return redirect(url_for('tenant_telegram_settings', notice='Bot ulanmagan. Token, server aloqasi va shifrlash sozlamalarini tekshiring.'))
    row = pc.execute('SELECT bot_username,admin_tg_id,sex_group_id,catalog_group_id,enabled,updated_at FROM tenant_telegram WHERE tenant_id=?', (tenant_id,)).fetchone()
    pc.close()
    connected = bool(row and row['enabled'])
    html = '''<!doctype html><html lang="uz"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Xoji Aka — Telegram bot</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet"><body style="background:#f3f6fb"><main class="container" style="max-width:760px;padding:24px 12px">
    <a href="/workspace#tab-dashboard" class="btn btn-outline-secondary mb-3">← Bosh panel</a><div class="card border-0 shadow-sm p-4"><h3>🤖 Telegram bot ulash</h3><p class="text-muted">Kompaniya: <b>'''+escape(tenant['name'])+'''</b></p>
    <div class="alert '''+('alert-success' if connected else 'alert-warning')+'''">'''+(('Ulangan: @'+escape(row['bot_username'] or 'bot')+' — bot ishlashi yoqilgan.' if connected else 'Hozircha Telegram bot ulanmagan.') )+'''</div>
    <div class="text-primary mb-2">'''+escape(request.args.get('notice','')[:250])+'''</div><ol><li>Telegram’da <b>@BotFather</b> orqali yangi bot yarating.</li><li>Bot tokenini oling va quyidagi maydonga kiriting.</li><li>Botga admin bo‘ladigan shaxsiy Telegram ID ni yozing.</li></ol>
    <form method="post"><label class="form-label">BotFather tokeni</label><input class="form-control mb-3" name="bot_token" type="password" autocomplete="off" placeholder="123456:ABC...">
    <label class="form-label">Bot administratori Telegram ID si</label><input class="form-control mb-3" name="admin_tg_id" type="number" min="1" value="'''+(str(row['admin_tg_id']) if row and row['admin_tg_id'] else '')+'''" required>
    <label class="form-label">Buyurtmalar guruhi ID si (ixtiyoriy)</label><input class="form-control mb-3" name="sex_group_id" type="number" value="'''+(str(row['sex_group_id']) if row and row['sex_group_id'] else '')+'''">
    <label class="form-label">Katalog guruhi ID si (ixtiyoriy)</label><input class="form-control mb-3" name="catalog_group_id" type="number" value="'''+(str(row['catalog_group_id']) if row and row['catalog_group_id'] else '')+'''">
    '''+('''<button name="action" value="save" class="btn btn-success w-100 mb-2">Sozlamalarni saqlash</button>''' if connected else '')+'''<button name="action" value="connect" class="btn btn-primary w-100">Botni ulash / tokenni almashtirish</button></form>'''+('''<hr><form method="post" class="d-grid gap-2 mb-3"><button name="action" value="check" class="btn btn-outline-primary">Botni tekshirish</button><button name="action" value="test_catalog" class="btn btn-outline-primary">Katalog guruhiga sinov xabari</button><button name="action" value="test_orders" class="btn btn-outline-primary">Buyurtmalar guruhiga sinov xabari</button></form><form method="post" onsubmit="return confirm('Botni uzmoqchimisiz?')"><input type="hidden" name="action" value="disconnect"><button class="btn btn-outline-danger w-100">Botni uzish</button></form>''' if connected else '')+'''
    <p class="small text-muted mt-3 mb-0">Token shifrlangan holda markaziy bazada saqlanadi. Har bir kompaniya boti faqat o‘z kompaniyasi ma’lumotlari bilan ishlaydi. Bot ishlashi uchun PythonAnywhere’da webhook ishlatiladi.</p></div></main></body></html>'''
    return html

@app.route('/xa-sales/login',methods=['GET','POST'])
def xa_sales_login():
    if request.method=='POST':
      u=(request.form.get('username') or '').strip(); p=request.form.get('password') or ''
      if XA_OWNER_PASSWORD and u==XA_OWNER_LOGIN and hmac.compare_digest(p,XA_OWNER_PASSWORD):
        session.clear(); session['xa_owner']=True; session['username']=u; session['role']='platform_owner'; return redirect(url_for('xa_sales_dashboard'))
      return 'Xoji Aka login yoki parol xato.',401
    return '<meta charset="utf-8"><h2>Xoji Aka — Platforma egasi</h2><form method="post"><input name="username" placeholder="Login"><input name="password" type="password" placeholder="Parol"><button>Kirish</button></form>'

@app.route('/xa-sales/logout')
def xa_sales_logout():
    session.clear(); return redirect(url_for('xa_sales_login'))

@app.route('/xa-sales',methods=['GET','POST'])
def xa_sales_dashboard():
    if not session.get('xa_owner'): return redirect('/xa-sales/login')
    if request.method!='GET': return 'Xoji Aka: yangi korxona yaratish o‘chirilgan',403
    return xa_page('<section><h2>Xoji Aka — tizim boshqaruvi</h2><p>Ichki korxona tizimi. Obuna va boshqa korxona yaratish o‘chirilgan.</p><div class="xa-owner-nav"><a href="/xoji-aka/">Korxona paneli</a><a href="/xa-sales/system">Tizim nazorati</a><a href="/xa-sales/backup-now">Zaxiralash</a><a href="/xa-sales/apk-versions">Agent APK versiyalari</a><a href="/xa-sales/delivery-versions">Ekspeditor APK versiyalari</a><a href="/xa-sales/logout">Chiqish</a></div></section>')

@app.route('/xa-sales/enter/<tenant_id>',methods=['POST'])
def xa_sales_enter_tenant(tenant_id):
    if not session.get('xa_owner'): return redirect(url_for('xa_sales_login'))
    pc=get_platform_connection(); row=pc.execute('SELECT id FROM tenants WHERE id=?',(tenant_id,)).fetchone(); pc.close()
    if not row: return 'Kompaniya topilmadi',404
    session['tenant_id']=tenant_id; session['logged_in']=True; session['username']='Xoji Aka egasi'; session['role']='platform_owner'; request.environ['xa.transfer']=tenant_id; return redirect(url_for('index'))

@app.route('/workspace', methods=['GET'], endpoint='index')
def operator_dashboard():
  tid = session.get('tenant_id')
  if not session.get('logged_in') or not tid: return redirect(url_for('login'))
  tenant = xa_tenant(tid)
  if not tenant: session.clear(); return redirect(url_for('login'))
  if not session.get('xa_owner') and not xa_active(tenant):
      return xa_page('<section><h2>{{name}} — Bosh panel</h2><p>Obuna faol emas. Ish modullari to‘lov tasdiqlangach ochiladi.</p><a href="/workspace">Bosh panel</a> · <a href="/logout">Chiqish</a></section><section>{{billing|safe}}</section>',name=tenant['name'],billing=tenant_subscription(embedded=True))
  default_day = datetime.now().strftime('%Y-%m-%d')
  start_date = request.args.get('start_date') or session.get('dashboard_start_date') or default_day
  end_date = request.args.get('end_date') or session.get('dashboard_end_date') or default_day
  session['dashboard_start_date'] = start_date
  session['dashboard_end_date'] = end_date

  conn = get_db_connection()
  ensure_catalog_weight_column(conn)
  shops = conn.execute('SELECT * FROM shops ORDER BY CASE WHEN COALESCE(debt,0)>0 THEN 0 ELSE 1 END, debt DESC, name').fetchall()
  products = conn.execute('SELECT * FROM products ORDER BY name').fetchall()
  users = conn.execute('SELECT * FROM users').fetchall()
  product_incomes_history = conn.execute('SELECT * FROM product_incomes ORDER BY id DESC LIMIT 50').fetchall()
  catalog_items = conn.execute('SELECT * FROM catalog_items ORDER BY (SELECT sort_order FROM catalog_categories WHERE name=catalog_items.category), COALESCE(sort_order, id), id').fetchall()
  catalog_categories = conn.execute('SELECT * FROM catalog_categories ORDER BY sort_order, name').fetchall()
  today_iso = datetime.now().strftime('%Y-%m-%d')
  month_start = datetime.now().strftime('%Y-%m-01')
  month_akb_count = conn.execute("SELECT COUNT(DISTINCT shop_id) FROM shop_visits WHERE substr(visit_date,1,10) BETWEEN ? AND ?", (month_start, today_iso)).fetchone()[0]
  total_okb_count = conn.execute('SELECT COUNT(*) FROM shops').fetchone()[0]
  month_agent_raw = conn.execute("SELECT COALESCE(agent_name,'Noma’lum') agent_name, COUNT(*) orders_count, COALESCE(SUM(total_sum),0) revenue FROM orders WHERE substr(date,1,10) BETWEEN ? AND ? AND COALESCE(status,'') NOT IN ('Bekor','Bekor qilindi') GROUP BY COALESCE(agent_name,'Noma’lum') ORDER BY revenue DESC", (month_start, today_iso)).fetchall()
  month_agent_rank_rows = [{'agent': r['agent_name'], 'orders_count': int(r['orders_count'] or 0), 'revenue': safe_number(r['revenue'])} for r in month_agent_raw]
  month_agent_orders_total = sum(r['orders_count'] for r in month_agent_rank_rows)
  month_agent_revenue_total = sum(r['revenue'] for r in month_agent_rank_rows)

  orders = conn.execute("SELECT * FROM orders WHERE substr(date, 1, 10) BETWEEN ? AND ? ORDER BY id DESC", (start_date, end_date)).fetchall()

  formatted_orders = []
  for o in orders:
    o_dict = dict(o)
    history = conn.execute('SELECT status, changed_at FROM order_status_history WHERE order_id = ? ORDER BY id', (o['id'],)).fetchall()
    o_dict['history'] = [dict(h) for h in history]
    paid_row = conn.execute('SELECT COALESCE(SUM(amount),0) AS paid FROM order_payments WHERE order_id=?', (o['id'],)).fetchone()
    o_dict['paid_amount'] = safe_number(paid_row['paid'] if paid_row else 0)
    o_dict['remaining_amount'] = max(0, safe_number(o['total_sum']) - o_dict['paid_amount'])
    formatted_orders.append(o_dict)

  daily_sum_res = conn.execute("SELECT SUM(total_sum) as s FROM orders WHERE substr(date, 1, 10) BETWEEN ? AND ? AND status != 'Bekor'", (start_date, end_date)).fetchone()
  daily_sum = daily_sum_res['s'] if daily_sum_res and daily_sum_res['s'] else 0

  incomes_list = conn.execute('SELECT * FROM incomes ORDER BY id DESC LIMIT 50').fetchall()
  expenses_list = conn.execute('SELECT * FROM expenses ORDER BY id DESC LIMIT 50').fetchall()
  advances_list = conn.execute('SELECT * FROM advances ORDER BY id DESC LIMIT 50').fetchall()
  staff_attendance_list = conn.execute('SELECT * FROM staff_attendance ORDER BY work_date DESC, worker_name LIMIT 100').fetchall()
  staff_payment_list = conn.execute('SELECT * FROM staff_payments ORDER BY payment_date DESC, id DESC LIMIT 100').fetchall()
  sex_workers = [u for u in users if 'sex' in (u['role'] or '').lower() and 'admin' not in (u['role'] or '').lower()]
  attendance_status_map = {
      r['worker_name']: r['status']
      for r in conn.execute('SELECT worker_name,status FROM staff_attendance WHERE work_date=?', (today_iso,)).fetchall()
  }


  inc_sum = conn.execute('SELECT SUM(amount) as s FROM incomes').fetchone()['s'] or 0
  exp_sum = conn.execute('SELECT SUM(amount) as s FROM expenses').fetchone()['s'] or 0
  adv_sum = conn.execute('SELECT SUM(amount) as s FROM advances').fetchone()['s'] or 0

  kassa_balance = inc_sum - (exp_sum + adv_sum)

  total_debt_res = conn.execute('SELECT SUM(debt) as s FROM shops').fetchone()
  total_debt = total_debt_res['s'] if total_debt_res and total_debt_res['s'] else 0

  agents_salary_data = []
  for u in users:
      if (u['role'] or '').lower() in ('agent','sex','agent,sex','ekspeditor','zavsklad'):
          u_dict = dict(u)
          agent_orders = conn.execute("SELECT items_text, total_sum FROM orders WHERE agent_name = ? AND status != 'Bekor'", (u['name'],)).fetchall() if 'agent' in (u['role'] or '') or 'sex' in (u['role'] or '') else []
          
          calculated_salary = 0
          for ao in agent_orders:
              for line in ao['items_text'].split('\n'):
                  if line.strip():
                      try:
                          parts = line.split(' - ')
                          p_name = parts[0].strip()
                          qty_part = parts[1].split('x')[0].strip()
                          qty = float(qty_part)
                          
                          prod_info = conn.execute("SELECT optom_price, agent_percent FROM products WHERE name = ?", (p_name,)).fetchone()
                          if prod_info:
                              p_price = prod_info['optom_price'] or 0
                              p_perc = prod_info['agent_percent'] or 5
                              item_total = p_price * qty
                              calculated_salary += (item_total * p_perc / 100)
                      except:
                          pass
          
          adv_res = conn.execute("SELECT SUM(amount) as s FROM advances WHERE worker_name = ?", (u['name'],)).fetchone()
          total_adv = adv_res['s'] if adv_res and adv_res['s'] else 0
          
          u_dict['advance_sum'] = total_adv
          u_dict['calculated_salary'] = calculated_salary
          manual_bonus = 0
          if str(u_dict.get('role', '')).lower() == 'agent':
              xa_pay_init(conn)
              bonus_row = conn.execute(
                  "SELECT COALESCE(SUM(amount), 0) AS total FROM xa_pay_awards WHERE agent_id = ? AND voided = 0",
                  (u_dict['tg_id'],)
              ).fetchone()
              manual_bonus = bonus_row['total'] or 0

          u_dict['manual_bonus'] = manual_bonus
          u_dict['calculated_salary'] = calculated_salary + manual_bonus
          u_dict['final_salary'] = calculated_salary + manual_bonus - total_adv
          agents_salary_data.append(u_dict)

  cat_data = conn.execute('SELECT category, SUM(stock * optom_price) as val FROM products GROUP BY category').fetchall()
  cat_table_data = []
  cat_chart_labels = []
  cat_chart_data = []
  colors = ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899']

  total_stock_val = sum([row['val'] for row in cat_data if row['val']]) or 1
  for idx, row in enumerate(cat_data):
    c_name = row['category'] if row['category'] else 'Boshqa'
    c_val = row['val'] if row['val'] else 0
    percent = round((c_val / total_stock_val) * 100, 1)
    color = colors[idx % len(colors)]
    cat_chart_labels.append(c_name)
    cat_chart_data.append(c_val)
    cat_table_data.append({'name': c_name, 'percent': percent, 'amount': c_val, 'color': color})

  # Bugungi savdo mahsulotlar kesimida va agentlar kesimida.
  today_sales = {}
  today_agent_qty = {}
  today_agent_products = {}
  today_agent_revenue = {}
  today_orders = conn.execute("SELECT agent_name, items_text, total_sum FROM orders WHERE substr(date,1,10)=? AND COALESCE(status,'') NOT IN ('Bekor','Bekor qilindi')", (today_iso,)).fetchall()
  for row in today_orders:
      agent = row['agent_name'] or 'Noma’lum'
      today_agent_revenue[agent] = today_agent_revenue.get(agent, 0.0) + safe_number(row['total_sum'])
      for item in parse_order_item_lines(row['items_text']):
          name, qty, amount = item['name'], item['qty'], item['amount']
          today_sales[name] = today_sales.get(name, 0.0) + amount
          today_agent_qty[agent] = today_agent_qty.get(agent, 0.0) + qty
          key = (agent, name)
          today_agent_products[key] = today_agent_products.get(key, 0.0) + qty
  today_sales_labels = list(today_sales.keys())
  today_sales_values = [round(v, 2) for v in today_sales.values()]
  today_sales_rows = [{'product': k, 'amount': v} for k, v in sorted(today_sales.items(), key=lambda x: x[1], reverse=True)]
  today_agent_labels = list(today_agent_qty.keys())
  today_agent_values = [round(v, 2) for v in today_agent_qty.values()]
  today_agent_rank_rows = sorted([{'agent': name, 'revenue': amount} for name, amount in today_agent_revenue.items()], key=lambda x: x['revenue'], reverse=True)
  today_agent_product_rows = [
      {'agent': a, 'product': p, 'qty': q}
      for (a, p), q in sorted(today_agent_products.items(), key=lambda x: (x[0][0].casefold(), x[0][1].casefold()))
  ]

  total_revenue_res = conn.execute("SELECT SUM(total_sum) as s FROM orders WHERE status != 'Bekor'").fetchone()
  total_revenue = total_revenue_res['s'] if total_revenue_res and total_revenue_res['s'] else 0

  # Sotilgan tovarlar tannarxini hisoblash (Total Cost of Goods Sold)
  all_valid_orders = conn.execute("SELECT id, items_text, cost_total FROM orders WHERE status != 'Bekor'").fetchall()
  total_cost = 0
  for ao in all_valid_orders:
      # Yangi buyurtmalar tannarxni buyurtma vaqtida saqlaydi. Eski buyurtmalar uchun
      # tarixiy tannarx mavjud bo'lmagani sababli amaldagi tannarxdan taxmin qilinadi.
      if ao['cost_total'] is not None:
          total_cost += safe_number(ao['cost_total'])
          continue
      for line in (ao['items_text'] or '').split('\n'):
          if line.strip():
              try:
                  parts = line.split(' - ')
                  p_name = parts[0].strip()
                  qty_part = parts[1].split('x')[0].strip().replace(',', '.')
                  qty = safe_number(qty_part)
                  prod_info = conn.execute("SELECT cost_price FROM products WHERE name = ?", (p_name,)).fetchone()
                  if prod_info:
                      total_cost += safe_number(prod_info['cost_price']) * qty
              except Exception:
                  pass

  # Sof foyda = Umumiy tushum - Sotilgan tovarlar tannarxi - Umumiy chiqimlar
  net_profit = total_revenue - total_cost - exp_sum

  stock_cost_value = 0.0
  stock_sale_value = 0.0
  stock_retail_value = 0.0
  product_margin_rows = []
  for prod in products:
      qty = safe_number(prod['stock'])
      cost = safe_number(prod['cost_price'])
      optom = safe_number(prod['optom_price'])
      chakana = safe_number(prod['chakana_price']) or optom
      stock_cost_value += qty * cost
      stock_sale_value += qty * optom
      stock_retail_value += qty * chakana
      optom_percent = ((optom - cost) / cost * 100) if cost > 0 else 0.0
      chakana_percent = ((chakana - cost) / cost * 100) if cost > 0 else 0.0
      product_margin_rows.append({'name': prod['name'], 'stock': qty, 'cost': cost, 'optom': optom, 'chakana': chakana, 'optom_percent': optom_percent, 'chakana_percent': chakana_percent})
  product_margin_rows.sort(key=lambda x: x['name'].casefold())

  visit_alerts = []
  for shop_row in shops:
      shop_dict = dict(shop_row)
      next_visit = (shop_dict.get('next_visit_date') or '').strip()
      if not next_visit:
          visit_status = 'Reja yo‘q'
      elif next_visit < today_iso:
          visit_status = 'Kechikkan'
      elif next_visit == today_iso:
          visit_status = 'Bugun'
      else:
          visit_status = 'Rejada'
      shop_dict['visit_status'] = visit_status
      visit_alerts.append(shop_dict)
  visit_priority = {'Kechikkan': 0, 'Bugun': 1, 'Reja yo‘q': 2, 'Rejada': 3}
  visit_alerts.sort(key=lambda x: (visit_priority.get(x['visit_status'], 4), x.get('next_visit_date') or '9999-99-99', (x.get('name') or '').casefold()))
  overdue_visits_count = sum(1 for v in visit_alerts if v['visit_status'] == 'Kechikkan')

  # Dashboard ichida tegishli bo‘limlarga joylanadigan qo‘shimcha modullar.
  dashboard_shop_crm = []
  for sh in shops:
      sh_orders = conn.execute("SELECT COUNT(*) n, COALESCE(SUM(total_sum),0) total FROM orders WHERE shop_name=? AND COALESCE(status,'') NOT IN ('Bekor','Bekor qilindi')", (sh['name'],)).fetchone()
      dashboard_shop_crm.append({'shop': sh, 'count': sh_orders['n'], 'turnover': sh_orders['total']})
  dashboard_shop_visits = conn.execute('SELECT * FROM shop_visits ORDER BY id DESC LIMIT 12').fetchall()
  dashboard_batches = conn.execute("SELECT * FROM stock_batches WHERE expiry_date!='' AND expiry_date<=? ORDER BY expiry_date LIMIT 30", ((datetime.now()+timedelta(days=30)).strftime('%Y-%m-%d'),)).fetchall()
  dashboard_low_products = [p for p in products if safe_number(p['min_stock']) > 0 and safe_number(p['stock']) <= safe_number(p['min_stock'])]
  # Katta qarz chegarasi PythonAnywhere .env orqali sozlanadi; standart 1 mln so'm.
  large_debt_threshold = safe_number(os.environ.get('LARGE_DEBT_THRESHOLD', '1000000'), 1000000, minimum=0)
  dashboard_large_debts = [dict(x) for x in conn.execute('SELECT id,name,debt FROM shops WHERE COALESCE(debt,0)>=? ORDER BY debt DESC LIMIT 30', (large_debt_threshold,)).fetchall()]
  dashboard_production = {}
  for pending_order in conn.execute("SELECT items_text FROM orders WHERE status IN ('Yangi','Tasdiqlandi','Tayyorlanmoqda')").fetchall():
      for pending_item in parse_order_item_lines(pending_order['items_text']):
          dashboard_production[pending_item['name']] = dashboard_production.get(pending_item['name'], 0) + pending_item['qty']
  dashboard_product_map = {p['name']: dict(p) for p in products}
  dashboard_alert_count = len(dashboard_low_products) + len(dashboard_batches) + overdue_visits_count + len(dashboard_large_debts)
  conn.close()

  return render_template_string(
      HTML_TEMPLATE,
      shops=shops,
      products=products,
      users=users,
      orders=formatted_orders,
      daily_sum=daily_sum,
      kassa_balance=kassa_balance,
      total_debt=total_debt,
      cat_table_data=cat_table_data,
      cat_chart_labels=cat_chart_labels,
      cat_chart_data=cat_chart_data,
      cat_chart_colors=colors[: len(cat_chart_labels)],
      today_sales_labels=today_sales_labels,
      today_sales_values=today_sales_values,
      today_sales_rows=today_sales_rows,
      today_agent_labels=today_agent_labels,
      today_agent_values=today_agent_values,
      today_agent_rank_rows=today_agent_rank_rows,
      today_agent_product_rows=today_agent_product_rows,
      month_akb_count=month_akb_count,
      total_okb_count=total_okb_count,
      month_agent_rank_rows=month_agent_rank_rows,
      month_agent_orders_total=month_agent_orders_total,
      month_agent_revenue_total=month_agent_revenue_total,
      dashboard_shop_crm=dashboard_shop_crm,
      dashboard_shop_visits=dashboard_shop_visits,
      dashboard_batches=dashboard_batches,
      dashboard_low_products=dashboard_low_products,
      dashboard_large_debts=dashboard_large_debts,
      large_debt_threshold=large_debt_threshold,
      dashboard_production=dashboard_production,
      dashboard_product_map=dashboard_product_map,
      dashboard_alert_count=dashboard_alert_count,
      overdue_visits_count=overdue_visits_count,
      total_revenue=total_revenue,
      total_cost=total_cost,
      total_expense=exp_sum,
      net_profit=net_profit,
      total_income=inc_sum,
      adv_sum=adv_sum,
      start_date=start_date,
      end_date=end_date,
      incomes_list=incomes_list,
      expenses_list=expenses_list,
      advances_list=advances_list,
      staff_attendance_list=staff_attendance_list,
      staff_payment_list=staff_payment_list,
      sex_workers=sex_workers,
      attendance_status_map=attendance_status_map,
      agents_salary_data=agents_salary_data,
      product_incomes_history=product_incomes_history,
      stock_cost_value=stock_cost_value,
      stock_sale_value=stock_sale_value,
      stock_retail_value=stock_retail_value,
      product_margin_rows=product_margin_rows,
      visit_alerts=visit_alerts,
      today_iso=today_iso,
      catalog_items=catalog_items,
      catalog_categories=catalog_categories,
  )



@app.route('/admin_mark_visit', methods=['POST'])
def admin_mark_visit():
    shop_id = int(safe_number(request.form.get('shop_id'), 0, minimum=1))
    interval = int(safe_number(request.form.get('interval_days'), 7, minimum=1, maximum=60))
    conn = get_db_connection()
    shop = conn.execute('SELECT * FROM shops WHERE id=?', (shop_id,)).fetchone()
    if not shop:
        conn.close()
        return 'Do‘kon topilmadi', 404
    now = datetime.now()
    stamp = now.strftime('%Y-%m-%d %H:%M')
    nxt = (now + timedelta(days=interval)).strftime('%Y-%m-%d')
    conn.execute('UPDATE shops SET last_visit=?, next_visit_date=? WHERE id=?', (stamp, nxt, shop_id))
    conn.execute('INSERT INTO shop_visits (shop_id, shop_name, agent_name, visit_date, next_visit_date, source) VALUES (?,?,?,?,?,?)',
                 (shop_id, shop['name'], current_actor(), stamp, nxt, 'admin'))
    log_audit(conn, 'Admin do‘kon tashrifini qayd etdi', 'shop', shop_id, f'keyingi tashrif={nxt}')
    conn.commit()
    conn.close()
    return redirect(url_for('index') + '#tab-reports')


@app.route('/shop_turnover/<int:shop_id>')
def shop_turnover(shop_id):
    start = request.args.get('start_date', datetime.now().strftime('%Y-01-01'))
    end = request.args.get('end_date', datetime.now().strftime('%Y-12-31'))
    conn = get_db_connection()
    shop = conn.execute('SELECT * FROM shops WHERE id=?', (shop_id,)).fetchone()
    if not shop:
        conn.close()
        return 'Do‘kon topilmadi', 404
    rows = conn.execute("SELECT * FROM orders WHERE shop_name=? AND substr(date,1,10) BETWEEN ? AND ? AND status!='Bekor' ORDER BY date,id", (shop['name'], start, end)).fetchall()
    total = sum(safe_number(r['total_sum']) for r in rows)
    conn.close()
    template = """<!doctype html><html lang="uz"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Do‘kon oboroti</title><link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet"><body class="bg-light"><main class="container py-4"><a href="/workspace#tab-dashboard" class="btn btn-outline-secondary btn-sm mb-3">Bosh panel</a><h3>{{ shop.name }} — Oborot</h3><form class="row g-2 my-3"><div class="col"><label>Dan</label><input type="date" class="form-control" name="start_date" value="{{ start }}"></div><div class="col"><label>Gacha</label><input type="date" class="form-control" name="end_date" value="{{ end }}"></div><div class="col-auto d-flex align-items-end"><button class="btn btn-primary">Qidirish</button></div></form><div class="alert alert-primary d-flex justify-content-between align-items-center flex-wrap gap-2"><span>Jami oborot: <b>{{ total|round|int }} so‘m</b> | Buyurtmalar: {{ rows|length }} ta</span><a class="btn btn-success btn-sm" href="/shop_turnover/{{ shop.id }}/excel?start_date={{ start }}&end_date={{ end }}">Excelga yuklash</a></div><div class="table-responsive"><table class="table table-sm table-striped bg-white"><thead><tr><th>Sana</th><th>Buyurtma</th><th>Agent</th><th>Mahsulotlar</th><th>Summa</th><th>Status</th></tr></thead><tbody>{% for r in rows %}<tr><td>{{ r.date }}</td><td>#{{ r.id }}</td><td>{{ r.agent_name }}</td><td><pre class="mb-0">{{ r.items_text }}</pre></td><td>{{ r.total_sum }}</td><td>{{ r.status }}</td></tr>{% else %}<tr><td colspan="6">Tanlangan davrda buyurtma yo‘q.</td></tr>{% endfor %}</tbody></table></div></main></body></html>"""
    return render_template_string(template, shop=shop, rows=rows, total=total, start=start, end=end)


@app.route('/shop_turnover/<int:shop_id>/excel')
def shop_turnover_excel(shop_id):
    start = request.args.get('start_date', datetime.now().strftime('%Y-01-01'))
    end = request.args.get('end_date', datetime.now().strftime('%Y-12-31'))
    conn = get_db_connection()
    shop = conn.execute('SELECT * FROM shops WHERE id=?', (shop_id,)).fetchone()
    if not shop:
        conn.close()
        return 'Do‘kon topilmadi', 404
    rows = conn.execute("SELECT * FROM orders WHERE shop_name=? AND substr(date,1,10) BETWEEN ? AND ? AND status!='Bekor' ORDER BY date,id", (shop['name'], start, end)).fetchall()
    conn.close()
    output = io.BytesIO()
    wb = Workbook()
    ws = wb.active
    ws.title = 'Do‘kon oboroti'
    ws.append(['Xoji Aka — DO‘KON OBOROTI'])
    ws.append(["Do‘kon", shop['name']])
    ws.append(['Davr', f'{start} — {end}'])
    ws.append([])
    headers = ['№', 'Sana', 'Buyurtma №', 'Agent', 'Mahsulotlar', 'Summa (so‘m)', 'Status']
    ws.append(headers)
    total = 0.0
    for idx, row in enumerate(rows, 1):
        ws.append([idx, row['date'], row['id'], row['agent_name'], row['items_text'], safe_number(row['total_sum']), row['status']])
        total += safe_number(row['total_sum'])
    ws.append([])
    ws.append(['', '', '', '', 'JAMI OBOROT', total, ''])
    header_row = 5
    for cell in ws[header_row]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='1F4E78')
        cell.alignment = Alignment(horizontal='center', vertical='center')
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            cell.alignment = Alignment(vertical='top', wrap_text=True)
    for col, width in {'A':7,'B':20,'C':13,'D':22,'E':55,'F':18,'G':16}.items():
        ws.column_dimensions[col].width = width
    for r in range(6, ws.max_row):
        ws.cell(r,6).number_format = '#,##0'
    ws.freeze_panes = 'A6'
    ws.auto_filter.ref = f'A5:G{5+len(rows)}'
    wb.save(output)
    output.seek(0)
    safe_shop = re.sub(r'[^A-Za-z0-9_-]+', '_', shop['name']).strip('_') or f'shop_{shop_id}'
    return send_file(output, as_attachment=True, download_name=f'Oborot_{safe_shop}_{start}_{end}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/edit_income/<int:record_id>', methods=['POST'])
def edit_income(record_id):
    source=request.form.get('source','').strip()
    amount=safe_number(request.form.get('amount'), minimum=0)
    if not source or amount<=0: return 'Manba va musbat summa kiriting.',400
    conn=get_db_connection()
    old=conn.execute('SELECT source,amount FROM incomes WHERE id=?',(record_id,)).fetchone()
    if not old: conn.close(); return 'Kirim yozuvi topilmadi.',404
    conn.execute('UPDATE incomes SET source=?, amount=? WHERE id=?',(source,amount,record_id))
    log_audit(conn,'Kassa kirimi tahrirlandi','income',record_id,f"Eski: manba={old['source']}; summa={safe_number(old['amount']):.0f}. Yangi: manba={source}; summa={amount:.0f}")
    conn.commit(); conn.close()
    return redirect(url_for('index')+'#tab-kassa')


@app.route('/edit_expense/<int:record_id>', methods=['POST'])
def edit_expense(record_id):
    reason=request.form.get('reason','').strip()
    amount=safe_number(request.form.get('amount'), minimum=0)
    if not reason or amount<=0: return 'Sabab va musbat summa kiriting.',400
    conn=get_db_connection()
    old=conn.execute('SELECT reason,amount FROM expenses WHERE id=?',(record_id,)).fetchone()
    if not old: conn.close(); return 'Xarajat yozuvi topilmadi.',404
    conn.execute('UPDATE expenses SET reason=?, amount=? WHERE id=?',(reason,amount,record_id))
    log_audit(conn,'Xarajat tahrirlandi','expense',record_id,f"Eski: sabab={old['reason']}; summa={safe_number(old['amount']):.0f}. Yangi: sabab={reason}; summa={amount:.0f}")
    conn.commit(); conn.close()
    return redirect(url_for('index')+'#tab-kassa')


@app.route('/delete_income/<int:record_id>', methods=['POST'])
def delete_income(record_id):
    conn=get_db_connection(); old=conn.execute('SELECT source,amount FROM incomes WHERE id=?',(record_id,)).fetchone()
    if old: log_audit(conn,'Kassa kirimi o‘chirildi','income',record_id,f"manba={old['source']}; summa={safe_number(old['amount']):.0f}")
    conn.execute('DELETE FROM incomes WHERE id=?',(record_id,)); conn.commit(); conn.close()
    return redirect(url_for('index')+'#tab-kassa')


@app.route('/delete_expense/<int:record_id>', methods=['POST'])
def delete_expense(record_id):
    conn=get_db_connection(); old=conn.execute('SELECT reason,amount FROM expenses WHERE id=?',(record_id,)).fetchone()
    if old: log_audit(conn,'Xarajat o‘chirildi','expense',record_id,f"sabab={old['reason']}; summa={safe_number(old['amount']):.0f}")
    conn.execute('DELETE FROM expenses WHERE id=?',(record_id,)); conn.commit(); conn.close()
    return redirect(url_for('index')+'#tab-kassa')


@app.route('/attendance', methods=['POST'])
def save_attendance():
    day = request.form.get('work_date') or datetime.now().strftime('%Y-%m-%d')
    note = request.form.get('note', '').strip()
    workers = [x.strip() for x in request.form.getlist('worker_names') if x.strip()]
    present = set(x.strip() for x in request.form.getlist('present_workers') if x.strip())
    conn = get_db_connection()

    # Eski bitta xodimlik forma ham orqaga moslik uchun ishlayveradi.
    legacy_worker = request.form.get('worker_name', '').strip()
    if not workers and legacy_worker:
        workers = [legacy_worker]
        if request.form.get('status', 'Keldi') == 'Keldi':
            present.add(legacy_worker)

    if not workers:
        conn.close()
        return 'Davomat uchun xodimlar ro‘yxati bo‘sh.', 400

    saved = 0
    for idx, worker in enumerate(workers):
        status = 'Keldi' if worker in present else 'Kelmadi'
        pay = safe_number(request.form.get(f'daily_pay_{idx}', request.form.get('daily_pay', 0)), minimum=0)
        sql = """INSERT INTO staff_attendance(worker_name,work_date,status,daily_pay,note)
                 VALUES(?,?,?,?,?)
                 ON CONFLICT(worker_name,work_date) DO UPDATE SET
                 status=excluded.status,daily_pay=excluded.daily_pay,note=excluded.note"""
        conn.execute(sql, (worker, day, status, pay, note))
        if status == 'Keldi' and pay > 0:
            exists = conn.execute("SELECT id FROM staff_payments WHERE worker_name=? AND payment_date=? AND payment_type='Kunlik' AND note LIKE ?", (worker, day, '%Davomat%')).fetchone()
            if exists:
                conn.execute('UPDATE staff_payments SET amount=?, note=? WHERE id=?', (pay, (note + ' | Davomat').strip(' |'), exists['id']))
            else:
                conn.execute('INSERT INTO staff_payments(worker_name,amount,payment_type,payment_date,note) VALUES(?,?,?,?,?)', (worker, pay, 'Kunlik', day, (note + ' | Davomat').strip(' |')))
        elif status != 'Keldi':
            conn.execute("DELETE FROM staff_payments WHERE worker_name=? AND payment_date=? AND payment_type='Kunlik' AND note LIKE ?", (worker, day, '%Davomat%'))
        log_audit(conn, 'Sex xodimi davomat qaydi', 'staff', worker, f'{day}; {status}; kunlik={pay}')
        saved += 1
    conn.commit()
    conn.close()
    return redirect(url_for('index') + '#tab-agents')


@app.route('/staff_payment', methods=['POST'])
def add_staff_payment():
    worker=request.form.get('worker_name','').strip()
    amount=safe_number(request.form.get('amount'), minimum=0)
    kind=request.form.get('payment_type','Oylik')
    day=request.form.get('payment_date') or datetime.now().strftime('%Y-%m-%d')
    note=request.form.get('note','').strip()
    if not worker or amount<=0: return 'Xodim va musbat summa kiriting.',400
    conn=get_db_connection()
    conn.execute('INSERT INTO staff_payments(worker_name,amount,payment_type,payment_date,note) VALUES(?,?,?,?,?)',(worker,amount,kind,day,note))
    conn.commit(); conn.close()
    return redirect(url_for('index')+'#tab-agents')

@app.route('/healthz')
def healthz():
  return {'ok': True, 'service': 'Xoji Aka', 'routes': ['/', '/agent_app/<tg_id>', '/staff_app/<tg_id>']}


@app.route('/catalog-image/<path:filename>')
def catalog_image(filename):
  # ImageKit URL bo‘lsa, to‘g‘ridan-to‘g‘ri shu rasmga yo‘naltiramiz.
  if filename.startswith('https://') or filename.startswith('http://'):
    return redirect(filename)

  # Eski, mahalliy papkada saqlangan rasmlar ham ishlashda davom etadi.
  return send_from_directory(
      CATALOG_UPLOAD_FOLDER,
      os.path.basename(filename)
  )



AGENT_CATALOG_TEMPLATE = """
<!DOCTYPE html>
<html lang="uz">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Xoji Aka — Mahsulotlar katalogi</title>
<style>
:root{color-scheme:light;--ink:#172033;--muted:#687386;--accent:#13795b;--line:#e5eaf0}
*{box-sizing:border-box}body{margin:0;background:#f3f6fa;color:var(--ink);font-family:Arial,sans-serif}
.wrap{width:100%;max-width:1600px;margin:0 auto;padding:clamp(8px,2vw,24px)}.top{display:flex;align-items:center;justify-content:space-between;gap:12px;background:#123d35;color:white;padding:16px 18px;border-radius:18px;margin-bottom:16px}
.top h1{font-size:19px;margin:0}.top small{opacity:.8}.counter{font-size:13px;background:#ffffff22;padding:7px 11px;border-radius:20px;white-space:nowrap}
.stage{background:white;border:1px solid var(--line);border-radius:22px;overflow:hidden;box-shadow:0 8px 28px #14213d0d}
.slide{display:none}.slide.active{display:grid;grid-template-columns:minmax(0,1.7fr) minmax(260px,.7fr);min-height:min(76vh,900px)}
.photo{background:#eef2f6;display:flex;align-items:center;justify-content:center;min-height:65vh;padding:8px}.photo img{display:block;width:100%;height:100%;max-height:78vh;object-fit:contain;border-radius:12px}
.info{padding:clamp(16px,3vw,38px);display:flex;flex-direction:column;justify-content:center;gap:12px}.category{color:var(--accent);font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:.06em}
.name{font-size:25px;line-height:1.2;font-weight:800;margin:0}.price{font-size:25px;color:var(--accent);font-weight:800}.weight{display:inline-block;background:#edf6f2;color:#145b45;border-radius:10px;padding:9px 12px;font-weight:700;width:max-content}.desc{font-size:14px;line-height:1.5;color:var(--muted);white-space:pre-wrap}
.controls{display:flex;align-items:center;justify-content:center;gap:14px;padding:15px}.nav{border:0;background:#123d35;color:white;border-radius:12px;padding:12px 18px;font-size:15px;font-weight:700;cursor:pointer}.nav:disabled{opacity:.35;cursor:default}.dots{display:flex;justify-content:center;gap:6px;flex-wrap:wrap;padding:0 14px 16px}.dot{width:7px;height:7px;border:0;border-radius:50%;background:#cbd5e1;padding:0}.dot.active{background:var(--accent);width:20px;border-radius:10px}.empty{padding:40px;text-align:center;color:var(--muted)}
@media(max-width:760px){.wrap{padding:6px}.slide.active{grid-template-columns:1fr;min-height:0}.photo{min-height:48vh;height:54vh;max-height:650px}.photo img{max-height:100%}.info{padding:17px 18px;gap:8px}.name{font-size:21px}.price{font-size:22px}.top{padding:13px 14px}.nav{padding:11px 14px}}
</style>
</head>
<body><main class="wrap">
<header class="top"><div><h1>🖼 Xoji Aka KATALOGI</h1><small>Mahsulotlarni slayd qilib ko‘ring</small></div><div class="counter" id="counter">0 / 0</div></header>
{% if order_action_url %}
<section class="stage" style="padding:14px;margin-bottom:14px">
  <form id="catalogOrderForm" method="POST" action="{{ order_action_url }}">
    <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:10px">
      <label>Do‘konni tanlang<select name="shop_name" required style="display:block;width:100%;padding:10px;border:1px solid #d5dce5;border-radius:10px"><option value="">Do‘kon...</option>{% for sh in shops %}<option value="{{ sh['name'] }}">{{ sh['name'] }}</option>{% endfor %}</select></label>
      <label>Narx turi<select name="price_type" style="display:block;width:100%;padding:10px;border:1px solid #d5dce5;border-radius:10px"><option value="optom">Optom</option><option value="chakana">Chakana</option></select></label>
      <label>Izoh<input name="comment" placeholder="Buyurtma izohi (ixtiyoriy)" style="display:block;width:100%;padding:10px;border:1px solid #d5dce5;border-radius:10px"></label>
    </div>
    <div id="catalogBasket" style="margin-top:10px;font-weight:700">🛒 Savatcha: 0 ta mahsulot</div>
    <div id="catalogHiddenInputs"></div>
    <button id="catalogSubmit" type="submit" class="nav" style="width:100%;margin-top:10px" disabled>✅ Savatchadagi mahsulotlarni buyurtmaga yuborish</button>
  </form>
</section>
{% endif %}
{% if items %}
<section class="stage catalog-stage" aria-label="Mahsulotlar karuseli">
{% for item in items %}
<article class="slide {% if loop.first %}active{% endif %}" data-index="{{ loop.index0 }}">
<div class="photo">{% if item['image_filename'] %}<img src="{{ item['image_src'] }}" alt="{{ item['name'] }}" loading="eager">{% else %}<div class="empty">Rasm mavjud emas</div>{% endif %}</div>
<div class="info"><div class="category">{{ item['category'] or 'Boshqa' }}</div><h2 class="name">{{ item['name'] }}</h2><div class="price">{{ '{:,.0f}'.format(item['price'] or 0) }} so‘m</div>{% if item['weight'] %}<div class="weight">⚖️ {{ item['weight'] }}</div>{% endif %}{% if item['description'] %}<div class="desc">{{ item['description'] }}</div>{% endif %}{% if order_action_url %}<div style="display:flex;gap:8px;align-items:center;margin-top:10px"><input id="qty-{{ loop.index0 }}" type="number" min="0.01" step="any" value="1" style="width:100px;padding:10px;border:1px solid #d5dce5;border-radius:10px"><button type="button" class="nav" onclick='addCatalogBasket({{ item["order_product_name"]|tojson }},document.getElementById("qty-{{ loop.index0 }}").value,this)'>🛒 Savatchaga qo‘shish</button></div>{% endif %}</div>
</article>
{% endfor %}
</section>
<div class="controls"><button class="nav" id="prev" type="button">‹ Oldingi</button><span id="currentLabel">1 / {{ items|length }}</span><button class="nav" id="next" type="button">Keyingi ›</button></div>
<div class="dots" id="dots">{% for item in items %}<button type="button" class="dot {% if loop.first %}active{% endif %}" aria-label="{{ loop.index }}-mahsulot" data-go="{{ loop.index0 }}"></button>{% endfor %}</div>
{% else %}<div class="stage empty">Katalogga hozircha mahsulot joylanmagan.</div>{% endif %}
</main>
<script>
const catalogBasket = {};
function addCatalogBasket(name, rawQty, button) {
  if (button && button.disabled) return;
  const qty = Number(rawQty);
  if (!Number.isFinite(qty) || qty <= 0) { alert('Miqdorni to‘g‘ri kiriting'); return; }
  catalogBasket[name] = (catalogBasket[name] || 0) + qty;
  if (button) { const oldText=button.textContent; button.disabled=true; button.textContent='✓ Qo‘shildi'; setTimeout(()=>{button.disabled=false;button.textContent=oldText;},900); }
  const hidden = document.getElementById('catalogHiddenInputs');
  if (!hidden) return;
  hidden.replaceChildren();
  Object.entries(catalogBasket).forEach(([n,q]) => {
    const nameInput=document.createElement('input'); nameInput.type='hidden'; nameInput.name='product_name'; nameInput.value=n;
    const qtyInput=document.createElement('input'); qtyInput.type='hidden'; qtyInput.name='qty'; qtyInput.value=String(q);
    hidden.append(nameInput,qtyInput);
  });
  const count = Object.keys(catalogBasket).length;
  document.getElementById('catalogSubmit').disabled = count === 0;
  document.getElementById('catalogBasket').textContent = '✓ Savatchaga qo‘shildi! 🛒 '+count+' xil mahsulot, jami '+Object.values(catalogBasket).reduce((a,b)=>a+b,0)+' dona/kg';
}
const catalogOrderForm=document.getElementById('catalogOrderForm');
if(catalogOrderForm){catalogOrderForm.addEventListener('submit',function(e){const btn=document.getElementById('catalogSubmit');if(btn.disabled){e.preventDefault();return;}btn.disabled=true;btn.textContent='⏳ Buyurtma yuborilmoqda...';});}
(function(){const slides=[...document.querySelectorAll('.slide')];if(!slides.length)return;let index=0;const counter=document.getElementById('counter'),label=document.getElementById('currentLabel'),dots=[...document.querySelectorAll('.dot')],prev=document.getElementById('prev'),next=document.getElementById('next');
function show(n){index=(n+slides.length)%slides.length;slides.forEach((s,i)=>s.classList.toggle('active',i===index));dots.forEach((d,i)=>d.classList.toggle('active',i===index));counter.textContent=(index+1)+' / '+slides.length;label.textContent=(index+1)+' / '+slides.length;prev.disabled=slides.length<2;next.disabled=slides.length<2;}
prev.addEventListener('click',()=>show(index-1));next.addEventListener('click',()=>show(index+1));dots.forEach(d=>d.addEventListener('click',()=>show(Number(d.dataset.go))));let x0=null;document.querySelector('.catalog-stage').addEventListener('touchstart',e=>{x0=e.changedTouches[0].clientX},{passive:true});document.querySelector('.catalog-stage').addEventListener('touchend',e=>{if(x0===null)return;let dx=e.changedTouches[0].clientX-x0;if(Math.abs(dx)>45)show(index+(dx<0?1:-1));x0=null},{passive:true});document.addEventListener('keydown',e=>{if(e.key==='ArrowRight')show(index+1);if(e.key==='ArrowLeft')show(index-1)});show(0);})();
</script></body></html>
"""

@app.route('/agent_catalog/<int:tg_id>')
def agent_catalog_webapp(tg_id):
    if not verify_staff_link(tg_id):
        return 'Katalog havolasi eskirgan. Telegram botdan katalogni qayta oching.', 403
    conn = get_db_connection()
    ensure_catalog_weight_column(conn)
    user = conn.execute('SELECT name, role, territory FROM users WHERE tg_id=?', (tg_id,)).fetchone()
    if not user or not any(r in (user['role'] or '').casefold() for r in ('agent', 'admin')):
        conn.close()
        return 'Bu katalog faqat agentlar uchun.', 403
    rows = conn.execute('SELECT id,name,category,price,weight,description,image_filename,sort_order,product_id FROM catalog_items WHERE active=1 ORDER BY (SELECT sort_order FROM catalog_categories WHERE name=catalog_items.category), COALESCE(sort_order,id), id').fetchall()
    shops=[]
    order_action_url=None
    if 'agent' in (user['role'] or '').casefold() and 'admin' not in (user['role'] or '').casefold():
        if user['territory']:
            shops=conn.execute("SELECT id,name,region FROM shops WHERE xa_active_flag=1 AND (territory=? OR territory='') ORDER BY name",(user['territory'],)).fetchall()
        else:
            shops=conn.execute("SELECT id,name,region FROM shops WHERE xa_active_flag=1 ORDER BY name").fetchall()
        order_action_url=url_for('agent_webapp',tg_id=tg_id,tenant=request.args.get('tenant'),ts=request.args.get('ts'),sig=request.args.get('sig'))
    items=[]
    for row in rows:
        item=dict(row)
        linked=conn.execute('SELECT name FROM products WHERE xa_active_flag=1 AND id=?',(item.get('product_id'),)).fetchone() if item.get('product_id') else None
        if item.get('product_id') and not linked: continue
        item['order_product_name']=linked['name'] if linked else item['name']
        image_value=item.get('image_filename') or ''
        if image_value.startswith(('http://','https://')):
            item['image_src']=xa_catalog_image_url(image_value)
        elif image_value:
            item['image_src']=url_for('catalog_image', filename=os.path.basename(image_value))
        else:
            item['image_src']=''
        # Eski katalog yozuvlarida alohida og‘irlik bo‘lmasa, izohda ko‘rsatilgan bo‘lsa o‘sha matnni qoldiramiz.
        if not item.get('weight'):
            item['weight']=''
        items.append(item)
    conn.close()
    return render_template_string(AGENT_CATALOG_TEMPLATE, items=items, agent_name=user['name'], order_action_url=order_action_url, shops=shops)



@app.route('/catalog_add', methods=['POST'])
def catalog_add():
    name = (request.form.get('name') or '').strip()
    category = (request.form.get('category') or 'Boshqa').strip()
    description = (request.form.get('description') or '').strip()
    weight = (request.form.get('weight') or '').strip()
    price = safe_number(request.form.get('price'), -1)
    sort_order = int(safe_number(request.form.get('sort_order'), 0, minimum=0))
    product_id = int(safe_number(request.form.get('product_id'), 0, minimum=0)) or None
    image = request.files.get('image')

    if (
        not name
        or price < 0
        or not image
        or not image.filename
        or not allowed_catalog_file(image.filename)
    ):
        return 'Mahsulot nomi, kategoriya, to‘g‘ri narx va JPG/PNG/WEBP rasm kiriting.', 400

    conn = None
    try:
        image_url = imagekitga_yuklash(image)

        conn = get_db_connection()
        ensure_catalog_weight_column(conn)
        if sort_order <= 0:
            sort_order = int(conn.execute(
                'SELECT COALESCE(MAX(sort_order),0)+1 FROM catalog_items WHERE category=?',
                (category,)
            ).fetchone()[0] or 1)
        conn.execute(
            '''INSERT INTO catalog_items
            (name, category, price, weight, description, image_filename, active, created_at, sort_order, product_id)
            VALUES (?, ?, ?, ?, ?, ?, 1, ?, ?, ?)''',
            (
                name,
                category,
                price,
                weight,
                description,
                image_url,
                datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                sort_order or 999999,
                product_id
            )
        )
        conn.execute("INSERT OR IGNORE INTO catalog_categories(name, sort_order) VALUES (?, (SELECT COALESCE(MAX(sort_order),0)+1 FROM catalog_categories))", (category,))
        log_audit(
            conn,
            'Katalogga mahsulot qo‘shildi',
            'catalog',
            image_url,
            f'nomi={name}; kategoriya={category}; og‘irligi={weight}; narx={price}'
        )

        conn.commit()
        return redirect(url_for('index')+'#tab-catalog')

    except Exception:
        if conn is not None:
            conn.rollback()
        app.logger.exception('Katalog rasmi yuklashda xato')
        return 'Rasmni yuklashda xatolik yuz berdi. PythonAnywhere loglarini tekshiring.', 500

    finally:
        if conn is not None:
            conn.close()


@app.route('/catalog_delete/<int:item_id>', methods=['POST'])
def catalog_delete(item_id):
  conn = get_db_connection()
  item = conn.execute('SELECT image_filename, name FROM catalog_items WHERE id = ?', (item_id,)).fetchone()
  if item:
    conn.execute('DELETE FROM catalog_items WHERE id = ?', (item_id,))
    log_audit(conn, 'Katalog mahsuloti o‘chirildi', 'catalog', item_id, item['name'])
    conn.commit()
  conn.close()
  if item and item['image_filename']:
    stored_image = item['image_filename']
    # Faqat eski mahalliy fayllarni o'chiramiz.
    # ImageKit URL'lariga tegmaymiz.
    if not stored_image.startswith(('https://', 'http://')):
      try:
        os.remove(
          os.path.join(
            CATALOG_UPLOAD_FOLDER,
            os.path.basename(stored_image)
          )
        )
      except OSError:
        pass
  return redirect(url_for('index'))


@app.route('/catalog', methods=['GET'])
def public_catalog():
    """Do‘konchilar va guruh a’zolari uchun ochiq katalog havolasi."""
    public_tenant_id = (request.args.get('tenant') or '').strip()
    if public_tenant_id:
        pc = get_platform_connection()
        public_tenant = pc.execute('SELECT status FROM tenants WHERE id=?', (public_tenant_id,)).fetchone()
        pc.close()
        if not public_tenant or public_tenant['status'] != 'active':
            return 'Katalog topilmadi yoki kompaniya faol emas.', 404
        from flask import g
        g.xa_public_tenant = public_tenant_id
    conn = get_db_connection()
    ensure_catalog_weight_column(conn)
    rows = conn.execute("""SELECT id,name,category,price,weight,description,image_filename,sort_order,product_id
        FROM catalog_items WHERE active=1
        ORDER BY (SELECT sort_order FROM catalog_categories WHERE name=catalog_items.category),
                 COALESCE(sort_order,id), id""").fetchall()
    conn.close()
    items=[]
    for row in rows:
        item=dict(row)
        value=item.get('image_filename') or ''
        if value.startswith(('http://','https://')):
            item['image_src']=xa_catalog_image_url(value)
        elif value:
            item['image_src']=url_for('catalog_image', filename=os.path.basename(value))
        else:
            item['image_src']=''
        items.append(item)
    return render_template_string(AGENT_CATALOG_TEMPLATE, items=items, agent_name='Do‘konchilar uchun', order_action_url=None, shops=[])

@app.route('/catalog_update/<int:item_id>', methods=['POST'])
def catalog_update(item_id):
    name=(request.form.get('name') or '').strip()
    category=(request.form.get('category') or 'Boshqa').strip()
    description=(request.form.get('description') or '').strip()
    weight=(request.form.get('weight') or '').strip()
    price=safe_number(request.form.get('price'), -1)
    sort_order=int(safe_number(request.form.get('sort_order'), 999999, minimum=0))
    product_id=int(safe_number(request.form.get('product_id'),0,minimum=0)) or None
    image=request.files.get('image')
    if not name or not category or price < 0:
        return 'Mahsulot nomi, kategoriya va narxni to‘g‘ri kiriting.', 400
    conn=get_db_connection()
    row=conn.execute('SELECT image_filename FROM catalog_items WHERE id=?',(item_id,)).fetchone()
    if not row:
        conn.close()
        return 'Katalog mahsuloti topilmadi.',404
    if sort_order <= 0:
        sort_order=int(conn.execute('SELECT COALESCE(MAX(sort_order),0)+1 FROM catalog_items WHERE category=? AND id<>?',(category,item_id)).fetchone()[0] or item_id)
    image_url=row['image_filename'] or ''
    try:
        if image and image.filename:
            if not allowed_catalog_file(image.filename):
                conn.close()
                return 'Faqat JPG, JPEG, PNG yoki WEBP rasm mumkin.',400
            image_url=imagekitga_yuklash(image)
        conn.execute("""UPDATE catalog_items SET name=?,category=?,price=?,weight=?,description=?,
            image_filename=?,sort_order=?,product_id=? WHERE id=?""",
            (name,category,price,weight,description,image_url,sort_order or item_id,product_id,item_id))
        conn.execute("INSERT OR IGNORE INTO catalog_categories(name,sort_order) VALUES (?,(SELECT COALESCE(MAX(sort_order),0)+1 FROM catalog_categories))",(category,))
        log_audit(conn,'Katalog mahsuloti tahrirlandi','catalog',item_id,
                  f'nomi={name}; kategoriya={category}; narx={price}; tartib={sort_order}')
        conn.commit()
    except Exception:
        conn.rollback()
        app.logger.exception('Katalog mahsulotini tahrirlashda xato')
        conn.close()
        return 'Katalogni saqlashda xatolik. PythonAnywhere loglarini tekshiring.',500
    conn.close()
    return redirect(url_for('index')+'#tab-catalog')

@app.route('/catalog_move/<int:item_id>', methods=['POST'])
def catalog_move(item_id):
    direction=request.form.get('direction','')
    conn=get_db_connection()
    item=conn.execute('SELECT id,category,COALESCE(sort_order,id) AS pos FROM catalog_items WHERE id=?',(item_id,)).fetchone()
    if not item:
        conn.close()
        return 'Mahsulot topilmadi.',404
    op='<' if direction=='up' else '>' if direction=='down' else None
    if not op:
        conn.close()
        return 'Noto‘g‘ri yo‘nalish.',400
    neighbor=conn.execute(f"""SELECT id,COALESCE(sort_order,id) AS pos FROM catalog_items
        WHERE category=? AND COALESCE(sort_order,id) {op} ?
        ORDER BY COALESCE(sort_order,id) {'DESC' if direction=='up' else 'ASC'},id
        LIMIT 1""",(item['category'],item['pos'])).fetchone()
    if neighbor:
        conn.execute('UPDATE catalog_items SET sort_order=? WHERE id=?',(neighbor['pos'],item_id))
        conn.execute('UPDATE catalog_items SET sort_order=? WHERE id=?',(item['pos'],neighbor['id']))
        conn.commit()
    conn.close()
    return redirect(url_for('index')+'#tab-catalog')

@app.route('/catalog_category_move', methods=['POST'])
def catalog_category_move():
    name=(request.form.get('category') or '').strip()
    direction=request.form.get('direction','')
    if direction not in ('up','down') or not name:
        return 'Noto‘g‘ri kategoriya yoki yo‘nalish.',400
    conn=get_db_connection()
    item=conn.execute('SELECT id,sort_order FROM catalog_categories WHERE name=?',(name,)).fetchone()
    if item:
        op='<' if direction=='up' else '>'
        neighbor=conn.execute(f"SELECT id,sort_order FROM catalog_categories WHERE sort_order {op} ? ORDER BY sort_order {'DESC' if direction=='up' else 'ASC'} LIMIT 1",(item['sort_order'],)).fetchone()
        if neighbor:
            conn.execute('UPDATE catalog_categories SET sort_order=? WHERE id=?',(neighbor['sort_order'],item['id']))
            conn.execute('UPDATE catalog_categories SET sort_order=? WHERE id=?',(item['sort_order'],neighbor['id']))
            conn.commit()
    conn.close()
    return redirect(url_for('index')+'#tab-catalog')

@app.route('/catalog_publish_group', methods=['POST'])
def catalog_publish_group():
    if not session.get('logged_in'):
        return redirect(url_for('login'))
    public_url=f'{WEB_BASE_URL}/catalog?tenant={session.get('tenant_id')}'
    try:
        if not get_tenant_group_id('catalog'):
            return 'Katalog guruhi ID si Telegram bot sozlamalarida kiritilmagan.', 400
        bot.send_message(get_tenant_group_id('catalog'),
            '🖼 <b>Xoji Aka — MAHSULOTLAR KATALOGI</b>\\n\\n'
            'Do‘konchilar mahsulotlar, rasmlar, og‘irlik va narxlarni shu havola orqali ko‘rishlari mumkin:\\n'
            f'{public_url}',parse_mode='HTML',disable_web_page_preview=False)
    except Exception:
        app.logger.exception('Katalog havolasini Telegram guruhiga yuborishda xato')
        return 'Guruhga yuborib bo‘lmadi. Bot guruhda bo‘lishi va xabar yuborish huquqiga ega ekanini, CATALOG_GROUP_ID sozlamasini tekshiring.',500
    return redirect(url_for('index')+'#tab-catalog')

@bot.message_handler(commands=['catalog_link'])
def send_public_catalog_link(message):
    if not is_admin_tg(message.from_user.id):
        return
    public_url=f'{WEB_BASE_URL}/catalog?tenant={_current_tenant_id()}'
    bot.send_message(message.chat.id,
        '🖼 <b>Xoji Aka — OCHIQ KATALOG</b>\\n'
        'Do‘konchilar kuzatishi uchun havola:\\n'+public_url,
        parse_mode='HTML',disable_web_page_preview=False)


@app.route('/add_order', methods=['POST'])
def web_add_order():
  shop_name = request.form.get('shop_name')
  agent_name = request.form.get('agent_name', 'Admin (Web)')
  discount = safe_number(request.form.get('discount', 0), minimum=0)
  comment = request.form.get('comment', '')

  product_names = request.form.getlist('product_name')
  qtys = request.form.getlist('qty')

  conn = get_db_connection()
  ensure_business_plus_schema(conn)
  if not shop_name or not conn.execute('SELECT 1 FROM shops WHERE xa_active_flag=1 AND name=?', (shop_name,)).fetchone():
    conn.close()
    return 'Tanlangan do‘kon topilmadi. Buyurtmani qayta ochib, do‘konni tanlang.', 400
  total_sum = 0
  found_items = 0
  cost_total = 0
  items_text = ''
  excel_cart_items = []

  for i in range(len(product_names)):
    p_name = product_names[i]
    if not p_name:
      continue
    qty = safe_number(qtys[i] if i < len(qtys) else 1, minimum=0)
    if qty <= 0:
      continue

    prod = conn.execute('SELECT optom_price, cost_price, stock, id FROM products WHERE xa_active_flag=1 AND name = ?', (p_name,)).fetchone()
    if not prod:
      conn.rollback(); conn.close()
      return f'Mahsulot topilmadi: {p_name}', 400
    if prod:
      found_items += 1
      price = prod['optom_price'] if prod['optom_price'] is not None else 0
      stock_p = prod['stock'] if prod['stock'] is not None else 0
      if stock_p < qty:
        conn.rollback()
        conn.close()
        return f"Omborda {p_name} yetarli emas. Qoldiq: {stock_p}", 400
      summa = price * qty
      total_sum += summa
      cost_total += safe_number(prod['cost_price']) * qty
      items_text += f'{p_name} - {qty}x = {summa:,.0f} so\'m\n'
      conn.execute('UPDATE products SET stock = ? WHERE id = ?', (stock_p - qty, prod['id']))
      record_stock_movement(conn, p_name, -qty, 'Buyurtma', 'Web panel')
      excel_cart_items.append({'name': p_name, 'qty': qty, 'price': price})

  if found_items == 0:
    conn.rollback(); conn.close()
    return 'Buyurtmaga kamida bitta mahsulot va musbat miqdor kiriting.', 400
  promo_quantities = {}
  for item in excel_cart_items:
    name=item['name']
    promo_quantities[name]=promo_quantities.get(name,0)+item['qty']
  for name, qty in promo_quantities.items():
    product=conn.execute('SELECT id,optom_price FROM products WHERE xa_active_flag=1 AND name=?',(name,)).fetchone()
    discount += xa_promo_discount(conn,product['id'],qty,product['optom_price'] or 0)
  if discount > total_sum:
    conn.rollback(); conn.close()
    return f'Chegirma jami summadan oshmasligi kerak. Jami: {total_sum:,.0f} so‘m.', 400
  final_sum = total_sum - discount
  shop_credit = conn.execute('SELECT debt, credit_limit FROM shops WHERE xa_active_flag=1 AND name=?', (shop_name,)).fetchone()
  if shop_credit and safe_number(shop_credit['credit_limit']) > 0 and shop_credit_used(conn, shop_name) + final_sum > safe_number(shop_credit['credit_limit']):
    limit_value = safe_number(shop_credit['credit_limit'])
    debt_value = shop_credit_used(conn, shop_name)
    conn.rollback(); conn.close()
    return f"Do‘kon kredit limitidan oshib ketadi. Joriy qarz: {debt_value:,.0f} so‘m; limit: {limit_value:,.0f} so‘m.", 400
  bugun = datetime.now().strftime('%Y-%m-%d %H:%M')

  cursor = conn.cursor()
  cursor.execute(
      'INSERT INTO orders (shop_name, agent_name, total_sum, items_text, status, date, price_type, discount, comment, cost_total) VALUES (?, ?, ?, ?, "Yangi", ?, ?, ?, ?, ?)',
      (shop_name, agent_name, final_sum, items_text, bugun, 'optom', discount, comment, cost_total),
  )
  order_id = cursor.lastrowid
  shop_info = conn.execute('SELECT phone, region, landmark FROM shops WHERE xa_active_flag=1 AND name=?', (shop_name,)).fetchone()
  shop_phone = (shop_info['phone'] or '').strip() if shop_info else ''
  shop_region = (shop_info['region'] or '').strip() if shop_info else ''
  shop_landmark = (shop_info['landmark'] or '').strip() if shop_info else ''
  conn.commit()
  conn.close()

  notify_new_order(order_id,shop_name,agent_name,bugun,'optom',excel_cart_items,comment,final_sum,discount=discount,shop_info={'phone':shop_phone,'region':shop_region,'landmark':shop_landmark})

  return redirect(url_for('index'))


def v6_change_status(conn, order_id, new_status, reason):
    if new_status not in ('Yangi','Otgruzka','Yetkazildi','Bekor'):
        raise ValueError('Status noto‘g‘ri.')
    o=conn.execute('SELECT * FROM orders WHERE id=?',(order_id,)).fetchone()
    if not o: raise ValueError('Buyurtma topilmadi.')
    old=o['status']
    if old==new_status: return
    paid=safe_number(conn.execute('SELECT COALESCE(SUM(amount),0) FROM order_payments WHERE order_id=?',(order_id,)).fetchone()[0])
    if paid>0 and old=='Yetkazildi' and new_status!='Yetkazildi':
        raise ValueError(f'#{order_id}: to‘lov mavjud. Avval moliyaviy qaytarish hujjati kerak.')
    if old not in ('Yangi','Otgruzka','Yetkazildi','Bekor'):
        raise ValueError('Eski status noma’lum.')
    # Old versions retained stock on cancellation. Only reverse releases recorded by V6.
    ref=f'V6-order-{order_id}'
    released=conn.execute('SELECT COALESCE(SUM(qty_change),0) FROM stock_movements WHERE reference=?',(ref,)).fetchone()[0]
    direction=1 if new_status=='Bekor' else (-1 if old=='Bekor' and released>0 else 0)
    if direction:
        lines=parse_order_item_lines(o['items_text'])
        raw=[x for x in (o['items_text'] or '').splitlines() if x.strip()]
        if not lines or len(lines)!=len(raw): raise ValueError('Mahsulot tarkibini tekshirish kerak.')
        for item in lines:
            q=item['qty']; name=item['name']
            pr=conn.execute('SELECT id,stock FROM products WHERE name=? AND xa_active_flag=1',(name,)).fetchall()
            if len(pr)!=1 or q<=0: raise ValueError(f'Mahsulotni tekshiring: {name}')
            if direction<0 and safe_number(pr[0]['stock'])<q: raise ValueError(f'Omborda yetmaydi: {name}')
            conn.execute('UPDATE products SET stock=COALESCE(stock,0)+? WHERE id=?',(direction*q,pr[0]['id']))
            record_stock_movement(conn,name,direction*q,'V6 status tuzatish',ref)
    if (old=='Yetkazildi')!=(new_status=='Yetkazildi'):
        delta=max(0,safe_number(o['total_sum'])-paid)*(1 if new_status=='Yetkazildi' else -1)
        cur=conn.execute('UPDATE shops SET debt=COALESCE(debt,0)+? WHERE name=?',(delta,o['shop_name']))
        if cur.rowcount!=1: raise ValueError('Do‘kon hisobini tekshiring.')
    conn.execute('UPDATE orders SET status=? WHERE id=?',(new_status,order_id))
    conn.execute('INSERT INTO order_status_history(order_id,status,changed_at) VALUES(?,?,?)',(order_id,new_status,datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
    log_audit(conn,'V6 status tuzatish','order',order_id,f'{old} -> {new_status}; sabab={reason}')

@app.route('/update_status/<int:order_id>', methods=['POST'])
def update_status(order_id):
    if session.get('role') not in ('admin','platform_owner') and not session.get('xa_owner'):
        return 'Ruxsat yo‘q',403
    ids=[order_id] if order_id else list(dict.fromkeys(int(x) for x in request.form.get('ids','').split(',') if x.isdigit()))
    reason=(request.form.get('reason') or '').strip()[:300]
    if not ids or not reason: return 'Buyurtma va sababni kiriting.',400
    conn=get_db_connection()
    try:
        conn.execute('BEGIN IMMEDIATE')
        for oid in ids: v6_change_status(conn,oid,request.form.get('status'),reason)
        conn.commit()
    except Exception as exc:
        conn.rollback(); return str(exc),400
    finally: conn.close()
    return redirect(url_for('index')+'#tab-orders')


@app.route('/bulk_order_payments', methods=['POST'])
def bulk_order_payments():
    raw_ids = request.form.get('single_id') or request.form.get('ids', '')
    ids = list(dict.fromkeys(int(x) for x in raw_ids.split(',') if x.strip().isdigit()))
    if not ids:
        return 'Avval buyurtmalarni belgilang.', 400
    conn = get_db_connection()
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    actor = current_actor()
    processed = 0
    total_cash = 0.0
    try:
        conn.execute('BEGIN IMMEDIATE')
        for order_id in ids:
            order = conn.execute('SELECT id,shop_name,total_sum,status FROM orders WHERE id=?', (order_id,)).fetchone()
            if not order or order['status'] != 'Yetkazildi':
                continue
            amount = safe_number(request.form.get(f'payment_{order_id}'), 0)
            if amount <= 0:
                continue
            already = conn.execute('SELECT COALESCE(SUM(amount),0) AS paid FROM order_payments WHERE order_id=?', (order_id,)).fetchone()
            paid = safe_number(already['paid'] if already else 0)
            remaining = max(0, safe_number(order['total_sum']) - paid)
            if amount > remaining + 0.0001:
                raise ValueError(f"#{order_id} buyurtma uchun ortiqcha summa kiritildi. Qolgan to‘lov: {remaining:,.0f} so‘m")
            shop = conn.execute('SELECT debt FROM shops WHERE name=?', (order['shop_name'],)).fetchone()
            if not shop:
                raise ValueError(f"{order['shop_name']} do‘koni topilmadi")
            current_debt = safe_number(shop['debt'])
            conn.execute('UPDATE shops SET debt=? WHERE name=?', (current_debt-amount, order['shop_name']))
            conn.execute('INSERT INTO order_payments(order_id,shop_name,amount,payment_date,actor,note) VALUES(?,?,?,?,?,?)',
                         (order_id, order['shop_name'], amount, now, actor, 'Admin web panel — ommaviy kassaga kirim'))
            conn.execute('INSERT INTO incomes(source,amount,date) VALUES(?,?,?)',
                         (f"Buyurtma #{order_id} — {order['shop_name']} to‘lovi", amount, now))
            log_audit(conn, 'Buyurtma to‘lovi kassaga kirim qilindi', 'order', order_id,
                      f'do‘kon={order["shop_name"]}; summa={amount}; actor={actor}')
            processed += 1
            total_cash += amount
        conn.commit()
    except Exception as exc:
        conn.rollback()
        conn.close()
        return f'Kirim bajarilmadi: {exc}', 400
    conn.close()
    if processed == 0:
        return redirect(url_for('index')+'#tab-orders')
    return redirect(url_for('index')+'#tab-orders')



def _platform_setting_value(conn, key, default=''):
    row = conn.execute('SELECT value FROM platform_settings WHERE key=?', (key,)).fetchone()
    return row['value'] if row else default

def _tenant_monthly_price(tenant):
    return int(tenant['base_price'] or 0) + max(0, int(tenant['agent_count'] or 0) - int(tenant['included_agents'] or 0)) * int(tenant['extra_agent_price'] or 0)

def _create_platform_invoice(conn, tenant_id):
    tenant = conn.execute('SELECT * FROM tenants WHERE id=?', (tenant_id,)).fetchone()
    if not tenant:
        raise ValueError('Mijoz kompaniya topilmadi.')
    existing = conn.execute("SELECT id FROM platform_payments WHERE tenant_id=? AND status='pending' ORDER BY id DESC LIMIT 1", (tenant_id,)).fetchone()
    if existing:
        return int(existing['id'])
    amount = _tenant_monthly_price(tenant)
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn.execute("INSERT INTO platform_payments (tenant_id,amount,provider,provider_payment_id,status,period,created_at) VALUES(?,?,'bank_card',?,'pending','30 kun',?)",
                 (tenant_id, amount, 'manual-' + uuid.uuid4().hex, now))
    return int(conn.execute('SELECT last_insert_rowid()').fetchone()[0])

@app.route('/xa-sales/payment-settings', methods=['GET','POST'])
def xa_sales_payment_settings():
    return "Xoji Aka ichki tizimi: to‘lov moduli o‘chirilgan",403
    if not session.get('xa_owner'):
        return redirect(url_for('xa_sales_login'))
    conn = get_platform_connection()
    message = ''
    if request.method == 'POST':
        card = re.sub(r'[\s-]', '', request.form.get('bank_card') or '')
        holder = (request.form.get('bank_holder') or '').strip()
        note = (request.form.get('payment_note') or '').strip()[:500]
        if card and not re.fullmatch(r'\d{16,20}', card):
            message = 'Karta raqami 16–20 ta raqamdan iborat bo‘lishi kerak.'
        else:
            for key, value in [('bank_card',card),('bank_holder',holder),('payment_note',note),('bank_type',request.form.get('bank_type','UZCARD')),('bank_enabled','1' if request.form.get('bank_enabled') else '0')]:
                conn.execute('INSERT INTO platform_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value',(key,value))
            conn.commit()
            message = 'To‘lov ma’lumotlari saqlandi.'
    card = _platform_setting_value(conn,'bank_card')
    holder = _platform_setting_value(conn,'bank_holder')
    note = _platform_setting_value(conn,'payment_note')
    conn.close()
    c=get_platform_connection(); kind=_platform_setting_value(c,'bank_type') or 'UZCARD'; enabled=_platform_setting_value(c,'bank_enabled')!='0'; c.close()
    return xa_page('''<section><a href="/xa-sales">← Boshqaruv</a><h2>Plastik karta sozlamalari</h2><p>{{message}}</p><form method="post"><label>Karta turi<select name="bank_type">{% for k in ['UZCARD','HUMO','VISA','MASTERCARD'] %}<option {% if k==kind %}selected{% endif %}>{{k}}</option>{% endfor %}</select></label><label>Karta raqami<input name="bank_card" value="{{card}}" required inputmode="numeric"></label><label>Karta egasi<input name="bank_holder" value="{{holder}}" required></label><label>Izoh<textarea name="payment_note">{{note}}</textarea></label><label><input type="checkbox" name="bank_enabled" {% if enabled %}checked{% endif %}> Faol karta</label><button>Saqlash</button></form></section>''',message=message,card=card,holder=holder,note=note,kind=kind,enabled=enabled)


@app.route('/xa-sales/create-invoice/<tenant_id>', methods=['POST'])
def xa_sales_create_invoice(tenant_id):
    return "Xoji Aka ichki tizimi: to‘lov moduli o‘chirilgan",403
    if not session.get('xa_owner'):
        return redirect(url_for('xa_sales_login'))
    conn = get_platform_connection()
    try:
        invoice_id = _create_platform_invoice(conn, tenant_id)
        conn.commit()
    except Exception as exc:
        conn.rollback()
        conn.close()
        return 'Hisob-faktura yaratilmadi: ' + escape(str(exc)[:250]),400
    conn.close()
    return redirect('/xa-sales/payments?invoice='+str(invoice_id))

@app.route('/xa-sales/payments')
def xa_sales_payments():
    return "Xoji Aka ichki tizimi: to‘lov moduli o‘chirilgan",403
    if not session.get('xa_owner'):
        return redirect(url_for('xa_sales_login'))
    conn = get_platform_connection()
    rows = conn.execute("SELECT p.*,t.name tenant_name FROM platform_payments p LEFT JOIN tenants t ON t.id=p.tenant_id ORDER BY CASE p.status WHEN 'pending' THEN 0 ELSE 1 END,p.id DESC LIMIT 200").fetchall()
    conn.close()
    html_rows = []
    for row in rows:
        receipt = '<a href="/xa-sales/receipt/'+str(row['id'])+'">Chekni ochish</a>' if row['receipt_blob'] else 'Chek yuborilmagan'
        action = ''
        if row['status'] == 'pending' and row['receipt_blob']:
            action = '<form method="post" action="/xa-sales/confirm-payment/'+str(row['id'])+'"><button>Tasdiqlash (+30 kun)</button></form>'
        html_rows.append('<tr><td>#'+str(row['id'])+'</td><td>'+escape(row['tenant_name'] or row['tenant_id'])+'</td><td>'+format(int(row['amount']),',')+' so‘m</td><td>'+escape(row['status'])+'</td><td>'+escape(row['created_at'])+'</td><td>'+receipt+'</td><td>'+escape(row['customer_note'] or '')+'</td><td>'+action+'</td></tr>')
    return '<meta charset="utf-8"><main style="font:15px Arial;margin:24px"><a href="/xa-sales">← Boshqaruv markazi</a><h2>Mijoz to‘lovlari</h2><table border="1" cellpadding="8" style="border-collapse:collapse"><tr><th>ID</th><th>Mijoz</th><th>Summa</th><th>Holat</th><th>Sana</th><th>Chek</th><th>Izoh</th><th>Amal</th></tr>'+''.join(html_rows)+'</table></main>'

@app.route('/xa-sales/confirm-payment/<int:payment_id>', methods=['POST'])
def xa_sales_confirm_payment(payment_id):
    return "Xoji Aka ichki tizimi: to‘lov moduli o‘chirilgan",403
    if not session.get('xa_owner'):
        return redirect(url_for('xa_sales_login'))
    conn = get_platform_connection()
    payment = conn.execute("SELECT * FROM platform_payments WHERE id=? AND status='pending'",(payment_id,)).fetchone()
    if not payment or not payment['receipt_blob']:
        conn.close()
        return 'To‘lov cheki topilmadi yoki to‘lov allaqachon ko‘rilgan.',400
    tenant = conn.execute('SELECT * FROM tenants WHERE id=?',(payment['tenant_id'],)).fetchone()
    if not tenant:
        conn.close()
        return 'Mijoz topilmadi.',404
    now_dt = datetime.now()
    try:
        old = datetime.strptime((tenant['subscription_expires_at'] or ''),'%Y-%m-%d') if tenant['subscription_expires_at'] else now_dt
    except ValueError:
        old = now_dt
    base = old if old > now_dt else now_dt
    expires = (base + timedelta(days=30)).strftime('%Y-%m-%d')
    conn.execute("UPDATE platform_payments SET status='paid',confirmed_at=? WHERE id=?",(now_dt.strftime('%Y-%m-%d %H:%M:%S'),payment_id))
    conn.execute("UPDATE tenants SET status='active',subscription_expires_at=? WHERE id=?",(expires,payment['tenant_id']))
    conn.commit()
    conn.close()
    return redirect('/xa-sales/payments?confirmed=1')

@app.route('/xa-sales/receipt/<int:payment_id>')
def xa_sales_payment_receipt(payment_id):
    return "Xoji Aka ichki tizimi: to‘lov moduli o‘chirilgan",403
    if not session.get('xa_owner'):
        return redirect(url_for('xa_sales_login'))
    conn = get_platform_connection()
    row = conn.execute('SELECT receipt_blob,receipt_name,receipt_mime FROM platform_payments WHERE id=?',(payment_id,)).fetchone()
    conn.close()
    if not row or not row['receipt_blob']:
        return 'Chek topilmadi.',404
    from io import BytesIO
    return send_file(BytesIO(row['receipt_blob']),mimetype=row['receipt_mime'] or 'application/octet-stream',as_attachment=False,download_name=row['receipt_name'] or f'payment-{payment_id}')

@app.route('/subscription', methods=['GET','POST'])
def tenant_subscription(embedded=False):
    return '' if embedded else redirect('/xoji-aka/workspace')
    if not session.get('logged_in') or not session.get('tenant_id'):
        return redirect(url_for('login'))
    tenant_id = session['tenant_id']
    conn = get_platform_connection()
    tenant = conn.execute('SELECT * FROM tenants WHERE id=?',(tenant_id,)).fetchone()
    if not tenant:
        conn.close()
        session.clear()
        return redirect(url_for('login'))
    if request.method == 'POST':
        payment_id = int(request.form.get('payment_id') or 0)
        upload = request.files.get('receipt')
        note = (request.form.get('customer_note') or '').strip()[:500]
        if not upload or not upload.filename:
            conn.close()
            return 'To‘lov chekini biriktiring.',400
        filename = secure_filename(upload.filename) or 'payment-proof'
        ext = os.path.splitext(filename)[1].lower()
        if ext not in {'.jpg','.jpeg','.png','.webp','.pdf'}:
            conn.close()
            return 'Chek JPG, PNG, WEBP yoki PDF bo‘lishi kerak.',400
        payload = upload.read()
        if not payload or len(payload) > 8*1024*1024:
            conn.close()
            return 'Chek bo‘sh yoki 8 MB dan katta.',400
        invoice = conn.execute("SELECT id FROM platform_payments WHERE id=? AND tenant_id=? AND status='pending'",(payment_id,tenant_id)).fetchone()
        if not invoice:
            conn.close()
            return 'Kutilayotgan hisob-faktura topilmadi.',404
        conn.execute('UPDATE platform_payments SET receipt_blob=?,receipt_name=?,receipt_mime=?,customer_note=? WHERE id=?',(sqlite3.Binary(payload),filename,upload.mimetype or 'application/octet-stream',note,payment_id))
        conn.commit()
        conn.close()
        return redirect('/workspace?sent=1#tab-subscription')
    if tenant['status']!='blocked' and not xa_active(tenant):
        _create_platform_invoice(conn,tenant_id); conn.commit()
    invoices = conn.execute('SELECT * FROM platform_payments WHERE tenant_id=? ORDER BY id DESC LIMIT 30',(tenant_id,)).fetchall()
    card = _platform_setting_value(conn,'bank_card')
    holder = _platform_setting_value(conn,'bank_holder')
    note = _platform_setting_value(conn,'payment_note')
    if _platform_setting_value(conn,'bank_enabled')=='0': card=holder=note=''
    conn.close()
    pending = next((x for x in invoices if x['status']=='pending'),None)
    expiry = tenant['subscription_expires_at'] or 'Hali faollashtirilmagan'
    html = '<meta charset="utf-8"><main style="font:16px Arial;background:#f3f6fb;padding:24px;max-width:680px;margin:auto"><h2>Xoji Aka — Obuna va to‘lov</h2><p>Korxona: <b>'+escape(tenant['name'])+'</b></p><p>Holat: <b>'+escape(tenant['status'])+'</b></p><p>Obuna oxiri: '+escape(expiry)+'</p>'
    if request.args.get('sent') == '1':
        html += '<p style="color:green">Chek yuborildi. Admin tekshiruvini kuting.</p>'
    if pending:
        html += '<h3>To‘lov uchun</h3><p>Summa: <b>'+format(int(pending['amount']),',')+' so‘m</b> / '+escape(pending['period'])+'</p>'
        html += '<p>Karta: <b style="font-size:22px">'+escape(card or 'Karta hali kiritilmagan')+'</b></p><p>Karta egasi: <b>'+escape(holder or '—')+'</b></p><p>'+escape(note)+'</p>'
        html += '<form action="/subscription" method="post" enctype="multipart/form-data"><input type="hidden" name="payment_id" value="'+str(pending['id'])+'"><label>To‘lov cheki (JPG, PNG, WEBP yoki PDF)</label><input type="file" name="receipt" accept=".jpg,.jpeg,.png,.webp,.pdf" required><label>Izoh (ixtiyoriy)</label><input name="customer_note" style="width:100%;padding:10px"><button style="padding:12px">Chekni yuborish</button></form>'
    else:
        html += '<p>Kutilayotgan hisob-faktura yo‘q. Xoji Aka administratori bilan bog‘laning.</p>'
    html += '<h3>To‘lovlar tarixi</h3><ul>'
    for item in invoices:
        html += '<li>#'+str(item['id'])+' — '+format(int(item['amount']),',')+' so‘m — '+escape(item['status'])+'</li>'
    html += '</ul></main>'
    if embedded: return html.replace('<meta charset="utf-8">','')
    return redirect('/workspace'+('?sent=1' if request.args.get('sent')=='1' else '')+'#tab-subscription')


@app.route('/login', methods=['GET','POST'])
def login():
    if request.method=='POST':
      username=(request.form.get('username') or '').strip(); password=request.form.get('password') or ''
      try:
        pc=get_platform_connection(); t=pc.execute('SELECT * FROM tenants WHERE admin_login=?',(username,)).fetchone(); pc.close()
        if t and t['status'] in ('active','pending_payment') and check_password_hash(t['admin_password_hash'],password):
          session.clear(); session.permanent=True; session['logged_in']=True; session['username']=username; session['role']='admin'; session['tenant_id']=t['id']
          request.environ['xa.transfer']=t['id']
          return redirect('/workspace#tab-dashboard')
      except Exception: app.logger.exception('Tenant login tekshiruvida xato')
      return 'Login yoki parol xato.',401
    return '<meta charset="utf-8"><h2>Xoji Aka — Mijoz kabineti</h2><form method="post"><input name="username" placeholder="Admin login" required><input name="password" type="password" placeholder="Parol" required><button>Kirish</button></form><a href="/xa-sales/login">Xoji Aka egasi kirishi</a>'


@app.route('/print_nakladnoy')
def print_multiple_nakladnoy():
  ids_str = request.args.get('ids', '')
  ids = [int(i.strip()) for i in ids_str.split(',') if i.strip().isdigit()]
  if not ids:
    return 'Buyurtmalar tanlanmagan'

  conn = get_db_connection()
  output = io.BytesIO()
  kind = request.args.get('kind', 'shops')
  if kind == 'warehouse':
    selected = []
    for order_id in ids:
      order = conn.execute('SELECT id,shop_name,agent_name,date,items_text,status FROM orders WHERE id=?', (order_id,)).fetchone()
      if order:
        selected.append(order)
    if not selected:
      conn.close()
      return 'Tanlangan buyurtmalar topilmadi.', 404
    totals = {}
    for order in selected:
      for item in parse_order_item_lines(order['items_text']):
        entry = totals.setdefault(item['name'], {'qty': 0.0, 'orders': []})
        entry['qty'] += safe_number(item['qty'])
        entry['orders'].append(str(order['id']))
    wb = Workbook()
    ws = wb.active
    ws.title = 'Zavsklad yig‘indi'
    ws['A1'] = 'Xoji Aka — ZAVSKLAD UCHUN YIG‘INDI NAKLADNOY'
    ws['A1'].font = Font(name='Arial', size=14, bold=True)
    ws['A2'] = f"Buyurtmalar: {', '.join('#'+str(o['id']) for o in selected)}"
    ws['A3'] = f"Sana: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    headers = ['№', 'Mahsulot', 'Umumiy miqdor', 'Qaysi buyurtmalardan']
    for col, header in enumerate(headers, 1):
      ws.cell(row=5, column=col, value=header).font = Font(bold=True)
    for idx, (name, data) in enumerate(sorted(totals.items()), 1):
      ws.cell(row=5+idx, column=1, value=idx)
      ws.cell(row=5+idx, column=2, value=name)
      ws.cell(row=5+idx, column=3, value=data['qty'])
      ws.cell(row=5+idx, column=4, value=', '.join('#'+x for x in dict.fromkeys(data['orders'])))
    ws.cell(row=7+len(totals), column=2, value='JAMI MAHSULOT TURLARI:')
    ws.cell(row=7+len(totals), column=3, value=len(totals))
    for col, width in {'A':8,'B':34,'C':20,'D':36}.items(): ws.column_dimensions[col].width = width
    wb.save(output)
    output.seek(0)
    conn.close()
    return send_file(output, as_attachment=True, download_name='Zavsklad_yigindi_nakladnoy.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
  wb = Workbook()
  wb.remove(wb.active)

  for order_id in ids:
    order = conn.execute('SELECT * FROM orders WHERE id = ?', (order_id,)).fetchone()
    if not order:
      continue
    ws = wb.create_sheet(title=f'Zakaz_{order_id}')
    ws.sheet_view.showGridLines = True

    ws['A1'] = f'Xoji Aka — NAKLADNOY #{order_id}'
    ws['A1'].font = Font(name='Arial', size=14, bold=True)
    ws['A3'] = f"Do'kon: {order['shop_name']}"
    ws['B3'] = f"Sana: {order['date']}"
    ws['A4'] = f"Agent: {order['agent_name']}"
    if order['comment']:
      ws['A5'] = f"Izoh: {order['comment']}"

    start_row = 7 if order['comment'] else 6
    headers = ['№', 'Mahsulot', 'Miqdor', 'Jami']
    for col_idx, h in enumerate(headers, 1):
      ws.cell(row=start_row, column=col_idx, value=h).font = Font(bold=True)

    row = start_row + 1
    for line in order['items_text'].split('\n'):
      if line.strip():
        ws.cell(row=row, column=1, value='-')
        ws.cell(row=row, column=2, value=line)
        row += 1

    row += 1
    ws.cell(row=row, column=1, value=f"JAMI: {order['total_sum']:,.0f} so'm").font = Font(bold=True)

  wb.save(output)
  output.seek(0)
  conn.close()
  return send_file(
      output,
      as_attachment=True,
      download_name='Nakladnoylar.xlsx',
      mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  )


@app.route('/nakladnoy_print/<int:order_id>')
def print_nakladnoy_a4(order_id):
    conn = get_db_connection()
    order = conn.execute('SELECT * FROM orders WHERE id=?', (order_id,)).fetchone()
    conn.close()
    if not order:
        return 'Buyurtma topilmadi', 404
    items = parse_order_item_lines(order['items_text'])
    template = r'''<!doctype html>
<html lang="uz"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Nakladnoy #{{ order.id }}</title>
<style>
@page{size:A4 portrait;margin:4mm}
*{box-sizing:border-box}body{font-family:Arial,sans-serif;color:#111;margin:0}
.toolbar{padding:8px;margin-bottom:8px;text-align:right}
.sheet{width:100%;display:flex;gap:2mm;align-items:flex-start}
.copy{width:50%;border:0.25mm solid #555;padding:2mm;min-height:30mm;break-inside:avoid}
h3{font-size:9pt;text-align:center;margin:0 0 2mm;font-weight:700}
.meta{font-size:6.5pt;line-height:1.35;margin-bottom:2mm}
table{width:100%;border-collapse:collapse;font-size:6.2pt;table-layout:fixed}
th,td{border:.2mm solid #777;padding:1mm .6mm;vertical-align:top;overflow-wrap:anywhere}
th{font-weight:700;text-align:center}
td.num{text-align:right;white-space:nowrap}
tfoot td{font-weight:700}
.sign{font-size:6.2pt;margin-top:3mm;display:flex;justify-content:space-between}
@media print{.toolbar{display:none}.sheet{gap:2mm}.copy{width:calc(50% - 1mm)}}
</style></head><body>
<div class="toolbar"><button onclick="window.print()">Chop etish</button></div>
<div class="sheet">
{% for copy_no in [1,2] %}
<section class="copy">
<h3>Xoji Aka — NAKLADNOY №{{ order.id }} <span style="font-size:6pt">({{ copy_no }}-nusxa)</span></h3>
<div class="meta"><b>Do‘kon:</b> {{ order.shop_name }}<br><b>Agent:</b> {{ order.agent_name }}<br><b>Sana:</b> {{ order.date }}<br><b>Narx turi:</b> {{ order.price_type or '—' }}{% if order.comment %}<br><b>Izoh:</b> {{ order.comment }}{% endif %}</div>
<table><thead><tr><th style="width:7%">№</th><th style="width:39%">Mahsulot</th><th style="width:15%">Soni</th><th style="width:19%">Narxi</th><th style="width:20%">Jami</th></tr></thead>
<tbody>{% for item in items %}<tr><td class="num">{{ loop.index }}</td><td>{{ item.name }}</td><td class="num">{{ item.qty }}</td><td class="num">{{ '{:,.0f}'.format(item.price) }}</td><td class="num">{{ '{:,.0f}'.format(item.amount) }}</td></tr>{% else %}<tr><td colspan="5">Mahsulotlar topilmadi</td></tr>{% endfor %}</tbody>
<tfoot><tr><td colspan="4" style="text-align:right">ITOGO:</td><td class="num">{{ '{:,.0f}'.format(order.total_sum or 0) }}</td></tr></tfoot></table>
<div class="sign"><span>Topshirdim: ________</span><span>Qabul qildim: ________</span></div>
</section>
{% endfor %}
</div></body></html>'''
    return render_template_string(template, order=order, items=items)


@app.route('/print_nakladnoy/<int:order_id>')
def print_single_nakladnoy(order_id):
  conn = get_db_connection()
  order = conn.execute('SELECT * FROM orders WHERE id = ?', (order_id,)).fetchone()
  conn.close()
  if not order:
    return 'Topilmadi'

  cart_items = []
  for line in order['items_text'].split('\n'):
    if line.strip():
      cart_items.append({'name': line, 'qty': 1, 'price': order['total_sum']})

  excel_file = create_excel_invoice(
      order_id,
      order['shop_name'],
      order['agent_name'],
      order['date'],
      order['price_type'] or 'optom',
      cart_items,
      order['comment'],
  )
  return send_file(excel_file, as_attachment=True)


@app.route('/add_stock', methods=['POST'])
def add_stock():
  product_select = request.form.get('product_select')
  qty = safe_number(request.form.get('qty', 0), minimum=0)
  cost_price = safe_number(request.form.get('cost_price', 0), minimum=0)
  optom_price = safe_number(request.form.get('optom_price', 0), minimum=0)
  if qty <= 0:
    return 'Kirim miqdori noldan katta bo‘lishi kerak.', 400

  conn = get_db_connection()
  if product_select == 'NEW':
    name = (request.form.get('new_product_name') or '').strip()
    if not name or conn.execute('SELECT 1 FROM products WHERE xa_active_flag=1 AND lower(trim(name))=lower(trim(?))',(name,)).fetchone():
      conn.close(); return 'Mahsulot nomi bo‘sh yoki shu nomdagi faol mahsulot mavjud.',400
    category = request.form.get('new_product_category', 'Boshqa')
    conn.execute(
        'INSERT INTO products (name, category, stock, cost_price, optom_price, chakana_price) VALUES (?, ?, ?, ?, ?, ?)',
        (name, category, qty, cost_price, optom_price, optom_price),
    )
    prod_name_for_history = name
  else:
    conn.execute(
        'UPDATE products SET stock = stock + ?, cost_price = ?, optom_price = ? WHERE name = ? AND xa_active_flag=1',
        (qty, cost_price, optom_price, product_select),
    )
    prod_name_for_history = product_select

  # Kirim tarixiga qo'shish
  bugun_str = datetime.now().strftime('%Y-%m-%d %H:%M')
  conn.execute(
      'INSERT INTO product_incomes (product_name, qty, cost_price, date) VALUES (?, ?, ?, ?)',
      (prod_name_for_history, qty, cost_price, bugun_str)
  )
  record_stock_movement(conn, prod_name_for_history, qty, 'Kirim', 'Web panel')
  log_audit(conn, 'Ombor kirimi', 'product', prod_name_for_history, f'miqdor={qty}; tannarx={cost_price}')

  conn.commit()
  conn.close()
  return redirect(url_for('index'))


@app.context_processor
def xa_shop_bulk_context():
  return {'xa_shop_bulk_token': lambda: uuid.uuid4().hex}

@app.route('/pay_debt_bulk', methods=['POST'])
def pay_debt_bulk():
  xa_pro_access('clients')
  xa_pro_post()
  mode=request.form.get('mode')
  token=request.form.get('token','')
  if mode not in ('payment','opening','set') or not token or len(token)>100: abort(400)
  rows=[]
  try:
    for key in request.form:
      if not key.startswith('amount_'): continue
      raw=request.form[key].strip()
      if not raw: continue
      sid=int(key[7:]); amount=int(raw)
      if abs(amount)>1000000000000 or (mode!='payment' and amount<0): raise ValueError()
      if amount or mode=='set': rows.append((sid,amount))
  except ValueError: return 'Noto‘g‘ri summa.',400
  if not rows: return 'Summa kiritilmadi.',400
  conn=get_db_connection()
  try:
    conn.execute('BEGIN IMMEDIATE')
    conn.execute('CREATE TABLE IF NOT EXISTS xa_shop_bulk_tokens (token TEXT PRIMARY KEY)')
    if conn.execute('SELECT 1 FROM xa_shop_bulk_tokens WHERE token=?',(token,)).fetchone():
      conn.rollback(); return redirect(url_for('index')+'#tab-clients')
    conn.execute('INSERT INTO xa_shop_bulk_tokens VALUES (?)',(token,))
    today=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    for sid,amount in rows:
      shop=conn.execute('SELECT id,name,debt FROM shops WHERE id=?',(sid,)).fetchone()
      if not shop: raise ValueError('Do‘kon topilmadi')
      old=float(shop['debt'] or 0)
      new=old-amount if mode=='payment' else old+amount if mode=='opening' else amount
      conn.execute('UPDATE shops SET debt=? WHERE id=?',(new,sid))
      if mode=='payment' and amount>0: conn.execute('INSERT INTO incomes (source,amount,date) VALUES (?,?,?)',(f"Qarz to‘lovi ({shop['name']})",amount,today))
      conn.execute('INSERT INTO audit_log (actor,action,entity,entity_id,details,date) VALUES (?,?,?,?,?,?)',(current_actor(),'Ommaviy '+mode,'shop',str(sid),f'{shop["name"]}: {old} -> {new}; summa={amount}; token={token}',today))
    conn.commit()
  except Exception:
    conn.rollback(); app.logger.exception('Ommaviy qarz amali'); return 'Amal bajarilmadi. Hech qanday summa saqlanmadi.',400
  finally: conn.close()
  return redirect(url_for('index')+'#tab-clients')


@app.route('/pay_debt', methods=['POST'])
def pay_debt():
  """Musbat summa — qarz to'lovi; manfiy summa — qo'lda eski qarz kiritish."""
  shop_id = request.form.get('shop_id')
  raw_amount = str(request.form.get('amount', '')).strip().replace(' ', '').replace(',', '.')
  try:
    amount = float(raw_amount)
    if amount != amount or amount in (float('inf'), float('-inf')):
      raise ValueError('Noto‘g‘ri summa')
  except (TypeError, ValueError):
    return 'Summa raqam ko‘rinishida kiritilishi kerak.', 400
  if amount == 0:
    return 'Summa 0 bo‘lmasligi kerak. To‘lov uchun musbat, eski qarzni kiritish uchun manfiy summa yozing.', 400

  today = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
  conn = get_db_connection()
  shop = conn.execute('SELECT id, name, debt FROM shops WHERE id = ?', (shop_id,)).fetchone()
  if not shop:
    conn.close()
    return 'Do‘kon topilmadi.', 404

  curr_debt = float(shop['debt'] or 0)
  new_debt = curr_debt - amount
  conn.execute('UPDATE shops SET debt = ? WHERE id = ?', (new_debt, shop['id']))
  if amount > 0:
    # Haqiqiy to'lov: qarz kamayadi va tushumga yoziladi.
    conn.execute(
        'INSERT INTO incomes (source, amount, date) VALUES (?, ?, ?)',
        (f"Qarz to‘lovi ({shop['name']})", amount, today),
    )
    log_audit(conn, 'Do‘kon qarzidan to‘lov ayirildi', 'shop', shop['id'],
              f"do‘kon={shop['name']}; to‘lov={amount:.2f}; qarz {curr_debt:.2f} -> {new_debt:.2f}")
  else:
    # Manfiy summa daromad emas: mavjud/oldingi qarzni qo'lda kiritish.
    log_audit(conn, 'Eski qarz qo‘lda kiritildi', 'shop', shop['id'],
              f"do‘kon={shop['name']}; kiritilgan qarz={abs(amount):.2f}; qarz {curr_debt:.2f} -> {new_debt:.2f}")
  conn.commit()
  conn.close()
  return redirect(url_for('index'))


@app.route('/add_income', methods=['POST'])
def add_income():
  source, amount = request.form.get('source', '').strip(), safe_number(request.form.get('amount'), minimum=0)
  if not source or amount <= 0:
    return 'Manba va musbat summa kiriting.', 400
  today = datetime.now().strftime('%Y-%m-%d %H:%M')
  conn = get_db_connection()
  conn.execute('INSERT INTO incomes (source, amount, date) VALUES (?, ?, ?)', (source, amount, today))
  conn.commit()
  conn.close()
  return redirect(url_for('index')+'#tab-kassa')


@app.route('/add_expense', methods=['POST'])
def add_expense():
  reason, amount = request.form.get('reason', '').strip(), safe_number(request.form.get('amount'), minimum=0)
  if not reason or amount <= 0:
    return 'Xarajat sababi va musbat summa kiriting.', 400
  today = datetime.now().strftime('%Y-%m-%d %H:%M')
  conn = get_db_connection()
  conn.execute('INSERT INTO expenses (reason, amount, date) VALUES (?, ?, ?)', (reason, amount, today))
  conn.commit()
  conn.close()
  return redirect(url_for('index')+'#tab-kassa')


@app.route('/add_advance', methods=['POST'])
def add_advance():
  worker_name = request.form['worker_name']
  amount = safe_number(request.form.get('amount', 0), minimum=0)
  if amount <= 0:
    return 'Avans miqdori noldan katta bo‘lishi kerak.', 400
  today = datetime.now().strftime('%Y-%m-%d %H:%M')
  conn = get_db_connection()
  conn.execute('INSERT INTO advances (worker_name, amount, date, reason) VALUES (?, ?, ?, ?)', (worker_name, amount, today, request.form.get('reason', '').strip()))
  conn.commit()
  conn.close()
  return redirect(url_for('index')+'#tab-kassa')


@app.route('/logout')
def logout():
  tid=session.get('tenant_id'); session.clear()
  return redirect('/'+tid+'/' if tid else '/')


@app.route('/export_excel')
def export_excel():
  if not session.get('logged_in') and not _plus_ok():
    return redirect(url_for('login'))
  view = (request.args.get('view') or 'dashboard').strip().lower()
  start_date = (request.args.get('start_date') or '').strip()
  end_date = (request.args.get('end_date') or '').strip()
  conn = get_db_connection()
  ensure_business_plus_schema(conn)
  output = io.BytesIO()
  try:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Hisobot'
    ws.sheet_view.showGridLines = False
    header_fill = PatternFill('solid', fgColor='17365D')
    header_font = Font(color='FFFFFF', bold=True)
    thin = Side(style='thin', color='D9E2F3')

    def add_table(sheet_name, title, rows, headers=None):
      sh = wb.create_sheet(title=sheet_name[:31])
      sh.sheet_view.showGridLines = False
      rows = [dict(r) if not isinstance(r, dict) else r for r in rows]
      if headers is None:
        headers = list(rows[0].keys()) if rows else ['Ma’lumot mavjud emas']
      sh.append([title])
      sh.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(1, len(headers)))
      sh['A1'].font = Font(size=14, bold=True, color='17365D')
      sh.append(headers)
      for cell in sh[2]:
        cell.fill = header_fill; cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
      for row in rows:
        sh.append([row.get(h, '') for h in headers])
      sh.freeze_panes = 'A3'
      sh.auto_filter.ref = f'A2:{get_column_letter(max(1,len(headers)))}{max(2, sh.max_row)}'
      for col_idx in range(1, len(headers)+1):
        letter = get_column_letter(col_idx)
        values = [str(sh.cell(r,col_idx).value or '') for r in range(2, min(sh.max_row, 202)+1)]
        width = min(38, max(12, max([len(v) for v in values] + [len(str(headers[col_idx-1]))]) + 2))
        sh.column_dimensions[letter].width = width
      for row in sh.iter_rows(min_row=3):
        for cell in row:
          cell.alignment = Alignment(vertical='top', wrap_text=True)
          cell.border = Border(bottom=thin)
          if isinstance(cell.value, (int, float)):
            cell.number_format = '#,##0.00;[Red]-#,##0.00'
      sh.row_dimensions[2].height = 30
      return sh

    def query_rows(sql, params=()):
      return [dict(r) for r in conn.execute(sql, params).fetchall()]

    if view.startswith('section:'):
      section = view.split(':',1)[1]
      section_map = {
        'finance': [('Kirimlar', 'SELECT * FROM incomes ORDER BY id DESC'), ('Chiqimlar', 'SELECT * FROM expenses ORDER BY id DESC'), ('Avanslar', 'SELECT * FROM advances ORDER BY id DESC')],
        'agents': [('Agentlar', "SELECT tg_id,name,phone,role,territory,salary_percent FROM users WHERE lower(role) LIKE '%agent%' ORDER BY name")],
        'shops': [('Do‘konlar', 'SELECT * FROM shops ORDER BY name'), ('Tashriflar', 'SELECT * FROM shop_visits ORDER BY visit_date DESC,id DESC')],
        'warehouse': [('Mahsulot qoldig‘i', 'SELECT * FROM products ORDER BY name'), ('Partiyalar', 'SELECT * FROM stock_batches ORDER BY id DESC'), ('Kirimlar', 'SELECT * FROM stock_receipts ORDER BY id DESC')],
        'production': [('Ishlab chiqarish', 'SELECT * FROM production_batches ORDER BY id DESC'), ('Retseptlar', 'SELECT * FROM production_recipes ORDER BY id DESC'), ('Xomashyo qoldig‘i', 'SELECT * FROM raw_materials ORDER BY name')],
        'delivery': [('Buyurtmalar', "SELECT * FROM orders WHERE COALESCE(status,'') IN ('Tayyor','Yetkazilmoqda','Yetkazildi') ORDER BY id DESC")],
      }
      tables = section_map.get(section, section_map['finance'])
      for sheet_name, sql in tables:
        try: add_table(sheet_name, sheet_name, query_rows(sql))
        except Exception: pass
      filename = f'Xoji_Aka_{section}.xlsx'
    else:
      if view == 'orders':
        sql = 'SELECT * FROM orders'
        params = []
        if start_date and end_date:
          sql += ' WHERE substr(date,1,10) BETWEEN ? AND ?'; params = [start_date,end_date]
        sql += ' ORDER BY id DESC'
        add_table('Buyurtmalar', 'Buyurtmalar ro‘yxati', query_rows(sql, params))
        filename = 'Xoji_Aka_Buyurtmalar.xlsx'
      elif view == 'inventory':
        add_table('Sklad', 'Mahsulot qoldig‘i', query_rows('SELECT * FROM products ORDER BY name'))
        filename = 'Xoji_Aka_Sklad.xlsx'
      elif view == 'clients':
        add_table('Do‘konlar', 'Do‘konlar ro‘yxati', query_rows('SELECT * FROM shops ORDER BY name'))
        filename = 'Xoji_Aka_Dokonlar.xlsx'
      elif view == 'agents':
        add_table('Agentlar', 'Agentlar ro‘yxati', query_rows("SELECT tg_id,name,phone,role,territory,salary_percent FROM users WHERE lower(role) LIKE '%agent%' ORDER BY name"))
        filename = 'Xoji_Aka_Agentlar.xlsx'
      elif view == 'kassa':
        add_table('Kirimlar', 'Kassa kirimlari', query_rows('SELECT * FROM incomes ORDER BY id DESC'))
        add_table('Chiqimlar', 'Kassa chiqimlari', query_rows('SELECT * FROM expenses ORDER BY id DESC'))
        add_table('Avanslar', 'Xodim avanslari', query_rows('SELECT * FROM advances ORDER BY id DESC'))
        filename = 'Xoji_Aka_Kassa.xlsx'
      elif view == 'catalog':
        add_table('Katalog', 'Faol katalog mahsulotlari', query_rows('SELECT * FROM catalog_items ORDER BY id'))
        filename = 'Xoji_Aka_Katalog.xlsx'
      elif view == 'reports':
        params = []
        sql = 'SELECT id,date,shop_name,agent_name,total_sum,status FROM orders'
        if start_date and end_date:
          sql += ' WHERE substr(date,1,10) BETWEEN ? AND ?'; params = [start_date,end_date]
        sql += ' ORDER BY date DESC,id DESC'
        add_table('Buyurtma hisoboti', 'Tanlangan davr buyurtmalari', query_rows(sql, params))
        add_table('Kirimlar', 'Kassa kirimlari', query_rows('SELECT * FROM incomes ORDER BY date DESC,id DESC'))
        add_table('Chiqimlar', 'Kassa chiqimlari', query_rows('SELECT * FROM expenses ORDER BY date DESC,id DESC'))
        filename = 'Xoji_Aka_Hisobot.xlsx'
      else:
        today = datetime.now().strftime('%Y-%m-%d'); month_start = datetime.now().strftime('%Y-%m-01')
        month_akb = conn.execute('SELECT COUNT(DISTINCT shop_id) FROM shop_visits WHERE substr(visit_date,1,10) BETWEEN ? AND ?', (month_start,today)).fetchone()[0]
        okb = conn.execute('SELECT COUNT(*) FROM shops').fetchone()[0]
        agent_rows = query_rows("SELECT COALESCE(agent_name,'Noma’lum') agent,COUNT(*) orders_count,COALESCE(SUM(total_sum),0) revenue FROM orders WHERE substr(date,1,10) BETWEEN ? AND ? AND COALESCE(status,'') NOT IN ('Bekor','Bekor qilindi') GROUP BY COALESCE(agent_name,'Noma’lum') ORDER BY revenue DESC", (month_start,today))
        add_table('Ko‘rsatkichlar', 'Bosh panel — joriy oy', [{'Ko‘rsatkich':'AKB — tashrif buyurilgan do‘konlar', 'Qiymat':month_akb}, {'Ko‘rsatkich':'OKB — jami do‘konlar', 'Qiymat':okb}], ['Ko‘rsatkich','Qiymat'])
        add_table('Agentlar', 'Agentlar — joriy oy buyurtmalari', agent_rows, ['agent','orders_count','revenue'])
        filename = 'Xoji_Aka_Bosh_panel.xlsx'
    if len(wb.sheetnames) == 1 and ws.max_row == 1:
      wb.remove(ws)
    wb.save(output)
  finally:
    conn.close()
  output.seek(0)
  return send_file(output, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')



@app.errorhandler(500)
def handle_internal_server_error(error):
    # Batafsil xato server terminalida ko'rinadi; foydalanuvchiga ichki tafsilotlarni ko'rsatmaymiz.
    app.logger.exception("Web panelda kutilmagan 500 xatosi: %s", error)
    if session.get('logged_in'):
        back_url = url_for('index')
        back_label = "Boshqaruv paneliga qaytish"
    else:
        back_url = url_for('login')
        back_label = "Login sahifasiga qaytish"
    return (
        "<!doctype html><html lang='uz'><meta charset='utf-8'>"
        "<meta name='viewport' content='width=device-width,initial-scale=1'>"
        "<title>Xatolik</title><body style='font-family:Arial,sans-serif;max-width:680px;"
        "margin:70px auto;padding:24px;color:#222'>"
        "<h2>Amalni bajarishda xatolik yuz berdi</h2>"
        "<p>Ma'lumotlar saqlanmagan bo'lishi mumkin. Boshqaruv paneliga qayting va amalni yana tekshiring.</p>"
        f"<p><a href='{back_url}'>{back_label}</a></p>"
        "<p style='color:#666;font-size:13px'>Agar xato takrorlansa, server terminalidagi xabarni tekshiring.</p>"
        "</body></html>",
        500,
    )


def run_bot():
    while True:
        try:
            bot.remove_webhook()
            bot.infinity_polling(timeout=60, long_polling_timeout=60)
        except Exception as e:
            print(f"Bot polling xatosi: {e}")
            time.sleep(5)


def run_visit_reminders():
    """Har kuni Toshkent vaqti bilan 08:00 dan keyin agentlarga muddati kelgan AKB tashriflarini eslatadi."""
    last_sent_day = None
    tashkent_tz = timezone(timedelta(hours=5))
    while True:
        try:
            now = datetime.now(tashkent_tz)
            today = now.strftime('%Y-%m-%d')
            if now.hour >= 8 and now.hour < 20 and last_sent_day != today:
                conn = get_db_connection()
                agents = conn.execute("SELECT tg_id, name, territory FROM users WHERE role LIKE '%agent%'").fetchall()
                due_shops = conn.execute(
                    "SELECT name, territory, region, debt, next_visit_date FROM shops "
                    "WHERE COALESCE(next_visit_date, '') != '' AND next_visit_date <= ? "
                    "ORDER BY next_visit_date, name", (today,)
                ).fetchall()
                conn.close()
                for agent in agents:
                    territory = (agent['territory'] or '').strip()
                    relevant = [sh for sh in due_shops if (not territory or not sh['territory'] or sh['territory'] == territory)]
                    if not relevant:
                        continue
                    lines = [f"📅 <b>AKB TASHRIF ESLATMASI</b>", f"👤 Agent: <b>{agent['name']}</b>", ""]
                    for sh in relevant[:30]:
                        due_date = sh['next_visit_date'] or ''
                        status = '🔴 KECHIKKAN' if due_date < today else '🟡 BUGUN'
                        lines.append(f"{status} — <b>{sh['name']}</b> | {sh['territory'] or sh['region'] or 'Hudud belgilanmagan'} | Qarz: {safe_number(sh['debt']):,.0f} so‘m | Reja: {due_date}")
                    lines.append("\nWeb kabinetda tashrifni qayd etib, keyingi tashrif muddatini belgilang.")
                    try:
                        bot.send_message(int(agent['tg_id']), '\n'.join(lines), parse_mode='HTML')
                    except Exception as send_error:
                        app.logger.warning('AKB eslatmasi yuborilmadi (%s): %s', agent['tg_id'], send_error)
                last_sent_day = today
        except Exception:
            app.logger.exception('AKB tashrif eslatmasi xatosi')
        time.sleep(45)


# ================= Xoji Aka: KENGAYTIRILGAN BIZNES MODULLARI =================
BUSINESS_PLUS_TEMPLATE = r'''<!doctype html>
<html lang="uz"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Xoji Aka — {{section_title}}</title>
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet"><link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.0/font/bootstrap-icons.css">
<style>body{background:#f4f6fb;color:#1e293b}.card{border:0;border-radius:14px;box-shadow:0 4px 18px #15234a0d}.table{font-size:13px}.module-nav a{white-space:nowrap}.muted{color:#64748b}</style></head><body>
<main class="container-fluid p-3 p-lg-4"><div class="d-flex justify-content-between align-items-center flex-wrap gap-2 mb-3"><div><h3 class="mb-1">⭐ Xoji Aka — {{section_title}}</h3><div class="muted">Faqat shu yo‘nalishga tegishli boshqaruv vositalari · {{today}}</div></div><div class="d-flex gap-2 flex-wrap"><a id="exportCurrentPage" href="/export_excel?view=section:finance" class="btn btn-success">📥 Shu sahifani Excelga olish</a><a href="/workspace#tab-dashboard" class="btn btn-outline-secondary">← Bosh panel</a></div></div>
<div class="module-nav d-flex flex-wrap gap-2 mb-4">
<a class="btn btn-sm {% if section=='finance' %}btn-primary{% else %}btn-outline-primary{% endif %}" href="/business_plus?section=finance">💰 Moliya</a>
<a class="btn btn-sm {% if section=='agents' %}btn-primary{% else %}btn-outline-primary{% endif %}" href="/business_plus?section=agents">👥 Agentlar</a>
<a class="btn btn-sm {% if section=='shops' %}btn-primary{% else %}btn-outline-primary{% endif %}" href="/business_plus?section=shops">🏪 Do‘konlar</a>
<a class="btn btn-sm {% if section=='warehouse' %}btn-primary{% else %}btn-outline-primary{% endif %}" href="/business_plus?section=warehouse">📦 Sklad</a>
<a class="btn btn-sm {% if section=='production' %}btn-primary{% else %}btn-outline-primary{% endif %}" href="/business_plus?section=production">🏭 Ishlab chiqarish</a>
<a class="btn btn-sm {% if section=='delivery' %}btn-primary{% else %}btn-outline-primary{% endif %}" href="/business_plus?section=delivery">🚚 Yetkazish</a>
</div>
{% if section=='finance' %}
<div class="row g-3 mb-3">{% for title,val in [('Bugungi tushum',revenue),('Taxminiy sof foyda',revenue-cost-exp),('Jami do‘kon qarzi',debt),('Buyurtmalar',orders|length)] %}<div class="col-6 col-xl-3"><div class="card p-3"><div class="muted">{{title}}</div><h4>{{'{:,.0f}'.format(val)}} {% if not loop.last %}so‘m{% else %}ta{% endif %}</h4></div></div>{% endfor %}</div>
<div class="row g-3"><div class="col-xl-7"><div class="card p-3"><h5>Do‘konlar kredit limiti</h5><div class="table-responsive"><table class="table table-sm align-middle"><tr><th>Do‘kon</th><th>Qarz</th><th>Limit (0=cheksiz)</th><th></th></tr>{% for sh in shops %}<tr><td>{{sh.name}}</td><td>{{'{:,.0f}'.format(sh.debt or 0)}} so‘m</td><td><form method="post" action="/business_plus/credit" class="d-flex gap-1"><input type="hidden" name="shop_id" value="{{sh.id}}"><input class="form-control form-control-sm" style="width:125px" name="credit_limit" type="number" min="0" value="{{sh.credit_limit or 0}}"><button class="btn btn-sm btn-primary">Saqlash</button></form></td><td><a href="/shop_turnover/{{sh.id}}">Tarix</a></td></tr>{% endfor %}</table></div></div></div>
<div class="col-xl-5"><div class="card p-3"><h5>Joriy oy xarajatlari</h5>{% for e in expenses %}<div class="d-flex justify-content-between border-bottom py-2"><span>{{e.category}}</span><b>{{'{:,.0f}'.format(e.total)}} so‘m</b></div>{% else %}<p class="muted">Xarajat kiritilmagan.</p>{% endfor %}</div></div>
<div class="col-xl-6"><div class="card p-3"><h5>Telegram kunlik hisoboti</h5><p class="muted">Admin Telegramiga tushum, foyda, buyurtma va qarz hisoboti yuboriladi.</p><form method="post" action="/business_plus/report_settings" class="d-flex gap-2"><select class="form-select" name="enabled"><option value="1" {% if settings.enabled %}selected{% endif %}>Yoqilgan</option><option value="0" {% if not settings.enabled %}selected{% endif %}>O‘chirilgan</option></select><input class="form-control" type="time" name="send_time" value="{{settings.send_time}}"><button class="btn btn-primary">Saqlash</button></form></div></div>
<div class="col-xl-6"><div class="card p-3"><h5>Xoji Aka yordamchisi</h5><p class="muted">Savdo, foyda, agentlar va qarzdorlik bo‘yicha savol bering.</p><form method="post" action="/business_plus/assistant" class="d-flex gap-2"><input class="form-control" name="question" placeholder="Bugungi foyda yoki eng qarzdor do‘konlar?" required><button class="btn btn-dark">Javob olish</button></form></div></div></div>
{% elif section=='agents' %}
<div class="row g-3"><div class="col-xl-6"><div class="card p-3"><h5>Agentlar reytingi — bugungi savdo</h5><table class="table table-sm"><tr><th>#</th><th>Agent</th><th>Savdo</th></tr>{% for name,total in ranking %}<tr><td>{{loop.index}}</td><td>{{name}}</td><td>{{'{:,.0f}'.format(total)}} so‘m</td></tr>{% else %}<tr><td colspan="3">Bugun savdo yo‘q</td></tr>{% endfor %}</table></div></div>
<div class="col-xl-6"><div class="card p-3"><h5>Agent tashrifini GPS orqali qayd etish</h5><form method="post" action="/business_plus/gps_visit" id="gpsForm" class="row g-2"><div class="col-12"><select name="shop_id" class="form-select" required><option value="">Tashrif qilingan do‘kon</option>{% for sh in shops %}<option value="{{sh.id}}">{{sh.name}}</option>{% endfor %}</select></div><div class="col-12"><label class="form-label">Keyingi tashrif oralig‘i (kun)</label><input class="form-control" type="number" name="interval_days" value="7" min="1" max="60"></div><input type="hidden" name="latitude" id="lat"><input type="hidden" name="longitude" id="lon"><div class="col-12 d-flex gap-2"><button type="button" class="btn btn-outline-primary" onclick="gps()">📍 GPS olish</button><button class="btn btn-success">Tashrifni saqlash</button></div><small id="gpsStatus" class="muted">GPS faqat agent tugmani bosganda olinadi.</small></form></div></div></div>
{% elif section=='shops' %}
<div class="card p-3"><h5>Do‘konlar CRM — savdo tarixi va qarzdorlik</h5><div class="table-responsive"><table class="table table-sm align-middle"><tr><th>Do‘kon</th><th>Buyurtmalar</th><th>Umumiy oborot</th><th>Qarz</th><th>Oxirgi tashrif</th><th></th></tr>{% for c in crm %}<tr><td>{{c.shop.name}}</td><td>{{c.count}}</td><td>{{'{:,.0f}'.format(c.turnover)}} so‘m</td><td>{{'{:,.0f}'.format(c.shop.debt or 0)}} so‘m</td><td>{{c.shop.last_visit or '—'}}</td><td><a href="/shop_turnover/{{c.shop.id}}">Batafsil tarix</a></td></tr>{% endfor %}</table></div><hr><h6>So‘nggi agent tashriflari</h6>{% for v in visits %}<div class="border-bottom py-2">{{v.shop_name}} — {{v.agent_name}} — {{v.visit_date}} {% if v.latitude and v.longitude %}<a target="_blank" href="https://maps.google.com/?q={{v.latitude}},{{v.longitude}}">Xaritada ko‘rish</a>{% endif %}</div>{% else %}<span class="muted">Hali tashrif qayd etilmagan.</span>{% endfor %}</div>
{% elif section=='warehouse' %}
<div class="card p-3 mb-3 border border-primary-subtle"><div class="d-flex justify-content-between align-items-center flex-wrap gap-2"><div><h5 class="mb-1">📥 Postavshikdan partiyaviy kirim</h5><div class="muted">Bitta kirim hujjatida bir nechta mahsulot, postavshik va narxlarni kiriting; keyin kirimni tahrirlash mumkin.</div></div><a class="btn btn-primary" href="/stock_receipts">Kirim va postavshiklarni boshqarish</a></div></div>
<div class="row g-3"><div class="col-xl-6"><div class="card p-3"><h5>Shtrix-kod va minimal qoldiq</h5><form method="post" action="/business_plus/barcode" class="row g-2"><div class="col-6"><select class="form-select" name="product_id" required><option value="">Mahsulot</option>{% for p in products %}<option value="{{p.id}}">{{p.name}}</option>{% endfor %}</select></div><div class="col-6"><input class="form-control" name="barcode" placeholder="Shtrix-kod" required></div><div class="col-6"><input class="form-control" name="min_stock" type="number" min="0" step="0.01" placeholder="Minimal qoldiq"></div><div class="col-6"><button class="btn btn-primary w-100">Saqlash</button></div></form><form method="get" action="/business_plus/scan" class="d-flex gap-2 mt-3"><input class="form-control" name="barcode" placeholder="Skaner qilingan kod"><button class="btn btn-dark">Topish</button></form><hr><h6>Kam qolgan mahsulotlar</h6>{% for p in low %}<div class="text-danger border-bottom py-1">{{p.name}} — qoldiq {{p.stock}} (minimum {{p.min_stock}})</div>{% else %}<small class="muted">Kam qoldiq yo‘q yoki minimal limit belgilanmagan.</small>{% endfor %}</div></div>
<div class="col-xl-6"><div class="card p-3"><h5>Partiya va yaroqlilik muddati</h5><form method="post" action="/business_plus/batch" class="row g-2"><div class="col-6"><select class="form-select" name="product_name" required><option value="">Mahsulot</option>{% for p in products %}<option>{{p.name}}</option>{% endfor %}</select></div><div class="col-6"><input class="form-control" name="qty" type="number" min="0.01" step="0.01" placeholder="Miqdor" required></div><div class="col-4"><input class="form-control" name="batch_code" placeholder="Partiya №"></div><div class="col-4"><input class="form-control" name="produced_date" type="date"></div><div class="col-4"><input class="form-control" name="expiry_date" type="date"></div><div class="col-6"><input class="form-control" name="unit_cost" type="number" min="0" placeholder="Tannarx"></div><div class="col-6"><button class="btn btn-success w-100">Partiyani kirim qilish</button></div></form><hr><h6>30 kun ichida muddati tugaydigan partiyalar</h6>{% for b in batches %}<div class="text-danger border-bottom py-1">{{b.product_name}} — {{b.expiry_date}} — {{b.qty}}</div>{% else %}<small class="muted">Yaqin muddatli partiya yo‘q.</small>{% endfor %}</div></div></div>
{% elif section=='production' %}
<div class="row g-3 mb-3">
<div class="col-xl-6"><div class="card p-3 h-100"><h5>🥩 Xomashyo qo‘shish</h5><form method="post" action="/business_plus/raw_material/add" class="row g-2"><div class="col-6"><input class="form-control" name="name" placeholder="Masalan: Mol go‘shti" required></div><div class="col-3"><input class="form-control" name="unit" placeholder="kg/litr/dona" required></div><div class="col-3"><input class="form-control" name="min_stock" type="number" min="0" step="0.001" placeholder="Min. qoldiq"></div><div class="col-12"><button class="btn btn-primary">Xomashyo yaratish</button></div></form><hr><h6>📥 Xomashyo kirimi</h6><form method="post" action="/business_plus/raw_material/receipt" class="row g-2"><div class="col-5"><select class="form-select" name="material_id" required><option value="">Xomashyo</option>{% for m in raw_materials %}<option value="{{m.id}}">{{m.name}} ({{m.unit}})</option>{% endfor %}</select></div><div class="col-3"><input class="form-control" name="qty" type="number" min="0.001" step="0.001" placeholder="Miqdor" required></div><div class="col-3"><input class="form-control" name="unit_cost" type="number" min="0" step="0.01" placeholder="1 birlik narxi" required></div><div class="col-1"><button class="btn btn-success">+</button></div></form></div></div>
<div class="col-xl-6"><div class="card p-3 h-100"><h5>📋 Retsept yaratish / yangilash</h5><p class="muted small">Retseptdagi chiqish miqdori — tayyor mahsulot omborga qaysi birlikda kirishini bildiradi. Masalan, 100 qadoq yoki 10 kg.</p><form method="post" action="/business_plus/recipe/save" class="row g-2"><div class="col-6"><select class="form-select" name="product_id" required><option value="">Tayyor mahsulot</option>{% for p in products %}<option value="{{p.id}}">{{p.name}}</option>{% endfor %}</select></div><div class="col-3"><input class="form-control" name="output_qty" type="number" min="0.001" step="0.001" placeholder="Chiqish miqdori" required></div><div class="col-3"><input class="form-control" name="output_unit" placeholder="kg/qadoq/dona" required></div><div class="col-6"><input class="form-control" name="labor_cost" type="number" min="0" step="0.01" placeholder="Ish haqi (retsept partiyasi uchun)"></div><div class="col-6"><input class="form-control" name="overhead_cost" type="number" min="0" step="0.01" placeholder="Elektr/gaz/qadoq va boshqalar"></div><div class="col-12"><div class="d-flex justify-content-between align-items-center"><b class="small">Xomashyo sarfi</b><button type="button" class="btn btn-sm btn-outline-secondary" onclick="addRecipeRow()">+ Qator</button></div><div id="recipeRows">{% for i in range(4) %}<div class="row g-2 mt-1 recipe-row"><div class="col-7"><select class="form-select" name="material_id"><option value="">Xomashyo tanlang</option>{% for m in raw_materials %}<option value="{{m.id}}">{{m.name}} ({{m.unit}})</option>{% endfor %}</select></div><div class="col-5"><input class="form-control" name="material_qty" type="number" min="0" step="0.001" placeholder="Sarfi"></div></div>{% endfor %}</div></div><div class="col-12"><textarea class="form-control" name="note" rows="1" placeholder="Izoh (ixtiyoriy)"></textarea></div><div class="col-12"><button class="btn btn-primary">Retseptni saqlash</button></div></form></div></div>
<div class="col-xl-6"><div class="card p-3"><h5>🏭 Ishlab chiqarishni qayd etish</h5><p class="muted small">Retsept bo‘yicha xomashyo avtomatik sarflanadi. Omborda yetarli xomashyo bo‘lmasa, ishlab chiqarish saqlanmaydi.</p><form method="post" action="/business_plus/production/create" class="row g-2"><div class="col-12"><select class="form-select" name="product_id" required><option value="">Mahsulot / retsept</option>{% for r in recipes %}<option value="{{r.product_id}}">{{r.product_name}} — retsept: {{r.output_qty}} {{r.output_unit}}</option>{% endfor %}</select></div><div class="col-6"><input class="form-control" name="produced_qty" type="number" min="0.001" step="0.001" placeholder="Haqiqiy ishlab chiqarildi" required></div><div class="col-6"><input class="form-control" name="waste_qty" type="number" min="0" step="0.001" placeholder="Brak/chiqindi miqdori"></div><div class="col-4"><input class="form-control" name="batch_code" placeholder="Partiya №"></div><div class="col-4"><input class="form-control" name="produced_date" type="date"></div><div class="col-4"><input class="form-control" name="expiry_date" type="date"></div><div class="col-12"><input class="form-control" name="note" placeholder="Izoh / brak sababi"></div><div class="col-12"><button class="btn btn-success">Ishlab chiqarishni yakunlash va omborga kirim qilish</button></div></form></div></div>
<div class="col-xl-6"><div class="card p-3"><h5>📦 Xomashyo qoldiqlari</h5><div class="table-responsive"><table class="table table-sm"><tr><th>Nomi</th><th>Qoldiq</th><th>Birlik</th><th>O‘rtacha narx</th></tr>{% for m in raw_materials %}<tr><td>{{m.name}}</td><td>{{'%.3f'|format(m.stock)}}</td><td>{{m.unit}}</td><td>{{'{:,.0f}'.format(m.avg_cost)}} so‘m</td></tr>{% else %}<tr><td colspan="4">Xomashyo kiritilmagan.</td></tr>{% endfor %}</table></div></div></div>
<div class="col-12"><div class="card p-3"><h5>📚 Retseptlar va oxirgi ishlab chiqarishlar</h5><div class="table-responsive"><table class="table table-sm"><tr><th>Mahsulot</th><th>Retsept chiqishi</th><th>Mehnat</th><th>Qo‘shimcha</th><th></th></tr>{% for r in recipes %}<tr><td>{{r.product_name}}</td><td>{{r.output_qty}} {{r.output_unit}}</td><td>{{'{:,.0f}'.format(r.labor_cost)}} so‘m</td><td>{{'{:,.0f}'.format(r.overhead_cost)}} so‘m</td><td>{{r.item_count}} ta xomashyo</td></tr>{% else %}<tr><td colspan="5">Hali retsept yo‘q.</td></tr>{% endfor %}</table></div><hr><div class="table-responsive"><table class="table table-sm"><tr><th>Sana</th><th>Mahsulot</th><th>Miqdor</th><th>Brak</th><th>Jami tannarx</th><th>Birlik tannarxi</th><th>Partiya</th></tr>{% for b in production_batches %}<tr><td>{{b.produced_date}}</td><td>{{b.product_name}}</td><td>{{b.produced_qty}} {{b.output_unit}}</td><td>{{b.waste_qty}}</td><td>{{'{:,.0f}'.format(b.total_cost)}} so‘m</td><td>{{'{:,.0f}'.format(b.unit_cost)}} so‘m</td><td>{{b.batch_code or '—'}}</td></tr>{% else %}<tr><td colspan="7">Ishlab chiqarish hali qayd etilmagan.</td></tr>{% endfor %}</table></div></div></div>
<div class="col-12"><div class="card p-3"><h5>📝 Buyurtmalar asosida ishlab chiqarish rejasi</h5><p class="muted small">Yangi, tasdiqlangan va tayyorlanayotgan buyurtmalardagi mahsulotlar yig‘indisi.</p><div class="table-responsive"><table class="table table-sm"><tr><th>Mahsulot</th><th>Kerakli miqdor</th><th>Ombordagi qoldiq</th><th>Yetishmaydi</th></tr>{% for name,qty in production.items() %}{% set p=product_map.get(name) %}<tr><td>{{name}}</td><td>{{'%.2f'|format(qty)}}</td><td>{{p.stock if p else 0}}</td><td class="text-danger fw-bold">{{[qty-(p.stock if p else 0),0]|max}}</td></tr>{% else %}<tr><td colspan="4">Faol buyurtma yo‘q.</td></tr>{% endfor %}</table></div></div></div>
</div>
{% elif section=='delivery' %}
<div class="card p-3"><h5>Ekspeditor yetkazib berish marshruti</h5><p class="muted">GPS koordinatasi kiritilgan do‘konlarni taxminiy yaqinlik bo‘yicha tartiblaydi. Yo‘l holati va tirbandlik hisoblanmaydi.</p><a class="btn btn-primary" href="/business_plus/route">🚚 Marshrutni hisoblash</a></div>
{% endif %}
</main><script>function addRecipeRow(){const c=document.getElementById('recipeRows');const r=c.querySelector('.recipe-row').cloneNode(true);r.querySelector('select').selectedIndex=0;r.querySelector('input').value='';c.appendChild(r);}function gps(){let s=document.getElementById('gpsStatus');if(!navigator.geolocation){s.textContent='GPS qo‘llanmaydi';return;}s.textContent='GPS olinmoqda...';navigator.geolocation.getCurrentPosition(p=>{document.getElementById('lat').value=p.coords.latitude;document.getElementById('lon').value=p.coords.longitude;s.textContent='GPS olindi. Endi tashrifni saqlang.';},e=>s.textContent='GPS xatosi: '+e.message,{enableHighAccuracy:true,timeout:15000});}</script><script>document.addEventListener('DOMContentLoaded',()=>{const a=document.getElementById('exportCurrentPage');if(a){const p=new URLSearchParams(location.search);a.href='/export_excel?view='+encodeURIComponent('section:'+(p.get('section')||'finance'));}});</script></body></html>
'''

BUSINESS_PLUS_TEMPLATE = BUSINESS_PLUS_TEMPLATE.replace("</body>", _XA_NAVIGATION_V1 + "</body>", 1)

def ensure_business_plus_schema(conn):
    for sql in [
        "ALTER TABLE shops ADD COLUMN credit_limit REAL DEFAULT 0",
        "ALTER TABLE shops ADD COLUMN latitude REAL", "ALTER TABLE shops ADD COLUMN longitude REAL",
        "ALTER TABLE products ADD COLUMN barcode TEXT DEFAULT ''", "ALTER TABLE products ADD COLUMN min_stock REAL DEFAULT 0",
        "ALTER TABLE shop_visits ADD COLUMN latitude REAL", "ALTER TABLE shop_visits ADD COLUMN longitude REAL",
    ]:
        try: conn.execute(sql)
        except sqlite3.OperationalError: pass
    conn.execute('''CREATE TABLE IF NOT EXISTS stock_batches (id INTEGER PRIMARY KEY AUTOINCREMENT, product_name TEXT NOT NULL, batch_code TEXT DEFAULT '', qty REAL NOT NULL DEFAULT 0, produced_date TEXT DEFAULT '', expiry_date TEXT DEFAULT '', unit_cost REAL DEFAULT 0, created_at TEXT NOT NULL, actor TEXT DEFAULT '')''')
    try: conn.execute('ALTER TABLE stock_batches ADD COLUMN receipt_id INTEGER')
    except sqlite3.OperationalError: pass
    conn.execute('''CREATE TABLE IF NOT EXISTS suppliers (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE, phone TEXT DEFAULT '', note TEXT DEFAULT '', created_at TEXT DEFAULT '')''')
    conn.execute('''CREATE TABLE IF NOT EXISTS stock_receipts (id INTEGER PRIMARY KEY AUTOINCREMENT, supplier_id INTEGER, supplier_name TEXT NOT NULL DEFAULT '', invoice_no TEXT DEFAULT '', receipt_date TEXT NOT NULL, total_amount REAL DEFAULT 0, note TEXT DEFAULT '', actor TEXT DEFAULT '', created_at TEXT DEFAULT '')''')
    conn.execute('''CREATE TABLE IF NOT EXISTS stock_receipt_items (id INTEGER PRIMARY KEY AUTOINCREMENT, receipt_id INTEGER NOT NULL, product_id INTEGER, product_name TEXT NOT NULL, qty REAL NOT NULL, unit_cost REAL DEFAULT 0, optom_price REAL DEFAULT 0, batch_code TEXT DEFAULT '', produced_date TEXT DEFAULT '', expiry_date TEXT DEFAULT '')''')
    conn.execute('''CREATE TABLE IF NOT EXISTS staff_locations (id INTEGER PRIMARY KEY AUTOINCREMENT, tg_id INTEGER, staff_name TEXT, latitude REAL NOT NULL, longitude REAL NOT NULL, accuracy REAL DEFAULT 0, recorded_at TEXT NOT NULL, purpose TEXT DEFAULT 'Ish tashrifi')''')
    conn.execute('''CREATE TABLE IF NOT EXISTS daily_report_settings (id INTEGER PRIMARY KEY CHECK(id=1), enabled INTEGER DEFAULT 1, send_time TEXT DEFAULT '20:00')''')
    conn.execute("INSERT OR IGNORE INTO daily_report_settings (id,enabled,send_time) VALUES (1,0,'20:00')")
    # Ishlab chiqarish: xomashyo, retsept, partiya va harakatlar.
    conn.execute('''CREATE TABLE IF NOT EXISTS raw_materials (
        id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE COLLATE NOCASE,
        unit TEXT NOT NULL DEFAULT 'kg', stock REAL NOT NULL DEFAULT 0,
        avg_cost REAL NOT NULL DEFAULT 0, min_stock REAL NOT NULL DEFAULT 0,
        created_at TEXT DEFAULT '')''')
    conn.execute('''CREATE TABLE IF NOT EXISTS raw_material_movements (
        id INTEGER PRIMARY KEY AUTOINCREMENT, material_id INTEGER NOT NULL,
        qty_change REAL NOT NULL, unit_cost REAL DEFAULT 0, total_cost REAL DEFAULT 0,
        reason TEXT DEFAULT '', reference TEXT DEFAULT '', date TEXT NOT NULL, actor TEXT DEFAULT '')''')
    conn.execute('''CREATE TABLE IF NOT EXISTS production_recipes (
        id INTEGER PRIMARY KEY AUTOINCREMENT, product_id INTEGER NOT NULL UNIQUE,
        output_qty REAL NOT NULL, output_unit TEXT NOT NULL DEFAULT 'kg',
        labor_cost REAL DEFAULT 0, overhead_cost REAL DEFAULT 0, note TEXT DEFAULT '',
        updated_at TEXT DEFAULT '')''')
    conn.execute('''CREATE TABLE IF NOT EXISTS production_recipe_items (
        id INTEGER PRIMARY KEY AUTOINCREMENT, recipe_id INTEGER NOT NULL,
        material_id INTEGER NOT NULL, qty REAL NOT NULL)''')
    conn.execute('''CREATE TABLE IF NOT EXISTS production_batches (
        id INTEGER PRIMARY KEY AUTOINCREMENT, product_id INTEGER NOT NULL,
        product_name TEXT NOT NULL, recipe_id INTEGER, planned_qty REAL DEFAULT 0,
        produced_qty REAL NOT NULL, output_unit TEXT DEFAULT '', waste_qty REAL DEFAULT 0,
        raw_material_cost REAL DEFAULT 0, labor_cost REAL DEFAULT 0,
        overhead_cost REAL DEFAULT 0, total_cost REAL DEFAULT 0,
        unit_cost REAL DEFAULT 0, batch_code TEXT DEFAULT '', produced_date TEXT DEFAULT '',
        expiry_date TEXT DEFAULT '', note TEXT DEFAULT '', actor TEXT DEFAULT '', created_at TEXT NOT NULL)''')
    conn.commit()

def _plus_ok():
    return bool(session.get('logged_in'))

@app.route('/business_plus')
def business_plus():
    if not _plus_ok(): return redirect(url_for('login'))
    section=(request.args.get('section') or 'finance').strip().lower()
    section_titles={'finance':'Moliya va hisobot','agents':'Agentlar boshqaruvi','shops':'Do‘konlar CRM','warehouse':'Sklad va qoldiq','production':'Ishlab chiqarish rejasi','delivery':'Yetkazib berish'}
    if section not in section_titles: section='finance'
    today=datetime.now().strftime('%Y-%m-%d'); conn=get_db_connection(); ensure_business_plus_schema(conn)
    orders=conn.execute("SELECT * FROM orders WHERE substr(date,1,10)=? AND COALESCE(status,'') NOT IN ('Bekor','Bekor qilindi')",(today,)).fetchall()
    revenue=sum(safe_number(o['total_sum']) for o in orders); cost=sum(safe_number(o['cost_total']) for o in orders)
    exp=conn.execute("SELECT COALESCE(SUM(amount),0) s FROM expenses WHERE substr(date,1,10)=?",(today,)).fetchone()['s']
    debt=conn.execute('SELECT COALESCE(SUM(debt),0) s FROM shops').fetchone()['s']
    shops=conn.execute('SELECT * FROM shops ORDER BY debt DESC,name').fetchall(); products=conn.execute('SELECT * FROM products ORDER BY name').fetchall()
    batches=conn.execute("SELECT * FROM stock_batches WHERE expiry_date!='' AND expiry_date<=? ORDER BY expiry_date",((datetime.now()+timedelta(days=30)).strftime('%Y-%m-%d'),)).fetchall()
    visits=conn.execute('SELECT * FROM shop_visits ORDER BY id DESC LIMIT 30').fetchall()
    settings=conn.execute('SELECT * FROM daily_report_settings WHERE id=1').fetchone()
    expenses=conn.execute("SELECT COALESCE(NULLIF(reason,''),'Boshqa') category,SUM(amount) total FROM expenses WHERE substr(date,1,7)=? GROUP BY category ORDER BY total DESC",(today[:7],)).fetchall()
    ranking={}; production={}
    for o in orders: ranking[o['agent_name'] or 'Noma’lum']=ranking.get(o['agent_name'] or 'Noma’lum',0)+safe_number(o['total_sum'])
    for o in conn.execute("SELECT items_text FROM orders WHERE status IN ('Yangi','Tasdiqlandi','Tayyorlanmoqda')"):
        for item in parse_order_item_lines(o['items_text']): production[item['name']]=production.get(item['name'],0)+item['qty']
    low=[p for p in products if safe_number(p['min_stock'])>0 and safe_number(p['stock'])<=safe_number(p['min_stock'])]
    crm=[]
    for sh in shops:
        cnt=conn.execute("SELECT COUNT(*) n,COALESCE(SUM(total_sum),0) s FROM orders WHERE shop_name=? AND status!='Bekor'",(sh['name'],)).fetchone()
        crm.append({'shop':sh,'count':cnt['n'],'turnover':cnt['s']})
    product_map={p['name']:dict(p) for p in products}
    raw_materials=conn.execute('SELECT * FROM raw_materials ORDER BY name').fetchall()
    recipes=conn.execute('''SELECT r.*,p.name product_name,
        (SELECT COUNT(*) FROM production_recipe_items i WHERE i.recipe_id=r.id) item_count
        FROM production_recipes r JOIN products p ON p.id=r.product_id ORDER BY p.name''').fetchall()
    production_batches=conn.execute('SELECT * FROM production_batches ORDER BY id DESC LIMIT 30').fetchall()
    conn.close()
    return render_template_string(BUSINESS_PLUS_TEMPLATE,section=section,section_title=section_titles[section],today=today,revenue=revenue,cost=cost,exp=exp,debt=debt,orders=orders,shops=shops,products=products,batches=batches,visits=visits,settings=settings,expenses=expenses,ranking=sorted(ranking.items(),key=lambda x:x[1],reverse=True),production=production,low=low,crm=crm,product_map=product_map,raw_materials=raw_materials,recipes=recipes,production_batches=production_batches)

@app.route('/rahbar_mobile')
def director_mobile_dashboard():
    if not session.get('logged_in'):
        return redirect(url_for('login'))
    today = datetime.now().strftime('%Y-%m-%d')
    month = datetime.now().strftime('%Y-%m')
    conn = get_db_connection()
    try:
        r = conn.execute("SELECT COALESCE(SUM(total_sum),0) revenue,COALESCE(SUM(cost_total),0) cost,COUNT(*) n FROM orders WHERE substr(date,1,10)=? AND COALESCE(status,'') NOT IN ('Bekor','Bekor qilindi')", (today,)).fetchone()
        e = conn.execute("SELECT COALESCE(SUM(amount),0) total FROM expenses WHERE substr(date,1,10)=?", (today,)).fetchone()['total']
        debt = conn.execute('SELECT COALESCE(SUM(debt),0) FROM shops').fetchone()[0]
        top_debts = conn.execute('SELECT name,debt FROM shops WHERE COALESCE(debt,0)>0 ORDER BY debt DESC LIMIT 8').fetchall()
        products = conn.execute('SELECT name,stock,min_stock FROM products ORDER BY name').fetchall()
        low = [dict(x) for x in products if safe_number(x['min_stock'])>0 and safe_number(x['stock'])<=safe_number(x['min_stock'])]
        batches = conn.execute("SELECT product_name,expiry_date,qty FROM stock_batches WHERE expiry_date!='' AND expiry_date<=? ORDER BY expiry_date LIMIT 10", ((datetime.now()+timedelta(days=30)).strftime('%Y-%m-%d'),)).fetchall()
        workers = conn.execute("SELECT COUNT(*) FROM users WHERE lower(role) LIKE '%sex%' AND lower(role) NOT LIKE '%admin%'").fetchone()[0]
        attendance = conn.execute('SELECT COUNT(*) FROM staff_attendance WHERE work_date=? AND status IN (\'Keldi\',\'Keldi\')', (today,)).fetchone()[0]
        net = safe_number(r['revenue'])-safe_number(r['cost'])-safe_number(e)
    finally:
        conn.close()
    tpl=r"""<!doctype html><html lang="uz"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Xoji Aka — Rahbar paneli</title><link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet"><style>body{background:#f3f6fb;color:#172033}.wrap{max-width:1100px;margin:auto;padding:14px}.tile{border:0;border-radius:16px;box-shadow:0 4px 18px #15234a0d}.muted{color:#64748b}.metric{font-size:clamp(1.25rem,4vw,2rem);font-weight:800;overflow-wrap:anywhere}.quick a{min-width:125px}</style></head><body><main class="wrap"><div class="d-flex justify-content-between align-items-center flex-wrap gap-2 mb-3"><div><h3 class="mb-0">📱 Xoji Aka — Rahbar paneli</h3><small class="muted">{{today}} · Tezkor boshqaruv</small></div><a class="btn btn-outline-secondary" href="/workspace#tab-dashboard">To‘liq bosh panel</a></div><div class="row g-3 mb-3">{% for title,value,color in [('Bugungi tushum',revenue,'primary'),('Taxminiy sof foyda',net,'success'),('Umumiy do‘kon qarzi',debt,'danger'),('Buyurtmalar',orders,'dark')] %}<div class="col-6 col-lg-3"><div class="card tile p-3 h-100"><div class="muted small">{{title}}</div><div class="metric text-{{color}}">{{'{:,.0f}'.format(value)}}{% if title!='Buyurtmalar' %}<small class="fs-6"> so‘m</small>{% else %}<small class="fs-6"> ta</small>{% endif %}</div></div></div>{% endfor %}</div><div class="quick d-flex flex-wrap gap-2 mb-3"><a class="btn btn-primary" href="/workspace#tab-orders">🛒 Buyurtmalar</a><a class="btn btn-success" href="/workspace#tab-inventory">📦 Sklad</a><a class="btn btn-warning" href="/workspace#tab-kassa">💰 Kassa</a><a class="btn btn-outline-dark" href="/audit_history">📜 Harakatlar tarixi</a></div><div class="row g-3"><div class="col-lg-6"><div class="card tile p-3"><h5>💳 Eng katta qarzlar</h5>{% for x in debts %}<div class="d-flex justify-content-between border-bottom py-2 gap-2"><b>{{x.name}}</b><span class="text-danger fw-bold text-nowrap">{{'{:,.0f}'.format(x.debt)}} so‘m</span></div>{% else %}<small class="muted">Qarz mavjud emas.</small>{% endfor %}</div></div><div class="col-lg-6"><div class="card tile p-3"><h5>🔔 Ombor ogohlantirishlari</h5><div>Kam qoldiq: <b>{{low|length}}</b></div>{% for x in low %}<div class="text-danger small">{{x.name}} — {{x.stock}} / minimum {{x.min_stock}}</div>{% endfor %}<hr><div>Muddati 30 kun ichida tugaydigan partiyalar: <b>{{batches|length}}</b></div>{% for x in batches %}<div class="text-danger small">{{x.product_name}} — {{x.expiry_date}} — {{x.qty}}</div>{% endfor %}</div></div><div class="col-12"><div class="card tile p-3"><h5>🏭 Sex holati</h5><div>Xodimlar: <b>{{workers}}</b> · Bugun davomat qaydi bor: <b>{{attendance}}</b></div><small class="muted">Davomat va sex xodimlari ro‘yxati to‘liq bosh paneldagi Kassa / Davomat bo‘limida boshqariladi.</small></div></div></div></main></body></html>"""
    return render_template_string(tpl,today=today,revenue=safe_number(r['revenue']),net=net,debt=safe_number(debt),orders=int(r['n']),debts=top_debts,low=low,batches=batches,workers=workers,attendance=attendance)


@app.route('/global_search')
def global_search():
    if not session.get('logged_in'): return redirect(url_for('login'))
    q=(request.args.get('q') or '').strip()
    if not q: return redirect(url_for('index'))
    like='%'+q+'%'; conn=get_db_connection(); ensure_business_plus_schema(conn)
    shops=conn.execute('SELECT id,name,phone,debt FROM shops WHERE name LIKE ? OR phone LIKE ? ORDER BY name LIMIT 30',(like,like)).fetchall()
    products=conn.execute('SELECT id,name,category,stock FROM products WHERE name LIKE ? OR category LIKE ? ORDER BY name LIMIT 30',(like,like)).fetchall()
    orders=conn.execute('SELECT id,shop_name,agent_name,total_sum,date,status FROM orders WHERE CAST(id AS TEXT) LIKE ? OR shop_name LIKE ? OR agent_name LIKE ? OR items_text LIKE ? ORDER BY id DESC LIMIT 40',(like,like,like,like)).fetchall()
    staff=conn.execute('SELECT tg_id,name,phone,role FROM users WHERE name LIKE ? OR phone LIKE ? ORDER BY name LIMIT 30',(like,like)).fetchall()
    suppliers=conn.execute('SELECT id,name,phone,note FROM suppliers WHERE name LIKE ? OR phone LIKE ? ORDER BY name LIMIT 30',(like,like)).fetchall()
    receipts=conn.execute('SELECT id,supplier_name,invoice_no,receipt_date,total_amount FROM stock_receipts WHERE supplier_name LIKE ? OR invoice_no LIKE ? ORDER BY id DESC LIMIT 30',(like,like)).fetchall()
    conn.close()
    tpl='''<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet"><main class="container-fluid py-4"><div class="d-flex justify-content-between flex-wrap gap-2"><h3>🔎 Qidiruv: {{q}}</h3><a class="btn btn-outline-secondary" href="/workspace#tab-dashboard">Bosh panel</a></div><form class="input-group my-3" style="max-width:700px"><input class="form-control" name="q" value="{{q}}" placeholder="Do‘kon, mahsulot, buyurtma, postavshik..."><button class="btn btn-primary">Qidirish</button></form><div class="row g-3"><div class="col-lg-6"><div class="card p-3"><h5>Do‘konlar ({{shops|length}})</h5>{% for x in shops %}<div class="border-bottom py-2"><b>{{x.name}}</b> · Qarz {{'{:,.0f}'.format(x.debt or 0)}} so‘m · <a href="/shop_turnover/{{x.id}}">Tarix</a></div>{% else %}<small>Natija yo‘q</small>{% endfor %}</div></div><div class="col-lg-6"><div class="card p-3"><h5>Mahsulotlar ({{products|length}})</h5>{% for x in products %}<div class="border-bottom py-2"><b>{{x.name}}</b> · {{x.category}} · Qoldiq {{x.stock}} <a href="/workspace#tab-inventory">Sklad</a></div>{% else %}<small>Natija yo‘q</small>{% endfor %}</div></div><div class="col-lg-7"><div class="card p-3"><h5>Buyurtmalar ({{orders|length}})</h5>{% for x in orders %}<div class="border-bottom py-2">#{{x.id}} · <b>{{x.shop_name}}</b> · {{x.agent_name}} · {{'{:,.0f}'.format(x.total_sum or 0)}} so‘m · {{x.status}} · {{x.date}}</div>{% else %}<small>Natija yo‘q</small>{% endfor %}</div></div><div class="col-lg-5"><div class="card p-3"><h5>Xodimlar va agentlar ({{staff|length}})</h5>{% for x in staff %}<div class="border-bottom py-2"><b>{{x.name}}</b> · {{x.role}} · {{x.phone}}</div>{% else %}<small>Natija yo‘q</small>{% endfor %}</div></div><div class="col-lg-6"><div class="card p-3"><h5>Postavshiklar ({{suppliers|length}})</h5>{% for x in suppliers %}<div class="border-bottom py-2"><b>{{x.name}}</b> · {{x.phone}} · {{x.note}}</div>{% else %}<small>Natija yo‘q</small>{% endfor %}<a class="mt-2" href="/stock_receipts">Kirim va postavshiklarni boshqarish</a></div></div><div class="col-lg-6"><div class="card p-3"><h5>Kirim hujjatlari ({{receipts|length}})</h5>{% for x in receipts %}<div class="border-bottom py-2">#{{x.id}} · <b>{{x.supplier_name}}</b> · {{x.invoice_no or '—'}} · {{x.receipt_date}} · {{'{:,.0f}'.format(x.total_amount or 0)}} so‘m · <a href="/stock_receipt/{{x.id}}">Ochish / tahrirlash</a></div>{% else %}<small>Natija yo‘q</small>{% endfor %}</div></div></div></main>'''
    return render_template_string(tpl,q=q,shops=shops,products=products,orders=orders,staff=staff,suppliers=suppliers,receipts=receipts)

@app.route('/audit_history')
def audit_history():
    if not session.get('logged_in'): return redirect(url_for('login'))
    q=(request.args.get('q') or '').strip(); conn=get_db_connection()
    try:
        if q:
            like='%'+q+'%'; rows=conn.execute('SELECT * FROM audit_log WHERE actor LIKE ? OR action LIKE ? OR entity LIKE ? OR details LIKE ? ORDER BY id DESC LIMIT 500',(like,like,like,like)).fetchall()
        else: rows=conn.execute('SELECT * FROM audit_log ORDER BY id DESC LIMIT 300').fetchall()
    finally: conn.close()
    tpl='''<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet"><main class="container-fluid py-4"><div class="d-flex justify-content-between align-items-center flex-wrap gap-2"><h3>📜 Tizim harakatlari tarixi</h3><a class="btn btn-outline-secondary" href="/workspace#tab-dashboard">Bosh panel</a></div><form class="input-group my-3" style="max-width:520px"><input class="form-control" name="q" value="{{q}}" placeholder="Xodim, amal yoki tafsilot"><button class="btn btn-primary">Qidirish</button></form><div class="table-responsive card p-2"><table class="table table-sm table-striped"><thead><tr><th>Sana</th><th>Xodim</th><th>Amal</th><th>Bo‘lim</th><th>ID</th><th>Tafsilot</th></tr></thead><tbody>{% for r in rows %}<tr><td>{{r.date}}</td><td>{{r.actor}}</td><td>{{r.action}}</td><td>{{r.entity}}</td><td>{{r.entity_id}}</td><td style="min-width:240px">{{r.details}}</td></tr>{% else %}<tr><td colspan="6">Tarix yozuvlari topilmadi.</td></tr>{% endfor %}</tbody></table></div><small class="text-muted">Oxirgi 300 yozuv ko‘rsatiladi; qidiruvda 500 tagacha.</small></main>'''
    return render_template_string(tpl,rows=rows,q=q)

STOCK_RECEIPT_TEMPLATE = r'''<!doctype html><html lang="uz"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Xoji Aka — Postavshik va kirim</title><link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet"><style>body{background:#f4f6fb;color:#1e293b}.card{border:0;border-radius:14px;box-shadow:0 4px 18px #15234a0d}.muted{color:#64748b}.table td{vertical-align:middle}</style></head><body><main class="container-fluid p-3 p-lg-4"><div class="d-flex justify-content-between align-items-center flex-wrap gap-2 mb-3"><div><h3>📥 Postavshiklar va partiyaviy kirim</h3><div class="muted">Bitta hujjatda ko‘p mahsulot kirimi · kirimlarni keyin tahrirlash mumkin</div></div><a class="btn btn-outline-secondary" href="/business_plus?section=warehouse">← Skladga qaytish</a></div>
<div class="row g-3"><div class="col-xl-7"><div class="card p-3"><h5>{{ 'Kirimni tahrirlash #' ~ receipt.id if receipt else 'Yangi kirim hujjati' }}</h5><form method="post" action="{{ '/stock_receipt/' ~ receipt.id if receipt else '/stock_receipts' }}" id="receiptForm">{% if receipt %}<label>Tuzatish sababi</label><input class="form-control mb-2" name="correction_reason" required>{% endif %}<a href="/warehouse_history">Ombor o‘zgarishlari tarixi</a><div class="row g-2 mb-3"><div class="col-md-6"><label class="form-label">Postavshik nomi</label><input class="form-control" name="supplier_name" list="supplierList" value="{{receipt.supplier_name if receipt else ''}}" placeholder="Masalan: Baraka Trade" required><datalist id="supplierList">{% for sp in suppliers %}<option value="{{sp.name}}">{% endfor %}</datalist></div><div class="col-md-6"><label class="form-label">Telefon</label><input class="form-control" name="supplier_phone" value="{{supplier_phone}}" placeholder="+998..."></div><div class="col-md-4"><label class="form-label">Nakladnoy / hujjat №</label><input class="form-control" name="invoice_no" value="{{receipt.invoice_no if receipt else ''}}"></div><div class="col-md-4"><label class="form-label">Kirim sanasi</label><input class="form-control" type="date" name="receipt_date" value="{{receipt.receipt_date if receipt else today}}" required></div><div class="col-md-4"><label class="form-label">Izoh</label><input class="form-control" name="note" value="{{receipt.note if receipt else ''}}"></div></div><div class="d-flex justify-content-between align-items-center mb-2"><h6 class="mb-0">Kirim qilinadigan mahsulotlar</h6><button type="button" class="btn btn-sm btn-outline-primary" onclick="addRow()">+ Mahsulot qo‘shish</button></div><div class="table-responsive"><table class="table table-sm table-bordered" id="itemsTable"><thead><tr><th style="min-width:170px">Mahsulot</th><th>Miqdor</th><th>Kelish narxi</th><th>Optom narxi</th><th>Partiya №</th><th>Ishlab chiqarilgan</th><th>Yaroqlilik</th><th></th></tr></thead><tbody>{% for it in items %}<tr><td><select class="form-select form-select-sm" name="product_id[]" required><option value="">Mahsulot</option>{% for p in products %}<option value="{{p.id}}" {% if p.id==it.product_id %}selected{% endif %}>{{p.name}}</option>{% endfor %}</select></td><td><input class="form-control form-control-sm" type="number" min="0.001" step="0.001" name="qty[]" value="{{it.qty}}" required></td><td><input class="form-control form-control-sm" type="number" min="0" step="any" name="unit_cost[]" value="{{it.unit_cost}}" required></td><td><input class="form-control form-control-sm" type="number" min="0" step="any" name="optom_price[]" value="{{it.optom_price}}"></td><td><input class="form-control form-control-sm" name="batch_code[]" value="{{it.batch_code}}"></td><td><input class="form-control form-control-sm" type="date" name="produced_date[]" value="{{it.produced_date}}"></td><td><input class="form-control form-control-sm" type="date" name="expiry_date[]" value="{{it.expiry_date}}"></td><td><button type="button" class="btn btn-sm btn-outline-danger" onclick="this.closest('tr').remove()">×</button></td></tr>{% else %}<tr><td><select class="form-select form-select-sm" name="product_id[]" required><option value="">Mahsulot</option>{% for p in products %}<option value="{{p.id}}">{{p.name}}</option>{% endfor %}</select></td><td><input class="form-control form-control-sm" type="number" min="0.001" step="0.001" name="qty[]" required></td><td><input class="form-control form-control-sm" type="number" min="0" step="any" name="unit_cost[]" required></td><td><input class="form-control form-control-sm" type="number" min="0" step="any" name="optom_price[]"></td><td><input class="form-control form-control-sm" name="batch_code[]"></td><td><input class="form-control form-control-sm" type="date" name="produced_date[]"></td><td><input class="form-control form-control-sm" type="date" name="expiry_date[]"></td><td><button type="button" class="btn btn-sm btn-outline-danger" onclick="this.closest('tr').remove()">×</button></td></tr>{% endfor %}</tbody></table></div><div class="d-flex justify-content-end align-items-center py-2"><span class="fw-bold">Taxminiy kirim jami: <span class="text-success" id="receiptTotalPreview">0</span> so‘m</span></div><button class="btn btn-success w-100 mt-2">{{'O‘zgarishlarni saqlash' if receipt else 'Barcha mahsulotlarni bitta hujjat bilan kirim qilish'}}</button></form></div></div>
<div class="col-xl-5"><div class="card p-3"><h5>🏢 Postavshiklar</h5><p class="muted small">Avval postavshikni shu yerda ro‘yxatga qo‘shing. Keyin kirim hujjatida ro‘yxatdan tanlaysiz. Har bir postavshik nomi, telefoni va izohini keyin tahrirlash mumkin.</p><form method="post" action="/supplier/add" class="border rounded p-2 mb-3"><div class="mb-2"><label class="form-label small fw-bold">Yangi postavshik nomi</label><input class="form-control" name="name" placeholder="Masalan: Baraka Trade" required></div><div class="row g-2"><div class="col-6"><input class="form-control" name="phone" placeholder="Telefon"></div><div class="col-6"><input class="form-control" name="note" placeholder="Izoh"></div></div><button class="btn btn-success w-100 mt-2">+ Postavshikni saqlash</button></form><h6 class="fw-bold">Mavjud postavshiklar ({{suppliers|length}})</h6>{% for sp in suppliers %}<form method="post" action="/supplier/{{sp.id}}/edit" class="row g-2 border-bottom py-2"><div class="col-5"><input class="form-control form-control-sm" name="name" value="{{sp.name}}" required></div><div class="col-4"><input class="form-control form-control-sm" name="phone" value="{{sp.phone}}" placeholder="Telefon"></div><div class="col-3"><button class="btn btn-sm btn-outline-primary w-100">Saqlash</button></div><div class="col-12"><input class="form-control form-control-sm" name="note" value="{{sp.note}}" placeholder="Izoh"></div></form>{% else %}<p class="muted">Hali postavshik qo‘shilmagan. Yuqoridagi forma orqali birinchi postavshikni kiriting.</p>{% endfor %}</div></div></div>
<div class="card p-3 mt-3"><h5>📚 Kirim hujjatlari tarixi</h5><div class="table-responsive"><table class="table table-sm table-hover"><thead><tr><th>Sana</th><th>Postavshik</th><th>Hujjat №</th><th>Mahsulotlar</th><th>Jami</th><th></th></tr></thead><tbody>{% for r in receipts %}<tr><td>{{r.receipt_date}}</td><td>{{r.supplier_name}}</td><td>{{r.invoice_no or '—'}}</td><td>{{r.item_count}} xil</td><td>{{'{:,.0f}'.format(r.total_amount)}} so‘m</td><td><a class="btn btn-sm btn-outline-primary" href="/stock_receipt/{{r.id}}">Tahrirlash</a></td></tr>{% else %}<tr><td colspan="6" class="text-center muted">Kirim hujjatlari hali yo‘q.</td></tr>{% endfor %}</tbody></table></div></div></main>
<script>const productOptions={{ product_options|safe }};function calcReceiptTotal(){let total=0;document.querySelectorAll('#itemsTable tbody tr').forEach(tr=>{const q=parseFloat(tr.querySelector('[name="qty[]"]')?.value||0)||0;const c=parseFloat(tr.querySelector('[name="unit_cost[]"]')?.value||0)||0;total+=q*c;});const el=document.getElementById('receiptTotalPreview');if(el)el.textContent=new Intl.NumberFormat('uz-UZ',{maximumFractionDigits:0}).format(total);}function addRow(){const tr=document.createElement('tr');tr.innerHTML='<td><select class="form-select form-select-sm" name="product_id[]" required>'+productOptions+'</select></td><td><input class="form-control form-control-sm" type="number" min="0.001" step="0.001" name="qty[]" required></td><td><input class="form-control form-control-sm" type="number" min="0" step="any" name="unit_cost[]" required></td><td><input class="form-control form-control-sm" type="number" min="0" step="any" name="optom_price[]"></td><td><input class="form-control form-control-sm" name="batch_code[]"></td><td><input class="form-control form-control-sm" type="date" name="produced_date[]"></td><td><input class="form-control form-control-sm" type="date" name="expiry_date[]"></td><td><button type="button" class="btn btn-sm btn-outline-danger" onclick="this.closest(\'tr\').remove();calcReceiptTotal()">×</button></td>';document.querySelector('#itemsTable tbody').appendChild(tr);calcReceiptTotal();}document.addEventListener('input',e=>{if(e.target.matches('[name="qty[]"],[name="unit_cost[]"]'))calcReceiptTotal();});document.addEventListener('click',e=>{if(e.target.closest('#itemsTable .btn-outline-danger'))setTimeout(calcReceiptTotal,0);});document.addEventListener('DOMContentLoaded',calcReceiptTotal);calcReceiptTotal();</script></body></html>''' 

STOCK_RECEIPT_TEMPLATE = STOCK_RECEIPT_TEMPLATE.replace("</body>", _XA_NAVIGATION_V1 + "</body>", 1)


def _stock_receipt_page(receipt_id=None):
    conn=get_db_connection(); ensure_business_plus_schema(conn)
    suppliers=conn.execute('SELECT * FROM suppliers ORDER BY name').fetchall()
    products=conn.execute('SELECT id,name FROM products ORDER BY name').fetchall()
    receipt=None; items=[]; supplier_phone=''
    if receipt_id:
        receipt=conn.execute('SELECT * FROM stock_receipts WHERE id=?',(receipt_id,)).fetchone()
        if not receipt:
            conn.close(); return 'Kirim hujjati topilmadi.',404
        items=conn.execute('SELECT * FROM stock_receipt_items WHERE receipt_id=? ORDER BY id',(receipt_id,)).fetchall()
        sp=conn.execute('SELECT phone FROM suppliers WHERE id=?',(receipt['supplier_id'],)).fetchone() if receipt['supplier_id'] else None
        supplier_phone=sp['phone'] if sp else ''
    receipts=conn.execute('SELECT r.*,COUNT(i.id) item_count FROM stock_receipts r LEFT JOIN stock_receipt_items i ON i.receipt_id=r.id GROUP BY r.id ORDER BY r.id DESC LIMIT 100').fetchall()
    conn.close()
    import json as _json
    opts='<option value="">Mahsulot</option>'+''.join(f'<option value="{int(p["id"])}">{str(p["name"]).replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")}</option>' for p in products)
    return render_template_string(STOCK_RECEIPT_TEMPLATE,receipt=receipt,items=items,suppliers=suppliers,products=products,supplier_phone=supplier_phone,receipts=receipts,today=datetime.now().strftime('%Y-%m-%d'),product_options=_json.dumps(opts))


def xa_active_schema(conn):
    for table in ('shops','products'):
        cols={row[1] for row in conn.execute(f'PRAGMA table_info({table})')}
        if cols and 'xa_active_flag' not in cols:
            try: conn.execute(f'ALTER TABLE {table} ADD COLUMN xa_active_flag INTEGER NOT NULL DEFAULT 1')
            except sqlite3.OperationalError:
                if 'xa_active_flag' not in {row[1] for row in conn.execute(f'PRAGMA table_info({table})')}: raise

@app.post('/update_shop/<int:entity_id>/active')
@app.post('/update_product/<int:entity_id>/active')
def xa_entity_active(entity_id):
    if not session.get('logged_in') or not session.get('tenant_id') or (session.get('role') not in ('admin','platform_owner') and not session.get('xa_owner')): abort(403)
    xa_pro_post()
    table='shops' if request.path.startswith('/update_shop/') else 'products'
    flag=1 if request.form.get('active')=='1' else 0
    c=get_db_connection()
    try:
        c.execute('BEGIN IMMEDIATE')
        row=c.execute(f'SELECT * FROM {table} WHERE id=?',(entity_id,)).fetchone()
        if not row: abort(404)
        if table=='products' and not flag and safe_number(row['stock'])!=0: return 'Avval mahsulot qoldig‘ini tartibga keltiring.',400
        if table=='products' and flag and c.execute('SELECT 1 FROM products WHERE id<>? AND xa_active_flag=1 AND lower(trim(name))=lower(trim(?))',(entity_id,row['name'])).fetchone(): return 'Shu nomdagi faol mahsulot mavjud.',400
        c.execute(f'UPDATE {table} SET xa_active_flag=? WHERE id=?',(flag,entity_id))
        if table=='products' and not flag: c.execute('UPDATE catalog_items SET active=0 WHERE product_id=?',(entity_id,))
        log_audit(c,'Faollik o‘zgartirildi',table,entity_id,str(flag)); c.commit()
    finally: c.close()
    return redirect(url_for('index')+('#tab-clients' if table=='shops' else '#tab-inventory'))

def warehouse_audit_connection(conn):
    xa_active_schema(conn)
    # Temporary triggers are connection-local; the journal itself is durable.
    conn.execute("CREATE TABLE IF NOT EXISTS warehouse_changes (id INTEGER PRIMARY KEY, entity TEXT, entity_id INTEGER, action TEXT, before_data TEXT, after_data TEXT, actor TEXT, reason TEXT, created_at TEXT)")
    def actor():
        if has_request_context():
            return str(session.get('username') or ('APK' if request.path.startswith('/apk/') else 'Web'))
        return 'Telegram / tizim'
    conn.create_function('xa_actor',0,actor)
    conn.create_function('xa_reason',0,lambda: str(request.form.get('correction_reason') or request.path) if has_request_context() and not request.path.startswith('/apk/') else 'APK / tizim')
    for table, cols in {'products':['name','stock','cost_price','optom_price','chakana_price','category'], 'stock_receipts':['supplier_name','invoice_no','receipt_date','total_amount','note'], 'stock_receipt_items':['receipt_id','product_id','product_name','qty','unit_cost','optom_price','batch_code','produced_date','expiry_date']}.items():
        if not conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",(table,)).fetchone(): continue
        def snapshot(prefix):
            return 'json_object('+','.join("'%s',%s.%s"%(c,prefix,c) for c in cols)+')'
        for action in ('INSERT','UPDATE','DELETE'):
            before=snapshot('OLD') if action!='INSERT' else 'NULL'
            after=snapshot('NEW') if action!='DELETE' else 'NULL'
            ident='OLD.id' if action=='DELETE' else 'NEW.id'
            condition=' WHEN '+before+' IS NOT '+after if action=='UPDATE' else ''
            conn.execute(f"CREATE TEMP TRIGGER IF NOT EXISTS xa_audit_{table}_{action} AFTER {action} ON main.{table}{condition} BEGIN INSERT INTO warehouse_changes(entity,entity_id,action,before_data,after_data,actor,reason,created_at) VALUES('{table}',{ident},'{action}',{before},{after},xa_actor(),xa_reason(),datetime('now','+5 hours')); END")
    return conn

@app.route('/warehouse_history')
def warehouse_history():
    if not session.get('tenant_id') or not session.get('logged_in') or session.get('role') not in ('admin','platform_owner'): return 'Ruxsat yo‘q',403
    if 'inventory' not in xa_modules(xa_tenant(session['tenant_id'])): return 'Ruxsat yo‘q',403
    with get_db_connection() as c:
        rows=c.execute('SELECT * FROM warehouse_changes ORDER BY id DESC LIMIT 500').fetchall()
    if request.args.get('excel')=='1':
        w=Workbook(); sh=w.active; sh.append(['ID','Obyekt','Obyekt ID','Amal','Oldingi','Keyingi','Xodim','Sabab','Sana'])
        for r in rows:
            sh.append([("'"+v if isinstance(v,str) and v.startswith(('=','+','-','@')) else v) for v in tuple(r)])
        b=io.BytesIO(); w.save(b); b.seek(0); return send_file(b,as_attachment=True,download_name='ombor_tarixi.xlsx')
    return render_template_string('<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width"><style>body{font:15px Arial;margin:24px;color:#12243b}table{border-collapse:collapse;width:100%}td,th{padding:9px;border:1px solid #ddd;overflow-wrap:anywhere}pre{white-space:pre-wrap;max-width:400px}a{color:#2563eb}</style><a href="/workspace">Bosh panel</a> · <a href="/stock_receipts">Kirimlar</a> · <a href="?excel=1">Excel eksport</a><h2>Ombor o‘zgarishlari tarixi</h2><p>Oxirgi 500 ta yangi operatsiya. Vaqt: Toshkent.</p><table><tr><th>Sana / xodim</th><th>Obyekt / amal</th><th>Oldingi</th><th>Keyingi</th><th>Sabab</th></tr>{% for r in rows %}<tr><td>{{r.created_at}}<br>{{r.actor}}</td><td>{{r.entity}} #{{r.entity_id}} {{r.action}}</td><td><pre>{{r.before_data or \'—\'}}</pre></td><td><pre>{{r.after_data or \'—\'}}</pre></td><td>{{r.reason}}</td></tr>{% endfor %}</table>',rows=rows)

@app.route('/stock_receipts',methods=['GET','POST'])
def stock_receipts():
    if not session.get('logged_in'): return redirect(url_for('login'))
    if request.method=='GET': return _stock_receipt_page()
    supplier_name=(request.form.get('supplier_name') or '').strip()
    if not supplier_name: return 'Postavshik nomini kiriting.',400
    pids=request.form.getlist('product_id[]'); qtys=request.form.getlist('qty[]'); costs=request.form.getlist('unit_cost[]'); prices=request.form.getlist('optom_price[]'); codes=request.form.getlist('batch_code[]'); produced_dates=request.form.getlist('produced_date[]'); expiries=request.form.getlist('expiry_date[]')
    lines=[]
    for i,pid in enumerate(pids):
        if not pid: continue
        try: q=float(qtys[i]); c=float(costs[i] or 0); op=float(prices[i] or 0)
        except (ValueError,IndexError): return 'Mahsulot miqdori yoki narxi noto‘g‘ri.',400
        if q<=0 or c<0 or op<0: return 'Miqdor musbat, narxlar manfiy bo‘lmasligi kerak.',400
        lines.append((int(pid),q,c,op,codes[i] if i<len(codes) else '',produced_dates[i] if i<len(produced_dates) else '',expiries[i] if i<len(expiries) else ''))
    if not lines: return 'Kamida bitta mahsulot qo‘shing.',400
    conn=get_db_connection(); ensure_business_plus_schema(conn)
    try:
        sp=conn.execute('SELECT * FROM suppliers WHERE name=? COLLATE NOCASE',(supplier_name,)).fetchone()
        if sp: sid=sp['id']; conn.execute('UPDATE suppliers SET phone=? WHERE id=?',(request.form.get('supplier_phone','').strip(),sid))
        else:
            cur=conn.execute('INSERT INTO suppliers(name,phone,note,created_at) VALUES(?,?,?,?)',(supplier_name,request.form.get('supplier_phone','').strip(),' ',datetime.now().strftime('%Y-%m-%d %H:%M:%S'))); sid=cur.lastrowid
        date=request.form.get('receipt_date') or datetime.now().strftime('%Y-%m-%d'); stamp=datetime.now().strftime('%Y-%m-%d %H:%M:%S'); total=0
        cur=conn.execute('INSERT INTO stock_receipts(supplier_id,supplier_name,invoice_no,receipt_date,total_amount,note,actor,created_at) VALUES(?,?,?,?,?,?,?,?)',(sid,supplier_name,request.form.get('invoice_no','').strip(),date,0,request.form.get('note','').strip(),current_actor(),stamp)); rid=cur.lastrowid
        for pid,q,c,op,code,produced,expiry in lines:
            pr=conn.execute('SELECT * FROM products WHERE id=?',(pid,)).fetchone()
            if not pr: raise ValueError('Mahsulot topilmadi.')
            amount=q*c; total+=amount
            conn.execute('INSERT INTO stock_receipt_items(receipt_id,product_id,product_name,qty,unit_cost,optom_price,batch_code,produced_date,expiry_date) VALUES(?,?,?,?,?,?,?,?,?)',(rid,pid,pr['name'],q,c,op,code,produced,expiry))
            conn.execute('UPDATE products SET stock=COALESCE(stock,0)+?,cost_price=?,optom_price=CASE WHEN ?>0 THEN ? ELSE optom_price END WHERE id=?',(q, (max(0,float(pr['stock'] or 0))*float(pr['cost_price'] or 0)+q*c)/(max(0,float(pr['stock'] or 0))+q),op,op,pid))
            record_stock_movement(conn,pr['name'],q,'Postavshik kirimi',f'{supplier_name} / #{rid}')
            if code or produced or expiry:
                conn.execute('INSERT INTO stock_batches(product_name,batch_code,qty,produced_date,expiry_date,unit_cost,created_at,actor,receipt_id) VALUES(?,?,?,?,?,?,?,?,?)',(pr['name'],code,q,produced,expiry,c,stamp,current_actor(),rid))
        conn.execute('UPDATE stock_receipts SET total_amount=? WHERE id=?',(total,rid)); log_audit(conn,'Postavshikdan partiyaviy kirim','stock_receipt',rid,f'{supplier_name}; {len(lines)} mahsulot; jami={total}')
        conn.commit()
    except Exception as e:
        conn.rollback(); conn.close(); app.logger.exception('Partiyaviy kirim saqlashda xato'); return f'Kirim saqlanmadi: {e}',400
    conn.close(); return redirect(url_for('stock_receipt_edit',receipt_id=rid))

@app.route('/stock_receipt/<int:receipt_id>',methods=['GET','POST'])
def stock_receipt_edit(receipt_id):
    if not session.get('logged_in'): return redirect(url_for('login'))
    if request.method=='GET': return _stock_receipt_page(receipt_id)
    if not request.form.get('correction_reason','').strip(): return 'Tuzatish sababini kiriting.',400
    supplier_name=(request.form.get('supplier_name') or '').strip()
    pids=request.form.getlist('product_id[]'); qtys=request.form.getlist('qty[]'); costs=request.form.getlist('unit_cost[]'); prices=request.form.getlist('optom_price[]'); codes=request.form.getlist('batch_code[]'); produced_dates=request.form.getlist('produced_date[]'); expiries=request.form.getlist('expiry_date[]')
    lines=[]
    for i,pid in enumerate(pids):
        if not pid: continue
        try: q=float(qtys[i]); c=float(costs[i] or 0); op=float(prices[i] or 0)
        except (ValueError,IndexError): return 'Miqdor yoki narx noto‘g‘ri.',400
        if q<=0 or c<0 or op<0: return 'Miqdor musbat, narx manfiy bo‘lmasligi kerak.',400
        lines.append((int(pid),q,c,op,codes[i] if i<len(codes) else '',produced_dates[i] if i<len(produced_dates) else '',expiries[i] if i<len(expiries) else ''))
    if not supplier_name or not lines: return 'Postavshik va kamida bitta mahsulot shart.',400
    conn=get_db_connection(); ensure_business_plus_schema(conn)
    try:
        old=conn.execute('SELECT * FROM stock_receipts WHERE id=?',(receipt_id,)).fetchone()
        if not old: raise ValueError('Kirim hujjati topilmadi.')
        old_items=conn.execute('SELECT product_id,qty FROM stock_receipt_items WHERE receipt_id=?',(receipt_id,)).fetchall()
        old_totals={}
        for x in old_items:
            if x['product_id']: old_totals[x['product_id']]=old_totals.get(x['product_id'],0)+float(x['qty'] or 0)
        new_totals={}
        for x in lines: new_totals[x[0]]=new_totals.get(x[0],0)+x[1]
        for pid in set(old_totals)|set(new_totals):
            pr=conn.execute('SELECT name,stock FROM products WHERE id=?',(pid,)).fetchone()
            if not pr: raise ValueError('Kirimdagi mahsulot bazadan topilmadi.')
            delta=new_totals.get(pid,0)-old_totals.get(pid,0)
            if float(pr['stock'] or 0)+delta<0: raise ValueError('Tuzatish qoldiqni manfiy qiladi.')
            if delta: conn.execute('UPDATE products SET stock=COALESCE(stock,0)+? WHERE id=?',(delta,pid)); record_stock_movement(conn,pr['name'],delta,'Kirim hujjati tahriri',f'#{receipt_id}')
        sp=conn.execute('SELECT * FROM suppliers WHERE name=? COLLATE NOCASE',(supplier_name,)).fetchone()
        if sp: sid=sp['id']; conn.execute('UPDATE suppliers SET phone=? WHERE id=?',(request.form.get('supplier_phone','').strip(),sid))
        else: sid=conn.execute('INSERT INTO suppliers(name,phone,created_at) VALUES(?,?,?)',(supplier_name,request.form.get('supplier_phone','').strip(),datetime.now().strftime('%Y-%m-%d %H:%M:%S'))).lastrowid
        conn.execute('UPDATE stock_receipts SET supplier_id=?,supplier_name=?,invoice_no=?,receipt_date=?,note=? WHERE id=?',(sid,supplier_name,request.form.get('invoice_no','').strip(),request.form.get('receipt_date') or old['receipt_date'],request.form.get('note','').strip(),receipt_id))
        conn.execute('DELETE FROM stock_receipt_items WHERE receipt_id=?',(receipt_id,)); conn.execute('DELETE FROM stock_batches WHERE receipt_id=?',(receipt_id,)); total=0; stamp=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        for pid,q,c,op,code,produced,expiry in lines:
            pr=conn.execute('SELECT * FROM products WHERE id=?',(pid,)).fetchone(); amount=q*c; total+=amount
            conn.execute('INSERT INTO stock_receipt_items(receipt_id,product_id,product_name,qty,unit_cost,optom_price,batch_code,produced_date,expiry_date) VALUES(?,?,?,?,?,?,?,?,?)',(receipt_id,pid,pr['name'],q,c,op,code,produced,expiry))
            conn.execute('UPDATE products SET cost_price=?,optom_price=CASE WHEN ?>0 THEN ? ELSE optom_price END WHERE id=?',(c,op,op,pid))
            if code or produced or expiry: conn.execute('INSERT INTO stock_batches(product_name,batch_code,qty,produced_date,expiry_date,unit_cost,created_at,actor,receipt_id) VALUES(?,?,?,?,?,?,?,?,?)',(pr['name'],code,q,produced,expiry,c,stamp,current_actor(),receipt_id))
        conn.execute('UPDATE stock_receipts SET total_amount=? WHERE id=?',(total,receipt_id)); log_audit(conn,'Postavshik kirimi tahrirlandi','stock_receipt',receipt_id,f'{supplier_name}; {len(lines)} mahsulot; jami={total}')
        conn.commit()
    except Exception as e:
        conn.rollback(); conn.close(); app.logger.exception('Partiyaviy kirim tahririda xato'); return f'O‘zgarish saqlanmadi: {e}',400
    conn.close(); return redirect(url_for('stock_receipt_edit',receipt_id=receipt_id))

@app.route('/supplier/add',methods=['POST'])
def supplier_add():
    if not session.get('logged_in'): return redirect(url_for('login'))
    name=(request.form.get('name') or '').strip()
    phone=(request.form.get('phone') or '').strip()
    note=(request.form.get('note') or '').strip()
    if not name: return 'Postavshik nomini kiriting.',400
    conn=get_db_connection(); ensure_business_plus_schema(conn)
    try:
        existing=conn.execute('SELECT id FROM suppliers WHERE name=? COLLATE NOCASE',(name,)).fetchone()
        if existing:
            conn.execute('UPDATE suppliers SET phone=?,note=? WHERE id=?',(phone,note,existing['id']))
            supplier_id=existing['id']
            action='Postavshik ma’lumotlari yangilandi'
        else:
            supplier_id=conn.execute('INSERT INTO suppliers(name,phone,note,created_at) VALUES(?,?,?,?)',(name,phone,note,datetime.now().strftime('%Y-%m-%d %H:%M:%S'))).lastrowid
            action='Yangi postavshik qo‘shildi'
        log_audit(conn,action,'supplier',supplier_id,f'{name}; telefon={phone}')
        conn.commit()
    except sqlite3.IntegrityError:
        conn.rollback(); conn.close(); return 'Bu postavshik nomi allaqachon mavjud.',400
    conn.close()
    return redirect(url_for('stock_receipts'))


@app.route('/supplier/<int:supplier_id>/edit',methods=['POST'])
def supplier_edit(supplier_id):
    if not session.get('logged_in'): return redirect(url_for('login'))
    name=(request.form.get('name') or '').strip()
    if not name: return 'Postavshik nomi bo‘sh bo‘lmasin.',400
    conn=get_db_connection(); ensure_business_plus_schema(conn)
    try:
        conn.execute('UPDATE suppliers SET name=?,phone=?,note=? WHERE id=?',(name,request.form.get('phone','').strip(),request.form.get('note','').strip(),supplier_id)); conn.execute('UPDATE stock_receipts SET supplier_name=? WHERE supplier_id=?',(name,supplier_id)); log_audit(conn,'Postavshik tahrirlandi','supplier',supplier_id,f'{name}; telefon={request.form.get("phone","").strip()}'); conn.commit()
    except sqlite3.IntegrityError: conn.rollback(); conn.close(); return 'Bu nomdagi postavshik allaqachon mavjud.',400
    conn.close(); return redirect(url_for('stock_receipts'))

@app.route('/business_plus/credit',methods=['POST'])
def business_plus_credit():
    if not _plus_ok(): return redirect(url_for('login'))
    sid=int(safe_number(request.form.get('shop_id'),0,minimum=1)); limit=safe_number(request.form.get('credit_limit'),0,minimum=0)
    conn=get_db_connection(); ensure_business_plus_schema(conn); old=conn.execute('SELECT credit_limit FROM shops WHERE id=?',(sid,)).fetchone(); conn.execute('UPDATE shops SET credit_limit=? WHERE id=?',(limit,sid)); log_audit(conn,'Kredit limiti o‘zgartirildi','shop',sid,f"Eski={safe_number(old['credit_limit']) if old else 0:.0f}; yangi={limit:.0f}"); conn.commit(); conn.close(); return redirect(url_for('business_plus', section='finance'))

@app.route('/business_plus/barcode',methods=['POST'])
def business_plus_barcode():
    if not _plus_ok(): return redirect(url_for('login'))
    pid=int(safe_number(request.form.get('product_id'),0,minimum=1)); code=(request.form.get('barcode') or '').strip(); minimum=safe_number(request.form.get('min_stock'),0,minimum=0)
    conn=get_db_connection(); ensure_business_plus_schema(conn); old=conn.execute('SELECT barcode,min_stock,name FROM products WHERE id=?',(pid,)).fetchone(); conn.execute('UPDATE products SET barcode=?,min_stock=? WHERE id=?',(code,minimum,pid)); log_audit(conn,'Shtrix-kod yoki minimal qoldiq tahrirlandi','product',pid,f"mahsulot={old['name'] if old else pid}; eski_kod={old['barcode'] if old else ''}; yangi_kod={code}; eski_min={safe_number(old['min_stock']) if old else 0}; yangi_min={minimum}"); conn.commit(); conn.close(); return redirect(url_for('business_plus', section='warehouse'))

@app.route('/business_plus/scan')
def business_plus_scan():
    if not _plus_ok(): return redirect(url_for('login'))
    code=(request.args.get('barcode') or '').strip(); conn=get_db_connection(); ensure_business_plus_schema(conn); p=conn.execute('SELECT * FROM products WHERE barcode=?',(code,)).fetchone(); conn.close()
    if not p: return f'<p>Shtrix-kod topilmadi: {code}</p><a href="/business_plus">Orqaga</a>',404
    return f'<h2>{p["name"]}</h2><p>Qoldiq: {p["stock"]}</p><p>Narx: {p["optom_price"]}</p><a href="/business_plus">Orqaga</a>'

@app.route('/business_plus/batch',methods=['POST'])
def business_plus_batch():
    if not _plus_ok(): return redirect(url_for('login'))
    name=(request.form.get('product_name') or '').strip(); qty=safe_number(request.form.get('qty'),0,minimum=0.01); code=(request.form.get('batch_code') or '').strip(); produced=request.form.get('produced_date') or ''; expiry=request.form.get('expiry_date') or ''; unit=safe_number(request.form.get('unit_cost'),0,minimum=0)
    conn=get_db_connection(); ensure_business_plus_schema(conn); p=conn.execute('SELECT id FROM products WHERE name=?',(name,)).fetchone()
    if not p: conn.close(); return 'Mahsulot topilmadi',404
    stamp=datetime.now().strftime('%Y-%m-%d %H:%M:%S'); conn.execute('INSERT INTO stock_batches(product_name,batch_code,qty,produced_date,expiry_date,unit_cost,created_at,actor) VALUES(?,?,?,?,?,?,?,?)',(name,code,qty,produced,expiry,unit,stamp,current_actor())); batch_id=conn.execute('SELECT last_insert_rowid()').fetchone()[0]; conn.execute('UPDATE products SET stock=COALESCE(stock,0)+? WHERE id=?',(qty,p['id'])); record_stock_movement(conn,name,qty,'Ishlab chiqarish partiyasi',code or expiry); log_audit(conn,'Ishlab chiqarish partiyasi yaratildi','stock_batch',batch_id,f'{name}; miqdor={qty}; partiya={code}; yaroqlilik={expiry}; tannarx={unit}'); conn.commit(); conn.close(); return redirect(url_for('business_plus', section='warehouse'))

@app.route('/business_plus/raw_material/add', methods=['POST'])
def business_plus_raw_material_add():
    if not _plus_ok(): return redirect(url_for('login'))
    name=(request.form.get('name') or '').strip(); unit=(request.form.get('unit') or '').strip(); minimum=safe_number(request.form.get('min_stock'),0,minimum=0)
    if not name or not unit: return 'Xomashyo nomi va birligini kiriting.',400
    conn=get_db_connection(); ensure_business_plus_schema(conn)
    try:
        conn.execute('INSERT INTO raw_materials(name,unit,min_stock,created_at) VALUES(?,?,?,?)',(name,unit,minimum,datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
        mid=conn.execute('SELECT last_insert_rowid()').fetchone()[0]
        log_audit(conn,'Xomashyo yaratildi','raw_material',mid,f'{name}; birlik={unit}; minimum={minimum}')
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close(); return 'Bu nomdagi xomashyo avval kiritilgan.',400
    conn.close(); return redirect(url_for('business_plus',section='production'))

@app.route('/business_plus/raw_material/receipt', methods=['POST'])
def business_plus_raw_material_receipt():
    if not _plus_ok(): return redirect(url_for('login'))
    mid=int(safe_number(request.form.get('material_id'),0,minimum=1)); qty=safe_number(request.form.get('qty'),0,minimum=0.001); price=safe_number(request.form.get('unit_cost'),0,minimum=0)
    conn=get_db_connection(); ensure_business_plus_schema(conn); m=conn.execute('SELECT * FROM raw_materials WHERE id=?',(mid,)).fetchone()
    if not m: conn.close(); return 'Xomashyo topilmadi.',404
    old_stock=safe_number(m['stock']); old_cost=safe_number(m['avg_cost']); new_stock=old_stock+qty
    avg=((old_stock*old_cost)+(qty*price))/new_stock if new_stock else price
    stamp=datetime.now().strftime('%Y-%m-%d %H:%M:%S'); total=qty*price
    conn.execute('UPDATE raw_materials SET stock=?,avg_cost=? WHERE id=?',(new_stock,avg,mid))
    conn.execute('INSERT INTO raw_material_movements(material_id,qty_change,unit_cost,total_cost,reason,reference,date,actor) VALUES(?,?,?,?,?,?,?,?)',(mid,qty,price,total,'Xomashyo kirimi','',stamp,current_actor()))
    log_audit(conn,'Xomashyo kirimi','raw_material',mid,f'{m["name"]}; miqdor={qty} {m["unit"]}; narx={price}; jami={total}')
    conn.commit(); conn.close(); return redirect(url_for('business_plus',section='production'))

@app.route('/business_plus/recipe/save', methods=['POST'])
def business_plus_recipe_save():
    if not _plus_ok(): return redirect(url_for('login'))
    pid=int(safe_number(request.form.get('product_id'),0,minimum=1)); output=safe_number(request.form.get('output_qty'),0,minimum=0.001); unit=(request.form.get('output_unit') or '').strip()
    labor=safe_number(request.form.get('labor_cost'),0,minimum=0); overhead=safe_number(request.form.get('overhead_cost'),0,minimum=0); note=(request.form.get('note') or '').strip()
    mids=request.form.getlist('material_id'); qtys=request.form.getlist('material_qty'); lines=[]
    for i,raw_mid in enumerate(mids):
        mid=int(safe_number(raw_mid,0,minimum=0)); q=safe_number(qtys[i] if i<len(qtys) else 0,0,minimum=0)
        if mid and q>0: lines.append((mid,q))
    if not pid or output<=0 or not unit or not lines: return 'Mahsulot, retsept chiqishi va kamida bitta xomashyo sarfini kiriting.',400
    conn=get_db_connection(); ensure_business_plus_schema(conn); product=conn.execute('SELECT id,name FROM products WHERE id=?',(pid,)).fetchone()
    if not product: conn.close(); return 'Tayyor mahsulot topilmadi.',404
    for mid,q in lines:
        if not conn.execute('SELECT 1 FROM raw_materials WHERE id=?',(mid,)).fetchone(): conn.close(); return 'Retseptdagi xomashyo topilmadi.',400
    stamp=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    conn.execute('''INSERT INTO production_recipes(product_id,output_qty,output_unit,labor_cost,overhead_cost,note,updated_at)
        VALUES(?,?,?,?,?,?,?) ON CONFLICT(product_id) DO UPDATE SET output_qty=excluded.output_qty,output_unit=excluded.output_unit,labor_cost=excluded.labor_cost,overhead_cost=excluded.overhead_cost,note=excluded.note,updated_at=excluded.updated_at''',(pid,output,unit,labor,overhead,note,stamp))
    rid=conn.execute('SELECT id FROM production_recipes WHERE product_id=?',(pid,)).fetchone()['id']
    conn.execute('DELETE FROM production_recipe_items WHERE recipe_id=?',(rid,))
    conn.executemany('INSERT INTO production_recipe_items(recipe_id,material_id,qty) VALUES(?,?,?)',[(rid,mid,q) for mid,q in lines])
    log_audit(conn,'Ishlab chiqarish retsepti saqlandi','production_recipe',rid,f'{product["name"]}; chiqish={output} {unit}; xomashyo qatorlari={len(lines)}')
    conn.commit(); conn.close(); return redirect(url_for('business_plus',section='production'))

@app.route('/business_plus/production/create', methods=['POST'])
def business_plus_production_create():
    if not _plus_ok(): return redirect(url_for('login'))
    pid=int(safe_number(request.form.get('product_id'),0,minimum=1)); produced=safe_number(request.form.get('produced_qty'),0,minimum=0.001); waste=safe_number(request.form.get('waste_qty'),0,minimum=0)
    code=(request.form.get('batch_code') or '').strip(); pdate=request.form.get('produced_date') or datetime.now().strftime('%Y-%m-%d'); expiry=request.form.get('expiry_date') or ''; note=(request.form.get('note') or '').strip()
    if produced<=0: return 'Ishlab chiqarilgan miqdor 0 dan katta bo‘lishi kerak.',400
    conn=get_db_connection(); ensure_business_plus_schema(conn)
    try:
        recipe=conn.execute('SELECT * FROM production_recipes WHERE product_id=?',(pid,)).fetchone()
        product=conn.execute('SELECT * FROM products WHERE id=?',(pid,)).fetchone()
        if not recipe or not product: conn.close(); return 'Bu mahsulot uchun retsept topilmadi. Avval retsept yarating.',400
        lines=conn.execute('''SELECT i.material_id,i.qty,m.name,m.unit,m.stock,m.avg_cost
            FROM production_recipe_items i JOIN raw_materials m ON m.id=i.material_id WHERE i.recipe_id=?''',(recipe['id'],)).fetchall()
        if not lines: conn.close(); return 'Retseptda xomashyo ko‘rsatilmagan.',400
        # Brak ham retsept bo‘yicha sarflangan xomashyoga kiradi; yaxshi chiqqan mahsulotgina tayyor omborga qo‘shiladi.
        process_qty=produced+waste
        scale=process_qty/safe_number(recipe['output_qty'])
        needed=[(x, safe_number(x['qty'])*scale) for x in lines]
        shortage=[f"{x['name']}: kerak {q:.3f} {x['unit']}, bor {safe_number(x['stock']):.3f}" for x,q in needed if safe_number(x['stock'])+1e-9<q]
        if shortage:
            conn.close(); return 'Xomashyo yetarli emas:<br>'+'<br>'.join(shortage)+'<br><a href="/business_plus?section=production">Orqaga</a>',400
        raw_cost=sum(q*safe_number(x['avg_cost']) for x,q in needed)
        labor=safe_number(recipe['labor_cost'])*scale; overhead=safe_number(recipe['overhead_cost'])*scale
        total=raw_cost+labor+overhead; unit_cost=total/produced if produced else 0
        stamp=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        for x,q in needed:
            conn.execute('UPDATE raw_materials SET stock=stock-? WHERE id=?',(q,x['material_id']))
            conn.execute('INSERT INTO raw_material_movements(material_id,qty_change,unit_cost,total_cost,reason,reference,date,actor) VALUES(?,?,?,?,?,?,?,?)',
                (x['material_id'],-q,safe_number(x['avg_cost']),q*safe_number(x['avg_cost']),'Ishlab chiqarishga sarf',code or product['name'],stamp,current_actor()))
        conn.execute('UPDATE products SET stock=COALESCE(stock,0)+?,cost_price=? WHERE id=?',(produced,unit_cost,pid))
        cur=conn.execute('''INSERT INTO production_batches(product_id,product_name,recipe_id,planned_qty,produced_qty,output_unit,waste_qty,raw_material_cost,labor_cost,overhead_cost,total_cost,unit_cost,batch_code,produced_date,expiry_date,note,actor,created_at)
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)''',(pid,product['name'],recipe['id'],process_qty,produced,recipe['output_unit'],waste,raw_cost,labor,overhead,total,unit_cost,code,pdate,expiry,note,current_actor(),stamp))
        batch_id=cur.lastrowid
        conn.execute('INSERT INTO stock_batches(product_name,batch_code,qty,produced_date,expiry_date,unit_cost,created_at,actor) VALUES(?,?,?,?,?,?,?,?)',(product['name'],code,produced,pdate,expiry,unit_cost,stamp,current_actor()))
        record_stock_movement(conn,product['name'],produced,'Ishlab chiqarish partiyasi',code or str(batch_id))
        log_audit(conn,'Ishlab chiqarish yakunlandi','production_batch',batch_id,f'{product["name"]}; miqdor={produced} {recipe["output_unit"]}; xomashyo={raw_cost}; mehnat={labor}; qo‘shimcha={overhead}; jami={total}; birlik tannarxi={unit_cost}; brak={waste}')
        conn.commit()
    except Exception as exc:
        conn.rollback(); conn.close(); app.logger.exception('Ishlab chiqarish partiyasini saqlashda xato'); return f'Ishlab chiqarish saqlanmadi: {exc}',400
    conn.close(); return redirect(url_for('business_plus',section='production'))

@app.route('/business_plus/gps_visit',methods=['POST'])
def business_plus_gps_visit():
    if not _plus_ok(): return redirect(url_for('login'))
    sid=int(safe_number(request.form.get('shop_id'),0,minimum=1)); lat=safe_number(request.form.get('latitude'),None); lon=safe_number(request.form.get('longitude'),None); days=int(safe_number(request.form.get('interval_days'),7,minimum=1,maximum=60))
    if lat is None or lon is None or not(-90<=lat<=90 and -180<=lon<=180): return 'GPS koordinatasi olinmagan yoki noto‘g‘ri.',400
    conn=get_db_connection(); ensure_business_plus_schema(conn); sh=conn.execute('SELECT * FROM shops WHERE id=?',(sid,)).fetchone()
    if not sh: conn.close(); return 'Do‘kon topilmadi',404
    now=datetime.now(); stamp=now.strftime('%Y-%m-%d %H:%M'); nxt=(now+timedelta(days=days)).strftime('%Y-%m-%d')
    conn.execute('UPDATE shops SET latitude=?,longitude=?,last_visit=?,next_visit_date=? WHERE id=?',(lat,lon,stamp,nxt,sid)); conn.execute('INSERT INTO shop_visits(shop_id,shop_name,agent_name,visit_date,next_visit_date,source,latitude,longitude) VALUES(?,?,?,?,?,?,?,?)',(sid,sh['name'],current_actor(),stamp,nxt,'GPS',lat,lon)); conn.execute('INSERT INTO staff_locations(staff_name,latitude,longitude,recorded_at,purpose) VALUES(?,?,?,?,?)',(current_actor(),lat,lon,stamp,'Do‘kon tashrifi')); conn.commit(); conn.close(); return redirect(url_for('business_plus', section='agents'))

@app.route('/business_plus/route')
def business_plus_route():
    if not _plus_ok(): return redirect(url_for('login'))
    conn=get_db_connection(); ensure_business_plus_schema(conn); rows=[dict(x) for x in conn.execute('SELECT id,name,latitude,longitude FROM shops WHERE latitude IS NOT NULL AND longitude IS NOT NULL')]; conn.close()
    if not rows: return '<p>Marshrut uchun GPS koordinatalari hali yo‘q.</p><a href="/business_plus">Orqaga</a>'
    import math
    def d(a,b):
        a1,o1,a2,o2=map(math.radians,[a['latitude'],a['longitude'],b['latitude'],b['longitude']]); h=math.sin((a2-a1)/2)**2+math.cos(a1)*math.cos(a2)*math.sin((o2-o1)/2)**2; return 6371*2*math.asin(math.sqrt(h))
    route=[rows.pop(0)]
    while rows:
        n=min(rows,key=lambda x:d(route[-1],x)); rows.remove(n); route.append(n)
    links=''.join(f'<li>{x["name"]} — <a target="_blank" href="https://maps.google.com/?q={x["latitude"]},{x["longitude"]}">xarita</a></li>' for x in route); coords='/'.join(f'{x["latitude"]},{x["longitude"]}' for x in route)
    return f'<h2>Taxminiy yetkazib berish marshruti</h2><ol>{links}</ol><a target="_blank" href="https://www.google.com/maps/dir/{coords}">Google Mapsda ochish</a><p>Bu koordinatalar bo‘yicha taxminiy ketma-ketlik, tirbandlik/yo‘l holatini hisoblamaydi.</p><a href="/business_plus">Orqaga</a>'

@app.route('/business_plus/report_settings',methods=['POST'])
def business_plus_report_settings():
    if not _plus_ok(): return redirect(url_for('login'))
    enabled=1 if request.form.get('enabled')=='1' else 0; clock=request.form.get('send_time') or '20:00'
    try: datetime.strptime(clock,'%H:%M')
    except ValueError: clock='20:00'
    conn=get_db_connection(); ensure_business_plus_schema(conn); old=conn.execute('SELECT enabled,send_time FROM daily_report_settings WHERE id=1').fetchone(); conn.execute('UPDATE daily_report_settings SET enabled=?,send_time=? WHERE id=1',(enabled,clock)); log_audit(conn,'Telegram hisobot sozlamasi o‘zgartirildi','settings','daily_report',f"Eski: yoqilgan={old['enabled'] if old else 0}, vaqt={old['send_time'] if old else ''}; yangi: yoqilgan={enabled}, vaqt={clock}"); conn.commit(); conn.close(); return redirect(url_for('business_plus', section='finance'))

@app.route('/business_plus/assistant',methods=['POST'])
def business_plus_assistant():
    if not _plus_ok(): return redirect(url_for('login'))
    q=(request.form.get('question') or '').lower(); today=datetime.now().strftime('%Y-%m-%d'); conn=get_db_connection()
    if 'qarz' in q:
        rows=conn.execute('SELECT name,debt FROM shops WHERE debt>0 ORDER BY debt DESC LIMIT 10').fetchall(); ans='Eng qarzdor do‘konlar:\n'+'\n'.join(f"{r['name']}: {safe_number(r['debt']):,.0f} so‘m" for r in rows)
    elif any(w in q for w in ('agent','savdo','sotdi')):
        rows=conn.execute("SELECT agent_name,SUM(total_sum) total FROM orders WHERE substr(date,1,10)=? AND status!='Bekor' GROUP BY agent_name ORDER BY total DESC",(today,)).fetchall(); ans='Bugungi agentlar savdosi:\n'+'\n'.join(f"{r['agent_name']}: {safe_number(r['total']):,.0f} so‘m" for r in rows)
    elif any(w in q for w in ('foyda','tushum','daromad')):
        r=conn.execute("SELECT COALESCE(SUM(total_sum),0) t,COALESCE(SUM(cost_total),0) c FROM orders WHERE substr(date,1,10)=? AND status!='Bekor'",(today,)).fetchone(); e=conn.execute("SELECT COALESCE(SUM(amount),0) e FROM expenses WHERE substr(date,1,10)=?",(today,)).fetchone()['e']; ans=f"Bugungi tushum: {safe_number(r['t']):,.0f} so‘m\nTannarx: {safe_number(r['c']):,.0f} so‘m\nXarajat: {safe_number(e):,.0f} so‘m\nTaxminiy foyda: {safe_number(r['t'])-safe_number(r['c'])-safe_number(e):,.0f} so‘m"
    else: ans='Qarz, bugungi agent savdosi yoki bugungi foyda/tushum haqida so‘rashingiz mumkin.'
    conn.close(); return render_template_string('<!doctype html><meta charset="utf-8"><h2>🤖 Xoji Aka yordamchisi</h2><pre>{{ans}}</pre><a href="/business_plus">Orqaga</a>',ans=ans)

def run_daily_business_reports():
    sent=None
    while True:
        try:
            now=datetime.now(timezone(timedelta(hours=5))); day=now.strftime('%Y-%m-%d'); conn=get_db_connection(); ensure_business_plus_schema(conn); st=conn.execute('SELECT * FROM daily_report_settings WHERE id=1').fetchone(); conn.close()
            if st and st['enabled'] and now.strftime('%H:%M')>=st['send_time'] and sent!=day:
                conn=get_db_connection(); r=conn.execute("SELECT COALESCE(SUM(total_sum),0) t,COALESCE(SUM(cost_total),0) c,COUNT(*) n FROM orders WHERE substr(date,1,10)=? AND status!='Bekor'",(day,)).fetchone(); e=conn.execute("SELECT COALESCE(SUM(amount),0) e FROM expenses WHERE substr(date,1,10)=?",(day,)).fetchone()['e']; debt=conn.execute('SELECT COALESCE(SUM(debt),0) d FROM shops').fetchone()['d']; conn.close()
                msg=f"📊 Xoji Aka — KUNLIK HISOBOT\nTushum: {safe_number(r['t']):,.0f} so‘m\nTaxminiy foyda: {safe_number(r['t'])-safe_number(r['c'])-safe_number(e):,.0f} so‘m\nBuyurtmalar: {r['n']} ta\nJami qarz: {safe_number(debt):,.0f} so‘m"
                bot.send_message(get_tenant_admin_id(),msg); sent=day
        except Exception: app.logger.exception('Kunlik hisobot yuborishda xato')
        time.sleep(30)


def initialize_xa_sales_storage():
    """Initialize the single Xoji Aka tenant. Never edit the legacy database."""
    import fcntl
    from xoji_migration import copy_legacy_snapshot, verify_snapshot
    configured = bool(SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY)
    if bool(SUPABASE_URL) != bool(SUPABASE_SERVICE_ROLE_KEY):
        raise RuntimeError('Supabase URL va key birga sozlanishi kerak')
    with open(os.path.join(DATA_DIR,'startup.lock'),'a') as lock:
        fcntl.flock(lock,fcntl.LOCK_EX)
        if configured and not os.path.isfile(PLATFORM_DB_NAME):
            _restore_named_database('xoji-aka-clone-v1/platform.db',PLATFORM_DB_NAME)
        init_web_db()
        init_platform_db()
        xa_upgrade_schema()
        path=tenant_db_path(XOJI_TENANT)
        c=get_platform_connection()
        try:
            ids=[r['id'] for r in c.execute('SELECT id FROM tenants')]
            if any(tid!=XOJI_TENANT for tid in ids):
                raise RuntimeError('Bu katalog Xoji Aka uchun emas; boshqa tenant topildi')
            existing=XOJI_TENANT in ids
            if not existing:
                login=os.environ.get('ADMIN_LOGIN','').strip()
                password=os.environ.get('ADMIN_PASSWORD','')
                if not login or len(password)<8:
                    raise RuntimeError('ADMIN_LOGIN va kamida 8 belgili ADMIN_PASSWORD kiriting')
            if not os.path.isfile(path):
                if configured:
                    _restore_named_database('xoji-aka-clone-v1/tenants/xoji-aka.db',path)
                if not os.path.isfile(path):
                    if existing:
                        raise RuntimeError('Ro‘yxatdagi tenant DB topilmadi; avtomatik bo‘sh baza yaratilmaydi')
                    legacy=os.environ.get('XOJI_LEGACY_DB','').strip()
                    if legacy:
                        copy_legacy_snapshot(legacy,path)
                    elif os.environ.get('XOJI_ALLOW_EMPTY_DB')=='1':
                        create_empty_tenant_database(XOJI_TENANT)
                    else:
                        raise RuntimeError('XOJI_LEGACY_DB yo‘lini ko‘rsating; eski baza saqlanadi')
            before_counts=verify_snapshot(path)
            # Existing rows are retained; only add schema missing in the clone.
            old_tid=getattr(_bot_context,'tenant_id',None)
            _bot_context.tenant_id=XOJI_TENANT
            try:
                init_web_db()
                tc=get_db_connection()
                try: ensure_catalog_weight_column(tc); tc.commit()
                finally: tc.close()
            finally: _bot_context.tenant_id=old_tid
            after_counts=verify_snapshot(path)
            if any(after_counts.get(t,-1)<n for t,n in before_counts.items()):
                raise RuntimeError('Migration row count decreased; stop and inspect')
            if not existing:
                c.execute("""INSERT INTO tenants(id,name,db_file,admin_login,admin_password_hash,status,plan_name,base_price,included_agents,extra_agent_price,agent_count,created_at,modules,industry,subscription_expires_at)
                   VALUES(?,?,?,?,?,'active','Ichki',0,100,0,0,?,'*','production','')""",
                   (XOJI_TENANT,'Xoji Aka',path,login,generate_password_hash(password),datetime.now().isoformat()))
            c.commit()
        finally: c.close()
    # PythonAnywhere: no polling or daemon threads during WSGI import.
    # Webhook and the protected scheduled endpoint run on incoming HTTP requests.

# Xoji Aka universal platform layer
XA_MODULES = {'orders':'Buyurtmalar','inventory':'Ombor','clients':'CRM va do‘konlar','agents':'Agentlar','kassa':'Moliya va kassa','reports':'Hisobotlar','catalog':'Katalog','production':'Ishlab chiqarish','delivery':'Yetkazib berish','telegram':'Telegram bot','staff':'Xodimlar'}
XA_PRESETS = {'distribution':list(XA_MODULES.keys()),'production':list(XA_MODULES.keys()),'custom':[]}
XA_PRESETS['distribution'].remove('production')

def xa_upgrade_schema():
    c=get_platform_connection()
    cols={r['name'] for r in c.execute('PRAGMA table_info(tenants)')}
    for key,definition in [('modules',"TEXT NOT NULL DEFAULT '*'"),('industry',"TEXT NOT NULL DEFAULT 'custom'"),('phone',"TEXT NOT NULL DEFAULT ''")]:
        if key not in cols: c.execute('ALTER TABLE tenants ADD COLUMN '+key+' '+definition)
    c.execute('CREATE TABLE IF NOT EXISTS xa_requests(id INTEGER PRIMARY KEY, kind TEXT, name TEXT, phone TEXT, message TEXT, status TEXT DEFAULT \'new\', created_at TEXT DEFAULT CURRENT_TIMESTAMP)')
    c.commit(); c.close()

def xa_modules(t):
    return set(XA_MODULES) if t['modules']=='*' else set(t['modules'].split(',')) & set(XA_MODULES)

def xa_tenant(tid):
    if tid!=XOJI_TENANT: return None
    c=get_platform_connection(); t=c.execute('SELECT * FROM tenants WHERE id=?',(tid,)).fetchone(); c.close(); return t

def xa_active(t):
    return bool(t and t['id']==XOJI_TENANT and t['status']=='active')

XA_LAYOUT='''<!doctype html><html lang="uz"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Xoji Aka — Biznes boshqaruv platformasi</title><style>*{box-sizing:border-box}body{margin:0;background:#eef3f9;color:#14263e;font:16px system-ui,Arial}header{display:flex;justify-content:space-between;align-items:center;padding:20px 6%;background:#10243e;color:white}header a{color:#fff}main{max-width:1120px;margin:auto;padding:24px}section{background:white;border-radius:18px;padding:24px;margin:18px 0;box-shadow:0 6px 24px #14263e12}.hero{background:#10243e;color:white;padding:48px 28px}h1{font-size:clamp(28px,5vw,48px)}a{color:#245b9c}input,textarea,select,button{font:inherit;padding:10px;border:1px solid #ccd5e0;border-radius:8px;margin:5px;max-width:100%}button{background:#173b66;color:white;cursor:pointer}label{display:block}table{width:100%;border-collapse:collapse}td,th{padding:10px;border-bottom:1px solid #ddd;text-align:left}.scroll{overflow:auto}footer{text-align:center;padding:24px}header{background:linear-gradient(120deg,#12243b,#203b58);border-bottom:3px solid #e6b968;gap:16px;flex-wrap:wrap}.xa-brand{display:inline-flex;align-items:center;gap:12px;color:white;text-decoration:none}.xa-mark{display:inline-flex;flex-direction:column;align-items:center;font-size:32px;font-weight:900;line-height:1;letter-spacing:-2px}.xa-mark:after{content:"";width:38px;height:3px;background:#e6b968;margin-top:5px}.xa-word{font-size:13px;letter-spacing:3px;font-weight:700}main{max-width:1320px}section{border:1px solid #dce5ef;box-shadow:0 8px 30px #12243b0b}button{background:#203b58;border-color:#203b58}button:hover{background:#12243b}input:focus,select:focus,textarea:focus{outline:2px solid #b68a43;outline-offset:1px}th{background:#e8eef5;color:#203b58}tr:hover td{background:#f7f9fc}.xa-owner-nav{display:flex;flex-wrap:wrap;gap:10px;margin:18px 0}.xa-owner-nav a{padding:12px 16px;background:#edf2f8;border:1px solid #dce5ef;border-radius:10px;text-decoration:none;color:#203b58;font-weight:650}.xa-owner-nav a:hover{border-color:#b68a43}.xa-owner-intro{padding:22px;border-radius:15px;background:#12243b;color:white;border-bottom:3px solid #e6b968}.xa-owner-intro h1{margin:4px 0;font-size:clamp(24px,4vw,36px)}.xa-owner-intro p{color:#dce5ef}.xa-owner-intro small{color:#e6b968;letter-spacing:2px}.xa-owner-form{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:10px}.xa-owner-form input{width:100%;margin:0}.xa-owner-form button{margin:0}.scroll{overflow-x:auto}@media(max-width:650px){main{padding:12px}section{padding:16px}header{padding:14px}table{min-width:620px}.xa-owner-nav a{flex:1 1 140px}.xa-owner-form{grid-template-columns:1fr}}</style><header><a class="xa-brand" href="/"><span class="xa-mark">XA</span><span class="xa-word">XOJI AKA</span></a><a href="/xa-sales/login">Super Admin</a></header><main>'''
def xa_page(body, **kw):
    return render_template_string(XA_LAYOUT+body+'</main><footer>Xoji Aka · Biznes boshqaruv platformasi</footer></html>',**kw)

@app.route('/registration',methods=['POST'])
def xa_registration():
    return 'Ichki tizim — ro‘yxatdan o‘tish yopiq',403
    name=request.form.get('name','').strip()[:150]; phone=request.form.get('phone','').strip()[:50]; message=request.form.get('message','').strip()[:1000]
    if not name or not phone: return 'Nom va telefon majburiy',400
    c=get_platform_connection(); c.execute('INSERT INTO xa_requests(kind,name,phone,message) VALUES(?,?,?,?)',('support' if request.form.get('kind')=='support' else 'registration',name,phone,message)); c.commit(); c.close()
    return xa_page('<section><h2>Arizangiz qabul qilindi</h2><a href="/workspace#tab-dashboard">Bosh sahifa</a></section>')


def xa_content_schema(c):
    c.execute("CREATE TABLE IF NOT EXISTS xa_content_items(id INTEGER PRIMARY KEY AUTOINCREMENT, kind TEXT NOT NULL, title TEXT NOT NULL, body TEXT NOT NULL DEFAULT '', url TEXT NOT NULL DEFAULT '', visible INTEGER NOT NULL DEFAULT 1)")

@app.route('/xa-sales/content',methods=['GET','POST'])
def xa_content():
    if not session.get('xa_owner'): return redirect('/xa-sales/login')
    c=get_platform_connection(); xa_content_schema(c)
    if request.method=='POST':
        action=request.form.get('action'); ident=request.form.get('id','')
        if action=='delete': c.execute('DELETE FROM xa_content_items WHERE id=?',(ident,))
        elif action=='save':
            kind=request.form.get('kind'); title=request.form.get('title','').strip()[:200]; body=request.form.get('body','')[:5000]; url=request.form.get('url','').strip()[:1000]; visible=int(bool(request.form.get('visible')))
            if kind not in ('video','news') or not title or (url and not url.startswith('https://')) or (kind=='video' and not url): c.close(); return 'Nom va HTTPS manzilini tekshiring',400
            if ident: c.execute('UPDATE xa_content_items SET kind=?,title=?,body=?,url=?,visible=? WHERE id=?',(kind,title,body,url,visible,ident))
            else: c.execute('INSERT INTO xa_content_items(kind,title,body,url,visible) VALUES(?,?,?,?,?)',(kind,title,body,url,visible))
        elif action=='settings':
            for k in ('call_phone','call_telegram','call_hours','site_slogan','site_logo'):
                v=request.form.get(k,'')[:500]
                if k=='site_logo' and v and not v.startswith('https://'): c.close(); return 'Logo HTTPS manzili kerak',400
                c.execute('INSERT INTO platform_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value',(k,v))
        c.commit(); c.close(); return redirect('/xa-sales/content')
    rows=c.execute('SELECT * FROM xa_content_items ORDER BY id DESC').fetchall(); settings=dict((r['key'],r['value']) for r in c.execute('SELECT key,value FROM platform_settings')); c.commit(); c.close()
    return xa_page('''<a href="/xa-sales">← Boshqaruv</a><section><h2>Video va yangilik qo‘shish</h2>{% for r in [none]+rows %}<form method="post"><input type="hidden" name="action" value="save"><input type="hidden" name="id" value="{{r.id if r else ''}}"><label>Tur<select name="kind"><option value="video" {% if r and r.kind=='video' %}selected{% endif %}>Video</option><option value="news" {% if r and r.kind=='news' %}selected{% endif %}>Yangilik</option></select></label><label>Nom<input name="title" value="{{r.title if r else ''}}" required></label><label>Video yoki rasm HTTPS manzili<input name="url" value="{{r.url if r else ''}}"></label><label>Izoh<textarea name="body">{{r.body if r else ''}}</textarea></label><label><input type="checkbox" name="visible" {% if not r or r.visible %}checked{% endif %}> Bosh sahifada ko‘rsatish</label><button>Saqlash</button></form>{% if r %}<form method="post"><input type="hidden" name="action" value="delete"><input type="hidden" name="id" value="{{r.id}}"><button>O‘chirish</button></form>{% endif %}<hr>{% endfor %}</section><section><h2>Call markaz va brending</h2><form method="post"><input type="hidden" name="action" value="settings">{% for k,v in [('call_phone','Telefon'),('call_telegram','Telegram'),('call_hours','Ish vaqti'),('site_slogan','Slogan'),('site_logo','Logo HTTPS manzili')] %}<label>{{v}}<input name="{{k}}" value="{{settings.get(k,'')}}"></label>{% endfor %}<button>Saqlash</button></form></section>''',rows=rows,settings=settings)

def xa_home():
    return redirect('/xoji-aka/')

@app.route('/<slug>/',methods=['GET','POST'])
def xa_company(slug):
    t=xa_tenant(slug)
    if not t: return 'Kompaniya topilmadi',404
    if request.method=='POST':
        if t['status']=='blocked' or request.form.get('username')!=t['admin_login'] or not check_password_hash(t['admin_password_hash'],request.form.get('password','')): return 'Login yoki parol xato yoki kompaniya bloklangan',401
        session.clear(); session.permanent=True; session.update(logged_in=True,tenant_id=slug,username=t['admin_login'],role='admin'); return redirect('/workspace#tab-dashboard')
    if session.get('logged_in') and session.get('tenant_id')==slug:
        return redirect('/workspace#tab-dashboard')
    return xa_page('<section style="max-width:460px;margin:40px auto"><h2>{{name}} — boshqaruv paneli</h2><form method="post"><label>Login<input name="username" required></label><label>Parol<input name="password" type="password" required></label><button>Kirish</button></form></section>',name=t['name'])

@app.route('/xa-sales/manage',methods=['GET','POST'])
def xa_manage():
    if request.method=='POST': return 'Ichki Xoji Aka tizimi: tarif va korxona boshqaruvi o‘chirilgan',403
    if not session.get('xa_owner'): return redirect('/xa-sales/login')
    c=get_platform_connection()
    if request.method=='POST':
        action=request.form.get('action')
        if action=='company':
            tid=request.form.get('tenant_id'); industry=request.form.get('industry','custom'); mods=','.join(k for k in XA_MODULES if k in request.form.getlist('modules'))
            try:
                nums=[int(request.form.get(k,'')) for k in ('base_price','included_agents','extra_agent_price','agent_count','grace_days')]
                if any(n<0 or n>1000000000 for n in nums): raise ValueError()
            except ValueError: c.close(); return 'Tarif qiymatlari noto‘g‘ri',400
            status=request.form.get('status');
            if status not in ('active','pending_payment','blocked'): c.close(); return 'Holat noto‘g‘ri',400
            c.execute('UPDATE tenants SET modules=?,industry=?,phone=?,base_price=?,included_agents=?,extra_agent_price=?,agent_count=?,grace_days=?,status=? WHERE id=?',(mods,industry,request.form.get('phone','')[:50],*nums,status,tid))
        elif action=='site':
            for k in ('news','video','call_phone','base_price','included_agents','extra_agent_price','grace_days'):
                v=request.form.get(k,'')[:5000]
                if k in ('base_price','included_agents','extra_agent_price','grace_days') and (not v.isdigit() or int(v)>1000000000): c.close(); return 'Tarif noto‘g‘ri',400
                c.execute('INSERT INTO platform_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value',(k,v))
        elif action=='request': c.execute("UPDATE xa_requests SET status='done' WHERE id=?",(request.form.get('id'),))
        c.commit(); c.close(); return redirect('/xa-sales/manage')
    tenants=c.execute('SELECT * FROM tenants ORDER BY name').fetchall(); requests=c.execute('SELECT * FROM xa_requests ORDER BY id DESC').fetchall(); settings={r['key']:r['value'] for r in c.execute('SELECT * FROM platform_settings')}; c.close()
    return xa_page('''<a href="/xa-sales">← Boshqaruv markazi</a><section><h2>Kompaniyalar va modullar</h2>{% for t in tenants %}<details><summary>{{t.name}} — {{t.status}}</summary><form method="post"><input type="hidden" name="action" value="company"><input type="hidden" name="tenant_id" value="{{t.id}}"><p><a href="/{{t.id}}/">Shaxsiy manzil: /{{t.id}}/</a></p><label>Yo‘nalish<select name="industry">{% for k,v in [('distribution','Distribyutorlik'),('production','Ishlab chiqarish'),('custom','Individual')] %}<option value="{{k}}" {% if t.industry==k %}selected{% endif %}>{{v}}</option>{% endfor %}</select></label>{% for k,v in modules.items() %}<label><input type="checkbox" name="modules" value="{{k}}" {% if k in enabled[t.id] %}checked{% endif %}>{{v}}</label>{% endfor %}{% for k,v in fields %}<label>{{v}}<input type="number" min="0" name="{{k}}" value="{{t[k]}}" required></label>{% endfor %}<label>Telefon<input name="phone" value="{{t.phone}}"></label><label>Holat<select name="status">{% for x in ['active','pending_payment','blocked'] %}<option {% if t.status==x %}selected{% endif %}>{{x}}</option>{% endfor %}</select></label><button>Saqlash</button></form></details>{% else %}<p>Hali kompaniya yo‘q.</p>{% endfor %}</section><section><h2>Sayt va standart tariflar</h2><form method="post"><input type="hidden" name="action" value="site"><label>Yangiliklar<textarea name="news">{{settings.get('news','')}}</textarea></label><label>Video HTTPS manzili<input name="video" value="{{settings.get('video','')}}"></label><label>Call markaz<input name="call_phone" value="{{settings.get('call_phone','')}}"></label>{% for k,v in fields if k!='agent_count' %}<label>{{v}}<input name="{{k}}" type="number" min="0" value="{{settings.get(k,'0')}}" required></label>{% endfor %}<button>Saqlash</button></form></section><section><h2>Registratsiya va murojaatlar</h2>{% for r in requests %}<p>{{r.kind}} · {{r.name}} · {{r.phone}} · {{r.message}} · {{r.status}}</p><form method="post"><input type="hidden" name="action" value="request"><input type="hidden" name="id" value="{{r.id}}"><button>Ko‘rib chiqildi</button></form>{% endfor %}</section>''',tenants=tenants,requests=requests,settings=settings,modules=XA_MODULES,enabled={t['id']:xa_modules(t) for t in tenants},fields=[('base_price','Oylik tarif'),('included_agents','Tarifdagi agentlar'),('extra_agent_price','Qo‘shimcha agent narxi'),('agent_count','Agentlar soni'),('grace_days','Imtiyozli kunlar')])

# Preserve the existing dashboard endpoint for old links and form redirects.
app.add_url_rule('/',endpoint='xa_public_home',view_func=xa_home)
@app.before_request
def xa_universal_guard():
    if request.endpoint in ('xoji_telegram_webhook','xoji_scheduled_tasks'): return None
    if request.endpoint in ('xa_shop_catalog','xa_market_login','xa_market_home','xa_delivery_login','xa_delivery_data','xa_delivery_done','xa_delivery_version','xa_product_public'): return None
    if request.endpoint in ('xa_registration','xa_company','xa_manage','xa_content'): return None
    if request.endpoint=='xa_public_home':
        return None
    if request.endpoint=='public_catalog':
        tid=request.args.get('tenant') or session.get('tenant_id'); t=xa_tenant(tid) if tid else None
        if not xa_active(t) or 'catalog' not in xa_modules(t): return 'Katalog mavjud emas',404
    if request.endpoint in ('agent_webapp','staff_webapp','agent_catalog_webapp'):
        tid=request.args.get('tenant'); t=xa_tenant(tid) if tid else None
        if not xa_active(t) or 'telegram' not in xa_modules(t): return 'Obuna yoki bot faol emas',403
    if not session.get('logged_in') or not session.get('tenant_id') or session.get('xa_owner'): return None
    t=xa_tenant(session['tenant_id'])
    if not t: session.clear(); return redirect('/')
    if request.endpoint in ('index','logout','tenant_subscription','xa_sales_login','login','static','healthz'): return None
    if not xa_active(t): return redirect('/workspace#tab-subscription')
    mods=xa_modules(t); path=request.path
    rules={'orders':('add_order','update_order','update_status','print_nakladnoy','nakladnoy_print','bulk_order_payments'),'inventory':('add_stock','update_product','adjust_stock_web','import_products_excel','stock_receipt','supplier/','business_plus/barcode','business_plus/batch','business_plus/scan'),'clients':('add_shop','update_shop','import_shops_excel','shop_turnover','admin_mark_visit','pay_debt','pay_debt_bulk'),'agents':('add_agent_web','approve_agent','delete_agent','update_agent','agent_app'),'kassa':('add_income','add_expense','edit_income','edit_expense','delete_income','delete_expense','add_advance','business_plus/credit'),'catalog':('catalog','agent_catalog'),'production':('business_plus/raw_material','business_plus/recipe','business_plus/production'),'delivery':('business_plus/route',),'telegram':('telegram-bot',),'staff':('attendance','staff_payment','staff_app'),'reports':('export_excel','rahbar_mobile','global_search','audit_history','business_plus/report_settings','business_plus/assistant')}
    for m,prefixes in rules.items():
        if any(path.startswith('/'+x) for x in prefixes) and m not in mods: return 'Bu modul biriktirilmagan',403
    if path=='/business_plus':
        m={'finance':'kassa','agents':'agents','shops':'clients','warehouse':'inventory','production':'production','delivery':'delivery'}.get(request.args.get('section','finance'),'kassa')
        if m not in mods: return 'Bu modul biriktirilmagan',403
    return None

@app.context_processor
def xa_module_context():
    t=xa_tenant(session['tenant_id']) if session.get('tenant_id') else None
    return {'xa_enabled':set(XA_MODULES) if not t or session.get('xa_owner') else xa_modules(t), 'xa_inline_csrf': xa_pro_token() if session.get('logged_in') else '', 'xa_company_name': t['name'] if t else 'Xoji Aka', 'xa_billing':tenant_subscription(embedded=True) if t and request.endpoint=='index' and request.method=='GET' and (session.get('xa_owner') or xa_active(t)) else ''}


@app.after_request
def xa_style_legacy_pages(response):
    if request.endpoint in {'xa_sales_login','xa_sales_dashboard','xa_sales_payment_settings','xa_sales_payments','tenant_subscription','login'} and response.status_code == 200 and response.mimetype == 'text/html':
        body=response.get_data(as_text=True)
        if '<html' not in body.lower() and '<!doctype' not in body.lower():
            response.set_data(render_template_string(XA_LAYOUT+'<section><div class="scroll">{{body|safe}}</div></section></main><footer>Xoji Aka · Universal V6</footer></html>',body=body))
    response.headers['X-XA-Version']='universal-v8'
    response.headers['X-Content-Type-Options']='nosniff'
    response.headers['Referrer-Policy']='same-origin'
    return response

@app.after_request
def xa_workspace_navigation(response):
    if session.get('logged_in') and session.get('tenant_id') and response.status_code in (301,302,303,307,308):
        location=response.headers.get('Location','')
        if location=='/' or location.startswith(('/#','/?')):
            response.headers['Location']='/workspace'+location[1:]
    return response

@app.route('/xa-sales/system')
def xa_v8_system():
    if not session.get('xa_owner'): return redirect(url_for('xa_sales_login'))
    with get_platform_connection() as c: tenants=c.execute('SELECT id,name FROM tenants').fetchall()
    rows=[]
    for t in tenants:
        try:
            with _v8_queue_conn(t['id']) as c:
                counts=c.execute("SELECT COUNT(*) n, COALESCE(SUM(attempts>0),0) errors FROM xa_notify_queue WHERE status='pending'").fetchone()
            rows.append((t['name'], 'Mavjud', counts['n'], counts['errors'], 'Faol' if t['id'] in _tenant_bots else 'Tekshiring'))
        except Exception: rows.append((t['name'],'XATO','—','—','Tekshiring'))
    return render_template_string(XA_LAYOUT+"""<section><h2>Tizim nazorati · V8</h2><p>Server: {{health.startup}} | Bulut backup: {{health.backup}} | Oxirgi muvaffaqiyat: {{health.backup_at}}</p><p>Korxonalar: {{rows|length}}</p><table><tr><th>Korxona</th><th>Baza</th><th>Kutilayotgan xabar</th><th>Xatoli xabar</th><th>Bot</th></tr>{% for r in rows %}<tr>{% for v in r %}<td>{{v}}</td>{% endfor %}</tr>{% endfor %}</table><a href='/xa-sales'>Orqaga</a></section></main></html>""",health=_v8_health,rows=rows)


# Inserted before startup; no changes to existing backup configuration.
from flask import jsonify
from itsdangerous import URLSafeTimedSerializer, BadSignature
import math

def apk_db(tid):
    c=sqlite3.connect(tenant_db_path(tid),timeout=30); c.row_factory=sqlite3.Row
    warehouse_audit_connection(c)
    c.execute('CREATE TABLE IF NOT EXISTS apk_accounts(agent_id INTEGER PRIMARY KEY, login TEXT UNIQUE NOT NULL, pw TEXT NOT NULL)')
    c.execute('CREATE TABLE IF NOT EXISTS apk_orders(agent_id INTEGER, uid TEXT, order_id INTEGER, PRIMARY KEY(agent_id,uid))')
    if 'can_add_shop' not in {r[1] for r in c.execute('PRAGMA table_info(users)')}:
        c.execute('ALTER TABLE users ADD COLUMN can_add_shop INTEGER NOT NULL DEFAULT 0')
    c.commit(); return c

def apk_signer(): return URLSafeTimedSerializer(app.secret_key,salt='xa-apk-v1')

def apk_allowed(t): return xa_active(t) and {'agents','orders','clients','inventory'}.issubset(xa_modules(t))

@app.context_processor
def apk_panel_context():
    if request.endpoint != 'index' or not session.get('logged_in') or session.get('role') != 'admin':
        return {'apk_panel': None}
    tid = session.get('tenant_id')
    if not tid or not apk_allowed(xa_tenant(tid)):
        return {'apk_panel': None}
    c = apk_db(tid)
    try:
        agents = c.execute("SELECT u.tg_id,u.name,u.territory,a.login FROM users u LEFT JOIN apk_accounts a ON a.agent_id=u.tg_id WHERE lower(u.role)='agent' ORDER BY u.name").fetchall()
    finally:
        c.close()
    return {'apk_panel': dict(tid=tid, agents=agents, csrf=session.setdefault('apk_csrf',uuid.uuid4().hex), message=session.pop('apk_message',''))}

@app.route('/apk/accounts',methods=['GET','POST'])
def apk_accounts():
    tid=session.get('tenant_id'); t=xa_tenant(tid) if tid else None
    if not session.get('logged_in') or session.get('role')!='admin' or not apk_allowed(t): return 'Ruxsat yo‘q',403
    if request.method=='GET': return redirect('/workspace#tab-agents')
    csrf=session.setdefault('apk_csrf',uuid.uuid4().hex)
    if not hmac.compare_digest(csrf,request.form.get('csrf','')): return 'CSRF',403
    aid=request.form.get('agent'); login=request.form.get('login','').strip(); pw=request.form.get('password','')
    c=apk_db(tid)
    try:
        with c:
            u=c.execute('SELECT role FROM users WHERE tg_id=?',(aid,)).fetchone()
            if not u or u['role'].lower()!='agent':
                message='Agent topilmadi'
            elif request.form.get('action')=='block':
                c.execute('DELETE FROM apk_accounts WHERE agent_id=?',(aid,))
                message='APK hisobi bloklandi'
            elif not login or len(login)>100 or len(pw)<8 or len(pw)>256:
                message='Login va 8–256 belgili parol kiriting'
            else:
                try:
                    c.execute('INSERT INTO apk_accounts VALUES(?,?,?) ON CONFLICT(agent_id) DO UPDATE SET login=excluded.login,pw=excluded.pw',(aid,login,generate_password_hash(pw)))
                    message='APK hisobi saqlandi'
                except sqlite3.IntegrityError:
                    message='Bu login band'
    finally:
        c.close()
    session['apk_message']=message
    return redirect('/workspace#tab-agents')

@app.post('/apk/api/login')
def apk_login():
    d=request.get_json(silent=True) or {}; tid=XOJI_TENANT; t=xa_tenant(tid)
    if not apk_allowed(t): return jsonify(error='Korxona yoki obuna faol emas'),403
    with apk_db(tid) as c:
        u=c.execute("SELECT a.*,u.role FROM apk_accounts a JOIN users u ON u.tg_id=a.agent_id WHERE a.login=?",(str(d.get('login','')),)).fetchone()
        if not u or u['role'].lower()!='agent' or not check_password_hash(u['pw'],str(d.get('password',''))): return jsonify(error='Login yoki parol xato'),401
        return jsonify(token=apk_signer().dumps([tid,u['agent_id'],hashlib.sha256(u['pw'].encode()).hexdigest()]))

def apk_auth():
    try:
        tid,aid,v=apk_signer().loads(request.headers.get('Authorization','').removeprefix('Bearer '),max_age=86400*7)
        if not apk_allowed(xa_tenant(tid)): return None
        with apk_db(tid) as c:
            if c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='xa_agent_id_alias'").fetchone():
                alias=c.execute('SELECT new_id FROM xa_agent_id_alias WHERE old_id=?',(aid,)).fetchone()
                if alias: aid=alias['new_id']
            u=c.execute('SELECT u.*,a.pw FROM users u JOIN apk_accounts a ON a.agent_id=u.tg_id WHERE u.tg_id=?',(aid,)).fetchone()
            if u and u['role'].lower()=='agent' and hmac.compare_digest(v,hashlib.sha256(u['pw'].encode()).hexdigest()): return tid,u
    except (BadSignature,ValueError,TypeError): pass
    return None

@app.get('/apk/api/data')
def apk_data():
    auth=apk_auth()
    if not auth: return jsonify(error='Qayta kiring'),401
    tid,u=auth
    with apk_db(tid) as c:
        from zoneinfo import ZoneInfo
        today=datetime.now(ZoneInfo('Asia/Tashkent')).date().isoformat()
        month=today[:7]
        shops=[dict(r) for r in c.execute("SELECT id,name,phone,debt,region,landmark,visit_days,last_visit FROM shops WHERE xa_active_flag=1 AND (?='' OR COALESCE(territory,'') IN ('',?)) ORDER BY name",(u['territory'] or '',u['territory'] or ''))]
        products=[dict(r) for r in c.execute('SELECT id,name,category,stock,optom_price,chakana_price FROM products WHERE xa_active_flag=1 ORDER BY category,name')]
        products=[p for p in products if xa_category_allowed(c,u['tg_id'],p['category'])]
        xa_promo_init(c)
        promos={r['product_id']:dict(r) for r in c.execute('SELECT * FROM xa_promos WHERE start_day<=? AND end_day>=?',(today,today))}
        for p in products: p['promo']=promos.get(p['id'])
        images={}
        for row in c.execute("SELECT product_id,image_filename FROM catalog_items WHERE active=1 AND product_id IS NOT NULL ORDER BY id"):
            url=row['image_filename'] or ''
            if url.startswith('https://'):
                images.setdefault(row['product_id'],url)
        for product in products:
            product['image_url']=xa_catalog_image_url(images.get(product['id'],''))
        names={x['name'] for x in shops}
        orders=[dict(r) for r in c.execute("SELECT id,shop_name,total_sum,status,date,items_text FROM orders WHERE agent_name=? AND date>=? ORDER BY id DESC",(u['name'],month+'-01'))]
        visits=[dict(r) for r in c.execute("SELECT shop_id,visit_date FROM shop_visits WHERE agent_name=? AND visit_date>=?",(u['name'],today))]
        day=['dushanba','seshanba','chorshanba','payshanba','juma','shanba','yakshanba'][datetime.fromisoformat(today).weekday()]
        visited={r['shop_id'] for r in visits if r['visit_date'][:10]==today}
        for sh in shops:
            sh['planned_today']=day in [normalize_visit_day(x) for x in re.split(r'[,;|/]+',sh['visit_days'] or '')]
            sh['visited_today']=sh['id'] in visited
        daily=[r for r in orders if r['date'][:10]==today and r['status'] not in ('Bekor qilindi','Bekor')]
        ordered={r['shop_name'] for r in daily}
        for sh in shops:
            sh['ordered_today']=sh['name'] in ordered
            sh['visited_today']=sh['visited_today'] or sh['ordered_today']
        active={r['shop_name'] for r in orders if r['status'] not in ('Bekor qilindi','Bekor')}
        xa_control_schema(c)
        return jsonify(gps_enabled=bool(c.execute('SELECT enabled FROM xa_control_settings WHERE id=1').fetchone()[0]),agent=u['name'],company_name=xa_tenant(tid)['name'],can_add_shop=bool(u['can_add_shop']),salary=xa_pay_api_salary(c,u),shops=shops,products=products,orders=orders,stats=dict(today=today,sales=sum(safe_number(r['total_sum']) for r in daily),count=len(daily),akb=len(active),okb=len(shops),planned=sum(x['planned_today'] for x in shops),visited=sum(x['planned_today'] and x['visited_today'] for x in shops)))


@app.post('/apk/api/shop')
def apk_add_shop():
    auth=apk_auth()
    if not auth: return jsonify(error='Qayta kiring'),401
    tid,u=auth; d=request.get_json(silent=True) or {}
    name=str(d.get('name','')).strip()
    if not name or len(name)>200: return jsonify(error='Do‘kon nomi noto‘g‘ri'),400
    c=apk_db(tid)
    try:
        c.execute('BEGIN IMMEDIATE')
        current=c.execute('SELECT can_add_shop,territory FROM users WHERE tg_id=?',(u['tg_id'],)).fetchone()
        if not current or not current['can_add_shop']: return jsonify(error='Do‘kon qo‘shish huquqi yo‘q'),403
        sid=c.execute('INSERT INTO shops(name,phone,region,landmark,visit_days,territory) VALUES(?,?,?,?,?,?)',(name,str(d.get('phone',''))[:100],str(d.get('region',''))[:200],str(d.get('landmark',''))[:200],str(d.get('visit_days',''))[:200],current['territory'] or '')).lastrowid
        c.commit(); return jsonify(shop_id=sid)
    except sqlite3.IntegrityError: return jsonify(error='Bu do‘kon nomi mavjud'),409
    finally: c.close()

@app.post('/apk/api/visit')
def apk_visit():
    auth=apk_auth()
    if not auth: return jsonify(error='Qayta kiring'),401
    tid,u=auth; d=request.get_json(silent=True) or {}
    from zoneinfo import ZoneInfo
    now=datetime.now(ZoneInfo('Asia/Tashkent'))
    try:
        sid=int(d['shop']); day=datetime.strptime(d['day'],'%Y-%m-%d').date()
        if day>now.date(): raise ValueError()
    except (ValueError,TypeError,KeyError): return jsonify(error='Tashrif xato'),400
    c=apk_db(tid)
    try:
        xa_control_schema(c)
        c.execute('BEGIN IMMEDIATE')
        sh=c.execute('SELECT * FROM shops WHERE id=?',(sid,)).fetchone()
        if not sh or not sh['xa_active_flag'] or (u['territory'] and sh['territory'] and u['territory']!=sh['territory']): return jsonify(error='Do‘kon ruxsat etilmagan'),403
        stamp=day.isoformat()+' '+now.strftime('%H:%M'); nxt=(day+timedelta(days=7)).isoformat()
        if not c.execute('SELECT 1 FROM shop_visits WHERE shop_id=? AND agent_name=? AND substr(visit_date,1,10)=?',(sid,u['name'],day.isoformat())).fetchone():
            c.execute('INSERT INTO shop_visits(shop_id,shop_name,agent_name,visit_date,next_visit_date,source) VALUES(?,?,?,?,?,?)',(sid,sh['name'],u['name'],stamp,nxt,'APK'))
            c.execute("UPDATE shops SET last_visit=?,next_visit_date=? WHERE id=? AND COALESCE(last_visit,'')<=?",(stamp,nxt,sid,stamp))
        xa_record_gps(c,u,sh,d,day.isoformat())
        c.commit(); return jsonify(ok=True)
    finally: c.close()

@app.post('/apk/api/order')
def apk_order():
    auth=apk_auth()
    if not auth: return jsonify(error='Qayta kiring'),401
    tid,u=auth; d=request.get_json(silent=True) or {}
    try:
        uid=str(uuid.UUID(d['uid'])); shop_id=int(d['shop']); quantities={}
        for i in d['items']:
            pid=int(i['id']); q=float(i['qty']); assert math.isfinite(q) and 0<q<=1000000
            quantities[pid]=quantities.get(pid,0)+q
        assert quantities and len(quantities)<=500 and all(q<=1000000 for q in quantities.values())
    except (KeyError,TypeError,ValueError,AssertionError): return jsonify(error='Buyurtma xato'),400
    c=apk_db(tid)
    try:
        c.execute('BEGIN IMMEDIATE')
        old=c.execute('SELECT order_id FROM apk_orders WHERE agent_id=? AND uid=?',(u['tg_id'],uid)).fetchone()
        if old: return jsonify(order_id=old[0])
        shop=c.execute('SELECT * FROM shops WHERE id=?',(shop_id,)).fetchone()
        if not shop or not shop['xa_active_flag'] or (u['territory'] and shop['territory'] and u['territory']!=shop['territory']): return jsonify(error='Do‘kon ruxsat etilmagan'),403
        items=[]; total=cost=discount=0; lines=[]
        for pid,q in quantities.items():
            p=c.execute('SELECT * FROM products WHERE id=?',(pid,)).fetchone()
            if not p or not p['xa_active_flag'] or p['stock']<q: return jsonify(error='Yetmaydi: '+(p['name'] if p else str(pid))),409
            if not xa_category_allowed(c,u['tg_id'],p['category']): return jsonify(error='Kategoriya ruxsat etilmagan'),409
            price=p['optom_price']; discount+=xa_promo_discount(c,pid,q,price); total+=price*q; cost+=safe_number(p['cost_price'])*q
            items.append(dict(name=p['name'],qty=q,price=price)); lines.append(f"{p['name']} - {q}x = {price*q:,.0f} so'm")
            c.execute('UPDATE products SET stock=stock-? WHERE id=?',(q,pid)); record_stock_movement(c,p['name'],-q,'Buyurtma','APK')
        total=round(total-discount,2)
        if 'credit_limit' in shop.keys() and safe_number(shop['credit_limit'])>0 and shop_credit_used(c,shop['name'])+total>safe_number(shop['credit_limit']): return jsonify(error='Kredit limiti oshdi'),409
        now=datetime.now(); stamp=now.strftime('%Y-%m-%d %H:%M'); nxt=(now+timedelta(days=7)).strftime('%Y-%m-%d')
        oid=c.execute("INSERT INTO orders(shop_name,agent_name,total_sum,items_text,status,date,price_type,discount,comment,cost_total) VALUES(?,?,?,?,'Yangi',?,'optom',?,'APK',?)",(shop['name'],u['name'],total,'\n'.join(lines),stamp,discount,cost)).lastrowid
        c.execute('INSERT INTO apk_orders VALUES(?,?,?)',(u['tg_id'],uid,oid)); c.execute('UPDATE shops SET last_visit=?,next_visit_date=? WHERE id=?',(stamp,nxt,shop_id)); c.execute('INSERT INTO shop_visits(shop_id,shop_name,agent_name,visit_date,next_visit_date,source) SELECT ?,?,?,?,?,? WHERE NOT EXISTS (SELECT 1 FROM shop_visits WHERE shop_id=? AND agent_name=? AND substr(visit_date,1,10)=?)',(shop_id,shop['name'],u['name'],stamp,nxt,'order',shop_id,u['name'],stamp[:10]))
        import json
        c.execute("CREATE TABLE IF NOT EXISTS xa_notify_queue (id INTEGER PRIMARY KEY, order_id INTEGER, payload TEXT NOT NULL, target INTEGER NOT NULL DEFAULT 0, part TEXT NOT NULL, status TEXT DEFAULT 'pending', attempts INTEGER DEFAULT 0, next_at REAL DEFAULT 0, error TEXT DEFAULT '', UNIQUE(order_id,target,part))")
        payload=dict(order_id=oid,shop_name=shop['name'],agent_name=u['name'],date_str=stamp,price_type='optom',items=items,comment='APK',total=total,discount=discount,shop_info=dict(phone=shop['phone'],landmark=shop['landmark']))
        c.execute("INSERT OR IGNORE INTO xa_notify_queue(order_id,payload,part) VALUES(?,?,'setup')",(oid,json.dumps(payload,ensure_ascii=False))); c.commit(); return jsonify(order_id=oid)
    finally: c.close()

# XA Excel and warehouse extension
from openpyxl import load_workbook
from flask import abort
import math

XA_IMPORTS = {
 'agents':('Agentlar','users','tg_id',('tg_id','name','phone','territory'),'agents'),
 'shops':('Do‘konlar','shops','name',('name','phone','region','landmark','territory'),'clients'),
 'visits':('Tashrif kunlari','shops','name',('name','visit_days'),'clients'),
 'catalog':('Mahsulotlar','products','name',('name','category','barcode','cost_price','optom_price','chakana_price','stock','agent_percent'),'inventory'),
 'catalog_cards':('Katalog','catalog_items','name',('name','category','barcode','cost_price','optom_price','chakana_price','stock','agent_percent','weight','description','image_filename'),'catalog'),
 'prices':('Narxlar','products','name',('name','cost_price','optom_price','chakana_price'),'inventory'),
 'stock':('Ombor qoldig‘i','products','name',('name','stock'),'inventory'),
 'debt':('Do‘kon qarzi','shops','name',('name','debt'),'clients'),
 'suppliers':('Yetkazib beruvchilar','suppliers','name',('name','phone','note'),'inventory'),
 'raw':('Xomashyo','raw_materials','name',('name','unit','stock','avg_cost'),'production'),
}
XA_NUMERIC={'stock','debt','cost_price','optom_price','chakana_price','avg_cost','sort_order','tg_id','agent_percent'}
def xa_pro_access(module):
    if not session.get('logged_in') or not session.get('tenant_id') or session.get('role') not in ('admin','platform_owner'): abort(403)
    t=xa_tenant(session['tenant_id'])
    if not xa_active(t) or module not in xa_modules(t): abort(403)

def xa_pro_token():
    if not session.get('xa_pro_csrf'): session['xa_pro_csrf']=uuid.uuid4().hex
    return session['xa_pro_csrf']

def xa_pro_post():
    if not hmac.compare_digest(str(session.get('xa_pro_csrf','')),str(request.form.get('csrf',''))) or not session.get('xa_pro_csrf'): abort(403)

def xa_pro_book(name, sheets):
    w=Workbook(); w.remove(w.active)
    for title,cols,rows in sheets:
        sh=w.create_sheet(title); sh.append(list(cols)); sh.freeze_panes='A2'
        for row in rows:
            sh.append(list(row))
            for cell in sh[sh.max_row]:
                if isinstance(cell.value,str): cell.data_type='s'
        sh.auto_filter.ref=sh.dimensions
        for cell in sh[1]:
            cell.font=Font(bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='2563EB')
            sh.column_dimensions[cell.column_letter].width=max(18,len(str(cell.value))+4)
    b=io.BytesIO(); w.save(b); b.seek(0)
    return send_file(b,download_name=name+'.xlsx',as_attachment=True,mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/excel-center')
def xa_excel_center():
    xa_pro_access(next(iter(xa_modules(xa_tenant(session.get('tenant_id')))),'')) if session.get('tenant_id') else abort(403)
    mods=xa_modules(xa_tenant(session['tenant_id']))
    return xa_page('''<a href="/workspace">← Bosh panel</a><section><h2>Excel markazi</h2><p>Bo‘limni tanlang. Namuna, eksport va tekshiruvli import.</p><div class="xa-owner-nav">{% for k,n in sections %}<a href="/excel-center/{{k}}">{{n}}</a>{% endfor %}</div></section>''',sections=[(k,v[0]) for k,v in XA_IMPORTS.items() if v[4] in mods])

def xa_import_catalog_card(conn, vals):
    name=vals['name']
    product=conn.execute('SELECT * FROM products WHERE name=?',(name,)).fetchone()
    if not product:
        if any(c not in vals for c in ('cost_price','optom_price','chakana_price')):
            raise ValueError(f'{name}: yangi mahsulot uchun tannarx, optom va chakana narx majburiy')
        fields={'name':name,'category':vals.get('category') or 'Boshqa','stock':0}
        fields.update({k:vals[k] for k in ('barcode','cost_price','optom_price','chakana_price','agent_percent') if k in vals})
        cur=conn.execute('INSERT INTO products ('+','.join(fields)+') VALUES ('+','.join('?' for _ in fields)+')',list(fields.values()))
        product=conn.execute('SELECT * FROM products WHERE id=?',(cur.lastrowid,)).fetchone()
        log_audit(conn,'Excel katalog import','products',product['id'],'Yangi mahsulot, qoldiq 0')
    old=conn.execute('SELECT * FROM catalog_items WHERE product_id=? OR name=? ORDER BY CASE WHEN product_id=? THEN 0 ELSE 1 END,id LIMIT 1',(product['id'],name,product['id'])).fetchone()
    category=vals.get('category') or (old['category'] if old else None) or product['category'] or 'Boshqa'
    price=vals.get('optom_price', product['optom_price'])
    created=conn.execute('INSERT OR IGNORE INTO catalog_categories(name,sort_order) VALUES (?,(SELECT COALESCE(MAX(sort_order),0)+1 FROM catalog_categories))',(category,)).rowcount
    if old:
        conn.execute('UPDATE catalog_items SET category=?,price=?,product_id=?,active=1,weight=?,description=?,image_filename=? WHERE id=?',(category,price,product['id'],vals.get('weight',old['weight']),vals.get('description',old['description']),vals.get('image_filename',old['image_filename']),old['id']))
    else:
        conn.execute("INSERT INTO catalog_items(name,category,price,weight,description,image_filename,active,created_at,sort_order,product_id) VALUES (?,?,?,?,?,?,1,?,(SELECT COALESCE(MAX(sort_order),0)+1 FROM catalog_items),?)",(name,category,price,vals.get('weight',''),vals.get('description',''),vals.get('image_filename',''),datetime.now().strftime('%Y-%m-%d %H:%M:%S'),product['id']))
    log_audit(conn,'Excel katalog import','catalog',name,'Katalog kartasi saqlandi')
    return ('Yangilash' if old else 'Qo‘shish'), created

@app.route('/excel-center/<kind>',methods=['GET','POST'])
def xa_excel_section(kind):
    if kind not in XA_IMPORTS: abort(404)
    title,table,key,cols,module=XA_IMPORTS[kind]; xa_pro_access(module)
    conn=get_db_connection()
    try:
        ensure_business_plus_schema(conn)
        if kind=='catalog_cards': ensure_catalog_weight_column(conn)
        if request.args.get('download') in ('template','export'):
            if kind=='catalog_cards':
                rows=[] if request.args['download']=='template' else conn.execute("SELECT c.name,c.category,COALESCE(p.barcode,''),p.cost_price,c.price,p.chakana_price,NULL,p.agent_percent,c.weight,c.description,c.image_filename FROM catalog_items c LEFT JOIN products p ON p.id=c.product_id ORDER BY c.id").fetchall()
                return xa_pro_book('catalog', [('catalog',cols,rows)])
            rows=[] if request.args['download']=='template' else conn.execute('SELECT '+','.join(cols)+' FROM '+table+(' WHERE role=\'agent\'' if kind=='agents' else '')).fetchall()
            return xa_pro_book(kind,[(kind,cols,rows)])
        if request.method=='GET':
            return xa_page('''<a href="/excel-center">← Excel markazi</a><section><h2>{{title}}</h2><p><a href="?download=template">Excel namuna</a> · <a href="?download=export">Excel eksport</a></p><p>Ustunlar: {{cols|join(', ')}}</p><form method="post" enctype="multipart/form-data"><input type="hidden" name="csrf" value="{{csrf}}"><input type="file" name="file" accept=".xlsx" required><label><input type="checkbox" name="apply" value="1"> Tekshirishdan so‘ng darhol saqlash (belgilanmasa faqat tekshiruv)</label><label>Sabab <input name="correction_reason" required></label><button>Excelni tekshirish</button></form></section>''',title=title,cols=cols,csrf=xa_pro_token())
        xa_pro_post(); reason=request.form.get('correction_reason','').strip()
        if not reason: raise ValueError('Sabab majburiy')
        f=request.files['file']; data=f.read(4*1024*1024+1)
        if len(data)>4*1024*1024: raise ValueError('Fayl 4 MB dan oshmasin')
        import zipfile
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            if sum(x.file_size for x in z.infolist())>32*1024*1024: raise ValueError('Excel hajmi katta')
        w=load_workbook(io.BytesIO(data),read_only=True,data_only=False)
        sh=w.active; it=sh.iter_rows(values_only=True); headers=tuple(next(it));
        if kind=='catalog_cards' and headers==cols[:8]: cols=headers
        if headers!=cols: raise ValueError('Yangi Excel namunasini yuklab oling va ustunlarini o‘zgartirmang')
        conn.commit(); conn.execute('BEGIN IMMEDIATE'); seen=set(); result=[]; new_categories=0
        for i,row in enumerate(it,2):
            if i>2001: raise ValueError('Bir faylda 2000 qatorgacha')
            if all(v is None for v in row): continue
            vals=dict(zip(cols,row))
            for c,v in list(vals.items()):
                if kind in ('catalog','catalog_cards') and c!='name' and (v is None or (isinstance(v,str) and not v.strip())):
                    vals.pop(c); continue
                if isinstance(v,str) and v.startswith('='): raise ValueError(f'{i}: formula mumkin emas')
                if c in XA_NUMERIC:
                    v=float(v); 
                    if not math.isfinite(v) or (v<0 and c!='debt'): raise ValueError(f'{i}: noto‘g‘ri son')
                    if c=='agent_percent' and v>100: raise ValueError(f'{i}: agent foizi 100 dan oshmasin')
                    if c=='tg_id':
                        if v!=int(v) or v>=2**53: raise ValueError('Telegram ID noto‘g‘ri')
                        v=int(v)
                else: v=str(v or '').strip()
                vals[c]=v
            ident=vals[key]
            if not ident or ident in seen: raise ValueError(f'{i}: bo‘sh yoki takroriy kalit')
            seen.add(ident)
            if kind=='catalog_cards':
                action, created=xa_import_catalog_card(conn,vals)
                new_categories+=created
                result.append((ident,action))
                continue
            old=conn.execute(f'SELECT * FROM {table} WHERE {key}=?',(ident,)).fetchone()
            if kind=='agents' and old and old['role']!='agent': raise ValueError('Boshqa rolni o‘zgartirish mumkin emas')
            if not old and kind in ('visits','prices','stock','debt'): raise ValueError(f'{i}: avval asosiy yozuvni yarating')
            if old:
                fields=[c for c in vals if c!=key]
                if fields: conn.execute(f'UPDATE {table} SET '+','.join(c+'=?' for c in fields)+f' WHERE {key}=?',[vals[c] for c in fields]+[ident])
            else:
                if kind=='catalog' and any(c not in vals for c in ('cost_price','optom_price','chakana_price')): raise ValueError(f'{i}: yangi mahsulot uchun tannarx, optom va chakana narx majburiy')
                if kind=='agents': vals['role']='agent'
                if kind=='suppliers': vals['created_at']=datetime.now().isoformat()
                conn.execute(f'INSERT INTO {table} ('+','.join(vals)+') VALUES ('+','.join('?' for _ in vals)+')',list(vals.values()))
            if kind in ('stock','catalog') and 'stock' in vals:
                delta=vals['stock']-float((old['stock'] if old else 0) or 0)
                if delta: record_stock_movement(conn,ident,delta,reason,'Excel')
            log_audit(conn,'Excel import',table,ident,str(dict(old) if old else {})+' -> '+str(vals))
            result.append((ident,'Yangilash' if old else 'Qo‘shish'))
        apply=request.form.get('apply')=='1'
        if apply: conn.commit()
        else: conn.rollback()
        if request.headers.get('X-XA-Inline')=='1':
            message=f'{len(result)} qator '+('saqlandi' if apply else 'tekshirildi')
            if kind=='catalog_cards':
                added=sum(action=='Qo‘shish' for _,action in result)
                message+=f'. Katalog: {added} yangi, {len(result)-added} yangilandi; {new_categories} yangi kategoriya.'
            return jsonify(message=message)
        return xa_page('''<a href="/excel-center/{{kind}}">← Orqaga</a><section><h2>{{'Saqlandi' if apply else 'Tekshiruv: bazaga yozilmadi'}}</h2><p>{{rows|length}} qator</p><table>{% for r in rows %}<tr><td>{{r[0]}}</td><td>{{r[1]}}</td></tr>{% endfor %}</table></section>''',kind=kind,apply=apply,rows=result)
    except Exception as e:
        conn.rollback()
        if request.headers.get('X-XA-Inline')=='1': return jsonify(message=str(e)),400
        return xa_page('<section><h2>Import bajarilmadi</h2><p>{{error}}</p><a href="/excel-center/{{kind}}">Orqaga</a></section>',error=str(e),kind=kind),400
    finally: conn.close()

@app.route('/warehouse-pro',methods=['GET','POST'])
def xa_warehouse_pro():
    xa_pro_access('inventory'); c=get_db_connection()
    try:
        c.execute('CREATE TABLE IF NOT EXISTS xa_warehouse_docs(id INTEGER PRIMARY KEY, kind TEXT, product_id INTEGER, before_qty REAL, after_qty REAL, cost REAL, reason TEXT, actor TEXT, created_at TEXT)'); c.commit()
        if request.method=='POST':
            xa_pro_post(); c.execute('BEGIN IMMEDIATE'); p=c.execute('SELECT * FROM products WHERE id=?',(request.form['product'],)).fetchone(); kind=request.form['kind']; q=float(request.form['qty']); reason=request.form['correction_reason'].strip()
            if not p or not math.isfinite(q) or q<0 or not reason or kind not in ('inventory','writeoff','adjust'): raise ValueError('Ma’lumot noto‘g‘ri')
            before=float(p['stock'] or 0); after=before-q if kind=='writeoff' else q
            if after<0: raise ValueError('Qoldiq yetarli emas')
            cur=c.execute('INSERT INTO xa_warehouse_docs(kind,product_id,before_qty,after_qty,cost,reason,actor,created_at) VALUES(?,?,?,?,?,?,?,?)',(kind,p['id'],before,after,p['cost_price'],reason,current_actor(),datetime.now().isoformat()))
            c.execute('UPDATE products SET stock=? WHERE id=?',(after,p['id'])); record_stock_movement(c,p['name'],after-before,reason,'WH-'+str(cur.lastrowid)); c.commit(); return redirect('/warehouse-pro')
        products=c.execute('SELECT * FROM products ORDER BY name').fetchall(); rows=c.execute('SELECT d.*,p.name FROM xa_warehouse_docs d LEFT JOIN products p ON p.id=d.product_id ORDER BY d.id DESC').fetchall()
        if request.args.get('excel')=='1': return xa_pro_book('warehouse-docs',[('history',rows[0].keys() if rows else ['id'],rows)])
        return xa_page('''<a href="/workspace">← Bosh panel</a><section><h2>Ombor nazorati</h2><div class="xa-owner-nav"><a href="/stock_receipts">Kirim nakladnoylari</a><a href="/warehouse_history">Barcha o‘zgarishlar</a><a href="/excel-center/stock">Excel qoldiq</a><a href="?excel=1">Hujjatlar Excel</a></div><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><select name="kind"><option value="inventory">Inventarizatsiya (haqiqiy qoldiq)</option><option value="adjust">Korrektirovka (yangi qoldiq)</option><option value="writeoff">Spisaniya (chiqim miqdori)</option></select><select name="product">{% for p in products %}<option value="{{p.id}}">{{p.name}} — {{p.stock}}</option>{% endfor %}</select><input name="qty" type="number" min="0" step="any" required><input name="correction_reason" placeholder="Sabab" required><button>Tasdiqlash</button></form></section><section><h2>Hujjatlar tarixi</h2><div class="scroll"><table><tr><th>№ / Sana</th><th>Mahsulot</th><th>Amal</th><th>Oldin</th><th>Keyin</th><th>Farq qiymati</th><th>Xodim / sabab</th></tr>{% for r in rows %}<tr><td>WH-{{r.id}} / {{r.created_at}}</td><td>{{r.name}}</td><td>{{r.kind}}</td><td>{{r.before_qty}}</td><td>{{r.after_qty}}</td><td>{{(r.after_qty-r.before_qty)*(r.cost or 0)}}</td><td>{{r.actor}} / {{r.reason}}</td></tr>{% endfor %}</table></div></section>''',products=products,rows=rows,csrf=xa_pro_token())
    except Exception as e:
        c.rollback(); return xa_page('<section>{{error}} <a href="/warehouse-pro">Orqaga</a></section>',error=str(e)),400
    finally: c.close()



@app.route('/adjust_stock_bulk',methods=['POST'])
def adjust_stock_bulk():
    xa_pro_access('inventory'); xa_pro_post()
    reason=request.form.get('correction_reason','').strip()
    if not reason or len(reason)>500: return jsonify(message='Sababni kiriting (500 belgigacha)'),400
    c=get_db_connection()
    try:
        c.commit(); c.execute('BEGIN IMMEDIATE')
        ref='KR-'+uuid.uuid4().hex[:12].upper(); count=0
        for key,value in request.form.items():
            if not key.startswith('delta_') or not value.strip(): continue
            delta=float(value)
            if not math.isfinite(delta): raise ValueError('Miqdor noto‘g‘ri')
            if delta==0: continue
            p=c.execute('SELECT * FROM products WHERE id=?',(int(key[6:]),)).fetchone()
            if not p: raise ValueError('Mahsulot topilmadi')
            before=float(p['stock'] or 0); after=before+delta
            if not math.isfinite(after) or after<0: raise ValueError(p['name']+': qoldiq yetarli emas')
            c.execute('UPDATE products SET stock=? WHERE id=?',(after,p['id']))
            record_stock_movement(c,p['name'],delta,reason,ref)
            log_audit(c,'Korrektirovka','product',p['id'],f'{ref}: {before} -> {after}; {reason}')
            count+=1
        if not count: raise ValueError('Kamida bitta miqdor kiriting')
        c.commit(); return jsonify(message=f'{count} mahsulot tuzatildi. Hujjat: {ref}')
    except Exception as e:
        c.rollback(); return jsonify(message=str(e)),400
    finally: c.close()


# ===== Tenant URL and browser session isolation =====
from flask.sessions import SecureCookieSessionInterface
from werkzeug.utils import redirect as _xa_wsgi_redirect
import unicodedata as _xa_unicode

_xa_root_segments = {r.rule.split('/')[1] for r in app.url_map.iter_rules() if r.rule.startswith('/') and r.rule.split('/')[1] and '<' not in r.rule.split('/')[1]}
_xa_root_segments.add('demo')
_xa_global_segments = {'demo','xa-sales','static','apk','agent_app','staff_app','agent_catalog','healthz','registration'}

def _xa_aliases():
    with get_platform_connection() as c:
        rows=c.execute('SELECT id,name FROM tenants ORDER BY id').fetchall()
    ids={r['id'] for r in rows}; used=set(_xa_root_segments)|ids; result={}
    for r in rows:
        tid=r['id']; name=_xa_unicode.normalize('NFKD',r['name']).encode('ascii','ignore').decode().lower()
        base=re.sub(r'[^a-z0-9]+','-',name).strip('-')[:48] or 'company'
        alias=base; n=2
        while alias in used and alias!=tid:
            alias=base+'-'+str(n); n+=1
        used.add(alias); result[tid]=alias
    return result

def _xa_prefix(tid):
    return '/'+_xa_aliases().get(tid,tid)

class _XASessionInterface(SecureCookieSessionInterface):
    def get_cookie_name(self, app):
        scope=request.environ.get('xa.scope','legacy')
        return 'xa_session_'+hashlib.sha256(scope.encode()).hexdigest()[:24]
    def get_cookie_path(self, app):
        return request.environ.get('xa.cookie_path','/')
    def open_session(self, app, req):
        value=super().open_session(app,req)
        tid=req.environ.get('xa.tenant')
        if value is not None and tid and value.get('tenant_id') not in (None,tid):
            value.clear()
        if value is not None and tid and value.get('xa_owner'):
            owner_cookie=req.cookies.get('xa_session_'+hashlib.sha256(b'owner').hexdigest()[:24])
            try:
                owner=self.get_signing_serializer(app).loads(owner_cookie or '',max_age=int(app.permanent_session_lifetime.total_seconds()))
                if not owner.get('xa_owner'): value.clear()
            except Exception: value.clear()
        return value
    def save_session(self, app, sess, response):
        target=request.environ.get('xa.transfer')
        if target:
            old_scope=request.environ.get('xa.scope','legacy'); old_path=request.environ.get('xa.cookie_path','/')
            request.environ['xa.scope']='tenant:'+target; request.environ['xa.cookie_path']=_xa_prefix(target)+'/'
            try: super().save_session(app,sess,response)
            finally:
                request.environ['xa.scope']=old_scope; request.environ['xa.cookie_path']=old_path
            return
        super().save_session(app,sess,response)

app.session_interface=_XASessionInterface()
app.config.update(SESSION_COOKIE_HTTPONLY=True,SESSION_COOKIE_SAMESITE='Lax',SESSION_COOKIE_SECURE=WEB_BASE_URL.startswith('https://'))

_xa_original_wsgi=app.wsgi_app

def _xa_scoped_wsgi(environ,start_response):
    path=environ.get('PATH_INFO','/'); first=path.split('/')[1]
    if first=='xa-sales':
        environ['xa.scope']='owner'; environ['xa.cookie_path']='/'
    elif first and first not in _xa_root_segments:
        aliases=_xa_aliases(); tid=next((k for k,v in aliases.items() if v==first),None)
        if tid is None and first in aliases: tid=first
        if tid:
            prefix='/'+aliases[tid]; rest=path[len(first)+1:] or '/'
            if first!=aliases[tid] and environ.get('REQUEST_METHOD') in ('GET','HEAD'):
                query=environ.get('QUERY_STRING',''); return _xa_wsgi_redirect(prefix+rest+('?' +query if query else ''),302)(environ,start_response)
            environ['xa.scope']='tenant:'+tid; environ['xa.tenant']=tid; environ['xa.cookie_path']=prefix+'/'
            if rest!='/':
                if rest.split('/')[1] in _xa_global_segments and rest != '/apk/accounts': return _xa_wsgi_redirect(prefix+'/',302)(environ,start_response)
                environ['PATH_INFO']=rest; environ['SCRIPT_NAME']=environ.get('SCRIPT_NAME','')+prefix
            else:
                environ['PATH_INFO']='/'+tid+'/'
    return _xa_original_wsgi(environ,start_response)

app.wsgi_app=_xa_scoped_wsgi

@app.after_request
def _xa_scoped_response(response):
    tid=request.environ.get('xa.tenant') or request.environ.get('xa.transfer')
    if not tid: return response
    prefix=_xa_prefix(tid)
    def scoped(path):
        if not path.startswith('/') or path.startswith('//'): return path
        first=re.split(r'[/#?]',path[1:],1)[0]
        if path.split('?',1)[0].split('#',1)[0] == '/apk/accounts': return prefix+path
        if path.startswith(('/delivery/api/', '/product/')) or first in _xa_global_segments or first==prefix[1:]: return path
        if first==tid and path=='/'+tid+'/': return prefix+'/'
        if first=='login': return prefix+'/'
        if not first: return prefix+('/workspace'+path[1:] if path!='/' else '/workspace')
        if first in _xa_root_segments: return prefix+path
        return path
    if 'Location' in response.headers: response.headers['Location']=scoped(response.headers['Location'])
    if response.mimetype=='text/html' and not response.is_streamed and not response.direct_passthrough:
        body=response.get_data(as_text=True)
        # Existing templates contain both literal HTML URLs and JavaScript fetch URLs.
        body=re.sub(r"""(["'`])(/(?!/)[^\s"'`<>]*)""",lambda m:m[1]+scoped(m[2]),body)
        response.set_data(body)
    return response


app.after_request_funcs[None].remove(_xa_scoped_response)
app.after_request_funcs[None].insert(0,_xa_scoped_response)


@app.get('/apk/api/version')
def apk_version():
    with get_platform_connection() as c:
        import json
        raw = _platform_setting_value(c, 'apk_release_v1', '{}')
        release = json.loads(raw)
    response = jsonify(release)
    response.headers['Cache-Control'] = 'no-store'
    return response

@app.route('/xa-sales/apk-versions', methods=['GET','POST'])
def xa_apk_versions():
    if not session.get('xa_owner'):
        return redirect(url_for('xa_sales_login'))
    import json
    message = ''
    with get_platform_connection() as c:
        release = json.loads(_platform_setting_value(c, 'apk_release_v1', '{}'))
        if request.method == 'POST':
            xa_pro_check = session.get('xa_apk_release_csrf','')
            if not xa_pro_check or not hmac.compare_digest(xa_pro_check, request.form.get('csrf','')):
                return 'CSRF', 403
            try:
                version = int(request.form.get('version_code',''))
                name = request.form.get('version_name','').strip()[:80]
                url = request.form.get('url','').strip()
                if version < 5 or version > 2100000000 or version < int(release.get('version_code',0)) or not name or not re.fullmatch(r'https://github\.com/[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+/releases/download/[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+\.apk',url):
                    raise ValueError()
                release = dict(version_code=version, version_name=name, url=url, notes=request.form.get('notes','')[:2000])
                c.execute('INSERT INTO platform_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value',('apk_release_v1',json.dumps(release)))
                c.commit()
                message = 'Versiya e’lon qilindi.'
            except ValueError:
                message = 'Versiya kodi va GitHub Releases APK manzilini tekshiring.'
    return xa_page('''<a href="/xa-sales">← Boshqaruv</a><h2>APK versiyalari</h2><p>{{message}}</p><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><label>Version code<input name="version_code" type="number" min="5" required value="{{r.get('version_code',5)}}"></label><label>Versiya nomi<input name="version_name" required value="{{r.get('version_name','1.4')}}"></label><label>GitHub Releases APK URL<input name="url" type="url" required value="{{r.get('url','')}}"></label><label>Yangiliklar<textarea name="notes">{{r.get('notes','')}}</textarea></label><button>E’lon qilish</button></form>''',message=message,r=release,csrf=session.setdefault('xa_apk_release_csrf',uuid.uuid4().hex))


@app.route('/xa-sales/backup-now', methods=['GET','POST'])
def xa_backup_now():
    if not session.get('xa_owner'): return redirect(url_for('xa_sales_login'))
    token=session.setdefault('xa_backup_csrf',uuid.uuid4().hex)
    message=''
    if request.method=='POST':
        if not hmac.compare_digest(token,request.form.get('csrf','')): return 'CSRF',403
        message='Zaxira muvaffaqiyatli' if backup_platform_and_tenants() else 'Zaxira xatosi: PythonAnywhere loglarini tekshiring'
    return xa_page('<section><h2>Bulut zaxirasi</h2><p>{{message}}</p><p>Oxirgi zaxira: {{health.backup_at}}</p><form method="post"><input type="hidden" name="csrf" value="{{token}}"><button>Zaxiralash</button></form><a href="/xa-sales/system">Tizim nazorati</a></section>',message=message,health=_v8_health,token=token)

@app.get('/demo')
def xa_demo():
    return xa_page('<section class="hero"><h1>Xoji Aka demo</h1><p>Namuna ma’lumotlari. Haqiqiy mijoz bazasiga ulanmagan.</p></section><section><h2>Kunlik savdo</h2><p>12 buyurtma · 2 450 000 so‘m · 8 tashrif</p><h2>Ombor</h2><table><tr><th>Mahsulot</th><th>Qoldiq</th></tr><tr><td>Namuna A</td><td>120</td></tr><tr><td>Namuna B</td><td>45</td></tr></table><h2>Qarzdorlik</h2><p>Namuna do‘kon: 350 000 so‘m</p><a href="/#register">Ariza yuborish</a></section>')

# Xoji Aka — embedded agent KPI

def xa_kpi_month(value=None):
    from datetime import timezone, timedelta
    default = datetime.now(timezone(timedelta(hours=5))).strftime('%Y-%m')
    if value and re.fullmatch(r'\d{4}-\d{2}', value):
        try:
            datetime.strptime(value, '%Y-%m')
            return value
        except ValueError:
            pass
    return default


def xa_kpi_init(c):
    c.execute('''CREATE TABLE IF NOT EXISTS agent_kpi (
        agent_id INTEGER NOT NULL, month TEXT NOT NULL,
        sales_target REAL NOT NULL DEFAULT 0, akb_target INTEGER NOT NULL DEFAULT 0,
        visit_target INTEGER NOT NULL DEFAULT 0, bonus REAL NOT NULL DEFAULT 0,
        PRIMARY KEY(agent_id,month))''')


def xa_kpi_rows(c, month):
    xa_kpi_init(c)
    rows=[]
    for a in c.execute("SELECT tg_id,name FROM users WHERE lower(role)='agent' ORDER BY name").fetchall():
        p=c.execute('SELECT * FROM agent_kpi WHERE agent_id=? AND month=?',(a['tg_id'],month)).fetchone()
        targets=[p[k] if p else 0 for k in ('sales_target','akb_target','visit_target')]
        bonus=p['bonus'] if p else 0
        duplicate=c.execute("SELECT COUNT(*) FROM users WHERE lower(role)='agent' AND name=?",(a['name'],)).fetchone()[0]>1
        sales=c.execute("SELECT COALESCE(SUM(total_sum),0) FROM orders WHERE agent_name=? AND substr(date,1,7)=? AND status='Yetkazildi'",(a['name'],month)).fetchone()[0]
        akb=c.execute('SELECT COUNT(DISTINCT shop_id) FROM shop_visits WHERE agent_name=? AND substr(visit_date,1,7)=?',(a['name'],month)).fetchone()[0]
        visits=c.execute('SELECT COUNT(*) FROM (SELECT DISTINCT shop_id,substr(visit_date,1,10) FROM shop_visits WHERE agent_name=? AND substr(visit_date,1,7)=?)',(a['name'],month)).fetchone()[0]
        actual=[sales,akb,visits]
        pct=[round(max(0,v)*100/t,1) if t>0 else 0 for v,t in zip(actual,targets)]
        active=[min(100,v) for v,t in zip(pct,targets) if t>0]
        score=round(sum(active)/len(active),1) if active and not duplicate else 0
        earned=bonus if active and all(v>=t for v,t in zip(actual,targets) if t>0) and not duplicate else 0
        rows.append(dict(id=a['tg_id'],name=a['name'],targets=targets,actual=actual,pct=pct,score=score,bonus=bonus,earned=earned,duplicate=duplicate))
    return sorted(rows,key=lambda r:(r['score'],r['actual'][0]),reverse=True)


def xa_kpi_allowed():
    tid=session.get('tenant_id')
    if not tid or not session.get('logged_in') or session.get('role')!='admin': return False
    t=xa_tenant(tid)
    return bool(t and xa_active(t) and 'agents' in xa_modules(t))


@app.context_processor
def xa_kpi_context():
    if request.endpoint!='index' or not xa_kpi_allowed(): return {'xa_kpi_panel':None}
    month=xa_kpi_month(request.args.get('kpi_month'))
    c=None
    try:
        c=get_db_connection()
        rows=xa_kpi_rows(c,month)
        c.commit()
        return {'xa_kpi_panel':dict(month=month,rows=rows,csrf=session.setdefault('xa_kpi_csrf',uuid.uuid4().hex),message=session.pop('xa_kpi_message',''))}
    except Exception:
        app.logger.exception('KPI hisoblash xatosi')
        return {'xa_kpi_panel':dict(month=month,rows=[],error='KPI ma’lumotlarini yuklab bo‘lmadi.')}
    finally:
        if c is not None: c.close()


@app.post('/agents/kpi/save')
def xa_kpi_save():
    if not xa_kpi_allowed(): abort(403)
    token=session.get('xa_kpi_csrf','')
    if not token or not hmac.compare_digest(token,request.form.get('csrf','')): abort(403)
    month=xa_kpi_month(request.form.get('month'))
    c=None
    try:
        if month!=request.form.get('month'): raise ValueError('Oy')
        aid=int(request.form['agent_id'])
        vals=[float(request.form[k]) for k in ('sales_target','akb_target','visit_target','bonus')]
        if any(not math.isfinite(v) or v<0 or v>1e15 for v in vals) or any(not v.is_integer() for v in vals[1:3]): raise ValueError('Reja')
        c=get_db_connection()
        with c:
            xa_kpi_init(c)
            if not c.execute("SELECT 1 FROM users WHERE tg_id=? AND lower(role)='agent'",(aid,)).fetchone(): raise ValueError('Agent')
            c.execute('''INSERT INTO agent_kpi VALUES (?,?,?,?,?,?) ON CONFLICT(agent_id,month) DO UPDATE SET sales_target=excluded.sales_target,akb_target=excluded.akb_target,visit_target=excluded.visit_target,bonus=excluded.bonus''',(aid,month,*vals))
            log_audit(c,'KPI rejasi','agent',str(aid),str((month,vals)))
        session['xa_kpi_message']='Reja saqlandi.'
    except (ValueError,KeyError,TypeError,OverflowError):
        session['xa_kpi_message']='Reja ma’lumotlarini tekshiring.'
    except Exception:
        app.logger.exception('KPI saqlash xatosi')
        session['xa_kpi_message']='Rejani saqlab bo‘lmadi.'
    finally:
        if c is not None: c.close()
    return redirect('/workspace?kpi_month='+month+'#tab-agents')



# ===== XA agent monthly remuneration =====
def xa_pay_init(c):
    c.execute("""CREATE TABLE IF NOT EXISTS xa_pay_rates (
        agent_id INTEGER NOT NULL, month TEXT NOT NULL, amount INTEGER NOT NULL CHECK(amount>=0),
        PRIMARY KEY(agent_id,month))""")
    c.execute("""CREATE TABLE IF NOT EXISTS xa_pay_awards (
        id INTEGER PRIMARY KEY, agent_id INTEGER NOT NULL, month TEXT NOT NULL,
        award_date TEXT NOT NULL, amount INTEGER NOT NULL CHECK(amount>0),
        reason TEXT NOT NULL, request_id TEXT UNIQUE NOT NULL, voided INTEGER NOT NULL DEFAULT 0)""")
    c.execute("""CREATE TABLE IF NOT EXISTS xa_pay_goal_rewards (
        agent_id INTEGER NOT NULL, month TEXT NOT NULL,
        sales INTEGER NOT NULL DEFAULT 0 CHECK(sales>=0),
        akb INTEGER NOT NULL DEFAULT 0 CHECK(akb>=0),
        visits INTEGER NOT NULL DEFAULT 0 CHECK(visits>=0),
        PRIMARY KEY(agent_id,month))""")


def xa_pay_monthly(c, aid, month, kpi_row=None):
    xa_pay_init(c)
    a=c.execute("SELECT name FROM users WHERE tg_id=? AND lower(role)='agent'",(aid,)).fetchone()
    if not a: return None
    if kpi_row is None:
        kpi_row=next((r for r in xa_kpi_rows(c,month) if r['id']==aid),None)
    duplicate=bool(kpi_row and kpi_row['duplicate'])
    rate=c.execute("SELECT month,amount FROM xa_pay_rates WHERE agent_id=? AND month<=? ORDER BY month DESC LIMIT 1",(aid,month)).fetchone()
    fixed=rate['amount'] if rate else 0
    awards=c.execute("SELECT id,award_date,amount,reason,voided FROM xa_pay_awards WHERE agent_id=? AND month=? ORDER BY award_date DESC,id DESC",(aid,month)).fetchall()
    manual=sum(x['amount'] for x in awards if not x['voided'])
    goal=c.execute("SELECT sales,akb,visits FROM xa_pay_goal_rewards WHERE agent_id=? AND month=?",(aid,month)).fetchone()
    amounts=[goal[k] if goal else 0 for k in ('sales','akb','visits')]
    earned=[v if kpi_row and not duplicate and t>0 and actual>=t else 0 for v,t,actual in zip(amounts,kpi_row['targets'] if kpi_row else [0]*3,kpi_row['actual'] if kpi_row else [0]*3)]
    combined=(kpi_row['earned'] if kpi_row else 0)
    kpi=combined+sum(earned)
    commission=advances=0
    if not duplicate:
        old=apk_shared_salary(c,a['name'],month)
        commission,advances=old['earned'],old['advances']
    gross=commission+fixed+manual+kpi
    return dict(month=month, name=a['name'], agent_id=aid, commission=commission,
        fixed=fixed, fixed_since=rate['month'] if rate else '', manual_bonus=manual,
        bonus_items=[dict(x) for x in awards], goal_amounts=amounts, goal_earned=earned,
        combined_kpi=combined, kpi=kpi, gross=None if duplicate else gross,
        advances=advances, balance=None if duplicate else gross-advances, duplicate=duplicate)


def xa_pay_api_salary(c,u):
    salary=apk_shared_salary(c,u['name'])
    month=xa_kpi_month()
    monthly=xa_pay_monthly(c,u['tg_id'],month)
    if monthly:
        monthly={k:v for k,v in monthly.items() if k not in ('bonus_items','name','agent_id')}
        salary['monthly']=monthly
    c.commit()
    return salary


def xa_pay_amount(value, minimum=0):
    if not re.fullmatch(r'[0-9]{1,13}',str(value or '')):
        raise ValueError('Summa faqat butun raqam bo‘lishi kerak')
    n=int(value)
    if not minimum<=n<=10**12: raise ValueError('Summa chegarasi')
    return n


@app.context_processor
def xa_pay_context():
    if request.endpoint!='index' or not xa_kpi_allowed(): return {'xa_pay_panel':None}
    month=xa_kpi_month(request.args.get('kpi_month'))
    c=None
    try:
        c=get_db_connection()
        rows=[]
        for k in xa_kpi_rows(c,month):
            p=xa_pay_monthly(c,k['id'],month,k)
            if p:
                p['request_id']=uuid.uuid4().hex
                rows.append(p)
        c.commit()
        return {'xa_pay_panel':dict(month=month,rows=rows,csrf=session.setdefault('xa_pay_csrf',uuid.uuid4().hex),message=session.pop('xa_pay_message',''))}
    except Exception:
        app.logger.exception('Agent oylik hisobi xatosi')
        return {'xa_pay_panel':dict(month=month,rows=[],message='Oylik ma’lumotlarini yuklab bo‘lmadi.')}
    finally:
        if c is not None: c.close()


@app.post('/agents/pay/save')
def xa_pay_save():
    if not xa_kpi_allowed(): abort(403)
    csrf=session.get('xa_pay_csrf','')
    if not csrf or not hmac.compare_digest(csrf,request.form.get('csrf','')): abort(403)
    month=xa_kpi_month(request.form.get('month'))
    c=None
    try:
        if month!=request.form.get('month'): raise ValueError('Oy')
        aid=int(request.form['agent_id'])
        action=request.form.get('action')
        c=get_db_connection()
        with c:
            xa_pay_init(c)
            if not c.execute("SELECT 1 FROM users WHERE tg_id=? AND lower(role)='agent'",(aid,)).fetchone(): raise ValueError('Agent')
            if action=='fixed':
                amount=xa_pay_amount(request.form.get('amount'))
                c.execute("""INSERT INTO xa_pay_rates(agent_id,month,amount) VALUES(?,?,?)
                    ON CONFLICT(agent_id,month) DO UPDATE SET amount=excluded.amount""",(aid,month,amount))
                log_audit(c,'Doimiy qo‘shimcha oylik','agent',aid,f'{month}: {amount}')
            elif action=='goals':
                amounts=[xa_pay_amount(request.form.get(k)) for k in ('sales','akb','visits')]
                c.execute("""INSERT INTO xa_pay_goal_rewards(agent_id,month,sales,akb,visits) VALUES(?,?,?,?,?)
                    ON CONFLICT(agent_id,month) DO UPDATE SET sales=excluded.sales,akb=excluded.akb,visits=excluded.visits""",(aid,month,*amounts))
                log_audit(c,'KPI alohida mukofotlari','agent',aid,f'{month}: {amounts}')
            elif action=='award':
                amount=xa_pay_amount(request.form.get('amount'),1)
                day=request.form.get('award_date','')
                reason=request.form.get('reason','').strip()
                rid=request.form.get('request_id','')
                if not re.fullmatch(r'[0-9a-f]{32}',rid) or not 1<=len(reason)<=250: raise ValueError('Sabab')
                if not re.fullmatch(r'\d{4}-\d{2}-\d{2}',day) or datetime.strptime(day,'%Y-%m-%d').strftime('%Y-%m-%d')!=day or day[:7]!=month: raise ValueError('Sana')
                result=c.execute("""INSERT INTO xa_pay_awards(agent_id,month,award_date,amount,reason,request_id)
                    VALUES(?,?,?,?,?,?) ON CONFLICT(request_id) DO NOTHING""",(aid,month,day,amount,reason,rid))
                if result.rowcount: log_audit(c,'Bir martalik mukofot','agent',aid,f'{day}: {amount}; {reason}')
            elif action=='void':
                ident=int(request.form['award_id'])
                result=c.execute("UPDATE xa_pay_awards SET voided=1 WHERE id=? AND agent_id=? AND month=? AND voided=0",(ident,aid,month))
                if result.rowcount: log_audit(c,'Mukofot bekor qilindi','agent',aid,f'{month}: #{ident}')
            else: raise ValueError('Amal')
        session['xa_pay_message']='Oylik sozlamalari saqlandi.'
    except (ValueError,KeyError,TypeError,OverflowError):
        session['xa_pay_message']='Oy, agent, summa va sababni tekshiring.'
    except Exception:
        app.logger.exception('Agent oylik sozlamalarida xato')
        session['xa_pay_message']='Saqlab bo‘lmadi.'
    finally:
        if c is not None: c.close()
    return redirect('/workspace?kpi_month='+month+'#tab-agents')


# Browser admin routes must keep the tenant session; APK API stays global.
_xa_root_segments.add('agents')


# ===== XA warehouse returns and losses =====
def xa_returns_allowed():
    tid=session.get('tenant_id')
    if not tid or not session.get('logged_in') or session.get('role')!='admin': return False
    t=xa_tenant(tid)
    return bool(t and xa_active(t) and 'inventory' in xa_modules(t))

def xa_returns_init(c):
    c.execute("""CREATE TABLE IF NOT EXISTS xa_returns (
        id INTEGER PRIMARY KEY, token TEXT UNIQUE NOT NULL,
        product_id INTEGER NOT NULL, product_name TEXT NOT NULL,
        kind TEXT NOT NULL, qty REAL NOT NULL, cost REAL NOT NULL,
        reason TEXT NOT NULL, source TEXT NOT NULL, actor TEXT NOT NULL,
        created_at TEXT NOT NULL)""")

@app.context_processor
def xa_returns_context():
    if request.endpoint!='index' or not xa_returns_allowed(): return {'xa_returns_panel':None}
    c=None
    try:
        c=get_db_connection(); xa_returns_init(c); c.commit()
        rows=c.execute('SELECT * FROM xa_returns ORDER BY id DESC LIMIT 100').fetchall()
        loss=c.execute("SELECT COALESCE(SUM(qty*cost),0) FROM xa_returns WHERE kind IN ('brak','expired','return_bad') AND substr(created_at,1,7)=?",(xa_kpi_month(),)).fetchone()[0]
        return {'xa_returns_panel':dict(rows=rows,loss=loss,products=c.execute('SELECT id,name,stock FROM products ORDER BY name').fetchall(),csrf=session.setdefault('xa_returns_csrf',uuid.uuid4().hex),token=uuid.uuid4().hex,message=session.pop('xa_returns_message',''))}
    except Exception:
        app.logger.exception('Ombor nazorati'); return {'xa_returns_panel':None}
    finally:
        if c is not None: c.close()

@app.post('/warehouse/returns/save')
def xa_returns_save():
    if not xa_returns_allowed(): abort(403)
    csrf=session.get('xa_returns_csrf','')
    if not csrf or not hmac.compare_digest(csrf,request.form.get('csrf','')): abort(403)
    c=None
    try:
        kind=request.form['kind']; qty=float(request.form['qty']); pid=int(request.form['product_id']); token=request.form['token']
        reason=request.form.get('reason','').strip(); source=request.form.get('source','').strip()
        if kind not in ('return_good','return_bad','brak','expired') or not math.isfinite(qty) or not 0<qty<=1e9 or not reason or len(reason)>500 or len(source)>200 or not re.fullmatch('[0-9a-f]{32}',token): raise ValueError('Ma’lumotlarni tekshiring')
        if kind.startswith('return_') and not source: raise ValueError('Do‘kon yoki nakladnoy raqamini kiriting')
        c=get_db_connection(); xa_returns_init(c); c.commit(); c.execute('BEGIN IMMEDIATE')
        if c.execute('SELECT 1 FROM xa_returns WHERE token=?',(token,)).fetchone():
            c.rollback(); session['xa_returns_message']='Hujjat avval saqlangan.'; return redirect('/workspace#tab-inventory')
        p=c.execute('SELECT * FROM products WHERE id=?',(pid,)).fetchone()
        if not p: raise ValueError('Mahsulot topilmadi')
        delta=qty if kind=='return_good' else (-qty if kind in ('brak','expired') else 0)
        stock=float(p['stock'] or 0); cost=float(p['cost_price'] or 0)
        if not math.isfinite(stock+delta) or stock+delta<0 or not math.isfinite(cost) or cost<0: raise ValueError('Qoldiq yoki tannarx noto‘g‘ri')
        stamp=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        cur=c.execute('INSERT INTO xa_returns(token,product_id,product_name,kind,qty,cost,reason,source,actor,created_at) VALUES(?,?,?,?,?,?,?,?,?,?)',(token,pid,p['name'],kind,qty,cost,reason,source,current_actor(),stamp))
        ref='VR-'+str(cur.lastrowid)
        if delta:
            c.execute('UPDATE products SET stock=? WHERE id=?',(stock+delta,pid)); record_stock_movement(c,p['name'],delta,kind+': '+reason,ref)
        log_audit(c,'Vozvrat / brak','product',pid,ref+' '+kind+' '+str(qty)+' '+reason)
        c.commit(); session['xa_returns_message']='Saqlandi: '+ref
    except (ValueError,KeyError,TypeError,OverflowError) as e:
        if c is not None: c.rollback()
        session['xa_returns_message']=str(e)
    except Exception:
        if c is not None: c.rollback()
        app.logger.exception('Vozvrat saqlash'); session['xa_returns_message']='Saqlashda xato.'
    finally:
        if c is not None: c.close()
    return redirect('/workspace#tab-inventory')

def xa_promo_init(c):
    c.execute('CREATE TABLE IF NOT EXISTS xa_promos (product_id INTEGER PRIMARY KEY, min_qty REAL NOT NULL, percent REAL NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL)')

def xa_promo_allowed():
    tid=session.get('tenant_id')
    if not tid or not session.get('logged_in') or session.get('role')!='admin': return False
    t=xa_tenant(tid)
    return bool(t and xa_active(t) and 'catalog' in xa_modules(t))

def xa_promo_discount(c,pid,qty,price):
    xa_promo_init(c)
    day=datetime.now().strftime('%Y-%m-%d')
    r=c.execute('SELECT percent FROM xa_promos WHERE product_id=? AND min_qty<=? AND start_day<=? AND end_day>=?',(pid,qty,day,day)).fetchone()
    return round(qty*price*r[0]/100,2) if r else 0

@app.context_processor
def xa_promo_context():
    if request.endpoint!='index' or not xa_promo_allowed(): return {'xa_promo':None}
    c=get_db_connection()
    try:
        xa_promo_init(c); c.commit()
        return {'xa_promo':dict(rows=c.execute('SELECT p.id,p.name,a.min_qty,a.percent,a.start_day,a.end_day FROM products p LEFT JOIN xa_promos a ON p.id=a.product_id ORDER BY p.name').fetchall(),csrf=session.setdefault('xa_promo_csrf',uuid.uuid4().hex),message=session.pop('xa_promo_message',''))}
    finally: c.close()

@app.post('/catalog/promo/save')
def xa_promo_save():
    if not xa_promo_allowed(): abort(403)
    token=session.get('xa_promo_csrf','')
    if not token or not hmac.compare_digest(token,request.form.get('csrf','')): abort(403)
    c=get_db_connection()
    try:
        with c:
            xa_promo_init(c)
            pid=int(request.form['pid'])
            if not c.execute('SELECT 1 FROM products WHERE id=?',(pid,)).fetchone(): raise ValueError()
            if request.form.get('action')=='delete':
                c.execute('DELETE FROM xa_promos WHERE product_id=?',(pid,))
            else:
                qty=float(request.form['qty']); pct=float(request.form['pct']); start=request.form['start']; end=request.form['end']
                if not math.isfinite(qty) or not 0<qty<=1e9 or not math.isfinite(pct) or not 0<pct<=100: raise ValueError()
                if datetime.strptime(start,'%Y-%m-%d')>datetime.strptime(end,'%Y-%m-%d'): raise ValueError()
                c.execute('INSERT OR REPLACE INTO xa_promos VALUES(?,?,?,?,?)',(pid,qty,pct,start,end))
            log_audit(c,'Aksiya','product',pid,request.form.get('action','save'))
        session['xa_promo_message']='Aksiya saqlandi.'
    except (ValueError,KeyError,TypeError,OverflowError): session['xa_promo_message']='Ma’lumotlarni tekshiring.'
    finally: c.close()
    return redirect('/workspace#tab-catalog')


# XA Market: tenant-scoped customer access and order requests
from werkzeug.security import generate_password_hash, check_password_hash

def xa_market_init(c):
    c.execute('CREATE TABLE IF NOT EXISTS xa_market_accounts (shop_id INTEGER PRIMARY KEY, login TEXT UNIQUE NOT NULL, pw TEXT NOT NULL)')
    c.execute('CREATE TABLE IF NOT EXISTS xa_market_requests (id INTEGER PRIMARY KEY, shop_id INTEGER NOT NULL, product_id INTEGER NOT NULL, qty REAL NOT NULL, price REAL NOT NULL, created TEXT NOT NULL, status TEXT NOT NULL DEFAULT "Yangi")')

def xa_market_tenant(tid):
    t=xa_tenant(tid)
    return t if xa_active(t) and {'clients','catalog','orders'}.issubset(xa_modules(t)) else None

@app.context_processor
def xa_market_context():
    if request.endpoint!='index' or session.get('role')!='admin' or not session.get('logged_in') or not session.get('tenant_id'): return {}
    tid=session['tenant_id']
    if not xa_market_tenant(tid): return {}
    c=apk_db(tid)
    try:
        xa_market_init(c); c.commit()
        return dict(xa_market=dict(shops=c.execute('SELECT s.id,s.name,a.login FROM shops s LEFT JOIN xa_market_accounts a ON a.shop_id=s.id ORDER BY s.name').fetchall(), requests=c.execute('SELECT r.*,s.name AS shop,p.name AS product FROM xa_market_requests r JOIN shops s ON s.id=r.shop_id JOIN products p ON p.id=r.product_id ORDER BY r.id DESC LIMIT 100').fetchall(), csrf=session.setdefault('market_admin_csrf',uuid.uuid4().hex),url=url_for('xa_market_login',tid=tid)))
    finally: c.close()

@app.post('/market-admin/account')
def xa_market_account():
    abort(403)
    tid=session.get('tenant_id')
    if not tid or not session.get('logged_in') or session.get('role')!='admin' or not xa_market_tenant(tid): abort(403)
    if not session.get('market_admin_csrf') or not hmac.compare_digest(session['market_admin_csrf'],request.form.get('csrf','')): abort(403)
    c=apk_db(tid)
    try:
        with c:
            xa_market_init(c); sid=int(request.form['shop_id'])
            if not c.execute('SELECT 1 FROM shops WHERE id=?',(sid,)).fetchone(): abort(404)
            if request.form.get('action')=='delete': c.execute('DELETE FROM xa_market_accounts WHERE shop_id=?',(sid,))
            else:
                login=request.form.get('login','').strip().lower(); pw=request.form.get('password','')
                if not 3<=len(login)<=80 or not 10<=len(pw)<=128: return 'Login 3–80, parol 10–128 belgi',400
                c.execute('INSERT INTO xa_market_accounts VALUES(?,?,?) ON CONFLICT(shop_id) DO UPDATE SET login=excluded.login,pw=excluded.pw',(sid,login,generate_password_hash(pw)))
    except (ValueError,KeyError,sqlite3.IntegrityError): return 'Login yoki do‘kon ma’lumoti xato',400
    finally: c.close()
    return redirect('/workspace#tab-clients')

@app.route('/market/<tid>/login',methods=['GET','POST'])
def xa_market_login(tid):
    return "Buyurtmalar faqat Telegram bot orqali qabul qilinadi", 403
    if not xa_market_tenant(tid): abort(404)
    if request.method=='POST':
        c=apk_db(tid)
        try:
            xa_market_init(c); c.commit()
            a=c.execute('SELECT * FROM xa_market_accounts WHERE login=?',(request.form.get('login','').strip().lower(),)).fetchone()
            if not a or not check_password_hash(a['pw'],request.form.get('password','')): return 'Login yoki parol xato',401
            session['market_auth']=[tid,a['shop_id'],hashlib.sha256(a['pw'].encode()).hexdigest()]; session['market_csrf']=uuid.uuid4().hex
            return redirect(url_for('xa_market_home',tid=tid))
        finally: c.close()
    return xa_page('<section><h2>Do‘konchilar kabineti</h2><form method="post"><input name="login" placeholder="Login" required><input name="password" type="password" placeholder="Parol" required><button>Kirish</button></form></section>')

@app.route('/market/<tid>',methods=['GET','POST'])
def xa_market_home(tid):
    return "Buyurtmalar faqat Telegram bot orqali qabul qilinadi", 403
    if not xa_market_tenant(tid): abort(404)
    auth=session.get('market_auth',[])
    if len(auth)!=3 or auth[0]!=tid: return redirect(url_for('xa_market_login',tid=tid))
    c=apk_db(tid)
    try:
        xa_market_init(c); c.commit()
        shop=c.execute('SELECT s.* FROM shops s JOIN xa_market_accounts a ON a.shop_id=s.id WHERE s.id=?',(auth[1],)).fetchone()
        account=c.execute('SELECT pw FROM xa_market_accounts WHERE shop_id=?',(auth[1],)).fetchone()
        if not shop or not account or not hmac.compare_digest(hashlib.sha256(account['pw'].encode()).hexdigest(),auth[2]): session.pop('market_auth',None); return redirect(url_for('xa_market_login',tid=tid))
        if request.method=='POST':
            if not session.get('market_csrf') or not hmac.compare_digest(session['market_csrf'],request.form.get('csrf','')): abort(403)
            if request.form.get('logout'): session.pop('market_auth',None); return redirect(url_for('xa_market_login',tid=tid))
            try: pid=int(request.form['pid']); qty=float(request.form['qty'])
            except (ValueError,KeyError): abort(400)
            with c:
                p=c.execute('SELECT * FROM products WHERE id=?',(pid,)).fetchone()
                if not p or not math.isfinite(qty) or not 0<qty<=min(p['stock'],1000000): return 'Miqdor yoki qoldiq xato',400
                c.execute('INSERT INTO xa_market_requests(shop_id,product_id,qty,price,created) VALUES(?,?,?,?,?)',(shop['id'],pid,qty,p['optom_price'],datetime.now().isoformat(timespec='minutes')))
            return redirect(url_for('xa_market_home',tid=tid))
        return xa_page('''<section><h2>{{shop.name}}</h2><p>Qarzdorlik: {{shop.debt}} so‘m</p><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><button name="logout" value="1">Chiqish</button></form></section><section><h2>Katalog</h2><p>So‘rov admin tasdiqlamaguncha buyurtma emas.</p>{% for p in products %}<form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="pid" value="{{p.id}}">{{p.name}} — {{p.optom_price}} so‘m <input type="number" name="qty" min="0.001" step="any" max="{{p.stock}}" required><button>So‘rov yuborish</button></form>{% endfor %}</section><section><h2>So‘rovlar tarixi</h2>{% for r in rows %}<p>#{{r.id}} {{r.product}} — {{r.qty}} — {{r.status}}</p>{% endfor %}</section><section><h2>Buyurtmalar tarixi</h2>{% for o in orders %}<p>#{{o.id}} {{o.date}} — {{o.total_sum}} so‘m — {{o.status}}</p>{% endfor %}</section>''',shop=shop,csrf=session['market_csrf'],products=c.execute('SELECT id,name,optom_price,stock FROM products WHERE stock>0 ORDER BY name').fetchall(),rows=c.execute('SELECT r.*,p.name AS product FROM xa_market_requests r JOIN products p ON p.id=r.product_id WHERE shop_id=? ORDER BY r.id DESC LIMIT 100',(shop['id'],)).fetchall(),orders=c.execute('SELECT id,date,total_sum,status FROM orders WHERE shop_name=? ORDER BY id DESC LIMIT 100',(shop['name'],)).fetchall())
    finally: c.close()



# XA consolidated delivery and dashboard extension

def xa_delivery_enabled(tid):
    t=xa_tenant(tid)
    return xa_active(t) and {'delivery','orders'}.issubset(xa_modules(t))

def xa_delivery_schema(c):
    c.execute('CREATE TABLE IF NOT EXISTS xa_delivery_accounts (staff_id INTEGER PRIMARY KEY, login TEXT UNIQUE NOT NULL, pw TEXT NOT NULL)')
    c.execute('CREATE TABLE IF NOT EXISTS xa_delivery_assign (order_id INTEGER PRIMARY KEY, staff_id INTEGER NOT NULL, failure TEXT DEFAULT \'\')')
    c.execute('CREATE TABLE IF NOT EXISTS xa_delivery_receipts (order_id INTEGER PRIMARY KEY, staff_id INTEGER NOT NULL, amount REAL NOT NULL)')
    c.execute('CREATE TABLE IF NOT EXISTS xa_delivery_events (staff_id INTEGER NOT NULL, operation_id TEXT NOT NULL, order_id INTEGER NOT NULL, action TEXT NOT NULL, amount REAL NOT NULL, reason TEXT NOT NULL, event_at TEXT NOT NULL, shop_name TEXT NOT NULL, total_sum REAL NOT NULL, PRIMARY KEY(staff_id,operation_id))')
    c.commit()

def xa_delivery_scope(c, uid):
    u=c.execute('SELECT territory FROM users WHERE tg_id=? AND role=?',(uid,'ekspeditor')).fetchone()
    if not u: return []
    return [x.strip() for x in (u[0] or '').split(',') if x.strip()]

def xa_delivery_allowed(c, uid, oid):
    row=c.execute("SELECT d.staff_id,COALESCE(NULLIF(s.territory,''),s.region,'') AS area FROM orders o LEFT JOIN shops s ON s.name=o.shop_name LEFT JOIN xa_delivery_assign d ON d.order_id=o.id WHERE o.id=?",(oid,)).fetchone()
    if not row: return False
    if row['staff_id'] is not None: return row['staff_id']==uid
    areas=xa_delivery_scope(c,uid)
    return '*' in areas or row['area'] in areas

def xa_delivery_signer():
    return URLSafeTimedSerializer(app.secret_key,salt='xa-delivery-v1')

def xa_delivery_auth():
    try:
        tid,uid,digest=xa_delivery_signer().loads(request.headers.get('Authorization','').removeprefix('Bearer '),max_age=86400*30)
        if not xa_delivery_enabled(tid): return None
        c=apk_db(tid)
        try:
            xa_delivery_schema(c)
            u=c.execute("SELECT a.*,u.name FROM xa_delivery_accounts a JOIN users u ON u.tg_id=a.staff_id WHERE a.staff_id=? AND u.role='ekspeditor'",(uid,)).fetchone()
            if u and hmac.compare_digest(digest,hashlib.sha256(u['pw'].encode()).hexdigest()): return tid,uid,u['name']
        finally: c.close()
    except (BadSignature,ValueError,TypeError): pass
    return None

@app.post('/delivery/api/login')
def xa_delivery_login():
    d=request.get_json(silent=True) or {}
    tid=XOJI_TENANT
    if not xa_delivery_enabled(tid): return jsonify(error='Korxona yoki modul faol emas'),403
    c=apk_db(tid)
    try:
        xa_delivery_schema(c)
        u=c.execute("SELECT a.* FROM xa_delivery_accounts a JOIN users u ON u.tg_id=a.staff_id WHERE a.login=? AND u.role='ekspeditor'",(str(d.get('login','')),)).fetchone()
        if not u or not check_password_hash(u['pw'],str(d.get('password',''))): return jsonify(error='Login yoki parol xato'),401
        return jsonify(token=xa_delivery_signer().dumps([tid,u['staff_id'],hashlib.sha256(u['pw'].encode()).hexdigest()]))
    finally: c.close()

@app.get('/delivery/api/data')
def xa_delivery_data():
    a=xa_delivery_auth()
    if not a: return jsonify(error='Qayta kiring'),401
    c=apk_db(a[0])
    try:
        xa_delivery_schema(c)
        rows=c.execute("SELECT o.id,o.shop_name,o.items_text,o.total_sum,o.date,o.status,s.phone,s.region,s.landmark,d.failure FROM orders o LEFT JOIN xa_delivery_assign d ON d.order_id=o.id LEFT JOIN shops s ON s.name=o.shop_name WHERE o.status='Otgruzka' ORDER BY o.id").fetchall()
        history=[dict(r) for r in c.execute('SELECT order_id,action,amount,reason,event_at,shop_name,total_sum FROM xa_delivery_events WHERE staff_id=? ORDER BY event_at DESC LIMIT 1000',(a[1],))]
        return jsonify(name=a[2],orders=[dict(r) for r in rows if xa_delivery_allowed(c,a[1],r['id'])],history=history)
    finally: c.close()

@app.post('/delivery/assign')
def xa_delivery_assign():
    tid=session.get('tenant_id')
    if not tid or not session.get('logged_in') or session.get('role')!='admin' or not xa_delivery_enabled(tid): abort(403)
    if not session.get('xa_delivery_csrf') or not hmac.compare_digest(session['xa_delivery_csrf'],request.form.get('csrf','')): abort(403)
    c=apk_db(tid)
    try:
        xa_delivery_schema(c)
        oid=int(request.form['oid']); uid=int(request.form['uid'])
        with c:
            c.execute('BEGIN IMMEDIATE')
            if not c.execute("SELECT 1 FROM orders WHERE id=? AND status='Otgruzka'",(oid,)).fetchone(): abort(409)
            if not c.execute("SELECT 1 FROM users WHERE tg_id=? AND role='ekspeditor'",(uid,)).fetchone(): abort(400)
            c.execute("INSERT INTO xa_delivery_assign(order_id,staff_id) VALUES(?,?) ON CONFLICT(order_id) DO UPDATE SET staff_id=excluded.staff_id,failure=''",(oid,uid))
    finally: c.close()
    return redirect('/workspace#tab-agents')

@app.post('/delivery/api/done')
def xa_delivery_done():
    a=xa_delivery_auth()
    if not a: return jsonify(error='Qayta kiring'),401
    d=request.get_json(silent=True) or {}
    operation_id=str(d.get('operation_id',''))
    if operation_id and not re.fullmatch(r'[A-Za-z0-9_-]{16,80}',operation_id): return jsonify(error='Operation ID xato'),400
    try:
        oid=int(d['order_id']); amount=float(d.get('amount',0)); action=d.get('action','done'); reason=str(d.get('reason','')).strip()[:300]
        if not 0<=amount<float('inf') or action not in ('done','failed') or (action=='failed' and (not reason or amount)): raise ValueError()
    except (ValueError,TypeError,KeyError): return jsonify(error='Ma’lumot xato'),400
    c=apk_db(a[0])
    try:
        xa_delivery_schema(c)
        c.execute('BEGIN IMMEDIATE')
        if operation_id:
            prev=c.execute('SELECT * FROM xa_delivery_events WHERE staff_id=? AND operation_id=?',(a[1],operation_id)).fetchone()
            if prev:
                if (prev['order_id'],prev['action'],prev['amount'],prev['reason'])!=(oid,action,amount,reason): return jsonify(error='Operation ID takrorlangan'),409
                return jsonify(ok=True,replayed=True)
        r=c.execute('SELECT * FROM orders WHERE id=?',(oid,)).fetchone()
        if not xa_delivery_allowed(c,a[1],oid): return jsonify(error='Buyurtma biriktirilmagan'),403
        if not r: return jsonify(error='Buyurtma biriktirilmagan'),403
        if r['status']=='Yetkazildi' and action=='done':
            prev=c.execute('SELECT amount FROM xa_delivery_receipts WHERE order_id=? AND staff_id=?',(oid,a[1])).fetchone()
            if prev and prev[0]==amount: return jsonify(ok=True)
        if r['status']!='Otgruzka': return jsonify(error='Status mos emas'),409
        if operation_id:
            try:
                if float(d['expected_total'])!=float(r['total_sum']): return jsonify(error='Buyurtma summasi o‘zgargan. Yangilang.'),409
            except (KeyError,ValueError,TypeError): return jsonify(error='Buyurtma summasi kerak'),400
        c.execute('INSERT OR IGNORE INTO xa_delivery_assign(order_id,staff_id) VALUES(?,?)',(oid,a[1]))
        if action=='failed':
            c.execute('UPDATE xa_delivery_assign SET failure=? WHERE order_id=?',(reason,oid))
        else:
            paid=c.execute('SELECT COALESCE(SUM(amount),0) FROM order_payments WHERE order_id=?',(oid,)).fetchone()[0]
            if amount>max(0,r['total_sum']-paid): raise ValueError('Ortiqcha to‘lov')
            v6_change_status(c,oid,'Yetkazildi','APK ekspeditor '+str(a[1]))
            now=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            if amount:
                c.execute('UPDATE shops SET debt=COALESCE(debt,0)-? WHERE name=?',(amount,r['shop_name']))
                c.execute('INSERT INTO order_payments(order_id,shop_name,amount,payment_date,actor,note) VALUES(?,?,?,?,?,?)',(oid,r['shop_name'],amount,now,a[2],'Ekspeditor APK'))
                c.execute('INSERT INTO incomes(source,amount,date) VALUES(?,?,?)',(f'Buyurtma #{oid} — {r["shop_name"]} to‘lovi',amount,now))
            c.execute('INSERT INTO xa_delivery_receipts VALUES(?,?,?)',(oid,a[1],amount))
        c.execute('INSERT INTO xa_delivery_events VALUES(?,?,?,?,?,?,?,?,?)',(a[1],operation_id or uuid.uuid4().hex,oid,action,amount,reason,datetime.now(timezone(timedelta(hours=5))).isoformat(),r['shop_name'],r['total_sum']))
        c.commit()
        return jsonify(ok=True)
    except ValueError as e: return jsonify(error=str(e)),409
    finally: c.close()

@app.post('/delivery/accounts')
def xa_delivery_account():
    tid=session.get('tenant_id')
    if not tid or not session.get('logged_in') or session.get('role')!='admin' or not xa_delivery_enabled(tid): abort(403)
    if not session.get('xa_delivery_csrf') or not hmac.compare_digest(session['xa_delivery_csrf'],request.form.get('csrf','')): abort(403)
    c=apk_db(tid)
    try:
        xa_delivery_schema(c)
        uid=int(request.form['uid'])
        if not c.execute("SELECT 1 FROM users WHERE tg_id=? AND role='ekspeditor'",(uid,)).fetchone(): abort(404)
        with c:
            if request.form.get('action')=='delete': c.execute('DELETE FROM xa_delivery_accounts WHERE staff_id=?',(uid,))
            else:
                login=request.form.get('login','').strip(); pw=request.form.get('password','')
                old=c.execute('SELECT pw FROM xa_delivery_accounts WHERE staff_id=?',(uid,)).fetchone()
                if not 3<=len(login)<=80 or (pw and not 10<=len(pw)<=128) or (not pw and not old): abort(400)
                areas=request.form.getlist('areas')
                valid={r[0] for r in c.execute("SELECT DISTINCT COALESCE(NULLIF(territory,''),region,'') FROM shops")}
                if any(x!='*' and (x not in valid or ',' in x) for x in areas): abort(400)
                c.execute('UPDATE users SET territory=? WHERE tg_id=?',('*' if '*' in areas else ','.join(areas),uid))
                c.execute('INSERT INTO xa_delivery_accounts VALUES(?,?,?) ON CONFLICT(staff_id) DO UPDATE SET login=excluded.login,pw=excluded.pw',(uid,login,generate_password_hash(pw) if pw else old[0]))
    except (ValueError,KeyError,sqlite3.IntegrityError): return 'Hisob ma’lumotlarini tekshiring',400
    finally: c.close()
    return redirect('/workspace#tab-agents')

@app.get('/product/<tid>/<int:pid>')
def xa_product_public(tid,pid):
    t=xa_tenant(tid)
    if not xa_active(t) or 'catalog' not in xa_modules(t): abort(404)
    c=apk_db(tid)
    try:
        p=c.execute('SELECT p.name,ci.description FROM products p JOIN catalog_items ci ON ci.product_id=p.id WHERE p.id=? AND ci.active=1 ORDER BY ci.id LIMIT 1',(pid,)).fetchone()
        if not p: abort(404)
        return xa_page('<section><h2>{{p.name}}</h2><p style="white-space:pre-wrap">{{p.description}}</p><p>{{company}}</p></section>',p=p,company=t['name'])
    finally: c.close()

@app.context_processor
def xa_final_context():
    if request.endpoint!='index' or not session.get('logged_in') or session.get('role')!='admin': return {}
    tid=session.get('tenant_id'); t=xa_tenant(tid) if tid else None
    if not xa_active(t): return {}
    c=apk_db(tid)
    try:
        out={}; mods=xa_modules(t)
        if xa_delivery_enabled(tid):
            xa_delivery_schema(c)
            out['xa_delivery_panel']=dict(areas=[r[0] for r in c.execute("SELECT DISTINCT COALESCE(NULLIF(territory,''),region,'') AS area FROM shops WHERE COALESCE(NULLIF(territory,''),region,'')<>'' ORDER BY area")],orders=c.execute("SELECT o.id,o.shop_name,d.staff_id,d.failure FROM orders o LEFT JOIN xa_delivery_assign d ON d.order_id=o.id WHERE o.status='Otgruzka' ORDER BY o.id").fetchall(),csrf=session.setdefault('xa_delivery_csrf',uuid.uuid4().hex),rows=c.execute("SELECT u.tg_id,u.name,u.territory,a.login FROM users u LEFT JOIN xa_delivery_accounts a ON a.staff_id=u.tg_id WHERE u.role='ekspeditor' ORDER BY u.name").fetchall())
        if 'catalog' in mods:
            out['xa_product_links']=[dict(id=r['id'],name=r['name'],url=url_for('xa_product_public',tid=tid,pid=r['id'],_external=True)) for r in c.execute('SELECT DISTINCT p.id,p.name FROM products p JOIN catalog_items ci ON ci.product_id=p.id WHERE ci.active=1 ORDER BY p.name')]
        if 'reports' in mods:
            day=datetime.now(timezone(timedelta(hours=5))).date().isoformat()
            out['xa_insights']=dict(sales=c.execute("SELECT COALESCE(SUM(total_sum),0) FROM orders WHERE status='Yetkazildi' AND substr(date,1,10)=?",(day,)).fetchone()[0],low=c.execute('SELECT name,stock FROM products WHERE stock<=5 ORDER BY stock LIMIT 10').fetchall(),debts=c.execute('SELECT name,debt FROM shops WHERE debt>0 ORDER BY debt DESC LIMIT 5').fetchall())
        return out
    finally: c.close()


@app.get('/delivery/api/version')
def xa_delivery_version():
    with get_platform_connection() as c:
        import json
        raw = _platform_setting_value(c, 'delivery_release_v1', '{}')
        release = json.loads(raw)
    response = jsonify(release)
    response.headers['Cache-Control'] = 'no-store'
    return response

@app.route('/xa-sales/delivery-versions', methods=['GET','POST'])
def xa_delivery_versions():
    if not session.get('xa_owner'):
        return redirect(url_for('xa_sales_login'))
    import json
    message = ''
    with get_platform_connection() as c:
        release = json.loads(_platform_setting_value(c, 'delivery_release_v1', '{}'))
        if request.method == 'POST':
            xa_pro_check = session.get('xa_delivery_release_csrf','')
            if not xa_pro_check or not hmac.compare_digest(xa_pro_check, request.form.get('csrf','')):
                return 'CSRF', 403
            try:
                version = int(request.form.get('version_code',''))
                name = request.form.get('version_name','').strip()[:80]
                url = request.form.get('url','').strip()
                if version < 4 or version > 2100000000 or version < int(release.get('version_code',0)) or not name or not re.fullmatch(r'https://github\.com/[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+/releases/download/[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+\.apk',url):
                    raise ValueError()
                release = dict(version_code=version, version_name=name, url=url, notes=request.form.get('notes','')[:2000])
                c.execute('INSERT INTO platform_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value',('delivery_release_v1',json.dumps(release)))
                c.commit()
                message = 'Versiya e’lon qilindi.'
            except ValueError:
                message = 'Versiya kodi va GitHub Releases APK manzilini tekshiring.'
    return xa_page('''<a href="/xa-sales">← Boshqaruv</a><h2>Delivery APK versiyalari</h2><p>{{message}}</p><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><label>Version code<input name="version_code" type="number" min="4" required value="{{r.get('version_code',4)}}"></label><label>Versiya nomi<input name="version_name" required value="{{r.get('version_name','4.0')}}"></label><label>GitHub Releases APK URL<input name="url" type="url" required value="{{r.get('url','')}}"></label><label>Yangiliklar<textarea name="notes">{{r.get('notes','')}}</textarea></label><button>E’lon qilish</button></form>''',message=message,r=release,csrf=session.setdefault('xa_delivery_release_csrf',uuid.uuid4().hex))



_xa_root_segments.update({'delivery', 'product'})


# XA Control: tenant-scoped management dashboard and voluntary visit evidence.
def xa_control_schema(c):
    c.execute("CREATE TABLE IF NOT EXISTS xa_control_settings (id INTEGER PRIMARY KEY CHECK(id=1), enabled INTEGER NOT NULL DEFAULT 0)")
    c.execute("INSERT OR IGNORE INTO xa_control_settings VALUES(1,0)")
    c.execute("CREATE TABLE IF NOT EXISTS xa_shop_coords (shop_id INTEGER PRIMARY KEY, lat REAL NOT NULL, lon REAL NOT NULL)")
    c.execute("CREATE TABLE IF NOT EXISTS xa_visit_evidence (agent_id INTEGER, shop_id INTEGER, day TEXT, agent_name TEXT, shop_name TEXT, lat REAL, lon REAL, accuracy REAL, distance REAL, reason TEXT, PRIMARY KEY(agent_id,shop_id,day))")
    c.commit()

def xa_record_gps(c,u,sh,d,day):
    if not c.execute('SELECT enabled FROM xa_control_settings WHERE id=1').fetchone()[0]: return
    try:
        lat,lon,acc=map(float,(d['lat'],d['lon'],d['accuracy']))
        if not (-90<=lat<=90 and -180<=lon<=180 and 0<=acc<=10000): return
    except (KeyError,TypeError,ValueError): return
    ref=c.execute('SELECT lat,lon FROM xa_shop_coords WHERE shop_id=?',(sh['id'],)).fetchone()
    distance=None
    if ref:
        a,b,x,y=map(math.radians,(lat,lon,ref[0],ref[1]))
        h=math.sin((a-x)/2)**2+math.cos(a)*math.cos(x)*math.sin((b-y)/2)**2
        distance=12742000*math.asin(math.sqrt(min(1,max(0,h))))
    c.execute('INSERT OR IGNORE INTO xa_visit_evidence VALUES(?,?,?,?,?,?,?,?,?,?)',(u['tg_id'],sh['id'],day,u['name'],sh['name'],lat,lon,acc,distance,str(d.get('reason',''))[:300]))

@app.get('/apk/api/control-settings')
def xa_control_settings_api():
    auth=apk_auth()
    if not auth: return jsonify(error='Qayta kiring'),401
    c=apk_db(auth[0])
    try:
        xa_control_schema(c)
        return jsonify(enabled=bool(c.execute('SELECT enabled FROM xa_control_settings WHERE id=1').fetchone()[0]))
    finally: c.close()

@app.route('/xa-control',methods=['GET','POST'])
def xa_control():
    tid=session.get('tenant_id'); t=xa_tenant(tid) if tid else None
    if not session.get('logged_in') or session.get('role')!='admin' or not xa_active(t): abort(403)
    mods=xa_modules(t); c=apk_db(tid)
    try:
        xa_control_schema(c)
        csrf=session.setdefault('xa_control_csrf',uuid.uuid4().hex)
        if request.method=='POST':
            if not hmac.compare_digest(csrf,request.form.get('csrf','')) or not {'agents','clients'}.issubset(mods): abort(403)
            if request.form.get('action')=='settings':
                c.execute('UPDATE xa_control_settings SET enabled=? WHERE id=1',(int(request.form.get('enabled')=='1'),))
            elif request.form.get('action')=='coords':
                try:
                    sid=int(request.form['shop']); lat=float(request.form['lat']); lon=float(request.form['lon'])
                    if not (-90<=lat<=90 and -180<=lon<=180) or not c.execute('SELECT 1 FROM shops WHERE id=?',(sid,)).fetchone(): raise ValueError()
                except (ValueError,KeyError): abort(400)
                c.execute('INSERT OR REPLACE INTO xa_shop_coords VALUES(?,?,?)',(sid,lat,lon))
            c.commit(); return redirect('/xa-control')
        today=datetime.now(timezone(timedelta(hours=5))).date()
        try:
            start=datetime.strptime(request.args.get('start',today.replace(day=1).isoformat()),'%Y-%m-%d').date(); end=datetime.strptime(request.args.get('end',today.isoformat()),'%Y-%m-%d').date()
            if not 0<=(end-start).days<=366: raise ValueError()
        except ValueError: abort(400)
        args=(start.isoformat(),end.isoformat()); cards=[]; tables=[]
        def table(title,heads,sql,params=()): tables.append((title,heads,c.execute(sql,params).fetchall()))
        if {'reports','orders'}.issubset(mods):
            r=c.execute("SELECT COALESCE(SUM(total_sum),0),COALESCE(SUM(cost_total),0),COUNT(*),SUM(cost_total IS NULL) FROM orders WHERE status='Yetkazildi' AND substr(date,1,10) BETWEEN ? AND ?",args).fetchone()
            cards.extend([('Yetkazilgan savdo',r[0]),('Tannarx',r[1]),('Yalpi foyda (taxminiy)',r[0]-r[1]),('Yetkazilgan buyurtmalar',r[2]),('Tannarxi yo‘q buyurtmalar',r[3] or 0)])
            table('Agentlar savdosi',['Agent','Buyurtma','Summa'],"SELECT agent_name,COUNT(*),SUM(total_sum) FROM orders WHERE status='Yetkazildi' AND substr(date,1,10) BETWEEN ? AND ? GROUP BY agent_name ORDER BY 3 DESC",args)
        if 'kassa' in mods:
            inc=c.execute('SELECT COALESCE(SUM(amount),0) FROM incomes WHERE substr(date,1,10) BETWEEN ? AND ?',args).fetchone()[0]; exp=c.execute('SELECT COALESCE(SUM(amount),0) FROM expenses WHERE substr(date,1,10) BETWEEN ? AND ?',args).fetchone()[0]
            cards.extend([('Kassa kirimi',inc),('Kassa chiqimi',exp),('Davr pul oqimi',inc-exp)])
            table('Xarajatlar',['Sabab','Summa'],'SELECT reason,SUM(amount) FROM expenses WHERE substr(date,1,10) BETWEEN ? AND ? GROUP BY reason ORDER BY 2 DESC',args)
        if 'clients' in mods:
            cards.append(('Joriy qarzdorlik',c.execute('SELECT COALESCE(SUM(debt),0) FROM shops WHERE debt>0').fetchone()[0]))
            table('Qarzdor do‘konlar',['Do‘kon','Qarz'],'SELECT name,debt FROM shops WHERE debt>0 ORDER BY debt DESC LIMIT 100')
        if 'inventory' in mods:
            table('Kam qoldiq (5 birlik yoki kam)',['Mahsulot','Qoldiq'],'SELECT name,stock FROM products WHERE stock<=5 ORDER BY stock')
            table('Ombor harakatlari',['Mahsulot','Miqdor','Sabab','Sana'],'SELECT product_name,qty_change,reason,date FROM stock_movements WHERE substr(date,1,10) BETWEEN ? AND ? ORDER BY id DESC LIMIT 200',args)
        if {'delivery','orders'}.issubset(mods):
            table('Logistika holati (joriy)',['Status','Soni','Summa'],'SELECT status,COUNT(*),SUM(total_sum) FROM orders GROUP BY status')
        gps={'agents','clients'}.issubset(mods)
        evidence=c.execute('SELECT * FROM xa_visit_evidence WHERE day BETWEEN ? AND ? ORDER BY day DESC LIMIT 500',args).fetchall() if gps else []
        shops=c.execute('SELECT id,name FROM shops ORDER BY name').fetchall() if gps else []
        if gps: table('Qayd etilgan tashriflar',['Agent','Tashriflar'],'SELECT agent_name,COUNT(*) FROM shop_visits WHERE substr(visit_date,1,10) BETWEEN ? AND ? GROUP BY agent_name',args)
        return xa_page(XA_CONTROL_HTML,cards=cards,tables=tables,gps=gps,evidence=evidence,shops=shops,csrf=csrf,enabled=c.execute('SELECT enabled FROM xa_control_settings WHERE id=1').fetchone()[0],start=args[0],end=args[1])
    finally: c.close()

XA_CONTROL_HTML = """<style>.xa-metrics{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:14px}.xa-metric{background:#fff;border:1px solid #dce5ef;border-top:3px solid #b68a43;border-radius:14px;padding:18px}.xa-metric b{display:block;font-size:24px;margin-top:10px}.xa-metric small{color:#53657b}</style><section class="hero"><a style="color:white" href="/workspace">← Bosh panel</a><h1>Xoji Aka · Nazorat markazi</h1><p>GPS, moliya, ombor va logistika</p></section><form><input type="date" name="start" value="{{start}}"><input type="date" name="end" value="{{end}}"><button>Davrni tanlash</button></form><div class="xa-metrics">{% for name,value in cards %}<div class="xa-metric"><small>{{name}}</small><b>{{'{:,.0f}'.format(value)}}</b></div>{% endfor %}</div><p>Moliyaviy ko‘rsatkichlar buxgalteriya hisoboti emas. Savdo buyurtma sanasi bo‘yicha, kassa pul harakati sanasi bo‘yicha.</p>{% if gps %}<section><h2>GPS tashrif nazorati</h2><p>Faqat agent roziligi bilan tashrif paytida koordinata olinadi. Doimiy kuzatuv yo‘q.</p><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="action" value="settings"><select name="enabled"><option value="0" {% if not enabled %}selected{% endif %}>O‘chiq</option><option value="1" {% if enabled %}selected{% endif %}>Yoqilgan</option></select><button>Saqlash</button></form><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="action" value="coords"><select name="shop">{% for sh in shops %}<option value="{{sh.id}}">{{sh.name}}</option>{% endfor %}</select><input name="lat" type="number" step="any" placeholder="Latitude" required><input name="lon" type="number" step="any" placeholder="Longitude" required><button>Do‘kon koordinatasini saqlash</button></form><div class="scroll"><table><tr><th>Sana</th><th>Agent</th><th>Do‘kon</th><th>GPS holati</th><th>Sabab</th><th>Xarita</th></tr>{% for r in evidence %}<tr><td>{{r.day}}</td><td>{{r.agent_name}}</td><td>{{r.shop_name}}</td><td>{% if r.distance is none %}Etalon yo‘q{% elif r.accuracy>100 %}Aniqlik past{% elif r.distance-r.accuracy>200 %}Uzoqda{% else %}Yaqin yoki noaniq{% endif %}</td><td>{{r.reason}}</td><td><a rel="noreferrer" href="https://maps.google.com/?q={{r.lat}},{{r.lon}}">Ochish</a></td></tr>{% endfor %}</table></div></section>{% endif %}{% for title,heads,rows in tables %}<section><h2>{{title}}</h2><div class="scroll"><table><tr>{% for h in heads %}<th>{{h}}</th>{% endfor %}</tr>{% for r in rows %}<tr>{% for v in r %}<td>{{v if v is not none else '—'}}</td>{% endfor %}</tr>{% else %}<tr><td>Ma’lumot yo‘q</td></tr>{% endfor %}</table></div></section>{% endfor %}"""

@app.after_request
def xa_control_link(response):
    if request.endpoint=='index' and session.get('logged_in') and session.get('role')=='admin' and response.mimetype=='text/html' and response.status_code==200:
        html=response.get_data(as_text=True)
        link='<a href="/xa-control" style="display:inline-block;background:#12243b;color:white;padding:12px 20px;border-radius:10px;margin:12px;text-decoration:none;border-bottom:3px solid #e6b968">Xoji Aka · Nazorat markazi</a>'
        html=re.sub(r'(<body\b[^>]*>)',lambda m:m.group(1)+link,html,count=1,flags=re.I)
        response.set_data(html)
    return response

_xa_root_segments.add('xa-control')
_xa_root_segments.add('tg-shop-admin')


def xa_category_schema(c):
    c.execute('CREATE TABLE IF NOT EXISTS xa_agent_category_mode(agent_id INTEGER PRIMARY KEY)')
    c.execute('CREATE TABLE IF NOT EXISTS xa_agent_categories(agent_id INTEGER, category TEXT, PRIMARY KEY(agent_id,category))')

def xa_category_allowed(c,aid,category):
    xa_category_schema(c)
    if not c.execute('SELECT 1 FROM xa_agent_category_mode WHERE agent_id=?',(aid,)).fetchone(): return True
    return bool(c.execute('SELECT 1 FROM xa_agent_categories WHERE agent_id=? AND category=?',(aid,(category or '').strip() or 'Boshqa')).fetchone())

def xa_category_admin():
    return session.get('logged_in') and session.get('role')=='admin' and session.get('tenant_id') and xa_active(xa_tenant(session['tenant_id'])) and 'agents' in xa_modules(xa_tenant(session['tenant_id']))

@app.context_processor
def xa_category_context():
    if request.endpoint!='index' or not xa_category_admin(): return {'xa_category_panel':None}
    c=get_db_connection()
    try:
        xa_category_schema(c); c.commit()
        cats=sorted({(r[0] or '').strip() or 'Boshqa' for r in c.execute('SELECT DISTINCT category FROM products')})
        agents=[]
        for r in c.execute("SELECT tg_id,name FROM users WHERE role='agent' ORDER BY name"):
            a=dict(r); a['all']=not c.execute('SELECT 1 FROM xa_agent_category_mode WHERE agent_id=?',(r['tg_id'],)).fetchone(); a['cats']=[x[0] for x in c.execute('SELECT category FROM xa_agent_categories WHERE agent_id=?',(r['tg_id'],))]; agents.append(a)
        return {'xa_category_panel':dict(agents=agents,cats=cats,csrf=session.setdefault('xa_category_csrf',uuid.uuid4().hex))}
    finally: c.close()

@app.post('/agent-categories')
def xa_category_save():
    if not xa_category_admin() or not session.get('xa_category_csrf') or not hmac.compare_digest(session['xa_category_csrf'],request.form.get('csrf','')): abort(403)
    aid=request.form.get('aid',type=int)
    c=get_db_connection()
    try:
        with c:
            xa_category_schema(c)
            if not c.execute("SELECT 1 FROM users WHERE tg_id=? AND role='agent'",(aid,)).fetchone(): abort(404)
            valid={(r[0] or '').strip() or 'Boshqa' for r in c.execute('SELECT DISTINCT category FROM products')}
            cats=set(request.form.getlist('cats'))
            if not cats.issubset(valid): abort(400)
            c.execute('DELETE FROM xa_agent_categories WHERE agent_id=?',(aid,)); c.execute('DELETE FROM xa_agent_category_mode WHERE agent_id=?',(aid,))
            if request.form.get('all')!='1':
                c.execute('INSERT INTO xa_agent_category_mode VALUES(?)',(aid,)); c.executemany('INSERT INTO xa_agent_categories VALUES(?,?)',[(aid,x) for x in cats])
    finally: c.close()
    return redirect('/workspace#tab-agents')

_xa_root_segments.add('agent-categories')

_xoji_bot_lock=threading.Lock()

@app.post('/telegram-webhook')
def xoji_telegram_webhook():
    try: secret=_xoji_webhook_secret()
    except RuntimeError: return 'Webhook not configured',503
    if not hmac.compare_digest(secret,request.headers.get('X-Telegram-Bot-Api-Secret-Token','')):
        return 'Forbidden',403
    row=_tenant_telegram_row(XOJI_TENANT)
    if not row or not row['enabled']: return 'Disabled',403
    try:
        update=telebot.types.Update.de_json(request.get_data(as_text=True))
        with _xoji_bot_lock:
            real=_tenant_bots.get(XOJI_TENANT)
            if real is None:
                real=telebot.TeleBot(_decrypt_bot_token(row['bot_token_enc']),threaded=False)
                _register_tenant_bot_handlers(real,XOJI_TENANT)
                _tenant_bots[XOJI_TENANT]=real
            real.process_new_updates([update])
        return 'OK'
    except Exception:
        app.logger.exception('Webhook processing failed')
        return 'Failed',500

@app.route('/scheduled-tasks/<key>',methods=['GET','POST'])
def xoji_scheduled_tasks(key):
    secret=os.environ.get('TASK_SECRET','')
    if not secret or len(secret)<32 or not hmac.compare_digest(secret,key): return 'Forbidden',403
    import fcntl
    with open(os.path.join(DATA_DIR,'tasks.lock'),'a') as lock:
        try: fcntl.flock(lock,fcntl.LOCK_EX|fcntl.LOCK_NB)
        except BlockingIOError: return 'Busy',200
        # Persist notification queue before/after sending, then backup changed DBs.
        try:
            row=_tenant_telegram_row(XOJI_TENANT)
            if row and row['enabled']: _v8_process_notifications(XOJI_TENANT)
        except Exception: app.logger.exception('Notification cycle failed')
        ok=create_database_backup()
        return ('OK',200) if ok else ('Backup unavailable',503)

_xa_root_segments.update({'telegram-webhook','scheduled-tasks','delivery','product'})

initialize_xa_sales_storage()
_v8_health['startup']='OK'

if __name__=='__main__':
    app.run(host='0.0.0.0',port=int(os.environ.get('PORT','5000')),debug=False)
