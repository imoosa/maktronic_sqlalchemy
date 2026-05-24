from flask import Flask, render_template, request, redirect, url_for, session, flash, jsonify, send_file
from functools import wraps
import os, uuid, datetime, json, io, hmac, hashlib, time
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
from flask_sqlalchemy import SQLAlchemy
from flask_migrate import Migrate
from sqlalchemy import func, and_, or_, desc, text
import razorpay
import requests
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False
from dotenv import load_dotenv
load_dotenv('_env')

app = Flask(__name__)
app.secret_key = 'maktronics-secret-key-2024'
app.config['UPLOAD_FOLDER'] = os.path.join('static', 'uploads')
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

# SQLAlchemy Configuration
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///maktronics.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['SQLALCHEMY_ENGINE_OPTIONS'] = {
    'pool_size': 10,
    'pool_recycle': 3600,
    'pool_pre_ping': True,
}

db = SQLAlchemy(app)
migrate = Migrate(app, db)

ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif', 'pdf'}

# ─── SQLALCHEMY MODELS ──────────────────────────────────────────────────────────

class User(db.Model):
    __tablename__ = 'users'
    
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(100), unique=True, nullable=False)
    password = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(20), nullable=False)
    name = db.Column(db.String(200), nullable=False)
    permissions = db.Column(db.Text, default='{}')
    created_at = db.Column(db.DateTime, default=datetime.datetime.now)
    
    def get_permissions(self):
        try:
            return json.loads(self.permissions or '{}')
        except:
            return {}

class Job(db.Model):
    __tablename__ = 'jobs'
    
    id = db.Column(db.Integer, primary_key=True)
    job_id = db.Column(db.String(50), unique=True, nullable=False)
    customer_name = db.Column(db.String(200))
    customer_phone = db.Column(db.String(20))
    customer_email = db.Column(db.String(200))
    item_description = db.Column(db.Text)
    item_type = db.Column(db.String(100))
    barcode = db.Column(db.String(100))
    status = db.Column(db.String(50), default='sent_for_inspection')
    assigned_tech_id = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=True)
    received_at = db.Column(db.DateTime, default=datetime.datetime.now)
    updated_at = db.Column(db.DateTime, default=datetime.datetime.now, onupdate=datetime.datetime.now)
    repair_findings = db.Column(db.Text)
    parts_cost = db.Column(db.Float, default=0)
    labour_cost = db.Column(db.Float, default=0)
    total_amount = db.Column(db.Float, default=0)
    invoice_number = db.Column(db.String(100))
    payment_status = db.Column(db.String(50), default='pending')
    payment_received_at = db.Column(db.DateTime)
    tracking_number = db.Column(db.String(100))
    dispatch_date = db.Column(db.String(50))
    expected_delivery = db.Column(db.String(100))
    delivered_at = db.Column(db.DateTime)
    notes = db.Column(db.Text)
    invoice_path = db.Column(db.String(500))
    courier_name = db.Column(db.String(200))
    courier_receipt_path = db.Column(db.String(500))
    estimate_amount = db.Column(db.Float, default=0)
    estimate_notes = db.Column(db.Text)
    estimate_sent_at = db.Column(db.DateTime)
    estimate_approved_at = db.Column(db.DateTime)
    not_repairable_reason = db.Column(db.Text)
    sent_back_to_customer_at = db.Column(db.DateTime)
    inspection_findings = db.Column(db.Text)
    invoice_generate_date = db.Column(db.DateTime)
    invoice_total_amount = db.Column(db.Float, default=0)
    razorpay_order_id = db.Column(db.String(200))
    razorpay_payment_id = db.Column(db.String(200))
    payment_link = db.Column(db.String(500))
    payment_token = db.Column(db.String(100))
    whatsapp_message_id = db.Column(db.String(200))
    payment_method = db.Column(db.String(50), default='razorpay')

    party_id = db.Column(db.Integer, db.ForeignKey('parties.id'), nullable=True)
    product_id = db.Column(db.Integer, db.ForeignKey('products.id'), nullable=True)
    
    def to_dict(self):
        return {c.name: getattr(self, c.name) for c in self.__table__.columns}

class JobPhoto(db.Model):
    __tablename__ = 'job_photos'
    
    id = db.Column(db.Integer, primary_key=True)
    job_id = db.Column(db.String(50), db.ForeignKey('jobs.job_id', ondelete='CASCADE'), nullable=False)
    photo_path = db.Column(db.String(500), nullable=False)
    uploaded_at = db.Column(db.DateTime, default=datetime.datetime.now)

class JobLog(db.Model):
    __tablename__ = 'job_logs'
    
    id = db.Column(db.Integer, primary_key=True)
    job_id = db.Column(db.String(50), db.ForeignKey('jobs.job_id', ondelete='CASCADE'), nullable=False)
    action = db.Column(db.String(255), nullable=False)
    performed_by = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=True)
    details = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.datetime.now)

class Notification(db.Model):
    __tablename__ = 'notifications'
    
    id = db.Column(db.Integer, primary_key=True)
    recipient_id = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    job_id = db.Column(db.String(50), db.ForeignKey('jobs.job_id', ondelete='CASCADE'), nullable=False)
    message = db.Column(db.Text, nullable=False)
    is_read = db.Column(db.Integer, default=0)
    created_at = db.Column(db.DateTime, default=datetime.datetime.now)

class Product(db.Model):
    __tablename__ = 'products'
    
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False, unique=True)
    description = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.datetime.now)

class Party(db.Model):
    __tablename__ = 'parties'
    
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    phone = db.Column(db.String(20))
    email = db.Column(db.String(200))
    address = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.datetime.now)

# ─── RAZORPAY CONFIG ──────────────────────────────────────────────────────────
RAZORPAY_KEY_ID     = 'rzp_test_SmNSnbXRbFyUas'
RAZORPAY_KEY_SECRET = 'mUiDDcYZ72EzW7pUvtCi4asH'

razorpay_client = razorpay.Client(auth=(RAZORPAY_KEY_ID, RAZORPAY_KEY_SECRET))

# ─── WHATSAPP CONFIG (AI SENSY) ──────────────────────────────────────────────
AISENSY_API_KEY = os.environ.get('AISENSY_API_KEY', 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpZCI6IjY5ZmM2NjdjMzYyODIyMGUyN2YzN2JmYyIsIm5hbWUiOiJWZXJvZXhpbXVzIiwiYXBwTmFtZSI6IkFpU2Vuc3kiLCJjbGllbnRJZCI6IjY5ZjlkZmMwMGE4NDk1Mzc4YmY1ZjI5YyIsImFjdGl2ZVBsYW4iOiJGUkVFX0ZPUkVWRVIiLCJpYXQiOjE3NzgxNDg5ODh9.vC-f2uQBFylXeQ0Gq1qUYn_u-qM9UDVqhxMqnO7I-aE')
AISENSY_BASE_URL = 'https://backend.aisensy.com/campaign/t1/api/v2'

# ─── ACCOUNTS DEPARTMENT WHATSAPP NUMBER ─────────────────────────────────────
ACCOUNTS_WHATSAPP_NUMBER = os.environ.get('ACCOUNTS_WHATSAPP_NUMBER', '918551872118')

# ─── EXTRA NOTIFICATION NUMBERS ──────────────────────────────────────────────
EXTRA_NOTIFY_NUMBER_1 = os.environ.get('EXTRA_NOTIFY_NUMBER_1', '918551872118')
EXTRA_NOTIFY_NUMBER_2 = os.environ.get('EXTRA_NOTIFY_NUMBER_2', '919730667697')

# ─── PUBLIC BASE URL ──────────────────────────────────────────────────────────
PUBLIC_BASE_URL = os.environ.get('PUBLIC_BASE_URL', 'https://maktronic-repair-3.onrender.com').rstrip('/')

# ─── COMPATIBILITY WRAPPER FOR OLD get_db() ───────────────────────────────────
class SQLiteCompatRow(dict):
    """Mimics sqlite3.Row behavior for backward compatibility"""
    def __getitem__(self, key):
        return super().__getitem__(key)
    def __getattr__(self, key):
        return self.get(key)

class SQLAlchemyCompat:
    """Compatibility wrapper that mimics sqlite3 connection for existing code"""
    
    def execute(self, sql, params=None):
        if params is None:
            params = []
        
        # Convert ? placeholders to SQLAlchemy format
        final_sql = sql
        for i, p in enumerate(params):
            final_sql = final_sql.replace('?', f':p{i}', 1)
        
        named_params = {f'p{i}': p for i, p in enumerate(params)}
        
        try:
            result = db.session.execute(text(final_sql), named_params)
            
            if sql.strip().upper().startswith('SELECT'):
                rows = result.fetchall()
                if rows:
                    return [SQLiteCompatRow(dict(row._mapping)) for row in rows]
                return []
            else:
                db.session.commit()
                return result
        except Exception as e:
            db.session.rollback()
            raise e
    
    def commit(self):
        db.session.commit()
    
    def close(self):
        pass

def get_db():
    """Returns compatibility wrapper for existing code"""
    return SQLAlchemyCompat()

def build_public_url(path):
    """Return a publicly accessible URL. path must start with '/'."""
    if not PUBLIC_BASE_URL:
        print(f'[URL] WARNING: PUBLIC_BASE_URL not set — skipping media for: {path}')
        return None
    return f'{PUBLIC_BASE_URL}{path}'

# Template IDs from approved templates
TEMPLATE_IDS = {
    'job_created': 'Job_creations',
    'not_repairable': 'not_repairable',
    'estimate_sent': 'estimate_sents',
    'estimate_approved_confirmation': 'estimate_approved',
    'estimate_rejected_confirmation': 'estimate_rejection',
    'repair_completed_invoice': 'dev_invoice_sent',
    'repair_completed_invoice_not_razorpay': 'dev_invoice_sent_other',
    'payment_received': 'payment_received',
    'product_dispatched': 'product_dispatch',
    'accounts_department': 'accounts_department',
    'job_closed': 'job_closed',
    'sent_for_approval': 'sent_for_approval',
    'bulk_job_deleted_alert': 'bulk_job_deleted_alert',
}

# Helper function to format phone number
def format_phone_number(phone):
    if not phone:
        return None
    phone = str(phone).strip()
    phone = ''.join(filter(str.isdigit, phone))
    if phone.startswith('0'):
        phone = phone[1:]
    if not phone.startswith('91') and len(phone) == 10:
        phone = '91' + phone
    return phone

def send_whatsapp_template(to_number, template_name, variables, media_url=None):
    if not AISENSY_API_KEY:
        return {'success': False, 'error': 'API key not configured'}

    to_number = format_phone_number(to_number)
    if not to_number:
        return {'success': False, 'error': 'Invalid phone number'}

    url = "https://backend.aisensy.com/campaign/t1/api/v2"

    payload = {
        "apiKey": AISENSY_API_KEY,
        "campaignName": TEMPLATE_IDS.get(template_name, template_name),
        "destination": to_number,
        "userName": variables[0] if variables else "Customer",
        "source": "api",
        "templateParams": variables,
        "tags": [],
        "attributes": {}
    }

    if media_url:
        _url_path = media_url.split('?')[0].split('/')[-1]
        _ext = _url_path.rsplit('.', 1)[-1].lower() if '.' in _url_path else 'pdf'
        if _ext not in ('pdf', 'jpg', 'jpeg', 'png'):
            _ext = 'pdf'
        payload["media"] = {
            "url": media_url,
            "filename": f"invoice_{datetime.datetime.now().strftime('%Y%m%d')}.{_ext}"
        }

    headers = {'Content-Type': 'application/json'}

    try:
        print(f"[WhatsApp] Sending to URL: {url}")
        print(f"[WhatsApp] Payload: {payload}")
        response = requests.post(url, json=payload, headers=headers, timeout=30)
        response.raise_for_status()
        print(f"[WhatsApp] Success: {response.json()}")
        return {'success': True, 'response': response.json()}
    except requests.exceptions.HTTPError as e:
        err_body = e.response.text if e.response else str(e)
        print(f"[WhatsApp Error] Failed to send {template_name}: {e} | Response: {err_body}")
        return {'success': False, 'error': str(e), 'details': err_body}
    except Exception as e:
        print(f"[WhatsApp Error] Failed to send {template_name}: {str(e)}")
        return {'success': False, 'error': str(e)}

def send_accounts_department_notification(job, total_amount, parts_cost, labour_cost, tech_name='Technician'):
    if not ACCOUNTS_WHATSAPP_NUMBER:
        print('[WhatsApp] ACCOUNTS_WHATSAPP_NUMBER not set — skipping accounts notification')
        return {'success': False, 'error': 'ACCOUNTS_WHATSAPP_NUMBER not configured'}

    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A'),
        job.get('item_type', 'Device'),
        f"\u20b9{total_amount:.2f}",
        f"\u20b9{parts_cost:.2f}",
        f"\u20b9{labour_cost:.2f}",
        tech_name,
    ]

    url = "https://backend.aisensy.com/campaign/t1/api/v2"
    payload = {
        "apiKey": AISENSY_API_KEY,
        "campaignName": TEMPLATE_IDS['accounts_department'],
        "destination": ACCOUNTS_WHATSAPP_NUMBER,
        "userName": variables[0],
        "source": "api",
        "templateParams": variables,
        "tags": [],
        "attributes": {}
    }
    headers = {'Content-Type': 'application/json'}
    try:
        print(f"[WhatsApp Accounts] Sending invoice request for job {job.get('job_id')} to {ACCOUNTS_WHATSAPP_NUMBER}")
        response = requests.post(url, json=payload, headers=headers, timeout=30)
        response.raise_for_status()
        return {'success': True, 'response': response.json()}
    except Exception as e:
        print(f"[WhatsApp Accounts Error] {str(e)}")
        return {'success': False, 'error': str(e)}

def send_job_created_notification(job):
    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A'),
        job.get('item_type', 'Device'),
        job.get('item_description', 'Issue description') or 'General Service'
    ]
    result = send_whatsapp_template(job.get('customer_phone'), TEMPLATE_IDS['job_created'], variables)
    _send_to_extra_numbers(TEMPLATE_IDS['job_created'], variables)
    return result

def _send_to_extra_numbers(campaign_name, variables):
    for number in [EXTRA_NOTIFY_NUMBER_1, EXTRA_NOTIFY_NUMBER_2]:
        if not number or 'XXXXXXXXXX' in number:
            continue
        url = "https://backend.aisensy.com/campaign/t1/api/v2"
        payload = {
            "apiKey": AISENSY_API_KEY,
            "campaignName": campaign_name,
            "destination": format_phone_number(number),
            "userName": variables[0] if variables else "Customer",
            "source": "api",
            "templateParams": variables,
            "tags": [],
            "attributes": {}
        }
        headers = {'Content-Type': 'application/json'}
        try:
            resp = requests.post(url, json=payload, headers=headers, timeout=30)
            resp.raise_for_status()
            print(f"[WhatsApp Extra] Sent to {number}: {resp.json()}")
        except Exception as e:
            print(f"[WhatsApp Extra] Failed to send to {number}: {e}")

def _send_repair_started_extra_notification(job):
    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A'),
        job.get('item_type', 'Device'),
    ]
    _send_to_extra_numbers(TEMPLATE_IDS['sent_for_approval'], variables)

def _send_job_closed_extra_notification(job):
    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A'),
        job.get('item_type', 'Device'),
    ]
    _send_to_extra_numbers(TEMPLATE_IDS['job_closed'], variables)

def _send_job_deleted_extra_notification(job, deleted_by='Admin'):
    if not job:
        return
    job_id = job.get('job_id', 'N/A')
    customer = job.get('customer_name', 'Unknown')
    item = job.get('item_type', 'Device')
    phone = job.get('customer_phone', '—')
    now_str = datetime.datetime.now().strftime('%d/%m/%Y %H:%M')

    for number in [EXTRA_NOTIFY_NUMBER_1, EXTRA_NOTIFY_NUMBER_2]:
        if not number or 'XXXXXXXXXX' in number:
            continue
        url = "https://backend.aisensy.com/campaign/t1/api/v2"
        payload = {
            "apiKey": AISENSY_API_KEY,
            "campaignName": "job_deleted_alert",
            "destination": format_phone_number(number),
            "userName": customer,
            "source": "api",
            "templateParams": [
                customer, job_id, item, phone, deleted_by, now_str,
            ],
            "tags": [],
            "attributes": {}
        }
        headers = {'Content-Type': 'application/json'}
        try:
            resp = requests.post(url, json=payload, headers=headers, timeout=30)
            resp.raise_for_status()
            print(f"[WhatsApp Delete Alert] Sent to {number}: {resp.json()}")
        except Exception as e:
            print(f"[WhatsApp Delete Alert] Failed to send to {number}: {e}")

def _send_bulk_deleted_extra_notification(jobs_data):
    for job in jobs_data:
        customer = job.get('customer_name', 'Unknown')
        phone = job.get('customer_phone', '—')
        job_id = job.get('job_id', 'N/A')

        variables = [customer, phone, job_id]

        for number in [EXTRA_NOTIFY_NUMBER_1, EXTRA_NOTIFY_NUMBER_2]:
            if not number or 'XXXXXXXXXX' in number:
                continue
            payload = {
                "apiKey": AISENSY_API_KEY,
                "campaignName": TEMPLATE_IDS['bulk_job_deleted_alert'],
                "destination": format_phone_number(number),
                "userName": customer,
                "source": "api",
                "templateParams": variables,
                "tags": [],
                "attributes": {}
            }
            headers = {'Content-Type': 'application/json'}
            try:
                resp = requests.post(
                    "https://backend.aisensy.com/campaign/t1/api/v2",
                    json=payload, headers=headers, timeout=30
                )
                resp.raise_for_status()
                print(f"[WhatsApp Bulk Delete] Sent for job {job_id} to {number}: {resp.json()}")
            except Exception as e:
                print(f"[WhatsApp Bulk Delete] Failed for job {job_id} to {number}: {e}")

def send_job_closed_notification(job):
    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A'),
        job.get('item_type', 'Device'),
    ]
    result = send_whatsapp_template(job.get('customer_phone'), TEMPLATE_IDS['job_closed'], variables)
    print(f"[WhatsApp Job Closed] Customer result: {result}")
    _send_to_extra_numbers(TEMPLATE_IDS['job_closed'], variables)
    return result

def send_not_repairable_notification(job, reason):
    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A'),
        job.get('item_type', 'Device'),
        reason
    ]
    return send_whatsapp_template(job.get('customer_phone'), TEMPLATE_IDS['not_repairable'], variables)

def send_estimate_notification(job, estimate_amount, parts_cost, labour_cost):
    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A'),
        job.get('item_type', 'Device'),
        f"{estimate_amount:.2f}",
        f"{parts_cost:.2f}",
        f"{labour_cost:.2f}"
    ]
    return send_whatsapp_template(job.get('customer_phone'), TEMPLATE_IDS['estimate_sent'], variables)

def send_estimate_approved_confirmation(job):
    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A')
    ]
    return send_whatsapp_template(job.get('customer_phone'), TEMPLATE_IDS['estimate_approved_confirmation'], variables)

def send_estimate_rejected_confirmation(job):
    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A')
    ]
    return send_whatsapp_template(job.get('customer_phone'), TEMPLATE_IDS['estimate_rejected_confirmation'], variables)

def send_invoice_ready_notification(job, total_amount, parts_cost, labour_cost, invoice_url=None):
    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A'),
        job.get('item_type', 'Device'),
        f"\u20b9{total_amount:.2f}",
        f"\u20b9{parts_cost:.2f}",
        f"\u20b9{labour_cost:.2f}",
        job.get('job_id', 'N/A'),
        job.get('payment_token', ''),
    ]
    return send_whatsapp_template(job.get('customer_phone'), TEMPLATE_IDS['repair_completed_invoice'], variables, media_url=invoice_url)

def send_invoice_ready_notification_non_razorpay(job, total_amount, parts_cost, labour_cost, payment_method_label, invoice_url=None):
    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A'),
        job.get('item_type', 'Device'),
        f"\u20b9{total_amount:.2f}",
        f"\u20b9{parts_cost:.2f}",
        f"\u20b9{labour_cost:.2f}",
        payment_method_label,
    ]
    return send_whatsapp_template(
        job.get('customer_phone'),
        TEMPLATE_IDS['repair_completed_invoice_not_razorpay'],
        variables,
        media_url=invoice_url
    )

def send_payment_received_confirmation(job, amount, transaction_id):
    variables = [
        job.get('customer_name', 'Customer'),
        f"{amount:.2f}",
        job.get('job_id', 'N/A'),
        transaction_id,
        datetime.datetime.now().strftime('%d/%m/%Y')
    ]
    return send_whatsapp_template(
        job.get('customer_phone'),
        TEMPLATE_IDS['payment_received'],
        variables
    )

def send_dispatched_notification(job, courier_name, tracking_number, expected_delivery, media_url=None):
    variables = [
        job.get('customer_name', 'Customer'),
        job.get('job_id', 'N/A'),
        job.get('item_type', 'Device'),
        courier_name or 'Our Courier Partner',
        tracking_number or 'N/A',
        expected_delivery or '3-5 business days'
    ]
    return send_whatsapp_template(
        job.get('customer_phone'),
        TEMPLATE_IDS['product_dispatched'],
        variables,
        media_url=media_url
    )

def send_payment_link_via_whatsapp(job, payment_link, amount):
    if not payment_link:
        print(f"[WhatsApp] pay_link is None for {job.get('job_id')} — set PUBLIC_BASE_URL env var")
        return {'success': False, 'error': 'payment_link is None (PUBLIC_BASE_URL not set?)'}
    print(f"[WhatsApp] Payment link for {job.get('job_id')}: {payment_link} (embedded in invoice template)")
    return {'success': True, 'note': 'payment link already sent via invoice template'}

# ─── STATUS FLOW ──────────────────────────────────────────────────────────────
STATUS_FLOW = {
    'sent_for_inspection': {'label': 'Sent for Inspection', 'icon': '🔍', 'color': '#FFB74D'},
    'not_repairable':      {'label': 'Not Repairable',      'icon': '❌', 'color': '#EF5350'},
    'estimate_sent':       {'label': 'Estimate Sent',       'icon': '📄', 'color': '#FFD54F'},
    'estimate_approved':   {'label': 'Estimate Approved',   'icon': '👍', 'color': '#4DB6AC'},
    'estimate_rejected':   {'label': 'Estimate Rejected',   'icon': '🚫', 'color': '#EF5350'},
    'sent_for_repair':     {'label': 'Sent for Repair',     'icon': '🔧', 'color': '#F06292'},
    'repair_done':         {'label': 'Repair Done',         'icon': '✅', 'color': '#4DB6AC'},
    'invoice_uploaded':    {'label': 'Invoice Uploaded',    'icon': '📎', 'color': '#AED581'},
    'payment_received':    {'label': 'Payment Received',    'icon': '💰', 'color': '#66BB6A'},
    'dispatched':          {'label': 'Dispatched',          'icon': '🚚', 'color': '#4DD0E1'},
    'closed':              {'label': 'Closed',              'icon': '🔒', 'color': '#90A4AE'},
}

STATUS_ORDER = [
    'sent_for_inspection', 'estimate_sent', 'estimate_approved',
    'sent_for_repair', 'repair_done', 'invoice_uploaded',
    'payment_received', 'dispatched', 'closed',
]

# ─── INITIALIZATION ──────────────────────────────────────────────────────────
def init_db():
    """Initialize database - create tables and seed default data"""
    with app.app_context():
        
        db.create_all()
        
        # Seed default users
        if not User.query.filter_by(username='admin').first():
            admin = User(
                username='admin',
                password=generate_password_hash('admin123'),
                role='admin',
                name='Admin User',
                permissions='{}'
            )
            db.session.add(admin)
            
            tech1 = User(
                username='tech1',
                password=generate_password_hash('tech123'),
                role='technician',
                name='Ravi Kumar',
                permissions='{}'
            )
            db.session.add(tech1)
            
            tech2 = User(
                username='tech2',
                password=generate_password_hash('tech456'),
                role='technician',
                name='Suresh Patil',
                permissions='{}'
            )
            db.session.add(tech2)
            
            db.session.commit()
            print("✅ Default users created")
        
        # Seed default products and parties if needed (optional)
        if Product.query.count() == 0:
            # Add some default products
            default_products = [
                Product(name='Smartphone', description='Mobile phone repair'),
                Product(name='Laptop', description='Laptop/Notebook repair'),
                Product(name='Tablet', description='Tablet device repair'),
                Product(name='Desktop', description='Desktop computer repair'),
            ]
            for product in default_products:
                db.session.add(product)
            db.session.commit()
            print("✅ Default products created")
        
        print("✅ Database initialized successfully")

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def generate_job_id():
    now = datetime.datetime.now()
    return f"MAK-{now.strftime('%Y%m%d')}-{str(uuid.uuid4())[:6].upper()}"

def log_action(db_session, job_id, action, user_id, details=''):
    """Log an action to job_logs table"""
    log = JobLog(
        job_id=job_id,
        action=action,
        performed_by=user_id,
        details=details
    )
    db_session.add(log)

def send_notification(db_session, recipient_id, job_id, message):
    """Send a notification to a user"""
    notif = Notification(
        recipient_id=recipient_id,
        job_id=job_id,
        message=message
    )
    db_session.add(notif)

def notify_all_admins(db_session, job_id, message):
    """Send notification to all admin and manager users"""
    admins = User.query.filter(User.role.in_(['admin', 'manager'])).all()
    for admin in admins:
        send_notification(db_session, admin.id, job_id, message)

def get_assigned_tech_id(job_id):
    """Get assigned technician ID for a job"""
    job = Job.query.filter_by(job_id=job_id).first()
    return job.assigned_tech_id if job else None

# ─── ADD THESE HELPER FUNCTIONS ──────────────────────────────────────────────

def create_party_if_not_exists(name, phone, email, address):
    """Create a new party if it doesn't exist. Returns party_id."""
    if not name:
        return None
    # Check if party already exists
    existing = Party.query.filter(func.lower(Party.name) == func.lower(name)).first()
    if existing:
        return existing.id
    
    # Create new party
    party = Party(
        name=name,
        phone=phone,
        email=email,
        address=address
    )
    db.session.add(party)
    db.session.commit()
    return party.id

def create_product_if_not_exists(name, description):
    """Create a new product if it doesn't exist. Returns product_id."""
    if not name:
        return None
    # Check if product already exists
    existing = Product.query.filter(func.lower(Product.name) == func.lower(name)).first()
    if existing:
        return existing.id
    
    # Create new product
    product = Product(
        name=name,
        description=description
    )
    db.session.add(product)
    db.session.commit()
    return product.id

def init_product_tables():
    """Initialize product tables if they don't exist"""
    with app.app_context():
        db.create_all()

# ─── AUTH DECORATORS ─────────────────────────────────────────────────────────
def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user_id' not in session:
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated

def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user_id' not in session:
            return redirect(url_for('login'))
        if session.get('role') not in ('admin', 'manager'):
            flash('Admin access required.', 'error')
            return redirect(url_for('tech_dashboard'))
        return f(*args, **kwargs)
    return decorated

def manager_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user_id' not in session:
            return redirect(url_for('login'))
        if session.get('role') not in ('admin', 'manager'):
            flash('Manager access required.', 'error')
            return redirect(url_for('tech_dashboard'))
        return f(*args, **kwargs)
    return decorated

def has_permission(perm):
    """Check if current session user has a specific permission."""
    if session.get('role') == 'admin':
        return True
    perms = session.get('permissions', {})
    return bool(perms.get(perm, False))

# ─── QR CODE ─────────────────────────────────────────────────────────────────
import qrcode
from io import BytesIO
import base64

@app.route('/api/job/<job_id>/qrcode')
@login_required
def get_job_qrcode(job_id):
    db = get_db()
    job = Job.query.filter_by(job_id=job_id).first()
    if not job:
        return jsonify({'error': 'Job not found'}), 404
    
    role = session.get('role')
    if role == 'admin':
        detail_url = url_for('admin_job_detail', job_id=job_id, _external=True)
    elif role == 'manager':
        detail_url = url_for('manager_job_detail', job_id=job_id, _external=True)
    else:
        detail_url = url_for('tech_job_detail', job_id=job_id, _external=True)
    
    qr = qrcode.QRCode(version=1, error_correction=qrcode.constants.ERROR_CORRECT_L, box_size=10, border=4)
    qr.add_data(detail_url)
    qr.make(fit=True)
    
    img = qr.make_image(fill_color="black", back_color="white")
    buffered = BytesIO()
    img.save(buffered, format="PNG")
    img_str = base64.b64encode(buffered.getvalue()).decode()
    
    return jsonify({'qr_code': f'data:image/png;base64,{img_str}', 'job_url': detail_url})


@app.template_filter('format_date')
def format_date(date, format='%Y-%m-%d %H:%M'):
    """Format a date object or return '—' if None"""
    if not date:
        return '—'
    if isinstance(date, datetime.datetime):
        return date.strftime(format)
    if isinstance(date, str):
        return date[:16] if format == '%Y-%m-%d %H:%M' else date[:10]
    return '—'

@app.template_filter('format_date_short')
def format_date_short(date):
    """Format date as YYYY-MM-DD"""
    if not date:
        return '—'
    if isinstance(date, datetime.datetime):
        return date.strftime('%Y-%m-%d')
    if isinstance(date, str):
        return date[:10]
    return '—'

# ─── WHATSAPP WEBHOOK ───────────────────────────────────────────────────────
@app.route('/whatsapp/webhook', methods=['POST'])
def whatsapp_webhook():
    data = request.json
    
    if not data:
        return jsonify({'status': 'error', 'message': 'No data received'}), 400
    
    from_number = data.get('from', '')
    message_body = data.get('message', '').lower().strip()
    job_id = data.get('context', {}).get('job_id')
    
    if not job_id:
        phone_raw = from_number[-10:] if len(from_number) >= 10 else from_number
        job = Job.query.filter(Job.customer_phone.like(f'%{phone_raw}%')).first()
        if job and job.status == 'estimate_sent':
            job_id = job.job_id
    
    if job_id and message_body in ['yes', 'y', 'no', 'n']:
        is_approved = message_body in ['yes', 'y']
        job = Job.query.filter_by(job_id=job_id).first()
        
        if is_approved:
            job.status = 'estimate_approved'
            job.estimate_approved_at = datetime.datetime.now()
            job.updated_at = datetime.datetime.now()
            db.session.commit()
            log_action(db.session, job_id, 'Customer Approved Estimate via WhatsApp', None, 'Customer replied YES')
            
            # Move to sent_for_repair automatically
            job.status = 'sent_for_repair'
            job.updated_at = datetime.datetime.now()
            db.session.commit()
            log_action(db.session, job_id, 'Status → sent_for_repair after customer approval', None)
            
            send_estimate_approved_confirmation(job.to_dict())
            _send_repair_started_extra_notification(job.to_dict())
            
            tech_id = get_assigned_tech_id(job_id)
            if tech_id:
                send_notification(db.session, tech_id, job_id, f"✅ Customer APPROVED estimate for job {job_id}. Please proceed with repair.")
            notify_all_admins(db.session, job_id, f"✅ Customer APPROVED estimate for job {job_id}")
            
        else:
            job.status = 'estimate_rejected'
            job.updated_at = datetime.datetime.now()
            db.session.commit()
            log_action(db.session, job_id, 'Customer Rejected Estimate via WhatsApp', None, 'Customer replied NO')
            
            send_estimate_rejected_confirmation(job.to_dict())
            notify_all_admins(db.session, job_id, f"❌ Customer REJECTED estimate for job {job_id}. Please arrange return.")
        
        return jsonify({'status': 'success', 'message': f'Processed {message_body} for job {job_id}'}), 200
    
    return jsonify({'status': 'ignored'}), 200

# ─── ROUTES ─────────────────────────────────────────────────────────────────
@app.route('/')
def index():
    if 'user_id' in session:
        if session['role'] == 'admin':
            return redirect(url_for('admin_dashboard'))
        elif session['role'] == 'manager':
            return redirect(url_for('manager_dashboard'))
        return redirect(url_for('tech_dashboard'))
    return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        user = User.query.filter_by(username=username).first()
        if user and check_password_hash(user.password, password):
            session['user_id'] = user.id
            session['username'] = user.username
            session['role'] = user.role
            session['name'] = user.name
            try:
                session['permissions'] = json.loads(user.permissions or '{}')
            except Exception:
                session['permissions'] = {}
            if user.role == 'admin':
                return redirect(url_for('admin_dashboard'))
            elif user.role == 'manager':
                return redirect(url_for('manager_dashboard'))
            return redirect(url_for('tech_dashboard'))
        flash('Invalid credentials', 'error')
    return render_template('shared/login.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

# ─── NOTIFICATIONS ──────────────────────────────────────────────────────────
@app.route('/notifications')
@login_required
def notifications():
    user_id = session['user_id']
    notifs = Notification.query.filter_by(recipient_id=user_id).order_by(desc(Notification.created_at)).limit(50).all()
    Notification.query.filter_by(recipient_id=user_id, is_read=0).update({'is_read': 1})
    db.session.commit()
    return render_template('shared/notifications.html', notifications=notifs)

@app.route('/notifications/mark_read_all', methods=['POST'])
@login_required
def mark_all_notifications_read():
    Notification.query.filter_by(recipient_id=session['user_id'], is_read=0).update({'is_read': 1})
    db.session.commit()
    return jsonify({'ok': True})

@app.route('/notifications/mark_read', methods=['POST'])
@login_required
def mark_notification_read():
    notif_id = request.form.get('notif_id')
    Notification.query.filter_by(id=notif_id, recipient_id=session['user_id']).update({'is_read': 1})
    db.session.commit()
    return jsonify({'ok': True})

@app.route('/api/notifications/unread_count')
@login_required
def api_unread_count():
    count = Notification.query.filter_by(recipient_id=session['user_id'], is_read=0).count()
    return jsonify({'count': count})

@app.route('/api/notifications/poll')
@login_required
def api_notifications_poll():
    user_id = session['user_id']
    notifs = Notification.query.filter_by(recipient_id=user_id).order_by(desc(Notification.created_at)).limit(50).all()
    unread = Notification.query.filter_by(recipient_id=user_id, is_read=0).count()
    return jsonify({
        'unread_count': unread,
        'notifications': [
            {
                'id': n.id,
                'job_id': n.job_id,
                'message': n.message,
                'is_read': bool(n.is_read),
                'created_at': n.created_at.strftime('%Y-%m-%d %H:%M:%S') if n.created_at else None,
            }
            for n in notifs
        ]
    })

@app.route('/api/job/<job_id>/status')
@login_required
def api_job_status(job_id):
    job = Job.query.filter_by(job_id=job_id).first()
    if not job:
        return jsonify({'error': 'Job not found'}), 404
    
    if session.get('role') not in ('admin', 'manager'):
        if job.assigned_tech_id != session['user_id']:
            return jsonify({'error': 'Access denied'}), 403
    
    tech = User.query.get(job.assigned_tech_id)
    tech_name = tech.name if tech else None
    
    logs = JobLog.query.filter_by(job_id=job_id).order_by(desc(JobLog.created_at)).limit(20).all()
    
    return jsonify({
        'status': job.status,
        'updated_at': job.updated_at.strftime('%Y-%m-%d %H:%M:%S') if job.updated_at else None,
        'tech_name': tech_name,
        'payment_status': job.payment_status,
        'parts_cost': job.parts_cost,
        'labour_cost': job.labour_cost,
        'total_amount': job.total_amount,
        'invoice_number': job.invoice_number,
        'payment_link': job.payment_link,
        'tracking_number': job.tracking_number,
        'courier_name': job.courier_name,
        'dispatch_date': job.dispatch_date,
        'expected_delivery': job.expected_delivery,
        'repair_findings': job.repair_findings,
        'inspection_findings': job.inspection_findings,
        'estimate_amount': job.estimate_amount,
        'estimate_notes': job.estimate_notes,
        'not_repairable_reason': job.not_repairable_reason,
        'logs': [l.to_dict() for l in logs],
    })

@app.context_processor
def inject_globals():
    def _has_perm(perm):
        if not session.get('user_id'):
            return False
        if session.get('role') == 'admin':
            return True
        user = User.query.get(session['user_id'])
        if not user:
            return False
        try:
            return json.loads(user.permissions or '{}').get(perm, False)
        except Exception:
            return False

    def _unread_count():
        if not session.get('user_id'):
            return 0
        return Notification.query.filter_by(recipient_id=session['user_id'], is_read=0).count()

    return dict(has_perm=_has_perm, unread_notif_count=_unread_count)

# ─── ADMIN ROUTES ───────────────────────────────────────────────────────────
@app.route('/admin')
@admin_required
def admin_dashboard():
    search = request.args.get('search', '').strip()

    stats = {
        'total': Job.query.count(),
        'sent_for_repair': Job.query.filter_by(status='sent_for_repair').count(),
        'payment_pending': Job.query.filter(Job.payment_status == 'pending', Job.status == 'invoice_uploaded').count(),
        'dispatched': Job.query.filter_by(status='dispatched').count(),
        'closed': Job.query.filter_by(status='closed').count(),
    }

    total_revenue = db.session.query(func.coalesce(func.sum(Job.total_amount), 0)).scalar()
    total_parts = db.session.query(func.coalesce(func.sum(Job.parts_cost), 0)).scalar()
    total_labour = db.session.query(func.coalesce(func.sum(Job.labour_cost), 0)).scalar()
    paid_revenue = db.session.query(func.coalesce(func.sum(Job.total_amount), 0)).filter(Job.payment_status == 'paid').scalar()

    status_rows = db.session.query(Job.status, func.count(Job.status).label('cnt')).group_by(Job.status).all()
    status_counts = {r[0]: r[1] for r in status_rows}

    tech_rows = db.session.query(
        func.coalesce(User.name, 'Unassigned').label('name'),
        func.coalesce(func.sum(Job.total_amount), 0).label('revenue'),
        func.coalesce(func.sum(Job.parts_cost), 0).label('parts'),
        func.coalesce(func.sum(Job.labour_cost), 0).label('labour')
    ).outerjoin(User, Job.assigned_tech_id == User.id).group_by(Job.assigned_tech_id).order_by(desc('revenue')).all()
    tech_revenue = [{'name': r[0], 'revenue': r[1], 'parts': r[2], 'labour': r[3]} for r in tech_rows]

    six_months_ago = datetime.datetime.now() - datetime.timedelta(days=180)
    monthly_rows = db.session.query(
        func.strftime('%Y-%m', Job.received_at).label('month'),
        func.count(Job.id).label('jobs'),
        func.coalesce(func.sum(Job.total_amount), 0).label('revenue')
    ).filter(Job.received_at >= six_months_ago).group_by('month').order_by('month').all()
    monthly = [{'month': r[0], 'jobs': r[1], 'revenue': r[2]} for r in monthly_rows]

    item_rows = db.session.query(
        Job.item_type, func.count(Job.item_type).label('count')
    ).filter(Job.item_type.isnot(None), Job.item_type != '').group_by(Job.item_type).order_by(desc('count')).all()
    item_types = [{'item_type': r[0], 'count': r[1]} for r in item_rows]

    analytics = {
        'total_revenue': total_revenue,
        'total_parts': total_parts,
        'total_labour': total_labour,
        'paid_revenue': paid_revenue,
        'status_counts': status_counts,
        'tech_revenue': tech_revenue,
        'monthly': monthly,
        'item_types': item_types,
    }

    if search:
        jobs = Job.query.outerjoin(User, Job.assigned_tech_id == User.id).filter(
            or_(
                Job.job_id.like(f'%{search}%'),
                Job.barcode.like(f'%{search}%'),
                Job.customer_name.like(f'%{search}%'),
                Job.customer_phone.like(f'%{search}%')
            )
        ).order_by(desc(Job.received_at)).limit(50).all()
        recent_jobs = []
        for job in jobs:
            job_dict = job.to_dict()
            tech = User.query.get(job.assigned_tech_id)
            job_dict['tech_name'] = tech.name if tech else None
            recent_jobs.append(job_dict)
    else:
        jobs = Job.query.outerjoin(User, Job.assigned_tech_id == User.id).order_by(desc(Job.received_at)).limit(20).all()
        recent_jobs = []
        for job in jobs:
            job_dict = job.to_dict()
            tech = User.query.get(job.assigned_tech_id)
            job_dict['tech_name'] = tech.name if tech else None
            recent_jobs.append(job_dict)

    technicians = User.query.filter_by(role='technician').all()
    return render_template('admin/dashboard.html', stats=stats, jobs=recent_jobs,
                           technicians=technicians, status_flow=STATUS_FLOW,
                           search=search, analytics=analytics)

@app.route('/admin/jobs')
@admin_required
def admin_jobs():
    status_filter = request.args.get('status', '')
    search = request.args.get('search', '')
    
    query = Job.query.outerjoin(User, Job.assigned_tech_id == User.id)
    
    if status_filter:
        query = query.filter(Job.status == status_filter)
    if search:
        query = query.filter(
            or_(
                Job.job_id.like(f'%{search}%'),
                Job.barcode.like(f'%{search}%'),
                Job.customer_name.like(f'%{search}%'),
                Job.customer_phone.like(f'%{search}%')
            )
        )
    
    jobs = query.order_by(desc(Job.received_at)).all()
    
    jobs_list = []
    for job in jobs:
        job_dict = job.to_dict()
        tech = User.query.get(job.assigned_tech_id)
        job_dict['tech_name'] = tech.name if tech else None
        jobs_list.append(job_dict)
    
    technicians = User.query.filter_by(role='technician').all()
    return render_template('admin/jobs.html', jobs=jobs_list, status_flow=STATUS_FLOW,
                           technicians=technicians, status_filter=status_filter, search=search)

@app.route('/admin/jobs/export')
@admin_required
def admin_jobs_export():
    status_filter = request.args.get('status', '')
    search = request.args.get('search', '')
    
    query = Job.query.outerjoin(User, Job.assigned_tech_id == User.id)
    
    if status_filter:
        query = query.filter(Job.status == status_filter)
    if search:
        query = query.filter(
            or_(
                Job.job_id.like(f'%{search}%'),
                Job.barcode.like(f'%{search}%'),
                Job.customer_name.like(f'%{search}%'),
                Job.customer_phone.like(f'%{search}%')
            )
        )
    
    jobs = query.order_by(desc(Job.received_at)).all()
    
    if not OPENPYXL_AVAILABLE:
        import csv
        output = io.StringIO()
        writer = csv.writer(output)
        headers = ['Job ID','Customer','Phone','Email','Item Type','Description','Status',
                   'Payment Status','Technician','Parts Cost','Labour Cost','Total Amount',
                   'Invoice Amount','Invoice #','Payment Method','Received At','Updated At',
                   'Dispatch Date','Tracking #','Courier','Repair Findings','Notes']
        writer.writerow(headers)
        for job in jobs:
            tech = User.query.get(job.assigned_tech_id)
            writer.writerow([
                job.job_id, job.customer_name, job.customer_phone, job.customer_email,
                job.item_type, job.item_description,
                STATUS_FLOW.get(job.status, {}).get('label', job.status),
                job.payment_status, tech.name if tech else None,
                job.parts_cost or 0, job.labour_cost or 0, job.total_amount or 0,
                job.invoice_total_amount or 0, job.invoice_number, job.payment_method or '',
                job.received_at, job.updated_at, job.dispatch_date,
                job.tracking_number, job.courier_name, job.repair_findings, job.notes
            ])
        output.seek(0)
        filename = f"jobs_export_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        return send_file(io.BytesIO(output.getvalue().encode()), mimetype='text/csv',
                         as_attachment=True, download_name=filename)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Jobs Export"

    HEADER_FILL = PatternFill("solid", fgColor="1A1D2E")
    ALT_FILL = PatternFill("solid", fgColor="F4F6FF")
    HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
    TITLE_FONT = Font(bold=True, color="1A1D2E", size=14)
    thin_side = Side(style='thin', color='D1D5DB')
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.merge_cells('A1:V1')
    title_cell = ws['A1']
    title_cell.value = f"Maktronics — Jobs Export  ({datetime.datetime.now().strftime('%d %b %Y, %H:%M')})"
    title_cell.font = TITLE_FONT
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    title_cell.fill = PatternFill("solid", fgColor="EEF4FF")
    ws.row_dimensions[1].height = 30

    ws.merge_cells('A2:V2')
    total_amt = sum((job.total_amount or 0) for job in jobs)
    paid_count = sum(1 for job in jobs if job.payment_status == 'paid')
    summary = ws['A2']
    summary.value = (f"Total Jobs: {len(jobs)}   |   "
                     f"Paid: {paid_count}   |   "
                     f"Pending: {len(jobs)-paid_count}   |   "
                     f"Total Revenue: ₹{total_amt:,.2f}")
    summary.font = Font(italic=True, color="6B7280", size=10)
    summary.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 22

    COLUMNS = [
        ('Job ID', 16), ('Customer', 20), ('Phone', 14), ('Email', 24), ('Item Type', 14),
        ('Description', 28), ('Status', 18), ('Payment Status', 16), ('Technician', 18),
        ('Parts (₹)', 12), ('Labour (₹)', 12), ('Total (₹)', 13), ('Invoice Amt (₹)', 14),
        ('Invoice #', 16), ('Payment Method', 18), ('Received At', 18), ('Updated At', 18),
        ('Dispatch Date', 14), ('Tracking #', 18), ('Courier', 16), ('Repair Findings', 30),
        ('Notes', 30),
    ]
    for col_idx, (header, width) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=3, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = thin_border
        ws.column_dimensions[cell.column_letter].width = width
    ws.row_dimensions[3].height = 28

    money_fmt = '#,##0.00'
    for row_idx, job in enumerate(jobs, start=4):
        fill = ALT_FILL if row_idx % 2 == 0 else None
        tech = User.query.get(job.assigned_tech_id)
        status_label = STATUS_FLOW.get(job.status, {}).get('label', job.status or '')
        row_data = [
            job.job_id, job.customer_name or '', job.customer_phone or '',
            job.customer_email or '', job.item_type or '', job.item_description or '',
            status_label, (job.payment_status or 'pending').replace('_', ' ').title(),
            tech.name if tech else 'Unassigned',
            job.parts_cost or 0, job.labour_cost or 0, job.total_amount or 0,
            job.invoice_total_amount or 0, job.invoice_number or '',
            (job.payment_method or '').replace('_', ' ').title(),
            job.received_at.strftime('%Y-%m-%d %H:%M') if job.received_at else '',
            job.updated_at.strftime('%Y-%m-%d %H:%M') if job.updated_at else '',
            job.dispatch_date or '', job.tracking_number or '', job.courier_name or '',
            job.repair_findings or '', job.notes or '',
        ]
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            cell.alignment = Alignment(vertical='center', wrap_text=True)
            if fill:
                cell.fill = fill
            if col_idx in (10, 11, 12, 13) and isinstance(value, (int, float)):
                cell.number_format = money_fmt
                cell.font = Font(color="22C55E", bold=(col_idx == 12))

    ws.freeze_panes = 'A4'
    ws.auto_filter.ref = f"A3:V{max(3, len(jobs)+3)}"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"maktronics_jobs_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True, download_name=filename)

@app.route('/admin/jobs/new', methods=['GET', 'POST'])
@admin_required
def admin_new_job():
    if request.method == 'POST':
        job_id = generate_job_id()
        barcode = job_id
        tech_id = request.form.get('assigned_tech_id') or None
        
        # ========== HANDLE NEW PARTY CREATION FROM JSON ==========
        new_party_data = request.form.get('new_party_data')
        if new_party_data:
            party_info = json.loads(new_party_data)
            party_id = create_party_if_not_exists(
                party_info.get('name', '').strip(),
                party_info.get('phone', '').strip(),
                party_info.get('email', '').strip(),
                party_info.get('address', '').strip()
            )
        else:
            party_id = request.form.get('party_id') or None

        # ========== HANDLE NEW PRODUCT CREATION FROM JSON ==========
        new_product_data = request.form.get('new_product_data')
        if new_product_data:
            product_info = json.loads(new_product_data)
            product_id = create_product_if_not_exists(
                product_info.get('name', '').strip(),
                product_info.get('description', '').strip()
            )
        else:
            product_id = request.form.get('product_id') or None

        # ========== GET PARTY DETAILS ==========
        party_name = None
        party_phone = None
        party_email = None
        
        if party_id:
            party = Party.query.get(party_id)
            if party:
                party_name = party.name
                party_phone = party.phone
                party_email = party.email
        else:
            party_name = request.form.get('customer_name')
            party_phone = request.form.get('customer_phone')
            party_email = request.form.get('customer_email')

        # ========== GET PRODUCT DETAILS ==========
        item_type = request.form.get('item_type')
        if product_id:
            product = Product.query.get(product_id)
            if product:
                item_type = product.name

        # ========== CREATE JOB ==========
        job = Job(
            job_id=job_id,
            customer_name=party_name,
            customer_phone=party_phone,
            customer_email=party_email,
            item_description=request.form.get('item_description'),
            item_type=item_type,
            barcode=barcode,
            assigned_tech_id=tech_id,
            party_id=party_id,
            product_id=product_id,
            status='sent_for_inspection',
            notes=request.form.get('notes'),
        )
        db.session.add(job)

        # ========== HANDLE PHOTOS ==========
        photos = request.files.getlist('photos')
        for photo in photos[:3]:
            if photo and allowed_file(photo.filename):
                filename = secure_filename(f"{job_id}_{uuid.uuid4().hex[:6]}_{photo.filename}")
                photo.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
                job_photo = JobPhoto(job_id=job_id, photo_path=filename)
                db.session.add(job_photo)

        db.session.commit()
        
        # ========== LOG ACTION ==========
        log_action(db.session, job_id, 'Job Created & Sent for Inspection', session['user_id'],
                   f"Customer: {job.customer_name}")

        # ========== SEND WHATSAPP NOTIFICATION ==========
        send_job_created_notification(job.to_dict())

        # ========== NOTIFY TECHNICIAN ==========
        if tech_id:
            tech = User.query.get(tech_id)
            if tech:
                send_notification(
                    db.session, tech_id, job_id,
                    f"📦 New job {job_id} assigned to you for inspection. "
                    f"Customer: {job.customer_name} | Item: {job.item_type}"
                )

        flash(f'Job {job_id} created and sent for inspection! WhatsApp notification sent to customer.', 'success')
        return redirect(url_for('admin_job_detail', job_id=job_id))

    # ========== GET HANDLER (DISPLAY FORM) ==========
    technicians = User.query.filter_by(role='technician').all()
    products = Product.query.order_by(Product.name).all()
    parties = Party.query.order_by(Party.name).all()
    return render_template('admin/new_job.html', technicians=technicians, products=products, parties=parties)

@app.route('/admin/jobs/<job_id>')
@admin_required
def admin_job_detail(job_id):
    job = Job.query.filter_by(job_id=job_id).first()
    if not job:
        flash('Job not found', 'error')
        return redirect(url_for('admin_jobs'))
    
    photos = JobPhoto.query.filter_by(job_id=job_id).all()
    logs = JobLog.query.filter_by(job_id=job_id).order_by(desc(JobLog.created_at)).all()
    technicians = User.query.filter_by(role='technician').all()
    
    tech = User.query.get(job.assigned_tech_id)
    job_dict = job.to_dict()
    job_dict['tech_name'] = tech.name if tech else None
    
    return render_template('admin/job_detail.html', job=job_dict, photos=photos,
                           logs=logs, technicians=technicians,
                           status_flow=STATUS_FLOW, status_order=STATUS_ORDER)

@app.route('/admin/jobs/<job_id>/update', methods=['POST'])
@admin_required
def admin_update_job(job_id):
    action = request.form.get('action')
    now = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    job = Job.query.filter_by(job_id=job_id).first()
    
    if not job:
        flash('Job not found', 'error')
        return redirect(url_for('admin_jobs'))
    
    tech_id = job.assigned_tech_id

    if action == 'assign_tech':
        new_tech_id = request.form.get('tech_id')
        job.assigned_tech_id = new_tech_id
        job.updated_at = datetime.datetime.now()
        db.session.commit()
        tech = User.query.get(new_tech_id)
        log_action(db.session, job_id, f'Assigned to {tech.name if tech else "Unknown"}', session['user_id'])
        if new_tech_id:
            send_notification(db.session, new_tech_id, job_id, f"📋 Job {job_id} has been assigned to you for inspection.")
        flash('Technician assigned!', 'success')
        return redirect(url_for('admin_job_detail', job_id=job_id))

    elif action == 'approve_estimate':
        job.status = 'estimate_approved'
        job.estimate_approved_at = datetime.datetime.now()
        job.updated_at = datetime.datetime.now()
        db.session.commit()
        log_action(db.session, job_id, 'Estimate Approved by Admin', session['user_id'])
        
        send_estimate_approved_confirmation(job.to_dict())
        
        job.status = 'sent_for_repair'
        job.updated_at = datetime.datetime.now()
        db.session.commit()
        log_action(db.session, job_id, 'Status → sent_for_repair', session['user_id'])
        
        _send_repair_started_extra_notification(job.to_dict())
        
        if tech_id:
            send_notification(db.session, tech_id, job_id, f"✅ Estimate approved for job {job_id}. Please proceed with the repair.")
        
        flash('Estimate approved — job sent for repair and customer notified!', 'success')
        return redirect(url_for('admin_job_detail', job_id=job_id))

    elif action == 'reject_estimate':
        reason = request.form.get('rejection_reason', '')
        job.status = 'estimate_rejected'
        job.notes = reason
        job.updated_at = datetime.datetime.now()
        db.session.commit()
        log_action(db.session, job_id, 'Estimate Rejected by Admin', session['user_id'], reason)
        
        send_estimate_rejected_confirmation(job.to_dict())
        
        if tech_id:
            send_notification(db.session, tech_id, job_id, f"🚫 Estimate for job {job_id} was rejected by admin. Reason: {reason}")
        
        flash('Estimate rejected and customer notified.', 'success')
        return redirect(url_for('admin_job_detail', job_id=job_id))

    elif action == 'upload_invoice_and_send':
        invoice_file = request.files.get('invoice_file')
        invoice_number = request.form.get('invoice_number', '').strip()
        invoice_total_amount = float(request.form.get('invoice_total_amount', 0) or 0)
        use_razorpay = request.form.get('use_razorpay') == '1'
        
        if not invoice_file or not allowed_file(invoice_file.filename):
            flash('Please upload a valid invoice file (PDF, PNG, JPG).', 'error')
            return redirect(url_for('admin_job_detail', job_id=job_id))
        
        if invoice_total_amount <= 0:
            flash('Invoice amount must be greater than 0.', 'error')
            return redirect(url_for('admin_job_detail', job_id=job_id))
        
        _orig_ext = invoice_file.filename.rsplit('.', 1)[-1].lower() if '.' in invoice_file.filename else 'pdf'
        filename = secure_filename(f"INV_{job_id}_{uuid.uuid4().hex[:8]}.{_orig_ext}")
        invoice_file.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
        invoice_url = build_public_url(f'/static/uploads/{filename}')
        
        payment_method = 'razorpay' if use_razorpay else 'pending'
        
        job.invoice_path = filename
        job.invoice_number = invoice_number
        job.invoice_total_amount = invoice_total_amount
        job.total_amount = invoice_total_amount
        job.payment_method = payment_method
        job.status = 'invoice_uploaded'
        job.updated_at = datetime.datetime.now()
        db.session.commit()
        
        log_action(db.session, job_id, f'Invoice Uploaded & Sent: {invoice_number or job_id} (₹{invoice_total_amount:.2f})', session['user_id'])
        
        if use_razorpay:
            amount_paise = int(invoice_total_amount * 100)
            try:
                order = razorpay_client.order.create({
                    'amount': amount_paise, 'currency': 'INR', 'receipt': job_id,
                    'notes': {'job_id': job_id, 'customer': job.customer_name, 'invoice': invoice_number or job_id}
                })
                token = uuid.uuid4().hex
                pay_link = build_public_url(f'/pay/{job_id}/{token}')
                job.razorpay_order_id = order['id']
                job.payment_token = token
                job.payment_link = pay_link
                job.updated_at = datetime.datetime.now()
                db.session.commit()
                send_invoice_ready_notification(
                    job.to_dict(), invoice_total_amount,
                    job.parts_cost or 0, job.labour_cost or 0, invoice_url
                )
                flash('✅ Invoice sent with Razorpay payment link via WhatsApp!', 'success')
            except Exception as e:
                flash(f'Invoice saved but Razorpay error: {str(e)}', 'error')
            return redirect(url_for('admin_job_detail', job_id=job_id))
        
        send_invoice_ready_notification_non_razorpay(
            job.to_dict(), invoice_total_amount,
            job.parts_cost or 0, job.labour_cost or 0, 'Other', invoice_url
        )
        log_action(db.session, job_id, 'Invoice Sent via WhatsApp (non-Razorpay) — awaiting payment method', session['user_id'])
        flash('✅ Invoice sent via WhatsApp! Now select the payment method below.', 'success')
        return redirect(url_for('admin_job_detail', job_id=job_id) + '?open_payment_modal=1')

    elif action == 'confirm_payment_method':
        payment_method = request.form.get('payment_method', '')
        payment_reference = request.form.get('payment_reference', '').strip()
        other_notes = request.form.get('other_payment_notes', '').strip()
        
        if payment_method == 'cash_cheque':
            job.payment_status = 'paid'
            job.payment_received_at = datetime.datetime.now()
            job.payment_method = 'cash_cheque'
            job.status = 'payment_received'
            job.updated_at = datetime.datetime.now()
            db.session.commit()
            log_action(db.session, job_id, f'Payment Method: Cash / Cheque — Ref: {payment_reference or "N/A"}', session['user_id'])
            if payment_reference:
                send_payment_received_confirmation(job.to_dict(), job.invoice_total_amount or 0, payment_reference)
                flash('✅ Payment marked received and customer notified via WhatsApp (Cash / Cheque).', 'success')
            else:
                flash('✅ Payment marked as Cash / Cheque (no reference — WhatsApp not sent).', 'success')
        elif payment_method == 'pay_later':
            job.payment_method = 'pay_later'
            job.status = 'invoice_uploaded'
            job.updated_at = datetime.datetime.now()
            db.session.commit()
            log_action(db.session, job_id, 'Payment Method: Pay Later — no payment message sent', session['user_id'])
            flash('✅ Marked as Pay Later. No payment message sent.', 'success')
        elif payment_method == 'free_of_charge':
            job.payment_status = 'paid'
            job.payment_received_at = datetime.datetime.now()
            job.payment_method = 'free_of_charge'
            job.status = 'payment_received'
            job.updated_at = datetime.datetime.now()
            db.session.commit()
            log_action(db.session, job_id, 'Free of Charge — Payment Waived', session['user_id'])
            flash('✅ Marked Free of Charge. No payment message sent.', 'success')
        elif payment_method == 'other':
            job.payment_method = 'other'
            job.status = 'invoice_uploaded'
            job.updated_at = datetime.datetime.now()
            db.session.commit()
            log_action(db.session, job_id, f'Payment Method: Other — {other_notes or "No notes"}', session['user_id'])
            flash('✅ Invoice sent. No payment message sent for "Other" arrangement.', 'success')
        else:
            flash('Please select a valid payment method.', 'error')
        
        return redirect(url_for('admin_job_detail', job_id=job_id))

    elif action == 'payment_received':
        job.payment_status = 'paid'
        job.payment_received_at = datetime.datetime.now()
        job.status = 'payment_received'
        job.updated_at = datetime.datetime.now()
        db.session.commit()
        log_action(db.session, job_id, 'Payment Received (Manual)', session['user_id'])
        send_payment_received_confirmation(job.to_dict(), job.total_amount or 0, f'MANUAL-{job.payment_method.upper()}')
        flash('Payment marked as received and customer notified!', 'success')
        return redirect(url_for('admin_job_detail', job_id=job_id))

    elif action == 'dispatch':
        tracking = request.form.get('tracking_number')
        courier_name = request.form.get('courier_name')
        dispatch_date = request.form.get('dispatch_date')
        expected = request.form.get('expected_delivery')
        
        receipt_file = request.files.get('courier_receipt')
        receipt_path = None
        receipt_public_url = None
        
        if receipt_file and receipt_file.filename:
            ext = secure_filename(receipt_file.filename).rsplit('.', 1)[-1].lower()
            filename = f"lr_{job_id}_{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}.{ext}"
            save_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            receipt_file.save(save_path)
            receipt_path = filename
            receipt_public_url = build_public_url(f'/static/uploads/{filename}')
        
        job.status = 'dispatched'
        job.tracking_number = tracking
        job.courier_name = courier_name
        job.dispatch_date = dispatch_date
        job.expected_delivery = expected
        job.courier_receipt_path = receipt_path
        job.updated_at = datetime.datetime.now()
        db.session.commit()
        log_action(db.session, job_id, 'Dispatched', session['user_id'], f'Courier: {courier_name}, Tracking: {tracking}')
        
        send_dispatched_notification(job.to_dict(), courier_name, tracking, expected, receipt_public_url)
        
        job.status = 'closed'
        job.updated_at = datetime.datetime.now()
        db.session.commit()
        log_action(db.session, job_id, 'Job Auto-Closed after Dispatch', session['user_id'])
        
        time.sleep(10)
        send_job_closed_notification(job.to_dict())
        
        flash('Job dispatched and auto-closed! Customer notified via WhatsApp. 🚚🔒', 'success')
        return redirect(url_for('admin_job_detail', job_id=job_id))

    elif action == 'close':
        job.status = 'closed'
        job.updated_at = datetime.datetime.now()
        db.session.commit()
        log_action(db.session, job_id, 'Job Closed', session['user_id'])
        send_job_closed_notification(job.to_dict())
        flash('Job closed and customer notified via WhatsApp! 🔒', 'success')
        return redirect(url_for('admin_job_detail', job_id=job_id))

    flash('Job updated successfully!', 'success')
    return redirect(url_for('admin_job_detail', job_id=job_id))

@app.route('/admin/jobs/<job_id>/delete', methods=['POST'])
@admin_required
def admin_delete_job(job_id):
    confirm_password = request.form.get('confirm_password', '').strip()
    if not confirm_password:
        flash('⚠️ Password is required to delete a job.', 'error')
        return redirect(url_for('admin_job_detail', job_id=job_id))
    
    current_user = User.query.get(session['user_id'])
    if not current_user or not check_password_hash(current_user.password, confirm_password):
        flash('❌ Incorrect password. Job was NOT deleted.', 'error')
        return redirect(url_for('admin_job_detail', job_id=job_id))
    
    job = Job.query.filter_by(job_id=job_id).first()
    job_data = job.to_dict() if job else {}
    
    # Delete related records
    JobPhoto.query.filter_by(job_id=job_id).delete()
    JobLog.query.filter_by(job_id=job_id).delete()
    Notification.query.filter_by(job_id=job_id).delete()
    Job.query.filter_by(job_id=job_id).delete()
    db.session.commit()
    
    _send_job_deleted_extra_notification(job_data, deleted_by=session.get('name', 'Admin'))
    
    flash(f'🗑️ Job {job_id} deleted successfully.', 'success')
    return redirect(url_for('admin_jobs'))

# ─── USER MANAGEMENT ─────────────────────────────────────────────────────────
ALL_PERMISSIONS = {
    'view_dashboard': 'View Dashboard',
    'view_all_jobs': 'View All Jobs',
    'create_jobs': 'Create Jobs',
    'edit_jobs': 'Edit Jobs',
    'delete_jobs': 'Delete Jobs',
    'upload_invoice': 'Upload Invoice',
    'manage_payments': 'Manage Payments',
    'dispatch_jobs': 'Dispatch Jobs',
    'view_reports': 'View Reports',
}

@app.route('/admin/jobs/bulk-delete', methods=['POST'])
@admin_required
def admin_bulk_delete_jobs():
    confirm_password = request.form.get('confirm_password', '').strip()
    raw = request.form.get('job_ids', '')
    job_ids = [j.strip() for j in raw.split(',') if j.strip()]
    
    if not confirm_password:
        flash('⚠️ Password is required for bulk deletion.', 'error')
        return redirect(url_for('admin_jobs'))
    
    if not job_ids:
        flash('⚠️ No jobs selected for deletion.', 'error')
        return redirect(url_for('admin_jobs'))
    
    current_user = User.query.get(session['user_id'])
    if not current_user or not check_password_hash(current_user.password, confirm_password):
        flash('❌ Incorrect password. Jobs were NOT deleted.', 'error')
        return redirect(url_for('admin_jobs'))
    
    jobs_data = [job.to_dict() for job in Job.query.filter(Job.job_id.in_(job_ids)).all()]
    
    JobPhoto.query.filter(JobPhoto.job_id.in_(job_ids)).delete(synchronize_session=False)
    JobLog.query.filter(JobLog.job_id.in_(job_ids)).delete(synchronize_session=False)
    Notification.query.filter(Notification.job_id.in_(job_ids)).delete(synchronize_session=False)
    Job.query.filter(Job.job_id.in_(job_ids)).delete(synchronize_session=False)
    db.session.commit()
    
    _send_bulk_deleted_extra_notification(jobs_data)
    
    flash(f'🗑️ {len(jobs_data)} job(s) deleted successfully.', 'success')
    return redirect(url_for('admin_jobs'))

@app.route('/admin/users')
@admin_required
def admin_users():
    users = User.query.outerjoin(Job, Job.assigned_tech_id == User.id).group_by(User.id).order_by(User.role, User.name).all()
    users_list = []
    for u in users:
        job_count = Job.query.filter_by(assigned_tech_id=u.id).count()
        user_dict = {
            'id': u.id,
            'username': u.username,
            'name': u.name,
            'role': u.role,
            'permissions': u.get_permissions(),
            'created_at': u.created_at,
            'job_count': job_count
        }
        users_list.append(user_dict)
    return render_template('admin/users.html', users=users_list, all_permissions=ALL_PERMISSIONS)

@app.route('/admin/users/add', methods=['POST'])
@admin_required
def admin_add_user():
    username = request.form.get('username', '').strip()
    password = request.form.get('password', '').strip()
    name = request.form.get('name', '').strip()
    role = request.form.get('role', 'technician')
    
    if not username or not password or not name:
        flash('Username, password and name are required.', 'error')
        return redirect(url_for('admin_users'))
    
    if User.query.filter_by(username=username).first():
        flash(f'Username "{username}" is already taken.', 'error')
        return redirect(url_for('admin_users'))
    
    perms = {}
    if role != 'admin':
        for k in ALL_PERMISSIONS:
            if request.form.get(k):
                perms[k] = True
    
    user = User(
        username=username,
        password=generate_password_hash(password),
        role=role,
        name=name,
        permissions=json.dumps(perms)
    )
    db.session.add(user)
    db.session.commit()
    flash(f'User "{name}" created successfully with role: {role}!', 'success')
    return redirect(url_for('admin_users'))

@app.route('/admin/users/delete/<int:user_id>', methods=['POST'])
@admin_required
def admin_delete_user(user_id):
    if user_id == session['user_id']:
        flash("You can't delete your own account.", 'error')
        return redirect(url_for('admin_users'))
    user = User.query.get(user_id)
    if user:
        db.session.delete(user)
        db.session.commit()
        flash(f'User "{user.name}" deleted.', 'success')
    return redirect(url_for('admin_users'))

@app.route('/admin/users/permissions/<int:user_id>', methods=['POST'])
@admin_required
def admin_save_permissions(user_id):
    perms = {k: True for k in ALL_PERMISSIONS if request.form.get(k)}
    user = User.query.get(user_id)
    if user:
        user.permissions = json.dumps(perms)
        db.session.commit()
        flash('Permissions saved successfully.', 'success')
    return redirect(url_for('admin_users'))

# ─── BACKUP & RESTORE ────────────────────────────────────────────────────────
import zipfile, shutil

@app.route('/admin/backup')
@admin_required
def admin_backup_page():
    return render_template('admin/backup.html')

@app.route('/admin/backup/download')
@admin_required
def admin_backup_download():
    ts = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    zip_name = f'maktronics_backup_{ts}.zip'
    buf = io.BytesIO()
    
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        # Get database file path from SQLAlchemy
        db_path = app.config['SQLALCHEMY_DATABASE_URI'].replace('sqlite:///', '')
        if os.path.exists(db_path):
            zf.write(db_path, 'maktronics.db')
        
        upload_dir = app.config['UPLOAD_FOLDER']
        if os.path.exists(upload_dir):
            for root, dirs, files in os.walk(upload_dir):
                for file in files:
                    abs_path = os.path.join(root, file)
                    arc_name = os.path.relpath(abs_path, start=os.path.dirname(upload_dir))
                    zf.write(abs_path, arc_name)
    
    buf.seek(0)
    return send_file(buf, mimetype='application/zip', as_attachment=True, download_name=zip_name)

@app.route('/admin/backup/restore', methods=['POST'])
@admin_required
def admin_backup_restore():
    f = request.files.get('backup_file')
    if not f or not f.filename.endswith('.zip'):
        flash('Please upload a valid .zip backup file.', 'error')
        return redirect(url_for('admin_backup_page'))
    
    try:
        buf = io.BytesIO(f.read())
        with zipfile.ZipFile(buf, 'r') as zf:
            names = zf.namelist()
            if 'maktronics.db' not in names:
                flash('Invalid backup: maktronics.db not found inside ZIP.', 'error')
                return redirect(url_for('admin_backup_page'))
            
            db_path = app.config['SQLALCHEMY_DATABASE_URI'].replace('sqlite:///', '')
            if os.path.exists(db_path):
                ts = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
                shutil.copy2(db_path, f'{db_path}.pre_restore_{ts}.bak')
            
            with zf.open('maktronics.db') as src:
                with open(db_path, 'wb') as dst:
                    shutil.copyfileobj(src, dst)
            
            upload_dir = app.config['UPLOAD_FOLDER']
            for name in names:
                if name.startswith('static/uploads/') and not name.endswith('/'):
                    dest = os.path.join(os.path.dirname(upload_dir), *name.split('/')[1:])
                    os.makedirs(os.path.dirname(dest), exist_ok=True)
                    with zf.open(name) as src, open(dest, 'wb') as dst:
                        shutil.copyfileobj(src, dst)
        
        flash('✅ Backup restored successfully! The database has been replaced.', 'success')
    except Exception as e:
        flash(f'Restore failed: {str(e)}', 'error')
    return redirect(url_for('admin_backup_page'))

# ─── PRODUCT ROUTES ──────────────────────────────────────────────────────────────

@app.route('/admin/products')
@admin_required
def admin_products():
    products = Product.query.order_by(Product.name).all()
    return render_template('admin/products.html', products=products)

@app.route('/admin/products/add', methods=['POST'])
@admin_required
def admin_add_product():
    name = request.form.get('name', '').strip()
    description = request.form.get('description', '').strip()
    
    if not name:
        flash('Product name is required.', 'error')
        return redirect(url_for('admin_products'))
    
    try:
        product = Product(name=name, description=description)
        db.session.add(product)
        db.session.commit()
        flash(f'Product "{name}" added successfully!', 'success')
    except Exception as e:
        flash(f'Product "{name}" already exists or error: {str(e)}', 'error')
    
    return redirect(url_for('admin_products'))

@app.route('/admin/products/<int:product_id>/delete', methods=['POST'])
@admin_required
def admin_delete_product(product_id):
    product = Product.query.get(product_id)
    if product:
        db.session.delete(product)
        db.session.commit()
        flash(f'Product "{product.name}" deleted.', 'success')
    return redirect(url_for('admin_products'))

@app.route('/admin/products/<int:product_id>/edit', methods=['POST'])
@admin_required
def admin_edit_product(product_id):
    name = request.form.get('name', '').strip()
    description = request.form.get('description', '').strip()
    
    if not name:
        flash('Product name is required.', 'error')
        return redirect(url_for('admin_products'))
    
    product = Product.query.get(product_id)
    if product:
        product.name = name
        product.description = description
        try:
            db.session.commit()
            flash(f'Product updated successfully!', 'success')
        except Exception as e:
            flash(f'Product "{name}" already exists.', 'error')
    
    return redirect(url_for('admin_products'))

# ─── PARTY ROUTES ───────────────────────────────────────────────────────────────

@app.route('/admin/parties')
@admin_required
def admin_parties():
    parties = Party.query.order_by(Party.name).all()
    return render_template('admin/parties.html', parties=parties)

@app.route('/admin/parties/add', methods=['POST'])
@admin_required
def admin_add_party():
    name = request.form.get('name', '').strip()
    phone = request.form.get('phone', '').strip()
    email = request.form.get('email', '').strip()
    address = request.form.get('address', '').strip()
    
    if not name:
        flash('Party name is required.', 'error')
        return redirect(url_for('admin_parties'))
    
    try:
        party = Party(name=name, phone=phone, email=email, address=address)
        db.session.add(party)
        db.session.commit()
        flash(f'Party "{name}" added successfully!', 'success')
    except Exception as e:
        flash(f'Error adding party: {str(e)}', 'error')
    
    return redirect(url_for('admin_parties'))

@app.route('/admin/parties/<int:party_id>/delete', methods=['POST'])
@admin_required
def admin_delete_party(party_id):
    party = Party.query.get(party_id)
    if party:
        db.session.delete(party)
        db.session.commit()
        flash(f'Party "{party.name}" deleted.', 'success')
    return redirect(url_for('admin_parties'))

@app.route('/admin/parties/<int:party_id>/edit', methods=['POST'])
@admin_required
def admin_edit_party(party_id):
    name = request.form.get('name', '').strip()
    phone = request.form.get('phone', '').strip()
    email = request.form.get('email', '').strip()
    address = request.form.get('address', '').strip()
    
    if not name:
        flash('Party name is required.', 'error')
        return redirect(url_for('admin_parties'))
    
    party = Party.query.get(party_id)
    if party:
        party.name = name
        party.phone = phone
        party.email = email
        party.address = address
        db.session.commit()
        flash(f'Party "{name}" updated successfully!', 'success')
    
    return redirect(url_for('admin_parties'))

# ─── API endpoints for dropdowns ─────────────────────────────────────────────────

@app.route('/api/products')
@login_required
def api_products():
    products = Product.query.with_entities(Product.id, Product.name).order_by(Product.name).all()
    return jsonify([{'id': p.id, 'name': p.name} for p in products])

@app.route('/api/parties')
@login_required
def api_parties():
    parties = Party.query.with_entities(Party.id, Party.name, Party.phone, Party.email, Party.address).order_by(Party.name).all()
    return jsonify([{'id': p.id, 'name': p.name, 'phone': p.phone, 'email': p.email, 'address': p.address} for p in parties])

# ─── PASSWORD RESET ROUTES ─────────────────────────────────────────────────────

@app.route('/admin/change-password', methods=['GET', 'POST'])
@admin_required
def admin_change_password():
    """Allow admin to change their own password"""
    if request.method == 'POST':
        current_password = request.form.get('current_password', '').strip()
        new_password = request.form.get('new_password', '').strip()
        confirm_password = request.form.get('confirm_password', '').strip()
        
        if not current_password or not new_password or not confirm_password:
            flash('All fields are required.', 'error')
            return redirect(url_for('admin_change_password'))
        
        if new_password != confirm_password:
            flash('New password and confirmation do not match.', 'error')
            return redirect(url_for('admin_change_password'))
        
        if len(new_password) < 4:
            flash('New password must be at least 4 characters long.', 'error')
            return redirect(url_for('admin_change_password'))
        
        user = User.query.get(session['user_id'])
        
        if not user or not check_password_hash(user.password, current_password):
            flash('Current password is incorrect.', 'error')
            return redirect(url_for('admin_change_password'))
        
        user.password = generate_password_hash(new_password)
        db.session.commit()
        
        flash('Your password has been changed successfully!', 'success')
        return redirect(url_for('admin_dashboard'))
    
    return render_template('admin/change_password.html')

@app.route('/admin/users/reset-password/<int:user_id>', methods=['GET', 'POST'])
@admin_required
def admin_reset_user_password(user_id):
    """Admin can reset any user's password"""
    user = User.query.get(user_id)
    
    if not user:
        flash('User not found.', 'error')
        return redirect(url_for('admin_users'))
    
    if user_id == session['user_id']:
        flash('Use "Change Password" option for your own account.', 'warning')
        return redirect(url_for('admin_change_password'))
    
    if request.method == 'POST':
        new_password = request.form.get('new_password', '').strip()
        confirm_password = request.form.get('confirm_password', '').strip()
        
        if not new_password:
            flash('New password is required.', 'error')
            return redirect(url_for('admin_reset_user_password', user_id=user_id))
        
        if new_password != confirm_password:
            flash('Passwords do not match.', 'error')
            return redirect(url_for('admin_reset_user_password', user_id=user_id))
        
        if len(new_password) < 4:
            flash('Password must be at least 4 characters long.', 'error')
            return redirect(url_for('admin_reset_user_password', user_id=user_id))
        
        user.password = generate_password_hash(new_password)
        db.session.commit()
        
        flash(f'Password for "{user.name}" has been reset successfully!', 'success')
        return redirect(url_for('admin_users'))
    
    return render_template('admin/reset_user_password.html', user=user)

# ─── MANAGER ROUTES ──────────────────────────────────────────────────────────

@app.route('/manager')
@manager_required
def manager_dashboard():
    if not has_permission('view_dashboard'):
        flash('You do not have permission to access the dashboard.', 'error')
        if has_permission('view_all_jobs'):
            return redirect(url_for('manager_jobs'))
        return redirect(url_for('logout'))
    
    # Similar to admin_dashboard but with permission checks
    stats = {
        'total': Job.query.count(),
        'sent_for_repair': Job.query.filter_by(status='sent_for_repair').count(),
        'payment_pending': Job.query.filter(Job.payment_status == 'pending', Job.status == 'invoice_uploaded').count(),
        'dispatched': Job.query.filter_by(status='dispatched').count(),
        'closed': Job.query.filter_by(status='closed').count(),
    }
    
    total_revenue = db.session.query(func.coalesce(func.sum(Job.total_amount), 0)).scalar()
    total_parts = db.session.query(func.coalesce(func.sum(Job.parts_cost), 0)).scalar()
    total_labour = db.session.query(func.coalesce(func.sum(Job.labour_cost), 0)).scalar()
    paid_revenue = db.session.query(func.coalesce(func.sum(Job.total_amount), 0)).filter(Job.payment_status == 'paid').scalar()
    
    status_rows = db.session.query(Job.status, func.count(Job.status).label('cnt')).group_by(Job.status).all()
    status_counts = {r[0]: r[1] for r in status_rows}
    
    six_months_ago = datetime.datetime.now() - datetime.timedelta(days=180)
    monthly_rows = db.session.query(
        func.strftime('%Y-%m', Job.received_at).label('month'),
        func.count(Job.id).label('jobs'),
        func.coalesce(func.sum(Job.total_amount), 0).label('revenue')
    ).filter(Job.received_at >= six_months_ago).group_by('month').order_by('month').all()
    monthly = [{'month': r[0], 'jobs': r[1], 'revenue': r[2]} for r in monthly_rows]
    
    tech_revenue_rows = db.session.query(
        func.coalesce(User.name, 'Unassigned').label('name'),
        func.coalesce(func.sum(Job.total_amount), 0).label('revenue'),
        func.coalesce(func.sum(Job.parts_cost), 0).label('parts'),
        func.coalesce(func.sum(Job.labour_cost), 0).label('labour')
    ).outerjoin(User, Job.assigned_tech_id == User.id).group_by(Job.assigned_tech_id).order_by(desc('revenue')).all()
    tech_revenue = [{'name': r[0], 'revenue': r[1], 'parts': r[2], 'labour': r[3]} for r in tech_revenue_rows]
    
    item_type_rows = db.session.query(
        func.coalesce(Job.item_type, 'Unknown').label('item_type'),
        func.count(Job.item_type).label('count')
    ).group_by(Job.item_type).order_by(desc('count')).limit(10).all()
    item_types = [{'item_type': r[0], 'count': r[1]} for r in item_type_rows]
    
    analytics = {
        'total_revenue': total_revenue,
        'total_parts': total_parts,
        'total_labour': total_labour,
        'paid_revenue': paid_revenue,
        'status_counts': status_counts,
        'monthly': monthly,
        'tech_revenue': tech_revenue,
        'item_types': item_types,
    }
    
    search = request.args.get('search', '').strip()
    if search:
        jobs = Job.query.outerjoin(User, Job.assigned_tech_id == User.id).filter(
            or_(
                Job.job_id.like(f'%{search}%'),
                Job.barcode.like(f'%{search}%'),
                Job.customer_name.like(f'%{search}%'),
                Job.customer_phone.like(f'%{search}%')
            )
        ).order_by(desc(Job.received_at)).limit(50).all()
        recent_jobs = []
        for job in jobs:
            job_dict = job.to_dict()
            tech = User.query.get(job.assigned_tech_id)
            job_dict['tech_name'] = tech.name if tech else None
            recent_jobs.append(job_dict)
    else:
        jobs = Job.query.outerjoin(User, Job.assigned_tech_id == User.id).order_by(desc(Job.received_at)).limit(20).all()
        recent_jobs = []
        for job in jobs:
            job_dict = job.to_dict()
            tech = User.query.get(job.assigned_tech_id)
            job_dict['tech_name'] = tech.name if tech else None
            recent_jobs.append(job_dict)
    
    technicians = User.query.filter_by(role='technician').all()
    can_create = has_permission('create_jobs')
    return render_template('manager/dashboard.html', stats=stats, jobs=recent_jobs,
                           technicians=technicians, status_flow=STATUS_FLOW,
                           search=search, analytics=analytics, can_create=can_create,
                           can_view_jobs=has_permission('view_all_jobs'),
                           can_dashboard=has_permission('view_dashboard'))

@app.route('/manager/jobs')
@manager_required
def manager_jobs():
    if not has_permission('view_all_jobs'):
        flash('You do not have permission to view all jobs.', 'error')
        if has_permission('view_dashboard'):
            return redirect(url_for('manager_dashboard'))
        return redirect(url_for('logout'))
    
    status_filter = request.args.get('status', '')
    search = request.args.get('search', '')
    
    query = Job.query.outerjoin(User, Job.assigned_tech_id == User.id)
    
    if status_filter:
        query = query.filter(Job.status == status_filter)
    if search:
        query = query.filter(
            or_(
                Job.job_id.like(f'%{search}%'),
                Job.barcode.like(f'%{search}%'),
                Job.customer_name.like(f'%{search}%'),
                Job.customer_phone.like(f'%{search}%')
            )
        )
    
    jobs = query.order_by(desc(Job.received_at)).all()
    jobs_list = []
    for job in jobs:
        job_dict = job.to_dict()
        tech = User.query.get(job.assigned_tech_id)
        job_dict['tech_name'] = tech.name if tech else None
        jobs_list.append(job_dict)
    
    technicians = User.query.filter_by(role='technician').all()
    can_create = has_permission('create_jobs')
    return render_template('manager/jobs.html', jobs=jobs_list, status_flow=STATUS_FLOW,
                           technicians=technicians, status_filter=status_filter,
                           search=search, can_create=can_create,
                           can_delete=has_permission('delete_jobs'),
                           can_dashboard=has_permission('view_dashboard'),
                           can_view_jobs=True)

@app.route('/manager/jobs/new', methods=['GET', 'POST'])
@manager_required
def manager_new_job():
    if not has_permission('create_jobs'):
        flash('You do not have permission to create jobs.', 'error')
        return redirect(url_for('manager_dashboard'))
    
    if request.method == 'POST':
        job_id = generate_job_id()
        barcode = job_id
        tech_id = request.form.get('assigned_tech_id') or None
        
        # ========== HANDLE NEW PARTY CREATION FROM JSON ==========
        new_party_data = request.form.get('new_party_data')
        if new_party_data:
            party_info = json.loads(new_party_data)
            party_id = create_party_if_not_exists(
                party_info.get('name', '').strip(),
                party_info.get('phone', '').strip(),
                party_info.get('email', '').strip(),
                party_info.get('address', '').strip()
            )
        else:
            party_id = request.form.get('party_id') or None

        # ========== HANDLE NEW PRODUCT CREATION FROM JSON ==========
        new_product_data = request.form.get('new_product_data')
        if new_product_data:
            product_info = json.loads(new_product_data)
            product_id = create_product_if_not_exists(
                product_info.get('name', '').strip(),
                product_info.get('description', '').strip()
            )
        else:
            product_id = request.form.get('product_id') or None

        # ========== GET PARTY DETAILS ==========
        party_name = None
        party_phone = None
        party_email = None
        
        if party_id:
            party = Party.query.get(party_id)
            if party:
                party_name = party.name
                party_phone = party.phone
                party_email = party.email
        else:
            party_name = request.form.get('customer_name')
            party_phone = request.form.get('customer_phone')
            party_email = request.form.get('customer_email')

        # ========== GET PRODUCT DETAILS ==========
        item_type = request.form.get('item_type')
        if product_id:
            product = Product.query.get(product_id)
            if product:
                item_type = product.name

        # ========== CREATE JOB ==========
        job = Job(
            job_id=job_id,
            customer_name=party_name,
            customer_phone=party_phone,
            customer_email=party_email,
            item_description=request.form.get('item_description'),
            item_type=item_type,
            barcode=barcode,
            assigned_tech_id=tech_id,
            party_id=party_id,
            product_id=product_id,
            status='sent_for_inspection',
            notes=request.form.get('notes'),
        )
        db.session.add(job)

        # ========== HANDLE PHOTOS ==========
        photos = request.files.getlist('photos')
        for photo in photos[:3]:
            if photo and allowed_file(photo.filename):
                filename = secure_filename(f"{job_id}_{uuid.uuid4().hex[:6]}_{photo.filename}")
                photo.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
                job_photo = JobPhoto(job_id=job_id, photo_path=filename)
                db.session.add(job_photo)

        db.session.commit()
        
        # ========== LOG ACTION ==========
        log_action(db.session, job_id, 'Job Created by Manager & Sent for Inspection', session['user_id'],
                   f"Customer: {job.customer_name}")

        # ========== SEND WHATSAPP NOTIFICATION ==========
        send_job_created_notification(job.to_dict())

        # ========== NOTIFY TECHNICIAN ==========
        if tech_id:
            tech = User.query.get(tech_id)
            if tech:
                send_notification(
                    db.session, tech_id, job_id,
                    f"📦 New job {job_id} assigned to you for inspection. "
                    f"Customer: {job.customer_name} | Item: {job.item_type}"
                )

        flash(f'Job {job_id} created and sent for inspection! WhatsApp notification sent to customer.', 'success')
        return redirect(url_for('manager_job_detail', job_id=job_id))

    # ========== GET HANDLER (DISPLAY FORM) ==========
    technicians = User.query.filter_by(role='technician').all()
    products = Product.query.order_by(Product.name).all()
    parties = Party.query.order_by(Party.name).all()
    return render_template('manager/new_job.html', technicians=technicians, 
                           products=products, parties=parties,
                           can_dashboard=has_permission('view_dashboard'),
                           can_view_jobs=has_permission('view_all_jobs'))

@app.route('/manager/jobs/<job_id>')
@manager_required
def manager_job_detail(job_id):
    job = Job.query.filter_by(job_id=job_id).first()
    if not job:
        flash('Job not found', 'error')
        return redirect(url_for('manager_jobs'))
    
    photos = JobPhoto.query.filter_by(job_id=job_id).all()
    logs = JobLog.query.filter_by(job_id=job_id).order_by(desc(JobLog.created_at)).all()
    technicians = User.query.filter_by(role='technician').all()
    
    tech = User.query.get(job.assigned_tech_id)
    job_dict = job.to_dict()
    job_dict['tech_name'] = tech.name if tech else None
    
    perms = {
        'can_edit': has_permission('edit_jobs'),
        'can_delete': has_permission('delete_jobs'),
        'can_upload_invoice': has_permission('upload_invoice'),
        'can_manage_payments': has_permission('manage_payments'),
        'can_dispatch': has_permission('dispatch_jobs'),
    }
    return render_template('manager/job_detail.html', job=job_dict, photos=photos,
                           logs=logs, technicians=technicians,
                           status_flow=STATUS_FLOW, status_order=STATUS_ORDER,
                           can_dashboard=has_permission('view_dashboard'),
                           can_view_jobs=has_permission('view_all_jobs'),
                           **perms)

@app.route('/manager/jobs/<job_id>/update', methods=['POST'])
@manager_required
def manager_update_job(job_id):
    action = request.form.get('action')
    now = datetime.datetime.now()
    job = Job.query.filter_by(job_id=job_id).first()
    
    if not job:
        flash('Job not found', 'error')
        return redirect(url_for('manager_jobs'))
    
    tech_id = job.assigned_tech_id
    
    action_perm_map = {
        'assign_tech': 'edit_jobs',
        'approve_estimate': 'edit_jobs',
        'reject_estimate': 'edit_jobs',
        'close': 'edit_jobs',
    }
    required_perm = action_perm_map.get(action, 'edit_jobs')
    if not has_permission(required_perm):
        flash(f'You do not have permission to perform this action ({action}).', 'error')
        return redirect(url_for('manager_job_detail', job_id=job_id))
    
    if action == 'assign_tech':
        new_tech_id = request.form.get('tech_id')
        job.assigned_tech_id = new_tech_id
        job.updated_at = now
        db.session.commit()
        tech = User.query.get(new_tech_id)
        log_action(db.session, job_id, f'Assigned to {tech.name if tech else "Unknown"}', session['user_id'])
        if new_tech_id:
            send_notification(db.session, new_tech_id, job_id, f"📋 Job {job_id} has been assigned to you for inspection.")
        flash('Technician assigned!', 'success')
    
    elif action == 'approve_estimate':
        job.status = 'estimate_approved'
        job.estimate_approved_at = now
        job.updated_at = now
        db.session.commit()
        log_action(db.session, job_id, 'Estimate Approved by Manager', session['user_id'])
        send_estimate_approved_confirmation(job.to_dict())
        job.status = 'sent_for_repair'
        job.updated_at = now
        db.session.commit()
        log_action(db.session, job_id, 'Status → sent_for_repair', session['user_id'])
        _send_repair_started_extra_notification(job.to_dict())
        if tech_id:
            send_notification(db.session, tech_id, job_id, f"✅ Estimate approved for job {job_id}. Please proceed with the repair.")
        flash('Estimate approved — job sent for repair and customer notified!', 'success')
    
    elif action == 'reject_estimate':
        reason = request.form.get('rejection_reason', '')
        job.status = 'estimate_rejected'
        job.notes = reason
        job.updated_at = now
        db.session.commit()
        log_action(db.session, job_id, 'Estimate Rejected by Manager', session['user_id'], reason)
        send_estimate_rejected_confirmation(job.to_dict())
        if tech_id:
            send_notification(db.session, tech_id, job_id, f"🚫 Estimate for job {job_id} was rejected. Reason: {reason}")
        flash('Estimate rejected and customer notified.', 'success')
    
    elif action == 'close':
        job.status = 'closed'
        job.updated_at = now
        db.session.commit()
        log_action(db.session, job_id, 'Job Closed by Manager', session['user_id'])
        send_job_closed_notification(job.to_dict())
        flash('Job closed and customer notified via WhatsApp! 🔒', 'success')
    
    else:
        flash('Action not supported for manager.', 'error')
    
    return redirect(url_for('manager_job_detail', job_id=job_id))

@app.route('/manager/jobs/<job_id>/delete', methods=['POST'])
@manager_required
def manager_delete_job(job_id):
    if not has_permission('delete_jobs'):
        flash('You do not have permission to delete jobs.', 'error')
        return redirect(url_for('manager_job_detail', job_id=job_id))
    
    confirm_password = request.form.get('confirm_password', '').strip()
    if not confirm_password:
        flash('⚠️ Admin password is required to delete a job.', 'error')
        return redirect(url_for('manager_job_detail', job_id=job_id))
    
    admin_user = User.query.filter_by(role='admin').order_by(User.id).first()
    if not admin_user or not check_password_hash(admin_user.password, confirm_password):
        flash('❌ Incorrect admin password. Job was NOT deleted.', 'error')
        return redirect(url_for('manager_job_detail', job_id=job_id))
    
    job = Job.query.filter_by(job_id=job_id).first()
    job_data = job.to_dict() if job else {}
    
    JobPhoto.query.filter_by(job_id=job_id).delete()
    JobLog.query.filter_by(job_id=job_id).delete()
    Notification.query.filter_by(job_id=job_id).delete()
    Job.query.filter_by(job_id=job_id).delete()
    db.session.commit()
    
    _send_job_deleted_extra_notification(job_data, deleted_by=session.get('name', 'Manager'))
    
    flash(f'🗑️ Job {job_id} deleted successfully.', 'success')
    return redirect(url_for('manager_jobs'))

# ─── TECHNICIAN ROUTES ───────────────────────────────────────────────────────
@app.route('/tech')
@login_required
def tech_dashboard():
    tech_id = session['user_id']
    stats = {
        'total': Job.query.filter_by(assigned_tech_id=tech_id).count(),
        'sent_for_repair': Job.query.filter_by(assigned_tech_id=tech_id, status='sent_for_repair').count(),
        'repair_done': Job.query.filter_by(assigned_tech_id=tech_id, status='repair_done').count(),
        'closed': Job.query.filter_by(assigned_tech_id=tech_id, status='closed').count(),
    }
    my_jobs = Job.query.filter_by(assigned_tech_id=tech_id).order_by(desc(Job.received_at)).limit(10).all()
    jobs_list = []
    for job in my_jobs:
        jobs_list.append(job.to_dict())
    return render_template('technician/dashboard.html', stats=stats, jobs=jobs_list,
                           status_flow=STATUS_FLOW)

@app.route('/tech/jobs')
@login_required
def tech_jobs():
    tech_id = session['user_id']
    status_filter = request.args.get('status', '')
    search = request.args.get('search', '')
    
    query = Job.query.filter_by(assigned_tech_id=tech_id)
    
    if status_filter:
        query = query.filter(Job.status == status_filter)
    if search:
        query = query.filter(
            or_(
                Job.job_id.like(f'%{search}%'),
                Job.barcode.like(f'%{search}%'),
                Job.customer_name.like(f'%{search}%')
            )
        )
    
    jobs = query.order_by(desc(Job.received_at)).all()
    jobs_list = [job.to_dict() for job in jobs]
    return render_template('technician/jobs.html', jobs=jobs_list, status_flow=STATUS_FLOW,
                           status_filter=status_filter, search=search)

@app.route('/tech/jobs/<job_id>')
@login_required
def tech_job_detail(job_id):
    tech_id = session['user_id']
    if session['role'] == 'admin':
        job = Job.query.filter_by(job_id=job_id).first()
    else:
        job = Job.query.filter_by(job_id=job_id, assigned_tech_id=tech_id).first()
    
    if not job:
        flash('Job not found or not assigned to you', 'error')
        return redirect(url_for('tech_jobs'))
    
    photos = JobPhoto.query.filter_by(job_id=job_id).all()
    logs = JobLog.query.filter_by(job_id=job_id).order_by(desc(JobLog.created_at)).all()
    return render_template('technician/job_detail.html', job=job.to_dict(), photos=photos,
                           logs=logs, status_flow=STATUS_FLOW, status_order=STATUS_ORDER)

@app.route('/tech/jobs/<job_id>/update', methods=['POST'])
@login_required
def tech_update_job(job_id):
    tech_id = session['user_id']
    action = request.form.get('action')
    
    if session['role'] != 'admin':
        job = Job.query.filter_by(job_id=job_id, assigned_tech_id=tech_id).first()
        if not job:
            flash('Access denied', 'error')
            return redirect(url_for('tech_jobs'))
    else:
        job = Job.query.filter_by(job_id=job_id).first()
    
    if not job:
        flash('Job not found', 'error')
        return redirect(url_for('tech_jobs'))
    
    now = datetime.datetime.now()
    
    if action == 'not_repairable':
        reason = request.form.get('not_repairable_reason', '')
        findings = request.form.get('inspection_findings', '')
        job.status = 'not_repairable'
        job.inspection_findings = findings
        job.not_repairable_reason = reason
        job.updated_at = now
        db.session.commit()
        log_action(db.session, job_id, 'Marked Not Repairable', tech_id, reason)
        send_not_repairable_notification(job.to_dict(), reason)
        notify_all_admins(db.session, job_id, f"❌ Job {job_id} marked NOT REPAIRABLE by {session['name']}. Reason: {reason}")
    
    elif action == 'send_estimate':
        estimate_amount = float(request.form.get('estimate_amount', 0))
        parts_cost = float(request.form.get('parts_cost', 0))
        labour_cost = float(request.form.get('labour_cost', 0))
        estimate_notes = request.form.get('estimate_notes', '')
        findings = request.form.get('inspection_findings', '')
        job.status = 'estimate_sent'
        job.inspection_findings = findings
        job.estimate_amount = estimate_amount
        job.parts_cost = parts_cost
        job.labour_cost = labour_cost
        job.estimate_notes = estimate_notes
        job.estimate_sent_at = now
        job.updated_at = now
        db.session.commit()
        log_action(db.session, job_id, f'Estimate Sent: ₹{estimate_amount}', tech_id, estimate_notes)
        send_estimate_notification(job.to_dict(), estimate_amount, parts_cost, labour_cost)
        notify_all_admins(db.session, job_id, f"📄 Technician {session['name']} sent estimate ₹{estimate_amount:.2f} for job {job_id}. Customer will approve via WhatsApp.")
    
    elif action == 'repair_done':
        findings = request.form.get('repair_findings', '')
        parts = float(request.form.get('parts_cost', 0))
        labour = float(request.form.get('labour_cost', 0))
        total = parts + labour
        job.status = 'repair_done'
        job.repair_findings = findings
        job.parts_cost = parts
        job.labour_cost = labour
        job.total_amount = total
        job.updated_at = now
        db.session.commit()
        log_action(db.session, job_id, 'Repair Done', tech_id, f'Findings: {findings} | Total: ₹{total}')
        send_accounts_department_notification(job.to_dict(), total, parts, labour, session.get('name', 'Technician'))
        notify_all_admins(db.session, job_id, f"✅ Repair completed for job {job_id} by {session['name']}. Total: ₹{total:.2f}. Accounts department notified to generate invoice.")
    
    elif action == 'add_photo':
        photos = request.files.getlist('photos')
        for photo in photos[:3]:
            if photo and allowed_file(photo.filename):
                filename = secure_filename(f"{job_id}_{uuid.uuid4().hex[:6]}_{photo.filename}")
                photo.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
                job_photo = JobPhoto(job_id=job_id, photo_path=filename)
                db.session.add(job_photo)
        db.session.commit()
        log_action(db.session, job_id, 'Photos Added', tech_id)
    
    elif action == 'update_progress':
        notes = request.form.get('notes')
        job.notes = notes
        job.updated_at = now
        db.session.commit()
        log_action(db.session, job_id, 'Progress Note Added', tech_id, notes)
    
    flash('Job updated!', 'success')
    return redirect(url_for('tech_job_detail', job_id=job_id))

# ─── BARCODE SCANNER ────────────────────────────────────────────────────────
@app.route('/scanner')
@login_required
def scanner():
    return render_template('shared/scanner.html')

@app.route('/api/scan', methods=['GET'])
@login_required
def api_scan():
    code = request.args.get('code', '').strip()
    if not code:
        return jsonify({'found': False, 'error': 'No code provided'}), 400
    
    job = Job.query.filter(or_(Job.job_id == code, Job.barcode == code)).first()
    if not job:
        return jsonify({'found': False, 'error': f'No job found for: {code}'}), 404
    
    role = session.get('role')
    if role in ('admin', 'manager'):
        url = url_for('admin_job_detail', job_id=job.job_id)
    else:
        url = url_for('tech_job_detail', job_id=job.job_id)
    return jsonify({'found': True, 'job_id': job.job_id, 'redirect': url})

# ─── CUSTOMER PAYMENT PAGE ──────────────────────────────────────────────────
@app.route('/pay/<job_id>/<token>')
def customer_pay(job_id, token):
    job = Job.query.filter_by(job_id=job_id, payment_token=token).first()
    if not job:
        return "Invalid or expired payment link.", 404
    if job.payment_status == 'paid':
        return render_template('shared/payment_success.html', job=job, already_paid=True)
    amount = float(job.invoice_total_amount or job.total_amount or 0)
    return render_template('shared/customer_payment.html', job=job, amount=amount,
                           razorpay_key=RAZORPAY_KEY_ID)

@app.route('/pay/<job_id>/verify', methods=['POST'])
def verify_payment(job_id):
    data = request.get_json() or request.form.to_dict()
    razorpay_order_id = data.get('razorpay_order_id', '')
    razorpay_payment_id = data.get('razorpay_payment_id', '')
    razorpay_signature = data.get('razorpay_signature', '')
    
    body = f"{razorpay_order_id}|{razorpay_payment_id}".encode()
    expected_sig = hmac.new(RAZORPAY_KEY_SECRET.encode(), body, hashlib.sha256).hexdigest()
    if not hmac.compare_digest(expected_sig, razorpay_signature):
        return jsonify({'status': 'error', 'message': 'Signature mismatch'}), 400
    
    job = Job.query.filter_by(job_id=job_id).first()
    if job:
        now = datetime.datetime.now()
        job.payment_status = 'paid'
        job.payment_received_at = now
        job.razorpay_payment_id = razorpay_payment_id
        job.status = 'payment_received'
        job.updated_at = now
        db.session.commit()
        log_action(db.session, job_id, 'Payment Received via Razorpay', None,
                   f'Payment ID: {razorpay_payment_id}, Order: {razorpay_order_id}')
        send_payment_received_confirmation(job.to_dict(), job.total_amount or 0, razorpay_payment_id)
    
    return jsonify({'status': 'success', 'redirect': url_for('payment_success', job_id=job_id)})

@app.route('/pay/<job_id>/success')
def payment_success(job_id):
    job = Job.query.filter_by(job_id=job_id).first()
    if not job:
        return "Job not found.", 404
    return render_template('shared/payment_success.html', job=job, already_paid=False)

@app.route('/razorpay/webhook', methods=['POST'])
def razorpay_webhook():
    webhook_secret = os.environ.get('RAZORPAY_WEBHOOK_SECRET', '')
    payload = request.get_data()
    received_sig = request.headers.get('X-Razorpay-Signature', '')
    if webhook_secret:
        expected = hmac.new(webhook_secret.encode(), payload, hashlib.sha256).hexdigest()
        if not hmac.compare_digest(expected, received_sig):
            return 'Invalid signature', 400
    
    event = request.json
    if event and event.get('event') == 'payment.captured':
        payment = event['payload']['payment']['entity']
        order_id = payment.get('order_id')
        payment_id = payment.get('id')
        job = Job.query.filter_by(razorpay_order_id=order_id).first()
        if job and job.payment_status != 'paid':
            now = datetime.datetime.now()
            job.payment_status = 'paid'
            job.payment_received_at = now
            job.razorpay_payment_id = payment_id
            job.status = 'payment_received'
            job.updated_at = now
            db.session.commit()
            log_action(db.session, job.job_id, 'Payment Confirmed via Webhook', None, f'Payment ID: {payment_id}')
            send_payment_received_confirmation(job.to_dict(), job.total_amount or 0, payment_id)
    
    return 'OK', 200

# ─── WHATSAPP SETTINGS PAGE ─────────────────────────────────────────────────
@app.route('/admin/whatsapp')
@admin_required
def whatsapp_settings():
    aisensy_configured = bool(AISENSY_API_KEY)
    return render_template('admin/whatsapp_settings.html', aisensy_configured=aisensy_configured)

@app.route('/admin/test-whatsapp/<job_id>')
@admin_required
def test_whatsapp(job_id):
    job = Job.query.filter_by(job_id=job_id).first()
    if not job:
        flash('Job not found', 'error')
        return redirect(url_for('admin_dashboard'))
    
    result = send_job_created_notification(job.to_dict())
    if result.get('success'):
        flash(f'Test WhatsApp sent to {job.customer_phone}', 'success')
    else:
        flash(f'WhatsApp test failed: {result.get("error")}', 'error')
    
    return redirect(url_for('admin_job_detail', job_id=job_id))

# ─── RUN APP ─────────────────────────────────────────────────────────────────
@app.before_request
def check_user_exists():
    """Check if logged-in user still exists in database on every request"""
    if request.endpoint in ['login', 'logout', 'static', 'customer_pay', 'verify_payment', 
                            'payment_success', 'razorpay_webhook', 'whatsapp_webhook']:
        return None
    
    if 'user_id' in session:
        user = User.query.get(session['user_id'])
        if not user:
            session.clear()
            flash('Your session has expired. Please login again.', 'error')
            return redirect(url_for('login'))
    return None

if __name__ == '__main__':
    with app.app_context():
        init_db()
    app.run(host='0.0.0.0', port=5000)
