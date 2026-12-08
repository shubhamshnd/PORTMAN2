from flask import Flask, render_template, request, redirect, url_for, session, jsonify
from flask.json.provider import DefaultJSONProvider
from decimal import Decimal
from functools import wraps
from database import get_db, get_cursor
from config import SECRET_KEY, FLASK_ENV, SERVER_HOST, SERVER_PORT

app = Flask(__name__)
app.secret_key = SECRET_KEY


class _JSONProvider(DefaultJSONProvider):
    """Send Decimal to the browser as a JSON number, not a string.

    The finance money/rate/quantity columns are numeric (migration jnpa71 —
    float4 could not hold a rupee amount to the paisa), so psycopg2 hands them
    back as Decimal. Flask's default provider serialises Decimal as a *string*,
    which silently changed every amount on the wire from 174.46 to "174.46" and
    broke every `(x || 0).toFixed(2)` in the templates.

    float is the right wire type here: it is what these fields were before the
    migration, and float64 is exact well past any rupee figure. The exactness
    that matters — storage and server-side arithmetic — stays in numeric.
    """

    def default(self, o):
        if isinstance(o, Decimal):
            return float(o)
        return super().default(o)


app.json = _JSONProvider(app)


@app.template_filter('indian_number')
def indian_number(value, decimals=2):
    """Indian digit grouping for money on printed documents: 12,34,567.89.
    Non-numeric input is returned untouched so a template can't blow up."""
    try:
        val = float(value or 0)
    except (TypeError, ValueError):
        return value
    whole, _, frac = f'{abs(val):.{decimals}f}'.partition('.')
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        groups = []
        while len(head) > 2:
            groups.insert(0, head[-2:])
            head = head[:-2]
        if head:
            groups.insert(0, head)
        whole = ','.join(groups + [tail])
    sign = '-' if val < 0 else ''
    return f'{sign}{whole}.{frac}' if frac else f'{sign}{whole}'

# ── App-level logging ─────────────────────────────────────────────────────────
import logging
import os
from logging.handlers import RotatingFileHandler

_log_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'logs')
os.makedirs(_log_dir, exist_ok=True)
_log_file = os.path.join(_log_dir, 'app.log')

_file_handler = RotatingFileHandler(
    _log_file,
    maxBytes=10 * 1024 * 1024,  # 10 MB per file
    backupCount=10,
    encoding='utf-8',
)
_file_handler.setLevel(logging.WARNING)
_file_handler.setFormatter(logging.Formatter(
    '%(asctime)s [%(levelname)s] %(name)s %(module)s:%(lineno)d — %(message)s'
))

# Attach to Flask app logger and root logger (catches all libraries)
app.logger.setLevel(logging.WARNING)
app.logger.addHandler(_file_handler)
logging.getLogger().addHandler(_file_handler)
logging.getLogger().setLevel(logging.WARNING)

# Module registry
MODULES = {}

def register_module(code, name, blueprint):
    MODULES[code] = {'name': name}
    app.register_blueprint(blueprint)

# Import and register existing modules
from modules.VC01 import bp as vc01_bp, MODULE_INFO as vc01_info
from modules.VTM01 import bp as vtm01_bp, MODULE_INFO as vtm01_info
from modules.VCM01 import bp as vcm01_bp, MODULE_INFO as vcm01_info
from modules.VFM01 import bp as vfm01_bp, MODULE_INFO as vfm01_info
from modules.GM01 import bp as gm01_bp, MODULE_INFO as gm01_info
from modules.ADMIN import bp as admin_bp, MODULE_INFO as admin_info

# Import new master modules
from modules.VAM01 import bp as vam01_bp, MODULE_INFO as vam01_info
from modules.VCUM01 import bp as vcum01_bp, MODULE_INFO as vcum01_info
from modules.VCDS01 import bp as vcds01_bp, MODULE_INFO as vcds01_info
from modules.VTOD01 import bp as vtod01_bp, MODULE_INFO as vtod01_info
from modules.VRT01 import bp as vrt01_bp, MODULE_INFO as vrt01_info
from modules.VDM01 import bp as vdm01_bp, MODULE_INFO as vdm01_info
from modules.VCG01 import bp as vcg01_bp, MODULE_INFO as vcg01_info
from modules.VCN01 import bp as vcn01_bp, MODULE_INFO as vcn01_info
from modules.VQM01 import bp as vqm01_bp, MODULE_INFO as vqm01_info

from modules.PDM01 import bp as pdm01_bp, MODULE_INFO as pdm01_info
from modules.VEM01 import bp as vem01_bp, MODULE_INFO as vem01_info
from modules.LDUD01 import bp as ldud01_bp, MODULE_INFO as ldud01_info
from modules.PBM01 import bp as pbm01_bp, MODULE_INFO as pbm01_info
from modules.INVDS01 import bp as invds01_bp, MODULE_INFO as invds01_info
from modules.LUEU01 import bp as eu01_bp, MODULE_INFO as eu01_info
from modules.BPL01 import bp as bpl01_bp, MODULE_INFO as bpl01_info

# Import finance modules
from modules.FCRM01 import bp as fcrm01_bp, MODULE_INFO as fcrm01_info
from modules.FGRM01 import bp as fgrm01_bp, MODULE_INFO as fgrm01_info
from modules.FSTM01 import bp as fstm01_bp, MODULE_INFO as fstm01_info
from modules.FCAM01 import bp as fcam01_bp, MODULE_INFO as fcam01_info
from modules.FIN01 import bp as fin01_bp, MODULE_INFO as fin01_info
from modules.SRV01 import bp as srv01_bp, MODULE_INFO as srv01_info
from modules.SRV02 import bp as srv02_bp, MODULE_INFO as srv02_info
from modules.VANM01 import bp as vanm01_bp, MODULE_INFO as vanm01_info
from modules.VPM01 import bp as vpm01_bp, MODULE_INFO as vpm01_info
from modules.TM01 import bp as tm01_bp, MODULE_INFO as tm01_info
from modules.PSMM01 import bp as psmm01_bp, MODULE_INFO as psmm01_info
from modules.PSOM01 import bp as psom01_bp, MODULE_INFO as psom01_info

# Import reports module
from modules.RP01 import bp as rp01_bp, MODULE_INFO as rp01_info

# Import audit logs module
from modules.AUD01 import bp as aud01_bp, MODULE_INFO as aud01_info

# Import accounts redesign modules
from modules.FINV01 import bp as finv01_bp, MODULE_INFO as finv01_info
from modules.GSTCFG import bp as gstcfg_bp, MODULE_INFO as gstcfg_info
from modules.FSAP01 import bp as fsap01_bp, MODULE_INFO as fsap01_info
from modules.FLOG01 import bp as flog01_bp, MODULE_INFO as flog01_info
from modules.FDCN01 import bp as fdcn01_bp, MODULE_INFO as fdcn01_info

# Import JNPA master modules
from modules.TRM01 import bp as trm01_bp, MODULE_INFO as trm01_info
from modules.PLM01 import bp as plm01_bp, MODULE_INFO as plm01_info
from modules.PLTM01 import bp as pltm01_bp, MODULE_INFO as pltm01_info
from modules.TKM01 import bp as tkm01_bp, MODULE_INFO as tkm01_info
from modules.EV01 import bp as ev01_bp, MODULE_INFO as ev01_info

# Register existing modules
register_module(vc01_info['code'], vc01_info['name'], vc01_bp)
register_module(vtm01_info['code'], vtm01_info['name'], vtm01_bp)
register_module(vcm01_info['code'], vcm01_info['name'], vcm01_bp)
register_module(vfm01_info['code'], vfm01_info['name'], vfm01_bp)
register_module(gm01_info['code'], gm01_info['name'], gm01_bp)
register_module(admin_info['code'], admin_info['name'], admin_bp)

# Register new master modules
register_module(vam01_info['code'], vam01_info['name'], vam01_bp)
register_module(vcum01_info['code'], vcum01_info['name'], vcum01_bp)
register_module(vcds01_info['code'], vcds01_info['name'], vcds01_bp)
register_module(vtod01_info['code'], vtod01_info['name'], vtod01_bp)
register_module(vrt01_info['code'], vrt01_info['name'], vrt01_bp)
register_module(vdm01_info['code'], vdm01_info['name'], vdm01_bp)
register_module(vcg01_info['code'], vcg01_info['name'], vcg01_bp)
register_module(vcn01_info['code'], vcn01_info['name'], vcn01_bp)
register_module(vqm01_info['code'], vqm01_info['name'], vqm01_bp)

register_module(pdm01_info['code'], pdm01_info['name'], pdm01_bp)
register_module(vem01_info['code'], vem01_info['name'], vem01_bp)
register_module(ldud01_info['code'], ldud01_info['name'], ldud01_bp)
register_module(pbm01_info['code'], pbm01_info['name'], pbm01_bp)
register_module(invds01_info['code'], invds01_info['name'], invds01_bp)
register_module(eu01_info['code'], eu01_info['name'], eu01_bp)
register_module(bpl01_info['code'], bpl01_info['name'], bpl01_bp)
# Register finance modules
register_module(fcrm01_info['code'], fcrm01_info['name'], fcrm01_bp)
register_module(fgrm01_info['code'], fgrm01_info['name'], fgrm01_bp)
register_module(fstm01_info['code'], fstm01_info['name'], fstm01_bp)
register_module(fcam01_info['code'], fcam01_info['name'], fcam01_bp)
register_module(fin01_info['code'], fin01_info['name'], fin01_bp)
register_module(srv01_info['code'], srv01_info['name'], srv01_bp)
register_module(srv02_info['code'], srv02_info['name'], srv02_bp)
register_module(vanm01_info['code'], vanm01_info['name'], vanm01_bp)
register_module(vpm01_info['code'], vpm01_info['name'], vpm01_bp)
register_module(tm01_info['code'], tm01_info['name'], tm01_bp)
register_module(psmm01_info['code'], psmm01_info['name'], psmm01_bp)
register_module(psom01_info['code'], psom01_info['name'], psom01_bp)

# Register reports module
register_module(rp01_info['code'], rp01_info['name'], rp01_bp)

# Register audit logs module
register_module(aud01_info['code'], aud01_info['name'], aud01_bp)

# Register accounts redesign modules
register_module(finv01_info['code'], finv01_info['name'], finv01_bp)
register_module(gstcfg_info['code'], gstcfg_info['name'], gstcfg_bp)
register_module(fsap01_info['code'], fsap01_info['name'], fsap01_bp)
register_module(flog01_info['code'], flog01_info['name'], flog01_bp)
register_module(fdcn01_info['code'], fdcn01_info['name'], fdcn01_bp)

# Register JNPA master modules
register_module(trm01_info['code'], trm01_info['name'], trm01_bp)
register_module(plm01_info['code'], plm01_info['name'], plm01_bp)
register_module(pltm01_info['code'], pltm01_info['name'], pltm01_bp)
register_module(tkm01_info['code'], tkm01_info['name'], tkm01_bp)
register_module(ev01_info['code'], ev01_info['name'], ev01_bp)

# SAP inbound callback (token-auth webhook: SAP posts IRN/status back here)
import sap_inbound
sap_inbound.ensure_token_table()
app.add_url_rule('/api/sap/callback', view_func=sap_inbound.sap_callback_view, methods=['POST'])

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user_id' not in session:
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated

# ── Error handlers ────────────────────────────────────────────────────────────
@app.errorhandler(Exception)
def handle_exception(e):
    """Catch all unhandled exceptions, log them, return a clean 500."""
    import traceback
    app.logger.error(
        'Unhandled exception on %s %s\n%s',
        request.method, request.path,
        traceback.format_exc()
    )
    # Don't swallow HTTP errors (404, 403 etc.) — let Flask handle them normally
    from werkzeug.exceptions import HTTPException
    if isinstance(e, HTTPException):
        return e
    return (
        '<h2>Internal Server Error</h2>'
        '<p>The error has been logged. Please contact the administrator.</p>',
        500,
    )

@app.errorhandler(500)
def internal_error(e):
    app.logger.error('500 error on %s %s: %s', request.method, request.path, str(e))
    return (
        '<h2>Internal Server Error</h2>'
        '<p>The error has been logged. Please contact the administrator.</p>',
        500,
    )

@app.after_request
def no_cache(response):
    """Prevent browser from caching authenticated pages."""
    response.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    response.headers['Pragma'] = 'no-cache'
    response.headers['Expires'] = '0'
    return response

@app.route('/')
def index():
    return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        conn = get_db()
        cur = get_cursor(conn)
        cur.execute('SELECT * FROM users WHERE username = %s AND password = %s',
                       (username, password))
        user = cur.fetchone()
        conn.close()
        if user:
            session['user_id'] = user['id']
            session['username'] = user['username']
            session['email'] = user['email'] or user['username']
            session['is_admin'] = bool(user['is_admin'])
            return redirect(url_for('home'))
        return render_template('login.html', error='Invalid credentials')
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

@app.route('/auth/send-otp', methods=['POST'])
def send_otp():
    import random
    import string
    import secrets
    import datetime
    import threading
    from mail_service import queue_mail, process_mail_queue

    email = (request.json or {}).get('email', '').strip().lower()
    if not email:
        return jsonify({'error': 'Email required'}), 400

    conn = get_db()
    cur = get_cursor(conn)
    cur.execute('SELECT id, username FROM users WHERE LOWER(email) = %s', [email])
    user = cur.fetchone()
    if not user:
        conn.close()
        return jsonify({'success': True})  # don't reveal if email exists

    cur.execute('UPDATE password_reset_tokens SET used=TRUE WHERE user_id=%s AND used=FALSE', [user['id']])

    otp_code = ''.join(random.choices(string.digits, k=6))
    reset_token = secrets.token_urlsafe(32)
    expires_at = datetime.datetime.now() + datetime.timedelta(minutes=15)

    cur.execute('''
        INSERT INTO password_reset_tokens (user_id, email, otp_code, reset_token, expires_at)
        VALUES (%s, %s, %s, %s, %s)
    ''', [user['id'], email, otp_code, reset_token, expires_at])
    conn.commit()
    conn.close()

    import urllib.parse
    login_url = request.host_url.rstrip('/') + '/login?reset=1&email=' + urllib.parse.quote(email)

    body_html = f"""
    <div style="font-family:'Segoe UI',Arial,sans-serif;max-width:480px;margin:0 auto;padding:32px 24px;background:#f7fafc;border-radius:10px;">
      <div style="text-align:center;margin-bottom:24px;">
        <h2 style="color:#2d3748;font-size:20px;margin:0;">Portbird</h2>
        <p style="color:#718096;font-size:13px;margin:4px 0 0;">Password Reset Request</p>
      </div>
      <div style="background:#fff;border-radius:8px;padding:24px;border:1px solid #e2e8f0;">
        <p style="color:#2d3748;font-size:14px;margin:0 0 16px;">Hi <strong>{user['username']}</strong>,</p>
        <p style="color:#4a5568;font-size:13px;margin:0 0 20px;">We received a request to reset your password. Use the OTP below to set a new password.</p>
        <div style="text-align:center;background:#ebf8ff;border-radius:8px;padding:20px;margin:0 0 24px;">
          <p style="color:#2b6cb0;font-size:12px;font-weight:600;margin:0 0 8px;letter-spacing:1px;text-transform:uppercase;">Your One-Time Password</p>
          <div style="font-size:36px;font-weight:700;letter-spacing:10px;color:#1a365d;font-family:monospace;">{otp_code}</div>
          <p style="color:#718096;font-size:11px;margin:10px 0 0;">Valid for 15 minutes</p>
        </div>
        <div style="text-align:center;margin:0 0 20px;">
          <a href="{login_url}" style="display:inline-block;background:linear-gradient(135deg,#ec1c24,#2544a7);color:#fff;padding:12px 28px;border-radius:8px;text-decoration:none;font-size:14px;font-weight:600;letter-spacing:0.5px;">Enter OTP &amp; Reset Password</a>
        </div>
        <p style="color:#718096;font-size:11px;margin:0 0 6px;">Or copy this link into your browser:</p>
        <p style="color:#4a90d9;font-size:11px;word-break:break-all;margin:0 0 16px;">{login_url}</p>
        <p style="color:#a0aec0;font-size:11px;margin:0;">If you did not request this, you can safely ignore this email.</p>
      </div>
      <p style="text-align:center;color:#a0aec0;font-size:10px;margin:16px 0 0;">Portbird &mdash; Port Management System</p>
    </div>
    """

    queue_mail(email, user['username'],
               'Password Reset OTP - Portbird', body_html, 'AUTH', user['id'])
    threading.Thread(target=process_mail_queue, daemon=True).start()

    return jsonify({'success': True})


@app.route('/auth/verify-otp', methods=['POST'])
def verify_otp():
    data = request.json or {}
    email = data.get('email', '').strip().lower()
    otp = data.get('otp', '').strip()
    if not email or not otp:
        return jsonify({'error': 'Email and OTP required'}), 400

    conn = get_db()
    cur = get_cursor(conn)
    cur.execute('''
        SELECT * FROM password_reset_tokens
        WHERE LOWER(email)=%s AND otp_code=%s AND used=FALSE AND expires_at > NOW()
        ORDER BY created_at DESC LIMIT 1
    ''', [email, otp])
    row = cur.fetchone()
    if not row:
        conn.close()
        return jsonify({'error': 'Invalid or expired OTP'}), 400

    cur.execute('UPDATE password_reset_tokens SET otp_verified=TRUE WHERE id=%s', [row['id']])
    conn.commit()
    conn.close()
    return jsonify({'success': True, 'reset_token': row['reset_token']})


@app.route('/auth/set-password', methods=['POST'])
def set_password_otp():
    data = request.json or {}
    reset_token = data.get('reset_token', '').strip()
    new_password = data.get('password', '').strip()
    if not reset_token or not new_password:
        return jsonify({'error': 'Token and password required'}), 400

    conn = get_db()
    cur = get_cursor(conn)
    cur.execute('''
        SELECT * FROM password_reset_tokens
        WHERE reset_token=%s AND otp_verified=TRUE AND used=FALSE AND expires_at > NOW()
        LIMIT 1
    ''', [reset_token])
    row = cur.fetchone()
    if not row:
        conn.close()
        return jsonify({'error': 'Invalid or expired reset session. Please start over.'}), 400

    cur.execute('UPDATE users SET password=%s WHERE id=%s', [new_password, row['user_id']])
    cur.execute('UPDATE password_reset_tokens SET used=TRUE WHERE id=%s', [row['id']])
    conn.commit()
    conn.close()
    return jsonify({'success': True})


@app.route('/home')
@login_required
def home():
    return render_template('home.html', modules=MODULES, username=session.get('username'), is_admin=session.get('is_admin'))

@app.route('/api/modules/search')
def search_modules():
    if 'user_id' not in session:
        return jsonify({'error': 'Not logged in'}), 401
    query = request.args.get('q', '').lower()
    results = [{'code': k, 'name': v['name']} for k, v in MODULES.items()
               if query in k.lower() or query in v['name'].lower()]
    return jsonify(results)

# ── Mail queue scheduler ──────────────────────────────────────────────────────
from apscheduler.schedulers.background import BackgroundScheduler
from mail_service import process_mail_queue as _process_mail_queue
from mail_service import get_smtp_config as _get_smtp_cfg

def _mail_tick():
    """Runs every N minutes. No-op if mail is disabled."""
    try:
        _process_mail_queue()
    except Exception:
        pass

def _sap_queue_tick():
    """Drains sap_outbound_queue. Without this the queue only moves when a user
    clicks Manual Send — a failed posting would retry never."""
    try:
        from sap_queue import process_sap_queue as _process_sap_queue
        _process_sap_queue()
    except Exception:
        pass

def _reschedule_mail_job():
    """Re-read schedule_minutes from DB and reschedule if needed."""
    try:
        cfg = _get_smtp_cfg()
        mins = max(1, int(cfg.get('schedule_minutes', 5))) if cfg else 5
        _mail_scheduler.reschedule_job('mail_queue', trigger='interval', minutes=mins)
    except Exception:
        pass

# ── Saved Filters API ────────────────────────────────────────────────────────
import json as _json

@app.route('/api/saved-filters/<module_code>', methods=['GET'])
@login_required
def get_saved_filters(module_code):
    conn = get_db()
    cur = get_cursor(conn)
    cur.execute('SELECT id, name, filters_json FROM saved_filters WHERE module_code = %s ORDER BY name', [module_code])
    rows = cur.fetchall()
    conn.close()
    return jsonify([dict(r) for r in rows])

@app.route('/api/saved-filters', methods=['POST'])
@login_required
def create_saved_filter():
    data = request.get_json() or {}
    name = (data.get('name') or '').strip()[:100]
    module_code = (data.get('module_code') or '').strip()[:20]
    filters = data.get('filters')
    if not name or not module_code or not filters:
        return jsonify({'error': 'Missing fields'}), 400
    filters_json = _json.dumps(filters)
    conn = get_db()
    cur = get_cursor(conn)
    cur.execute(
        'INSERT INTO saved_filters (name, module_code, filters_json, created_by) VALUES (%s, %s, %s, %s) RETURNING id',
        [name, module_code, filters_json, session.get('username', '')]
    )
    row = cur.fetchone()
    conn.commit()
    conn.close()
    return jsonify({'id': row['id']}), 201

@app.route('/api/saved-filters/<int:filter_id>', methods=['DELETE'])
@login_required
def delete_saved_filter(filter_id):
    conn = get_db()
    cur = get_cursor(conn)
    cur.execute('DELETE FROM saved_filters WHERE id = %s', [filter_id])
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

_mail_scheduler = BackgroundScheduler(daemon=True)
_mail_scheduler.add_job(
    _mail_tick,
    trigger='interval',
    minutes=5,
    id='mail_queue',
    replace_existing=True,
    max_instances=1,
)
_mail_scheduler.add_job(
    _sap_queue_tick,
    trigger='interval',
    minutes=5,
    id='sap_queue',
    replace_existing=True,
    max_instances=1,
)
_mail_scheduler.start()

if __name__ == '__main__':
    is_production = FLASK_ENV == 'production'

    if is_production:
        # Waitress is the production WSGI server for Windows.
        # It is multi-threaded, stable, and does not crash under load like Werkzeug.
        from waitress import serve
        import logging as _logging
        _logging.getLogger('waitress').addHandler(_file_handler)
        _logging.getLogger('waitress').setLevel(_logging.WARNING)
        print(f'Starting Waitress on {SERVER_HOST}:{SERVER_PORT} ...')
        serve(
            app,
            host=SERVER_HOST,
            port=SERVER_PORT,
            threads=8,               # concurrent request threads
            connection_limit=200,    # max open connections
            channel_timeout=60,      # drop hung connections after 60s
            log_socket_errors=True,
        )
    else:
        # Development only — Werkzeug with reloader
        app.run(
            host=SERVER_HOST,
            port=SERVER_PORT,
            debug=True,
            threaded=True,
        )
