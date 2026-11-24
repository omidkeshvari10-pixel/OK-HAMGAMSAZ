# -*- coding: utf-8 -*-
"""Hamgam Saz OK - private Persian HIS/MDP reconciliation web app."""
from __future__ import annotations
import os, tempfile, hmac, secrets, shutil
from pathlib import Path
from flask import Flask, render_template, render_template_string, request, send_file, flash, redirect, url_for, session
from datetime import timedelta
from engine import load_his, load_mdp, make_workbook

APP_TITLE = 'همگام ساز OK'
PORTAL_URL = 'https://mdp.ihio.gov.ir'
app = Flask(__name__)
secret_key = os.environ.get('SECRET_KEY')
if not secret_key:
    raise RuntimeError('SECRET_KEY environment variable is required.')
app.secret_key = secret_key
app.config.update(
    MAX_CONTENT_LENGTH=35 * 1024 * 1024,
    SESSION_COOKIE_SECURE=True,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE='Lax',
    PERMANENT_SESSION_LIFETIME=timedelta(hours=8),
)
ACCESS_PASSWORD = os.environ.get('MDP_PASSWORD')
if not ACCESS_PASSWORD:
    raise RuntimeError('MDP_PASSWORD environment variable is required.')

LOGIN_PAGE = '''<!doctype html><html lang="fa" dir="rtl"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>ورود | همگام ساز OK</title><style>
*{box-sizing:border-box}body{margin:0;min-height:100vh;display:grid;place-items:center;background:#f2f6fb;font-family:Tahoma,Arial,sans-serif;color:#1d3048}.card{width:min(92vw,420px);background:white;border:1px solid #e3eaf2;border-radius:22px;padding:30px;box-shadow:0 18px 55px #1b355415}.logo{background:#167d70;color:white;border-radius:14px;padding:14px 17px;display:inline-block;font-weight:bold;letter-spacing:1px}h1{font-size:22px;margin:20px 0 8px}p{color:#718096;font-size:13px;line-height:2}input{width:100%;padding:14px;border:1px solid #dce5ef;border-radius:10px;font-size:16px;margin:12px 0}button{width:100%;padding:14px;border:0;border-radius:10px;background:#167d70;color:white;font-size:15px;font-weight:bold;cursor:pointer}.err{color:#b42335;background:#fff0f1;padding:10px;border-radius:8px;font-size:13px}.credit{margin-top:20px;text-align:center;font-size:11px;color:#8793a3}</style><body><main class="card"><span class="logo">OK</span><h1>ورود به همگام ساز OK</h1><p>برای دسترسی به نرم‌افزار، رمز عبور اختصاصی خود را وارد کنید.</p>{% if error %}<div class="err">{{error}}</div>{% endif %}<form method="post"><input type="hidden" name="csrf_token" value="{{csrf_token}}"><input type="password" name="password" placeholder="رمز عبور" autocomplete="current-password" required autofocus><button type="submit">ورود امن</button></form><div class="credit">برنامه‌نویسی و طراحی توسط دکتر امید کشوری شریف</div></main></body></html>'''

@app.before_request
def require_login():
    if request.endpoint in ('login', 'login_post', 'static'):
        return None
    if not session.get('authenticated'):
        return redirect(url_for('login', next=request.path))

@app.get('/login')
def login():
    if session.get('authenticated'):
        return redirect(url_for('index'))
    session['login_csrf'] = secrets.token_urlsafe(24)
    return render_template_string(LOGIN_PAGE, error=None, csrf_token=session['login_csrf'])

@app.post('/login')
def login_post():
    token = request.form.get('csrf_token', '')
    expected = session.get('login_csrf', '')
    if not expected or not hmac.compare_digest(token, expected):
        session['login_csrf'] = secrets.token_urlsafe(24)
        return render_template_string(LOGIN_PAGE, error='درخواست نامعتبر است. صفحه را تازه‌سازی کنید.', csrf_token=session['login_csrf']), 400
    supplied = request.form.get('password', '')
    if not hmac.compare_digest(supplied, ACCESS_PASSWORD):
        session['login_csrf'] = secrets.token_urlsafe(24)
        return render_template_string(LOGIN_PAGE, error='رمز عبور صحیح نیست.', csrf_token=session['login_csrf']), 401
    session.clear()
    session.permanent = True
    session['authenticated'] = True
    return redirect(url_for('index'))

@app.post('/logout')
def logout():
    token = request.form.get('csrf_token', '')
    expected = session.get('csrf_token', '')
    if not expected or not hmac.compare_digest(token, expected):
        return 'درخواست نامعتبر است؛ صفحه را تازه‌سازی کنید.', 400
    session.clear()
    return redirect(url_for('login'))

@app.get('/')
def index():
    csrf = session.get('csrf_token')
    if not csrf:
        csrf = secrets.token_urlsafe(24)
        session['csrf_token'] = csrf
    return render_template('index.html', portal=PORTAL_URL, csrf_token=csrf)

@app.post('/process')
def process():
    token = request.form.get('csrf_token', '')
    expected = session.get('csrf_token', '')
    if not expected or not hmac.compare_digest(token, expected):
        return 'درخواست نامعتبر است؛ صفحه را تازه‌سازی کنید.', 400
    his = request.files.get('his')
    mdp = request.files.get('mdp')
    if not his or not his.filename or not mdp or not mdp.filename:
        flash('لطفاً فایل استخراج‌شده HIS و فایل MDP را انتخاب کنید.', 'error')
        return redirect(url_for('index'))
    allowed = {'.xls', '.xlsx', '.xlsm'}
    if Path(his.filename).suffix.lower() not in allowed or Path(mdp.filename).suffix.lower() not in allowed:
        flash('فرمت فایل‌ها باید XLS یا XLSX باشد.', 'error')
        return redirect(url_for('index'))
    tmpdir = tempfile.mkdtemp(prefix='hamgam_saz_ok_')
    try:
        hpath = os.path.join(tmpdir, 'his' + Path(his.filename).suffix.lower())
        mpath = os.path.join(tmpdir, 'mdp' + Path(mdp.filename).suffix.lower())
        his.save(hpath)
        mdp.save(mpath)
        his_items, invalid = load_his(hpath)
        mdp_headers, mdp_rows = load_mdp(mpath)
        wb, counts, unmatched = make_workbook(his_items, mdp_headers, mdp_rows, invalid)
        out = os.path.join(tmpdir, 'گزارش_همگام_ساز_OK.xlsx')
        wb.save(out)
        response = send_file(out, as_attachment=True, download_name='گزارش_همگام_ساز_OK.xlsx', mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        response.call_on_close(lambda: shutil.rmtree(tmpdir, ignore_errors=True))
        return response
    except Exception as e:
        shutil.rmtree(tmpdir, ignore_errors=True)
        flash(f'خطا در پردازش: {str(e)}', 'error')
        return redirect(url_for('index'))

@app.errorhandler(413)
def too_large(_):
    return 'حجم فایل بیش از ۳۵ مگابایت است.', 413

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 5000)), debug=False)
