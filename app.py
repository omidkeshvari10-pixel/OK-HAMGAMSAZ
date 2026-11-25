# -*- coding: utf-8 -*-
"""Hamgam Saz OK - public Persian HIS/MDP reconciliation web app."""
from __future__ import annotations
import os, tempfile, hmac, secrets, shutil
from pathlib import Path
from flask import Flask, render_template, request, send_file, flash, redirect, url_for, session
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
LOGIN_PASSWORD = os.environ.get('LOGIN_PASSWORD')
if not LOGIN_PASSWORD:
    raise RuntimeError('LOGIN_PASSWORD environment variable is required.')

def logged_in():
    return session.get('authenticated') is True

@app.route('/login', methods=['GET', 'POST'])
def login():
    token = session.get('login_csrf')
    if not token:
        token = secrets.token_urlsafe(24)
        session['login_csrf'] = token
    if request.method == 'POST':
        submitted = request.form.get('csrf_token', '')
        if not hmac.compare_digest(submitted, token):
            return 'درخواست نامعتبر است؛ صفحه را تازه‌سازی کنید.', 400
        password = request.form.get('password', '')
        if hmac.compare_digest(password, LOGIN_PASSWORD):
            session.clear()
            session['authenticated'] = True
            session.permanent = True
            return redirect(url_for('index'))
        flash('رمز عبور اشتباه است.', 'error')
    return render_template('login.html', csrf_token=token)

@app.post('/logout')
def logout():
    if not logged_in():
        return redirect(url_for('login'))
    token = request.form.get('csrf_token', '')
    expected = session.get('csrf_token', '')
    if not expected or not hmac.compare_digest(token, expected):
        return 'درخواست نامعتبر است؛ صفحه را تازه‌سازی کنید.', 400
    session.clear()
    return redirect(url_for('login'))

@app.get('/')
def index():
    if not logged_in():
        return redirect(url_for('login'))
    csrf = session.get('csrf_token')
    if not csrf:
        csrf = secrets.token_urlsafe(24)
        session['csrf_token'] = csrf
    return render_template('index.html', portal=PORTAL_URL, csrf_token=csrf)

@app.post('/process')
def process():
    if not logged_in():
        return redirect(url_for('login'))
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
